// ---- Supabase shared storage ----
// All app data lives in one `kv` table (key text PK, value jsonb).
// The anon key below is Supabase's public client key — safe to ship in the bundle.
import { createClient } from "@supabase/supabase-js";

// Defaults = PRODUCTION (used by the live Vercel build). A local .env.local can
// override these with VITE_SUPABASE_URL / VITE_SUPABASE_ANON_KEY to point at staging.
const PROD_URL = "https://jrnofxyxpvgzdtmdohjq.supabase.co";
const PROD_ANON =
  "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6Impybm9meHl4cHZnemR0bWRvaGpxIiwicm9sZSI6ImFub24iLCJpYXQiOjE3ODA4MjE4MDIsImV4cCI6MjA5NjM5NzgwMn0.ms3PDpHFhCNCI69TeE5Y_7uZMVfagUKV54OcyPfzpv8";

const SUPABASE_URL = (import.meta.env.VITE_SUPABASE_URL || PROD_URL).replace(/\/rest\/v1\/?$/, "");
const SUPABASE_ANON_KEY = import.meta.env.VITE_SUPABASE_ANON_KEY || PROD_ANON;

export const supabase = createClient(SUPABASE_URL, SUPABASE_ANON_KEY);

// optional error hook so the app can show a banner
let errHandler = null;
export const onStorageError = (fn) => { errHandler = fn; };
const report = (e) => { console.error("storage:", e); if (errHandler) errHandler(e.message || String(e)); };

// fetch many keys in one round trip → { key: value }
export async function kvGetMany(keys) {
  const { data, error } = await supabase.from("kv").select("key,value").in("key", keys);
  if (error) throw error;
  const m = {};
  (data || []).forEach((r) => (m[r.key] = r.value));
  return m;
}

export async function kvGet(key) {
  const m = await kvGetMany([key]);
  return m[key] ?? null;
}

// ---------------------------------------------------------------------------
// Offline write queue
// Warehouse wifi drops. Rather than losing an entry, a failed background write
// is parked in localStorage (last value per key wins, which is correct here
// because every kvSet writes the whole object for that key) and replayed when
// the connection returns. Reads still fail loudly — stale data is worse.
// ---------------------------------------------------------------------------
const QKEY = "cad:outbox";
let queue = (() => { try { return JSON.parse(localStorage.getItem(QKEY) || "{}"); } catch { return {}; } })();
let netListeners = new Set();
let flushing = false;

const persistQueue = () => { try { localStorage.setItem(QKEY, JSON.stringify(queue)); } catch { /* storage full or blocked */ } };
const pendingCount = () => Object.keys(queue).length;
const notify = () => netListeners.forEach((fn) => fn({ pending: pendingCount(), online: navigator.onLine }));

// subscribe to {pending, online}; returns an unsubscribe
export const onSyncState = (fn) => { netListeners.add(fn); fn({ pending: pendingCount(), online: navigator.onLine }); return () => netListeners.delete(fn); };

const enqueue = (key, value) => { queue[key] = value; persistQueue(); notify(); };

async function writeNow(key, value) {
  const { error } = await supabase
    .from("kv")
    .upsert({ key, value, updated_at: new Date().toISOString() });
  if (error) throw error;
}

export async function flushQueue() {
  if (flushing || !navigator.onLine) return;
  const keys = Object.keys(queue);
  if (!keys.length) return;
  flushing = true;
  for (const key of keys) {
    const value = queue[key];
    try {
      await writeNow(key, value);
      // only drop it if nothing newer was queued for this key while we waited
      if (queue[key] === value) { delete queue[key]; persistQueue(); notify(); }
    } catch {
      break;   // still offline or the server is unhappy — keep the rest for later
    }
  }
  flushing = false;
  notify();
}

if (typeof window !== "undefined") {
  window.addEventListener("online", () => { notify(); flushQueue(); });
  window.addEventListener("offline", notify);
  setInterval(() => { if (pendingCount()) flushQueue(); }, 15000);
  // one last try before the tab closes
  window.addEventListener("visibilitychange", () => { if (document.visibilityState === "hidden" && pendingCount()) flushQueue(); });
}

// write-through; await it when the UI must know it landed
export async function kvSet(key, value) {
  try {
    await writeNow(key, value);
    if (queue[key] !== undefined) { delete queue[key]; persistQueue(); notify(); }
  } catch (e) {
    // park it so the entry isn't lost, then tell the caller it didn't land yet
    enqueue(key, value);
    throw e;
  }
}

// fire-and-forget variant for low-stakes writes (config, counts, movements)
export function kvSetBg(key, value) {
  if (!navigator.onLine) { enqueue(key, value); return; }
  writeNow(key, value)
    .then(() => { if (queue[key] !== undefined) { delete queue[key]; persistQueue(); notify(); } })
    .catch((e) => { enqueue(key, value); report(e); });
}

// what the queue is holding, for the UI
export const queuedKeys = () => Object.keys(queue);

// fetch all keys in a lexicographic range (keys end in YYYY-MM-DD, so date ranges work)
export async function kvGetRange(fromKey, toKey) {
  const { data, error } = await supabase.from("kv").select("key,value").gte("key", fromKey).lte("key", toKey);
  if (error) throw error;
  return data || [];
}

// fetch keys matching a SQL LIKE pattern (e.g. "cad:mv:Main Warehouse:%")
export async function kvGetLike(pattern) {
  const { data, error } = await supabase.from("kv").select("key,value").like("key", pattern);
  if (error) throw error;
  return data || [];
}

export async function kvUpsertMany(rows) {
  const { error } = await supabase.from("kv").upsert(rows.map((r) => ({ ...r, updated_at: new Date().toISOString() })));
  if (error) throw error;
}

export async function kvDeleteMany(keys) {
  if (!keys.length) return;
  const { error } = await supabase.from("kv").delete().in("key", keys);
  if (error) throw error;
}

