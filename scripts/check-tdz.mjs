// Finds "Cannot access X before initialization" bugs before the browser does.
//
// Inside a React component body, `const` initialisers run top-to-bottom during
// render. Anything that executes immediately (a plain expression, or a useMemo
// callback) must not reference a const declared further down. Deferred code
// (arrow functions stored for later, useEffect bodies, event handlers) is fine.
import fs from "node:fs";

const src = fs.readFileSync("src/App.jsx", "utf8");
const lineOf = (i) => src.slice(0, i).split("\n").length;

// component bodies: top-level `function Name(` ... up to the next top-level decl
const comps = [];
for (const m of src.matchAll(/^(?:export default )?function (\w+)\s*\(/gm)) {
  comps.push({ name: m[1], start: m.index });
}
comps.forEach((c, i) => { c.end = i + 1 < comps.length ? comps[i + 1].start : src.indexOf("\nconst CSS = `"); });

const RESERVED = new Set(["const","let","var","return","if","else","new","typeof","await","async","function","true","false","null","undefined","this","of","in","for","while","try","catch","throw","delete","void","instanceof","case","switch","break","continue","default","class","extends","super","yield","do","export","import","from","as"]);

let problems = 0;
for (const c of comps) {
  const body = src.slice(c.start, c.end);

  // depth-1 declarations in this component, in source order
  const decls = [];
  for (const m of body.matchAll(/^  const (?:\[([^\]]+)\]|(\w+))\s*=/gm)) {
    const names = m[1] ? m[1].split(",").map((x) => x.trim()).filter(Boolean) : [m[2]];
    names.forEach((n) => decls.push({ name: n, at: m.index }));
  }
  const firstPos = {};
  decls.forEach((d) => { if (firstPos[d.name] === undefined) firstPos[d.name] = d.at; });

  // statements whose initialiser runs during render
  for (const m of body.matchAll(/^  const (?:\[[^\]]+\]|\w+)\s*=\s*([\s\S]*?)(?=^  (?:const|let|function|return|useEffect|\/\/)|\n\n)/gm)) {
    const init = m[1];
    const startsDeferred = /^\s*(?:async\s*)?(?:\([^)]*\)|\w+)\s*=>/.test(init) || /^\s*(?:async\s+)?function\b/.test(init);
    if (startsDeferred) continue;              // the value is a function; it runs later
    if (/^\s*useCallback\(/.test(init)) continue;   // stored, not run
    // comments and string literals are not references
    let scan = init
      .replace(/\/\/[^\n]*/g, " ")
      .replace(/\/\*[\s\S]*?\*\//g, " ")
      .replace(/"(?:[^"\\]|\\.)*"/g, '""')
      .replace(/'(?:[^'\\]|\\.)*'/g, "''")
      .replace(/`(?:[^`\\]|\\.)*`/g, "``")
      .replace(/\.\s*[A-Za-z_$][\w$]*/g, ".x")      // member access is not a free variable
      .replace(/([{,]\s*)[A-Za-z_$][\w$]*(\s*:)/g, "$1k$2");  // object keys are not references
    for (const id of scan.matchAll(/\b([A-Za-z_$][\w$]*)\b/g)) {
      const name = id[1];
      if (RESERVED.has(name)) continue;
      const declAt = firstPos[name];
      if (declAt !== undefined && declAt > m.index) {
        console.log(`${c.name}: line ${lineOf(c.start + m.index)} uses "${name}" declared later (line ${lineOf(c.start + declAt)})`);
        problems++;
      }
    }
  }
}
console.log(problems ? `\n${problems} render-time use-before-declaration issue(s)` : "no render-time use-before-declaration issues");
process.exit(problems ? 1 : 0);
