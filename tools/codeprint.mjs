// Prints a comment-free hash of every TypeScript source file, so comment-only edits can be proven to leave code unchanged.
// Usage: node tools/codeprint.mjs save <baseline.json> | node tools/codeprint.mjs check <baseline.json>
import ts from "typescript";
import fs from "fs";
import path from "path";
import crypto from "crypto";
const walk = (d) => fs.readdirSync(d, { withFileTypes: true }).flatMap(e => e.isDirectory() ? walk(path.join(d, e.name)) : e.name.endsWith(".ts") ? [path.join(d, e.name)] : []);
const files = walk("src").sort();
const printer = ts.createPrinter({ removeComments: true });
const hashOf = (f) => {
    const sf = ts.createSourceFile(f, fs.readFileSync(f, "utf8"), ts.ScriptTarget.Latest, true, ts.ScriptKind.TS);
    return crypto.createHash("sha256").update(printer.printFile(sf)).digest("hex");
};
const [mode, base] = process.argv.slice(2);
const now = Object.fromEntries(files.map(f => [f, hashOf(f)]));
if (mode === "save") { fs.writeFileSync(base, JSON.stringify(now, null, 1)); console.log("saved", files.length); process.exit(0); }
const old = JSON.parse(fs.readFileSync(base, "utf8")); let bad = 0;
for (const f of new Set([...Object.keys(old), ...Object.keys(now)])) {
    const s = old[f] === now[f] ? "SAME" : "CODE CHANGED"; if (s !== "SAME") bad++;
    console.log(`${s} ${f}`);
}
console.log(bad ? `FAIL ${bad} file(s) changed code` : `PASS ${files.length} file(s) code unchanged`); process.exit(bad ? 1 : 0);
