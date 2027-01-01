// Public API guard. Lists every export of the published type entry points, plus
// the members of exported interfaces/classes, and compares the list with the
// committed api-surface.txt. An accidental removal, rename, or option that turned
// required therefore fails CI; an intended change shows up as a reviewable diff.
//
//   node scripts/api-surface.mjs            check
//   node scripts/api-surface.mjs --update   accept the current surface
//
// It also checks that the hand-written declarations still match the source for
// the types embedders construct or implement (see MIRRORED).
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import ts from "typescript";

const root = join(dirname(fileURLToPath(import.meta.url)), "..");
const snapshotPath = join(root, "api-surface.txt");
const pkg = JSON.parse(readFileSync(join(root, "package.json"), "utf8"));
const entries = Object.entries(pkg.exports).map(([name, e]) => ({ name, file: join(root, e.types) }));

const srcFiles = { wordcanvas: join(root, "src/wordcanvas.ts"), runtime: join(root, "src/app/runtime.ts") };
const configPath = join(root, "tsconfig.json");
const { options } = ts.parseJsonConfigFileContent(ts.readConfigFile(configPath, ts.sys.readFile).config, ts.sys, root);
const [textsSrc, textsPath] = [join(root, "src/texts/en/index.ts"), join(root, "types/texts.d.ts")];
const program = ts.createProgram([...entries.map((e) => e.file), ...Object.values(srcFiles), textsSrc], options);
const checker = program.getTypeChecker();

const exportsOf = (file) => {
  const sym = checker.getSymbolAtLocation(program.getSourceFile(file));
  if (!sym) throw new Error(`${file} is not a module`);
  return checker.getExportsOfModule(sym).map((s) => ({
    name: s.name,
    sym: s.flags & ts.SymbolFlags.Alias ? checker.getAliasedSymbol(s) : s,
  }));
};
const kindOf = (f) =>
  f & ts.SymbolFlags.Class ? "class"
  : f & ts.SymbolFlags.Interface ? "interface"
  : f & ts.SymbolFlags.Function ? "function"
  : f & ts.SymbolFlags.TypeAlias ? "type"
  : f & ts.SymbolFlags.Enum ? "enum"
  : "const";
const membersOf = (sym) => {
  const f = sym.flags;
  if (!(f & (ts.SymbolFlags.Class | ts.SymbolFlags.Interface))) return [];
  return checker
    .getDeclaredTypeOfSymbol(sym)
    .getProperties()
    .filter((p) => !(ts.getCombinedModifierFlags(p.valueDeclaration ?? p.declarations[0]) & ts.ModifierFlags.Private))
    .map((p) => p.name + (p.flags & ts.SymbolFlags.Optional ? "?" : ""))
    .sort();
};

const lines = [];
for (const { name, file } of entries) {
  for (const { name: exp, sym } of exportsOf(file).sort((a, b) => (a.name < b.name ? -1 : 1))) {
    lines.push(`${name} ${kindOf(sym.flags)} ${exp}`);
    for (const m of membersOf(sym)) lines.push(`${name} ${kindOf(sym.flags)} ${exp}.${m}`);
  }
}
const current = lines.join("\n") + "\n";

// types/texts.d.ts has every text of the interface: for whoever translates it, and for the keys of `language.texts`.
const typeIn = (sym) => checker.typeToString(checker.getTypeOfSymbol(sym), undefined, ts.TypeFormatFlags.NoTruncation);
const english = checker.getTypeOfSymbol(exportsOf(textsSrc).find((e) => e.name === "english").sym).getProperties();
const texts = [
  "// Made from src/texts/en by `npm run api:update`: not to be changed by hand.",
  "",
  "/** The texts of the interface in English. `{name}` in one stands for what is only known when it is shown, such as a name or a number. */",
  "export declare const english: {",
  ...english.map((p) => `  readonly ${JSON.stringify(p.name)}: ${typeIn(p)};`),
  "};",
  "export type TextKey = keyof typeof english;",
  "",
].join("\n");

const problems = [];
const MIRRORED = ["WordCanvas", "WordCanvasOptions", "WordCanvasEventMap", "EditorHandle", "WordCanvasViewOptions"];
const typed = new Map(exportsOf(entries.find((e) => e.name === ".").file).map((e) => [e.name, e.sym]));
const source = new Map(exportsOf(srcFiles.wordcanvas).map((e) => [e.name, e.sym]));
for (const { name, sym } of exportsOf(srcFiles.runtime)) if (MIRRORED.includes(name)) source.set(name, sym);
for (const n of source.keys()) if (!typed.has(n)) problems.push(`export ${n} is in src/ but not in types/`);
for (const n of MIRRORED) {
  const a = typed.has(n) ? membersOf(typed.get(n)) : null;
  const b = source.has(n) ? membersOf(source.get(n)) : null;
  if (!a || !b) { problems.push(`${n} is not exported by both types/ and src/`); continue; }
  for (const m of b) if (!a.includes(m)) problems.push(`${n}.${m} is in src/ but not in types/`);
  for (const m of a) if (!b.includes(m)) problems.push(`${n}.${m} is in types/ but not in src/`);
}

// The names agree; now the types behind them. The two sides declare their own copies
// of every type, so ask the compiler: what a host passes in must fit the source, and
// what the editor hands out must fit the published types. (Not both ways: the
// published types deliberately leave internal operations as `unknown`.)
const probePath = join(root, "src/__api-probe.ts");
const probe = [
  `import type * as T from "../types/wordcanvas";`,
  `import type * as S from "./wordcanvas";`,
  `import type * as R from "./app/runtime";`,
  ...MIRRORED.filter((n) => n !== "WordCanvas").flatMap((n) => {
    const [pub, src] = [`T.${n}`, `${n === "EditorHandle" ? "R" : "S"}.${n}`];
    const [from, to] = n.endsWith("Options") ? [pub, src] : [src, pub];
    return (typed.has(n) ? membersOf(typed.get(n)) : [])
      .map((m) => m.replace("?", ""))
      .map((m) => `export const ${n}_${m}: ${to}["${m}"] = null! as ${from}["${m}"];`);
  }),
].join("\n");
const host = ts.createCompilerHost(options);
const [read, exists] = [host.readFile, host.fileExists];
host.readFile = (f) => (f === probePath ? probe : read(f));
host.fileExists = (f) => f === probePath || exists(f);
const getSource = host.getSourceFile;
host.getSourceFile = (f, v, ...rest) => (f === probePath ? ts.createSourceFile(f, probe, v, true) : getSource(f, v, ...rest));
const probed = ts.createProgram([probePath], { ...options, exactOptionalPropertyTypes: false }, host);
for (const d of probed.getSemanticDiagnostics(probed.getSourceFile(probePath))) {
  const line = probe.slice(0, d.start).split("\n").length - 1;
  const [, name] = /const (\w+):/.exec(probe.split("\n")[line]) ?? [];
  problems.push(`${(name ?? "?").replace("_", ".")}: types/ and src/ disagree: ${ts.flattenDiagnosticMessageText(d.messageText, " ").slice(0, 300)}`);
}

if (process.argv.includes("--update")) {
  writeFileSync(snapshotPath, current);
  writeFileSync(textsPath, texts);
  console.log(`api-surface.txt: ${lines.length} entries`);
} else {
  const saved = new Set(readFileSync(snapshotPath, "utf8").trim().split(/\r?\n/));
  const now = new Set(lines);
  if (ts.sys.readFile(textsPath)?.replaceAll("\r\n", "\n") !== texts) problems.push("types/texts.d.ts is not what src/texts/en says");
  for (const l of saved) if (!now.has(l)) problems.push(`removed or changed: ${l}`);
  for (const l of now) if (!saved.has(l)) problems.push(`added: ${l}`);
}
if (problems.length) {
  console.error(problems.join("\n"));
  console.error("\nIf this is intended, run `npm run api:update` in frontend/ and commit api-surface.txt.");
  console.error("Removing or renaming public API needs a major version (docs/EMBEDDING.md).");
  process.exit(1);
}
console.log("Public API surface: OK");
