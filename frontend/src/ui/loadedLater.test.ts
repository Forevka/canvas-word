import { readdirSync, readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { describe, expect, it } from "vitest";

const src = fileURLToPath(new URL("..", import.meta.url));

// These are kept out of what every page loads (see frontend/size-budget.json). One ordinary
// import of one of them, anywhere, puts it back, and nothing else would say so.
const LATER = [
  "compare/inPreview",
  "model/sampleDoc",
  "ui/commandPalette",
  "ui/fontDialog",
  "ui/historyList",
  "ui/paragraphDialog",
  "ui/sdtInspector",
  "ui/settingsDialog",
  "ui/shapeSizePosition",
  "ui/shortcutsCheatsheet",
  "ui/tocProperties",
];

describe("what is loaded later", () => {
  const sources = readdirSync(src, { recursive: true, encoding: "utf8" })
    .filter((f) => f.endsWith(".ts") && !f.endsWith(".test.ts"))
    .map((f) => ({ file: f.replace(/\\/g, "/"), text: readFileSync(`${src}/${f}`, "utf8") }));

  it.each(LATER)("%s is only ever imported when it is needed", (module) => {
    const name = module.slice(module.lastIndexOf("/") + 1);
    // `import x from`, `import { x } from`, `export … from` and `import "…"`; not `import type`.
    const ordinary = new RegExp(`^(?:import|export)(?!\\s+type\\b)\\s[^;]*?["'][./]*(?:\\w+/)*${name}["'];`, "m");
    expect(sources.filter((s) => ordinary.test(s.text)).map((s) => s.file)).toEqual([]);
    expect(sources.some((s) => new RegExp(`import\\(["'][./]*(?:\\w+/)*${name}["']\\)`).test(s.text))).toBe(true);
  });
});
