// Conversion correctness for the MathML <-> AST <-> OMML bridges. These are the
// de-risking core (M0): everything downstream (typesetter, editor, docx) trusts
// that an equation survives every hop. We assert three things:
//   1. MathML string -> AST -> MathML string is STABLE (idempotent canonical form).
//   2. AST -> OMML golden output (the exact markup Word expects).
//   3. OMML -> AST -> OMML round-trips (import then re-export).

import { describe, expect, it } from "vitest";
import { parse, isElementNode, type TNode } from "txml/txml";
import { mathToPlainText, type MathEquation } from "@cw/shared";
import { serializeMathml } from "./serialize";
import { parseMathml } from "./parse";
import { mathmlToOmml } from "./toOmml";
import { ommlToMathml } from "./fromOmml";
import { latexToMath } from "./latex";
import { mathToLatex } from "./toLatex";

/** Re-parse a serialized equation and re-serialize: the canonical form must be a
 *  fixed point (parse∘serialize∘parse == parse). */
const canonical = (mathml: string): string => serializeMathml(parseMathml(mathml));

// Parse the way the real docx importer does (import/docx/xml.ts): keepWhitespace
// matters — a math run whose text is a single/multiple space must survive.
const firstEl = (xml: string): TNode =>
  parse(xml, { keepWhitespace: true, decodeEntities: true }).filter(isElementNode)[0] as TNode;

const ommlOf = (mathml: string): string => mathmlToOmml(parseMathml(mathml));

describe("MathML parse <-> serialize is a stable canonical form", () => {
  const cases: Record<string, string> = {
    fraction: "<math><mfrac><mn>1</mn><mn>2</mn></mfrac></math>",
    superscript: "<math><msup><mi>x</mi><mn>2</mn></msup></math>",
    subscript: "<math><msub><mi>a</mi><mi>n</mi></msub></math>",
    subsup: "<math><msubsup><mi>x</mi><mn>1</mn><mn>2</mn></msubsup></math>",
    sqrt: "<math><msqrt><mrow><mi>x</mi><mo>+</mo><mn>1</mn></mrow></msqrt></math>",
    nthRoot: "<math><mroot><mi>x</mi><mn>3</mn></mroot></math>",
    fenced: '<math><mfenced close=")" open="("><mi>x</mi></mfenced></math>',
    overAccent: '<math><mover accent="true"><mi>x</mi><mo>^</mo></mover></math>',
    underAccent: '<math><munder accentunder="true"><mi>x</mi><mo>⏟</mo></munder></math>',
    underOverAccent:
      '<math><munderover accent="true" accentunder="true"><mi>x</mi><mo>⏟</mo><mo>^</mo></munderover></math>',
    blackboardNumber: '<math><mn mathvariant="double-struck">1</mn></math>',
    monospaceNumber: '<math><mn mathvariant="monospace">0</mn></math>',
    // Numbers are upright by default, so an explicit italic must NOT be dropped.
    italicNumber: '<math><mn mathvariant="italic">1</mn></math>',
    phantom: "<math><mphantom><mi>x</mi></mphantom></math>",
    matrix:
      "<math><mtable><mtr><mtd><mn>1</mn></mtd><mtd><mn>0</mn></mtd></mtr>" +
      "<mtr><mtd><mn>0</mn></mtd><mtd><mn>1</mn></mtd></mtr></mtable></math>",
    blackboard: '<math><mi mathvariant="double-struck">R</mi></math>',
  };

  for (const [name, mathml] of Object.entries(cases)) {
    it(`${name} is idempotent`, () => {
      const once = canonical(mathml);
      const twice = canonical(once);
      expect(twice).toBe(once);
    });
  }

  it("preserves quadratic-formula structure end to end", () => {
    const quad =
      "<math><mi>x</mi><mo>=</mo><mfrac>" +
      "<mrow><mo>-</mo><mi>b</mi><mo>±</mo><msqrt><mrow><msup><mi>b</mi><mn>2</mn></msup>" +
      "<mo>-</mo><mn>4</mn><mi>a</mi><mi>c</mi></mrow></msqrt></mrow>" +
      "<mrow><mn>2</mn><mi>a</mi></mrow></mfrac></math>";
    const out = canonical(quad);
    // Round-trips to a fixed point...
    expect(canonical(out)).toBe(out);
    // ...and still contains the key structure.
    expect(out).toContain("<mfrac>");
    expect(out).toContain("<msqrt>");
    expect(out).toContain("<msup>");
  });

  it("over- and under-accents have distinct, unambiguous encodings", () => {
    const over = parseMathml('<math><mover accent="true"><mi>x</mi><mo>^</mo></mover></math>').root.children[0];
    expect(over).toMatchObject({ type: "limit", accent: true });
    expect(over).not.toHaveProperty("accentUnder");

    const under = parseMathml('<math><munder accentunder="true"><mi>x</mi><mo>⏟</mo></munder></math>').root
      .children[0];
    expect(under).toMatchObject({ type: "limit", accentUnder: true });
    expect(under).not.toHaveProperty("accent");

    // `accent` reads ONLY as an over hint, `accentunder` ONLY as an under hint —
    // a stray opposite attribute on the wrong element is ignored.
    expect(parseMathml('<math><munder accent="true"><mi>x</mi><mo>⏟</mo></munder></math>').root.children[0])
      .not.toHaveProperty("accent");

    // munder serializes with accentunder — never the over-only `accent` attribute.
    const underMml = serializeMathml(parseMathml('<math><munder accentunder="true"><mi>x</mi><mo>⏟</mo></munder></math>'));
    expect(underMml).toContain('<munder accentunder="true">');
    expect(underMml).not.toContain("<munder accent=");
  });
});

describe("AST -> OMML golden output", () => {
  it("fraction emits m:f / m:num / m:den", () => {
    expect(ommlOf("<math><mfrac><mn>1</mn><mn>2</mn></mfrac></math>")).toBe(
      "<m:oMath><m:f><m:num><m:r><m:rPr><m:sty m:val=\"p\"/></m:rPr><m:t>1</m:t></m:r></m:num>" +
        "<m:den><m:r><m:rPr><m:sty m:val=\"p\"/></m:rPr><m:t>2</m:t></m:r></m:den></m:f></m:oMath>",
    );
  });

  it("identifier defaults to italic (no explicit m:sty)", () => {
    expect(ommlOf("<math><mi>x</mi></math>")).toBe("<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>");
  });

  it("superscript emits m:sSup", () => {
    const omml = ommlOf("<math><msup><mi>x</mi><mn>2</mn></msup></math>");
    expect(omml).toContain("<m:sSup>");
    expect(omml).toContain("<m:sup>");
    expect(omml).toContain("<m:e>");
  });

  it("sqrt hides the degree", () => {
    const omml = ommlOf("<math><msqrt><mi>x</mi></msqrt></math>");
    expect(omml).toContain("<m:rad>");
    expect(omml).toContain('<m:degHide m:val="1"/>');
  });

  it("display math is wrapped in m:oMathPara", () => {
    const omml = mathmlToOmml(parseMathml('<math display="block"><mi>x</mi></math>'));
    expect(omml.startsWith("<m:oMathPara><m:oMath>")).toBe(true);
  });

  it("n-ary sum emits m:nary with the operator char", () => {
    // Build via AST round-trip from OMML below; here just assert the emit shape.
    const eq: MathEquation = {
      display: false,
      root: {
        type: "row",
        children: [
          {
            type: "nary",
            op: "∑",
            sub: { type: "row", children: [{ type: "ident", text: "i" }] },
            sup: { type: "ident", text: "n" },
            body: { type: "ident", text: "i" },
          },
        ],
      },
    };
    const omml = mathmlToOmml(eq);
    expect(omml).toContain("<m:nary>");
    expect(omml).toContain('<m:chr m:val="∑"/>');
  });

  it("phantom emits m:phant (invisible-spacing wrapper, not just its child)", () => {
    const omml = ommlOf("<math><mphantom><mi>x</mi></mphantom></math>");
    expect(omml).toContain("<m:phant>");
    expect(omml).toContain('<m:show m:val="0"/>');
    expect(omml).toContain("<m:e>");
  });

  it("styled number emits its alphanumeric run style (m:scr)", () => {
    expect(ommlOf('<math><mn mathvariant="double-struck">1</mn></math>')).toContain(
      '<m:scr m:val="double-struck"/>',
    );
    expect(ommlOf('<math><mn mathvariant="monospace">0</mn></math>')).toContain(
      '<m:scr m:val="monospace"/>',
    );
    // A plain number stays plain (no scr, just m:sty="p").
    const plain = ommlOf("<math><mn>2</mn></math>");
    expect(plain).not.toContain("<m:scr");
    expect(plain).toContain('<m:sty m:val="p"/>');
  });
});

describe("OMML -> AST -> OMML round-trip (import then re-export)", () => {
  const roundtrip = (omml: string): string => {
    const root = ommlToMathml(firstEl(omml));
    return mathmlToOmml({ root, display: false });
  };

  it("fraction survives", () => {
    const omml =
      "<m:oMath><m:f><m:num><m:r><m:t>1</m:t></m:r></m:num>" +
      "<m:den><m:r><m:t>2</m:t></m:r></m:den></m:f></m:oMath>";
    const back = roundtrip(omml);
    expect(back).toContain("<m:f>");
    expect(back).toContain("<m:num>");
    expect(back).toContain("<m:den>");
  });

  it("classifies digits as numbers and letters as identifiers", () => {
    const root = ommlToMathml(
      firstEl("<m:oMath><m:r><m:t>x</m:t></m:r><m:r><m:t>2</m:t></m:r></m:oMath>"),
    );
    expect(root.children[0]).toMatchObject({ type: "ident", text: "x" });
    expect(root.children[1]).toMatchObject({ type: "number", text: "2" });
  });

  it("takes what was typed in one go apart, as Word shows it", () => {
    const run = (text: string, rPr = "") => ommlToMathml(firstEl(`<m:oMath><m:r>${rPr}<m:t xml:space="preserve">${text}</m:t></m:r></m:oMath>`)).children;
    expect(run("2ab+1.5=x")).toEqual([
      { type: "number", text: "2" }, { type: "ident", text: "a" }, { type: "ident", text: "b" }, { type: "op", text: "+" },
      { type: "number", text: "1.5" }, { type: "op", text: "=" }, { type: "ident", text: "x" },
    ]);
    // Upright letters are a name, and normal text stays whole, with its spaces.
    expect(run("sin", '<m:rPr><m:sty m:val="p"/></m:rPr>')).toEqual([{ type: "ident", text: "sin", variant: "normal" }]);
    expect(run("if x > 0", "<m:rPr><m:nor/></m:rPr>")).toEqual([{ type: "text", text: "if x > 0" }]);
  });

  it("keeps normal text, and names of several letters upright", () => {
    const again = (mathml: string) => ommlToMathml(firstEl(ommlOf(mathml))).children;
    expect(again("<math><mtext>if x &gt; 0</mtext></math>")).toEqual([{ type: "text", text: "if x > 0" }]);
    expect(again("<math><mi>rank</mi></math>")).toEqual([{ type: "ident", text: "rank", variant: "normal" }]);
  });

  it("shows a fraction in one line with its stroke", () => {
    const [n] = ommlToMathml(firstEl('<m:oMath><m:f><m:fPr><m:type m:val="lin"/></m:fPr><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f></m:oMath>')).children;
    expect(mathToPlainText(n!)).toBe("a/b");
  });

  it("classifies operator characters as operators", () => {
    const root = ommlToMathml(firstEl("<m:oMath><m:r><m:t>+</m:t></m:r></m:oMath>"));
    expect(root.children[0]).toMatchObject({ type: "op", text: "+" });
  });

  it("n-ary integral survives with its operator and bounds", () => {
    const omml =
      "<m:oMath><m:nary><m:naryPr><m:chr m:val=\"∫\"/></m:naryPr>" +
      "<m:sub><m:r><m:t>0</m:t></m:r></m:sub><m:sup><m:r><m:t>1</m:t></m:r></m:sup>" +
      "<m:e><m:r><m:t>f</m:t></m:r></m:e></m:nary></m:oMath>";
    const root = ommlToMathml(firstEl(omml));
    expect(root.children[0]).toMatchObject({ type: "nary", op: "∫" });
    const back = mathmlToOmml({ root, display: false });
    expect(back).toContain('<m:chr m:val="∫"/>');
    expect(back).toContain("<m:sub>");
    expect(back).toContain("<m:sup>");
  });

  it("delimiter (fences) survives with begChr/endChr", () => {
    const omml =
      "<m:oMath><m:d><m:dPr><m:begChr m:val=\"[\"/><m:endChr m:val=\"]\"/></m:dPr>" +
      "<m:e><m:r><m:t>x</m:t></m:r></m:e></m:d></m:oMath>";
    const root = ommlToMathml(firstEl(omml));
    expect(root.children[0]).toMatchObject({ type: "fenced", open: "[", close: "]" });
  });

  it("multi-operand delimiter materializes the separator glyph (#18)", () => {
    // A tuple `(a,b)`: two `m:e` operands, comma in `m:sepChr`. The separator
    // must come back as a real `op` node, not vanish into `fenced.separators`.
    const omml =
      "<m:oMath><m:d><m:dPr><m:begChr m:val=\"(\"/><m:endChr m:val=\")\"/><m:sepChr m:val=\",\"/></m:dPr>" +
      "<m:e><m:r><m:t>a</m:t></m:r></m:e><m:e><m:r><m:t>b</m:t></m:r></m:e></m:d></m:oMath>";
    const root = ommlToMathml(firstEl(omml));
    expect(root.children[0]).toMatchObject({
      type: "fenced",
      open: "(",
      close: ")",
      child: {
        type: "row",
        children: [
          { type: "row", children: [{ type: "ident", text: "a" }] },
          { type: "op", text: "," },
          { type: "row", children: [{ type: "ident", text: "b" }] },
        ],
      },
    });
    // The unused `separators` field is no longer set on OMML import.
    expect(root.children[0]).not.toHaveProperty("separators");
    // The comma round-trips back into the OMML as a literal operator run.
    const back = mathmlToOmml({ root, display: false });
    expect(back).toContain("<m:t>,</m:t>");
  });

  it("multi-operand delimiter has the separator of Word, a bar, when m:sepChr is absent (#18)", () => {
    const omml =
      "<m:oMath><m:d><m:dPr><m:begChr m:val=\"(\"/><m:endChr m:val=\")\"/></m:dPr>" +
      "<m:e><m:r><m:t>a</m:t></m:r></m:e><m:e><m:r><m:t>b</m:t></m:r></m:e></m:d></m:oMath>";
    const root = ommlToMathml(firstEl(omml));
    expect(root.children[0]).toMatchObject({
      type: "fenced",
      child: { type: "row", children: [{}, { type: "op", text: "|" }, {}] },
    });
  });

  it("multi-operand delimiter with an empty m:sepChr inserts no separator (#18)", () => {
    // An explicit empty `m:sepChr` means "no separator" — operands stay adjacent.
    const omml =
      "<m:oMath><m:d><m:dPr><m:begChr m:val=\"(\"/><m:endChr m:val=\")\"/><m:sepChr m:val=\"\"/></m:dPr>" +
      "<m:e><m:r><m:t>a</m:t></m:r></m:e><m:e><m:r><m:t>b</m:t></m:r></m:e></m:d></m:oMath>";
    const root = ommlToMathml(firstEl(omml));
    expect(root.children[0]).toMatchObject({
      type: "fenced",
      child: {
        type: "row",
        children: [
          { type: "row", children: [{ type: "ident", text: "a" }] },
          { type: "row", children: [{ type: "ident", text: "b" }] },
        ],
      },
    });
    // No operator nodes were inserted between the operands.
    const child = (root.children[0] as { child: { children: { type: string }[] } }).child;
    expect(child.children).toHaveLength(2);
    expect(child.children.some((c) => c.type === "op")).toBe(false);
  });

  it("multi-operand delimiter cycles a multi-character m:sepChr (#18)", () => {
    // Three operands with a two-char separator: the chars cycle `;`, `,`, `;`…
    const omml =
      "<m:oMath><m:d><m:dPr><m:begChr m:val=\"(\"/><m:endChr m:val=\")\"/><m:sepChr m:val=\";,\"/></m:dPr>" +
      "<m:e><m:r><m:t>a</m:t></m:r></m:e><m:e><m:r><m:t>b</m:t></m:r></m:e>" +
      "<m:e><m:r><m:t>c</m:t></m:r></m:e></m:d></m:oMath>";
    const root = ommlToMathml(firstEl(omml));
    expect(root.children[0]).toMatchObject({
      type: "fenced",
      child: {
        type: "row",
        children: [
          { type: "row", children: [{ type: "ident", text: "a" }] },
          { type: "op", text: ";" },
          { type: "row", children: [{ type: "ident", text: "b" }] },
          { type: "op", text: "," },
          { type: "row", children: [{ type: "ident", text: "c" }] },
        ],
      },
    });
  });

  // ── #11 fidelity gaps ──────────────────────────────────────────────────────

  it("munderover round-trips (nested limUpp/limLow collapses back to one limit)", () => {
    const eq = parseMathml("<math><munderover><mi>x</mi><mn>1</mn><mn>2</mn></munderover></math>");
    const root = ommlToMathml(firstEl(mathmlToOmml(eq)));
    expect(root.children[0]).toMatchObject({
      type: "limit",
      under: { children: [{ type: "number", text: "1" }] },
      over: { children: [{ type: "number", text: "2" }] },
    });
    // Merged, not left nested: the base is the identifier, not another limit.
    const lim = root.children[0] as { base: { type: string } };
    expect(lim.base.type).not.toBe("limit");
    expect(JSON.stringify(lim.base)).toContain('"x"');
  });

  it("double-struck identifier round-trips via m:scr", () => {
    const omml = mathmlToOmml(parseMathml('<math><mi mathvariant="double-struck">R</mi></math>'));
    expect(omml).toContain('<m:scr m:val="double-struck"/>');
    const root = ommlToMathml(firstEl(omml));
    expect(root.children[0]).toMatchObject({ type: "ident", text: "R", variant: "double-struck" });
  });

  it("fraktur / script / sans-serif / monospace variants survive m:scr", () => {
    const cases: [string, string][] = [
      ["fraktur", "g"],
      ["script", "L"],
      ["sans-serif", "A"],
      ["monospace", "x"],
    ];
    for (const [variant, ch] of cases) {
      const omml = mathmlToOmml(parseMathml(`<math><mi mathvariant="${variant}">${ch}</mi></math>`));
      expect(omml).toContain(`<m:scr m:val="${variant}"/>`);
      expect(ommlToMathml(firstEl(omml)).children[0]).toMatchObject({ type: "ident", text: ch, variant });
    }
  });

  const run = (t: string): string => `<m:r><m:t>${t}</m:t></m:r>`;
  const again = (omml: string): string => mathmlToOmml({ display: false, root: ommlToMathml(firstEl(`<m:oMath>${omml}</m:oMath>`)) });

  it.each([
    ["a bar over", `<m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e>${run("A")}${run("B")}</m:e></m:bar>`],
    ["a bar under", `<m:bar><m:barPr><m:pos m:val="bot"/></m:barPr><m:e>${run("A")}${run("B")}</m:e></m:bar>`],
    ["a brace over", `<m:groupChr><m:groupChrPr><m:chr m:val="⏞"/><m:pos m:val="top"/><m:vertJc m:val="bot"/></m:groupChrPr><m:e>${run("A")}</m:e></m:groupChr>`],
    ["a brace under", `<m:groupChr><m:groupChrPr><m:chr m:val="⏟"/><m:pos m:val="bot"/><m:vertJc m:val="top"/></m:groupChrPr><m:e>${run("A")}</m:e></m:groupChr>`],
    ["a brace over with a limit under", `<m:limLow><m:e><m:groupChr><m:groupChrPr><m:chr m:val="⏞"/><m:pos m:val="top"/><m:vertJc m:val="bot"/></m:groupChrPr><m:e>${run("A")}</m:e></m:groupChr></m:e><m:lim>${run("n")}</m:lim></m:limLow>`],
  ])("%s is saved as Word has it", (_, omml) => {
    expect(again(omml)).toBe(`<m:oMath>${omml}</m:oMath>`);
  });

  it.each([["both", "6", "14"], ["one below", "6", ""], ["one above", "", "14"]])("scripts in front of a letter stay there: %s", (_, sub, sup) => {
    const digits = (t: string): string => t && `<m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>${t}</m:t></m:r>`;
    const omml = `<m:sPre><m:sub>${digits(sub)}</m:sub><m:sup>${digits(sup)}</m:sup><m:e>${run("C")}</m:e></m:sPre>`;
    expect(again(omml)).toBe(`<m:oMath>${omml}</m:oMath>`.replace(/<(m:su[bp])><\/\1>/, "<$1/>"));
  });

  it("accents are those that Word puts over a letter, and a bar over several is a line", () => {
    const saved = (tex: string): string => mathmlToOmml({ root: latexToMath(tex), display: false });
    const signs = ["hat", "tilde", "dot", "ddot", "check", "breve", "acute", "grave", "mathring", "vec", "bar"].map((name) => /<m:chr m:val="(.*?)"/.exec(saved(`\\${name}{x}`))![1]);
    expect(signs.join("")).toBe("\u0302\u0303\u0307\u0308\u030c\u0306\u0301\u0300\u030a\u20d7\u0305");
    expect(saved("\\overline{AB}")).toMatch(/<m:bar><m:barPr><m:pos m:val="top"\/><\/m:barPr><m:e>/);
  });

  it("accents, lines and braces are commands in LaTeX, also those of a Word file", () => {
    const again = (tex: string): string => mathToLatex(ommlToMathml(firstEl(mathmlToOmml({ root: latexToMath(tex), display: false }))));
    for (const tex of ["\\hat{x}", "\\vec{x}", "\\ddot{x}", "\\bar{x}", "\\overline{A B}", "\\underline{A B}"]) expect(again(tex)).toBe(tex);
    expect(again("\\overbrace{a+b}^{n}")).toBe("\\overset{n}{\\overbrace{a + b}}");
    expect(again("\\underbrace{a+b}_{n}")).toBe("\\underset{n}{\\underbrace{a + b}}");
    expect(mathmlToOmml({ root: latexToMath("\\underbrace{a+b}_{n}"), display: false })).toMatch(/<m:limLow><m:e><m:groupChr>.*⏟.*<m:lim>/);
  });

  it("scripts in front stand before a whole function, and not before a sign", () => {
    const saved = (tex: string): string => mathmlToOmml({ root: latexToMath(tex), display: false });
    expect(saved("{}^2\\log x")).toMatch(/<m:sPre>.*<m:e><m:func>.*<\/m:func><\/m:e><\/m:sPre>/);
    expect(saved("A{}_{b} = c")).toMatch(/<m:sSub><m:e><m:r><m:t>A<\/m:t>/);
  });

  it("what is written as LaTeX is read as the same formula", () => {
    const formulas = [`${run("a")}<m:sPre><m:sub>${run("b")}</m:sub><m:sup>${run("c")}</m:sup><m:e>${run("C")}</m:e></m:sPre>`, `<m:bar><m:barPr><m:pos m:val="bot"/></m:barPr><m:e>${run("A")}</m:e></m:bar>${run("x")}`];
    for (const omml of formulas) {
      const tex = mathToLatex(ommlToMathml(firstEl(`<m:oMath>${omml}</m:oMath>`)));
      expect(mathmlToOmml({ root: latexToMath(tex), display: false })).toBe(`<m:oMath>${omml}</m:oMath>`);
    }
  });

  it("what is in brackets on a web page keeps the signs between", () => {
    const said = (attributes: string): string => mathToPlainText(parseMathml(`<math><mfenced${attributes}><mi>a</mi><mi>b</mi><mi>c</mi></mfenced></math>`).root);
    expect([said(""), said(' separators="; |"'), said(' separators=";"'), said(' separators=""')].map((s) => s.replace(/\s/g, ""))).toEqual(["(a,b,c)", "(a;b|c)", "(a;b;c)", "(abc)"]);
  });

  it("brackets are one character in the file, also where a web page has two", () => {
    expect(mathmlToOmml(parseMathml('<math><mfenced open="||" close="||"><mi>x</mi></mfenced></math>'))).toContain('<m:begChr m:val="‖"/>');
  });

  it("a file can't ask for billions of cells", () => {
    const one = `<m:e>${run("&amp;".repeat(3000))}</m:e>`;
    const root = ommlToMathml(firstEl(`<m:oMath><m:eqArr>${one}<m:e>${run("a#1")}</m:e>${"<m:e/>".repeat(3000)}</m:eqArr></m:oMath>`));
    const { rows } = root.children[0] as { rows: unknown[][] };
    expect(rows.reduce((n, r) => n + r.length, 0)).toBeLessThan(10_000);
  });

  it("a brace that an earlier version saved as a small limit is as wide as its base again", () => {
    expect(again(`<m:limLow><m:e>${run("A")}</m:e><m:lim>${run("⏟")}</m:lim></m:limLow>`)).toContain("<m:groupChr>");
  });

  it("a bar that says nothing about its place is below, as in Word", () => {
    for (const props of ["", "<m:barPr/>"])
      expect(ommlToMathml(firstEl(`<m:oMath><m:bar>${props}<m:e>${run("A")}</m:e></m:bar></m:oMath>`)).children[0]).toMatchObject({ type: "limit", under: { type: "op", text: "_" } });
  });

  it("bookmarks, ends of comments and spelling marks are no part of a formula", () => {
    const marks = '<w:bookmarkStart w:id="1" w:name="a"/><w:proofErr w:type="spellStart"/><w:commentRangeEnd w:id="2"/><w:bookmarkEnd w:id="1"/>';
    expect(again(`${marks}${run("A")}${marks}`)).toBe(`<m:oMath>${run("A")}</m:oMath>`);
  });

  it("a phantom shows what it doesn't hide", () => {
    const phantom = (props: string): string => `<m:phant>${props}<m:e>${run("A")}</m:e></m:phant>`;
    for (const props of ["", '<m:phantPr><m:zeroDesc m:val="1"/></m:phantPr>', '<m:phantPr><m:show m:val="1"/></m:phantPr>', "<m:phantPr><m:show/></m:phantPr>"])
      expect(again(phantom(props))).toBe(`<m:oMath>${run("A")}</m:oMath>`);
    expect(again(phantom('<m:phantPr><m:show m:val="0"/></m:phantPr>'))).toContain('<m:show m:val="0"/>');
  });

  it("numbered rows of a web page keep their formulas, with the number at the end", () => {
    const td = (s: string): string => `<mtd>${s}</mtd>`;
    const { root } = parseMathml(`<math><mtable><mlabeledtr>${td("<mtext>(1)</mtext>")}${td("<mi>a</mi>")}${td("<mi>b</mi>")}</mlabeledtr><mtr>${td("<mi>c</mi>")}</mtr></mtable></math>`);
    const [ident, none] = [(text: string) => ({ type: "ident", text }), { type: "row", children: [] }];
    expect(root.children[0]).toMatchObject({ type: "matrix", equations: "numbered", rows: [[ident("a"), ident("b"), { type: "text", text: "(1)" }], [ident("c"), none, none]] });
  });

  it("a whole run of Word in a document stored by 0.13 keeps its slanted letters", () => {
    const saved = (text: string): string => mathmlToOmml({ display: false, root: { type: "row", children: [{ type: "ident", text }] } });
    expect(saved("2x+y=")).toBe(`<m:oMath>${run("2x+y=")}</m:oMath>`);
    for (const name of ["sin", "H2O", "lim sup"]) expect(saved(name)).toContain('<m:sty m:val="p"/>');
    expect(saved("x\u0304")).not.toContain("m:sty");
  });

  it("phantom round-trips through OMML (wrapper preserved, not flattened)", () => {
    const eq = parseMathml("<math><mphantom><mrow><mi>x</mi><mo>+</mo><mn>1</mn></mrow></mphantom></math>");
    const root = ommlToMathml(firstEl(mathmlToOmml(eq)));
    expect(root.children[0]).toMatchObject({ type: "phantom" });
  });

  it("styled number round-trips through OMML via m:scr", () => {
    const eq = parseMathml('<math><mn mathvariant="double-struck">1</mn></math>');
    const root = ommlToMathml(firstEl(mathmlToOmml(eq)));
    expect(root.children[0]).toMatchObject({ type: "number", text: "1", variant: "double-struck" });
  });

  it.each(["b", "bi"])("keeps the signs of a bold run bold, in MathML too (%s)", (sty) => {
    const run = (t: string): string => `<m:r><m:rPr><m:sty m:val="${sty}"/></m:rPr><m:t>${t}</m:t></m:r>`;
    const eq = { root: ommlToMathml(firstEl(`<m:oMath>${run("2a+b=")}</m:oMath>`)), display: false };
    const parts = ["2", "a", "+", "b", "="].map(run).join("");
    expect(mathmlToOmml(eq)).toBe(`<m:oMath>${parts}</m:oMath>`);
    expect(mathmlToOmml(parseMathml(serializeMathml(eq)))).toBe(`<m:oMath>${parts}</m:oMath>`);
  });

  it("italic number survives OMML (explicit m:sty=\"i\", not dropped as default)", () => {
    const omml = mathmlToOmml(parseMathml('<math><mn mathvariant="italic">1</mn></math>'));
    expect(omml).toContain('<m:sty m:val="i"/>');
    const root = ommlToMathml(firstEl(omml));
    expect(root.children[0]).toMatchObject({ type: "number", text: "1", variant: "italic" });
  });

  it("plain digits import without a spurious variant", () => {
    const root = ommlToMathml(firstEl("<m:oMath><m:r><m:rPr><m:sty m:val=\"p\"/></m:rPr><m:t>2</m:t></m:r></m:oMath>"));
    expect(root.children[0]).toMatchObject({ type: "number", text: "2" });
    expect(root.children[0]).not.toHaveProperty("variant");
  });

  it("mspace width survives approximately through OMML", () => {
    const eq = parseMathml('<math><mi>a</mi><mspace width="0.5em"/><mi>b</mi></math>');
    const root = ommlToMathml(firstEl(mathmlToOmml(eq)));
    const space = root.children.find((c) => c.type === "space") as { widthEm?: number } | undefined;
    expect(space).toBeTruthy();
    expect(space!.widthEm).toBeGreaterThan(0);
  });
});

describe("functions and the limits of sums, as Word has them", () => {
  const roundtrip = (omml: string): string => mathmlToOmml({ root: ommlToMathml(firstEl(`<m:oMath>${omml}</m:oMath>`)), display: false });
  const run = (t: string, sty = ""): string => `<m:r>${sty && `<m:rPr><m:sty m:val="${sty}"/></m:rPr>`}<m:t>${t}</m:t></m:r>`;

  it("a function stays one, and nobody sees the sign that says it", () => {
    const func = `<m:func><m:fName>${run("sin", "p")}</m:fName><m:e>${run("x")}</m:e></m:func>`;
    expect(roundtrip(func)).toContain(func);
    const root = ommlToMathml(firstEl(`<m:oMath>${func}</m:oMath>`));
    expect(mathToPlainText(root)).toBe("sinx");
    expect(serializeMathml({ root, display: false })).toContain("<mo>\u2061</mo>");
    expect(mathToLatex(root)).toBe("\\sin x");
    // Written as LaTeX it is the same.
    expect(mathmlToOmml({ root: latexToMath("\\sin x"), display: false })).toContain(func);
    expect(mathmlToOmml({ root: latexToMath("\\sin(x)"), display: false })).not.toContain("m:func");
  });

  it("limits stay around an integral and beside a sum", () => {
    const nary = (chr: string, at: string): string => `<m:nary><m:naryPr><m:chr m:val="${chr}"/><m:limLoc m:val="${at}"/></m:naryPr><m:sub>${run("a")}</m:sub><m:sup>${run("b")}</m:sup><m:e>${run("x")}</m:e></m:nary>`;
    for (const [chr, at] of [["∫", "undOvr"], ["∑", "subSup"]] as const) expect(roundtrip(nary(chr, at))).toContain(nary(chr, at));
    for (const [chr, at] of [["∫", "subSup"], ["∑", "undOvr"]] as const) expect(ommlToMathml(firstEl(`<m:oMath>${nary(chr, at)}</m:oMath>`)).children[0]).not.toHaveProperty("around");
  });
});
