// What a paragraph or a run says about its look is left out where its style says the same, as Word does: then a style that
// is changed in Word changes all of its text. The writer says everything (in the editor a look is not taken from the style
// while painting), and this goes over what it wrote.
//
// A property only goes if it is certain that nothing looks different without it. It stays
// - in a table whose style says something about it: that comes before the style of the paragraph,
// - where several levels switch something on that two of them switch off again (ECMA-376 §17.7.3),
// - where nothing says it and programs differ in what they take then, as for the size and the font,
// - where the style is unknown, and where a paragraph's style or end is a suggestion, which may be refused.
import { applyTintShade, themeColor, themeFont, parseThemeXml, EMPTY_THEME, type Theme } from "../../import/docx/theme";

/** An element as it is written. */
interface Said { tag: string; xml: string }
type Attributes = Record<string, string>;

/** The elements next to each other in `xml`. */
function elementsIn(xml: string): Said[] {
  const out: Said[] = [];
  const open = /<(\/?)([\w:]+)[^>]*?(\/?)>/g;
  let [depth, from, tag] = [0, 0, ""];
  for (let m = open.exec(xml); m; m = open.exec(xml)) {
    if (depth === 0 && !m[1]) [from, tag] = [m.index, m[2]!];
    depth += m[1] ? -1 : m[3] ? 0 : 1;
    if (depth === 0) out.push({ tag, xml: xml.slice(from, open.lastIndex) });
  }
  return out;
}
/** What is in the element that starts at `at`, and where it ends. */
function within(xml: string, at: number, tag: string): { inner: string; end: number } {
  const start = xml.indexOf(">", at) + 1;
  if (xml[start - 2] === "/") return { inner: "", end: start };
  const tags = new RegExp(`<(/?)${tag}(?: [^>]*?)?(/?)>`, "g");
  tags.lastIndex = start;
  let depth = 1;
  for (let m = tags.exec(xml); m; m = tags.exec(xml)) {
    depth += m[1] ? -1 : m[2] ? 0 : 1;
    if (depth === 0) return { inner: xml.slice(start, m.index), end: tags.lastIndex };
  }
  return { inner: xml.slice(start), end: xml.length };
}
const attributesOf = (xml: string): Attributes => Object.fromEntries([...xml.slice(0, xml.indexOf(">")).matchAll(/ ([\w:]+)="([^"]*)"/g)].map((m) => [m[1]!, m[2]!]));
const childOf = (elements: readonly Said[], tag: string): string => {
  const found = elements.find((e) => e.tag === tag);
  return found ? within(found.xml, 0, tag).inner : "";
};
const isOn = (xml: string): boolean => !/ w:val="(?:0|false|none|off)"/.test(xml);

/** What one level says: the defaults, or a style with those it is based on. The nearest comes last. */
type Level = Map<string, string[]>;
function levelOf(all: readonly string[], below?: Level): Level {
  const level: Level = new Map(below);
  for (const inner of all) for (const { tag, xml } of elementsIn(inner)) level.set(tag, [...(level.get(tag) ?? []), xml]);
  return level;
}

interface Levels { run: Level; para: Level; list: boolean }
const NOTHING: Levels = { run: new Map(), para: new Map(), list: false };

/** Those that two levels together switch off again. */
const TOGGLES = new Set(["w:b", "w:bCs", "w:i", "w:iCs", "w:caps", "w:smallCaps", "w:strike", "w:vanish", "w:outline", "w:shadow", "w:emboss", "w:imprint"]);
/** Of these, readers that don't count them take the nearest. */
const SOMETIMES = new Set(["w:outline", "w:shadow", "w:emboss", "w:imprint"]);
/** What counts where nothing says it, in every program. */
const UNSAID: Record<string, string> = { "w:b": "0", "w:bCs": "0", "w:i": "0", "w:iCs": "0", "w:strike": "0", "w:u": "none", "w:color": "auto", "w:jc": "left", "w:kern": "0" };
/** Elements that are written as a whole or not at all. Of any other, and of these where it can't be told, all stays. */
const WHOLE = new Set([
  "w:dstrike", "w:sz", "w:szCs", "w:spacing", "w:w", "w:position", "w:em", "w:lang", "w:noProof", "w:snapToGrid", "w:highlight", "w:shd", "w:vertAlign",
  "w:keepNext", "w:keepLines", "w:pageBreakBefore", "w:widowControl", "w:contextualSpacing", "w:suppressLineNumbers", "w:mirrorIndents", "w:adjustRightInd", "w:suppressAutoHyphens",
  "w:kinsoku", "w:wordWrap", "w:overflowPunct", "w:topLinePunct", "w:autoSpaceDE", "w:autoSpaceDN", "w:textAlignment", "w:outlineLvl", "w:tabs", "w:pBdr",
]);
/** Of these, styles that are based on each other add up. */
const ADDING = new Set(["w:tabs", "w:pBdr"]);
/** Attributes that go together, with what counts where nothing says them. */
const APART: Record<"w:spacing" | "w:ind", { names: readonly string[]; unsaid: Attributes }[]> = {
  "w:spacing": [
    { names: ["w:before"], unsaid: { "w:before": "0" } }, { names: ["w:after"], unsaid: { "w:after": "0" } },
    { names: ["w:line", "w:lineRule"], unsaid: { "w:line": "240", "w:lineRule": "auto" } },
    { names: ["w:beforeAutospacing"], unsaid: {} }, { names: ["w:afterAutospacing"], unsaid: {} },
  ],
  "w:ind": [
    { names: ["w:left"], unsaid: { "w:left": "0" } }, { names: ["w:right"], unsaid: { "w:right": "0" } },
    { names: ["w:firstLine", "w:hanging"], unsaid: {} },
  ],
};
const FONTS = [["w:ascii", "w:asciiTheme"], ["w:hAnsi", "w:hAnsiTheme"], ["w:cs", "w:cstheme"], ["w:eastAsia", "w:eastAsiaTheme"]] as const;

const sameAttributes = (a: Attributes, b: Attributes): boolean => {
  const keys = Object.keys(a);
  return keys.length === Object.keys(b).length && keys.every((k) => a[k] === b[k]);
};
const element = (tag: string, attributes: Attributes): string => (Object.keys(attributes).length > 0 ? `<${tag}${Object.entries(attributes).map(([k, v]) => ` ${k}="${v}"`).join("")}/>` : "");

interface StyleText { type: string; basedOn?: string | undefined; run: string; para: string; all: string; isDefault: boolean }

/** What a table's style says anything about, or `undefined` for text outside of tables. */
interface Around { tags: ReadonlySet<string>; shaded: boolean }

export class OwnLook {
  private readonly styles = new Map<string, StyleText>();
  private readonly defaults: { run: Level; para: Level };
  private readonly defaultOf: Partial<Record<string, string>> = {};
  private readonly theme: Theme;
  private readonly levels = new Map<string, Levels | undefined>();
  private readonly known = new Map<string, string>();

  constructor(stylesXml: string, themeXml: string | undefined, private readonly coloredPage: boolean) {
    this.theme = themeXml === undefined ? EMPTY_THEME : parseThemeXml(themeXml);
    const root = elementsIn(stylesXml.replace(/^<\?[^>]*\?>\s*/, "")).find((e) => e.tag === "w:styles");
    const all = root ? elementsIn(within(root.xml, 0, "w:styles").inner) : [];
    const defaults = elementsIn(childOf(all, "w:docDefaults"));
    this.defaults = { run: levelOf([childOf(elementsIn(childOf(defaults, "w:rPrDefault")), "w:rPr")]), para: levelOf([childOf(elementsIn(childOf(defaults, "w:pPrDefault")), "w:pPr")]) };
    for (const { tag, xml } of all) {
      if (tag !== "w:style") continue;
      const { "w:styleId": id, "w:type": type, "w:default": isDefault } = attributesOf(xml);
      if (!id || !type) continue;
      const parts = elementsIn(within(xml, 0, "w:style").inner);
      const basedOn = parts.find((p) => p.tag === "w:basedOn");
      this.styles.set(id, { type, basedOn: basedOn && attributesOf(basedOn.xml)["w:val"], run: childOf(parts, "w:rPr"), para: childOf(parts, "w:pPr"), all: xml, isDefault: isDefault === "1" });
      if (isDefault === "1") this.defaultOf[type] = id;
    }
  }

  /** `xml`, a part of the document, without what its styles say anyway. */
  apply(xml: string): string {
    const paragraphs: { style: string | undefined; whole: boolean; shaded: boolean }[] = [];
    const around: Around[] = [];
    let content = "";
    let joined = false; // the paragraph before this one may be joined to it
    let [out, done] = ["", 0];
    const put = (from: number, to: number, text: string): void => {
      out += xml.slice(done, from) + text;
      done = to;
    };
    const tags = /<(\/?)w:(p|r|tbl|txbxContent)(?: [^>]*?)?(\/?)>/g;
    for (let m = tags.exec(xml); m; m = tags.exec(xml)) {
      const [, close, tag, empty] = m;
      if (empty) continue;
      if (close) {
        if (tag === "p") paragraphs.pop();
        else if (tag !== "r") around.pop();
        continue;
      }
      const at = tags.lastIndex;
      if (tag === "tbl") around.push(this.tableAt(xml, m.index, around.at(-1)));
      else if (tag === "txbxContent") around.push({ tags: around.at(-1)?.tags ?? new Set(), shaded: true });
      else if (tag === "p") {
        const pPr = xml.startsWith("<w:pPr>", at) ? within(xml, at, "w:pPr") : undefined;
        const said = pPr ? elementsIn(pPr.inner) : [];
        const own = said.find((e) => e.tag === "w:pStyle");
        const mark = childOf(said, "w:rPr");
        const suggested = said.some((e) => e.tag === "w:pPrChange") || /^(?:<w:(?:ins|del|moveFrom|moveTo) )/.test(mark);
        // The paragraph of a picture or a formula alone doesn't follow the text in the editor either.
        const object = !own && /<(?:w:drawing|w:pict|w:object|m:oMathPara)\b/.test((content = within(xml, m.index, "w:p").inner)) && !content.includes("<w:t");
        const now = { style: own ? attributesOf(own.xml)["w:val"] : this.defaultOf["paragraph"], whole: suggested || joined || object || (own !== undefined && this.styles.get(attributesOf(own.xml)["w:val"] ?? "")?.type !== "paragraph"), shaded: said.some((e) => e.tag === "w:shd") };
        joined = suggested;
        paragraphs.push(now);
        const ind = object && !suggested && !joined ? said.find((e) => e.tag === "w:ind") : undefined;
        const levels = this.levelsOf(now.style);
        if (pPr && ind && levels && !levels.list && !around.at(-1)?.tags.has("w:ind")) {
          // Its indent isn't said where no style has one.
          put(at, pPr.end, `<w:pPr>${said.map((e) => (e === ind ? this.apart("w:ind", e.xml, [this.defaults.para, levels.para]) : e.xml)).join("")}</w:pPr>`);
          tags.lastIndex = pPr.end;
        }
        if (!pPr || now.whole) continue;
        const inner = this.paragraph(said, now.style, around.at(-1));
        put(at, pPr.end, inner === "" ? "" : `<w:pPr>${inner}</w:pPr>`);
        tags.lastIndex = pPr.end;
      } else if (xml.startsWith("<w:rPr>", at)) {
        const rPr = within(xml, at, "w:rPr");
        const now = paragraphs.at(-1);
        if (now && !now.whole) {
          const inner = this.run(rPr.inner, now.style, around.at(-1), now.shaded);
          put(at, rPr.end, inner === "" ? "" : `<w:rPr>${inner}</w:rPr>`);
        }
        tags.lastIndex = rPr.end;
      }
    }
    return out + xml.slice(done);
  }

  private tableAt(xml: string, at: number, outer: Around | undefined): Around {
    const { inner } = within(xml, at, "w:tbl");
    const named = /^<w:tblPr><w:tblStyle w:val="([^"]*)"/.exec(inner)?.[1];
    const tags = new Set(outer?.tags);
    let shaded = outer?.shaded === true || isShaded(inner);
    for (const first of new Set([named, this.defaultOf["table"]])) {
      const seen = new Set<string>();
      for (let id = first; id !== undefined && !seen.has(id); id = this.styles.get(id)?.basedOn) {
        seen.add(id);
        const style = this.styles.get(id);
        if (!style) continue;
        for (const [, tag] of style.all.matchAll(/<(w:\w+)/g)) tags.add(tag!);
        shaded ||= isShaded(style.all);
      }
    }
    return { tags, shaded };
  }

  private levelsOf(id: string | undefined): Levels | undefined {
    if (id === undefined) return NOTHING;
    if (this.levels.has(id)) return this.levels.get(id);
    // From the one that it is based on last, so that a long chain is gone through once.
    const chain: string[] = [];
    let at: string | undefined = id;
    for (; at !== undefined && !this.levels.has(at) && !chain.includes(at); at = this.styles.get(at)?.basedOn) chain.push(at);
    // What styles say that are based on each other in a circle depends on where one starts.
    let level: Levels | undefined = at === undefined ? NOTHING : chain.includes(at) ? undefined : this.levels.get(at);
    for (const next of chain.reverse()) {
      const style = this.styles.get(next);
      level = level && style && { run: levelOf([style.run], level.run), para: levelOf([style.para], level.para), list: level.list || style.para.includes("<w:numPr") };
      this.levels.set(next, level);
    }
    return level;
  }

  private paragraph(said: readonly Said[], style: string | undefined, around: Around | undefined): string {
    const level = this.levelsOf(style);
    const levels = level && [this.defaults.para, level.para];
    // The indents of numbers and of paragraphs count in another order.
    const numbered = level?.list === true || said.some((e) => e.tag === "w:numPr");
    const turned = said.some((e) => e.tag === "w:bidi") || levels?.some((l) => l.has("w:bidi"));
    const shaded = said.some((e) => e.tag === "w:shd") || level?.para.has("w:shd") === true;
    return said.map(({ tag, xml }) => {
      if (tag === "w:rPr") {
        const inner = this.run(within(xml, 0, tag).inner, style, around, shaded);
        return inner === "" ? "" : `<w:rPr>${inner}</w:rPr>`;
      }
      if (!levels || around?.tags.has(tag) || (tag === "w:ind" && numbered) || (tag === "w:jc" && turned)) return xml;
      return tag === "w:spacing" || tag === "w:ind" ? this.apart(tag, xml, levels) : this.said(tag, xml, levels) ? "" : xml;
    }).join("");
  }

  private run(inner: string, style: string | undefined, around: Around | undefined, shaded = false): string {
    const key = `${style} ${shaded} ${around?.shaded} ${around ? [...around.tags].join() : ""} ${inner}`;
    const known = this.known.get(key);
    if (known !== undefined) return known;
    const said = elementsIn(inner);
    const own = said.find((e) => e.tag === "w:rStyle");
    const named = own && attributesOf(own.xml)["w:val"];
    const [para, char] = [this.levelsOf(style), named !== undefined && this.styles.get(named)?.type === "character" ? this.levelsOf(named) : undefined];
    let out = inner;
    if (para && (!own || char) && !said.some((e) => e.tag === "w:rPrChange")) {
      const levels = [this.defaults.run, para.run, ...(char ? [char.run] : [])];
      const plain = this.levelsOf(this.defaultOf["character"]);
      const onColor = this.coloredPage || shaded || around?.shaded === true || para.para.has("w:shd") || said.some((e) => e.tag === "w:shd" || e.tag === "w:highlight") || levels.some((l) => l.has("w:shd") || l.has("w:highlight"));
      out = said.map(({ tag, xml }) => {
        if (around?.tags.has(tag) || plain?.run.has(tag)) return xml;
        if (tag === "w:rFonts") return this.fonts(xml, levels);
        return this.said(tag, xml, levels, onColor) ? "" : xml;
      }).join("");
    }
    this.known.set(key, out);
    return out;
  }

  /** Whether the levels say the same as `xml`. `onColor`: where black text and text of no colour may not look the same. */
  private said(tag: string, xml: string, levels: readonly Level[], onColor = false): boolean {
    const all = levels.map((l) => l.get(tag) ?? []);
    const last = all.flat().at(-1);
    if (TOGGLES.has(tag)) {
      // The defaults aren't one of the levels that are counted, or are, depending on who reads it.
      if (all[0]!.length > 0 || all.filter((s) => s.length > 0 && isOn(s.at(-1)!)).length > 1) return false;
      if (SOMETIMES.has(tag) && all.flat().length > 1) return false;
      if (last === undefined) return tag in UNSAID && !isOn(xml);
      return all.some((s) => s.length > 0 && isOn(s.at(-1)!)) === isOn(xml);
    }
    const now = attributesOf(xml);
    if (tag in UNSAID) {
      const was = last === undefined ? { "w:val": UNSAID[tag]! } : attributesOf(last);
      if (tag === "w:color") {
        if (Object.keys(now).length > 1 || now["w:val"] === undefined) return false;
        const auto = was["w:val"] === undefined || was["w:val"] === "auto";
        if (auto) return !onColor && was["w:themeColor"] === undefined && now["w:val"] === "000000";
        // Word takes the color of the theme, others the one beside it, which may be an older one.
        const named = was["w:themeColor"];
        const base = named === undefined ? was["w:val"] : themeColor(this.theme, named);
        return base !== undefined && now["w:val"].toLowerCase() === was["w:val"]!.toLowerCase() && now["w:val"].toLowerCase() === (named === undefined ? base : applyTintShade(base, was["w:themeTint"], was["w:themeShade"])).toLowerCase();
      }
      if (tag === "w:jc") return now["w:val"] === (was["w:val"] === "start" ? "left" : was["w:val"] === "end" ? "right" : was["w:val"]);
      return sameAttributes(now, was);
    }
    if (last === undefined || !WHOLE.has(tag)) return false;
    if (ADDING.has(tag)) return all.flat().length === 1 && last === xml;
    return last.endsWith("/>") && xml.endsWith("/>") && (sameAttributes(now, attributesOf(last)) || (Object.keys({ ...now, ...attributesOf(last) }).every((k) => k === "w:val") && isSwitch(xml) && isSwitch(last) && isOn(xml) === isOn(last)));
  }

  /** What is left of an element whose attributes are told one by one. */
  private apart(tag: "w:spacing" | "w:ind", xml: string, levels: readonly Level[]): string {
    const now = attributesOf(xml);
    const was: Attributes = {};
    for (const said of levels.flatMap((l) => l.get(tag) ?? [])) {
      const next = attributesOf(said);
      // A hanging first line takes the place of one that is further in.
      if ("w:firstLine" in next || "w:hanging" in next) for (const k of ["w:firstLine", "w:hanging"]) delete was[k];
      Object.assign(was, next);
    }
    const groups = APART[tag];
    const names = new Set(groups.flatMap((g) => g.names));
    if (![...Object.keys(now), ...Object.keys(was)].every((k) => names.has(k))) return xml;
    for (const { names: together, unsaid } of groups) {
      const mine = together.filter((k) => k in now);
      if (mine.length === 0) continue;
      if (mine.join() === "w:firstLine" && now["w:firstLine"] === "0" && !together.some((k) => k in was)) delete now["w:firstLine"];
      const before = together.some((k) => k in was) ? { ...Object.fromEntries(Object.entries(unsaid).filter(([k]) => k === "w:lineRule")), ...was } : unsaid;
      if (together.every((k) => now[k] === before[k])) for (const k of mine) delete now[k];
    }
    return element(tag, now);
  }

  private fonts(xml: string, levels: readonly Level[]): string {
    const now = attributesOf(xml);
    const was: Attributes = {};
    for (const said of levels.flatMap((l) => l.get("w:rFonts") ?? [])) {
      const next = attributesOf(said);
      for (const [name, theme] of FONTS) if (name in next || theme in next) { delete was[name]; delete was[theme]; }
      Object.assign(was, next);
    }
    for (const [name, theme] of FONTS) {
      // Where a reference and another name are both there, not every program takes the same.
      const named = was[theme] !== undefined ? themeFont(this.theme, was[theme]!) : was[name];
      const font = was[name] === undefined || was[name] === named ? named : undefined;
      if (theme in now ? now[theme] === was[theme] && now[name] === was[name] : name in now && now[name] === font) { delete now[name]; delete now[theme]; }
    }
    return element("w:rFonts", now);
  }
}

const isSwitch = (xml: string): boolean => !/ w:val="(?!(?:0|1|true|false|on|off)")/.test(xml);
const isShaded = (xml: string): boolean => /<w:shd [^>]*w:fill="(?!auto")/.test(xml) || / w:themeFill/.test(xml);
