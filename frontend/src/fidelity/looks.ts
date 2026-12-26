// What Word lays a file out with: the properties in effect for every paragraph, character,
// table, picture and section once the defaults, styles and numbering are applied. Two files
// that agree in all of this have the same lines and pages, however differently they say it.
// It resolves them on its own, not with the importer, whose mistakes it is there to find.
import { activeConds, cellCondFlags, type CellCondFlags } from "@cw/shared";
import { strFromU8, unzipSync } from "fflate";
import { attr, children, el, els, parseXml, val, type XmlNode } from "../import/docx/xml";

type Props = Record<string, string>;
/** A paragraph, table, row, cell or section, in the order of the text. */
interface Item {
  kind: "p" | "tbl" | "tr" | "tc" | "sect" | "settings";
  text: string;
  props: Props;
  /** For each character of the text, what it is set in. */
  chars: Props[];
}

const TOGGLES = ["b", "bCs", "i", "iCs", "caps", "smallCaps", "vanish"];
const RUN_VALUES = ["spacing", "w", "kern", "position", "vertAlign", "fitText"];
const PARA_SWITCHES: Record<string, string> = {
  keepNext: "0", keepLines: "0", pageBreakBefore: "0", widowControl: "1", contextualSpacing: "0", mirrorIndents: "0", suppressAutoHyphens: "0", bidi: "0",
  snapToGrid: "1", adjustRightInd: "1", kinsoku: "1", wordWrap: "1", overflowPunct: "1", topLinePunct: "0", autoSpaceDE: "1", autoSpaceDN: "1", suppressLineNumbers: "0",
};
const COMPLEX = /[\u0590-\u08ff\u0e00-\u0eff\ufb1d-\ufdff\ufe70-\ufefc]/;
/** What it is if nothing says so. */
const NONE: Props = {
  ...PARA_SWITCHES, before: "0", after: "0", line: "240", lineRule: "auto", beforeAuto: "0", afterAuto: "0", left: "0", right: "0", first: "0", jc: "left", textAlignment: "auto", numId: "0",
  sz: "20", szCs: "20", ascii: "Times New Roman", hAnsi: "Times New Roman", spacing: "0", w: "100", kern: "0", position: "0", vertAlign: "baseline", ...Object.fromEntries(TOGGLES.map((t) => [t, "0"])),
  tblLayout: "autofit", tblInd: "0", cellSpacing: "0", cantSplit: "0", tblHeader: "0", vAlign: "top", noWrap: "0", gridSpan: "1", hRule: "auto", textDirection: "lrTb",
  width: "12240", height: "15840", "page.top": "1440", "page.right": "1440", "page.bottom": "1440", "page.left": "1440",
  "mar.top": "0", "mar.bottom": "0", "mar.left": "0", "mar.right": "0", bidiVisual: "0", defaultTabStop: "val=720", type: "nextPage", titlePg: "0", header: "720", footer: "720", gutter: "0", cols: "1", colSpace: "720", equalWidth: "1", orient: "portrait",
};

const on = (n: XmlNode): string => (["0", "false", "off"].includes(attr(n, "w:val") ?? "1") ? "0" : "1");
const local = (tag: string): string => tag.replace(/^\w+:/, "");
const attrsOf = (n: XmlNode | undefined): string => (n ? Object.keys(n.attributes).filter((k) => !/rsid|^xmlns/.test(k)).sort().map((k) => `${local(k)}=${attr(n, k)}`).join(" ") : "");

function fileOf(bytes: Uint8Array): (name: string) => XmlNode | undefined {
  const parts = unzipSync(bytes);
  return (name) => (parts[name] ? parseXml(strFromU8(parts[name]!).replace(/^\ufeff/, ""), name).find((n) => !n.tagName.startsWith("?")) : undefined);
}

/** A paragraph with a page or column break in it is here two, the second of which says so. */
function unbroken(item: Item): Item[] {
  const parts = item.text.split(/([\f\u001d])/);
  if (item.kind !== "p" || parts.length === 1) return [item];
  const out: Item[] = [];
  let at = 0;
  for (let i = 0; i < parts.length; i += 2) {
    const text = parts[i]!;
    const how = parts[i - 1] === "\f" ? { pageBreakBefore: "1" } : i > 0 ? { columnBreakBefore: "1" } : {};
    out.push({ ...item, text, chars: item.chars.slice(at, at + text.length), props: { ...item.props, ...how, ...(i > 0 ? { before: "0" } : {}), ...(i < parts.length - 1 ? { after: "0" } : {}) } });
    at += text.length + 1;
  }
  return out;
}

function look(bytes: Uint8Array): { items: Item[]; bands: Map<string, Item[]> } {
  const file = fileOf(bytes);
  const targets = (part: string): Map<string, string> => new Map(children(file(part.replace(/([^/]+)$/, "_rels/$1.rels")) ?? ({ children: [] } as never)).map((r) => [attr(r, "Id")!, attr(r, "Target")!.replace(/^\//, "").replace(/^(?!word\/)/, "word/")]));
  const rels = targets("word/document.xml");
  const named = (kind: string): XmlNode | undefined => { const at = [...rels.values()].find((t) => new RegExp(`word/${kind}\\d*\\.xml$`).test(t)); return at ? file(at) : undefined; };
  const theme = file([...rels.values()].find((t) => t.includes("theme/")) ?? "");
  const themeFont = (name: string): string => {
    const fonts = el(el(theme ?? ({ children: [] } as never), "a:themeElements") ?? ({ children: [] } as never), "a:fontScheme");
    const slot = fonts && el(fonts, name.startsWith("major") ? "a:majorFont" : "a:minorFont");
    return (slot && attr(el(slot, /Bidi$/.test(name) ? "a:cs" : /EastAsia$/.test(name) ? "a:ea" : "a:latin") ?? slot, "typeface")) || "";
  };

  const runProps = (rPr: XmlNode | undefined): Props => {
    const out: Props = {};
    for (const c of rPr ? children(rPr) : []) {
      const t = local(c.tagName);
      if (t === "rFonts") for (const slot of ["ascii", "hAnsi", "cs", "eastAsia"]) {
        const byTheme = attr(c, slot === "cs" ? "w:cstheme" : `w:${slot}Theme`);
        const font = (byTheme && themeFont(byTheme)) || attr(c, `w:${slot}`);
        if (font) out[slot] = font;
      } else if (TOGGLES.includes(t)) out[t] = on(c);
      else if (t === "sz" || t === "szCs" || RUN_VALUES.includes(t)) out[t] = attr(c, "w:val") ?? "";
      else if (t === "lang") { if (attr(c, "w:val")) out.lang = attr(c, "w:val")!; } else if (t === "rtl") out.rtl = on(c);
    }
    return out;
  };
  const paraProps = (pPr: XmlNode | undefined): Props => {
    const out: Props = {};
    for (const c of pPr ? children(pPr) : []) {
      const t = local(c.tagName);
      const take = (to: string, ...names: string[]): void => { for (const n of names) { const v = attr(c, `w:${n}`); if (v !== undefined) { out[to] = v; return; } } };
      if (t in PARA_SWITCHES) out[t] = on(c);
      else if (t === "spacing") {
        take("before", "before"); take("after", "after"); take("line", "line"); take("lineRule", "lineRule");
        if (out.line && !out.lineRule) out.lineRule = "auto";
        for (const side of ["before", "after"]) { const v = attr(c, `w:${side}Autospacing`); if (v !== undefined) out[`${side}Auto`] = ["1", "true", "on"].includes(v) ? "1" : "0"; const lines = attr(c, `w:${side}Lines`); if (lines !== undefined && lines !== "0") out[`${side}Lines`] = lines; }
      } else if (t === "ind") {
        take("left", "left", "start"); take("right", "right", "end"); take("first", "firstLine");
        const hanging = attr(c, "w:hanging"); if (hanging !== undefined) out.first = String(-Number(hanging));
      } else if (t === "jc") out.jc = ({ start: "left", end: "right" } as Props)[attr(c, "w:val") ?? ""] ?? attr(c, "w:val") ?? "";
      else if (t === "textAlignment") out.textAlignment = attr(c, "w:val") ?? "";
      else if (t === "framePr") out.framePr = attrsOf(c);
      else if (t === "tabs") for (const tab of els(c, "w:tab")) out[`tab${attr(tab, "w:pos")}`] = attr(tab, "w:val") === "clear" ? "" : `${({ start: "left", end: "right", num: "left" } as Props)[attr(tab, "w:val") ?? ""] ?? attr(tab, "w:val")} ${attr(tab, "w:leader") ?? "none"}`;
      else if (t === "pBdr") for (const side of ["top", "left", "bottom", "right", "between"]) { const b = el(c, `w:${side}`); out[`bdr.${side}`] = !b || ["nil", "none"].includes(attr(b, "w:val") ?? "") ? "" : `${attr(b, "w:val")} ${attr(b, "w:sz") ?? 0} ${attr(b, "w:space") ?? 0}`; }
      else if (t === "numPr") { out.numId = val(c, "w:numId") ?? out.numId ?? "0"; out.ilvl = val(c, "w:ilvl") ?? "0"; }
    }
    return out;
  };

  const stylesXml = named("styles");
  const styles = new Map(els(stylesXml ?? ({ children: [] } as never), "w:style").map((s) => [attr(s, "w:styleId")!, s]));
  const defaults = stylesXml && el(stylesXml, "w:docDefaults");
  const inside = (n: XmlNode | undefined, ...tags: string[]): XmlNode | undefined => tags.reduce<XmlNode | undefined>((at, t) => at && el(at, t), n);
  const runDefaults: Props = !stylesXml ? { sz: "24" } : runProps(inside(defaults, "w:rPrDefault", "w:rPr"));
  const paraDefaults = paraProps(inside(defaults, "w:pPrDefault", "w:pPr"));
  const ofType = (type: string): XmlNode[] => [...styles.values()].filter((s) => attr(s, "w:type") === type);
  const isDefault = (s: XmlNode): boolean => ["1", "true", "on"].includes(attr(s, "w:default") ?? "");
  const normal = ofType("paragraph").find(isDefault) ?? ofType("paragraph").find((s) => val(s, "w:name")?.toLowerCase() === "normal");
  const normalTable = ofType("table").find(isDefault);
  const chainOf = (id: string | undefined): XmlNode[] => { const out: XmlNode[] = []; for (let s = styles.get(id ?? ""); s && !out.includes(s); s = styles.get(val(s, "w:basedOn") ?? "")) out.unshift(s); return out; };

  const numberingXml = named("numbering");
  const nums = new Map(els(numberingXml ?? ({ children: [] } as never), "w:num").map((n) => [attr(n, "w:numId")!, n]));
  const abstracts = new Map(els(numberingXml ?? ({ children: [] } as never), "w:abstractNum").map((n) => [attr(n, "w:abstractNumId")!, n]));
  const levelOf = (numId: string | undefined, ilvl = "0"): XmlNode | undefined => {
    const num = nums.get(numId ?? "");
    const own = num && els(num, "w:lvlOverride").find((o) => attr(o, "w:ilvl") === ilvl);
    let abstract = num && abstracts.get(val(num, "w:abstractNumId") ?? "");
    const link = abstract && val(abstract, "w:numStyleLink");
    if (link) abstract = [...abstracts.values()].find((a) => val(a, "w:styleLink") === link) ?? abstract;
    return (own && el(own, "w:lvl")) ?? (abstract && els(abstract, "w:lvl").find((l) => attr(l, "w:ilvl") === ilvl));
  };

  const settings = named("settings");
  const old = Number(els(el(settings ?? ({ children: [] } as never), "w:compat") ?? ({ children: [] } as never), "w:compatSetting").find((c) => attr(c, "w:name") === "compatibilityMode")?.attributes["w:val"] ?? 12) < 15;
  /** What a table style says about a cell of it. */
  interface InTable { key: string; para: Props; run: Props }
  const listed = (props: Props, numId: string | undefined, ilvl: string | undefined): void => {
    if (!numId) return;
    delete props.left; delete props.first;
    const level = levelOf(numId, ilvl);
    if (level) Object.assign(props, paraProps(el(level, "w:pPr")));
  };
  const cache = new Map<string, { para: Props; run: Props }>();
  /** Of a paragraph style in a table style, without what the paragraph says itself. */
  const styled = (id: string | undefined, inTable: InTable | undefined): { para: Props; run: Props } => {
    const key = `${id}|${inTable?.key}`;
    let out = cache.get(key);
    if (out) return out;
    const para = { ...paraDefaults, ...inTable?.para };
    const table = inTable?.run ?? {};
    const own: Props = {};
    for (const s of chainOf(id ?? (normal && attr(normal, "w:styleId")))) {
      const p = paraProps(el(s, "w:pPr"));
      listed(para, p.numId, p.ilvl);
      Object.assign(para, p); Object.assign(own, runProps(el(s, "w:rPr")));
    }
    if (old && table.sz && own.sz === "24") own.sz = table.sz;
    if (old && inTable?.para.jc && para.jc === "left") para.jc = inTable.para.jc;
    const run = { ...runDefaults, ...table, ...own };
    for (const t of TOGGLES) if ([runDefaults, table, own].some((l) => t in l)) run[t] = [runDefaults, table, own].filter((l) => l[t] === "1").length % 2 ? "1" : "0";
    out = { para, run };
    cache.set(key, out);
    return out;
  };
  const charRun = (base: Props, rPr: XmlNode | undefined): Props => {
    const styleRun: Props = {};
    for (const s of chainOf(rPr && val(rPr, "w:rStyle"))) Object.assign(styleRun, runProps(el(s, "w:rPr")));
    const out = { ...base, ...styleRun };
    for (const t of TOGGLES) if (t in styleRun) out[t] = (base[t] === "1") !== (styleRun[t] === "1") ? "1" : "0";
    return Object.assign(out, runProps(rPr));
  };

  const picture = (d: XmlNode): string => {
    const box = children(d)[0];
    if (!box) return "";
    const pos = (t: string): string => { const p = el(box, t); return p ? `${attr(p, "relativeFrom")}:${children(p).map((c) => `${local(c.tagName)}=${c.children.join("")}`).join()}` : ""; };
    const wrap = children(box).find((c) => c.tagName.startsWith("wp:wrap"));
    const extent = el(box, "wp:extent");
    return [local(box.tagName), `cx=${attr(extent ?? box, "cx")}`, `cy=${attr(extent ?? box, "cy")}`, ...(box.tagName === "wp:anchor" ? ["distT", "distB", "distL", "distR", "behindDoc", "layoutInCell", "allowOverlap"].map((k) => `${k}=${attr(box, k) ?? "0"}`) : []), pos("wp:positionH"), pos("wp:positionV"), wrap ? `${local(wrap.tagName)} ${attr(wrap, "wrapText") ?? ""}` : ""].filter(Boolean).join(" ");
  };

  const bands = new Map<string, Item[]>();
  const itemsOf = (root: XmlNode, rel: Map<string, string>, band = false): Item[] => {
    const items: Item[] = [];
    const paragraph = (p: XmlNode, inTable?: InTable): void => {
      const pPr = el(p, "w:pPr");
      const base = styled(pPr && val(pPr, "w:pStyle"), inTable);
      const direct = paraProps(pPr);
      const props = { ...base.para };
      listed(props, direct.numId, direct.ilvl);
      Object.assign(props, direct);
      const mark = charRun(base.run, pPr && el(pPr, "w:rPr"));
      const lvl = props.numId !== "0" ? levelOf(props.numId, props.ilvl) : undefined;
      delete props.ilvl;
      props.numId = lvl ? "list" : "0";
      if (lvl) {
        for (const [k, v] of Object.entries({ fmt: val(lvl, "w:numFmt") ?? "decimal", text: val(lvl, "w:lvlText") ?? "", suff: val(lvl, "w:suff") ?? "tab", lvlJc: (val(lvl, "w:lvlJc") ?? "left").replace("start", "left") })) props[`num.${k}`] = v;
        const marker = { ...mark, ...runProps(el(lvl, "w:rPr")) };
        for (const k of ["ascii", "sz", "b", "i"]) props[`num.${k}`] = marker[k] ?? NONE[k]!;
      }
      let text = "";
      const chars: Props[] = [];
      let [pictures, floats] = [0, 0];
      const fields: ("code" | "result")[] = [];
      const put = (s: string, r: Props): void => { text += s; for (let i = 0; i < s.length; i++) chars.push(r); };
      const walk = (n: XmlNode): void => {
        for (const c of children(n)) {
          const t = c.tagName;
          if (t === "w:pPr" || t === "w:rPr" || t === "w:del" || t === "w:moveFrom" || t === "m:oMath") continue;
          if (t !== "w:r") { if (!band || t !== "w:fldSimple") walk(c); continue; }
          const r = charRun(base.run, el(c, "w:rPr"));
          for (const x of children(c)) {
            if (x.tagName === "w:fldChar") {
              const type = attr(x, "w:fldCharType");
              if (type === "begin") fields.push("code"); else if (type === "end") fields.pop(); else fields[fields.length - 1] = "result";
            }
            // Word works out itself what the fields of headers and footers say.
            else if (fields.includes("code") || (band && fields.length > 0)) continue;
            else if (x.tagName === "w:t") put(x.children.join(""), r);
            else if (x.tagName === "w:tab" || x.tagName === "w:ptab") put("\t", r);
            else if (x.tagName === "w:br" || x.tagName === "w:cr") put(({ page: "\f", column: "\u001d" } as Props)[attr(x, "w:type") ?? ""] ?? "\v", r);
            else if (x.tagName === "w:noBreakHyphen") put("\u2011", r);
            else if (x.tagName === "w:softHyphen") put("\u00ad", r);
            else if (x.tagName === "w:footnoteReference" || x.tagName === "w:endnoteReference") put("\u2020", r);
            else if (x.tagName === "w:sym") put(String.fromCharCode(parseInt(attr(x, "w:char") ?? "20", 16)), r);
            else {
              const d = x.tagName === "w:drawing" ? x : x.tagName === "mc:AlternateContent" ? el(el(x, "mc:Choice") ?? x, "w:drawing") : undefined;
              if (d) {
                props[`picture${pictures++}`] = picture(d);
                const anchor = el(d, "wp:anchor");
                // Where in the text a picture beside it stands makes no difference on the same page.
                if (!anchor || text.includes("\f") || attr(el(anchor, "wp:positionV") ?? anchor, "relativeFrom") === "line" || attr(el(anchor, "wp:positionH") ?? anchor, "relativeFrom") === "character") put("\ufffc", {});
                else { text = text.slice(0, floats) + "\ufffc" + text.slice(floats); chars.splice(floats++, 0, {}); }
              } else if (x.tagName === "w:pict" || x.tagName === "w:object") { props[`picture${pictures++}`] = "vml"; put("\ufffc", {}); }
            }
          }
        }
      };
      walk(p);
      // The mark is as high as the line if there is nothing else on it, or if it is higher.
      for (const k of ["ascii", "sz", "vanish"]) props[`mark.${k}`] = mark[k] ?? NONE[k]!;
      items.push({ kind: "p", text, props, chars });
      const sectPr = pPr && el(pPr, "w:sectPr");
      if (sectPr) section(sectPr);
    };
    const margins = (n: XmlNode | undefined): Props => Object.fromEntries((n ? children(n) : []).map((m) => [`mar.${({ start: "left", end: "right" } as Props)[local(m.tagName)] ?? local(m.tagName)}`, attr(m, "w:w") ?? "0"]));
    const lines = (n: XmlNode | undefined): Props => Object.fromEntries((n ? children(n) : []).map((b) => [`bdr.${({ start: "left", end: "right" } as Props)[local(b.tagName)] ?? local(b.tagName)}`, ["nil", "none"].includes(attr(b, "w:val") ?? "") ? "" : (attr(b, "w:sz") ?? "0")]));
    const table = (t: XmlNode): void => {
      const tblPr = el(t, "w:tblPr");
      const chain = chainOf((tblPr && val(tblPr, "w:tblStyle")) ?? (normalTable && attr(normalTable, "w:styleId")));
      const layers = [...chain.map((s) => el(s, "w:tblPr")), tblPr];
      const props: Props = chain.length === 0 ? { "mar.left": "10", "mar.right": "10" } : chain[0] === normalTable ? { "mar.left": "108", "mar.right": "108" } : {};
      for (const l of layers) for (const c of l ? children(l) : []) {
        const k = local(c.tagName);
        if (k === "tblW") props.tblW = ["auto", "nil"].includes(attr(c, "w:type") ?? "") || attr(c, "w:w") === "0" ? "" : `${attr(c, "w:type") ?? "dxa"} ${attr(c, "w:w")}`;
        else if (k === "tblInd") props.tblInd = attr(c, "w:w") ?? "0";
        else if (k === "jc") props.jc = ({ start: "left", end: "right" } as Props)[attr(c, "w:val")!] ?? attr(c, "w:val")!;
        else if (k === "tblLayout") props.tblLayout = attr(c, "w:type") ?? "autofit";
        else if (k === "tblCellSpacing") props.cellSpacing = attr(c, "w:w") ?? "0";
        else if (k === "tblpPr") props.floats = attrsOf(c);
        else if (k === "tblCellMar") Object.assign(props, margins(c));
        else if (k === "bidiVisual") props.bidiVisual = on(c);
        else if (k === "tblBorders") Object.assign(props, lines(c));
      }
      const grid = el(t, "w:tblGrid");
      props.grid = grid ? els(grid, "w:gridCol").map((g) => attr(g, "w:w")).join(" ") : "";
      // Padding and lines are compared cell by cell.
      items.push({ kind: "tbl", text: "", props: Object.fromEntries(Object.entries(props).filter(([k]) => !/^(?:mar|bdr)\./.test(k))), chars: [] });
      const look = tblPr && el(tblPr, "w:tblLook");
      const bits = parseInt((look && attr(look, "w:val")) ?? "0", 16);
      const lit = (name: string, bit: number): boolean => { const v = look && attr(look, name); return v === undefined ? (bits & bit) !== 0 : v === "1" || v === "true"; };
      const size = (tag: string): number => Number(chain.map((s) => inside(s, "w:tblPr", tag)).filter(Boolean).at(-1)?.attributes["w:val"] ?? 1);
      const shown = look ? { firstRow: lit("w:firstRow", 0x20), lastRow: lit("w:lastRow", 0x40), firstCol: lit("w:firstColumn", 0x80), lastCol: lit("w:lastColumn", 0x100), bandRows: !lit("w:noHBand", 0x200), bandCols: !lit("w:noVBand", 0x400) } : { firstRow: true, firstCol: true, bandRows: true };
      const inTable = (flags: CellCondFlags): InTable & { cell: Props } => {
        const out = { key: `${chain.length ? attr(chain.at(-1)!, "w:styleId") : ""} ${JSON.stringify(flags)}`, para: {}, run: {}, cell: {} };
        const layer = (n: XmlNode | undefined): void => { if (!n) return; Object.assign(out.para, paraProps(el(n, "w:pPr"))); Object.assign(out.run, runProps(el(n, "w:rPr"))); Object.assign(out.cell, margins(inside(n, "w:tcPr", "w:tcMar"))); };
        chain.forEach(layer);
        for (const cond of activeConds(flags)) for (const s of chain) layer(els(s, "w:tblStylePr").find((c) => attr(c, "w:type") === cond));
        return out;
      };
      const count = els(t, "w:tr").length;
      const columns = grid ? els(grid, "w:gridCol").length : 1;
      let [atRow, atCol] = [0, 0];
      const rows = (n: XmlNode): void => { for (const r of children(n)) if (r.tagName === "w:tr") row(r); else if (/w:sdt|w:ins/.test(r.tagName)) rows(r); };
      const row = (r: XmlNode): void => {
        const [trPr, except] = [el(r, "w:trPr"), el(r, "w:tblPrEx")];
        const [own, edges]: [Props, Props] = [{}, { ...props, ...lines(except && el(except, "w:tblBorders")) }];
        const padding = Object.fromEntries(Object.entries({ ...props, ...margins(except && el(except, "w:tblCellMar")) }).filter(([k]) => k.startsWith("mar.")));
        for (const c of except ? children(except) : []) if (/^w:(?:jc|tblInd|tblW|tblCellSpacing)$/.test(c.tagName) && attrsOf(c) !== attrsOf(tblPr && el(tblPr, c.tagName))) own[local(c.tagName)] = attrsOf(c);
        for (const c of trPr ? children(trPr) : []) { const k = local(c.tagName); if (k === "trHeight") { own.height = attr(c, "w:val") ?? "0"; own.hRule = attr(c, "w:hRule") ?? "atLeast"; if (own.hRule === "auto") delete own.height; } else if (k === "cantSplit" || k === "tblHeader") own[k] = on(c); else if (k === "gridBefore" || k === "gridAfter") own[k] = attr(c, "w:val")!; }
        atCol = Number(own.gridBefore ?? 0);
        items.push({ kind: "tr", text: "", props: own, chars: [] });
        const cells = (n: XmlNode): void => { for (const c of children(n)) if (c.tagName === "w:tc") cell(c); else if (/^w:sdt/.test(c.tagName)) cells(c); };
        const cell = (c: XmlNode): void => {
          const tcPr = el(c, "w:tcPr");
          const here = inTable(cellCondFlags(atRow, atCol, count, columns, { ...shown, rowBandSize: size("w:tblStyleRowBandSize"), colBandSize: size("w:tblStyleColBandSize") }));
          const of: Props = { ...padding, ...here.cell };
          for (const x of tcPr ? children(tcPr) : []) {
            const k = local(x.tagName);
            if (k === "tcW") { if (attr(x, "w:type") !== "auto" && attr(x, "w:w") !== "0") of.tcW = `${attr(x, "w:type") ?? "dxa"} ${attr(x, "w:w")}`; }
            else if (k === "gridSpan" || k === "vAlign" || k === "textDirection") of[k] = attr(x, "w:val")!;
            else if (k === "vMerge") of.vMerge = attr(x, "w:val") ?? "continue";
            else if (k === "noWrap") of.noWrap = on(x);
            else if (k === "tcMar") Object.assign(of, margins(x));
          }
          const span = Number(of.gridSpan ?? 1);
          const at = { top: atRow === 0 ? "top" : "insideH", bottom: atRow === count - 1 ? "bottom" : "insideH", left: atCol === 0 ? "left" : "insideV", right: atCol + span >= columns ? "right" : "insideV" };
          // A line within merged cells isn't drawn.
          for (const [edge, theirs] of Object.entries(at)) if (!of.vMerge || edge === "left" || edge === "right") of[`bdr.${edge}`] = { ...lines(tcPr && el(tcPr, "w:tcBorders")) }[`bdr.${edge}`] ?? edges[`bdr.${theirs}`] ?? "";
          items.push({ kind: "tc", text: "", props: of, chars: [] });
          atCol += Number(of.gridSpan ?? 1);
          blocks(c, here);
        };
        cells(r);
        atRow++;
      };
      rows(t);
    };
    const blocks = (n: XmlNode, inTable?: InTable): void => {
      for (const c of children(n)) {
        if (c.tagName === "w:p") paragraph(c, inTable);
        else if (c.tagName === "m:oMathPara") paragraph({ ...c, tagName: "w:p", attributes: {}, children: [c] }, inTable);
        else if (c.tagName === "w:tbl") table(c);
        else if (/^w:(?:sdt|sdtContent|ins|smartTag|customXml|footnote|endnote)$/.test(c.tagName)) blocks(c, inTable);
        else if (c.tagName === "w:sectPr") section(c);
      }
    };
    const current: Record<string, string> = {};
    let sections = 0;
    const section = (s: XmlNode): void => {
      const props: Props = {};
      for (const c of children(s)) {
        const k = local(c.tagName);
        if (k === "pgSz") { props.width = attr(c, "w:w")!; props.height = attr(c, "w:h")!; }
        else if (k === "pgMar") for (const a of ["top", "right", "bottom", "left", "header", "footer", "gutter"]) { const v = attr(c, `w:${a}`); if (v !== undefined) props[`${["header", "footer", "gutter"].includes(a) ? "" : "page."}${a}`] = v; }
        else if (k === "cols") { props.cols = attr(c, "w:num") ?? "1"; if (props.cols !== "1") props.colSpace = attr(c, "w:space") ?? "720"; if (els(c, "w:col").length) props.colWidths = els(c, "w:col").map((x) => `${attr(x, "w:w")}/${attr(x, "w:space") ?? 0}`).join(" "); }
        else if (k === "type") props.type = attr(c, "w:val")!;
        else if (k === "titlePg") props.titlePg = on(c);
        else if (["docGrid", "vAlign", "textDirection", "footnotePr", "endnotePr", "lnNumType", "pgNumType"].includes(k)) props[k] = `${attrsOf(c)} ${children(c).map((x) => `${local(x.tagName)}:${attrsOf(x)}`).join()}`.trim();
        else if (k === "headerReference" || k === "footerReference") current[`${k.slice(0, 6)}.${attr(c, "w:type")}`] = rel.get(attr(c, "r:id")!)!;
      }
      items.push({ kind: "sect", text: "", props, chars: [] });
      for (const [k, part] of Object.entries(current)) {
        const xml = file(part);
        if (xml && (!k.endsWith("first") || props.titlePg === "1")) bands.set(`${k} of section ${sections}`, itemsOf(xml, new Map(), true));
      }
      sections++;
    };
    blocks(root);
    // An empty paragraph takes no room in front of a continuous section.
    const ends = items.flatMap((x, i) => (x.kind === "sect" ? [i] : []));
    ends.forEach((at, n) => { const p = items[at - 1]; if (p?.kind === "p" && p.text === "" && items[ends[n + 1] ?? -1]?.props.type === "continuous") items[at - 1] = { ...p, text: "\u0000" }; });
    return items.filter((x) => x.text !== "\u0000").flatMap(unbroken);
  };
  const body = el(file("word/document.xml")!, "w:body")!;
  const items = itemsOf(body, rels);
  for (const kind of ["footnotes", "endnotes"]) { const xml = named(kind); if (xml) bands.set(kind, els(xml, `w:${kind.slice(0, -1)}`).filter((n) => !attr(n, "w:type") || attr(n, "w:type") === "normal").flatMap((n) => itemsOf(n, new Map()))); }
  const said = Object.fromEntries((settings ? children(settings) : []).filter((c) => !/rsid|proofState|zoom|mathPr|shapeDefaults|ShapeDefaults|docId|clrScheme|docVars|attachedTemplate|trackRev|activeWriting|documentProtection|w:view|hideSpell|hideGramm|decimalSymbol|listSeparator|attachedSchema|removePersonal|savePrev|doNotTrack|revisionView|formsDesign|stylePane|captions|saveSubset|embed|w16|w15|uiCompat97|alwaysMerge|linkStyles|smartTag/i.test(c.tagName))
    .flatMap((c): [string, string][] => (c.tagName === "w:compat" ? children(c).map((x) => [`compat.${local(x.tagName) === "compatSetting" ? attr(x, "w:name") : local(x.tagName)}`, attr(x, "w:val") ?? "1"]) : [[local(c.tagName), children(c).length ? children(c).filter((x) => !/^w:(?:foot|end)note$/.test(x.tagName)).map((x) => `${local(x.tagName)} ${attrsOf(x)}`).join() : attrsOf(c) || "val=1"]])));
  items.push({ kind: "settings", text: "", props: said, chars: [] });
  return { items, bands };
}

const LENGTHS = /^(?:before|after|left|right|first|tab-?\d+|mar\.\w+|bdr\.\w+|tblW|tblInd|cellSpacing|grid|height|width|tcW|page\.\w+|header|footer|gutter|spacing|position|colSpace|colWidths|defaultTabStop|floats|framePr|picture\d+|docGrid)$/;
/** The same but for the rounding of lengths: a twentieth of a point, or a pixel for pictures. Not of the line spacing, which adds up over a page. */
function same(k: string, a: string | undefined, b: string | undefined): boolean {
  const [x, y] = [a || NONE[k] || "", b || NONE[k] || ""];
  if (x.toLowerCase() === y.toLowerCase()) return true;
  if (!LENGTHS.test(k)) return false;
  const [p, q] = [x.split(/[\s=/]/), y.split(/[\s=/]/)];
  return p.length === q.length && p.every((v, i) => v === q[i] || (v !== "" && q[i] !== "" && Math.abs(Number(v) - Number(q[i])) <= (Math.abs(Number(v)) > 40000 ? 9525 : 1)));
}

/** What differs, and how often, with an example of each. */
export function lookDifferences(original: Uint8Array, saved: Uint8Array): Map<string, { count: number; example: string }> {
  const out = new Map<string, { count: number; example: string }>();
  const note = (what: string, example: string): void => { const d = out.get(what); if (d) d.count++; else out.set(what, { count: 1, example: example.slice(0, 260) }); };
  const props = (kind: string, a: Props, b: Props, where: string): void => {
    for (const k of new Set([...Object.keys(a), ...Object.keys(b)])) if (!same(k, a[k], b[k])) note(`${kind} ${k.replace(/^tab-?\d+$/, "tab")}`, `${where}: ${k} ${a[k] ?? "-"} -> ${b[k] ?? "-"}`);
  };
  const compare = (A: Item[], B: Item[], story: string): void => {
    const key = (i: Item | undefined): string => (i ? i.kind + i.text : "");
    let [i, j] = [0, 0];
    while (i < A.length || j < B.length) {
      const [a, b] = [A[i], B[j]];
      if (a && b && key(a) === key(b)) {
        const where = `${story}#${i} ${JSON.stringify(a.text.slice(0, 30))}`;
        props(a.kind, a.props, b.props, where);
        const seen = new Set<string>();
        for (let c = 0; c < a.text.length; c++) {
          const [x, y] = [a.chars[c]!, b.chars[c]!];
          const slots = COMPLEX.test(a.text[c]!) ? /^(?:ascii|hAnsi|eastAsia|sz|b|i)$/ : /[\u2e80-\ud7ff\uf900-\ufaff\ufe30-\uffef]/.test(a.text[c]!) ? /^(?:ascii|hAnsi|cs|\w+Cs)$/ : /^(?:eastAsia|cs|\w+Cs)$/;
          for (const k of new Set([...Object.keys(x), ...Object.keys(y)])) if (!slots.test(k) && !seen.has(k) && !same(k, x[k], y[k])) { seen.add(k); note(`text ${k}`, `${where}@${c}: ${x[k] ?? "-"} -> ${y[k] ?? "-"}`); }
        }
        i++; j++;
        continue;
      }
      let step = 1;
      for (; step < 40; step++) if (key(A[i + step]) === key(b) || key(B[j + step]) === key(a)) break;
      if (step < 40 && b && key(A[i + step]) === key(b)) for (; step > 0; step--) note(`${A[i]!.kind} gone`, `${story}#${i} ${JSON.stringify(A[i++]!.text.slice(0, 60))}`);
      else if (step < 40 && a) for (; step > 0; step--) note(`${B[j]!.kind} added`, `${story}#${i} ${JSON.stringify(B[j++]!.text.slice(0, 60))}`);
      else { note(`${(a ?? b)!.kind} otherwise`, `${story}#${i} ${JSON.stringify(a?.text.slice(0, 90))} -> ${JSON.stringify(b?.text.slice(0, 90))}`); if (a) i++; if (b) j++; }
    }
  };
  const [a, b] = [look(original), look(saved)];
  compare(a.items, b.items, "body");
  for (const [k, items] of a.bands) compare(items, b.bands.get(k) ?? [], k);
  for (const [k, items] of b.bands) if (!a.bands.has(k) && items.some((i) => i.text)) note("band added", k);
  return out;
}
