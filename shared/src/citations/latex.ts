// LaTeX in BibTeX files: accents and symbols to plain letters, and back.

import { own } from "./clean";

const COMBINING: Record<string, string> = {
  "`": "\u0300", "'": "\u0301", "^": "\u0302", "~": "\u0303", "=": "\u0304", u: "\u0306", ".": "\u0307", '"': "\u0308", r: "\u030A", H: "\u030B", v: "\u030C", d: "\u0323", c: "\u0327", k: "\u0328", b: "\u0331",
};
const SYMBOLS: Record<string, string> = {
  ss: "ß", ae: "æ", AE: "Æ", oe: "œ", OE: "Œ", aa: "å", AA: "Å", o: "ø", O: "Ø", l: "ł", L: "Ł", i: "ı", j: "ȷ", dh: "ð", DH: "Ð", th: "þ", TH: "Þ", dj: "đ", DJ: "Đ", ng: "ŋ", NG: "Ŋ",
  textendash: "–", textemdash: "—", textquoteright: "’", textquoteleft: "‘", textquotedblleft: "“", textquotedblright: "”", textregistered: "®", texttrademark: "™", copyright: "©", textcopyright: "©",
  dots: "…", ldots: "…", textellipsis: "…", textasciitilde: "\uE003", textbackslash: "\\", textunderscore: "_", textbar: "|", S: "§", P: "¶", pounds: "£", euro: "€", texteuro: "€", degree: "°", textdegree: "°",
  alpha: "α", beta: "β", gamma: "γ", delta: "δ", epsilon: "ε", kappa: "κ", lambda: "λ", mu: "μ", pi: "π", sigma: "σ", tau: "τ", omega: "ω", times: "×", pm: "±", TeX: "TeX", LaTeX: "LaTeX",
};

/** "{\"o}" → "ö". Braces that only group are left for the caller. */
export function decodeLatex(text: string): string {
  const accent = (mark: string, letter: string): string => (letter === "\\i" || letter === "ı" ? "i" : letter === "\\j" ? "j" : letter) + COMBINING[mark]!;
  return text
    // \"{o}, \"o, \'{\i}
    .replace(/\\([`'^~=."])\s*(?:\{\s*(\\[ij]|\p{L})\s*\}|(\\[ij](?![a-zA-Z])|\p{L}))/gu, (_, m: string, a?: string, b?: string) => accent(m, a ?? b!))
    // \c{c}, \v s
    .replace(/\\([uvHcdbkr])(?:\s*\{\s*(\\[ij]|\p{L})\s*\}|\s+(\\[ij](?![a-zA-Z])|\p{L}))/gu, (_, m: string, a?: string, b?: string) => accent(m, a ?? b!))
    .replace(/\\(?:emph|textit|textbf|textsc|textrm|texttt|text|mathrm|mbox|url|enquote)\s*(?=\{)/g, "")
    .replace(/\\([a-zA-Z]+)(?:\{\}|\s+|(?![a-zA-Z]))/g, (all, name: string) => own(SYMBOLS, name) ?? (/^(it|em|bf|sc|rm|tt)$/.test(name) ? "" : all))
    .replace(/\\([&%$#_{}])/g, (_, c: string) => (c === "{" ? "\uE000" : c === "}" ? "\uE001" : c === "$" ? "\uE002" : c))
    .replace(/---/g, "—")
    .replace(/--/g, "–")
    .replace(/``/g, "“")
    .replace(/''/g, "”")
    .replace(/(^|[^\\])~/g, "$1 ")
    .replace(/\$([^$]*)\$/g, (_, m: string) => m.replace(/[\^_]/g, ""))
    .normalize("NFC");
}

/** Takes the braces away once they have been used. */
export const dropBraces = (text: string): string => text.replace(/[{}]/g, "").replace(/\uE000/g, "{").replace(/\uE001/g, "}").replace(/\uE002/g, "$").replace(/\uE003/g, "~").replace(/\s+/g, " ").trim();

/** Only what would break the file: letters stay as they are, since every program of today reads
 *  UTF-8. */
export const encodeLatex = (text: string): string => text.replace(/[\\{}&%$#_~]|-(?=-)|'(?=')|`(?=`)/g, (c) => (c === "\\" ? "\\textbackslash{}" : c === "~" ? "\\textasciitilde{}" : /[-'`]/.test(c) ? `${c}{}` : `\\${c}`));
