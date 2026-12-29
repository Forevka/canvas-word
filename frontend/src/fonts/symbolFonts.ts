// The characters of Word's symbol fonts, which a file names by their number there (U+F000 and up),
// as the characters of Unicode that look like them. Those fonts aren't ours to hand out, so a
// PDF draws these instead. Only what the bundled fonts have.

/** From `first` on, one after the other. A space is a gap. */
const from = (first: number, chars: string): [number, string][] => [...chars].flatMap((c, i) => (c === " " ? [] : [[first + i, c]]));

const SYMBOL_FONTS: Record<string, ReadonlyMap<number, string>> = {
  symbol: new Map([
    ...from(0x21, "!∀#∃%&∋()∗+,−./0123456789:;<=>?≅ΑΒΧΔΕΦΓΗΙϑΚΛΜΝΟΠΘΡΣΤΥςΩΞΨΖ[∴]⊥_ αβχδεϕγηιφκλμνοπθρστυϖωξψζ{|}∼"),
    ...from(0xa0, "€ϒ′≤⁄∞ƒ♣♦♥♠↔←↑→↓°±″≥×∝∂•÷≠≡≈…  ↵ℵℑℜ℘⊗⊕∅∩∪⊃⊇⊄⊂⊆∈∉∠∇®©™∏√⋅¬∧∨⇔⇐⇑⇒⇓◊⟨®©™∑"),
    ...from(0xf1, "⟩∫"),
  ]),
  wingdings: new Map([
    ...from(0x21, "✏✂✁    ☎✆✉"), ...from(0x36, "⌛⌨"), ...from(0x3e, "✇✍ ✌   ☜☞☝☟ ☺ ☹ ☠⚐ ✈☼ ❄✝✞ ✠✡☪☯"),
    ...from(0x5e, "♈♉♊♋♌♍♎♏♐♑♒♓"), ...from(0x6c, "●❍■□□❑❒⬧⧫◆❖⬥⌧ ⌘❀✿❝❞"),
    ...from(0x80, "⓪①②③④⑤⑥⑦⑧⑨⑩⓿❶❷❸❹❺❻❼❽❾❿"), ...from(0x9e, "·•▪○○○◉◎❍▪◻ ✦★✶✴✹✵ ⌖   ✪✰"),
    ...from(0xd5, "⌫⌦ ➢   ➲  ←→↑↓↖↗↙↘←➔↑↓↖↗↙↘"), ...from(0xef, "⇦⇨⇧⇩⇔⇳    ▫▫"), ...from(0xfb, "✗✔☒☑"),
  ]),
  "wingdings 2": new Map([...from(0x4f, "✗✓☒☑☒☒⊗⊗"), ...from(0x69, "⓪①②③④⑤⑥⑦⑧⑨⑩⓿❶❷❸❹❺❻❼❽❾❿"), ...from(0x95, "·•●●○○○○◉◉·▪■■□")]),
};

export type SymbolFont = keyof typeof SYMBOL_FONTS;

/** The symbol font of this name, if it is one that is known here. */
export function symbolFont(name: string): SymbolFont | undefined {
  const key = name.trim().toLowerCase().replace(/^["']|["']$/g, "");
  return Object.hasOwn(SYMBOL_FONTS, key) ? key : undefined;
}

/** What looks like this character of the font, if it is one of its numbers. */
export const likeSymbol = (font: SymbolFont, char: string): string | undefined => {
  const code = char.length === 1 ? char.charCodeAt(0) : 0;
  return code > 0xf000 && code <= 0xf0ff ? SYMBOL_FONTS[font]!.get(code - 0xf000) : undefined;
};
