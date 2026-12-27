# Bundled fonts

Most of these faces are **metric-compatible substitutes** so that server-side /
worker export produces the same line breaks as the editor and embeds glyphs into
PDFs. The OFL/Apache faces below are freely redistributable.

| Family         | Substitutes for      | Author(s)                                   | License            |
|----------------|----------------------|---------------------------------------------|--------------------|
| Carlito        | Calibri              | Łukasz Dziedzic (Google)                    | SIL OFL 1.1        |
| Caladea        | Cambria              | Carolina Giovagnoli, Andrés Torresi (HT)    | SIL OFL 1.1        |
| Gelasio        | Georgia              | Eben Sorkin (Sorkin Type)                   | SIL OFL 1.1        |
| Arimo          | Arial / Helvetica    | Steve Matteson (Ascender / Google Croscore) | Apache License 2.0 |
| Cousine        | Courier New          | Steve Matteson (Ascender / Google Croscore) | Apache License 2.0 |
| StixTwoMath    | (math typesetting)   | The STIX Fonts project / Tiro Typeworks     | SIL OFL 1.1        |
| NotoSansSC     | (CJK fallback)       | Google                                      | SIL OFL 1.1        |
| NotoSansSCMore | (CJK fallback)       | Google                                      | SIL OFL 1.1, see `NotoSansSC-OFL.txt` |
| NotoSansArabic | (Arabic fallback)    | Google                                      | SIL OFL 1.1        |
| NotoSansHebrew | (Hebrew fallback)    | Google                                      | SIL OFL 1.1        |
| DejaVuSymbols  | (symbols)            | Bitstream; DejaVu fonts team; Tavmjong Bah  | Bitstream Vera and Arev, see `DejaVuSymbols-LICENSE.txt` |

`StixTwoMath-Regular.ttf` is **STIX Two Math** — the math font equations are
typeset and rendered with (real math glyphs + the Mathematical Alphanumeric block
for true italic/bold/blackboard letters). Single Regular face; not a metric clone.
Source: https://github.com/stipub/stixfonts (OFL 1.1).

`NotoSansSC-Regular.ttf` is a **subset of Noto Sans SC** (Simplified Chinese) — the
default CJK fallback so Chinese text isn't `.notdef`/tofu in PDF export when no
embedder font is configured. It is subset to the GB2312 Level-1 common characters
(~3,755 hanzi) plus ASCII and CJK punctuation to keep the bundle small (~1.4 MB);
rarer/less-common hanzi outside that set are not covered. Single Regular face (all
styles map to it; no bold/italic faces). Source:
https://github.com/google/fonts/tree/main/ofl/notosanssc (OFL 1.1).

`NotoSansSCMore-Regular.ttf` is the **other part of Noto Sans SC** that documents need: the
6,603 characters of Japanese (JIS X 0208), Traditional Chinese (Big5 level 1) and Simplified
Chinese (GB2312 level 2) that the small subset lacks. ~2.3 MB, fetched only for text with one of
them. Made by `frontend/scripts/build-cjk-font.py`, with weight 400, and named apart from the
original. Both parts are under `NotoSansSC-OFL.txt`; "Source" is a reserved font name.

`NotoSansArabic-Regular.ttf` is **Noto Sans Arabic** v2.009 — the default Arabic
fallback so Arabic text isn't `.notdef`/tofu in PDF export when no embedder font is
configured. Full Arabic Unicode block coverage (Basic Arabic, Arabic Supplement,
Extended-A, Presentation Forms-A/B); contextual joining forms via OpenType GSUB.
~240 KB. Single Regular face (all styles map to it; no bold/italic faces). Source:
https://github.com/notofonts/noto-fonts (OFL 1.1).

`NotoSansHebrew-Regular.ttf` is **Noto Sans Hebrew** — the default Hebrew fallback so
Hebrew text isn't `.notdef`/tofu ("x") in PDF export when no embedder font is
configured. Full Hebrew Unicode block coverage (Hebrew block plus the Hebrew letters
and ligatures in the Alphabetic Presentation Forms range). ~27 KB. Single Regular
face (all styles map to it; no bold/italic faces). Source:
https://github.com/notofonts/noto-fonts (OFL 1.1).

`DejaVuSymbols-Regular.ttf` is a **changed subset of DejaVu Sans** 2.37: 310 symbols that
none of the fonts above has (ticks, bullets, arrows, Roman numerals, box drawing), so
they aren't boxes in a PDF. The emoji ✅ and ❌ look like its ✔ and ✘. ~46 KB. Single Regular
face. Made by `frontend/scripts/build-symbol-font.py`, and renamed because it isn't the
original. The licence has to go with every copy: it is in `DejaVuSymbols-LICENSE.txt`, and
in the font itself. Source: https://github.com/dejavu-fonts/dejavu-fonts/releases/tag/version_2_37

Full license texts: SIL OFL 1.1 — https://openfontlicense.org ;
Apache 2.0 — https://www.apache.org/licenses/LICENSE-2.0

## ⚠ Times New Roman — proprietary (bundled on request)

`TimesNewRoman-*.ttf` is the **genuine Microsoft Times New Roman**, bundled at the
project owner's explicit request (replacing the OFL Tinos clone). It is **not**
freely redistributable — it is licensed by Microsoft/Monotype and shipping it
imposes that license on this repository. Source:
https://github.com/misuchiru03/font-times-new-roman . Ensure you have the rights
to redistribute it before publishing; otherwise revert to Tinos (Apache-2.0).
