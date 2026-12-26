"""Makes src/export/shared/fonts/DejaVuSymbols-Regular.ttf: the symbols of DejaVu Sans
that no other bundled font has, so that they aren't boxes in a PDF (ticks, bullets,
Roman numerals, boxes to draw with).

    pip install fonttools==4.63.0
    python -I scripts/build-symbol-font.py <dejavu-fonts-ttf-2.37.zip>

The zip is from https://github.com/dejavu-fonts/dejavu-fonts/releases/tag/version_2_37.
Run it again if one of the other fonts changes.
"""

import copy
import hashlib
import io
import sys
import zipfile
from pathlib import Path

from fontTools import subset
from fontTools.ttLib import TTFont

SHA256 = "7576310b219e04159d35ff61dd4a4ec4cdba4f35c00e002a136f00e96a908b0a"
FONTS = Path(__file__).resolve().parent.parent / "src/export/shared/fonts"
NAME = "DejaVu Symbols"

# Signs like letters, number forms, arrows, maths, technical, enclosed, box drawing,
# blocks, shapes, dingbats, more arrows. Not Braille (2800-28FF), which is 256 glyphs.
RANGES = [(0x2100, 0x27FF), (0x2900, 0x2BFF)]
# The emoji ticks, which it lacks, look like its own.
SAME_AS = {0x2705: 0x2714, 0x274C: 0x2718}
# These draw what a font lacks, whichever it is (standInsFor in src/fonts/clones.ts).
STAND_INS = ["Arimo", "StixTwoMath", "Carlito"]

source = Path(sys.argv[1]).read_bytes()
if hashlib.sha256(source).hexdigest() != SHA256:
    sys.exit("This isn't the release that the font is made from.")
with zipfile.ZipFile(io.BytesIO(source)) as z:
    font = TTFont(io.BytesIO(z.read("dejavu-fonts-ttf-2.37/ttf/DejaVuSans.ttf")), recalcTimestamp=False)
    licence = z.read("dejavu-fonts-ttf-2.37/LICENSE")

there = set()
for f in STAND_INS:
    there |= set(TTFont(FONTS / f"{f}-Regular.ttf").getBestCmap())
wanted = [c for a, b in RANGES for c in range(a, b + 1) if c not in there and c in font.getBestCmap()]

options = subset.Options()
options.layout_features = []
options.hinting = False
options.name_IDs = [0, 1, 2, 3, 4, 5, 6, 13, 14]
options.drop_tables += ["FFTM"]
subsetter = subset.Subsetter(options)
subsetter.populate(unicodes=wanted + list(SAME_AS.values()))
subsetter.subset(font)

# With glyphs of their own, or text copied from a PDF would have one for the other.
for char, like in SAME_AS.items():
    glyph, name = font.getBestCmap()[like], f"uni{char:04X}"
    font["glyf"][name] = copy.deepcopy(font["glyf"][glyph])
    font["hmtx"][name] = font["hmtx"][glyph]
    for table in font["cmap"].tables:
        if table.isUnicode():
            table.cmap[char] = name
for record in font["name"].names:
    if record.nameID in (1, 3, 4):
        record.string = NAME
    elif record.nameID == 6:
        record.string = NAME.replace(" ", "")

out = FONTS / "DejaVuSymbols-Regular.ttf"
font.save(out)
(FONTS / "DejaVuSymbols-LICENSE.txt").write_bytes(licence)
print(f"{len(font.getBestCmap())} characters, {out.stat().st_size} bytes")
