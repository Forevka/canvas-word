"""Makes src/export/shared/fonts/NotoSansSCMore-Regular.ttf: the Chinese characters and
Japanese letters that the small NotoSansSC subset lacks. It is fetched only for a document
that has one of them.

    pip install fonttools==4.63.0
    python -I scripts/build-cjk-font.py <NotoSansSC[wght].ttf> <OFL.txt>

Both are from https://github.com/google/fonts/tree/a85815a42757630ce188fdad368c2dfc444d4773/ofl/notosanssc
"""

import hashlib
import io
import sys
from pathlib import Path

from fontTools import subset
from fontTools.ttLib import TTFont
from fontTools.varLib.instancer import instantiateVariableFont

SHA256 = "a3041811a78c361b1de50f953c805e0244951c21c5bd412f7232ef0d899af0da"
FONTS = Path(__file__).resolve().parent.parent / "src/export/shared/fonts"
NAME = "Noto Sans SC More"


def double_bytes(codec, first, last):
    """The characters that a legacy character set has in these rows."""
    found = set()
    for high in range(first, last + 1):
        for low in range(0x40, 0xFF):
            try:
                text = bytes([high, low]).decode(codec)
            except UnicodeDecodeError:
                continue
            if len(text) == 1:
                found.add(ord(text))
    return found


# Japanese: JIS X 0208 symbols and both levels of kanji, and the kana.
wanted = double_bytes("euc_jp", 0xA1, 0xA8) | double_bytes("euc_jp", 0xB0, 0xF4)
wanted |= set(range(0x3000, 0x3100)) | set(range(0xFF00, 0xFFF0))
# Traditional Chinese: Big5 symbols and level 1.
wanted |= double_bytes("big5", 0xA1, 0xA3) | double_bytes("big5", 0xA4, 0xC6)
# Simplified Chinese: GB2312 level 2 (level 1 is in the small font).
wanted |= double_bytes("gb2312", 0xD8, 0xF7)

data = Path(sys.argv[1]).read_bytes()
if hashlib.sha256(data).hexdigest() != SHA256:
    sys.exit("This isn't the file that the font is made from.")
font = TTFont(io.BytesIO(data), recalcTimestamp=False)
there = TTFont(FONTS / "NotoSansSC-Regular.ttf").getBestCmap()
wanted = sorted(c for c in wanted if c >= 0x2E80 and c not in there and c in font.getBestCmap())

options = subset.Options()
options.layout_features = []
options.hinting = False
options.name_IDs = [0, 1, 2, 3, 4, 5, 6, 13, 14]
# Metrics and outlines for upright text are all that is used.
options.drop_tables += ["vhea", "vmtx", "VORG", "BASE", "STAT"]
subsetter = subset.Subsetter(options)
subsetter.populate(unicodes=wanted)
subsetter.subset(font)
font = instantiateVariableFont(font, {"wght": 400})

for record in font["name"].names:
    if record.nameID in (1, 3, 4):
        record.string = NAME
    elif record.nameID == 2:
        record.string = "Regular"
    elif record.nameID == 6:
        record.string = NAME.replace(" ", "")

out = FONTS / "NotoSansSCMore-Regular.ttf"
font.save(out)
(FONTS / "NotoSansSC-OFL.txt").write_bytes(Path(sys.argv[2]).read_bytes())
print(f"{len(font.getBestCmap())} characters, {out.stat().st_size} bytes")
