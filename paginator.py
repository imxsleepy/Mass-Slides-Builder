import glob, os, re
from PIL import ImageFont

def _find_font():
    """Arial Black from the app folder, Windows, Office's font cache or macOS."""
    here, win = os.path.dirname(os.path.abspath(__file__)), os.environ.get("WINDIR", r"C:\Windows")
    local = os.environ.get("LOCALAPPDATA", "")
    paths = [os.path.join(here, "ariblk.ttf"), os.path.join(win, "Fonts", "ariblk.ttf"),
             os.path.join(local, "Microsoft", "Windows", "Fonts", "ariblk.ttf"),
             "/Library/Fonts/Arial Black.ttf", "/System/Library/Fonts/Supplemental/Arial Black.ttf",
             "/usr/share/fonts/truetype/msttcorefonts/Arial_Black.ttf"]
    if local:
        paths += glob.glob(os.path.join(local, "Microsoft", "FontCache", "*", "CloudFonts", "Arial Black", "*.ttf"))
    return next((p for p in paths if os.path.exists(p)), None)

# Without the font file: Arial Black character widths (1/1000 em, ASCII 32-126),
# estimated and checked against PowerPoint screenshots. Never a narrower substitute.
WIDTHS = [338,442,505,813,675,972,846,297,443,443,507,813,368,403,368,354,675,675,675,675,675,675,675,675,675,675,388,388,813,813,813,563,970,751,739,712,805,663,663,796,812,361,361,752,618,965,812,825,711,825,747,699,662,788,751,1070,748,702,703,443,354,443,813,485,485,655,694,575,694,658,422,694,691,332,332,645,332,1011,691,666,694,694,478,577,464,691,632,896,626,632,565,691,354,691,813]

class Estimate:
    def __init__(self, px): self.px = px
    def getlength(self, text):
        text = text.replace("\u2019", "'").replace("\u2018", "'").replace("\u201c", '"').replace("\u201d", '"')
        return sum(WIDTHS[ord(c) - 32] if 32 <= ord(c) < 127 else 1000 for c in text) * self.px / 1000

class Box:
    def __init__(self, width_emu, height_emu, pt=100, spacing=0.9, buffer=0.045, min_pt=80):
        self.args = (width_emu, height_emu, spacing, buffer)
        self.pt, self.min_pt = pt, min(pt, min_pt)
        path = _find_font()
        self.exact = bool(path)
        px = round(pt * 96 / 72)
        self.font = ImageFont.truetype(path, px) if path else Estimate(px)
        self.scale = 1.0
        self.width = (width_emu / 9525 - 19.2) * (1 - buffer)
        self.height = (height_emu / 9525 - 9.6) * 0.96  # 4% spare at the bottom
        self.line = px * 1.2 * spacing  # measured in PowerPoint: ~1.08 x size

    def wrap(self, text):
        n, cur = 0, ""
        for w in text.split():
            trial = f"{cur} {w}".strip()
            if cur and self.font.getlength(trial) * self.scale > self.width: n, cur = n + 1, w
            else: cur = trial
        return n + bool(cur)

    def count(self, lines): return sum(self.wrap(t) for t in lines)
    def fill(self, lines): return self.count(lines) * self.line / self.height
    def fits(self, lines):
        # also reject sizes where PowerPoint would have to break a word
        widest = max((self.font.getlength(w) for t in lines for w in t.split()), default=0)
        return self.fill(lines) <= 1 and widest * self.scale <= self.width

    def best(self, lines):
        """Largest size (template down to min_pt) at which the lines fit."""
        w, h, spacing, buffer = self.args
        for pt in [self.pt, *range(int(self.pt) - 2, int(self.min_pt) - 1, -2)]:
            box = self if pt == self.pt else Box(w, h, pt, spacing, buffer, self.min_pt)
            if box.fits(lines): return box
        return None

WEAK = set("a an the of to and or but in on is are am be have has my your our his her their for with will i we you who".split())

def halves(text):
    """Split a poetic line at its most natural middle point, 3+ words a side."""
    w = text.split()
    if len(w) < 6: return [text]
    def badness(i):
        punct = bool(re.search(r"[,;:.?!\u2014]$", w[i - 1]))
        return abs(i - len(w) / 2) - 2.5 * punct + 3 * (not punct and w[i - 1].lower() in WEAK)
    i = min(range(3, len(w) - 2), key=badness)
    return [" ".join(w[:i]), " ".join(w[i:])]

def pieces(line, box):
    """Halve a line, and keep halving any part too big for a slide on its own."""
    parts = halves(line)
    if len(parts) == 1: return parts
    return [q for p in parts for q in ([p] if box.best([p]) else pieces(p, box))]

def safe(lines, box):
    """[(lines, pt)] for one slide, split into several if it cannot fit."""
    used = box.best(lines)
    if used: return [(lines, used.pt)]
    return [(s, (box.best(s) or box).pt) for s in paginate([{"lines": lines}], box)]

def paginate(blocks, box):
    """Fill slides as evenly and fully as possible without crossing stanzas."""
    slides = []
    for b in blocks:
        units = [(n, part) for n, line in enumerate(b["lines"]) for part in pieces(line, box)]
        best = [(0, [])] + [None] * len(units)
        for end in range(1, len(units) + 1):
            for start in range(end - 1, -1, -1):
                joined = {}
                for n, part in units[start:end]:
                    joined[n] = f"{joined[n]} {part}" if n in joined else part
                lines = list(joined.values())
                used = box.best(lines)
                if used is None and end - start > 1: break
                if len(lines) > 2: break
                used = used or box
                cost = (1 - min(used.fill(lines), 1)) ** 2 + 0.01 * (box.pt - used.pt) / 2
                if end < len(units) and units[end][0] == units[end - 1][0]: cost += 0.18
                total = best[start][0] + cost + 0.05
                if best[end] is None or total < best[end][0]:
                    best[end] = (total, best[start][1] + [lines])
        slides += best[-1][1]
    return slides

def to_text(slides): return "\n---\n".join("\n".join(s) for s in slides)
def from_text(text):
    chunks = re.split(r"(?m)^\s*---\s*$", text)
    return [s for s in ([l.strip() for l in c.splitlines() if l.strip()] for c in chunks) if s]
