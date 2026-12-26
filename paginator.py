import os, re
from PIL import ImageFont

FONTS = [r"C:\Windows\Fonts\ariblk.ttf", "/Library/Fonts/Arial Black.ttf",
         "/System/Library/Fonts/Supplemental/Arial Black.ttf",
         "/usr/share/fonts/truetype/msttcorefonts/Arial_Black.ttf",
         "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"]

class Box:
    def __init__(self, width_emu, height_emu, pt=100, spacing=0.9, buffer=0.045, min_pt=80):
        self.args = (width_emu, height_emu, spacing, buffer)
        self.pt, self.min_pt = pt, min(pt, min_pt)
        path = next((p for p in FONTS if os.path.exists(p)), None)
        self.exact = bool(path) and ("Black" in path or "ariblk" in path)
        px = round(pt * 96 / 72)
        self.font = ImageFont.truetype(path, px) if path else ImageFont.load_default(px)
        self.scale = 1.0 if self.exact else 0.96  # fallback calibrated to PowerPoint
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
