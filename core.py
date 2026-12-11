"""
Read Wear (ITP) - shared logic: the floor, line of sight, rooms, breakable walls, features for the models.

Cell codes in map.json / the hidden TYPE sheet:
  W wall · B solid area · X closed exit · O outside · F floor · D door · S sign (on a wall)
  H a hole where a wall was knocked down (walkable)
"""

import json
import math
import random
from collections import deque
from pathlib import Path

ROOT = Path(__file__).resolve().parent
MAP_FILE = ROOT / "map.json"
ROW0, COL0 = 3, 2          # map cell (0, 0) sits at Excel cell B3
VIEW_RADIUS = 10           # the flashlight, in cells
WALKABLE = set("FDH")
TRANSPARENT = set("FDH")

UNSEEN, REMEMBERED, VISIBLE, YOU, REVEAL = 0, 1, 2, 3, 4
STEPS = ((1, 0), (-1, 0), (0, 1), (0, -1))


def excel_cell(r, c):
    return r + ROW0, c + COL0


def map_cell(xr, xc):
    return xr - ROW0, xc - COL0


class Floor:
    def __init__(self, path=MAP_FILE):
        d = json.loads(Path(path).read_text())
        self.rows, self.cols = d["rows"], d["cols"]
        self.grid = [list(row) for row in d["grid"]]
        self.start = tuple(d["start"])
        self.labels = {k: tuple(v) for k, v in d["labels"].items()}
        self.rooms = {k: {tuple(c) for c in v} for k, v in d["rooms"].items()}   # enterable rooms -> interior cells
        self.zones = [(n, r, c) for n, r, c in d.get("zones", [])]              # area names, shown at the reveal
        self._los = {}

    # ------------------------------------------------------------ cells
    def inside(self, r, c):
        return 0 <= r < self.rows and 0 <= c < self.cols

    def code(self, r, c):
        return self.grid[r][c]

    def walkable(self, r, c):
        return self.inside(r, c) and self.grid[r][c] in WALKABLE

    def breakable(self, r, c):
        """An inner wall cell with open floor on both sides of it."""
        if not self.inside(r, c) or self.grid[r][c] not in "WS":
            return False
        return ((self.walkable(r - 1, c) and self.walkable(r + 1, c)) or
                (self.walkable(r, c - 1) and self.walkable(r, c + 1)))

    def knock_down(self, r, c):
        self.grid[r][c] = "H"
        self._los.clear()

    # ------------------------------------------------------------ distances
    def bfs(self, src):
        dist, q = {src: 0}, deque([src])
        while q:
            r, c = q.popleft()
            for dr, dc in STEPS:
                n = (r + dr, c + dc)
                if n not in dist and self.walkable(*n):
                    dist[n] = dist[(r, c)] + 1
                    q.append(n)
        return dist

    def distance_field(self, cells):
        """Steps from every walkable cell to the nearest of `cells`."""
        dist, q = {c: 0 for c in cells}, deque(cells)
        while q:
            r, c = q.popleft()
            for dr, dc in STEPS:
                n = (r + dr, c + dc)
                if n not in dist and self.walkable(*n):
                    dist[n] = dist[(r, c)] + 1
                    q.append(n)
        return dist

    def pick_destination(self, rng=random, min_steps=60):
        reach = self.bfs(self.start)
        options = [k for k, cells in self.rooms.items()
                   if any(c in reach and reach[c] >= min_steps for c in cells)]
        return rng.choice(options or list(self.rooms))

    # ------------------------------------------------------------ flashlight
    def _clear(self, a, b):
        (r0, c0), (r1, c1) = a, b
        dr, dc = abs(r1 - r0), abs(c1 - c0)
        sr, sc = (1 if r1 > r0 else -1), (1 if c1 > c0 else -1)
        err, r, c = dc - dr, r0, c0
        while (r, c) != (r1, c1):
            e2 = 2 * err
            if e2 > -dr:
                err -= dr; c += sc
            if e2 < dc:
                err += dc; r += sr
            if (r, c) == (r1, c1):
                return True
            if self.grid[r][c] not in TRANSPARENT:
                return False
        return True

    def visible_from(self, pos, radius=VIEW_RADIUS):
        if pos in self._los:
            return self._los[pos]
        r0, c0 = pos
        seen = set()
        for r in range(max(0, r0 - radius), min(self.rows, r0 + radius + 1)):
            for c in range(max(0, c0 - radius), min(self.cols, c0 + radius + 1)):
                if (r - r0) ** 2 + (c - c0) ** 2 <= radius * radius + radius and self._clear(pos, (r, c)):
                    seen.add((r, c))
        for r, c in [x for x in seen if self.grid[x[0]][x[1]] in TRANSPARENT]:
            for dr in (-1, 0, 1):
                for dc in (-1, 0, 1):
                    if self.inside(r + dr, c + dc) and self.grid[r + dr][c + dc] not in TRANSPARENT:
                        seen.add((r + dr, c + dc))
        seen = frozenset(seen)
        self._los[pos] = seen
        return seen

    def blank(self, v=0):
        return [[v] * self.cols for _ in range(self.rows)]

    # ------------------------------------------------------------ signs
    def sign_spot(self, pos, heading, visible, used, anchors, height, width=4, avoid=(), spacing=14):
        """Top-left cell of a width x height block of floor for a sign, in view and ahead of the
        walker, at least `spacing` cells from earlier signs. Blocks that touch a wall along a whole
        side win (a panel mounted on the wall); open floor is the fallback."""
        best = None
        for r, c in visible:
            block = [(r + i, c + j) for i in range(height) for j in range(width)]
            if not all(self.inside(*x) and self.grid[x[0]][x[1]] == "F" and x in visible and x not in used
                       and x != pos and x not in avoid for x in block):
                continue
            mid = (r + height / 2, c + width / 2)
            if any(math.dist(mid, a) < spacing for a in anchors):
                continue
            d = math.dist(mid, pos)
            if d < 3:
                continue
            solid = lambda cells: all(self.inside(*x) and self.grid[x[0]][x[1]] in "WB" for x in cells)
            on_wall = (solid([(r + i, c - 1) for i in range(height)]) or
                       solid([(r + i, c + width) for i in range(height)]) or
                       solid([(r - 1, c + j) for j in range(width)]) or
                       solid([(r + height, c + j) for j in range(width)]))
            ahead = ((mid[0] - pos[0]) * heading[0] + (mid[1] - pos[1]) * heading[1]) / d
            score = 3 * on_wall + 2 * ahead - d / VIEW_RADIUS
            if best is None or score > best[0]:
                best = (score, (r, c), mid)
        return (best[1], best[2]) if best else (None, None)


def wrap(text, width=11):
    """Break sign text into short lines that fit a 4-cell sign."""
    lines, line = [], ""
    for word in text.split():
        while len(word) > width:
            if line:
                lines.append(line); line = ""
            lines.append(word[:width]); word = word[width:]
        if not line:
            line = word
        elif len(line) + 1 + len(word) <= width:
            line += " " + word
        else:
            lines.append(line); line = word
    if line:
        lines.append(line)
    return lines


# ---------------------------------------------------------------- model inputs
def lost_features(path, bumps, t, dest_dist_now, dest_dist_then):
    """How a walker has moved over the last stretch (all scaled to roughly 0..1)."""
    recent = path[-30:]
    revisit = 1 - len(set(recent)) / max(1, len(recent))
    turns = sum(1 for a, b, c in zip(recent, recent[1:], recent[2:])
                if (b[0] - a[0], b[1] - a[1]) != (c[0] - b[0], c[1] - b[1])) / max(1, len(recent))
    span = math.dist(recent[0], recent[-1]) / max(1, len(recent))
    progress = (dest_dist_then - dest_dist_now) / 30
    return [round(x, 3) for x in (revisit, turns, span, max(-1, min(1, progress)),
                                  min(1, bumps / 10), min(1, t / 300))]


def desire_features(pushes, pause, straight, unexplored, closer):
    """How one bump into a wall happened."""
    return [min(1, pushes / 5), min(1, pause / 5), straight, float(unexplored), float(closer)]
