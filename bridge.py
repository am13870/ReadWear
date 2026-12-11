import asyncio
import re
import sys
import csv
import json
import math
import queue
import random
import threading
import time
from datetime import datetime
from pathlib import Path

from core import (REMEMBERED, REVEAL, ROOT, STEPS, UNSEEN, VISIBLE, YOU, Floor,
                  desire_features, excel_cell, lost_features, map_cell, wrap)

WORKBOOK = ROOT / "read_wear_itp.xlsx"
DATA, LOGS = ROOT / "data", ROOT / "logs"
PHRASES = json.loads((ROOT / "phrases.json").read_text())
ARROW = {(-1, 0): "↑", (1, 0): "↓", (0, -1): "←", (0, 1): "→"}
STAGE_STEPS = (80, 200)
SIGN_EVERY = 15
SIGN_SPACING = 18
START_ZOOM = 224
CAMERA_FRAME = 0.25
AREA_NAME_SIZE = 7
AREA_NAME_COLOUR = (0x57, 0x06, 0x8C)
TOUR_ZOOM = 160
TOUR_SECONDS = 14
ZOOM_STEPS = 10
REVEAL_SECONDS = 8
CRACK_AT, FALL_AT = (1.0, 2.0), 3.0
SHEET_NAME, REVEAL_NAME = "Sheet1", "ITP, 4th floor"
POLL = 0.05

class Excel:
    def __init__(self, path):
        import xlwings as xw
        name = Path(path).name
        book = next((b for app in xw.apps for b in app.books if Path(b.fullname).name == name), None)
        self.book = book or xw.Book(str(path))
        self.app = self.book.app
        names = [sh.name for sh in self.book.sheets]
        self.sheet = self.book.sheets[SHEET_NAME if SHEET_NAME in names else REVEAL_NAME]

    def selection(self):
        try:
            rng = self.app.selection
            return (rng.row, rng.column) if rng is not None and rng.sheet.name == self.sheet.name else None
        except Exception:
            return None

    def where(self):
        """(sheet name, row, column) of the selection, on any sheet."""
        try:
            rng = self.app.selection
            return (rng.sheet.name, rng.row, rng.column) if rng is not None else None
        except Exception:
            return None

    def show(self, name, cell="A1"):
        try:
            sh = self.sheet if name == "floor" else self.book.sheets[name]
            sh.activate()
            if cell:
                sh.range(cell).select()
        except Exception:
            pass

    def state(self, row, value):
        self.book.sheets["State"].range((row, 2)).value = value

    def write(self, sheet, cell, rows):
        self.book.sheets[sheet].range(cell).value = rows

    def select(self, xr, xc):
        try:
            self.sheet.range((xr, xc)).select()
        except Exception:
            pass

    def block(self, sheet, r0, c0, rows):
        self.book.sheets[sheet].range((r0 + 1, c0 + 1)).value = rows

    def grid(self, sheet, rows, cols):
        return self.book.sheets[sheet].range((1, 1), (rows, cols)).value

    def text(self, xr, xc, value):
        self.sheet.range((xr, xc)).value = "" if value is None else value

    def area_name(self, xr, xc, name):
        rng = self.sheet.range((xr, xc))
        rng.value = name
        try:
            rng.font.bold, rng.font.size, rng.font.color = True, AREA_NAME_SIZE, AREA_NAME_COLOUR
        except Exception:
            pass

    def column_text(self, xr, xc, lines):
        self.sheet.range((xr, xc)).value = [["'" + x if x else ""] for x in lines]

    def message(self, text):
        self.book.sheets["State"].range("B1").value = text

    def _win(self):
        return self.app.api.active_window if sys.platform == "darwin" else self.app.api.ActiveWindow

    def view(self):
        self.view_error = None
        try:
            w = self._win()
            addr = w.visible_range.get_address() if sys.platform == "darwin" else w.VisibleRange.Address
            m = re.match(r"\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)", addr)
            col = lambda s: sum((ord(ch) - 64) * 26 ** i for i, ch in enumerate(reversed(s)))
            c0, r0, c1, r1 = col(m.group(1)), int(m.group(2)), col(m.group(3)), int(m.group(4))
            return r0, c0, r1 - r0 + 1, c1 - c0 + 1
        except Exception as e:
            self.view_error = repr(e)
            return None

    def scroll_to(self, row, col):
        self.scroll_error = None
        try:
            w = self._win()
            if sys.platform == "darwin":
                w.scroll_row.set(row); w.scroll_column.set(col)
            else:
                w.ScrollRow, w.ScrollColumn = row, col
        except Exception as e:
            self.scroll_error = repr(e)

    def zoom(self, value=None):
        try:
            w = self._win()
            if value is None:
                return w.zoom.get() if sys.platform == "darwin" else w.Zoom
            if sys.platform == "darwin":
                w.zoom.set(int(value))
            else:
                w.Zoom = int(value)
        except Exception:
            return None

    def rename(self, name):
        try:
            self.sheet.name = name
        except Exception:
            pass

    def save(self):
        try:
            self.book.save()
        except Exception as e:
            print("  could not save:", e)

class Sketch:

    def __init__(self, port=8765):
        self.inbox, self.clients, self.port = queue.Queue(), set(), port
        self.loop = asyncio.new_event_loop()
        threading.Thread(target=self._run, daemon=True).start()

    def _run(self):
        import websockets
        asyncio.set_event_loop(self.loop)

        async def handler(ws):
            self.clients.add(ws)
            self.inbox.put({"type": "hello"})
            try:
                async for raw in ws:
                    self.inbox.put(json.loads(raw))
            finally:
                self.clients.discard(ws)

        async def main():
            async with websockets.serve(handler, "localhost", self.port):
                await asyncio.Future()

        self.loop.run_until_complete(main())

    @property
    def connected(self):
        return bool(self.clients)

    def send(self, msg):
        raw = json.dumps(msg)
        for ws in list(self.clients):
            asyncio.run_coroutine_threadsafe(ws.send(raw), self.loop)

class Walk:
    def __init__(self, xl, sketch):
        self.xl, self.sk = xl, sketch
        self.fl = Floor()
        DATA.mkdir(exist_ok=True); LOGS.mkdir(exist_ok=True)
        self.lost_data = self._load("lost.json", [])
        self.desire_data = self._load("desire.json", [])
        self.pressure = {tuple(map(int, k.split(","))): v for k, v in self._load("walls.json", {}).items()}
        types = xl.grid("TYPE", self.fl.rows, self.fl.cols)
        for r, row in enumerate(types):
            for c, v in enumerate(row):
                if v == "H":
                    self.fl.knock_down(r, c)
        self.wear = [[int(v or 0) for v in row] for row in xl.grid("WEAR", self.fl.rows, self.fl.cols)]
        self.vis = self.fl.blank(-1)
        self.me = self.fl.blank(-1)
        self.crack = [[int(v or 0) for v in row] for row in xl.grid("CRACK", self.fl.rows, self.fl.cols)]
        self.pending = {}
        self.next_id = 0
        self.mood_p = None
        self.board = self._load("leaderboard.json", [])
        self.visitor = len(self.board)
        for name, (r, c) in self.fl.labels.items():
            if name.isdigit():
                xl.text(*excel_cell(r, c), "'" + name)
        self.no_signs = (set(self.fl.labels.values()) | {c for cells in self.fl.rooms.values() for c in cells}
                         | {(r, c + k) for _, r, c in self.fl.zones for k in range(8)})
        self.zoom0 = None

    @staticmethod
    def _load(name, default):
        p = DATA / name
        return json.loads(p.read_text()) if p.exists() else default

    def _save_data(self):
        (DATA / "lost.json").write_text(json.dumps(self.lost_data))
        (DATA / "desire.json").write_text(json.dumps(self.desire_data))
        (DATA / "leaderboard.json").write_text(json.dumps(self.board))
        (DATA / "walls.json").write_text(json.dumps({f"{r},{c}": v for (r, c), v in self.pressure.items()}))

    def train(self):
        self.sk.send({"type": "train", "lost": self.lost_data, "desire": self.desire_data})

    def start(self, restart=False):
        if not restart:
            self.visitor += 1
        self.phase = "intro"
        self.dest = self.fl.pick_destination()
        self.dist = self.fl.distance_field(list(self.fl.rooms[self.dest]))
        self.shortest = self.dist.get(self.fl.start)
        self.pos = self.fl.start
        self.path, self.t0, self.t_first = [self.pos], time.time(), None
        self.board_shown = True
        self.seen = set(self.fl.visible_from(self.pos))
        self.me_now = self.fl.blank(0)
        self.me_now[self.pos[0]][self.pos[1]] = 1
        self.bumps, self.snapshots, self.bump_events = 0, [], []
        self.walls_broken = 0
        self.signs, self.last_sign, self.mood_p = [], 0, None
        self.last_move_t, self.push = time.time(), (None, 0)
        self.events = [(0, "start", *self.pos, self.dest)]
        self.xl.rename(SHEET_NAME)
        for _, r, c in self.fl.zones:
            self.xl.text(*excel_cell(r, c), None)
        self.xl.message(f"Find room {self.dest}.")
        self.xl.state(2, self.dest)
        self.xl.state(3, self.visitor)
        self._push()
        self.xl.show("Start")
        print(f"\nVisitor {self.visitor}: find {self.dest} ({self.shortest} steps away). Waiting on the Start sheet.")

    def begin(self):
        self.phase = "walk"
        self.xl.show("floor", None)
        self.xl.zoom(START_ZOOM)
        self.xl.select(*excel_cell(*self.pos))
        self.cam = None
        self._follow(force=True)
        if self.cam is None:
            print("  window following is OFF: Excel did not report its window:", self.xl.view_error)

    def _diff(self, sheet, cur, new):
        ch = [(r, c) for r in range(self.fl.rows) for c in range(self.fl.cols) if cur[r][c] != new[r][c]]
        if not ch:
            return
        r0, r1 = min(r for r, _ in ch), max(r for r, _ in ch)
        c0, c1 = min(c for _, c in ch), max(c for _, c in ch)
        self.xl.block(sheet, r0, c0, [row[c0:c1 + 1] for row in new[r0:r1 + 1]])
        for r in range(r0, r1 + 1):
            cur[r][c0:c1 + 1] = new[r][c0:c1 + 1]

    def _push(self, vis=None):
        if vis is None:
            here = self.fl.visible_from(self.pos)
            vis = self.fl.blank(UNSEEN)
            for r, c in self.seen:
                vis[r][c] = REMEMBERED
            for r, c in here:
                vis[r][c] = VISIBLE
            vis[self.pos[0]][self.pos[1]] = YOU
        self._diff("VIS", self.vis, vis)
        self._diff("ME", self.me, self.me_now)

    def _log(self, event, cell, extra=""):
        self.events.append((round(time.time() - self.t0, 2), event, cell[0], cell[1], extra))

    def tick(self):
        self._answers()
        if self.phase == "intro":
            w = self.xl.where()
            if w and w[0] == "Start" and (w[1], w[2]) != (1, 1):
                self.begin()
            return
        if self.phase == "reveal" and not self.board_shown and time.time() - self.reveal_t > REVEAL_SECONDS:
            self.board_shown = True
            self._show_board()
        sel = self.xl.selection()
        if sel is None or self.phase != "walk" or sel == excel_cell(*self.pos):
            return
        target = map_cell(*sel)
        (r, c), (pr, pc) = target, self.pos
        steps = []
        if r == pr or c == pc:
            dr, dc = (r > pr) - (r < pr), (c > pc) - (c < pc)
            cur = self.pos
            while cur != target:
                nxt = (cur[0] + dr, cur[1] + dc)
                if not self.fl.walkable(*nxt):
                    self._bump(nxt, (dr, dc))
                    break
                steps.append(nxt)
                cur = nxt
        for s in steps:
            self._step(s)
        if steps:
            self._after_move()
        if not steps or self.pos != target:
            self.xl.select(*excel_cell(*self.pos))

    def _step(self, s):
        if self.t_first is None:
            self.t_first = time.time()
        self.pos = s
        self.path.append(s)
        self.me_now[s[0]][s[1]] += 1
        self.seen |= self.fl.visible_from(s)
        self.last_move_t = time.time()
        self._log("step", s)
        n = len(self.path) - 1
        if n % 10 == 0 and n >= 30:
            past = self.path[-31]
            x = lost_features(self.path, self.bumps, time.time() - self.t0,
                              self.dist.get(s, 99), self.dist.get(past, 99))
            self.snapshots.append((n, x))
            self._ask("lost", x, ("mood",))

    def _after_move(self):
        self._push()
        self._follow()
        if self.pos in self.fl.rooms[self.dest]:
            return self._arrive()
        if len(self.path) - 1 - self.last_sign >= SIGN_EVERY:
            self._sign()

    def _follow(self, force=False):
        if force or self.cam is None or len(self.path) % 60 == 0:
            v = self.xl.view()
            if not v:
                return
            self.cam = list(v)
        top, left, rows, cols = self.cam
        xr, xc = excel_cell(*self.pos)
        if force:
            top, left = max(1, xr - rows // 2), max(1, xc - cols // 2)
        else:
            mr, mc = max(2, int(rows * CAMERA_FRAME)), max(2, int(cols * CAMERA_FRAME))
            if xr < top + mr:
                top = max(1, xr - mr)
            elif xr > top + rows - 1 - mr:
                top = xr - (rows - 1 - mr)
            if xc < left + mc:
                left = max(1, xc - mc)
            elif xc > left + cols - 1 - mc:
                left = xc - (cols - 1 - mc)
        if force or (top, left) != (self.cam[0], self.cam[1]):
            self.xl.scroll_to(top, left)
            self.cam[0], self.cam[1] = top, left

    def _bump(self, cell, d):
        self.bumps += 1
        self._log("bump", cell)
        if not self.fl.breakable(*cell):
            return
        same = self.push[0] == cell
        self.push = (cell, self.push[1] + 1 if same else 1)
        beyond = (cell[0] + d[0], cell[1] + d[1])
        recent = self.path[-6:]
        moves = [(b[0] - a[0], b[1] - a[1]) for a, b in zip(recent, recent[1:])]
        straight = sum(1 for m in moves if m == d) / max(1, len(moves))
        x = desire_features(self.push[1], time.time() - self.last_move_t, straight,
                            beyond not in self.seen, self.dist.get(beyond, 999) < self.dist.get(self.pos, 999))
        self.bump_events.append({"step": len(self.path) - 1, "cell": cell, "beyond": beyond, "x": x})
        self._ask("desire", x, ("wall", cell))

    def _press(self, cell, p):
        self.pressure[cell] = self.pressure.get(cell, 0) + p
        v = self.pressure[cell]
        if v >= FALL_AT and self.fl.breakable(*cell):
            self.fl.knock_down(*cell)
            self.xl.block("TYPE", cell[0], cell[1], [["H"]])
            self.crack[cell[0]][cell[1]] = 0
            self.xl.block("CRACK", cell[0], cell[1], [[0]])
            self.dist = self.fl.distance_field(list(self.fl.rooms[self.dest]))
            self._log("wall_falls", cell)
            self.walls_broken += 1
            print(f"  a wall fell at {cell}")
            self._push()
        else:
            stage = sum(v >= t for t in CRACK_AT)
            if stage != self.crack[cell[0]][cell[1]]:
                self.crack[cell[0]][cell[1]] = stage
                self.xl.block("CRACK", cell[0], cell[1], [[stage]])

    def _mood(self):
        p = self.mood_p
        if p is None:                       # no trained model yet: a plain rule
            recent = self.path[-30:]
            revisit = 1 - len(set(recent)) / max(1, len(recent))
            return "lost" if revisit > 0.35 else "focused" if len(self.path) < 40 else "wandering"
        return "lost" if p < 0.35 else "focused" if p > 0.65 else "wandering"

    def _arrow_at(self, cell, prefer):
        if cell not in self.dist:
            near = [(cell[0] + a, cell[1] + b) for a in (-1, 0, 1) for b in (-1, 0, 1)]
            near = [n for n in near if n in self.dist]
            if not near:
                return prefer
            cell = min(near, key=lambda n: self.dist[n])
        runs = {}
        for d in STEPS:
            cur, run = cell, 0
            while run < 15:
                n = (cur[0] + d[0], cur[1] + d[1])
                if n not in self.dist or self.dist[n] >= self.dist[cur]:
                    break
                cur, run = n, run + 1
            runs[d] = run
        top = max(runs.values())
        if top == 0:
            return prefer
        ties = [d for d in STEPS if runs[d] == top]
        return prefer if prefer in ties else ties[0]

    def _sign(self):
        n = len(self.path) - 1
        stage = "1" if n < STAGE_STEPS[0] else "2" if n < STAGE_STEPS[1] else "3"
        best = min(STEPS, key=lambda d: self.dist.get((self.pos[0] + d[0], self.pos[1] + d[1]), 9999))
        here = self.fl.visible_from(self.pos)
        near = [k for k, cell in self.fl.labels.items() if cell in here and k != self.dest] or [self.dest]
        mood = self._mood()
        text = random.choice(PHRASES[stage][mood]).format(
            arrow=ARROW[best], dest=self.dest, room=random.choice(near), steps=n)
        lines = wrap(text)
        used = {x for s in self.signs for x in s["cells"]}
        corner, mid = self.fl.sign_spot(self.pos, best, here, used, [s["mid"] for s in self.signs],
                                        len(lines), avoid=self.no_signs, spacing=SIGN_SPACING)
        if not corner:
            return
        r, c = corner
        arrow = ARROW[self._arrow_at((int(mid[0]), int(mid[1])), best)]
        if arrow != ARROW[best]:
            text = text.replace(ARROW[best], arrow)
            lines = wrap(text)
        if self.signs:
            old = self.signs[-1]
            self.xl.column_text(*excel_cell(*old["corner"]), [None] * old["h"])
        cells = [(r + i, c + j) for i in range(len(lines)) for j in range(4)]
        self.signs.append({"corner": corner, "mid": mid, "cells": cells, "h": len(lines), "lines": lines})
        self.last_sign = n
        self.xl.block("TYPE", r, c, [["S"] * 4 for _ in lines])
        self.xl.column_text(*excel_cell(r, c), lines)
        self._log("sign", corner, f"{stage}|{mood}|{text}")

    def _clear_signs(self):
        for s in self.signs:
            r, c = s["corner"]
            self.xl.block("TYPE", r, c, [[self.fl.code(r + i, c + j) for j in range(4)] for i in range(s["h"])])
            self.xl.column_text(*excel_cell(r, c), [None] * s["h"])
        self.signs = []

    def _label_at(self, cell):
        return next((k for k, v in self.fl.labels.items() if v == cell), None)

    def _ask(self, model, x, action):
        if not self.sk.connected:
            return self._apply(action, None)
        self.next_id += 1
        self.pending[self.next_id] = action
        self.sk.send({"type": "predict", "model": model, "id": self.next_id, "x": x})

    def _answers(self):
        while not self.sk.inbox.empty():
            msg = self.sk.inbox.get()
            if msg.get("type") == "hello":
                print("  sketch connected")
                self.train()
            elif msg.get("type") == "prediction":
                action = self.pending.pop(msg["id"], None)
                if action:
                    self._apply(action, msg.get("p"))

    def _apply(self, action, p):
        if action[0] == "mood":
            self.mood_p = p
        elif action[0] == "wall" and self.phase == "walk":
            if p is None:
                p = 0.6 if self.push[1] >= 2 else 0.25
            self._press(action[1], p)

    def _arrive(self):
        self.phase = "reveal"
        n = len(self.path) - 1
        secs = round(time.time() - (self.t_first or self.t0), 1)
        self._log("arrive", self.pos, self.dest)
        self._push(self.fl.blank(REVEAL))
        for sg in self.signs:
            self.xl.column_text(*excel_cell(*sg["corner"]), sg["lines"])
        self.xl.rename(REVEAL_NAME)
        self.xl.message(f"{self.dest}, in {n} steps and {secs // 60:.0f}:{secs % 60:02.0f}. "
                        f"You were on the ITP floor all along.")
        for name, r, c in self.fl.zones:
            self.xl.area_name(*excel_cell(r, c), name)
        self._tour()
        self.board.append({"visitor": self.visitor, "room": self.dest, "shortest": self.shortest,
                           "steps": n, "seconds": secs, "walls": self.walls_broken})
        self.reveal_t, self.board_shown = time.time(), False
        for step, x in self.snapshots:
            self.lost_data.append([x, int(n - step <= 60)])
        later = {cell: i for i, cell in enumerate(self.path)}
        for b in self.bump_events:
            self.desire_data.append([b["x"], int(later.get(b["beyond"], -1) > b["step"])])
        self._save_data()
        self._save_visit(n)
        print(f"  arrived in {n} steps, {secs} s. Leaderboard in {REVEAL_SECONDS} s. Enter = next visitor")

    def _tour(self):
        if not self.xl.view():
            return
        self.xl.zoom(TOUR_ZOOM)
        v = self.xl.view()
        if not v:
            return
        rows_on_screen, cols_on_screen = v[2], v[3]
        cols = [excel_cell(r, c)[1] for _, r, c in self.fl.zones] or [excel_cell(0, self.fl.cols // 2)[1]]
        mid = sum(cols) / len(cols)
        left = max(1, int(mid - cols_on_screen / 2))
        first, last = 1, max(1, self.fl.rows + 3 - rows_on_screen + 2)
        frames = max(1, int(TOUR_SECONDS / 0.05))
        for k in range(frames + 1):
            t = k / frames
            ease = t * t * (3 - 2 * t)
            self.xl.scroll_to(int(first + (last - first) * ease), left)
            time.sleep(0.05)
        v, z = self.xl.view(), self.xl.zoom()
        if v and z:
            goal = max(10, min(z, z * v[2] / (self.fl.rows + 6)))
            for k in range(1, ZOOM_STEPS + 1):
                self.xl.zoom(z + (goal - z) * k / ZOOM_STEPS)
                time.sleep(0.06)
            self.xl.scroll_to(1, 1)

    def _show_board(self):
        ranked = sorted(self.board, key=lambda e: (e["steps"] / max(1, e["shortest"] or 1), e["seconds"]))
        rows, place = [], None
        for i, e in enumerate(ranked[:40]):
            ratio = e["steps"] / max(1, e["shortest"] or 1)
            if e["visitor"] == self.visitor:
                place = i + 1
            room = int(e["room"]) if str(e["room"]).isdigit() else e["room"]
            rows.append([i + 1, e["visitor"], room, e["shortest"], e["steps"], e.get("walls", 0),
                         f"{int(e['seconds'] // 60)}:{int(e['seconds'] % 60):02d}"])
        rows += [[None] * 7] * (40 - len(rows))
        me = self.board[-1]
        self.xl.state(4, f"Visitor {self.visitor}: room {me['room']} in {me['steps']} steps "
                         f"(shortest route {me['shortest']}), {int(me['seconds'] // 60)}:{int(me['seconds'] % 60):02d}. "
                         f"Place {place} of {len(self.board)}.")
        self.xl.write("Results", "B7", rows)
        self.xl.show("Results")

    def _save_visit(self, n):
        name = f"visit-{datetime.now():%Y%m%d-%H%M%S}-{self.visitor:03d}"
        with open(LOGS / f"{name}.csv", "w", newline="") as f:
            w = csv.writer(f)
            w.writerow(["t", "event", "row", "col", "extra"])
            w.writerows(self.events)
        with open(LOGS / "visits.jsonl", "a") as f:
            f.write(json.dumps({"file": name, "dest": self.dest, "steps": n,
                                "shortest": self.shortest,
                                "seconds": round(time.time() - self.t0, 1), "bumps": self.bumps,
                                "signs": len(self.signs)}) + "\n")

    def next_visitor(self):
        for r, c in set(self.path):
            self.wear[r][c] += 1
        self.xl.block("WEAR", 0, 0, self.wear)
        self._clear_signs()
        self._save_data()
        self.xl.save()
        self.train()
        self.start()


def main():
    import queue as q
    walk = Walk(Excel(WORKBOOK), Sketch())
    walk.start()
    print("Arrow keys walk.  Terminal: Enter = next visitor · r = restart · q = quit")
    cmds = q.Queue()
    threading.Thread(target=lambda: [cmds.put(input().strip().lower()) for _ in iter(int, 1)], daemon=True).start()
    try:
        while True:
            walk.tick()
            while not cmds.empty():
                c = cmds.get()
                if c == "q":
                    raise KeyboardInterrupt
                if c == "r":
                    walk.board_shown = True; walk._clear_signs(); walk.start(restart=True)
                elif c == "" and walk.phase == "reveal":
                    walk.next_visitor()
            time.sleep(POLL)
    except KeyboardInterrupt:
        walk._clear_signs(); walk._save_data(); walk.xl.save()
        print("\nSaved.")


if __name__ == "__main__":
    main()
