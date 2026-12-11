import json
from collections import deque

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

START_LINES = [
    "You are the yellow cell. Use arrow keys to move.",
    "",
    "You only see what is close to you.",
    "Places you have passed stay grey, and your own path stays gold.",
    "",
    "Find the room named below - a revelation may come after you do.",
    "",
    "Wayfinding is spreadsheets is complicated, but signs may help you.",
    "",
    "If a wall is in your way, see what happens if you bump into it a couple times.",
    "",
    "Do not use keys other than arrows and do not click around.",
]

from core import COL0, ROOT, ROW0, Floor, excel_cell

SRC = ROOT / "source" / "itp_floor_map.xlsx"
START_EXCEL = (98, 85)
CODES = {"595959": "W", "262626": "B", "C00000": "X", "FFC7CE": "D"}

WALL, SOLID, FOG, FOG_GRID = "595959", "262626", "262626", "333333"
MEM_WALL, MEM_FLOOR, MEM_TRACE, MEM_GRID = "404040", "7F7F7F", "BF9000", "8C8C8C"
YOU, TRACE = "FFC000", "FFF2CC"
SIGN, MEM_SIGN = "4472C4", "2F5597"
WEAR = ["F2F2F2", "D9D9D9", "BFBFBF"]


def note_font(path, font="Calibri", size=11):
    import shutil
    import zipfile
    tmp = path.with_suffix(".tmp")
    run = f'<r><rPr><sz val="{size}"/><rFont val="{font}"/><family val="2"/></rPr><t xml:space="preserve">'
    with zipfile.ZipFile(path) as src, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as out:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename.startswith("xl/comments/") and item.filename.endswith(".xml"):
                data = data.decode().replace("<text><t>", "<text>" + run).replace("</t></text>", "</t></r></text>").encode()
            out.writestr(item, data)
    shutil.move(tmp, path)


def build_start(wb):
    sh = wb.create_sheet("Start")
    sh.sheet_view.zoomScale = 150
    sh.column_dimensions["A"].width = 3
    sh.column_dimensions["B"].width = 90
    big = lambda size, bold=False, colour="000000": Font(name="Calibri", size=size, bold=bold, color=colour)
    row = 2
    sh.cell(row, 2, "Read Wear").font = big(26, True); sh.row_dimensions[row].height = 36
    row += 2
    for line in START_LINES:
        if line:
            sh.cell(row, 2, line).font = big(16)
            sh.row_dimensions[row].height = 24
        else:
            sh.row_dimensions[row].height = 10
        row += 1
    row += 1
    sh.cell(row, 2, "Your room").font = big(14, colour="7F7F7F"); row += 1
    sh.cell(row, 2, "=State!B2").font = big(40, True); sh.row_dimensions[row].height = 54
    row += 2
    sh.cell(row, 2, "Press any arrow key to begin.").font = big(14, colour="7F7F7F")
    sh.sheet_view.selection[0].activeCell = sh.sheet_view.selection[0].sqref = "A1"


def build_results(wb):
    sh = wb.create_sheet("Results")
    sh.sheet_view.zoomScale = 150
    big = lambda size, bold=False, colour="000000": Font(name="Calibri", size=size, bold=bold, color=colour)
    sh.column_dimensions["A"].width = 3
    for col, width in zip("BCDEFGH", (8, 10, 11, 16, 9, 14, 9)):
        sh.column_dimensions[col].width = width
    sh["B2"] = "You were on the ITP floor all along."
    sh["B2"].font = big(24, True); sh.row_dimensions[2].height = 34
    sh["B4"] = "=State!B4"
    sh["B4"].font = big(14); sh.row_dimensions[4].height = 22
    sh["B5"] = "Ranked by steps taken compared with the shortest route."
    sh["B5"].font = big(11, colour="7F7F7F")
    header = ["Rank", "Visitor", "Room", "Shortest route", "Steps", "Walls broken", "Time"]
    for j, h in enumerate(header):
        c = sh.cell(6, 2 + j, h)
        c.font = big(13, True)
        c.alignment = Alignment(horizontal="center")
        c.fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
    sh.row_dimensions[6].height = 22
    for r in range(7, 47):
        sh.row_dimensions[r].height = 20
        for j in range(7):
            sh.cell(r, 2 + j).font = big(13)
            sh.cell(r, 2 + j).alignment = Alignment(horizontal="center")
    rng = "B7:H46"
    sh.conditional_formatting.add(rng, FormulaRule(formula=["AND($C7<>\"\",$C7=State!$B$3)"], stopIfTrue=True,
                                  fill=PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid"),
                                  font=Font(bold=True)))
    sh.conditional_formatting.add(rng, FormulaRule(formula=["AND($C7<>\"\",MOD(ROW(),2)=0)"], stopIfTrue=True,
                                  fill=PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")))


def ignore_number_text(path):
    import shutil
    import zipfile
    tmp = path.with_suffix(".tmp")
    tag = '<ignoredErrors><ignoredError sqref="A1:XFD1048576" numberStoredAsText="1"/></ignoredErrors>'
    with zipfile.ZipFile(path) as src, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as out:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename.startswith("xl/worksheets/sheet") and b"VIS!A1" in data:
                data = data.replace(b"</worksheet>", tag.encode() + b"</worksheet>")
            out.writestr(item, data)
    shutil.move(tmp, path)


def read_source():
    ws = load_workbook(SRC)["Sheet1"]
    rows, cols = ws.max_row - ROW0 + 4, ws.max_column - COL0 + 4
    g, labels, zones = [], {}, []
    for r in range(rows):
        line = []
        for c in range(cols):
            cell = ws.cell(r + ROW0, c + COL0)
            f = cell.fill
            rgb = (f.start_color.rgb or "")[-6:] if f.fill_type == "solid" else ""
            line.append(CODES.get(rgb, "F"))
            if cell.value not in (None, ""):
                if cell.font is not None and cell.font.b:
                    zones.append([str(cell.value), r, c])
                else:
                    labels[str(cell.value)] = (r, c)
        g.append(line)
    seen, q = {(0, 0)}, deque([(0, 0)])
    while q:
        r, c = q.popleft()
        for dr, dc in ((1, 0), (-1, 0), (0, 1), (0, -1)):
            n = (r + dr, c + dc)
            if 0 <= n[0] < rows and 0 <= n[1] < cols and n not in seen and g[n[0]][n[1]] == "F":
                seen.add(n); q.append(n)
    for r, c in seen:
        g[r][c] = "O"
    return g, labels, zones, rows, cols


def rooms_from(g, labels, start):
    rooms = {}
    for name, (r, c) in labels.items():
        if g[r][c] != "F":
            continue
        seen, q = {(r, c)}, deque([(r, c)])
        while q:
            a, b = q.popleft()
            for dr, dc in ((1, 0), (-1, 0), (0, 1), (0, -1)):
                n = (a + dr, b + dc)
                if n not in seen and g[n[0]][n[1]] == "F":
                    seen.add(n); q.append(n)
        if start not in seen and len(seen) < 400:
            rooms[name] = sorted(seen)
    return rooms


def build():
    g, labels, zones, rows, cols = read_source()
    start = (START_EXCEL[0] - ROW0, START_EXCEL[1] - COL0)
    rooms = rooms_from(g, labels, start)
    floor = {"rows": rows, "cols": cols, "grid": ["".join(r) for r in g], "start": start,
             "labels": labels, "rooms": rooms, "zones": zones}
    (ROOT / "map.json").write_text(json.dumps(floor))
    fl = Floor()
    reach = fl.bfs(start)
    rooms = {k: v for k, v in rooms.items() if any(tuple(c) in reach for c in v)}
    floor["rooms"] = rooms
    (ROOT / "map.json").write_text(json.dumps(floor))
    fl = Floor()

    wb = Workbook()
    wb._named_styles["Normal"].font = Font(name="Calibri", size=11)
    ws = wb.active
    ws.title = "Sheet1"
    for col in range(1, cols + COL0 + 3):
        ws.column_dimensions[get_column_letter(col)].width = 1.71
    for row in range(ROW0, rows + ROW0 + 3):
        ws.row_dimensions[row].height = 9
    solid = lambda h: PatternFill(start_color=h, end_color=h, fill_type="solid")
    tiny = Font(name="Calibri", size=7)
    for r in range(rows):
        for c in range(cols):
            ws.cell(*excel_cell(r, c)).font = tiny
            code = g[r][c]
            if code in "WX":
                ws.cell(*excel_cell(r, c)).fill = solid(WALL)
            elif code == "B":
                ws.cell(*excel_cell(r, c)).fill = solid(SOLID)
    for name, (r, c) in labels.items():
        cell = ws.cell(*excel_cell(r, c), name)
        cell.font = Font(name="Calibri", size=7, color="FFFFFF" if g[r][c] == "B" else "000000")
        cell.alignment = Alignment(vertical="center")
    for name, r, c in zones:
        cell = ws.cell(*excel_cell(r, c))
        cell.font = Font(name="Calibri", size=7, bold=True, color="57068C")
        cell.alignment = Alignment(vertical="center")
    sr, _ = excel_cell(*start)
    task = ws.cell(sr, COL0 + cols + 2, "=State!B1")
    task.font = Font(name="Calibri", size=7, bold=True)

    last = excel_cell(rows - 1, cols - 1)
    rng = f"{get_column_letter(COL0)}{ROW0}:{get_column_letter(last[1])}{last[0]}"
    v, t, me, wear, crack = "VIS!A1", "TYPE!A1", "ME!A1", "WEAR!A1", "CRACK!A1"
    from openpyxl.styles import Border, Side

    def grid(h):
        s = Side(style="thin", color=h)
        return Border(left=s, right=s, top=s, bottom=s)

    def rule(f, fill=None, font=None, border=None):
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f], stopIfTrue=True, fill=fill,
                                                       font=Font(color=font) if font else None, border=border))

    rule(f'{t}="O"', font="FFFFFF")
    rule(f"{v}=3", solid(YOU), YOU)
    first = f"{get_column_letter(COL0)}{ROW0}"
    ws.conditional_formatting.add(rng, FormulaRule(
        formula=[f'AND({v}=4,LEN({first})>0,OR({t}="F",{t}="D",{t}="H"))'], stopIfTrue=True))
    rule(f"{v}=0", solid(FOG), FOG, grid(FOG_GRID))
    rule(f'AND({v}=1,{t}="S")', solid(MEM_SIGN), "D9D9D9", grid(MEM_GRID))
    rule(f'AND({v}=1,OR({t}="W",{t}="B",{t}="X"))', solid(MEM_WALL), MEM_WALL, grid(MEM_GRID))
    rule(f"AND({v}=1,{me}>0)", solid(MEM_TRACE), MEM_TRACE, grid(MEM_GRID))
    rule(f"{v}=1", solid(MEM_FLOOR), MEM_FLOOR, grid(MEM_GRID))
    rule(f'{t}="S"', solid(SIGN), "FFFFFF")
    rule(f'AND({t}="W",{crack}>=2)', PatternFill(fill_type="lightGray", fgColor=WALL, bgColor="D9D9D9"))
    rule(f'AND({t}="W",{crack}>=1)', PatternFill(fill_type="darkGray", fgColor=WALL, bgColor="D9D9D9"))
    rule(f'AND({v}=2,{t}="W")', font=WALL)
    rule(f'AND({v}=2,{t}="B")', font=SOLID)
    rule(f"AND({v}>=2,{me}>0)", solid(TRACE), TRACE)
    for steps, colour in ((10, WEAR[2]), (4, WEAR[1]), (1, WEAR[0])):
        rule(f'AND({v}>=2,{wear}>={steps},{t}<>"W")', solid(colour), colour)
    rule(f'AND({v}>=2,{t}="H")', solid("FFFFFF"), "FFFFFF", grid("D9D9D9"))
    rule(f'AND({v}=2,{t}="F")', font="FFFFFF")
    rule(f'AND({v}=2,{t}="D")', font="FFFFFF")

    sv = ws.sheet_view
    sv.selection[0].activeCell = sv.selection[0].sqref = "{}{}".format(
        get_column_letter(excel_cell(*start)[1]), excel_cell(*start)[0])

    st = wb.create_sheet("State")
    for i, (k, v) in enumerate((("message", "Find room ___."), ("room", "___"), ("visitor", 1),
                                ("result", "")), start=1):
        st.cell(i, 1, k); st.cell(i, 2, v)
    build_start(wb)
    build_results(wb)
    vis = fl.blank(0)
    for r, c in fl.visible_from(start):
        vis[r][c] = 2
    vis[start[0]][start[1]] = 3
    for name, data in (("VIS", vis), ("TYPE", [list(x) for x in fl.grid]), ("ME", fl.blank(0)),
                       ("WEAR", fl.blank(0)), ("CRACK", fl.blank(0))):
        sh = wb.create_sheet(name)
        for r, row in enumerate(data, 1):
            for c, val in enumerate(row, 1):
                sh.cell(r, c, val)
        sh.sheet_state = "hidden"
    st.sheet_state = "hidden"
    wb.move_sheet("Start", offset=-wb.index(wb["Start"]))
    wb.active = 0
    wb.save(ROOT / "read_wear_itp.xlsx")
    ignore_number_text(ROOT / "read_wear_itp.xlsx")
    print(f"map {rows}x{cols}, {len(rooms)} possible destinations, start {start}")


if __name__ == "__main__":
    build()
