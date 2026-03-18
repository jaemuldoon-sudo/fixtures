from flask import Flask, request, jsonify, send_file
from flask_cors import CORS
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import date, timedelta
import io

app = Flask(__name__)
CORS(app)

CLOCK_CHANGE = date(2026, 3, 29)
EASTER = date(2026, 4, 5)

MONTHS = {1:"January",2:"February",3:"March",4:"April",5:"May",6:"June",
          7:"July",8:"August",9:"September",10:"October",11:"November",12:"December"}
MONTH_HDR_COLOURS = {
    1:"2196F3",2:"3F51B5",3:"4CAF50",4:"FF9800",5:"E91E63",6:"00BCD4",
    7:"8BC34A",8:"FF5722",9:"9C27B0",10:"795548",11:"607D8B",12:"F44336"
}
MONTH_BG_COLOURS = {
    1:"DCE9F5",2:"E8EAF6",3:"E8F5E9",4:"FFF8E1",5:"FCE4EC",6:"E0F7FA",
    7:"F1F8E9",8:"FBE9E7",9:"F3E5F5",10:"EFEBE9",11:"ECEFF1",12:"FFEBEE"
}

COMP_COLOURS = [
    {"fill":"43A047","sf":"FB8C00","final":"E53935"},  # green
    {"fill":"1B5E20","sf":"BF360C","final":"880E4F"},  # dark green
    {"fill":"1565C0","sf":"F57F17","final":"B71C1C"},  # blue
    {"fill":"6A1B9A","sf":"E65100","final":"880E4F"},  # purple
    {"fill":"00838F","sf":"F9A825","final":"C62828"},  # teal
    {"fill":"4E342E","sf":"558B2F","final":"AD1457"},  # brown
]

DOW_NAMES = ["Mon","Tue","Wed","Thu","Fri","Sat","Sun"]


def get_fixture_dates(start_str, count):
    parts = start_str.split("-")
    cur = date(int(parts[0]), int(parts[1]), int(parts[2]))
    dates = []
    while len(dates) < count:
        dates.append(cur)
        cur += timedelta(days=14)
        if cur >= CLOCK_CHANGE and cur.weekday() != 6:
            while cur.weekday() != 6:
                cur += timedelta(days=1)
    return dates


def round_robin(teams):
    ts = list(teams)
    if len(ts) % 2:
        ts.append(None)
    n = len(ts)
    rounds = []
    for r in range(n - 1):
        rnd = [(ts[i], ts[n-1-i]) for i in range(n//2) if ts[i] and ts[n-1-i]]
        rounds.append(rnd)
        ts.insert(1, ts.pop())
    return rounds


def build_date_map(teams, start_str):
    dates = get_fixture_dates(start_str, 12)
    rounds = round_robin(teams)
    date_map = {}
    for i, (rnd, d) in enumerate(zip(rounds, dates)):
        date_map[d] = i + 1
    idx = len(rounds)
    if idx < len(dates):
        date_map[dates[idx]] = "SF"
    if idx + 1 < len(dates):
        date_map[dates[idx+1]] = "F"
    return date_map


def thin_border():
    s = Side(style='thin', color='DDDDDD')
    return Border(left=s, right=s, top=s, bottom=s)


def cs(c, bg=None, fg="000000", bold=False, size=8, halign="center", valign="center"):
    c.font = Font(name="Arial", size=size, bold=bold, color=fg)
    if bg:
        c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal=halign, vertical=valign)
    c.border = thin_border()


@app.route("/health")
def health():
    return jsonify({"status": "ok"})


@app.route("/generate", methods=["POST"])
def generate():
    data = request.get_json()
    competitions = data.get("competitions", [])

    if not competitions:
        return jsonify({"error": "No competitions provided"}), 400

    # determine date range
    all_starts = []
    for comp in competitions:
        parts = comp["startDate"].split("-")
        all_starts.append(date(int(parts[0]), int(parts[1]), int(parts[2])))

    range_start = min(all_starts)
    # start from first of that month
    cal_start = date(range_start.year, range_start.month, 1)
    cal_end = date(range_start.year, 6, 30)

    all_days = []
    cur = cal_start
    while cur <= cal_end:
        all_days.append(cur)
        cur += timedelta(1)

    wb = Workbook()
    ws = wb.active
    ws.title = "Fixtures"
    ws.sheet_view.showGridLines = False

    num_comps = len(competitions)
    ROW_MONTH = 1
    ROW_DAY   = 2
    ROW_DOW   = 3
    FIRST_COMP_ROW = 4
    ROW_LEG = FIRST_COMP_ROW + num_comps + 2

    ws.row_dimensions[ROW_MONTH].height = 16
    ws.row_dimensions[ROW_DAY].height   = 13
    ws.row_dimensions[ROW_DOW].height   = 13
    for i in range(num_comps):
        ws.row_dimensions[FIRST_COMP_ROW + i].height = 18

    LABEL_COL  = 1
    DATA_START = 2

    ws.column_dimensions["A"].width = 16

    # label column headers
    for row, val in [(ROW_MONTH,""), (ROW_DAY,""), (ROW_DOW,"")]:
        c = ws.cell(row=row, column=LABEL_COL, value=val)
        cs(c, bg="FAFAFA", size=9, halign="left")

    for i, comp in enumerate(competitions):
        row = FIRST_COMP_ROW + i
        c = ws.cell(row=row, column=LABEL_COL, value=comp["name"])
        colours = COMP_COLOURS[i % len(COMP_COLOURS)]
        cs(c, bg="FAFAFA", fg=colours["fill"], bold=True, size=10, halign="left")

    # build date maps for each competition
    date_maps = []
    for comp in competitions:
        dm = build_date_map(comp["teams"], comp["startDate"])
        date_maps.append(dm)

    month_cols = {}

    for di, d in enumerate(all_days):
        col = DATA_START + di
        col_letter = get_column_letter(col)
        ws.column_dimensions[col_letter].width = 2.4

        m = d.month
        month_cols.setdefault(m, []).append(col)

        is_weekend = d.weekday() >= 5
        base_bg = "EEEEEE" if is_weekend else "F5F5F5"
        mc = MONTH_BG_COLOURS.get(m, "FFFFFF")

        day_c = ws.cell(row=ROW_DAY, column=col, value=d.day)
        cs(day_c, bg=mc, fg="546E7A", size=7)

        is_easter = (d == EASTER)
        dow_bg = "F44336" if is_easter else mc
        dow_fg = "FFFFFF" if is_easter else ("757575" if is_weekend else "9E9E9E")
        dow_c = ws.cell(row=ROW_DOW, column=col, value=DOW_NAMES[d.weekday()])
        cs(dow_c, bg=dow_bg, fg=dow_fg, size=6)

        for i, (comp, dm) in enumerate(zip(competitions, date_maps)):
            row = FIRST_COMP_ROW + i
            colours = COMP_COLOURS[i % len(COMP_COLOURS)]
            cell = ws.cell(row=row, column=col)
            val = dm.get(d)
            if val == "F":
                cs(cell, bg=colours["final"], fg="FFFFFF", bold=True, size=8)
                cell.value = "F"
            elif val == "SF":
                cs(cell, bg=colours["sf"], fg="FFFFFF", bold=True, size=8)
                cell.value = "SF"
            elif val:
                cs(cell, bg=colours["fill"], fg="FFFFFF", bold=True, size=8)
                cell.value = val
            else:
                cs(cell, bg=base_bg)

    # month headers
    for m, cols in month_cols.items():
        sc, ec = cols[0], cols[-1]
        if sc < ec:
            ws.merge_cells(start_row=ROW_MONTH, start_column=sc, end_row=ROW_MONTH, end_column=ec)
        c = ws.cell(row=ROW_MONTH, column=sc, value=MONTHS.get(m, ""))
        cs(c, bg=MONTH_HDR_COLOURS.get(m, "888888"), fg="FFFFFF", bold=True, size=9)

    # legend
    ws.row_dimensions[ROW_LEG].height = 15
    leg_col = 1
    for i, comp in enumerate(competitions):
        colours = COMP_COLOURS[i % len(COMP_COLOURS)]
        for suffix, bg in [("Rd", colours["fill"]), ("SF", colours["sf"]), ("F", colours["final"])]:
            ws.merge_cells(start_row=ROW_LEG, start_column=leg_col, end_row=ROW_LEG, end_column=leg_col+2)
            c = ws.cell(row=ROW_LEG, column=leg_col, value=f"{comp['name']} {suffix}")
            cs(c, bg=bg, fg="FFFFFF", size=7, bold=True)
            leg_col += 3

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    return send_file(
        output,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name="GAA_Fixtures.xlsx"
    )


if __name__ == "__main__":
    app.run(debug=True, port=5000)
