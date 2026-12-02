"""Build reports/albedo_means.xlsx from the run CSVs in data/.

One sheet per albedo: time, the raw probe temperatures from runs 1-3, the mean
of the three runs for each probe (Excel formulas), and an overall mean PASCO
temperature (mean of the four probe means). A Summary sheet and a sheet with the
All Black PASCO trial points are added too.
"""
import glob
import os
import re

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, "data")
OUT = os.path.join(ROOT, "reports", "albedo_means.xlsx")

FONT = "Arial"
HEAD_FILL = PatternFill("solid", fgColor="1F4E78")
RUN_FILLS = ["DDEBF7", "E2EFDA", "FCE4D6"]
MEAN_FILL = PatternFill("solid", fgColor="FFF2CC")
PASCO_FILL = PatternFill("solid", fgColor="F8CBAD")
thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

PROBES = ["Probe 1 (Top, 0.275m)", "Probe 2 (Upper-Mid, 0.200m)",
          "Probe 3 (Lower-Mid, 0.125m)", "Probe 4 (Bottom, 0.050m)"]


def find_groups():
    groups = {}
    for path in glob.glob(os.path.join(DATA, "*", "albedo * run *.csv")):
        m = re.search(r"albedo ([\d.]+) run (\d+)\.csv$", os.path.basename(path))
        setup = os.path.basename(os.path.dirname(path))
        setup = setup.replace("Data (", "").rstrip(")")
        groups.setdefault((float(m.group(1)), setup), {})[int(m.group(2))] = path
    return dict(sorted(groups.items()))


def header(ws, row, col, text, fill=HEAD_FILL, white=True):
    c = ws.cell(row=row, column=col, value=text)
    c.font = Font(name=FONT, bold=True, color="FFFFFF" if white else "000000")
    c.fill = fill
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border = BORDER
    return c


def build_albedo_sheet(wb, albedo, setup, runs):
    frames = {r: pd.read_csv(p) for r, p in sorted(runs.items())}
    time = frames[1]["Time (s)"]
    for r, df in frames.items():
        assert df["Time (s)"].equals(time), f"time mismatch in run {r}"
        assert list(df.columns[1:]) == PROBES, f"unexpected columns in run {r}"

    ws = wb.create_sheet(f"Albedo {albedo:.2f}")
    ws["A1"] = f"Albedo {albedo:.2f} ({setup}): temperature (°C) vs time"
    ws["A1"].font = Font(name=FONT, bold=True, size=13)
    ws["A2"] = ("Mean columns = AVERAGE of runs 1-3 for that probe. "
                "Mean PASCO Temperature = AVERAGE of the 4 probe means. "
                "Raw data from data/" + f"Data ({setup})/albedo {albedo:.2f} run N.csv")
    ws["A2"].font = Font(name=FONT, italic=True, size=9, color="595959")

    # Row 3: group headers, Row 4: column headers, data from row 5.
    header(ws, 3, 1, "")
    header(ws, 4, 1, "Time (s)")
    col = 2
    run_cols = {}  # run -> list of column indices (one per probe)
    for i, r in enumerate(sorted(frames)):
        fill = PatternFill("solid", fgColor=RUN_FILLS[i % 3])
        ws.merge_cells(start_row=3, start_column=col, end_row=3, end_column=col + 3)
        header(ws, 3, col, f"Run {r}", fill, white=False)
        run_cols[r] = []
        for j, p in enumerate(PROBES):
            header(ws, 4, col + j, p, fill, white=False)
            if j:
                ws.cell(row=3, column=col + j).border = BORDER
            run_cols[r].append(col + j)
        col += 4

    mean_start = col
    ws.merge_cells(start_row=3, start_column=col, end_row=3, end_column=col + 4)
    header(ws, 3, col, "Mean of runs (PASCO temperature, °C)", MEAN_FILL, white=False)
    for j, p in enumerate(PROBES):
        header(ws, 4, col + j, f"Mean {p}", MEAN_FILL, white=False)
    header(ws, 4, col + 4, "Mean PASCO Temperature (°C)", PASCO_FILL, white=False)
    pasco_col = col + 4

    n = len(time)
    first, last = 5, 5 + n - 1
    data_font = Font(name=FONT, size=10)
    for k in range(n):
        row = first + k
        ws.cell(row=row, column=1, value=float(time.iloc[k])).font = data_font
        for r, df in frames.items():
            for j, p in enumerate(PROBES):
                c = ws.cell(row=row, column=run_cols[r][j], value=float(df[p].iloc[k]))
                c.font = data_font
                c.number_format = "0.0"
        for j in range(4):
            refs = ",".join(f"{get_column_letter(run_cols[r][j])}{row}" for r in sorted(frames))
            c = ws.cell(row=row, column=mean_start + j, value=f"=AVERAGE({refs})")
            c.font = data_font
            c.number_format = "0.00"
        rng = f"{get_column_letter(mean_start)}{row}:{get_column_letter(mean_start + 3)}{row}"
        c = ws.cell(row=row, column=pasco_col, value=f"=AVERAGE({rng})")
        c.font = Font(name=FONT, size=10, bold=True)
        c.number_format = "0.00"

    ws.column_dimensions["A"].width = 9
    for c in range(2, pasco_col + 1):
        ws.column_dimensions[get_column_letter(c)].width = 13
    ws.column_dimensions[get_column_letter(pasco_col)].width = 16
    ws.row_dimensions[4].height = 45
    ws.freeze_panes = "B5"

    return {"sheet": ws.title, "setup": setup, "albedo": albedo,
            "mean_cols": list(range(mean_start, mean_start + 4)),
            "pasco_col": pasco_col, "first": first, "last": last}


def build_summary(wb, infos):
    ws = wb.create_sheet("Summary", 0)
    ws["A1"] = "Albedo experiment: summary of mean temperatures (°C)"
    ws["A1"].font = Font(name=FONT, bold=True, size=13)
    ws["A2"] = ("All values are formulas linked to each albedo sheet "
                "(mean of runs 1-3). Rise = final - initial.")
    ws["A2"].font = Font(name=FONT, italic=True, size=9, color="595959")

    cols = ["Albedo", "Setup"]
    for p in PROBES:
        cols += [f"{p} initial", f"{p} final", f"{p} rise"]
    cols += ["PASCO Temp initial", "PASCO Temp final", "PASCO Temp rise",
             "PASCO Temp mean over run"]
    for i, h in enumerate(cols, 1):
        header(ws, 4, i, h, PASCO_FILL if h.startswith("PASCO") else HEAD_FILL,
               white=not h.startswith("PASCO"))

    green = "008000"
    for r, info in enumerate(infos, 5):
        s = f"'{info['sheet']}'"
        ws.cell(row=r, column=1, value=info["albedo"]).number_format = "0.00"
        ws.cell(row=r, column=2, value=info["setup"])
        col = 3
        for mc in info["mean_cols"] + [info["pasco_col"]]:
            L = get_column_letter(mc)
            ini = ws.cell(row=r, column=col, value=f"={s}!{L}{info['first']}")
            fin = ws.cell(row=r, column=col + 1, value=f"={s}!{L}{info['last']}")
            rise = ws.cell(row=r, column=col + 2,
                           value=f"={get_column_letter(col + 1)}{r}-{get_column_letter(col)}{r}")
            for c in (ini, fin):
                c.font = Font(name=FONT, size=10, color=green)
            rise.font = Font(name=FONT, size=10, bold=True)
            for c in (ini, fin, rise):
                c.number_format = "0.00"
            col += 3
        avg = ws.cell(row=r, column=col,
                      value=f"=AVERAGE({s}!{L}{info['first']}:{L}{info['last']})")
        avg.font = Font(name=FONT, size=10, color=green)
        avg.number_format = "0.00"
        for c in range(1, col + 1):
            ws.cell(row=r, column=c).border = BORDER
            if ws.cell(row=r, column=c).font.name != FONT:
                ws.cell(row=r, column=c).font = Font(name=FONT, size=10)

    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 16
    for c in range(3, len(cols) + 1):
        ws.column_dimensions[get_column_letter(c)].width = 12
    ws.row_dimensions[4].height = 60
    ws.freeze_panes = "C5"


def build_pasco_trial(wb):
    files = sorted(glob.glob(os.path.join(DATA, "Data (All Black)", "Trial (Approved)", "Pasco *.csv")))
    if not files:
        return
    frames = [pd.read_csv(f) for f in files]
    for f in frames:
        f["Time (s)"] = f["Time (s)"].astype(str).str.strip().astype(float)
    ws = wb.create_sheet("PASCO Trial (All Black)")
    ws["A1"] = "All Black trial: PASCO points (Kelvin) with °C conversion"
    ws["A1"].font = Font(name=FONT, bold=True, size=13)
    ws["A2"] = ("Source: data/Data (All Black)/Trial (Approved)/Pasco 1-4.csv. "
                "°C = K - 273.15. Mean = AVERAGE of the 4 points.")
    ws["A2"].font = Font(name=FONT, italic=True, size=9, color="595959")

    names = [f.columns[1] for f in frames]
    heads = ["Time (s)"] + [f"{n} (K)" for n in names] + [f"{n} (°C)" for n in names] + ["Mean PASCO Temperature (°C)"]
    for i, h in enumerate(heads, 1):
        header(ws, 4, i, h, PASCO_FILL if h.startswith("Mean") else HEAD_FILL,
               white=not h.startswith("Mean"))
    n = len(frames[0])
    for k in range(n):
        row = 5 + k
        ws.cell(row=row, column=1, value=float(frames[0]["Time (s)"].iloc[k]))
        for j, f in enumerate(frames):
            assert f["Time (s)"].iloc[k] == frames[0]["Time (s)"].iloc[k]
            c = ws.cell(row=row, column=2 + j, value=float(f.iloc[k, 1]))
            c.number_format = "0.000"
            c2 = ws.cell(row=row, column=2 + len(frames) + j,
                         value=f"={get_column_letter(2 + j)}{row}-273.15")
            c2.number_format = "0.00"
        a = get_column_letter(2 + len(frames))
        b = get_column_letter(1 + 2 * len(frames))
        c = ws.cell(row=row, column=2 + 2 * len(frames), value=f"=AVERAGE({a}{row}:{b}{row})")
        c.number_format = "0.00"
        for col in range(1, len(heads) + 1):
            ws.cell(row=row, column=col).font = Font(name=FONT, size=10,
                                                     bold=col == len(heads))
    for c in range(1, len(heads) + 1):
        ws.column_dimensions[get_column_letter(c)].width = 13
    ws.row_dimensions[4].height = 45
    ws.freeze_panes = "B5"


def main():
    wb = Workbook()
    wb.remove(wb.active)
    infos = [build_albedo_sheet(wb, a, s, runs) for (a, s), runs in find_groups().items()]
    build_summary(wb, infos)
    build_pasco_trial(wb)
    wb.calculation.fullCalcOnLoad = True  # Excel computes every formula on open
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    wb.save(OUT)
    print("saved", OUT, [ws.title for ws in wb.worksheets])


if __name__ == "__main__":
    main()
