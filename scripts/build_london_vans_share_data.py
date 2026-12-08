"""Build fuel_prices/london_vans/London_Vans_Business_Share_Data.xlsx: the raw DfT data behind the
'what share of London van driving is business?' question (user 2026-11-06: "just give me the data so
I can see it for myself"), after Clean Cities said the 75% business-kept share may be too low.

Two official sources, copied as published (nothing modelled):
  - DfT/DVLA licensing table VEH0105 (keepership by local authority, quarterly 2009 Q4 - latest):
    light goods vehicles, London region + its 33 boroughs, England, GB, UK.
  - DfT Van Survey 2019-20: the keepership, region and main-use tables (whole sheets, verbatim).
Plus two small formula tabs: company share by quarter, and survey vs DVLA in the survey year.

stdlib + openpyxl + pywin32 (Excel opens the .ods files; pandas is blocked here):
    uv run --no-project --with openpyxl --with pywin32 python scripts/build_london_vans_share_data.py
"""
import os
import tempfile

import win32com.client
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as L

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, "data", "london_vans")
OUT = os.environ.get("LVS_OUT") or os.path.join(ROOT, "fuel_prices", "london_vans", "London_Vans_Business_Share_Data.xlsx")
U_VEH = "https://www.gov.uk/government/statistical-data-sets/vehicle-licensing-statistics-data-tables"
U_VEH0105 = "https://assets.publishing.service.gov.uk/media/6aad561bce3f006bd4346ce1/veh0105.ods"
U_VAN = "https://www.gov.uk/government/statistics/van-statistics-2019-to-2020"
U_VAN_PDF = ("https://assets.publishing.service.gov.uk/government/uploads/system/uploads/attachment_data/file/978087/"
             "van-statistics-2019-to-2020.pdf")
VAN_TABLES = ["VAN0101", "VAN0111", "VAN0102", "VAN0103", "VAN0401", "VAN0411", "VAN0404", "VAN0211"]

ACCENT = "0B4F6C"
F_TITLE = Font(name="Calibri", size=16, bold=True)
F_H = Font(name="Calibri", size=11, bold=True, color=ACCENT)
F_HDR = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
F_NOTE = Font(name="Calibri", size=9, italic=True, color="8A8983")
F_LINK = Font(name="Calibri", size=10, color="0563C1", underline="single")
F_BOLD = Font(name="Calibri", size=10, bold=True)
FILL_HDR = PatternFill("solid", fgColor=ACCENT)
FILL_KEY = PatternFill("solid", fgColor="DDEBF7")


def to_xlsx(ods_paths, tmp):
    """Excel opens .ods; save each as .xlsx so openpyxl can read it."""
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible, xl.DisplayAlerts = False, False
    out = []
    try:
        for p in ods_paths:
            q = os.path.join(tmp, os.path.basename(p).replace(".ods", ".xlsx"))
            b = xl.Workbooks.Open(os.path.abspath(p), ReadOnly=True)
            b.SaveAs(q, 51)
            b.Close(False)
            out.append(q)
    finally:
        xl.Quit()
    return out


def hdr_row(ws, r, labels, c0=1):
    for i, lab in enumerate(labels):
        c = ws.cell(r, c0 + i, lab)
        c.font, c.fill = F_HDR, FILL_HDR
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def build():
    tmp = tempfile.mkdtemp()
    veh_x, van_x = to_xlsx([os.path.join(DATA, "veh0105.ods"), os.path.join(DATA, "van-statistics-2019-to-2020.ods")], tmp)

    wb = Workbook()
    wb.remove(wb.active)
    s_read = wb.create_sheet("Read_me")
    s_share = wb.create_sheet("Company_share_by_quarter")
    s_cmp = wb.create_sheet("Survey_vs_DVLA_2019-20")
    s_dv = wb.create_sheet("DVLA_VEH0105_vans")

    # ---------------------------------------------------------------- DVLA VEH0105, LGV rows only, as published
    src = load_workbook(veh_x, read_only=True)["VEH0105"]
    rows = src.iter_rows(min_row=5, values_only=True)
    head = list(next(rows))
    s_dv["A1"] = "DfT/DVLA table VEH0105: licensed light goods vehicles (vans) by fuel and keepership, thousands, end of quarter"
    s_dv["A1"].font = F_H
    s_dv["A2"] = ("Rows copied as published for London (region + 33 boroughs), England, Great Britain and United Kingdom. "
                  "Keepership = who the van is registered to (DVLA). A van registered in a person's own name, including "
                  "most sole traders, is 'Private'.")
    s_dv["A2"].font = F_NOTE
    hdr_row(s_dv, 4, head)
    r_out = 5
    DV = {}
    geos = {"London", "England", "Great Britain", "United Kingdom"}
    for r in rows:
        if r[1] != "Light goods vehicles":
            continue
        code = str(r[5] or "")
        if r[6] in geos or code.startswith("E09"):
            for j, v in enumerate(r):
                s_dv.cell(r_out, 1 + j, v)
            if r[2] == "Total":
                DV[(r[6], r[3])] = r_out
            r_out += 1
    s_dv.freeze_panes = "H5"
    for j, w in enumerate([9, 18, 22, 11, 8, 11, 24]):
        s_dv.column_dimensions[L(1 + j)].width = w
    qcols = {q: L(1 + j) for j, q in enumerate(head) if isinstance(q, str) and q[:2] == "20" and " Q" in q}

    # ---------------------------------------------------------------- Company share by quarter (formulas)
    ws = s_share
    ws["A1"] = "Share of vans registered to a company, by quarter (DVLA, VEH0105)"
    ws["A1"].font = F_TITLE
    ws["A2"] = "Formulas pointing at the DVLA_VEH0105_vans tab: Company / Total, all fuels. Counts of vans, not miles."
    ws["A2"].font = F_NOTE
    hdr_row(ws, 4, ["Quarter", "London: company", "London: private", "London: total", "London: company share",
                    "GB: company", "GB: total", "GB: company share"])
    quarters = sorted(qcols)                                   # oldest first
    for i, q in enumerate(quarters):
        r = 5 + i
        c = qcols[q]
        ws.cell(r, 1, q)
        ws.cell(r, 2, f"=DVLA_VEH0105_vans!{c}{DV[('London', 'Company')]}")
        ws.cell(r, 3, f"=DVLA_VEH0105_vans!{c}{DV[('London', 'Private')]}")
        ws.cell(r, 4, f"=DVLA_VEH0105_vans!{c}{DV[('London', 'Total')]}")
        ws.cell(r, 5, f"=B{r}/D{r}").number_format = "0.0%"
        ws.cell(r, 6, f"=DVLA_VEH0105_vans!{c}{DV[('Great Britain', 'Company')]}")
        ws.cell(r, 7, f"=DVLA_VEH0105_vans!{c}{DV[('Great Britain', 'Total')]}")
        ws.cell(r, 8, f"=F{r}/G{r}").number_format = "0.0%"
        for col in (2, 3, 4, 6, 7):
            ws.cell(r, col).number_format = "#,##0.0"
        if q in ("2020 Q1", quarters[-1]):
            for col in range(1, 9):
                ws.cell(r, col).fill = FILL_KEY
    ws.freeze_panes = "B5"
    for j, w in enumerate([10, 14, 14, 14, 14, 14, 14, 14]):
        ws.column_dimensions[L(1 + j)].width = w
    q_rows = {q: 5 + i for i, q in enumerate(quarters)}

    # ---------------------------------------------------------------- Van Survey tables, verbatim
    van = load_workbook(van_x, read_only=True)
    for t in VAN_TABLES:
        dst = wb.create_sheet(f"VanSurvey_{t}")
        for i, row in enumerate(van[t].iter_rows(values_only=True)):
            for j, v in enumerate(row):
                if v is not None:
                    dst.cell(1 + i, 1 + j, v)
        dst.column_dimensions["A"].width = 44
        dst.column_dimensions["B"].width = 18

    def find(sheet, label, col_offset):
        ws_ = wb[sheet]
        for row in ws_.iter_rows(min_col=1, max_col=1):
            if row[0].value == label:
                return f"{sheet}!{L(1 + col_offset)}{row[0].row}"
        raise KeyError((sheet, label))

    # ---------------------------------------------------------------- Survey vs DVLA in the survey year
    ws = s_cmp
    ws["A1"] = "London, 2019-20: the Van Survey and DVLA registrations side by side"
    ws["A1"].font = F_TITLE
    ws["A2"] = ("Van Survey: April 2019 - March 2020, keepership as the owner declared it; sole traders and partnerships "
                "count as business (report p5). DVLA: early 2020, the name the van is registered in.")
    ws["A2"].font = F_NOTE
    hdr_row(ws, 4, ["", "Van Survey (owner's answer)", "DVLA registration (2020 Q1)", "Where it comes from"])
    q20 = q_rows["2020 Q1"]
    lines = [
        ("Business / company share of vans",
         f"={find('VanSurvey_VAN0401', 'London', 4)}",
         f"=Company_share_by_quarter!E{q20}",
         "Survey VAN0401 (London, business %); DVLA VEH0105"),
        ("Average miles a year, business-kept van", f"={find('VanSurvey_VAN0411', 'London', 6)}", None,
         "Survey VAN0411"),
        ("Average miles a year, privately kept van", f"={find('VanSurvey_VAN0411', 'London', 3)}", None,
         "Survey VAN0411"),
        ("Business / company share of van MILES",
         f"={find('VanSurvey_VAN0411', 'London', 5)}",
         "=C5*B6/(C5*B6+(1-C5)*B7)",
         "Survey VAN0411 (London, business %); DVLA share weighted by the survey's miles per van"),
    ]
    for i, (lab, a, b, note) in enumerate(lines):
        r = 5 + i
        ws.cell(r, 1, lab).font = F_BOLD if "MILES" in lab else Font(name="Calibri", size=10)
        ws.cell(r, 2, a).number_format = "0.0%" if "share" in lab else "#,##0"
        if b:
            ws.cell(r, 3, b).number_format = "0.0%"
        ws.cell(r, 4, note).font = F_NOTE
        if "MILES" in lab:
            ws.cell(r, 2).fill = ws.cell(r, 3).fill = FILL_KEY
    ws["A10"] = ("The gap between the two columns is mostly sole traders and partnerships registered in their own names "
                 "(DVLA: private; survey: business), plus fleet vans registered at an address outside London.")
    ws["A10"].font = F_NOTE
    for j, w in enumerate([44, 26, 26, 80]):
        ws.column_dimensions[L(1 + j)].width = w

    # ---------------------------------------------------------------- Read_me
    ws = s_read
    ws.column_dimensions["A"].width = 120
    last = quarters[-1]
    items = [
        ("London vans: what share is business? The source data", F_TITLE),
        ("Built 6 Nov 2026 for the London vans / oil shock analysis (London_Van_Fuel_Shocks_Simple.xlsx).", F_NOTE),
        ("", None),
        ("Where to look", F_H),
        ("1. Company_share_by_quarter: DVLA, share of London and GB vans registered to a company, every quarter since "
         f"2009. Highlighted rows: 2020 Q1 (the survey year) and {last} (latest).", None),
        ("2. Survey_vs_DVLA_2019-20: why the DVLA share is lower than the survey's 75% (vans vs miles; sole traders).", None),
        ("3. VanSurvey_VAN0411: the 75% itself (London row, business-kept, percentage of van mileage).", None),
        ("4. VanSurvey_VAN0404 and VAN0211: what vans are mainly used for (behind the 91% 'used for work' case).", None),
        ("5. DVLA_VEH0105_vans: the DVLA rows as published (London, its boroughs, England, GB, UK; all fuels).", None),
        ("", None),
        ("Two definitions to keep apart", F_H),
        ("Van Survey 'business-kept' = kept by a company, partnership or sole trader, as the owner said (report p5).", None),
        ("DVLA 'Company' = registered to a company. A van in a person's own name (most sole traders) is 'Private'.", None),
        ("", None),
        ("Sources", F_H),
    ]
    for i, (t, f) in enumerate(items):
        c = ws.cell(1 + i, 1, t)
        c.font = f or Font(name="Calibri", size=10)
        c.alignment = Alignment(wrap_text=True)
    r = len(items) + 1
    for lab, url in (("DfT vehicle licensing statistics data tables (VEH0105)", U_VEH),
                     ("VEH0105 file used (published 23 Sep 2026, data to 2026 Q2)", U_VEH0105),
                     ("DfT Van statistics 2019 to 2020 (Van Survey; latest, published Apr 2021)", U_VAN),
                     ("Van Survey main report (definitions, page 5)", U_VAN_PDF)):
        c = ws.cell(r, 1, lab)
        c.font, c.hyperlink = F_LINK, url
        r += 1

    wb.active = 0
    wb.save(OUT)

    # recalc in Excel so the formula cells carry values
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible, xl.DisplayAlerts = False, False
    try:
        b = xl.Workbooks.Open(OUT)
        xl.CalculateFull()
        b.Save()
        b.Close()
    finally:
        xl.Quit()
    v = load_workbook(OUT, data_only=True)
    sh = v["Company_share_by_quarter"]
    cm = v["Survey_vs_DVLA_2019-20"]
    print(f"wrote {OUT}")
    print("London company share 2020 Q1 / latest:", round(sh[f"E{q20}"].value, 4), round(sh[f"E{q_rows[last]}"].value, 4),
          "| GB:", round(sh[f"H{q20}"].value, 4), round(sh[f"H{q_rows[last]}"].value, 4))
    print("Survey vs DVLA, vans:", round(cm["B5"].value, 4), round(cm["C5"].value, 4),
          "| miles:", round(cm["B8"].value, 4), round(cm["C8"].value, 4))
    assert abs(sh[f"E{q20}"].value - 0.458) < 0.001 and abs(sh[f"E{q_rows[last]}"].value - 0.528) < 0.001
    assert abs(cm["B8"].value - 0.754) < 0.001 and abs(cm["B5"].value - 0.624) < 0.001


if __name__ == "__main__":
    build()
