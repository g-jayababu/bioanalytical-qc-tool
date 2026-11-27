"""
Methodvalidation  -  fill the method-validation workbook (.xlsm) from Sciex Analyst exports.

HOW IT WORKS
  1. You give it the export files (all experiments at once, any order).
  2. Each file is recognised from its name (SEL-SPE, ME, REC, PA-01..04, RIR, ASCOT, BSS,
     CONMED, WBS, STABILITIES, STSS-STWS, LTSS). You can override a wrong guess.
  3. The workbook template is filled and returned as .xlsm (macros, protection and
     formatting kept). Formulas recalculate when the file is opened in Excel.

RUN
  Web app :  streamlit run Methodvalidation.py
  Terminal:  python Methodvalidation.py            (it asks for the folder / files)
             python Methodvalidation.py -t Methodvalidation_template.xlsm -o result.xlsm  exports/*.XLS

DEPLOY (Streamlit Community Cloud): put Methodvalidation.py, requirements.txt and
Methodvalidation_template.xlsm in one repo folder.   requirements: streamlit, openpyxl

The template can be your corrected master workbook. If it is the old bloated file
(sheets with a million empty rows) it is trimmed automatically first.
"""
import argparse
import codecs
import csv
import datetime as dt
import io
import re
import sys
import zipfile
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter as CL

APP_DIR = Path(__file__).resolve().parent
TEMPLATE_DEFAULT = APP_DIR / "Methodvalidation_template.xlsm"
XLSM_MIME = "application/vnd.ms-excel.sheet.macroEnabled.12"

EXPERIMENTS = {
    "SEL": "Selectivity & Specificity",
    "ME": "Matrix effect",
    "REC": "Recovery",
    "PA01": "Precision & accuracy 01 (CC-01)",
    "PA02": "Precision & accuracy 02 (CC-02)",
    "PA03": "Precision & accuracy 03 + Sensitivity",
    "PA04": "Precision & accuracy 04 + Dilution integrity",
    "RIR": "Reinjection reproducibility",
    "ASCOT": "Carryover (autosampler carryover test)",
    "BSS": "Batch size stability",
    "CONMED": "Concomitant medication",
    "WBS": "Whole blood stability",
    "STAB": "Stabilities (bench top, freeze-thaw, long term, extract, in-injector)",
    "STSS_STWS": "Stock / working solution stability (short term)",
    "LTSS": "Long term stock solution stability",
    "IGNORE": "(ignore this file)",
}


# =====================================================================================
# 1. Export parsing
# =====================================================================================
def num(x):
    try:
        return float(str(x).strip())
    except (ValueError, TypeError):
        return None


def parse_export(text):
    """Return (info, rows). Columns are read by position so both Analyst header styles work."""
    lines = text.splitlines()
    start = next((i for i, l in enumerate(lines) if l.startswith("Sample Name")), None)
    if start is None:
        raise ValueError("not an Analyst export (no 'Sample Name' table found)")
    info = {"intercept": None, "slope": None, "r": None, "analyte": None, "is": None}
    for i, l in enumerate(lines[:start]):
        p = l.split("\t")
        if l.startswith("Peak Name:"):
            name = l.split(":", 1)[1].strip()
            nxt = lines[i + 1].strip() if i + 1 < len(lines) else ""
            if nxt.startswith("Use as Internal Standard"):
                info["is"] = name
            elif info["analyte"] is None:
                info["analyte"] = name
        elif l.startswith("Intercept"):
            info["intercept"] = num(p[1])
        elif l.startswith("Slope"):
            info["slope"] = num(p[1])
        elif l.startswith("Correlation coefficient"):
            info["r"] = num(p[1])
    rows = []
    for r in csv.reader(lines[start + 1:], delimiter="\t"):
        if not r or not r[0].strip():
            continue
        r = r + [""] * (20 - len(r))
        try:
            d = dt.datetime.strptime(r[2].strip(), "%d-%b-%Y %H:%M:%S")
        except ValueError:
            d = None
        rows.append(dict(name=r[0].strip(), type=r[1].strip(), date=d, area=num(r[7]),
                         conc=num(r[8]), sn=num(r[10]), isarea=num(r[13]),
                         calc=num(r[17]), acc=num(r[18])))
    return info, rows


def detect(fname):
    s = Path(fname).stem.upper()
    if "1X" in s:
        return "IGNORE"          # 1/x-weighting duplicates; the workbook uses 1/x^2
    for key, rx in (("ASCOT", r"ASCOT"), ("PA01", r"PA-?01"), ("PA02", r"PA-?02"),
                    ("PA03", r"PA-?03"), ("PA04", r"PA-?04"), ("STSS_STWS", r"STSS|STWS"),
                    ("LTSS", r"LTSS"), ("STAB", r"STABILIT"), ("BSS", r"BSS"),
                    ("CONMED", r"CONMED"), ("WBS", r"WBS"), ("RIR", r"RIR"),
                    ("REC", r"REC"), ("SEL", r"SEL"), ("ME", r"(^|[-_ ])ME($|[-_ ])")):
        if re.search(rx, s):
            return key
    return "UNKNOWN"


def std(rows):
    return [r for r in rows if r["type"] == "Standard" and re.search(r"-STD-[A-H]$", r["name"])]


def level(rows, pat):
    return [r for r in rows if re.search(pat, r["name"])]


def failed_sample(r, is_lloq=False):
    """True when a calibration standard / QC is outside its acceptance limit (+/-15%, +/-20% at LLOQ)."""
    if r["acc"] is None:
        return True
    return abs(r["acc"] - 100) > (20 if is_lloq else 15)


def is_area_cell(r, is_lloq=False):
    """IS area as number; failed samples are written as text with * so AVERAGE() skips them
    (convention of the workbook: '*Failed samples were excluded')."""
    v = int(r["isarea"])
    return f"{v}*" if failed_sample(r, is_lloq) else v


def squash(s):
    return re.sub(r"\s+", "", s)


# =====================================================================================
# 2. Workbook helpers
# =====================================================================================
class Ctx:
    def __init__(self, wb, opts):
        self.wb, self.opts, self.log, self.warn, self.used = wb, opts, [], [], []

    def setv(self, ws, addr, val, why):
        c = ws[addr]
        if type(c).__name__ == "MergedCell":
            self.warn.append(f"skipped merged cell {ws.title}!{addr}")
            return
        if c.value == val:
            return
        self.log.append((ws.title, addr, c.value, val, why))
        c.value = val

    def clear(self, ws, rng):
        for row in ws[rng]:
            for c in row:
                if type(c).__name__ == "MergedCell":
                    continue
                if c.value is not None and not (isinstance(c.value, str) and c.value.startswith("=")):
                    c.value = None


def after(ws, label):
    """Address of the value cell that sits to the right of a label (skips merged label area)."""
    for m in ws.merged_cells.ranges:
        if label in m:
            return f"{CL(m.max_col + 1)}{m.min_row}"
    c = ws[label]
    return f"{CL(c.column + 1)}{c.row}"


def d_only(rows):
    d = rows[0]["date"]
    return dt.datetime(d.year, d.month, d.day)


def ccid(rows):
    s = next(r["name"] for r in rows if re.search(r"-STD-A$", r["name"]))
    s = re.sub(r"-STD-A$", "", s)
    s = re.sub(r"^M-\d+-\d+-K[23]EDTA-", "", s)
    return re.sub(r"^(\d{8})-WHOLE BLOOD-", r"\1-", s)


def lv(cx, rows, pat, n, tag):
    q = level(rows, pat)
    if len(q) != n:
        cx.warn.append(f"{tag}: pattern '{pat}' found {len(q)} samples, expected {n}")
    return q


def header(cx, ws, rows, date_lbl, cc_lbl):
    cx.setv(ws, after(ws, date_lbl), d_only(rows), "date of acquisition from export")
    cx.setv(ws, after(ws, cc_lbl), ccid(rows), "CC ID from export sample names")
    if cx.opts.get("instrument"):
        inst = {"Sel-Batch": "C4", "ME-Batch": "C4", "Rec-Batch": "C4", "Sensitivity": "C3",
                "RIR": "C6", "BSS": "C5", "WBS": "C3", "Conmed": "C5", "Stabilities": "E3"}.get(ws.title)
        if inst:
            cx.setv(ws, after(ws, inst), cx.opts["instrument"], "instrument ID entered by user")


def calib(cx, ws, rows, info, calc_row, acc_row, cols, stat_cells, why):
    for c, r in zip(cols, std(rows)):
        cx.setv(ws, f"{c}{calc_row}", r["calc"], why)
        cx.setv(ws, f"{c}{acc_row}", r["acc"], why)
    for a, k in zip(stat_cells, ("intercept", "slope", "r")):
        cx.setv(ws, a, info[k], why)


# =====================================================================================
# 3. Template repair (idempotent: only changes what is still wrong)
# =====================================================================================
TYPOS = {"concentraion": "concentration", "Extraxted": "Extracted", "Sability": "Stability",
         "Comparision": "Comparison", "comparision": "comparison", "Analyter": "Analyte",
         "Estabilished": "Established", "enterd": "entered"}


def repair_template(cx):
    wb = cx.wb
    for w in wb:                                     # defined names that point to #REF!
        for n in list(w.defined_names.keys()):
            if "#REF" in str(w.defined_names[n].attr_text):
                del w.defined_names[n]
    for n in list(wb.defined_names.keys()):
        if "#REF" in str(wb.defined_names[n].attr_text):
            del wb.defined_names[n]

    s = wb["Summary"]
    sets = {
        "D11": '=IF(COUNT(Selectivity!K6:K21)=0,"",IF(AND(MAX(Selectivity!K6:K21)<=20,MAX(Selectivity!L6:L21)<=5),"Accepted","Not accepted"))',
        "D12": '=IF(COUNT(Specificity!F6:F21)=0,"",IF(AND(MAX(Specificity!F6:F21)<=20,MAX(Specificity!H6:H21)<=5),"Accepted","Not accepted"))',
        "D13": '=IF(COUNT(ME!F14:M14)=0,"",IF(AND(MAX(ME!F13:M13)<=15,MIN(ME!F14:M14)>=85,MAX(ME!F14:M14)<=115),"Accepted","Not accepted"))',
        "D14": '=IF(COUNT(ME!F25:M25)=0,"",IF(AND(MAX(ME!F24:M24)<=15,MIN(ME!F25:M25)>=85,MAX(ME!F25:M25)<=115),"Accepted","Not accepted"))',
        "D53": '=IF(Sensitivity!H20="","",FIXED(Sensitivity!H20)&"%")',
        "D54": '=IF(Sensitivity!H21="","",FIXED(Sensitivity!H21)&"%")',
        "D63": '=IF(DI!I19="","",FIXED(DI!I19)&"%")', "D64": '=IF(DI!I20="","",FIXED(DI!I20)&"%")',
        "D65": '=IF(DI!H19="","",FIXED(DI!H19)&"%")', "D66": '=IF(DI!H20="","",FIXED(DI!H20)&"%")',
    }
    for a, f in sets.items():
        cx.setv(s, a, f, "repair: typed/broken/swapped Summary formula")
    for r in list(range(33, 38)) + list(range(48, 53)) + list(range(198, 202)):
        v = s[f"D{r}"].value
        if isinstance(v, str) and "#REF" in v:
            cx.setv(s, f"D{r}", None, "repair: #REF! cell cleared")
    for a in ("E33", "E48", "E198"):
        v = s[a].value
        if isinstance(v, str) and ("D33" in v or "D48" in v or "D200" in v):
            cx.setv(s, a, None, "repair: narrative of cleared #REF! cells")

    b = wb["BSS"]
    for addr, src in zip(("D13", "F13", "H13", "J13", "L13"), "GHIJK"):
        v = b[addr].value
        if isinstance(v, str) and "#REF" in v:
            cx.setv(b, addr, f'=IF(\'INTRA-Inter\'!{src}5="","",\'INTRA-Inter\'!{src}5)', "repair: #REF!")

    c = wb["Conmed"]
    cx.setv(c, "E19", "Analyte", "repair: label copy error")
    for r in range(20, 28):
        cx.setv(c, f"J{r}", f'=IF(E{r}="","",IF(H$26="","",IF(ISERR(E{r}/H$26*100),"",E{r}/H$26*100)))',
                "repair: rows 25-27 used a different divisor")

    st = wb["Stabilities"]
    for i, col in enumerate("FGHIJKLM"):
        cx.setv(st, f"{col}7", f'=IF(\'CC curve\'!{CL(7 + i)}6="","",\'CC curve\'!{CL(7 + i)}6)',
                "repair: link to CC curve nominal")
    for r, a in {28: "F4", 82: "E64", 102: "E84", 122: "E104", 142: "E124", 162: "E144", 182: "E164"}.items():
        f = st[f"M{r}"].value
        if isinstance(f, str):
            cx.setv(st, f"M{r}", re.sub(r"\bF\d+(?==\")", a, f), "repair: duration formula anchor")

    sel = wb["Selectivity"]
    cx.setv(sel, "N22", '=IF(ISERR(AVERAGE(N6:N21)),"",AVERAGE(N6:N21))', "repair: average over IS-area column only")

    n = 0
    for w in wb:
        for row in w.iter_rows():
            for cell in row:
                v = cell.value
                if isinstance(v, str):
                    nv = v
                    for a, b2 in TYPOS.items():
                        nv = nv.replace(a, b2)
                    if nv != v:
                        cell.value, n = nv, n + 1
    if n:
        cx.log.append(("(all sheets)", "typos", "", "", f"{n} cells corrected"))


# =====================================================================================
# 4. Fillers (one per experiment)
# =====================================================================================
PA_ROW = {"PA01": 0, "PA02": 1, "PA03": 2, "PA04": 3}


def fill_pa(cx, key, info, rows):
    wb = cx.wb
    i = PA_ROW[key]
    cc, ii = wb["CC curve"], wb["INTRA-Inter"]
    r = 7 + i
    s = std(rows)
    cx.setv(cc, f"C{r}", rows[0]["date"], "acquisition date from export")
    cx.setv(cc, f"E{r}", f"PA-0{i + 1}", "experiment label")
    cx.setv(cc, f"F{r}", ccid(rows), "CC ID from export")
    if cx.opts.get("instrument"):
        cx.setv(cc, f"D{r}", cx.opts["instrument"], "instrument ID entered by user")
    for c, x in zip("GHIJKLMN", s):
        cx.setv(cc, f"{c}{r}", x["calc"], f"PA-0{i + 1} export")
        if i == 0:
            cx.setv(cc, f"{c}6", x["conc"], "nominal conc. from export")
    cx.setv(cc, f"O{r}", info["slope"], "export")
    cx.setv(cc, f"P{r}", info["intercept"], "export")
    cx.setv(cc, f"Q{r}", info["r"], "export")
    blk = 7 + 10 * i
    for col, lvn in zip("GHIJK", ("LLOQC", "LQC", "MMQC", "MQC", "HQC")):
        q = lv(cx, rows, r"K[23]EDTA-%s-\d+$" % lvn, 6, key)
        for j, x in enumerate(q[:6]):
            cx.setv(ii, f"{col}{blk + j}", x["calc"], f"PA-0{i + 1} export {lvn}")
        if i == 0 and q:
            cx.setv(ii, f"{col}5", q[0]["conc"], "QC nominal from export")

    if key == "PA03":                                   # Sensitivity
        ws = wb["Sensitivity"]
        header(cx, ws, rows, "E3", "G3")
        calib(cx, ws, rows, info, 7, 8, "DEFGHIJK", ["M6", "M7", "M8"], "PA-03 export")
        q = lv(cx, rows, r"FRQC-\d+-LLOQ-\d+$", 6, "Sensitivity")
        for j, x in enumerate(q[:6]):
            cx.setv(ws, f"H{12 + j}", x["calc"], "sensitivity LLOQ QC")
    if key == "PA04":                                   # Dilution integrity
        ws = wb["DI"]
        calib(cx, ws, rows, info, 5, 6, "DEFGHIJK", ["M4", "M5", "M6"], "PA-04 export")
        for col, t in zip("HI", ("4T", "2T")):
            q = lv(cx, rows, r"DI-%s-\d+$" % t, 6, "DI " + t)
            if q:
                cx.setv(ws, f"{col}9", q[0]["conc"], "DI nominal")
            for j, x in enumerate(q[:6]):
                cx.setv(ws, f"{col}{11 + j}", x["calc"], "DI " + t)
    if i == len(PA_ROW) - 1 or key == "PA04":
        for a, k in zip(("O1", "O2", "O3"), ("intercept", "slope", "r")):
            cx.setv(cc, a, info[k], "latest CC statistics")


def batch_sheet(cx, ws, rows, info):
    header(cx, ws, rows, "F4", "J4")
    calib(cx, ws, rows, info, 8, 9, "DEFGHIJK", ["N7", "N8", "N9"], ws.title + " export")
    for col, l in zip("HIJ", ("LQC", "MQC", "HQC")):
        q = lv(cx, rows, r"FRQC-\d+-%s-\d+$" % l, 2, ws.title)
        for j, x in enumerate(q[:2]):
            cx.setv(ws, f"{col}{14 + j}", x["calc"], ws.title + " export QC")


def fill_sel(cx, info, rows):
    wb = cx.wb
    batch_sheet(cx, wb["Sel-Batch"], rows, info)
    ws, sp = wb["Selectivity"], wb["Specificity"]
    cx.setv(ws, "I3", d_only(rows), "date from export")
    cx.clear(ws, "D6:I21"); cx.clear(ws, "M6:N21"); cx.clear(sp, "D6:E21"); cx.clear(sp, "G6:G21")
    lots = {}
    for x in rows:
        m = re.match(r"^\d+-(BLK|LLOQ|IS|MQC)-(NRPL.+)$", x["name"])
        if m:
            lots.setdefault(squash(m.group(2)), {"name": m.group(2)})[m.group(1)] = x
    sel = [d for d in lots.values() if "BLK" in d and "LLOQ" in d]
    for j, d in enumerate(sel[:16]):
        r = 6 + j
        cx.setv(ws, f"D{r}", d["name"], "lot from export")
        cx.setv(ws, f"E{r}", int(d["BLK"]["area"]), "blank analyte area")
        cx.setv(ws, f"F{r}", int(d["BLK"]["isarea"]), "blank IS area")
        cx.setv(ws, f"G{r}", int(d["LLOQ"]["area"]), "LLOQ analyte area")
        cx.setv(ws, f"H{r}", int(d["LLOQ"]["isarea"]), "LLOQ IS area")
        cx.setv(ws, f"I{r}", d["LLOQ"]["sn"], "LLOQ S/N")
    if len(sel) > 16:
        cx.warn.append("Selectivity: more than 16 lots, extras skipped")
    ccq = std(rows) + level(rows, r"FRQC-\d+-(LQC|MQC|HQC)-\d+$")
    for j, x in enumerate(ccq[:16]):
        rid = re.sub(r"^\d{8}-FR(CC|QC)-\d+-", "", x["name"])
        cx.setv(ws, f"M{6 + j}", rid, "CC/QC ID")
        cx.setv(ws, f"N{6 + j}", is_area_cell(x, is_lloq=(j == 0)),
                "IS area of CC/QC (failed samples carry * and are excluded from the mean)")
    spec = [d for d in lots.values() if "IS" in d and "MQC" in d]
    cx.setv(sp, "F4", int(std(rows)[0]["area"]), "analyte area in STD A")
    for j, d in enumerate(spec[:16]):
        r = 6 + j
        cx.setv(sp, f"D{r}", d["name"], "lot from export")
        cx.setv(sp, f"E{r}", int(d["IS"]["area"]), "analyte area in blank+IS sample")
        cx.setv(sp, f"G{r}", int(d["MQC"]["isarea"]), "IS area in MQC-without-IS sample")


def fill_me(cx, info, rows):
    wb = cx.wb
    batch_sheet(cx, wb["ME-Batch"], rows, info)
    ws = wb["ME"]
    lots = []
    for x in rows:
        m = re.search(r"(BMX-\d+(?:\s*\([A-Z]\))*)\s*-(LQC|HQC)-\d+$", x["name"])
        if m:
            lot = re.sub(r"\s+", " ", m.group(1)).strip()
            if lot not in lots:
                lots.append(lot)
    cx.clear(ws, "F8:M10"); cx.clear(ws, "F19:M21")
    for j, lot in enumerate(lots[:8]):
        col = CL(6 + j)
        cx.setv(ws, f"{col}6", lot, "matrix lot from export")
        for lvn, r0 in (("LQC", 8), ("HQC", 19)):
            q = [x for x in rows if squash(lot) in squash(x["name"]) and re.search(r"-%s-\d+$" % lvn, x["name"])]
            if len(q) != 3:
                cx.warn.append(f"ME {lot} {lvn}: {len(q)} replicates (expected 3)")
            for k, x in enumerate(q[:3]):
                cx.setv(ws, f"{col}{r0 + k}", x["calc"], f"ME {lvn}")
    if len(lots) > 8:
        cx.warn.append("ME: more than 8 matrix lots, extras skipped")


def fill_rec(cx, info, rows):
    wb = cx.wb
    batch_sheet(cx, wb["Rec-Batch"], rows, info)
    ws = wb["Recovery"]
    cx.clear(ws, "D6:I11"); cx.clear(ws, "L6:M23")
    P = lambda l: [x for x in rows if re.search(r"(^|-)PEXT-BMX-%s-\d+$" % l, x["name"])]
    E = lambda l: [x for x in rows if re.search(r"(^|-)EXT-BMX-%s-\d+$" % l, x["name"])]
    for l, (cp, ce) in {"LQC": ("D", "E"), "MQC": ("F", "G"), "HQC": ("H", "I")}.items():
        p, e = P(l), E(l)
        for j in range(min(6, len(p), len(e))):
            cx.setv(ws, f"{cp}{6 + j}", int(p[j]["area"]), "post-extracted area")
            cx.setv(ws, f"{ce}{6 + j}", int(e[j]["area"]), "extracted area")
    iP = [x for l in ("LQC", "MQC", "HQC") for x in P(l)]
    iE = [x for l in ("LQC", "MQC", "HQC") for x in E(l)]
    for j in range(min(18, len(iP), len(iE))):
        cx.setv(ws, f"L{6 + j}", int(iP[j]["isarea"]), "IS post-extracted area")
        cx.setv(ws, f"M{6 + j}", int(iE[j]["isarea"]), "IS extracted area")


def fill_rir(cx, info, rows):
    ws = cx.wb["RIR"]
    header(cx, ws, rows, "E6", "G6")
    calib(cx, ws, rows, info, 10, 11, "DEFGHIJK", ["N9", "N10", "N11"], "RIR export")
    for col, l in zip("EGIK", ("LQC", "MMQC", "MQC", "HQC")):
        q = lv(cx, rows, r"K[23]EDTA-%s-\d+$" % l, 6, "RIR")
        for j, x in enumerate(q[:6]):
            cx.setv(ws, f"{col}{16 + j}", x["calc"], "RIR value")
    ii = cx.wb["INTRA-Inter"]                            # initial values = PA-03 intra-batch results
    for col, src in zip("DFHJ", "HIJK"):
        for j in range(6):
            v = ii[f"{src}{27 + j}"].value
            if isinstance(v, (int, float)):
                cx.setv(ws, f"{col}{16 + j}", v, "initial value = PA-03 result (INTRA-Inter)")


def fill_ascot(cx, info, rows):
    ws = cx.wb["Carryover"]
    cx.setv(ws, "I9", rows[0]["date"], "date from export")
    for r, x in zip(range(11, 15), rows[:4]):
        cx.setv(ws, f"I{r}", int(x["area"]), x["name"])
        cx.setv(ws, f"J{r}", int(x["isarea"]), x["name"])


def fill_bss(cx, info, rows):
    ws = cx.wb["BSS"]
    header(cx, ws, rows, "E5", "G5")
    calib(cx, ws, rows, info, 9, 10, "DEFGHIJK", ["N8", "N9", "N10"], "BSS export")
    for col in "DFHJL":
        cx.clear(ws, f"{col}15:{col}44")
    for col, l in zip("DFHJL", ("LLOQC", "LQC", "MMQC", "MQC", "HQC")):
        q = lv(cx, rows, r"K[23]EDTA-%s-\d+$" % l, 30, "BSS")
        for j, x in enumerate(q[:30]):
            cx.setv(ws, f"{col}{15 + j}", x["calc"], "BSS export")


def fill_wbs(cx, info, rows):
    ws = cx.wb["WBS"]
    header(cx, ws, rows, "E3", "G3")
    calib(cx, ws, rows, info, 8, 9, "DEFGHIJK", [after(ws, "L7"), after(ws, "L8"), after(ws, "L9")], "WBS export")
    pats = {"F": r"FRQC-LQC-\d+$", "H": r"STABILITY-LQC-\d+$", "J": r"FRQC-HQC-\d+$", "L": r"STABILITY-HQC-\d+$"}
    for col, pat in pats.items():
        q = lv(cx, rows, pat, 6, "WBS")
        for j, x in enumerate(q[:6]):
            cx.setv(ws, f"{col}{14 + j}", x["calc"], "WBS export")
        if q:
            cx.setv(ws, f"{col}12", q[0]["conc"], "nominal conc. from export")


def fill_conmed(cx, info, rows):
    ws = cx.wb["Conmed"]
    header(cx, ws, rows, "F5", "J5")
    calib(cx, ws, rows, info, 9, 10, "DEFGHIJK", ["M8", "M9", "M10"], "CONMED export")
    for col, l in zip("FGH", ("LQC", "MQC", "HQC")):
        q = lv(cx, rows, r"FRQC-\d+-%s-\d+$" % l, 2, "Conmed")
        for j, x in enumerate(q[:2]):
            cx.setv(ws, f"{col}{15 + j}", x["calc"], "CONMED QC")
    cx.clear(ws, "D20:F27"); cx.clear(ws, "G20:G25"); cx.clear(ws, "L20:M27")
    cm = [x for x in rows if "CONMED" in x["name"]]
    for j, x in enumerate(cm[:8]):
        nm = re.sub(r"-M-\d+-\d+-BLANK$", "", re.sub(r"^\d{8}-CONMED-", "", x["name"]))
        cx.setv(ws, f"D{20 + j}", nm, "co-medication sample")
        cx.setv(ws, f"E{20 + j}", int(x["area"]), "blank analyte area")
        cx.setv(ws, f"F{20 + j}", int(x["isarea"]), "blank IS area")
    ll = lv(cx, rows, r"-LLOQ-\d+$", 6, "Conmed")
    for j, x in enumerate(ll[:6]):
        cx.setv(ws, f"G{20 + j}", int(x["area"]), "LLOQ analyte area (G:H merged)")
    ccq = std(rows) + level(rows, r"FRQC-\d+-(LQC|MQC|HQC)-\d+$")
    for j, x in enumerate(ccq[:16]):
        cx.setv(ws, f"{'LM'[j // 8]}{20 + j % 8}", is_area_cell(x, is_lloq=(j == 0)),
                "IS area of CC/QC (failed samples carry * and are excluded from the mean)")


STAB_SECTIONS = {14: ("bench top", r"BTS"), 34: ("freeze-thaw ULTF", r"FT\d+-ULTF"), 51: ("freeze-thaw FRZ", r"FT\d+-FRZ"),
                 68: ("long term ULTF", r"LTS-ULTF"), 88: ("long term FRZ", r"LTS-FRZ"), 108: ("wet extract RT", r"WES-RT"),
                 128: ("wet extract refrigerated", r"WES-RFG"), 148: ("dry extract", r"DES(?:-RFG)?"), 168: ("in-injector", r"IIS")}


def fill_stab(cx, info, rows):
    ws = cx.wb["Stabilities"]
    header(cx, ws, rows, "G3", "I3")
    calib(cx, ws, rows, info, 8, 9, "FGHIJKLM", [after(ws, "N7"), after(ws, "N8"), after(ws, "N9")], "STABILITIES export")
    for r0 in STAB_SECTIONS:                              # clear stale stability data
        cx.clear(ws, f"J{r0}:J{r0 + 5}"); cx.clear(ws, f"N{r0}:N{r0 + 5}")
    cx.clear(ws, "H14:H19"); cx.clear(ws, "L14:L19")
    cL = lv(cx, rows, r"\d{8}-FRQC-\d+-LQC-\d+$", 6, "Stab comparison LQC")
    cH = lv(cx, rows, r"\d{8}-FRQC-\d+-HQC-\d+$", 6, "Stab comparison HQC")
    if cL:
        cx.setv(ws, "H12", cL[0]["conc"], "comparison LQC nominal from export")
    if cH:
        cx.setv(ws, "L12", cH[0]["conc"], "comparison HQC nominal from export")
    for j in range(6):
        if j < len(cL):
            cx.setv(ws, f"H{14 + j}", cL[j]["calc"], "comparison LQC")
        if j < len(cH):
            cx.setv(ws, f"L{14 + j}", cH[j]["calc"], "comparison HQC")
    for r0, (label, tag) in STAB_SECTIONS.items():
        found = False
        for col, l in (("J", "LQC"), ("N", "HQC")):
            q = level(rows, r"K[23]EDTA-%s-%s-\d+$" % (tag, l))
            found = found or bool(q)
            for j, x in enumerate(q[:6]):
                cx.setv(ws, f"{col}{r0 + j}", x["calc"], f"stability {tag}")
        if not found:
            cx.warn.append(f"Stabilities: no {label} samples in the export (rows {r0}-{r0 + 5} left empty)")


def fill_solution(cx, rows, tag, sheet):
    ws = cx.wb[sheet]
    sub = [x for x in rows if f"-{tag}-" in x["name"]]
    if not sub:
        cx.warn.append(f"{sheet}: no '{tag}' samples found")
        return
    cx.setv(ws, "D2", d_only(sub), "date of analysis from export")
    if cx.opts.get("instrument"):
        cx.setv(ws, "G2", cx.opts["instrument"], "instrument ID entered by user")
    nom = {x["name"][-5:]: None for x in sub}
    for s_, (cf, cs) in (("A", ("D", "E")), ("H", ("F", "G"))):
        fr = [x for x in sub if re.search(r"-FR-IS\+FR-STD-%s-ANA$" % s_, x["name"])]
        ca = [x for x in sub if re.search(r"-CS-STD-%s-ANA\+FR-IS$" % s_, x["name"])]
        ci = [x for x in sub if re.search(r"-CS-IS\+FR-STD-%s-ANA$" % s_, x["name"])]
        for j in range(min(6, len(fr), len(ca), len(ci))):
            cx.setv(ws, f"{cf}{8 + j}", int(fr[j]["area"]), "fresh analyte area")
            cx.setv(ws, f"{cs}{8 + j}", int(ca[j]["area"]), "stability analyte area")
            cx.setv(ws, f"{cf}{28 + j}", int(fr[j]["isarea"]), "fresh IS area")
            cx.setv(ws, f"{cs}{28 + j}", int(ci[j]["isarea"]), "stability IS area")
    a, h = cx.opts.get("sol_low"), cx.opts.get("sol_high")
    for addr, v in (("D6", a), ("E6", a), ("F6", h), ("G6", h)):
        if v is not None:
            cx.setv(ws, addr, v, "analyte solution concentration (STD A / STD H nominal)")
    iL, iH = cx.opts.get("is_low"), cx.opts.get("is_high")
    for addr, v in (("D26", iL), ("E26", iL), ("F26", iH), ("G26", iH)):
        if v is not None:
            cx.setv(ws, addr, v, "IS solution concentration entered by user")


def fill_stss_stws(cx, info, rows):
    fill_solution(cx, rows, "STSS", "STSS")
    fill_solution(cx, rows, "STWS", "STWS")


def fill_ltss(cx, info, rows):
    fill_solution(cx, rows, "LTSS", "LTSS")


FILLERS = {"SEL": fill_sel, "ME": fill_me, "REC": fill_rec, "PA01": lambda c, i, r: fill_pa(c, "PA01", i, r),
           "PA02": lambda c, i, r: fill_pa(c, "PA02", i, r), "PA03": lambda c, i, r: fill_pa(c, "PA03", i, r),
           "PA04": lambda c, i, r: fill_pa(c, "PA04", i, r), "RIR": fill_rir, "ASCOT": fill_ascot,
           "BSS": fill_bss, "CONMED": fill_conmed, "WBS": fill_wbs, "STAB": fill_stab,
           "STSS_STWS": fill_stss_stws, "LTSS": fill_ltss}
ORDER = ["PA01", "PA02", "PA03", "PA04", "SEL", "ME", "REC", "RIR", "ASCOT", "BSS", "CONMED", "WBS",
         "STAB", "STSS_STWS", "LTSS"]                    # PA-03 before RIR (initial values)


# =====================================================================================
# 5. Acceptance checks computed straight from the exports (typical ICH M10 limits)
# =====================================================================================
def acceptance(key, rows):
    out = []
    if key == "ASCOT":
        return out
    s = std(rows)
    if s:
        bad = [r for r in s if r["acc"] is None or abs(r["acc"] - 100) > (20 if r is s[0] else 15)]
        out.append(("Calibration standards within +/-15% (+/-20% at LLOQ)", f"{len(s) - len(bad)}/{len(s)} pass", not bad))
    qcs = [r for r in rows if r["type"] == "Quality Control" and r["acc"] is not None
           and re.search(r"(LLOQC|LQC|MMQC|MQC|HQC)-\d+$", r["name"])
           and not re.search(r"BMX|EXT|DI-|STABILITY|BTS|FT\d|LTS|WES|IIS|LLOQ-", r["name"])]
    if qcs:
        ok = [abs(r["acc"] - 100) <= (20 if "LLOQC" in r["name"] else 15) for r in qcs]
        lev = {}
        for r, o in zip(qcs, ok):
            l = re.search(r"(LLOQC|LQC|MMQC|MQC|HQC)", r["name"]).group(1)
            lev.setdefault(l, []).append(o)
        good = sum(ok) / len(ok) >= 2 / 3 - 1e-9 and all(sum(v) / len(v) >= 0.5 for v in lev.values())
        out.append(("QCs: >=67% (e.g. 4 of 6) overall and >=50% per level within +/-15%", f"{sum(ok)}/{len(ok)} pass", good))
    return out


# =====================================================================================
# 6. Template trimming (for the old workbook with ~1,000,000 empty rows per sheet)
# =====================================================================================
ROW_RX = re.compile(r"<row\b[^>]*?(?:/>|>.*?</row>)", re.S)


def _iter_rows(zf, name, chunk=4 * 1024 * 1024):
    """Stream a worksheet: yield ('head'|'row'|'tail', text)."""
    dec = codecs.getincrementaldecoder("utf-8")()
    buf, started = "", False
    with zf.open(name) as f:
        while True:
            data = f.read(chunk)
            buf += dec.decode(data, final=not data)
            if not started:
                i = buf.find("<sheetData>")
                if i == -1:
                    if not data:
                        yield "head", buf
                        return
                    continue
                yield "head", buf[: i + len("<sheetData>")]
                buf, started = buf[i + len("<sheetData>"):], True
            pos = 0
            for m in ROW_RX.finditer(buf):
                yield "row", m.group(0)
                pos = m.end()
            buf = buf[pos:]
            if not data:
                yield "tail", buf
                return


def trim_template(raw, limit=3 * 1024 * 1024):
    """Remove empty rows after the last used row from oversized sheets. Returns bytes."""
    zin = zipfile.ZipFile(io.BytesIO(raw))
    big = [i.filename for i in zin.infolist() if i.filename.startswith("xl/worksheets/sheet") and i.file_size > limit]
    if not big:
        return raw
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for it in zin.infolist():
            if it.filename not in big:
                zout.writestr(it, zin.read(it.filename))
                continue
            last = 0
            for kind, t in _iter_rows(zin, it.filename):           # pass 1: last used row
                if kind == "row" and ("<v>" in t or "<f" in t or "<is>" in t):
                    last = int(re.search(r'r="(\d+)"', t).group(1))
            parts = []
            for kind, t in _iter_rows(zin, it.filename):           # pass 2: write kept rows
                if kind == "row":
                    if int(re.search(r'r="(\d+)"', t).group(1)) <= last + 2:
                        parts.append(t)
                elif kind == "head":
                    parts.append(re.sub(r'<dimension ref="[^"]*"/>', f'<dimension ref="A1:R{last + 2}"/>', t))
                else:
                    parts.append(t)
            zout.writestr(it, "".join(parts).encode("utf-8"))
    return out.getvalue()


# =====================================================================================
# 7. Main engine
# =====================================================================================
def build_workbook(template_bytes, files, assignments, opts=None):
    """
    files:       {filename: text}
    assignments: {filename: experiment key}
    returns (xlsm bytes, report dict)
    """
    opts = dict(opts or {})
    template_bytes = trim_template(template_bytes)
    wb = load_workbook(io.BytesIO(template_bytes), keep_vba=True)
    cx = Ctx(wb, opts)
    repair_template(cx)

    parsed, by_key, skipped = {}, {}, []
    for fn, text in files.items():
        key = assignments.get(fn, "UNKNOWN")
        if key in ("IGNORE", "UNKNOWN"):
            skipped.append((fn, key))
            continue
        parsed[fn] = parse_export(text)
        if key in by_key:
            cx.warn.append(f"two files assigned to '{key}': using {fn} (replaces {by_key[key]})")
        by_key[key] = fn

    checks = []
    first = next(iter(parsed.values()), None)
    for key in ORDER:
        if key not in by_key:
            continue
        fn = by_key[key]
        info, rows = parsed[fn]
        FILLERS[key](cx, info, rows)
        cx.used.append((key, fn))
        for name, res, ok in (acceptance(key, rows) if key != "ASCOT" else []):
            checks.append((EXPERIMENTS[key], name, res, ok))

    # Summary header cells from the exports
    if first:
        info0, rows0 = first
        s = wb["Summary"]
        if opts.get("matrix"):
            cx.setv(s, "D3", opts["matrix"], "matrix entered by user")
        names = " ".join(r["name"] for _, (_, rr) in parsed.items() for r in rr[:30])
        m = re.search(r"K[23]EDTA|NAHEP|LIHEP|NAF", names.upper())
        if m:
            cx.setv(s, "D4", m.group(0), "anticoagulant from sample names")
        if info0["analyte"]:
            cx.setv(s, "D5", info0["analyte"].title(), "analyte from export")
        if info0["is"]:
            cx.setv(s, "D6", info0["is"].title(), "internal standard from export")

    wb.calculation.fullCalcOnLoad = True
    buf = io.BytesIO()
    wb.save(buf)
    missing = [EXPERIMENTS[k] for k in ORDER if k not in by_key]
    return buf.getvalue(), dict(log=cx.log, warnings=cx.warn, used=cx.used, skipped=skipped,
                                missing=missing, checks=checks)


def change_log_csv(log):
    b = io.StringIO()
    w = csv.writer(b)
    w.writerow(["Sheet", "Cell", "Old value", "New value", "Reason"])
    for s, a, o, n, why in log:
        w.writerow([s, a, "" if o is None else o, "" if n is None else n, why])
    return b.getvalue().encode("utf-8-sig")


def read_text(raw):
    return raw.decode("utf-8", errors="replace")


# =====================================================================================
# 8. Streamlit interface
# =====================================================================================
def run_ui():
    import streamlit as st

    st.set_page_config(page_title="Methodvalidation", page_icon="\U0001F9EA", layout="wide")
    st.title("Methodvalidation")
    st.caption("Upload the Analyst export files of the validation \u2192 download the completed workbook (.xlsm).")

    # --- template
    tpl_up = st.file_uploader("Workbook template (.xlsm) \u2013 optional, the bundled one is used if empty",
                              type=["xlsm"], key="tpl")
    if tpl_up:
        tpl_bytes, tpl_name = tpl_up.getvalue(), tpl_up.name
    elif TEMPLATE_DEFAULT.exists():
        tpl_bytes, tpl_name = TEMPLATE_DEFAULT.read_bytes(), TEMPLATE_DEFAULT.name
    else:
        st.error("No template found. Put Methodvalidation_template.xlsm next to this file or upload one above.")
        st.stop()
    st.caption(f"Template in use: **{tpl_name}**")

    # --- exports
    ups = st.file_uploader("Export files (select all of them at once)", type=["xls", "txt", "csv", "tsv"],
                           accept_multiple_files=True, key="exports")
    if not ups:
        st.info("Add the export files to begin.")
        st.stop()

    files, assign = {}, {}
    st.subheader("1. Files detected")
    keys = list(EXPERIMENTS)
    cols = st.columns(2)
    for i, up in enumerate(ups):
        files[up.name] = read_text(up.getvalue())
        guess = detect(up.name)
        idx = keys.index(guess) if guess in keys else keys.index("IGNORE")
        with cols[i % 2]:
            label = f"{up.name}" + ("" if guess in keys else "  \u26a0 not recognised")
            assign[up.name] = st.selectbox(label, keys, index=idx, format_func=lambda k: EXPERIMENTS[k],
                                           key=f"as_{up.name}")

    # --- options
    st.subheader("2. Details not present in the exports (optional)")
    c1, c2, c3 = st.columns(3)
    opts = {
        "matrix": c1.text_input("Biological matrix", "Human plasma"),
        "instrument": c2.text_input("Instrument ID (applied to every sheet; blank = leave as is)"),
    }
    first_std = None
    for fn, text in files.items():
        try:
            _, rows = parse_export(text)
            s_ = std(rows)
            if s_:
                first_std = (s_[0]["conc"], s_[-1]["conc"])
                break
        except Exception:
            pass
    opts["sol_low"] = c3.number_input("Stock/working solution conc. \u2013 low (STD A)",
                                      value=float(first_std[0]) if first_std else 0.0)
    opts["sol_high"] = c3.number_input("Stock/working solution conc. \u2013 high (STD H)",
                                       value=float(first_std[1]) if first_std else 0.0)
    with st.expander("Internal-standard solution concentrations (leave 0 to keep empty)"):
        d1, d2 = st.columns(2)
        il, ih = d1.number_input("IS conc. \u2013 low", value=0.0), d2.number_input("IS conc. \u2013 high", value=0.0)
        opts["is_low"], opts["is_high"] = (il or None), (ih or None)
    for k in ("sol_low", "sol_high"):
        opts[k] = opts[k] or None

    # --- run
    if st.button("3. Generate workbook", type="primary"):
        try:
            with st.spinner("Filling the workbook \u2026"):
                data, rep = build_workbook(tpl_bytes, files, assign, opts)
            st.session_state["result"] = (data, rep)
        except Exception as e:
            st.error(f"Could not build the workbook: {e}")
            st.stop()

    if "result" in st.session_state:
        data, rep = st.session_state["result"]
        st.success(f"Done \u2013 {len(rep['used'])} experiments filled, {len(rep['log'])} cells written.")
        a, b = st.columns(2)
        a.download_button("\u2B07 Download workbook (.xlsm)", data, file_name="Methodvalidation_result.xlsm",
                          mime=XLSM_MIME, type="primary")
        b.download_button("Change log (.csv)", change_log_csv(rep["log"]),
                          file_name="Methodvalidation_change_log.csv", mime="text/csv")
        if rep["checks"]:
            st.subheader("Batch acceptance computed from the exports")
            st.table([{"Experiment": e, "Check": n, "Result": r, "Status": "PASS" if ok else "FAIL"}
                      for e, n, r, ok in rep["checks"]])
            st.caption("Typical ICH M10 limits \u2013 confirm against your SOP. The workbook's Summary sheet "
                       "recalculates when opened in Excel.")
        if rep["missing"]:
            st.warning("Not provided (those sheets keep the template's content): " + "; ".join(rep["missing"]))
        if rep["skipped"]:
            st.info("Ignored files: " + ", ".join(f"{f}" for f, _ in rep["skipped"]))
        for w in rep["warnings"]:
            st.warning(w)


# =====================================================================================
# 9. Terminal interface
# =====================================================================================
def cli():
    ap = argparse.ArgumentParser(description="Fill the validation workbook from Analyst exports.")
    ap.add_argument("exports", nargs="*", help="export files or a folder containing them")
    ap.add_argument("-t", "--template", default=str(TEMPLATE_DEFAULT))
    ap.add_argument("-o", "--out", default="Methodvalidation_result.xlsm")
    ap.add_argument("--matrix", default="Human plasma")
    ap.add_argument("--instrument", default="")
    a = ap.parse_args()

    paths = a.exports
    if not paths:
        p = input("Folder (or file paths separated by ';') containing the export files: ").strip().strip('"')
        paths = [x.strip().strip('"') for x in p.split(";")]
    found = []
    for p in paths:
        pp = Path(p)
        found += sorted(x for x in pp.iterdir() if x.suffix.lower() in (".xls", ".txt")) if pp.is_dir() else [pp]
    if not found:
        sys.exit("No export files found.")
    files = {f.name: read_text(f.read_bytes()) for f in found}
    assign = {n: detect(n) for n in files}
    print("\nDetected:")
    for n, k in assign.items():
        print(f"  {n:55s} -> {EXPERIMENTS.get(k, '??? not recognised (skipped)')}")
    if input("\nContinue? [Y/n] ").strip().lower() in ("n", "no"):
        return
    data, rep = build_workbook(Path(a.template).read_bytes(), files, assign,
                               {"matrix": a.matrix, "instrument": a.instrument})
    Path(a.out).write_bytes(data)
    Path(a.out).with_suffix(".csv").write_bytes(change_log_csv(rep["log"]))
    print(f"\nSaved {a.out} ({len(rep['log'])} cells written)")
    for e, n, r, ok in rep["checks"]:
        print(f"  [{'PASS' if ok else 'FAIL'}] {e}: {n} - {r}")
    for w in rep["warnings"]:
        print("  warning:", w)
    if rep["missing"]:
        print("  not provided:", "; ".join(rep["missing"]))


def _in_streamlit():
    try:
        from streamlit.runtime.scriptrunner import get_script_run_ctx
        return get_script_run_ctx() is not None
    except Exception:
        return "streamlit" in Path(sys.argv[0]).name.lower()


if _in_streamlit():
    run_ui()
elif __name__ == "__main__":
    cli()
