"""
Methodvalidation_report  -  fill the REPORT-layout validation workbook (MV-with_batch_acceptance.xlsm)
from Sciex Analyst exports.

What it fills
  * Batch-acceptance panel (rows 1-24) on Selectivity-Specificity, ME, Recovery, Sensitivity, RIR, DI,
    Stabilities, BSS, WBS and Conmed: blanks/MPH interference, calibration standards, QCs per level.
  * CC curve and INTRA-Inter (calibration back-calculation and QC results of the precision & accuracy runs,
    intra- and inter-batch statistics come from the workbook's own formulas).
  * Carryover areas.
  * Clear-cut fixes: manual -> automatic calculation, WBS LQC limits, #REF! names, #VALUE! guards.

Run (web):       streamlit run Methodvalidation_report.py
Run (terminal):  python Methodvalidation_report.py -t MV-with_batch_acceptance.xlsm -o MV_filled.xlsm  exports/*.XLS
Needs Methodvalidation.py in the same folder (parser/helpers).  pip install streamlit openpyxl
"""
import argparse
import io
import math
import re
import statistics as S
import sys
from pathlib import Path

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parent))
import Methodvalidation as M  # noqa: E402  (parser, trim_template, helpers)

APP_DIR = Path(__file__).resolve().parent
TEMPLATE_DEFAULT = APP_DIR / "MV-with_batch_acceptance.xlsm"

KEYS = {"SEL": "Selectivity & Specificity", "ME": "Matrix effect", "REC": "Recovery",
        "PA01": "Precision & accuracy 01", "PA02": "Precision & accuracy 02 + Sensitivity",
        "DI": "Precision & accuracy 03 + Dilution integrity", "PA04": "Precision & accuracy 04 (ruggedness)",
        "RIR": "Reinjection reproducibility", "ASCOT": "Carryover", "BSS": "Batch size stability",
        "CONMED": "Concomitant medication", "WBS": "Whole blood stability",
        "STAB": "Stabilities", "IGNORE": "(ignore)"}


def detect_report(fname):
    s = Path(fname).stem.upper()
    for key, rx in (("ASCOT", r"ASCOT"), ("RIR", r"RIR"), ("BSS", r"BATCH[-_ ]?SIZE"), ("ME", r"MATRIX|(^|-)ME($|-)"),
                    ("SEL", r"SEL-?SPE"), ("REC", r"REC"), ("PA01", r"PA-?01"), ("PA02", r"PA-?02|SENSITIV"),
                    ("DI", r"PA-?03|-DI$|-DI-"), ("PA04", r"PA-?04|RUGGED"), ("CONMED", r"CONMED"),
                    ("WBS", r"WBS|WHOLE"), ("STAB", r"STABILIT"), ):
        if re.search(rx, s):
            return key
    return "IGNORE"


# ---------------------------------------------------------------- helpers
def ccid(rows):
    s = next(r["name"] for r in rows if re.search(r"-STD-A$", r["name"]))
    s = re.sub(r"-STD-A$", "", s)
    s = re.sub(r"^M-\d+-\d+-K[23]EDTA-", "", s)
    return re.sub(r"^(\d{8})-WHOLE BLOOD-", r"\1-", s)


def mvno(rows):
    for r in rows:
        m = re.search(r"M-\d+-\d+", r["name"])
        if m:
            return m.group(0)


def batch_qcs(rows):
    out = []
    for r in rows:
        if r["type"] != "Quality Control" or r["acc"] is None:
            continue
        if re.search(r"BMX|EXT-|DI-|STABILITY|BTS|FT\d|LTS|WES|IIS|DES|LLOQ-\d+$|CONMED", r["name"]):
            continue
        m = re.search(r"-(LLOQC|LQC|MMQC|MQC|HQC)-\d+$", r["name"])
        if m:
            out.append((m.group(1), r))
    return out


def ok(r, lloq=False):
    return r["acc"] is not None and abs(r["acc"] - 100) <= (20 if lloq else 15)


def accepted_std(rows):
    s = M.std(rows)
    return [r for i, r in enumerate(s) if ok(r, i == 0)], s


def mean_is(rows):
    a, _ = accepted_std(rows)
    q = [r for l, r in batch_qcs(rows) if ok(r, l == "LLOQC")]
    return S.mean(r["isarea"] for r in a + q)


# ---------------------------------------------------------------- engine
PANEL = {"Selectivity-Specificity": ("SEL", "Selectivity & Specificity", 0), "ME": ("ME", "Matrix Effect", 0),
         "Recovery": ("REC", "Recovery", 0), "Sensitivity": ("PA02", "Sensitivity", 1),
         "RIR": ("RIR", "Reinjection Reproducibility", 1), "DI": ("DI", "Dilution Integrity", 0),
         "Stabilities": ("STAB", "Stability", 0), "BSS": ("BSS", "Batch Size Stability", 0),
         "WBS": ("WBS", "Whole Blood Stability", 0), "Conmed": ("CONMED", "Concomitant Medications", 0)}
PA_RUNS = [("PA01", "PA-01", None), ("PA02", "PA-02", "Sensitivity"), ("DI", "PA-03", "DI"), ("PA04", "PA-04", None)]


def build_report(template_bytes, data, instruments=None):
    """data: {key: (info, rows)}.  Returns (xlsm bytes, log, panel results, warnings)."""
    wb = load_workbook(io.BytesIO(M.trim_template(template_bytes)), keep_vba=True)
    log, warn, results = [], [], []

    def setv(ws, addr, val, why):
        c = ws[addr]
        if type(c).__name__ == "MergedCell":
            warn.append(f"skipped merged cell {ws.title}!{addr}")
            return
        if c.value != val:
            log.append((ws.title, addr, c.value, val, why))
            c.value = val

    # ---------- batch-acceptance panels
    for sheet, (key, expname, o) in PANEL.items():
        if key not in data or sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        info, rows = data[key]
        std_a = M.std(rows)[0]["area"]
        mis = mean_is(rows)
        inst = None
        for row in ws.iter_rows(min_row=27):
            for c in row:
                if isinstance(c.value, str) and c.value.strip() == "Instrument ID":
                    nxt = next((x for x in row[c.column:] if x.value is not None), None)
                    inst = nxt.coordinate if nxt else None
                    break
            if inst:
                break
        R = lambda r: r + o  # noqa: E731
        setv(ws, f"B{R(1)}", mvno(rows), "panel: MV number")
        setv(ws, f"F{R(1)}", expname, "panel: experiment")
        setv(ws, f"I{R(1)}", f"={inst}" if inst else None, "panel: LCMS ID (linked to the table)")
        setv(ws, f"B{R(2)}", int(std_a), "panel: STD A area")
        setv(ws, f"I{R(2)}", round(mis), "panel: mean IS area of accepted CC and QC")
        by = lambda sfx: next((r for r in rows if r["name"].endswith(sfx)), None)  # noqa: E731
        blk, blkis, mph = by("-BLK"), by("-BLK+IS"), by("-MPH")
        items = [(R(4), blk and blk["area"], std_a, 20), (R(5), blk and blk["isarea"], mis, 5),
                 (R(6), blkis and blkis["area"], std_a, 20), (R(7), mph and mph["area"], std_a, 20),
                 (R(8), mph and mph["isarea"], mis, 5)]
        allok = True
        for r_, area, ref, lim in items:
            if area is None:
                continue
            pct = area / ref * 100
            allok &= pct <= lim
            setv(ws, f"E{r_}", int(area), "panel: area observed")
            setv(ws, f"H{r_}", round(pct, 2), "panel: % interference")
            ws[f"E{r_}"].number_format, ws[f"H{r_}"].number_format = "0", "0.00"
        setv(ws, f"F{R(9)}", "Accepted" if allok else "Not Accepted", "panel: interference status")
        acc, s = accepted_std(rows)
        setv(ws, f"C{R(11)}", ccid(rows), "panel: CC ID")
        setv(ws, f"I{R(11)}", info["r"], "panel: r value")
        setv(ws, f"C{R(12)}", len(s), "panel: standards injected")
        setv(ws, f"H{R(12)}", len(acc), "panel: standards accepted")
        failed = [f"STD-{r['name'][-1]} ({r['acc']:.1f}%)" for i, r in enumerate(s) if not ok(r, i == 0)]
        setv(ws, f"D{R(13)}", "; ".join(failed) or "None", "panel: failed standards")
        good = len(acc) >= max(6, math.ceil(0.75 * len(s)))
        setv(ws, f"F{R(14)}", "Accepted" if good else "Not Accepted", "panel: calibration status")
        qcs = batch_qcs(rows)
        ti = tp = 0
        lev_ok = True
        for l, row in zip(["LLOQC", "LQC", "MMQC", "MQC", "HQC"], range(17, 22)):
            q = [r for lv, r in qcs if lv == l]
            if not q:
                continue
            p = sum(ok(r, l == "LLOQC") for r in q)
            ti, tp = ti + len(q), tp + p
            st = p / len(q) >= 0.5
            lev_ok &= st
            setv(ws, f"D{R(row)}", len(q), "panel: QCs injected")
            setv(ws, f"E{R(row)}", p, "panel: QCs passed")
            setv(ws, f"H{R(row)}", "Yes" if st else "No", "panel: level status")
        if ti:
            setv(ws, f"D{R(24)}", ti, "panel: total QCs")
            setv(ws, f"E{R(24)}", tp, "panel: total QCs passed")
            setv(ws, f"H{R(24)}", "Yes" if tp / ti >= 2 / 3 - 1e-9 and lev_ok else "No", "panel: overall QC status")
        results.append((sheet, "Interference", "Accepted" if allok else "Not Accepted"))
        results.append((sheet, "Calibration", f"{len(acc)}/{len(s)} standards - {'Accepted' if good else 'Not Accepted'}"))
        results.append((sheet, "QCs", f"{tp}/{ti} passed - {'Yes' if ti and tp / ti >= 2 / 3 - 1e-9 and lev_ok else 'No'}"))

    # ---------- CC curve + INTRA-Inter
    cc, ii = wb["CC curve"], wb["INTRA-Inter"]
    present = [r for r in PA_RUNS if r[0] in data]
    if present:
        nomc = [r["conc"] for r in M.std(data[present[0][0]][1])]
        for c, n in zip("GHIJKLMN", nomc):
            setv(cc, f"{c}6", n, "CC nominal concentrations from the export")
        qn = {l: next(r["conc"] for lv, r in batch_qcs(data[present[0][0]][1]) if lv == l)
              for l in ["LLOQC", "LQC", "MMQC", "MQC", "HQC"]}
        for c, l in zip("GHIJK", qn):
            setv(ii, f"{c}5", qn[l], "QC nominal concentrations from the export")
    for i, (k, lab, sheet) in enumerate(PA_RUNS):
        r = 7 + i
        setv(ii, f"D{7 + 10 * i}", f"=IF('CC curve'!C{r}=\"\",\"\",'CC curve'!C{r})", "restored link")
        setv(ii, f"E{7 + 10 * i}", f"=IF('CC curve'!E{r}=\"\",\"\",'CC curve'!E{r})", "restored link")
        setv(ii, f"F{7 + 10 * i}", f"=IF('CC curve'!D{r}=\"\",\"\",'CC curve'!D{r})", "restored link")
        if k not in data:
            continue
        info, rows = data[k]
        setv(cc, f"C{r}", rows[0]["date"], "acquisition date")
        cc[f"C{r}"].number_format = cc["C7"].number_format
        inst = None
        if sheet and sheet in wb.sheetnames:
            for row in wb[sheet].iter_rows(min_row=27, max_row=31):
                for c in row:
                    if isinstance(c.value, str) and c.value.strip() == "Instrument ID":
                        inst = next((x.value for x in row[c.column:] if x.value is not None), None)
        if (instruments or {}).get(k):
            inst = instruments[k]
        setv(cc, f"D{r}", inst, "instrument ID")
        setv(cc, f"E{r}", lab, "experiment")
        setv(cc, f"F{r}", ccid(rows), "CC ID")
        for c, x in zip("GHIJKLMN", M.std(rows)):
            setv(cc, f"{c}{r}", x["calc"], f"{lab} export")
            cc[f"{c}{r}"].number_format = "0.000"
        for c, key in zip("OPQ", ("slope", "intercept", "r")):
            setv(cc, f"{c}{r}", info[key], f"{lab} export")
        r0 = 7 + 10 * i
        for c, l in zip("GHIJK", ["LLOQC", "LQC", "MMQC", "MQC", "HQC"]):
            q = [x for lv, x in batch_qcs(rows) if lv == l]
            for j, x in enumerate(q[:6]):
                setv(ii, f"{c}{r0 + j}", x["calc"], f"{lab} export {l}")
                ii[f"{c}{r0 + j}"].number_format = "0.000"
    for k in range(6):   # inter-batch mirrors of the six intra blocks (some were deleted)
        r0, s0 = 7 + 6 * k, 7 + 10 * k
        for col, src in zip("NOP", "DEF"):
            if ii[f"{col}{r0}"].value is None:
                setv(ii, f"{col}{r0}", f'=IF({src}{s0}="","",{src}{s0})', "restored inter-batch mirror")
        for j in range(6):
            for col, src in zip("QRSTU", "GHIJK"):
                if ii[f"{col}{r0 + j}"].value is None:
                    setv(ii, f"{col}{r0 + j}", f'=IF({src}{s0 + j}="","",{src}{s0 + j})', "restored inter-batch mirror")
    for col in "QRSTU":
        for r in (47, 48):
            f = ii[f"{col}{r}"].value
            if isinstance(f, str) and f.startswith("=FIXED("):
                setv(ii, f"{col}{r}", f'=IF({col}{r - 2}="","",FIXED({col}{r - 2})&"%")', "guard against #VALUE!")

    # ---------- carryover
    if "ASCOT" in data:
        info, rows = data["ASCOT"]
        co = wb["Carryover"]
        setv(co, "D9", rows[0]["date"], "date")
        co["D9"].number_format = "[$-14009]dd/mmm/yyyy;@"
        for r, x in zip(range(11, 15), rows[:4]):
            setv(co, f"D{r}", int(x["area"]), x["name"])
            setv(co, f"E{r}", int(x["isarea"]), x["name"])

    # ---------- clear-cut fixes
    if "WBS" in wb.sheetnames:
        w = wb["WBS"]
        if w["B27"].value == "LCM-06":
            setv(w, "B27", "LCMS-06", "typo")
        if w["B39"].value == 1.637 and w["B38"].value:
            lo, hi = round(w["B38"].value * 0.85, 3), round(w["B38"].value * 1.15, 3)
            for a, v in (("B39", lo), ("D39", lo), ("B40", hi), ("D40", hi)):
                setv(w, a, v, "LQC limits were the LLOQC limits; now 85-115% of nominal")
    if "DI" in data and isinstance(wb["DI"]["K33"].value, str):
        setv(wb["DI"], "K33", data["DI"][0]["r"], "r value cell contained text")
    for ws_ in [wb] + list(wb):
        for n in list(ws_.defined_names.keys()):
            if "#REF" in str(ws_.defined_names[n].attr_text):
                log.append((getattr(ws_, "title", "(workbook)"), n, ws_.defined_names[n].attr_text, "(deleted)", "name pointed to #REF!"))
                del ws_.defined_names[n]
    if wb.calculation.calcMode != "auto":
        log.append(("(workbook)", "calcMode", wb.calculation.calcMode, "auto", "calculation was manual"))
        wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue(), log, results, warn


# ---------------------------------------------------------------- front ends
def load_files(named_texts, assign=None):
    data, used = {}, {}
    for fn, text in named_texts.items():
        key = (assign or {}).get(fn) or detect_report(fn)
        if key == "IGNORE":
            continue
        data[key] = M.parse_export(text)
        used[key] = fn
    return data, used


def run_ui():
    import streamlit as st
    st.set_page_config(page_title="Methodvalidation - report", page_icon="\U0001F9EA", layout="wide")
    st.title("Methodvalidation \u2013 report workbook")
    st.caption("Upload the Analyst exports \u2192 download the report workbook with batch-acceptance panels and PA data filled.")
    tpl = st.file_uploader("Report workbook template (.xlsm)", type=["xlsm"])
    if tpl:
        tb = tpl.getvalue()
    elif TEMPLATE_DEFAULT.exists():
        tb = TEMPLATE_DEFAULT.read_bytes()
        st.caption(f"Using bundled template: {TEMPLATE_DEFAULT.name}")
    else:
        st.error("Upload the template workbook (.xlsm).")
        st.stop()
    ups = st.file_uploader("Export files (all at once)", type=["xls", "txt"], accept_multiple_files=True)
    if not ups:
        st.stop()
    texts = {u.name: M.read_text(u.getvalue()) for u in ups}
    assign, keys = {}, list(KEYS)
    cols = st.columns(2)
    for i, fn in enumerate(texts):
        g = detect_report(fn)
        with cols[i % 2]:
            assign[fn] = st.selectbox(fn, keys, index=keys.index(g), format_func=lambda k: KEYS[k], key="a_" + fn)
    if st.button("Generate workbook", type="primary"):
        data, used = load_files(texts, assign)
        out, log, res, warn = build_report(tb, data)
        st.session_state["res"] = (out, log, res, warn, used)
    if "res" in st.session_state:
        out, log, res, warn, used = st.session_state["res"]
        st.success(f"{len(used)} experiments used, {len(log)} cells changed.")
        a, b = st.columns(2)
        a.download_button("Download workbook (.xlsm)", out, file_name="MV_filled.xlsm", mime=M.XLSM_MIME, type="primary")
        b.download_button("Change log (.csv)", M.change_log_csv(log), file_name="MV_filled_change_log.csv", mime="text/csv")
        st.table([{"Sheet": s, "Check": c, "Result": r} for s, c, r in res])
        for w in warn:
            st.warning(w)


def cli():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("exports", nargs="*")
    ap.add_argument("-t", "--template", default=str(TEMPLATE_DEFAULT))
    ap.add_argument("-o", "--out", default="MV_filled.xlsm")
    a = ap.parse_args()
    paths = a.exports or [x.strip().strip('"') for x in input("Folder or export files (separate with ;): ").split(";")]
    files = []
    for p in paths:
        pp = Path(p)
        files += sorted(x for x in pp.iterdir() if x.suffix.lower() in (".xls", ".txt")) if pp.is_dir() else [pp]
    texts = {f.name: M.read_text(f.read_bytes()) for f in files}
    data, used = load_files(texts)
    print("Detected:", {k: v for k, v in used.items()})
    out, log, res, warn = build_report(Path(a.template).read_bytes(), data)
    Path(a.out).write_bytes(out)
    Path(a.out).with_suffix(".csv").write_bytes(M.change_log_csv(log))
    print(f"Saved {a.out} ({len(log)} cells changed)")
    for s, c, r in res:
        print(f"  {s:24} {c:13} {r}")
    for w in warn:
        print("  warning:", w)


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
