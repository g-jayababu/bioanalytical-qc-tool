import io
import re
import math
import zipfile
from copy import copy
from datetime import datetime
from statistics import mean, stdev
import openpyxl
from openpyxl.utils import range_boundaries
import streamlit as st


# ==============================================================================
# 1. FAST WORKBOOK PRE-CLEANER (STRIPS 1M+ EMPTY ROWS IN BLOATED .XLSM FILES)
# ==============================================================================
def clean_bloated_workbook(file_bytes: bytes) -> io.BytesIO:
    """Removes empty trailing <row> tags from bloated XML sheets so openpyxl loads in ~1s."""
    in_buf = io.BytesIO(file_bytes)
    out_buf = io.BytesIO()
    empty_row_re = re.compile(rb'<row\b[^>]*?(?:/>|>\s*</row>)')

    with zipfile.ZipFile(in_buf, "r") as zin, zipfile.ZipFile(out_buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            # Only trim huge worksheet XMLs (> 2 MB uncompressed)
            if item.filename.startswith("xl/worksheets/sheet") and len(data) > 2_000_000:
                data = empty_row_re.sub(b"", data)
            zout.writestr(item, data)

    out_buf.seek(0)
    return out_buf


# ==============================================================================
# 2. DUAL-FORMAT AB SCIEX ANALYST PARSER (SHORT + LONG HEADERS)
# ==============================================================================
def parse_float(val: str) -> float:
    val = (val or "").strip()
    if not val or val.upper() in ("N/A", "#DIV/0!", "NA"):
        return 0.0
    try:
        return float(val)
    except ValueError:
        return 0.0


def extract_mv_no(sample_upper: str) -> str:
    m = re.search(r"M-\d{2}-\d{3}", sample_upper)
    return m.group(0) if m else ""


def extract_matrix_id(raw_name: str) -> str:
    m = re.search(r"(NRPL-BA-BMX-[A-Za-z0-9() ]+)", raw_name, re.IGNORECASE)
    if m:
        return m.group(1).split("_")[0].strip()
    return raw_name.strip()


def extract_trailing_num(sample_upper: str, fallback: int) -> int:
    last = sample_upper.split("-")[-1]
    return int(last) if last.isdigit() else fallback


def parse_analyst_export(file_bytes: bytes) -> dict:
    text = file_bytes.decode("utf-8", errors="replace")
    lines = text.splitlines()

    data = {
        "analyte": "",
        "unit": "ng/mL",
        "has_std_i": False,
        "intercept": 0.0,
        "slope": 0.0,
        "r_val": 0.0,
        "acq_date": None,
        "cc_id": "",
        "mv_no": "",
        "rows": [],
    }

    in_table = False
    col_map = {}

    for line in lines:
        if not line.strip():
            continue
        cols = line.split("\t")
        first = cols[0].strip().lower()

        if not in_table:
            if first.startswith("peak name:"):
                # 2nd Peak Name line is the analyte (1st is IS)
                data["analyte"] = cols[0].strip()[10:].strip()
            elif len(cols) >= 2:
                if first == "intercept":
                    data["intercept"] = parse_float(cols[1])
                elif first == "slope":
                    data["slope"] = parse_float(cols[1])
                elif first == "correlation coefficient":
                    data["r_val"] = parse_float(cols[1])

            if first == "sample name":
                for idx, h in enumerate(cols):
                    hl = h.strip().lower()
                    if hl == "sample name":
                        col_map["name"] = idx
                    elif hl in ("filetype", "sample type"):
                        col_map["type"] = idx
                    elif hl in ("date of acq.", "acquisition date"):
                        col_map["date"] = idx
                    elif hl == "area" or hl.startswith("analyte peak area"):
                        col_map["area"] = idx
                    elif hl == "conc." or hl.startswith("analyte concentration"):
                        col_map["nom"] = idx
                        if "pg/ml" in hl:
                            data["unit"] = "pg/mL"
                        elif "ng/ml" in hl:
                            data["unit"] = "ng/mL"
                        elif "ug/ml" in hl or "µg/ml" in hl:
                            data["unit"] = "µg/mL"
                    elif hl in ("s/n", "analyte signal to noise"):
                        col_map["sn"] = idx
                    elif hl in ("analyte/is area", "area ratio"):
                        col_map["ratio"] = idx
                    elif hl == "is area" or hl.startswith("is peak area"):
                        col_map["is_area"] = idx
                    elif hl == "use record":
                        col_map["use_rec"] = idx
                    elif hl == "calc.conc." or hl.startswith("calculated concentration"):
                        col_map["calc"] = idx
                    elif hl == "accuracy" or hl.startswith("accuracy"):
                        col_map["acc"] = idx
                in_table = True
            continue

        if "name" not in col_map or len(cols) <= col_map.get("calc", 0):
            continue

        def get_c(key: str) -> str:
            idx = col_map.get(key, -1)
            return cols[idx].strip() if 0 <= idx < len(cols) else ""

        s_raw = get_c("name")
        s_up = s_raw.upper()
        acq_str = get_c("date")

        row_obj = {
            "name": s_raw,
            "upper": s_up,
            "type": get_c("type").upper(),
            "date": acq_str,
            "area": parse_float(get_c("area")),
            "nom": parse_float(get_c("nom")),
            "sn": parse_float(get_c("sn")),
            "ratio": parse_float(get_c("ratio")),
            "is_area": parse_float(get_c("is_area")),
            "use_rec": get_c("use_rec"),
            "calc": parse_float(get_c("calc")),
            "acc": parse_float(get_c("acc")),
        }
        data["rows"].append(row_obj)

        if data["acq_date"] is None and acq_str:
            date_part = acq_str.split(" ")[0]
            for fmt in ("%d-%b-%Y", "%d-%m-%Y", "%m/%d/%Y", "%Y-%m-%d"):
                try:
                    data["acq_date"] = datetime.strptime(date_part, fmt)
                    break
                except ValueError:
                    pass

        if not data["mv_no"] and "M-" in s_up:
            data["mv_no"] = extract_mv_no(s_up)

        if not data["cc_id"] and s_up.endswith("-STD-A"):
            data["cc_id"] = re.sub(r"-STD-A$", "", s_raw, flags=re.IGNORECASE)

        if s_up.endswith("-STD-I"):
            data["has_std_i"] = True

    return data


# ==============================================================================
# 3. MERGED-CELL-SAFE OPENPYXL HELPERS
# ==============================================================================
def get_anchor(ws, row: int, col: int):
    """If (row, col) is inside a merged range, return its top-left (min_row, min_col)."""
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col:
            return rng.min_row, rng.min_col
    return row, col


def safe_write(ws, row: int, col: int, val):
    ar, ac = get_anchor(ws, row, col)
    ws.cell(ar, ac).value = val


def safe_clear(ws, coord_list):
    """Clears values across a list of Excel range strings without breaking merges."""
    for addr in coord_list:
        min_c, min_r, max_c, max_r = range_boundaries(addr)
        for r in range(min_r, max_r + 1):
            for c in range(min_c, max_c + 1):
                safe_write(ws, r, c, None)


def copy_style(src_cell, dst_cell):
    if src_cell.has_style:
        dst_cell.font = copy(src_cell.font)
        dst_cell.border = copy(src_cell.border)
        dst_cell.fill = copy(src_cell.fill)
        dst_cell.number_format = src_cell.number_format
        dst_cell.alignment = copy(src_cell.alignment)


def configure_cc_table(ws, r_header: int, wide_cc: bool, has_9_stds: bool):
    """Dynamically toggles wide CC tables (Conmed, ME) between 8-pt (A-H) and 9-pt (A-I)."""
    if not wide_cc:
        return

    # Unmerge any existing merges in B..C across the 6 CC rows
    to_unmerge = [
        str(rng)
        for rng in list(ws.merged_cells.ranges)
        if rng.min_row >= r_header and rng.max_row <= r_header + 5 and rng.min_col == 2 and rng.max_col == 3
    ]
    for m_addr in to_unmerge:
        ws.unmerge_cells(m_addr)

    if has_9_stds:
        for idx, lbl in enumerate(["A", "B", "C", "D", "E", "F", "G", "H", "I"]):
            ws.cell(r_header, 2 + idx).value = lbl
        for r in range(r_header, r_header + 6):
            src = ws.cell(r, 4)
            copy_style(src, ws.cell(r, 2))
            copy_style(src, ws.cell(r, 3))
    else:
        for r in range(r_header, r_header + 6):
            ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        ws.cell(r_header, 2).value = "A"
        for idx, lbl in enumerate(["B", "C", "D", "E", "F", "G", "H"]):
            ws.cell(r_header, 4 + idx).value = lbl


def get_std_col(sample_upper: str, wide_cc: bool, has_9_stds: bool) -> int:
    std_map = {f"-STD-{ch}": idx for idx, ch in enumerate("ABCDEFGHI", start=1)}
    idx = std_map.get(sample_upper[-6:], 0)
    if idx == 0:
        return 0
    if wide_cc:
        if has_9_stds:
            return idx + 1  # B..J
        return (2 if idx == 1 else idx + 2) if idx <= 8 else 0
    return (idx + 1) if idx <= 8 else 0


def calc_col_stats(ws, col: int, r1: int, r2: int, nom: float, r_mean: int, r_sd: int, r_cv: int, r_acc: int, r_cnt: int):
    vals = [ws.cell(r, col).value for r in range(r1, r2 + 1) if isinstance(ws.cell(r, col).value, (int, float))]
    safe_write(ws, r_cnt, col, len(vals))
    if vals:
        avg_v = mean(vals)
        safe_write(ws, r_mean, col, round(avg_v, 3))
        if nom > 0:
            safe_write(ws, r_acc, col, round((avg_v / nom) * 100, 2))
    if len(vals) > 1:
        sd_v = stdev(vals)
        safe_write(ws, r_sd, col, round(sd_v, 4))
        if avg_v > 0:
            safe_write(ws, r_cv, col, round((sd_v / avg_v) * 100, 2))


def calc_area_stats(ws, col: int, r1: int, r2: int, r_mean: int, r_sd: int, r_cv: int, r_cnt: int):
    vals = [ws.cell(r, col).value for r in range(r1, r2 + 1) if isinstance(ws.cell(r, col).value, (int, float))]
    safe_write(ws, r_cnt, col, len(vals))
    if vals:
        avg_v = mean(vals)
        safe_write(ws, r_mean, col, round(avg_v))
    if len(vals) > 1:
        sd_v = stdev(vals)
        safe_write(ws, r_sd, col, round(sd_v, 1))
        if avg_v > 0:
            safe_write(ws, r_cv, col, round((sd_v / avg_v) * 100, 2))


# ==============================================================================
# 4. SHARED CC, QC & TOP CHECKLIST POPULATOR
# ==============================================================================
def populate_cc_and_qcs(ws, d: dict, exp_name: str, r_meta: int, r_cc_nom: int, wide_cc: bool, r_qc_nom: int, r_qc_data: int, col_lqc: int):
    reg_col = 12 if wide_cc else 11
    if d["acq_date"]:
        safe_write(ws, r_meta, 6 if wide_cc else 5, d["acq_date"])
    safe_write(ws, r_meta, 9 if wide_cc else 8, d["cc_id"])
    safe_write(ws, r_cc_nom - 1, reg_col, d["intercept"])
    safe_write(ws, r_cc_nom + 1, reg_col, d["slope"])
    safe_write(ws, r_cc_nom + 3, reg_col, d["r_val"])

    configure_cc_table(ws, r_cc_nom - 1, wide_cc, d["has_std_i"])

    is_list = []
    std_a_area = 0.0
    cc_inj = cc_acc = 0
    failed_cc = []
    qc_rows = {"LQC": r_qc_data, "MQC": r_qc_data, "HQC": r_qc_data}
    qc_inj = {"LQC": 0, "MQC": 0, "HQC": 0}
    qc_pass = {"LQC": 0, "MQC": 0, "HQC": 0}
    qc_cols = {"LQC": col_lqc, "MQC": col_lqc + 1, "HQC": col_lqc + 2}
    blk_area = blk_is = blk_is_ana = mph_area = mph_is = 0.0

    for row in d["rows"]:
        sn = row["upper"]
        if row["type"] == "STANDARD":
            cc_col = get_std_col(sn, wide_cc, d["has_std_i"])
            if cc_col > 0 or sn.endswith("-STD-I"):
                cc_inj += 1
                if cc_col > 0:
                    if cc_col == 2:
                        std_a_area = row["area"]
                    tol = 0.20 if cc_col == 2 else 0.15
                    safe_write(ws, r_cc_nom, cc_col, row["nom"])
                    safe_write(ws, r_cc_nom + 1, cc_col, round(row["nom"] * (1 - tol), 3))
                    safe_write(ws, r_cc_nom + 2, cc_col, round(row["nom"] * (1 + tol), 3))
                    safe_write(ws, r_cc_nom + 3, cc_col, row["calc"])
                    safe_write(ws, r_cc_nom + 4, cc_col, row["acc"])
                if row["use_rec"] == "1":
                    cc_acc += 1
                    is_list.append(row["is_area"])
                else:
                    failed_cc.append(sn[-5:])

        elif row["type"] == "QUALITY CONTROL":
            for lvl in ("LQC", "MQC", "HQC"):
                if f"-{lvl}-" in sn and qc_rows[lvl] <= r_qc_data + 1:
                    qc_inj[lvl] += 1
                    c_idx = qc_cols[lvl]
                    safe_write(ws, r_qc_nom, c_idx, row["nom"])
                    safe_write(ws, r_qc_nom + 1, c_idx, round(row["nom"] * 0.85, 3))
                    safe_write(ws, r_qc_nom + 2, c_idx, round(row["nom"] * 1.15, 3))
                    safe_write(ws, qc_rows[lvl], c_idx, row["calc"])
                    qc_rows[lvl] += 1
                    if 85 <= row["acc"] <= 115:
                        qc_pass[lvl] += 1
                    if row["use_rec"] == "1":
                        is_list.append(row["is_area"])
                    break

        elif sn.endswith("-BLK"):
            blk_area, blk_is = row["area"], row["is_area"]
        elif sn.endswith("-BLK+IS"):
            blk_is_ana = row["area"]
        elif sn.endswith("-MPH"):
            mph_area, mph_is = row["area"], row["is_area"]

    for lvl in ("LQC", "MQC", "HQC"):
        safe_write(ws, r_qc_data + 2, qc_cols[lvl], qc_inj[lvl])

    mean_is = mean(is_list) if is_list else 0.0

    # Top Verification Checklist (Rows 1–24)
    safe_write(ws, 1, 2, d["mv_no"])
    safe_write(ws, 1, 6, exp_name)
    safe_write(ws, 2, 2, std_a_area)
    safe_write(ws, 2, 9, round(mean_is))
    safe_write(ws, 4, 5, blk_area)
    if std_a_area > 0:
        safe_write(ws, 4, 8, round(blk_area / std_a_area * 100, 2))
    safe_write(ws, 5, 5, blk_is)
    if mean_is > 0:
        safe_write(ws, 5, 8, round(blk_is / mean_is * 100, 2))
    safe_write(ws, 6, 5, blk_is_ana)
    if std_a_area > 0:
        safe_write(ws, 6, 8, round(blk_is_ana / std_a_area * 100, 2))
    safe_write(ws, 7, 5, mph_area)
    if std_a_area > 0:
        safe_write(ws, 7, 8, round(mph_area / std_a_area * 100, 2))
    safe_write(ws, 8, 5, mph_is)
    if mean_is > 0:
        safe_write(ws, 8, 8, round(mph_is / mean_is * 100, 2))
    safe_write(ws, 11, 3, d["cc_id"])
    safe_write(ws, 11, 9, d["r_val"])
    safe_write(ws, 12, 3, cc_inj)
    safe_write(ws, 12, 8, cc_acc)
    safe_write(ws, 13, 4, ", ".join(failed_cc) if failed_cc else "None")
    safe_write(ws, 14, 6, "Accepted" if (cc_acc >= 6 and d["r_val"] >= 0.99) else "Not Accepted")
    safe_write(ws, 18, 4, qc_inj["LQC"]); safe_write(ws, 18, 7, qc_pass["LQC"])
    safe_write(ws, 20, 4, qc_inj["MQC"]); safe_write(ws, 20, 7, qc_pass["MQC"])
    safe_write(ws, 21, 4, qc_inj["HQC"]); safe_write(ws, 21, 7, qc_pass["HQC"])

    return std_a_area, is_list, mean_is


# ==============================================================================
# 5. SHEET-SPECIFIC IMPORTERS
# ==============================================================================
def import_conmed(wb, d: dict) -> str:
    ws = wb["Conmed"]
    safe_clear(ws, ["B29:J33", "L28:L33", "F27:G27", "I27:J27", "L27", "B38:D40", "B42:D44", "A48:I54", "I55"])

    if d["analyte"]:
        safe_write(ws, 26, 1, f"Table 28: Concomitant Medications for {d['analyte'].title()}")
    safe_write(ws, 27, 12, d["unit"])

    _, is_list, mean_is = populate_cc_and_qcs(ws, d, "Concomitant Medications", 27, 29, True, 38, 42, 2)

    conmed_r = 48
    lloq_r = 48
    lloq_areas = []
    for row in d["rows"]:
        if "CONMED" in row["upper"] and conmed_r <= 54:
            safe_write(ws, conmed_r, 1, conmed_r - 47)
            safe_write(ws, conmed_r, 2, row["name"])
            safe_write(ws, conmed_r, 3, row["area"])
            safe_write(ws, conmed_r, 4, row["is_area"])
            conmed_r += 1
        elif "-LLOQ-" in row["upper"] and lloq_r <= 53:
            safe_write(ws, lloq_r, 7, row["area"])
            lloq_areas.append(row["area"])
            lloq_r += 1

    mean_lloq = mean(lloq_areas) if lloq_areas else 0.0
    if lloq_areas:
        safe_write(ws, 54, 7, round(mean_lloq))

    safe_write(ws, 55, 9, round(mean_is))
    for idx, is_val in enumerate(is_list[:14], start=1):
        if idx <= 7:
            safe_write(ws, 47 + idx, 8, is_val)
        else:
            safe_write(ws, 47 + (idx - 7), 9, is_val)

    for r in range(48, conmed_r):
        a_val = ws.cell(r, 3).value or 0.0
        i_val = ws.cell(r, 4).value or 0.0
        if mean_lloq > 0:
            safe_write(ws, r, 5, round(a_val / mean_lloq * 100, 2))
        if mean_is > 0:
            safe_write(ws, r, 6, round(i_val / mean_is * 100, 2))

    cc_mode = "9 Standards (A–I)" if d["has_std_i"] else "8 Standards (A–H)"
    return (
        f"Conmed updated | Analyte: {d['analyte']} ({d['unit']}) | {cc_mode} | "
        f"Conmeds: {conmed_r - 48} | Mean LLOQ: {round(mean_lloq)} | Mean IS (N={len(is_list)}): {round(mean_is)}"
    )


def import_selectivity(wb, d: dict) -> str:
    ws = wb["Selectivity-Specificity"]
    safe_clear(ws, ["B30:I34", "K29:K34", "E28:F28", "H28:I28", "D37:F43", "A52:L63", "B72:F77", "D69", "F69"])

    std_a_area, is_list, mean_is = populate_cc_and_qcs(ws, d, "Selectivity & Specificity", 28, 30, False, 37, 41, 4)
    if d["acq_date"]:
        safe_write(ws, 49, 7, d["acq_date"])

    safe_write(ws, 63, 12, round(mean_is))
    for idx, is_val in enumerate(is_list[:14], start=1):
        safe_write(ws, 51 + (idx if idx <= 7 else idx - 7), 11 if idx <= 7 else 12, is_val)

    blk_map, lloq_map = {}, {}
    spec_lots = {}

    for row in d["rows"]:
        sn = row["upper"]
        lot = extract_matrix_id(row["name"])
        if ("SPEC" in sn or "BMX" in sn) and "BLK+IS" in sn:
            spec_lots.setdefault(lot, {})["blk_is"] = row["area"]
        elif "MQC" in sn and any(t in sn for t in ("WITHOUT", "WOIS", "NOIS")):
            spec_lots.setdefault(lot, {})["mqc_wois"] = row["is_area"]
        elif "BMX" in sn or "SEL" in sn:
            if "LLOQ" in sn:
                lloq_map[lot] = row
            elif "BLK" in sn or "BLANK" in sn:
                blk_map[lot] = row

    sel_r = 52
    for lot, b_row in blk_map.items():
        if sel_r > 63:
            break
        safe_write(ws, sel_r, 1, sel_r - 51)
        safe_write(ws, sel_r, 2, lot)
        safe_write(ws, sel_r, 3, b_row["area"])
        safe_write(ws, sel_r, 4, b_row["is_area"])
        if lot in lloq_map:
            l_row = lloq_map[lot]
            safe_write(ws, sel_r, 5, l_row["area"])
            safe_write(ws, sel_r, 6, l_row["is_area"])
            safe_write(ws, sel_r, 7, l_row["sn"])
            safe_write(ws, sel_r, 8, l_row["ratio"])
            if l_row["area"] > 0:
                safe_write(ws, sel_r, 9, round(b_row["area"] / l_row["area"] * 100, 2))
        if mean_is > 0:
            safe_write(ws, sel_r, 10, round(b_row["is_area"] / mean_is * 100, 2))
        sel_r += 1

    safe_write(ws, 69, 4, std_a_area)
    safe_write(ws, 69, 6, round(mean_is))
    for idx, (lot, vals) in enumerate(list(spec_lots.items())[:6]):
        r = 72 + idx
        safe_write(ws, r, 2, lot)
        if "blk_is" in vals:
            safe_write(ws, r, 3, vals["blk_is"])
            if std_a_area > 0:
                safe_write(ws, r, 4, round(vals["blk_is"] / std_a_area * 100, 2))
        if "mqc_wois" in vals:
            safe_write(ws, r, 5, vals["mqc_wois"])
            if mean_is > 0:
                safe_write(ws, r, 6, round(vals["mqc_wois"] / mean_is * 100, 2))

    return f"Selectivity-Specificity updated | Selectivity lots: {sel_r - 52} | Specificity lots: {min(len(spec_lots), 6)}"


def import_me(wb, d: dict) -> str:
    ws = wb["ME"]
    safe_clear(ws, ["B30:J34", "L29:L34", "F28:G28", "I28:J28", "B38:D44", "B50:I58", "B61:I69"])
    populate_cc_and_qcs(ws, d, "Matrix Effect", 28, 30, True, 38, 42, 2)

    lqc_nom = ws.cell(38, 2).value or 0.0
    hqc_nom = ws.cell(38, 4).value or 0.0
    if lqc_nom:
        safe_write(ws, 49, 4, lqc_nom); safe_write(ws, 49, 7, round(lqc_nom * 0.85, 3)); safe_write(ws, 49, 9, round(lqc_nom * 1.15, 3))
    if hqc_nom:
        safe_write(ws, 60, 4, hqc_nom); safe_write(ws, 60, 7, round(hqc_nom * 0.85, 3)); safe_write(ws, 60, 9, round(hqc_nom * 1.15, 3))

    lqc_lots, hqc_lots = {}, {}
    for row in d["rows"]:
        sn = row["upper"]
        if ("ME" in sn or "BMX" in sn) and row["type"] != "QUALITY CONTROL":
            lot = extract_matrix_id(row["name"])
            if "LQC" in sn:
                lqc_lots.setdefault(lot, []).append(row["calc"])
            elif "HQC" in sn:
                hqc_lots.setdefault(lot, []).append(row["calc"])

    for idx, (lot, vals) in enumerate(list(lqc_lots.items())[:8]):
        c = 2 + idx
        safe_write(ws, 50, c, lot)
        for ri, v in enumerate(vals[:3]):
            safe_write(ws, 51 + ri, c, v)
        calc_col_stats(ws, c, 51, 53, lqc_nom, 54, 55, 56, 57, 58)

    for idx, (lot, vals) in enumerate(list(hqc_lots.items())[:8]):
        c = 2 + idx
        safe_write(ws, 61, c, lot)
        for ri, v in enumerate(vals[:3]):
            safe_write(ws, 62 + ri, c, v)
        calc_col_stats(ws, c, 62, 64, hqc_nom, 65, 66, 67, 68, 69)

    return f"ME updated | LQC lots: {min(len(lqc_lots), 8)} | HQC lots: {min(len(hqc_lots), 8)}"


def import_recovery(wb, d: dict) -> str:
    ws = wb["Recovery"]
    safe_clear(ws, ["B30:I34", "K29:K34", "F28", "H28:I28", "B37:D43", "B50:G60", "B63:B68", "B74:C96"])
    populate_cc_and_qcs(ws, d, "Recovery", 28, 30, False, 37, 41, 2)
    if d["acq_date"]:
        safe_write(ws, 28, 6, d["acq_date"])

    buckets = {k: [] for k in ("PL", "EL", "PM", "EM", "PH", "EH")}
    for row in d["rows"]:
        sn = row["upper"]
        is_post = any(t in sn for t in ("POST", "UNEXT", "AQ"))
        is_ext = ("EXT" in sn) and not is_post
        if not (is_post or is_ext):
            continue
        pref = "P" if is_post else "E"
        if "LQC" in sn:
            buckets[pref + "L"].append(row)
        elif "MQC" in sn and "MMQC" not in sn:
            buckets[pref + "M"].append(row)
        elif "HQC" in sn:
            buckets[pref + "H"].append(row)

    col_map = {"PL": 2, "EL": 3, "PM": 4, "EM": 5, "PH": 6, "EH": 7}
    is_row_base = {"L": 74, "M": 80, "H": 86}
    for key, rows in buckets.items():
        c = col_map[key]
        is_c = 2 if key[0] == "P" else 3
        r_is = is_row_base[key[1]]
        for idx, row in enumerate(rows[:6]):
            safe_write(ws, 50 + idx, c, row["area"])
            safe_write(ws, r_is + idx, is_c, row["is_area"])

    for c in range(2, 8):
        calc_area_stats(ws, c, 50, 55, 56, 57, 58, 59)

    recs = []
    for p_col, e_col, out_col, g_row in [(2, 3, 2, 63), (4, 5, 4, 64), (6, 7, 6, 65)]:
        pm, em = ws.cell(56, p_col).value or 0, ws.cell(56, e_col).value or 0
        if pm > 0:
            rec = round(em / pm * 100, 2)
            safe_write(ws, 60, out_col, rec)
            safe_write(ws, g_row, 2, rec)
            recs.append(rec)

    if len(recs) == 3:
        gm, gsd = round(mean(recs), 2), round(stdev(recs), 3)
        safe_write(ws, 66, 2, gm)
        safe_write(ws, 67, 2, gsd)
        safe_write(ws, 68, 2, round(gsd / gm * 100, 2))

    calc_area_stats(ws, 2, 74, 91, 92, 93, 94, 95)
    calc_area_stats(ws, 3, 74, 91, 92, 93, 94, 95)
    if (ws.cell(92, 2).value or 0) > 0:
        safe_write(ws, 96, 2, round((ws.cell(92, 3).value or 0) / ws.cell(92, 2).value * 100, 2))

    return f"Recovery updated | Global Analyte Recovery: {ws.cell(66, 2).value}% | IS Recovery: {ws.cell(96, 2).value}%"


def import_stabilities(wb, d: dict, table_idx: int, stab_tag: str) -> str:
    ws = wb["Stabilities"]
    start_rows = [27, 55, 83, 111, 139, 166, 193, 220, 247]
    r_base = start_rows[table_idx]
    kw = stab_tag.strip().upper()

    safe_clear(ws, [
        f"E{r_base+1}:I{r_base+1}", f"B{r_base+3}:I{r_base+7}",
        f"K{r_base+2}:K{r_base+7}", f"B{r_base+11}:I{r_base+13}", f"B{r_base+15}:I{r_base+26}"
    ])

    if d["acq_date"]:
        safe_write(ws, r_base + 1, 5, d["acq_date"])
    safe_write(ws, r_base + 1, 8, d["cc_id"])
    safe_write(ws, r_base + 2, 11, d["intercept"])
    safe_write(ws, r_base + 4, 11, d["slope"])
    safe_write(ws, r_base + 6, 11, d["r_val"])

    for row in d["rows"]:
        if row["type"] == "STANDARD":
            cc_col = get_std_col(row["upper"], False, d["has_std_i"])
            if cc_col > 0:
                tol = 0.20 if cc_col == 2 else 0.15
                safe_write(ws, r_base + 3, cc_col, row["nom"])
                safe_write(ws, r_base + 4, cc_col, round(row["nom"] * (1 - tol), 3))
                safe_write(ws, r_base + 5, cc_col, round(row["nom"] * (1 + tol), 3))
                safe_write(ws, r_base + 6, cc_col, row["calc"])
                safe_write(ws, r_base + 7, cc_col, row["acc"])

    fresh_l, stab_l, fresh_h, stab_h = [], [], [], []
    nom_fl = nom_sl = nom_fh = nom_sh = 0.0

    for row in d["rows"]:
        sn = row["upper"]
        is_fresh = any(t in sn for t in ("FRQC", "FRESH", "COMP"))
        is_stab = kw in sn
        if "LQC" in sn and "LLOQC" not in sn:
            if is_stab and len(stab_l) < 6:
                stab_l.append((extract_trailing_num(sn, len(stab_l) + 1), row["calc"]))
                if row["nom"] > 0: nom_sl = row["nom"]
            elif is_fresh and len(fresh_l) < 6:
                fresh_l.append((len(fresh_l) + 1, row["calc"]))
                if row["nom"] > 0: nom_fl = row["nom"]
        elif "HQC" in sn:
            if is_stab and len(stab_h) < 6:
                stab_h.append((extract_trailing_num(sn, len(stab_h) + 1), row["calc"]))
                if row["nom"] > 0: nom_sh = row["nom"]
            elif is_fresh and len(fresh_h) < 6:
                fresh_h.append((len(fresh_h) + 1, row["calc"]))
                if row["nom"] > 0: nom_fh = row["nom"]

    nom_sl = nom_sl or nom_fl
    nom_sh = nom_sh or nom_fh
    for col, nv in [(2, nom_fl), (4, nom_sl), (6, nom_fh), (8, nom_sh)]:
        if nv > 0:
            safe_write(ws, r_base + 11, col, nv)
            safe_write(ws, r_base + 12, col, round(nv * 0.85, 3))
            safe_write(ws, r_base + 13, col, round(nv * 1.15, 3))

    for col_id, col_v, items, nv in [(2, 3, fresh_l, nom_fl), (4, 5, stab_l, nom_sl), (6, 7, fresh_h, nom_fh), (8, 9, stab_h, nom_sh)]:
        for idx, (qnum, val) in enumerate(items):
            safe_write(ws, r_base + 15 + idx, col_id, qnum)
            safe_write(ws, r_base + 15 + idx, col_v, val)
        calc_col_stats(ws, col_v, r_base + 15, r_base + 20, nv, r_base + 21, r_base + 22, r_base + 23, r_base + 24, r_base + 25)

    for f_col, s_col, out_col in [(3, 5, 3), (7, 9, 7)]:
        fm, sm = ws.cell(r_base + 21, f_col).value or 0, ws.cell(r_base + 21, s_col).value or 0
        if fm > 0:
            safe_write(ws, r_base + 26, out_col, round(sm / fm * 100, 2))

    return f"Stabilities Table {17 + table_idx} updated | LQC %Stab: {ws.cell(r_base+26, 3).value}% | HQC %Stab: {ws.cell(r_base+26, 7).value}%"


# ==============================================================================
# 6. STREAMLIT UI
# ==============================================================================
st.set_page_config(page_title="MV Template Importer", layout="centered")
st.title("Bioanalytical MV Template Importer")
st.caption("Import AB SCIEX Analyst exports (.XLS / .TXT) directly into MV-full.xlsm without Excel macros.")

tpl_file = st.file_uploader("1. Upload MV Template (.xlsm or .xlsx)", type=["xlsm", "xlsx"])
sheet_choice = st.selectbox(
    "2. Target Worksheet",
    ["Conmed", "Selectivity-Specificity", "ME", "Recovery", "Stabilities"]
)

stab_idx, stab_tag = 0, "BT"
if sheet_choice == "Stabilities":
    stab_options = [
        "Table 17: Bench Top (BT)", "Table 18: Freeze-Thaw -70°C (FT-70)", "Table 19: Freeze-Thaw -20°C (FT-20)",
        "Table 20: Long Term -70°C (LT-70)", "Table 21: Long Term -20°C (LT-20)",
        "Table 22: Wet Extract RT (WE-RT)", "Table 23: Wet Extract 2–8°C (WE-REF)",
        "Table 24: Dry Extract 2–8°C (DE)", "Table 25: In-Injector (II)"
    ]
    stab_sel = st.selectbox("Select Stability Table", stab_options)
    stab_idx = stab_options.index(stab_sel)
    stab_tag = st.text_input("Stability Sample Tag in Export", value=["BT", "FT-70", "FT-20", "LT-70", "LT-20", "WERT", "WEREF", "DE", "II"][stab_idx])

exp_file = st.file_uploader(f"3. Upload Analyst Export for {sheet_choice}", type=["xls", "txt", "tsv"])

if st.button("Populate Template", type="primary", disabled=not (tpl_file and exp_file)):
    with st.spinner("Cleaning template & importing Analyst data..."):
        parsed = parse_analyst_export(exp_file.read())
        cleaned_buf = clean_bloated_workbook(tpl_file.read())
        wb = openpyxl.load_workbook(cleaned_buf)

        if sheet_choice == "Conmed":
            summary = import_conmed(wb, parsed)
        elif sheet_choice == "Selectivity-Specificity":
            summary = import_selectivity(wb, parsed)
        elif sheet_choice == "ME":
            summary = import_me(wb, parsed)
        elif sheet_choice == "Recovery":
            summary = import_recovery(wb, parsed)
        else:
            summary = import_stabilities(wb, parsed, stab_idx, stab_tag)

        out = io.BytesIO()
        wb.save(out)
        out.seek(0)

    st.success(summary)
    out_name = f"MV-updated-{sheet_choice.lower()}.xlsx"
    st.download_button(
        label=f"Download {out_name}",
        data=out,
        file_name=out_name,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
