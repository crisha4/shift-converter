import re
import zipfile
import xml.etree.ElementTree as ET
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import pandas as pd

# --- CONFIGURATION ---
INPUT_FILE = "DECEMBER- SCHEDULE J.xlsx"
SHEET_NAME = "SGMA"
OUTPUT_FILE = "Attendance_Import_Output.xlsx"

# Reference-sheet code overrides & common AM/PM typo fixes
REF_OVERRIDES = {
    "08:30 - 17:30": "08:30 - 05:30",
    "08:15 - 17:15": "08:15 - 05:15",
    "00:00 - 21:00": "12:00 - 21:00",  # typo: 12:00 am to 9:00 pm
    "00:30 - 21:30": "12:30 - 21:30",  # typo: 12:30 am to 9:30 pm
}

DOW_ORDER = {"Su": 0, "Mo": 1, "Tu": 2, "We": 3, "Th": 4, "Fr": 5, "Sa": 6}


def col_to_idx(col_str: str) -> int:
    idx = 0
    for ch in col_str:
        idx = idx * 26 + (ord(ch.upper()) - ord("A") + 1)
    return idx


def read_visible_rows_xml(filepath: str, sheet_name: str):
    """Reads header + visible (non-hidden) rows directly from xlsx XML."""
    with zipfile.ZipFile(filepath, "r") as z:
        ns = {
            "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
            "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        }
        wb_xml = ET.fromstring(z.read("xl/workbook.xml"))
        rels_xml = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rid_to_target = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels_xml}

        shared_strings = []
        if "xl/sharedStrings.xml" in z.namelist():
            ss_xml = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in ss_xml.findall("main:si", ns):
                texts = [t.text or "" for t in si.iter(f"{{{ns['main']}}}t")]
                shared_strings.append("".join(texts))

        for sheet in wb_xml.findall(".//main:sheet", ns):
            if sheet.attrib["name"] != sheet_name:
                continue
            rid = sheet.attrib[f"{{{ns['r']}}}id"]
            target = rid_to_target[rid]
            if not target.startswith("xl/"):
                target = "xl/" + target.lstrip("/")

            ws_xml = ET.fromstring(z.read(target))
            sheet_data = ws_xml.find("main:sheetData", ns)
            headers, vis_rows = {}, []

            for row in sheet_data.findall("main:row", ns):
                r_num = int(row.attrib["r"])
                is_hidden = row.attrib.get("hidden") in ("1", "true", "True")
                row_vals = {}
                for c in row.findall("main:c", ns):
                    col_str = re.match(r"([A-Z]+)", c.attrib["r"]).group(1)
                    c_idx = col_to_idx(col_str)
                    t = c.attrib.get("t")
                    v_el = c.find("main:v", ns)
                    is_el = c.find("main:is", ns)
                    val = None
                    if t == "s" and v_el is not None and v_el.text is not None:
                        val = shared_strings[int(v_el.text)]
                    elif t == "inlineStr" and is_el is not None:
                        val = "".join(el.text or "" for el in is_el.iter(f"{{{ns['main']}}}t"))
                    elif v_el is not None and v_el.text is not None:
                        val = v_el.text
                    if val is not None and str(val).strip() != "":
                        row_vals[c_idx] = str(val).strip()

                if r_num == 1:
                    headers = row_vals
                elif not is_hidden and row_vals:
                    vis_rows.append((r_num, row_vals))
            return headers, vis_rows
    return {}, []


def parse_time(t_str):
    """Normalizes raw shift strings to 'HH:MM - HH:MM' or 'REST'."""
    if t_str is None:
        return None
    s = str(t_str).strip()
    if not s or s.upper() in ("NAN", "NOD"):
        return None
    s_up = s.upper()
    if "REST" in s_up or s_up in ("DAY OFF", "OFF", "HOLIDAY", "LEAVE"):
        return "REST"

    s_clean = re.sub(r"\bnn\b", "pm", s, flags=re.I)
    s_clean = re.sub(r"(\d)nn\b", r"\1pm", s_clean, flags=re.I)
    s_clean = re.sub(r"\s+to\s+", "-", s_clean, flags=re.I).replace(".", "")

    parts = [p.strip() for p in s_clean.split("-")]
    if len(parts) == 2:
        p1, p2 = parts
        if not re.search(r"(am|pm)$", p1, re.I):
            hour = int(p1.split(":")[0])
            p1 += "pm" if hour == 12 else "am"
        start = pd.to_datetime(p1).strftime("%H:%M")
        end = pd.to_datetime(p2).strftime("%H:%M")
        code = f"{start} - {end}"
        return REF_OVERRIDES.get(code, code)
    return s


def compress_to_blocks(records):
    """Groups daily shift records into minimal non-overlapping date blocks."""
    blocks, current = [], None
    for item in records:
        date, dow, val = item["date"], item["dow"], item["shift"]
        if current is None:
            if val == "REST":
                current = {"start": date, "end": date, "shift": None, "work_dows": set(), "rest_dows": {dow}}
            else:
                current = {"start": date, "end": date, "shift": val, "work_dows": {dow}, "rest_dows": set()}
        else:
            if val == "REST":
                if dow in current["work_dows"]:
                    blocks.append(current)
                    current = {"start": date, "end": date, "shift": None, "work_dows": set(), "rest_dows": {dow}}
                else:
                    current["rest_dows"].add(dow)
                    current["end"] = date
            else:
                if current["shift"] is None:
                    current["shift"] = val
                if val != current["shift"] or dow in current["rest_dows"]:
                    blocks.append(current)
                    current = {"start": date, "end": date, "shift": val, "work_dows": {dow}, "rest_dows": set()}
                else:
                    current["work_dows"].add(dow)
                    current["end"] = date
    if current:
        blocks.append(current)
    return blocks


def main():
    headers, vis_rows = read_visible_rows_xml(INPUT_FILE, SHEET_NAME)

    # Identify 2026 date columns
    date_cols = []
    for ci, hv in headers.items():
        try:
            dt = pd.to_datetime(hv)
            if dt.year == 2026:
                date_cols.append((ci, dt))
        except Exception:
            pass
    date_cols.sort(key=lambda x: x[1])

    output_rows, expected = [], {}

    for _, rv in vis_rows:
        emp_id = rv.get(1)
        if not emp_id:
            continue
        emp_id = emp_id.strip().upper()

        raw_parsed = [(dt, parse_time(rv.get(ci))) for ci, dt in date_cols]
        first_idx = next((i for i, (_, p) in enumerate(raw_parsed) if p is not None), None)
        if first_idx is None:
            continue  # Skip employees with no schedule data (e.g., Resigned/EOC)

        records = [
            {"date": dt, "dow": dt.strftime("%a")[:2], "shift": parsed or "REST"}
            for dt, parsed in raw_parsed[first_idx:]
        ]
        expected[emp_id] = {r["date"].strftime("%Y-%m-%d"): r["shift"] for r in records}

        for b in compress_to_blocks(records):
            if b["shift"] is not None and b["work_dows"]:
                sorted_dows = sorted(b["work_dows"], key=lambda x: DOW_ORDER[x])
                output_rows.append({
                    "employee_number*": emp_id,
                    "shift_time_code*": b["shift"],
                    "effective_from*": b["start"].strftime("%Y-%m-%d"),
                    "effective_until": b["end"].strftime("%Y-%m-%d"),
                    "work_days": ",".join(sorted_dows),
                    "default_work_type": None,
                })

    df_out = pd.DataFrame(output_rows)

    # --- DAY-BY-DAY VERIFICATION ---
    all_dates = [dt for _, dt in date_cols]
    actual = {eid: {} for eid in expected}
    for _, row in df_out.iterrows():
        eid, code = row["employee_number*"], row["shift_time_code*"]
        d_from, d_until = pd.to_datetime(row["effective_from*"]), pd.to_datetime(row["effective_until"])
        wdays = set(row["work_days"].split(","))
        for dt in all_dates:
            if d_from <= dt <= d_until:
                ds = dt.strftime("%Y-%m-%d")
                assert ds not in actual[eid], f"Date overlap for {eid} on {ds}"
                actual[eid][ds] = code if dt.strftime("%a")[:2] in wdays else "REST"

    for eid, exp_days in expected.items():
        for ds, exp_val in exp_days.items():
            act_val = actual[eid].get(ds, "REST")
            assert act_val == exp_val, f"Mismatch for {eid} on {ds}: expected {exp_val}, got {act_val}"

    print(f"Verified: {len(expected)} employees, {len(df_out)} import rows, zero overlaps.")

    # --- EXPORT STYLED EXCEL ---
    wb_out = openpyxl.Workbook()
    ws_out = wb_out.active
    ws_out.title = "Data"

    cols = ["employee_number*", "shift_time_code*", "effective_from*", "effective_until", "work_days", "default_work_type"]
    ws_out.append(cols)
    for _, row in df_out.iterrows():
        ws_out.append([row[c] for c in cols])

    header_fill = PatternFill(start_color="334155", end_color="334155", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    body_font = Font(name="Calibri", size=11, color="0F172A")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for c_idx in range(1, len(cols) + 1):
        cell = ws_out.cell(1, c_idx)
        cell.fill, cell.font, cell.border = header_fill, header_font, border
        cell.alignment = Alignment(horizontal="left", vertical="center")
    ws_out.row_dimensions[1].height = 24

    for r_idx in range(2, ws_out.max_row + 1):
        for c_idx in range(1, len(cols) + 1):
            cell = ws_out.cell(r_idx, c_idx)
            cell.font, cell.border = body_font, border
            if r_idx % 2 == 1:
                cell.fill = zebra_fill
            cell.alignment = Alignment(horizontal="center" if c_idx in (3, 4) else "left", vertical="center")

    for col_letter, width in {"A": 20, "B": 20, "C": 18, "D": 18, "E": 24, "F": 20}.items():
        ws_out.column_dimensions[col_letter].width = width

    ws_out.freeze_panes = "A2"
    ws_out.auto_filter.ref = f"A1:F{ws_out.max_row}"
    wb_out.save(OUTPUT_FILE)
    print(f"Saved: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()