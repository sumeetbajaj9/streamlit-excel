# convert_json_reports_to_excel.py (works as a single Jupyter cell too)

import json
import re
import pandas as pd
from pathlib import Path

# ---------- Config ----------
# If you want native Excel booleans instead of "TRUE"/"FALSE", set to False
BOOLEANS_AS_TEXT = True
OUTPUT_SUBFOLDER = "_excel_reports"  # all XLSX go here
# ----------------------------

def booleans_to_text(df: pd.DataFrame) -> pd.DataFrame:
    """Convert boolean-like columns to 'TRUE'/'FALSE' strings so FALSE is visually obvious."""
    if df is None or df.empty:
        return df
    out = df.copy()
    for col in out.columns:
        # Pure boolean dtype
        if out[col].dtype == bool:
            out[col] = out[col].map(lambda x: "TRUE" if x else "FALSE")
            continue
        # Object columns that contain literal True/False values mixed with other stuff
        if out[col].dtype == object and out[col].isin([True, False]).any():
            out[col] = out[col].map(lambda x: "TRUE" if x is True else ("FALSE" if x is False else x))
    return out

def autosize_and_filter(writer, sheet_name: str, df: pd.DataFrame):
    """Autosize columns (up to 80 chars) and add an autofilter on the header row."""
    ws = writer.sheets[sheet_name]
    if df is not None and not df.empty:
        for i, col in enumerate(df.columns):
            values = df[col].astype(str).head(1000)
            max_len = max([len(str(col))] + [len(v) for v in values]) if not values.empty else len(col)
            ws.set_column(i, i, min(max_len + 2, 80))
        ws.autofilter(0, 0, max(0, len(df)), max(0, len(df.columns) - 1))

def build_frames_from_json(data: dict) -> dict:
    """Create all DataFrames (sheet -> DataFrame) from the JSON structure you described."""
    frames = {}

    # 1) Summary (key/value)
    summary_rows = []

    def add_dict(prefix, d):
        if isinstance(d, dict):
            for k, v in d.items():
                summary_rows.append((f"{prefix}.{k}", v))

    add_dict("tenant", data.get("tenant", {}))
    add_dict("latestBatch", data.get("latestBatch", {}))
    add_dict("lastSuccessfullBatch", data.get("lastSuccessfullBatch", {}))
    add_dict("currentBulkRosterStats", data.get("currentBulkRosterStats", {}))
    add_dict("activeUsers", data.get("activeUsers", {}))

    for field in [
        "successfullUsersCount", "duplicateSPRecordsCount", "idsDeactivationsCount",
        "hcp1DeactivationsCount", "hcp2DeactivationsCount", "hcp1MissingUsersCount",
        "inconsistantUsersCount", "newLookupCount", "newIdsEntriesCount", "hcp2BadUserIdsCount"
    ]:
        summary_rows.append((field, data.get(field)))
    frames["Summary"] = pd.DataFrame(summary_rows, columns=["metric", "value"])

    # 2) Duplicate SP Records (explode nested users)
    dup_rows = []
    for rec in data.get("duplicateSPRecords", []):
        username = rec.get("username")
        for u in rec.get("users", []):
            row = {"username": username}
            if isinstance(u, dict):
                row.update(u)
            dup_rows.append(row)
    frames["DuplicateSP"] = pd.DataFrame(dup_rows)

    # 3) HCP2 Deactivations
    frames["HCP2_Deactivations"] = pd.DataFrame(data.get("hcp2Deactivations", []))

    # 4) HCP1 Missing Users
    frames["HCP1_Missing"] = pd.DataFrame(data.get("hcp1MissingUsers", []))

    # 5) Inconsistent Users
    inc_rows = []
    for rec in data.get("inconsistantUsers", []):
        base = {
            "username": rec.get("username"),
            "deactivateIds": rec.get("deactivateIds"),
            "deactivateHcp2": rec.get("deactivateHcp2"),
            "deactivateHcp1": rec.get("deactivateHcp1"),
        }
        hcp2 = rec.get("hcp2", {})
        hcp2_prefixed = {f"hcp2.{k}": v for k, v in hcp2.items()} if isinstance(hcp2, dict) else {}

        stg_list = rec.get("stagingDb", [])
        if stg_list:
            for stg in stg_list:
                row = dict(base)
                row.update(hcp2_prefixed)
                row.update({f"stagingDb.{k}": v for k, v in (stg.items() if isinstance(stg, dict) else [])})
                inc_rows.append(row)
        else:
            row = dict(base)
            row.update(hcp2_prefixed)
            inc_rows.append(row)
    frames["InconsistentUsers"] = pd.DataFrame(inc_rows)

    # 6) New Lookups
    frames["NewLookups"] = pd.DataFrame(data.get("newLookups", []))

    # 7) Optional/empty sections
    frames["IDS_Deactivations"] = pd.DataFrame(data.get("idsDeactivations", []))
    frames["HCP1_Deactivations"] = pd.DataFrame(data.get("hcp1Deactivations", []))
    frames["HCP2_BadUserIds"] = pd.DataFrame(data.get("hcp2BadUserIds", []))

    return frames

def json_to_excel(json_path: Path, excel_path: Path, booleans_as_text: bool = BOOLEANS_AS_TEXT):
    """Convert one JSON report file to a formatted Excel workbook."""
    with open(json_path, "r", encoding="utf-8") as f:
        data = json.load(f)

    frames = build_frames_from_json(data)
    excel_path.parent.mkdir(parents=True, exist_ok=True)

    with pd.ExcelWriter(excel_path, engine="xlsxwriter") as writer:
        for sheet, df in frames.items():
            out_df = booleans_to_text(df) if booleans_as_text else df
            sname = sheet[:31]  # Excel sheet name limit
            out_df.to_excel(writer, sheet_name=sname, index=False)
            autosize_and_filter(writer, sname, out_df)

def iter_json_files(root: Path):
    """Yield all *.json (case-insensitive) files under root, recursively."""
    for p in root.rglob("*"):
        if p.is_file() and p.suffix.lower() == ".json":
            yield p

def excel_name_for_json(json_path: Path) -> str:
    """
    Prefer 'Rostering_Report_<8digits>.xlsx' if an 8-digit block exists in the filename,
    else '<stem>.xlsx'.
    """
    m = re.search(r"(\d{8})", json_path.name)
    if m:
        val = m.group(1)
        return f"Rostering_Report_{val}.xlsx"
    return f"{json_path.stem}.xlsx"

def unique_path(base_path: Path) -> Path:
    """Append _1, _2, ... if a file already exists to avoid overwriting."""
    if not base_path.exists():
        return base_path
    i = 1
    while True:
        candidate = base_path.with_name(f"{base_path.stem}_{i}{base_path.suffix}")
        if not candidate.exists():
            return candidate
        i += 1

# ---------- Run (works in Jupyter) ----------
ROOT = Path(".").resolve()
OUTPUT_DIR = ROOT / OUTPUT_SUBFOLDER
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

total = ok = errors = 0
print(f"Scanning for JSON files under: {ROOT}")
print(f"Output Excel folder: {OUTPUT_DIR}\n")

for jpath in iter_json_files(ROOT):
    # Safety: skip outputs folder
    if OUTPUT_DIR in jpath.parents:
        continue
    total += 1
    try:
        xlsx_name = excel_name_for_json(jpath)
        target = unique_path(OUTPUT_DIR / xlsx_name)
        print(f"[{total}] Converting: {jpath} -> {target.name}")
        json_to_excel(jpath, target, booleans_as_text=BOOLEANS_AS_TEXT)
        ok += 1
    except Exception as e:
        errors += 1
        print(f"  ✖ Failed for {jpath}: {e}")

print("\n---------- Summary ----------")
print(f"Found:   {total} JSON files")
print(f"Success: {ok}")
print(f"Errors:  {errors}")
print(f"Excel files written to: {OUTPUT_DIR}")
