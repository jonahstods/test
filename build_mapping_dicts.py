"""
Builds the triage mapping dictionaries (raw loss run header -> triage template field label) from the archive of
completed triage forms and their loss runs.

Replaces create_mapping_dicts_v2.py (WC / TTD / PTR) and create_mapping_dict_liab.py (LIAB) with a single pass that:
  * finds the field table on each triage sheet by its headers (any row / column), so layout shifts between template
    versions don't matter, and reads the 'Mapping Method' and instruction columns wherever they are
  * recognises triage sheets and loss run sheets by name ignoring case / spaces / underscores
    ("WC Loss Run" = "WC_Loss_Run", "Liability Loss Run - ALGLPL " = "LIAB_Loss_Run", ...)
  * finds the loss run header row (title rows above the headers are fine)
  * accepts column letters written as "c", " C ", "Col C", 3 or a typed header name; skips "A & B" style combined columns
  * translates the triage labels to the CURRENT template labels (the canonical names the automation uses) by exact,
    alias (LABEL_ALIASES below), same-wording-outside-brackets
    or close fuzzy match
  * resolves conflicts across clients by majority vote instead of letting the last folder win (with --existing, the
    current dictionaries are merged in: existing entries are kept unchanged and count as one vote each)
  * reads only the first rows of each sheet in read-only mode, opens each workbook once, and processes client folders
    in parallel
  * writes an Excel report of every row used or skipped and why, plus conflicts and labels it could not place

Usage (Windows example):
    python build_mapping_dicts.py "W:\\TPA Triage Archive" --template Consultant_Triage_Template_New.xlsx --out mapping_out
    python build_mapping_dicts.py "W:\\TPA Triage Archive" --tpa Zurich --tpa CorVel --existing .   # merge with current dicts
"""
import argparse
import csv
import difflib
import json
import os
import posixpath
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter, defaultdict
from concurrent.futures import ProcessPoolExecutor

import openpyxl
import pandas as pd

# ----------------------------------------------------------------------------------------------------------------------
# Configuration
# ----------------------------------------------------------------------------------------------------------------------

# Data sets. 'ptr' is one dictionary shared by the WC and LIAB payment transaction sheets (as in the automation notebook)
DATASETS = ("wc", "liab", "ttd", "wc_ptr", "liab_ptr")
DICT_GROUP = {"wc": "wc", "liab": "liab", "ttd": "ttd", "wc_ptr": "ptr", "liab_ptr": "ptr"}

# Output file names (the names the automation notebook reads). WC is also written per TPA as <TPA>_Mapping_Dict.json
OUTPUT_FILES = {
    "wc": "All_TPA_Mapping_Dict.json",
    "liab": "Master_Mapping_Dict_LIAB.json",
    "ttd": "TTD_master_dict.json",
    "ptr": "PTR_master_dict.json",
}
PER_TPA_WC_FILE = "{tpa}_Mapping_Dict.json"
REPORT_FILE = "Mapping_Dict_Build_Report.xlsx"

# Current template sheet for each data set (matched ignoring case / punctuation)
TEMPLATE_SHEETS = {
    "wc": "WC Loss Run",
    "liab": "Liability Loss Run - ALGLPL ",
    "ttd": "WC TTD Report",
    "wc_ptr": "WC Payment Transaction Report",
    "liab_ptr": "Liability Payment Trans Report",
}

# Older triage labels -> current template labels, where the wording changed too much for an exact match.
# Add to this after reviewing the 'Unknown labels' sheet of the report. Keys are matched ignoring case / punctuation.
LABEL_ALIASES = {
    "wc": {
        "Occupation": "Hierarchy Level 3 - Occupation",
    },
    "liab": {
        "Coverage (AL/GL/PL)": "Major coverage code (AL/GL)",
        "Detailed Claim Type / Minor Coverage": "Minor coverage code (comp/collision vs. 3rd party, etc)",
        "Claim Status (open/closed)": "Claim status (open/closed/re-open)",
        "Date Claim Reported": "Date claim reported to TPA",
        "Net Total Incurred": "Total incurred (net, preferred)",
        "Loss Description": "Loss description (loss narrative)",
        "Cause Description": "Cause / type description",
    },
    # The shared PTR dictionary uses the WC PTR wording; the notebook renames it for the LIAB PTR sheet
    "liab_ptr": {
        "Payment Category (BI, PD, indexing, defense, surveillance, etc)": "Payment Category (Indemnity / Medical / Expense)",
    },
}

FUZZY_THRESHOLD = 0.90     # minimum similarity (0-1) for a fuzzy label match; set to 1.0 to turn fuzzy matching off
TRIAGE_MAX_ROWS = 400      # rows read from each triage sheet
LOSS_RUN_SCAN_ROWS = 25    # rows scanned to find a loss run's header row
SKIP_MAPPING_METHODS = {"UNMAPPED"}

DATA_EXTENSIONS = (".xlsx", ".xlsm", ".xls", ".csv")
# Instruction text that doesn't count as an instruction
EMPTY_INSTRUCTIONS = {"", "-", "--", ".", "na", "n/a", "none", "no", "nothing"}
# Column-letter cell values that mean "not provided" (and must never be read as columns NA, NO, YES, ...)
EMPTY_COLUMN_REFS = {"", "-", "--", ".", "na", "n/a", "n.a.", "none", "no", "yes", "y", "n", "tbd", "all", "nan",
                     "not provided", "not available", "not applicable", "missing", "unavailable", "blank", "null"}


# ----------------------------------------------------------------------------------------------------------------------
# Small helpers
# ----------------------------------------------------------------------------------------------------------------------

def norm(value) -> str:
    """Lowercase letters and digits only, for comparisons that ignore case, spacing and punctuation."""
    return re.sub(r"[^a-z0-9]", "", str(value).lower()) if value is not None else ""


def clean_text(value) -> str:
    """Cell value as a single-line, trimmed string ('' for empty)."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return re.sub(r"\s+", " ", str(value)).strip()


def is_texty(value) -> bool:
    """True for a non-empty cell that looks like a header (not a number or date)."""
    if value is None or isinstance(value, (int, float)) or hasattr(value, "year"):
        return False
    text = clean_text(value)
    return bool(text) and not re.fullmatch(r"[-+$]?[\d,]*\.?\d+%?", text)


def column_to_number(letters: str) -> int:
    number = 0
    for char in letters.upper():
        number = number * 26 + (ord(char) - ord("A") + 1)
    return number


def number_to_column(number: int) -> str:
    letters = ""
    while number:
        number, rem = divmod(number - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


def parse_column_ref(value):
    """
    Interprets a triage 'Column Letter' cell. Returns one of:
      None                      nothing provided
      ("index", n)              1-based column number
      ("multi", "A & B")        several columns combined - not usable as a 1:1 alias
      ("header", "Claim No")    a header name typed instead of a letter
    """
    if value is None:
        return None
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return ("index", int(value)) if float(value).is_integer() and 0 < value <= 16384 else None
    text = clean_text(value)
    if text.lower() in EMPTY_COLUMN_REFS:
        return None
    text = re.sub(r"^(column|col\.?)\s*[:#-]?\s*", "", text, flags=re.I).strip()
    if re.fullmatch(r"[A-Za-z]{1,3}", text) and column_to_number(text) <= 16384 and text.lower() not in EMPTY_COLUMN_REFS:
        return ("index", column_to_number(text))
    if re.fullmatch(r"\d{1,5}", text) and 0 < int(text) <= 16384:
        return ("index", int(text))
    if re.fullmatch(r"[A-Za-z]{1,3}((\s*[,&/+;]\s*|\s+and\s+|\s*-\s*|\s+)[A-Za-z]{1,3})+", text, flags=re.I):
        return ("multi", text)
    return ("header", text)


def classify_sheet(name):
    """Data set a sheet (or file) name refers to: wc, liab, ttd, wc_ptr, liab_ptr, or the generic 'lossrun' / 'ptr'."""
    n = norm(name)
    liab = any(k in n for k in ("liab", "algl", "glal", "autoliab", "generalliab"))
    wc = n.startswith("wc") or any(k in n for k in ("wcloss", "wcptr", "wcpayment", "workers", "workcomp"))
    if "ttd" in n or "temporarytotal" in n:
        return "ttd"
    if "ptr" in n or "payment" in n or "transaction" in n:
        return "liab_ptr" if liab else "wc_ptr" if wc else "ptr"
    if "lossrun" in n or "losses" in n or "claimslist" in n or "claimlist" in n:
        return "liab" if liab else "wc" if wc else "lossrun"
    return None


# ----------------------------------------------------------------------------------------------------------------------
# Workbook reading (each workbook opened once, read-only, first rows only)
# ----------------------------------------------------------------------------------------------------------------------

# openpyxl's read-only mode scans a whole sheet to size it when the file has no <dimension> tag (common in system
# exports), which makes even listing sheet names slow on large loss runs. The streaming reader below pulls just the
# sheet list and the first rows from the xlsx XML; anything it can't handle falls back to openpyxl.
_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_REL_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"


def _xlsx_sheet_paths(zf):
    """{sheet name: path of its XML part} in workbook order."""
    workbook = ET.fromstring(zf.read("xl/workbook.xml"))
    rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    targets = {rel.get("Id"): rel.get("Target") for rel in rels}
    paths = {}
    for sheet in workbook.iter(_NS + "sheet"):
        target = targets[sheet.get(_REL_ID)]
        paths[sheet.get("name")] = target.lstrip("/") if target.startswith("/") else posixpath.normpath("xl/" + target)
    return paths


def _xlsx_first_rows(zf, sheet_path, max_rows):
    """First max_rows rows of a sheet as tuples of cached cell values, resolving only the shared strings used."""
    raw, needed = [], set()
    with zf.open(sheet_path) as handle:
        for _, el in ET.iterparse(handle, events=("end",)):
            if el.tag != _NS + "row":
                continue
            r = int(el.get("r", len(raw) + 1))
            if r > max_rows:
                break
            cells = {}
            for i, c in enumerate(el.iter(_NS + "c"), start=1):
                ref = re.match(r"[A-Z]+", c.get("r", ""))
                col = column_to_number(ref.group()) if ref else i
                kind = c.get("t")
                if kind == "inlineStr":
                    kind, value = "str", "".join(t.text or "" for t in c.iter(_NS + "t"))
                else:
                    v = c.find(_NS + "v")
                    value = v.text if v is not None else None
                if value is None:
                    continue
                if kind == "s":
                    needed.add(int(value))
                cells[col] = (kind, value)
            raw.append((r, cells))
            el.clear()
    strings = {}
    if needed and "xl/sharedStrings.xml" in zf.namelist():
        with zf.open("xl/sharedStrings.xml") as handle:
            idx, top = 0, max(needed)
            for _, el in ET.iterparse(handle, events=("end",)):
                if el.tag == _NS + "si":
                    if idx in needed:   # skip phonetic (rPh) runs
                        strings[idx] = "".join(t.text or "" for t in el.iter(_NS + "t")
                                               if t not in {x for rph in el.iter(_NS + "rPh") for x in rph})
                    idx += 1
                    el.clear()
                    if idx > top:
                        break

    def convert(kind, value):
        if kind == "s":
            return strings.get(int(value))
        if kind == "b":
            return value == "1"
        if kind in ("str", "e"):
            return value
        number = float(value)
        return int(number) if number.is_integer() else number

    rows = [()] * (max((r for r, _ in raw), default=0))
    for r, cells in raw:
        width = max(cells, default=0)
        rows[r - 1] = tuple(convert(*cells[c]) if c in cells else None for c in range(1, width + 1))
    return rows


def read_workbook_rows(path, max_rows, sheets=None):
    """Returns {sheet_name: [row tuples]} for the requested sheets (all sheets when None). Supports xlsx/xlsm/xls/csv."""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        with open(path, newline="", encoding="utf-8-sig", errors="replace") as handle:
            rows = [tuple(r) for _, r in zip(range(max_rows), csv.reader(handle))]
        return {os.path.splitext(os.path.basename(path))[0]: rows}
    if ext == ".xls":
        frames = pd.read_excel(path, sheet_name=sheets if sheets else None, header=None, nrows=max_rows)
        return {name: [tuple(None if pd.isna(v) else v for v in row) for row in df.itertuples(index=False)]
                for name, df in frames.items()}
    try:
        with zipfile.ZipFile(path) as zf:
            paths = _xlsx_sheet_paths(zf)
            return {name: _xlsx_first_rows(zf, paths[name], max_rows) for name in (sheets or list(paths))}
    except Exception:
        pass
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        return {name: [tuple(row) for row in wb[name].iter_rows(min_row=1, max_row=max_rows, values_only=True)]
                for name in (sheets if sheets is not None else wb.sheetnames)}
    finally:
        wb.close()


def list_sheets(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        return [os.path.splitext(os.path.basename(path))[0]]
    if ext == ".xls":
        with pd.ExcelFile(path) as xl:
            return list(xl.sheet_names)
    try:
        with zipfile.ZipFile(path) as zf:
            return list(_xlsx_sheet_paths(zf))
    except Exception:
        wb = openpyxl.load_workbook(path, read_only=True)
        try:
            return list(wb.sheetnames)
        finally:
            wb.close()


# ----------------------------------------------------------------------------------------------------------------------
# Triage sheets
# ----------------------------------------------------------------------------------------------------------------------

def find_field_table(rows):
    """
    Locates the field table on a triage sheet: the header row containing 'Column Letter'. Returns a dict of column
    positions (0-based) or None: header_row, label, column, method, instructions (list), header_label (text).
    """
    for r, row in enumerate(rows):
        cells = [norm(v) for v in row]
        col_idx = next((i for i, c in enumerate(cells) if c in ("columnletter", "columnletters", "colletter", "column")
                        or (c.startswith("column") and "letter" in c)), None)
        if col_idx is None:
            continue
        label_idx = next((i for i, c in enumerate(cells) if "fieldname" in c), None)
        if label_idx is None:
            label_idx = next((i for i in range(col_idx - 1, -1, -1) if cells[i]), None)
        if label_idx is None:
            continue
        instructions = [i for i, c in enumerate(cells)
                        if i not in (label_idx, col_idx)
                        and ("instruction" in c
                             or ("comment" in c and not any(k in c for k in ("laser", "analytical", "quer"))))]
        method_idx = next((i for i, c in enumerate(cells) if "mappingmethod" in c), None)
        return {"header_row": r, "label": label_idx, "column": col_idx, "method": method_idx,
                "instructions": instructions, "header_label": clean_text(row[label_idx])}
    return None


def cell(row, idx):
    return row[idx] if idx is not None and idx < len(row) else None


def read_triage_entries(rows, table):
    """Field rows of a triage sheet: [{row, label, ref, method, instruction}] for every row with a label."""
    entries = []
    for r in range(table["header_row"] + 1, len(rows)):
        row = rows[r]
        label = clean_text(cell(row, table["label"]))
        if not label:
            continue
        instruction = " | ".join(t for t in (clean_text(cell(row, i)) for i in table["instructions"])
                                 if t.lower() not in EMPTY_INSTRUCTIONS)
        entries.append({"row": r + 1, "label": label, "ref": cell(row, table["column"]),
                        "method": clean_text(cell(row, table["method"])).upper(), "instruction": instruction})
    return entries


def triage_dataset(sheet_name, table):
    """Data set of a triage sheet, from its name, refined by the field table's header ('Field Name - TTD Report')."""
    kind = classify_sheet(sheet_name)
    header_kind = classify_sheet(table["header_label"]) if table else None
    if kind in (None, "lossrun", "ptr") and header_kind not in (None, "lossrun", "ptr"):
        kind = header_kind
    if kind == "lossrun":
        kind = "wc"     # an unlabeled loss run triage sheet is WC (as the old scripts assumed)
    elif kind == "ptr":
        kind = "wc_ptr"
    return kind


# ----------------------------------------------------------------------------------------------------------------------
# Template labels (canonical names)
# ----------------------------------------------------------------------------------------------------------------------

def is_target_label(label) -> bool:
    """Mirrors read_template_fields in the automation: hierarchy fields other than Occupation are not mapped."""
    low = str(label).strip().lower()
    return not (low.startswith("hierarchy") and "occupation" not in low)


def load_canonical_labels(template_path):
    """{dataset: {norm(label): label}} from the current triage template; the PTR group shares one label set."""
    sheets = list_sheets(template_path)
    rows_by_sheet = read_workbook_rows(template_path, TRIAGE_MAX_ROWS)
    canon = {}
    for dataset, target in TEMPLATE_SHEETS.items():
        sheet = next((s for s in sheets if norm(s) == norm(target)), None)
        if sheet is None:
            print(f"WARNING: template sheet '{target}' not found in {template_path}; {dataset} labels kept as written")
            continue
        rows = rows_by_sheet[sheet]
        table = find_field_table(rows)
        labels = {}
        for entry in read_triage_entries(rows, table):
            if not is_target_label(entry["label"]):
                continue
            label = LABEL_ALIASES.get(dataset, {}).get(entry["label"], entry["label"])
            labels[norm(label)] = label
        canon[dataset] = labels
    if "wc_ptr" in canon or "liab_ptr" in canon:   # the PTR dictionary accepts fields from either PTR sheet
        shared = {**canon.get("liab_ptr", {}), **canon.get("wc_ptr", {})}
        canon["wc_ptr"] = canon["liab_ptr"] = shared
    return canon


def base_norm(label) -> str:
    """norm() with bracketed qualifiers removed: 'TTD Indicator (if included in the WC loss run)' -> 'ttdindicator'."""
    return norm(re.sub(r"\([^)]*\)", "", str(label)))


def build_label_resolver(canon):
    aliases = {ds: {norm(k): v for k, v in table.items()} for ds, table in LABEL_ALIASES.items()}
    by_base = {}
    for ds, labels in canon.items():
        groups = defaultdict(list)
        for n in labels:
            groups[base_norm(labels[n])].append(n)
        by_base[ds] = {b: ns[0] for b, ns in groups.items() if len(ns) == 1 and b}   # only unambiguous bases
    cache = {}

    def resolve(dataset, label):
        """Returns (canonical label or None, how): exact / alias / base / fuzzy / hierarchy / unknown / no-template."""
        key = (dataset, label)
        if key in cache:
            return cache[key]
        n = norm(label)
        if not is_target_label(label):
            result = (None, "hierarchy")
        elif dataset not in canon:
            result = (label, "no-template")
        elif n in canon[dataset]:
            result = (canon[dataset][n], "exact")
        elif n in aliases.get(dataset, {}) and norm(aliases[dataset][n]) in canon[dataset]:
            result = (canon[dataset][norm(aliases[dataset][n])], "alias")
        elif base_norm(label) in by_base[dataset]:
            result = (canon[dataset][by_base[dataset][base_norm(label)]], "base")
        else:
            scored = sorted(((difflib.SequenceMatcher(None, n, c).ratio(), c) for c in canon[dataset]), reverse=True)
            best = scored[0] if scored else (0, None)
            runner_up = scored[1][0] if len(scored) > 1 else 0
            if best[0] >= FUZZY_THRESHOLD and best[0] - runner_up >= 0.03:
                result = (canon[dataset][best[1]], "fuzzy")
            else:
                result = (None, "unknown")
        cache[key] = result
        return result

    return resolve


# ----------------------------------------------------------------------------------------------------------------------
# Loss run sheets
# ----------------------------------------------------------------------------------------------------------------------

def find_header_row(rows, refs):
    """
    Index of the header row among the first rows of a loss run. Prefers the row where the most of the triage's
    referenced columns hold header-like text; otherwise the first row nearly as full of text as the fullest row.
    """
    if not rows:
        return None
    if refs:
        scores = [sum(1 for i in refs if i - 1 < len(row) and is_texty(row[i - 1])) for row in rows]
        if max(scores) > 0:
            return scores.index(max(scores))
    counts = [sum(1 for v in row if is_texty(v)) for row in rows]
    if max(counts) == 0:
        return None
    return next(i for i, c in enumerate(counts) if c >= 0.8 * max(counts))


def discover_sources(data_files):
    """{dataset or generic kind: [(priority, path, sheet)]} for the sheets in a client's data files."""
    sources = defaultdict(list)
    issues = []
    for path in data_files:
        try:
            sheets = list_sheets(path)
        except Exception as exc:
            issues.append(f"Could not open {os.path.basename(path)}: {exc}")
            continue
        file_kind = classify_sheet(os.path.basename(path))
        for sheet in sheets:
            kind = classify_sheet(sheet)
            if kind is None and len(sheets) == 1:
                kind = file_kind           # single-sheet file named e.g. Client_TTD.xlsx with sheet 'Sheet1'
            if kind is None:
                continue
            # a dedicated file (e.g. Client_TTD.xlsx) beats a sheet inside a loss run workbook
            priority = 0 if file_kind == kind or len(sheets) == 1 else 1
            sources[kind].append((priority, path, sheet))
    return sources, issues


GENERIC_KIND = {"wc": "lossrun", "liab": "lossrun", "wc_ptr": "ptr", "liab_ptr": "ptr"}


def pick_source(dataset, sources, filled):
    """
    Chooses the loss run sheet for a data set. A sheet labeled for the data set wins; otherwise an unlabeled loss run /
    PTR sheet is used when no other filled triage sheet of the same family could also claim it.
    """
    candidates = sources.get(dataset, [])
    generic = GENERIC_KIND.get(dataset)
    if not candidates and generic and sources.get(generic):
        rivals = [d for d in filled if d != dataset and GENERIC_KIND.get(d) == generic and not sources.get(d)]
        if rivals:
            return None, f"the unlabeled {generic} sheet could belong to {dataset} or {rivals[0]}; label the file/sheet WC or LIAB"
        candidates = sources[generic]
    if not candidates:
        return None, "no matching loss run file/sheet found"
    return min(candidates, key=lambda c: c[0]), None


# ----------------------------------------------------------------------------------------------------------------------
# One client folder
# ----------------------------------------------------------------------------------------------------------------------

def process_client(job):
    """Processes one client folder. Returns (records, folder_summary). Runs in a worker process."""
    tpa, folder, triage_files, data_files, canon = job
    resolve = build_label_resolver(canon)
    records, issues = [], []
    sources, source_issues = discover_sources(data_files)
    issues.extend(source_issues)
    sheet_cache = {}

    for triage_path in triage_files:
        base = {"tpa": tpa, "folder": folder, "triage_file": os.path.basename(triage_path)}
        try:
            triage_rows = read_workbook_rows(triage_path, TRIAGE_MAX_ROWS)
        except Exception as exc:
            issues.append(f"Could not read triage {os.path.basename(triage_path)}: {exc}")
            continue

        # Field tables per data set (if two sheets claim the same data set, keep the one with more column refs)
        tables = {}
        for sheet, rows in triage_rows.items():
            table = find_field_table(rows)
            if table is None:
                continue
            dataset = triage_dataset(sheet, table)
            if dataset is None:
                continue
            entries = read_triage_entries(rows, table)
            n_refs = sum(1 for e in entries if parse_column_ref(e["ref"]))
            if dataset in tables:
                issues.append(f"Two triage sheets for {dataset}: '{tables[dataset][0]}' and '{sheet}' - using the fuller one")
                if n_refs <= tables[dataset][2]:
                    continue
            tables[dataset] = (sheet, entries, n_refs)
        filled = [d for d, (_, _, n) in tables.items() if n > 0]

        for dataset in filled:
            sheet, entries, _ = tables[dataset]
            source, problem = pick_source(dataset, sources, filled)
            if source is None:
                issues.append(f"{dataset}: triage sheet '{sheet}' has column letters but {problem}")
                continue
            _, src_path, src_sheet = source
            parsed = [(e, parse_column_ref(e["ref"])) for e in entries]
            refs = {p[1] for _, p in parsed if p and p[0] == "index"}
            if (src_path, src_sheet) not in sheet_cache:
                try:
                    sheet_cache[(src_path, src_sheet)] = read_workbook_rows(src_path, LOSS_RUN_SCAN_ROWS, [src_sheet])[src_sheet]
                except Exception as exc:
                    sheet_cache[(src_path, src_sheet)] = exc
            rows = sheet_cache[(src_path, src_sheet)]
            if isinstance(rows, Exception):
                issues.append(f"{dataset}: could not read {os.path.basename(src_path)} [{src_sheet}]: {rows}")
                continue
            header_idx = find_header_row(rows, refs)
            if header_idx is None:
                issues.append(f"{dataset}: no header row found in {os.path.basename(src_path)} [{src_sheet}]")
                continue
            header = [clean_text(v) for v in rows[header_idx]]
            by_norm_header = {}
            for i, h in enumerate(header):
                if h:
                    by_norm_header.setdefault(norm(h), i + 1)

            for entry, ref in parsed:
                if ref is None:
                    continue
                canonical, how = resolve(dataset, entry["label"])
                rec = {**base, "triage_sheet": sheet, "triage_row": entry["row"], "dataset": dataset,
                       "triage_label": entry["label"], "canonical_label": canonical, "label_match": how,
                       "column_ref": clean_text(entry["ref"]), "mapping_method": entry["method"],
                       "instruction": entry["instruction"], "source_file": os.path.basename(src_path),
                       "source_sheet": src_sheet, "header_row": header_idx + 1, "raw_header": None,
                       "status": "skipped", "reason": ""}
                col = None
                if ref[0] == "index":
                    col = ref[1]
                elif ref[0] == "header":
                    col = by_norm_header.get(norm(ref[1]))
                    if col is None:
                        rec["reason"] = "column cell holds text that is not a column letter or a header in the loss run"
                else:
                    rec["reason"] = "several columns combined - not a 1:1 alias"
                if col is not None:
                    rec["column_ref"] = f"{rec['column_ref']} -> {number_to_column(col)}" if ref[0] != "index" else number_to_column(col)
                    raw = header[col - 1] if col - 1 < len(header) else ""
                    rec["raw_header"] = raw or None
                    if not raw:
                        rec["reason"] = f"column {number_to_column(col)} is empty in the loss run header row"
                    elif raw.lower().startswith("unnamed") or not is_texty(raw):
                        rec["reason"] = f"loss run header '{raw}' does not look like a field name"
                    elif entry["instruction"]:
                        rec["reason"] = "has instructions (field needs a transformation)"
                    elif entry["method"] in SKIP_MAPPING_METHODS:
                        rec["reason"] = f"mapping method {entry['method']}"
                    elif canonical is None:
                        rec["reason"] = ("hierarchy field (not mapped by the automation)" if how == "hierarchy"
                                         else "triage label not on the current template - add to LABEL_ALIASES")
                    else:
                        rec["status"], rec["reason"] = "used", ""
                records.append(rec)

    summary = {"tpa": tpa, "folder": folder,
               "triage_files": "; ".join(os.path.basename(p) for p in triage_files),
               "data_files": "; ".join(os.path.basename(p) for p in data_files),
               "used": sum(r["status"] == "used" for r in records),
               "skipped": sum(r["status"] != "used" for r in records),
               "issues": " | ".join(issues)}
    return records, summary


# ----------------------------------------------------------------------------------------------------------------------
# Folder discovery
# ----------------------------------------------------------------------------------------------------------------------

def is_triage_file(name) -> bool:
    return "triage" in name.lower()


def find_client_jobs(archive_root, tpa_dirs):
    """
    A client is a folder holding a triage file. Its data files are the loss run workbooks in that folder and in any
    subfolders that don't hold a triage file of their own.
    """
    jobs = []
    for tpa_dir in tpa_dirs:
        tpa_path = os.path.join(archive_root, tpa_dir)
        tpa = os.path.basename(os.path.normpath(tpa_dir))
        if not os.path.isdir(tpa_path):
            print(f"WARNING: TPA folder not found: {tpa_path}")
            continue
        files_by_dir = {}
        for root, _, files in os.walk(tpa_path):
            files_by_dir[root] = [f for f in files
                                  if f.lower().endswith(DATA_EXTENSIONS) and not f.startswith(("~$", "."))]
        client_dirs = [d for d, files in files_by_dir.items() if any(is_triage_file(f) for f in files)]
        for client in client_dirs:
            triage, data = [], []
            for d, files in files_by_dir.items():
                inside = d == client or d.startswith(os.path.join(client, ""))
                if not inside or (d != client and d in client_dirs):
                    continue
                for f in files:
                    (triage if is_triage_file(f) and d == client else data).append(os.path.join(d, f))
            triage = [p for p in triage if not p.lower().endswith(".csv")]
            data = [p for p in data if not is_triage_file(os.path.basename(p))]
            jobs.append((tpa, os.path.relpath(client, archive_root), sorted(triage), sorted(data)))
        orphans = [d for d, files in files_by_dir.items() if files and d not in client_dirs
                   and not any(d.startswith(os.path.join(c, "")) for c in client_dirs)]
        for d in orphans:
            print(f"NOTE: no triage file in {os.path.relpath(d, archive_root)} - skipped")
    return jobs


# ----------------------------------------------------------------------------------------------------------------------
# Aggregation and output
# ----------------------------------------------------------------------------------------------------------------------

def aggregate(records, existing):
    """
    Votes across every 'used' record. Returns ({group: {alias: canonical}}, conflict rows).
    Headers that differ only in case / spacing / punctuation share one vote and get the same canonical name, but every
    spelling seen is written as its own key (the automation's fuzzy matcher does best with exact spellings).
    With --existing, every existing entry counts as one vote and is written back unchanged; the vote decides the value
    of new spellings only (ties go to the existing value, then alphabetically). Disagreements are listed as conflicts.
    """
    votes = defaultdict(lambda: defaultdict(Counter))       # group -> norm header -> canonical -> votes
    spellings = defaultdict(lambda: defaultdict(set))       # group -> norm header -> spellings
    prior = defaultdict(lambda: defaultdict(Counter))        # group -> norm header -> existing canonicals
    for group, entries in existing.items():
        for alias, canonical in entries.items():
            key = norm(alias)
            prior[group][key][canonical] += 1
            votes[group][key][canonical] += 1
    for rec in records:
        if rec["status"] != "used":
            continue
        group = DICT_GROUP[rec["dataset"]]
        key = norm(rec["raw_header"])
        votes[group][key][rec["canonical_label"]] += 1
        spellings[group][key].add(rec["raw_header"])

    result, conflicts = {}, []
    for group, by_key in votes.items():
        out = dict(existing.get(group, {}))
        for key, counter in by_key.items():
            ranked = sorted(counter.items(), key=lambda kv: (-kv[1], -prior[group][key][kv[0]], kv[0]))
            winner = ranked[0][0]
            for alias in spellings[group][key]:
                out.setdefault(alias, winner)
            if len(ranked) > 1:
                names = sorted(spellings[group][key] | {a for a in existing.get(group, {}) if norm(a) == key})
                conflicts.append({"dictionary": group, "raw_header": " / ".join(repr(a) for a in names),
                                  "chosen": winner, "votes": "; ".join(f"{c} ({n})" for c, n in ranked),
                                  "existing_entry": "; ".join(f"{a!r}: {existing[group][a]}" for a in names
                                                              if a in existing.get(group, {}))})
        result[group] = dict(sorted(out.items(), key=lambda kv: (kv[1].lower(), kv[0].lower())))
    return result, conflicts


def write_json(data, path):
    with open(path, "w", encoding="utf-8") as handle:
        json.dump(data, handle, indent=4, ensure_ascii=False)


def load_existing(existing_dir):
    existing = {}
    for group, name in OUTPUT_FILES.items():
        path = os.path.join(existing_dir, name)
        if os.path.exists(path):
            with open(path, encoding="utf-8") as handle:
                existing[group] = json.load(handle)
            print(f"Merging with existing {name} ({len(existing[group])} entries)")
    return existing


def write_report(path, records, summaries, conflicts):
    columns = ["tpa", "folder", "triage_file", "triage_sheet", "triage_row", "dataset", "triage_label",
               "canonical_label", "label_match", "column_ref", "source_file", "source_sheet", "header_row",
               "raw_header", "mapping_method", "instruction", "status", "reason"]
    df = pd.DataFrame(records, columns=columns)
    unknown = (df[df["label_match"].isin(["unknown", "fuzzy"])]
               .groupby(["dataset", "triage_label", "label_match", "canonical_label"], dropna=False)
               .size().reset_index(name="rows").sort_values(["dataset", "rows"], ascending=[True, False]))
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        pd.DataFrame(summaries).to_excel(writer, sheet_name="Folders", index=False)
        df.to_excel(writer, sheet_name="Rows", index=False)
        pd.DataFrame(conflicts, columns=["dictionary", "raw_header", "chosen", "votes", "existing_entry"]) \
            .to_excel(writer, sheet_name="Conflicts", index=False)
        unknown.to_excel(writer, sheet_name="Unknown labels", index=False)
        for ws in writer.book.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for col in ws.columns:
                width = max((len(str(c.value)) for c in col[:200] if c.value is not None), default=8)
                ws.column_dimensions[col[0].column_letter].width = min(max(width + 2, 10), 60)


# ----------------------------------------------------------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------------------------------------------------------

def main(argv=None):
    parser = argparse.ArgumentParser(description="Build triage mapping dictionaries from completed triage forms.")
    parser.add_argument("archive_root", help=r"Archive root, e.g. 'W:\TPA Triage Archive'")
    parser.add_argument("--tpa", action="append",
                        help="TPA folder under the archive root (repeatable). Default: every subfolder")
    parser.add_argument("--template", default="Consultant_Triage_Template_New.xlsx",
                        help="Current triage template; its labels become the dictionaries' canonical names")
    parser.add_argument("--out", default="mapping_dicts_out", help="Output folder")
    parser.add_argument("--existing", help="Folder with the current dictionaries to merge into (optional)")
    parser.add_argument("--workers", type=int, default=min(8, os.cpu_count() or 1),
                        help="Parallel worker processes (1 = no parallelism)")
    args = parser.parse_args(argv)

    if not os.path.isdir(args.archive_root):
        sys.exit(f"Archive root not found: {args.archive_root}")
    tpa_dirs = args.tpa or sorted(d for d in os.listdir(args.archive_root)
                                  if os.path.isdir(os.path.join(args.archive_root, d)))
    if os.path.exists(args.template):
        canon = load_canonical_labels(args.template)
    else:
        print(f"WARNING: template not found ({args.template}); triage labels will be used as written")
        canon = {}
    os.makedirs(args.out, exist_ok=True)

    jobs = [(tpa, folder, triage, data, canon) for tpa, folder, triage, data in find_client_jobs(args.archive_root, tpa_dirs)]
    print(f"{len(jobs)} client folders with a triage file under {len(tpa_dirs)} TPA folder(s)")

    records, summaries = [], []
    if args.workers > 1 and len(jobs) > 1:
        with ProcessPoolExecutor(max_workers=args.workers) as pool:
            results = pool.map(process_client, jobs, chunksize=4)
            for job, (recs, summary) in zip(jobs, results):
                records.extend(recs)
                summaries.append(summary)
                print(f"  {summary['folder']}: {summary['used']} used, {summary['skipped']} skipped"
                      + (f"  [{summary['issues']}]" if summary["issues"] else ""))
    else:
        for job in jobs:
            recs, summary = process_client(job)
            records.extend(recs)
            summaries.append(summary)
            print(f"  {summary['folder']}: {summary['used']} used, {summary['skipped']} skipped"
                  + (f"  [{summary['issues']}]" if summary["issues"] else ""))

    existing = load_existing(args.existing) if args.existing else {}
    dicts, conflicts = aggregate(records, existing)
    for group, name in OUTPUT_FILES.items():
        write_json(dicts.get(group, {}), os.path.join(args.out, name))
        print(f"Wrote {name}: {len(dicts.get(group, {}))} entries")

    # Per-TPA WC dictionaries (no merge with existing - these reflect the archive only)
    for tpa in sorted({r["tpa"] for r in records}):
        tpa_dicts, _ = aggregate([r for r in records if r["tpa"] == tpa], {})
        if tpa_dicts.get("wc"):
            write_json(tpa_dicts["wc"], os.path.join(args.out, PER_TPA_WC_FILE.format(tpa=tpa)))

    report_path = os.path.join(args.out, REPORT_FILE)
    write_report(report_path, records, summaries, conflicts)
    used = sum(r["status"] == "used" for r in records)
    print(f"{used} triage rows used, {len(records) - used} skipped, {len(conflicts)} conflicting aliases. Report: {report_path}")


if __name__ == "__main__":
    main()
