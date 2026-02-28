# ---------------------------------------------------------------------------
# process_engine.py
# ---------------------------------------------------------------------------
# Purpose:
#   Engineered commission readers (PRODUCTION + TEST compatible).
#
# Key design rules:
#   - Each engineered reader returns: (engineered_df, debug_info)
#   - NO prints inside readers (debug is printed by process_comms harness)
#   - Column mapping is lookup-driven via comm_tables_main_df (Lookup_Tables table)
#   - Compatible with process_comms.py / process_comms_test.py harness pattern:
#       df, debug = reader(file_path, comm_month=..., comm_tables_main_df=...)
#
# Standard Output Columns:
#   Client Name | Product House | Commission Month | Contract Number | Total Commission | Planner
# ---------------------------------------------------------------------------

import re
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd
import openpyxl


# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

STANDARD_OUTPUT_COLUMNS: List[str] = [
    "Client Name",
    "Product House",
    "Commission Month",
    "Contract Number",
    "Total Commission",
    "Planner",
]


# ---------------------------------------------------------------------------
# F0: Core Normalisation Helpers
# ---------------------------------------------------------------------------

def _norm(x: Any) -> str:
    if x is None:
        return ""
    s = str(x)
    s = s.replace("\u00a0", " ")
    s = re.sub(r"\s+", " ", s)
    return s.strip().lower()

def _safe_str(x: Any) -> str:
    return "" if x is None else str(x)

def _clean_text(series: pd.Series) -> pd.Series:
    if series is None:
        return pd.Series(dtype="object")
    s = series.astype(str)
    s = s.replace("None", "", regex=False)
    s = s.replace("nan", "", regex=False)
    s = s.str.replace("\u00a0", " ", regex=False)
    s = s.str.replace(r"\s+", " ", regex=True)
    return s.str.strip()

def _clean_contract(series: pd.Series) -> pd.Series:
    """
    Standardise contract/account/policy numbers:
      - strip spaces
      - drop trailing .0
      - keep as string
    """
    if series is None:
        return pd.Series(dtype="object")
    s = series.astype(str)
    s = s.str.replace("\u00a0", " ", regex=False).str.strip()
    s = s.str.replace(r"\.0$", "", regex=True)
    s = s.str.replace(r"\s+", "", regex=True)
    return s

def _to_numeric(series: pd.Series) -> pd.Series:
    if series is None:
        return pd.Series(dtype="float64")
    s = series.astype(str).str.replace("R", "", regex=False)
    s = s.str.replace(",", "", regex=False)
    s = s.str.replace("\u00a0", " ", regex=False).str.strip()
    return pd.to_numeric(s, errors="coerce")

def _standardise_output(out: Optional[pd.DataFrame]) -> pd.DataFrame:
    if out is None:
        return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS)

    for c in STANDARD_OUTPUT_COLUMNS:
        if c not in out.columns:
            out[c] = ""

    out = out[STANDARD_OUTPUT_COLUMNS].copy()

    out["Client Name"] = _clean_text(out["Client Name"])
    out["Product House"] = _clean_text(out["Product House"])
    out["Commission Month"] = _clean_text(out["Commission Month"])
    out["Contract Number"] = _clean_text(out["Contract Number"])
    out["Planner"] = _clean_text(out["Planner"])
    out["Total Commission"] = _to_numeric(out["Total Commission"])

    return out

def _choose_col(df: pd.DataFrame, candidates: List[str]) -> Optional[str]:
    """
    Robust header matching:
      - normalise df columns and candidate names
      - exact normalised match first
      - contains match fallback
    """
    if df is None or df.empty:
        return None
    if not candidates:
        return None

    col_norm_to_real = {_norm(c): c for c in df.columns}

    # exact match
    for cand in candidates:
        n = _norm(cand)
        if n in col_norm_to_real:
            return col_norm_to_real[n]

    # contains fallback
    for cand in candidates:
        n = _norm(cand)
        for df_n, real in col_norm_to_real.items():
            if n and n in df_n:
                return real

    return None


# ---------------------------------------------------------------------------
# F1: Debug Payload Builders
# ---------------------------------------------------------------------------

def _new_debug(reader_name: str, file_path: str, inputs: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    return {
        "reader_name": reader_name,
        "file_path": file_path,
        "inputs": inputs or {},
        "steps": [],      # list of {step_no, step_label, vars}
        "warnings": [],
        "errors": [],
    }

def _add_step(debug: Dict[str, Any], step_no: int, step_label: str, step_vars: Optional[Dict[str, Any]] = None) -> None:
    debug["steps"].append({
        "step_no": step_no,
        "step_label": step_label,
        "vars": step_vars or {},
    })


# ---------------------------------------------------------------------------
# F2: Generic Header Row Detection
# ---------------------------------------------------------------------------

def _find_header_row_by_tokens(raw_df: pd.DataFrame, required_tokens: List[str], max_scan: int = 80) -> int:
    """
    Find the row index that contains the most required tokens.
    Returns best row (defaults to 0 if none).
    """
    if raw_df is None or raw_df.empty:
        return 0

    req = [_norm(t) for t in required_tokens if _safe_str(t).strip()]
    scan = min(len(raw_df), max_scan)

    best_row = 0
    best_hits = -1

    for i in range(scan):
        row_vals = raw_df.iloc[i, :].tolist()
        row_text = " | ".join([_norm(v) for v in row_vals])

        hits = sum(1 for t in req if t and t in row_text)
        if hits > best_hits:
            best_hits = hits
            best_row = i

        if hits == len(req) and len(req) > 0:
            return i

    return best_row

def _find_row_idx_in_col0(raw_df: pd.DataFrame, target_value: str, max_scan: int = 200) -> Optional[int]:
    """
    Allan Gray pattern: first column (col0) contains 'Payment date'
    """
    target_n = _norm(target_value)
    scan = min(len(raw_df), max_scan)
    for i in range(scan):
        if raw_df.shape[1] == 0:
            break
        v = raw_df.iloc[i, 0]
        if _norm(v) == target_n:
            return i
    return None


# ---------------------------------------------------------------------------
# F3: Commission Month Logic
# ---------------------------------------------------------------------------

def _parse_comm_month_from_filename(file_path: str) -> str:
    """
    Parse common patterns:
      - Nov.2025
      - November.2025
      - 2025_November
      - Jan.2026
      - January_2026
    Returns month-start string "YYYY-MM-01 00:00:00" style if possible, else "".
    """
    fp = _safe_str(file_path).lower()

    m = re.search(r"(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*[.\s_-]*(20\d{2})", fp, re.IGNORECASE)
    if m:
        mon_txt = m.group(1).lower()[:3]
        year = int(m.group(2))
        month_map = {"jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
                     "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12}
        month = month_map.get(mon_txt)
        if month:
            return str(pd.Timestamp(year, month, 1))

    m2 = re.search(r"(20\d{2})[.\s_-]*(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*", fp, re.IGNORECASE)
    if m2:
        year = int(m2.group(1))
        mon_txt = m2.group(2).lower()[:3]
        month_map = {"jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
                     "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12}
        month = month_map.get(mon_txt)
        if month:
            return str(pd.Timestamp(year, month, 1))

    return ""

def _coalesce_comm_month(df: pd.DataFrame, comm_month: Any, file_path: str) -> str:
    """
    Priority:
      1) passed comm_month (Dashboard)
      2) infer from date-like columns in df
      3) infer from filename
      4) blank
    """
    if comm_month is not None and _safe_str(comm_month).strip() != "":
        try:
            return str(pd.to_datetime(comm_month))
        except Exception:
            return _safe_str(comm_month)

    if df is not None and not df.empty:
        date_cols = [c for c in df.columns if any(k in _norm(c) for k in ["payment", "commencement", "date", "month"])]
        for c in date_cols:
            try:
                s = pd.to_datetime(df[c], errors="coerce")
                if s.notna().any():
                    d = s.dropna().iloc[0]
                    return str(pd.Timestamp(d.year, d.month, 1))
            except Exception:
                continue

    fn_month = _parse_comm_month_from_filename(file_path)
    if fn_month:
        return fn_month

    return ""


# ---------------------------------------------------------------------------
# F4: Lookup-Driven Column Mapping
# ---------------------------------------------------------------------------

def _split_details_to_candidates(details_value: Any) -> List[str]:
    """
    "Account number" -> ["Account number"]
    "A,B" -> ["A","B"]
    "NA" -> []
    """
    d = _safe_str(details_value).strip()
    if not d or _norm(d) in ["na", "none", "null"]:
        return []
    return [p.strip() for p in d.split(",") if p.strip()]

def _action_contains(action_value: Any, token: str) -> bool:
    a = _safe_str(action_value).strip()
    if not a:
        return False
    parts = [p.strip().lower() for p in a.split(",") if p.strip()]
    return token.strip().lower() in parts

def _get_mapping_row_for_product_house(comm_tables_main_df: pd.DataFrame, product_house: str) -> Optional[pd.Series]:
    if comm_tables_main_df is None or comm_tables_main_df.empty:
        return None

    ph_col = _choose_col(comm_tables_main_df, ["Product House", "ProductHouse", "Provider", "Comm Type"])
    if not ph_col:
        return None

    target = _norm(product_house)
    tmp = comm_tables_main_df.copy()
    tmp["__ph_norm__"] = tmp[ph_col].apply(_norm)

    hits = tmp[tmp["__ph_norm__"] == target]
    if hits.empty:
        return None

    return hits.iloc[0]

def _build_column_map_from_lookup(df: pd.DataFrame, mapping_row: pd.Series) -> Dict[str, Any]:
    """
    Expected lookup headers (11 cols):
      Product House
      Contract Number Action | Contract Number Details
      Client Name Action     | Client Name Details
      Planner Action         | Planner Details
      Total Commission Action| Total Commission Details
      Commission Date Action | Commission Date Details
    """

    def get_val(name_variants: List[str]) -> Any:
        for n in name_variants:
            if n in mapping_row.index:
                return mapping_row.get(n)
        return None

    contract_action = get_val(["Contract Number Action", "Contract Number  Action"])
    contract_details = get_val(["Contract Number Details"])

    client_action = get_val(["Client Name Action"])
    client_details = get_val(["Client Name Details"])

    planner_action = get_val(["Planner Action"])
    planner_details = get_val(["Planner Details"])

    total_action = get_val(["Total Commission Action"])
    total_details = get_val(["Total Commission Details"])

    comm_date_action = get_val(["Commission Date Action"])
    comm_date_details = get_val(["Commission Date Details"])

    contract_candidates = _split_details_to_candidates(contract_details)
    client_candidates = _split_details_to_candidates(client_details)
    planner_candidates = _split_details_to_candidates(planner_details)
    total_candidates = _split_details_to_candidates(total_details)
    comm_date_candidates = _split_details_to_candidates(comm_date_details)

    contract_col = _choose_col(df, contract_candidates) if _action_contains(contract_action, "replace") else None
    client_col = _choose_col(df, client_candidates) if _action_contains(client_action, "replace") else None
    planner_col = _choose_col(df, planner_candidates) if _action_contains(planner_action, "replace") else None
    total_col = _choose_col(df, total_candidates) if _action_contains(total_action, "replace") else None
    comm_date_col = _choose_col(df, comm_date_candidates) if _action_contains(comm_date_action, "replace") else None

    return {
        "contract_col": contract_col,
        "client_col": client_col,
        "planner_col": planner_col,
        "total_col": total_col,
        "comm_date_col": comm_date_col,

        "contract_action": _safe_str(contract_action),
        "client_action": _safe_str(client_action),
        "planner_action": _safe_str(planner_action),
        "total_action": _safe_str(total_action),
        "comm_date_action": _safe_str(comm_date_action),

        "contract_candidates": contract_candidates,
        "client_candidates": client_candidates,
        "planner_candidates": planner_candidates,
        "total_candidates": total_candidates,
        "comm_date_candidates": comm_date_candidates,
    }


# ---------------------------------------------------------------------------
# Engineered Readers (return df, debug)
# ---------------------------------------------------------------------------


def read_agbus_engineered(
    file_path: str,
    comm_month=None,
    product_house: str = "AGBus",
    planner_default: str = "",
    comm_tables_main_df: pd.DataFrame | None = None,
    **kwargs
    ):
    """
    AGBus engineered reader (FULL REDRAFT, debug-rich, print-free).


    Returns:
      engineered_df, debug_info


    Approach:
      - Read sheet 0 as raw grid (header=None) using pandas
      - Find header row where col0 == 'Earning Year'
      - Promote that row to headers
      - Drop preamble rows
      - Drop blank Earning Month rows and remove 'Total' rows
      - Build lookup-driven mapping (preferred), fallback mapping otherwise
      - Clean & filter
      - Determine Commission Month (Dashboard -> Earning YY/MM -> filename)
      - Return standardised output columns
    """
    debug = _new_debug(
        "read_agbus_engineered",
        file_path,
        inputs={
            "comm_month": comm_month,
            "product_house": product_house,
            "planner_default": planner_default
        }
    )


    try:
        # -------------------------------------------------------------------
        # Step 1: Read sheet 0 (raw grid)
        # -------------------------------------------------------------------
        raw_df = pd.read_excel(file_path, sheet_name=0, header=None, dtype="object")
        _add_step(debug, 1, "Read Excel sheet 0 with header=None", {
            "raw_shape": raw_df.shape,
            "raw_preview_top_left_5x10": raw_df.iloc[:5, :10].fillna("").astype(str).values.tolist()
        })


        if raw_df is None or raw_df.empty:
            debug["warnings"].append("Raw DF is empty. Returning empty output.")
            _add_step(debug, 2, "Return empty (raw empty)", {})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 2: Locate header row (col0 == 'Earning Year')
        # -------------------------------------------------------------------
        col0_norm = raw_df.iloc[:, 0].fillna("").astype(str).apply(_norm)
        hits = raw_df.index[col0_norm.eq(_norm("Earning Year"))].tolist()
        header_row = hits[0] if hits else None


        header_row_preview = []
        if header_row is not None:
            header_row_preview = raw_df.iloc[header_row, :25].fillna("").astype(str).tolist()


        _add_step(debug, 2, "Locate header row where col0 == 'Earning Year'", {
            "header_row": header_row,
            "header_row_preview_first_25_cells": header_row_preview,
            "hit_count": len(hits)
        })


        if header_row is None:
            debug["warnings"].append("Header row not found (Earning Year). Returning empty output.")
            _add_step(debug, 3, "Return empty (header not found)", {})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 3: Promote header row + drop preamble
        # -------------------------------------------------------------------
        headers = raw_df.iloc[header_row].tolist()
        headers = [str(h).strip() if h is not None else "" for h in headers]


        df = raw_df.copy()
        df.columns = headers
        df = df.drop(index=list(range(0, header_row + 1))).reset_index(drop=True)


        # drop blank columns
        df = df.dropna(axis=1, how="all")


        # trim col names and de-dupe any blanks
        df.columns = [str(c).strip() for c in df.columns]
        if any(c == "" for c in df.columns):
            new_cols = []
            blank_count = 0
            for c in df.columns:
                if c == "":
                    blank_count += 1
                    new_cols.append(f"__blank_{blank_count}__")
                else:
                    new_cols.append(c)
            df.columns = new_cols


        _add_step(debug, 3, "Promote header row and drop preamble", {
            "shape_after_promote": df.shape,
            "headers_preview_first_35": list(df.columns)[:35]
        })


        if df.empty:
            debug["warnings"].append("DF became empty after promoting headers. Returning empty output.")
            _add_step(debug, 4, "Return empty (post-promote empty)", {})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 4: Row cleanups (drop blank Earning Month, remove Total rows)
        # -------------------------------------------------------------------
        earning_month_col = _choose_col(df, ["Earning Month", "EarningMonth"])
        earning_year_col = _choose_col(df, ["Earning Year", "EarningYear"])


        rows_before = df.shape[0]


        if earning_month_col:
            df = df.dropna(subset=[earning_month_col])
        else:
            debug["warnings"].append("Could not find Earning Month column; skipped blank-month drop.")


        # Remove totals where earning_year_col equals "Total"
        total_rows_removed = 0
        if earning_year_col:
            mask_total = df[earning_year_col].fillna("").astype(str).apply(_norm).eq(_norm("Total"))
            total_rows_removed = int(mask_total.sum())
            df = df[~mask_total].copy()
        else:
            debug["warnings"].append("Could not find Earning Year column; skipped Total-row removal.")


        df = df.reset_index(drop=True)


        _add_step(debug, 4, "Row cleanup filters", {
            "rows_before": rows_before,
            "rows_after": df.shape[0],
            "earning_month_col": earning_month_col,
            "earning_year_col": earning_year_col,
            "total_rows_removed": total_rows_removed
        })


        if df.empty:
            debug["warnings"].append("All rows removed during cleanup. Returning empty output.")
            _add_step(debug, 5, "Return empty (post-cleanup empty)", {})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 5: Column mapping (lookup first, then fallback)
        # -------------------------------------------------------------------
        mapping_row = _get_mapping_row_for_product_house(comm_tables_main_df, product_house)


        if mapping_row is not None:
            col_map = _build_column_map_from_lookup(df, mapping_row)
            mapping_used = "lookup"
        else:
            mapping_used = "fallback"
            col_map = {
                "contract_col": _choose_col(df, ["Policy Number", "Policy No", "Policy", "Account Number"]),
                "total_col": _choose_col(df, [
                    "Total Commission Payable",
                    "Total Commission excluding VAT",
                    "Total Commission Premium excluding VAT",
                    "Non-Motor Commission Payable",
                    "Non-Motor Commission excluding VAT",
                ]),
                "client_col": _choose_col(df, [
                    "Policy Holder Surname",
                    "Policy Holder Name",
                    "Client Name",
                    "Insured"
                ]),
                "planner_col": _choose_col(df, [
                    "Policy Broker Name",
                    "Commission Broker Name",
                    "Broker Name",
                    "Planner"
                ]),
                "comm_date_col": _choose_col(df, ["Payment date", "Payment Date", "Commission Date", "Date"]),
            }
            debug["warnings"].append("No lookup mapping row found for AGBus. Used internal fallback candidates.")


        contract_col = col_map.get("contract_col")
        total_col = col_map.get("total_col")
        client_col = col_map.get("client_col")
        planner_col = col_map.get("planner_col")
        comm_date_col = col_map.get("comm_date_col")


        _add_step(debug, 5, "Build column map", {
            "mapping_used": mapping_used,
            "mapping_row_found": mapping_row is not None,
            "available_headers_preview_first_35": list(df.columns)[:35],
            "column_map": col_map,
            "chosen_cols": {
                "contract_col": contract_col,
                "total_col": total_col,
                "client_col": client_col,
                "planner_col": planner_col,
                "comm_date_col": comm_date_col
            }
        })


        # Critical columns guard
        if contract_col is None or total_col is None:
            debug["warnings"].append("Critical mapped columns missing (contract/total). Returning empty DF.")
            _add_step(debug, 6, "Return empty (missing critical columns)", {
                "contract_col": contract_col,
                "total_col": total_col
            })
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 6: Clean & filter rows (numeric totals + valid contract)
        # -------------------------------------------------------------------
        rows_before_filters = df.shape[0]


        df[total_col] = _to_numeric(df[total_col])
        df = df[df[total_col].notna()].copy()


        df[contract_col] = _clean_contract(df[contract_col])
        df = df[df[contract_col].astype(str).str.strip().ne("")].copy()
        df = df.reset_index(drop=True)


        # Client fallback: Initials + Surname
        initials_col = _choose_col(df, ["Policy Holder Initials", "Initials"])
        surname_col = _choose_col(df, ["Policy Holder Surname", "Surname", "Last Name"])


        if client_col and client_col in df.columns:
            client_series = _clean_text(df[client_col])
            client_source = f"mapped:{client_col}"
        elif surname_col:
            sur = _clean_text(df[surname_col])
            if initials_col:
                ini = _clean_text(df[initials_col])
                client_series = (ini.fillna("").astype(str).str.strip() + " " + sur.fillna("").astype(str).str.strip()).str.strip()
                client_source = f"fallback:{initials_col}+{surname_col}"
            else:
                client_series = sur
                client_source = f"fallback:{surname_col}"
            debug["warnings"].append("Client mapped column missing. Built fallback from Initials/Surname.")
        else:
            client_series = pd.Series([""] * len(df))
            client_source = "blank_fallback"
            debug["warnings"].append("Client mapped column missing. Using blank fallback.")


        # Planner series
        if planner_col and planner_col in df.columns:
            planner_series = _clean_text(df[planner_col])
            planner_source = f"mapped:{planner_col}"
        else:
            planner_series = planner_default
            planner_source = "planner_default"


        _add_step(debug, 6, "Clean & filter valid rows", {
            "rows_before": rows_before_filters,
            "rows_after": df.shape[0],
            "sample_contracts_first_5": df[contract_col].head(5).astype(str).tolist() if contract_col in df.columns else [],
            "sample_totals_first_5": df[total_col].head(5).tolist() if total_col in df.columns else [],
            "client_source": client_source,
            "planner_source": planner_source
        })


        if df.empty:
            debug["warnings"].append("No valid rows after numeric/contract filters. Returning empty output.")
            _add_step(debug, 7, "Return empty (post-filter empty)", {})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 7: Determine commission month (dashboard -> earning YY/MM -> filename)
        # -------------------------------------------------------------------
        cm = ""
        source = "blank"


        if comm_month is not None and _safe_str(comm_month).strip() != "":
            try:
                cm = str(pd.to_datetime(comm_month))
                source = "dashboard_datetime"
            except Exception:
                cm = _safe_str(comm_month)
                source = "dashboard_raw"
        else:
            yy_col = _choose_col(df, ["Earning Year"])
            mm_col = _choose_col(df, ["Earning Month"])
            if yy_col and mm_col:
                try:
                    yy = pd.to_numeric(df[yy_col], errors="coerce")
                    mm = pd.to_numeric(df[mm_col], errors="coerce")
                    first = df[yy.notna() & mm.notna()].head(1)
                    if not first.empty:
                        y = int(pd.to_numeric(first[yy_col].iloc[0], errors="coerce"))
                        m = int(pd.to_numeric(first[mm_col].iloc[0], errors="coerce"))
                        cm = str(pd.Timestamp(y, m, 1))
                        source = "earning_yy_mm"
                except Exception:
                    cm = ""
                    source = "earning_yy_mm_failed"


            if not cm:
                cm = _parse_comm_month_from_filename(file_path)
                source = "filename" if cm else "blank"


        _add_step(debug, 7, "Determine commission month", {
            "commission_month": cm,
            "comm_month_source": source
        })


        # -------------------------------------------------------------------
        # Step 8: Build output + standardise
        # -------------------------------------------------------------------
        out = pd.DataFrame({
            "Client Name": client_series,
            "Product House": product_house,
            "Commission Month": cm,
            "Contract Number": df[contract_col],
            "Total Commission": df[total_col],
            "Planner": planner_series,
        })


        out = _standardise_output(out).reset_index(drop=True)


        _add_step(debug, 8, "Build engineered output", {
            "engineered_shape": out.shape,
            "engineered_head_10": out.head(10)
        })


        return out, debug


    except Exception as e:
        debug["errors"].append(f"{type(e).__name__}: {e}")
        _add_step(debug, 999, "Exception occurred - returning empty DF", {
            "exception": f"{type(e).__name__}: {e}"
        })
        return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


def read_agpers_engineered(
    file_path: str,
    comm_month=None,
    product_house: str = "AGPers",
    planner_default: str = "",
    comm_tables_main_df: pd.DataFrame | None = None,
    **kwargs
    ):
    """
    AGPers engineered reader (mirrors read_agbus_engineered).


    Returns:
      engineered_df, debug_info


    Approach (same as AGBus):
      - Read sheet 0 as raw grid (header=None) using pandas
      - Find header row (prefer col0 == 'Earning Year', else token scan)
      - Promote that row to headers
      - Drop preamble rows
      - Drop blank Earning Month rows and remove 'Total' rows
      - Build lookup-driven mapping (preferred), fallback mapping otherwise
      - Clean & filter
      - Determine Commission Month (Dashboard -> Earning YY/MM -> filename)
      - Return standardised output columns
    """
    debug = _new_debug(
        "read_agpers_engineered",
        file_path,
        inputs={
            "comm_month": comm_month,
            "product_house": product_house,
            "planner_default": planner_default
        }
    )


    try:
        # -------------------------------------------------------------------
        # Step 1: Read sheet 0 (raw grid)
        # -------------------------------------------------------------------
        raw_df = pd.read_excel(file_path, sheet_name=0, header=None, dtype="object")
        _add_step(debug, 1, "Read Excel sheet 0 with header=None", {
            "raw_shape": raw_df.shape,
            "raw_preview_top_left_5x10": raw_df.iloc[:5, :10].fillna("").astype(str).values.tolist()
        })


        if raw_df is None or raw_df.empty:
            debug["warnings"].append("Raw DF is empty. Returning empty output.")
            _add_step(debug, 2, "Return empty (raw empty)", {})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 2: Locate header row
        #   Prefer: col0 == 'Earning Year'
        #   Fallback: token scan
        # -------------------------------------------------------------------
        header_row = None


        if raw_df.shape[1] > 0:
            col0_norm = raw_df.iloc[:, 0].fillna("").astype(str).apply(_norm)
            hits = raw_df.index[col0_norm.eq(_norm("Earning Year"))].tolist()
            header_row = hits[0] if hits else None
        else:
            hits = []


        if header_row is None:
            header_row = _find_header_row_by_tokens(
                raw_df,
                required_tokens=["Earning Year", "Earning Month", "Policy"],
                max_scan=80
            )
            debug["warnings"].append("Header row not found via col0 == 'Earning Year'. Used token scan fallback.")


        header_row_preview = []
        if header_row is not None and 0 <= header_row < len(raw_df):
            header_row_preview = raw_df.iloc[header_row, :25].fillna("").astype(str).tolist()


        _add_step(debug, 2, "Locate header row", {
            "header_row": header_row,
            "header_row_preview_first_25_cells": header_row_preview,
            "hit_count_col0_eq_earning_year": len(hits) if "hits" in locals() else None
        })


        if header_row is None:
            debug["warnings"].append("Header row could not be located. Returning empty output.")
            _add_step(debug, 3, "Return empty (header not found)", {})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 3: Promote header row + drop preamble
        # -------------------------------------------------------------------
        headers = raw_df.iloc[header_row].tolist()
        headers = [str(h).strip() if h is not None else "" for h in headers]


        df = raw_df.copy()
        df.columns = headers
        df = df.drop(index=list(range(0, header_row + 1))).reset_index(drop=True)


        df = df.dropna(axis=1, how="all")  # drop blank columns
        df.columns = [str(c).strip() for c in df.columns]


        # de-dupe blanks
        if any(c == "" for c in df.columns):
            new_cols = []
            blank_count = 0
            for c in df.columns:
                if c == "":
                    blank_count += 1
                    new_cols.append(f"__blank_{blank_count}__")
                else:
                    new_cols.append(c)
            df.columns = new_cols


        _add_step(debug, 3, "Promote header row and drop preamble", {
            "shape_after_promote": df.shape,
            "headers_preview_first_35": list(df.columns)[:35]
        })


        if df.empty:
            debug["warnings"].append("DF became empty after promoting headers. Returning empty output.")
            _add_step(debug, 4, "Return empty (post-promote empty)", {})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 4: Row cleanups (drop blank Earning Month, remove Total rows)
        # -------------------------------------------------------------------
        earning_month_col = _choose_col(df, ["Earning Month", "EarningMonth"])
        earning_year_col = _choose_col(df, ["Earning Year", "EarningYear"])


        rows_before = df.shape[0]


        if earning_month_col:
            df = df.dropna(subset=[earning_month_col])
        else:
            debug["warnings"].append("Could not find Earning Month column; skipped blank-month drop.")


        total_rows_removed = 0
        if earning_year_col:
            mask_total = df[earning_year_col].fillna("").astype(str).apply(_norm).eq(_norm("Total"))
            total_rows_removed = int(mask_total.sum())
            df = df[~mask_total].copy()
        else:
            debug["warnings"].append("Could not find Earning Year column; skipped Total-row removal.")


        df = df.reset_index(drop=True)


        _add_step(debug, 4, "Row cleanup filters", {
            "rows_before": rows_before,
            "rows_after": df.shape[0],
            "earning_month_col": earning_month_col,
            "earning_year_col": earning_year_col,
            "total_rows_removed": total_rows_removed
        })


        if df.empty:
            debug["warnings"].append("All rows removed during cleanup. Returning empty output.")
            _add_step(debug, 5, "Return empty (post-cleanup empty)", {})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 5: Column mapping (lookup first, then fallback)
        # -------------------------------------------------------------------
        mapping_row = _get_mapping_row_for_product_house(comm_tables_main_df, product_house)


        if mapping_row is not None:
            col_map = _build_column_map_from_lookup(df, mapping_row)
            mapping_used = "lookup"
        else:
            mapping_used = "fallback"
            col_map = {
                "contract_col": _choose_col(df, ["Policy Number", "Policy No", "Policy", "Account Number"]),
                "total_col": _choose_col(df, [
                    "Total Commission Payable",
                    "Total Commission excluding VAT",
                    "Total Commission Premium excluding VAT",
                    "Non-Motor Commission Payable",
                    "Non-Motor Commission excluding VAT",
                    "Commission"
                ]),
                "client_col": _choose_col(df, [
                    "Policy Holder Surname",
                    "Policy Holder Name",
                    "Client Name",
                    "Insured"
                ]),
                "planner_col": _choose_col(df, [
                    "Policy Broker Name",
                    "Commission Broker Name",
                    "Broker Name",
                    "Planner"
                ]),
                "comm_date_col": _choose_col(df, ["Payment date", "Payment Date", "Commission Date", "Date"]),
            }
            debug["warnings"].append("No lookup mapping row found for AGPers. Used internal fallback candidates.")


        contract_col = col_map.get("contract_col")
        total_col = col_map.get("total_col")
        client_col = col_map.get("client_col")
        planner_col = col_map.get("planner_col")
        comm_date_col = col_map.get("comm_date_col")


        _add_step(debug, 5, "Build column map", {
            "mapping_used": mapping_used,
            "mapping_row_found": mapping_row is not None,
            "available_headers_preview_first_35": list(df.columns)[:35,
            ],
            "column_map": col_map,
            "chosen_cols": {
                "contract_col": contract_col,
                "total_col": total_col,
                "client_col": client_col,
                "planner_col": planner_col,
                "comm_date_col": comm_date_col
            }
        })


        if contract_col is None or total_col is None:
            debug["warnings"].append("Critical mapped columns missing (contract/total). Returning empty DF.")
            _add_step(debug, 6, "Return empty (missing critical columns)", {
                "contract_col": contract_col,
                "total_col": total_col
            })
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 6: Clean & filter rows
        # -------------------------------------------------------------------
        rows_before_filters = df.shape[0]


        df[total_col] = _to_numeric(df[total_col])
        df = df[df[total_col].notna()].copy()


        df[contract_col] = _clean_contract(df[contract_col])
        df = df[df[contract_col].astype(str).str.strip().ne("")].copy()
        df = df.reset_index(drop=True)


        initials_col = _choose_col(df, ["Policy Holder Initials", "Initials"])
        surname_col = _choose_col(df, ["Policy Holder Surname", "Surname", "Last Name"])


        if client_col and client_col in df.columns:
            client_series = _clean_text(df[client_col])
            client_source = f"mapped:{client_col}"
        elif surname_col:
            sur = _clean_text(df[surname_col])
            if initials_col:
                ini = _clean_text(df[initials_col])
                client_series = (ini.fillna("").astype(str).str.strip() + " " + sur.fillna("").astype(str).str.strip()).str.strip()
                client_source = f"fallback:{initials_col}+{surname_col}"
            else:
                client_series = sur
                client_source = f"fallback:{surname_col}"
            debug["warnings"].append("Client mapped column missing. Built fallback from Initials/Surname.")
        else:
            client_series = pd.Series([""] * len(df))
            client_source = "blank_fallback"
            debug["warnings"].append("Client mapped column missing. Using blank fallback.")


        if planner_col and planner_col in df.columns:
            planner_series = _clean_text(df[planner_col])
            planner_source = f"mapped:{planner_col}"
        else:
            planner_series = planner_default
            planner_source = "planner_default"


        _add_step(debug, 6, "Clean & filter valid rows", {
            "rows_before": rows_before_filters,
            "rows_after": df.shape[0],
            "sample_contracts_first_5": df[contract_col].head(5).astype(str).tolist(),
            "sample_totals_first_5": df[total_col].head(5).tolist(),
            "client_source": client_source,
            "planner_source": planner_source
        })


        if df.empty:
            debug["warnings"].append("No valid rows after numeric/contract filters. Returning empty output.")
            _add_step(debug, 7, "Return empty (post-filter empty)", {})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 7: Determine commission month (dashboard -> earning YY/MM -> filename)
        # -------------------------------------------------------------------
        cm = ""
        source = "blank"


        if comm_month is not None and _safe_str(comm_month).strip() != "":
            try:
                cm = str(pd.to_datetime(comm_month))
                source = "dashboard_datetime"
            except Exception:
                cm = _safe_str(comm_month)
                source = "dashboard_raw"
        else:
            yy_col = _choose_col(df, ["Earning Year"])
            mm_col = _choose_col(df, ["Earning Month"])
            if yy_col and mm_col:
                try:
                    yy = pd.to_numeric(df[yy_col], errors="coerce")
                    mm = pd.to_numeric(df[mm_col], errors="coerce")
                    first = df[yy.notna() & mm.notna()].head(1)
                    if not first.empty:
                        y = int(pd.to_numeric(first[yy_col].iloc[0], errors="coerce"))
                        m = int(pd.to_numeric(first[mm_col].iloc[0], errors="coerce"))
                        cm = str(pd.Timestamp(y, m, 1))
                        source = "earning_yy_mm"
                except Exception:
                    cm = ""
                    source = "earning_yy_mm_failed"


            if not cm:
                cm = _parse_comm_month_from_filename(file_path)
                source = "filename" if cm else "blank"


        _add_step(debug, 7, "Determine commission month", {
            "commission_month": cm,
            "comm_month_source": source
        })


        # -------------------------------------------------------------------
        # Step 8: Build output + standardise
        # -------------------------------------------------------------------
        out = pd.DataFrame({
            "Client Name": client_series,
            "Product House": product_house,
            "Commission Month": cm,
            "Contract Number": df[contract_col],
            "Total Commission": df[total_col],
            "Planner": planner_series,
        })


        out = _standardise_output(out).reset_index(drop=True)


        _add_step(debug, 8, "Build engineered output", {
            "engineered_shape": out.shape,
            "engineered_head_10": out.head(10)
        })


        return out, debug


    except Exception as e:
        debug["errors"].append(f"{type(e).__name__}: {e}")
        _add_step(debug, 999, "Exception occurred - returning empty DF", {
            "exception": f"{type(e).__name__}: {e}"
        })
        return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


def read_ambledown_engineered(
    file_path: str,
    comm_month=None,
    product_house: str = "Ambledown",
    planner_default: str = "",
    comm_tables_main_df: pd.DataFrame | None = None,
    **kwargs
    ):
    """
    Ambledown engineered reader.


    Your uploaded Ambledown file pattern:
      - header row contains 'Policy Number' in col0
      - Total row has MOC == 'Total'
      - Total commission is in 'Fee Value'
      - Client can be built from Initials + Surname
      - Planner is typically 'Advisor Name'
      - Month is in 'MOC' as 'YYYY-MM'
    """
    debug = _new_debug(
        "read_ambledown_engineered",
        file_path,
        inputs={
            "comm_month": comm_month,
            "product_house": product_house,
            "planner_default": planner_default
        }
    )


    try:
        # -------------------------------------------------------------------
        # Step 1: Read sheet 0 (raw grid)
        # -------------------------------------------------------------------
        raw_df = pd.read_excel(file_path, sheet_name=0, header=None, dtype="object")
        _add_step(debug, 1, "Read Excel sheet 0 with header=None", {
            "raw_shape": raw_df.shape,
            "raw_preview_top_left_8x8": raw_df.iloc[:8, :8].fillna("").astype(str).values.tolist()
        })


        if raw_df is None or raw_df.empty:
            debug["warnings"].append("Raw DF is empty. Returning empty output.")
            _add_step(debug, 2, "Return empty (raw empty)", {})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 2: Locate header row (col0 == 'Policy Number')
        # -------------------------------------------------------------------
        header_row = _find_row_idx_in_col0(raw_df, "Policy Number", max_scan=250)
        header_row_preview = []
        if header_row is not None:
            header_row_preview = raw_df.iloc[header_row, :20].fillna("").astype(str).tolist()


        _add_step(debug, 2, "Locate header row where col0 == 'Policy Number'", {
            "header_row": header_row,
            "header_row_preview_first_20_cells": header_row_preview
        })


        if header_row is None:
            debug["warnings"].append("Header row not found (Policy Number). Returning empty output.")
            _add_step(debug, 3, "Return empty (header not found)", {})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 3: Promote header row + drop preamble
        # -------------------------------------------------------------------
        df = raw_df.copy()
        df.columns = df.iloc[header_row].astype(str).str.strip()
        df = df.iloc[header_row + 1:].reset_index(drop=True)


        df = df.dropna(axis=1, how="all")
        df.columns = [str(c).strip() for c in df.columns]


        _add_step(debug, 3, "Promote header row and drop preamble", {
            "shape_after_promote": df.shape,
            "headers_preview": list(df.columns)
        })


        if df.empty:
            debug["warnings"].append("DF became empty after promoting headers. Returning empty output.")
            _add_step(debug, 4, "Return empty (post-promote empty)", {})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 4: Row cleanup (drop blank policies; drop Total row)
        # -------------------------------------------------------------------
        policy_col = _choose_col(df, ["Policy Number", "Policy", "Policy No"])
        moc_col = _choose_col(df, ["MOC", "Month of Cover", "Month"])


        rows_before = df.shape[0]


        if policy_col:
            df[policy_col] = _clean_contract(df[policy_col])
            df = df[df[policy_col].astype(str).str.strip().ne("")].copy()
        else:
            debug["warnings"].append("Could not find Policy Number column after promote.")


        total_rows_removed = 0
        if moc_col:
            mask_total = df[moc_col].fillna("").astype(str).apply(_norm).eq(_norm("Total"))
            total_rows_removed = int(mask_total.sum())
            df = df[~mask_total].copy()
        else:
            debug["warnings"].append("Could not find MOC column; skipped Total-row removal.")


        df = df.reset_index(drop=True)


        _add_step(debug, 4, "Row cleanup filters", {
            "rows_before": rows_before,
            "rows_after": df.shape[0],
            "policy_col": policy_col,
            "moc_col": moc_col,
            "total_rows_removed": total_rows_removed
        })


        if df.empty:
            debug["warnings"].append("All rows removed during cleanup. Returning empty output.")
            _add_step(debug, 5, "Return empty (post-cleanup empty)", {})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 5: Column mapping (lookup first, then fallback)
        # -------------------------------------------------------------------
        mapping_row = _get_mapping_row_for_product_house(comm_tables_main_df, product_house)


        if mapping_row is not None:
            col_map = _build_column_map_from_lookup(df, mapping_row)
            mapping_used = "lookup"
        else:
            mapping_used = "fallback"
            col_map = {
                "contract_col": policy_col or _choose_col(df, ["Policy Number", "Policy", "Policy No"]),
                "total_col": _choose_col(df, ["Fee Value", "Commission", "FeeValue", "Amount"]),
                "client_col": _choose_col(df, ["Client Name", "Member Name", "Surname"]),  # we still prefer fallback builder below
                "planner_col": _choose_col(df, ["Advisor Name", "Advisor", "Planner", "Broker Name"]),
                "comm_date_col": moc_col or _choose_col(df, ["MOC", "Payment Date", "Payment date", "Commission Date"]),
            }
            debug["warnings"].append("No lookup mapping row found for Ambledown. Used internal fallback candidates.")


        contract_col = col_map.get("contract_col")
        total_col = col_map.get("total_col")
        client_col = col_map.get("client_col")
        planner_col = col_map.get("planner_col")
        comm_date_col = col_map.get("comm_date_col")


        _add_step(debug, 5, "Build column map", {
            "mapping_used": mapping_used,
            "mapping_row_found": mapping_row is not None,
            "column_map": col_map,
            "chosen_cols": {
                "contract_col": contract_col,
                "total_col": total_col,
                "client_col": client_col,
                "planner_col": planner_col,
                "comm_date_col": comm_date_col
            }
        })


        if contract_col is None or total_col is None:
            debug["warnings"].append("Critical mapped columns missing (contract/total). Returning empty DF.")
            _add_step(debug, 6, "Return empty (missing critical columns)", {
                "contract_col": contract_col,
                "total_col": total_col
            })
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 6: Clean & filter rows (numeric totals + valid contract)
        # -------------------------------------------------------------------
        rows_before_filters = df.shape[0]


        df[total_col] = _to_numeric(df[total_col])
        df = df[df[total_col].notna()].copy()


        df[contract_col] = _clean_contract(df[contract_col])
        df = df[df[contract_col].astype(str).str.strip().ne("")].copy()
        df = df.reset_index(drop=True)


        # Build client from Initials + Surname (matches your file)
        initials_col = _choose_col(df, ["Initials", "Init"])
        surname_col = _choose_col(df, ["Surname", "Last Name", "Policy Holder Surname"])


        if client_col and client_col in df.columns and _norm(client_col) not in ["surname"]:
            client_series = _clean_text(df[client_col])
            client_source = f"mapped:{client_col}"
        elif surname_col:
            sur = _clean_text(df[surname_col])
            if initials_col:
                ini = _clean_text(df[initials_col])
                client_series = (ini.fillna("").astype(str).str.strip() + " " + sur.fillna("").astype(str).str.strip()).str.strip()
                client_source = f"fallback:{initials_col}+{surname_col}"
            else:
                client_series = sur
                client_source = f"fallback:{surname_col}"
        else:
            client_series = pd.Series([""] * len(df))
            client_source = "blank_fallback"
            debug["warnings"].append("Could not find surname/initials for client build; using blank.")


        if planner_col and planner_col in df.columns:
            planner_series = _clean_text(df[planner_col])
            planner_source = f"mapped:{planner_col}"
        else:
            planner_series = planner_default
            planner_source = "planner_default"


        _add_step(debug, 6, "Clean & filter valid rows", {
            "rows_before": rows_before_filters,
            "rows_after": df.shape[0],
            "sample_contracts_first_5": df[contract_col].head(5).astype(str).tolist(),
            "sample_totals_first_5": df[total_col].head(5).tolist(),
            "client_source": client_source,
            "planner_source": planner_source
        })


        if df.empty:
            debug["warnings"].append("No valid rows after numeric/contract filters. Returning empty output.")
            _add_step(debug, 7, "Return empty (post-filter empty)", {})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 7: Determine commission month
        #   Priority:
        #     1) comm_month passed in
        #     2) MOC 'YYYY-MM' -> YYYY-MM-01
        #     3) filename parse
        # -------------------------------------------------------------------
        cm = ""
        source = "blank"


        if comm_month is not None and _safe_str(comm_month).strip() != "":
            try:
                cm = str(pd.to_datetime(comm_month))
                source = "dashboard_datetime"
            except Exception:
                cm = _safe_str(comm_month)
                source = "dashboard_raw"
        else:
            if moc_col and moc_col in df.columns:
                try:
                    moc_val = _safe_str(df[moc_col].dropna().iloc[0]).strip()
                    # expected "YYYY-MM"
                    m = re.search(r"^(20\d{2})[-/\.](\d{1,2})$", moc_val)
                    if m:
                        y = int(m.group(1))
                        mo = int(m.group(2))
                        cm = str(pd.Timestamp(y, mo, 1))
                        source = "moc_yyyy_mm"
                except Exception:
                    cm = ""
                    source = "moc_parse_failed"


            if not cm:
                cm = _parse_comm_month_from_filename(file_path)
                source = "filename" if cm else "blank"


        _add_step(debug, 7, "Determine commission month", {
            "commission_month": cm,
            "comm_month_source": source,
            "moc_col": moc_col
        })


        # -------------------------------------------------------------------
        # Step 8: Build output + standardise
        # -------------------------------------------------------------------
        out = pd.DataFrame({
            "Client Name": client_series,
            "Product House": product_house,
            "Commission Month": cm,
            "Contract Number": df[contract_col],
            "Total Commission": df[total_col],
            "Planner": planner_series,
        })


        out = _standardise_output(out).reset_index(drop=True)


        _add_step(debug, 8, "Build engineered output", {
            "engineered_shape": out.shape,
            "engineered_head_10": out.head(10)
        })


        return out, debug


    except Exception as e:
        debug["errors"].append(f"{type(e).__name__}: {e}")
        _add_step(debug, 999, "Exception occurred - returning empty DF", {
            "exception": f"{type(e).__name__}: {e}"
        })
        return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug

def read_bidvest_unify_engineered(
    file_path: str,
    comm_month: Any = None,
    product_house: str = "Bidvest",
    planner_default: str = "",
    comm_tables_main_df: Optional[pd.DataFrame] = None,
    **kwargs
) -> Tuple[pd.DataFrame, Dict[str, Any]]:

    debug = _new_debug(
        "read_bidvest_unify_engineered",
        file_path,
        inputs={"comm_month": comm_month, "product_house": product_house, "planner_default": planner_default}
    )

    try:
        # Step 1: Load workbook + first sheet
        wb = openpyxl.load_workbook(file_path, data_only=True)
        ws_main = wb.worksheets[0]
        _add_step(debug, 1, "Load workbook and select first sheet", {"sheet_name": ws_main.title})

        # Step 2: Read raw range
        range_to_read = "A1:Z500"
        data = [[cell.value for cell in row] for row in ws_main[range_to_read]]
        raw_df = pd.DataFrame(data)
        _add_step(debug, 2, "Read raw range into DataFrame", {"range_to_read": range_to_read, "raw_shape": raw_df.shape})

        # Step 3: Detect header row
        header_row = _find_header_row_by_tokens(raw_df, required_tokens=["Policy", "Total"], max_scan=80)
        _add_step(debug, 3, "Detect header row", {"header_row": header_row})

        # Step 4: Promote header row and clean columns
        df = raw_df.copy()
        df.columns = df.iloc[header_row].astype(str).str.strip()
        df = df.iloc[header_row + 1:].reset_index(drop=True)
        df = df.dropna(axis=1, how="all")
        df.columns = [str(c).strip() for c in df.columns]
        _add_step(debug, 4, "Promote header row and clean headers", {"headers": list(df.columns)})

        # Step 5: Lookup-driven column map
        mapping_row = _get_mapping_row_for_product_house(comm_tables_main_df, product_house)
        if mapping_row is None:
            debug["warnings"].append("No lookup mapping row found for product_house. Returning empty DF.")
            _add_step(debug, 5, "Lookup mapping row not found", {"product_house": product_house})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug

        col_map = _build_column_map_from_lookup(df, mapping_row)
        _add_step(debug, 5, "Build column map from lookup", {"column_map": col_map})

        contract_col = col_map.get("contract_col")
        total_col = col_map.get("total_col")
        client_col = col_map.get("client_col")
        planner_col = col_map.get("planner_col")

        if contract_col is None or total_col is None:
            debug["warnings"].append("Critical mapped columns missing (contract/total). Returning empty DF.")
            _add_step(debug, 6, "Return empty output (missing critical columns)", {})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug

        # Step 6: Clean + filter rows
        df[total_col] = _to_numeric(df[total_col])
        df = df[df[total_col].notna()].copy()

        df[contract_col] = _clean_contract(df[contract_col])
        df = df[df[contract_col].astype(str).str.strip().ne("")].copy()

        if client_col is not None:
            df[client_col] = _clean_text(df[client_col])
        else:
            df["__client_fallback__"] = ""
            debug["warnings"].append("Client mapped column missing. Using blank fallback.")

        if planner_col is not None:
            df[planner_col] = _clean_text(df[planner_col])

        _add_step(debug, 6, "Filter valid rows", {"filtered_shape": df.shape})

        # Step 7: Determine commission month
        cm = _coalesce_comm_month(df, comm_month, file_path=file_path)
        _add_step(debug, 7, "Determine commission month", {"commission_month": cm})

        # Step 8: Build standard output
        out = pd.DataFrame({
            "Client Name": df[client_col] if client_col is not None else df.get("__client_fallback__", ""),
            "Product House": product_house,
            "Commission Month": cm,
            "Contract Number": df[contract_col],
            "Total Commission": df[total_col],
            "Planner": df[planner_col] if planner_col is not None else planner_default,
        })

        out = _standardise_output(out).reset_index(drop=True)
        _add_step(debug, 8, "Build engineered output", {"engineered_shape": out.shape, "engineered_head_10": out.head(10)})

        return out, debug

    except Exception as e:
        debug["errors"].append(f"{type(e).__name__}: {e}")
        _add_step(debug, 999, "Exception occurred - returning empty DF", {"exception": f"{type(e).__name__}: {e}"})
        return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


def read_bidvest_silk_engineered(
    file_path: str,
    comm_month: Any = None,
    product_house: str = "Bidvest_Silk",
    planner_default: str = "",
    comm_tables_main_df: Optional[pd.DataFrame] = None,
    **kwargs
) -> Tuple[pd.DataFrame, Dict[str, Any]]:
    out, debug = read_bidvest_unify_engineered(
        file_path=file_path,
        comm_month=comm_month,
        product_house=product_house,
        planner_default=planner_default,
        comm_tables_main_df=comm_tables_main_df,
        **kwargs
    )
    debug["reader_name"] = "read_bidvest_silk_engineered"
    debug["inputs"]["product_house"] = product_house
    return out, debug


def read_allangray_unify_engineered(
    file_path: str,
    comm_month: Any = None,
    product_house: str = "AllanGray_Unify",
    planner_default: str = "",
    comm_tables_main_df: Optional[pd.DataFrame] = None,
    **kwargs
) -> Tuple[pd.DataFrame, Dict[str, Any]]:

    debug = _new_debug(
        "read_allangray_unify_engineered",
        file_path,
        inputs={"comm_month": comm_month, "product_house": product_house, "planner_default": planner_default}
    )

    try:
        # Step 1: Load workbook + first sheet
        wb = openpyxl.load_workbook(file_path, data_only=True)
        ws_main = wb.worksheets[0]
        _add_step(debug, 1, "Load workbook and select first sheet", {"sheet_name": ws_main.title})

        # Step 2: Read raw range
        range_to_read = "A1:P200"
        data = [[cell.value for cell in row] for row in ws_main[range_to_read]]
        raw_df = pd.DataFrame(data)
        _add_step(debug, 2, "Read raw range into DataFrame", {"range_to_read": range_to_read, "raw_shape": raw_df.shape})

        # Step 3: Detect header row via 'Payment date' in col0
        header_row = _find_row_idx_in_col0(raw_df, "Payment date", max_scan=200)
        _add_step(debug, 3, "Detect header row (col0 == 'Payment date')", {"header_row": header_row})

        if header_row is None:
            debug["warnings"].append("Header row not found (Payment date). Returning empty DF.")
            _add_step(debug, 4, "Return empty output (header not found)", {})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug

        # Step 4: Promote header row and clean columns
        df = raw_df.copy()
        df.columns = df.iloc[header_row].astype(str).str.strip()
        df = df.drop(df.index[0:header_row + 1]).reset_index(drop=True)
        df = df.dropna(axis=1, how="all")
        df.columns = [str(c).strip() for c in df.columns]
        _add_step(debug, 4, "Promote header row and clean headers", {"headers": list(df.columns)})

        # Step 5: Lookup-driven column map
        mapping_row = _get_mapping_row_for_product_house(comm_tables_main_df, product_house)
        if mapping_row is None:
            debug["warnings"].append("No lookup mapping row found for product_house. Returning empty DF.")
            _add_step(debug, 5, "Lookup mapping row not found", {"product_house": product_house})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug

        col_map = _build_column_map_from_lookup(df, mapping_row)
        _add_step(debug, 5, "Build column map from lookup", {"column_map": col_map})

        contract_col = col_map.get("contract_col")
        total_col = col_map.get("total_col")
        client_col = col_map.get("client_col")
        planner_col = col_map.get("planner_col")
        comm_date_col = col_map.get("comm_date_col")

        if contract_col is None or total_col is None:
            debug["warnings"].append("Critical mapped columns missing (contract/total). Returning empty DF.")
            _add_step(debug, 6, "Return empty output (missing critical columns)", {})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug

        # Step 6: Clean + filter rows
        df[total_col] = _to_numeric(df[total_col])
        df = df[df[total_col].notna()].copy()

        df[contract_col] = _clean_contract(df[contract_col])
        df = df[df[contract_col].astype(str).str.strip().ne("")].copy()

        if client_col is not None:
            df[client_col] = _clean_text(df[client_col])
        else:
            df["__client_fallback__"] = ""
            debug["warnings"].append("Client mapped column missing. Using blank fallback.")

        if planner_col is not None:
            df[planner_col] = _clean_text(df[planner_col])

        _add_step(debug, 6, "Filter valid rows", {"filtered_shape": df.shape})

        # Step 7: Determine commission month
        if comm_date_col and comm_date_col in df.columns:
            cm = _coalesce_comm_month(df[[comm_date_col]].copy(), comm_month, file_path=file_path)
        else:
            cm = _coalesce_comm_month(df, comm_month, file_path=file_path)

        _add_step(debug, 7, "Determine commission month", {"commission_month": cm, "comm_date_col": comm_date_col})

        # Step 8: Build standard output
        out = pd.DataFrame({
            "Client Name": df[client_col] if client_col is not None else df.get("__client_fallback__", ""),
            "Product House": product_house,
            "Commission Month": cm,
            "Contract Number": df[contract_col],
            "Total Commission": df[total_col],
            "Planner": df[planner_col] if planner_col is not None else planner_default,
        })

        out = _standardise_output(out).reset_index(drop=True)
        _add_step(debug, 8, "Build engineered output", {"engineered_shape": out.shape, "engineered_head_10": out.head(10)})

        return out, debug

    except Exception as e:
        debug["errors"].append(f"{type(e).__name__}: {e}")
        _add_step(debug, 999, "Exception occurred - returning empty DF", {"exception": f"{type(e).__name__}: {e}"})
        return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


def read_allangray_silk_engineered(
    file_path: str,
    comm_month: Any = None,
    product_house: str = "AllanGray_Silk",
    planner_default: str = "",
    comm_tables_main_df: Optional[pd.DataFrame] = None,
    **kwargs
) -> Tuple[pd.DataFrame, Dict[str, Any]]:
    out, debug = read_allangray_unify_engineered(
        file_path=file_path,
        comm_month=comm_month,
        product_house=product_house,
        planner_default=planner_default,
        comm_tables_main_df=comm_tables_main_df,
        **kwargs
    )
    debug["reader_name"] = "read_allangray_silk_engineered"
    debug["inputs"]["product_house"] = product_house
    return out, debug



def read_ambledown_engineered(
    file_path: str,
    comm_month=None,
    product_house: str = "Ambledown",
    planner_default: str = "",
    comm_tables_main_df: pd.DataFrame | None = None,
    **kwargs
    ):
    """
    Ambledown engineered reader.


    Your uploaded Ambledown file pattern:
      - header row contains 'Policy Number' in col0
      - Total row has MOC == 'Total'
      - Total commission is in 'Fee Value'
      - Client can be built from Initials + Surname
      - Planner is typically 'Advisor Name'
      - Month is in 'MOC' as 'YYYY-MM'
    """
    debug = _new_debug(
        "read_ambledown_engineered",
        file_path,
        inputs={
            "comm_month": comm_month,
            "product_house": product_house,
            "planner_default": planner_default
        }
    )


    try:
        # -------------------------------------------------------------------
        # Step 1: Read sheet 0 (raw grid)
        # -------------------------------------------------------------------
        raw_df = pd.read_excel(file_path, sheet_name=0, header=None, dtype="object")
        _add_step(debug, 1, "Read Excel sheet 0 with header=None", {
            "raw_shape": raw_df.shape,
            "raw_preview_top_left_8x8": raw_df.iloc[:8, :8].fillna("").astype(str).values.tolist()
        })


        if raw_df is None or raw_df.empty:
            debug["warnings"].append("Raw DF is empty. Returning empty output.")
            _add_step(debug, 2, "Return empty (raw empty)", {})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 2: Locate header row (col0 == 'Policy Number')
        # -------------------------------------------------------------------
        header_row = _find_row_idx_in_col0(raw_df, "Policy Number", max_scan=250)
        header_row_preview = []
        if header_row is not None:
            header_row_preview = raw_df.iloc[header_row, :20].fillna("").astype(str).tolist()


        _add_step(debug, 2, "Locate header row where col0 == 'Policy Number'", {
            "header_row": header_row,
            "header_row_preview_first_20_cells": header_row_preview
        })


        if header_row is None:
            debug["warnings"].append("Header row not found (Policy Number). Returning empty output.")
            _add_step(debug, 3, "Return empty (header not found)", {})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 3: Promote header row + drop preamble
        # -------------------------------------------------------------------
        df = raw_df.copy()
        df.columns = df.iloc[header_row].astype(str).str.strip()
        df = df.iloc[header_row + 1:].reset_index(drop=True)


        df = df.dropna(axis=1, how="all")
        df.columns = [str(c).strip() for c in df.columns]


        _add_step(debug, 3, "Promote header row and drop preamble", {
            "shape_after_promote": df.shape,
            "headers_preview": list(df.columns)
        })


        if df.empty:
            debug["warnings"].append("DF became empty after promoting headers. Returning empty output.")
            _add_step(debug, 4, "Return empty (post-promote empty)", {})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 4: Row cleanup (drop blank policies; drop Total row)
        # -------------------------------------------------------------------
        policy_col = _choose_col(df, ["Policy Number", "Policy", "Policy No"])
        moc_col = _choose_col(df, ["MOC", "Month of Cover", "Month"])


        rows_before = df.shape[0]


        if policy_col:
            df[policy_col] = _clean_contract(df[policy_col])
            df = df[df[policy_col].astype(str).str.strip().ne("")].copy()
        else:
            debug["warnings"].append("Could not find Policy Number column after promote.")


        total_rows_removed = 0
        if moc_col:
            mask_total = df[moc_col].fillna("").astype(str).apply(_norm).eq(_norm("Total"))
            total_rows_removed = int(mask_total.sum())
            df = df[~mask_total].copy()
        else:
            debug["warnings"].append("Could not find MOC column; skipped Total-row removal.")


        df = df.reset_index(drop=True)


        _add_step(debug, 4, "Row cleanup filters", {
            "rows_before": rows_before,
            "rows_after": df.shape[0],
            "policy_col": policy_col,
            "moc_col": moc_col,
            "total_rows_removed": total_rows_removed
        })


        if df.empty:
            debug["warnings"].append("All rows removed during cleanup. Returning empty output.")
            _add_step(debug, 5, "Return empty (post-cleanup empty)", {})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 5: Column mapping (lookup first, then fallback)
        # -------------------------------------------------------------------
        mapping_row = _get_mapping_row_for_product_house(comm_tables_main_df, product_house)


        if mapping_row is not None:
            col_map = _build_column_map_from_lookup(df, mapping_row)
            mapping_used = "lookup"
        else:
            mapping_used = "fallback"
            col_map = {
                "contract_col": policy_col or _choose_col(df, ["Policy Number", "Policy", "Policy No"]),
                "total_col": _choose_col(df, ["Fee Value", "Commission", "FeeValue", "Amount"]),
                "client_col": _choose_col(df, ["Client Name", "Member Name", "Surname"]),  # we still prefer fallback builder below
                "planner_col": _choose_col(df, ["Advisor Name", "Advisor", "Planner", "Broker Name"]),
                "comm_date_col": moc_col or _choose_col(df, ["MOC", "Payment Date", "Payment date", "Commission Date"]),
            }
            debug["warnings"].append("No lookup mapping row found for Ambledown. Used internal fallback candidates.")


        contract_col = col_map.get("contract_col")
        total_col = col_map.get("total_col")
        client_col = col_map.get("client_col")
        planner_col = col_map.get("planner_col")
        comm_date_col = col_map.get("comm_date_col")


        _add_step(debug, 5, "Build column map", {
            "mapping_used": mapping_used,
            "mapping_row_found": mapping_row is not None,
            "column_map": col_map,
            "chosen_cols": {
                "contract_col": contract_col,
                "total_col": total_col,
                "client_col": client_col,
                "planner_col": planner_col,
                "comm_date_col": comm_date_col
            }
        })


        if contract_col is None or total_col is None:
            debug["warnings"].append("Critical mapped columns missing (contract/total). Returning empty DF.")
            _add_step(debug, 6, "Return empty (missing critical columns)", {
                "contract_col": contract_col,
                "total_col": total_col
            })
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 6: Clean & filter rows (numeric totals + valid contract)
        # -------------------------------------------------------------------
        rows_before_filters = df.shape[0]


        df[total_col] = _to_numeric(df[total_col])
        df = df[df[total_col].notna()].copy()


        df[contract_col] = _clean_contract(df[contract_col])
        df = df[df[contract_col].astype(str).str.strip().ne("")].copy()
        df = df.reset_index(drop=True)


        # Build client from Initials + Surname (matches your file)
        initials_col = _choose_col(df, ["Initials", "Init"])
        surname_col = _choose_col(df, ["Surname", "Last Name", "Policy Holder Surname"])


        if client_col and client_col in df.columns and _norm(client_col) not in ["surname"]:
            client_series = _clean_text(df[client_col])
            client_source = f"mapped:{client_col}"
        elif surname_col:
            sur = _clean_text(df[surname_col])
            if initials_col:
                ini = _clean_text(df[initials_col])
                client_series = (ini.fillna("").astype(str).str.strip() + " " + sur.fillna("").astype(str).str.strip()).str.strip()
                client_source = f"fallback:{initials_col}+{surname_col}"
            else:
                client_series = sur
                client_source = f"fallback:{surname_col}"
        else:
            client_series = pd.Series([""] * len(df))
            client_source = "blank_fallback"
            debug["warnings"].append("Could not find surname/initials for client build; using blank.")


        if planner_col and planner_col in df.columns:
            planner_series = _clean_text(df[planner_col])
            planner_source = f"mapped:{planner_col}"
        else:
            planner_series = planner_default
            planner_source = "planner_default"


        _add_step(debug, 6, "Clean & filter valid rows", {
            "rows_before": rows_before_filters,
            "rows_after": df.shape[0],
            "sample_contracts_first_5": df[contract_col].head(5).astype(str).tolist(),
            "sample_totals_first_5": df[total_col].head(5).tolist(),
            "client_source": client_source,
            "planner_source": planner_source
        })


        if df.empty:
            debug["warnings"].append("No valid rows after numeric/contract filters. Returning empty output.")
            _add_step(debug, 7, "Return empty (post-filter empty)", {})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 7: Determine commission month
        #   Priority:
        #     1) comm_month passed in
        #     2) MOC 'YYYY-MM' -> YYYY-MM-01
        #     3) filename parse
        # -------------------------------------------------------------------
        cm = ""
        source = "blank"


        if comm_month is not None and _safe_str(comm_month).strip() != "":
            try:
                cm = str(pd.to_datetime(comm_month))
                source = "dashboard_datetime"
            except Exception:
                cm = _safe_str(comm_month)
                source = "dashboard_raw"
        else:
            if moc_col and moc_col in df.columns:
                try:
                    moc_val = _safe_str(df[moc_col].dropna().iloc[0]).strip()
                    # expected "YYYY-MM"
                    m = re.search(r"^(20\d{2})[-/\.](\d{1,2})$", moc_val)
                    if m:
                        y = int(m.group(1))
                        mo = int(m.group(2))
                        cm = str(pd.Timestamp(y, mo, 1))
                        source = "moc_yyyy_mm"
                except Exception:
                    cm = ""
                    source = "moc_parse_failed"


            if not cm:
                cm = _parse_comm_month_from_filename(file_path)
                source = "filename" if cm else "blank"


        _add_step(debug, 7, "Determine commission month", {
            "commission_month": cm,
            "comm_month_source": source,
            "moc_col": moc_col
        })


        # -------------------------------------------------------------------
        # Step 8: Build output + standardise
        # -------------------------------------------------------------------
        out = pd.DataFrame({
            "Client Name": client_series,
            "Product House": product_house,
            "Commission Month": cm,
            "Contract Number": df[contract_col],
            "Total Commission": df[total_col],
            "Planner": planner_series,
        })


        out = _standardise_output(out).reset_index(drop=True)


        _add_step(debug, 8, "Build engineered output", {
            "engineered_shape": out.shape,
            "engineered_head_10": out.head(10)
        })


        return out, debug


    except Exception as e:
        debug["errors"].append(f"{type(e).__name__}: {e}")
        _add_step(debug, 999, "Exception occurred - returning empty DF", {
            "exception": f"{type(e).__name__}: {e}"
        })
        return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


# ---------------------------------------------------------------------------
# Engineered Reader: Brolink
# ---------------------------------------------------------------------------


def read_brolink_engineered(
    file_path: str,
    comm_month=None,
    product_house: str = "Brolink",
    planner_default: str = "",
    comm_tables_main_df: pd.DataFrame | None = None,
    **kwargs
):
    """
    Brolink engineered reader (debug-rich, print-free).


    Workbook pattern (from your uploaded November.2025 Brolink file):
      - Header row contains 'Policy No' in col0 (with some blank rows above)
      - Key columns typically include:
          Policy No
          Client Name
          Broker Contact Name
          NET Commission
          (and others)
      - Commission Month is not explicitly a column -> use comm_month (dashboard) or filename parsing.


    Returns:
      engineered_df, debug_info
    """
    debug = _new_debug(
        "read_brolink_engineered",
        file_path,
        inputs={
            "comm_month": comm_month,
            "product_house": product_house,
            "planner_default": planner_default
        }
    )


    try:
        # -------------------------------------------------------------------
        # Step 1: Read sheet 0 (raw grid)
        # -------------------------------------------------------------------
        raw_df = pd.read_excel(file_path, sheet_name=0, header=None, dtype="object")
        _add_step(debug, 1, "Read Excel sheet 0 with header=None", {
            "raw_shape": raw_df.shape,
            "raw_preview_top_left_8x10": raw_df.iloc[:8, :10].fillna("").astype(str).values.tolist()
        })


        if raw_df is None or raw_df.empty:
            debug["warnings"].append("Raw DF is empty. Returning empty output.")
            _add_step(debug, 2, "Return empty (raw empty)", {})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 2: Locate header row (col0 == 'Policy No')
        # -------------------------------------------------------------------
        header_row = _find_row_idx_in_col0(raw_df, "Policy No", max_scan=250)


        header_row_preview = []
        if header_row is not None:
            header_row_preview = raw_df.iloc[header_row, :25].fillna("").astype(str).tolist()


        _add_step(debug, 2, "Locate header row where col0 == 'Policy No'", {
            "header_row": header_row,
            "header_row_preview_first_25_cells": header_row_preview
        })


        if header_row is None:
            debug["warnings"].append("Header row not found (Policy No). Returning empty output.")
            _add_step(debug, 3, "Return empty (header not found)", {})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 3: Promote header row + drop preamble
        # -------------------------------------------------------------------
        df = raw_df.copy()
        df.columns = df.iloc[header_row].astype(str).str.strip()
        df = df.iloc[header_row + 1:].reset_index(drop=True)


        df = df.dropna(axis=1, how="all")
        df.columns = [str(c).strip() for c in df.columns]


        _add_step(debug, 3, "Promote header row and drop preamble", {
            "shape_after_promote": df.shape,
            "headers_preview_first_40": list(df.columns)[:40]
        })


        if df.empty:
            debug["warnings"].append("DF became empty after promoting headers. Returning empty output.")
            _add_step(debug, 4, "Return empty (post-promote empty)", {})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 4: Basic row cleanup
        #   - Drop blank Policy No
        #   - Drop rows where Policy No contains 'Total'
        # -------------------------------------------------------------------
        policy_col = _choose_col(df, ["Policy No", "Policy Number", "Policy", "Policy No."])
        rows_before = df.shape[0]


        if policy_col:
            df[policy_col] = _clean_contract(df[policy_col])
            df = df[df[policy_col].astype(str).str.strip().ne("")].copy()
        else:
            debug["warnings"].append("Could not find Policy No column after promote.")


        total_rows_removed = 0
        if policy_col and policy_col in df.columns:
            mask_total = df[policy_col].fillna("").astype(str).str.contains("total", case=False, na=False)
            total_rows_removed = int(mask_total.sum())
            df = df[~mask_total].copy()


        df = df.reset_index(drop=True)


        _add_step(debug, 4, "Row cleanup filters", {
            "rows_before": rows_before,
            "rows_after": df.shape[0],
            "policy_col": policy_col,
            "total_rows_removed": total_rows_removed
        })


        if df.empty:
            debug["warnings"].append("All rows removed during cleanup. Returning empty output.")
            _add_step(debug, 5, "Return empty (post-cleanup empty)", {})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 5: Column mapping (lookup first, then fallback)
        # -------------------------------------------------------------------
        mapping_row = _get_mapping_row_for_product_house(comm_tables_main_df, product_house)


        if mapping_row is not None:
            col_map = _build_column_map_from_lookup(df, mapping_row)
            mapping_used = "lookup"
        else:
            mapping_used = "fallback"
            col_map = {
                "contract_col": policy_col or _choose_col(df, ["Policy No", "Policy Number", "Policy"]),
                "total_col": _choose_col(df, [
                    "NET Commission",
                    "Net Commission",
                    "Current Month Raised Commission",
                    "Prev Month Actual Commission",
                    "Prev Month Raised Commission",
                    "Commission"
                ]),
                "client_col": _choose_col(df, ["Client Name", "Client", "Policy Holder", "Insured"]),
                "planner_col": _choose_col(df, [
                    "Broker Contact Name",
                    "Broker Contact",
                    "Consultant",
                    "Agent Name",
                    "Broker Name",
                    "Planner"
                ]),
                "comm_date_col": _choose_col(df, [
                    "Payment Date",
                    "Payment date",
                    "Commission Date",
                    "Date"
                ]),
            }
            debug["warnings"].append("No lookup mapping row found for Brolink. Used internal fallback candidates.")


        contract_col = col_map.get("contract_col")
        total_col = col_map.get("total_col")
        client_col = col_map.get("client_col")
        planner_col = col_map.get("planner_col")
        comm_date_col = col_map.get("comm_date_col")


        _add_step(debug, 5, "Build column map", {
            "mapping_used": mapping_used,
            "mapping_row_found": mapping_row is not None,
            "column_map": col_map,
            "chosen_cols": {
                "contract_col": contract_col,
                "total_col": total_col,
                "client_col": client_col,
                "planner_col": planner_col,
                "comm_date_col": comm_date_col
            }
        })


        if contract_col is None or total_col is None:
            debug["warnings"].append("Critical mapped columns missing (contract/total). Returning empty DF.")
            _add_step(debug, 6, "Return empty (missing critical columns)", {
                "contract_col": contract_col,
                "total_col": total_col
            })
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 6: Clean & filter rows (numeric totals + valid contract)
        # -------------------------------------------------------------------
        rows_before_filters = df.shape[0]


        df[total_col] = _to_numeric(df[total_col])
        df = df[df[total_col].notna()].copy()


        df[contract_col] = _clean_contract(df[contract_col])
        df = df[df[contract_col].astype(str).str.strip().ne("")].copy()
        df = df.reset_index(drop=True)


        if client_col and client_col in df.columns:
            client_series = _clean_text(df[client_col])
            client_source = f"mapped:{client_col}"
        else:
            client_series = pd.Series([""] * len(df))
            client_source = "blank_fallback"
            debug["warnings"].append("Client column not found; using blank client names.")


        if planner_col and planner_col in df.columns:
            planner_series = _clean_text(df[planner_col])
            planner_source = f"mapped:{planner_col}"
        else:
            planner_series = planner_default
            planner_source = "planner_default"


        _add_step(debug, 6, "Clean & filter valid rows", {
            "rows_before": rows_before_filters,
            "rows_after": df.shape[0],
            "sample_contracts_first_5": df[contract_col].head(5).astype(str).tolist(),
            "sample_totals_first_5": df[total_col].head(5).tolist(),
            "client_source": client_source,
            "planner_source": planner_source
        })


        if df.empty:
            debug["warnings"].append("No valid rows after numeric/contract filters. Returning empty output.")
            _add_step(debug, 7, "Return empty (post-filter empty)", {})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 7: Determine commission month (dashboard -> filename fallback)
        # -------------------------------------------------------------------
        cm = ""
        source = "blank"


        if comm_month is not None and _safe_str(comm_month).strip() != "":
            try:
                cm = str(pd.to_datetime(comm_month))
                source = "dashboard_datetime"
            except Exception:
                cm = _safe_str(comm_month)
                source = "dashboard_raw"
        else:
            cm = _parse_comm_month_from_filename(file_path)
            source = "filename" if cm else "blank"


        _add_step(debug, 7, "Determine commission month", {
            "commission_month": cm,
            "comm_month_source": source
        })


        # -------------------------------------------------------------------
        # Step 8: Build output + standardise
        # -------------------------------------------------------------------
        out = pd.DataFrame({
            "Client Name": client_series,
            "Product House": product_house,
            "Commission Month": cm,
            "Contract Number": df[contract_col],
            "Total Commission": df[total_col],
            "Planner": planner_series,
        })


        out = _standardise_output(out).reset_index(drop=True)


        _add_step(debug, 8, "Build engineered output", {
            "engineered_shape": out.shape,
            "engineered_head_10": out.head(10)
        })


        return out, debug


    except Exception as e:
        debug["errors"].append(f"{type(e).__name__}: {e}")
        _add_step(debug, 999, "Exception occurred - returning empty DF", {
            "exception": f"{type(e).__name__}: {e}"
        })
        return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS)

# ---------------------------------------------------------------------------
# Dispatcher (ENGINEERED)
# ---------------------------------------------------------------------------


# ---------------------------------------------------------------------------
# Cura
# ---------------------------------------------------------------------------
def read_cura_engineered(file_path, comm_month=None, product_house="Cura", planner_default="", comm_tables_main_df=None, **kwargs):
    debug = _new_debug(
        "read_cura_engineered",
        file_path,
        inputs={
            "comm_month": comm_month,
            "product_house": product_house,
            "planner_default": planner_default
        }
    )


    try:
        # -------------------------------------------------------------------
        # Step 1: Load raw sheet via pandas
        # -------------------------------------------------------------------
        raw_df = pd.read_excel(file_path, sheet_name=0, header=None)
        _add_step(debug, 1, "Load raw sheet via pandas", {"raw_shape": raw_df.shape})


        # -------------------------------------------------------------------
        # Step 2: Detect header row via tokens
        # -------------------------------------------------------------------
        header_row = _find_header_row_by_tokens(
            raw_df,
            required_tokens=["Policy", "Commission"],
            max_scan=80
        )
        _add_step(debug, 2, "Detect header row via token scan", {"header_row": header_row})


        # -------------------------------------------------------------------
        # Step 3: Promote header row
        # -------------------------------------------------------------------
        df = raw_df.copy()
        df.columns = df.iloc[header_row].astype(str).str.strip()
        df = df.iloc[header_row + 1:].reset_index(drop=True)
        df = df.dropna(axis=1, how="all")
        df.columns = [str(c).strip() for c in df.columns]


        _add_step(debug, 3, "Promote header row and clean headers", {"headers": list(df.columns)})


        # -------------------------------------------------------------------
        # Step 4: Lookup-driven mapping
        # -------------------------------------------------------------------
        mapping_row = _get_mapping_row_for_product_house(comm_tables_main_df, product_house)


        if mapping_row is None:
            debug["warnings"].append("No lookup mapping row found.")
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        col_map = _build_column_map_from_lookup(df, mapping_row)
        _add_step(debug, 4, "Build column map from lookup", {"column_map": col_map})


        contract_col = col_map.get("contract_col")
        total_col = col_map.get("total_col")
        client_col = col_map.get("client_col")
        planner_col = col_map.get("planner_col")


        if contract_col is None or total_col is None:
            debug["warnings"].append("Critical columns missing (contract/total).")
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 5: Clean + filter
        # -------------------------------------------------------------------
        df[total_col] = _to_numeric(df[total_col])
        df = df[df[total_col].notna()].copy()


        df[contract_col] = _clean_contract(df[contract_col])
        df = df[df[contract_col].astype(str).str.strip().ne("")].copy()


        if client_col:
            df[client_col] = _clean_text(df[client_col])


        if planner_col:
            df[planner_col] = _clean_text(df[planner_col])


        _add_step(debug, 5, "Filter valid rows", {"filtered_shape": df.shape})


        # -------------------------------------------------------------------
        # Step 6: Commission month
        # -------------------------------------------------------------------
        cm = _coalesce_comm_month(df, comm_month, file_path)
        _add_step(debug, 6, "Determine commission month", {"commission_month": cm})


        # -------------------------------------------------------------------
        # Step 7: Build output
        # -------------------------------------------------------------------
        out = pd.DataFrame({
            "Client Name": df[client_col] if client_col else "",
            "Product House": product_house,
            "Commission Month": cm,
            "Contract Number": df[contract_col],
            "Total Commission": df[total_col],
            "Planner": df[planner_col] if planner_col else planner_default,
        })


        out = _standardise_output(out).reset_index(drop=True)
        _add_step(debug, 7, "Build engineered output", {"engineered_shape": out.shape})


        return out, debug


    except Exception as e:
        debug["errors"].append(f"{type(e).__name__}: {e}")
        return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug



# ---------------------------------------------------------------------------
# Dischealth (Silk)
# ---------------------------------------------------------------------------
def read_dischealth_engineered(file_path, comm_month=None, product_house="Dischealth", planner_default="", comm_tables_main_df=None, **kwargs):
    debug = _new_debug(
        "read_dischealth_engineered",
        file_path,
        inputs={
            "comm_month": comm_month,
            "product_house": product_house,
            "planner_default": planner_default
        }
    )


    try:
        # -------------------------------------------------------------------
        # Step 1: Load raw sheet
        # -------------------------------------------------------------------
        raw_df = pd.read_excel(file_path, sheet_name=0, header=None)
        _add_step(debug, 1, "Load raw sheet via pandas", {"raw_shape": raw_df.shape})


        # -------------------------------------------------------------------
        # Step 2: Detect header row (col0 == 'Internal Company')
        # -------------------------------------------------------------------
        header_row = _find_row_idx_in_col0(raw_df, "Internal Company", max_scan=200)
        _add_step(debug, 2, "Detect header row via col0", {"header_row": header_row})


        if header_row is None:
            debug["warnings"].append("Header row not found.")
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 3: Promote header
        # -------------------------------------------------------------------
        df = raw_df.copy()
        df.columns = df.iloc[header_row].astype(str).str.strip()
        df = df.iloc[header_row + 1:].reset_index(drop=True)
        df = df.dropna(axis=1, how="all")
        df.columns = [str(c).strip() for c in df.columns]


        _add_step(debug, 3, "Promote header row", {"headers": list(df.columns)})


        # -------------------------------------------------------------------
        # Step 4: Lookup mapping
        # -------------------------------------------------------------------
        mapping_row = _get_mapping_row_for_product_house(comm_tables_main_df, product_house)


        if mapping_row is None:
            debug["warnings"].append("No lookup mapping row found.")
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        col_map = _build_column_map_from_lookup(df, mapping_row)
        _add_step(debug, 4, "Build column map from lookup", {"column_map": col_map})


        contract_col = col_map.get("contract_col")
        total_col = col_map.get("total_col")
        client_col = col_map.get("client_col")
        planner_col = col_map.get("planner_col")


        if contract_col is None or total_col is None:
            debug["warnings"].append("Critical columns missing.")
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 5: Clean + filter
        # -------------------------------------------------------------------
        df[total_col] = _to_numeric(df[total_col])
        df = df[df[total_col].notna()].copy()


        df[contract_col] = _clean_contract(df[contract_col])
        df = df[df[contract_col].astype(str).str.strip().ne("")].copy()


        if client_col:
            df[client_col] = _clean_text(df[client_col])


        if planner_col:
            df[planner_col] = _clean_text(df[planner_col])


        _add_step(debug, 5, "Filter valid rows", {"filtered_shape": df.shape})


        # -------------------------------------------------------------------
        # Step 6: Commission month
        # -------------------------------------------------------------------
        cm = _coalesce_comm_month(df, comm_month, file_path)
        _add_step(debug, 6, "Determine commission month", {"commission_month": cm})


        # -------------------------------------------------------------------
        # Step 7: Build output
        # -------------------------------------------------------------------
        out = pd.DataFrame({
            "Client Name": df[client_col] if client_col else "",
            "Product House": product_house,
            "Commission Month": cm,
            "Contract Number": df[contract_col],
            "Total Commission": df[total_col],
            "Planner": df[planner_col] if planner_col else planner_default,
        })


        out = _standardise_output(out).reset_index(drop=True)
        _add_step(debug, 7, "Build engineered output", {"engineered_shape": out.shape})


        return out, debug


    except Exception as e:
        debug["errors"].append(f"{type(e).__name__}: {e}")
        return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


def read_dischealth_silk_engineered(file_path, comm_month=None, product_house="Dischealth_Silk", planner_default="", comm_tables_main_df=None, **kwargs):
    out, debug = read_dischealth_engineered(
        file_path=file_path,
        comm_month=comm_month,
        product_house=product_house,
        planner_default=planner_default,
        comm_tables_main_df=comm_tables_main_df,
        **kwargs
    )
    debug["reader_name"] = "read_dischealth_silk_engineered"
    debug["inputs"]["product_house"] = product_house
    return out, debug

# ---------------------------------------------------------------------------
# Engineered Reader: Discovery Life (Unify)
# ---------------------------------------------------------------------------


def read_disclife_unify_engineered(
    file_path,
    comm_month=None,
    product_house="Disclife",
    planner_default="",
    comm_tables_main_df=None,
    **kwargs
    ):
    debug = _new_debug(
        "read_disclife_unify_engineered",
        file_path,
        inputs={
            "comm_month": comm_month,
            "product_house": product_house,
            "planner_default": planner_default
        }
    )


    try:
        # -------------------------------------------------------------------
        # Step 1: Read raw sheet
        # -------------------------------------------------------------------
        raw_df = pd.read_excel(file_path, sheet_name=0, header=None)
        _add_step(debug, 1, "Read raw sheet (no header)", {"raw_shape": raw_df.shape})


        # -------------------------------------------------------------------
        # Step 2: Find header row (col0 == 'Broker No')
        # -------------------------------------------------------------------
        header_row = _find_row_idx_in_col0(raw_df, "Broker No", max_scan=500)
        _add_step(debug, 2, "Locate header row (col0 == 'Broker No')", {"header_row": header_row})


        if header_row is None:
            debug["warnings"].append("Header row not found (Broker No).")
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 3: Promote header row
        # -------------------------------------------------------------------
        df = raw_df.copy()
        df.columns = df.iloc[header_row].astype(str).str.strip()
        df = df.iloc[header_row + 1:].reset_index(drop=True)
        df = df.dropna(axis=1, how="all")
        df.columns = [str(c).strip() for c in df.columns]


        _add_step(debug, 3, "Promote header row", {"headers": list(df.columns)})


        # -------------------------------------------------------------------
        # Step 4: Lookup mapping
        # -------------------------------------------------------------------
        mapping_row = _get_mapping_row_for_product_house(comm_tables_main_df, product_house)


        if mapping_row is None:
            debug["warnings"].append("No lookup mapping row found.")
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        col_map = _build_column_map_from_lookup(df, mapping_row)
        _add_step(debug, 4, "Build column map from lookup", {"column_map": col_map})


        contract_col = col_map.get("contract_col")
        total_col = col_map.get("total_col")
        client_col = col_map.get("client_col")
        planner_col = col_map.get("planner_col")
        comm_date_col = col_map.get("comm_date_col")


        if contract_col is None or total_col is None:
            debug["warnings"].append("Critical columns missing.")
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 5: Clean + filter
        # -------------------------------------------------------------------
        df[total_col] = _to_numeric(df[total_col])
        df = df[df[total_col].notna()].copy()


        df[contract_col] = _clean_contract(df[contract_col])
        df = df[df[contract_col].astype(str).str.strip().ne("")].copy()


        if client_col:
            df[client_col] = _clean_text(df[client_col])
        else:
            df["__client_fallback__"] = ""


        if planner_col:
            df[planner_col] = _clean_text(df[planner_col])


        _add_step(debug, 5, "Filter valid rows", {"filtered_shape": df.shape})


        # -------------------------------------------------------------------
        # Step 6: Commission month
        # -------------------------------------------------------------------
        if comm_date_col and comm_date_col in df.columns:
            cm = _coalesce_comm_month(df[[comm_date_col]].copy(), comm_month, file_path=file_path)
        else:
            cm = _coalesce_comm_month(df, comm_month, file_path=file_path)


        _add_step(debug, 6, "Determine commission month", {"commission_month": cm})


        # -------------------------------------------------------------------
        # Step 7: Standard output
        # -------------------------------------------------------------------
        out = pd.DataFrame({
            "Client Name": df[client_col] if client_col else df.get("__client_fallback__", ""),
            "Product House": product_house,
            "Commission Month": cm,
            "Contract Number": df[contract_col],
            "Total Commission": df[total_col],
            "Planner": df[planner_col] if planner_col else planner_default,
        })


        out = _standardise_output(out).reset_index(drop=True)
        _add_step(debug, 7, "Build engineered output", {"engineered_shape": out.shape})


        return out, debug


    except Exception as e:
        debug["errors"].append(f"{type(e).__name__}: {e}")
        return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


# ---------------------------------------------------------------------------
# Engineered Reader: Discovery Life (Silk)
# ---------------------------------------------------------------------------


def read_disclife_silk_engineered(
    file_path,
    comm_month=None,
    product_house="Disclife_Silk",
    planner_default="",
    comm_tables_main_df=None,
    **kwargs
    ):
    out, debug = read_disclife_unify_engineered(
        file_path=file_path,
        comm_month=comm_month,
        product_house=product_house,
        planner_default=planner_default,
        comm_tables_main_df=comm_tables_main_df,
        **kwargs
    )


    debug["reader_name"] = "read_disclife_silk_engineered"
    debug["inputs"]["product_house"] = product_house


    return out, debug




def read_hollard_st_engineered(
    file_path,
    comm_month=None,
    product_house="Hollard_ST",
    planner_default="",
    comm_tables_main_df=None,
    **kwargs
    ):
    debug = _new_debug(
        "read_hollard_st_engineered",
        file_path,
        inputs={
            "comm_month": comm_month,
            "product_house": product_house,
            "planner_default": planner_default,
        },
    )


    try:
        # -------------------------------------------------------------------
        # Step 1: Load workbook + select first sheet
        # -------------------------------------------------------------------
        wb = openpyxl.load_workbook(file_path, data_only=True)
        ws = wb.worksheets[0]
        _add_step(debug, 1, "Load workbook and select first sheet", {"sheet_name": ws.title})


        # -------------------------------------------------------------------
        # Step 2: Read raw range
        #   Hollard statement has a header line like:
        #   Client Name | Policy Number | ... | Commission (EXCL VAT) | ...
        # -------------------------------------------------------------------
        range_to_read = "A1:Z2000"
        data = [[cell.value for cell in row] for row in ws[range_to_read]]
        raw_df = pd.DataFrame(data)
        _add_step(debug, 2, "Read raw range into DataFrame", {"range_to_read": range_to_read, "raw_shape": raw_df.shape})


        # -------------------------------------------------------------------
        # Step 3: Detect header row
        # -------------------------------------------------------------------
        header_row = _find_header_row_by_tokens(
            raw_df,
            required_tokens=["Client Name", "Policy Number", "Commission"],
            max_scan=120
        )
        _add_step(debug, 3, "Detect header row", {"header_row": header_row})


        # -------------------------------------------------------------------
        # Step 4: Promote header row and clean columns
        # -------------------------------------------------------------------
        df = raw_df.copy()
        df.columns = df.iloc[header_row].astype(str).str.strip()
        df = df.iloc[header_row + 1:].reset_index(drop=True)
        df = df.dropna(axis=1, how="all")
        df.columns = [str(c).strip() for c in df.columns]
        _add_step(debug, 4, "Promote header row and clean headers", {"headers": list(df.columns)})


        # -------------------------------------------------------------------
        # Step 5: Lookup-driven column map
        # -------------------------------------------------------------------
        mapping_row = _get_mapping_row_for_product_house(comm_tables_main_df, product_house)
        if mapping_row is None:
            debug["warnings"].append("No lookup mapping row found for product_house. Returning empty DF.")
            _add_step(debug, 5, "Lookup mapping row not found", {"product_house": product_house})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        col_map = _build_column_map_from_lookup(df, mapping_row)
        _add_step(debug, 5, "Build column map from lookup", {"column_map": col_map})


        contract_col = col_map.get("contract_col")
        total_col = col_map.get("total_col")
        client_col = col_map.get("client_col")
        planner_col = col_map.get("planner_col")


        if contract_col is None or total_col is None:
            debug["warnings"].append("Critical mapped columns missing (contract/total). Returning empty DF.")
            _add_step(debug, 6, "Return empty output (missing critical columns)", {"contract_col": contract_col, "total_col": total_col})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 6: Clean + filter rows
        # -------------------------------------------------------------------
        df[total_col] = _to_numeric(df[total_col])
        df = df[df[total_col].notna()].copy()


        df[contract_col] = _clean_contract(df[contract_col])
        df = df[df[contract_col].astype(str).str.strip().ne("")].copy()


        if client_col is not None and client_col in df.columns:
            df[client_col] = _clean_text(df[client_col])
        else:
            df["__client_fallback__"] = ""
            debug["warnings"].append("Client mapped column missing. Using blank fallback.")


        if planner_col is not None and planner_col in df.columns:
            df[planner_col] = _clean_text(df[planner_col])


        _add_step(debug, 6, "Filter valid rows", {"filtered_shape": df.shape})


        # -------------------------------------------------------------------
        # Step 7: Determine commission month
        # -------------------------------------------------------------------
        cm = _coalesce_comm_month(df, comm_month, file_path=file_path)
        _add_step(debug, 7, "Determine commission month", {"commission_month": cm})


        # -------------------------------------------------------------------
        # Step 8: Build standard output
        # -------------------------------------------------------------------
        out = pd.DataFrame({
            "Client Name": df[client_col] if client_col is not None else df.get("__client_fallback__", ""),
            "Product House": product_house,
            "Commission Month": cm,
            "Contract Number": df[contract_col],
            "Total Commission": df[total_col],
            "Planner": df[planner_col] if planner_col is not None else planner_default,
        })


        out = _standardise_output(out).reset_index(drop=True)
        _add_step(debug, 8, "Build engineered output", {"engineered_shape": out.shape, "engineered_head_10": out.head(10)})


        return out, debug


    except Exception as e:
        debug["errors"].append(f"{type(e).__name__}: {e}")
        _add_step(debug, 999, "Exception occurred - returning empty DF", {"exception": f"{type(e).__name__}: {e}"})
        return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug



def read_kaelo_engineered(
    file_path,
    comm_month=None,
    product_house="Kaelo",
    planner_default="",
    comm_tables_main_df=None,
    **kwargs
    ):
    debug = _new_debug(
        "read_kaelo_engineered",
        file_path,
        inputs={
            "comm_month": comm_month,
            "product_house": product_house,
            "planner_default": planner_default,
        },
    )


    try:
        # -------------------------------------------------------------------
        # Step 1: Load workbook + select first sheet
        # -------------------------------------------------------------------
        wb = openpyxl.load_workbook(file_path, data_only=True)
        ws = wb.worksheets[0]
        _add_step(debug, 1, "Load workbook and select first sheet", {"sheet_name": ws.title})


        # -------------------------------------------------------------------
        # Step 2: Read raw range
        # -------------------------------------------------------------------
        range_to_read = "A1:AZ3000"
        data = [[cell.value for cell in row] for row in ws[range_to_read]]
        raw_df = pd.DataFrame(data)
        _add_step(debug, 2, "Read raw range into DataFrame", {"range_to_read": range_to_read, "raw_shape": raw_df.shape})


        # -------------------------------------------------------------------
        # Step 3: Detect header row
        #   Look for the Kaelo table header row which includes "Policy Number"
        #   and "Premium Commission"
        # -------------------------------------------------------------------
        header_row = _find_header_row_by_tokens(
            raw_df,
            required_tokens=["Policy Number", "Premium Commission"],
            max_scan=220
        )
        _add_step(debug, 3, "Detect header row", {"header_row": header_row})


        # -------------------------------------------------------------------
        # Step 4: Promote header row and clean columns
        # -------------------------------------------------------------------
        df = raw_df.copy()
        df.columns = df.iloc[header_row].astype(str).str.strip()
        df = df.iloc[header_row + 1:].reset_index(drop=True)
        df = df.dropna(axis=1, how="all")
        df.columns = [str(c).strip() for c in df.columns]
        _add_step(debug, 4, "Promote header row and clean headers", {"headers": list(df.columns)})


        # -------------------------------------------------------------------
        # Step 5: Lookup-driven column map
        # -------------------------------------------------------------------
        mapping_row = _get_mapping_row_for_product_house(comm_tables_main_df, product_house)
        if mapping_row is None:
            debug["warnings"].append("No lookup mapping row found for product_house. Returning empty DF.")
            _add_step(debug, 5, "Lookup mapping row not found", {"product_house": product_house})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        col_map = _build_column_map_from_lookup(df, mapping_row)
        _add_step(debug, 5, "Build column map from lookup", {"column_map": col_map})


        contract_col = col_map.get("contract_col")
        total_col = col_map.get("total_col")
        client_col = col_map.get("client_col")
        planner_col = col_map.get("planner_col")


        if contract_col is None or total_col is None:
            debug["warnings"].append("Critical mapped columns missing (contract/total). Returning empty DF.")
            _add_step(debug, 6, "Return empty output (missing critical columns)", {"contract_col": contract_col, "total_col": total_col})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 6: Clean + filter rows
        # -------------------------------------------------------------------
        df[total_col] = _to_numeric(df[total_col])
        df = df[df[total_col].notna()].copy()


        df[contract_col] = _clean_contract(df[contract_col])
        df = df[df[contract_col].astype(str).str.strip().ne("")].copy()


        if client_col is not None and client_col in df.columns:
            df[client_col] = _clean_text(df[client_col])
        else:
            df["__client_fallback__"] = ""
            debug["warnings"].append("Client mapped column missing. Using blank fallback.")


        if planner_col is not None and planner_col in df.columns:
            df[planner_col] = _clean_text(df[planner_col])


        _add_step(debug, 6, "Filter valid rows", {"filtered_shape": df.shape})


        # -------------------------------------------------------------------
        # Step 7: Determine commission month
        # -------------------------------------------------------------------
        cm = _coalesce_comm_month(df, comm_month, file_path=file_path)
        _add_step(debug, 7, "Determine commission month", {"commission_month": cm})


        # -------------------------------------------------------------------
        # Step 8: Build standard output
        # -------------------------------------------------------------------
        out = pd.DataFrame({
            "Client Name": df[client_col] if client_col is not None else df.get("__client_fallback__", ""),
            "Product House": product_house,
            "Commission Month": cm,
            "Contract Number": df[contract_col],
            "Total Commission": df[total_col],
            "Planner": df[planner_col] if planner_col is not None else planner_default,
        })


        out = _standardise_output(out).reset_index(drop=True)
        _add_step(debug, 8, "Build engineered output", {"engineered_shape": out.shape, "engineered_head_10": out.head(10)})


        return out, debug


    except Exception as e:
        debug["errors"].append(f"{type(e).__name__}: {e}")
        _add_step(debug, 999, "Exception occurred - returning empty DF", {"exception": f"{type(e).__name__}: {e}"})
        return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


def read_liberty_engineered(
    file_path,
    comm_month=None,
    product_house="Liberty",
    planner_default="",
    comm_tables_main_df=None,
    **kwargs
    ):
    debug = _new_debug(
        "read_liberty_engineered",
        file_path,
        inputs={
            "comm_month": comm_month,
            "product_house": product_house,
            "planner_default": planner_default,
        },
    )


    try:
        # -------------------------------------------------------------------
        # Step 1: Read first sheet as a normal table
        # -------------------------------------------------------------------
        df = pd.read_excel(file_path, sheet_name=0)
        _add_step(debug, 1, "Read Excel sheet as table", {"shape": df.shape, "headers": list(df.columns)})


        if df is None or df.empty:
            debug["warnings"].append("Liberty sheet read returned empty DF.")
            _add_step(debug, 2, "Return empty output (empty df)", {})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 2: Lookup-driven column map
        # -------------------------------------------------------------------
        mapping_row = _get_mapping_row_for_product_house(comm_tables_main_df, product_house)
        if mapping_row is None:
            debug["warnings"].append("No lookup mapping row found for product_house. Returning empty DF.")
            _add_step(debug, 2, "Lookup mapping row not found", {"product_house": product_house})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        col_map = _build_column_map_from_lookup(df, mapping_row)
        _add_step(debug, 2, "Build column map from lookup", {"column_map": col_map})


        contract_col = col_map.get("contract_col")
        total_col = col_map.get("total_col")
        client_col = col_map.get("client_col")
        planner_col = col_map.get("planner_col")


        if contract_col is None or total_col is None:
            debug["warnings"].append("Critical mapped columns missing (contract/total). Returning empty DF.")
            _add_step(debug, 3, "Return empty output (missing critical columns)", {"contract_col": contract_col, "total_col": total_col})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 3: Clean + filter rows
        # -------------------------------------------------------------------
        df[total_col] = _to_numeric(df[total_col])
        df = df[df[total_col].notna()].copy()


        df[contract_col] = _clean_contract(df[contract_col])
        df = df[df[contract_col].astype(str).str.strip().ne("")].copy()


        if client_col is not None and client_col in df.columns:
            df[client_col] = _clean_text(df[client_col])
        else:
            df["__client_fallback__"] = ""
            debug["warnings"].append("Client mapped column missing. Using blank fallback.")


        if planner_col is not None and planner_col in df.columns:
            df[planner_col] = _clean_text(df[planner_col])


        _add_step(debug, 3, "Filter valid rows", {"filtered_shape": df.shape})


        # -------------------------------------------------------------------
        # Step 4: Determine commission month
        # -------------------------------------------------------------------
        cm = _coalesce_comm_month(df, comm_month, file_path=file_path)
        _add_step(debug, 4, "Determine commission month", {"commission_month": cm})


        # -------------------------------------------------------------------
        # Step 5: Build standard output
        # -------------------------------------------------------------------
        out = pd.DataFrame({
            "Client Name": df[client_col] if client_col is not None else df.get("__client_fallback__", ""),
            "Product House": product_house,
            "Commission Month": cm,
            "Contract Number": df[contract_col],
            "Total Commission": df[total_col],
            "Planner": df[planner_col] if planner_col is not None else planner_default,
        })


        out = _standardise_output(out).reset_index(drop=True)
        _add_step(debug, 5, "Build engineered output", {"engineered_shape": out.shape, "engineered_head_10": out.head(10)})


        return out, debug


    except Exception as e:
        debug["errors"].append(f"{type(e).__name__}: {e}")
        _add_step(debug, 999, "Exception occurred - returning empty DF", {"exception": f"{type(e).__name__}: {e}"})
        return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug



def read_momentum_mandy_engineered(
    file_path,
    comm_month=None,
    product_house="Momentum_Mandy",
    planner_default="",
    comm_tables_main_df=None,
    **kwargs
    ):
    debug = _new_debug(
        "read_momentum_mandy_engineered",
        file_path,
        inputs={
            "comm_month": comm_month,
            "product_house": product_house,
            "planner_default": planner_default
        }
    )


    try:
        # -------------------------------------------------------------------
        # Step 1: Read raw (no header) - pandas works fine for this xlsx
        # -------------------------------------------------------------------
        raw_df = pd.read_excel(file_path, sheet_name=0, header=None)
        _add_step(debug, 1, "Read raw sheet (header=None)", {"raw_shape": raw_df.shape})


        # -------------------------------------------------------------------
        # Step 2: Detect header row (token based)
        # -------------------------------------------------------------------
        header_row = _find_header_row_by_tokens(
            raw_df,
            required_tokens=["Contract", "Commission"],
            max_scan=80
        )
        _add_step(debug, 2, "Detect header row by tokens", {"header_row": header_row})


        # -------------------------------------------------------------------
        # Step 3: Promote header row + clean
        # -------------------------------------------------------------------
        df = raw_df.copy()
        df.columns = df.iloc[header_row].astype(str).str.strip()
        df = df.iloc[header_row + 1:].reset_index(drop=True)
        df = df.dropna(axis=1, how="all")
        df.columns = [str(c).strip() for c in df.columns]
        _add_step(debug, 3, "Promote header row and clean headers", {"headers": list(df.columns)})


        # -------------------------------------------------------------------
        # Step 4: Lookup-driven column map
        # -------------------------------------------------------------------
        mapping_row = _get_mapping_row_for_product_house(comm_tables_main_df, product_house)
        if mapping_row is None:
            debug["warnings"].append("No lookup mapping row found for product_house. Returning empty DF.")
            _add_step(debug, 4, "Lookup mapping row not found", {"product_house": product_house})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        col_map = _build_column_map_from_lookup(df, mapping_row)
        _add_step(debug, 4, "Build column map from lookup", {"column_map": col_map})


        contract_col = col_map.get("contract_col")
        total_col = col_map.get("total_col")
        client_col = col_map.get("client_col")
        planner_col = col_map.get("planner_col")


        if contract_col is None or total_col is None:
            debug["warnings"].append("Critical mapped columns missing (contract/total). Returning empty DF.")
            _add_step(debug, 5, "Return empty output (missing critical columns)", {})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 5: Clean + filter rows
        # -------------------------------------------------------------------
        df[total_col] = _to_numeric(df[total_col])
        df = df[df[total_col].notna()].copy()


        df[contract_col] = _clean_contract(df[contract_col])
        df = df[df[contract_col].astype(str).str.strip().ne("")].copy()


        if client_col is not None:
            df[client_col] = _clean_text(df[client_col])
        else:
            df["__client_fallback__"] = ""
            debug["warnings"].append("Client mapped column missing. Using blank fallback.")


        if planner_col is not None:
            df[planner_col] = _clean_text(df[planner_col])


        _add_step(debug, 5, "Filter valid rows", {"filtered_shape": df.shape})


        # -------------------------------------------------------------------
        # Step 6: Determine commission month
        # -------------------------------------------------------------------
        cm = _coalesce_comm_month(df, comm_month, file_path=file_path)
        _add_step(debug, 6, "Determine commission month", {"commission_month": cm})


        # -------------------------------------------------------------------
        # Step 7: Build standard output
        # -------------------------------------------------------------------
        out = pd.DataFrame({
            "Client Name": df[client_col] if client_col is not None else df.get("__client_fallback__", ""),
            "Product House": product_house,
            "Commission Month": cm,
            "Contract Number": df[contract_col],
            "Total Commission": df[total_col],
            "Planner": df[planner_col] if planner_col is not None else planner_default,
        })


        out = _standardise_output(out).reset_index(drop=True)
        _add_step(debug, 7, "Build engineered output", {"engineered_shape": out.shape, "engineered_head_10": out.head(10)})


        return out, debug


    except Exception as e:
        debug["errors"].append(f"{type(e).__name__}: {e}")
        _add_step(debug, 999, "Exception occurred - returning empty DF", {"exception": f"{type(e).__name__}: {e}"})
        return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug




def _read_excel_to_raw_df_best_effort(file_path: str, debug: dict, max_rows: int = 600, max_cols: int = 60) -> pd.DataFrame:
    """
    Best effort loader for tricky formats like .xls:
      1) try pandas read_excel(header=None)
      2) fallback to xlwings (Excel required)
    Returns a raw_df with header=None equivalent.
    """
    # -------------------------
    # Attempt 1: pandas
    # -------------------------
    try:
        raw_df = pd.read_excel(file_path, sheet_name=0, header=None)
        _add_step(debug, 1, "Read raw sheet via pandas (header=None)", {"raw_shape": raw_df.shape})
        return raw_df
    except Exception as e:
        debug["warnings"].append(f"pandas read_excel failed, will try xlwings fallback. Error: {type(e).__name__}: {e}")
        _add_step(debug, 1, "pandas read_excel failed", {"error": f"{type(e).__name__}: {e}"})


    # -------------------------
    # Attempt 2: xlwings
    # -------------------------
    app = None
    wb = None
    try:
        app = xw.App(visible=False, add_book=False)
        app.display_alerts = False
        app.screen_updating = False


        wb = app.books.open(file_path, update_links=False, read_only=True)
        sh = wb.sheets[0]


        # pull a bounded used-range-like area (fast + safe)
        rng = sh.range((1, 1), (max_rows, max_cols)).value
        raw_df = pd.DataFrame(rng)
        _add_step(debug, 2, "Read raw sheet via xlwings fallback", {"raw_shape": raw_df.shape, "bounds": f"1,1 to {max_rows},{max_cols}"})
        return raw_df


    except Exception as e:
        debug["errors"].append(f"xlwings fallback failed: {type(e).__name__}: {e}")
        _add_step(debug, 999, "xlwings fallback failed", {"error": f"{type(e).__name__}: {e}"})
        return pd.DataFrame()


    finally:
        try:
            if wb is not None:
                wb.close()
        except Exception:
            pass
        try:
            if app is not None:
                app.quit()
        except Exception:
            try:
                app.kill()
            except Exception:
                pass


def read_momentum_mfp_engineered(
    file_path,
    comm_month=None,
    product_house="Momentum_MFP",
    planner_default="",
    comm_tables_main_df=None,
    **kwargs
    ):
    debug = _new_debug(
        "read_momentum_mfp_engineered",
        file_path,
        inputs={
            "comm_month": comm_month,
            "product_house": product_house,
            "planner_default": planner_default
        }
    )


    try:
        # -------------------------------------------------------------------
        # Step 1: Load raw df (handles .xls via xlwings if needed)
        # -------------------------------------------------------------------
        raw_df = _read_excel_to_raw_df_best_effort(file_path, debug=debug, max_rows=1200, max_cols=80)
        if raw_df is None or raw_df.empty:
            debug["warnings"].append("Raw DF empty after best-effort read. Returning empty output.")
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 2: Detect header row (token based)
        # You may adjust required_tokens later once we see the exact headers
        # -------------------------------------------------------------------
        header_row = _find_header_row_by_tokens(
            raw_df,
            required_tokens=["Contract", "Commission"],
            max_scan=120
        )
        _add_step(debug, 3, "Detect header row by tokens", {"header_row": header_row})


        # -------------------------------------------------------------------
        # Step 3: Promote header row + clean
        # -------------------------------------------------------------------
        df = raw_df.copy()
        df.columns = df.iloc[header_row].astype(str).str.strip()
        df = df.iloc[header_row + 1:].reset_index(drop=True)
        df = df.dropna(axis=1, how="all")
        df.columns = [str(c).strip() for c in df.columns]
        _add_step(debug, 4, "Promote header row and clean headers", {"headers": list(df.columns)})


        # -------------------------------------------------------------------
        # Step 4: Lookup-driven column map
        # -------------------------------------------------------------------
        mapping_row = _get_mapping_row_for_product_house(comm_tables_main_df, product_house)
        if mapping_row is None:
            debug["warnings"].append("No lookup mapping row found for product_house. Returning empty DF.")
            _add_step(debug, 5, "Lookup mapping row not found", {"product_house": product_house})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        col_map = _build_column_map_from_lookup(df, mapping_row)
        _add_step(debug, 5, "Build column map from lookup", {"column_map": col_map})


        contract_col = col_map.get("contract_col")
        total_col = col_map.get("total_col")
        client_col = col_map.get("client_col")
        planner_col = col_map.get("planner_col")


        if contract_col is None or total_col is None:
            debug["warnings"].append("Critical mapped columns missing (contract/total). Returning empty DF.")
            _add_step(debug, 6, "Return empty output (missing critical columns)", {})
            return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug


        # -------------------------------------------------------------------
        # Step 5: Clean + filter rows
        # -------------------------------------------------------------------
        df[total_col] = _to_numeric(df[total_col])
        df = df[df[total_col].notna()].copy()


        df[contract_col] = _clean_contract(df[contract_col])
        df = df[df[contract_col].astype(str).str.strip().ne("")].copy()


        if client_col is not None:
            df[client_col] = _clean_text(df[client_col])
        else:
            df["__client_fallback__"] = ""
            debug["warnings"].append("Client mapped column missing. Using blank fallback.")


        if planner_col is not None:
            df[planner_col] = _clean_text(df[planner_col])


        _add_step(debug, 7, "Filter valid rows", {"filtered_shape": df.shape})


        # -------------------------------------------------------------------
        # Step 6: Determine commission month
        # -------------------------------------------------------------------
        cm = _coalesce_comm_month(df, comm_month, file_path=file_path)
        _add_step(debug, 8, "Determine commission month", {"commission_month": cm})


        # -------------------------------------------------------------------
        # Step 7: Build standard output
        # -------------------------------------------------------------------
        out = pd.DataFrame({
            "Client Name": df[client_col] if client_col is not None else df.get("__client_fallback__", ""),
            "Product House": product_house,
            "Commission Month": cm,
            "Contract Number": df[contract_col],
            "Total Commission": df[total_col],
            "Planner": df[planner_col] if planner_col is not None else planner_default,
        })


        out = _standardise_output(out).reset_index(drop=True)
        _add_step(debug, 9, "Build engineered output", {"engineered_shape": out.shape, "engineered_head_10": out.head(10)})


        return out, debug


    except Exception as e:
        debug["errors"].append(f"{type(e).__name__}: {e}")
        _add_step(debug, 999, "Exception occurred - returning empty DF", {"exception": f"{type(e).__name__}: {e}"})
        return pd.DataFrame(columns=STANDARD_OUTPUT_COLUMNS), debug





# ---------------------------------------------------------------------------
# F0: Helper Utils (shared)
# ---------------------------------------------------------------------------
def _norm_col(c) -> str:
    if c is None:
        return ""
    s = str(c).replace("\n", " ").replace("\r", " ")
    s = re.sub(r"\s+", " ", s).strip().lower()
    return s


def _find_col(df: pd.DataFrame, candidates_norm: list[str]):
    """
    candidates_norm: list of already-normalised candidate strings
    Returns the actual df column name or None.
    """
    col_map = {_norm_col(c): c for c in df.columns}
    for cand in candidates_norm:
        if cand in col_map:
            return col_map[cand]


    # fallback: contains match
    for norm_name, actual in col_map.items():
        for cand in candidates_norm:
            if cand in norm_name:
                return actual
    return None


def _clean_money_to_float(x):
    """
    Handles:
      - "R46.54", "R146.45-", "1 234.56", "(123.45)"
    Returns float or np.nan
    """
    if pd.isna(x):
        return np.nan


    s = str(x).strip()


    # trailing minus
    trailing_minus = s.endswith("-")
    if trailing_minus:
        s = s[:-1].strip()


    # parentheses negative
    paren_neg = s.startswith("(") and s.endswith(")")
    if paren_neg:
        s = s[1:-1].strip()


    # remove currency + spaces + commas
    s = s.replace("R", "")
    s = s.replace("\u00a0", " ")  # NBSP
    s = re.sub(r"\s+", "", s)
    s = s.replace(",", "")


    try:
        val = float(s)
        if trailing_minus or paren_neg:
            val = -val
        return val
    except:
        return np.nan


def _clean_text(x):
    if pd.isna(x):
        return ""
    return re.sub(r"\s+", " ", str(x)).strip()


def _clean_contract(x):
    if pd.isna(x):
        return ""
    s = str(x)
    s = s.replace("\u00a0", " ")
    s = re.sub(r"\s+", "", s)
    return s.strip()




# ---------------------------------------------------------------------------
# Engineered Reader: MUA
# ---------------------------------------------------------------------------
def read_mua_engineered(file_path: str, comm_month=None, comm_tables_main_df=None):
    debug_info = {
        "reader_name": "read_mua_engineered",
        "file_path": file_path,
        "inputs": {
            "comm_month": comm_month,
            "comm_tables_main_df_shape": getattr(comm_tables_main_df, "shape", None)
        },
        "steps": [],
        "warnings": [],
        "errors": []
    }


    try:
        # ------------------------------------------------------------
        # Step 1: Read file
        # ------------------------------------------------------------
        xls = pd.ExcelFile(file_path)
        sheet_name = "Broker Commission Statement" if "Broker Commission Statement" in xls.sheet_names else xls.sheet_names[0]


        df_raw = pd.read_excel(file_path, sheet_name=sheet_name)
        debug_info["steps"].append({
            "step_no": 1,
            "step_label": "Read Excel (MUA)",
            "vars": {
                "sheet_name": sheet_name,
                "df_raw_shape": df_raw.shape,
                "df_raw_cols": list(df_raw.columns)[:30]
            }
        })


        # ------------------------------------------------------------
        # Step 2: Column mapping
        # ------------------------------------------------------------
        policy_col = _find_col(df_raw, ["policy number", "policy no", "policy"])
        holder_col = _find_col(df_raw, ["policy holder", "policyholder", "client name", "insured", "member"])
        paid_col   = _find_col(df_raw, ["paid"])
        comm_col   = _find_col(df_raw, ["commission (excl vat)", "commission excl vat", "commission"])
        broker_col = _find_col(df_raw, ["broker", "advisor", "planner"])


        debug_info["steps"].append({
            "step_no": 2,
            "step_label": "Map columns",
            "vars": {
                "policy_col": policy_col,
                "holder_col": holder_col,
                "paid_col": paid_col,
                "comm_col": comm_col,
                "broker_col": broker_col
            }
        })


        if policy_col is None or holder_col is None:
            msg = "Missing required columns (policy/holder)."
            debug_info["errors"].append(msg)
            return pd.DataFrame(), debug_info


        amt_source_col = paid_col if paid_col is not None else comm_col
        if amt_source_col is None:
            msg = "Missing required amount column (Paid/Commission)."
            debug_info["errors"].append(msg)
            return pd.DataFrame(), debug_info


        # ------------------------------------------------------------
        # Step 3: Build output DF
        # ------------------------------------------------------------
        out = pd.DataFrame({
            "Client Name": df_raw[holder_col].apply(_clean_text),
            "Product House": "mua",
            "Commission Month": comm_month,
            "Contract Number": df_raw[policy_col].apply(_clean_contract),
            "Total Commission": df_raw[amt_source_col].apply(_clean_money_to_float),
            "Planner": df_raw[broker_col].apply(_clean_text) if broker_col is not None else ""
        })


        # Clean rows
        out = out[out["Contract Number"].astype(str).str.len() > 0]
        out = out.dropna(subset=["Total Commission"], how="all")


        debug_info["steps"].append({
            "step_no": 3,
            "step_label": "Create output DF",
            "vars": {
                "out_shape": out.shape,
                "out_head": out.head(5)
            }
        })


        return out, debug_info


    except Exception as e:
        debug_info["errors"].append(f"{type(e).__name__}: {e}")
        debug_info["errors"].append(traceback.format_exc())
        return pd.DataFrame(), debug_info




# ---------------------------------------------------------------------------
# Engineered Reader: NEDGROUP
# ---------------------------------------------------------------------------
def read_nedgroup_engineered(file_path: str, comm_month=None, comm_tables_main_df=None):
    debug_info = {
        "reader_name": "read_nedgroup_engineered",
        "file_path": file_path,
        "inputs": {
            "comm_month": comm_month,
            "comm_tables_main_df_shape": getattr(comm_tables_main_df, "shape", None)
        },
        "steps": [],
        "warnings": [],
        "errors": []
    }


    try:
        # ------------------------------------------------------------
        # Step 1: Read file
        # ------------------------------------------------------------
        xls = pd.ExcelFile(file_path)
        sheet_name = "Sheet1" if "Sheet1" in xls.sheet_names else xls.sheet_names[0]


        df_raw = pd.read_excel(file_path, sheet_name=sheet_name)
        debug_info["steps"].append({
            "step_no": 1,
            "step_label": "Read Excel (NEDGROUP)",
            "vars": {
                "sheet_name": sheet_name,
                "df_raw_shape": df_raw.shape,
                "df_raw_cols": list(df_raw.columns)[:30]
            }
        })


        # ------------------------------------------------------------
        # Step 2: Column mapping
        # ------------------------------------------------------------
        investor_col = _find_col(df_raw, ["investor"])
        account_col  = _find_col(df_raw, ["account number", "account no", "account"])
        fees_col     = _find_col(df_raw, ["fees earned (incl. vat)", "fees earned", "fee earned"])


        debug_info["steps"].append({
            "step_no": 2,
            "step_label": "Map columns",
            "vars": {
                "investor_col": investor_col,
                "account_col": account_col,
                "fees_col": fees_col
            }
        })


        if investor_col is None or account_col is None or fees_col is None:
            msg = "Missing required columns (investor/account/fees)."
            debug_info["errors"].append(msg)
            return pd.DataFrame(), debug_info


        # ------------------------------------------------------------
        # Step 3: Drop blanks / spacer rows
        # ------------------------------------------------------------
        df_work = df_raw.copy()
        before = df_work.shape
        df_work = df_work.dropna(subset=[account_col])
        after = df_work.shape


        debug_info["steps"].append({
            "step_no": 3,
            "step_label": "Drop spacer rows (account blank)",
            "vars": {
                "before_shape": before,
                "after_shape": after
            }
        })


        # ------------------------------------------------------------
        # Step 4: Build output
        # ------------------------------------------------------------
        out = pd.DataFrame({
            "Client Name": df_work[investor_col].apply(_clean_text),
            "Product House": "nedgroup",
            "Commission Month": comm_month,
            "Contract Number": df_work[account_col].apply(_clean_contract),
            "Total Commission": df_work[fees_col].apply(_clean_money_to_float),
            "Planner": ""
        })


        out = out[out["Contract Number"].astype(str).str.len() > 0]
        out = out.dropna(subset=["Total Commission"], how="all")


        debug_info["steps"].append({
            "step_no": 4,
            "step_label": "Create output DF",
            "vars": {
                "out_shape": out.shape,
                "out_head": out.head(5)
            }
        })


        return out, debug_info


    except Exception as e:
        debug_info["errors"].append(f"{type(e).__name__}: {e}")
        debug_info["errors"].append(traceback.format_exc())
        return pd.DataFrame(), debug_info



# ---------------------------------------------------------------------------
# Engineered Reader: OLDMUTUAL LIFE INVEST
# ---------------------------------------------------------------------------
def read_old_mutual_life_invest_engineered(file_path: str, comm_month=None, comm_tables_main_df=None):
    debug_info = {
        "reader_name": "read_oldmutual_life_invest_engineered",
        "file_path": file_path,
        "inputs": {
            "comm_month": comm_month,
            "comm_tables_main_df_shape": getattr(comm_tables_main_df, "shape", None)
        },
        "steps": [],
        "warnings": [],
        "errors": []
    }


    try:
        # ------------------------------------------------------------
        # Step 1: Read file
        # ------------------------------------------------------------
        xls = pd.ExcelFile(file_path)
        sheet_name = "Sheet1" if "Sheet1" in xls.sheet_names else xls.sheet_names[0]


        df_raw = pd.read_excel(file_path, sheet_name=sheet_name)
        debug_info["steps"].append({
            "step_no": 1,
            "step_label": "Read Excel (OLDMUTUAL LIFE INVEST)",
            "vars": {
                "sheet_name": sheet_name,
                "df_raw_shape": df_raw.shape,
                "df_raw_cols": list(df_raw.columns)[:30]
            }
        })


        # ------------------------------------------------------------
        # Step 2: Column mapping
        # ------------------------------------------------------------
        policy_col = _find_col(df_raw, ["policy", "policy number", "policy no"])
        client_col = _find_col(df_raw, ["client name", "client"])
        amount_col = _find_col(df_raw, ["amount", "total"])


        debug_info["steps"].append({
            "step_no": 2,
            "step_label": "Map columns",
            "vars": {
                "policy_col": policy_col,
                "client_col": client_col,
                "amount_col": amount_col
            }
        })


        if policy_col is None or client_col is None or amount_col is None:
            msg = "Missing required columns (policy/client/amount)."
            debug_info["errors"].append(msg)
            return pd.DataFrame(), debug_info


        # ------------------------------------------------------------
        # Step 3: Drop placeholder row + blanks
        # ------------------------------------------------------------
        df_work = df_raw.copy()
        df_work[policy_col] = df_work[policy_col].apply(lambda x: str(x).strip() if not pd.isna(x) else "")
        before = df_work.shape


        df_work = df_work[df_work[policy_col].str.lower() != "placeholder"]
        df_work = df_work[df_work[policy_col].astype(str).str.len() > 0]
        after = df_work.shape


        debug_info["steps"].append({
            "step_no": 3,
            "step_label": "Drop placeholder rows",
            "vars": {
                "before_shape": before,
                "after_shape": after
            }
        })


        # ------------------------------------------------------------
        # Step 4: Build output
        # ------------------------------------------------------------
        out = pd.DataFrame({
            "Client Name": df_work[client_col].apply(_clean_text),
            "Product House": "oldmutual_life_invest",
            "Commission Month": comm_month,
            "Contract Number": df_work[policy_col].apply(_clean_contract),
            "Total Commission": df_work[amount_col].apply(_clean_money_to_float),
            "Planner": ""
        })


        out = out[out["Contract Number"].astype(str).str.len() > 0]
        out = out.dropna(subset=["Total Commission"], how="all")


        debug_info["steps"].append({
            "step_no": 4,
            "step_label": "Create output DF",
            "vars": {
                "out_shape": out.shape,
                "out_head": out.head(5)
            }
        })


        return out, debug_info


    except Exception as e:
        debug_info["errors"].append(f"{type(e).__name__}: {e}")
        debug_info["errors"].append(traceback.format_exc())
        return pd.DataFrame(), debug_info
# ---------------------------------------------------------------------------
# Dispatcher (ENGINEERED ONLY)  ✅ SAFE WHEN READERS NOT YET DEFINED
# ---------------------------------------------------------------------------


def get_reader_for_comm_type(comm_type_label: str):
    """
    Returns engineered reader function if it exists, else None.
    This prevents NameError when dispatcher includes future readers.
    """
    key = (comm_type_label or "").strip().lower()


    # Map comm_type -> function name (STRING), so missing readers don't crash.
    engineered_map = {


        # -------------------------------------------------
        # A
        # -------------------------------------------------
        "agbus": "read_agbus_engineered",
        "agpers": "read_agpers_engineered",
        "allangray_unify": "read_allangray_unify_engineered",
        "allangray_silk": "read_allangray_silk_engineered",
        "ambledown": "read_ambledown_engineered",
        "ambledown_silk": "read_ambledown_silk_engineered",


        # -------------------------------------------------
        # B
        # -------------------------------------------------
        "bidvest": "read_bidvest_unify_engineered",
        "bidvest_unify": "read_bidvest_unify_engineered",
        "bidvest_silk": "read_bidvest_silk_engineered",
        "bonitas": "read_bonitas_engineered",
        "brolink": "read_brolink_engineered",


        # -------------------------------------------------
        # C
        # -------------------------------------------------
        "capital_legacy": "read_capital_legacy_engineered",
        "capital_legacy_silk": "read_capital_legacy_silk_engineered",
        "cura": "read_cura_engineered",


        # -------------------------------------------------
        # D
        # -------------------------------------------------
        "dischealth": "read_dischealth_unify_engineered",
        "dischealth_silk": "read_dischealth_silk_engineered",
        "disclife": "read_disclife_unify_engineered",
        "disclife_unify": "read_disclife_unify_engineered",
        "disclife_silk": "read_disclife_silk_engineered",
        "discinsure": "read_discinsure_unify_engineered",
        "discinsure_silk": "read_discinsure_silk_engineered",
        "discgap": "read_discgap_unify_engineered",
        "discgap_silk": "read_discgap_silk_engineered",


        # -------------------------------------------------
        # G / H
        # -------------------------------------------------
        "guardrisk": "read_guardrisk_engineered",
        "hic": "read_hic_engineered",
        "hollard_life": "read_hollard_life_engineered",
        "hollard_st": "read_hollard_st_engineered",


        # -------------------------------------------------
        # K / L
        # -------------------------------------------------
        "kaelo": "read_kaelo_engineered",
        "liberty": "read_liberty_engineered",


        # -------------------------------------------------
        # M
        # -------------------------------------------------
        "momentum_mandy": "read_momentum_mandy_engineered",
        "momentum_mfp": "read_momentum_mfp_engineered",
        "mua": "read_mua_engineered",


        # -------------------------------------------------
        # N
        # -------------------------------------------------
        "nedgroup": "read_nedgroup_engineered",


        # -------------------------------------------------
        # O
        # -------------------------------------------------
        "old_mutual_short_term": "read_old_mutual_short_term_engineered",
        "old_mutual_life_invest": "read_old_mutual_life_invest_engineered",


        # -------------------------------------------------
        # S
        # -------------------------------------------------
        "sanlam": "read_sanlam_engineered",
        "santam": "read_santam_engineered",
        "sau": "read_sau_engineered",
        "sirago": "read_sirago_engineered",
        "sirago_silk": "read_sirago_silk_engineered",
        "stanlib": "read_stanlib_engineered",
        "stratum": "read_stratum_engineered",
        "stratum_silk": "read_stratum_silk_engineered",


        # -------------------------------------------------
        # T / Z
        # -------------------------------------------------
        "turnberry": "read_turnberry_engineered",
        "zestlife": "read_zestlife_engineered",
    }


    fn_name = engineered_map.get(key)
    if not fn_name:
        return None


    # Return the function if it exists in module globals, else None
    return globals().get(fn_name)