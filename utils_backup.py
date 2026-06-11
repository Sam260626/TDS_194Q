"""
utils.py  —  TDS 194Q Reconciliation Core Logic
Improved version with:
  • Stronger column detection (wider synonyms, multi-sheet support)
  • Non-vendor entry filtering (bank accounts, journal entries)
  • Credit note / negative purchase handling
  • PAN validation + deduplication across branches
  • Books TDS unit auto-detection (rupees vs paise)
  • Deduction register Section filter (194Q only)
  • Cleaner fuzzy name matching with debug trace
  • Rounding aligned to Indian rounding convention
"""

from __future__ import annotations

import re
from difflib import SequenceMatcher
from io import BytesIO

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ─────────────────────────────────────────────
# Constants
# ─────────────────────────────────────────────
THRESHOLD = 50_00_000          # ₹50 lakh TDS liability trigger
TDS_RATE   = 0.001             # 0.1%
PAN_RE     = re.compile(r"^[A-Z]{5}[0-9]{4}[A-Z]$")

# Keywords that identify non-vendor ledger lines (bank, journal clearing, etc.)
_NON_VENDOR_PATTERNS = re.compile(
    r"\b(sbi|hdfc|icici|axis|bank|ifb|cc a/c|current a/c|savings|"
    r"suspense|rounding|discount|freight|igst|cgst|sgst|gst|tds payable|"
    r"advance tax|opening balance|closing balance)\b",
    re.IGNORECASE,
)

# Grand total / summary row markers to skip
_GRAND_TOTAL_RE = re.compile(r"grand\s*total|sub\s*total|total\b", re.IGNORECASE)

# Voucher types that indicate non-vendor accounting entries (journal, contra, etc.)
_JOURNAL_VOUCHER_RE = re.compile(r"^(journal|contra|receipt|payment)$", re.IGNORECASE)

# Columns to EXCLUDE when hunting for a purchase amount in Tally-style exports
_EXCLUDE_AMOUNT_COLS = re.compile(
    r"input\s*(cgst|sgst|igst|gst)|gross\s*total|tds|payable|ro\b|value\b|"
    r"narration|voucher|gstin|uin|date",
    re.IGNORECASE,
)

# Patterns that indicate a column IS a purchase ledger amount column
_PURCHASE_COL_RE = re.compile(
    r"^(pur[ch]?[\s\-_]|purchase[\s\-_]|purch[\s\-_]|raw\s*mat|rm[\s\-_]|"
    r"goods[\s\-_]|material[\s\-_]|stock[\s\-_in\-_trade])",
    re.IGNORECASE,
)

# Patterns that indicate a TDS/194Q books column
_TDS_COL_RE = re.compile(
    r"(194q|94q|tds.*purchase|tds.*goods|purchase.*tds|goods.*tds|"
    r"payable.*tds|tds.*payable)",
    re.IGNORECASE,
)

_COMPANY_STOPWORDS = {
    "PVT", "PRIVATE", "LTD", "LIMITED", "LLP", "LLC", "CO", "COMPANY",
    "INC", "CORP", "CORPORATION", "THE", "AND", "OF", "INDIA",
}


# ─────────────────────────────────────────────
# Text normalization helpers
# ─────────────────────────────────────────────

def normalize(text) -> str | None:
    if pd.isna(text):
        return None
    return (
        str(text).upper().strip()
        .replace("&", "AND")
        .replace(".", "")
        .replace(",", "")
    )


def canonical_party_name(text: str) -> str:
    """
    Returns a sorted-token canonical form, stripping legal-suffix stopwords
    and branch-location suffixes (e.g. '- Aurangabad', '- Mumbai').
    'Reliance Industries Ltd- Aurangabad' and 'Reliance Industries Ltd- Pune'
    both have the same PAN so this is only a fallback, but it helps when PAN
    is missing from one sheet.
    """
    name = normalize(text)
    if not name:
        return ""
    # Strip trailing branch / location suffix: "- Aurangabad", "- MH", etc.
    name = re.sub(r"\s*[-–]\s*\w[\w\s]*$", "", name).strip()
    tokens = [t for t in name.split() if t and t not in _COMPANY_STOPWORDS]
    canon = " ".join(sorted(tokens))
    return canon if canon else name


def validate_pan(pan) -> bool:
    """True if the value looks like a valid 10-char Indian PAN."""
    if not pan or (isinstance(pan, float)):
        return False
    pan_str = str(pan).strip().upper()
    return bool(PAN_RE.match(pan_str))


def _normalize_key(text: str) -> str:
    return str(text).lower().strip().replace(" ", "").replace("_", "")


def _coerce_numeric(series: pd.Series) -> pd.Series:
    return pd.to_numeric(
        series.astype(str).str.replace(",", "", regex=False).str.strip(),
        errors="coerce",
    ).fillna(0)


def _clean_pan(series: pd.Series) -> pd.Series:
    out = series.astype(str).str.upper().str.strip()
    out = out.replace({"NAN": "", "NA": "", "NONE": "", "NULL": "", "<NA>": ""})
    # Zero-out invalid PANs so they don't pollute PAN-based matching
    return out.where(out.apply(validate_pan), "")


def _pick_col(df_columns, candidates):
    norm_cols = {_normalize_key(c): c for c in df_columns}
    for c in candidates:
        key = _normalize_key(c)
        if key in norm_cols:
            return norm_cols[key]
    return None


def _add_match_key(df: pd.DataFrame) -> pd.DataFrame:
    pan   = df["pan_norm"].fillna("").astype(str).str.strip()
    party = df["party_norm"].fillna("").astype(str).str.strip()
    party_canon = party.apply(canonical_party_name).fillna("").astype(str).str.strip()
    party_canon = party_canon.where(party_canon != "", party)
    df["party_canon"] = party_canon
    df["match_key"]   = pan.where(pan != "", "NAME::" + party_canon)
    return df


# ─────────────────────────────────────────────
# Fuzzy name-matching helpers
# ─────────────────────────────────────────────

def _token_set(text: str):
    return {t for t in str(text).split() if t}


def _name_similarity(a: str, b: str) -> float:
    if not a or not b:
        return 0.0
    seq     = SequenceMatcher(None, a, b).ratio()
    ta, tb  = _token_set(a), _token_set(b)
    jaccard = (len(ta & tb) / len(ta | tb)) if (ta or tb) else 0.0
    contain = 1.0 if (a in b or b in a) else 0.0
    return max(seq, (0.55 * seq) + (0.35 * jaccard) + (0.10 * contain))


def build_name_fallback_map(name_keys, threshold: float = 0.74):
    groups: list[str] = []
    key_map: dict[str, str] = {}
    for key in sorted({k for k in name_keys if k}):
        best_group, best_score = None, 0.0
        for grp in groups:
            score = _name_similarity(key, grp)
            if score > best_score:
                best_score = score
                best_group = grp
        if best_group and best_score >= threshold:
            key_map[key] = best_group
        else:
            groups.append(key)
            key_map[key] = key
    return key_map


def apply_name_fallback_match(df: pd.DataFrame, threshold: float = 0.74) -> pd.DataFrame:
    if "match_key" not in df.columns:
        return df
    name_keys = (
        df["match_key"].astype(str)
        .loc[lambda s: s.str.startswith("NAME::")]
        .str.replace("NAME::", "", regex=False)
        .tolist()
    )
    key_map = build_name_fallback_map(name_keys, threshold=threshold)

    def _map_key(k):
        k = str(k)
        if not k.startswith("NAME::"):
            return k
        raw = k.replace("NAME::", "", 1)
        return f"NAME::{key_map.get(raw, raw)}"

    out = df.copy()
    out["match_key"] = out["match_key"].apply(_map_key)
    return out


# ─────────────────────────────────────────────
# Non-vendor entry detection
# ─────────────────────────────────────────────

def _is_non_vendor(name: str) -> bool:
    """True if the party name looks like a bank/GL/clearing account, grand total, or journal entry."""
    if not name:
        return False
    s = str(name).strip()
    if _GRAND_TOTAL_RE.search(s):
        return True
    if _JOURNAL_VOUCHER_RE.match(s):
        return True
    return bool(_NON_VENDOR_PATTERNS.search(s))


# ─────────────────────────────────────────────
# Sheet selection helper
# ─────────────────────────────────────────────

def _best_sheet(excel_file, keyword_priority: list[str]) -> pd.DataFrame:
    """
    Reads the sheet whose name best matches keyword_priority.
    Falls back to the first sheet with data if nothing matches.
    """
    xls = pd.ExcelFile(excel_file)
    names_lower = {n.lower(): n for n in xls.sheet_names}
    for kw in keyword_priority:
        for nl, orig in names_lower.items():
            if kw.lower() in nl:
                df = pd.read_excel(xls, sheet_name=orig, header=None)
                return _detect_header_and_clean(df)
    # default: first sheet
    df = pd.read_excel(xls, sheet_name=xls.sheet_names[0], header=None)
    return _detect_header_and_clean(df)


def _prepare_df(file_or_df, sheet_keywords: list[str]) -> pd.DataFrame:
    """
    Unified entry point for all three readers.
    - If given a file path/object: use _best_sheet (handles sheet selection + header detection)
    - If given a DataFrame: run header detection only if columns look raw (numeric or all-0-based)
    """
    if isinstance(file_or_df, pd.DataFrame):
        df = file_or_df.copy()
        # Detect if columns are raw numeric indices (header=None read)
        cols = [str(c).strip() for c in df.columns]
        if all(c.isdigit() for c in cols):
            df.columns = range(len(df.columns))
            df = _detect_header_and_clean(df)
        else:
            df.columns = cols
        return df
    return _best_sheet(file_or_df, sheet_keywords)
    """
    Finds the real header row in Tally-style exports (company name / address
    lines sit above the actual column row).

    Strategy: within the first 15 rows, pick the row that has the most
    non-null cells AND at least 3 cells with purely alphabetic content.
    That reliably lands on the column-header row regardless of how many
    address/title rows precede it.
    """
    scan = min(15, len(df))
    best_row, best_score = 0, -1
    for i in range(scan):
        row = df.iloc[i].astype(str)
        non_null = (row != "nan").sum()
        alpha    = row.apply(lambda x: bool(re.search(r"[A-Za-z]", x))).sum()
        # score = non-null count; tiebreak toward rows with more alpha cells
        score = non_null * 10 + alpha
        if score > best_score and non_null >= 3:
            best_score = score
            best_row   = i

    df.columns = df.iloc[best_row].astype(str).str.strip()
    df = df.iloc[best_row + 1:].reset_index(drop=True)
    # Drop completely empty rows
    df = df.dropna(how="all").reset_index(drop=True)
    return df


# ─────────────────────────────────────────────
# File readers
# ─────────────────────────────────────────────

def read_purchase(file_or_df) -> pd.DataFrame:
    """
    Reads Purchase Register.
    Handles:
      • Tally-style exports: company header rows above the column row,
        multiple columns (GST, Gross Total) that must be ignored,
        purchase-ledger column detected by name pattern (PUR*, PURCHASE*, etc.)
      • Grand Total / Sub Total rows skipped
      • Journal / non-vendor rows filtered out
      • Credit notes (negative amounts) kept and netted
    """
    if isinstance(file_or_df, pd.DataFrame):
    df = _prepare_df(file_or_df, ["purchase", "raw material", "goods"])
    df.columns = [str(c).lower().strip() for c in df.columns]

    # ── Party column ──
    party_cols = ["particulars", "buyer/supplier", "party name", "vendor name",
                  "supplier name", "ledger name", "account name", "party", "name"]
    pan_cols   = ["pan no.", "pan no", "pan number", "pan", "vendor pan", "pan of party",
                  "gstin/uin"]  # GSTIN as last-resort PAN source

    party_col = _pick_col(df.columns, party_cols)
    if not party_col:
        raise ValueError(f"❌ Party column not found in Purchase Register.\nAvailable: {list(df.columns)}")

    pan_col = _pick_col(df.columns, pan_cols)

    # ── Amount column — Tally-aware priority ──
    # 1st priority: columns whose name matches a purchase ledger pattern
    #               (PUR-RM-GST-18%, PURCHASE-RM, etc.) but NOT Input GST columns
    purchase_ledger_cols = [
        c for c in df.columns
        if _PURCHASE_COL_RE.match(c)
        and not _EXCLUDE_AMOUNT_COLS.search(c)
        and "input" not in c
    ]

    # 2nd priority: standard generic names
    generic_amount_cols = ["taxable value", "net amount", "purchase amount",
                           "basic amount", "invoice amount", "debit", "amount"]

    amount_col = None
    if purchase_ledger_cols:
        # pick the one with most non-zero numeric values (most filled)
        best, best_count = None, -1
        for c in purchase_ledger_cols:
            count = pd.to_numeric(df[c].astype(str).str.replace(",", "", regex=False),
                                  errors="coerce").notna().sum()
            if count > best_count:
                best_count, best = count, c
        amount_col = best

    if not amount_col:
        amount_col = _pick_col(df.columns, generic_amount_cols)

    # Last resort: "value" column but NOT "gross total"
    if not amount_col:
        for c in df.columns:
            if "value" in c and "gross" not in c and not _EXCLUDE_AMOUNT_COLS.search(c):
                amount_col = c
                break

    if not amount_col:
        raise ValueError(f"❌ Amount column not found in Purchase Register.\nAvailable: {list(df.columns)}")

    rename = {party_col: "party", amount_col: "amount"}
    if pan_col:
        rename[pan_col] = "pan"
    df = df.rename(columns=rename)
    if "pan" not in df.columns:
        df["pan"] = ""

    df["party_norm"] = df["party"].apply(normalize)
    df["pan_norm"]   = _clean_pan(df["pan"])
    df["amount"]     = _coerce_numeric(df["amount"])

    # Filter: must have a party name, not a non-vendor/grand-total row
    mask = (
        df["party_norm"].notna()
        & (df["party_norm"] != "")
        & (~df["party"].astype(str).apply(_is_non_vendor))
    )
    df = df[mask].copy()

    # Also filter by Voucher Type column if present (drop Journal/Contra rows)
    vtype_col = _pick_col(df.columns, ["voucher type", "vouchertype", "type"])
    if vtype_col:
        df = df[~df[vtype_col].astype(str).apply(
            lambda v: bool(_JOURNAL_VOUCHER_RE.match(v.strip()))
        )].copy()

    df = _add_match_key(df)
    return df[["party", "party_norm", "party_canon", "pan_norm", "match_key", "amount"]]


def read_books(file_or_df) -> pd.DataFrame:
    """
    Reads Books TDS Ledger (194Q account).
    Handles:
      • Tally exports: header rows above data, Voucher Type column for filtering
      • Multiple TDS columns (summed per row) — e.g. both
        'TDS-PURCHASE OF GOODS-94Q' and 'PAYABLE-TDS94Q-PURCHASE OF GOODS'
      • Grand Total / Journal / non-vendor rows filtered out
      • Paise vs rupee auto-detection
    """
    if isinstance(file_or_df, pd.DataFrame):
    df = _prepare_df(file_or_df, ["194q", "tds", "book", "ledger"])
    df.columns = [str(c).lower().strip() for c in df.columns]

    party_cands = ["particulars", "buyer/supplier", "party name", "ledger name",
                   "account name", "party"]
    pan_cands   = ["pan no.", "pan no", "pan number", "pan", "pan of party",
                   "pan of deductee"]

    party_col = _pick_col(df.columns, party_cands)
    if not party_col:
        raise ValueError(f"❌ Party column not found in Books Ledger.\nAvailable: {list(df.columns)}")

    pan_col = _pick_col(df.columns, pan_cands)

    # ── Detect ALL TDS/194Q columns and sum them ──
    tds_cols_found = [
        c for c in df.columns if _TDS_COL_RE.search(c)
    ]
    # Fallback: look for "tds" keyword only if nothing matched above
    if not tds_cols_found:
        tds_cols_found = [c for c in df.columns if "tds" in c]
    if not tds_cols_found:
        raise ValueError(f"❌ TDS (194Q) column not found in Books Ledger.\nAvailable: {list(df.columns)}")

    df = df.rename(columns={party_col: "party"})
    if pan_col:
        df = df.rename(columns={pan_col: "pan"})
    else:
        df["pan"] = ""

    df["party_norm"] = df["party"].apply(normalize)
    df["pan_norm"]   = _clean_pan(df["pan"])

    # Coerce all TDS cols and sum (handles both deducted + payable columns)
    for c in tds_cols_found:
        df[c] = _coerce_numeric(df[c]).abs()  # abs: Tally credits show negative
    df["tds_books"] = df[tds_cols_found].sum(axis=1)

    # Filter: valid party, not grand total / journal / non-vendor, positive TDS
    mask = (
        df["party_norm"].notna()
        & (df["party_norm"] != "")
        & (~df["party"].astype(str).apply(_is_non_vendor))
        & (df["tds_books"] > 0)
    )
    df = df[mask].copy()

    # Drop Journal voucher type rows if column exists
    vtype_col = _pick_col(df.columns, ["voucher type", "vouchertype", "type"])
    if vtype_col:
        df = df[~df[vtype_col].astype(str).apply(
            lambda v: bool(_JOURNAL_VOUCHER_RE.match(v.strip()))
        )].copy()

    # Paise detection
    if not df.empty and df["tds_books"].median() > 100_000:
        df["tds_books"] = df["tds_books"] / 100

    df = _add_match_key(df)
    return df[["party", "party_norm", "party_canon", "pan_norm", "match_key", "tds_books"]]


def read_26q(file_or_df) -> pd.DataFrame:
    """
    Reads Deduction Register (26Q filing data).
    Handles:
      • Section filter — only keeps 194Q rows
      • Gross-amount column optional (some registers omit it)
      • Tolerates leading/trailing spaces in PAN column
    """
    if isinstance(file_or_df, pd.DataFrame):
        df = file_or_df.copy()
        df.columns = [str(c).strip() for c in df.columns]
    else:
        df = _best_sheet(file_or_df, ["deduction", "26q", "tds", "register"])

    df.columns = [str(c).lower().strip() for c in df.columns]

    party_cols  = ["party", "party name", "name of the deductee", "name of deductee",
                   "deductee name", "particulars", "buyer/supplier", "name"]
    pan_cols    = ["pan no.", "pan no", "pan", "pan of the deductee", "pan of deductee",
                   "last pan of the dedutee"]
    section_cols= ["section", "nature of payment", "section code"]
    amount_cols = ["gross amount", "amount paid credited rs.", "amount paid",
                   "total amount", "payment amount"]
    tds_cols    = ["tds amount", "tds rs.", "tax deducted", "tds"]

    party_col   = _pick_col(df.columns, party_cols)
    if not party_col:
        raise ValueError(f"❌ Party column not found in Deduction Register.\nAvailable: {list(df.columns)}")

    pan_col     = _pick_col(df.columns, pan_cols)
    section_col = _pick_col(df.columns, section_cols)
    amount_col  = _pick_col(df.columns, amount_cols)
    tds_col     = _pick_col(df.columns, tds_cols)

    df = df.rename(columns={party_col: "party"})
    if pan_col:
        df = df.rename(columns={pan_col: "pan"})
    else:
        df["pan"] = ""
    if amount_col:
        df = df.rename(columns={amount_col: "gross_26q"})
    else:
        df["gross_26q"] = 0
    if tds_col:
        df = df.rename(columns={tds_col: "tds_26q"})
    else:
        df["tds_26q"] = 0

    df["party_norm"] = df["party"].apply(normalize)
    df["pan_norm"]   = _clean_pan(df["pan"])
    df["gross_26q"]  = _coerce_numeric(df["gross_26q"])
    df["tds_26q"]    = _coerce_numeric(df["tds_26q"])

    # Section filter — keep only 194Q rows when the column exists
    if section_col:
        df_renamed_section = df  # already partially renamed
        # find it in current cols
        sec_col_current = _pick_col(df.columns, section_cols)
        if sec_col_current:
            mask_section = (
                df[sec_col_current].astype(str).str.upper().str.replace(
                    r"[^A-Z0-9]", "", regex=True
                ).isin(["194Q", "194Q"])
            )
            df = df[mask_section].copy()

    # Drop blank party rows and grand total / journal rows
    df = df[
        df["party_norm"].notna()
        & (df["party_norm"] != "")
        & (~df["party"].astype(str).apply(_is_non_vendor))
    ].copy()

    df = _add_match_key(df)
    return df[["party", "party_norm", "party_canon", "pan_norm", "match_key",
               "gross_26q", "tds_26q"]]


# ─────────────────────────────────────────────
# Core 194Q computation
# ─────────────────────────────────────────────

def compute_194q(purchase: pd.DataFrame) -> pd.DataFrame:
    """
    Groups purchases by match_key, computes liable amount and TDS required.
    Credit notes (negative amounts) are included in the aggregate before
    computing liability so the net is correct.
    """
    summary = purchase.groupby("match_key", as_index=False).agg(
        total_purchase=("amount", "sum"),
        party_norm=("party_norm", "first"),
        party_canon=("party_canon", "first"),
        pan_norm=("pan_norm", "first"),
    )
    summary["liable_amount"] = summary["total_purchase"].apply(
        lambda x: max(0, x - THRESHOLD)
    )
    # Indian rounding: TDS rounded to nearest rupee (0 decimal places)
    summary["tds_required"] = (summary["liable_amount"] * TDS_RATE).round(0)
    return summary


# ─────────────────────────────────────────────
# Key harmonisation (PAN bridge + fuzzy names)
# ─────────────────────────────────────────────

def harmonise_keys(
    purchase_summary: pd.DataFrame,
    books_sum: pd.DataFrame,
    tds26q_sum: pd.DataFrame,
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """
    Phase 1: exact-name fuzzy bridge across all three DataFrames.
    Phase 2: PAN bridge — where one DF has PAN and another only has NAME::canon,
             resolve to PAN if the canonical name uniquely maps to one PAN.
    Returns the three DataFrames with harmonised match_keys.
    """
    # ── Phase 1: fuzzy name normalisation ──
    all_name_keys = pd.concat(
        [purchase_summary["match_key"], books_sum["match_key"], tds26q_sum["match_key"]],
        ignore_index=True,
    )
    name_keys = (
        all_name_keys.astype(str)
        .loc[lambda s: s.str.startswith("NAME::")]
        .str.replace("NAME::", "", regex=False)
        .tolist()
    )
    # Use threshold=1.0 to keep exact-only grouping (branch names already
    # stripped in canonical_party_name so near-identical after that).
    name_map = build_name_fallback_map(name_keys, threshold=0.82)

    def _harmonize(key):
        key = str(key)
        if not key.startswith("NAME::"):
            return key
        raw = key.replace("NAME::", "", 1)
        return f"NAME::{name_map.get(raw, raw)}"

    for df in (purchase_summary, books_sum, tds26q_sum):
        df["match_key"] = df["match_key"].apply(_harmonize)

    # ── Phase 2: PAN bridge ──
    # Build canon→PAN map from rows that actually have PAN
    pan_bridge_rows = []
    for df, canon_col in [
        (purchase_summary, "party_canon"),
        (books_sum,       "party_canon_books"),
        (tds26q_sum,      "party_canon_26q"),
    ]:
        if canon_col in df.columns:
            sub = df[~df["match_key"].str.startswith("NAME::")][["match_key", canon_col]].copy()
            sub.columns = ["match_key", "party_canon_ref"]
            pan_bridge_rows.append(sub)

    if pan_bridge_rows:
        pan_df = pd.concat(pan_bridge_rows, ignore_index=True)
        pan_df = pan_df[pan_df["party_canon_ref"].astype(str).str.strip() != ""]
        counts = pan_df.groupby("party_canon_ref")["match_key"].nunique()
        unique = counts[counts == 1].index
        canon_pan_map = (
            pan_df[pan_df["party_canon_ref"].isin(unique)]
            .drop_duplicates("party_canon_ref")
            .set_index("party_canon_ref")["match_key"]
            .to_dict()
        )

        def _resolve(key):
            key = str(key)
            if not key.startswith("NAME::"):
                return key
            raw = key.replace("NAME::", "", 1)
            return canon_pan_map.get(raw, key)

        for df in (purchase_summary, books_sum, tds26q_sum):
            df["match_key"] = df["match_key"].apply(_resolve)

    return purchase_summary, books_sum, tds26q_sum


# ─────────────────────────────────────────────
# Excel export (styled)
# ─────────────────────────────────────────────

def export_to_excel_openpyxl(dfs: dict) -> BytesIO:
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for sheet_name, df in dfs.items():
            df.to_excel(writer, sheet_name=sheet_name, index=False)
    output.seek(0)

    wb = load_workbook(output)

    # Style constants
    header_font  = Font(name="Century Gothic", size=10, bold=True, color="FFFFFF")
    body_font    = Font(name="Century Gothic", size=10, bold=False, color="000000")
    header_fill  = PatternFill(fill_type="solid", start_color="1F4E79", end_color="1F4E79")
    alert_fill   = PatternFill(fill_type="solid", start_color="FFE0E0", end_color="FFE0E0")
    ok_fill      = PatternFill(fill_type="solid", start_color="E2EFDA", end_color="E2EFDA")
    center_align = Alignment(horizontal="center")
    right_align  = Alignment(horizontal="right")

    # Numeric column suffixes to identify money columns
    MONEY_COLS = {
        "total_purchase", "liable_amount", "tds_required",
        "tds_books", "gross_26q", "tds_26q", "short_books", "short_26q",
    }

    for ws in wb.worksheets:
        # Headers
        for cell in ws[1]:
            cell.font  = header_font
            cell.fill  = header_fill
            cell.alignment = center_align

        # Locate money columns by header
        money_col_indices = set()
        for idx, cell in enumerate(ws[1], start=1):
            if str(cell.value or "").lower() in MONEY_COLS:
                money_col_indices.add(idx)

        # Locate shortage columns
        short_col_indices = set()
        for idx, cell in enumerate(ws[1], start=1):
            if "short" in str(cell.value or "").lower():
                short_col_indices.add(idx)

        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.font = body_font
                if cell.column in money_col_indices:
                    cell.number_format = "#,##0"
                    cell.alignment = right_align
                    # Conditional colour for shortage columns
                    if cell.column in short_col_indices and cell.value is not None:
                        try:
                            val = float(cell.value)
                            if val < -1:
                                cell.fill = alert_fill   # under-deducted
                            elif val >= 0:
                                cell.fill = ok_fill      # adequate / excess
                        except (ValueError, TypeError):
                            pass

        # Auto-width
        for col in ws.columns:
            col_letter = get_column_letter(col[0].column)
            max_len = max(
                (len(str(cell.value)) for cell in col if cell.value is not None),
                default=10,
            )
            ws.column_dimensions[col_letter].width = min(max_len + 3, 45)

        # Freeze top row
        ws.freeze_panes = "A2"

    final_output = BytesIO()
    wb.save(final_output)
    final_output.seek(0)
    return final_output
