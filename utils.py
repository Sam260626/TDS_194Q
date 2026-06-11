"""
utils.py  —  TDS 194Q Reconciliation Core Logic
Robust version with Tally export support
"""

from __future__ import annotations
import re
from difflib import SequenceMatcher
from io import BytesIO
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

THRESHOLD = 50_00_000
TDS_RATE = 0.001
PAN_RE = re.compile(r"^[A-Z]{5}[0-9]{4}[A-Z]$")

_NON_VENDOR_PATTERNS = re.compile(
    r"\b(sbi|hdfc|icici|axis|bank|ifb|cc a/c|current a/c|savings|"
    r"suspense|rounding|discount|freight|igst|cgst|sgst|gst|tds payable|"
    r"advance tax|opening balance|closing balance)\b", re.IGNORECASE)

_GRAND_TOTAL_RE = re.compile(r"grand\s*total|sub\s*total|total\b", re.IGNORECASE)
_JOURNAL_VOUCHER_RE = re.compile(r"^(journal|contra|receipt|payment)$", re.IGNORECASE)

_EXCLUDE_AMOUNT_COLS = re.compile(
    r"input\s*(cgst|sgst|igst|gst)|gross\s*total|tds|payable|ro\b|value\b|"
    r"narration|voucher|gstin|uin|date", re.IGNORECASE)

_PURCHASE_COL_RE = re.compile(
    r"^(pur[ch]?[\s\-_]|purchase[\s\-_]|purch[\s\-_]|raw\s*mat|rm[\s\-_]|"
    r"goods[\s\-_]|material[\s\-_]|stock[\s\-_in\-_trade])", re.IGNORECASE)

_TDS_COL_RE = re.compile(
    r"(194q|94q|tds.*purchase|tds.*goods|purchase.*tds|goods.*tds|"
    r"payable.*tds|tds.*payable)", re.IGNORECASE)

_COMPANY_STOPWORDS = {"PVT","PRIVATE","LTD","LIMITED","LLP","LLC","CO","COMPANY","INC","CORP","CORPORATION","THE","AND","OF","INDIA"}

def normalize(text):
    if pd.isna(text): return None
    return str(text).upper().strip().replace("&","AND").replace(".","").replace(",","")

def canonical_party_name(text):
    name = normalize(text)
    if not name: return ""
    name = re.sub(r"\s*[-–]\s*\w[\w\s]*$","",name).strip()
    tokens = [t for t in name.split() if t and t not in _COMPANY_STOPWORDS]
    canon = " ".join(sorted(tokens))
    return canon if canon else name

def validate_pan(pan):
    if not pan or isinstance(pan, float): return False
    return bool(PAN_RE.match(str(pan).strip().upper()))

def _normalize_key(text):
    return str(text).lower().strip().replace(" ","").replace("_","")

def _coerce_numeric(series):
    return pd.to_numeric(series.astype(str).str.replace(",","",regex=False).str.strip(),errors="coerce").fillna(0)

def _clean_pan(series):
    out = series.astype(str).str.upper().str.strip().replace({"NAN":"","NA":"","NONE":"","NULL":"","<NA>":""})
    return out.where(out.apply(validate_pan),"")

def _pick_col(df_columns, candidates):
    norm_cols = {_normalize_key(c):c for c in df_columns}
    for c in candidates:
        if _normalize_key(c) in norm_cols:
            return norm_cols[_normalize_key(c)]
    return None

def _add_match_key(df):
    pan = df["pan_norm"].fillna("").astype(str).str.strip()
    party = df["party_norm"].fillna("").astype(str).str.strip()
    party_canon = party.apply(canonical_party_name).fillna("").astype(str).str.strip()
    party_canon = party_canon.where(party_canon!="",party)
    df["party_canon"] = party_canon
    df["match_key"] = pan.where(pan!="","NAME::"+party_canon)
    return df

def _token_set(text):
    return {t for t in str(text).split() if t}

def _name_similarity(a,b):
    if not a or not b: return 0.0
    seq = SequenceMatcher(None,a,b).ratio()
    ta,tb = _token_set(a),_token_set(b)
    jaccard = (len(ta&tb)/len(ta|tb)) if (ta or tb) else 0.0
    contain = 1.0 if (a in b or b in a) else 0.0
    return max(seq,(0.55*seq)+(0.35*jaccard)+(0.10*contain))

def build_name_fallback_map(name_keys,threshold=0.74):
    groups,key_map = [],{}
    for key in sorted({k for k in name_keys if k}):
        best_group,best_score = None,0.0
        for grp in groups:
            score = _name_similarity(key,grp)
            if score>best_score: best_score,best_group = score,grp
        if best_group and best_score>=threshold: key_map[key]=best_group
        else: groups.append(key); key_map[key]=key
    return key_map

def apply_name_fallback_match(df,threshold=0.74):
    if "match_key" not in df.columns: return df
    name_keys = df["match_key"].astype(str).loc[lambda s:s.str.startswith("NAME::")].str.replace("NAME::","",regex=False).tolist()
    key_map = build_name_fallback_map(name_keys,threshold)
    def _map_key(k):
        k=str(k)
        if not k.startswith("NAME::"): return k
        return f"NAME::{key_map.get(k.replace('NAME::','',1),k.replace('NAME::','',1))}"
    out=df.copy()
    out["match_key"]=out["match_key"].apply(_map_key)
    return out

def _is_non_vendor(name):
    if not name or pd.isna(name): return False
    s=str(name).strip()
    if _GRAND_TOTAL_RE.search(s) or _JOURNAL_VOUCHER_RE.match(s): return True
    return bool(_NON_VENDOR_PATTERNS.search(s))

def _detect_header_and_clean(df):
    scan,best_row,best_score = min(15,len(df)),0,-1
    for i in range(scan):
        row = df.iloc[i]
        non_null = row.notna().sum()
        row_str = row.astype(str)
        alpha = row_str.apply(lambda x:bool(re.search(r"[A-Za-z]",str(x))) if x!='nan' else False).sum()
        score = non_null*10+alpha
        if score>best_score and non_null>=3: best_score,best_row = score,i
    df.columns = df.iloc[best_row].fillna("").astype(str).str.strip()
    df = df.iloc[best_row+1:].reset_index(drop=True).dropna(how="all").reset_index(drop=True)
    return df

def _best_sheet(excel_file,keyword_priority):
    xls = pd.ExcelFile(excel_file)
    names_lower = {n.lower():n for n in xls.sheet_names}
    for kw in keyword_priority:
        for nl,orig in names_lower.items():
            if kw.lower() in nl:
                return _detect_header_and_clean(pd.read_excel(xls,sheet_name=orig,header=None))
    return _detect_header_and_clean(pd.read_excel(xls,sheet_name=xls.sheet_names[0],header=None))

def _prepare_df(file_or_df,sheet_keywords):
    if isinstance(file_or_df,pd.DataFrame):
        df=file_or_df.copy()
        cols=[str(c).strip() for c in df.columns]
        if all(c.isdigit() for c in cols):
            df.columns=range(len(df.columns))
            df=_detect_header_and_clean(df)
        else: df.columns=cols
        return df
    # Handle Flask FileStorage or file-like objects
    try:
        # Try to read as Excel directly from the file object
        return _detect_header_and_clean(pd.read_excel(file_or_df, header=None))
    except:
        # Fallback to file path
        return _best_sheet(file_or_df,sheet_keywords)

def consolidate_purchase_files(file_list):
    """Reads and consolidates multiple purchase register files with source tracking."""
    all_rows = []
    for file_obj in file_list:
        fname = getattr(file_obj, 'filename', 'Unknown')
        df_raw = _prepare_df(file_obj, ["purchase", "raw material", "goods"])
        df_raw.columns = [str(c).lower().strip() for c in df_raw.columns]
        
        party_cols = ["particulars", "buyer/supplier", "party name", "vendor name", "supplier name", "ledger name", "account name", "party", "name"]
        pan_cols = ["pan no.", "pan no", "pan number", "pan", "vendor pan", "pan of party", "gstin/uin"]
        party_col = _pick_col(df_raw.columns, party_cols)
        pan_col = _pick_col(df_raw.columns, pan_cols)
        
        purchase_ledger_cols = [c for c in df_raw.columns if _PURCHASE_COL_RE.match(c) and not _EXCLUDE_AMOUNT_COLS.search(c) and "input" not in c]
        amount_col = None
        if purchase_ledger_cols:
            best, best_count = None, -1
            for c in purchase_ledger_cols:
                count = pd.to_numeric(df_raw[c].astype(str).str.replace(",", "", regex=False), errors="coerce").notna().sum()
                if count > best_count: best_count, best = count, c
            amount_col = best
        if not amount_col: amount_col = _pick_col(df_raw.columns, ["taxable value", "net amount", "purchase amount", "basic amount", "invoice amount", "debit", "amount"])
        if not amount_col:
            for c in df_raw.columns:
                if "value" in c and "gross" not in c and not _EXCLUDE_AMOUNT_COLS.search(c): amount_col = c; break
        
        if not party_col or not amount_col: continue
        
        df_raw["_party"] = df_raw[party_col]
        df_raw["_pan"] = df_raw[pan_col] if pan_col else ""
        df_raw["_amount"] = _coerce_numeric(df_raw[amount_col])
        df_raw["_amount_col"] = amount_col
        df_raw["_source_file"] = fname
        df_raw["_remark"] = "Included"
        
        df_raw.loc[df_raw["_party"].apply(_is_non_vendor), "_remark"] = "Excluded - Non-vendor/Total"
        vtype_col = _pick_col(df_raw.columns, ["voucher type", "vouchertype", "type"])
        if vtype_col and vtype_col in df_raw.columns:
            try:
                vtype_vals = df_raw[vtype_col].fillna("").astype(str)
                mask_journal = vtype_vals.apply(lambda x: str(x).strip().lower() in ["journal","contra","receipt","payment"])
                df_raw.loc[mask_journal, "_remark"] = "Excluded - Journal/Contra"
            except: pass  # Skip if voucher type column has issues
        
        all_rows.append(df_raw[["_party", "_pan", "_amount", "_amount_col", "_source_file", "_remark"]])
    
    if not all_rows: raise ValueError("No valid purchase files found")
    consolidated = pd.concat(all_rows, ignore_index=True)
    consolidated.columns = ["party", "pan", "amount", "amount_column", "source_file", "remark"]
    return consolidated

def consolidate_books_files(file_list):
    """Reads and consolidates multiple TDS ledger files with source tracking."""
    all_rows = []
    for file_obj in file_list:
        fname = getattr(file_obj, 'filename', 'Unknown')
        df_raw = _prepare_df(file_obj, ["194q", "tds", "book", "ledger"])
        df_raw.columns = [str(c).lower().strip() for c in df_raw.columns]
        
        party_cands = ["particulars", "buyer/supplier", "party name", "ledger name", "account name", "party"]
        pan_cands = ["pan no.", "pan no", "pan number", "pan", "pan of party", "pan of deductee"]
        party_col = _pick_col(df_raw.columns, party_cands)
        pan_col = _pick_col(df_raw.columns, pan_cands)
        
        tds_cols_found = [c for c in df_raw.columns if _TDS_COL_RE.search(c)]
        if not tds_cols_found: tds_cols_found = [c for c in df_raw.columns if "tds" in c]
        
        if not party_col or not tds_cols_found: continue
        
        df_raw["_party"] = df_raw[party_col]
        df_raw["_pan"] = df_raw[pan_col] if pan_col else ""
        for c in tds_cols_found: df_raw[c] = _coerce_numeric(df_raw[c]).abs()
        df_raw["_tds"] = df_raw[tds_cols_found].sum(axis=1)
        df_raw["_tds_cols"] = ", ".join(tds_cols_found)
        df_raw["_source_file"] = fname
        df_raw["_remark"] = "Included"
        
        df_raw.loc[df_raw["_party"].apply(_is_non_vendor), "_remark"] = "Excluded - Non-vendor/Total"
        df_raw.loc[df_raw["_tds"] <= 0, "_remark"] = "Excluded - Zero/Negative TDS"
        vtype_col = _pick_col(df_raw.columns, ["voucher type", "vouchertype", "type"])
        if vtype_col and vtype_col in df_raw.columns:
            try:
                vtype_vals = df_raw[vtype_col].fillna("").astype(str)
                mask_journal = vtype_vals.apply(lambda x: str(x).strip().lower() in ["journal","contra","receipt","payment"])
                df_raw.loc[mask_journal, "_remark"] = "Excluded - Journal/Contra"
            except: pass
        
        all_rows.append(df_raw[["_party", "_pan", "_tds", "_tds_cols", "_source_file", "_remark"]])
    
    if not all_rows: raise ValueError("No valid TDS ledger files found")
    consolidated = pd.concat(all_rows, ignore_index=True)
    consolidated.columns = ["party", "pan", "tds_amount", "tds_columns", "source_file", "remark"]
    return consolidated

def read_purchase(file_or_df):
    df=_prepare_df(file_or_df,["purchase","raw material","goods"])
    df.columns=[str(c).lower().strip() for c in df.columns]
    
    party_cols=["particulars","buyer/supplier","party name","vendor name","supplier name","ledger name","account name","party","name"]
    pan_cols=["pan no.","pan no","pan number","pan","vendor pan","pan of party","gstin/uin"]
    
    party_col=_pick_col(df.columns,party_cols)
    if not party_col: raise ValueError(f"❌ Party column not found in Purchase Register.\nAvailable: {list(df.columns)}")
    pan_col=_pick_col(df.columns,pan_cols)
    
    purchase_ledger_cols=[c for c in df.columns if _PURCHASE_COL_RE.match(c) and not _EXCLUDE_AMOUNT_COLS.search(c) and "input" not in c]
    amount_col=None
    if purchase_ledger_cols:
        best,best_count=None,-1
        for c in purchase_ledger_cols:
            count=pd.to_numeric(df[c].astype(str).str.replace(",","",regex=False),errors="coerce").notna().sum()
            if count>best_count: best_count,best=count,c
        amount_col=best
    if not amount_col: amount_col=_pick_col(df.columns,["taxable value","net amount","purchase amount","basic amount","invoice amount","debit","amount"])
    if not amount_col:
        for c in df.columns:
            if "value" in c and "gross" not in c and not _EXCLUDE_AMOUNT_COLS.search(c): amount_col=c; break
    if not amount_col: raise ValueError(f"❌ Amount column not found in Purchase Register.\nAvailable: {list(df.columns)}")
    
    rename={party_col:"party",amount_col:"amount"}
    if pan_col: rename[pan_col]="pan"
    df=df.rename(columns=rename)
    if "pan" not in df.columns: df["pan"]=""
    
    df["party_norm"]=df["party"].apply(normalize)
    df["pan_norm"]=_clean_pan(df["pan"])
    df["amount"]=_coerce_numeric(df["amount"])
    
    mask=(df["party_norm"].notna()&(df["party_norm"]!="")&(~df["party"].astype(str).apply(_is_non_vendor)))
    df=df[mask].copy()
    
    vtype_col=_pick_col(df.columns,["voucher type","vouchertype","type"])
    if vtype_col: df=df[~df[vtype_col].astype(str).apply(lambda v:bool(_JOURNAL_VOUCHER_RE.match(v.strip())))].copy()
    
    df=_add_match_key(df)
    return df[["party","party_norm","party_canon","pan_norm","match_key","amount"]]

def read_books(file_or_df):
    df=_prepare_df(file_or_df,["194q","tds","book","ledger"])
    df.columns=[str(c).lower().strip() for c in df.columns]
    
    party_cands=["particulars","buyer/supplier","party name","ledger name","account name","party"]
    pan_cands=["pan no.","pan no","pan number","pan","pan of party","pan of deductee"]
    
    party_col=_pick_col(df.columns,party_cands)
    if not party_col: raise ValueError(f"❌ Party column not found in Books Ledger.\nAvailable: {list(df.columns)}")
    pan_col=_pick_col(df.columns,pan_cands)
    
    tds_cols_found=[c for c in df.columns if _TDS_COL_RE.search(c)]
    if not tds_cols_found: tds_cols_found=[c for c in df.columns if "tds" in c]
    if not tds_cols_found: raise ValueError(f"❌ TDS (194Q) column not found in Books Ledger.\nAvailable: {list(df.columns)}")
    
    df=df.rename(columns={party_col:"party"})
    if pan_col: df=df.rename(columns={pan_col:"pan"})
    else: df["pan"]=""
    
    df["party_norm"]=df["party"].apply(normalize)
    df["pan_norm"]=_clean_pan(df["pan"])
    
    for c in tds_cols_found: df[c]=_coerce_numeric(df[c]).abs()
    df["tds_books"]=df[tds_cols_found].sum(axis=1)
    
    mask=(df["party_norm"].notna()&(df["party_norm"]!="")&(~df["party"].astype(str).apply(_is_non_vendor))&(df["tds_books"]>0))
    df=df[mask].copy()
    
    vtype_col=_pick_col(df.columns,["voucher type","vouchertype","type"])
    if vtype_col: df=df[~df[vtype_col].astype(str).apply(lambda v:bool(_JOURNAL_VOUCHER_RE.match(v.strip())))].copy()
    
    if not df.empty and df["tds_books"].median()>100_000: df["tds_books"]=df["tds_books"]/100
    
    df=_add_match_key(df)
    return df[["party","party_norm","party_canon","pan_norm","match_key","tds_books"]]

def read_26q(file_or_df):
    df=_prepare_df(file_or_df,["deduction","26q","tds","register"])
    orig_cols = df.columns.tolist()
    df.columns=[str(c).lower().strip() for c in df.columns]
    
    # ── Handle duplicate column names ──
    cols,seen,new_cols = df.columns.tolist(),{},[]
    for c in cols:
        if c in seen: seen[c]+=1; new_cols.append(f"{c}_{seen[c]}")
        else: seen[c]=0; new_cols.append(c)
    df.columns=new_cols
    
    # ── Extract party & PAN from combined column if present ──
    for i,col in enumerate(df.columns[:3]):
        if col=='nan' or '_' in col: continue
        try:
            sample = df.iloc[:5,i].dropna().astype(str).values.tolist()
            if any("; PAN:" in str(s) for s in sample):
                df["party"] = df.iloc[:,i].astype(str).str.extract(r"^([^(;]+)")[0].str.strip()
                df["pan"] = df.iloc[:,i].astype(str).str.extract(r"PAN:\s*([A-Z0-9]+)",flags=re.IGNORECASE)[0]
                break
        except: pass
    
    party_cols=["party","name","name_1","party name","name of the deductee","deductee name","particulars"]
    pan_cols=["pan","pan no.","pan no","pan of the deductee"]
    section_cols=["section","nature of payment"]
    amount_cols=["amt. paid/ crdt/drawn rs.","gross amount","amount paid"]
    tds_cols=["tax deducted rs.","tds amount","tds rs."]
    
    if "party" not in df.columns:
        party_col=_pick_col(df.columns,party_cols)
        if party_col: df=df.rename(columns={party_col:"party"})
        else: raise ValueError(f"❌ Party column not found")
    if "pan" not in df.columns:
        pan_col=_pick_col(df.columns,pan_cols)
        if pan_col: df=df.rename(columns={pan_col:"pan"})
        else: df["pan"]=""
    
    section_col=_pick_col(df.columns,section_cols)
    amount_col=_pick_col(df.columns,amount_cols)
    tds_col=_pick_col(df.columns,tds_cols)
    
    df["gross_26q"]=_coerce_numeric(df[amount_col]) if amount_col else 0
    df["tds_26q"]=_coerce_numeric(df[tds_col]) if tds_col else 0
    df["party_norm"]=df["party"].apply(normalize)
    df["pan_norm"]=_clean_pan(df["pan"])
    
    # Filter 194Q only
    if section_col:
        mask=df[section_col].astype(str).str.upper().str.replace(r"[^A-Z0-9]","",regex=True).isin(["194Q"])
        df=df[mask].copy()
    
    # Exclude subtotals and grand totals
    mask_ok=(~df["party_norm"].astype(str).str.contains("TOTAL",case=False,na=False)
             & df["party_norm"].notna() & (df["party_norm"]!="")
             & (~df["party"].astype(str).apply(_is_non_vendor)))
    df=df[mask_ok].copy()
    
    df=_add_match_key(df)
    return df[["party","party_norm","party_canon","pan_norm","match_key","gross_26q","tds_26q"]]

def compute_194q(purchase):
    summary=purchase.groupby("match_key",as_index=False).agg(total_purchase=("amount","sum"),party_norm=("party_norm","first"),party_canon=("party_canon","first"),pan_norm=("pan_norm","first"))
    summary["liable_amount"]=summary["total_purchase"].apply(lambda x:max(0,x-THRESHOLD))
    summary["tds_required"]=(summary["liable_amount"]*TDS_RATE).round(0)
    return summary

def harmonise_keys(purchase_summary,books_sum,tds26q_sum):
    all_name_keys=pd.concat([purchase_summary["match_key"],books_sum["match_key"],tds26q_sum["match_key"]],ignore_index=True)
    name_keys=all_name_keys.astype(str).loc[lambda s:s.str.startswith("NAME::")].str.replace("NAME::","",regex=False).tolist()
    name_map=build_name_fallback_map(name_keys,threshold=0.82)
    
    def _harmonize(key):
        key=str(key)
        if not key.startswith("NAME::"): return key
        return f"NAME::{name_map.get(key.replace('NAME::','',1),key.replace('NAME::','',1))}"
    
    for df in (purchase_summary,books_sum,tds26q_sum): df["match_key"]=df["match_key"].apply(_harmonize)
    
    pan_bridge_rows=[]
    for df,canon_col in [(purchase_summary,"party_canon"),(books_sum,"party_canon_books"),(tds26q_sum,"party_canon_26q")]:
        if canon_col in df.columns:
            sub=df[~df["match_key"].str.startswith("NAME::")][["match_key",canon_col]].copy()
            sub.columns=["match_key","party_canon_ref"]
            pan_bridge_rows.append(sub)
    
    if pan_bridge_rows:
        pan_df=pd.concat(pan_bridge_rows,ignore_index=True)
        pan_df=pan_df[pan_df["party_canon_ref"].astype(str).str.strip()!=""]
        counts=pan_df.groupby("party_canon_ref")["match_key"].nunique()
        unique=counts[counts==1].index
        canon_pan_map=pan_df[pan_df["party_canon_ref"].isin(unique)].drop_duplicates("party_canon_ref").set_index("party_canon_ref")["match_key"].to_dict()
        
        def _resolve(key):
            key=str(key)
            if not key.startswith("NAME::"): return key
            return canon_pan_map.get(key.replace("NAME::","",1),key)
        
        for df in (purchase_summary,books_sum,tds26q_sum): df["match_key"]=df["match_key"].apply(_resolve)
    
    return purchase_summary,books_sum,tds26q_sum

def export_to_excel_openpyxl(dfs):
    from openpyxl.styles import Border, Side
    output=BytesIO()
    with pd.ExcelWriter(output,engine="openpyxl") as writer:
        for sheet_name,df in dfs.items(): df.to_excel(writer,sheet_name=sheet_name,index=False)
    output.seek(0)
    wb=load_workbook(output)
    header_font=Font(name="Century Gothic",size=10,bold=True,color="FFFFFF")
    body_font=Font(name="Century Gothic",size=10,bold=False,color="000000")
    header_fill=PatternFill(fill_type="solid",start_color="1F4E79",end_color="1F4E79")
    alert_fill=PatternFill(fill_type="solid",start_color="FFE0E0",end_color="FFE0E0")
    ok_fill=PatternFill(fill_type="solid",start_color="E2EFDA",end_color="E2EFDA")
    excluded_fill=PatternFill(fill_type="solid",start_color="FFF4E6",end_color="FFF4E6")
    alt_row_fill=PatternFill(fill_type="solid",start_color="F8F9FA",end_color="F8F9FA")
    center_align=Alignment(horizontal="center",vertical="center",wrap_text=True)
    left_align=Alignment(horizontal="left",vertical="center")
    right_align=Alignment(horizontal="right",vertical="center")
    thin_border=Border(left=Side(style='thin',color='D3D3D3'),right=Side(style='thin',color='D3D3D3'),top=Side(style='thin',color='D3D3D3'),bottom=Side(style='thin',color='D3D3D3'))
    MONEY_COLS={"total_purchase","liable_amount","tds_required","tds_books","gross_26q","tds_26q","short_books","short_26q","amount","tds_amount","gross_amount"}
    for ws in wb.worksheets:
        for cell in ws[1]: cell.font=header_font; cell.fill=header_fill; cell.alignment=center_align; cell.border=thin_border
        money_col_indices=set()
        for idx,cell in enumerate(ws[1],start=1):
            col_name = str(cell.value or "").lower()
            if col_name in MONEY_COLS or "amount" in col_name or "purchase" in col_name or "tds" in col_name or "(₹)" in col_name:
                money_col_indices.add(idx)
        short_col_indices=set()
        remark_col_idx=None
        for idx,cell in enumerate(ws[1],start=1):
            if "short" in str(cell.value or "").lower() or "δ" in str(cell.value or ""): short_col_indices.add(idx)
            if str(cell.value or "").lower() == "remark": remark_col_idx = idx
        for row_idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
            if row_idx % 2 == 0:
                for cell in row:
                    if not hasattr(cell.fill,'fgColor') or not cell.fill.fgColor or cell.fill.fgColor.rgb in ['00000000','00FFFFFF']:
                        cell.fill = alt_row_fill
            for cell in row:
                cell.font=body_font; cell.border=thin_border
                if cell.column in money_col_indices:
                    cell.number_format="#,##0"; cell.alignment=right_align
                    if cell.column in short_col_indices and cell.value is not None:
                        try:
                            val=float(cell.value)
                            if val<-1: cell.fill=alert_fill
                            elif val>=0: cell.fill=ok_fill
                        except: pass
                else:
                    cell.alignment=left_align
                if remark_col_idx and cell.column == remark_col_idx:
                    if "excluded" in str(cell.value or "").lower():
                        for c in row: c.fill = excluded_fill
        for col in ws.columns:
            col_letter=get_column_letter(col[0].column)
            max_len=max((len(str(cell.value)) for cell in col if cell.value is not None),default=10)
            ws.column_dimensions[col_letter].width=min(max_len+3,50)
        ws.freeze_panes="A2"
    final_output=BytesIO()
    wb.save(final_output)
    final_output.seek(0)
    return final_output
