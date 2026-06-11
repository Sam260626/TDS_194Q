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
    if not name: return False
    s=str(name).strip()
    if _GRAND_TOTAL_RE.search(s) or _JOURNAL_VOUCHER_RE.match(s): return True
    return bool(_NON_VENDOR_PATTERNS.search(s))

def _detect_header_and_clean(df):
    scan,best_row,best_score = min(15,len(df)),0,-1
    for i in range(scan):
        row = df.iloc[i].astype(str)
        non_null = (row!="nan").sum()
        alpha = row.apply(lambda x:bool(re.search(r"[A-Za-z]",x))).sum()
        score = non_null*10+alpha
        if score>best_score and non_null>=3: best_score,best_row = score,i
    df.columns = df.iloc[best_row].astype(str).str.strip()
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
    return _best_sheet(file_or_df,sheet_keywords)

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
    df.columns=[str(c).lower().strip() for c in df.columns]
    
    party_cols=["party","party name","name of the deductee","name of deductee","deductee name","particulars","buyer/supplier","name"]
    pan_cols=["pan no.","pan no","pan","pan of the deductee","pan of deductee","last pan of the dedutee"]
    section_cols=["section","nature of payment","section code"]
    amount_cols=["gross amount","amount paid credited rs.","amount paid","total amount","payment amount"]
    tds_cols=["tds amount","tds rs.","tax deducted","tds"]
    
    party_col=_pick_col(df.columns,party_cols)
    if not party_col: raise ValueError(f"❌ Party column not found in Deduction Register.\nAvailable: {list(df.columns)}")
    
    pan_col=_pick_col(df.columns,pan_cols)
    section_col=_pick_col(df.columns,section_cols)
    amount_col=_pick_col(df.columns,amount_cols)
    tds_col=_pick_col(df.columns,tds_cols)
    
    df=df.rename(columns={party_col:"party"})
    if pan_col: df=df.rename(columns={pan_col:"pan"})
    else: df["pan"]=""
    if amount_col: df=df.rename(columns={amount_col:"gross_26q"})
    else: df["gross_26q"]=0
    if tds_col: df=df.rename(columns={tds_col:"tds_26q"})
    else: df["tds_26q"]=0
    
    df["party_norm"]=df["party"].apply(normalize)
    df["pan_norm"]=_clean_pan(df["pan"])
    df["gross_26q"]=_coerce_numeric(df["gross_26q"])
    df["tds_26q"]=_coerce_numeric(df["tds_26q"])
    
    if section_col:
        sec_col_current=_pick_col(df.columns,section_cols)
        if sec_col_current:
            mask_section=df[sec_col_current].astype(str).str.upper().str.replace(r"[^A-Z0-9]","",regex=True).isin(["194Q"])
            df=df[mask_section].copy()
    
    df=df[df["party_norm"].notna()&(df["party_norm"]!="")&(~df["party"].astype(str).apply(_is_non_vendor))].copy()
    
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
    center_align=Alignment(horizontal="center")
    right_align=Alignment(horizontal="right")
    MONEY_COLS={"total_purchase","liable_amount","tds_required","tds_books","gross_26q","tds_26q","short_books","short_26q"}
    for ws in wb.worksheets:
        for cell in ws[1]: cell.font=header_font; cell.fill=header_fill; cell.alignment=center_align
        money_col_indices=set()
        for idx,cell in enumerate(ws[1],start=1):
            if str(cell.value or "").lower() in MONEY_COLS: money_col_indices.add(idx)
        short_col_indices=set()
        for idx,cell in enumerate(ws[1],start=1):
            if "short" in str(cell.value or "").lower(): short_col_indices.add(idx)
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.font=body_font
                if cell.column in money_col_indices:
                    cell.number_format="#,##0"; cell.alignment=right_align
                    if cell.column in short_col_indices and cell.value is not None:
                        try:
                            val=float(cell.value)
                            if val<-1: cell.fill=alert_fill
                            elif val>=0: cell.fill=ok_fill
                        except: pass
        for col in ws.columns:
            col_letter=get_column_letter(col[0].column)
            max_len=max((len(str(cell.value)) for cell in col if cell.value is not None),default=10)
            ws.column_dimensions[col_letter].width=min(max_len+3,45)
        ws.freeze_panes="A2"
    final_output=BytesIO()
    wb.save(final_output)
    final_output.seek(0)
    return final_output
