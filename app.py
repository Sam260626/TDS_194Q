"""
app.py — TDS 194Q Reconciliation | Flask Web Application
Multi-file upload support with cleaned ledger outputs
"""

import io, json, traceback, uuid, os
import pandas as pd
from flask import Flask, jsonify, render_template, request, send_file, session
from utils import (consolidate_purchase_files, consolidate_books_files,
                   read_purchase, read_books, read_26q, compute_194q,
                   harmonise_keys, export_to_excel_openpyxl)

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "tds194q-secret-key-change-me")
_results = {}

def _fmt_df(df):
    out = df.copy()
    for col in out.select_dtypes(include="number").columns:
        out[col] = out[col].apply(lambda x: f"{x:,.0f}" if x != 0 else "–")
    return out.to_dict(orient="records")

@app.route("/")
def index():
    return render_template("index.html")

@app.route("/process", methods=["POST"])
def process():
    try:
        purchase_files = request.files.getlist("purchase_files")
        books_files = request.files.getlist("books_files")
        tds_file = request.files.get("tds_file")

        if not (purchase_files and books_files and tds_file):
            return jsonify({"error": "At least one purchase file, one TDS ledger file, and one deduction register are required."}), 400

        # Consolidate purchase files
        purchase_clean = consolidate_purchase_files(purchase_files)
        purchase_clean["party_norm"] = purchase_clean["party"].apply(lambda x: str(x).upper().strip().replace("&","AND").replace(".","").replace(",",""))
        purchase_clean["pan_norm"] = purchase_clean["pan"].astype(str).str.upper().str.strip()
        
        # Consolidate books files
        books_clean = consolidate_books_files(books_files)
        books_clean["party_norm"] = books_clean["party"].apply(lambda x: str(x).upper().strip().replace("&","AND").replace(".","").replace(",",""))
        books_clean["pan_norm"] = books_clean["pan"].astype(str).str.upper().str.strip()
        
        # Read deduction register (single file)
        tds_raw = pd.read_excel(tds_file, header=None)
        tds26q = read_26q(tds_raw)
        
        # Build cleaned deduction register
        tds_clean = pd.DataFrame({
            "party": tds26q["party"],
            "pan": tds26q["pan_norm"],
            "gross_amount": tds26q["gross_26q"],
            "tds_amount": tds26q["tds_26q"],
            "source_file": getattr(tds_file, 'filename', 'Deduction Register'),
            "remark": "Included - Section 194Q"
        })

        # Convert cleaned data to standard format for reconciliation
        purchase_incl = purchase_clean[purchase_clean["remark"]=="Included"].copy()
        purchase_incl["match_key"] = purchase_incl["pan_norm"].where(purchase_incl["pan_norm"]!="", "NAME::"+purchase_incl["party_norm"])
        purchase = purchase_incl[["party_norm","pan_norm","match_key","amount"]].copy()
        purchase["party_canon"] = purchase["party_norm"]
        
        books_incl = books_clean[books_clean["remark"]=="Included"].copy()
        books_incl["match_key"] = books_incl["pan_norm"].where(books_incl["pan_norm"]!="", "NAME::"+books_incl["party_norm"])
        books = books_incl[["party_norm","pan_norm","match_key","tds_amount"]].rename(columns={"tds_amount":"tds_books"}).copy()
        books["party_canon"] = books["party_norm"]

        # Compute 194Q
        purchase_summary = compute_194q(purchase)

        # Aggregate
        books_sum = books.groupby("match_key", as_index=False).agg(
            tds_books=("tds_books", "sum"),
            party_norm_books=("party_norm", "first"),
            party_canon_books=("party_canon", "first"),
            pan_norm_books=("pan_norm", "first"))
        
        tds26q_sum = tds26q.groupby("match_key", as_index=False).agg(
            gross_26q=("gross_26q", "sum"),
            tds_26q=("tds_26q", "sum"),
            party_norm_26q=("party_norm", "first"),
            party_canon_26q=("party_canon", "first"),
            pan_norm_26q=("pan_norm", "first"))

        # Harmonise keys
        purchase_summary, books_sum, tds26q_sum = harmonise_keys(purchase_summary, books_sum, tds26q_sum)

        # Re-aggregate
        purchase_summary = purchase_summary.groupby("match_key", as_index=False).agg(
            total_purchase=("total_purchase", "sum"),
            liable_amount=("liable_amount", "sum"),
            tds_required=("tds_required", "sum"),
            party_norm=("party_norm", "first"),
            party_canon=("party_canon", "first"),
            pan_norm=("pan_norm", "first"))
        
        books_sum = books_sum.groupby("match_key", as_index=False).agg(
            tds_books=("tds_books", "sum"),
            party_norm_books=("party_norm_books", "first"),
            party_canon_books=("party_canon_books", "first"),
            pan_norm_books=("pan_norm_books", "first"))
        
        tds26q_sum = tds26q_sum.groupby("match_key", as_index=False).agg(
            gross_26q=("gross_26q", "sum"),
            tds_26q=("tds_26q", "sum"),
            party_norm_26q=("party_norm_26q", "first"),
            party_canon_26q=("party_canon_26q", "first"),
            pan_norm_26q=("pan_norm_26q", "first"))

        # Three-way merge
        final = (purchase_summary.merge(books_sum, on="match_key", how="outer")
                                 .merge(tds26q_sum, on="match_key", how="outer")
                                 .fillna(0))

        def _coalesce_str(*cols):
            out = pd.Series([""] * len(final))
            for col in cols:
                if col not in final.columns: continue
                mask = out.astype(str).str.strip() == ""
                values = final[col].replace(0, "").fillna("").astype(str).str.strip()
                # Only update if values are non-empty and not "0"
                values = values.where(values != "0", "")
                out = out.where(~mask, values)
            return out

        final["party_display"] = _coalesce_str("party_norm", "party_norm_books", "party_norm_26q")
        final["pan_display"] = _coalesce_str("pan_norm", "pan_norm_books", "pan_norm_26q")

        for c in ["total_purchase", "liable_amount", "tds_required", "tds_books", "gross_26q", "tds_26q"]:
            if c not in final.columns: final[c] = 0
            final[c] = pd.to_numeric(final[c], errors="coerce").fillna(0)

        final["short_books"] = final["tds_books"] - final["tds_required"]
        final["short_26q"] = final["tds_26q"] - final["tds_required"]

        def _status_books(row):
            diff = row["short_books"]
            if row["tds_required"] == 0: return "N/A"
            if diff < -1: return "Short"
            if diff > 1: return "Excess"
            return "OK"

        def _status_26q(row):
            diff = row["short_26q"]
            if row["tds_required"] == 0: return "N/A"
            if diff < -1: return "Short"
            if diff > 1: return "Excess"
            return "OK"

        final["status_books"] = final.apply(_status_books, axis=1)
        final["status_26q"] = final.apply(_status_26q, axis=1)

        # Metrics
        metrics = {
            "total_purchase": f"₹{final['total_purchase'].sum():,.0f}",
            "tds_required": f"₹{final['tds_required'].sum():,.0f}",
            "tds_books": f"₹{final['tds_books'].sum():,.0f}",
            "tds_26q": f"₹{final['tds_26q'].sum():,.0f}",
            "parties_liable": int((final["tds_required"] > 0).sum()),
            "books_delta": f"₹{(final['tds_books'].sum() - final['tds_required'].sum()):,.0f}",
            "tds26q_delta": f"₹{(final['tds_26q'].sum() - final['tds_required'].sum()):,.0f}",
            "short_books_count": int((final["short_books"] < -1).sum()),
            "short_26q_count": int((final["short_26q"] < -1).sum())}

        # Table data
        tab1 = _fmt_df(purchase_summary[["match_key", "party_norm", "pan_norm", "total_purchase", "liable_amount", "tds_required"]].rename(columns={
            "match_key": "Key", "party_norm": "Party", "pan_norm": "PAN",
            "total_purchase": "Total Purchase (₹)", "liable_amount": "Liable Amt (₹)", "tds_required": "TDS Required (₹)"}))
        
        tab2 = _fmt_df(purchase_summary[purchase_summary["liable_amount"] > 0][["match_key", "party_norm", "pan_norm", "total_purchase", "liable_amount", "tds_required"]].rename(columns={
            "match_key": "Key", "party_norm": "Party", "pan_norm": "PAN",
            "total_purchase": "Total Purchase (₹)", "liable_amount": "Liable Amt (₹)", "tds_required": "TDS Required (₹)"}))
        
        tab3 = _fmt_df(final[["match_key", "party_display", "pan_display", "tds_required", "tds_books", "short_books", "status_books"]].rename(columns={
            "match_key": "Key", "party_display": "Party", "pan_display": "PAN",
            "tds_required": "TDS Reqd (₹)", "tds_books": "TDS Books (₹)", "short_books": "Difference (₹)", "status_books": "Status"}))
        
        tab4 = _fmt_df(final[["match_key", "party_display", "pan_display", "gross_26q", "tds_required", "tds_26q", "short_26q", "status_26q"]].rename(columns={
            "match_key": "Key", "party_display": "Party", "pan_display": "PAN",
            "gross_26q": "Gross 26Q (₹)", "tds_required": "TDS Reqd (₹)", "tds_26q": "TDS 26Q (₹)", "short_26q": "Difference (₹)", "status_26q": "Status"}))
        
        tab5 = _fmt_df(final[["match_key", "party_display", "pan_display", "total_purchase", "liable_amount", "tds_required", "tds_books", "short_books", "status_books", "gross_26q", "tds_26q", "short_26q", "status_26q"]].rename(columns={
            "match_key": "Key", "party_display": "Party", "pan_display": "PAN",
            "total_purchase": "Purchase (₹)", "liable_amount": "Liable (₹)", "tds_required": "TDS Reqd (₹)",
            "tds_books": "Books TDS (₹)", "short_books": "Books Δ (₹)", "status_books": "Books Status",
            "gross_26q": "26Q Gross (₹)", "tds_26q": "26Q TDS (₹)", "short_26q": "26Q Δ (₹)", "status_26q": "26Q Status"}))

        # Data quality
        name_key_rows = final[final["match_key"].astype(str).str.startswith("NAME::")][["match_key", "party_display"]].rename(columns={"match_key": "Name Key", "party_display": "Party"})
        no_purchase_rows = final[(final["tds_26q"] > 0) & (final["total_purchase"] == 0)][["match_key", "party_display", "tds_26q"]].rename(columns={"match_key": "Key", "party_display": "Party", "tds_26q": "26Q TDS (₹)"})

        dq = {"name_only": _fmt_df(name_key_rows), "no_purchase": _fmt_df(no_purchase_rows)}

        # Store result for Excel export
        token = str(uuid.uuid4())
        _results[token] = {
            "purchase_summary": purchase_summary,
            "final": final,
            "purchase_clean": purchase_clean,
            "books_clean": books_clean,
            "tds_clean": tds_clean}

        return jsonify({
            "token": token,
            "metrics": metrics,
            "tabs": {"tab1": tab1, "tab2": tab2, "tab3": tab3, "tab4": tab4, "tab5": tab5},
            "dq": dq})

    except Exception as exc:
        return jsonify({"error": str(exc), "trace": traceback.format_exc()}), 500

@app.route("/download/<token>")
def download(token: str):
    result = _results.get(token)
    if not result: return "Session expired. Please re-upload and process.", 404

    purchase_summary = result["purchase_summary"]
    final = result["final"]
    purchase_clean = result["purchase_clean"]
    books_clean = result["books_clean"]
    tds_clean = result["tds_clean"]

    excel_file = export_to_excel_openpyxl({
        "Purchase Summary": purchase_summary[["match_key", "party_norm", "pan_norm", "total_purchase", "liable_amount", "tds_required"]],
        "194Q Computation": purchase_summary[purchase_summary["liable_amount"] > 0][["match_key", "party_norm", "pan_norm", "total_purchase", "liable_amount", "tds_required"]],
        "Books vs Required": final[["match_key", "party_display", "pan_display", "tds_required", "tds_books", "short_books", "status_books"]],
        "26Q vs Required": final[["match_key", "party_display", "pan_display", "gross_26q", "tds_required", "tds_26q", "short_26q", "status_26q"]],
        "Final Reconciliation": final[["match_key", "party_display", "pan_display", "total_purchase", "liable_amount", "tds_required", "tds_books", "short_books", "status_books", "gross_26q", "tds_26q", "short_26q", "status_26q"]],
        "Cleaned Purchase Ledger": purchase_clean[["party", "pan", "amount", "amount_column", "source_file", "remark"]],
        "Cleaned TDS Ledger": books_clean[["party", "pan", "tds_amount", "tds_columns", "source_file", "remark"]],
        "Cleaned Deduction Register": tds_clean[["party", "pan", "gross_amount", "tds_amount", "source_file", "remark"]]})

    return send_file(excel_file, download_name="194Q_Reconciliation.xlsx", as_attachment=True,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=False)
