"""
Jarvis Ultra (Powerful Reconciliation Platform) — v4.11
--------------------------------------------------
Modes:
1. Purchase Register vs GSTR-2B — untouched
2. Sales Register vs GSTR-1 B2B — untouched
3. Input Reconciliation (Books CGST/SGST/IGST vs GSTR-2B) — FIXED:
   - GSTIN compulsory (side-by-side GSTIN Books vs 2B)
   - Auto-detect CGST / SGST / IGST (1 sheet or 2-3 sheets)
   - Blank invoice no → show 'nan', status Invoice No Mismatch, row NEVER skipped
   - Amount Fallback match on GSTIN + taxable + tax heads + date + party
   - Safe column access for all mapped fields
   - FIX: scalar assignment crashes (date/gstin/party missing)
   - FIX: 3-sheet merge metadata loss
   - FIX: active_heads detection
   - FIX: index alignment for invoice_no fallback
   - FIX: NaN-safe ITC matched in Excel
"""

import streamlit as st
import pandas as pd
import numpy as np
from rapidfuzz import fuzz, process
import re
import json
import xlsxwriter
from io import BytesIO
from datetime import datetime

st.set_page_config(
    page_title="Jarvis Ultra | Powerful Reconciliation Platform",
    page_icon="🤖",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.markdown("""
<style>
.main-header { font-size: 2.4rem; font-weight: 700; color: #1E3A5F; margin-bottom: 0.2rem; }
.sub-header { font-size: 1.1rem; color: #5A6A7A; margin-bottom: 1.5rem; }
.stDownloadButton button { background-color: #2563EB; color: white; border-radius: 8px; }
</style>
""", unsafe_allow_html=True)

# --------------------------
# Cleaning helpers
# --------------------------
EMPTY_GSTIN_WORDS = {'NAN', 'NONE', 'NA', 'N/A', '-', '--', 'NIL', 'URD', 'UNREGISTERED', '0'}

def clean_gstin(val):
    if pd.isna(val):
        return ""
    s = str(val).strip().upper().replace(" ", "").replace("\xa0", "")
    return "" if s in EMPTY_GSTIN_WORDS else s

def clean_invoice(val):
    if pd.isna(val):
        return ""
    s = str(val).strip().upper().replace("\xa0", "")
    if s.endswith('.0'):
        s = s[:-2]
    return re.sub(r'[\s\.\-_/\\]', '', s)

def get_normalized_inv_for_matching(val):
    if pd.isna(val):
        return ""
    s = str(val).strip().upper().replace("\xa0", "")
    if s.endswith('.0'):
        s = s[:-2]
    for prefix in ['INV', 'BILL', 'GST', 'NO', 'B']:
        if s.startswith(prefix) and len(s) > len(prefix):
            s = s[len(prefix):]
    s = re.sub(r'[\s\.\-_/\\]', '', s)
    s = s.lstrip('0')
    return s if s else '0'

def clean_amount(val):
    try:
        if pd.isna(val):
            return 0.0
        if isinstance(val, str):
            val = val.replace(',', '').replace('₹', '').strip()
        return round(float(val), 2)
    except Exception:
        return 0.0

def parse_date(val):
    if pd.isna(val) or val == "" or str(val).strip() == "":
        return None
    try:
        dt = pd.to_datetime(val, dayfirst=True, errors='coerce')
        if pd.notna(dt):
            return dt
    except Exception:
        pass
    return None

def format_date_str(dt):
    if dt is not None and pd.notna(dt):
        return dt.strftime('%d-%m-%Y')
    return ""

def calculate_date_diff_days(d1, d2):
    if d1 is not None and d2 is not None and pd.notna(d1) and pd.notna(d2):
        return abs((d1 - d2).days)
    return 9999

def _safe_series(df, value):
    """Return a Series of `value` aligned to df.index (avoids scalar assignment bugs)."""
    return pd.Series([value] * len(df), index=df.index)

def normalize_df(df, mapping):
    result = pd.DataFrame(index=df.index)
    if mapping.get('gstin') and mapping['gstin'] in df.columns:
        result['gstin'] = df[mapping['gstin']].apply(clean_gstin)
    else:
        result['gstin'] = _safe_series(df, "")
    if mapping.get('party_name') and mapping['party_name'] in df.columns:
        result['party_name'] = (
            df[mapping['party_name']].astype(str).str.strip()
            .replace({'nan': '', 'None': '', 'NaT': ''})
        )
    else:
        result['party_name'] = _safe_series(df, "")
    result['invoice_no'] = df[mapping['invoice_no']].apply(clean_invoice)
    result['invoice_no_match'] = df[mapping['invoice_no']].apply(get_normalized_inv_for_matching)
    result['invoice_no_raw'] = df[mapping['invoice_no']].astype(str).str.strip().replace({'nan': '', 'None': ''})
    if mapping.get('invoice_date') and mapping['invoice_date'] in df.columns:
        result['parsed_date'] = df[mapping['invoice_date']].apply(parse_date)
    else:
        result['parsed_date'] = _safe_series(df, None)
    result['invoice_date'] = result['parsed_date'].apply(format_date_str)
    result['taxable'] = df[mapping['taxable']].apply(clean_amount) if mapping.get('taxable') and mapping['taxable'] in df.columns else _safe_series(df, 0.0)
    for h in ['igst', 'cgst', 'sgst']:
        if mapping.get(h) and mapping[h] in df.columns:
            result[h] = df[mapping[h]].apply(clean_amount)
        else:
            result[h] = _safe_series(df, 0.0)
    result['total_tax'] = result['igst'] + result['cgst'] + result['sgst']
    result['orig_idx'] = df.index
    return result

def create_match_key(gstin, inv):
    return f"{gstin}|{inv}"

# --------------------------
# CDNR
# --------------------------
CDNR_COLS = ['Note Date', 'GSTIN', 'Party Name', 'Note No', 'Note Type', 'Taxable', 'IGST', 'CGST', 'SGST', 'Total Tax']

def normalize_cdnr(df):
    empty = pd.DataFrame(columns=CDNR_COLS)
    if df is None or df.empty:
        return empty
    def col(*names):
        for n in names:
            if n in df.columns:
                return n
        return None
    g, n, t = col('GSTIN of supplier', 'GSTIN'), col('Note number', 'Note No'), col('Note type')
    if not (g and n and t):
        return empty
    nm, dt = col('Trade/Legal name', 'Party Name'), col('Note date', 'Note Date')
    tx = col('Taxable Value (₹)', 'Taxable Value', 'Taxable')
    ig, cg, sg = col('Integrated Tax(₹)', 'IGST'), col('Central Tax(₹)', 'CGST'), col('State/UT Tax(₹)', 'SGST')
    out = pd.DataFrame(index=df.index)
    out['GSTIN'] = df[g].apply(clean_gstin)
    out['Note No'] = df[n].astype(str).str.strip().replace({'nan': '', 'None': ''})
    out['Party Name'] = df[nm].astype(str).str.strip().replace({'nan': '', 'None': ''}) if nm else ''
    out['Note Date'] = df[dt].apply(parse_date).apply(format_date_str) if dt else ''
    def ntype(v):
        s = str(v).lower()
        return 'Credit Note' if 'credit' in s else ('Debit Note' if 'debit' in s else str(v).strip())
    out['Note Type'] = df[t].apply(ntype)
    out['Taxable'] = df[tx].apply(clean_amount) if tx else 0.0
    out['IGST'] = df[ig].apply(clean_amount) if ig else 0.0
    out['CGST'] = df[cg].apply(clean_amount) if cg else 0.0
    out['SGST'] = df[sg].apply(clean_amount) if sg else 0.0
    out['Total Tax'] = out['IGST'] + out['CGST'] + out['SGST']
    out = out[(out['GSTIN'] != '') & (out['Note No'] != '')]
    return out[CDNR_COLS].reset_index(drop=True)

def cdnr_totals(cdnr):
    if cdnr is None or cdnr.empty:
        return 0.0, 0.0
    cr = cdnr.loc[cdnr['Note Type'] == 'Credit Note', 'Total Tax'].sum()
    dr = cdnr.loc[cdnr['Note Type'] == 'Debit Note', 'Total Tax'].sum()
    return float(cr), float(dr)

# --------------------------
# Status logic (Purchase mode — untouched)
# --------------------------
ITC_BLOCKED = ('Duplicate Invoice', 'GSTIN Missing', 'GSTIN Mismatch', 'Missing in 2B')

def calc_status(r, tol, date_tol=3):
    if str(r['Match Type']).startswith('Duplicate'):
        return 'Duplicate Invoice'
    gb = str(r['GSTIN (Books)']).strip().upper()
    gg = str(r['GSTIN (2B)']).strip().upper()
    ib = str(r['Invoice No (Books)']).strip().upper()
    ig = str(r['Invoice No (2B)']).strip().upper()
    if gb == "":
        return 'GSTIN Missing'
    if ig == "" and str(r['Match Type']) == 'Missing in 2B':
        return 'Missing in 2B'
    if gg != "" and gb != gg:
        return 'GSTIN Mismatch'
    if abs(r['Taxable Diff']) > tol or abs(r['Tax Diff']) > tol:
        return 'Value Mismatch'
    if ig != "" and (ib == "" or clean_invoice(ib) != clean_invoice(ig)):
        return 'Invoice No Mismatch'
    if r['Match Type'] in ('Near Match', 'Amount Fallback', 'Invoice No Missing (Matched)') and ib != ig:
        return 'Invoice No Mismatch'
    d1, d2 = r['Invoice Date (Books)'], r['Invoice Date (2B)']
    if date_tol is not None and d1 and d2:
        a = pd.to_datetime(d1, dayfirst=True, errors='coerce')
        b = pd.to_datetime(d2, dayfirst=True, errors='coerce')
        if pd.notna(a) and pd.notna(b) and abs((a - b).days) > date_tol:
            return 'Date Mismatch'
    return 'Exact Match'

def mk_row(p, g, match_type, score):
    has = g is not None
    return {
        'Invoice Date (Books)': p['invoice_date'],
        'Invoice Date (2B)': g['invoice_date'] if has else '',
        'Match Type': match_type,
        'GSTIN (Books)': p['gstin'],
        'GSTIN (2B)': g['gstin'] if has else '',
        'Party Name': p['party_name'] or (g['party_name'] if has else ''),
        'Invoice No (Books)': p['invoice_no_raw'],
        'Invoice No (2B)': g['invoice_no_raw'] if has else '',
        'Taxable (Books)': p['taxable'],
        'Taxable (2B)': g['taxable'] if has else 0.0,
        'IGST (Books)': p['igst'],
        'IGST (2B)': g['igst'] if has else 0.0,
        'CGST (Books)': p['cgst'],
        'CGST (2B)': g['cgst'] if has else 0.0,
        'SGST (Books)': p['sgst'],
        'SGST (2B)': g['sgst'] if has else 0.0,
        'Fuzzy Score': score,
    }

def finalize_matched(rows, tol, date_tol=3):
    df = pd.DataFrame(rows)
    if df.empty:
        return df
    df['Taxable Diff'] = (df['Taxable (Books)'] - df['Taxable (2B)']).round(2)
    df['Total Tax (Books)'] = df['IGST (Books)'] + df['CGST (Books)'] + df['SGST (Books)']
    df['Total Tax (2B)'] = df['IGST (2B)'] + df['CGST (2B)'] + df['SGST (2B)']
    df['Tax Diff'] = (df['Total Tax (Books)'] - df['Total Tax (2B)']).round(2)
    df.insert(2, 'Status', df.apply(lambda r: calc_status(r, tol, date_tol), axis=1))
    itc = np.zeros(len(df))
    for h in ['IGST', 'CGST', 'SGST']:
        itc += np.minimum(df[f'{h} (Books)'].fillna(0), df[f'{h} (2B)'].fillna(0)).values
    df['ITC Matched'] = np.where(df['Status'].isin(ITC_BLOCKED), 0.0, itc).round(2)
    df['_d'] = pd.to_datetime(df['Invoice Date (Books)'], dayfirst=True, errors='coerce')
    df = df.sort_values(by=['Status', '_d'], na_position='last').drop(columns='_d').reset_index(drop=True)
    return df

def reconcile(pr_all, gstr_df, amount_tolerance=2.0, fuzzy_threshold=88, max_date_gap_days=2, period_start=None, date_tol=3):
    tol = amount_tolerance
    gstr = gstr_df.copy()
    pr_blank = pr_all[pr_all['gstin'] == ''].copy()
    pr = pr_all[pr_all['gstin'] != ''].copy()
    pr_with_inv = pr[pr['invoice_no'] != ''].copy()
    pr_no_inv = pr[pr['invoice_no'] == ''].copy()
    pr_with_inv['key'] = pr_with_inv.apply(lambda r: create_match_key(r['gstin'], r['invoice_no']), axis=1)
    gstr['key'] = gstr.apply(lambda r: create_match_key(r['gstin'], r['invoice_no']), axis=1)
    pr_with_inv['dup_key'] = pr_with_inv.apply(lambda r: create_match_key(r['gstin'], r['invoice_no_match']), axis=1)
    duplicate_pr_idxs = set(pr_with_inv[pr_with_inv.duplicated(subset=['dup_key'], keep='first')].index)
    pr_non_dup = pr_with_inv[~pr_with_inv.index.isin(duplicate_pr_idxs)].copy()
    exact_keys = set(pr_non_dup['key']) & set(gstr['key'])
    exact_pairs = []
    for key in exact_keys:
        exact_pairs.append((pr_non_dup[pr_non_dup['key'] == key].index[0], gstr[gstr['key'] == key].index[0]))
    matched_pr = {p for p, _ in exact_pairs}
    matched_g = {g for _, g in exact_pairs}
    remaining_pr = pr_non_dup[~pr_non_dup.index.isin(matched_pr)]
    remaining_g = gstr[~gstr.index.isin(matched_g)]
    fuzzy_pairs = []
    for gstin, pr_group in remaining_pr.groupby('gstin'):
        g_group = remaining_g[remaining_g['gstin'] == gstin]
        if g_group.empty:
            continue
        g_invs = g_group['invoice_no_match'].tolist()
        g_map = dict(zip(g_group['invoice_no_match'], g_group.index))
        used = set()
        for pr_idx, row in pr_group.iterrows():
            cand = [i for i in g_invs if i not in used]
            if not cand:
                break
            m = process.extractOne(row['invoice_no_match'], cand, scorer=fuzz.ratio)
            if m and m[1] >= fuzzy_threshold:
                fuzzy_pairs.append((pr_idx, g_map[m[0]], m[1]))
                used.add(m[0])
    for p, g, _ in fuzzy_pairs:
        matched_pr.add(p)
        matched_g.add(g)
    def level(pr_rows, need_partial):
        pairs = []
        for pr_idx, p in pr_rows.iterrows():
            subset = gstr[(gstr['gstin'] == p['gstin']) & (~gstr.index.isin(matched_g))]
            for g_idx, g in subset.iterrows():
                if need_partial:
                    pi, gi = p['invoice_no_match'], g['invoice_no_match']
                    if not ((pi in gi) or (gi in pi) or (p['invoice_no'] in g['invoice_no'])):
                        continue
                if abs(p['taxable'] - g['taxable']) <= tol and abs(p['total_tax'] - g['total_tax']) <= tol \
                   and calculate_date_diff_days(p['parsed_date'], g['parsed_date']) <= max_date_gap_days:
                    pairs.append((pr_idx, g_idx))
                    matched_g.add(g_idx)
                    break
        for p, _ in pairs:
            matched_pr.add(p)
        return pairs
    near_pairs = level(pr_with_inv[~pr_with_inv.index.isin(matched_pr)], True)
    fallback_pairs = level(pr_with_inv[~pr_with_inv.index.isin(matched_pr)], False)
    blank_inv_pairs = []
    for pr_idx, p in pr_no_inv.iterrows():
        cands = gstr[(gstr['gstin'] == p['gstin']) & (~gstr.index.isin(matched_g))]
        best_g = None
        for g_idx, g in cands.iterrows():
            amt_ok = abs(p['taxable'] - g['taxable']) <= tol and abs(p['total_tax'] - g['total_tax']) <= tol
            date_ok = calculate_date_diff_days(p['parsed_date'], g['parsed_date']) <= max_date_gap_days
            party_ok = (
                not p['party_name'] or not g['party_name']
                or fuzz.ratio(p['party_name'].lower(), g['party_name'].lower()) >= 75
            )
            if amt_ok and date_ok and party_ok:
                best_g = g_idx
                break
        if best_g is None:
            for g_idx, g in cands.iterrows():
                if abs(p['taxable'] - g['taxable']) <= tol:
                    best_g = g_idx
                    break
        if best_g is not None:
            blank_inv_pairs.append((pr_idx, best_g))
            matched_pr.add(pr_idx)
            matched_g.add(best_g)
    gstin_mis_pairs = []
    for pr_idx, p in pr_with_inv[(~pr_with_inv.index.isin(matched_pr)) & (~pr_with_inv.index.isin(duplicate_pr_idxs))].iterrows():
        cands = gstr[(~gstr.index.isin(matched_g)) & (gstr['gstin'] != p['gstin']) & ((gstr['taxable'] - p['taxable']).abs() <= tol) & ((gstr['total_tax'] - p['total_tax']).abs() <= tol)]
        for g_idx, g in cands.iterrows():
            if calculate_date_diff_days(p['parsed_date'], g['parsed_date']) > max_date_gap_days:
                continue
            inv_equal = g['invoice_no_match'] == p['invoice_no_match']
            similar = fuzz.ratio(g['gstin'], p['gstin']) >= 80 and \
                      fuzz.ratio(g['invoice_no_match'], p['invoice_no_match']) >= fuzzy_threshold
            if inv_equal or similar:
                gstin_mis_pairs.append((pr_idx, g_idx))
                matched_pr.add(pr_idx)
                matched_g.add(g_idx)
                break
    blank_pairs, blank_unmatched = [], []
    for pr_idx, p in pr_blank.iterrows():
        cands = gstr[(~gstr.index.isin(matched_g)) & ((gstr['taxable'] - p['taxable']).abs() <= tol) & ((gstr['total_tax'] - p['total_tax']).abs() <= tol)]
        found = None
        for g_idx, g in cands.iterrows():
            if p['invoice_no_match'] and g['invoice_no_match'] == p['invoice_no_match'] and \
               calculate_date_diff_days(p['parsed_date'], g['parsed_date']) <= max_date_gap_days:
                found = g_idx
                break
        if found is not None:
            blank_pairs.append((pr_idx, found))
            matched_g.add(found)
        else:
            blank_unmatched.append(pr_idx)
    rows = []
    for p, g in exact_pairs:
        rows.append(mk_row(pr_with_inv.loc[p], gstr.loc[g], 'Exact', 100))
    for p, g, s in fuzzy_pairs:
        rows.append(mk_row(pr_with_inv.loc[p], gstr.loc[g], 'Fuzzy / Normalized', s))
    for p, g in near_pairs:
        rows.append(mk_row(pr_with_inv.loc[p], gstr.loc[g], 'Near Match', 95))
    for p, g in fallback_pairs:
        rows.append(mk_row(pr_with_inv.loc[p], gstr.loc[g], 'Amount Fallback', 90))
    for p, g in blank_inv_pairs:
        rows.append(mk_row(pr_no_inv.loc[p], gstr.loc[g], 'Invoice No Missing (Matched)', 80))
    for p, g in gstin_mis_pairs:
        rows.append(mk_row(pr_with_inv.loc[p], gstr.loc[g], 'GSTIN Mismatch', 90))
    for p, g in blank_pairs:
        rows.append(mk_row(pr_blank.loc[p], gstr.loc[g], 'GSTIN Missing', 90))
    for p in blank_unmatched:
        rows.append(mk_row(pr_blank.loc[p], None, 'GSTIN Missing (no 2B match)', 0))
    for p in sorted(duplicate_pr_idxs):
        first = pr_non_dup[pr_non_dup['dup_key'] == pr_with_inv.loc[p, 'dup_key']]
        ref = first.iloc[0]['invoice_no_raw'] if not first.empty else pr_with_inv.loc[p, 'invoice_no_raw']
        rows.append(mk_row(pr_with_inv.loc[p], None, f'Duplicate of {ref}', 0))
    matched_df = finalize_matched(rows, tol, date_tol)
    cols_out = ['invoice_date', 'gstin', 'party_name', 'invoice_no_raw', 'taxable', 'igst', 'cgst', 'sgst', 'total_tax']
    names = ['Invoice Date', 'GSTIN', 'Party Name', 'Invoice No', 'Taxable', 'IGST', 'CGST', 'SGST', 'Total Tax']
    used_pr = set(matched_pr) | duplicate_pr_idxs
    missing = pr[~pr.index.isin(used_pr)][cols_out].copy()
    missing.columns = names
    extra_raw = gstr[~gstr.index.isin(matched_g)]
    extra = extra_raw[cols_out].copy()
    extra.columns = names
    if period_start is not None:
        ps = pd.Timestamp(period_start)
        is_prev = extra_raw['parsed_date'].apply(lambda d: d is not None and pd.notna(d) and d < ps)
    else:
        is_prev = pd.Series(False, index=extra_raw.index)
    extra['Status'] = np.where(is_prev, 'Previous Period', 'Extra in 2B')
    pr_by_gstin = {k: grp for k, grp in pr.groupby('gstin')}
    remarks = []
    for _, g in extra_raw.iterrows():
        note = ''
        grp = pr_by_gstin.get(g['gstin'])
        if grp is not None:
            hit = grp[((grp['taxable'] - g['taxable']).abs() <= tol) & ((grp['total_tax'] - g['total_tax']).abs() <= tol)]
            if not hit.empty:
                note = f"Same GSTIN & amount in Books (Inv {hit.iloc[0]['invoice_no_raw']}) - verify"
        remarks.append(note)
    extra['Remark'] = remarks
    return matched_df, missing, extra

def compute_itc(matched, missing, extra):
    m_ok = not matched.empty
    books = (matched['Total Tax (Books)'].sum() if m_ok else 0) + missing['Total Tax'].sum()
    gstr = (matched['Total Tax (2B)'].sum() if m_ok else 0) + extra['Total Tax'].sum()
    itc = matched['ITC Matched'].sum() if m_ok else 0
    return books, gstr, itc

# ============================================================
# INPUT RECONCILIATION — MODE 3 (FIXED)
# ============================================================
INPUT_MATCH_COLS = [
    'Status', 'GSTIN (2B)', 'GSTIN (Books)', 'Party Name',
    'Invoice No (2B)', 'Invoice No (Books)', 'Invoice Date (2B)', 'Invoice Date (Books)',
    'Taxable (2B)', 'IGST (2B)', 'CGST (2B)', 'SGST (2B)',
    'Taxable (Books)', 'IGST (Books)', 'CGST (Books)', 'SGST (Books)',
    'Total Tax (2B)', 'Total Tax (Books)', 'Tax Diff', 'Fuzzy Score', 'Warning'
]

def _preserve_inv_raw(val):
    """FIX: normalize 'NaN', 'NONE', 'NAT' (any case) to 'nan'."""
    if pd.isna(val):
        return 'nan'
    s = str(val).strip()
    if s == '' or s.lower() in ('none', 'nat', 'nan'):
        return 'nan'
    return s

def _is_blank_inv_disp(v):
    """True if the displayed invoice string is blank/nan (any case)."""
    return str(v).strip().lower() in ('', 'nan', 'none', 'nat')

def normalize_books_tax(df, mapping):
    """FIX: safe normalize for Mode 3. All scalar fallbacks are Series (index-aligned)."""
    out = pd.DataFrame(index=df.index)

    def col_or_none(key):
        c = mapping.get(key)
        return c if c and c in df.columns else None

    gstin_c = col_or_none('gstin')
    out['gstin'] = df[gstin_c].apply(clean_gstin) if gstin_c else _safe_series(df, '')

    party_c = col_or_none('party_name')
    if party_c:
        out['party_name'] = (
            df[party_c].astype(str).str.strip()
            .replace({'nan': '', 'None': '', 'NaT': '', 'nat': ''})
        )
    else:
        out['party_name'] = _safe_series(df, '')

    inv_c = col_or_none('invoice_no')
    if inv_c:
        out['invoice_no_raw'] = df[inv_c].apply(_preserve_inv_raw)
    else:
        out['invoice_no_raw'] = _safe_series(df, 'nan')
    out['invoice_no_clean'] = out['invoice_no_raw'].apply(lambda x: '' if _is_blank_inv_disp(x) else clean_invoice(x))
    out['invoice_no_match'] = out['invoice_no_raw'].apply(lambda x: '' if _is_blank_inv_disp(x) else get_normalized_inv_for_matching(x))

    date_c = col_or_none('date')
    if date_c:
        out['parsed_date'] = df[date_c].apply(parse_date)
    else:
        out['parsed_date'] = _safe_series(df, None)
    out['invoice_date'] = out['parsed_date'].apply(format_date_str)

    cgst_c = col_or_none('cgst')
    sgst_c = col_or_none('sgst')
    igst_c = col_or_none('igst')
    tax_c = col_or_none('taxable')
    out['cgst'] = df[cgst_c].apply(clean_amount) if cgst_c else _safe_series(df, 0.0)
    out['sgst'] = df[sgst_c].apply(clean_amount) if sgst_c else _safe_series(df, 0.0)
    out['igst'] = df[igst_c].apply(clean_amount) if igst_c else _safe_series(df, 0.0)
    out['taxable'] = df[tax_c].apply(clean_amount) if tax_c else _safe_series(df, 0.0)
    out['total_tax'] = out['igst'] + out['cgst'] + out['sgst']
    out['orig_idx'] = df.index
    return out

def books_2b_match(books_df, gstr_df, amount_tolerance=2.0, fuzzy_threshold=88, date_tol=3, ignore_date=False, active_heads=('cgst', 'sgst', 'igst')):
    """
    Mode 3 matching (Mode 1 style):
    - GSTIN compulsory for matching
    - Blank invoice no → never skipped; shown as 'nan'; status Invoice No Mismatch
    - Side-by-side GSTIN (Books) / GSTIN (2B)
    - Duplicate GSTIN+Invoice No in Books → status Duplicate Invoice (first kept for match)
    - Amount Fallback uses GSTIN + taxable + tax heads + date + party
    """
    tol = amount_tolerance
    eff_date_tol = None if ignore_date else int(date_tol)
    books = books_df.copy()
    gstr = gstr_df.copy()

    # Ensure required columns exist on books (Series-aligned defaults)
    for col, default in [
        ('gstin', ''), ('party_name', ''), ('invoice_no_raw', 'nan'),
        ('invoice_no_clean', ''), ('invoice_no_match', ''),
        ('parsed_date', None), ('invoice_date', ''),
        ('cgst', 0.0), ('sgst', 0.0), ('igst', 0.0), ('taxable', 0.0),
    ]:
        if col not in books.columns:
            books[col] = _safe_series(books, default)

    # FIX: ensure gstr has required columns with index-aligned defaults
    for col, default in [
        ('gstin', ''), ('party_name', ''), ('invoice_no_raw', ''),
        ('invoice_date', ''), ('parsed_date', None),
        ('cgst', 0.0), ('sgst', 0.0), ('igst', 0.0), ('taxable', 0.0),
        ('invoice_no', ''),
    ]:
        if col not in gstr.columns:
            gstr[col] = _safe_series(gstr, default)

    # FIX: build gstr['invoice_no'] cleanly with index alignment
    if 'invoice_no' not in gstr.columns or gstr['invoice_no'].isna().all() or (gstr['invoice_no'].astype(str).str.strip() == '').all():
        gstr['invoice_no'] = gstr['invoice_no_raw'].apply(
            lambda x: '' if _is_blank_inv_disp(x) else clean_invoice(x)
        )

    books['_total_tax'] = (books['igst'].fillna(0) + books['cgst'].fillna(0) + books['sgst'].fillna(0)).round(2)
    gstr['_total_tax'] = (gstr['igst'].fillna(0) + gstr['cgst'].fillna(0) + gstr['sgst'].fillna(0)).round(2)

    def _party_str(v):
        if v is None or (isinstance(v, float) and pd.isna(v)):
            return ''
        s = str(v).strip()
        return '' if s.lower() in ('nan', 'none', 'nat', '') else s

    def date_diff_days(d1, d2):
        if d1 is None or d2 is None or pd.isna(d1) or pd.isna(d2):
            return None
        return abs((d1 - d2).days)

    def date_ok(d1, d2):
        if eff_date_tol is None:
            return True
        dd = date_diff_days(d1, d2)
        if dd is None:
            return True
        return dd <= eff_date_tol

    def amounts_equal(b, g):
        for h in active_heads:
            if abs(float(b.get(h, 0) or 0) - float(g.get(h, 0) or 0)) > tol:
                return False
        return True

    def party_ok(b, g):
        pb, pg = _party_str(b.get('party_name', '')), _party_str(g.get('party_name', ''))
        if not pb or not pg:
            return True
        def looks_gstin(s):
            s = s.replace(' ', '').upper()
            return len(s) == 15 and s[:2].isdigit()
        if looks_gstin(pb) or looks_gstin(pg):
            return True
        return fuzz.ratio(pb.lower(), pg.lower()) >= 75

    matched_books, matched_2b, pairs = set(), set(), []

    # ----- Duplicate detection (Mode 1 style): GSTIN + normalized invoice no -----
    duplicate_books_idxs = set()
    dup_ref = {}
    _seen_dup = {}
    for b_idx, b in books.iterrows():
        gst = str(b.get('gstin', '') or '').strip()
        if not gst:
            continue
        # FIX: skip blank/nan invoice rows from duplicate detection
        if _is_blank_inv_disp(b.get('invoice_no_raw', '')):
            continue
        inv_m = str(b.get('invoice_no_match', '') or '').strip()
        if not inv_m or inv_m == '0':
            continue
        dkey = f"{gst}|{inv_m}"
        if dkey in _seen_dup:
            duplicate_books_idxs.add(b_idx)
            dup_ref[b_idx] = _seen_dup[dkey]
        else:
            _seen_dup[dkey] = b.get('invoice_no_raw', inv_m)

    # STEP 1: Exact GSTIN + Invoice No (both non-blank; skip duplicates)
    b_key = {}
    for b_idx, b in books.iterrows():
        if b_idx in duplicate_books_idxs:
            continue
        if b['gstin'] and b['invoice_no_clean']:
            b_key.setdefault(f"{b['gstin']}|{b['invoice_no_clean']}", []).append(b_idx)
    g_key = {}
    for g_idx, g in gstr.iterrows():
        inv = g['invoice_no'] if g.get('invoice_no') else ''
        if g['gstin'] and inv:
            g_key.setdefault(f"{g['gstin']}|{inv}", []).append(g_idx)
    for key in set(b_key) & set(g_key):
        bl = [i for i in b_key[key] if i not in matched_books]
        gl = [i for i in g_key[key] if i not in matched_2b]
        for b_idx, g_idx in zip(bl, gl):
            pairs.append((b_idx, g_idx, 'STEP1', 100, ''))
            matched_books.add(b_idx)
            matched_2b.add(g_idx)

    # STEP 2: Same GSTIN + Amount (+ Date / Party) — blank inv NEVER skipped
    for b_idx, b in books.iterrows():
        if b_idx in matched_books or b_idx in duplicate_books_idxs or not b['gstin']:
            continue
        is_blank_inv = _is_blank_inv_disp(b.get('invoice_no_raw', ''))
        cands = gstr[(~gstr.index.isin(matched_2b)) & (gstr['gstin'] == b['gstin'])]
        if cands.empty:
            continue

        best_g, best_score, best_warn = None, -1, ''

        for g_idx, g in cands.iterrows():
            if not amounts_equal(b, g):
                continue
            dd = date_diff_days(b['parsed_date'], g['parsed_date'])
            d_ok = date_ok(b['parsed_date'], g['parsed_date'])
            p_ok = party_ok(b, g)

            if d_ok and p_ok:
                score, tier = 95, 'amt+date+party'
            elif d_ok:
                score, tier = 90, 'amt+date'
            elif is_blank_inv:
                score, tier = 80, 'amt only'
            else:
                continue

            if score > best_score:
                best_score = score
                best_g = g_idx
                warn = ''
                if dd and dd > 0 and d_ok:
                    warn = f"Date diff {dd} days (within tolerance)"
                if is_blank_inv:
                    warn = (warn + '; ' if warn else '') + f"Books Invoice No was blank/nan (matched by GSTIN+{tier})"
                best_warn = warn

        if best_g is not None:
            pairs.append((b_idx, best_g, 'STEP2', best_score, best_warn))
            matched_books.add(b_idx)
            matched_2b.add(best_g)

    # STEP 3: Same Invoice No + Amount (different GSTIN)
    for b_idx, b in books.iterrows():
        if b_idx in matched_books or b_idx in duplicate_books_idxs or not b['gstin']:
            continue
        if not b['invoice_no_clean']:
            continue
        cands = gstr[(~gstr.index.isin(matched_2b)) & (gstr['gstin'] != b['gstin'])]
        for g_idx, g in cands.iterrows():
            inv_eq = bool(g.get('invoice_no')) and b['invoice_no_clean'] == g['invoice_no']
            if inv_eq and amounts_equal(b, g):
                pairs.append((b_idx, g_idx, 'STEP3', 90,
                              f"Matched on invoice+amount; GSTIN differs (2B: {g['gstin']} vs Books: {b['gstin']})"))
                matched_books.add(b_idx)
                matched_2b.add(g_idx)
                break

    # STEP 4: Amount + Date only (different GSTIN)
    for b_idx, b in books.iterrows():
        if b_idx in matched_books or b_idx in duplicate_books_idxs or not b['gstin']:
            continue
        cands = gstr[(~gstr.index.isin(matched_2b)) & (gstr['gstin'] != b['gstin'])]
        for g_idx, g in cands.iterrows():
            if amounts_equal(b, g) and date_ok(b['parsed_date'], g['parsed_date']):
                dd = date_diff_days(b['parsed_date'], g['parsed_date'])
                inv_b_disp = b['invoice_no_raw'] if not _is_blank_inv_disp(b['invoice_no_raw']) else 'nan'
                inv_g_disp = g.get('invoice_no_raw', g.get('invoice_no', ''))
                if _is_blank_inv_disp(inv_g_disp):
                    inv_g_disp = 'nan'
                warn = f"Matched on amount+date only; Inv No mismatch (Books: {inv_b_disp} vs 2B: {inv_g_disp})"
                if dd and dd > 0:
                    warn += f"; Date diff {dd} days"
                pairs.append((b_idx, g_idx, 'STEP4', 70, warn))
                matched_books.add(b_idx)
                matched_2b.add(g_idx)
                break

    matched_rows = []
    for b_idx, g_idx, step, score, warn in pairs:
        b = books.loc[b_idx]
        g = gstr.loc[g_idx]
        dd = date_diff_days(b['parsed_date'], g['parsed_date'])
        amt_diff = any(abs(float(b.get(h, 0) or 0) - float(g.get(h, 0) or 0)) > tol for h in active_heads)
        date_bad = (eff_date_tol is not None) and (dd is not None) and (dd > eff_date_tol)
        gstin_bad = bool(b['gstin'] and g['gstin'] and b['gstin'] != g['gstin'])

        inv_b = str(b['invoice_no_raw']).strip().upper()
        inv_g = str(g.get('invoice_no_raw', g.get('invoice_no', ''))).strip().upper()
        inv_b_blank = _is_blank_inv_disp(inv_b)
        inv_g_blank = _is_blank_inv_disp(inv_g)
        if inv_b_blank and not inv_g_blank:
            inv_bad = True
        elif inv_g_blank and not inv_b_blank:
            inv_bad = True
        elif inv_b_blank and inv_g_blank:
            inv_bad = False
        else:
            inv_bad = (inv_b != inv_g)

        if amt_diff:
            status = 'Value Mismatch'
        elif gstin_bad:
            status = 'GSTIN Mismatch'
        elif inv_bad and step != 'STEP1':
            status = 'Invoice No Mismatch'
        elif date_bad:
            status = 'Date Mismatch'
        else:
            status = 'Exact Match'

        if inv_bad and step not in ('STEP3', 'STEP4'):
            inv_b_disp = inv_b if not inv_b_blank else 'nan'
            inv_g_disp = inv_g if not inv_g_blank else 'nan'
            warn = (warn + '; ' if warn else '') + f"Inv No mismatch (Books: {inv_b_disp} vs 2B: {inv_g_disp})"

        inv_books_out = 'nan' if inv_b_blank else b['invoice_no_raw']
        inv_2b_out = 'nan' if inv_g_blank else g.get('invoice_no_raw', g.get('invoice_no', ''))
        matched_rows.append({
            'Status': status,
            'GSTIN (2B)': g['gstin'],
            'GSTIN (Books)': b['gstin'],
            'Party Name': _party_str(g.get('party_name', '')) or _party_str(b.get('party_name', '')),
            'Invoice No (2B)': inv_2b_out,
            'Invoice No (Books)': inv_books_out,
            'Invoice Date (2B)': g.get('invoice_date', ''),
            'Invoice Date (Books)': b.get('invoice_date', ''),
            'Taxable (2B)': g.get('taxable', 0.0),
            'Taxable (Books)': b.get('taxable', 0.0),
            'IGST (2B)': g.get('igst', 0.0),
            'CGST (2B)': g.get('cgst', 0.0),
            'SGST (2B)': g.get('sgst', 0.0),
            'IGST (Books)': b.get('igst', 0.0),
            'CGST (Books)': b.get('cgst', 0.0),
            'SGST (Books)': b.get('sgst', 0.0),
            'Total Tax (2B)': round(float(g.get('igst', 0) or 0) + float(g.get('cgst', 0) or 0) + float(g.get('sgst', 0) or 0), 2),
            'Total Tax (Books)': round(float(b.get('igst', 0) or 0) + float(b.get('cgst', 0) or 0) + float(b.get('sgst', 0) or 0), 2),
            'Tax Diff': round(float(b['_total_tax']) - float(g['_total_tax']), 2),
            'Fuzzy Score': score,
            'Warning': warn,
        })

    # Append duplicate Books rows (Mode 1 style — not paired with 2B)
    for b_idx in sorted(duplicate_books_idxs):
        b = books.loc[b_idx]
        ref = dup_ref.get(b_idx, b.get('invoice_no_raw', ''))
        inv_books_out = 'nan' if _is_blank_inv_disp(b['invoice_no_raw']) else b['invoice_no_raw']
        matched_rows.append({
            'Status': 'Duplicate Invoice',
            'GSTIN (2B)': '',
            'GSTIN (Books)': b['gstin'],
            'Party Name': _party_str(b.get('party_name', '')),
            'Invoice No (2B)': '',
            'Invoice No (Books)': inv_books_out,
            'Invoice Date (2B)': '',
            'Invoice Date (Books)': b.get('invoice_date', ''),
            'Taxable (2B)': 0.0,
            'Taxable (Books)': b.get('taxable', 0.0),
            'IGST (2B)': 0.0,
            'CGST (2B)': 0.0,
            'SGST (2B)': 0.0,
            'IGST (Books)': b.get('igst', 0.0),
            'CGST (Books)': b.get('cgst', 0.0),
            'SGST (Books)': b.get('sgst', 0.0),
            'Total Tax (2B)': 0.0,
            'Total Tax (Books)': round(float(b.get('igst', 0) or 0) + float(b.get('cgst', 0) or 0) + float(b.get('sgst', 0) or 0), 2),
            'Tax Diff': round(float(b.get('_total_tax', 0) or 0), 2),
            'Fuzzy Score': 0,
            'Warning': f'Duplicate of {ref}',
        })
        matched_books.add(b_idx)

    matched_df = pd.DataFrame(matched_rows)
    if matched_df.empty:
        matched_df = pd.DataFrame(columns=INPUT_MATCH_COLS)
    else:
        for c in INPUT_MATCH_COLS:
            if c not in matched_df.columns:
                matched_df[c] = '' if c in ('Status', 'Warning', 'Party Name') else (0 if 'Tax' in c or 'Score' in c else '')
        matched_df = matched_df[INPUT_MATCH_COLS]
        order = {
            'Exact Match': 0, 'Value Mismatch': 1, 'GSTIN Mismatch': 2,
            'Invoice No Mismatch': 3, 'Date Mismatch': 4, 'Duplicate Invoice': 5,
        }
        matched_df['_o'] = matched_df['Status'].map(order).fillna(9)
        matched_df = matched_df.sort_values('_o').drop(columns=['_o']).reset_index(drop=True)

    # Zero-drop: ALL unmatched Books rows stay in missing_in_2b (including blank inv)
    miss_2b = books[~books.index.isin(matched_books)].copy()
    miss_2b_inv = miss_2b['invoice_no_raw'].apply(_preserve_inv_raw)
    missing_in_2b = pd.DataFrame({
        'Invoice Date': miss_2b['invoice_date'],
        'GSTIN': miss_2b['gstin'],
        'Party Name': miss_2b['party_name'].apply(_party_str),
        'Invoice No': miss_2b_inv,
        'Taxable': miss_2b['taxable'],
        'IGST': miss_2b['igst'],
        'CGST': miss_2b['cgst'],
        'SGST': miss_2b['sgst'],
        'Total Tax': miss_2b['_total_tax'],
    }).reset_index(drop=True)

    miss_books = gstr[~gstr.index.isin(matched_2b)].copy()
    missing_in_books = pd.DataFrame({
        'Invoice Date': miss_books['invoice_date'],
        'GSTIN': miss_books['gstin'],
        'Party Name': miss_books['party_name'].apply(_party_str) if 'party_name' in miss_books.columns else _safe_series(miss_books, ''),
        'Invoice No': miss_books['invoice_no_raw'].apply(_preserve_inv_raw) if 'invoice_no_raw' in miss_books.columns else miss_books.get('invoice_no', ''),
        'Taxable': miss_books['taxable'],
        'IGST': miss_books['igst'],
        'CGST': miss_books['cgst'],
        'SGST': miss_books['sgst'],
        'Total Tax': miss_books['_total_tax'],
    }).reset_index(drop=True)

    return matched_df, missing_in_2b, missing_in_books


def books_2b_counts(matched, missing_in_2b, missing_in_books):
    vc = matched['Status'].value_counts() if not matched.empty else {}
    g = lambda s: int(vc.get(s, 0))
    return {
        'matched': len(matched),
        'exact': g('Exact Match'),
        'value': g('Value Mismatch'),
        'gstin': g('GSTIN Mismatch'),
        'inv_corr': g('Invoice No Mismatch'),
        'date': g('Date Mismatch'),
        'dup': g('Duplicate Invoice'),
        'missing_in_2b': len(missing_in_2b),
        'missing_in_books': len(missing_in_books),
    }

def load_books_3sheets(file):
    """FIX: 2-sheet Date KeyError guard; 3-sheet metadata preservation; blank invoice handling."""
    file.seek(0)
    xl = pd.ExcelFile(file)
    sheets = xl.sheet_names

    def find_col(df, kws):
        low_cols = [str(c).lower().strip() for c in df.columns]
        inv_like = any('inv' in k or 'voucher' in k or 'bill' in k or 'inum' in k for k in kws)
        skip_tokens = ('type', 'category', 'nature', 'particular', 'ledger', 'name', 'status', 'series')
        best, best_score = None, -1
        for kw in kws:
            kw_l = kw.lower().strip()
            for i, c in enumerate(low_cols):
                if kw_l not in c:
                    continue
                if inv_like and any(tok in c for tok in skip_tokens) and not any(
                    x in c for x in ('no', 'num', 'number', 'inum', 'ref')
                ):
                    continue
                if c == kw_l:
                    score = 1000 + len(kw_l)
                elif c.startswith(kw_l) or c.endswith(kw_l):
                    score = 500 + len(kw_l)
                else:
                    score = 100 + len(kw_l)
                if inv_like and any(x in c for x in ('no', 'num', 'number', 'inum')):
                    score += 50
                if score > best_score:
                    best_score = score
                    best = df.columns[i]
        return best

    def std(df, tax_cols):
        df.columns = [str(c).strip() for c in df.columns]
        date_c = find_col(df, ['date'])
        party_c = find_col(df, ['party', 'name', 'ledger', 'particulars'])
        gstin_c = find_col(df, ['gstin'])
        inv_c = find_col(df, ['invoice no', 'invoice number', 'inv no', 'bill no', 'voucher no', 'vch no', 'voucher number', 'inum', 'reference no'])
        taxable_c = find_col(df, ['taxable'])
        out = pd.DataFrame(index=df.index)
        out['Date'] = df[date_c] if date_c else _safe_series(df, '')
        out['Party Name'] = df[party_c] if party_c else _safe_series(df, '')
        out['GSTIN'] = df[gstin_c] if gstin_c else _safe_series(df, '')
        out['Invoice No'] = df[inv_c].apply(_preserve_inv_raw) if inv_c else _safe_series(df, 'nan')
        out['Taxable'] = df[taxable_c] if taxable_c else _safe_series(df, 0)
        for tc in tax_cols:
            amt_c = find_col(df, [tc.lower()])
            out[tc] = df[amt_c] if amt_c else _safe_series(df, 0)
        return out

    def normalize_keys(d):
        d['GSTIN'] = d['GSTIN'].astype(str).str.strip().str.upper()
        d['Invoice No'] = d['Invoice No'].apply(_preserve_inv_raw).str.upper()
        return d

    keys = ['GSTIN', 'Invoice No']

    if len(sheets) == 1:
        df = xl.parse(sheets[0])
        df.columns = [str(c).strip() for c in df.columns]
        return df.dropna(how='all')

    if len(sheets) == 2:
        df1 = xl.parse(sheets[0])
        df1.columns = [str(c).strip() for c in df1.columns]
        tax_cols_1 = []
        if find_col(df1, ['cgst']):
            tax_cols_1.append('CGST')
        if find_col(df1, ['sgst', 'utgst']):
            tax_cols_1.append('SGST')
        s1 = std(df1, tax_cols_1)
        if 'CGST' not in s1.columns:
            s1['CGST'] = 0
        if 'SGST' not in s1.columns:
            s1['SGST'] = 0
        s2 = std(xl.parse(sheets[1]), ['IGST'])
        s1 = normalize_keys(s1)
        s2 = normalize_keys(s2)

        blank_vals = {'', 'NAN', 'NONE'}
        s1_blank = s1[s1['Invoice No'].isin(blank_vals)].copy()
        s2_blank = s2[s2['Invoice No'].isin(blank_vals)].copy()
        s1_valid = s1[~s1.index.isin(s1_blank.index)].copy()
        s2_valid = s2[~s2.index.isin(s2_blank.index)].copy()

        s2_merge_cols = keys + ['IGST'] + (['Date'] if 'Date' in s2_valid.columns else [])
        combined = s1_valid.merge(s2_valid[s2_merge_cols], on=keys, how='outer', suffixes=('', '_igst'))
        # FIX: guard Date_igst and Date existence
        if 'Date_igst' in combined.columns:
            if 'Date' in combined.columns:
                combined['Date'] = combined['Date'].fillna(combined['Date_igst'])
            else:
                combined['Date'] = combined['Date_igst']
            combined = combined.drop(columns=['Date_igst'])
        combined = pd.concat([combined, s1_blank, s2_blank], ignore_index=True)
        combined['Invoice No'] = combined['Invoice No'].apply(_preserve_inv_raw)
        combined = combined.fillna({'CGST': 0, 'SGST': 0, 'IGST': 0, 'Taxable': 0})
        combined['Party Name'] = combined['Party Name'].fillna('')
        return combined.dropna(how='all')

    if len(sheets) >= 3:
        # FIX: preserve Date/Party Name/Taxable from ALL sheets via coalesce
        cgst_s = normalize_keys(std(xl.parse(sheets[0]), ['CGST']))
        sgst_s = normalize_keys(std(xl.parse(sheets[1]), ['SGST']))
        igst_s = normalize_keys(std(xl.parse(sheets[2]), ['IGST']))

        meta_cols = ['Date', 'Party Name', 'Taxable']
        cgst_meta = cgst_s[keys + ['CGST'] + [c for c in meta_cols if c in cgst_s.columns]].copy()
        sgst_meta = sgst_s[keys + ['SGST'] + [c for c in meta_cols if c in sgst_s.columns]].copy()
        igst_meta = igst_s[keys + ['IGST'] + [c for c in meta_cols if c in igst_s.columns]].copy()

        # Rename meta columns with sheet suffix to detect which sheet had metadata
        for df, suffix in ((sgst_meta, '_sgst'), (igst_meta, '_igst')):
            for c in meta_cols:
                if c in df.columns and c in cgst_meta.columns:
                    df.rename(columns={c: f"{c}{suffix}"}, inplace=True)

        combined = cgst_meta.merge(sgst_meta, on=keys, how='outer')
        combined = combined.merge(igst_meta, on=keys, how='outer')

        # Coalesce metadata: prefer first non-null across sheets
        for c in meta_cols:
            variants = [c] + [f"{c}_sgst", f"{c}_igst"]
            present = [v for v in variants if v in combined.columns]
            if not present:
                combined[c] = '' if c != 'Taxable' else 0
            else:
                combined[c] = combined[present[0]]
                for v in present[1:]:
                    combined[c] = combined[c].fillna(combined[v])
                combined = combined.drop(columns=[v for v in present if v != c], errors='ignore')

        combined['Invoice No'] = combined['Invoice No'].apply(_preserve_inv_raw)
        combined = combined.fillna({'CGST': 0, 'SGST': 0, 'IGST': 0, 'Taxable': 0})
        combined['Party Name'] = combined['Party Name'].fillna('')
        return combined.dropna(how='all')

# --------------------------
# Excel report — Purchase mode (untouched)
# --------------------------
STATUS_COLORS = {
    'Value Mismatch': '#FFEB9C',
    'GSTIN Mismatch': '#FFC7CE',
    'GSTIN Missing': '#E4DFEC',
    'Duplicate Invoice': '#FCE4D6',
    'Missing in 2B': '#F4B6B6',
    'Invoice No Mismatch': '#DDEBF7',
    'Invoice Correction Needed': '#DDEBF7',
    'Date Mismatch': '#FFF2CC',
}
PREV_COLOR = '#FFE699'
STATUS_LIST = [
    'Exact Match', 'Date Mismatch', 'Invoice No Mismatch', 'Value Mismatch',
    'GSTIN Mismatch', 'GSTIN Missing', 'Duplicate Invoice', 'Missing in 2B'
]

def to_excel_download(matched, missing, extra, tol=2.0, period_start=None, date_tol=3, cdnr=None):
    # ... (UNTOUCHED — identical to original) ...
    output = BytesIO()
    wb = xlsxwriter.Workbook(output, {'in_memory': True})
    def fmt(**kw):
        d = {'border': 1}
        d.update(kw)
        return wb.add_format(d)
    hdr = wb.add_format({'bold': True, 'bg_color': '#1E3A5F', 'font_color': 'white', 'border': 1, 'align': 'center', 'valign': 'vcenter', 'text_wrap': True})
    txt, money, datef = fmt(), fmt(num_format='#,##0.00'), fmt(num_format='dd-mm-yyyy', align='left')
    tot_t, tot_m = fmt(bold=True, bg_color='#D9E1F2'), fmt(bold=True, bg_color='#D9E1F2', num_format='#,##0.00')
    pct = fmt(num_format='0.0%')
    title = wb.add_format({'bold': True, 'font_size': 16, 'font_color': '#1E3A5F'})
    sec = wb.add_format({'bold': True, 'font_size': 12, 'font_color': '#1E3A5F'})
    inp = wb.add_format({'bold': True, 'font_color': '#0000FF', 'bg_color': '#FFFF00', 'border': 1, 'num_format': '0.00'})
    inp_i = wb.add_format({'bold': True, 'font_color': '#0000FF', 'bg_color': '#FFFF00', 'border': 1, 'num_format': '0'})
    note = wb.add_format({'italic': True, 'font_color': '#666666'})
    ws_r = wb.add_worksheet('Result')
    ws_m = wb.add_worksheet('Matched Invoices')
    ws_x = wb.add_worksheet('Missing in 2B')
    ws_e = wb.add_worksheet('Extra in 2B')
    ws_c = wb.add_worksheet('CDNR (2B)')
    def put_date(ws, r, c, s):
        dt = pd.to_datetime(s, dayfirst=True, errors='coerce') if s else pd.NaT
        if pd.notna(dt):
            ws.write_datetime(r, c, dt.to_pydatetime(), datef)
        else:
            ws.write_blank(r, c, None, txt)
    TOL = 'Result!$C$3'
    DTOL = 'Result!$C$2'
    m_cols = ['Invoice Date (Books)', 'Invoice Date (2B)', 'Status', 'Match Type', 'GSTIN (Books)', 'GSTIN (2B)', 'Party Name', 'Invoice No (Books)', 'Invoice No (2B)', 'Taxable (Books)', 'Taxable (2B)', 'Taxable Diff', 'IGST (Books)', 'IGST (2B)', 'CGST (Books)', 'CGST (2B)', 'SGST (Books)', 'SGST (2B)', 'Total Tax (Books)', 'Total Tax (2B)', 'Tax Diff', 'ITC Matched IGST', 'ITC Matched CGST', 'ITC Matched SGST', 'ITC Matched Total', 'ITC Not Matched', 'Difference Summary', 'Fuzzy Score']
    for c, h in enumerate(m_cols):
        ws_m.write(0, c, h, hdr)
    recs = matched.to_dict('records') if not matched.empty else []
    n_m = len(recs)
    text_cols = {3: 'Match Type', 4: 'GSTIN (Books)', 5: 'GSTIN (2B)', 6: 'Party Name', 7: 'Invoice No (Books)', 8: 'Invoice No (2B)'}
    num_cols = {9: 'Taxable (Books)', 10: 'Taxable (2B)', 12: 'IGST (Books)', 13: 'IGST (2B)', 14: 'CGST (Books)', 15: 'CGST (2B)', 16: 'SGST (Books)', 17: 'SGST (2B)'}
    for i, rec in enumerate(recs):
        r, x = i + 1, i + 2
        put_date(ws_m, r, 0, rec['Invoice Date (Books)'])
        put_date(ws_m, r, 1, rec['Invoice Date (2B)'])
        for c, k in text_cols.items():
            ws_m.write_string(r, c, str(rec[k]), txt)
        for c, k in num_cols.items():
            ws_m.write_number(r, c, float(rec[k]), money)
        ws_m.write_number(r, 27, float(rec['Fuzzy Score']), txt)
        ws_m.write_formula(r, 11, f'=J{x}-K{x}', money)
        ws_m.write_formula(r, 18, f'=M{x}+O{x}+Q{x}', money)
        ws_m.write_formula(r, 19, f'=N{x}+P{x}+R{x}', money)
        ws_m.write_formula(r, 20, f'=S{x}-T{x}', money)
        status_f = (
            f'=IF(LEFT(D{x},9)="Duplicate","Duplicate Invoice",'
            f'IF(TRIM(E{x})="","GSTIN Missing",'
            f'IF(AND(TRIM(F{x})<>"",UPPER(TRIM(E{x}))<>UPPER(TRIM(F{x}))),"GSTIN Mismatch",'
            f'IF(OR(ABS(L{x})>{TOL},ABS(U{x})>{TOL}),"Value Mismatch",'
            f'IF(AND(TRIM(I{x})<>"",OR(TRIM(H{x})="",UPPER(TRIM(H{x}))<>UPPER(TRIM(I{x})))),"Invoice No Mismatch",'
            f'IF(AND(ISNUMBER(A{x}),ISNUMBER(B{x}),ABS(A{x}-B{x})>{DTOL}),"Date Mismatch","Exact Match"))))))'
        )
        ws_m.write_formula(r, 2, status_f, txt)
        blocked = (f'OR(C{x}="Duplicate Invoice",C{x}="GSTIN Missing",C{x}="GSTIN Mismatch",C{x}="Missing in 2B")')
        for col, (b, t) in zip((21, 22, 23), (('M', 'N'), ('O', 'P'), ('Q', 'R'))):
            ws_m.write_formula(r, col, f'=IF({blocked},0,MIN({b}{x},{t}{x}))', money)
        ws_m.write_formula(r, 24, f'=V{x}+W{x}+X{x}', money)
        ws_m.write_formula(r, 25, f'=S{x}-Y{x}', money)
        reason = (
            f'IF(AND(ABS(L{x}+U{x})<={TOL},ABS(L{x})>{TOL})," | Possible reason: GST booked inside taxable value",'
            f'IF(AND(S{x}=0,T{x}>{TOL})," | Possible reason: Input GST not booked in Books",""))'
        )
        ws_m.write_formula(r, 26, (
            f'=IF(C{x}="Value Mismatch","Taxable: "&TEXT(ABS(L{x}),"0.00")&" ("&IF(L{x}>0,"Books Higher",IF(L{x}<0,"2B Higher","Equal"))&")'
            f' | Tax: "&TEXT(ABS(U{x}),"0.00")&" ("&IF(U{x}>0,"Books Higher",IF(U{x}<0,"2B Higher","Equal"))&")"&{reason},"")'), txt)
    last_m = max(n_m + 1, 2)
    tr = n_m + 1
    ws_m.write(tr, 0, 'TOTAL (filtered rows)', tot_t)
    for c in range(1, 28):
        ws_m.write_blank(tr, c, None, tot_t)
    for c in range(9, 26):
        L = xlsxwriter.utility.xl_col_to_name(c)
        if n_m:
            ws_m.write_formula(tr, c, f'=SUBTOTAL(109,{L}2:{L}{last_m})', tot_m)
        else:
            ws_m.write_number(tr, c, 0, tot_m)
    for st_name, color in STATUS_COLORS.items():
        ws_m.conditional_format(f'A2:AB{last_m}', {'type': 'formula', 'criteria': f'=$C2="{st_name}"', 'format': wb.add_format({'bg_color': color})})
    ws_m.autofilter(0, 0, max(n_m, 1), 27)
    ws_m.freeze_panes(1, 0)
    ws_m.set_column(0, 1, 13); ws_m.set_column(2, 2, 24); ws_m.set_column(3, 3, 24)
    ws_m.set_column(4, 5, 18); ws_m.set_column(6, 6, 28); ws_m.set_column(7, 8, 16)
    ws_m.set_column(9, 25, 14); ws_m.set_column(26, 26, 60); ws_m.set_column(27, 27, 10)
    def write_list(ws, df, red, status=False, remark=False):
        heads = ['Invoice Date', 'GSTIN', 'Party Name', 'Invoice No', 'Taxable', 'IGST', 'CGST', 'SGST', 'Total Tax']
        for c, h in enumerate(heads):
            ws.write(0, c, h, hdr)
        rr = df.to_dict('records')
        for i, rec in enumerate(rr):
            r, x = i + 1, i + 2
            put_date(ws, r, 0, rec['Invoice Date'])
            for c, k in ((1, 'GSTIN'), (2, 'Party Name'), (3, 'Invoice No')):
                ws.write_string(r, c, str(rec[k]), txt)
            for c, k in ((4, 'Taxable'), (5, 'IGST'), (6, 'CGST'), (7, 'SGST')):
                ws.write_number(r, c, float(rec[k]), money)
            ws.write_formula(r, 8, f'=F{x}+G{x}+H{x}', money)
            if status:
                ws.write_formula(r, 9, f'=IF(AND(ISNUMBER(A{x}),ISNUMBER(Result!$C$4),A{x}<Result!$C$4),"Previous Period","Extra in 2B")', txt)
            if remark:
                ws.write_string(r, 10, str(rec.get('Remark', '')), txt)
        last = max(len(rr) + 1, 2)
        ws.write(len(rr) + 1, 0, 'TOTAL (filtered rows)', tot_t)
        for c in range(1, 4):
            ws.write_blank(len(rr) + 1, c, None, tot_t)
        if status:
            ws.write_blank(len(rr) + 1, 9, None, tot_t)
            ws.write(0, 9, 'Status', hdr)
            ws.conditional_format(f'A2:J{last}', {'type': 'formula', 'criteria': '=$J2="Previous Period"', 'format': wb.add_format({'bg_color': PREV_COLOR})})
            ws.set_column(9, 9, 16)
        if remark:
            ws.write_blank(len(rr) + 1, 10, None, tot_t)
            ws.write(0, 10, 'Remark', hdr)
            ws.set_column(10, 10, 70)
        for c in range(4, 9):
            L = xlsxwriter.utility.xl_col_to_name(c)
            if rr:
                ws.write_formula(len(rr) + 1, c, f'=SUBTOTAL(109,{L}2:{L}{last})', tot_m)
            else:
                ws.write_number(len(rr) + 1, c, 0, tot_m)
        if red:
            ws.conditional_format(f'A2:I{last}', {'type': 'formula', 'criteria': '=$D2<>""', 'format': wb.add_format({'bg_color': '#FFC7CE'})})
        ws.autofilter(0, 0, max(len(rr), 1), 10 if remark else (9 if status else 8))
        ws.freeze_panes(1, 0)
        ws.set_column(0, 1, 18); ws.set_column(2, 2, 28); ws.set_column(3, 3, 18); ws.set_column(4, 8, 14)
        return last
    last_x = write_list(ws_x, missing, True)
    last_e = write_list(ws_e, extra, False, status=True, remark=True)
    c_heads = ['Note Date', 'GSTIN', 'Party Name', 'Note No', 'Note Type', 'Taxable', 'IGST', 'CGST', 'SGST', 'Total Tax', 'ITC Effect']
    for c, h in enumerate(c_heads):
        ws_c.write(0, c, h, hdr)
    cr_ = cdnr.to_dict('records') if cdnr is not None and not cdnr.empty else []
    for i, rec in enumerate(cr_):
        r, x = i + 1, i + 2
        put_date(ws_c, r, 0, rec['Note Date'])
        for c, k in ((1, 'GSTIN'), (2, 'Party Name'), (3, 'Note No'), (4, 'Note Type')):
            ws_c.write_string(r, c, str(rec[k]), txt)
        for c, k in ((5, 'Taxable'), (6, 'IGST'), (7, 'CGST'), (8, 'SGST')):
            ws_c.write_number(r, c, float(rec[k]), money)
        ws_c.write_formula(r, 9, f'=G{x}+H{x}+I{x}', money)
        ws_c.write_formula(r, 10, f'=IF(E{x}="Credit Note","Reduce ITC",IF(E{x}="Debit Note","Increase ITC",""))', txt)
    last_c = max(len(cr_) + 1, 2)
    ws_c.write(len(cr_) + 1, 0, 'TOTAL (filtered rows)', tot_t)
    for c in (1, 2, 3, 4, 10):
        ws_c.write_blank(len(cr_) + 1, c, None, tot_t)
    for c in range(5, 10):
        L = xlsxwriter.utility.xl_col_to_name(c)
        if cr_:
            ws_c.write_formula(len(cr_) + 1, c, f'=SUBTOTAL(109,{L}2:{L}{last_c})', tot_m)
        else:
            ws_c.write_number(len(cr_) + 1, c, 0, tot_m)
    ws_c.conditional_format(f'A2:K{last_c}', {'type': 'formula', 'criteria': '=$E2="Credit Note"', 'format': wb.add_format({'bg_color': '#FCE4D6'})})
    ws_c.autofilter(0, 0, max(len(cr_), 1), 10)
    ws_c.freeze_panes(1, 0)
    ws_c.set_column(0, 1, 18); ws_c.set_column(2, 2, 34); ws_c.set_column(3, 3, 20); ws_c.set_column(4, 4, 14)
    ws_c.set_column(5, 9, 14); ws_c.set_column(10, 10, 14)
    MS, MI, EX, CD = "'Matched Invoices'", "'Missing in 2B'", "'Extra in 2B'", "'CDNR (2B)'"
    rm = lambda c: f"{MS}!${c}$2:${c}${last_m}"
    rx = lambda c: f"{MI}!${c}$2:${c}${last_x}"
    re_ = lambda c: f"{EX}!${c}$2:${c}${last_e}"
    rc = lambda c: f"{CD}!${c}$2:${c}${last_c}"
    cd_col = {'B': 'G', 'C': 'H', 'D': 'I'}
    ws_r.write('A1', 'Jarvis Ultra - Reconciliation Result (ITC)', title)
    ws_r.write('A2', 'Date Tolerance (Days) - 0 = STRICT (1 day diff = Date Mismatch)', txt)
    ws_r.write_blank('B2', None, txt)
    ws_r.write_number('C2', int(date_tol) if date_tol is not None else 0, inp_i)
    ws_r.write('D2', 'Invoice dates differing by more than this many days are marked "Date Mismatch". 0 = Strict (no tolerance). For OFF, tick Ignore Date in sidebar.', note)
    ws_r.write('A3', 'Amount Tolerance (Rs) - editable', txt)
    ws_r.write_blank('B3', None, txt)
    ws_r.write_number('C3', float(tol), inp)
    ws_r.write('D3', 'Changing this value automatically updates Status and ITC across all sheets.', note)
    ws_r.write('A4', 'Previous Period check - Period Start Date (blank = OFF)', txt)
    ws_r.write_blank('B4', None, txt)
    inp_d = wb.add_format({'bold': True, 'font_color': '#0000FF', 'bg_color': '#FFFF00', 'border': 1, 'num_format': 'dd-mm-yyyy'})
    if period_start is not None:
        ws_r.write_datetime('C4', pd.Timestamp(period_start).to_pydatetime(), inp_d)
    else:
        ws_r.write_blank('C4', None, inp_d)
    ws_r.write('D4', 'Unmatched GSTR-2B invoices dated before this date are shown as "Previous Period".', note)
    ws_r.write('A5', 'ITC Summary', sec)
    for c, h in enumerate(['Particulars', 'IGST', 'CGST', 'SGST', 'Total']):
        ws_r.write(5, c, h, hdr)
    heads = [('B', 'M', 'N', 'F', 'V'), ('C', 'O', 'P', 'G', 'W'), ('D', 'Q', 'R', 'H', 'X')]
    labels = {7: 'ITC as per Books (Purchase Register)', 8: 'ITC as per GSTR-2B (invoices)', 9: 'ITC MATCHED (eligible)', 10: 'Books ITC not matched', 11: '2B ITC not matched', 12: 'Match % (of Books ITC)', 13: 'Match % (of GSTR-2B ITC)', 14: 'of which: Previous Period ITC in 2B (unmatched)', 15: 'Credit Notes in GSTR-2B (CDNR) - reduce ITC', 16: 'Debit Notes in GSTR-2B (CDNR) - increase ITC', 17: 'Net ITC as per GSTR-2B after Credit/Debit Notes'}
    for rowno, lab in labels.items():
        ws_r.write(rowno - 1, 0, lab, tot_t if rowno in (9, 17) else txt)
    for col, bk, tb, ms_col, itc_col in heads:
        ws_r.write_formula(f'{col}7', f'=SUM({rm(bk)})+SUM({rx(ms_col)})', money)
        ws_r.write_formula(f'{col}8', f'=SUM({rm(tb)})+SUM({re_(ms_col)})', money)
        ws_r.write_formula(f'{col}9', f'=SUM({rm(itc_col)})', tot_m)
        ws_r.write_formula(f'{col}10', f'={col}7-{col}9', money)
        ws_r.write_formula(f'{col}11', f'={col}8-{col}9', money)
        ws_r.write_formula(f'{col}12', f'=IF({col}7=0,0,{col}9/{col}7)', pct)
        ws_r.write_formula(f'{col}13', f'=IF({col}8=0,0,{col}9/{col}8)', pct)
        ws_r.write_formula(f'{col}14', f'=SUMIF({re_("J")},"Previous Period",{re_(ms_col)})', money)
        cc = cd_col[col]
        ws_r.write_formula(f'{col}15', f'=SUMIF({rc("E")},"Credit Note",{rc(cc)})', money)
        ws_r.write_formula(f'{col}16', f'=SUMIF({rc("E")},"Debit Note",{rc(cc)})', money)
        ws_r.write_formula(f'{col}17', f'={col}8-{col}15+{col}16', tot_m)
    for rowno in (7, 8, 10, 11, 15, 16):
        ws_r.write_formula(f'E{rowno}', f'=SUM(B{rowno}:D{rowno})', money)
    ws_r.write_formula('E9', '=SUM(B9:D9)', tot_m)
    ws_r.write_formula('E12', '=IF(E7=0,0,E9/E7)', pct)
    ws_r.write_formula('E13', '=IF(E8=0,0,E9/E8)', pct)
    ws_r.write_formula('E14', '=SUM(B14:D14)', money)
    ws_r.write_formula('E17', '=SUM(B17:D17)', tot_m)
    OFF = 3
    first = 18 + OFF
    ws_r.write(f'A{first - 2}', 'Status-wise Summary', sec)
    for c, h in enumerate(['Category', 'Invoices', 'Books Tax', '2B Tax', 'ITC Matched', 'Books ITC Not Matched']):
        ws_r.write(first - 2, c, h, hdr)
    cats = STATUS_LIST + ['Previous Period', 'Extra in GSTR-2B']
    for i, cat in enumerate(cats):
        x = first + i
        ws_r.write(x - 1, 0, cat, txt)
        if cat in ('Extra in GSTR-2B', 'Previous Period'):
            key = 'Previous Period' if cat == 'Previous Period' else 'Extra in 2B'
            ws_r.write_formula(f'B{x}', f'=COUNTIF({re_("J")},"{key}")', txt)
            ws_r.write_number(f'C{x}', 0, money)
            ws_r.write_formula(f'D{x}', f'=SUMIF({re_("J")},"{key}",{re_("I")})', money)
            ws_r.write_number(f'E{x}', 0, money)
            ws_r.write_number(f'F{x}', 0, money)
            continue
        cnt = f'COUNTIF({rm("C")},$A{x})'
        bt = f'SUMIF({rm("C")},$A{x},{rm("S")})'
        if cat == 'Missing in 2B':
            cnt += f'+COUNTA({rx("D")})'
            bt += f'+SUM({rx("I")})'
        ws_r.write_formula(f'B{x}', '=' + cnt, txt)
        ws_r.write_formula(f'C{x}', '=' + bt, money)
        ws_r.write_formula(f'D{x}', f'=SUMIF({rm("C")},$A{x},{rm("T")})', money)
        ws_r.write_formula(f'E{x}', f'=SUMIF({rm("C")},$A{x},{rm("Y")})', money)
        nm = f'SUMIF({rm("C")},$A{x},{rm("Z")})'
        if cat == 'Missing in 2B':
            nm += f'+SUM({rx("I")})'
        ws_r.write_formula(f'F{x}', '=' + nm, money)
    tot = first + len(cats)
    ws_r.write(tot - 1, 0, 'Total', tot_t)
    ws_r.write_formula(f'B{tot}', f'=SUM(B{first}:B{tot-1})', tot_t)
    for L in 'CDEF':
        ws_r.write_formula(f'{L}{tot}', f'=SUM({L}{first}:{L}{tot-1})', tot_m)
    ws_r.write(tot, 0, 'Total Invoices (Books side)', txt)
    ws_r.write_formula(f'B{tot+1}', f'=B{tot}-B{tot-1}-B{tot-2}', txt)
    ws_r.write(tot + 2, 0, 'Check: Books tax (status table) - Books ITC above (must be 0)', note)
    ws_r.write_formula(f'C{tot+3}', f'=ROUND(C{tot}-E7,2)', money)
    ws_r.set_column(0, 0, 52); ws_r.set_column(1, 5, 18)
    wb.close()
    output.seek(0)
    return output

def to_excel_books_2b(matched, missing_in_2b, missing_in_books, tol, date_tol, ignore_date):
    """FIX: NaN-safe ITC matched; index-safe column access; robust empty handling."""
    out = BytesIO()
    wb = xlsxwriter.Workbook(out, {'in_memory': True})
    def fmt(**kw):
        d = {'border': 1}
        d.update(kw)
        return wb.add_format(d)
    hdr = wb.add_format({'bold': True, 'bg_color': '#1E3A5F', 'font_color': 'white', 'border': 1, 'align': 'center', 'valign': 'vcenter', 'text_wrap': True})
    txt, money = fmt(), fmt(num_format='#,##0.00')
    datef = fmt(num_format='dd-mm-yyyy', align='left')
    tot_t = fmt(bold=True, bg_color='#D9E1F2')
    tot_m = fmt(bold=True, bg_color='#D9E1F2', num_format='#,##0.00')
    title = wb.add_format({'bold': True, 'font_size': 16, 'font_color': '#1E3A5F'})
    sec = wb.add_format({'bold': True, 'font_size': 12, 'font_color': '#1E3A5F'})
    ws_s = wb.add_worksheet('Summary')
    ws_m = wb.add_worksheet('Matched')
    ws_u2 = wb.add_worksheet('Missing in 2B')
    ws_ub = wb.add_worksheet('Missing in Books')

    def put_date(ws, r, c, s):
        dt = pd.to_datetime(s, dayfirst=True, errors='coerce') if s else pd.NaT
        if pd.notna(dt):
            ws.write_datetime(r, c, dt.to_pydatetime(), datef)
        else:
            ws.write_blank(r, c, None, txt)

    cols = ['Status', 'GSTIN (2B)', 'GSTIN (Books)', 'Party Name', 'Invoice No (2B)', 'Invoice No (Books)', 'Invoice Date (2B)', 'Invoice Date (Books)', 'Taxable (2B)', 'Taxable (Books)', 'IGST (2B)', 'CGST (2B)', 'SGST (2B)', 'IGST (Books)', 'CGST (Books)', 'SGST (Books)', 'Total Tax (2B)', 'Total Tax (Books)', 'Tax Diff', 'Fuzzy Score', 'Warning']
    for c, h in enumerate(cols):
        ws_m.write(0, c, h, hdr)
    recs = matched.to_dict('records') if not matched.empty else []
    for i, rec in enumerate(recs):
        r = i + 1
        ws_m.write_string(r, 0, str(rec.get('Status', '')), txt)
        ws_m.write_string(r, 1, str(rec.get('GSTIN (2B)', rec.get('GSTIN', ''))), txt)
        ws_m.write_string(r, 2, str(rec.get('GSTIN (Books)', rec.get('GSTIN', ''))), txt)
        ws_m.write_string(r, 3, str(rec.get('Party Name', '')), txt)
        ws_m.write_string(r, 4, str(rec.get('Invoice No (2B)', '')), txt)
        inv_b_val = rec.get('Invoice No (Books)', 'nan')
        ws_m.write_string(r, 5, _preserve_inv_raw(inv_b_val), txt)
        put_date(ws_m, r, 6, rec.get('Invoice Date (2B)', ''))
        put_date(ws_m, r, 7, rec.get('Invoice Date (Books)', ''))
        for c, k in ((8, 'Taxable (2B)'), (9, 'Taxable (Books)'),
                     (10, 'IGST (2B)'), (11, 'CGST (2B)'), (12, 'SGST (2B)'),
                     (13, 'IGST (Books)'), (14, 'CGST (Books)'), (15, 'SGST (Books)'),
                     (16, 'Total Tax (2B)'), (17, 'Total Tax (Books)'), (18, 'Tax Diff')):
            val = rec.get(k, 0)
            if val is None or (isinstance(val, float) and pd.isna(val)):
                val = 0
            ws_m.write_number(r, c, float(val), money)
        ws_m.write_number(r, 19, float(rec.get('Fuzzy Score', 0) or 0), txt)
        ws_m.write_string(r, 20, str(rec.get('Warning', '')), txt)
    last_m = max(len(recs) + 1, 2)
    for c, h in enumerate(cols):
        if h in ('Taxable (2B)', 'Taxable (Books)', 'IGST (2B)', 'CGST (2B)', 'SGST (2B)', 'IGST (Books)', 'CGST (Books)', 'SGST (Books)', 'Total Tax (2B)', 'Total Tax (Books)', 'Tax Diff'):
            ws_m.set_column(c, c, 14)
        elif h == 'Party Name':
            ws_m.set_column(c, c, 28)
        elif h == 'Warning':
            ws_m.set_column(c, c, 55)
        else:
            ws_m.set_column(c, c, 18)
    ws_m.freeze_panes(1, 0)
    ws_m.autofilter(0, 0, max(len(recs), 1), len(cols) - 1)
    status_colors = {
        'Exact Match': '#C6EFCE',
        'Value Mismatch': '#FFEB9C',
        'GSTIN Mismatch': '#FFC7CE',
        'Invoice No Mismatch': '#DDEBF7',
        'Date Mismatch': '#FFF2CC',
        'Duplicate Invoice': '#FCE4D6',
    }
    for st, colr in status_colors.items():
        ws_m.conditional_format(f'A2:A{last_m}', {'type': 'formula', 'criteria': f'=$A2="{st}"', 'format': wb.add_format({'bg_color': colr})})

    def write_missing(ws, df, red):
        heads = ['Invoice Date', 'GSTIN', 'Party Name', 'Invoice No', 'Taxable', 'IGST', 'CGST', 'SGST', 'Total Tax']
        for c, h in enumerate(heads):
            ws.write(0, c, h, hdr)
        rr = df.to_dict('records') if df is not None and not df.empty else []
        for i, rec in enumerate(rr):
            r = i + 1
            put_date(ws, r, 0, rec.get('Invoice Date', ''))
            ws.write_string(r, 1, str(rec.get('GSTIN', '')), txt)
            ws.write_string(r, 2, str(rec.get('Party Name', '')), txt)
            ws.write_string(r, 3, _preserve_inv_raw(rec.get('Invoice No', 'nan')), txt)
            for c, k in ((4, 'Taxable'), (5, 'IGST'), (6, 'CGST'), (7, 'SGST'), (8, 'Total Tax')):
                val = rec.get(k, 0)
                if val is None or (isinstance(val, float) and pd.isna(val)):
                    val = 0
                ws.write_number(r, c, float(val), money)
        last = max(len(rr) + 1, 2)
        if rr:
            ws.write_formula(len(rr) + 1, 8, f'=SUBTOTAL(109,I2:I{last})', tot_m)
            for c in range(4, 8):
                L = xlsxwriter.utility.xl_col_to_name(c)
                ws.write_formula(len(rr) + 1, c, f'=SUBTOTAL(109,{L}2:{L}{last})', tot_m)
        else:
            for c in range(4, 9):
                ws.write_number(len(rr) + 1, c, 0, tot_m)
        ws.write(len(rr) + 1, 0, 'TOTAL', tot_t)
        for c in range(1, 8):
            ws.write_blank(len(rr) + 1, c, None, tot_t)
        if red:
            ws.conditional_format(f'A2:I{last}', {'type': 'formula', 'criteria': '=$D2<>""', 'format': wb.add_format({'bg_color': '#FFC7CE'})})
        ws.freeze_panes(1, 0)
        ws.autofilter(0, 0, max(len(rr), 1), 8)
        ws.set_column(0, 0, 14); ws.set_column(1, 1, 18); ws.set_column(2, 2, 28); ws.set_column(3, 3, 18); ws.set_column(4, 8, 14)

    write_missing(ws_u2, missing_in_2b, True)
    write_missing(ws_ub, missing_in_books, True)

    # FIX: NaN-safe ITC sum in Summary
    if not matched.empty:
        itc_matched = float(
            np.minimum(matched['IGST (Books)'].fillna(0), matched['IGST (2B)'].fillna(0)).sum() +
            np.minimum(matched['CGST (Books)'].fillna(0), matched['CGST (2B)'].fillna(0)).sum() +
            np.minimum(matched['SGST (Books)'].fillna(0), matched['SGST (2B)'].fillna(0)).sum()
        )
        total_2b = float(matched['Total Tax (2B)'].fillna(0).sum())
        total_books = float(matched['Total Tax (Books)'].fillna(0).sum())
    else:
        itc_matched = 0.0
        total_2b = 0.0
        total_books = 0.0

    ws_s.write('A1', 'Jarvis Ultra - Input Reconciliation (Books vs GSTR-2B)', title)
    rows = [
        ('SETTINGS', None),
        ('Amount Tolerance (Rs)', float(tol)),
        ('Date Tolerance (days)', 0 if ignore_date else int(date_tol)),
        ('Ignore Date', 'Yes' if ignore_date else 'No'),
        ('', None),
        ('COUNTS', None),
        ('Matched invoices', len(matched)),
        ('  Exact Match', int((matched['Status'] == 'Exact Match').sum()) if not matched.empty else 0),
        ('  Value Mismatch', int((matched['Status'] == 'Value Mismatch').sum()) if not matched.empty else 0),
        ('  GSTIN Mismatch', int((matched['Status'] == 'GSTIN Mismatch').sum()) if not matched.empty else 0),
        ('  Invoice No Mismatch', int((matched['Status'] == 'Invoice No Mismatch').sum()) if not matched.empty else 0),
        ('  Date Mismatch', int((matched['Status'] == 'Date Mismatch').sum()) if not matched.empty else 0),
        ('  Duplicate Invoice', int((matched['Status'] == 'Duplicate Invoice').sum()) if not matched.empty else 0),
        ('Missing in 2B (In Books, not in GSTR-2B)', len(missing_in_2b)),
        ('Missing in Books (In GSTR-2B, not in Books)', len(missing_in_books)),
        ('', None),
        ('ITC', None),
        ('Total Tax (2B) - matched', total_2b),
        ('Total Tax (Books) - matched', total_books),
        ('ITC Matched (min per head)', itc_matched),
    ]
    for i, (lab, val) in enumerate(rows):
        r = 2 + i
        if val is None:
            ws_s.write(r, 0, lab, sec)
            ws_s.write_blank(r, 1, None, sec)
        elif isinstance(val, (int, float)):
            ws_s.write(r, 0, lab, txt)
            ws_s.write_number(r, 1, val, money if isinstance(val, float) else txt)
        else:
            ws_s.write(r, 0, lab, txt)
            ws_s.write(r, 1, val, txt)
    ws_s.set_column(0, 0, 48); ws_s.set_column(1, 1, 18)
    wb.close()
    out.seek(0)
    return out

# --------------------------
# GSTR-2B JSON parser
# --------------------------
def try_parse_gstr2b_json(file):
    try:
        data = json.load(file)
        docdata = None
        if 'data' in data:
            if 'docdata' in data['data']:
                docdata = data['data']['docdata']
            elif 'b2b' in data['data']:
                docdata = {'b2b': data['data']['b2b']}
        if not docdata:
            return None
        rows = []
        for supplier in docdata.get('b2b', []):
            gstin = supplier.get('ctin', '')
            name = supplier.get('trdnm', '') or supplier.get('cname', '')
            for inv in supplier.get('inv', []):
                itms = inv.get('itms', []) or []
                def amt(k_main, k_alt):
                    if inv.get(k_main) is not None:
                        return inv.get(k_main)
                    if inv.get(k_alt) is not None:
                        return inv.get(k_alt)
                    return sum((i.get('itm_det', i) or {}).get(k_main, 0) or (i.get('itm_det', i) or {}).get(k_alt, 0) or 0 for i in itms)
                taxable = inv.get('txval')
                if taxable is None:
                    taxable = sum((i.get('itm_det', i) or {}).get('txval', 0) or 0 for i in itms) or inv.get('val', 0)
                rows.append({
                    'GSTIN of Supplier': gstin,
                    'Party Name': name,
                    'Invoice Number': inv.get('inum', ''),
                    'Invoice Date': inv.get('dt', ''),
                    'Taxable Value': taxable,
                    'IGST': amt('igst', 'iamt'),
                    'CGST': amt('cgst', 'camt'),
                    'SGST': amt('sgst', 'samt'),
                })
        if rows:
            return pd.DataFrame(rows)
    except Exception as e:
        st.warning(f"JSON parse issue: {e}")
    return None

def parse_cdnr_json(file):
    try:
        data = json.load(file)
        d = data.get('data', {}) or {}
        docdata = d.get('docdata', d)
        rows = []
        for sup in docdata.get('cdnr', []) or []:
            for nt in sup.get('nt', []) or []:
                itms = nt.get('itms', []) or []
                def s(k):
                    v = nt.get(k)
                    if v is not None:
                        return v
                    return sum(((i.get('itm_det', i) or {}).get(k, 0) or 0) for i in itms)
                rows.append({
                    'GSTIN of supplier': sup.get('ctin', ''),
                    'Trade/Legal name': sup.get('trdnm', ''),
                    'Note number': nt.get('ntnum', ''),
                    'Note type': {'C': 'Credit Note', 'D': 'Debit Note'}.get(str(nt.get('ntty', '')).upper(), str(nt.get('ntty', ''))),
                    'Note date': nt.get('dt', ''),
                    'Taxable Value (₹)': s('txval'),
                    'Integrated Tax(₹)': s('igst'),
                    'Central Tax(₹)': s('cgst'),
                    'State/UT Tax(₹)': s('sgst'),
                })
        return pd.DataFrame(rows) if rows else None
    except Exception as e:
        st.warning(f"CDNR JSON parse issue: {e}")
        return None

# --------------------------
# Sales mode (untouched)
# --------------------------
MODE_PURCHASE = "🧾 Purchase Register vs GSTR-2B"
MODE_SALES = "📤 Sales Register vs GSTR-1 B2B (Portal)"
MODE_BOOKS = "🔍 Input Reconciliation (Books vs GSTR-2B)"
SALES_FOUND = ('Exact Match', 'Date Mismatch', 'Invoice Correction Needed', 'Value Mismatch', 'GSTIN Mismatch')
SALES_M_COLS = [
    'Status', 'Match Type', 'Invoice Date (Sales Register)', 'Invoice Date (Portal)',
    'GSTIN (Sales Register)', 'GSTIN (Portal)', 'Party Name',
    'Invoice No (Sales Register)', 'Invoice No (Portal)',
    'Taxable (Sales Register)', 'Taxable (Portal)', 'Taxable Diff',
    'IGST (Sales Register)', 'IGST (Portal)', 'IGST Diff',
    'CGST (Sales Register)', 'CGST (Portal)', 'CGST Diff',
    'SGST (Sales Register)', 'SGST (Portal)', 'SGST Diff',
    'Total Tax (Sales Register)', 'Total Tax (Portal)', 'Tax Diff', 'Fuzzy Score'
]

def aggregate_invoices(df):
    if df.empty:
        return df
    agg = {'party_name': 'first', 'invoice_no_match': 'first', 'invoice_no_raw': 'first', 'parsed_date': 'first', 'invoice_date': 'first', 'orig_idx': 'first', 'taxable': 'sum', 'igst': 'sum', 'cgst': 'sum', 'sgst': 'sum', 'total_tax': 'sum'}
    out = df.groupby(['gstin', 'invoice_no'], sort=False, as_index=False).agg(agg)
    for c in ['taxable', 'igst', 'cgst', 'sgst', 'total_tax']:
        out[c] = out[c].round(2)
    return out.reset_index(drop=True)

def sales_counts(matched, not_in_portal, not_in_books, skipped):
    vc = matched['Status'].value_counts() if not matched.empty else {}
    g = lambda s: int(vc.get(s, 0))
    found = sum(g(s) for s in SALES_FOUND)
    return {
        'sr_total': (len(matched) if not matched.empty else 0) + len(not_in_portal),
        'found': found,
        'exact': g('Exact Match'),
        'diff': found - g('Exact Match'),
        'date': g('Date Mismatch'),
        'value': g('Value Mismatch'),
        'corr': g('Invoice Correction Needed'),
        'gstin': g('GSTIN Mismatch'),
        'dup': g('Duplicate Invoice'),
        'not_in_portal': len(not_in_portal),
        'pt_total': found + len(not_in_books),
        'not_in_books': len(not_in_books),
        'skipped': int(skipped),
    }

def sales_view(matched, not_in_portal, not_in_books):
    if matched.empty:
        m = pd.DataFrame(columns=SALES_M_COLS)
    else:
        m = matched.copy()
        for h in ('IGST', 'CGST', 'SGST'):
            m[f'{h} Diff'] = (m[f'{h} (Books)'] - m[f'{h} (2B)']).round(2)
        m = m.rename(columns=lambda c: c.replace('(Books)', '(Sales Register)').replace('(2B)', '(Portal)'))
        m = m[SALES_M_COLS]
    return m, not_in_portal.reset_index(drop=True), not_in_books.drop(columns=['Status'], errors='ignore').reset_index(drop=True)

def to_excel_sales(m, nip, nib, c):
    out = BytesIO()
    with pd.ExcelWriter(out, engine='xlsxwriter') as writer:
        wb = writer.book
        hdr = wb.add_format({'bold': True, 'bg_color': '#1E3A5F', 'font_color': 'white', 'border': 1, 'align': 'center', 'valign': 'vcenter', 'text_wrap': True})
        money = wb.add_format({'num_format': '#,##0.00'})
        title = wb.add_format({'bold': True, 'font_size': 16, 'font_color': '#1E3A5F'})
        sec = wb.add_format({'bold': True, 'bg_color': '#D9E1F2', 'border': 1})
        cell = wb.add_format({'border': 1})
        num = wb.add_format({'border': 1, 'bold': True, 'align': 'right'})
        ws_s = wb.add_worksheet('Summary')
        writer.sheets['Summary'] = ws_s
        ws_s.write('A1', 'Jarvis Ultra - Sales Register vs GSTR-1 B2B (Portal)', title)
        rows = [
            ('SALES REGISTER (B2B invoices with GSTIN)', None),
            ('Total invoices', c['sr_total']),
            ('Matched (found on portal)', c['found']),
            ('  Exact Match (all values same)', c['exact']),
            ('  Matched with differences', c['diff']),
            ('  Date Mismatch', c['date']),
            ('  Value Mismatch', c['value']),
            ('  Invoice Correction Needed', c['corr']),
            ('  GSTIN Mismatch', c['gstin']),
            ('Duplicate invoices in Sales Register', c['dup']),
            ('Not in Portal (in Sales Register, not on portal)', c['not_in_portal']),
            ('PORTAL (GSTR-1 B2B)', None),
            ('Total invoices', c['pt_total']),
            ('Matched with Sales Register', c['found']),
            ('Not in Books (on portal, not in Sales Register)', c['not_in_books']),
            ('OTHER', None),
            ('Sales Register rows skipped (no GSTIN - B2C / unregistered)', c['skipped']),
        ]
        for i, (lab, val) in enumerate(rows):
            r = 2 + i
            if val is None:
                ws_s.write(r, 0, lab, sec)
                ws_s.write_blank(r, 1, None, sec)
            else:
                ws_s.write(r, 0, lab, cell)
                ws_s.write_number(r, 1, val, num)
        ws_s.set_column(0, 0, 62); ws_s.set_column(1, 1, 14)
        for name, df in (('Matched Invoices', m), ('Not in Portal', nip), ('Not in Books', nib)):
            df.to_excel(writer, sheet_name=name, index=False)
            ws = writer.sheets[name]
            for ci, h in enumerate(df.columns):
                ws.write(0, ci, h, hdr)
                if any(k in h for k in ('Taxable', 'IGST', 'CGST', 'SGST', 'Tax')):
                    ws.set_column(ci, ci, 15, money)
                elif h == 'Party Name':
                    ws.set_column(ci, ci, 30)
                elif h == 'Remark':
                    ws.set_column(ci, ci, 70)
                elif h in ('Status', 'Match Type'):
                    ws.set_column(ci, ci, 24)
                else:
                    ws.set_column(ci, ci, 18)
            ws.freeze_panes(1, 0)
            ws.autofilter(0, 0, max(len(df), 1), max(len(df.columns) - 1, 0))
            if name == 'Matched Invoices':
                last = max(len(df) + 1, 2)
                rng = f"A2:{xlsxwriter.utility.xl_col_to_name(len(df.columns) - 1)}{last}"
                for st_name, color in STATUS_COLORS.items():
                    ws.conditional_format(rng, {'type': 'formula', 'criteria': f'=$A2="{st_name}"', 'format': wb.add_format({'bg_color': color})})
    out.seek(0)
    return out

def auto_select(cols, keywords):
    if not cols:
        return None
    low = [str(c).lower().strip() for c in cols]
    inv_like = any(k in ('invoice', 'inv no', 'inum', 'voucher', 'bill no', 'vch no', 'reference')
                   or 'invoice' in k or 'voucher no' in k for k in keywords)
    skip_tokens = ('type', 'category', 'nature', 'particular', 'ledger', 'name', 'status', 'series')
    best = None
    best_score = -1
    for kw in keywords:
        kw_l = kw.lower().strip()
        for i, c in enumerate(low):
            if kw_l not in c:
                continue
            if inv_like and any(tok in c for tok in skip_tokens) and not any(
                x in c for x in ('no', 'num', 'number', 'inum', 'ref')
            ):
                continue
            if c == kw_l:
                score = 1000 + len(kw_l)
            elif c.startswith(kw_l) or c.endswith(kw_l):
                score = 500 + len(kw_l) * 2 - abs(len(c) - len(kw_l))
            else:
                score = 100 + len(kw_l) * 2 - abs(len(c) - len(kw_l))
            if inv_like and any(x in c for x in ('no', 'num', 'number', 'inum')):
                score += 50
            if score > best_score:
                best_score = score
                best = cols[i]
    return best

def pick(label, cols, kws, key, optional=False):
    opts = (['-- None --'] if optional else []) + cols
    guess = auto_select(cols, kws)
    idx = opts.index(guess) if guess in opts else 0
    return st.selectbox(label, opts, index=idx, key=key)

def none_if(v):
    return None if v == '-- None --' else v

def load_table(file, key, label):
    file.seek(0)
    hdr = st.number_input(f"{label}: header row number (1 = first row)", min_value=1, value=1, step=1, key=f"{key}_hdr")
    if file.name.lower().endswith('.csv'):
        df = pd.read_csv(file, header=int(hdr) - 1)
    else:
        xl = pd.ExcelFile(file)
        sheets = xl.sheet_names
        default = next((i for i, s in enumerate(sheets) if 'b2b' in s.lower() and not any(t in s.lower() for t in ('b2ba', 'b2cl', 'b2cs'))), 0)
        sheet = sheets[0] if len(sheets) == 1 else st.selectbox(f"{label}: sheet", sheets, index=default, key=f"{key}_sheet")
        df = xl.parse(sheet, header=int(hdr) - 1)
    df.columns = [str(c).strip() for c in df.columns]
    return df.dropna(how='all')

K_SALES = {
    'gstin': ['gstin/uin', 'gstin', 'ctin'],
    'party': ['receiver name', 'party', 'particulars', 'customer', 'buyer', 'name'],
    'inv': ['invoice number', 'invoice no', 'voucher no', 'vch no', 'bill no', 'inv no', 'inum', 'invoice'],
    'date': ['invoice date', 'date', 'dt'],
    'taxable': ['taxable value', 'taxable', 'assessable'],
    'igst': ['integrated', 'igst', 'iamt'],
    'cgst': ['central', 'cgst', 'camt'],
    'sgst': ['state/ut', 'sgst', 'utgst', 'samt'],
}

def run_sales_matching(sr_raw, pt_raw, maps, combine, tol, fuzzy, gap, dtol):
    no_gstin = maps['sr'].get('gstin') is None
    sr_df = sr_raw.copy()
    sm = dict(maps['sr'])
    if no_gstin:
        sr_df['__gstin__'] = ''
        sm['gstin'] = '__gstin__'
    sr = normalize_df(sr_df, sm)
    pt = normalize_df(pt_raw, maps['pt'])
    sr = sr[sr['invoice_no'] != '']
    pt = pt[(pt['gstin'] != '') & (pt['invoice_no'] != '')]
    real_gstin = {}
    if no_gstin:
        real_gstin = pt.drop_duplicates('invoice_no_raw').set_index('invoice_no_raw')['gstin'].to_dict()
        sr['gstin'] = 'ALL'
        pt['gstin'] = 'ALL'
        skipped = 0
        fuzzy = 100
    else:
        skipped = int((sr['gstin'] == '').sum())
        sr = sr[sr['gstin'] != '']
    if combine:
        sr, pt = aggregate_invoices(sr), aggregate_invoices(pt)
    if sr.empty or pt.empty:
        raise ValueError("No invoices left to match. Check the invoice number column mapping and the header row.")
    matched, nip, nib = reconcile(sr, pt, amount_tolerance=tol, fuzzy_threshold=fuzzy, max_date_gap_days=gap, period_start=None, date_tol=dtol)
    m_v, nip_v, nib_v = sales_view(matched, nip, nib)
    if no_gstin:
        m_v['GSTIN (Portal)'] = m_v['Invoice No (Portal)'].map(real_gstin).fillna('')
        m_v['GSTIN (Sales Register)'] = ''
        nip_v['GSTIN'] = ''
        nib_v['GSTIN'] = nib_v['Invoice No'].map(real_gstin).fillna('')
    counts = sales_counts(matched, nip, nib, skipped)
    counts['no_gstin'] = no_gstin
    return {'m': m_v, 'nip': nip_v, 'nib': nib_v, 'counts': counts}

def render_sales():
    # ... UNTOUCHED ...
    st.subheader("📤 Sales Register vs GSTR-1 B2B (Portal)")
    c1, c2 = st.columns(2)
    with c1:
        st.markdown("#### 1️⃣ Sales Register (Books)")
        sr_file = st.file_uploader("Upload Excel / CSV", type=['xlsx', 'xls', 'csv'], key="sr_file")
    with c2:
        st.markdown("#### 2️⃣ GSTR-1 B2B Invoice Data (Portal)")
        pt_file = st.file_uploader("Upload Excel / CSV", type=['xlsx', 'xls', 'csv'], key="pt_file")
    combine = st.checkbox("Combine multiple rows of the same invoice (multi-rate / multi-ledger invoices)", value=True)
    if sr_file and pt_file:
        try:
            with c1:
                sr_raw = load_table(sr_file, 'sr', 'Sales Register')
            with c2:
                pt_raw = load_table(pt_file, 'pt', 'Portal B2B')
        except Exception as e:
            st.error(f"File read error: {e}")
            return
        st.success(f"Loaded → Sales Register: {len(sr_raw)} rows | Portal B2B: {len(pt_raw)} rows")
        st.markdown("### 3️⃣ Column Mapping")
        mc1, mc2 = st.columns(2)
        maps = {}
        for side, raw, box, ttl in (('sr', sr_raw, mc1, 'Sales Register columns'), ('pt', pt_raw, mc2, 'Portal B2B columns')):
            cols = list(raw.columns)
            with box:
                st.markdown(f"**{ttl}**")
                maps[side] = {
                    'gstin': none_if(pick("Customer (Recipient) GSTIN" + (" (optional)" if side == 'sr' else ""), cols, K_SALES['gstin'], f"s{side}_gstin", side == 'sr')),
                    'party_name': none_if(pick("Customer / Party Name", cols, K_SALES['party'], f"s{side}_party", True)),
                    'invoice_no': pick("Invoice Number", cols, K_SALES['inv'], f"s{side}_inv"),
                    'invoice_date': pick("Invoice Date", cols, K_SALES['date'], f"s{side}_date"),
                    'taxable': pick("Taxable Value", cols, K_SALES['taxable'], f"s{side}_taxable"),
                    'igst': none_if(pick("IGST", cols, K_SALES['igst'], f"s{side}_igst", True)),
                    'cgst': none_if(pick("CGST", cols, K_SALES['cgst'], f"s{side}_cgst", True)),
                    'sgst': none_if(pick("SGST / UTGST", cols, K_SALES['sgst'], f"s{side}_sgst", True)),
                }
        if st.button("🚀 Run Sales Reconciliation", type="primary", use_container_width=True):
            with st.spinner("Jarvis Ultra is matching sales invoices..."):
                try:
                    st.session_state['sales_res'] = run_sales_matching(
                        sr_raw, pt_raw, maps, combine, amount_tol, fuzzy_th, max_date_gap, date_tol)
                except ValueError as e:
                    st.error(str(e))
        res = st.session_state.get('sales_res')
        if res:
            c = res['counts']
            st.markdown("---")
            st.subheader("📊 Matching Summary")
            a = st.columns(4)
            a[0].metric("Sales Register invoices", c['sr_total'])
            a[1].metric("✅ Matched", c['found'])
            a[2].metric("🔴 Not in Portal", c['not_in_portal'])
            a[3].metric("🟡 Not in Books", c['not_in_books'])
            b = st.columns(4)
            b[0].metric("Exact (all values same)", c['exact'])
            b[1].metric("Matched with differences", c['diff'])
            b[2].metric("Duplicate in Sales Register", c['dup'])
            b[3].metric("Portal invoices", c['pt_total'])
            if c['skipped']:
                st.info(f"{c['skipped']} Sales Register rows without GSTIN were skipped.")
            if c.get('no_gstin'):
                st.warning("Sales Register has no GSTIN column — matched on invoice number only.")
            st.download_button(
                label="📥 Download Sales Reconciliation Excel",
                data=to_excel_sales(res['m'], res['nip'], res['nib'], c),
                file_name=f"Jarvis_Ultra_Sales_Reconciliation_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True)
            t1, t2, t3 = st.tabs(["🔗 Matched Invoices", "🔴 Not in Portal", "🟡 Not in Books"])
            with t1:
                st.dataframe(res['m'], use_container_width=True, height=400)
            with t2:
                if res['nip'].empty:
                    st.success("All Sales Register invoices are on the portal.")
                else:
                    st.dataframe(res['nip'], use_container_width=True, height=400)
            with t3:
                if res['nib'].empty:
                    st.success("All portal invoices are in the Sales Register.")
                else:
                    st.dataframe(res['nib'], use_container_width=True, height=400)

K_BOOKS = {
    'gstin': ['gstin', 'gstin/uin', 'ctin'],
    'party': ['party', 'name', 'supplier', 'ledger', 'particulars', 'trade'],
    'inv': ['invoice no', 'invoice number', 'inv no', 'bill no', 'voucher no', 'vch no', 'voucher number', 'reference no', 'ref no', 'inum'],
    'date': ['date', 'dt', 'voucher date'],
    'cgst': ['cgst', 'central', 'central tax'],
    'sgst': ['sgst', 'utgst', 'state', 'state/ut'],
    'igst': ['igst', 'integrated', 'integrated tax'],
    'taxable': ['taxable', 'assessable', 'value'],
}

def render_input_reconciliation():
    st.subheader("🔍 Input Reconciliation (CGST / SGST / IGST) vs GSTR-2B")
    st.caption(
        "Books file: 1 combined sheet OR 2 sheets (CGST+SGST / IGST) OR 3 sheets — tax heads auto-detected. "
        "GSTIN compulsory (side-by-side). Blank Invoice No → shown as 'nan', never skipped, status Invoice No Mismatch."
    )
    c1, c2 = st.columns(2)
    with c1:
        st.markdown("#### 1️⃣ Books Tax Data (CGST / SGST / IGST)")
        books_file = st.file_uploader("Upload Excel / CSV (combined OR 2-3 sheets)", type=['xlsx', 'xls', 'csv'], key="books_file")
    with c2:
        st.markdown("#### 2️⃣ GSTR-2B")
        gstr_file = st.file_uploader("Upload Excel / CSV / JSON", type=['xlsx', 'xls', 'csv', 'json'], key="gstr_file_b")
    if books_file and gstr_file:
        try:
            books_raw = load_books_3sheets(books_file)
        except Exception as e:
            st.error(f"Books file error: {e}")
            return
        gstr_raw = None
        if gstr_file.name.endswith('.json'):
            gstr_raw = try_parse_gstr2b_json(gstr_file)
            if gstr_raw is None:
                st.error("Could not parse GSTR-2B JSON.")
                return
        elif gstr_file.name.endswith('.csv'):
            gstr_raw = pd.read_csv(gstr_file)
        else:
            try:
                xl = pd.ExcelFile(gstr_file)
                sheets = xl.sheet_names
                main_sheet = next((s for s in sheets if s.lower().strip() in ('2b', 'b2b')), None) \
                             or next((s for s in sheets if 'b2b' in s.lower()), sheets[0])
                gstr_raw = xl.parse(main_sheet)
            except Exception as e:
                st.error(f"GSTR-2B file error: {e}")
                return
        st.success(f"Loaded → Books: {len(books_raw)} rows | GSTR-2B: {len(gstr_raw)} rows")
        st.info(f"Books columns detected: {', '.join(map(str, list(books_raw.columns)))}")
        st.markdown("### 3️⃣ Column Mapping")
        bc, gc = list(books_raw.columns), list(gstr_raw.columns)
        mc1, mc2 = st.columns(2)
        with mc1:
            st.markdown("**Books columns**")
            maps_b = {
                'gstin': pick("GSTIN", bc, K_BOOKS['gstin'], "b_gstin"),
                'party_name': none_if(pick("Party / Ledger Name (optional)", bc, K_BOOKS['party'], "b_party", True)),
                'invoice_no': none_if(pick("Invoice / Voucher No (optional)", bc, K_BOOKS['inv'], "b_inv", True)),
                'date': none_if(pick("Date", bc, K_BOOKS['date'], "b_date", True)),
                'cgst': none_if(pick("CGST", bc, K_BOOKS['cgst'], "b_cgst", True)),
                'sgst': none_if(pick("SGST / UTGST", bc, K_BOOKS['sgst'], "b_sgst", True)),
                'igst': none_if(pick("IGST", bc, K_BOOKS['igst'], "b_igst", True)),
                'taxable': none_if(pick("Taxable Value (optional)", bc, K_BOOKS['taxable'], "b_taxable", True)),
            }
        with mc2:
            st.markdown("**GSTR-2B columns**")
            K2B = {
                'gstin': ['gstin', 'supplier gstin', 'ctin'],
                'party': ['party', 'name', 'supplier', 'trade', 'trdnm', 'cname'],
                'inv': ['invoice no', 'invoice number', 'inv no', 'inum', 'invoice'],
                'date': ['date', 'dt', 'inv date'],
                'taxable': ['taxable', 'taxable value'],
                'igst': ['igst', 'integrated', 'iamt'],
                'cgst': ['cgst', 'central', 'camt'],
                'sgst': ['sgst', 'utgst', 'samt'],
            }
            maps_g = {
                'gstin': pick("Supplier GSTIN", gc, K2B['gstin'], "g2_gstin"),
                'party_name': none_if(pick("Party / Supplier Name", gc, K2B['party'], "g2_party", True)),
                'invoice_no': pick("Invoice Number", gc, K2B['inv'], "g2_inv"),
                'invoice_date': pick("Invoice Date", gc, K2B['date'], "g2_date"),
                'taxable': pick("Taxable Value", gc, K2B['taxable'], "g2_taxable"),
                'igst': none_if(pick("IGST", gc, K2B['igst'], "g2_igst", True)),
                'cgst': none_if(pick("CGST", gc, K2B['cgst'], "g2_cgst", True)),
                'sgst': none_if(pick("SGST / UTGST", gc, K2B['sgst'], "g2_sgst", True)),
            }
        if st.button("🚀 Run Input Reconciliation", type="primary", use_container_width=True):
            with st.spinner("Jarvis Ultra is matching Books vs 2B..."):
                try:
                    gstr_norm = normalize_df(gstr_raw, maps_g)
                    gstr_norm = gstr_norm[(gstr_norm['gstin'] != '') & (gstr_norm['invoice_no'] != '')]

                    # FIX: removed dead xl parse; books_raw already standardized
                    books_norm = normalize_books_tax(books_raw, maps_b)

                    # FIX: hamesha teeno heads active (mapped-but-zero mismatch miss na ho)
                    active = ('cgst', 'sgst', 'igst')

                    matched_b, missing_in_2b, missing_in_books = books_2b_match(
                        books_norm, gstr_norm,
                        amount_tolerance=amount_tol, fuzzy_threshold=fuzzy_th,
                        date_tol=date_tol, ignore_date=ignore_date_flag,
                        active_heads=active,
                    )

                    counts = books_2b_counts(matched_b, missing_in_2b, missing_in_books)
                    st.session_state['books_res'] = {
                        'matched': matched_b,
                        'missing_in_2b': missing_in_2b,
                        'missing_in_books': missing_in_books,
                        'counts': counts,
                        'tol': amount_tol,
                        'date_tol': date_tol,
                        'ignore_date': ignore_date_flag,
                    }
                except Exception as e:
                    st.error(f"Matching error: {e}")

        res = st.session_state.get('books_res')
        if res:
            c = res['counts']
            st.markdown("---")
            st.subheader("📊 Summary")
            a = st.columns(4)
            a[0].metric("Matched", c['matched'])
            a[1].metric("Exact", c['exact'])
            a[2].metric("🔴 Missing in 2B", c['missing_in_2b'])
            a[3].metric("🟡 Missing in Books", c['missing_in_books'])
            b = st.columns(5)
            b[0].metric("Value Mismatch", c['value'])
            b[1].metric("GSTIN Mismatch", c['gstin'])
            b[2].metric("Invoice No Mismatch", c['inv_corr'])
            b[3].metric("Date Mismatch", c['date'])
            b[4].metric("♊ Duplicate", c.get('dup', 0))
            st.download_button(
                label="📥 Download Input Reconciliation Excel",
                data=to_excel_books_2b(res['matched'], res['missing_in_2b'], res['missing_in_books'], res['tol'], res['date_tol'], res['ignore_date']),
                file_name=f"Jarvis_Ultra_Input_Reconciliation_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True)
            t1, t2, t3 = st.tabs(["🔗 Matched", "🔴 Missing in 2B", "🟡 Missing in Books"])
            with t1:
                if res['matched'].empty:
                    st.info("No matches found.")
                else:
                    st.dataframe(res['matched'], use_container_width=True, height=400)
            with t2:
                if res['missing_in_2b'].empty:
                    st.success("All Books entries matched in 2B.")
                else:
                    st.warning("These entries are in your Books but MISSING in GSTR-2B (including blank/nan Invoice No).")
                    st.dataframe(res['missing_in_2b'], use_container_width=True, height=400)
            with t3:
                if res['missing_in_books'].empty:
                    st.success("All 2B invoices are in your Books.")
                else:
                    st.info("These invoices are in GSTR-2B but MISSING in your Books.")
                    st.dataframe(res['missing_in_books'], use_container_width=True, height=400)

# --------------------------
# Sidebar (untouched)
# --------------------------
st.markdown('<div class="main-header">🤖 Jarvis Ultra</div>', unsafe_allow_html=True)
st.markdown('<div class="sub-header">(powerful reconciliation platform)</div>', unsafe_allow_html=True)
mode = st.radio("Select reconciliation type", [MODE_PURCHASE, MODE_SALES, MODE_BOOKS], horizontal=True, key="mode")
is_sales = (mode == MODE_SALES)
is_books = (mode == MODE_BOOKS)

with st.sidebar:
    st.markdown("## 🤖 Jarvis Ultra")
    st.caption("(powerful reconciliation platform)")
    st.markdown("---")
    st.markdown("### Settings")
    amount_tol = st.number_input("Amount Tolerance (₹)", min_value=0.0, value=2.0, step=0.5, help="Tax/Taxable difference within this is considered matched")
    fuzzy_th = st.slider("Fuzzy Match Threshold", 70, 100, 88, help="Higher = stricter matching")
    max_date_gap = st.number_input("Max Date Gap for Fallback Match (Days)", min_value=0, max_value=30, value=2, step=1, help="If invoice numbers differ, match only if date gap is within these days")
    date_tol = st.number_input("Date Tolerance (Days)", min_value=0, max_value=30, value=3, step=1, help="0 = STRICT (1 day diff = Date Mismatch). Higher = more lenient. To turn date check OFF completely, tick 'Ignore Date completely'.")
    ignore_date_flag = st.checkbox("Ignore Date completely", value=False, help="Overrides Date Tolerance. Date checking is fully OFF. Both dates are still shown in output. For strict 1-day diff detection, keep this UNCHECKED and set Date Tolerance = 0.")
    include_cdnr = False if (is_sales or is_books) else st.checkbox(
        "Include Credit/Debit Notes (CDNR) from GSTR-2B", value=False,
        help="Reads the CDNR sheet of the GSTR-2B Excel (or 'cdnr' in the JSON). Credit Notes reduce ITC and Debit Notes increase ITC in the Result sheet.")
    if not (is_sales or is_books):
        st.markdown("### Previous Period (optional)")
        prev_on = False if (is_sales or is_books) else st.checkbox(
            "Flag older GSTR-2B invoices as 'Previous Period'", value=False,
            help="When enabled, GSTR-2B invoices dated before the Period Start Date that do not match Books are marked 'Previous Period' and reported separately.")
        period_start = None
        if prev_on:
            period_start = st.date_input("Period Start Date (e.g. 01-04-2026)", format="DD/MM/YYYY")
    st.markdown("---")
    st.info("🔒 100% Local • Your data never leaves your computer")

if is_sales:
    render_sales()
    st.stop()
if is_books:
    render_input_reconciliation()
    st.stop()

tab1, tab2, tab3 = st.tabs(["🔄 Reconcile", "📖 Guide", "ℹ️ About"])
with tab1:
    col1, col2 = st.columns(2)
    with col1:
        st.subheader("1️⃣ Purchase Register (Books)")
        pr_file = st.file_uploader("Upload Excel / CSV", type=['xlsx', 'xls', 'csv'], key="pr")
    with col2:
        st.subheader("2️⃣ GSTR-2B")
        gstr_file = st.file_uploader("Upload Excel / CSV / JSON", type=['xlsx', 'xls', 'csv', 'json'], key="gstr")
    if pr_file and gstr_file:
        try:
            pr_raw = pd.read_csv(pr_file) if pr_file.name.endswith('.csv') else pd.read_excel(pr_file)
        except Exception as e:
            st.error(f"Purchase file error: {e}")
            st.stop()
        cdnr_raw = None
        if gstr_file.name.endswith('.json'):
            gstr_raw = try_parse_gstr2b_json(gstr_file)
            if gstr_raw is None:
                st.error("Could not parse GSTR-2B JSON. Try Excel format instead.")
                st.stop()
            if include_cdnr:
                gstr_file.seek(0)
                cdnr_raw = parse_cdnr_json(gstr_file)
        elif gstr_file.name.endswith('.csv'):
            try:
                gstr_raw = pd.read_csv(gstr_file)
            except Exception as e:
                st.error(f"GSTR-2B file error: {e}")
                st.stop()
        else:
            try:
                xl = pd.ExcelFile(gstr_file)
                sheets = xl.sheet_names
                cd_sheet = next((s for s in sheets if 'cdnr' in s.lower() and 'cdnra' not in s.lower()), None)
                main_sheet = next((s for s in sheets if s.lower().strip() in ('2b', 'b2b')), None) \
                             or next((s for s in sheets if s != cd_sheet), sheets[0])
                gstr_raw = xl.parse(main_sheet)
                if include_cdnr and cd_sheet:
                    cdnr_raw = xl.parse(cd_sheet)
            except Exception as e:
                st.error(f"GSTR-2B file error: {e}")
                st.stop()
        n_cd = 0 if cdnr_raw is None else len(cdnr_raw.dropna(how='all'))
        st.success(f"Loaded → Purchase: {len(pr_raw)} rows | GSTR-2B: {len(gstr_raw)} rows" + (f" | CDNR: {n_cd} rows" if include_cdnr else ""))
        st.markdown("### 3️⃣ Column Mapping")
        pr_cols, gstr_cols = list(pr_raw.columns), list(gstr_raw.columns)
        K = {
            'gstin': ['gstin', 'supplier gstin', 'ctin'],
            'party': ['party', 'name', 'supplier', 'trade', 'trdnm', 'cname', 'customer'],
            'inv': ['invoice no', 'invoice number', 'inv no', 'bill no', 'inum', 'invoice'],
            'date': ['date', 'dt', 'inv date'],
            'taxable': ['taxable', 'taxable value'],
            'igst': ['igst', 'integrated', 'iamt'],
            'cgst': ['cgst', 'central', 'camt'],
            'sgst': ['sgst', 'utgst', 'samt'],
        }
        mc1, mc2 = st.columns(2)
        maps = {}
        for side, cols, box in (('pr', pr_cols, mc1), ('g', gstr_cols, mc2)):
            with box:
                st.markdown("**Purchase Register columns**" if side == 'pr' else "**GSTR-2B columns**")
                maps[side] = {
                    'gstin': pick("Supplier GSTIN", cols, K['gstin'], f"{side}_gstin"),
                    'party_name': none_if(pick("Party / Supplier Name", cols, K['party'], f"{side}_party", True)),
                    'invoice_no': pick("Invoice Number", cols, K['inv'], f"{side}_inv"),
                    'invoice_date': pick("Invoice Date", cols, K['date'], f"{side}_date"),
                    'taxable': pick("Taxable Value", cols, K['taxable'], f"{side}_taxable"),
                    'igst': none_if(pick("IGST", cols, K['igst'], f"{side}_igst", True)),
                    'cgst': none_if(pick("CGST", cols, K['cgst'], f"{side}_cgst", True)),
                    'sgst': none_if(pick("SGST / UTGST", cols, K['sgst'], f"{side}_sgst", True)),
                }
        if st.button("🚀 Run Advanced Reconciliation", type="primary", use_container_width=True):
            with st.spinner("Jarvis Ultra is running reconciliation..."):
                pr_norm = normalize_df(pr_raw, maps['pr'])
                gstr_norm = normalize_df(gstr_raw, maps['g'])
                gstr_norm = gstr_norm[(gstr_norm['gstin'] != '') & (gstr_norm['invoice_no'] != '')]
                matched, missing, extra = reconcile(
                    pr_norm, gstr_norm, amount_tolerance=amount_tol, fuzzy_threshold=fuzzy_th,
                    max_date_gap_days=max_date_gap, period_start=period_start, date_tol=date_tol)
                cdnr = normalize_cdnr(cdnr_raw) if include_cdnr else normalize_cdnr(None)
                st.session_state.update({'matched': matched, 'missing': missing, 'extra': extra, 'cdnr': cdnr, 'tol': amount_tol, 'date_tol': date_tol, 'period_start': period_start, 'done': True})
    if st.session_state.get('done'):
        matched, missing, extra = st.session_state['matched'], st.session_state['missing'], st.session_state['extra']
        cdnr = st.session_state.get('cdnr', normalize_cdnr(None))
        tol_used = st.session_state.get('tol', 2.0)
        cnt = lambda s: int((matched['Status'] == s).sum()) if not matched.empty else 0
        st.markdown("---")
        st.subheader("📊 Reconciliation Summary Dashboard")
        n_prev = int((extra['Status'] == 'Previous Period').sum()) if not extra.empty else 0
        ms = st.columns(10)
        ms[0].metric("✅ Exact", cnt('Exact Match'))
        ms[1].metric("📅 Date", cnt('Date Mismatch'))
        ms[2].metric("🟤 Inv No Mismatch", cnt('Invoice No Mismatch'))
        ms[3].metric("⚠️ Value", cnt('Value Mismatch'))
        ms[4].metric("🔄 GSTIN Mismatch", cnt('GSTIN Mismatch'))
        ms[5].metric("❓ GSTIN Missing", cnt('GSTIN Missing'))
        ms[6].metric("♊ Duplicate", cnt('Duplicate Invoice'))
        ms[7].metric("🔴 Missing", len(missing))
        ms[8].metric("🟡 Extra", len(extra) - n_prev)
        ms[9].metric("🕘 Prev Period", n_prev)
        books_itc, gstr_itc, matched_itc = compute_itc(matched, missing, extra)
        cn_tax, dn_tax = cdnr_totals(cdnr)
        st.subheader("💰 ITC Summary")
        i1, i2, i3, i4 = st.columns(4)
        i1.metric("ITC as per Books", f"₹ {books_itc:,.2f}")
        i2.metric("ITC as per GSTR-2B (invoices)", f"₹ {gstr_itc:,.2f}")
        i3.metric("ITC Matched", f"₹ {matched_itc:,.2f}")
        i4.metric("Match % (Books)", f"{(matched_itc / books_itc * 100) if books_itc else 0:.1f}%")
        if not cdnr.empty:
            c1, c2, c3 = st.columns(3)
            c1.metric("Credit Notes (reduce ITC)", f"₹ {cn_tax:,.2f}")
            c2.metric("Debit Notes (increase ITC)", f"₹ {dn_tax:,.2f}")
            c3.metric("Net GSTR-2B ITC after CDNR", f"₹ {gstr_itc - cn_tax + dn_tax:,.2f}")
        st.download_button(
            label="📥 Download Ultra Excel Report",
            data=to_excel_download(matched, missing, extra, tol_used, st.session_state.get('period_start'), st.session_state.get('date_tol', 3), cdnr),
            file_name=f"Jarvis_Ultra_Reconciliation_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True)
        r1, r2, r3, r4 = st.tabs(["🔗 Matched Invoices", "🔴 Missing in 2B", "🟡 Extra in 2B", "📝 CDNR (2B)"])
        with r1:
            if not matched.empty:
                st.dataframe(matched, use_container_width=True, height=420)
            else:
                st.info("No matched invoices.")
        with r2:
            if not missing.empty:
                st.warning("These invoices are in Books but MISSING in GSTR-2B.")
                st.dataframe(missing, use_container_width=True, height=420)
            else:
                st.success("All Books invoices are in GSTR-2B.")
        with r3:
            if not extra.empty:
                st.info("These invoices are in GSTR-2B but MISSING in Books.")
                st.dataframe(extra, use_container_width=True, height=420)
            else:
                st.success("All GSTR-2B invoices are in Books.")
        with r4:
            if not cdnr.empty:
                st.dataframe(cdnr, use_container_width=True, height=420)
            else:
                st.info("No CDNR data (tick 'Include Credit/Debit Notes' in sidebar to load).")
