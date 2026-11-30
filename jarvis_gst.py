"""
Jarvis Ultra (Powerful Reconciliation Platform)
--------------------------------------------------
Purchase Register vs GSTR-2B matching for B2B invoices.
New: GSTIN Mismatch / GSTIN Missing status, ITC match calculation on a 'Result' sheet,
and a fully formula-driven Excel report (correct a value -> Status, Diff, ITC, Result all update).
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


def normalize_df(df, mapping):
    result = pd.DataFrame(index=df.index)
    result['gstin'] = df[mapping['gstin']].apply(clean_gstin)
    if mapping.get('party_name'):
        result['party_name'] = df[mapping['party_name']].astype(str).str.strip().replace({'nan': '', 'None': ''})
    else:
        result['party_name'] = ""
    result['invoice_no'] = df[mapping['invoice_no']].apply(clean_invoice)
    result['invoice_no_match'] = df[mapping['invoice_no']].apply(get_normalized_inv_for_matching)
    result['invoice_no_raw'] = df[mapping['invoice_no']].astype(str).str.strip()
    if mapping.get('invoice_date'):
        result['parsed_date'] = df[mapping['invoice_date']].apply(parse_date)
    else:
        result['parsed_date'] = None
    result['invoice_date'] = result['parsed_date'].apply(format_date_str)
    result['taxable'] = df[mapping['taxable']].apply(clean_amount) if mapping.get('taxable') else 0.0
    for h in ['igst', 'cgst', 'sgst']:
        result[h] = df[mapping[h]].apply(clean_amount) if mapping.get(h) else 0.0
    result['total_tax'] = result['igst'] + result['cgst'] + result['sgst']
    result['orig_idx'] = df.index
    return result


def create_match_key(gstin, inv):
    return f"{gstin}|{inv}"


# --------------------------
# Status logic (same rules are written as Excel formulas in the report)
# --------------------------
ITC_BLOCKED = ('Duplicate Invoice', 'GSTIN Missing', 'GSTIN Mismatch', 'Missing in 2B')


def calc_status(r, tol):
    if str(r['Match Type']).startswith('Duplicate'):
        return 'Duplicate Invoice'
    gb = str(r['GSTIN (Books)']).strip().upper()
    gg = str(r['GSTIN (2B)']).strip().upper()
    if gb == "":
        return 'GSTIN Missing'
    if str(r['Invoice No (2B)']).strip() == "":
        return 'Missing in 2B'
    if gg != "" and gb != gg:
        return 'GSTIN Mismatch'
    if abs(r['Taxable Diff']) > tol or abs(r['Tax Diff']) > tol:
        return 'Value Mismatch'
    if r['Match Type'] in ('Near Match', 'Amount Fallback') and \
            str(r['Invoice No (Books)']).strip().upper() != str(r['Invoice No (2B)']).strip().upper():
        return 'Invoice Correction Needed'
    d1, d2 = r['Invoice Date (Books)'], r['Invoice Date (2B)']
    if d1 and d2 and d1 != d2:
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
        'Taxable (Books)': p['taxable'], 'Taxable (2B)': g['taxable'] if has else 0.0,
        'IGST (Books)': p['igst'], 'IGST (2B)': g['igst'] if has else 0.0,
        'CGST (Books)': p['cgst'], 'CGST (2B)': g['cgst'] if has else 0.0,
        'SGST (Books)': p['sgst'], 'SGST (2B)': g['sgst'] if has else 0.0,
        'Fuzzy Score': score,
    }


def finalize_matched(rows, tol):
    df = pd.DataFrame(rows)
    if df.empty:
        return df
    df['Taxable Diff'] = (df['Taxable (Books)'] - df['Taxable (2B)']).round(2)
    df['Total Tax (Books)'] = df['IGST (Books)'] + df['CGST (Books)'] + df['SGST (Books)']
    df['Total Tax (2B)'] = df['IGST (2B)'] + df['CGST (2B)'] + df['SGST (2B)']
    df['Tax Diff'] = (df['Total Tax (Books)'] - df['Total Tax (2B)']).round(2)
    df.insert(2, 'Status', df.apply(lambda r: calc_status(r, tol), axis=1))
    itc = np.zeros(len(df))
    for h in ['IGST', 'CGST', 'SGST']:
        itc += np.minimum(df[f'{h} (Books)'], df[f'{h} (2B)']).values
    df['ITC Matched'] = np.where(df['Status'].isin(ITC_BLOCKED), 0.0, itc).round(2)
    df['_d'] = pd.to_datetime(df['Invoice Date (Books)'], dayfirst=True, errors='coerce')
    df = df.sort_values(by=['Status', '_d'], na_position='last').drop(columns='_d').reset_index(drop=True)
    return df


# --------------------------
# Reconciliation
# --------------------------
def reconcile(pr_all, gstr_df, amount_tolerance=2.0, fuzzy_threshold=88, max_date_gap_days=2, period_start=None):
    tol = amount_tolerance
    gstr = gstr_df.copy()

    # Books rows with NO GSTIN are handled separately (Level 6 / 'GSTIN Missing')
    pr_blank = pr_all[pr_all['gstin'] == ''].copy()
    pr = pr_all[pr_all['gstin'] != ''].copy()

    pr['key'] = pr.apply(lambda r: create_match_key(r['gstin'], r['invoice_no']), axis=1)
    gstr['key'] = gstr.apply(lambda r: create_match_key(r['gstin'], r['invoice_no']), axis=1)
    pr['dup_key'] = pr.apply(lambda r: create_match_key(r['gstin'], r['invoice_no_match']), axis=1)
    duplicate_pr_idxs = set(pr[pr.duplicated(subset=['dup_key'], keep='first')].index)

    # Level 1: Exact
    pr_non_dup = pr[~pr.index.isin(duplicate_pr_idxs)].copy()
    exact_keys = set(pr_non_dup['key']) & set(gstr['key'])
    exact_pairs = []
    for key in exact_keys:
        exact_pairs.append((pr_non_dup[pr_non_dup['key'] == key].index[0], gstr[gstr['key'] == key].index[0]))
    matched_pr = {p for p, _ in exact_pairs}
    matched_g = {g for _, g in exact_pairs}

    # Level 2: Fuzzy invoice number inside same GSTIN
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

    # Level 3 (Near) and Level 4 (Amount fallback) - same GSTIN, strict date gap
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

    near_pairs = level(pr[~pr.index.isin(matched_pr)], True)
    fallback_pairs = level(pr[~pr.index.isin(matched_pr)], False)

    # Level 5: GSTIN Mismatch (books GSTIN wrong / typo)
    #   amount + date ok AND (same invoice no  OR  similar GSTIN + fuzzy invoice no)
    gstin_mis_pairs = []
    for pr_idx, p in pr[(~pr.index.isin(matched_pr)) & (~pr.index.isin(duplicate_pr_idxs))].iterrows():
        cands = gstr[(~gstr.index.isin(matched_g)) & (gstr['gstin'] != p['gstin']) &
                     ((gstr['taxable'] - p['taxable']).abs() <= tol) &
                     ((gstr['total_tax'] - p['total_tax']).abs() <= tol)]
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

    # Level 6: GSTIN Missing in books -> try to find the supplier GSTIN from 2B
    blank_pairs, blank_unmatched = [], []
    for pr_idx, p in pr_blank.iterrows():
        cands = gstr[(~gstr.index.isin(matched_g)) &
                     ((gstr['taxable'] - p['taxable']).abs() <= tol) &
                     ((gstr['total_tax'] - p['total_tax']).abs() <= tol)]
        found = None
        for g_idx, g in cands.iterrows():
            if g['invoice_no_match'] == p['invoice_no_match'] and \
                    calculate_date_diff_days(p['parsed_date'], g['parsed_date']) <= max_date_gap_days:
                found = g_idx
                break
        if found is not None:
            blank_pairs.append((pr_idx, found))
            matched_g.add(found)
        else:
            blank_unmatched.append(pr_idx)

    # Build Matched rows
    rows = []
    for p, g in exact_pairs:
        rows.append(mk_row(pr.loc[p], gstr.loc[g], 'Exact', 100))
    for p, g, s in fuzzy_pairs:
        rows.append(mk_row(pr.loc[p], gstr.loc[g], 'Fuzzy / Normalized', s))
    for p, g in near_pairs:
        rows.append(mk_row(pr.loc[p], gstr.loc[g], 'Near Match', 95))
    for p, g in fallback_pairs:
        rows.append(mk_row(pr.loc[p], gstr.loc[g], 'Amount Fallback', 90))
    for p, g in gstin_mis_pairs:
        rows.append(mk_row(pr.loc[p], gstr.loc[g], 'GSTIN Mismatch', 90))
    for p, g in blank_pairs:
        rows.append(mk_row(pr_blank.loc[p], gstr.loc[g], 'GSTIN Missing', 90))
    for p in blank_unmatched:
        rows.append(mk_row(pr_blank.loc[p], None, 'GSTIN Missing (no 2B match)', 0))
    for p in sorted(duplicate_pr_idxs):
        first = pr_non_dup[pr_non_dup['dup_key'] == pr.loc[p, 'dup_key']]
        ref = first.iloc[0]['invoice_no_raw'] if not first.empty else pr.loc[p, 'invoice_no_raw']
        rows.append(mk_row(pr.loc[p], None, f'Duplicate of {ref}', 0))

    matched_df = finalize_matched(rows, tol)

    cols_out = ['invoice_date', 'gstin', 'party_name', 'invoice_no_raw', 'taxable', 'igst', 'cgst', 'sgst', 'total_tax']
    names = ['Invoice Date', 'GSTIN', 'Party Name', 'Invoice No', 'Taxable', 'IGST', 'CGST', 'SGST', 'Total Tax']
    used_pr = set(matched_pr) | duplicate_pr_idxs
    missing = pr[~pr.index.isin(used_pr)][cols_out].copy()
    missing.columns = names
    extra_raw = gstr[~gstr.index.isin(matched_g)]
    extra = extra_raw[cols_out].copy()
    extra.columns = names
    # Previous Period: 2B invoice dated BEFORE the selected period start (optional, toggle in sidebar)
    if period_start is not None:
        ps = pd.Timestamp(period_start)
        is_prev = extra_raw['parsed_date'].apply(lambda d: d is not None and pd.notna(d) and d < ps)
    else:
        is_prev = pd.Series(False, index=extra_raw.index)
    extra['Status'] = np.where(is_prev, 'Previous Period', 'Extra in 2B')
    return matched_df, missing, extra


def compute_itc(matched, missing, extra):
    m_ok = not matched.empty
    books = (matched['Total Tax (Books)'].sum() if m_ok else 0) + missing['Total Tax'].sum()
    gstr = (matched['Total Tax (2B)'].sum() if m_ok else 0) + extra['Total Tax'].sum()
    itc = matched['ITC Matched'].sum() if m_ok else 0
    return books, gstr, itc


# --------------------------
# Excel report (formula driven)
# --------------------------
STATUS_COLORS = {
    'Value Mismatch': '#FFEB9C', 'GSTIN Mismatch': '#FFC7CE', 'GSTIN Missing': '#E4DFEC',
    'Duplicate Invoice': '#FCE4D6', 'Missing in 2B': '#F4B6B6',
    'Invoice Correction Needed': '#DDEBF7', 'Date Mismatch': '#FFF2CC',
}
PREV_COLOR = '#FFE699'
STATUS_LIST = ['Exact Match', 'Date Mismatch', 'Invoice Correction Needed', 'Value Mismatch',
               'GSTIN Mismatch', 'GSTIN Missing', 'Duplicate Invoice', 'Missing in 2B']


def to_excel_download(matched, missing, extra, tol=2.0, period_start=None):
    output = BytesIO()
    wb = xlsxwriter.Workbook(output, {'in_memory': True})

    def fmt(**kw):
        d = {'border': 1}
        d.update(kw)
        return wb.add_format(d)

    hdr = wb.add_format({'bold': True, 'bg_color': '#1E3A5F', 'font_color': 'white', 'border': 1,
                         'align': 'center', 'valign': 'vcenter', 'text_wrap': True})
    txt, money, datef = fmt(), fmt(num_format='#,##0.00'), fmt(num_format='dd-mm-yyyy', align='left')
    tot_t, tot_m = fmt(bold=True, bg_color='#D9E1F2'), fmt(bold=True, bg_color='#D9E1F2', num_format='#,##0.00')
    pct = fmt(num_format='0.0%')
    title = wb.add_format({'bold': True, 'font_size': 16, 'font_color': '#1E3A5F'})
    sec = wb.add_format({'bold': True, 'font_size': 12, 'font_color': '#1E3A5F'})
    inp = wb.add_format({'bold': True, 'font_color': '#0000FF', 'bg_color': '#FFFF00', 'border': 1, 'num_format': '0.00'})
    note = wb.add_format({'italic': True, 'font_color': '#666666'})

    ws_r = wb.add_worksheet('Result')
    ws_m = wb.add_worksheet('Matched Invoices')
    ws_x = wb.add_worksheet('Missing in 2B')
    ws_e = wb.add_worksheet('Extra in 2B')

    def put_date(ws, r, c, s):
        dt = pd.to_datetime(s, dayfirst=True, errors='coerce') if s else pd.NaT
        if pd.notna(dt):
            ws.write_datetime(r, c, dt.to_pydatetime(), datef)
        else:
            ws.write_blank(r, c, None, txt)

    TOL = 'Result!$C$3'

    # ---------- Matched Invoices ----------
    m_cols = ['Invoice Date (Books)', 'Invoice Date (2B)', 'Status', 'Match Type', 'GSTIN (Books)', 'GSTIN (2B)',
              'Party Name', 'Invoice No (Books)', 'Invoice No (2B)', 'Taxable (Books)', 'Taxable (2B)',
              'Taxable Diff', 'IGST (Books)', 'IGST (2B)', 'CGST (Books)', 'CGST (2B)', 'SGST (Books)',
              'SGST (2B)', 'Total Tax (Books)', 'Total Tax (2B)', 'Tax Diff', 'ITC Matched IGST',
              'ITC Matched CGST', 'ITC Matched SGST', 'ITC Matched Total', 'ITC Not Matched',
              'Difference Summary', 'Fuzzy Score']
    for c, h in enumerate(m_cols):
        ws_m.write(0, c, h, hdr)
    recs = matched.to_dict('records') if not matched.empty else []
    n_m = len(recs)
    text_cols = {3: 'Match Type', 4: 'GSTIN (Books)', 5: 'GSTIN (2B)', 6: 'Party Name',
                 7: 'Invoice No (Books)', 8: 'Invoice No (2B)'}
    num_cols = {9: 'Taxable (Books)', 10: 'Taxable (2B)', 12: 'IGST (Books)', 13: 'IGST (2B)',
                14: 'CGST (Books)', 15: 'CGST (2B)', 16: 'SGST (Books)', 17: 'SGST (2B)'}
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
            f'IF(TRIM(I{x})="","Missing in 2B",'
            f'IF(AND(TRIM(F{x})<>"",UPPER(TRIM(E{x}))<>UPPER(TRIM(F{x}))),"GSTIN Mismatch",'
            f'IF(OR(ABS(L{x})>{TOL},ABS(U{x})>{TOL}),"Value Mismatch",'
            f'IF(AND(OR(D{x}="Near Match",D{x}="Amount Fallback"),UPPER(TRIM(H{x}))<>UPPER(TRIM(I{x}))),"Invoice Correction Needed",'
            f'IF(AND(ISNUMBER(A{x}),ISNUMBER(B{x}),A{x}<>B{x}),"Date Mismatch","Exact Match")))))))'
        )
        ws_m.write_formula(r, 2, status_f, txt)
        blocked = (f'OR(C{x}="Duplicate Invoice",C{x}="GSTIN Missing",C{x}="GSTIN Mismatch",C{x}="Missing in 2B")')
        for col, (b, t) in zip((21, 22, 23), (('M', 'N'), ('O', 'P'), ('Q', 'R'))):
            ws_m.write_formula(r, col, f'=IF({blocked},0,MIN({b}{x},{t}{x}))', money)
        ws_m.write_formula(r, 24, f'=V{x}+W{x}+X{x}', money)
        ws_m.write_formula(r, 25, f'=S{x}-Y{x}', money)
        ws_m.write_formula(r, 26, (
            f'=IF(C{x}="Value Mismatch","Taxable: "&TEXT(ABS(L{x}),"0.00")&" ("&IF(L{x}>0,"Books Higher",IF(L{x}<0,"2B Higher","Equal"))&")'
            f' | Tax: "&TEXT(ABS(U{x}),"0.00")&" ("&IF(U{x}>0,"Books Higher",IF(U{x}<0,"2B Higher","Equal"))&")","")'), txt)
    last_m = max(n_m + 1, 2)
    tr = n_m + 1
    ws_m.write(tr, 0, 'TOTAL (filtered rows)', tot_t)
    for c in range(1, 28):
        ws_m.write_blank(tr, c, None, tot_t)
    for c in range(9, 26):
        L = xlsxwriter.utility.xl_col_to_name(c)
        ws_m.write_formula(tr, c, f'=SUBTOTAL(109,{L}2:{L}{last_m})', tot_m)
    for st_name, color in STATUS_COLORS.items():
        ws_m.conditional_format(f'A2:AB{last_m}', {'type': 'formula', 'criteria': f'=$C2="{st_name}"',
                                                   'format': wb.add_format({'bg_color': color})})
    ws_m.autofilter(0, 0, max(n_m, 1), 27)
    ws_m.freeze_panes(1, 0)
    ws_m.set_column(0, 1, 13); ws_m.set_column(2, 2, 24); ws_m.set_column(3, 3, 24)
    ws_m.set_column(4, 5, 18); ws_m.set_column(6, 6, 28); ws_m.set_column(7, 8, 16)
    ws_m.set_column(9, 25, 14); ws_m.set_column(26, 26, 40); ws_m.set_column(27, 27, 10)

    # ---------- Missing / Extra ----------
    def write_list(ws, df, red, status=False):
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
        last = max(len(rr) + 1, 2)
        ws.write(len(rr) + 1, 0, 'TOTAL (filtered rows)', tot_t)
        for c in range(1, 4):
            ws.write_blank(len(rr) + 1, c, None, tot_t)
        if status:
            ws.write_blank(len(rr) + 1, 9, None, tot_t)
            ws.write(0, 9, 'Status', hdr)
            ws.conditional_format(f'A2:J{last}', {'type': 'formula', 'criteria': '=$J2="Previous Period"',
                                                  'format': wb.add_format({'bg_color': PREV_COLOR})})
            ws.set_column(9, 9, 16)
        for c in range(4, 9):
            L = xlsxwriter.utility.xl_col_to_name(c)
            ws.write_formula(len(rr) + 1, c, f'=SUBTOTAL(109,{L}2:{L}{last})', tot_m)
        if red:
            ws.conditional_format(f'A2:I{last}', {'type': 'formula', 'criteria': '=$D2<>""',
                                                  'format': wb.add_format({'bg_color': '#FFC7CE'})})
        ws.autofilter(0, 0, max(len(rr), 1), 9 if status else 8)
        ws.freeze_panes(1, 0)
        ws.set_column(0, 1, 18); ws.set_column(2, 2, 28); ws.set_column(3, 3, 18); ws.set_column(4, 8, 14)
        return last

    last_x = write_list(ws_x, missing, True)
    last_e = write_list(ws_e, extra, False, status=True)

    # ---------- Result ----------
    MS, MI, EX = "'Matched Invoices'", "'Missing in 2B'", "'Extra in 2B'"
    rm = lambda c: f"{MS}!${c}$2:${c}${last_m}"
    rx = lambda c: f"{MI}!${c}$2:${c}${last_x}"
    re_ = lambda c: f"{EX}!${c}$2:${c}${last_e}"

    ws_r.write('A1', 'Jarvis Ultra - Reconciliation Result (ITC)', title)
    ws_r.write('A3', 'Amount Tolerance (Rs) - editable', txt)
    ws_r.write_blank('B3', None, txt)
    ws_r.write_number('C3', float(tol), inp)
    ws_r.write('D3', 'Changing this value automatically updates Status and ITC across all sheets. Correct any value and everything recalculates.', note)

    ws_r.write('A4', 'Previous Period check - Period Start Date (blank = OFF)', txt)
    ws_r.write_blank('B4', None, txt)
    inp_d = wb.add_format({'bold': True, 'font_color': '#0000FF', 'bg_color': '#FFFF00', 'border': 1, 'num_format': 'dd-mm-yyyy'})
    if period_start is not None:
        ws_r.write_datetime('C4', pd.Timestamp(period_start).to_pydatetime(), inp_d)
    else:
        ws_r.write_blank('C4', None, inp_d)
    ws_r.write('D4', 'Unmatched GSTR-2B invoices dated before this date are shown as "Previous Period". Clear the date to turn this feature OFF.', note)

    ws_r.write('A5', 'ITC Summary', sec)
    for c, h in enumerate(['Particulars', 'IGST', 'CGST', 'SGST', 'Total']):
        ws_r.write(5, c, h, hdr)
    heads = [('B', 'M', 'N', 'F', 'V'), ('C', 'O', 'P', 'G', 'W'), ('D', 'Q', 'R', 'H', 'X')]
    labels = {7: 'ITC as per Books (Purchase Register)', 8: 'ITC as per GSTR-2B',
              9: 'ITC MATCHED (eligible)', 10: 'Books ITC not matched', 11: '2B ITC not matched',
              12: 'Match % (of Books ITC)', 13: 'Match % (of GSTR-2B ITC)',
              14: 'of which: Previous Period ITC in 2B (unmatched)'}
    for rowno, lab in labels.items():
        ws_r.write(rowno - 1, 0, lab, tot_t if rowno == 9 else txt)
    for col, bk, tb, ms_col, itc_col in heads:
        ws_r.write_formula(f'{col}7', f'=SUM({rm(bk)})+SUM({rx(ms_col)})', money)
        ws_r.write_formula(f'{col}8', f'=SUM({rm(tb)})+SUM({re_(ms_col)})', money)
        ws_r.write_formula(f'{col}9', f'=SUM({rm(itc_col)})', tot_m)
        ws_r.write_formula(f'{col}10', f'={col}7-{col}9', money)
        ws_r.write_formula(f'{col}11', f'={col}8-{col}9', money)
        ws_r.write_formula(f'{col}12', f'=IF({col}7=0,0,{col}9/{col}7)', pct)
        ws_r.write_formula(f'{col}13', f'=IF({col}8=0,0,{col}9/{col}8)', pct)
        ws_r.write_formula(f'{col}14', f'=SUMIF({re_("J")},"Previous Period",{re_(ms_col)})', money)
    for rowno in (7, 8, 10, 11):
        ws_r.write_formula(f'E{rowno}', f'=SUM(B{rowno}:D{rowno})', money)
    ws_r.write_formula('E9', '=SUM(B9:D9)', tot_m)
    ws_r.write_formula('E12', '=IF(E7=0,0,E9/E7)', pct)
    ws_r.write_formula('E13', '=IF(E8=0,0,E9/E8)', pct)
    ws_r.write_formula('E14', '=SUM(B14:D14)', money)

    ws_r.write('A16', 'Status-wise Summary', sec)
    for c, h in enumerate(['Category', 'Invoices', 'Books Tax', '2B Tax', 'ITC Matched', 'Books ITC Not Matched']):
        ws_r.write(16, c, h, hdr)
    cats = STATUS_LIST + ['Previous Period', 'Extra in GSTR-2B']
    for i, cat in enumerate(cats):
        x = 18 + i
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
    tot = 18 + len(cats)
    ws_r.write(tot - 1, 0, 'Total', tot_t)
    ws_r.write_formula(f'B{tot}', f'=SUM(B18:B{tot-1})', tot_t)
    for L in 'CDEF':
        ws_r.write_formula(f'{L}{tot}', f'=SUM({L}18:{L}{tot-1})', tot_m)
    ws_r.write(tot, 0, 'Total Invoices (Books side)', txt)
    ws_r.write_formula(f'B{tot+1}', f'=B{tot}-B{tot-1}-B{tot-2}', txt)
    ws_r.write(tot + 2, 0, 'Check: Books tax (status table) - Books ITC above (must be 0)', note)
    ws_r.write_formula(f'C{tot+3}', f'=ROUND(C{tot}-E7,2)', money)
    ws_r.set_column(0, 0, 52); ws_r.set_column(1, 5, 18)

    wb.close()
    output.seek(0)
    return output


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
                    'GSTIN of Supplier': gstin, 'Party Name': name,
                    'Invoice Number': inv.get('inum', ''), 'Invoice Date': inv.get('dt', ''),
                    'Taxable Value': taxable,
                    'IGST': amt('igst', 'iamt'), 'CGST': amt('cgst', 'camt'), 'SGST': amt('sgst', 'samt'),
                })
        if rows:
            return pd.DataFrame(rows)
    except Exception as e:
        st.warning(f"JSON parse issue: {e}")
    return None


# --------------------------
# Sidebar
# --------------------------
with st.sidebar:
    st.markdown("## 🤖 Jarvis Ultra")
    st.caption("(powerful reconciliation platform)")
    st.markdown("---")
    st.markdown("### Settings")
    amount_tol = st.number_input("Amount Tolerance (₹)", min_value=0.0, value=2.0, step=0.5,
                                 help="Tax/Taxable difference within this is considered matched")
    fuzzy_th = st.slider("Fuzzy Match Threshold", 70, 100, 88,
                         help="Higher = stricter invoice number matching")
    max_date_gap = st.number_input("Max Date Gap for Fallback Match (Days)", min_value=0, max_value=30, value=2, step=1,
                                   help="If Invoice Numbers differ, match only if date gap is within these days")
    st.markdown("### Previous Period (optional)")
    prev_on = st.checkbox("Flag older GSTR-2B invoices as 'Previous Period'", value=False,
                          help="When enabled, GSTR-2B invoices dated before the Period Start Date that do not match Books are marked 'Previous Period' and reported separately.")
    period_start = None
    if prev_on:
        period_start = st.date_input("Period Start Date (e.g. 01-04-2026)", format="DD/MM/YYYY")
    st.markdown("---")
    st.info("🔒 100% Local • Your data never leaves your computer")

st.markdown('<div class="main-header">🤖 Jarvis Ultra</div>', unsafe_allow_html=True)
st.markdown('<div class="sub-header">(powerful reconciliation platform)</div>', unsafe_allow_html=True)

tab1, tab2, tab3 = st.tabs(["🔄 Reconcile", "📖 Guide", "ℹ️ About"])


def auto_select(cols, keywords):
    low = [c.lower() for c in cols]
    for kw in keywords:
        for i, c in enumerate(low):
            if kw in c:
                return cols[i]
    return None


def pick(label, cols, kws, key, optional=False):
    opts = (['-- None --'] if optional else []) + cols
    guess = auto_select(cols, kws)
    idx = opts.index(guess) if guess in opts else 0
    return st.selectbox(label, opts, index=idx, key=key)


def none_if(v):
    return None if v == '-- None --' else v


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

        if gstr_file.name.endswith('.json'):
            gstr_raw = try_parse_gstr2b_json(gstr_file)
            if gstr_raw is None:
                st.error("Could not parse GSTR-2B JSON. Try Excel format instead.")
                st.stop()
        else:
            try:
                gstr_raw = pd.read_csv(gstr_file) if gstr_file.name.endswith('.csv') else pd.read_excel(gstr_file)
            except Exception as e:
                st.error(f"GSTR-2B file error: {e}")
                st.stop()

        st.success(f"Loaded → Purchase: {len(pr_raw)} rows | GSTR-2B: {len(gstr_raw)} rows")
        st.markdown("### 3️⃣ Column Mapping")
        pr_cols, gstr_cols = list(pr_raw.columns), list(gstr_raw.columns)

        K = {
            'gstin': ['gstin', 'supplier gstin', 'ctin'],
            'party': ['party', 'name', 'supplier', 'trade', 'trdnm', 'cname', 'customer'],
            'inv': ['invoice', 'inv no', 'bill no', 'inum'],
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
                # GSTIN blank rows of Books are KEPT (status: GSTIN Missing); only blank invoice no. rows are dropped
                pr_norm = pr_norm[pr_norm['invoice_no'] != '']
                gstr_norm = gstr_norm[(gstr_norm['gstin'] != '') & (gstr_norm['invoice_no'] != '')]
                matched, missing, extra = reconcile(
                    pr_norm, gstr_norm, amount_tolerance=amount_tol,
                    fuzzy_threshold=fuzzy_th, max_date_gap_days=max_date_gap,
                    period_start=period_start)
                st.session_state.update({'matched': matched, 'missing': missing, 'extra': extra,
                                         'tol': amount_tol, 'period_start': period_start, 'done': True})

        if st.session_state.get('done'):
            matched, missing, extra = st.session_state['matched'], st.session_state['missing'], st.session_state['extra']
            tol_used = st.session_state.get('tol', 2.0)
            cnt = lambda s: int((matched['Status'] == s).sum()) if not matched.empty else 0

            st.markdown("---")
            st.subheader("📊 Reconciliation Summary Dashboard")
            n_prev = int((extra['Status'] == 'Previous Period').sum()) if not extra.empty else 0
            ms = st.columns(10)
            ms[0].metric("✅ Exact", cnt('Exact Match'))
            ms[1].metric("📅 Date", cnt('Date Mismatch'))
            ms[2].metric("🟤 Correction", cnt('Invoice Correction Needed'))
            ms[3].metric("⚠️ Value", cnt('Value Mismatch'))
            ms[4].metric("🔄 GSTIN Mismatch", cnt('GSTIN Mismatch'))
            ms[5].metric("❓ GSTIN Missing", cnt('GSTIN Missing'))
            ms[6].metric("♊ Duplicate", cnt('Duplicate Invoice'))
            ms[7].metric("🔴 Missing", len(missing))
            ms[8].metric("🟡 Extra", len(extra) - n_prev)
            ms[9].metric("🕘 Prev Period", n_prev)

            books_itc, gstr_itc, matched_itc = compute_itc(matched, missing, extra)
            st.subheader("💰 ITC Summary")
            i1, i2, i3, i4 = st.columns(4)
            i1.metric("ITC as per Books", f"₹ {books_itc:,.2f}")
            i2.metric("ITC as per GSTR-2B", f"₹ {gstr_itc:,.2f}")
            i3.metric("ITC Matched", f"₹ {matched_itc:,.2f}")
            i4.metric("Match % (Books)", f"{(matched_itc / books_itc * 100) if books_itc else 0:.1f}%")

            st.download_button(
                label="📥 Download Ultra Excel Report",
                data=to_excel_download(matched, missing, extra, tol_used, st.session_state.get('period_start')),
                file_name=f"Jarvis_Ultra_Reconciliation_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True)

            r1, r2, r3 = st.tabs(["🔗 Matched Invoices", "🔴 Missing in 2B", "🟡 Extra in 2B"])
            with r1:
                if not matched.empty:
                    st.dataframe(matched, use_container_width=True, height=400)
                else:
                    st.info("No matched invoices found.")
            with r2:
                if not missing.empty:
                    st.warning("These invoices are in your books but missing in GSTR-2B.")
                    st.dataframe(missing, use_container_width=True, height=400)
                else:
                    st.success("No missing invoices.")
            with r3:
                if not extra.empty:
                    st.info("These appear in GSTR-2B but are not found in your books.")
                    st.dataframe(extra, use_container_width=True, height=400)
                else:
                    st.success("No extra invoices in 2B.")

with tab2:
    st.markdown("""
    ### Jarvis Ultra Reconciliation Guide
    1. **Result Sheet:** Shows ITC (IGST/CGST/SGST) as per Books vs GSTR-2B, along with **ITC Matched**, Not Matched, Match %, and a status-wise summary. The amount tolerance (yellow cell) can be changed here.
    2. **Matched Invoices Sheet:** Status, Difference, and ITC Matched are all live **Excel formulas**. If you correct any value (GSTIN, invoice number, date, or amount), the Status, ITC, and Result sheet update automatically.
    3. **GSTIN Mismatch / GSTIN Missing:**
        - **GSTIN Mismatch:** The GSTIN in Books differs from GSTR-2B, although invoice number, amount, and date match.
        - **GSTIN Missing:** The GSTIN is blank in Books. If a match is found in GSTR-2B, its GSTIN is shown in a separate column.
        - In both cases, ITC Matched remains 0 until the GSTIN is corrected.
    4. **Colour Codes:** Value Mismatch – yellow, GSTIN Mismatch – red, GSTIN Missing – purple, Duplicate – orange, Correction – blue. Colours update automatically with the status.
    5. **Previous Period (Optional):** Enable the sidebar checkbox and enter the Period Start Date. GSTR-2B invoices dated before this date that do not match Books are tagged "Previous Period" under Extra in 2B and are counted separately in the Result sheet ITC. In Excel, clearing the date in Result!C4 turns this feature OFF; changing it updates the results for the new period.
    6. **Strict Date Gap:** Fallback matching (when invoice numbers differ) is applied only if the date gap is within the "Max Date Gap" set in the sidebar.
    """)

with tab3:
    st.markdown("### About Jarvis Ultra")

st.markdown("---")
st.caption("Jarvis Ultra • (powerful reconciliation platform)")
