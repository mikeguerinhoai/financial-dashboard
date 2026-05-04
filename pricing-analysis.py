"""HOAi Voice Pricing Analysis — Short Call Impact Study.

Queries Supabase for March 2026 Voice call data, segments by duration bucket
(<10s, <30s, ≥30s), and generates a multi-sheet Excel workbook showing:
  1. Volume Analysis — per-company call counts by duration bucket
  2. CSAT by Duration — per-company CSAT dimensions across 3 buckets
  3. Billing Impact — per-company overage savings under exclusion scenarios

Output: OneDrive - Vantaca, LLC/HOAi - Documents/Voice/Finance/HOAi_Voice_Pricing_Analysis_2026-03.xlsx

Usage:
    python financial-dashboard/pricing-analysis.py
"""

import json
import os
import sys
from collections import defaultdict

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("ERROR: openpyxl not installed. Run: pip install openpyxl")
    sys.exit(1)

# Add project root to path for supabase imports
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..'))
from supabase.db import get_cursor
from supabase.queries.call_logs import _SCORE_MAP, _ALL_ERROR_REASONS

# ── Config ────────────────────────────────────────────────────────────────

START_DATE = '2026-03-01'
END_DATE = '2026-03-31'
HIGHLIGHT_COMPANY = 'ACCU'

CONFIG_PATH = os.path.join(os.path.dirname(__file__), '..', 'unified-financial-model', 'unified-financial-config.json')
OUTPUT_PATH = os.path.join(
    os.path.dirname(__file__), '..',
    'OneDrive - Vantaca, LLC', 'HOAi - Documents', 'Voice', 'Finance',
    'HOAi_Voice_Pricing_Analysis_2026-03.xlsx'
)

_ALL_ERROR_SQL = ', '.join(f"'{e}'" for e in _ALL_ERROR_REASONS)

# CSAT dimension columns in the order they appear in the JSONB
DIMENSIONS = [
    ('task_completion', 'Task Completion'),
    ('caller_identification', 'Caller ID'),
    ('call_forwarding', 'Call Forwarding'),
    ('latency_and_filler_words', 'Latency/Filler'),
    ('distortion', 'Distortion'),
    ('repetition', 'Repetition'),
    ('interruptions', 'Interruptions'),
    ('technical_failure', 'Technical Failure'),
    ('pronunciation', 'Pronunciation'),
    ('warm_ending', 'Warm Ending'),
]

# Reverse score map: text label → numeric
_REVERSE_SCORE = {v.lower().strip(): n for v, n in _SCORE_MAP.items()}

# ── Style constants (matching generate-financial.py) ──────────────────────

INDIGO = '4F46E5'
INDIGO_LIGHT = 'EEF2FF'
GREEN = '059669'
GREEN_LIGHT = 'ECFDF5'
RED = 'DC2626'
AMBER = 'D97706'
GRAY = '6B7280'
DARK = '111827'
WHITE = 'FFFFFF'
SURFACE = 'F3F4F6'
BLUE_LIGHT = 'DBEAFE'  # Highlight for ACCU

HEADER_FILL = PatternFill('solid', fgColor=INDIGO)
HEADER_FONT = Font(name='Calibri', bold=True, color=WHITE, size=10)
TITLE_FONT = Font(name='Calibri', bold=True, color=DARK, size=14)
SECTION_FONT = Font(name='Calibri', bold=True, color=INDIGO, size=12)
BODY_FONT = Font(name='Calibri', color=DARK, size=10)
MUTED_FONT = Font(name='Calibri', color=GRAY, size=9)
TOTAL_FILL = PatternFill('solid', fgColor=SURFACE)
TOTAL_FONT = Font(name='Calibri', bold=True, color=DARK, size=10)
HIGHLIGHT_FILL = PatternFill('solid', fgColor=BLUE_LIGHT)
ALT_FILL = PatternFill('solid', fgColor=SURFACE)
GOOD_FONT = Font(name='Calibri', color=GREEN, size=10, bold=True)
WARN_FONT = Font(name='Calibri', color=AMBER, size=10, bold=True)
BAD_FONT = Font(name='Calibri', color=RED, size=10, bold=True)

THIN_BORDER = Border(bottom=Side(style='thin', color='E5E7EB'))
THICK_BORDER = Border(
    top=Side(style='medium', color=INDIGO),
    bottom=Side(style='medium', color=INDIGO),
)

FMT_USD = '#,##0.00'
FMT_PCT = '0.0%'
FMT_NUM = '#,##0'
FMT_NUM2 = '0.00'


def _apply_header_row(ws, row, col_count):
    for c in range(1, col_count + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)


def _apply_total_row(ws, row, col_count):
    for c in range(1, col_count + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = TOTAL_FILL
        cell.font = TOTAL_FONT
        cell.border = THICK_BORDER


def _auto_width(ws, min_width=10, max_width=30):
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = min(max(max_len + 2, min_width), max_width)


def _highlight_row(ws, row, col_count, fill):
    for c in range(1, col_count + 1):
        ws.cell(row=row, column=c).fill = fill


def _score_to_numeric(text_val):
    """Convert a CSAT text label or numeric string to a float score (1-7)."""
    if text_val is None:
        return None
    s = str(text_val).strip()
    # Try numeric first
    try:
        v = float(s)
        if 1 <= v <= 7:
            return v
        return None
    except ValueError:
        pass
    # Try text label
    return _REVERSE_SCORE.get(s.lower())


# ── Data fetching ─────────────────────────────────────────────────────────

def fetch_volume_data():
    """Query A: Volume by duration bucket per company."""
    print('  Fetching volume data...')
    with get_cursor() as cur:
        cur.execute(f"""
            SELECT
              mc.name AS company_name,
              COUNT(*) AS total_calls,
              COUNT(*) FILTER (WHERE cl.ended_reason IN ({_ALL_ERROR_SQL})) AS error_calls,
              COUNT(*) FILTER (WHERE EXTRACT(EPOCH FROM (cl.end_time - cl.start_time)) < 10) AS calls_under_10s,
              COUNT(*) FILTER (WHERE EXTRACT(EPOCH FROM (cl.end_time - cl.start_time)) < 30) AS calls_under_30s,
              COUNT(*) FILTER (WHERE EXTRACT(EPOCH FROM (cl.end_time - cl.start_time)) >= 30) AS calls_30s_plus
            FROM call_logs cl
            JOIN management_company mc ON cl.management_company_id = mc.id
            WHERE mc.deleted_at IS NULL
              AND date(cl.start_time) >= %s AND date(cl.end_time) <= %s
              AND cl.end_time IS NOT NULL
              AND (cl.channel IS NULL OR cl.channel != 'sms')
            GROUP BY mc.name
            ORDER BY total_calls DESC
        """, (START_DATE, END_DATE))
        rows = [dict(r) for r in cur.fetchall()]
    print(f'    {len(rows)} companies, {sum(r["total_calls"] for r in rows)} total calls')
    return rows


def fetch_csat_data():
    """Query B: Raw CSAT rows with duration for dimension analysis."""
    print('  Fetching CSAT dimension data...')
    with get_cursor() as cur:
        cur.execute("""
            SELECT
              mc.name AS company_name,
              EXTRACT(EPOCH FROM (cl.end_time - cl.start_time)) AS duration_seconds,
              cl.csat_result->>'c_s_a_t _score' AS overall_score,
              cl.csat_result->'c_s_a_t by _dimension'->>'task _completion' AS task_completion,
              cl.csat_result->'c_s_a_t by _dimension'->>'caller _identification' AS caller_identification,
              cl.csat_result->'c_s_a_t by _dimension'->>'call _forwarding' AS call_forwarding,
              cl.csat_result->'c_s_a_t by _dimension'->>'latency _and _filler _words' AS latency_and_filler_words,
              cl.csat_result->'c_s_a_t by _dimension'->>'distortion' AS distortion,
              cl.csat_result->'c_s_a_t by _dimension'->>'repetition' AS repetition,
              cl.csat_result->'c_s_a_t by _dimension'->>'interruptions' AS interruptions,
              cl.csat_result->'c_s_a_t by _dimension'->>'technical _failure' AS technical_failure,
              cl.csat_result->'c_s_a_t by _dimension'->>'pronunciation' AS pronunciation,
              cl.csat_result->'c_s_a_t by _dimension'->>'warm _ending' AS warm_ending
            FROM call_logs cl
            JOIN management_company mc ON cl.management_company_id = mc.id
            WHERE mc.deleted_at IS NULL
              AND date(cl.start_time) >= %s AND date(cl.end_time) <= %s
              AND cl.end_time IS NOT NULL
              AND cl.csat_result IS NOT NULL
              AND (cl.channel IS NULL OR cl.channel != 'sms')
        """, (START_DATE, END_DATE))
        rows = [dict(r) for r in cur.fetchall()]
    print(f'    {len(rows)} calls with CSAT data')
    return rows


def load_contracts():
    """Load customer contract data from unified-financial-config.json."""
    print('  Loading contract data...')
    with open(CONFIG_PATH, 'r') as f:
        config = json.load(f)
    contracts = config.get('voice', {}).get('customer_contracts', {})
    print(f'    {len(contracts)} customer contracts loaded')
    return contracts


# ── Computation ───────────────────────────────────────────────────────────

def compute_csat_by_bucket(csat_rows):
    """Segment CSAT data into 3 buckets per company + platform-wide.

    Returns dict: { company_name: { bucket_label: { 'n': int, 'overall': float, dim1: float, ... } } }
    """
    # Group rows by company
    by_company = defaultdict(list)
    for row in csat_rows:
        by_company[row['company_name']].append(row)
    by_company['PLATFORM TOTAL'] = csat_rows

    results = {}
    for company, rows in by_company.items():
        buckets = {
            'All Calls': rows,
            'Excluding <10s': [r for r in rows if r['duration_seconds'] is not None and float(r['duration_seconds']) >= 10],
            'Excluding <30s': [r for r in rows if r['duration_seconds'] is not None and float(r['duration_seconds']) >= 30],
        }
        company_result = {}
        for label, bucket_rows in buckets.items():
            scores = {'n': len(bucket_rows)}
            # Overall CSAT
            overall_vals = [_score_to_numeric(r['overall_score']) for r in bucket_rows]
            overall_vals = [v for v in overall_vals if v is not None]
            scores['overall'] = sum(overall_vals) / len(overall_vals) if overall_vals else None

            # Each dimension
            for dim_key, _ in DIMENSIONS:
                dim_vals = [_score_to_numeric(r[dim_key]) for r in bucket_rows]
                dim_vals = [v for v in dim_vals if v is not None]
                scores[dim_key] = sum(dim_vals) / len(dim_vals) if dim_vals else None

            company_result[label] = scores
        results[company] = company_result

    return results


def _find_contract(company_name, contracts):
    """Fuzzy-match a Supabase company name to a contract key.

    Tries exact match first, then checks if either name starts with the other
    (handles 'ACCU' vs 'ACCU Inc', 'Premier Community Association Mgmt' vs
    'Premier Community Association Management', etc.)
    """
    if company_name in contracts:
        return contracts[company_name]
    cn_lower = company_name.lower()
    for key, val in contracts.items():
        kl = key.lower()
        if cn_lower.startswith(kl) or kl.startswith(cn_lower):
            return val
    return None


def compute_billing_impact(volume_data, contracts):
    """Compute per-customer billing under 3 scenarios."""
    results = []
    for row in volume_data:
        company = row['company_name']
        contract = _find_contract(company, contracts)
        if not contract or contract.get('status') != 'active':
            continue

        monthly_price = contract['carr'] / 12
        contracted = contract['contracted_calls']
        overage_rate = contract['overage_rate']
        package = contract['package']
        total = int(row['total_calls'])
        under_10 = int(row['calls_under_10s'])
        under_30 = int(row['calls_under_30s'])

        current_bill = monthly_price + max(0, total - contracted) * overage_rate
        bill_ex_10 = monthly_price + max(0, (total - under_10) - contracted) * overage_rate
        bill_ex_30 = monthly_price + max(0, (total - under_30) - contracted) * overage_rate

        results.append({
            'company': company,
            'package': package,
            'contracted_calls': contracted,
            'overage_rate': overage_rate,
            'monthly_price': monthly_price,
            'total_calls': total,
            'calls_under_10s': under_10,
            'calls_under_30s': under_30,
            'current_bill': current_bill,
            'bill_ex_10s': bill_ex_10,
            'bill_ex_30s': bill_ex_30,
            'savings_10s': current_bill - bill_ex_10,
            'savings_30s': current_bill - bill_ex_30,
            'savings_pct_10s': (current_bill - bill_ex_10) / current_bill if current_bill > 0 else 0,
            'savings_pct_30s': (current_bill - bill_ex_30) / current_bill if current_bill > 0 else 0,
        })

    results.sort(key=lambda x: x['savings_30s'], reverse=True)
    return results


# ── Sheet builders ────────────────────────────────────────────────────────

def build_volume_sheet(wb, volume_data):
    """Sheet 1: Volume Analysis."""
    ws = wb.active
    ws.title = 'Volume Analysis'
    ws.sheet_properties.tabColor = INDIGO

    ws.merge_cells('A1:I1')
    ws.cell(row=1, column=1, value='HOAi Voice — Short Call Volume Analysis').font = TITLE_FONT
    ws.cell(row=2, column=1, value=f'Period: {START_DATE} to {END_DATE}  |  Highlight: {HIGHLIGHT_COMPANY}').font = MUTED_FONT

    headers = ['Company', 'Total Calls', 'Error Calls', 'Error %',
               'Calls <10s', '% <10s', 'Calls <30s', '% <30s', 'Calls ≥30s']
    row = 4
    for i, h in enumerate(headers, 1):
        ws.cell(row=row, column=i, value=h)
    _apply_header_row(ws, row, len(headers))

    fmts = [None, FMT_NUM, FMT_NUM, FMT_PCT, FMT_NUM, FMT_PCT, FMT_NUM, FMT_PCT, FMT_NUM]

    # Platform totals accumulators
    t_total = t_error = t_u10 = t_u30 = t_30p = 0

    for vr in volume_data:
        row += 1
        total = int(vr['total_calls'])
        errors = int(vr['error_calls'])
        u10 = int(vr['calls_under_10s'])
        u30 = int(vr['calls_under_30s'])
        plus30 = int(vr['calls_30s_plus'])

        t_total += total
        t_error += errors
        t_u10 += u10
        t_u30 += u30
        t_30p += plus30

        vals = [
            vr['company_name'], total, errors,
            errors / total if total > 0 else 0,
            u10, u10 / total if total > 0 else 0,
            u30, u30 / total if total > 0 else 0,
            plus30,
        ]
        for c, (val, fmt) in enumerate(zip(vals, fmts), 1):
            cell = ws.cell(row=row, column=c, value=val)
            if fmt:
                cell.number_format = fmt
            cell.font = BODY_FONT
            cell.border = THIN_BORDER

        if vr['company_name'] == HIGHLIGHT_COMPANY:
            _highlight_row(ws, row, len(headers), HIGHLIGHT_FILL)

    # Platform totals
    row += 1
    t_vals = [
        'PLATFORM TOTAL', t_total, t_error,
        t_error / t_total if t_total > 0 else 0,
        t_u10, t_u10 / t_total if t_total > 0 else 0,
        t_u30, t_u30 / t_total if t_total > 0 else 0,
        t_30p,
    ]
    for c, (val, fmt) in enumerate(zip(t_vals, fmts), 1):
        cell = ws.cell(row=row, column=c, value=val)
        if fmt:
            cell.number_format = fmt
    _apply_total_row(ws, row, len(headers))

    _auto_width(ws)


def build_csat_sheet(wb, csat_by_bucket, volume_data):
    """Sheet 2: CSAT by Duration Bucket."""
    ws = wb.create_sheet('CSAT by Duration')
    ws.sheet_properties.tabColor = '2563EB'

    ws.merge_cells('A1:N1')
    ws.cell(row=1, column=1, value='HOAi Voice — CSAT by Duration Bucket').font = TITLE_FONT
    ws.cell(row=2, column=1, value=f'Period: {START_DATE} to {END_DATE}  |  3 rows per company: All → Excl <10s → Excl <30s').font = MUTED_FONT

    headers = ['Company', 'Bucket', 'N', 'Avg Overall CSAT'] + [label for _, label in DIMENSIONS]
    row = 4
    for i, h in enumerate(headers, 1):
        ws.cell(row=row, column=i, value=h)
    _apply_header_row(ws, row, len(headers))

    # Get sorted company list (by total calls desc), excluding platform total
    company_order = [vr['company_name'] for vr in volume_data]
    # Add companies that have CSAT but maybe weren't in volume (shouldn't happen, but safe)
    for comp in csat_by_bucket:
        if comp != 'PLATFORM TOTAL' and comp not in company_order:
            company_order.append(comp)
    company_order.append('PLATFORM TOTAL')

    bucket_labels = ['All Calls', 'Excluding <10s', 'Excluding <30s']
    group_idx = 0

    for company in company_order:
        if company not in csat_by_bucket:
            continue
        company_data = csat_by_bucket[company]
        is_highlight = company == HIGHLIGHT_COMPANY
        is_platform = company == 'PLATFORM TOTAL'
        use_alt = (group_idx % 2 == 1) and not is_highlight and not is_platform

        for bucket in bucket_labels:
            if bucket not in company_data:
                continue
            scores = company_data[bucket]
            row += 1

            vals = [
                company if bucket == bucket_labels[0] else '',
                bucket,
                scores['n'],
                scores['overall'],
            ]
            for dim_key, _ in DIMENSIONS:
                vals.append(scores.get(dim_key))

            for c, val in enumerate(vals, 1):
                cell = ws.cell(row=row, column=c, value=val)
                cell.font = BODY_FONT
                cell.border = THIN_BORDER
                if c >= 3 and val is not None:
                    cell.number_format = FMT_NUM if c == 3 else FMT_NUM2

            if is_highlight:
                _highlight_row(ws, row, len(headers), HIGHLIGHT_FILL)
            elif is_platform:
                _apply_total_row(ws, row, len(headers))
            elif use_alt:
                _highlight_row(ws, row, len(headers), ALT_FILL)

        group_idx += 1

    _auto_width(ws)


def build_billing_sheet(wb, billing_data):
    """Sheet 3: Billing Impact."""
    ws = wb.create_sheet('Billing Impact')
    ws.sheet_properties.tabColor = '059669'

    ws.merge_cells('A1:N1')
    ws.cell(row=1, column=1, value='HOAi Voice — Billing Impact of Short Call Exclusion').font = TITLE_FONT
    ws.cell(row=2, column=1, value=f'Period: {START_DATE} to {END_DATE}  |  Sorted by Savings (30s) DESC').font = MUTED_FONT

    headers = ['Company', 'Package', 'Contracted', 'Overage Rate', 'Total Calls',
               'Calls <10s', 'Calls <30s', 'Current Bill', 'Bill ex-10s',
               'Bill ex-30s', 'Savings (10s)', 'Savings (30s)', 'Savings % (10s)', 'Savings % (30s)']
    row = 4
    for i, h in enumerate(headers, 1):
        ws.cell(row=row, column=i, value=h)
    _apply_header_row(ws, row, len(headers))

    fmts = [None, None, FMT_NUM, FMT_USD, FMT_NUM, FMT_NUM, FMT_NUM,
            FMT_USD, FMT_USD, FMT_USD, FMT_USD, FMT_USD, FMT_PCT, FMT_PCT]

    # Accumulators for platform totals
    t = defaultdict(float)

    for br in billing_data:
        row += 1
        vals = [
            br['company'], br['package'], br['contracted_calls'], br['overage_rate'],
            br['total_calls'], br['calls_under_10s'], br['calls_under_30s'],
            br['current_bill'], br['bill_ex_10s'], br['bill_ex_30s'],
            br['savings_10s'], br['savings_30s'],
            br['savings_pct_10s'], br['savings_pct_30s'],
        ]
        for c, (val, fmt) in enumerate(zip(vals, fmts), 1):
            cell = ws.cell(row=row, column=c, value=val)
            if fmt:
                cell.number_format = fmt
            cell.font = BODY_FONT
            cell.border = THIN_BORDER

        # Green font for savings columns
        for sc in [11, 12]:
            cell = ws.cell(row=row, column=sc)
            if cell.value and cell.value > 0:
                cell.font = GOOD_FONT

        if br['company'] == HIGHLIGHT_COMPANY:
            _highlight_row(ws, row, len(headers), HIGHLIGHT_FILL)
            # Re-apply green font on savings after highlight
            for sc in [11, 12]:
                cell = ws.cell(row=row, column=sc)
                if cell.value and cell.value > 0:
                    cell.font = GOOD_FONT

        # Accumulate totals
        for key in ['total_calls', 'calls_under_10s', 'calls_under_30s',
                     'current_bill', 'bill_ex_10s', 'bill_ex_30s',
                     'savings_10s', 'savings_30s']:
            t[key] += br[key]

    # Platform totals row
    row += 1
    total_bill = t['current_bill']
    t_vals = [
        'PLATFORM TOTAL', '', '', '', int(t['total_calls']),
        int(t['calls_under_10s']), int(t['calls_under_30s']),
        t['current_bill'], t['bill_ex_10s'], t['bill_ex_30s'],
        t['savings_10s'], t['savings_30s'],
        t['savings_10s'] / total_bill if total_bill > 0 else 0,
        t['savings_30s'] / total_bill if total_bill > 0 else 0,
    ]
    for c, (val, fmt) in enumerate(zip(t_vals, fmts), 1):
        cell = ws.cell(row=row, column=c, value=val)
        if fmt and val is not None and val != '':
            cell.number_format = fmt
    _apply_total_row(ws, row, len(headers))

    _auto_width(ws)


# ── Main ──────────────────────────────────────────────────────────────────

def main():
    print('[pricing-analysis] Starting...')
    print(f'  Period: {START_DATE} to {END_DATE}')
    print(f'  Highlight: {HIGHLIGHT_COMPANY}')

    # Fetch data
    volume_data = fetch_volume_data()
    csat_rows = fetch_csat_data()
    contracts = load_contracts()

    # Compute
    print('  Computing CSAT by duration bucket...')
    csat_by_bucket = compute_csat_by_bucket(csat_rows)
    print(f'    {len(csat_by_bucket)} companies with CSAT data')

    print('  Computing billing impact...')
    billing_data = compute_billing_impact(volume_data, contracts)
    print(f'    {len(billing_data)} companies with contracts')

    # Build Excel
    print('  Building Excel workbook...')
    wb = Workbook()
    build_volume_sheet(wb, volume_data)
    build_csat_sheet(wb, csat_by_bucket, volume_data)
    build_billing_sheet(wb, billing_data)

    wb.save(OUTPUT_PATH)
    size_kb = os.path.getsize(OUTPUT_PATH) / 1024
    print(f'  Output: {OUTPUT_PATH}')
    print(f'  Size: {size_kb:.1f} KB')
    print(f'  Sheets: {len(wb.sheetnames)} — {", ".join(wb.sheetnames)}')
    print('  Done.')


if __name__ == '__main__':
    main()
