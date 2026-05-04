"""HOAi Combined Financial Dashboard — Excel Generator.

Reads data/financial-data.json and writes a multi-sheet Excel workbook
to output/HOAi_Financial_Dashboard.xlsx.

Sheets:
    1. Executive Summary — KPI cards + combined P&L
    2. Voice P&L — per-company voice financials
    3. SMS P&L — per-company SMS financials
    4. COGS Deep Dive — LLM model breakdown + cost components
    5. LLM Reconciliation — provider vs Supabase comparison
    6. What-If — margin grids for Voice (package × volume) and SMS (tier × volume)
    7. Daily Ops — daily volume + cost trend

Usage:
    python financial-dashboard/generate-financial.py
"""

import json
import os
import sys
from datetime import datetime

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
    from openpyxl.utils import get_column_letter
except ImportError:
    print("ERROR: openpyxl not installed. Run: pip install openpyxl")
    sys.exit(1)

DATA_PATH = os.path.join(os.path.dirname(__file__), 'data', 'financial-data.json')
OUTPUT_DIR = os.path.join(os.path.dirname(__file__), 'output')
OUTPUT_PATH = os.path.join(OUTPUT_DIR, 'HOAi_Financial_Dashboard.xlsx')

# ── Style constants ────────────────────────────────────────────────────────

INDIGO = '4F46E5'
INDIGO_LIGHT = 'EEF2FF'
GREEN = '059669'
GREEN_LIGHT = 'ECFDF5'
RED = 'DC2626'
RED_LIGHT = 'FEF2F2'
AMBER = 'D97706'
GRAY = '6B7280'
DARK = '111827'
WHITE = 'FFFFFF'
SURFACE = 'F3F4F6'

HEADER_FILL = PatternFill('solid', fgColor=INDIGO)
HEADER_FONT = Font(name='Calibri', bold=True, color=WHITE, size=10)
SUBHEADER_FILL = PatternFill('solid', fgColor=INDIGO_LIGHT)
SUBHEADER_FONT = Font(name='Calibri', bold=True, color=INDIGO, size=10)
TITLE_FONT = Font(name='Calibri', bold=True, color=DARK, size=14)
SECTION_FONT = Font(name='Calibri', bold=True, color=INDIGO, size=12)
BODY_FONT = Font(name='Calibri', color=DARK, size=10)
MUTED_FONT = Font(name='Calibri', color=GRAY, size=9)
GOOD_FONT = Font(name='Calibri', color=GREEN, size=10, bold=True)
BAD_FONT = Font(name='Calibri', color=RED, size=10, bold=True)
WARN_FONT = Font(name='Calibri', color=AMBER, size=10, bold=True)
GOOD_FILL = PatternFill('solid', fgColor=GREEN_LIGHT)
BAD_FILL = PatternFill('solid', fgColor=RED_LIGHT)
TOTAL_FILL = PatternFill('solid', fgColor=SURFACE)
TOTAL_FONT = Font(name='Calibri', bold=True, color=DARK, size=10)
THIN_BORDER = Border(
    bottom=Side(style='thin', color='E5E7EB'),
)
THICK_BORDER = Border(
    top=Side(style='medium', color=INDIGO),
    bottom=Side(style='medium', color=INDIGO),
)

FMT_USD = '#,##0.00'
FMT_USD4 = '#,##0.0000'
FMT_PCT = '0.0%'
FMT_PCT1 = '0.0"%"'
FMT_NUM = '#,##0'
FMT_NUM2 = '#,##0.00'


def _apply_header_row(ws, row, col_count):
    """Style a header row with indigo fill."""
    for c in range(1, col_count + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)


def _apply_total_row(ws, row, col_count):
    """Style a totals row."""
    for c in range(1, col_count + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = TOTAL_FILL
        cell.font = TOTAL_FONT
        cell.border = THICK_BORDER


def _auto_width(ws, min_width=10, max_width=30):
    """Auto-fit column widths based on content."""
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = min(max(max_len + 2, min_width), max_width)


def _margin_font(margin_pct):
    """Return font based on margin health."""
    if margin_pct >= 60:
        return GOOD_FONT
    if margin_pct >= 40:
        return WARN_FONT
    return BAD_FONT


def _write_kpi(ws, row, col, label, value, fmt=None):
    """Write a KPI label + value pair."""
    ws.cell(row=row, column=col, value=label).font = MUTED_FONT
    cell = ws.cell(row=row + 1, column=col, value=value)
    cell.font = Font(name='Calibri', bold=True, color=INDIGO, size=16)
    if fmt:
        cell.number_format = fmt


# ── Sheet builders ─────────────────────────────────────────────────────────

def build_exec_summary(wb, data):
    """Sheet 1: Executive Summary."""
    ws = wb.active
    ws.title = 'Executive Summary'
    ws.sheet_properties.tabColor = INDIGO

    cp = data.get('combined_pl', {})
    vt = data.get('voice_pl', {}).get('totals', {})
    st = data.get('sms_pl', {}).get('totals', {})
    period = data.get('period', {})

    # Title
    ws.merge_cells('A1:F1')
    ws.cell(row=1, column=1, value='HOAi Combined Financial Dashboard').font = TITLE_FONT
    ws.cell(row=2, column=1,
            value=f"Period: {period.get('start', '?')} to {period.get('end', '?')}  |  Generated: {data.get('generated_at', '')[:19]}").font = MUTED_FONT

    if not data.get('vapi_data_available', False):
        ws.cell(row=3, column=1,
                value='Note: Voice COGS = LLM costs only (Vapi infra data not yet synced — run: npm run sync:full)').font = Font(
                    name='Calibri', italic=True, color=AMBER, size=9)
    else:
        ws.cell(row=3, column=1,
                value='Voice COGS includes full Vapi breakdown (LLM + TTS + STT + Transport + Fee)').font = Font(
                    name='Calibri', italic=True, color=GREEN, size=9)

    # KPI cards (row 5-6)
    row = 5
    _write_kpi(ws, row, 1, 'Total Revenue', cp.get('total_revenue', 0), FMT_USD)
    _write_kpi(ws, row, 2, 'Total COGS', cp.get('total_cogs', 0), FMT_USD)
    _write_kpi(ws, row, 3, 'Gross Profit', cp.get('total_gross_profit', 0), FMT_USD)
    _write_kpi(ws, row, 4, 'Blended Margin', cp.get('blended_margin_pct', 0) / 100, FMT_PCT)
    _write_kpi(ws, row, 5, 'Voice Calls', int(vt.get('calls', 0)), FMT_NUM)
    _write_kpi(ws, row, 6, 'SMS Convos', int(st.get('convos', 0)), FMT_NUM)

    # Avg cost per call KPI (row 8)
    voice_net = int(vt.get('calls', 0)) - int(vt.get('errors', 0))
    avg_cpc = float(vt.get('cogs', 0)) / voice_net if voice_net > 0 else 0
    _write_kpi(ws, 8, 1, 'Avg Voice $/Call', avg_cpc, FMT_USD4)
    if data.get('vapi_data_available'):
        vapi_cost_total = float(vt.get('vapi_cost', 0))
        avg_vapi = vapi_cost_total / voice_net if voice_net > 0 else 0
        _write_kpi(ws, 8, 2, 'Avg Vapi $/Call', avg_vapi, FMT_USD4)

    # Combined P&L table
    row = 9
    ws.cell(row=row, column=1, value='Combined P&L').font = SECTION_FONT
    row += 1
    headers = ['Line Item', 'Voice', 'SMS', 'Combined']
    for i, h in enumerate(headers, 1):
        ws.cell(row=row, column=i, value=h)
    _apply_header_row(ws, row, len(headers))

    rows_data = [
        ('Revenue', cp.get('voice_revenue', 0), cp.get('sms_revenue', 0), cp.get('total_revenue', 0)),
        ('COGS', cp.get('voice_cogs', 0), cp.get('sms_cogs', 0), cp.get('total_cogs', 0)),
        ('Gross Profit', cp.get('voice_revenue', 0) - cp.get('voice_cogs', 0),
         cp.get('sms_revenue', 0) - cp.get('sms_cogs', 0), cp.get('total_gross_profit', 0)),
    ]
    for r_data in rows_data:
        row += 1
        ws.cell(row=row, column=1, value=r_data[0]).font = BODY_FONT
        for c in range(1, 4):
            cell = ws.cell(row=row, column=c + 1, value=r_data[c])
            cell.number_format = FMT_USD
            cell.font = BODY_FONT

    # Margin row
    row += 1
    ws.cell(row=row, column=1, value='Margin %').font = TOTAL_FONT
    v_margin = ((cp.get('voice_revenue', 0) - cp.get('voice_cogs', 0)) / cp.get('voice_revenue', 1) * 100) if cp.get('voice_revenue', 0) > 0 else 0
    s_margin = ((cp.get('sms_revenue', 0) - cp.get('sms_cogs', 0)) / cp.get('sms_revenue', 1) * 100) if cp.get('sms_revenue', 0) > 0 else 0
    for c, val in enumerate([v_margin, s_margin, cp.get('blended_margin_pct', 0)], 2):
        cell = ws.cell(row=row, column=c, value=val / 100)
        cell.number_format = FMT_PCT
        cell.font = _margin_font(val)
    _apply_total_row(ws, row, len(headers))

    # Revenue mix
    row += 2
    ws.cell(row=row, column=1, value='Revenue Mix').font = SECTION_FONT
    row += 1
    ws.cell(row=row, column=1, value='Voice % of Revenue').font = BODY_FONT
    ws.cell(row=row, column=2, value=cp.get('voice_pct_of_revenue', 0) / 100).number_format = FMT_PCT
    row += 1
    ws.cell(row=row, column=1, value='SMS % of Revenue').font = BODY_FONT
    ws.cell(row=row, column=2, value=cp.get('sms_pct_of_revenue', 0) / 100).number_format = FMT_PCT

    # Alerts
    alerts = data.get('alerts', [])
    if alerts:
        row += 2
        ws.cell(row=row, column=1, value=f'Alerts ({len(alerts)})').font = SECTION_FONT
        for alert in alerts:
            row += 1
            severity = alert.get('severity', 'warning').upper()
            cell = ws.cell(row=row, column=1, value=f"[{severity}] {alert.get('message', '')}")
            cell.font = BAD_FONT if severity == 'CRITICAL' else WARN_FONT

    _auto_width(ws)


def build_voice_pl(wb, data):
    """Sheet 2: Voice P&L."""
    ws = wb.create_sheet('Voice P&L')
    ws.sheet_properties.tabColor = '2563EB'

    voice = data.get('voice_pl', {})
    companies = voice.get('per_company', [])

    # Header
    ws.cell(row=1, column=1, value='Voice P&L — Per Company').font = TITLE_FONT
    ws.cell(row=2, column=1,
            value=f"Period: {data.get('period', {}).get('start', '')} to {data.get('period', {}).get('end', '')}").font = MUTED_FONT

    if not data.get('vapi_data_available'):
        ws.cell(row=3, column=1,
                value='COGS = LLM costs only. Vapi infra (TTS, STT, transport) not yet available. Run: npm run sync:full').font = Font(
                    name='Calibri', italic=True, color=AMBER, size=9)
    else:
        ws.cell(row=3, column=1,
                value='Full Vapi cost breakdown included: LLM + TTS + STT + Transport + Vapi Fee + Platform AI').font = Font(
                    name='Calibri', italic=True, color=GREEN, size=9)

    # Table — columns depend on whether Vapi data is available
    row = 5
    has_vapi = data.get('vapi_data_available', False)

    if has_vapi:
        headers = ['Company', 'Package', 'Total Calls', 'Errors', 'Net Calls',
                   'Vapi Total', 'LLM', 'TTS', 'STT', 'Transport', 'Vapi Fee',
                   'Platform AI', 'Total COGS', 'Revenue', 'Gross Profit', 'Margin %', '$/Call']
        fmts = [None, None, FMT_NUM, FMT_NUM, FMT_NUM,
                FMT_USD4, FMT_USD4, FMT_USD4, FMT_USD4, FMT_USD4, FMT_USD4,
                FMT_USD4, FMT_USD4, FMT_USD, FMT_USD, FMT_PCT, FMT_USD4]
        margin_col = 16
    else:
        headers = ['Company', 'Package', 'Total Calls', 'Errors', 'Net Calls',
                   'AI Cost', 'Total COGS', 'Revenue', 'Gross Profit', 'Margin %', '$/Call']
        fmts = [None, None, FMT_NUM, FMT_NUM, FMT_NUM, FMT_USD4, FMT_USD4,
                FMT_USD, FMT_USD, FMT_PCT, FMT_USD4]
        margin_col = 10

    for i, h in enumerate(headers, 1):
        ws.cell(row=row, column=i, value=h)
    _apply_header_row(ws, row, len(headers))

    for co in companies:
        row += 1
        if has_vapi:
            vals = [
                co['company_name'],
                co.get('package') or '—',
                co.get('total_calls', 0),
                co.get('error_calls', 0),
                co.get('net_calls', 0),
                co.get('vapi_cost_total', 0),
                co.get('vapi_cost_llm', 0),
                co.get('vapi_cost_tts', 0),
                co.get('vapi_cost_stt', 0),
                co.get('vapi_cost_transport', 0),
                co.get('vapi_cost_fee', 0),
                co.get('platform_ai_cost_usd', 0),
                co.get('total_cogs_usd', 0),
                co.get('revenue_usd', 0),
                co.get('gross_profit_usd', 0),
                co.get('margin_pct', 0) / 100 if co.get('revenue_usd', 0) > 0 else 0,
                co.get('cost_per_call', 0),
            ]
        else:
            vals = [
                co['company_name'],
                co.get('package') or '—',
                co.get('total_calls', 0),
                co.get('error_calls', 0),
                co.get('net_calls', 0),
                co.get('platform_ai_cost_usd', co.get('ai_cost_usd', 0)),
                co.get('total_cogs_usd', 0),
                co.get('revenue_usd', 0),
                co.get('gross_profit_usd', 0),
                co.get('margin_pct', 0) / 100 if co.get('revenue_usd', 0) > 0 else 0,
                co.get('cost_per_call', 0),
            ]

        for c, (val, fmt) in enumerate(zip(vals, fmts), 1):
            cell = ws.cell(row=row, column=c, value=val)
            if fmt:
                cell.number_format = fmt
            cell.font = BODY_FONT
            cell.border = THIN_BORDER

        # Highlight test companies
        if co.get('is_test'):
            ws.cell(row=row, column=1).font = MUTED_FONT

        # Color margin
        margin = co.get('margin_pct', 0)
        if co.get('revenue_usd', 0) > 0:
            ws.cell(row=row, column=margin_col).font = _margin_font(margin)

    # Totals row
    totals = voice.get('totals', {})
    row += 1
    net = int(totals.get('calls', 0)) - int(totals.get('errors', 0))
    rev = float(totals.get('revenue', 0))
    cogs = float(totals.get('cogs', 0))
    vapi_t = float(totals.get('vapi_cost', 0))
    ai_t = float(totals.get('ai_cost', 0))
    profit = rev - cogs
    margin = (profit / rev * 100) if rev > 0 else 0

    if has_vapi:
        t_vals = ['TOTAL', '', int(totals.get('calls', 0)), int(totals.get('errors', 0)), net,
                  vapi_t, '', '', '', '', '', ai_t, cogs, rev, profit,
                  margin / 100, cogs / net if net > 0 else 0]
    else:
        t_vals = ['TOTAL', '', int(totals.get('calls', 0)), int(totals.get('errors', 0)), net,
                  ai_t, cogs, rev, profit, margin / 100, cogs / net if net > 0 else 0]

    for c, (val, fmt) in enumerate(zip(t_vals, fmts), 1):
        cell = ws.cell(row=row, column=c, value=val)
        if fmt and val is not None and val != '':
            cell.number_format = fmt
    _apply_total_row(ws, row, len(headers))

    _auto_width(ws)


def build_sms_pl(wb, data):
    """Sheet 3: SMS P&L."""
    ws = wb.create_sheet('SMS P&L')
    ws.sheet_properties.tabColor = '0D9488'

    sms = data.get('sms_pl', {})
    companies = sms.get('per_company', [])

    ws.cell(row=1, column=1, value='SMS P&L — Per Company').font = TITLE_FONT
    ws.cell(row=2, column=1,
            value=f"Period: {data.get('period', {}).get('start', '')} to {data.get('period', {}).get('end', '')}").font = MUTED_FONT

    row = 4
    headers = ['Company', 'Tier', 'Convos', 'Messages', 'AI Cost', 'Twilio COGS',
               'Fixed COGS', 'Total COGS', 'Revenue', 'Gross Profit', 'Margin %', '$/Convo']
    for i, h in enumerate(headers, 1):
        ws.cell(row=row, column=i, value=h)
    _apply_header_row(ws, row, len(headers))

    fmts = [None, None, FMT_NUM, FMT_NUM, FMT_USD4, FMT_USD4, FMT_USD, FMT_USD4,
            FMT_USD, FMT_USD, FMT_PCT, FMT_USD4]

    for co in companies:
        row += 1
        margin_raw = co.get('margin_pct', 0) / 100 if co.get('revenue_usd', 0) > 0 else 0
        vals = [
            co['company_name'], co.get('tier') or '—',
            co.get('conversations', 0), co.get('messages', 0),
            co.get('ai_cost_usd', 0), co.get('twilio_cogs_usd', 0),
            co.get('fixed_cogs_usd', 0), co.get('total_cogs_usd', 0),
            co.get('revenue_usd', 0), co.get('gross_profit_usd', 0),
            margin_raw, co.get('cost_per_convo', 0),
        ]
        for c, (val, fmt) in enumerate(zip(vals, fmts), 1):
            cell = ws.cell(row=row, column=c, value=val)
            if fmt:
                cell.number_format = fmt
            cell.font = BODY_FONT
            cell.border = THIN_BORDER
        if co.get('is_test'):
            ws.cell(row=row, column=1).font = MUTED_FONT
        if co.get('revenue_usd', 0) > 0:
            ws.cell(row=row, column=11).font = _margin_font(co.get('margin_pct', 0))

    # Totals
    totals = sms.get('totals', {})
    row += 1
    rev = float(totals.get('revenue', 0))
    cogs = float(totals.get('cogs', 0))
    profit = rev - cogs
    margin = (profit / rev * 100) if rev > 0 else 0
    t_vals = ['TOTAL', '', int(totals.get('convos', 0)), '', float(totals.get('ai_cost', 0)),
              '', '', cogs, rev, profit, margin / 100,
              cogs / int(totals.get('convos', 1)) if int(totals.get('convos', 0)) > 0 else 0]
    t_fmts = [None, None, FMT_NUM, None, FMT_USD4, None, None, FMT_USD4,
              FMT_USD, FMT_USD, FMT_PCT, FMT_USD4]
    for c, (val, fmt) in enumerate(zip(t_vals, t_fmts), 1):
        cell = ws.cell(row=row, column=c, value=val)
        if fmt and val is not None and val != '':
            cell.number_format = fmt
    _apply_total_row(ws, row, len(headers))

    _auto_width(ws)


def build_cogs_deep_dive(wb, data):
    """Sheet 4: COGS Deep Dive — model breakdown."""
    ws = wb.create_sheet('COGS Deep Dive')
    ws.sheet_properties.tabColor = '7C3AED'

    ws.cell(row=1, column=1, value='COGS Deep Dive — LLM Model Breakdown').font = TITLE_FONT

    models = data.get('combined_models', [])
    if not models:
        ws.cell(row=3, column=1, value='No model data available.').font = MUTED_FONT
        return

    row = 3
    headers = ['Model', 'Invocations', 'Prompt Tokens', 'Completion Tokens',
               'Total Tokens', 'Cost ($)', '% of Total']
    for i, h in enumerate(headers, 1):
        ws.cell(row=row, column=i, value=h)
    _apply_header_row(ws, row, len(headers))

    fmts = [None, FMT_NUM, FMT_NUM, FMT_NUM, FMT_NUM, FMT_USD4, FMT_PCT]
    total_cost = sum(m.get('cost', 0) for m in models)

    for m in models:
        row += 1
        pct = (m.get('cost', 0) / total_cost) if total_cost > 0 else 0
        vals = [m.get('model', '?'), m.get('invocations', 0), m.get('prompt_tokens', 0),
                m.get('completion_tokens', 0), m.get('total_tokens', 0),
                m.get('cost', 0), pct]
        for c, (val, fmt) in enumerate(zip(vals, fmts), 1):
            cell = ws.cell(row=row, column=c, value=val)
            if fmt:
                cell.number_format = fmt
            cell.font = BODY_FONT
            cell.border = THIN_BORDER

    # Total row
    row += 1
    ws.cell(row=row, column=1, value='TOTAL').font = TOTAL_FONT
    ws.cell(row=row, column=2, value=sum(m.get('invocations', 0) for m in models)).number_format = FMT_NUM
    ws.cell(row=row, column=6, value=total_cost).number_format = FMT_USD4
    ws.cell(row=row, column=7, value=1).number_format = FMT_PCT
    _apply_total_row(ws, row, len(headers))

    # Voice vs SMS cost split
    row += 2
    ws.cell(row=row, column=1, value='Cost by Channel').font = SECTION_FONT
    row += 1
    voice_cost = float((data.get('voice_costs') or {}).get('aggregate', {}).get('total_cost_usd', 0))
    sms_cost = float((data.get('sms_costs') or {}).get('aggregate', {}).get('total_cost_usd', 0))
    for label, cost in [('Voice LLM Cost', voice_cost), ('SMS LLM Cost', sms_cost)]:
        ws.cell(row=row, column=1, value=label).font = BODY_FONT
        ws.cell(row=row, column=2, value=cost).number_format = FMT_USD4
        pct = cost / total_cost if total_cost > 0 else 0
        ws.cell(row=row, column=3, value=pct).number_format = FMT_PCT
        row += 1

    # Vapi cost component waterfall (when available)
    vapi_data = data.get('vapi_costs')
    if vapi_data and data.get('vapi_data_available'):
        vt = vapi_data.get('totals', {})
        vapi_total = float(vt.get('cost_total', 0))

        row += 1
        ws.cell(row=row, column=1, value='Voice Infrastructure (Vapi) Breakdown').font = SECTION_FONT
        row += 1
        wf_headers = ['Component', 'Cost ($)', '% of Total']
        for i, h in enumerate(wf_headers, 1):
            ws.cell(row=row, column=i, value=h)
        _apply_header_row(ws, row, len(wf_headers))

        components = [
            ('LLM (conversation AI)', float(vt.get('cost_llm', 0))),
            ('TTS (text-to-speech)', float(vt.get('cost_tts', 0))),
            ('STT (speech-to-text)', float(vt.get('cost_stt', 0))),
            ('Transport (telephony)', float(vt.get('cost_transport', 0))),
            ('Vapi Platform Fee', float(vt.get('cost_vapi_fee', 0))),
            ('Platform AI (proposals)', voice_cost),
        ]
        grand_total = vapi_total + voice_cost

        for label, cost in components:
            row += 1
            ws.cell(row=row, column=1, value=label).font = BODY_FONT
            ws.cell(row=row, column=2, value=cost).number_format = FMT_USD4
            pct = cost / grand_total if grand_total > 0 else 0
            ws.cell(row=row, column=3, value=pct).number_format = FMT_PCT
            ws.cell(row=row, column=1).border = THIN_BORDER

        # Total row
        row += 1
        ws.cell(row=row, column=1, value='TOTAL Voice COGS').font = TOTAL_FONT
        ws.cell(row=row, column=2, value=grand_total).number_format = FMT_USD4
        ws.cell(row=row, column=3, value=1).number_format = FMT_PCT
        _apply_total_row(ws, row, len(wf_headers))

        # Summary stats
        row += 1
        matched = vapi_data.get('matched', 0)
        unmatched = vapi_data.get('unmatched', 0)
        total_vapi = vapi_data.get('total_calls', 0)
        ws.cell(row=row, column=1,
                value=f"Vapi: {total_vapi} calls loaded, {matched} matched, {unmatched} unmatched").font = MUTED_FONT

    _auto_width(ws)


def build_reconciliation(wb, data):
    """Sheet 5: LLM Reconciliation."""
    ws = wb.create_sheet('LLM Reconciliation')
    ws.sheet_properties.tabColor = 'EA580C'

    recon = data.get('reconciliation', {})
    ws.cell(row=1, column=1, value='LLM Cost Reconciliation — Provider vs Supabase').font = TITLE_FONT

    if not recon.get('available'):
        ws.cell(row=3, column=1,
                value='Not configured. Add OPENAI_ADMIN_API_KEY and ANTHROPIC_ADMIN_API_KEY to .env to enable.').font = MUTED_FONT
        ws.cell(row=4, column=1,
                value='This sheet will auto-populate on next refresh once keys are set.').font = MUTED_FONT
        return

    row = 3
    ws.cell(row=row, column=1, value='Summary').font = SECTION_FONT
    row += 1
    for label, val, fmt in [
        ('Provider Total', recon.get('total_provider_usd', 0), FMT_USD),
        ('Supabase Total', recon.get('total_supabase_usd', 0), FMT_USD),
        ('Discrepancy ($)', recon.get('discrepancy_usd', 0), FMT_USD),
        ('Discrepancy (%)', recon.get('discrepancy_pct', 0) / 100, FMT_PCT),
    ]:
        ws.cell(row=row, column=1, value=label).font = BODY_FONT
        cell = ws.cell(row=row, column=2, value=val)
        cell.number_format = fmt
        row += 1

    # Per-provider breakdown
    for prov_name, prov_data in recon.get('providers', {}).items():
        row += 1
        ws.cell(row=row, column=1, value=f'{prov_name.title()} Breakdown').font = SECTION_FONT
        row += 1
        headers = ['Model', 'Cost ($)']
        for i, h in enumerate(headers, 1):
            ws.cell(row=row, column=i, value=h)
        _apply_header_row(ws, row, len(headers))

        for model, cost in prov_data.get('by_model', {}).items():
            row += 1
            ws.cell(row=row, column=1, value=model).font = BODY_FONT
            ws.cell(row=row, column=2, value=cost).number_format = FMT_USD4

    _auto_width(ws)


def build_what_if(wb, data):
    """Sheet 6: What-If Projector — margin grids."""
    ws = wb.create_sheet('What-If')
    ws.sheet_properties.tabColor = '0891B2'

    ws.cell(row=1, column=1, value='What-If Projector — Margin Sensitivity').font = TITLE_FONT

    # Voice margin grid
    row = 3
    ws.cell(row=row, column=1, value='Voice: Package × Volume').font = SECTION_FONT
    row += 1
    v_headers = ['Package', 'Volume', 'Calls', 'Revenue', 'COGS', 'Profit', 'Margin %', '$/Call']
    for i, h in enumerate(v_headers, 1):
        ws.cell(row=row, column=i, value=h)
    _apply_header_row(ws, row, len(v_headers))
    v_fmts = [None, None, FMT_NUM, FMT_USD, FMT_USD4, FMT_USD, FMT_PCT, FMT_USD4]

    for entry in data.get('voice_margin_grid', []):
        row += 1
        vals = [entry['package'], entry['volume_label'], entry['volume'],
                entry['revenue'], entry['cogs'], entry['gross_profit'],
                entry['margin_pct'] / 100, entry['cost_per_call']]
        for c, (val, fmt) in enumerate(zip(vals, v_fmts), 1):
            cell = ws.cell(row=row, column=c, value=val)
            if fmt:
                cell.number_format = fmt
            cell.font = BODY_FONT
            cell.border = THIN_BORDER
        ws.cell(row=row, column=7).font = _margin_font(entry['margin_pct'])

    # SMS margin grid
    row += 2
    ws.cell(row=row, column=1, value='SMS: Tier × Volume').font = SECTION_FONT
    row += 1
    s_headers = ['Tier', 'Volume', 'Convos', 'Revenue', 'Twilio COGS', 'AI COGS',
                 'Fixed COGS', 'Total COGS', 'Profit', 'Margin %']
    for i, h in enumerate(s_headers, 1):
        ws.cell(row=row, column=i, value=h)
    _apply_header_row(ws, row, len(s_headers))
    s_fmts = [None, None, FMT_NUM, FMT_USD, FMT_USD4, FMT_USD4, FMT_USD, FMT_USD4, FMT_USD, FMT_PCT]

    for entry in data.get('sms_margin_grid', []):
        row += 1
        vals = [entry['tier'], entry['volume_label'], entry['volume'],
                entry['revenue'], entry['twilio_cogs'], entry['ai_cogs'],
                entry['fixed_cogs'], entry['total_cogs'], entry['gross_profit'],
                entry['margin_pct'] / 100]
        for c, (val, fmt) in enumerate(zip(vals, s_fmts), 1):
            cell = ws.cell(row=row, column=c, value=val)
            if fmt:
                cell.number_format = fmt
            cell.font = BODY_FONT
            cell.border = THIN_BORDER
        ws.cell(row=row, column=10).font = _margin_font(entry['margin_pct'])

    _auto_width(ws)


def build_daily_ops(wb, data):
    """Sheet 7: Daily Ops — daily trends."""
    ws = wb.create_sheet('Daily Ops')
    ws.sheet_properties.tabColor = '059669'

    ws.cell(row=1, column=1, value='Daily Operations — Volume & Cost Trends').font = TITLE_FONT

    trends = data.get('daily_trends', [])
    if not trends:
        ws.cell(row=3, column=1, value='No daily trend data available.').font = MUTED_FONT
        return

    row = 3
    headers = ['Date', 'Voice Calls', 'SMS Convos', 'Voice AI Cost', 'SMS AI Cost', 'Total AI Cost']
    for i, h in enumerate(headers, 1):
        ws.cell(row=row, column=i, value=h)
    _apply_header_row(ws, row, len(headers))

    fmts = [None, FMT_NUM, FMT_NUM, FMT_USD4, FMT_USD4, FMT_USD4]
    total_vc = total_sc = total_vac = total_sac = total_tac = 0

    for day in trends:
        row += 1
        vals = [day['date'], day.get('voice_calls', 0), day.get('sms_convos', 0),
                day.get('voice_ai_cost', 0), day.get('sms_ai_cost', 0),
                day.get('total_ai_cost', 0)]
        for c, (val, fmt) in enumerate(zip(vals, fmts), 1):
            cell = ws.cell(row=row, column=c, value=val)
            if fmt:
                cell.number_format = fmt
            cell.font = BODY_FONT
            cell.border = THIN_BORDER
        total_vc += day.get('voice_calls', 0)
        total_sc += day.get('sms_convos', 0)
        total_vac += day.get('voice_ai_cost', 0)
        total_sac += day.get('sms_ai_cost', 0)
        total_tac += day.get('total_ai_cost', 0)

    # Totals
    row += 1
    t_vals = ['TOTAL', total_vc, total_sc, total_vac, total_sac, total_tac]
    for c, (val, fmt) in enumerate(zip(t_vals, fmts), 1):
        cell = ws.cell(row=row, column=c, value=val)
        if fmt:
            cell.number_format = fmt
    _apply_total_row(ws, row, len(headers))

    _auto_width(ws)


# ── Main ───────────────────────────────────────────────────────────────────

def main():
    print('[generate-financial] Starting...')

    if not os.path.exists(DATA_PATH):
        print(f"ERROR: {DATA_PATH} not found. Run fetch-financial-data.py first.")
        sys.exit(1)

    with open(DATA_PATH, 'r') as f:
        data = json.load(f)

    print(f"  Data generated at: {data.get('generated_at', '?')}")
    print(f"  Period: {data.get('period', {}).get('start', '?')} to {data.get('period', {}).get('end', '?')}")

    wb = Workbook()

    build_exec_summary(wb, data)
    build_voice_pl(wb, data)
    build_sms_pl(wb, data)
    build_cogs_deep_dive(wb, data)
    build_reconciliation(wb, data)
    build_what_if(wb, data)
    build_daily_ops(wb, data)

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    wb.save(OUTPUT_PATH)

    size_kb = os.path.getsize(OUTPUT_PATH) / 1024
    print(f"  Output: {OUTPUT_PATH} ({size_kb:.1f} KB)")
    print(f"  Sheets: {len(wb.sheetnames)} — {', '.join(wb.sheetnames)}")
    print(f"  Alerts: {len(data.get('alerts', []))}")
    print('  Done.')


if __name__ == '__main__':
    main()
