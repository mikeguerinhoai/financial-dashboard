"""HOAi Combined Financial Dashboard Data Fetcher.

Queries Supabase for Voice + SMS call metrics and LLM token costs,
computes per-company P&L for both product lines, and optionally
reconciles against OpenAI/Anthropic provider APIs.

Outputs a single JSON payload to data/financial-data.json.

Usage:
    python financial-dashboard/fetch-financial-data.py
    python financial-dashboard/fetch-financial-data.py --months 6
    python financial-dashboard/fetch-financial-data.py --start 2026-01-01 --end 2026-03-31
"""

import glob
import json
import os
import sys
from datetime import date, datetime, timedelta
from decimal import Decimal

# Allow imports from project root and sibling modules
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..'))
sys.path.insert(0, os.path.dirname(__file__))

from supabase.queries import call_logs, sms_token_analysis

try:
    import provider_apis
except ImportError:
    provider_apis = None


def load_config():
    config_path = os.path.join(os.path.dirname(__file__), 'financial-config.json')
    with open(config_path, 'r') as f:
        return json.load(f)


def safe_query(fn, *args, **kwargs):
    """Run a query function, returning None on error instead of crashing."""
    try:
        return fn(*args, **kwargs)
    except Exception as e:
        print(f"  WARN: {fn.__module__}.{fn.__name__} failed: {e}")
        return None


def _serialize(obj):
    """Recursively convert date/datetime/Decimal/set objects to JSON-safe types."""
    if obj is None:
        return None
    if isinstance(obj, list):
        return [_serialize(item) for item in obj]
    if isinstance(obj, dict):
        return {k: _serialize(v) for k, v in obj.items()}
    if isinstance(obj, set):
        return list(obj)
    if hasattr(obj, 'isoformat'):
        return obj.isoformat()
    if isinstance(obj, Decimal):
        return float(obj)
    if isinstance(obj, (int, float, str, bool)):
        return obj
    return str(obj)


def is_test_company(name, test_companies):
    return any(t.lower() in (name or '').lower() for t in test_companies)


# ── Vapi cost helpers ─────────────────────────────────────────────────────

def build_phone_company_map(start_date, end_date):
    """Build phone→company lookup from Supabase voice call_logs."""
    from supabase.db import get_cursor
    with get_cursor() as cur:
        cur.execute("""
            SELECT DISTINCT cl.customer_phone_number, mc.name
            FROM call_logs cl
            JOIN management_company mc ON mc.id = cl.management_company_id
            WHERE cl.channel = 'voice'
              AND cl.created_at >= %s AND cl.created_at < %s
              AND mc.deleted_at IS NULL
              AND cl.customer_phone_number IS NOT NULL
        """, [start_date, end_date])
        rows = cur.fetchall()
    return {r['customer_phone_number']: r['name'] for r in rows}


def load_vapi_costs(start_date, end_date):
    """Read Vapi monthly aggregates and return call-level cost data.

    Reads vapi-data/calls-all-YYYY-MM.json files for months overlapping
    the date range. Each file has a 'calls' array with transformed call
    objects containing cost fields and customer_number.
    """
    vapi_dir = os.path.join(os.path.dirname(__file__), '..', 'vapi-data')
    pattern = os.path.join(vapi_dir, 'calls-all-*.json')
    files = sorted(glob.glob(pattern))

    if not files:
        return []

    # Parse date range to filter months
    start_ym = start_date[:7]  # 'YYYY-MM'
    end_ym = end_date[:7]

    calls = []
    for fpath in files:
        # Extract YYYY-MM from filename: calls-all-2026-01.json
        basename = os.path.basename(fpath)
        parts = basename.replace('calls-all-', '').replace('.json', '')
        file_ym = parts[:7]  # 'YYYY-MM'

        if file_ym < start_ym or file_ym > end_ym:
            continue

        with open(fpath, 'r') as f:
            data = json.load(f)

        file_calls = data if isinstance(data, list) else data.get('calls', [])

        for c in file_calls:
            # Filter by exact date range
            call_date = (c.get('created_at') or c.get('createdAt') or '')[:10]
            if call_date < start_date or call_date > end_date:
                continue

            calls.append({
                'id': c.get('id'),
                'customer_number': c.get('customer_number'),
                'created_at': call_date,
                'duration': c.get('duration') or c.get('duration_seconds') or 0,
                'cost_total': float(c.get('cost_total', 0)),
                'cost_llm': float(c.get('cost_llm', 0)),
                'cost_voice': float(c.get('cost_voice', 0)),
                'cost_transcriber': float(c.get('cost_transcriber', 0)),
                'cost_transport': float(c.get('cost_transport', 0)),
                'cost_vapi': float(c.get('cost_vapi', 0)),
            })

    return calls


def aggregate_vapi_costs(vapi_calls, phone_map, test_companies):
    """Group Vapi call costs by company using phone→company lookup.

    Returns dict keyed by company name with cost totals and call count.
    Also returns summary stats (total, matched, unmatched).
    """
    by_company = {}
    matched = 0
    unmatched = 0

    for c in vapi_calls:
        phone = c.get('customer_number')
        company = phone_map.get(phone) if phone else None

        if not company:
            unmatched += 1
            continue

        matched += 1
        if company not in by_company:
            by_company[company] = {
                'company_name': company,
                'calls': 0,
                'cost_total': 0.0,
                'cost_llm': 0.0,
                'cost_tts': 0.0,
                'cost_stt': 0.0,
                'cost_transport': 0.0,
                'cost_vapi_fee': 0.0,
            }

        entry = by_company[company]
        entry['calls'] += 1
        entry['cost_total'] += c['cost_total']
        entry['cost_llm'] += c['cost_llm']
        entry['cost_tts'] += c['cost_voice']
        entry['cost_stt'] += c['cost_transcriber']
        entry['cost_transport'] += c['cost_transport']
        entry['cost_vapi_fee'] += c['cost_vapi']

    # Round all cost fields
    for entry in by_company.values():
        for k in ('cost_total', 'cost_llm', 'cost_tts', 'cost_stt',
                   'cost_transport', 'cost_vapi_fee'):
            entry[k] = round(entry[k], 6)

    # Compute book-wide totals (excluding test companies)
    totals = {'calls': 0, 'cost_total': 0.0, 'cost_llm': 0.0,
              'cost_tts': 0.0, 'cost_stt': 0.0, 'cost_transport': 0.0,
              'cost_vapi_fee': 0.0}
    for company, entry in by_company.items():
        if not is_test_company(company, test_companies):
            for k in totals:
                totals[k] += entry[k]

    return {
        'by_company': by_company,
        'totals': {k: round(v, 6) for k, v in totals.items()},
        'matched': matched,
        'unmatched': unmatched,
        'total_calls': len(vapi_calls),
    }


# ── Voice helpers ──────────────────────────────────────────────────────────

def get_voice_billing_params(company_name, config):
    """Look up voice billing parameters for a company."""
    packages = config.get('voice_packages', {})
    customer_packages = config.get('voice_customer_packages', {})
    overrides = config.get('voice_custom_overrides', {})

    entry = customer_packages.get(company_name)
    pkg_name = entry.get('package') if isinstance(entry, dict) else entry
    if not pkg_name or pkg_name not in packages:
        return None

    pkg = packages[pkg_name]
    co_overrides = overrides.get(company_name, {})
    return {
        'package': pkg_name,
        'included_calls': pkg['included_calls'],
        'monthly_price': co_overrides.get('monthly_price', pkg['monthly_price']),
        'overage_rate': co_overrides.get('overage_rate', pkg['overage_rate']),
    }


def compute_voice_invoice(net_calls, billing_params):
    """Compute estimated voice invoice from net calls and billing params."""
    if not billing_params:
        return None
    included = billing_params['included_calls']
    monthly_price = billing_params['monthly_price']
    overage_rate = billing_params['overage_rate']
    overage_calls = max(0, net_calls - included)
    return round(monthly_price + overage_calls * overage_rate, 2)


# ── SMS helpers ────────────────────────────────────────────────────────────

def compute_sms_cogs_per_company(config, cost_data, book_summary):
    """Compute per-company SMS P&L using COGS constants and pricing tiers."""
    cogs_cfg = config.get('sms_cogs', {})
    tiers = config.get('sms_pricing_tiers', {})
    tier_assignments = config.get('sms_client_tier_assignments', {})
    test_companies = config.get('test_companies', [])

    twilio_out = cogs_cfg.get('twilio_outbound_sms', 0.0083)
    twilio_in = cogs_cfg.get('twilio_inbound_sms', 0.0083)
    a2p_out = cogs_cfg.get('a2p_carrier_fee', 0.0025)
    a2p_in = cogs_cfg.get('a2p_carrier_fee_inbound', 0.0025)
    per_msg_cogs_full = twilio_out + twilio_in + a2p_out + a2p_in
    avg_segs = cogs_cfg.get('avg_segments_per_conversation', 6)
    monthly_fixed = (cogs_cfg.get('toll_free_number', 2.15)
                     + cogs_cfg.get('10dlc_registration', 6.00)
                     + cogs_cfg.get('platform_infrastructure', 2.00))

    ai_by_co = {}
    if cost_data and cost_data.get('by_company'):
        for co in cost_data['by_company']:
            ai_by_co[co['company_name']] = co

    convo_by_co = {}
    if book_summary and book_summary.get('companies'):
        for co in book_summary['companies']:
            convo_by_co[co['company_name']] = co

    all_cos = set(ai_by_co.keys()) | set(convo_by_co.keys())

    per_company = []
    totals = {'revenue': 0, 'cogs': 0, 'convos': 0, 'ai_cost': 0}

    for company in sorted(all_cos):
        is_test = is_test_company(company, test_companies)
        ai_info = ai_by_co.get(company, {})
        ai_cost = float(ai_info.get('total_cost_usd', 0))
        conversations = int(ai_info.get('conversations', 0))
        if not conversations:
            co_info = convo_by_co.get(company, {})
            conversations = int(co_info.get('total_calls', 0))

        user_msgs = int(ai_info.get('total_user_messages', 0))
        twilio_cogs = user_msgs * per_msg_cogs_full
        total_cogs = ai_cost + twilio_cogs + monthly_fixed

        # Revenue ($0.10/msg, 120% buffer, $0.13/msg overage)
        tier_name = tier_assignments.get(company)
        revenue = 0
        if tier_name and tier_name not in tiers:
            print(f"  WARNING: '{company}' assigned to SMS tier '{tier_name}' which doesn't exist. Valid tiers: {list(tiers.keys())}. Revenue will be $0.")
        if tier_name and tier_name in tiers:
            tier = tiers[tier_name]
            revenue = tier['base']
            overage_threshold = tier.get('overage_threshold', int(tier.get('included_msgs', 0) * tier.get('buffer_pct', 1.20)))
            overage_rate = tier.get('overage_per_msg', 0.13)
            if user_msgs > overage_threshold:
                revenue += (user_msgs - overage_threshold) * overage_rate

        profit = revenue - total_cogs
        margin = (profit / revenue * 100) if revenue > 0 else 0

        per_company.append({
            'company_name': company,
            'is_test': is_test,
            'tier': tier_name,
            'conversations': conversations,
            'messages': user_msgs,
            'ai_cost_usd': round(ai_cost, 4),
            'twilio_cogs_usd': round(twilio_cogs, 4),
            'fixed_cogs_usd': round(monthly_fixed, 2),
            'total_cogs_usd': round(total_cogs, 4),
            'revenue_usd': round(revenue, 2),
            'gross_profit_usd': round(profit, 4),
            'margin_pct': round(margin, 1),
            'cost_per_convo': round(total_cogs / conversations, 4) if conversations > 0 else 0,
        })

        if not is_test:
            totals['revenue'] += revenue
            totals['cogs'] += total_cogs
            totals['convos'] += conversations
            totals['ai_cost'] += ai_cost

    return {
        'per_company': per_company,
        'totals': {k: round(v, 4) for k, v in totals.items()},
    }


# ── Voice P&L ─────────────────────────────────────────────────────────────

def compute_voice_pl(config, voice_summary, voice_costs, vapi_costs=None):
    """Compute per-company Voice P&L.

    When vapi_costs is provided, Voice COGS = Vapi cost_total (includes LLM,
    TTS, STT, transport, Vapi fee). The Supabase ai_usage_log cost (platform AI
    for proposals) is tracked separately.
    """
    test_companies = config.get('test_companies', [])
    vapi_by_co = (vapi_costs or {}).get('by_company', {})

    ai_by_co = {}
    if voice_costs and voice_costs.get('by_company'):
        for co in voice_costs['by_company']:
            ai_by_co[co['company_name']] = co

    call_by_co = {}
    if voice_summary and voice_summary.get('companies'):
        for co in voice_summary['companies']:
            call_by_co[co['company_name']] = co

    all_cos = set(ai_by_co.keys()) | set(call_by_co.keys()) | set(vapi_by_co.keys())

    per_company = []
    totals = {'revenue': 0, 'cogs': 0, 'calls': 0, 'errors': 0,
              'ai_cost': 0, 'vapi_cost': 0}

    for company in sorted(all_cos):
        is_test = is_test_company(company, test_companies)
        co_calls = call_by_co.get(company, {})
        total_calls = int(co_calls.get('total_calls', 0))
        error_calls = int(co_calls.get('error_calls', 0))
        net_calls = total_calls - error_calls

        # Platform AI cost (proposal generation, etc.) from Supabase
        ai_info = ai_by_co.get(company, {})
        platform_ai_cost = float(ai_info.get('total_cost_usd', 0))

        # Vapi conversation costs (LLM, TTS, STT, transport, Vapi fee)
        vapi = vapi_by_co.get(company, {})
        vapi_total = float(vapi.get('cost_total', 0))
        vapi_llm = float(vapi.get('cost_llm', 0))
        vapi_tts = float(vapi.get('cost_tts', 0))
        vapi_stt = float(vapi.get('cost_stt', 0))
        vapi_transport = float(vapi.get('cost_transport', 0))
        vapi_fee = float(vapi.get('cost_vapi_fee', 0))

        # Total COGS = Vapi costs + platform AI
        total_cogs = vapi_total + platform_ai_cost

        # Revenue
        billing = get_voice_billing_params(company, config)
        revenue = compute_voice_invoice(net_calls, billing) or 0

        profit = revenue - total_cogs
        margin = (profit / revenue * 100) if revenue > 0 else 0

        per_company.append({
            'company_name': company,
            'is_test': is_test,
            'package': billing['package'] if billing else None,
            'total_calls': total_calls,
            'error_calls': error_calls,
            'net_calls': net_calls,
            'vapi_cost_total': round(vapi_total, 4),
            'vapi_cost_llm': round(vapi_llm, 4),
            'vapi_cost_tts': round(vapi_tts, 4),
            'vapi_cost_stt': round(vapi_stt, 4),
            'vapi_cost_transport': round(vapi_transport, 4),
            'vapi_cost_fee': round(vapi_fee, 4),
            'platform_ai_cost_usd': round(platform_ai_cost, 4),
            'total_cogs_usd': round(total_cogs, 4),
            'revenue_usd': round(revenue, 2),
            'gross_profit_usd': round(profit, 4),
            'margin_pct': round(margin, 1),
            'cost_per_call': round(total_cogs / net_calls, 4) if net_calls > 0 else 0,
        })

        if not is_test:
            totals['revenue'] += revenue
            totals['cogs'] += total_cogs
            totals['calls'] += total_calls
            totals['errors'] += error_calls
            totals['ai_cost'] += platform_ai_cost
            totals['vapi_cost'] += vapi_total

    return {
        'per_company': per_company,
        'totals': {k: round(v, 4) for k, v in totals.items()},
        'vapi_data_available': bool(vapi_costs),
    }


# ── Margin grid (What-If) ─────────────────────────────────────────────────

def compute_voice_margin_grid(config, avg_ai_cost_per_call):
    """Compute voice margin grid: package × volume scenario."""
    packages = config.get('voice_packages', {})
    scenarios = config.get('volume_scenarios', {'Low': 100, 'Mid': 500, 'High': 1500})

    grid = []
    for pkg_name, pkg in packages.items():
        for vol_label, vol in scenarios.items():
            overage = max(0, vol - pkg['included_calls'])
            revenue = pkg['monthly_price'] + overage * pkg['overage_rate']
            cogs = vol * avg_ai_cost_per_call
            profit = revenue - cogs
            margin = (profit / revenue * 100) if revenue > 0 else 0

            grid.append({
                'package': pkg_name,
                'volume_label': vol_label,
                'volume': vol,
                'revenue': round(revenue, 2),
                'cogs': round(cogs, 4),
                'gross_profit': round(profit, 4),
                'margin_pct': round(margin, 1),
                'cost_per_call': round(avg_ai_cost_per_call, 4),
            })
    return grid


def compute_sms_margin_grid(config, avg_ai_cost_per_convo):
    """Compute SMS margin grid: tier × message volume scenario ($0.10/msg model)."""
    tiers = config.get('sms_pricing_tiers', {})
    cogs_cfg = config.get('sms_cogs', {})
    scenarios = config.get('volume_scenarios', {'Low': 100, 'Mid': 500, 'High': 1500})

    twilio_out = cogs_cfg.get('twilio_outbound_sms', 0.0083)
    twilio_in = cogs_cfg.get('twilio_inbound_sms', 0.0083)
    a2p_out = cogs_cfg.get('a2p_carrier_fee', 0.0025)
    a2p_in = cogs_cfg.get('a2p_carrier_fee_inbound', 0.0025)
    per_msg_full = twilio_out + twilio_in + a2p_out + a2p_in
    avg_segs = cogs_cfg.get('avg_segments_per_conversation', 6)
    monthly_fixed = (cogs_cfg.get('toll_free_number', 2.15)
                     + cogs_cfg.get('10dlc_registration', 6.00)
                     + cogs_cfg.get('platform_infrastructure', 2.00))

    grid = []
    for tier_name, tier in tiers.items():
        for vol_label, vol in scenarios.items():
            # vol = number of conversations; estimate messages as vol * avg_segs
            est_msgs = vol * avg_segs
            overage_threshold = tier.get('overage_threshold', int(tier.get('included_msgs', 0) * tier.get('buffer_pct', 1.20)))
            overage_rate = tier.get('overage_per_msg', 0.13)

            revenue = tier['base']
            if est_msgs > overage_threshold:
                revenue += (est_msgs - overage_threshold) * overage_rate

            twilio_cogs = vol * per_msg_full * avg_segs
            ai_cogs = vol * avg_ai_cost_per_convo
            total_cogs = twilio_cogs + ai_cogs + monthly_fixed
            profit = revenue - total_cogs
            margin = (profit / revenue * 100) if revenue > 0 else 0

            grid.append({
                'tier': tier_name,
                'volume_label': vol_label,
                'volume': vol,
                'messages': est_msgs,
                'overage_threshold': overage_threshold,
                'revenue': round(revenue, 2),
                'twilio_cogs': round(twilio_cogs, 4),
                'ai_cogs': round(ai_cogs, 4),
                'fixed_cogs': round(monthly_fixed, 2),
                'total_cogs': round(total_cogs, 4),
                'gross_profit': round(profit, 4),
                'margin_pct': round(margin, 1),
            })
    return grid


# ── Alerts ─────────────────────────────────────────────────────────────────

def generate_alerts(config, voice_pl, sms_pl, reconciliation):
    """Generate financial alerts based on benchmarks."""
    benchmarks = config.get('benchmarks', {})
    test_cos = config.get('test_companies', [])
    alerts = []

    # Voice margin
    vt = voice_pl.get('totals', {})
    v_rev = float(vt.get('revenue', 0))
    v_cogs = float(vt.get('cogs', 0))
    if v_rev > 0:
        v_margin = (v_rev - v_cogs) / v_rev * 100
        bm = benchmarks.get('voice_margin_pct', {})
        if bm and v_margin < bm.get('warn', 40):
            alerts.append({
                'severity': 'critical',
                'message': f"Voice margin {v_margin:.1f}% below floor ({bm['warn']}%)",
            })
        elif bm and v_margin < bm.get('target', 60):
            alerts.append({
                'severity': 'warning',
                'message': f"Voice margin {v_margin:.1f}% below target ({bm['target']}%)",
            })

    # SMS margin
    st = sms_pl.get('totals', {})
    s_rev = float(st.get('revenue', 0))
    s_cogs = float(st.get('cogs', 0))
    if s_rev > 0:
        s_margin = (s_rev - s_cogs) / s_rev * 100
        bm = benchmarks.get('sms_margin_pct', {})
        if bm and s_margin < bm.get('warn', 40):
            alerts.append({
                'severity': 'critical',
                'message': f"SMS margin {s_margin:.1f}% below floor ({bm['warn']}%)",
            })
        elif bm and s_margin < bm.get('target', 55):
            alerts.append({
                'severity': 'warning',
                'message': f"SMS margin {s_margin:.1f}% below target ({bm['target']}%)",
            })

    # Per-company voice cost outliers
    for co in voice_pl.get('per_company', []):
        if is_test_company(co['company_name'], test_cos):
            continue
        bm = benchmarks.get('voice_cost_per_call', {})
        if bm and co.get('cost_per_call', 0) > bm.get('warn', 3.00) and co.get('net_calls', 0) >= 10:
            alerts.append({
                'severity': 'warning',
                'message': f"{co['company_name']}: Voice cost/call ${co['cost_per_call']:.2f} > ${bm['warn']:.2f}",
            })

    # LLM reconciliation discrepancy
    if reconciliation and reconciliation.get('available'):
        provider_total = float(reconciliation.get('total_provider_usd', 0))
        supabase_total = float(reconciliation.get('total_supabase_usd', 0))
        if supabase_total > 0:
            diff_pct = abs(provider_total - supabase_total) / supabase_total * 100
            if diff_pct > 20:
                alerts.append({
                    'severity': 'warning',
                    'message': f"LLM cost discrepancy: Provider ${provider_total:.2f} vs Supabase ${supabase_total:.2f} ({diff_pct:.1f}% delta)",
                })

    return alerts


# ── Daily trends ───────────────────────────────────────────────────────────

def build_daily_trends(voice_daily, sms_daily, voice_cost_trend, sms_cost_trend):
    """Merge daily volume + cost data into a unified daily trends array."""
    days = {}

    def _add_volume(rows, channel):
        if not rows:
            return
        for r in rows:
            d = str(r.get('date', ''))[:10]
            if not d:
                continue
            days.setdefault(d, {
                'date': d,
                'voice_calls': 0, 'sms_convos': 0,
                'voice_ai_cost': 0, 'sms_ai_cost': 0,
            })
            if channel == 'voice':
                days[d]['voice_calls'] += int(r.get('total', 0))
            else:
                days[d]['sms_convos'] += int(r.get('total', 0))

    def _add_cost(rows, channel):
        if not rows:
            return
        for r in rows:
            d = r.get('date', '')
            if not d:
                continue
            days.setdefault(d, {
                'date': d,
                'voice_calls': 0, 'sms_convos': 0,
                'voice_ai_cost': 0, 'sms_ai_cost': 0,
            })
            cost_key = 'voice_ai_cost' if channel == 'voice' else 'sms_ai_cost'
            days[d][cost_key] += float(r.get('ai_cost_usd', 0))

    _add_volume(voice_daily, 'voice')
    _add_volume(sms_daily, 'sms')
    _add_cost(voice_cost_trend, 'voice')
    _add_cost(sms_cost_trend, 'sms')

    result = []
    for d in sorted(days.keys()):
        entry = days[d]
        entry['total_ai_cost'] = round(entry['voice_ai_cost'] + entry['sms_ai_cost'], 6)
        entry['voice_ai_cost'] = round(entry['voice_ai_cost'], 6)
        entry['sms_ai_cost'] = round(entry['sms_ai_cost'], 6)
        result.append(entry)
    return result


# ── Main fetch ─────────────────────────────────────────────────────────────

def fetch_all(start_date, end_date):
    """Fetch all financial dashboard data."""
    config = load_config()
    test_cos = config.get('test_companies', [])
    now = datetime.now()

    print(f"[{now.strftime('%Y-%m-%d %H:%M:%S')}] Fetching financial dashboard data...")
    print(f"  Period: {start_date} to {end_date}")

    # ── Block A: Voice call metrics ──
    print("  [A] Voice call metrics...")
    voice_summary = safe_query(call_logs.get_book_summary, start_date, end_date,
                               channel='voice')

    # ── Block B: Voice LLM costs ──
    print("  [B] Voice LLM costs...")
    voice_costs = safe_query(sms_token_analysis.get_token_cost_analysis,
                             start_date, end_date, channel='voice',
                             skip_messages=True)  # skip 481GB message table

    # ── Block C: Voice infra (Vapi) — graceful degradation ──
    print("  [C] Voice infra (Vapi)...")
    phone_map = safe_query(build_phone_company_map, start_date, end_date)
    vapi_calls = load_vapi_costs(start_date, end_date)
    if vapi_calls and phone_map:
        vapi_costs = aggregate_vapi_costs(vapi_calls, phone_map, test_cos)
        vapi_available = True
        print(f"    Vapi: {vapi_costs['total_calls']} calls loaded, "
              f"{vapi_costs['matched']} matched to companies, "
              f"{vapi_costs['unmatched']} unmatched")
    else:
        vapi_costs = None
        vapi_available = False
        reason = "no Vapi files" if not vapi_calls else "no phone map"
        print(f"    (no Vapi data — {reason}. Run: npm run sync:full)")

    # ── Block D: Voice P&L ──
    print("  [D] Voice P&L...")
    voice_pl = compute_voice_pl(config, voice_summary, voice_costs,
                                 vapi_costs=vapi_costs if vapi_available else None)

    # ── Block E: SMS call metrics ──
    print("  [E] SMS call metrics...")
    sms_summary = safe_query(call_logs.get_book_summary, start_date, end_date,
                             channel='sms')

    # ── Block F: SMS LLM costs ──
    print("  [F] SMS LLM costs...")
    sms_costs = safe_query(sms_token_analysis.get_token_cost_analysis,
                           start_date, end_date, channel='sms')

    # ── Block G: SMS P&L ──
    print("  [G] SMS P&L...")
    sms_pl = compute_sms_cogs_per_company(config, sms_costs, sms_summary)

    # ── Block H: Combined P&L ──
    print("  [H] Combined P&L...")
    vt = voice_pl.get('totals', {})
    st = sms_pl.get('totals', {})
    combined_revenue = float(vt.get('revenue', 0)) + float(st.get('revenue', 0))
    combined_cogs = float(vt.get('cogs', 0)) + float(st.get('cogs', 0))
    combined_profit = combined_revenue - combined_cogs
    combined_margin = (combined_profit / combined_revenue * 100) if combined_revenue > 0 else 0

    combined_pl = {
        'voice_revenue': round(float(vt.get('revenue', 0)), 2),
        'voice_cogs': round(float(vt.get('cogs', 0)), 4),
        'sms_revenue': round(float(st.get('revenue', 0)), 2),
        'sms_cogs': round(float(st.get('cogs', 0)), 4),
        'total_revenue': round(combined_revenue, 2),
        'total_cogs': round(combined_cogs, 4),
        'total_gross_profit': round(combined_profit, 4),
        'blended_margin_pct': round(combined_margin, 1),
        'voice_pct_of_revenue': round(
            float(vt.get('revenue', 0)) / combined_revenue * 100, 1
        ) if combined_revenue > 0 else 0,
        'sms_pct_of_revenue': round(
            float(st.get('revenue', 0)) / combined_revenue * 100, 1
        ) if combined_revenue > 0 else 0,
    }

    # ── Block I: LLM reconciliation (optional) ──
    print("  [I] LLM reconciliation...")
    reconciliation = None
    if provider_apis:
        provider_data = safe_query(provider_apis.get_all_provider_costs,
                                   start_date, end_date)
        if provider_data:
            # Combine Supabase-tracked costs for comparison
            supabase_voice_cost = float(
                (voice_costs or {}).get('aggregate', {}).get('total_cost_usd', 0))
            supabase_sms_cost = float(
                (sms_costs or {}).get('aggregate', {}).get('total_cost_usd', 0))
            supabase_total = supabase_voice_cost + supabase_sms_cost

            reconciliation = {
                **provider_data,
                'total_supabase_usd': round(supabase_total, 6),
                'discrepancy_usd': round(
                    provider_data['total_provider_usd'] - supabase_total, 6),
                'discrepancy_pct': round(
                    abs(provider_data['total_provider_usd'] - supabase_total)
                    / supabase_total * 100, 1
                ) if supabase_total > 0 else 0,
            }

    if not reconciliation:
        reconciliation = {'available': False}
        print("    (no API keys configured — skipped)")

    # ── Block J: Daily trends ──
    print("  [J] Daily trends...")
    voice_daily = safe_query(call_logs.get_book_daily_volume, start_date, end_date,
                             channel='voice')
    sms_daily = safe_query(call_logs.get_book_daily_volume, start_date, end_date,
                           channel='sms')
    voice_cost_trend = safe_query(sms_token_analysis.get_daily_cost_trend,
                                  start_date, end_date, channel='voice')
    sms_cost_trend = safe_query(sms_token_analysis.get_daily_cost_trend,
                                start_date, end_date, channel='sms')

    daily_trends = build_daily_trends(voice_daily, sms_daily,
                                       voice_cost_trend, sms_cost_trend)

    # ── What-If grids ──
    print("  [WI] What-If margin grids...")
    # Use Vapi avg cost/call when available (full COGS), fall back to platform AI only
    if vapi_available and vapi_costs:
        vt_prod = vapi_costs['totals']
        avg_voice_ai = (vt_prod['cost_total'] / vt_prod['calls']
                        if vt_prod.get('calls', 0) > 0 else 0)
    else:
        voice_agg = (voice_costs or {}).get('aggregate', {})
        avg_voice_ai = float(voice_agg.get('avg_cost_per_conversation', 0))
    sms_agg = (sms_costs or {}).get('aggregate', {})
    avg_sms_ai = float(sms_agg.get('avg_cost_per_conversation', 0))

    voice_margin_grid = compute_voice_margin_grid(config, avg_voice_ai)
    sms_margin_grid = compute_sms_margin_grid(config, avg_sms_ai)

    # ── Alerts ──
    print("  [AL] Generating alerts...")
    alerts = generate_alerts(config, voice_pl, sms_pl, reconciliation)

    # ── Model breakdown (combined) ──
    voice_models = (voice_costs or {}).get('by_model', [])
    sms_models = (sms_costs or {}).get('by_model', [])
    combined_models = {}
    for m in voice_models + sms_models:
        name = m.get('model', 'unknown')
        combined_models.setdefault(name, {
            'model': name, 'invocations': 0, 'prompt_tokens': 0,
            'completion_tokens': 0, 'total_tokens': 0, 'cost': 0.0,
        })
        for k in ('invocations', 'prompt_tokens', 'completion_tokens', 'total_tokens', 'cost'):
            combined_models[name][k] += m.get(k, 0)
    combined_model_list = sorted(combined_models.values(), key=lambda x: x['cost'],
                                  reverse=True)

    # ── Assemble payload ──
    payload = {
        'generated_at': now.isoformat(),
        'period': {'start': start_date, 'end': end_date},
        'config': config,
        'voice_summary': _serialize(voice_summary),
        'voice_costs': _serialize(voice_costs),
        'voice_pl': _serialize(voice_pl),
        'sms_summary': _serialize(sms_summary),
        'sms_costs': _serialize(sms_costs),
        'sms_pl': _serialize(sms_pl),
        'combined_pl': combined_pl,
        'reconciliation': _serialize(reconciliation),
        'daily_trends': daily_trends,
        'voice_margin_grid': voice_margin_grid,
        'sms_margin_grid': sms_margin_grid,
        'combined_models': combined_model_list,
        'alerts': alerts,
        'vapi_data_available': vapi_available,
        'vapi_costs': _serialize(vapi_costs) if vapi_available else None,
    }

    return payload


def main():
    import argparse
    parser = argparse.ArgumentParser(description='Fetch HOAi financial dashboard data')
    parser.add_argument('--start', type=str,
                        help='Start date (YYYY-MM-DD), default: 1st of current month')
    parser.add_argument('--end', type=str,
                        help='End date (YYYY-MM-DD), default: today')
    parser.add_argument('--months', type=int, default=0,
                        help='Lookback months from today (overrides --start)')
    args = parser.parse_args()

    now = datetime.now()
    if args.months:
        start_dt = now.replace(day=1)
        for _ in range(args.months - 1):
            start_dt = (start_dt - timedelta(days=1)).replace(day=1)
        start_date = start_dt.strftime('%Y-%m-%d')
    else:
        start_date = args.start or datetime(now.year, now.month, 1).strftime('%Y-%m-%d')
    end_date = args.end or now.strftime('%Y-%m-%d')

    payload = fetch_all(start_date, end_date)

    out_path = os.path.join(os.path.dirname(__file__), 'data', 'financial-data.json')
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    with open(out_path, 'w') as f:
        json.dump(payload, f, indent=2, default=str)

    # Summary
    vt = payload.get('voice_pl', {}).get('totals', {})
    st = payload.get('sms_pl', {}).get('totals', {})
    cp = payload.get('combined_pl', {})
    print(f"\n  Output: {out_path}")
    vapi_flag = 'Vapi COGS' if payload.get('vapi_data_available') else 'LLM only'
    print(f"  Voice: {int(vt.get('calls', 0))} calls, ${float(vt.get('revenue', 0)):,.2f} revenue, ${float(vt.get('cogs', 0)):,.2f} COGS ({vapi_flag})")
    print(f"  SMS:   {int(st.get('convos', 0))} convos, ${float(st.get('revenue', 0)):,.2f} revenue, ${float(st.get('cogs', 0)):,.2f} COGS")
    print(f"  Combined: ${cp.get('total_revenue', 0):,.2f} rev, {cp.get('blended_margin_pct', 0):.1f}% margin")
    print(f"  Alerts: {len(payload.get('alerts', []))}")
    print(f"  Daily trend days: {len(payload.get('daily_trends', []))}")
    print(f"  LLM reconciliation: {'available' if payload.get('reconciliation', {}).get('available') else 'not configured'}")
    print("  Done.")


if __name__ == '__main__':
    main()
