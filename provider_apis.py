"""OpenAI and Anthropic usage/cost API clients for LLM reconciliation.

Returns None when the corresponding env var is not set, so callers can
treat these as optional data sources.

Env vars:
    OPENAI_ADMIN_API_KEY   — OpenAI admin key (Organization → Settings → API keys)
    ANTHROPIC_ADMIN_API_KEY — Anthropic admin key
"""

import json
import os
import urllib.request
import urllib.error
from datetime import datetime, timezone


def _get(url, headers, timeout=30):
    """Simple GET request returning parsed JSON or None on error."""
    req = urllib.request.Request(url, headers=headers)
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return json.loads(resp.read().decode())
    except (urllib.error.URLError, urllib.error.HTTPError, json.JSONDecodeError) as e:
        print(f"  WARN: GET {url} failed: {e}")
        return None


def get_openai_costs(start_date, end_date):
    """Fetch OpenAI organization costs for a date range.

    Args:
        start_date: ISO date string (YYYY-MM-DD), inclusive.
        end_date: ISO date string (YYYY-MM-DD), exclusive.

    Returns:
        Dict with 'total_usd', 'by_model' breakdown, 'raw' response.
        None if OPENAI_ADMIN_API_KEY is not set or request fails.
    """
    api_key = os.environ.get('OPENAI_ADMIN_API_KEY')
    if not api_key:
        return None

    # Convert dates to Unix timestamps
    start_ts = int(datetime.strptime(start_date, '%Y-%m-%d')
                   .replace(tzinfo=timezone.utc).timestamp())
    end_ts = int(datetime.strptime(end_date, '%Y-%m-%d')
                 .replace(tzinfo=timezone.utc).timestamp())

    url = (f"https://api.openai.com/v1/organization/costs"
           f"?start_time={start_ts}&end_time={end_ts}&group_by=model")
    headers = {
        'Authorization': f'Bearer {api_key}',
        'Content-Type': 'application/json',
    }

    data = _get(url, headers)
    if not data:
        return None

    # Parse response: { data: [{ results: [{ amount: {value, currency}, line_item, ... }] }] }
    by_model = {}
    total_usd = 0.0

    for bucket in data.get('data', []):
        for result in bucket.get('results', []):
            amount = result.get('amount', {})
            value = float(amount.get('value', 0))
            model = result.get('model', result.get('line_item', 'unknown'))
            by_model.setdefault(model, 0.0)
            by_model[model] += value
            total_usd += value

    return {
        'provider': 'openai',
        'total_usd': round(total_usd, 6),
        'by_model': {k: round(v, 6) for k, v in
                     sorted(by_model.items(), key=lambda x: x[1], reverse=True)},
        'period': {'start': start_date, 'end': end_date},
    }


def get_anthropic_costs(start_date, end_date):
    """Fetch Anthropic organization costs for a date range.

    Args:
        start_date: ISO date string (YYYY-MM-DD), inclusive.
        end_date: ISO date string (YYYY-MM-DD), exclusive.

    Returns:
        Dict with 'total_usd', 'by_model' breakdown.
        None if ANTHROPIC_ADMIN_API_KEY is not set or request fails.
    """
    api_key = os.environ.get('ANTHROPIC_ADMIN_API_KEY')
    if not api_key:
        return None

    url = (f"https://api.anthropic.com/v1/organizations/usage"
           f"?start_date={start_date}&end_date={end_date}&group_by=model")
    headers = {
        'x-api-key': api_key,
        'anthropic-version': '2023-06-01',
        'Content-Type': 'application/json',
    }

    data = _get(url, headers)
    if not data:
        return None

    by_model = {}
    total_usd = 0.0

    # Anthropic response format varies — handle common shapes
    for entry in data.get('data', data.get('usage', [])):
        model = entry.get('model', 'unknown')
        cost = float(entry.get('cost_usd', entry.get('spend', 0)))
        by_model.setdefault(model, 0.0)
        by_model[model] += cost
        total_usd += cost

    return {
        'provider': 'anthropic',
        'total_usd': round(total_usd, 6),
        'by_model': {k: round(v, 6) for k, v in
                     sorted(by_model.items(), key=lambda x: x[1], reverse=True)},
        'period': {'start': start_date, 'end': end_date},
    }


def get_all_provider_costs(start_date, end_date):
    """Fetch costs from all configured providers. Returns dict or None if none configured."""
    openai = get_openai_costs(start_date, end_date)
    anthropic = get_anthropic_costs(start_date, end_date)

    if not openai and not anthropic:
        return None

    providers = {}
    total = 0.0
    if openai:
        providers['openai'] = openai
        total += openai['total_usd']
    if anthropic:
        providers['anthropic'] = anthropic
        total += anthropic['total_usd']

    return {
        'available': True,
        'providers': providers,
        'total_provider_usd': round(total, 6),
        'period': {'start': start_date, 'end': end_date},
    }
