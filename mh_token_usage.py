"""Actual Azure OpenAI usage for logical QC requests; no token estimates or API calls."""
from __future__ import annotations

from collections import defaultdict

STAGE_NAMES = {1: 'Detection', 2: 'Extraction', 4: 'Land Retry', 3: 'Decision Extraction'}
METRICS = ('GPT Calls', 'Input Tokens', 'Output Tokens', 'Total Tokens', 'Missing Usage Calls')
TOKEN_FIELDS = ('prompt_tokens', 'completion_tokens', 'total_tokens')
GROUPS = ('Detection', 'Extraction', 'Land Retry', 'Decision Extraction', 'Decision Process', 'Total')

def headers(group):
    return [f'{group} {metric}' if not (group == 'Total' and metric == 'Total Tokens') else 'Total Tokens' for metric in METRICS]

FINAL_USAGE_HEADERS = [h for group in GROUPS for h in headers(group)] + ['Cached GPT Calls', 'GPT Usage Status']
DETECTION_USAGE_HEADERS = headers('Detection') + ['Detection Source', 'Cached GPT Calls', 'GPT Usage Status']
DETAIL_HEADERS = ['Application ID', 'Stage', 'Category', 'Page Key', 'Task ID', 'Processing Mode', 'Result Source', 'GPT Calls', 'Input Tokens', 'Output Tokens', 'Total Tokens', 'Usage Status', 'Request Result']


def _get(obj, key):
    return obj.get(key) if isinstance(obj, dict) else getattr(obj, key, None)


def _count(value):
    # Do not accept bool, negative, fractional or guessed values.
    return value if isinstance(value, int) and not isinstance(value, bool) and value >= 0 else None


def capture_usage(usage, result):
    values = {key: _count(_get(usage, key)) for key in TOKEN_FIELDS}
    if values['total_tokens'] is None and all(values[k] is not None for k in TOKEN_FIELDS[:2]):
        values['total_tokens'] = values['prompt_tokens'] + values['completion_tokens']
    values['request_result'] = 'Error' if '_error' in result else 'Returned'
    return values


def usage_status(row):
    known = sum(_count(row.get(k)) is not None for k in TOKEN_FIELDS)
    return 'Complete' if known == 3 else 'Partial' if known else 'Unavailable'


def append_stage(ledger, stage, tasks, results, usage, mode, cached):
    if ledger is None:
        return
    for task in tasks:
        task_id = task['id']
        value = usage.get(task_id) or capture_usage(None, results.get(task_id, {'_error':'Missing result'}))
        ledger.append(dict(value, app=task.get('app',''), page_key=task.get('page_key',''),
                           task_id=task_id, stage=stage, category=task.get('kind',''),
                           mode=mode, cached=cached))


def aggregate(rows):
    # No calls -> real zero. Incomplete usage -> blank for the affected sum,
    # rather than silently counting missing API data as zero.
    return [len(rows)] + [sum(r[k] for r in rows) if all(_count(r.get(k)) is not None for r in rows) else None
                          for k in TOKEN_FIELDS] + [sum(usage_status(r) != 'Complete' for r in rows)]


def summary_status(rows):
    if not rows:
        return 'No GPT calls'
    return 'Complete' if all(usage_status(r) == 'Complete' for r in rows) else 'Incomplete - see GPT_Usage_Detail'


def final_values(rows):
    grouped = defaultdict(list)
    for row in rows:
        grouped[row['stage']].append(row)
    return [v for group in (grouped[1], grouped[2], grouped[4], grouped[3],
                            grouped[2]+grouped[4]+grouped[3], rows) for v in aggregate(group)] + [sum(r['cached'] for r in rows), summary_status(rows)]


def detection_values(rows, source):
    return aggregate(rows) + [source, sum(r['cached'] for r in rows), summary_status(rows)]


def detail_values(row):
    return [row['app'], STAGE_NAMES[row['stage']], row['category'], row['page_key'], row['task_id'], row['mode'],
            'Cached result' if row['cached'] else 'API result', 1, *[row.get(k) for k in TOKEN_FIELDS],
            usage_status(row), row['request_result']]
