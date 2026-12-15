"""Check a case-specific result.json against the input contract.

Usage:
    python check_result.py case.json result.json

The evaluator's `case.json` carries a `case_id` and an `output_contract`. The
result must keep that identity and every contract field instead of inventing a
new schema. This script checks exactly that and nothing about scientific
correctness:

  hard  case_id present in the case and reproduced by the result
  hard  every `output_contract` key present in the result (top level or under
        result["output_contract"]), not null and not empty
  hard  the file is strict JSON (no NaN/Infinity) and an object
  hard  obvious credential material is absent
  warn  a run status field (status/state) is missing or empty
  warn  a page/slide entry does not record where its evidence came from

Exit status is 0 only when no hard problem was found.
"""
import json
import re
import sys
from pathlib import Path

SECRET_PATTERNS = [
    ('GitHub token', re.compile(r'gh[pousr]_[A-Za-z0-9]{20,}')),
    ('GitHub fine-grained token', re.compile(r'github_pat_[A-Za-z0-9_]{20,}')),
    ('OpenAI-style key', re.compile(r'sk-[A-Za-z0-9]{20,}')),
    ('AWS access key', re.compile(r'AKIA[0-9A-Z]{16}')),
    ('Bearer header', re.compile(r'Bearer\s+[A-Za-z0-9._-]{20,}')),
    ('generic token assignment', re.compile(r'(?i)(?:api[_-]?key|access[_-]?token|secret)[\"\']?\s*[:=]\s*[\"\']?[A-Za-z0-9._-]{16,}')),
]
STATUS_KEYS = ('status', 'state', 'run_status', 'result_status')
EVIDENCE_KEYS = ('evidence', 'source', 'sources', 'locator', 'locators', 'citation', 'citations', 'ref', 'refs', 'evidence_map')


def strict_json(path):
    def reject(constant):
        raise ValueError('non-finite number %s is not valid JSON' % constant)

    text = Path(path).read_text(encoding='utf-8')
    return json.loads(text, parse_constant=reject)


def non_empty(value):
    if value is None:
        return False
    if isinstance(value, str):
        return bool(value.strip())
    if isinstance(value, (list, dict, tuple)):
        return len(value) > 0
    return True


def scan_secrets(result):
    hits = []

    def walk(node, path):
        if isinstance(node, dict):
            for key, value in node.items():
                walk(value, '%s.%s' % (path, key))
        elif isinstance(node, list):
            for index, value in enumerate(node):
                walk(value, '%s[%d]' % (path, index))
        elif isinstance(node, str):
            for label, pattern in SECRET_PATTERNS:
                if pattern.search(node):
                    hits.append('%s looks like credential material (%s)' % (path, label))

    walk(result, 'result')
    return hits


def collect_pages(result):
    for key in ('pages', 'slides', 'page_plan', 'slide_plan', 'deck', 'items'):
        value = result.get(key)
        if isinstance(value, list) and value and all(isinstance(v, dict) for v in value):
            return key, value
        if isinstance(value, dict):
            for inner in ('pages', 'slides'):
                if isinstance(value.get(inner), list) and value[inner]:
                    return '%s.%s' % (key, inner), value[inner]
    return None, []


def check(case_path, result_path):
    hard, soft = [], []
    try:
        case = strict_json(case_path)
    except Exception as exc:
        raise SystemExit('cannot read case file %s: %s' % (case_path, exc))
    try:
        result = strict_json(result_path)
    except Exception as exc:
        print(json.dumps({'ok': False, 'hard': ['result is not strict JSON: %s' % exc], 'soft': []}, ensure_ascii=False, indent=1))
        return None, None
    if not isinstance(result, dict):
        print(json.dumps({'ok': False, 'hard': ['result must be a JSON object at the top level'], 'soft': []}, ensure_ascii=False, indent=1))
        return None, None

    case_id = case.get('case_id') if isinstance(case, dict) else None
    if case_id is None:
        soft.append('case file has no case_id; identity check skipped')
    elif result.get('case_id') != case_id:
        hard.append('result.case_id is %r but the case is %r' % (result.get('case_id'), case_id))

    contract = case.get('output_contract') if isinstance(case, dict) else None
    fields_checked = []
    if isinstance(contract, dict) and contract:
        nested = result.get('output_contract') if isinstance(result.get('output_contract'), dict) else {}
        for key in contract:
            fields_checked.append(key)
            present = key in result or key in nested
            value = result.get(key) if key in result else nested.get(key)
            if not present:
                hard.append('output_contract field %r is missing from the result' % key)
            elif not non_empty(value):
                hard.append('output_contract field %r is empty or null' % key)
    else:
        soft.append('case file has no output_contract; contract field check skipped')

    if not any(non_empty(result.get(k)) for k in STATUS_KEYS):
        soft.append('no run status field (%s) in the result' % '/'.join(STATUS_KEYS))

    key, pages = collect_pages(result)
    if key:
        missing = [i + 1 for i, page in enumerate(pages) if not any(non_empty(page.get(k)) for k in EVIDENCE_KEYS)]
        if missing:
            soft.append('pages without an evidence locator under %s: %s' % (key, missing[:12]))
    else:
        soft.append('no per-page list found; evidence coverage not checked')

    if result.get('uncertainty') in (None, '', [], {}) and result.get('uncertainties') in (None, '', [], {}):
        soft.append('no uncertainty/limitations field in the result')
    hard.extend(scan_secrets(result))
    return {'ok': not hard, 'hard': hard, 'soft': soft, 'fields_checked': fields_checked}, result


def main():
    if len(sys.argv) != 3:
        raise SystemExit('usage: python check_result.py case.json result.json')
    summary, _ = check(sys.argv[1], sys.argv[2])
    if summary is None:
        sys.exit(1)
    print(json.dumps(summary, ensure_ascii=False, indent=1))
    sys.exit(0 if summary['ok'] else 1)


if __name__ == '__main__':
    main()
