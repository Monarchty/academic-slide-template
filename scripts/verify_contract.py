#!/usr/bin/env python3
"""
verify_contract.py — Check that result.json satisfies the case's output contract.

The Harbor runtime requires `/app/output/result.json` to carry every field of the
case's original output_contract plus `case_id`, and to record honest status,
sources, uncertainty and change records. This script compares the two files and
prints a machine-readable report (exit 0 = complete, 1 = missing fields).

Usage:
  python verify_contract.py <case.json> <result.json> [--out report.json]
"""
import argparse
import json
import sys

# Keys under which a case may declare its required output fields.
_CONTRACT_KEYS = [
    "output_contract", "outputs", "required_outputs", "expected_outputs",
    "output_schema", "result_fields", "output_fields",
]
# Universal fields the Harbor contract always expects in result.json.
_UNIVERSAL = ["case_id", "status", "sources", "uncertainty", "changes"]


def _find_contract(case):
    for k in _CONTRACT_KEYS:
        v = case.get(k)
        if isinstance(v, dict) and v:
            return v
    return {}


def _fields_of(contract, prefix=""):
    """Flatten a contract dict to a list of dotted paths."""
    fields = []
    if not isinstance(contract, dict):
        return fields
    for k, v in contract.items():
        path = f"{prefix}.{k}" if prefix else k
        if isinstance(v, dict):
            fields.extend(_fields_of(v, path))
        else:
            fields.append(path)
    return fields


def _has_path(obj, dotted):
    cur = obj
    for part in dotted.split("."):
        if isinstance(cur, dict) and part in cur:
            cur = cur[part]
        else:
            return False
    return True


def main():
    p = argparse.ArgumentParser()
    p.add_argument("case_json")
    p.add_argument("result_json")
    p.add_argument("--out")
    args = p.parse_args()

    with open(args.case_json, "r", encoding="utf-8-sig") as f:
        case = json.load(f)
    with open(args.result_json, "r", encoding="utf-8-sig") as f:
        result = json.load(f)

    contract = _find_contract(case)
    required = sorted(set(_UNIVERSAL) | set(_fields_of(contract)))
    missing = [f for f in required if not _has_path(result, f)]
    report = {
        "case_id": case.get("case_id") or case.get("id"),
        "contract_keys_used": _CONTRACT_KEYS,
        "required_fields": required,
        "missing_fields": missing,
        "complete": len(missing) == 0,
        "result_top_level_keys": sorted(result.keys()),
    }
    payload = json.dumps(report, ensure_ascii=False, indent=2)
    if args.out:
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(payload)
        print(args.out)
    else:
        print(payload)
    sys.exit(0 if report["complete"] else 1)


if __name__ == "__main__":
    main()
