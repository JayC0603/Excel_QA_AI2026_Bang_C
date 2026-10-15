"""Compare generated CSV to reference, rejecting malformed submissions."""
import argparse
import csv
import json
from pathlib import Path


def read(path):
    with Path(path).open(encoding='utf-8-sig', newline='') as handle:
        reader = csv.DictReader(handle)
        if reader.fieldnames != ['id', 'answer']: raise ValueError('Expected exactly id,answer')
        rows = list(reader)
    if any(None in row or row['answer'] is None for row in rows): raise ValueError('Malformed CSV row')
    result = {row['id']: row['answer'] for row in rows}
    if len(result) != len(rows): raise ValueError('Duplicate ids')
    return result


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('--prediction', required=True)
    parser.add_argument('--reference', default='sample_submission.csv')
    args = parser.parse_args()
    expected, actual = read(args.reference), read(args.prediction)
    mismatches = [{'id': key, 'expected': value, 'actual': actual.get(key)} for key, value in expected.items() if actual.get(key) != value]
    extra = sorted(set(actual)-set(expected))
    print(json.dumps({'correct': len(expected)-len(mismatches), 'total': len(expected), 'exact_match_accuracy': (len(expected)-len(mismatches))/len(expected) if expected else 1, 'extra_ids': extra, 'mismatches': mismatches}, ensure_ascii=False, indent=2))
    raise SystemExit(1 if mismatches or extra else 0)
