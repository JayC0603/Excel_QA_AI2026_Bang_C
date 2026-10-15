"""Run real-model end-to-end benchmarks; API key is inherited from environment."""
import argparse
import json
import math
from pathlib import Path
import statistics
import subprocess
import sys
import time

from evaluate import read


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--runs', type=int, default=3)
    parser.add_argument('--workers', type=int, nargs='+', default=[4])
    parser.add_argument('--xlsx-dir', default='xlsx_files')
    parser.add_argument('--queries', default='queries.json')
    parser.add_argument('--reference', default='sample_submission.csv')
    parser.add_argument('--output-dir', type=Path, default=Path('artifacts/benchmark'))
    parser.add_argument('--model', default='qwen/qwen3.7-flash')
    parser.add_argument('--base-url', default='https://openrouter.ai/api/v1')
    args = parser.parse_args()
    if args.runs < 1 or any(w < 1 for w in args.workers): parser.error('Positive runs and workers required')
    import os
    if not os.getenv('OPENROUTER_API_KEY'): parser.error('Set OPENROUTER_API_KEY first')
    expected = read(args.reference)
    args.output_dir.mkdir(parents=True, exist_ok=True)
    summary = []
    for workers in args.workers:
        runs = []
        for run in range(args.runs):
            prefix = args.output_dir / f'w{workers}_run{run+1}'
            output = prefix.with_suffix('.csv')
            command = [sys.executable, str(Path(__file__).with_name('main.py')), '--xlsx-dir', args.xlsx_dir, '--queries', args.queries, '--output', str(output), '--trace', str(prefix.with_suffix('.json')), '--workers', str(workers), '--openrouter-model', args.model, '--openrouter-base-url', args.base_url]
            started = time.monotonic()
            try:
                process = subprocess.run(command, capture_output=True, timeout=120)
                elapsed = time.monotonic()-started
                prefix.with_suffix('.log').write_bytes(process.stderr)
                actual = read(output) if output.exists() else {}
                correct = sum(actual.get(k) == v for k, v in expected.items())
                row = {'run': run+1, 'seconds': elapsed, 'exit_code': process.returncode, 'accuracy': correct/len(expected) if expected else 1, 'correct': correct, 'total': len(expected), 'extra_ids': sorted(set(actual)-set(expected))}
            except subprocess.TimeoutExpired:
                row = {'run': run+1, 'seconds': time.monotonic()-started, 'exit_code': 'timeout', 'accuracy': 0}
            runs.append(row)
            print(json.dumps({'workers': workers, **row}), flush=True)
        times = sorted(r['seconds'] for r in runs)
        summary.append({'workers': workers, 'runs': runs, 'median_seconds': statistics.median(times), 'p95_seconds': times[math.ceil(.95*len(times))-1], 'mean_accuracy': statistics.mean(r['accuracy'] for r in runs)})
        (args.output_dir/'summary.json').write_text(json.dumps(summary, indent=2), encoding='utf-8')
    print('Small run counts provide only a rough p95 estimate. Results: ' + str(args.output_dir/'summary.json'))


if __name__ == '__main__': main()
