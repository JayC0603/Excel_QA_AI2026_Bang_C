import argparse
import concurrent.futures
import csv
import json
import os
from pathlib import Path
import sys
import threading
import queue
import re
import time

from solver.client import Client
from solver.engine import Executor, format_answer
from solver.workbook import Workbook
from solver.local import age_plan, table_plan, semantic_plan
from solver.preprocess import query_features


def log(event, **fields):
    print(json.dumps({'event': event, **fields}, ensure_ascii=False), file=sys.stderr, flush=True)


def solve_group(book, queries, client, deadline, request_timeout, publish=None):
    answers, traces, errors = {}, {}, {}
    table = book.render()
    for query in queries:
        try:
            plan = age_plan(book, query) or table_plan(book, query) or semantic_plan(book,query)
        except (ValueError, TypeError, KeyError, IndexError):
            plan = None
        if plan is None: continue
        try:
            executor = Executor(book, plan['sheet'])
            answer = format_answer(executor.execute(plan['expression']), plan['format'])
            answers[query['id']] = answer
            traces[query['id']] = {'plan': plan, 'sources': sorted(set(executor.sources)), 'answer':answer, 'attempt':0, 'provider':'local'}
        except (ValueError, TypeError, IndexError):
            continue
    if answers and publish: publish((dict(answers), dict(traces), {}))
    pending = [q for q in queries if q['id'] not in answers]
    if not pending: return answers, traces, errors
    for attempt in range(2):
        remaining = deadline - time.monotonic()
        if remaining < 3: break
        request_started = time.monotonic()
        log('request_started', ids=[q['id'] for q in pending], attempt=attempt+1)
        try:
            plans = client.plan(table, pending, min(request_timeout, remaining - 1), errors or None)
            expected = {q['id'] for q in pending}
            counts = {}
            for plan in plans:
                if isinstance(plan, dict):
                    identifier = plan.get('id')
                    if isinstance(identifier, str): counts[identifier] = counts.get(identifier, 0) + 1
            for query in pending:
                identifier = query['id']
                try:
                    if counts.get(identifier) != 1: raise ValueError('Missing or duplicate plan')
                    plan = next(p for p in plans if isinstance(p, dict) and p.get('id') == identifier)
                    question = query['query'].lower()
                    expression = plan['expression']
                    if re.search(r'\b(youngest|oldest)\b', question) and not any(f+'(' in expression for f in ('AGE_RANK', 'RANK')):
                        raise ValueError('Age ranking question requires AGE_RANK or RANK over all candidate rows; do not replace with a guessed direct cell')
                    features = query_features(query['query'])
                    if 'format' in features: plan['format'] = features['format']
                    executor = Executor(book, plan['sheet'])
                    value = executor.execute(plan['expression'])
                    if features.get('arity') and (not isinstance(value,(list,tuple)) or len(value)!=features['arity']):
                        raise ValueError(f'Question requires exactly {features["arity"]} values; return a list expression')
                    if 'average' in question and 'all education levels' in question:
                        from solver.workbook import coordinates
                        source_cells = [s.rsplit('!', 1)[1] for s in executor.sources]
                        rows = {coordinates(s)[0] for s in source_cells}
                        if len(rows) == 1:
                            row = next(iter(rows))
                            expected_cells = {a for a,v in book.sheets[plan['sheet']].items()
                                              if coordinates(a)[0] == row and isinstance(v,(int,float)) and not isinstance(v,bool)}
                            if expected_cells-set(source_cells):
                                raise ValueError('Average across all displayed education levels must include every numeric education column in selected row; missing ' + ','.join(sorted(expected_cells-set(source_cells))))
                    answer = format_answer(value, plan['format'])
                    answers[identifier] = answer
                    traces[identifier] = {'plan': plan, 'sources': sorted(set(executor.sources)), 'answer': answer, 'attempt': attempt + 1}
                    errors.pop(identifier, None)
                except (ValueError, KeyError, TypeError, IndexError, ZeroDivisionError, SyntaxError, OverflowError) as exc:
                    failed_plan = next((p for p in plans if isinstance(p, dict) and p.get('id') == identifier), None)
                    errors[identifier] = {'error': str(exc), 'previous_plan': failed_plan}
            if set(counts) - expected: log('unexpected_plan_ids', count=len(set(counts) - expected))
        except Exception as exc:
            for query in pending: errors[query['id']] = str(exc)
        log('request_finished', ids=[q['id'] for q in pending], attempt=attempt+1,
            seconds=round(time.monotonic()-request_started, 2), errors=dict(errors))
        if publish:
            publish((dict(answers), dict(traces), dict(errors)))
        pending = [q for q in queries if q['id'] not in answers]
        if not pending: break
    return answers, traces, errors


def write_csv(path, queries, answers):
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_name(path.name + '.tmp')
    with temporary.open('w', encoding='utf-8', newline='') as handle:
        writer = csv.writer(handle)
        writer.writerow(['id', 'answer'])
        writer.writerows((q['id'], answers.get(q['id'], '')) for q in queries)
    os.replace(temporary, path)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--xlsx-dir', required=True, type=Path)
    parser.add_argument('--queries', required=True, type=Path)
    parser.add_argument('--output', required=True, type=Path)
    parser.add_argument('--openrouter-key', default=os.getenv('OPENROUTER_API_KEY', ''))
    parser.add_argument('--openrouter-model', default='qwen/qwen3.7-flash')
    parser.add_argument('--openrouter-base-url', default='https://openrouter.ai/api/v1')
    parser.add_argument('--workers', type=int, default=10)
    parser.add_argument('--time-budget', type=float, default=110)
    parser.add_argument('--request-timeout', type=float, default=60)
    parser.add_argument('--trace', type=Path)
    parser.add_argument('--inspect-only', action='store_true')
    parser.add_argument('--preprocess-only', action='store_true', help='Write normalization and structural audit JSON without API calls')
    args = parser.parse_args()
    if args.workers < 1 or args.time_budget < 5 or args.request_timeout <= 0:
        parser.error('workers >= 1, time-budget >= 5, request-timeout > 0 required')
    started = time.monotonic()
    deadline = started + args.time_budget
    queries = json.loads(args.queries.read_text(encoding='utf-8-sig'))
    if not isinstance(queries, list): raise ValueError('queries must be an array')
    seen, groups, books = set(), {}, {}
    root = args.xlsx_dir.resolve()
    if args.output.resolve()==args.queries.resolve() or args.output.resolve().is_relative_to(root):
        raise ValueError('Output must not overwrite input queries or workbook directory')
    if args.trace and (args.trace.resolve()==args.output.resolve() or args.trace.resolve()==args.queries.resolve() or args.trace.resolve().is_relative_to(root)):
        raise ValueError('Trace must be separate from output and input files')
    for q in queries:
        if not isinstance(q,dict) or not isinstance(q.get('id'),(str,int)) or isinstance(q.get('id'),bool):
            raise ValueError('Each query needs a string/integer id')
        identifier = str(q['id'])
        if not identifier.strip(): raise ValueError('Empty input id')
        if identifier in seen: raise ValueError('Duplicate input id')
        seen.add(identifier)
        q['id'] = identifier
        if not isinstance(q.get('query'), str) or not q['query'].strip(): raise ValueError('query must be nonempty text')
        features=query_features(q['query'])
        q['query']=features['normalized']
        if not isinstance(q.get('file_name'),str) or not q['file_name'].strip(): raise ValueError('file_name must be nonempty text')
        path = (root / q['file_name']).resolve()
        if not path.is_relative_to(root): raise ValueError('Workbook outside input directory')
        groups.setdefault(path, []).append(q)
    load_errors={}
    for path in groups:
        try: books[path] = Workbook(path)
        except Exception as exc:
            load_errors[path] = f'Workbook load failed: {type(exc).__name__}: {exc}'
    if args.preprocess_only:
        report={'workbooks':{path.name:book.preprocessed for path,book in books.items()},
                'queries':[{'id':q['id'],'file_name':q['file_name'],**query_features(q['query'])} for q in queries],
                'load_errors':{str(p):e for p,e in load_errors.items()},'elapsed_seconds':time.monotonic()-started}
        args.output.parent.mkdir(parents=True,exist_ok=True)
        args.output.write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf-8')
        log('preprocessed',workbooks=len(books),changed_cells=sum(b.preprocessed['changed_cells'] for b in books.values()),load_errors=len(load_errors),elapsed=round(time.monotonic()-started,3))
        return 2 if load_errors else 0
    if args.inspect_only:
        report = {str(path.name): book.render() for path, book in books.items()}
        args.output.parent.mkdir(parents=True, exist_ok=True)
        args.output.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
        log('inspected', workbooks=len(books), elapsed=time.monotonic()-started)
        return 2 if load_errors else 0
    if not args.openrouter_key: parser.error('Provide --openrouter-key or OPENROUTER_API_KEY')
    answers, traces, errors = {}, {}, {q['id']:load_errors[path] for path in load_errors for q in groups[path]}
    client = Client(args.openrouter_key, args.openrouter_model, args.openrouter_base_url)
    pool = concurrent.futures.ThreadPoolExecutor(max_workers=args.workers)
    progress = queue.Queue()
    futures = {pool.submit(solve_group, books[path], qs, client, deadline-2, args.request_timeout, progress.put): path for path, qs in groups.items() if path in books}
    try:
        for future in concurrent.futures.as_completed(futures, timeout=max(.01, deadline-time.monotonic()-1)):
            path = futures[future]
            try:
                results, evidence, failures = future.result()
                answers.update(results); traces.update(evidence); errors.update(failures)
                log('workbook_complete', file=path.name, solved=len(results), failed=len(failures), elapsed=round(time.monotonic()-started, 2))
            except Exception as exc:
                errors[path.name] = str(exc)
    except concurrent.futures.TimeoutError:
        log('deadline_reached')
    finally:
        pool.shutdown(wait=False, cancel_futures=True)
    while True:
        try:
            results, evidence, failures = progress.get_nowait()
        except queue.Empty:
            break
        answers.update(results); traces.update(evidence); errors.update(failures)
    for identifier in answers: errors.pop(identifier, None)
    for future, path in futures.items():
        if not future.done():
            for query in groups[path]:
                if query['id'] not in answers: errors[query['id']] = 'Global deadline reached before workbook completed'
    write_csv(args.output, queries, answers)
    missing = [q['id'] for q in queries if q['id'] not in answers]
    if args.trace:
        args.trace.parent.mkdir(parents=True, exist_ok=True)
        args.trace.write_text(json.dumps({'elapsed_seconds': time.monotonic()-started, 'answers': traces, 'errors': errors, 'missing': missing}, ensure_ascii=False, indent=2), encoding='utf-8')
    log('finished', solved=len(answers), total=len(queries), missing=missing, elapsed=round(time.monotonic()-started, 2))
    return 2 if missing else 0


if __name__ == '__main__':
    try:
        status = main()
    except Exception as exc:
        log('fatal', error=str(exc))
        status = 1
    # urllib worker sockets can still be blocked after the scheduler deadline.
    # Output is atomically committed and explicitly flushed before terminating them.
    sys.stdout.flush(); sys.stderr.flush()
    os._exit(status)
