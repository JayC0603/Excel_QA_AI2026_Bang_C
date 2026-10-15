import csv
import json
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
import subprocess
import sys
import tempfile
import threading
import time
import unittest

from solver.engine import Executor, format_answer
from solver.workbook import Workbook
from solver.local import age_plan, table_plan

ROOT = Path(__file__).resolve().parents[1]


class EngineTests(unittest.TestCase):
    def setUp(self):
        self.book = Workbook(ROOT / 'xlsx_files/p4_t01.xlsx')
        self.sheet = next(iter(self.book.sheets))

    def test_merged_headers_and_excel_serials_preserved(self):
        self.assertEqual(self.book.value(self.sheet, 'D13'), 'Ngo')
        self.assertIn('B1:D1', self.book.metadata[self.sheet]['merges'])
        self.assertEqual(self.book.value(self.sheet, 'E3'), 38355)

    def test_age_ranking_from_data(self):
        rows = range(3, 23)
        def refs(column): return '[' + ','.join(f'V("{column}{r}")' for r in rows) + ']'
        expression = f'ITEM(AGE_RANK({refs("D")},{refs("E")},{refs("F")}),1)'
        executor = Executor(self.book, self.sheet)
        self.assertEqual(executor.execute(expression), 'Ngo')
        self.assertEqual(len(set(executor.sources)), 60)

    def test_reject_untrusted_expressions_and_missing_data(self):
        for expression in ['__import__("os")', 'V("A1").upper()', 'V("Z999")', '42', '2**10000000']:
            with self.subTest(expression=expression), self.assertRaises(ValueError):
                Executor(self.book, self.sheet).execute(expression)

    def test_output_precision(self):
        self.assertEqual(format_answer([40.6, 37.6], 'list_decimal2'), '40.60, 37.60')
        self.assertEqual(format_answer(False, 'yes_no'), 'No')
        with self.assertRaises(ValueError): format_answer(1.2, 'integer')
        self.assertEqual(format_answer([92], 'integer'), '92')
        self.assertEqual(format_answer('40.6, 37.6', 'list_decimal2'), '40.60, 37.60')
        with self.assertRaises(ValueError): format_answer([1,2], 'integer')
        self.assertEqual(format_answer('Leisure\nand\nhospitality', 'text'), 'Leisure and hospitality')

    def test_sparse_argmax_and_keyword_rank(self):
        book = Workbook(ROOT/'xlsx_files/p4_t03.xlsx')
        executor = Executor(book, next(iter(book.sheets)))
        self.assertEqual(executor.execute('ARGMAX_RANGE("B4:B42","H4:H42",True)'), 'Airline fares')
        executor = Executor(self.book, self.sheet)
        self.assertEqual(executor.execute('RANK([V("D3"),V("D4")],[V("G3"),V("G4")],descending=True)[0]'), 'Dang')
        self.assertEqual(Executor(self.book,self.sheet).execute('JOIN([V("D3"),V("D4")], ", ")'), 'Dang, Pham')

    def test_local_age_plans_respond_to_changed_data(self):
        questions = json.loads((ROOT/'queries.json').read_text(encoding='utf-8'))[:3]
        expected = ['Ngo','83','99']
        for query, answer in zip(questions, expected):
            plan = age_plan(self.book, query)
            self.assertIsNotNone(plan)
            result = Executor(self.book, plan['sheet']).execute(plan['expression'])
            self.assertEqual(format_answer(result, plan['format']), answer)
        self.book.sheets[self.sheet]['G13'] = 999
        plan = age_plan(self.book, questions[2])
        self.assertEqual(Executor(self.book,self.sheet).execute(plan['expression']), 999)
        self.assertIsNone(age_plan(self.book, {'id':'unknown','query':'What score is highest?'}))

    def test_local_table_patterns_and_mutation(self):
        questions = json.loads((ROOT/'queries.json').read_text(encoding='utf-8'))
        for index, expected in [(7,'9017'),(9,'Leisure and hospitality'),(15,'35 hours and over')]:
            query = dict(questions[index], id='unrelated-id')
            book = Workbook(ROOT/'xlsx_files'/query['file_name'])
            plan = table_plan(book,query)
            self.assertIsNotNone(plan)
            result = format_answer(Executor(book,plan['sheet']).execute(plan['expression']),plan['format'])
            self.assertEqual(result, expected)
            if index==7:
                sheet=next(iter(book.sheets)); book.sheets[sheet]['B11']+=100
                plan=table_plan(book,query)
                self.assertEqual(Executor(book,sheet).execute(plan['expression']),9117)

    def test_compact_range_matches_explicit_age_ranking(self):
        executor = Executor(self.book, self.sheet)
        self.assertEqual(executor.execute('ITEM(AGE_RANK(R("D3:D22"),R("E3:E22"),R("F3:F22")),1)'), 'Ngo')
        self.assertEqual(Executor(self.book, self.sheet).execute('MAX(TAKE(AGE_RANK(R("G3:G22"),R("E3:E22"),R("F3:F22")),10))'), 99)
        with self.assertRaises(ValueError): Executor(self.book, self.sheet).execute('R("A22:A3")')
        self.assertEqual(Executor(self.book, self.sheet).execute('ABS_VALUES([V("G3"),-2])'), [92, 2])


class IntegrationTests(unittest.TestCase):
    def test_cli_retry_csv_and_trace(self):
        requests = []
        class Handler(BaseHTTPRequestHandler):
            def log_message(self, *args): pass
            def do_POST(self):
                payload = json.loads(self.rfile.read(int(self.headers['Content-Length'])))
                requests.append(payload)
                user = json.loads(payload['messages'][1]['content'])
                plans = []
                for q in user['questions']:
                    expression = 'V("Z999")' if len(requests) == 1 else 'V("G3")'
                    plans.append({'id': q['id'], 'sheet': 'People', 'expression': expression, 'format': 'integer'})
                body = json.dumps({'choices': [{'finish_reason': 'stop', 'message': {'content': json.dumps({'plans': plans})}}]}).encode()
                self.send_response(200); self.send_header('Content-Length', str(len(body))); self.end_headers(); self.wfile.write(body)
        server = ThreadingHTTPServer(('127.0.0.1', 0), Handler)
        threading.Thread(target=server.serve_forever, daemon=True).start()
        try:
            with tempfile.TemporaryDirectory() as temp:
                folder = Path(temp)
                queries = folder/'queries.json'
                queries.write_text(json.dumps([{'id':'test', 'file_name':'p4_t01.xlsx', 'query':'Score of the first row?'}]))
                output, trace = folder/'submission.csv', folder/'trace.json'
                command = [sys.executable, str(ROOT/'main.py'), '--xlsx-dir', str(ROOT/'xlsx_files'), '--queries', str(queries), '--output', str(output), '--trace', str(trace), '--openrouter-key', 'fake-test-key', '--openrouter-model', 'test/model-from-grader', '--openrouter-base-url', f'http://127.0.0.1:{server.server_port}', '--time-budget', '10']
                result = subprocess.run(command, capture_output=True, text=True, timeout=15)
                self.assertEqual(result.returncode, 0, result.stderr)
                with output.open(newline='') as handle: rows = list(csv.DictReader(handle))
                self.assertEqual(rows, [{'id':'test', 'answer':'92'}])
                self.assertEqual(len(requests), 2)
                self.assertTrue(all(payload['model']=='test/model-from-grader' for payload in requests))
                self.assertIn('repair_feedback', json.loads(requests[1]['messages'][1]['content']))
                self.assertEqual(json.loads(trace.read_text())['answers']['test']['attempt'], 2)
                self.assertNotIn('fake-test-key', result.stderr)
        finally:
            server.shutdown(); server.server_close()

    def test_deadline_emits_valid_incomplete_csv_and_failure_exit(self):
        class SlowHandler(BaseHTTPRequestHandler):
            def log_message(self, *args): pass
            def do_POST(self):
                self.rfile.read(int(self.headers['Content-Length']))
                time.sleep(6)
                try:
                    self.send_response(503); self.end_headers()
                except OSError: pass
        server = ThreadingHTTPServer(('127.0.0.1', 0), SlowHandler)
        server.daemon_threads = True
        threading.Thread(target=server.serve_forever, daemon=True).start()
        try:
            with tempfile.TemporaryDirectory() as temp:
                folder = Path(temp)
                queries = folder/'queries.json'
                queries.write_text(json.dumps([{'id':'test', 'file_name':'p4_t01.xlsx', 'query':'Score?'}]))
                output = folder/'submission.csv'
                started = time.monotonic()
                result = subprocess.run([sys.executable, str(ROOT/'main.py'), '--xlsx-dir', str(ROOT/'xlsx_files'), '--queries', str(queries), '--output', str(output), '--openrouter-key', 'fake', '--openrouter-base-url', f'http://127.0.0.1:{server.server_port}', '--time-budget', '5'], capture_output=True, text=True, timeout=8)
                self.assertEqual(result.returncode, 2, result.stderr)
                self.assertLess(time.monotonic()-started, 7)
                with output.open(newline='') as handle: rows = list(csv.DictReader(handle))
                self.assertEqual(rows, [{'id':'test', 'answer':''}])
        finally:
            server.shutdown(); server.server_close()


if __name__ == '__main__': unittest.main()
