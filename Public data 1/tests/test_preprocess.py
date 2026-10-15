import hashlib
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
import zipfile

from solver.preprocess import normalize_text,numeric_text,query_features
from solver.workbook import Workbook
from solver.engine import Executor,format_answer
from solver.local import age_plan,table_plan,semantic_plan
from solver.client import parse_response

ROOT=Path(__file__).resolve().parents[1]
NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'


def fixture(path,date1904=False):
    with zipfile.ZipFile(path,'w') as z:
        z.writestr('xl/workbook.xml',f'<workbook xmlns="{NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><workbookPr date1904="{int(date1904)}"/><sheets><sheet name="Hidden Data" sheetId="1" r:id="rId1" state="hidden"/></sheets></workbook>')
        z.writestr('xl/_rels/workbook.xml.rels','<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>')
        z.writestr('xl/styles.xml',f'<styleSheet xmlns="{NS}"><cellXfs><xf numFmtId="0"/><xf numFmtId="10"/><xf numFmtId="14"/></cellXfs></styleSheet>')
        z.writestr('xl/worksheets/sheet1.xml',f'''<worksheet xmlns="{NS}"><cols><col min="5" max="5" hidden="1"/></cols><sheetData>
        <row r="1"><c r="A1" t="inlineStr"><is><t>Birth</t></is></c><c r="B1" t="inlineStr"><is><t>Amount</t></is></c></row>
        <row r="2" hidden="1"><c r="A2" t="d"><v>2024-01-01</v></c><c r="B2" t="inlineStr"><is><t>1,234</t></is></c><c r="C2" t="inlineStr"><is><t>12.5%</t></is></c><c r="D2" t="inlineStr"><is><t>0012</t></is></c><c r="E2" t="inlineStr"><is><t>(45.5)</t></is></c></row>
        <row r="3"><c r="A3" t="inlineStr"><is><t> - </t></is></c><c r="B3"><f>SUM(B2,1)</f></c><c r="C3" t="e"><v>#SPILL!</v></c><c r="D3" t="inlineStr"><is><t>1,25</t></is></c><c r="E3" s="1"><v>0.125</v></c><c r="F3" s="2"><v>45292</v></c></row>
        </sheetData><mergeCells><mergeCell ref="B1:C1"/></mergeCells></worksheet>''')


class PreprocessTests(unittest.TestCase):
    def test_unicode_whitespace_and_wrapped_words(self):
        self.assertEqual(normalize_text('Trans-\nportation\u00a0 and\tutilities'), 'Transportation and utilities')
        self.assertEqual(normalize_text('Leisure\r\nand\nhospitality\u200b'), 'Leisure and hospitality')

    def test_numbers_are_conservative(self):
        for text,value in [('1,234',1234),('(12.5)',-12.5),('12.5%',12.5),('1e3',1000),('-0.5',-.5)]:
            self.assertEqual(numeric_text(text)[0],value)
        for text in ['0012','1,25','-','N/A','1 234','1.234,56','inf','NaN','1e999']:
            self.assertIsNone(numeric_text(text))

    def test_fixture_dates_formulas_missing_errors_and_visibility(self):
        with tempfile.TemporaryDirectory() as temp:
            path=Path(temp)/'test.xlsx'; fixture(path)
            before=hashlib.sha256(path.read_bytes()).hexdigest()
            book=Workbook(path); sheet='Hidden Data'; info=book.preprocessed['sheets'][sheet]
            self.assertEqual(book.value(sheet,'B2'),1234)
            self.assertEqual(book.raw_sheets[sheet]['B2'],'1,234')
            self.assertEqual(book.value(sheet,'D2'),'0012')
            self.assertEqual(book.value(sheet,'A2'),45292)
            self.assertEqual(book.value(sheet,'C2'),12.5)
            self.assertEqual(info['native_percent_fraction_cells'],['E3'])
            self.assertEqual(info['date_style_cells'],['F3'])
            self.assertEqual(info['sheet_state'],'hidden')
            self.assertEqual(info['hidden_rows'],['2'])
            self.assertTrue(info['hidden_columns'])
            for address in ['A3','B3','C3']:
                with self.assertRaises(ValueError): book.value(sheet,address)
            kinds={w['kind'] for w in info['warnings']}
            self.assertTrue({'missing_marker','formula_without_cached_value','excel_error','ambiguous_numeric_text'}<=kinds)
            self.assertEqual(before,hashlib.sha256(path.read_bytes()).hexdigest())
            fixture(path,True); self.assertEqual(Workbook(path).value(sheet,'A2'),45292-1462)

    def test_public_context_and_duplicate_labels(self):
        book=Workbook(ROOT/'xlsx_files/p4_t04.xlsx'); sheet=next(iter(book.sheets)); info=book.preprocessed['sheets'][sheet]
        self.assertIn('unemployment rate',info['repeated_row_labels'])
        self.assertTrue(any('Some college' in x['text'] for x in info['column_headers']['5']))
        self.assertIn('\n',book.raw_sheets[sheet]['E6'])

    def test_format_and_parser_edges(self):
        self.assertEqual(query_features('Answer as two integers, without units.')['arity'],2)
        self.assertEqual(query_features('For women and men, in 2024')['demographics'],['women','men'])
        self.assertEqual(format_answer(-.001,'decimal2'),'0.00')
        self.assertTrue(format_answer(1e100,'decimal2').endswith('.00'))
        for content in ['{}','{"plans": null}','not json']:
            with self.assertRaises((ValueError,KeyError,TypeError)): parse_response(content)

    def test_cli_preprocess_and_bad_workbook_isolation(self):
        with tempfile.TemporaryDirectory() as temp:
            folder=Path(temp); (folder/'broken.xlsx').write_text('not a zip')
            fixture(folder/'valid.xlsx')
            queries=[{'id':'a','file_name':'broken.xlsx','query':'A question'},{'id':'b','file_name':'valid.xlsx','query':'A question'}]
            source=folder/'queries.json'; source.write_text(json.dumps(queries))
            output=folder/'report.json'
            result=subprocess.run([sys.executable,str(ROOT/'main.py'),'--xlsx-dir',str(folder),'--queries',str(source),'--output',str(output),'--preprocess-only'],capture_output=True)
            self.assertEqual(result.returncode,1)
            outdir=folder/'inputs'; outdir.mkdir()
            (folder/'broken.xlsx').rename(outdir/'broken.xlsx'); (folder/'valid.xlsx').rename(outdir/'valid.xlsx')
            result=subprocess.run([sys.executable,str(ROOT/'main.py'),'--xlsx-dir',str(outdir),'--queries',str(source),'--output',str(output),'--preprocess-only'],capture_output=True)
            self.assertEqual(result.returncode,2,result.stderr)
            report=json.loads(output.read_text())
            self.assertEqual(len(report['workbooks']),1); self.assertEqual(len(report['load_errors']),1)

    def test_metamorphic_age_shifted_columns_and_rows(self):
        book=Workbook(ROOT/'xlsx_files/p4_t01.xlsx'); sheet=next(iter(book.sheets))
        from solver.workbook import coordinates
        def shifted(address):
            row,col=coordinates(address); name=''; col+=2
            while col: col,x=divmod(col-1,26); name=chr(65+x)+name
            return f'{name}{row+5}'
        book.sheets={'Renamed':{shifted(a):v for a,v in book.sheets[sheet].items()}}
        book.metadata={'Renamed':{'types':{shifted(a):v for a,v in book.metadata[sheet].get('types',{}).items()}}}
        query={'id':'new-id','query':'What score did the second-oldest person receive? Answer with only the integer score.'}
        plan=age_plan(book,query)
        self.assertEqual(plan['sheet'],'Renamed')
        self.assertEqual(Executor(book,'Renamed').execute(plan['expression']),83)

    def test_ambiguous_age_or_demographics_decline_local_solver(self):
        book=Workbook(ROOT/'xlsx_files/p4_t01.xlsx'); sheet=next(iter(book.sheets))
        query={'id':'a','query':'Who was the first-youngest person on admission? Answer with only the last name.'}
        # Force every age equal: no unique youngest candidate.
        for row in range(3,23): book.sheets[sheet][f'F{row}']=book.sheets[sheet][f'E{row}']+10000
        self.assertIsNone(age_plan(book,query))
        book=Workbook(ROOT/'xlsx_files/p4_t05.xlsx')
        self.assertIsNone(table_plan(book,{'id':'a','query':'Identify the industry with the highest number of employed persons aged 16 to 19 for women.'}))


    def test_semantic_totals_and_requested_labels_follow_data(self):
        queries=json.loads((ROOT/'queries.json').read_text(encoding='utf-8'))
        for index,expected in [(11,'35'),(12,'Manufacturing, Construction, Agriculture')]:
            query=dict(queries[index],id='different-id')
            book=Workbook(ROOT/'xlsx_files'/query['file_name']); sheet=next(iter(book.sheets))
            plan=semantic_plan(book,query)
            self.assertIsNotNone(plan)
            self.assertEqual(format_answer(Executor(book,sheet).execute(plan['expression']),plan['format']),expected)
            if index==11:
                book.sheets[sheet]['E7']=123
                book.sheets[sheet]['E9']=999
                plan=semantic_plan(book,query)
                self.assertEqual(Executor(book,sheet).execute(plan['expression']),123)
            else:
                book.sheets[sheet]['M9']=99999
                plan=semantic_plan(book,query)
                self.assertEqual(format_answer(Executor(book,sheet).execute(plan['expression']),'text'),'Agriculture, Manufacturing, Construction')


if __name__=='__main__': unittest.main()
