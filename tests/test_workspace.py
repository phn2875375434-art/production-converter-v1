from datetime import date
import json
from pathlib import Path
import threading
import time
from tempfile import TemporaryDirectory
import unittest
from urllib.error import HTTPError
from urllib.request import Request, urlopen
from zipfile import ZipFile

from server import make_server
from bom_plan import generate_bom_plan, load_bom_plan
from order_numbers import reserve_bom_order_numbers
from workbook_fixture import workbook
from xlsx_xml import read_sheet_rows


def source_workbook(orphan=False):
    row = ['SC-1', 'SKU1', 30, 'SKU1-链条', '链条', 'M1', 0.2, 'm', '链条']
    orders = [
        ['生产单号', '货号', '订单数量', 'BOM明细', '材料别名', '物料编号', '单件用量', '单位', '材料类别'],
        row,
    ]
    if orphan:
        orders.append([None, *row[1:]])
    return workbook({
        '生产订单用料表': orders,
        '材料表': [
            ['材料编号', '材料名称', '单位', '材料类别'],
            ['M1', '链条', 'm', '链条'],
            ['M2', '扣件', '个', '配件'],
        ],
        'BOM单': [
            ['货号', '材料编号', '材料名称', '单件用量', '单位', '材料类别', '部件编号'],
            ['SKU1', 'M1', '链条', 0.2, 'm', '链条', '1'],
        ],
        '产品款式表': [['货号', '产品名称'], ['SKU1', '样品']],
    })


class WorkspaceTests(unittest.TestCase):
    def test_bom_repeated_material_rows_are_counted_separately(self):
        usages = [0.3, 0.3, 0.3, 0.2, 0.2]
        self.path.write_bytes(workbook({
            'BOM单': [
                ['货号', '材料编号', '材料名称', '单件用量', '单位', '货号＋材料名称'],
                *[['SKU1', 'M1', '链条', usage, 'm', 'SKU1-链条-'] for usage in usages],
            ],
            '材料表': [['材料编号', '材料名称', '单位', '材料类别'], ['M1', '链条', 'm', '链条']],
            '产品款式表': [['货号'], ['SKU1']],
        }))
        plan = load_bom_plan(self.path)
        self.assertEqual(plan.styles['SKU1'].problems, [])
        output, _ = generate_bom_plan(plan, {'SKU1': 10}, self.path.parent / 'export', include_images=False)
        details = [row for row in read_sheet_rows(output, '用料明细') if 'M1' in row]
        self.assertEqual(len(details), 5)
        summary = next(row for row in read_sheet_rows(output, '备料汇总') if 'M1' in row)
        self.assertEqual(float(summary[4]), 13)

    def setUp(self):
        directory = Path(self.enterContext(TemporaryDirectory()))
        self.path = directory / 'fixture.xlsx'
        self.server = make_server(port=0, storage=directory / 'runtime')
        self.addCleanup(self.server.server_close)
        worker = threading.Thread(target=self.server.serve_forever, kwargs={'poll_interval': 0.01}, daemon=True)
        worker.start()
        self.addCleanup(worker.join, 2)
        self.addCleanup(self.server.shutdown)
        self.url = f'http://127.0.0.1:{self.server.server_port}'

    def get(self, route):
        with urlopen(self.url + route, timeout=5) as response:
            return response.read()

    def state(self):
        return json.loads(self.get('/api/state'))

    def post(self, route, **payload):
        state = self.state()
        body = dict(snapshot=state['snapshot'], revision=state['revision'], **payload)
        request = Request(self.url + '/api/' + route, json.dumps(body).encode(), {
            'Content-Type': 'application/json', 'X-Local-Token': state['token'],
        })
        with urlopen(request, timeout=5) as response:
            return json.load(response)

    def wait_for_job(self):
        deadline = time.monotonic() + 10
        while time.monotonic() < deadline:
            state = self.state()
            if state['job']['status'] != 'running':
                self.assertEqual(state['job']['status'], 'done', state['job']['error'])
                return state
            time.sleep(0.02)
        self.fail('Background job did not finish')

    def import_fixture(self, orphan=False):
        self.path.write_bytes(source_workbook(orphan))
        self.post('import', path=str(self.path))
        return self.wait_for_job()

    def test_order_edit_and_generate(self):
        self.assertIn(b'V1.0', self.get('/'))
        self.assertIn(b'globalOrderBlockers', self.get('/app.js'))
        self.import_fixture()
        original_workbook = self.path.read_bytes()
        self.post('material', order='SC-1', operation='add', code='M2',
                  usage=2, reason='合成数据验证', confirmed=True)
        detail = json.loads(self.get('/api/detail?order=SC-1'))
        self.assertEqual(detail['row_counts']['added'], 1)
        self.post('generate', mode='orders', selected=['SC-1'], review=True)
        record = self.wait_for_job()['history'][0]
        self.assertGreaterEqual(len(record['files']), 2)
        downloaded = self.get(f"/api/file?id={record['id']}&index=0")
        self.assertEqual(downloaded, Path(record['files'][0]['path']).read_bytes())
        summary = next(Path(entry['path']) for entry in record['files'] if '备料汇总' in entry['name'])
        rows = str(read_sheet_rows(summary, '用料明细'))
        self.assertIn('M2', rows)
        self.assertIn('60', rows)
        self.assertEqual(self.path.read_bytes(), original_workbook)

    def test_global_order_blocker_does_not_block_bom(self):
        state = self.import_fixture(orphan=True)
        self.assertEqual(len(state['order_blockers']), 1)
        blocker = state['order_blockers'][0]
        self.assertEqual(blocker['field'], '生产单号')
        self.assertIn('第 3 行', blocker['location'])
        with self.assertRaises(HTTPError) as failure:
            self.post('generate', mode='orders', selected=['SC-1'], review=True)
        self.assertEqual(failure.exception.code, 400)
        self.post('generate', mode='bom', quantities={'SKU1': 10}, review=True)
        record = self.wait_for_job()['history'][0]
        first_number, = record['order_numbers']
        self.assertRegex(first_number, r'^SKU1-\d{4}-01$')
        files = [Path(item['path']) for item in record['files']]
        production = next(path for path in files if path.name.startswith('生产单_'))
        output = next(path for path in files if path.name.startswith('备料汇总_'))
        from converter import TEMPLATE_SHEET_NAME
        self.assertIn(first_number, str(read_sheet_rows(production, TEMPLATE_SHEET_NAME)))
        with ZipFile(output) as archive:
            self.assertIsNone(archive.testzip())
        details = str(read_sheet_rows(output, '用料明细'))
        self.assertIn('M1', details)
        self.assertIn(first_number, details)

        self.post('generate', mode='bom', quantities={'SKU1': 10}, review=True)
        self.assertEqual(self.wait_for_job()['history'][0]['order_numbers'], [first_number[:-2] + '02'])

    def test_bom_number_sequences_are_persistent_and_per_sku_and_day(self):
        database = self.path.parent / 'sequences.sqlite3'
        day = date(2026, 12, 8)
        self.assertEqual(reserve_bom_order_numbers(database, day, ['A', 'B']),
                         {'A': 'A-1208-01', 'B': 'B-1208-01'})
        self.assertEqual(reserve_bom_order_numbers(database, day, ['A']), {'A': 'A-1208-02'})
        self.assertEqual(reserve_bom_order_numbers(database, day, ['B']), {'B': 'B-1208-02'})
        self.assertEqual(reserve_bom_order_numbers(database, date(2026, 12, 9), ['A']),
                         {'A': 'A-1209-01'})
