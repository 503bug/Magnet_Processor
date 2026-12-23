"""离线单元测试：不联网、不调用真实 API。运行: python -m unittest discover -s tests"""
import json
import os
import subprocess
import sys
import tempfile
import time
import unittest
import zipfile
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from types import SimpleNamespace

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import magnet_processor as mp
from openpyxl import Workbook


def make_result(cell, row, status='ok', name='Movie'):
    return {'magnet': cell, 'magnet_key': mp.magnet_key(cell), 'name': name,
            'count': 3, 'size': '1.00 GB', 'screenshots': [], 'temp_files': [],
            'row_num': row, 'status': status, 'extra': []}


class MagnetProcessorTest(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix='magnet-test-'))
        self.inp = self.tmp / 'Input'
        self.out = self.tmp / 'Output'
        self.inp.mkdir()
        self.out.mkdir()
        self.deadline = time.time() + 3600
        self._orig = (mp.ProcessPoolExecutor, mp.BATCH_SIZE, mp._process_row_worker, mp.time)
        mp.ProcessPoolExecutor = ThreadPoolExecutor
        mp.BATCH_SIZE = 2
        mp.time = SimpleNamespace(time=time.time, sleep=lambda s: None)

    def tearDown(self):
        (mp.ProcessPoolExecutor, mp.BATCH_SIZE,
         mp._process_row_worker, mp.time) = self._orig

    def make_xlsx(self, name, rows, header=('链接',)):
        wb = Workbook()
        ws = wb.active
        if header:
            ws.append(list(header))
        for row in rows:
            ws.append(list(row) if isinstance(row, (list, tuple)) else [row])
        path = self.inp / name
        wb.save(path)
        return path

    def test_blank_row_skipped_not_truncating(self):
        f = self.make_xlsx('A.xlsx', [
            ['magnet:?xt=urn:btih:AAA', None, None, None, 'note'],
            [None],
            ['magnet:?xt=urn:btih:BBB', None, None, None, 42],
        ], header=('链接', 'n', 'c', 's', '备注'))
        headers, rows = mp.read_input_file(f)
        self.assertEqual(len(rows), 2)
        self.assertEqual(rows[0][2], ['note'])
        self.assertEqual(rows[1][2], [42])
        self.assertEqual(headers[-1], '备注')

    def test_headerless_first_row_is_data(self):
        f = self.make_xlsx('A.xlsx', ['magnet:?xt=urn:btih:AAA',
                                      'magnet:?xt=urn:btih:BBB'], header=None)
        headers, rows = mp.read_input_file(f)
        self.assertEqual(len(rows), 2)
        self.assertEqual(headers[:4], mp.DEFAULT_HEADERS)

    def test_formula_cell_magnet_extracted(self):
        wb = Workbook()
        ws = wb.active
        ws.append(['链接'])
        ws.append(['="magnet:?xt=urn:btih:FORMULA1"'])
        f = self.inp / 'F.xlsx'
        wb.save(f)
        _headers, rows = mp.read_input_file(f)
        self.assertEqual(len(rows), 1)
        self.assertIn('FORMULA1', rows[0][1])

    def test_corrupt_file_raises_and_not_completed(self):
        f = self.inp / 'Bad.xlsx'
        f.write_bytes(b'junk')
        pm = mp.ProgressManager(self.inp, self.out)
        processed, status = mp.process_single_file(
            f, 'Bad', self.out, pm, self.deadline)
        self.assertEqual(status, 'read_error')
        self.assertFalse(pm.is_file_completed(f))

    def test_transient_batch_blocked_then_error_after_max(self):
        f = self.make_xlsx('A.xlsx', ['magnet:?xt=urn:btih:AAA'])
        mp._process_row_worker = lambda args: make_result(
            args[0], args[1], 'error_transient', 'Error')
        pm = mp.ProgressManager(self.inp, self.out)
        processed, status = mp.process_single_file(
            f, 'A', self.out, pm, self.deadline, cache=mp.ResultCache())
        self.assertEqual((processed, status), (0, 'blocked'))
        self.assertEqual(pm.get_processed_rows(f), 0)
        self.assertEqual(pm.peek_file_state(f)['blocked_runs'], 1)

        state = pm.get_file_state(f)
        state['blocked_runs'] = mp.MAX_BLOCKED_RUNS - 1
        pm.save_state()
        processed, status = mp.process_single_file(
            f, 'A', self.out, pm, self.deadline, cache=mp.ResultCache())
        self.assertEqual(status, 'done')
        self.assertEqual(pm.peek_file_state(f)['failed_rows'], [2])
        self.assertEqual(pm.peek_file_state(f)['failed_batches'], [1])

    def test_screenshot_transient_retried(self):
        f = self.make_xlsx('A.xlsx', ['magnet:?xt=urn:btih:AAA'])
        calls = {'n': 0}

        def worker(args):
            calls['n'] += 1
            if calls['n'] == 1:
                return make_result(args[0], args[1], 'screenshot_transient')
            return make_result(args[0], args[1])

        mp._process_row_worker = worker
        pm = mp.ProgressManager(self.inp, self.out)
        processed, status = mp.process_single_file(
            f, 'A', self.out, pm, self.deadline, cache=mp.ResultCache())
        self.assertEqual(status, 'done')
        self.assertEqual(calls['n'], 2)

    def test_duplicate_magnet_queried_once(self):
        f = self.make_xlsx('A.xlsx', ['magnet:?xt=urn:btih:SAME&dn=x',
                                      'magnet:?xt=urn:btih:same&dn=y',
                                      'magnet:?xt=urn:btih:SAME'])
        calls = {'n': 0}

        def worker(args):
            calls['n'] += 1
            return make_result(args[0], args[1])

        mp._process_row_worker = worker
        pm = mp.ProgressManager(self.inp, self.out)
        cache = mp.ResultCache()
        processed, status = mp.process_single_file(
            f, 'A', self.out, pm, self.deadline, cache=cache)
        self.assertEqual(status, 'done')
        self.assertEqual(processed, 3)
        self.assertEqual(calls['n'], 1)
        cache.close()

    def test_worker_exception_not_dropped(self):
        f = self.make_xlsx('A.xlsx', ['magnet:?xt=urn:btih:AAA'])

        def boom(args):
            raise RuntimeError('worker died')

        mp._process_row_worker = boom
        pm = mp.ProgressManager(self.inp, self.out)
        processed, status = mp.process_single_file(
            f, 'A', self.out, pm, self.deadline, cache=mp.ResultCache())
        self.assertEqual((processed, status), (0, 'blocked'))

    def test_formula_injection_not_written(self):
        batch = [dict(magnet='magnet:?x', name='=HYPERLINK("http://evil")',
                      count=1, size='1 B', temp_files=[], extra=['=1+1'])]
        mp.save_batch_to_file(batch, mp.DEFAULT_HEADERS + ['备注'], 9, self.out, 'F')
        xml = zipfile.ZipFile(self.out / '0009_F.xlsx').read(
            'xl/worksheets/sheet1.xml').decode()
        self.assertNotIn('<f>', xml)
        self.assertNotIn('<f ', xml)

    def test_api_classification(self):
        orig_limiter = mp.get_rate_limiter
        orig_requests = mp.requests
        mp.get_rate_limiter = lambda: SimpleNamespace(acquire=lambda deadline=None: True)

        class Resp:
            def __init__(self, code, data=None, text=''):
                self.status_code, self._data, self.text = code, data, text

            def json(self):
                if isinstance(self._data, Exception):
                    raise self._data
                return self._data

        seq = []
        mp.requests = SimpleNamespace(get=lambda *a, **k: seq.pop(0),
                                      exceptions=orig_requests.exceptions)
        try:
            seq[:] = [Resp(200, {'name': 'X', 'count': '5', 'size': '2048',
                                 'screenshots': None})]
            info, transient = mp.get_magnet_info('magnet:?x')
            self.assertEqual(info['count'], 5)
            self.assertEqual(info['screenshots'], [])
            seq[:] = [Resp(404, text='no')]
            self.assertEqual(mp.get_magnet_info('magnet:?x'), (None, False))
            seq[:] = [Resp(503)] * mp.API_MAX_RETRIES
            self.assertEqual(mp.get_magnet_info('magnet:?x'), (None, True))
            # 已过截止时间：直接临时失败，不发请求
            self.assertEqual(
                mp.get_magnet_info('magnet:?x', deadline=time.time() - 1),
                (None, True))
        finally:
            mp.get_rate_limiter = orig_limiter
            mp.requests = orig_requests

    def test_unsafe_image_url_blocked(self):
        self.assertFalse(mp._is_safe_image_url('http://127.0.0.1/x.jpg'))
        self.assertFalse(mp._is_safe_image_url('http://192.168.1.1/x.jpg'))
        self.assertFalse(mp._is_safe_image_url('file:///etc/passwd'))
        self.assertFalse(mp._is_safe_image_url('http://localhost/x.jpg'))
        self.assertTrue(mp._is_safe_image_url('https://cdn.example.com/x.jpg'))
        path, transient = mp.download_and_convert_to_jpeg('http://127.0.0.1/x.jpg')
        self.assertIsNone(path)
        self.assertFalse(transient)

    def test_progress_corrupt_backup(self):
        (self.out / '.progress.json').write_text('{corrupt')
        pm = mp.ProgressManager(self.inp, self.out)
        self.assertEqual(pm.state, {})
        self.assertEqual(len(list(self.out.glob('.progress.json.corrupt-*'))), 1)

    def test_completed_changed_and_new_file(self):
        fa = self.make_xlsx('A.xlsx', ['magnet:?xt=urn:btih:1'])
        pm = mp.ProgressManager(self.inp, self.out)
        self.assertEqual([f.name for f, _ in
                          mp.get_unprocessed_files(self.inp, self.out, pm)], ['A.xlsx'])
        pm.mark_file_processed(fa)
        self.assertEqual(mp.get_unprocessed_files(self.inp, self.out, pm), [])
        self.make_xlsx('B.xlsx', ['magnet:?xt=urn:btih:2'])
        self.assertEqual([f.name for f, _ in
                          mp.get_unprocessed_files(self.inp, self.out, pm)], ['B.xlsx'])
        (self.out / '0001_A.xlsx').write_bytes(b'old')
        self.make_xlsx('A.xlsx', ['magnet:?xt=urn:btih:CHANGED'])
        names = [f.name for f, _ in mp.get_unprocessed_files(self.inp, self.out, pm)]
        self.assertIn('A.xlsx', names)
        self.assertFalse((self.out / '0001_A.xlsx').exists())

    def test_stale_input_cleanup(self):
        fa = self.make_xlsx('A.xlsx', ['magnet:?xt=urn:btih:1'])
        self.make_xlsx('B.xlsx', ['magnet:?xt=urn:btih:2'])
        pm = mp.ProgressManager(self.inp, self.out)
        mp.get_unprocessed_files(self.inp, self.out, pm)
        (self.out / '0001_A.xlsx').write_bytes(b'old')
        fa.unlink()
        mp.get_unprocessed_files(self.inp, self.out, pm)
        self.assertFalse((self.out / '0001_A.xlsx').exists())
        self.assertNotIn(str(fa), pm.state)

    def test_retry_failed_rewinds(self):
        f = self.make_xlsx('A.xlsx', ['magnet:?xt=urn:btih:1'])
        pm = mp.ProgressManager(self.inp, self.out)
        state = pm.get_file_state(f)
        state.update({'processed_rows': 100, 'completed': True,
                      'batches_created': [1, 2], 'failed_rows': [60],
                      'failed_batches': [2], 'batch_size': 50, 'base_name': 'A'})
        pm.save_state()
        (self.out / '0001_A.xlsx').write_bytes(b'x')
        (self.out / '0002_A.xlsx').write_bytes(b'y')
        self.assertTrue(mp.prepare_retry_failed(self.inp, self.out, pm))
        state = pm.peek_file_state(f)
        self.assertEqual(state['processed_rows'], 50)
        self.assertFalse(state['completed'])
        self.assertEqual(state['failed_rows'], [])
        self.assertTrue((self.out / '0001_A.xlsx').exists())
        self.assertFalse((self.out / '0002_A.xlsx').exists())

    def test_git_commit_stages_deletions(self):
        repo = self.tmp / 'repo'
        repo.mkdir()

        def git(*args):
            return subprocess.run(['git', '-C', str(repo)] + list(args),
                                  capture_output=True, text=True)

        bare = self.tmp / 'bare.git'
        subprocess.run(['git', 'init', '--bare', '-q', str(bare)])
        git('init', '-q')
        git('config', 'user.email', 't@t')
        git('config', 'user.name', 't')
        (repo / 'Output').mkdir()
        (repo / 'Output' / '.progress.json').write_text('{}')
        (repo / 'Output' / '0001_A.xlsx').write_bytes(b'x')
        (repo / 'Output' / '0002_A.xlsx').write_bytes(b'y')
        git('add', '-A')
        git('commit', '-qm', 'init')
        git('remote', 'add', 'origin', str(bare))
        git('push', '-q', '-u', 'origin', 'HEAD')
        # 删除旧批次 + 更新新批次
        (repo / 'Output' / '0001_A.xlsx').unlink()
        (repo / 'Output' / '0002_A.xlsx').write_bytes(b'y2')
        cwd = os.getcwd()
        os.chdir(repo)
        try:
            ok = mp.git_commit_files(Path('Output'), '0002_A.xlsx')
        finally:
            os.chdir(cwd)
        self.assertTrue(ok)
        committed = git('show', '--name-status', '--format=', 'HEAD').stdout
        self.assertIn('D\tOutput/0001_A.xlsx', committed)
        self.assertIn('M\tOutput/0002_A.xlsx', committed)


if __name__ == '__main__':
    unittest.main()
