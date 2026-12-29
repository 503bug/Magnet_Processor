"""离线单元测试：不联网、不调用真实 API。运行: python -m unittest discover -s tests"""
import json
import os
import subprocess
import sys
import tempfile
import time
import unittest
from unittest import mock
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
        self._orig = (mp.ProcessPoolExecutor, mp.CHUNK_SIZE, mp.FILE_ROWS,
                      mp._process_row_worker, mp.time)
        mp.ProcessPoolExecutor = ThreadPoolExecutor
        mp.CHUNK_SIZE = 2
        mp.FILE_ROWS = 2
        mp.time = SimpleNamespace(time=time.time, sleep=lambda s: None)

    def tearDown(self):
        (mp.ProcessPoolExecutor, mp.CHUNK_SIZE, mp.FILE_ROWS,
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

    def test_transient_pending_then_marked_after_10_attempts(self):
        f = self.make_xlsx('A.xlsx', ['magnet:?xt=urn:btih:AAA'])
        mp._process_row_worker = lambda args: make_result(
            args[0], args[1], 'error_transient', 'Error')
        pm = mp.ProgressManager(self.inp, self.out)
        processed, status = mp.process_single_file(
            f, 'A', self.out, pm, self.deadline, cache=mp.ResultCache())
        self.assertEqual(status, 'pending_retry')
        self.assertEqual(pm.get_processed_rows(f), 0)
        ck = self.out / '.checkpoint' / 'A' / 'chunk_0.json'
        data = json.loads(ck.read_text())
        self.assertEqual(data['rows'][0]['attempts'], 1)
        self.assertEqual(data['rows'][0]['state'], 'pending')
        # 模拟已累计失败 9 次，下一轮第 10 次仍失败 -> 标注定稿
        data['rows'][0]['attempts'] = 9
        ck.write_text(json.dumps(data))
        processed, status = mp.process_single_file(
            f, 'A', self.out, pm, self.deadline, cache=mp.ResultCache())
        self.assertEqual(status, 'done')
        self.assertEqual(pm.peek_file_state(f)['failed_rows'], [2])
        self.assertFalse(ck.exists())
        from openpyxl import load_workbook
        ws = load_workbook(self.out / '0001_A.xlsx').active
        self.assertEqual(ws.cell(row=2, column=2).value, 'Error（重试10次仍失败）')

    def test_permanent_no_resource_marked_immediately_no_retry(self):
        f = self.make_xlsx('A.xlsx', ['magnet:?xt=urn:btih:AAA'])
        calls = {'n': 0}
        def worker(args):
            calls['n'] += 1
            return make_result(args[0], args[1], 'error_permanent', 'Error')
        mp._process_row_worker = worker
        pm = mp.ProgressManager(self.inp, self.out)
        processed, status = mp.process_single_file(
            f, 'A', self.out, pm, self.deadline, cache=mp.ResultCache())
        self.assertEqual(status, 'done')
        self.assertEqual(calls['n'], 1)
        self.assertEqual(pm.peek_file_state(f).get('failed_rows'), [])
        from openpyxl import load_workbook
        ws = load_workbook(self.out / '0001_A.xlsx').active
        self.assertEqual(ws.cell(row=2, column=2).value, 'Error（无此资源）')

    def test_chunk_checkpoint_and_file_rows(self):
        rows = [f'magnet:?xt=urn:btih:{i:040d}' for i in range(5)]
        f = self.make_xlsx('A.xlsx', rows)
        mp._process_row_worker = lambda args: make_result(args[0], args[1])
        pm = mp.ProgressManager(self.inp, self.out)
        processed, status = mp.process_single_file(
            f, 'A', self.out, pm, self.deadline, cache=mp.ResultCache())
        self.assertEqual((processed, status), (5, 'done'))
        # FILE_ROWS=2 -> 3 个文件（2/2/1 行），检查点已清理
        self.assertEqual(sorted(p.name for p in self.out.glob('*.xlsx')),
                         ['0001_A.xlsx', '0002_A.xlsx', '0003_A.xlsx'])
        self.assertEqual(list((self.out / '.checkpoint').rglob('chunk_*.json')), [])

    def test_screenshot_transient_retried_next_round_without_api(self):
        f = self.make_xlsx('A.xlsx', ['magnet:?xt=urn:btih:AAA'])
        calls = {'n': 0}
        def worker(args):
            calls['n'] += 1
            r = make_result(args[0], args[1], 'screenshot_transient')
            r['screenshots'] = [{'screenshot': 'https://93.184.216.34/x.jpg'}]
            return r
        mp._process_row_worker = worker
        pm = mp.ProgressManager(self.inp, self.out)
        processed, status = mp.process_single_file(
            f, 'A', self.out, pm, self.deadline, cache=mp.ResultCache())
        self.assertEqual(status, 'pending_retry')
        # 下一轮只重下截图，不再调用 worker/API
        orig_dl = mp.download_screenshots_parallel
        mp.download_screenshots_parallel = lambda urls, deadline=None: ([], 0)
        try:
            processed, status = mp.process_single_file(
                f, 'A', self.out, pm, self.deadline, cache=mp.ResultCache())
        finally:
            mp.download_screenshots_parallel = orig_dl
        self.assertEqual(status, 'done')
        self.assertEqual(calls['n'], 1)

    def test_duplicate_magnet_queried_once(self):
        mp.FILE_ROWS = 2000  # 同一分段内去重（定稿清缓存后跨段会重查，见 CacheClearTests）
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
        self.assertEqual(status, 'pending_retry')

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
        self.assertTrue(mp._is_safe_image_url('https://93.184.216.34/x.jpg'))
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
        state.update({'processed_rows': 4, 'next_index': 4, 'completed': True,
                      'batches_created': [1, 2], 'failed_rows': [4],
                      'failed_batches': [2], 'failed_batch_starts': {'2': 2},
                      'base_name': 'A'})
        pm.save_state()
        (self.out / '0001_A.xlsx').write_bytes(b'x')
        (self.out / '0002_A.xlsx').write_bytes(b'y')
        self.assertTrue(mp.prepare_retry_failed(self.inp, self.out, pm))
        state = pm.peek_file_state(f)
        self.assertEqual(state['processed_rows'], 2)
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


def make_xlsx_at(path, hash40):
    wb = Workbook()
    ws = wb.active
    ws.append(['链接'])
    ws.append(['magnet:?xt=urn:btih:' + hash40])
    wb.save(path)


class Round3FixTests(unittest.TestCase):
    def test_safe_url_ip_variants_blocked(self):
        for url in ('http://2130706433/x.jpg', 'http://0x7f000001/x.jpg',
                    'http://0177.0.0.1/x.jpg', 'http://127.1/x.jpg',
                    'http://2852039166/x.jpg', 'http://localhost./x.jpg'):
            self.assertFalse(mp._is_safe_image_url(url), url)

    def test_safe_url_domain_resolving_private_blocked(self):
        with mock.patch.object(mp.socket, 'getaddrinfo',
                               return_value=[(2, 1, 6, '', ('10.0.0.5', 80))]):
            mp._dns_cache.pop('evil.example.com', None)
            self.assertFalse(mp._is_safe_image_url('http://evil.example.com/x.jpg'))

    def test_safe_url_dns_failure_is_unknown(self):
        with mock.patch.object(mp.socket, 'getaddrinfo', side_effect=OSError):
            self.assertIsNone(mp._is_safe_image_url('http://nope.example.com/x.jpg'))

    def test_redirect_exhaustion_is_transient(self):
        resp = mock.Mock(status_code=302, headers={'Location': 'https://93.184.216.34/x.jpg'})
        with mock.patch.object(mp.requests, 'get', return_value=resp), \
                mock.patch.object(mp, '_is_safe_image_url', return_value=True):
            path, transient = mp.download_and_convert_to_jpeg('https://93.184.216.34/a.jpg')
        self.assertIsNone(path)
        self.assertTrue(transient)

    def test_cache_fifo_eviction(self):
        cache = mp.ResultCache(max_entries=2, max_bytes=0)
        try:
            for i in range(3):
                cache.store({'magnet_key': f'k{i}', 'status': 'ok', 'temp_files': []})
            self.assertEqual(list(cache.entries), ['k1', 'k2'])
        finally:
            cache.close()

    def test_cache_byte_cap_eviction(self):
        cache = mp.ResultCache(max_entries=100, max_bytes=10)
        try:
            with tempfile.NamedTemporaryFile(suffix='.jpg', delete=False) as f:
                f.write(b'x' * 100)
                src = f.name
            cache.store({'magnet_key': 'a', 'status': 'ok', 'temp_files': [src]})
            cache.store({'magnet_key': 'b', 'status': 'ok', 'temp_files': [src]})
            self.assertEqual(list(cache.entries), ['b'])
            os.unlink(src)
        finally:
            cache.close()

    def test_batch_api_calls_dedup_and_cache(self):
        link = 'magnet:?xt=urn:btih:' + 'a' * 40
        batch = [(2, link, []), (3, link, []), (4, 'magnet:?xt=urn:btih:' + 'b' * 40, [])]
        cache = mp.ResultCache()
        try:
            self.assertEqual(mp._batch_api_calls(batch, cache), 2)
            cache.store({'magnet_key': mp.magnet_key(link), 'status': 'ok', 'temp_files': []})
            self.assertEqual(mp._batch_api_calls(batch, cache), 1)
        finally:
            cache.close()

    def test_retry_failed_uses_recorded_start(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp = Path(tmp)
            (tmp / 'Input').mkdir()
            (tmp / 'Output').mkdir()
            pm = mp.ProgressManager(tmp / 'Input', tmp / 'Output')
            key = str(tmp / 'Input' / 'A.xlsx')
            pm.state[key] = {'base_name': 'A', 'failed_rows': [120],
                             'failed_batches': [3], 'failed_batch_starts': {'3': 87},
                             'batch_size': 50, 'batches_created': [1, 2, 3],
                             'processed_rows': 150, 'completed': True}
            mp.prepare_retry_failed(tmp / 'Input', tmp / 'Output', pm)
            self.assertEqual(pm.state[key]['processed_rows'], 87)
            self.assertEqual(pm.state[key]['batches_created'], [1, 2])

    def test_stale_cleanup_skipped_when_input_incomplete(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp = Path(tmp)
            (tmp / 'Input').mkdir()
            (tmp / 'Output').mkdir()
            make_xlsx_at(tmp / 'Input' / 'A.xlsx', 'a' * 40)
            pm = mp.ProgressManager(tmp / 'Input', tmp / 'Output')
            for name in ('B', 'C', 'D'):
                pm.state[str(tmp / 'Input' / f'{name}.xlsx')] = {'base_name': name}
                (tmp / 'Output' / f'0001_{name}.xlsx').write_bytes(b'x')
            mp.get_unprocessed_files(tmp / 'Input', tmp / 'Output', pm)
            # 3/3 残留疑似 Input 不完整：条目和批次都保留
            self.assertEqual(len([k for k in pm.state if not k.startswith('_')]), 4)
            self.assertTrue((tmp / 'Output' / '0001_B.xlsx').exists())

    def test_base_name_reservation_avoids_collision(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp = Path(tmp)
            (tmp / 'Input').mkdir()
            (tmp / 'Output').mkdir()
            make_xlsx_at(tmp / 'Input' / 'A.xlsx', 'a' * 40)
            make_xlsx_at(tmp / 'Input' / 'B.xlsx', 'b' * 40)
            pm = mp.ProgressManager(tmp / 'Input', tmp / 'Output')
            # A 沿用旧名 B；B 的计算名也是 B，必须避开
            pm.state[str(tmp / 'Input' / 'A.xlsx')] = {'base_name': 'B'}
            result = dict((p.name, base) for p, base in
                          mp.get_unprocessed_files(tmp / 'Input', tmp / 'Output', pm))
            self.assertEqual(result['A.xlsx'], 'B')
            self.assertNotEqual(result['B.xlsx'], 'B')

    def test_long_header_truncated(self):
        with tempfile.TemporaryDirectory() as tmp:
            results = [{'magnet': 'm', 'name': 'n', 'count': 1, 'size': '1KB',
                        'screenshots': [], 'temp_files': [], 'row_num': 2,
                        'status': 'ok', 'extra': []}]
            name = mp.save_batch_to_file(results, ['磁力链接', 'x' * 40000], 1, Path(tmp), 'A')
            self.assertTrue((Path(tmp) / name).exists())


class CheckpointImageDirTests(unittest.TestCase):
    def test_checkpoint_row_creates_missing_dir(self):
        # 回归：检查点目录尚不存在时复制截图不能抛 FileNotFoundError
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / 'shot.jpg'
            src.write_bytes(b'\xff\xd8fake')
            ck_dir = Path(tmp) / 'Output' / '.checkpoint' / 'File_001'
            result = {'magnet': 'magnet:?xt=urn:btih:' + 'a' * 40, 'name': 'M',
                      'count': 1, 'size': '1 GB', 'screenshots': [],
                      'temp_files': [str(src)], 'row_num': 9,
                      'status': 'ok', 'extra': []}
            row = mp._result_to_checkpoint_row(result, ck_dir, 0)
            self.assertEqual(row['images'], ['img_0_9_0.jpg'])
            self.assertTrue((ck_dir / 'img_0_9_0.jpg').exists())


class OptimizationTests(unittest.TestCase):
    def test_screenshot_original_bytes_preserved(self):
        import io
        from PIL import Image
        buf = io.BytesIO()
        Image.new('RGB', (2000, 1000), 'blue').save(buf, format='JPEG')
        data = buf.getvalue()
        resp = mock.Mock(status_code=200, headers={'Content-Length': str(len(data))})
        resp.iter_content = lambda chunk_size=65536: [data]
        resp.__enter__ = lambda s: resp
        resp.__exit__ = lambda s, *a: False
        with mock.patch.object(mp.requests, 'get', return_value=resp), \
                mock.patch.object(mp, '_is_safe_image_url', return_value=True):
            path, transient = mp.download_and_convert_to_jpeg(
                'https://93.184.216.34/big.jpg')
        self.assertIsNotNone(path)
        # 原图不缩放、不重压缩：字节与下载内容完全一致
        self.assertEqual(Path(path).read_bytes(), data)
        with Image.open(path) as img:
            self.assertEqual(img.size, (2000, 1000))
        os.unlink(path)

    def test_persistent_cache_across_instances(self):
        with tempfile.TemporaryDirectory() as tmp:
            cache_file = Path(tmp) / '.result-cache.json'
            key = 'btih:' + 'a' * 40
            c1 = mp.ResultCache(cache_file=cache_file)
            c1.store({'magnet_key': key, 'status': 'ok', 'name': 'M', 'count': 2,
                      'size': '1 GB', 'screenshots': [], 'temp_files': []})
            c1.save(); c1.close()
            c2 = mp.ResultCache(cache_file=cache_file)
            try:
                entry = c2.get_persistent(key)
                self.assertEqual(entry['name'], 'M')
                # _run_batch 命中持久缓存时不提交 worker（不调用 API）
                class BoomExecutor:
                    def submit(self, *a):
                        raise AssertionError('不应调用 API')
                batch = [(2, 'magnet:?xt=urn:btih:' + 'a' * 40, [])]
                results, broken = mp._run_batch(BoomExecutor(), batch, None, c2)
                self.assertEqual(results[0]['status'], 'ok')
                self.assertEqual(results[0]['name'], 'M')
            finally:
                c2.close()


class CacheClearTests(unittest.TestCase):
    def test_clear_empties_persistent_and_memory(self):
        with tempfile.TemporaryDirectory() as tmp:
            cache_file = Path(tmp) / '.result-cache.json'
            c = mp.ResultCache(cache_file=cache_file)
            c.store({'magnet_key': 'btih:' + 'b' * 40, 'status': 'ok',
                     'name': 'M', 'count': 1, 'size': '1 GB',
                     'screenshots': [], 'temp_files': []})
            c.save()
            self.assertEqual(len(json.loads(cache_file.read_text())), 1)
            c.clear()
            self.assertEqual(c.persistent, {})
            self.assertEqual(c.entries, {})
            self.assertEqual(json.loads(cache_file.read_text()), {})
            c.close()


class RefererFallbackTests(unittest.TestCase):
    def test_api_request_carries_referer(self):
        captured = {}
        resp = mock.Mock(status_code=200)
        resp.json = lambda: {'name': 'M', 'count': 1, 'size': 1024,
                             'screenshots': []}
        def fake_get(url, params=None, headers=None, timeout=None):
            captured['headers'] = headers
            return resp
        with mock.patch.object(mp.requests, 'get', side_effect=fake_get), \
                mock.patch.object(mp, 'get_rate_limiter',
                                  return_value=mock.Mock(acquire=lambda d=None: True)):
            info, transient = mp.get_magnet_info('magnet:?xt=urn:btih:' + 'c' * 40)
        self.assertIsNotNone(info)
        self.assertEqual(captured['headers'].get('Referer'),
                         'https://renee.dpdns.org/')

    def test_429_triggers_fallback_to_20(self):
        with tempfile.TemporaryDirectory() as tmp:
            state = Path(tmp) / 'rate.json'
            limiter = mp.GlobalRateLimiter(rate=50, window=60, state_file=state)
            resp = mock.Mock(status_code=429, headers={}, text='slow down')
            with mock.patch.object(mp.requests, 'get', return_value=resp), \
                    mock.patch.object(mp, 'get_rate_limiter', return_value=limiter), \
                    mock.patch.object(mp, 'API_MAX_RETRIES', 1):
                info, transient = mp.get_magnet_info('magnet:?xt=urn:btih:' + 'd' * 40)
            self.assertIsNone(info)
            self.assertTrue(transient)
            data = json.loads(state.read_text())
            self.assertEqual(data['rate_override'], 20)
            # 回调只触发一次
            self.assertFalse(limiter.set_fallback(20))


class DeadlockRegressionTests(unittest.TestCase):
    def test_fully_covered_no_pending_finalizes_without_worker(self):
        # 复现 2026-12-27 File_012 死锁：检查点覆盖全部行、无待重试、定稿 0
        tmp = Path(tempfile.mkdtemp(prefix='magnet-deadlock-'))
        inp, out = tmp / 'Input', tmp / 'Output'
        inp.mkdir(); out.mkdir()
        wb = Workbook(); ws = wb.active; ws.append(['链接'])
        magnets = ['magnet:?xt=urn:btih:' + c * 40 for c in 'abcd']
        for m in magnets:
            ws.append([m])
        f = inp / 'A.xlsx'; wb.save(f)
        pm = mp.ProgressManager(inp, out)
        state = pm.get_file_state(f)
        state.update({'processed_rows': 0, 'next_index': 4, 'total_rows': 4,
                      'base_name': 'A'})
        pm.save_state()
        ck_dir = mp._checkpoint_dir(out, 'A')
        for start in (0, 2):
            rows = [{'row_num': start + i + 2, 'magnet': magnets[start + i],
                     'name': 'M', 'count': 1, 'size': '1 GB', 'screenshots': [],
                     'images': [], 'state': 'resolved', 'pending_kind': '',
                     'attempts': 1, 'extra': []} for i in range(2)]
            mp._save_checkpoint(ck_dir, start, rows)
        orig = (mp.ProcessPoolExecutor, mp.CHUNK_SIZE, mp.FILE_ROWS,
                mp._process_row_worker)
        mp.ProcessPoolExecutor = ThreadPoolExecutor
        mp.CHUNK_SIZE = 2; mp.FILE_ROWS = 2
        def boom(args):
            raise AssertionError('不应调用 worker/API')
        mp._process_row_worker = boom
        try:
            processed, status = mp.process_single_file(
                f, 'A', out, pm, time.time() + 3600, cache=mp.ResultCache())
        finally:
            (mp.ProcessPoolExecutor, mp.CHUNK_SIZE, mp.FILE_ROWS,
             mp._process_row_worker) = orig
        self.assertEqual(status, 'done')
        self.assertEqual(processed, 4)
        self.assertTrue((out / '0001_A.xlsx').exists())
        self.assertTrue((out / '0002_A.xlsx').exists())


class AdaptiveSplitTests(unittest.TestCase):
    def test_oversized_segment_splits(self):
        tmp = Path(tempfile.mkdtemp(prefix='magnet-split-'))
        inp, out = tmp / 'Input', tmp / 'Output'
        inp.mkdir(); out.mkdir()
        wb = Workbook(); ws = wb.active; ws.append(['链接'])
        magnets = ['magnet:?xt=urn:btih:' + c * 40 for c in 'abcd']
        for m in magnets:
            ws.append([m])
        f = inp / 'A.xlsx'; wb.save(f)
        pm = mp.ProgressManager(inp, out)
        state = pm.get_file_state(f)
        state.update({'processed_rows': 0, 'next_index': 4, 'total_rows': 4,
                      'base_name': 'A'})
        pm.save_state()
        ck_dir = mp._checkpoint_dir(out, 'A')
        for start in (0, 2):
            rows = [{'row_num': start + i + 2, 'magnet': magnets[start + i],
                     'name': 'M', 'count': 1, 'size': '1 GB', 'screenshots': [],
                     'images': [], 'state': 'resolved', 'pending_kind': '',
                     'attempts': 1, 'extra': []} for i in range(2)]
            mp._save_checkpoint(ck_dir, start, rows)
        orig = (mp.ProcessPoolExecutor, mp.CHUNK_SIZE, mp.FILE_ROWS,
                mp.MAX_OUTPUT_MB, mp._process_row_worker)
        mp.ProcessPoolExecutor = ThreadPoolExecutor
        mp.CHUNK_SIZE = 2; mp.FILE_ROWS = 4; mp.MAX_OUTPUT_MB = 0
        mp._process_row_worker = lambda args: (_ for _ in ()).throw(
            AssertionError('不应调用 worker/API'))
        try:
            processed, status = mp.process_single_file(
                f, 'A', out, pm, time.time() + 3600, cache=mp.ResultCache())
        finally:
            (mp.ProcessPoolExecutor, mp.CHUNK_SIZE, mp.FILE_ROWS,
             mp.MAX_OUTPUT_MB, mp._process_row_worker) = orig
        self.assertEqual(status, 'done')
        self.assertEqual(processed, 4)
        # 4 行段超限 -> 拆成两个 2 行文件，编号顺序递增
        self.assertTrue((out / '0001_A.xlsx').exists())
        self.assertTrue((out / '0002_A.xlsx').exists())
        self.assertFalse((out / '0003_A.xlsx').exists())
