# magnet_processor.py
import requests
import xlsxwriter
from openpyxl import load_workbook
from PIL import Image as PILImage, UnidentifiedImageError
import io
import tempfile
import os
import time
import json
import hashlib
import subprocess
import threading
import re
from concurrent.futures import ProcessPoolExecutor, ThreadPoolExecutor, as_completed
from datetime import datetime
from pathlib import Path

try:
    import fcntl
except ImportError:  # Windows 本地运行没有 fcntl，限速器退化为进程内锁
    fcntl = None

try:
    import xlrd
except ImportError:  # 未装 xlrd 时 .xls 会走读取失败路径，不会误标完成
    xlrd = None


def _env_int(name, default, lo, hi):
    """安全读取整数环境变量：非法值用默认值，并钳制到 [lo, hi]。"""
    try:
        value = int(os.environ.get(name, default))
    except (TypeError, ValueError):
        print(f"⚠️ 环境变量 {name} 不是整数，使用默认值 {default}")
        value = default
    return max(lo, min(hi, value))


# ========== 用户可调配置 ==========
BATCH_SIZE = 50                 # 每批处理行数（处理满 50 行立即保存一个 Excel 文件）
MAX_RETRIES = 5                 # 图片下载重试次数
API_MAX_RETRIES = 8             # API 请求重试次数（比图片更多，因为 429 是常态）
TIMEOUT = 20                    # 请求超时（秒）
DEFAULT_COL_WIDTH = 80          # 截图列宽（字符数）
DEFAULT_ROW_HEIGHT = 274        # 截图行高（磅）
JPEG_QUALITY = 85               # JPEG 压缩质量
MAX_RUN_TIME = _env_int('MAX_RUN_TIME', 330, 1, 24 * 60)  # 单次最大运行时间（分钟，全部文件合计）

# ========== 并行 & 限速配置 ==========
MAX_WORKERS = _env_int('MAX_WORKERS', 4, 1, 16)                 # 跨行进程数
SCREENSHOT_THREADS = _env_int('SCREENSHOT_THREADS', 6, 1, 32)   # 行内截图并行线程数
API_RATE_LIMIT = _env_int('API_RATE_LIMIT', 4, 1, 600)          # 每分钟最大 API 请求数（官方 5，留冗余用 4）
API_RATE_WINDOW = 60                                            # 限速时间窗口（秒）

# ========== 退避策略 ==========
API_BACKOFF_429_BASE = 15       # 429 基础退避秒数（指数：15, 30, 60, 120, 120...）
API_BACKOFF_429_MAX = 120       # 429 最大退避秒数
API_BACKOFF_5XX_BASE = 5        # 5xx 基础退避秒数（线性：5, 10, 15, 20...）
API_REQUEST_DELAY = 0.3         # 每次 API 请求前的固定小延迟（秒），缓解突发
IMAGE_BACKOFF_429_BASE = 10     # 图片 429 基础退避秒数（线性增长）

# ========== 失败处理 ==========
BATCH_TRANSIENT_RETRIES = 2     # 一批内临时失败行（限速/超时/5xx）的额外重试轮数
MAX_BLOCKED_RUNS = 5            # 同一批连续被临时失败挡住的运行次数上限，超过后记 Error 并推进，避免永久卡死
MAX_IMAGE_BYTES = 20 * 1024 * 1024   # 单张截图下载大小上限
MAX_IMAGE_PIXELS = 60_000_000        # 单张截图像素上限（防解压炸弹）
# ======================================

PILImage.MAX_IMAGE_PIXELS = MAX_IMAGE_PIXELS

MAGNET_RE = re.compile(r'magnet:\?[^\s]+', re.IGNORECASE)
EXCEL_SUFFIXES = {'.xlsx', '.xlsm', '.xls'}
DEFAULT_HEADERS = ["链接", "Resource Name", "Number of Files", "Total File Size"]


# ============================================================
# 全局限速器（跨进程安全，基于文件锁 + 时间戳滑动窗口）
# ============================================================
class GlobalRateLimiter:
    """
    跨进程共享的限速器。
    使用文件锁（fcntl.flock，Windows 上退化为进程内锁）保证原子性，
    通过 JSON 文件记录最近的请求时间戳，实现滑动窗口限速。
    限速器自身异常时重试而不是直接放行，避免瞬间打爆 API；
    连续多次异常后才放行，避免死锁卡死整个任务。
    """

    def __init__(self, rate=None, window=None, state_file=None):
        self.rate = max(1, rate if rate is not None else API_RATE_LIMIT)
        self.window = window if window is not None else API_RATE_WINDOW
        if state_file is None:
            state_file = str(Path(tempfile.gettempdir()) / "whatslink_rate_limit.json")
        self.state_file = Path(state_file)
        self.lock_file = self.state_file.with_suffix('.lock')
        self._thread_lock = threading.Lock()

    def acquire(self):
        """阻塞直到获取一个令牌（可安全发出一次 API 请求）"""
        errors = 0
        while True:
            sleep_time = 0.0
            try:
                with self._thread_lock:
                    lock_handle = None
                    try:
                        if fcntl is not None:
                            lock_handle = open(self.lock_file, 'a+')
                            fcntl.flock(lock_handle.fileno(), fcntl.LOCK_EX)
                        now = time.time()
                        timestamps = []
                        if self.state_file.exists():
                            try:
                                with open(self.state_file, 'r') as f:
                                    data = json.load(f)
                                timestamps = sorted(
                                    t for t in data.get('timestamps', [])
                                    if isinstance(t, (int, float)) and now - t < self.window
                                )
                            except (json.JSONDecodeError, IOError, ValueError, AttributeError):
                                timestamps = []

                        if len(timestamps) < self.rate:
                            timestamps.append(now)
                            # 原子写：先写临时文件再替换，写失败抛错走重试，不假装已记录
                            tmp_path = self.state_file.with_suffix('.tmp')
                            with open(tmp_path, 'w') as f:
                                json.dump({'timestamps': timestamps}, f)
                            os.replace(tmp_path, self.state_file)
                            return
                        sleep_time = self.window - (now - timestamps[0]) + 0.05
                    finally:
                        if lock_handle is not None:
                            try:
                                fcntl.flock(lock_handle.fileno(), fcntl.LOCK_UN)
                            finally:
                                lock_handle.close()
            except Exception as e:
                errors += 1
                print(f"  ⚠️ 限速器异常 ({errors}/10): {e}")
                if errors >= 10:
                    print("  ⚠️ 限速器连续异常，本次放行以避免卡死")
                    time.sleep(self.window / self.rate)
                    return
                time.sleep(min(5.0, self.window / self.rate))
                continue

            if sleep_time > 0:
                time.sleep(sleep_time)


# 每个进程独享的限速器实例（fork 后 PID 变化时会重建）
_rate_limiter = None
_rate_limiter_pid = None
_rate_limiter_lock = threading.Lock()


def get_rate_limiter():
    """获取当前进程的限速器单例（自动处理 fork 场景）"""
    global _rate_limiter, _rate_limiter_pid
    current_pid = os.getpid()
    with _rate_limiter_lock:
        if _rate_limiter is None or _rate_limiter_pid != current_pid:
            _rate_limiter = GlobalRateLimiter()
            _rate_limiter_pid = current_pid
        return _rate_limiter


# ============================================================
# 工具函数
# ============================================================
def format_size(size_bytes):
    """字节转可读格式；容忍 API 返回字符串/浮点/负数。"""
    try:
        size_bytes = float(size_bytes)
    except (TypeError, ValueError):
        return "0 B"
    if size_bytes < 0:
        size_bytes = 0
    if size_bytes < 1024:
        return f"{int(size_bytes)} B"
    elif size_bytes < 1024 ** 2:
        return f"{size_bytes / 1024:.2f} KB"
    elif size_bytes < 1024 ** 3:
        return f"{size_bytes / 1024 ** 2:.2f} MB"
    elif size_bytes < 1024 ** 4:
        return f"{size_bytes / 1024 ** 3:.2f} GB"
    else:
        return f"{size_bytes / 1024 ** 4:.2f} TB"


def get_magnet_info(magnet_link):
    """
    调用 whatslink.info API 获取磁力信息。

    返回 (info, transient)：
      - 成功：(info_dict, False)
      - 永久失败（4xx、API 返回 error、响应结构非法）：(None, False)，该行记 Error 并推进
      - 临时失败（429/5xx/超时/连接错误重试耗尽）：(None, True)，该批不推进进度，下次运行重试
    """
    url = "https://whatslink.info/api/v1/link"
    params = {"url": magnet_link}
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                      "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0 Safari/537.36"
    }

    last_error = None
    for attempt in range(API_MAX_RETRIES):
        last_attempt = attempt == API_MAX_RETRIES - 1
        # 每次尝试前都走全局限速器（跨进程 4/min）
        get_rate_limiter().acquire()

        # 额外固定小延迟，避免多进程瞬时打爆服务器
        if API_REQUEST_DELAY > 0:
            time.sleep(API_REQUEST_DELAY)

        try:
            resp = requests.get(url, params=params, headers=headers, timeout=TIMEOUT)

            # --- 429：指数退避 ---
            if resp.status_code == 429:
                last_error = "HTTP 429"
                if not last_attempt:
                    wait = min(API_BACKOFF_429_BASE * (2 ** attempt), API_BACKOFF_429_MAX)
                    print(f"    ⏸ API 429 限速，等待 {wait}s 后重试 ({attempt + 1}/{API_MAX_RETRIES})")
                    time.sleep(wait)
                continue

            # --- 5xx：线性退避 ---
            if resp.status_code >= 500:
                last_error = f"HTTP {resp.status_code}"
                if not last_attempt:
                    wait = API_BACKOFF_5XX_BASE * (attempt + 1)
                    print(f"    ⏸ API {resp.status_code} 服务端错误，等待 {wait}s 后重试 "
                          f"({attempt + 1}/{API_MAX_RETRIES})")
                    time.sleep(wait)
                continue

            # --- 其它 4xx（如 400/404）：永久失败，不重试 ---
            if resp.status_code >= 400:
                print(f"    ❌ API HTTP {resp.status_code}（不可重试）: {resp.text[:150]}")
                return None, False

            try:
                data = resp.json()
            except ValueError:
                print(f"    ❌ API 返回非 JSON 响应（不可重试）: {resp.text[:150]}")
                return None, False

            if not isinstance(data, dict):
                print(f"    ❌ API 返回结构非法（不可重试）: {str(data)[:150]}")
                return None, False

            if data.get("error"):
                print(f"    API返回错误: {data['error']}")
                return None, False

            name = str(data.get("name") or "").strip()
            try:
                count = int(data.get("count") or 0)
            except (TypeError, ValueError):
                count = 0
            size_str = format_size(data.get("size") or 0)

            # screenshots 可能是 JSON null 或非列表，统一兜底
            raw_screenshots = data.get("screenshots")
            if not isinstance(raw_screenshots, list):
                raw_screenshots = []
            screenshots = []
            for item in raw_screenshots:
                if isinstance(item, dict) and item.get("screenshot"):
                    screenshots.append({
                        "time": item.get("time", 0),
                        "screenshot": item.get("screenshot", "")
                    })

            return {
                "name": name,
                "count": count,
                "size": size_str,
                "screenshots": screenshots
            }, False

        except (requests.exceptions.Timeout, requests.exceptions.ConnectionError) as e:
            last_error = type(e).__name__
            print(f"    ⏱ API {last_error} ({attempt + 1}/{API_MAX_RETRIES})")
            if not last_attempt:
                time.sleep(5)

        except requests.exceptions.RequestException as e:
            # InvalidURL / TooManyRedirects 等重试也不会好
            print(f"    ❌ API 请求不可重试异常: {e}")
            return None, False

    print(f"    ❌ API 临时失败（已重试 {API_MAX_RETRIES} 次）: {last_error}，该批稍后重试")
    return None, True


def download_and_convert_to_jpeg(url, quality=JPEG_QUALITY, max_retries=MAX_RETRIES, timeout=TIMEOUT):
    """
    下载图片并转换为 JPEG，返回临时文件路径；失败返回 None。
    - 流式下载并限制大小，防大图吃内存
    - P/LA/RGBA/CMYK 等模式统一转 RGB（带透明度的先合成到白底）
    - 图片内容本身非法（非图片/像素过大）是确定性失败，不重试
    """
    last_error = None
    for attempt in range(max_retries):
        last_attempt = attempt == max_retries - 1
        try:
            with requests.get(url, timeout=timeout, stream=True) as resp:
                if resp.status_code == 429:
                    last_error = "HTTP 429"
                    if not last_attempt:
                        wait = IMAGE_BACKOFF_429_BASE * (attempt + 1)
                        print(f"    ⏸ 图片 429 限速，等待 {wait}s ({attempt + 1}/{max_retries})")
                        time.sleep(wait)
                    continue

                if resp.status_code >= 500:
                    last_error = f"HTTP {resp.status_code}"
                    if not last_attempt:
                        wait = 3 * (attempt + 1)
                        print(f"    ⏸ 图片 {resp.status_code} 服务端错误，等待 {wait}s "
                              f"({attempt + 1}/{max_retries})")
                        time.sleep(wait)
                    continue

                if resp.status_code >= 400:
                    print(f"    ❌ 图片 HTTP {resp.status_code}（不可重试），跳过")
                    return None

                content_length = resp.headers.get('Content-Length')
                if content_length and content_length.isdigit() \
                        and int(content_length) > MAX_IMAGE_BYTES:
                    print(f"    ❌ 图片过大 ({int(content_length)} 字节)，跳过")
                    return None

                chunks = []
                downloaded = 0
                for chunk in resp.iter_content(chunk_size=65536):
                    downloaded += len(chunk)
                    if downloaded > MAX_IMAGE_BYTES:
                        print(f"    ❌ 图片下载超过 {MAX_IMAGE_BYTES} 字节上限，跳过")
                        return None
                    chunks.append(chunk)
                content = b''.join(chunks)

            try:
                img = PILImage.open(io.BytesIO(content))
                if img.width * img.height > MAX_IMAGE_PIXELS:
                    print(f"    ❌ 图片像素过大 ({img.width}x{img.height})，跳过")
                    return None
                img.load()
            except (UnidentifiedImageError, PILImage.DecompressionBombError) as e:
                print(f"    ❌ 图片内容非法（不可重试）: {e}")
                return None

            if img.mode in ('RGBA', 'LA') or (img.mode == 'P' and 'transparency' in img.info):
                rgba = img.convert('RGBA')
                background = PILImage.new('RGB', rgba.size, (255, 255, 255))
                background.paste(rgba, mask=rgba.split()[3])
                img = background
            elif img.mode != 'RGB':
                img = img.convert('RGB')

            fd, tmp_path = tempfile.mkstemp(suffix='.jpg')
            os.close(fd)
            try:
                img.save(tmp_path, format='JPEG', quality=quality)
            except Exception:
                try:
                    os.unlink(tmp_path)
                except Exception:
                    pass
                raise
            return tmp_path

        except (requests.exceptions.Timeout, requests.exceptions.ConnectionError) as e:
            last_error = type(e).__name__
            if not last_attempt:
                time.sleep(2)
        except requests.exceptions.RequestException as e:
            print(f"    ❌ 图片请求不可重试异常: {e}")
            return None
        except Exception as e:
            # 保存/转换阶段的确定性错误，重试结果相同
            print(f"    ❌ 图片转换失败（不可重试）: {e}")
            return None

    print(f"    ❌ 图片下载最终失败（已重试 {max_retries} 次）: {last_error}")
    return None


def download_screenshots_parallel(urls, max_threads=None):
    """
    并行下载一行内的所有截图（线程池），返回临时文件路径列表，
    顺序与 urls 一致（失败的跳过，不打乱其余顺序）。
    """
    if not urls:
        return []

    if max_threads is None:
        max_threads = SCREENSHOT_THREADS

    results = {}
    with ThreadPoolExecutor(max_workers=max_threads) as tpe:
        future_to_index = {
            tpe.submit(download_and_convert_to_jpeg, u): i
            for i, u in enumerate(urls)
        }
        for future in as_completed(future_to_index):
            index = future_to_index[future]
            try:
                path = future.result()
                if path:
                    results[index] = path
            except Exception as e:
                print(f"    截图下载异常: {e}")
    return [results[i] for i in sorted(results)]


def get_file_hash(file_path):
    """获取文件的 MD5 哈希值"""
    hasher = hashlib.md5()
    with open(file_path, 'rb') as f:
        buf = f.read(65536)
        while len(buf) > 0:
            hasher.update(buf)
            buf = f.read(65536)
    return hasher.hexdigest()


def git_commit_files(output_dir, batch_filename):
    """
    提交指定批次文件和进度文件到 Git（带 push 重试）。
    只 add 这一个批次文件，不用通配符，避免误提交其他输入文件的同号批次。
    返回 True 表示已推送；False 表示本次没推上去——批次与进度在同一个
    提交里，要么一起推上去、要么一起留在本地，下次运行重做该批，不会错位。
    """
    try:
        if subprocess.run(['git', 'rev-parse', '--is-inside-work-tree'],
                          capture_output=True).returncode != 0:
            print("  ⚠️ 不在 Git 仓库内，跳过提交（本地运行）")
            return False

        subprocess.run(['git', 'config', '--global', 'user.name', 'github-actions[bot]'],
                       check=False, capture_output=True)
        subprocess.run(['git', 'config', '--global', 'user.email',
                        'github-actions[bot]@users.noreply.github.com'],
                       check=False, capture_output=True)

        for path in [output_dir / '.progress.json', output_dir / batch_filename]:
            if path.exists():
                add = subprocess.run(['git', 'add', '-f', str(path)],
                                     capture_output=True, text=True)
                if add.returncode != 0:
                    print(f"  ⚠️ git add 失败 {path}: {add.stderr.strip()[:200]}")
                    return False

        result = subprocess.run(['git', 'diff', '--staged', '--quiet'], capture_output=True)
        if result.returncode == 0:
            print(f"  ⏭️  无变更，跳过提交")
            return True

        commit = subprocess.run(['git', 'commit', '-m', f"更新进度和批次 {batch_filename} [skip ci]"],
                                capture_output=True, text=True)
        if commit.returncode != 0:
            print(f"  ⚠️ git commit 失败: {commit.stderr.strip()[:200]}")
            return False

        for attempt in range(3):
            push_result = subprocess.run(['git', 'push'], capture_output=True, text=True)
            if push_result.returncode == 0:
                print(f"  ✅ Git 提交成功: {batch_filename}")
                return True
            print(f"  ⚠️ Git push 失败 ({attempt + 1}/3): {push_result.stderr.strip()[:200]}")
            if attempt < 2:
                rebase = subprocess.run(['git', 'pull', '--rebase'],
                                        capture_output=True, text=True)
                if rebase.returncode != 0:
                    # 冲突时中止 rebase，恢复仓库状态，避免后续提交全部静默失败
                    subprocess.run(['git', 'rebase', '--abort'], capture_output=True)
                    print(f"  ⚠️ git pull --rebase 冲突，已中止 rebase: "
                          f"{rebase.stderr.strip()[:200]}")
                    return False
                time.sleep(2)

        print(f"  ⚠️ Git push 最终失败，该批将在下次运行重做")
        return False

    except Exception as e:
        print(f"  ⚠️  Git 提交失败: {e}")
        return False


# ============================================================
# 多进程 worker（必须是模块级函数以便 pickle）
# ============================================================
def _process_row_worker(args):
    """
    单个进程处理一行：
      1. 从单元格文本中提取磁力链接（容忍前后有其它文字、大小写）
      2. 调用 API 获取信息（通过全局限速器保证 <= 4 次/分钟）
      3. 行内并行下载并转换所有截图（线程池，保持顺序）
    result['status']: ok / invalid / error_permanent / error_transient
    """
    cell_text, row_num = args

    result = {
        'magnet': cell_text,
        'name': '',
        'count': '',
        'size': '',
        'screenshots': [],
        'temp_files': [],
        'row_num': row_num,
        'status': 'ok',
        'extra': [],
    }

    match = MAGNET_RE.search(cell_text or '')
    if not match:
        result['name'] = "Invalid Link"
        result['status'] = 'invalid'
        return result

    info, transient = get_magnet_info(match.group(0))
    if not info:
        result['name'] = "Error"
        result['status'] = 'error_transient' if transient else 'error_permanent'
        return result

    result['name'] = info["name"]
    result['count'] = info["count"]
    result['size'] = info["size"]
    result['screenshots'] = info["screenshots"]

    screenshot_urls = [
        s.get("screenshot") for s in info.get("screenshots", [])
        if s.get("screenshot")
    ]
    result['temp_files'] = download_screenshots_parallel(screenshot_urls)

    return result


# ============================================================
# 进度管理
# ============================================================
class ProgressManager:
    """管理处理进度，支持断点续传。状态文件原子写入，损坏时备份后重置并告警。"""

    def __init__(self, input_dir="Input", output_dir="Output", state_file=".progress.json"):
        self.input_dir = Path(input_dir)
        self.output_dir = Path(output_dir)
        self.state_file = self.output_dir / state_file
        self.state = {}
        self.load_state()

    def load_state(self):
        if not self.state_file.exists():
            self.state = {}
            return
        try:
            with open(self.state_file, 'r', encoding='utf-8') as f:
                state = json.load(f)
            if not isinstance(state, dict):
                raise ValueError("进度文件内容不是对象")
            self.state = state
            print(f"加载进度状态: 已处理 {self.get_total_processed()} 行")
        except Exception as e:
            backup = self.state_file.with_name(
                f".progress.json.corrupt-{datetime.now().strftime('%Y%m%d%H%M%S')}")
            try:
                os.replace(self.state_file, backup)
                print(f"⚠️ 进度文件损坏 ({e})，已备份到 {backup.name}，进度重置、将重新处理")
            except Exception:
                print(f"⚠️ 进度文件损坏 ({e}) 且备份失败，进度重置、将重新处理")
            self.state = {}

    def save_state(self):
        self.state['_updated_at'] = datetime.now().isoformat()
        try:
            self.output_dir.mkdir(parents=True, exist_ok=True)
            fd, tmp_path = tempfile.mkstemp(dir=str(self.output_dir),
                                           prefix='.progress.', suffix='.tmp')
            try:
                with os.fdopen(fd, 'w', encoding='utf-8') as f:
                    json.dump(self.state, f, indent=2, ensure_ascii=False)
                    f.flush()
                    os.fsync(f.fileno())
                os.replace(tmp_path, self.state_file)
            except Exception:
                try:
                    os.unlink(tmp_path)
                except Exception:
                    pass
                raise
        except Exception as e:
            print(f"保存状态文件失败: {e}")

    def peek_file_state(self, file_path):
        """只读查看，不创建条目（避免污染进度文件）。"""
        state = self.state.get(str(file_path))
        return state if isinstance(state, dict) else {}

    def get_file_state(self, file_path):
        file_key = str(file_path)
        if file_key not in self.state or not isinstance(self.state[file_key], dict):
            self.state[file_key] = {
                'processed_rows': 0,
                'total_rows': 0,
                'file_hash': '',
                'completed': False,
                'last_modified': '',
                'batches_created': [],
                'blocked_runs': 0,
                'failed_rows': [],
                'read_error_hash': '',
            }
        return self.state[file_key]

    def reset_file_state(self, file_path, file_hash=''):
        """重置某文件的进度（内容变更时），返回新的状态字典。"""
        self.state.pop(str(file_path), None)
        state = self.get_file_state(file_path)
        state['file_hash'] = file_hash
        return state

    def update_file_state(self, file_path, processed_rows, total_rows=None,
                          completed=False, batch_num=None):
        state = self.get_file_state(file_path)
        state['processed_rows'] = processed_rows
        if total_rows is not None:
            state['total_rows'] = total_rows
        if completed:
            state['completed'] = True
        state['blocked_runs'] = 0
        state['last_modified'] = datetime.now().isoformat()
        if batch_num is not None:
            if batch_num not in state.setdefault('batches_created', []):
                state['batches_created'].append(batch_num)
        self.save_state()

    def mark_file_processed(self, file_path):
        state = self.get_file_state(file_path)
        state['completed'] = True
        state['last_modified'] = datetime.now().isoformat()
        self.save_state()

    def is_file_completed(self, file_path):
        return bool(self.peek_file_state(file_path).get('completed', False))

    def get_processed_rows(self, file_path):
        return self.peek_file_state(file_path).get('processed_rows', 0) or 0

    def get_total_processed(self):
        total = 0
        for key, state in self.state.items():
            if key.startswith('_') or not isinstance(state, dict):
                continue
            total += state.get('processed_rows', 0) or 0
        return total


# ============================================================
# Excel 读取
# ============================================================
def get_excel_files(input_dir):
    if not input_dir.exists():
        print(f"Input 目录不存在: {input_dir}")
        return []
    return [p for p in input_dir.iterdir()
            if p.is_file() and p.suffix.lower() in EXCEL_SUFFIXES]


def _natural_sort_key(path: Path):
    """
    按文件名做自然数字排序：
      File_000.xlsx < File_001.xlsx < File_009.xlsx < File_010.xlsx < File_100.xlsx
    返回类型统一的元组列表，避免 str 与 int 直接比较时的 TypeError。
    """
    name = path.stem
    parts = re.split(r'(\d+)', name)
    return [
        (1, int(p)) if p.isdigit() else (0, p.lower())
        for p in parts
    ]


def read_input_file(file_path):
    """
    读取输入 Excel 的第一个工作表。
    返回 (headers, rows)：
      headers: 全部列标题（至少 4 列，前 4 列空缺时用默认标题，第 5 列起保留原标题）
      rows: [(excel行号, 第一列文本, 第5列起的原始值列表), ...]，只包含第一列非空的数据行
            （空行跳过而不是截断，后面的数据照常处理）
    读取失败（损坏、.xls 但未装 xlrd 等）抛异常，由调用方记录，绝不误标完成。
    """
    suffix = file_path.suffix.lower()
    raw_rows = []
    if suffix in ('.xlsx', '.xlsm'):
        wb = load_workbook(file_path, read_only=True, data_only=True)
        try:
            ws = wb.worksheets[0]
            raw_rows = [tuple(row) for row in ws.iter_rows(values_only=True)]
        finally:
            wb.close()
    elif suffix == '.xls':
        if xlrd is None:
            raise RuntimeError("未安装 xlrd，无法读取 .xls 文件（pip install xlrd）")
        book = xlrd.open_workbook(str(file_path))
        sheet = book.sheet_by_index(0)
        raw_rows = [tuple(sheet.row_values(i)) for i in range(sheet.nrows)]
    else:
        raise ValueError(f"不支持的文件类型: {file_path.name}")

    if not raw_rows:
        return list(DEFAULT_HEADERS), []

    header_row = raw_rows[0]
    headers = []
    for i, value in enumerate(header_row):
        text = str(value).strip() if value not in (None, '') else ''
        if not text:
            text = DEFAULT_HEADERS[i] if i < len(DEFAULT_HEADERS) else f"列{i + 1}"
        headers.append(text)
    while len(headers) < len(DEFAULT_HEADERS):
        headers.append(DEFAULT_HEADERS[len(headers)])

    rows = []
    for index, row in enumerate(raw_rows[1:], start=2):
        if not row or row[0] in (None, ''):
            continue
        cell_text = str(row[0]).strip()
        if not cell_text:
            continue
        extra = list(row[4:]) if len(row) > 4 else []
        # 补齐到标题的额外列数，避免输出列错位
        extra += [None] * (len(headers) - 4 - len(extra))
        rows.append((index, cell_text, extra))

    return headers, rows


def _delete_old_batches(output_dir, base_name):
    """删除某输入文件之前生成的全部批次文件（内容变更重置时，避免残留过期批次）。"""
    pattern = re.compile(r'^\d+_' + re.escape(base_name) + r'\.xlsx$')
    removed = 0
    if output_dir.exists():
        for path in output_dir.iterdir():
            if path.is_file() and pattern.match(path.name):
                try:
                    path.unlink()
                    removed += 1
                except Exception as e:
                    print(f"  ⚠️ 删除旧批次失败 {path.name}: {e}")
    if removed:
        print(f"  🧹 已删除 {removed} 个旧批次文件 ({base_name})")
    return removed


def get_unprocessed_files(input_dir, output_dir, progress_manager):
    """
    返回 [(file_path, base_name), ...]，按文件名自然数字序排序。
    - 已完成且内容未变：跳过
    - 已完成/处理中但内容变了：重置进度并删除旧批次，重新处理
    - 之前读取失败且内容未变：跳过（文件修好/替换后 hash 变化会自动重试）
    - 同名不同扩展名（如 File.xlsx 与 File.xlsm）：输出批次名加扩展名后缀防覆盖
    """
    all_files = sorted(get_excel_files(input_dir), key=_natural_sort_key)

    stem_counts = {}
    for f in all_files:
        stem_counts[f.stem] = stem_counts.get(f.stem, 0) + 1

    unprocessed = []
    dirty = False
    for file_path in all_files:
        base_name = file_path.stem
        if stem_counts[base_name] > 1:
            base_name = f"{base_name}_{file_path.suffix.lower().lstrip('.')}"

        file_hash = get_file_hash(file_path)
        state = progress_manager.peek_file_state(file_path)
        stored_hash = state.get('file_hash') or ''

        if state.get('read_error_hash') and state['read_error_hash'] == file_hash:
            print(f"  跳过读取失败文件（内容未变）: {file_path.name}")
            continue

        if stored_hash and stored_hash != file_hash:
            print(f"  文件 {file_path.name} 已变更，重置进度并删除旧批次")
            _delete_old_batches(output_dir, base_name)
            progress_manager.reset_file_state(file_path, file_hash)
            dirty = True
            unprocessed.append((file_path, base_name))
            continue

        if not stored_hash:
            # 新文件，或旧版进度没有 hash：记录当前 hash，不重置已有进度
            progress_manager.get_file_state(file_path)['file_hash'] = file_hash
            dirty = True

        if progress_manager.is_file_completed(file_path):
            print(f"  跳过已完成文件: {file_path.name}")
            continue

        unprocessed.append((file_path, base_name))

    if dirty:
        progress_manager.save_state()

    if unprocessed:
        print("  📑 待处理文件顺序:")
        for i, (f, _) in enumerate(unprocessed, 1):
            print(f"     {i}. {f.name}")

    return unprocessed


# ============================================================
# Excel 输出
# ============================================================
def _write_cell(worksheet, row, col, value):
    """写单元格：文本一律 write_string，避免以 = 开头的内容被当公式执行。"""
    if value is None or value == '':
        return
    if isinstance(value, bool):
        worksheet.write_string(row, col, str(value))
    elif isinstance(value, (int, float)):
        worksheet.write_number(row, col, value)
    else:
        worksheet.write_string(row, col, str(value))


def save_batch_to_file(batch_data, headers, batch_num, output_dir, base_name):
    """
    将一批（最多 BATCH_SIZE=50 行）数据保存为一个独立 Excel 文件。
    文件名格式: {batch_num:03d}_{base_name}.xlsx
    列：磁力链接 / 名称 / 文件数 / 总大小 / 输入文件第5列起的原始列 / 截图...
    先写临时文件再原子替换，失败不会留下损坏的批次文件被提交。
    返回输出文件名。
    """
    output_filename = f"{batch_num:03d}_{base_name}.xlsx"
    output_path = output_dir / output_filename
    tmp_path = output_dir / f".tmp_{output_filename}"

    print(f"  📦 保存批次 {batch_num} 到: {output_filename}")
    print(f"  📊 数据行数: {len(batch_data)}")

    extra_count = max(0, len(headers) - 4)
    screenshot_start_col = 4 + extra_count
    max_screenshots = max((len(r.get('temp_files') or []) for r in batch_data), default=0)

    workbook = xlsxwriter.Workbook(str(tmp_path), {
        'strings_to_formulas': False,
        'strings_to_urls': False,
    })
    try:
        worksheet = workbook.add_worksheet()
        worksheet.set_column(0, 3, 20)
        if extra_count:
            worksheet.set_column(4, 4 + extra_count - 1, 20)
        for i in range(max_screenshots):
            worksheet.set_column(screenshot_start_col + i,
                                 screenshot_start_col + i, DEFAULT_COL_WIDTH)

        for col_idx, header in enumerate(headers):
            worksheet.write_string(0, col_idx, str(header))
        for i in range(max_screenshots):
            worksheet.write_string(0, screenshot_start_col + i, f"截图{i + 1}")

        for row_idx, row_data in enumerate(batch_data):
            excel_row = row_idx + 1
            _write_cell(worksheet, excel_row, 0, row_data['magnet'])
            _write_cell(worksheet, excel_row, 1, row_data['name'])
            _write_cell(worksheet, excel_row, 2, row_data['count'])
            _write_cell(worksheet, excel_row, 3, row_data['size'])
            for i, value in enumerate(row_data.get('extra') or []):
                _write_cell(worksheet, excel_row, 4 + i, value)

            temp_files = [p for p in (row_data.get('temp_files') or [])
                          if p and os.path.exists(p)]
            if temp_files:
                worksheet.set_row(excel_row, DEFAULT_ROW_HEIGHT)
                for i, tmp_img in enumerate(temp_files):
                    try:
                        worksheet.insert_image(excel_row, screenshot_start_col + i,
                                               tmp_img, {'x_scale': 1, 'y_scale': 1})
                    except Exception as e:
                        print(f"    ⚠️ 截图嵌入失败（跳过该图）: {e}")
    except Exception:
        try:
            workbook.close()
        except Exception:
            pass
        try:
            tmp_path.unlink(missing_ok=True)
        except Exception:
            pass
        raise

    workbook.close()
    os.replace(tmp_path, output_path)
    print(f"  ✅ 批次 {batch_num} 保存完成")
    return output_filename


def _cleanup_temp_files(results):
    for r in results:
        for tmp in r.get('temp_files') or []:
            try:
                if tmp and os.path.exists(tmp):
                    os.unlink(tmp)
            except Exception:
                pass


def _run_batch(executor, batch):
    """
    把一批行提交进程池并收集结果。
    worker 抛异常的行合成 error_transient 结果（不丢行、不错位），走统一重试路径。
    batch: [(excel行号, 单元格文本, extra), ...]
    """
    future_to_row = {}
    for excel_row_num, cell_text, _extra in batch:
        future = executor.submit(_process_row_worker, (cell_text, excel_row_num))
        future_to_row[future] = (excel_row_num, cell_text)

    results = []
    for future in as_completed(future_to_row):
        excel_row_num, cell_text = future_to_row[future]
        try:
            results.append(future.result())
        except Exception as e:
            print(f"  ⚠️ 第 {excel_row_num} 行 worker 异常，将按临时失败重试: {e}")
            results.append({
                'magnet': cell_text, 'name': 'Error', 'count': '', 'size': '',
                'screenshots': [], 'temp_files': [], 'row_num': excel_row_num,
                'status': 'error_transient', 'extra': [],
            })
    results.sort(key=lambda r: r['row_num'])
    return results


# ============================================================
# 单文件处理（跨行多进程 + 行内多线程 + 阶段性保存）
# ============================================================
def process_single_file(file_path, base_name, output_dir, progress_manager,
                        deadline, file_index=None, total_files=None):
    """
    处理单个 Excel 文件。每批 BATCH_SIZE 行保存一个 Excel 并提交 Git。
    批次是原子的：批内有临时失败（限速/超时）时先在批内重试，
    仍失败则整批不保存、不推进进度，下次运行重做该批（连续挡住
    MAX_BLOCKED_RUNS 次后记 Error 推进并记录 failed_rows，避免永久卡死）。
    返回 (本次处理行数, 状态) 状态: done / partial_time / blocked / read_error
    """
    file_label = f"[{file_index}/{total_files}] " if file_index and total_files else ""
    print(f"{file_label}处理文件: {file_path.name}")

    try:
        headers, rows = read_input_file(file_path)
    except Exception as e:
        print(f"  ❌ 读取文件失败（不标记完成，文件内容变更后自动重试）: {e}")
        state = progress_manager.get_file_state(file_path)
        state['read_error_hash'] = get_file_hash(file_path)
        state['last_modified'] = datetime.now().isoformat()
        progress_manager.save_state()
        return 0, 'read_error'

    total_rows = len(rows)
    start_row = progress_manager.get_processed_rows(file_path)
    print(f"  标题行: {headers}")
    print(f"  总数据行数（第一列非空）: {total_rows}")

    if start_row > total_rows:
        print(f"  ⚠️ 已处理行数 {start_row} 超过总行数 {total_rows}（进度与文件不一致），重置该文件")
        _delete_old_batches(output_dir, base_name)
        progress_manager.reset_file_state(file_path, get_file_hash(file_path))
        progress_manager.save_state()
        start_row = 0

    if start_row >= total_rows:
        progress_manager.mark_file_processed(file_path)
        print(f"  ✓ 文件 {file_path.name} 已全部处理完成！")
        return 0, 'done'

    if start_row > 0:
        print(f"  从第 {start_row + 1} 条数据继续（已处理 {start_row} 条）")

    rows_to_process = rows[start_row:]
    print(f"  本次计划处理: {len(rows_to_process)} 行数据")
    print(f"  每 {BATCH_SIZE} 行保存一个 Excel 文件")
    print(f"  跨行并行进程数: {MAX_WORKERS}，行内截图并行线程数: {SCREENSHOT_THREADS}")
    print(f"  API 限速: {API_RATE_LIMIT} 次/分钟")

    processed_count = 0
    batch_num = (start_row // BATCH_SIZE) + 1

    with ProcessPoolExecutor(max_workers=MAX_WORKERS) as executor:
        for batch_start in range(0, len(rows_to_process), BATCH_SIZE):
            batch = rows_to_process[batch_start:batch_start + BATCH_SIZE]

            # 全局截止时间（全部文件合计）：已处理过至少一批且剩余时间
            # 明显不够下一批时停下，给最终提交留时间；第一批总是尝试。
            remaining = deadline - time.time()
            estimated_batch_seconds = len(batch) / API_RATE_LIMIT * 60
            if remaining <= 0 or (processed_count > 0
                                  and remaining < estimated_batch_seconds):
                print(f"  已接近运行时间上限（剩余 {max(0, remaining) / 60:.1f} 分钟），"
                      f"下次运行继续")
                return processed_count, 'partial_time'

            print(f"\n  ▶ 批次 {batch_num}（{len(batch)} 行，"
                  f"进度 {batch_start + 1}-{batch_start + len(batch)}/{len(rows_to_process)}）")

            results = _run_batch(executor, batch)

            # 批内重试临时失败行
            for retry_round in range(BATCH_TRANSIENT_RETRIES):
                failed = [r for r in results if r['status'] == 'error_transient']
                if not failed:
                    break
                print(f"  🔁 {len(failed)} 行临时失败，批内重试 "
                      f"({retry_round + 1}/{BATCH_TRANSIENT_RETRIES})")
                time.sleep(20 * (retry_round + 1))
                extra_by_row = {row_num: extra for row_num, _t, extra in batch}
                retry_batch = [(r['row_num'], r['magnet'], extra_by_row.get(r['row_num'], []))
                               for r in failed]
                retry_results = {r['row_num']: r for r in _run_batch(executor, retry_batch)}
                merged = []
                for r in results:
                    if r['row_num'] in retry_results:
                        _cleanup_temp_files([r])
                        merged.append(retry_results[r['row_num']])
                    else:
                        merged.append(r)
                results = merged

            still_failed = [r for r in results if r['status'] == 'error_transient']
            if still_failed:
                state = progress_manager.get_file_state(file_path)
                state['blocked_runs'] = (state.get('blocked_runs') or 0) + 1
                state['last_modified'] = datetime.now().isoformat()
                if state['blocked_runs'] < MAX_BLOCKED_RUNS:
                    progress_manager.save_state()
                    print(f"  ⏸ {len(still_failed)} 行仍临时失败，整批不保存、进度不推进，"
                          f"下次运行重试（连续第 {state['blocked_runs']}/{MAX_BLOCKED_RUNS} 次）")
                    _cleanup_temp_files(results)
                    return processed_count, 'blocked'
                # 连续多次挡住：记 Error 推进，避免一个坏链接卡死全部文件
                failed_row_nums = [r['row_num'] for r in still_failed]
                state.setdefault('failed_rows', [])
                for n in failed_row_nums:
                    if n not in state['failed_rows']:
                        state['failed_rows'].append(n)
                print(f"  ⚠️ 连续 {MAX_BLOCKED_RUNS} 次运行被临时失败挡住，"
                      f"以下行记 Error 并推进（已记录 failed_rows）: {failed_row_nums}")
                progress_manager.save_state()

            # 附加输入文件第 5 列起的原始值
            extra_by_row = {row_num: extra for row_num, _t, extra in batch}
            for r in results:
                r['extra'] = extra_by_row.get(r['row_num'], [])

            try:
                batch_filename = save_batch_to_file(results, headers, batch_num,
                                                    output_dir, base_name)
            except Exception as e:
                print(f"  ❌ 批次保存失败，进度不推进，下次运行重试: {e}")
                _cleanup_temp_files(results)
                return processed_count, 'blocked'

            processed_count += len(batch)
            progress_manager.update_file_state(
                file_path,
                start_row + processed_count,
                total_rows,
                completed=False,
                batch_num=batch_num
            )
            print(f"  💾 进度已保存: {start_row + processed_count}/{total_rows}")

            if not git_commit_files(output_dir, batch_filename):
                print(f"  ⚠️ 批次 {batch_filename} 未推送成功；若最终提交也失败，"
                      f"下次运行将重做该批（进度与批次同提交，不会错位）")

            _cleanup_temp_files(results)
            batch_num += 1

    total_processed = start_row + processed_count
    if total_processed >= total_rows:
        progress_manager.mark_file_processed(file_path)
        print(f"  ✓ 文件 {file_path.name} 处理完成！")
        return processed_count, 'done'

    print(f"  ⏳ 文件 {file_path.name} 部分完成: {total_processed}/{total_rows}")
    return processed_count, 'partial_time'


# ============================================================
# 主函数
# ============================================================
def main():
    start_time = time.time()
    deadline = start_time + MAX_RUN_TIME * 60

    print("=" * 60)
    print("磁力链接批量处理器 - GitHub Actions 版本")
    print("  跨行多进程 + 行内多线程 + 全局限速 + 阶段性保存")
    print("=" * 60)
    print(f"运行时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print()

    print("当前配置:")
    print(f"  BATCH_SIZE: {BATCH_SIZE} 行/批次（每批保存一个 Excel 文件）")
    print(f"  MAX_WORKERS: {MAX_WORKERS} 跨行并行进程")
    print(f"  SCREENSHOT_THREADS: {SCREENSHOT_THREADS} 行内截图并行线程")
    print(f"  API_RATE_LIMIT: {API_RATE_LIMIT} 次/分钟（官方限制 5，留冗余）")
    print(f"  API_MAX_RETRIES: {API_MAX_RETRIES} 次（429 指数退避，5xx 线性退避）")
    print(f"  MAX_RETRIES: {MAX_RETRIES} 次（图片下载）")
    print(f"  MAX_RUN_TIME: {MAX_RUN_TIME} 分钟（全部文件合计）")
    print(f"  TIMEOUT: {TIMEOUT} 秒")
    print("-" * 60)

    input_dir = Path("Input")
    output_dir = Path("Output")

    input_dir.mkdir(exist_ok=True)
    output_dir.mkdir(exist_ok=True)

    progress_manager = ProgressManager(input_dir, output_dir)

    unprocessed_files = get_unprocessed_files(input_dir, output_dir, progress_manager)

    if not unprocessed_files:
        print("所有文件已处理完成（或读取失败且内容未变）！")
        return

    print(f"\n找到 {len(unprocessed_files)} 个未处理的文件（按文件名自然序）:")
    for f, _base in unprocessed_files:
        print(f"  - {f.name} (已处理 {progress_manager.get_processed_rows(f)} 行数据)")
    print()

    total_processed = 0
    blocked_files = []
    read_error_files = []

    for index, (file_path, base_name) in enumerate(unprocessed_files, 1):
        if time.time() >= deadline:
            print("\n⚠️ 已达到运行时间上限，将在下次运行继续")
            break

        processed, status = process_single_file(
            file_path, base_name, output_dir, progress_manager, deadline,
            file_index=index, total_files=len(unprocessed_files)
        )
        total_processed += processed

        if status == 'partial_time':
            print("\n" + "=" * 60)
            print("⚠️ 已达到运行时间上限，将在下次运行继续")
            print(f"  本次处理: {total_processed} 行")
            print(f"  累计处理: {progress_manager.get_total_processed()} 行")
            print("=" * 60)
            return
        elif status == 'blocked':
            # 该文件被临时失败挡住，继续处理后面的文件，下次运行重试它
            blocked_files.append(file_path.name)
        elif status == 'read_error':
            read_error_files.append(file_path.name)

    print("\n" + "=" * 60)
    print("🎉 本次运行结束")
    print(f"  处理行数: {total_processed}")
    print(f"  输出目录: {output_dir}")
    if blocked_files:
        print(f"  ⏸ 被临时失败挡住、下次运行重试的文件: {blocked_files}")
    if read_error_files:
        print(f"  ❌ 读取失败、内容变更后自动重试的文件: {read_error_files}")
    print("=" * 60)


if __name__ == "__main__":
    main()
