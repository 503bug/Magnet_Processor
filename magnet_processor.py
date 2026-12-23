# magnet_processor.py
import requests
import xlsxwriter
from openpyxl import load_workbook
from PIL import Image as PILImage, ImageOps, UnidentifiedImageError
import tempfile
import os
import time
import sys
import json
import hashlib
import shutil
import subprocess
import threading
import re
import ipaddress
import socket
from concurrent.futures import (
    ProcessPoolExecutor, ThreadPoolExecutor, as_completed, TimeoutError as FutureTimeoutError,
)
try:
    from concurrent.futures import BrokenExecutor
except ImportError:  # 极旧版本兜底
    BrokenExecutor = RuntimeError
from datetime import datetime, date
from pathlib import Path
from urllib.parse import urlparse, urljoin

try:
    import fcntl
except ImportError:  # Windows
    fcntl = None
try:
    import msvcrt
except ImportError:  # 非 Windows
    msvcrt = None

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
TIMEOUT = 20                    # 请求读超时（秒）
DEFAULT_COL_WIDTH = 80          # 截图列宽（字符数）
DEFAULT_ROW_HEIGHT = 274        # 截图行高（磅）
JPEG_QUALITY = 85               # JPEG 压缩质量
MAX_RUN_TIME = _env_int('MAX_RUN_TIME', 330, 1, 24 * 60)  # 单次最大运行时间（分钟，全部文件合计）

# ========== 并行 & 限速配置 ==========
MAX_WORKERS = _env_int('MAX_WORKERS', 4, 1, 16)                 # 跨行进程数
SCREENSHOT_THREADS = _env_int('SCREENSHOT_THREADS', 4, 1, 32)   # 行内截图并行线程数
API_RATE_LIMIT = _env_int('API_RATE_LIMIT', 4, 1, 600)          # 每分钟最大 API 请求数（官方 5，留冗余用 4）
API_RATE_WINDOW = 60                                            # 限速时间窗口（秒）

# ========== 退避策略 ==========
API_BACKOFF_429_BASE = 15       # 429 基础退避秒数（指数：15, 30, 60, 120, 120...）
API_BACKOFF_429_MAX = 120       # 429 最大退避秒数
API_BACKOFF_5XX_BASE = 5        # 5xx 基础退避秒数（线性：5, 10, 15, 20...）
API_REQUEST_DELAY = 0.3         # 每次 API 请求前的固定小延迟（秒），缓解突发
IMAGE_BACKOFF_429_BASE = 10     # 图片 429 基础退避秒数（线性增长）

# ========== 失败处理 ==========
BATCH_TRANSIENT_RETRIES = 2     # 一批内临时失败行的额外重试轮数
MAX_BLOCKED_RUNS = 5            # 同一批连续被临时失败挡住的运行次数上限，超过后记 Error 并推进
MAX_IMAGE_BYTES = 20 * 1024 * 1024   # 单张截图下载大小上限
MAX_IMAGE_PIXELS = 40_000_000        # 单张截图像素上限（防解压炸弹）
MAX_SCREENSHOTS = 10                 # 每行最多嵌入的截图数
IMAGE_TOTAL_TIMEOUT = 60             # 单张截图下载总时长上限（秒，防涓流慢响应）
# ======================================

PILImage.MAX_IMAGE_PIXELS = MAX_IMAGE_PIXELS

MAGNET_RE = re.compile(r'magnet:\?[^\s]+', re.IGNORECASE)
MAGNET_HASH_RE = re.compile(r'urn:btih:([a-zA-Z0-9]+)', re.IGNORECASE)
EXCEL_SUFFIXES = {'.xlsx', '.xlsm', '.xls'}
DEFAULT_HEADERS = ["链接", "Resource Name", "Number of Files", "Total File Size"]


def magnet_key(cell_text):
    """磁力链接的去重键：优先用 btih hash（小写），否则用完整链接小写；无链接返回 None。"""
    match = MAGNET_RE.search(cell_text or '')
    if not match:
        return None
    link = match.group(0).rstrip(')]}>,，。;；')
    hash_match = MAGNET_HASH_RE.search(link)
    if hash_match:
        return 'btih:' + hash_match.group(1).lower()
    return link.lower()


def extract_magnet(cell_text):
    match = MAGNET_RE.search(cell_text or '')
    if not match:
        return None
    return match.group(0).rstrip(')]}>,，。;；')


# ============================================================
# 全局限速器（跨进程安全，基于文件锁 + 时间戳滑动窗口）
# ============================================================
class GlobalRateLimiter:
    """
    跨进程共享的限速器。文件锁：Linux fcntl / Windows msvcrt。
    异常时重试而不是直接放行；连续多次异常后才放行，避免卡死。
    acquire(deadline) 在等待会超过截止时间时返回 False，调用方按临时失败处理，
    保证一批不会无限拖过运行上限。
    """

    def __init__(self, rate=None, window=None, state_file=None):
        self.rate = max(1, rate if rate is not None else API_RATE_LIMIT)
        self.window = window if window is not None else API_RATE_WINDOW
        if state_file is None:
            user = os.environ.get('USER') or os.environ.get('USERNAME') or 'default'
            state_file = str(Path(tempfile.gettempdir())
                             / f"whatslink_rate_limit_{user}.json")
        self.state_file = Path(state_file)
        self.lock_file = self.state_file.with_suffix('.lock')
        self._thread_lock = threading.Lock()

    def _lock(self):
        handle = open(self.lock_file, 'a+')
        if fcntl is not None:
            fcntl.flock(handle.fileno(), fcntl.LOCK_EX)
        elif msvcrt is not None:
            handle.seek(0)
            msvcrt.locking(handle.fileno(), msvcrt.LK_LOCK, 1)
        return handle

    def _unlock(self, handle):
        try:
            if fcntl is not None:
                fcntl.flock(handle.fileno(), fcntl.LOCK_UN)
            elif msvcrt is not None:
                handle.seek(0)
                msvcrt.locking(handle.fileno(), msvcrt.LK_UNLCK, 1)
        finally:
            handle.close()

    def acquire(self, deadline=None):
        """阻塞直到获取令牌返回 True；等待会超过 deadline 时返回 False。"""
        errors = 0
        while True:
            if deadline is not None and time.time() >= deadline:
                return False
            sleep_time = 0.0
            try:
                with self._thread_lock:
                    lock_handle = self._lock()
                    try:
                        now = time.time()
                        timestamps = []
                        if self.state_file.exists():
                            try:
                                with open(self.state_file, 'r') as f:
                                    data = json.load(f)
                                timestamps = sorted(
                                    t for t in data.get('timestamps', [])
                                    if isinstance(t, (int, float))
                                    and 0 <= now - t < self.window
                                )
                            except (json.JSONDecodeError, IOError, ValueError, AttributeError):
                                timestamps = []

                        if len(timestamps) < self.rate:
                            timestamps.append(now)
                            tmp_path = self.state_file.with_name(
                                f"{self.state_file.stem}.{os.getpid()}.tmp")
                            with open(tmp_path, 'w') as f:
                                json.dump({'timestamps': timestamps}, f)
                            os.replace(tmp_path, self.state_file)
                            return True
                        sleep_time = self.window - (now - timestamps[0]) + 0.05
                    finally:
                        self._unlock(lock_handle)
            except Exception as e:
                errors += 1
                print(f"  ⚠️ 限速器异常 ({errors}/10): {e}")
                if errors >= 10:
                    print("  ⚠️ 限速器连续异常，本次放行以避免卡死")
                    return True
                sleep_time = min(5.0, self.window / self.rate)

            if sleep_time > 0:
                if deadline is not None and time.time() + sleep_time > deadline:
                    return False
                time.sleep(sleep_time)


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


def _sleep_until(wait, deadline):
    """睡 wait 秒但不超过 deadline；已过 deadline 返回 False。"""
    if deadline is not None:
        remaining = deadline - time.time()
        if remaining <= 0:
            return False
        wait = min(wait, remaining)
    if wait > 0:
        time.sleep(wait)
    return deadline is None or time.time() < deadline


def get_magnet_info(magnet_link, deadline=None):
    """
    调用 whatslink.info API 获取磁力信息。
    返回 (info, transient)：
      - 成功：(info_dict, False)
      - 永久失败（4xx、API error、响应非法）：(None, False)
      - 临时失败（429/5xx/超时重试耗尽，或超过运行截止时间）：(None, True)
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
        if deadline is not None and time.time() >= deadline:
            print("    ⏸ 已达运行截止时间，API 请求放弃，该批稍后重试")
            return None, True
        if not get_rate_limiter().acquire(deadline):
            print("    ⏸ 已达运行截止时间，API 请求放弃，该批稍后重试")
            return None, True
        if API_REQUEST_DELAY > 0:
            time.sleep(API_REQUEST_DELAY)

        try:
            resp = requests.get(url, params=params, headers=headers,
                                timeout=(5, TIMEOUT))

            if resp.status_code == 429:
                last_error = "HTTP 429"
                if not last_attempt:
                    wait = min(API_BACKOFF_429_BASE * (2 ** attempt), API_BACKOFF_429_MAX)
                    print(f"    ⏸ API 429 限速，等待 {wait}s 后重试 ({attempt + 1}/{API_MAX_RETRIES})")
                    if not _sleep_until(wait, deadline):
                        return None, True
                continue

            if resp.status_code >= 500:
                last_error = f"HTTP {resp.status_code}"
                if not last_attempt:
                    wait = API_BACKOFF_5XX_BASE * (attempt + 1)
                    print(f"    ⏸ API {resp.status_code} 服务端错误，等待 {wait}s 后重试 "
                          f"({attempt + 1}/{API_MAX_RETRIES})")
                    if not _sleep_until(wait, deadline):
                        return None, True
                continue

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
            if len(screenshots) > MAX_SCREENSHOTS:
                print(f"    ⚠️ 截图数量 {len(screenshots)} 超过上限，只取前 {MAX_SCREENSHOTS} 张")
                screenshots = screenshots[:MAX_SCREENSHOTS]

            return {
                "name": name,
                "count": count,
                "size": size_str,
                "screenshots": screenshots
            }, False

        except (requests.exceptions.Timeout, requests.exceptions.ConnectionError) as e:
            last_error = type(e).__name__
            print(f"    ⏱ API {last_error} ({attempt + 1}/{API_MAX_RETRIES})")
            if not last_attempt and not _sleep_until(5, deadline):
                return None, True

        except requests.exceptions.RequestException as e:
            print(f"    ❌ API 请求不可重试异常: {e}")
            return None, False

    print(f"    ❌ API 临时失败（已重试 {API_MAX_RETRIES} 次）: {last_error}，该批稍后重试")
    return None, True


def _ip_is_public(ip):
    return not (ip.is_private or ip.is_loopback or ip.is_link_local
                or ip.is_reserved or ip.is_multicast or ip.is_unspecified)


_dns_cache = {}


def _host_resolves_public(host):
    """域名解析结果必须全部是公网 IP；解析失败返回 None（无法判定）。
    注：requests 会再次解析，DNS rebinding 的 TOCTOU 无法完全消除，
    这里挡住的是 API 直接返回内网域名/地址的常见情况。"""
    if host in _dns_cache:
        return _dns_cache[host]
    try:
        infos = socket.getaddrinfo(host, None)
    except Exception:
        return None
    result = bool(infos)
    for info in infos:
        try:
            ip = ipaddress.ip_address(info[4][0])
        except Exception:
            result = False
            break
        if not _ip_is_public(ip):
            result = False
            break
    _dns_cache[host] = result
    return result


def _is_safe_image_url(url):
    """只允许 http/https 公网地址，挡住 API 返回的内网/本机截图 URL（SSRF）。
    返回 True 安全 / False 不安全 / None 无法判定（DNS 解析失败，按临时失败处理）。
    识别 IP 的变体写法：2130706433、0x7f000001、0177.0.0.1、127.1 等。"""
    try:
        parsed = urlparse(url)
    except Exception:
        return False
    if parsed.scheme not in ('http', 'https') or not parsed.hostname:
        return False
    host = parsed.hostname.lower().rstrip('.')
    if host in ('localhost',) or host.endswith(('.local', '.internal', '.lan')):
        return False
    try:
        return _ip_is_public(ipaddress.ip_address(host))
    except ValueError:
        pass
    # 纯数字/十六进制形式的 IP 变体写法，inet_aton 能解析的都按 IP 判定
    if re.fullmatch(r'0[xX][0-9a-fA-F]+|[0-9.]+', host):
        try:
            packed = socket.inet_aton(host)
        except Exception:
            return False
        return _ip_is_public(ipaddress.ip_address(packed))
    return _host_resolves_public(host)


def download_and_convert_to_jpeg(url, quality=JPEG_QUALITY, max_retries=MAX_RETRIES,
                                 timeout=TIMEOUT, deadline=None):
    """
    下载图片并转换为 JPEG。返回 (临时文件路径或 None, 是否临时失败)。
    - URL 安全校验 + 手动跟随重定向并逐跳校验
    - 流式下载到临时文件（不占内存），限大小与总时长
    - P/LA/RGBA/CMYK 统一转 RGB，EXIF 方向校正
    - 内容非法是确定性失败，不重试；429/5xx/超时是临时失败
    """
    safe = _is_safe_image_url(url)
    if safe is None:
        print(f"    ⏸ 截图域名暂时无法解析，稍后重试: {str(url)[:120]}")
        return None, True
    if not safe:
        print(f"    ❌ 截图 URL 不安全或不支持，跳过: {str(url)[:120]}")
        return None, False

    last_error = None
    for attempt in range(max_retries):
        last_attempt = attempt == max_retries - 1
        if deadline is not None and time.time() >= deadline:
            return None, True
        download_path = None
        try:
            current_url = url
            resp = None
            for _redirect in range(4):
                resp = requests.get(current_url, timeout=(5, timeout),
                                    stream=True, allow_redirects=False)
                if resp.status_code in (301, 302, 303, 307, 308):
                    location = resp.headers.get('Location')
                    resp.close()
                    if not location:
                        return None, False
                    current_url = urljoin(current_url, location)
                    safe = _is_safe_image_url(current_url)
                    if safe is None:
                        return None, True
                    if not safe:
                        print(f"    ❌ 截图重定向到不安全地址，跳过: {current_url[:120]}")
                        return None, False
                    continue
                break
            else:
                # 重定向次数耗尽仍是 3xx：按临时失败处理，不把重定向响应当图片
                if resp is not None:
                    resp.close()
                print("    ⏸ 图片重定向次数过多，稍后重试")
                return None, True

            with resp:
                if resp.status_code == 429:
                    last_error = "HTTP 429"
                    if not last_attempt:
                        wait = IMAGE_BACKOFF_429_BASE * (attempt + 1)
                        print(f"    ⏸ 图片 429 限速，等待 {wait}s ({attempt + 1}/{max_retries})")
                        if not _sleep_until(wait, deadline):
                            return None, True
                    continue
                if resp.status_code >= 500:
                    last_error = f"HTTP {resp.status_code}"
                    if not last_attempt:
                        wait = 3 * (attempt + 1)
                        print(f"    ⏸ 图片 {resp.status_code} 服务端错误，等待 {wait}s "
                              f"({attempt + 1}/{max_retries})")
                        if not _sleep_until(wait, deadline):
                            return None, True
                    continue
                if resp.status_code >= 400:
                    print(f"    ❌ 图片 HTTP {resp.status_code}（不可重试），跳过")
                    return None, False

                content_length = resp.headers.get('Content-Length')
                if content_length and content_length.isdigit() \
                        and int(content_length) > MAX_IMAGE_BYTES:
                    print(f"    ❌ 图片过大 ({int(content_length)} 字节)，跳过")
                    return None, False

                fd, download_path = tempfile.mkstemp(suffix='.img')
                downloaded = 0
                started = time.time()
                with os.fdopen(fd, 'wb') as out_file:
                    for chunk in resp.iter_content(chunk_size=65536):
                        downloaded += len(chunk)
                        if downloaded > MAX_IMAGE_BYTES:
                            print(f"    ❌ 图片下载超过 {MAX_IMAGE_BYTES} 字节上限，跳过")
                            os.unlink(download_path)
                            return None, False
                        if time.time() - started > IMAGE_TOTAL_TIMEOUT:
                            print(f"    ❌ 图片下载超过 {IMAGE_TOTAL_TIMEOUT}s 总时长，跳过")
                            os.unlink(download_path)
                            return None, True
                        if deadline is not None and time.time() >= deadline:
                            os.unlink(download_path)
                            return None, True
                        out_file.write(chunk)

            try:
                with PILImage.open(download_path) as opened:
                    if opened.width * opened.height > MAX_IMAGE_PIXELS:
                        print(f"    ❌ 图片像素过大 ({opened.width}x{opened.height})，跳过")
                        return None, False
                    opened.load()
                    # exif_transpose 返回新图；先关原图再删文件，Windows 下才不会占用
                    img = ImageOps.exif_transpose(opened)
                    if img is opened:
                        img = opened.copy()
            except (UnidentifiedImageError, PILImage.DecompressionBombError) as e:
                print(f"    ❌ 图片内容非法（不可重试）: {e}")
                return None, False
            finally:
                if download_path and os.path.exists(download_path):
                    try:
                        os.unlink(download_path)
                    except OSError:
                        pass
                    download_path = None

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
                img.close()
            except Exception:
                try:
                    os.unlink(tmp_path)
                except Exception:
                    pass
                raise
            return tmp_path, False

        except (requests.exceptions.Timeout, requests.exceptions.ConnectionError) as e:
            last_error = type(e).__name__
            if download_path and os.path.exists(download_path):
                os.unlink(download_path)
            if not last_attempt and not _sleep_until(2, deadline):
                return None, True
        except requests.exceptions.RequestException as e:
            print(f"    ❌ 图片请求不可重试异常: {e}")
            return None, False
        except Exception as e:
            print(f"    ❌ 图片转换失败（不可重试）: {e}")
            return None, False

    print(f"    ❌ 图片下载临时失败（已重试 {max_retries} 次）: {last_error}")
    return None, True


def download_screenshots_parallel(urls, max_threads=None, deadline=None):
    """
    并行下载一行内的所有截图，保持顺序。
    返回 (临时文件路径列表, 临时失败数量)。永久失败的图直接缺失不计数。
    """
    if not urls:
        return [], 0
    if max_threads is None:
        max_threads = SCREENSHOT_THREADS

    results = {}
    transient_failures = 0
    with ThreadPoolExecutor(max_workers=max_threads) as tpe:
        future_to_index = {
            tpe.submit(download_and_convert_to_jpeg, u, deadline=deadline): i
            for i, u in enumerate(urls)
        }
        for future in as_completed(future_to_index):
            index = future_to_index[future]
            try:
                path, transient = future.result()
                if path:
                    results[index] = path
                elif transient:
                    transient_failures += 1
            except Exception as e:
                print(f"    截图下载异常: {e}")
                transient_failures += 1
    return [results[i] for i in sorted(results)], transient_failures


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
    提交批次文件、进度文件以及 Output 目录内的删除到 Git（带 push 重试）。
    删除也要暂存（git add -A 限定批次/进度路径），否则旧批次会残留在仓库。
    批次与进度同提交，要么一起推上去、要么一起留在本地，下次运行重做该批。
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

        # 暂存 Output 下批次文件的增删改（pathspec glob 不匹配子目录）
        subprocess.run(['git', 'add', '-A', '--', f':(glob){output_dir}/*.xlsx'],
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
    单个进程处理一行。args: (单元格文本, Excel行号, 截止时间戳或 None)
    result['status']: ok / invalid / error_permanent / error_transient / screenshot_transient
    screenshot_transient 表示信息已拿到但有截图临时失败，整行按临时失败重试补图。
    """
    cell_text, row_num, deadline = args

    result = {
        'magnet': cell_text,
        'magnet_key': magnet_key(cell_text),
        'name': '',
        'count': '',
        'size': '',
        'screenshots': [],
        'temp_files': [],
        'row_num': row_num,
        'status': 'ok',
        'extra': [],
    }

    link = extract_magnet(cell_text)
    if not link:
        result['name'] = "Invalid Link"
        result['status'] = 'invalid'
        return result

    info, transient = get_magnet_info(link, deadline=deadline)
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
    temp_files, transient_failures = download_screenshots_parallel(
        screenshot_urls, deadline=deadline)
    result['temp_files'] = temp_files
    if transient_failures:
        result['status'] = 'screenshot_transient'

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
                'failed_batches': [],
                'read_error_hash': '',
                'base_name': '',
                'batch_size': BATCH_SIZE,
            }
        return self.state[file_key]

    def reset_file_state(self, file_path, file_hash=''):
        """重置某文件的进度（内容变更时），保留 base_name 命名连续性。"""
        old_base = self.peek_file_state(file_path).get('base_name', '')
        self.state.pop(str(file_path), None)
        state = self.get_file_state(file_path)
        state['file_hash'] = file_hash
        state['base_name'] = old_base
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
        state['batch_size'] = BATCH_SIZE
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
    """按文件名做自然数字排序，返回类型统一的元组列表避免 str/int 比较错误。"""
    parts = re.split(r'(\d+)', path.stem)
    return [
        (1, int(p)) if p.isdigit() else (0, p.lower())
        for p in parts
    ]


def read_input_file(file_path):
    """
    读取输入 Excel 的第一个工作表（多表时告警）。
    返回 (headers, rows)，rows 只包含第一列非空的数据行（空行跳过不截断）。
    - 第一行第一列就是磁力链接时视为无标题行，数据不丢
    - 公式单元格无缓存值时，从公式文本中提取磁力链接
    读取失败抛异常，由调用方记录，绝不误标完成。
    """
    suffix = file_path.suffix.lower()
    raw_rows = []
    formula_first_col = {}
    if suffix in ('.xlsx', '.xlsm'):
        wb = load_workbook(file_path, read_only=True, data_only=True)
        try:
            if len(wb.worksheets) > 1:
                print(f"  ⚠️ {file_path.name} 有 {len(wb.worksheets)} 个工作表，只处理第一个"
                      f"（{wb.worksheets[0].title}）")
            ws = wb.worksheets[0]
            raw_rows = [tuple(row) for row in ws.iter_rows(values_only=True)]
        finally:
            wb.close()
        # 第二遍读公式文本，补救无缓存值的公式单元格
        try:
            wb2 = load_workbook(file_path, read_only=True, data_only=False)
            try:
                ws2 = wb2.worksheets[0]
                for idx, row in enumerate(ws2.iter_rows(values_only=True), start=1):
                    if row and isinstance(row[0], str) and row[0].startswith('='):
                        formula_first_col[idx] = row[0]
            finally:
                wb2.close()
        except Exception:
            formula_first_col = {}
    elif suffix == '.xls':
        if xlrd is None:
            raise RuntimeError("未安装 xlrd，无法读取 .xls 文件（pip install xlrd）")
        book = xlrd.open_workbook(str(file_path))
        if book.nsheets > 1:
            print(f"  ⚠️ {file_path.name} 有 {book.nsheets} 个工作表，只处理第一个")
        sheet = book.sheet_by_index(0)
        raw_rows = [tuple(sheet.row_values(i)) for i in range(sheet.nrows)]
    else:
        raise ValueError(f"不支持的文件类型: {file_path.name}")

    if not raw_rows:
        return list(DEFAULT_HEADERS), []

    # 无标题行检测：第一行第一列就是磁力链接
    first_cell = raw_rows[0][0] if raw_rows[0] else None
    has_header = not (isinstance(first_cell, str) and MAGNET_RE.search(first_cell))

    if has_header:
        header_row = raw_rows[0]
        data_start = 2
        data_rows = raw_rows[1:]
    else:
        header_row = [None] * len(raw_rows[0])
        data_start = 1
        data_rows = raw_rows
        print(f"  ⚠️ {file_path.name} 第一行就是磁力链接，按无标题行处理")

    headers = []
    for i, value in enumerate(header_row):
        text = str(value).strip() if value not in (None, '') else ''
        if not text:
            text = DEFAULT_HEADERS[i] if i < len(DEFAULT_HEADERS) else f"列{i + 1}"
        headers.append(text)
    while len(headers) < len(DEFAULT_HEADERS):
        headers.append(DEFAULT_HEADERS[len(headers)])

    rows = []
    for offset, row in enumerate(data_rows):
        index = data_start + offset
        cell = row[0] if row else None
        if cell in (None, ''):
            formula = formula_first_col.get(index, '')
            link = extract_magnet(formula)
            if link:
                cell = link
            else:
                continue
        cell_text = str(cell).strip()
        if not cell_text:
            continue
        extra = list(row[4:]) if len(row) > 4 else []
        extra += [None] * max(0, len(headers) - 4 - len(extra))
        rows.append((index, cell_text, extra))

    if not rows:
        # 第一列没有数据时提示磁力链接可能在其它列
        for row in data_rows:
            for value in row[1:]:
                if isinstance(value, str) and MAGNET_RE.search(value):
                    print(f"  ⚠️ {file_path.name} 第一列无磁力链接，但其它列有，"
                          f"请把磁力链接移到第一列")
                    return headers, rows
    return headers, rows


def _delete_old_batches(output_dir, base_name, from_batch=None):
    """删除某输入文件的批次文件；from_batch 给定时只删该批次及之后的。"""
    pattern = re.compile(r'^(\d+)_' + re.escape(base_name) + r'\.xlsx$')
    removed = 0
    if output_dir.exists():
        for path in output_dir.iterdir():
            match = pattern.match(path.name) if path.is_file() else None
            if match and (from_batch is None or int(match.group(1)) >= from_batch):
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
    返回 [(file_path, base_name), ...]，按文件名自然数字序。
    - 已完成且内容未变跳过；内容变了重置并删旧批次重跑
    - 读取失败且内容未变跳过，变更后自动重试
    - Input 中已删除的文件：清理其进度条目和输出批次（Input 为空时不清理，防误判）
    - 输出命名 base_name 存入进度保持连续，同名不同扩展名加后缀防覆盖
    """
    all_files = sorted(get_excel_files(input_dir), key=_natural_sort_key)

    # 清理已删除输入文件的残留。保护：若残留条目占已知文件一半以上，
    # 更像是 Input 不完整（本地移动/只放了部分文件），跳过清理防误删；
    # 确认要清理时设环境变量 FORCE_STALE_CLEANUP=1。
    if all_files:
        current_keys = {str(f) for f in all_files}
        current_stems = {f.stem for f in all_files}
        stale_keys = [k for k in list(progress_manager.state)
                      if not k.startswith('_') and k not in current_keys]
        known = len([k for k in progress_manager.state if not k.startswith('_')])
        if stale_keys and os.environ.get('FORCE_STALE_CLEANUP') != '1' \
                and len(stale_keys) > max(2, known // 2):
            print(f"  ⚠️ 有 {len(stale_keys)}/{known} 个进度条目的输入文件不在 Input 中，"
                  f"疑似 Input 不完整，跳过残留清理（确认清理设 FORCE_STALE_CLEANUP=1）")
            stale_keys = []
        for key in stale_keys:
            stale_state = progress_manager.state.get(key) or {}
            base = stale_state.get('base_name') or Path(key).stem
            if Path(key).stem not in current_stems:
                print(f"  🧹 输入文件已删除，清理残留输出: {key}")
                _delete_old_batches(output_dir, base)
            del progress_manager.state[key]
        if stale_keys:
            progress_manager.save_state()

    stem_counts = {}
    for f in all_files:
        stem_counts[f.stem] = stem_counts.get(f.stem, 0) + 1

    # 两遍分配输出命名：先为所有文件预留其已存 base_name，
    # 再给其余文件分配计算名并避开预留名，避免后面的计算名撞上前面的沿用名
    assigned_bases = {}
    reserved = set()
    for file_path in all_files:
        stored_base = progress_manager.peek_file_state(file_path).get('base_name') or ''
        if stored_base and stored_base not in reserved:
            assigned_bases[file_path] = stored_base
            reserved.add(stored_base)
    for file_path in all_files:
        if file_path in assigned_bases:
            continue
        computed_base = file_path.stem
        if stem_counts[computed_base] > 1:
            computed_base = f"{computed_base}_{file_path.suffix.lower().lstrip('.')}"
        base_name = computed_base
        suffix = 2
        while base_name in reserved:
            base_name = f"{computed_base}_{suffix}"
            suffix += 1
        assigned_bases[file_path] = base_name
        reserved.add(base_name)

    unprocessed = []
    dirty = False
    for file_path in all_files:
        base_name = assigned_bases[file_path]
        stored_base = progress_manager.peek_file_state(file_path).get('base_name') or ''
        if stored_base != base_name:
            progress_manager.get_file_state(file_path)['base_name'] = base_name
            dirty = True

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
            progress_manager.get_file_state(file_path)['base_name'] = base_name
            dirty = True
            unprocessed.append((file_path, base_name))
            continue

        if not stored_hash:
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


def prepare_retry_failed(input_dir, output_dir, progress_manager):
    """
    --retry-failed / RETRY_FAILED=1 时调用：把有 failed_rows 的文件
    回退到最早失败批次的起点，删除该批次及之后的输出，正常流程重做。
    """
    changed = False
    for key, state in list(progress_manager.state.items()):
        if key.startswith('_') or not isinstance(state, dict):
            continue
        if not state.get('failed_rows'):
            continue
        file_path = Path(key)
        base_name = state.get('base_name') or file_path.stem
        failed_batches = state.get('failed_batches') or []
        batch_size = state.get('batch_size') or BATCH_SIZE
        if failed_batches:
            first_failed = min(failed_batches)
            starts = state.get('failed_batch_starts') or {}
            if str(first_failed) in starts:
                state['processed_rows'] = starts[str(first_failed)]
            else:
                # 旧进度没有精确记录时才估算
                state['processed_rows'] = (first_failed - 1) * batch_size
            state['batches_created'] = [b for b in state.get('batches_created', [])
                                        if b < first_failed]
            _delete_old_batches(output_dir, base_name, from_batch=first_failed)
            print(f"  🔁 {file_path.name} 回退到批次 {first_failed} 重做失败行")
        else:
            state['processed_rows'] = 0
            state['batches_created'] = []
            _delete_old_batches(output_dir, base_name)
            print(f"  🔁 {file_path.name} 无失败批次记录，整文件重做")
        state['completed'] = False
        state['failed_rows'] = []
        state['failed_batches'] = []
        state['failed_batch_starts'] = {}
        state['blocked_runs'] = 0
        changed = True
    if changed:
        progress_manager.save_state()
    return changed


# ============================================================
# Excel 输出
# ============================================================
def _write_cell(worksheet, row, col, value, date_format=None):
    """写单元格：文本 write_string 防公式注入；日期写真正的日期类型。"""
    if value is None or value == '':
        return
    if isinstance(value, bool):
        worksheet.write_string(row, col, str(value))
    elif isinstance(value, (datetime, date)):
        worksheet.write_datetime(row, col, value, date_format)
    elif isinstance(value, (int, float)):
        worksheet.write_number(row, col, value)
    else:
        worksheet.write_string(row, col, str(value)[:32767])


# 截图单元格显示框：列宽 80 字符 ≈ 565px，行高 274pt ≈ 365px
_SCREENSHOT_BOX_PX = (565, 365)


def save_batch_to_file(batch_data, headers, batch_num, output_dir, base_name):
    """
    保存一批数据为独立 Excel，文件名 {batch_num:04d}_{base_name}.xlsx。
    列：磁力链接 / 名称 / 文件数 / 总大小 / 输入第5列起原始列 / 截图...
    截图等比缩放到单元格框内不溢出。先写临时文件再原子替换。
    """
    output_filename = f"{batch_num:04d}_{base_name}.xlsx"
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
        date_format = workbook.add_format({'num_format': 'yyyy-mm-dd hh:mm:ss'})
        worksheet.set_column(0, 3, 20)
        if extra_count:
            worksheet.set_column(4, 4 + extra_count - 1, 20)
        for i in range(max_screenshots):
            worksheet.set_column(screenshot_start_col + i,
                                 screenshot_start_col + i, DEFAULT_COL_WIDTH)

        for col_idx, header in enumerate(headers):
            worksheet.write_string(0, col_idx, str(header)[:32767])
        for i in range(max_screenshots):
            worksheet.write_string(0, screenshot_start_col + i, f"截图{i + 1}")

        for row_idx, row_data in enumerate(batch_data):
            excel_row = row_idx + 1
            _write_cell(worksheet, excel_row, 0, row_data['magnet'], date_format)
            _write_cell(worksheet, excel_row, 1, row_data['name'], date_format)
            _write_cell(worksheet, excel_row, 2, row_data['count'], date_format)
            _write_cell(worksheet, excel_row, 3, row_data['size'], date_format)
            for i, value in enumerate(row_data.get('extra') or []):
                _write_cell(worksheet, excel_row, 4 + i, value, date_format)

            temp_files = [p for p in (row_data.get('temp_files') or [])
                          if p and os.path.exists(p)]
            if temp_files:
                worksheet.set_row(excel_row, DEFAULT_ROW_HEIGHT)
                for i, tmp_img in enumerate(temp_files):
                    try:
                        with PILImage.open(tmp_img) as img:
                            scale = min(_SCREENSHOT_BOX_PX[0] / img.width,
                                        _SCREENSHOT_BOX_PX[1] / img.height, 1.0)
                        worksheet.insert_image(
                            excel_row, screenshot_start_col + i, tmp_img,
                            {'x_scale': scale, 'y_scale': scale})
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


def _clone_result(template, cell_text, row_num, extra):
    """克隆缓存/去重结果到另一行，截图临时文件复制一份独立的。"""
    result = dict(template)
    result['magnet'] = cell_text
    result['row_num'] = row_num
    result['extra'] = extra
    copied = []
    for path in template.get('temp_files') or []:
        if path and os.path.exists(path):
            fd, new_path = tempfile.mkstemp(suffix='.jpg')
            os.close(fd)
            shutil.copyfile(path, new_path)
            copied.append(new_path)
    result['temp_files'] = copied
    return result


CACHE_MAX_ENTRIES = _env_int('CACHE_MAX_ENTRIES', 300, 0, 100000)
CACHE_MAX_BYTES = _env_int('CACHE_MAX_MB', 512, 0, 102400) * 1024 * 1024


class ResultCache:
    """本次运行内的磁力结果缓存：相同链接跨行/跨批/跨文件只查一次 API。
    有条目数与总字节上限，超限按 FIFO 淘汰最旧条目并删其截图副本，
    避免一轮运行把缓存目录涨到 GB 级。"""

    def __init__(self, max_entries=None, max_bytes=None):
        self.entries = {}
        self.sizes = {}
        self.total_bytes = 0
        self.counter = 0
        self.max_entries = CACHE_MAX_ENTRIES if max_entries is None else max_entries
        self.max_bytes = CACHE_MAX_BYTES if max_bytes is None else max_bytes
        self.cache_dir = Path(tempfile.mkdtemp(prefix='magnet-cache-'))

    def get(self, key):
        return self.entries.get(key) if key else None

    def _evict_oldest(self):
        key = next(iter(self.entries))
        entry = self.entries.pop(key)
        self.total_bytes -= self.sizes.pop(key, 0)
        for path in entry.get('temp_files') or []:
            try:
                os.unlink(path)
            except OSError:
                pass

    def store(self, result):
        key = result.get('magnet_key')
        if not key or key in self.entries or self.max_entries == 0:
            return
        if result['status'] not in ('ok', 'error_permanent'):
            return
        stored = dict(result)
        copied = []
        size = 0
        self.counter += 1
        for path in result.get('temp_files') or []:
            if path and os.path.exists(path):
                dest = self.cache_dir / f"{self.counter}_{len(copied)}.jpg"
                shutil.copyfile(path, dest)
                copied.append(str(dest))
                size += dest.stat().st_size
        stored['temp_files'] = copied
        self.entries[key] = stored
        self.sizes[key] = size
        self.total_bytes += size
        while len(self.entries) > self.max_entries or \
                (self.max_bytes and self.total_bytes > self.max_bytes
                 and len(self.entries) > 1):
            self._evict_oldest()

    def close(self):
        shutil.rmtree(self.cache_dir, ignore_errors=True)


def _terminate_executor(executor):
    """批次超时后终止仍在跑的 worker 进程，避免它们在后台继续发 API 请求。
    用私有属性拿进程表，失败就退回 shutdown(wait=False)。"""
    try:
        processes = list(getattr(executor, '_processes', {}).values())
    except Exception:
        processes = []
    for proc in processes:
        try:
            if proc.is_alive():
                proc.terminate()
        except Exception:
            pass
    try:
        executor.shutdown(wait=False, cancel_futures=True)
    except Exception:
        pass


def _batch_api_calls(batch, cache):
    """估算一批真正需要查 API 的次数：扣掉缓存命中和批内重复。"""
    seen = set()
    calls = 0
    for _row_num, cell_text, _extra in batch:
        key = magnet_key(cell_text)
        if key:
            if key in seen or (cache and cache.get(key) is not None):
                continue
            seen.add(key)
        calls += 1
    return calls


def _run_batch(executor, batch, deadline, cache):
    """
    处理一批行：缓存命中和批内重复链接不重复查 API。
    batch: [(excel行号, 单元格文本, extra), ...]
    返回 (results, pool_broken)。worker 异常/进程池崩溃的行合成临时失败，不丢行。
    """
    results_by_row = {}
    representatives = {}   # magnet_key -> (row_num, cell_text, extra)
    duplicates = []        # (row_num, cell_text, extra, key)

    for row_num, cell_text, extra in batch:
        key = magnet_key(cell_text)
        cached = cache.get(key) if cache else None
        if cached is not None:
            results_by_row[row_num] = _clone_result(cached, cell_text, row_num, extra)
        elif key and key in representatives:
            duplicates.append((row_num, cell_text, extra, key))
        else:
            # 代表行（该 key 第一次出现，或无 key 的行）走提交流程
            representatives[key or f'__row{row_num}'] = (row_num, cell_text, extra)

    # 去重：representatives 中每个 key 只提交一次（无 key 的行各自提交）
    to_submit = list(representatives.values())
    submitted_results = {}
    pool_broken = False
    future_to_row = {}
    for row_num, cell_text, _extra in to_submit:
        try:
            future = executor.submit(_process_row_worker, (cell_text, row_num, deadline))
            future_to_row[future] = (row_num, cell_text)
        except BrokenExecutor as e:
            pool_broken = True
            print(f"  ⚠️ 进程池已崩溃，第 {row_num} 行按临时失败处理: {e}")
            submitted_results[row_num] = {
                'magnet': cell_text, 'magnet_key': magnet_key(cell_text),
                'name': 'Error', 'count': '', 'size': '', 'screenshots': [],
                'temp_files': [], 'row_num': row_num,
                'status': 'error_transient', 'extra': [],
            }

    if future_to_row:
        wait_timeout = None
        if deadline is not None:
            wait_timeout = max(0, deadline - time.time()) + 120
        try:
            for future in as_completed(future_to_row, timeout=wait_timeout):
                row_num, cell_text = future_to_row[future]
                try:
                    submitted_results[row_num] = future.result()
                except BrokenExecutor as e:
                    pool_broken = True
                    print(f"  ⚠️ 第 {row_num} 行 worker 进程崩溃，按临时失败重试: {e}")
                    submitted_results[row_num] = {
                        'magnet': cell_text, 'magnet_key': magnet_key(cell_text),
                        'name': 'Error', 'count': '', 'size': '', 'screenshots': [],
                        'temp_files': [], 'row_num': row_num,
                        'status': 'error_transient', 'extra': [],
                    }
                except Exception as e:
                    print(f"  ⚠️ 第 {row_num} 行 worker 异常，将按临时失败重试: {e}")
                    submitted_results[row_num] = {
                        'magnet': cell_text, 'magnet_key': magnet_key(cell_text),
                        'name': 'Error', 'count': '', 'size': '', 'screenshots': [],
                        'temp_files': [], 'row_num': row_num,
                        'status': 'error_transient', 'extra': [],
                    }
        except FutureTimeoutError:
            print("  ⚠️ 批次等待超时，未完成行按临时失败处理，终止残留 worker")
            pool_broken = True
            _terminate_executor(executor)
            for future, (row_num, cell_text) in future_to_row.items():
                if row_num not in submitted_results:
                    future.cancel()
                    submitted_results[row_num] = {
                        'magnet': cell_text, 'magnet_key': magnet_key(cell_text),
                        'name': 'Error', 'count': '', 'size': '', 'screenshots': [],
                        'temp_files': [], 'row_num': row_num,
                        'status': 'error_transient', 'extra': [],
                    }

    # 代表行结果入缓存，再展开到全部行
    if cache:
        for result in submitted_results.values():
            cache.store(result)

    rep_result_by_key = {}
    for row_num, cell_text, extra in to_submit:
        result = submitted_results[row_num]
        result['extra'] = extra
        results_by_row[row_num] = result
        if result.get('magnet_key'):
            rep_result_by_key[result['magnet_key']] = result

    for row_num, cell_text, extra, key in duplicates:
        template = rep_result_by_key.get(key)
        if template is not None:
            results_by_row[row_num] = _clone_result(template, cell_text, row_num, extra)

    results = [results_by_row[row_num] for row_num, _t, _e in batch]
    results.sort(key=lambda r: r['row_num'])
    return results, pool_broken


# ============================================================
# 单文件处理
# ============================================================
_TRANSIENT_STATUSES = ('error_transient', 'screenshot_transient')


def process_single_file(file_path, base_name, output_dir, progress_manager,
                        deadline, cache=None, run_processed=0,
                        file_index=None, total_files=None):
    """
    处理单个 Excel 文件。每批 BATCH_SIZE 行保存一个 Excel 并提交 Git。
    批次原子：临时失败（含截图临时失败）先批内重试，仍失败整批不保存、
    进度不推进，下次运行重做；连续 MAX_BLOCKED_RUNS 次被挡才记 Error 推进。
    截止时间贯穿 worker/限速/重试，被截止打断的批次也计入 blocked_runs，
    不会出现每轮都被杀、计数永远不累积的死循环。
    返回 (本次处理行数, 状态) done / partial_time / blocked / read_error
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
        progress_manager.get_file_state(file_path)['base_name'] = base_name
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
    # 批次号按已创建批次延续，改 BATCH_SIZE 也不会覆盖已有批次
    batches_created = progress_manager.peek_file_state(file_path).get('batches_created') or []
    batch_num = (max(batches_created) + 1) if batches_created else 1

    executor = ProcessPoolExecutor(max_workers=MAX_WORKERS)
    try:
        for batch_start in range(0, len(rows_to_process), BATCH_SIZE):
            batch = rows_to_process[batch_start:batch_start + BATCH_SIZE]

            remaining = deadline - time.time()
            estimated_batch_seconds = _batch_api_calls(batch, cache) / API_RATE_LIMIT * 60 * 1.2 + 60
            already_processed = run_processed + processed_count
            if remaining <= 0 or (already_processed > 0
                                  and remaining < estimated_batch_seconds):
                print(f"  已接近运行时间上限（剩余 {max(0, remaining) / 60:.1f} 分钟），"
                      f"下次运行继续")
                return processed_count, 'partial_time'

            print(f"\n  ▶ 批次 {batch_num}（{len(batch)} 行，"
                  f"进度 {batch_start + 1}-{batch_start + len(batch)}/{len(rows_to_process)}）")

            results, pool_broken = _run_batch(executor, batch, deadline, cache)

            for retry_round in range(BATCH_TRANSIENT_RETRIES):
                failed = [r for r in results if r['status'] in _TRANSIENT_STATUSES]
                if not failed:
                    break
                if time.time() >= deadline:
                    print("  ⏸ 已达运行截止时间，停止批内重试")
                    break
                print(f"  🔁 {len(failed)} 行临时失败，批内重试 "
                      f"({retry_round + 1}/{BATCH_TRANSIENT_RETRIES})")
                if pool_broken:
                    executor.shutdown(wait=False, cancel_futures=True)
                    executor = ProcessPoolExecutor(max_workers=MAX_WORKERS)
                    pool_broken = False
                    print("  ♻️ 进程池已重建")
                if not _sleep_until(20 * (retry_round + 1), deadline):
                    break
                extra_by_row = {row_num: extra for row_num, _t, extra in batch}
                retry_batch = [(r['row_num'], r['magnet'], extra_by_row.get(r['row_num'], []))
                               for r in failed]
                retry_results_list, pool_broken = _run_batch(
                    executor, retry_batch, deadline, cache)
                retry_results = {r['row_num']: r for r in retry_results_list}
                merged = []
                for r in results:
                    if r['row_num'] in retry_results:
                        _cleanup_temp_files([r])
                        merged.append(retry_results[r['row_num']])
                    else:
                        merged.append(r)
                results = merged

            still_failed = [r for r in results if r['status'] in _TRANSIENT_STATUSES]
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
                failed_row_nums = [r['row_num'] for r in still_failed]
                state.setdefault('failed_rows', [])
                state.setdefault('failed_batches', [])
                for n in failed_row_nums:
                    if n not in state['failed_rows']:
                        state['failed_rows'].append(n)
                if batch_num not in state['failed_batches']:
                    state['failed_batches'].append(batch_num)
                # 记录失败批次的精确起始下标，--retry-failed 回退不用估算
                starts = state.setdefault('failed_batch_starts', {})
                starts[str(batch_num)] = start_row + batch_start
                print(f"  ⚠️ 连续 {MAX_BLOCKED_RUNS} 次运行被临时失败挡住，"
                      f"以下行记 Error/缺图并推进（可用 --retry-failed 重做）: {failed_row_nums}")
                progress_manager.save_state()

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
            if pool_broken:
                executor.shutdown(wait=False, cancel_futures=True)
                executor = ProcessPoolExecutor(max_workers=MAX_WORKERS)
                pool_broken = False
    finally:
        executor.shutdown(wait=False, cancel_futures=True)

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
def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    retry_failed = '--retry-failed' in argv or os.environ.get('RETRY_FAILED') == '1'

    start_time = time.time()
    deadline = start_time + MAX_RUN_TIME * 60

    print("=" * 60)
    print("磁力链接批量处理器 - GitHub Actions 版本")
    print("  跨行多进程 + 行内多线程 + 全局限速 + 阶段性保存 + 结果缓存")
    print("=" * 60)
    print(f"运行时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    if retry_failed:
        print("模式: 重做 failed_rows 所在批次 (--retry-failed)")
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
    if retry_failed:
        prepare_retry_failed(input_dir, output_dir, progress_manager)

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
    cache = ResultCache()
    try:
        for index, (file_path, base_name) in enumerate(unprocessed_files, 1):
            if time.time() >= deadline:
                print("\n⚠️ 已达到运行时间上限，将在下次运行继续")
                break

            try:
                processed, status = process_single_file(
                    file_path, base_name, output_dir, progress_manager, deadline,
                    cache=cache, run_processed=total_processed,
                    file_index=index, total_files=len(unprocessed_files)
                )
            except Exception as e:
                # 单个文件意外崩溃不拖垮整轮运行
                import traceback
                traceback.print_exc()
                print(f"❌ 处理 {file_path.name} 时意外出错，跳过该文件下次重试: {e}")
                blocked_files.append(file_path.name)
                continue
            total_processed += processed

            if status == 'partial_time':
                print("\n" + "=" * 60)
                print("⚠️ 已达到运行时间上限，将在下次运行继续")
                print(f"  本次处理: {total_processed} 行")
                print(f"  累计处理: {progress_manager.get_total_processed()} 行")
                print("=" * 60)
                return
            elif status == 'blocked':
                blocked_files.append(file_path.name)
            elif status == 'read_error':
                read_error_files.append(file_path.name)
    finally:
        cache.close()

    print("\n" + "=" * 60)
    print("🎉 本次运行结束")
    print(f"  处理行数: {total_processed}")
    print(f"  缓存命中节省的 API 查询: 见各批次日志（缓存条目 {len(cache.entries)}）")
    print(f"  输出目录: {output_dir}")
    if blocked_files:
        print(f"  ⏸ 被临时失败挡住、下次运行重试的文件: {blocked_files}")
    if read_error_files:
        print(f"  ❌ 读取失败、内容变更后自动重试的文件: {read_error_files}")
    print("=" * 60)


if __name__ == "__main__":
    main()
