# -*- coding: utf-8 -*-
"""
In-memory runtime log buffering & on-demand / crash log export for
Dermatology Pathology Reporting System.

Logs are NEVER written to disk during normal startup or normal shutdown.
Log files under <BASE_DIR>/log/ are created ONLY when:
  1. An unhandled exception / abnormal crash interrupts the application, or
  2. The user manually clicks "打印日志" in Settings (/api/system/export_log).
"""
import os
import sys
import json
import sqlite3
import platform
import threading
import traceback
from collections import deque
from datetime import datetime

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DEFAULT_LOG_DIR = os.path.join(BASE_DIR, "log")

_LOCK = threading.RLock()
_TLS = threading.local()
_START_TIME = datetime.now()
_LOG_LINES = deque(maxlen=3000)
_ERROR_RECORDS = deque(maxlen=200)
_INSTALLED = False
_ORIG_EXCEPTHOOK = None
_ORIG_THREADING_EXCEPTHOOK = None

_BENIGN_SOCKET_ERRORS = (BrokenPipeError, ConnectionResetError, ConnectionAbortedError)


def _now_str():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S.%f")[:-3]


def _format_duration(delta):
    total_secs = max(0, int(delta.total_seconds()))
    hours, rem = divmod(total_secs, 3600)
    minutes, seconds = divmod(rem, 60)
    return f"{hours:02d}:{minutes:02d}:{seconds:02d}"


def record_log(message, level="INFO", source="app"):
    """Append timestamped log entry to the in-memory ring buffer."""
    if message is None:
        return
    text = str(message).rstrip("\r\n")
    if not text:
        return
    ts = _now_str()
    thread_name = threading.current_thread().name
    with _LOCK:
        for line in text.splitlines():
            _LOG_LINES.append(f"[{ts}] [{level}] [{source}] [{thread_name}] {line}")


def record_exception(exc=None, tb_str=None, source="app", context=""):
    """Capture exception details and full traceback into memory."""
    if tb_str is None:
        tb_str = traceback.format_exc()
    if not tb_str or tb_str.strip() == "NoneType: None":
        if exc is not None:
            tb_str = "".join(traceback.format_exception(type(exc), exc, getattr(exc, "__traceback__", None)))
        else:
            tb_str = ""
    err_summary = f"{type(exc).__name__}: {exc}" if exc is not None else (tb_str.strip().splitlines()[-1] if tb_str.strip() else "Unknown Error")
    ts = _now_str()
    thread_name = threading.current_thread().name
    rec = {
        "time": ts,
        "source": source,
        "thread": thread_name,
        "context": context,
        "error": err_summary,
        "traceback": tb_str.rstrip(),
    }
    with _LOCK:
        _ERROR_RECORDS.append(rec)
    header = f"{source}: {err_summary}" + (f" ({context})" if context else "")
    record_log(header, level="ERROR", source=source)
    if tb_str.strip():
        record_log(tb_str.rstrip(), level="TRACE", source=source)
    return rec


class _TeedStream:
    """Thread-safe stream wrapper mirroring writes to original stream + memory buffer."""

    def __init__(self, orig_stream, stream_name="stdout"):
        self._orig = orig_stream
        self._stream_name = stream_name
        self._level = "STDERR" if stream_name == "stderr" else "STDOUT"
        self._line_buf = ""

    @property
    def encoding(self):
        val = getattr(self._orig, "encoding", None)
        return val if isinstance(val, str) and val else "utf-8"

    @property
    def errors(self):
        val = getattr(self._orig, "errors", None)
        return val if isinstance(val, str) and val else "replace"

    def isatty(self):
        if self._orig is None:
            return False
        try:
            return bool(self._orig.isatty())
        except Exception:
            return False

    def reconfigure(self, *args, **kwargs):
        if self._orig is not None and hasattr(self._orig, "reconfigure"):
            try:
                return self._orig.reconfigure(*args, **kwargs)
            except Exception:
                pass

    def write(self, data):
        if not data:
            return 0
        if self._orig is not None:
            try:
                self._orig.write(data)
            except Exception:
                pass
        if getattr(_TLS, "in_tee", False):
            return len(data)
        _TLS.in_tee = True
        try:
            with _LOCK:
                self._line_buf += str(data)
                while "\n" in self._line_buf:
                    line, self._line_buf = self._line_buf.split("\n", 1)
                    if line.strip("\r"):
                        record_log(line.rstrip("\r"), level=self._level, source=self._stream_name)
                if len(self._line_buf) > 4096:
                    record_log(self._line_buf, level=self._level, source=self._stream_name)
                    self._line_buf = ""
        finally:
            _TLS.in_tee = False
        return len(data)

    def writelines(self, lines):
        for line in lines:
            self.write(line)

    def flush(self):
        with _LOCK:
            if self._line_buf.strip("\r\n "):
                record_log(self._line_buf.rstrip("\r\n"), level=self._level, source=self._stream_name)
                self._line_buf = ""
        if self._orig is not None:
            try:
                self._orig.flush()
            except Exception:
                pass

    def fileno(self):
        if self._orig is not None and hasattr(self._orig, "fileno"):
            return self._orig.fileno()
        raise OSError("Stream has no underlying file descriptor")

    def __getattr__(self, name):
        if self._orig is not None:
            return getattr(self._orig, name)
        raise AttributeError(name)


def is_stdout_teed():
    return isinstance(sys.stdout, _TeedStream)


def _handle_uncaught_exception(exc_type, exc_value, exc_tb):
    if exc_type is not None and issubclass(exc_type, (KeyboardInterrupt, SystemExit)):
        if _ORIG_EXCEPTHOOK:
            _ORIG_EXCEPTHOOK(exc_type, exc_value, exc_tb)
        return
    tb_str = "".join(traceback.format_exception(exc_type, exc_value, exc_tb))
    record_exception(exc=exc_value, tb_str=tb_str, source="sys.excepthook", context="未捕获主异常")
    try:
        log_path, _, _ = write_log_file(reason="crash", extra_tb=tb_str, trigger_source="sys.excepthook")
        if sys.stderr is not None:
            try:
                sys.stderr.write(f"\n[CrashLog] 程序异常中断，已输出错误日志: {log_path}\n")
            except Exception:
                pass
    except Exception:
        pass
    if _ORIG_EXCEPTHOOK:
        _ORIG_EXCEPTHOOK(exc_type, exc_value, exc_tb)


def _handle_thread_exception(args):
    exc_type = getattr(args, "exc_type", None)
    exc_value = getattr(args, "exc_value", None)
    exc_tb = getattr(args, "exc_traceback", None)
    thread_obj = getattr(args, "thread", None)
    thread_name = getattr(thread_obj, "name", "Thread")
    if exc_type is not None and issubclass(exc_type, (KeyboardInterrupt, SystemExit)):
        return
    tb_str = "".join(traceback.format_exception(exc_type, exc_value, exc_tb))
    record_exception(exc=exc_value, tb_str=tb_str, source=f"thread:{thread_name}", context="后台线程未捕获异常")
    if exc_value is None or not isinstance(exc_value, _BENIGN_SOCKET_ERRORS):
        try:
            write_log_file(reason="crash", extra_tb=tb_str, trigger_source=f"thread:{thread_name}")
        except Exception:
            pass
    if _ORIG_THREADING_EXCEPTHOOK and _ORIG_THREADING_EXCEPTHOOK is not _handle_thread_exception:
        try:
            _ORIG_THREADING_EXCEPTHOOK(args)
        except Exception:
            pass


def install_runtime_logging():
    """
    Install in-memory stdout/stderr capture and crash exception hooks.
    Does NOT create any folder or file on disk during normal startup.
    """
    global _INSTALLED, _ORIG_EXCEPTHOOK, _ORIG_THREADING_EXCEPTHOOK
    with _LOCK:
        if not isinstance(sys.stdout, _TeedStream):
            sys.stdout = _TeedStream(sys.stdout, stream_name="stdout")
        if not isinstance(sys.stderr, _TeedStream):
            sys.stderr = _TeedStream(sys.stderr, stream_name="stderr")
        if not _INSTALLED:
            _ORIG_EXCEPTHOOK = sys.excepthook
            sys.excepthook = _handle_uncaught_exception
            if hasattr(threading, "excepthook"):
                _ORIG_THREADING_EXCEPTHOOK = threading.excepthook
                threading.excepthook = _handle_thread_exception
            _INSTALLED = True


def _collect_workspace_diagnostics(work_dir):
    lines = []
    if not work_dir:
        lines.append("工作目录: (未配置)")
        return lines

    lines.append(f"工作目录: {work_dir}")
    lines.append(f"目录是否存在: {os.path.exists(work_dir)}")
    if not os.path.isdir(work_dir):
        return lines

    expected_subdirs = ["未归档报告", "已归档报告", "特殊患者归档", "数据库", "领取表"]
    for sub in expected_subdirs:
        sub_path = os.path.join(work_dir, sub)
        if os.path.isdir(sub_path):
            try:
                cnt = len(os.listdir(sub_path))
                lines.append(f"  - {sub}: 存在 (直接子项数: {cnt})")
            except Exception as e:
                lines.append(f"  - {sub}: 存在 (读取子项失败: {e})")
        else:
            lines.append(f"  - {sub}: 不存在")

    db_path = os.path.join(work_dir, "数据库", "pathology.db")
    if os.path.isfile(db_path):
        try:
            db_size = os.path.getsize(db_path)
            lines.append(f"SQLite 数据库: {db_path} ({db_size} bytes)")
            conn = sqlite3.connect(f"file:{db_path}?mode=ro", uri=True, timeout=1.5)
            try:
                p_cnt = conn.execute("SELECT COUNT(*) FROM patients").fetchone()[0]
                lines.append(f"  - patients 总记录数: {p_cnt}")
                rows = conn.execute(
                    "SELECT COALESCE(review_status, '未知'), COALESCE(archived, 0), COUNT(*) "
                    "FROM patients GROUP BY review_status, archived"
                ).fetchall()
                for st, arch, c in rows:
                    lines.append(f"    * 状态={st}, archived={arch}: {c} 条")
                try:
                    ihc_cnt = conn.execute("SELECT COUNT(*) FROM ihc_reports").fetchone()[0]
                    lines.append(f"  - ihc_reports 总记录数: {ihc_cnt}")
                except Exception:
                    pass
            finally:
                conn.close()
        except Exception as e:
            lines.append(f"SQLite 数据库诊断失败: {e}")
    else:
        lines.append(f"SQLite 数据库: 未找到 ({db_path})")
    return lines


def build_log_report(reason="manual", extra_tb="", trigger_source=""):
    """Compile complete diagnostic log text for file export."""
    now = datetime.now()
    reason_desc = (
        "程序出错/异常中断自动转储 (Crash / Abnormal Interruption)"
        if reason == "crash"
        else "用户手动在系统设置点击【打印日志】导出 (Manual Export)"
    )

    lines = [
        "=" * 76,
        "皮肤病理报告系统 - 后台详细运行与调试日志",
        "=" * 76,
        f"生成时间      : {now.strftime('%Y-%m-%d %H:%M:%S.%f')[:-3]}",
        f"触发原因      : {reason_desc}",
    ]
    if trigger_source:
        lines.append(f"触发来源      : {trigger_source}")
    lines.extend([
        f"进程 PID      : {os.getpid()}",
        f"启动时间      : {_START_TIME.strftime('%Y-%m-%d %H:%M:%S')}",
        f"运行时长      : {_format_duration(now - _START_TIME)}",
        f"程序主目录    : {BASE_DIR}",
        f"当前工作路径  : {os.getcwd()}",
        f"Python 版本   : {sys.version.replace(chr(10), ' ')}",
        f"Python 可执行 : {sys.executable}",
        f"操作系统      : {platform.platform()} ({platform.machine()})",
        f"命令行参数    : {sys.argv}",
        "",
        "-" * 76,
        "[1] 当前配置与历史配置 (config.json / config_old.json)",
        "-" * 76,
    ])

    cfg = {}
    history = {}
    try:
        from app.config import (
            CONFIG_FILE_PATH,
            CONFIG_HISTORY_FILE_PATH,
            load_config,
            load_config_history,
        )
        cfg = load_config()
        history = load_config_history(cfg=cfg)
        lines.append(f"config.json 路径     : {CONFIG_FILE_PATH} (存在={os.path.exists(CONFIG_FILE_PATH)})")
        lines.append(json.dumps(cfg, ensure_ascii=False, indent=2))
        lines.append("")
        lines.append(f"config_old.json 路径 : {CONFIG_HISTORY_FILE_PATH} (存在={os.path.exists(CONFIG_HISTORY_FILE_PATH)})")
        lines.append(json.dumps(history, ensure_ascii=False, indent=2))
    except Exception as e:
        lines.append(f"读取配置文件失败: {e}")

    rt_file = os.environ.get("DERM_RUNTIME_FILE") or os.path.join(BASE_DIR, ".server_runtime.json")
    lines.append("")
    lines.append(f".server_runtime.json : {rt_file} (存在={os.path.exists(rt_file)})")
    if os.path.exists(rt_file):
        try:
            with open(rt_file, "r", encoding="utf-8", errors="replace") as rf:
                lines.append(rf.read().strip())
        except Exception as e:
            lines.append(f"读取运行状态文件失败: {e}")

    lines.extend([
        "",
        "-" * 76,
        "[2] 工作目录与数据库状态检查 (Workspace & DB Diagnostics)",
        "-" * 76,
    ])
    lines.extend(_collect_workspace_diagnostics(cfg.get("work_dir", "")))

    lines.extend([
        "",
        "-" * 76,
        "[3] 异常与错误追踪记录 (Captured Exceptions & Tracebacks)",
        "-" * 76,
    ])
    if extra_tb and str(extra_tb).strip():
        lines.append("[当前中断堆栈]")
        lines.append(str(extra_tb).rstrip())
        lines.append("")

    with _LOCK:
        err_snapshot = list(_ERROR_RECORDS)
        log_snapshot = list(_LOG_LINES)

    if err_snapshot:
        for idx, rec in enumerate(err_snapshot, 1):
            lines.append(f"#{idx} [{rec['time']}] source={rec['source']} thread={rec['thread']}")
            if rec.get("context"):
                lines.append(f"   context: {rec['context']}")
            lines.append(f"   error  : {rec['error']}")
            if rec.get("traceback"):
                for tb_line in rec["traceback"].splitlines():
                    lines.append(f"   {tb_line}")
    else:
        lines.append("(本次运行期间未捕获到异常记录)")

    lines.extend([
        "",
        "-" * 76,
        f"[4] 后台运行全量日志明细 (共 {len(log_snapshot)} 条)",
        "-" * 76,
    ])
    if log_snapshot:
        lines.extend(log_snapshot)
    else:
        lines.append("(暂无运行日志条目)")
    lines.append("")
    return "\n".join(lines)


def write_log_file(reason="manual", log_dir=None, extra_tb="", trigger_source="", prefix=None):
    """
    Create <log_dir> (default <BASE_DIR>/log) and write a complete log file.
    Returns (log_path, filename, byte_size).
    """
    # Flush pending teed stream lines first so latest prints appear in log
    for strm in (sys.stdout, sys.stderr):
        if isinstance(strm, _TeedStream):
            try:
                strm.flush()
            except Exception:
                pass

    target_dir = log_dir or DEFAULT_LOG_DIR
    os.makedirs(target_dir, exist_ok=True)

    tag = prefix or ("crash" if reason == "crash" else "debug")
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = f"derm_{tag}_{stamp}.log"
    log_path = os.path.join(target_dir, filename)
    seq = 1
    while os.path.exists(log_path):
        filename = f"derm_{tag}_{stamp}_{seq}.log"
        log_path = os.path.join(target_dir, filename)
        seq += 1

    report_text = build_log_report(reason=reason, extra_tb=extra_tb, trigger_source=trigger_source)
    raw = report_text.encode("utf-8")
    with open(log_path, "wb") as f:
        f.write(raw)
    return log_path, filename, len(raw)
