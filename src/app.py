"""Local Web desktop front end for the rockhead contour engine (Edge App window)."""
from __future__ import annotations

import ctypes
import http.server
import json
import os
import queue
import secrets
import shutil
import socketserver
import subprocess
import sys
import tempfile
import threading
import time
import traceback
import urllib.parse
import urllib.request
import webbrowser
from pathlib import Path
import tkinter as tk
from tkinter import filedialog

from rockhead import (
    DEFAULT_PADDING_PERCENT,
    DEFAULT_SURFER_INTERVAL,
    PADDING_OPTIONS,
    SURFER_INTERVALS,
    VERSION,
    InputError,
    Settings,
    extract_points,
    find_header,
    generate,
    infer_columns,
    read_table,
    sheet_names,
)
from surfer_mode import generate_surfer, padded_bounds, resolve_surfer_template


CONTACT = "sun.yuze@foxmail.com"
AUTO_ID_OPTION = "自动孔号（使用行号）"
ALLOWED_EXTENSIONS = {".xlsx", ".xlsm", ".xls", ".csv"}
MAX_UPLOAD_BYTES = 100 * 1024 * 1024


def app_root() -> Path:
    return Path(sys.executable).parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent.parent


def ui_html_path() -> Path:
    return Path(__file__).resolve().parent / "ui.html"


def enable_hidpi() -> None:
    if sys.platform != "win32":
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass


class AppState:
    """Thread-safe application state coordinating table validation and DXF generation."""

    def __init__(self) -> None:
        self.lock = threading.Lock()
        self.temp_dir = tempfile.TemporaryDirectory(prefix="rockhead_ui_")
        self._upload_seq = 0
        self.source_path: str | None = None
        self.display_name = ""
        self.sheet_headers: dict[str, int] = {}
        self.sheets: list[str] = []
        self.sheet = ""
        self.header_row = 1
        self.table = None
        self.column_choices: dict[str, list[str]] = {k: [] for k in ("id", "x", "y", "z")}
        self.columns: dict[str, str] = {k: "" for k in ("id", "x", "y", "z")}
        self.preview_headers: list[str] = []
        self.preview_rows: list[list[str]] = []
        self.padding_percent = DEFAULT_PADDING_PERCENT
        self.interval = DEFAULT_SURFER_INTERVAL
        self.output_dir = str(app_root() / "outputs")
        self.valid = False
        self.borehole_count = 0
        self.ranges: dict[str, float] | None = None
        self.summary = "尚未载入数据"
        self.error_detail = ""
        self.status = "选择或拖入钻孔表后，确认参数即可生成 DXF。"
        self.busy = False
        self.last_report: dict | None = None
        self.last_error = ""
        self.needs_review = False
        self.review_reason = ""
        self.review_seq = 0
        self.preview_version = 0
        self.params_dirty = False

    def cleanup(self) -> None:
        try:
            self.temp_dir.cleanup()
        except Exception:
            pass

    def is_busy(self) -> bool:
        with self.lock:
            return self.busy

    def preview_file_path(self) -> Path | None:
        with self.lock:
            if not self.last_report:
                return None
            path = Path(self.last_report["preview"])
            return path if path.is_file() else None

    def snapshot(self) -> dict:
        with self.lock:
            return {
                "version": VERSION,
                "source_loaded": bool(self.source_path),
                "table_loaded": self.table is not None,
                "display_name": self.display_name,
                "sheets": list(self.sheets),
                "sheet": self.sheet,
                "header_row": self.header_row,
                "column_choices": {k: list(v) for k, v in self.column_choices.items()},
                "columns": dict(self.columns),
                "preview_headers": list(self.preview_headers),
                "preview_rows": [list(row) for row in self.preview_rows],
                "padding_percent": self.padding_percent,
                "interval": self.interval,
                "output_dir": self.output_dir,
                "valid": self.valid,
                "borehole_count": self.borehole_count,
                "ranges": dict(self.ranges) if self.ranges else None,
                "summary": self.summary,
                "error_detail": self.error_detail,
                "status": self.status,
                "busy": self.busy,
                "last_report": self._report_summary_locked(),
                "last_error": self.last_error,
                "needs_review": self.needs_review,
                "review_reason": self.review_reason,
                "review_seq": self.review_seq,
                "preview_version": self.preview_version,
                "params_dirty": self.params_dirty,
            }

    def _report_summary_locked(self) -> dict | None:
        if not self.last_report:
            return None
        return {
            "boreholes": self.last_report["boreholes"],
            "interval": self.last_report["interval"],
            "padding_percent": self.last_report["padding_percent"],
            "warnings": list(self.last_report.get("warnings") or []),
            "output_dir": self.last_report["output_dir"],
        }

    def _parsed_columns_locked(self) -> dict[str, int | None]:
        result: dict[str, int | None] = {}
        for key in ("id", "x", "y", "z"):
            value = self.columns.get(key, "")
            result[key] = int(value.split(":", 1)[0]) - 1 if ":" in value else None
        return result

    def _set_read_error_locked(self, exc: Exception) -> None:
        self.table = None
        self.preview_headers = []
        self.preview_rows = []
        for key in ("id", "x", "y", "z"):
            self.column_choices[key] = []
            self.columns[key] = ""
        msg = str(exc).strip()
        self.valid = False
        self.borehole_count = 0
        self.ranges = None
        self.error_detail = msg or "无法读取数据"
        self.summary = msg.splitlines()[0] if msg else "无法读取数据"
        self.status = "读取失败，请检查文件、工作表或表头行。"
        self.needs_review = True
        self.review_reason = self.summary

    def _validate_columns_locked(self, preserve_multi_sheet_warn: bool = False) -> bool:
        if self.table is None:
            return False
        try:
            pts = extract_points(self.table, self._parsed_columns_locked())
            low = pts.xyz.min(axis=0)
            high = pts.xyz.max(axis=0)
            self.valid = True
            self.borehole_count = len(pts.ids)
            self.ranges = {
                "xmin": float(low[0]),
                "xmax": float(high[0]),
                "ymin": float(low[1]),
                "ymax": float(high[1]),
                "zmin": float(low[2]),
                "zmax": float(high[2]),
            }
            self.summary = (
                f"已识别 {len(pts.ids)} 个钻孔  |  "
                f"X {low[0]:.3f}–{high[0]:.3f}  |  "
                f"Y {low[1]:.3f}–{high[1]:.3f}  |  "
                f"岩面 {low[2]:.2f}–{high[2]:.2f}"
            )
            self.error_detail = ""
            if not preserve_multi_sheet_warn:
                self.needs_review = False
                self.review_reason = ""
            self.status = "数据检查通过。可点击「一键生成 DXF」。"
            return True
        except InputError as exc:
            msg = str(exc).strip()
            self.valid = False
            self.borehole_count = 0
            self.ranges = None
            self.error_detail = msg
            self.summary = msg.splitlines()[0] if msg else "请检查列选择和数据"
            self.needs_review = True
            self.review_reason = self.summary
            self.status = "请检查列选择和数据，确认无误后再生成。"
            return False

    def _load_table_locked(self, header_row, preserve_multi_sheet_warn: bool = False) -> bool:
        try:
            try:
                parsed_row = int(str(header_row).strip())
            except (ValueError, TypeError) as exc:
                raise InputError("表头行号须为 1–1000 之间的整数。") from exc
            self.header_row = parsed_row
            self.table = read_table(self.source_path, self.sheet, parsed_row)
            choices = [f"{i + 1}: {name}" for i, name in enumerate(self.table.headers)]
            inferred = infer_columns(self.table.headers)
            for key in ("id", "x", "y", "z"):
                self.column_choices[key] = ([AUTO_ID_OPTION] + choices) if key == "id" else list(choices)
                idx = inferred[key]
                self.columns[key] = choices[idx] if idx is not None else (AUTO_ID_OPTION if key == "id" else "")
            col_count = min(len(self.table.headers), 8)
            self.preview_headers = list(self.table.headers[:col_count])
            self.preview_rows = [
                ["" if v is None else str(v) for v in row[:col_count]]
                for row in self.table.rows[:5]
            ]
            return self._validate_columns_locked(preserve_multi_sheet_warn=preserve_multi_sheet_warn)
        except Exception as exc:
            self._set_read_error_locked(exc)
            return False

    def load_path(self, path: str | Path, display_name: str | None = None) -> None:
        with self.lock:
            if self.busy:
                raise InputError("正在生成中，请等待完成后再更换文件。")
            path_str = str(path)
            self.source_path = path_str
            self.display_name = display_name or Path(path_str).name
            self.last_report = None
            self.last_error = ""
            self.params_dirty = False
            self.needs_review = False
            self.review_reason = ""
            self.error_detail = ""
            self.sheet_headers = {}
            self.sheets = []
            self.sheet = ""
            self.header_row = 1
            self.table = None
            self.preview_headers = []
            self.preview_rows = []
            self.valid = False
            self.borehole_count = 0
            self.ranges = None
            for key in ("id", "x", "y", "z"):
                self.column_choices[key] = []
                self.columns[key] = ""

            try:
                names = sheet_names(path_str)
                if not names:
                    raise InputError("工作簿里没有可读取的工作表。")
                self.sheets = names
                for name in names:
                    row = find_header(path_str, name)
                    if row is not None:
                        self.sheet_headers[name] = row
                selected, header = next(iter(self.sheet_headers.items()), (names[0], 1))
                self.sheet = selected
                self.header_row = header
                ready = self._load_table_locked(header, preserve_multi_sheet_warn=len(self.sheet_headers) > 1)
                if len(self.sheet_headers) > 1:
                    self.needs_review = True
                    self.review_reason = "检测到多个钻孔工作表，请确认工作表与列对应后点击「一键生成 DXF」。"
                    self.review_seq += 1
                    self.status = self.review_reason
                elif ready and self.sheet_headers:
                    self.needs_review = False
                    self.review_reason = ""
                    self.status = "数据检查通过。确认留白与等高距后，点击「一键生成 DXF」。"
                elif not self.sheet_headers:
                    self.needs_review = True
                    self.review_reason = "未自动识别到钻孔表，请核对工作表、表头行和列对应。"
                    self.review_seq += 1
                    self.status = self.review_reason
                elif not ready:
                    self.needs_review = True
                    self.review_reason = self.summary or "请检查工作表、表头行和列对应。"
                    self.review_seq += 1
            except Exception as exc:
                self._set_read_error_locked(exc)
                self.review_seq += 1

    def save_upload(self, raw_filename: str, payload: bytes) -> None:
        clean_name = Path(raw_filename.replace("\\", "/")).name.strip()
        if not clean_name or Path(clean_name).suffix.lower() not in ALLOWED_EXTENSIONS:
            raise InputError("仅支持 .xlsx、.xlsm、.xls、.csv 文件。")
        with self.lock:
            if self.busy:
                raise InputError("正在生成中，请等待完成后再拖入新文件。")
            self._upload_seq += 1
            dest_dir = Path(self.temp_dir.name) / f"upload_{self._upload_seq}"
        dest_dir.mkdir(parents=True, exist_ok=True)
        dest_path = dest_dir / clean_name
        dest_path.write_bytes(payload)
        self.load_path(dest_path, display_name=clean_name)

    def select_sheet(self, sheet_name: str) -> None:
        with self.lock:
            if self.busy or not self.source_path:
                return
            if sheet_name not in self.sheets:
                raise InputError("所选工作表不存在。")
            self.sheet = sheet_name
            header = self.sheet_headers.get(sheet_name, 1)
            self._load_table_locked(header, preserve_multi_sheet_warn=False)

    def reload_table(self, header_row) -> None:
        with self.lock:
            if self.busy or not self.source_path:
                return
            self._load_table_locked(header_row, preserve_multi_sheet_warn=False)

    def validate_columns(self, columns: dict[str, str]) -> None:
        with self.lock:
            if self.busy or self.table is None:
                return
            for key in ("id", "x", "y", "z"):
                if key in columns and isinstance(columns[key], str):
                    self.columns[key] = columns[key]
            self._validate_columns_locked(preserve_multi_sheet_warn=False)

    def _apply_params_locked(self, padding_percent=None, interval=None) -> None:
        if padding_percent is not None:
            pad = int(padding_percent)
            if pad not in PADDING_OPTIONS:
                raise InputError("边界留白请选择 5%、10%、15% 或 20%。")
            self.padding_percent = pad
        if interval is not None:
            step = int(interval)
            if step not in SURFER_INTERVALS:
                raise InputError("等高距请选择 1 m 或 2 m。")
            self.interval = step

    def update_params(self, padding_percent=None, interval=None) -> None:
        with self.lock:
            if self.busy:
                raise InputError("正在生成中，暂时无法更改参数。")
            self._apply_params_locked(padding_percent=padding_percent, interval=interval)
            if self.last_report:
                self.params_dirty = (
                    self.padding_percent != self.last_report["padding_percent"]
                    or self.interval != self.last_report["interval"]
                )
            if self.table is not None and self.valid:
                action = "重新" if self.last_report else ""
                self.status = f"已选 {self.interval} m 等高距、{self.padding_percent}% 留白。点击「一键生成 DXF」{action}出图。"

    def set_output_dir(self, path: str) -> None:
        with self.lock:
            if self.busy:
                return
            if path.strip():
                self.output_dir = path.strip()

    def start_generate(self, padding_percent=None, interval=None) -> tuple[bool, str]:
        with self.lock:
            if self.busy:
                return False, "正在生成中，请稍候。"
            if not self.source_path or self.table is None:
                return False, "请先选择或拖入 Excel / CSV 钻孔表格。"
            try:
                self._apply_params_locked(padding_percent=padding_percent, interval=interval)
                parsed_cols = self._parsed_columns_locked()
                extract_points(self.table, parsed_cols)
                if not self.output_dir.strip():
                    raise InputError("请选择输出目录。")
                args = {
                    "source": self.source_path,
                    "output_root": self.output_dir.strip(),
                    "sheet": self.table.sheet,
                    "header_row": self.table.header_row,
                    "columns": parsed_cols,
                    "padding_percent": self.padding_percent,
                    "interval": self.interval,
                }
            except Exception as exc:
                msg = str(exc).strip() or "请检查输入参数。"
                self.last_error = msg
                return False, msg

            self.busy = True
            self.last_error = ""
            self.status = "正在准备计算岩面网格…"

        def on_progress(msg: str) -> None:
            with self.lock:
                self.status = msg

        def worker() -> None:
            try:
                if resolve_surfer_template() is not None:
                    report = generate_surfer(**args, progress=on_progress)
                else:
                    pts = extract_points(read_table(args["source"], args["sheet"], args["header_row"]), args["columns"])
                    bounds, _ = padded_bounds(pts.xyz, args["padding_percent"])
                    report = generate(
                        args["source"],
                        args["output_root"],
                        settings=Settings(interval=args["interval"], bounds=bounds),
                        sheet=args["sheet"],
                        header_row=args["header_row"],
                        columns=args["columns"],
                        progress=on_progress,
                    )
                    report["interval"] = args["interval"]
                    report["padding_percent"] = args["padding_percent"]
                with self.lock:
                    self.busy = False
                    self.last_report = report
                    self.params_dirty = False
                    self.preview_version += 1
                    self.last_error = ""
                    self.status = (
                        f"完成：{report['boreholes']} 个钻孔，"
                        f"{report['interval']} m 等高距，{report['padding_percent']}% 留白。"
                    )
            except Exception as exc:
                try:
                    (app_root() / "last_error.log").write_text(traceback.format_exc(), encoding="utf-8")
                except OSError:
                    pass
                with self.lock:
                    self.busy = False
                    self.last_error = str(exc).strip() or "生成失败，请检查输入数据或本机 Surfer 8 环境。"
                    self.status = "生成失败。请根据错误信息检查输入或参数。"

        threading.Thread(target=worker, daemon=True).start()
        return True, ""

    def open_result(self, target: str) -> None:
        if target not in ("output_dir", "preview"):
            raise InputError("无效的打开目标。")
        with self.lock:
            report = self.last_report
        if not report:
            raise InputError("尚未生成成果文件。")
        path = report[target]
        os.startfile(path)


class LifecycleTracker:
    """Track browser heartbeat and unload signals to shut down cleanly."""

    def __init__(self) -> None:
        self.lock = threading.Lock()
        now = time.monotonic()
        self.started_at = now
        self.connected = False
        self.last_ping_ts = now
        self.closing_since: float | None = None

    def mark_seen(self, clear_closing: bool = True) -> None:
        with self.lock:
            now = time.monotonic()
            self.connected = True
            self.last_ping_ts = now
            if clear_closing:
                self.closing_since = None

    def mark_state_polled(self) -> None:
        with self.lock:
            self.connected = True
            if self.closing_since is None:
                self.last_ping_ts = time.monotonic()

    def mark_closing(self) -> None:
        with self.lock:
            self.closing_since = time.monotonic()

    def should_shutdown(self, is_busy: bool) -> bool:
        if is_busy:
            return False
        now = time.monotonic()
        with self.lock:
            if self.closing_since is not None and (now - self.closing_since) > 2.0:
                return True
            if self.connected and (now - self.last_ping_ts) > 15.0:
                return True
            if not self.connected and (now - self.started_at) > 30.0:
                return True
            return False


class ReusableHTTPServer(socketserver.ThreadingMixIn, http.server.HTTPServer):
    daemon_threads = True
    allow_reuse_address = True


def make_handler(state: AppState, token: str, dialog_fn, lifecycle: LifecycleTracker):
    html_template = ui_html_path().read_text(encoding="utf-8")
    token_script = f"<script>window.__APP_TOKEN__ = {json.dumps(token)};</script></head>"
    if "</head>" not in html_template:
        raise RuntimeError("ui.html 缺少 </head> 标签。")
    rendered_html = html_template.replace("</head>", token_script, 1).encode("utf-8")

    class RequestHandler(http.server.BaseHTTPRequestHandler):
        def log_message(self, format: str, *args) -> None:
            return

        def _send_bytes(self, status_code: int, content_type: str, body: bytes) -> None:
            self.send_response(status_code)
            self.send_header("Content-Type", content_type)
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(body)

        def _send_json(self, status_code: int, payload: dict) -> None:
            body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
            self._send_bytes(status_code, "application/json; charset=utf-8", body)

        def _authorized(self, query: dict[str, list[str]]) -> bool:
            header_tok = self.headers.get("X-App-Token", "")
            if header_tok and secrets.compare_digest(header_tok, token):
                return True
            query_tok = (query.get("token") or [""])[0]
            if query_tok and secrets.compare_digest(query_tok, token):
                return True
            return False

        def _read_json_body(self) -> dict:
            length = int(self.headers.get("Content-Length") or "0")
            if length <= 0:
                return {}
            if length > 1024 * 1024:
                raise InputError("请求体过大。")
            raw = self.rfile.read(length)
            return json.loads(raw.decode("utf-8"))

        def do_GET(self) -> None:
            try:
                parsed = urllib.parse.urlparse(self.path)
                query = urllib.parse.parse_qs(parsed.query)

                if parsed.path == "/":
                    lifecycle.mark_seen(clear_closing=True)
                    self._send_bytes(200, "text/html; charset=utf-8", rendered_html)
                    return

                if parsed.path.startswith("/api/"):
                    if not self._authorized(query):
                        self._send_json(403, {"error": "Unauthorized"})
                        return

                    if parsed.path == "/api/state":
                        lifecycle.mark_state_polled()
                        self._send_json(200, state.snapshot())
                        return

                    if parsed.path == "/api/preview":
                        preview_path = state.preview_file_path()
                        if not preview_path:
                            self._send_json(404, {"error": "预览图不存在"})
                            return
                        self._send_bytes(200, "image/png", preview_path.read_bytes())
                        return

                self._send_json(404, {"error": "Not found"})
            except Exception as exc:
                self._send_json(500, {"error": str(exc)})

        def do_POST(self) -> None:
            try:
                parsed = urllib.parse.urlparse(self.path)
                query = urllib.parse.parse_qs(parsed.query)
                if not parsed.path.startswith("/api/"):
                    self._send_json(404, {"error": "Not found"})
                    return
                if not self._authorized(query):
                    self._send_json(403, {"error": "Unauthorized"})
                    return

                if parsed.path == "/api/ping":
                    lifecycle.mark_seen(clear_closing=True)
                    self._send_json(200, {"ok": True})
                    return

                if parsed.path == "/api/closing":
                    lifecycle.mark_closing()
                    self._send_json(200, {"ok": True})
                    return

                if parsed.path == "/api/pick-file":
                    if state.is_busy():
                        self._send_json(409, {"error": "正在生成中，请稍候。"})
                        return
                    chosen = dialog_fn("pick_file", None)
                    if chosen:
                        state.load_path(chosen)
                    self._send_json(200, {"cancelled": not chosen, "state": state.snapshot()})
                    return

                if parsed.path == "/api/upload":
                    length_raw = self.headers.get("Content-Length")
                    if not length_raw:
                        self._send_json(400, {"error": "缺少 Content-Length"})
                        return
                    length = int(length_raw)
                    if length <= 0 or length > MAX_UPLOAD_BYTES:
                        self._send_json(413, {"error": "文件过大或为空（上限 100 MB）。"})
                        return
                    raw_name = urllib.parse.unquote(self.headers.get("X-Filename", ""))
                    body = self.rfile.read(length)
                    state.save_upload(raw_name, body)
                    self._send_json(200, {"state": state.snapshot()})
                    return

                if parsed.path == "/api/pick-output":
                    if state.is_busy():
                        self._send_json(409, {"error": "正在生成中，请稍候。"})
                        return
                    chosen = dialog_fn("pick_dir", state.snapshot()["output_dir"])
                    if chosen:
                        state.set_output_dir(chosen)
                    self._send_json(200, {"cancelled": not chosen, "state": state.snapshot()})
                    return

                if parsed.path == "/api/select-sheet":
                    data = self._read_json_body()
                    state.select_sheet(str(data.get("sheet", "")))
                    self._send_json(200, {"state": state.snapshot()})
                    return

                if parsed.path == "/api/reload-table":
                    data = self._read_json_body()
                    state.reload_table(data.get("header_row", 1))
                    self._send_json(200, {"state": state.snapshot()})
                    return

                if parsed.path == "/api/validate":
                    data = self._read_json_body()
                    cols = data.get("columns")
                    if not isinstance(cols, dict):
                        raise InputError("列映射参数无效。")
                    state.validate_columns(cols)
                    self._send_json(200, {"state": state.snapshot()})
                    return

                if parsed.path == "/api/params":
                    data = self._read_json_body()
                    state.update_params(
                        padding_percent=data.get("padding_percent"),
                        interval=data.get("interval"),
                    )
                    self._send_json(200, {"state": state.snapshot()})
                    return

                if parsed.path == "/api/generate":
                    data = self._read_json_body()
                    ok, err = state.start_generate(
                        padding_percent=data.get("padding_percent"),
                        interval=data.get("interval"),
                    )
                    self._send_json(200, {"ok": ok, "error": err, "state": state.snapshot()})
                    return

                if parsed.path == "/api/open":
                    data = self._read_json_body()
                    state.open_result(str(data.get("target", "")))
                    self._send_json(200, {"ok": True})
                    return

                self._send_json(404, {"error": "Not found"})
            except InputError as exc:
                self._send_json(400, {"error": str(exc)})
            except Exception as exc:
                self._send_json(500, {"error": str(exc)})

    return RequestHandler


def create_server(state: AppState, token: str, dialog_fn, lifecycle: LifecycleTracker) -> ReusableHTTPServer:
    handler_cls = make_handler(state, token, dialog_fn, lifecycle)
    return ReusableHTTPServer(("127.0.0.1", 0), handler_cls)


def find_app_browser() -> str | None:
    candidates = [
        Path(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")) / "Microsoft" / "Edge" / "Application" / "msedge.exe",
        Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "Microsoft" / "Edge" / "Application" / "msedge.exe",
        Path(os.environ.get("LOCALAPPDATA", "")) / "Microsoft" / "Edge" / "Application" / "msedge.exe",
    ]
    for path in candidates:
        if str(path) and path.is_file():
            return str(path)
    which_edge = shutil.which("msedge")
    if which_edge:
        return which_edge

    chrome_candidates = [
        Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "Google" / "Chrome" / "Application" / "chrome.exe",
        Path(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")) / "Google" / "Chrome" / "Application" / "chrome.exe",
        Path(os.environ.get("LOCALAPPDATA", "")) / "Google" / "Chrome" / "Application" / "chrome.exe",
    ]
    for path in chrome_candidates:
        if str(path) and path.is_file():
            return str(path)
    return shutil.which("chrome")


def browser_profile_dir(fallback_dir: str) -> Path:
    local_app = os.environ.get("LOCALAPPDATA")
    if local_app:
        try:
            profile = Path(local_app) / "RockheadContour" / "edge_profile"
            profile.mkdir(parents=True, exist_ok=True)
            return profile
        except OSError:
            pass
    profile = Path(fallback_dir) / "edge_profile"
    profile.mkdir(parents=True, exist_ok=True)
    return profile


def launch_browser(url: str, fallback_dir: str) -> None:
    exe = find_app_browser()
    if exe:
        profile_dir = browser_profile_dir(fallback_dir)
        cmd = [
            exe,
            f"--app={url}",
            "--window-size=600,780",
            f"--user-data-dir={profile_dir}",
            "--no-first-run",
            "--no-default-browser-check",
            "--disable-extensions",
        ]
        subprocess.Popen(cmd)
    else:
        webbrowser.open(url)


def run_gui() -> None:
    enable_hidpi()
    root = tk.Tk()
    root.withdraw()

    state = AppState()
    token = secrets.token_urlsafe(24)
    lifecycle = LifecycleTracker()
    dialog_queue: queue.Queue = queue.Queue()
    dialog_lock = threading.Lock()

    def request_dialog(kind: str, initial_dir: str | None) -> str | None:
        if not dialog_lock.acquire(blocking=False):
            return None
        try:
            done = threading.Event()
            box: dict[str, str | None] = {}
            dialog_queue.put((kind, initial_dir, done, box))
            done.wait()
            return box.get("value")
        finally:
            dialog_lock.release()

    server = create_server(state, token, request_dialog, lifecycle)
    port = server.server_address[1]
    threading.Thread(target=server.serve_forever, daemon=True).start()

    url = f"http://127.0.0.1:{port}/"
    launch_browser(url, state.temp_dir.name)

    def poll_loop() -> None:
        try:
            while True:
                kind, initial_dir, done, box = dialog_queue.get_nowait()
                try:
                    try:
                        root.attributes("-topmost", True)
                    except tk.TclError:
                        pass
                    root.lift()
                    if kind == "pick_file":
                        box["value"] = filedialog.askopenfilename(
                            parent=root,
                            title="选择钻孔数据",
                            filetypes=[("Excel / CSV", "*.xlsx *.xlsm *.xls *.csv"), ("所有文件", "*.*")],
                        )
                    elif kind == "pick_dir":
                        opts = {"parent": root, "title": "选择输出目录"}
                        if initial_dir and Path(initial_dir).is_dir():
                            opts["initialdir"] = initial_dir
                        box["value"] = filedialog.askdirectory(**opts)
                finally:
                    try:
                        root.attributes("-topmost", False)
                    except tk.TclError:
                        pass
                    done.set()
        except queue.Empty:
            pass

        if lifecycle.should_shutdown(state.is_busy()):
            server.shutdown()
            server.server_close()
            state.cleanup()
            root.destroy()
            return

        root.after(50, poll_loop)

    root.after(50, poll_loop)
    try:
        root.mainloop()
    finally:
        try:
            server.shutdown()
            server.server_close()
        except Exception:
            pass
        state.cleanup()


def run_self_check() -> None:
    html_file = ui_html_path()
    if not html_file.is_file():
        raise FileNotFoundError(f"Missing UI template: {html_file}")
    html_file.read_text(encoding="utf-8")

    root = tk.Tk()
    root.withdraw()
    root.update()
    root.destroy()

    state = AppState()
    token = secrets.token_urlsafe(24)
    lifecycle = LifecycleTracker()
    server = create_server(state, token, lambda _k, _d: None, lifecycle)
    port = server.server_address[1]
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()
    try:
        with urllib.request.urlopen(f"http://127.0.0.1:{port}/", timeout=5) as resp:
            assert resp.status == 200
            html = resp.read().decode("utf-8")
            assert "window.__APP_TOKEN__" in html
        req = urllib.request.Request(
            f"http://127.0.0.1:{port}/api/state",
            headers={"X-App-Token": token},
        )
        with urllib.request.urlopen(req, timeout=5) as resp:
            assert resp.status == 200
            payload = json.loads(resp.read().decode("utf-8"))
            assert payload["version"] == VERSION
    finally:
        server.shutdown()
        server.server_close()
        thread.join(timeout=2)
        state.cleanup()


if __name__ == "__main__":
    if "--cli" in sys.argv:
        sys.argv.remove("--cli")
        from rockhead import cli

        cli()
    elif "--self-check" in sys.argv:
        run_self_check()
    else:
        run_gui()
