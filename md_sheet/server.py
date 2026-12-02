"""ローカル HTTP サーバー (127.0.0.1 専用).

`python -m md_sheet` で起動すると、ブラウザを開き、
フォルダ指定 → PDF 解析 → 結果プレビュー → Excel 出力 をローカル完結で行う。
"""

from __future__ import annotations

import json
import mimetypes
import os
import subprocess
import sys
import time
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import unquote, urlparse

from .excel import write_xlsx
from .parser import parse_folder

ROOT = Path(__file__).resolve().parent.parent
WEB = ROOT / "web"
DEFAULT_PORT = 8765


def _open_folder_dialog(start: str | None = None) -> str:
    """tkinter でフォルダ選択ダイアログを開く."""
    import tkinter
    from tkinter import filedialog

    root = tkinter.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    path = filedialog.askdirectory(initialdir=start or os.path.expanduser("~"))
    root.destroy()
    return path or ""


class Handler(BaseHTTPRequestHandler):
    server_version = "md-sheet"

    # ---------- ユーティリティ ----------
    def _send(self, code: int, body: bytes, ctype: str) -> None:
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def _json(self, obj, code: int = 200) -> None:
        self._send(code, json.dumps(obj, ensure_ascii=False).encode("utf-8"),
                   "application/json; charset=utf-8")

    def _read_body(self) -> dict:
        n = int(self.headers.get("Content-Length") or 0)
        if not n:
            return {}
        try:
            return json.loads(self.rfile.read(n).decode("utf-8"))
        except json.JSONDecodeError:
            return {}

    def log_message(self, fmt: str, *args) -> None:  # コンソール静默
        pass

    # ---------- ルーティング ----------
    def do_GET(self) -> None:
        path = urlparse(self.path).path
        if path in ("/", "/index.html"):
            self._serve_static("index.html")
        elif path.startswith("/static/"):
            self._serve_static("static/" + unquote(path[len("/static/"):]))
        elif path == "/api/ping":
            self._json({"ok": True})
        else:
            self._json({"error": "not found"}, 404)

    def do_POST(self) -> None:
        path = urlparse(self.path).path
        body = self._read_body()
        try:
            if path == "/api/pick":
                self._api_pick(body)
            elif path == "/api/scan":
                self._api_scan(body)
            elif path == "/api/export":
                self._api_export(body)
            else:
                self._json({"error": "not found"}, 404)
        except Exception as exc:  # noqa: BLE001
            self._json({"error": f"{type(exc).__name__}: {exc}"}, 500)

    # ---------- API ----------
    def _api_pick(self, body: dict) -> None:
        try:
            folder = _open_folder_dialog(body.get("folder"))
        except Exception as exc:  # noqa: BLE001
            self._json({"error": f"フォルダ選択が使えません: {exc}"}, 500)
            return
        self._json({"folder": folder})

    def _api_scan(self, body: dict) -> None:
        folder = Path(body.get("folder") or "")
        if not folder.is_dir():
            self._json({"error": f"フォルダが見つかりません: {folder}"}, 400)
            return
        result = parse_folder(folder)
        self._json({
            "folder": str(folder),
            **result.to_dict(),
            "pdf_count": sum(1 for _ in folder.rglob("*.pdf")),
        })

    def _api_export(self, body: dict) -> None:
        folder = Path(body.get("folder") or "")
        if not folder.is_dir():
            self._json({"error": f"フォルダが見つかりません: {folder}"}, 400)
            return
        result = parse_folder(folder)
        if not result.rows:
            self._json({"error": "行を解析できませんでした"}, 400)
            return
        name = body.get("name") or f"健康診断結果_{time.strftime('%Y%m%d_%H%M%S')}.xlsx"
        out = folder / name
        write_xlsx(result.rows, out)
        self._json({
            "path": str(out),
            "rows": len(result.rows),
            "files": [f.path for f in result.files if f.people],
        })

    # ---------- 静的ファイル ----------
    def _serve_static(self, rel: str) -> None:
        target = (WEB / rel).resolve()
        if not target.is_file() or WEB not in target.parents:
            self._json({"error": "not found"}, 404)
            return
        ctype = mimetypes.guess_type(str(target))[0] or "application/octet-stream"
        if ctype.startswith("text/"):
            ctype += "; charset=utf-8"
        self._send(200, target.read_bytes(), ctype)


def _find_free_port(preferred: int) -> int:
    import socket

    for port in range(preferred, preferred + 20):
        with socket.socket() as s:
            s.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            try:
                s.bind(("127.0.0.1", port))
            except OSError:
                continue
            return port
    raise RuntimeError("利用可能なポートが見つかりません")


def main(argv: list[str] | None = None) -> int:
    argv = argv or sys.argv[1:]
    port = int(os.environ.get("MD_SHEET_PORT") or (argv[0] if argv else DEFAULT_PORT))
    port = _find_free_port(port)
    url = f"http://127.0.0.1:{port}/"

    httpd = ThreadingHTTPServer(("127.0.0.1", port), Handler)
    print(f"md-sheet: {url}")
    print("終了するには Ctrl+C")

    if not os.environ.get("MD_SHEET_NO_BROWSER"):
        try:
            webbrowser.open(url)
        except Exception:  # noqa: BLE001
            subprocess.Popen(["cmd", "/c", "start", "", url], shell=False)

    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\n停止します")
    finally:
        httpd.server_close()
    return 0
