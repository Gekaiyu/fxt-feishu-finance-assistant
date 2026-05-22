# -*- coding: utf-8 -*-
"""
本地临时 HTTP 服务器，用于托管开票申请表单网页。
"""

import json
import os
import threading
from http.server import HTTPServer, BaseHTTPRequestHandler
from pathlib import Path
from urllib.parse import unquote, quote
import webbrowser


class _ResultHolder:
    def __init__(self):
        self.data = None
        self.event = threading.Event()


class _FormHandler(BaseHTTPRequestHandler):
    def do_GET(self):
        if self.path in ("/", "/form"):
            body = self.server.html_content.encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
        elif self.path.startswith("/download/"):
            self._serve_download()
        else:
            self.send_error(404)

    def _serve_download(self):
        filename = unquote(self.path[len("/download/"):])
        if ".." in filename or "/" in filename:
            self.send_error(403)
            return
        downloads_dir = getattr(self.server, "downloads_dir", None)
        if not downloads_dir:
            self.send_error(404)
            return
        file_path = Path(downloads_dir) / filename
        if not file_path.exists():
            self.send_error(404, f"文件不存在: {filename}")
            return
        data = file_path.read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.wordprocessingml.document")
        encoded_filename = quote(filename)
        self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{encoded_filename}")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_POST(self):
        if self.path == "/submit":
            length = int(self.headers.get("Content-Length", 0))
            data = json.loads(self.rfile.read(length).decode("utf-8"))

            import time
            if getattr(self.server, "daemon_mode", False):
                ts = int(time.time())
                out_dir = self.server.submissions_dir
                out_path = f"{out_dir}/submission_{ts}.json"
                with open(out_path, "w", encoding="utf-8") as f:
                    json.dump(data, f, ensure_ascii=False, indent=2)
                print(f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] 新提交已保存: {out_path}", flush=True)
            else:
                self.server.result_holder.data = data
                self.server.result_holder.event.set()
                with open("/tmp/form_submitted.json", "w", encoding="utf-8") as f:
                    json.dump(data, f, ensure_ascii=False)
                print(f"表单已提交，数据已保存", flush=True)

            resp = json.dumps({"status": "ok"}).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(resp)))
            self.end_headers()
            self.wfile.write(resp)
        else:
            self.send_error(404)

    def log_message(self, format, *args):
        pass


def start_form_server(html_content: str, timeout: int = 600, port: int = 8888) -> dict:
    """
    启动本地表单服务器，打开浏览器，等待用户提交。
    返回用户提交的表单数据 dict，超时返回 None。

    参数：
        html_content: HTML表单内容
        timeout: 超时时间（秒），默认 None 表示无限等待直到用户提交
        port: 服务器端口（默认8888）
    """
    holder = _ResultHolder()
    server = HTTPServer(("0.0.0.0", port), _FormHandler)
    server.html_content = html_content
    server.result_holder = holder

    port = server.server_address[1]
    # 获取本机内网IP，方便发给业务员
    import socket
    try:
        local_ip = socket.gethostbyname(socket.gethostname())
    except:
        local_ip = "127.0.0.1"
    local_url = f"http://127.0.0.1:{port}/form"
    lan_url = f"http://{local_ip}:{port}/form"
    public_url = "{你的公网表单地址}"

    threading.Thread(target=server.serve_forever, daemon=True).start()

    print(f"\n本机访问：{local_url}", flush=True)
    print(f"内网访问（发给业务员）：{lan_url}\n", flush=True)
    print(f"公网访问（发给业务员）：{public_url}\n", flush=True)
    webbrowser.open(local_url)

    # timeout=None 表示无限等待，直到用户提交
    if timeout is not None:
        got = holder.event.wait(timeout=timeout)
    else:
        holder.event.wait()  # 无限等待
        got = True
    server.shutdown()
    return holder.data if got else None
