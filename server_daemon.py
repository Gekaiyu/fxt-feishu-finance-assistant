#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
公网部署专用启动脚本。
持续运行，每次表单提交保存到 submissions/ 目录，不关闭服务器。
"""
import sys, os, json, yaml, subprocess
from pathlib import Path

SKILL_ROOT = Path(__file__).parent
sys.path.insert(0, str(SKILL_ROOT / "invoice"))
sys.path.insert(0, str(SKILL_ROOT / "shared"))

from http.server import HTTPServer
from socketserver import ThreadingMixIn
from form_server import _FormHandler, _ResultHolder

class ThreadedHTTPServer(ThreadingMixIn, HTTPServer):
    pass

SUBMISSIONS_DIR = SKILL_ROOT / "submissions"
SUBMISSIONS_DIR.mkdir(exist_ok=True)

DOWNLOADS_DIR = SKILL_ROOT / "downloads"
DOWNLOADS_DIR.mkdir(exist_ok=True)

PORT = int(os.environ.get("FORM_PORT", 8888))


def _load_html():
    config_path = SKILL_ROOT / "config" / "config.yaml"
    with open(config_path, "r", encoding="utf-8") as f:
        config = yaml.safe_load(f)
    form_config = {
        "business_types": config.get("business_types", {}).get("options", []),
        "business_fields": config.get("business_fields", {}),
        "common_fields": config.get("common_fields", {}),
        "form_password": config.get("form_password", ""),
    }
    template_path = SKILL_ROOT / "invoice" / "form_template.html"
    html = template_path.read_text(encoding="utf-8")
    config_json = json.dumps(form_config, ensure_ascii=False)
    return html.replace("/*__FORM_CONFIG__*/", f"const FORM_CONFIG = {config_json};")


if __name__ == "__main__":
    # 启动监控脚本
    monitor_script = SKILL_ROOT / "submission_monitor.py"
    if monitor_script.exists():
        subprocess.Popen([sys.executable, "-u", str(monitor_script)],
                        stdout=open("/tmp/fxt-monitor.log", "a"),
                        stderr=subprocess.STDOUT)
        print("监控脚本已启动")

    html = _load_html()
    server = ThreadedHTTPServer(("0.0.0.0", PORT), _FormHandler)
    server.html_content = html
    server.result_holder = _ResultHolder()
    server.daemon_mode = True
    server.submissions_dir = str(SUBMISSIONS_DIR)
    server.downloads_dir = str(DOWNLOADS_DIR)

    print(f"表单服务器已启动，端口 {PORT}")
    print(f"提交数据保存至: {SUBMISSIONS_DIR}")
    print(f"访问地址: http://0.0.0.0:{PORT}/form")
    print("按 Ctrl+C 停止\n")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n服务器已停止")
