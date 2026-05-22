# -*- coding: utf-8 -*-
"""
表单录入编排器。

加载配置 → 渲染 HTML → 启动本地服务器 → 等待用户提交 → 返回数据 dict。
返回的 dict 格式与 InvoiceRequestCollector.data 完全一致。
"""

import json
import sys
import yaml
from pathlib import Path

SCRIPT_DIR = Path(__file__).parent
sys.path.insert(0, str(SCRIPT_DIR))

from form_server import start_form_server


def start_form_and_wait(timeout: int = None) -> dict:
    config_path = SCRIPT_DIR.parent / "config" / "config.yaml"
    with open(config_path, "r", encoding="utf-8") as f:
        config = yaml.safe_load(f)

    form_config = {
        "business_types": config.get("business_types", {}).get("options", []),
        "business_fields": config.get("business_fields", {}),
        "common_fields": config.get("common_fields", {}),
    }

    template_path = SCRIPT_DIR / "form_template.html"
    with open(template_path, "r", encoding="utf-8") as f:
        html = f.read()

    config_json = json.dumps(form_config, ensure_ascii=False)
    html = html.replace("/*__FORM_CONFIG__*/", f"const FORM_CONFIG = {config_json};")

    return start_form_server(html, timeout=timeout)
