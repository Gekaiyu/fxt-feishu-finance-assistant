#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
监控 submissions/ 目录，检测新提交 → 写入飞书 → 发消息通知
"""
import sys, os, json, time, shutil, requests
from pathlib import Path
from urllib.parse import quote

SKILL_ROOT = Path(__file__).parent
sys.path.insert(0, str(SKILL_ROOT / "invoice"))
sys.path.insert(0, str(SKILL_ROOT / "shared"))

from write_to_bitable import write_records, create_api_client
from generate_word import generate_word

SUBMISSIONS_DIR = SKILL_ROOT / "submissions"
PROCESSED_LOG = SKILL_ROOT / "submissions" / ".processed"
DOWNLOADS_DIR = SKILL_ROOT / "downloads"
WEBHOOK = "{你的飞书机器人Webhook地址}"
BASE_URL = "{你的公网服务器地址}"


def load_processed():
    if PROCESSED_LOG.exists():
        return set(PROCESSED_LOG.read_text().splitlines())
    return set()


def save_processed(processed):
    PROCESSED_LOG.write_text("\n".join(sorted(processed)))


def notify(msg: str):
    try:
        requests.post(WEBHOOK, json={"msg_type": "text", "content": {"text": msg}}, timeout=10)
    except Exception as e:
        print(f"通知发送失败: {e}")


def handle(file: Path, api):
    data = json.loads(file.read_text(encoding="utf-8"))
    ok, msg, result = write_records(api, data)

    company = data.get("company_name", "未知客户")
    amount = data.get("invoice_amount", "")
    applicant = data.get("applicant", "")
    product = data.get("product_type", "")

    word_url = ""
    try:
        w_ok, w_msg, w_path = generate_word(data)
        if w_ok:
            DOWNLOADS_DIR.mkdir(exist_ok=True)
            dest = DOWNLOADS_DIR / Path(w_path).name
            shutil.copy2(w_path, dest)
            word_url = f"{BASE_URL}/download/{quote(dest.name)}"
            print(f"[WORD] {company} 下载链接: {word_url}")
        else:
            print(f"[WORD] {company} Word生成失败: {w_msg}")
    except Exception as e:
        print(f"[WORD] {company} Word生成异常: {e}")

    if ok:
        rows = result.get("row_numbers", [])
        row_str = f"第 {rows[0]}~{rows[-1]} 行" if len(rows) > 1 else f"第 {rows[0]} 行" if rows else ""
        word_info = f"\nWord下载：{word_url}" if word_url else ""
        notify(
            f"【新开票申请】\n"
            f"客户：{company}\n"
            f"金额：{amount} 元\n"
            f"产品：{product}\n"
            f"申请人：{applicant}\n"
            f"已写入飞书 {row_str}{word_info}"
        )
        print(f"[OK] {company} 写入成功 {row_str}")
    else:
        notify(f"【开票申请写入失败】\n客户：{company}\n错误：{msg}")
        print(f"[ERR] {company} 写入失败: {msg}")


if __name__ == "__main__":
    PID_FILE = SKILL_ROOT / "submissions" / ".monitor.pid"
    # 防止重复启动
    if PID_FILE.exists():
        old_pid = PID_FILE.read_text().strip()
        try:
            import os, signal
            os.kill(int(old_pid), 0)
            print(f"监控已在运行 (PID {old_pid})，退出")
            sys.exit(0)
        except (ProcessLookupError, ValueError):
            pass
    PID_FILE.write_text(str(os.getpid()))

    SUBMISSIONS_DIR.mkdir(exist_ok=True)
    api = create_api_client()
    if not api:
        print("飞书 API 初始化失败，请检查 .env 配置")
        PID_FILE.unlink(missing_ok=True)
        sys.exit(1)

    processed = load_processed()
    print(f"监控启动 (PID {os.getpid()})，监听目录: {SUBMISSIONS_DIR}")

    try:
        while True:
            files = sorted(SUBMISSIONS_DIR.glob("submission_*.json"), key=lambda f: f.name)
            for f in files:
                if f.name not in processed:
                    print(f"检测到新提交: {f.name}")
                    try:
                        handle(f, api)
                    except Exception as e:
                        print(f"处理失败: {e}")
                    processed.add(f.name)
                    save_processed(processed)
            time.sleep(10)
    finally:
        PID_FILE.unlink(missing_ok=True)
