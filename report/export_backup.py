# -*- coding: utf-8 -*-
"""
数据备份脚本 — 下载飞书开票表+收款表到本地Excel

从飞书多维表格动态获取字段列表和全部记录，
导出为1个Excel文件（2个sheet：开票明细 + 收款明细），
不做业务转换，保留飞书原始数据。
"""

from __future__ import annotations

import sys
from datetime import date, datetime
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

sys.stdout.reconfigure(encoding="utf-8")

# 导入共享模块
SCRIPT_DIR = Path(__file__).parent
SHARED_DIR = SCRIPT_DIR.parent / "shared"

sys.path.insert(0, str(SHARED_DIR))
from feishu_api import FeishuAPI, get_field_mapping, get_report_config

# ============== 飞书字段值解析 ==============

def parse_field_value(value: Any) -> Any:
    """
    解析飞书字段值为可写入Excel的格式

    - None → 空字符串
    - 毫秒时间戳（int/float > 1e12）→ 日期字符串 YYYY-MM-DD HH:MM:SS
    - 列表（单选/多选/人员等）→ 逗号拼接文本
    - dict → 提取 text 字段
    - 其他 → 原样返回
    """
    if value is None:
        return ""

    # 列表类型：单选/多选/人员/关联等
    if isinstance(value, list):
        texts = []
        for item in value:
            if isinstance(item, dict):
                # 单选/多选: {"text": "xxx"} 或 人员: {"name": "xxx"}
                text = item.get("text") or item.get("name") or item.get("en_name") or ""
                if text:
                    texts.append(str(text))
                else:
                    texts.append(str(item))
            else:
                texts.append(str(item))
        return ", ".join(texts) if texts else ""

    # dict 类型（如链接等）
    if isinstance(value, dict):
        # 链接: {"link": "xxx", "text": "xxx"}
        if "text" in value:
            return value["text"]
        if "link" in value:
            return value["link"]
        return str(value)

    # 毫秒时间戳 → 日期字符串
    if isinstance(value, (int, float)) and value > 1e12:
        try:
            dt = datetime.fromtimestamp(value / 1000)
            return dt.strftime("%Y-%m-%d %H:%M:%S")
        except (OSError, ValueError, OverflowError):
            return value

    return value


# ============== Excel 样式 ==============

THIN_SIDE = Side(style="thin", color="000000")
THIN_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
HEADER_FONT = Font(bold=True, size=10, color="FFFFFF")
HEADER_FILL = PatternFill("solid", fgColor="4472C4")
HEADER_ALIGNMENT = Alignment(horizontal="center", vertical="center", wrap_text=True)


# ============== 核心导出函数 ==============

def export_backup(output_dir: str = None) -> dict:
    """
    从飞书下载开票明细表和收款明细表，导出为本地Excel。

    参数:
        output_dir: 输出目录，默认使用 REPORT_OUTPUT_DIR

    返回:
        {
            "file_path": "导出文件的完整路径",
            "invoice_count": 开票记录数,
            "receipt_count": 收款记录数,
        }
    """
    # 1. 加载配置
    mapping_cfg = get_field_mapping()
    app_token = mapping_cfg.get("feishu", {}).get("app_token", "")
    report_cfg = get_report_config()

    if not output_dir:
        output_dir = report_cfg.get("output_dir", str(SCRIPT_DIR.parent / "output"))

    output_path = Path(output_dir) / f"数据备份_{date.today().isoformat()}.xlsx"
    output_path.parent.mkdir(parents=True, exist_ok=True)

    # 2. 初始化 API
    api = FeishuAPI()

    # 要备份的表
    tables = [
        {
            "name": "开票明细",
            "table_id": mapping_cfg.get("invoice", {}).get("table_id", ""),
        },
        {
            "name": "收款明细",
            "table_id": mapping_cfg.get("receipt", {}).get("table_id", ""),
        },
    ]

    # 3. 创建 Excel
    wb = Workbook()
    # 删除默认 sheet
    wb.remove(wb.active)

    result = {"file_path": str(output_path)}

    for table_info in tables:
        table_name = table_info["name"]
        table_id = table_info["table_id"]

        if not table_id:
            print(f"  跳过 {table_name}：未配置 table_id")
            continue

        print(f"  正在获取 {table_name} 字段列表...")
        fields = api.bitable_get_fields(app_token, table_id)
        # 按 field_id 排序保持稳定顺序，过滤掉系统字段
        field_names = [f["field_name"] for f in fields]
        print(f"    字段数: {len(field_names)}")

        print(f"  正在获取 {table_name} 全部记录...")
        records = api.bitable_list_records(app_token, table_id)
        print(f"    记录数: {len(records)}")

        # 创建 sheet
        ws = wb.create_sheet(title=table_name)

        # 写表头
        for col_idx, name in enumerate(field_names, 1):
            cell = ws.cell(1, col_idx, name)
            cell.font = HEADER_FONT
            cell.fill = HEADER_FILL
            cell.alignment = HEADER_ALIGNMENT
            cell.border = THIN_BORDER

        # 写数据行
        for row_idx, record in enumerate(records, 2):
            record_fields = record.get("fields", {})
            for col_idx, field_name in enumerate(field_names, 1):
                raw_value = record_fields.get(field_name)
                cell_value = parse_field_value(raw_value)
                cell = ws.cell(row_idx, col_idx, cell_value)
                cell.border = THIN_BORDER

        # 自动调整列宽（基于表头长度，最小12最大40）
        for col_idx, name in enumerate(field_names, 1):
            width = max(12, min(40, len(name) * 2 + 4))
            ws.column_dimensions[ws.cell(1, col_idx).column_letter].width = width

        # 冻结首行
        ws.freeze_panes = "A2"

        # 记录统计
        count_key = "invoice_count" if "开票" in table_name else "receipt_count"
        result[count_key] = len(records)

    # 4. 保存
    wb.save(output_path)
    print(f"\n备份完成! 文件已保存: {output_path}")

    return result


# ============== 命令行入口 ==============

if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="飞书数据备份 — 下载开票表+收款表到本地Excel")
    parser.add_argument("--output-dir", type=str, default=None, help="输出目录，默认使用 REPORT_OUTPUT_DIR")
    args = parser.parse_args()

    print("=" * 50)
    print("飞书数据备份")
    print("=" * 50)
    print()

    try:
        result = export_backup(output_dir=args.output_dir)
        print()
        print(f"开票记录: {result.get('invoice_count', 0)} 条")
        print(f"收款记录: {result.get('receipt_count', 0)} 条")
        print(f"文件路径: {result['file_path']}")
    except Exception as e:
        print(f"\n备份失败: {e}")
        sys.exit(1)
