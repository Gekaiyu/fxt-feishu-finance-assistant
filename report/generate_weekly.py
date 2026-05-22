# -*- coding: utf-8 -*-
"""
飞书版周报生成脚本

从飞书多维表格读取数据，生成房讯通周报
"""

from __future__ import annotations

import argparse
import sys
import yaml
from collections import defaultdict
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

sys.stdout.reconfigure(encoding='utf-8')

# 导入共享模块
SCRIPT_DIR = Path(__file__).parent
SHARED_DIR = SCRIPT_DIR.parent / "shared"
CONFIG_DIR = SCRIPT_DIR.parent / "config"

sys.path.insert(0, str(SHARED_DIR))
from feishu_api import FeishuAPI, get_field_mapping, get_report_config


# ============== Excel样式定义 ==============

THIN_SIDE = Side(style="thin", color="D9D9D9")
HEADER_FILL = PatternFill("solid", fgColor="D9EAF7")
SECTION_FILL = PatternFill("solid", fgColor="F3F6FA")
SUBTITLE_FILL = PatternFill("solid", fgColor="F7F7F7")


# ============== 飞书字段解析函数 ==============

def parse_feishu_field(value: Any) -> str | float:
    """解析飞书字段值"""
    if value is None:
        return ""
    if isinstance(value, list) and len(value) > 0:
        texts = []
        for item in value:
            if isinstance(item, dict) and 'text' in item:
                text = item['text']
                if text:
                    texts.append(text)
        if texts:
            return ', '.join(texts)
        return ""
    if isinstance(value, (int, float)):
        return value
    return str(value) if value else ""


def parse_feishu_number(value: Any) -> float:
    """解析飞书数值字段"""
    result = parse_feishu_field(value)
    if isinstance(result, (int, float)):
        return float(result)
    if isinstance(result, str):
        result = result.replace(",", "").strip()
        if not result:
            return 0.0
        try:
            return float(result)
        except ValueError:
            return 0.0
    return 0.0


def parse_feishu_date(year_val: Any, month_val: Any, day_val: Any, fallback: Any = None) -> date | None:
    """解析飞书日期字段，支持毫秒时间戳和字符串格式"""
    try:
        # 先尝试处理fallback（可能是DateTime字段的毫秒时间戳）
        if fallback:
            fallback_val = parse_feishu_field(fallback)

            # 检查是否是毫秒时间戳（DateTime字段）
            if isinstance(fallback_val, (int, float)) and fallback_val > 1000000000000:
                # 毫秒时间戳，转换为日期
                return datetime.fromtimestamp(fallback_val / 1000).date()

            # 字符串格式日期
            fallback_str = str(fallback_val) if fallback_val else ""
            if fallback_str:
                for fmt in ["%Y-%m-%d", "%Y/%m/%d", "%Y年%m月%d日"]:
                    try:
                        return datetime.strptime(fallback_str, fmt).date()
                    except ValueError:
                        continue

        # 使用年月日字段
        year = int(parse_feishu_field(year_val) or 0)
        month = int(parse_feishu_field(month_val) or 0)
        day = int(parse_feishu_field(day_val) or 0)

        if year > 0 and month > 0 and day > 0:
            return date(year, month, day)

    except (ValueError, TypeError):
        pass
    return None


def normalize_text(value: Any) -> str:
    """规范化文本"""
    text = parse_feishu_field(value)
    if isinstance(text, str):
        text = text.replace("\u3000", " ").replace("\n", " ").strip()
    if text in {"", "None", "nan", "NaN", "0", "(空白)", "（空白）", "[]"}:
        return ""
    return str(text)


def to_wan(value: float, divisor: float) -> float:
    """转换为万元"""
    return round(value / divisor, 2)


# ============== 报表上下文 ==============

@dataclass(frozen=True)
class ReportContext:
    report_year: int
    report_month: int
    week_start: date
    week_end: date
    unit_divisor: float
    unit_name: str
    app_token: str
    api: FeishuAPI


# ============== 数据加载函数 ==============

def load_yaml(path: Path) -> dict[str, Any]:
    with path.open("r", encoding="utf-8") as handle:
        return yaml.safe_load(handle) or {}


def build_assumption_map(api: FeishuAPI, app_token: str, mapping_cfg: dict[str, Any]) -> dict[str, dict[str, str]]:
    """从飞书假设表构建产品类型映射"""
    table_id = mapping_cfg["assumption"]["table_id"]
    fields_cfg = mapping_cfg["assumption"]["fields"]

    records = api.bitable_list_records(app_token, table_id)
    product_map: dict[str, dict[str, str]] = {}

    for record in records:
        fields = record.get("fields", {})
        product = normalize_text(fields.get(fields_cfg["product_type"]))
        if not product:
            continue
        product_map[product] = {
            "business_type": normalize_text(fields.get(fields_cfg["business_type"])),
            "main_business": normalize_text(fields.get(fields_cfg["main_business"])),
        }

    return product_map


def build_invoice_records(
    api: FeishuAPI,
    app_token: str,
    mapping_cfg: dict[str, Any],
    assumption_map: dict[str, dict[str, str]],
) -> list[dict[str, Any]]:
    """从飞书开票明细表构建记录列表"""
    table_id = mapping_cfg["invoice_report"]["table_id"]
    fields_cfg = mapping_cfg["invoice_report"]["fields"]

    records = api.bitable_list_records(app_token, table_id)
    result: list[dict[str, Any]] = []
    row_index = 2

    for record in records:
        fields = record.get("fields", {})
        product_type = normalize_text(fields.get(fields_cfg["product_type"]))
        assumption = assumption_map.get(product_type, {})

        business_type = normalize_text(fields.get(fields_cfg["business_type"])) or assumption.get("business_type", "")
        main_business = normalize_text(fields.get(fields_cfg["main_business"])) or assumption.get("main_business", "")
        amount = parse_feishu_number(fields.get(fields_cfg["amount"]))
        unpaid_amount = parse_feishu_number(fields.get(fields_cfg["unpaid_amount"]))

        # 只统计有开票日期的记录（实际已开票）
        invoice_date_val = fields.get(fields_cfg.get("date", ""))
        if invoice_date_val:
            # 开票日期字段存在，解析它
            parsed_val = parse_feishu_field(invoice_date_val)
            # 检查是否是毫秒时间戳（DateTime字段）
            if isinstance(parsed_val, (int, float)) and parsed_val > 1000000000000:
                record_date = datetime.fromtimestamp(parsed_val / 1000).date()
            else:
                # 字符串格式日期
                record_date = parse_feishu_date(None, None, None, fallback=invoice_date_val)
        else:
            # 没有开票日期，表示未开票，跳过统计
            record_date = None

        if not product_type and not business_type and not main_business and not amount:
            row_index += 1
            continue

        result.append({
            "source": "invoice",
            "row_index": row_index,
            "sequence": normalize_text(fields.get(fields_cfg["sequence"])),
            "customer_name": normalize_text(fields.get(fields_cfg["customer_name"])),
            "company": normalize_text(fields.get(fields_cfg["company"])),
            "business_type": business_type,
            "main_business": main_business,
            "product_type": product_type,
            "date": record_date,
            "invoice_date": record_date,
            "amount": amount,
            "unpaid_amount": unpaid_amount,
        })
        row_index += 1

    return result


def build_receipt_records(
    api: FeishuAPI,
    app_token: str,
    mapping_cfg: dict[str, Any],
    assumption_map: dict[str, dict[str, str]],
    invoice_lookup: dict[str, dict[str, Any]],
) -> list[dict[str, Any]]:
    """从飞书收款明细表构建记录列表"""
    table_id = mapping_cfg["receipt"]["table_id"]
    fields_cfg = mapping_cfg["receipt"]["fields"]

    records = api.bitable_list_records(app_token, table_id)
    result: list[dict[str, Any]] = []
    row_index = 2

    for record in records:
        fields = record.get("fields", {})
        sequence = normalize_text(fields.get(fields_cfg["sequence"]))
        linked_invoice = invoice_lookup.get(sequence, {})

        product_type = normalize_text(fields.get(fields_cfg["product_type"])) or linked_invoice.get("product_type", "")
        assumption = assumption_map.get(product_type, {})

        business_type = (
            normalize_text(fields.get(fields_cfg["business_type"]))
            or linked_invoice.get("business_type", "")
            or assumption.get("business_type", "")
        )
        main_business = (
            normalize_text(fields.get(fields_cfg["main_business"]))
            or linked_invoice.get("main_business", "")
            or assumption.get("main_business", "")
        )
        amount = parse_feishu_number(fields.get(fields_cfg["amount"]))

        company = (
            normalize_text(fields.get(fields_cfg["company"]))
            or normalize_text(fields.get(fields_cfg.get("fallback_company", "")))
            or linked_invoice.get("company", "")
        )

        # 构建收款日期：优先用 年/月/日 字段，回退到 开票日期
        year_val = parse_feishu_number(fields.get(fields_cfg.get("year", "")))
        month_val = parse_feishu_number(fields.get(fields_cfg.get("month", "")))
        day_val = parse_feishu_number(fields.get(fields_cfg.get("day", "")))
        if year_val and month_val and day_val:
            try:
                record_date = date(int(year_val), int(month_val), int(day_val))
            except (ValueError, TypeError):
                record_date = None
        else:
            receipt_date_val = fields.get(fields_cfg.get("date", ""))
            if receipt_date_val:
                parsed_val = parse_feishu_field(receipt_date_val)
                if isinstance(parsed_val, (int, float)) and parsed_val > 1000000000000:
                    record_date = datetime.fromtimestamp(parsed_val / 1000).date()
                else:
                    record_date = parse_feishu_date(None, None, None, fallback=receipt_date_val)
            else:
                record_date = None

        if not product_type and not business_type and not main_business and not amount:
            row_index += 1
            continue

        result.append({
            "source": "receipt",
            "row_index": row_index,
            "sequence": sequence,
            "customer_name": normalize_text(fields.get(fields_cfg["customer_name"])),
            "company": company,
            "business_type": business_type,
            "main_business": main_business,
            "product_type": product_type,
            "date": record_date,
            "invoice_date": parse_feishu_date(None, None, None, fallback=fields.get(fields_cfg.get("date", ""))),
            "amount": amount,
            "unpaid_amount": 0.0,
            "matched_invoice": bool(linked_invoice),
        })
        row_index += 1

    return result


def index_invoice_records(invoice_records: list[dict[str, Any]]) -> dict[str, dict[str, Any]]:
    """建立序号→开票记录的索引"""
    return {record["sequence"]: record for record in invoice_records if record.get("sequence")}


# ============== 筛选与计算函数 ==============

def record_matches(record: dict[str, Any], filters: dict[str, Any] | None) -> bool:
    """检查记录是否匹配筛选条件"""
    if not filters:
        return True
    for key, raw_value in filters.items():
        values = set()
        if isinstance(raw_value, (list, tuple, set)):
            values = {normalize_text(v) for v in raw_value if normalize_text(v)}
        else:
            val = normalize_text(raw_value)
            if val:
                values = {val}
        if not values:
            continue
        if key.endswith("_exclude"):
            field_name = key[:-len("_exclude")]
            if normalize_text(record.get(field_name)) in values:
                return False
            continue
        if normalize_text(record.get(key)) not in values:
            return False
    return True


def metric_flags(record_date: date | None, context: ReportContext) -> dict[str, bool]:
    """计算日期是否属于本周/本月/本年"""
    if record_date is None:
        return {"week": False, "month": False, "year": False}
    return {
        "week": context.week_start <= record_date <= context.week_end,
        "month": record_date.year == context.report_year and record_date.month == context.report_month and record_date <= context.week_end,
        "year": record_date.year == context.report_year and record_date <= context.week_end,
    }


METRIC_KEYS = ["week_invoice", "week_receipt", "month_invoice", "month_receipt", "year_invoice", "year_receipt"]


def zero_metrics() -> dict[str, float]:
    return {key: 0.0 for key in METRIC_KEYS}


def compute_metrics(
    invoice_records: list[dict[str, Any]],
    receipt_records: list[dict[str, Any]],
    context: ReportContext
) -> dict[str, float]:
    """计算指标"""
    metrics = zero_metrics()

    for record in invoice_records:
        flags = metric_flags(record.get("date"), context)
        amount = record.get("amount", 0.0)
        if flags["week"]:
            metrics["week_invoice"] += amount
        if flags["month"]:
            metrics["month_invoice"] += amount
        if flags["year"]:
            metrics["year_invoice"] += amount

    for record in receipt_records:
        flags = metric_flags(record.get("date"), context)
        amount = record.get("amount", 0.0)
        if flags["week"]:
            metrics["week_receipt"] += amount
        if flags["month"]:
            metrics["month_receipt"] += amount
        if flags["year"]:
            metrics["year_receipt"] += amount

    return metrics


def sum_metrics(rows: list[dict[str, Any]]) -> dict[str, float]:
    """汇总多行指标"""
    metrics = zero_metrics()
    for row in rows:
        row_metrics = row.get("metrics", {})
        for key in METRIC_KEYS:
            metrics[key] += row_metrics.get(key, 0.0)
    return metrics


def merge_filters(base_filters: dict[str, Any] | None, row_filters: dict[str, Any] | None) -> dict[str, Any]:
    """合并筛选条件"""
    merged = dict(base_filters or {})
    merged.update(row_filters or {})
    return merged


# ============== 未收款计算 ==============

def build_report_years(context: ReportContext, history_years_back: int, include_current_year: bool) -> list[int]:
    years: list[int] = []
    if include_current_year:
        years.append(context.report_year)
    years.extend(range(context.report_year - 1, context.report_year - history_years_back - 1, -1))
    return years


def build_unpaid_buckets(
    invoice_records: list[dict[str, Any]],
    context: ReportContext,
    history_years_back: int,
    include_current_year: bool,
) -> list[dict[str, Any]]:
    """构建未收款分年汇总"""
    buckets: list[dict[str, Any]] = []
    for year_value in build_report_years(context, history_years_back, include_current_year):
        details = []
        year_invoice_total = 0.0
        for record in invoice_records:
            invoice_date = record.get("invoice_date")
            if invoice_date is None or invoice_date.year != year_value:
                continue
            year_invoice_total += record.get("amount", 0.0)
            unpaid_amount = record.get("unpaid_amount", 0.0)
            if unpaid_amount <= 0:
                continue
            details.append({
                "customer_name": record.get("customer_name", ""),
                "invoice_date": invoice_date,
                "unpaid_amount": unpaid_amount,
            })
        details.sort(key=lambda item: (-item["unpaid_amount"], item["customer_name"], item["invoice_date"]))
        total_unpaid = sum(item["unpaid_amount"] for item in details)
        buckets.append({
            "year": year_value,
            "total_unpaid": total_unpaid,
            "year_invoice_total": year_invoice_total,
            "unpaid_ratio": total_unpaid / year_invoice_total if year_invoice_total else 0.0,
            "details": details,
        })
    return buckets


# ============== 报表生成函数 ==============

FILTER_FIELD_LABELS = {
    "business_type": "业务类型",
    "main_business": "主营业务",
    "product_type": "产品类型",
    "company": "公司",
    "customer_name": "客户名称",
    "sequence": "序号",
}


def format_filters(filters: dict[str, Any] | None) -> str:
    """格式化筛选条件为文字"""
    if not filters:
        return "全部"
    parts: list[str] = []
    for key, raw_value in filters.items():
        if isinstance(raw_value, (list, tuple, set)):
            values = sorted(normalize_text(v) for v in raw_value if normalize_text(v))
        else:
            val = normalize_text(raw_value)
            values = [val] if val else []
        if not values:
            continue
        if key.endswith("_exclude"):
            field_name = key[:-len("_exclude")]
            label = FILTER_FIELD_LABELS.get(field_name, field_name)
            parts.append(f"{label}排除: {' / '.join(values)}")
        else:
            label = FILTER_FIELD_LABELS.get(key, key)
            parts.append(f"{label}: {' / '.join(values)}")
    return "；".join(parts) if parts else "全部"


def build_block_results(
    invoice_records: list[dict[str, Any]],
    receipt_records: list[dict[str, Any]],
    rules_cfg: dict[str, Any],
    unpaid_cfg: dict[str, Any],
    context: ReportContext,
) -> list[dict[str, Any]]:
    """构建各业务块的报表数据"""
    block_results: list[dict[str, Any]] = []

    for block in rules_cfg.get("blocks", []):
        base_filters = block.get("base_filters", {})
        base_invoice = [r for r in invoice_records if record_matches(r, base_filters)]
        base_receipt = [r for r in receipt_records if record_matches(r, base_filters)]

        rows = []
        summary_rows = []

        for row_idx, row_rule in enumerate(block.get("rows", []), start=1):
            label = row_rule["label"]
            row_filters = merge_filters(base_filters, row_rule.get("filters"))
            row_invoice = [r for r in base_invoice if record_matches(r, row_rule.get("filters"))]
            row_receipt = [r for r in base_receipt if record_matches(r, row_rule.get("filters"))]
            metrics = compute_metrics(row_invoice, row_receipt, context)

            rows.append({
                "order": row_idx,
                "label": label,
                "type": row_rule.get("type", "item"),
                "filters": row_filters,
                "rule_text": format_filters(row_filters),
                "invoice_records": row_invoice,
                "receipt_records": row_receipt,
                "metrics": metrics,
            })

        # 计算总计行
        item_rows = [r for r in rows if r["type"] != "total"]
        totals_metrics = sum_metrics(item_rows)
        total_invoice_records = [r for item in item_rows for r in item["invoice_records"]]
        total_receipt_records = [r for item in item_rows for r in item["receipt_records"]]

        for row in rows:
            if row["type"] == "total":
                row["metrics"] = totals_metrics.copy()
                row["invoice_records"] = total_invoice_records
                row["receipt_records"] = total_receipt_records
                row["rule_text"] = "子项求和"

            metrics = row["metrics"]
            summary_rows.append({
                "板块": block["title"],
                "展示项": row["label"],
                "规则说明": row["rule_text"],
                "本周开票(万元)": to_wan(metrics["week_invoice"], context.unit_divisor),
                "本周收款(万元)": to_wan(metrics["week_receipt"], context.unit_divisor),
                "本月累计开票(万元)": to_wan(metrics["month_invoice"], context.unit_divisor),
                "本月累计收款(万元)": to_wan(metrics["month_receipt"], context.unit_divisor),
                "本年累计开票(万元)": to_wan(metrics["year_invoice"], context.unit_divisor),
                "本年累计收款(万元)": to_wan(metrics["year_receipt"], context.unit_divisor),
                "未收款合计(万元)": to_wan(sum(r.get("unpaid_amount", 0.0) for r in row["invoice_records"]), context.unit_divisor),
            })

        # 未收款汇总
        unpaid_records = [r for r in base_invoice if record_matches(r, block.get("unpaid_filters"))]
        unpaid_buckets = build_unpaid_buckets(unpaid_records, context, history_years_back=unpaid_cfg.get("history_years_back", 5), include_current_year=unpaid_cfg.get("include_current_year", True))

        block_results.append({
            "title": block["title"],
            "row_dimension": block.get("row_dimension", "产品"),
            "rows": rows,
            "unpaid_buckets": unpaid_buckets,
            "summary_rows": summary_rows,
        })

    return block_results


# ============== Excel样式函数 ==============

def apply_table_header_style(cells) -> None:
    for cell in cells:
        cell.font = Font(bold=True)
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)


def apply_body_style(cells, fill: PatternFill | None = None) -> None:
    for cell in cells:
        if fill is not None:
            cell.fill = fill
        cell.alignment = Alignment(vertical="center")
        cell.border = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)


def set_column_widths(ws) -> None:
    widths = {"B": 10, "C": 28, "D": 22, "E": 14, "F": 16, "G": 16, "H": 16, "I": 16}
    for column_letter, width in widths.items():
        ws.column_dimensions[column_letter].width = width


def write_summary_block(ws, start_row: int, block_result: dict[str, Any], context: ReportContext) -> int:
    """写入一个业务块的汇总表格"""
    title = f"{context.week_start.isoformat()} 至 {context.week_end.isoformat()} 财务简报-{block_result['title']}"
    ws.merge_cells(start_row=start_row, start_column=2, end_row=start_row, end_column=9)
    title_cell = ws.cell(start_row, 2, title)
    title_cell.font = Font(bold=True, size=14)
    title_cell.fill = SECTION_FILL
    title_cell.alignment = Alignment(horizontal="center", vertical="center")

    unit_row = start_row + 1
    ws.cell(unit_row, 8, f"单位：{context.unit_name}")

    header_row = start_row + 2
    headers = ["NO.", block_result["row_dimension"], "本周开票", "本周收款", f"{context.report_month}月累计开票", f"{context.report_month}月累计收款", "本年累计开票", "本年累计收款"]
    for offset, header in enumerate(headers, start=2):
        ws.cell(header_row, offset, header)
    apply_table_header_style(ws[header_row][1:9])

    row_cursor = header_row + 1
    for item in block_result["rows"]:
        ws.cell(row_cursor, 2, item["order"] if item["type"] != "total" else "")
        ws.cell(row_cursor, 3, item["label"])
        ws.cell(row_cursor, 4, to_wan(item["metrics"]["week_invoice"], context.unit_divisor))
        ws.cell(row_cursor, 5, to_wan(item["metrics"]["week_receipt"], context.unit_divisor))
        ws.cell(row_cursor, 6, to_wan(item["metrics"]["month_invoice"], context.unit_divisor))
        ws.cell(row_cursor, 7, to_wan(item["metrics"]["month_receipt"], context.unit_divisor))
        ws.cell(row_cursor, 8, to_wan(item["metrics"]["year_invoice"], context.unit_divisor))
        ws.cell(row_cursor, 9, to_wan(item["metrics"]["year_receipt"], context.unit_divisor))
        fill = SUBTITLE_FILL if item["type"] == "total" else None
        apply_body_style(ws[row_cursor][1:9], fill=fill)
        row_cursor += 1

    # 未收款分年汇总
    row_cursor += 1
    ws.merge_cells(start_row=row_cursor, start_column=2, end_row=row_cursor, end_column=4)
    unpaid_year_title = ws.cell(row_cursor, 2, f"未收款分年汇总-{block_result['title']}")
    unpaid_year_title.font = Font(bold=True)
    unpaid_year_title.fill = SECTION_FILL
    row_cursor += 1

    unpaid_year_headers = ["年份", f"未收金额({context.unit_name})", "未收款占比"]
    for offset, header in enumerate(unpaid_year_headers, start=2):
        ws.cell(row_cursor, offset, header)
    apply_table_header_style(ws[row_cursor][1:4])
    row_cursor += 1

    for bucket in block_result["unpaid_buckets"]:
        ws.cell(row_cursor, 2, bucket["year"])
        ws.cell(row_cursor, 3, to_wan(bucket["total_unpaid"], context.unit_divisor))
        ws.cell(row_cursor, 4, round(bucket.get("unpaid_ratio", 0.0), 4))
        ws.cell(row_cursor, 4).number_format = "0%"
        apply_body_style(ws[row_cursor][1:4])
        row_cursor += 1

    # 未收款客户明细
    row_cursor += 1
    ws.merge_cells(start_row=row_cursor, start_column=2, end_row=row_cursor, end_column=5)
    unpaid_title = ws.cell(row_cursor, 2, f"未收款客户明细-{block_result['title']}")
    unpaid_title.font = Font(bold=True)
    unpaid_title.fill = SECTION_FILL
    row_cursor += 1

    unpaid_headers = ["年份", "客户名称", f"未收金额({context.unit_name})", "开票日期"]
    for offset, header in enumerate(unpaid_headers, start=2):
        ws.cell(row_cursor, offset, header)
    apply_table_header_style(ws[row_cursor][1:5])
    row_cursor += 1

    for bucket in block_result["unpaid_buckets"]:
        for detail in bucket.get("details", []):
            ws.cell(row_cursor, 2, bucket["year"])
            ws.cell(row_cursor, 3, detail["customer_name"])
            ws.cell(row_cursor, 4, to_wan(detail["unpaid_amount"], context.unit_divisor))
            ws.cell(row_cursor, 5, detail["invoice_date"].isoformat() if detail["invoice_date"] else "")
            apply_body_style(ws[row_cursor][1:5])
            row_cursor += 1

    row_cursor += 2
    return row_cursor


def export_excel(output_path: Path, block_results: list[dict[str, Any]], context: ReportContext) -> None:
    """导出Excel文件"""
    workbook = Workbook()
    report_ws = workbook.active
    report_ws.title = "周报-房讯通"
    report_ws.sheet_view.showGridLines = True
    report_ws.freeze_panes = "B5"

    row_cursor = 2
    for block in block_results:
        row_cursor = write_summary_block(report_ws, row_cursor, block, context)
    set_column_widths(report_ws)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)


# ============== 控制台输出 ==============

def print_report_summary(block_results: list[dict[str, Any]], context: ReportContext) -> None:
    """打印周报摘要"""
    print("\n" + "=" * 80)
    print(f"周报摘要 - {context.report_year}年{context.report_month}月")
    print(f"周期: {context.week_start} 至 {context.week_end}")
    print("=" * 80)

    for block in block_results:
        print(f"\n【{block['title']}】")
        print("-" * 80)
        for row in block["rows"]:
            label = row["label"]
            week_inv = to_wan(row["metrics"]["week_invoice"], context.unit_divisor)
            week_rec = to_wan(row["metrics"]["week_receipt"], context.unit_divisor)
            unpaid = to_wan(sum(r.get("unpaid_amount", 0.0) for r in row["invoice_records"]), context.unit_divisor)
            print(f"{label}: 本周开票 {week_inv}万 | 本周收款 {week_rec}万 | 未收款 {unpaid}万")


# ============== 写入飞书表格 ==============

def ensure_fields_exist(api: FeishuAPI, app_token: str, table_id: str, mapping_cfg: dict[str, Any]) -> dict[str, str]:
    """
    确保周报汇总表的字段存在，返回字段名→field_id的映射
    如果字段不存在则自动创建
    """
    # 获取现有字段
    existing_fields = api.bitable_get_fields(app_token, table_id)
    field_name_to_id = {f.get("field_name", ""): f.get("field_id", "") for f in existing_fields}

    # 需要的字段配置
    required_fields = mapping_cfg.get("report_summary", {}).get("fields", {})

    # 检查并创建缺失的字段
    for field_name, field_config in required_fields.items():
        if field_name not in field_name_to_id:
            field_type = field_config.get("type", 1)
            options = field_config.get("options", [])

            property_info = None
            if field_type == 3 and options:  # 单选
                property_info = {"options": [{"name": opt} for opt in options]}

            print(f"  创建字段: {field_name}")
            try:
                new_field = api.bitable_create_field(app_token, table_id, field_name, field_type, property_info)
                field_name_to_id[field_name] = new_field.get("field_id", "")
            except Exception as e:
                print(f"  ⚠ 创建字段失败: {field_name} - {str(e)}")

    return field_name_to_id


def ensure_unpaid_fields_exist(
    api: FeishuAPI,
    app_token: str,
    table_id: str,
    table_cfg: dict[str, Any],
) -> dict[str, str]:
    """
    确保未收款明细表或年汇总表的字段存在，返回字段名→field_id的映射
    如果字段不存在则自动创建
    """
    # 获取现有字段
    existing_fields = api.bitable_get_fields(app_token, table_id)
    field_name_to_id = {f.get("field_name", ""): f.get("field_id", "") for f in existing_fields}

    # 需要的字段配置
    required_fields = table_cfg.get("fields", {})

    # 检查并创建缺失的字段
    for field_name, field_config in required_fields.items():
        if field_name not in field_name_to_id:
            field_type = field_config.get("type", 1)
            options = field_config.get("options", [])

            property_info = None
            if field_type == 3 and options:  # 单选
                property_info = {"options": [{"name": opt} for opt in options]}

            print(f"    创建字段: {field_name}")
            try:
                new_field = api.bitable_create_field(app_token, table_id, field_name, field_type, property_info)
                field_name_to_id[field_name] = new_field.get("field_id", "")
            except Exception as e:
                print(f"    ⚠ 创建字段失败: {field_name} - {str(e)}")

    return field_name_to_id


def write_unpaid_detail_to_feishu(
    api: FeishuAPI,
    app_token: str,
    block_results: list[dict[str, Any]],
    context: ReportContext,
    mapping_cfg: dict[str, Any],
) -> int:
    """
    将未收款客户明细写入飞书表格

    返回写入的记录数
    """
    # 获取配置
    unpaid_detail_cfg = mapping_cfg.get("unpaid_customer_detail", {})
    table_id = unpaid_detail_cfg.get("table_id", "")

    if not table_id:
        print("  未配置未收款客户明细表 Table ID，跳过")
        return 0

    # 确保字段存在
    print(f"检查并创建飞书表格字段...")
    ensure_unpaid_fields_exist(api, app_token, table_id, unpaid_detail_cfg)

    # 只删除当年自动生成的记录，保留手动添加的往年记录
    print(f"清空当年({context.report_year})自动数据...")
    all_records = api.bitable_list_records(app_token, table_id)
    current_year_ids = []
    kept_count = 0
    for r in all_records:
        year = r.get("fields", {}).get("开票年份")
        if year == context.report_year:
            current_year_ids.append(r["record_id"])
        else:
            kept_count += 1
    if current_year_ids:
        api.bitable_batch_delete_records(app_token, table_id, current_year_ids)
    print(f"  删除 {len(current_year_ids)} 条当年记录，保留 {kept_count} 条往年记录")

    # 构建写入记录（直接使用飞书字段名）
    from datetime import datetime as dt
    records_to_write = []
    for block in block_results:
        block_name = block["title"]
        for bucket in block.get("unpaid_buckets", []):
            year = bucket["year"]
            for detail in bucket.get("details", []):
                customer_name = detail.get("customer_name", "")
                invoice_date = detail.get("invoice_date")
                unpaid_amount = detail.get("unpaid_amount", 0.0)

                if not customer_name or unpaid_amount <= 0:
                    continue

                # 开票日期转换为毫秒时间戳
                invoice_date_ts = None
                if invoice_date:
                    invoice_date_ts = int(dt.combine(invoice_date, dt.min.time()).timestamp() * 1000)

                fields_data = {
                    "板块": block_name,
                    "开票年份": year,
                    "客户名称": customer_name,
                    "截止目前未收款金额(万元)": round(unpaid_amount / 10000, 4),
                }

                if invoice_date_ts:
                    fields_data["开票日期"] = invoice_date_ts

                records_to_write.append(fields_data)

    # 批量写入
    if not records_to_write:
        print("  无未收款明细数据需要写入")
        return 0

    print(f"写入新数据...")
    try:
        record_ids = api.bitable_batch_create_records(app_token, table_id, records_to_write)
        print(f"  ✓ 写入 {len(record_ids)} 条未收款客户明细")
        return len(record_ids)
    except Exception as e:
        print(f"  ✗ 写入失败: {str(e)}")
        return 0


def write_unpaid_year_summary_to_feishu(
    api: FeishuAPI,
    app_token: str,
    block_results: list[dict[str, Any]],
    context: ReportContext,
    mapping_cfg: dict[str, Any],
) -> int:
    """
    将年未收款汇总写入飞书表格

    返回写入的记录数
    """
    # 获取配置
    unpaid_summary_cfg = mapping_cfg.get("unpaid_year_summary", {})
    table_id = unpaid_summary_cfg.get("table_id", "")

    if not table_id:
        print("  未配置年未收款汇总表 Table ID，跳过")
        return 0

    # 确保字段存在
    print(f"检查并创建飞书表格字段...")
    ensure_unpaid_fields_exist(api, app_token, table_id, unpaid_summary_cfg)

    # 只删除当年自动生成的记录，保留往年手动维护的数据
    print(f"清空当年({context.report_year})自动数据...")
    all_records = api.bitable_list_records(app_token, table_id)
    current_year_ids = []
    kept_count = 0
    for r in all_records:
        year = r.get("fields", {}).get("年份")
        if year == context.report_year:
            current_year_ids.append(r["record_id"])
        else:
            kept_count += 1
    if current_year_ids:
        api.bitable_batch_delete_records(app_token, table_id, current_year_ids)
    print(f"  删除 {len(current_year_ids)} 条当年记录，保留 {kept_count} 条往年记录")

    # 数据生成日期（毫秒时间戳）
    from datetime import datetime as dt
    data_date_ts = int(dt.combine(context.week_end, dt.min.time()).timestamp() * 1000)

    # 构建写入记录（只写当年数据，往年保留不动）
    records_to_write = []
    for block in block_results:
        block_name = block["title"]
        for bucket in block.get("unpaid_buckets", []):
            if bucket["year"] != context.report_year:
                continue
            fields_data = {
                "板块": block_name,
                "年份": bucket["year"],
                "累计未收款(万元)": round(bucket["total_unpaid"] / 10000, 4),
                "未收款占比": bucket["unpaid_ratio"],
                "该年开票总额(万元)": round(bucket["year_invoice_total"] / 10000, 4),
                "数据生成日期": data_date_ts,
            }
            records_to_write.append(fields_data)

    # 批量写入
    if not records_to_write:
        print("  无年未收款汇总数据需要写入")
        return 0

    print(f"写入新数据...")
    try:
        record_ids = api.bitable_batch_create_records(app_token, table_id, records_to_write)
        print(f"  ✓ 写入 {len(record_ids)} 条年未收款汇总")
        return len(record_ids)
    except Exception as e:
        print(f"  ✗ 写入失败: {str(e)}")
        return 0


def write_to_feishu_table(
    api: FeishuAPI,
    app_token: str,
    table_id: str,
    block_results: list[dict[str, Any]],
    context: ReportContext,
    mapping_cfg: dict[str, Any],
) -> int:
    """
    将周报汇总数据写入飞书多维表格

    返回写入的记录数
    """
    # 确保字段存在
    print(f"\n检查并创建飞书表格字段...")
    field_name_to_id = ensure_fields_exist(api, app_token, table_id, mapping_cfg)

    # 删除旧记录（覆盖写入）
    print(f"清空旧数据...")
    deleted = api.bitable_delete_all_records(app_token, table_id)
    print(f"  删除 {deleted} 条旧记录")

    # 计算周次
    week_number = f"{context.report_year}年第{context.week_start.isocalendar()[1]}周"

    # 日期转换为毫秒时间戳（飞书日期字段格式）
    from datetime import datetime as dt
    week_start_ts = int(dt.combine(context.week_start, dt.min.time()).timestamp() * 1000)
    week_end_ts = int(dt.combine(context.week_end, dt.min.time()).timestamp() * 1000)

    # 构建写入记录
    records_to_write = []
    for block in block_results:
        for row in block["rows"]:
            metrics = row["metrics"]
            unpaid = sum(r.get("unpaid_amount", 0.0) for r in row["invoice_records"])

            # 构建字段数据（直接使用字段名作为key）
            # 飞书API支持使用字段名写入
            # 日期字段使用毫秒时间戳
            fields_data = {
                "周次": week_number,
                "周开始日期": week_start_ts,
                "周结束日期": week_end_ts,
                "板块": block["title"],
                "展示项": row["label"],
                "本周开票金额(万元)": to_wan(metrics["week_invoice"], context.unit_divisor),
                "本周收款金额(万元)": to_wan(metrics["week_receipt"], context.unit_divisor),
                "本月累计开票(万元)": to_wan(metrics["month_invoice"], context.unit_divisor),
                "本月累计收款(万元)": to_wan(metrics["month_receipt"], context.unit_divisor),
                "本年累计开票(万元)": to_wan(metrics["year_invoice"], context.unit_divisor),
                "本年累计收款(万元)": to_wan(metrics["year_receipt"], context.unit_divisor),
                "截止目前未收款金额(万元)": to_wan(unpaid, context.unit_divisor),
            }

            records_to_write.append(fields_data)

    # 批量写入
    print(f"写入新数据...")
    try:
        record_ids = api.bitable_batch_create_records(app_token, table_id, records_to_write)
        print(f"  ✓ 写入 {len(record_ids)} 条记录")
        return len(record_ids)
    except Exception as e:
        print(f"  ✗ 写入失败: {str(e)}")
        return 0


# ============== 主函数 ==============

def generate_report(month: int, week_start: str, week_end: str, output_path: str = None, write_feishu: bool = True) -> Path:
    """生成周报"""

    # 加载配置
    mapping_cfg = get_field_mapping()
    rules_cfg = load_yaml(CONFIG_DIR / "report_rules.yaml")

    app_token = mapping_cfg.get("feishu", {}).get("app_token", "")
    unpaid_cfg = mapping_cfg.get("unpaid", {})
    unit_divisor = mapping_cfg.get("report", {}).get("unit_divisor", 10000)
    unit_name = mapping_cfg.get("report", {}).get("unit_name", "万元")

    # 周报汇总表配置
    report_summary_cfg = mapping_cfg.get("report_summary", {})
    summary_table_id = report_summary_cfg.get("table_id", "")

    # 初始化飞书API
    api = FeishuAPI()

    # 构建上下文
    week_start_date = datetime.strptime(week_start, "%Y-%m-%d").date()
    week_end_date = datetime.strptime(week_end, "%Y-%m-%d").date()
    report_year = week_end_date.year

    context = ReportContext(
        report_year=report_year,
        report_month=month,
        week_start=week_start_date,
        week_end=week_end_date,
        unit_divisor=unit_divisor,
        unit_name=unit_name,
        app_token=app_token,
        api=api,
    )

    print(f"正在从飞书读取数据...")

    # 加载数据
    assumption_map = build_assumption_map(api, app_token, mapping_cfg)
    print(f"  假设表映射: {len(assumption_map)} 条")

    invoice_records = build_invoice_records(api, app_token, mapping_cfg, assumption_map)
    print(f"  开票明细表: {len(invoice_records)} 条")

    invoice_lookup = index_invoice_records(invoice_records)
    receipt_records = build_receipt_records(api, app_token, mapping_cfg, assumption_map, invoice_lookup)
    print(f"  收款明细表: {len(receipt_records)} 条")

    # 生成报表
    print(f"\n正在生成周报...")
    block_results = build_block_results(invoice_records, receipt_records, rules_cfg, unpaid_cfg, context)

    # 打印摘要
    print_report_summary(block_results, context)

    # 写入飞书表格（用于仪表盘）
    if write_feishu and summary_table_id:
        print(f"\n写入飞书周报汇总表...")
        write_count = write_to_feishu_table(api, app_token, summary_table_id, block_results, context, mapping_cfg)
        print(f"✓ 飞书表格已更新: {summary_table_id}")
        print(f"  链接: https://base.feishu.cn/base/{app_token}?table={summary_table_id}")

    # 写入未收款明细表和年汇总表
    if write_feishu:
        print(f"\n写入飞书未收款客户明细表...")
        unpaid_detail_table_id = mapping_cfg.get("unpaid_customer_detail", {}).get("table_id", "")
        if unpaid_detail_table_id:
            write_unpaid_detail_to_feishu(api, app_token, block_results, context, mapping_cfg)
            print(f"  链接: https://base.feishu.cn/base/{app_token}?table={unpaid_detail_table_id}")
        else:
            print("  未配置未收款客户明细表，跳过")

        print(f"\n写入飞书年未收款汇总表...")
        unpaid_summary_table_id = mapping_cfg.get("unpaid_year_summary", {}).get("table_id", "")
        if unpaid_summary_table_id:
            write_unpaid_year_summary_to_feishu(api, app_token, block_results, context, mapping_cfg)
            print(f"  链接: https://base.feishu.cn/base/{app_token}?table={unpaid_summary_table_id}")
        else:
            print("  未配置年未收款汇总表，跳过")

    # 导出Excel
    report_config = get_report_config()
    if output_path:
        output_file = Path(output_path)
    else:
        output_dir = report_config.get("output_dir", str(SCRIPT_DIR.parent))
        output_file = Path(output_dir) / f"周报-房讯通_{week_start}_{week_end}.xlsx"

    print(f"\n正在导出Excel: {output_file}")
    export_excel(output_file, block_results, context)
    print(f"✓ Excel文件已保存: {output_file}")

    return output_file


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="从飞书多维表格生成房讯通周报")
    parser.add_argument("--month", type=int, required=True, help="报表月份 (1-12)")
    parser.add_argument("--week-start", type=str, required=True, help="周开始日期 (YYYY-MM-DD)")
    parser.add_argument("--week-end", type=str, required=True, help="周结束日期 (YYYY-MM-DD)")
    parser.add_argument("--output", type=str, help="输出Excel文件路径")
    parser.add_argument("--no-feishu", action="store_true", help="不写入飞书表格")

    args = parser.parse_args()

    output_file = generate_report(
        month=args.month,
        week_start=args.week_start,
        week_end=args.week_end,
        output_path=args.output,
        write_feishu=not args.no_feishu,
    )

    print("\n周报生成完成！")