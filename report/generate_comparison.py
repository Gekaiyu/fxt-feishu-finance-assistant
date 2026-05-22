# -*- coding: utf-8 -*-
"""
开票收款对比表生成脚本

从飞书多维表格读取开票/收款数据，生成包含：
- 收款/开票同比环比对比
- 营收战舰-月度收款
- 季度营收完成情况
的Excel报表。
"""

from __future__ import annotations

import argparse
import json
import sys
from calendar import monthrange
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

sys.stdout.reconfigure(encoding="utf-8")

# 导入共享模块
SCRIPT_DIR = Path(__file__).parent
SHARED_DIR = SCRIPT_DIR.parent / "shared"
CONFIG_DIR = SCRIPT_DIR.parent / "config"

sys.path.insert(0, str(SHARED_DIR))
from feishu_api import FeishuAPI, get_field_mapping, get_report_config

# 复用 generate_weekly 中的解析函数
sys.path.insert(0, str(SCRIPT_DIR))
from generate_weekly import (
    build_assumption_map,
    build_invoice_records,
    build_receipt_records,
    index_invoice_records,
    normalize_text,
    parse_feishu_number,
    record_matches,
)

# ============== 常量 ==============

UNIT_DIVISOR = 10000  # 万元

# 业务线定义（对比表用）
BUSINESS_LINES = ["金融", "评估", "征收", "综合", "房讯通(合计)", "云上(合计)", "总计"]

# 营收战舰行定义
REVENUE_LINES = ["金融", "其中:新报数", "评估", "云征收", "云上", "综合", "市场部", "合计"]

# 季度完成情况行定义
QUARTERLY_LINES = ["金融", "其中:新报数", "评估", "云征收", "云上", "综合", "市场部", "合计"]

# ============== Excel 样式 ==============

THIN_SIDE = Side(style="thin", color="000000")
THIN_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

HEADER_FONT = Font(bold=True, size=10)
HEADER_FILL = PatternFill("solid", fgColor="D9EAF7")
TITLE_FONT = Font(bold=True, size=12)
TITLE_FILL = PatternFill("solid", fgColor="4472C4")
TITLE_FONT_WHITE = Font(bold=True, size=12, color="FFFFFF")
SECTION_FILL = PatternFill("solid", fgColor="D6E4F0")
TOTAL_FILL = PatternFill("solid", fgColor="E2EFDA")
PCT_FORMAT = "0.00%"


def _style_header(cell, fill=HEADER_FILL):
    cell.font = HEADER_FONT
    cell.fill = fill
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = THIN_BORDER


def _style_cell(cell, fmt=None, fill=None, align="center"):
    cell.border = THIN_BORDER
    cell.alignment = Alignment(horizontal=align, vertical="center")
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = fill


def _wan(value: float) -> float:
    """转换为万元，保留4位小数"""
    return round(value / UNIT_DIVISOR, 4)


def _safe_rate(cur: float, prev: float) -> float | None:
    """安全计算增长率，分母为0时返回None"""
    if prev == 0:
        return None
    return (cur - prev) / prev


# ============== 业务线分类 ==============

def classify_business_line(record: dict[str, Any]) -> str | None:
    """根据 business_type 分类到对比表业务线"""
    bt = record.get("business_type", "")
    if bt == "金融":
        return "金融"
    if bt == "评估":
        return "评估"
    if bt in ("云征收", "征收"):
        return "征收"
    if bt == "综合":
        return "综合"
    return None


def classify_revenue_line(record: dict[str, Any]) -> str | None:
    """分类到营收战舰行（更细粒度）"""
    bt = record.get("business_type", "")
    if bt == "金融":
        return "金融"
    if bt == "评估":
        return "评估"
    if bt in ("云征收", "征收"):
        return "云征收"
    if bt == "综合":
        return "综合"
    return None


def is_xinbaoshu(record: dict[str, Any]) -> bool:
    """判断是否为新报数（金融中签约公司精确匹配）"""
    return (
        record.get("business_type", "") == "金融"
        and normalize_text(record.get("company", "")) == "新报数"
    )


# ============== 本地缓存 ==============

CACHE_DIR = SCRIPT_DIR.parent / "cache"


def _cache_path(key: str) -> Path:
    return CACHE_DIR / f"{key}.json"


def _save_cache(key: str, records: list[dict]) -> None:
    """将记录列表缓存到本地JSON"""
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    # date 对象转字符串
    serializable = []
    for r in records:
        row = {}
        for k, v in r.items():
            if isinstance(v, date):
                row[k] = v.isoformat()
            else:
                row[k] = v
        serializable.append(row)
    _cache_path(key).write_text(json.dumps(serializable, ensure_ascii=False), encoding="utf-8")


def _load_cache(key: str) -> list[dict] | None:
    """从本地缓存加载记录，不存在返回None"""
    p = _cache_path(key)
    if not p.exists():
        return None
    raw = json.loads(p.read_text(encoding="utf-8"))
    # 还原 date 字段
    result = []
    for r in raw:
        row = {}
        for k, v in r.items():
            if k in ("date", "invoice_date") and isinstance(v, str) and v:
                try:
                    row[k] = date.fromisoformat(v)
                except ValueError:
                    row[k] = None
            else:
                row[k] = v
        result.append(row)
    return result


# ============== 数据加载 ==============

# 2025年Excel数据源路径（从配置读取，支持环境变量 EXCEL_2025_PATH）
_report_cfg = get_report_config()
_excel_2025_default = str(SCRIPT_DIR.parent / "data" / "开票收款表正式数据.xlsx")
EXCEL_2025_PATH = Path(_report_cfg.get("excel_2025_path") or _excel_2025_default)


def load_2025_from_excel(excel_path: Path = EXCEL_2025_PATH) -> tuple[list[dict], list[dict]]:
    """
    从本地Excel读取2025年开票/收款明细，返回与飞书记录相同结构的 dict 列表。

    收款明细表2025: F=月, G=日, K=业务线, L=主营业务, T=销售收入, U=归属公司
    开票明细表2025: F=开票月, G=开票日, S=业务类型, T=主营业务, W=开票金额, AB=签约公司
    """
    wb = load_workbook(excel_path, data_only=True, read_only=True)

    # --- 收款 ---
    ws_r = wb["收款明细表2025"]
    receipts: list[dict] = []
    for row in ws_r.iter_rows(min_row=2, values_only=True):
        month_val = row[5]   # F
        day_val = row[6]     # G
        bt = str(row[10] or "").strip()   # K 业务线
        mb = str(row[11] or "").strip()   # L 主营业务
        amount = row[19] or 0             # T 销售收入
        company = str(row[20] or "").strip()  # U 归属公司
        if not bt and not amount:
            continue
        try:
            d = date(2025, int(month_val), int(day_val)) if month_val and day_val else None
        except (ValueError, TypeError):
            d = None
        receipts.append({
            "source": "excel_2025",
            "business_type": bt,
            "main_business": mb,
            "company": company,
            "date": d,
            "amount": float(amount or 0),
        })

    # --- 开票 ---
    ws_i = wb["开票明细表2025"]
    invoices: list[dict] = []
    for row in ws_i.iter_rows(min_row=2, values_only=True):
        month_val = row[5]   # F 开票月
        day_val = row[6]     # G 开票日
        bt = str(row[18] or "").strip()   # S 业务类型
        mb = str(row[19] or "").strip()   # T 主营业务
        amount = row[22] or 0             # W 开票金额
        company = str(row[27] or "").strip()  # AB 签约公司
        if not bt and not amount:
            continue
        try:
            d = date(2025, int(month_val), int(day_val)) if month_val and day_val else None
        except (ValueError, TypeError):
            d = None
        invoices.append({
            "source": "excel_2025",
            "business_type": bt,
            "main_business": mb,
            "company": company,
            "date": d,
            "amount": float(amount or 0),
        })

    wb.close()
    return invoices, receipts


def load_records_for_year(
    api: FeishuAPI,
    app_token: str,
    mapping_cfg: dict[str, Any],
    assumption_map: dict[str, dict[str, str]],
    invoice_key: str,
    receipt_key: str,
    use_cache: bool = False,
) -> tuple[list[dict], list[dict]]:
    """加载指定年份配置的开票/收款记录，支持本地缓存加速"""
    cache_inv_key = f"{invoice_key}_records"
    cache_rec_key = f"{receipt_key}_records"

    if use_cache:
        cached_inv = _load_cache(cache_inv_key)
        cached_rec = _load_cache(cache_rec_key)
        if cached_inv is not None and cached_rec is not None:
            print(f"    (从本地缓存加载)")
            return cached_inv, cached_rec

    # 从飞书拉取
    patched = dict(mapping_cfg)
    patched["invoice_report"] = mapping_cfg[invoice_key]
    patched["receipt"] = mapping_cfg[receipt_key]

    invoices = build_invoice_records(api, app_token, patched, assumption_map)
    invoice_lookup = index_invoice_records(invoices)
    receipts = build_receipt_records(api, app_token, patched, assumption_map, invoice_lookup)

    if use_cache:
        _save_cache(cache_inv_key, invoices)
        _save_cache(cache_rec_key, receipts)
        print(f"    (已缓存到本地)")

    return invoices, receipts


def load_quarterly_targets(
    api: FeishuAPI,
    app_token: str,
    mapping_cfg: dict[str, Any],
) -> list[dict[str, Any]]:
    """从飞书加载季度目标数据（新结构：每行一个业务线，Q1~Q4列）"""
    qt_cfg = mapping_cfg.get("quarterly_targets", {})
    table_id = qt_cfg.get("table_id", "")
    if not table_id or table_id.startswith("TODO"):
        print("  季度目标表未配置，跳过")
        return []

    fields_cfg = qt_cfg["fields"]
    records = api.bitable_list_records(app_token, table_id)
    result = []
    for record in records:
        fields = record.get("fields", {})
        year = int(parse_feishu_number(fields.get(fields_cfg["year"])) or 0)
        business_line = normalize_text(fields.get(fields_cfg["business_line"]))
        annual_target = parse_feishu_number(fields.get(fields_cfg["annual_target"]))

        # 每行展开为4条记录（Q1~Q4），方便下游按 (quarter, business_line) 查找
        for q, key in [("Q1", "q1_target"), ("Q2", "q2_target"), ("Q3", "q3_target"), ("Q4", "q4_target")]:
            result.append({
                "year": year,
                "quarter": q,
                "business_line": business_line,
                "quarterly_target": parse_feishu_number(fields.get(fields_cfg[key])),
                "annual_target": annual_target,
            })
    return result


# ============== 聚合计算 ==============

def _sum_amount(records: list[dict], start: date, end: date) -> float:
    """累计 start <= record.date <= end 的金额"""
    total = 0.0
    for r in records:
        d = r.get("date")
        if d and start <= d <= end:
            total += r.get("amount", 0.0)
    return total


def _sum_amount_month(records: list[dict], year: int, month: int) -> float:
    """累计指定年月整月的金额"""
    _, last_day = monthrange(year, month)
    return _sum_amount(records, date(year, month, 1), date(year, month, last_day))


def _sum_amount_month_to_day(records: list[dict], year: int, month: int, day: int) -> float:
    """累计指定年月1日~指定日的金额（上月截止到同日）"""
    _, last_day = monthrange(year, month)
    day = min(day, last_day)
    return _sum_amount(records, date(year, month, 1), date(year, month, day))


def _filter_by_line(records: list[dict], line: str) -> list[dict]:
    """按业务线筛选记录"""
    return [r for r in records if classify_business_line(r) == line]


def _filter_by_revenue_line(records: list[dict], line: str) -> list[dict]:
    """按营收战舰行筛选收款记录"""
    if line == "其中:新报数":
        return [r for r in records if is_xinbaoshu(r)]
    if line == "云上":
        return []
    if line == "市场部":
        return []
    return [r for r in records if classify_revenue_line(r) == line]


def compute_comparison(
    cur_invoices: list[dict],
    cur_receipts: list[dict],
    prev_invoices: list[dict],
    prev_receipts: list[dict],
    report_date: date,
) -> list[dict[str, Any]]:
    """
    计算同比环比对比数据

    返回列表，每项包含:
      category: "收款" / "开票"
      line: 业务线名称
      prev_year_ytd, cur_year_ytd, year_rate,
      prev_month_mtd, cur_month_mtd, month_rate,
      last_month_total, mom_rate
    """
    cur_year = report_date.year
    prev_year = cur_year - 1
    cur_month = report_date.month
    cur_day = report_date.day

    # 上月
    if cur_month == 1:
        last_month, last_month_year = 12, cur_year - 1
    else:
        last_month, last_month_year = cur_month - 1, cur_year

    # 去年同期截止日：去年同月同日（处理闰年等边界）
    try:
        prev_year_end = date(prev_year, cur_month, cur_day)
    except ValueError:
        _, last_d = monthrange(prev_year, cur_month)
        prev_year_end = date(prev_year, cur_month, min(cur_day, last_d))

    rows = []
    for category, cur_recs, prev_recs in [
        ("收款", cur_receipts, prev_receipts),
        ("开票", cur_invoices, prev_invoices),
    ]:
        line_data: dict[str, dict] = {}
        for line in ["金融", "评估", "征收", "综合"]:
            cur_line = _filter_by_line(cur_recs, line)
            prev_line = _filter_by_line(prev_recs, line)

            # 去年年累计: 去年1月1日 ~ 去年同月同日
            prev_ytd = _sum_amount(prev_line, date(prev_year, 1, 1), prev_year_end)
            # 今年年累计: 今年1月1日 ~ 当前日期
            cur_ytd = _sum_amount(cur_line, date(cur_year, 1, 1), report_date)
            # 去年月累计: 去年同月1日 ~ 去年同月同日
            prev_mtd = _sum_amount(prev_line, date(prev_year, cur_month, 1), prev_year_end)
            # 今年当月累计: 当月1日 ~ 当前日期
            cur_mtd = _sum_amount(cur_line, date(cur_year, cur_month, 1), report_date)
            # 上月截止到同日的累计（不是整月）
            last_month_total = _sum_amount_month_to_day(cur_line, last_month_year, last_month, cur_day)

            line_data[line] = {
                "prev_ytd": prev_ytd,
                "cur_ytd": cur_ytd,
                "prev_mtd": prev_mtd,
                "cur_mtd": cur_mtd,
                "last_month_total": last_month_total,
            }

        # 房讯通合计 = 金融 + 评估 + 征收 + 综合
        fxt_keys = ["金融", "评估", "征收", "综合"]
        fxt = {k: sum(line_data[l][k] for l in fxt_keys) for k in ["prev_ytd", "cur_ytd", "prev_mtd", "cur_mtd", "last_month_total"]}
        line_data["房讯通(合计)"] = fxt

        # 云上合计 = 暂时为0
        line_data["云上(合计)"] = {k: 0.0 for k in ["prev_ytd", "cur_ytd", "prev_mtd", "cur_mtd", "last_month_total"]}

        # 总计 = 房讯通 + 云上
        line_data["总计"] = {k: fxt[k] + line_data["云上(合计)"][k] for k in ["prev_ytd", "cur_ytd", "prev_mtd", "cur_mtd", "last_month_total"]}

        for line in BUSINESS_LINES:
            d = line_data[line]
            rows.append({
                "category": category,
                "line": line,
                "prev_year_ytd": d["prev_ytd"],
                "cur_year_ytd": d["cur_ytd"],
                "year_rate": _safe_rate(d["cur_ytd"], d["prev_ytd"]),
                "prev_month_mtd": d["prev_mtd"],
                "cur_month_mtd": d["cur_mtd"],
                "month_rate": _safe_rate(d["cur_mtd"], d["prev_mtd"]),
                "last_month_total": d["last_month_total"],
                "mom_rate": _safe_rate(d["cur_mtd"], d["last_month_total"]),
            })

    return rows


def compute_monthly_revenue(receipts: list[dict], year: int) -> list[dict[str, Any]]:
    """
    计算月度收款明细（营收战舰）

    返回列表，每项包含:
      line: 行名称
      months: {1: amount, 2: amount, ..., 12: amount}
      year_total: 年累计
    """
    rows = []
    line_totals: dict[str, float] = {}

    for line in REVENUE_LINES:
        if line == "合计":
            continue
        line_recs = _filter_by_revenue_line(receipts, line)
        months = {}
        for m in range(1, 13):
            months[m] = _sum_amount_month(line_recs, year, m)
        year_total = sum(months.values())
        rows.append({"line": line, "months": months, "year_total": year_total})
        if line not in ("其中:新报数", "云上", "市场部"):
            for m in range(1, 13):
                line_totals[m] = line_totals.get(m, 0.0) + months[m]

    # 合计行
    total_year = sum(line_totals.values())
    rows.append({"line": "合计", "months": line_totals, "year_total": total_year})
    return rows


def compute_quarterly_completion(
    receipts: list[dict],
    targets: list[dict[str, Any]],
    year: int,
    report_date: date,
) -> list[dict[str, Any]]:
    """
    计算季度营收完成情况

    返回 Q1~Q4 各一组数据，每组包含各业务线的:
      quarterly_target, quarterly_done, q_diff, q_progress,
      annual_target, annual_done, a_diff, a_progress
    """
    # 构建目标查找表: (quarter, business_line) -> {quarterly_target, annual_target}
    target_map: dict[tuple[str, str], dict] = {}
    for t in targets:
        if t["year"] == year:
            key = (t["quarter"], t["business_line"])
            target_map[key] = {
                "quarterly_target": t["quarterly_target"],
                "annual_target": t["annual_target"],
            }

    quarter_ranges = {
        "Q1": (date(year, 1, 1), date(year, 3, 31)),
        "Q2": (date(year, 4, 1), date(year, 6, 30)),
        "Q3": (date(year, 7, 1), date(year, 9, 30)),
        "Q4": (date(year, 10, 1), date(year, 12, 31)),
    }

    result = []
    for q_name, (q_start, q_end) in quarter_ranges.items():
        q_rows = []
        line_sums: dict[str, float] = {"q_done": 0.0, "a_done": 0.0, "q_target": 0.0, "a_target": 0.0}

        for line in QUARTERLY_LINES:
            if line == "合计":
                continue

            line_recs = _filter_by_revenue_line(receipts, line)
            # 季度完成金额：截止到 min(report_date, q_end)
            effective_end = min(report_date, q_end)
            if effective_end < q_start:
                q_done = 0.0
            else:
                q_done = _sum_amount(line_recs, q_start, effective_end)

            # 年累计完成金额
            a_done = _sum_amount(line_recs, date(year, 1, 1), min(report_date, date(year, 12, 31)))

            # 查找目标
            tgt = target_map.get((q_name, line), {})
            q_target = tgt.get("quarterly_target", 0.0)
            a_target = tgt.get("annual_target", 0.0)

            q_rows.append({
                "line": line,
                "quarterly_target": q_target,
                "quarterly_done": q_done,
                "q_diff": q_done - q_target,
                "q_progress": q_done / q_target if q_target else None,
                "annual_target": a_target,
                "annual_done": a_done,
                "a_diff": a_done - a_target,
                "a_progress": a_done / a_target if a_target else None,
            })

            # 累加合计（排除子项行和占位行）
            if line not in ("其中:新报数", "云上", "市场部"):
                line_sums["q_done"] += q_done
                line_sums["a_done"] += a_done
                line_sums["q_target"] += q_target
                line_sums["a_target"] += a_target

        # 合计行
        q_rows.append({
            "line": "合计",
            "quarterly_target": line_sums["q_target"],
            "quarterly_done": line_sums["q_done"],
            "q_diff": line_sums["q_done"] - line_sums["q_target"],
            "q_progress": line_sums["q_done"] / line_sums["q_target"] if line_sums["q_target"] else None,
            "annual_target": line_sums["a_target"],
            "annual_done": line_sums["a_done"],
            "a_diff": line_sums["a_done"] - line_sums["a_target"],
            "a_progress": line_sums["a_done"] / line_sums["a_target"] if line_sums["a_target"] else None,
        })

        result.append({"quarter": q_name, "rows": q_rows})

    return result


# ============== Excel 输出 ==============

def _write_comparison_section(ws, start_row: int, comparison: list[dict], report_date: date) -> int:
    """写入区域1：收款/开票同比环比对比"""
    cur_year = report_date.year
    prev_year = cur_year - 1
    cur_month = report_date.month

    # 标题
    ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=10)
    title_cell = ws.cell(start_row, 1, f"收款/开票同比环比对比（截至 {report_date.isoformat()}）")
    title_cell.font = TITLE_FONT_WHITE
    title_cell.fill = TITLE_FILL
    title_cell.alignment = Alignment(horizontal="center", vertical="center")

    # 单位行
    r = start_row + 1
    ws.cell(r, 10, "单位：万元")
    ws.cell(r, 10).font = Font(italic=True, size=9)

    # 表头
    r = start_row + 2
    headers = [
        "", "业务线",
        f"{prev_year}年同期累计", f"{cur_year}年累计", "年累计增长率",
        f"{prev_year}年{cur_month}月累计", f"{cur_year}年{cur_month}月累计", "月累计增长率",
        "上月累计收款", "月环比增长率",
    ]
    for col, h in enumerate(headers, 1):
        cell = ws.cell(r, col, h)
        _style_header(cell)

    # 数据行
    r += 1
    current_category = None
    for row_data in comparison:
        cat = row_data["category"]
        if cat != current_category:
            # 写分类标签（收款/开票）
            ws.merge_cells(start_row=r, start_column=1, end_row=r + len(BUSINESS_LINES) - 1, end_column=1)
            cat_cell = ws.cell(r, 1, cat)
            cat_cell.font = Font(bold=True)
            cat_cell.fill = SECTION_FILL
            cat_cell.alignment = Alignment(horizontal="center", vertical="center", text_rotation=90)
            cat_cell.border = THIN_BORDER
            current_category = cat

        line = row_data["line"]
        is_total = line in ("房讯通(合计)", "云上(合计)", "总计")
        fill = TOTAL_FILL if is_total else None

        ws.cell(r, 2, line)
        _style_cell(ws.cell(r, 2), fill=fill, align="left")

        ws.cell(r, 3, _wan(row_data["prev_year_ytd"]))
        _style_cell(ws.cell(r, 3), fmt="#,##0.00", fill=fill)

        ws.cell(r, 4, _wan(row_data["cur_year_ytd"]))
        _style_cell(ws.cell(r, 4), fmt="#,##0.00", fill=fill)

        rate = row_data["year_rate"]
        ws.cell(r, 5, rate if rate is not None else "—")
        _style_cell(ws.cell(r, 5), fmt=PCT_FORMAT if rate is not None else None, fill=fill)

        ws.cell(r, 6, _wan(row_data["prev_month_mtd"]))
        _style_cell(ws.cell(r, 6), fmt="#,##0.00", fill=fill)

        ws.cell(r, 7, _wan(row_data["cur_month_mtd"]))
        _style_cell(ws.cell(r, 7), fmt="#,##0.00", fill=fill)

        rate = row_data["month_rate"]
        ws.cell(r, 8, rate if rate is not None else "—")
        _style_cell(ws.cell(r, 8), fmt=PCT_FORMAT if rate is not None else None, fill=fill)

        ws.cell(r, 9, _wan(row_data["last_month_total"]))
        _style_cell(ws.cell(r, 9), fmt="#,##0.00", fill=fill)

        rate = row_data["mom_rate"]
        ws.cell(r, 10, rate if rate is not None else "—")
        _style_cell(ws.cell(r, 10), fmt=PCT_FORMAT if rate is not None else None, fill=fill)

        r += 1

    return r + 2


def _write_monthly_revenue_section(ws, start_row: int, monthly: list[dict], year: int) -> int:
    """写入区域2：营收战舰-月度收款"""
    # 标题
    ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=14)
    title_cell = ws.cell(start_row, 1, f"营收战舰-月度收款（{year}年）")
    title_cell.font = TITLE_FONT_WHITE
    title_cell.fill = TITLE_FILL
    title_cell.alignment = Alignment(horizontal="center", vertical="center")

    r = start_row + 1
    ws.cell(r, 14, "单位：万元")
    ws.cell(r, 14).font = Font(italic=True, size=9)

    # 表头
    r = start_row + 2
    headers = ["业务线"] + [f"{m}月" for m in range(1, 13)] + ["年收款累计"]
    for col, h in enumerate(headers, 1):
        cell = ws.cell(r, col, h)
        _style_header(cell)

    # 数据行
    r += 1
    for row_data in monthly:
        line = row_data["line"]
        is_total = line == "合计"
        fill = TOTAL_FILL if is_total else None

        ws.cell(r, 1, line)
        _style_cell(ws.cell(r, 1), fill=fill, align="left")

        for m in range(1, 13):
            ws.cell(r, m + 1, _wan(row_data["months"].get(m, 0.0)))
            _style_cell(ws.cell(r, m + 1), fmt="#,##0.00", fill=fill)

        ws.cell(r, 14, _wan(row_data["year_total"]))
        _style_cell(ws.cell(r, 14), fmt="#,##0.00", fill=fill)

        r += 1

    return r + 2


def _quarter_time_note(report_date: date, q_name: str) -> str:
    """生成季度时间进度注释，如：注：二季度时间已过18.68%,本年时间已过29.32%"""
    year = report_date.year
    quarter_ranges = {
        "Q1": (date(year, 1, 1), date(year, 3, 31)),
        "Q2": (date(year, 4, 1), date(year, 6, 30)),
        "Q3": (date(year, 7, 1), date(year, 9, 30)),
        "Q4": (date(year, 10, 1), date(year, 12, 31)),
    }
    q_labels = {"Q1": "一季度", "Q2": "二季度", "Q3": "三季度", "Q4": "四季度"}
    q_start, q_end = quarter_ranges[q_name]
    q_total_days = (q_end - q_start).days + 1
    q_elapsed = (report_date - q_start).days + 1
    q_pct = round(q_elapsed / q_total_days * 100, 2)

    year_start = date(year, 1, 1)
    year_end = date(year, 12, 31)
    year_total_days = (year_end - year_start).days + 1
    year_elapsed = (report_date - year_start).days + 1
    year_pct = round(year_elapsed / year_total_days * 100, 2)

    return f"注：{q_labels[q_name]}时间已过{q_pct}%,本年时间已过{year_pct}%"


def _write_quarterly_section(ws, start_row: int, quarterly: list[dict], year: int, report_date: date) -> int:
    """写入区域3：季度营收完成情况"""
    # 总标题
    ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=9)
    title_cell = ws.cell(start_row, 1, f"季度营收完成情况（{year}年）")
    title_cell.font = TITLE_FONT_WHITE
    title_cell.fill = TITLE_FILL
    title_cell.alignment = Alignment(horizontal="center", vertical="center")

    r = start_row + 1
    ws.cell(r, 9, "单位：万元")
    ws.cell(r, 9).font = Font(italic=True, size=9)

    r = start_row + 2

    for q_data in quarterly:
        q_name = q_data["quarter"]

        # 季度小标题
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=9)
        q_cell = ws.cell(r, 1, q_name)
        q_cell.font = Font(bold=True, size=11)
        q_cell.fill = SECTION_FILL
        q_cell.alignment = Alignment(horizontal="center", vertical="center")
        r += 1

        # 表头
        headers = [
            "业务线", "季度目标", "季度完成金额", "季差额", "季进度",
            "年度目标", "年累计完成金额", "年差额", "年进度",
        ]
        for col, h in enumerate(headers, 1):
            cell = ws.cell(r, col, h)
            _style_header(cell)
        r += 1

        # 数据行
        for row_data in q_data["rows"]:
            line = row_data["line"]
            is_total = line == "合计"
            fill = TOTAL_FILL if is_total else None

            ws.cell(r, 1, line)
            _style_cell(ws.cell(r, 1), fill=fill, align="left")

            ws.cell(r, 2, _wan(row_data["quarterly_target"]))
            _style_cell(ws.cell(r, 2), fmt="#,##0.00", fill=fill)

            ws.cell(r, 3, _wan(row_data["quarterly_done"]))
            _style_cell(ws.cell(r, 3), fmt="#,##0.00", fill=fill)

            ws.cell(r, 4, _wan(row_data["q_diff"]))
            _style_cell(ws.cell(r, 4), fmt="#,##0.00", fill=fill)

            prog = row_data["q_progress"]
            ws.cell(r, 5, prog if prog is not None else "—")
            _style_cell(ws.cell(r, 5), fmt=PCT_FORMAT if prog is not None else None, fill=fill)

            ws.cell(r, 6, _wan(row_data["annual_target"]))
            _style_cell(ws.cell(r, 6), fmt="#,##0.00", fill=fill)

            ws.cell(r, 7, _wan(row_data["annual_done"]))
            _style_cell(ws.cell(r, 7), fmt="#,##0.00", fill=fill)

            ws.cell(r, 8, _wan(row_data["a_diff"]))
            _style_cell(ws.cell(r, 8), fmt="#,##0.00", fill=fill)

            prog = row_data["a_progress"]
            ws.cell(r, 9, prog if prog is not None else "—")
            _style_cell(ws.cell(r, 9), fmt=PCT_FORMAT if prog is not None else None, fill=fill)

            r += 1

        # 注释行
        r += 1
        note = _quarter_time_note(report_date, q_name)
        ws.cell(r, 1, note)
        ws.cell(r, 1).font = Font(italic=True, size=9, color="666666")
        r += 3  # 季度间间隔3行

    return r


def export_excel(
    comparison: list[dict],
    monthly: list[dict],
    quarterly: list[dict],
    report_date: date,
    output_path: Path,
) -> None:
    """导出格式化Excel"""
    wb = Workbook()
    ws = wb.active
    ws.title = "开票收款对比表"
    ws.sheet_view.showGridLines = True

    # 区域1：同比环比对比
    next_row = _write_comparison_section(ws, 1, comparison, report_date)
    next_row = max(next_row, next_row) + 1  # 确保至少3行间隔（_write_comparison_section已+2）

    # 区域2：营收战舰-月度收款
    next_row = _write_monthly_revenue_section(ws, next_row, monthly, report_date.year)
    next_row += 1  # 确保至少3行间隔

    # 区域3：季度营收完成情况
    _write_quarterly_section(ws, next_row, quarterly, report_date.year, report_date)

    # 列宽调整
    ws.column_dimensions["A"].width = 10
    ws.column_dimensions["B"].width = 16
    for col in range(3, 15):
        ws.column_dimensions[get_column_letter(col)].width = 14

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


# ============== 主函数 ==============

def generate_comparison_report(report_date: date = None, output_path: str = None) -> Path:
    """
    生成开票收款对比表（供外部调用）

    参数:
        report_date: 报表日期，默认当天
        output_path: 输出文件路径，默认 output/开票收款对比表_YYYY-MM-DD.xlsx
    返回:
        生成的Excel文件路径
    """
    if report_date is None:
        report_date = date.today()

    cur_year = report_date.year
    print(f"报表日期: {report_date.isoformat()}")
    print(f"当前年份: {cur_year}，对比年份: {cur_year - 1}")

    # 加载配置
    mapping_cfg = get_field_mapping()
    app_token = mapping_cfg.get("feishu", {}).get("app_token", "")
    api = FeishuAPI()

    # 加载假设表
    print("\n正在从飞书读取数据...")
    assumption_map = build_assumption_map(api, app_token, mapping_cfg)
    print(f"  假设表映射: {len(assumption_map)} 条")

    # 加载当年数据
    print(f"  加载 {cur_year} 年数据...")
    cur_invoices, cur_receipts = load_records_for_year(
        api, app_token, mapping_cfg, assumption_map,
        invoice_key="invoice_report", receipt_key="receipt",
    )
    print(f"    开票: {len(cur_invoices)} 条, 收款: {len(cur_receipts)} 条")

    # 加载去年数据（从本地Excel读取，2025年数据固定不变）
    print(f"  加载 {cur_year - 1} 年数据（从Excel）...")
    cur_invoices_prev, cur_receipts_prev = load_2025_from_excel()
    print(f"    开票: {len(cur_invoices_prev)} 条, 收款: {len(cur_receipts_prev)} 条")

    # 加载季度目标
    print("  加载季度目标...")
    targets = load_quarterly_targets(api, app_token, mapping_cfg)
    print(f"    目标: {len(targets)} 条")

    # 计算
    print("\n正在计算...")
    comparison = compute_comparison(cur_invoices, cur_receipts, cur_invoices_prev, cur_receipts_prev, report_date)
    monthly = compute_monthly_revenue(cur_receipts, cur_year)
    quarterly = compute_quarterly_completion(cur_receipts, targets, cur_year, report_date)

    # 确定输出路径
    if output_path:
        out = Path(output_path)
    else:
        report_config = get_report_config()
        output_dir = report_config.get("comparison_output_dir") or report_config.get("output_dir", str(SCRIPT_DIR.parent / "output"))
        out = Path(output_dir) / f"开票收款对比表_{report_date.isoformat()}.xlsx"

    print(f"\n正在导出Excel: {out}")
    export_excel(comparison, monthly, quarterly, report_date, out)
    print(f"完成! 文件已保存: {out}")
    return out


def main():
    parser = argparse.ArgumentParser(description="生成开票收款对比表")
    parser.add_argument("--date", type=str, default=None, help="报表日期 (YYYY-MM-DD)，默认当天")
    parser.add_argument("--output", type=str, default=None, help="输出文件路径")
    args = parser.parse_args()

    report_date = datetime.strptime(args.date, "%Y-%m-%d").date() if args.date else None
    generate_comparison_report(report_date=report_date, output_path=args.output)


if __name__ == "__main__":
    main()
