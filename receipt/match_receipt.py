# -*- coding: utf-8 -*-
"""
收款匹配脚本（飞书多维表格版本）

功能：
1. 读取 Excel 收款明细
2. 在开票明细表中匹配对应记录
3. 更新"剩余未收回金额"字段

匹配规则（只接受一对一匹配）：
- 一笔收款 ↔ 一笔开票 = 成功
- 一笔收款 ↔ 多笔开票 = 报错 MULTIPLE_INVOICE
- 多笔收款 ↔ 一笔开票 = 报错 ALREADY_MATCHED
- 无法匹配 = 报错 NO_MATCH
"""

import sys
import os
import re
from datetime import datetime

script_dir = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(script_dir, "..", "shared"))

from feishu_api import FeishuAPI, get_feishu_credentials, get_bitable_config, get_config, get_field_mapping


# ============== 字段值解析函数（复用 match_invoice_bitable.py） ==============

def get_field_value(fields: dict, field_name: str):
    """
    从飞书多维表格字段中提取值

    飞书返回的字段值可能是：
    - 纯文本: "xxx"
    - 数字: 123 或 123.45
    - 字典: {"text": "xxx", "type": "text"}
    - 列表: ["xxx"] 或 [{"text": "xxx", "type": "text"}]
    """
    value = fields.get(field_name)

    if value is None:
        return ""

    if isinstance(value, (int, float)):
        return value

    if isinstance(value, str):
        return value.strip()

    if isinstance(value, dict):
        return value.get("text", "")

    if isinstance(value, list):
        if len(value) == 0:
            return ""
        first = value[0]
        if isinstance(first, dict):
            return first.get("text", "")
        if isinstance(first, str):
            return first.strip()
        return first

    return str(value)


def get_text_value(fields: dict, field_name: str) -> str:
    """获取文本字段值"""
    value = get_field_value(fields, field_name)
    return str(value) if value else ""


def get_number_value(fields: dict, field_name: str) -> float:
    """获取数字字段值"""
    value = get_field_value(fields, field_name)
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        try:
            clean = value.replace(",", "").replace("¥", "").replace("￥", "").replace("元", "").strip()
            return float(clean)
        except:
            return 0
    return 0


def format_amount_with_comma(amount):
    """格式化金额，添加千分位"""
    if amount is None or amount == 0:
        return ""
    try:
        return f"{float(amount):,.2f}"
    except:
        return str(amount)


# ============== 公司名称匹配（复用） ==============

def company_name_match(table_company, receipt_company):
    """
    公司名称匹配

    匹配规则：
    1. 精准匹配
    2. 包含匹配（一方包含另一方）
    3. 核心名称匹配（去掉"股份有限公司"等后缀后比较）
    """
    if not table_company or not receipt_company:
        return False

    table_name = str(table_company).strip()
    receipt_name = str(receipt_company).strip()

    # 1. 精准匹配
    if table_name == receipt_name:
        return True

    # 2. 包含匹配
    if table_name in receipt_name or receipt_name in table_name:
        return True

    # 3. 核心名称匹配
    suffixes = ["股份有限公司", "有限公司", "有限责任公司", "分公司", "支行", "分行"]
    table_core = table_name
    receipt_core = receipt_name

    for suffix in suffixes:
        if table_core.endswith(suffix):
            table_core = table_core[:-len(suffix)]
        if receipt_core.endswith(suffix):
            receipt_core = receipt_core[:-len(suffix)]

    if table_core == receipt_core:
        return True

    if table_core in receipt_core or receipt_core in table_core:
        return True

    return False


# ============== 收款记录解析 ==============

def parse_receipt_excel(excel_path: str) -> list:
    """
    解析收款明细 Excel 文件

    Excel 格式：
    | 收款公司 | 客户公司 | 收款金额 | 收款时间 |
    | 房讯通   | 中国银行 | 50000    | 2026-04-15 |

    返回：
        list[dict]: [{"收款公司": "xxx", "客户公司": "xxx", "收款金额": 50000, "收款时间": "2026-04-15"}, ...]
    """
    try:
        import pandas as pd
    except ImportError:
        return [], "缺少 pandas 库，请执行 pip install pandas"

    if not os.path.exists(excel_path):
        return [], f"文件不存在: {excel_path}"

    try:
        df = pd.read_excel(excel_path)
    except Exception as e:
        return [], f"读取 Excel 失败: {str(e)}"

    # 检查必需列
    required_columns = ["收款公司", "客户公司", "收款金额", "收款时间"]
    missing_columns = [col for col in required_columns if col not in df.columns]

    if missing_columns:
        return [], f"Excel 缺少必需列: {', '.join(missing_columns)}"

    # 解析每行记录
    receipts = []
    for idx, row in df.iterrows():
        receipt = {
            "收款公司": str(row["收款公司"]).strip() if pd.notna(row["收款公司"]) else "",
            "客户公司": str(row["客户公司"]).strip() if pd.notna(row["客户公司"]) else "",
            "收款金额": parse_amount_value(row["收款金额"]),
            "收款时间": parse_date_value(row["收款时间"]),
            "row_index": idx + 2,  # Excel 行号（从第2行开始）
        }

        # 跳过空行
        if not receipt["收款公司"] or not receipt["客户公司"] or receipt["收款金额"] == 0:
            continue

        receipts.append(receipt)

    return receipts, ""


def parse_amount_value(value):
    """解析金额值（兼容各种格式）"""
    if value is None:
        return 0
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        clean = value.replace(",", "").replace("¥", "").replace("￥", "").replace("元", "").strip()
        try:
            return float(clean)
        except:
            return 0
    return 0


def parse_date_value(value):
    """解析日期值"""
    if value is None:
        return ""

    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d")

    if isinstance(value, str):
        # 尝试解析各种日期格式
        value = value.strip()
        formats = ["%Y-%m-%d", "%Y/%m/%d", "%Y年%m月%d日", "%m/%d/%Y"]
        for fmt in formats:
            try:
                dt = datetime.strptime(value, fmt)
                return dt.strftime("%Y-%m-%d")
            except:
                pass
        return value

    return str(value)


# ============== 收款匹配算法 ==============

class ReceiptMatchResult:
    """收款匹配结果"""

    # 匹配状态
    SUCCESS = "SUCCESS"
    MULTIPLE_INVOICE = "MULTIPLE_INVOICE"  # 一笔收款匹配多笔开票
    ALREADY_MATCHED = "ALREADY_MATCHED"    # 开票记录已被收款
    NO_MATCH = "NO_MATCH"                  # 无法匹配


def build_pending_pool(records: list, receipt_company: str) -> list:
    """
    第一层：筛选待匹配池

    条件：
    1. 剩余未收回金额 > 0
    2. 签约公司 = 收款公司（包含匹配）
    """
    pending_pool = []

    for record in records:
        fields = record.get("fields", {})

        # 检查剩余未收回金额（使用正确的字段名）
        remaining_amount = get_number_value(fields, "剩余未收回金额")
        if remaining_amount <= 0:
            continue

        # 检查签约公司（收款公司）
        sign_company = get_text_value(fields, "签约公司")

        # 简化匹配：包含关系即可
        if sign_company and receipt_company:
            if sign_company in receipt_company or receipt_company in sign_company:
                pending_pool.append(record)

    return pending_pool


def match_receipt_to_invoice(receipt: dict, pending_pool: list, amount_tolerance: float = 0.01) -> dict:
    """
    第二层 + 第三层：公司名称匹配 + 金额匹配

    返回：
        {
            "status": "SUCCESS" | "MULTIPLE_INVOICE" | "ALREADY_MATCHED" | "NO_MATCH",
            "matched_record": record,  # 仅 SUCCESS 时有值
            "matched_records": list,   # 仅 MULTIPLE_INVOICE 时有值
            "similar_records": list,   # 仅 NO_MATCH 时有值
            "message": str,
        }
    """
    receipt_company = receipt["客户公司"]
    receipt_amount = receipt["收款金额"]

    # 第二层：公司名称匹配
    company_matched = []
    for record in pending_pool:
        fields = record.get("fields", {})
        invoice_company = get_text_value(fields, "公司名称")

        if company_name_match(invoice_company, receipt_company):
            company_matched.append(record)

    if not company_matched:
        # 无匹配：返回相似的开票池（按公司名称相似度排序）
        similar_records = find_similar_records(pending_pool, receipt_company, receipt_amount)
        return {
            "status": ReceiptMatchResult.NO_MATCH,
            "matched_record": None,
            "matched_records": [],
            "similar_records": similar_records[:10],  # 最多返回10条
            "message": f"未找到公司名称匹配 '{receipt_company}' 的开票记录",
        }

    # 第三层：金额匹配（寻找金额相等或接近的记录）
    amount_matched = []
    for record in company_matched:
        fields = record.get("fields", {})
        invoice_amount = get_number_value(fields, "开票金额")
        remaining_amount = get_number_value(fields, "剩余未收回金额")

        # 金额匹配：收款金额 == 剩余未收回金额（或开票金额）
        # 允许 1% 误差
        target_amount = remaining_amount if remaining_amount > 0 else invoice_amount
        diff = abs(receipt_amount - target_amount)

        if diff <= receipt_amount * amount_tolerance:
            amount_matched.append(record)

    if len(amount_matched) == 0:
        # 无金额匹配
        similar_records = company_matched[:10]
        return {
            "status": ReceiptMatchResult.NO_MATCH,
            "matched_record": None,
            "matched_records": [],
            "similar_records": similar_records,
            "message": f"公司名称匹配但金额不匹配：收款金额 {receipt_amount:,.2f}",
        }

    if len(amount_matched) == 1:
        # 一对一匹配：成功
        return {
            "status": ReceiptMatchResult.SUCCESS,
            "matched_record": amount_matched[0],
            "matched_records": [],
            "similar_records": [],
            "message": f"匹配成功",
        }

    # 多笔匹配：报错
    return {
        "status": ReceiptMatchResult.MULTIPLE_INVOICE,
        "matched_record": None,
        "matched_records": amount_matched,
        "similar_records": [],
        "message": f"匹配到 {len(amount_matched)} 笔开票记录",
    }


def find_similar_records(pending_pool: list, company_name: str, amount: float) -> list:
    """
    查找相似的开票记录（用于报错提示）

    按：
    1. 公司名称相似度
    2. 金额接近程度
    """
    similar = []

    for record in pending_pool:
        fields = record.get("fields", {})
        invoice_company = get_text_value(fields, "公司名称") or get_text_value(fields, "客户名称")
        invoice_amount = get_number_value(fields, "开票金额")
        remaining_amount = get_number_value(fields, "剩余未收回金额")

        # 计算相似度分数
        score = 0

        # 公司名称相似度
        if invoice_company:
            if company_name.lower() in invoice_company.lower():
                score += 50
            elif invoice_company.lower() in company_name.lower():
                score += 50

            # 核心名称匹配
            core1 = strip_company_suffix(company_name)
            core2 = strip_company_suffix(invoice_company)
            if core1 and core2 and (core1 in core2 or core2 in core1):
                score += 30

        # 金额接近程度
        target_amount = remaining_amount if remaining_amount > 0 else invoice_amount
        if target_amount > 0 and amount > 0:
            diff_ratio = abs(amount - target_amount) / max(amount, target_amount)
            if diff_ratio < 0.1:  # 10%以内
                score += 40 - int(diff_ratio * 100)

        if score > 0:
            similar.append((score, record))

    # 按分数排序
    similar.sort(key=lambda x: -x[0])
    return [r for _, r in similar]


def strip_company_suffix(company_name: str) -> str:
    """去掉公司名称后缀"""
    suffixes = ["股份有限公司", "有限公司", "有限责任公司", "分公司", "支行", "分行"]
    result = company_name.strip()
    for suffix in suffixes:
        if result.endswith(suffix):
            result = result[:-len(suffix)]
    return result


# ============== 收款明细表记录构建 ==============

def build_receipt_record(invoice_fields: dict, receipt: dict) -> dict:
    """
    从匹配到的开票记录 + 收款Excel信息，组合生成收款明细表记录

    Args:
        invoice_fields: 匹配到的开票记录 fields
        receipt: 收款Excel行 {"客户公司", "收款公司", "收款金额", "收款时间"}

    Returns:
        dict: 收款明细表的 fields（可直接传给 bitable_batch_create_records）
    """
    receipt_amount = receipt["收款金额"]

    # 解析收款时间为年/月/日（数字类型）
    receipt_date_str = receipt["收款时间"]
    receipt_year, receipt_month, receipt_day = None, None, None
    if receipt_date_str:
        try:
            dt = datetime.strptime(receipt_date_str, "%Y-%m-%d")
            receipt_year = dt.year
            receipt_month = dt.month
            receipt_day = dt.day
        except ValueError:
            pass

    record = {
        "项目类型": get_text_value(invoice_fields, "项目类型"),
        "签单人": get_text_value(invoice_fields, "签单人"),
        "所属区域": get_text_value(invoice_fields, "所属区域"),
        "收款年份": receipt_year,
        "月": receipt_month,
        "日": receipt_day,
        "公司名称": get_text_value(invoice_fields, "公司名称"),
        "合同编号": get_text_value(invoice_fields, "合同编号"),
        "业务类型": get_text_value(invoice_fields, "业务类型"),
        "主营业务": get_text_value(invoice_fields, "主营业务"),
        "产品类型": get_text_value(invoice_fields, "产品类型"),
        "新签对象": get_text_value(invoice_fields, "新签对象"),
        "收款金额": receipt_amount,
        "销售收入": receipt_amount,
        "签约公司": get_text_value(invoice_fields, "签约公司"),
        "归属公司": get_text_value(invoice_fields, "签约公司"),
        "开票日期": get_field_value(invoice_fields, "开票日期"),
        "收入（万元）": round(receipt_amount / 10000, 4),
    }

    # 移除空值字段，避免写入空字符串覆盖默认值
    return {k: v for k, v in record.items() if v not in (None, "")}


# ============== 报错信息格式化 ==============

def format_error_multiple_invoice(receipt: dict, matched_records: list) -> str:
    """格式化 MULTIPLE_INVOICE 报错信息"""
    lines = []
    lines.append("⚠ [多条匹配] 请人工确认：")
    lines.append("")
    lines.append("收款信息：")
    lines.append(f"  客户公司：{receipt['客户公司']}")
    lines.append(f"  收款金额：{receipt['收款金额']:,.2f}元")
    lines.append(f"  收款时间：{receipt['收款时间']}")
    lines.append("")
    lines.append(f"匹配到的开票记录（共{len(matched_records)}条）：")

    # 表头
    lines.append("  序号 | 公司名称 | 开票金额 | 开票日期 | 剩余未收回")

    for i, record in enumerate(matched_records):
        fields = record.get("fields", {})
        seq = get_text_value(fields, "序号") or str(i + 1)
        company = get_text_value(fields, "公司名称") or get_text_value(fields, "客户名称")
        amount = get_number_value(fields, "开票金额")
        date = get_text_value(fields, "开票申请时间") or get_text_value(fields, "开票日期")
        remaining = get_number_value(fields, "剩余未收回金额")

        lines.append(f"  {seq} | {company} | {amount:,.2f} | {date} | {remaining:,.2f}")

    lines.append("")
    lines.append("建议：请检查是否需要拆分收款记录，或在开票表中合并记录")

    return "\n".join(lines)


def format_error_already_matched(receipt: dict, matched_record: dict, matched_receipt_info: dict) -> str:
    """格式化 ALREADY_MATCHED 报错信息"""
    lines = []
    lines.append("⚠ [已收款] 该开票记录已有收款匹配：")
    lines.append("")
    lines.append("开票记录：")

    fields = matched_record.get("fields", {})
    seq = get_text_value(fields, "序号") or ""
    company = get_text_value(fields, "公司名称") or get_text_value(fields, "客户名称")
    amount = get_number_value(fields, "开票金额")
    remaining = get_number_value(fields, "剩余未收回金额")

    lines.append(f"  序号：{seq}")
    lines.append(f"  公司名称：{company}")
    lines.append(f"  开票金额：{amount:,.2f}元")
    lines.append(f"  剩余未收回：{remaining:,.2f}元（已完全收款）")

    lines.append("")
    lines.append("已匹配收款：")
    lines.append(f"  收款公司：{matched_receipt_info.get('收款公司', '')}")
    lines.append(f"  收款金额：{matched_receipt_info.get('收款金额', 0):,.2f}元")
    lines.append(f"  收款时间：{matched_receipt_info.get('收款时间', '')}")

    lines.append("")
    lines.append("建议：请检查是否重复录入收款")

    return "\n".join(lines)


def format_error_no_match(receipt: dict, similar_records: list) -> str:
    """格式化 NO_MATCH 报错信息"""
    lines = []
    lines.append("⚠ [无匹配] 未找到对应的开票记录：")
    lines.append("")
    lines.append("收款信息：")
    lines.append(f"  客户公司：{receipt['客户公司']}")
    lines.append(f"  收款金额：{receipt['收款金额']:,.2f}元")
    lines.append(f"  收款时间：{receipt['收款时间']}")
    lines.append("")

    if similar_records:
        lines.append(f"相似公司的开票池（共{len(similar_records)}条）：")
        lines.append("  序号 | 公司名称 | 开票金额 | 开票日期 | 剩余未收回")

        for i, record in enumerate(similar_records):
            fields = record.get("fields", {})
            seq = get_text_value(fields, "序号") or str(i + 1)
            company = get_text_value(fields, "公司名称") or get_text_value(fields, "客户名称")
            amount = get_number_value(fields, "开票金额")
            date = get_text_value(fields, "开票申请时间") or get_text_value(fields, "开票日期")
            remaining = get_number_value(fields, "剩余未收回金额")

            lines.append(f"  {seq} | {company} | {amount:,.2f} | {date} | {remaining:,.2f}")

    lines.append("")
    lines.append("建议：")
    lines.append("  1. 检查客户公司名称是否正确")
    lines.append("  2. 检查是否有漏开票的情况")
    lines.append("  3. 检查金额是否一致")

    return "\n".join(lines)


def format_success_summary(success_count: int, success_details: list) -> str:
    """格式化成功匹配汇总"""
    lines = []
    lines.append(f"✓ 成功匹配 {success_count} 条收款记录：")
    lines.append("")

    for detail in success_details:
        lines.append(f"  {detail['receipt']['客户公司']} → {detail['invoice_company']}")
        lines.append(f"    收款金额：{detail['receipt']['收款金额']:,.2f}元")
        lines.append(f"    剩余未收回：{detail['old_remaining']:,.2f} → {detail['new_remaining']:,.2f}")

    return "\n".join(lines)


# ============== 主处理流程 ==============

def process_receipts(excel_path: str, api: FeishuAPI = None):
    """
    处理收款明细 Excel 的完整流程

    返回：
        {
            "success_count": int,
            "error_count": int,
            "success_details": list,
            "errors": list[dict],
        }
    """
    # 1. 解析 Excel
    receipts, error = parse_receipt_excel(excel_path)
    if error:
        return {"success_count": 0, "error_count": 0, "success_details": [], "errors": [{"type": "PARSE_ERROR", "message": error}]}

    if not receipts:
        return {"success_count": 0, "error_count": 0, "success_details": [], "errors": [{"type": "EMPTY_FILE", "message": "Excel 中没有有效的收款记录"}]}

    # 2. 创建 API 客户端
    if api is None:
        app_id, app_secret = get_feishu_credentials()
        if not app_id or not app_secret:
            return {"success_count": 0, "error_count": 0, "success_details": [], "errors": [{"type": "CONFIG_ERROR", "message": "飞书凭证未配置"}]}
        api = FeishuAPI(app_id, app_secret)

    # 3. 获取表格配置
    bitable_config = get_bitable_config()
    app_token = bitable_config.get("app_token", "")
    table_id = bitable_config.get("table_id", "")

    if not app_token or not table_id:
        return {"success_count": 0, "error_count": 0, "success_details": [], "errors": [{"type": "CONFIG_ERROR", "message": "缺少表格配置"}]}

    # 4. 读取开票明细表所有记录
    try:
        all_records = api.bitable_list_records(
            app_token=app_token,
            table_id=table_id,
            page_size=500
        )
    except Exception as e:
        return {"success_count": 0, "error_count": 0, "success_details": [], "errors": [{"type": "API_ERROR", "message": f"读取开票明细表失败: {str(e)}"}]}

    # 5. 获取金额容差配置
    config = get_config()
    tolerance_config = config.get("receipt_match", {})
    amount_tolerance = tolerance_config.get("amount_tolerance", 0.01)

    # 6. 遍历收款记录，执行匹配
    success_details = []
    errors = []
    updates = []  # 待更新的记录

    # 构建已收款记录的索引（用于检测 ALREADY_MATCHED）
    matched_invoice_ids = set()

    for receipt in receipts:
        # 第一层：筛选待匹配池
        pending_pool = build_pending_pool(all_records, receipt["收款公司"])

        # 第二层 + 第三层：匹配
        match_result = match_receipt_to_invoice(receipt, pending_pool, amount_tolerance)

        if match_result["status"] == ReceiptMatchResult.SUCCESS:
            matched_record = match_result["matched_record"]
            record_id = matched_record.get("record_id")

            # 检查是否已被匹配（ALREADY_MATCHED）
            if record_id in matched_invoice_ids:
                errors.append({
                    "type": ReceiptMatchResult.ALREADY_MATCHED,
                    "receipt": receipt,
                    "message": "该开票记录已被其他收款匹配",
                    "matched_record": matched_record,
                })
                continue

            # 收集成功记录
            fields = matched_record.get("fields", {})
            old_remaining = get_number_value(fields, "剩余未收回金额")
            new_remaining = old_remaining - receipt["收款金额"]

            success_details.append({
                "receipt": receipt,
                "record_id": record_id,
                "invoice_company": get_text_value(fields, "公司名称") or get_text_value(fields, "客户名称"),
                "invoice_fields": fields,
                "old_remaining": old_remaining,
                "new_remaining": new_remaining,
            })

            # 收集更新操作（包含收款金额和收款日期）
            # 收款日期字段已改为文本类型，直接写入日期字符串
            receipt_date = receipt["收款时间"] or ""

            updates.append({
                "record_id": record_id,
                "fields": {
                    "剩余未收回金额": new_remaining,
                    "剩余未收回金额（万）": round(new_remaining / 10000, 4),
                    "收款金额": receipt["收款金额"],
                    "收款日期": receipt_date,
                }
            })

            # 标记已匹配
            matched_invoice_ids.add(record_id)

            # ★ 同步更新内存中的剩余金额（防止重复匹配）
            for r in all_records:
                if r.get("record_id") == record_id:
                    # 更新为新的剩余金额（数字类型，方便后续筛选）
                    r["fields"]["剩余未收回金额"] = new_remaining

        elif match_result["status"] == ReceiptMatchResult.MULTIPLE_INVOICE:
            errors.append({
                "type": ReceiptMatchResult.MULTIPLE_INVOICE,
                "receipt": receipt,
                "matched_records": match_result["matched_records"],
                "message": match_result["message"],
            })

        elif match_result["status"] == ReceiptMatchResult.NO_MATCH:
            errors.append({
                "type": ReceiptMatchResult.NO_MATCH,
                "receipt": receipt,
                "similar_records": match_result["similar_records"],
                "message": match_result["message"],
            })

    # 7. 执行成功记录的批量更新
    if updates:
        try:
            api.bitable_batch_update_records(
                app_token=app_token,
                table_id=table_id,
                updates=updates
            )
        except Exception as e:
            # 批量更新失败，逐条更新
            for update in updates:
                try:
                    api.bitable_update_record(
                        app_token=app_token,
                        table_id=table_id,
                        record_id=update["record_id"],
                        fields=update["fields"]
                    )
                except Exception as e2:
                    # 标记更新失败的记录
                    for detail in success_details:
                        if detail["record_id"] == update["record_id"]:
                            errors.append({
                                "type": "UPDATE_ERROR",
                                "receipt": detail["receipt"],
                                "message": f"更新失败: {str(e2)}",
                            })
                            success_details.remove(detail)

    # 8. 写入收款明细表
    if success_details:
        try:
            mapping = get_field_mapping()
            receipt_table_id = mapping.get("receipt", {}).get("table_id", "")

            if receipt_table_id:
                receipt_records = []
                for detail in success_details:
                    record = build_receipt_record(detail["invoice_fields"], detail["receipt"])
                    receipt_records.append(record)

                api.bitable_batch_create_records(
                    app_token=app_token,
                    table_id=receipt_table_id,
                    records=receipt_records
                )
            else:
                print("⚠ 收款明细表 table_id 未配置，跳过写入收款明细表")
        except Exception as e:
            print(f"⚠ 写入收款明细表失败: {str(e)}（开票表已更新成功）")

    return {
        "success_count": len(success_details),
        "error_count": len(errors),
        "success_details": success_details,
        "errors": errors,
    }


def format_result_summary(result: dict) -> str:
    """格式化处理结果汇总"""
    lines = []
    lines.append("=" * 50)
    lines.append("收款匹配结果")
    lines.append("=" * 50)
    lines.append(f"成功匹配：{result['success_count']} 条")
    lines.append(f"匹配失败：{result['error_count']} 条")
    lines.append("")

    if result["success_count"] > 0:
        lines.append(format_success_summary(result["success_count"], result["success_details"]))
        lines.append("")

    if result["error_count"] > 0:
        # 按错误类型分组
        error_groups = {}
        for error in result["errors"]:
            error_type = error.get("type", "UNKNOWN")
            if error_type not in error_groups:
                error_groups[error_type] = []
            error_groups[error_type].append(error)

        for error_type, errors in error_groups.items():
            lines.append("")
            lines.append(f"--- {error_type} ({len(errors)}条) ---")

            for error in errors:
                receipt = error.get("receipt", {})

                if error_type == ReceiptMatchResult.MULTIPLE_INVOICE:
                    lines.append(format_error_multiple_invoice(receipt, error.get("matched_records", [])))

                elif error_type == ReceiptMatchResult.ALREADY_MATCHED:
                    lines.append(format_error_already_matched(receipt, error.get("matched_record", {}), receipt))

                elif error_type == ReceiptMatchResult.NO_MATCH:
                    lines.append(format_error_no_match(receipt, error.get("similar_records", [])))

                else:
                    lines.append(f"✗ {receipt.get('客户公司', '')} - {error.get('message', '')}")

                lines.append("")

    return "\n".join(lines)


# ============== 命令行入口 ==============

if __name__ == "__main__":
    import sys
    sys.stdout.reconfigure(encoding='utf-8')

    if len(sys.argv) < 2:
        print("使用方法：")
        print("  python match_receipt.py <收款明细Excel路径>")
        print("")
        print("Excel 格式要求：")
        print("  | 收款公司 | 客户公司 | 收款金额 | 收款时间 |")
        print("  | 房讯通   | 中国银行 | 50000    | 2026-04-15 |")
        sys.exit(1)

    excel_path = sys.argv[1]
    print(f"收款明细文件：{excel_path}")
    print()

    # 检查配置
    app_id, app_secret = get_feishu_credentials()
    bitable_config = get_bitable_config()

    if not app_id or not app_secret:
        print("⚠ 飞书凭证未配置")
        print("请在 .env 文件中设置 FEISHU_APP_ID 和 FEISHU_APP_SECRET")
        sys.exit(1)

    if not bitable_config.get("app_token") or not bitable_config.get("table_id"):
        print("⚠ 表格配置缺失")
        print("请在 .env 文件中设置 BITABLE_APP_TOKEN 和 INVOICE_TABLE_ID")
        sys.exit(1)

    # 执行匹配
    result = process_receipts(excel_path)
    print(format_result_summary(result))