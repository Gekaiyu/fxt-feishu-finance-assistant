# -*- coding: utf-8 -*-
"""
发票匹配与回填脚本（飞书多维表格版本）

功能：
1. 从发票 PDF 提取关键信息
2. 在多维表格中匹配待开票记录
3. 按比例拆分不含税金额和税额
4. 回填发票号码、开票日期等字段

配置从共享模块加载，支持跨机器迁移
"""

import sys
import os
import re
from datetime import datetime
from pathlib import Path

# 导入共享模块
SCRIPT_DIR = Path(__file__).parent
SHARED_DIR = SCRIPT_DIR.parent / "shared"
sys.path.insert(0, str(SHARED_DIR))

from feishu_api import FeishuAPI, get_feishu_credentials, get_bitable_config, get_config

try:
    import pdfplumber
except ImportError:
    pdfplumber = None

# 导入发票提取模块（同目录下）
import importlib.util
spec = importlib.util.spec_from_file_location("extract_invoice", SCRIPT_DIR / "extract_invoice.py")
if spec and spec.loader:
    extract_invoice_module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(extract_invoice_module)
    extract_from_pdf = extract_invoice_module.extract_from_pdf
else:
    extract_from_pdf = None


# ============== 字段值解析函数 ==============

def get_field_value(fields: dict, field_name: str):
    """从飞书多维表格字段中提取值"""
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


# ============== 发票提取函数（备用） ==============

def _extract_from_pdf_internal(pdf_path: str) -> tuple:
    """
    从发票 PDF 提取关键信息

    返回：
        tuple: (success: bool, message: str, invoice_info: dict)
    """
    if pdfplumber is None:
        return False, "缺少 pdfplumber 库，请运行 pip install pdfplumber 安装", {}

    if not os.path.exists(pdf_path):
        return False, f"文件不存在：{pdf_path}", {}

    try:
        with pdfplumber.open(pdf_path) as pdf:
            # 提取第一页文本
            text = ""
            for page in pdf.pages:
                text += page.extract_text() or ""

            invoice_info = {}

            # 提取发票号码（多种格式）
            invoice_no_match = re.search(r"发票号码[:：]?\s*(\d+)", text)
            if invoice_no_match:
                invoice_info["invoice_no"] = invoice_no_match.group(1)

            # 提取购买方名称（支持多种格式）
            # 格式1: "购买方名称：xxx" 或 "购买方：xxx"
            # 格式2: 电子发票 "购 名称：xxx 销 名称：yyy"（购买方和销售方在同一行）
            buyer_match = re.search(r"购买方[名称]?[:：]?\s*([^\n]+)", text)
            if not buyer_match:
                # 电子发票格式: "购 名称：xxx"（可能后跟"销 名称"）
                # 使用更精确的正则，匹配到"销"或行尾之前
                buyer_match = re.search(r"购\s*名称[:：]\s*(.+?)(?:\s+销\s*名称|\n|$)", text)
            if buyer_match:
                buyer_name = buyer_match.group(1).strip()
                # 清理可能的干扰字符
                buyer_name = re.split(r'\s+销\s*名称', buyer_name)[0].strip().replace(" ", "")
                invoice_info["buyer_name"] = buyer_name

            # 提取价税合计（支持多种格式）
            # 格式1: "价税合计：¥50000.00"
            # 格式2: 电子发票 "价税合计（大写）xxx（小写）¥50000.00"
            total_match = re.search(r"价税合计[:：]?\s*[¥￥]?\s*([\d,]+\.?\d*)", text)
            if not total_match:
                # 电子发票格式: （小写）¥50000.00
                total_match = re.search(r"（小写）[¥￥]?\s*([\d,]+\.?\d*)", text)
            if total_match:
                amount_str = total_match.group(1).replace(",", "")
                invoice_info["total_amount"] = float(amount_str)

            # 提取不含税金额（支持多种格式）
            # 格式1: "不含税金额：¥xxx"
            # 格式2: 电子发票表格 "合 计 ¥47169.81 ¥2830.19"
            ex_tax_match = re.search(r"不含税金额[:：]?\s*[¥￥]?\s*([\d,]+\.?\d*)", text)
            if not ex_tax_match:
                # 电子发票格式: 从合计行提取第一个金额
                ex_tax_match = re.search(r"合\s*计\s*[¥￥]?\s*([\d,]+\.?\d*)", text)
            if ex_tax_match:
                amount_str = ex_tax_match.group(1).replace(",", "")
                invoice_info["ex_tax_amount"] = float(amount_str)

            # 提取税额（支持多种格式）
            # 格式1: "税额：¥xxx"
            # 格式2: 电子发票表格 "合 计 ¥47169.81 ¥2830.19" 中的第二个金额
            tax_match = re.search(r"税额[:：]?\s*[¥￥]?\s*([\d,]+\.?\d*)", text)
            if not tax_match:
                # 电子发票格式: 从合计行提取第二个金额
                tax_match = re.search(r"合\s*计\s*[¥￥]?\s*[\d,]+\.?\d*\s*[¥￥]?\s*([\d,]+\.?\d*)", text)
            if tax_match:
                amount_str = tax_match.group(1).replace(",", "")
                invoice_info["tax_amount"] = float(amount_str)

            # 提取开票日期
            date_match = re.search(r"开票日期[:：]?\s*(\d{4}年\d{1,2}月\d{1,2}日)", text)
            if date_match:
                date_str = date_match.group(1)
                invoice_info["invoice_date"] = datetime.strptime(date_str, "%Y年%m月%d日")
            else:
                date_match = re.search(r"开票日期[:：]?\s*(\d{4}-\d{1,2}-\d{1,2})", text)
                if date_match:
                    invoice_info["invoice_date"] = datetime.strptime(date_match.group(1), "%Y-%m-%d")

            if not invoice_info.get("invoice_no") or not invoice_info.get("total_amount"):
                return False, "无法从PDF提取关键信息（发票号码、价税合计）", invoice_info

            return True, "发票信息提取成功", invoice_info

    except Exception as e:
        return False, f"PDF解析失败：{str(e)}", {}


# ============== 匹配与回填逻辑 ==============

def company_name_match(table_company, invoice_company):
    """公司名称匹配"""
    if not table_company or not invoice_company:
        return False

    table_name = str(table_company).strip()
    invoice_name = str(invoice_company).strip()

    if table_name == invoice_name:
        return True

    if table_name in invoice_name or invoice_name in table_name:
        return True

    suffixes = ["股份有限公司", "有限公司", "有限责任公司", "分公司", "支行", "分行"]
    table_core = table_name
    invoice_core = invoice_name

    for suffix in suffixes:
        if table_core.endswith(suffix):
            table_core = table_core[:-len(suffix)]
        if invoice_core.endswith(suffix):
            invoice_core = invoice_core[:-len(suffix)]

    if table_core == invoice_core:
        return True

    if table_core in invoice_core or invoice_core in table_core:
        return True

    return False


def find_matching_records(records, invoice_info):
    """三层匹配算法"""
    config = get_config()
    tolerance_config = config.get("invoice_match", {})
    amount_tolerance = tolerance_config.get("amount_match_tolerance", 0.01)

    buyer_name = invoice_info.get("buyer_name", "")
    total_amount = invoice_info.get("total_amount", 0)

    if not buyer_name:
        return [], "发票信息缺少购买方名称"

    if not total_amount:
        return [], "发票信息缺少价税合计金额"

    pending_records = []
    for r in records:
        fields = r.get("fields", {})
        invoice_no = get_text_value(fields, "发票号码")
        if not invoice_no:
            pending_records.append(r)

    if not pending_records:
        return [], "多维表格中没有待开票记录"

    company_matched = []
    for record in pending_records:
        fields = record.get("fields", {})
        company_name = get_text_value(fields, "公司名称")
        if company_name_match(company_name, buyer_name):
            company_matched.append(record)

    if not company_matched:
        pending_companies = []
        for r in pending_records[:10]:
            fields = r.get("fields", {})
            pending_companies.append(get_text_value(fields, "公司名称"))
        return [], f"未找到公司名称匹配 '{buyer_name}' 的待开票记录\n待开票公司：{', '.join(pending_companies)}"

    total_invoice_amount = 0
    for r in company_matched:
        fields = r.get("fields", {})
        amount = get_number_value(fields, "开票金额")
        total_invoice_amount += amount

    amount_diff = abs(total_invoice_amount - total_amount)

    if amount_diff > total_amount * amount_tolerance:
        amount_details = []
        for r in company_matched:
            fields = r.get("fields", {})
            amount_details.append(
                f"{get_text_value(fields, '公司名称')} | {get_text_value(fields, '产品类型')} | {get_number_value(fields, '开票金额')}"
            )
        return [], f"金额不匹配：表格合计 {total_invoice_amount:,.2f}，发票 {total_amount:,.2f}\n明细：\n" + "\n".join(amount_details)

    message = f"匹配成功：找到 {len(company_matched)} 条记录，金额合计 {total_invoice_amount:,.2f}"

    return company_matched, message


def format_amount_with_comma(amount):
    """格式化金额，添加千分位"""
    if amount is None or amount == 0:
        return ""
    try:
        return f"{float(amount):,.2f}"
    except:
        return str(amount)


def fill_invoice_info(api: FeishuAPI, records: list, invoice_info: dict, app_token: str, table_id: str):
    """回填发票信息"""
    invoice_no = invoice_info.get("invoice_no", "")
    invoice_date = invoice_info.get("invoice_date")
    ex_tax_amount = invoice_info.get("ex_tax_amount", 0)
    tax_amount = invoice_info.get("tax_amount", 0)

    total_invoice_amount = 0
    for r in records:
        fields = r.get("fields", {})
        total_invoice_amount += get_number_value(fields, "开票金额")

    result = {"rows_filled": 0, "invoice_no": invoice_no, "details": [], "errors": []}

    updates = []

    # 第一轮：计算每条记录拆分金额（保留两位小数）
    row_values = []
    for record in records:
        fields = record.get("fields", {})
        row_amount = get_number_value(fields, "开票金额")
        ratio = row_amount / total_invoice_amount if total_invoice_amount > 0 else 0

        row_ex_tax = round(ex_tax_amount * ratio, 2) if ex_tax_amount else 0
        row_tax = round(tax_amount * ratio, 2) if tax_amount else 0

        row_values.append({
            "record_id": record.get("record_id"),
            "fields": fields,
            "row_amount": row_amount,
            "ex_tax": row_ex_tax,
            "tax": row_tax,
        })

    # 第二轮：修正尾差（确保税和不含税金额之和严格等于发票总额）
    total_ex_tax = sum(v["ex_tax"] for v in row_values)
    total_tax = sum(v["tax"] for v in row_values)
    if row_values:
        row_values[-1]["ex_tax"] = round(row_values[-1]["ex_tax"] + (ex_tax_amount - total_ex_tax), 2)
        row_values[-1]["tax"] = round(row_values[-1]["tax"] + (tax_amount - total_tax), 2)

    # 构建更新请求
    for v in row_values:

        record_id = v["record_id"]
        fields = v["fields"]
        row_amount = v["row_amount"]
        row_ex_tax = v["ex_tax"]
        row_tax = v["tax"]

        update_fields = {
            "发票号码": invoice_no,
            "不含税金额": row_ex_tax,
            "税额": row_tax,
        }

        # DateTime类型字段：需要毫秒时间戳
        if invoice_date:
            timestamp_ms = int(invoice_date.timestamp() * 1000)
            update_fields["开票日期"] = timestamp_ms

        updates.append({
            "record_id": record_id,
            "fields": update_fields
        })

        result["details"].append({
            "record_id": record_id,
            "company": get_text_value(fields, "公司名称"),
            "product": get_text_value(fields, "产品类型"),
            "amount": row_amount,
            "ex_tax": row_ex_tax,
            "tax": row_tax,
            "ratio": row_amount / total_invoice_amount * 100 if total_invoice_amount > 0 else 0,
        })

    try:
        success = api.bitable_batch_update_records(
            app_token=app_token,
            table_id=table_id,
            updates=updates
        )
        if success:
            result["rows_filled"] = len(updates)
    except Exception as e:
        for update in updates:
            try:
                api.bitable_update_record(
                    app_token=app_token,
                    table_id=table_id,
                    record_id=update["record_id"],
                    fields=update["fields"]
                )
                result["rows_filled"] += 1
            except Exception as e2:
                result["errors"].append(f"记录 {update['record_id']} 更新失败: {str(e2)}")

    return result


def match_and_fill(pdf_path: str, api: FeishuAPI = None):
    """发票匹配并回填的完整流程"""
    # 1. 提取发票信息
    if extract_from_pdf:
        success, message, invoice_info = extract_from_pdf(pdf_path)
    else:
        # 使用内嵌的简化版提取函数
        success, message, invoice_info = _extract_from_pdf_internal(pdf_path)
    if not success:
        return False, f"发票信息提取失败：{message}", {}

    # 2. 创建 API 客户端
    if api is None:
        app_id, app_secret = get_feishu_credentials()
        if not app_id or not app_secret:
            return False, "飞书凭证未配置，请检查 config/.env 文件中的 FEISHU_APP_ID 和 FEISHU_APP_SECRET", invoice_info
        api = FeishuAPI(app_id, app_secret)

    # 3. 获取表格配置
    bitable_config = get_bitable_config()
    app_token = bitable_config.get("app_token", "")
    table_id = bitable_config.get("table_id", "")

    if not app_token or not table_id:
        return False, "缺少表格配置，请检查 config/.env 文件", invoice_info

    # 4. 读取所有记录
    try:
        records = api.bitable_list_records(
            app_token=app_token,
            table_id=table_id,
            page_size=500
        )
    except Exception as e:
        return False, f"读取多维表格失败：{str(e)}", invoice_info

    # 5. 匹配记录
    matched_records, match_message = find_matching_records(records, invoice_info)
    if not matched_records:
        return False, match_message, invoice_info

    # 6. 回填发票信息
    fill_result = fill_invoice_info(api, matched_records, invoice_info, app_token, table_id)

    # 7. 构建结果消息
    result_message = f"✓ 发票匹配成功并已回填\n"
    result_message += f"发票号码：{invoice_info.get('invoice_no', '')}\n"
    result_message += f"购买方：{invoice_info.get('buyer_name', '')}\n"
    result_message += f"价税合计：{invoice_info.get('total_amount', 0):,.2f}\n"
    result_message += f"匹配记录：{fill_result['rows_filled']} 条\n"

    if fill_result.get("errors"):
        result_message += f"\n警告：\n" + "\n".join(fill_result["errors"])

    result_message += "\n匹配详情：\n"
    for detail in fill_result["details"]:
        result_message += (
            f"  {detail['company']} | {detail['product']} | "
            f"不含税 {detail['ex_tax']:,.2f} | 税额 {detail['tax']:,.2f} | "
            f"占比 {detail['ratio']:.1f}%\n"
        )

    return True, result_message, fill_result


# ============== 命令行入口 ==============

if __name__ == "__main__":
    import sys
    sys.stdout.reconfigure(encoding='utf-8')

    if len(sys.argv) < 2:
        print("使用方法：")
        print("  python match_invoice_bitable.py <发票PDF路径>")
        print("  python match_invoice_bitable.py <路径1>,<路径2>  # 多个文件")
        sys.exit(1)

    pdf_path = sys.argv[1]
    print(f"发票文件：{pdf_path}")
    print()

    success, message, details = match_and_fill(pdf_path)

    if success:
        print(message)
    else:
        print(f"✗ {message}")