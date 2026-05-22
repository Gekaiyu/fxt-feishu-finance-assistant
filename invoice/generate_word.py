# -*- coding: utf-8 -*-
"""
开票申请表 Word 生成模块

根据收集的开票信息生成 Word 格式的申请表
使用 docxtpl 库基于 Jinja2 模板渲染
"""

import os
import sys
from datetime import datetime
from pathlib import Path

# 导入共享模块
SCRIPT_DIR = Path(__file__).parent
SHARED_DIR = SCRIPT_DIR.parent / "shared"
sys.path.insert(0, str(SHARED_DIR))

try:
    from docxtpl import DocxTemplate
except ImportError:
    DocxTemplate = None

from feishu_api import get_word_config


def format_amount(amount):
    """格式化金额，添加千分位"""
    if amount is None or amount == "":
        return ""
    if isinstance(amount, (int, float)):
        return f"{amount:,.0f}"
    try:
        clean = str(amount).replace(",", "").replace("¥", "").replace("￥", "").replace("元", "").strip()
        return f"{float(clean):,.0f}"
    except:
        return str(amount)


def prepare_template_data(data: dict) -> dict:
    """准备模板渲染数据"""
    template_data = {}

    template_data["contract_no"] = data.get("contract_no", "")
    template_data["request_time"] = data.get("request_time", datetime.now().strftime("%Y-%m-%d"))

    template_data["company_name"] = data.get("company_name", "")
    template_data["tax_id"] = data.get("tax_id", "")
    template_data["invoice_type"] = data.get("invoice_type", "")
    template_data["invoice_amount"] = format_amount(data.get("invoice_amount", ""))
    template_data["invoice_content"] = data.get("invoice_content", "")

    template_data["payment_mode"] = data.get("payment_mode", "")
    template_data["signer"] = data.get("signer", "")
    template_data["applicant"] = data.get("applicant", "")
    template_data["sign_company"] = data.get("sign_company", "")
    template_data["invoice_format"] = data.get("invoice_format", "")
    template_data["contract_start"] = data.get("contract_start", "")
    template_data["contract_end"] = data.get("contract_end", "")
    template_data["contract_amount"] = format_amount(data.get("contract_amount", ""))
    template_data["service_period"] = data.get("service_period", "")
    template_data["business_type"] = data.get("business_type", "")
    template_data["region"] = data.get("region", "")
    template_data["settlement_method"] = data.get("settlement_method", "")
    template_data["product_type"] = data.get("product_type", "")

    template_data["remark"] = data.get("remark", "")

    template_data["table_row"] = data.get("table_row", "")
    template_data["table_link"] = data.get("table_link", "")

    product_amounts = data.get("product_amounts", {})
    if product_amounts:
        template_data["product_amounts"] = {
            k: format_amount(v) for k, v in product_amounts.items()
        }
    else:
        product_type = data.get("product_type", "")
        invoice_amount = data.get("invoice_amount", "")
        if product_type and invoice_amount:
            template_data["product_amounts"] = {product_type: format_amount(invoice_amount)}
        else:
            template_data["product_amounts"] = {}

    return template_data


def generate_filename(data: dict) -> str:
    """生成文件名"""
    company_name = data.get("company_name", "未知客户")
    product_type = data.get("product_type", "")

    if "," in product_type:
        product_type = product_type.split(",")[0].strip()

    safe_company = "".join(c for c in company_name if c.isalnum() or c in "（）()").strip()
    if len(safe_company) > 20:
        safe_company = safe_company[:20]

    date_str = datetime.now().strftime("%Y-%m-%d")

    filename = f"{safe_company}_{product_type}_{date_str}.docx"
    return filename


def generate_word(data: dict, template_path: str = None, output_dir: str = None) -> tuple:
    """
    生成开票申请表 Word 文档

    返回：
        tuple: (success: bool, message: str, file_path: str)
    """
    if DocxTemplate is None:
        return False, "缺少 docxtpl 库，请运行 pip install docxtpl 安装", ""

    word_config = get_word_config()
    if template_path is None:
        template_path = word_config.get("template_path", "")
    if output_dir is None:
        output_dir = word_config.get("output_dir", "")

    # 处理相对路径
    if template_path and not os.path.isabs(template_path):
        skill_root = Path(__file__).parent.parent
        template_path = str(skill_root / template_path)

    if not template_path or not os.path.exists(template_path):
        return False, f"模板文件不存在：{template_path}", ""

    if not os.path.exists(output_dir):
        try:
            os.makedirs(output_dir)
        except Exception as e:
            return False, f"无法创建输出目录：{str(e)}", ""

    try:
        template_data = prepare_template_data(data)
        doc = DocxTemplate(template_path)
        doc.render(template_data)

        filename = generate_filename(data)
        output_path = os.path.join(output_dir, filename)

        doc.save(output_path)

        return True, f"Word申请表已生成：{output_path}", output_path

    except Exception as e:
        return False, f"生成Word失败：{str(e)}", ""