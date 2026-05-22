# -*- coding: utf-8 -*-
"""
将开票申请数据写入飞书多维表格

支持：
1. 字段映射：收集字段 → 多维表格字段
2. 产品类型拆分：多产品时拆分为多行写入
3. 开票申请时间拆分为年/月/日

配置从共享模块加载，支持跨机器迁移
"""

import sys
import os
from datetime import datetime
from pathlib import Path

# 导入共享模块
SCRIPT_DIR = Path(__file__).parent
SHARED_DIR = SCRIPT_DIR.parent / "shared"
sys.path.insert(0, str(SHARED_DIR))

from feishu_api import FeishuAPI, get_feishu_credentials, get_bitable_config, get_field_mapping


def format_amount(amount):
    """格式化金额为数字"""
    if not amount:
        return 0
    if isinstance(amount, (int, float)):
        return float(amount)
    try:
        clean = str(amount).replace(",", "").replace("¥", "").replace("￥", "").replace("元", "").strip()
        return float(clean)
    except:
        return 0


# ============== 产品类型 -> 主营业务映射 ==============

PRODUCT_TO_MAIN_BUSINESS = {
    "数据服务": "数据服务",
    "网点选址": "数据服务",
    "样本案例": "数据服务",
    "楼盘评级": "数据服务",
    "市场监测数据": "数据服务",
    "区域评价": "数据服务",
    "法拍案例数据": "数据服务",
    "新房及区域评级": "数据服务",
    "快速变现价": "数据服务",
    "押品复估": "押品服务",
    "押品标准化": "押品服务",
    "押品可视化": "押品服务",
    "贷后复估": "押品服务",
    "自动估值": "AVM",
    "人工询价": "AVM",
    "码上贷": "AVM",
    "询价单分成": "AVM",
    "询价单签章": "AVM",
    "电子报告": "AVM",
    "估价宝": "房地产评估",
    "电子签章": "房地产评估",
    "快评估": "房地产评估",
    "报告工厂": "房地产评估",
    "评估端": "评估",
    "全程端": "评估",
    "征收": "征收",
    "综合端": "征收",
    "VQ平台": "VQ平台",
    "远程查勘": "远程查勘",
    "OKR培训": "OKR培训",
    "论坛": "论坛",
    "数字人": "数字人",
    "灵顾": "灵顾",
    "V估价": "V估价",
    "查勘": "查勘",
    "航拍服务": "航拍服务",
    "其它": "其它",
}


def get_main_business(product_type: str) -> str:
    """根据产品类型获取主营业务"""
    if not product_type:
        return ""
    if product_type in PRODUCT_TO_MAIN_BUSINESS:
        return PRODUCT_TO_MAIN_BUSINESS[product_type]
    return product_type


# ============== 字段映射配置 ==============

FIELD_MAPPING = {
    "request_time": {"fields": ["开票年", "开票月", "开票日"], "type": "split_date"},
    "payment_mode": {"field": "项目类型", "type": "select"},
    "signer": {"field": "签单人", "type": "text"},
    "applicant": {"field": "申请人", "type": "text"},
    "sign_company": {"field": "签约公司", "type": "select"},
    "company_name": {"field": "公司名称", "type": "text"},
    "invoice_type": {"field": "开票类型", "type": "select"},
    "invoice_amount": {"field": "开票金额", "type": "number"},
    "invoice_content": {"field": "开票内容", "type": "text"},
    "contract_no": {"field": "合同编号", "type": "text"},
    "contract_start": {"field": "合同期限（始）", "type": "text"},
    "contract_end": {"field": "合同期限（止）", "type": "text"},
    "contract_amount": {"field": "合同金额", "type": "number"},
    "service_period": {"field": "服务期限", "type": "text"},
    "business_type": {"field": "业务类型", "type": "select"},
    "region": {"field": "所属区域", "type": "select"},
    "settlement_method": {"field": "结算方式", "type": "select"},
    "product_type": {"field": "产品类型", "type": "text"},
}

SKIP_FIELDS = ["tax_id", "invoice_format"]

FIXED_FIELDS = {
    "发票号码": "",  # 空值表示待开票
}

def build_single_record(data, product_type=None, product_amount=None):
    """构建单条记录的字段"""
    fields = {}

    for collect_key, mapping in FIELD_MAPPING.items():
        value = data.get(collect_key, "")

        if not value and collect_key != "request_time":
            continue

        if mapping.get("type") == "split_date":
            if value and isinstance(value, str):
                try:
                    dt = datetime.strptime(value, "%Y-%m-%d")
                except:
                    dt = datetime.now()
            else:
                dt = datetime.now()

            fields["开票年"] = dt.year
            fields["开票月"] = dt.month
            fields["开票日"] = dt.day

        elif mapping.get("type") == "number":
            field_name = mapping["field"]
            fields[field_name] = format_amount(value)

        elif mapping.get("type") == "text":
            field_name = mapping["field"]
            fields[field_name] = str(value) if value else ""

        elif mapping.get("type") == "select":
            field_name = mapping["field"]
            fields[field_name] = str(value) if value else ""

    # 处理开票金额
    invoice_amount = 0
    if product_type and product_amount:
        fields["产品类型"] = product_type
        fields["主营业务"] = get_main_business(product_type)
        invoice_amount = format_amount(product_amount)
        fields["开票金额"] = invoice_amount
    else:
        product_type_value = data.get("product_type", "")
        if product_type_value:
            fields["主营业务"] = get_main_business(product_type_value)
        invoice_amount = format_amount(data.get("invoice_amount", 0))
        if invoice_amount:
            fields["开票金额"] = invoice_amount

    # 添加固定值字段
    for field_name, value in FIXED_FIELDS.items():
        fields[field_name] = value

    # 自动计算收入和剩余未收回金额（录入开票时）
    if invoice_amount and invoice_amount > 0:
        income_wan = invoice_amount / 10000
        fields["收入（万元）"] = income_wan
        # 录入时未收款，剩余未收回金额 = 开票金额
        fields["剩余未收回金额"] = invoice_amount
        fields["剩余未收回金额（万）"] = income_wan

    return fields


def build_records(data):
    """构建写入记录列表（支持产品类型拆分）"""
    records = []

    product_amounts = data.get("product_amounts", {})

    if product_amounts:
        for product_type, product_amount in product_amounts.items():
            record = build_single_record(data, product_type, product_amount)
            records.append(record)
    else:
        record = build_single_record(data)
        records.append(record)

    return records


def write_records(api: FeishuAPI, data: dict):
    """写入开票申请记录到多维表格"""
    bitable_config = get_bitable_config()
    app_token = bitable_config.get("app_token", "")
    table_id = bitable_config.get("table_id", "")

    if not app_token or not table_id:
        return False, "缺少表格配置，请检查 config/.env 文件中的 BITABLE_APP_TOKEN", {}

    records = build_records(data)

    try:
        existing_records = api.bitable_list_records(
            app_token=app_token,
            table_id=table_id,
            page_size=1
        )
        start_row = len(existing_records) + 1

        record_ids = api.bitable_batch_create_records(
            app_token=app_token,
            table_id=table_id,
            records=records
        )

        base_url = f"https://base.feishu.cn/base/{app_token}/{table_id}"
        links = [f"{base_url}/{rid}" for rid in record_ids]

        row_numbers = list(range(start_row, start_row + len(record_ids)))

        msg = f"成功写入 {len(record_ids)} 条记录"
        if len(record_ids) > 1:
            msg += f"（产品类型拆分为 {len(record_ids)} 行）"

        result = {
            "record_ids": record_ids,
            "links": links,
            "row_numbers": row_numbers,
        }

        return True, msg, result

    except Exception as e:
        return False, f"写入失败：{str(e)}", {}


def create_api_client():
    """创建飞书 API 客户端"""
    app_id, app_secret = get_feishu_credentials()

    if not app_id or not app_secret:
        return None

    return FeishuAPI(app_id, app_secret)