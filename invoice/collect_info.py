# -*- coding: utf-8 -*-
"""
对话式开票信息收集模块

按照指定顺序引导业务员填写开票申请信息
配置从共享模块加载，支持跨机器迁移
"""

import re
import os
import sys
from datetime import datetime
from pathlib import Path

# 导入共享模块
SCRIPT_DIR = Path(__file__).parent
SHARED_DIR = SCRIPT_DIR.parent / "shared"
sys.path.insert(0, str(SHARED_DIR))

try:
    from feishu_api import get_config, get_field_mapping
except ImportError:
    def get_config(): return {}
    def get_field_mapping(): return {}


# ============== 字段定义（按顺序） ==============

# 收集顺序：序号 -> (字段名, 字段key, 类型, 是否必填, 选项/说明)
FIELD_ORDER = [
    (1, "开票申请时间", "request_time", "date", True, "格式：xxxx-xx-xx"),
    (2, "收款模式", "payment_mode", "select", True, ["新签", "续费"]),
    (3, "签单人", "signer", "text", True, "签单人姓名"),
    (4, "申请人", "applicant", "text", True, "申请人姓名"),
    (5, "开票公司", "sign_company", "select", True, ["房讯通", "报数", "华云声", "易征", "其它"]),
    (6, "客户名称", "company_name", "text", True, "客户公司全称"),
    (7, "客户纳税人识别号", "tax_id", "text", True, "纳税人识别号"),
    (8, "发票类型", "invoice_type", "select", True, ["电子专票", "电子普票", "纸质专票", "纸质普票"]),
    (9, "开票金额", "invoice_amount", "number", True, "本次开票金额"),
    (10, "发票内容", "invoice_content", "text", True, "开票内容描述"),
    (11, "需下载的发票格式", "invoice_format", "select", True, ["PDF版", "OFD版", "XML版"]),
    (12, "合同编码", "contract_no", "text", True, "合同编号"),
    (13, "合同期限（开始）", "contract_start", "date", True, "格式：xxxx-xx-xx"),
    (14, "合同期限（停止）", "contract_end", "date", True, "格式：xxxx-xx-xx"),
    (15, "合同总金额", "contract_amount", "number", True, "合同总金额"),
    (16, "本次开票结算期间", "service_period", "text", True, "格式：xxxx-xx-xx/xxxx-xx-xx，若无则填写合同期间"),
    (17, "业务类型", "business_type", "select", True, ["金融", "评估", "云征收", "综合"]),
]

# 业务类型专属字段
BUSINESS_FIELDS = {
    "金融": {
        "region": {
            "field_name": "归属大区",
            "options": ["北方区", "南方区", "大客户部", "市场部", "其它"],
        },
        "settlement_method": {
            "field_name": "结算方式",
            "options": ["包年", "后结算", "预充值"],
        },
        "product_type": {
            "field_name": "产品类型",
            "options": ["自动估值", "人工询价", "押品复估", "数据服务", "VQ平台", "样本案例", "远程查勘", "楼盘评级", "电子报告", "其它"],
            "multi_select": True,
            "need_amount": True,
            "amount_hint": "⚠️ 勾选产品类型后，需在产品类型下面填写对应金额（必填项），各产品金额之和应等于开票金额",
        },
    },
    "评估": {
        "region": {
            "field_name": "归属大区",
            "options": ["估价宝", "其它"],
        },
        "settlement_method": {
            "field_name": "结算方式",
            "options": ["按使用量结算", "按使用时间结算"],
        },
        "product_type": {
            "field_name": "产品类型",
            "options": ["估价宝", "电子签章", "快评估", "灵顾", "其它"],
            "multi_select": True,
            "need_amount": True,
            "amount_hint": "⚠️ 勾选产品类型后，需在产品类型下面填写对应金额（必填项），各产品金额之和应等于开票金额",
        },
    },
    "云征收": {
        "region": {
            "field_name": "归属大区",
            "options": ["评估事业中心", "大湾区事业中心", "衢州事业中心"],
        },
        "settlement_method": {
            "field_name": "结算方式",
            "options": ["云征收SAAS服务", "云征收项目服务费", "征收软件开发及维保", "云征收设备", "航拍服务费", "其它"],
        },
        "product_type": {
            "field_name": "产品类型",
            "options": ["评估端", "全程端", "航拍服务", "征收项目", "综合端", "其它"],
            "multi_select": True,
            "need_amount": True,
            "amount_hint": "⚠️ 勾选产品类型后，需在产品类型下面填写对应金额（必填项），各产品金额之和应等于开票金额",
        },
    },
    "综合": {
        "product_type": {
            "field_name": "产品类型",
            "options": ["查勘", "论坛", "其它"],
            "multi_select": True,
            "need_amount": True,
            "amount_hint": "⚠️ 勾选产品类型后，需在产品类型下面填写对应金额（必填项），各产品金额之和应等于开票金额",
        },
        "settlement_method": {
            "field_name": "结算方式",
            "fixed_value": "按次结算",
        },
    },
}


class InvoiceRequestCollector:
    """开票申请信息收集器"""

    def __init__(self):
        self.data = {}
        self.current_step = 1
        self.is_collecting_business_fields = False
        self.business_field_list = []
        self.current_business_field_index = 0

        # 产品类型拆分相关
        self.selected_products = []
        self.product_amounts = {}
        self.collecting_product_amount = False
        self.current_product_for_amount = None

    def get_current_field(self):
        """获取当前需要收集的字段"""
        if self.is_collecting_business_fields:
            if self.current_business_field_index < len(self.business_field_list):
                return self.business_field_list[self.current_business_field_index]
            return None
        else:
            for seq, name, key, ftype, required, extra in FIELD_ORDER:
                if key not in self.data:
                    return (seq, name, key, ftype, required, extra)
            return None

    def get_prompt(self):
        """获取当前字段的提示信息"""
        if self.collecting_product_amount and self.current_product_for_amount:
            return f"【产品金额】请填写「{self.current_product_for_amount}」的金额：\n\n(必填)\n\n提示：剩余待分配金额：{self._get_remaining_amount():,.2f} 元"

        if self.is_collecting_business_fields:
            return self.get_business_field_prompt()

        field = self.get_current_field()
        if field is None:
            return None

        seq, name, key, ftype, required, extra = field
        lines = [f"【第 {seq} 项】请填写「{name}」："]

        if ftype == "date":
            lines.append("格式：xxxx-xx-xx")
        elif ftype == "select":
            lines.append(f"选项：{' / '.join(extra)}")
        elif ftype == "text":
            if extra:
                lines.append(f"说明：{extra}")
        elif ftype == "number":
            lines.append("请输入数字")

        lines.append("")
        lines.append("(必填)")

        return "\n".join(lines)

    def process_input(self, user_input: str):
        """处理用户输入"""
        if self.collecting_product_amount:
            return self._process_product_amount_input(user_input)

        if self.is_collecting_business_fields:
            return self.process_business_field_input(user_input)

        field = self.get_current_field()
        if field is None:
            return True, "信息已收集完成"

        seq, name, key, ftype, required, extra = field
        user_input = user_input.strip()

        if ftype == "select":
            if user_input not in extra:
                return False, f"请从选项中选择：{' / '.join(extra)}"
            self.data[key] = user_input

        elif ftype == "number":
            try:
                clean = user_input.replace(",", "").replace("元", "").replace("¥", "").replace("￥", "")
                self.data[key] = float(clean)
            except:
                return False, "请输入有效的数字"

        elif ftype == "date":
            if not re.match(r"\d{4}-\d{1,2}-\d{1,2}", user_input):
                return False, "日期格式错误，请使用 xxxx-xx-xx 格式"
            self.data[key] = user_input

        elif ftype == "text":
            self.data[key] = user_input

        if key == "business_type":
            self.start_business_fields_collection(user_input)
            return False, self.get_prompt()

        self.current_step += 1
        return False, self.get_prompt()

    def start_business_fields_collection(self, business_type: str):
        """开始收集业务专属字段"""
        business_config = BUSINESS_FIELDS.get(business_type, {})
        self.business_field_list = []
        self.current_business_field_index = 0
        self.is_collecting_business_fields = True

        seq = 18
        for field_key, field_info in business_config.items():
            field_name = field_info.get("field_name", field_key)
            options = field_info.get("options", [])
            fixed_value = field_info.get("fixed_value")
            multi_select = field_info.get("multi_select", False)
            need_amount = field_info.get("need_amount", False)
            amount_hint = field_info.get("amount_hint", "")

            if fixed_value:
                self.data[field_key] = fixed_value
            else:
                self.business_field_list.append(
                    (seq, field_name, field_key, "select", True, options, multi_select, need_amount, amount_hint)
                )
                seq += 1

        if not self.business_field_list:
            self.is_collecting_business_fields = False

    def get_business_field_prompt(self):
        """获取业务专属字段的提示"""
        if self.current_business_field_index >= len(self.business_field_list):
            return None

        field = self.business_field_list[self.current_business_field_index]
        seq, name, key, ftype, required, options, multi_select, need_amount, amount_hint = field

        business_type = self.data.get("business_type", "")
        lines = [f"【第 {seq} 项】请填写「{name}」（{business_type}业务）："]

        if options:
            lines.append(f"选项：{' / '.join(options)}")

        if multi_select:
            lines.append("")
            lines.append("📌 可多选，多个产品用逗号分隔，例如：押品复估,数据服务")

        if amount_hint:
            lines.append("")
            lines.append(amount_hint)

        return "\n".join(lines)

    def process_business_field_input(self, user_input: str):
        """处理业务专属字段输入"""
        if self.current_business_field_index >= len(self.business_field_list):
            self.is_collecting_business_fields = False
            return True, None

        field = self.business_field_list[self.current_business_field_index]
        seq, name, key, ftype, required, options, multi_select, need_amount, amount_hint = field
        user_input = user_input.strip()

        if multi_select:
            selected = [s.strip() for s in user_input.split(',')]
            for s in selected:
                if s not in options:
                    return False, f"'{s}' 不是有效选项，请从以下选项中选择：{' / '.join(options)}"
            self.data[key] = ','.join(selected)
            self.selected_products = selected

            if need_amount and len(selected) > 0:
                self.collecting_product_amount = True
                self.current_product_for_amount = self.selected_products[0]
                self.product_amounts = {}
                return False, self.get_prompt()
        else:
            if user_input not in options:
                return False, f"请从选项中选择：{' / '.join(options)}"
            self.data[key] = user_input

        self.current_business_field_index += 1

        if self.current_business_field_index >= len(self.business_field_list):
            self.is_collecting_business_fields = False
            return True, None

        return False, self.get_business_field_prompt()

    def _process_product_amount_input(self, user_input: str):
        """处理产品金额输入"""
        try:
            clean = user_input.replace(",", "").replace("元", "").replace("¥", "").replace("￥", "")
            amount = float(clean)
        except:
            return False, "请输入有效的金额数字"

        if amount <= 0:
            return False, "金额必须大于0"

        self.product_amounts[self.current_product_for_amount] = amount

        current_index = self.selected_products.index(self.current_product_for_amount)
        if current_index + 1 < len(self.selected_products):
            self.current_product_for_amount = self.selected_products[current_index + 1]
            return False, self.get_prompt()
        else:
            total = sum(self.product_amounts.values())
            invoice_amount = self.data.get("invoice_amount", 0)

            if abs(total - invoice_amount) > 0.01:
                return False, f"⚠️ 产品金额合计 {total:,.2f} 元，与开票金额 {invoice_amount:,.2f} 元不一致，请重新填写产品金额"

            self.data["product_amounts"] = self.product_amounts
            self.collecting_product_amount = False
            self.current_product_for_amount = None

            self.current_business_field_index += 1
            if self.current_business_field_index >= len(self.business_field_list):
                self.is_collecting_business_fields = False
                return True, None
            return False, self.get_business_field_prompt()

    def _get_remaining_amount(self):
        """计算剩余待分配金额"""
        invoice_amount = self.data.get("invoice_amount", 0)
        allocated = sum(self.product_amounts.values())
        return invoice_amount - allocated

    def is_complete(self):
        """检查是否收集完成"""
        if self.collecting_product_amount:
            return False
        if self.is_collecting_business_fields:
            return self.current_business_field_index >= len(self.business_field_list)
        return self.get_current_field() is None

    def get_summary(self):
        """获取收集结果摘要"""
        lines = ["📋 开票申请信息确认", ""]
        lines.append("【基本信息】")

        for seq, name, key, ftype, required, extra in FIELD_ORDER:
            value = self.data.get(key, "")
            if value:
                lines.append(f"  {name}: {value}")

        business_type = self.data.get("business_type")
        if business_type and business_type in BUSINESS_FIELDS:
            lines.append("")
            lines.append(f"【{business_type}业务专属信息】")
            for field_key, field_info in BUSINESS_FIELDS[business_type].items():
                field_name = field_info.get("field_name", field_key)
                value = self.data.get(field_key, "")
                if value:
                    lines.append(f"  {field_name}: {value}")

            if self.data.get("product_amounts"):
                lines.append("")
                lines.append("  产品金额明细：")
                for product, amount in self.data["product_amounts"].items():
                    lines.append(f"    • {product}: {amount:,.2f} 元")

        lines.append("")
        lines.append("✅ 信息完整！回复「确认」提交，或告诉我需要修改的地方。")

        return "\n".join(lines)


# ============== 快捷解析函数 ==============

def parse_invoice_request(user_message: str):
    """从用户消息中快速提取开票信息"""
    data = {}
    missing_fields = []
    msg = user_message.strip()

    patterns = {
        "payment_mode": [r"收款模式[:：]\s*([^\n,，]+)"],
        "signer": [r"签单人[:：]\s*([^\n,，]+)"],
        "applicant": [r"申请人[:：]\s*([^\n,，]+)"],
        "sign_company": [r"开票公司[:：]\s*([^\n,，]+)"],
        "company_name": [r"客户[名称]?[:：]\s*([^\n,，]+)", r"公司[名称]?[:：]\s*([^\n,，]+)"],
        "tax_id": [r"纳税[人]?识别号[:：]\s*([A-Z0-9]{18})", r"税号[:：]\s*([A-Z0-9]{18})"],
        "invoice_type": [r"发票类型[:：]\s*([^\n,，]+)"],
        "invoice_amount": [r"开票金额[:：]\s*[¥￥]?\s*([\d,]+\.?\d*)"],
        "invoice_content": [r"发票内容[:：]\s*([^\n,，]+)", r"开票内容[:：]\s*([^\n,，]+)"],
        "invoice_format": [r"发票格式[:：]\s*([^\n,，]+)"],
        "contract_no": [r"合同[编号]?号?[:：]\s*([^\n,，\s]+)"],
        "contract_start": [r"合同期限[（(]开始[)）][:：]\s*(\d{4}-\d{1,2}-\d{1,2})"],
        "contract_end": [r"合同期限[（(]停止[)）][:：]\s*(\d{4}-\d{1,2}-\d{1,2})"],
        "contract_amount": [r"合同[总]?金额[:：]\s*[¥￥]?\s*([\d,]+\.?\d*)"],
        "service_period": [r"结算期间[:：]\s*([^\n,，]+)", r"服务期限[:：]\s*([^\n,，]+)"],
        "business_type": [r"业务类型[:：]\s*([^\n,，]+)"],
    }

    for key, pattern_list in patterns.items():
        for pattern in pattern_list:
            match = re.search(pattern, msg)
            if match:
                data[key] = match.group(1).strip()
                break

    if "invoice_amount" in data:
        try:
            data["invoice_amount"] = float(data["invoice_amount"].replace(",", ""))
        except:
            pass

    if "contract_amount" in data:
        try:
            data["contract_amount"] = float(data["contract_amount"].replace(",", ""))
        except:
            pass

    required_keys = ["payment_mode", "signer", "sign_company", "company_name",
                     "invoice_type", "invoice_amount", "invoice_content",
                     "invoice_format", "business_type"]

    for key in required_keys:
        if key not in data or not data[key]:
            missing_fields.append(key)

    return data, missing_fields


def format_extracted_data(data: dict, missing_fields: list):
    """格式化提取的数据用于展示"""
    field_names = {
        "request_time": "开票申请时间",
        "payment_mode": "收款模式",
        "signer": "签单人",
        "applicant": "申请人",
        "sign_company": "开票公司",
        "company_name": "客户名称",
        "tax_id": "客户纳税人识别号",
        "invoice_type": "发票类型",
        "invoice_amount": "开票金额",
        "invoice_content": "发票内容",
        "invoice_format": "需下载的发票格式",
        "contract_no": "合同编码",
        "contract_start": "合同期限（开始）",
        "contract_end": "合同期限（停止）",
        "contract_amount": "合同总金额",
        "service_period": "本次开票结算期间",
        "business_type": "业务类型",
        "region": "归属大区",
        "settlement_method": "结算方式",
        "product_type": "产品类型",
    }

    lines = ["📋 开票申请信息确认", ""]

    lines.append("✓ 已识别信息：")
    for key, name in field_names.items():
        value = data.get(key, "")
        if value:
            lines.append(f"  {name}: {value}")

    if missing_fields:
        lines.append("")
        lines.append("⚠️ 缺失以下必填信息：")
        for key in missing_fields:
            name = field_names.get(key, key)
            lines.append(f"  • {name}")

    lines.append("")
    if missing_fields:
        lines.append("请补充缺失信息，或回复「确认」直接提交已有信息。")
    else:
        lines.append("✅ 信息完整！回复「确认」提交，或告诉我需要修改的地方。")

    return "\n".join(lines)