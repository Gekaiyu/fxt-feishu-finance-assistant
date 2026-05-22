# -*- coding: utf-8 -*-
"""
飞书 API 封装模块（共享模块）

开票录入模块 + 周报生成模块 共用
使用环境变量配置凭证，支持跨机器迁移
"""

import requests
import time
import os
import sys
from pathlib import Path
from dotenv import load_dotenv

# 加载环境变量
SKILL_ROOT = Path(__file__).parent.parent
CONFIG_DIR = SKILL_ROOT / "config"

# 尝试从多个位置加载 .env
env_paths = [
    CONFIG_DIR / ".env",
    SKILL_ROOT / ".env",
    Path.cwd() / ".env",
]

for env_path in env_paths:
    if env_path.exists():
        load_dotenv(env_path)
        break


def get_feishu_credentials():
    """获取飞书凭证（从环境变量）"""
    app_id = os.environ.get("FEISHU_APP_ID", "")
    app_secret = os.environ.get("FEISHU_APP_SECRET", "")
    return app_id, app_secret


class FeishuAPI:
    """飞书 API 客户端"""

    BASE_URL = "https://open.feishu.cn/open-apis"

    def __init__(self, app_id: str = None, app_secret: str = None):
        """
        初始化飞书 API 客户端

        参数可省略，自动从环境变量读取
        """
        if app_id is None or app_secret is None:
            app_id, app_secret = get_feishu_credentials()

        self.app_id = app_id
        self.app_secret = app_secret
        self._tenant_access_token = None
        self._token_expire_time = 0

    def _get_tenant_access_token(self) -> str:
        """获取 tenant_access_token"""
        if self._tenant_access_token and self._token_expire_time > time.time() + 60:
            return self._tenant_access_token

        url = f"{self.BASE_URL}/auth/v3/tenant_access_token/internal"
        headers = {"Content-Type": "application/json"}
        data = {
            "app_id": self.app_id,
            "app_secret": self.app_secret
        }

        response = requests.post(url, headers=headers, json=data)
        result = response.json()

        if result.get("code") != 0:
            raise Exception(f"获取 tenant_access_token 失败: {result.get('msg', '未知错误')}")

        self._tenant_access_token = result.get("tenant_access_token")
        expire_seconds = result.get("expire", 7200)
        self._token_expire_time = time.time() + expire_seconds - 60

        return self._tenant_access_token

    def _get_headers(self) -> dict:
        """获取带授权的请求头"""
        token = self._get_tenant_access_token()
        return {
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/json"
        }

    # ============== 多维表格操作 ==============

    def bitable_get_fields(self, app_token: str, table_id: str) -> list:
        """获取数据表的字段列表"""
        url = f"{self.BASE_URL}/bitable/v1/apps/{app_token}/tables/{table_id}/fields"
        headers = self._get_headers()

        response = requests.get(url, headers=headers)
        result = response.json()

        if result.get("code") != 0:
            raise Exception(f"获取字段列表失败: {result.get('msg', '未知错误')}")

        return result.get("data", {}).get("items", [])

    def bitable_list_records(
        self,
        app_token: str,
        table_id: str,
        filter_conditions: list = None,
        page_size: int = 500
    ) -> list:
        """获取数据表中的记录列表"""
        url = f"{self.BASE_URL}/bitable/v1/apps/{app_token}/tables/{table_id}/records/search"
        headers = self._get_headers()

        data = {"page_size": page_size}

        if filter_conditions:
            data["filter"] = {"conditions": filter_conditions, "conjunction": "and"}

        all_records = []
        page_token = None

        while True:
            if page_token:
                data["page_token"] = page_token

            headers = self._get_headers()  # 每页刷新token，防止长时间分页过期
            response = requests.post(url, headers=headers, json=data)
            result = response.json()

            if result.get("code") != 0:
                raise Exception(f"获取记录列表失败: {result.get('msg', '未知错误')}")

            items = result.get("data", {}).get("items", [])
            all_records.extend(items)

            page_token = result.get("data", {}).get("page_token")
            if not page_token or len(items) < page_size:
                break

        return all_records

    def bitable_create_record(self, app_token: str, table_id: str, fields: dict) -> str:
        """创建一条新记录"""
        url = f"{self.BASE_URL}/bitable/v1/apps/{app_token}/tables/{table_id}/records"
        headers = self._get_headers()

        data = {"fields": fields}

        response = requests.post(url, headers=headers, json=data)
        result = response.json()

        if result.get("code") != 0:
            raise Exception(f"创建记录失败: {result.get('msg', '未知错误')}")

        return result.get("data", {}).get("record", {}).get("record_id")

    def bitable_update_record(self, app_token: str, table_id: str, record_id: str, fields: dict) -> bool:
        """更新一条记录"""
        url = f"{self.BASE_URL}/bitable/v1/apps/{app_token}/tables/{table_id}/records/{record_id}"
        headers = self._get_headers()

        data = {"fields": fields}

        response = requests.put(url, headers=headers, json=data)
        result = response.json()

        if result.get("code") != 0:
            raise Exception(f"更新记录失败: {result.get('msg', '未知错误')}")

        return True

    def bitable_batch_create_records(self, app_token: str, table_id: str, records: list) -> list:
        """批量创建记录"""
        url = f"{self.BASE_URL}/bitable/v1/apps/{app_token}/tables/{table_id}/records/batch_create"
        headers = self._get_headers()

        batch_size = 500
        all_record_ids = []

        for i in range(0, len(records), batch_size):
            batch = records[i:i + batch_size]
            data = {"records": [{"fields": r} for r in batch]}

            response = requests.post(url, headers=headers, json=data)
            result = response.json()

            if result.get("code") != 0:
                raise Exception(f"批量创建记录失败: {result.get('msg', '未知错误')}")

            record_ids = [r.get("record_id") for r in result.get("data", {}).get("records", [])]
            all_record_ids.extend(record_ids)

        return all_record_ids

    def bitable_batch_update_records(self, app_token: str, table_id: str, updates: list) -> bool:
        """批量更新记录"""
        url = f"{self.BASE_URL}/bitable/v1/apps/{app_token}/tables/{table_id}/records/batch_update"
        headers = self._get_headers()

        batch_size = 500

        for i in range(0, len(updates), batch_size):
            batch = updates[i:i + batch_size]
            data = {"records": batch}

            response = requests.post(url, headers=headers, json=data)
            result = response.json()

            if result.get("code") != 0:
                raise Exception(f"批量更新记录失败: {result.get('msg', '未知错误')}")

        return True

    def bitable_delete_record(self, app_token: str, table_id: str, record_id: str) -> bool:
        """删除一条记录"""
        url = f"{self.BASE_URL}/bitable/v1/apps/{app_token}/tables/{table_id}/records/{record_id}"
        headers = self._get_headers()

        response = requests.delete(url, headers=headers)
        result = response.json()

        if result.get("code") != 0:
            raise Exception(f"删除记录失败: {result.get('msg', '未知错误')}")

        return True

    def bitable_batch_delete_records(self, app_token: str, table_id: str, record_ids: list) -> bool:
        """批量删除记录"""
        url = f"{self.BASE_URL}/bitable/v1/apps/{app_token}/tables/{table_id}/records/batch_delete"
        headers = self._get_headers()

        batch_size = 500

        for i in range(0, len(record_ids), batch_size):
            batch = record_ids[i:i + batch_size]
            data = {"records": batch}

            response = requests.post(url, headers=headers, json=data)
            result = response.json()

            if result.get("code") != 0:
                raise Exception(f"批量删除记录失败: {result.get('msg', '未知错误')}")

        return True

    def bitable_create_field(self, app_token: str, table_id: str, field_name: str, field_type: int = 1, property_info: dict = None) -> dict:
        """
        创建数据表字段

        field_type:
            1 - 文本
            2 - 数字
            3 - 单选
            4 - 多选
            5 - 日期
            7 - 复选框
            11 - 手机号
            15 - URL
            17 - 进度
            18 - 附件
            19 - 关联
            20 - 公式
            21 - 双向关联
            22 - 地理位置
            23 - 条码
            1001 - 创建人
            1002 - 修改人
            1003 - 创建时间
            1004 - 修改时间
            1005 - 自动编号
        """
        url = f"{self.BASE_URL}/bitable/v1/apps/{app_token}/tables/{table_id}/fields"
        headers = self._get_headers()

        # 注意：飞书API参数名是 type 而不是 field_type
        data = {
            "field_name": field_name,
            "type": field_type,
        }

        if property_info:
            data["property"] = property_info

        response = requests.post(url, headers=headers, json=data)
        result = response.json()

        if result.get("code") != 0:
            raise Exception(f"创建字段失败: {result.get('msg', '未知错误')}")

        return result.get("data", {}).get("field", {})

    def bitable_delete_field(self, app_token: str, table_id: str, field_id: str) -> bool:
        """删除数据表字段"""
        url = f"{self.BASE_URL}/bitable/v1/apps/{app_token}/tables/{table_id}/fields/{field_id}"
        headers = self._get_headers()

        response = requests.delete(url, headers=headers)
        result = response.json()

        if result.get("code") != 0:
            raise Exception(f"删除字段失败: {result.get('msg', '未知错误')}")

        return True

    def bitable_delete_all_records(self, app_token: str, table_id: str) -> int:
        """删除数据表中的所有记录（用于覆盖写入）"""
        # 先获取所有记录
        records = self.bitable_list_records(app_token, table_id)

        if not records:
            return 0

        # 批量删除
        url = f"{self.BASE_URL}/bitable/v1/apps/{app_token}/tables/{table_id}/records/batch_delete"
        headers = self._get_headers()

        record_ids = [r.get("record_id") for r in records]
        batch_size = 500
        deleted_count = 0

        for i in range(0, len(record_ids), batch_size):
            batch = record_ids[i:i + batch_size]
            data = {"records": batch}

            response = requests.post(url, headers=headers, json=data)
            result = response.json()

            if result.get("code") != 0:
                raise Exception(f"批量删除记录失败: {result.get('msg', '未知错误')}")

            deleted_count += len(batch)

        return deleted_count


# ============== 筛选条件构建函数 ==============

def build_filter_empty_condition(field_name: str) -> dict:
    """构建"字段为空"的筛选条件"""
    return {
        "field": field_name,
        "operator": "is",
        "value": []
    }


def build_filter_not_empty_condition(field_name: str) -> dict:
    """构建"字段不为空"的筛选条件"""
    return {
        "field": field_name,
        "operator": "isNot",
        "value": []
    }


# ============== 配置加载函数 ==============

def get_config():
    """加载业务配置（config.yaml）"""
    import yaml
    config_path = CONFIG_DIR / "config.yaml"
    if config_path.exists():
        with open(config_path, "r", encoding="utf-8") as f:
            return yaml.safe_load(f) or {}
    return {}


def get_field_mapping():
    """加载字段映射配置（field_mapping.yaml）"""
    import yaml
    mapping_path = CONFIG_DIR / "field_mapping.yaml"
    if mapping_path.exists():
        with open(mapping_path, "r", encoding="utf-8") as f:
            return yaml.safe_load(f) or {}
    return {}


def get_bitable_config():
    """获取多维表格配置"""
    mapping = get_field_mapping()
    app_token = os.environ.get("BITABLE_APP_TOKEN", "") or mapping.get("feishu", {}).get("app_token", "")
    table_id = mapping.get("invoice", {}).get("table_id", "")
    return {
        "app_token": app_token,
        "table_id": table_id,
    }


def get_word_config():
    """获取 Word 配置"""
    return {
        "template_path": os.environ.get("WORD_TEMPLATE_PATH", str(CONFIG_DIR / "开票申请表模板.docx")),
        "output_dir": os.environ.get("WORD_OUTPUT_DIR", str(SKILL_ROOT / "output")),
    }


def get_report_config():
    """获取周报/对比表配置"""
    return {
        "output_dir": os.environ.get("REPORT_OUTPUT_DIR", str(SKILL_ROOT / "output")),
        "comparison_output_dir": os.environ.get("COMPARISON_OUTPUT_DIR", ""),
        "excel_2025_path": os.environ.get("EXCEL_2025_PATH", ""),
    }


# ============== 测试 ==============

if __name__ == "__main__":
    import sys
    sys.stdout.reconfigure(encoding='utf-8')

    print("飞书 API 模块测试")
    print("-" * 40)

    # 测试从环境变量加载凭证
    api = FeishuAPI()

    try:
        token = api._get_tenant_access_token()
        print(f"✓ 成功获取 tenant_access_token")
        print(f"  Token 前缀: {token[:20]}...")
    except Exception as e:
        print(f"✗ 获取 token 失败: {e}")
        print("\n请检查 config/.env 文件中的 FEISHU_APP_ID 和 FEISHU_APP_SECRET")