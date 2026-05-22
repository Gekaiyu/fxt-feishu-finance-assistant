#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
发票信息提取脚本

功能：
1. 读取发票 PDF 文件
2. 提取关键信息（发票号码、购买方名称、金额、不含税金额、税额、开票日期）
3. 返回结构化数据供匹配脚本使用

使用方法：
    python extract_invoice.py <发票PDF路径>

示例：
    python extract_invoice.py "发票.pdf"
"""

import sys
import os
import re
from datetime import datetime


def extract_invoice_info(pdf_text):
    """
    从发票 PDF 文本中提取关键信息

    参数：
        pdf_text: PDF 提取的文本内容

    返回：
        dict: {
            'invoice_no': 发票号码,
            'invoice_date': 开票日期 (datetime),
            'buyer_name': 购买方名称,
            'buyer_tax_id': 购买方税号,
            'seller_name': 销售方名称,
            'seller_tax_id': 销售方税号,
            'total_amount': 价税合计 (float),
            'ex_tax_amount': 不含税金额 (float),
            'tax_amount': 税额 (float),
            'item_name': 项目名称,
            'remarks': 备注
        }
    """
    result = {}

    # 清理文本，移除多余空格和换行
    clean_text = ' '.join(pdf_text.split())

    # 提取发票号码 - 20位数字，通常出现在文本中
    # 先找明确标注的
    invoice_no_match = re.search(r'发票号码[：:\s]*(\d{20})', clean_text)
    if not invoice_no_match:
        # 如果没有标注，直接找20位数字（电子发票号码格式）
        invoice_no_match = re.search(r'(\d{20})', clean_text)
    if invoice_no_match:
        result['invoice_no'] = invoice_no_match.group(1)

    # 提取开票日期
    # 格式：YYYY年MM月DD日
    date_match = re.search(r'(\d{4})年(\d{2})月(\d{2})日', clean_text)
    if date_match:
        year, month, day = int(date_match.group(1)), int(date_match.group(2)), int(date_match.group(3))
        result['invoice_date'] = datetime(year, month, day)

    # 提取购买方和销售方信息
    # 使用更精确的模式匹配公司名称

    # 方法1：查找"名称："后面的公司名（购买方和销售方）
    # 格式：购 名称：XXX公司 或 销 名称：XXX公司
    # 支持多种组织后缀：有限公司、中心、局、院、所、部、处、办、会、站、厂、社等
    _org_suffix = r'(?:股份有限公司|有限公司|有限责任公司|分公司|中心|研究院|研究所|管理局|局|院|所|部|处|办|会|站|厂|社|集团|总公司|银行|基金会)'
    buyer_name_match = re.search(r'购\s*名称[：:]\s*([^\s]+?' + _org_suffix + r')', clean_text)
    seller_name_match = re.search(r'销\s*名称[：:]\s*([^\s]+?' + _org_suffix + r')', clean_text)

    # 方法1b：如果精确后缀没匹配到，用位置截取（购 名称：到 销 名称：之间）
    if not buyer_name_match:
        buyer_name_match = re.search(r'购\s*名称[：:]\s*(.+?)(?:\s+销\s*名称|$)', clean_text)
    if not seller_name_match:
        seller_name_match = re.search(r'销\s*名称[：:]\s*(.+?)(?:\s+购\s*名称|\s+买|\s+统一|$)', clean_text)

    if buyer_name_match:
        result['buyer_name'] = buyer_name_match.group(1).strip().replace(" ", "")
    if seller_name_match:
        result['seller_name'] = seller_name_match.group(1).strip().replace(" ", "")

    # 方法2：如果方法1没找到，找所有公司名称
    if not result.get('buyer_name') or not result.get('seller_name'):
        # 更精确的公司名称正则，排除包含日期等垃圾信息的匹配
        company_pattern = r'([^\d年月日\s，。]{2,50}(?:股份有限公司|有限公司|有限责任公司|分公司|中心|研究院|研究所|管理局|局|院|所|集团))'
        company_names = re.findall(company_pattern, clean_text)

        # 过滤掉包含日期或明显不是公司名的结果
        valid_companies = []
        for name in company_names:
            # 排除包含日期的
            if re.search(r'\d{4}年|\d{2}月|\d{2}日', name):
                continue
            # 排除过短的
            if len(name) < 5:
                continue
            valid_companies.append(name.strip())

        if len(valid_companies) >= 2:
            if not result.get('buyer_name'):
                result['buyer_name'] = valid_companies[0]
            if not result.get('seller_name'):
                result['seller_name'] = valid_companies[1]
        elif len(valid_companies) == 1:
            if not result.get('buyer_name'):
                result['buyer_name'] = valid_companies[0]

    # 提取税号 - 18位 alphanumeric
    tax_ids = re.findall(r'([A-Z0-9]{18})', clean_text)
    if len(tax_ids) >= 2:
        result['buyer_tax_id'] = tax_ids[0]
        result['seller_tax_id'] = tax_ids[1]

    # 提取金额信息
    # 格式多样，需要灵活处理

    # 先找价税合计（小写） - 通常有明确的标注
    # 格式：¥ 95000.00 或 ￥95000.00
    total_match = re.search(r'价税合计.*?[¥￥]\s*(\d+[,\d]*\.?\d*)', clean_text)
    if total_match:
        amount_str = total_match.group(1).replace(',', '')
        result['total_amount'] = float(amount_str)

    # 如果没找到，找"小写"后面的金额
    if not result.get('total_amount'):
        small_match = re.search(r'小写[）\s]*[¥￥]?\s*(\d+[,\d]*\.?\d*)', clean_text)
        if small_match:
            result['total_amount'] = float(small_match.group(1).replace(',', ''))

    # 找所有金额
    amounts = re.findall(r'[¥￥]?\s*(\d+[,\d]*\.\d{2})', clean_text)
    numeric_amounts = []
    for a in amounts:
        try:
            num = float(a.replace(',', ''))
            if num > 100:  # 过滤小金额
                numeric_amounts.append(num)
        except:
            pass

    # 根据金额大小和位置判断
    # 不含税金额通常最大（仅次于价税合计），税额较小
    if numeric_amounts:
        # 去重并排序
        unique_amounts = sorted(set(numeric_amounts), reverse=True)

        if result.get('total_amount'):
            # 价税合计已知，找不含税和税额
            for amt in unique_amounts:
                if amt < result['total_amount'] and amt > result.get('tax_amount', 0):
                    # 验证是否是不含税金额
                    if not result.get('ex_tax_amount'):
                        # 不含税金额应该约等于 total / 1.06（6%税率）
                        expected_ex_tax = result['total_amount'] / 1.06
                        if abs(amt - expected_ex_tax) < expected_ex_tax * 0.01:  # 允许1%误差
                            result['ex_tax_amount'] = amt
                            result['tax_amount'] = result['total_amount'] - amt

            # 如果没找到，用最大小于total的作为不含税
            if not result.get('ex_tax_amount') and len(unique_amounts) >= 2:
                # 最大的是不含税，第二小的是税额（或者最小的是税额）
                for amt in unique_amounts:
                    if amt < result['total_amount']:
                        if not result.get('ex_tax_amount'):
                            result['ex_tax_amount'] = amt
                        else:
                            # 看是否是税额
                            remaining = result['total_amount'] - result['ex_tax_amount']
                            if abs(amt - remaining) < 1:
                                result['tax_amount'] = amt
                                break
        else:
            # 价税合计未知，用最大金额作为价税合计
            if unique_amounts:
                result['total_amount'] = unique_amounts[0]
                if len(unique_amounts) >= 2:
                    result['ex_tax_amount'] = unique_amounts[1]
                if len(unique_amounts) >= 3:
                    result['tax_amount'] = unique_amounts[2]

    # 提取项目名称
    # 格式：*信息服务*数据服务费 或 *信息系统服务*数据服务费
    item_match = re.search(r'\*[^\*\n]+\*[^\*\n]+费', clean_text)
    if item_match:
        result['item_name'] = item_match.group(0).strip()
    else:
        # 尝试找其他格式的项目名
        item_match = re.search(r'\*[^\*\n]+\*[^\*\n]+', clean_text)
        if item_match:
            result['item_name'] = item_match.group(0).strip()

    # 提取开票人
    issuer_match = re.search(r'开票人[：:\s]*([^\s，。\n]{2,10})', clean_text)
    if issuer_match:
        result['issuer'] = issuer_match.group(1).strip()

    # 提取税率
    rate_match = re.search(r'(\d+)%', clean_text)
    if rate_match:
        result['tax_rate'] = int(rate_match.group(1))

    return result


def read_pdf_text(pdf_path):
    """
    读取 PDF 文件并提取文本

    参数：
        pdf_path: PDF 文件路径

    返回：
        str: PDF 文本内容
    """
    # 方法1：使用 pdfplumber（推荐）
    try:
        import pdfplumber
        with pdfplumber.open(pdf_path) as pdf:
            text = ''
            for page in pdf.pages:
                page_text = page.extract_text()
                if page_text:
                    text += page_text
            if text.strip():
                return text
    except ImportError:
        pass
    except Exception as e:
        pass

    # 方法2：使用 PyPDF2
    try:
        from PyPDF2 import PdfReader
        reader = PdfReader(pdf_path)
        text = ''
        for page in reader.pages:
            page_text = page.extract_text()
            if page_text:
                text += page_text
            if text.strip():
                return text
    except ImportError:
        pass
    except Exception as e:
        pass

    # 无法读取
    return None


def extract_from_pdf(pdf_path):
    """
    从 PDF 文件提取发票信息的完整函数

    参数：
        pdf_path: PDF 文件路径

    返回：
        (success, message, info_dict)
    """
    if not os.path.exists(pdf_path):
        return False, f"文件不存在：{pdf_path}", {}

    # 读取 PDF 文本
    pdf_text = read_pdf_text(pdf_path)

    if not pdf_text:
        return False, "无法读取 PDF 文本，请安装 pdfplumber 或 PyPDF2", {}

    # 提取信息
    info = extract_invoice_info(pdf_text)

    if not info.get('invoice_no'):
        return False, "未能提取发票号码，请检查 PDF 格式", {}

    if not info.get('total_amount'):
        return False, "未能提取金额信息，请检查 PDF 格式", {}

    return True, "发票信息提取成功", info


# ============== 命令行入口 ==============

if __name__ == '__main__':
    if len(sys.argv) < 2:
        print("使用方法：python extract_invoice.py <发票PDF路径>")
        print("示例：python extract_invoice.py \"发票.pdf\"")
        sys.exit(1)

    pdf_path = sys.argv[1]
    print(f"发票文件：{pdf_path}")
    print()

    success, message, info = extract_from_pdf(pdf_path)

    if success:
        print(f"✓ {message}")
        print()
        print("提取结果：")
        for key, value in info.items():
            if isinstance(value, datetime):
                print(f"  {key}: {value.strftime('%Y-%m-%d')}")
            else:
                print(f"  {key}: {value}")
    else:
        print(f"✗ {message}")
        sys.exit(1)