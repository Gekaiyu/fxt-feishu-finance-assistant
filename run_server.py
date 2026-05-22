#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
表单服务器启动脚本
直接运行此文件即可启动服务器
"""

import sys
import os

# 添加 invoice 模块路径
sys.path.insert(0, os.path.join(os.path.dirname(__file__), 'invoice'))

from form_entry import start_form_and_wait
import json

print('=' * 60)
print('表单服务器启动中...')
print('=' * 60)

data = start_form_and_wait(timeout=3600)

if data:
    print('\n' + '=' * 60)
    print('✓ 表单提交成功！')
    print('=' * 60)
    print('\n收到的数据：\n')
    print(json.dumps(data, indent=2, ensure_ascii=False))
else:
    print('\n' + '=' * 60)
    print('✗ 表单超时或已取消')
    print('=' * 60)
