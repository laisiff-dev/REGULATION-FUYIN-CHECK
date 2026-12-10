# -*- coding: utf-8 -*-
"""
build_index_html.py
讀取 templates/index.html，將全校最新法規檢核成果 (audit_results.json)
與全校職編帳號雜湊表 (accounts.json，僅含 SHA-256 雜湊、絕不含明文密碼)
同步內嵌至 index.html 與 templates/index.html，
確保在 GitHub Pages / file:// 純靜態模式與 Flask 後端模式下，
均能 100% 正常執行職編登入、所屬單位權限控管、新增／編修／刪除與管理者專區。
"""

import json
import os
import re
from auth_accounts import load_accounts

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# 1. 讀取 audit_results.json 與 accounts.json
with open(os.path.join(BASE_DIR, 'audit_results.json'), 'r', encoding='utf-8') as f:
    audit_data = json.load(f)

accounts_data = load_accounts()

json_embed = json.dumps(audit_data, ensure_ascii=False)
accounts_embed = json.dumps(accounts_data, ensure_ascii=False)

# 2. 讀取 templates/index.html 母版
template_path = os.path.join(BASE_DIR, 'templates', 'index.html')
with open(template_path, 'r', encoding='utf-8') as f:
    html_content = f.read()

# 3. 將 DEFAULT_AUDIT_DATA 與 DEFAULT_ACCOUNTS 替換為實際內嵌資料
html_embedded = re.sub(
    r'const DEFAULT_AUDIT_DATA\s*=\s*\[.*?\];',
    lambda m: f'const DEFAULT_AUDIT_DATA = {json_embed};',
    html_content,
    flags=re.DOTALL
)
html_embedded = re.sub(
    r'const DEFAULT_ACCOUNTS\s*=\s*\[.*?\];',
    lambda m: f'const DEFAULT_ACCOUNTS = {accounts_embed};',
    html_embedded,
    flags=re.DOTALL
)

# 4. 寫入根目錄 index.html
output_root = os.path.join(BASE_DIR, 'index.html')
with open(output_root, 'w', encoding='utf-8') as f:
    f.write(html_embedded)

# 5. 同步寫入 templates/index.html
with open(template_path, 'w', encoding='utf-8') as f:
    f.write(html_embedded)

print(
    f"成功構建並內嵌數據！檔案大小: {os.path.getsize(output_root)} bytes "
    f"(內嵌 {len(audit_data)} 筆檢核數據 + {len(accounts_data)} 組職編帳號雜湊)"
)
