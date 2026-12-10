# -*- coding: utf-8 -*-
"""
auth_accounts.py
輔英科技大學法規檢核與管理系統 — 職編帳號、密碼雜湊與權限控管核心模組

角色分級：
  1. admin (系統管理者)：研發長 (ADMIN-RD)、主任秘書 (ADMIN-SEC)
     -> 具全校所有行政、學術與獨立單位資料讀取、新增、編修、刪除權限，並可管理全校職編帳號。
  2. college (學院管理者)：四大學院院辦職編帳號 (FY-C01 ~ FY-C04)
     -> 可讀取、新增、編修、刪除該學院及所屬全部學系資料。
  3. unit (單位承辦帳號)：各行政單位 (FY-A01 ~ FY-A20)、學系 (FY-D01 ~ FY-D18)
     及高齡全程照顧人才培育中心 (FY-I01)
     -> 僅可針對所屬單位資料進行讀取、新增、上傳、編修與刪除。

安全說明：帳號資料庫 accounts.json 僅存放加鹽 SHA-256 密碼雜湊值，不保存明文密碼。
"""
from __future__ import annotations

import hashlib
import json
from pathlib import Path
from typing import Dict, List, Optional

ROOT = Path(__file__).resolve().parent
ACCOUNTS_FILE = ROOT / "accounts.json"
AUTH_SALT = "FYU-REG-115-RBAC"


def hash_password(password: str, salt: str = AUTH_SALT) -> str:
    raw = f"{salt}:{password}".encode("utf-8")
    return hashlib.sha256(raw).hexdigest()


def verify_password(password: str, password_hash: str, salt: str = AUTH_SALT) -> bool:
    return hash_password(password, salt) == password_hash


def load_accounts() -> List[Dict]:
    if not ACCOUNTS_FILE.exists():
        return []
    return json.loads(ACCOUNTS_FILE.read_text(encoding="utf-8"))


def save_accounts(accounts: List[Dict]) -> None:
    ACCOUNTS_FILE.write_text(json.dumps(accounts, ensure_ascii=False, indent=2), encoding="utf-8")


def sanitize_account(acc: Dict) -> Dict:
    return {
        "staff_id": acc["staff_id"],
        "name": acc["name"],
        "category": acc["category"],
        "role": acc["role"],
        "allowed_sheets": acc["allowed_sheets"],
        "passwordless": bool(acc.get("passwordless", False)),
        "active": acc.get("active", True),
        "protected": acc.get("protected", False),
    }


def authenticate(staff_id: str, password: str = "") -> Optional[Dict]:
    sid = (staff_id or "").strip().upper()
    if not sid:
        return None
    for acc in load_accounts():
        if acc.get("staff_id", "").upper() == sid and acc.get("active", True):
            if acc.get("passwordless"):
                return sanitize_account(acc)
            if password and verify_password(password, acc.get("password_hash", "")):
                return sanitize_account(acc)
    return None


def can_access_sheet(user: Optional[Dict], sheet_name: str) -> bool:
    if not user:
        return False
    if user.get("role") == "admin" or "*" in user.get("allowed_sheets", []):
        return True
    return sheet_name in user.get("allowed_sheets", [])
