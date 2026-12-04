#!/usr/bin/env python
# coding: utf-8

"""
帳號設定模組 - 從 .env 的 ACCOUNTS 二維陣列依 ACCOUNT_INDEX 取得目前帳號
ACCOUNT_INDEX < 0（例如 -1）代表依序執行 ACCOUNTS 中所有帳號
"""

import os
import re

# 多帳號模式時，由主程式透過 set_current_index() 指定目前執行的帳號
_current_index = None


def load_accounts() -> list:
    """解析 .env 的 ACCOUNTS=[[ID,Name],[ID,Name]]，回傳 [(id_number, name), ...]"""
    raw = os.getenv('ACCOUNTS', '')
    accounts = []
    for inner in re.findall(r'\[([^\[\]]*)\]', raw):
        parts = [p.strip().strip('"\'') for p in inner.split(',')]
        if parts and parts[0]:
            accounts.append((parts[0], parts[1] if len(parts) > 1 else ''))
    return accounts


def get_account_index() -> int:
    """讀取 .env 的 ACCOUNT_INDEX（從 0 開始；< 0 代表全部帳號）"""
    try:
        return int(os.getenv('ACCOUNT_INDEX', '0'))
    except ValueError:
        return 0


def get_target_indices() -> list:
    """回傳本次要執行的帳號索引清單：ACCOUNT_INDEX < 0 時為全部帳號，否則僅該帳號"""
    accounts = load_accounts()
    index = get_account_index()
    if index < 0:
        return list(range(len(accounts)))
    return [index]


def set_current_index(index: int):
    """指定目前執行的帳號索引（多帳號模式用）"""
    global _current_index
    _current_index = index


def get_current_account() -> tuple:
    """回傳目前帳號 (id_number, name)，找不到則回傳 ('', '')"""
    accounts = load_accounts()
    index = _current_index if _current_index is not None else get_account_index()
    if 0 <= index < len(accounts):
        return accounts[index]
    return ('', '')


def get_folder_name() -> str:
    """log / screenshots 子資料夾名稱：優先使用 Name，否則使用身份證字號"""
    id_number, name = get_current_account()
    return (name or id_number or 'default').strip()
