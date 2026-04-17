# utils.py

import os
import re
import json
from datetime import datetime


def ensure_dir(path: str):
    """确保目录存在"""
    if not os.path.exists(path):
        os.makedirs(path, exist_ok=True)


def now_str() -> str:
    """当前时间字符串，适合文件名"""
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def clean_filename(name: str) -> str:
    """清理文件名中的非法字符"""
    return re.sub(r'[\\/*?:"<>|]', "_", name)


def save_text(filepath: str, content: str):
    """保存文本"""
    with open(filepath, "w", encoding="utf-8") as f:
        f.write(content)


def save_json(filepath: str, data):
    """保存 JSON"""
    with open(filepath, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def load_json(filepath: str):
    """读取 JSON"""
    with open(filepath, "r", encoding="utf-8") as f:
        return json.load(f)