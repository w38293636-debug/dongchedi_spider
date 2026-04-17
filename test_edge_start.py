# -*- coding: utf-8 -*-
"""
测试 Edge + Selenium 是否能正常启动
文件名：test_edge_start.py
"""

import os
import sys
import time
import tempfile
from pathlib import Path

from selenium import webdriver
from selenium.webdriver.edge.service import Service
from selenium.webdriver.edge.options import Options


def find_edge_binary():
    candidates = [
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    ]
    for p in candidates:
        if os.path.exists(p):
            return p
    return None


def build_driver():
    edge_binary = find_edge_binary()
    if not edge_binary:
        raise FileNotFoundError("未找到 Edge 浏览器 msedge.exe")

    # 每次给 Selenium 一个独立的临时用户目录，避免和你平时打开的 Edge 冲突
    temp_user_data_dir = Path(tempfile.gettempdir()) / f"edge_selenium_profile_{int(time.time())}"
    temp_user_data_dir.mkdir(parents=True, exist_ok=True)

    options = Options()
    options.binary_location = edge_binary

    # 关键：独立用户目录
    options.add_argument(f"--user-data-dir={temp_user_data_dir}")

    # 稳定启动参数
    options.add_argument("--no-first-run")
    options.add_argument("--no-default-browser-check")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument("--disable-gpu")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--window-size=1400,1000")
    options.add_argument("--remote-allow-origins=*")

    # 先不要 headless，先确保能正常打开
    # options.add_argument("--headless=new")

    # 输出 driver 日志，便于定位问题
    driver_log = str(Path.cwd() / "msedgedriver_debug.log")
    service = Service(log_output=driver_log)

    print(f"[INFO] Edge 浏览器: {edge_binary}")
    print(f"[INFO] 临时用户目录: {temp_user_data_dir}")
    print(f"[INFO] Driver 日志: {driver_log}")

    driver = webdriver.Edge(service=service, options=options)
    driver.set_page_load_timeout(60)
    return driver


def main():
    driver = None
    try:
        driver = build_driver()
        driver.get("https://www.dongchedi.com/")
        print("[OK] Edge 启动成功")
        print("[OK] 当前页面标题：", driver.title)
        time.sleep(5)
    except Exception as e:
        print("[ERROR] Edge 启动失败：", repr(e))
        raise
    finally:
        if driver:
            try:
                driver.quit()
            except Exception:
                pass


if __name__ == "__main__":
    main()