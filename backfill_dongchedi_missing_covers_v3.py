# -*- coding: utf-8 -*-
"""
文件名：backfill_dongchedi_missing_covers_v3.py

作用：
1. 从最新的 no_cover_rows.csv 中读取无封面车型
2. 打开懂车帝车型参数页
3. 自动提取页面中的候选图片链接
4. 过滤占位图 / 静态资源图 / 二维码图 / logo 图
5. 回填真正的车型封面图
6. 输出补图结果和日志

说明：
- 这是完整可运行版
- 默认 LIMIT=100 先测试
- 测试没问题后，把 LIMIT 改成 None 或更大即可全量跑
"""

import os
import re
import json
import time
import math
import html
import shutil
import tempfile
from pathlib import Path
from datetime import datetime
from urllib.parse import unquote

import pandas as pd

from selenium import webdriver
from selenium.webdriver.edge.service import Service
from selenium.webdriver.edge.options import Options


# =========================
# 基础配置
# =========================

PROJECT_DIR = Path(r"E:\python-study\dongchedi_spider")

# 清洗输出目录（你现在最新版本是 v5）
CLEAN_OUTPUT_DIR = PROJECT_DIR / "dongchedi_clean_output_v5"

# 补图输出目录
BACKFILL_OUTPUT_DIR = PROJECT_DIR / "dongchedi_cover_backfill_output_v3"
BACKFILL_DATA_DIR = BACKFILL_OUTPUT_DIR / "data"
BACKFILL_LOG_DIR = BACKFILL_OUTPUT_DIR / "logs"
BACKFILL_DEBUG_DIR = BACKFILL_OUTPUT_DIR / "debug"

# 是否限制测试数量
LIMIT = 100   # 先测试。全量跑时改成 None

# 页面等待时间
PAGE_WAIT_SECONDS = 4
PAGE_TIMEOUT = 60

# 每处理多少条保存一次中间结果
SAVE_EVERY = 20

# 浏览器是否显示
HEADLESS = False   # 先 False，稳定后你可以改 True


# =========================
# 工具函数
# =========================

def ensure_dirs():
    BACKFILL_DATA_DIR.mkdir(parents=True, exist_ok=True)
    BACKFILL_LOG_DIR.mkdir(parents=True, exist_ok=True)
    BACKFILL_DEBUG_DIR.mkdir(parents=True, exist_ok=True)


def now_str():
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def is_blank(x):
    if x is None:
        return True
    if isinstance(x, float) and math.isnan(x):
        return True
    s = str(x).strip()
    return s == "" or s.lower() in {"nan", "none", "null"}


def safe_str(x):
    if x is None:
        return ""
    if isinstance(x, float) and math.isnan(x):
        return ""
    return str(x).strip()


def clean_text(x):
    s = safe_str(x)
    s = s.replace("\u3000", " ").replace("\xa0", " ").strip()
    return s


def normalize_url(url: str) -> str:
    """
    规范化图片 URL
    """
    if is_blank(url):
        return ""

    url = html.unescape(str(url)).strip().strip('"').strip("'")

    # 有些可能是 //xxx
    if url.startswith("//"):
        url = "https:" + url

    # 有些字符串里带转义
    url = url.replace("\\u002F", "/").replace("\\/", "/")

    # 懂车帝常见图链接，有 http 或 https 都保留
    return url.strip()


def find_latest_file(folder: Path, pattern: str):
    files = sorted(folder.glob(pattern), key=lambda p: p.stat().st_mtime, reverse=True)
    return files[0] if files else None


def read_csv_auto(path: Path):
    """
    尽量稳一点读取 CSV
    """
    encodings = ["utf-8-sig", "utf-8", "gb18030", "gbk"]
    last_err = None
    for enc in encodings:
        try:
            return pd.read_csv(path, encoding=enc)
        except Exception as e:
            last_err = e
    raise last_err


def save_csv_excel(df: pd.DataFrame, csv_path: Path, xlsx_path: Path):
    df.to_csv(csv_path, index=False, encoding="utf-8-sig")
    print(f"[INFO] CSV 已保存: {csv_path}")
    try:
        df.to_excel(xlsx_path, index=False)
        print(f"[INFO] Excel 已保存: {xlsx_path}")
    except Exception as e:
        print(f"[WARN] Excel 保存失败: {e}")


# =========================
# 浏览器相关
# =========================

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
        raise FileNotFoundError("未找到 Edge 浏览器，请确认已安装 Edge")

    temp_root = Path(tempfile.gettempdir()) / "dongchedi_edge_profiles_v3"
    temp_root.mkdir(parents=True, exist_ok=True)

    profile_dir = temp_root / f"profile_{int(time.time())}"
    profile_dir.mkdir(parents=True, exist_ok=True)

    driver_log = str(BACKFILL_LOG_DIR / f"{now_str()}_msedgedriver_debug.log")

    options = Options()
    options.binary_location = edge_binary

    # 关键：独立 profile
    options.add_argument(f"--user-data-dir={profile_dir}")

    # 稳定参数
    options.add_argument("--no-first-run")
    options.add_argument("--no-default-browser-check")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument("--disable-gpu")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--window-size=1400,1000")
    options.add_argument("--remote-allow-origins=*")

    if HEADLESS:
        options.add_argument("--headless=new")

    service = Service(log_output=driver_log)

    print(f"[INFO] 浏览器: {edge_binary}")
    print(f"[INFO] Selenium 用户目录: {profile_dir}")
    print(f"[INFO] Driver 日志: {driver_log}")

    driver = webdriver.Edge(service=service, options=options)
    driver.set_page_load_timeout(PAGE_TIMEOUT)
    return driver


# =========================
# 数据读取
# =========================

def find_no_cover_file():
    debug_dir = CLEAN_OUTPUT_DIR / "debug"
    if not debug_dir.exists():
        raise FileNotFoundError(f"未找到 debug 目录：{debug_dir}")

    file_path = find_latest_file(debug_dir, "*_no_cover_rows.csv")
    if not file_path:
        raise FileNotFoundError(f"未找到 no_cover_rows 文件：{debug_dir}")
    return file_path


def load_no_cover_rows():
    file_path = find_no_cover_file()
    print("[INFO] 读取 no_cover_rows ...")
    print(f"[INFO] 文件: {file_path}")

    df = read_csv_auto(file_path)

    # 统一关键列
    for col in ["car_id", "series_name", "car_name", "car_url", "brand_name", "cover_url"]:
        if col not in df.columns:
            df[col] = ""

    # 只保留 car_id 非空
    df = df[~df["car_id"].isna()].copy()

    # car_id 尽量转字符串后再转数字形式
    def norm_car_id(x):
        s = safe_str(x)
        if not s:
            return ""
        if s.endswith(".0"):
            s = s[:-2]
        return s

    df["car_id"] = df["car_id"].apply(norm_car_id)
    df["car_name"] = df["car_name"].apply(clean_text)
    df["series_name"] = df["series_name"].apply(clean_text)
    df["brand_name"] = df["brand_name"].apply(clean_text)
    df["car_url"] = df["car_url"].apply(clean_text)
    df["cover_url"] = df["cover_url"].apply(normalize_url)

    # 只取真正没 cover 的
    df = df[df["cover_url"].apply(is_blank)].copy()

    # 没 car_url 的尝试补一个
    def fill_car_url(row):
        current = safe_str(row.get("car_url", ""))
        car_id = safe_str(row.get("car_id", ""))
        if current:
            return current
        if car_id:
            return f"https://www.dongchedi.com/auto/params-carIds-{car_id}"
        return ""

    df["car_url"] = df.apply(fill_car_url, axis=1)

    # 去重
    df = df.drop_duplicates(subset=["car_id"]).reset_index(drop=True)
    return df


# =========================
# 图片过滤与评分
# =========================

BAD_URL_KEYWORDS = [
    "code-icon-bg",
    "qrcode",
    "qr_code",
    "qr-code",
    "logo",
    "icon",
    "sprite",
    "favicon",
    "avatar",
    "default-avatar",
    "placeholder",
    "blank",
    "empty",
    "no-image",
    "site-logo",
    "static/images",
    "/_next/static/",
    "obj/motor-fe-static",
]

GOOD_URL_KEYWORDS = [
    "motor-mis-img",
    "tos-cn-i-dcdx",
    "dcd.byteimg.com",
    "dcarimg.com",
    "dcarstatic.com",
]

IMAGE_EXT_HINTS = [
    ".jpg", ".jpeg", ".png", ".webp", ".image"
]


def looks_like_image_url(url: str) -> bool:
    if is_blank(url):
        return False
    u = normalize_url(url)
    if not u:
        return False

    if not (u.startswith("http://") or u.startswith("https://") or u.startswith("//")):
        return False

    low = u.lower()

    # 必须至少有图像特征
    if any(ext in low for ext in IMAGE_EXT_HINTS):
        return True
    if "byteimg.com" in low or "dcarstatic.com" in low or "dcarimg.com" in low:
        return True
    return False


def is_bad_image_url(url: str) -> bool:
    if is_blank(url):
        return True
    u = normalize_url(url).lower()
    if not u:
        return True

    for kw in BAD_URL_KEYWORDS:
        if kw in u:
            return True

    # 明显像纯背景/纯前端资源
    if "motor-fe-static" in u and "mis-img" not in u and "tos-cn-i-dcdx" not in u:
        return True

    return False


def score_image_url(url: str, page_text: str = "", car_name: str = "", series_name: str = "") -> int:
    """
    给候选图片打分
    """
    u = normalize_url(url)
    if not u:
        return -999

    low = u.lower()
    score = 0

    # 基础图像判定
    if looks_like_image_url(u):
        score += 10
    else:
        score -= 20

    # 车型图常见域名加分
    for kw in GOOD_URL_KEYWORDS:
        if kw in low:
            score += 20

    # 假图减分
    for kw in BAD_URL_KEYWORDS:
        if kw in low:
            score -= 100

    # 大图通常更靠谱
    if "640:0" in low:
        score += 25
    if "1200:0" in low:
        score += 20
    if "120:0" in low:
        score -= 10

    # original 常常比缩略更靠谱
    if "original" in low:
        score += 12

    # 图片参数特征
    if "psm=motor.pc_car.api" in low:
        score += 12

    # 明显是静态站点资源
    if "/_next/static/" in low:
        score -= 80

    # 轻微奖励：如果 URL 里出现常见车型图目录
    if "motor-mis-img" in low:
        score += 15
    if "tos-cn-i-dcdx" in low:
        score += 10

    # 如果页面文本里带这个链接旁边出现“实拍/外观/官图”等，可后续扩展
    # 当前版本先不做复杂 DOM 语义判断

    return score


def extract_urls_from_text(text: str):
    """
    从 page_source 里提取所有可能 URL
    """
    if is_blank(text):
        return []

    text = str(text)

    # 先反转义一次
    text = text.replace("\\u002F", "/").replace("\\/", "/")
    text = html.unescape(text)

    patterns = [
        r'https?://[^\s"\'<>\\]+',
        r'//[^\s"\'<>\\]+',
    ]

    urls = []
    for pat in patterns:
        for m in re.findall(pat, text):
            urls.append(m)

    return urls


def collect_candidate_images(driver, car_name="", series_name=""):
    """
    多路提取候选图片：
    1. DOM img[src]
    2. DOM source[srcset]
    3. 页面 HTML 正则抓取
    """
    candidates = []

    # 1) DOM img[src]
    try:
        imgs = driver.find_elements("tag name", "img")
        for img in imgs:
            src = img.get_attribute("src")
            data_src = img.get_attribute("data-src")
            alt = img.get_attribute("alt")
            cls = img.get_attribute("class")
            if src:
                candidates.append({
                    "url": src,
                    "from": "dom_img_src",
                    "alt": safe_str(alt),
                    "class": safe_str(cls),
                })
            if data_src:
                candidates.append({
                    "url": data_src,
                    "from": "dom_img_data_src",
                    "alt": safe_str(alt),
                    "class": safe_str(cls),
                })
    except Exception:
        pass

    # 2) DOM source[srcset]
    try:
        sources = driver.find_elements("tag name", "source")
        for s in sources:
            srcset = s.get_attribute("srcset")
            cls = s.get_attribute("class")
            if srcset:
                parts = re.split(r"[,\s]+", srcset)
                for p in parts:
                    if p and (p.startswith("http") or p.startswith("//")):
                        candidates.append({
                            "url": p,
                            "from": "dom_source_srcset",
                            "alt": "",
                            "class": safe_str(cls),
                        })
    except Exception:
        pass

    # 3) HTML 正则
    page_source = ""
    try:
        page_source = driver.page_source
    except Exception:
        page_source = ""

    html_urls = extract_urls_from_text(page_source)
    for u in html_urls:
        candidates.append({
            "url": u,
            "from": "page_source_regex",
            "alt": "",
            "class": "",
        })

    # 清理和去重
    result = []
    seen = set()
    for item in candidates:
        u = normalize_url(item.get("url", ""))
        if not u:
            continue
        if not looks_like_image_url(u):
            continue

        key = u.strip()
        if key in seen:
            continue
        seen.add(key)

        item["url"] = u
        item["score"] = score_image_url(
            u,
            page_text=page_source,
            car_name=car_name,
            series_name=series_name
        )
        item["is_bad"] = is_bad_image_url(u)
        result.append(item)

    # 按分数倒序
    result.sort(key=lambda x: x["score"], reverse=True)
    return result


def choose_best_cover(candidates):
    """
    从候选里挑出最佳 cover
    """
    if not candidates:
        return "", "no_candidate"

    # 先选非坏图
    good = [x for x in candidates if not x["is_bad"]]

    # 分数阈值，避免乱选
    good = [x for x in good if x["score"] >= 20]

    if not good:
        return "", "no_valid_candidate"

    best = good[0]
    return best["url"], f"selected:{best['from']}|score={best['score']}"


# =========================
# 单条补图
# =========================

def backfill_one(driver, row: dict):
    car_id = safe_str(row.get("car_id"))
    car_name = clean_text(row.get("car_name"))
    series_name = clean_text(row.get("series_name"))
    car_url = safe_str(row.get("car_url"))

    if not car_url:
        return {
            "car_id": car_id,
            "car_name": car_name,
            "series_name": series_name,
            "car_url": "",
            "success": 0,
            "cover_url": "",
            "reason": "empty_car_url",
            "candidate_count": 0,
        }, []

    try:
        driver.get(car_url)
        time.sleep(PAGE_WAIT_SECONDS)

        candidates = collect_candidate_images(
            driver=driver,
            car_name=car_name,
            series_name=series_name
        )

        cover_url, reason = choose_best_cover(candidates)

        return {
            "car_id": car_id,
            "car_name": car_name,
            "series_name": series_name,
            "car_url": car_url,
            "success": 1 if cover_url else 0,
            "cover_url": cover_url,
            "reason": reason,
            "candidate_count": len(candidates),
        }, candidates

    except Exception as e:
        return {
            "car_id": car_id,
            "car_name": car_name,
            "series_name": series_name,
            "car_url": car_url,
            "success": 0,
            "cover_url": "",
            "reason": f"exception:{repr(e)}",
            "candidate_count": 0,
        }, []


# =========================
# 主流程
# =========================

def main():
    ensure_dirs()
    ts = now_str()

    df_no_cover = load_no_cover_rows()
    print(f"[INFO] 无封面车型数: {len(df_no_cover)}")

    if LIMIT is not None:
        df_task = df_no_cover.head(LIMIT).copy()
    else:
        df_task = df_no_cover.copy()

    print(f"[INFO] 当前测试限制 LIMIT={LIMIT}，实际处理: {len(df_task)}")
    print(f"[INFO] 本次待处理: {len(df_task)}")

    result_rows = []
    log_rows = []
    debug_candidate_rows = []

    driver = None
    success_count = 0
    fail_count = 0

    try:
        driver = build_driver()

        total = len(df_task)
        for idx, (_, row) in enumerate(df_task.iterrows(), start=1):
            row_dict = row.to_dict()
            car_id = safe_str(row_dict.get("car_id"))
            series_name = clean_text(row_dict.get("series_name"))
            car_name = clean_text(row_dict.get("car_name"))
            car_url = safe_str(row_dict.get("car_url"))

            print(f"\n[INFO] ===== {idx}/{total} 补图 car_id={car_id} {series_name} {car_name} =====")
            print(f"[INFO] car_url: {car_url}")

            result, candidates = backfill_one(driver, row_dict)

            if result["success"] == 1:
                success_count += 1
                print(f"[INFO] 补图成功: {result['cover_url']}")
            else:
                fail_count += 1
                print(f"[WARN] 补图失败: {result['reason']}")

            result_rows.append(result)

            log_rows.append({
                "index": idx,
                "car_id": car_id,
                "series_name": series_name,
                "car_name": car_name,
                "car_url": car_url,
                "success": result["success"],
                "reason": result["reason"],
                "cover_url": result["cover_url"],
                "candidate_count": result["candidate_count"],
                "crawl_time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            })

            # 候选调试表
            top_n = candidates[:30]
            for rank, c in enumerate(top_n, start=1):
                debug_candidate_rows.append({
                    "car_id": car_id,
                    "series_name": series_name,
                    "car_name": car_name,
                    "car_url": car_url,
                    "rank": rank,
                    "candidate_url": c.get("url", ""),
                    "score": c.get("score", ""),
                    "is_bad": c.get("is_bad", ""),
                    "from": c.get("from", ""),
                    "alt": c.get("alt", ""),
                    "class": c.get("class", ""),
                })

            # 中间保存
            if idx % SAVE_EVERY == 0 or idx == total:
                df_result = pd.DataFrame(result_rows)
                df_log = pd.DataFrame(log_rows)
                df_debug = pd.DataFrame(debug_candidate_rows)

                save_csv_excel(
                    df_result,
                    BACKFILL_DATA_DIR / f"{ts}_backfill_cover_result.csv",
                    BACKFILL_DATA_DIR / f"{ts}_backfill_cover_result.xlsx"
                )
                save_csv_excel(
                    df_log,
                    BACKFILL_LOG_DIR / f"{ts}_backfill_logs.csv",
                    BACKFILL_LOG_DIR / f"{ts}_backfill_logs.xlsx"
                )
                if len(df_debug) > 0:
                    save_csv_excel(
                        df_debug,
                        BACKFILL_DEBUG_DIR / f"{ts}_candidate_debug.csv",
                        BACKFILL_DEBUG_DIR / f"{ts}_candidate_debug.xlsx"
                    )

    finally:
        if driver:
            try:
                driver.quit()
            except Exception:
                pass

    print("\n[INFO] 全部完成")
    print(f"[INFO] 本次待补车型数: {len(df_task)}")
    print(f"[INFO] 成功补图数: {success_count}")
    print(f"[INFO] 失败数: {fail_count}")


if __name__ == "__main__":
    main()