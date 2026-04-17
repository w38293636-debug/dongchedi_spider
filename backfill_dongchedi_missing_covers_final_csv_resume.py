# -*- coding: utf-8 -*-
"""
backfill_dongchedi_missing_covers_final_csv_resume.py

最终版特性：
1. 从 no_cover_rows.csv 读取无封面车型
2. 打开懂车帝车型参数页 https://www.dongchedi.com/auto/params-carIds-{car_id}
3. 提取页面候选图片
4. 使用“偏宽松但过滤明显UI图”的策略选图
5. 全量跑，不保存 Excel，只保存 CSV
6. 支持断点续跑
7. 自动跳过已经成功处理过的 car_id
8. 定期保存 result.csv / logs.csv / candidate_debug.csv

建议：
- 第一次先跑全量
- 后续如果中断，直接重新运行本脚本，会自动续跑
"""

import os
import re
import time
import json
import traceback
from datetime import datetime
from urllib.parse import urlparse

import pandas as pd

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.edge.service import Service as EdgeService
from selenium.webdriver.edge.options import Options as EdgeOptions
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC


# =========================================================
# 配置区
# =========================================================

# 输入文件
INPUT_CSV = r"E:\python-study\dongchedi_spider\dongchedi_clean_output_v5\debug\20260320_105138_no_cover_rows.csv"

# 输出目录
OUTPUT_BASE_DIR = r"E:\python-study\dongchedi_spider\dongchedi_cover_backfill_output_final_csv"

# Edge 浏览器路径
EDGE_BINARY = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"

# None / 0 = 不限制，全量跑
LIMIT = None

# 每多少条保存一次
SAVE_EVERY = 200

# 页面加载相关
PAGE_LOAD_TIMEOUT = 25
WAIT_TIMEOUT = 12
PAGE_EXTRA_SLEEP = 1.0

# 是否无头
HEADLESS = False

# 是否开启候选调试保存
SAVE_CANDIDATE_DEBUG = True

# 候选调试最多保留多少条，避免太大。None 表示全存
MAX_CANDIDATE_DEBUG_ROWS = None

# 车型页地址
CAR_URL_TEMPLATE = "https://www.dongchedi.com/auto/params-carIds-{}"


# =========================================================
# 列名候选
# =========================================================

POSSIBLE_CAR_ID_COLS = ["car_id", "车型ID", "id", "carId"]
POSSIBLE_MODEL_NAME_COLS = ["model_name", "car_name", "车型名称", "车型名", "name", "trim_name"]
POSSIBLE_SERIES_NAME_COLS = ["series_name", "车系", "车系名称", "series"]
POSSIBLE_BRAND_NAME_COLS = ["brand_name", "品牌", "品牌名称", "brand"]


# =========================================================
# 过滤规则
# =========================================================

# 强过滤：站点静态/UI图
BAD_URL_KEYS = [
    "motor-fe-static",
    "_next/static",
    "jump-top",
    "back-top",
    "backtop",
    "go-top",
    "totop",
    "icon",
    "icons",
    "logo",
    "sprite",
    "btn",
    "button",
    "arrow",
    "close",
    "share",
    "qrcode",
    "avatar",
    "header-bg",
    "footer-bg",
]

# 默认图/占位图/可疑图
PLACEHOLDER_KEYS = [
    "5abd91f2ffd465afae0dfa4af140368f",
    "00412c5f8bcb270239ecc5da7a6fadb0",
    "4fbb15493036489f950935fa4d86dd8e",
    "tplv-dcdx-default",
]

# 偏好的车型图片 URL 特征
GOOD_URL_KEYS = [
    "p3-dcd.byteimg.com",
    "p6-dcd.byteimg.com",
    "p9-dcd.byteimg.com",
    "tos-cn-i-dcdx",
    "motor-mis-img",
]

BAD_CLASS_KEYS = [
    "icon",
    "logo",
    "btn",
    "button",
    "arrow",
    "close",
    "share",
    "avatar",
    "qrcode",
    "toolbar",
    "header",
    "footer",
    "float",
    "fixed",
]

GOOD_CLASS_KEYS = [
    "cover",
    "main",
    "gallery",
    "banner",
    "swiper",
    "carousel",
    "vehicle",
    "car",
    "photo",
    "image",
]

BAD_TEXT_KEYS = [
    "回到顶部",
    "顶部",
    "分享",
    "扫码",
    "二维码",
    "关闭",
    "按钮",
    "logo",
]

GOOD_TEXT_KEYS = [
    "实拍",
    "外观",
    "图片",
    "车型",
    "车图",
    "参数",
]

# 图片尺寸硬过滤
MIN_IMG_WIDTH_HARD = 100
MIN_IMG_HEIGHT_HARD = 60

# 评分通过阈值
MIN_ACCEPT_SCORE = 10


# =========================================================
# 工具函数
# =========================================================

def now_str() -> str:
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def ensure_dir(path: str):
    os.makedirs(path, exist_ok=True)


def safe_print(msg: str):
    print(msg, flush=True)


def sanitize_text(x) -> str:
    if x is None:
        return ""
    s = str(x).strip()
    s = re.sub(r"\s+", " ", s)
    return s


def guess_col(df: pd.DataFrame, candidates):
    cols_lower = {c.lower(): c for c in df.columns}
    for c in candidates:
        if c in df.columns:
            return c
        if c.lower() in cols_lower:
            return cols_lower[c.lower()]
    return None


def normalize_url(url: str) -> str:
    if not url:
        return ""
    return re.sub(r"\s+", "", str(url).strip())


def contains_any_key(text: str, keys) -> bool:
    t = (text or "").lower()
    return any(k.lower() in t for k in keys)


def looks_like_image_url(url: str) -> bool:
    if not url:
        return False
    url = normalize_url(url)
    if not url.startswith(("http://", "https://")):
        return False
    if "data:image" in url.lower():
        return False
    return bool(
        re.search(
            r"^https?://[^\"'\s>]+?\.(?:jpg|jpeg|png|webp|image)(?:\?[^\"'\s>]*)?$",
            url,
            re.IGNORECASE,
        )
    )


def is_bad_static_ui_url(url: str) -> bool:
    return contains_any_key(url, BAD_URL_KEYS)


def is_placeholder_url(url: str) -> bool:
    return contains_any_key(url, PLACEHOLDER_KEYS)


def is_good_vehicle_cdn_url(url: str) -> bool:
    return contains_any_key(url, GOOD_URL_KEYS)


def url_filename(url: str) -> str:
    try:
        return os.path.basename(urlparse(url).path)
    except Exception:
        return ""


def extract_hash_like_token(url: str) -> str:
    if not url:
        return ""
    m = re.search(r"/([0-9a-f]{16,64})(?:~|\.|/)", url, re.IGNORECASE)
    if m:
        return m.group(1)
    fname = url_filename(url)
    if fname:
        m2 = re.search(r"([0-9a-f]{16,64})", fname, re.IGNORECASE)
        if m2:
            return m2.group(1)
    return ""


def split_keywords(name: str):
    name = sanitize_text(name)
    if not name:
        return []

    tokens = set()
    tokens.add(name.lower())

    for p in re.split(r"[\s\-_+/（）()·]+", name):
        p = p.strip().lower()
        if len(p) >= 2:
            tokens.add(p)

    for p in re.findall(r"[A-Za-z0-9\.\-]+", name):
        p = p.strip().lower()
        if len(p) >= 2:
            tokens.add(p)

    for p in re.findall(r"[\u4e00-\u9fff]{2,}", name):
        p = p.strip().lower()
        if len(p) >= 2:
            tokens.add(p)

    return sorted(tokens, key=lambda x: (-len(x), x))


def safe_get_attr(el, attr: str):
    try:
        val = el.get_attribute(attr)
        return val if val is not None else ""
    except Exception:
        return ""


def safe_get_text(el):
    try:
        return sanitize_text(el.text)
    except Exception:
        return ""


def element_rect(el):
    try:
        r = el.rect
        return {
            "x": r.get("x", 0),
            "y": r.get("y", 0),
            "width": r.get("width", 0),
            "height": r.get("height", 0),
        }
    except Exception:
        return {"x": 0, "y": 0, "width": 0, "height": 0}


def save_dataframe_csv(df: pd.DataFrame, csv_path: str):
    try:
        df.to_csv(csv_path, index=False, encoding="utf-8-sig")
        safe_print(f"[INFO] CSV 已保存: {csv_path}")
    except Exception as e:
        safe_print(f"[WARN] 保存 CSV 失败: {csv_path} | {e}")


def build_driver(profile_dir: str, driver_log_path: str):
    options = EdgeOptions()
    options.binary_location = EDGE_BINARY

    if HEADLESS:
        options.add_argument("--headless=new")

    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument("--disable-gpu")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--lang=zh-CN")
    options.add_argument("--window-size=1600,2400")
    options.add_argument(f"--user-data-dir={profile_dir}")
    options.add_argument("--start-maximized")
    options.add_experimental_option("excludeSwitches", ["enable-automation"])
    options.add_experimental_option("useAutomationExtension", False)

    service = EdgeService(log_path=driver_log_path)
    driver = webdriver.Edge(service=service, options=options)
    driver.set_page_load_timeout(PAGE_LOAD_TIMEOUT)

    try:
        driver.execute_cdp_cmd(
            "Page.addScriptToEvaluateOnNewDocument",
            {
                "source": """
                    Object.defineProperty(navigator, 'webdriver', {get: () => undefined});
                    Object.defineProperty(navigator, 'languages', {get: () => ['zh-CN', 'zh', 'en']});
                    Object.defineProperty(navigator, 'platform', {get: () => 'Win32'});
                """
            },
        )
    except Exception:
        pass

    return driver


# =========================================================
# 候选图逻辑
# =========================================================

def should_drop_candidate_early(candidate: dict) -> (bool, str):
    """
    在评分前先做硬过滤。
    """
    url = candidate.get("url", "") or ""
    cls = (candidate.get("class", "") or "").lower()
    alt_text = (candidate.get("alt", "") or "").lower()
    title_text = (candidate.get("title", "") or "").lower()
    parent_text = (candidate.get("parent_text", "") or "").lower()
    nearby_text = (candidate.get("nearby_text", "") or "").lower()
    width = int(candidate.get("width", 0) or 0)
    height = int(candidate.get("height", 0) or 0)

    text_all = " ".join([alt_text, title_text, parent_text, nearby_text])

    if not looks_like_image_url(url):
        return True, "非有效图片URL"

    if is_bad_static_ui_url(url):
        return True, "命中站点静态/UI图黑名单"

    if width > 0 and width < MIN_IMG_WIDTH_HARD:
        return True, f"宽度过小:{width}"

    if height > 0 and height < MIN_IMG_HEIGHT_HARD:
        return True, f"高度过小:{height}"

    if contains_any_key(cls, BAD_CLASS_KEYS):
        return True, "class像UI元素"

    if contains_any_key(text_all, BAD_TEXT_KEYS):
        return True, "文本像UI元素"

    return False, ""


def score_candidate(candidate: dict, model_name: str, series_name: str, brand_name: str, page_title: str):
    score = 0
    reasons = []

    url = candidate.get("url", "") or ""
    cls = candidate.get("class", "") or ""
    alt_text = candidate.get("alt", "") or ""
    title_text = candidate.get("title", "") or ""
    parent_text = candidate.get("parent_text", "") or ""
    nearby_text = candidate.get("nearby_text", "") or ""
    width = int(candidate.get("width", 0) or 0)
    height = int(candidate.get("height", 0) or 0)
    y = int(candidate.get("y", 999999) or 999999)
    source_type = candidate.get("source_type", "") or ""

    combined_text = " ".join([page_title, alt_text, title_text, parent_text, nearby_text]).lower()

    model_tokens = split_keywords(model_name)
    series_tokens = split_keywords(series_name)
    brand_tokens = split_keywords(brand_name)

    if looks_like_image_url(url):
        score += 20
        reasons.append("+20:有效图片URL")

    if is_good_vehicle_cdn_url(url):
        score += 30
        reasons.append("+30:命中车型图片CDN")

    if is_placeholder_url(url):
        score -= 60
        reasons.append("-60:命中占位图/可疑图")

    if source_type == "img_tag":
        score += 8
        reasons.append("+8:img标签")
    elif source_type == "background_image":
        score += 4
        reasons.append("+4:background-image")
    elif source_type == "meta_og_image":
        score += 2
        reasons.append("+2:og:image")

    if width >= 600:
        score += 18
        reasons.append("+18:宽>=600")
    elif width >= 400:
        score += 12
        reasons.append("+12:宽>=400")
    elif width >= 200:
        score += 6
        reasons.append("+6:宽>=200")

    if height >= 300:
        score += 10
        reasons.append("+10:高>=300")
    elif height >= 150:
        score += 6
        reasons.append("+6:高>=150")
    elif height >= 80:
        score += 2
        reasons.append("+2:高>=80")

    if 80 <= y <= 1400:
        score += 10
        reasons.append("+10:位置像主图区")
    elif 1400 < y <= 2600:
        score += 4
        reasons.append("+4:位置尚可")

    if contains_any_key(cls, GOOD_CLASS_KEYS):
        score += 8
        reasons.append("+8:class像主图容器")

    if contains_any_key(combined_text, GOOD_TEXT_KEYS):
        score += 4
        reasons.append("+4:文本像车图语义")

    matched_model = sum(1 for t in model_tokens[:10] if t and t in combined_text)
    matched_series = sum(1 for t in series_tokens[:10] if t and t in combined_text)
    matched_brand = sum(1 for t in brand_tokens[:5] if t and t in combined_text)

    if matched_model >= 2:
        score += 24
        reasons.append(f"+24:命中车型词{matched_model}个")
    elif matched_model == 1:
        score += 12
        reasons.append("+12:命中车型词1个")

    if matched_series >= 2:
        score += 16
        reasons.append(f"+16:命中车系词{matched_series}个")
    elif matched_series == 1:
        score += 8
        reasons.append("+8:命中车系词1个")

    if matched_brand >= 1:
        score += 5
        reasons.append("+5:命中品牌词")

    return score, " | ".join(reasons)


def collect_img_candidates(driver, model_name="", series_name="", brand_name=""):
    candidates = []
    page_title = driver.title or ""

    try:
        WebDriverWait(driver, WAIT_TIMEOUT).until(
            EC.presence_of_element_located((By.TAG_NAME, "body"))
        )
    except Exception:
        pass

    time.sleep(PAGE_EXTRA_SLEEP)

    # 触发懒加载
    for y in [0, 350, 800, 1200, 1800]:
        try:
            driver.execute_script(f"window.scrollTo(0, {y});")
            time.sleep(0.25)
        except Exception:
            pass

    try:
        driver.execute_script("window.scrollTo(0, 0);")
        time.sleep(0.25)
    except Exception:
        pass

    # 1) img 标签
    try:
        imgs = driver.find_elements(By.TAG_NAME, "img")
        for idx, img in enumerate(imgs, start=1):
            srcs = [
                normalize_url(safe_get_attr(img, "currentSrc")),
                normalize_url(safe_get_attr(img, "src")),
                normalize_url(safe_get_attr(img, "data-src")),
                normalize_url(safe_get_attr(img, "data-original")),
            ]
            srcs = [s for s in srcs if s]
            srcs = list(dict.fromkeys(srcs))

            rect = element_rect(img)
            cls = safe_get_attr(img, "class")
            alt_text = safe_get_attr(img, "alt")
            title_text = safe_get_attr(img, "title")

            try:
                parent = img.find_element(By.XPATH, "./..")
                parent_text = safe_get_text(parent)[:300]
            except Exception:
                parent_text = ""

            try:
                nearby_text = driver.execute_script("""
                    const el = arguments[0];
                    let txt = '';
                    if (el && el.parentElement) txt += (el.parentElement.innerText || '') + ' ';
                    if (el && el.parentElement && el.parentElement.parentElement) txt += (el.parentElement.parentElement.innerText || '') + ' ';
                    return txt.slice(0, 500);
                """, img) or ""
            except Exception:
                nearby_text = ""

            for u in srcs:
                candidate = {
                    "source_type": "img_tag",
                    "url": u,
                    "class": cls,
                    "alt": alt_text,
                    "title": title_text,
                    "parent_text": parent_text,
                    "nearby_text": sanitize_text(nearby_text)[:500],
                    "x": rect["x"],
                    "y": rect["y"],
                    "width": rect["width"],
                    "height": rect["height"],
                    "page_title": page_title,
                    "model_name": model_name,
                    "series_name": series_name,
                    "brand_name": brand_name,
                    "raw_index": idx,
                }

                drop, _ = should_drop_candidate_early(candidate)
                if drop:
                    continue

                candidates.append(candidate)
    except Exception:
        pass

    # 2) background-image
    try:
        els = driver.find_elements(By.XPATH, "//*")
        for idx, el in enumerate(els[:500], start=1):
            try:
                style = driver.execute_script(
                    "return window.getComputedStyle(arguments[0]).backgroundImage;",
                    el
                )
                if not style or style == "none":
                    continue

                m = re.search(r'url\(["\']?(.*?)["\']?\)', style)
                if not m:
                    continue

                u = normalize_url(m.group(1))
                rect = element_rect(el)
                if rect["width"] < 180 or rect["height"] < 100:
                    continue

                cls = safe_get_attr(el, "class")
                title_text = safe_get_attr(el, "title")
                text = safe_get_text(el)[:300]

                candidate = {
                    "source_type": "background_image",
                    "url": u,
                    "class": cls,
                    "alt": "",
                    "title": title_text,
                    "parent_text": text,
                    "nearby_text": text,
                    "x": rect["x"],
                    "y": rect["y"],
                    "width": rect["width"],
                    "height": rect["height"],
                    "page_title": page_title,
                    "model_name": model_name,
                    "series_name": series_name,
                    "brand_name": brand_name,
                    "raw_index": idx,
                }

                drop, _ = should_drop_candidate_early(candidate)
                if drop:
                    continue

                candidates.append(candidate)
            except Exception:
                continue
    except Exception:
        pass

    # 3) og:image
    try:
        metas = driver.find_elements(By.XPATH, "//meta[@property='og:image' or @name='og:image']")
        for idx, m in enumerate(metas, start=1):
            u = normalize_url(safe_get_attr(m, "content"))
            candidate = {
                "source_type": "meta_og_image",
                "url": u,
                "class": "",
                "alt": "",
                "title": "",
                "parent_text": "",
                "nearby_text": "",
                "x": 0,
                "y": 0,
                "width": 0,
                "height": 0,
                "page_title": page_title,
                "model_name": model_name,
                "series_name": series_name,
                "brand_name": brand_name,
                "raw_index": idx,
            }

            drop, _ = should_drop_candidate_early(candidate)
            if drop:
                continue

            candidates.append(candidate)
    except Exception:
        pass

    # 去重
    dedup = {}
    for c in candidates:
        key = (
            c.get("source_type", ""),
            c.get("url", ""),
            c.get("x", 0),
            c.get("y", 0),
            c.get("width", 0),
            c.get("height", 0),
        )
        if key not in dedup:
            dedup[key] = c

    candidates = list(dedup.values())

    # 打分
    scored = []
    for c in candidates:
        score, reason = score_candidate(
            c,
            model_name=model_name,
            series_name=series_name,
            brand_name=brand_name,
            page_title=page_title,
        )
        c["score"] = score
        c["score_reason"] = reason
        c["is_placeholder_suspect"] = int(is_placeholder_url(c.get("url", "")))
        c["url_token"] = extract_hash_like_token(c.get("url", ""))
        scored.append(c)

    scored.sort(key=lambda x: (x["score"], x["width"], x["height"]), reverse=True)

    for rank, c in enumerate(scored, start=1):
        c["candidate_rank"] = rank

    return scored


def choose_best_candidate(candidates):
    if not candidates:
        return None

    best = candidates[0]
    if best.get("score", -999) < MIN_ACCEPT_SCORE:
        return None
    return best


# =========================================================
# 断点续跑
# =========================================================

def load_existing_success_ids(result_csv_path: str):
    """
    读取已成功处理的 car_id，供续跑跳过。
    """
    success_ids = set()
    if not os.path.exists(result_csv_path):
        return success_ids

    try:
        old_df = pd.read_csv(result_csv_path, encoding="utf-8-sig")
        if old_df.empty:
            return success_ids

        if "car_id" not in old_df.columns or "status" not in old_df.columns:
            return success_ids

        ok_df = old_df[old_df["status"].astype(str).str.lower() == "success"].copy()
        success_ids = set(ok_df["car_id"].astype(str).tolist())
        safe_print(f"[INFO] 检测到历史成功记录: {len(success_ids)} 条，将自动跳过")
    except Exception as e:
        safe_print(f"[WARN] 读取历史结果失败，将从头跑: {e}")

    return success_ids


def load_existing_frames_if_any(result_csv_path: str, logs_csv_path: str, debug_csv_path: str):
    """
    如果存在历史 CSV，则加载进来，继续追加。
    """
    result_rows = []
    log_rows = []
    candidate_rows = []

    if os.path.exists(result_csv_path):
        try:
            df = pd.read_csv(result_csv_path, encoding="utf-8-sig")
            if not df.empty:
                result_rows = df.to_dict("records")
                safe_print(f"[INFO] 已加载历史结果行数: {len(result_rows)}")
        except Exception as e:
            safe_print(f"[WARN] 加载历史结果失败: {e}")

    if os.path.exists(logs_csv_path):
        try:
            df = pd.read_csv(logs_csv_path, encoding="utf-8-sig")
            if not df.empty:
                log_rows = df.to_dict("records")
                safe_print(f"[INFO] 已加载历史日志行数: {len(log_rows)}")
        except Exception as e:
            safe_print(f"[WARN] 加载历史日志失败: {e}")

    if SAVE_CANDIDATE_DEBUG and os.path.exists(debug_csv_path):
        try:
            df = pd.read_csv(debug_csv_path, encoding="utf-8-sig")
            if not df.empty:
                candidate_rows = df.to_dict("records")
                safe_print(f"[INFO] 已加载历史候选调试行数: {len(candidate_rows)}")
        except Exception as e:
            safe_print(f"[WARN] 加载历史候选调试失败: {e}")

    return result_rows, log_rows, candidate_rows


# =========================================================
# 主流程
# =========================================================

def main():
    run_ts = now_str()

    data_dir = os.path.join(OUTPUT_BASE_DIR, "data")
    logs_dir = os.path.join(OUTPUT_BASE_DIR, "logs")
    debug_dir = os.path.join(OUTPUT_BASE_DIR, "debug")
    profile_root = os.path.join(OUTPUT_BASE_DIR, "profiles")

    ensure_dir(OUTPUT_BASE_DIR)
    ensure_dir(data_dir)
    ensure_dir(logs_dir)
    ensure_dir(debug_dir)
    ensure_dir(profile_root)

    # 固定文件名，方便断点续跑
    result_csv = os.path.join(data_dir, "backfill_cover_result.csv")
    logs_csv = os.path.join(logs_dir, "backfill_logs.csv")
    debug_csv = os.path.join(debug_dir, "candidate_debug.csv")

    driver_log_path = os.path.join(logs_dir, f"{run_ts}_msedgedriver_debug.log")
    profile_dir = os.path.join(profile_root, f"profile_{int(time.time())}")

    safe_print("[INFO] 读取 no_cover_rows ...")
    safe_print(f"[INFO] 文件: {INPUT_CSV}")

    if not os.path.exists(INPUT_CSV):
        raise FileNotFoundError(f"输入文件不存在: {INPUT_CSV}")

    df = pd.read_csv(INPUT_CSV, encoding="utf-8-sig")
    if df.empty:
        raise ValueError("输入文件为空")

    car_id_col = guess_col(df, POSSIBLE_CAR_ID_COLS)
    model_name_col = guess_col(df, POSSIBLE_MODEL_NAME_COLS)
    series_name_col = guess_col(df, POSSIBLE_SERIES_NAME_COLS)
    brand_name_col = guess_col(df, POSSIBLE_BRAND_NAME_COLS)

    if not car_id_col:
        raise ValueError(f"找不到 car_id 列，当前列名：{list(df.columns)}")

    if not model_name_col:
        df["__model_name__"] = ""
        model_name_col = "__model_name__"

    if not series_name_col:
        df["__series_name__"] = ""
        series_name_col = "__series_name__"

    if not brand_name_col:
        df["__brand_name__"] = ""
        brand_name_col = "__brand_name__"

    # 统一标准列，后续好处理
    df = df.copy()
    df["car_id"] = df[car_id_col].astype(str)
    df["model_name"] = df[model_name_col].fillna("").astype(str)
    df["series_name"] = df[series_name_col].fillna("").astype(str)
    df["brand_name"] = df[brand_name_col].fillna("").astype(str)

    total_no_cover = len(df)
    safe_print(f"[INFO] 无封面车型数: {total_no_cover}")

    if LIMIT and int(LIMIT) > 0:
        df = df.head(int(LIMIT)).copy()

    success_ids = load_existing_success_ids(result_csv)
    result_rows, log_rows, candidate_rows = load_existing_frames_if_any(result_csv, logs_csv, debug_csv)

    # 跳过已成功的
    if success_ids:
        before = len(df)
        df = df[~df["car_id"].astype(str).isin(success_ids)].copy()
        after = len(df)
        safe_print(f"[INFO] 已跳过成功记录: {before - after} 条")

    task_count = len(df)
    safe_print(f"[INFO] 本次待处理: {task_count}")
    safe_print(f"[INFO] 浏览器: {EDGE_BINARY}")
    safe_print(f"[INFO] Selenium 用户目录: {profile_dir}")
    safe_print(f"[INFO] Driver 日志: {driver_log_path}")
    safe_print(f"[INFO] 结果输出: {result_csv}")
    safe_print(f"[INFO] 日志输出: {logs_csv}")
    safe_print(f"[INFO] 候选输出: {debug_csv}")

    if task_count == 0:
        safe_print("[INFO] 没有待处理任务，已全部完成")
        return

    driver = None
    new_success_count = 0
    new_fail_count = 0

    try:
        driver = build_driver(profile_dir=profile_dir, driver_log_path=driver_log_path)

        for i, (_, row) in enumerate(df.iterrows(), start=1):
            car_id = sanitize_text(row.get("car_id", ""))
            model_name = sanitize_text(row.get("model_name", ""))
            series_name = sanitize_text(row.get("series_name", ""))
            brand_name = sanitize_text(row.get("brand_name", ""))

            car_url = CAR_URL_TEMPLATE.format(car_id)

            safe_print("")
            safe_print(f"[INFO] ===== {i}/{task_count} 补图 car_id={car_id} {model_name} =====")
            safe_print(f"[INFO] car_url: {car_url}")

            best_cover_url = ""
            best_score = None
            best_reason = ""
            best_source_type = ""
            best_placeholder_suspect = 0
            candidate_count = 0
            status = "failed"
            error_msg = ""

            try:
                driver.get(car_url)

                candidates = collect_img_candidates(
                    driver,
                    model_name=model_name,
                    series_name=series_name,
                    brand_name=brand_name,
                )
                candidate_count = len(candidates)

                if SAVE_CANDIDATE_DEBUG:
                    for c in candidates:
                        candidate_rows.append({
                            "car_id": car_id,
                            "brand_name": brand_name,
                            "series_name": series_name,
                            "model_name": model_name,
                            "car_url": car_url,
                            "candidate_rank": c.get("candidate_rank"),
                            "candidate_score": c.get("score"),
                            "score_reason": c.get("score_reason"),
                            "candidate_url": c.get("url"),
                            "source_type": c.get("source_type"),
                            "class": c.get("class"),
                            "alt": c.get("alt"),
                            "title": c.get("title"),
                            "width": c.get("width"),
                            "height": c.get("height"),
                            "x": c.get("x"),
                            "y": c.get("y"),
                            "is_placeholder_suspect": c.get("is_placeholder_suspect"),
                            "url_token": c.get("url_token"),
                            "nearby_text": c.get("nearby_text"),
                            "parent_text": c.get("parent_text"),
                            "page_title": c.get("page_title"),
                        })

                best = choose_best_candidate(candidates)

                if best:
                    best_cover_url = best.get("url", "")
                    best_score = best.get("score", None)
                    best_reason = best.get("score_reason", "")
                    best_source_type = best.get("source_type", "")
                    best_placeholder_suspect = int(best.get("is_placeholder_suspect", 0))
                    status = "success"
                    new_success_count += 1
                    safe_print(f"[INFO] 补图成功: {best_cover_url}")
                else:
                    status = "failed"
                    new_fail_count += 1
                    safe_print("[WARN] 未找到可靠封面图")

            except Exception as e:
                status = "failed"
                new_fail_count += 1
                error_msg = f"{type(e).__name__}: {e}"
                safe_print(f"[ERROR] 补图失败: {error_msg}")

            result_row = row.to_dict()
            result_row.update({
                "car_url": car_url,
                "cover_url": best_cover_url,
                "cover_score": best_score,
                "cover_score_reason": best_reason,
                "cover_source_type": best_source_type,
                "is_placeholder_suspect": best_placeholder_suspect,
                "candidate_count": candidate_count,
                "status": status,
                "error_msg": error_msg,
                "backfill_ts": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            })
            result_rows.append(result_row)

            log_rows.append({
                "seq": len(log_rows) + 1,
                "car_id": car_id,
                "brand_name": brand_name,
                "series_name": series_name,
                "model_name": model_name,
                "car_url": car_url,
                "status": status,
                "candidate_count": candidate_count,
                "cover_url": best_cover_url,
                "cover_score": best_score,
                "cover_source_type": best_source_type,
                "is_placeholder_suspect": best_placeholder_suspect,
                "error_msg": error_msg,
                "ts": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            })

            # 控制候选调试表大小
            if SAVE_CANDIDATE_DEBUG and MAX_CANDIDATE_DEBUG_ROWS is not None:
                if len(candidate_rows) > MAX_CANDIDATE_DEBUG_ROWS:
                    candidate_rows = candidate_rows[-MAX_CANDIDATE_DEBUG_ROWS:]

            if (i % SAVE_EVERY == 0) or (i == task_count):
                result_df = pd.DataFrame(result_rows)
                log_df = pd.DataFrame(log_rows)

                # 去重保留最后一条，防止断点续跑重复 car_id
                if not result_df.empty and "car_id" in result_df.columns:
                    result_df = result_df.drop_duplicates(subset=["car_id"], keep="last").reset_index(drop=True)

                save_dataframe_csv(result_df, result_csv)
                save_dataframe_csv(log_df, logs_csv)

                if SAVE_CANDIDATE_DEBUG:
                    cand_df = pd.DataFrame(candidate_rows)
                    save_dataframe_csv(cand_df, debug_csv)

                safe_print(
                    f"[INFO] 当前累计新增成功: {new_success_count} | 新增失败: {new_fail_count}"
                )

        safe_print("")
        safe_print("[INFO] 全部完成")
        safe_print(f"[INFO] 本次待处理车型数: {task_count}")
        safe_print(f"[INFO] 本次新增成功数: {new_success_count}")
        safe_print(f"[INFO] 本次新增失败数: {new_fail_count}")
        safe_print(f"[INFO] 结果文件: {result_csv}")

    finally:
        if driver:
            try:
                driver.quit()
            except Exception:
                pass


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        safe_print(f"[FATAL] 程序异常: {type(e).__name__}: {e}")
        safe_print(traceback.format_exc())
        raise