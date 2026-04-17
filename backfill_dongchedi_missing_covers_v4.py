# -*- coding: utf-8 -*-
"""
backfill_dongchedi_missing_covers_v4.py

功能：
1. 从 no_cover_rows.csv 中读取无封面车型
2. 打开懂车帝车型参数页：https://www.dongchedi.com/auto/params-carIds-{car_id}
3. 采集页面中的候选图片
4. 对候选图片进行评分，优先选择更像“真实车型主图”的图片
5. 过滤默认图 / 占位图 / 可疑重复图
6. 定期保存结果、日志、候选调试信息
7. 生成重复图审计表，便于后续清洗

适用场景：
- 懂车帝车型库“补封面”
- 车型图谱构建
- 后续质量清洗与人工抽检

作者建议：
- 先 LIMIT=100 测试
- 确认效果后再放大批量跑
"""

import os
import re
import time
import json
import math
import shutil
import random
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


# =========================
# 你可以先改这里的配置
# =========================

# 输入文件：无封面车型表
INPUT_CSV = r"E:\python-study\dongchedi_spider\dongchedi_clean_output_v5\debug\20260320_105138_no_cover_rows.csv"

# 输出目录
OUTPUT_BASE_DIR = r"E:\python-study\dongchedi_spider\dongchedi_cover_backfill_output_v4"

# Edge 浏览器路径
EDGE_BINARY = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"

# 是否限制处理条数（调试时建议先 100）
LIMIT = 100

# 页面加载超时
PAGE_LOAD_TIMEOUT = 25

# 显式等待秒数
WAIT_TIMEOUT = 12

# 每多少条自动保存一次
SAVE_EVERY = 20

# 每打开一个页面后额外等待秒数
PAGE_EXTRA_SLEEP = 1.2

# 是否无头模式
HEADLESS = False

# 候选图最小宽高阈值（仅供打分参考，不是硬过滤）
MIN_WIDTH_HINT = 150
MIN_HEIGHT_HINT = 80

# 车型页 URL 模板
CAR_URL_TEMPLATE = "https://www.dongchedi.com/auto/params-carIds-{}"

# 高频重复图阈值：某张图被多少个车型共用时记为可疑
REPEAT_SUSPECT_THRESHOLD = 8

# 默认图 / 占位图关键特征（你可继续补充）
PLACEHOLDER_KEYS = [
    # 你日志里高频出现的几个
    "5abd91f2ffd465afae0dfa4af140368f",
    "00412c5f8bcb270239ecc5da7a6fadb0",
    "4fbb15493036489f950935fa4d86dd8e",

    # 常见可疑图特征
    "motor-mis-img",
    "tplv-dcdx-default",
    "default",
    "placeholder",
    "no_image",
    "noimg",
]

# 图片 URL 正则
IMAGE_URL_PATTERN = re.compile(
    r"^https?://[^\"'\s>]+?\.(?:jpg|jpeg|png|webp|image)(?:\?[^\"'\s>]*)?$",
    re.IGNORECASE
)

# 若输入文件列名不一致，这里会尝试自动映射
POSSIBLE_CAR_ID_COLS = ["car_id", "车型ID", "id", "carId"]
POSSIBLE_MODEL_NAME_COLS = ["model_name", "car_name", "车型名称", "车型名", "name", "trim_name"]
POSSIBLE_SERIES_NAME_COLS = ["series_name", "车系", "车系名称", "series"]
POSSIBLE_BRAND_NAME_COLS = ["brand_name", "品牌", "品牌名称", "brand"]


# =========================
# 工具函数
# =========================

def now_str() -> str:
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def ensure_dir(path: str):
    os.makedirs(path, exist_ok=True)


def safe_print(msg: str):
    try:
        print(msg, flush=True)
    except Exception:
        print(msg)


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
    url = url.strip()
    # 去掉多余空格
    url = re.sub(r"\s+", "", url)
    return url


def url_filename(url: str) -> str:
    try:
        path = urlparse(url).path
        return os.path.basename(path)
    except Exception:
        return ""


def extract_hash_like_token(url: str) -> str:
    """
    从 URL 中抽可能的图片指纹，便于重复图审计。
    """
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


def looks_like_image_url(url: str) -> bool:
    if not url:
        return False
    url = normalize_url(url)
    if not url.startswith(("http://", "https://")):
        return False
    if "data:image" in url.lower():
        return False
    return bool(IMAGE_URL_PATTERN.search(url))


def contains_any_key(text: str, keys) -> bool:
    t = (text or "").lower()
    return any(k.lower() in t for k in keys)


def is_placeholder_url(url: str) -> bool:
    return contains_any_key(url or "", PLACEHOLDER_KEYS)


def split_keywords(name: str):
    """
    从车型名提一些关键 token，用于和图片附近文本做弱匹配。
    """
    name = sanitize_text(name)
    if not name:
        return []
    tokens = set()

    # 原始整体
    tokens.add(name.lower())

    # 中英数字切分
    for p in re.split(r"[\s\-_+/（）()·]+", name):
        p = p.strip().lower()
        if len(p) >= 2:
            tokens.add(p)

    # 提取字母数字组合
    for p in re.findall(r"[A-Za-z0-9\.\-]+", name):
        p = p.strip().lower()
        if len(p) >= 2:
            tokens.add(p)

    # 提取中文连续片段
    for p in re.findall(r"[\u4e00-\u9fff]{2,}", name):
        p = p.strip().lower()
        if len(p) >= 2:
            tokens.add(p)

    return sorted(tokens, key=lambda x: (-len(x), x))


def safe_get_attr(el, attr: str):
    try:
        v = el.get_attribute(attr)
        return v if v is not None else ""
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


def score_candidate(
    candidate: dict,
    model_name: str,
    series_name: str,
    brand_name: str,
    page_title: str,
):
    """
    候选图评分逻辑：
    分数越高，越像“真实主图”
    """
    score = 0
    reasons = []

    url = candidate.get("url", "") or ""
    tag = candidate.get("tag", "") or ""
    cls = candidate.get("class", "") or ""
    alt_text = candidate.get("alt", "") or ""
    title_text = candidate.get("title", "") or ""
    parent_text = candidate.get("parent_text", "") or ""
    nearby_text = candidate.get("nearby_text", "") or ""
    source_type = candidate.get("source_type", "") or ""
    width = candidate.get("width", 0) or 0
    height = candidate.get("height", 0) or 0
    y = candidate.get("y", 999999) or 999999

    combined_text = " ".join([
        sanitize_text(page_title),
        sanitize_text(alt_text),
        sanitize_text(title_text),
        sanitize_text(parent_text),
        sanitize_text(nearby_text),
    ]).lower()

    model_tokens = split_keywords(model_name)
    series_tokens = split_keywords(series_name)
    brand_tokens = split_keywords(brand_name)

    # 1) 基础可用性
    if looks_like_image_url(url):
        score += 20
        reasons.append("+20:有效图片URL")
    else:
        score -= 200
        reasons.append("-200:非有效图片URL")

    # 2) 来源类型
    source_type_score_map = {
        "img_tag": 10,
        "background_image": 6,
        "meta_og_image": 8,
        "json_ld_image": 5,
    }
    delta = source_type_score_map.get(source_type, 0)
    if delta:
        score += delta
        reasons.append(f"+{delta}:来源={source_type}")

    # 3) 大图加分
    if width >= 600:
        score += 20
        reasons.append("+20:宽>=600")
    elif width >= 400:
        score += 12
        reasons.append("+12:宽>=400")
    elif width >= 200:
        score += 6
        reasons.append("+6:宽>=200")
    else:
        score -= 3
        reasons.append("-3:宽较小")

    if height >= 300:
        score += 10
        reasons.append("+10:高>=300")
    elif height >= 150:
        score += 6
        reasons.append("+6:高>=150")
    elif height > 0:
        score += 2
        reasons.append("+2:高>0")
    else:
        score -= 2
        reasons.append("-2:高缺失")

    # 4) 页面上方图片更可能是主图
    if y <= 900:
        score += 10
        reasons.append("+10:页面上方")
    elif y <= 1800:
        score += 4
        reasons.append("+4:页面中上部")

    # 5) 文本匹配
    matched_model = 0
    for t in model_tokens[:12]:
        if t and t in combined_text:
            matched_model += 1
    if matched_model >= 2:
        score += 30
        reasons.append(f"+30:命中车型关键词{matched_model}个")
    elif matched_model == 1:
        score += 16
        reasons.append("+16:命中车型关键词1个")

    matched_series = 0
    for t in series_tokens[:10]:
        if t and t in combined_text:
            matched_series += 1
    if matched_series >= 2:
        score += 18
        reasons.append(f"+18:命中车系关键词{matched_series}个")
    elif matched_series == 1:
        score += 8
        reasons.append("+8:命中车系关键词1个")

    matched_brand = 0
    for t in brand_tokens[:5]:
        if t and t in combined_text:
            matched_brand += 1
    if matched_brand >= 1:
        score += 6
        reasons.append("+6:命中品牌词")

    # 6) alt/title 中出现“车型”、“图片”之类弱加分
    weak_text = " ".join([alt_text.lower(), title_text.lower()])
    if any(k in weak_text for k in ["车型", "实拍", "图片", "car", "auto"]):
        score += 4
        reasons.append("+4:alt/title有图片语义")

    # 7) 主图容器特征
    cls_lower = cls.lower()
    if any(k in cls_lower for k in ["cover", "main", "gallery", "banner", "swiper", "carousel"]):
        score += 10
        reasons.append("+10:类名像主图容器")

    # 8) 占位图强扣分
    if is_placeholder_url(url):
        score -= 120
        reasons.append("-120:命中占位图黑名单")

    # 9) icon / logo / sprite 强扣分
    suspicious_small_keywords = ["icon", "logo", "sprite", "avatar", "qrcode"]
    if any(k in url.lower() for k in suspicious_small_keywords):
        score -= 50
        reasons.append("-50:像图标/Logo")

    # 10) base64/data URL
    if url.lower().startswith("data:"):
        score -= 200
        reasons.append("-200:data URL")

    # 11) 非常奇怪的尺寸
    if 0 < width < 80 or 0 < height < 50:
        score -= 40
        reasons.append("-40:尺寸太小")

    # 12) URL 中包含 hash 指纹，且不是常见默认图时微弱加分
    token = extract_hash_like_token(url)
    if token and not is_placeholder_url(url):
        score += 3
        reasons.append("+3:URL有图片指纹")

    return score, " | ".join(reasons)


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

    # 隐藏 webdriver 痕迹
    try:
        driver.execute_cdp_cmd(
            "Page.addScriptToEvaluateOnNewDocument",
            {
                "source": """
                    Object.defineProperty(navigator, 'webdriver', {
                        get: () => undefined
                    });
                    Object.defineProperty(navigator, 'languages', {
                        get: () => ['zh-CN', 'zh', 'en']
                    });
                    Object.defineProperty(navigator, 'platform', {
                        get: () => 'Win32'
                    });
                """
            },
        )
    except Exception:
        pass

    return driver


def extract_candidates_from_page(driver, model_name="", series_name="", brand_name=""):
    """
    从当前页面提取候选图片。
    返回 list[dict]
    """
    candidates = []

    try:
        page_title = driver.title or ""
    except Exception:
        page_title = ""

    # 等页面基本可用
    try:
        WebDriverWait(driver, WAIT_TIMEOUT).until(
            EC.presence_of_element_located((By.TAG_NAME, "body"))
        )
    except Exception:
        pass

    time.sleep(PAGE_EXTRA_SLEEP)

    # 轻微滚动，促使懒加载
    try:
        for y in [0, 400, 900, 1400]:
            driver.execute_script(f"window.scrollTo(0, {y});")
            time.sleep(0.35)
    except Exception:
        pass

    # 1) img 标签
    try:
        imgs = driver.find_elements(By.TAG_NAME, "img")
        for idx, img in enumerate(imgs, start=1):
            src = normalize_url(safe_get_attr(img, "src"))
            data_src = normalize_url(safe_get_attr(img, "data-src"))
            current_src = normalize_url(safe_get_attr(img, "currentSrc"))
            alt_text = safe_get_attr(img, "alt")
            title_text = safe_get_attr(img, "title")
            cls = safe_get_attr(img, "class")
            rect = element_rect(img)

            urls = [u for u in [current_src, src, data_src] if u]
            urls = list(dict.fromkeys(urls))

            parent_text = ""
            nearby_text = ""
            try:
                parent = img.find_element(By.XPATH, "./..")
                parent_text = safe_get_text(parent)
            except Exception:
                parent_text = ""

            try:
                nearby_text = driver.execute_script("""
                    const el = arguments[0];
                    let txt = '';
                    if (el && el.parentElement) {
                        txt += (el.parentElement.innerText || '') + ' ';
                    }
                    if (el && el.parentElement && el.parentElement.parentElement) {
                        txt += (el.parentElement.parentElement.innerText || '') + ' ';
                    }
                    return txt.slice(0, 500);
                """, img) or ""
            except Exception:
                nearby_text = ""

            for u in urls:
                if not looks_like_image_url(u):
                    continue

                candidates.append({
                    "source_type": "img_tag",
                    "tag": "img",
                    "url": u,
                    "alt": alt_text,
                    "title": title_text,
                    "class": cls,
                    "parent_text": parent_text[:300],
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
                })
    except Exception:
        pass

    # 2) background-image
    try:
        bg_elements = driver.find_elements(By.XPATH, "//*")
        for idx, el in enumerate(bg_elements[:500], start=1):
            try:
                style = driver.execute_script(
                    "return window.getComputedStyle(arguments[0]).backgroundImage;", el
                )
                if not style or style == "none":
                    continue
                m = re.search(r'url\\(["\\\']?(.*?)["\\\']?\\)', style)
                if not m:
                    continue
                u = normalize_url(m.group(1))
                if not looks_like_image_url(u):
                    continue

                rect = element_rect(el)
                cls = safe_get_attr(el, "class")
                title_text = safe_get_attr(el, "title")
                text = safe_get_text(el)

                candidates.append({
                    "source_type": "background_image",
                    "tag": safe_get_attr(el, "tagName") or "",
                    "url": u,
                    "alt": "",
                    "title": title_text,
                    "class": cls,
                    "parent_text": text[:300],
                    "nearby_text": text[:500],
                    "x": rect["x"],
                    "y": rect["y"],
                    "width": rect["width"],
                    "height": rect["height"],
                    "page_title": page_title,
                    "model_name": model_name,
                    "series_name": series_name,
                    "brand_name": brand_name,
                    "raw_index": idx,
                })
            except Exception:
                continue
    except Exception:
        pass

    # 3) og:image
    try:
        metas = driver.find_elements(By.XPATH, "//meta[@property='og:image' or @name='og:image']")
        for idx, m in enumerate(metas, start=1):
            u = normalize_url(safe_get_attr(m, "content"))
            if looks_like_image_url(u):
                candidates.append({
                    "source_type": "meta_og_image",
                    "tag": "meta",
                    "url": u,
                    "alt": "",
                    "title": "",
                    "class": "",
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
                })
    except Exception:
        pass

    # 4) JSON-LD 中的 image
    try:
        scripts = driver.find_elements(By.XPATH, "//script[@type='application/ld+json']")
        for idx, s in enumerate(scripts, start=1):
            txt = s.get_attribute("innerHTML") or ""
            if not txt.strip():
                continue
            try:
                data = json.loads(txt)
                stack = [data]
                while stack:
                    item = stack.pop()
                    if isinstance(item, dict):
                        for k, v in item.items():
                            if k == "image":
                                if isinstance(v, str):
                                    u = normalize_url(v)
                                    if looks_like_image_url(u):
                                        candidates.append({
                                            "source_type": "json_ld_image",
                                            "tag": "script",
                                            "url": u,
                                            "alt": "",
                                            "title": "",
                                            "class": "",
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
                                        })
                                elif isinstance(v, list):
                                    for vv in v:
                                        if isinstance(vv, str):
                                            u = normalize_url(vv)
                                            if looks_like_image_url(u):
                                                candidates.append({
                                                    "source_type": "json_ld_image",
                                                    "tag": "script",
                                                    "url": u,
                                                    "alt": "",
                                                    "title": "",
                                                    "class": "",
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
                                                })
                            if isinstance(v, (dict, list)):
                                stack.append(v)
                    elif isinstance(item, list):
                        for vv in item:
                            if isinstance(vv, (dict, list)):
                                stack.append(vv)
            except Exception:
                continue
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

    # 评分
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

    # 先挑分数最高
    best = candidates[0]

    # 分数过低，视为没找到可靠图
    if best.get("score", -999) < -20:
        return None

    return best


def save_dataframe(df: pd.DataFrame, csv_path: str, xlsx_path: str = None):
    try:
        df.to_csv(csv_path, index=False, encoding="utf-8-sig")
        safe_print(f"[INFO] CSV 已保存: {csv_path}")
    except Exception as e:
        safe_print(f"[WARN] 保存 CSV 失败: {csv_path} | {e}")

    if xlsx_path:
        try:
            df.to_excel(xlsx_path, index=False)
            safe_print(f"[INFO] Excel 已保存: {xlsx_path}")
        except Exception as e:
            safe_print(f"[WARN] 保存 Excel 失败: {xlsx_path} | {e}")


def audit_repeat_images(result_df: pd.DataFrame) -> pd.DataFrame:
    if result_df.empty or "cover_url" not in result_df.columns:
        return pd.DataFrame()

    valid_df = result_df[result_df["cover_url"].fillna("").astype(str).str.len() > 0].copy()
    if valid_df.empty:
        return pd.DataFrame()

    group_cols = []
    if "brand_name" in valid_df.columns:
        group_cols.append("brand_name")
    if "series_name" in valid_df.columns:
        group_cols.append("series_name")

    agg_dict = {
        "car_id": pd.Series.nunique,
    }
    if "model_name" in valid_df.columns:
        agg_dict["model_name"] = lambda s: " | ".join(map(str, list(pd.Series(s).dropna().astype(str).head(8))))

    rpt = (
        valid_df
        .groupby("cover_url", dropna=False)
        .agg(agg_dict)
        .reset_index()
        .rename(columns={"car_id": "car_count", "model_name": "sample_models"})
    )

    def brand_count_func(sub):
        if "brand_name" not in sub.columns:
            return None
        return sub["brand_name"].nunique()

    def series_count_func(sub):
        if "series_name" not in sub.columns:
            return None
        return sub["series_name"].nunique()

    brand_counts = []
    series_counts = []
    placeholder_flags = []
    url_tokens = []

    for _, row in rpt.iterrows():
        u = row["cover_url"]
        sub = valid_df[valid_df["cover_url"] == u]
        brand_counts.append(brand_count_func(sub))
        series_counts.append(series_count_func(sub))
        placeholder_flags.append(int(is_placeholder_url(u)))
        url_tokens.append(extract_hash_like_token(u))

    rpt["brand_count"] = brand_counts
    rpt["series_count"] = series_counts
    rpt["is_placeholder_suspect"] = placeholder_flags
    rpt["url_token"] = url_tokens
    rpt["is_repeat_suspect"] = (
        (rpt["car_count"] >= REPEAT_SUSPECT_THRESHOLD)
        | (rpt["is_placeholder_suspect"] == 1)
        | (rpt["series_count"].fillna(0) >= 3)
        | (rpt["brand_count"].fillna(0) >= 2)
    ).astype(int)

    rpt = rpt.sort_values(
        by=["is_repeat_suspect", "car_count", "series_count", "brand_count"],
        ascending=[False, False, False, False]
    ).reset_index(drop=True)

    return rpt


# =========================
# 主流程
# =========================

def main():
    start_ts = now_str()

    # 输出目录
    data_dir = os.path.join(OUTPUT_BASE_DIR, "data")
    logs_dir = os.path.join(OUTPUT_BASE_DIR, "logs")
    debug_dir = os.path.join(OUTPUT_BASE_DIR, "debug")
    profile_root = os.path.join(OUTPUT_BASE_DIR, "profiles")

    ensure_dir(OUTPUT_BASE_DIR)
    ensure_dir(data_dir)
    ensure_dir(logs_dir)
    ensure_dir(debug_dir)
    ensure_dir(profile_root)

    # 驱动日志文件
    driver_log_path = os.path.join(logs_dir, f"{start_ts}_msedgedriver_debug.log")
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
        raise ValueError(
            f"找不到 car_id 列，请检查输入文件列名。当前列名：{list(df.columns)}"
        )

    if not model_name_col:
        # 允许没有车型名，但效果会差
        df["__model_name__"] = ""
        model_name_col = "__model_name__"

    if not series_name_col:
        df["__series_name__"] = ""
        series_name_col = "__series_name__"

    if not brand_name_col:
        df["__brand_name__"] = ""
        brand_name_col = "__brand_name__"

    total_no_cover = len(df)
    safe_print(f"[INFO] 无封面车型数: {total_no_cover}")

    if LIMIT and LIMIT > 0:
        df = df.head(LIMIT).copy()

    task_count = len(df)
    safe_print(f"[INFO] 当前测试限制 LIMIT={LIMIT}，实际处理: {task_count}")
    safe_print(f"[INFO] 本次待处理: {task_count}")
    safe_print(f"[INFO] 浏览器: {EDGE_BINARY}")
    safe_print(f"[INFO] Selenium 用户目录: {profile_dir}")
    safe_print(f"[INFO] Driver 日志: {driver_log_path}")

    driver = None

    result_rows = []
    log_rows = []
    candidate_rows = []

    result_csv = os.path.join(data_dir, f"{start_ts}_backfill_cover_result.csv")
    result_xlsx = os.path.join(data_dir, f"{start_ts}_backfill_cover_result.xlsx")

    logs_csv = os.path.join(logs_dir, f"{start_ts}_backfill_logs.csv")
    logs_xlsx = os.path.join(logs_dir, f"{start_ts}_backfill_logs.xlsx")

    debug_csv = os.path.join(debug_dir, f"{start_ts}_candidate_debug.csv")
    debug_xlsx = os.path.join(debug_dir, f"{start_ts}_candidate_debug.xlsx")

    repeat_audit_csv = os.path.join(debug_dir, f"{start_ts}_repeat_image_audit.csv")
    repeat_audit_xlsx = os.path.join(debug_dir, f"{start_ts}_repeat_image_audit.xlsx")

    success_count = 0
    fail_count = 0

    try:
        driver = build_driver(profile_dir=profile_dir, driver_log_path=driver_log_path)

        for i, (_, row) in enumerate(df.iterrows(), start=1):
            car_id = sanitize_text(row.get(car_id_col, ""))
            model_name = sanitize_text(row.get(model_name_col, ""))
            series_name = sanitize_text(row.get(series_name_col, ""))
            brand_name = sanitize_text(row.get(brand_name_col, ""))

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

                candidates = extract_candidates_from_page(
                    driver,
                    model_name=model_name,
                    series_name=series_name,
                    brand_name=brand_name,
                )
                candidate_count = len(candidates)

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
                        "tag": c.get("tag"),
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
                    success_count += 1
                    safe_print(f"[INFO] 补图成功: {best_cover_url}")
                else:
                    status = "failed"
                    fail_count += 1
                    safe_print("[WARN] 未找到可靠封面图")

            except Exception as e:
                status = "failed"
                fail_count += 1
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
                "seq": i,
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

            # 阶段性保存
            if (i % SAVE_EVERY == 0) or (i == task_count):
                result_df = pd.DataFrame(result_rows)
                log_df = pd.DataFrame(log_rows)
                cand_df = pd.DataFrame(candidate_rows)

                # 先做一次重复图审计，并把 repeat_count 回写到 result_df
                repeat_df = audit_repeat_images(result_df)
                if not repeat_df.empty and "cover_url" in result_df.columns:
                    repeat_map = repeat_df.set_index("cover_url")["car_count"].to_dict()
                    result_df["cover_repeat_count"] = result_df["cover_url"].map(repeat_map).fillna(0).astype(int)

                    rpt_sus_map = repeat_df.set_index("cover_url")["is_repeat_suspect"].to_dict()
                    result_df["is_repeat_suspect"] = result_df["cover_url"].map(rpt_sus_map).fillna(0).astype(int)
                else:
                    result_df["cover_repeat_count"] = 0
                    result_df["is_repeat_suspect"] = 0

                save_dataframe(result_df, result_csv, result_xlsx)
                save_dataframe(log_df, logs_csv, logs_xlsx)
                save_dataframe(cand_df, debug_csv, debug_xlsx)
                save_dataframe(repeat_df, repeat_audit_csv, repeat_audit_xlsx)

        safe_print("")
        safe_print("[INFO] 全部完成")
        safe_print(f"[INFO] 本次待补车型数: {task_count}")
        safe_print(f"[INFO] 成功补图数: {success_count}")
        safe_print(f"[INFO] 失败数: {fail_count}")

    finally:
        if driver:
            try:
                driver.quit()
            except Exception:
                pass

        # 这里不强删 profile，便于调试
        # 你后续确认没问题可以改为自动删除
        # try:
        #     shutil.rmtree(profile_dir, ignore_errors=True)
        # except Exception:
        #     pass


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        safe_print(f"[FATAL] 程序异常: {type(e).__name__}: {e}")
        safe_print(traceback.format_exc())
        raise