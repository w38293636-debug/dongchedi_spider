# -*- coding: utf-8 -*-
"""
backfill_dongchedi_missing_covers_v2.py

作用：
1. 读取 no_cover_rows.csv（无封面车型表）
2. 逐个打开 car_url 页面
3. 尝试从页面中提取真实车型封面图
4. 过滤默认图 / 静态资源图 / 二维码图 / 无效图
5. 支持断点续跑
6. 输出补图结果表 + 日志表

运行前请确认：
- 已安装 selenium
- 已安装 pandas openpyxl
- 已安装 webdriver_manager（可选，不用也行）
- Edge 浏览器路径正确

你当前环境示例：
E:\\python-study\\robot_dispatch_system\\.venv\\Scripts\\python.exe
"""

import os
import re
import json
import time
from datetime import datetime
from urllib.parse import unquote

import pandas as pd

from selenium import webdriver
from selenium.webdriver.edge.options import Options as EdgeOptions
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC


# =========================
# 你可以改这里
# =========================

# 1) 输入文件：无封面车型表
INPUT_NO_COVER_CSV = r"E:\python-study\dongchedi_spider\dongchedi_clean_output_v5\debug\20260320_105138_no_cover_rows.csv"

# 2) 输出目录
OUTPUT_ROOT = r"E:\python-study\dongchedi_spider\dongchedi_cover_backfill_output_v2"

# 3) 浏览器路径
EDGE_BINARY = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"

# 4) 是否测试模式
TEST_MODE = True

# 5) 测试条数（TEST_MODE=True 时生效）
LIMIT = 100

# 6) 页面等待秒数
PAGE_WAIT_SEC = 10

# 7) 每条间隔，避免太猛
SLEEP_BETWEEN = 1.5

# 8) 是否无头
HEADLESS = False

# 9) 断点续跑时，是否读取上一次结果
RESUME = True


# =========================
# 通用工具
# =========================

def now_str():
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def ensure_dir(path: str):
    os.makedirs(path, exist_ok=True)


def save_csv_xlsx(df: pd.DataFrame, csv_path: str, xlsx_path: str):
    df.to_csv(csv_path, index=False, encoding="utf-8-sig")
    print(f"[INFO] CSV 已保存: {csv_path}")
    try:
        df.to_excel(xlsx_path, index=False)
        print(f"[INFO] Excel 已保存: {xlsx_path}")
    except Exception as e:
        print(f"[WARN] Excel 保存失败: {e}")


def safe_str(x):
    if pd.isna(x):
        return ""
    return str(x).strip()


def normalize_url(url: str) -> str:
    if not url:
        return ""
    url = str(url).strip().replace("&amp;", "&")
    url = unquote(url)
    if url.startswith("//"):
        url = "https:" + url
    if url.startswith("http://"):
        return url
    if url.startswith("https://"):
        return url

    # 有些会只剩资源 key
    if "tos-cn-i-dcdx/" in url or "motor-mis-img/" in url:
        return "https://p3-dcd.byteimg.com/img/" + url

    return url


def clean_text(s: str) -> str:
    return re.sub(r"\s+", " ", safe_str(s))


# =========================
# 无效图过滤规则
# =========================

INVALID_KEYWORDS = [
    # 站点静态资源 / UI 图
    "code-icon-bg",
    "motor-fe-static",
    "_next/static",
    "favicon",
    "icon",
    "logo",
    "sprite",
    "default_avatar",
    "placeholder",
    "empty",
    "error",
    "qr",
    "qrcode",
    "scan",
    "wechat",
    "wx_code",
    "mini-program",

    # 你日志里出现的明显假图
    "00412c5f8bcb270239ecc5da7a6fadb0",
]

VALID_HINTS = [
    "motor-mis-img",
    "tos-cn-i-dcdx",
    "img/",
    "byteimg.com",
    "dcd.byteimg.com",
]


def is_invalid_cover(url: str) -> bool:
    url = normalize_url(url)
    if not url:
        return True

    lower = url.lower()

    # 必须至少像图片
    if not any(x in lower for x in [".jpg", ".jpeg", ".png", ".webp", ".image", "byteimg.com", "dcarstatic.com"]):
        return True

    # 命中明显无效关键词
    for kw in INVALID_KEYWORDS:
        if kw.lower() in lower:
            return True

    # 纯静态站点资源图
    if "dcarstatic.com/obj/" in lower and "motor-fe-static" in lower:
        return True

    return False


def is_probably_valid_cover(url: str) -> bool:
    url = normalize_url(url)
    if not url:
        return False
    lower = url.lower()

    if is_invalid_cover(lower):
        return False

    # 至少命中一些车型图片常见特征
    if any(h.lower() in lower for h in VALID_HINTS):
        return True

    # 如果扩展名像图片，也允许
    if any(lower.endswith(ext) for ext in [".jpg", ".jpeg", ".png", ".webp"]):
        return True

    if ".image" in lower:
        return True

    return False


# =========================
# 浏览器
# =========================

def build_driver():
    options = EdgeOptions()
    options.binary_location = EDGE_BINARY

    if HEADLESS:
        options.add_argument("--headless=new")

    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument("--disable-gpu")
    options.add_argument("--no-sandbox")
    options.add_argument("--start-maximized")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--lang=zh-CN")
    options.add_argument(
        "--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/133.0.0.0 Safari/537.36 Edg/133.0.0.0"
    )

    driver = webdriver.Edge(options=options)
    driver.set_page_load_timeout(40)
    return driver


# =========================
# 页面提图逻辑
# =========================

def collect_img_urls_from_dom(driver):
    urls = []

    # img 标签
    imgs = driver.find_elements(By.TAG_NAME, "img")
    for img in imgs:
        for attr in ["src", "data-src", "data-lazy-src", "data-original", "srcset"]:
            try:
                v = img.get_attribute(attr)
            except Exception:
                v = None
            if not v:
                continue

            if attr == "srcset":
                parts = re.split(r"\s*,\s*", v)
                for p in parts:
                    u = p.strip().split(" ")[0]
                    if u:
                        urls.append(u)
            else:
                urls.append(v)

    return urls


def collect_urls_from_page_source(page_source: str):
    urls = []

    # 直接抓图片 URL
    patterns = [
        r'https?://[^"\']+\.(?:jpg|jpeg|png|webp)(?:\?[^"\']*)?',
        r'https?://[^"\']+\.image(?:\?[^"\']*)?',
        r'//[^"\']+\.(?:jpg|jpeg|png|webp)(?:\?[^"\']*)?',
        r'//[^"\']+\.image(?:\?[^"\']*)?',
        r'(?:tos-cn-i-dcdx|motor-mis-img)/[^"\']+',
    ]

    for pat in patterns:
        found = re.findall(pat, page_source, flags=re.I)
        urls.extend(found)

    return urls


def extract_json_text_candidates(page_source: str):
    """
    抽取 script 中的 JSON 风格文本，里面经常藏图片字段
    """
    scripts = re.findall(r"<script[^>]*>(.*?)</script>", page_source, flags=re.S | re.I)
    candidates = []

    for s in scripts:
        s = s.strip()
        if not s:
            continue

        # 含图片关键词的优先保留
        kws = ["image", "img", "cover", "photo", "pic", "gallery"]
        score = sum(1 for kw in kws if kw.lower() in s.lower())
        if score > 0:
            candidates.append(s)

    return candidates


def collect_urls_from_scripts(page_source: str):
    urls = []
    candidates = extract_json_text_candidates(page_source)

    for text in candidates:
        # 抓 url
        found = collect_urls_from_page_source(text)
        urls.extend(found)

        # 抓 json 风格 key
        key_found = re.findall(
            r'(?:"|\'|)(?:cover|image|img|pic|photo)(?:_url|Url|URL|)(?:"|\'|)\s*:\s*(?:"|\')([^"\']+)(?:"|\')',
            text,
            flags=re.I
        )
        urls.extend(key_found)

    return urls


def score_cover_url(url: str, series_name: str = "", car_name: str = "") -> int:
    """
    给图片 URL 打分，越高越像真实封面
    """
    url = normalize_url(url)
    lower = url.lower()
    score = 0

    if not url:
        return -999

    if is_invalid_cover(url):
        return -999

    # 有效域名/资源特征
    if "motor-mis-img" in lower:
        score += 50
    if "tos-cn-i-dcdx" in lower:
        score += 40
    if "byteimg.com" in lower:
        score += 30
    if ".webp" in lower or ".jpg" in lower or ".jpeg" in lower or ".png" in lower or ".image" in lower:
        score += 10

    # 原图/大图优先
    if "original" in lower:
        score += 25
    if "640:0" in lower:
        score += 10
    if "1200:0" in lower:
        score += 8
    if "resize" in lower:
        score += 5

    # 静态资源减分
    if "motor-fe-static" in lower or "_next/static" in lower:
        score -= 100
    if "code-icon-bg" in lower:
        score -= 100
    if "00412c5f8bcb270239ecc5da7a6fadb0" in lower:
        score -= 120

    # 页面常见的真实车型图路径更可信
    if "img/" in lower:
        score += 8

    return score


def pick_best_cover(candidates, series_name="", car_name=""):
    uniq = []
    seen = set()

    for u in candidates:
        u = normalize_url(u)
        if not u:
            continue
        if u in seen:
            continue
        seen.add(u)
        uniq.append(u)

    scored = []
    for u in uniq:
        s = score_cover_url(u, series_name=series_name, car_name=car_name)
        scored.append((u, s))

    scored.sort(key=lambda x: x[1], reverse=True)

    # 只取高分候选
    for u, s in scored:
        if s >= 20 and is_probably_valid_cover(u):
            return u, scored

    return "", scored


def extract_cover_from_page(driver, car_url: str, series_name: str, car_name: str):
    driver.get(car_url)

    try:
        WebDriverWait(driver, PAGE_WAIT_SEC).until(
            EC.presence_of_element_located((By.TAG_NAME, "body"))
        )
    except Exception:
        pass

    time.sleep(2.5)

    page_source = driver.page_source

    dom_urls = collect_img_urls_from_dom(driver)
    html_urls = collect_urls_from_page_source(page_source)
    script_urls = collect_urls_from_scripts(page_source)

    all_candidates = dom_urls + html_urls + script_urls
    best_url, scored = pick_best_cover(all_candidates, series_name=series_name, car_name=car_name)

    return {
        "best_cover_url": best_url,
        "candidate_count": len(all_candidates),
        "top_candidates": json.dumps(
            [{"url": u, "score": s} for u, s in scored[:20]],
            ensure_ascii=False
        )
    }


# =========================
# 主流程
# =========================

def load_resume_existing(result_csv: str):
    if RESUME and os.path.exists(result_csv):
        try:
            df_old = pd.read_csv(result_csv, encoding="utf-8-sig")
            print(f"[INFO] 检测到历史结果，断点续跑行数: {len(df_old)}")
            return df_old
        except Exception as e:
            print(f"[WARN] 历史结果读取失败，忽略续跑: {e}")
    return pd.DataFrame()


def main():
    ts = now_str()

    data_dir = os.path.join(OUTPUT_ROOT, "data")
    logs_dir = os.path.join(OUTPUT_ROOT, "logs")
    ensure_dir(data_dir)
    ensure_dir(logs_dir)

    result_csv = os.path.join(data_dir, f"{ts}_backfill_cover_result.csv")
    result_xlsx = os.path.join(data_dir, f"{ts}_backfill_cover_result.xlsx")
    logs_csv = os.path.join(logs_dir, f"{ts}_backfill_logs.csv")
    logs_xlsx = os.path.join(logs_dir, f"{ts}_backfill_logs.xlsx")

    latest_result_csv = os.path.join(data_dir, "latest_backfill_cover_result.csv")
    latest_logs_csv = os.path.join(logs_dir, "latest_backfill_logs.csv")

    print("[INFO] 读取 no_cover_rows ...")
    df = pd.read_csv(INPUT_NO_COVER_CSV, encoding="utf-8-sig")
    print(f"[INFO] 无封面车型数: {len(df)}")

    need_cols = ["car_id", "series_name", "car_name", "car_url"]
    for c in need_cols:
        if c not in df.columns:
            raise ValueError(f"输入文件缺少字段: {c}")

    df["car_id"] = df["car_id"].astype(str).str.strip()

    if TEST_MODE:
        df = df.head(LIMIT).copy()
        print(f"[INFO] 当前测试限制 LIMIT={LIMIT}，实际处理: {len(df)}")
    else:
        print(f"[INFO] 全量处理: {len(df)}")

    # 续跑
    df_old = load_resume_existing(latest_result_csv)
    done_ids = set()
    if not df_old.empty and "car_id" in df_old.columns:
        done_ids = set(df_old["car_id"].astype(str).str.strip().tolist())

    todo = df[~df["car_id"].isin(done_ids)].copy()
    print(f"[INFO] 本次待处理: {len(todo)}")

    if len(todo) == 0:
        print("[INFO] 没有待处理数据，结束。")
        return

    print(f"[INFO] 浏览器: {EDGE_BINARY}")
    driver = build_driver()

    result_rows = []
    log_rows = []

    # 把旧数据先放进去
    if not df_old.empty:
        result_rows.extend(df_old.to_dict("records"))

    try:
        for idx, row in enumerate(todo.itertuples(index=False), start=1):
            car_id = safe_str(getattr(row, "car_id", ""))
            series_name = clean_text(getattr(row, "series_name", ""))
            car_name = clean_text(getattr(row, "car_name", ""))
            car_url = safe_str(getattr(row, "car_url", ""))

            print(f"\n[INFO] ===== {idx}/{len(todo)} 补图 car_id={car_id} {series_name} {car_name} =====")
            print(f"[INFO] car_url: {car_url}")

            start_time = time.time()
            success = 0
            cover_url = ""
            err_msg = ""
            candidate_count = 0
            top_candidates = ""

            if not car_url:
                err_msg = "car_url 为空"
                print(f"[WARN] 失败: {err_msg}")
            else:
                try:
                    ext = extract_cover_from_page(driver, car_url, series_name, car_name)
                    cover_url = safe_str(ext.get("best_cover_url", ""))
                    candidate_count = ext.get("candidate_count", 0)
                    top_candidates = ext.get("top_candidates", "")

                    if cover_url and is_probably_valid_cover(cover_url):
                        success = 1
                        print(f"[INFO] 补图成功: {cover_url}")
                    else:
                        cover_url = ""
                        err_msg = "未提取到有效封面"
                        print(f"[WARN] 失败: {err_msg}")

                except Exception as e:
                    err_msg = str(e)
                    print(f"[WARN] 失败: {err_msg}")

            use_sec = round(time.time() - start_time, 2)

            result_rows.append({
                "car_id": car_id,
                "series_name": series_name,
                "car_name": car_name,
                "car_url": car_url,
                "cover_url": cover_url,
                "success": success,
                "error_msg": err_msg,
                "candidate_count": candidate_count,
                "top_candidates": top_candidates,
                "processed_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            })

            log_rows.append({
                "car_id": car_id,
                "series_name": series_name,
                "car_name": car_name,
                "car_url": car_url,
                "success": success,
                "error_msg": err_msg,
                "candidate_count": candidate_count,
                "use_sec": use_sec,
                "processed_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            })

            # 每处理一条就覆盖保存，便于断点续跑
            df_result_now = pd.DataFrame(result_rows)
            df_log_now = pd.DataFrame(log_rows)

            df_result_now.to_csv(latest_result_csv, index=False, encoding="utf-8-sig")
            df_log_now.to_csv(latest_logs_csv, index=False, encoding="utf-8-sig")

            time.sleep(SLEEP_BETWEEN)

    finally:
        driver.quit()

    df_result = pd.DataFrame(result_rows)
    df_logs = pd.DataFrame(log_rows)

    save_csv_xlsx(df_result, result_csv, result_xlsx)
    save_csv_xlsx(df_logs, logs_csv, logs_xlsx)

    # 同步最新
    df_result.to_csv(latest_result_csv, index=False, encoding="utf-8-sig")
    df_logs.to_csv(latest_logs_csv, index=False, encoding="utf-8-sig")

    total = len(df_result)
    succ = int(df_result["success"].fillna(0).sum()) if "success" in df_result.columns else 0
    fail = total - succ

    print("\n[INFO] 全部完成")
    print(f"[INFO] 本次待补车型数: {len(todo)}")
    print(f"[INFO] 当前结果总行数: {total}")
    print(f"[INFO] 成功补图数: {succ}")
    print(f"[INFO] 失败数: {fail}")


if __name__ == "__main__":
    main()