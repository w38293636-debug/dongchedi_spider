# -*- coding: utf-8 -*-
"""
capture_dongchedi_spec_apis_to_local.py

功能：
1. 手动指定主表文件；若为空则自动在 E:\\python-study 下递归扫描 csv/xlsx
2. 自动检测包含 car_id 的文件，并优先挑选最像车型主表的那个
3. 打开懂车帝参数页 https://www.dongchedi.com/auto/params-carIds-{car_id}
4. 监听页面中的 XHR / fetch JSON 响应
5. 更严格地识别“单车参数配置”接口，过滤榜单/筛选接口
6. 原始 JSON 保存到本地 raw_json 目录
7. 展开参数长表保存到 CSV
8. 支持断点续跑（progress.csv）

输出：
- raw_json/*.json
- csv/car_params_long.csv
- csv/raw_responses_index.csv
- logs/progress.csv
"""

import os
import re
import json
import time
import traceback
from datetime import datetime
from urllib.parse import urlparse

import pandas as pd
from playwright.sync_api import sync_playwright


# =========================================================
# 配置区
# =========================================================

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# 方式1：知道真实主表就直接填这里，最稳。留空则自动扫描。
INPUT_FILE = ""

# 自动扫描根目录
SEARCH_ROOT_DIR = r"E:\python-study"

BROWSER_PATHS = [
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
    r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
    os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"),
    os.path.expandvars(r"%LOCALAPPDATA%\Microsoft\Edge\Application\msedge.exe"),
]

PARAM_PAGE_URL = "https://www.dongchedi.com/auto/params-carIds-{}"

OUTPUT_DIR = os.path.join(BASE_DIR, "dongchedi_spec_capture_output")
RAW_JSON_DIR = os.path.join(OUTPUT_DIR, "raw_json")
CSV_DIR = os.path.join(OUTPUT_DIR, "csv")
LOG_DIR = os.path.join(OUTPUT_DIR, "logs")

HEADLESS = False
PAGE_TIMEOUT = 60000
WAIT_AFTER_OPEN_MS = 3500
WAIT_AFTER_SCROLL_MS = 1500
SCROLL_ROUNDS = 8
SAVE_PROGRESS_EVERY = 20

# 先小批量测试；确认后改成 None
LIMIT = 20
SKIP_DONE = True
MIN_SPEC_RESPONSES = 1
EXTRA_WAIT_SECONDS = 3

# 扫描候选表文件时最多检查多少个，避免太慢
MAX_SCAN_FILES = 300

# 进度文件 / 结果文件
PROGRESS_CSV = os.path.join(LOG_DIR, "progress.csv")
PARAMS_LONG_CSV = os.path.join(CSV_DIR, "car_params_long.csv")
RAW_RESPONSES_INDEX_CSV = os.path.join(CSV_DIR, "raw_responses_index.csv")


# =========================================================
# 工具函数
# =========================================================

def ensure_dir(path: str):
    os.makedirs(path, exist_ok=True)


def now_str():
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def clean_text(x):
    if x is None:
        return ""
    s = str(x).replace("\u3000", " ").replace("\xa0", " ")
    s = re.sub(r"\s+", " ", s).strip()
    return s


def safe_print(msg: str):
    print(msg, flush=True)


def find_browser_path():
    for p in BROWSER_PATHS:
        if os.path.exists(p):
            return p
    raise FileNotFoundError("未找到 Edge / Chrome 浏览器，请检查 BROWSER_PATHS")


def read_table_head(path: str, nrows=5) -> pd.DataFrame:
    lower = path.lower()
    if lower.endswith(".csv"):
        return pd.read_csv(path, encoding="utf-8-sig", nrows=nrows)
    if lower.endswith(".xlsx"):
        return pd.read_excel(path, nrows=nrows)
    raise ValueError(f"不支持的文件格式: {path}")


def read_full_table(path: str) -> pd.DataFrame:
    lower = path.lower()
    if lower.endswith(".csv"):
        return pd.read_csv(path, encoding="utf-8-sig")
    if lower.endswith(".xlsx"):
        return pd.read_excel(path)
    raise ValueError(f"不支持的文件格式: {path}")


def guess_col(df: pd.DataFrame, candidates):
    cols_lower = {c.lower(): c for c in df.columns}
    for c in candidates:
        if c in df.columns:
            return c
        if c.lower() in cols_lower:
            return cols_lower[c.lower()]
    return None


def score_table_file(path: str, df_head: pd.DataFrame) -> int:
    """
    对候选主表打分，分数越高越优先。
    """
    score = 0
    name = os.path.basename(path).lower()
    cols = [c.lower() for c in df_head.columns]

    if "all_models_master" in name:
        score += 120
    if "all_models" in name:
        score += 80
    if "models_master" in name:
        score += 60
    if "models" in name:
        score += 30
    if "master" in name:
        score += 20
    if "dongchedi" in name:
        score += 10
    if name.endswith(".csv"):
        score += 15
    elif name.endswith(".xlsx"):
        score += 8

    important_cols = ["car_id", "car_name", "brand_name", "series_name", "year"]
    for c in important_cols:
        if c in cols:
            score += 40

    alt_map = {
        "car_id": ["id", "carid"],
        "car_name": ["name", "model_name"],
        "brand_name": ["brand_text", "brand"],
        "series_name": ["series_name_text", "series"],
    }
    for _, alts in alt_map.items():
        for a in alts:
            if a in cols:
                score += 10

    return score


def find_best_models_file(search_root: str):
    if not os.path.exists(search_root):
        raise FileNotFoundError(f"搜索根目录不存在: {search_root}")

    all_files = []
    for root, _, files in os.walk(search_root):
        for fn in files:
            lower = fn.lower()
            if lower.endswith(".csv") or lower.endswith(".xlsx"):
                all_files.append(os.path.join(root, fn))

    if not all_files:
        raise FileNotFoundError(f"在目录及子目录中未找到 csv/xlsx: {search_root}")

    def rough_score(path: str):
        name = os.path.basename(path).lower()
        s = 0
        for kw, pts in [
            ("all_models_master", 100),
            ("all_models", 80),
            ("models_master", 60),
            ("models", 40),
            ("dongchedi", 10),
            ("car", 8),
        ]:
            if kw in name:
                s += pts
        if path.lower().endswith(".csv"):
            s += 5
        try:
            s += int(os.path.getmtime(path) / 100000)
        except Exception:
            pass
        return s

    all_files.sort(key=rough_score, reverse=True)
    all_files = all_files[:MAX_SCAN_FILES]

    candidates = []

    safe_print(f"[INFO] 开始扫描候选表文件，最多检查 {len(all_files)} 个...")

    for path in all_files:
        try:
            df_head = read_table_head(path, nrows=5)
            if df_head.empty:
                continue

            cols = [c.lower() for c in df_head.columns]
            has_car_id = ("car_id" in cols) or ("id" in cols) or ("carid" in cols)
            if not has_car_id:
                continue

            score = score_table_file(path, df_head)
            candidates.append((score, path, list(df_head.columns)))
        except Exception:
            continue

    if not candidates:
        raise FileNotFoundError(
            f"在 {search_root} 下没有找到包含 car_id/id/carId 列的 csv/xlsx 文件"
        )

    candidates.sort(key=lambda x: x[0], reverse=True)

    safe_print("[INFO] 找到疑似车型主表候选：")
    for i, (score, path, cols) in enumerate(candidates[:15], start=1):
        safe_print(f"[INFO]   {i}. score={score} | {path}")
        safe_print(f"[INFO]      cols={cols}")

    return candidates[0][1]


def scroll_page(page, rounds=SCROLL_ROUNDS, wait_ms=WAIT_AFTER_SCROLL_MS):
    for _ in range(rounds):
        try:
            page.mouse.wheel(0, 2600)
            page.wait_for_timeout(wait_ms)
        except Exception:
            pass


def url_path(url: str):
    try:
        return urlparse(url).path
    except Exception:
        return ""


def safe_filename(name: str):
    return re.sub(r'[\\/*?:"<>|]', "_", str(name))


def save_json(path: str, data):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def read_progress_done_ids(progress_csv_path: str):
    if not os.path.exists(progress_csv_path):
        return set()

    try:
        df = pd.read_csv(progress_csv_path, encoding="utf-8-sig")
        if df.empty or "car_id" not in df.columns or "status" not in df.columns:
            return set()
        ok_df = df[df["status"].astype(str).str.lower() == "success"]
        return set(ok_df["car_id"].astype(str).tolist())
    except Exception:
        return set()


def append_rows_to_csv(rows, csv_path: str):
    if not rows:
        return
    df = pd.DataFrame(rows)
    exists = os.path.exists(csv_path)
    df.to_csv(
        csv_path,
        mode="a",
        index=False,
        header=not exists,
        encoding="utf-8-sig"
    )


def is_json_content_type(headers: dict):
    ct = (headers or {}).get("content-type", "") or (headers or {}).get("Content-Type", "")
    return "json" in ct.lower()


# =========================================================
# 参数接口识别
# =========================================================

def is_suspect_spec_url(url: str) -> bool:
    """
    更严格地判断是否可能是“单车参数接口”
    """
    u = (url or "").lower()
    if "/motor/" not in u:
        return False

    deny_keywords = [
        "rank", "filter", "search", "recommend", "score", "month",
        "sells", "sell", "hot", "brand", "series_all", "condition",
        "tab_list", "option", "options", "list_by", "list?"
    ]
    if any(k in u for k in deny_keywords):
        return False

    allow_keywords = [
        "param", "params", "spec", "config", "compare", "car_param", "car_config"
    ]
    return any(k in u for k in allow_keywords)


def looks_like_real_car_spec_json(data) -> bool:
    """
    根据 JSON 内容判断是不是“真参数配置”
    """
    text = str(data)

    bad_markers = [
        "sells_rank_month", "score_type", "filters", "manufacturer",
        "new_energy_type", "price", "tab_list", "rank_data_type"
    ]
    if any(m in text for m in bad_markers):
        return False

    good_markers = [
        "基本信息", "车身", "发动机", "变速箱", "底盘", "车轮",
        "主动安全", "被动安全", "辅助", "外部配置", "内部配置",
        "舒适", "座椅配置", "智能互联", "影音娱乐", "灯光配置",
        "玻璃", "后视镜", "空调", "冰箱"
    ]
    if any(m in text for m in good_markers):
        return True

    param_markers = [
        "级别", "能源类型", "上市时间", "发动机型号", "最大功率",
        "最大扭矩", "变速箱", "长×宽×高", "轴距", "车身结构", "官方百公里加速时间"
    ]
    if any(m in text for m in param_markers):
        return True

    return False


# =========================================================
# 参数展开
# =========================================================

def flatten_param_json(car_meta: dict, source_url: str, data):
    rows = []

    base = {
        "car_id": str(car_meta.get("car_id", "")),
        "car_name": clean_text(car_meta.get("car_name", "")),
        "brand_name": clean_text(car_meta.get("brand_name", "")),
        "series_name": clean_text(car_meta.get("series_name", "")),
        "year": clean_text(car_meta.get("year", "")),
        "source_url": source_url,
    }

    def add_row(group_name, param_name, param_value, source_path):
        group_name = clean_text(group_name)
        param_name = clean_text(param_name)
        param_value = clean_text(param_value)
        if not param_name:
            return
        rows.append({
            **base,
            "param_group": group_name,
            "param_name": param_name,
            "param_value": param_value,
            "source_path": source_path,
            "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        })

    def walk(obj, path="$", current_group=""):
        if isinstance(obj, dict):
            # 分组型结构
            if ("name" in obj or "title" in obj) and ("items" in obj or "list" in obj):
                group_name = clean_text(obj.get("name") or obj.get("title") or current_group)
                items = obj.get("items") if "items" in obj else obj.get("list")
                if isinstance(items, list):
                    for i, item in enumerate(items):
                        walk(item, f"{path}.items[{i}]", group_name)

            # 参数项模式1
            possible_name = obj.get("name") or obj.get("key") or obj.get("title")
            possible_value = (
                obj.get("value")
                or obj.get("val")
                or obj.get("text")
                or obj.get("display_value")
                or obj.get("content")
            )
            if possible_name is not None and possible_value is not None:
                add_row(current_group, possible_name, possible_value, path)

            # 参数项模式2
            alt_name = obj.get("desc") or obj.get("label")
            alt_value = obj.get("value_name") or obj.get("show_value")
            if alt_name is not None and alt_value is not None:
                add_row(current_group, alt_name, alt_value, path)

            for k, v in obj.items():
                walk(v, f"{path}.{k}", current_group)

        elif isinstance(obj, list):
            for i, item in enumerate(obj):
                walk(item, f"{path}[{i}]", current_group)

    walk(data)

    dedup = {}
    for r in rows:
        key = (r["car_id"], r["param_group"], r["param_name"], r["param_value"])
        dedup[key] = r

    return list(dedup.values())


# =========================================================
# 核心抓取
# =========================================================

def capture_one_car_specs(page, car_meta: dict):
    car_id = str(car_meta["car_id"])
    url = PARAM_PAGE_URL.format(car_id)

    captured = []

    def on_response(resp):
        try:
            rurl = resp.url
            if not is_suspect_spec_url(rurl):
                return

            headers = resp.headers or {}
            if not is_json_content_type(headers):
                return

            if resp.status != 200:
                return

            try:
                data = resp.json()
            except Exception:
                return

            if not looks_like_real_car_spec_json(data):
                return

            captured.append({
                "response_url": rurl,
                "response_path": url_path(rurl),
                "status": resp.status,
                "headers": headers,
                "json_data": data,
            })
        except Exception:
            pass

    page.on("response", on_response)

    page.goto(url, wait_until="domcontentloaded", timeout=PAGE_TIMEOUT)
    page.wait_for_timeout(WAIT_AFTER_OPEN_MS)

    scroll_page(page, rounds=SCROLL_ROUNDS, wait_ms=WAIT_AFTER_SCROLL_MS)

    try:
        page.evaluate("window.scrollTo(0, 0)")
        page.wait_for_timeout(800)
    except Exception:
        pass

    time.sleep(EXTRA_WAIT_SECONDS)

    dedup = {}
    for item in captured:
        dedup[item["response_url"]] = item

    return list(dedup.values())


# =========================================================
# 主流程
# =========================================================

def main():
    ensure_dir(OUTPUT_DIR)
    ensure_dir(RAW_JSON_DIR)
    ensure_dir(CSV_DIR)
    ensure_dir(LOG_DIR)

    if INPUT_FILE and os.path.exists(INPUT_FILE):
        input_file = INPUT_FILE
    else:
        input_file = find_best_models_file(SEARCH_ROOT_DIR)

    browser_path = find_browser_path()

    safe_print(f"[INFO] BASE_DIR: {BASE_DIR}")
    safe_print(f"[INFO] 搜索根目录: {SEARCH_ROOT_DIR}")
    safe_print(f"[INFO] 使用车型主表: {input_file}")
    safe_print(f"[INFO] 浏览器: {browser_path}")
    safe_print(f"[INFO] 输出目录: {OUTPUT_DIR}")

    df = read_full_table(input_file)
    if df.empty:
        raise ValueError("输入主表为空")

    car_id_col = guess_col(df, ["car_id", "id", "carId"])
    car_name_col = guess_col(df, ["car_name", "model_name", "name"])
    brand_name_col = guess_col(df, ["brand_name", "brand_text", "brand"])
    series_name_col = guess_col(df, ["series_name", "series_name_text", "series"])
    year_col = guess_col(df, ["year"])

    if not car_id_col:
        raise ValueError(f"找不到 car_id 列，当前列名: {list(df.columns)}")

    df = df.copy()
    df["car_id"] = df[car_id_col].astype(str)
    df["car_name"] = df[car_name_col].fillna("").astype(str) if car_name_col else ""
    df["brand_name"] = df[brand_name_col].fillna("").astype(str) if brand_name_col else ""
    df["series_name"] = df[series_name_col].fillna("").astype(str) if series_name_col else ""
    df["year"] = df[year_col].fillna("").astype(str) if year_col else ""

    if LIMIT and LIMIT > 0:
        df = df.head(LIMIT).copy()

    if SKIP_DONE:
        done_ids = read_progress_done_ids(PROGRESS_CSV)
        if done_ids:
            before = len(df)
            df = df[~df["car_id"].isin(done_ids)].copy()
            after = len(df)
            safe_print(f"[INFO] 已跳过成功 car_id: {before - after}")

    total = len(df)
    safe_print(f"[INFO] 本次待抓车型数: {total}")

    if total == 0:
        safe_print("[INFO] 没有待处理任务")
        return

    success_count = 0
    fail_count = 0
    progress_buffer = []
    long_rows_buffer = []
    raw_index_buffer = []

    with sync_playwright() as p:
        browser = p.chromium.launch(
            headless=HEADLESS,
            executable_path=browser_path,
        )
        context = browser.new_context(
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/122.0.0.0 Safari/537.36"
            ),
            viewport={"width": 1600, "height": 1000},
            locale="zh-CN",
        )
        page = context.new_page()

        try:
            for idx, (_, row) in enumerate(df.iterrows(), start=1):
                car_meta = {
                    "car_id": str(row["car_id"]),
                    "car_name": clean_text(row["car_name"]),
                    "brand_name": clean_text(row["brand_name"]),
                    "series_name": clean_text(row["series_name"]),
                    "year": clean_text(row["year"]),
                }
                car_id = car_meta["car_id"]

                safe_print(f"\n[INFO] ===== {idx}/{total} 抓参数 car_id={car_id} {car_meta['car_name']} =====")

                try:
                    responses = capture_one_car_specs(page, car_meta)

                    if len(responses) < MIN_SPEC_RESPONSES:
                        progress_buffer.append({
                            "car_id": car_id,
                            "car_name": car_meta["car_name"],
                            "status": "failed",
                            "reason": "未抓到足够的真实参数接口",
                            "response_count": len(responses),
                            "param_row_count": 0,
                            "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        })
                        fail_count += 1
                        safe_print("[WARN] 未抓到足够的真实参数接口")
                        continue

                    total_long_rows = 0

                    for resp_idx, item in enumerate(responses, start=1):
                        response_url = item["response_url"]
                        json_data = item["json_data"]

                        raw_name = f"{car_id}_{resp_idx}_{safe_filename(os.path.basename(url_path(response_url)) or 'resp')}.json"
                        raw_path = os.path.join(RAW_JSON_DIR, raw_name)
                        save_json(raw_path, json_data)

                        raw_index_buffer.append({
                            "car_id": car_id,
                            "car_name": car_meta["car_name"],
                            "brand_name": car_meta["brand_name"],
                            "series_name": car_meta["series_name"],
                            "year": car_meta["year"],
                            "response_url": response_url,
                            "response_path": item["response_path"],
                            "status": item["status"],
                            "raw_json_path": raw_path,
                            "captured_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        })

                        long_rows = flatten_param_json(car_meta, response_url, json_data)
                        total_long_rows += len(long_rows)
                        long_rows_buffer.extend(long_rows)

                    progress_buffer.append({
                        "car_id": car_id,
                        "car_name": car_meta["car_name"],
                        "status": "success",
                        "reason": "",
                        "response_count": len(responses),
                        "param_row_count": total_long_rows,
                        "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    })

                    success_count += 1
                    safe_print(f"[INFO] 成功: 接口数={len(responses)} | 参数行数={total_long_rows}")

                except Exception as e:
                    fail_count += 1
                    err = f"{type(e).__name__}: {e}"

                    progress_buffer.append({
                        "car_id": car_id,
                        "car_name": car_meta["car_name"],
                        "status": "failed",
                        "reason": err,
                        "response_count": 0,
                        "param_row_count": 0,
                        "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    })

                    safe_print(f"[ERROR] 失败: {err}")
                    safe_print(traceback.format_exc())

                if (idx % SAVE_PROGRESS_EVERY == 0) or (idx == total):
                    append_rows_to_csv(progress_buffer, PROGRESS_CSV)
                    append_rows_to_csv(long_rows_buffer, PARAMS_LONG_CSV)
                    append_rows_to_csv(raw_index_buffer, RAW_RESPONSES_INDEX_CSV)

                    progress_buffer = []
                    long_rows_buffer = []
                    raw_index_buffer = []

                    safe_print(f"[INFO] 当前累计成功={success_count} | 失败={fail_count}")

        finally:
            context.close()
            browser.close()

    safe_print("\n[INFO] 全部完成")
    safe_print(f"[INFO] 成功数: {success_count}")
    safe_print(f"[INFO] 失败数: {fail_count}")
    safe_print(f"[INFO] 参数长表: {PARAMS_LONG_CSV}")
    safe_print(f"[INFO] 原始响应索引: {RAW_RESPONSES_INDEX_CSV}")
    safe_print(f"[INFO] 进度文件: {PROGRESS_CSV}")


if __name__ == "__main__":
    main()