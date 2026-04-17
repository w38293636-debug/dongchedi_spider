# crawl_dongchedi_all_models_with_images_v2.py

import os
import re
import json
import time
import requests
import pandas as pd
from bs4 import BeautifulSoup
from urllib.parse import urljoin
from playwright.sync_api import sync_playwright


# =========================
# 配置
# =========================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

OUTPUT_DIR = os.path.join(BASE_DIR, "dongchedi_all_models_output_v2")
HTML_DIR = os.path.join(OUTPUT_DIR, "html")
RAW_DIR = os.path.join(OUTPUT_DIR, "raw_json")
LOG_DIR = os.path.join(OUTPUT_DIR, "logs")

BASE_HOST = "https://www.dongchedi.com"
ENTRY_BRAND_INDEX = "https://www.dongchedi.com/auto/library-brand/x"

HEADLESS = False
PAGE_TIMEOUT = 60000
WAIT_MS = 2500
SCROLL_WAIT_MS = 1200
SCROLL_ROUNDS = 10

# 调试时可限制；正式跑保持 0
MAX_BRANDS = 0
MAX_SERIES = 0

AID = "1839"
APP_NAME = "auto_web_pc"
CITY_NAME = "海口"

REQUEST_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/122.0.0.0 Safari/537.36"
    ),
    "Referer": BASE_HOST,
    "Accept": "application/json, text/plain, */*",
}


LETTER_TABS = [
    "热门",
    "A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M",
    "N", "O", "P", "Q", "R", "S", "T", "U", "V", "W", "X", "Y", "Z"
]


# =========================
# 工具函数
# =========================
def ensure_dir(path: str):
    if not os.path.exists(path):
        os.makedirs(path, exist_ok=True)


def now_str():
    return time.strftime("%Y%m%d_%H%M%S")


def clean_text(s):
    if s is None:
        return ""
    s = str(s).replace("\u3000", " ").replace("\xa0", " ")
    s = re.sub(r"\s+", " ", s).strip()
    return s


def safe_filename(name: str):
    return re.sub(r'[\\/*?:"<>|]', "_", name)


def save_text(path: str, text: str):
    with open(path, "w", encoding="utf-8") as f:
        f.write(text)


def save_json(path: str, data):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def find_browser_path():
    candidates = [
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"),
        os.path.expandvars(r"%LOCALAPPDATA%\Microsoft\Edge\Application\msedge.exe"),
    ]
    for path in candidates:
        if os.path.exists(path):
            return path
    raise FileNotFoundError("没有找到 Edge 或 Chrome 浏览器。")


def build_session():
    s = requests.Session()
    s.headers.update(REQUEST_HEADERS)
    return s


def extract_series_id_from_param_href(href: str):
    if not href:
        return None
    m = re.search(r"/auto/params-carIds-x-(\d+)", href)
    return m.group(1) if m else None


def extract_series_id_from_series_href(href: str):
    if not href:
        return None
    m = re.search(r"/auto/series/(\d+)", href)
    return m.group(1) if m else None


def normalize_scalar(v):
    if v is None:
        return ""
    if isinstance(v, bool):
        return "true" if v else "false"
    return str(v)


# =========================
# Playwright 页面操作
# =========================
def scroll_page(page, rounds=SCROLL_ROUNDS, wait_ms=SCROLL_WAIT_MS):
    for _ in range(rounds):
        page.mouse.wheel(0, 2800)
        page.wait_for_timeout(wait_ms)


def click_tab_if_exists(page, tab_text):
    try:
        locator = page.get_by_text(tab_text, exact=False)
        if locator.count() > 0:
            locator.first.click(timeout=3000)
            page.wait_for_timeout(1500)
            print(f"[INFO] 已点击字母标签: {tab_text}")
            return True
    except Exception:
        pass
    return False


# =========================
# Step 1: 抓全部品牌页
# =========================
def get_all_brand_links(page):
    page.goto(ENTRY_BRAND_INDEX, wait_until="domcontentloaded", timeout=PAGE_TIMEOUT)
    page.wait_for_timeout(WAIT_MS)

    all_brand_links = {}
    html_snapshots = {}

    for tab in LETTER_TABS:
        click_tab_if_exists(page, tab)
        scroll_page(page, rounds=8, wait_ms=1000)

        html = page.content()
        html_snapshots[tab] = html
        soup = BeautifulSoup(html, "lxml")

        for a in soup.find_all("a"):
            href = a.get("href")
            text = clean_text(a.get_text(" ", strip=True))
            if not href:
                continue

            full = urljoin(BASE_HOST, href)
            if "/auto/library-brand/" not in full:
                continue

            # 排除品牌入口页自己
            if full.rstrip("/") == ENTRY_BRAND_INDEX.rstrip("/"):
                continue

            m = re.search(r"/auto/library-brand/(\d+)", full)
            if not m:
                continue

            brand_id = m.group(1)
            if brand_id not in all_brand_links:
                all_brand_links[brand_id] = {
                    "brand_id": brand_id,
                    "brand_text": text,
                    "brand_url": full,
                    "from_tab": tab,
                }

    return list(all_brand_links.values()), html_snapshots


# =========================
# Step 2: 从品牌页抓车系
# =========================
def parse_series_from_brand_page(html: str, brand_url: str, brand_text: str):
    soup = BeautifulSoup(html, "lxml")
    series_map = {}

    # 1）先抓所有 /auto/series/{id} 的车系链接
    for a in soup.find_all("a"):
        href = a.get("href")
        text = clean_text(a.get_text(" ", strip=True))
        if not href:
            continue

        full = urljoin(BASE_HOST, href)
        sid = extract_series_id_from_series_href(full)
        if not sid:
            continue

        if sid not in series_map:
            series_map[sid] = {
                "series_id": sid,
                "series_url": full,
                "series_name_text": text,
                "series_param_url": f"{BASE_HOST}/auto/params-carIds-x-{sid}",
                "series_cover_image": "",
                "brand_url": brand_url,
                "brand_text": brand_text,
            }

    # 2）抓参数页入口，并尝试补图、补名字
    for a in soup.find_all("a"):
        href = a.get("href")
        if not href:
            continue

        full = urljoin(BASE_HOST, href)
        sid = extract_series_id_from_param_href(full)
        if not sid:
            continue

        if sid not in series_map:
            series_map[sid] = {
                "series_id": sid,
                "series_url": f"{BASE_HOST}/auto/series/{sid}",
                "series_name_text": "",
                "series_param_url": full,
                "series_cover_image": "",
                "brand_url": brand_url,
                "brand_text": brand_text,
            }
        else:
            series_map[sid]["series_param_url"] = full

        # 向上找图片
        img_url = ""
        parent = a.parent
        for _ in range(5):
            if parent is None:
                break
            img = parent.find("img")
            if img:
                img_url = (
                    img.get("src")
                    or img.get("data-src")
                    or img.get("srcset")
                    or ""
                )
                img_url = clean_text(img_url)
                if img_url:
                    break
            parent = parent.parent

        if img_url and not series_map[sid]["series_cover_image"]:
            series_map[sid]["series_cover_image"] = img_url

        # 如果车系名还是空，尝试从周围文本提取
        if not series_map[sid]["series_name_text"]:
            around_text = clean_text(a.parent.get_text(" ", strip=True) if a.parent else "")
            around_text = around_text.replace("参数", "").replace("图片", "").replace("询底价", "").strip()
            if around_text:
                series_map[sid]["series_name_text"] = around_text

    # 3）清洗名字：去掉“参数”“图片”等垃圾字
    for sid, row in series_map.items():
        name = clean_text(row["series_name_text"])
        name = re.sub(r"\b参数\b", "", name)
        name = re.sub(r"\b图片\b", "", name)
        name = re.sub(r"\b询底价\b", "", name)
        name = re.sub(r"\b经销商报价\b", "", name)
        name = clean_text(name)

        if not name:
            name = f"series_{sid}"

        row["series_name_text"] = name

    return list(series_map.values())


# =========================
# Step 3: 接口请求
# =========================
def fetch_car_list(session: requests.Session, series_id: str):
    url = (
        f"{BASE_HOST}/motor/pc/car/series/car_list"
        f"?aid={AID}&app_name={APP_NAME}&series_id={series_id}&city_name={CITY_NAME}"
    )
    resp = session.get(url, timeout=30)
    resp.raise_for_status()
    return resp.json(), url


def fetch_color_pic(session: requests.Session, series_id: str):
    url = (
        f"{BASE_HOST}/motor/pc/car/series/car_360_color_pic"
        f"?aid={AID}&app_name={APP_NAME}&series_id={series_id}&city_name={CITY_NAME}"
    )
    resp = session.get(url, timeout=30)
    resp.raise_for_status()
    return resp.json(), url


# =========================
# Step 4: 解析 car_list
# =========================
def extract_models_from_car_list(car_list_json, series_meta):
    rows = []
    tab_list = car_list_json.get("data", {}).get("tab_list", [])

    for tab in tab_list:
        tab_key = clean_text(tab.get("tab_key"))
        tab_text = clean_text(tab.get("tab_text"))
        items = tab.get("data", [])

        for item in items:
            if not isinstance(item, dict):
                continue

            info = item.get("info", {})
            if not isinstance(info, dict):
                continue

            car_id = info.get("car_id") or info.get("id")
            if not car_id:
                continue

            row = {
                "series_id": series_meta["series_id"],
                "series_name_text": series_meta["series_name_text"],
                "series_url": series_meta["series_url"],
                "series_param_url": series_meta["series_param_url"],
                "series_cover_image": series_meta["series_cover_image"],
                "brand_text": series_meta["brand_text"],
                "brand_url": series_meta["brand_url"],

                "tab_key": tab_key,
                "tab_text": tab_text,
                "car_id": str(car_id),
                "car_name": clean_text(info.get("car_name") or info.get("name")),
                "name": clean_text(info.get("name")),
                "brand_name": clean_text(info.get("brand_name")),
                "series_name": clean_text(info.get("series_name")),
                "year": normalize_scalar(info.get("year")),
                "sale_status": normalize_scalar(info.get("sale_status")),
            }

            # 保留 car_list 里的基础字段
            for k, v in info.items():
                if isinstance(v, (dict, list)):
                    continue
                key = f"carlist_{k}"
                if key not in row:
                    row[key] = normalize_scalar(v)

            rows.append(row)

    dedup = {}
    for r in rows:
        dedup[r["car_id"]] = r

    return list(dedup.values())


# =========================
# Step 5: 解析 color_pic
# =========================
def extract_images_long_table(color_json, series_meta):
    rows = []
    color_pic_list = color_json.get("data", {}).get("color_pic_list", [])

    for color_group in color_pic_list:
        if not isinstance(color_group, dict):
            continue

        color_name = clean_text(color_group.get("color_name"))
        pic_list = color_group.get("pic_list", [])

        if not isinstance(pic_list, list):
            continue

        for item in pic_list:
            if not isinstance(item, dict):
                continue

            car_id = item.get("car_id")
            if not car_id:
                continue

            car_name = clean_text(item.get("car_name"))
            year = normalize_scalar(item.get("year"))
            sale_status = normalize_scalar(item.get("sale_status"))
            pics = item.get("pics", []) if isinstance(item.get("pics"), list) else []

            if not pics:
                rows.append({
                    "series_id": series_meta["series_id"],
                    "series_name_text": series_meta["series_name_text"],
                    "brand_text": series_meta["brand_text"],
                    "car_id": str(car_id),
                    "car_name": car_name,
                    "year": year,
                    "sale_status": sale_status,
                    "color_name": color_name,
                    "image_index": "",
                    "image_url": "",
                })
            else:
                for idx, img_url in enumerate(pics, start=1):
                    rows.append({
                        "series_id": series_meta["series_id"],
                        "series_name_text": series_meta["series_name_text"],
                        "brand_text": series_meta["brand_text"],
                        "car_id": str(car_id),
                        "car_name": car_name,
                        "year": year,
                        "sale_status": sale_status,
                        "color_name": color_name,
                        "image_index": idx,
                        "image_url": img_url,
                    })

    return rows


def build_image_summary(image_rows):
    """
    从长表汇总到车型主表，只保留:
    - pic_count
    - pic_first_url
    - pic_color_names
    """
    summary = {}

    for row in image_rows:
        cid = str(row["car_id"])
        if cid not in summary:
            summary[cid] = {
                "pic_count": 0,
                "pic_first_url": "",
                "pic_color_names": [],
            }

        img_url = clean_text(row.get("image_url"))
        color_name = clean_text(row.get("color_name"))

        if img_url:
            summary[cid]["pic_count"] += 1
            if not summary[cid]["pic_first_url"]:
                summary[cid]["pic_first_url"] = img_url

        if color_name and color_name not in summary[cid]["pic_color_names"]:
            summary[cid]["pic_color_names"].append(color_name)

    for cid in summary:
        summary[cid]["pic_color_names"] = " | ".join(summary[cid]["pic_color_names"])

    return summary


def merge_models_with_image_summary(model_rows, image_summary):
    result = []
    for row in model_rows:
        cid = str(row["car_id"])
        info = image_summary.get(cid, {
            "pic_count": 0,
            "pic_first_url": "",
            "pic_color_names": "",
        })
        merged = dict(row)
        merged.update(info)
        result.append(merged)
    return result


# =========================
# 主程序
# =========================
def main():
    ensure_dir(OUTPUT_DIR)
    ensure_dir(HTML_DIR)
    ensure_dir(RAW_DIR)
    ensure_dir(LOG_DIR)

    ts = now_str()
    browser_path = find_browser_path()
    session = build_session()

    print(f"[INFO] 浏览器: {browser_path}")
    print(f"[INFO] 品牌入口: {ENTRY_BRAND_INDEX}")

    all_brand_rows = []
    all_series_rows = []
    all_model_rows = []
    all_image_rows = []
    run_logs = []

    # 1. 抓全部品牌页
    with sync_playwright() as p:
        browser = p.chromium.launch(
            headless=HEADLESS,
            executable_path=browser_path
        )
        context = browser.new_context(
            user_agent=REQUEST_HEADERS["User-Agent"],
            viewport={"width": 1600, "height": 1000},
            locale="zh-CN",
        )
        page = context.new_page()

        try:
            brand_links, html_snapshots = get_all_brand_links(page)

            for tab, html in html_snapshots.items():
                save_text(os.path.join(HTML_DIR, f"{ts}_brand_index_{safe_filename(tab)}.html"), html)

            if MAX_BRANDS and MAX_BRANDS > 0:
                brand_links = brand_links[:MAX_BRANDS]

            print(f"[INFO] 品牌页数量: {len(brand_links)}")
            all_brand_rows.extend(brand_links)

            # 2. 品牌页抓车系
            for idx, brand in enumerate(brand_links, start=1):
                brand_url = brand["brand_url"]
                brand_text = brand["brand_text"] or f"brand_{brand['brand_id']}"

                print(f"\n[INFO] ===== 品牌 {idx}/{len(brand_links)}: {brand_text} =====")
                print(f"[INFO] URL: {brand_url}")

                try:
                    page.goto(brand_url, wait_until="domcontentloaded", timeout=PAGE_TIMEOUT)
                    page.wait_for_timeout(WAIT_MS)
                    scroll_page(page, rounds=8, wait_ms=1000)

                    html = page.content()
                    save_text(os.path.join(HTML_DIR, f"{ts}_{safe_filename(brand_text)}.html"), html)

                    series_rows = parse_series_from_brand_page(html, brand_url, brand_text)

                    print(f"[INFO] 本品牌抓到车系数: {len(series_rows)}")

                    all_series_rows.extend(series_rows)

                    run_logs.append({
                        "type": "brand",
                        "brand_text": brand_text,
                        "brand_url": brand_url,
                        "ok": True,
                        "series_count": len(series_rows),
                    })

                except Exception as e:
                    print(f"[WARN] 品牌页失败: {brand_text} -> {e}")
                    run_logs.append({
                        "type": "brand",
                        "brand_text": brand_text,
                        "brand_url": brand_url,
                        "ok": False,
                        "reason": str(e),
                    })

        finally:
            browser.close()

    # 车系去重
    dedup_series = {}
    for row in all_series_rows:
        sid = row["series_id"]
        if sid not in dedup_series:
            dedup_series[sid] = row
        else:
            # 优先保留名字更像车系名的
            old_name = clean_text(dedup_series[sid].get("series_name_text"))
            new_name = clean_text(row.get("series_name_text"))

            if (old_name.startswith("series_") or old_name == "参数" or len(old_name) <= 2) and new_name:
                dedup_series[sid]["series_name_text"] = new_name

            if not dedup_series[sid].get("series_cover_image") and row.get("series_cover_image"):
                dedup_series[sid]["series_cover_image"] = row["series_cover_image"]

    all_series_rows = list(dedup_series.values())

    if MAX_SERIES and MAX_SERIES > 0:
        all_series_rows = all_series_rows[:MAX_SERIES]

    print(f"\n[INFO] 去重后车系总数: {len(all_series_rows)}")

    df_brands = pd.DataFrame(all_brand_rows)
    df_series = pd.DataFrame(all_series_rows)

    brands_csv = os.path.join(LOG_DIR, f"{ts}_all_brands.csv")
    series_csv = os.path.join(LOG_DIR, f"{ts}_all_series.csv")

    df_brands.to_csv(brands_csv, index=False, encoding="utf-8-sig")
    df_series.to_csv(series_csv, index=False, encoding="utf-8-sig")

    print(f"[INFO] 品牌表已保存: {brands_csv}")
    print(f"[INFO] 车系表已保存: {series_csv}")

    # 3. 遍历车系抓车型和图片
    for idx, series in enumerate(all_series_rows, start=1):
        series_id = series["series_id"]
        series_name = clean_text(series["series_name_text"]) or f"series_{series_id}"

        print(f"\n[INFO] ===== 车系 {idx}/{len(all_series_rows)}: {series_name} ({series_id}) =====")

        try:
            car_list_json, car_list_url = fetch_car_list(session, series_id)
            color_json, color_url = fetch_color_pic(session, series_id)

            save_json(
                os.path.join(RAW_DIR, f"{ts}_series_{series_id}_car_list.json"),
                car_list_json
            )
            save_json(
                os.path.join(RAW_DIR, f"{ts}_series_{series_id}_color_pic.json"),
                color_json
            )

            model_rows = extract_models_from_car_list(car_list_json, series)
            image_rows = extract_images_long_table(color_json, series)
            image_summary = build_image_summary(image_rows)
            merged_rows = merge_models_with_image_summary(model_rows, image_summary)

            for r in merged_rows:
                r["car_list_api_url"] = car_list_url
                r["color_pic_api_url"] = color_url

            for r in image_rows:
                r["color_pic_api_url"] = color_url
                r["series_url"] = series["series_url"]
                r["series_param_url"] = series["series_param_url"]

            all_model_rows.extend(merged_rows)
            all_image_rows.extend(image_rows)

            run_logs.append({
                "type": "series",
                "series_id": series_id,
                "series_name_text": series_name,
                "ok": True,
                "model_count": len(merged_rows),
                "image_row_count": len(image_rows),
            })

            print(f"[INFO] 车型数: {len(merged_rows)}")
            print(f"[INFO] 图片明细数: {len(image_rows)}")

        except Exception as e:
            print(f"[WARN] 车系失败: {series_id} -> {e}")
            run_logs.append({
                "type": "series",
                "series_id": series_id,
                "series_name_text": series_name,
                "ok": False,
                "reason": str(e),
            })

    # 车型去重
    dedup_models = {}
    for row in all_model_rows:
        dedup_models[str(row["car_id"])] = row
    all_model_rows = list(dedup_models.values())

    print(f"\n[INFO] 去重后车型总数: {len(all_model_rows)}")
    print(f"[INFO] 图片长表总数: {len(all_image_rows)}")

    # 保存日志
    df_logs = pd.DataFrame(run_logs)
    log_csv = os.path.join(LOG_DIR, f"{ts}_run_logs.csv")
    df_logs.to_csv(log_csv, index=False, encoding="utf-8-sig")
    print(f"[INFO] 运行日志已保存: {log_csv}")

    # 保存车型主表
    if all_model_rows:
        df_models = pd.DataFrame(all_model_rows)

        front_cols = [
            "car_id", "car_name", "name", "year",
            "brand_name", "brand_text",
            "series_id", "series_name", "series_name_text",
            "tab_text",
            "pic_count", "pic_color_names", "pic_first_url",
            "series_cover_image",
            "series_url", "series_param_url"
        ]
        front_cols = [c for c in front_cols if c in df_models.columns]
        other_cols = [c for c in df_models.columns if c not in front_cols]
        df_models = df_models[front_cols + other_cols]

        models_csv = os.path.join(LOG_DIR, f"{ts}_all_models_master.csv")
        models_xlsx = os.path.join(LOG_DIR, f"{ts}_all_models_master.xlsx")

        df_models.to_csv(models_csv, index=False, encoding="utf-8-sig")
        print(f"[INFO] 车型主表 CSV 已保存: {models_csv}")

        try:
            import openpyxl  # noqa: F401
            df_models.to_excel(models_xlsx, index=False)
            print(f"[INFO] 车型主表 Excel 已保存: {models_xlsx}")
        except Exception as e:
            print(f"[WARN] 车型主表 Excel 未保存: {e}")

    # 保存图片长表
    if all_image_rows:
        df_images = pd.DataFrame(all_image_rows)

        image_cols = [
            "car_id", "car_name", "year",
            "brand_text", "series_id", "series_name_text",
            "color_name", "image_index", "image_url",
            "series_url", "series_param_url", "color_pic_api_url"
        ]
        image_cols = [c for c in image_cols if c in df_images.columns] + [
            c for c in df_images.columns if c not in image_cols
        ]
        df_images = df_images[image_cols]

        images_csv = os.path.join(LOG_DIR, f"{ts}_all_model_images_long.csv")
        images_xlsx = os.path.join(LOG_DIR, f"{ts}_all_model_images_long.xlsx")

        df_images.to_csv(images_csv, index=False, encoding="utf-8-sig")
        print(f"[INFO] 图片长表 CSV 已保存: {images_csv}")

        try:
            import openpyxl  # noqa: F401
            df_images.to_excel(images_xlsx, index=False)
            print(f"[INFO] 图片长表 Excel 已保存: {images_xlsx}")
        except Exception as e:
            print(f"[WARN] 图片长表 Excel 未保存: {e}")

    print("\n[INFO] 全部完成")


if __name__ == "__main__":
    main()