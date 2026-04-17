# -*- coding: utf-8 -*-
"""
fetch_dongchedi_param_pages.py

说明：
1. 从已有 car_list JSON 中提取 car_id / car_name / year / brand / series
2. 打开懂车帝参数页 https://www.dongchedi.com/auto/params-carIds-{car_id}
3. 自动点击“参数配置 / 查看完整参数配置”
4. 直接从页面 DOM 文本中抽取参数分类、参数名、参数值
5. 输出参数长表、宽表、页面日志

注意：
- 本版本不新建脚本，只替换当前文件
- 默认关闭每页全屏截图，减少浏览器崩溃概率
"""

import os
import re
import json
import glob
import time
import traceback
import pandas as pd
from playwright.sync_api import sync_playwright


# =========================
# 配置
# =========================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# 之前抓下来的 car_list JSON 所在目录
CAR_LIST_DIR = os.path.join(BASE_DIR, "dongchedi_api_capture", "raw_json")

OUTPUT_DIR = os.path.join(BASE_DIR, "dongchedi_param_pages_output")
HTML_DIR = os.path.join(OUTPUT_DIR, "html")
RAW_JSON_DIR = os.path.join(OUTPUT_DIR, "raw_json")
LONG_DIR = os.path.join(OUTPUT_DIR, "long_table")
WIDE_DIR = os.path.join(OUTPUT_DIR, "wide_table")
LOG_DIR = os.path.join(OUTPUT_DIR, "logs")
IMG_DIR = os.path.join(OUTPUT_DIR, "img")

HEADLESS = False
PAGE_TIMEOUT = 60000
WAIT_MS = 2500
SCROLL_WAIT_MS = 1000
SCROLL_ROUNDS = 6

# 0=全量
MAX_CARS = 0

# 是否保存截图。大量抓取时建议 False，避免浏览器崩
SAVE_SCREENSHOT = False

BASE_HOST = "https://www.dongchedi.com"

CATEGORY_ALIASES = [
    ["基本信息"],
    ["车身"],
    ["发动机", "电动机", "发动机/电动机"],
    ["电池/充电"],
    ["变速箱"],
    ["底盘/转向", "底盘", "转向"],
    ["车轮/制动", "车轮", "制动"],
    ["主动安全"],
    ["被动安全"],
    ["辅助/操控配置", "辅助/操控", "辅助/操控..."],
    ["外部配置"],
    ["内部配置"],
    ["舒适/防盗配置", "舒适/防盗", "舒适/防盗..."],
    ["座椅配置"],
    ["智能互联"],
    ["影音娱乐"],
    ["灯光配置"],
    ["玻璃/后视镜", "玻璃/后视", "玻璃/后视镜..."],
    ["空调/冰箱"],
    ["智能化配置"],
    ["选装包"],
]

GROUP_NAME_SET = {
    "基本信息", "车身", "发动机", "电池/充电", "变速箱", "底盘/转向", "车轮/制动",
    "主动安全", "被动安全", "辅助/操控配置", "外部配置", "内部配置", "舒适/防盗配置",
    "座椅配置", "智能互联", "影音娱乐", "灯光配置", "玻璃/后视镜", "空调/冰箱",
    "智能化配置", "选装包"
}


# =========================
# 工具函数
# =========================
def ensure_dir(path: str):
    if not os.path.exists(path):
        os.makedirs(path, exist_ok=True)


def save_text(path: str, text: str):
    with open(path, "w", encoding="utf-8") as f:
        f.write(text)


def save_json(path: str, data):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def load_json(path: str):
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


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


def normalize_scalar(v):
    if v is None:
        return ""
    if isinstance(v, bool):
        return "true" if v else "false"
    return str(v)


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


def is_browser_closed_error(e: Exception) -> bool:
    msg = str(e).lower()
    keys = [
        "target page, context or browser has been closed",
        "browser has been closed",
        "context has been closed",
        "page has been closed",
        "target closed"
    ]
    return any(k in msg for k in keys)


# =========================
# car_list 读取
# =========================
def find_latest_car_list_file():
    files = glob.glob(os.path.join(CAR_LIST_DIR, "*car_list*.json"))
    if not files:
        raise FileNotFoundError(
            f"在目录中找不到 car_list JSON：{CAR_LIST_DIR}\n"
            f"请确认前面的 car_list 抓取已经跑过。"
        )
    files.sort(key=os.path.getmtime, reverse=True)
    return files[0]


def extract_cars_from_car_list(data):
    rows = []
    tab_list = data.get("data", {}).get("tab_list", [])

    for tab in tab_list:
        tab_text = clean_text(tab.get("tab_text"))
        items = tab.get("data", [])

        for item in items:
            if not isinstance(item, dict):
                continue

            info = item.get("info", {})
            if not isinstance(info, dict):
                continue

            car_id = info.get("car_id") or info.get("id")
            car_name = info.get("car_name") or info.get("name")
            if not car_id:
                continue

            rows.append({
                "car_id": str(car_id),
                "car_name": clean_text(car_name),
                "year": info.get("year"),
                "brand_name": clean_text(info.get("brand_name")),
                "series_name": clean_text(info.get("series_name")),
                "tab_text": tab_text,
                "param_url": f"{BASE_HOST}/auto/params-carIds-{car_id}",
            })

    dedup = {}
    for r in rows:
        dedup[str(r["car_id"])] = r

    result = list(dedup.values())

    def sort_key(x):
        year = x.get("year")
        try:
            year = int(year) if year is not None else 0
        except Exception:
            year = 0
        return (-year, x["car_id"])

    result.sort(key=sort_key)
    return result


# =========================
# Playwright 页面操作
# =========================
def try_click_by_text(page, texts, timeout=3000):
    for txt in texts:
        try:
            locator = page.get_by_text(txt, exact=False)
            if locator.count() > 0:
                locator.first.click(timeout=timeout)
                page.wait_for_timeout(1200)
                print(f"[INFO] 已点击: {txt}")
                return True
        except Exception:
            pass
    return False


def close_possible_popups(page):
    popup_texts = ["知道了", "我知道了", "关闭", "暂不", "以后再说", "同意并继续"]
    for _ in range(2):
        try_click_by_text(page, popup_texts, timeout=1200)


def open_param_section(page):
    return try_click_by_text(page, ["参数配置", "参配", "配置", "车型参数", "详细配置"], timeout=4000)


def open_full_specs(page):
    texts = ["查看完整参数配置", "查看完整参数", "完整参数配置", "完整参数"]
    ok = try_click_by_text(page, texts, timeout=5000)
    if ok:
        page.wait_for_timeout(2500)
        return True

    selectors = ["a", "button", "div", "span"]
    for sel in selectors:
        for txt in texts:
            try:
                locator = page.locator(f"{sel}:has-text('{txt}')")
                if locator.count() > 0:
                    locator.first.click(timeout=4000)
                    page.wait_for_timeout(2500)
                    print(f"[INFO] 已点击 {sel}: {txt}")
                    return True
            except Exception:
                pass

    print("[WARN] 没点到“查看完整参数配置”")
    return False


def click_aliases_anywhere(page, aliases):
    for alias in aliases:
        try:
            locator = page.get_by_text(alias, exact=False)
            if locator.count() > 0:
                locator.first.click(timeout=3000)
                page.wait_for_timeout(1000)
                print(f"[INFO] 已点击分类/区域: {alias}")
                return True
        except Exception:
            pass

    js = r"""
    (aliases) => {
        function raw(s) {
            return String(s || "").trim();
        }
        function visible(el) {
            const style = window.getComputedStyle(el);
            if (!style) return true;
            if (style.display === "none" || style.visibility === "hidden") return false;
            const rect = el.getBoundingClientRect();
            return rect.width > 0 && rect.height > 0;
        }

        const all = Array.from(document.querySelectorAll("*")).filter(el => visible(el));
        let best = null;
        let bestScore = -1;

        for (const el of all) {
            const txt = raw(el.innerText);
            if (!txt) continue;

            let score = 0;
            for (const a of aliases) {
                const aa = raw(a);
                if (!aa) continue;
                if (txt === aa) score += 20;
                else if (txt.includes(aa) && txt.length <= 40) score += 12;
            }

            if (score > bestScore) {
                best = el;
                bestScore = score;
            }
        }

        if (!best) return {ok: false};
        best.scrollIntoView({block: "center"});
        best.click();
        return {ok: true, text: raw(best.innerText), score: bestScore};
    }
    """
    try:
        result = page.evaluate(js, aliases)
        if result.get("ok"):
            page.wait_for_timeout(1000)
            print(f"[INFO] JS 点击成功: {result.get('text')}")
            return True
    except Exception:
        pass

    return False


def scroll_page(page, rounds=SCROLL_ROUNDS, wait_ms=SCROLL_WAIT_MS):
    for _ in range(rounds):
        try:
            page.mouse.wheel(0, 2600)
            page.wait_for_timeout(wait_ms)
        except Exception:
            pass


def fetch_page(page, url: str):
    page.goto(url, wait_until="domcontentloaded", timeout=PAGE_TIMEOUT)
    page.wait_for_timeout(WAIT_MS)


# =========================
# 文本抽取与参数解析
# =========================
def normalize_group_name(name: str) -> str:
    name = clean_text(name)
    if name in ("发动机", "电动机", "发动机/电动机"):
        return "发动机"
    if name in ("底盘", "转向", "底盘/转向"):
        return "底盘/转向"
    if name in ("车轮", "制动", "车轮/制动"):
        return "车轮/制动"
    if name in ("辅助/操控", "辅助/操控配置", "辅助/操控..."):
        return "辅助/操控配置"
    if name in ("舒适/防盗", "舒适/防盗配置", "舒适/防盗..."):
        return "舒适/防盗配置"
    if name in ("玻璃/后视", "玻璃/后视镜", "玻璃/后视镜..."):
        return "玻璃/后视镜"
    return name


def get_raw_lines_from_page(page):
    js = r"""
    () => {
        const txt = document.body ? (document.body.innerText || "") : "";
        return txt;
    }
    """
    raw_text = page.evaluate(js)
    lines = []
    for line in raw_text.splitlines():
        t = clean_line_py(line)
        if t:
            lines.append(t)
    return raw_text, lines


def clean_line_py(s: str) -> str:
    s = str(s).replace("\u3000", " ").replace("\xa0", " ")
    s = re.sub(r"\s+", " ", s).strip()
    return s


def is_group_line(line: str) -> bool:
    line = normalize_group_name(line)
    return line in GROUP_NAME_SET


def should_skip_line(line: str) -> bool:
    if not line:
        return True

    bad_prefixes = [
        "海口", "搜索", "业务合作", "小程序", "下载App", "发布作品", "登录",
        "返回顶部", "车型对比", "选择品牌", "开始对比", "清空所有车款",
        "懂车百科", "加载中", "精选片段", "*以上参数配置信息仅供参考",
        "隐藏相同参数", "高亮不同参数", "钉在左侧", "询底价", "共1款车型"
    ]
    for p in bad_prefixes:
        if line.startswith(p):
            return True

    if line in {"● 标配", "○ 选装", "无"}:
        return False

    if len(line) > 300:
        return True

    return False


def looks_like_param_name(line: str) -> bool:
    if not line or should_skip_line(line):
        return False
    if is_group_line(line):
        return False

    if len(line) > 40:
        return False

    if re.search(r"[0-9]", line):
        # 纯参数名一般不大量带数字，少数带数字也允许，但这里保守点
        if line in {"4G/5G网络", "110V/220V/230V电源插座"}:
            return True

    bad_exact = {
        "标配", "选装", "无", "前排", "后排", "主驾驶位", "副驾驶位",
        "真皮", "仿皮", "织物", "自动", "手动", "汽油", "纯电动"
    }
    if line in bad_exact:
        return False

    return True


def looks_like_param_value(line: str) -> bool:
    if not line:
        return False
    if is_group_line(line):
        return False
    if should_skip_line(line):
        return False

    if line in {"● 标配", "○ 选装", "无"}:
        return True

    value_hints = [
        "万", "km", "kW", "N·m", "L/100km", "L4", "L", "小时", "马力", "SUV", "MPV",
        "汽油", "纯电动", "插电式", "增程式", "自动", "手动", "真皮", "仿皮", "织物",
        "LED", "4G", "5G", "CarPlay", "CarLife", "HiCar", "BOSE", "Honda",
        "前排", "后排", "主驾驶位", "副驾驶位", "全车", "双区空调", "单区空调",
        "麦弗逊式", "多连杆式", "电动助力", "承载式", "CVT", "无级变速"
    ]
    if any(k in line for k in value_hints):
        return True

    if "●" in line or "○" in line:
        return True

    if re.search(r"\d", line):
        return True

    if "x" in line or "×" in line or "/" in line:
        return True

    return len(line) <= 120


def parse_params_from_lines(lines):
    """
    核心解析：
    - 按分类切组
    - 用“参数名 + 参数值”配对
    """
    rows = []
    current_group = "未分组"

    i = 0
    n = len(lines)

    while i < n:
        line = clean_text(lines[i])

        if not line:
            i += 1
            continue

        norm_group = normalize_group_name(line)
        if norm_group in GROUP_NAME_SET:
            current_group = norm_group
            i += 1
            continue

        if should_skip_line(line):
            i += 1
            continue

        # 常规二元组：参数名 -> 参数值
        if looks_like_param_name(line):
            j = i + 1
            value_parts = []

            while j < n:
                nxt = clean_text(lines[j])
                if not nxt:
                    j += 1
                    continue

                nxt_group = normalize_group_name(nxt)
                if nxt_group in GROUP_NAME_SET:
                    break

                if should_skip_line(nxt):
                    j += 1
                    continue

                # 如果已经收集到值，且遇到新的“参数名”，则停止
                if value_parts and looks_like_param_name(nxt) and not looks_like_param_value(nxt):
                    break

                # 如果还没收集到值，但下一项像参数名且不像值，则说明 line 不是有效参数名
                if not value_parts and looks_like_param_name(nxt) and not looks_like_param_value(nxt):
                    break

                # 收值
                if looks_like_param_value(nxt):
                    value_parts.append(nxt)
                    j += 1
                    continue

                break

            value = " | ".join(value_parts).strip()

            # 过滤掉空值参数名
            if value:
                rows.append({
                    "param_group": current_group,
                    "param_name": line,
                    "param_value": value,
                })
                i = j
                continue

        i += 1

    # 去重
    dedup = []
    seen = set()
    for r in rows:
        key = (r["param_group"], r["param_name"], r["param_value"])
        if key not in seen:
            seen.add(key)
            dedup.append(r)

    return dedup


def extract_params_from_dom(page):
    raw_text, lines = get_raw_lines_from_page(page)
    rows = parse_params_from_lines(lines)
    return {
        "raw_text_preview": raw_text[:5000],
        "line_count": len(lines),
        "row_count": len(rows),
        "rows": rows
    }


def build_wide_record(car_meta, dom_rows):
    rec = {
        "car_id": car_meta["car_id"],
        "car_name": car_meta["car_name"],
        "year": car_meta.get("year"),
        "brand_name": car_meta.get("brand_name"),
        "series_name": car_meta.get("series_name"),
        "tab_text": car_meta.get("tab_text"),
        "param_url": car_meta.get("param_url"),
    }

    for row in dom_rows:
        group_name = clean_text(row.get("param_group"))
        param_name = clean_text(row.get("param_name"))
        param_value = clean_text(row.get("param_value"))
        if not param_name:
            continue

        col_name = f"{group_name}.{param_name}" if group_name else param_name
        rec[col_name] = param_value

    return rec


# =========================
# 浏览器管理
# =========================
def create_browser_context_and_page(playwright_obj, browser_path):
    browser = playwright_obj.chromium.launch(
        headless=HEADLESS,
        executable_path=browser_path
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
    return browser, context, page


# =========================
# 主程序
# =========================
def main():
    ensure_dir(OUTPUT_DIR)
    ensure_dir(HTML_DIR)
    ensure_dir(RAW_JSON_DIR)
    ensure_dir(LONG_DIR)
    ensure_dir(WIDE_DIR)
    ensure_dir(LOG_DIR)
    ensure_dir(IMG_DIR)

    ts = now_str()

    car_list_file = find_latest_car_list_file()
    car_list_data = load_json(car_list_file)
    cars = extract_cars_from_car_list(car_list_data)

    if MAX_CARS and MAX_CARS > 0:
        cars = cars[:MAX_CARS]

    print(f"[INFO] 使用 car_list 文件: {car_list_file}")
    print(f"[INFO] 共获取车型数: {len(cars)}")

    save_json(os.path.join(LOG_DIR, f"{ts}_cars.json"), cars)

    browser_path = find_browser_path()
    print(f"[INFO] 浏览器: {browser_path}")

    all_long_rows = []
    wide_records = []
    page_logs = []

    with sync_playwright() as p:
        browser, context, page = create_browser_context_and_page(p, browser_path)

        try:
            for idx, car in enumerate(cars, start=1):
                car_id = car["car_id"]
                car_name = car["car_name"] or f"car_{car_id}"
                url = car["param_url"]

                print(f"\n[INFO] ===== {idx}/{len(cars)} 抓取 {car_id} {car_name} =====")
                print(f"[INFO] URL: {url}")

                try:
                    # 浏览器如果挂了，就重建
                    if page.is_closed():
                        try:
                            browser.close()
                        except Exception:
                            pass
                        browser, context, page = create_browser_context_and_page(p, browser_path)

                    fetch_page(page, url)
                    close_possible_popups(page)

                    print("[INFO] 点击 参数配置 ...")
                    open_param_section(page)
                    page.wait_for_timeout(1500)

                    print("[INFO] 点击 查看完整参数配置 ...")
                    open_full_specs(page)
                    page.wait_for_timeout(2000)

                    print("[INFO] 页面滚动，触发完整内容加载 ...")
                    scroll_page(page, rounds=SCROLL_ROUNDS, wait_ms=SCROLL_WAIT_MS)

                    for cidx, aliases in enumerate(CATEGORY_ALIASES, start=1):
                        name = aliases[0]
                        print(f"[INFO] 触发分类 {cidx}/{len(CATEGORY_ALIASES)}: {name}")
                        click_aliases_anywhere(page, aliases)
                        page.wait_for_timeout(700)

                    page.evaluate("window.scrollTo(0, 0)")
                    page.wait_for_timeout(800)

                    html = page.content()
                    html_path = os.path.join(
                        HTML_DIR,
                        f"{ts}_{safe_filename(car_id + '_' + car_name)}.html"
                    )
                    save_text(html_path, html)

                    img_path = ""
                    if SAVE_SCREENSHOT:
                        try:
                            img_path = os.path.join(
                                IMG_DIR,
                                f"{ts}_{safe_filename(car_id + '_' + car_name)}.png"
                            )
                            page.screenshot(path=img_path, full_page=True)
                        except Exception as e:
                            print(f"[WARN] 截图失败: {car_id} -> {e}")
                            img_path = ""

                    dom_result = extract_params_from_dom(page)
                    dom_rows = dom_result.get("rows", [])
                    line_count = dom_result.get("line_count", 0)
                    row_count = dom_result.get("row_count", 0)

                    raw_json_path = os.path.join(
                        RAW_JSON_DIR,
                        f"{ts}_{safe_filename(car_id + '_' + car_name)}.json"
                    )
                    save_json(raw_json_path, dom_result)

                    if not dom_rows:
                        print(f"[WARN] {car_id} 未抽到参数")
                        page_logs.append({
                            "car_id": car_id,
                            "car_name": car_name,
                            "url": url,
                            "ok": False,
                            "reason": "no_dom_rows",
                            "line_count": line_count,
                            "row_count": row_count,
                            "html_path": html_path,
                            "json_path": raw_json_path,
                            "img_path": img_path,
                        })
                        continue

                    for row in dom_rows:
                        all_long_rows.append({
                            "car_id": car_id,
                            "car_name": car_name,
                            "year": car.get("year"),
                            "brand_name": car.get("brand_name"),
                            "series_name": car.get("series_name"),
                            "tab_text": car.get("tab_text"),
                            "param_url": url,
                            "param_group": clean_text(row.get("param_group")),
                            "param_name": clean_text(row.get("param_name")),
                            "param_value": clean_text(row.get("param_value")),
                        })

                    wide_record = build_wide_record(car, dom_rows)
                    wide_records.append(wide_record)

                    page_logs.append({
                        "car_id": car_id,
                        "car_name": car_name,
                        "url": url,
                        "ok": True,
                        "line_count": line_count,
                        "row_count": row_count,
                        "html_path": html_path,
                        "json_path": raw_json_path,
                        "img_path": img_path,
                    })

                    print(f"[INFO] 成功：文本行数 {line_count} | 参数行数 {row_count}")

                except Exception as e:
                    print(f"[WARN] 抓取失败: {car_id} -> {e}")
                    page_logs.append({
                        "car_id": car_id,
                        "car_name": car_name,
                        "url": url,
                        "ok": False,
                        "reason": str(e),
                        "traceback": traceback.format_exc()[:3000]
                    })

                    # 如果浏览器/页面挂了，下一轮前自动重建
                    if is_browser_closed_error(e):
                        try:
                            browser.close()
                        except Exception:
                            pass
                        browser, context, page = create_browser_context_and_page(p, browser_path)

        finally:
            try:
                browser.close()
            except Exception:
                pass

    df_logs = pd.DataFrame(page_logs)
    log_csv = os.path.join(LOG_DIR, f"{ts}_page_logs.csv")
    df_logs.to_csv(log_csv, index=False, encoding="utf-8-sig")
    print(f"\n[INFO] 页面日志已保存: {log_csv}")

    if all_long_rows:
        df_long = pd.DataFrame(all_long_rows)
        long_csv = os.path.join(LONG_DIR, f"{ts}_all_params_long.csv")
        df_long.to_csv(long_csv, index=False, encoding="utf-8-sig")
        print(f"[INFO] 长表已保存: {long_csv}")

        try:
            long_xlsx = os.path.join(LONG_DIR, f"{ts}_all_params_long.xlsx")
            df_long.to_excel(long_xlsx, index=False)
            print(f"[INFO] 长表 Excel 已保存: {long_xlsx}")
        except Exception as e:
            print(f"[WARN] 长表 Excel 未保存: {e}")
    else:
        print("[WARN] 没有生成长表")

    if wide_records:
        df_wide = pd.DataFrame(wide_records)

        front_cols = [
            "car_id", "car_name", "year", "brand_name",
            "series_name", "tab_text", "param_url"
        ]
        front_cols = [c for c in front_cols if c in df_wide.columns]
        other_cols = [c for c in df_wide.columns if c not in front_cols]
        df_wide = df_wide[front_cols + other_cols]

        wide_csv = os.path.join(WIDE_DIR, f"{ts}_all_params_wide.csv")
        df_wide.to_csv(wide_csv, index=False, encoding="utf-8-sig")
        print(f"[INFO] 宽表已保存: {wide_csv}")

        try:
            wide_xlsx = os.path.join(WIDE_DIR, f"{ts}_all_params_wide.xlsx")
            df_wide.to_excel(wide_xlsx, index=False)
            print(f"[INFO] 宽表 Excel 已保存: {wide_xlsx}")
        except Exception as e:
            print(f"[WARN] 宽表 Excel 未保存: {e}")
    else:
        print("[WARN] 没有生成宽表")

    print("\n[INFO] 全部完成")


if __name__ == "__main__":
    main()