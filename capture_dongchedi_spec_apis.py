# -*- coding: utf-8 -*-
"""
capture_dongchedi_spec_apis.py

用途：
1. 进入懂车帝单车参数页
2. 自动点击“参数配置 / 查看完整参数配置 / 各参数分类”
3. 捕获页面中所有 motor 相关 JSON 接口
4. 保存原始 JSON
5. 对接口做 accepted / rejected 分类，并记录原因
6. 生成接口索引，方便后续确定“真正的参数接口”

说明：
- 这是“抓真实参数接口”的排查脚本，不是全量批量脚本
- 先用单个 car_id 跑，确认真实接口长什么样
- 确认后，再把真实接口规则移植到批量脚本里
"""

import os
import re
import json
import time
import hashlib
import pandas as pd
from urllib.parse import urlparse
from playwright.sync_api import sync_playwright


# =========================
# 配置
# =========================
# 先用单个车型测试，找到真实参数接口
CAR_ID = "50578"
TARGET_URL = f"https://www.dongchedi.com/auto/params-carIds-{CAR_ID}"

HEADLESS = False
PAGE_TIMEOUT = 60000
WAIT_MS = 4000
SCROLL_WAIT_MS = 1200
SCROLL_ROUNDS = 8

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUTPUT_DIR = os.path.join(BASE_DIR, "dongchedi_api_capture")
RAW_JSON_DIR = os.path.join(OUTPUT_DIR, "raw_json")
HTML_DIR = os.path.join(OUTPUT_DIR, "html")
IMG_DIR = os.path.join(OUTPUT_DIR, "img")
LOG_DIR = os.path.join(OUTPUT_DIR, "logs")

CATEGORY_ALIASES = [
    ["基本信息"],
    ["车身"],
    ["发动机"],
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
]

GOOD_HINTS = [
    "基本信息", "车身", "发动机", "变速箱", "底盘", "转向",
    "车轮", "制动", "主动安全", "被动安全", "辅助", "操控",
    "外部配置", "内部配置", "舒适", "防盗", "座椅配置",
    "智能互联", "影音娱乐", "灯光配置", "玻璃", "后视镜",
    "空调", "冰箱", "厂商", "级别", "能源类型", "上市时间",
    "最大功率", "最大扭矩", "长×宽×高", "轴距", "前悬架", "后悬架",
    "官方百公里加速时间", "WLTC", "CLTC", "整备质量", "驱动方式",
    "车身结构", "电动机", "排量", "进气形式", "气缸", "变速箱类型"
]

BAD_HINTS = [
    "评论", "直播", "参配综述", "懂车帝实测", "热门榜",
    "同级对比", "视频", "作者", "播放", "点赞", "关注",
    "sells_rank_month", "score_type", "filters", "manufacturer",
    "new_energy_type", "rank_data_type", "tab_list", "榜单", "热销榜", "销量榜",
    "筛选", "条件", "推荐", "排行"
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
    s = str(s).replace("\u3000", " ")
    s = s.replace("\xa0", " ")
    s = re.sub(r"\s+", " ", s).strip()
    return s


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


def url_to_safe_name(url: str):
    md5 = hashlib.md5(url.encode("utf-8")).hexdigest()[:12]
    tail = url.split("?")[0].split("/")[-1] or "api"
    tail = re.sub(r"[^\w\-]+", "_", tail)
    return f"{tail}_{md5}"


def url_path(url: str):
    try:
        return urlparse(url).path
    except Exception:
        return ""


def is_motor_json_response(response):
    try:
        url = response.url
        headers = response.headers or {}
        ctype = headers.get("content-type", "").lower()

        if "/motor/" not in url.lower():
            return False, "非motor接口"

        if "application/json" not in ctype and "text/json" not in ctype and "json" not in ctype:
            return False, "非json响应"

        if response.status != 200:
            return False, f"状态码{response.status}"

        return True, ""
    except Exception as e:
        return False, f"判断失败:{e}"


def analyze_json_candidate(data, url: str):
    """
    对 JSON 做 accepted/rejected 分类
    """
    text = json.dumps(data, ensure_ascii=False)
    text_clean = clean_text(text)
    url_l = url.lower()

    score = 0
    matched_good = []
    matched_bad = []
    reasons = []

    # URL 加分
    allow_keywords = ["param", "params", "spec", "config", "compare", "car_param", "car_config"]
    for k in allow_keywords:
        if k in url_l:
            score += 3
            matched_good.append(f"url:{k}")

    # URL 扣分
    deny_keywords = [
        "rank", "filter", "search", "recommend", "score", "month",
        "sells", "sell", "hot", "brand", "series_all", "condition",
        "tab_list", "option", "options", "list_by"
    ]
    for k in deny_keywords:
        if k in url_l:
            score -= 4
            matched_bad.append(f"url:{k}")

    # 内容加分
    for g in GOOD_HINTS:
        if g in text_clean:
            score += 4
            matched_good.append(g)

    # 内容扣分
    for b in BAD_HINTS:
        if b in text_clean:
            score -= 3
            matched_bad.append(b)

    # 结构判断
    if isinstance(data, dict):
        if "data" in data:
            score += 1
            reasons.append("包含data字段")

        if any(k in data for k in ["tab_list", "filters", "price", "manufacturer", "score_type"]):
            score -= 8
            reasons.append("更像榜单/筛选接口")

    accepted = False
    rejected_reason = ""

    # 接受规则：得分足够高，且不像榜单/筛选
    if score >= 8 and not any(x in matched_bad for x in ["tab_list", "filters", "manufacturer", "score_type", "rank_data_type"]):
        accepted = True
    else:
        accepted = False
        rejected_reason = "疑似非单车参数接口"

    return {
        "accepted": accepted,
        "score": score,
        "matched_good": " | ".join(matched_good[:30]),
        "matched_bad": " | ".join(matched_bad[:30]),
        "rejected_reason": rejected_reason,
        "preview": text_clean[:800]
    }


def flatten_param_json(data, source_url: str):
    """
    这里只做“尽量通用”的展开，核心目的还是辅助判断接口是否正确。
    真正批量跑时可再定制。
    """
    rows = []

    def add_row(group_name, param_name, param_value, source_path):
        group_name = clean_text(group_name)
        param_name = clean_text(param_name)
        param_value = clean_text(param_value)

        if not param_name:
            return

        rows.append({
            "param_group": group_name,
            "param_name": param_name,
            "param_value": param_value,
            "source_path": source_path,
            "source_url": source_url,
        })

    def walk(obj, path="$", current_group=""):
        if isinstance(obj, dict):
            # 分组模式
            if ("name" in obj or "title" in obj) and ("items" in obj or "list" in obj):
                group_name = clean_text(obj.get("name") or obj.get("title") or current_group)
                items = obj.get("items") if "items" in obj else obj.get("list")
                if isinstance(items, list):
                    for i, item in enumerate(items):
                        walk(item, f"{path}.items[{i}]", group_name)

            # 参数模式1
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

            # 参数模式2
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

    # 去重
    dedup = {}
    for r in rows:
        key = (r["param_group"], r["param_name"], r["param_value"])
        dedup[key] = r

    return list(dedup.values())


# =========================
# 页面点击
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
    popup_texts = ["知道了", "我知道了", "关闭", "暂不", "以后再说"]
    for _ in range(2):
        try_click_by_text(page, popup_texts, timeout=1000)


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
    """
    不假设 DOM 结构，只要页面里可见就尝试点，目的是触发真实接口。
    """
    for alias in aliases:
        try:
            locator = page.get_by_text(alias, exact=False)
            if locator.count() > 0:
                locator.first.click(timeout=3000)
                page.wait_for_timeout(1500)
                print(f"[INFO] 已点击分类/区域: {alias}")
                return True
        except Exception:
            pass

    js = r"""
    (aliases) => {
        function cleanText(s) {
            return String(s || "").replace(/\s+/g, " ").trim();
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
            const txt = cleanText(el.innerText);
            if (!txt) continue;

            let score = 0;
            for (const a of aliases) {
                const aa = cleanText(a);
                if (!aa) continue;
                if (txt === aa) score += 20;
                if (txt.includes(aa)) score += 12;
                if (aa.includes(txt) && txt.length >= 2) score += 8;
            }

            if (score > bestScore) {
                best = el;
                bestScore = score;
            }
        }

        if (!best) return {ok: false};
        best.scrollIntoView({block: "center"});
        best.click();
        return {ok: true, text: cleanText(best.innerText), score: bestScore};
    }
    """
    try:
        result = page.evaluate(js, aliases)
        if result.get("ok"):
            page.wait_for_timeout(1500)
            print(f"[INFO] JS 点击成功: {result.get('text')}")
            return True
    except Exception:
        pass

    return False


def scroll_page(page, rounds=SCROLL_ROUNDS, wait_ms=SCROLL_WAIT_MS):
    for _ in range(rounds):
        try:
            page.mouse.wheel(0, 2800)
            page.wait_for_timeout(wait_ms)
        except Exception:
            pass


# =========================
# 主程序
# =========================
def main():
    ensure_dir(OUTPUT_DIR)
    ensure_dir(RAW_JSON_DIR)
    ensure_dir(HTML_DIR)
    ensure_dir(IMG_DIR)
    ensure_dir(LOG_DIR)

    ts = now_str()
    browser_path = find_browser_path()

    print(f"[INFO] 浏览器: {browser_path}")
    print(f"[INFO] 页面: {TARGET_URL}")

    captured = []
    seen_urls = set()

    with sync_playwright() as p:
        browser = p.chromium.launch(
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

        def handle_response(response):
            try:
                ok, reason = is_motor_json_response(response)
                if not ok:
                    return

                url = response.url
                if url in seen_urls:
                    return

                seen_urls.add(url)

                try:
                    data = response.json()
                except Exception:
                    return

                analysis = analyze_json_candidate(data, url)

                safe_name = url_to_safe_name(url)
                file_path = os.path.join(RAW_JSON_DIR, f"{ts}_{safe_name}.json")
                save_json(file_path, data)

                param_rows = []
                param_count = 0
                if analysis["accepted"]:
                    try:
                        param_rows = flatten_param_json(data, url)
                        param_count = len(param_rows)
                    except Exception:
                        param_rows = []
                        param_count = 0

                item = {
                    "url": url,
                    "path": url_path(url),
                    "status": response.status,
                    "score": analysis["score"],
                    "accepted": analysis["accepted"],
                    "rejected_reason": analysis["rejected_reason"],
                    "param_row_count": param_count,
                    "matched_good": analysis["matched_good"],
                    "matched_bad": analysis["matched_bad"],
                    "saved_file": file_path,
                    "preview": analysis["preview"],
                }
                captured.append(item)

                tag = "ACCEPT" if analysis["accepted"] else "REJECT"
                print(f"[JSON] {tag:<6} score={analysis['score']:>3} rows={param_count:>4}  {url}")

            except Exception:
                pass

        page.on("response", handle_response)

        try:
            page.goto(TARGET_URL, wait_until="domcontentloaded", timeout=PAGE_TIMEOUT)
            page.wait_for_timeout(WAIT_MS)

            close_possible_popups(page)

            print("[INFO] 点击 参数配置 ...")
            open_param_section(page)
            page.wait_for_timeout(2000)

            print("[INFO] 点击 查看完整参数配置 ...")
            open_full_specs(page)
            page.wait_for_timeout(3000)

            print("[INFO] 页面滚动，触发更多接口 ...")
            scroll_page(page, rounds=SCROLL_ROUNDS, wait_ms=SCROLL_WAIT_MS)

            # 保存页面
            html_path = os.path.join(HTML_DIR, f"{ts}_full_specs_page.html")
            save_text(html_path, page.content())
            print(f"[INFO] HTML 已保存: {html_path}")

            img_path = os.path.join(IMG_DIR, f"{ts}_full_specs_page.png")
            page.screenshot(path=img_path, full_page=True)
            print(f"[INFO] 截图已保存: {img_path}")

            # 逐个点击分类，专门为了触发参数接口
            for idx, aliases in enumerate(CATEGORY_ALIASES, start=1):
                name = aliases[0]
                print(f"\n[INFO] ===== 触发分类 {idx}/{len(CATEGORY_ALIASES)}: {name} =====")
                clicked = click_aliases_anywhere(page, aliases)
                if not clicked:
                    print(f"[WARN] 未点击到: {name}")
                    continue

                # 给接口一点返回时间
                page.wait_for_timeout(1800)

            # 尾包等待
            page.wait_for_timeout(2500)

        finally:
            browser.close()

    if not captured:
        print("[WARN] 没有捕获到 JSON 接口")
        return

    df = pd.DataFrame(captured).sort_values(
        by=["accepted", "param_row_count", "score", "url"],
        ascending=[False, False, False, True]
    )

    csv_path = os.path.join(LOG_DIR, f"{ts}_api_index.csv")
    json_path = os.path.join(LOG_DIR, f"{ts}_api_index.json")
    df.to_csv(csv_path, index=False, encoding="utf-8-sig")
    save_json(json_path, captured)

    print(f"\n[INFO] 接口索引 CSV 已保存: {csv_path}")
    print(f"[INFO] 接口索引 JSON 已保存: {json_path}")

    # accepted 单独导出
    df_candidate = df[df["accepted"] == True].copy()
    candidate_csv = os.path.join(LOG_DIR, f"{ts}_accepted_api_index.csv")
    df_candidate.to_csv(candidate_csv, index=False, encoding="utf-8-sig")
    print(f"[INFO] accepted 接口 CSV 已保存: {candidate_csv}")

    # 如果有 accepted，再把所有参数长表导出来
    all_param_rows = []
    for _, row in df_candidate.iterrows():
        try:
            with open(row["saved_file"], "r", encoding="utf-8") as f:
                data = json.load(f)
            rows = flatten_param_json(data, row["url"])
            for r in rows:
                r["api_url"] = row["url"]
                r["api_score"] = row["score"]
            all_param_rows.extend(rows)
        except Exception:
            pass

    if all_param_rows:
        df_params = pd.DataFrame(all_param_rows)
        params_csv = os.path.join(LOG_DIR, f"{ts}_accepted_params_long.csv")
        df_params.to_csv(params_csv, index=False, encoding="utf-8-sig")
        print(f"[INFO] accepted 参数长表 CSV 已保存: {params_csv}")
    else:
        print("[WARN] 目前没有导出到 accepted 参数长表，说明还没抓到真正参数接口")

    print("\n[INFO] Top 20 接口：")
    try:
        print(df.head(20).to_string(index=False))
    except Exception:
        pass


if __name__ == "__main__":
    main()