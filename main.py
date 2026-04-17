# main.py

import os
from playwright.sync_api import sync_playwright
from config import TARGET_URL, HEADLESS, WAIT_MS, SCROLL_COUNT, SCROLL_WAIT_MS, PAGE_TIMEOUT, SAVE_HTML, SAVE_JSON
from utils import ensure_dir, now_str, clean_filename, save_text, save_json


# 关键修复：使用当前脚本所在目录作为基准目录
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

OUTPUT_DIR = os.path.join(BASE_DIR, "output")
OUTPUT_HTML_DIR = os.path.join(OUTPUT_DIR, "html")
OUTPUT_JSON_DIR = os.path.join(OUTPUT_DIR, "json")
OUTPUT_LOG_DIR = os.path.join(OUTPUT_DIR, "logs")


def setup_dirs():
    ensure_dir(OUTPUT_DIR)
    ensure_dir(OUTPUT_HTML_DIR)
    ensure_dir(OUTPUT_JSON_DIR)
    ensure_dir(OUTPUT_LOG_DIR)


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

    raise FileNotFoundError("没有找到 Edge 或 Chrome 浏览器，请检查安装路径。")


def save_response_json(response, ts: str, index: int):
    try:
        data = response.json()
        url_tail = response.url.split("?")[0].split("/")[-1] or "api"
        short_name = clean_filename(url_tail)
        file_name = f"{ts}_{index:03d}_{short_name}.json"
        file_path = os.path.join(OUTPUT_JSON_DIR, file_name)
        save_json(file_path, data)
        return file_path
    except Exception as e:
        print(f"[WARN] JSON内容保存失败: {response.url} -> {e}")
        return None


def crawl_dongchedi():
    setup_dirs()
    ts = now_str()

    browser_path = find_browser_path()
    print(f"[INFO] 使用浏览器: {browser_path}")
    print(f"[INFO] 目标页面: {TARGET_URL}")
    print(f"[INFO] 输出目录: {OUTPUT_DIR}")

    json_api_list = []
    seen_urls = set()
    json_count = 0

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
            viewport={"width": 1440, "height": 900},
            locale="zh-CN",
        )

        page = context.new_page()

        def handle_response(response):
            nonlocal json_count

            try:
                url = response.url
                content_type = response.headers.get("content-type", "")
                status = response.status

                if "application/json" in content_type.lower():
                    if url not in seen_urls:
                        seen_urls.add(url)
                        json_count += 1

                        print(f"[JSON {json_count}] {status} - {url}")

                        item = {
                            "index": json_count,
                            "url": url,
                            "status": status,
                            "content_type": content_type,
                        }

                        if SAVE_JSON:
                            saved_path = save_response_json(response, ts, json_count)
                            item["saved_file"] = saved_path

                        json_api_list.append(item)

            except Exception as e:
                print(f"[ERROR] 处理响应失败: {e}")

        page.on("response", handle_response)

        try:
            page.goto(TARGET_URL, wait_until="domcontentloaded", timeout=PAGE_TIMEOUT)
            page.wait_for_timeout(WAIT_MS)

            print("[INFO] 页面已打开，开始滚动触发懒加载...")
            for i in range(SCROLL_COUNT):
                page.mouse.wheel(0, 3000)
                page.wait_for_timeout(SCROLL_WAIT_MS)
                print(f"[INFO] 已滚动 {i + 1}/{SCROLL_COUNT}")

            page.wait_for_timeout(3000)

            if SAVE_HTML:
                html = page.content()
                html_file = os.path.join(OUTPUT_HTML_DIR, f"{ts}_dongchedi_page.html")
                save_text(html_file, html)
                print(f"[INFO] HTML 已保存: {html_file}")

            api_log_file = os.path.join(OUTPUT_LOG_DIR, f"{ts}_json_api_list.json")
            save_json(api_log_file, json_api_list)
            print(f"[INFO] JSON接口列表已保存: {api_log_file}")

            print(f"[INFO] 共捕获 JSON 接口 {len(json_api_list)} 个")

        finally:
            browser.close()

    print("[INFO] 采集完成")


if __name__ == "__main__":
    crawl_dongchedi()