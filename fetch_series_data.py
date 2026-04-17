# fetch_series_data.py

import os
import json
import re
import requests
import pandas as pd

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
RESULT_DIR = os.path.join(BASE_DIR, "result")
RAW_DIR = os.path.join(BASE_DIR, "raw_api")


def ensure_dir(path: str):
    if not os.path.exists(path):
        os.makedirs(path, exist_ok=True)


def save_json(filepath: str, data):
    with open(filepath, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def load_json(filepath: str):
    with open(filepath, "r", encoding="utf-8") as f:
        return json.load(f)


def extract_series_id(url: str) -> str:
    m = re.search(r"/series/(\d+)", url)
    if not m:
        raise ValueError("无法从链接中提取 series_id")
    return m.group(1)


def parse_year_from_name(name: str):
    if not name:
        return None
    m = re.search(r"(\d{4})款", name)
    return m.group(1) if m else None


def parse_energy_from_name(name: str):
    if not name:
        return None

    keywords = [
        "汽油", "柴油", "油电混合", "插电混动", "插电式混合动力",
        "纯电动", "增程式", "氢燃料", "混动"
    ]
    for kw in keywords:
        if kw in name:
            return kw
    return None


def deep_collect_id_fields(obj, prefix=""):
    """
    递归收集所有可能的 id 字段
    """
    result = {}

    if isinstance(obj, dict):
        for k, v in obj.items():
            new_prefix = f"{prefix}.{k}" if prefix else k
            if "id" in k.lower() and not isinstance(v, (dict, list)):
                result[new_prefix] = v
            if isinstance(v, (dict, list)):
                result.update(deep_collect_id_fields(v, new_prefix))

    elif isinstance(obj, list):
        for i, item in enumerate(obj):
            new_prefix = f"{prefix}[{i}]"
            result.update(deep_collect_id_fields(item, new_prefix))

    return result


def find_possible_car_id(item, info):
    """
    尝试从 item/info 中找最像 car_id 的字段
    """
    merged = {"item": item, "info": info}
    id_fields = deep_collect_id_fields(merged)

    # 优先级从高到低
    priority_keywords = [
        "car_id",
        "series_car_id",
        "spec_id",
        "id",
    ]

    for p in priority_keywords:
        for k, v in id_fields.items():
            if p in k.lower():
                return v, id_fields

    return None, id_fields


def normalize_car_records_from_tabs(car_list_data):
    """
    从 data.tab_list -> data -> info 提取车型记录
    """
    tab_list = car_list_data.get("data", {}).get("tab_list", [])
    records = []

    for tab in tab_list:
        tab_key = tab.get("tab_key")
        tab_text = tab.get("tab_text")
        data_list = tab.get("data", [])

        if not isinstance(data_list, list):
            continue

        for idx, item in enumerate(data_list):
            info = item.get("info", {}) if isinstance(item, dict) else {}
            name = info.get("name")

            car_id, all_id_fields = find_possible_car_id(item, info)

            record = {
                "tab_key": tab_key,
                "tab_text": tab_text,
                "item_index": idx,
                "item_type": item.get("type") if isinstance(item, dict) else None,

                "car_id": car_id,
                "name": name,
                "year": parse_year_from_name(name),
                "energy_type": parse_energy_from_name(name),

                "hot_car_tag": info.get("hot_car_tag"),
                "new_car_tag": info.get("new_car_tag"),
                "owner_price_num": info.get("owner_price_num"),
                "app_new_version_style": info.get("app_new_version_style"),
                "picture_count": info.get("picture_count"),
                "config_enable": info.get("config_enable"),
                "car_page_enable": info.get("car_page_enable"),

                # 保留原始字段，后面继续分析很有用
                "all_id_fields": json.dumps(all_id_fields, ensure_ascii=False),
                "raw_item": json.dumps(item, ensure_ascii=False),
                "raw_info": json.dumps(info, ensure_ascii=False),
            }

            # 顺手把 info 里一层的标量字段也展开出来，方便你看
            if isinstance(info, dict):
                for k, v in info.items():
                    if not isinstance(v, (dict, list)):
                        col = f"info_{k}"
                        if col not in record:
                            record[col] = v

            records.append(record)

    return records


def fetch_dealer_price(series_url: str, city_name: str, car_ids):
    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/122.0.0.0 Safari/537.36"
        ),
        "Referer": series_url,
        "Accept": "application/json, text/plain, */*",
    }

    session = requests.Session()
    session.headers.update(headers)

    dealer_price_url = (
        "https://www.dongchedi.com/motor/pc/car/series/car_dealer_price"
        f"?aid=1839&app_name=auto_web_pc&car_ids={','.join(map(str, car_ids))}&city_name={city_name}"
    )

    print(f"[INFO] 请求 dealer_price: {dealer_price_url}")
    resp = session.get(dealer_price_url, timeout=30)
    resp.raise_for_status()
    data = resp.json()

    save_json(os.path.join(RAW_DIR, "dealer_price_raw.json"), data)
    return data


def deep_find_dicts_with_price(obj, found=None):
    if found is None:
        found = []

    if isinstance(obj, dict):
        keys = set(obj.keys())
        price_keys = {"dealer_price", "price", "min_price", "max_price"}
        if keys & price_keys:
            found.append(obj)

        for v in obj.values():
            deep_find_dicts_with_price(v, found)

    elif isinstance(obj, list):
        for item in obj:
            deep_find_dicts_with_price(item, found)

    return found


def normalize_price_records(price_data):
    records = deep_find_dicts_with_price(price_data, found=[])
    out = []

    for item in records:
        car_id = item.get("car_id") or item.get("id")
        if car_id is None:
            continue

        out.append({
            "car_id": car_id,
            "dealer_price": item.get("dealer_price") or item.get("price"),
            "min_price": item.get("min_price"),
            "max_price": item.get("max_price"),
            "raw_json": json.dumps(item, ensure_ascii=False),
        })

    dedup = {}
    for r in out:
        dedup[str(r["car_id"])] = r

    return list(dedup.values())


def main():
    ensure_dir(RESULT_DIR)
    ensure_dir(RAW_DIR)

    series_url = "https://www.dongchedi.com/auto/series/280"
    city_name = "海口"
    series_id = extract_series_id(series_url)

    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/122.0.0.0 Safari/537.36"
        ),
        "Referer": series_url,
        "Accept": "application/json, text/plain, */*",
    }

    session = requests.Session()
    session.headers.update(headers)

    # 1) 请求 car_list
    car_list_url = (
        "https://www.dongchedi.com/motor/pc/car/series/car_list"
        f"?aid=1839&app_name=auto_web_pc&series_id={series_id}&city_name={city_name}"
    )

    print(f"[INFO] 请求 car_list: {car_list_url}")
    resp1 = session.get(car_list_url, timeout=30)
    resp1.raise_for_status()
    car_list_data = resp1.json()
    save_json(os.path.join(RAW_DIR, "car_list_raw.json"), car_list_data)

    # 2) 提取车型记录
    car_records = normalize_car_records_from_tabs(car_list_data)
    if not car_records:
        print("[WARN] 没提取到车型记录")
        return

    df_cars = pd.DataFrame(car_records)
    car_csv = os.path.join(RESULT_DIR, "dongchedi_car_list_full.csv")
    df_cars.to_csv(car_csv, index=False, encoding="utf-8-sig")
    print(f"[INFO] 车型完整列表已保存: {car_csv}")
    print(f"[INFO] 提取到车型记录: {len(df_cars)} 条")

    # 3) 提取简版
    simple_cols = [
        "tab_key", "tab_text", "item_index", "item_type",
        "car_id", "name", "year", "energy_type",
        "hot_car_tag", "new_car_tag", "owner_price_num",
        "picture_count", "config_enable", "car_page_enable"
    ]
    existing_simple_cols = [c for c in simple_cols if c in df_cars.columns]
    df_simple = df_cars[existing_simple_cols].copy()

    simple_csv = os.path.join(RESULT_DIR, "dongchedi_car_list_simple.csv")
    df_simple.to_csv(simple_csv, index=False, encoding="utf-8-sig")
    print(f"[INFO] 车型简表已保存: {simple_csv}")

    # 4) 尝试继续请求 dealer_price
    valid_car_ids = []
    for x in df_cars["car_id"].tolist():
        if x is None:
            continue
        sx = str(x).strip()
        if sx and sx.lower() != "none":
            valid_car_ids.append(sx)

    valid_car_ids = list(dict.fromkeys(valid_car_ids))

    if not valid_car_ids:
        print("[WARN] 当前 car_list 结构里没有直接提取到 car_id，先停止在车型列表这一步。")
        print("[INFO] 你现在已经能拿到车型名、在售/停售、年款、能源类型等信息。")
        return

    price_data = fetch_dealer_price(series_url, city_name, valid_car_ids)
    price_records = normalize_price_records(price_data)

    if price_records:
        df_price = pd.DataFrame(price_records)
        price_csv = os.path.join(RESULT_DIR, "dongchedi_dealer_price.csv")
        df_price.to_csv(price_csv, index=False, encoding="utf-8-sig")
        print(f"[INFO] 价格表已保存: {price_csv}")

        price_map = {str(x["car_id"]): x for x in price_records}
        merged = []

        for _, row in df_simple.iterrows():
            cid = row.get("car_id")
            p = price_map.get(str(cid), {}) if cid is not None else {}
            merged.append({
                "car_id": cid,
                "name": row.get("name"),
                "year": row.get("year"),
                "energy_type": row.get("energy_type"),
                "tab_text": row.get("tab_text"),
                "dealer_price": p.get("dealer_price"),
                "min_price": p.get("min_price"),
                "max_price": p.get("max_price"),
            })

        df_merged = pd.DataFrame(merged)
        merged_csv = os.path.join(RESULT_DIR, "dongchedi_models_merged.csv")
        df_merged.to_csv(merged_csv, index=False, encoding="utf-8-sig")
        print(f"[INFO] 合并结果已保存: {merged_csv}")
    else:
        print("[WARN] dealer_price 已请求，但没有成功提取到价格记录。")


if __name__ == "__main__":
    main()