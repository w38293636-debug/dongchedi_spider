# -*- coding: utf-8 -*-
"""
clean_dongchedi_all_models.py
v5 修正版

修复点：
1. 品牌名保留 v4 的正确逻辑（允许数字品牌）
2. car_url 一律强制改成网页参数页：https://www.dongchedi.com/auto/params-carIds-{car_id}
3. 新增 mobile_entity_url，保存原始 sslocal/webview 中解出的真实链接
4. cover_url 优先使用图片长表中的完整 http/https 图片链接
5. 保留调试输出
"""

import os
import re
import json
import time
import urllib.parse
import pandas as pd


# =========================
# 输入文件
# =========================
MODELS_CSV = r"E:\python-study\dongchedi_spider\dongchedi_all_models_output_v2\logs\20260319_225348_all_models_master.csv"
IMAGES_CSV = r"E:\python-study\dongchedi_spider\dongchedi_all_models_output_v2\logs\20260319_225348_all_model_images_long.csv"


# =========================
# 输出目录
# =========================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUTPUT_DIR = os.path.join(BASE_DIR, "dongchedi_clean_output_v5")
LOG_DIR = os.path.join(OUTPUT_DIR, "logs")
DATA_DIR = os.path.join(OUTPUT_DIR, "data")
DEBUG_DIR = os.path.join(OUTPUT_DIR, "debug")


def ensure_dir(path: str):
    if not os.path.exists(path):
        os.makedirs(path, exist_ok=True)


def now_str():
    return time.strftime("%Y%m%d_%H%M%S")


def clean_text(x):
    if pd.isna(x):
        return ""
    s = str(x)
    s = s.replace("\u3000", " ").replace("\xa0", " ")
    s = re.sub(r"\s+", " ", s).strip()
    return s


def normalize_url(url):
    url = clean_text(url)
    if not url:
        return ""

    if url.startswith("//"):
        return "https:" + url

    if url.startswith("http://") or url.startswith("https://"):
        return url

    if url.startswith("/auto/"):
        return "https://www.dongchedi.com" + url

    return url


def is_full_http_url(url: str):
    url = clean_text(url)
    return url.startswith("http://") or url.startswith("https://")


def safe_to_int(x):
    try:
        if pd.isna(x):
            return None
        s = str(x).strip()
        if not s:
            return None
        return int(float(s))
    except Exception:
        return None


def safe_excel_text(x):
    if pd.isna(x):
        return ""
    s = str(x)
    if len(s) > 32767:
        return s[:32767]
    return s


def save_csv_and_excel(df, csv_path, xlsx_path=None):
    df.to_csv(csv_path, index=False, encoding="utf-8-sig")
    print(f"[INFO] CSV 已保存: {csv_path}")
    if xlsx_path:
        try:
            df_excel = df.copy()
            for col in df_excel.columns:
                df_excel[col] = df_excel[col].map(safe_excel_text)
            df_excel.to_excel(xlsx_path, index=False)
            print(f"[INFO] Excel 已保存: {xlsx_path}")
        except Exception as e:
            print(f"[WARN] Excel 保存失败: {e}")


def write_json(path, data):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def extract_brand_id_from_url(url):
    url = clean_text(url)
    if not url:
        return None
    m = re.search(r"/auto/library-brand/(\d+)", url)
    if m:
        return safe_to_int(m.group(1))
    return None


def is_bad_brand_name(s: str):
    s = clean_text(s)
    if not s:
        return True
    bads = {
        "参数", "图片", "购车计算", "查看完整参数配置", "品牌找车",
        "询底价", "对比", "分期购车", "全部", "在售", "停售"
    }
    return s in bads


def is_bad_series_name(s: str):
    s = clean_text(s)
    if not s:
        return True
    bads = {
        "参数", "图片", "购车计算", "查看完整参数配置", "参数配置",
        "询底价", "对比", "分期购车", "全部", "在售", "停售"
    }
    return s in bads


def is_bad_car_name(s: str):
    s = clean_text(s)
    if not s:
        return True
    bads = {
        "参数", "图片", "购车计算", "查看完整参数配置",
        "询底价", "对比", "分期购车", "全部", "在售", "停售"
    }
    return s in bads


def build_field_profile(df: pd.DataFrame, out_csv: str):
    rows = []
    for col in df.columns:
        s = df[col]
        non_null = int(s.notna().sum())
        non_empty = int(s.astype(str).map(lambda x: clean_text(x) != "").sum())
        vals = s.dropna().astype(str).head(5).tolist()
        rows.append({
            "column_name": col,
            "dtype": str(s.dtype),
            "non_null_count": non_null,
            "non_empty_count": non_empty,
            "sample_1": vals[0] if len(vals) > 0 else "",
            "sample_2": vals[1] if len(vals) > 1 else "",
            "sample_3": vals[2] if len(vals) > 2 else "",
            "sample_4": vals[3] if len(vals) > 3 else "",
            "sample_5": vals[4] if len(vals) > 4 else "",
        })
    pd.DataFrame(rows).to_csv(out_csv, index=False, encoding="utf-8-sig")
    print(f"[INFO] 字段探测报告已保存: {out_csv}")


def pick_first_valid(row, keys, validator=None):
    for k in keys:
        if k not in row:
            continue
        v = clean_text(row[k])
        if not v:
            continue
        if validator is None or validator(v):
            return v
    return ""


def pick_first_int(row, keys):
    for k in keys:
        if k not in row:
            continue
        v = safe_to_int(row[k])
        if v is not None:
            return v
    return None


def valid_brand_name(v):
    return not is_bad_brand_name(v)


def valid_series_name(v):
    return not is_bad_series_name(v)


def valid_car_name(v):
    return not is_bad_car_name(v)


def extract_mobile_entity_url(raw_url: str):
    """
    从 sslocal://webview?url=... 中提取真正的 url
    """
    raw_url = clean_text(raw_url)
    if not raw_url:
        return ""

    if raw_url.startswith("sslocal://webview?"):
        try:
            parsed = urllib.parse.urlparse(raw_url)
            q = urllib.parse.parse_qs(parsed.query)
            inner = q.get("url", [""])[0]
            inner = urllib.parse.unquote(inner)
            return inner
        except Exception:
            return ""

    return ""


def build_final_car_url(car_id):
    if car_id is None:
        return ""
    return f"https://www.dongchedi.com/auto/params-carIds-{int(car_id)}"


def clean_models(df_raw: pd.DataFrame):
    df = df_raw.copy()

    for c in df.columns:
        if df[c].dtype == object:
            df[c] = df[c].map(clean_text)

    records = []
    for _, row in df.iterrows():
        brand_id = pick_first_int(row, [
            "carlist_brand_id", "brand_id"
        ])

        brand_name = pick_first_valid(row, [
            "carlist_brand_name", "brand_text", "brand_name"
        ], valid_brand_name)

        series_id = pick_first_int(row, [
            "carlist_series_id", "series_id"
        ])

        series_name = pick_first_valid(row, [
            "carlist_series_name", "series_name_text", "series_name"
        ], valid_series_name)

        car_id = pick_first_int(row, [
            "carlist_car_id", "car_id", "id"
        ])

        car_name = pick_first_valid(row, [
            "carlist_car_name", "car_name", "name"
        ], valid_car_name)

        year = pick_first_int(row, [
            "carlist_year", "year"
        ])

        sale_status = pick_first_valid(row, [
            "carlist_sale_status", "carlist_sale_status_sorted", "sale_status"
        ])

        official_price = pick_first_valid(row, [
            "carlist_official_price_str",
            "carlist_official_price",
            "official_price",
            "carlist_price"
        ])

        dealer_price = pick_first_valid(row, [
            "carlist_dealer_price",
            "dealer_price"
        ])

        # 先记录原始 detailurl，后面拆出 mobile_entity_url
        raw_detail_url = pick_first_valid(row, [
            "carlist_detailurl",
            "series_param_url",
            "car_url"
        ])
        mobile_entity_url = extract_mobile_entity_url(raw_detail_url)

        # 最终 car_url 一律强制用网页参数页
        car_url = build_final_car_url(car_id)

        series_url = normalize_url(pick_first_valid(row, ["series_url"]))
        brand_url = normalize_url(pick_first_valid(row, ["brand_url"]))

        if brand_id is None and brand_url:
            brand_id = extract_brand_id_from_url(brand_url)

        # 这里只保留候选 cover，后面仍会被图片长表覆盖
        cover_url = pick_first_valid(row, [
            "carlist_cover_url",
            "pic_first_url",
            "series_cover_image"
        ])
        cover_url = normalize_url(cover_url)

        records.append({
            "brand_id": brand_id,
            "brand_name": brand_name,
            "series_id": series_id,
            "series_name": series_name,
            "car_id": car_id,
            "car_name": car_name,
            "year": year,
            "sale_status": sale_status,
            "official_price": official_price,
            "dealer_price": dealer_price,
            "car_url": car_url,
            "mobile_entity_url": mobile_entity_url,
            "series_url": series_url,
            "brand_url": brand_url,
            "cover_url": cover_url,
        })

    df_std = pd.DataFrame(records)
    before_rows = len(df_std)

    df_std = df_std[df_std["car_id"].notna()]
    df_std = df_std[df_std["series_id"].notna()]
    df_std = df_std[df_std["car_name"].map(lambda x: not is_bad_car_name(x))]
    df_std = df_std[df_std["series_name"].map(lambda x: not is_bad_series_name(x))]

    df_std["brand_name_is_bad"] = df_std["brand_name"].map(is_bad_brand_name)

    valid_brand_df = df_std[
        (~df_std["brand_name_is_bad"]) &
        (df_std["brand_id"].notna())
    ].copy()

    if len(valid_brand_df) > 0:
        brand_name_map = (
            valid_brand_df.groupby(["brand_id", "brand_name"])
            .size()
            .reset_index(name="cnt")
            .sort_values(["brand_id", "cnt"], ascending=[True, False])
            .drop_duplicates(subset=["brand_id"], keep="first")
            .set_index("brand_id")["brand_name"]
            .to_dict()
        )

        bad_mask = df_std["brand_name_is_bad"] & df_std["brand_id"].notna()
        df_std.loc[bad_mask, "brand_name"] = df_std.loc[bad_mask, "brand_id"].map(
            lambda x: brand_name_map.get(x, "")
        )

    df_std["brand_name_is_bad"] = df_std["brand_name"].map(is_bad_brand_name)

    df_std = df_std.drop_duplicates(subset=["car_id"], keep="first")
    df_std = df_std.drop_duplicates(subset=["series_id", "car_name", "year"], keep="first")
    df_std = df_std.sort_values(["brand_id", "series_name", "year", "car_name", "car_id"]).reset_index(drop=True)

    after_rows = len(df_std)

    report = {
        "rows_before_clean": int(before_rows),
        "rows_after_clean": int(after_rows),
        "removed_rows": int(before_rows - after_rows),
        "bad_brand_name_count": int(df_std["brand_name_is_bad"].sum()),
        "null_brand_id": int(df_std["brand_id"].isna().sum()),
        "null_brand_name": int(df_std["brand_name"].eq("").sum()),
        "null_series_name": int(df_std["series_name"].eq("").sum()),
        "null_car_name": int(df_std["car_name"].eq("").sum()),
        "null_cover_url_before_fill": int(df_std["cover_url"].eq("").sum()),
        "unique_brand_id_count": int(df_std["brand_id"].nunique(dropna=True)),
        "unique_brand_name_count": int(df_std["brand_name"].nunique()),
        "unique_series_count": int(df_std["series_id"].nunique(dropna=True)),
        "unique_car_count": int(df_std["car_id"].nunique(dropna=True)),
    }

    return df_std, report


def clean_images(df_raw: pd.DataFrame, df_models_clean: pd.DataFrame):
    df = df_raw.copy()

    for c in df.columns:
        if df[c].dtype == object:
            df[c] = df[c].map(clean_text)

    records = []
    for _, row in df.iterrows():
        car_id = safe_to_int(row.get("car_id"))
        car_name = clean_text(row.get("car_name"))
        series_id = safe_to_int(row.get("series_id"))
        series_name = clean_text(row.get("series_name_text")) or clean_text(row.get("series_name"))
        image_url = normalize_url(row.get("image_url"))
        image_index = safe_to_int(row.get("image_index"))
        color_name = clean_text(row.get("color_name"))

        records.append({
            "car_id": car_id,
            "car_name": car_name,
            "series_id": series_id,
            "series_name": series_name,
            "brand_id": None,
            "brand_name": "",
            "image_url": image_url,
            "image_type": "",
            "image_index": image_index,
            "color_name": color_name,
        })

    df_std = pd.DataFrame(records)
    before_rows = len(df_std)

    df_std = df_std[df_std["car_id"].notna()]
    df_std = df_std[df_std["image_url"].ne("")]
    df_std = df_std[df_std["image_url"].map(is_full_http_url)]
    df_std = df_std.drop_duplicates(subset=["car_id", "image_url"], keep="first")

    model_info = df_models_clean[[
        "car_id", "brand_id", "brand_name", "series_id", "series_name", "car_name"
    ]].drop_duplicates("car_id")

    df_std = df_std.merge(
        model_info,
        on="car_id",
        how="left",
        suffixes=("", "_m")
    )

    for col in ["brand_id", "brand_name", "series_id", "series_name", "car_name"]:
        mcol = f"{col}_m"
        if mcol in df_std.columns:
            df_std[col] = df_std[mcol].combine_first(df_std[col])
            df_std.drop(columns=[mcol], inplace=True)

    df_std["image_index"] = df_std["image_index"].fillna(999999)
    df_std = df_std.sort_values(["car_id", "image_index", "image_url"]).reset_index(drop=True)

    after_rows = len(df_std)

    report = {
        "rows_before_clean": int(before_rows),
        "rows_after_clean": int(after_rows),
        "removed_rows": int(before_rows - after_rows),
        "unique_car_count": int(df_std["car_id"].nunique()),
        "unique_image_count": int(df_std["image_url"].nunique()),
    }

    return df_std, report


def build_cover_table(df_models: pd.DataFrame, df_images: pd.DataFrame):
    first_img = (
        df_images.sort_values(["car_id", "image_index", "image_url"])
        .groupby("car_id", as_index=False)
        .first()[["car_id", "image_url"]]
        .rename(columns={"image_url": "fallback_cover_url"})
    )

    df_cover = df_models.merge(first_img, on="car_id", how="left")

    def choose_cover(row):
        fallback = clean_text(row.get("fallback_cover_url", ""))
        model_cover = clean_text(row.get("cover_url", ""))

        if is_full_http_url(fallback):
            return fallback
        if is_full_http_url(model_cover):
            return model_cover
        return ""

    df_cover["final_cover_url"] = df_cover.apply(choose_cover, axis=1)

    out = df_cover[[
        "car_id", "brand_id", "brand_name", "series_id", "series_name",
        "car_name", "year", "final_cover_url"
    ]].copy()
    out = out.rename(columns={"final_cover_url": "cover_url"})
    out = out.drop_duplicates(subset=["car_id"], keep="first")
    return out


def main():
    ensure_dir(OUTPUT_DIR)
    ensure_dir(LOG_DIR)
    ensure_dir(DATA_DIR)
    ensure_dir(DEBUG_DIR)

    ts = now_str()

    print("[INFO] 读取车型主表...")
    df_models_raw = pd.read_csv(MODELS_CSV, low_memory=False)
    print(f"[INFO] 主表原始行数: {len(df_models_raw)}")
    print(f"[INFO] 主表原始列数: {len(df_models_raw.columns)}")

    print("[INFO] 读取图片长表...")
    df_images_raw = pd.read_csv(IMAGES_CSV, low_memory=False)
    print(f"[INFO] 图片表原始行数: {len(df_images_raw)}")
    print(f"[INFO] 图片表原始列数: {len(df_images_raw.columns)}")

    build_field_profile(
        df_models_raw,
        os.path.join(DEBUG_DIR, f"{ts}_models_field_profile.csv")
    )
    build_field_profile(
        df_images_raw,
        os.path.join(DEBUG_DIR, f"{ts}_images_field_profile.csv")
    )

    print("\n[INFO] 开始清洗车型主表...")
    df_models_clean, report_models = clean_models(df_models_raw)

    print("\n[INFO] 开始清洗图片长表...")
    df_images_clean, report_images = clean_images(df_images_raw, df_models_clean)

    print("\n[INFO] 生成封面图表...")
    df_cover = build_cover_table(df_models_clean, df_images_clean)

    print("[INFO] 用封面图补主表 cover_url...")
    cover_map = dict(zip(df_cover["car_id"], df_cover["cover_url"]))
    df_models_clean["cover_url"] = df_models_clean["car_id"].map(lambda x: cover_map.get(x, ""))

    df_bad_brand = df_models_clean[df_models_clean["brand_name_is_bad"]].copy()
    save_csv_and_excel(
        df_bad_brand,
        os.path.join(DEBUG_DIR, f"{ts}_bad_brand_rows.csv"),
        None
    )

    df_no_cover = df_models_clean[df_models_clean["cover_url"].eq("")].copy()
    save_csv_and_excel(
        df_no_cover,
        os.path.join(DEBUG_DIR, f"{ts}_no_cover_rows.csv"),
        None
    )

    df_models_final = df_models_clean.drop(columns=["brand_name_is_bad"], errors="ignore")

    save_csv_and_excel(
        df_models_final,
        os.path.join(DATA_DIR, f"{ts}_clean_models.csv"),
        os.path.join(DATA_DIR, f"{ts}_clean_models.xlsx")
    )

    save_csv_and_excel(
        df_images_clean,
        os.path.join(DATA_DIR, f"{ts}_clean_images_long.csv"),
        os.path.join(DATA_DIR, f"{ts}_clean_images_long.xlsx")
    )

    save_csv_and_excel(
        df_cover,
        os.path.join(DATA_DIR, f"{ts}_model_image_cover.csv"),
        os.path.join(DATA_DIR, f"{ts}_model_image_cover.xlsx")
    )

    final_report = {
        "timestamp": ts,
        "input_files": {
            "models_csv": MODELS_CSV,
            "images_csv": IMAGES_CSV
        },
        "models_report": report_models,
        "images_report": report_images,
        "cover_report": {
            "cover_rows": int(len(df_cover)),
            "cover_not_empty": int(df_cover["cover_url"].ne("").sum()),
            "cover_empty": int(df_cover["cover_url"].eq("").sum())
        }
    }

    report_json = os.path.join(LOG_DIR, f"{ts}_data_quality_report.json")
    write_json(report_json, final_report)
    print(f"[INFO] 数据质量报告已保存: {report_json}")

    print("\n[INFO] 清洗完成")
    print(f"[INFO] 清洗后车型数: {len(df_models_final)}")
    print(f"[INFO] 清洗后图片数: {len(df_images_clean)}")
    print(f"[INFO] 封面图车型数: {len(df_cover)}")
    print(f"[INFO] 异常品牌名数量: {report_models['bad_brand_name_count']}")
    print(f"[INFO] 空封面车型数量: {int(df_cover['cover_url'].eq('').sum())}")

    print("\n[INFO] 前5条车型预览：")
    try:
        print(df_models_final.head(5).to_string(index=False))
    except Exception:
        pass

    print("\n[INFO] 前5条封面图预览：")
    try:
        print(df_cover.head(5).to_string(index=False))
    except Exception:
        pass


if __name__ == "__main__":
    main()