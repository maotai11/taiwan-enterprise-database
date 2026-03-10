"""
台灣企業資料庫建置工具

功能:
1. 透過經濟部商工行政資料開放平台 API 分頁抓取資料
2. 清洗欄位、中文化欄名、解析營業項目分類
3. 建立本地 SQLite 資料庫
4. 匯出 Excel，超過單一 Sheet 上限時自動拆分
5. 提供 CLI 搜尋與增量更新功能

注意:
- 官方 API 文件顯示部分端點會要求 $filter，實際是否允許無條件全量分頁，取決於平台設定。
- 本工具將端點與 filter 做成可覆寫參數；若官方策略調整，可直接以 CLI 參數或修改設定因應。
"""

from __future__ import annotations

import argparse
import concurrent.futures
import math
import re
import sqlite3
import sys
import time
from contextlib import closing
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Iterable

import pandas as pd
import requests
from requests import Session
from requests.adapters import HTTPAdapter
from tqdm import tqdm
from urllib3.util.retry import Retry

EXCEL_MAX_ROWS = 1_048_576
PAGE_SIZE = 1000
DEFAULT_WORKERS = 8
DEFAULT_BATCH_PAGES = 8
DEFAULT_TIMEOUT = 60

SCRIPT_DIR = Path(__file__).resolve().parent
DEFAULT_DB_PATH = SCRIPT_DIR / "taiwan_enterprise.db"
DEFAULT_EXCEL_PATH = SCRIPT_DIR / "taiwan_enterprise_database.xlsx"
DEFAULT_CLIENT_LIST_PATH = SCRIPT_DIR / "client_list.xlsx"

CITY_PATTERN = re.compile(
    r"(臺北市|新北市|桃園市|臺中市|臺南市|高雄市|基隆市|新竹市|嘉義市|新竹縣|苗栗縣|彰化縣|南投縣|雲林縣|嘉義縣|屏東縣|宜蘭縣|花蓮縣|臺東縣|澎湖縣|金門縣|連江縣|台北市|台中市|台南市|台東縣)"
)


@dataclass(frozen=True)
class DatasetSpec:
    name: str
    url: str
    table_name: str | None = None
    filter_template: str | None = None
    merge_key: str | None = None


OFFICIAL_DATASETS = {
    "company_core": DatasetSpec(
        name="公司登記基本資料",
        url="https://data.gcis.nat.gov.tw/od/data/api/5F64D864-61CB-4D0D-8AD9-492047CC1EA6",
        merge_key="Business_Accounting_NO",
    ),
    "company_items": DatasetSpec(
        name="公司登記營業項目",
        url="https://data.gcis.nat.gov.tw/od/data/api/236EE382-4942-41A9-BD03-CA0709025E7C",
        merge_key="Business_Accounting_NO",
    ),
    "business_core": DatasetSpec(
        name="商業登記基本資料",
        url="https://data.gcis.nat.gov.tw/od/data/api/7E6AFA72-AD6A-46D3-8681-ED77951D912D",
        merge_key="President_No",
    ),
    "business_items": DatasetSpec(
        name="商業登記營業項目",
        url="https://data.gcis.nat.gov.tw/od/data/api/F570BC9A-DA4C-4813-8087-FB9CE95F9D38",
        merge_key="President_No",
    ),
    "branch_core": DatasetSpec(
        name="分公司基本資料",
        url="https://data.gcis.nat.gov.tw/od/data/api/C85A7BF4-4217-4E9A-9CB0-59FBBE9AB9BC",
        merge_key="Branch_Office_Business_Accounting_NO",
    ),
    "industry_codes": DatasetSpec(
        name="營業項目代碼表",
        url="https://data.gcis.nat.gov.tw/od/data/api/FCB90AB1-E382-45CE-8D4F-394861851E28",
        merge_key="Business_Item",
    ),
    "company_daily_changes": DatasetSpec(
        name="公司每日變更",
        url="https://data.gcis.nat.gov.tw/od/data/api/561D23B6-5EA7-4FF4-A78D-A617ED64BC64",
        filter_template="Change_Of_Approval_Data eq {roc_date}",
        merge_key="Business_Accounting_NO",
    ),
    "branch_daily_changes": DatasetSpec(
        name="分公司每日變更",
        url="https://data.gcis.nat.gov.tw/od/data/api/50F22B9D-5A21-4E0B-835B-721459C1182A",
        filter_template="Chg_App_Date eq {roc_date}",
        merge_key="Branch_Office_Business_Accounting_NO",
    ),
    "business_daily_changes": DatasetSpec(
        name="商業每日變更",
        url="https://data.gcis.nat.gov.tw/od/data/api/632775D2-2FAA-4ECA-81DA-89C74349AB8B",
        filter_template="Business_Last_Change_Date eq {roc_date}",
        merge_key="President_No",
    ),
}

COLUMN_MAPPING = {
    "Business_Accounting_NO": "統一編號",
    "President_No": "統一編號",
    "Branch_Office_Business_Accounting_NO": "統一編號",
    "Company_Name": "企業名稱",
    "Business_Name": "企業名稱",
    "Branch_Office_Name": "企業名稱",
    "Responsible_Name": "負責人",
    "Business_Responsible_Name": "負責人",
    "Branch_Office_Manager_Name": "負責人",
    "Company_Location": "地址",
    "Business_Location": "地址",
    "Branch_Office_Address": "地址",
    "Capital_Stock_Amount": "資本額",
    "Capital": "資本額",
    "Branch_Office_Capital_Stock_Amount": "資本額",
    "Company_Setup_Date": "設立日期",
    "Business_Setup_Approval_Date": "設立日期",
    "Branch_Office_Setup_Approval_Date": "設立日期",
    "Change_Of_Approval_Data": "最後變更日期",
    "Business_Last_Change_Date": "最後變更日期",
    "Chg_App_Date": "最後變更日期",
    "Register_Organization_Desc": "登記機關",
    "Agency_Desc": "登記機關",
    "Company_Status_Desc": "公司狀態",
    "Business_Current_Status_Desc": "公司狀態",
    "Branch_Office_Status_Desc": "公司狀態",
    "Business_Item": "營業項目代碼",
    "Business_Item_Desc": "營業項目名稱",
    "Business_Item_Old": "原始營業項目",
}


def create_session(retries: int = 3, backoff_factor: float = 1.5) -> Session:
    session = requests.Session()
    retry = Retry(
        total=retries,
        read=retries,
        connect=retries,
        backoff_factor=backoff_factor,
        status_forcelist=(429, 500, 502, 503, 504),
        allowed_methods=("GET",),
        raise_on_status=False,
    )
    adapter = HTTPAdapter(max_retries=retry)
    session.mount("http://", adapter)
    session.mount("https://", adapter)
    session.headers.update(
        {
            "User-Agent": "taiwan-enterprise-database-builder/1.0",
            "Accept": "application/json",
        }
    )
    return session


def fetch_single_page(
    session: Session,
    url: str,
    skip: int,
    top: int = PAGE_SIZE,
    data_filter: str | None = None,
    timeout: int = DEFAULT_TIMEOUT,
) -> list[dict[str, Any]]:
    params = {"$format": "json", "$top": top, "$skip": skip}
    if data_filter:
        params["$filter"] = data_filter

    response = session.get(url, params=params, timeout=timeout)
    response.raise_for_status()
    payload = response.json()

    if isinstance(payload, list):
        return payload
    if isinstance(payload, dict):
        for key in ("data", "result", "results", "responseData"):
            value = payload.get(key)
            if isinstance(value, list):
                return value
    raise ValueError(f"API 回傳格式無法解析: {url}")


def fetch_api_data(
    url: str,
    data_filter: str | None = None,
    top: int = PAGE_SIZE,
    workers: int = DEFAULT_WORKERS,
    batch_pages: int = DEFAULT_BATCH_PAGES,
    timeout: int = DEFAULT_TIMEOUT,
    progress_label: str | None = None,
) -> pd.DataFrame:
    session = create_session()
    all_records: list[dict[str, Any]] = []
    next_skip = 0
    label = progress_label or url

    with tqdm(desc=label, unit="page") as progress:
        while True:
            offsets = [next_skip + top * i for i in range(batch_pages)]
            page_results: dict[int, list[dict[str, Any]]] = {}

            with concurrent.futures.ThreadPoolExecutor(max_workers=workers) as executor:
                future_map = {
                    executor.submit(
                        fetch_single_page,
                        session,
                        url,
                        skip,
                        top,
                        data_filter,
                        timeout,
                    ): skip
                    for skip in offsets
                }
                for future in concurrent.futures.as_completed(future_map):
                    skip = future_map[future]
                    data = future.result()
                    page_results[skip] = data
                    progress.update(1)
                    progress.set_postfix(records=f"{len(all_records):,}")

            batch_has_records = False
            for skip in sorted(page_results):
                rows = page_results[skip]
                if rows:
                    batch_has_records = True
                    all_records.extend(rows)

            if not batch_has_records:
                break

            next_skip += top * batch_pages
            progress.set_postfix(records=f"{len(all_records):,}")

    return pd.DataFrame(all_records)


def roc_to_iso(value: Any) -> str | None:
    if value is None or pd.isna(value):
        return None

    text = str(value).strip()
    if not text:
        return None

    digits = re.sub(r"\D", "", text)
    if len(digits) == 7:
        year = int(digits[:3]) + 1911
        month = int(digits[3:5])
        day = int(digits[5:7])
        return f"{year:04d}-{month:02d}-{day:02d}"
    if len(digits) == 8:
        year = int(digits[:4])
        month = int(digits[4:6])
        day = int(digits[6:8])
        return f"{year:04d}-{month:02d}-{day:02d}"
    return text


def iso_to_roc(target_date: date) -> str:
    return f"{target_date.year - 1911:03d}{target_date.month:02d}{target_date.day:02d}"


def normalize_numeric(value: Any) -> int | None:
    if value is None or pd.isna(value):
        return None
    text = re.sub(r"[^\d-]", "", str(value))
    if not text:
        return None
    try:
        return int(text)
    except ValueError:
        return None


def extract_city(address: Any) -> str | None:
    if address is None or pd.isna(address):
        return None
    match = CITY_PATTERN.search(str(address))
    return match.group(1).replace("台", "臺") if match else None


def apply_column_mapping(df: pd.DataFrame) -> pd.DataFrame:
    return df.rename(columns={k: v for k, v in COLUMN_MAPPING.items() if k in df.columns})


def generate_sheet_names(sheet_base: str, row_count: int, max_rows: int = EXCEL_MAX_ROWS) -> list[str]:
    if row_count <= max_rows:
        return [sheet_base]
    parts = math.ceil(row_count / max_rows)
    return [f"{sheet_base}_{index}" for index in range(1, parts + 1)]


def split_dataframe_for_excel(df: pd.DataFrame, sheet_base: str, max_rows: int = EXCEL_MAX_ROWS) -> list[tuple[str, pd.DataFrame]]:
    if len(df) <= max_rows:
        return [(sheet_base, df)]

    chunks: list[tuple[str, pd.DataFrame]] = []
    for index, start in enumerate(range(0, len(df), max_rows), start=1):
        chunks.append((f"{sheet_base}_{index}", df.iloc[start : start + max_rows].copy()))
    return chunks


def parse_industry_hierarchy(code: str | None, industry_map: dict[str, dict[str, Any]]) -> dict[str, Any]:
    if not code:
        return {"產業大類": None, "產業中類": None, "產業細類": None}

    detail = industry_map.get(code, {})
    if isinstance(detail, str):
        return {
            "產業大類": code[:1],
            "產業中類": code[:4],
            "產業細類": detail,
        }
    return {
        "產業大類": detail.get("Category", code[:1]),
        "產業中類": detail.get("Subcategory", code[:4]),
        "產業細類": detail.get("Business_Item_Desc") or detail.get("Subcategories_Name"),
    }


def flatten_company_items(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df

    records: list[dict[str, Any]] = []
    for row in df.to_dict(orient="records"):
        nested_items = row.get("Cmp_Business") or []
        if isinstance(nested_items, dict):
            nested_items = [nested_items]
        if not nested_items and row.get("Business_Item"):
            nested_items = [
                {
                    "Business_Item": row.get("Business_Item"),
                    "Business_Item_Desc": row.get("Business_Item_Desc"),
                }
            ]

        if not nested_items:
            records.append(
                {
                    "Business_Accounting_NO": row.get("Business_Accounting_NO"),
                    "營業項目代碼": None,
                    "營業項目名稱": None,
                }
            )
            continue

        for item in nested_items:
            records.append(
                {
                    "Business_Accounting_NO": row.get("Business_Accounting_NO"),
                    "營業項目代碼": item.get("Business_Item"),
                    "營業項目名稱": item.get("Business_Item_Desc"),
                }
            )
    return pd.DataFrame(records)


def flatten_business_items(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df

    item_candidates = [
        column
        for column in ("Business_Item", "Business_Item_Old", "Business_Item_Desc", "Business_Seq_No")
        if column in df.columns
    ]
    result = df.copy()
    if "Business_Item" not in result.columns and "Business_Item_Old" in result.columns:
        result["Business_Item"] = result["Business_Item_Old"]
    return result[item_candidates + [column for column in ("President_No",) if column in result.columns]].copy()


def normalize_entity_frame(
    df: pd.DataFrame,
    entity_type: str,
    industry_map: dict[str, dict[str, Any]],
) -> pd.DataFrame:
    if df.empty:
        return df

    result = apply_column_mapping(df.copy())

    for column in ("設立日期", "最後變更日期"):
        if column in result.columns:
            result[column] = result[column].apply(roc_to_iso)

    if "資本額" in result.columns:
        result["資本額"] = result["資本額"].apply(normalize_numeric)

    if "地址" in result.columns:
        result["縣市"] = result["地址"].apply(extract_city)
    else:
        result["縣市"] = None

    if "營業項目代碼" in result.columns:
        parsed = result["營業項目代碼"].apply(lambda code: parse_industry_hierarchy(code, industry_map))
        parsed_df = pd.DataFrame(parsed.tolist())
        result = pd.concat([result.reset_index(drop=True), parsed_df], axis=1)
    else:
        result["產業大類"] = None
        result["產業中類"] = None
        result["產業細類"] = None

    result["資料類型"] = entity_type
    preferred_columns = [
        "統一編號",
        "企業名稱",
        "負責人",
        "地址",
        "縣市",
        "資本額",
        "設立日期",
        "最後變更日期",
        "登記機關",
        "公司狀態",
        "營業項目代碼",
        "營業項目名稱",
        "產業大類",
        "產業中類",
        "產業細類",
        "資料類型",
    ]
    front = [column for column in preferred_columns if column in result.columns]
    remain = [column for column in result.columns if column not in front]
    return result[front + remain]


def build_industry_map(industry_df: pd.DataFrame) -> dict[str, dict[str, Any]]:
    if industry_df.empty:
        return {}
    if "Business_Item" not in industry_df.columns:
        return {}
    return {
        str(row["Business_Item"]): row
        for row in industry_df.to_dict(orient="records")
        if row.get("Business_Item")
    }


def merge_company_frames(company_core: pd.DataFrame, company_items: pd.DataFrame) -> pd.DataFrame:
    if company_core.empty:
        return company_core

    flat_items = flatten_company_items(company_items)
    if flat_items.empty:
        return company_core

    item_summary = (
        flat_items.groupby("Business_Accounting_NO", dropna=False)
        .agg(
            {
                "營業項目代碼": lambda values: next((value for value in values if value), None),
                "營業項目名稱": lambda values: next((value for value in values if value), None),
            }
        )
        .reset_index()
    )
    return company_core.merge(item_summary, on="Business_Accounting_NO", how="left")


def merge_business_frames(business_core: pd.DataFrame, business_items: pd.DataFrame) -> pd.DataFrame:
    if business_core.empty:
        return business_core

    flat_items = flatten_business_items(business_items)
    if flat_items.empty:
        return business_core

    item_summary = (
        flat_items.groupby("President_No", dropna=False)
        .agg(
            {
                "Business_Item": lambda values: next((value for value in values if value), None),
                "Business_Item_Desc": lambda values: next((value for value in values if value), None),
            }
        )
        .reset_index()
    )
    return business_core.merge(item_summary, on="President_No", how="left")


def ensure_parent_dir(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)


def write_table(conn: sqlite3.Connection, table_name: str, df: pd.DataFrame) -> None:
    df.to_sql(table_name, conn, if_exists="replace", index=False)


def create_indexes(conn: sqlite3.Connection, table_name: str) -> None:
    conn.execute(f'CREATE INDEX IF NOT EXISTS idx_{table_name}_uid ON "{table_name}"("統一編號")')
    conn.execute(f'CREATE INDEX IF NOT EXISTS idx_{table_name}_name ON "{table_name}"("企業名稱")')
    conn.execute(f'CREATE INDEX IF NOT EXISTS idx_{table_name}_city ON "{table_name}"("縣市")')


def upsert_dataframe(conn: sqlite3.Connection, table_name: str, df: pd.DataFrame) -> None:
    if df.empty:
        return

    existing_columns = [
        row[1]
        for row in conn.execute(f'PRAGMA table_info("{table_name}")').fetchall()
    ]
    if not existing_columns:
        write_table(conn, table_name, df)
        create_indexes(conn, table_name)
        return

    staged = df.copy()
    for column in existing_columns:
        if column not in staged.columns:
            staged[column] = None
    staged = staged[existing_columns]

    temp_table = f"{table_name}_staging"
    staged.to_sql(temp_table, conn, if_exists="replace", index=False)
    quoted_columns = ", ".join(f'"{column}"' for column in existing_columns)
    select_columns = ", ".join(f's."{column}"' for column in existing_columns)
    conn.execute(
        f'DELETE FROM "{table_name}" WHERE "統一編號" IN (SELECT "統一編號" FROM "{temp_table}")'
    )
    conn.execute(
        f'INSERT INTO "{table_name}" ({quoted_columns}) SELECT {select_columns} FROM "{temp_table}" s'
    )
    conn.execute(f'DROP TABLE "{temp_table}"')


def export_excel(
    companies_df: pd.DataFrame,
    businesses_df: pd.DataFrame,
    branches_df: pd.DataFrame,
    output_path: Path = DEFAULT_EXCEL_PATH,
) -> Path:
    ensure_parent_dir(output_path)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for sheet_name, df in (
            ("公司登記", companies_df),
            ("商業登記", businesses_df),
            ("分公司", branches_df),
        ):
            for actual_name, chunk in split_dataframe_for_excel(df, sheet_name):
                chunk.to_excel(writer, sheet_name=actual_name, index=False)
    return output_path


def build_search_clause(
    city: str | None = None,
    industry: str | None = None,
    min_capital: int | None = None,
    founded_year: int | None = None,
) -> tuple[str, list[Any]]:
    clauses: list[str] = []
    params: list[Any] = []

    if city:
        clauses.append("縣市 = ?")
        params.append(city)
    if industry:
        clauses.append("產業細類 LIKE ?")
        params.append(f"%{industry}%")
    if min_capital is not None:
        clauses.append("資本額 >= ?")
        params.append(min_capital)
    if founded_year is not None:
        clauses.append("substr(設立日期, 1, 4) = ?")
        params.append(str(founded_year))

    sql = " AND ".join(clauses) if clauses else "1=1"
    return sql, params


def query_search_dataframe(
    conn: sqlite3.Connection,
    city: str | None = None,
    industry: str | None = None,
    min_capital: int | None = None,
    founded_year: int | None = None,
) -> pd.DataFrame:
    where_clause, params = build_search_clause(city, industry, min_capital, founded_year)
    existing_tables = {
        row[0]
        for row in conn.execute("SELECT name FROM sqlite_master WHERE type = 'table'").fetchall()
    }

    selects: list[str] = []
    all_params: list[Any] = []
    for table_name in ("companies", "businesses"):
        if table_name in existing_tables:
            selects.append(f'SELECT * FROM "{table_name}" WHERE {where_clause}')
            all_params.extend(params)

    if not selects:
        return pd.DataFrame()

    sql = "\nUNION ALL\n".join(selects) + "\nORDER BY 資本額 DESC, 企業名稱 ASC"
    return pd.read_sql_query(sql, conn, params=all_params)


def search_clients(
    db_path: Path = DEFAULT_DB_PATH,
    output_path: Path = DEFAULT_CLIENT_LIST_PATH,
    city: str | None = None,
    industry: str | None = None,
    min_capital: int | None = None,
    founded_year: int | None = None,
) -> pd.DataFrame:
    with closing(sqlite3.connect(db_path)) as conn:
        result = query_search_dataframe(conn, city, industry, min_capital, founded_year)

    ensure_parent_dir(output_path)
    result.to_excel(output_path, index=False)
    return result


def fetch_dataset(spec: DatasetSpec, data_filter: str | None = None, workers: int = DEFAULT_WORKERS) -> pd.DataFrame:
    return fetch_api_data(
        url=spec.url,
        data_filter=data_filter,
        workers=workers,
        progress_label=spec.name,
    )


def build_database(
    db_path: Path = DEFAULT_DB_PATH,
    excel_path: Path = DEFAULT_EXCEL_PATH,
    workers: int = DEFAULT_WORKERS,
    company_filter: str | None = None,
    company_items_filter: str | None = None,
    business_filter: str | None = None,
    business_items_filter: str | None = None,
    branch_filter: str | None = None,
    industry_filter: str | None = None,
) -> dict[str, pd.DataFrame]:
    industry_df = fetch_dataset(OFFICIAL_DATASETS["industry_codes"], industry_filter, workers=workers)
    industry_map = build_industry_map(industry_df)

    company_core_df = fetch_dataset(OFFICIAL_DATASETS["company_core"], company_filter, workers=workers)
    company_items_df = fetch_dataset(OFFICIAL_DATASETS["company_items"], company_items_filter, workers=workers)
    business_core_df = fetch_dataset(OFFICIAL_DATASETS["business_core"], business_filter, workers=workers)
    business_items_df = fetch_dataset(OFFICIAL_DATASETS["business_items"], business_items_filter, workers=workers)
    branch_core_df = fetch_dataset(OFFICIAL_DATASETS["branch_core"], branch_filter, workers=workers)

    companies_df = normalize_entity_frame(
        merge_company_frames(company_core_df, company_items_df),
        entity_type="公司登記",
        industry_map=industry_map,
    )
    businesses_df = normalize_entity_frame(
        merge_business_frames(business_core_df, business_items_df),
        entity_type="商業登記",
        industry_map=industry_map,
    )
    branches_df = normalize_entity_frame(
        branch_core_df,
        entity_type="分公司",
        industry_map=industry_map,
    )

    ensure_parent_dir(db_path)
    with closing(sqlite3.connect(db_path)) as conn:
        write_table(conn, "companies", companies_df)
        write_table(conn, "businesses", businesses_df)
        write_table(conn, "branches", branches_df)
        create_indexes(conn, "companies")
        create_indexes(conn, "businesses")
        create_indexes(conn, "branches")
        conn.commit()

    export_excel(companies_df, businesses_df, branches_df, excel_path)
    return {
        "companies": companies_df,
        "businesses": businesses_df,
        "branches": branches_df,
        "industry_codes": industry_df,
    }


def determine_update_start(db_path: Path, fallback_days: int = 7) -> date:
    if not db_path.exists():
        return date.today() - timedelta(days=fallback_days)

    latest_dates: list[date] = []
    with closing(sqlite3.connect(db_path)) as conn:
        for table in ("companies", "businesses", "branches"):
            try:
                value = conn.execute(f'SELECT MAX("最後變更日期") FROM "{table}"').fetchone()[0]
            except sqlite3.OperationalError:
                value = None
            if value:
                latest_dates.append(datetime.strptime(value, "%Y-%m-%d").date())

    if not latest_dates:
        return date.today() - timedelta(days=fallback_days)
    return min(latest_dates)


def daterange(start_date: date, end_date: date) -> Iterable[date]:
    current = start_date
    while current <= end_date:
        yield current
        current += timedelta(days=1)


def update_database(
    db_path: Path = DEFAULT_DB_PATH,
    since: str | None = None,
    workers: int = DEFAULT_WORKERS,
) -> dict[str, int]:
    start_date = datetime.strptime(since, "%Y-%m-%d").date() if since else determine_update_start(db_path)
    end_date = date.today()
    if start_date > end_date:
        raise ValueError("更新起始日不可晚於今天。")

    industry_df = fetch_dataset(OFFICIAL_DATASETS["industry_codes"], workers=workers)
    industry_map = build_industry_map(industry_df)

    updated_counts = {"companies": 0, "businesses": 0, "branches": 0}
    with closing(sqlite3.connect(db_path)) as conn:
        for target_date in daterange(start_date, end_date):
            roc_date = iso_to_roc(target_date)

            company_changes = fetch_dataset(
                OFFICIAL_DATASETS["company_daily_changes"],
                data_filter=OFFICIAL_DATASETS["company_daily_changes"].filter_template.format(roc_date=roc_date),
                workers=workers,
            )
            business_changes = fetch_dataset(
                OFFICIAL_DATASETS["business_daily_changes"],
                data_filter=OFFICIAL_DATASETS["business_daily_changes"].filter_template.format(roc_date=roc_date),
                workers=workers,
            )
            branch_changes = fetch_dataset(
                OFFICIAL_DATASETS["branch_daily_changes"],
                data_filter=OFFICIAL_DATASETS["branch_daily_changes"].filter_template.format(roc_date=roc_date),
                workers=workers,
            )

            companies_df = normalize_entity_frame(company_changes, "公司登記", industry_map)
            businesses_df = normalize_entity_frame(business_changes, "商業登記", industry_map)
            branches_df = normalize_entity_frame(branch_changes, "分公司", industry_map)

            upsert_dataframe(conn, "companies", companies_df)
            upsert_dataframe(conn, "businesses", businesses_df)
            upsert_dataframe(conn, "branches", branches_df)

            updated_counts["companies"] += len(companies_df)
            updated_counts["businesses"] += len(businesses_df)
            updated_counts["branches"] += len(branches_df)

        create_indexes(conn, "companies")
        create_indexes(conn, "businesses")
        create_indexes(conn, "branches")
        conn.commit()

    return updated_counts


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="台灣企業資料庫建置工具")
    parser.add_argument("--db-path", type=Path, default=DEFAULT_DB_PATH, help="SQLite 輸出路徑")
    parser.add_argument("--excel-path", type=Path, default=DEFAULT_EXCEL_PATH, help="Excel 輸出路徑")
    parser.add_argument("--workers", type=int, default=DEFAULT_WORKERS, help="並行抓取執行緒數")

    subparsers = parser.add_subparsers(dest="command")

    build_cmd = subparsers.add_parser("build", help="抓取全量資料並建立資料庫")
    build_cmd.add_argument("--company-filter", default=None, help="公司主資料 API 的 $filter")
    build_cmd.add_argument("--company-items-filter", default=None, help="公司營業項目 API 的 $filter")
    build_cmd.add_argument("--business-filter", default=None, help="商業主資料 API 的 $filter")
    build_cmd.add_argument("--business-items-filter", default=None, help="商業營業項目 API 的 $filter")
    build_cmd.add_argument("--branch-filter", default=None, help="分公司 API 的 $filter")
    build_cmd.add_argument("--industry-filter", default=None, help="營業項目代碼 API 的 $filter")

    search_cmd = subparsers.add_parser("search", help="依條件搜尋潛在客戶並輸出 Excel")
    search_cmd.add_argument("--city", default=None, help="縣市，例如 臺北市")
    search_cmd.add_argument("--industry", default=None, help="產業關鍵字，例如 資訊")
    search_cmd.add_argument("--min-capital", type=int, default=None, help="最低資本額")
    search_cmd.add_argument("--founded-year", type=int, default=None, help="成立年份，例如 2020")
    search_cmd.add_argument("--output-path", type=Path, default=DEFAULT_CLIENT_LIST_PATH, help="搜尋結果 Excel 路徑")

    update_cmd = subparsers.add_parser("update", help="抓取每日異動資料並更新 SQLite")
    update_cmd.add_argument("--since", default=None, help="更新起始日期，格式 YYYY-MM-DD")

    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    try:
        if args.command == "search":
            result = search_clients(
                db_path=args.db_path,
                output_path=args.output_path,
                city=args.city,
                industry=args.industry,
                min_capital=args.min_capital,
                founded_year=args.founded_year,
            )
            print(f"搜尋完成，共 {len(result):,} 筆，已輸出至 {args.output_path}")
            return 0

        if args.command == "update":
            updated = update_database(
                db_path=args.db_path,
                since=args.since,
                workers=args.workers,
            )
            print(
                "更新完成："
                f"公司 {updated['companies']:,} 筆、"
                f"商業 {updated['businesses']:,} 筆、"
                f"分公司 {updated['branches']:,} 筆"
            )
            return 0

        build_database(
            db_path=args.db_path,
            excel_path=args.excel_path,
            workers=args.workers,
            company_filter=getattr(args, "company_filter", None),
            company_items_filter=getattr(args, "company_items_filter", None),
            business_filter=getattr(args, "business_filter", None),
            business_items_filter=getattr(args, "business_items_filter", None),
            branch_filter=getattr(args, "branch_filter", None),
            industry_filter=getattr(args, "industry_filter", None),
        )
        print(f"建庫完成：{args.db_path}")
        print(f"Excel 匯出完成：{args.excel_path}")
        return 0
    except requests.HTTPError as exc:
        print(f"HTTP 錯誤: {exc}", file=sys.stderr)
        return 1
    except Exception as exc:  # noqa: BLE001
        print(f"執行失敗: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
