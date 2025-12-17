import os
import sys
import json
import csv
import logging
from datetime import datetime

from dotenv import load_dotenv
import pandas as pd
import pymysql


# ======================================================
# LOAD ENV
# ======================================================

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
load_dotenv(os.path.join(BASE_DIR, ".env"))


# ======================================================
# BASIC CONFIG
# ======================================================

EXCEL_DIR = os.path.join(BASE_DIR, "exel")   # sesuaikan jika sudah rename ke excel
MAPPING_DIR = os.path.join(BASE_DIR, "mapping")
LOG_DIR = os.path.join(BASE_DIR, "logs")
ERROR_EXCEL_DIR = os.path.join(LOG_DIR, "errors")

os.makedirs(LOG_DIR, exist_ok=True)
os.makedirs(ERROR_EXCEL_DIR, exist_ok=True)

DRY_RUN = "--dry-run" in sys.argv


# ======================================================
# DATABASE CONFIG (FROM .env)
# ======================================================

DB_CONFIG = {
    "host": os.getenv("DB_HOST"),
    "user": os.getenv("DB_USER"),
    "password": os.getenv("DB_PASSWORD"),
    "database": os.getenv("DB_NAME"),
    "port": int(os.getenv("DB_PORT", 3306)),
    "charset": "utf8mb4",
    "autocommit": False
}

def get_db_connection():
    if DRY_RUN:
        return None
    return pymysql.connect(**DB_CONFIG)


# ======================================================
# LOGGING CONFIG
# ======================================================

LOG_FILE = os.path.join(LOG_DIR, "run.log")

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
    handlers=[
        logging.FileHandler(LOG_FILE, encoding="utf-8"),
        logging.StreamHandler()
    ]
)

logger = logging.getLogger(__name__)


# ======================================================
# UTILITIES
# ======================================================

def now():
    return datetime.now()

def split_value(val, sep=","):
    if val is None or pd.isna(val):
        return []
    return [v.strip() for v in str(val).split(sep) if v.strip()]


# ======================================================
# DB HELPERS (ESCAPE SAFE)
# ======================================================

def select_existing(cursor, table, unique_by, data):
    where = " AND ".join([f"`{k}`=%s" for k in unique_by])
    sql = f"SELECT `id` FROM `{table}` WHERE {where}"
    cursor.execute(sql, [data[k] for k in unique_by])
    row = cursor.fetchone()
    return row[0] if row else None

def insert_row(cursor, table, data):
    cols = ",".join([f"`{c}`" for c in data.keys()])
    vals = list(data.values())
    sql = f"INSERT INTO `{table}` ({cols}) VALUES ({','.join(['%s']*len(vals))})"
    cursor.execute(sql, vals)
    return cursor.lastrowid

def update_row(cursor, table, data, where_keys):
    set_cols = [k for k in data if k not in where_keys]
    set_sql = ",".join([f"`{k}`=%s" for k in set_cols])
    where_sql = " AND ".join([f"`{k}`=%s" for k in where_keys])
    sql = f"UPDATE `{table}` SET {set_sql} WHERE {where_sql}"
    cursor.execute(
        sql,
        [data[k] for k in set_cols] + [data[k] for k in where_keys]
    )


# ======================================================
# MAPPING VALIDATOR
# ======================================================

def validate_mapping(mapping):
    if "sheet" not in mapping:
        raise Exception("Mapping wajib punya 'sheet'")
    if "tables" not in mapping or not isinstance(mapping["tables"], list):
        raise Exception("Mapping wajib punya 'tables' list")


# ======================================================
# ENGINE CORE
# ======================================================

def process_row(cursor, row, mapping):
    context = {}

    for table in mapping["tables"]:
        table_name = table["name"]

        # ---------- MULTI VALUE ----------
        if "multi_value" in table:
            src = table["multi_value"]["column"]
            sep = table["multi_value"].get("separator", ",")
            values = split_value(row.get(src), sep)

            if not values:
                raise Exception(f"Multi value kosong: {src}")

            ids = []
            for v in values:
                data = {}

                for excel_col, db_col in table.get("columns", {}).items():
                    data[db_col] = v if excel_col == src else row.get(excel_col)

                for k, val in table.get("fixed_values", {}).items():
                    data[k] = now() if val == "NOW" else val

                if "unique_by" in table:
                    eid = select_existing(cursor, table_name, table["unique_by"], data)
                    if eid:
                        ids.append(eid)
                        continue

                if not DRY_RUN:
                    ids.append(insert_row(cursor, table_name, data))

            context[table["return"]["as"]] = ids
            continue

        # ---------- UPSERT ----------
        if "upsert" in table:
            data = {}

            for excel_col, db_col in table.get("columns", {}).items():
                data[db_col] = row.get(excel_col)

            for k, val in table.get("fixed_values", {}).items():
                data[k] = now() if val == "NOW" else val

            for fk, cfg in table.get("foreign_keys", {}).items():
                src_val = context[cfg["from"]]
                data[fk] = ",".join(map(str, src_val)) if isinstance(src_val, list) else src_val

            uid = select_existing(cursor, table_name, table["upsert"]["unique_by"], data)

            if uid:
                data["id"] = uid
                if not DRY_RUN:
                    update_row(cursor, table_name, data, ["id"])
                context[table["return"]["as"]] = uid
            else:
                if not DRY_RUN:
                    context[table["return"]["as"]] = insert_row(cursor, table_name, data)
            continue

        # ---------- PIVOT ----------
        if "pivot" in table:
            p = table["pivot"]

            parent_val = context[p["parent"]["from"]]
            child_vals = context[p["child"]["from"]]

            if p.get("delete_before_insert") and not DRY_RUN:
                cursor.execute(
                    f"DELETE FROM `{table_name}` WHERE `{p['parent']['column']}`=%s",
                    (parent_val,)
                )

            for child in child_vals:
                data = {
                    p["parent"]["column"]: parent_val,
                    p["child"]["column"]: child
                }

                for k, val in table.get("fixed_values", {}).items():
                    data[k] = now() if val == "NOW" else val

                if not DRY_RUN:
                    insert_row(cursor, table_name, data)

    return context


# ======================================================
# MAIN EXECUTION
# ======================================================

logger.info("ETL STARTED | DRY_RUN=%s", DRY_RUN)

conn = get_db_connection()
cursor = conn.cursor() if conn else None

all_errors = []
file_errors = {}

for file in os.listdir(EXCEL_DIR):
    if not file.endswith(".xlsx"):
        continue

    excel_path = os.path.join(EXCEL_DIR, file)
    mapping_path = os.path.join(MAPPING_DIR, file.replace(".xlsx", ".json"))

    if not os.path.exists(mapping_path):
        logger.warning("Mapping tidak ditemukan untuk %s", file)
        continue

    logger.info("Processing file: %s", file)

    mapping = json.load(open(mapping_path, encoding="utf-8"))
    validate_mapping(mapping)

    df = pd.read_excel(excel_path, sheet_name=mapping["sheet"])

    for idx, row in df.iterrows():
        try:
            if conn:
                conn.begin()

            process_row(cursor, row, mapping)

            if conn:
                conn.commit()

        except Exception as e:
            if conn:
                conn.rollback()

            error_data = {
                "file": file,
                "sheet": mapping["sheet"],
                "row": idx + 1,
                "error": str(e),
                "row_data": row.to_dict()
            }

            all_errors.append(error_data)
            file_errors.setdefault(file, []).append(error_data)

            logger.error("%s | Row %s | %s", file, idx + 1, e)

logger.info("ETL FINISHED")

if cursor:
    cursor.close()
if conn:
    conn.close()


# ======================================================
# EXPORT ERROR CSV (GLOBAL)
# ======================================================

if all_errors:
    error_csv = os.path.join(LOG_DIR, "error_report.csv")
    with open(error_csv, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["file", "sheet", "row", "error"])
        for e in all_errors:
            writer.writerow([e["file"], e["sheet"], e["row"], e["error"]])


# ======================================================
# EXPORT ERROR EXCEL (PER FILE)
# ======================================================

for file, errors in file_errors.items():
    rows = []
    for e in errors:
        r = {"row": e["row"], "error": e["error"]}
        r.update(e["row_data"])
        rows.append(r)

    df_error = pd.DataFrame(rows)

    error_file = os.path.join(
        ERROR_EXCEL_DIR,
        file.replace(".xlsx", "_error.xlsx")
    )

    df_error.to_excel(error_file, index=False)

logger.info("ERROR EXPORT DONE")
logger.info("ETL PROCESS COMPLETED")
