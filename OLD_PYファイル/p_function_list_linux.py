import os
import sys
import re
import base64
import time
import datetime
import traceback
import getpass
import socket
import math
import concurrent.futures
from decimal import Decimal, ROUND_HALF_UP


import psycopg2
from psycopg2.extras import execute_values
from psycopg2 import sql as pgdb_sql
import oracledb
import oracledb as ora
from sqlalchemy import create_engine, text
from sqlalchemy.pool import NullPool
import pandas as pd
import numpy as np
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from google.auth.transport.requests import Request
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
from selenium import webdriver
from selenium.webdriver.common.keys import Keys as Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.by import By
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.support.select import Select
from selenium.webdriver.edge.service import Service as EdgeService
import pyvirtualdisplay  # 端末で「sudo apt install xvfb」が必要
import psutil
import jaconv
import pyexcel


# dbオープン
def db_conn_linux():
    table_name = 'm_system.system_pram'
    config_path = os.path.join(os.getcwd(), 'auto_program', 'file', 'config', 'db_conn_conf.txt')
    with open(config_path, mode='r', encoding='utf-8') as f:
        config = dict(line.strip().split('=') for line in f if '=' in line)
    user, password, host, port, dbname = config["user"], config["password"], config["host"], config["port"], config["database"]
    main_engine_url = f'postgresql://{user}:{password}@{host}:{port}/{dbname}?client_encoding=utf8'
    main_engine = create_engine(main_engine_url, isolation_level="AUTOCOMMIT", poolclass=NullPool)
    # Oracleクライアントの初期化
    oracledb.init_oracle_client()
    # Oracle接続パラメータを取得
    df_params = pd.read_sql_query(f"SELECT * FROM {table_name}", con=main_engine.connect())
    df_params = df_params[df_params['pram_name'].str.startswith('db_access')]
    # 接続エンジン生成
    engines = {'main': main_engine, 'sql_pram': f"host={host} port={port} dbname={dbname} user={user} password={password}"}
    for row in df_params.itertuples():
        key = row.pram_6
        engines[key] = create_engine(f'oracle+oracledb://{row.pram_3}:{row.pram_4}@{row.pram_1}:{row.pram_5}/{row.pram_2}',
                                     isolation_level="AUTOCOMMIT", poolclass=NullPool)
    return engines

# エラー登録　　plus_sendは「general」が一般消耗、「mtrl」が材料、「unnecessary」が不要
def error_proc_linux(contents: str="", er_code: str="ER001", end_process: str="return", plus_send: str="unnecessary"):
    pram = db_conn_linux()
    pgdb = psycopg2.connect(pram["sql_pram"])
    cur = pgdb.cursor()
    col_l = ["host_name", "ip_address", "time", "content", "script", "traceback"]
    table_name = "m_system.log_error"
    sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
    ip = get_valid_ips()
    t_l = [getpass.getuser(), str(ip), datetime.datetime.now(), str(contents), str(__file__),
           str(traceback.format_exc())]
    cur.execute(sql, t_l)
    pgdb.commit()
    cur.close()
    pgdb.close()
    table_name = 'm_system.err_msg_list'
    col_l = 'code_no, code_name, code_text'
    text_d = {'code_no': str(er_code)}
    match_d = {'code_no': "comp"}
    df = df_read_sql_con(table_name=table_name, columns=col_l, text_dct_where=text_d, text_match_conditions=match_d)
    er_name = df['code_name'].iloc[0]
    er_text = df['code_text'].iloc[0]
    plus_text = "プロセス：" + str(__file__) + "\n"
    plus_text += "処理時刻:" + str(datetime.datetime.now()) + "\n\n"
    plus_text += "システムエラー発生\n"
    plus_text += str(er_name) + "\n"
    plus_text += str(er_text) + "\n\n\n"
    plus_text += str(contents) + "\n\n"
    plus_text += str(traceback.format_exc())
    temp_no = 9999
    sig_no = 0
    file_l = None
    plus_t = plus_text
    to_l = []
    cc_l = []
    bcc_l = []
    send_type = "system"
    ans = mail_send_proc(templates_no=temp_no, signature_no=sig_no, attachment_l=file_l, plus_text=plus_t, to_l=to_l,
                         cc_l=cc_l, bcc_l=bcc_l, send_type=send_type)
    if plus_send == "general":
        send_type = "consumables"
        ans = mail_send_proc(templates_no=temp_no, signature_no=sig_no, attachment_l=file_l, plus_text=plus_t,
                             to_l=to_l, cc_l=cc_l, bcc_l=bcc_l, send_type=send_type)
    elif plus_send == "mtrl":
        send_type = "material"
        ans = mail_send_proc(templates_no=temp_no, signature_no=sig_no, attachment_l=file_l, plus_text=plus_t,
                             to_l=to_l, cc_l=cc_l, bcc_l=bcc_l, send_type=send_type)
    if end_process == "end":
        sys.exit()
    elif end_process == "return":
        process = "NG"
        return process
    elif end_process == "pass":
        return None
    return "NG"

# 各種シェルログイン履歴取得
def app_login(script: str="", action: str=""):
    pram = db_conn_linux()
    pgdb = psycopg2.connect(pram["sql_pram"])
    cur = pgdb.cursor()
    col_l = ["user_id", "host_name", "ip_addr", "time", "script", "action"]
    table_name = "m_system.log_app"
    sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
    user_id = str(getpass.getuser())
    host_name = str(socket.gethostname())
    ip = get_valid_ips()
    dt = datetime.datetime.now()
    script = str(script)
    action = str(action)
    t_l = [user_id, host_name, ip, dt, script, action]
    cur.execute(sql, t_l)
    pgdb.commit()
    cur.close()
    pgdb.close()

# IPアドレス取得_Linux
def get_valid_ips():
    ip_list = []
    for iface, snics in psutil.net_if_addrs().items():
        for snic in snics:
            if snic.family.name == 'AF_INET':
                ip = snic.address
                if ip != "127.0.0.1" and ip != "127.0.1.1":
                    ip_list.append(ip)
    return ip_list

# ファイル保存先抽出
def file_keep_addr(keep_name: str="", os_name: str="Linux"):
    table_name = 'm_system.keep_place'
    col_l = 'keep_name, os, keep_address'
    text_d = {'keep_name': keep_name, 'os': os_name}
    match_d = {'keep_name': "comp", 'os': "comp"}
    df = df_read_sql_con(table_name=table_name, columns=col_l, text_dct_where=text_d, text_match_conditions=match_d)
    addr = df['keep_address'].iloc[0]
    return addr

# テキストからインサートorアップデート
def text_executor(table_name: str, insert_text_dct: dict, search_columns_dct: dict=None):
    if not insert_text_dct or all(v == "" for v in insert_text_dct.values()):
        return "OK"
    try:
        engines = db_conn_linux()
    except Exception as ex:
        ans = error_proc_linux(contents=str(ex), er_code="ER024", end_process="return")
        return ans
    insert_text_dct = {k: (None if v == "" else v) for k, v in insert_text_dct.items()}
    with psycopg2.connect(engines["sql_pram"]) as conn:
        with conn.cursor() as cur:
            if search_columns_dct:
                # WHERE句構築
                where_clause = pgdb_sql.SQL(' AND ').join(pgdb_sql.Composed([pgdb_sql.Identifier(k), pgdb_sql.SQL('='), pgdb_sql.Placeholder()]) for k in search_columns_dct.keys())
                # SQL文構築
                schema_name, table_only_name = table_name.split(".")
                query = pgdb_sql.SQL("SELECT EXISTS(SELECT 1 FROM {table} WHERE {where})").format(table=pgdb_sql.SQL("{}.{}").format(pgdb_sql.Identifier(schema_name), pgdb_sql.Identifier(table_only_name)), where=where_clause)
                cur.execute(query, list(search_columns_dct.values()))
                result = cur.fetchone()[0]
            else:
                result = False
            if result:
                set_clause = ', '.join([f"{col} = %s" for col in insert_text_dct.keys()])  # "col1 = %s, col2 = %s, ..."
                where_clause = ' AND '.join([f"{cond} = %s" for cond in search_columns_dct.keys()])  # "cond1 = %s AND cond2 = %s ..."
                sql = f"UPDATE {table_name} SET {set_clause} WHERE {where_clause}"
                # パラメータを結合 (更新する値 + 条件の値)
                params = list(insert_text_dct.values()) + list(search_columns_dct.values())
            else:
                sql = f'INSERT INTO {table_name} ({", ".join(list(insert_text_dct.keys()))}) VALUES ({", ".join(["%s"] * len(insert_text_dct.values()))})'
                params = list(insert_text_dct.values())
            cur.execute(sql, params)
        conn.commit()
    return "OK"

# テキストボックス（値）またはテーブル全てSQLデリート
def tb_sql_delete(table_name: str, where_dict: dict = None):
    if where_dict is None:
        where_dict = {}
    pram = db_conn_linux()
    try:
        pgdb = psycopg2.connect(pram["sql_pram"])
        cur = pgdb.cursor()
        if where_dict:
            where_clauses = []
            params = []
            for col, val in where_dict.items():
                # 値が list / tuple / set の場合 → IN句
                if isinstance(val, (list, tuple, set)):
                    if not val:
                        # 空リストは条件不成立にする（全削除防止）
                        where_clauses.append("1=0")
                    else:
                        placeholders = ",".join(["%s"] * len(val))
                        where_clauses.append(f"{col} IN ({placeholders})")
                        params.extend(val)
                else:
                    where_clauses.append(f"{col} = %s")
                    params.append(val)
            where_clause = " AND ".join(where_clauses)
            sql = f"DELETE FROM {table_name} WHERE {where_clause}"
            cur.execute(sql, params)
        else:
            # 条件なし → 全削除
            cur.execute(f"TRUNCATE TABLE {table_name}")
        pgdb.commit()
        cur.close()
        pgdb.close()
        return "OK"
    except Exception as ex:
        ans = error_proc_linux(contents=str(ex), er_code="ER004", end_process="return")
        return ans

# dataframeからバルクインサート（proc_type:insert）、バルクアップデート（proc_type:update）、バルクアップサート（proc_type:upsert）
def df_bulk_executor(df: pd.DataFrame, table_name: str, proc_type: str="insert", up_search_columns: list=None,
                     update_columns: list=None, col_lst_int=None, col_lst_float=None, col_lst_date=None,
                     chunk_size: int = 10000):
    def to_int_or_none(val):
        try:
            # 空白や空文字をNoneに
            if pd.isna(val) or str(val).strip() == '':
                return None
            # 数値文字列やfloatをintに変換
            return int(float(val))
        except (ValueError, TypeError):
            return None

    try:
        if df.empty:
            return "No data to process"
        if col_lst_date is None:
            col_lst_date = []
        if col_lst_float is None:
            col_lst_float = []
        if col_lst_int is None:
            col_lst_int = []
        for col in col_lst_int:
            if col in df.columns:
                df[col] = df[col].replace({np.nan: None})
                df[col] = df[col].replace({"nan": None})
                df[col] = df[col].replace({"": None})
                # df[col] = df[col].apply(to_int_or_none)
        for col in col_lst_float:
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors='coerce')  # 浮動小数点型に変換
                df[col] = df[col].replace({np.nan: None})
        for col in col_lst_date:
            if col in df.columns:
                df[col] = pd.to_datetime(df[col], errors='coerce')  # 日付型に変換
                df[col] = df[col].replace({np.nan: None})
    except Exception as ex:
        ans = error_proc_linux(contents=str(ex), er_code="ER013", end_process="return")
        return ans
    try:
        engines = db_conn_linux()
    except Exception as ex:
        ans = error_proc_linux(contents=str(ex), er_code="ER024", end_process="return")
        return ans
    df = df.replace("", None)
    columns = list(df.columns)
    values = df.values.tolist()
    proc_type = proc_type.lower()
    if proc_type == "insert":
        sql = f"INSERT INTO {table_name} ({', '.join(columns)}) VALUES %s"
    elif proc_type == "update":
        if not up_search_columns or not update_columns:
            raise ValueError("update mode requires both up_search_columns and update_columns")
        all_columns = up_search_columns + update_columns
        casted_columns = []
        for col in all_columns:
            if col in col_lst_date:
                # PostgreSQLのDATE型またはTIMESTAMP型へキャスト
                casted_columns.append(f"{col}::date")
            else:
                casted_columns.append(col)
        set_clause = ", ".join([f"{col} = data.{col}" for col in update_columns])
        join_condition = " AND ".join([f"t.{col} = data.{col}" for col in up_search_columns])
        sql = f"""
                UPDATE {table_name} AS t
                SET {set_clause}
                FROM (VALUES %s) AS data({', '.join(casted_columns)})
                WHERE {join_condition}
            """
        values = [tuple(row) for row in df[all_columns].itertuples(index=False, name=None)]
    elif proc_type == "upsert":
        if up_search_columns is None:
            up_search_columns = []
        if update_columns is None:
            update_columns = [col for col in columns if col not in up_search_columns]
        sql = f"""
            INSERT INTO {table_name} ({', '.join(columns)})
            VALUES %s
            ON CONFLICT ({', '.join(up_search_columns)}) DO UPDATE
            SET {', '.join([f"{col}=EXCLUDED.{col}" for col in update_columns])}
        """
    else:
        ans = error_proc_linux(contents="", er_code="ER001", end_process="return")
        return ans
    try:
        with psycopg2.connect(engines["sql_pram"]) as conn:
            with conn.cursor() as cur:
                for i in range(0, len(values), chunk_size):
                    chunk = values[i:i + chunk_size]
                    if proc_type == "update":
                        template = "(" + ", ".join(["%s"] * len(all_columns)) + ")"
                        execute_values(cur, sql, chunk, template=template)
                    else:
                        execute_values(cur, sql, chunk)
            conn.commit()
    except Exception as ex:
        ans = error_proc_linux(contents=str(ex), er_code="ER004", end_process="return")
        return ans
    return "OK"

# dataframe高速読み込み_SQL_並列処理
# text_match_conditionsはstart_前方一致、center_中間一致、end_後方一致、comp_完全一致、wildcard_ワイルドカード、not_start・not_end・not_center・not_comp_一致しない
def df_read_sql_con(table_name: str, columns: str = '*', database: str = "main", text_dct_where=None,
                    text_match_conditions=None, number_dct_where=None, number_op_lst=None, start_time_dct_where=None,
                    end_time_dct_where=None, sort_dct: dict=None, fillna_execution: bool=False, row_count: bool=False,
                    unique_column: str=""):
    try:
        engines = db_conn_linux()
    except Exception as ex:
        error_proc_linux(contents=str(ex), er_code="ER024", end_process="return")
        return pd.DataFrame()
    engine = engines.get(database)
    conn_str = engines["sql_pram"]
    if columns == '':
        columns = '*'

    # WHERE句構築
    def build_where_clause():
        clause_parts, values, pram_values = [], [], []
        pram = None
        if text_dct_where:
            for i, (k, v) in enumerate(text_dct_where.items()):
                if v not in ("", None):
                    if text_match_conditions is not None:
                        if text_match_conditions[k] == "not_start" or text_match_conditions[k] == "not_end" or text_match_conditions[k] == "not_center" or text_match_conditions[k] == "not_comp":
                            clause_parts.append(f"{k} NOT ILIKE %s")
                        else:
                            clause_parts.append(f"{k} ILIKE %s")
                    else:
                        clause_parts.append(f"{k} ILIKE %s")
                    if v.startswith("@"):
                        like_pattern = "" + v[1:]
                        values.append(f"{like_pattern}")
                    else:
                        if text_match_conditions is not None:
                            if text_match_conditions[k] == "start" or text_match_conditions[k] == "not_start":
                                values.append(f"{v}%")
                            elif text_match_conditions[k] == "center" or text_match_conditions[k] == "not_center":
                                values.append(f"%{v}%")
                            elif text_match_conditions[k] == "end" or text_match_conditions[k] == "not_end":
                                values.append(f"%{v}")
                            elif text_match_conditions[k] == "wildcard":
                                if "*" in v:
                                    like_pattern = v.replace("*", "%")
                                    values.append(f"{like_pattern}")
                                else:
                                    values.append(f"%{v}%")
                            else:
                                values.append(f"{v}")
                        else:
                            values.append(f"%{v}%")
                    if pram is None:
                        if v.startswith("@"):
                            like_pattern = "" + v[1:]
                            pram = (f"{like_pattern}",)
                        else:
                            if text_match_conditions is not None:
                                if text_match_conditions[k] == "start" or text_match_conditions[k] == "not_start":
                                    pram = (f"{v}%",)
                                elif text_match_conditions[k] == "center" or text_match_conditions[k] == "not_center":
                                    pram = (f"%{v}%",)
                                elif text_match_conditions[k] == "end" or text_match_conditions[k] == "not_end":
                                    pram = (f"%{v}",)
                                elif text_match_conditions[k] == "wildcard":
                                    if "*" in v:
                                        like_pattern = v.replace("*", "%")
                                        pram = (f"{like_pattern}",)
                                    else:
                                        pram = (f"%{v}%",)
                                else:
                                    pram = (f"{v}",)
                            else:
                                pram = (f"%{v}%",)
                    else:
                        if v.startswith("@"):
                            like_pattern = "" + v[1:]
                            pram = pram + (f"{like_pattern}",)
                        else:
                            if text_match_conditions is not None:
                                if text_match_conditions[k] == "start" or text_match_conditions[k] == "not_start":
                                    pram = pram + (f"{v}%",)
                                elif text_match_conditions[k] == "center" or text_match_conditions[k] == "not_center":
                                    pram = pram + (f"%{v}%",)
                                elif text_match_conditions[k] == "end" or text_match_conditions[k] == "not_end":
                                    pram = pram + (f"%{v}",)
                                elif text_match_conditions[k] == "wildcard":
                                    if "*" in v:
                                        like_pattern = v.replace("*", "%")
                                        pram = pram + (f"{like_pattern}",)
                                    else:
                                        pram = pram + (f"%{v}%",)
                                else:
                                    pram = pram + (f"{v}",)
                            else:
                                pram = pram + (f"%{v}%",)
        if number_dct_where and number_op_lst:
            for i, ((k, v), op) in enumerate(zip(number_dct_where.items(), number_op_lst)):
                if v not in ("", None):
                    try:
                        if "." in str(v):
                            cast_type = "FLOAT"
                            converted_val = float(v)
                        else:
                            cast_type = "INTEGER"
                            converted_val = int(v)
                    except ValueError:
                        continue
                    clause_parts.append(f"CAST({k} AS {cast_type}) {op} %s")
                    values.append(converted_val)
                    if pram is None:
                        pram = (converted_val,)
                    else:
                        pram = pram + (converted_val,)
        if start_time_dct_where:
            for i, (k, v) in enumerate(start_time_dct_where.items()):
                if v not in ("", None):
                    clause_parts.append(f"{k} >= %s")
                    date_object = datetime.datetime.strptime(v, "%Y-%m-%d").date()
                    values.append(date_object)
                    if pram is None:
                        pram = (date_object,)
                    else:
                        pram = pram + (date_object,)
        if end_time_dct_where:
            for i, (k, v) in enumerate(end_time_dct_where.items()):
                if v not in ("", None):
                    clause_parts.append(f"{k} <= %s")
                    date_object = datetime.datetime.strptime(v, "%Y-%m-%d").date()
                    values.append(date_object)
                    if pram is None:
                        pram = (date_object,)
                    else:
                        pram = pram + (date_object,)
        if pram is not None:
            pram_values.append(pram)
        return " AND ".join(clause_parts), values, pram_values

    # 件数チェックとユーザー確認
    def row_count_check():
        if database == "main":
            query = f"SELECT COUNT(*) FROM {table_name}" + (f" WHERE {where_clause}" if where_clause else "")
            with psycopg2.connect(conn_str) as conn, conn.cursor() as cur:
                cur.execute(query, values)
                total = cur.fetchone()[0]
            if row_count:
                if total >= 10000:
                    total = f"{total:,}"
                    msg = f"表示件数が「{total}」件あります。\n処理に時間がかかる可能性がありますが、続けますか？"
                    return True
            return True
        else:
            return True

    # チャンクサイズ推定とオフセット生成
    def estimate_chunks():
        with engine.connect() as con:
            if database == "main":
                test_df = pd.read_sql_query(f"SELECT * FROM {table_name} LIMIT 1", con=con)
            else:
                test_df = pd.read_sql_query(f"SELECT * FROM {table_name} WHERE ROWNUM <= 1", con=con)
            row_size = test_df.memory_usage(deep=True).sum()
            query = f"SELECT COUNT(*) FROM {table_name}"
            if where_clause:
                query += (f" WHERE {where_clause}" if where_clause else "")
            total_rows = pd.read_sql_query(query, con=con, params=pram_values).iloc[0, 0]
        avail_mem = psutil.virtual_memory().available
        safe_mem = avail_mem * 0.75
        # CPUとバランスの取れたチャンク数を求める（例：コア数×4）
        num_cores = max(1, psutil.cpu_count(logical=True) - 2)
        desired_chunks = num_cores * 4
        # 行数ベースでチャンクサイズを決定
        chunk_size_by_mem = safe_mem // row_size
        if total_rows == 0:
            chunk_size = min(1, chunk_size_by_mem, 100_000)
        else:
            chunk_size = min(math.ceil(total_rows / desired_chunks), chunk_size_by_mem, 100_000)
        return list(range(0, total_rows, chunk_size)), chunk_size

    # チャンクごとのデータ取得
    def fetch_chunk(offset):
        with engine.connect() as con:
            if database == "main":
                query = f"SELECT {columns} FROM {table_name}"
                if where_clause:
                    query += f" WHERE {where_clause}"
                if unique_column != "":
                    query += f" ORDER BY {unique_column}"
                query += f" LIMIT {chunk_size} OFFSET {offset}"
                return pd.read_sql_query(query, con=con, params=pram_values)
            else:
                query = f"SELECT {columns} FROM (SELECT t.*, ROWNUM rnum FROM {table_name} t WHERE ROWNUM <= {offset + chunk_size}) WHERE rnum > {offset}"
                return pd.read_sql_query(text(query), con=con)

    # DataFrameの最適化
    def optimize_dataframe(df):
        float_cols = df.select_dtypes(include=['float64']).columns
        for col in float_cols:
            df[col] = df[col].astype('float32')
        int_cols = df.select_dtypes(include=['int64', 'Int64']).columns
        for col in int_cols:
            if df[col].isnull().any():
                s = df[col].astype('float32')
            else:
                s = df[col]
            col_min, col_max = s.min(), s.max()
            for dtype in [np.int8, np.int16, np.int32, np.int64]:
                if np.iinfo(dtype).min <= col_min <= col_max <= np.iinfo(dtype).max:
                    df[col] = s.astype(dtype)
                    break
        return df

    # データ型を保持したまま欠損値空白
    def column_dtype_retention_fillna(df):
        # fillna用のデフォルト値（dtypeごとに定義）
        fill_values = {
            'int64': 0,
            'float64': 0.0,
            'object': '',  # 文字列列
            'bool': False,
            'datetime64[ns]': pd.Timestamp('1970-01-01')
        }
        # 各列の dtype に応じて fillna を適用
        for col in df.columns:
            dtype = str(df[col].dtype)
            if dtype in fill_values:
                df[col] = df[col].fillna(fill_values[dtype])
        return df

    # 実行フロー
    where_clause, values, pram_values = build_where_clause()
    if not row_count_check():
        return pd.DataFrame()
    offsets, chunk_size = estimate_chunks()
    if not offsets:
        return pd.DataFrame()
    with concurrent.futures.ThreadPoolExecutor(max_workers=max(1, psutil.cpu_count(logical=True) - 2)) as executor:
        result_chunks = list(executor.map(fetch_chunk, offsets))
    result_chunks = [df for df in result_chunks if not df.empty]
    if result_chunks:
        full_df = pd.concat(result_chunks, ignore_index=True)
        if sort_dct is not None:
            full_df = full_df.sort_values(by=list(sort_dct.keys()), ascending=list(sort_dct.values()))
        if fillna_execution:
            full_df = full_df.infer_objects(copy=False)
            full_df = column_dtype_retention_fillna(full_df)
        full_df = optimize_dataframe(full_df)
        full_df = full_df.reset_index(drop=True)
    else:
        full_df = pd.DataFrame()
    return full_df

# 指定の列の値を英数字は半角、ひらがなカタカナは全角に変換_df['A'] = df['A'].apply(convert_to_proper_width)
def convert_to_proper_width(val_text):
    # 英数字を半角に、カタカナを全角に、ひらがなも全角にする
    converted_text = jaconv.h2z(jaconv.z2h(val_text, kana=False, ascii=True, digit=True), ascii=False, digit=False)
    return converted_text

# google_APIオープン_Gmail
def api_google_gmail_linux():
    addr = file_keep_addr(keep_name="Tokenファイル_linux")
    # 認証とサービスの設定
    SCOPES = ['https://www.googleapis.com/auth/drive', 'https://www.googleapis.com/auth/gmail.modify',
              'https://www.googleapis.com/auth/spreadsheets', 'https://www.googleapis.com/auth/drive.metadata.readonly']
    try:
        creds = None
        if os.path.exists(addr + r'/token.json'):
            creds = Credentials.from_authorized_user_file(addr + r'/token.json', SCOPES)
        if not creds or not creds.valid:
            if creds and creds.expired and creds.refresh_token:
                creds.refresh(Request())
            else:
                flow = InstalledAppFlow.from_client_secrets_file(addr + r'/credentials.json', SCOPES)
                creds = flow.run_local_server(port=0)
            file = addr + r'/token.json'
            with open(file, 'w') as token:
                token.write(creds.to_json())
    except Exception as ex:
        proc = error_proc_linux(contents=str(ex), er_code="ER014", end_process="return")
        return proc
    try:
        # Gmail APIサービスの構築
        service = build('gmail', 'v1', credentials=creds)
        return service
    except HttpError as error:
        proc = error_proc_linux(contents=str(error), er_code="ER005", end_process="return")
        return proc

# メール添付ファイル保存_Gmail
def gmail_file_down_linux(service: object, user: str, label_id: str, down_dir: str):
    try:
        # 指定されたラベルのメールを取得
        results = service.users().messages().list(userId=user, labelIds=label_id).execute()
        messages = results.get('messages', [])
        if not messages:
            return
        for message in messages:
            msg_id = message['id']
            msg = service.users().messages().get(userId=user, id=msg_id).execute()
            # メッセージのパーツを調べて、添付ファイルがあれば保存
            for part in msg['payload'].get('parts', []):
                if 'filename' in part and part['filename']:
                    filename = part['filename']
                    if 'data' in part['body']:
                        data = part['body']['data']
                    else:
                        att_id = part['body']['attachmentId']
                        att = service.users().messages().attachments().get(userId=user, messageId=msg_id, id=att_id).execute()
                        data = att['data']
                    file_data = base64.urlsafe_b64decode(data.encode('UTF-8'))
                    path = os.path.join(down_dir, filename)
                    with open(path, 'wb') as f:
                        f.write(file_data)
            # メールを削除（ゴミ箱）
            service.users().messages().trash(userId=user, id=msg_id).execute()
        return "OK"
    except HttpError as error:
        proc = error_proc_linux(contents=str(error), er_code="ER005", end_process="return")
        return proc

# メール送信
def mail_send_proc(templates_no: int, signature_no: int, attachment_l: list, plus_text: str, to_l: list,
                   cc_l: list, bcc_l: list, send_type:str="system"):  # メールテンプレ、署名、対象カラム、添付、追加テキスト　　送信タイプ:material, consumables, parts, system
    def is_valid_email(email):
        pattern = r"^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$"
        return re.match(pattern, email) is not None

    table_name_send_text = 't_automatic_processing.mail_auto_send_text'
    table_name_signature = 't_automatic_processing.mail_signature'
    table_name_system = 'm_system.system_pram'
    col_l_send_text = ''
    col_l_signature = ''
    col_l_system = ''
    df_send_text = df_read_sql_con(table_name=table_name_send_text, columns=col_l_send_text)
    df_send_signature = df_read_sql_con(table_name=table_name_signature, columns=col_l_signature)
    df_system = df_read_sql_con(table_name=table_name_system, columns=col_l_system, fillna_execution=True)
    pram = db_conn_linux()
    service = api_google_gmail_linux()
    if service == "NG":
        return service
    if send_type == "system":
        ans = df_system[(df_system['pram_name'] == "mail_send_system")]
        for r in ans.itertuples():
            if r.pram_1 != "":
                cc_l.append(str(r.pram_1))
            if r.pram_2 != "":
                cc_l.append(str(r.pram_2))
            if r.pram_3 != "":
                cc_l.append(str(r.pram_3))
            if r.pram_4 != "":
                cc_l.append(str(r.pram_4))
            if r.pram_5 != "":
                cc_l.append(str(r.pram_5))
            if r.pram_6 != "":
                cc_l.append(str(r.pram_6))
            if r.pram_7 != "":
                cc_l.append(str(r.pram_7))
            if r.pram_8 != "":
                cc_l.append(str(r.pram_8))
            if r.pram_9 != "":
                cc_l.append(str(r.pram_9))
            if r.pram_10 != "":
                cc_l.append(str(r.pram_10))
    elif send_type == "material":
        ans = df_system[(df_system['pram_name'] == "mail_send_system")]
        for r in ans.itertuples():
            if r.pram_1 != "":
                cc_l.append(str(r.pram_1))
            if r.pram_2 != "":
                cc_l.append(str(r.pram_2))
            if r.pram_3 != "":
                cc_l.append(str(r.pram_3))
            if r.pram_4 != "":
                cc_l.append(str(r.pram_4))
            if r.pram_5 != "":
                cc_l.append(str(r.pram_5))
            if r.pram_6 != "":
                cc_l.append(str(r.pram_6))
            if r.pram_7 != "":
                cc_l.append(str(r.pram_7))
            if r.pram_8 != "":
                cc_l.append(str(r.pram_8))
            if r.pram_9 != "":
                cc_l.append(str(r.pram_9))
            if r.pram_10 != "":
                cc_l.append(str(r.pram_10))
        ans = df_system[(df_system['pram_name'] == "mail_send_material")]
        for r in ans.itertuples():
            if r.pram_1 != "":
                cc_l.append(str(r.pram_1))
            if r.pram_2 != "":
                cc_l.append(str(r.pram_2))
            if r.pram_3 != "":
                cc_l.append(str(r.pram_3))
            if r.pram_4 != "":
                cc_l.append(str(r.pram_4))
            if r.pram_5 != "":
                cc_l.append(str(r.pram_5))
            if r.pram_6 != "":
                cc_l.append(str(r.pram_6))
            if r.pram_7 != "":
                cc_l.append(str(r.pram_7))
            if r.pram_8 != "":
                cc_l.append(str(r.pram_8))
            if r.pram_9 != "":
                cc_l.append(str(r.pram_9))
            if r.pram_10 != "":
                cc_l.append(str(r.pram_10))
    elif send_type == "consumables":
        ans = df_system[(df_system['pram_name'] == "mail_send_system")]
        for r in ans.itertuples():
            if r.pram_1 != "":
                cc_l.append(str(r.pram_1))
            if r.pram_2 != "":
                cc_l.append(str(r.pram_2))
            if r.pram_3 != "":
                cc_l.append(str(r.pram_3))
            if r.pram_4 != "":
                cc_l.append(str(r.pram_4))
            if r.pram_5 != "":
                cc_l.append(str(r.pram_5))
            if r.pram_6 != "":
                cc_l.append(str(r.pram_6))
            if r.pram_7 != "":
                cc_l.append(str(r.pram_7))
            if r.pram_8 != "":
                cc_l.append(str(r.pram_8))
            if r.pram_9 != "":
                cc_l.append(str(r.pram_9))
            if r.pram_10 != "":
                cc_l.append(str(r.pram_10))
        ans = df_system[(df_system['pram_name'] == "mail_send_consumables")]
        for r in ans.itertuples():
            if r.pram_1 != "":
                cc_l.append(str(r.pram_1))
            if r.pram_2 != "":
                cc_l.append(str(r.pram_2))
            if r.pram_3 != "":
                cc_l.append(str(r.pram_3))
            if r.pram_4 != "":
                cc_l.append(str(r.pram_4))
            if r.pram_5 != "":
                cc_l.append(str(r.pram_5))
            if r.pram_6 != "":
                cc_l.append(str(r.pram_6))
            if r.pram_7 != "":
                cc_l.append(str(r.pram_7))
            if r.pram_8 != "":
                cc_l.append(str(r.pram_8))
            if r.pram_9 != "":
                cc_l.append(str(r.pram_9))
            if r.pram_10 != "":
                cc_l.append(str(r.pram_10))
    elif send_type == "parts":
        ans = df_system[(df_system['pram_name'] == "mail_send_system")]
        for r in ans.itertuples():
            if r.pram_1 != "":
                cc_l.append(str(r.pram_1))
            if r.pram_2 != "":
                cc_l.append(str(r.pram_2))
            if r.pram_3 != "":
                cc_l.append(str(r.pram_3))
            if r.pram_4 != "":
                cc_l.append(str(r.pram_4))
            if r.pram_5 != "":
                cc_l.append(str(r.pram_5))
            if r.pram_6 != "":
                cc_l.append(str(r.pram_6))
            if r.pram_7 != "":
                cc_l.append(str(r.pram_7))
            if r.pram_8 != "":
                cc_l.append(str(r.pram_8))
            if r.pram_9 != "":
                cc_l.append(str(r.pram_9))
            if r.pram_10 != "":
                cc_l.append(str(r.pram_10))
        ans = df_system[(df_system['pram_name'] == "mail_send_parts")]
        for r in ans.itertuples():
            if r.pram_1 != "":
                cc_l.append(str(r.pram_1))
            if r.pram_2 != "":
                cc_l.append(str(r.pram_2))
            if r.pram_3 != "":
                cc_l.append(str(r.pram_3))
            if r.pram_4 != "":
                cc_l.append(str(r.pram_4))
            if r.pram_5 != "":
                cc_l.append(str(r.pram_5))
            if r.pram_6 != "":
                cc_l.append(str(r.pram_6))
            if r.pram_7 != "":
                cc_l.append(str(r.pram_7))
            if r.pram_8 != "":
                cc_l.append(str(r.pram_8))
            if r.pram_9 != "":
                cc_l.append(str(r.pram_9))
            if r.pram_10 != "":
                cc_l.append(str(r.pram_10))
    to_l = list(filter(lambda x: x.strip(), to_l))
    cc_l = list(filter(lambda x: x.strip(), cc_l))
    bcc_l = list(filter(lambda x: x.strip(), bcc_l))
    # メールアドレスフォーマットチェック
    ng_addr_l = []
    to = []
    for email in to_l:  # 受信者のメールアドレスに置き換えてください
        email = email.strip()
        if is_valid_email(email):
            to.append(email)
        else:
            ng_addr_l.append(email)
    cc = []
    for email in cc_l:  # CCのメールアドレスに置き換えてください
        email = email.strip()
        if is_valid_email(email):
            cc.append(email)
        else:
            ng_addr_l.append(email)
    bcc = []
    for email in bcc_l:  # BCCのメールアドレスに置き換えてください
        email = email.strip()
        if is_valid_email(email):
            bcc.append(email)
        else:
            ng_addr_l.append(email)
    if len(to_l) == 0 and len(cc_l) == 0 and len(bcc_l) == 0:
        pgdb = psycopg2.connect(pram["sql_pram"])
        cur = pgdb.cursor()
        col_l = ["host_name", "ip_address", "time", "content", "script", "traceback"]
        table_name = "m_system.log_error"
        sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
        t_l = [getpass.getuser(), socket.gethostbyname(socket.gethostname()), datetime.datetime.now(),
               "メール送信", str(__file__), "メールの宛先がありません"]
        cur.execute(sql, t_l)
        pgdb.commit()
        cur.close()
        pgdb.close()
        return "NG"
    df_ans = df_send_text[(df_send_text['to_use'] == templates_no)]
    subject = df_ans['subject'].iloc[0]
    txt = df_ans['mail_text'].iloc[0]
    df_ans = df_send_signature[(df_send_signature['no'] == signature_no)]
    signature = df_ans['signature'].iloc[0]
    body = txt + "\n\n" + plus_text + "\n\n\n" + signature
    file_paths = []
    if attachment_l is not None:
        file_paths = attachment_l  # 添付ファイルのパスをリストで指定してください
    # メールの作成
    if len(ng_addr_l) == 0:
        message = MIMEMultipart()
        message['to'] = ", ".join(to)
        message['cc'] = ", ".join(cc)
        message['bcc'] = ", ".join(bcc)
        message['subject'] = subject
        msg = MIMEText(body)
        message.attach(msg)
        # ファイルの添付
        for file_path in file_paths:
            if file_path:
                with open(file_path, 'rb') as f:
                    mime_base = MIMEBase('application', 'octet-stream')
                    mime_base.set_payload(f.read())
                    encoders.encode_base64(mime_base)
                    mime_base.add_header('Content-Disposition', f'attachment; filename={os.path.basename(file_path)}')
                    message.attach(mime_base)
        raw_message = base64.urlsafe_b64encode(message.as_bytes()).decode()
        raw_message = {'raw': raw_message}
        # メールの送信
        send_message = service.users().messages().send(userId="me", body=raw_message).execute()
        print(f"Message Id: {send_message['id']}")
        return "OK"
    else:
        ans = df_system[(df_system['pram_name'] == "mail_send_system")]
        to_l = []
        for r in ans.itertuples():
            if r.pram_1 != "":
                to_l.append(str(r.pram_1))
            if r.pram_2 != "":
                to_l.append(str(r.pram_2))
            if r.pram_3 != "":
                to_l.append(str(r.pram_3))
            if r.pram_4 != "":
                to_l.append(str(r.pram_4))
            if r.pram_5 != "":
                to_l.append(str(r.pram_5))
            if r.pram_6 != "":
                to_l.append(str(r.pram_6))
            if r.pram_7 != "":
                to_l.append(str(r.pram_7))
            if r.pram_8 != "":
                to_l.append(str(r.pram_8))
            if r.pram_9 != "":
                to_l.append(str(r.pram_9))
            if r.pram_10 != "":
                to_l.append(str(r.pram_10))
        body = "下記のメールアドレスのフォーマット（構文）が正しくありません。\nマスターに登録されているアドレスを確認してください\n\n"
        for val in ng_addr_l:
            body += str(val) + "\n"
        message = MIMEMultipart()
        message['to'] = ", ".join(to_l)
        message['subject'] = "メールアドレス、フォーマットエラー"
        msg = MIMEText(body)
        message.attach(msg)
        raw_message = base64.urlsafe_b64encode(message.as_bytes()).decode()
        raw_message = {'raw': raw_message}
        # メールの送信
        send_message = service.users().messages().send(userId="me", body=raw_message).execute()
        print(f"Message Id: {send_message['id']}")
        pram = db_conn_linux()
        pgdb = psycopg2.connect(pram["sql_pram"])
        cur = pgdb.cursor()
        col_l = ["host_name", "ip_address", "time", "content", "script", "traceback"]
        table_name = "m_system.log_error"
        sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
        ex = "メールアドレス、フォーマットエラー"
        t_l = [getpass.getuser(), socket.gethostbyname(socket.gethostname()), datetime.datetime.now(), str(ex),
               str(__file__), str(traceback.format_exc())]
        cur.execute(sql, t_l)
        pgdb.commit()
        cur.close()
        return "NG"

# メール送信_Gmail　　メールテンプレ、署名、対象カラム、添付、追加テキスト
def mail_send_proc_linux(templates_no: int, signature_no: int, col_name: str, attachment_l: list, plus_text: str):
    def is_valid_email(email):
        pattern = r"^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$"
        return re.match(pattern, email) is not None

    table_name_addr = 'm_code.address_list'
    table_name_send_text = 't_automatic_processing.mail_auto_send_text'
    table_name_signature = 't_automatic_processing.mail_signature'
    col_l_addr = ''
    col_l_send_text = ''
    col_l_signature = ''
    df_addr = df_read_sql_con(table_name=table_name_addr, columns=col_l_addr)
    df_send_text = df_read_sql_con(table_name=table_name_send_text, columns=col_l_send_text)
    df_send_signature = df_read_sql_con(table_name=table_name_signature, columns=col_l_signature)
    pram = db_conn_linux()
    service = api_google_gmail_linux()
    if service == "NG":
        return service
    # 送信先取得
    to_l = []
    cc_l = []
    bcc_l = []
    df_ans = df_addr[(df_addr[col_name] == "to")]
    for r in df_ans.itertuples():
        to_l.append(str(r.mail_address))
    df_ans = df_addr[(df_addr[col_name] == "cc")]
    for r in df_ans.itertuples():
        cc_l.append(str(r.mail_address))
    df_ans = df_addr[(df_addr[col_name] == "bcc")]
    for r in df_ans.itertuples():
        bcc_l.append(str(r.mail_address))
    to_l = list(filter(lambda x: x.strip(), to_l))
    cc_l = list(filter(lambda x: x.strip(), cc_l))
    bcc_l = list(filter(lambda x: x.strip(), bcc_l))
    # メールアドレスフォーマットチェック
    ng_addr_l = []
    to = []
    for email in to_l:  # 受信者のメールアドレスに置き換えてください
        email = email.strip()
        if is_valid_email(email):
            to.append(email)
        else:
            ng_addr_l.append(email)
    cc = []
    for email in cc_l:  # CCのメールアドレスに置き換えてください
        email = email.strip()
        if is_valid_email(email):
            cc.append(email)
        else:
            ng_addr_l.append(email)
    bcc = []
    for email in bcc_l:  # BCCのメールアドレスに置き換えてください
        email = email.strip()
        if is_valid_email(email):
            bcc.append(email)
        else:
            ng_addr_l.append(email)
    if len(to_l) == 0 and len(cc_l) == 0 and len(bcc_l) == 0:
        pgdb = psycopg2.connect(pram["sql_pram"])
        cur = pgdb.cursor()
        col_l = ["host_name", "ip_address", "time", "content", "script", "traceback"]
        table_name = "m_system.log_error"
        sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
        t_l = [getpass.getuser(), socket.gethostbyname(socket.gethostname()), datetime.datetime.now(),
               "メール送信", str(__file__), "メールの宛先がありません"]
        cur.execute(sql, t_l)
        pgdb.commit()
        cur.close()
        pgdb.close()
        return "NG"
    df_ans = df_send_text[(df_send_text['to_use'] == templates_no)]
    subject = df_ans['subject'].iloc[0]
    txt = df_ans['mail_text'].iloc[0]
    df_ans = df_send_signature[(df_send_signature['no'] == signature_no)]
    signature = df_ans['signature'].iloc[0]
    body = txt + "\n\n" + plus_text + "\n\n\n" + signature
    file_paths = []
    if attachment_l is not None:
        file_paths = attachment_l  # 添付ファイルのパスをリストで指定してください
    # メールの作成
    if len(ng_addr_l) == 0:
        message = MIMEMultipart()
        message['to'] = ", ".join(to)
        message['cc'] = ", ".join(cc)
        message['bcc'] = ", ".join(bcc)
        message['subject'] = subject
        msg = MIMEText(body)
        message.attach(msg)
        # ファイルの添付
        for file_path in file_paths:
            if file_path:
                with open(file_path, 'rb') as f:
                    mime_base = MIMEBase('application', 'octet-stream')
                    mime_base.set_payload(f.read())
                    encoders.encode_base64(mime_base)
                    mime_base.add_header('Content-Disposition', f'attachment; filename={os.path.basename(file_path)}')
                    message.attach(mime_base)
        raw_message = base64.urlsafe_b64encode(message.as_bytes()).decode()
        raw_message = {'raw': raw_message}
        # メールの送信
        send_message = service.users().messages().send(userId="me", body=raw_message).execute()
        print(f"Message Id: {send_message['id']}")
        return "OK"
    else:
        df_addr['mail_send_auto_system'] = df_addr['mail_send_auto_system'].fillna("")
        df_ans = df_addr[(df_addr['mail_send_auto_system'] != "")]
        to_l = []
        for r in df_ans.itertuples():
            to_l.append(str(r.mail_address))
        body = "下記のメールアドレスのフォーマット（構文）が正しくありません。\nマスターに登録されているアドレスを確認してください\n\n"
        for val in ng_addr_l:
            body += str(val) + "\n"
        message = MIMEMultipart()
        message['to'] = ", ".join(to_l)
        message['subject'] = "メールアドレス、フォーマットエラー"
        msg = MIMEText(body)
        message.attach(msg)
        raw_message = base64.urlsafe_b64encode(message.as_bytes()).decode()
        raw_message = {'raw': raw_message}
        # メールの送信
        send_message = service.users().messages().send(userId="me", body=raw_message).execute()
        print(f"Message Id: {send_message['id']}")
        pram = db_conn_linux()
        pgdb = psycopg2.connect(pram["sql_pram"])
        cur = pgdb.cursor()
        col_l = ["host_name", "ip_address", "time", "content", "script", "traceback"]
        table_name = "m_system.log_error"
        sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
        ex = "メールアドレス、フォーマットエラー"
        t_l = [getpass.getuser(), socket.gethostbyname(socket.gethostname()), datetime.datetime.now(), str(ex),
               str(__file__), str(traceback.format_exc())]
        cur.execute(sql, t_l)
        pgdb.commit()
        cur.close()
        return "NG"

# メール送信_Gmail_専用請求書
def mail_send_proc_invoice_linux(templates_no: int, signature_no: int, attachment_l: list, plus_text: str,
                                 to_l: list, cc_l: list, bcc_l: list):  # メールテンプレ、署名、対象カラム、添付、追加テキスト
    def is_valid_email(email):
        pattern = r"^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$"
        return re.match(pattern, email) is not None

    table_name_addr = 'm_code.address_list'
    table_name_send_text = 't_automatic_processing.mail_auto_send_text'
    table_name_signature = 't_automatic_processing.mail_signature'
    col_l_addr = ''
    col_l_send_text = ''
    col_l_signature = ''
    df_addr = df_read_sql_con(table_name=table_name_addr, columns=col_l_addr)
    df_send_text = df_read_sql_con(table_name=table_name_send_text, columns=col_l_send_text)
    df_send_signature = df_read_sql_con(table_name=table_name_signature, columns=col_l_signature)
    pram = db_conn_linux()
    service = api_google_gmail_linux()
    if service == "NG":
        return service
    to_l = list(filter(lambda x: x.strip(), to_l))
    cc_l = list(filter(lambda x: x.strip(), cc_l))
    bcc_l = list(filter(lambda x: x.strip(), bcc_l))
    # メールアドレスフォーマットチェック
    ng_addr_l = []
    to = []
    for email in to_l:  # 受信者のメールアドレスに置き換えてください
        email = email.strip()
        if is_valid_email(email):
            to.append(email)
        else:
            ng_addr_l.append(email)
    cc = []
    for email in cc_l:  # CCのメールアドレスに置き換えてください
        email = email.strip()
        if is_valid_email(email):
            cc.append(email)
        else:
            ng_addr_l.append(email)
    bcc = []
    for email in bcc_l:  # BCCのメールアドレスに置き換えてください
        email = email.strip()
        if is_valid_email(email):
            bcc.append(email)
        else:
            ng_addr_l.append(email)
    if len(to_l) == 0 and len(cc_l) == 0 and len(bcc_l) == 0:
        pgdb = psycopg2.connect(pram["sql_pram"])
        cur = pgdb.cursor()
        col_l = ["host_name", "ip_address", "time", "content", "script", "traceback"]
        table_name = "m_system.log_error"
        sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
        t_l = [getpass.getuser(), socket.gethostbyname(socket.gethostname()), datetime.datetime.now(),
               "メール送信_専用請求書", str(__file__), "メールの宛先がありません"]
        cur.execute(sql, t_l)
        pgdb.commit()
        cur.close()
        pgdb.close()
        return "NG"
    df_ans = df_send_text[(df_send_text['to_use'] == templates_no)]
    subject = df_ans['subject'].iloc[0]
    txt = df_ans['mail_text'].iloc[0]
    df_ans = df_send_signature[(df_send_signature['no'] == signature_no)]
    signature = df_ans['signature'].iloc[0]
    body = txt + "\n\n" + plus_text + "\n\n\n" + signature
    file_paths = []
    if attachment_l is not None:
        file_paths = attachment_l  # 添付ファイルのパスをリストで指定してください
    # メールの作成
    if len(ng_addr_l) == 0:
        message = MIMEMultipart()
        message['to'] = ", ".join(to)
        message['cc'] = ", ".join(cc)
        message['bcc'] = ", ".join(bcc)
        message['subject'] = subject
        msg = MIMEText(body)
        message.attach(msg)
        # ファイルの添付
        for file_path in file_paths:
            if file_path:
                with open(file_path, 'rb') as f:
                    mime_base = MIMEBase('application', 'octet-stream')
                    mime_base.set_payload(f.read())
                    encoders.encode_base64(mime_base)
                    mime_base.add_header('Content-Disposition', f'attachment; filename={os.path.basename(file_path)}')
                    message.attach(mime_base)
        raw_message = base64.urlsafe_b64encode(message.as_bytes()).decode()
        raw_message = {'raw': raw_message}
        # メールの送信
        send_message = service.users().messages().send(userId="me", body=raw_message).execute()
        print(f"Message Id: {send_message['id']}")
        return "OK"
    else:
        df_addr['mail_send_auto_system'] = df_addr['mail_send_auto_system'].fillna("")
        df_ans = df_addr[(df_addr['mail_send_auto_system'] != "")]
        to_l = []
        for r in df_ans.itertuples():
            to_l.append(str(r.mail_address))
        body = "下記のメールアドレスのフォーマット（構文）が正しくありません。\nマスターに登録されているアドレスを確認してください\n\n"
        for val in ng_addr_l:
            body += str(val) + "\n"
        message = MIMEMultipart()
        message['to'] = ", ".join(to_l)
        message['subject'] = "メールアドレス、フォーマットエラー"
        msg = MIMEText(body)
        message.attach(msg)
        raw_message = base64.urlsafe_b64encode(message.as_bytes()).decode()
        raw_message = {'raw': raw_message}
        # メールの送信
        send_message = service.users().messages().send(userId="me", body=raw_message).execute()
        print(f"Message Id: {send_message['id']}")
        pram = db_conn_linux()
        pgdb = psycopg2.connect(pram["sql_pram"])
        cur = pgdb.cursor()
        col_l = ["host_name", "ip_address", "time", "content", "script", "traceback"]
        table_name = "m_system.log_error"
        sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
        ex = "メールアドレス、フォーマットエラー"
        t_l = [getpass.getuser(), socket.gethostbyname(socket.gethostname()), datetime.datetime.now(), str(ex),
               str(__file__), str(traceback.format_exc())]
        cur.execute(sql, t_l)
        pgdb.commit()
        cur.close()
        return "NG"

# google_APIオープン_Gdrive
def api_google_gdrive_linux():
    addr = file_keep_addr(keep_name="Tokenファイル_linux")
    # 認証とサービスの設定
    SCOPES = ['https://www.googleapis.com/auth/drive', 'https://www.googleapis.com/auth/gmail.modify',
              'https://www.googleapis.com/auth/spreadsheets', 'https://www.googleapis.com/auth/drive.metadata.readonly']
    try:
        creds = None
        if os.path.exists(addr + r'/token.json'):
            creds = Credentials.from_authorized_user_file(addr + r'/token.json', SCOPES)
        if not creds or not creds.valid:
            if creds and creds.expired and creds.refresh_token:
                creds.refresh(Request())
            else:
                flow = InstalledAppFlow.from_client_secrets_file(addr + r'/credentials.json', SCOPES)
                creds = flow.run_local_server(port=0)
            file = addr + r'/token.json'
            with open(file, 'w') as token:
                token.write(creds.to_json())
    except Exception as ex:
        proc = error_proc_linux(contents=str(ex), er_code="ER014", end_process="return")
        return proc
    try:
        # Gdrive APIサービスの構築
        service = build('drive', 'v3', credentials=creds)
        return service
    except HttpError as error:
        proc = error_proc_linux(contents=str(error), er_code="ER015", end_process="return")
        return proc

# gdriveの指定のフォルダに保存されているスプレッドシートのIDとファイル名を取得
def google_sheet_list_linux(service: object, drive_id: str, dir_id: str):
    # 指定のフォルダ内で、スプレッドシート（MIME type）ファイルを検索
    query = f"'{dir_id}' in parents and trashed=false and mimeType='application/vnd.google-apps.spreadsheet'"
    results = service.files().list(q=query, driveId=drive_id, corpora='drive',
                                   includeItemsFromAllDrives=True, supportsAllDrives=True,
                                   fields="nextPageToken, files(id, name)").execute()
    items = results.get('files', [])
    # スプレッドシートIDとファイル名をそれぞれリストに格納
    sheet_ids = []
    sheet_names = []
    if items:
        for item in items:
            sheet_ids.append(item['id'])
            sheet_names.append(item['name'])
    return sheet_ids, sheet_names

# google_APIオープン_スプレッドシート
def api_google_sheet_linux():
    addr = file_keep_addr(keep_name="Tokenファイル_linux")
    # 認証とサービスの設定
    SCOPES = ['https://www.googleapis.com/auth/drive', 'https://www.googleapis.com/auth/gmail.modify',
              'https://www.googleapis.com/auth/spreadsheets', 'https://www.googleapis.com/auth/drive.metadata.readonly']
    try:
        creds = None
        if os.path.exists(addr + r'/token.json'):
            creds = Credentials.from_authorized_user_file(addr + r'/token.json', SCOPES)
        if not creds or not creds.valid:
            if creds and creds.expired and creds.refresh_token:
                creds.refresh(Request())
            else:
                flow = InstalledAppFlow.from_client_secrets_file(addr + r'/credentials.json', SCOPES)
                creds = flow.run_local_server(port=0)
            file = addr + r'/token.json'
            with open(file, 'w') as token:
                token.write(creds.to_json())
    except Exception as ex:
        proc = error_proc_linux(contents=str(ex), er_code="ER014", end_process="return")
        return proc
    try:
        # Gスプレッドシート APIサービスの構築
        service = build('sheets', 'v4', credentials=creds)
        return service
    except HttpError as error:
        proc = error_proc_linux(contents=str(error), er_code="ER007", end_process="return")
        return proc

# Googleスプレッドシートをdataframeへ変換
def df_google_sheet_linux(service: object, spreadsheet_id: str, sheet_name: str, col: int, val: int):
    http = service._http
    http.timeout = 300  # 300秒 (5分) にタイムアウトを設定
    # Google Sheets API を使用してスプレッドシートを取得
    try:
        result = service.spreadsheets().values().get(spreadsheetId=spreadsheet_id, range=sheet_name).execute()
    except Exception as ex:
        proc = error_proc_linux(contents=str(ex), er_code="ER014", end_process="return")
        return proc
    # 取得したデータを DataFrame に変換
    values = result.get('values', [])
    # ヘッダーとデータの列数を合わせる（不足分を埋める）
    header = values[col]
    data = values[val:]
    # データ列数が少ない場合、データに不足分の空値を追加
    for row in data:
        if len(row) < len(header):
            row.extend([None] * (len(header) - len(row)))
    # 最初の行をヘッダーとして DataFrame に変換
    df = pd.DataFrame(values[val:], columns=values[col])
    return df
def get_sheet_data_with_retry(service: object, spreadsheet_id: str, sheet_name: str, retries=3, delay=5):
    for attempt in range(retries):
        try:
            result = service.spreadsheets().values().get(spreadsheetId=spreadsheet_id, range=sheet_name).execute()
            return result  # 成功した場合はデータを返す
        except HttpError as error:
            print(f"Attempt {attempt + 1} failed: {error}")
            time.sleep(delay)  # 再試行前に遅延
    raise Exception(f"All {retries} attempts failed.")

# googleスプレッドシートの指定範囲で指定（複数可）の列の値を検索し、条件に一致する行の箇所（複数可）へ値を代入
# ※values_rangeは検索と代入を行う範囲、search_conditionsは数字は列番号、値は検索条件値、insert_dataは列名と代入する値
def google_sheet_insert(service: object, sheet_ids: list, file_name: str, sheet_names: list, sheet_name: str,
                        search_range: str, search_conditions: dict, insert_data: dict):
    # 条件をすべて満たすかチェックする関数
    def check_conditions(row, conditions):
        # 各列の値が条件と一致するかを確認
        return all(row[idx] == value for idx, value in conditions.items() if idx < len(row))
    for i, spreadsheet_id in enumerate(sheet_ids):
        if file_name in sheet_names[i]:
            # スプレッドシートのデータを取得
            sheet = service.spreadsheets()
            result = sheet.values().get(spreadsheetId=spreadsheet_id, range=search_range).execute()
            values = result.get('values', [])
            for i, row in enumerate(values, start=1):  # i は行番号に対応
                if check_conditions(row, search_conditions):
                    # 辞書を使ってn個の範囲と値を作成
                    data = []
                    for col, val in insert_data.items():
                        data.append({"range": f'{sheet_name}!{col}{i}', "values": [[val]]})
                    # スプレッドシートに値を更新
                    try:
                        sheet.values().batchUpdate(spreadsheetId=spreadsheet_id, body={"valueInputOption": "RAW", "data": data}).execute()
                        time.sleep(5)
                    except Exception as ex:
                        proc = error_proc_linux(contents=str(ex), er_code="ER0008", end_process="return")
                        return proc
    return "OK"

# googleスプレッドシートの指定の範囲で指定の列の値を検索し、条件に一致する箇所の同行へメモの追加を行う。　行名の番号でA列は0、B列は1
def google_sheet_memo_insert(service: object, sheet_ids: list, file_name: str, sheet_names: list, sheet_name: str,
                             search_range: str, target_val: str, note_val: str, col_index_no: int, search_no: int):
    for i, spreadsheet_id in enumerate(sheet_ids):
        if file_name in sheet_names[i]:
            sheet = service.spreadsheets()
            result = sheet.values().get(spreadsheetId=spreadsheet_id, range=search_range).execute()
            values = result.get('values', [])
            sheet_metadata  = sheet.get(spreadsheetId=spreadsheet_id).execute()
            sheets = sheet_metadata.get('sheets', '')
            sheet_id = None
            for sheet in sheets:
                if sheet['properties']['title'] == sheet_name:
                    sheet_id = sheet['properties']['sheetId']
            request_body = {"requests": []}
            for i, row in enumerate(values):
                if row and row[search_no] == target_val:  # A列の値が指定した値と一致するか確認
                    row_index = i  # 行インデックス
                    # メモを追加するリクエスト
                    request_body['requests'].append({
                        "updateCells": {
                            "range": {
                                "sheetId": sheet_id,
                                "startRowIndex": row_index,
                                "endRowIndex": row_index + 1,
                                "startColumnIndex": col_index_no,  # B列はインデックス1
                                "endColumnIndex": col_index_no + 1
                            },
                            "rows": [
                                {
                                    "values": [
                                        {
                                            "note": note_val  # 追加するメモの内容
                                        }
                                    ]
                                }
                            ],
                            "fields": "note"
                        }
                    })
            if request_body['requests']:
                try:
                    service.spreadsheets().batchUpdate(spreadsheetId=spreadsheet_id, body=request_body).execute()
                    time.sleep(5)
                except Exception as ex:
                    proc = error_proc_linux(contents=str(ex), er_code="ER0008", end_process="return")
                    return proc
    return "OK"

# 通箱反映
def order_reflection_kayoi_linux(login: int, method: str, df_odr: pd.DataFrame):
    pram = db_conn_linux()
    try:
        df_odr = df_odr.applymap(lambda x: x.strip() if isinstance(x, str) else x)
        table_name = 'm_login.returnable_box_code'
        table_name_system = 'm_system.system_pram'
        col_l = 'process_code, uid, pw'
        col_l_system = 'pram_name, pram_1'
        number_d = {'process_code': int(login)}
        op_l = ["="]
        df = df_read_sql_con(table_name=table_name, columns=col_l, number_dct_where=number_d, number_op_lst=op_l)
        df_system = df_read_sql_con(table_name=table_name_system, columns=col_l_system)
        uid = df['uid'].iloc[0]
        pw = df['pw'].iloc[0]
        # edgeドライバー
        home = file_keep_addr(keep_name="Homeフォルダ_linux")
        options = webdriver.EdgeOptions()
        options.add_argument("--disable-dev-shm-usage")
        df_system_ans = df_system[(df_system['pram_name'] == "ユーザーエージェント")]
        user_agent = df_system_ans['pram_1'].iloc[0]
        options.add_argument(f'--user-agent={user_agent}')
        options.use_chromium = True
        df_system_ans = df_system[(df_system['pram_name'] == "web-driver_ロケーション_linux")]
        location = df_system_ans['pram_1'].iloc[0]
        options.binary_location = location
    except Exception as ex:
        proc = error_proc_linux(contents=str(ex), er_code="ER018", end_process="return")
        return proc
    #  仮想ディスプレイ起動
    display = pyvirtualdisplay.Display(visible=False, size=(1024, 768))
    display.start()
    path = os.path.join(home, "auto_program", "file", "program_flag", "driver", "msedgedriver")
    driver = webdriver.Edge(service=EdgeService(executable_path=path), options=options)
    try:
        df_system_ans = df_system[(df_system['pram_name'] == "e-通い箱_URL")]
        driver.get(df_system_ans['pram_1'].iloc[0])
        try:
            WebDriverWait(driver, 15).until(EC.presence_of_all_elements_located)
        except TimeoutException as te:
            proc = error_proc_linux(contents=str(te), er_code="ER010", end_process="return")
            driver.quit()
            display.stop()
            return proc
        driver.implicitly_wait(10)
        time.sleep(5)
        handle_array = driver.window_handles
        driver.switch_to.window(handle_array[-1])
        driver.find_element(By.XPATH, '//*[@id="LoginUserForm"]/table[1]/tbody/tr[2]/td[3]/div/input').click()
        driver.find_element(By.XPATH, '//*[@id="LoginUserForm"]/table[1]/tbody/tr[2]/td[3]/div/input').clear()
        driver.find_element(By.XPATH, '//*[@id="LoginUserForm"]/table[1]/tbody/tr[2]/td[3]/div/input').send_keys(uid)
        driver.find_element(By.XPATH, '//*[@id="LoginUserForm"]/table[1]/tbody/tr[3]/td[3]/div/input').click()
        driver.find_element(By.XPATH, '//*[@id="LoginUserForm"]/table[1]/tbody/tr[3]/td[3]/div/input').clear()
        driver.find_element(By.XPATH, '//*[@id="LoginUserForm"]/table[1]/tbody/tr[3]/td[3]/div/input').send_keys(pw)
        driver.find_element(By.XPATH, '//*[@id="LoginUserForm"]/table[2]/tbody/tr/td[1]/input').click()
        time.sleep(5)
        handle_array = driver.window_handles
        driver.switch_to.window(handle_array[-1])
        try:
            iframe = driver.find_element(By.XPATH, '//*[@id="result"]')
        except Exception as ex:
            driver.quit()
            display.stop()
            proc = error_proc_linux(contents=str(ex),er_code="ER010")
            return proc
        driver.switch_to.frame(iframe)
        driver.find_element(By.XPATH, '//*[@id="tableBody"]/table/tbody/tr[4]/td[1]/a').click()
        time.sleep(5)
        handle_array = driver.window_handles
        driver.switch_to.window(handle_array[-1])
        if method == "add":
            driver.find_element(By.XPATH, '//*[@id="btnRegister"]').click()
        else:
            driver.find_element(By.XPATH, '//*[@id="btnTryRegister"]').click()
        time.sleep(5)
        count = int(df_odr.shape[0]) - 1
        try:
            for i, r in enumerate(df_odr.itertuples()):
                handle_array = driver.window_handles
                driver.switch_to.window(handle_array[-1])
                if method == "add":
                    # 材料コード
                    driver.find_element(By.ID, 'zzStuCd').click()
                    driver.find_element(By.ID, 'zzStuCd').clear()
                    driver.find_element(By.ID, 'zzStuCd').send_keys(str(r.material_code))
                else:
                    # 加工方法
                    df_mc = pd.read_sql(sql=text('SELECT * FROM m_code.material_classification'), con=pram["main"].connect())
                    df_mc_a = df_mc[(df_mc['klx_classification_name'] == str(r.material_type))]
                    ans = ""
                    for row in df_mc_a.itertuples():
                        ans = row.ms_classification_name
                        break
                    select = Select(driver.find_element(By.XPATH, '//*[@id="brui1Cd"]'))
                    select.select_by_visible_text(str(ans))
                    # 板厚
                    driver.find_element(By.XPATH, '//*[@id="dai1Sz"]').click()
                    driver.find_element(By.XPATH, '//*[@id="dai1Sz"]').clear()
                    driver.find_element(By.XPATH, '//*[@id="dai1Sz"]').send_keys(r.thickness)
                    # 幅
                    driver.find_element(By.XPATH, '//*[@id="dai2Sz"]').click()
                    driver.find_element(By.XPATH, '//*[@id="dai2Sz"]').clear()
                    driver.find_element(By.XPATH, '//*[@id="dai2Sz"]').send_keys(r.width)
                    # 長さ
                    driver.find_element(By.XPATH, '//*[@id="dai3Sz"]').click()
                    driver.find_element(By.XPATH, '//*[@id="dai3Sz"]').clear()
                    driver.find_element(By.XPATH, '//*[@id="dai3Sz"]').send_keys(r.length)
                    # 材質
                    driver.find_element(By.XPATH, '//*[@id="kikakuMkj"]').click()
                    driver.find_element(By.XPATH, '//*[@id="kikakuMkj"]').clear()
                    driver.find_element(By.XPATH, '//*[@id="kikakuMkj"]').send_keys(r.standard)
                    # 支払い
                    select = Select(driver.find_element(By.XPATH, '//*[@id="tmsCd"]'))
                    select.select_by_visible_text("ＹＫＩ")
                # 納期
                driver.find_element(By.ID, 'strNkiYmd').click()
                driver.find_element(By.ID, 'strNkiYmd').clear()
                driver.find_element(By.ID, 'strNkiYmd').send_keys(str(r.deadline.strftime('%Y%m%d')))
                # 部品番号
                row = r.parts_no.replace('/54', '')
                row = row.replace('/71', '')
                row = row.replace('5354', '53')
                row = row.replace('7071', '70')
                row = row.replace('-', '')
                row = row.replace('ー', '')
                row = row.replace('－', '')
                row = row.replace('‐', '')
                row = row.replace('―', '')
                # row = row[0:9]
                driver.find_element(By.ID, 'hyoubbNo').click()
                driver.find_element(By.ID, 'hyoubbNo').clear()
                driver.find_element(By.ID, 'hyoubbNo').send_keys(row)
                # 納入先
                driver.find_element(By.ID, 'nnsakiSubCd').click()
                driver.find_element(By.ID, 'nnsakiSubCd').clear()
                driver.find_element(By.ID, 'nnsakiSubCd').send_keys(str(r.delivery_code))
                # 注文番号
                driver.find_element(By.XPATH, '//*[@id="csttmoNo"]').click()
                driver.find_element(By.XPATH, '//*[@id="csttmoNo"]').clear()
                driver.find_element(By.XPATH, '//*[@id="csttmoNo"]').send_keys(r.order_details)
                # 備考
                driver.find_element(By.ID, 'biko').click()
                driver.find_element(By.ID, 'biko').clear()
                driver.find_element(By.ID, 'biko').send_keys(str(r.remarks))
                # 数量
                if r.unit == "kg":
                    driver.find_element(By.ID, 'tmoJry').click()
                    driver.find_element(By.ID, 'tmoJry').clear()
                    driver.find_element(By.ID, 'tmoJry').send_keys(Keys.BACK_SPACE)
                    driver.find_element(By.ID, 'tmoJry').send_keys(str(int(r.quantity)))
                else:
                    driver.find_element(By.ID, 'tmoInz').click()
                    driver.find_element(By.ID, 'tmoInz').clear()
                    driver.find_element(By.ID, 'tmoInz').send_keys(Keys.BACK_SPACE)
                    driver.find_element(By.ID, 'tmoInz').send_keys(str(int(r.quantity)))
                # 次入力or終了
                if count != i:
                    try:
                        driver.find_element(By.ID, 'btnNextBottom').click()
                    except Exception as ex:
                        if "同一注文" in str(ex):
                            driver.quit()
                            display.stop()
                            plus = "プロセス：材料要求通い箱反映\n"
                            plus += "処理時刻:" + str(datetime.datetime.now()) + "\n\n"
                            plus += "材料要求を反映時にエラーが発生しました。\n注文内容が同一明細の注文が通箱に存在しているか、一度使用した注文番号を使用している可能性があります。\n\n"
                            plus += "注文番号：" + str(r.order_details) + "\n"
                            plus += "部品番号：" + str(r.parts_no) + "\n"
                            plus += "材料コード：" + str(r.material_code) + "\n"
                            plus += "数量：" + str(r.quantity) + str(r.unit) + "\n"
                            plus += "納期：" + str(r.deadline) + "\n"
                            mail_send_proc_linux(9999, 0, 'mail_send_automation', None, plus)
                            proc = error_proc_linux(contents=str(ex), er_code="ER019", end_process="return")
                            return "ITEM_ERROR"
                        elif "整数倍" in str(ex):
                            driver.quit()
                            display.stop()
                            plus = "プロセス：材料要求通い箱反映\n"
                            plus += "処理時刻:" + str(datetime.datetime.now()) + "\n\n"
                            plus += "材料要求を反映時にエラーが発生しました。注文する明細の数量が材料取り個数の整数倍でない可能性があります。\n\n"
                            plus += "注文番号：" + str(r.order_details) + "\n"
                            plus += "部品番号：" + str(r.parts_no) + "\n"
                            plus += "材料コード：" + str(r.material_code) + "\n"
                            plus += "数量：" + str(r.quantity) + str(r.unit) + "\n"
                            plus += "納期：" + str(r.deadline) + "\n"
                            mail_send_proc_linux(9999, 0, 'mail_send_automation', None, plus)
                            proc = error_proc_linux(contents=str(ex), er_code="ER019", end_process="return")
                            return "ITEM_ERROR"
                        else:
                            driver.quit()
                            display.stop()
                            plus = "プロセス：材料要求通い箱反映\n"
                            plus += "処理時刻:" + str(datetime.datetime.now()) + "\n\n"
                            plus += "材料要求を反映時にエラーが発生しました。要求内容の確認を行ってください。\n\n"
                            plus += "注文番号：" + str(r.order_details) + "\n"
                            plus += "部品番号：" + str(r.parts_no) + "\n"
                            plus += "材料コード：" + str(r.material_code) + "\n"
                            plus += "数量：" + str(r.quantity) + str(r.unit) + "\n"
                            plus += "納期：" + str(r.deadline) + "\n"
                            mail_send_proc_linux(9999, 0, 'mail_send_automation', None, plus)
                            proc = error_proc_linux(contents=str(ex), er_code="ER019", end_process="return")
                            return "ITEM_ERROR"
                time.sleep(4)
            driver.find_element(By.ID, 'btnCompletBottom').click()
            time.sleep(5)
            driver.find_element(By.XPATH, '//*[@id="btnToMenuBottom"]').click()
            time.sleep(6)
        except Exception as ex:
            driver.quit()
            display.stop()
            plus = "プロセス：材料要求通い箱反映\n"
            plus += "処理時刻:" + str(datetime.datetime.now()) + "\n\n"
            plus += "材料要求を反映時にエラーが発生しました。要求内容の確認を行ってください。\nなおこの処理は要求完了するまで繰り返し実行されます。\n\n"
            plus += "注文番号：" + str(r.order_details) + "\n"
            plus += "部品番号：" + str(r.parts_no) + "\n"
            plus += "材料コード：" + str(r.material_code) + "\n"
            plus += "数量：" + str(r.quantity) + str(r.unit) + "\n"
            plus += "納期：" + str(r.deadline) + "\n"
            mail_send_proc_linux(9999, 0, 'mail_send_automation', None, plus)
            proc = error_proc_linux(contents=str(ex), er_code="ER019", end_process="return")
            return proc
        driver.quit()
        display.stop()
        return "OK"
    except Exception as ex:
        driver.quit()
        display.stop()
        plus = ""
        mail_send_proc_linux(9999, 0, 'mail_send_automation', None, plus)
        proc = error_proc_linux(contents=str(ex), er_code="ER019", end_process="return")
        return proc

# オートメーション、動作処理
def auto_flag_linux(flag: str, action: str, val_l: list=None):
    pram = db_conn_linux()
    t_name = 't_automatic_processing.auto_start_flag'
    pgdb = psycopg2.connect(pram["sql_pram"])
    cur = pgdb.cursor()
    cur.execute(f'update {t_name} set flag = %s where no = %s;', (action, flag,))
    if val_l is not None:
        if len(val_l) >= 1:
            cur.execute(f'update {t_name} set value_1 = %s where no = %s;', (val_l[0], flag,))
            if len(val_l) >= 2:
                cur.execute(f'update {t_name} set value_2 = %s where no = %s;', (val_l[1], flag,))
                if len(val_l) >= 3:
                    cur.execute(f'update {t_name} set value_3 = %s where no = %s;', (val_l[2], flag,))
                    if len(val_l) >= 4:
                        cur.execute(f'update {t_name} set value_4 = %s where no = %s;', (val_l[3], flag,))
                        if len(val_l) >= 5:
                            cur.execute(f'update {t_name} set value_5 = %s where no = %s;', (val_l[4], flag,))
    pgdb.commit()
    cur.close()
    pgdb.close()

# オートメーション実行確認_周回実行以外
def auto_start_flag(flag_no: str):
    col_l = 'no, flag, value_1, value_2, value_3, value_4, value_5'
    table_name = 't_automatic_processing.auto_start_flag'
    text_d = {'no': flag_no, 'flag': "有効"}
    match_d = {'no': "comp", 'flag': "comp"}
    df = df_read_sql_con(table_name=table_name, columns=col_l, text_dct_where=text_d, text_match_conditions=match_d)
    if not df.empty:
        ans = 'start'
        val_l = []
        df = df.fillna("")
        col_l = ['value_1', 'value_2', 'value_3', 'value_4', 'value_5']
        for r in df.itertuples():
            for col in col_l:
                if getattr(r, col) != "":
                    val_l.append(getattr(r, col))
        return ans, val_l
    else:
        sys.exit()

# Excelコンバート
def old_excel_convert(old_excel: str, new_excel: str):
    pyexcel.save_book_as(file_name=old_excel, dest_file_name=new_excel)

# 数値の四捨五入
def df_rounding_off(df: pd.DataFrame, subject_d: dict) -> pd.DataFrame:
    df = df.copy()
    for col, fmt in subject_d.items():
        if col not in df.columns:
            continue
        q = Decimal(fmt)
        df[col] = (pd.to_numeric(df[col], errors="coerce").fillna(0).map(lambda x: Decimal(str(x)).quantize(q, rounding=ROUND_HALF_UP)))
    return df