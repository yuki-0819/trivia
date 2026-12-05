import getpass
import socket


import psycopg2
import pandas
import numpy
from sqlalchemy import create_engine, text
import win32print


from program import p_db_conn


def open():
    # DB接続
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y, engine_kp01_a = p_db_conn.open()
    col_l = ["login_user", "hostname", "printer_name", "printer_description", "printer_port", "printer_driver",
             "use_letter"]
    table_name = "m_system.printer_list"
    sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
    printers = win32print.EnumPrinters(win32print.PRINTER_ENUM_LOCAL, None, 1)
    user = str(getpass.getuser())
    host = str(socket.gethostname())
    df = pandas.read_sql(sql=text('SELECT * FROM m_system.printer_list'), con=engine.connect())
    PGDB = psycopg2.connect(parameter)
    Cur = PGDB.cursor()
    for r in printers:
        df_ans = df[(df['login_user'] == user) & (df['hostname'] == host) & (df['printer_name'] == r[2])]
        if df_ans.empty:
            ans_l = [user, host, r[2], r[1], r[0], "-", 0]
            Cur.execute(sql, ans_l)
    PGDB.commit()
    Cur.close()
    PGDB.close()
