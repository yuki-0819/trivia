import getpass
import ctypes


import psycopg2
import pandas
import numpy
from sqlalchemy import create_engine, text


from program import p_db_conn


def open():
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y, engine_kp01_a = p_db_conn.open()
    login_name = getpass.getuser()
    db = 'm_system.debug_stat'
    df = pandas.read_sql(sql=text(f'SELECT * FROM {db}'), con=engine.connect())
    df_ans = df[(df['uid'] == str(login_name))]
    if df_ans.empty:
        col_l = ["uid", "status"]
        table_name = db
        PGDB = psycopg2.connect(parameter)
        Cur = PGDB.cursor()
        sql_1 = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
        ans_l = [login_name, 0]
        Cur.execute(sql_1, ans_l)
        PGDB.commit()
        Cur.close()
        PGDB.close()
        return
    else:
        status = 0
        for r in df_ans.itertuples():
            status = int(r.status)
            break
        if status == 1:
            # ウインドウを開く
            kernel32 = ctypes.WinDLL('kernel32')
            user32 = ctypes.WinDLL('user32')
            SW_SHOW = 5
            kernel32.AllocConsole()
            user32.ShowWindow(kernel32.GetConsoleWindow(), SW_SHOW)
        else:
            # ウインドウを閉じる
            kernel32 = ctypes.WinDLL('kernel32')
            user32 = ctypes.WinDLL('user32')
            SW_SHOW = 5
            kernel32.AllocConsole()
            user32.ShowWindow(kernel32.GetConsoleWindow(), SW_SHOW)
            SW_HIDE = 0
            user32.ShowWindow(kernel32.GetConsoleWindow(), SW_HIDE)
