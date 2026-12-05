import datetime
from tkinter import messagebox
import traceback
import getpass
import socket

import psycopg2

from program import p_db_conn


def open(ex):
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y, engine_kp01_a = p_db_conn.open()
    pgdb = psycopg2.connect(parameter)
    cur = pgdb.cursor()
    col_l = ["host_name", "ip_address", "time", "content", "script", "traceback"]
    table_name = "m_system.log_error"
    sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
    t_l = [getpass.getuser(), socket.gethostbyname(socket.gethostname()), datetime.datetime.now(), str(ex),
           str(__file__), str(traceback.format_exc())]
    cur.execute(sql, t_l)
    pgdb.commit()
    cur.close()
    pgdb.close()
    messagebox.showerror("警告", "エラーが発生しました")
