import os
import io
import datetime
import time
import tkinter
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
from tkinter import font
import tkinter.filedialog as filedialog
import tkinter.simpledialog as simpledialog
import getpass

import psycopg2 as pg
from psycopg2 import extras
import pandas
import pandas as pd
import numpy

from program import p_db_conn, p_mail_send_proc, p_order_reflection_kayoi


def open():
    # DB接続
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00, engine_kp01 = p_db_conn.open()

    try:
        df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.exclusive_order'), con=engine.connect())
        if df.empty:
            messagebox.showinfo("エラー", "通箱へ反映させるデータ（99手配）がありません")
            return
        # 通箱反映
        login = 1
        method = "try"
        col_l = ["parts_no", "deadline", "delivery_code", "order_details", "quantity", "unit", "remarks",
                 "material_code", "material_type", "thickness", "width", "length", "standard"]
        df_odr = pd.DataFrame(columns=col_l)
        for r in df.itertuples():
            ans = ""
            if r.classification == "":
                print()
            elif r.classification == "":
                print()
            else:
                print()
            ans_l = [r.parts_no, r.deadline, r.delivery_destination, "", r.quantity, r.unit, r.remarks, "", ans,
                     r.plate_thickness, r.width, r.length, r.standard]
            df_odr.loc[len(df_odr)] = ans_l
        ans = p_order_reflection_kayoi.open(login, method, df_odr)
        if ans == "NG":
            return
        # hst書き込み
        pgdb = pg.connect(parameter)
        cur = pgdb.cursor()
        col_l = ["parts_no", "standard", "plate_thickness", "width", "length", "deadline", "order_source",
                 "delivery_destination", "classification", "quantity", "unit", "remarks", "processor",
                 "processing_date"]
        table_name_1 = "t_material_order.exclusive_order_hst"
        table_name_2 = "t_material_order.exclusive_order"
        sql_1 = f'INSERT INTO {table_name_1} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
        sql_2 = f'delete from {table_name_2};'
        dt = datetime.datetime.now()
        # hst書き込み
        for r in df.itertuples():
            row_l = []
            for c in col_l:
                if c == "processor":
                    row_l.append(getpass.getuser())
                elif c == "processing_date":
                    row_l.append(dt)
                else:
                    row_l.append(getattr(r, c))
            cur.execute(sql_1, row_l)
        cur.execute(sql_2,)
        pgdb.commit()
        # system発注登録
        df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.exclusive_order_hst'), con=engine.connect())
        df = df[(df['processing_date'] == dt)]
        col_l_1 = ["id", "material_code", "parts_no", "standard", "plate_thickness", "width", "length",
                   "order_source", "delivery_destination", "deadline", "quantity", "unit", "remarks", "processor",
                   "processing_date"]
        col_l_2 = ["order_id", "material_code", "parts_no", "standard", "thickness", "width", "length",
                   "order_source", "delivery_destination", "deadline", "quantity", "unit", "remarks",
                   "processor", "processing_date"]
        table_name = 't_material_order.order_hst'
        sql = f'INSERT INTO {table_name} ({", ".join(col_l_2)}) VALUES ({", ".join(["%s"] * len(col_l_2))})'
        for r in df.itertuples():
            ans_l = []
            for c in col_l_1:
                if c == "processor":
                    ans_l.append(getpass.getuser())
                elif c == "processing_date":
                    ans_l.append(dt)
                elif c == "material_code":
                    ans_l.append("9999999")
                elif c == "id":
                    ans_l.append("exc_" + str(getattr(r, c)))
                elif c == "deadline":
                    if getattr(r, c) != "":
                        ans_l.append(getattr(r, c))
                    else:
                        ans_l.append(None)
                elif c == "quantity":
                    if getattr(r, c) != "":
                        ans_l.append(int(float(getattr(r, c))))
                    else:
                        ans_l.append(None)
                else:
                    ans_l.append(getattr(r, c))
            cur.execute(sql, ans_l)
        pgdb.commit()
        cur.close()
        pgdb.close()
        messagebox.showinfo("完了", "登録完了")
    except Exception as ex:
        from program import p_error_proc
        p_error_proc.open(ex)
