import os
import io
import datetime
import tkinter
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
from tkinter import font
import tkinter.filedialog as filedialog
import tkinter.simpledialog as simpledialog

import psycopg2
from psycopg2 import extras
from sqlalchemy import create_engine, text
from sqlalchemy.orm.session import sessionmaker
import pandas
import pandas as pd
import numpy
import getpass

from program import p_db_conn, p_mail_send_proc, p_order_reflection_kayoi


def open():
    # DB接続
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00, engine_kp01 = p_db_conn.open()
    try:
        df = pandas.read_sql(sql=text('SELECT * FROM t_try_material.material_order'), con=engine.connect())
        if df.empty:
            messagebox.showinfo("エラー", "通箱へ反映させるデータがありません\n「ワークフロー情報取得」を実行してください")
            return
        PGDB = psycopg2.connect(parameter)
        Cur = PGDB.cursor()
        # オンリー単価算出テーブル代入
        try:
            for row in df.itertuples():
                if row.kg_price != "":
                    Cur.execute('update t_price.only_price set kg_price = %s where parts_no = %s and material = %s and plate_thickness = %s and width = %s and length = %s and pitch = %s;',
                                (float(row.kg_price), row.parts_no, row.material, row.plate_thickness, row.width, row.length, row.pitch))
                else:
                    Cur.execute('update t_price.only_price set kg_price = %s where parts_no = %s and material = %s and plate_thickness = %s and width = %s and length = %s and pitch = %s;',
                                (float(0), row.parts_no, row.material, row.plate_thickness, row.width, row.length, row.pitch))
            PGDB.commit()
        except Exception as ex:
            pass
        # 通箱反映
        login = 1
        method = "try"
        col_l = ["parts_no", "deadline", "delivery_code", "order_details", "quantity", "unit", "remarks",
                 "material_code", "material_type", "thickness", "width", "length", "standard"]
        df_odr = pd.DataFrame(columns=col_l)
        for r in df.itertuples():
            ans_l = [r.part_no, r.deadline, r.import_cd, r.order_details, r.quantity, r.unit, r.special_matters, "",
                     r.material_type, r.plate_thickness, r.width, r.length, r.material]
            df_odr.loc[len(df_odr)] = ans_l
        ans = p_order_reflection_kayoi.open(login, method, df_odr)
        if ans == "NG":
            return
        t_name = 't_try_material.material_order'
        login_name = getpass.getuser()
        for r in df.itertuples():
            user = r.process_user
            break
        user = str(user) + "_MS:" + str(login_name)
        Cur.execute(f'update {t_name} set process_user = %s, returnable_box = %s;', (user, "MS完",))
        Cur.close()
        PGDB.close()
        messagebox.showinfo("完了", "登録完了")
    except Exception as ex:
        from program import p_error_proc
        p_error_proc.open(ex)
