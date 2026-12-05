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
import getpass

import psycopg2
import pandas
import pandas as pd
import numpy
from sqlalchemy import create_engine, text
from sqlalchemy.orm.session import sessionmaker

from program import p_db_conn, p_mail_send_proc, p_order_reflection_kayoi



def open():
    # DB接続
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00, engine_kp01 = p_db_conn.open()
    try:
        df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.try_laser'), con=engine.connect())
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
            ans_l = [r.parts_no, r.deadline, r.import_cd, r.order_details, r.quantity, r.unit, r.special_matters, "",
                     r.material_type, r.thickness, r.width, r.length, r.material]
            df_odr.loc[len(df_odr)] = ans_l
        ans = p_order_reflection_kayoi.open(login, method, df_odr)
        if ans == "NG":
            return
        t_name = 't_material_order.try_laser'
        login_name = getpass.getuser()
        for r in df.itertuples():
            user = r.process_user
            break
        user = str(user) + "_MS:" + str(login_name)
        Cur.execute(f'update {t_name} set process_user = %s;', (user,))
        Cur.close()
        PGDB.close()
        # 送信先取得
        to_l = []
        cc_l = []
        bcc_l = []
        df = pandas.read_sql(sql=text('SELECT * FROM m_code.address_list'), con=engine.connect())
        df_ans = df[(df['mail_send_try_laser'] == "to")]
        for r in df_ans.itertuples():
            to_l.append(str(r.mail_address))
        df_ans = df[(df['mail_send_try_laser'] == "cc")]
        for r in df_ans.itertuples():
            cc_l.append(str(r.mail_address))
        df_ans = df[(df['mail_send_try_laser'] == "bcc")]
        for r in df_ans.itertuples():
            bcc_l.append(str(r.mail_address))
        # 使用先メール本文
        to_use = 11
        # 添付ファイル
        send_l = []
        for r in df_o.itertuples():
            send_l.append(r.machining_diagram)
        # 追加本文
        plus = ""
        p_mail_send_proc.open(to_l, cc_l, bcc_l, to_use, send_l, plus)
        messagebox.showinfo("完了", "登録完了")
    except Exception as ex:
        from program import p_error_proc
        p_error_proc.open(ex)
