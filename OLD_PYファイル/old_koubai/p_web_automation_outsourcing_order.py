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

import psycopg2
import pandas
import pandas as pd
import numpy
from sqlalchemy import create_engine, text
from sqlalchemy.orm.session import sessionmaker

from program import p_db_conn, p_mail_send_proc, p_order_reflection_kayoi


def open():
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00, engine_kp01 = p_db_conn.open()
    try:
        df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.outsourcing_order_list'), con=engine.connect())
        if df.empty:
            messagebox.showinfo("エラー", "処理を行うデータがありません")
            return
        df_ans = df[(df['content_check'] == "未確認")]
        if not df_ans.empty:
            messagebox.showinfo("エラー", "未確認の内容があります。\n登録されている内容を全て確認して実行してください。")
            return
        # 通箱反映
        login_l = []
        for r in df.itertuples():
            login_l.append(r.returnable_box_code)
        login_l = list(set(login_l))
        method = "add"
        col_l_1 = ["parts_no", "deadline", "delivery_code", "order_details", "quantity", "unit", "remarks",
                   "material_code", "material_type", "thickness", "width", "length", "standard"]
        col_l_2 = ["material_code", "parts_no", "deadline", "delivery_code", "quantity", "unit", "orderer",
                   "returnable_box_code", "remarks", "processor", "processing_date"]
        table_name_1 = "t_material_order.material_order_hst_ms"
        table_name_2 = "t_material_order.outsourcing_order_list"
        sql_1 = f'INSERT INTO {table_name_1} ({", ".join(col_l_2)}) VALUES ({", ".join(["%s"] * len(col_l_2))})'
        sql_2 = f'delete from {table_name_2} where id = %s;'
        PGDB = psycopg2.connect(parameter)
        Cur = PGDB.cursor()
        for login in login_l:
            dt = datetime.datetime.now()
            df_ans = df[(df['returnable_box_code'] == int(login))]
            df_odr = pd.DataFrame(columns=col_l_1)
            for r in df_ans.itertuples():
                ans_l = [r.parts_no, r.deadline, r.delivery_code, "", r.quantity, r.unit, r.remarks, r.material_code,
                         "", "", "", "", ""]
                df_odr.loc[len(df_odr)] = ans_l
            ans = p_order_reflection_kayoi.open(login, method, df_odr)
            if ans == "NG":
                return
            for r in df_ans.itertuples():
                row_l = []
                for c in col_l_2:
                    if c == "processing_date":
                        row_l.append(dt)
                    else:
                        row_l.append(getattr(r, c))
                Cur.execute(sql_1, row_l)
                Cur.execute(sql_2, (r.id,))
            PGDB.commit()
            # システム注文履歴追記
            df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.material_order_hst_ms'), con=engine.connect())
            df = df[(df['processing_date'] == dt)].fillna("")
            col_l_3 = ["id", "material_code", "parts_no", "orderer", "delivery_code", "deadline", "quantity",
                       "unit", "remarks", "processor", "processing_date"]
            col_l_4 = ["order_id", "material_code", "parts_no", "order_source", "delivery_destination", "deadline",
                       "quantity", "unit", "remarks", "processor", "processing_date"]
            table_name = 't_material_order.order_hst'
            sql = f'INSERT INTO {table_name} ({", ".join(col_l_4)}) VALUES ({", ".join(["%s"] * len(col_l_4))})'
            for r in df.itertuples():
                ans_l = []
                for c in col_l_3:
                    if c == "id":
                        ans_l.append("add_" + str(getattr(r, c)))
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
                Cur.execute(sql, ans_l)
            PGDB.commit()
            # 通い箱反映完了メール送信
            mail_send_l = []
            for r in df.itertuples():
                mail_send_l.append(r.orderer)
            mail_send_l = sorted(list(set(mail_send_l)))
            # 使用先メール本文
            to_use = 5
            df = pandas.read_sql(sql=text('SELECT * FROM m_code.address_list'), con=engine.connect())
            for r in mail_send_l:
                to_l = []
                cc_l = []
                bcc_l = []
                # 送信先取得
                if r == "井口鉄工所":
                    df_ans = df[(df['mail_send_monthly_order'] == "to") & (df['code'] == "5080")]
                    for r in df_ans.itertuples():
                        to_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "to") & (df['code'] == "0000")]
                    for r in df_ans.itertuples():
                        to_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "cc") & (df['code'] == "5080")]
                    for r in df_ans.itertuples():
                        cc_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "cc") & (df['code'] == "0000")]
                    for r in df_ans.itertuples():
                        cc_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "bcc") & (df['code'] == "5080")]
                    for r in df_ans.itertuples():
                        bcc_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "bcc") & (df['code'] == "0000")]
                    for r in df_ans.itertuples():
                        bcc_l.append(str(r.mail_address))
                elif r == "橋本工業":
                    df_ans = df[(df['mail_send_monthly_order'] == "to") & (df['code'] == "6754")]
                    for r in df_ans.itertuples():
                        to_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "to") & (df['code'] == "0000")]
                    for r in df_ans.itertuples():
                        to_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "cc") & (df['code'] == "6754")]
                    for r in df_ans.itertuples():
                        cc_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "cc") & (df['code'] == "0000")]
                    for r in df_ans.itertuples():
                        cc_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "bcc") & (df['code'] == "6754")]
                    for r in df_ans.itertuples():
                        bcc_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "bcc") & (df['code'] == "0000")]
                    for r in df_ans.itertuples():
                        bcc_l.append(str(r.mail_address))
                elif r == "ニッテツ":
                    df_ans = df[(df['mail_send_monthly_order'] == "to") & (df['code'] == "1215")]
                    for r in df_ans.itertuples():
                        to_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "to") & (df['code'] == "0000")]
                    for r in df_ans.itertuples():
                        to_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "cc") & (df['code'] == "1215")]
                    for r in df_ans.itertuples():
                        cc_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "cc") & (df['code'] == "0000")]
                    for r in df_ans.itertuples():
                        cc_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "bcc") & (df['code'] == "1215")]
                    for r in df_ans.itertuples():
                        bcc_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "bcc") & (df['code'] == "0000")]
                    for r in df_ans.itertuples():
                        bcc_l.append(str(r.mail_address))
                elif r == "ニイテック":
                    df_ans = df[(df['mail_send_monthly_order'] == "to") & (df['code'] == "1200")]
                    for r in df_ans.itertuples():
                        to_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "to") & (df['code'] == "0000")]
                    for r in df_ans.itertuples():
                        to_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "cc") & (df['code'] == "1200")]
                    for r in df_ans.itertuples():
                        cc_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "cc") & (df['code'] == "0000")]
                    for r in df_ans.itertuples():
                        cc_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "bcc") & (df['code'] == "1200")]
                    for r in df_ans.itertuples():
                        bcc_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "bcc") & (df['code'] == "0000")]
                    for r in df_ans.itertuples():
                        bcc_l.append(str(r.mail_address))
                elif r == "カヤ工業":
                    df_ans = df[(df['mail_send_monthly_order'] == "to") & (df['code'] == "1090")]
                    for r in df_ans.itertuples():
                        to_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "to") & (df['code'] == "0000")]
                    for r in df_ans.itertuples():
                        to_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "cc") & (df['code'] == "1090")]
                    for r in df_ans.itertuples():
                        cc_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "cc") & (df['code'] == "0000")]
                    for r in df_ans.itertuples():
                        cc_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "bcc") & (df['code'] == "1090")]
                    for r in df_ans.itertuples():
                        bcc_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "bcc") & (df['code'] == "0000")]
                    for r in df_ans.itertuples():
                        bcc_l.append(str(r.mail_address))
                elif r == "広島精研":
                    df_ans = df[(df['mail_send_monthly_order'] == "to") & (df['code'] == "1230")]
                    for r in df_ans.itertuples():
                        to_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "to") & (df['code'] == "0000")]
                    for r in df_ans.itertuples():
                        to_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "cc") & (df['code'] == "1230")]
                    for r in df_ans.itertuples():
                        cc_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "cc") & (df['code'] == "0000")]
                    for r in df_ans.itertuples():
                        cc_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "bcc") & (df['code'] == "1230")]
                    for r in df_ans.itertuples():
                        bcc_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "bcc") & (df['code'] == "0000")]
                    for r in df_ans.itertuples():
                        bcc_l.append(str(r.mail_address))
                elif r == "サンテック":
                    df_ans = df[(df['mail_send_monthly_order'] == "to") & (df['code'] == "2737")]
                    for r in df_ans.itertuples():
                        to_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "to") & (df['code'] == "0000")]
                    for r in df_ans.itertuples():
                        to_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "cc") & (df['code'] == "2737")]
                    for r in df_ans.itertuples():
                        cc_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "cc") & (df['code'] == "0000")]
                    for r in df_ans.itertuples():
                        cc_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "bcc") & (df['code'] == "2737")]
                    for r in df_ans.itertuples():
                        bcc_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "bcc") & (df['code'] == "0000")]
                    for r in df_ans.itertuples():
                        bcc_l.append(str(r.mail_address))
                elif r == "オーエイプロト":
                    df_ans = df[(df['mail_send_monthly_order'] == "to") & (df['code'] == "1910")]
                    for r in df_ans.itertuples():
                        to_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "to") & (df['code'] == "0000")]
                    for r in df_ans.itertuples():
                        to_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "cc") & (df['code'] == "1910")]
                    for r in df_ans.itertuples():
                        cc_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "cc") & (df['code'] == "0000")]
                    for r in df_ans.itertuples():
                        cc_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "bcc") & (df['code'] == "1910")]
                    for r in df_ans.itertuples():
                        bcc_l.append(str(r.mail_address))
                    df_ans = df[(df['mail_send_monthly_order'] == "bcc") & (df['code'] == "0000")]
                    for r in df_ans.itertuples():
                        bcc_l.append(str(r.mail_address))
                elif r == "テスト":
                    to_l.append("y.kitamura@keylex.co.jp")
                else:
                    messagebox.showinfo("エラー", "メールの送り先が無いメーカーがあります\nマスターを確認してください。")
                    continue
                # 添付ファイル
                send_l = []
                plus = ""
                p_mail_send_proc.open(to_l, cc_l, bcc_l, to_use, send_l, plus)
        Cur.close()
        PGDB.close()
        messagebox.showinfo("完了", "処理完了")
    except Exception as ex:
        from program import p_error_proc
        p_error_proc.open(ex)
