import os
import io
import csv
import datetime
from dateutil.relativedelta import relativedelta
from decimal import Decimal, ROUND_HALF_UP, ROUND_HALF_EVEN
import time
import calendar
import tkinter
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
from tkinter import font
import tkinter.filedialog as filedialog
import tkinter.simpledialog as simpledialog

import psycopg2
from psycopg2 import extras
import pandas
import pandas as pd
import numpy
from sqlalchemy import create_engine, text
from sqlalchemy.orm.session import sessionmaker
from sqlalchemy.pool import NullPool
import getpass
import subprocess
import pyperclip
import socket

from program import p_db_conn


def open():
    # DB接続
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y, engine_kp01_a = p_db_conn.open()

    # 処理開始
    def btn1_click():
        try:
            df_master = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_uni'), con=engine.connect()).fillna("")
            if df_master.empty:
                messagebox.showinfo("エラー", "処理を行うデータがありません。")
                return
            df_master['total'] = df_master['warehousing_weight'] * df_master['new_material_price']
            ans = df_master['total'].sum()
            ans = Decimal(str(ans))
            ans = ans.quantize(Decimal('0'), rounding=ROUND_HALF_UP)
            ans = format(int(ans), ',')
            df_master = df_master.drop(columns=['total'])
            ans = messagebox.askyesno("確認", "税抜金額は「" + str(ans) + "-」となりますが、処理を進めますか？")
            if ans is False:
                return
            col_l = ["仕入先コード", "納品番号", "材料コード", "材料寸法＿厚", "材料寸法＿巾", "材料寸法＿長", "部品番号", "部品番号＿色",
                     "部品番号＿手順", "入庫日", "調整金", "入庫枚数", "入庫重量", "ワークセンタ", "請求先", "払出先", "ＭＳ搬入先",
                     "新材単価", "支給区分", "運送単価", "コイルNo.", "注文No.", "KLX工事NO", "登録日", "ミル記号", "オーダNo.", "備考"]
            df = pandas.DataFrame(columns=col_l)
            df["仕入先コード"] = df_master["supplier_code"]
            df["納品番号"] = df_master["delivery_number"]
            df["材料コード"] = df_master["material_code"]
            df["材料寸法＿厚"] = df_master["thickness"]
            df["材料寸法＿巾"] = df_master["width"]
            df["材料寸法＿長"] = df_master["length"]
            df["部品番号"] = df_master["parts_no"]
            df["部品番号＿色"] = df_master["parts_no_colour"]
            df["部品番号＿手順"] = df_master["parts_no_procedure"]
            df["入庫日"] = df_master["receipt_date"]
            df["調整金"] = df_master["adjustment_money"]
            df["入庫枚数"] = df_master["warehousing_number"]
            df["入庫重量"] = df_master["warehousing_weight"]
            df["ワークセンタ"] = df_master["ws"]
            df["請求先"] = df_master["billing_address"]
            df["払出先"] = df_master["payment_destination"]
            df["ＭＳ搬入先"] = df_master["ms_destination"]
            df["新材単価"] = df_master["new_material_price"]
            df["支給区分"] = df_master["provision_division"]
            df["運送単価"] = df_master["shipping_price"]
            df["コイルNo."] = df_master["coil_no"]
            df["注文No."] = df_master["order_no_1"]
            df["KLX工事NO"] = df_master["klx_construction_no"]
            df["登録日"] = df_master["registration_date_1"]
            df["ミル記号"] = df_master["mill_symbol"]
            df["オーダNo."] = df_master["order_no_2"]
            df["備考"] = df_master["remarks"]
            IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
            Save_file1 = tkinter.filedialog.asksaveasfilename(initialfile=str(datetime.date.today()), initialdir=IDir, title="保存箇所選択", filetypes=[("CSVファイル", "*.csv")])
            if len(Save_file1) == 0:
                return
            # データフレームの値をCSVファイルに抽出
            # df[['厚', '巾', '長さ', '調整金', '入庫枚数', '入庫重量', '新材単価', '運送単価']] = df[['厚', '巾', '長さ', '調整金', '入庫枚数', '入庫重量', '新材単価', '運送単価']].astype(float)
            # df[['仕入先CD', '納品番号', '材料CD', '部品番号', '部品番号＿色', '部品番号＿手順']] = df[['仕入先CD', '納品番号', '材料CD', '部品番号', '部品番号＿色', '部品番号＿手順']].astype(str)
            # df[['入庫日', 'ワークセンタ', '請求先', '払出先', 'ＭＳ搬入先', '支給区分', 'コイルNo.']] = df[['入庫日', 'ワークセンタ', '請求先', '払出先', 'ＭＳ搬入先', '支給区分', 'コイルNo.']].astype(str)
            # df[['注文No.', 'KLX工事NO', '登録日', 'ミル記号', 'オーダNo.', '備考']] = df[['注文No.', 'KLX工事NO', '登録日', 'ミル記号', 'オーダNo.', '備考']].astype(str)
            df.replace(0, "", inplace=True)
            df.replace(0.0, "", inplace=True)
            df.replace("0", "", inplace=True)
            df.replace("0.0", "", inplace=True)
            df.to_csv(Save_file1 + "_7525.csv", index=False, encoding='cp932')
            # hstへデータ移行
            df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_uni'), con=engine.connect())
            col_l = ["supplier_code", "delivery_number", "material_code", "thickness", "width", "length", "parts_no",
                     "parts_no_colour", "parts_no_procedure", "receipt_date", "adjustment_money", "warehousing_number",
                     "warehousing_weight", "ws", "billing_address", "payment_destination", "ms_destination",
                     "new_material_price", "provision_division", "shipping_price", "coil_no", "order_no_1",
                     "klx_construction_no", "registration_date_1", "mill_symbol", "order_no_2", "remarks", "processor",
                     "registration_date_2"]
            df = df.fillna("")
            table_name = "t_price.material_claim_uni_hst"
            sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            for r in df.itertuples():
                ans_l = []
                for c in col_l:
                    if c == "adjustment_money" or c == "new_material_price" or c == "shipping_price":
                        if getattr(r, c) != "":
                            ans_l.append(float(getattr(r, c)))
                        else:
                            ans_l.append(None)
                    elif c == "warehousing_number" or c == "warehousing_weight":
                        if getattr(r, c) != "":
                            ans_l.append(int(float(getattr(r, c))))
                        else:
                            ans_l.append(None)
                    elif c == "registration_date_1":
                        if getattr(r, c) != "":
                            ans_l.append(getattr(r, c))
                        else:
                            ans_l.append(None)
                    else:
                        ans_l.append(getattr(r, c))
                Cur.execute(sql, ans_l)
            Cur.execute("delete from t_price.material_claim_uni;")
            PGDB.commit()
            Cur.close()
            PGDB.close()
            tree.delete(*tree.get_children())
            messagebox.showinfo("完了", "処理完了")
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 内容削除
    def btn2_click():
        try:
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            Cur.execute("delete from t_price.material_claim_uni;")
            PGDB.commit()
            Cur.close()
            PGDB.close()
            tree.delete(*tree.get_children())
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 浅原・防府処理
    def btn3_click():
        # 処理開始
        def btn31_click():
            try:
                df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_uni_asa_hou'), con=engine.connect())
                for r in df.itertuples():
                    if r.supplier_code == "":
                        messagebox.showinfo("エラー", "仕入先コードが入力されていない項目があります。")
                        return
                    if r.thickness == "":
                        messagebox.showinfo("エラー", "板厚が入力されていない項目があります。")
                        return
                    if r.width == "":
                        messagebox.showinfo("エラー", "幅が入力されていない項目があります。")
                        return
                    if r.length == "":
                        messagebox.showinfo("エラー", "長さが記入されていない項目があります。")
                        return
                    if r.new_material_price == "":
                        messagebox.showinfo("エラー", "新材単価が入力されていない項目があります。")
                        return
                    if r.provision_division == "":
                        messagebox.showinfo("エラー", "支給区分が入力されていない項目があります。")
                        return
                    if r.klx_construction_no == "":
                        messagebox.showinfo("エラー", "KLX工事No.が入力されていない項目があります。")
                        return
                    if r.ws == "コイル購入":
                        messagebox.showinfo("エラー", "WSを変更、修正してください。")
                        return
                table_name_1 = "t_price.material_claim_uni"
                col_l = ["supplier_code", "delivery_number", "material_code", "thickness", "width", "length", "parts_no",
                         "parts_no_colour", "parts_no_procedure", "receipt_date", "adjustment_money", "warehousing_number",
                         "warehousing_weight", "ws", "billing_address", "payment_destination", "ms_destination",
                         "new_material_price", "provision_division", "shipping_price", "coil_no", "order_no_1",
                         "klx_construction_no", "registration_date_1", "mill_symbol", "order_no_2", "remarks", "processor",
                         "registration_date_2"]
                PGDB = psycopg2.connect(parameter)
                Cur = PGDB.cursor()
                sql_1 = f'INSERT INTO {table_name_1} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
                for i, r in enumerate(df.itertuples()):
                    ans_l = []
                    for c in col_l:
                        ans_l.append(getattr(r, c))
                    Cur.execute(sql_1, ans_l)
                    PGDB.commit()
                Cur.execute("delete from t_price.material_claim_uni_asa_hou;")
                tree30.delete(*tree30.get_children())
                PGDB.commit()
                Cur.close()
                PGDB.close()
                df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_uni'), con=engine.connect())
                df = df.fillna("").sort_values('delivery_number', ascending=True)
                tree.delete(*tree.get_children())
                i = 0
                for r in df.itertuples(index=False):
                    tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                    if i & 1:
                        tree.tag_configure(i, background="#CCFFFF")
                    i = i + 1
                for i, r in enumerate(tb_l):
                    r.delete(0, tk.END)
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # 内容削除
        def btn32_click():
            try:
                PGDB = psycopg2.connect(parameter)
                Cur = PGDB.cursor()
                Cur.execute("delete from t_price.material_claim_uni_asa_hou;")
                PGDB.commit()
                Cur.close()
                PGDB.close()
                for i, r in enumerate(tb_l):
                    r.delete(0, tk.END)
                tree30.delete(*tree30.get_children())
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # アプリケーション起動  未使用
        def btn33_click():
            app_path = os.getcwd() + '\program\driver\KLPD\KLPD2100.exe'
            pyperclip.copy('')
            subprocess.run(app_path)

        # クリップボード転記　　未使用
        def btn34_click():
            try:
                df_clip = pandas.read_clipboard()
                column_count = df_clip.shape[1]
                if int(column_count) != 20:
                    messagebox.showinfo("エラー", "クリップの内容が使用するデータではありません。")
                    return
                df = df_clip.drop(columns=df_clip.columns[:13], axis=1).fillna("")
                df = df.iloc[:, :-2]
                col_l = ["receipt_date", "material_cd", "quantity", "weight", "plant"]
                df.columns = col_l
                df_ans = df[(df['material_cd'].str.startswith("U"))]
                df_ans['quantity'] = df_ans['quantity'].map(lambda x: int(Decimal(str(x)).quantize(Decimal('0'), rounding=ROUND_HALF_UP)))
                df_ans['weight'] = df_ans['weight'].map(lambda x: int(Decimal(str(x)).quantize(Decimal('0'), rounding=ROUND_HALF_UP)))
                try:
                    df_ans["receipt_date"] = df_ans["receipt_date"].astype(int)
                    df_ans["receipt_date"] = df_ans["receipt_date"].astype(str)
                    df_ans["material_cd"] = df_ans["material_cd"].astype(str)
                    df_ans["quantity"] = df_ans["quantity"].astype(int)
                    df_ans["weight"] = df_ans["weight"].astype(int)
                    df_ans["plant"] = df_ans["plant"].astype(str)
                except Exception as ex:
                    messagebox.showinfo("エラー", "クリップ変換中にエラーが発生しました。\n再度、APPを開き、クリップを押して実行してみてください。\nもし繰り返されるようならシステム管理者へ連絡してください。")
                col_l = ["supplier_code", "delivery_number", "material_code", "thickness", "width", "length", "parts_no",
                         "parts_no_colour", "parts_no_procedure", "receipt_date", "adjustment_money", "warehousing_number",
                         "warehousing_weight", "ws", "billing_address", "payment_destination", "ms_destination",
                         "new_material_price", "provision_division", "shipping_price", "coil_no", "order_no_1",
                         "klx_construction_no", "registration_date_1", "mill_symbol", "order_no_2", "remarks", "processor",
                         "registration_date_2"]
                df = pandas.DataFrame(columns=col_l)
                df["receipt_date"] = df_ans["receipt_date"]
                df["material_code"] = df_ans["material_cd"]
                df["warehousing_number"] = df_ans["quantity"]
                df["warehousing_weight"] = df_ans["weight"]
                #df["supplier_code"] = "7525"
                df_mst = pandas.read_sql(sql=text('SELECT * FROM m_code.material_information'), con=engine.connect())
                for i, r in enumerate(df_mst.itertuples()):
                    df.loc[df['material_code'] == r.material_code, 'supplier_code'] = r.supplier_code
                    df.loc[df['material_code'] == r.material_code, 'parts_no'] = r.parts_no
                    df.loc[df['material_code'] == r.material_code, 'thickness'] = r.thickness
                    df.loc[df['material_code'] == r.material_code, 'width'] = r.width
                    df.loc[df['material_code'] == r.material_code, 'length'] = r.length
                    df.loc[df['material_code'] == r.material_code, 'ws'] = r.wc
                    df.loc[df['material_code'] == r.material_code, 'billing_address'] = r.billing_address
                    df.loc[df['material_code'] == r.material_code, 'payment_destination'] = r.payment_destination
                    df.loc[df['material_code'] == r.material_code, 'new_material_price'] = r.new_material_price
                    df.loc[df['material_code'] == r.material_code, 'provision_division'] = r.provision_division
                    df.loc[df['material_code'] == r.material_code, 'klx_construction_no'] = r.klx_construction_no
                no = "UK001"
                for r in df.itertuples():
                    df.loc[(df['material_code'] == r.material_code) & (df['receipt_date'] == r.receipt_date), 'delivery_number'] = no
                    no = no[2:5]
                    if int(no) <= 8:
                        no = int(no) + 1
                        no = "UK00" + str(no)
                    elif int(no) <= 98:
                        no = int(no) + 1
                        no = "UK0" + str(no)
                    else:
                        no = int(no) + 1
                        no = "UK" + str(no)
                df = df.fillna("").replace({None: ""})
                table_name_1 = "t_price.material_claim_uni_asa_hou"
                PGDB = psycopg2.connect(parameter)
                Cur = PGDB.cursor()
                Cur.execute("delete from t_price.material_claim_uni_asa_hou;")
                PGDB.commit()
                sql_1 = f'INSERT INTO {table_name_1} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
                login_name = getpass.getuser()
                dt = datetime.datetime.now()
                for i, r in enumerate(df.itertuples()):
                    ans_l = []
                    for c in col_l:
                        if (c == "adjustment_money" or c == "warehousing_number" or c == "warehousing_weight" or
                                c == "new_material_price" or c == "shipping_price"):
                            if getattr(r, c) != "":
                                ans_l.append(float(getattr(r, c)))
                            else:
                                ans_l.append(None)
                        elif c == "registration_date_1":
                            if getattr(r, c) != "":
                                ans_l.append(getattr(r, c))
                            else:
                                ans_l.append(None)
                        elif c == "processor":
                            ans_l.append(login_name)
                        elif c == "registration_date_2":
                            ans_l.append(dt)
                        else:
                            if getattr(r, c) != "":
                                ans_l.append(str(getattr(r, c)))
                            else:
                                ans_l.append("")
                    Cur.execute(sql_1, ans_l)
                    PGDB.commit()
                Cur.close()
                PGDB.close()
                df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_uni_asa_hou'), con=engine.connect())
                df = df.fillna("").sort_values('id', ascending=True)
                tree30.delete(*tree30.get_children())
                i = 0
                for r in df.itertuples(index=False):
                    tree30.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                    if i & 1:
                        tree30.tag_configure(i, background="#CCFFFF")
                    i = i + 1
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # 部分削除
        def btn35_click():
            try:
                item = tree30.focus()
                if item == "":
                    return
                values = tree30.item(item, "values")
                values = list(values)
                Answer1 = messagebox.askyesno("確認", "選択されている番号を削除しますが、よろしいですか？")
                if Answer1 is False:
                    return
                PGDB = psycopg2.connect(parameter)
                Cur = PGDB.cursor()
                Cur.execute("delete from t_price.material_claim_uni_asa_hou where id = %s;", (values[0],))
                PGDB.commit()
                Cur.close()
                PGDB.close()
                df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_uni_asa_hou'), con=engine.connect())
                df = df.fillna("").sort_values('id', ascending=True)
                tree30.delete(*tree30.get_children())
                i = 0
                for r in df.itertuples(index=False):
                    tree30.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                    if i & 1:
                        tree30.tag_configure(i, background="#CCFFFF")
                    i = i + 1
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # 修正
        def btn36_click():
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            item = tree30.focus()
            values = tree30.item(item, "values")
            id = values[0]
            login_name = getpass.getuser()
            dt = datetime.datetime.now()
            t_l = []
            for r in tb_l:
                t_l.append(r.get())
            col_l = ["supplier_code", "delivery_number", "material_code", "thickness", "width", "length", "parts_no",
                     "parts_no_colour", "parts_no_procedure", "receipt_date", "adjustment_money", "warehousing_number",
                     "warehousing_weight", "ws", "billing_address", "payment_destination", "ms_destination",
                     "new_material_price", "provision_division", "shipping_price", "coil_no", "order_no_1",
                     "klx_construction_no", "registration_date_1", "mill_symbol", "order_no_2", "remarks", "processor",
                     "registration_date_2"]
            table_name = "t_price.material_claim_uni_asa_hou"
            for i, r in enumerate(t_l):
                if col_l[i] == "processor":
                    Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (login_name, id,))
                elif col_l[i] == "registration_date_2":
                    Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (dt, id,))
                elif (col_l[i] == "adjustment_money" or col_l[i] == "warehousing_number"
                      or col_l[i] == "warehousing_weight" or col_l[i] == "new_material_price" or
                      col_l[i] == "shipping_price"):
                    if r != "":
                        Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (r, id,))
                    else:
                        Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (None, id,))
                elif col_l[i] == "registration_date_1":
                    if r != "":
                        Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (r, id,))
                    else:
                        Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (None, id,))
                else:
                    Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (r, id,))
            PGDB.commit()
            Cur.close()
            PGDB.close()
            df = pandas.read_sql(sql=text(f'SELECT * FROM {table_name}'), con=engine.connect())
            df = df.fillna("").sort_values('delivery_number', ascending=True)
            tree30.delete(*tree30.get_children())
            i = 0
            for r in df.itertuples(index=False):
                tree30.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                if i & 1:
                    tree30.tag_configure(i, background="#CCFFFF")
                i = i + 1
            for i, r in enumerate(tb_l):
                r.delete(0, tk.END)
            if saved_selection_30:
                tree30.selection_add(saved_selection_30)
                tree30.focus(saved_selection_30)
                tree30.selection_set(saved_selection_30)

        # 数量取得
        def btn37_click():
            try:
                date = datetime.date.today()
                year = date.year
                month = date.month
                day = date.day
                date_entry = datetime.date(int(year), int(month), int(day))
                one_months_ago = date_entry - datetime.timedelta(days=1 * 30)
                one_months_ago = one_months_ago.strftime("%Y%m")
                dt = tkinter.simpledialog.askstring(title="確認",
                                                    prompt="データの再読み込みを行います。\n表示を行いたい納期の年月を入力してください。\n（YYYYMM）",
                                                    initialvalue=str(one_months_ago))
                if dt is None or len(dt) != 6:
                    return
                query = 'SELECT * FROM KPS1_PROD.MTRL_ACPT_RSLT_TBL'  # 浅原、受入実績
                df_h = pandas.read_sql(sql=query, con=engine_kp00_h).fillna("")
                query = 'SELECT * FROM KPA1_PROD.MTRL_ACPT_RSLT_TBL'  # 浅原、受入実績
                df_a = pandas.read_sql(sql=query, con=engine_kp01_a).fillna("")
                col_l = ["supplier_code", "delivery_number", "material_code", "thickness", "width", "length", "parts_no",
                         "parts_no_colour", "parts_no_procedure", "receipt_date", "adjustment_money", "warehousing_number",
                         "warehousing_weight", "ws", "billing_address", "payment_destination", "ms_destination",
                         "new_material_price",
                         "provision_division", "shipping_price", "coil_no", "order_no_1", "klx_construction_no",
                         "registration_date_1", "mill_symbol", "order_no_2", "remarks", "processor", "registration_date_2"]
                df = pandas.DataFrame(columns=col_l)
                df_a = df_a[(df_a['mtrl_cd'].str.startswith("U")) & (df_a['acpt_dt'].str.startswith(dt))]
                df['material_code'] = df_a['mtrl_cd'].str.replace(' ', '')
                df['receipt_date'] = df_a['acpt_dt'].str[:8]
                df['warehousing_number'] = df_a['acpt_rslt_qty']
                df['warehousing_weight'] = df_a['acpt_rslt_wgt']
                df_dammy = pandas.DataFrame(columns=col_l)
                df_h = df_h[(df_h['mtrl_cd'].str.startswith("U")) & (df_h['acpt_dt'].str.startswith(dt))]
                df_dammy['material_code'] = df_h['mtrl_cd'].str.replace(' ', '')
                df_dammy['receipt_date'] = df_h['acpt_dt'].str[:8]
                df_dammy['warehousing_number'] = df_h['acpt_rslt_qty']
                df_dammy['warehousing_weight'] = df_h['acpt_rslt_wgt']
                df = pd.concat([df, df_dammy], ignore_index=True)
                df_mst = pandas.read_sql(sql=text('SELECT * FROM m_code.material_information'), con=engine.connect())
                for i, r in enumerate(df_mst.itertuples()):
                    df.loc[df['material_code'] == r.material_code, 'supplier_code'] = str(r.supplier_code)
                    df.loc[df['material_code'] == r.material_code, 'parts_no'] = str(r.parts_no)
                    df.loc[df['material_code'] == r.material_code, 'thickness'] = str(r.thickness)
                    df.loc[df['material_code'] == r.material_code, 'width'] = str(r.width)
                    df.loc[df['material_code'] == r.material_code, 'length'] = str(r.length)
                    df.loc[df['material_code'] == r.material_code, 'ws'] = str(r.wc)
                    df.loc[df['material_code'] == r.material_code, 'billing_address'] = str(r.billing_address)
                    df.loc[df['material_code'] == r.material_code, 'payment_destination'] = str(r.payment_destination)
                    df.loc[df['material_code'] == r.material_code, 'new_material_price'] = str(r.new_material_price)
                    df.loc[df['material_code'] == r.material_code, 'provision_division'] = str(r.provision_division)
                    df.loc[df['material_code'] == r.material_code, 'klx_construction_no'] = str(r.klx_construction_no)
                no = "UK001"
                for r in df.itertuples():
                    df.loc[(df['material_code'] == r.material_code) & (
                                df['receipt_date'] == r.receipt_date), 'delivery_number'] = str(no)
                    no = no[2:5]
                    if int(no) <= 8:
                        no = int(no) + 1
                        no = "UK00" + str(no)
                    elif int(no) <= 98:
                        no = int(no) + 1
                        no = "UK0" + str(no)
                    else:
                        no = int(no) + 1
                        no = "UK" + str(no)
                df = df.fillna("")
                table_name_1 = "t_price.material_claim_uni_asa_hou"
                PGDB = psycopg2.connect(parameter)
                Cur = PGDB.cursor()
                Cur.execute("delete from t_price.material_claim_uni_asa_hou;")
                PGDB.commit()
                sql_1 = f'INSERT INTO {table_name_1} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
                login_name = getpass.getuser()
                dt = datetime.datetime.now()
                for i, r in enumerate(df.itertuples()):
                    ans_l = []
                    for c in col_l:
                        if c == "adjustment_money" or c == "warehousing_weight" or c == "new_material_price" or c == "shipping_price":
                            if getattr(r, c) != "":
                                ans_l.append(float(getattr(r, c)))
                            else:
                                ans_l.append(None)
                        elif c == "warehousing_number":
                            if getattr(r, c) != "":
                                ans_l.append(int(float(getattr(r, c))))
                            else:
                                ans_l.append(None)
                        elif c == "registration_date_1":
                            if getattr(r, c) != "":
                                ans_l.append(getattr(r, c))
                            else:
                                ans_l.append(None)
                        elif c == "processor":
                            ans_l.append(login_name)
                        elif c == "registration_date_2":
                            ans_l.append(dt)
                        else:
                            if getattr(r, c) != "":
                                ans_l.append(str(getattr(r, c)))
                            else:
                                ans_l.append("")
                    Cur.execute(sql_1, ans_l)
                    PGDB.commit()
                Cur.close()
                PGDB.close()
                df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_uni_asa_hou'), con=engine.connect())
                df = df.fillna("").sort_values('id', ascending=True)
                tree30.delete(*tree30.get_children())
                i = 0
                for r in df.itertuples(index=False):
                    tree30.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                    if i & 1:
                        tree30.tag_configure(i, background="#CCFFFF")
                    i = i + 1
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # 内容取得
        def on_select(ev):
            try:
                """Treeviewでアイテムが選択された時のコールバック"""
                # 選択されたアイテムの値を取得
                item = tree30.focus()
                if item == "":
                    return
                values = tree30.item(item, "values")
                values = list(values)
                del values[0]
                # 値をテキストボックスにセット
                for i, r in enumerate(tb_l):
                    r.delete(0, tk.END)
                    r.insert(0, values[i])
                global saved_selection_30
                saved_selection_30 = tree30.selection()
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        def click30_close():
            sub_win_31.destroy()
            sub_win_32.destroy()

        # 確認画面
        sub_win_31 = tkinter.Tk()
        sub_win_31.title("請求書データ作成_浅原・防府")
        sub_win_31.geometry("1350x700")
        sub_frm_31 = ttk.Frame(sub_win_31)
        sub_frm_31.place(x=0, y=0, width=1350, height=700)
        l_tree = ["ID", "仕入先コード", "納品番号", "材料コード", "材料寸法_厚", "材料寸法_巾", "材料寸法_長", "部品番号", "部品番号_色", "部品番号_手順",
                  "入庫日", "調整金", "入庫枚数", "入庫重量", "ワークセンタ", "請求先", "払出先", "MS搬入先", "新材単価", "支給区分", "運送単価",
                  "コイルNo.", "注文No.", "KLX工事No.", "登録日", "ミル記号", "オーダNo.", "備考", "処理者", "処理日"]
        tree30 = ttk.Treeview(sub_win_31)
        l_tree_c = 0
        for r in l_tree:
            l_tree_c += 1
        tree30["columns"] = (", ".join([f"{i}" for i in range(l_tree_c)]))
        tree30["show"] = "headings"
        i = 0
        for r in l_tree:
            tree30.heading(i, text=r)
            tree30.column(i, width=100)
            i += 1
        tree30.place(x=10, y=50, height=600, width=1330, )
        scroll30 = tkinter.Scrollbar(tree30, orient=tkinter.VERTICAL, command=tree30.yview)
        scroll30.pack(side=tkinter.RIGHT, fill="y")
        tree30["yscrollcommand"] = scroll30.set
        scroll31 = tkinter.Scrollbar(tree30, orient=tkinter.HORIZONTAL, command=tree30.xview)
        scroll31.pack(side=tkinter.BOTTOM, fill="x")
        tree30["xscrollcommand"] = scroll31.set
        # ツリーでアイテムが選択されたときにon_select関数を呼び出すように設定
        tree30.bind("<<TreeviewSelect>>", on_select)
        sub_win_31.columnconfigure(0, weight=1)
        sub_win_31.rowconfigure(0, weight=1)
        sub_frm_31.columnconfigure(1, weight=1)
        sub_btn31 = ttk.Button(sub_frm_31, text="登録", width=100, command=btn31_click)
        sub_btn31.place(x=1140, y=650, width=80, height=30, anchor=tkinter.NW)
        sub_btn32 = ttk.Button(sub_frm_31, text="内容削除", width=100, command=btn32_click)
        sub_btn32.place(x=1240, y=650, width=80, height=30, anchor=tkinter.NW)
        #sub_btn33 = ttk.Button(sub_frm_31, text="APP起動", width=100, command=btn33_click)
        #sub_btn33.place(x=1140, y=10, width=80, height=30, anchor=tkinter.NW)
        #sub_btn34 = ttk.Button(sub_frm_31, text="クリップ取得", width=100, command=btn34_click)
        #sub_btn34.place(x=1240, y=10, width=80, height=30, anchor=tkinter.NW)
        sub_btn35 = ttk.Button(sub_frm_31, text="削除", width=100, command=btn35_click)
        sub_btn35.place(x=110, y=650, width=50, height=30, anchor=tkinter.NW)
        sub_btn37 = ttk.Button(sub_frm_31, text="実績取得", width=100, command=btn37_click)
        sub_btn37.place(x=1240, y=10, width=80, height=30, anchor=tkinter.NW)
        df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_uni_asa_hou'), con=engine.connect())
        df = df.fillna("").sort_values('id', ascending=True)
        tree30.delete(*tree30.get_children())
        i = 0
        for r in df.itertuples(index=False):
            tree30.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
            if i & 1:
                tree30.tag_configure(i, background="#CCFFFF")
            i = i + 1
        # 修正入力画面
        tb_l = []
        lb_l_1 = ["仕入先コード", "納品番号", "材料コード", "材料寸法_厚", "材料寸法_巾", "材料寸法_長", "部品番号", "部品番号_色", "部品番号_手順",
                  "入庫日", "調整金", "入庫枚数", "入庫重量", "ワークセンタ", "請求先", "払出先", "MS搬入先"]
        lb_l_2 = ["新材単価", "支給区分", "運送単価",  "コイルNo.", "注文No.", "KLX工事No.", "登録日", "ミル記号", "オーダNo.", "備考",
                  "処理者", "処理日"]
        sub_win_32 = tkinter.Tk()
        sub_win_32.title("請求書データ作成編集_浅原・防府")
        sub_win_32.geometry("1350x700")
        sub_frm_32 = ttk.Frame(sub_win_32)
        sub_frm_32.place(x=0, y=0, width=1350, height=700)
        y = 0
        for i1 in lb_l_1:
            lb_1 = ttk.Label(sub_frm_32, text=i1, font=("", 15))
            lb_1.place(x=10, y=10 + y, width=150, height=30, anchor=tkinter.NW)
            tb_1 = ttk.Entry(sub_frm_32, font=("", 15))
            tb_1.place(x=160, y=10 + y, width=200, height=30, anchor=tkinter.NW)
            tb_l.append(tb_1)
            y += 40
        y = 0
        for i2 in lb_l_2:
            lb_2 = ttk.Label(sub_frm_32, text=i2, font=("", 15))
            lb_2.place(x=400, y=10 + y, width=150, height=30, anchor=tkinter.NW)
            tb_2 = ttk.Entry(sub_frm_32, font=("", 15))
            tb_2.place(x=560, y=10 + y, width=200, height=30, anchor=tkinter.NW)
            tb_l.append(tb_2)
            y += 40
        sub_btn36 = tkinter.Button(sub_frm_32, text="修正", width=100, command=btn36_click)
        sub_btn36.place(x=1200, y=650, width=100, height=30, anchor=tkinter.NW)
        sub_win_32.columnconfigure(0, weight=1)
        sub_win_32.rowconfigure(0, weight=1)
        sub_frm_32.columnconfigure(1, weight=1)
        # 最大化ボタンを無効にする
        sub_win_31.resizable(False, False)
        sub_win_32.resizable(False, False)
        sub_win_31.protocol("WM_DELETE_WINDOW", click30_close)
        sub_win_32.protocol("WM_DELETE_WINDOW", click30_close)
        sub_win_31.mainloop()
        sub_win_32.mainloop()

    # カヤ工業処理
    def btn4_click():
        # 登録
        def btn41_click():
            try:
                df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_uni_kaya'), con=engine.connect())
                df_ans = df[(df['content_check'] == int(0))]
                if not df_ans.empty:
                    messagebox.showinfo("エラー", "確認していない内容があります。\n全ての項目を確認済にして、再度実行してください。")
                    return
                table_name_1 = "t_price.material_claim_uni"
                col_l = ["supplier_code", "delivery_number", "material_code", "thickness", "width", "length", "parts_no",
                         "parts_no_colour", "parts_no_procedure", "receipt_date", "adjustment_money", "warehousing_number",
                         "warehousing_weight", "ws", "billing_address", "payment_destination", "ms_destination",
                         "new_material_price", "provision_division", "shipping_price", "coil_no", "order_no_1",
                         "klx_construction_no", "registration_date_1", "mill_symbol", "order_no_2", "remarks", "processor",
                         "registration_date_2"]
                PGDB = psycopg2.connect(parameter)
                Cur = PGDB.cursor()
                sql_1 = f'INSERT INTO {table_name_1} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
                for i, r in enumerate(df.itertuples()):
                    ans_l = []
                    for c in col_l:
                        ans_l.append(getattr(r, c))
                    Cur.execute(sql_1, ans_l)
                    PGDB.commit()
                Cur.execute("delete from t_price.material_claim_uni_kaya;")
                tree40.delete(*tree40.get_children())
                PGDB.commit()
                Cur.close()
                PGDB.close()
                df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_uni'), con=engine.connect())
                df = df.fillna("").sort_values('delivery_number', ascending=True)
                tree.delete(*tree.get_children())
                i = 0
                for r in df.itertuples(index=False):
                    tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                    if i & 1:
                        tree.tag_configure(i, background="#CCFFFF")
                    i = i + 1
                for i, r in enumerate(tb_l):
                    r.delete(0, tk.END)
                ck_1.deselect()
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # 削除
        def btn42_click():
            try:
                PGDB = psycopg2.connect(parameter)
                Cur = PGDB.cursor()
                Cur.execute("delete from t_price.material_claim_uni_kaya;")
                PGDB.commit()
                Cur.close()
                PGDB.close()
                for i, r in enumerate(tb_l):
                    r.delete(0, tk.END)
                tree40.delete(*tree40.get_children())
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # 再構築
        def btn43_click():
            try:
                date = datetime.date.today()
                year = date.year
                month = date.month
                day = date.day
                date_entry = datetime.date(int(year), int(month), int(day))
                one_months_ago = date_entry - datetime.timedelta(days=1 * 30)
                one_months_ago = one_months_ago.strftime("%Y%m")
                dt = tkinter.simpledialog.askstring(title="確認", prompt="データの再読み込みを行います。\n表示を行いたい納期の年月を入力してください。\n（YYYYMM）", initialvalue=str(one_months_ago))
                if dt is None:
                    return
                year = dt[0:4]
                month = dt[4:6]
                #last_day = calendar.monthrange(int(year), int(month))
                #s_time = datetime.datetime(int(year), int(month), int(1))
                #e_time = datetime.datetime(int(year), int(month), int(last_day[1]), 23, 59, 59)
                df_hst = pandas.read_sql(sql=text('SELECT * FROM t_material_order.material_order_uni_hst'), con=engine.connect())
                df_hst = df_hst[(df_hst['plant'] == int(9)) & (df_hst['request_year'] == dt)].fillna("")  # & (df_hst['processing_date'] <= e_time)
                if df_hst.empty:
                    messagebox.showinfo("エラー", "処理を行うデータがありません。")
                    return
                df_mst = pandas.read_sql(sql=text('SELECT * FROM m_code.material_information'), con=engine.connect())
                col_l = ["supplier_code", "delivery_number", "material_code", "thickness", "width", "length", "parts_no",
                         "parts_no_colour", "parts_no_procedure", "receipt_date", "adjustment_money", "warehousing_number",
                         "warehousing_weight", "ws", "billing_address", "payment_destination", "ms_destination",
                         "new_material_price", "provision_division", "shipping_price", "coil_no", "order_no_1",
                         "klx_construction_no", "registration_date_1", "mill_symbol", "order_no_2", "remarks", "processor",
                         "registration_date_2", "content_check"]
                df = pandas.DataFrame(columns=col_l)
                for i, r in enumerate(df_hst.itertuples()):
                    date_entry = datetime.date(int(year), int(month), int(r.request_date_1))
                    next_month_date = date_entry + relativedelta(months=0)
                    next_month_date = next_month_date.strftime("%Y%m%d")
                    ans_l = [r.parts_no, next_month_date, r.production_1]
                    df_dammy = pandas.DataFrame([ans_l], columns=['parts_no', 'receipt_date', 'warehousing_weight'])
                    df = pandas.concat([df, df_dammy], ignore_index=True)
                    for row in df_mst.itertuples():
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'material_code'] = row.material_code
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'supplier_code'] = row.supplier_code
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'thickness'] = row.thickness
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'width'] = row.width
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'length'] = row.length
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'ws'] = row.wc
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'billing_address'] = row.billing_address
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'payment_destination'] = row.payment_destination
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'new_material_price'] = row.new_material_price
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'provision_division'] = row.provision_division
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'klx_construction_no'] = row.klx_construction_no
                    if r.request_date_2 != "":
                        date_entry = datetime.date(int(year), int(month), int(r.request_date_2))
                        next_month_date = date_entry + relativedelta(months=0)
                        next_month_date = next_month_date.strftime("%Y%m%d")
                        ans_l = [r.parts_no, next_month_date, r.production_2]
                        df_dammy = pandas.DataFrame([ans_l], columns=['parts_no', 'receipt_date', 'warehousing_weight'])
                        df = pandas.concat([df, df_dammy], ignore_index=True)
                        for row in df_mst.itertuples():
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'material_code'] = row.material_code
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'supplier_code'] = row.supplier_code
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'thickness'] = row.thickness
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'width'] = row.width
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'length'] = row.length
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'ws'] = row.wc
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'billing_address'] = row.billing_address
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'payment_destination'] = row.payment_destination
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'new_material_price'] = row.new_material_price
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'provision_division'] = row.provision_division
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'klx_construction_no'] = row.klx_construction_no
                    if r.request_date_3 != "":
                        date_entry = datetime.date(int(year), int(month), int(r.request_date_3))
                        next_month_date = date_entry + relativedelta(months=0)
                        next_month_date = next_month_date.strftime("%Y%m%d")
                        ans_l = [r.parts_no, next_month_date, r.production_3]
                        df_dammy = pandas.DataFrame([ans_l], columns=['parts_no', 'receipt_date', 'warehousing_weight'])
                        df = pandas.concat([df, df_dammy], ignore_index=True)
                        for row in df_mst.itertuples():
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'material_code'] = row.material_code
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'supplier_code'] = row.supplier_code
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'thickness'] = row.thickness
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'width'] = row.width
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'length'] = row.length
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'ws'] = row.wc
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'billing_address'] = row.billing_address
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'payment_destination'] = row.payment_destination
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'new_material_price'] = row.new_material_price
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'provision_division'] = row.provision_division
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'klx_construction_no'] = row.klx_construction_no
                    if r.request_date_4 != "":
                        date_entry = datetime.date(int(year), int(month), int(r.request_date_4))
                        next_month_date = date_entry + relativedelta(months=0)
                        next_month_date = next_month_date.strftime("%Y%m%d")
                        ans_l = [r.parts_no, next_month_date, r.production_4]
                        df_dammy = pandas.DataFrame([ans_l], columns=['parts_no', 'receipt_date', 'warehousing_weight'])
                        df = pandas.concat([df, df_dammy], ignore_index=True)
                        for row in df_mst.itertuples():
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'material_code'] = row.material_code
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'supplier_code'] = row.supplier_code
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'thickness'] = row.thickness
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'width'] = row.width
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'length'] = row.length
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'ws'] = row.wc
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'billing_address'] = row.billing_address
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'payment_destination'] = row.payment_destination
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'new_material_price'] = row.new_material_price
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'provision_division'] = row.provision_division
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'klx_construction_no'] = row.klx_construction_no
                    if r.request_date_5 != "":
                        date_entry = datetime.date(int(year), int(month), int(r.request_date_5))
                        next_month_date = date_entry + relativedelta(months=0)
                        next_month_date = next_month_date.strftime("%Y%m%d")
                        ans_l = [r.parts_no, next_month_date, r.production_5]
                        df_dammy = pandas.DataFrame([ans_l], columns=['parts_no', 'receipt_date', 'warehousing_weight'])
                        df = pandas.concat([df, df_dammy], ignore_index=True)
                        for row in df_mst.itertuples():
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'material_code'] = row.material_code
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'supplier_code'] = row.supplier_code
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'thickness'] = row.thickness
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'width'] = row.width
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'length'] = row.length
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'ws'] = row.wc
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'billing_address'] = row.billing_address
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'payment_destination'] = row.payment_destination
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'new_material_price'] = row.new_material_price
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'provision_division'] = row.provision_division
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'klx_construction_no'] = row.klx_construction_no
                no = "UKK001"
                for r in df.itertuples():
                    df.loc[(df['parts_no'] == r.parts_no) & (df['receipt_date'] == r.receipt_date), 'delivery_number'] = no
                    no = no[3:6]
                    if int(no) <= 8:
                        no = int(no) + 1
                        no = "UKK00" + str(no)
                    elif int(no) <= 98:
                        no = int(no) + 1
                        no = "UKK0" + str(no)
                    else:
                        no = int(no) + 1
                        no = "UKK" + str(no)
                df['content_check'] = 0
                # 受入実績反映
                ans = calendar.monthrange(int(dt[0:4]), int(dt[4:6]))[1]
                year_s = datetime.datetime.strptime(str(dt[0:4]) + "-" + str(dt[4:6]) + "-" + "01","%Y-%m-%d").date()
                year_e = datetime.datetime.strptime(str(dt[0:4]) + "-" + str(dt[4:6]) + "-" + str(ans),"%Y-%m-%d").date()
                df_acc = pandas.read_sql(sql=text('SELECT * FROM t_achievements.outsourcing_material_acceptance'), con=engine.connect())
                df_acc = df_acc[(df_acc['receipt_date'] >= year_s) & (df_acc['receipt_date'] <= year_e) & (df_acc['code'] == "1090")]
                df_acc = df_acc[df_acc['material_code'].str.startswith('U')]
                for i, r in enumerate(df_acc.itertuples()):
                    data = str(r.receipt_date).replace("-", "")
                    df.loc[(df['material_code'] == r.material_code) & (df['receipt_date'] == data), 'warehousing_number'] = 1
                    df.loc[(df['material_code'] == r.material_code) & (df['receipt_date'] == data), 'warehousing_weight'] = int(r.quantity_1)
                    df.loc[(df['material_code'] == r.material_code) & (df['receipt_date'] == data), 'content_check'] = 1
                df = df.fillna("").replace({None: ""})
                table_name_1 = "t_price.material_claim_uni_kaya"
                PGDB = psycopg2.connect(parameter)
                Cur = PGDB.cursor()
                Cur.execute("delete from t_price.material_claim_uni_kaya;")
                PGDB.commit()
                sql_1 = f'INSERT INTO {table_name_1} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
                login_name = getpass.getuser()
                for i, r in enumerate(df.itertuples()):
                    ans_l = []
                    for c in col_l:
                        if c == "adjustment_money" or c == "warehousing_number" or c == "warehousing_weight" or c == "new_material_price" or c == "shipping_price":
                            if getattr(r, c) != "":
                                ans_l.append(float(getattr(r, c)))
                            else:
                                ans_l.append(None)
                        elif c == "registration_date_1":
                            if getattr(r, c) != "":
                                ans_l.append(getattr(r, c))
                            else:
                                ans_l.append(None)
                        elif c == "processor":
                            ans_l.append(login_name)
                        elif c == "registration_date_2":
                            ans_l.append(datetime.datetime.now())
                        elif c == "content_check":
                            ans_l.append(getattr(r, c))
                        else:
                            if getattr(r, c) != "":
                                ans_l.append(str(getattr(r, c)))
                            else:
                                ans_l.append("")
                    Cur.execute(sql_1, ans_l)
                    PGDB.commit()
                Cur.close()
                PGDB.close()
                df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_uni_kaya'), con=engine.connect())
                df = df.fillna("").sort_values('receipt_date', ascending=True)
                tree40.delete(*tree40.get_children())
                i = 0
                for r in df.itertuples(index=False):
                    tree40.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                    tree40.tag_configure(i, background="#FFFFFF")
                    if i & 1:
                        tree40.tag_configure(i, background="#CCFFFF")
                    if int(float(r.content_check)) == 0:
                        tree40.tag_configure(i, background="#FFA5E1")
                    i = i + 1
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # 確認済み
        def btn44_click():
            try:
                PGDB = psycopg2.connect(parameter)
                Cur = PGDB.cursor()
                item = tree40.focus()
                values = tree40.item(item, "values")
                id = values[0]
                login_name = getpass.getuser()
                t_l = []
                for r in tb_l:
                    t_l.append(r.get())
                col_l = ["supplier_code", "delivery_number", "material_code", "thickness", "width", "length", "parts_no",
                         "parts_no_colour", "parts_no_procedure", "receipt_date", "adjustment_money", "warehousing_number",
                         "warehousing_weight", "ws", "billing_address", "payment_destination", "ms_destination",
                         "new_material_price", "provision_division", "shipping_price", "coil_no", "order_no_1",
                         "klx_construction_no", "registration_date_1", "mill_symbol", "order_no_2", "remarks", "processor",
                         "registration_date_2"]
                table_name = "t_price.material_claim_uni_kaya"
                for i, r in enumerate(t_l):
                    if col_l[i] == "processor" or col_l[i] == "registration_date_2":
                        continue
                    elif col_l[i] == "adjustment_money" or col_l[i] == "warehousing_number" or col_l[i] == "warehousing_weight" or col_l[i] == "new_material_price" or col_l[i] == "shipping_price" or col_l[i] == "registration_date_1":
                        if r == "":
                            continue
                    Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (r, id,))
                if bln1.get() is True:
                    Cur.execute(f'update {table_name} set content_check = %s, processor = %s, registration_date_2 = %s where id = %s;',
                                (int(1), login_name, datetime.datetime.now(), id,))
                else:
                    Cur.execute(f'update {table_name} set content_check = %s, processor = %s, registration_date_2 = %s where id = %s;',
                                (int(0), login_name, datetime.datetime.now(), id,))
                PGDB.commit()
                Cur.close()
                PGDB.close()
                df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_uni_kaya'), con=engine.connect())
                df = df.fillna("").sort_values('delivery_number', ascending=True)
                tree40.delete(*tree40.get_children())
                i = 0
                for r in df.itertuples(index=False):
                    tree40.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                    tree40.tag_configure(i, background="#FFFFFF")
                    if i & 1:
                        tree40.tag_configure(i, background="#CCFFFF")
                    if int(float(r.content_check)) == 0:
                        tree40.tag_configure(i, background="#FFA5E1")
                    i = i + 1
                for i, r in enumerate(tb_l):
                    r.delete(0, tk.END)
                if saved_selection_40:
                    tree40.selection_add(saved_selection_40)
                    tree40.focus(saved_selection_40)
                    tree40.selection_set(saved_selection_40)
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # 部分削除
        def btn45_click():
            try:
                item = tree40.focus()
                if item == "":
                    return
                values = tree40.item(item, "values")
                values = list(values)
                Answer1 = messagebox.askyesno("確認", "選択されている番号を削除しますが、よろしいですか？")
                if Answer1 is False:
                    return
                PGDB = psycopg2.connect(parameter)
                Cur = PGDB.cursor()
                Cur.execute("delete from t_price.material_claim_uni_kaya where id = %s;", (values[0],))
                PGDB.commit()
                Cur.close()
                PGDB.close()
                df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_uni_kaya'), con=engine.connect())
                df = df.fillna("").sort_values('id', ascending=True)
                tree40.delete(*tree40.get_children())
                i = 0
                for r in df.itertuples(index=False):
                    tree40.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                    if i & 1:
                        tree40.tag_configure(i, background="#CCFFFF")
                    i = i + 1
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # 内容取得
        def on_select(ev):
            try:
                """Treeviewでアイテムが選択された時のコールバック"""
                # 選択されたアイテムの値を取得
                item = tree40.focus()
                if item == "":
                    return
                values = tree40.item(item, "values")
                values = list(values)
                del values[0]
                # 値をテキストボックスにセット
                for i, r in enumerate(tb_l):
                    r.delete(0, tk.END)
                    r.insert(0, values[i])
                if int(values[29]) == 0:
                    ck_1.deselect()
                else:
                    ck_1.select()
                global saved_selection_40
                saved_selection_40 = tree40.selection()
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        def click40_close():
            sub_win_41.destroy()
            sub_win_42.destroy()
        # 確認画面
        sub_win_41 = tkinter.Tk()
        sub_win_41.title("請求書データ作成_カヤ工業")
        sub_win_41.geometry("1350x700")
        sub_frm_41 = ttk.Frame(sub_win_41)
        sub_frm_41.place(x=0, y=0, width=1350, height=700)
        l_tree = ["ID", "仕入先コード", "納品番号", "材料コード", "材料寸法_厚", "材料寸法_巾", "材料寸法_長", "部品番号",
                  "部品番号_色", "部品番号_手順", "入庫日", "調整金", "入庫枚数", "入庫重量", "ワークセンタ", "請求先", "払出先",
                  "MS搬入先", "新材単価", "支給区分", "運送単価", "コイルNo.", "注文No.", "KLX工事No.", "登録日", "ミル記号",
                  "オーダNo.", "備考", "処理者", "処理日", "項目確認"]
        tree40 = ttk.Treeview(sub_win_41)
        l_tree_c = 0
        for r in l_tree:
            l_tree_c += 1
        tree40["columns"] = (", ".join([f"{i}" for i in range(l_tree_c)]))
        tree40["show"] = "headings"
        i = 0
        for r in l_tree:
            tree40.heading(i, text=r)
            tree40.column(i, width=100)
            i += 1
        tree40.place(x=10, y=50, height=600, width=1330, )
        scroll40 = tkinter.Scrollbar(tree40, orient=tkinter.VERTICAL, command=tree40.yview)
        scroll40.pack(side=tkinter.RIGHT, fill="y")
        tree40["yscrollcommand"] = scroll40.set
        scroll41 = tkinter.Scrollbar(tree40, orient=tkinter.HORIZONTAL, command=tree40.xview)
        scroll41.pack(side=tkinter.BOTTOM, fill="x")
        tree40["xscrollcommand"] = scroll41.set
        # ツリーでアイテムが選択されたときにon_select関数を呼び出すように設定
        tree40.bind("<<TreeviewSelect>>", on_select)
        sub_win_41.columnconfigure(0, weight=1)
        sub_win_41.rowconfigure(0, weight=1)
        sub_frm_41.columnconfigure(1, weight=1)
        sub_btn41 = ttk.Button(sub_frm_41, text="登録", width=100, command=btn41_click)
        sub_btn41.place(x=1140, y=650, width=80, height=30, anchor=tkinter.NW)
        sub_btn42 = ttk.Button(sub_frm_41, text="内容削除", width=100, command=btn42_click)
        sub_btn42.place(x=1240, y=650, width=80, height=30, anchor=tkinter.NW)
        sub_btn43 = ttk.Button(sub_frm_41, text="再取得", width=100, command=btn43_click)
        sub_btn43.place(x=1140, y=10, width=80, height=30, anchor=tkinter.NW)
        sub_btn44 = ttk.Button(sub_frm_41, text="削除", width=50, command=btn45_click)
        sub_btn44.place(x=110, y=650, width=50, height=30, anchor=tkinter.NW)
        df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_uni_kaya'), con=engine.connect())
        df = df.fillna("").sort_values('id', ascending=True)
        tree40.delete(*tree40.get_children())
        i = 0
        for r in df.itertuples(index=False):
            tree40.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
            tree40.tag_configure(i, background="#FFFFFF")
            if i & 1:
                tree40.tag_configure(i, background="#CCFFFF")
            if int(float(r.content_check)) == 0:
                tree40.tag_configure(i, background="#FFA5E1")
            i = i + 1
        # 修正入力画面
        tb_l = []
        lb_l_1 = ["仕入先コード", "納品番号", "材料コード", "材料寸法_厚", "材料寸法_巾", "材料寸法_長", "部品番号", "部品番号_色", "部品番号_手順",
                  "入庫日", "調整金", "入庫枚数", "入庫重量", "ワークセンタ", "請求先", "払出先", "MS搬入先"]
        lb_l_2 = ["新材単価", "支給区分", "運送単価", "コイルNo.", "注文No.", "KLX工事No.", "登録日", "ミル記号", "オーダNo.", "備考",
                  "処理者", "処理日"]
        sub_win_42 = tkinter.Tk()
        sub_win_42.title("請求書データ作成編集_カヤ工業")
        sub_win_42.geometry("1350x700")
        sub_frm_42 = ttk.Frame(sub_win_42)
        sub_frm_42.place(x=0, y=0, width=1350, height=700)
        y = 0
        for i1 in lb_l_1:
            lb_1 = ttk.Label(sub_frm_42, text=i1, font=("", 15))
            lb_1.place(x=10, y=10 + y, width=150, height=30, anchor=tkinter.NW)
            tb_1 = ttk.Entry(sub_frm_42, font=("", 15))
            tb_1.place(x=160, y=10 + y, width=200, height=30, anchor=tkinter.NW)
            tb_l.append(tb_1)
            y += 40
        y = 0
        for i2 in lb_l_2:
            lb_2 = ttk.Label(sub_frm_42, text=i2, font=("", 15))
            lb_2.place(x=400, y=10 + y, width=150, height=30, anchor=tkinter.NW)
            tb_2 = ttk.Entry(sub_frm_42, font=("", 15))
            tb_2.place(x=560, y=10 + y, width=200, height=30, anchor=tkinter.NW)
            tb_l.append(tb_2)
            y += 40
        bln1 = tkinter.BooleanVar(master=sub_frm_42)
        ck_1 = tkinter.Checkbutton(sub_win_42, text='確認済', variable=bln1, font=("", 15), command=btn44_click)
        ck_1.place(x=1200, y=650, width=100, height=30, anchor=tkinter.NW)
        sub_win_42.columnconfigure(0, weight=1)
        sub_win_42.rowconfigure(0, weight=1)
        sub_frm_42.columnconfigure(1, weight=1)
        # 最大化ボタンを無効にする
        sub_win_41.resizable(False, False)
        sub_win_42.resizable(False, False)
        sub_win_41.protocol("WM_DELETE_WINDOW", click40_close)
        sub_win_42.protocol("WM_DELETE_WINDOW", click40_close)
        sub_win_41.mainloop()
        sub_win_42.mainloop()

    # 井口鉄工所処理
    def btn5_click():
        # 登録
        def btn51_click():
            try:
                df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_uni_ino'), con=engine.connect())
                df_ans = df[(df['content_check'] == int(0))]
                if not df_ans.empty:
                    messagebox.showinfo("エラー", "確認していない内容があります。\n全ての項目を確認済にして、再度実行してください。")
                    return
                table_name_1 = "t_price.material_claim_uni"
                col_l = ["supplier_code", "delivery_number", "material_code", "thickness", "width", "length", "parts_no",
                         "parts_no_colour", "parts_no_procedure", "receipt_date", "adjustment_money", "warehousing_number",
                         "warehousing_weight", "ws", "billing_address", "payment_destination", "ms_destination",
                         "new_material_price", "provision_division", "shipping_price", "coil_no", "order_no_1",
                         "klx_construction_no", "registration_date_1", "mill_symbol", "order_no_2", "remarks", "processor",
                         "registration_date_2"]
                PGDB = psycopg2.connect(parameter)
                Cur = PGDB.cursor()
                sql_1 = f'INSERT INTO {table_name_1} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
                for i, r in enumerate(df.itertuples()):
                    ans_l = []
                    for c in col_l:
                        ans_l.append(getattr(r, c))
                    Cur.execute(sql_1, ans_l)
                    PGDB.commit()
                Cur.execute("delete from t_price.material_claim_uni_ino;")
                tree50.delete(*tree50.get_children())
                PGDB.commit()
                Cur.close()
                PGDB.close()
                df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_uni'), con=engine.connect())
                df = df.fillna("").sort_values('delivery_number', ascending=True)
                tree.delete(*tree.get_children())
                i = 0
                for r in df.itertuples(index=False):
                    tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                    if i & 1:
                        tree.tag_configure(i, background="#CCFFFF")
                    i = i + 1
                for i, r in enumerate(tb_l):
                    r.delete(0, tk.END)
                ck_1.deselect()
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # 削除
        def btn52_click():
            try:
                PGDB = psycopg2.connect(parameter)
                Cur = PGDB.cursor()
                Cur.execute("delete from t_price.material_claim_uni_ino;")
                PGDB.commit()
                Cur.close()
                PGDB.close()
                for i, r in enumerate(tb_l):
                    r.delete(0, tk.END)
                tree50.delete(*tree50.get_children())
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # 再構築
        def btn53_click():
            try:
                date = datetime.date.today()
                year = date.year
                month = date.month
                day = date.day
                date_entry = datetime.date(int(year), int(month), int(day))
                one_months_ago = date_entry - datetime.timedelta(days=1 * 30)
                one_months_ago = one_months_ago.strftime("%Y%m")
                dt = tkinter.simpledialog.askstring(title="確認", prompt="データの再読み込みを行います。\n表示を行いたい納期の年月を入力してください。\n（YYYYMM）", initialvalue=str(one_months_ago))
                if dt is None:
                    return
                year = dt[0:4]
                month = dt[4:6]
                #last_day = calendar.monthrange(int(year), int(month))
                #s_time = datetime.datetime(int(year), int(month), int(1))
                #e_time = datetime.datetime(int(year), int(month), int(last_day[1]), 23, 59, 59)
                df_hst = pandas.read_sql(sql=text('SELECT * FROM t_material_order.material_order_uni_hst'), con=engine.connect())
                df_hst = df_hst[(df_hst['plant'] == int(8)) & (df_hst['request_year'] == dt)].fillna("")  # & (df_hst['processing_date'] <= e_time)
                if df_hst.empty:
                    messagebox.showinfo("エラー", "処理を行うデータがありません。")
                    return
                df_mst = pandas.read_sql(sql=text('SELECT * FROM m_code.material_information'), con=engine.connect())
                col_l = ["supplier_code", "delivery_number", "material_code", "thickness", "width", "length", "parts_no",
                         "parts_no_colour", "parts_no_procedure", "receipt_date", "adjustment_money", "warehousing_number",
                         "warehousing_weight", "ws", "billing_address", "payment_destination", "ms_destination",
                         "new_material_price", "provision_division", "shipping_price", "coil_no", "order_no_1",
                         "klx_construction_no", "registration_date_1", "mill_symbol", "order_no_2", "remarks", "processor",
                         "registration_date_2", "content_check"]
                df = pandas.DataFrame(columns=col_l)
                for i, r in enumerate(df_hst.itertuples()):
                    date_entry = datetime.date(int(year), int(month), int(r.request_date_1))
                    next_month_date = date_entry + relativedelta(months=0)
                    next_month_date = next_month_date.strftime("%Y%m%d")
                    ans_l = [r.parts_no, next_month_date, r.production_1]
                    df_dammy = pandas.DataFrame([ans_l], columns=['parts_no', 'receipt_date', 'warehousing_weight'])
                    df = pandas.concat([df, df_dammy], ignore_index=True)
                    for row in df_mst.itertuples():
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'material_code'] = row.material_code
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'supplier_code'] = row.supplier_code
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'thickness'] = row.thickness
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'width'] = row.width
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'length'] = row.length
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'ws'] = row.wc
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'billing_address'] = row.billing_address
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'payment_destination'] = row.payment_destination
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'new_material_price'] = row.new_material_price
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'provision_division'] = row.provision_division
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'klx_construction_no'] = row.klx_construction_no
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'content_check'] = int(0)
                    if r.request_date_2 != "":
                        date_entry = datetime.date(int(year), int(month), int(r.request_date_2))
                        next_month_date = date_entry + relativedelta(months=0)
                        next_month_date = next_month_date.strftime("%Y%m%d")
                        ans_l = [r.parts_no, next_month_date, r.production_2]
                        df_dammy = pandas.DataFrame([ans_l], columns=['parts_no', 'receipt_date', 'warehousing_weight'])
                        df = pandas.concat([df, df_dammy], ignore_index=True)
                        for row in df_mst.itertuples():
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'material_code'] = row.material_code
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'supplier_code'] = row.supplier_code
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'thickness'] = row.thickness
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'width'] = row.width
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'length'] = row.length
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'ws'] = row.wc
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'billing_address'] = row.billing_address
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'payment_destination'] = row.payment_destination
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'new_material_price'] = row.new_material_price
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'provision_division'] = row.provision_division
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'klx_construction_no'] = row.klx_construction_no
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'content_check'] = int(0)
                    if r.request_date_3 != "":
                        date_entry = datetime.date(int(year), int(month), int(r.request_date_3))
                        next_month_date = date_entry + relativedelta(months=0)
                        next_month_date = next_month_date.strftime("%Y%m%d")
                        ans_l = [r.parts_no, next_month_date, r.production_3]
                        df_dammy = pandas.DataFrame([ans_l], columns=['parts_no', 'receipt_date', 'warehousing_weight'])
                        df = pandas.concat([df, df_dammy], ignore_index=True)
                        for row in df_mst.itertuples():
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'material_code'] = row.material_code
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'supplier_code'] = row.supplier_code
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'thickness'] = row.thickness
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'width'] = row.width
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'length'] = row.length
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'ws'] = row.wc
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'billing_address'] = row.billing_address
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'payment_destination'] = row.payment_destination
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'new_material_price'] = row.new_material_price
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'provision_division'] = row.provision_division
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'klx_construction_no'] = row.klx_construction_no
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'content_check'] = int(0)
                    if r.request_date_4 != "":
                        date_entry = datetime.date(int(year), int(month), int(r.request_date_4))
                        next_month_date = date_entry + relativedelta(months=0)
                        next_month_date = next_month_date.strftime("%Y%m%d")
                        ans_l = [r.parts_no, next_month_date, r.production_4]
                        df_dammy = pandas.DataFrame([ans_l], columns=['parts_no', 'receipt_date', 'warehousing_weight'])
                        df = pandas.concat([df, df_dammy], ignore_index=True)
                        for row in df_mst.itertuples():
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'material_code'] = row.material_code
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'supplier_code'] = row.supplier_code
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'thickness'] = row.thickness
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'width'] = row.width
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'length'] = row.length
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'ws'] = row.wc
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'billing_address'] = row.billing_address
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'payment_destination'] = row.payment_destination
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'new_material_price'] = row.new_material_price
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'provision_division'] = row.provision_division
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'klx_construction_no'] = row.klx_construction_no
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'content_check'] = int(0)
                    if r.request_date_5 != "":
                        date_entry = datetime.date(int(year), int(month), int(r.request_date_5))
                        next_month_date = date_entry + relativedelta(months=0)
                        next_month_date = next_month_date.strftime("%Y%m%d")
                        ans_l = [r.parts_no, next_month_date, r.production_5]
                        df_dammy = pandas.DataFrame([ans_l], columns=['parts_no', 'receipt_date', 'warehousing_weight'])
                        df = pandas.concat([df, df_dammy], ignore_index=True)
                        for row in df_mst.itertuples():
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'material_code'] = row.material_code
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'supplier_code'] = row.supplier_code
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'thickness'] = row.thickness
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'width'] = row.width
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'length'] = row.length
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'ws'] = row.wc
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'billing_address'] = row.billing_address
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'payment_destination'] = row.payment_destination
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'new_material_price'] = row.new_material_price
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'provision_division'] = row.provision_division
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'klx_construction_no'] = row.klx_construction_no
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'content_check'] = int(0)
                no = "UKI001"
                for r in df.itertuples():
                    df.loc[(df['parts_no'] == r.parts_no) & (df['receipt_date'] == r.receipt_date), 'delivery_number'] = no
                    no = no[3:6]
                    if int(no) <= 8:
                        no = int(no) + 1
                        no = "UKI00" + str(no)
                    elif int(no) <= 98:
                        no = int(no) + 1
                        no = "UKI0" + str(no)
                    else:
                        no = int(no) + 1
                        no = "UKI" + str(no)
                df = df.fillna("").replace({None: ""})
                table_name_1 = "t_price.material_claim_uni_ino"
                PGDB = psycopg2.connect(parameter)
                Cur = PGDB.cursor()
                Cur.execute("delete from t_price.material_claim_uni_ino;")
                PGDB.commit()
                sql_1 = f'INSERT INTO {table_name_1} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
                login_name = getpass.getuser()
                for i, r in enumerate(df.itertuples()):
                    ans_l = []
                    for c in col_l:
                        if c == "adjustment_money" or c == "warehousing_number" or c == "warehousing_weight" or c == "new_material_price" or c == "shipping_price":
                            if getattr(r, c) != "":
                                ans_l.append(float(getattr(r, c)))
                            else:
                                ans_l.append(None)
                        elif c == "registration_date_1":
                            if getattr(r, c) != "":
                                ans_l.append(getattr(r, c))
                            else:
                                ans_l.append(None)
                        elif c == "processor":
                            ans_l.append(login_name)
                        elif c == "registration_date_2":
                            ans_l.append(datetime.datetime.now())
                        elif c == "content_check":
                            ans_l.append(int(0))
                        else:
                            if getattr(r, c) != "":
                                ans_l.append(str(getattr(r, c)))
                            else:
                                ans_l.append("")
                    Cur.execute(sql_1, ans_l)
                    PGDB.commit()
                Cur.close()
                PGDB.close()
                df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_uni_ino'), con=engine.connect())
                df = df.fillna("").sort_values('receipt_date', ascending=True)
                tree50.delete(*tree50.get_children())
                i = 0
                for r in df.itertuples(index=False):
                    tree50.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                    if i & 1:
                        tree50.tag_configure(i, background="#CCFFFF")
                    i = i + 1
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # 確認済み
        def btn54_click():
            try:
                PGDB = psycopg2.connect(parameter)
                Cur = PGDB.cursor()
                item = tree50.focus()
                values = tree50.item(item, "values")
                id = values[0]
                login_name = getpass.getuser()
                t_l = []
                for r in tb_l:
                    t_l.append(r.get())
                col_l = ["supplier_code", "delivery_number", "material_code", "thickness", "width", "length", "parts_no",
                         "parts_no_colour", "parts_no_procedure", "receipt_date", "adjustment_money", "warehousing_number",
                         "warehousing_weight", "ws", "billing_address", "payment_destination", "ms_destination",
                         "new_material_price", "provision_division", "shipping_price", "coil_no", "order_no_1",
                         "klx_construction_no", "registration_date_1", "mill_symbol", "order_no_2", "remarks", "processor",
                         "registration_date_2"]
                table_name = "t_price.material_claim_uni_ino"
                for i, r in enumerate(t_l):
                    if col_l[i] == "processor" or col_l[i] == "registration_date_2":
                        continue
                    elif col_l[i] == "adjustment_money" or col_l[i] == "warehousing_number" or col_l[i] == "warehousing_weight" or col_l[i] == "new_material_price" or col_l[i] == "shipping_price" or col_l[i] == "registration_date_1":
                        if r == "":
                            continue
                    Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (r, id,))
                if bln1.get() is True:
                    Cur.execute(
                        f'update {table_name} set content_check = %s, processor = %s, registration_date_2 = %s where id = %s;',
                        (int(1), login_name, datetime.datetime.now(), id,))
                else:
                    Cur.execute(
                        f'update {table_name} set content_check = %s, processor = %s, registration_date_2 = %s where id = %s;',
                        (int(0), login_name, datetime.datetime.now(), id,))
                PGDB.commit()
                Cur.close()
                PGDB.close()
                df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_uni_ino'), con=engine.connect())
                df = df.fillna("").sort_values('delivery_number', ascending=True)
                tree50.delete(*tree50.get_children())
                i = 0
                for r in df.itertuples(index=False):
                    tree50.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                    if i & 1:
                        tree50.tag_configure(i, background="#CCFFFF")
                    i = i + 1
                for i, r in enumerate(tb_l):
                    r.delete(0, tk.END)
                if saved_selection_50:
                    tree50.selection_add(saved_selection_50)
                    tree50.focus(saved_selection_50)
                    tree50.selection_set(saved_selection_50)
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # 一部削除
        def btn55_click():
            try:
                item = tree50.focus()
                if item == "":
                    return
                values = tree50.item(item, "values")
                values = list(values)
                Answer1 = messagebox.askyesno("確認", "選択されている番号を削除しますが、よろしいですか？")
                if Answer1 is False:
                    return
                PGDB = psycopg2.connect(parameter)
                Cur = PGDB.cursor()
                Cur.execute("delete from t_price.material_claim_uni_ino where id = %s;", (values[0],))
                PGDB.commit()
                Cur.close()
                PGDB.close()
                df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_uni_ino'), con=engine.connect())
                df = df.fillna("").sort_values('id', ascending=True)
                tree50.delete(*tree50.get_children())
                i = 0
                for r in df.itertuples(index=False):
                    tree50.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                    if i & 1:
                        tree50.tag_configure(i, background="#CCFFFF")
                    i = i + 1
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # 内容取得
        def on_select(ev):
            try:
                """Treeviewでアイテムが選択された時のコールバック"""
                # 選択されたアイテムの値を取得
                item = tree50.focus()
                if item == "":
                    return
                values = tree50.item(item, "values")
                values = list(values)
                del values[0]
                # 値をテキストボックスにセット
                for i, r in enumerate(tb_l):
                    r.delete(0, tk.END)
                    r.insert(0, values[i])
                if int(values[29]) == 0:
                    ck_1.deselect()
                else:
                    ck_1.select()
                global saved_selection_50
                saved_selection_50 = tree50.selection()
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        def click50_close():
            sub_win_51.destroy()
            sub_win_52.destroy()

        # 確認画面
        sub_win_51 = tkinter.Tk()
        sub_win_51.title("請求書データ作成_井口鉄工所")
        sub_win_51.geometry("1350x700")
        sub_frm_51 = ttk.Frame(sub_win_51)
        sub_frm_51.place(x=0, y=0, width=1350, height=700)
        l_tree = ["ID", "仕入先コード", "納品番号", "材料コード", "材料寸法_厚", "材料寸法_巾", "材料寸法_長", "部品番号", "部品番号_色", "部品番号_手順",
                  "入庫日", "調整金", "入庫枚数", "入庫重量", "ワークセンタ", "請求先", "払出先", "MS搬入先", "新材単価", "支給区分", "運送単価",
                  "コイルNo.", "注文No.", "KLX工事No.", "登録日", "ミル記号", "オーダNo.", "備考", "処理者", "処理日", "項目確認"]
        tree50 = ttk.Treeview(sub_win_51)
        l_tree_c = 0
        for r in l_tree:
            l_tree_c += 1
        tree50["columns"] = (", ".join([f"{i}" for i in range(l_tree_c)]))
        tree50["show"] = "headings"
        i = 0
        for r in l_tree:
            tree50.heading(i, text=r)
            tree50.column(i, width=100)
            i += 1
        tree50.place(x=10, y=50, height=600, width=1330, )
        scroll50 = tkinter.Scrollbar(tree50, orient=tkinter.VERTICAL, command=tree50.yview)
        scroll50.pack(side=tkinter.RIGHT, fill="y")
        tree50["yscrollcommand"] = scroll50.set
        scroll51 = tkinter.Scrollbar(tree50, orient=tkinter.HORIZONTAL, command=tree50.xview)
        scroll51.pack(side=tkinter.BOTTOM, fill="x")
        tree50["xscrollcommand"] = scroll51.set
        # ツリーでアイテムが選択されたときにon_select関数を呼び出すように設定
        tree50.bind("<<TreeviewSelect>>", on_select)
        sub_win_51.columnconfigure(0, weight=1)
        sub_win_51.rowconfigure(0, weight=1)
        sub_frm_51.columnconfigure(1, weight=1)
        sub_btn51 = ttk.Button(sub_frm_51, text="登録", width=100, command=btn51_click)
        sub_btn51.place(x=1140, y=650, width=80, height=30, anchor=tkinter.NW)
        sub_btn52 = ttk.Button(sub_frm_51, text="内容削除", width=100, command=btn52_click)
        sub_btn52.place(x=1240, y=650, width=80, height=30, anchor=tkinter.NW)
        sub_btn53 = ttk.Button(sub_frm_51, text="再取得", width=100, command=btn53_click)
        sub_btn53.place(x=1140, y=10, width=80, height=30, anchor=tkinter.NW)
        sub_btn54 = ttk.Button(sub_frm_51, text="削除", width=50, command=btn55_click)
        sub_btn54.place(x=110, y=650, width=50, height=30, anchor=tkinter.NW)
        df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_uni_ino'), con=engine.connect())
        df = df.fillna("").sort_values('id', ascending=True)
        tree50.delete(*tree50.get_children())
        i = 0
        for r in df.itertuples(index=False):
            tree50.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
            if i & 1:
                tree50.tag_configure(i, background="#CCFFFF")
            i = i + 1
        # 修正入力画面
        tb_l = []
        lb_l_1 = ["仕入先コード", "納品番号", "材料コード", "材料寸法_厚", "材料寸法_巾", "材料寸法_長", "部品番号", "部品番号_色",
                  "部品番号_手順", "入庫日", "調整金", "入庫枚数", "入庫重量", "ワークセンタ", "請求先", "払出先", "MS搬入先"]
        lb_l_2 = ["新材単価", "支給区分", "運送単価", "コイルNo.", "注文No.", "KLX工事No.", "登録日", "ミル記号", "オーダNo.",
                  "備考", "処理者", "処理日"]
        sub_win_52 = tkinter.Tk()
        sub_win_52.title("請求書データ作成編集_カヤ工業")
        sub_win_52.geometry("1350x700")
        sub_frm_52 = ttk.Frame(sub_win_52)
        sub_frm_52.place(x=0, y=0, width=1350, height=700)
        y = 0
        for i1 in lb_l_1:
            lb_1 = ttk.Label(sub_frm_52, text=i1, font=("", 15))
            lb_1.place(x=10, y=10 + y, width=150, height=30, anchor=tkinter.NW)
            tb_1 = ttk.Entry(sub_frm_52, font=("", 15))
            tb_1.place(x=160, y=10 + y, width=200, height=30, anchor=tkinter.NW)
            tb_l.append(tb_1)
            y += 40
        y = 0
        for i2 in lb_l_2:
            lb_2 = ttk.Label(sub_frm_52, text=i2, font=("", 15))
            lb_2.place(x=400, y=10 + y, width=150, height=30, anchor=tkinter.NW)
            tb_2 = ttk.Entry(sub_frm_52, font=("", 15))
            tb_2.place(x=560, y=10 + y, width=200, height=30, anchor=tkinter.NW)
            tb_l.append(tb_2)
            y += 40
        bln1 = tkinter.BooleanVar(master=sub_frm_52)
        ck_1 = tkinter.Checkbutton(sub_win_52, text='確認済', variable=bln1, font=("", 15), command=btn54_click)
        ck_1.place(x=1200, y=650, width=100, height=30, anchor=tkinter.NW)
        sub_win_52.columnconfigure(0, weight=1)
        sub_win_52.rowconfigure(0, weight=1)
        sub_frm_52.columnconfigure(1, weight=1)
        # 最大化ボタンを無効にする
        sub_win_51.resizable(False, False)
        sub_win_52.resizable(False, False)
        sub_win_51.protocol("WM_DELETE_WINDOW", click50_close)
        sub_win_52.protocol("WM_DELETE_WINDOW", click50_close)
        sub_win_51.mainloop()
        sub_win_52.mainloop()

    # サンテック処理
    def btn6_click():
        # 登録
        def btn61_click():
            try:
                df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_uni_san'), con=engine.connect())
                df_ans = df[(df['content_check'] == int(0))]
                if not df_ans.empty:
                    messagebox.showinfo("エラー", "確認していない内容があります。\n全ての項目を確認済にして、再度実行してください。")
                    return
                table_name_1 = "t_price.material_claim_uni"
                col_l = ["supplier_code", "delivery_number", "material_code", "thickness", "width", "length", "parts_no",
                         "parts_no_colour", "parts_no_procedure", "receipt_date", "adjustment_money", "warehousing_number",
                         "warehousing_weight", "ws", "billing_address", "payment_destination", "ms_destination",
                         "new_material_price", "provision_division", "shipping_price", "coil_no", "order_no_1",
                         "klx_construction_no", "registration_date_1", "mill_symbol", "order_no_2", "remarks", "processor",
                         "registration_date_2"]
                PGDB = psycopg2.connect(parameter)
                Cur = PGDB.cursor()
                sql_1 = f'INSERT INTO {table_name_1} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
                for i, r in enumerate(df.itertuples()):
                    ans_l = []
                    for c in col_l:
                        ans_l.append(getattr(r, c))
                    Cur.execute(sql_1, ans_l)
                    PGDB.commit()
                Cur.execute("delete from t_price.material_claim_uni_ino;")
                tree60.delete(*tree60.get_children())
                PGDB.commit()
                Cur.close()
                PGDB.close()
                df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_uni'), con=engine.connect())
                df = df.fillna("").sort_values('delivery_number', ascending=True)
                tree.delete(*tree.get_children())
                i = 0
                for r in df.itertuples(index=False):
                    tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                    if i & 1:
                        tree.tag_configure(i, background="#CCFFFF")
                    i = i + 1
                for i, r in enumerate(tb_l):
                    r.delete(0, tk.END)
                ck_1.deselect()
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # 削除
        def btn62_click():
            try:
                PGDB = psycopg2.connect(parameter)
                Cur = PGDB.cursor()
                Cur.execute("delete from t_price.material_claim_uni_san;")
                PGDB.commit()
                Cur.close()
                PGDB.close()
                for i, r in enumerate(tb_l):
                    r.delete(0, tk.END)
                tree60.delete(*tree60.get_children())
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # 再構築
        def btn63_click():
            try:
                date = datetime.date.today()
                year = date.year
                month = date.month
                day = date.day
                date_entry = datetime.date(int(year), int(month), int(day))
                one_months_ago = date_entry - datetime.timedelta(days=1 * 30)
                one_months_ago = one_months_ago.strftime("%Y%m")
                dt = tkinter.simpledialog.askstring(title="確認", prompt="データの再読み込みを行います。\n表示を行いたい納期の年月を入力してください。\n（YYYYMM）", initialvalue=str(one_months_ago))
                if dt is None:
                    return
                year = dt[0:4]
                month = dt[4:6]
                #last_day = calendar.monthrange(int(year), int(month))
                #s_time = datetime.datetime(int(year), int(month), int(1))
                #e_time = datetime.datetime(int(year), int(month), int(last_day[1]), 23, 59, 59)
                df_hst = pandas.read_sql(sql=text('SELECT * FROM t_material_order.material_order_uni_hst'), con=engine.connect())
                df_hst = df_hst[(df_hst['plant'] == int(6)) & (df_hst['request_year'] == dt)].fillna("")  # & (df_hst['request_year'] <= e_time)
                if df_hst.empty:
                    messagebox.showinfo("エラー", "処理を行うデータがありません。")
                    return
                df_mst = pandas.read_sql(sql=text('SELECT * FROM m_code.material_information'), con=engine.connect())
                col_l = ["supplier_code", "delivery_number", "material_code", "thickness", "width", "length", "parts_no",
                         "parts_no_colour", "parts_no_procedure", "receipt_date", "adjustment_money", "warehousing_number",
                         "warehousing_weight", "ws", "billing_address", "payment_destination", "ms_destination",
                         "new_material_price", "provision_division", "shipping_price", "coil_no", "order_no_1",
                         "klx_construction_no", "registration_date_1", "mill_symbol", "order_no_2", "remarks", "processor",
                         "registration_date_2", "content_check"]
                df = pandas.DataFrame(columns=col_l)
                for i, r in enumerate(df_hst.itertuples()):
                    date_entry = datetime.date(int(year), int(month), int(r.request_date_1))
                    next_month_date = date_entry + relativedelta(months=0)
                    next_month_date = next_month_date.strftime("%Y%m%d")
                    ans_l = [r.parts_no, next_month_date, r.production_1]
                    df_dammy = pandas.DataFrame([ans_l], columns=['parts_no', 'receipt_date', 'warehousing_weight'])
                    df = pandas.concat([df, df_dammy], ignore_index=True)
                    for row in df_mst.itertuples():
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'material_code'] = row.material_code
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'supplier_code'] = row.supplier_code
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'thickness'] = row.thickness
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'width'] = row.width
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'length'] = row.length
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'ws'] = row.wc
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'billing_address'] = row.billing_address
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'payment_destination'] = row.payment_destination
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'new_material_price'] = row.new_material_price
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'provision_division'] = row.provision_division
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'klx_construction_no'] = row.klx_construction_no
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'content_check'] = int(0)
                    if r.request_date_2 != "":
                        date_entry = datetime.date(int(year), int(month), int(r.request_date_2))
                        next_month_date = date_entry + relativedelta(months=0)
                        next_month_date = next_month_date.strftime("%Y%m%d")
                        ans_l = [r.parts_no, next_month_date, r.production_2]
                        df_dammy = pandas.DataFrame([ans_l], columns=['parts_no', 'receipt_date', 'warehousing_weight'])
                        df = pandas.concat([df, df_dammy], ignore_index=True)
                        for row in df_mst.itertuples():
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'material_code'] = row.material_code
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'supplier_code'] = row.supplier_code
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'thickness'] = row.thickness
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'width'] = row.width
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'length'] = row.length
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'ws'] = row.wc
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'billing_address'] = row.billing_address
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'payment_destination'] = row.payment_destination
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'new_material_price'] = row.new_material_price
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'provision_division'] = row.provision_division
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'klx_construction_no'] = row.klx_construction_no
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'content_check'] = int(0)
                    if r.request_date_3 != "":
                        date_entry = datetime.date(int(year), int(month), int(r.request_date_3))
                        next_month_date = date_entry + relativedelta(months=0)
                        next_month_date = next_month_date.strftime("%Y%m%d")
                        ans_l = [r.parts_no, next_month_date, r.production_3]
                        df_dammy = pandas.DataFrame([ans_l], columns=['parts_no', 'receipt_date', 'warehousing_weight'])
                        df = pandas.concat([df, df_dammy], ignore_index=True)
                        for row in df_mst.itertuples():
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'material_code'] = row.material_code
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'supplier_code'] = row.supplier_code
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'thickness'] = row.thickness
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'width'] = row.width
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'length'] = row.length
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'ws'] = row.wc
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'billing_address'] = row.billing_address
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'payment_destination'] = row.payment_destination
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'new_material_price'] = row.new_material_price
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'provision_division'] = row.provision_division
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'klx_construction_no'] = row.klx_construction_no
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'content_check'] = int(0)
                    if r.request_date_4 != "":
                        date_entry = datetime.date(int(year), int(month), int(r.request_date_4))
                        next_month_date = date_entry + relativedelta(months=0)
                        next_month_date = next_month_date.strftime("%Y%m%d")
                        ans_l = [r.parts_no, next_month_date, r.production_4]
                        df_dammy = pandas.DataFrame([ans_l], columns=['parts_no', 'receipt_date', 'warehousing_weight'])
                        df = pandas.concat([df, df_dammy], ignore_index=True)
                        for row in df_mst.itertuples():
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'material_code'] = row.material_code
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'supplier_code'] = row.supplier_code
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'thickness'] = row.thickness
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'width'] = row.width
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'length'] = row.length
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'ws'] = row.wc
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'billing_address'] = row.billing_address
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'payment_destination'] = row.payment_destination
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'new_material_price'] = row.new_material_price
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'provision_division'] = row.provision_division
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'klx_construction_no'] = row.klx_construction_no
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'content_check'] = int(0)
                    if r.request_date_5 != "":
                        date_entry = datetime.date(int(year), int(month), int(r.request_date_5))
                        next_month_date = date_entry + relativedelta(months=0)
                        next_month_date = next_month_date.strftime("%Y%m%d")
                        ans_l = [r.parts_no, next_month_date, r.production_5]
                        df_dammy = pandas.DataFrame([ans_l], columns=['parts_no', 'receipt_date', 'warehousing_weight'])
                        df = pandas.concat([df, df_dammy], ignore_index=True)
                        for row in df_mst.itertuples():
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'material_code'] = row.material_code
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'supplier_code'] = row.supplier_code
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'thickness'] = row.thickness
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'width'] = row.width
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'length'] = row.length
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'ws'] = row.wc
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'billing_address'] = row.billing_address
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'payment_destination'] = row.payment_destination
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'new_material_price'] = row.new_material_price
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'provision_division'] = row.provision_division
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'klx_construction_no'] = row.klx_construction_no
                            df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'content_check'] = int(0)
                no = "UKS001"
                for r in df.itertuples():
                    df.loc[(df['parts_no'] == r.parts_no) & (df['receipt_date'] == r.receipt_date), 'delivery_number'] = no
                    no = no[3:6]
                    if int(no) <= 8:
                        no = int(no) + 1
                        no = "UKS00" + str(no)
                    elif int(no) <= 98:
                        no = int(no) + 1
                        no = "UKS0" + str(no)
                    else:
                        no = int(no) + 1
                        no = "UKS" + str(no)
                df['content_check'] = 0
                # 受入実績反映
                ans = calendar.monthrange(int(dt[0:4]), int(dt[4:6]))[1]
                year_s = datetime.datetime.strptime(str(dt[0:4]) + "-" + str(dt[4:6]) + "-" + "01", "%Y-%m-%d").date()
                year_e = datetime.datetime.strptime(str(dt[0:4]) + "-" + str(dt[4:6]) + "-" + str(ans),"%Y-%m-%d").date()
                df_acc = pandas.read_sql(sql=text('SELECT * FROM t_achievements.outsourcing_material_acceptance'), con=engine.connect())
                df_acc = df_acc[(df_acc['receipt_date'] >= year_s) & (df_acc['receipt_date'] <= year_e) & (df_acc['code'] == "2737")]
                df_acc = df_acc[df_acc['material_code'].str.startswith('U')]
                for i, r in enumerate(df_acc.itertuples()):
                    data = str(r.receipt_date).replace("-", "")
                    df.loc[(df['material_code'] == r.material_code) & (df['receipt_date'] == data), 'warehousing_number'] = 1
                    df.loc[(df['material_code'] == r.material_code) & (df['receipt_date'] == data), 'warehousing_weight'] = int(r.quantity_1)
                    df.loc[(df['material_code'] == r.material_code) & (df['receipt_date'] == data), 'content_check'] = 1
                df = df.fillna("").replace({None: ""})
                table_name_1 = "t_price.material_claim_uni_san"
                PGDB = psycopg2.connect(parameter)
                Cur = PGDB.cursor()
                Cur.execute("delete from t_price.material_claim_uni_san;")
                PGDB.commit()
                sql_1 = f'INSERT INTO {table_name_1} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
                login_name = getpass.getuser()
                for i, r in enumerate(df.itertuples()):
                    ans_l = []
                    for c in col_l:
                        if c == "adjustment_money" or c == "warehousing_number" or c == "warehousing_weight" or c == "new_material_price" or c == "shipping_price":
                            if getattr(r, c) != "":
                                ans_l.append(float(getattr(r, c)))
                            else:
                                ans_l.append(None)
                        elif c == "registration_date_1":
                            if getattr(r, c) != "":
                                ans_l.append(getattr(r, c))
                            else:
                                ans_l.append(None)
                        elif c == "processor":
                            ans_l.append(login_name)
                        elif c == "registration_date_2":
                            ans_l.append(datetime.datetime.now())
                        else:
                            if getattr(r, c) != "":
                                ans_l.append(str(getattr(r, c)))
                            else:
                                ans_l.append("")
                    Cur.execute(sql_1, ans_l)
                    PGDB.commit()
                Cur.close()
                PGDB.close()
                df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_uni_san'), con=engine.connect())
                df = df.fillna("").sort_values('receipt_date', ascending=True)
                tree60.delete(*tree60.get_children())
                i = 0
                for r in df.itertuples(index=False):
                    tree60.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                    tree60.tag_configure(i, background="#FFFFFF")
                    if i & 1:
                        tree60.tag_configure(i, background="#CCFFFF")
                    if int(float(r.content_check)) == 0:
                        tree60.tag_configure(i, background="#FFA5E1")
                    i = i + 1
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # 確認済み
        def btn64_click():
            try:
                PGDB = psycopg2.connect(parameter)
                Cur = PGDB.cursor()
                item = tree60.focus()
                values = tree60.item(item, "values")
                id = values[0]
                login_name = getpass.getuser()
                t_l = []
                for r in tb_l:
                    t_l.append(r.get())
                col_l = ["supplier_code", "delivery_number", "material_code", "thickness", "width", "length", "parts_no",
                         "parts_no_colour", "parts_no_procedure", "receipt_date", "adjustment_money", "warehousing_number",
                         "warehousing_weight", "ws", "billing_address", "payment_destination", "ms_destination",
                         "new_material_price", "provision_division", "shipping_price", "coil_no", "order_no_1",
                         "klx_construction_no", "registration_date_1", "mill_symbol", "order_no_2", "remarks", "processor",
                         "registration_date_2"]
                table_name = "t_price.material_claim_uni_san"
                for i, r in enumerate(t_l):
                    if col_l[i] == "processor" or col_l[i] == "registration_date_2":
                        continue
                    elif col_l[i] == "adjustment_money" or col_l[i] == "warehousing_number" or col_l[i] == "warehousing_weight" or col_l[i] == "new_material_price" or col_l[i] == "shipping_price" or col_l[i] == "registration_date_1":
                        if r == "":
                            continue
                    Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (r, id,))
                if bln1.get() is True:
                    Cur.execute(
                        f'update {table_name} set content_check = %s, processor = %s, registration_date_2 = %s where id = %s;',
                        (int(1), login_name, datetime.datetime.now(), id,))
                else:
                    Cur.execute(
                        f'update {table_name} set content_check = %s, processor = %s, registration_date_2 = %s where id = %s;',
                        (int(0), login_name, datetime.datetime.now(), id,))
                PGDB.commit()
                Cur.close()
                PGDB.close()
                df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_uni_san'), con=engine.connect())
                df = df.fillna("").sort_values('delivery_number', ascending=True)
                tree60.delete(*tree60.get_children())
                i = 0
                for r in df.itertuples(index=False):
                    tree60.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                    tree60.tag_configure(i, background="#FFFFFF")
                    if i & 1:
                        tree60.tag_configure(i, background="#CCFFFF")
                    if int(float(r.content_check)) == 0:
                        tree60.tag_configure(i, background="#FFA5E1")
                    i = i + 1
                for i, r in enumerate(tb_l):
                    r.delete(0, tk.END)
                if saved_selection_60:
                    tree60.selection_add(saved_selection_60)
                    tree60.focus(saved_selection_60)
                    tree60.selection_set(saved_selection_60)
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # 部分削除
        def btn65_click():
            try:
                item = tree60.focus()
                if item == "":
                    return
                values = tree60.item(item, "values")
                values = list(values)
                Answer1 = messagebox.askyesno("確認", "選択されている番号を削除しますが、よろしいですか？")
                if Answer1 is False:
                    return
                PGDB = psycopg2.connect(parameter)
                Cur = PGDB.cursor()
                Cur.execute("delete from t_price.material_claim_uni_san where id = %s;", (values[0],))
                PGDB.commit()
                Cur.close()
                PGDB.close()
                df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_uni_san'), con=engine.connect())
                df = df.fillna("").sort_values('id', ascending=True)
                tree60.delete(*tree60.get_children())
                i = 0
                for r in df.itertuples(index=False):
                    tree60.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                    if i & 1:
                        tree60.tag_configure(i, background="#CCFFFF")
                    i = i + 1
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # 内容取得
        def on_select(ev):
            try:
                """Treeviewでアイテムが選択された時のコールバック"""
                # 選択されたアイテムの値を取得
                item = tree60.focus()
                if item == "":
                    return
                values = tree60.item(item, "values")
                values = list(values)
                del values[0]
                # 値をテキストボックスにセット
                for i, r in enumerate(tb_l):
                    r.delete(0, tk.END)
                    r.insert(0, values[i])
                if int(values[29]) == 0:
                    ck_1.deselect()
                else:
                    ck_1.select()
                global saved_selection_60
                saved_selection_60 = tree60.selection()
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        def click60_close():
            sub_win_61.destroy()
            sub_win_62.destroy()

        # 確認画面
        sub_win_61 = tkinter.Tk()
        sub_win_61.title("請求書データ作成_サンテック")
        sub_win_61.geometry("1350x700")
        sub_frm_61 = ttk.Frame(sub_win_61)
        sub_frm_61.place(x=0, y=0, width=1350, height=700)
        l_tree = ["ID", "仕入先コード", "納品番号", "材料コード", "材料寸法_厚", "材料寸法_巾", "材料寸法_長", "部品番号", "部品番号_色", "部品番号_手順",
                  "入庫日", "調整金", "入庫枚数", "入庫重量", "ワークセンタ", "請求先", "払出先", "MS搬入先", "新材単価", "支給区分", "運送単価",
                  "コイルNo.", "注文No.", "KLX工事No.", "登録日", "ミル記号", "オーダNo.", "備考", "処理者", "処理日", "項目確認"]
        tree60 = ttk.Treeview(sub_win_61)
        l_tree_c = 0
        for r in l_tree:
            l_tree_c += 1
        tree60["columns"] = (", ".join([f"{i}" for i in range(l_tree_c)]))
        tree60["show"] = "headings"
        i = 0
        for r in l_tree:
            tree60.heading(i, text=r)
            tree60.column(i, width=100)
            i += 1
        tree60.place(x=10, y=50, height=600, width=1330, )
        scroll60 = tkinter.Scrollbar(tree60, orient=tkinter.VERTICAL, command=tree60.yview)
        scroll60.pack(side=tkinter.RIGHT, fill="y")
        tree60["yscrollcommand"] = scroll60.set
        scroll61 = tkinter.Scrollbar(tree60, orient=tkinter.HORIZONTAL, command=tree60.xview)
        scroll61.pack(side=tkinter.BOTTOM, fill="x")
        tree60["xscrollcommand"] = scroll61.set
        # ツリーでアイテムが選択されたときにon_select関数を呼び出すように設定
        tree60.bind("<<TreeviewSelect>>", on_select)
        sub_win_61.columnconfigure(0, weight=1)
        sub_win_61.rowconfigure(0, weight=1)
        sub_frm_61.columnconfigure(1, weight=1)
        sub_btn61 = ttk.Button(sub_frm_61, text="登録", width=100, command=btn61_click)
        sub_btn61.place(x=1140, y=650, width=80, height=30, anchor=tkinter.NW)
        sub_btn62 = ttk.Button(sub_frm_61, text="内容削除", width=100, command=btn62_click)
        sub_btn62.place(x=1240, y=650, width=80, height=30, anchor=tkinter.NW)
        sub_btn63 = ttk.Button(sub_frm_61, text="再取得", width=100, command=btn63_click)
        sub_btn63.place(x=1140, y=10, width=80, height=30, anchor=tkinter.NW)
        sub_btn64 = ttk.Button(sub_frm_61, text="削除", width=50, command=btn65_click)
        sub_btn64.place(x=110, y=650, width=50, height=30, anchor=tkinter.NW)
        df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_uni_san'), con=engine.connect())
        df = df.fillna("").sort_values('id', ascending=True)
        tree60.delete(*tree60.get_children())
        i = 0
        for r in df.itertuples(index=False):
            tree60.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
            tree60.tag_configure(i, background="#FFFFFF")
            if i & 1:
                tree60.tag_configure(i, background="#CCFFFF")
            if int(float(r.content_check)) == 0:
                tree60.tag_configure(i, background="#FFA5E1")
            i = i + 1
        # 修正入力画面
        tb_l = []
        lb_l_1 = ["仕入先コード", "納品番号", "材料コード", "材料寸法_厚", "材料寸法_巾", "材料寸法_長", "部品番号", "部品番号_色", "部品番号_手順",
                  "入庫日", "調整金", "入庫枚数", "入庫重量", "ワークセンタ", "請求先", "払出先", "MS搬入先"]
        lb_l_2 = ["新材単価", "支給区分", "運送単価", "コイルNo.", "注文No.", "KLX工事No.", "登録日", "ミル記号", "オーダNo.", "備考",
                  "処理者", "処理日"]
        sub_win_62 = tkinter.Tk()
        sub_win_62.title("請求書データ作成編集_サンテック")
        sub_win_62.geometry("1350x700")
        sub_frm_62 = ttk.Frame(sub_win_62)
        sub_frm_62.place(x=0, y=0, width=1350, height=700)
        y = 0
        for i1 in lb_l_1:
            lb_1 = ttk.Label(sub_frm_62, text=i1, font=("", 15))
            lb_1.place(x=10, y=10 + y, width=150, height=30, anchor=tkinter.NW)
            tb_1 = ttk.Entry(sub_frm_62, font=("", 15))
            tb_1.place(x=160, y=10 + y, width=200, height=30, anchor=tkinter.NW)
            tb_l.append(tb_1)
            y += 40
        y = 0
        for i2 in lb_l_2:
            lb_2 = ttk.Label(sub_frm_62, text=i2, font=("", 15))
            lb_2.place(x=400, y=10 + y, width=150, height=30, anchor=tkinter.NW)
            tb_2 = ttk.Entry(sub_frm_62, font=("", 15))
            tb_2.place(x=560, y=10 + y, width=200, height=30, anchor=tkinter.NW)
            tb_l.append(tb_2)
            y += 40
        bln1 = tkinter.BooleanVar(master=sub_frm_62)
        ck_1 = tkinter.Checkbutton(sub_win_62, text='確認済', variable=bln1, font=("", 15), command=btn64_click)
        ck_1.place(x=1200, y=650, width=100, height=30, anchor=tkinter.NW)
        sub_win_62.columnconfigure(0, weight=1)
        sub_win_62.rowconfigure(0, weight=1)
        sub_frm_62.columnconfigure(1, weight=1)
        # 最大化ボタンを無効にする
        sub_win_61.resizable(False, False)
        sub_win_62.resizable(False, False)
        sub_win_61.protocol("WM_DELETE_WINDOW", click60_close)
        sub_win_62.protocol("WM_DELETE_WINDOW", click60_close)
        sub_win_61.mainloop()
        sub_win_62.mainloop()

    def click_close():
        sub_win_2.destroy()

    # 確認画面
    sub_win_2 = tkinter.Tk()
    sub_win_2.title("請求書突合確認_ユニプレス九州")
    sub_win_2.geometry("1350x700")
    sub_frm_2 = ttk.Frame(sub_win_2)
    sub_frm_2.place(x=0, y=0, width=1350, height=700)
    l_tree = ["ID", "仕入先コード", "納品番号", "材料コード", "材料寸法_厚", "材料寸法_巾", "材料寸法_長", "部品番号", "部品番号_色",
              "部品番号_手順", "入庫日", "調整金", "入庫枚数", "入庫重量", "ワークセンタ", "請求先", "払出先", "MS搬入先", "新材単価",
              "支給区分", "運送単価", "コイルNo.", "注文No.", "KLX工事No.", "登録日", "ミル記号", "オーダNo.", "備考", "処理者",
              "処理日"]
    tree = ttk.Treeview(sub_win_2)
    l_tree_c = 0
    for r in l_tree:
        l_tree_c += 1
    tree["columns"] = (", ".join([f"{i}" for i in range(l_tree_c)]))
    tree["show"] = "headings"
    i = 0
    for r in l_tree:
        tree.heading(i, text=r)
        tree.column(i, width=100)
        i += 1
    tree.place(x=10, y=10, height=630, width=1330, )
    scroll = tkinter.Scrollbar(tree, orient=tkinter.VERTICAL, command=tree.yview)
    scroll.pack(side=tkinter.RIGHT, fill="y")
    tree["yscrollcommand"] = scroll.set
    scroll2 = tkinter.Scrollbar(tree, orient=tkinter.HORIZONTAL, command=tree.xview)
    scroll2.pack(side=tkinter.BOTTOM, fill="x")
    tree["xscrollcommand"] = scroll2.set
    # ツリーでアイテムが選択されたときにon_select関数を呼び出すように設定
    #tree.bind("<<TreeviewSelect>>", on_select)
    sub_win_2.columnconfigure(0, weight=1)
    sub_win_2.rowconfigure(0, weight=1)
    sub_frm_2.columnconfigure(1, weight=1)
    sub_btn1 = ttk.Button(sub_frm_2, text="処理開始", width=100, command=btn1_click)
    sub_btn1.place(x=1140, y=650, width=80, height=30, anchor=tkinter.NW)
    sub_btn2 = ttk.Button(sub_frm_2, text="内容削除", width=100, command=btn2_click)
    sub_btn2.place(x=1240, y=650, width=80, height=30, anchor=tkinter.NW)
    sub_btn3 = ttk.Button(sub_frm_2, text="浅原・防府処理", width=100, command=btn3_click)
    sub_btn3.place(x=10, y=650, width=100, height=30, anchor=tkinter.NW)
    sub_btn4 = ttk.Button(sub_frm_2, text="カヤ工業処理", width=100, command=btn4_click)
    sub_btn4.place(x=120, y=650, width=100, height=30, anchor=tkinter.NW)
    sub_btn5 = ttk.Button(sub_frm_2, text="井口鉄工所処理", width=100, command=btn5_click)
    sub_btn5.place(x=230, y=650, width=100, height=30, anchor=tkinter.NW)
    sub_btn6 = ttk.Button(sub_frm_2, text="サンテック処理", width=100, command=btn6_click)
    sub_btn6.place(x=340, y=650, width=100, height=30, anchor=tkinter.NW)
    df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_uni'), con=engine.connect())
    df = df.fillna("").sort_values('id', ascending=True)
    tree.delete(*tree.get_children())
    i = 0
    for r in df.itertuples(index=False):
        tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
        if i & 1:
            tree.tag_configure(i, background="#CCFFFF")
        i = i + 1
    # 最大化ボタンを無効にする
    sub_win_2.resizable(False, False)
    sub_win_2.protocol("WM_DELETE_WINDOW", click_close)
    sub_win_2.mainloop()
