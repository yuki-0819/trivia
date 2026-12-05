import os
import io
import csv
import datetime
from decimal import Decimal, ROUND_HALF_UP, ROUND_HALF_EVEN
import calendar
import time
import tkinter
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
from tkinter import font
import tkinter.filedialog as filedialog
import tkinter.simpledialog as simpledialog

import psycopg2
from psycopg2 import extras
import openpyxl
import pandas
import pandas as pd
import numpy
from sqlalchemy import create_engine, text
from sqlalchemy.orm.session import sessionmaker
from sqlalchemy.pool import NullPool
import getpass
import socket

from program import p_db_conn

def open():
    # DB接続
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y, engine_kp01_a = p_db_conn.open()

    # インポート
    def btn1_click():
        try:
            IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
            open_file = tkinter.filedialog.askopenfilename(initialfile="", initialdir=IDir, title="ファイル選択",
                                                           filetypes=[("XLSXファイル", "*.xlsx")])
            if len(open_file) == 0:
                return
            try:
                df_file = pandas.read_excel(open_file, sheet_name='明細 ', header=2, engine='openpyxl').fillna("")
            except Exception as ex:
                messagebox.showinfo("エラー", "インポート中にエラーが発生しました。\n取込に選択したデータを確認してください。\n(" + str(ex) + ")")
                return
            df_file = df_file.drop(df_file.index[-1])
            r = df_file.shape[1]
            for i in range(r):
                df_file.columns.values[i] = "col_" + str(i)
            #df_file["col_11"] = df_file["col_11"].astype(int)
            col_l = ["supplier_code", "delivery_number", "material_code", "thickness", "width", "length", "parts_no",
                     "parts_no_colour", "parts_no_procedure", "receipt_date", "adjustment_money", "warehousing_number",
                     "warehousing_weight", "ws", "billing_address", "payment_destination", "ms_destination",
                     "new_material_price", "provision_division", "shipping_price", "coil_no", "order_no_1",
                     "klx_construction_no", "registration_date_1", "mill_symbol", "order_no_2", "remarks", "order_quantity",
                     "order_deadline", "processor", "registration_date_2", "content_check"]
            df_mst = pandas.read_sql(sql=text('SELECT * FROM m_code.material_information'), con=engine.connect())
            #df_hst = pandas.read_sql(sql=text('SELECT * FROM t_material_order.order_hst_nnitoku'), con=engine.connect()).fillna("")
            df = pandas.DataFrame(columns=col_l)
            df['order_no_1'] = df_file['col_1']
            df['material_code'] = df_file['col_4']
            df['warehousing_number'] = df_file['col_10']
            for i, r in enumerate(df_file.itertuples()):
                if isinstance(r.col_11, datetime.datetime):
                    data = r.col_11.date()
                    df.loc[(df['order_no_1'] == r.col_1), 'receipt_date'] = data
                elif type(r.col_11) == datetime.datetime:
                    data = r.col_11.date()
                    df.loc[(df['order_no_1'] == r.col_1), 'receipt_date'] = data
                elif type(int(r.col_11)) == int:
                    data = (datetime.datetime(1899, 12, 30) + datetime.timedelta(r.col_11)).strftime('%Y-%m-%d')
                    df.loc[(df['order_no_1'] == r.col_1), 'receipt_date'] = data
                else:
                    df.loc[(df['order_no_1'] == r.col_1), 'receipt_date'] = ""
            df['receipt_date'] = pd.to_datetime(df['receipt_date']).dt.date
            #df['receipt_date'] = pandas.to_datetime(df_file['col_11'], origin='1899-12-30', unit='D').dt.date
            df['warehousing_weight'] = df_file['col_13']
            df['new_material_price'] = df_file['col_14']
            for row in df_mst.itertuples():
                df.loc[(df['material_code'] == row.material_code), 'supplier_code'] = row.supplier_code
                df.loc[(df['material_code'] == row.material_code), 'parts_no'] = row.parts_no
                df.loc[(df['material_code'] == row.material_code), 'thickness'] = row.thickness
                df.loc[(df['material_code'] == row.material_code), 'width'] = row.width
                df.loc[(df['material_code'] == row.material_code), 'length'] = row.length
                df.loc[(df['material_code'] == row.material_code), 'ws'] = row.wc
                df.loc[(df['material_code'] == row.material_code), 'billing_address'] = row.billing_address
                df.loc[(df['material_code'] == row.material_code), 'payment_destination'] = row.payment_destination
                #df.loc[(df['material_code'] == row.material_code), 'new_material_price'] = row.new_material_price
                df.loc[(df['material_code'] == row.material_code), 'provision_division'] = row.provision_division
                df.loc[(df['material_code'] == row.material_code), 'klx_construction_no'] = row.klx_construction_no
            df_order = pandas.read_sql(sql=text('SELECT * FROM t_material_order.order_hst'), con=engine.connect())
            df_order = df_order.fillna("")
            data = ""
            for r in df.itertuples():
                data = str(r.receipt_date).replace("-", "")
                break
            ans = calendar.monthrange(int(data[0:4]), int(data[4:6]))[1]
            year_s = datetime.datetime.strptime(str(data[0:4]) + "-" + str(data[4:6]) + "-" + "01", "%Y-%m-%d").date()
            year_e = datetime.datetime.strptime(str(data[0:4]) + "-" + str(data[4:6]) + "-" + str(ans), "%Y-%m-%d").date()
            dt = datetime.datetime.now()
            df_order = df_order[(df_order['order_id'].str.startswith('alm'))]
            df_order.loc[(df_order['deadline_change'] != ""), 'deadline'] = df_order['deadline_change']
            df_order['deadline'] = pd.to_datetime(df_order['deadline']).dt.date
            df_order = df_order[(df_order['deadline'] >= year_s) & (df_order['deadline'] <= year_e)]

            for i, r in enumerate(df_order.itertuples()):
                if str(r.quantity_achievements) != "":
                    df.loc[(df['material_code'] == r.material_code) & (df['receipt_date'] == r.deadline) & (df['warehousing_number'] == r.quantity_achievements), 'order_quantity'] = r.quantity_achievements
                    df.loc[(df['material_code'] == r.material_code) & (df['receipt_date'] == r.deadline) & (df['warehousing_weight'] == r.quantity_achievements), 'order_quantity'] = r.quantity_achievements
                    df.loc[(df['material_code'] == r.material_code) & (df['receipt_date'] == r.deadline) & (df['warehousing_number'] == r.quantity_achievements), 'order_deadline'] = r.deadline
                    df.loc[(df['material_code'] == r.material_code) & (df['receipt_date'] == r.deadline) & (df['warehousing_weight'] == r.quantity_achievements), 'order_deadline'] = r.deadline
                    df.loc[(df['material_code'] == r.material_code) & (df['receipt_date'] == r.deadline) & (df['warehousing_number'] == r.quantity_achievements), 'processor'] = "SYSTEM"
                    df.loc[(df['material_code'] == r.material_code) & (df['receipt_date'] == r.deadline) & (df['warehousing_weight'] == r.quantity_achievements), 'processor'] = "SYSTEM"
                    df.loc[(df['material_code'] == r.material_code) & (df['receipt_date'] == r.deadline) & (df['warehousing_number'] == r.quantity_achievements), 'registration_date_2'] = dt
                    df.loc[(df['material_code'] == r.material_code) & (df['receipt_date'] == r.deadline) & (df['warehousing_weight'] == r.quantity_achievements), 'registration_date_2'] = dt
                    df.loc[(df['material_code'] == r.material_code) & (df['receipt_date'] == r.deadline) & (df['warehousing_number'] == r.quantity_achievements), 'content_check'] = 1
                    df.loc[(df['material_code'] == r.material_code) & (df['receipt_date'] == r.deadline) & (df['warehousing_weight'] == r.quantity_achievements), 'content_check'] = 1
                elif str(r.quantity_change) != "":
                    df.loc[(df['material_code'] == r.material_code) & (df['receipt_date'] == r.deadline), 'order_quantity'] = r.quantity_change
                    df.loc[(df['material_code'] == r.material_code) & (df['receipt_date'] == r.deadline), 'order_deadline'] = r.deadline
                else:
                    df.loc[(df['material_code'] == r.material_code) & (df['receipt_date'] == r.deadline), 'order_quantity'] = r.quantity
                    df.loc[(df['material_code'] == r.material_code) & (df['receipt_date'] == r.deadline), 'order_deadline'] = r.deadline
            #q_chang = ""
            #d_chang = ""
            #for row in df_hst.itertuples():
            #    if row.quantity_change != "":
            #        q_chang = row.quantity_change
            #    else:
            #        q_chang = row.quantity
            #    df.loc[(df['order_no_1'] == row.order_number), 'order_quantity'] = q_chang
            #    if row.deadline_change != "":
            #        d_chang = row.deadline_change
            #    else:
            #        d_chang = row.deadline_1
            #    df.loc[(df['order_no_1'] == row.order_number), 'order_deadline'] = d_chang
            no = "I001"
            for i, r in enumerate(df.itertuples()):
                df.loc[(df['order_no_1'] == r.order_no_1), 'delivery_number'] = no
                no = no[1:4]
                if int(no) <= 8:
                    no = int(no) + 1
                    no = "I00" + str(no)
                elif int(no) <= 98:
                    no = int(no) + 1
                    no = "I0" + str(no)
                else:
                    no = int(no) + 1
                    no = "I" + str(no)
            df = df.fillna("")
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            table_name = "t_price.material_claim_itou"
            sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
            for r in df.itertuples():
                ans_l = []
                for c in col_l:
                    if c == "adjustment_money" or c == "new_material_price" or c == "shipping_price":
                        if getattr(r, c) != "":
                            ans_l.append(float(getattr(r, c)))
                        else:
                            ans_l.append(None)
                    elif c == "warehousing_number" or c == "warehousing_weight" or c == "order_quantity":
                        if getattr(r, c) != "":
                            ans_l.append(int(float(getattr(r, c))))
                        else:
                            ans_l.append(None)
                    elif c == "receipt_date" or c == "registration_date_1" or c == "order_deadline":
                        if getattr(r, c) != "":
                            ans_l.append(getattr(r, c))
                        else:
                            ans_l.append(None)
                    elif c == "processor":
                        if getattr(r, c) != "":
                            ans_l.append(getattr(r, c))
                        else:
                            ans_l.append("")
                    elif c == "registration_date_2":
                        if getattr(r, c) != "":
                            ans_l.append(getattr(r, c))
                        else:
                            ans_l.append(None)
                    elif c == "content_check":
                        if getattr(r, c) != "":
                            ans_l.append(getattr(r, c))
                        else:
                            ans_l.append(0)
                    else:
                        ans_l.append(str(getattr(r, c)))
                Cur.execute(sql, ans_l)
            PGDB.commit()
            Cur.close()
            PGDB.close()
            df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_itou'), con=engine.connect())
            df = df[["id", "supplier_code", "delivery_number", "material_code", "thickness", "width", "length",
                     "parts_no", "parts_no_colour", "parts_no_procedure", "receipt_date", "adjustment_money",
                     "warehousing_number", "warehousing_weight", "ws", "billing_address", "payment_destination",
                     "ms_destination", "new_material_price", "provision_division", "shipping_price", "coil_no",
                     "order_no_1", "klx_construction_no", "registration_date_1", "mill_symbol", "order_no_2",
                     "remarks", "order_deadline", "order_quantity", "processor", "registration_date_2",
                     "content_check"]].copy()
            df = df.fillna("").sort_values('id', ascending=True)
            tree.delete(*tree.get_children())
            i = 0
            for r in df.itertuples(index=False):
                tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                tree.tag_configure(i, background="#FFFFFF")
                if i & 1:
                    tree.tag_configure(i, background="#CCFFFF")
                if int(float(r.content_check)) == 0:
                    tree.tag_configure(i, background="#FFA5E1")
                i = i + 1
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 処理開始
    def btn2_click():
        try:
            df_master = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_itou'), con=engine.connect())
            if df_master.empty:
                messagebox.showinfo("エラー", "処理を行うデータがありません。")
                return
            df_ans = df_master[(df_master['content_check'] == int(0))]
            if not df_ans.empty:
                messagebox.showinfo("エラー", "確認できていない内容があります。\n全ての項目を確認し「確認済」のチェックをつけて実行してください")
                return
            df_master['warehousing_weight'] = df_master['warehousing_weight'].astype(int)
            df_master['total'] = df_master['warehousing_weight'] * df_master['new_material_price']
            df_master['warehousing_weight'] = df_master['warehousing_weight'].astype(str)
            ans = df_master['total'].sum()
            ans = Decimal(str(ans))
            ans = ans.quantize(Decimal('0'), rounding=ROUND_HALF_UP)
            ans = format(int(ans), ',')
            df_master = df_master.drop(columns=['total'])
            ans = messagebox.askyesno("確認", "税抜金額は「" + str(ans) + "-」となりますが、処理を進めますか？")
            if ans is False:
                return
            col_l = ["仕入先CD", "納品番号", "材料CD", "厚", "巾", "長さ", "部品番号", "部品番号＿色", "部品番号＿手順", "入庫日", "調整金",
                     "入庫枚数", "入庫重量", "ワークセンタ", "請求先", "払出先", "ＭＳ搬入先", "新材単価", "支給区分", "運送単価", "コイルNo.",
                     "注文No.", "KLX工事NO", "登録日", "ミル記号", "オーダNo.", "備考"]
            df = df_master[["supplier_code", "delivery_number", "material_code", "thickness", "width", "length", "parts_no",
                            "parts_no_colour", "parts_no_procedure", "receipt_date", "adjustment_money", "warehousing_number",
                            "warehousing_weight", "ws", "billing_address", "payment_destination", "ms_destination",
                            "new_material_price", "provision_division", "shipping_price", "coil_no", "order_no_1",
                            "klx_construction_no", "registration_date_1", "mill_symbol", "order_no_2", "remarks"]].copy()
            df["receipt_date"] = pandas.to_datetime(df['receipt_date']).dt.strftime('%Y%m%d')
            for i, r in enumerate(col_l):
                df.columns.values[i] = r
            IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
            Save_file1 = tkinter.filedialog.asksaveasfilename(initialfile=str(datetime.date.today()), initialdir=IDir,
                                                              title="保存箇所選択", filetypes=[("CSVファイル", "*.csv")])
            if len(Save_file1) == 0:
                return
            # データフレームの値をCSVファイルに抽出
            #df[['厚', '巾', '長さ', '調整金', '入庫枚数', '入庫重量', '新材単価', '運送単価']] = df[['厚', '巾', '長さ', '調整金', '入庫枚数', '入庫重量', '新材単価', '運送単価']].astype(float)
            #df[['仕入先CD', '納品番号', '材料CD', '部品番号', '部品番号＿色', '部品番号＿手順']] = df[['仕入先CD', '納品番号', '材料CD', '部品番号', '部品番号＿色', '部品番号＿手順']].astype(str)
            #df[['入庫日', 'ワークセンタ', '請求先', '払出先', 'ＭＳ搬入先', '支給区分', 'コイルNo.']] = df[['入庫日', 'ワークセンタ', '請求先', '払出先', 'ＭＳ搬入先', '支給区分', 'コイルNo.']].astype(str)
            #df[['注文No.', 'KLX工事NO', '登録日', 'ミル記号', 'オーダNo.', '備考']] = df[['注文No.', 'KLX工事NO', '登録日', 'ミル記号', 'オーダNo.', '備考']].astype(str)
            df.replace(0, "", inplace=True)
            df.replace(0.0, "", inplace=True)
            df.replace("0", "", inplace=True)
            df.replace("0.0", "", inplace=True)
            df.to_csv(Save_file1 + "_1202.csv", index=False, encoding='cp932')
            # hstへデータ移行
            df = df_master[["supplier_code", "delivery_number", "material_code", "thickness", "width", "length", "parts_no",
                            "parts_no_colour", "parts_no_procedure", "receipt_date", "adjustment_money", "warehousing_number",
                            "warehousing_weight", "ws", "billing_address", "payment_destination", "ms_destination",
                            "new_material_price", "provision_division", "shipping_price", "coil_no", "order_no_1",
                            "klx_construction_no", "registration_date_1", "mill_symbol", "order_no_2", "remarks", "processor",
                            "registration_date_2"]].copy()
            col_l = ["supplier_code", "delivery_number", "material_code", "thickness", "width", "length", "parts_no",
                     "parts_no_colour", "parts_no_procedure", "receipt_date", "adjustment_money", "warehousing_number",
                     "warehousing_weight", "ws", "billing_address", "payment_destination", "ms_destination",
                     "new_material_price", "provision_division", "shipping_price", "coil_no", "order_no_1",
                     "klx_construction_no", "registration_date_1", "mill_symbol", "order_no_2", "remarks", "processor",
                     "registration_date_2"]
            table_name = "t_price.material_claim_itou_hst"
            sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            for r in df.itertuples():
                ans_l = []
                for c in col_l:
                    ans_l.append(getattr(r, c))
                Cur.execute(sql, ans_l)
            Cur.execute("delete from t_price.material_claim_itou;")
            PGDB.commit()
            Cur.close()
            PGDB.close()
            tree.delete(*tree.get_children())
            messagebox.showinfo("完了", "処理完了")
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 内容削除
    def btn3_click():
        try:
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            Cur.execute("delete from t_price.material_claim_itou;")
            PGDB.commit()
            Cur.close()
            PGDB.close()
            for i, r in enumerate(tb_l):
                r.delete(0, tk.END)
            tree.delete(*tree.get_children())
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 修正・内容確認
    def btn4_click():
        try:
            df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_itou'), con=engine.connect())
            if df.empty:
                return
            item = tree.focus()
            values = tree.item(item, "values")
            values = list(values)
            id = values[0]
            col_l = ["supplier_code", "delivery_number", "material_code", "thickness", "width", "length", "parts_no",
                     "parts_no_colour", "parts_no_procedure", "receipt_date", "adjustment_money", "warehousing_number",
                     "warehousing_weight", "ws", "billing_address", "payment_destination", "ms_destination",
                     "new_material_price", "provision_division", "shipping_price", "coil_no", "order_no_1",
                     "klx_construction_no", "registration_date_1", "mill_symbol", "order_no_2", "remarks",
                     "order_deadline", "order_quantity", "processor", "registration_date_2", "content_check"]
            login_name = getpass.getuser()
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            dt = datetime.datetime.now()
            try:
                for i, r in enumerate(tb_l):
                    if col_l[i] == "adjustment_money" or col_l[i] == "new_material_price" or col_l[i] == "shipping_price":
                        if r.get() != "":
                            Cur.execute(f'update t_price.material_claim_itou set {col_l[i]} = %s where id = %s;',
                                        (float(r.get()), id,))
                        else:
                            Cur.execute(f'update t_price.material_claim_itou set {col_l[i]} = %s where id = %s;',
                                        (None, id,))
                    elif col_l[i] == "warehousing_number" or col_l[i] == "warehousing_weight" or col_l[i] == "order_quantity":
                        if r.get() != "":
                            Cur.execute(f'update t_price.material_claim_itou set {col_l[i]} = %s where id = %s;',
                                        (int(float(r.get())), id,))
                        else:
                            Cur.execute(f'update t_price.material_claim_itou set {col_l[i]} = %s where id = %s;',
                                        (None, id,))
                    elif col_l[i] == "registration_date_1" or col_l[i] == "receipt_date" or col_l[i] == "order_deadline":
                        if r.get() != "":
                            Cur.execute(f'update t_price.material_claim_itou set {col_l[i]} = %s where id = %s;',
                                        (r.get(), id,))
                        else:
                            Cur.execute(f'update t_price.material_claim_itou set {col_l[i]} = %s where id = %s;',
                                        (None, id,))
                    elif col_l[i] == "processor":
                        Cur.execute(f'update t_price.material_claim_itou set {col_l[i]} = %s where id = %s;',
                                    (login_name, id,))
                    elif col_l[i] == "registration_date_2":
                        Cur.execute(f'update t_price.material_claim_itou set {col_l[i]} = %s where id = %s;',
                                    (dt, id,))
                    else:
                        Cur.execute(f'update t_price.material_claim_itou set {col_l[i]} = %s where id = %s;',
                                    (r.get(), id,))
                PGDB.commit()
            except Exception as ex:
                Cur.close()
                PGDB.close()
                messagebox.showinfo("エラー", "修正中にエラーが発生しました。\n修正内容を確認してください。\n" + str(ex))
                return
            if bln1.get() is True:
                ans = 1
            if bln1.get() is False:
                ans = 0
            Cur.execute(f'update t_price.material_claim_itou set content_check = %s where id = %s;', (int(ans), (id,)))
            PGDB.commit()
            Cur.close()
            PGDB.close()
            df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_itou'), con=engine.connect())
            df = df[["id", "supplier_code", "delivery_number", "material_code", "thickness", "width", "length",
                     "parts_no", "parts_no_colour", "parts_no_procedure", "receipt_date", "adjustment_money",
                     "warehousing_number", "warehousing_weight", "ws", "billing_address", "payment_destination",
                     "ms_destination", "new_material_price", "provision_division", "shipping_price", "coil_no",
                     "order_no_1", "klx_construction_no", "registration_date_1", "mill_symbol", "order_no_2",
                     "remarks", "order_deadline", "order_quantity", "processor", "registration_date_2",
                     "content_check"]].copy()
            df = df.sort_values(by=["id"], ascending=[True]).fillna("")
            tree.delete(*tree.get_children())
            i = 0
            for r in df.itertuples(index=False):
                tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                tree.tag_configure(i, background="#FFFFFF")
                if i & 1:
                    tree.tag_configure(i, background="#CCFFFF")
                if int(float(r.content_check)) == 0:
                    tree.tag_configure(i, background="#FFA5E1")
                i = i + 1
            for i, r in enumerate(tb_l):
                r.delete(0, tk.END)
            ck_1.deselect()
            if saved_selection:
                tree.selection_add(saved_selection)
                tree.focus(saved_selection)
                tree.selection_set(saved_selection)
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 情報転記
    def on_select(ev):
        try:
            """Treeviewでアイテムが選択された時のコールバック"""
            # 選択されたアイテムの値を取得
            item = tree.focus()
            if item == "":
                return
            values = tree.item(item, "values")
            values = list(values)
            del values[0]
            # 値をテキストボックスにセット
            for i, r in enumerate(tb_l):
                r.delete(0, tk.END)
                r.insert(0, values[i])
            if int(values[31]) == 0:
                ck_1.deselect()
            else:
                ck_1.select()
            global saved_selection
            saved_selection = tree.selection()
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    def click_close():
        sub_win_2.destroy()
        sub_win_3.destroy()

    # 確認画面
    sub_win_2 = tkinter.Tk()
    sub_win_2.title("請求書突合確認_伊藤忠丸紅鉄鋼")
    sub_win_2.geometry("1350x700")
    sub_frm_2 = ttk.Frame(sub_win_2)
    sub_frm_2.place(x=0, y=0, width=1350, height=700)
    l_tree = ["ID", "仕入先CD", "納品番号", "材料CD", "厚", "巾", "長さ", "部品番号", "部品番号_色", "部品番号_手順", "入庫日", "調整金",
              "入庫枚数", "入庫重量", "ワークセンタ", "請求先", "払出先", "MS搬入先", "新材単価", "支給区分", "運送単価", "コイルNo.",
              "注文No.", "KLX工事No", "登録日", "ミル記号", "オーダーNo.", "備考", "納品日", "納品数量", "処理者", "処理日",
              "内容確認"]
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
    tree.place(x=10, y=50, height=600, width=1330, )
    scroll = tkinter.Scrollbar(tree, orient=tkinter.VERTICAL, command=tree.yview)
    scroll.pack(side=tkinter.RIGHT, fill="y")
    tree["yscrollcommand"] = scroll.set
    scroll2 = tkinter.Scrollbar(tree, orient=tkinter.HORIZONTAL, command=tree.xview)
    scroll2.pack(side=tkinter.BOTTOM, fill="x")
    tree["xscrollcommand"] = scroll2.set
    # ツリーでアイテムが選択されたときにon_select関数を呼び出すように設定
    tree.bind("<<TreeviewSelect>>", on_select)
    sub_win_2.columnconfigure(0, weight=1)
    sub_win_2.rowconfigure(0, weight=1)
    sub_frm_2.columnconfigure(1, weight=1)
    sub_btn1 = ttk.Button(sub_frm_2, text="インポート", width=100, command=btn1_click)
    sub_btn1.place(x=1240, y=10, width=80, height=30, anchor=tkinter.NW)
    sub_btn2 = ttk.Button(sub_frm_2, text="処理開始", width=100, command=btn2_click)
    sub_btn2.place(x=1140, y=650, width=80, height=30, anchor=tkinter.NW)
    sub_btn3 = ttk.Button(sub_frm_2, text="内容削除", width=100, command=btn3_click)
    sub_btn3.place(x=1240, y=650, width=80, height=30, anchor=tkinter.NW)
    df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_itou'), con=engine.connect())
    df = df[["id", "supplier_code", "delivery_number", "material_code", "thickness", "width", "length",
             "parts_no", "parts_no_colour", "parts_no_procedure", "receipt_date", "adjustment_money",
             "warehousing_number", "warehousing_weight", "ws", "billing_address", "payment_destination",
             "ms_destination", "new_material_price", "provision_division", "shipping_price", "coil_no",
             "order_no_1", "klx_construction_no", "registration_date_1", "mill_symbol", "order_no_2",
             "remarks", "order_deadline", "order_quantity", "processor", "registration_date_2",
             "content_check"]].copy()
    df = df.fillna("").sort_values('id', ascending=True)
    tree.delete(*tree.get_children())
    i = 0
    for r in df.itertuples(index=False):
        tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
        tree.tag_configure(i, background="#FFFFFF")
        if i & 1:
            tree.tag_configure(i, background="#CCFFFF")
        if int(float(r.content_check)) == 0:
            tree.tag_configure(i, background="#FFA5E1")
        i = i + 1
    # 修正入力画面
    tb_l = []
    lb_l_1 = ["仕入先CD", "納品番号", "材料CD", "厚", "巾", "長さ", "部品番号", "部品番号_色", "部品番号_手順", "入庫日", "調整金",
              "入庫枚数", "入庫重量", "ワークセンタ", "請求先", "払出先", "MS搬入先"]
    lb_l_2 = ["新材単価", "支給区分", "運送単価", "コイルNo.", "注文No.", "KLX工事No", "登録日", "ミル記号", "オーダーNo.", "備考",
              "納品日", "納品数量", "処理者", "処理日"]
    sub_win_3 = tkinter.Tk()
    sub_win_3.title("請求書突合編集_伊藤忠丸紅鉄鋼")
    sub_win_3.geometry("1350x700")
    sub_frm_3 = ttk.Frame(sub_win_3)
    sub_frm_3.place(x=0, y=0, width=1350, height=700)
    y = 0
    for i1 in lb_l_1:
        lb_1 = ttk.Label(sub_frm_3, text=i1, font=("", 15))
        lb_1.place(x=10, y=10 + y, width=150, height=30, anchor=tkinter.NW)
        tb_1 = ttk.Entry(sub_frm_3, font=("", 15))
        tb_1.place(x=160, y=10 + y, width=200, height=30, anchor=tkinter.NW)
        tb_l.append(tb_1)
        y += 40
    y = 0
    for i2 in lb_l_2:
        lb_2 = ttk.Label(sub_frm_3, text=i2, font=("", 15))
        lb_2.place(x=400, y=10 + y, width=150, height=30, anchor=tkinter.NW)
        tb_2 = ttk.Entry(sub_frm_3, font=("", 15))
        tb_2.place(x=560, y=10 + y, width=200, height=30, anchor=tkinter.NW)
        tb_l.append(tb_2)
        y += 40
    bln1 = tkinter.BooleanVar(master=sub_frm_3)
    ck_1 = tkinter.Checkbutton(sub_win_3, text='確認済', variable=bln1, font=("", 15), command=btn4_click)
    ck_1.place(x=1200, y=650, width=100, height=30, anchor=tkinter.NW)
    sub_win_3.columnconfigure(0, weight=1)
    sub_win_3.rowconfigure(0, weight=1)
    sub_frm_3.columnconfigure(1, weight=1)
    # 最大化ボタンを無効にする
    sub_win_2.resizable(False, False)
    sub_win_3.resizable(False, False)
    sub_win_2.protocol("WM_DELETE_WINDOW", click_close)
    sub_win_3.protocol("WM_DELETE_WINDOW", click_close)
    sub_win_2.mainloop()
    sub_win_3.mainloop()
