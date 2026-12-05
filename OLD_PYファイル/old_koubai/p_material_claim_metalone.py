import os
import io
import csv
import datetime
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
                df = pandas.read_excel(open_file, sheet_name='DATA', header=1, engine='openpyxl').fillna("")
            except Exception as ex:
                messagebox.showinfo("エラー", "インポート中にエラーが発生しました。\n取込に選択したデータを確認してください。\n(" + str(ex) + ")")
                return
            df = df.drop(df.index[-1])
            num_rows = df.shape[0] - 1
            while df.iat[num_rows, 1] == "":
                df = df.drop(df.index[-1])
                num_rows -= 1
            df = df.drop(columns=df.columns[df.columns.get_loc('売上金額') + 1:])
            col_l = ["earnings_day", "earnings_slip_no", "customer_code", "customer_name", "merchandise_name", "size",
                     "length_1", "earnings_quantity", "earnings_weight", "earnings_price", "earnings_sales_amount"]
            for i, r in enumerate(col_l):
                df.columns.values[i] = r
            col_l = ["material_code", "supplier_code", "parts_no", "thickness", "width", "width_2", "length_2", "wc",
                     "billing_address", "payment_destination", "new_material_price", "provision_division",
                     "klx_construction_no", "remarks", "receipt_date", "quantity_1", "unit_1", "quantity_2", "unit_2",
                     "processor", "registration_date", 'content_check']
            df = df.assign(**{column_name: None for column_name in col_l})
            df['length_1'] = df['length_1'].astype(int)
            df['length_1'] = df['length_1'].astype(str)
            df_mst = pandas.read_sql(sql=text('SELECT * FROM m_code.material_information'), con=engine.connect())
            df_mst = df_mst.fillna("")
            df_mst = df_mst[(df_mst['value_1'] != "") & (df_mst['value_2'] != "") & (df_mst['value_3'] != "")]
            for r in df_mst.itertuples():
                df.loc[(df['merchandise_name'] == r.value_1) & (df['size'] == r.value_2) & (df['length_1'] == r.value_3), 'material_code'] = r.material_code  # 材料コード
                df.loc[(df['merchandise_name'] == r.value_1) & (df['size'] == r.value_2) & (df['length_1'] == r.value_3), 'supplier_code'] = r.supplier_code  # 取引先コード
                df.loc[(df['merchandise_name'] == r.value_1) & (df['size'] == r.value_2) & (df['length_1'] == r.value_3), 'parts_no'] = r.parts_no  # 部品番号
                df.loc[(df['merchandise_name'] == r.value_1) & (df['size'] == r.value_2) & (df['length_1'] == r.value_3), 'thickness'] = r.thickness  # 板厚
                df.loc[(df['merchandise_name'] == r.value_1) & (df['size'] == r.value_2) & (df['length_1'] == r.value_3), 'width'] = r.width  # 幅
                df.loc[(df['merchandise_name'] == r.value_1) & (df['size'] == r.value_2) & (df['length_1'] == r.value_3), 'width_2'] = r.width_2  # 板厚_住商メタル_専用値
                df.loc[(df['merchandise_name'] == r.value_1) & (df['size'] == r.value_2) & (df['length_1'] == r.value_3), 'length_2'] = r.length  # 長さ
                df.loc[(df['merchandise_name'] == r.value_1) & (df['size'] == r.value_2) & (df['length_1'] == r.value_3), 'wc'] = r.wc  # ワークセンター
                df.loc[(df['merchandise_name'] == r.value_1) & (df['size'] == r.value_2) & (df['length_1'] == r.value_3), 'billing_address'] = r.billing_address  # 請求先
                df.loc[(df['merchandise_name'] == r.value_1) & (df['size'] == r.value_2) & (df['length_1'] == r.value_3), 'payment_destination'] = r.payment_destination  # 払出先
                df.loc[(df['merchandise_name'] == r.value_1) & (df['size'] == r.value_2) & (df['length_1'] == r.value_3), 'new_material_price'] = r.new_material_price  # 新材単価
                df.loc[(df['merchandise_name'] == r.value_1) & (df['size'] == r.value_2) & (df['length_1'] == r.value_3), 'provision_division'] = r.provision_division  # 支給区分
                df.loc[(df['merchandise_name'] == r.value_1) & (df['size'] == r.value_2) & (df['length_1'] == r.value_3), 'klx_construction_no'] = r.klx_construction_no  # KLX工事No
                df.loc[(df['merchandise_name'] == r.value_1) & (df['size'] == r.value_2) & (df['length_1'] == r.value_3), 'remarks'] = r.remarks  # 備考
            data = ""
            for r in df.itertuples():
                data = r.earnings_day
                break
            ans = calendar.monthrange(int(data[0:4]), int(data[4:6]))[1]
            year_s = datetime.datetime.strptime(str(data[0:4]) + "-" + str(data[4:6]) + "-" + "01", "%Y-%m-%d").date()
            year_e = datetime.datetime.strptime(str(data[0:4]) + "-" + str(data[4:6]) + "-" + str(ans), "%Y-%m-%d").date()
            df_acc = pandas.read_sql(sql=text('SELECT * FROM t_achievements.outsourcing_material_acceptance'), con=engine.connect())
            df_acc = df_acc[(df_acc['receipt_date'] >= year_s) & (df_acc['receipt_date'] <= year_e)]
            dt = datetime.datetime.now()
            df['size_ans'] = df['thickness'] + "*" + df['width_2'] + "*" + df['length_2']
            df['receipt_date_ans'] = pandas.to_datetime(df['earnings_day']).dt.date
            for r in df_acc.itertuples():
                size = str(r.size).replace("*ｱｴﾝ", "").replace("(3%)", "")
                df.loc[((df['size_ans'] == size) & (df['receipt_date_ans'] == r.receipt_date) & (df['earnings_weight'] == int(float(r.quantity_1)))), 'receipt_date'] = r.receipt_date  # 入庫日
                df.loc[((df['size_ans'] == size) & (df['receipt_date_ans'] == r.receipt_date) & (df['earnings_weight'] == int(float(r.quantity_1)))), 'quantity_1'] = r.quantity_1  # 数量1
                df.loc[((df['size_ans'] == size) & (df['receipt_date_ans'] == r.receipt_date) & (df['earnings_weight'] == int(float(r.quantity_1)))), 'quantity_2'] = r.quantity_2  # 数量2
                df.loc[((df['size_ans'] == size) & (df['receipt_date_ans'] == r.receipt_date) & (df['earnings_weight'] == int(float(r.quantity_1)))), 'unit_1'] = r.unit_1  # 単位_1
                df.loc[((df['size_ans'] == size) & (df['receipt_date_ans'] == r.receipt_date) & (df['earnings_weight'] == int(float(r.quantity_1)))), 'unit_2'] = r.unit_2  # 単位_2
                df.loc[((df['size_ans'] == size) & (df['receipt_date_ans'] == r.receipt_date) & (df['earnings_weight'] == int(float(r.quantity_1)))), 'content_check'] = int(1)  # 単位_2
                df.loc[((df['size_ans'] == size) & (df['receipt_date_ans'] == r.receipt_date) & (df['earnings_weight'] == int(float(r.quantity_1)))), 'processor'] = "SYSTEM"  # 処理者
                df.loc[((df['size_ans'] == size) & (df['receipt_date_ans'] == r.receipt_date) & (df['earnings_weight'] == int(float(r.quantity_1)))), 'registration_date'] = dt  # 処理日
            df = df.drop(columns=['size_ans'])
            df = df.drop(columns=['receipt_date_ans'])
            df = df.drop(columns=['width_2'])
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            col_l = ["earnings_day", "earnings_slip_no", "customer_code", "customer_name", "merchandise_name", "size",
                     "length_1", "earnings_quantity", "earnings_weight", "earnings_price", "earnings_sales_amount",
                     "material_code", "supplier_code", "parts_no", "thickness", "width", "length_2", "wc",
                     "billing_address", "payment_destination", "new_material_price", "provision_division",
                     "klx_construction_no", "remarks", "receipt_date", "quantity_1", "unit_1", "quantity_2", "unit_2",
                     "processor", "registration_date", 'content_check']
            table_name = "t_price.material_claim_metal"
            sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
            df = df.fillna("")
            for r in df.itertuples():
                ans_l = []
                for c in col_l:
                    if c == "earnings_price" or c == "new_material_price":
                        if getattr(r, c) != "":
                            ans_l.append(float(getattr(r, c)))
                        else:
                            ans_l.append(None)
                    elif c == "earnings_quantity" or c == "earnings_weight" or c == "earnings_sales_amount" or c == "quantity_1" or c == "quantity_2":
                        if getattr(r, c) != "":
                            ans_l.append(int(float(getattr(r, c))))
                        else:
                            ans_l.append(None)
                    elif c == "receipt_date" or c == "registration_date":
                        if getattr(r, c) != "":
                            ans_l.append(getattr(r, c))
                        else:
                            ans_l.append(None)
                    elif c == "content_check":
                        if getattr(r, c) != 1:
                            ans_l.append(0)
                        else:
                            ans_l.append(getattr(r, c))
                    else:
                        ans_l.append(str(getattr(r, c)))
                Cur.execute(sql, ans_l)
            PGDB.commit()
            Cur.close()
            PGDB.close()
            df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_metal'), con=engine.connect())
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
            df_master = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_metal'), con=engine.connect()).fillna("")
            if df_master.empty:
                messagebox.showinfo("エラー", "処理を行うデータがありません。")
                return
            df_ans = df_master[(df_master['content_check'] == int(0))]
            if not df_ans.empty:
                messagebox.showinfo("エラー", "確認できていない内容があります。\n全ての項目に「確認済」のチェックをつけて実行してください")
                return
            df_master['total'] = df_master['earnings_weight'] * df_master['earnings_price']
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
            df = pandas.DataFrame(columns=col_l)
            df["材料CD"] = df_master["material_code"]
            df["厚"] = df_master["thickness"]
            df["巾"] = df_master["width"]
            df["長さ"] = df_master["length_2"]
            df["部品番号"] = df_master["parts_no"]
            df["入庫日"] = df_master["earnings_day"]
            df["入庫枚数"] = df_master["earnings_quantity"]
            df["入庫重量"] = df_master["earnings_weight"]
            df["請求先"] = df_master["billing_address"]
            df["払出先"] = df_master["payment_destination"]
            df["新材単価"] = df_master["earnings_price"]
            df["支給区分"] = df_master["provision_division"]
            df["KLX工事NO"] = df_master["klx_construction_no"]
            df["仕入先CD"] = "3309"
            order_no = "MSM001"
            for i, r in enumerate(df.itertuples()):
                if i == 0:
                    df.at[i, '納品番号'] = order_no
                elif i >= 1 and i <= 8:
                    count = order_no[3:6]
                    order_no = "MSM00" + str(int(count) + 1)
                    df.at[i, '納品番号'] = order_no
                elif i >= 9 or i <= 98:
                    count = order_no[3:6]
                    order_no = "MSM0" + str(int(count) + 1)
                    df.at[i, '納品番号'] = order_no
                elif i >= 99:
                    count = order_no[3:6]
                    order_no = "MSM" + str(int(count) + 1)
                    df.at[i, '納品番号'] = order_no
                else:
                    df.at[i, '納品番号'] = None
            IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
            Save_file1 = tkinter.filedialog.asksaveasfilename(initialfile=str(datetime.date.today()), initialdir=IDir, title="保存箇所選択", filetypes=[("CSVファイル", "*.csv")])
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
            df.to_csv(Save_file1 + "_3309.csv", index=False, encoding='cp932')
            # hstへデータ移行
            df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_metal'), con=engine.connect()).fillna("")
            col_l = ["earnings_day", "earnings_slip_no", "customer_code", "customer_name", "merchandise_name", "size",
                     "length_1", "earnings_quantity", "earnings_weight", "earnings_price", "earnings_sales_amount",
                     "material_code", "supplier_code", "parts_no", "thickness", "width", "length_2", "wc",
                     "billing_address", "payment_destination", "new_material_price", "provision_division",
                     "klx_construction_no", "remarks", "receipt_date", "quantity_1", "unit_1", "quantity_2", "unit_2",
                     "processor", "registration_date"]
            table_name = "t_price.material_claim_metal_hst"
            sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            for r in df.itertuples():
                ans_l = []
                for c in col_l:
                    if c == "earnings_quantity" or c == "earnings_weight" or c == "earnings_sales_amount" or c == "quantity_1" or c == "quantity_2":
                        if getattr(r, c) != "":
                            ans_l.append(int(float(getattr(r, c))))
                        else:
                            ans_l.append(None)
                    elif c == "earnings_price" or c == "new_material_price":
                        if getattr(r, c) != "":
                            ans_l.append(float(getattr(r, c)))
                        else:
                            ans_l.append(None)
                    elif c == "receipt_date":
                        if getattr(r, c) != "":
                            ans_l.append(getattr(r, c))
                        else:
                            ans_l.append(None)
                    else:
                        ans_l.append(getattr(r, c))
                Cur.execute(sql, ans_l)
            Cur.execute("delete from t_price.material_claim_metal;")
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
            Cur.execute("delete from t_price.material_claim_metal;")
            PGDB.commit()
            Cur.close()
            PGDB.close()
            for i, r in enumerate(tb_l):
                r.delete(0, tk.END)
            tree.delete(*tree.get_children())
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 修正
    def btn4_click():
        try:
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            item = tree.focus()
            values = tree.item(item, "values")
            id = values[0]
            dt = datetime.datetime.now()
            col_l = ["earnings_day", "earnings_slip_no", "customer_code", "customer_name", "merchandise_name", "size",
                     "length_1", "earnings_quantity", "earnings_weight", "earnings_price", "earnings_sales_amount",
                     "material_code", "supplier_code", "parts_no", "thickness", "width", "length_2", "wc",
                     "billing_address", "payment_destination", "new_material_price", "provision_division",
                     "klx_construction_no", "remarks", "receipt_date", "quantity_1", "unit_1", "quantity_2", "unit_2",
                     "processor", "registration_date"]
            try:
                for i, r in enumerate(tb_l):
                    if col_l[i] == "earnings_price" or col_l[i] == "new_material_price":
                        if r.get() != "":
                            Cur.execute(f'update t_price.material_claim_metal set {col_l[i]} = %s where id = %s;',
                                        (float(r.get()), id,))
                        else:
                            Cur.execute(f'update t_price.material_claim_metal set {col_l[i]} = %s where id = %s;',
                                        (None, id,))
                    elif col_l[i] == "earnings_quantity" or col_l[i] == "earnings_weight" or col_l[i] == "earnings_sales_amount" or col_l[i] == "quantity_1" or col_l[i] == "quantity_2":
                        if r.get() != "":
                            Cur.execute(f'update t_price.material_claim_metal set {col_l[i]} = %s where id = %s;',
                                        (int(float(r.get())), id,))
                        else:
                            Cur.execute(f'update t_price.material_claim_metal set {col_l[i]} = %s where id = %s;',
                                        (None, id,))
                    elif col_l[i] == "receipt_date":
                        if r.get() != "":
                            Cur.execute(f'update t_price.material_claim_metal set {col_l[i]} = %s where id = %s;',
                                        (r.get(), id,))
                        else:
                            Cur.execute(f'update t_price.material_claim_metal set {col_l[i]} = %s where id = %s;',
                                        (None, id,))
                    elif col_l[i] == "processor":
                        Cur.execute(f'update t_price.material_claim_metal set {col_l[i]} = %s where id = %s;',
                                    (getpass.getuser(), id,))
                    elif col_l[i] == "registration_date":
                        Cur.execute(f'update t_price.material_claim_metal set {col_l[i]} = %s where id = %s;',
                                    (dt, id,))
                    else:
                        Cur.execute(f'update t_price.material_claim_metal set {col_l[i]} = %s where id = %s;',
                                    (r.get(), id,))
                PGDB.commit()
            except Exception as ex:
                Cur.close()
                PGDB.close()
                messagebox.showinfo("エラー", "登録中にエラーが発生しました。\n内容を確認してください。\n" + str(ex))
                return
            if bln1.get() is True:
                Cur.execute('update t_price.material_claim_metal set content_check = %s where id = %s;', (int(1), id,))
            else:
                Cur.execute('update t_price.material_claim_metal set content_check = %s where id = %s;', (int(0), id,))
            PGDB.commit()
            Cur.close()
            PGDB.close()
            df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_metal'), con=engine.connect())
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
            for i, r in enumerate(tb_l):
                r.delete(0, tk.END)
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
    sub_win_2.title("請求書突合確認_住商メタルワン鋼管")
    sub_win_2.geometry("1350x700")
    sub_frm_2 = ttk.Frame(sub_win_2)
    sub_frm_2.place(x=0, y=0, width=1350, height=700)
    l_tree = ["ID", "売上日", "売上伝票番号", "得意先コード", "得意先名", "商品名", "寸法", "長さ", "売上数量", "売上重量",
              "売上単価", "売上金額", "材料コード", "取引先コード", "部品番号", "板厚", "幅", "長さ", "ワークセンター", "請求先",
              "払出先", "新材単価", "支給区分", "KLX工事No", "備考", "入庫日", "数量_1", "単位_1", "数量_2", "単位_2",
              "処理者", "処理日", "内容確認"]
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
    df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_metal'), con=engine.connect())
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
    lb_l_1 = ["売上日", "売上伝票番号", "得意先コード", "得意先名", "商品名", "寸法", "長さ", "売上数量", "売上重量",
              "売上単価", "売上金額", "材料コード", "取引先コード", "部品番号", "板厚", "幅", "長さ"]
    lb_l_2 = ["ワークセンター", "請求先", "払出先", "新材単価", "支給区分", "KLX工事No", "備考", "入庫日", "数量_1", "単位_1",
              "数量_2", "単位_2", "処理者", "処理日"]
    sub_win_3 = tkinter.Tk()
    sub_win_3.title("請求書突合編集_住商メタルワン鋼管")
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
