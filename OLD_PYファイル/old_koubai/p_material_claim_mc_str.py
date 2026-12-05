import os
import io
import csv
import datetime
import tkinter
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
from tkinter import font
import tkinter.filedialog as filedialog
import tkinter.simpledialog as simpledialog
import getpass
import socket

import psycopg2
from psycopg2 import extras
import openpyxl
import pandas
import pandas as pd
import numpy
from sqlalchemy import create_engine, text
from sqlalchemy.orm.session import sessionmaker
from sqlalchemy.pool import NullPool

from program import p_db_conn

def open():
    # DB接続
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y, engine_kp01_a = p_db_conn.open()

    # インポート_請求書
    def btn1_click():
        try:
            IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
            open_file = tkinter.filedialog.askopenfilename(initialfile="", initialdir=IDir, title="ファイル選択",
                                                           filetypes=[("CSVファイル", "*.csv")])
            if len(open_file) == 0:
                return
            col_l = ["code", "code_name", "year", "month", "material_code", "construction_no", "bat_no", "slip_no", "day",
                     "weight", "dummy_1", "unit_price", "dummy_2", "sales_amount", "dummy_3", "dummy_4", "dummy_5",
                     "tax_district", "registration_number"]
            df = pandas.read_csv(open_file, header=None, index_col=False, encoding="cp932", names=col_l).fillna("")
            df['sales_amount'] = df['sales_amount'].str.replace(",", "")
            df['weight'] = df['weight'].str.replace(",", "")
            df['unit_price'] = df['unit_price'].str.replace(",", "")
            df = df[(df['code'] == "1423") & (df['material_code'] != "")].sort_values(by=["material_code", "day"], ascending=[True, True])
            col_l = ["code", "code_name", "year", "month", "material_code", "construction_no", "bat_no", "slip_no", "day",
                     "weight", "dummy_1", "unit_price", "dummy_2", "sales_amount", "dummy_3", "dummy_4", "dummy_5",
                     "tax_district", "registration_number", "processor", "registration_date", "content_check"]
            pgdb = psycopg2.connect(parameter)
            cur = pgdb.cursor()
            table_name = "t_price.material_claim_mc_invoice"
            sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
            for i, r in enumerate(df.itertuples()):
                ans_l = []
                for c in col_l:
                    if c == "weight" or c == "unit_price":
                        if getattr(r, c) != "":
                            ans_l.append(float(getattr(r, c)))
                        else:
                            ans_l.append(0)
                    elif c == "sales_amount":
                        if getattr(r, c) != "":
                            ans_l.append(int(float(getattr(r, c))))
                        else:
                            ans_l.append(0)
                    elif c == "processor" or c == "registration_date":
                        ans_l.append(None)
                    elif c == "content_check":
                        ans_l.append(0)
                    else:
                        ans_l.append(getattr(r, c))
                cur.execute(sql, ans_l)
            pgdb.commit()
            cur.close()
            pgdb.close()
            df = pandas.read_sql(sql=text(f'SELECT * FROM {table_name}'), con=engine.connect())
            df = df.fillna("").sort_values(by=["material_code", "day"], ascending=[True, True])
            new_row = pd.DataFrame({'id': [""], 'code': [""], 'code_name': [""], 'year': [""], 'month': [""],
                                    'material_code': [""], 'construction_no': [""], 'bat_no': [""], 'slip_no': [""],
                                    'day': [""], 'weight': [""], 'dummy_1': [""], 'unit_price': [""], 'dummy_2': [""],
                                    'sales_amount': [""], 'dummy_3': [""], 'dummy_4': [""], 'dummy_5': [""],
                                    'tax_district': [""], 'registration_number': [""], 'processor': [""],
                                    'registration_date': [""], 'content_check': [""]})
            df = pd.concat([df, new_row], ignore_index=True)
            tree_1.delete(*tree_1.get_children())
            i = 0
            for r in df.itertuples(index=False):
                tree_1.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                if i & 1:
                    tree_1.tag_configure(i, background="#CCFFFF")
                i = i + 1
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # インポート_調整金
    def btn2_click():
        try:
            IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
            open_file = tkinter.filedialog.askopenfilename(initialfile="", initialdir=IDir, title="ファイル選択",
                                                           filetypes=[("CSVファイル", "*.csv")])
            if len(open_file) == 0:
                return
            col_l = ["suppliers", "suppliers_name", "year", "month", "copper_species", "copper_species_name", "material_code",
                     "weight", "sales_amount", "price_adjustment_1", "price_adjustment_2"]
            df = pandas.read_csv(open_file, header=None, index_col=False, encoding="cp932", names=col_l).fillna("")
            df['sales_amount'] = df['sales_amount'].str.replace(",", "")
            df['price_adjustment_1'] = df['price_adjustment_1'].str.replace(",", "")
            df['price_adjustment_2'] = df['price_adjustment_2'].str.replace(",", "")
            df['weight'] = df['weight'].str.replace(",", "")
            df = df[(df['suppliers'] == "1423")].sort_values(by=["suppliers"], ascending=[True])
            col_l = ["suppliers", "suppliers_name", "year", "month", "copper_species", "copper_species_name", "material_code",
                     "weight", "sales_amount", "price_adjustment_1", "price_adjustment_2", "processor", "registration_date",
                     "content_check"]
            pgdb = psycopg2.connect(parameter)
            cur = pgdb.cursor()
            table_name = "t_price.material_claim_mc_adjustment"
            sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
            for i, r in enumerate(df.itertuples()):
                ans_l = []
                for c in col_l:
                    if c == "weight":
                        if getattr(r, c) != "":
                            ans_l.append(float(getattr(r, c)))
                        else:
                            ans_l.append(0)
                    elif c == "sales_amount" or c == "price_adjustment_1" or c == "price_adjustment_2":
                        if getattr(r, c) != "":
                            ans_l.append(int(float(getattr(r, c))))
                        else:
                            ans_l.append(0)
                    elif c == "processor" or c == "registration_date":
                        ans_l.append(None)
                    elif c == "content_check":
                        ans_l.append(0)
                    else:
                        ans_l.append(getattr(r, c))
                cur.execute(sql, ans_l)
            pgdb.commit()
            cur.close()
            pgdb.close()
            df = pandas.read_sql(sql=text(f'SELECT * FROM {table_name}'), con=engine.connect())
            df = df.fillna("").sort_values(by=["suppliers"], ascending=[True])
            new_row = pd.DataFrame({'id': [""], 'suppliers': [""], 'suppliers_name': [""], 'year': [""], 'month': [""],
                                    'copper_species': [""], 'material_code': [""], 'weight': [""], 'sales_amount': [""],
                                    'price_adjustment_1': [""], 'price_adjustment_2': [""], 'copper_species_name': [""],
                                    'processor': [""], 'registration_date': [""], 'content_check': [""]})
            df = pd.concat([df, new_row], ignore_index=True)
            df = df[["suppliers", "suppliers_name", "year", "month", "copper_species", "copper_species_name", "material_code",
                     "weight", "sales_amount", "price_adjustment_1", "price_adjustment_2", "processor", "registration_date",
                     "content_check"]].copy()
            tree_2.delete(*tree_2.get_children())
            i = 0
            for r in df.itertuples(index=False):
                tree_2.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                if i & 1:
                    tree_2.tag_configure(i, background="#CCFFFF")
                i = i + 1
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 修正_請求書
    def btn3_click():
        try:
            pgdb = psycopg2.connect(parameter)
            cur = pgdb.cursor()
            item = tree_1.focus()
            values = tree_1.item(item, "values")
            id = values[0]
            col_l = ["code", "code_name", "year", "month", "material_code", "construction_no", "bat_no", "slip_no", "day",
                     "weight", "unit_price", "sales_amount", "tax_district", "registration_number", "processor",
                     "registration_date", "content_check"]
            table_name = "t_price.material_claim_mc_invoice"
            try:
                for i, r in enumerate(tb_l_inv):
                    if col_l[i] == "weight" or col_l[i] == "unit_price":
                        if r.get() != "":
                            cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (float(r.get()), id,))
                    elif col_l[i] == "sales_amount":
                        if r.get() != "":
                            cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (int(float(r.get())), id,))
                    elif col_l[i] == "processor":
                        cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (str(getpass.getuser()), id,))
                    elif col_l[i] == "registration_date":
                        cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (datetime.datetime.now(), id,))
                        ans = bln1.get()
                        if ans is True:
                            cur.execute(f'update {table_name} set content_check = %s where id = %s;', (1, id,))
                        else:
                            cur.execute(f'update {table_name} set content_check = %s where id = %s;', (0, id,))
                    else:
                        cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (r.get(), id,))
                pgdb.commit()
            except Exception as ex:
                cur.close()
                pgdb.close()
                messagebox.showinfo("エラー", "登録中にエラーが発生しました。\n内容を確認してください。\n" + str(ex))
                return
            cur.close()
            pgdb.close()
            df = pandas.read_sql(sql=text(f'SELECT * FROM {table_name}'), con=engine.connect())
            df = df.sort_values('id', ascending=True)
            new_row = pd.DataFrame({'id': [""], 'code': [""], 'code_name': [""], 'year': [""], 'month': [""],
                                    'material_code': [""], 'construction_no': [""], 'bat_no': [""], 'slip_no': [""],
                                    'day': [""], 'weight': [""], 'dummy_1': [""], 'unit_price': [""], 'dummy_2': [""],
                                    'sales_amount': [""], 'dummy_3': [""], 'dummy_4': [""], 'dummy_5': [""],
                                    'tax_district': [""], 'registration_number': [""], 'processor': [""],
                                    'registration_date': [""], 'content_check': [""]})
            df = pd.concat([df, new_row], ignore_index=True).fillna("")
            tree_1.delete(*tree_1.get_children())
            i = 0
            for r in df.itertuples(index=False):
                tree_1.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                if i & 1:
                    tree_1.tag_configure(i, background="#CCFFFF")
                i = i + 1
            if saved_selection_1:
                tree_1.selection_add(saved_selection_1)
                tree_1.focus(saved_selection_1)
                tree_1.selection_set(saved_selection_1)
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 修正_調整金
    def btn4_click():
        try:
            pgdb = psycopg2.connect(parameter)
            cur = pgdb.cursor()
            item = tree_2.focus()
            values = tree_2.item(item, "values")
            id = values[0]
            col_l = ["suppliers", "suppliers_name", "year", "month", "copper_species", "copper_species_name", "material_code",
                     "weight", "sales_amount", "price_adjustment_1", "price_adjustment_2", "processor", "registration_date",
                     "content_check"]
            table_name = "t_price.material_claim_mc_adjustment"
            try:
                for i, r in enumerate(tb_l_ajs):
                    if col_l[i] == "weight":
                        if r.get() != "":
                            cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (float(r.get()), id,))
                    elif col_l[i] == "sales_amount" or col_l[i] == "price_adjustment_1" or col_l[i] == "price_adjustment_2":
                        if r.get() != "":
                            cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (int(float(r.get())), id,))
                    elif col_l[i] == "processor":
                        cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (str(getpass.getuser()), id,))
                    elif col_l[i] == "registration_date":
                        cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (datetime.datetime.now(), id,))
                        ans = bln2.get()
                        if ans is True:
                            cur.execute(f'update {table_name} set content_check = %s where id = %s;', (1, id,))
                        else:
                            cur.execute(f'update {table_name} set content_check = %s where id = %s;', (0, id,))
                    else:
                        cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (r.get(), id,))
                pgdb.commit()
            except Exception as ex:
                cur.close()
                pgdb.close()
                messagebox.showinfo("エラー", "登録中にエラーが発生しました。\n内容を確認してください。\n" + str(ex))
                return
            cur.close()
            pgdb.close()
            df = pandas.read_sql(sql=text(f'SELECT * FROM {table_name}'), con=engine.connect())
            df = df.fillna("").sort_values('id', ascending=True)
            new_row = pd.DataFrame({'id': [""], 'suppliers': [""], 'suppliers_name': [""], 'year': [""], 'month': [""],
                                    'copper_species': [""], 'material_code': [""], 'weight': [""], 'sales_amount': [""],
                                    'price_adjustment_1': [""], 'price_adjustment_2': [""], 'copper_species_name': [""],
                                    'processor': [""], 'registration_date': [""], 'content_check': [""]})
            df = pd.concat([df, new_row], ignore_index=True)
            df = df[
                ["id", "suppliers", "suppliers_name", "year", "month", "copper_species", "copper_species_name", "material_code",
                 "weight", "sales_amount", "price_adjustment_1", "price_adjustment_2", "processor", "registration_date",
                 "content_check"]].copy().fillna("")
            tree_2.delete(*tree_2.get_children())
            i = 0
            for r in df.itertuples(index=False):
                tree_2.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                if i & 1:
                    tree_2.tag_configure(i, background="#CCFFFF")
                i = i + 1
            if saved_selection_2:
                tree_2.selection_add(saved_selection_2)
                tree_2.focus(saved_selection_2)
                tree_2.selection_set(saved_selection_2)
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 削除_請求書
    def btn5_click():
        try:
            item = tree_1.focus()
            if item == "":
                return
            values = tree_1.item(item, "values")
            values = list(values)
            answer1 = messagebox.askyesno("確認", "選択されている番号を削除しますが、よろしいですか？")
            if answer1 is False:
                return
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            Cur.execute("delete from t_price.material_claim_mc_invoice where id = %s;", (values[0],))
            PGDB.commit()
            Cur.close()
            PGDB.close()
            df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_mc_invoice'), con=engine.connect())
            df = df.sort_values('id', ascending=True)
            new_row = pd.DataFrame({'id': [""], 'suppliers': [""], 'suppliers_name': [""], 'year': [""], 'month': [""],
                                    'copper_species': [""], 'material_code': [""], 'weight': [""], 'sales_amount': [""],
                                    'price_adjustment_1': [""], 'price_adjustment_2': [""], 'copper_species_name': [""],
                                    'processor': [""], 'registration_date': [""], 'content_check': [""]})
            df = pd.concat([df, new_row], ignore_index=True).fillna("")
            tree_1.delete(*tree_1.get_children())
            i = 0
            for r in df.itertuples(index=False):
                tree_1.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                if i & 1:
                    tree_1.tag_configure(i, background="#CCFFFF")
                i = i + 1
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 削除_調整金
    def btn6_click():
        try:
            item = tree_2.focus()
            if item == "":
                return
            values = tree_2.item(item, "values")
            values = list(values)
            answer1 = messagebox.askyesno("確認", "選択されている番号を削除しますが、よろしいですか？")
            if answer1 is False:
                return
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            Cur.execute("delete from t_price.material_claim_mc_adjustment where id = %s;", (values[0],))
            PGDB.commit()
            Cur.close()
            PGDB.close()
            df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_mc_adjustment'), con=engine.connect())
            df = df.fillna("").sort_values('id', ascending=True)
            new_row = pd.DataFrame({'id': [""], 'suppliers': [""], 'suppliers_name': [""], 'year': [""], 'month': [""],
                                    'copper_species': [""], 'material_code': [""], 'weight': [""], 'sales_amount': [""],
                                    'price_adjustment_1': [""], 'price_adjustment_2': [""], 'copper_species_name': [""],
                                    'processor': [""], 'registration_date': [""], 'content_check': [""]})
            df = pd.concat([df, new_row], ignore_index=True)
            df = df[["id", "suppliers", "suppliers_name", "year", "month", "copper_species", "copper_species_name",
                     "material_code", "weight", "sales_amount", "price_adjustment_1", "price_adjustment_2", "processor",
                     "registration_date", "content_check"]].copy()
            tree_2.delete(*tree_2.get_children())
            i = 0
            for r in df.itertuples(index=False):
                tree_2.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                if i & 1:
                    tree_2.tag_configure(i, background="#CCFFFF")
                i = i + 1
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 処理開始
    def btn7_click():
        try:
            df_master_inv = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_mc_invoice'), con=engine.connect())
            df_master_adj = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_mc_adjustment'),
                                            con=engine.connect())
            if df_master_inv.empty:
                messagebox.showinfo("エラー", "処理を行うデータがありません。")
                return
            df_ans = df_master_inv[(df_master_inv['content_check'] == int(0))]
            if not df_ans.empty:
                messagebox.showinfo("エラー",
                                    "確認できていない内容があります。\n全ての項目に「確認済」のチェックをつけて実行してください")
                return
            df_ans = df_master_adj[(df_master_adj['content_check'] == int(0))]
            if not df_ans.empty:
                messagebox.showinfo("エラー",
                                    "確認できていない内容があります。\n全ての項目に「確認済」のチェックをつけて実行してください")
                return
            IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
            day = str(datetime.date.today())
            Save_file1 = tkinter.filedialog.asksaveasfilename(initialfile=day, initialdir=IDir, title="保存箇所選択",
                                                              filetypes=[("XLSXファイル", "*.xlsx")])
            if len(Save_file1) == 0:
                return
            # 買掛データ生成
            col_l_1 = ["FCOMPANYID", "FINVCNO", "FLINENO", "FSUPPLIER", "FPAYTOCD", "FPAYDEPT", "FITEMNO", "FITEMLN", "FWHCD",
                       "FINVCDTE", "FINVCQTY", "FINVCPRC", "FINVCAMT", "FPROCESSCOSTAMT", "FMATERIALCOSTAMT", "FPURCHASECOSTAMT",
                       "FPAYCOMAMT", "FCIAMT", "FEQUIPMENTDPRCTIONAMT", "FCURR", "FCHARGETYP", "FAPTYP", "FAPBILLTYP",
                       "FFREETAXFLG", "FLMRECORDEDFLG", "FNOTACCOUNTINGFLG", "FORIGTRNDTE", "FNOTE", "FPURDEPT",
                       "FPROCESSCOSTPRC", "FMATERIALCOSTPRC", "FPURCHASECOSTPRC", "FPAYCOMPRC", "FCICOSTPRC"]
            col_l_2 = ["会社ID", "納品書No", "行No", "仕入先", "支払先", "支払部門", "品目No", "品目No正式名称", "納入在庫場所", "取引日",
                       "納品書数量", "納品書単価", "納品書金額", "加工費金額", "材料費金額", "購入品費金額", "有償社給費金額", "CI額",
                       "要具償却費金額", "通貨コード", "振替タイプ", "買掛タイプ", "買掛取引タイプ", "不課税ﾌﾗｸﾞ", "前月計上ﾌﾗｸﾞ",
                       "経理計上対象外ﾌﾗｸﾞ", "元取引日", "備考", "購買部門", "加工費単価", "材料費単価", "購入品費単価",
                       "有償支給費単価", "CI単価"]
            col_l_3 = ["(必須項目)", "(任意項目)", "(任意項目)", "(必須項目)", "(必須項目)", "(必須項目)", "(任意項目)", "(任意項目)",
                       "(任意項目)", "(必須項目)", "(必須項目)", "(必須項目)", "(必須項目)", "(任意項目)", "(任意項目)", "(任意項目)",
                       "(任意項目)", "(任意項目)", "(任意項目)", "(必須項目)", "(必須項目)", "(必須項目)", "(必須項目)", "(任意項目)",
                       "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(必須項目)", "(任意項目)", "(任意項目)", "(任意項目)",
                       "(任意項目)", "(任意項目)"]
            df = pandas.DataFrame(columns=col_l_1)
            df_master_inv['day'] = "20" + df_master_inv['day']
            df_master_inv['date'] = pd.to_datetime(df_master_inv['day'], format='%Y%m%d')
            df_master_inv['days'] = df_master_inv['date'].dt.strftime('%Y/%m/%d')
            df_master_inv.drop(columns=['date'], inplace=True)
            df["FITEMLN"] = df_master_inv["material_code"]  # 材料コード
            df["FINVCDTE"] = df_master_inv["days"]  # 日付
            df["FINVCQTY"] = df_master_inv["weight"]  # 納品重量
            df["FINVCPRC"] = df_master_inv["unit_price"]  # 材料請求単価
            df["FINVCAMT"] = df_master_inv["sales_amount"]  # 請求金額
            df["FMATERIALCOSTAMT"] = df_master_inv["sales_amount"]  # 請求材料金額
            df["FNOTE"] = "/"
            df_info = pandas.read_sql(sql=text('SELECT * FROM m_code.material_information_str'), con=engine.connect())
            for r in df_info.itertuples():
                df_check = df[(df['FITEMLN'] == r.material_code)]
                if df_check.empty:
                    continue
                df.loc[(df['FITEMLN'] == r.material_code), 'FCOMPANYID'] = r.company_id  # 会社ID
                df.loc[(df['FITEMLN'] == r.material_code), 'FSUPPLIER'] = r.purchase_po  # 仕入先
                df.loc[(df['FITEMLN'] == r.material_code), 'FPAYTOCD'] = r.payment_po  # 支払先
                df.loc[(df['FITEMLN'] == r.material_code), 'FPAYDEPT'] = r.payment_department_po  # 支払部門
                df.loc[(df['FITEMLN'] == r.material_code), 'FCURR'] = r.currency  # 通貨コード
                df.loc[(df['FITEMLN'] == r.material_code), 'FCHARGETYP'] = r.transfer_type_po  # 振替タイプ
                df.loc[(df['FITEMLN'] == r.material_code), 'FAPTYP'] = r.accounts_payable_po  # 買掛タイプ
                df.loc[(df['FITEMLN'] == r.material_code), 'FAPBILLTYP'] = r.transaction_type_po  # 買掛取引タイプ
                df.loc[(df['FITEMLN'] == r.material_code), 'FPURDEPT'] = r.department  # 購買部門
                df.loc[(df['FITEMLN'] == r.material_code), 'FMATERIALCOSTPRC'] = r.unit_price_po  # 材料単価
            wb = openpyxl.Workbook()
            ws = wb.worksheets[0]
            for i, c in enumerate(col_l_1):
                ws.cell(row=1, column=1 + i).value = c
            for i, c in enumerate(col_l_2):
                ws.cell(row=2, column=1 + i).value = c
            for i, c in enumerate(col_l_3):
                ws.cell(row=3, column=1 + i).value = c
            array = df.values.tolist()
            for y, row in enumerate(array):
                for x, cell in enumerate(row):
                    ws.cell(row=4 + y, column=1 + x, value=array[y][x])
            Save = Save_file1 + "_KLX_POINVCF_1000.xlsx"
            wb.save(Save)
            wb.close()
            # 売掛データ生成
            col_l_1 = ["FCOMPANYID", "FINVCNO", "FARINVCLINENO", "FCUSTCD", "FBILLTOCD", "FSHIPTOCD", "FDESTINATION",
                       "FINVCDTE", "FORGSALESDTE", "FPREVMNTHACCFLG", "FSHIPDATE", "FPLNSALESDTE", "FSLSDEPT", "FBILLDEPT",
                       "FCURR", "FNOTE", "FARTYP", "FARBILLTYP", "FBILLCONDCD", "FCUSTITEM", "FPRDCD", "FITEMNO", "FITEMDESC",
                       "FINVCQTY", "FPRCSPRC", "FMTRLPRC", "FCGDSUPPRC", "FSSPARTPRC", "FDEPPRC", "FINVCPRC", "FPRCSAMT",
                       "FMTRLAMT", "FCGDSUPAMT", "FSSPARTAMT", "FSPFIXDAMT", "FDEPAMT", "FINVCAMT", "FPLNAPPLY", "FWORKNO",
                       "FM2DONO", "FNOTACCFLG", "FNOTTAXFLG", "FMCSLIPNO", "FKLODRCLASS", "FACCPTEDFLG", "FSPFIXDFLG"]
            col_l_2 = ["会社ID", "売掛納品書No", "行No", "顧客", "請求先", "出荷先", "届け先", "取引日", "元売上日", "前月計上F", "出荷日",
                       "検収予定日", "営業部門", "請求部門", "通貨", "備考", "売掛タイプ", "売掛取引タイプ", "請求基準", "客先品目No",
                       "製品コード", "品目No", "品目記述", "数量", "加工費単価", "材料費単価", "有償部品費単価", "自給部品費単価",
                       "償却費単価", "合計単価", "加工費金額", "材料費金額", "有償部品費金額", "自給部品費金額", "特単固定費金額", "償却費金額",
                       "合計金額", "計区", "工事番号", "納品番号", "経理計上対象外", "不課税", "マツダ伝票No", "受注明細区分", "未検収",
                       "特単固定費フラグ"]
            col_l_3 = ["(必須項目)", "(任意項目)", "(任意項目)", "(必須項目)", "(必須項目)", "(任意項目)", "(任意項目)", "(必須項目)",
                       "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(必須項目)", "(任意項目)", "(必須項目)", "(任意項目)",
                       "(必須項目)", "(必須項目)", "(必須項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)",
                       "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)",
                       "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)",
                       "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)"]
            df = pandas.DataFrame(columns=col_l_1)
            df["FINVCDTE"] = df_master_inv["days"]  # 日付
            df["FITEMDESC"] = df_master_inv["material_code"]  # 材料コード
            df["FINVCQTY"] = df_master_inv["weight"]  # 納品重量
            df["FMTRLAMT"] = df_master_inv["sales_amount"]  # 材料費金額
            df["FINVCAMT"] = df_master_inv["sales_amount"]  # 合計金額
            df["FM2DONO"] = df_master_inv["slip_no"]  # 注文番号
            for r in df_info.itertuples():
                df_check = df[(df['FITEMDESC'] == r.material_code)]
                if df_check.empty:
                    continue
                df.loc[(df['FITEMDESC'] == r.material_code), 'FCOMPANYID'] = r.company_id  # 会社ID
                df.loc[(df['FITEMDESC'] == r.material_code), 'FMTRLPRC'] = r.unit_price_ar  # 払出単価
                df.loc[(df['FITEMDESC'] == r.material_code), 'FINVCPRC'] = r.unit_price_ar  # 合計単価
                df.loc[(df['FITEMDESC'] == r.material_code), 'FCUSTCD'] = r.client_ar  # 顧客コード
                df.loc[(df['FITEMDESC'] == r.material_code), 'FBILLTOCD'] = r.billing_address_ar  # 請求先
                df.loc[(df['FITEMDESC'] == r.material_code), 'FSLSDEPT'] = r.department  # 営業部門
                df.loc[(df['FITEMDESC'] == r.material_code), 'FCURR'] = r.currency  # 通貨
                df.loc[(df['FITEMDESC'] == r.material_code), 'FARTYP'] = r.accounts_receivable_ar  # 売掛タイプ
                df.loc[(df['FITEMDESC'] == r.material_code), 'FARBILLTYP'] = r.transaction_type_ar  # 売掛取引タイプ
                df.loc[(df['FITEMDESC'] == r.material_code), 'FBILLCONDCD'] = r.claim_standard_ar  # 請求基準
                df.loc[(df['FITEMDESC'] == r.material_code), 'FWORKNO'] = r.construction_no_ar  # 工事番号
            wb = openpyxl.Workbook()
            ws = wb.worksheets[0]
            for i, c in enumerate(col_l_1):
                ws.cell(row=1, column=1 + i).value = c
            for i, c in enumerate(col_l_2):
                ws.cell(row=2, column=1 + i).value = c
            for i, c in enumerate(col_l_3):
                ws.cell(row=3, column=1 + i).value = c
            array = df.values.tolist()
            for y, row in enumerate(array):
                for x, cell in enumerate(row):
                    ws.cell(row=4 + y, column=1 + x, value=array[y][x])
            Save = Save_file1 + "_KLX_ARINVCF_1000.xlsx"
            wb.save(Save)
            wb.close()
            # hstへデータ移行
            df_inv = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_mc_invoice'), con=engine.connect())
            df_adj = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_mc_adjustment'), con=engine.connect())
            col_l_inv = ["code", "code_name", "year", "month", "material_code", "construction_no", "bat_no", "slip_no",
                         "day", "weight", "dummy_1", "unit_price", "dummy_2", "sales_amount", "dummy_3", "dummy_4",
                         "dummy_5", "tax_district", "registration_number", "processor", "registration_date"]
            col_l_adj = ["suppliers", "suppliers_name", "year", "month", "copper_species", "material_code", "weight",
                         "sales_amount", "price_adjustment_1", "price_adjustment_2", "copper_species_name",
                         "processor", "registration_date"]
            table_name_inv = "t_price.material_claim_mc_invoice_hst"
            table_name_adj = "t_price.material_claim_mc_adjustment_hst"
            sql_inv = f'INSERT INTO {table_name_inv} ({", ".join(col_l_inv)}) VALUES ({", ".join(["%s"] * len(col_l_inv))})'
            sql_adj = f'INSERT INTO {table_name_adj} ({", ".join(col_l_adj)}) VALUES ({", ".join(["%s"] * len(col_l_adj))})'
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            for r in df_inv.itertuples():
                ans_l = []
                for c in col_l_inv:
                    if c == "sales_amount":
                        if getattr(r, c) != "":
                            ans_l.append(int(float(getattr(r, c))))
                        else:
                            ans_l.append(0)
                    elif c == "weight" or c == "unit_price":
                        if getattr(r, c) != "":
                            ans_l.append(float(getattr(r, c)))
                        else:
                            ans_l.append(0)
                    else:
                        ans_l.append(getattr(r, c))
                Cur.execute(sql_inv, ans_l)
            for r in df_adj.itertuples():
                ans_l = []
                for c in col_l_adj:
                    if c == "sales_amount" or c == "price_adjustment_1" or c == "price_adjustment_2":
                        if getattr(r, c) != "":
                            ans_l.append(int(float(getattr(r, c))))
                        else:
                            ans_l.append(0)
                    elif c == "weight":
                        if getattr(r, c) != "":
                            ans_l.append(float(getattr(r, c)))
                        else:
                            ans_l.append(0)
                    else:
                        ans_l.append(getattr(r, c))
                Cur.execute(sql_adj, ans_l)
            Cur.execute("delete from t_price.material_claim_mc_invoice;")
            Cur.execute("delete from t_price.material_claim_mc_adjustment;")
            PGDB.commit()
            Cur.close()
            PGDB.close()
            tree_1.delete(*tree_1.get_children())
            tree_2.delete(*tree_2.get_children())
            messagebox.showinfo("完了", "処理完了")
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 情報転記_請求書
    def on_select_1(ev):
        try:
            """Treeviewでアイテムが選択された時のコールバック"""
            # 選択されたアイテムの値を取得
            item = tree_1.focus()
            if item == "":
                return
            values = tree_1.item(item, "values")
            values = list(values)
            if values[0] == "":
                return
            # 値をテキストボックスにセット
            n = 0
            for i, r in enumerate(values):
                if i == 0 or i == 11 or i == 13 or i == 15 or i == 16 or i == 17 or i >= 23:
                    continue
                elif i == 22:
                    if int(r) == 1:
                        ck_1.select()
                    else:
                        ck_1.deselect()
                else:
                    tb_l_inv[n].delete(0, tk.END)
                    tb_l_inv[n].insert(0, r)
                    n += 1
            global saved_selection_1
            saved_selection_1 = tree.selection()
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 情報転記_調整金
    def on_select_2(ev):
        try:
            """Treeviewでアイテムが選択された時のコールバック"""
            # 選択されたアイテムの値を取得
            item = tree_2.focus()
            if item == "":
                return
            values = tree_2.item(item, "values")
            values = list(values)
            if values[0] == "":
                return
            # 値をテキストボックスにセット
            n = 0
            for i, r in enumerate(values):
                if i == 0:
                    continue
                elif i == 14:
                    if int(r) == 1:
                        ck_2.select()
                    else:
                        ck_2.deselect()
                else:
                    tb_l_ajs[n].delete(0, tk.END)
                    tb_l_ajs[n].insert(0, r)
                    n += 1
            global saved_selection_2
            saved_selection_2 = tree_2.selection()
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    def click_close():
        sub_win_2.destroy()
        sub_win_3.destroy()

    # 確認画面
    sub_win_2 = tkinter.Tk()
    sub_win_2.title("請求書突合確認_マツダ")
    sub_win_2.geometry("1350x700")
    sub_frm_2 = ttk.Frame(sub_win_2)
    sub_frm_2.place(x=0, y=0, width=1350, height=700)
    l_tree_1 = ["ID", "取引先", "取引先名", "年", "月", "材料コード", "工事番号", "バッチNo.", "伝票No.", "年月日", "重量", "　",
                "単価_円", "　", "売上金額_円", "　", "　", "　", "税区", "登録番号", "処理者", "処理日", "項目確認"]
    tree_1 = ttk.Treeview(sub_win_2)
    l_tree_c = 0
    for r in l_tree_1:
        l_tree_c += 1
    tree_1["columns"] = (", ".join([f"{i}" for i in range(l_tree_c)]))
    tree_1["show"] = "headings"
    i = 0
    for r in l_tree_1:
        tree_1.heading(i, text=r)
        tree_1.column(i, width=100)
        i += 1
    tree_1.place(x=10, y=50, height=250, width=1330)
    scroll = tkinter.Scrollbar(tree_1, orient=tkinter.VERTICAL, command=tree_1.yview)
    scroll.pack(side=tkinter.RIGHT, fill="y")
    tree_1["yscrollcommand"] = scroll.set
    scroll2 = tkinter.Scrollbar(tree_1, orient=tkinter.HORIZONTAL, command=tree_1.xview)
    scroll2.pack(side=tkinter.BOTTOM, fill="x")
    tree_1["xscrollcommand"] = scroll2.set
    # ツリーでアイテムが選択されたときにon_select関数を呼び出すように設定
    tree_1.bind("<<TreeviewSelect>>", on_select_1)
    df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_mc_invoice'), con=engine.connect())
    df = df.sort_values('id', ascending=True)
    new_row = pd.DataFrame({'id': [""], 'code': [""], 'code_name': [""], 'year': [""], 'month': [""],
                            'material_code': [""], 'construction_no': [""], 'bat_no': [""], 'slip_no': [""],
                            'day': [""], 'weight': [""], 'dummy_1': [""], 'unit_price': [""], 'dummy_2': [""],
                            'sales_amount': [""], 'dummy_3': [""], 'dummy_4': [""], 'dummy_5': [""],
                            'tax_district': [""], 'registration_number': [""], 'processor': [""],
                            'registration_date': [""], 'content_check': [""]})
    df = pd.concat([df, new_row], ignore_index=True).fillna("")
    tree_1.delete(*tree_1.get_children())
    i = 0
    for r in df.itertuples(index=False):
        tree_1.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
        if i & 1:
            tree_1.tag_configure(i, background="#CCFFFF")
        i = i + 1
    l_tree_2 = ["ID", "取引先", "取引先名称", "年", "月", "鋼種", "鋼種名称", "材料コード", "重量_kg", "売上金額", "価格調整＠",
                "価格調整", "処理者", "処理日", "項目確認"]
    tree_2 = ttk.Treeview(sub_win_2)
    l_tree_c = 0
    for r in l_tree_2:
        l_tree_c += 1
    tree_2["columns"] = (", ".join([f"{i}" for i in range(l_tree_c)]))
    tree_2["show"] = "headings"
    i = 0
    for r in l_tree_2:
        tree_2.heading(i, text=r)
        tree_2.column(i, width=100)
        i += 1
    tree_2.place(x=10, y=400, height=250, width=1330)
    scroll2 = tkinter.Scrollbar(tree_2, orient=tkinter.VERTICAL, command=tree_2.yview)
    scroll2.pack(side=tkinter.RIGHT, fill="y")
    tree_2["yscrollcommand"] = scroll2.set
    scroll3 = tkinter.Scrollbar(tree_2, orient=tkinter.HORIZONTAL, command=tree_2.xview)
    scroll3.pack(side=tkinter.BOTTOM, fill="x")
    tree_2["xscrollcommand"] = scroll3.set
    # ツリーでアイテムが選択されたときにon_select関数を呼び出すように設定
    tree_2.bind("<<TreeviewSelect>>", on_select_2)
    df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_mc_adjustment'), con=engine.connect())
    df = df.fillna("").sort_values('id', ascending=True)
    new_row = pd.DataFrame({'id': [""], 'suppliers': [""], 'suppliers_name': [""], 'year': [""], 'month': [""],
                            'copper_species': [""], 'material_code': [""], 'weight': [""], 'sales_amount': [""],
                            'price_adjustment_1': [""],  'price_adjustment_2': [""], 'copper_species_name': [""],
                            'processor': [""], 'registration_date': [""], 'content_check': [""]})
    df = pd.concat([df, new_row], ignore_index=True)
    df = df[["id", "suppliers", "suppliers_name", "year", "month", "copper_species", "copper_species_name", "material_code",
             "weight", "sales_amount", "price_adjustment_1", "price_adjustment_2", "processor", "registration_date",
             "content_check"]].copy()
    tree_2.delete(*tree_2.get_children())
    i = 0
    for r in df.itertuples(index=False):
        tree_2.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
        if i & 1:
            tree_2.tag_configure(i, background="#CCFFFF")
        i = i + 1
    sub_win_2.columnconfigure(0, weight=1)
    sub_win_2.rowconfigure(0, weight=1)
    sub_frm_2.columnconfigure(1, weight=1)
    lb_1 = ttk.Label(sub_frm_2, text="2250_請求書（支給材料）", font=("", 15))
    lb_1.place(x=550, y=10, width=350, height=30, anchor=tkinter.NW)
    sub_btn1 = ttk.Button(sub_frm_2, text="インポート_請求書", width=100, command=btn1_click)
    sub_btn1.place(x=1200, y=10, width=130, height=30, anchor=tkinter.NW)
    sub_btn2 = ttk.Button(sub_frm_2, text="項目削除", width=100, command=btn5_click)
    sub_btn2.place(x=150, y=300, width=80, height=30, anchor=tkinter.NW)
    lb_3 = ttk.Label(sub_frm_2, text="2300_材料価格調整金明細書（支給材料）", font=("", 15))
    lb_3.place(x=500, y=350, width=350, height=30, anchor=tkinter.NW)
    sub_btn3 = ttk.Button(sub_frm_2, text="インポート_調整金", width=100, command=btn2_click)
    sub_btn3.place(x=1200, y=350, width=130, height=30, anchor=tkinter.NW)
    sub_btn4 = ttk.Button(sub_frm_2, text="項目削除", width=100, command=btn6_click)
    sub_btn4.place(x=150, y=650, width=80, height=30, anchor=tkinter.NW)
    sub_btn5 = ttk.Button(sub_frm_2, text="処理開始", width=100, command=btn7_click)
    sub_btn5.place(x=1230, y=650, width=80, height=30, anchor=tkinter.NW)
    # 修正入力画面
    sub_win_3 = tkinter.Tk()
    sub_win_3.title("請求書突合編集_マツダ")
    sub_win_3.geometry("1350x700")
    sub_frm_3 = ttk.Frame(sub_win_3)
    sub_frm_3.place(x=0, y=0, width=1350, height=700)
    lb_5 = ttk.Label(sub_frm_3, text="2250_請求書（支給材料）", font=("", 15))
    lb_5.place(x=550, y=10, width=350, height=30, anchor=tkinter.NW)
    tb_l_inv = []
    lb_l_1 = ["取引先", "取引先名", "年"]
    lb_l_2 = ["月", "材料コード", "工事番号"]
    lb_l_3 = ["バッチNo.", "伝票No.", "年月日"]
    lb_l_4 = ["重量", "単価_円", "売上金額_円"]
    lb_l_5 = ["税区", "登録番号", "処理者"]
    lb_l_6 = ["処理日"]
    x = 0
    for i in lb_l_1:
        lb = ttk.Label(sub_frm_3, text=i, font=("", 15))
        lb.place(x=10 + x, y=50, width=150, height=30, anchor=tkinter.NW)
        tb = ttk.Entry(sub_frm_3, font=("", 15))
        tb.place(x=160 + x, y=50, width=200, height=30, anchor=tkinter.NW)
        tb_l_inv.append(tb)
        x += 360
    x = 0
    for i in lb_l_2:
        lb = ttk.Label(sub_frm_3, text=i, font=("", 15))
        lb.place(x=10 + x, y=90, width=150, height=30, anchor=tkinter.NW)
        tb = ttk.Entry(sub_frm_3, font=("", 15))
        tb.place(x=160 + x, y=90, width=200, height=30, anchor=tkinter.NW)
        tb_l_inv.append(tb)
        x += 360
    x = 0
    for i in lb_l_3:
        lb = ttk.Label(sub_frm_3, text=i, font=("", 15))
        lb.place(x=10 + x, y=130, width=150, height=30, anchor=tkinter.NW)
        tb = ttk.Entry(sub_frm_3, font=("", 15))
        tb.place(x=160 + x, y=130, width=200, height=30, anchor=tkinter.NW)
        tb_l_inv.append(tb)
        x += 360
    x = 0
    for i in lb_l_4:
        lb = ttk.Label(sub_frm_3, text=i, font=("", 15))
        lb.place(x=10 + x, y=170, width=150, height=30, anchor=tkinter.NW)
        tb = ttk.Entry(sub_frm_3, font=("", 15))
        tb.place(x=160 + x, y=170, width=200, height=30, anchor=tkinter.NW)
        tb_l_inv.append(tb)
        x += 360
    x = 0
    for i in lb_l_5:
        lb = ttk.Label(sub_frm_3, text=i, font=("", 15))
        lb.place(x=10 + x, y=210, width=150, height=30, anchor=tkinter.NW)
        tb = ttk.Entry(sub_frm_3, font=("", 15))
        tb.place(x=160 + x, y=210, width=200, height=30, anchor=tkinter.NW)
        tb_l_inv.append(tb)
        x += 360
    x = 0
    for i in lb_l_6:
        lb = ttk.Label(sub_frm_3, text=i, font=("", 15))
        lb.place(x=10 + x, y=250, width=150, height=30, anchor=tkinter.NW)
        tb = ttk.Entry(sub_frm_3, font=("", 15))
        tb.place(x=160 + x, y=250, width=200, height=30, anchor=tkinter.NW)
        tb_l_inv.append(tb)
        x += 360
    bln1 = tkinter.BooleanVar(master=sub_frm_3)
    ck_1 = tkinter.Checkbutton(sub_win_3, text='確認済', variable=bln1, font=("", 15), command=btn3_click)
    ck_1.place(x=1200, y=300, width=100, height=30, anchor=tkinter.NW)
    lb_6 = ttk.Label(sub_frm_3, text="2300_材料価格調整金明細書（支給材料）", font=("", 15))
    lb_6.place(x=500, y=350, width=350, height=30, anchor=tkinter.NW)
    tb_l_ajs = []
    lb_l_7 = ["取引先", "取引先名称", "年"]
    lb_l_8 = ["月", "鋼種", "鋼種名称"]
    lb_l_9 = ["材料コード", "重量_kg", "売上金額"]
    lb_l_10 = ["価格調整＠", "価格調整", "処理者"]
    lb_l_11 = ["処理日"]
    x = 0
    for i in lb_l_7:
        lb = ttk.Label(sub_frm_3, text=i, font=("", 15))
        lb.place(x=10 + x, y=400, width=150, height=30, anchor=tkinter.NW)
        tb = ttk.Entry(sub_frm_3, font=("", 15))
        tb.place(x=160 + x, y=400, width=200, height=30, anchor=tkinter.NW)
        tb_l_ajs.append(tb)
        x += 360
    x = 0
    for i in lb_l_8:
        lb = ttk.Label(sub_frm_3, text=i, font=("", 15))
        lb.place(x=10 + x, y=440, width=150, height=30, anchor=tkinter.NW)
        tb = ttk.Entry(sub_frm_3, font=("", 15))
        tb.place(x=160 + x, y=440, width=200, height=30, anchor=tkinter.NW)
        tb_l_ajs.append(tb)
        x += 360
    x = 0
    for i in lb_l_9:
        lb = ttk.Label(sub_frm_3, text=i, font=("", 15))
        lb.place(x=10 + x, y=480, width=150, height=30, anchor=tkinter.NW)
        tb = ttk.Entry(sub_frm_3, font=("", 15))
        tb.place(x=160 + x, y=480, width=200, height=30, anchor=tkinter.NW)
        tb_l_ajs.append(tb)
        x += 360
    x = 0
    for i in lb_l_10:
        lb = ttk.Label(sub_frm_3, text=i, font=("", 15))
        lb.place(x=10 + x, y=520, width=150, height=30, anchor=tkinter.NW)
        tb = ttk.Entry(sub_frm_3, font=("", 15))
        tb.place(x=160 + x, y=520, width=200, height=30, anchor=tkinter.NW)
        tb_l_ajs.append(tb)
        x += 360
    x = 0
    for i in lb_l_11:
        lb = ttk.Label(sub_frm_3, text=i, font=("", 15))
        lb.place(x=10 + x, y=560, width=150, height=30, anchor=tkinter.NW)
        tb = ttk.Entry(sub_frm_3, font=("", 15))
        tb.place(x=160 + x, y=560, width=200, height=30, anchor=tkinter.NW)
        tb_l_ajs.append(tb)
        x += 360
    bln2 = tkinter.BooleanVar(master=sub_frm_3)
    ck_2 = tkinter.Checkbutton(sub_win_3, text='確認済', variable=bln2, font=("", 15), command=btn4_click)
    ck_2.place(x=1200, y=650, width=100, height=30, anchor=tkinter.NW)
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
