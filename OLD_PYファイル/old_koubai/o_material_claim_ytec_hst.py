import os
import io
import csv
import datetime
from dateutil.relativedelta import relativedelta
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

def open(window, title):
    # DB接続
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y, engine_kp01_a = p_db_conn.open()
    try:
        # 修正
        def btn1_click():
            try:
                col_l = ["data_kinds", "parts_number", "purchase_day", "slip_no", "trader_code", "provision_quantity",
                         "material_price", "taking_out_price", "warehousing_number", "thickness", "width", "length",
                         "input_day", "material_code", "registration_price", "delivery_record", "processor",
                         "registration_date"]
                PGDB = psycopg2.connect(parameter)
                Cur = PGDB.cursor()
                item = tree.focus()
                values = tree.item(item, "values")
                no = values[0]
                table_name = "t_price.material_claim_ytec_hst"
                try:
                    for i, r in enumerate(tb_l):
                        if i == 16:
                            Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (str(getpass.getuser()), no,))
                        elif i == 17:
                            Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (datetime.datetime.now(), no,))
                        elif i == 6 or i == 14:
                            if r.get() != "":
                                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (float(r.get()), no,))
                            else:
                                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (None, no,))
                        elif i == 5 or i == 7 or i == 8 or i == 15:
                            if r.get() != "":
                                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (int(float(r.get())), no,))
                            else:
                                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (None, no,))
                        else:
                            Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (r.get(), no,))
                    PGDB.commit()
                    Cur.close()
                    PGDB.close()
                    year = tb_3.get()
                    parts = tb_4.get()
                    df_hst = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_ytec_hst'), con=engine.connect())
                    df_hst = df_hst.replace({None: "", }).fillna("")
                    if year != "":
                        dt_s = datetime.datetime.strptime(year + "01", '%Y%m%d').date()
                        dt_e = dt_s + relativedelta(months=1)
                        df_hst = df_hst[(df_hst['purchase_day'] >= dt_s) & (df_hst['purchase_day'] < dt_e)]
                    if parts != "":
                        df_hst = df_hst[(df_hst['parts_number'].str.contains(parts))]
                    df_hst = df_hst.sort_values('purchase_day', ascending=True)
                    df_hst = df_hst[["id", "data_kinds", "parts_number", "purchase_day", "slip_no", "trader_code",
                                     "provision_quantity", "material_price", "taking_out_price", "warehousing_number",
                                     "thickness", "width", "length", "input_day", "material_code", "registration_price",
                                     "delivery_record", "processor", "registration_date"]].copy()
                    tree.delete(*tree.get_children())
                    i = 0
                    for r in df_hst.itertuples(index=False):
                        tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                        if i & 1:
                            tree.tag_configure(i, background="#CCFFFF")
                        i = i + 1
                    for i, r in enumerate(tb_l):
                        r.delete(0, tk.END)
                    if saved_selection:
                        tree.selection_add(saved_selection)
                        tree.focus(saved_selection)
                        tree.selection_set(saved_selection)
                except Exception as ex:
                    Cur.close()
                    PGDB.close()
                    messagebox.showinfo("エラー", "修正中にエラーが発生しました。\n修正内容を確認してください。\n" + str(ex))
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # 検索
        def btn2_click():
            try:
                year = tb_3.get()
                parts = tb_4.get()
                df_hst = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_ytec_hst'), con=engine.connect())
                df_hst = df_hst.sort_values('id', ascending=True).replace({None: ""}).fillna("")
                if year != "":
                    dt_s = datetime.datetime.strptime(year + "01", '%Y%m%d').date()
                    dt_e = dt_s + relativedelta(months=1)
                    df_hst = df_hst[(df_hst['purchase_day'] >= dt_s) & (df_hst['purchase_day'] < dt_e)]
                if parts != "":
                    df_hst = df_hst[(df_hst['parts_number'].str.contains(parts))]
                df_hst = df_hst[["id", "data_kinds", "parts_number", "purchase_day", "slip_no", "trader_code",
                                 "provision_quantity", "material_price", "taking_out_price", "warehousing_number",
                                 "thickness", "width", "length", "input_day", "material_code", "registration_price",
                                 "delivery_record", "processor", "registration_date"]].copy()
                df_hst = df_hst.sort_values('purchase_day', ascending=True)
                tree.delete(*tree.get_children())
                i = 0
                for r in df_hst.itertuples(index=False):
                    tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                    if i & 1:
                        tree.tag_configure(i, background="#CCFFFF")
                    i = i + 1
                for i, r in enumerate(tb_l):
                    r.delete(0, tk.END)
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # エクスポート
        def btn3_click():
            try:
                year = tb_3.get()
                parts = tb_4.get()
                out_time = str(year) + "_" + str(parts)
                df_hst = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_ytec_hst'), con=engine.connect())
                df_hst = df_hst.drop('id', axis=1).replace({None: ""}).fillna("")
                if year != "":
                    dt_s = datetime.datetime.strptime(year + "01", '%Y%m%d').date()
                    dt_e = dt_s + relativedelta(months=1)
                    df_hst = df_hst[(df_hst['purchase_day'] >= dt_s) & (df_hst['purchase_day'] < dt_e)]
                if parts != "":
                    df_hst = df_hst[(df_hst['parts_number'].str.contains(parts))]
                df_hst = df_hst[["data_kinds", "parts_number", "purchase_day", "slip_no", "trader_code", "provision_quantity",
                                 "material_price", "taking_out_price", "warehousing_number", "thickness", "width", "length",
                                 "input_day", "material_code", "registration_price", "delivery_record",
                                 "processor", "registration_date"]].copy()
                df_hst = df_hst.sort_values('purchase_day', ascending=True)
                array = df_hst.values.tolist()
                col_l = ["DATA種別", "品番", "仕入日", "伝票番号", "業者コード", "支給数量", "材料単価", "持出数量", "枚数", "厚", "巾",
                         "長さ", "入力日", "材料コード", "登録単価", "納品実績", "処理者", "処理日"]
                wb = openpyxl.Workbook()
                ws = wb.create_sheet(index=0, title="export")
                for i, c in enumerate(col_l):
                    ws.cell(row=1, column=1 + i).value = c
                for y, row in enumerate(array):
                    for x, cell in enumerate(row):
                        ws.cell(row=2 + y, column=1 + x, value=array[y][x])
                IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
                Save_file1 = tkinter.filedialog.asksaveasfilename(initialfile="ワイテック請求精査履歴_" + str(out_time), initialdir=IDir,
                                                                  title="保存箇所選択", filetypes=[("Excelファイル", "*.xlsx")])
                if len(Save_file1) == 0:
                    wb.close()
                    return
                Save = Save_file1 + ".xlsx"
                wb.save(Save)
                wb.close()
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
        sub_win_2.title("ワイテック請求精査履歴_表示")
        sub_win_2.geometry("1350x700")
        sub_frm_2 = ttk.Frame(sub_win_2)
        sub_frm_2.place(x=0, y=0, width=1350, height=700)
        l_tree = ["ID", "DATA種別", "品番", "仕入日", "伝票番号", "業者コード", "支給数量", "材料単価", "持出金額", "枚数", "厚", "幅",
                  "長さ", "入力日", "材料コード", "登録単価", "納品実績", "処理者", "処理日"]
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
        tree.place(x=10, y=50, height=640, width=1330, )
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
        # 修正入力画面
        tb_l = []
        lb_l_1 = ["DATA種別", "品番", "仕入日", "伝票番号", "業者コード", "支給数量", "材料単価", "持出金額", "枚数", "厚", "幅",
                  "長さ", "入力日", "材料コード", "登録単価", "納品実績", "処理者"]
        lb_l_2 = ["処理日"]
        sub_win_3 = tkinter.Tk()
        sub_win_3.title("ワイテック請求精査履歴_編集")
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
        lb_3 = ttk.Label(sub_frm_2, text="仕入日", font=("", 15))
        lb_3.place(x=10, y=10, width=100, height=30, anchor=tkinter.NW)
        tb_3 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_3.place(x=120, y=10, width=100, height=30, anchor=tkinter.NW)
        lb_4 = ttk.Label(sub_frm_2, text="(YYYYMM)", font=("", 10))
        lb_4.place(x=230, y=10, width=100, height=30, anchor=tkinter.NW)
        lb_5 = ttk.Label(sub_frm_2, text="品番", font=("", 15))
        lb_5.place(x=340, y=10, width=100, height=30, anchor=tkinter.NW)
        tb_4 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_4.place(x=450, y=10, width=150, height=30, anchor=tkinter.NW)
        sub_btn1 = ttk.Button(sub_frm_3, text="修正", width=100, command=btn1_click)
        sub_btn1.place(x=1200, y=650, width=80, height=30, anchor=tkinter.NW)
        sub_btn2 = ttk.Button(sub_frm_2, text="検索", width=100, command=btn2_click)
        sub_btn2.place(x=1170, y=10, width=60, height=30, anchor=tkinter.NW)
        sub_btn3 = ttk.Button(sub_frm_2, text="出力", width=100, command=btn3_click)
        sub_btn3.place(x=1250, y=10, width=60, height=30, anchor=tkinter.NW)
        sub_win_3.columnconfigure(0, weight=1)
        sub_win_3.rowconfigure(0, weight=1)
        sub_frm_3.columnconfigure(1, weight=1)
        sub_win_2.protocol("WM_DELETE_WINDOW", click_close)
        sub_win_3.protocol("WM_DELETE_WINDOW", click_close)
        sub_win_2.resizable(False, False)
        sub_win_3.resizable(False, False)
        sub_win_2.mainloop()
        sub_win_3.mainloop()
    except Exception as ex:
        from program import p_error_proc
        p_error_proc.open(ex)
