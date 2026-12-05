import os
import io
import socket
import getpass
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
import openpyxl
import pandas
import pandas as pd
import numpy
from sqlalchemy import create_engine, text
from sqlalchemy.orm.session import sessionmaker
from sqlalchemy.pool import NullPool

def open(window, title):
    # DB接続
    from program import p_db_conn
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y, engine_kp01_a = p_db_conn.open()
    try:
        # 検索
        def btn1_click():
            try:
                ans = cb.get()
                if ans == "":
                    messagebox.showinfo("エラー", "明細タイプが選択されていません")
                    return
                if tb_2.get() != "":
                    year = str(int(str(int(tb_2.get()))[0:4]))
                    month = str(int(str(int(tb_2.get()))[4:6]))
                else:
                    year = ""
                    month = ""
                if ans == "請求書":
                    l_tree = ["取引先", "取引先名", "年", "月", "材料コード", "工事番号", "バッチNo.", "伝票No", "年月日", "重量", "単価_円",
                              "売上金額_円", "税区", "登録番号", "処理者", "処理日"]
                    tree.delete(*tree.get_children())
                    l_tree_c = 0
                    for r in l_tree:
                        l_tree_c += 1
                    tree["columns"] = (", ".join([f"{i}" for i in range(l_tree_c)]))
                    tree["show"] = "headings"
                    for i, r in enumerate(l_tree):
                        tree.heading(i, text=r)
                        tree.column(i, width=100)
                    df_hst = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_mc_invoice_hst'), con=engine.connect())
                    df_hst = df_hst[['code', 'code_name', 'year', 'month', 'material_code', 'construction_no', 'bat_no',
                                     'slip_no', 'day', 'weight', 'unit_price', 'sales_amount', 'tax_district',
                                     'registration_number', 'processor', 'registration_date']].copy()
                    df_hst = df_hst.sort_values(by=['material_code', 'year', 'month'], ascending=[True, True, True])
                    if year != "" and month != "":
                        df_hst = df_hst[(df_hst['year'] == year) & (df_hst['month'] == month)].sort_values('material_code', ascending=True)
                    i = 0
                    for r in df_hst.itertuples(index=False):
                        tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                        if i & 1:
                            tree.tag_configure(i, background="#CCFFFF")
                        i = i + 1
                else:
                    l_tree = ["取引先", "取引先名称", "年", "月", "鋼種", "材料コード", "重量_kg", "売上金額", "価格調整金＠", "価格調整金額",
                              "鋼種名称", "処理者", "処理日"]
                    tree.delete(*tree.get_children())
                    l_tree_c = 0
                    for r in l_tree:
                        l_tree_c += 1
                    tree["columns"] = (", ".join([f"{i}" for i in range(l_tree_c)]))
                    tree["show"] = "headings"
                    for i, r in enumerate(l_tree):
                        tree.heading(i, text=r)
                        tree.column(i, width=100)
                    df_hst = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_mc_adjustment_hst'), con=engine.connect())
                    df_hst = df_hst[['suppliers', 'suppliers_name', 'year', 'month', 'copper_species', 'material_code',
                                     'weight', 'sales_amount', 'price_adjustment_1', 'price_adjustment_2', 'copper_species_name',
                                     'processor', 'registration_date']].copy()
                    df_hst = df_hst.sort_values(by=['material_code', 'year', 'month'], ascending=[True, True, True])
                    if year != "" and month != "":
                        df_hst = df_hst[(df_hst['year'] == year) & (df_hst['month'] == month)].sort_values('material_code', ascending=True)
                    i = 0
                    for r in df_hst.itertuples(index=False):
                        tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                        if i & 1:
                            tree.tag_configure(i, background="#CCFFFF")
                        i = i + 1
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # エクスポート
        def btn2_click():
            try:
                ans = cb.get()
                if ans == "":
                    messagebox.showinfo("エラー", "明細タイプが選択されていません")
                    return
                if tb_2.get() != "":
                    year = str(int(str(int(tb_2.get()))[0:4]))
                    month = str(int(str(int(tb_2.get()))[4:6]))
                else:
                    year = ""
                    month = ""
                if ans == "請求書":
                    l_tree = ["取引先", "取引先名", "年", "月", "材料コード", "工事番号", "バッチNo.", "伝票No", "年月日", "重量", "単価_円",
                              "売上金額_円", "税区", "登録番号", "処理者", "処理日"]
                    l_tree_c = 0
                    for r in l_tree:
                        l_tree_c += 1
                    tree["columns"] = (", ".join([f"{i}" for i in range(l_tree_c)]))
                    tree["show"] = "headings"
                    for i, r in enumerate(l_tree):
                        tree.heading(i, text=r)
                        tree.column(i, width=100)
                    df_hst = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_mc_invoice_hst'), con=engine.connect())
                    df_hst = df_hst[['code', 'code_name', 'year', 'month', 'material_code', 'construction_no', 'bat_no',
                                     'slip_no', 'day', 'weight', 'unit_price', 'sales_amount', 'tax_district',
                                     'registration_number', 'processor', 'registration_date']].copy()
                    df_hst = df_hst.sort_values(by=['material_code', 'year', 'month'], ascending=[True, True, True])
                    out_time = ""
                    if year != "" and month != "":
                        df_hst = df_hst[(df_hst['year'] == year) & (df_hst['month'] == month)].sort_values('material_code', ascending=True)
                        out_time += "_" + str(year) + str(month)
                    array = df_hst.values.tolist()
                    col_l = ["取引先", "取引先名", "年", "月", "材料コード", "工事番号", "バッチNo.", "伝票No", "年月日", "重量", "単価_円",
                             "売上金額_円", "税区", "登録番号", "処理者", "処理日"]
                    wb = openpyxl.Workbook()
                    ws = wb.create_sheet(index=0, title="export")
                    for i, c in enumerate(col_l):
                        ws.cell(row=1, column=1 + i).value = c
                    for y, row in enumerate(array):
                        for x, cell in enumerate(row):
                            ws.cell(row=2 + y, column=1 + x, value=array[y][x])
                    IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
                    Save_file1 = tkinter.filedialog.asksaveasfilename(initialfile="マツダ請求精査履歴_請求書" + str(out_time),
                                                                      initialdir=IDir, title="保存箇所選択",
                                                                      filetypes=[("Excelファイル", "*.xlsx")])
                    if len(Save_file1) == 0:
                        wb.close()
                        return
                    Save = Save_file1 + ".xlsx"
                    wb.save(Save)
                    wb.close()
                else:
                    l_tree = ["取引先", "取引先名称", "年", "月", "鋼種", "材料コード", "重量_kg", "売上金額", "価格調整金＠", "価格調整金額",
                              "鋼種名称", "処理者", "処理日"]
                    l_tree_c = 0
                    for r in l_tree:
                        l_tree_c += 1
                    tree["columns"] = (", ".join([f"{i}" for i in range(l_tree_c)]))
                    tree["show"] = "headings"
                    for i, r in enumerate(l_tree):
                        tree.heading(i, text=r)
                        tree.column(i, width=100)
                    df_hst = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_mc_adjustment_hst'),
                                             con=engine.connect())
                    df_hst = df_hst[['suppliers', 'suppliers_name', 'year', 'month', 'copper_species', 'material_code',
                                     'weight', 'sales_amount', 'price_adjustment_1', 'price_adjustment_2', 'copper_species_name',
                                     'processor', 'registration_date']].copy()
                    df_hst = df_hst.sort_values(by=['material_code', 'year', 'month'], ascending=[True, True, True])
                    out_time = ""
                    if year != "" and month != "":
                        df_hst = df_hst[(df_hst['year'] == year) & (df_hst['month'] == month)].sort_values('material_code', ascending=True)
                        out_time += "_" + str(year) + str(month)
                    array = df_hst.values.tolist()
                    col_l = ["取引先", "取引先名称", "年", "月", "鋼種", "材料コード", "重量_kg", "売上金額", "価格調整金＠", "価格調整金額",
                             "鋼種名称", "処理者", "処理日"]
                    wb = openpyxl.Workbook()
                    ws = wb.create_sheet(index=0, title="export")
                    for i, c in enumerate(col_l):
                        ws.cell(row=1, column=1 + i).value = c
                    for y, row in enumerate(array):
                        for x, cell in enumerate(row):
                            ws.cell(row=2 + y, column=1 + x, value=array[y][x])
                    IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
                    Save_file1 = tkinter.filedialog.asksaveasfilename(initialfile="マツダ請求精査履歴_調整金" + str(out_time),
                                                                      initialdir=IDir, title="保存箇所選択",
                                                                      filetypes=[("Excelファイル", "*.xlsx")])
                    if len(Save_file1) == 0:
                        wb.close()
                        return
                    Save = Save_file1 + ".xlsx"
                    wb.save(Save)
                    wb.close()
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        def click_close():
            sub_win_2.destroy()

        # 確認画面
        sub_win_2 = tkinter.Tk()
        sub_win_2.title("マツダ請求精査履歴_表示")
        sub_win_2.geometry("1350x700")
        sub_frm_2 = ttk.Frame(sub_win_2)
        sub_frm_2.place(x=0, y=0, width=1350, height=700)
        tree = ttk.Treeview(sub_win_2)
        tree.place(x=10, y=50, height=640, width=1330)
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
        lb_1 = ttk.Label(sub_frm_2, text="請求タイプ", font=("", 15))
        lb_1.place(x=10, y=10, width=120, height=30, anchor=tkinter.NW)
        ct = tkinter.StringVar()
        cb = ttk.Combobox(sub_frm_2, textvariable=ct, font=("", 15))
        i_l = ["請求書", "調整金"]
        cb['values'] = i_l
        cb.bind('<<ComboboxSelected>>')
        cb.place(x=140, y=10, width=100, height=30, anchor=tkinter.NW)
        lb_2 = ttk.Label(sub_frm_2, text="請求月", font=("", 15))
        lb_2.place(x=250, y=10, width=80, height=30, anchor=tkinter.NW)
        tb_2 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_2.place(x=340, y=10, width=150, height=30, anchor=tkinter.NW)
        lb_3 = ttk.Label(sub_frm_2, text="(YYYYMM)", font=("", 10))
        lb_3.place(x=500, y=10, width=100, height=30, anchor=tkinter.NW)
        sub_btn1 = ttk.Button(sub_frm_2, text="検索", width=100, command=btn1_click)
        sub_btn1.place(x=1170, y=10, width=60, height=30, anchor=tkinter.NW)
        sub_btn2 = ttk.Button(sub_frm_2, text="出力", width=100, command=btn2_click)
        sub_btn2.place(x=1250, y=10, width=60, height=30, anchor=tkinter.NW)
        sub_win_2.protocol("WM_DELETE_WINDOW", click_close)
        sub_win_2.resizable(False, False)
        sub_win_2.mainloop()
    except Exception as ex:
        from program import p_error_proc
        p_error_proc.open(ex)
