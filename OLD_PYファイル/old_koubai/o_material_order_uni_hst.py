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
                mes.delete(0, tk.END)
                mes.insert(0, "修正処理中です")
                col_l = ["code", "plant", "car_model", "parts_no", "order_recipient", "trading_company", "standard",
                         "plate_thickness", "width", "length", "sheet_weight", "parts_weight", "weight_division",
                         "request_year", "request_date_1", "production_1", "request_date_2", "production_2",
                         "request_date_3", "production_3", "request_date_4", "production_4", "request_date_5",
                         "production_5", "processor", "processing_date"]
                PGDB = psycopg2.connect(parameter)
                Cur = PGDB.cursor()
                item = tree.focus()
                values = tree.item(item, "values")
                no = values[0]
                table_name = "t_material_order.material_order_uni_hst"
                try:
                    for i, r in enumerate(tb_l):
                        if i == 24:
                            Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (str(getpass.getuser()), no,))
                        elif i == 25:
                            Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (datetime.datetime.now(), no,))
                        elif i == 10 or i == 11 or i == 15 or i == 17 or i == 19 or i == 21 or i == 23:
                            if r.get() != "":
                                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (float(r.get()), no,))
                            else:
                                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (None, no,))
                        elif i == 14 or i == 16 or i == 18 or i == 20 or i == 22:
                            if r.get() != "":
                                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (int(float(r.get())), no,))
                            else:
                                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (None, no,))
                        else:
                            Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (r.get(), no,))
                    PGDB.commit()
                    Cur.close()
                    PGDB.close()
                    plant = cb_1.get()
                    parts = tb_3.get()
                    mtrl = tb_4.get()
                    thic = tb_5.get()
                    wid = tb_6.get()
                    leng = tb_7.get()
                    year = tb_8.get()
                    comp = cb_10.get()
                    df_hst = pd.read_sql(sql=text('SELECT * FROM t_material_order.material_order_uni_hst'),
                                         con=engine.connect())
                    df_hst = df_hst.fillna("")
                    if plant != "":
                        df_hst = df_hst[(df_hst['plant'] == int(plant))]
                    if parts != "":
                        df_hst = df_hst[(df_hst['parts_no'].str.contains(parts))]
                    if mtrl != "":
                        df_hst = df_hst[(df_hst['standard'].str.contains(mtrl))]
                    if thic != "":
                        df_hst = df_hst[(df_hst['plate_thickness'] == thic)]
                    if wid != "":
                        df_hst = df_hst[(df_hst['width'] == wid)]
                    if leng != "":
                        df_hst = df_hst[(df_hst['length'] == leng)]
                    if year != "":
                        df_hst = df_hst[(df_hst['request_year'].str.contains(year))]
                    if comp != "":
                        df_hst = df_hst[(df_hst['trading_company'] == comp)]
                    df_hst = df_hst[
                        ["id", "code", "plant", "car_model", "parts_no", "order_recipient", "trading_company",
                         "standard", "plate_thickness", "width", "length", "sheet_weight", "parts_weight",
                         "weight_division", "request_year", "request_date_1", "production_1", "request_date_2",
                         "production_2", "request_date_3", "production_3", "request_date_4", "production_4",
                         "request_date_5", "production_5", "processor", "processing_date"]].copy()
                    df_hst = df_hst.sort_values('id', ascending=True)
                    tree.delete(*tree.get_children())
                    i = 0
                    for r in df_hst.itertuples(index=False):
                        tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                        if i & 1:
                            tree.tag_configure(i, background="#CCFFFF")
                        i = i + 1
                    if saved_selection:
                        tree.selection_add(saved_selection)
                        tree.focus(saved_selection)
                        tree.selection_set(saved_selection)
                    sub_win_3.destroy()
                    mes.delete(0, tk.END)
                    mes.insert(0, "修正完了です")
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
                mes.delete(0, tk.END)
                mes.insert(0, "検索処理中です")
                plant = cb_1.get()
                parts = tb_3.get()
                mtrl = tb_4.get()
                thic = tb_5.get()
                wid = tb_6.get()
                leng = tb_7.get()
                year = tb_8.get()
                comp = cb_10.get()
                df_hst = pd.read_sql(sql=text('SELECT * FROM t_material_order.material_order_uni_hst'), con=engine.connect())
                df_hst = df_hst.fillna("")
                if plant != "":
                    df_hst = df_hst[(df_hst['plant'] == int(plant))]
                if parts != "":
                    df_hst = df_hst[(df_hst['parts_no'].str.contains(parts))]
                if mtrl != "":
                    df_hst = df_hst[(df_hst['standard'].str.contains(mtrl))]
                if thic != "":
                    df_hst = df_hst[(df_hst['plate_thickness'] == thic)]
                if wid != "":
                    df_hst = df_hst[(df_hst['width'] == wid)]
                if leng != "":
                    df_hst = df_hst[(df_hst['length'] == leng)]
                if year != "":
                    df_hst = df_hst[(df_hst['request_year'].str.contains(year))]
                if comp != "":
                    df_hst = df_hst[(df_hst['trading_company'] == comp)]
                df_hst = df_hst[["id", "code", "plant", "car_model", "parts_no", "order_recipient", "trading_company",
                                 "standard", "plate_thickness", "width", "length", "sheet_weight", "parts_weight",
                                 "weight_division", "request_year", "request_date_1", "production_1", "request_date_2",
                                 "production_2", "request_date_3", "production_3", "request_date_4", "production_4",
                                 "request_date_5", "production_5", "processor", "processing_date"]].copy()
                df_hst = df_hst.sort_values('id', ascending=True)
                tree.delete(*tree.get_children())
                i = 0
                for r in df_hst.itertuples(index=False):
                    tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                    if i & 1:
                        tree.tag_configure(i, background="#CCFFFF")
                    i = i + 1
                mes.delete(0, tk.END)
                mes.insert(0, "検索完了です")
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # エクスポート
        def btn3_click():
            try:
                mes.delete(0, tk.END)
                mes.insert(0, "出力処理中です")
                wb = openpyxl.Workbook()
                IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
                Save_file1 = tkinter.filedialog.asksaveasfilename(initialfile="ユニプレス材料注文履歴", initialdir=IDir,
                                                                  title="保存箇所選択", filetypes=[("Excelファイル", "*.xlsx")])
                if len(Save_file1) == 0:
                    wb.close()
                    mes.delete(0, tk.END)
                    mes.insert(0, "出力を中断します")
                    return
                plant = cb_1.get()
                parts = tb_3.get()
                mtrl = tb_4.get()
                thic = tb_5.get()
                wid = tb_6.get()
                leng = tb_7.get()
                year = tb_8.get()
                comp = cb_10.get()
                df_hst = pd.read_sql(sql=text('SELECT * FROM t_material_order.material_order_uni_hst'),
                                     con=engine.connect())
                df_hst = df_hst.fillna("")
                if plant != "":
                    df_hst = df_hst[(df_hst['plant'] == int(plant))]
                if parts != "":
                    df_hst = df_hst[(df_hst['parts_no'].str.contains(parts))]
                if mtrl != "":
                    df_hst = df_hst[(df_hst['standard'].str.contains(mtrl))]
                if thic != "":
                    df_hst = df_hst[(df_hst['plate_thickness'] == thic)]
                if wid != "":
                    df_hst = df_hst[(df_hst['width'] == wid)]
                if leng != "":
                    df_hst = df_hst[(df_hst['length'] == leng)]
                if year != "":
                    df_hst = df_hst[(df_hst['request_year'].str.contains(year))]
                if comp != "":
                    df_hst = df_hst[(df_hst['trading_company'] == comp)]
                df_hst = df_hst[["id", "code", "plant", "car_model", "parts_no", "order_recipient", "trading_company",
                                 "standard", "plate_thickness", "width", "length", "sheet_weight", "parts_weight",
                                 "weight_division", "request_year", "request_date_1", "production_1", "request_date_2",
                                 "production_2", "request_date_3", "production_3", "request_date_4", "production_4",
                                 "request_date_5", "production_5", "processor", "processing_date"]].copy()
                df_hst = df_hst.sort_values('id', ascending=True).drop('id', axis=1)
                array = df_hst.values.tolist()
                col_l = ["コード", "工場", "車種", "部品番号", "受注先", "商社", "規格", "板厚", "巾", "長さ", "素重", "製重",
                         "重量区分", "要求年月", "要求日_1", "生産数_1", "要求日_2", "生産数_2", "要求日_3", "生産数_3",
                         "要求日_4", "生産数_4", "要求日_5", "生産数_5", "処理者", "処理日"]
                ws = wb.create_sheet(index=0, title="export")
                for i, c in enumerate(col_l):
                    ws.cell(row=1, column=1 + i).value = c
                for y, row in enumerate(array):
                    for x, cell in enumerate(row):
                        ws.cell(row=2 + y, column=1 + x, value=array[y][x])
                Save = Save_file1 + ".xlsx"
                wb.save(Save)
                wb.close()
                mes.delete(0, tk.END)
                mes.insert(0, "出力完了です")
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # 工場番号検索
        def btn4_click(ev):
            try:
                plant = str(cb_1.get())
                if plant == "":
                    lb_2.config(text="")
                    return
                if plant == "2":
                    lb_2.config(text="")
                    lb_2.config(text="浅原工場")
                elif plant == "6":
                    lb_2.config(text="")
                    lb_2.config(text="サンテック")
                elif plant == "7":
                    lb_2.config(text="")
                    lb_2.config(text="防府工場")
                elif plant == "8":
                    lb_2.config(text="")
                    lb_2.config(text="井口鉄工所")
                elif plant == "9":
                    lb_2.config(text="")
                    lb_2.config(text="カヤ工業")
                else:
                    mes.delete(0, tk.END)
                    mes.insert(0, "番号で該当する工場がありません")
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # 商社名取得
        def btn5_click(ev):
            try:
                if cb_10.get() == "":
                    return
                ans = str(cb_10.get())
                df = pandas.read_sql(sql=text('SELECT * FROM m_code.material_information'), con=engine.connect())
                df = df[(df['trading_company_code'] == ans)]
                for r in df.itertuples():
                    lb_11.config(text="")
                    lb_11.config(text=str(r.trading_company_name))
                    break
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
                # 修正入力画面
                global tb_l
                tb_l = []
                lb_l_1 = ["コード", "工場", "車種", "部品番号", "受注先", "商社", "規格", "板厚", "巾", "長さ", "素重",
                          "製重", "重量区分",
                          "要求年月", "要求日_1", "生産数_1", "要求日_2"]
                lb_l_2 = ["生産数_2", "要求日_3", "生産数_3", "要求日_4", "生産数_4", "要求日_5", "生産数_5", "処理者",
                          "処理日"]
                global sub_win_3
                sub_win_3 = tkinter.Tk()
                sub_win_3.title("ユニプレス材料注文履歴_編集")
                sub_win_3.geometry("1350x700")
                sub_frm_3 = ttk.Frame(sub_win_3)
                sub_frm_3.place(x=0, y=0, width=1350, height=700)
                y = 0
                for i1 in lb_l_1:
                    lb = ttk.Label(sub_frm_3, text=i1, font=("", 15))
                    lb.place(x=10, y=10 + y, width=150, height=30, anchor=tkinter.NW)
                    tb = ttk.Entry(sub_frm_3, font=("", 15))
                    tb.place(x=160, y=10 + y, width=200, height=30, anchor=tkinter.NW)
                    tb_l.append(tb)
                    y += 40
                y = 0
                for i2 in lb_l_2:
                    lb = ttk.Label(sub_frm_3, text=i2, font=("", 15))
                    lb.place(x=400, y=10 + y, width=150, height=30, anchor=tkinter.NW)
                    tb = ttk.Entry(sub_frm_3, font=("", 15))
                    tb.place(x=560, y=10 + y, width=200, height=30, anchor=tkinter.NW)
                    tb_l.append(tb)
                    y += 40
                sub_btn1 = ttk.Button(sub_frm_3, text="修正", width=100, command=btn1_click)
                sub_btn1.place(x=1200, y=650, width=80, height=30, anchor=tkinter.NW)
                sub_win_3.columnconfigure(0, weight=1)
                sub_win_3.rowconfigure(0, weight=1)
                sub_frm_3.columnconfigure(1, weight=1)
                sub_win_3.resizable(False, False)
                # 値をテキストボックスにセット
                for i, r in enumerate(tb_l):
                    r.delete(0, tk.END)
                    r.insert(0, values[i])
                global saved_selection
                saved_selection = tree.selection()
                sub_win_3.mainloop()
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        def click_close():
            sub_win_2.destroy()

        # 確認画面
        sub_win_2 = tkinter.Tk()
        sub_win_2.title("ユニプレス材料注文履歴_表示")
        sub_win_2.geometry("1350x700")
        sub_frm_2 = ttk.Frame(sub_win_2)
        sub_frm_2.place(x=0, y=0, width=1350, height=700)
        l_tree = ["ID", "コード", "工場", "車種", "部品番号", "受注先", "商社", "規格", "板厚", "巾", "長さ", "素重", "製重",
                  "重量区分", "要求年月", "要求日_1", "生産数_1", "要求日_2", "生産数_2", "要求日_3", "生産数_3", "要求日_4",
                  "生産数_4", "要求日_5", "生産数_5", "処理者", "処理日"]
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
        tree.place(x=10, y=100, height=550, width=1330)
        scroll = tkinter.Scrollbar(tree, orient=tkinter.VERTICAL, command=tree.yview)
        scroll.pack(side=tkinter.RIGHT, fill="y")
        tree["yscrollcommand"] = scroll.set
        scroll2 = tkinter.Scrollbar(tree, orient=tkinter.HORIZONTAL, command=tree.xview)
        scroll2.pack(side=tkinter.BOTTOM, fill="x")
        tree["xscrollcommand"] = scroll2.set
        # ツリーでアイテムが選択されたときにon_select関数を呼び出すように設定
        #tree.bind("<<TreeviewSelect>>", on_select)
        tree.bind("<Double-1>", on_select)
        sub_win_2.columnconfigure(0, weight=1)
        sub_win_2.rowconfigure(0, weight=1)
        sub_frm_2.columnconfigure(1, weight=1)
        pgdb = psycopg2.connect(parameter)
        cur = pgdb.cursor()
        lb_1 = ttk.Label(sub_frm_2, text="工場コード", font=("", 15))
        lb_1.place(x=10, y=10, width=100, height=30, anchor=tkinter.NW)
        ct_1 = tkinter.StringVar()
        cb_1 = ttk.Combobox(sub_frm_2, textvariable=ct_1, font=("", 15))
        cur.execute("select plant from t_material_order.material_order_uni_hst")
        cb_1['values'] = sorted(list(set(cur)))
        cb_1.bind('<<ComboboxSelected>>', btn4_click)
        cb_1.place(x=120, y=10, width=50, height=30, anchor=tkinter.NW)
        cur.close()
        pgdb.close()
        lb_2 = ttk.Label(sub_frm_2, text="", font=("", 15))
        lb_2.place(x=180, y=10, width=120, height=30, anchor=tkinter.NW)
        lb_3 = ttk.Label(sub_frm_2, text="部品番号", font=("", 15))
        lb_3.place(x=320, y=10, width=80, height=30, anchor=tkinter.NW)
        tb_3 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_3.place(x=410, y=10, width=140, height=30, anchor=tkinter.NW)
        lb_4 = ttk.Label(sub_frm_2, text="材質", font=("", 15))
        lb_4.place(x=570, y=10, width=50, height=30, anchor=tkinter.NW)
        tb_4 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_4.place(x=620, y=10, width=200, height=30, anchor=tkinter.NW)
        lb_5 = ttk.Label(sub_frm_2, text="板厚", font=("", 15))
        lb_5.place(x=840, y=10, width=50, height=30, anchor=tkinter.NW)
        tb_5 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_5.place(x=900, y=10, width=50, height=30, anchor=tkinter.NW)
        lb_6 = ttk.Label(sub_frm_2, text="巾", font=("", 15))
        lb_6.place(x=970, y=10, width=30, height=30, anchor=tkinter.NW)
        tb_6 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_6.place(x=1000, y=10, width=50, height=30, anchor=tkinter.NW)
        lb_7 = ttk.Label(sub_frm_2, text="長さ", font=("", 15))
        lb_7.place(x=1070, y=10, width=40, height=30, anchor=tkinter.NW)
        tb_7 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_7.place(x=1120, y=10, width=50, height=30, anchor=tkinter.NW)
        lb_8 = ttk.Label(sub_frm_2, text="要求年月", font=("", 15))
        lb_8.place(x=10, y=50, width=100, height=30, anchor=tkinter.NW)
        tb_8 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_8.place(x=120, y=50, width=100, height=30, anchor=tkinter.NW)
        lb_9 = ttk.Label(sub_frm_2, text="(YYYYMM)", font=("", 10))
        lb_9.place(x=230, y=50, width=100, height=30, anchor=tkinter.NW)
        lb_10 = ttk.Label(sub_frm_2, text="商社", font=("", 15))
        lb_10.place(x=350, y=50, width=50, height=30, anchor=tkinter.NW)
        pgdb = psycopg2.connect(parameter)
        cur = pgdb.cursor()
        ct_10 = tkinter.StringVar()
        cb_10 = ttk.Combobox(sub_frm_2, textvariable=ct_10, font=("", 15))
        cur.execute("select trading_company from t_material_order.material_order_uni_hst")
        txt_l = list(set(cur))
        cb_10['values'] = txt_l
        cb_10.bind('<<ComboboxSelected>>', btn5_click)
        cb_10.place(x=410, y=50, width=80, height=30, anchor=tkinter.NW)
        cur.close()
        pgdb.close()
        lb_11 = ttk.Label(sub_frm_2, text="", font=("", 15))
        lb_11.place(x=500, y=50, width=200, height=30, anchor=tkinter.NW)
        sub_btn2 = ttk.Button(sub_frm_2, text="検索", width=100, command=btn2_click)
        sub_btn2.place(x=1200, y=10, width=60, height=30, anchor=tkinter.NW)
        sub_btn3 = ttk.Button(sub_frm_2, text="出力", width=100, command=btn3_click)
        sub_btn3.place(x=1270, y=10, width=60, height=30, anchor=tkinter.NW)
        mes = ttk.Entry(sub_frm_2, font=("", 15))
        mes.place(x=20, y=650, width=1300, height=30, anchor=tkinter.NW)
        sub_win_2.protocol("WM_DELETE_WINDOW", click_close)
        sub_win_2.resizable(False, False)
        sub_win_2.mainloop()
    except Exception as ex:
        from program import p_error_proc
        p_error_proc.open(ex)
