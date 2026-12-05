import os
import sys
import re
import io
import csv
import datetime
import time
import locale
import calendar
import tkinter
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
from tkinter import font
import tkinter.filedialog
import tkinter.simpledialog as simpledialog
import getpass
import socket

import psycopg2
from psycopg2 import extras
import pandas
import pandas as pd
import numpy
import openpyxl
import xlwings
from sqlalchemy import create_engine, text
from sqlalchemy.pool import NullPool
from sqlalchemy.orm.session import sessionmaker

from program import p_db_conn, p_mail_send_proc


def open():
    # DB接続
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y, engine_kp01_a = p_db_conn.open()

    # 注文前確認
    def btn1_click():
        df_o = pandas.read_sql(sql=text('SELECT * FROM t_try_material.material_order'), con=engine.connect())
        if df_o.empty:  # 新規処理

            # 追加
            def btn5_click():
                try:
                    if cb.get() == "":
                        messagebox.showinfo("エラー", "外注コードが選択されていません")
                        return
                    t_l = []
                    for i, r in enumerate(tb_l):
                        if i == 27 or i == 28:
                            if r.get() != "":
                                t_l.append(float(0))
                            else:
                                t_l.append(r.get())
                        else:
                            t_l.append(r.get())
                    toc = cb.get()
                    df_toc = pandas.read_sql(sql=text('SELECT * FROM m_code.try_outsourcing_code'), con=engine.connect())
                    df_toc = df_toc[(df_toc['suppliers_name'] == str(toc))]
                    for r in df_toc.itertuples():
                        t_l.append(str(r.try_delivery_destination_code))
                        break
                    t_l.append(getpass.getuser())
                    col_l = ["no", "name", "application_date", "workflow_name", "progress", "part_no", "manager",
                             "car_model", "construction_number", "purpose", "material_type", "material",
                             "plate_thickness", "width", "length", "deadline", "reason", "quantity", "unit",
                             "reference_number", "product_weight", "pitch", "destination", "billing_address",
                             "tri_material_administration_table", "special_matters", "order_details", "kg_price",
                             "sheet_weight", "import_cd", "process_user"]
                    table_name = "t_try_material.material_order"
                    sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
                    PGDB = psycopg2.connect(parameter)
                    Cur = PGDB.cursor()
                    Cur.execute(sql, t_l)
                    PGDB.commit()
                    Cur.close()
                    PGDB.close()
                    df_o = pandas.read_sql(sql=text('SELECT * FROM t_try_material.material_order'), con=engine.connect())
                    df_o = df_o.fillna("").sort_values(by=['no', 'deadline'], ascending=[True, True])
                    tree.delete(*tree.get_children())
                    i = 0
                    for r in df_o.itertuples(index=False):
                        tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                        if i & 1:
                            tree.tag_configure(i, background="#CCFFFF")
                        i += 1
                except Exception as ex:
                    from program import p_error_proc
                    p_error_proc.open(ex)

            # インポート
            def btn6_click():
                try:
                    IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
                    open_file = tkinter.filedialog.askopenfilename(initialfile="", initialdir=IDir, title="ファイル選択",
                                                                   filetypes=[("XLSXファイル", "*.xlsx")])
                    if len(open_file) == 0:
                        return
                    login_name = getpass.getuser()
                    try:
                        df = pandas.read_excel(open_file, sheet_name='inport', header=0, engine='openpyxl',
                                               dtype={0: str, 1: str, 2: str, 3: str, 4: str,
                                                      5: str, 6: str, 7: str, 8: str, 9: str,
                                                      10: str, 11: str, 12: float, 13: int, 14: int,
                                                      15: str, 16: str, 17: float, 18: str, 19: int,
                                                      20: float, 21: int, 22: str, 23: str, 24: str,
                                                      25: str, 26: str, 27: float, 28:float, 29:str}, ).fillna("")
                    except Exception as ex:
                        messagebox.showinfo("エラー", "インポート中にエラーが発生しました。\n取込に選択したデータを確認してください。\n(" + str(ex) + ")")
                        return
                    if df.empty == True:
                        messagebox.showinfo("終了", "インポートしたデータに内容が記入されていません")
                        return
                    df = df.rename(columns={'申請No': 'no', '申請者': 'name', '申請日': 'application_date',
                                            '申請名称': 'workflow_name', '進行状況': 'progress', '部品番号': 'part_no',
                                            '担当者': 'manager', '車種': 'car_model', '工事番号': 'construction_number',
                                            '目的': 'purpose', '材料種類': 'material_type', '材質': 'material',
                                            '板厚': 'plate_thickness', '幅': 'width', '長さ': 'length', '納期': 'deadline',
                                            '理由': 'reason', '数量': 'quantity',
                                            '単位': 'unit', '参考台数': 'reference_number', '製品重量': 'product_weight',
                                            'ピッチ': 'pitch', '搬入先': 'destination', '請求先': 'billing_address',
                                            'トライ材管理表': 'tri_material_administration_table',
                                            '特殊事項': 'special_matters', '注文番号': 'order_details',
                                            'kg単価': 'kg_price', '払出重量': 'sheet_weight', '外注コード': 'import_cd'})
                    for r in df.itertuples():
                        if r.import_cd == "":
                            messagebox.showinfo("処理中断","外注コードが入力されていないものがあります。\n外注コードを入力してください。")
                            return
                        if r.kg_price == "":
                            messagebox.showinfo("処理中断", "kg単価が入力されていないものがあります。\nkg単価を入力してください。")
                            return
                        if r.sheet_weight == "":
                            messagebox.showinfo("処理中断", "払出重量が入力されていないものがあります。\n払出重量を入力してください。")
                            return
                    df_o = pandas.read_sql(sql=text('SELECT * FROM t_try_material.material_order'), con=engine.connect())
                    PGDB = psycopg2.connect(parameter)
                    Cur = PGDB.cursor()
                    if not df_o.empty:
                        ans = messagebox.askyesno("確認", "現在登録されている情報を削除しますか？")
                        if ans is True:
                            Cur.execute("delete from t_try_material.material_order;")
                    df["no"] = "TM-9999-9999-999"
                    df["application_date"] = datetime.datetime.now()
                    df["workflow_name"] = "トライアル材料手配依頼_手動インポート"
                    df["progress"] = "手動"
                    col = ["no", "name", "application_date", "workflow_name", "progress", "part_no", "manager", "car_model",
                           "construction_number", "purpose", "material_type", "material", "plate_thickness", "width",
                           "length", "deadline", "reason", "quantity", "unit", "reference_number", "product_weight", "pitch",
                           "destination", "billing_address", "tri_material_administration_table", "special_matters",
                           "order_details", "kg_price", "sheet_weight", "import_cd"]
                    for row in df.itertuples():
                        Cur.execute('insert into t_try_material.material_order ("order_details") values (%s)', (row.order_details,))
                        for r in col:
                            column_name = r
                            value = getattr(row, column_name)
                            if column_name == "deadline":
                                value = value[:-3]
                            Cur.execute(f'update t_try_material.material_order set {r} = %s where order_details = %s;', (value, row.order_details,))
                            Cur.execute(f'update t_try_material.material_order set process_user = %s where order_details = %s;', ("manual:" + str(login_name), row.order_details,))
                    PGDB.commit()
                    Cur.close()
                    PGDB.close()
                    df_o = pandas.read_sql(sql=text('SELECT * FROM t_try_material.material_order'), con=engine.connect())
                    df_o = df_o.fillna("").sort_values(by=['no', 'deadline'], ascending=[True, True])
                    tree.delete(*tree.get_children())
                    i = 0
                    for r in df_o.itertuples(index=False):
                        tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                        if i & 1:
                            tree.tag_configure(i, background="#CCFFFF")
                        i = i + 1
                    ans = messagebox.askyesno("確認", "インポート元のデータの内容を削除しますか？")
                    if ans is True:
                        wb = openpyxl.load_workbook(open_file, read_only=False)
                        ws = wb['inport']
                        for row in ws.iter_rows(min_row=2, max_row=999):
                            for cell in row:
                                cell.value = None
                        wb.save(open_file)
                        wb.close()
                except Exception as ex:
                    from program import p_error_proc
                    p_error_proc.open(ex)

            # ファイルオープン
            def btn7_click():
                try:
                    file_path = os.getcwd() + r'\program\form\try_order_form.xlsx'
                    wb = openpyxl.load_workbook(file_path, read_only=False)  # , keep_vba=True
                    copy_file_path = tkinter.filedialog.asksaveasfilename(initialfile="トライ材発注",
                                                                          defaultextension=".xlsx",
                                                                          filetypes=[("XLSX files", "*.xlsx")])
                    wb.save(copy_file_path)
                    wb.close()
                except Exception as ex:
                    from program import p_error_proc
                    p_error_proc.open(ex)

            def click_close():
                sub_win_2.destroy()
                sub_win_3.destroy()

            # 確認画面
            sub_win_2 = tkinter.Tk()
            sub_win_2.title("トライ材注文手動追加_表示")
            sub_win_2.geometry("1350x700")
            sub_frm_2 = ttk.Frame(sub_win_2)
            sub_frm_2.place(x=0, y=0, width=1350, height=700)
            l_tree = ["申請No", "申請者", "申請者No（社員番号）", "申請日", "申請名称", "進行状況", "部品番号", "担当者", "車種",
                      "工事番号", "目的", "材料種類", "材質", "板厚", "幅", "長さ", "納期", "理由", "数量", "単位", "参考台数",
                      "製品重量", "ピッチ", "搬入先", "請求先", "トライ材管理表", "特殊事項", "確定納期",
                      "注文番号", "搬入CD", "通箱", "MS備考", "kg単価", "MS納品日", "払出重量", "納品日", "ミル",
                      "材料コード", "受注No", "加工区", "備考", "注文日", "金額", "コイルNo", "材料単価", "処理者"]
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
            tree.place(x=10, y=10, height=640, width=1330,)
            scroll = tkinter.Scrollbar(tree, orient=tkinter.VERTICAL, command=tree.yview)
            scroll.pack(side=tkinter.RIGHT, fill="y")
            tree["yscrollcommand"] = scroll.set
            scroll2 = tkinter.Scrollbar(tree, orient=tkinter.HORIZONTAL, command=tree.xview)
            scroll2.pack(side=tkinter.BOTTOM, fill="x")
            tree["xscrollcommand"] = scroll2.set
            sub_frm_2.columnconfigure(0, weight=1)
            sub_frm_2.rowconfigure(0, weight=1)
            sub_frm_2.columnconfigure(1, weight=1)
            # 修正入力画面
            tb_l = []
            lb_l_1 = ["申請No", "申請者", "申請日", "申請名称", "進行状況", "部品番号", "担当者", "車種", "工事番号",
                      "目的", "材料種類", "材質", "板厚", "幅", "長さ", "納期", "理由"]
            lb_l_2 = ["数量", "単位", "参考台数", "製品重量", "ピッチ", "搬入先", "請求先", "トライ材管理表", "特殊事項", "注文番号",
                      "kg単価", "払出重量"]
            sub_win_3 = tkinter.Tk()
            sub_win_3.title("トライ材注文手動追加_入力")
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
                if i1 == "申請No":
                    tb_1.delete(0, tk.END)
                    tb_1.insert(0, "TM-9999-9999-999")
                if i1 == "申請日":
                    tb_1.delete(0, tk.END)
                    tb_1.insert(0, datetime.datetime.now())
                if i1 == "申請名称":
                    tb_1.delete(0, tk.END)
                    tb_1.insert(0, "トライ材発注_手動")
                if i1 == "進行状況":
                    tb_1.delete(0, tk.END)
                    tb_1.insert(0, "手動")
                if i1 == "板厚":
                    tb_1.delete(0, tk.END)
                    tb_1.insert(0, str(0))
                if i1 == "幅":
                    tb_1.delete(0, tk.END)
                    tb_1.insert(0, str(0))
                if i1 == "長さ":
                    tb_1.delete(0, tk.END)
                    tb_1.insert(0, str(0))
                if i1 == "納期":
                    tb_1.delete(0, tk.END)
                    tb_1.insert(0, datetime.date.today())
                y += 40
            y = 0
            for i2 in lb_l_2:
                lb_2 = ttk.Label(sub_frm_3, text=i2, font=("", 15))
                lb_2.place(x=400, y=10 + y, width=150, height=30, anchor=tkinter.NW)
                tb_2 = ttk.Entry(sub_frm_3, font=("", 15))
                tb_2.place(x=560, y=10 + y, width=200, height=30, anchor=tkinter.NW)
                tb_l.append(tb_2)
                if i2 == "数量":
                    tb_2.delete(0, tk.END)
                    tb_2.insert(0, str(0))
                if i2 == "参考台数":
                    tb_2.delete(0, tk.END)
                    tb_2.insert(0, str(0))
                if i2 == "製品重量":
                    tb_2.delete(0, tk.END)
                    tb_2.insert(0, str(0))
                if i2 == "ピッチ":
                    tb_2.delete(0, tk.END)
                    tb_2.insert(0, str(0))
                if i2 == "kg単価":
                    tb_2.delete(0, tk.END)
                    tb_2.insert(0, str(0))
                if i2 == "払出重量":
                    tb_2.delete(0, tk.END)
                    tb_2.insert(0, str(0))
                y += 40
            lb_toc = ttk.Label(sub_frm_3, text="外注コード", font=("", 15))
            lb_toc.place(x=400, y=490, width=150, height=30, anchor=tkinter.NW)
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            ct = tkinter.StringVar()
            cb = ttk.Combobox(sub_frm_3, textvariable=ct, font=("", 15))
            Cur.execute("select suppliers_name from m_code.try_outsourcing_code where display = 1 order by suppliers_name asc")
            i_l = []
            for item in list(set(Cur)):
                item_mod = item[0].replace("{", "").replace("}", "")
                i_l.append(item_mod)
            cb['values'] = sorted(i_l)
            cb.bind('<<ComboboxSelected>>')
            cb.place(x=560, y=490, width=200, height=30, anchor=tkinter.NW)
            Cur.close()
            PGDB.close()
            sub_btn5 = ttk.Button(sub_frm_3, text="追加", width=100, command=btn5_click)
            sub_btn5.place(x=1200, y=600, width=80, height=30, anchor=tkinter.NW)
            sub_btn6 = ttk.Button(sub_frm_3, text="インポート", width=100, command=btn6_click)
            sub_btn6.place(x=1250, y=650, width=80, height=30, anchor=tkinter.NW)
            sub_btn7 = ttk.Button(sub_frm_3, text="インポート用ファイル", width=100, command=btn7_click)
            sub_btn7.place(x=1120, y=650, width=100, height=30, anchor=tkinter.NW)
            sub_frm_3.columnconfigure(0, weight=1)
            sub_frm_3.rowconfigure(0, weight=1)
            sub_frm_3.columnconfigure(1, weight=1)
            sub_win_2.protocol("WM_DELETE_WINDOW", click_close)
            sub_win_3.protocol("WM_DELETE_WINDOW", click_close)
            sub_frm_2.mainloop()
            sub_frm_3.mainloop()

        else:  # 編集処理
            
            # Ok
            def btn5_click():
                sub_win_3.destroy()
                sub_win_2.destroy()

            # NG
            def btn6_click():
                try:
                    PGDB = psycopg2.connect(parameter)
                    Cur = PGDB.cursor()
                    Cur.execute("delete from t_try_material.material_order;")
                    PGDB.commit()
                    Cur.close()
                    PGDB.close()
                    sub_win_3.destroy()
                    sub_win_2.destroy()
                except Exception as ex:
                    from program import p_error_proc
                    p_error_proc.open(ex)

            # 修正
            def btn7_click():
                try:
                    col_l = ["no", "name", "application_date", "workflow_name", "progress", "part_no", "manager",
                             "car_model", "construction_number", "purpose", "material_type", "material",
                             "plate_thickness", "width", "length", "deadline", "reason", "quantity", "unit",
                             "reference_number", "product_weight", "pitch", "destination", "billing_address",
                             "tri_material_administration_table", "special_matters", "order_details", "kg_price",
                             "sheet_weight"]
                    PGDB = psycopg2.connect(parameter)
                    Cur = PGDB.cursor()
                    item = tree.focus()
                    values = tree.item(item, "values")
                    no = values[0]
                    t_name = 'm_code.try_outsourcing_code'
                    toc = cb.get()
                    df_toc = pandas.read_sql(sql=text(f'SELECT * FROM {t_name}'), con=engine.connect())
                    df_toc = df_toc[(df_toc['suppliers_name'] == str(toc))]
                    for r in df_toc.itertuples():
                        df_toc = str(r.try_delivery_destination_code)
                        break
                    t_name = 't_try_material.material_order'
                    try:
                        for i, r in enumerate(tb_l):
                            if i == 27 or i == 28:
                                if r.get() != "":
                                    Cur.execute(f'update {t_name} set {col_l[i]} = %s where id = %s;',
                                                (float(r.get()), no,))
                                else:
                                    Cur.execute(f'update {t_name} set {col_l[i]} = %s where id = %s;',
                                                (float(0), no,))
                            else:
                                Cur.execute(f'update {t_name} set {col_l[i]} = %s where id = %s;',
                                            (r.get(), no,))
                        Cur.execute(f'update {t_name} set import_cd = %s where id = %s;', (df_toc, no,))
                        PGDB.commit()
                        df_o = pandas.read_sql(sql=text(f'SELECT * FROM {t_name}'), con=engine.connect())
                        df_o = df_o.fillna("").sort_values(by=['no', 'deadline'], ascending=[True, True])
                        tree.delete(*tree.get_children())
                        i = 0
                        for r in df_o.itertuples(index=False):
                            tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                            if i & 1:
                                tree.tag_configure(i, background="#CCFFFF")
                            i += 1
                        Cur.close()
                        PGDB.close()
                        for i, r in enumerate(tb_l):
                            r.delete(0, tk.END)
                        cb.delete(0, tk.END)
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

            # 削除
            def btn8_click():
                try:
                    item = tree.focus()
                    if item == "":
                        return
                    values = tree.item(item, "values")
                    values = list(values)
                    Answer1 = messagebox.askyesno("確認", "選択されている番号を削除しますが、よろしいですか？")
                    if Answer1 is False:
                        return
                    PGDB = psycopg2.connect(parameter)
                    Cur = PGDB.cursor()
                    Cur.execute("delete from t_try_material.material_order where id = %s;", (values[0],))
                    PGDB.commit()
                    Cur.close()
                    PGDB.close()
                    df_o = pandas.read_sql(sql=text('SELECT * FROM t_try_material.material_order'), con=engine.connect())
                    df_o = df_o.fillna("").sort_values(by=['no', 'deadline'], ascending=[True, True])
                    tree.delete(*tree.get_children())
                    i = 0
                    for r in df_o.itertuples(index=False):
                        tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                        if i & 1:
                            tree.tag_configure(i, background="#CCFFFF")
                        i = i + 1
                except Exception as ex:
                    from program import p_error_proc
                    p_error_proc.open(ex)

            # 情報転記
            def on_select(ev):
                try:
                    """Treeviewでアイテムが選択された時のコールバック"""
                    item = tree.focus()
                    if item == "":
                        return
                    values = tree.item(item, "values")
                    values = list(values)
                    del values[0]
                    if str(values[29]) != "":
                        df_toc = pandas.read_sql(sql=text('SELECT * FROM m_code.try_outsourcing_code'), con=engine.connect())
                        df_toc = df_toc[(df_toc['try_delivery_destination_code'] == str(values[29]))]
                        for r in df_toc.itertuples():
                            df_toc = str(r.suppliers_name)
                            break
                        cb.delete(0, tk.END)
                        cb.insert(0, str(df_toc))
                    else:
                        cb.delete(0, tk.END)
                    val = []
                    for i, r in enumerate(values):
                        if i == 2 or i == 27 or i == 29 or i == 30 or i == 31 or i == 33:
                            continue
                        if i == 35:
                            break
                        val.append(r)
                    # 値をテキストボックスにセット
                    for i, r in enumerate(tb_l):
                        r.delete(0, tk.END)
                        r.insert(0, val[i])
                    global saved_selection
                    saved_selection = tree.selection()
                except Exception as ex:
                    from program import p_error_proc
                    p_error_proc.open(ex)

            # 確認画面
            sub_win_2 = tkinter.Tk()
            sub_win_2.title("ワークフロー抽出情報確認_1")
            sub_win_2.geometry("1350x700")
            sub_frm_2 = ttk.Frame(sub_win_2)
            sub_frm_2.place(x=0, y=0, width=1350, height=700)
            l_tree = ["ID", "申請No", "申請者", "申請者No（社員番号）", "申請日", "申請名称", "進行状況", "部品番号", "担当者",
                      "車種", "工事番号", "目的", "材料種類", "材質", "板厚", "幅", "長さ", "納期", "理由", "数量", "単位",
                      "参考台数", "製品重量", "ピッチ", "搬入先", "請求先", "トライ材管理表", "特殊事項", "確定納期",
                      "注文番号", "搬入CD", "通箱", "MS備考", "kg単価", "MS納品日", "払出重量", "納品日", "ミル",
                      "材料コード", "受注No", "加工区", "備考", "注文日", "金額", "コイルNo", "材料単価", "処理者"]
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
            tree.place(x=10, y=10, height=640, width=1330, )
            scroll = tkinter.Scrollbar(tree, orient=tkinter.VERTICAL, command=tree.yview)
            scroll.pack(side=tkinter.RIGHT, fill="y")
            tree["yscrollcommand"] = scroll.set
            scroll2 = tkinter.Scrollbar(tree, orient=tkinter.HORIZONTAL, command=tree.xview)
            scroll2.pack(side=tkinter.BOTTOM, fill="x")
            tree["xscrollcommand"] = scroll2.set
            # ツリーでアイテムが選択されたときにon_select関数を呼び出すように設定
            tree.bind("<<TreeviewSelect>>", on_select)
            df_o = pandas.read_sql(sql=text('SELECT * FROM t_try_material.material_order'), con=engine.connect())
            df_o = df_o.fillna("").sort_values(by=['no', 'deadline'], ascending=[True, True])
            tree.delete(*tree.get_children())
            i = 0
            for r in df_o.itertuples(index=False):
                tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                if i & 1:
                    tree.tag_configure(i, background="#CCFFFF")
                i = i + 1
            sub_btn6 = ttk.Button(sub_frm_2, text="削除", width=100, command=btn8_click)
            sub_btn6.place(x=130, y=650, width=80, height=30, anchor=tkinter.NW)
            sub_btn3 = ttk.Button(sub_frm_2, text="OK", width=100, command=btn5_click)
            sub_btn3.place(x=1100, y=650, width=80, height=30, anchor=tkinter.NW)
            sub_btn4 = ttk.Button(sub_frm_2, text="NG", width=100, command=btn6_click)
            sub_btn4.place(x=1200, y=650, width=80, height=30, anchor=tkinter.NW)
            sub_frm_2.columnconfigure(0, weight=1)
            sub_frm_2.rowconfigure(0, weight=1)
            sub_frm_2.columnconfigure(1, weight=1)
            # バツボタンを無効にする
            sub_win_2.protocol('WM_DELETE_WINDOW', lambda: None)
            # 最大化ボタンを無効にする
            sub_win_2.resizable(False, False)
            # 修正入力画面
            tb_l = []
            lb_l_1 = ["申請No", "申請者", "申請日", "申請名称", "進行状況", "部品番号", "担当者", "車種", "工事番号",
                      "目的", "材料種類", "材質", "板厚", "幅", "長さ", "納期", "理由"]
            lb_l_2 = ["数量", "単位", "参考台数", "製品重量", "ピッチ", "搬入先", "請求先", "トライ材管理表", "特殊事項", "注文番号",
                      "kg単価", "払出重量"]
            sub_win_3 = tkinter.Tk()
            sub_win_3.title("ワークフロー抽出情報確認_2")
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
            lb_toc = ttk.Label(sub_frm_3, text="外注コード", font=("", 15))
            lb_toc.place(x=400, y=490, width=150, height=30, anchor=tkinter.NW)
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            ct = tkinter.StringVar()
            cb = ttk.Combobox(sub_frm_3, textvariable=ct, font=("", 15))
            Cur.execute("select suppliers_name from m_code.try_outsourcing_code where display = 1 order by suppliers_name asc")
            cb['values'] = list(set(Cur))
            cb.bind('<<ComboboxSelected>>')
            cb.place(x=560, y=490, width=200, height=30, anchor=tkinter.NW)
            Cur.close()
            PGDB.close()
            sub_btn5 = ttk.Button(sub_frm_3, text="修正", width=100, command=btn7_click)
            sub_btn5.place(x=1200, y=650, width=80, height=30, anchor=tkinter.NW)
            sub_frm_3.columnconfigure(0, weight=1)
            sub_frm_3.rowconfigure(0, weight=1)
            sub_frm_3.columnconfigure(1, weight=1)
            # バツボタンを無効にする
            sub_win_3.protocol('WM_DELETE_WINDOW', lambda: None)
            # 最大化ボタンを無効にする
            sub_win_3.resizable(False, False)
            sub_frm_2.mainloop()
            sub_frm_3.mainloop()

    # 注文登録
    def btn2_click():
        try:
            login_name = getpass.getuser()
            df_o = pandas.read_sql(sql=text('SELECT * FROM t_try_material.material_order'), con=engine.connect())
            if df_o.empty:
                messagebox.showinfo("エラー", "発注前のデータがありません。\n処理を中断します。")
                return
            ans = messagebox.askyesno("確認", "この処理を実行すると発注処理、ワークフロー承認はされず\n発注情報の登録のみされますが、処理を続けますか？")
            if ans is False:
                return
            col_l = ["no", "name", "name_no", "application_date", "workflow_name", "progress", "part_no", "manager",
                     "car_model", "construction_number", "purpose", "material_type", "material", "plate_thickness",
                     "width", "length", "deadline", "reason", "quantity", "unit", "reference_number", "product_weight",
                     "pitch", "destination", "billing_address", "tri_material_administration_table", "special_matters",
                     "fixed_delivery_date", "order_details", "import_cd", "returnable_box", "ms_remarks", "kg_price",
                     "ms_delivery_date", "sheet_weight", "delivery_date", "mill", "material_code", "order_received_no",
                     "processing_zone", "remarks", "order_date", "amount_of_money", "coil_no", "material_unit_price",
                     "process_user", "processing_date"]
            table_name_1 = "t_try_material.material_order_hst"
            table_name_2 = "t_try_material.material_order"
            sql_1 = f'INSERT INTO {table_name_1} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
            sql_2 = f'delete from {table_name_2} where id = %s;'
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            dt = datetime.datetime.now()
            for i, r in enumerate(df_o.itertuples()):
                row_l = []
                for c in col_l:
                    if c == "process_user":
                        row_l.append("HND:" + str(r.process_user) + "_END:" + str(login_name))
                    elif c == "processing_date":
                        row_l.append(dt)
                    else:
                        row_l.append(getattr(r, c))
                Cur.execute(sql_1, row_l)
                Cur.execute(sql_2, (r.id,))
            PGDB.commit()
            # システム注文登録
            df = pandas.read_sql(sql=text('SELECT * FROM t_try_material.material_order_hst'), con=engine.connect())
            df = df[(df['processing_date'] == dt)].fillna("")
            col_l_1 = ["id", "order_details", "material_code", "part_no", "material", "plate_thickness", "width",
                       "length", "manager", "import_cd", "deadline", "quantity", "unit", "remarks", "process_user",
                       "processing_date"]
            col_l_2 = ["order_id", "order_no", "material_code", "parts_no", "standard", "thickness", "width", "length",
                       "order_source", "delivery_destination", "deadline", "quantity", "unit", "remarks", "processor",
                       "processing_date"]
            table_name = 't_material_order.order_hst'
            sql = f'INSERT INTO {table_name} ({", ".join(col_l_2)}) VALUES ({", ".join(["%s"] * len(col_l_2))})'
            for r in df.itertuples():
                ans_l = []
                for c in col_l_1:
                    if c == "id":
                        ans_l.append("try_" + str(getattr(r, c)))
                    elif c == "deadline":
                        if getattr(r, c) != "":
                            ans_l.append(getattr(r, c))
                        else:
                            ans_l.append(None)
                    elif c == "quantity" or c == "delivery_record":
                        if getattr(r, c) != "":
                            ans_l.append(int(float(getattr(r, c))))
                        else:
                            ans_l.append(None)
                    else:
                        ans_l.append(getattr(r, c))
                Cur.execute(sql, ans_l)
            PGDB.commit()
            Cur.close()
            PGDB.close()
            messagebox.showinfo("完了", "処理完了")
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    sub_win_1 = tkinter.Tk()
    sub_win_1.title("トライ材注文_通い箱")
    sub_win_1.geometry("450x100")
    sub_frm_1 = ttk.Frame(sub_win_1)
    sub_frm_1.place(x=0, y=0, width=450, height=100)
    sub_btn2 = ttk.Button(sub_frm_1, text="注文情報入力・確認", width=100, command=btn1_click)
    sub_btn2.place(x=50, y=35, width=150, height=30, anchor=tkinter.NW)
    sub_btn4 = ttk.Button(sub_frm_1, text="注文情報登録", width=100, command=btn2_click)
    sub_btn4.place(x=240, y=35, width=150, height=30, anchor=tkinter.NW)
    sub_frm_1.columnconfigure(0, weight=1)
    sub_frm_1.rowconfigure(0, weight=1)
    sub_frm_1.columnconfigure(1, weight=1)
    sub_win_1.resizable(False, False)
    sub_frm_1.mainloop()
