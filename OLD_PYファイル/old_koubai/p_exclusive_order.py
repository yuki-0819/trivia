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
import pyodbc
import pandas
import pandas as pd
import numpy
from sqlalchemy import create_engine, text
from sqlalchemy.orm.session import sessionmaker
from sqlalchemy.pool import NullPool

from program import p_db_conn, p_mail_send_proc

def open():
    # DB接続
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00, engine_kp01 = p_db_conn.open()

    # 追加
    def btn1_click():
        try:
            t_l = []
            for i, r in enumerate(tb_l):
                if i == 7:
                    df = pandas.read_sql(sql=text('SELECT * FROM m_code.try_outsourcing_code'), con=engine.connect())
                    df = df[(df['suppliers_name'] == str(r.get()))]
                    for r in df.itertuples():
                        t_l.append(r.try_delivery_destination_code)
                        break
                else:
                    t_l.append(r.get())
            if (t_l[0] == "" or t_l[1] == "" or t_l[2] == "" or t_l[3] == "" or t_l[4] == "" or t_l[6] == "" or
                    t_l[7] == "" or t_l[8] == "" or t_l[9] == ""):
                messagebox.showinfo("エラー", "入力されていない項目があります")
                return
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            col_l = ["parts_no", "standard", "plate_thickness", "width", "length", "deadline", "order_source",
                     "delivery_destination", "classification", "quantity", "unit", "remarks"]
            table_name = "t_material_order.exclusive_order"
            sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
            Cur.execute(sql, t_l)
            PGDB.commit()
            Cur.close()
            PGDB.close()
            df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.exclusive_order'), con=engine.connect())
            df = df[["id", "parts_no", "standard", "plate_thickness", "width", "length", "deadline", "order_source",
                     "delivery_destination", "classification", "quantity", "unit", "remarks"]].copy()
            df = df.sort_values(by=["parts_no", "deadline"], ascending=[True, True])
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

    # 修正
    def btn2_click():
        try:
            table_name = "t_material_order.exclusive_order"
            col_l = ["parts_no", "standard", "plate_thickness", "width", "length", "deadline", "order_source",
                     "delivery_destination", "classification", "quantity", "unit", "remarks"]
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            item = tree.focus()
            values = tree.item(item, "values")
            values = list(values)
            id = values[0]
            for i, r in enumerate(tb_l):
                if i == 7:
                    df = pandas.read_sql(sql=text('SELECT * FROM m_code.try_outsourcing_code'), con=engine.connect())
                    df = df[(df['suppliers_name'] == str(r.get()))]
                    for r in df.itertuples():
                        code = r.try_delivery_destination_code
                        Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (code, id,))
                        break
                else:
                    Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (r.get(), id,))
            PGDB.commit()
            Cur.close()
            PGDB.close()
            df = pandas.read_sql(sql=text(f'SELECT * FROM {table_name}'), con=engine.connect())
            df = df[["id", "parts_no", "standard", "plate_thickness", "width", "length", "deadline", "order_source",
                     "delivery_destination", "classification", "quantity", "unit", "remarks"]].copy()
            df = df.sort_values(by=["parts_no", "deadline"], ascending=[True, True])
            tree.delete(*tree.get_children())
            i = 0
            for r in df.itertuples(index=False):
                tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                if i & 1:
                    tree.tag_configure(i, background="#CCFFFF")
                i = i + 1
            if saved_selection:
                tree.selection_add(saved_selection)
                tree.focus(saved_selection)
                tree.selection_set(saved_selection)
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 削除
    def btn3_click():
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
            Cur.execute("delete from t_material_order.exclusive_order where id = %s;", (values[0],))
            PGDB.commit()
            Cur.close()
            PGDB.close()
            df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.exclusive_order'), con=engine.connect())
            df = df[["id", "parts_no", "standard", "plate_thickness", "width", "length", "deadline", "order_source",
                     "delivery_destination", "classification", "quantity", "unit", "remarks"]].copy()
            df = df.sort_values(by=["parts_no", "deadline"], ascending=[True, True])
            tree.delete(*tree.get_children())
            i = 0
            for r in df.itertuples(index=False):
                tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                if i & 1:
                    tree.tag_configure(i, background="#CCFFFF")
                i = i + 1
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 情報取得
    def btn4_click():
        try:
            t_l = []
            for r in tb_l:
                t_l.append(r.get())
            if t_l[0] == "":
                return
            df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.exclusive_order_hst'), con=engine.connect())
            df = df[(df['parts_no'] == str(t_l[0]))].sort_values('deadline', ascending=True)
            if df.empty:
                return
            col_l = ["parts_no", "standard", "plate_thickness", "width", "length", "deadline", "order_source",
                     "delivery_destination", "classification", "quantity", "unit", "remarks"]
            for i, r in enumerate(col_l):
                if i == 0 or i == 5:
                    continue
                value = df[r].tail(1).values[0]
                if i == 7:
                    df_mst = pandas.read_sql(sql=text('SELECT * FROM m_code.try_outsourcing_code'), con=engine.connect())
                    df_mst = df_mst[(df_mst['try_delivery_destination_code'] == str(value))]
                    for row in df_mst.itertuples():
                        value = str(row.suppliers_name)
                        break
                tb_l[i].delete(0, tk.END)
                tb_l[i].insert(0, value)
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 登録処理
    def btn6_click():
        try:
            ans = messagebox.askyesno("確認", "この処理を行うと発注処理は行わず、登録処理のみ行われます。\n発注処理も行う場合には「オートメーション」で処理してください。\n続けますか？")
            if ans is False:
                return
            df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.exclusive_order'), con=engine.connect())
            if df.empty:
                messagebox.showinfo("エラー", "処理を行うデータがありません")
                return
            col_l = ["parts_no", "standard", "plate_thickness", "width", "length", "deadline", "order_source",
                     "delivery_destination", "classification", "quantity", "unit", "remarks", "processor",
                     "processing_date"]
            table_name_1 = "t_material_order.exclusive_order_hst"
            table_name_2 = "t_material_order.exclusive_order"
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            sql_1 = f'INSERT INTO {table_name_1} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
            sql_2 = f'delete from {table_name_2} where id = %s;'
            dt = datetime.datetime.now()
            for r in df.itertuples():
                row_l = []
                for c in col_l:
                    if c == "processor":
                        row_l.append(getpass.getuser())
                    elif c == "processing_date":
                        row_l.append(dt)
                    else:
                        row_l.append(getattr(r, c))
                Cur.execute(sql_1, row_l)
                Cur.execute(sql_2, (r.id,))
            PGDB.commit()
            # system発注登録
            df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.exclusive_order_hst'), con=engine.connect())
            df = df[(df['processing_date'] == dt)]
            col_l_1 = ["id", "material_code", "parts_no", "standard", "plate_thickness", "width", "length",
                       "order_source", "delivery_destination", "deadline", "quantity", "unit", "remarks", "processor",
                       "processing_date"]
            col_l_2 = ["order_id", "material_code", "parts_no", "standard", "thickness", "width", "length",
                       "order_source", "delivery_destination", "deadline", "quantity", "unit", "remarks",
                       "processor", "processing_date"]
            table_name = 't_material_order.order_hst'
            sql = f'INSERT INTO {table_name} ({", ".join(col_l_2)}) VALUES ({", ".join(["%s"] * len(col_l_2))})'
            for r in df.itertuples():
                ans_l = []
                for c in col_l_1:
                    if c == "processor":
                        ans_l.append(getpass.getuser())
                    elif c == "processing_date":
                        ans_l.append(dt)
                    elif c == "material_code":
                        ans_l.append("9999999")
                    elif c == "id":
                        ans_l.append("exc_" + str(getattr(r, c)))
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
            Cur.close()
            PGDB.close()
            tree.delete(*tree.get_children())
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
                if i == 7:
                    df_mst = pandas.read_sql(sql=text('SELECT * FROM m_code.try_outsourcing_code'), con=engine.connect())
                    df_mst = df_mst[(df_mst['try_delivery_destination_code'] == str(values[i]))]
                    ans = ""
                    for row in df_mst.itertuples():
                        ans = str(row.suppliers_name)
                        break
                    r.delete(0, tk.END)
                    r.insert(0, ans)
                else:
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
    sub_win_2.title("99手配注文一覧_マツダスチール_通い箱反映")
    sub_win_2.geometry("1350x700")
    sub_frm_2 = ttk.Frame(sub_win_2)
    sub_frm_2.place(x=0, y=0, width=1350, height=700)
    l_tree = ["ID", "部品番号", "規格", "板厚", "幅", "長さ", "納期", "注文元", "納入先", "分類", "数量", "単位", "備考"]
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
    sub_win_2.columnconfigure(0, weight=1)
    sub_win_2.rowconfigure(0, weight=1)
    sub_frm_2.columnconfigure(1, weight=1)
    # 修正入力画面
    tb_l = []
    lb_l_1 = ["部品番号", "規格", "板厚", "幅", "長さ", "納期", "注文元", "納入先", "分類", "数量", "単位", "備考"]
    login_name = getpass.getuser()
    sub_win_3 = tkinter.Tk()
    sub_win_3.title("99手配注文一覧_マツダスチール_通い箱反映")
    sub_win_3.geometry("1350x700")
    sub_frm_3 = ttk.Frame(sub_win_3)
    sub_frm_3.place(x=0, y=0, width=1350, height=700)
    y = 0
    for i1 in lb_l_1:
        if i1 == "納入先":
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            lb_1 = ttk.Label(sub_frm_3, text=i1, font=("", 15))
            lb_1.place(x=10, y=10 + y, width=150, height=30, anchor=tkinter.NW)
            ct = tkinter.StringVar()
            cb = ttk.Combobox(sub_frm_3, textvariable=ct, font=("", 15))
            Cur.execute("select suppliers_name from m_code.try_outsourcing_code order by suppliers_name asc")
            i_l = []
            for item in list(set(Cur)):
                item_mod = item[0].replace("{", "").replace("}", "")
                i_l.append(item_mod)
            cb['values'] = sorted(i_l)
            cb.bind('<<ComboboxSelected>>',)
            cb.place(x=160, y=10 + y, width=200, height=30, anchor=tkinter.NW)
            tb_l.append(cb)
            Cur.close()
            PGDB.close()
            y += 40
            continue
        if i1 == "分類":
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            lb_1 = ttk.Label(sub_frm_3, text=i1, font=("", 15))
            lb_1.place(x=10, y=10 + y, width=150, height=30, anchor=tkinter.NW)
            ct = tkinter.StringVar()
            cb = ttk.Combobox(sub_frm_3, textvariable=ct, font=("", 15))
            Cur.execute("select ms_classification_name from m_code.material_classification order by ms_classification_name asc")
            i_l = []
            for item in list(set(Cur)):
                item_mod = item[0].replace("{", "").replace("}", "")
                i_l.append(item_mod)
            cb['values'] = sorted(i_l)
            cb.bind('<<ComboboxSelected>>',)
            cb.place(x=160, y=10 + y, width=200, height=30, anchor=tkinter.NW)
            tb_l.append(cb)
            Cur.close()
            PGDB.close()
            y += 40
            continue
        lb_1 = ttk.Label(sub_frm_3, text=i1, font=("", 15))
        lb_1.place(x=10, y=10 + y, width=150, height=30, anchor=tkinter.NW)
        tb_1 = ttk.Entry(sub_frm_3, font=("", 15))
        tb_1.place(x=160, y=10 + y, width=200, height=30, anchor=tkinter.NW)
        tb_l.append(tb_1)
        y += 40
    sub_btn1 = ttk.Button(sub_frm_3, text="追加", width=100, command=btn1_click)
    sub_btn1.place(x=1230, y=550, width=80, height=30, anchor=tkinter.NW)
    sub_btn2 = ttk.Button(sub_frm_3, text="修正", width=100, command=btn2_click)
    sub_btn2.place(x=1230, y=590, width=80, height=30, anchor=tkinter.NW)
    sub_btn3 = ttk.Button(sub_frm_3, text="削除", width=100, command=btn3_click)
    sub_btn3.place(x=1230, y=630, width=80, height=30, anchor=tkinter.NW)
    sub_btn6 = ttk.Button(sub_frm_3, text="情報取得", width=100, command=btn4_click)
    sub_btn6.place(x=380, y=10, width=80, height=30, anchor=tkinter.NW)
    sub_btn7 = ttk.Button(sub_frm_2, text="登録", width=100, command=btn6_click)
    sub_btn7.place(x=1220, y=650, width=80, height=30, anchor=tkinter.NW)
    df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.exclusive_order'), con=engine.connect())
    df = df[["id", "parts_no", "standard", "plate_thickness", "width", "length", "deadline", "order_source",
             "delivery_destination", "classification", "quantity", "unit", "remarks"]].copy()
    df = df.sort_values(by=["parts_no", "deadline"], ascending=[True, True])
    tree.delete(*tree.get_children())
    i = 0
    for r in df.itertuples(index=False):
        tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
        if i & 1:
            tree.tag_configure(i, background="#CCFFFF")
        i = i + 1
    sub_win_3.columnconfigure(0, weight=1)
    sub_win_3.rowconfigure(0, weight=1)
    sub_frm_3.columnconfigure(1, weight=1)
    sub_win_2.protocol("WM_DELETE_WINDOW", click_close)
    sub_win_3.protocol("WM_DELETE_WINDOW", click_close)
    sub_win_2.resizable(False, False)
    sub_win_3.resizable(False, False)
    sub_win_2.mainloop()
    sub_win_3.mainloop()
