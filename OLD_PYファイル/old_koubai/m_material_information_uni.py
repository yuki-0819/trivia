import os
import io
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
import socket
import getpass
import datetime

from program import p_db_conn

def open(window, title):
    # DB接続
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y, engine_kp01_a = p_db_conn.open()
    # 追加
    def btn1_click():
        try:
            t_l = []
            for r in tb_l:
                t_l.append(r.get())
            if t_l[0] == '':
                messagebox.showinfo("エラー", "材料コードが入力されていません")
                return
            df = pandas.read_sql(sql=text('SELECT * FROM m_code.material_information_uni'), con=engine.connect())
            df = df[(df['material_code'] == str(t_l[0]))]
            if not df.empty:
                messagebox.showinfo("警告", "既に登録されている情報があります。\n同じ材料コードを使用する場合には、修正か削除を行ってください。")
                return
            col_l = ["material_code", "supplier_code", "trading_company_code", "trading_company_name", "parts_no",
                     "standard", "thickness", "width", "length", "ws", "billing_address", "payment_destination",
                     "new_material_price", "provision_division", "klx_construction_no"]
            table_name = "m_code.material_information_uni"
            sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            try:
                Cur.execute(sql, t_l)
            except Exception as ex:
                Cur.close()
                PGDB.close()
                messagebox.showinfo("エラー", "登録中にエラーが発生しました\n記入内容を確認してください\n（" + str(ex) + ")")
                return
            df = pandas.read_sql(sql=text('SELECT * FROM m_code.material_information_uni'), con=engine.connect())
            df = df[
                ["material_code", "supplier_code", "trading_company_code", "trading_company_name", "parts_no",
                 "standard", "thickness", "width", "length", "ws", "billing_address", "payment_destination",
                 "new_material_price", "provision_division", "klx_construction_no", "remarks"]].copy()
            df = df.fillna("").sort_values('material_code', ascending=True)
            tree.delete(*tree.get_children())
            i = 0
            for r in df.itertuples(index=False):
                tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                if i & 1:
                    tree.tag_configure(i, background="#CCFFFF")
                i = i + 1
            PGDB.commit()
            Cur.close()
            PGDB.close()
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 修正
    def btn2_click():
        try:
            col_l = ["material_code", "supplier_code", "trading_company_code", "trading_company_name", "parts_no",
                     "standard", "thickness", "width", "length", "ws", "billing_address", "payment_destination",
                     "new_material_price", "provision_division", "klx_construction_no"]
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            item = tree.focus()
            values = tree.item(item, "values")
            id = values[0]
            try:
                for i, r in enumerate(tb_l):
                    if col_l[i] == "thickness" or col_l[i] == "width" or col_l[i] == "length" or col_l[i] == "new_material_price":
                        if r.get() != "":
                            Cur.execute(f'update m_code.material_information_uni set {col_l[i]} = %s where material_code = %s;',
                                        (float(r.get()), id,))
                            continue
                        else:
                            Cur.execute(f'update m_code.material_information_uni set {col_l[i]} = %s where material_code = %s;',
                                        (None, id,))
                            continue
                    Cur.execute(f'update m_code.material_information_uni set {col_l[i]} = %s where material_code = %s;',
                                (r.get(), id,))
                PGDB.commit()
            except Exception as ex:
                Cur.close()
                PGDB.close()
                messagebox.showinfo("エラー", "修正中にエラーが発生しました。\n修正内容を確認してください。\n" + str(ex))
                return
            Cur.close()
            PGDB.close()
            df = pandas.read_sql(sql=text('SELECT * FROM m_code.material_information_uni'), con=engine.connect())
            df = df[
                ["material_code", "supplier_code", "trading_company_code", "trading_company_name", "parts_no",
                 "standard", "thickness", "width", "length", "ws", "billing_address", "payment_destination",
                 "new_material_price", "provision_division", "klx_construction_no", "remarks"]].copy()
            df = df.fillna("").sort_values('material_code', ascending=True)
            tree.delete(*tree.get_children())
            i = 0
            for r in df.itertuples(index=False):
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
            Answer1 = messagebox.askyesno("確認", "選択されている番号の情報を削除しますが、よろしいですか？")
            if Answer1 is False:
                return
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            Cur.execute("delete from m_code.material_information_uni where material_code = %s;", (values[0],))
            PGDB.commit()
            Cur.close()
            PGDB.close()
            df = pandas.read_sql(sql=text('SELECT * FROM m_code.material_information_uni'), con=engine.connect())
            df = df[
                ["material_code", "supplier_code", "trading_company_code", "trading_company_name", "parts_no",
                 "standard", "thickness", "width", "length", "ws", "billing_address", "payment_destination",
                 "new_material_price", "provision_division", "klx_construction_no", "remarks"]].copy()
            df = df.fillna("").sort_values('material_code', ascending=True)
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

    # 情報転記
    def on_select(ev):
        try:
            item = tree.focus()
            if item == "":
                return
            values = tree.item(item, "values")
            values = list(values)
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
    sub_win_2.title("材料情報一覧_ユニプレス九州")
    sub_win_2.geometry("1350x700")
    sub_frm_2 = ttk.Frame(sub_win_2)
    sub_frm_2.place(x=0, y=0, width=1350, height=700)
    l_tree = ["材料CD", "仕入先CD", "商社CD", "商社名", "部品番号", "規格", "材料寸法＿厚", "材料寸法＿巾", "材料寸法＿長",
              "ワークセンタ", "請求先", "払出先", "新材単価", "支給区分", "KLX工事NO"]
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
    df = pandas.read_sql(sql=text('SELECT * FROM m_code.material_information_uni'), con=engine.connect())
    df = df[["material_code", "supplier_code", "trading_company_code", "trading_company_name", "parts_no", "standard",
             "thickness","width", "length", "ws", "billing_address", "payment_destination", "new_material_price",
             "provision_division", "klx_construction_no", "remarks"]].copy()
    df = df.fillna("").sort_values('material_code', ascending=True)
    tree.delete(*tree.get_children())
    i = 0
    for r in df.itertuples(index=False):
        tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
        if i & 1:
            tree.tag_configure(i, background="#CCFFFF")
        i = i + 1
    sub_win_2.columnconfigure(0, weight=1)
    sub_win_2.rowconfigure(0, weight=1)
    sub_frm_2.columnconfigure(1, weight=1)
    # 修正入力画面
    tb_l = []
    lb_l_1 = ["材料CD", "仕入先CD", "商社CD", "商社名", "部品番号", "規格", "材料寸法＿厚", "材料寸法＿巾", "材料寸法＿長",
              "ワークセンタ", "請求先", "払出先", "新材単価", "支給区分", "KLX工事NO"]
    sub_win_3 = tkinter.Tk()
    sub_win_3.title("材料情報編集_ユニプレス九州")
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
    sub_btn1 = ttk.Button(sub_frm_3, text="追加", width=100, command=btn1_click)
    sub_btn1.place(x=1230, y=550, width=80, height=30, anchor=tkinter.NW)
    sub_btn2 = ttk.Button(sub_frm_3, text="修正", width=100, command=btn2_click)
    sub_btn2.place(x=1230, y=600, width=80, height=30, anchor=tkinter.NW)
    sub_btn4 = ttk.Button(sub_frm_3, text="削除", width=100, command=btn3_click)
    sub_btn4.place(x=1230, y=650, width=80, height=30, anchor=tkinter.NW)
    sub_win_3.columnconfigure(0, weight=1)
    sub_win_3.rowconfigure(0, weight=1)
    sub_frm_3.columnconfigure(1, weight=1)
    sub_win_2.protocol("WM_DELETE_WINDOW", click_close)
    sub_win_3.protocol("WM_DELETE_WINDOW", click_close)
    sub_win_2.resizable(False, False)
    sub_win_3.resizable(False, False)
    sub_win_2.mainloop()
    sub_win_3.mainloop()
