import os
import shutil
import sys
import io
import datetime
import socket
import time
import tkinter
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
from tkinter import font
import tkinter.filedialog as filedialog
import tkinter.simpledialog as simpledialog
import getpass

import psycopg2
from psycopg2 import extras
import openpyxl
from openpyxl.styles.borders import Border, Side
from openpyxl.styles import Font
from openpyxl.chart import BarChart, Reference, Series, RadarChart, LineChart, PieChart, ProjectedPieChart
from openpyxl.formatting.rule import Rule, ColorScaleRule, CellIsRule, FormulaRule, ColorScale, FormatObject, IconSet
from openpyxl.styles import Color, PatternFill, Alignment
from openpyxl.drawing.image import Image
import pandas
import pandas as pd
import numpy
from sqlalchemy import create_engine, text
from sqlalchemy.pool import NullPool
from sqlalchemy.orm.session import sessionmaker

from program import p_db_conn, p_mail_send_proc


def open():
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y, engine_kp01_a = p_db_conn.open()

    # 修正
    def btn1_click():
        try:
            table_name = "t_material_order.order_list_tmk"
            c_l = ["order_number", "parts_no", "material_cd", "material_colour", "plate_thickness", "width", "length",
                   "quantity", "deadline", "remarks"]
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            order = tb_l[0].get()
            for i, r in enumerate(tb_l):
                Cur.execute(f'update {table_name} set {c_l[i]} = %s where order_number = %s;', (r.get(), order,))
            PGDB.commit()
            Cur.close()
            PGDB.close()
            df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.order_list_tmk'), con=engine.connect())
            df = df.drop('id', axis=1).fillna("").sort_values('order_number', ascending=True)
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

    # 処理開始
    def btn2_click():
        try:
            df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.order_list_tmk'), con=engine.connect()).sort_values('order_number', ascending=True)
            if df.empty:
                messagebox.showinfo("エラー", "処理を行うデータがありません")
                return
            ans = messagebox.askyesno("確認",
                                      "このボタンは注文の登録のみを行います。\n注文書の送信を行う場合には「オートメーション」で処理を行ってください。\n処理を続けますか?")
            if ans is False:
                return
            ans = messagebox.askyesno("確認",
                                      "発注登録を行います。\n処理を続ける場合には承認済みの注文書（TMKコイル）を選択してください")
            if ans is False:
                return
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            save_file = os.getcwd() + r'\program\temp\temp_tmk.xlsx'
            table_name = "t_material_order.order_hst_tmk"
            login_name = getpass.getuser()
            IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
            send_f_1 = tkinter.filedialog.askopenfilename(initialfile="", initialdir=IDir, title="ファイル選択",
                                                          filetypes=[("PDFファイル", "*.pdf")])
            send_f = shutil.copy(send_f_1, os.getcwd() + r'\program\temp\ワイテック向けTMKコイル注文書.pdf')
            shutil.copy(save_file, os.getcwd() + r'\program\temp\ワイテック向けTMKコイル注文書.xlsx')
            df = pandas.read_sql(sql=text('SELECT * FROM m_system.keep_place'), con=engine.connect())
            df = df[(df['keep_name'] == "注文書_TMKコイル")]
            for r in df.itertuples():
                shutil.copy(send_f, r.keep_address + "\ワイテック向けTMKコイル注文書_" + str(datetime.date.today()) + ".pdf")
            df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.order_list_tmk'), con=engine.connect())
            col_l = ["order_number", "parts_no", "material_cd", "material_colour", "plate_thickness", "width", "length",
                     "quantity", "deadline", "remarks", "processor", "order_date"]
            previous_row_values = None
            for i in range(1, len(df)):
                if pd.isna(df.loc[i, 'parts_no']) or df.loc[i, 'parts_no'] == '':
                    # A列が空白の場合、前の行のA列、B列、C列の値をコピー
                    df.loc[i, ['parts_no', 'material_cd', 'material_colour', 'plate_thickness', 'width', 'length']] = df.loc[i - 1, ['parts_no', 'material_cd', 'material_colour', 'plate_thickness', 'width', 'length']]
                else:
                    # A列が空白でない場合、変数にその行の値を代入
                    previous_row_values = df.loc[i, ['parts_no', 'material_cd', 'material_colour', 'plate_thickness', 'width', 'length']]
                # 空白の行に変数の値をコピー
                if pd.isna(df.loc[i, 'parts_no']) or df.loc[i, 'parts_no'] == '':
                    df.loc[i, ['parts_no', 'material_cd', 'material_colour', 'plate_thickness', 'width', 'length']] = previous_row_values
            sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
            dt = datetime.datetime.now()
            for r in df.itertuples():
                ans_l = []
                for c in col_l:
                    if c == "plate_thickness" or c == "width" or c == "quantity":
                        if getattr(r, c) != "":
                            ans_l.append(float(getattr(r, c)))
                        else:
                            ans_l.append(None)
                    elif c == "deadline":
                        if getattr(r, c) != "":
                            ans_l.append(getattr(r, c))
                        else:
                            ans_l.append(None)
                    elif c == "processor":
                        ans_l.append(login_name)
                    elif c == "order_date":
                        ans_l.append(dt)
                    else:
                        if getattr(r, c) != "":
                            ans_l.append(getattr(r, c))
                        else:
                            ans_l.append(None)
                Cur.execute(sql, ans_l)
            PGDB.commit()
            # システム注文履歴追記
            df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.order_hst_tmk'), con=engine.connect())
            df = df[(df['order_date'] == dt)].fillna("")
            col_l_1 = ["id", "order_number", "parts_no", "material_cd", "material_colour", "plate_thickness", "width",
                       "length", "quantity", "deadline", "delivery_record", "remarks", "processor", "order_date",
                       "order_source", "delivery_destination", "unit"]
            col_l_2 = ["order_id", "order_no", "parts_no", "material_code", "standard", "thickness", "width", "length",
                       "quantity", "deadline", "quantity_achievements", "remarks", "processor", "processing_date",
                       "order_source", "delivery_destination", "unit"]
            table_name = 't_material_order.order_hst'
            sql = f'INSERT INTO {table_name} ({", ".join(col_l_2)}) VALUES ({", ".join(["%s"] * len(col_l_2))})'
            for r in df.itertuples():
                ans_l = []
                for c in col_l_1:
                    if c == "id":
                        ans_l.append("tmk_" + str(getattr(r, c)))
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
                    elif c == "order_source":
                        ans_l.append("海田工場")
                    elif c == "delivery_destination":
                        ans_l.append("海田工場")
                    elif c == "unit":
                        ans_l.append("kg")
                    else:
                        ans_l.append(getattr(r, c))
                Cur.execute(sql, ans_l)
            PGDB.commit()
            Cur.execute(f"delete from t_material_order.order_list_tmk;")
            PGDB.commit()
            Cur.close()
            PGDB.close()
            tree.delete(*tree.get_children())
            messagebox.showinfo("完了", "処理完了")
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

    sub_win_2 = tkinter.Tk()
    sub_win_2.title("ワイテック向けTMKコイル注文内容確認")
    sub_win_2.geometry("1350x700")
    sub_frm_2 = ttk.Frame(sub_win_2)
    sub_frm_2.place(x=0, y=0, width=1350, height=700)
    l_tree = ["注文番号", "部品番号", "材料CD", "材質", "板厚", "横幅", "長さ", "数量", "納期", "備考"]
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
    # ツリーでアイテムが選択されたときにon_select関数を呼び出すように設定
    tree.bind("<<TreeviewSelect>>", on_select)
    df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.order_list_tmk'), con=engine.connect())
    df = df.drop('id', axis=1).fillna("").sort_values('order_number', ascending=True)
    tree.delete(*tree.get_children())
    i = 0
    for r in df.itertuples(index=False):
        tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
        if i & 1:
            tree.tag_configure(i, background="#CCFFFF")
        i = i + 1
    sub_btn4 = ttk.Button(sub_frm_2, text="登録", width=100, command=btn2_click)
    sub_btn4.place(x=1200, y=650, width=80, height=30, anchor=tkinter.NW)
    sub_frm_2.columnconfigure(0, weight=1)
    sub_frm_2.rowconfigure(0, weight=1)
    sub_frm_2.columnconfigure(1, weight=1)
    # 最大化ボタンを無効にする
    sub_win_2.resizable(False, False)
    # 修正入力画面
    tb_l = []
    lb_l_1 = ["注文番号", "部品番号", "材料CD", "材質", "板厚", "横幅", "長さ", "数量", "納期", "備考"]
    sub_win_3 = tkinter.Tk()
    sub_win_3.title("ワイテック向けTMKコイル注文内容修正")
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
    sub_btn5 = ttk.Button(sub_frm_3, text="修正", width=100, command=btn1_click)
    sub_btn5.place(x=1200, y=650, width=80, height=30, anchor=tkinter.NW)
    sub_frm_3.columnconfigure(0, weight=1)
    sub_frm_3.rowconfigure(0, weight=1)
    sub_frm_3.columnconfigure(1, weight=1)
    # 最大化ボタンを無効にする
    sub_win_2.resizable(False, False)
    sub_win_3.resizable(False, False)
    sub_win_2.protocol("WM_DELETE_WINDOW", click_close)
    sub_win_3.protocol("WM_DELETE_WINDOW", click_close)
    sub_frm_2.mainloop()
    sub_frm_3.mainloop()
