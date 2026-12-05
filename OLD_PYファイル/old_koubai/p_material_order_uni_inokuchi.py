import os
import io
import datetime
import time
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

    # インポート
    def btn1_click():
        try:
            IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
            open_file = tkinter.filedialog.askopenfilename(initialfile="", initialdir=IDir, title="ファイル選択",
                                                           filetypes=[("XLSXファイル", "*.xlsx")])
            if len(open_file) == 0:
                return
            try:
                df = pandas.read_excel(open_file, sheet_name='GZYOU', header=0, engine='openpyxl').fillna(int(0))
            except Exception as ex:
                messagebox.showinfo("エラー", "インポート中にエラーが発生しました。\n取込に選択したデータを確認してください。\n(" + str(ex) + ")")
                return
            login_name = getpass.getuser()
            col_l = ["code", "plant", "car_model", "parts_no", "order_recipient", "trading_company", "standard", "plate_thickness",
                     "width", "length", "sheet_weight", "parts_weight", "weight_division", "request_date_1", "production_1",
                     "request_date_2", "production_2", "request_date_3", "production_3", "request_date_4", "production_4",
                     "request_date_5", "production_5"]
            for i, r in enumerate(col_l):
                df.columns.values[i] = r
            df['plant'] = int(8)
            df['processor'] = login_name
            df['processing_date'] = datetime.datetime.now()
            df = df.sort_values(by=["request_date_1",], ascending=[True,])
            df['weight_division'].replace(0, None, inplace=True)
            df['request_date_1'].replace(0, None, inplace=True)
            df['production_1'].replace(0, None, inplace=True)
            df['request_date_2'].replace(0, None, inplace=True)
            df['production_2'].replace(0, None, inplace=True)
            df['request_date_3'].replace(0, None, inplace=True)
            df['production_3'].replace(0, None, inplace=True)
            df['request_date_4'].replace(0, None, inplace=True)
            df['production_4'].replace(0, None, inplace=True)
            df['request_date_5'].replace(0, None, inplace=True)
            df['production_5'].replace(0, None, inplace=True)
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            col_l = ["code", "plant", "car_model", "parts_no", "order_recipient", "trading_company", "standard", "plate_thickness",
                     "width", "length", "sheet_weight", "parts_weight", "weight_division", "request_date_1", "production_1",
                     "request_date_2", "production_2", "request_date_3", "production_3", "request_date_4", "production_4",
                     "request_date_5", "production_5", "processor", "processing_date"]
            table_name = "t_material_order.material_order_uni"
            sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
            df['parts_no'] = df['parts_no'].str.replace(r'\s+', '', regex=True)
            for r in df.itertuples():
                ans_l = []
                if r.request_date_1 == None:
                    continue
                for c in col_l:
                    if c == "code" or c == "car_model" or c == "parts_no" or c == "standard" or c == "processor" or c == "weight_division":
                        if getattr(r, c) != None:
                            ans_l.append(str(getattr(r, c)))
                        else:
                            ans_l.append("")
                    elif c == "plant" or c == "order_recipient" or c == "trading_company" or c == "request_date_1" or c == "request_date_2" or c == "request_date_3" or c == "request_date_4" or c == "request_date_5":
                        if getattr(r, c) != None:
                            ans_l.append(int(getattr(r, c)))
                        else:
                            ans_l.append(None)
                    elif c == "processing_date":
                        ans_l.append(getattr(r, c))
                    else:
                        if getattr(r, c) != None:
                            ans_l.append(float(getattr(r, c)))
                        else:
                            ans_l.append(None)
                Cur.execute(sql, ans_l)
            PGDB.commit()
            Cur.close()
            PGDB.close()
            df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.material_order_uni'), con=engine.connect())
            df = df[(df['plant'] == int(8))].drop('id', axis=1).fillna("")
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

    # OK
    def btn2_click():
        sub_win_2.destroy()

    # NG
    def btn3_click():
        try:
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            Cur.execute("delete from t_material_order.material_order_uni where plant = %s;", (int(8),))
            PGDB.commit()
            Cur.close()
            PGDB.close()
            sub_win_2.destroy()
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 確認画面
    sub_win_2 = tkinter.Tk()
    sub_win_2.title("ユニプレス材料月間発注_井口鉄工所")
    sub_win_2.geometry("1350x700")
    sub_frm_2 = ttk.Frame(sub_win_2)
    sub_frm_2.place(x=0, y=0, width=1350, height=700)
    l_tree = ["コード", "工場", "車種", "部品番号", "受注先", "商社", "規格", "板厚", "幅", "長さ", "素重", "製重", "重量区分", "要求日（１）",
              "生産数（１）", "要求日（２）", "生産数（２）", "要求日（３）", "生産数（３）", "要求数（４）", "生産数（４）", "要求日（５）",
              "生産数（５）", "処理者", "処理日"]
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
    #tree.bind("<<TreeviewSelect>>", on_select)
    sub_win_2.columnconfigure(0, weight=1)
    sub_win_2.rowconfigure(0, weight=1)
    sub_frm_2.columnconfigure(1, weight=1)
    sub_btn1 = ttk.Button(sub_frm_2, text="インポート", width=100, command=btn1_click)
    sub_btn1.place(x=1240, y=10, width=80, height=30, anchor=tkinter.NW)
    sub_btn2 = ttk.Button(sub_frm_2, text="OK", width=100, command=btn2_click)
    sub_btn2.place(x=1140, y=650, width=80, height=30, anchor=tkinter.NW)
    sub_btn3 = ttk.Button(sub_frm_2, text="NG", width=100, command=btn3_click)
    sub_btn3.place(x=1240, y=650, width=80, height=30, anchor=tkinter.NW)
    df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.material_order_uni'), con=engine.connect())
    df = df[(df['plant'] == int(8))].drop('id', axis=1).fillna("")
    tree.delete(*tree.get_children())
    i = 0
    for r in df.itertuples(index=False):
        tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
        if i & 1:
            tree.tag_configure(i, background="#CCFFFF")
        i = i + 1
    # バツボタンを無効にする
    sub_win_2.protocol('WM_DELETE_WINDOW', lambda: None)
    # 最大化ボタンを無効にする
    sub_win_2.resizable(False, False)
    sub_win_2.mainloop()
