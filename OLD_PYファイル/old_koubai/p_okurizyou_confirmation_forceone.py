import os
import shutil
import io
import datetime
import socket
import getpass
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
from sqlalchemy.pool import NullPool
from sqlalchemy.orm.session import sessionmaker

from program import p_db_conn


def open(window, title):
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y, engine_kp01_a = p_db_conn.open()

    # 検索
    def btn1_click():
        try:
            if tb_3.get() != "":
                y_s = int(tb_3.get())
            else:
                y_s = ""
            if tb_4.get() != "":
                y_e = int(tb_4.get())
            else:
                y_e = ""
            if y_s != "" and y_e != "":
                dt_s = datetime.datetime(int(str(y_s)[0:4]), int(str(y_s)[4:6]), int(str(y_s)[6:8]), 0, 0, 0)
                dt_e = datetime.datetime(int(str(y_e)[0:4]), int(str(y_e)[4:6]), int(str(y_e)[6:8]), 23, 59, 59)
                df = pandas.read_sql(sql=text('SELECT * FROM m_system.keep_place'), con=engine.connect())
                df = df[(df['keep_name'] == "送り状_フォースワン")]
                addr = ""
                for r in df.itertuples():
                    addr = r.keep_address
                    break
                folder_path = str(addr)
                tree.delete(*tree.get_children())
                i = 0
                file_names = sorted(os.listdir(folder_path))
                for file_name in file_names:
                    file_path = os.path.join(folder_path, file_name)
                    modified_time = datetime.datetime.fromtimestamp(os.path.getmtime(file_path))
                    if modified_time >= dt_s and modified_time <= dt_e:
                        tree.insert("", "end", text=file_name, values=(file_name, file_path))
                    if i & 1:
                        tree.tag_configure(i, background="#CCFFFF")
                    i = i + 1
            else:
                df = pandas.read_sql(sql=text('SELECT * FROM m_system.keep_place'), con=engine.connect())
                df = df[(df['keep_name'] == "送り状_フォースワン")]
                addr = ""
                for r in df.itertuples():
                    addr = r.keep_address
                    break
                folder_path = str(addr)
                tree.delete(*tree.get_children())
                i = 0
                file_names = sorted(os.listdir(folder_path))
                for file_name in file_names:
                    file_path = os.path.join(folder_path, file_name)
                    tree.insert("", "end", text=file_name, values=(file_name, file_path))
                    if i & 1:
                        tree.tag_configure(i, background="#CCFFFF")
                    i = i + 1
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # ダウンロード
    def btn2_click():
        try:
            try:
                selected_item = tree.selection()[0]
                file_path = tree.item(selected_item, "values")[1]
                file_name = tree.item(selected_item, "values")[0]
            except Exception as ex:
                messagebox.showinfo("エラー", "ファイルを選択してください\n（" + str(ex) + "）")
                return
            copy_file_path = filedialog.asksaveasfilename(initialfile=file_name, defaultextension=".pdf", filetypes=[("PDF files", "*.pdf")])
            if copy_file_path == "":
                return
            shutil.copy2(file_path, copy_file_path)
        except Exception as ex:
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            col_l = ["host_name", "ip_address", "time", "content", "script"]
            table_name = "m_system.log_error"
            sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
            t_l = [getpass.getuser(), socket.gethostbyname(socket.gethostname()), datetime.datetime.now(), str(ex),
                   str(__file__)]
            Cur.execute(sql, t_l)
            PGDB.commit()
            Cur.close()
            PGDB.close()
            messagebox.showerror("警告", "エラーが発生しました")

    # ファイルオープン
    def on_select(ev):
        selected_item = tree.selection()[0]
        file_path = tree.item(selected_item, "values")[1]
        os.startfile(file_path)

    # 確認画面
    sub_win_2 = tkinter.Tk()
    sub_win_2.title("送り状確認_フォースワン")
    sub_win_2.geometry("1350x700")
    sub_frm_2 = ttk.Frame(sub_win_2)
    sub_frm_2.place(x=0, y=0, width=1350, height=700)
    l_tree = ["ファイル名", "ファイルパス"]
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
    tree.bind("<Double-1>", on_select)
    lb_3 = ttk.Label(sub_frm_2, text="保存日", font=("", 15))
    lb_3.place(x=10, y=10, width=70, height=30, anchor=tkinter.NW)
    tb_3 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_3.place(x=90, y=10, width=140, height=30, anchor=tkinter.NW)
    lb_4 = ttk.Label(sub_frm_2, text="～", font=("", 15))
    lb_4.place(x=240, y=10, width=30, height=30, anchor=tkinter.NW)
    tb_4 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_4.place(x=280, y=10, width=140, height=30, anchor=tkinter.NW)
    lb_5 = ttk.Label(sub_frm_2, text="（YYYYMMDD）", font=("", 15))
    lb_5.place(x=430, y=10, width=120, height=30, anchor=tkinter.NW)
    sub_btn1 = ttk.Button(sub_frm_2, text="検索", width=100, command=btn1_click)
    sub_btn1.place(x=1150, y=10, width=80, height=30, anchor=tkinter.NW)
    sub_btn2 = ttk.Button(sub_frm_2, text="ダウンロード", width=100, command=btn2_click)
    sub_btn2.place(x=1250, y=10, width=80, height=30, anchor=tkinter.NW)
    sub_frm_2.columnconfigure(0, weight=1)
    sub_frm_2.rowconfigure(0, weight=1)
    sub_frm_2.columnconfigure(1, weight=1)
    sub_win_2.resizable(False, False)
    sub_frm_2.mainloop()
