import os
import io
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
import pyodbc
import openpyxl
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

    # 修正
    def btn1_click():
        try:
            col_l = ["address", "destination_name", "delivery_location", "order_number", "parts_no", "material_code",
                     "material_quality", "size", "sheets", "weight", "deadline", "remarks", "processor", "processing_date"]
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            item = tree.focus()
            values = tree.item(item, "values")
            no = values[0]
            table_name = "t_material_order.material_order_manual_hst"
            dt = datetime.datetime.now()
            try:
                for i, r in enumerate(tb_l):
                    if i == 12:
                        Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (str(getpass.getuser()), no,))
                    elif i == 13:
                        Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (dt, no,))
                    elif i == 8:
                        if r.get() != "":
                            Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (int(float(r.get())), no,))
                        else:
                            Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (None, no,))
                    elif i == 9:
                        if r.get() != "":
                            Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (float(r.get()), no,))
                        else:
                            Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (None, no,))
                    elif i == 10:
                        if r.get() != "":
                            Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (r.get(), no,))
                        else:
                            Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (None, no,))
                    else:
                        Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (r.get(), no,))
                PGDB.commit()
                # システム注文履歴修正
                df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.material_order_manual_hst'), con=engine.connect())
                df = df[(df['processing_date'] == dt)].fillna("")
                col_l_1 = ["delivery_location", "order_number", "parts_no", "material_code", "material_quality",
                           "quantity", "deadline", "remarks", "processor", "processing_date"]
                col_l_2 = ["delivery_destination", "order_no", "parts_no", "material_code", "standard", "quantity",
                           "deadline", "remarks", "processor", "processing_date"]
                table_name = 't_material_order.order_hst'
                for r in df.itertuples():
                    id = "manu_" + str(r.id)
                    for i, c in enumerate(col_l_1):
                        if c == "deadline":
                            if getattr(r, c) != "":
                                Cur.execute(f'update {table_name} set {col_l_2[i]} = %s where order_id = %s;',
                                            (getattr(r, c), id,))
                            else:
                                Cur.execute(f'update {table_name} set {col_l_2[i]} = %s where order_id = %s;',
                                            (None, id,))
                        elif c == "quantity":
                            if r.sheets != "" or r.sheets != "0":
                                Cur.execute(f'update {table_name} set {col_l_2[i]} = %s where order_id = %s;',
                                            (int(float(r.sheets)), id,))
                                Cur.execute(f'update {table_name} set unit = %s where order_id = %s;',
                                            ("枚", id,))
                            elif r.weight != "" or r.weight != "0":
                                Cur.execute(f'update {table_name} set {col_l_2[i]} = %s where order_id = %s;',
                                            (int(float(r.weight)), id,))
                                Cur.execute(f'update {table_name} set unit = %s where order_id = %s;',
                                            ("kg", id,))
                            else:
                                Cur.execute(f'update {table_name} set {col_l_2[i]} = %s where order_id = %s;',
                                            (None, id,))
                        elif c == "processor":
                            Cur.execute(f'update {table_name} set {col_l_2[i]} = %s where order_id = %s;',
                                        (getpass.getuser(), id,))
                        elif c == "processing_date":
                            Cur.execute(f'update {table_name} set {col_l_2[i]} = %s where order_id = %s;',
                                        (dt, id,))
                        else:
                            Cur.execute(f'update {table_name} set {col_l_2[i]} = %s where order_id = %s;',
                                        (getattr(r, c), id,))
                PGDB.commit()
                Cur.close()
                PGDB.close()
            except Exception as ex:
                Cur.close()
                PGDB.close()
                messagebox.showinfo("エラー", "修正中にエラーが発生しました。\n修正内容を確認してください。\n" + str(ex))
            parts_no = str(tb_1.get())
            o_no = str(tb_9.get())
            df_hst = pandas.read_sql(sql=text('SELECT * FROM t_material_order.material_order_manual_hst'),
                                     con=engine.connect())
            if parts_no != "":
                df_hst = df_hst[(df_hst['parts_no'].str.contains(parts_no))]
            if o_no != "":
                df_hst = df_hst[(df_hst['material_code'].str.contains(o_no))]
            df_hst = df_hst.sort_values(by=['material_code', 'deadline'], ascending=[True, True]).fillna("")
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
            from program import p_error_proc
            p_error_proc.open(ex)

    # 検索
    def btn2_click():
        try:
            parts_no = str(tb_1.get())
            o_no = str(tb_9.get())
            df_hst = pandas.read_sql(sql=text('SELECT * FROM t_material_order.material_order_manual_hst'), con=engine.connect())
            if parts_no != "":
                df_hst = df_hst[(df_hst['parts_no'].str.contains(parts_no))]
            if o_no != "":
                df_hst = df_hst[(df_hst['material_code'].str.contains(o_no))]
            df_hst = df_hst.sort_values(by=['material_code', 'deadline'], ascending=[True, True]).fillna("")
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
            parts_no = str(tb_1.get())
            o_no = str(tb_9.get())
            df_hst = pandas.read_sql(sql=text('SELECT * FROM t_material_order.material_order_manual_hst'), con=engine.connect())
            out_time = ""
            if parts_no != "":
                df_hst = df_hst[(df_hst['parts_no'].str.contains(parts_no))]
                out_time += "_" + str(parts_no)
            if o_no != "":
                df_hst = df_hst[(df_hst['material_code'].str.contains(o_no))]
                out_time += "_" + str(o_no)
            df_hst = df_hst.sort_values(by=['material_code', 'deadline'], ascending=[True, True]).fillna("")
            df_hst.drop(columns=['id'], inplace=True)
            Array1 = df_hst.values.tolist()
            col_l = ["宛先_御中", "宛先名", "納品場所", "注文番号", "部品番号", "材料コード", "材質", "サイズ", "枚数", "重量", "納期",
                     "備考", "処理者", "処理日"]
            wb = openpyxl.Workbook()
            ws = wb.create_sheet(index=0, title="export")
            for i, c in enumerate(col_l):
                ws.cell(row=1, column=1 + i).value = c
            for y, row in enumerate(Array1):
                for x, cell in enumerate(row):
                    ws.cell(row=2 + y, column=1 + x, value=Array1[y][x])
            IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
            Save_file1 = tkinter.filedialog.asksaveasfilename(initialfile="材料注文書依頼履歴" + str(out_time), initialdir=IDir,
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
    sub_win_2.title("材料注文書依頼履歴_表示")
    sub_win_2.geometry("1350x700")
    sub_frm_2 = ttk.Frame(sub_win_2)
    sub_frm_2.place(x=0, y=0, width=1350, height=700)
    l_tree = ["ID", "宛先_御中", "宛先名", "納品場所", "注文番号", "部品番号", "材料コード", "材質", "サイズ", "枚数", "重量", "納期",
              "備考", "処理者", "処理日"]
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
    tree.place(x=10, y=50, height=640, width=1330)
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
    lb_l_1 = ["宛先_御中", "宛先名", "納品場所", "注文番号", "部品番号", "材料コード", "材質", "サイズ", "枚数", "重量", "納期", "備考",
              "処理者", "処理日"]
    sub_win_3 = tkinter.Tk()
    sub_win_3.title("材料注文書依頼履歴_編集")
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
    lb_1 = ttk.Label(sub_frm_2, text="部品番号", font=("", 15))
    lb_1.place(x=10, y=10, width=100, height=30, anchor=tkinter.NW)
    tb_1 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_1.place(x=120, y=10, width=140, height=30, anchor=tkinter.NW)

    lb_10 = ttk.Label(sub_frm_2, text="材料コード", font=("", 15))
    lb_10.place(x=280, y=10, width=120, height=30, anchor=tkinter.NW)
    tb_9 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_9.place(x=410, y=10, width=100, height=30, anchor=tkinter.NW)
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