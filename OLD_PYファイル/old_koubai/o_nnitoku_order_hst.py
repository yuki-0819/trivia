import os
import io
import datetime
import time
import getpass
import socket
import tkinter
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
import tkinter.filedialog
import tkinter.simpledialog as simpledialog
import openpyxl
import psycopg2
from psycopg2 import extras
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
                col_l = ["order_number", "parts_no", "material_cd", "material_colour", "plate_thickness", "width",
                         "length", "quantity", "deadline_1", "deadline_2", "place_of_delivery", "remarks",
                         "processor", "processing_date", "quantity_change", "deadline_change"]
                PGDB = psycopg2.connect(parameter)
                Cur = PGDB.cursor()
                item = tree.focus()
                values = tree.item(item, "values")
                no = values[0]
                dt = datetime.datetime.now()
                try:
                    for i, r in enumerate(tb_l):
                        if col_l[i] == "plate_thickness" or col_l[i] == "width" or col_l[i] == "quantity" or col_l[i] == "quantity_change":
                            if r.get() != "":
                                Cur.execute(f'update t_material_order.order_hst_nnitoku set {col_l[i]} = %s where order_number = %s;',
                                            (float(r.get()), no,))
                            else:
                                Cur.execute(f'update t_material_order.order_hst_nnitoku set {col_l[i]} = %s where order_number = %s;',
                                            (None, no,))
                        elif col_l[i] == "processor":
                            Cur.execute(f'update t_material_order.order_hst_nnitoku set {col_l[i]} = %s where order_number = %s;',
                                        (getpass.getuser(), no,))
                        elif col_l[i] == "processing_date":
                            Cur.execute(f'update t_material_order.order_hst_nnitoku set {col_l[i]} = %s where order_number = %s;',
                                        (dt, no,))
                        else:
                            if r.get() != "":
                                Cur.execute(f'update t_material_order.order_hst_nnitoku set {col_l[i]} = %s where order_number = %s;',
                                            (r.get(), no,))
                            else:
                                Cur.execute(f'update t_material_order.order_hst_nnitoku set {col_l[i]} = %s where order_number = %s;',
                                            (None, no,))
                    PGDB.commit()
                    # システム注文履歴修正
                    df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.order_hst_nnitoku'), con=engine.connect())
                    df = df[(df['processing_date'] == dt)].fillna("")
                    col_l_1 = ["order_number", "parts_no", "material_cd", "material_colour", "plate_thickness",
                               "width", "length", "quantity", "deadline_1", "place_of_delivery", "quantity_change",
                               "deadline_change", "remarks", "processor", "processing_date"]
                    col_l_2 = ["order_no", "parts_no", "material_code", "standard", "thickness", "width", "length",
                               "quantity", "deadline", "delivery_destination", "quantity_change", "deadline_change",
                               "remarks", "processor", "processing_date"]
                    table_name = 't_material_order.order_hst'
                    for r in df.itertuples():
                        id = "alm_" + str(r.id)
                        for i, c in enumerate(col_l_1):
                            if c == "deadline" or c == "deadline_change":
                                if getattr(r, c) != "":
                                    Cur.execute(f'update {table_name} set {col_l_2[i]} = %s where order_id = %s;',
                                                (getattr(r, c), id,))
                                else:
                                    Cur.execute(f'update {table_name} set {col_l_2[i]} = %s where order_id = %s;',
                                                (None, id,))
                            elif c == "quantity" or c == "quantity_change":
                                if getattr(r, c) != "":
                                    Cur.execute(f'update {table_name} set {col_l_2[i]} = %s where order_id = %s;',
                                                (int(float(getattr(r, c))), id,))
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
                    if tb_1.get() != "":
                        y_s = int(tb_1.get())
                    else:
                        y_s = ""
                    if tb_2.get() != "":
                        y_e = int(tb_2.get())
                    else:
                        y_e = ""
                    o_no = tb_4.get()
                    code = cb_5.get()
                    parts = tb_6.get()
                    mtrl_code = tb_7.get()
                    mtrl = tb_8.get()
                    thic = tb_9.get()
                    wid = tb_10.get()
                    leng = tb_11.get()
                    if tb_12.get() != "":
                        y_s_2 = int(tb_12.get())
                    else:
                        y_s_2 = ""
                    if tb_13.get() != "":
                        y_e_2 = int(tb_13.get())
                    else:
                        y_e_2 = ""
                    df_hst = pd.read_sql(sql=text('SELECT * FROM t_material_order.order_hst_nnitoku'),
                                         con=engine.connect())
                    df_hst = df_hst.fillna("")
                    if o_no != "":
                        df_hst = df_hst[(df_hst['order_number'].str.contains(o_no))]
                    if code != "":
                        df_hst = df_hst[(df_hst['place_of_delivery'] == str(code))]
                    if parts != "":
                        df_hst = df_hst[(df_hst['parts_no'].str.contains(parts))]
                    if mtrl_code != "":
                        df_hst = df_hst[(df_hst['material_cd'].str.contains(mtrl_code))]
                    if mtrl != "":
                        df_hst = df_hst[(df_hst['material_colour'].str.contains(mtrl))]
                    if thic != "":
                        df_hst = df_hst[(df_hst['plate_thickness'] == str(thic))]
                    if wid != "":
                        df_hst = df_hst[(df_hst['width'] == str(wid))]
                    if leng != "":
                        df_hst = df_hst[(df_hst['length'] == str(leng))]
                    if y_s != "" and y_e != "":
                        dt_s = datetime.date(int(str(y_s)[0:4]), int(str(y_s)[4:6]), int(str(y_s)[6:8]))
                        dt_e = datetime.date(int(str(y_e)[0:4]), int(str(y_e)[4:6]), int(str(y_e)[6:8]))
                        df_hst = df_hst[(df_hst['deadline_1'] >= dt_s) & (df_hst['deadline_1'] <= dt_e)]
                    if y_s_2 != "" and y_e_2 != "":
                        dt_s = datetime.date(int(str(y_s_2)[0:4]), int(str(y_s_2)[4:6]), int(str(y_s_2)[6:8]))
                        dt_e = datetime.date(int(str(y_e_2)[0:4]), int(str(y_e_2)[4:6]), int(str(y_e_2)[6:8]))
                        df_hst = df_hst[(df_hst['deadline_2'] >= dt_s) & (df_hst['deadline_2'] <= dt_e)]
                    df_hst = df_hst.drop('id', axis=1).sort_values(by=['order_number', 'deadline_1'],
                                                                   ascending=[True, True])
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
                    Cur.close()
                    PGDB.close()
                    sub_win_3.destroy()
                    mes.delete(0, tk.END)
                    mes.insert(0, "修正完了です")
                except Exception as ex:
                    messagebox.showinfo("エラー", "修正中にエラーが発生しました。\n修正内容を確認してください。\n" + str(ex))
                    Cur.close()
                    PGDB.close()
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # 検索
        def btn2_click():
            try:
                mes.delete(0, tk.END)
                mes.insert(0, "検索処理中です")
                if tb_1.get() != "":
                    y_s = int(tb_1.get())
                else:
                    y_s = ""
                if tb_2.get() != "":
                    y_e = int(tb_2.get())
                else:
                    y_e = ""
                o_no = tb_4.get()
                code = cb_5.get()
                parts = tb_6.get()
                mtrl_code = tb_7.get()
                mtrl = tb_8.get()
                thic = tb_9.get()
                wid = tb_10.get()
                leng = tb_11.get()
                if tb_12.get() != "":
                    y_s_2 = int(tb_12.get())
                else:
                    y_s_2 = ""
                if tb_13.get() != "":
                    y_e_2 = int(tb_13.get())
                else:
                    y_e_2 = ""
                df_hst = pd.read_sql(sql=text('SELECT * FROM t_material_order.order_hst_nnitoku'), con=engine.connect())
                df_hst = df_hst.fillna("")
                if o_no != "":
                    df_hst = df_hst[(df_hst['order_number'].str.contains(o_no))]
                if code != "":
                    df_hst = df_hst[(df_hst['place_of_delivery'] == str(code))]
                if parts != "":
                    df_hst = df_hst[(df_hst['parts_no'].str.contains(parts))]
                if mtrl_code != "":
                    df_hst = df_hst[(df_hst['material_cd'].str.contains(mtrl_code))]
                if mtrl != "":
                    df_hst = df_hst[(df_hst['material_colour'].str.contains(mtrl))]
                if thic != "":
                    df_hst = df_hst[(df_hst['plate_thickness'] == str(thic))]
                if wid != "":
                    df_hst = df_hst[(df_hst['width'] == str(wid))]
                if leng != "":
                    df_hst = df_hst[(df_hst['length'] == str(leng))]
                if y_s != "" and y_e != "":
                    dt_s = datetime.date(int(str(y_s)[0:4]), int(str(y_s)[4:6]), int(str(y_s)[6:8]))
                    dt_e = datetime.date(int(str(y_e)[0:4]), int(str(y_e)[4:6]), int(str(y_e)[6:8]))
                    df_hst = df_hst[(df_hst['deadline_1'] >= dt_s) & (df_hst['deadline_1'] <= dt_e)]
                if y_s_2 != "" and y_e_2 != "":
                    dt_s = datetime.date(int(str(y_s_2)[0:4]), int(str(y_s_2)[4:6]), int(str(y_s_2)[6:8]))
                    dt_e = datetime.date(int(str(y_e_2)[0:4]), int(str(y_e_2)[4:6]), int(str(y_e_2)[6:8]))
                    df_hst = df_hst[(df_hst['deadline_2'] >= dt_s) & (df_hst['deadline_2'] <= dt_e)]
                df_hst = df_hst.drop('id', axis=1).sort_values(by=['order_number', 'deadline_1'], ascending=[True, True])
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
                Save_file1 = tkinter.filedialog.asksaveasfilename(initialfile="日特材発注履歴", initialdir=IDir,
                                                                  title="保存箇所選択", filetypes=[("Excelファイル", "*.xlsx")])
                if len(Save_file1) == 0:
                    wb.close()
                    mes.delete(0, tk.END)
                    mes.insert(0, "出力を中断しました")
                    return
                if tb_1.get() != "":
                    y_s = int(tb_1.get())
                else:
                    y_s = ""
                if tb_2.get() != "":
                    y_e = int(tb_2.get())
                else:
                    y_e = ""
                o_no = tb_4.get()
                code = cb_5.get()
                parts = tb_6.get()
                mtrl_code = tb_7.get()
                mtrl = tb_8.get()
                thic = tb_9.get()
                wid = tb_10.get()
                leng = tb_11.get()
                if tb_12.get() != "":
                    y_s_2 = int(tb_12.get())
                else:
                    y_s_2 = ""
                if tb_13.get() != "":
                    y_e_2 = int(tb_13.get())
                else:
                    y_e_2 = ""
                df_hst = pd.read_sql(sql=text('SELECT * FROM t_material_order.order_hst_nnitoku'), con=engine.connect())
                df_hst = df_hst.fillna("")
                if o_no != "":
                    df_hst = df_hst[(df_hst['order_number'].str.contains(o_no))]
                if code != "":
                    df_hst = df_hst[(df_hst['place_of_delivery'] == str(code))]
                if parts != "":
                    df_hst = df_hst[(df_hst['parts_no'].str.contains(parts))]
                if mtrl_code != "":
                    df_hst = df_hst[(df_hst['material_cd'].str.contains(mtrl_code))]
                if mtrl != "":
                    df_hst = df_hst[(df_hst['material_colour'].str.contains(mtrl))]
                if thic != "":
                    df_hst = df_hst[(df_hst['plate_thickness'] == str(thic))]
                if wid != "":
                    df_hst = df_hst[(df_hst['width'] == str(wid))]
                if leng != "":
                    df_hst = df_hst[(df_hst['length'] == str(leng))]
                if y_s != "" and y_e != "":
                    dt_s = datetime.date(int(str(y_s)[0:4]), int(str(y_s)[4:6]), int(str(y_s)[6:8]))
                    dt_e = datetime.date(int(str(y_e)[0:4]), int(str(y_e)[4:6]), int(str(y_e)[6:8]))
                    df_hst = df_hst[(df_hst['deadline_1'] >= dt_s) & (df_hst['deadline_1'] <= dt_e)]
                if y_s_2 != "" and y_e_2 != "":
                    dt_s = datetime.date(int(str(y_s_2)[0:4]), int(str(y_s_2)[4:6]), int(str(y_s_2)[6:8]))
                    dt_e = datetime.date(int(str(y_e_2)[0:4]), int(str(y_e_2)[4:6]), int(str(y_e_2)[6:8]))
                    df_hst = df_hst[(df_hst['deadline_2'] >= dt_s) & (df_hst['deadline_2'] <= dt_e)]
                df_hst = df_hst.drop('id', axis=1).sort_values(by=['order_number', 'deadline_1'],
                                                               ascending=[True, True])
                array1 = df_hst.values.tolist()
                col_l = ["注文番号", "部品番号", "材料CD", "材質", "板厚", "幅", "長さ", "数量", "納期_1", "納期_2", "納入場所",
                         "備考", "処理者", "処理日", "変更数量", "変更納期"]
                ws = wb.create_sheet(index=0, title="export")
                for i, c in enumerate(col_l):
                    ws.cell(row=1, column=1 + i).value = c
                for y, row in enumerate(array1):
                    for x, cell in enumerate(row):
                        ws.cell(row=2 + y, column=1 + x, value=array1[y][x])
                Save = Save_file1 + ".xlsx"
                wb.save(Save)
                wb.close()
                mes.delete(0, tk.END)
                mes.insert(0, "出力を完了しました")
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
                # 修正入力画面
                global tb_l
                tb_l = []
                lb_l_1 = ["注文番号", "部品番号", "材料CD", "材質", "板厚", "幅", "長さ", "数量", "納期_1", "納期_2", "納入場所",
                          "備考", "処理者", "処理日", "変更数量", "変更納期"]
                global sub_win_3
                sub_win_3 = tkinter.Tk()
                sub_win_3.title("日特材発注履歴_編集")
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
        sub_win_2.title("日特材発注履歴_一覧")
        sub_win_2.geometry("1350x700")
        sub_frm_2 = ttk.Frame(sub_win_2)
        sub_frm_2.place(x=0, y=0, width=1350, height=700)
        l_tree = ["注文番号", "部品番号", "材料CD", "材質", "板厚", "幅", "長さ", "数量", "納期_1", "納期_2", "納入場所", "備考",
                  "処理者", "処理日", "変更数量", "変更納期"]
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
        tree.place(x=10, y=150, height=500, width=1330)
        scroll = tkinter.Scrollbar(tree, orient=tkinter.VERTICAL, command=tree.yview)
        scroll.pack(side=tkinter.RIGHT, fill="y")
        tree["yscrollcommand"] = scroll.set
        scroll2 = tkinter.Scrollbar(tree, orient=tkinter.HORIZONTAL, command=tree.xview)
        scroll2.pack(side=tkinter.BOTTOM, fill="x")
        tree["xscrollcommand"] = scroll2.set
        # ツリーでアイテムが選択されたときにon_select関数を呼び出すように設定
        #tree.bind("<<TreeviewSelect>>", on_select)
        tree.bind("<Double-1>", on_select)
        lb_6 = ttk.Label(sub_frm_2, text="部品番号", font=("", 15))
        lb_6.place(x=10, y=10, width=80, height=30, anchor=tkinter.NW)
        tb_6 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_6.place(x=100, y=10, width=150, height=30, anchor=tkinter.NW)
        lb_7 = ttk.Label(sub_frm_2, text="材料コード", font=("", 15))
        lb_7.place(x=270, y=10, width=100, height=30, anchor=tkinter.NW)
        tb_7 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_7.place(x=380, y=10, width=120, height=30, anchor=tkinter.NW)
        lb_8 = ttk.Label(sub_frm_2, text="材質", font=("", 15))
        lb_8.place(x=520, y=10, width=50, height=30, anchor=tkinter.NW)
        tb_8 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_8.place(x=580, y=10, width=200, height=30, anchor=tkinter.NW)
        lb_9 = ttk.Label(sub_frm_2, text="板厚", font=("", 15))
        lb_9.place(x=800, y=10, width=50, height=30, anchor=tkinter.NW)
        tb_9 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_9.place(x=860, y=10, width=50, height=30, anchor=tkinter.NW)
        lb_10 = ttk.Label(sub_frm_2, text="巾", font=("", 15))
        lb_10.place(x=930, y=10, width=30, height=30, anchor=tkinter.NW)
        tb_10 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_10.place(x=970, y=10, width=50, height=30, anchor=tkinter.NW)
        lb_11 = ttk.Label(sub_frm_2, text="長さ", font=("", 15))
        lb_11.place(x=1040, y=10, width=50, height=30, anchor=tkinter.NW)
        tb_11 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_11.place(x=1100, y=10, width=50, height=30, anchor=tkinter.NW)
        lb_1 = ttk.Label(sub_frm_2, text="納期_1", font=("", 15))
        lb_1.place(x=10, y=50, width=70, height=30, anchor=tkinter.NW)
        tb_1 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_1.place(x=90, y=50, width=140, height=30, anchor=tkinter.NW)
        lb_2 = ttk.Label(sub_frm_2, text="～", font=("", 15))
        lb_2.place(x=240, y=50, width=30, height=30, anchor=tkinter.NW)
        tb_2 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_2.place(x=280, y=50, width=140, height=30, anchor=tkinter.NW)
        lb_3 = ttk.Label(sub_frm_2, text="（YYYYMMDD）", font=("", 12))
        lb_3.place(x=430, y=50, width=120, height=30, anchor=tkinter.NW)
        lb_12 = ttk.Label(sub_frm_2, text="納期_2", font=("", 15))
        lb_12.place(x=570, y=50, width=70, height=30, anchor=tkinter.NW)
        tb_12 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_12.place(x=650, y=50, width=140, height=30, anchor=tkinter.NW)
        lb_13 = ttk.Label(sub_frm_2, text="～", font=("", 15))
        lb_13.place(x=800, y=50, width=30, height=30, anchor=tkinter.NW)
        tb_13 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_13.place(x=840, y=50, width=140, height=30, anchor=tkinter.NW)
        lb_14 = ttk.Label(sub_frm_2, text="（YYYYMMDD）", font=("", 12))
        lb_14.place(x=990, y=50, width=120, height=30, anchor=tkinter.NW)
        lb_4 = ttk.Label(sub_frm_2, text="注文番号", font=("", 15))
        lb_4.place(x=10, y=90, width=90, height=30, anchor=tkinter.NW)
        tb_4 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_4.place(x=110, y=90, width=100, height=30, anchor=tkinter.NW)
        lb_5 = ttk.Label(sub_frm_2, text="納入場所", font=("", 15))
        lb_5.place(x=230, y=90, width=100, height=30, anchor=tkinter.NW)
        PGDB = psycopg2.connect(parameter)
        Cur = PGDB.cursor()
        ct_5 = tkinter.StringVar()
        cb_5 = ttk.Combobox(sub_frm_2, textvariable=ct_5, font=("", 15))
        Cur.execute("select place_of_delivery from t_material_order.order_hst_nnitoku order by place_of_delivery asc")
        cb_5['values'] = sorted(list(set(Cur)))
        cb_5.bind('<<ComboboxSelected>>')
        cb_5.place(x=340, y=90, width=200, height=30, anchor=tkinter.NW)
        Cur.close()
        PGDB.close()
        sub_btn2 = ttk.Button(sub_frm_2, text="検索", width=100, command=btn2_click)
        sub_btn2.place(x=1170, y=10, width=60, height=30, anchor=tkinter.NW)
        sub_btn3 = ttk.Button(sub_frm_2, text="出力", width=100, command=btn3_click)
        sub_btn3.place(x=1250, y=10, width=60, height=30, anchor=tkinter.NW)
        sub_win_2.columnconfigure(0, weight=1)
        sub_win_2.rowconfigure(0, weight=1)
        sub_frm_2.columnconfigure(1, weight=1)
        sub_win_2.protocol("WM_DELETE_WINDOW", click_close)
        sub_win_2.resizable(False, False)
        mes = ttk.Entry(sub_frm_2, font=("", 15))
        mes.place(x=20, y=650, width=1300, height=30, anchor=tkinter.NW)
        sub_win_2.mainloop()
    except Exception as ex:
        from program import p_error_proc
        p_error_proc.open(ex)
