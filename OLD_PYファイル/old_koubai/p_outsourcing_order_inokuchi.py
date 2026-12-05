import os
import shutil
import io
import csv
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
import pandas
import pandas as pd
import numpy
from sqlalchemy import create_engine, text
from sqlalchemy.pool import NullPool
from sqlalchemy.orm.session import sessionmaker

from program import p_db_conn


def open():
    # DB接続
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y, engine_kp01_a = p_db_conn.open()

    # 追加
    def btn1_click():
        try:
            mes.delete(0, tk.END)
            mes.insert(0, "内容追加中です")
            t_l = []
            for r in tb_l:
                t_l.append(r.get())
            t_l.append(getpass.getuser())
            t_l.append(datetime.datetime.now())
            t_l.append("未確認")
            if t_l[0] == "" or t_l[1] == "" or t_l[2] == "" or t_l[3] == "" or t_l[4] == "" or t_l[5] == "":
                mes.delete(0, tk.END)
                mes.insert(0, "エラー発生　　入力されていない項目があります")
                return
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            col_l = ["material_code", "parts_no", "deadline", "delivery_code", "quantity", "unit", "orderer",
                     "returnable_box_code", "remarks", "processor", "processing_date", "content_check",
                     "order_number"]
            table_name = "t_material_order.outsourcing_order_list"
            sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
            ans_l = []
            for i, row in enumerate(t_l):
                if i == 3:
                    t_name = 'm_code.try_outsourcing_code'
                    df = pd.read_sql(sql=text(f'SELECT * FROM {t_name}'), con=engine.connect())
                    df = df[(df['suppliers_name'] == row)]
                    for r in df.itertuples():
                        ans_l.append(r.try_delivery_destination_code)
                        break
                elif i == 7:
                    t_name = 'm_login.returnable_box_code'
                    df = pd.read_sql(sql=text(f'SELECT * FROM {t_name}'), con=engine.connect())
                    df = df[(df['id_name'] == row)]
                    for r in df.itertuples():
                        ans_l.append(r.process_code)
                        break
                else:
                    ans_l.append(row)
            # 注文番号付与
            dt = datetime.date.today()
            year = dt.strftime('%Y')[2:4]
            month = dt.strftime('%m')
            order = "GIN" + str(year) + str(month)
            df = pd.read_sql(sql=text('SELECT * FROM t_material_order.outsourcing_order_list'), con=engine.connect())
            df = df.fillna("")
            df['order_year_month'] = df['order_number'].str.slice(0, 7)
            df = df[(df['order_year_month'] == order)].sort_values(by=['order_number'], ascending=[False])
            if df.empty:
                df = pd.read_sql(sql=text('SELECT * FROM t_material_order.add_material_hst'), con=engine.connect())
                df['order_year_month'] = df['order_number'].str.slice(0, 7)
                df = df[(df['order_year_month'] == order)].sort_values(by=['order_number'], ascending=[False])
                if df.empty:
                    ans_l.append(order + "001")
                else:
                    df = df.fillna("").sort_values(by=['order_number'], ascending=[False])
                    no = ""
                    for r in df.itertuples():
                        no = r.order_number
                        break
                    no = int(no[7:10])
                    if no < 9:
                        ans_l.append(order + "00" + str(no + 1))
                    elif no < 99:
                        ans_l.append(order + "0" + str(no + 1))
                    else:
                        ans_l.append(order + str(no + 1))
            else:
                df = df.fillna("").sort_values(by=['order_number'], ascending=[False])
                no = ""
                for r in df.itertuples():
                    no = r.order_number
                    break
                no = int(no[7:10])
                if no < 9:
                    ans_l.append(order + "00" + str(no + 1))
                elif no < 99:
                    ans_l.append(order + "0" + str(no + 1))
                else:
                    ans_l.append(order + str(no + 1))
            Cur.execute(sql, ans_l)
            PGDB.commit()
            Cur.close()
            PGDB.close()
            df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.outsourcing_order_list'), con=engine.connect())
            df = df[["id", "order_number", "material_code", "parts_no", "deadline", "delivery_code", "quantity", "unit",
                     "orderer", "returnable_box_code", "remarks", "processor", "processing_date",
                     "content_check"]].copy()
            df = df[(df['orderer'] == "井口鉄工所")]
            df = df.sort_values(by=["id"], ascending=[True])
            tree.delete(*tree.get_children())
            i = 0
            for r in df.itertuples(index=False):
                tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                if i & 1:
                    tree.tag_configure(i, background="#CCFFFF")
                i = i + 1
            mes.delete(0, tk.END)
            mes.insert(0, "追加完了しました")
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 修正
    def btn2_click():
        try:
            mes.delete(0, tk.END)
            mes.insert(0, "内容修正中です")
            table_name = "t_material_order.outsourcing_order_list"
            col_l = ["material_code", "parts_no", "deadline", "delivery_code", "quantity", "unit", "orderer",
                     "returnable_box_code", "remarks", "processor", "processing_date"]
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            item = tree.focus()
            values = tree.item(item, "values")
            values = list(values)
            id = values[0]
            for i, r in enumerate(tb_l):
                if i == 3:
                    t_name = 'm_code.try_outsourcing_code'
                    df = pd.read_sql(sql=text(f'SELECT * FROM {t_name}'), con=engine.connect())
                    df = df[(df['suppliers_name'] == r.get())]
                    for row in df.itertuples():
                        Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;',
                                    (row.try_delivery_destination_code, id,))
                        break
                elif i == 7:
                    t_name = 'm_login.returnable_box_code'
                    df = pd.read_sql(sql=text(f'SELECT * FROM {t_name}'), con=engine.connect())
                    df = df[(df['id_name'] == r.get())]
                    for row in df.itertuples():
                        Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;',
                                    (row.process_code, id,))
                        break
                else:
                    Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (r.get(), id,))
            PGDB.commit()
            Cur.close()
            PGDB.close()
            df = pandas.read_sql(sql=text(f'SELECT * FROM {table_name}'), con=engine.connect())
            df = df[["id", "order_number", "material_code", "parts_no", "deadline", "delivery_code", "quantity", "unit",
                     "orderer", "returnable_box_code", "remarks", "processor", "processing_date",
                     "content_check"]].copy()
            df = df[(df['orderer'] == "井口鉄工所")]
            df = df.sort_values(by=["id"], ascending=[True])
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
            mes.delete(0, tk.END)
            mes.insert(0, "修正完了しました")
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 削除
    def btn3_click():
        try:
            mes.delete(0, tk.END)
            mes.insert(0, "内容削除中です")
            item = tree.focus()
            if item == "":
                return
            values = tree.item(item, "values")
            values = list(values)
            Answer1 = messagebox.askyesno("確認", "選択されている番号を削除しますが、よろしいですか？")
            if Answer1 is False:
                mes.delete(0, tk.END)
                mes.insert(0, "削除キャンセルしました")
                return
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            Cur.execute("delete from t_material_order.outsourcing_order_list where id = %s;", (values[0],))
            PGDB.commit()
            Cur.close()
            PGDB.close()
            df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.outsourcing_order_list'), con=engine.connect())
            df = df[["id", "order_number", "material_code", "parts_no", "deadline", "delivery_code", "quantity", "unit",
                     "orderer", "returnable_box_code", "remarks", "processor", "processing_date",
                     "content_check"]].copy()
            df = df[(df['orderer'] == "井口鉄工所")]
            df = df.sort_values(by=["id"], ascending=[True])
            tree.delete(*tree.get_children())
            i = 0
            for r in df.itertuples(index=False):
                tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                if i & 1:
                    tree.tag_configure(i, background="#CCFFFF")
                i = i + 1
            mes.delete(0, tk.END)
            mes.insert(0, "削除完了しました")
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # インポート
    def btn4_click():
        try:
            IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
            open_file = tkinter.filedialog.askopenfilename(initialfile="", initialdir=IDir, title="ファイル選択",
                                                           filetypes=[("XLSXファイル", "*.xlsx")])
            if len(open_file) == 0:
                return
            login_name = getpass.getuser()
            try:
                df = pandas.read_excel(open_file, sheet_name='inport', header=0, engine='openpyxl',
                                       dtype={0: str, 1: str, 2: str, 3: str, 4: float, 5: str, 6: str}, ).fillna("")
            except Exception as ex:
                messagebox.showinfo("エラー",
                                    "インポート中にエラーが発生しました。\n取込に選択したデータを確認してください。\n(" + str(
                                        ex) + ")")
                return
            col_l = ["material_code", "parts_no", "deadline", "delivery_code", "quantity", "unit", "remarks"]
            for i, r in enumerate(col_l):
                df.columns.values[i] = r
            df['orderer'] = pandas.Series(dtype='str')
            df['returnable_box_code'] = pandas.Series(dtype='int')
            df['processor'] = pandas.Series(dtype='str')
            df['processing_date'] = pandas.Series(dtype='str')
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            col_l = ["material_code", "parts_no", "deadline", "delivery_code", "quantity", "unit", "orderer",
                     "returnable_box_code", "remarks", "processor", "processing_date", "content_check", "order_number"]
            table_name = "t_material_order.outsourcing_order_list"
            sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
            for r in df.itertuples():
                ans_l = []
                for c in col_l:
                    if c == "orderer":
                        ans_l.append("井口鉄工所")
                    elif c == "delivery_code":
                        ans_l.append("R2")
                    elif c == "returnable_box_code":
                        ans_l.append(int(1))
                    elif c == "processor":
                        ans_l.append(login_name)
                    elif c == "processing_date":
                        ans_l.append(datetime.datetime.now())
                    elif c == "content_check":
                        ans_l.append("未確認")
                    else:
                        ans_l.append(getattr(r, c))
                # 注文番号付与
                dt = datetime.date.today()
                year = dt.strftime('%Y')[2:4]
                month = dt.strftime('%m')
                order = "GHM" + str(year) + str(month)
                df = pd.read_sql(sql=text('SELECT * FROM t_material_order.outsourcing_order_list'),
                                 con=engine.connect())
                df = df.fillna("")
                df['order_year_month'] = df['order_number'].str.slice(0, 7)
                df = df[(df['order_year_month'] == order)].sort_values(by=['order_number'], ascending=[False])
                if df.empty:
                    df = pd.read_sql(sql=text('SELECT * FROM t_material_order.add_material_hst'), con=engine.connect())
                    df['order_year_month'] = df['order_number'].str.slice(0, 7)
                    df = df[(df['order_year_month'] == order)].sort_values(by=['order_number'], ascending=[False])
                    if df.empty:
                        ans_l.append(order + "001")
                    else:
                        df = df.fillna("").sort_values(by=['order_number'], ascending=[False])
                        no = ""
                        for r in df.itertuples():
                            no = r.order_number
                            break
                        no = int(no[7:10])
                        if no < 9:
                            ans_l.append(order + "00" + str(no + 1))
                        elif no < 99:
                            ans_l.append(order + "0" + str(no + 1))
                        else:
                            ans_l.append(order + str(no + 1))
                else:
                    df = df.fillna("").sort_values(by=['order_number'], ascending=[False])
                    no = ""
                    for r in df.itertuples():
                        no = r.order_number
                        break
                    no = int(no[7:10])
                    if no < 9:
                        ans_l.append(order + "00" + str(no + 1))
                    elif no < 99:
                        ans_l.append(order + "0" + str(no + 1))
                    else:
                        ans_l.append(order + str(no + 1))
                Cur.execute(sql, ans_l)
            PGDB.commit()
            Cur.close()
            PGDB.close()
            df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.outsourcing_order_list'), con=engine.connect())
            df = df[["id", "order_number", "material_code", "parts_no", "deadline", "delivery_code", "quantity", "unit",
                     "orderer", "returnable_box_code", "remarks", "processor", "processing_date",
                     "content_check"]].copy()
            df = df[(df['orderer'] == "井口鉄工所")]
            df = df.sort_values(by=["id"], ascending=[True])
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

    # フォーマットダウンロード
    def btn5_click():
        try:
            file_path = os.getcwd() + r'\program\form\outsourcing_order_list.xlsx'
            copy_file_path = filedialog.asksaveasfilename(initialfile="材料払出予定リスト", defaultextension=".xlsx",
                                                          filetypes=[("XLSX files", "*.xlsx")])
            if copy_file_path != "":
                shutil.copy(file_path, copy_file_path)
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

        # 情報取得

    def btn6_click():
        try:
            if tb_l[0].get() == "":
                return
            mes.delete(0, tk.END)
            mes.insert(0, "情報取得中です")
            df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.add_material_hst'), con=engine.connect())
            df = df[(df['material_code'] == str(tb_l[0].get()))].sort_values('deadline', ascending=True)
            if df.empty:
                return
            col_l = ["material_code", "parts_no", "deadline", "delivery_code", "quantity", "unit", "orderer",
                     "returnable_box_code"]
            for i, r in enumerate(col_l):
                if i == 0 or i == 2 or i == 6 or i == 7:
                    continue
                value = df[r].tail(1).values[0]
                if i == 3:
                    t_name = 'm_code.try_outsourcing_code'
                    df_name = pd.read_sql(sql=text(f'SELECT * FROM {t_name}'), con=engine.connect())
                    df_name = df_name[(df_name['try_delivery_destination_code'] == value)]
                    for row in df_name.itertuples():
                        tb_l[i].delete(0, tk.END)
                        tb_l[i].insert(0, row.suppliers_name)
                        break
                else:
                    tb_l[i].delete(0, tk.END)
                    tb_l[i].insert(0, value)
            mes.delete(0, tk.END)
            mes.insert(0, "情報取得完了しました")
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
            del values[0]
            # 値をテキストボックスにセット
            for i, r in enumerate(tb_l):
                if i == 7:
                    t_name = 'm_login.returnable_box_code'
                    df = pd.read_sql(sql=text(f'SELECT * FROM {t_name}'), con=engine.connect())
                    df = df[(df['process_code'] == values[i])]
                    for row in df.itertuples():
                        r.delete(0, tk.END)
                        r.insert(0, row.id_name)
                        break
                elif i == 3:
                    t_name = 'm_code.try_outsourcing_code'
                    df = pd.read_sql(sql=text(f'SELECT * FROM {t_name}'), con=engine.connect())
                    df = df[(df['try_delivery_destination_code'] == values[i])]
                    for row in df.itertuples():
                        r.delete(0, tk.END)
                        r.insert(0, row.suppliers_name)
                        break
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

    # 確認画面
    sub_win_2 = tkinter.Tk()
    sub_win_2.title("月間発注_外注_井口鉄工所")
    sub_win_2.geometry("1350x700")
    sub_frm_2 = ttk.Frame(sub_win_2)
    sub_frm_2.place(x=0, y=0, width=1350, height=700)
    l_tree = ["ID", "注文番号", "材料コード", "部品番号", "納期", "納入先", "数量", "単位", "注文元", "通い箱ログイン", "備考",
              "処理者", "処理日", "確認"]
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
    tree.place(x=10, y=50, height=450, width=1330, )
    scroll = tkinter.Scrollbar(tree, orient=tkinter.VERTICAL, command=tree.yview)
    scroll.pack(side=tkinter.RIGHT, fill="y")
    tree["yscrollcommand"] = scroll.set
    scroll2 = tkinter.Scrollbar(tree, orient=tkinter.HORIZONTAL, command=tree.xview)
    scroll2.pack(side=tkinter.BOTTOM, fill="x")
    tree["xscrollcommand"] = scroll2.set
    # ツリーでアイテムが選択されたときにon_select関数を呼び出すように設定
    tree.bind("<<TreeviewSelect>>", on_select)
    sub_btn1 = ttk.Button(sub_frm_2, text="追加", width=100, command=btn1_click)
    sub_btn1.place(x=1050, y=610, width=80, height=30, anchor=tkinter.NW)
    sub_btn2 = ttk.Button(sub_frm_2, text="修正", width=100, command=btn2_click)
    sub_btn2.place(x=1140, y=610, width=80, height=30, anchor=tkinter.NW)
    sub_btn3 = ttk.Button(sub_frm_2, text="削除", width=100, command=btn3_click)
    sub_btn3.place(x=1230, y=610, width=80, height=30, anchor=tkinter.NW)
    sub_btn4 = ttk.Button(sub_frm_2, text="インポート", width=100, command=btn4_click)
    sub_btn4.place(x=1130, y=10, width=80, height=30, anchor=tkinter.NW)
    sub_btn5 = ttk.Button(sub_frm_2, text="フォーマット", width=100, command=btn5_click)
    sub_btn5.place(x=1040, y=10, width=80, height=30, anchor=tkinter.NW)
    tb_l = []
    lb_1 = ttk.Label(sub_frm_2, text="材料コード", font=("", 15))
    lb_1.place(x=10, y=510, width=100, height=30, anchor=tkinter.NW)
    tb_1 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_1.place(x=120, y=510, width=100, height=30, anchor=tkinter.NW)
    tb_l.append(tb_1)
    sub_btn6 = ttk.Button(sub_frm_2, text="情報取得", width=100, command=btn6_click)
    sub_btn6.place(x=230, y=510, width=80, height=30, anchor=tkinter.NW)
    lb_2 = ttk.Label(sub_frm_2, text="部品番号", font=("", 15))
    lb_2.place(x=330, y=510, width=90, height=30, anchor=tkinter.NW)
    tb_2 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_2.place(x=430, y=510, width=150, height=30, anchor=tkinter.NW)
    tb_l.append(tb_2)
    lb_3 = ttk.Label(sub_frm_2, text="納期", font=("", 15))
    lb_3.place(x=600, y=510, width=50, height=30, anchor=tkinter.NW)
    tb_3 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_3.place(x=660, y=510, width=120, height=30, anchor=tkinter.NW)
    tb_l.append(tb_3)
    lb_4 = ttk.Label(sub_frm_2, text="納入先", font=("", 15))
    lb_4.place(x=800, y=510, width=80, height=30, anchor=tkinter.NW)
    PGDB = psycopg2.connect(parameter)
    Cur = PGDB.cursor()
    ct_4 = tkinter.StringVar()
    cb_4 = ttk.Combobox(sub_frm_2, textvariable=ct_4, font=("", 15))
    Cur.execute("select suppliers_name from m_code.try_outsourcing_code")
    i_l = []
    for item in list(set(Cur)):
        if not item[0] is None:
            item_mod = item[0].replace("{", "").replace("}", "")
            i_l.append(item_mod)
    cb_4['values'] = sorted(i_l)
    cb_4.bind('<<ComboboxSelected>>')
    cb_4.place(x=890, y=510, width=250, height=30, anchor=tkinter.NW)
    Cur.close()
    PGDB.close()
    tb_l.append(cb_4)
    lb_5 = ttk.Label(sub_frm_2, text="数量", font=("", 15))
    lb_5.place(x=10, y=560, width=50, height=30, anchor=tkinter.NW)
    tb_5 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_5.place(x=70, y=560, width=100, height=30, anchor=tkinter.NW)
    tb_l.append(tb_5)
    lb_6 = ttk.Label(sub_frm_2, text="単位", font=("", 15))
    lb_6.place(x=190, y=560, width=50, height=30, anchor=tkinter.NW)
    ct_6 = tkinter.StringVar()
    cb_6 = ttk.Combobox(sub_frm_2, textvariable=ct_6, font=("", 15))
    cb_6['values'] = ["枚", "kg"]
    cb_6.bind('<<ComboboxSelected>>')
    cb_6.place(x=250, y=560, width=80, height=30, anchor=tkinter.NW)
    tb_l.append(cb_6)
    lb_7 = ttk.Label(sub_frm_2, text="注文元", font=("", 15))
    lb_7.place(x=350, y=560, width=80, height=30, anchor=tkinter.NW)
    tb_7 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_7.place(x=440, y=560, width=150, height=30, anchor=tkinter.NW)
    tb_7.insert(0, "井口鉄工所")
    tb_l.append(tb_7)
    lb_8 = ttk.Label(sub_frm_2, text="通い箱ログイン", font=("", 15))
    lb_8.place(x=610, y=560, width=150, height=30, anchor=tkinter.NW)
    PGDB = psycopg2.connect(parameter)
    Cur = PGDB.cursor()
    ct_8 = tkinter.StringVar()
    cb_8 = ttk.Combobox(sub_frm_2, textvariable=ct_8, font=("", 15))
    Cur.execute("select id_name from m_login.returnable_box_code")
    i_l = []
    for item in list(set(Cur)):
        if not item[0] is None:
            item_mod = item[0].replace("{", "").replace("}", "")
            i_l.append(item_mod)
    cb_8['values'] = sorted(i_l)
    cb_8.bind('<<ComboboxSelected>>')
    cb_8.place(x=770, y=560, width=150, height=30, anchor=tkinter.NW)
    cb_8.insert(0, "キー津和野")
    Cur.close()
    PGDB.close()
    tb_l.append(cb_8)
    lb_9 = ttk.Label(sub_frm_2, text="備考", font=("", 15))
    lb_9.place(x=940, y=560, width=50, height=30, anchor=tkinter.NW)
    tb_9 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_9.place(x=1000, y=560, width=320, height=30, anchor=tkinter.NW)
    tb_l.append(tb_9)
    mes = ttk.Entry(sub_frm_2, font=("", 15))
    mes.place(x=20, y=650, width=1300, height=30, anchor=tkinter.NW)
    sub_win_2.columnconfigure(0, weight=1)
    sub_win_2.rowconfigure(0, weight=1)
    sub_frm_2.columnconfigure(1, weight=1)
    df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.outsourcing_order_list'), con=engine.connect())
    df = df[["id", "order_number", "material_code", "parts_no", "deadline", "delivery_code", "quantity", "unit",
             "orderer", "returnable_box_code", "remarks", "processor", "processing_date", "content_check"]].copy()
    df = df[(df['orderer'] == "井口鉄工所")]
    df = df.sort_values(by=["id"], ascending=[True])
    tree.delete(*tree.get_children())
    i = 0
    for r in df.itertuples(index=False):
        tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
        if i & 1:
            tree.tag_configure(i, background="#CCFFFF")
        i = i + 1
    sub_win_2.protocol("WM_DELETE_WINDOW", click_close)
    sub_win_2.resizable(False, False)
    sub_win_2.mainloop()
