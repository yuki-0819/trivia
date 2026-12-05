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

import psycopg2
from psycopg2 import extras
from sqlalchemy import create_engine, text
from sqlalchemy.pool import NullPool
from sqlalchemy.orm.session import sessionmaker
import pandas
import pandas as pd
import numpy
import getpass
import socket

from program import p_db_conn


def open():
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y, engine_kp01_a = p_db_conn.open()

    # 処理開始
    def btn1_click():
        try:
            df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.outsourcing_order_list'), con=engine.connect())
            if df.empty:
                mes.delete(0, tk.END)
                mes.insert(0, "処理を行うデータがありません")
                return
            df_ans = df[(df['content_check'] == "未確認")]
            if not df_ans.empty:
                mes.delete(0, tk.END)
                mes.insert(0,
                           "エラー発生　　未確認の内容があります　登録されているデータを全て確認済みにし実行してください")
                return
            ans = messagebox.askyesno("確認",
                                      "このボタンは注文のデータ登録のみを行います。\n注文（通い箱反映）も行う場合には「反映+登録処理」で処理を行ってください。\n処理を続けますか?")
            if ans is False:
                return
            col_l = ["material_code", "parts_no", "deadline", "delivery_code", "quantity", "unit", "orderer",
                     "returnable_box_login", "remarks", "processor", "processing_date", "order_number"]
            table_name_1 = "t_material_order.add_material_hst"
            table_name_2 = "t_material_order.outsourcing_order_list"
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            dt = datetime.datetime.now()
            sql_1 = f'INSERT INTO {table_name_1} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
            sql_2 = f'delete from {table_name_2} where id = %s;'
            for r in df.itertuples():
                row_l = []
                for c in col_l:
                    if c == "processing_date":
                        row_l.append(dt)
                    elif c == "returnable_box_login":
                        df_code = pd.read_sql(sql=text('SELECT * FROM m_login.returnable_box_code'), con=engine.connect())
                        df_code = df_code[(df_code['process_code'] == r.returnable_box_code)].fillna("")
                        for row in df_code.itertuples():
                            row_l.append(row.id_name)
                            break
                    else:
                        row_l.append(getattr(r, c))
                Cur.execute(sql_1, row_l)
                Cur.execute(sql_2, (r.id,))
            PGDB.commit()
            # システム注文履歴追記
            df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.add_material_hst'), con=engine.connect())
            df = df[(df['processing_date'] == dt)].fillna("")
            col_l_1 = ["id", "material_code", "parts_no", "orderer", "delivery_code", "deadline", "quantity",
                       "unit", "remarks", "processor", "processing_date", "order_number"]
            col_l_2 = ["order_id", "material_code", "parts_no", "order_source", "delivery_destination", "deadline",
                       "quantity", "unit", "remarks", "processor", "processing_date", "order_no"]
            table_name = 't_material_order.order_hst'
            sql = f'INSERT INTO {table_name} ({", ".join(col_l_2)}) VALUES ({", ".join(["%s"] * len(col_l_2))})'
            for r in df.itertuples():
                ans_l = []
                for c in col_l_1:
                    if c == "id":
                        ans_l.append("add_" + str(getattr(r, c)))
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
            for r in tb_l:
                r.delete(0, tk.END)
            ck_10.deselect()
            tree.delete(*tree.get_children())
            mes.delete(0, tk.END)
            mes.insert(0, "登録処理が完了しました")
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 確認
    def btn2_click():
        try:
            df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.outsourcing_order_list'), con=engine.connect())
            if df.empty:
                return
            mes.delete(0, tk.END)
            mes.insert(0, "確認登録中です")
            item = tree.focus()
            values = tree.item(item, "values")
            values = list(values)
            id = values[0]
            col_l = ["material_code", "parts_no", "deadline", "delivery_code", "quantity", "unit", "orderer",
                     "returnable_box_code", "remarks"]
            login_name = getpass.getuser()
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            try:
                for i, r in enumerate(tb_l):
                    if col_l[i] == "quantity":
                        if r.get() != "":
                            Cur.execute(
                                f'update t_material_order.outsourcing_order_list set {col_l[i]} = %s where id = %s;',
                                (float(r.get()), id,))
                        else:
                            Cur.execute(
                                f'update t_material_order.outsourcing_order_list set {col_l[i]} = %s where id = %s;',
                                (None, id,))
                    elif col_l[i] == "returnable_box_code":
                        if r.get() != "":
                            t_name = 'm_login.returnable_box_code'
                            df = pd.read_sql(sql=text(f'SELECT * FROM {t_name}'), con=engine.connect())
                            df = df[(df['id_name'] == r.get())]
                            for row in df.itertuples():
                                Cur.execute(
                                    f'update t_material_order.outsourcing_order_list set {col_l[i]} = %s where id = %s;',
                                    (int(float(row.process_code)), id,))
                        else:
                            Cur.execute(
                                f'update t_material_order.outsourcing_order_list set {col_l[i]} = %s where id = %s;',
                                (None, id,))
                    elif col_l[i] == "delivery_code":
                        if r.get() != "":
                            t_name = 'm_code.try_outsourcing_code'
                            df = pd.read_sql(sql=text(f'SELECT * FROM {t_name}'), con=engine.connect())
                            df = df[(df['suppliers_name'] == r.get())]
                            for row in df.itertuples():
                                Cur.execute(
                                    f'update t_material_order.outsourcing_order_list set {col_l[i]} = %s where id = %s;',
                                    (str(row.try_delivery_destination_code), id,))
                        else:
                            Cur.execute(
                                f'update t_material_order.outsourcing_order_list set {col_l[i]} = %s where id = %s;',
                                ("", id,))

                    else:
                        Cur.execute(
                            f'update t_material_order.outsourcing_order_list set {col_l[i]} = %s where id = %s;',
                            (r.get(), id,))
                Cur.execute(f'update t_material_order.outsourcing_order_list set processor = %s where id = %s;',
                            (login_name, id,))
                Cur.execute(f'update t_material_order.outsourcing_order_list set processing_date = %s where id = %s;',
                            (datetime.datetime.now(), id,))
                PGDB.commit()
            except Exception as ex:
                Cur.close()
                PGDB.close()
                mes.delete(0, tk.END)
                mes.insert(0, "エラー発生　　登録中にエラーが発生しました")
                return
            ans = ""
            if bln_10.get() is True:
                ans = "確認済み"
            if bln_10.get() is False:
                ans = "未確認"
            Cur.execute(f'update t_material_order.outsourcing_order_list set content_check = %s where id = %s;',
                        (ans, (id,)))
            PGDB.commit()
            Cur.close()
            PGDB.close()
            df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.outsourcing_order_list'), con=engine.connect())
            df = df[["id", "order_number", "material_code", "parts_no", "deadline", "delivery_code", "quantity", "unit",
                     "orderer", "returnable_box_code", "remarks", "processor", "processing_date",
                     "content_check"]].copy()
            df = df.drop(columns=['processor', 'processing_date'])
            df = df.sort_values(by=["id"], ascending=[True])
            tree.delete(*tree.get_children())
            i = 0
            for r in df.itertuples(index=False):
                tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                if i & 1:
                    tree.tag_configure(i, background="#CCFFFF")
                i = i + 1
            for i, r in enumerate(tb_l):
                r.delete(0, tk.END)
            ck_10.deselect()
            if saved_selection:
                tree.selection_add(saved_selection)
                tree.focus(saved_selection)
                tree.selection_set(saved_selection)
            mes.delete(0, tk.END)
            mes.insert(0, "確認登録完了しました")
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 反映+登録処理
    def btn3_click():
        df = pd.read_sql(sql=text('SELECT * FROM t_material_order.outsourcing_order_list'), con=engine.connect())
        if df.empty:
            mes.delete(0, tk.END)
            mes.insert(0, "処理を行うデータがありません")
            return
        df_ans = df[(df['content_check'] == "未確認")]
        if not df_ans.empty:
            mes.delete(0, tk.END)
            mes.insert(0, "未確認の内容があります。　登録されている内容を全て確認して実行してください。")
            return
        pgdb = psycopg2.connect(parameter)
        cur = pgdb.cursor()
        t_name = 't_automatic_processing.auto_start_flag'
        cur.execute(f'update {t_name} set flag = %s where no = %s;', ("実行", "flag_6",))
        pgdb.commit()
        cur.close()
        pgdb.close()
        mes.delete(0, tk.END)
        mes.insert(0, "月間発注_外注の実行フラグを立てました。　　処理完了のメールが届くまで今しばらくお待ちください。")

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
                    df = df[(df['process_code'] == int(values[i]))]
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
            if values[9] == "確認済み":
                ck_10.select()
            else:
                ck_10.deselect()
            global saved_selection
            saved_selection = tree.selection()
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    def click_close():
        sub_win_2.destroy()

    # 確認画面
    sub_win_2 = tkinter.Tk()
    sub_win_2.title("月間発注_外注")
    sub_win_2.geometry("1350x700")
    sub_frm_2 = ttk.Frame(sub_win_2)
    sub_frm_2.place(x=0, y=0, width=1350, height=700)
    l_tree = ["ID", "注文番号", "材料コード", "部品番号", "納期", "納入先", "数量", "単位", "注文元", "通い箱ログイン", "備考",
              "内容確認"]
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
    sub_btn1 = ttk.Button(sub_frm_2, text="登録のみ処理", width=100, command=btn1_click)
    sub_btn1.place(x=1100, y=610, width=100, height=30, anchor=tkinter.NW)
    sub_btn2 = ttk.Button(sub_frm_2, text="反映+登録処理", width=100, command=btn3_click)
    sub_btn2.place(x=1220, y=610, width=100, height=30, anchor=tkinter.NW)
    tb_l = []
    lb_1 = ttk.Label(sub_frm_2, text="材料コード", font=("", 15))
    lb_1.place(x=10, y=510, width=100, height=30, anchor=tkinter.NW)
    tb_1 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_1.place(x=120, y=510, width=100, height=30, anchor=tkinter.NW)
    tb_l.append(tb_1)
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
    Cur.close()
    PGDB.close()
    tb_l.append(cb_8)
    lb_9 = ttk.Label(sub_frm_2, text="備考", font=("", 15))
    lb_9.place(x=940, y=560, width=50, height=30, anchor=tkinter.NW)
    tb_9 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_9.place(x=1000, y=560, width=320, height=30, anchor=tkinter.NW)
    tb_l.append(tb_9)
    bln_10 = tkinter.BooleanVar(master=sub_frm_2)
    ck_10 = tkinter.Checkbutton(sub_win_2, text='内容チェック', variable=bln_10, font=("", 15), command=btn2_click)
    ck_10.place(x=10, y=600, width=200, height=30, anchor=tkinter.NW)
    mes = ttk.Entry(sub_frm_2, font=("", 15))
    mes.place(x=20, y=650, width=1300, height=30, anchor=tkinter.NW)
    sub_win_2.columnconfigure(0, weight=1)
    sub_win_2.rowconfigure(0, weight=1)
    sub_frm_2.columnconfigure(1, weight=1)
    df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.outsourcing_order_list'), con=engine.connect())
    df = df[["id", "order_number", "material_code", "parts_no", "deadline", "delivery_code", "quantity", "unit",
             "orderer", "returnable_box_code", "remarks", "processor", "processing_date", "content_check"]].copy()
    df = df.drop(columns=['processor', 'processing_date'])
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
