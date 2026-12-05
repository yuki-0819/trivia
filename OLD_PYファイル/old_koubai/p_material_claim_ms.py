import os
import io
import tkinter
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
from tkinter import font
import tkinter.filedialog as filedialog
import tkinter.simpledialog as simpledialog
import socket

import psycopg2
from psycopg2 import extras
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

    # 追加
    def btn1_click():
        try:
            ans = str(tb_2.get())
            df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_ms'), con=engine.connect())
            df = df[(df['year'] == ans)]
            if not df.empty:
                messagebox.showinfo("エラー", "すでに登録されている年月があります。\n追加する場合は該当年月の削除、もしくは修正を行ってください。")
                return
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            col_l = ["year", "weight", "scrap_amount", "substitute_guarantee", "maintenance_costs", "adjustment_cost",
                     "rebate", "discount", "amount", "total_amount", "remarks"]
            table_name = "t_price.material_claim_ms"
            sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
            ans_l = []
            for i, r in enumerate(tb_l):
                if col_l[i] == "weight" or col_l[i] == "scrap_amount" or col_l[i] == "substitute_guarantee" or col_l[i] == "maintenance_costs" or col_l[i] == "adjustment_cost" or col_l[i] == "rebate" or col_l[i] == "discount" or col_l[i] == "amount" or col_l[i] == "total_amount":
                    ans_l.append(int(float(r.get())))
                else:
                    ans_l.append(r.get())
            Cur.execute(sql, ans_l)
            PGDB.commit()
            Cur.close()
            PGDB.close()
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 修正
    def btn2_click():
        try:
            table_name = "t_price.material_claim_ms"
            col_l = ["year", "weight", "scrap_amount", "substitute_guarantee", "maintenance_costs", "adjustment_cost", "rebate",
                     "discount", "amount", "total_amount", "remarks"]
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            item = tree.focus()
            values = tree.item(item, "values")
            values = list(values)
            id = values[0]
            for i, r in enumerate(tb_l):
                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (r.get(), id,))
            PGDB.commit()
            Cur.close()
            PGDB.close()
            ans = str(tb_1.get())
            df = pandas.read_sql(sql=text(f'SELECT * FROM {table_name}'), con=engine.connect())
            if ans != "":
                df = df[(df['year'] == ans)]
            df = df.sort_values(by=["year",], ascending=[True,])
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
            ans = messagebox.askyesno("確認", "選択されている内容を削除しますが、よろしいですか？")
            if ans is False:
                return
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            Cur.execute("delete from t_price.material_claim_ms where id = %s;", (values[0],))
            PGDB.commit()
            Cur.close()
            PGDB.close()
            df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_ms'), con=engine.connect())
            if tb_1.get() == "":
                df = df[(df['year'] == ans)]
            df = df.fillna("").sort_values('year', ascending=True)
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

    # 検索
    def btn4_click():
        try:
            ans = tb_1.get()
            df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_ms'), con=engine.connect())
            if ans != "":
                df = df[(df['year'] == ans)]
            df = df.fillna("")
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

    # 内容転記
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

    # 登録値検索
    def on_focus_out(ev):
        try:
            ans = tb_2.get()
            df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_ms'), con=engine.connect())
            df = df[(df['year'] == ans)].fillna("")
            if df.empty:
                return
            col_l = ["year", "weight", "scrap_amount", "substitute_guarantee", "maintenance_costs", "adjustment_cost",
                     "rebate", "discount", "amount", "total_amount", "remarks"]
            for r in df.itertuples():
                for i, row in enumerate(tb_l):
                    if i == 0:
                        continue
                    row.delete(0, tk.END)
                    row.insert(0, getattr(r, col_l[i]))
                break
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 金額計算
    def on_calculation(ev):
        try:
            ans = (int(tb_l[2].get()) + int(tb_l[3].get()) + int(tb_l[4].get()) + int(tb_l[5].get()) + int(tb_l[6].get()) +
                   int(tb_l[7].get()) + int(tb_l[8].get()))
            tb_11.delete(0, tk.END)
            tb_11.insert(0, str(ans))
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    def click_close():
        sub_win_2.destroy()

    # 確認画面
    sub_win_2 = tkinter.Tk()
    sub_win_2.title("請求書突合_マツダスチール")
    sub_win_2.geometry("1350x700")
    sub_frm_2 = ttk.Frame(sub_win_2)
    sub_frm_2.place(x=0, y=0, width=1350, height=700)
    l_tree = ["ID", "年月", "重量（Kg）", "スクラップ清算金（前月分）", "代用補償", "維持費（1円/Kg）", "調整金", "割戻_1.15円",
              "金利値引き等", "合計", "合計金額", "備考"]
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
    tree.place(x=10, y=50, height=460, width=1330)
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
    tb_l = []
    lb_1 = ttk.Label(sub_frm_2, text="年月（YYYYMM）", font=("", 15))
    lb_1.place(x=10, y=10, width=150, height=30, anchor=tkinter.NW)
    tb_1 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_1.place(x=170, y=10, width=100, height=30, anchor=tkinter.NW)
    sub_btn4 = ttk.Button(sub_frm_2, text="検索", width=100, command=btn4_click)
    sub_btn4.place(x=1250, y=10, width=80, height=30, anchor=tkinter.NW)
    lb_2 = ttk.Label(sub_frm_2, text="年月（YYYYMM）", font=("", 15))
    lb_2.place(x=10, y=520, width=150, height=30, anchor=tkinter.NW)
    tb_2 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_2.place(x=170, y=520, width=100, height=30, anchor=tkinter.NW)
    tb_2.bind("<FocusOut>", on_focus_out)
    tb_l.append(tb_2)
    lb_3 = ttk.Label(sub_frm_2, text="重量（Kg）", font=("", 15))
    lb_3.place(x=290, y=520, width=150, height=30, anchor=tkinter.NW)
    tb_3 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_3.insert(0,"0")
    tb_3.place(x=450, y=520, width=150, height=30, anchor=tkinter.NW)
    tb_3.bind("<FocusOut>", on_calculation)
    tb_l.append(tb_3)
    lb_4 = ttk.Label(sub_frm_2, text="スクラップ清算金（前月分）", font=("", 10))
    lb_4.place(x=610, y=520, width=150, height=30, anchor=tkinter.NW)
    tb_4 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_4.insert(0,"0")
    tb_4.place(x=770, y=520, width=150, height=30, anchor=tkinter.NW)
    tb_4.bind("<FocusOut>", on_calculation)
    tb_l.append(tb_4)
    lb_5 = ttk.Label(sub_frm_2, text="代用補償", font=("", 15))
    lb_5.place(x=930, y=520, width=150, height=30, anchor=tkinter.NW)
    tb_5 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_5.insert(0,"0")
    tb_5.place(x=1090, y=520, width=150, height=30, anchor=tkinter.NW)
    tb_5.bind("<FocusOut>", on_calculation)
    tb_l.append(tb_5)
    lb_6 = ttk.Label(sub_frm_2, text="維持費（1円/Kg）", font=("", 15))
    lb_6.place(x=290, y=560, width=150, height=30, anchor=tkinter.NW)
    tb_6 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_6.insert(0,"0")
    tb_6.place(x=450, y=560, width=150, height=30, anchor=tkinter.NW)
    tb_6.bind("<FocusOut>", on_calculation)
    tb_l.append(tb_6)
    lb_7 = ttk.Label(sub_frm_2, text="調整金", font=("", 15))
    lb_7.place(x=610, y=560, width=150, height=30, anchor=tkinter.NW)
    tb_7 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_7.insert(0,"0")
    tb_7.place(x=770, y=560, width=150, height=30, anchor=tkinter.NW)
    tb_7.bind("<FocusOut>", on_calculation)
    tb_l.append(tb_7)
    lb_8 = ttk.Label(sub_frm_2, text="割戻_1.15円", font=("", 15))
    lb_8.place(x=930, y=560, width=150, height=30, anchor=tkinter.NW)
    tb_8 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_8.insert(0,"0")
    tb_8.place(x=1090, y=560, width=150, height=30, anchor=tkinter.NW)
    tb_8.bind("<FocusOut>", on_calculation)
    tb_l.append(tb_8)
    lb_9 = ttk.Label(sub_frm_2, text="金利値引き等", font=("", 15))
    lb_9.place(x=290, y=600, width=150, height=30, anchor=tkinter.NW)
    tb_9 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_9.insert(0,"0")
    tb_9.place(x=450, y=600, width=150, height=30, anchor=tkinter.NW)
    tb_9.bind("<FocusOut>", on_calculation)
    tb_l.append(tb_9)
    lb_10 = ttk.Label(sub_frm_2, text="金額", font=("", 15))
    lb_10.place(x=610, y=600, width=150, height=30, anchor=tkinter.NW)
    tb_10 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_10.insert(0,"0")
    tb_10.place(x=770, y=600, width=150, height=30, anchor=tkinter.NW)
    tb_10.bind("<FocusOut>", on_calculation)
    tb_l.append(tb_10)
    lb_11 = ttk.Label(sub_frm_2, text="合計金額", font=("", 15))
    lb_11.place(x=930, y=600, width=150, height=30, anchor=tkinter.NW)
    tb_11 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_11.insert(0,"0")
    tb_11.place(x=1090, y=600, width=150, height=30, anchor=tkinter.NW)
    tb_11.bind("<FocusOut>", on_calculation)
    tb_l.append(tb_11)
    lb_12 = ttk.Label(sub_frm_2, text="備考", font=("", 15))
    lb_12.place(x=290, y=650, width=150, height=30, anchor=tkinter.NW)
    tb_12 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_12.place(x=450, y=650, width=550, height=30, anchor=tkinter.NW)
    tb_12.bind("<FocusOut>", on_calculation)
    tb_l.append(tb_12)
    sub_btn1 = ttk.Button(sub_frm_2, text="追加", width=100, command=btn1_click)
    sub_btn1.place(x=1150, y=650, width=80, height=30, anchor=tkinter.NW)
    sub_btn2 = ttk.Button(sub_frm_2, text="修正", width=100, command=btn2_click)
    sub_btn2.place(x=1240, y=650, width=80, height=30, anchor=tkinter.NW)
    sub_btn3 = ttk.Button(sub_frm_2, text="削除", width=100, command=btn3_click)
    sub_btn3.place(x=150, y=650, width=80, height=30, anchor=tkinter.NW)
    # 最大化ボタンを無効にする
    sub_win_2.resizable(False, False)
    sub_win_2.protocol("WM_DELETE_WINDOW", click_close)
    sub_win_2.mainloop()
