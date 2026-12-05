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
import pandas
import pandas as pd
import numpy
from sqlalchemy import create_engine, text
from sqlalchemy.orm.session import sessionmaker
from sqlalchemy.pool import NullPool
import getpass
import socket

from program import p_db_conn


def open(window, title):
    # DB接続
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y, engine_kp01_a = p_db_conn.open()

    # 修正
    def btn1_click():
        try:
            col_l = ["material_cd", "part_no", "processing_zone", "material_division", "supplier", "plate_thickness",
                     "width", "length", "deadline", "quantity", "unit", "deadline_change", "quantity_change", "remarks",
                     "returnable_box_code", "processor", "processing_date"]
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            item = tree.focus()
            values = tree.item(item, "values")
            id = values[0]
            dt = datetime.datetime.now()
            t_name = 't_material_order.material_order_change'
            try:
                for i, r in enumerate(tb_l):
                    if col_l[i] == "quantity" or col_l[i] == "quantity_change":
                        if r.get() != "":
                            Cur.execute(f'update {t_name} set {col_l[i]} = %s where id = %s;', (float(r.get()), id,))
                        else:
                            Cur.execute(f'update {t_name} set {col_l[i]} = %s where id = %s;', (None, id,))
                    elif col_l[i] == "returnable_box_code":
                        if r.get() != "":
                            Cur.execute(f'update {t_name} set {col_l[i]} = %s where id = %s;', (int(float(r.get())), id,))
                        else:
                            Cur.execute(f'update {t_name} set {col_l[i]} = %s where id = %s;', (None, id,))
                    elif col_l[i] == "processor":
                        Cur.execute(f'update {t_name} set {col_l[i]} = %s where id = %s;', (getpass.getuser(), id,))
                    elif col_l[i] == "processing_date":
                        Cur.execute(f'update {t_name} set {col_l[i]} = %s where id = %s;', (dt, id,))
                    else:
                        if r.get() != "":
                            Cur.execute(f'update {t_name} set {col_l[i]} = %s where id = %s;', (r.get(), id,))
                        else:
                            Cur.execute(f'update {t_name} set {col_l[i]} = %s where id = %s;', (None, id,))
                if bln1.get() is True:
                    Cur.execute(f'update {t_name} set klx_sys = %s where id = %s;', (int(1), id,))
                else:
                    Cur.execute(f'update {t_name} set klx_sys = %s where id = %s;', (int(0), id,))
                if bln2.get() is True:
                    Cur.execute(f'update {t_name} set ms_sys = %s where id = %s;', (int(1), id,))
                else:
                    Cur.execute(f'update {t_name} set ms_sys = %s where id = %s;', (int(0), id,))
                if bln3.get() is True:
                    Cur.execute(f'update {t_name} set change_reflection = %s where id = %s;', (int(1), id,))
                else:
                    Cur.execute(f'update {t_name} set change_reflection = %s where id = %s;', (int(0), id,))
                PGDB.commit()
                # system発注登録
                df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.material_order_change'), con=engine.connect())
                df = df[(df['processing_date'] == dt)].fillna("")
                col_l_1 = ["material_cd", "processing_zone", "plate_thickness", "width", "length", "quantity", "unit",
                           "deadline_change", "quantity_change", "remarks", "processor", "processing_date"]
                parts = ""
                d_line = ""
                for r in df.itertuples():
                    parts = r.part_no
                    d_line = r.deadline
                    break
                ans_l = []
                for r in df.itertuples():
                    ans_l = []
                    for c in col_l_1:
                        if c == "processor":
                            ans_l.append(getpass.getuser())
                        elif c == "processing_date":
                            ans_l.append(dt)
                        elif c == "deadline_change":
                            if getattr(r, c) != "":
                                ans_l.append(getattr(r, c))
                            else:
                                ans_l.append(None)
                        elif c == "quantity" or c == "quantity_change":
                            if getattr(r, c) != "":
                                ans_l.append(int(float(getattr(r, c))))
                            else:
                                ans_l.append(None)
                        else:
                            ans_l.append(getattr(r, c))
                col_l_2 = ["material_code", "order_source", "thickness", "width", "length", "quantity", "unit",
                           "deadline_change", "quantity_change", "remarks", "processor", "processing_date"]
                t_name = 't_material_order.order_hst'
                ans_l = ['' if item is None else item for item in ans_l]
                for i, r in enumerate(ans_l):
                    if col_l_2[i] == "deadline_change":
                        if r != "":
                            Cur.execute(f'update {t_name} set {col_l_2[i]} = %s where parts_no = %s and deadline = %s;',
                                        (r, parts, d_line,))
                        else:
                            Cur.execute(f'update {t_name} set {col_l_2[i]} = %s where parts_no = %s and deadline = %s;',
                                        (None, parts, d_line,))
                    elif col_l_2[i] == "quantity" or col_l_2[i] == "quantity_change":
                        if r != "":
                            Cur.execute(f'update {t_name} set {col_l_2[i]} = %s where parts_no = %s and deadline = %s;',
                                        (int(float(r)), parts, d_line,))
                        else:
                            Cur.execute(f'update {t_name} set {col_l_2[i]} = %s where parts_no = %s and deadline = %s;',
                                        (None, parts, d_line,))
                    else:
                        Cur.execute(f'update {t_name} set {col_l_2[i]} = %s where parts_no = %s and deadline = %s;',
                                    (r, parts, d_line,))
                PGDB.commit()
            except Exception as ex:
                Cur.close()
                PGDB.close()
                messagebox.showinfo("エラー", "修正中にエラーが発生しました。\n修正内容を確認してください。\n" + str(ex))
            Cur.close()
            PGDB.close()
            y_s = tb_1.get()
            y_e = tb_2.get()
            o_no = tb_9.get()
            code = cb.get()
            df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.material_order_change'), con=engine.connect())
            df = df[["id", "material_cd", "part_no", "processing_zone", "material_division", "supplier",
                     "plate_thickness", "width", "length", "deadline", "quantity", "unit", "deadline_change",
                     "quantity_change", "remarks", "returnable_box_code", "processor", "processing_date", "klx_sys",
                     "ms_sys", "change_reflection"]].copy()
            if y_s != "" and y_e != "":
                dt_s = datetime.datetime(int(str(y_s[0:4])), int(str(y_s[4:6])), int(str(y_s[6:8])), ).date()
                dt_e = datetime.datetime(int(str(y_e[0:4])), int(str(y_e[4:6])), int(str(y_e[6:8])), 23, 59,
                                         59, ).date()
                df = df[(df['deadline'] >= dt_s) & (df['deadline'] <= dt_e)]
            if o_no != "":
                df = df[(df['material_cd'].str.contains(o_no))]
            if code != "":
                df = df[(df['processing_zone'] == str(code))]
            df = df.fillna("").sort_values('deadline', ascending=True)
            tree.delete(*tree.get_children())
            i = 0
            for r in df.itertuples(index=False):
                tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                if i & 1:
                    tree.tag_configure(i, background="#CCFFFF")
                i = i + 1
            for i, r in enumerate(tb_l):
                r.delete(0, tk.END)
                if i == 15:
                    r.insert(tkinter.END, getpass.getuser())
                if i == 16:
                    r.insert(tkinter.END, datetime.datetime.now())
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
            y_s = tb_1.get()
            y_e = tb_2.get()
            o_no = tb_9.get()
            code = cb.get()
            df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.material_order_change'), con=engine.connect())
            df = df[["id", "material_cd", "part_no", "processing_zone", "material_division", "supplier",
                     "plate_thickness", "width", "length", "deadline", "quantity", "unit", "deadline_change",
                     "quantity_change", "remarks", "returnable_box_code", "processor", "processing_date", "klx_sys",
                     "ms_sys", "change_reflection"]].copy()
            if y_s != "" and y_e != "":
                dt_s = datetime.datetime(int(str(y_s[0:4])), int(str(y_s[4:6])), int(str(y_s[6:8])),).date()
                dt_e = datetime.datetime(int(str(y_e[0:4])), int(str(y_e[4:6])), int(str(y_e[6:8])), 23, 59, 59,).date()
                df = df[(df['deadline'] >= dt_s) & (df['deadline'] <= dt_e)]
            if o_no != "":
                df = df[(df['material_cd'].str.contains(o_no))]
            if code != "":
                df = df[(df['processing_zone'] == str(code))]
            df = df.fillna("").sort_values('deadline', ascending=True)
            tree.delete(*tree.get_children())
            i = 0
            for r in df.itertuples(index=False):
                tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                if i & 1:
                    tree.tag_configure(i, background="#CCFFFF")
                i = i + 1
            for i, r in enumerate(tb_l):
                r.delete(0, tk.END)
                if i == 15:
                    r.insert(tkinter.END, getpass.getuser())
                if i == 16:
                    r.insert(tkinter.END, datetime.datetime.now())
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 追加
    def btn3_click():
        try:
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            t_l = []
            dt = datetime.datetime.now()
            for i, r in enumerate(tb_l):
                if i == 8:
                    if r.get() == "":
                        t_l.append(None)
                        continue
                if i == 9:
                    if r.get() == "":
                        t_l.append(float(0))
                        continue
                if i == 11:
                    if r.get() == "":
                        t_l.append(None)
                        continue
                if i == 12:
                    if r.get() == "":
                        t_l.append(None)
                        continue
                if i == 14:
                    if r.get() == "":
                        t_l.append(None)
                        continue
                if i == 16:
                    t_l.append(dt)
                    continue
                t_l.append(r.get())
            if bln1.get() is True:
                t_l.append(int(1))
            else:
                t_l.append(int(0))
            if bln2.get() is True:
                t_l.append(int(1))
            else:
                t_l.append(int(0))
            if bln3.get() is True:
                t_l.append(int(1))
            else:
                t_l.append(int(0))
            col_l = ["material_cd", "part_no", "processing_zone", "material_division", "supplier", "plate_thickness",
                     "width", "length", "deadline", "quantity", "unit", "deadline_change", "quantity_change", "remarks",
                     "returnable_box_code", "processor", "processing_date", "klx_sys", "ms_sys", "change_reflection"]
            table_name = "t_material_order.material_order_change"
            sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
            Cur.execute(sql, t_l)
            PGDB.commit()
            # system発注追加
            df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.material_order_change'), con=engine.connect())
            df = df.fillna("")
            dt = datetime.datetime.strptime(tb_l[16].get(), "%Y-%m-%d %H:%M:%S.%f")
            df = df[(df['processing_date'] == dt)]
            parts = ""
            d_line = ""
            for r in df.itertuples():
                parts = r.part_no
                d_line = r.deadline
                break
            df_check = pandas.read_sql(sql=text('SELECT * FROM t_material_order.order_hst'), con=engine.connect())
            df_check = df_check[(df_check['parts_no'] == parts) & (df_check['deadline'] == d_line)]
            if df_check.empty:
                col_l_1 = ["id", "material_cd", "part_no", "processing_zone", "plate_thickness", "width", "length",
                           "deadline", "quantity", "unit", "deadline_change", "quantity_change", "remarks",
                           "processor", "processing_date"]
                col_l_2 = ["order_id", "material_code", "parts_no", "order_source", "thickness", "width", "length",
                           "deadline", "quantity", "unit", "deadline_change", "quantity_change", "remarks",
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
                        elif c == "id":
                            ans_l.append("chng_" + str(getattr(r, c)))
                        elif c == "deadline" or c == "deadline_change":
                            if getattr(r, c) != "":
                                ans_l.append(getattr(r, c))
                            else:
                                ans_l.append(None)
                        elif c == "quantity" or c == "quantity_change":
                            if getattr(r, c) != "":
                                ans_l.append(int(float(getattr(r, c))))
                            else:
                                ans_l.append(None)
                        else:
                            ans_l.append(getattr(r, c))
                    Cur.execute(sql, ans_l)
                PGDB.commit()
            else:
                col_l_1 = ["material_cd", "part_no", "processing_zone", "plate_thickness", "width", "length",
                           "deadline", "quantity", "unit", "deadline_change", "quantity_change", "remarks",
                           "processor", "processing_date"]
                ans_l = []
                for r in df.itertuples():
                    ans_l = []
                    for c in col_l_1:
                        if c == "processor":
                            ans_l.append(getpass.getuser())
                        elif c == "processing_date":
                            ans_l.append(dt)
                        elif c == "deadline" or c == "deadline_change":
                            if getattr(r, c) != "":
                                ans_l.append(getattr(r, c))
                            else:
                                ans_l.append(None)
                        elif c == "quantity" or c == "quantity_change":
                            if getattr(r, c) != "":
                                ans_l.append(int(float(getattr(r, c))))
                            else:
                                ans_l.append(None)
                        else:
                            ans_l.append(getattr(r, c))
                col_l_2 = ["material_code", "parts_no", "order_source", "thickness", "width", "length",
                           "deadline", "quantity", "unit", "deadline_change", "quantity_change", "remarks",
                           "processor", "processing_date"]
                t_name = 't_material_order.order_hst'
                for i, r in enumerate(ans_l):
                    if col_l_2[i] == "deadline" or col_l_2[i] == "deadline_change":
                        if r != "":
                            Cur.execute(f'update {t_name} set {col_l_2[i]} = %s where parts_no = %s and deadline = %s;',
                                        (r, parts, d_line,))
                        else:
                            Cur.execute(f'update {t_name} set {col_l_2[i]} = %s where parts_no = %s and deadline = %s;',
                                        (None, parts, d_line,))
                    elif col_l_2[i] == "quantity" or col_l_2[i] == "quantity_change":
                        if r != "":
                            Cur.execute(f'update {t_name} set {col_l_2[i]} = %s where parts_no = %s and deadline = %s;',
                                        (int(float(r)), parts, d_line,))
                        else:
                            Cur.execute(f'update {t_name} set {col_l_2[i]} = %s where parts_no = %s and deadline = %s;',
                                        (None, parts, d_line,))
                    else:
                        Cur.execute(f'update {t_name} set {col_l_2[i]} = %s where parts_no = %s and deadline = %s;',
                                    (r, parts, d_line,))
                PGDB.commit()
            Cur.close()
            PGDB.close()
            y_s = tb_1.get()
            y_e = tb_2.get()
            o_no = tb_9.get()
            code = cb.get()
            df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.material_order_change'), con=engine.connect())
            df = df[["id", "material_cd", "part_no", "processing_zone", "material_division", "supplier",
                     "plate_thickness", "width", "length", "deadline", "quantity", "unit", "deadline_change",
                     "quantity_change", "remarks", "returnable_box_code", "processor", "processing_date", "klx_sys",
                     "ms_sys", "change_reflection"]].copy()
            if y_s != "" and y_e != "":
                dt_s = datetime.datetime(int(str(y_s[0:4])), int(str(y_s[4:6])), int(str(y_s[6:8])), ).date()
                dt_e = datetime.datetime(int(str(y_e[0:4])), int(str(y_e[4:6])), int(str(y_e[6:8])), 23, 59,
                                         59, ).date()
                df = df[(df['deadline'] >= dt_s) & (df['deadline'] <= dt_e)]
            if o_no != "":
                df = df[(df['material_cd'].str.contains(o_no))]
            if code != "":
                df = df[(df['processing_zone'] == str(code))]
            df = df.fillna("").sort_values('deadline', ascending=True)
            tree.delete(*tree.get_children())
            i = 0
            for r in df.itertuples(index=False):
                tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                if i & 1:
                    tree.tag_configure(i, background="#CCFFFF")
                i = i + 1
            for i, r in enumerate(tb_l):
                r.delete(0, tk.END)
                if i == 15:
                    r.insert(tkinter.END, getpass.getuser())
                if i == 16:
                    r.insert(tkinter.END, datetime.datetime.now())
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 削除
    def btn4_click():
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
            Cur.execute("delete from t_material_order.material_order_change where id = %s;", (values[0],))
            PGDB.commit()
            Cur.close()
            PGDB.close()
            y_s = tb_1.get()
            y_e = tb_2.get()
            o_no = tb_9.get()
            code = cb.get()
            df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.material_order_change'), con=engine.connect())
            df = df[["id", "material_cd", "part_no", "processing_zone", "material_division", "supplier",
                     "plate_thickness", "width", "length", "deadline", "quantity", "unit", "deadline_change",
                     "quantity_change", "remarks", "returnable_box_code", "processor", "processing_date", "klx_sys",
                     "ms_sys", "change_reflection"]].copy()
            if y_s != "" and m_s != "" and d_s != "" and y_e != "" and m_e != "" and d_e != "":
                dt_s = datetime.datetime(int(y_s[0:4]), int(y_s[4:6]), int(y_s[6:8]), ).date()
                dt_e = datetime.datetime(int(y_e[0:4]), int(y_e[4:6]), int(y_e[6:8]), 23, 59, 59, ).date()
                df = df[(df['deadline'] >= dt_s) & (df_hst['deadline'] <= dt_e)]
            if o_no != "":
                df = df[(df['material_cd'].str.contains(o_no))]
            if code != "":
                df = df[(df['processing_zone'] == str(code))]
            df = df.fillna("").sort_values('deadline', ascending=True)
            tree.delete(*tree.get_children())
            i = 0
            for r in df.itertuples(index=False):
                tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                if i & 1:
                    tree.tag_configure(i, background="#CCFFFF")
                i = i + 1
            for i, r in enumerate(tb_l):
                r.delete(0, tk.END)
                if i == 15:
                    r.insert(tkinter.END, getpass.getuser())
                if i == 16:
                    r.insert(tkinter.END, datetime.datetime.now())
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # Noについて
    def btn5_click():
        msg = "1_キー津和野\n2_キー本社\n3_キー海田-1\n4_キー海田-2\n5_キー海田-3\n6_キー外注\n7_キー浅原\n8_キー矢野"
        messagebox.showinfo("ログインNoについて", msg)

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
            if int(values[18]) == 0:
                ck_1.deselect()
            else:
                ck_1.select()
            if int(values[19]) == 0:
                ck_2.deselect()
            else:
                ck_2.select()
            if int(values[20]) == 0:
                ck_3.deselect()
            else:
                ck_3.select()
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
    sub_win_2.title("材料要求追加・変更履歴_一覧")
    sub_win_2.geometry("1350x700")
    sub_frm_2 = ttk.Frame(sub_win_2)
    sub_frm_2.place(x=0, y=0, width=1350, height=700)
    l_tree = ["ID", "材料CD", "部品番号", "加工区", "材料区分", "仕入れ先", "板厚", "幅", "長さ", "納期", "発注数",
              "単位", "変更納期", "変更数量", "備考欄", "ログインNo_通い箱", "処理者", "処理日", "社内システム反映状況",
              "通い箱反映状況", "変更反映_通い箱"]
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
    tree.bind("<<TreeviewSelect>>", on_select)
    sub_win_2.columnconfigure(0, weight=1)
    sub_win_2.rowconfigure(0, weight=1)
    sub_frm_2.columnconfigure(1, weight=1)
    # 修正入力画面
    tb_l = []
    lb_l_1 = ["材料CD", "部品番号", "加工区", "材料区分", "仕入れ先", "板厚", "幅", "長さ", "納期", "発注数",
              "単位", "変更納期", "変更数量", "備考欄", "ログインNo_通い箱", "処理者", "処理日"]
    sub_win_3 = tkinter.Tk()
    sub_win_3.title("材料要求追加・変更履歴_編集")
    sub_win_3.geometry("1350x700")
    sub_frm_3 = ttk.Frame(sub_win_3)
    sub_frm_3.place(x=0, y=0, width=1350, height=700)
    y = 0
    for i1 in lb_l_1:
        if i1 == "ログインNo_通い箱":
            lb = ttk.Label(sub_frm_3, text=i1, font=("", 12))
            lb.place(x=10, y=10 + y, width=150, height=30, anchor=tkinter.NW)
            bt = ttk.Button(sub_frm_3, text="No", width=100, command=btn5_click)
            bt.place(x=370, y=10 + y, width=50, height=30, anchor=tkinter.NW)
        else:
            lb = ttk.Label(sub_frm_3, text=i1, font=("", 15))
            lb.place(x=10, y=10 + y, width=150, height=30, anchor=tkinter.NW)
        tb = ttk.Entry(sub_frm_3, font=("", 15))
        tb.place(x=160, y=10 + y, width=200, height=30, anchor=tkinter.NW)
        if i1 == "処理者":
            tb.insert(tkinter.END, getpass.getuser())
        if i1 == "処理日":
            tb.insert(tkinter.END, str(datetime.datetime.now()))
        tb_l.append(tb)
        y += 40
    lb_1 = ttk.Label(sub_frm_2, text="納期", font=("", 15))
    lb_1.place(x=10, y=10, width=70, height=30, anchor=tkinter.NW)
    tb_1 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_1.place(x=90, y=10, width=140, height=30, anchor=tkinter.NW)
    lb_2 = ttk.Label(sub_frm_2, text="～", font=("", 15))
    lb_2.place(x=240, y=10, width=30, height=30, anchor=tkinter.NW)
    tb_2 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_2.place(x=280, y=10, width=140, height=30, anchor=tkinter.NW)
    lb_3 = ttk.Label(sub_frm_2, text="（YYYYMMDD）", font=("", 15))
    lb_3.place(x=430, y=10, width=140, height=30, anchor=tkinter.NW)
    lb_10 = ttk.Label(sub_frm_2, text="材料CD", font=("", 15))
    lb_10.place(x=640, y=10, width=80, height=30, anchor=tkinter.NW)
    tb_9 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_9.place(x=730, y=10, width=100, height=30, anchor=tkinter.NW)
    lb_11 = ttk.Label(sub_frm_2, text="加工区", font=("", 15))
    lb_11.place(x=840, y=10, width=100, height=30, anchor=tkinter.NW)
    PGDB = psycopg2.connect(parameter)
    Cur = PGDB.cursor()
    ct = tkinter.StringVar()
    cb = ttk.Combobox(sub_frm_2, textvariable=ct, font=("", 15))
    Cur.execute("select processing_zone from t_material_order.material_order_change order by processing_zone asc")
    cb['values'] = list(set(Cur))
    cb.bind('<<ComboboxSelected>>')
    cb.place(x=950, y=10, width=200, height=30, anchor=tkinter.NW)
    Cur.close()
    PGDB.close()
    lb_12 = ttk.Label(sub_frm_3, text="KLXシステム反映状況", font=("", 15))
    lb_12.place(x=400, y=10, width=200, height=30, anchor=tkinter.NW)
    bln1 = tkinter.BooleanVar(master=sub_frm_3)
    ck_1 = tkinter.Checkbutton(sub_win_3, text='済', variable=bln1, font=("", 15))
    ck_1.place(x=600, y=10, width=50, height=30, anchor=tkinter.NW)
    lb_13 = ttk.Label(sub_frm_3, text="通い箱反映状況", font=("", 15))
    lb_13.place(x=400, y=50, width=200, height=30, anchor=tkinter.NW)
    bln2 = tkinter.BooleanVar(master=sub_frm_3)
    ck_2 = tkinter.Checkbutton(sub_win_3, text='済', variable=bln2, font=("", 15))
    ck_2.place(x=600, y=50, width=50, height=30, anchor=tkinter.NW)
    lb_14 = ttk.Label(sub_frm_3, text="変更反映_通い箱", font=("", 15))
    lb_14.place(x=400, y=90, width=200, height=30, anchor=tkinter.NW)
    bln3 = tkinter.BooleanVar(master=sub_frm_3)
    ck_3 = tkinter.Checkbutton(sub_win_3, text='実行', variable=bln3, font=("", 15))
    ck_3.place(x=600, y=90, width=80, height=30, anchor=tkinter.NW)
    sub_btn1 = ttk.Button(sub_frm_3, text="修正", width=100, command=btn1_click)
    sub_btn1.place(x=1230, y=600, width=80, height=30, anchor=tkinter.NW)
    sub_btn2 = ttk.Button(sub_frm_2, text="検索", width=100, command=btn2_click)
    sub_btn2.place(x=1250, y=10, width=80, height=30, anchor=tkinter.NW)
    sub_btn3 = ttk.Button(sub_frm_3, text="追加", width=100, command=btn3_click)
    sub_btn3.place(x=1230, y=550, width=80, height=30, anchor=tkinter.NW)
    sub_btn4 = ttk.Button(sub_frm_3, text="削除", width=100, command=btn4_click)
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
