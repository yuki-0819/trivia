import os
import io
import csv
import datetime
from dateutil.relativedelta import relativedelta
import time
import calendar
import tkinter
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
from tkinter import font
import tkinter.filedialog as filedialog
import tkinter.simpledialog as simpledialog
import psycopg2
from psycopg2 import extras
import openpyxl
import pandas
import pandas as pd
import numpy
from sqlalchemy import create_engine, text
from sqlalchemy.orm.session import sessionmaker
from sqlalchemy.pool import NullPool
import getpass
import socket

from program import p_db_conn


def open():
    # DB接続
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y, engine_kp01_a = p_db_conn.open()

    # インポート
    def btn1_click():
        try:
            IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
            open_file = tkinter.filedialog.askopenfilename(initialfile="", initialdir=IDir, title="ファイル選択", filetypes=[("XLSXファイル", "*.xlsx")])
            if len(open_file) == 0:
                return
            try:
                df_file = pandas.read_excel(open_file, sheet_name='Sheet2', header=0, engine='openpyxl',
                                            dtype={0: str, 1: str, 2: str, 3: str, 4: str, 12: str}).fillna("")
            except Exception as ex:
                messagebox.showinfo("エラー", "インポート中にエラーが発生しました。\n取込に選択したデータを確認してください。\n(" + str(ex) + ")")
                return
            df_file = df_file.drop(df_file.index[-1])
            col_l = ["data_kinds", "parts_number", "purchase_day", "slip_no", "trader_code", "provision_quantity",
                     "material_price", "taking_out_price", "warehousing_number", "thickness", "width", "length", "input_day"]
            for i, r in enumerate(col_l):
                df_file.columns.values[i] = r
            df_hst = pandas.read_sql(sql=text('SELECT * FROM t_material_order.order_hst_tmk'), con=engine.connect()).fillna("")
            df_hst['parts_no'] = df_hst['parts_no'].str.slice(0, 11)
            col_l = ["data_kinds", "parts_number", "purchase_day", "slip_no", "trader_code", "provision_quantity",
                     "material_price", "taking_out_price", "warehousing_number", "thickness", "width", "length", "input_day",
                     "processor", "registration_date", "content_check", "delivery_record"]
            df = pandas.DataFrame(columns=col_l)
            df['data_kinds'] = df_file['data_kinds']
            df['parts_number'] = df_file['parts_number']
            df['purchase_day'] = pandas.to_datetime(df_file['purchase_day'], format='%Y%m%d').dt.date
            df['slip_no'] = df_file['slip_no']
            df['trader_code'] = df_file['trader_code']
            df['provision_quantity'] = df_file["provision_quantity"].astype(int)
            df['material_price'] = df_file["material_price"].astype(float)
            df['taking_out_price'] = df_file["taking_out_price"].astype(int)
            df['warehousing_number'] = df_file["warehousing_number"].astype(int)
            df['thickness'] = df_file["thickness"].astype(float)
            df['width'] = df_file["width"].astype(float)
            df['length'] = df_file["length"].astype(float)
            df['input_day'] = df_file['input_day']
            df['content_check'] = int(0)
            today = datetime.date.today()
            one_month_ago = today - datetime.timedelta(days=30)
            first_day = one_month_ago.replace(day=1)
            last_day = calendar.monthrange(one_month_ago.year, one_month_ago.month)[1]
            last_day = one_month_ago.replace(day=last_day)
            df_hst = df_hst[(df_hst['deadline'] >= first_day) & (df_hst['deadline'] <= last_day)]
            for row in df_hst.itertuples():
                df.loc[(df['parts_number'] == row.parts_no) & (df['purchase_day'] == row.deadline), 'delivery_record'] = row.delivery_record
            df = df.fillna("")
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            table_name = "t_price.material_claim_ytec"
            Cur.execute("delete from t_price.material_claim_ytec;")
            PGDB.commit()
            sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
            for r in df.itertuples():
                ans_l = []
                for c in col_l:
                    if c == "material_price" or c == "thickness" or c == "width" or c == "length":
                        if getattr(r, c) != "":
                            ans_l.append(float(getattr(r, c)))
                        else:
                            ans_l.append(None)
                    elif c == "provision_quantity" or c == "taking_out_price" or c == "warehousing_number" or c == "delivery_record":
                        if getattr(r, c) != "":
                            ans_l.append(int(getattr(r, c)))
                        else:
                            ans_l.append(None)
                    elif c == "purchase_day":
                        if getattr(r, c) != "":
                            ans_l.append(getattr(r, c))
                        else:
                            ans_l.append(None)
                    elif c == "processor" or c == "registration_date":
                        ans_l.append(None)
                    elif c == "content_check":
                        ans_l.append(int(0))
                    else:
                        ans_l.append(str(getattr(r, c)))
                Cur.execute(sql, ans_l)
            PGDB.commit()
            Cur.close()
            PGDB.close()
            df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_ytec'), con=engine.connect())
            df = df[["id", "data_kinds", "parts_number", "purchase_day", "slip_no", "trader_code", "provision_quantity", "material_price",
                     "taking_out_price", "warehousing_number", "thickness", "width", "length", "input_day", "delivery_record", "processor",
                     "registration_date", "content_check"]].copy()
            df = df.fillna("").sort_values('purchase_day', ascending=True)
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

    # 処理開始
    def btn2_click():
        try:
            df_master = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_ytec'), con=engine.connect())
            if df_master.empty:
                messagebox.showinfo("エラー", "処理を行うデータがありません。")
                return
            df_ans = df_master[(df_master['content_check'] == int(0))]
            if not df_ans.empty:
                messagebox.showinfo("エラー", "確認できていない内容があります。\n全ての項目を確認し「確認済」のチェックをつけて実行してください")
                return
            col_l = ["仕入先CD", "納品番号", "材料CD", "厚", "巾", "長さ", "部品番号", "部品番号＿色", "部品番号＿手順", "入庫日", "調整金",
                     "入庫枚数", "入庫重量", "ワークセンタ", "請求先", "払出先", "ＭＳ搬入先", "新材単価", "支給区分", "運送単価", "コイルNo.",
                     "注文No.", "KLX工事NO", "登録日", "ミル記号", "オーダNo.", "備考"]
            df = pandas.DataFrame(columns=col_l)
            df_ans = df_master.groupby('purchase_day')['provision_quantity'].sum()
            df_ans = pandas.DataFrame({'0': df_ans})
            df_ans.reset_index(inplace=True)
            df_ans.columns = ['day', 'quantity']
            df['入庫日'] = df_ans['day'].astype(str).str.replace('-', '')
            df['入庫重量'] = df_ans['quantity']
            df_hst = pandas.read_sql(sql=text('SELECT * FROM t_material_order.order_hst_tmk'), con=engine.connect()).fillna("")
            today = datetime.date.today()
            one_month_ago = today - datetime.timedelta(days=30)
            first_day = one_month_ago.replace(day=1)
            last_day = calendar.monthrange(one_month_ago.year, one_month_ago.month)[1]
            last_day = one_month_ago.replace(day=last_day)
            df_hst = df_hst[(df_hst['deadline'] >= first_day) & (df_hst['deadline'] <= last_day)]
            for i, r in enumerate(df_hst.itertuples()):
                df.loc[(df['入庫日'] == r.deadline.strftime('%Y%m%d')), '材料CD'] = r.material_cd
            df_mst = pandas.read_sql(sql=text('SELECT * FROM m_code.material_information'), con=engine.connect()).fillna("")
            for i, r in enumerate(df_mst.itertuples()):
                df.loc[(df['材料CD'] == r.material_code), '仕入先CD'] = r.supplier_code
                df.loc[(df['材料CD'] == r.material_code), '部品番号'] = r.parts_no
                df.loc[(df['材料CD'] == r.material_code), '厚'] = r.thickness
                df.loc[(df['材料CD'] == r.material_code), '巾'] = r.width
                df.loc[(df['材料CD'] == r.material_code), '長さ'] = r.length
                df.loc[(df['材料CD'] == r.material_code), 'ワークセンタ'] = r.wc
                df.loc[(df['材料CD'] == r.material_code), '請求先'] = r.billing_address
                df.loc[(df['材料CD'] == r.material_code), '払出先'] = r.payment_destination
                df.loc[(df['材料CD'] == r.material_code), '新材単価'] = r.new_material_price
                df.loc[(df['材料CD'] == r.material_code), '支給区分'] = r.provision_division
                df.loc[(df['材料CD'] == r.material_code), 'KLX工事NO'] = r.klx_construction_no
            no = "Y01"
            for i, r in enumerate(df.itertuples()):
                df.loc[(df['入庫日'] == r.入庫日), '納品番号'] = no
                no = no[1:3]
                if int(no) <= 8:
                    no = int(no) + 1
                    no = "Y0" + str(no)
                else:
                    no = int(no) + 1
                    no = "Y" + str(no)
            df = df.fillna("")
            IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
            Save_file1 = tkinter.filedialog.asksaveasfilename(initialfile=str(datetime.date.today()), initialdir=IDir,
                                                              title="保存箇所選択", filetypes=[("CSVファイル", "*.csv")])
            if len(Save_file1) == 0:
                return
            # データフレームの値をCSVファイルに抽出
            df.replace(0, "", inplace=True)
            df.replace(0.0, "", inplace=True)
            df.replace("0", "", inplace=True)
            df.replace("0.0", "", inplace=True)
            df.to_csv(Save_file1 + "_1280.csv", index=False, encoding='cp932')
            # hstへデータ移行
            df = df_master[["data_kinds", "parts_number", "purchase_day", "slip_no", "trader_code", "provision_quantity",
                            "material_price", "taking_out_price", "warehousing_number", "thickness", "width", "length", "input_day",
                            "delivery_record", "processor", "registration_date"]].copy()
            col_l = ["data_kinds", "parts_number", "purchase_day", "slip_no", "trader_code", "provision_quantity",
                     "material_price", "taking_out_price", "warehousing_number", "thickness", "width", "length", "input_day",
                     "delivery_record", "processor", "registration_date"]
            table_name = "t_price.material_claim_ytec_hst"
            sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            for r in df.itertuples():
                ans_l = []
                for c in col_l:
                    ans_l.append(getattr(r, c))
                Cur.execute(sql, ans_l)
            Cur.execute("delete from t_price.material_claim_ytec;")
            PGDB.commit()
            Cur.close()
            PGDB.close()
            tree.delete(*tree.get_children())
            for i, r in enumerate(tb_l):
                r.delete(0, tk.END)
            ck_1.deselect()
            messagebox.showinfo("完了", "処理完了")
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 内容削除
    def btn3_click():
        try:
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            Cur.execute("delete from t_price.material_claim_ytec;")
            PGDB.commit()
            Cur.close()
            PGDB.close()
            for i, r in enumerate(tb_l):
                r.delete(0, tk.END)
            tree.delete(*tree.get_children())
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 修正
    def btn4_click():
        try:
            df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_ytec'), con=engine.connect())
            if df.empty:
                return
            item = tree.focus()
            values = tree.item(item, "values")
            values = list(values)
            id = values[0]
            col_l = ["data_kinds", "parts_number", "purchase_day", "slip_no", "trader_code", "provision_quantity", "material_price",
                     "taking_out_price", "warehousing_number", "thickness", "width", "length", "input_day", "delivery_record",
                     "processor", "registration_date"]
            login_name = getpass.getuser()
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            try:
                for i, r in enumerate(tb_l):
                    if col_l[i] == "material_price" or col_l[i] == "thickness" or col_l[i] == "width" or col_l[i] == "length":
                        if r.get() != "":
                            Cur.execute(f'update t_price.material_claim_ytec set {col_l[i]} = %s where id = %s;', (float(r.get()), id,))
                            continue
                        else:
                            continue
                    elif col_l[i] == "provision_quantity" or col_l[i] == "taking_out_price" or col_l[i] == "warehousing_number" or col_l[i] == "delivery_record":
                        if r.get() != "":
                            Cur.execute(f'update t_price.material_claim_ytec set {col_l[i]} = %s where id = %s;', (int(r.get()), id,))
                            continue
                        else:
                            continue
                    elif col_l[i] == "purchase_day":
                        if r.get() != "":
                            Cur.execute(f'update t_price.material_claim_ytec set {col_l[i]} = %s where id = %s;', (r.get(), id,))
                            continue
                        else:
                            continue
                    elif col_l[i] == "processor":
                        Cur.execute(f'update t_price.material_claim_ytec set {col_l[i]} = %s where id = %s;', (login_name, id,))
                    elif col_l[i] == "registration_date":
                        Cur.execute(f'update t_price.material_claim_ytec set {col_l[i]} = %s where id = %s;',(datetime.datetime.now(), id,))
                    else:
                        Cur.execute(f'update t_price.material_claim_ytec set {col_l[i]} = %s where id = %s;', (r.get(), id,))
                PGDB.commit()
            except Exception as ex:
                Cur.close()
                PGDB.close()
                messagebox.showinfo("エラー", "登録中にエラーが発生しました。\n内容を確認してください。\n" + str(ex))
                return
            if bln1.get() is True:
                ans = 1
            else:
                ans = 0
            Cur.execute(f'update t_price.material_claim_ytec set content_check = %s where id = %s;', (int(ans), (id,)))
            PGDB.commit()
            Cur.close()
            PGDB.close()
            df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_ytec'), con=engine.connect())
            df = df[["id", "data_kinds", "parts_number", "purchase_day", "slip_no", "trader_code", "provision_quantity",
                     "material_price", "taking_out_price", "warehousing_number", "thickness", "width", "length",
                     "input_day", "delivery_record", "processor", "registration_date", "content_check"]].copy()
            df = df.sort_values(by=["purchase_day"], ascending=[True]).fillna("")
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
            for i, r in enumerate(tb_l):
                r.delete(0, tk.END)
            ck_1.deselect()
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
            if int(values[16]) == 0:
                ck_1.deselect()
            else:
                ck_1.select()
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
    sub_win_2.title("請求書突合確認_ワイテック")
    sub_win_2.geometry("1350x700")
    sub_frm_2 = ttk.Frame(sub_win_2)
    sub_frm_2.place(x=0, y=0, width=1350, height=700)
    l_tree = ["ID", "DATA種別", "品番", "仕入日", "伝票番号", "業者コード", "支給数", "材料単価", "持出単価", "枚数", "厚さ", "巾",
              "長さ", "入力日", "送り状重量", "処理者", "処理日", "内容確認"]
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
    tree.bind("<<TreeviewSelect>>", on_select)
    sub_win_2.columnconfigure(0, weight=1)
    sub_win_2.rowconfigure(0, weight=1)
    sub_frm_2.columnconfigure(1, weight=1)
    sub_btn1 = ttk.Button(sub_frm_2, text="インポート", width=100, command=btn1_click)
    sub_btn1.place(x=1240, y=10, width=80, height=30, anchor=tkinter.NW)
    sub_btn2 = ttk.Button(sub_frm_2, text="処理開始", width=100, command=btn2_click)
    sub_btn2.place(x=1140, y=650, width=80, height=30, anchor=tkinter.NW)
    sub_btn3 = ttk.Button(sub_frm_2, text="内容削除", width=100, command=btn3_click)
    sub_btn3.place(x=1240, y=650, width=80, height=30, anchor=tkinter.NW)
    df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_ytec'), con=engine.connect())
    df = df[["id", "data_kinds", "parts_number", "purchase_day", "slip_no", "trader_code", "provision_quantity",
             "material_price", "taking_out_price", "warehousing_number", "thickness", "width", "length", "input_day",
             "delivery_record", "processor", "registration_date", "content_check"]].copy().fillna("")
    tree.delete(*tree.get_children())
    i = 0
    for r in df.itertuples(index=False):
        tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
        if i & 1:
            tree.tag_configure(i, background="#CCFFFF")
        i = i + 1
    # 修正入力画面
    tb_l = []
    lb_l_1 = ["DATA種別", "品番", "仕入日", "伝票番号", "業者コード", "支給数", "材料単価", "持出単価", "枚数", "厚さ", "巾",
              "長さ", "入力日", "送り状重量", "処理者", "処理日"]
    sub_win_3 = tkinter.Tk()
    sub_win_3.title("請求書突合編集_ワイテック")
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
    bln1 = tkinter.BooleanVar(master=sub_frm_3)
    ck_1 = tkinter.Checkbutton(sub_win_3, text='確認済', variable=bln1, font=("", 15), command=btn4_click)
    ck_1.place(x=1200, y=650, width=100, height=30, anchor=tkinter.NW)
    sub_win_3.columnconfigure(0, weight=1)
    sub_win_3.rowconfigure(0, weight=1)
    sub_frm_3.columnconfigure(1, weight=1)
    # 最大化ボタンを無効にする
    sub_win_2.resizable(False, False)
    sub_win_3.resizable(False, False)
    sub_win_2.protocol("WM_DELETE_WINDOW", click_close)
    sub_win_3.protocol("WM_DELETE_WINDOW", click_close)
    sub_win_2.mainloop()
    sub_win_3.mainloop()
