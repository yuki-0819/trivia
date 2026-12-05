import os
import shutil
import io
import datetime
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
from sqlalchemy.orm.session import sessionmaker

def open():
    # DB接続
    file = os.getcwd() + '\config\db_conn_conf.txt'
    with io.open(fr'{file}', mode='r', encoding='utf-8') as f:
        lines = f.readlines()
        host = lines[0].strip().replace("host=", "")
        dbname = lines[1].strip().replace("database=", "")
        user = lines[2].strip().replace("user=", "")
        password = lines[3].strip().replace("password=", "")
        port = lines[4].strip().replace("port=", "")
    engine = create_engine(f'postgresql://{user}:{password}@{host}:{port}/{dbname}?client_encoding=utf8', isolation_level="AUTOCOMMIT")
    Parameter = "host=%s port=%s dbname=%s user=%s password=%s" % (host, port, dbname, user, password,)
    PGDB = psycopg2.connect(Parameter)
    Cur = PGDB.cursor()
    # 検索
    def btn1_click():
        office = cb.get()
        name = tb_3.get()
        if office == "" and name == "":
            messagebox.showinfo("エラー", "会社名か担当者名を入力してください")
            return
        df = pandas.read_sql(sql=text('SELECT * FROM m_code.contact_address_list'), con=engine.connect())
        if office != "" and name != "":
            df = df[(df['office_name'].str.contains(office)) & (df['manager_name'].str.contains(name))].sort_values('office_name', ascending=True).fillna("")
        elif office != "":
            df = df[(df['office_name'].str.contains(office))].sort_values('office_name', ascending=True).fillna("")
        elif name != "":
            df = df[(df['manager_name'].str.contains(name))].sort_values('office_name', ascending=True).fillna("")
        df = df[["id", "office_name", "manager_name", "position", "telephone_number", "short_telephone_number", "mail_address",
                 "post_code", "address", "remarks"]].copy()
        tree.delete(*tree.get_children())
        i = 0
        for r in df.itertuples(index=False):
            tree.insert("", "end", values=r, tags=(str(i),))
            if i & 1:
                tree.tag_configure(i, background="#CCFFFF")
            i = i + 1
    # 修正
    def btn2_click():
        col_l = ["office_name", "manager_name", "position", "telephone_number", "short_telephone_number", "mail_address",
                 "post_code", "address", "remarks"]
        item = tree.focus()
        values = tree.item(item, "values")
        id = values[0]
        t_l = []
        office = cb.get()
        name = tb_3.get()
        for r in tb_l:
            t_l.append(r.get())
        try:
            for i, r in enumerate(t_l):
                Cur.execute(f'update m_code.contact_address_list set {col_l[i]} = %s where id = %s;', (r, id,))
            PGDB.commit()
            df = pandas.read_sql(sql=text('SELECT * FROM m_code.contact_address_list'), con=engine.connect())
            if office != "" and name != "":
                df = df[(df['office_name'].str.contains(office)) & (df['manager_name'].str.contains(name))].sort_values('office_name', ascending=True).fillna("")
            elif office != "":
                df = df[(df['office_name'].str.contains(office))].sort_values('office_name', ascending=True).fillna("")
            elif name != "":
                df = df[(df['manager_name'].str.contains(name))].sort_values('office_name', ascending=True).fillna("")
            df = df[["id", "office_name", "manager_name", "position", "telephone_number", "short_telephone_number", "mail_address",
                     "post_code", "address", "remarks"]].copy()
            tree.delete(*tree.get_children())
            i = 0
            for r in df.itertuples(index=False):
                tree.insert("", "end", values=r, tags=(str(i),))
                if i & 1:
                    tree.tag_configure(i, background="#CCFFFF")
                i = i + 1
            messagebox.showinfo("完了", "修正完了")
        except Exception as ex:
            messagebox.showinfo("エラー", "修正中にエラーが発生しました。\n修正内容を確認してください。\n" + str(ex))
    # 追加
    def btn3_click():
        t_l = []
        for r in tb_l:
            t_l.append(r.get())
        if t_l[0] == "" and t_l[1] == "" and t_l[2] == "" and t_l[3] == "" and t_l[4] == "" and t_l[5] == "" and t_l[6] == "" and t_l[7] == "" and t_l[8] == "":
            return
        office = cb.get()
        name = tb_3.get()
        col_l = ["office_name", "manager_name", "position", "telephone_number", "short_telephone_number",
                 "mail_address", "post_code", "address", "remarks"]
        table_name = "m_code.contact_address_list"
        sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
        try:
            Cur.execute(sql, t_l)
            PGDB.commit()
            df = pandas.read_sql(sql=text('SELECT * FROM m_code.contact_address_list'), con=engine.connect())
            if office != "" and name != "":
                df = df[(df['office_name'].str.contains(office)) & (df['manager_name'].str.contains(name))].sort_values('office_name', ascending=True).fillna("")
            elif office != "":
                df = df[(df['office_name'].str.contains(office))].sort_values('office_name', ascending=True).fillna("")
            elif name != "":
                df = df[(df['manager_name'].str.contains(name))].sort_values('office_name', ascending=True).fillna("")
            tree.delete(*tree.get_children())
            df = df[["id", "office_name", "manager_name", "position", "telephone_number", "short_telephone_number", "mail_address",
                     "post_code", "address", "remarks"]].copy()
            i = 0
            for r in df.itertuples(index=False):
                tree.insert("", "end", values=r, tags=(str(i),))
                if i & 1:
                    tree.tag_configure(i, background="#CCFFFF")
                i = i + 1
            messagebox.showinfo("完了", "追加完了")
        except Exception as ex:
            messagebox.showinfo("エラー", "追加中にエラーが発生しました。\n内容を確認してください。\n" + str(ex))
    # 削除
    def btn4_click():
        if tb.get() == "":
            return
        Answer1 = messagebox.askyesno("確認", "選択されている番号を削除しますが、よろしいですか？")
        if Answer1 is False:
            return
        Cur.execute("delete from m_code.contact_address_list where id = %s;", (tb.get(),))
        PGDB.commit()
        office = cb.get()
        name = tb_3.get()
        if office != "" or name != "":
            df = pandas.read_sql(sql=text('SELECT * FROM m_code.contact_address_list'), con=engine.connect())
            if office != "" and name != "":
                df = df[(df['office_name'].str.contains(office)) & (df['manager_name'].str.contains(name))].sort_values('office_name', ascending=True).fillna("")
            elif office != "":
                df = df[(df['office_name'].str.contains(office))].sort_values('office_name', ascending=True).fillna("")
            elif name != "":
                df = df[(df['manager_name'].str.contains(name))].sort_values('office_name', ascending=True).fillna("")
            df = df[["id", "office_name", "manager_name", "position", "telephone_number", "short_telephone_number", "mail_address",
                     "post_code", "address", "remarks"]].copy()
            tree.delete(*tree.get_children())
            i = 0
            for r in df.itertuples(index=False):
                tree.insert("", "end", values=r, tags=(str(i),))
                if i & 1:
                    tree.tag_configure(i, background="#CCFFFF")
                i = i + 1
        messagebox.showinfo("完了", "削除完了")
    # インポート
    def btn5_click():
        IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
        open_file = tkinter.filedialog.askopenfilename(initialfile="", initialdir=IDir, title="ファイル選択", filetypes=[("XLSXファイル", "*.xlsx")])
        if len(open_file) == 0:
            return
        wb = openpyxl.load_workbook(open_file, read_only=False)
        ws = wb['inport']
        col_l = ["office_name", "manager_name", "position", "telephone_number", "short_telephone_number",
                 "mail_address", "post_code", "address", "remarks"]
        df = pandas.DataFrame(data=None, index=None, columns=col_l)
        y = 0
        while ws.cell(row=2 + y, column=1).value != None:
            t_l = []
            for x in range(1, 10):
                t_l.append(ws.cell(row=2 + y, column=0 + x).value)
            df.loc[len(df)] = t_l
            y += 1
        table_name = "m_code.contact_address_list"
        sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
        try:
            for r in df.itertuples():
                Cur.execute(sql, (r.office_name, r.manager_name, r.position, r.telephone_number, r.short_telephone_number, r.mail_address, r.post_code, r.address, r.remarks))
            PGDB.commit()
            office = cb.get()
            name = tb_3.get()
            if office != "" or name != "":
                df = pandas.read_sql(sql=text('SELECT * FROM m_code.contact_address_list'), con=engine.connect()).fillna("")
                if office != "" and name != "":
                    df = df[(df['office_name'].str.contains(office)) & (df['manager_name'].str.contains(name))].sort_values('office_name', ascending=True).fillna("")
                elif office != "":
                    df = df[(df['office_name'].str.contains(office))].sort_values('office_name', ascending=True).fillna("")
                elif name != "":
                    df = df[(df['manager_name'].str.contains(name))].sort_values('office_name', ascending=True).fillna("")
                df = df[["id", "office_name", "manager_name", "position", "telephone_number", "short_telephone_number", "mail_address",
                         "post_code", "address", "remarks"]].copy()
                tree.delete(*tree.get_children())
                i = 0
                for r in df.itertuples(index=False):
                    tree.insert("", "end", values=r, tags=(str(i),))
                    if i & 1:
                        tree.tag_configure(i, background="#CCFFFF")
                    i = i + 1
        except Exception as ex:
            messagebox.showinfo("エラー", "インポート中にエラーが発生しました。\n取込内容を確認してください。\n" + str(ex))
    # フォーマットエクスポート
    def btn6_click():
        file_name = "連絡先一覧.xlsx"
        copy_file_path = filedialog.asksaveasfilename(initialfile=file_name, defaultextension=".xlsx", filetypes=[("XLSX files", "*.xlsx")])
        if copy_file_path == "":
            return
        file_path = os.getcwd() + r'\program\form\contact_address_list.xlsx'
        shutil.copy2(file_path, copy_file_path)
    # 抜粋
    def on_select(ev):
        """Treeviewでアイテムが選択された時のコールバック"""
        # 選択されたアイテムの値を取得
        item = tree.focus()
        values = tree.item(item, "values")
        values = list(values)
        # 値をテキストボックスにセット
        i = 1
        for r in tb_l:
            r.delete(0, tk.END)
            r.insert(0, values[i])
            i += 1
    def click_close():
        Cur.close()
        PGDB.close()
        sub_win_2.destroy()
        sub_win_3.destroy()
    sub_win_2 = tkinter.Tk()
    sub_win_2.title("連絡先一覧")
    sub_win_2.geometry("1350x700")
    sub_frm_2 = ttk.Frame(sub_win_2)
    sub_frm_2.place(x=0, y=0, width=1350, height=700)
    l_tree = ["ID", "会社名", "担当者名", "役職", "電話番号", "短縮番号", "メールアドレス", "郵便番号", "住所", "備考"]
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
    sub_frm_2.columnconfigure(0, weight=1)
    sub_frm_2.rowconfigure(0, weight=1)
    sub_frm_2.columnconfigure(1, weight=1)
    # 修正入力画面
    tb_l = []
    lb_l_1 = ["会社名", "担当者名", "役職", "電話番号", "短縮番号", "メールアドレス", "役職", "住所", "備考"]
    sub_win_3 = tkinter.Tk()
    sub_win_3.title("連絡先編集画面")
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
    lb_2 = ttk.Label(sub_frm_2, text="会社名", font=("", 15))
    lb_2.place(x=10, y=10, width=70, height=30, anchor=tkinter.NW)
    ct = tkinter.StringVar()
    cb = ttk.Combobox(sub_frm_2, textvariable=ct, font=("", 15))
    Cur.execute("select office_name from m_code.contact_address_list order by office_name asc")
    cb['values'] = list(set(Cur))
    cb.bind('<<ComboboxSelected>>')
    cb.place(x=90, y=10, width=300, height=30, anchor=tkinter.NW)
    lb_3 = ttk.Label(sub_frm_2, text="担当者名", font=("", 15))
    lb_3.place(x=400, y=10, width=90, height=30, anchor=tkinter.NW)
    tb_3 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_3.place(x=500, y=10, width=200, height=30, anchor=tkinter.NW)
    sub_btn1 = ttk.Button(sub_frm_2, text="検索", width=100, command=btn1_click)
    sub_btn1.place(x=1250, y=10, width=80, height=30, anchor=tkinter.NW)
    sub_btn2 = ttk.Button(sub_frm_3, text="修正", width=100, command=btn2_click)
    sub_btn2.place(x=1240, y=570, width=80, height=30, anchor=tkinter.NW)
    sub_btn3 = ttk.Button(sub_frm_3, text="追加", width=100, command=btn3_click)
    sub_btn3.place(x=1240, y=610, width=80, height=30, anchor=tkinter.NW)
    lb = ttk.Label(sub_frm_3, text="ID", font=("", 15))
    lb.place(x=1150, y=650, width=30, height=30, anchor=tkinter.NW)
    tb = ttk.Entry(sub_frm_3, font=("", 15))
    tb.place(x=1180, y=650, width=50, height=30, anchor=tkinter.NW)
    sub_btn4 = ttk.Button(sub_frm_3, text="削除", width=100, command=btn4_click)
    sub_btn4.place(x=1240, y=650, width=80, height=30, anchor=tkinter.NW)
    sub_btn5 = ttk.Button(sub_frm_3, text="インポート", width=100, command=btn5_click)
    sub_btn5.place(x=1130, y=610, width=100, height=30, anchor=tkinter.NW)
    sub_btn6 = ttk.Button(sub_frm_3, text="入力フォーム出力", width=100, command=btn6_click)
    sub_btn6.place(x=1020, y=610, width=100, height=30, anchor=tkinter.NW)
    sub_frm_3.columnconfigure(0, weight=1)
    sub_frm_3.rowconfigure(0, weight=1)
    sub_frm_3.columnconfigure(1, weight=1)
    sub_win_2.protocol("WM_DELETE_WINDOW", click_close)
    sub_win_3.protocol("WM_DELETE_WINDOW", click_close)
    sub_win_2.resizable(False, False)
    sub_win_3.resizable(False, False)
    sub_frm_2.mainloop()
    sub_frm_3.mainloop()