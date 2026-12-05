import os
import io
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
import oracledb
oracledb.init_oracle_client()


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

# 検索
def btn1_click():
    def convert_to_int(val):
        try:
            return int(val)
        except ValueError:
            return val
    name = tb_1.get()
    model = tb_2.get()
    if tb_3.get() != "":
        s_year = int(tb_3.get())
    else:
        s_year = ""
    if tb_4.get() != "":
        e_year = int(tb_4.get())
    else:
        e_year = ""
    code = str(cb.get())
    df_hst = pandas.read_sql(sql=text('SELECT * FROM t_achievements.purchased_items_old'), con=engine.connect())
    df_hst = df_hst.sort_values('order_number', ascending=True).fillna("")
    if name != "":
        df_hst['year'] = "20" + df_hst['issue_day'].astype(str)
        df_hst = df_hst[(df_hst['product_name'].str.contains(name))]
        df_hst = df_hst.sort_values(by=['order_number', 'year'], ascending=[True, True])
        df_hst = df_hst.drop('year', axis=1)
    if model != "":
        df_hst['year'] = "20" + df_hst['issue_day'].astype(str)
        df_hst = df_hst[(df_hst['model'].str.contains(model))]
        df_hst = df_hst.sort_values(by=['order_number', 'year'], ascending=[True, True])
        df_hst = df_hst.drop('year', axis=1)
    if s_year != "" and e_year != "":
        df_hst['year'] = "20" + df_hst['issue_day'].astype(str)
        df_hst['year'] = df_hst['year'].str.strip()
        df_hst['year'] = df_hst['year'].apply(convert_to_int)
        df_hst = df_hst[pandas.to_numeric(df_hst['year'], errors='coerce').notnull()]
        df_hst = df_hst[(df_hst['year'] >= s_year) & (df_hst['year'] <= e_year)]
        df_hst = df_hst.sort_values(by=['order_number', 'year'], ascending=[True, True])
        df_hst = df_hst.drop('year', axis=1)
    if code != "":
        df_hst['year'] = "20" + df_hst['issue_day'].astype(str)
        df_hst = df_hst[(df_hst['suppliers_code'] == code)]
        df_hst = df_hst.sort_values(by=['order_number', 'year'], ascending=[True, True])
        df_hst = df_hst.drop('year', axis=1)
    if df_hst.empty:
        messagebox.showinfo("エラー", "検索しましたが、該当の物品はありませんでした")
        return
    row_count = df_hst.shape[0]
    if int(row_count) >= 10000:
        ans = messagebox.askyesno("確認", "件数が10000件を超えていますが、続けますか？")
        if ans is False:
            return
    tree.delete(*tree.get_children())
    i = 0
    for r in df_hst.itertuples(index=False):
        tree.insert("", "end", values=r, tags=(str(i),))
        if i & 1:
            tree.tag_configure(i, background="#CCFFFF")
        i = i + 1

# 出力
def btn2_click():
    def convert_to_int(val):
        try:
            return int(val)
        except ValueError:
            return val
    name = tb_1.get()
    model = tb_2.get()
    if tb_3.get() != "":
        s_year = int(tb_3.get())
    else:
        s_year = ""
    if tb_4.get() != "":
        e_year = int(tb_4.get())
    else:
        e_year = ""
    code = str(cb.get())
    df_hst = pandas.read_sql(sql=text('SELECT * FROM t_achievements.purchased_items_old'), con=engine.connect())
    df_hst = df_hst.sort_values('order_number', ascending=True).fillna("")
    if name != "":
        df_hst['year'] = "20" + df_hst['issue_day'].astype(str)
        df_hst = df_hst[(df_hst['product_name'].str.contains(name))]
        df_hst = df_hst.sort_values(by=['order_number', 'year'], ascending=[True, True])
        df_hst = df_hst.drop('year', axis=1)
    if model != "":
        df_hst['year'] = "20" + df_hst['issue_day'].astype(str)
        df_hst = df_hst[(df_hst['model'].str.contains(model))]
        df_hst = df_hst.sort_values(by=['order_number', 'year'], ascending=[True, True])
        df_hst = df_hst.drop('year', axis=1)
    if s_year != "" and e_year != "":
        df_hst['year'] = "20" + df_hst['issue_day'].astype(str)
        df_hst['year'] = df_hst['year'].str.strip()
        df_hst['year'] = df_hst['year'].apply(convert_to_int)
        df_hst = df_hst[pandas.to_numeric(df_hst['year'], errors='coerce').notnull()]
        df_hst = df_hst[(df_hst['year'] >= s_year) & (df_hst['year'] <= e_year)]
        df_hst = df_hst.sort_values(by=['order_number', 'year'], ascending=[True, True])
        df_hst = df_hst.drop('year', axis=1)
    if code != "":
        df_hst['year'] = "20" + df_hst['issue_day'].astype(str)
        df_hst = df_hst[(df_hst['suppliers_code'] == code)]
        df_hst = df_hst.sort_values(by=['order_number', 'year'], ascending=[True, True])
        df_hst = df_hst.drop('year', axis=1)
    array = df_hst.values.tolist()
    col_l = ["注文番号", "振替先コード", "取引先コード", "品名コード", "品名", "型式・寸法", "要求部門コード", "要求担当者",
             "発注部門コード", "納入場所コード", "予算番号", "単位", "発行日", "要求納期", "要求員数", "要求重量", "発注日", "指定納期",
             "指定員数", "指定重量", "入庫日", "入庫員数", "入庫重量", "計上年月", "単価", "金額", "完納区分", "入庫回数",
             "単価暫定区分", "発注区分", "T番", "修正区分", "勘定科目コード", "勘定区分", "支払条件", "員数番号", "消費税区分",
             "工事番号下2桁", "購買処理フラグ", "削除フラグ"]
    wb = openpyxl.Workbook()
    ws = wb.create_sheet(index=0, title="export")
    for i, c in enumerate(col_l):
        ws.cell(row=1, column=1 + i).value = c
    for y, row in enumerate(array):
        for x, cell in enumerate(row):
            ws.cell(row=2 + y, column=1 + x, value=array[y][x])
    IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
    Save_file1 = tkinter.filedialog.asksaveasfilename(initialfile="消耗品購入実績履歴_CUTE2", initialdir=IDir,
                                                      title="保存箇所選択", filetypes=[("Excelファイル", "*.xlsx")])
    if len(Save_file1) == 0:
        wb.close()
        return
    Save = Save_file1 + ".xlsx"
    wb.save(Save)
    wb.close()

# メーカー名更新
def btn3_click(ev):
    code = str(cb.get())
    params = oracledb.ConnectParams(host="172.16.10.24", port=1521, sid="KLKBORCL")
    conn = oracledb.connect(user="KLKBUSER", password="KLKBUSER", params=params, encoding="UTF-8")
    query = 'SELECT * FROM KLKBUSER.KLKTTORI'
    df = pandas.read_sql(sql=query, con=conn)
    df_ans = df[(df['TORI_TORICD'] == code)]
    name = ""
    for r in df_ans.itertuples():
        name = str(r.TORI_TORIRY)
        break
    lb_8.config(text=name)

def click_close():
    sub_win_2.destroy()

# 確認画面
sub_win_2 = tkinter.Tk()
sub_win_2.title("消耗品購入実績履歴_CUTE2")
sub_win_2.geometry("1350x700")
sub_frm_2 = ttk.Frame(sub_win_2)
sub_frm_2.place(x=0, y=0, width=1350, height=700)
l_tree = ["注文番号", "振替先コード", "取引先コード", "品名コード", "品名", "型式・寸法", "要求部門コード", "要求担当者", "発注部門コード",
          "納入場所コード", "予算番号", "単位", "発行日", "要求納期", "要求員数", "要求重量", "発注日", "指定納期", "指定員数",
          "指定重量", "入庫日", "入庫員数", "入庫重量", "計上年月", "単価", "金額", "完納区分", "入庫回数", "単価暫定区分", "発注区分",
          "T番", "修正区分", "勘定科目コード", "勘定区分", "支払条件", "員数番号", "消費税区分", "工事番号下2桁", "購買処理フラグ",
          "削除フラグ"]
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
tree.place(x=10, y=90, height=600, width=1330, )
scroll = tkinter.Scrollbar(tree, orient=tkinter.VERTICAL, command=tree.yview)
scroll.pack(side=tkinter.RIGHT, fill="y")
tree["yscrollcommand"] = scroll.set
scroll2 = tkinter.Scrollbar(tree, orient=tkinter.HORIZONTAL, command=tree.xview)
scroll2.pack(side=tkinter.BOTTOM, fill="x")
tree["xscrollcommand"] = scroll2.set
sub_win_2.columnconfigure(0, weight=1)
sub_win_2.rowconfigure(0, weight=1)
sub_frm_2.columnconfigure(1, weight=1)
lb_1 = ttk.Label(sub_frm_2, text="品名", font=("", 15))
lb_1.place(x=10, y=10, width=50, height=30, anchor=tkinter.NW)
tb_1 = ttk.Entry(sub_frm_2, font=("", 15))
tb_1.place(x=70, y=10, width=350, height=30, anchor=tkinter.NW)
lb_2 = ttk.Label(sub_frm_2, text="型式・寸法", font=("", 15))
lb_2.place(x=440, y=10, width=100, height=30, anchor=tkinter.NW)
tb_2 = ttk.Entry(sub_frm_2, font=("", 15))
tb_2.place(x=550, y=10, width=350, height=30, anchor=tkinter.NW)
lb_7 = ttk.Label(sub_frm_2, text="取引先コード", font=("", 15))
lb_7.place(x=910, y=10, width=120, height=30, anchor=tkinter.NW)
pgdb = psycopg2.connect(Parameter)
cur = pgdb.cursor()
ct = tkinter.StringVar()
cb = ttk.Combobox(sub_frm_2, textvariable=ct, font=("", 15))
cur.execute("select suppliers_code from t_achievements.purchased_items_old")
i_l = []
for item in list(set(cur)):
    item_mod = item[0].replace("{", "").replace("}", "")
    i_l.append(item_mod)
cb['values'] = sorted(i_l)
cb.bind('<<ComboboxSelected>>', btn3_click)
cb.bind("<FocusOut>", btn3_click)
cb.place(x=1040, y=10, width=80, height=30, anchor=tkinter.NW)
cur.close()
pgdb.close()
lb_8 = ttk.Label(sub_frm_2, text="", font=("", 12))
lb_8.place(x=1130, y=10, width=200, height=30, anchor=tkinter.NW)
lb_3 = ttk.Label(sub_frm_2, text="発行日", font=("", 15))
lb_3.place(x=10, y=50, width=80, height=30, anchor=tkinter.NW)
tb_3 = ttk.Entry(sub_frm_2, font=("", 15))
tb_3.place(x=100, y=50, width=130, height=30, anchor=tkinter.NW)
lb_4 = ttk.Label(sub_frm_2, text="～", font=("", 15))
lb_4.place(x=240, y=50, width=30, height=30, anchor=tkinter.NW)
tb_4 = ttk.Entry(sub_frm_2, font=("", 15))
tb_4.place(x=280, y=50, width=130, height=30, anchor=tkinter.NW)
lb_5 = ttk.Label(sub_frm_2, text="（YYYYMMDD）", font=("", 12))
lb_5.place(x=420, y=50, width=120, height=30, anchor=tkinter.NW)
lb_6 = ttk.Label(sub_frm_2, text="※品名、型式・寸法の文字は全角以外（半角のみ）で検索可能", font=("", 12))
lb_6.place(x=550, y=50, width=450, height=30, anchor=tkinter.NW)
sub_btn1 = ttk.Button(sub_frm_2, text="検索", width=100, command=btn1_click)
sub_btn1.place(x=1170, y=50, width=60, height=30, anchor=tkinter.NW)
sub_btn2 = ttk.Button(sub_frm_2, text="出力", width=100, command=btn2_click)
sub_btn2.place(x=1250, y=50, width=60, height=30, anchor=tkinter.NW)
sub_win_2.protocol("WM_DELETE_WINDOW", click_close)
sub_win_2.resizable(False, False)
sub_win_2.mainloop()
