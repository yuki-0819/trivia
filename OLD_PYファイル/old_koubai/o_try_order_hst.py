import os
import io
import datetime
import time
import socket
import getpass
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
                mes.insert(0, "内容修正中です")
                col_l = ["order_details", "no", "name", "application_date", "parts_no", "in_charge", "car_model",
                         "construction_no", "purpose", "material_type", "mtrl_standard", "thickness", "width", "length",
                         "deadline", "quick_payment", "quantity", "unit", "reference_no", "product_weight", "pitch",
                         "destination", "destination_code", "address", "billing_address", "ms_remarks", "file_laser",
                         "remarks", "request_reflection", "kg_price", "sheet_weight", "confirm_deadline",
                         "delivery_date", "mill_setting", "mill_delivery", "material_thin", "material_code",
                         "unit_price", "process_user", "processing_date"]
                PGDB = psycopg2.connect(parameter)
                Cur = PGDB.cursor()
                item = tree.focus()
                values = tree.item(item, "values")
                id = values[0]
                t_name = 't_material_order.try_material_hst'
                dt = datetime.datetime.now()
                user = getpass.getuser()
                try:
                    for i, r in enumerate(tb_l):
                        if col_l[i] == "application_date" or col_l[i] == "deadline" or col_l[i] == "confirm_deadline" or col_l[i] == "delivery_date":
                            if r.get() != "":
                                Cur.execute(f'update {t_name} set {col_l[i]} = %s where id = %s;', (r.get(), id,))
                            else:
                                Cur.execute(f'update {t_name} set {col_l[i]} = %s where id = %s;', (None, id,))
                        elif col_l[i] == "quantity" or col_l[i] == "reference_no" or col_l[i] == "pitch":
                            if r.get() != "":
                                Cur.execute(f'update {t_name} set {col_l[i]} = %s where id = %s;',
                                            (int(float(r.get())), id,))
                            else:
                                Cur.execute(f'update {t_name} set {col_l[i]} = %s where id = %s;', (None, id,))
                        elif col_l[i] == "product_weight" or col_l[i] == "kg_price" or col_l[i] == "sheet_weight" or col_l[i] == "unit_price":
                            if r.get() != "":
                                Cur.execute(f'update {t_name} set {col_l[i]} = %s where id = %s;',
                                            (float(r.get()), id,))
                            else:
                                Cur.execute(f'update {t_name} set {col_l[i]} = %s where id = %s;', (None, id,))
                        elif col_l[i] == "product_weight":
                            Cur.execute(f'update {t_name} set {col_l[i]} = %s where id = %s;', (user, id,))
                        elif col_l[i] == "processing_date":
                            Cur.execute(f'update {t_name} set {col_l[i]} = %s where id = %s;', (dt, id,))
                        else:
                            if r.get() != "":
                                Cur.execute(f'update {t_name} set {col_l[i]} = %s where id = %s;', (r.get(), id,))
                            else:
                                Cur.execute(f'update {t_name} set {col_l[i]} = %s where id = %s;', ("", id,))
                    PGDB.commit()
                    # システム注文修正
                    df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.try_material_hst'), con=engine.connect())
                    df = df[(df['processing_date'] == dt)].fillna("")
                    col_l_1 = ["order_details", "material_code", "parts_no", "mtrl_standard", "thickness", "width",
                               "length", "in_charge", "destination", "deadline", "quantity", "unit", "remarks",
                               "process_user", "processing_date"]
                    col_l_2 = ["order_no", "material_code", "parts_no", "standard", "thickness", "width", "length",
                               "order_source", "delivery_destination", "deadline", "quantity", "unit", "remarks",
                               "processor", "processing_date"]
                    table_name = 't_material_order.order_hst'
                    for r in df.itertuples():
                        id = "try_" + str(r.id)
                        for i, c in enumerate(col_l_1):
                            if c == "deadline":
                                if getattr(r, c) != "":
                                    Cur.execute(f'update {table_name} set {col_l_2[i]} = %s where order_id = %s;',
                                                (getattr(r, c), id,))
                                else:
                                    Cur.execute(f'update {table_name} set {col_l_2[i]} = %s where order_id = %s;',
                                                (None, id,))
                            elif c == "quantity":
                                if getattr(r, c) != "":
                                    Cur.execute(f'update {table_name} set {col_l_2[i]} = %s where order_id = %s;',
                                                (int(float(getattr(r, c))), id,))
                                else:
                                    Cur.execute(f'update {table_name} set {col_l_2[i]} = %s where order_id = %s;',
                                                (None, id,))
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
                    return
                o_no = tb_1.get()
                parts = tb_2.get()
                mtrl = tb_3.get()
                thic = tb_4.get()
                wid = tb_5.get()
                leng = tb_6.get()
                if tb_7.get() != "":
                    y_s_1 = int(tb_7.get())
                else:
                    y_s_1 = ""
                if tb_8.get() != "":
                    y_e_1 = int(tb_8.get())
                else:
                    y_e_1 = ""
                car = cb_10.get()
                if tb_11.get() != "":
                    y_s_2 = int(tb_11.get())
                else:
                    y_s_2 = ""
                if tb_12.get() != "":
                    y_e_2 = int(tb_12.get())
                else:
                    y_e_2 = ""
                df = pd.read_sql(sql=text('SELECT * FROM t_material_order.try_material_hst'), con=engine.connect())
                df = df[["id", "order_details", "no", "name", "application_date", "parts_no", "in_charge", "car_model",
                         "construction_no", "purpose", "material_type", "mtrl_standard", "thickness", "width", "length",
                         "deadline", "quick_payment", "quantity", "unit", "reference_no", "product_weight", "pitch",
                         "destination", "destination_code", "address", "billing_address", "ms_remarks", "file_laser",
                         "remarks", "request_reflection", "kg_price", "sheet_weight", "confirm_deadline",
                         "delivery_date", "mill_setting", "mill_delivery", "material_thin", "material_code",
                         "unit_price", "process_user", "processing_date"]].copy()
                if o_no != "":
                    df = df[(df['order_details'].str.contains(o_no))]
                if parts != "":
                    df = df[(df['parts_no'].str.contains(parts))]
                if mtrl != "":
                    df = df[(df['mtrl_standard'].str.contains(mtrl))]
                if thic != "":
                    df = df[(df['thickness'] == thic)]
                    if wid != "":
                        df = df[(df['width'] == wid)]
                        if leng != "":
                            df = df[(df['length'] == leng)]
                elif wid != "":
                    df = df[(df['width'] == wid)]
                    if leng != "":
                        df = df[(df['length'] == leng)]
                elif leng != "":
                    df = df[(df['length'] == leng)]
                if y_s_1 != "" and y_e_1 != "":
                    dt_s = datetime.date(int(str(y_s_1)[0:4]), int(str(y_s_1)[4:6]), int(str(y_s_1)[6:8]))
                    dt_e = datetime.date(int(str(y_e_1)[0:4]), int(str(y_e_1)[4:6]), int(str(y_e_1)[6:8]))
                    df = df[(df['deadline'] >= dt_s) & (df['deadline'] <= dt_e)]
                if car != "":
                    df = df[(df['car_model'].str.contains(car))]
                if y_s_2 != "" and y_e_2 != "":
                    dt_s = datetime.date(int(str(y_s_2)[0:4]), int(str(y_s_2)[4:6]), int(str(y_s_2)[6:8]))
                    dt_e = datetime.date(int(str(y_e_2)[0:4]), int(str(y_e_2)[4:6]), int(str(y_e_2)[6:8]))
                    df = df[(df['delivery_date'] >= dt_s) & (df['delivery_date'] <= dt_e)]
                df = df.sort_values(by=['deadline', 'parts_no'], ascending=[True, True]).fillna("")
                tree.delete(*tree.get_children())
                i = 0
                for r in df.itertuples(index=False):
                    tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                    if i & 1:
                        tree.tag_configure(i, background="#CCFFFF")
                    if str(r.request_reflection) == "未確認":
                        tree.tag_configure(i, background="#4AF06E")
                    i = i + 1
                for r in tb_l:
                    r.delete(0, tk.END)
                if saved_selection:
                    tree.selection_add(saved_selection)
                    tree.focus(saved_selection)
                    tree.selection_set(saved_selection)
                sub_win_3.destroy()
                mes.delete(0, tk.END)
                mes.insert(0, "修正完了しました")
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # 検索
        def btn2_click():
            try:
                mes.delete(0, tk.END)
                mes.insert(0, "検索中です")
                o_no = tb_1.get()
                parts = tb_2.get()
                mtrl = tb_3.get()
                thic = tb_4.get()
                wid = tb_5.get()
                leng = tb_6.get()
                req = cb_14.get()
                if tb_7.get() != "":
                    y_s_1 = int(tb_7.get())
                else:
                    y_s_1 = ""
                if tb_8.get() != "":
                    y_e_1 = int(tb_8.get())
                else:
                    y_e_1 = ""
                car = cb_10.get()
                if tb_11.get() != "":
                    y_s_2 = int(tb_11.get())
                else:
                    y_s_2 = ""
                if tb_12.get() != "":
                    y_e_2 = int(tb_12.get())
                else:
                    y_e_2 = ""
                df = pd.read_sql(sql=text('SELECT * FROM t_material_order.try_material_hst'), con=engine.connect())
                df = df[["id", "order_details", "no", "name", "application_date", "parts_no", "in_charge", "car_model",
                         "construction_no", "purpose", "material_type", "mtrl_standard", "thickness", "width", "length",
                         "deadline", "quick_payment", "quantity", "unit", "reference_no", "product_weight", "pitch",
                         "destination", "destination_code", "address", "billing_address", "ms_remarks", "file_laser",
                         "remarks", "request_reflection", "kg_price", "sheet_weight", "confirm_deadline",
                         "delivery_date", "mill_setting", "mill_delivery", "material_thin", "material_code",
                         "unit_price", "process_user", "processing_date"]].copy()
                if o_no != "":
                    df = df[(df['order_details'].str.contains(o_no))]
                if parts != "":
                    df = df[(df['parts_no'].str.contains(parts))]
                if mtrl != "":
                    df = df[(df['mtrl_standard'].str.contains(mtrl))]
                if thic != "":
                    df = df[(df['thickness'] == thic)]
                    if wid != "":
                        df = df[(df['width'] == wid)]
                        if leng != "":
                            df = df[(df['length'] == leng)]
                elif wid != "":
                    df = df[(df['width'] == wid)]
                    if leng != "":
                        df = df[(df['length'] == leng)]
                elif leng != "":
                    df = df[(df['length'] == leng)]
                if y_s_1 != "" and y_e_1 != "":
                    dt_s = datetime.date(int(str(y_s_1)[0:4]), int(str(y_s_1)[4:6]), int(str(y_s_1)[6:8]))
                    dt_e = datetime.date(int(str(y_e_1)[0:4]), int(str(y_e_1)[4:6]), int(str(y_e_1)[6:8]))
                    df = df[(df['deadline'] >= dt_s) & (df['deadline'] <= dt_e)]
                if car != "":
                    df = df[(df['car_model'].str.contains(car))]
                if y_s_2 != "" and y_e_2 != "":
                    dt_s = datetime.date(int(str(y_s_2)[0:4]), int(str(y_s_2)[4:6]), int(str(y_s_2)[6:8]))
                    dt_e = datetime.date(int(str(y_e_2)[0:4]), int(str(y_e_2)[4:6]), int(str(y_e_2)[6:8]))
                    df = df[(df['delivery_date'] >= dt_s) & (df['delivery_date'] <= dt_e)]
                if req != "":
                    df = df[(df['request_reflection'] == req)]
                df = df.sort_values(by=['deadline', 'parts_no'], ascending=[True, True]).fillna("")
                tree.delete(*tree.get_children())
                i = 0
                for r in df.itertuples(index=False):
                    tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                    if i & 1:
                        tree.tag_configure(i, background="#CCFFFF")
                    if str(r.request_reflection) == "未確認":
                        tree.tag_configure(i, background="#4AF06E")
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
                o_no = tb_1.get()
                parts = tb_2.get()
                mtrl = tb_3.get()
                thic = tb_4.get()
                wid = tb_5.get()
                leng = tb_6.get()
                if tb_7.get() != "":
                    y_s_1 = int(tb_7.get())
                else:
                    y_s_1 = ""
                if tb_8.get() != "":
                    y_e_1 = int(tb_8.get())
                else:
                    y_e_1 = ""
                car = cb_10.get()
                if tb_11.get() != "":
                    y_s_2 = int(tb_11.get())
                else:
                    y_s_2 = ""
                if tb_12.get() != "":
                    y_e_2 = int(tb_12.get())
                else:
                    y_e_2 = ""
                df = pd.read_sql(sql=text('SELECT * FROM t_material_order.try_material_hst'), con=engine.connect())
                df = df[["id", "order_details", "no", "name", "application_date", "parts_no", "in_charge", "car_model",
                         "construction_no", "purpose", "material_type", "mtrl_standard", "thickness", "width", "length",
                         "deadline", "quick_payment", "quantity", "unit", "reference_no", "product_weight", "pitch",
                         "destination", "destination_code", "address", "billing_address", "ms_remarks", "file_laser",
                         "remarks", "request_reflection", "kg_price", "sheet_weight", "confirm_deadline",
                         "delivery_date", "mill_setting", "mill_delivery", "material_thin", "material_code",
                         "unit_price", "process_user", "processing_date"]].copy()
                if o_no != "":
                    df = df[(df['order_details'].str.contains(o_no))]
                if parts != "":
                    df = df[(df['parts_no'].str.contains(parts))]
                if mtrl != "":
                    df = df[(df['mtrl_standard'].str.contains(mtrl))]
                if thic != "":
                    df = df[(df['thickness'] == thic)]
                    if wid != "":
                        df = df[(df['width'] == wid)]
                        if leng != "":
                            df = df[(df['length'] == leng)]
                elif wid != "":
                    df = df[(df['width'] == wid)]
                    if leng != "":
                        df = df[(df['length'] == leng)]
                elif leng != "":
                    df = df[(df['length'] == leng)]
                if y_s_1 != "" and y_e_1 != "":
                    dt_s = datetime.date(int(str(y_s_1)[0:4]), int(str(y_s_1)[4:6]), int(str(y_s_1)[6:8]))
                    dt_e = datetime.date(int(str(y_e_1)[0:4]), int(str(y_e_1)[4:6]), int(str(y_e_1)[6:8]))
                    df = df[(df['deadline'] >= dt_s) & (df['deadline'] <= dt_e)]
                if car != "":
                    df = df[(df['car_model'].str.contains(car))]
                if y_s_2 != "" and y_e_2 != "":
                    dt_s = datetime.date(int(str(y_s_2)[0:4]), int(str(y_s_2)[4:6]), int(str(y_s_2)[6:8]))
                    dt_e = datetime.date(int(str(y_e_2)[0:4]), int(str(y_e_2)[4:6]), int(str(y_e_2)[6:8]))
                    df = df[(df['delivery_date'] >= dt_s) & (df['delivery_date'] <= dt_e)]
                df = df.sort_values(by=['deadline', 'parts_no'], ascending=[True, True]).fillna("").drop('id', axis=1)
                Array1 = df.values.tolist()
                col_l = ["注文番号", "申請No", "申請者名", "申請日", "部品番号", "担当者", "車種", "工事番号", "目的", "材料種類",
                         "材質", "板厚", "幅", "長さ", "希望納期", "短納期の理由", "数量", "単位", "参考台数", "製品重量", "ピッチ",
                         "搬入先", "搬入先コード", "搬入先住所", "請求先", "メーカー連絡", "レーザー図面", "特記事項",
                         "通い箱反映状況", "kg単価", "払出重量", "確定納期", "納品日", "ミル_設定", "ミル_納品", "薄引き審査",
                         "材料コード", "材料単価", "処理者", "処理日"]
                wb = openpyxl.Workbook()
                ws = wb.create_sheet(index=0, title="export")
                for i, c in enumerate(col_l):
                    ws.cell(row=1, column=1 + i).value = c
                for y, row in enumerate(Array1):
                    for x, cell in enumerate(row):
                        ws.cell(row=2 + y, column=1 + x, value=Array1[y][x])
                IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
                Save_file1 = tkinter.filedialog.asksaveasfilename(initialfile="トライ材材発注履歴", initialdir=IDir,
                                                                  title="保存箇所選択", filetypes=[("Excelファイル", "*.xlsx")])
                if len(Save_file1) == 0:
                    wb.close()
                    return
                Save = Save_file1 + ".xlsx"
                wb.save(Save)
                wb.close()
                mes.delete(0, tk.END)
                mes.insert(0, "出力完了しました")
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
                # 修正入力画面
                global tb_l
                tb_l = []
                lb_l_1 = ["注文番号", "申請No", "申請者名", "申請日", "部品番号", "担当者", "車種", "工事番号", "目的",
                          "材料種類",
                          "材質", "板厚", "幅", "長さ", "希望納期", "短納期の理由", "数量"]
                lb_l_2 = ["単位", "参考台数", "製品重量", "ピッチ", "搬入先", "搬入先コード", "搬入先住所", "請求先",
                          "メーカー連絡",
                          "レーザー図面", "特記事項", "通い箱反映状況", "kg単価", "払出重量", "確定納期", "納品日",
                          "ミル_設定"]
                lb_l_3 = ["ミル_納品", "薄引き審査", "材料コード", "材料単価", "処理者", "処理日"]
                global sub_win_3
                sub_win_3 = tkinter.Tk()
                sub_win_3.title("トライ材発注履歴_編集")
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
                y = 0
                for i2 in lb_l_2:
                    lb = ttk.Label(sub_frm_3, text=i2, font=("", 15))
                    lb.place(x=400, y=10 + y, width=150, height=30, anchor=tkinter.NW)
                    tb = ttk.Entry(sub_frm_3, font=("", 15))
                    tb.place(x=560, y=10 + y, width=200, height=30, anchor=tkinter.NW)
                    tb_l.append(tb)
                    y += 40
                y = 0
                for i3 in lb_l_3:
                    lb = ttk.Label(sub_frm_3, text=i3, font=("", 15))
                    lb.place(x=800, y=10 + y, width=150, height=30, anchor=tkinter.NW)
                    tb = ttk.Entry(sub_frm_3, font=("", 15))
                    tb.place(x=960, y=10 + y, width=200, height=30, anchor=tkinter.NW)
                    tb_l.append(tb)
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
        sub_win_2.title("トライ材発注履歴_一覧")
        sub_win_2.geometry("1350x700")
        sub_frm_2 = ttk.Frame(sub_win_2)
        sub_frm_2.place(x=0, y=0, width=1350, height=700)
        l_tree = ["ID", "注文番号", "申請No", "申請者名", "申請日", "部品番号", "担当者", "車種", "工事番号", "目的", "材料種類",
                  "材質", "板厚", "幅", "長さ", "希望納期", "短納期の理由", "数量", "単位", "参考台数", "製品重量", "ピッチ",
                  "搬入先", "搬入先コード", "搬入先住所", "請求先", "メーカー連絡", "レーザー図面", "特記事項", "通い箱反映状況",
                  "kg単価", "払出重量", "確定納期", "納品日", "ミル_設定", "ミル_納品", "薄引き審査", "材料コード", "材料単価",
                  "処理者", "処理日"]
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
        tree.place(x=10, y=140, height=500, width=1330,)
        scroll = tkinter.Scrollbar(tree, orient=tkinter.VERTICAL, command=tree.yview)
        scroll.pack(side=tkinter.RIGHT, fill="y")
        tree["yscrollcommand"] = scroll.set
        scroll2 = tkinter.Scrollbar(tree, orient=tkinter.HORIZONTAL, command=tree.xview)
        scroll2.pack(side=tkinter.BOTTOM, fill="x")
        tree["xscrollcommand"] = scroll2.set
        # ツリーでアイテムが選択されたときにon_select関数を呼び出すように設定
        #tree.bind("<<TreeviewSelect>>", on_select)
        tree.bind("<Double-1>", on_select)
        sub_win_2.columnconfigure(0, weight=1)
        sub_win_2.rowconfigure(0, weight=1)
        sub_frm_2.columnconfigure(1, weight=1)
        lb_1 = ttk.Label(sub_frm_2, text="注文番号", font=("", 15))
        lb_1.place(x=10, y=10, width=80, height=30, anchor=tkinter.NW)
        tb_1 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_1.place(x=100, y=10, width=100, height=30, anchor=tkinter.NW)
        lb_2 = ttk.Label(sub_frm_2, text="部品番号", font=("", 15))
        lb_2.place(x=210, y=10, width=80, height=30, anchor=tkinter.NW)
        tb_2 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_2.place(x=300, y=10, width=150, height=30, anchor=tkinter.NW)
        lb_3 = ttk.Label(sub_frm_2, text="材質", font=("", 15))
        lb_3.place(x=460, y=10, width=50, height=30, anchor=tkinter.NW)
        tb_3 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_3.place(x=520, y=10, width=200, height=30, anchor=tkinter.NW)
        lb_4 = ttk.Label(sub_frm_2, text="板厚", font=("", 15))
        lb_4.place(x=730, y=10, width=50, height=30, anchor=tkinter.NW)
        tb_4 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_4.place(x=790, y=10, width=50, height=30, anchor=tkinter.NW)
        lb_5 = ttk.Label(sub_frm_2, text="巾", font=("", 15))
        lb_5.place(x=850, y=10, width=50, height=30, anchor=tkinter.NW)
        tb_5 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_5.place(x=910, y=10, width=80, height=30, anchor=tkinter.NW)
        lb_6 = ttk.Label(sub_frm_2, text="長さ", font=("", 15))
        lb_6.place(x=1000, y=10, width=50, height=30, anchor=tkinter.NW)
        tb_6 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_6.place(x=1060, y=10, width=80, height=30, anchor=tkinter.NW)
        lb_7 = ttk.Label(sub_frm_2, text="希望納期", font=("", 15))
        lb_7.place(x=10, y=50, width=90, height=30, anchor=tkinter.NW)
        tb_7 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_7.place(x=110, y=50, width=140, height=30, anchor=tkinter.NW)
        lb_8 = ttk.Label(sub_frm_2, text="～", font=("", 15))
        lb_8.place(x=260, y=50, width=30, height=30, anchor=tkinter.NW)
        tb_8 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_8.place(x=300, y=50, width=140, height=30, anchor=tkinter.NW)
        lb_9 = ttk.Label(sub_frm_2, text="（YYYYMMDD）", font=("", 12))
        lb_9.place(x=450, y=50, width=120, height=30, anchor=tkinter.NW)
        pgdb = psycopg2.connect(parameter)
        cur = pgdb.cursor()
        lb_10 = ttk.Label(sub_frm_2, text="車種", font=("", 15))
        lb_10.place(x=580, y=50, width=50, height=30, anchor=tkinter.NW)
        ct_10 = tkinter.StringVar()
        cb_10 = ttk.Combobox(sub_frm_2, textvariable=ct_10, font=("", 15))
        cur.execute("select car_model from t_material_order.try_material_hst")
        i_l = []
        for item in list(set(cur)):
            if item == '':
                continue
            item_mod = item[0].replace("{", "").replace("}", "")
            i_l.append(item_mod)
        cb_10['values'] = sorted(i_l)
        cb_10.bind('<<ComboboxSelected>>')
        cb_10.place(x=640, y=50, width=150, height=30, anchor=tkinter.NW)
        cur.close()
        pgdb.close()
        lb_11 = ttk.Label(sub_frm_2, text="納品日", font=("", 15))
        lb_11.place(x=800, y=50, width=90, height=30, anchor=tkinter.NW)
        tb_11 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_11.place(x=900, y=50, width=140, height=30, anchor=tkinter.NW)
        lb_12 = ttk.Label(sub_frm_2, text="～", font=("", 15))
        lb_12.place(x=1050, y=50, width=30, height=30, anchor=tkinter.NW)
        tb_12 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_12.place(x=1090, y=50, width=140, height=30, anchor=tkinter.NW)
        lb_13 = ttk.Label(sub_frm_2, text="（YYYYMMDD）", font=("", 12))
        lb_13.place(x=1240, y=50, width=120, height=30, anchor=tkinter.NW)
        lb_14 = ttk.Label(sub_frm_2, text="通い箱反映状況", font=("", 15))
        lb_14.place(x=10, y=90, width=150, height=30, anchor=tkinter.NW)
        ct_14 = tkinter.StringVar()
        cb_14 = ttk.Combobox(sub_frm_2, textvariable=ct_14, font=("", 15))
        cb_14['values'] = ["未確認", "反映済"]
        cb_14.bind('<<ComboboxSelected>>')
        cb_14.place(x=170, y=90, width=100, height=30, anchor=tkinter.NW)
        sub_btn2 = ttk.Button(sub_frm_2, text="検索", width=100, command=btn2_click)
        sub_btn2.place(x=1170, y=10, width=60, height=30, anchor=tkinter.NW)
        sub_btn3 = ttk.Button(sub_frm_2, text="出力", width=100, command=btn3_click)
        sub_btn3.place(x=1250, y=10, width=60, height=30, anchor=tkinter.NW)
        mes = ttk.Entry(sub_frm_2, font=("", 15))
        mes.place(x=20, y=650, width=1300, height=30, anchor=tkinter.NW)
        sub_win_2.protocol("WM_DELETE_WINDOW", click_close)
        sub_win_2.resizable(False, False)
        sub_win_2.mainloop()
    except Exception as ex:
        from program import p_error_proc
        p_error_proc.open(ex)
