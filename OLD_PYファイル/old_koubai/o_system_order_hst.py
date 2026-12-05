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
import openpyxl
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

    # 修正
    def btn1_click():
        try:
            mes.delete(0, tk.END)
            mes.insert(0, "内容修正中です")
            col_l = ["order_no", "material_code", "parts_no", "standard", "thickness", "width", "length", "order_source",
                     "delivery_destination", "deadline", "quantity", "unit", "deadline_change", "quantity_change",
                     "quantity_achievements", "remarks", "processor", "processing_date"]
            table_name = "t_material_order.order_hst"
            login = str(getpass.getuser())
            dt = datetime.datetime.now()
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            item = tree.focus()
            values = tree.item(item, "values")
            no = values[0]
            try:
                for i, r in enumerate(tb_l):
                    if i == 16:
                        Cur.execute(f'update {table_name} set {col_l[i]} = %s where order_id = %s;', (login, no,))
                    elif i == 17:
                        Cur.execute(f'update {table_name} set {col_l[i]} = %s where order_id = %s;', (dt, no,))
                    elif i == 9 or i == 12:
                        if r.get() != "":
                            Cur.execute(f'update {table_name} set {col_l[i]} = %s where order_id = %s;', (r.get(), no,))
                        else:
                            Cur.execute(f'update {table_name} set {col_l[i]} = %s where order_id = %s;', (None, no,))
                    elif i == 10 or i == 13 or i == 14:
                        if r.get() != "":
                            Cur.execute(f'update {table_name} set {col_l[i]} = %s where order_id = %s;', (int(float(r.get())), no,))
                        else:
                            Cur.execute(f'update {table_name} set {col_l[i]} = %s where order_id = %s;', (None, no,))
                    else:
                        Cur.execute(f'update {table_name} set {col_l[i]} = %s where order_id = %s;', (r.get(), no,))
                PGDB.commit()
                if "yuni" in no:
                    df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.material_order_change'), con=engine.connect())
                    parts = tb_l[2].get()[0:5] + "-" + tb_l[2].get()[5:]
                    d_line = datetime.datetime.strptime(tb_l[9].get(), "%Y-%m-%d").date()
                    df = df[(df['part_no'] == (parts)) & (df['deadline'] == (d_line))]
                    table_name = "t_material_order.material_order_change"
                    col_l = ["material_cd", "part_no", "plate_thickness", "width", "length", "processing_zone",
                             "deadline", "quantity", "unit", "deadline_change", "quantity_change", "remarks",
                             "processor", "processing_date", "klx_sys", "ms_sys", "change_reflection"]
                    if df.empty:
                        ans_l = []
                        df_mst = pandas.read_sql(sql=text('SELECT * FROM m_code.material_information_uni'), con=engine.connect())
                        df_mst = df_mst[(df_mst['parts_no'] == (tb_l[2].get()))]
                        for r in df_mst.itertuples():
                            ans_l.append(r.material_code)
                            break
                        df_yuni = pandas.read_sql(sql=text('SELECT * FROM t_material_order.material_order_uni_hst'), con=engine.connect())
                        parts = parts.replace("-", "")
                        d_line = str(d_line)
                        dead_y = str(d_line[0:4]) + str(d_line[5:7])
                        dead_d = int(d_line[8:10])
                        df_yuni = df_yuni[(df_yuni['parts_no'] == (parts)) & (df_yuni['request_year'] == (dead_y)) & (df_yuni['request_date_1'] == (dead_d))]
                        if df_yuni.empty:
                            df_yuni = df_yuni[(df_yuni['parts_no'] == (parts)) & (df_yuni['request_year'] == (dead_y)) & (df_yuni['request_date_2'] == (dead_d))]
                            if df_yuni.empty:
                                df_yuni = df_yuni[(df_yuni['parts_no'] == (parts)) & (df_yuni['request_year'] == (dead_y)) & (df_yuni['request_date_3'] == (dead_d))]
                                if df_yuni.empty:
                                    df_yuni = df_yuni[(df_yuni['parts_no'] == (parts)) & (df_yuni['request_year'] == (dead_y)) & (df_yuni['request_date_4'] == (dead_d))]
                                    if df_yuni.empty:
                                        df_yuni = df_yuni[(df_yuni['parts_no'] == (parts)) & (df_yuni['request_year'] == (dead_y)) & (df_yuni['request_date_5'] == (dead_d))]
                        for r in df_yuni.itertuples():
                            ans_l.append(r.parts_no[0:5] + "-" + r.parts_no[5:])
                            ans_l.append(r.plate_thickness)
                            ans_l.append(r.width)
                            ans_l.append(r.length)
                            if r.plant == 2:
                                ans_l.append("浅原工場")
                            elif r.plant == 7:
                                ans_l.append("防府工場")
                            elif r.plant == 8:
                                ans_l.append("井口鉄工所")
                            elif r.plant == 9:
                                ans_l.append("カヤ工業")
                            elif r.plant == 6:
                                ans_l.append("サンテック")
                            else:
                                ans_l.append("")
                            ans_l.append(d_line)
                            if r.request_date_1 == dead_d:
                                ans_l.append(r.production_1)
                            elif r.request_date_2 == dead_d:
                                ans_l.append(r.production_2)
                            elif r.request_date_3 == dead_d:
                                ans_l.append(r.production_3)
                            elif r.request_date_4 == dead_d:
                                ans_l.append(r.production_4)
                            elif r.request_date_5 == dead_d:
                                ans_l.append(r.production_5)
                            else:
                                ans_l.append(None)
                            ans_l.append("枚")
                            if tb_l[12].get() != "":
                                ans_l.append(tb_l[12].get())
                            else:
                                ans_l.append(None)
                            if tb_l[13].get() != "":
                                ans_l.append(tb_l[13].get())
                            else:
                                ans_l.append(None)
                            ans_l.append(tb_l[15].get())
                            ans_l.append(login)
                            ans_l.append(dt)
                            ans_l.append(0)
                            ans_l.append(0)
                            ans_l.append(0)
                            sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
                            Cur.execute(sql, ans_l)
                        PGDB.commit()
                    else:
                        no = ""
                        for r in df.itertuples():
                            no = r.id
                            break
                        txt_l = []
                        for i, r in enumerate(tb_l):
                            if i == 0 or i == 3 or i == 8 or i == 14:
                                continue
                            elif i == 16:
                                txt_l.append(login)
                            elif i == 17:
                                txt_l.append(dt)
                            else:
                                txt_l.append(r.get())
                        for i, r in enumerate(txt_l):
                            if i == 6 or i == 9:
                                if r != "":
                                    Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (r, no,))
                                else:
                                    Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (None, no,))
                            elif i == 7 or i == 10:
                                if r != "":
                                    Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (float(r), no,))
                                else:
                                    Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (None, no,))
                            else:
                                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (r, no,))
                        PGDB.commit()
                elif "chng" in no:
                    no = int(no.replace("chng_", ""))
                    table_name = "t_material_order.material_order_change"
                    col_l = ["material_cd", "part_no", "plate_thickness", "width", "length", "processing_zone", "deadline",
                             "quantity", "unit", "deadline_change", "quantity_change", "remarks", "processor",
                             "processing_date"]
                    txt_l = []
                    for i, r in enumerate(tb_l):
                        if i == 0 or i == 3 or i == 8 or i == 14:
                            continue
                        elif i == 16:
                            txt_l.append(login)
                        elif i == 17:
                            txt_l.append(dt)
                        else:
                            txt_l.append(r.get())
                    for i, r in enumerate(txt_l):
                        if i == 6 or i == 9:
                            if r != "":
                                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (r, no,))
                            else:
                                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (None, no,))
                        elif i == 7 or i == 10:
                            if r != "":
                                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (float(r), no,))
                            else:
                                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (None, no,))
                        else:
                            Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (r, no,))
                    PGDB.commit()
                elif "add" in no:
                    no = int(no.replace("add_", ""))
                    table_name = "t_material_order.add_material_hst"
                    col_l = ["order_number", "material_code", "parts_no", "mtrl_standard", "thickness", "width",
                             "length", "orderer", "delivery_code", "deadline", "quantity", "unit", "remarks",
                             "processor", "processing_date"]
                    txt_l = []
                    for i, r in enumerate(tb_l):
                        if i == 12 or i == 13 or i == 14:
                            continue
                        if i == 16:
                            txt_l.append(login)
                        elif i == 17:
                            txt_l.append(dt)
                        else:
                            txt_l.append(r.get())
                    for i, r in enumerate(txt_l):
                        if i == 9:
                            if r != "":
                                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (r, no,))
                            else:
                                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (None, no,))
                        elif i == 10:
                            if r != "":
                                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (int(float(r)), no,))
                            else:
                                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (None, no,))
                        else:
                            Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (r, no,))
                    PGDB.commit()
                elif "alm" in no:
                    no = int(no.replace("alm_", ""))
                    table_name = "t_material_order.order_hst_nnitoku"
                    col_l = ["order_number", "material_cd", "parts_no", "material_colour", "plate_thickness", "width",
                             "length", "place_of_delivery", "deadline_1", "quantity", "deadline_change", "quantity_change",
                             "remarks", "processor", "processing_date"]
                    txt_l = []
                    for i, r in enumerate(tb_l):
                        if i == 7 or i == 11 or i == 14:
                            continue
                        elif i == 16:
                            txt_l.append(login)
                        elif i == 17:
                            txt_l.append(dt)
                        else:
                            txt_l.append(r.get())
                    for i, r in enumerate(txt_l):
                        if i == 4 or i == 5 or i == 9 or i == 11:
                            if r != "":
                                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (float(r), no,))
                            else:
                                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (None, no,))
                        elif i == 8 or i == 10:
                            if r != "":
                                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (r, no,))
                            else:
                                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (None, no,))
                        else:
                            Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (r, no,))
                    PGDB.commit()
                elif "tmk" in no:
                    no = int(no.replace("tmk_", ""))
                    table_name = "t_material_order.order_hst_tmk"
                    col_l = ["order_number", "material_cd", "parts_no", "material_colour", "plate_thickness", "width",
                             "length", "deadline", "quantity", "delivery_record", "remarks", "processor"]
                    txt_l = []
                    for i, r in enumerate(tb_l):
                        if i == 7 or i == 8 or i == 11 or i == 12 or i == 13 or i == 17:
                            continue
                        elif i == 16:
                            txt_l.append(login)
                        else:
                            txt_l.append(r.get())
                    for i, r in enumerate(txt_l):
                        if i == 4 or i == 5 or i == 8:
                            if r != "":
                                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (float(r), no,))
                            else:
                                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (None, no,))
                        elif i == 7:
                            if r != "":
                                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (r, no,))
                            else:
                                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (None, no,))
                        elif i == 9:
                            if r != "":
                                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (int(float(r)), no,))
                            else:
                                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (None, no,))
                        else:
                            Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (r, no,))
                    PGDB.commit()
                elif "try" in no:
                    no = int(no.replace("try_", ""))
                    table_name = "t_material_order.try_material_hst"
                    col_l = ["order_details", "material_code", "parts_no", "mtrl_standard", "thickness", "width",
                             "length", "in_charge", "destination", "deadline", "quantity", "unit", "confirm_deadline",
                             "remarks", "process_user", "processing_date"]
                    txt_l = []
                    for i, r in enumerate(tb_l):
                        if i == 13 or i == 14:
                            continue
                        else:
                            txt_l.append(r.get())
                    for i, r in enumerate(txt_l):
                        if i == 10:
                            if r != "":
                                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;',
                                            (int(float(r)), no,))
                            else:
                                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (None, no,))
                        elif i == 9 or i == 12:
                            if r != "":
                                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (r, no,))
                            else:
                                Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (None, no,))
                        else:
                            Cur.execute(f'update {table_name} set {col_l[i]} = %s where id = %s;', (r, no,))
                    PGDB.commit()
                else:
                    pass
                Cur.close()
                PGDB.close()
            except Exception as ex:
                Cur.close()
                PGDB.close()
                messagebox.showinfo("エラー", "修正中にエラーが発生しました。\n修正内容を確認してください。\n" + str(ex))
            if tb_1.get() != "":
                y_s = str(int(tb_1.get()))
            else:
                y_s = ""
            if tb_2.get() != "":
                y_e = str(int(tb_2.get()))
            else:
                y_e = ""
            m_code = tb_4.get()
            p_no = tb_5.get()
            o_source = cb.get()
            o_no = tb_7.get()
            df_hst = pandas.read_sql(sql=text('SELECT * FROM t_material_order.order_hst'), con=engine.connect())
            df_hst = df_hst.fillna("")
            if y_s != "" and y_e != "":
                df_hst['deadline'] = pd.to_datetime(df_hst['deadline']).dt.date
                dt_s = datetime.datetime.strptime(y_s, '%Y%m%d').date()
                dt_e = datetime.datetime.strptime(y_e, '%Y%m%d').date()
                df_hst = df_hst[(df_hst['deadline'] >= dt_s) & (df_hst['deadline'] <= dt_e)]
            if m_code != "":
                df_hst = df_hst[(df_hst['material_code'].str.contains(m_code))]
            if p_no != "":
                df_hst = df_hst[(df_hst['parts_no'].str.contains(p_no))]
            if o_source != "":
                df_hst = df_hst[(df_hst['order_source'].str.contains(o_source))]
            if o_no != "":
                df_hst = df_hst[(df_hst['order_no'].str.contains(o_no))]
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
            if tb_1.get() != "":
                y_s = str(int(tb_1.get()))
            else:
                y_s = ""
            if tb_2.get() != "":
                y_e = str(int(tb_2.get()))
            else:
                y_e = ""
            m_code = tb_4.get()
            p_no = tb_5.get()
            o_source = cb.get()
            o_no = tb_7.get()
            df_hst = pandas.read_sql(sql=text('SELECT * FROM t_material_order.order_hst'), con=engine.connect())
            if y_s != "" and y_e != "":
                dt_s = datetime.datetime.strptime(y_s, '%Y%m%d').date()
                dt_e = datetime.datetime.strptime(y_e, '%Y%m%d').date()
                df_hst = df_hst[(df_hst['deadline'] >= dt_s) & (df_hst['deadline'] <= dt_e)]
            if m_code != "":
                df_hst['material_code'].fillna('', inplace=True)
                df_hst = df_hst[(df_hst['material_code'].str.contains(m_code))]
            if p_no != "":
                df_hst['parts_no'].fillna('', inplace=True)
                df_hst = df_hst[(df_hst['parts_no'].str.contains(p_no))]
            if o_source != "":
                df_hst['order_source'].fillna('', inplace=True)
                df_hst = df_hst[(df_hst['order_source'].str.contains(o_source))]
            if o_no != "":
                df_hst['order_no'].fillna('', inplace=True)
                df_hst = df_hst[(df_hst['order_no'].str.contains(o_no))]
            df_hst = df_hst.sort_values(by=['material_code', 'deadline'], ascending=[True, True]).fillna("")
            tree.delete(*tree.get_children())
            i = 0
            for r in df_hst.itertuples(index=False):
                tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                if i & 1:
                    tree.tag_configure(i, background="#CCFFFF")
                i = i + 1
            mes.delete(0, tk.END)
            mes.insert(0, "検索完了しました")
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # エクスポート
    def btn3_click():
        try:
            mes.delete(0, tk.END)
            mes.insert(0, "データ出力中です")
            if tb_1.get() != "":
                y_s = str(int(tb_1.get()))
            else:
                y_s = ""
            if tb_2.get() != "":
                y_e = str(int(tb_2.get()))
            else:
                y_e = ""
            m_code = tb_4.get()
            p_no = tb_5.get()
            o_source = cb.get()
            o_no = tb_7.get()
            df_hst = pandas.read_sql(sql=text('SELECT * FROM t_material_order.order_hst'), con=engine.connect())
            txt = ""
            if y_s != "" and y_e != "":
                dt_s = datetime.datetime.strptime(y_s, '%Y%m%d').date()
                dt_e = datetime.datetime.strptime(y_e, '%Y%m%d').date()
                df_hst = df_hst[(df_hst['deadline'] >= dt_s) & (df_hst['deadline'] <= dt_e)]
                txt += "_" + str(y_s) + "～" + str(y_e)
            if m_code != "":
                df_hst = df_hst[(df_hst['material_code'].str.contains(m_code))]
                txt += "_" + str(m_code)
            if p_no != "":
                df_hst = df_hst[(df_hst['parts_no'].str.contains(p_no))]
                txt += "_" + str(p_no)
            if o_source != "":
                df_hst = df_hst[(df_hst['order_source'].str.contains(o_source))]
                txt += "_" + str(o_source)
            if o_no != "":
                df_hst = df_hst[(df_hst['order_no'].str.contains(o_no))]
                txt += "_" + str(o_no)
            df_hst = df_hst.sort_values(by=['material_code', 'deadline'], ascending=[True, True]).fillna("").drop('id', axis=1)
            Array1 = df_hst.values.tolist()
            col_l = ["注文ID", "注文番号", "材料コード", "部品番号", "規格（材質）", "板厚", "幅", "長さ", "注文元", "納入先", "納期",
                     "数量", "単位", "納期変更", "数量変更", "納品実績", "備考", "処理者", "処理日"]
            wb = openpyxl.Workbook()
            ws = wb.create_sheet(index=0, title="export")
            for i, c in enumerate(col_l):
                ws.cell(row=1, column=1 + i).value = c
            for y, row in enumerate(Array1):
                for x, cell in enumerate(row):
                    ws.cell(row=2 + y, column=1 + x, value=Array1[y][x])
            IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
            Save_file1 = tkinter.filedialog.asksaveasfilename(initialfile="システム注文履歴" + str(txt), initialdir=IDir,
                                                              title="保存箇所選択", filetypes=[("Excelファイル", "*.xlsx")])
            if len(Save_file1) == 0:
                mes.delete(0, tk.END)
                mes.insert(0, "出力をキャンセルしました")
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

    # 削除
    def btn4_cilck():
        item = tree.focus()
        if item == "":
            return
        values = tree.item(item, "values")
        values = list(values)
        Answer1 = messagebox.askyesno("確認", "選択されている番号を削除しますが、よろしいですか？")
        if Answer1 is False:
            return
        mes.delete(0, tk.END)
        mes.insert(0, "内容を削除しています")
        PGDB = psycopg2.connect(parameter)
        Cur = PGDB.cursor()
        Cur.execute("delete from t_material_order.order_hst where order_id = %s;", (values[0],))
        PGDB.commit()
        if "exc" in values[0]:
            ans = messagebox.askyesno("確認", "99手配履歴のデータも削除しますか？")
            if ans is True:
                no = int(str(values[0]).replace("exc_", ""))
                Cur.execute("delete from t_material_order.exclusive_order_hst where id = %s;", (no,))
                PGDB.commit()
        elif "yuni" in values[0]:
            ans = messagebox.askyesno("確認", "材料要求変更履歴のデータも削除しますか？")
            if ans is True:
                no = int(str(values[0]).replace("yuni_", "").replace("_A", "").replace("_B", "").replace("_C", "").replace("_D", "").replace("_E", ""))
                Cur.execute("delete from t_material_order.material_order_change where id = %s;", (no,))
                PGDB.commit()
        elif "chng" in values[0]:
            ans = messagebox.askyesno("確認", "材料要求変更履歴のデータも削除しますか？")
            if ans is True:
                no = int(str(values[0]).replace("chng_", ""))
                Cur.execute("delete from t_material_order.material_order_change where id = %s;", (no,))
                PGDB.commit()
        elif "add" in values[0]:
            ans = messagebox.askyesno("確認", "材料要求変更履歴のデータも削除しますか？")
            if ans is True:
                no = int(str(values[0]).replace("add_", ""))
                Cur.execute("delete from t_material_order.material_order_change where id = %s;", (no,))
                PGDB.commit()
        elif "alm" in values[0]:
            ans = messagebox.askyesno("確認", "日特材注文履歴のデータも削除しますか？")
            if ans is True:
                no = int(str(values[0]).replace("alm_", ""))
                Cur.execute("delete from t_material_order.order_hst_nnitoku where id = %s;", (no,))
                PGDB.commit()
        elif "tmk" in values[0]:
            ans = messagebox.askyesno("確認", "TMKコイル注文履歴のデータも削除しますか？")
            if ans is True:
                no = int(str(values[0]).replace("tmk_", ""))
                Cur.execute("delete from t_material_order.order_hst_tmk where id = %s;", (no,))
                PGDB.commit()
        elif "try" in values[0]:
            ans = messagebox.askyesno("確認", "トライ材注文履歴のデータも削除しますか？")
            if ans is True:
                no = int(str(values[0]).replace("try_", ""))
                Cur.execute("delete from t_try_material.material_order_hst where id = %s;", (no,))
                PGDB.commit()
        elif "manu" in values[0]:
            ans = messagebox.askyesno("確認", "注文書注文履歴のデータも削除しますか？")
            if ans is True:
                no = int(str(values[0]).replace("manu_", ""))
                Cur.execute("delete from t_material_order.material_order_manual_hst where id = %s;", (no,))
                PGDB.commit()
        Cur.close()
        PGDB.close()
        if tb_1.get() != "":
            y_s = str(int(tb_1.get()))
        else:
            y_s = ""
        if tb_2.get() != "":
            y_e = str(int(tb_2.get()))
        else:
            y_e = ""
        m_code = tb_4.get()
        p_no = tb_5.get()
        o_source = cb.get()
        o_no = tb_7.get()
        df_hst = pandas.read_sql(sql=text('SELECT * FROM t_material_order.order_hst'), con=engine.connect())
        if y_s != "" and y_e != "":
            dt_s = datetime.datetime.strptime(y_s, '%Y%m%d').date()
            dt_e = datetime.datetime.strptime(y_e, '%Y%m%d').date()
            df_hst = df_hst[(df_hst['deadline'] >= dt_s) & (df_hst['deadline'] <= dt_e)]
        if m_code != "":
            df_hst = df_hst[(df_hst['material_code'].str.contains(m_code))]
        if p_no != "":
            df_hst = df_hst[(df_hst['parts_no'].str.contains(p_no))]
        if o_source != "":
            df_hst = df_hst[(df_hst['order_source'].str.contains(o_source))]
        if o_no != "":
            df_hst = df_hst[(df_hst['order_no'].str.contains(o_no))]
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
        mes.delete(0, tk.END)
        mes.insert(0, "削除完了しました")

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
            lb_l_1 = ["注文番号", "材料コード", "部品番号", "規格", "板厚", "幅", "長さ", "注文元", "納入先", "納期",
                      "数量", "単位",
                      "納期変更", "数量変更", "納品実績", "備考", "処理者"]
            lb_l_2 = ["処理日"]
            global sub_win_3
            sub_win_3 = tkinter.Tk()
            sub_win_3.title("システム注文履歴_編集")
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
    sub_win_2.title("システム注文履歴_表示")
    sub_win_2.geometry("1350x700")
    sub_frm_2 = ttk.Frame(sub_win_2)
    sub_frm_2.place(x=0, y=0, width=1350, height=700)
    l_tree = ["注文ID", "注文番号", "材料コード", "部品番号", "規格", "板厚", "幅", "長さ", "注文元", "納入先", "納期", "数量",
              "単位", "納期変更", "数量変更", "納品実績", "備考", "処理者", "処理日"]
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
    tree.place(x=10, y=100, height=500, width=1330)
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
    lb_1 = ttk.Label(sub_frm_2, text="納期", font=("", 15))
    lb_1.place(x=10, y=10, width=70, height=30, anchor=tkinter.NW)
    tb_1 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_1.place(x=90, y=10, width=140, height=30, anchor=tkinter.NW)
    lb_2 = ttk.Label(sub_frm_2, text="～", font=("", 15))
    lb_2.place(x=240, y=10, width=40, height=30, anchor=tkinter.NW)
    tb_2 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_2.place(x=290, y=10, width=140, height=30, anchor=tkinter.NW)
    lb_3 = ttk.Label(sub_frm_2, text="（YYYYMMDD）", font=("", 12))
    lb_3.place(x=440, y=10, width=150, height=30, anchor=tkinter.NW)
    lb_4 = ttk.Label(sub_frm_2, text="材料コード", font=("", 15))
    lb_4.place(x=10, y=50, width=100, height=30, anchor=tkinter.NW)
    tb_4 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_4.place(x=120, y=50, width=110, height=30, anchor=tkinter.NW)
    lb_5 = ttk.Label(sub_frm_2, text="部品番号", font=("", 15))
    lb_5.place(x=250, y=50, width=90, height=30, anchor=tkinter.NW)
    tb_5 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_5.place(x=350, y=50, width=150, height=30, anchor=tkinter.NW)
    lb_6 = ttk.Label(sub_frm_2, text="注文元", font=("", 15))
    lb_6.place(x=520, y=50, width=80, height=30, anchor=tkinter.NW)
    PGDB = psycopg2.connect(parameter)
    Cur = PGDB.cursor()
    ct = tkinter.StringVar()
    cb = ttk.Combobox(sub_frm_2, textvariable=ct, font=("", 15))
    Cur.execute("select order_source from t_material_order.order_hst")
    i_l = []
    for item in list(set(Cur)):
        if not item[0] is None:
            item_mod = item[0].replace("{", "").replace("}", "")
            i_l.append(item_mod)
    cb['values'] = sorted(i_l)
    cb.bind('<<ComboboxSelected>>')
    cb.place(x=610, y=50, width=150, height=30, anchor=tkinter.NW)
    Cur.close()
    PGDB.close()
    lb_7 = ttk.Label(sub_frm_2, text="注文番号", font=("", 15))
    lb_7.place(x=780, y=50, width=90, height=30, anchor=tkinter.NW)
    tb_7 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_7.place(x=880, y=50, width=130, height=30, anchor=tkinter.NW)
    sub_btn2 = ttk.Button(sub_frm_2, text="検索", width=100, command=btn2_click)
    sub_btn2.place(x=1170, y=10, width=60, height=30, anchor=tkinter.NW)
    sub_btn3 = ttk.Button(sub_frm_2, text="出力", width=100, command=btn3_click)
    sub_btn3.place(x=1250, y=10, width=60, height=30, anchor=tkinter.NW)
    sub_btn4 = ttk.Button(sub_frm_2, text="削除", width=100, command=btn4_cilck)
    sub_btn4.place(x=20, y=610, width=80, height=30, anchor=tkinter.NW)
    mes = ttk.Entry(sub_frm_2, font=("", 15))
    mes.place(x=20, y=650, width=1300, height=30, anchor=tkinter.NW)
    sub_win_2.protocol("WM_DELETE_WINDOW", click_close)
    sub_win_2.resizable(False, False)
    sub_win_2.mainloop()
