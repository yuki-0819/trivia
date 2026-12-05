import os
import io
import csv
import datetime
import shutil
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
from openpyxl.styles.borders import Border, Side
from openpyxl.styles import Font
from openpyxl.chart import BarChart, Reference, RadarChart, LineChart, PieChart, ProjectedPieChart
from openpyxl.formatting.rule import Rule, ColorScaleRule, CellIsRule, FormulaRule, ColorScale, FormatObject, IconSet
from openpyxl.styles import Color, PatternFill, Alignment
from openpyxl.drawing.image import Image
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.page import PageMargins
import xlwings as xw
import pandas
import pandas as pd
import numpy
from sqlalchemy import create_engine, text
from sqlalchemy.orm.session import sessionmaker
from sqlalchemy.pool import NullPool

from program import p_db_conn, p_mail_send_proc


def open():
    # DB接続
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00, engine_kp01 = p_db_conn.open()
    try:
        # インポート
        def btn1_click():
            try:
                IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
                open_file = tkinter.filedialog.askopenfilename(initialfile="", initialdir=IDir, title="ファイル選択",
                                                               filetypes=[("XLSXファイル", "*.xlsx")])
                if len(open_file) == 0:
                    return
                try:
                    df_file = pandas.read_excel(open_file, sheet_name='import', header=0, engine='openpyxl').fillna("")
                except Exception as ex:
                    messagebox.showinfo("エラー", "インポート中にエラーが発生しました。\n取込に選択したデータを確認してください。\n(" + str(ex) + ")")
                    return
                col_l = ["address", "destination_name", "delivery_location", "order_number", "parts_no", "material_code",
                         "material_quality", "size", "sheets", "weight", "deadline", "remarks"]
                df_file.columns = col_l
                PGDB = psycopg2.connect(parameter)
                Cur = PGDB.cursor()
                table_name = "t_material_order.material_order_manual"
                sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
                for r in df_file.itertuples():
                    if r.address == "":
                        messagebox.showinfo("エラー", "宛先_御中が記入されていない箇所があります。")
                        return
                    if r.destination_name == "":
                        messagebox.showinfo("エラー", "宛先名が記入されていない箇所があります。")
                        return
                    if r.delivery_location == "":
                        messagebox.showinfo("エラー", "納品場所が記入されていない箇所があります。")
                        return
                    if r.parts_no == "":
                        messagebox.showinfo("エラー", "部品番号が記入されていない箇所があります。")
                        return
                    if r.deadline == "":
                        messagebox.showinfo("エラー", "納期が記入されていない箇所があります。")
                        return
                for r in df_file.itertuples():
                    ans_l = []
                    for c in col_l:
                        if c == "weight":
                            if getattr(r, c) != "":
                                ans_l.append(float(getattr(r, c)))
                            else:
                                ans_l.append(None)
                        elif c == "sheets":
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
                df = pandas.read_sql(sql=text(f'SELECT * FROM {table_name}'), con=engine.connect())
                df = df.fillna("").sort_values('address', ascending=True)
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
                df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.material_order_manual'), con=engine.connect())
                df = df.fillna("")
                if df.empty:
                    messagebox.showinfo("確認", "処理を行う項目がありません")
                    return
                address_l = []
                for r in df.itertuples():
                    address_l.append(r.address)
                address_l = list(set(address_l))
                wb = openpyxl.Workbook()
                font_size_1 = Font(size=25, bold=True)
                alignment_c = Alignment(horizontal='center', vertical='center', shrinkToFit=True)
                alignment_r = Alignment(horizontal='right', vertical='center')
                border = Border(top=Side(style='thin', color='000000'), bottom=Side(style='thin', color='000000'),
                                left=Side(style='thin', color='000000'), right=Side(style='thin', color='000000'))
                border_u = Border(bottom=Side(style='thin', color='000000'))
                page_margins = PageMargins(left=0.748, right=0.157, top=0.393701, bottom=0.157)  # 数値はインチ表記
                for i, a in enumerate(address_l):
                    df_ans = df[(df['address'] == str(a))]
                    ws = wb.create_sheet(index=i, title=a)
                    ws.cell(row=1, column=1).value = "様式-10"
                    ws.cell(row=2, column=6).value = "注　　文　　書"
                    ws.cell(row=2, column=6).font = font_size_1
                    ws.cell(row=2, column=15).value = str(datetime.date.today())
                    ws.cell(row=2, column=15).alignment = alignment_r
                    ws.merge_cells(start_row=4, start_column=1, end_row=5, end_column=4)
                    ws.cell(row=5, column=5).value = "御中"
                    ws.merge_cells(start_row=7, start_column=1, end_row=8, end_column=4)
                    for i in range(4):
                        ws.cell(row=5, column=1 + i).border = border_u
                    for i in range(4):
                        ws.cell(row=8, column=1 + i).border = border_u
                    ws.cell(row=8, column=5).value = "様"
                    ws.cell(row=10, column=1).value = "下記の通り注文を致しますので"
                    ws.cell(row=11, column=1).value = "よろしくお願いします。"
                    ws.cell(row=4, column=15).value = "株式会社　キーレックス"
                    ws.cell(row=4, column=15).alignment = alignment_r
                    ws.cell(row=5, column=15).value = "〒736-0055 広島県安芸郡海田町南明神町2-51"
                    ws.cell(row=5, column=15).alignment = alignment_r
                    ws.cell(row=6, column=15).value = "Tel（082）822-4441  　 Fax（082）822-6246"
                    ws.cell(row=6, column=15).alignment = alignment_r
                    ws.cell(row=7, column=15).value = "本社工場     購買部   資材購買Ｇｒ"
                    ws.cell(row=7, column=15).alignment = alignment_r
                    ws.cell(row=13, column=1).value = "納入場所"
                    for i in range(4):
                        ws.cell(row=13, column=1 + i).border = border_u
                    for row_num in range(9, 13):
                        for col_num in range(13, 16):
                            ws.cell(row=row_num, column=col_num).border = border
                    ws.cell(row=9, column=13).value = "承　認"
                    ws.merge_cells(start_row=10, start_column=13, end_row=12, end_column=13)
                    ws.cell(row=9, column=13).alignment = alignment_c
                    ws.cell(row=9, column=14).value = "審　査"
                    ws.merge_cells(start_row=10, start_column=14, end_row=12, end_column=14)
                    ws.cell(row=9, column=14).alignment = alignment_c
                    ws.cell(row=9, column=15).value = "担　当"
                    ws.merge_cells(start_row=10, start_column=15, end_row=12, end_column=15)
                    ws.cell(row=9, column=15).alignment = alignment_c
                    for row_num in range(15, 43):
                        for col_num in range(1, 16):
                            ws.cell(row=row_num, column=col_num).border = border
                    ws.cell(row=15, column=1).value = "注文番号"
                    ws.merge_cells(start_row=15, start_column=1, end_row=16, end_column=1)
                    ws.cell(row=15, column=1).alignment = alignment_c
                    ws.cell(row=15, column=2).value = "部品番号"
                    ws.merge_cells(start_row=15, start_column=2, end_row=16, end_column=3)
                    ws.cell(row=15, column=2).alignment = alignment_c
                    ws.cell(row=15, column=4).value = "材料コード"
                    ws.merge_cells(start_row=15, start_column=4, end_row=16, end_column=4)
                    ws.cell(row=15, column=4).alignment = alignment_c
                    ws.cell(row=15, column=5).value = "材質"
                    ws.merge_cells(start_row=15, start_column=5, end_row=16, end_column=6)
                    ws.cell(row=15, column=5).alignment = alignment_c
                    ws.cell(row=15, column=7).value = "サイズ"
                    ws.merge_cells(start_row=15, start_column=7, end_row=16, end_column=8)
                    ws.cell(row=15, column=7).alignment = alignment_c
                    ws.cell(row=15, column=9).value = "数量"
                    ws.merge_cells(start_row=15, start_column=9, end_row=15, end_column=10)
                    ws.cell(row=15, column=9).alignment = alignment_c
                    ws.cell(row=16, column=9).value = "枚数"
                    ws.cell(row=16, column=9).alignment = alignment_c
                    ws.cell(row=16, column=10).value = "重量"
                    ws.cell(row=16, column=10).alignment = alignment_c
                    ws.cell(row=15, column=11).value = "納期"
                    ws.merge_cells(start_row=15, start_column=11, end_row=16, end_column=12)
                    ws.cell(row=15, column=11).alignment = alignment_c
                    ws.cell(row=15, column=13).value = "備考"
                    ws.merge_cells(start_row=15, start_column=13, end_row=16, end_column=15)
                    ws.cell(row=15, column=13).alignment = alignment_c
                    n = 0
                    for c in range(13):
                        ws.merge_cells(start_row=17 + n, start_column=1, end_row=18 + n, end_column=1)
                        ws.merge_cells(start_row=17 + n, start_column=2, end_row=18 + n, end_column=3)
                        ws.merge_cells(start_row=17 + n, start_column=4, end_row=18 + n, end_column=4)
                        ws.merge_cells(start_row=17 + n, start_column=5, end_row=18 + n, end_column=6)
                        ws.merge_cells(start_row=17 + n, start_column=7, end_row=18 + n, end_column=8)
                        ws.merge_cells(start_row=17 + n, start_column=9, end_row=18 + n, end_column=9)
                        ws.merge_cells(start_row=17 + n, start_column=10, end_row=18 + n, end_column=10)
                        ws.merge_cells(start_row=17 + n, start_column=11, end_row=18 + n, end_column=12)
                        ws.merge_cells(start_row=17 + n, start_column=13, end_row=18 + n, end_column=15)
                        n += 2
                    ws.cell(row=43, column=15).value = "〔管理No  KTC11-10-B〕"
                    ws.cell(row=43, column=15).alignment = alignment_r
                    n = 0
                    for r in df_ans.itertuples():
                        ws.cell(row=4, column=1).value = r.address
                        ws.cell(row=4, column=1).alignment = alignment_c
                        ws.cell(row=7, column=1).value = r.destination_name
                        ws.cell(row=7, column=1).alignment = alignment_c
                        ws.cell(row=13, column=2).value = r.delivery_location
                        ws.cell(row=17 + n, column=1).value = r.order_number
                        ws.cell(row=17 + n, column=1).alignment = alignment_c
                        ws.cell(row=17 + n, column=2).value = r.parts_no
                        ws.cell(row=17 + n, column=2).alignment = alignment_c
                        ws.cell(row=17 + n, column=4).value = r.material_code
                        ws.cell(row=17 + n, column=4).alignment = alignment_c
                        ws.cell(row=17 + n, column=5).value = r.material_quality
                        ws.cell(row=17 + n, column=5).alignment = alignment_c
                        ws.cell(row=17 + n, column=7).value = r.size
                        ws.cell(row=17 + n, column=7).alignment = alignment_c
                        ws.cell(row=17 + n, column=9).value = r.sheets
                        ws.cell(row=17 + n, column=9).alignment = alignment_c
                        ws.cell(row=17 + n, column=10).value = r.weight
                        ws.cell(row=17 + n, column=10).alignment = alignment_c
                        ws.cell(row=17 + n, column=11).value = str(r.deadline)
                        ws.cell(row=17 + n, column=11).alignment = alignment_c
                        ws.cell(row=17 + n, column=13).value = r.remarks
                        ws.cell(row=17 + n, column=13).alignment = alignment_c
                        n += 2
                    ws.page_margins = page_margins
                    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
                    ws.page_setup.paperSize = ws.PAPERSIZE_A4
                wb.remove(wb['Sheet'])
                IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
                Save_file1 = tkinter.filedialog.asksaveasfilename(initialfile=str(datetime.date.today()), initialdir=IDir,
                                                                  title="保存箇所選択", filetypes=[("ALLファイル", "")])
                if len(Save_file1) == 0:
                    wb.close()
                    return
                wb.save(os.getcwd() + r'\program\temp\temp.xlsx')
                if os.path.exists(Save_file1 + "_注文書"):
                    try:
                        shutil.rmtree(Save_file1 + "_注文書")
                    except Exception as ex:
                        messagebox.showinfo("エラー", "処理中にエラーが発生しました\n（" + str(ex) + "）")
                        wb.close()
                        return
                os.mkdir(Save_file1 + "_注文書")
                wb.save(Save_file1 + r'_注文書.xlsx')
                wb.close()
                app = xw.App(visible=False)
                wb = xw.Book(os.getcwd() + r'\program\temp\temp.xlsx')
                file_path = os.path.join(Save_file1 + "_注文書", "注文書.pdf")
                wb.to_pdf(path=file_path, include=None, exclude=None, exclude_start_string='#', show=False)
                sheet_names = [sheet.name for sheet in wb.sheets]
                file_path = os.path.join(Save_file1 + "_注文書", "注文書_")
                for r in sheet_names:
                    wb.to_pdf(path=file_path + str(r) + ".pdf", include=r, exclude=None, exclude_start_string='#',
                              show=False)
                wb.close()
                app.quit()
                # DB_hst移行
                col_l = ["address", "destination_name", "delivery_location", "order_number", "parts_no", "material_code",
                         "material_quality", "size", "sheets", "weight", "deadline", "remarks", "processor",
                         "processing_date"]
                table_name_1 = "t_material_order.material_order_manual_hst"
                table_name_2 = "t_material_order.material_order_manual"
                PGDB = psycopg2.connect(parameter)
                Cur = PGDB.cursor()
                dt = datetime.datetime.now()
                sql_1 = f'INSERT INTO {table_name_1} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
                sql_2 = f'delete from {table_name_2} ;'
                for r in df.itertuples():
                    ans_l = []
                    for c in col_l:
                        if c == "weight":
                            if getattr(r, c) != "":
                                ans_l.append(float(getattr(r, c)))
                            else:
                                ans_l.append(None)
                        elif c == "sheets":
                            if getattr(r, c) != "":
                                ans_l.append(int(float(getattr(r, c))))
                            else:
                                ans_l.append(None)
                        elif c == "processor":
                            ans_l.append(str(getpass.getuser()))
                        elif c == "processing_date":
                            ans_l.append(dt)
                        else:
                            ans_l.append(getattr(r, c))
                    Cur.execute(sql_1, ans_l)
                PGDB.commit()
                Cur.execute(sql_2, )
                PGDB.commit()
                # システム発注履歴追加
                df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.material_order_manual_hst'), con=engine.connect())
                df = df[(df['processing_date'] == dt)].fillna("")
                col_l_1 = ["id", "order_number", "material_code", "parts_no", "material_quality", "delivery_location",
                           "deadline", "remarks", "processor", "processing_date", "quantity"]
                col_l_2 = ["order_id", "order_no", "material_code", "parts_no", "standard", "delivery_destination",
                           "deadline", "remarks", "processor", "processing_date", "quantity", "unit"]
                table_name = 't_material_order.order_hst'
                sql = f'INSERT INTO {table_name} ({", ".join(col_l_2)}) VALUES ({", ".join(["%s"] * len(col_l_2))})'
                for r in df.itertuples():
                    ans_l = []
                    for c in col_l_1:
                        if c == "id":
                            ans_l.append("manu_" + str(getattr(r, c)))
                        elif c == "deadline":
                            if getattr(r, c) != "":
                                ans_l.append(getattr(r, c))
                            else:
                                ans_l.append(None)
                        elif c == "quantity":
                            if r.sheets != "" or r.sheets != "0":
                                ans_l.append(int(float(r.sheets)))
                                ans_l.append("枚")
                            elif r.weight != "" or r.weight != "0":
                                ans_l.append(int(float(r.weight)))
                                ans_l.append("kg")
                        else:
                            ans_l.append(getattr(r, c))
                    Cur.execute(sql, ans_l)
                PGDB.commit()
                Cur.close()
                PGDB.close()
                tree.delete(*tree.get_children())
                messagebox.showinfo("完了", "処理完了")
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # 内容削除
        def btn3_click():
            try:
                item = tree.focus()
                if item == "":
                    return
                ans = messagebox.askyesno("確認", "選択されている内容を削除しますが、よろしいですか？")
                if ans is False:
                    return
                values = tree.item(item, "values")
                values = list(values)
                t_name = 't_material_order.material_order_manual'
                PGDB = psycopg2.connect(parameter)
                Cur = PGDB.cursor()
                Cur.execute(f"delete from {t_name} where destination_name = %s and parts_no = %s and material_code = %s and deadline = %s;",
                            (values[2], values[5], values[6], values[11],))
                PGDB.commit()
                Cur.close()
                PGDB.close()
                df = pandas.read_sql(sql=text(f'SELECT * FROM {t_name}'), con=engine.connect())
                df = df.fillna("").sort_values('address', ascending=True)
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

        # 項目追加
        def btn4_click():
            try:
                ans_l = []
                for i, r in enumerate(tb_l):
                    if i == 8:
                        if r.get() != "":
                            ans_l.append(int(float(r.get())))
                        else:
                            ans_l.append(None)
                    elif i == 9:
                        if r.get() != "":
                            ans_l.append(float(r.get()))
                        else:
                            ans_l.append(None)
                    else:
                        ans_l.append(r.get())
                if ans_l[0] == "" or ans_l[1] == "" or ans_l[2] == "" or ans_l[4] == "" or ans_l[10] == "":
                    messagebox.showinfo("エラー", "必要事項が記入されていません\n（必要事項：宛先_御中、宛先名、納品場所、部品番号、納期）")
                    return
                PGDB = psycopg2.connect(parameter)
                Cur = PGDB.cursor()
                col_l = ["address", "destination_name", "delivery_location", "order_number", "parts_no", "material_code",
                         "material_quality", "size", "sheets", "weight", "deadline", "remarks"]
                table_name = "t_material_order.material_order_manual"
                sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
                Cur.execute(sql, ans_l)
                PGDB.commit()
                Cur.close()
                PGDB.close()
                df = pandas.read_sql(sql=text(f'SELECT * FROM {table_name}'), con=engine.connect())
                df = df.fillna("").sort_values('address', ascending=True)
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

        # 項目修正
        def btn5_click():
            try:
                col_l = ["address", "destination_name", "delivery_location", "order_number", "parts_no", "material_code",
                         "material_quality", "size", "sheets", "weight", "deadline", "remarks"]
                PGDB = psycopg2.connect(parameter)
                Cur = PGDB.cursor()
                item = tree.focus()
                values = tree.item(item, "values")
                id = values[0]
                t_name = 't_material_order.material_order_manual'
                try:
                    for i, r in enumerate(tb_l):
                        if col_l[i] == "sheets":
                            if r.get() != "":
                                Cur.execute(f'update {t_name} set {col_l[i]} = %s where id = %s;',
                                            (int(float(r.get())), id,))
                            else:
                                Cur.execute(f'update {t_name} set {col_l[i]} = %s where id = %s;',
                                            (None, id,))
                        elif col_l[i] == "weight":
                            if r.get() != "":
                                Cur.execute(f'update {t_name} set {col_l[i]} = %s where id = %s;',
                                            (float(r.get()), id,))
                            else:
                                Cur.execute(f'update {t_name} set {col_l[i]} = %s where id = %s;',
                                            (None, id,))
                        else:
                            Cur.execute(f'update {t_name} set {col_l[i]} = %s where id = %s;',
                                        (r.get(), id,))
                    PGDB.commit()
                    Cur.close()
                    PGDB.close()
                except Exception as ex:
                    Cur.close()
                    PGDB.close()
                    messagebox.showinfo("エラー", "修正中にエラーが発生しました。\n修正内容を確認してください。\n" + str(ex))
                df = pandas.read_sql(sql=text(f'SELECT * FROM {t_name}'), con=engine.connect())
                df = df.fillna("").sort_values('address', ascending=True)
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

        # エクスポート
        def btn6_click():
            try:
                col_l = ["宛先_御中", "宛先名", "納品場所", "注文番号", "部品番号", "材料コード", "材質", "サイズ", "枚数", "重量",
                         "納期", "備考"]
                wb = openpyxl.Workbook()
                ws = wb.create_sheet(index=0, title="import")
                for i, c in enumerate(col_l):
                    ws.cell(row=1, column=1 + i).value = c
                wb.remove(wb['Sheet'])
                IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
                Save_file1 = tkinter.filedialog.asksaveasfilename(initialfile="注文書生成", initialdir=IDir, title="保存箇所選択",
                                                                  filetypes=[("Excelファイル", "*.xlsx")])
                if len(Save_file1) == 0:
                    wb.close()
                    return
                Save = Save_file1 + ".xlsx"
                wb.save(Save)
                wb.close()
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

        def click_close():
            sub_win_2.destroy()

        # 確認画面
        sub_win_2 = tkinter.Tk()
        sub_win_2.title("注文書作成")
        sub_win_2.geometry("1350x700")
        sub_frm_2 = ttk.Frame(sub_win_2)
        sub_frm_2.place(x=0, y=0, width=1350, height=700)
        l_tree = ["ID", "宛先_御中", "宛先名", "納品場所", "注文番号", "部品番号", "材料コード", "材質", "サイズ", "枚数", "重量",
                  "納期", "備考"]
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
        tree.place(x=10, y=50, height=420, width=1330, )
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
        sub_btn1 = ttk.Button(sub_frm_2, text="項目インポート", width=100, command=btn1_click)
        sub_btn1.place(x=1220, y=10, width=100, height=30, anchor=tkinter.NW)
        sub_btn6 = ttk.Button(sub_frm_2, text="原紙エクスポート", width=100, command=btn6_click)
        sub_btn6.place(x=1100, y=10, width=100, height=30, anchor=tkinter.NW)
        tb_l = []
        lb_1 = ttk.Label(sub_frm_2, text="宛先_御中", font=("", 15))
        lb_1.place(x=10, y=480, width=100, height=30, anchor=tkinter.NW)
        tb_1 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_1.place(x=110, y=480, width=300, height=30, anchor=tkinter.NW)
        tb_l.append(tb_1)
        lb_2 = ttk.Label(sub_frm_2, text="宛先名", font=("", 15))
        lb_2.place(x=440, y=480, width=70, height=30, anchor=tkinter.NW)
        tb_2 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_2.place(x=520, y=480, width=150, height=30, anchor=tkinter.NW)
        tb_l.append(tb_2)
        lb_3 = ttk.Label(sub_frm_2, text="納品場所", font=("", 15))
        lb_3.place(x=690, y=480, width=90, height=30, anchor=tkinter.NW)
        tb_3 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_3.place(x=790, y=480, width=300, height=30, anchor=tkinter.NW)
        tb_l.append(tb_3)
        lb_4 = ttk.Label(sub_frm_2, text="注文番号", font=("", 15))
        lb_4.place(x=10, y=520, width=90, height=30, anchor=tkinter.NW)
        tb_4 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_4.place(x=110, y=520, width=150, height=30, anchor=tkinter.NW)
        tb_l.append(tb_4)
        lb_5 = ttk.Label(sub_frm_2, text="部品番号", font=("", 15))
        lb_5.place(x=280, y=520, width=90, height=30, anchor=tkinter.NW)
        tb_5 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_5.place(x=380, y=520, width=200, height=30, anchor=tkinter.NW)
        tb_l.append(tb_5)
        lb_6 = ttk.Label(sub_frm_2, text="材料コード", font=("", 15))
        lb_6.place(x=600, y=520, width=110, height=30, anchor=tkinter.NW)
        tb_6 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_6.place(x=720, y=520, width=120, height=30, anchor=tkinter.NW)
        tb_l.append(tb_6)
        lb_7 = ttk.Label(sub_frm_2, text="材質", font=("", 15))
        lb_7.place(x=860, y=520, width=50, height=30, anchor=tkinter.NW)
        tb_7 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_7.place(x=920, y=520, width=400, height=30, anchor=tkinter.NW)
        tb_l.append(tb_7)
        lb_8 = ttk.Label(sub_frm_2, text="サイズ", font=("", 15))
        lb_8.place(x=10, y=560, width=70, height=30, anchor=tkinter.NW)
        tb_8 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_8.place(x=90, y=560, width=200, height=30, anchor=tkinter.NW)
        tb_l.append(tb_8)
        lb_9 = ttk.Label(sub_frm_2, text="枚数", font=("", 15))
        lb_9.place(x=320, y=560, width=50, height=30, anchor=tkinter.NW)
        tb_9 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_9.place(x=380, y=560, width=100, height=30, anchor=tkinter.NW)
        tb_l.append(tb_9)
        lb_10 = ttk.Label(sub_frm_2, text="重量", font=("", 15))
        lb_10.place(x=500, y=560, width=50, height=30, anchor=tkinter.NW)
        tb_10 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_10.place(x=560, y=560, width=100, height=30, anchor=tkinter.NW)
        tb_l.append(tb_10)
        lb_11 = ttk.Label(sub_frm_2, text="納期", font=("", 15))
        lb_11.place(x=680, y=560, width=50, height=30, anchor=tkinter.NW)
        tb_11 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_11.place(x=740, y=560, width=150, height=30, anchor=tkinter.NW)
        tb_l.append(tb_11)
        lb_12 = ttk.Label(sub_frm_2, text="備考", font=("", 15))
        lb_12.place(x=910, y=560, width=50, height=30, anchor=tkinter.NW)
        tb_12 = ttk.Entry(sub_frm_2, font=("", 15))
        tb_12.place(x=970, y=560, width=350, height=30, anchor=tkinter.NW)
        tb_l.append(tb_12)
        sub_btn4 = ttk.Button(sub_frm_2, text="項目追加", width=100, command=btn4_click)
        sub_btn4.place(x=1150, y=600, width=80, height=30, anchor=tkinter.NW)
        sub_btn5 = ttk.Button(sub_frm_2, text="項目修正", width=100, command=btn5_click)
        sub_btn5.place(x=1240, y=600, width=80, height=30, anchor=tkinter.NW)
        sub_btn2 = ttk.Button(sub_frm_2, text="処理開始", width=100, command=btn2_click)
        sub_btn2.place(x=1240, y=650, width=80, height=30, anchor=tkinter.NW)
        sub_btn3 = ttk.Button(sub_frm_2, text="項目削除", width=100, command=btn3_click)
        sub_btn3.place(x=20, y=650, width=80, height=30, anchor=tkinter.NW)
        df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.material_order_manual'), con=engine.connect())
        df = df.fillna("").sort_values('id', ascending=True)
        tree.delete(*tree.get_children())
        i = 0
        for r in df.itertuples(index=False):
            tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
            if i & 1:
                tree.tag_configure(i, background="#CCFFFF")
            i = i + 1
        # 最大化ボタンを無効にする
        sub_win_2.resizable(False, False)
        sub_win_2.protocol("WM_DELETE_WINDOW", click_close)
        sub_win_2.mainloop()
    except Exception as ex:
        from program import p_error_proc
        p_error_proc.open(ex)
