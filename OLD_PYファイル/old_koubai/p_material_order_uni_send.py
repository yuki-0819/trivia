import os
import shutil
import io
import datetime
from dateutil.relativedelta import relativedelta
import time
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
import xlwings
import pandas
import pandas as pd
import numpy
from sqlalchemy import create_engine, text
from sqlalchemy.pool import NullPool
from sqlalchemy.orm.session import sessionmaker
from selenium import webdriver
from selenium.webdriver.common.keys import Keys as Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.by import By
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.support.select import Select
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.chrome.service import Service as ChromeService
#from selenium.webdriver.chrome import service as fs
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.edge.service import Service as EdgeService
from webdriver_manager.microsoft import EdgeChromiumDriverManager
from selenium.webdriver.edge.options import Options
import pywinauto
from pywinauto import Desktop
import pywinauto.mouse as mouse
import pywinauto.keyboard as keyboard
from pywinauto import Application

from program import p_db_conn


def open():
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y, engine_kp01_a = p_db_conn.open()

    # 処理開始_データ登録のみ
    def btn1_click():
        try:
            df_order = pandas.read_sql(sql=text('SELECT * FROM t_material_order.material_order_uni'), con=engine.connect())
            if df_order.empty:
                messagebox.showinfo("エラー", "処理を行うデータがありません。")
                return
            ans = messagebox.askyesno("確認", "この処理を続けると発注は行われず、要求の登録処理のみ行われます。\n発注処理まで行う場合にはオートメーションを行ってください。\n処理を続けますか？")
            if ans is False:
                return
            param = pandas.read_sql(sql=text('SELECT * FROM m_system.keep_place'), con=engine.connect())
            param = param[(param['keep_name'] == "帳票フォーマット保存先")]
            addr = ""
            for r in param.itertuples():
                addr = r.keep_address
                break
            open_file_1 = str(addr) + r'\order_uni.xlsx'
            df_format = pandas.read_excel(open_file_1, sheet_name='GZYOU', header=0, engine='openpyxl')
            col_l = ["code", "plant", "car_model", "parts_no", "order_recipient", "trading_company", "standard",
                     "plate_thickness",
                     "width", "length", "sheet_weight", "parts_weight", "weight_division", "request_date_1",
                     "production_1",
                     "request_date_2", "production_2", "request_date_3", "production_3", "request_date_4",
                     "production_4",
                     "request_date_5", "production_5"]
            for i, r in enumerate(col_l):
                df_format.columns.values[i] = r
            df = pandas.DataFrame(columns=col_l)
            for r in df_format.itertuples():
                df_ans = df_order[(df_order['parts_no'] == str(r.parts_no))]
                if not df_ans.empty:
                    if len(df_ans) != 1:
                        df_ans = df_ans[["code", "plant", "car_model", "parts_no", "order_recipient", "trading_company",
                                         "standard", "plate_thickness", "width", "length", "sheet_weight",
                                         "parts_weight",
                                         "weight_division", "request_date_1", "production_1", "request_date_2",
                                         "production_2", "request_date_3", "production_3", "request_date_4",
                                         "production_4",
                                         "request_date_5", "production_5"]]
                        df.loc[-1] = df_ans.iloc[-1]
                        for r in df.itertuples():
                            df_order = df_order.drop(df_order[(df_order['parts_no'] == r.parts_no) & (
                                        df_order['request_date_1'] == r.request_date_1)].index)
            for r in df_order.itertuples():
                df_format.loc[df_format['parts_no'] == r.parts_no, 'plant'] = r.plant
                df_format.loc[df_format['parts_no'] == r.parts_no, 'request_date_1'] = r.request_date_1
                df_format.loc[df_format['parts_no'] == r.parts_no, 'production_1'] = r.production_1
                df_format.loc[df_format['parts_no'] == r.parts_no, 'request_date_2'] = r.request_date_2
                df_format.loc[df_format['parts_no'] == r.parts_no, 'production_2'] = r.production_2
                df_format.loc[df_format['parts_no'] == r.parts_no, 'request_date_3'] = r.request_date_3
                df_format.loc[df_format['parts_no'] == r.parts_no, 'production_3'] = r.production_3
                df_format.loc[df_format['parts_no'] == r.parts_no, 'request_date_4'] = r.request_date_4
                df_format.loc[df_format['parts_no'] == r.parts_no, 'production_4'] = r.production_4
                df_format.loc[df_format['parts_no'] == r.parts_no, 'request_date_5'] = r.request_date_5
                df_format.loc[df_format['parts_no'] == r.parts_no, 'production_5'] = r.production_5
            if not df.empty:
                df_format = pandas.concat([df_format, df], ignore_index=True)
                df_format = df_format.sort_values(by=["parts_no", "request_date_1", ], ascending=[True, True, ])
            Array1 = df_format.values.tolist()
            wb_1 = openpyxl.load_workbook(open_file_1, read_only=False)
            ws_1 = wb_1['GZYOU']
            col_l = ["コード", "工場", "車種", "部品番号", "受注先", "商社", "規格", "板厚", "幅", "長さ", "素重",
                     "製重", "重量区分",
                     "要求日（１）", "生産数（１）", "要求日（２）", "生産数（２）", "要求日（３）", "生産数（３）", "要求日（４）",
                     "生産数（４）", "要求日（５）", "生産数（５）"]
            for i, c in enumerate(col_l):
                ws_1.cell(row=1, column=1 + i).value = c
            for y, row in enumerate(Array1):
                for x, cell in enumerate(row):
                    ws_1.cell(row=2 + y, column=1 + x, value=Array1[y][x])
            Save_1 = os.getcwd() + r"\program\temp\temp.xlsx"
            wb_1.save(Save_1)
            wb_1.close()
            df = pandas.read_sql(sql=text('SELECT * FROM m_system.keep_place'), con=engine.connect())
            df = df[(df['keep_name'] == "注文書_ユニプレス")]
            for r in df.itertuples():
                file_name_1 = shutil.copy(Save_1, r.keep_address + "\外注支給材要求P321_" + str(datetime.date.today()) + ".xlsx")
            # DB_hstへ保存
            col_l = ["code", "plant", "car_model", "parts_no", "order_recipient", "trading_company", "standard",
                     "plate_thickness", "width", "length", "sheet_weight", "parts_weight", "weight_division",
                     "request_date_1", "production_1", "request_date_2", "production_2", "request_date_3",
                     "production_3", "request_date_4", "production_4", "request_date_5", "production_5", "processor",
                     "processing_date", "request_year"]
            table_name_1 = "t_material_order.material_order_uni_hst"
            table_name_2 = "t_material_order.material_order_uni"
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            sql_1 = f'INSERT INTO {table_name_1} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
            sql_2 = f'delete from {table_name_2} ;'
            df_order = df_order.fillna("").replace({None: ""})
            dt = datetime.datetime.now()
            for r in df_order.itertuples():
                ans_l = []
                for c in col_l:
                    if c == "code" or c == "car_model" or c == "parts_no" or c == "standard" or c == "processor" or c == "weight_division":
                        if getattr(r, c) != "":
                            ans_l.append(str(getattr(r, c)))
                        else:
                            ans_l.append("")
                    elif c == "plant" or c == "order_recipient" or c == "trading_company" or c == "request_date_1" or c == "request_date_2" or c == "request_date_3" or c == "request_date_4" or c == "request_date_5":
                        if getattr(r, c) != "":
                            ans_l.append(int(getattr(r, c)))
                        else:
                            ans_l.append(None)
                    elif c == "processing_date":
                        ans_l.append(dt)
                    elif c == "request_year":
                        today = datetime.datetime.today()
                        year = today + datetime.timedelta(days=30)
                        formatted_month = str(year.strftime('%m'))  # 01形式で月を取得
                        year = str(year.year) + formatted_month
                        ans_l.append(str(year))
                    else:
                        if getattr(r, c) != "":
                            ans_l.append(float(getattr(r, c)))
                        else:
                            ans_l.append(None)
                Cur.execute(sql_1, ans_l)
                PGDB.commit()
            # システム注文履歴追加
            df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.material_order_uni_hst'), con=engine.connect())
            df = df[(df['processing_date'] == dt)].fillna("")
            table_name = 't_material_order.order_hst'
            col_l = ["order_id", "parts_no", "standard", "thickness", "width", "length", "order_source",
                     "delivery_destination", "deadline", "quantity", "unit", "processor", "processing_date",
                     "material_code"]
            df_mst = pandas.read_sql(sql=text('SELECT * FROM m_code.material_information_uni'), con=engine.connect())
            sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
            for i, r in enumerate(df.itertuples()):
                if str(r.request_date_1) != "":
                    id = "yuni_" + str(r.id) + "_A"
                    ans_l = [id, str(r.parts_no), str(r.standard), str(r.plate_thickness), str(r.width), str(r.length)]
                    if str(r.plant) == "2":
                        ans_l.append("浅原工場")
                        ans_l.append("浅原工場")
                    elif str(r.plant) == "6":
                        ans_l.append("サンテック")
                        ans_l.append("サンテック")
                    elif str(r.plant) == "7":
                        ans_l.append("防府工場")
                        ans_l.append("防府工場")
                    elif str(r.plant) == "8":
                        ans_l.append("井口鉄工所")
                        ans_l.append("井口鉄工所")
                    elif str(r.plant) == "9":
                        ans_l.append("カヤ工業")
                        ans_l.append("カヤ工業")
                    else:
                        ans_l.append("")
                        ans_l.append("")
                    txt = str(r.request_year)[0:4] + "-" + str(r.request_year)[4:6] + "-" + str(int(float(r.request_date_1)))
                    day = datetime.datetime.strptime(txt, "%Y-%m-%d").date()
                    ans_l.append(day)
                    ans_l.append(int(float(r.production_1)))
                    ans_l.append("枚")
                    ans_l.append(r.processor)
                    ans_l.append(r.processing_date)
                    df_ans = df_mst[(df_mst['parts_no'] == r.parts_no)]
                    if not df_ans.empty:
                        for row in df_ans.itertuples():
                            ans_l.append(row.material_code)
                            break
                    else:
                        ans_l.append("")
                    Cur.execute(sql, ans_l)
                if str(r.request_date_2) != "":
                    id = "yuni_" + str(r.id) + "_B"
                    ans_l = [id, str(r.parts_no), str(r.standard), str(r.plate_thickness), str(r.width), str(r.length)]
                    if str(r.plant) == "2":
                        ans_l.append("浅原工場")
                        ans_l.append("浅原工場")
                    elif str(r.plant) == "6":
                        ans_l.append("サンテック")
                        ans_l.append("サンテック")
                    elif str(r.plant) == "7":
                        ans_l.append("防府工場")
                        ans_l.append("防府工場")
                    elif str(r.plant) == "8":
                        ans_l.append("井口鉄工所")
                        ans_l.append("井口鉄工所")
                    elif str(r.plant) == "9":
                        ans_l.append("カヤ工業")
                        ans_l.append("カヤ工業")
                    else:
                        ans_l.append("")
                        ans_l.append("")
                    txt = str(r.request_year)[0:4] + "-" + str(r.request_year)[4:6] + "-" + str(int(float(r.request_date_2)))
                    day = datetime.datetime.strptime(txt, "%Y-%m-%d").date()
                    ans_l.append(day)
                    ans_l.append(int(float(r.production_2)))
                    ans_l.append("枚")
                    ans_l.append(r.processor)
                    ans_l.append(r.processing_date)
                    df_ans = df_mst[(df_mst['parts_no'] == r.parts_no)]
                    if not df_ans.empty:
                        for row in df_ans.itertuples():
                            ans_l.append(row.material_code)
                            break
                    else:
                        ans_l.append("")
                    Cur.execute(sql, ans_l)
                if str(r.request_date_3) != "":
                    id = "yuni_" + str(r.id) + "_C"
                    ans_l = [id, str(r.parts_no), str(r.standard), str(r.plate_thickness), str(r.width), str(r.length)]
                    if str(r.plant) == "2":
                        ans_l.append("浅原工場")
                        ans_l.append("浅原工場")
                    elif str(r.plant) == "6":
                        ans_l.append("サンテック")
                        ans_l.append("サンテック")
                    elif str(r.plant) == "7":
                        ans_l.append("防府工場")
                        ans_l.append("防府工場")
                    elif str(r.plant) == "8":
                        ans_l.append("井口鉄工所")
                        ans_l.append("井口鉄工所")
                    elif str(r.plant) == "9":
                        ans_l.append("カヤ工業")
                        ans_l.append("カヤ工業")
                    else:
                        ans_l.append("")
                        ans_l.append("")
                    txt = str(r.request_year)[0:4] + "-" + str(r.request_year)[4:6] + "-" + str(int(float(r.request_date_3)))
                    day = datetime.datetime.strptime(txt, "%Y-%m-%d").date()
                    ans_l.append(day)
                    ans_l.append(int(float(r.production_3)))
                    ans_l.append("枚")
                    ans_l.append(r.processor)
                    ans_l.append(r.processing_date)
                    df_ans = df_mst[(df_mst['parts_no'] == r.parts_no)]
                    if not df_ans.empty:
                        for row in df_ans.itertuples():
                            ans_l.append(row.material_code)
                            break
                    else:
                        ans_l.append("")
                    Cur.execute(sql, ans_l)
                if str(r.request_date_4) != "":
                    id = "yuni_" + str(r.id) + "_D"
                    ans_l = [id, str(r.parts_no), str(r.standard), str(r.plate_thickness), str(r.width), str(r.length)]
                    if str(r.plant) == "2":
                        ans_l.append("浅原工場")
                        ans_l.append("浅原工場")
                    elif str(r.plant) == "6":
                        ans_l.append("サンテック")
                        ans_l.append("サンテック")
                    elif str(r.plant) == "7":
                        ans_l.append("防府工場")
                        ans_l.append("防府工場")
                    elif str(r.plant) == "8":
                        ans_l.append("井口鉄工所")
                        ans_l.append("井口鉄工所")
                    elif str(r.plant) == "9":
                        ans_l.append("カヤ工業")
                        ans_l.append("カヤ工業")
                    else:
                        ans_l.append("")
                        ans_l.append("")
                    txt = str(r.request_year)[0:4] + "-" + str(r.request_year)[4:6] + "-" + str(int(float(r.request_date_4)))
                    day = datetime.datetime.strptime(txt, "%Y-%m-%d").date()
                    ans_l.append(day)
                    ans_l.append(int(float(r.production_4)))
                    ans_l.append("枚")
                    ans_l.append(r.processor)
                    ans_l.append(r.processing_date)
                    df_ans = df_mst[(df_mst['parts_no'] == r.parts_no)]
                    if not df_ans.empty:
                        for row in df_ans.itertuples():
                            ans_l.append(row.material_code)
                            break
                    else:
                        ans_l.append("")
                    Cur.execute(sql, ans_l)
                if str(r.request_date_5) != "":
                    id = "yuni_" + str(r.id) + "_E"
                    ans_l = [id, str(r.parts_no), str(r.standard), str(r.plate_thickness), str(r.width), str(r.length)]
                    if str(r.plant) == "2":
                        ans_l.append("浅原工場")
                        ans_l.append("浅原工場")
                    elif str(r.plant) == "6":
                        ans_l.append("サンテック")
                        ans_l.append("サンテック")
                    elif str(r.plant) == "7":
                        ans_l.append("防府工場")
                        ans_l.append("防府工場")
                    elif str(r.plant) == "8":
                        ans_l.append("井口鉄工所")
                        ans_l.append("井口鉄工所")
                    elif str(r.plant) == "9":
                        ans_l.append("カヤ工業")
                        ans_l.append("カヤ工業")
                    else:
                        ans_l.append("")
                        ans_l.append("")
                    txt = str(r.request_year)[0:4] + "-" + str(r.request_year)[4:6] + "-" + str(int(float(r.request_date_5)))
                    day = datetime.datetime.strptime(txt, "%Y-%m-%d").date()
                    ans_l.append(day)
                    ans_l.append(int(float(r.production_5)))
                    ans_l.append("枚")
                    ans_l.append(r.processor)
                    ans_l.append(r.processing_date)
                    df_ans = df_mst[(df_mst['parts_no'] == r.parts_no)]
                    if not df_ans.empty:
                        for row in df_ans.itertuples():
                            ans_l.append(row.material_code)
                            break
                    else:
                        ans_l.append("")
                    Cur.execute(sql, ans_l)
                PGDB.commit()
            # 月次データ反映
            """
            df_order = pandas.read_sql(sql=text('SELECT * FROM t_material_order.material_order_uni'), con=engine.connect())
            df_order['parts_no'] = df_order['parts_no'].str.strip()
            df_mst = pandas.read_sql(sql=text('SELECT * FROM m_code.material_information_uni'), con=engine.connect())
            col_l = ["supplier_code", "delivery_number", "material_code", "thickness", "width", "length", "parts_no",
                     "parts_no_colour", "parts_no_procedure", "receipt_date", "adjustment_money", "warehousing_number",
                     "warehousing_weight", "ws", "billing_address", "payment_destination", "ms_destination",
                     "new_material_price", "provision_division", "shipping_price", "coil_no", "order_no_1",
                     "klx_construction_no", "registration_date_1", "mill_symbol", "order_no_2", "remarks", "processor",
                     "registration_date_2", "content_check"]
            date = datetime.date.today()
            year = date.year
            month = date.month
            plant = [6, 8, 9]
            for p in plant:
                df_ans = df_order[(df_order['plant'] == p)].fillna("")
                if df_ans.empty:
                    continue
                df = pandas.DataFrame(columns=col_l)
                for i, r in enumerate(df_ans.itertuples()):
                    date_entry = datetime.date(int(year), int(month), int(r.request_date_1))
                    next_month_date = date_entry + relativedelta(months=1)
                    next_month_date = next_month_date.strftime("%Y%m%d")
                    ans_l = [r.parts_no, next_month_date, r.production_1]
                    df_dammy = pandas.DataFrame([ans_l], columns=['parts_no', 'receipt_date', 'warehousing_weight'])
                    df = pandas.concat([df, df_dammy], ignore_index=True)
                    for row in df_mst.itertuples():
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'material_code'] = str(row.material_code)
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'supplier_code'] = str(row.supplier_code)
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'thickness'] = float(row.thickness)
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'width'] = float(row.width)
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'length'] = float(row.length)
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'ws'] = str(row.ws)
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'billing_address'] = str(row.billing_address)
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'payment_destination'] = str(row.payment_destination)
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'new_material_price'] = float(row.new_material_price)
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'provision_division'] = str(row.provision_division)
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'klx_construction_no'] = str(row.klx_construction_no)
                        df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'content_check'] = int(0)
                    if r.request_date_2 != "":
                        if not numpy.isnan(r.request_date_2):
                            date_entry = datetime.date(int(year), int(month), int(r.request_date_2))
                            next_month_date = date_entry + relativedelta(months=1)
                            next_month_date = next_month_date.strftime("%Y%m%d")
                            ans_l = [r.parts_no, next_month_date, r.production_2]
                            df_dammy = pandas.DataFrame([ans_l], columns=['parts_no', 'receipt_date', 'warehousing_weight'])
                            df = pandas.concat([df, df_dammy], ignore_index=True)
                            for row in df_mst.itertuples():
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'material_code'] = row.material_code
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'supplier_code'] = row.supplier_code
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'thickness'] = row.thickness
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'width'] = row.width
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'length'] = row.length
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'ws'] = row.ws
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'billing_address'] = row.billing_address
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'payment_destination'] = row.payment_destination
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'new_material_price'] = row.new_material_price
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'provision_division'] = row.provision_division
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'klx_construction_no'] = row.klx_construction_no
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'content_check'] = int(0)
                    if r.request_date_3 != "":
                        if not numpy.isnan(r.request_date_3):
                            date_entry = datetime.date(int(year), int(month), int(r.request_date_3))
                            next_month_date = date_entry + relativedelta(months=1)
                            next_month_date = next_month_date.strftime("%Y%m%d")
                            ans_l = [r.parts_no, next_month_date, r.production_3]
                            df_dammy = pandas.DataFrame([ans_l], columns=['parts_no', 'receipt_date', 'warehousing_weight'])
                            df = pandas.concat([df, df_dammy], ignore_index=True)
                            for row in df_mst.itertuples():
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'material_code'] = row.material_code
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'supplier_code'] = row.supplier_code
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'thickness'] = row.thickness
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'width'] = row.width
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'length'] = row.length
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'ws'] = row.ws
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'billing_address'] = row.billing_address
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'payment_destination'] = row.payment_destination
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'new_material_price'] = row.new_material_price
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'provision_division'] = row.provision_division
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'klx_construction_no'] = row.klx_construction_no
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'content_check'] = int(0)
                    if r.request_date_4 != "":
                        if not numpy.isnan(r.request_date_4):
                            date_entry = datetime.date(int(year), int(month), int(r.request_date_4))
                            next_month_date = date_entry + relativedelta(months=1)
                            next_month_date = next_month_date.strftime("%Y%m%d")
                            ans_l = [r.parts_no, next_month_date, r.production_4]
                            df_dammy = pandas.DataFrame([ans_l], columns=['parts_no', 'receipt_date', 'warehousing_weight'])
                            df = pandas.concat([df, df_dammy], ignore_index=True)
                            for row in df_mst.itertuples():
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'material_code'] = row.material_code
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'supplier_code'] = row.supplier_code
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'thickness'] = row.thickness
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'width'] = row.width
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'length'] = row.length
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'ws'] = row.ws
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'billing_address'] = row.billing_address
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'payment_destination'] = row.payment_destination
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'new_material_price'] = row.new_material_price
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'provision_division'] = row.provision_division
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'klx_construction_no'] = row.klx_construction_no
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'content_check'] = int(0)
                    if r.request_date_5 != "":
                        if not numpy.isnan(r.request_date_5):
                            date_entry = datetime.date(int(year), int(month), int(r.request_date_5))
                            next_month_date = date_entry + relativedelta(months=1)
                            next_month_date = next_month_date.strftime("%Y%m%d")
                            ans_l = [r.parts_no, next_month_date, r.production_5]
                            df_dammy = pandas.DataFrame([ans_l], columns=['parts_no', 'receipt_date', 'warehousing_weight'])
                            df = pandas.concat([df, df_dammy], ignore_index=True)
                            for row in df_mst.itertuples():
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'material_code'] = row.material_code
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'supplier_code'] = row.supplier_code
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'thickness'] = row.thickness
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'width'] = row.width
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'length'] = row.length
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'ws'] = row.ws
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'billing_address'] = row.billing_address
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'payment_destination'] = row.payment_destination
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'new_material_price'] = row.new_material_price
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'provision_division'] = row.provision_division
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'klx_construction_no'] = row.klx_construction_no
                                df.loc[(df['parts_no'] == row.parts_no) & (df['receipt_date'] == next_month_date), 'content_check'] = int(0)
                if p == 6:
                    no = "UKS001"
                    for r in df.itertuples():
                        df.loc[
                            (df['parts_no'] == r.parts_no) & (df['receipt_date'] == r.receipt_date), 'delivery_number'] = no
                        no = no[3:6]
                        if int(no) <= 8:
                            no = int(no) + 1
                            no = "UKS00" + str(no)
                        elif int(no) <= 98:
                            no = int(no) + 1
                            no = "UKS0" + str(no)
                        else:
                            no = int(no) + 1
                            no = "UKS" + str(no)
                elif p == 8:
                    no = "UKI001"
                    for r in df.itertuples():
                        df.loc[
                            (df['parts_no'] == r.parts_no) & (df['receipt_date'] == r.receipt_date), 'delivery_number'] = no
                        no = no[3:6]
                        if int(no) <= 8:
                            no = int(no) + 1
                            no = "UKI00" + str(no)
                        elif int(no) <= 98:
                            no = int(no) + 1
                            no = "UKI0" + str(no)
                        else:
                            no = int(no) + 1
                            no = "UKI" + str(no)
                elif p == 9:
                    no = "UKK001"
                    for r in df.itertuples():
                        df.loc[
                            (df['parts_no'] == r.parts_no) & (df['receipt_date'] == r.receipt_date), 'delivery_number'] = no
                        no = no[3:6]
                        if int(no) <= 8:
                            no = int(no) + 1
                            no = "UKK00" + str(no)
                        elif int(no) <= 98:
                            no = int(no) + 1
                            no = "UKK0" + str(no)
                        else:
                            no = int(no) + 1
                            no = "UKK" + str(no)
                df = df.fillna("").replace({None: ""})
                table_name_3 = ""
                if p == 6:
                    table_name_3 = "t_price.material_claim_uni_san"
                elif p == 8:
                    table_name_3 = "t_price.material_claim_uni_ino"
                elif p == 9:
                    table_name_3 = "t_price.material_claim_uni_kaya"
                Cur.execute(f"delete from {table_name_3};")
                PGDB.commit()
                sql_3 = f'INSERT INTO {table_name_3} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
                login_name = getpass.getuser()
                for i, r in enumerate(df.itertuples()):
                    ans_l = []
                    for c in col_l:
                        if c == "thickness" or c == "width" or c == "length" or c == "adjustment_money" or c == "warehousing_number" or c == "warehousing_weight" or c == "new_material_price" or c == "shipping_price":
                            if getattr(r, c) != "":
                                ans_l.append(float(getattr(r, c)))
                            else:
                                ans_l.append(int(0))
                        elif c == "registration_date_1":
                            if getattr(r, c) != "":
                                ans_l.append(getattr(r, c))
                            else:
                                ans_l.append(None)
                        elif c == "processor":
                            ans_l.append(str(login_name))
                        elif c == "registration_date_2":
                            ans_l.append(datetime.datetime.now())
                        elif c == "content_check":
                            ans_l.append(int(0))
                        else:
                            if getattr(r, c) != "":
                                ans_l.append(str(getattr(r, c)))
                            else:
                                ans_l.append("")
                    Cur.execute(sql_3, ans_l)
                    PGDB.commit()
            """
            Cur.execute(sql_2, )
            PGDB.commit()
            Cur.close()
            PGDB.close()
            tree.delete(*tree.get_children())
            messagebox.showinfo("完了", "処理完了")
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 処理開始_送信＆登録
    def btn2_click():
        df_order = pandas.read_sql(sql=text('SELECT * FROM t_material_order.material_order_uni'), con=engine.connect())
        if df_order.empty:
            messagebox.showinfo("エラー", "処理を行うデータがありません。")
            return
        t_name = 't_automatic_processing.auto_start_flag'
        pgdb = psycopg2.connect(parameter)
        cur = pgdb.cursor()
        cur.execute(f'update {t_name} set flag = %s where no = %s;', ("実行", "flag_5",))
        pgdb.commit()
        cur.close()
        pgdb.close()
        messagebox.showinfo("完了",
                            "月間発注_ユニプレスの実行フラグを立てました。\n処理完了のメールが届くまで今しばらくお待ちください。")

    # 確認画面
    sub_win_2 = tkinter.Tk()
    sub_win_2.title("ユニプレス材料注文一覧")
    sub_win_2.geometry("1350x700")
    sub_frm_2 = ttk.Frame(sub_win_2)
    sub_frm_2.place(x=0, y=0, width=1350, height=700)
    l_tree = ["コード", "工場", "車種", "部品番号", "受注先", "商社", "規格", "板厚", "幅", "長さ", "素重", "製重", "重量区分", "要求日（１）",
              "生産数（１）", "要求日（２）", "生産数（２）", "要求日（３）", "生産数（３）", "要求日（４）", "生産数（４）", "要求日（５）", "生産数（５）",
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
    tree.place(x=10, y=10, height=640, width=1330, )
    scroll = tkinter.Scrollbar(tree, orient=tkinter.VERTICAL, command=tree.yview)
    scroll.pack(side=tkinter.RIGHT, fill="y")
    tree["yscrollcommand"] = scroll.set
    scroll2 = tkinter.Scrollbar(tree, orient=tkinter.HORIZONTAL, command=tree.xview)
    scroll2.pack(side=tkinter.BOTTOM, fill="x")
    tree["xscrollcommand"] = scroll2.set
    # ツリーでアイテムが選択されたときにon_select関数を呼び出すように設定
    #tree.bind("<<TreeviewSelect>>", on_select)
    sub_win_2.columnconfigure(0, weight=1)
    sub_win_2.rowconfigure(0, weight=1)
    sub_frm_2.columnconfigure(1, weight=1)
    df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.material_order_uni'), con=engine.connect())
    df = df.drop('id', axis=1).sort_values(by=["plant",], ascending=[True,]).fillna("")
    tree.delete(*tree.get_children())
    i = 0
    for r in df.itertuples(index=False):
        tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
        if i & 1:
            tree.tag_configure(i, background="#CCFFFF")
        i = i + 1
    sub_btn1 = ttk.Button(sub_frm_2, text="登録のみ", width=100, command=btn1_click)
    sub_btn1.place(x=1100, y=650, width=80, height=30, anchor=tkinter.NW)
    sub_btn2 = ttk.Button(sub_frm_2, text="送信・登録", width=100, command=btn2_click)
    sub_btn2.place(x=1200, y=650, width=80, height=30, anchor=tkinter.NW)
    sub_win_2.resizable(False, False)
    sub_win_2.mainloop()
