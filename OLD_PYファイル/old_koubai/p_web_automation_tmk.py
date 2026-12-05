import os
import shutil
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
import getpass
import socket

import psycopg2
from psycopg2 import extras
import openpyxl
from openpyxl.styles.borders import Border, Side
from openpyxl.styles import Font
from openpyxl.chart import BarChart, Reference, Series, RadarChart, LineChart, PieChart, ProjectedPieChart
from openpyxl.formatting.rule import Rule, ColorScaleRule, CellIsRule, FormulaRule, ColorScale, FormatObject, IconSet
from openpyxl.styles import Color, PatternFill, Alignment
from openpyxl.drawing.image import Image
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.worksheet.datavalidation import DataValidation
import pandas
import pandas as pd
import numpy
from sqlalchemy import create_engine, text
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

from program import p_db_conn, p_mail_send_proc


def open():
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00, engine_kp01 = p_db_conn.open()
    try:
        df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.order_list_tmk'), con=engine.connect())
        if df.empty:
            messagebox.showinfo("エラー", "処理を行うデータがありません")
            return
        PGDB = psycopg2.connect(parameter)
        Cur = PGDB.cursor()
        param = pandas.read_sql(sql=text('SELECT * FROM m_system.keep_place'), con=engine.connect())
        param = param[(param['keep_name'] == "temp保存場所")]
        addr = ""
        for r in param.itertuples():
            addr = r.keep_address
            break
        save_file = str(addr) + r'\temp_tmk.xlsx'
        ans = messagebox.askyesno("確認", "続けて発注処理を行いますか？\n処理を続ける場合には承認済みのTMKコイル注文書（海田工場）を選択してください")
        if ans is False:
            return
        IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
        send_f_1 = tkinter.filedialog.askopenfilename(initialfile="", initialdir=IDir, title="ファイル選択",
                                                      filetypes=[("PDFファイル", "*.pdf")])
        if len(send_f_1) == "":
            return
        send_f = shutil.copy(send_f_1, os.getcwd() + r'\program\temp\ワイテック向けTMKコイル注文書.pdf')
        send_f_2 = shutil.copy(save_file, os.getcwd() + r'\program\temp\ワイテック向けTMKコイル注文書.xlsx')
        # 送信先取得
        to_l = []
        cc_l = []
        bcc_l = []
        df = pandas.read_sql(sql=text('SELECT * FROM m_code.address_list'), con=engine.connect())
        df_ans = df[(df['mail_send_tmk'] == "to")]
        for r in df_ans.itertuples():
            to_l.append(str(r.mail_address))
        df_ans = df[(df['mail_send_tmk'] == "cc")]
        for r in df_ans.itertuples():
            cc_l.append(str(r.mail_address))
        df_ans = df[(df['mail_send_tmk'] == "bcc")]
        for r in df_ans.itertuples():
            bcc_l.append(str(r.mail_address))
        # 使用先メール本文
        to_use = 4
        # 添付ファイル
        send_l = [send_f, send_f_2]
        # 追加本文
        plus = ""
        p_mail_send_proc.open(to_l, cc_l, bcc_l, to_use, send_l, plus)
        df = pandas.read_sql(sql=text('SELECT * FROM m_system.keep_place'), con=engine.connect())
        df = df[(df['keep_name'] == "注文書_TMKコイル")]
        for r in df.itertuples():
            shutil.copy(send_f, r.keep_address + "\ワイテック向けTMKコイル注文書_" + str(datetime.date.today()) + ".pdf")
        df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.order_list_tmk'), con=engine.connect())
        col_l = ["order_number", "parts_no", "material_cd", "material_colour", "plate_thickness", "width", "length",
                 "quantity", "deadline", "remarks", "processor", "order_date"]
        previous_row_values = None
        for i in range(1, len(df)):
            if pd.isna(df.loc[i, 'parts_no']) or df.loc[i, 'parts_no'] == '':
                # A列が空白の場合、前の行のA列、B列、C列の値をコピー
                df.loc[i, ['parts_no', 'material_cd', 'material_colour', 'plate_thickness', 'width', 'length']] = \
                df.loc[i - 1, ['parts_no', 'material_cd', 'material_colour', 'plate_thickness', 'width', 'length']]
            else:
                # A列が空白でない場合、変数にその行の値を代入
                previous_row_values = df.loc[
                    i, ['parts_no', 'material_cd', 'material_colour', 'plate_thickness', 'width', 'length']]
            # 空白の行に変数の値をコピー
            if pd.isna(df.loc[i, 'parts_no']) or df.loc[i, 'parts_no'] == '':
                df.loc[i, ['parts_no', 'material_cd', 'material_colour', 'plate_thickness', 'width',
                           'length']] = previous_row_values
        table_name = "t_material_order.order_hst_tmk"
        login_name = getpass.getuser()
        sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
        dt = datetime.datetime.now()
        for r in df.itertuples():
            ans_l = []
            for c in col_l:
                if c == "plate_thickness" or c == "width" or c == "quantity":
                    if getattr(r, c) != "":
                        ans_l.append(float(getattr(r, c)))
                    else:
                        ans_l.append(None)
                elif c == "deadline":
                    if getattr(r, c) != "":
                        ans_l.append(getattr(r, c))
                    else:
                        ans_l.append(None)
                elif c == "processor":
                    ans_l.append(login_name)
                elif c == "order_date":
                    ans_l.append(dt)
                else:
                    if getattr(r, c) != "":
                        ans_l.append(getattr(r, c))
                    else:
                        ans_l.append(None)
            Cur.execute(sql, ans_l)
        PGDB.commit()
        # システム注文履歴追記
        df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.order_hst_tmk'), con=engine.connect())
        df = df[(df['order_date'] == dt)].fillna("")
        col_l_1 = ["id", "order_number", "parts_no", "material_cd", "material_colour", "plate_thickness", "width",
                   "length", "quantity", "deadline", "delivery_record", "remarks", "processor", "order_date",
                   "order_source", "delivery_destination", "unit"]
        col_l_2 = ["order_id", "order_no", "parts_no", "material_code", "standard", "thickness", "width", "length",
                   "quantity", "deadline", "quantity_achievements", "remarks", "processor", "processing_date",
                   "order_source", "delivery_destination", "unit"]
        table_name = 't_material_order.order_hst'
        sql = f'INSERT INTO {table_name} ({", ".join(col_l_2)}) VALUES ({", ".join(["%s"] * len(col_l_2))})'
        for r in df.itertuples():
            ans_l = []
            for c in col_l_1:
                if c == "id":
                    ans_l.append("tmk_" + str(getattr(r, c)))
                elif c == "deadline":
                    if getattr(r, c) != "":
                        ans_l.append(getattr(r, c))
                    else:
                        ans_l.append(None)
                elif c == "quantity" or c == "delivery_record":
                    if getattr(r, c) != "":
                        ans_l.append(int(float(getattr(r, c))))
                    else:
                        ans_l.append(None)
                elif c == "order_source":
                    ans_l.append("海田工場")
                elif c == "delivery_destination":
                    ans_l.append("海田工場")
                elif c == "unit":
                    ans_l.append("kg")
                else:
                    ans_l.append(getattr(r, c))
            Cur.execute(sql, ans_l)
        PGDB.commit()
        Cur.execute(f"delete from t_material_order.order_list_tmk;")
        PGDB.commit()
        Cur.close()
        PGDB.close()
        messagebox.showinfo("完了", "処理完了")
    except Exception as ex:
        from program import p_error_proc
        p_error_proc.open(ex)
