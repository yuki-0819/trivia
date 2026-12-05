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
        df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.order_list_alumi_kaita'), con=engine.connect())
        df = df[["id", "order_number", "parts_no", "material_cd", "material_colour", "plate_thickness", "width",
                 "length", "quantity", "deadline_1", "deadline_2", "place_of_delivery", "remarks", "processor",
                 "processing_date"]].copy().fillna("")
        if df.empty:
            messagebox.showinfo("エラー", "処理を行うデータがありません")
            return
        ans = messagebox.askyesno("確認", "発注処理を行いますか？\n処理を続ける場合には承認済みの注文書（海田）を選択してください")
        if ans is False:
            return
        PGDB = psycopg2.connect(parameter)
        Cur = PGDB.cursor()
        param = pandas.read_sql(sql=text('SELECT * FROM m_system.keep_place'), con=engine.connect())
        param = param[(param['keep_name'] == "temp保存場所")]
        addr = ""
        for r in param.itertuples():
            addr = r.keep_address
            break
        save_file = str(addr) + r'\temp_alm_kaita.xlsx'
        #save_file = os.getcwd() + r'\program_flag\temp\temp_alm_kaita.xlsx'
        IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
        send_f_1 = tkinter.filedialog.askopenfilename(initialfile="", initialdir=IDir, title="ファイル選択",
                                                      filetypes=[("PDFファイル", "*.pdf")])
        send_f = shutil.copy(send_f_1, os.getcwd() + r'\program\temp\日特向け注文書_海田工場.pdf')
        send_f_2 = shutil.copy(save_file, os.getcwd() + r'\program\temp\日特向け注文書_海田工場.xlsx')
        # 送信先取得
        to_l = []
        cc_l = []
        bcc_l = []
        df = pandas.read_sql(sql=text('SELECT * FROM m_code.address_list'), con=engine.connect())
        df_ans = df[(df['mail_send_nitoku_alm'] == "to")]
        for r in df_ans.itertuples():
            to_l.append(str(r.mail_address))
        df_ans = df[(df['mail_send_nitoku_alm'] == "cc")]
        for r in df_ans.itertuples():
            cc_l.append(str(r.mail_address))
        df_ans = df[(df['mail_send_nitoku_alm'] == "bcc")]
        for r in df_ans.itertuples():
            bcc_l.append(str(r.mail_address))
        # 使用先メール本文
        to_use = 2
        # 添付ファイル
        send_l = []
        send_l.append(send_f)
        send_l.append(send_f_2)
        # 追加本文
        plus = ""
        p_mail_send_proc.open(to_l, cc_l, bcc_l, to_use, send_l, plus)
        df = pandas.read_sql(sql=text('SELECT * FROM m_system.keep_place'), con=engine.connect())
        df = df[(df['keep_name'] == "注文書_日特")]
        for r in df.itertuples():
            shutil.copy(send_f, r.keep_address + "\日特向け注文書_海田工場_" + str(datetime.date.today()) + ".pdf")
        df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.order_list_alumi_kaita'), con=engine.connect())
        col_l = ["order_number", "parts_no", "material_cd", "material_colour", "plate_thickness", "width", "length",
                 "deadline_1", "deadline_2", "place_of_delivery", "remarks", "processor", "processing_date", "quantity"]
        table_name = "t_material_order.order_hst_nnitoku"
        sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
        for row in df.itertuples():
            t_l = []
            for i, r in enumerate(row):
                if i == 0 or i == 1:
                    continue
                t_l.append(r)
            Cur.execute(sql, t_l)
        PGDB.commit()
        # システム発注登録
        df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.order_list_alumi_kaita'), con=engine.connect())
        df = df.fillna("")
        col_l_1 = ["id", "order_number", "parts_no", "material_cd", "material_colour", "plate_thickness", "width",
                   "length", "quantity", "deadline_1", "place_of_delivery", "remarks", "processor",
                   "processing_date", "order_source"]
        col_l_2 = ["order_id", "order_no", "parts_no", "material_code", "standard", "thickness", "width", "length",
                   "quantity", "deadline", "delivery_destination", "remarks", "processor", "processing_date",
                   "order_source"]
        table_name = 't_material_order.order_hst'
        sql = f'INSERT INTO {table_name} ({", ".join(col_l_2)}) VALUES ({", ".join(["%s"] * len(col_l_2))})'
        df_hst = pandas.read_sql(sql=text('SELECT * FROM t_material_order.order_hst_nnitoku'), con=engine.connect())
        for r in df.itertuples():
            ans_l = []
            for c in col_l_1:
                if c == "id":
                    df_ans = df_hst[(df_hst['order_number'] == str(r.order_number))]
                    for row in df_ans.itertuples():
                        ans = row.id
                        break
                    ans_l.append("alm_" + str(ans))
                elif c == "deadline_1" or c == "deadline_change":
                    if getattr(r, c) != "":
                        ans_l.append(getattr(r, c))
                    else:
                        ans_l.append(None)
                elif c == "quantity" or c == "quantity_change":
                    if getattr(r, c) != "":
                        ans_l.append(int(float(getattr(r, c))))
                    else:
                        ans_l.append(None)
                elif c == "order_source":
                    ans_l.append("海田工場")
                else:
                    ans_l.append(getattr(r, c))
            Cur.execute(sql, ans_l)
        Cur.execute(f"delete from t_material_order.order_list_alumi_kaita;")
        PGDB.commit()
        Cur.close()
        PGDB.close()
        messagebox.showinfo("完了", "処理完了")
    except Exception as ex:
        from program import p_error_proc
        p_error_proc.open(ex)
