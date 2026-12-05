import os
import io
import time
import socket
import getpass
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
import pandas
import pandas as pd
import numpy
from sqlalchemy import create_engine, text
from sqlalchemy.orm.session import sessionmaker
from sqlalchemy.pool import NullPool
from selenium import webdriver
from selenium.webdriver.common.keys import Keys as Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.by import By
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.support.select import Select
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.chrome.service import Service as ChromeService
from selenium.webdriver.edge.service import Service as EdgeService
from selenium.webdriver.edge.options import Options as edgeoptions
from selenium.webdriver.chrome.options import Options as chromeoptions
from webdriver_manager.chrome import ChromeDriverManager
from webdriver_manager.microsoft import EdgeChromiumDriverManager

from program import p_db_conn, p_mail_send_proc

def open():
    # DB接続
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y, engine_kp01_a = p_db_conn.open()
    try:
        df = pandas.read_sql(sql=text('SELECT * FROM m_system.keep_place'), con=engine.connect())
        df_ans = df[(df['keep_name'] == "請求書送信_有償材")]
        for r in df_ans.itertuples():
            folder_path = str(r.keep_address)
            break
        value = "納品書兼請求書"
        n = 0
        file_l = os.listdir(folder_path)
        for file_name in file_l:
            if value in file_name:
                n += 1
                break
        if n != 1:
            messagebox.showinfo("エラー", "指定したフォルダに納品書兼請求書の明細が保存されていません")
            return
        code_l = []
        df = pandas.read_sql(sql=text('SELECT * FROM m_code.scrap_difference_output'), con=engine.connect())
        df_ans = df[(df['paid_send'] == 1)]
        for r in df_ans.itertuples():
            code_l.append(str(int(float(r.suppliers_code))))
        from program import p_mail_send_proc
        for i, code in enumerate(code_l):
            f_name_l = []
            f_name = [code, "納品書兼請求書.xlsx"]
            for file_name in file_l:
                if all(keyword in file_name for keyword in f_name):
                    f_name_l.append(str(os.path.join(folder_path, file_name)))
            if len(f_name_l) == 0:
                continue
            # 使用先メール番号
            to_l = []
            cc_l = []
            bcc_l = []
            df = pandas.read_sql(sql=text('SELECT * FROM m_code.address_list'), con=engine.connect())
            if code == "1040":
                df_ans = df[(df['mail_send_paid_materials'] == "to") & (df['code'] == "1040")]
                for r in df_ans.itertuples():
                    to_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "to") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    to_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "cc") & (df['code'] == "1040")]
                for r in df_ans.itertuples():
                    cc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "cc") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    cc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "bcc") & (df['code'] == "1040")]
                for r in df_ans.itertuples():
                    bcc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "bcc") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    bcc_l.append(str(r.mail_address))
            elif code == "1090":
                df_ans = df[(df['mail_send_paid_materials'] == "to") & (df['code'] == "1090")]
                for r in df_ans.itertuples():
                    to_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "to") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    to_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "cc") & (df['code'] == "1090")]
                for r in df_ans.itertuples():
                    cc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "cc") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    cc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "bcc") & (df['code'] == "1090")]
                for r in df_ans.itertuples():
                    bcc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "bcc") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    bcc_l.append(str(r.mail_address))
            elif code == "1200":
                df_ans = df[(df['mail_send_paid_materials'] == "to") & (df['code'] == "1200")]
                for r in df_ans.itertuples():
                    to_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "to") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    to_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "cc") & (df['code'] == "1200")]
                for r in df_ans.itertuples():
                    cc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "cc") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    cc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "bcc") & (df['code'] == "1200")]
                for r in df_ans.itertuples():
                    bcc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "bcc") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    bcc_l.append(str(r.mail_address))
            elif code == "1215":
                df_ans = df[(df['mail_send_paid_materials'] == "to") & (df['code'] == "1215")]
                for r in df_ans.itertuples():
                    to_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "to") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    to_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "cc") & (df['code'] == "1215")]
                for r in df_ans.itertuples():
                    cc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "cc") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    cc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "bcc") & (df['code'] == "1215")]
                for r in df_ans.itertuples():
                    bcc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "bcc") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    bcc_l.append(str(r.mail_address))
            elif code == "1250":
                df_ans = df[(df['mail_send_paid_materials'] == "to") & (df['code'] == "1250")]
                for r in df_ans.itertuples():
                    to_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "to") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    to_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "cc") & (df['code'] == "1250")]
                for r in df_ans.itertuples():
                    cc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "cc") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    cc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "bcc") & (df['code'] == "1250")]
                for r in df_ans.itertuples():
                    bcc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "bcc") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    bcc_l.append(str(r.mail_address))
            elif code == "1290":
                df_ans = df[(df['mail_send_paid_materials'] == "to") & (df['code'] == "1290")]
                for r in df_ans.itertuples():
                    to_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "to") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    to_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "cc") & (df['code'] == "1290")]
                for r in df_ans.itertuples():
                    cc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "cc") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    cc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "bcc") & (df['code'] == "1290")]
                for r in df_ans.itertuples():
                    bcc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "bcc") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    bcc_l.append(str(r.mail_address))
            elif code == "1400":
                df_ans = df[(df['mail_send_paid_materials'] == "to") & (df['code'] == "1400")]
                for r in df_ans.itertuples():
                    to_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "to") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    to_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "cc") & (df['code'] == "1400")]
                for r in df_ans.itertuples():
                    cc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "cc") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    cc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "bcc") & (df['code'] == "1400")]
                for r in df_ans.itertuples():
                    bcc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "bcc") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    bcc_l.append(str(r.mail_address))
            elif code == "1580":
                df_ans = df[(df['mail_send_paid_materials'] == "to") & (df['code'] == "1580")]
                for r in df_ans.itertuples():
                    to_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "to") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    to_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "cc") & (df['code'] == "1580")]
                for r in df_ans.itertuples():
                    cc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "cc") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    cc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "bcc") & (df['code'] == "1580")]
                for r in df_ans.itertuples():
                    bcc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "bcc") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    bcc_l.append(str(r.mail_address))
            elif code == "2737":
                df_ans = df[(df['mail_send_paid_materials'] == "to") & (df['code'] == "2737")]
                for r in df_ans.itertuples():
                    to_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "to") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    to_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "cc") & (df['code'] == "2737")]
                for r in df_ans.itertuples():
                    cc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "cc") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    cc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "bcc") & (df['code'] == "2737")]
                for r in df_ans.itertuples():
                    bcc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "bcc") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    bcc_l.append(str(r.mail_address))
            elif code == "3108":
                df_ans = df[(df['mail_send_paid_materials'] == "to") & (df['code'] == "3108")]
                for r in df_ans.itertuples():
                    to_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "to") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    to_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "cc") & (df['code'] == "3108")]
                for r in df_ans.itertuples():
                    cc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "cc") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    cc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "bcc") & (df['code'] == "3108")]
                for r in df_ans.itertuples():
                    bcc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "bcc") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    bcc_l.append(str(r.mail_address))
            elif code == "4323":
                df_ans = df[(df['mail_send_paid_materials'] == "to") & (df['code'] == "4323")]
                for r in df_ans.itertuples():
                    to_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "to") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    to_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "cc") & (df['code'] == "4323")]
                for r in df_ans.itertuples():
                    cc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "cc") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    cc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "bcc") & (df['code'] == "4323")]
                for r in df_ans.itertuples():
                    bcc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "bcc") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    bcc_l.append(str(r.mail_address))
            elif code == "6754":
                df_ans = df[(df['mail_send_paid_materials'] == "to") & (df['code'] == "6754")]
                for r in df_ans.itertuples():
                    to_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "to") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    to_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "cc") & (df['code'] == "6754")]
                for r in df_ans.itertuples():
                    cc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "cc") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    cc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "bcc") & (df['code'] == "6754")]
                for r in df_ans.itertuples():
                    bcc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "bcc") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    bcc_l.append(str(r.mail_address))
            elif code == "1910":
                df_ans = df[(df['mail_send_paid_materials'] == "to") & (df['code'] == "1910")]
                for r in df_ans.itertuples():
                    to_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "to") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    to_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "cc") & (df['code'] == "1910")]
                for r in df_ans.itertuples():
                    cc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "cc") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    cc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "bcc") & (df['code'] == "1910")]
                for r in df_ans.itertuples():
                    bcc_l.append(str(r.mail_address))
                df_ans = df[(df['mail_send_paid_materials'] == "bcc") & (df['code'] == "0000")]
                for r in df_ans.itertuples():
                    bcc_l.append(str(r.mail_address))
            else:
                to_l.append("y.kitamura@keylex.co.jp")
            # 使用先メール本文
            to_use = 9
            # 添付ファイル
            send_l = f_name_l
            # 本文追加
            plus = ""
            p_mail_send_proc.open(to_l, cc_l, bcc_l, to_use, send_l, plus)
            time.sleep(2)
        messagebox.showinfo("完了", "送信完了")
    except Exception as ex:
        from program import p_error_proc
        p_error_proc.open(ex)
