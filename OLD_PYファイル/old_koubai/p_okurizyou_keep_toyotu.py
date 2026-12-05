import os
import shutil
import io
import time
import datetime
import socket
import getpass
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
import pywinauto
from pywinauto import Desktop
import pywinauto.mouse as mouse
import pywinauto.keyboard as keyboard
from pywinauto import Application

from program import p_db_conn, p_mail_send_proc


def open():
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y, engine_kp01_a = p_db_conn.open()
    try:
        df = pandas.read_sql(sql=text('SELECT * FROM m_login.g_mail_code'), con=engine.connect())
        df = df[(df['employee_no'] == "system_2")]
        uid = ""
        pw = ""
        for r in df.itertuples():
            uid = str(r.uid)
            pw = str(r.pw)
            break
        df = pandas.read_sql(sql=text('SELECT * FROM m_system.keep_place'), con=engine.connect())
        options = webdriver.ChromeOptions()
        df = df[(df['keep_name'] == "送り状_temp")]
        save_dir = ""
        for r in df.itertuples():
            save_dir = str(r.keep_address)
            break
        prefs = {
            'download.default_directory': save_dir,  # ダウンロード先のフォルダ
            'download.prompt_for_download': False,  # ダウンロード前に保存先を聞かれるのを防ぐ
            'plugins.always_open_pdf_externally': True  # PDFファイルは常に外部プログラムで開く
        }
        options.add_experimental_option('prefs', prefs)
        path = os.getcwd() + r'\program\driver\chromedriver.exe'
        driver = webdriver.Chrome(service=ChromeService(executable_path=path), options=options)
        driver.get("https://mail.google.com/mail/")
        try:
            WebDriverWait(driver, 15).until(EC.presence_of_all_elements_located)
            driver.implicitly_wait(5)
        except TimeoutException as te:
            messagebox.showinfo("エラー", "Webページの応答がありません。\n時間をおいてやり直してください。")
            exit()
        driver.implicitly_wait(5)
        driver.find_elements(By.ID, 'identifierId')[0].send_keys(uid)
        driver.find_elements(By.XPATH, '//*[@id="identifierNext"]/div/button')[0].click()
        driver.implicitly_wait(5)
        driver.find_elements(By.XPATH, '//*[@id="password"]/div[1]/div/div[1]/input')[0].send_keys(pw)
        driver.implicitly_wait(5)
        driver.find_elements(By.XPATH, '//*[@id="passwordNext"]/div/button')[0].click()
        time.sleep(1)
        #  豊通送り状保存
        driver.find_element(By.XPATH,
                            '/html/body/div[8]/div[3]/div/div[1]/div/div[2]/div[2]/header/div[2]/div[2]/div[2]/form/div/table/tbody/tr/td/table/tbody/tr/td/div/input[1]').clear()
        driver.find_element(By.XPATH,
                            '/html/body/div[8]/div[3]/div/div[1]/div/div[2]/div[2]/header/div[2]/div[2]/div[2]/form/div/table/tbody/tr/td/table/tbody/tr/td/div/input[1]').send_keys(
            "label:okurizou_toyotumaterial")
        driver.find_element(By.XPATH,
                            '/html/body/div[8]/div[3]/div/div[1]/div/div[2]/div[2]/header/div[2]/div[2]/div[2]/form/button[4]').click()
        n_1 = 0
        n_2 = 0
        ok = 0
        for i_1 in range(5):
            for i_2 in range(5):
                try:
                    driver.implicitly_wait(0.5)
                    driver.find_element(By.XPATH,
                                        f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_1}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_2}]/div[4]/div[1]/div/table/tbody/tr')
                    driver.implicitly_wait(0.5)
                    ok = 1
                    break
                except Exception as ex:
                    n_2 += 1
                    continue
            if ok == 1:
                break
            n_1 += 1
            n_2 = 0
        if ok != 0:
            n_3 = 0
            n_4 = 0
            ok = 0
            driver.implicitly_wait(5)
            while True:
                try:
                    driver.find_elements(By.XPATH,
                                         f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_1}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_2}]/div[4]/div[1]/div/table/tbody/tr')[
                        0].click()
                    time.sleep(1)
                except Exception as ex:
                    break
                if ok == 0:
                    for i_1 in range(5):
                        for i_2 in range(5):
                            try:
                                driver.implicitly_wait(0.5)
                                driver.find_element(By.XPATH,
                                                    f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_3}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_4}]/div/div[2]/div[2]/div/div[3]/div/div/div/div/div/div[1]/div[2]/div[3]/div[4]/div[4]/span')
                                driver.implicitly_wait(0.5)
                                ok = 1
                                break
                            except Exception as ex:
                                n_4 += 1
                                continue
                        if ok == 1:
                            break
                        n_3 += 1
                        n_4 = 0
                file = driver.find_elements(By.XPATH,
                                            f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_3}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_4}]/div/div[2]/div[2]/div/div[3]/div/div/div/div/div/div[1]/div[2]/div[3]/div[4]/div[4]/span')
                if len(file) == 0:
                    pass
                elif len(file) >= 2:
                    for i, r in enumerate(file):
                        link = driver.find_element(By.XPATH,
                                                   f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_3}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_4}]/div/div[2]/div[2]/div/div[3]/div/div/div/div/div/div[1]/div[2]/div[3]/div[4]/div[4]/span[{1 + i}]/a')
                        url = link.get_attribute("href")
                        driver.implicitly_wait(5)
                        driver.get(url)
                        driver.implicitly_wait(5)
                        time.sleep(3)
                else:
                    link = driver.find_element(By.XPATH,
                                               f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_3}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_4}]/div/div[2]/div[2]/div/div[3]/div/div/div/div/div/div[1]/div[2]/div[3]/div[4]/div[4]/span/a')
                    url = link.get_attribute("href")
                    driver.implicitly_wait(5)
                    driver.get(url)
                    driver.implicitly_wait(5)
                    time.sleep(3)
                driver.find_element(By.XPATH,
                                    f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_1}]/div/div/div/div[1]/div[3]/div[1]/div/div[1]/div/div').click()
                time.sleep(1)
                driver.find_element(By.XPATH,
                                    f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_1}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_2}]/div[4]/div[1]/div/table/tbody/tr[1]/td[2]/div').click()
                time.sleep(0.5)
                driver.find_element(By.XPATH,
                                    f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_1}]/div/div/div/div[1]/div[2]/div[2]/div[1]/div/div/div[2]/div[3]/div').click()
                time.sleep(1)
        driver.close()
        driver.quit()
        df_kf = pandas.read_sql(sql=text('SELECT * FROM m_system.keep_place'), con=engine.connect())
        df_kf_temp = df_kf[(df_kf['keep_name'] == "送り状_temp")]
        # 移動元のフォルダ
        src_folder = ""
        for r in df_kf_temp.itertuples():
            src_folder = r.keep_address
            break
        # 移動先のフォルダ
        df_kf_mi = df_kf[(df_kf['keep_name'] == "送り状_豊通マテリアル")]
        dst_folder = ""
        for r in df_kf_mi.itertuples():
            dst_folder = r.keep_address
            break
        # 連番の開始番号
        start_number = 1
        # 移動元のフォルダ内のファイル一覧を取得
        files = os.listdir(src_folder)
        # ファイル数だけループして処理
        for i, filename in enumerate(files):
            # 拡張子がPDFのファイルのみ処理
            if os.path.splitext(filename)[1] == ".pdf":
                # 移動先のファイル名を作成
                dst_filename = str(datetime.date.today()) + "_{0:03}.pdf".format(start_number + i)
                # ファイルの移動
                shutil.move(os.path.join(src_folder, filename), os.path.join(dst_folder, dst_filename))
        messagebox.showinfo("完了", "保存完了")
    except Exception as ex:
        from program import p_error_proc
        p_error_proc.open(ex)

