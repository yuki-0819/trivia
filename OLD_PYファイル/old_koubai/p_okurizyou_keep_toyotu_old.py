import os
import shutil
import sys
import re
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
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.edge.service import Service as EdgeService
from webdriver_manager.microsoft import EdgeChromiumDriverManager
from selenium.webdriver.edge.options import Options
import pywinauto
from pywinauto import Desktop
import pywinauto.mouse as mouse
import pywinauto.keyboard as keyboard
from pywinauto import Application
import getpass

def open():
    s_user = tkinter.simpledialog.askstring(title="開始", prompt="処理を開始します。\n下記のテキストボックスに処理を行う番号を入力してください。\n（通常は「system_2」を入力してください）", initialvalue="system_2")
    if s_user is None:
        return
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
    df1 = pandas.read_sql(sql=text('SELECT * FROM m_login.g_mail_code'), con=engine.connect())
    df1 = df1[(df1['employee_no'] == str(s_user))]
    uid = ""
    pw = ""
    for r in df1.itertuples():
        uid = str(r.uid)
        pw = str(r.pw)
        break
    if df1.empty is True:
        messagebox.showinfo("エラー", "該当の社員が登録されていません。")
        return
    # Chromeドライバー
    df_kf = pandas.read_sql(sql=text('SELECT * FROM m_system.keep_place'), con=engine.connect())
    options = webdriver.ChromeOptions()
    df_kf_temp = df_kf[(df_kf['keep_name'] == "送り状_temp")]
    #save_dir = rf"{df_kf_temp.iat[0, 2]}"
    save_dir = ""
    for r in df_kf_temp.itertuples():
        save_dir = r.keep_address
        break
    prefs = {
        'download.default_directory': save_dir,  # ダウンロード先のフォルダ
        'download.prompt_for_download': False,   # ダウンロード前に保存先を聞かれるのを防ぐ
        'plugins.always_open_pdf_externally': True  # PDFファイルは常に外部プログラムで開く
    }
    options.add_experimental_option('prefs', prefs)
    path = os.getcwd() + r'\program\driver\chromedriver.exe'
    driver = webdriver.Chrome(service=ChromeService(executable_path=path), options=options)
    driver.get("https://mail.google.com/mail/u/0/h/1p1i8tnm40dxs/")
    try:
        WebDriverWait(driver, 15).until(EC.presence_of_all_elements_located)
        driver.implicitly_wait(5)
    except TimeoutException as te:
        messagebox.showinfo("エラー", "Webページの応答がありません。\n時間をおいてやり直してください。")
        return
    driver.find_element(By.XPATH, '/html/body/div[1]/div[1]/div[2]/div/c-wiz/div/div[2]/div/div[1]/div/form/span/section/div/div/div[1]/div/div[1]/div/div[1]/input').click()
    driver.find_element(By.XPATH, '/html/body/div[1]/div[1]/div[2]/div/c-wiz/div/div[2]/div/div[1]/div/form/span/section/div/div/div[1]/div/div[1]/div/div[1]/input').send_keys(uid)
    driver.find_element(By.XPATH, '/html/body/div[1]/div[1]/div[2]/div/c-wiz/div/div[2]/div/div[2]/div/div[1]/div/div/button').click()
    driver.find_element(By.XPATH, '/html/body/div[1]/div[1]/div[2]/div/c-wiz/div/div[2]/div/div[1]/div/form/span/section[2]/div/div/div[1]/div[1]/div/div/div/div/div[1]/div/div[1]/input').click()
    driver.find_element(By.XPATH, '/html/body/div[1]/div[1]/div[2]/div/c-wiz/div/div[2]/div/div[1]/div/form/span/section[2]/div/div/div[1]/div[1]/div/div/div/div/div[1]/div/div[1]/input').send_keys(pw)
    driver.find_element(By.XPATH, '/html/body/div[1]/div[1]/div[2]/div/c-wiz/div/div[2]/div/div[2]/div/div[1]/div/div/button').click()
    handle_array = driver.window_handles
    driver.switch_to.window(handle_array[0])
    # 三刀屋送り状保存
    driver.find_element(By.XPATH, '//*[@id="sbq"]').send_keys("label:okurizou_toyotumaterial")  # 変更の必要あり
    driver.find_element(By.NAME, 'nvp_site_mail').click()
    elements = driver.find_elements(By.XPATH, '/html/body/table[2]/tbody/tr/td[2]/table[1]/tbody/tr/td[2]/form/table[2]/tbody/tr')
    for element in elements:
        driver.find_elements(By.XPATH, '/html/body/table[2]/tbody/tr/td[2]/table[1]/tbody/tr/td[2]/form/table[2]/tbody/tr')[0].click()
        files = driver.find_elements(By.PARTIAL_LINK_TEXT, 'ダウンロード')
        if len(files) == 1:
            try:
                link = driver.find_element(By.PARTIAL_LINK_TEXT, 'ダウンロード')
                url = link.get_attribute("href")
                driver.get(url)
                driver.find_element(By.XPATH, '/html/body/table[2]/tbody/tr/td[2]/table[1]/tbody/tr/td[2]/table[1]/tbody/tr/td[1]/b/a').click()
                driver.find_element(By.XPATH, '/html/body/table[2]/tbody/tr/td[2]/table[1]/tbody/tr/td[2]/form/table[2]/tbody/tr[1]/td[1]/input').click()
                driver.find_elements(By.NAME, 'nvp_a_tr')[0].click()
            except Exception as ex:
                pass
        elif len(files) == 0:
            driver.find_element(By.NAME, 'nvp_site_mail').click()
            continue
        else:
            n = 2
            for i, file in enumerate(files):
                if i == 0:
                    continue
                try:
                    link = driver.find_element(By.XPATH, f'//div/table/tbody/tr[{n}]/td/table/tbody/tr/td[3]/a[2]')
                    url = link.get_attribute("href")
                    driver.get(url)
                except Exception as ex:
                    pass
                n += 1
            driver.find_element(By.XPATH, '/html/body/table[2]/tbody/tr/td[2]/table[1]/tbody/tr/td[2]/table[1]/tbody/tr/td[1]/b/a').click()
            driver.find_element(By.XPATH, '/html/body/table[2]/tbody/tr/td[2]/table[1]/tbody/tr/td[2]/form/table[2]/tbody/tr[1]/td[1]/input').click()
            driver.find_elements(By.NAME, 'nvp_a_tr')[0].click()
    # 移動元のフォルダ
    #src_folder = rf"{df_kf_temp.iat[0, 2]}"
    src_folder = ""
    for r in df_kf_temp.itertuples():
        src_folder = r.keep_address
        break
    # 移動先のフォルダ
    df_kf_mi = df_kf[(df_kf['keep_name'] == "送り状_豊通マテリアル")]
    #dst_folder = rf"{df_kf_mi.iat[0, 2]}"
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
    driver.close()
    driver.quit()
    messagebox.showinfo("完了", "保存完了")