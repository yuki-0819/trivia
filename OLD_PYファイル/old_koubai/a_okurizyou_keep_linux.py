import os
import shutil
import sys
import io
import csv
import datetime
import time
import struct
import platform
import requests
import logging
import ctypes
import subprocess
import socket
import getpass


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
import pyvirtualdisplay
#import pywinauto
#from pywinauto import Desktop
#import pywinauto.mouse as mouse
#import pywinauto.keyboard as keyboard
#from pywinauto import Application

s_user = "system_2"
# DB接続
file = r'/home/master/auto_program/file/config/db_conn_conf.txt'
with io.open(fr'{file}', mode='r', encoding='utf-8') as f:
    lines = f.readlines()
    host = lines[0].strip().replace("host=", "")
    dbname = lines[1].strip().replace("database=", "")
    user = lines[2].strip().replace("user=", "")
    password = lines[3].strip().replace("password=", "")
    port = lines[4].strip().replace("port=", "")
engine = create_engine(f'postgresql://{user}:{password}@{host}:{port}/{dbname}?client_encoding=utf8', isolation_level="AUTOCOMMIT")
Parameter = "host=%s port=%s dbname=%s user=%s password=%s" % (host, port, dbname, user, password,)
try:
    print("Webドライバーを確認しています。しばらくお待ちください。")
    # コンソールウィンドウを表示する
    folder_path = r'/home/master/auto_program/file/program_flag/driver'
    target_filename = 'chromedriver'
    driver_path = ChromeDriverManager().install()
    files_in_folder = os.listdir(folder_path)
    # 削除対象のファイルが存在するかチェックし、存在する場合は削除
    for filename in files_in_folder:
        if filename == target_filename:
            file_path = os.path.join(folder_path, filename)
            os.remove(file_path)
            print(f'{target_filename} を削除しました。')
    shutil.move(driver_path, folder_path)
    print(f'{target_filename} を取得しました。')
    time.sleep(1)
    #  仮想ディスプレイ起動
    display = pyvirtualdisplay.Display(visible=0, size=(1024, 768))
    display.start()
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
    df = df[(df['keep_name'] == "送り状_temp_linux")]
    save_dir = ""
    src_folder = ""
    for r in df.itertuples():
        save_dir = str(r.keep_address)
        src_folder = str(r.keep_address)
        break
    df_kf = pandas.read_sql(sql=text('SELECT * FROM m_system.keep_place'), con=engine.connect())
    prefs = {
        'download.default_directory': save_dir,  # ダウンロード先のフォルダ
        'download.prompt_for_download': False,  # ダウンロード前に保存先を聞かれるのを防ぐ
        'plugins.always_open_pdf_externally': True  # PDFファイルは常に外部プログラムで開く
    }
    options.add_experimental_option('prefs', prefs)
    #options.add_argument("--headless")
    options.add_argument("--disable-dev-shm-usage")
    path = r'/home/master/auto_program/file/program_flag/driver/chromedriver'
    # フォースワン保存
    driver = webdriver.Chrome(service=ChromeService(executable_path=path), options=options)
    driver.get("https://mail.google.com/mail/")
    try:
        WebDriverWait(driver, 15).until(EC.presence_of_all_elements_located)
        driver.implicitly_wait(5)
    except TimeoutException as te:
        exit()
    driver.implicitly_wait(5)
    driver.find_elements(By.ID, 'identifierId')[0].send_keys(uid)
    driver.find_elements(By.XPATH, '//*[@id="identifierNext"]/div/button')[0].click()
    driver.implicitly_wait(5)
    time.sleep(5)
    driver.find_elements(By.XPATH, '//*[@id="password"]/div[1]/div/div[1]/input')[0].send_keys(pw)
    driver.implicitly_wait(5)
    driver.find_elements(By.XPATH, '//*[@id="passwordNext"]/div/button')[0].click()
    time.sleep(5)
    #  フォースワン送り状保存
    driver.find_element(By.XPATH, '/html/body/div[8]/div[3]/div/div[1]/div/div[2]/div[2]/header/div[2]/div[2]/div[2]/form/div/table/tbody/tr/td/table/tbody/tr/td/div/input[1]').clear()
    driver.find_element(By.XPATH, '/html/body/div[8]/div[3]/div/div[1]/div/div[2]/div[2]/header/div[2]/div[2]/div[2]/form/div/table/tbody/tr/td/table/tbody/tr/td/div/input[1]').send_keys("label:okurizyou_forceone")
    driver.find_element(By.XPATH, '/html/body/div[8]/div[3]/div/div[1]/div/div[2]/div[2]/header/div[2]/div[2]/div[2]/form/button[4]').click()
    time.sleep(5)
    n_1 = 0
    n_2 = 0
    n_5 = 0
    ok = 0
    for i_1 in range(5):
        for i_2 in range(5):
            try:
                driver.implicitly_wait(0.5)
                driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_1}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_2}]/div[4]/div[1]/div/table/tbody/tr')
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
                driver.find_elements(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_1}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_2}]/div[4]/div[1]/div/table/tbody/tr')[0].click()
                time.sleep(5)
            except Exception as ex:
                break
            if ok == 0:
                for i_1 in range(5):
                    for i_2 in range(5):
                        try:
                            driver.implicitly_wait(0.5)
                            driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_3}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_4}]/div/div[2]/div[2]/div/div[3]/div/div/div/div/div/div[1]/div[2]/div[3]/div[4]/div[4]/span')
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
            file = driver.find_elements(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_3}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_4}]/div/div[2]/div[2]/div/div[3]/div/div/div/div/div/div[1]/div[2]/div[3]/div[4]/div[4]/span')
            if len(file) == 0:
                pass
            elif len(file) >= 2:
                for i, r in enumerate(file):
                    link = driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_3}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_4}]/div/div[2]/div[2]/div/div[3]/div/div/div/div/div/div[1]/div[2]/div[3]/div[4]/div[4]/span[{1 + i}]/a')
                    url = link.get_attribute("href")
                    driver.implicitly_wait(5)
                    driver.get(url)
                    driver.implicitly_wait(5)
                    time.sleep(5)
            else:
                link = driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_3}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_4}]/div/div[2]/div[2]/div/div[3]/div/div/div/div/div/div[1]/div[2]/div[3]/div[4]/div[4]/span/a')
                url = link.get_attribute("href")
                driver.implicitly_wait(5)
                driver.get(url)
                driver.implicitly_wait(5)
                time.sleep(5)
            driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_1}]/div/div/div/div[1]/div[3]/div[1]/div/div[1]/div/div').click()
            time.sleep(5)
            driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_1}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_2}]/div[4]/div[1]/div/table/tbody/tr[1]/td[2]/div').click()
            time.sleep(5)
            driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_1}]/div/div/div/div[1]/div[2]/div[2]/div[1]/div/div/div[2]/div[3]/div').click()
            time.sleep(5)
    driver.close()
    driver.quit()
    df_kf = pandas.read_sql(sql=text('SELECT * FROM m_system.keep_place'), con=engine.connect())
    df_kf_temp = df_kf[(df_kf['keep_name'] == "送り状_temp_linux")]
    # 移動元のフォルダ
    src_folder = ""
    for r in df_kf_temp.itertuples():
        src_folder = r.keep_address
        break
    # 移動先のフォルダ
    df_kf_mi = df_kf[(df_kf['keep_name'] == "送り状_フォースワン_linux")]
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
    print("フォースワン完了")
    time.sleep(15)
    # 三刀屋金属
    driver = webdriver.Chrome(service=ChromeService(executable_path=path), options=options)
    driver.get("https://mail.google.com/mail/")
    try:
        WebDriverWait(driver, 15).until(EC.presence_of_all_elements_located)
        driver.implicitly_wait(5)
    except TimeoutException as te:
        exit()
    driver.implicitly_wait(5)
    driver.find_elements(By.ID, 'identifierId')[0].send_keys(uid)
    driver.find_elements(By.XPATH, '//*[@id="identifierNext"]/div/button')[0].click()
    driver.implicitly_wait(5)
    time.sleep(5)
    driver.find_elements(By.XPATH, '//*[@id="password"]/div[1]/div/div[1]/input')[0].send_keys(pw)
    driver.implicitly_wait(5)
    driver.find_elements(By.XPATH, '//*[@id="passwordNext"]/div/button')[0].click()
    time.sleep(5)
    #  三刀屋送り状保存
    driver.find_element(By.XPATH, '/html/body/div[8]/div[3]/div/div[1]/div/div[2]/div[2]/header/div[2]/div[2]/div[2]/form/div/table/tbody/tr/td/table/tbody/tr/td/div/input[1]').clear()
    driver.find_element(By.XPATH, '/html/body/div[8]/div[3]/div/div[1]/div/div[2]/div[2]/header/div[2]/div[2]/div[2]/form/div/table/tbody/tr/td/table/tbody/tr/td/div/input[1]').send_keys("label:okurizyou_mitoya")
    driver.find_element(By.XPATH, '/html/body/div[8]/div[3]/div/div[1]/div/div[2]/div[2]/header/div[2]/div[2]/div[2]/form/button[4]').click()
    time.sleep(5)
    n_1 = 0
    n_2 = 0
    n_5 = 0
    ok = 0
    for i_1 in range(5):
        for i_2 in range(5):
            try:
                driver.implicitly_wait(0.5)
                driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_1}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_2}]/div[4]/div[1]/div/table/tbody/tr')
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
                driver.find_elements(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_1}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_2}]/div[4]/div[1]/div/table/tbody/tr')[0].click()
                time.sleep(5)
            except Exception as ex:
                break
            if ok == 0:
                for i_1 in range(5):
                    for i_2 in range(5):
                        try:
                            driver.implicitly_wait(0.5)
                            driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_3}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_4}]/div/div[2]/div[2]/div/div[3]/div/div/div/div/div/div[1]/div[2]/div[3]/div[4]/div[4]/span')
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
            file = driver.find_elements(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_3}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_4}]/div/div[2]/div[2]/div/div[3]/div/div/div/div/div/div[1]/div[2]/div[3]/div[4]/div[4]/span')
            if len(file) == 0:
                pass
            elif len(file) >= 2:
                for i, r in enumerate(file):
                    link = driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_3}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_4}]/div/div[2]/div[2]/div/div[3]/div/div/div/div/div/div[1]/div[2]/div[3]/div[4]/div[4]/span[{1 + i}]/a')
                    url = link.get_attribute("href")
                    driver.implicitly_wait(5)
                    driver.get(url)
                    driver.implicitly_wait(5)
                    time.sleep(5)
            else:
                link = driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_3}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_4}]/div/div[2]/div[2]/div/div[3]/div/div/div/div/div/div[1]/div[2]/div[3]/div[4]/div[4]/span/a')
                url = link.get_attribute("href")
                driver.implicitly_wait(5)
                driver.get(url)
                driver.implicitly_wait(5)
                time.sleep(5)
            driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_1}]/div/div/div/div[1]/div[3]/div[1]/div/div[1]/div/div').click()
            time.sleep(5)
            driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_1}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_2}]/div[4]/div[1]/div/table/tbody/tr[1]/td[2]/div').click()
            time.sleep(5)
            driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_1}]/div/div/div/div[1]/div[2]/div[2]/div[1]/div/div/div[2]/div[3]/div').click()
            time.sleep(5)
    driver.close()
    driver.quit()
    df_kf = pandas.read_sql(sql=text('SELECT * FROM m_system.keep_place'), con=engine.connect())
    df_kf_temp = df_kf[(df_kf['keep_name'] == "送り状_temp_linux")]
    # 移動元のフォルダ
    src_folder = ""
    for r in df_kf_temp.itertuples():
        src_folder = r.keep_address
        break
    # 移動先のフォルダ
    df_kf_mi = df_kf[(df_kf['keep_name'] == "送り状_三刀屋_linux")]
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
    print("三刀屋金属完了")
    time.sleep(15)
    # オンド保存
    driver = webdriver.Chrome(service=ChromeService(executable_path=path), options=options)
    driver.get("https://mail.google.com/mail/")
    try:
        WebDriverWait(driver, 15).until(EC.presence_of_all_elements_located)
        driver.implicitly_wait(5)
    except TimeoutException as te:
        exit()
    driver.implicitly_wait(5)
    driver.find_elements(By.ID, 'identifierId')[0].send_keys(uid)
    driver.find_elements(By.XPATH, '//*[@id="identifierNext"]/div/button')[0].click()
    driver.implicitly_wait(5)
    time.sleep(5)
    driver.find_elements(By.XPATH, '//*[@id="password"]/div[1]/div/div[1]/input')[0].send_keys(pw)
    driver.implicitly_wait(5)
    driver.find_elements(By.XPATH, '//*[@id="passwordNext"]/div/button')[0].click()
    time.sleep(5)
    #  オンド送り状保存
    driver.find_element(By.XPATH, '/html/body/div[8]/div[3]/div/div[1]/div/div[2]/div[2]/header/div[2]/div[2]/div[2]/form/div/table/tbody/tr/td/table/tbody/tr/td/div/input[1]').clear()
    driver.find_element(By.XPATH, '/html/body/div[8]/div[3]/div/div[1]/div/div[2]/div[2]/header/div[2]/div[2]/div[2]/form/div/table/tbody/tr/td/table/tbody/tr/td/div/input[1]').send_keys("label:okurizyou_ondo")
    driver.find_element(By.XPATH, '/html/body/div[8]/div[3]/div/div[1]/div/div[2]/div[2]/header/div[2]/div[2]/div[2]/form/button[4]').click()
    time.sleep(5)
    n_1 = 0
    n_2 = 0
    n_5 = 0
    ok = 0
    for i_1 in range(5):
        for i_2 in range(5):
            try:
                driver.implicitly_wait(0.5)
                driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_1}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_2}]/div[4]/div[1]/div/table/tbody/tr')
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
                driver.find_elements(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_1}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_2}]/div[4]/div[1]/div/table/tbody/tr')[0].click()
                time.sleep(5)
            except Exception as ex:
                break
            if ok == 0:
                for i_1 in range(5):
                    for i_2 in range(5):
                        try:
                            driver.implicitly_wait(0.5)
                            driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_3}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_4}]/div/div[2]/div[2]/div/div[3]/div/div/div/div/div/div[1]/div[2]/div[3]/div[4]/div[4]/span')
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
            file = driver.find_elements(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_3}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_4}]/div/div[2]/div[2]/div/div[3]/div/div/div/div/div/div[1]/div[2]/div[3]/div[4]/div[4]/span')
            if len(file) == 0:
                pass
            elif len(file) >= 2:
                for i, r in enumerate(file):
                    link = driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_3}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_4}]/div/div[2]/div[2]/div/div[3]/div/div/div/div/div/div[1]/div[2]/div[3]/div[4]/div[4]/span[{1 + i}]/a')
                    url = link.get_attribute("href")
                    driver.implicitly_wait(5)
                    driver.get(url)
                    driver.implicitly_wait(5)
                    time.sleep(5)
            else:
                link = driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_3}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_4}]/div/div[2]/div[2]/div/div[3]/div/div/div/div/div/div[1]/div[2]/div[3]/div[4]/div[4]/span/a')
                url = link.get_attribute("href")
                driver.implicitly_wait(5)
                driver.get(url)
                driver.implicitly_wait(5)
                time.sleep(5)
            driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_1}]/div/div/div/div[1]/div[3]/div[1]/div/div[1]/div/div').click()
            time.sleep(5)
            driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_1}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_2}]/div[4]/div[1]/div/table/tbody/tr[1]/td[2]/div').click()
            time.sleep(5)
            driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_1}]/div/div/div/div[1]/div[2]/div[2]/div[1]/div/div/div[2]/div[3]/div').click()
            time.sleep(5)
    driver.close()
    driver.quit()
    df_kf = pandas.read_sql(sql=text('SELECT * FROM m_system.keep_place'), con=engine.connect())
    df_kf_temp = df_kf[(df_kf['keep_name'] == "送り状_temp_linux")]
    # 移動元のフォルダ
    src_folder = ""
    for r in df_kf_temp.itertuples():
        src_folder = r.keep_address
        break
    # 移動先のフォルダ
    df_kf_mi = df_kf[(df_kf['keep_name'] == "送り状_オンド_linux")]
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
    print("オンド完了")
    time.sleep(15)
    # 玉屋保存
    driver = webdriver.Chrome(service=ChromeService(executable_path=path), options=options)
    driver.get("https://mail.google.com/mail/")
    try:
        WebDriverWait(driver, 15).until(EC.presence_of_all_elements_located)
        driver.implicitly_wait(5)
    except TimeoutException as te:
        exit()
    driver.implicitly_wait(5)
    driver.find_elements(By.ID, 'identifierId')[0].send_keys(uid)
    driver.find_elements(By.XPATH, '//*[@id="identifierNext"]/div/button')[0].click()
    driver.implicitly_wait(5)
    time.sleep(5)
    driver.find_elements(By.XPATH, '//*[@id="password"]/div[1]/div/div[1]/input')[0].send_keys(pw)
    driver.implicitly_wait(5)
    driver.find_elements(By.XPATH, '//*[@id="passwordNext"]/div/button')[0].click()
    time.sleep(5)
    #  玉屋送り状保存
    driver.find_element(By.XPATH, '/html/body/div[8]/div[3]/div/div[1]/div/div[2]/div[2]/header/div[2]/div[2]/div[2]/form/div/table/tbody/tr/td/table/tbody/tr/td/div/input[1]').clear()
    driver.find_element(By.XPATH, '/html/body/div[8]/div[3]/div/div[1]/div/div[2]/div[2]/header/div[2]/div[2]/div[2]/form/div/table/tbody/tr/td/table/tbody/tr/td/div/input[1]').send_keys("label:okurizyou_tamaya")
    driver.find_element(By.XPATH, '/html/body/div[8]/div[3]/div/div[1]/div/div[2]/div[2]/header/div[2]/div[2]/div[2]/form/button[4]').click()
    time.sleep(5)
    n_1 = 0
    n_2 = 0
    n_5 = 0
    ok = 0
    for i_1 in range(5):
        for i_2 in range(5):
            try:
                driver.implicitly_wait(0.5)
                driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_1}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_2}]/div[4]/div[1]/div/table/tbody/tr')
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
                driver.find_elements(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_1}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_2}]/div[4]/div[1]/div/table/tbody/tr')[0].click()
                time.sleep(5)
            except Exception as ex:
                break
            if ok == 0:
                for i_1 in range(5):
                    for i_2 in range(5):
                        try:
                            driver.implicitly_wait(0.5)
                            driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_3}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_4}]/div/div[2]/div[2]/div/div[3]/div/div/div/div/div/div[1]/div[2]/div[3]/div[4]/div[4]/span')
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
            file = driver.find_elements(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_3}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_4}]/div/div[2]/div[2]/div/div[3]/div/div/div/div/div/div[1]/div[2]/div[3]/div[4]/div[4]/span')
            if len(file) == 0:
                pass
            elif len(file) >= 2:
                for i, r in enumerate(file):
                    link = driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_3}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_4}]/div/div[2]/div[2]/div/div[3]/div/div/div/div/div/div[1]/div[2]/div[3]/div[4]/div[4]/span[{1 + i}]/a')
                    url = link.get_attribute("href")
                    driver.implicitly_wait(5)
                    driver.get(url)
                    driver.implicitly_wait(5)
                    time.sleep(5)
            else:
                link = driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_3}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_4}]/div/div[2]/div[2]/div/div[3]/div/div/div/div/div/div[1]/div[2]/div[3]/div[4]/div[4]/span/a')
                url = link.get_attribute("href")
                driver.implicitly_wait(5)
                driver.get(url)
                driver.implicitly_wait(5)
                time.sleep(5)
            driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_1}]/div/div/div/div[1]/div[3]/div[1]/div/div[1]/div/div').click()
            time.sleep(5)
            driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_1}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_2}]/div[4]/div[1]/div/table/tbody/tr[1]/td[2]/div').click()
            time.sleep(5)
            driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_1}]/div/div/div/div[1]/div[2]/div[2]/div[1]/div/div/div[2]/div[3]/div').click()
            time.sleep(5)
    driver.close()
    driver.quit()
    df_kf = pandas.read_sql(sql=text('SELECT * FROM m_system.keep_place'), con=engine.connect())
    df_kf_temp = df_kf[(df_kf['keep_name'] == "送り状_temp_linux")]
    # 移動元のフォルダ
    src_folder = ""
    for r in df_kf_temp.itertuples():
        src_folder = r.keep_address
        break
    # 移動先のフォルダ
    df_kf_mi = df_kf[(df_kf['keep_name'] == "送り状_玉屋_linux")]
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
        # 拡張子がTIFのファイルのみ処理
        if os.path.splitext(filename)[1] == ".tif":
            # 移動先のファイル名を作成
            dst_filename = str(datetime.date.today()) + "_{0:03}.tif".format(start_number + i)
            # ファイルの移動
            shutil.move(os.path.join(src_folder, filename), os.path.join(dst_folder, dst_filename))
    print("玉屋金属完了")
    time.sleep(15)
    # 豊通保存
    driver = webdriver.Chrome(service=ChromeService(executable_path=path), options=options)
    driver.get("https://mail.google.com/mail/")
    try:
        WebDriverWait(driver, 15).until(EC.presence_of_all_elements_located)
        driver.implicitly_wait(5)
    except TimeoutException as te:
        exit()
    driver.implicitly_wait(5)
    driver.find_elements(By.ID, 'identifierId')[0].send_keys(uid)
    driver.find_elements(By.XPATH, '//*[@id="identifierNext"]/div/button')[0].click()
    driver.implicitly_wait(5)
    time.sleep(5)
    driver.find_elements(By.XPATH, '//*[@id="password"]/div[1]/div/div[1]/input')[0].send_keys(pw)
    driver.implicitly_wait(5)
    driver.find_elements(By.XPATH, '//*[@id="passwordNext"]/div/button')[0].click()
    time.sleep(5)
    #  豊通送り状保存
    driver.find_element(By.XPATH, '/html/body/div[8]/div[3]/div/div[1]/div/div[2]/div[2]/header/div[2]/div[2]/div[2]/form/div/table/tbody/tr/td/table/tbody/tr/td/div/input[1]').clear()
    driver.find_element(By.XPATH, '/html/body/div[8]/div[3]/div/div[1]/div/div[2]/div[2]/header/div[2]/div[2]/div[2]/form/div/table/tbody/tr/td/table/tbody/tr/td/div/input[1]').send_keys("label:okurizou_toyotumaterial")
    driver.find_element(By.XPATH, '/html/body/div[8]/div[3]/div/div[1]/div/div[2]/div[2]/header/div[2]/div[2]/div[2]/form/button[4]').click()
    time.sleep(5)
    n_1 = 0
    n_2 = 0
    n_5 = 0
    ok = 0
    for i_1 in range(5):
        for i_2 in range(5):
            try:
                driver.implicitly_wait(0.5)
                driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_1}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_2}]/div[4]/div[1]/div/table/tbody/tr')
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
                driver.find_elements(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_1}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_2}]/div[4]/div[1]/div/table/tbody/tr')[0].click()
                time.sleep(5)
            except Exception as ex:
                break
            if ok == 0:
                for i_1 in range(5):
                    for i_2 in range(5):
                        try:
                            driver.implicitly_wait(0.5)
                            driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_3}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_4}]/div/div[2]/div[2]/div/div[3]/div/div/div/div/div/div[1]/div[2]/div[3]/div[4]/div[4]/span')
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
            file = driver.find_elements(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_3}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_4}]/div/div[2]/div[2]/div/div[3]/div/div/div/div/div/div[1]/div[2]/div[3]/div[4]/div[4]/span')
            if len(file) == 0:
                pass
            elif len(file) >= 2:
                for i, r in enumerate(file):
                    link = driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_3}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_4}]/div/div[2]/div[2]/div/div[3]/div/div/div/div/div/div[1]/div[2]/div[3]/div[4]/div[4]/span[{1 + i}]/a')
                    url = link.get_attribute("href")
                    driver.implicitly_wait(5)
                    driver.get(url)
                    driver.implicitly_wait(5)
                    time.sleep(5)
            else:
                link = driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_3}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_4}]/div/div[2]/div[2]/div/div[3]/div/div/div/div/div/div[1]/div[2]/div[3]/div[4]/div[4]/span/a')
                url = link.get_attribute("href")
                driver.implicitly_wait(5)
                driver.get(url)
                driver.implicitly_wait(5)
                time.sleep(5)
            driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_1}]/div/div/div/div[1]/div[3]/div[1]/div/div[1]/div/div').click()
            time.sleep(5)
            driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_1}]/div/div/div/div[2]/div/div[1]/div/div[{1 + n_2}]/div[4]/div[1]/div/table/tbody/tr[1]/td[2]/div').click()
            time.sleep(5)
            driver.find_element(By.XPATH, f'/html/body/div[8]/div[3]/div/div[2]/div[{1 + n_1}]/div/div/div/div[1]/div[2]/div[2]/div[1]/div/div/div[2]/div[3]/div').click()
            time.sleep(5)
    driver.close()
    driver.quit()
    df_kf = pandas.read_sql(sql=text('SELECT * FROM m_system.keep_place'), con=engine.connect())
    df_kf_temp = df_kf[(df_kf['keep_name'] == "送り状_temp_linux")]
    # 移動元のフォルダ
    src_folder = ""
    for r in df_kf_temp.itertuples():
        src_folder = r.keep_address
        break
    # 移動先のフォルダ
    df_kf_mi = df_kf[(df_kf['keep_name'] == "送り状_豊通マテリアル_linux")]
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
    print("豊通マテリアル完了")
    time.sleep(15)
    #############################################################################################################
    # メール送信
    # 送信先取得
    to_l = []
    cc_l = []
    bcc_l = []
    df = pandas.read_sql(sql=text('SELECT * FROM m_code.address_list'), con=engine.connect())
    df_ans = df[(df['mail_send_okurizyou_keep'] == "to")]
    for r in df_ans.itertuples():
        to_l.append(str(r.mail_address))
    df_ans = df[(df['mail_send_okurizyou_keep'] == "cc")]
    for r in df_ans.itertuples():
        cc_l.append(str(r.mail_address))
    df_ans = df[(df['mail_send_okurizyou_keep'] == "bcc")]
    for r in df_ans.itertuples():
        bcc_l.append(str(r.mail_address))
    # 使用先メール本文
    to_use = 10
    # 添付ファイル
    send_l = []
    # 追加本文
    plus = "処理時刻:" + str(datetime.datetime.now())
    from program import p_mail_send_proc
    p_mail_send_proc.open(to_l, cc_l, bcc_l, to_use, send_l, plus)
    display.stop()
except Exception as ex:
    PGDB = psycopg2.connect(Parameter)
    Cur = PGDB.cursor()
    col_l = ["host_name", "ip_address", "time", "content", "script"]
    table_name = "m_system.log_error"
    sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
    t_l = [os.getlogin(), socket.gethostbyname(socket.gethostname()), datetime.datetime.now(), str(ex),
           str(__file__)]
    Cur.execute(sql, t_l)
    PGDB.commit()
    Cur.close()
    PGDB.close()
    driver.close()
    driver.quit()
    display.stop()
