import os
import io
import csv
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
import pandas
import pandas as pd
import numpy
from sqlalchemy import create_engine, text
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
import pywinauto
from pywinauto import Desktop
import pywinauto.mouse as mouse
import pywinauto.keyboard as keyboard
from pywinauto import Application

from program import p_db_conn, p_mail_send_proc


def open():
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y, engine_kp01_a = p_db_conn.open()

    options = webdriver.EdgeOptions()
    save_dir = os.getcwd() + r'\program\temp'
    prefs = {
            'download.default_directory': save_dir,  # ダウンロード先のフォルダ
            'download.prompt_for_download': False,   # ダウンロード前に保存先を聞かれるのを防ぐ
            'plugins.always_open_pdf_externally': True  # PDFファイルは常に外部プログラムで開く
    }
    options.add_experimental_option('prefs', prefs)
    path = os.getcwd() + r'\program\driver\msedgedriver.exe'
    driver = webdriver.Edge(service=EdgeService(executable_path=path), options=options)
    df_code = pandas.read_sql(sql=text('SELECT * FROM m_login.returnable_box_code'), con=engine.connect())
    df_ans = df_code[(df_code['process_code'] == 2)]  # 変更によりログイン先変更
    uid = ""
    pw = ""
    for r in df_ans.itertuples():
        uid = str(r.uid)
        pw = str(r.pw)
        break
    driver.get("https://www1.e-kayoibako.com/commons/beforeLoginCheck.jsp")
    try:
        WebDriverWait(driver, 15).until(EC.presence_of_all_elements_located)
        driver.implicitly_wait(5)
    except TimeoutException as te:
        messagebox.showinfo("エラー", "Webページの応答がありません。\n時間をおいてやり直してください。")
        return
    time.sleep(3)
    handle_array = driver.window_handles
    driver.switch_to.window(handle_array[-1])
    driver.find_element(By.XPATH, '//*[@id="LoginUserForm"]/table[1]/tbody/tr[2]/td[3]/div/input').click()
    driver.find_element(By.XPATH, '//*[@id="LoginUserForm"]/table[1]/tbody/tr[2]/td[3]/div/input').clear()
    driver.find_element(By.XPATH, '//*[@id="LoginUserForm"]/table[1]/tbody/tr[2]/td[3]/div/input').send_keys(uid)
    driver.find_element(By.XPATH, '//*[@id="LoginUserForm"]/table[1]/tbody/tr[3]/td[3]/div/input').click()
    driver.find_element(By.XPATH, '//*[@id="LoginUserForm"]/table[1]/tbody/tr[3]/td[3]/div/input').clear()
    driver.find_element(By.XPATH, '//*[@id="LoginUserForm"]/table[1]/tbody/tr[3]/td[3]/div/input').send_keys(pw)
    driver.find_element(By.XPATH, '//*[@id="LoginUserForm"]/table[2]/tbody/tr/td[1]/input').click()
    handle_array = driver.window_handles
    driver.switch_to.window(handle_array[-1])
    try:
        iframe = driver.find_element(By.XPATH, '//*[@id="result"]')
    except Exception as ex:
        messagebox.showinfo("エラー", "通い箱にアクセス出来ません。\n時間をおいて実行してみてください。\n（" + str(ex) + "）")
        driver.close()
        driver.quit()
        return
    iframe_1 = driver.find_element(By.XPATH, '//*[@id="select"]')
    iframe_2 = driver.find_element(By.XPATH, '//*[@id="result"]')
    driver.switch_to.frame(iframe_1)
    time.sleep(5)
    driver.find_element(By.XPATH, '/html/body/table/tbody/tr[4]/td/a').click()
    handle_array = driver.window_handles
    driver.switch_to.window(handle_array[-1])
    driver.switch_to.frame(iframe_2)
    driver.find_element(By.XPATH, '/html/body/div[3]/table/tbody/tr[12]/td[1]/a').click()
    time.sleep(5)
    driver.find_element(By.ID, 'csvOutButton').click()
    time.sleep(30)
    driver.find_element(By.XPATH, '//*[@id="logoutLink"]').click()
    time.sleep(3)
    popup = driver.switch_to.alert
    time.sleep(3)
    popup.accept()
    time.sleep(3)
    driver.close()
    driver.quit()
    latest_file = None
    latest_mtime = None
    for filename in os.listdir(save_dir):
        file_path = os.path.join(save_dir, filename)
        if os.path.isfile(file_path):
            mtime = os.path.getmtime(file_path)
            if latest_mtime is None or mtime > latest_mtime:
                latest_mtime = mtime
                latest_file = filename
    df = (pandas.read_csv(save_dir + "\\" + latest_file, encoding="cp932", header=0, index_col=False, dtype='object')
          .fillna(""))
    for filename in os.listdir(save_dir):
        if filename.endswith('.csv'):
            file_path = os.path.join(save_dir, filename)
            os.remove(file_path)
    df.drop(columns=['No', 'MC･部品M', '工変NO', '決定実施期', '材料加工区', '残活バックアップ材料CD', '製品単価', '部品加工区',
                     '設変No', '希望実施期', '登録担当者', 'SCM登録日', '変更担当者', 'SCM変更日'], inplace=True)
    col_l = ["parts_no", "history_no", "parts_name", "material_code", "thickness", "width", "length", "pieces", "weight",
             "material", "thickness_ms", "width_ms", "length_ms", "pieces_ms", "width_mm", "length_mm", "pieces_mm",
             "parts_type", "shape_classification", "parts_classification", "product_type", "special_tolerance",
             "change_classification", "processing_molding", "processing_component", "processing_surface",
             "processing_size", "processing_made", "remarks_delivery", "remarks_facility_max", "remarks_hope_weight",
             "remarks_outer_max", "remarks_outer_min", "remarks_inner_max", "remarks"]
    df.columns = col_l
    df = df.dropna(how='all')
    df['processing_4'] = ""
    df['processing_5'] = ""
    df['processing_6'] = ""
    df['processing_9'] = ""
    df['processing_10'] = ""
    df['processing_11'] = ""
    df['processing_12'] = ""
    df['processing_14'] = ""
    df['processing_15'] = ""
    df['processing_16'] = ""
    df['processing_17'] = ""
    df['processing_18'] = ""
    df['processing_20'] = ""
    df['col_1'] = df['processing_molding'].str[0]
    #df['col_11'] = "成形性情報"
    #df['col_12'] = "主たる成型方法"
    df['col_2'] = df['processing_molding'].str[1]
    #df['col_21'] = "成形性情報"
    #df['col_22'] = "加工度合"
    df['col_3'] = df['processing_molding'].str[2]
    #df['col_31'] = "成形性情報"
    #df['col_32'] = "予想不良現象"
    df['col_4'] = df['processing_component'].str[0]
    #df['col_41'] = "成分情報"
    #df['col_42'] = "後処理区分"
    df['col_5'] = df['processing_surface'].str[0]
    #df['col_51'] = "表面情報"
    #df['col_52'] = "使用部位"
    df['col_6'] = df['processing_surface'].str[1]
    #df['col_61'] = "表面情報"
    #df['col_62'] = "表面祖度"
    df['col_7'] = df['processing_surface'].str[2]
    #df['col_71'] = "表面情報"
    #df['col_72'] = "保証面"
    df['col_8'] = df['processing_size'].str[0]
    #df['col_81'] = "寸法情報"
    #df['col_82'] = "板厚公差"
    df['col_9'] = df['processing_size'].str[1]
    #df['col_91'] = "寸法情報"
    #df['col_92'] = "板幅公差"
    df['col_10'] = df['processing_size'].str[2]
    #df['col_101'] = "寸法情報"
    #df['col_102'] = "板長さ公差"
    df['col_11'] = df['processing_size'].str[3]
    #df['col_111'] = "寸法情報"
    #df['col_112'] = "平坦度"
    df['col_12'] = df['processing_size'].str[4]
    #df['col_121'] = "寸法情報"
    #df['col_122'] = "コイル単重＝設備重量"
    df['col_13'] = df['processing_made'].str[0]
    #df['col_131'] = "材製情報"
    #df['col_132'] = "材製方法"
    df = df.fillna("")
    df_mst = pandas.read_sql(sql=text('SELECT * FROM m_code.processing_conditions_code'), con=engine.connect())
    for r in df_mst.itertuples():
        df.loc[(df['col_1'] == r.code) & ("成形性情報" == r.major_items) & ("主たる成型方法" == r.item), 'processing_4'] = r.content
        df.loc[(df['col_2'] == r.code) & ("成形性情報" == r.major_items) & ("加工度合" == r.item), 'processing_5'] = r.content
        df.loc[(df['col_3'] == r.code) & ("成形性情報" == r.major_items) & ("予想不良現象" == r.item), 'processing_6'] = r.content
        df.loc[(df['col_4'] == r.code) & ("成分情報" == r.major_items) & ("後処理区分" == r.item), 'processing_9'] = r.content
        df.loc[(df['col_5'] == r.code) & ("表面情報" == r.major_items) & ("使用部位" == r.item), 'processing_10'] = r.content
        df.loc[(df['col_6'] == r.code) & ("表面情報" == r.major_items) & ("表面祖度" == r.item), 'processing_11'] = r.content
        df.loc[(df['col_7'] == r.code) & ("表面情報" == r.major_items) & ("保証面" == r.item), 'processing_12'] = r.content
        df.loc[(df['col_8'] == r.code) & ("寸法情報" == r.major_items) & ("板厚公差" == r.item), 'processing_14'] = r.content
        df.loc[(df['col_9'] == r.code) & ("寸法情報" == r.major_items) & ("板幅公差" == r.item), 'processing_15'] = r.content
        df.loc[(df['col_10'] == r.code) & ("寸法情報" == r.major_items) & ("板長さ公差" == r.item), 'processing_16'] = r.content
        df.loc[(df['col_11'] == r.code) & ("寸法情報" == r.major_items) & ("平坦度" == r.item), 'processing_17'] = r.content
        df.loc[(df['col_12'] == r.code) & ("寸法情報" == r.major_items) & ("コイル単重＝設備重量" == r.item), 'processing_18'] = r.content
        df.loc[(df['col_13'] == r.code) & ("材整情報" == r.major_items) & ("材整方法" == r.item), 'processing_20'] = r.content
    df.drop(columns=['col_1', 'col_2', 'col_3', 'col_4', 'col_5', 'col_6', 'col_7', 'col_8', 'col_9', 'col_10',
                     'col_11', 'col_12', 'col_13'], inplace=True)
    col_l = ["parts_no", "history_no", "parts_name", "material_code", "thickness", "width", "length", "pieces", "weight",
             "material", "thickness_ms", "width_ms", "length_ms", "pieces_ms", "width_mm", "length_mm", "pieces_mm",
             "parts_type", "shape_classification", "parts_classification", "product_type", "special_tolerance",
             "change_classification", "processing_molding", "processing_component", "processing_surface",
             "processing_size", "processing_made", "remarks_delivery", "remarks_facility_max", "remarks_hope_weight",
             "remarks_outer_max", "remarks_outer_min", "remarks_inner_max", "remarks", "processing_4", "processing_5",
             "processing_6", "processing_9", "processing_10", "processing_11", "processing_12", "processing_14",
             "processing_15", "processing_16", "processing_17", "processing_18", "processing_20"]
    pgdb = psycopg2.connect(parameter)
    cur = pgdb.cursor()
    table_name = "m_basic_unit.material_basic_kayoi"
    cur.execute(f"delete from {table_name};")
    pgdb.commit()
    sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
    for i, r in enumerate(df.itertuples()):
        ans_l = []
        for c in col_l:
            if c == "pieces" or c == "weight" or c == "pieces_ms" or c == "pieces_mm" or c == "thickness" or c == "thickness_ms":
                if getattr(r, c) != "":
                    ans_l.append(float(getattr(r, c)))
                else:
                    ans_l.append(None)
            elif c == "width" or c == "length" or c == "width_ms" or c == "length_ms" or c == "width_mm" or c == "length_mm":
                if getattr(r, c) != "":
                    ans_l.append(int(float(getattr(r, c))))
                else:
                    ans_l.append(None)
            else:
                ans_l.append(getattr(r, c))
        cur.execute(sql, ans_l)
    pgdb.commit()
    cur.close()
    pgdb.close()
    messagebox.showinfo("完了", "処理完了")
