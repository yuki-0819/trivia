import os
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
import psycopg2 as pg
from sqlalchemy import create_engine, text
from sqlalchemy.orm.session import sessionmaker
import pandas
import pandas as pd
import numpy
import openpyxl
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
import requests
from webdriver_manager.chrome import ChromeDriverManager
from webdriver_manager.microsoft import EdgeChromiumDriverManager
import pyvirtualdisplay

from program_flag import p_db_conn


def open(login, method, df_odr):
    (parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y,
     engine_kp01_a) = p_db_conn.open()
    try:
        t_name = 'm_login.returnable_box_code'
        df = pd.read_sql(sql=text(f'SELECT * FROM {t_name}'), con=engine.connect())
        df = df[(df['process_code'] == int(login))]
        uid = ""
        pw = ""
        for r in df.itertuples():
            uid = str(r.uid)
            pw = str(r.pw)
            break
        # edgeドライバー
        param = pandas.read_sql(sql=text('SELECT * FROM m_system.keep_place'), con=engine.connect())
        param = param[(param['keep_name'] == "Homeフォルダ_linux")]
        home = ""
        for r in param.itertuples():
            home = r.keep_address
            break
        path = home + r'/auto_program/file/program_flag/driver/msedgedriver'
        #  仮想ディスプレイ起動
        display = pyvirtualdisplay.Display(visible=0, size=(1024, 768))
        display.start()
        options = webdriver.EdgeOptions()
        options.add_argument("--disable-dev-shm-usage")
        user_agent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/123.0.0.0 Safari/537.36 Edg/123.0.0.0"
        options.add_argument(f'--user-agent={user_agent}')
        options.use_chromium = True
        options.binary_location = '/usr/bin/microsoft-edge'
        driver = webdriver.Edge(service=EdgeService(executable_path=path), options=options)
        driver.get("https://www1.e-kayoibako.com/commons/beforeLoginCheck.jsp")
        try:
            WebDriverWait(driver, 15).until(EC.presence_of_all_elements_located)
        except TimeoutException as te:
            from program_flag import p_error_proc
            p_error_proc.open(te)
            driver.close()
            driver.quit()
            display.stop()
            ans = "NG"
            return ans
        driver.implicitly_wait(10)
        time.sleep(5)
        handle_array = driver.window_handles
        driver.switch_to.window(handle_array[-1])
        driver.find_element(By.XPATH, '//*[@id="LoginUserForm"]/table[1]/tbody/tr[2]/td[3]/div/input').click()
        driver.find_element(By.XPATH, '//*[@id="LoginUserForm"]/table[1]/tbody/tr[2]/td[3]/div/input').clear()
        driver.find_element(By.XPATH, '//*[@id="LoginUserForm"]/table[1]/tbody/tr[2]/td[3]/div/input').send_keys(uid)
        driver.find_element(By.XPATH, '//*[@id="LoginUserForm"]/table[1]/tbody/tr[3]/td[3]/div/input').click()
        driver.find_element(By.XPATH, '//*[@id="LoginUserForm"]/table[1]/tbody/tr[3]/td[3]/div/input').clear()
        driver.find_element(By.XPATH, '//*[@id="LoginUserForm"]/table[1]/tbody/tr[3]/td[3]/div/input').send_keys(pw)
        driver.find_element(By.XPATH, '//*[@id="LoginUserForm"]/table[2]/tbody/tr/td[1]/input').click()
        time.sleep(5)
        handle_array = driver.window_handles
        driver.switch_to.window(handle_array[-1])
        try:
            iframe = driver.find_element(By.XPATH, '//*[@id="result"]')
        except Exception as ex:
            from program_flag import p_error_proc
            p_error_proc.open(ex)
            driver.close()
            driver.quit()
            display.stop()
            ans = "NG"
            return ans
        driver.switch_to.frame(iframe)
        driver.find_element(By.XPATH, '//*[@id="tableBody"]/table/tbody/tr[4]/td[1]/a').click()
        time.sleep(5)
        handle_array = driver.window_handles
        driver.switch_to.window(handle_array[-1])
        if method == "add":
            driver.find_element(By.XPATH, '//*[@id="btnRegister"]').click()
        else:
            driver.find_element(By.XPATH, '//*[@id="btnTryRegister"]').click()
        time.sleep(5)
        count = int(df_odr.shape[0]) - 1
        for i, r in enumerate(df_odr.itertuples()):
            handle_array = driver.window_handles
            driver.switch_to.window(handle_array[-1])
            if method == "add":
                # 材料コード
                driver.find_element(By.ID, 'zzStuCd').click()
                driver.find_element(By.ID, 'zzStuCd').clear()
                driver.find_element(By.ID, 'zzStuCd').send_keys(str(r.material_code))
            else:
                # 加工方法
                df_mc = pd.read_sql(sql=text('SELECT * FROM m_code.material_classification'), con=engine.connect())
                df_mc_a = df_mc[(df_mc['klx_classification_name'] == str(r.material_type))]
                ans = ""
                for row in df_mc_a.itertuples():
                    ans = row.ms_classification_name
                    break
                select = Select(driver.find_element(By.XPATH, '//*[@id="brui1Cd"]'))
                select.select_by_visible_text(str(ans))
                # 板厚
                driver.find_element(By.XPATH, '//*[@id="dai1Sz"]').click()
                driver.find_element(By.XPATH, '//*[@id="dai1Sz"]').clear()
                driver.find_element(By.XPATH, '//*[@id="dai1Sz"]').send_keys(r.thickness)
                # 幅
                driver.find_element(By.XPATH, '//*[@id="dai2Sz"]').click()
                driver.find_element(By.XPATH, '//*[@id="dai2Sz"]').clear()
                driver.find_element(By.XPATH, '//*[@id="dai2Sz"]').send_keys(r.width)
                # 長さ
                driver.find_element(By.XPATH, '//*[@id="dai3Sz"]').click()
                driver.find_element(By.XPATH, '//*[@id="dai3Sz"]').clear()
                driver.find_element(By.XPATH, '//*[@id="dai3Sz"]').send_keys(r.length)
                # 材質
                driver.find_element(By.XPATH, '//*[@id="kikakuMkj"]').click()
                driver.find_element(By.XPATH, '//*[@id="kikakuMkj"]').clear()
                driver.find_element(By.XPATH, '//*[@id="kikakuMkj"]').send_keys(r.standard)
                # 支払い
                select = Select(driver.find_element(By.XPATH, '//*[@id="tmsCd"]'))
                select.select_by_visible_text("キ－本社")
            # 納期
            driver.find_element(By.ID, 'strNkiYmd').click()
            driver.find_element(By.ID, 'strNkiYmd').clear()
            driver.find_element(By.ID, 'strNkiYmd').send_keys(str(r.deadline.strftime('%Y%m%d')))
            # 部品番号
            row = r.parts_no.replace('/54', '')
            row = row.replace('/71', '')
            row = row.replace('5354', '53')
            row = row.replace('7071', '70')
            row = row.replace('-', '')
            row = row.replace('ー', '')
            row = row.replace('－', '')
            row = row.replace('‐', '')
            row = row.replace('―', '')
            #row = row[0:9]
            driver.find_element(By.ID, 'hyoubbNo').click()
            driver.find_element(By.ID, 'hyoubbNo').clear()
            driver.find_element(By.ID, 'hyoubbNo').send_keys(row)
            # 納入先
            driver.find_element(By.ID, 'nnsakiSubCd').click()
            driver.find_element(By.ID, 'nnsakiSubCd').clear()
            driver.find_element(By.ID, 'nnsakiSubCd').send_keys(str(r.delivery_code))
            # 注文番号
            driver.find_element(By.XPATH, '//*[@id="csttmoNo"]').click()
            driver.find_element(By.XPATH, '//*[@id="csttmoNo"]').clear()
            driver.find_element(By.XPATH, '//*[@id="csttmoNo"]').send_keys(r.order_details)
            # 備考
            driver.find_element(By.ID, 'biko').click()
            driver.find_element(By.ID, 'biko').clear()
            driver.find_element(By.ID, 'biko').send_keys(str(r.remarks))
            # 数量
            if r.unit == "kg":
                driver.find_element(By.ID, 'tmoJry').click()
                driver.find_element(By.ID, 'tmoJry').clear()
                driver.find_element(By.ID, 'tmoJry').send_keys(Keys.BACK_SPACE)
                driver.find_element(By.ID, 'tmoJry').send_keys(str(int(r.quantity)))
            else:
                driver.find_element(By.ID, 'tmoInz').click()
                driver.find_element(By.ID, 'tmoInz').clear()
                driver.find_element(By.ID, 'tmoInz').send_keys(Keys.BACK_SPACE)
                driver.find_element(By.ID, 'tmoInz').send_keys(str(int(r.quantity)))
            # 次入力or終了
            if count != i:
                driver.find_element(By.ID, 'btnNextBottom').click()
            time.sleep(4)
        driver.find_element(By.ID, 'btnCompletBottom').click()
        time.sleep(5)
        driver.find_element(By.XPATH, '//*[@id="btnToMenuBottom"]').click()
        time.sleep(3)
        handle_array = driver.window_handles
        driver.switch_to.window(handle_array[-1])
        driver.find_element(By.NAME, 'closeButton').click()
        driver.implicitly_wait(5)
        time.sleep(3)
        handle_array = driver.window_handles
        driver.switch_to.window(handle_array[-1])
        driver.find_element(By.XPATH, '//*[@id="logoutLink"]').click()
        popup = driver.switch_to.alert
        popup.accept()
        time.sleep(3)
        driver.close()
        driver.quit()
        display.stop()
    except Exception as ex:
        from program_flag import p_error_proc
        p_error_proc.open(ex)
        driver.close()
        driver.quit()
        display.stop()
        ans = "NG"
        return ans
