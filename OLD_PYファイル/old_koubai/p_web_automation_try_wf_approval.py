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
import getpass
import socket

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
    # DB接続
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00, engine_kp01 = p_db_conn.open()
    try:
        login_name = getpass.getuser()
        df_o = pandas.read_sql(sql=text('SELECT * FROM t_try_material.material_order'), con=engine.connect())
        if df_o.empty:
            messagebox.showinfo("エラー", "発注前のデータがありません。\n処理を中断します。")
            return
        col_l = ["no", "name", "name_no", "application_date", "workflow_name", "progress", "part_no", "manager", "car_model",
                 "construction_number", "purpose", "material_type", "material", "plate_thickness", "width", "length",
                 "deadline", "reason", "quantity", "unit", "reference_number", "product_weight", "pitch", "destination",
                 "billing_address", "tri_material_administration_table", "special_matters", "fixed_delivery_date", "order_details",
                 "import_cd", "returnable_box", "ms_remarks", "kg_price", "ms_delivery_date", "sheet_weight", "delivery_date",
                 "mill", "material_code", "order_received_no", "processing_zone", "remarks", "order_date", "amount_of_money",
                 "coil_no", "material_unit_price", "process_user", "processing_date"]
        table_name_1 = "t_try_material.material_order_hst"
        table_name_2 = "t_try_material.material_order"
        sql_1 = f'INSERT INTO {table_name_1} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
        dt = datetime.datetime.now()
        PGDB = psycopg2.connect(parameter)
        Cur = PGDB.cursor()
        # ワークフローログイン
        df = pandas.read_sql(sql=text('SELECT * FROM m_login.g_mail_code'), con=engine.connect())
        df = df[(df['employee_no'] == str(login_name))]
        uid = ""
        pw = ""
        for r in df.itertuples():
            uid = str(r.uid)
            pw = str(r.pw)
            break
        if df.empty is True:
            messagebox.showinfo("エラー", "該当の社員が登録されていません。")
            return
        # Chromeドライバー
        path = os.getcwd() + r'\program\driver\chromedriver.exe'
        driver = webdriver.Chrome(service=ChromeService(executable_path=path))
        driver.get("https://a-rakumo.appspot.com/workflow#/")
        try:
            WebDriverWait(driver, 15).until(EC.presence_of_all_elements_located)
            driver.implicitly_wait(5)
        except TimeoutException as te:
            messagebox.showinfo("エラー", "Webページの応答がありません。\n時間をおいてやり直してください。")
            return
        driver.implicitly_wait(5)
        driver.find_element(By.XPATH, '/html/body/div/div[2]/div/div[2]/form/input[1]').click()
        driver.find_element(By.XPATH, '/html/body/div/div[2]/div/div[2]/form/input[1]').send_keys("keylex.co.jp")
        driver.find_element(By.XPATH, '/html/body/div/div[2]/div/div[2]/form/div/button').click()
        driver.implicitly_wait(5)
        driver.find_elements(By.ID, 'identifierId')[0].click()
        driver.find_elements(By.ID, 'identifierId')[0].send_keys(uid.replace("@keylex.co.jp", ""))
        driver.find_elements(By.XPATH, '//*[@id="identifierNext"]/div/button')[0].click()
        driver.implicitly_wait(5)
        driver.find_elements(By.XPATH, '//*[@id="password"]/div[1]/div/div[1]/input')[0].click()
        driver.find_elements(By.XPATH, '//*[@id="password"]/div[1]/div/div[1]/input')[0].send_keys(pw)
        driver.implicitly_wait(5)
        driver.find_elements(By.XPATH, '//*[@id="passwordNext"]/div/button')[0].click()
        for i, r in enumerate(df_o.itertuples()):
            time.sleep(3)
            if i != 0:
                driver.find_element(By.XPATH, '/html/body/apps-workflow-app/div[1]/apps-workflow-app-header/div[1]/apps-workflow-components-search/apps-workflow-components-input/input').click()
                driver.find_element(By.CLASS_NAME, 'clear.ng-star-inserted').click()
                time.sleep(3)
            driver.find_element(By.XPATH, '/html/body/apps-workflow-app/div[1]/apps-workflow-app-header/div[1]/apps-workflow-components-search/apps-workflow-components-input/input').click()
            driver.find_element(By.XPATH, '/html/body/apps-workflow-app/div[1]/apps-workflow-app-header/div[1]/apps-workflow-components-search/apps-workflow-components-input/input').send_keys(str(r.no))
            driver.find_element(By.XPATH, '/html/body/apps-workflow-app/div[1]/apps-workflow-app-header/div[1]/apps-workflow-components-search/apps-workflow-components-input/input').send_keys(Keys.ENTER)
            time.sleep(3)
            if driver.find_elements(By.TAG_NAME, 'apps-workflow-components-flow-drawer-item')[0] is None:
                continue
            time.sleep(3)
            driver.find_elements(By.TAG_NAME, 'apps-workflow-components-flow-drawer-item')[0].click()
            driver.find_element(By.CLASS_NAME, 'button.edit.ng-star-inserted').click()
            time.sleep(3)
            driver.find_elements(By.XPATH, '//div/apps-workflow-components-date-text-box/input')[1].clear()
            driver.find_elements(By.XPATH, '//div/apps-workflow-components-date-text-box/input')[1].send_keys(r.deadline.strftime('%Y/%m/%d'))
            driver.find_elements(By.XPATH, '//div/apps-workflow-components-flow-form-item-textarea/div/apps-workflow-components-textarea/textarea')[1].clear()
            driver.find_elements(By.XPATH, '//div/apps-workflow-components-flow-form-item-textarea/div/apps-workflow-components-textarea/textarea')[1].send_keys(r.order_details)
            driver.find_element(By.XPATH, '//div/apps-workflow-views-flow-form-view/div[3]/div[2]/fasti-button/button').click()
            time.sleep(3)
            driver.find_element(By.XPATH, '//div/apps-workflow-views-flow-form-view/div[3]/div[2]/fasti-button/button').click()
            time.sleep(3)
            driver.find_element(By.XPATH, '//div[2]/div[2]/div/div[2]/div[3]/div[1]/fasti-button/button').click()
            time.sleep(3)
            row_l = []
            for c in col_l:
                if c == "process_user":
                    row_l.append(str(r.process_user) + "_END:" + str(login_name))
                elif c == "processing_date":
                    row_l.append(dt)
                else:
                    row_l.append(getattr(r, c))
            Cur.execute(sql_1, row_l)
            Cur.execute(f'delete from {table_name_2} where id = %s;', (r.id,))
            PGDB.commit()
        driver.close()
        driver.quit()
        # システム発注履歴
        df = pandas.read_sql(sql=text('SELECT * FROM t_try_material.material_order_hst'), con=engine.connect())
        df = df[(df['processing_date'] == dt)].fillna("")
        col_l_1 = ["id", "order_details", "material_code", "part_no", "material", "plate_thickness", "width",
                   "length", "manager", "import_cd", "deadline", "quantity", "unit", "remarks", "process_user",
                   "processing_date"]
        col_l_2 = ["order_id", "order_no", "material_code", "parts_no", "standard", "thickness", "width", "length",
                   "order_source", "delivery_destination", "deadline", "quantity", "unit", "remarks", "processor",
                   "processing_date"]
        table_name = 't_material_order.order_hst'
        sql = f'INSERT INTO {table_name} ({", ".join(col_l_2)}) VALUES ({", ".join(["%s"] * len(col_l_2))})'
        for r in df.itertuples():
            ans_l = []
            for c in col_l_1:
                if c == "id":
                    ans_l.append("try_" + str(getattr(r, c)))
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
                else:
                    ans_l.append(getattr(r, c))
            Cur.execute(sql, ans_l)
        PGDB.commit()
        Cur.close()
        PGDB.close()
        messagebox.showinfo("完了", "処理完了")
    except Exception as ex:
        from program import p_error_proc
        p_error_proc.open(ex)
