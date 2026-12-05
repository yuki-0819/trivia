import os
import datetime
import time
import tkinter as tk
from tkinter import messagebox
import tkinter.simpledialog as simpledialog


import psycopg2
import pandas as pd
import numpy
from sqlalchemy import create_engine, text
from selenium import webdriver
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.by import By
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.support.select import Select
from selenium.webdriver.edge.service import Service as EdgeService


from program import p_db_conn
from program import p_function_list as function


def open():
    s_user = tkinter.simpledialog.askstring(title="開始", prompt="処理を開始します。\n下記のテキストボックスに処理を行う年月を入力してください。\n例：2023年9月の場合_「202309」", initialvalue="")
    if s_user is None:
        return
    try:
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
        df = pandas.read_sql(sql=text('SELECT * FROM m_login.returnable_box_code'), con=engine.connect())
        df = df[(df['process_code'] == int(2))]  # 変更によりログイン先変更
        uid = ""
        pw = ""
        for r in df.itertuples():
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
        iframe = driver.find_element(By.XPATH, '//*[@id="result"]')
        driver.switch_to.frame(iframe)
        driver.find_element(By.XPATH, '//*[@id="tableBody"]/table/tbody/tr[4]/td[1]/a').click()
        handle_array = driver.window_handles
        driver.switch_to.window(handle_array[-1])
        driver.find_element(By.ID, 'txtYmdFrom').click()
        driver.find_element(By.ID, 'txtYmdFrom').clear()
        year = str(s_user)[0:4]
        month = str(s_user)[4:6]
        day = "01"
        driver.find_element(By.ID, 'txtYmdFrom').send_keys(year + month + day)
        date = datetime.date(int(year), int(month), int(day))
        last_day = datetime.date(date.year, date.month + 1, 1) - datetime.timedelta(days=1)
        driver.find_element(By.ID, 'txtYmdTo').click()
        driver.find_element(By.ID, 'txtYmdTo').clear()
        driver.find_element(By.ID, 'txtYmdTo').send_keys(str(last_day).replace("-", ""))
        select = Select(driver.find_element(By.XPATH, '//*[@id="cboKks"]'))
        select.select_by_visible_text("")
        handle_array = driver.window_handles
        driver.switch_to.window(handle_array[-1])
        driver.find_element(By.ID, 'btnDownload').click()
        time.sleep(15)
        driver.find_element(By.ID, 'logoutLink').click()
        popup = driver.switch_to.alert
        popup.accept()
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
        df = pandas.read_csv(save_dir + "\\" + latest_file, encoding="cp932", header=1).fillna("")
        for filename in os.listdir(save_dir):
            if filename.endswith('.csv'):
                file_path = os.path.join(save_dir, filename)
                os.remove(file_path)
        df['processing_date'] = None
        col_l = ["correction_division", "order_received", "material_name", "classification_1", "classification_2",
                 "classification_3", "material_manufacturer_code", "material_manufacturer_name", "delivery_situation",
                 "client_order_no", "material_code", "order_number_item", "unit_1", "order_weight", "mass_unit_1", "orderer_code",
                 "orderer_name", "plan_planner_code", "plan_planner_name", "contractor_code", "contractor_name", "demand_home_code",
                 "demand_home_name", "emergency_division", "order_created", "order_date", "deadline", "parts_no", "order_remaining",
                 "unit_2", "order_remaining_weight", "mass_unit_2", "delivery_destination_code", "delivery_destination_name",
                 "ship_from_code", "ship_from_name", "shape", "unit_weight", "weight_unit", "shipping", "unit_3", "shipping_weight",
                 "mass_unit_3", "size", "standard_name", "material_special_note", "parts_name", "remarks", "processing_date"]
        for i, r in enumerate(col_l):
            df.columns.values[i] = r
        table_name = "t_material_order.material_order_monthly_hst"
        PGDB = psycopg2.connect(parameter)
        Cur = PGDB.cursor()
        sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
        for r in df.itertuples():
            ans_l = []
            for c in col_l:
                if c == "order_number_item" or c == "order_weight" or c == "order_remaining" or c == "order_remaining_weight" or c == "shipping" or c == "shipping_weight" or c == "unit_weight":
                    if getattr(r, c) != "":
                        ans_l.append(float(getattr(r, c)))
                    else:
                        ans_l.append(None)
                elif c == "order_created" or c == "order_date" or c == "deadline":
                    if getattr(r, c) != "":
                        ans_l.append(getattr(r, c))
                    else:
                        ans_l.append(None)
                elif c == "processing_date":
                    ans_l.append(datetime.datetime.now())
                else:
                    ans_l.append(str(getattr(r, c)))
            Cur.execute(sql, ans_l)
        PGDB.commit()
        Cur.close()
        PGDB.close()
        messagebox.showinfo("完了", "処理完了")
    except Exception as ex:
        from program import p_error_proc
        p_error_proc.open(ex)
