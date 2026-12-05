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
from selenium.webdriver.edge.service import Service as EdgeService
from selenium.webdriver.edge.options import Options as edgeoptions
from selenium.webdriver.chrome.options import Options as chromeoptions
from webdriver_manager.chrome import ChromeDriverManager
from webdriver_manager.microsoft import EdgeChromiumDriverManager


from program import p_db_conn


def open(window, title):
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y, engine_kp01_a = p_db_conn.open()
    try:
        df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.material_order_change'), con=engine.connect())
        df = df[(df['change_reflection'] == int(1))]
        if df.empty:
            messagebox.showinfo("エラー", "処理を行うデータがありません")
            return
        login_l = []
        for r in df.itertuples():
            login_l.append(r.returnable_box_code)
        login_l = sorted(list(set(login_l)))
        df_rb = pandas.read_sql(sql=text('SELECT * FROM m_login.returnable_box_code'), con=engine.connect())
        table_name = "t_material_order.material_order_change"
        PGDB = psycopg2.connect(parameter)
        Cur = PGDB.cursor()
        try:
            for row in login_l:
                df_ans = df[(df['returnable_box_code'] == int(row))].fillna("")
                df_rb_ans = df_rb[(df_rb['process_code'] == int(row))]
                uid = ""
                pw = ""
                for r in df_rb_ans.itertuples():
                    uid = str(r.uid)
                    pw = str(r.pw)
                    break
                path = os.getcwd() + r'\program\driver\msedgedriver.exe'
                driver = webdriver.Edge(service=EdgeService(executable_path=path))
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
                try:
                    iframe = driver.find_element(By.XPATH, '//*[@id="result"]')
                except Exception as ex:
                    messagebox.showinfo("エラー", "通い箱が開きません。\n時間をおいて実行してみてください。\n（" + str(ex) + "）")
                    driver.close()
                    driver.quit()
                    return
                driver.switch_to.frame(iframe)
                time.sleep(1)
                driver.find_element(By.XPATH, '//*[@id="tableBody"]/table/tbody/tr[4]/td[1]/a').click()
                for i, r in enumerate(df_ans.itertuples()):
                    driver.find_element(By.ID, 'txtYmdFrom').clear()
                    driver.find_element(By.ID, 'txtYmdFrom').send_keys(str(r.deadline).replace("-", ""))
                    driver.find_element(By.ID, 'txtYmdTo').clear()
                    driver.find_element(By.ID, 'txtYmdTo').send_keys(str(r.deadline).replace("-", ""))
                    driver.find_element(By.ID, 'txtZzCode').clear()
                    driver.find_element(By.ID, 'txtZzCode').send_keys(str(r.material_cd).replace("-", ""))
                    driver.find_element(By.ID, 'btnSearch').click()
                    time.sleep(1)
                    driver.find_elements(By.ID, 'selectFlg')[0].click()
                    driver.find_element(By.XPATH, '//*[@id="btnEdit"]').click()
                    time.sleep(1)
                    if r.deadline_change != "":
                        # 納期
                        driver.find_element(By.ID, 'strNkiYmd').click()
                        driver.find_element(By.ID, 'strNkiYmd').clear()
                        driver.find_element(By.ID, 'strNkiYmd').send_keys(str(r.deadline_change).replace("-", ""))
                    handle_array = driver.window_handles
                    driver.switch_to.window(handle_array[-1])
                    if r.quantity_change != "":
                        # 数量
                        if r.unit == "kg":
                            driver.find_element(By.ID, 'tmoJry').click()
                            driver.find_element(By.ID, 'tmoJry').clear()
                            driver.find_element(By.ID, 'tmoJry').send_keys(Keys.BACK_SPACE)
                            driver.find_element(By.ID, 'tmoJry').send_keys(str(int(r.quantity_change)))
                        else:
                            driver.find_element(By.ID, 'tmoInz').click()
                            driver.find_element(By.ID, 'tmoInz').clear()
                            driver.find_element(By.ID, 'tmoInz').send_keys(Keys.BACK_SPACE)
                            driver.find_element(By.ID, 'tmoInz').send_keys(str(int(r.quantity_change)))
                    handle_array = driver.window_handles
                    driver.switch_to.window(handle_array[-1])
                    driver.find_element(By.ID, 'btnCompletBottom').click()
                    time.sleep(1)
                    driver.find_element(By.ID, 'btnToUpdateBottom').click()
                    Cur.execute(f'update {table_name} set change_reflection = %s, remarks = %s where id = %s;',
                                (0, str(r.remarks) + "変更反映済_通い箱", r.id,))
                    time.sleep(1)
                PGDB.commit()
                Cur.close()
                PGDB.close()
                driver.switch_to.window(handle_array[-1])
                driver.find_element(By.XPATH, '//*[@id="logoutLink"]').click()
                time.sleep(1)
                popup = driver.switch_to.alert
                popup.accept()
                driver.close()
                driver.quit()
        except Exception as ex:
            messagebox.showinfo("エラー", "処理中にエラーが発生しました。\n処理を中断します。\n" + str(ex))
            Cur.close()
            PGDB.close()
            return
        messagebox.showinfo("完了", "処理完了")
    except Exception as ex:
        from program import p_error_proc
        p_error_proc.open(ex)
