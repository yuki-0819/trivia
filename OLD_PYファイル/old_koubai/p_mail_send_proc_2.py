import os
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
import pyvirtualdisplay

from program import p_db_conn


def open(to_l, cc_l, bcc_l, to_use, send_l, plus):
    (parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y,
     engine_kp01_a) = p_db_conn.open()
    try:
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
        df = pandas.read_sql(sql=text('SELECT * FROM t_automatic_processing.mail_auto_send_text'), con=engine.connect())
        df = df[(df['to_use'] == to_use)]
        subject = ""
        txt = ""
        for r in df.itertuples():
            subject = r.subject
            txt = r.mail_text
            break
        df = pandas.read_sql(sql=text('SELECT * FROM t_automatic_processing.mail_signature'), con=engine.connect())
        signature = ""
        for r in df.itertuples():
            signature = r.signature
            break
        param = pandas.read_sql(sql=text('SELECT * FROM m_system.keep_place'), con=engine.connect())
        param = param[(param['keep_name'] == "Homeフォルダ_linux")]
        home = ""
        for r in param.itertuples():
            home = r.keep_address
            break
        path = home + r'/auto_program/file/program/driver/chromedriver'
        driver = webdriver.Chrome(service=ChromeService(executable_path=path))
        driver.get("https://mail.google.com/mail/")
        try:
            WebDriverWait(driver, 15).until(EC.presence_of_all_elements_located)
            driver.implicitly_wait(5)
        except TimeoutException as te:
            return
        driver.implicitly_wait(5)
        driver.find_elements(By.ID, 'identifierId')[0].send_keys(uid)
        driver.find_elements(By.XPATH, '//*[@id="identifierNext"]/div/button')[0].click()
        driver.implicitly_wait(5)
        time.sleep(5)
        driver.find_elements(By.XPATH, '//*[@id="password"]/div[1]/div/div[1]/input')[0].send_keys(pw)
        driver.implicitly_wait(5)
        time.sleep(5)
        driver.find_elements(By.XPATH, '//*[@id="passwordNext"]/div/button')[0].click()
        driver.find_element(By.XPATH, '/html/body/div[8]/div[3]/div/div[2]/div[2]/div[1]/div[1]/div/div').click()
        time.sleep(1)
        driver.find_element(By.XPATH, '//span[@class="aB gQ pE"]').click()  # cc追加
        driver.find_element(By.XPATH, '//span[@class="aB  gQ pB"]').click()  # bcc追加
        for r in to_l:
            driver.find_elements(By.XPATH, '//*[@peoplekit-id="BbVjBd"]')[0].send_keys(r + ",")  # 宛先:to
        driver.find_elements(By.XPATH, '//*[@peoplekit-id="BbVjBd"]')[0].send_keys(Keys.BACK_SPACE)
        for r in cc_l:
            driver.find_elements(By.XPATH, '//*[@peoplekit-id="BbVjBd"]')[1].send_keys(r + ",")  # 宛先:cc
        driver.find_elements(By.XPATH, '//*[@peoplekit-id="BbVjBd"]')[1].send_keys(Keys.BACK_SPACE)
        for r in bcc_l:
            driver.find_elements(By.XPATH, '//*[@peoplekit-id="BbVjBd"]')[2].send_keys(r + ",")  # 宛先:cc
        driver.find_elements(By.XPATH, '//*[@peoplekit-id="BbVjBd"]')[2].send_keys(Keys.BACK_SPACE)
        driver.find_element(By.XPATH, '//*[@name="subjectbox"]').send_keys(subject)  # 件名
        driver.find_element(By.XPATH, '//div[@class="Am aiL Al editable LW-avf tS-tW"]').clear()  # 本文
        driver.find_element(By.XPATH, '//div[@class="Am aiL Al editable LW-avf tS-tW"]').send_keys(txt)  # 本文
        for i in range(3):
            if i == 1:
                driver.find_element(By.XPATH, '//div[@class="Am aiL Al editable LW-avf tS-tW"]').send_keys(plus)  # 追加分
            else:
                driver.find_element(By.XPATH, '//div[@class="Am aiL Al editable LW-avf tS-tW"]').send_keys(Keys.ENTER)
        driver.find_element(By.XPATH, '//div[@class="Am aiL Al editable LW-avf tS-tW"]').send_keys(signature)  # 署名
        for r in send_l:
            driver.find_element(By.XPATH, '//input[@type="file"]').send_keys(r)  # 添付
            time.sleep(0.5)
        driver.find_element(By.XPATH, '//div[@class="T-I J-J5-Ji aoO v7 T-I-atl L3"]').click()  # 送信
        time.sleep(10)
        driver.close()
        driver.quit()
        display.stop()
    except Exception as ex:
        from program import p_error_proc
        p_error_proc.open(ex)
        driver.close()
        driver.quit()
        display.stop()
	
