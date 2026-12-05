import os
import shutil
import io
import csv
import datetime
import time
import psycopg2
from psycopg2 import extras
import pandas
import pandas as pd
import numpy
import tkinter
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
from tkinter import font
import tkinter.filedialog as filedialog
import tkinter.simpledialog as simpledialog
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
import getpass

def open(use, to_use, send_f, send_f_2, send_f_3, send_f_4, send_f_5, send_f_6, send_f_7, send_f_8, send_f_9, send_f_10, plus):
    s_user = "system_2"
    if s_user is None:
        return
    file = os.getcwd() + '\config\db_conn_conf.txt'
    with io.open(fr'{file}', mode='r', encoding='utf-8') as f:
        lines = f.readlines()
        host = lines[0].strip().replace("host=", "")
        dbname = lines[1].strip().replace("database=", "")
        user = lines[2].strip().replace("user=", "")
        password = lines[3].strip().replace("password=", "")
        port = lines[4].strip().replace("port=", "")
    engine = create_engine(f'postgresql://{user}:{password}@{host}:{port}/{dbname}?client_encoding=utf8',isolation_level="AUTOCOMMIT")
    Parameter = "host=%s port=%s dbname=%s user=%s password=%s" % (host, port, dbname, user, password,)
    df = pandas.read_sql(sql=text('SELECT * FROM m_login.g_mail_code'), con=engine.connect())
    df = df[(df['employee_no'] == str(s_user))]
    uid = ""
    pw = ""
    for r in df.itertuples():
        uid = str(r.uid)
        pw = str(r.pw)
        break
    if df.empty is True:
        messagebox.showinfo("エラー", "該当の社員が登録されていません。")
        return
    path = os.getcwd() + r'\program\driver\chromedriver.exe'
    driver = webdriver.Chrome(service=ChromeService(executable_path=path))
    driver.get("https://mail.google.com/mail/u/0/h/1p1i8tnm40dxs/")
    try:
        WebDriverWait(driver, 15).until(EC.presence_of_all_elements_located)
        driver.implicitly_wait(5)
    except TimeoutException as te:
        messagebox.showinfo("エラー", "Webページの応答がありません。\n時間をおいてやり直してください。")
        return
    driver.find_element(By.XPATH, '/html/body/div[1]/div[1]/div[2]/div/c-wiz/div/div[2]/div/div[1]/div/form/span/section/div/div/div[1]/div/div[1]/div/div[1]/input').click()
    driver.implicitly_wait(5)
    driver.find_element(By.XPATH, '/html/body/div[1]/div[1]/div[2]/div/c-wiz/div/div[2]/div/div[1]/div/form/span/section/div/div/div[1]/div/div[1]/div/div[1]/input').send_keys(uid)
    driver.implicitly_wait(5)
    driver.find_element(By.XPATH, '/html/body/div[1]/div[1]/div[2]/div/c-wiz/div/div[2]/div/div[2]/div/div[1]/div/div/button').click()
    driver.implicitly_wait(5)
    driver.find_element(By.XPATH, '/html/body/div[1]/div[1]/div[2]/div/c-wiz/div/div[2]/div/div[1]/div/form/span/section[2]/div/div/div[1]/div[1]/div/div/div/div/div[1]/div/div[1]/input').click()
    driver.implicitly_wait(5)
    driver.find_element(By.XPATH, '/html/body/div[1]/div[1]/div[2]/div/c-wiz/div/div[2]/div/div[1]/div/form/span/section[2]/div/div/div[1]/div[1]/div/div/div/div/div[1]/div/div[1]/input').send_keys(pw)
    driver.implicitly_wait(5)
    driver.find_element(By.XPATH, '/html/body/div[1]/div[1]/div[2]/div/c-wiz/div/div[2]/div/div[2]/div/div[1]/div/div/button').click()
    driver.implicitly_wait(5)
    handle_array = driver.window_handles
    driver.switch_to.window(handle_array[0])
    driver.find_element(By.XPATH, '/html/body/table[2]/tbody/tr/td[1]/table[1]/tbody/tr[1]/td/b/a').click()
    df = pandas.read_sql(sql=text('SELECT * FROM t_automatic_processing.mailing_list'), con=engine.connect())
    df = df[(df['use'] == use)]
    if df.empty is True:
        messagebox.showinfo("エラー", "送信に使用するメールアドレスが1つも登録されていません")
        driver.close()
        driver.quit()
        return
    to_l = []
    cc_l = []
    bcc_l = []
    for r in df.itertuples():
        if r.recipients == "to":
            to_l.append(r.mail_address)
        elif r.recipients == "cc":
            cc_l.append(r.mail_address)
        elif r.recipients == "bcc":
            bcc_l.append(r.mail_address)
    for r in to_l:
        driver.find_element(By.NAME, 'to').send_keys(r + ',')
    driver.find_element(By.NAME, 'to').send_keys(Keys.BACK_SPACE)
    for r in cc_l:
        driver.find_element(By.NAME, 'cc').send_keys(r + ',')
    driver.find_element(By.NAME, 'cc').send_keys(Keys.BACK_SPACE)
    for r in bcc_l:
        driver.find_element(By.NAME, 'bcc').send_keys(r + ',')
    driver.find_element(By.NAME, 'bcc').send_keys(Keys.BACK_SPACE)
    df = pandas.read_sql(sql=text('SELECT * FROM t_automatic_processing.mail_auto_send_text'), con=engine.connect())
    df = df[(df['to_use'] == to_use)]
    tb = driver.find_element(By.NAME, 'body').get_attribute("value")
    for r in df.itertuples():
        driver.find_element(By.NAME, 'subject').send_keys(r.subject)
        driver.find_element(By.NAME, 'body').clear()
        driver.find_element(By.NAME, 'body').send_keys(r.mail_text)
        break
    for i in range(3):
        if i == 1:
            driver.find_element(By.NAME, 'body').send_keys(plus)
        else:
            driver.find_element(By.NAME, 'body').send_keys(Keys.ENTER)
    df = pandas.read_sql(sql=text('SELECT * FROM t_automatic_processing.mail_signature'), con=engine.connect())
    for r in df.itertuples():
        driver.find_element(By.NAME, 'body').send_keys(r.signature)
        break
    driver.find_element(By.NAME, 'body').send_keys(tb)
    time.sleep(2)
    if send_f != "":
        driver.find_element(By.NAME, "nvp_bu_amf").click()
        time.sleep(2)
        driver.find_elements(By.XPATH, "//input[@type='file']")[0].send_keys(send_f)
        if send_f_2 != "":
            driver.find_elements(By.XPATH, "//input[@type='file']")[1].send_keys(send_f_2)
        if send_f_3 != "":
            driver.find_elements(By.XPATH, "//input[@type='file']")[2].send_keys(send_f_3)
        if send_f_4 != "":
            driver.find_elements(By.XPATH, "//input[@type='file']")[3].send_keys(send_f_4)
        if send_f_5 != "":
            driver.find_elements(By.XPATH, "//input[@type='file']")[4].send_keys(send_f_5)
        if send_f_6 != "":
            driver.find_elements(By.XPATH, "//input[@type='file']")[5].send_keys(send_f_6)
        if send_f_7 != "":
            driver.find_elements(By.XPATH, "//input[@type='file']")[6].send_keys(send_f_7)
        if send_f_8 != "":
            driver.find_elements(By.XPATH, "//input[@type='file']")[7].send_keys(send_f_8)
        if send_f_9 != "":
            driver.find_elements(By.XPATH, "//input[@type='file']")[8].send_keys(send_f_9)
        if send_f_10 != "":
            driver.find_elements(By.XPATH, "//input[@type='file']")[9].send_keys(send_f_10)
        driver.find_element(By.NAME, "nvp_bu_done").click()
    driver.find_element(By.NAME, "nvp_bu_send").click()
    driver.close()
    driver.quit()