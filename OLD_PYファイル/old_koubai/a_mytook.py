import os
import io
import shutil
import platform
import traceback
import pprint
import requests
import getpass
import logging
import ctypes
import subprocess
import socket
import tkinter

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
Parameter = "host=%s port=%s dbname=%s user=%s password=%s" % (host, port, dbname, user, password,)
try:
    uid = str(getpass.getuser())
    print("Webドライバーを確認しています。しばらくお待ちください。")
    # ドライバー取得
    kernel32 = ctypes.WinDLL('kernel32')
    user32 = ctypes.WinDLL('user32')
    SW_SHOW = 5
    # コンソールウィンドウを表示する
    kernel32.AllocConsole()
    user32.ShowWindow(kernel32.GetConsoleWindow(), SW_SHOW)
    #logging.basicConfig(level=logging.DEBUG)
    folder_path = os.getcwd() + r'\program\driver'
    folder_name = uid
    full_folder_path = os.path.join(folder_path, folder_name)
    if not os.path.exists(full_folder_path):
        os.makedirs(full_folder_path)
        print("driverフォルダ作成完了")
    folder_path = full_folder_path
    target_filename = 'chromedriver.exe'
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
    SW_HIDE = 0
    # コンソールウィンドウを非表示にする
    user32.ShowWindow(kernel32.GetConsoleWindow(), SW_HIDE)
    # まいとーくログイン
    path = os.getcwd() + fr'\program\driver\{uid}\chromedriver.exe'
    options = chromeoptions()
    options.add_experimental_option('detach', True)
    driver = webdriver.Chrome(service=ChromeService(executable_path=path), options=options)
    driver.get("http://172.16.10.24:40480/login.html")
    try:
        WebDriverWait(driver, 15).until(EC.presence_of_all_elements_located)
        driver.implicitly_wait(5)
    except TimeoutException as te:
        messagebox.showinfo("エラー", "Webページの応答がありません。\n時間をおいてやり直してください。")
        exit()
    driver.implicitly_wait(5)
    driver.find_element(By.ID, 'name').clear()
    driver.implicitly_wait(5)
    driver.find_element(By.ID, 'name').send_keys('system')
    driver.implicitly_wait(5)
    driver.find_element(By.ID, 'password').clear()
    driver.implicitly_wait(5)
    driver.find_element(By.ID, 'password').send_keys('admin')
    driver.implicitly_wait(5)
    driver.find_element(By.ID, 'login-submit').click()
    driver.implicitly_wait(5)
    try:
        subprocess.run(['taskkill', '/F', '/IM', 'chromedriver.exe'], capture_output=True, text=True)
    except Exception as ex:
        pass
except Exception as ex:
    try:
        subprocess.run(['taskkill', '/F', '/IM', 'chromedriver.exe'], capture_output=True, text=True)
    except Exception as ex:
        pass
    PGDB = psycopg2.connect(Parameter)
    Cur = PGDB.cursor()
    col_l = ["host_name", "ip_address", "time", "content"]
    table_name = "m_system.log_error"
    sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
    t_l = [getpass.getuser(), socket.gethostbyname(socket.gethostname()), datetime.datetime.now(), str(ex)]
    Cur.execute(sql, t_l)
    PGDB.commit()
    Cur.close()
    PGDB.close()