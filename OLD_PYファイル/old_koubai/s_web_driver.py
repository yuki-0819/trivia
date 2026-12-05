import os
import shutil
import socket
import datetime
import time
import tkinter
from tkinter import messagebox


import tkinter.simpledialog as simpledialog
import getpass
import ctypes
import pandas
import numpy
import psycopg2
from sqlalchemy import create_engine, text
from webdriver_manager.chrome import ChromeDriverManager
from webdriver_manager.microsoft import EdgeChromiumDriverManager


from program import p_db_conn


def open():

    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y, engine_kp01_a = p_db_conn.open()
    # ログイン名を取得する
    login_name = getpass.getuser()
    # IPアドレスを取得する
    ip_address = socket.gethostbyname(socket.gethostname())
    # ホスト名を取得する
    host_name = socket.gethostname()
    # 時刻を取得する
    login_time = datetime.date.today()
    login_times = datetime.datetime.now()
    conn = psycopg2.connect(parameter)
    cur = conn.cursor()
    df = pandas.read_sql(sql=text('SELECT * FROM m_login.g_mail_code'), con=engine.connect())
    df = df[(df['employee_no'] == login_name)]
    if df.empty:
        m_addr = tkinter.simpledialog.askstring(title="登録", initialvalue="",
                                                prompt="オートメーションを使用の際には、メールアドレスとパスワードが必要です\n最初にメールアドレスを入力してください。")
        if m_addr is None:
            return
        passwd = tkinter.simpledialog.askstring(title="登録", initialvalue="", show='*',
                                                prompt="続いてメールアドレスに紐付けているパスワードを入力してください。\n（G-mallであればGoogleへのログイン時のパスワードです）")
        if passwd is None:
            return
        try:
            cur.execute("INSERT INTO m_login.g_mail_code (uid, pw, employee_no, registration_date) VALUES (%s, %s, %s, %s)",
                        (m_addr, passwd, login_name, datetime.datetime.now(),))
            messagebox.showinfo("完了", "登録が完了しました。")
        except Exception as ex:
            messagebox.showinfo("エラー", "登録時にエラーが発生しました。\n（" + str(ex) + "）")
            return
    df = pandas.read_sql(sql=text('SELECT * FROM m_system.log_web_auto'), con=engine.connect())
    df = df[(df['login_name'] == login_name) & (df['check_time'] == login_time)]
    if df.empty:
        try:
            print("Webドライバーを確認しています。しばらくお待ちください。")
            # ドライバー取得
            kernel32 = ctypes.WinDLL('kernel32')
            user32 = ctypes.WinDLL('user32')
            SW_SHOW = 5
            # コンソールウィンドウを表示する
            kernel32.AllocConsole()
            user32.ShowWindow(kernel32.GetConsoleWindow(), SW_SHOW)
            #logging.basicConfig(level=logging.DEBUG)
            folder_path = os.getcwd() + '\program\driver'
            target_filename = 'chromedriver.exe'
            driver_path = ChromeDriverManager().install()
            files_in_folder = os.listdir(folder_path)
            # 削除対象のファイルが存在するかチェックし、存在する場合は削除
            for filename in files_in_folder:
                if filename == target_filename:
                    file_path = os.path.join(folder_path, filename)
                    os.remove(file_path)
                    print(f'{target_filename} を削除しました。')
            actual_binary_name = os.path.basename(driver_path)
            if actual_binary_name != target_filename:
                webdriver_dir_path = os.path.dirname(driver_path)
                driver_path = os.path.join(webdriver_dir_path, target_filename)
            shutil.copy2(driver_path, folder_path)
            print(f'{target_filename} を取得しました。')
            target_filename = 'msedgedriver.exe'
            driver_path = EdgeChromiumDriverManager().install()
            files_in_folder = os.listdir(folder_path)
            # 削除対象のファイルが存在するかチェックし、存在する場合は削除
            for filename in files_in_folder:
                if filename == target_filename:
                    file_path = os.path.join(folder_path, filename)
                    os.remove(file_path)
                    print(f'{target_filename} を削除しました。')
            shutil.copy2(driver_path, folder_path)
            print(f'{target_filename} を取得しました。')
            #logging.disable(logging.CRITICAL)
            time.sleep(1)
            SW_HIDE = 0
            # コンソールウィンドウを非表示にする
            user32.ShowWindow(kernel32.GetConsoleWindow(), SW_HIDE)
        except Exception as ex1:
            try:
                print(ex1)
                driver_path = EdgeChromiumDriverManager().install()
                shutil.move(driver_path, folder_path)
            except Exception as ex2:
                print(ex2)
                messagebox.showinfo("エラー", "ドライバーの取得でエラーが発生しました。\nオートメーションが正常に動作しない可能性があります。\n(" + str(ex1) + ")\n" + "(" + str(ex2) + ")")
                # logging.disable(logging.CRITICAL)
                SW_HIDE = 0
                # コンソールウィンドウを非表示にする
                user32.ShowWindow(kernel32.GetConsoleWindow(), SW_HIDE)
                return
            messagebox.showinfo("エラー", "ドライバーの取得でエラーが発生しました。\nオートメーションが正常に動作しない可能性があります。\n(" + str(ex1) + ")")
            # logging.disable(logging.CRITICAL)
            SW_HIDE = 0
            # コンソールウィンドウを非表示にする
            user32.ShowWindow(kernel32.GetConsoleWindow(), SW_HIDE)
            pass
    # PostgreSQLへの接続
    # データの追加
    cur.execute(
        "INSERT INTO m_system.log_web_auto (login_name, check_time, ip_address, host_name, login_time) VALUES (%s, %s, %s, %s, %s)",
        (login_name, login_time, ip_address, host_name, login_times))
    # コミットしてクローズ
    conn.commit()
    cur.close()
    conn.close()
