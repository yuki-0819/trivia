import os
import socket
import datetime
import time
import getpass
import ctypes


import psycopg2


from program import p_db_conn


def open():
    try:
        # ログイン名を取得する
        login_name = getpass.getuser()
        # IPアドレスを取得する
        ip_address = socket.gethostbyname(socket.gethostname())
        # ホスト名を取得する
        host_name = socket.gethostname()
        # 時刻を取得する
        login_time = datetime.datetime.now()
        # 動作
        action = "login"
        parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y, engine_kp01_a = p_db_conn.open()
        # PostgreSQLへの接続
        conn = psycopg2.connect(parameter)
        cur = conn.cursor()
        # データの追加
        cur.execute("INSERT INTO m_system.log_login (login_name, ip_address, host_name, login_time, action) VALUES (%s, %s, %s, %s, %s)",
                    (login_name, ip_address, host_name, login_time, action))
        # コミットしてクローズ
        conn.commit()
        cur.close()
        conn.close()
        kernel32 = ctypes.WinDLL('kernel32')
        user32 = ctypes.WinDLL('user32')
        SW_SHOW = 5
        # コンソールウィンドウを表示する
        kernel32.AllocConsole()
        user32.ShowWindow(kernel32.GetConsoleWindow(), SW_SHOW)
        # workフォルダの有無チェック
        folder_path = r"C:\\"
        folder_name = "work"
        full_folder_path = os.path.join(folder_path, folder_name)
        if not os.path.exists(full_folder_path):
            os.makedirs(full_folder_path)
            os.makedirs(os.path.join(full_folder_path, "gakusa"))
            os.makedirs(os.path.join(full_folder_path, "yusyouzai"))
            os.makedirs(os.path.join(full_folder_path, "delivery_answer"))
            os.makedirs(os.path.join(full_folder_path + r"\delivery_answer", "bsc_saizyou"))
            os.makedirs(os.path.join(full_folder_path + r"\delivery_answer", "bsc_yamaguchi"))
            os.makedirs(os.path.join(full_folder_path + r"\delivery_answer", "jfe"))
            os.makedirs(os.path.join(full_folder_path + r"\delivery_answer", "ms"))
            print("workフォルダ作成完了")
            time.sleep(1.5)
        # コンソールウィンドウを非表示にする
        SW_HIDE = 0
        user32.ShowWindow(kernel32.GetConsoleWindow(), SW_HIDE)
    except Exception as ex:
        from program import p_error_proc
        p_error_proc.open(ex)
