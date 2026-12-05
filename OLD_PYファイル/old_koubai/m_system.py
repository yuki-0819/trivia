import tkinter
from tkinter import ttk


from program import p_function_list as function


from program import m_file_keep_place, m_db_backup, m_auto_printer_up, m_auto_start_flag
from program import m_g_mail_system_2, m_log_login, m_log_web_auto, m_log_error
from program import m_debug_conf, m_login_access



def open(window, title):
    sub_win, sub_frm = function.sub_win_generate_sub(window, title, __file__)
    # マスター
    text_label_2 = ["データ保存先変更", "DBバックアップ", "Linuxプリンター更新", "自動実行フラグ", "", "", "", ""]
    command_label_2 = [m_file_keep_place.open, m_db_backup.open, m_auto_printer_up.open, m_auto_start_flag.open,
                       "", "", "", ""]
    text_label_3 = ["G-Mailログイン_system", "ログインログ参照", "オートメーションログ参照", "エラーログ参照", "", "", "", ""]
    command_label_3 = [m_g_mail_system_2.open, m_log_login.open, m_log_web_auto.open, m_log_error.open, "", "", "", ""]
    text_label_4 = ["AutoAppアップデート", "AutoApp再起動", "", "", "", "", "", ""]
    command_label_4 = ["", "", "", "", "", "", "", ""]
    text_label_5 = ["", "", "", "", "", "", "", ""]
    command_label_5 = ["", "", "", "", "", "", "", ""]
    text_label_6 = ["", "", "", "", "", "", "", ""]
    command_label_6 = ["", "", "", "", "", "", "", ""]
    text_label_7 = ["", "", "", "", "", "", "", ""]
    command_label_7 = ["", "", "", "", "", "", "", ""]
    text_label_8 = ["", "", "", "", "", "", "", ""]
    command_label_8 = ["", "", "", "", "", "", "", ""]
    text_label_9 = ["", "", "", "", "", "", "デバッグ画面表示", "ログイン権限"]
    command_label_9 = ["", "", "", "", "", "", m_debug_conf.open, m_login_access.open]
    lb1 = ttk.Label(sub_frm, text="システムメンテナンス選択", font=("", 15))
    lb1.place(x=570, y=10, width=200, height=30, anchor=tkinter.NW)
    x = 0
    for i in range(8):
        # 処理
        app_btn2 = ttk.Button(sub_frm, text=text_label_2[i], width=20, command=command_label_2[i])
        app_btn2.place(x=10 + x, y=50, width=150, height=30, anchor=tkinter.NW)
        app_btn3 = ttk.Button(sub_frm, text=text_label_3[i], width=20, command=command_label_3[i])
        app_btn3.place(x=10 + x, y=90, width=150, height=30, anchor=tkinter.NW)
        app_btn4 = ttk.Button(sub_frm, text=text_label_4[i], width=20, command=command_label_4[i])
        app_btn4.place(x=10 + x, y=130, width=150, height=30, anchor=tkinter.NW)
        app_btn5 = ttk.Button(sub_frm, text=text_label_5[i], width=20, command=command_label_5[i])
        app_btn5.place(x=10 + x, y=170, width=150, height=30, anchor=tkinter.NW)
        app_btn6 = ttk.Button(sub_frm, text=text_label_6[i], width=20, command=command_label_6[i])
        app_btn6.place(x=10 + x, y=210, width=150, height=30, anchor=tkinter.NW)
        app_btn7 = ttk.Button(sub_frm, text=text_label_7[i], width=20, command=command_label_7[i])
        app_btn7.place(x=10 + x, y=250, width=150, height=30, anchor=tkinter.NW)
        app_btn8 = ttk.Button(sub_frm, text=text_label_8[i], width=20, command=command_label_8[i])
        app_btn8.place(x=10 + x, y=290, width=150, height=30, anchor=tkinter.NW)
        app_btn9 = ttk.Button(sub_frm, text=text_label_9[i], width=20, command=command_label_9[i])
        app_btn9.place(x=10 + x, y=330, width=150, height=30, anchor=tkinter.NW)
        x += 160

