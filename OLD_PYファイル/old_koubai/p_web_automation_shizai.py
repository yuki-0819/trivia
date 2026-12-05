import tkinter
from tkinter import ttk


from program import p_function_list as function

from program_mtrl import p_web_automation_order_change, p_login_kayoibako, p_uni_login
from program_mtrl import p_web_automation_billing_amount_tokium
from program_mtrl import p_monthly_check, p_monthly_check_kaita, p_monthly_check_asa
from program import p_mgn_login, p_mail_bulk_send, p_tokium_login, p_klx_web_edi_login


def open(window, title):
    function.web_driver_up()
    sub_win, sub_frm = function.sub_win_generate_sub(window, title, __file__)
    # マスター
    text_label_2 = ["通い箱ログイン", "ユニプレスログイン", "MGNログイン", "Web-Ediログイン", "TOKIUMログイン", "", "", ""]
    command_label_2 = [p_login_kayoibako.open, p_uni_login.open, p_mgn_login.open, p_klx_web_edi_login.open,
                       p_tokium_login.open, "", "", ""]
    text_label_3 = ["3か月経過明細保存", "3ヵ月経過明細保存_海田", "3ヵ月経過明細保存_浅原", "", "", "", "", ""]
    command_label_3 = [p_monthly_check.open, p_monthly_check_kaita.open, p_monthly_check_asa.open, "", "", "", "", ""]
    text_label_4 = ["メール一括送信", "要求変更反映_通い箱", "請求金額取得_TOKIUM", "", "", "", "", ""]
    command_label_4 = [p_mail_bulk_send.open, p_web_automation_order_change.open,
                       p_web_automation_billing_amount_tokium.open, "", "", "", "", ""]
    text_label_5 = ["", "", "", "", "", "", "", ""]
    command_label_5 = ["", "", "", "", "", "", "", ""]
    text_label_6 = ["", "", "", "", "", "", "", ""]
    command_label_6 = ["", "", "", "", "", "", "", ""]
    text_label_7 = ["", "", "", "", "", "", "", ""]
    command_label_7 = ["", "", "", "", "", "", "", ""]
    text_label_8 = ["", "", "", "", "", "", "", ""]
    command_label_8 = ["", "", "", "", "", "", "", ""]
    text_label_9 = ["", "", "", "", "", "", "", ""]
    command_label_9 = ["", "", "", "", "", "", "", ""]
    lb1 = ttk.Label(sub_frm, text="項目選択", font=("", 15))
    lb1.place(x=570, y=10, width=200, height=30, anchor=tkinter.NW)
    x = 0
    for i in range(8):
        # 処理
        app_btn2 = ttk.Button(sub_frm, text=text_label_2[i], width=20, command=lambda i=i: command_label_2[i](window, text_label_2[i]))
        app_btn2.place(x=10 + x, y=50, width=150, height=30, anchor=tkinter.NW)
        app_btn3 = ttk.Button(sub_frm, text=text_label_3[i], width=20, command=lambda i=i: command_label_3[i](window, text_label_3[i]))
        app_btn3.place(x=10 + x, y=90, width=150, height=30, anchor=tkinter.NW)
        app_btn4 = ttk.Button(sub_frm, text=text_label_4[i], width=20, command=lambda i=i: command_label_4[i](window, text_label_4[i]))
        app_btn4.place(x=10 + x, y=130, width=150, height=30, anchor=tkinter.NW)
        app_btn5 = ttk.Button(sub_frm, text=text_label_5[i], width=20, command=lambda i=i: command_label_5[i](window, text_label_5[i]))
        app_btn5.place(x=10 + x, y=170, width=150, height=30, anchor=tkinter.NW)
        app_btn6 = ttk.Button(sub_frm, text=text_label_6[i], width=20, command=lambda i=i: command_label_6[i](window, text_label_6[i]))
        app_btn6.place(x=10 + x, y=210, width=150, height=30, anchor=tkinter.NW)
        app_btn7 = ttk.Button(sub_frm, text=text_label_7[i], width=20, command=lambda i=i: command_label_7[i](window, text_label_7[i]))
        app_btn7.place(x=10 + x, y=250, width=150, height=30, anchor=tkinter.NW)
        app_btn8 = ttk.Button(sub_frm, text=text_label_8[i], width=20, command=lambda i=i: command_label_8[i](window, text_label_8[i]))
        app_btn8.place(x=10 + x, y=290, width=150, height=30, anchor=tkinter.NW)
        app_btn9 = ttk.Button(sub_frm, text=text_label_9[i], width=20, command=lambda i=i: command_label_9[i](window, text_label_9[i]))
        app_btn9.place(x=10 + x, y=330, width=150, height=30, anchor=tkinter.NW)
        x += 160

