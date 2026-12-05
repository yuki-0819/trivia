import tkinter
from tkinter import ttk


from program import p_function_list as function


from program_consum import o_user_list_hib, o_transaction_list_hibt, o_item_list_hibt, o_authorizer_list_hibt
from program_consum import o_manager_b_list_hibt, o_b_list_hibt, o_delivery_place_hibt


def open(window, title):
    sub_win, sub_frm = function.sub_win_generate_sub(window, title, __file__)
    # マスター
    text_label_2 = ["ユーザマスタ", "承認者マスタ", "担当者別部門マスタ", "部門マスタ", "取引先マスタ【共通】", "納品場所マスタ",
                    "品目マスタ", ""]
    command_label_2 = [o_user_list_hib.open, o_authorizer_list_hibt.open, o_manager_b_list_hibt.open, o_b_list_hibt.open,
                       o_transaction_list_hibt.open, o_delivery_place_hibt.open, o_item_list_hibt.open, ""]
    text_label_3 = ["", "", "", "", "", "", "", ""]
    command_label_3 = ["", "", "", "", "", "", "", ""]
    text_label_4 = ["", "", "", "", "", "", "", ""]
    command_label_4 = ["", "", "", "", "", "", "", ""]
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
    lb1 = ttk.Label(sub_frm, text="購入依頼システムマスター抽出項目選択", font=("", 15))
    lb1.place(x=500, y=10, width=350, height=30, anchor=tkinter.NW)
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
