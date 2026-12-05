import tkinter
from tkinter import ttk


from program import p_function_list as function


from program_mtrl import o_scrap_achievements, o_material_purchase_list, o_claim_purchase_list
from program_mtrl import p_okurizyou_confirmation_mitoya, p_okurizyou_confirmation_tamaya, p_okurizyou_confirmation_forceone
from program_mtrl import p_okurizyou_confirmation_ondo, p_okurizyou_confirmation_toyotu


def open(window, title):
    sub_win, sub_frm = function.sub_win_generate_sub(window, title, __file__)
    # マスター
    text_label_2 = ["スクラップ実績", "主材料仕入実績", "材料仕入・請求一覧", "", "", "", "", ""]
    command_label_2 = [o_scrap_achievements.open, o_material_purchase_list.open, o_claim_purchase_list.open, "",
                       "", "", "", ""]
    text_label_3 = ["送り状参照_三刀屋", "送り状参照_玉屋", "送り状参照_フォースワン", "送り状参照_オンド", "送り状参照_豊通",
                    "", "", ""]
    command_label_3 = [p_okurizyou_confirmation_mitoya.open, p_okurizyou_confirmation_tamaya.open,
                       p_okurizyou_confirmation_forceone.open, p_okurizyou_confirmation_ondo.open,
                       p_okurizyou_confirmation_toyotu.open, "", "", ""]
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
    lb1 = ttk.Label(sub_frm, text="項目選択", font=("", 15))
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
