from program_mtrl import p_material_amount_billing, p_scrap_price_difference
from program import p_others_billing

import tkinter
from tkinter import ttk

def open(window, title):



    sub_win_1 = tkinter.Tk()
    sub_win_1.title("請求書生成選択")
    sub_win_1.geometry("830x100")
    sub_frm_1 = ttk.Frame(sub_win_1)
    sub_frm_1.place(x=0, y=0, width=1300, height=700)
    text_label_1 = ["自給材請求書", "スクラップ額差請求書", "レベラー端板", "アルミ_豊通", ""]
    command_label_1 = [p_material_amount_billing.open, p_scrap_price_difference.open, "", "", ""]
    text_label_2 = ["", "", "", "", "その他請求書"]
    command_label_2 = ["", "", "", "", p_others_billing.open]
    x = 0
    for i in range(5):
        # 処理
        app_btn1 = ttk.Button(sub_frm_1, text=text_label_1[i], width=20, command=command_label_1[i])
        app_btn1.place(x=10 + x, y=10, width=150, height=30, anchor=tkinter.NW)
        app_btn2 = ttk.Button(sub_frm_1, text=text_label_2[i], width=20, command=command_label_2[i])
        app_btn2.place(x=10 + x, y=50, width=150, height=30, anchor=tkinter.NW)
        x += 160
    sub_win_1.columnconfigure(0, weight=1)
    sub_win_1.rowconfigure(0, weight=1)
    sub_frm_1.columnconfigure(1, weight=1)
    sub_win_1.resizable(False, False)
    sub_win_1.mainloop()