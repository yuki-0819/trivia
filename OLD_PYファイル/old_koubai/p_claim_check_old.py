from program_mtrl import p_material_claim_metalone, p_material_claim_metalonenishi, p_material_claim_uni, p_material_claim_itou
from program_mtrl import p_material_claim_ytec, p_material_claim_mc

import tkinter
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
from tkinter import font
import tkinter.filedialog as filedialog
import tkinter.simpledialog as simpledialog

def open(window, title):
    sub_win = tkinter.Tk()
    sub_win.title("旧請求書突合_KICS")
    sub_win.geometry("1300x190")
    sub_frm = ttk.Frame(sub_win)
    sub_frm.place(x=0, y=0, width=1300, height=190)
    # マスター
    text_label_2 = ["住商メタルワン鋼管", "メタルワン西日本", "ユニプレス九州", "伊藤忠丸紅鉄鋼", "マツダ", "", "", "",]
    command_label_2 = [p_material_claim_metalone.open, p_material_claim_metalonenishi.open, p_material_claim_uni.open,
                       p_material_claim_itou.open, p_material_claim_mc.open, "", "", ""]
    text_label_3 = ["", "", "", "", "", "", "", ""]
    command_label_3 = ["", "", "", "", "", "", "", ""]
    text_label_4 = ["", "", "", "", "", "", "", ""]
    command_label_4 = ["", "", "", "", "", "", "", ""]
    lb1 = ttk.Label(sub_frm, text="内容選択", font=("", 15))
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
        x += 160
    sub_win.columnconfigure(0, weight=1)
    sub_win.rowconfigure(0, weight=1)
    sub_frm.columnconfigure(1, weight=1)
    sub_win.resizable(False, False)
    sub_win.mainloop()
