from program_mtrl import p_outsourcing_order_inokuchi, p_outsourcing_order_hashimoto, p_outsourcing_order_nittetu, p_outsourcing_order_niitettuku
from program_mtrl import p_outsourcing_order_kaya, p_outsourcing_order_santteku, p_outsourcing_order_hiroshimaseiken, p_outsourcing_order_oa
from program_mtrl import p_outsourcing_order_sumino, p_outsourcing_order_send

import tkinter
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
from tkinter import font
import tkinter.filedialog as filedialog
import tkinter.simpledialog as simpledialog

def open(window, title):
    sub_win = tkinter.Tk()
    sub_win.title("外注向け材料発注選択")
    sub_win.geometry("1300x190")
    sub_frm = ttk.Frame(sub_win)
    sub_frm.place(x=0, y=0, width=1300, height=190)
    # マスター
    text_label_2 = ["入力_井口鉄工所", "入力_橋本工業", "入力_ニッテツ", "入力_ニイテック", "入力_カヤ工業", "入力_サンテック",
                    "入力_広島精研", "入力_オーエイプロト"]
    command_label_2 = [p_outsourcing_order_inokuchi.open, p_outsourcing_order_hashimoto.open,
                       p_outsourcing_order_nittetu.open, p_outsourcing_order_niitettuku.open,
                       p_outsourcing_order_kaya.open, p_outsourcing_order_santteku.open,
                       p_outsourcing_order_hiroshimaseiken.open, p_outsourcing_order_oa.open]
    text_label_3 = ["入力_住野工業", "", "", "", "", "", "", ""]
    command_label_3 = [p_outsourcing_order_sumino.open, "", "", "", "", "", "", ""]
    text_label_4 = ["", "", "", "", "", "", "", "入力確認"]
    command_label_4 = ["", "", "", "", "", "", "", p_outsourcing_order_send.open]
    lb1 = ttk.Label(sub_frm, text="外注選択", font=("", 15))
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
