from program_mtrl import p_material_order_uni_asahara, p_material_order_uni_houhu, p_material_order_uni_santteku
from program_mtrl import p_material_order_uni_kaya, p_material_order_uni_inokuchi
from program_mtrl import p_material_order_uni_send

import tkinter
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
from tkinter import font
import tkinter.filedialog as filedialog
import tkinter.simpledialog as simpledialog

def open(window, title):
    sub_win = tkinter.Tk()
    sub_win.title("ユニプレス向け材料発注選択")
    sub_win.geometry("1300x190")
    sub_frm = ttk.Frame(sub_win)
    sub_frm.place(x=0, y=0, width=1300, height=190)
    # マスター
    text_label_2 = ["取込_浅原工場", "取込_防府工場", "取込_サンテック", "取込_カヤ工業", "取込_井口鉄工所", "", "", ""]
    command_label_2 = [p_material_order_uni_asahara.open, p_material_order_uni_houhu.open,
                       p_material_order_uni_santteku.open, p_material_order_uni_kaya.open,
                       p_material_order_uni_inokuchi.open, "", "", ""]
    text_label_3 = ["", "", "", "", "", "", "", ""]
    command_label_3 = ["", "", "", "", "", "", "", ""]
    text_label_4 = ["", "", "", "", "", "", "", "取込確認"]
    command_label_4 = ["", "", "", "", "", "", "", p_material_order_uni_send.open]
    lb1 = ttk.Label(sub_frm, text="取込元選択", font=("", 15))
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
