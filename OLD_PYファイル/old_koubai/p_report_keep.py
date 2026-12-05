from program_mtrl import p_monthly_check, p_monthly_check_kaita, p_monthly_check_asa

import tkinter
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
from tkinter import font
import tkinter.filedialog as filedialog
import tkinter.simpledialog as simpledialog

def open():
    tb_l = []
    lb_l_1 = ["材料3ヵ月経過明細保存", "材料3ヵ月経過明細保存_海田", "材料3ヵ月経過明細保存_浅原"]
    bt_l_1 = [p_monthly_check.open, p_monthly_check_kaita.open, p_monthly_check_asa.open]
    lb_l_2 = []
    bt_l_2 = []
    sub_win_2 = tkinter.Tk()
    sub_win_2.title("帳票保存_項目選択")
    sub_win_2.geometry("1350x700")
    sub_frm_2 = ttk.Frame(sub_win_2)
    sub_frm_2.place(x=0, y=0, width=1350, height=700)
    y = 0
    for i, r1 in enumerate(lb_l_1):
        lb = ttk.Label(sub_frm_2, text=r1, font=("", 15))
        lb.place(x=10, y=10 + y, width=250, height=30, anchor=tkinter.NW)
        if i == 0 or i == 1 or i == 2 or i == 3:
            pass
        else:
            tb = ttk.Entry(sub_frm_2, font=("", 15))
            tb.place(x=260, y=10 + y, width=150, height=30, anchor=tkinter.NW)
            tb_l.append(tb)
        sub_btn = ttk.Button(sub_frm_2, text="実行", width=80, command=bt_l_1[i])
        sub_btn.place(x=420, y=10 + y, width=80, height=30, anchor=tkinter.NW)
        y += 40

    sub_win_2.columnconfigure(0, weight=1)
    sub_win_2.rowconfigure(0, weight=1)
    sub_frm_2.columnconfigure(1, weight=1)
    sub_win_2.resizable(False, False)
    sub_win_2.mainloop()