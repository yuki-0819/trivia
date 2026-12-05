from program_mtrl import p_order_tmk_inport, p_order_tmk_output
import tkinter
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
from tkinter import font
import tkinter.filedialog as filedialog
import tkinter.simpledialog as simpledialog

def open():
    sub_win_1 = tkinter.Tk()
    sub_win_1.title("TMKコイル発注処理")
    sub_win_1.geometry("400x100")
    sub_frm_1 = ttk.Frame(sub_win_1)
    sub_frm_1.place(x=0, y=0, width=500, height=300)
    app_btn1 = ttk.Button(sub_frm_1, text="インポート", width=100, command=p_order_tmk_inport.open)
    app_btn1.place(x=60, y=35, width=100, height=30, anchor=tkinter.NW)
    app_btn2 = ttk.Button(sub_frm_1, text="処理前確認", width=100, command=p_order_tmk_output.open)
    app_btn2.place(x=240, y=35, width=100, height=30, anchor=tkinter.NW)
    sub_frm_1.columnconfigure(0, weight=1)
    sub_frm_1.rowconfigure(0, weight=1)
    sub_frm_1.columnconfigure(1, weight=1)
    sub_win_1.resizable(False, False)
    sub_frm_1.mainloop()