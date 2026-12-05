from program_mtrl import p_okurizyou_keep_mitoya, p_okurizyou_keep_tamaya, p_okurizyou_keep_forceone, p_okurizyou_keep_ondo, p_okurizyou_keep_toyotu
from program_mtrl import p_okurizyou_confirmation_mitoya, p_okurizyou_confirmation_tamaya, p_okurizyou_confirmation_forceone, p_okurizyou_confirmation_ondo
from program_mtrl import p_okurizyou_confirmation_toyotu
import tkinter
import tkinter as tk
from tkinter import ttk

def open():
    sub_win_1= tkinter.Tk()
    sub_win_1.title("送り状保存選択")
    sub_win_1.geometry("830x100")
    sub_frm_1 = ttk.Frame(sub_win_1)
    sub_frm_1.place(x=0, y=0, width=1300, height=700)
    text_label_1 = ["保存_三刀屋金属", "保存_玉屋金属", "保存_フォースワン", "保存_オンド", "保存_豊通"]
    command_label_1 =[p_okurizyou_keep_mitoya.open, p_okurizyou_keep_tamaya.open, p_okurizyou_keep_forceone.open,
                      p_okurizyou_keep_ondo.open, p_okurizyou_keep_toyotu.open]
    text_label_2 = ["確認_三刀屋", "確認_玉屋", "確認_フォースワン", "確認_オンド", "確認_豊通"]
    command_label_2 = [p_okurizyou_confirmation_mitoya.open, p_okurizyou_confirmation_tamaya.open,
                       p_okurizyou_confirmation_forceone.open, p_okurizyou_confirmation_ondo.open,
                       p_okurizyou_confirmation_toyotu.open]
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