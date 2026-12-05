from program_mtrl import p_order_nnitoku_inport_forceone, p_order_nnitoku_inport_mitoya, p_order_nnitoku_inport_kaita
from program_mtrl import p_order_nnitoku_output_forceone, p_order_nnitoku_output_mitoya, p_order_nnitoku_output_kaita
import tkinter
import tkinter as tk
from tkinter import ttk

def open():
    sub_win_1= tkinter.Tk()
    sub_win_1.title("日特向け材料発注処理")
    sub_win_1.geometry("830x100")
    sub_frm_1 = ttk.Frame(sub_win_1)
    sub_frm_1.place(x=0, y=0, width=1300, height=700)
    text_label_1 = ["インポート_フォースワン", "インポート_三刀屋", "インポート_海田工場", "", "", "", "", ""]
    command_label_1 = [p_order_nnitoku_inport_forceone.open, p_order_nnitoku_inport_mitoya.open,
                       p_order_nnitoku_inport_kaita.open, "", "", "", "", ""]
    text_label_2 = ["処理_フォースワン", "処理_三刀屋", "処理_海田工場", "", "", "", "", ""]
    command_label_2 = [p_order_nnitoku_output_forceone.open, p_order_nnitoku_output_mitoya.open,
                       p_order_nnitoku_output_kaita.open, "", "", "", "", ""]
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