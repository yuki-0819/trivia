import tkinter
from tkinter import ttk


from program import p_function_list as function


from program_mtrl import o_material_claim_metalone_hst, o_material_claim_metalonenishi_hst, o_material_claim_uni_hst
from program_mtrl import o_material_claim_itou_hst, o_material_claim_ytec_hst, o_material_claim_mc_hst
from program_mtrl import o_material_amount_billing_hst, o_scrap_price_difference_hst, o_scrap_discard_yama_hst
from program_mtrl import o_scrap_discard_tama_hst
from old import o_billing_amount_tokium_hst
from program import o_invoice_number_hst


def open(window, title):
    sub_win, sub_frm = function.sub_win_generate_sub(window, title, __file__)
    # マスター
    text_label_2 = ["住商メタルワン鋼管精査履歴", "メタルワン西日本精査履歴", "ユニプレス九州精査履歴", "伊藤忠丸紅鉄鋼精査履歴",
                    "ワイテック精査履歴", "マツダ精査履歴", "", ""]
    command_label_2 = [o_material_claim_metalone_hst.open, o_material_claim_metalonenishi_hst.open,
                       o_material_claim_uni_hst.open, o_material_claim_itou_hst.open, o_material_claim_ytec_hst.open,
                       o_material_claim_mc_hst.open, "", ""]
    text_label_3 = ["有償材精査履歴", "スクラップ額差精査履歴", "スクラップ買掛台帳履歴_玉屋", "スクラップ買掛台帳履歴_ヤマコー",
                    "", "", "", ""]
    command_label_3 = [o_material_amount_billing_hst.open, o_scrap_price_difference_hst.open, o_scrap_discard_tama_hst.open,
                       o_scrap_discard_yama_hst.open, "", "", "", ""]
    text_label_4 = ["材料請求金額履歴", "", "", "", "", "", "", "請求書発行履歴"]
    command_label_4 = [o_billing_amount_tokium_hst.open, "", "", "", "", "", "", o_invoice_number_hst.open]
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
