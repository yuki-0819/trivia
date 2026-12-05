import tkinter as tk
from tkinter import ttk


from program import p_function_list as function


def open(window, title):
    # 検索
    def btn1_click():
        function.text_entry_display(mes, "検索処理中です")
        text_d = {'parts_no': tb_1.get(), 'material_code': tb_2.get(), 'standard': tb_3.get(),
                  'material_classification': cb_4.get(), 'delivery_destination': cb_5.get(), 'mill': cb_6.get(),
                  'trading_company': cb_7.get()}
        sort_d = {'material_code': True, 'parts_no': True, 'material_classification': True}
        df = function.df_read_sql_con(table_name=table_name, text_dct_where=text_d, sort_dct=sort_d,
                                      fillna_execution=True)
        function.tk_tree_display(tree, df, None)
        function.text_entry_display(mes, "検索完了しました")
        function.txt_box_val_del(mes, 5000)

    # 出力
    def btn2_click():
        function.text_entry_display(mes, "出力処理中です")
        text_d = {'parts_no': tb_1.get(), 'material_code': tb_2.get(), 'standard': tb_3.get(),
                  'material_classification': cb_4.get(), 'delivery_destination': cb_5.get(), 'mill': cb_6.get(),
                  'trading_company': cb_7.get()}
        sort_d = {'material_code': True, 'parts_no': True, 'material_classification': True}
        df = function.df_read_sql_con(table_name=table_name, text_dct_where=text_d, sort_dct=sort_d,
                                      fillna_execution=True)
        function.excel_output_1(df, l_tree, "材料原単位リスト")
        function.text_entry_display(mes, "出力処理完了しました")
        function.txt_box_val_del(mes, 5000)

    # 商社検索
    def btn3_click(ev):
        if cb_7.get() == "":
            return
        col_l_search = 'trading_company, trading_company_name'
        text_d = {'trading_company':  str(cb_7.get())}
        df = function.df_read_sql_con(table_name=table_name, columns=col_l_search, text_dct_where=text_d)
        if df.empty:
            function.text_entry_display(mes, "入力されているコードの商社はありません")
            function.txt_box_val_del(mes, 5000)
            return
        lb_8.config(text="")
        lb_8.config(text=str(df['trading_company_name'].iloc[0]))

    # 情報転記
    def on_select(ev):
        first_val = 0
        list_global = False
        win_global = False
        btn_name_l = []
        btn_l = []
        time_text_no_l = []
        function.fixes_win(window, title, tree, first_val, list_global, win_global, l_tree, btn_name_l, btn_l,
                           time_text_no_l)

    def on_fkey(event):
        if event.keysym == "F12":
            btn1_click()

    table_name = "m_basic_unit.material_information"
    col_l = ''
    sub_win, sub_frm = function.sub_win_generate_main(window, title, __file__)
    l_tree = ["材料コード", "部品番号", "材質", "板厚", "幅", "長さ", "材料区分", "払出重量", "搬入先", "ミル",
              "鉄鋼メーカー", "商社コード", "商社名", "発注ロット", "発注LT", "単位", "新材単価", "MS寸法", "MM寸法",
              "パイプ用コード"]
    x = 10
    y = 90
    height = 500
    width = 1330
    bind = "D"
    btn = on_select
    tree = function.tk_tree(window=sub_frm, tree_lst=l_tree, x=x, y=y, height=height, width=width,
                            bind=bind, btn=btn)
    txt_box_l = [sub_frm, "部品番号", 15, 10, 10, 100, 30, 15, 120, 10, 150, 30]
    tb_1 = function.txt_box(txt_box_l)
    txt_box_l = [sub_frm, "材料コード", 15, 290, 10, 100, 30, 15, 400, 10, 100, 30]
    tb_2 = function.txt_box(txt_box_l)
    txt_box_l = [sub_frm, "材質", 15, 520, 10, 50, 30, 15, 580, 10, 250, 30]
    tb_3 = function.txt_box(txt_box_l)
    txt_l = []
    list_sql = f"select material_classification from {table_name}"
    list_box_l = [sub_frm, "材料区分", 15, 10, 50, 100, 30, 15, 120, 50, 100, 30, txt_l, None, list_sql]
    ct_4, cb_4 = function.list_box(list_box_l)
    list_sql = f"select delivery_destination from {table_name}"
    list_box_l = [sub_frm, "搬入先", 15, 240, 50, 70, 30, 15, 320, 50, 150, 30, txt_l, None, list_sql]
    ct_5, cb_5 = function.list_box(list_box_l)
    list_sql = f"select mill from {table_name}"
    list_box_l = [sub_frm, "ミル", 15, 490, 50, 50, 30, 15, 550, 50, 50, 30, txt_l, None, list_sql]
    ct_6, cb_6 = function.list_box(list_box_l)
    list_sql = f"select trading_company from {table_name}"
    list_box_l = [sub_frm, "商社コード", 15, 620, 50, 100, 30, 15, 730, 50, 70, 30, txt_l, btn3_click, list_sql]
    ct_7, cb_7 = function.list_box(list_box_l)
    lb_8 = ttk.Label(sub_frm, text="", font=("", 15))
    lb_8.place(x=810, y=50, width=200, height=30, anchor=tk.NW)
    sub_btn1 = ttk.Button(sub_frm, text="検索", width=100, command=btn1_click)
    sub_btn1.place(x=1150, y=10, width=80, height=30, anchor=tk.NW)
    sub_btn2 = ttk.Button(sub_frm, text="出力", width=100, command=btn2_click)
    sub_btn2.place(x=1270, y=10, width=60, height=30, anchor=tk.NW)
    mes = ttk.Entry(sub_frm, font=("", 15))
    mes.place(x=20, y=650, width=1300, height=30, anchor=tk.NW)
    sub_win.bind("<F12>", on_fkey)
