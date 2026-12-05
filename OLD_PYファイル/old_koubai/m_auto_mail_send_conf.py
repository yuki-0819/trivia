import tkinter as tk
from tkinter import ttk
from tkinter import messagebox


from program import p_function_list as function


def open(window, title):
    # 検索
    def btn1_click():
        function.text_entry_display(mes, "検索処理中です")
        text_dct_where = {'office_name': cb_1.get(), 'manager_name': tb_2.get()}
        sort_d = {'office_name': True, 'manager_name': True}
        df = function.df_read_sql_con(table_name=table_name, columns=columns_l, text_dct_where=text_dct_where,
                                      sort_dct=sort_d, fillna_execution=True)
        if df.empty:
            mes.delete(0, tk.END)
            mes.insert(0, "登録が何もありません")
            return
        function.tk_tree_display(tree, df, None)
        function.text_entry_display(mes, "検索処理完了です")
        function.txt_box_val_del(mes, 5000)

    # 修正
    def btn2_click():
            function.text_entry_display(mes, "更新処理中です")
            if tb_3.get() == '':
                mes.delete(0, tk.END)
                mes.insert(0, "エラー　　会社名が入力されていません")
                function.txt_box_val_del(mes, 5000)
                return
            if tb_4.get() == '':
                mes.delete(0, tk.END)
                mes.insert(0, "エラー　　氏名が入力されていません")
                function.txt_box_val_del(mes, 5000)
                return
            proc = cb_5.get()
            if proc == '':
                mes.delete(0, tk.END)
                mes.insert(0, "エラー　　対象が選択されていません")
                function.txt_box_val_del(mes, 5000)
                return
            for i, r in enumerate(col_l_1):
                if r == proc:
                    proc = col_l_2[i]
                    break
            ans_1 = bln_6.get()
            ans_2 = bln_7.get()
            ans_3 = bln_8.get()
            if ans_1:
                insert_text_dct = {proc: "to"}
            elif ans_2:
                insert_text_dct = {proc: "cc"}
            elif ans_3:
                insert_text_dct = {proc: "bcc"}
            else:
                insert_text_dct = {proc: None}
            search_columns_dct = {'office_name': tb_3.get(), 'manager_name': tb_4.get()}
            try:
                function.text_executor(table_name=table_name, insert_text_dct=insert_text_dct,
                                       search_columns_dct=search_columns_dct)
            except Exception as ex:
                ans = function.error_proc(contents=str(ex), er_code="ER004", end_process="return")
                mes.delete(0, tk.END)
                mes.insert(0, "システムエラーが発生しました")
                if ans == "NG":
                    return
            btn1_click()
            if saved_selection:
                tree.selection_add(saved_selection)
                tree.focus(saved_selection)
                tree.selection_set(saved_selection)
            function.text_entry_display(mes, "更新処理完了です")
            function.txt_box_val_del(mes, 5000)

    # 詳細表示
    def btn3_click(ev):
        item = tree.focus()
        if item == "":
            return
        values = tree.item(item, "values")
        values = list(values)
        title = "送信先詳細_" + str(values[0]) + "_" + str(values[1])
        first_val_del = 2
        list_global = False
        win_global = False
        btn_name_l = []
        btn_l = []
        time_text_no_l = []
        function.fixes_win(window, title, tree, first_val_del, list_global, win_global, txt_l, btn_name_l, btn_l, time_text_no_l)

    # 転記
    def btn4_click(ev):
        item = tree.focus()
        if item == "":
            return
        values = tree.item(item, "values")
        values = list(values)
        tb_3.delete(0, tk.END)
        tb_3.insert(0, values[0])
        tb_4.delete(0, tk.END)
        tb_4.insert(0, values[1])
        global saved_selection
        saved_selection = tree.selection()

    # 選択状況反映
    def btn5_click():
        proc = cb_5.get()
        for i, r in enumerate(txt_l):
            if r == proc:
                proc = col_l_2[i]
                break
        text_dct_where = {'office_name': cb_1.get(), 'manager_name': tb_2.get()}
        df = function.df_read_sql_con(table_name=table_name, columns=columns_l, text_dct_where=text_dct_where)
        if df.empty:
            return
        ans = df[proc].iloc[0]
        ck_6.deselect()
        ck_7.deselect()
        ck_8.deselect()
        if ans == "to":
            ck_6.select()
            ck_7.deselect()
            ck_8.deselect()
        elif ans == "cc":
            ck_7.select()
            ck_6.deselect()
            ck_8.deselect()
        elif ans == "bcc":
            ck_8.select()
            ck_6.deselect()
            ck_7.deselect()

    def on_fkey(event):
        if event.keysym == "F1":  # F1キーの場合
            help_mes()
        elif event.keysym == "F9":  # F8キーの場合
            btn2_click()
        elif event.keysym == "F12":  # F2キーの場合
            btn1_click()

    def help_mes():
        txt = "F9キー = 修正ボタンを押す\n"
        txt += "F12キー = 検索ボタンを押す\n"
        messagebox.showinfo("ヘルプ", txt)

    table_name = "m_code.address_list"
    columns_l = 'office_name, manager_name, mail_send_nitoku_alm, mail_send_kayoi, mail_send_tmk, mail_send_monthly_order, '
    columns_l += 'mail_send_scrap_difference, mail_send_paid_materials, mail_send_okurizyou_keep, mail_send_monthly_order_uni, '
    columns_l += 'mail_send_try_laser, mail_send_notification_letter, mail_send_automation, mail_send_try_address, '
    columns_l += 'mail_send_order_yuni, a_mail_send_mtrl_stock_mc, mail_send_estimate_goods, mail_send_auto_general, '
    columns_l += 'mail_send_auto_system, mail_send_estimate_answer, mail_send_day_check'
    col_l_1 = ["材料_日特アルミ材", "材料_通い箱PW変更", "材料_TMKコイル注文書", "材料_外注月間発注完了", "材料_スクラップ額差請求",
               "材料_有償材請求", "材料_送り状保存", "材料_ユニプレス材料月間発注", "材料_トライ材_レーザーデータ",
               "材料_通知書兼受領書", "材料_オートメーション処理", "材料_トライ材住所連絡", "材料_ユニプレス月間発注案内",
               "材料_MC社給在庫調査案内", "一般_見積もり依頼受注", "一般_オートメーション処理", "管理_オートメーション",
               "一般_見積り回答返信", "材料_要求一覧送信_通い箱"]
    col_l_2 = ["mail_send_nitoku_alm", "mail_send_kayoi", "mail_send_tmk", "mail_send_monthly_order",
               "mail_send_scrap_difference", "mail_send_paid_materials", "mail_send_okurizyou_keep",
               "mail_send_monthly_order_uni", "mail_send_try_laser", "mail_send_notification_letter",
               "mail_send_automation", "mail_send_try_address", "mail_send_order_yuni", "a_mail_send_mtrl_stock_mc",
               "mail_send_estimate_goods", "mail_send_auto_general", "mail_send_auto_system",
               "mail_send_estimate_answer", "mail_send_day_check"]
    sub_win, sub_frm = function.sub_win_generate_main(window, title, __file__)
    l_tree = ["会社名", "氏名"]
    col_l = ["office_name", "manager_name"]
    for c in col_l_1:
        l_tree.append(c)
    for c in col_l_2:
        col_l.append(c)
    x = 10
    y = 50
    height = 540
    width = 650
    df = None
    bind = "O"
    btn = [btn4_click, btn3_click]
    tree = function.tk_tree(window=sub_frm, tree_lst=l_tree, x=x, y=y, height=height, width=width, bind=bind, btn=btn)
    list_sql = "select office_name from m_code.address_list order by office_name asc"
    txt_l = []
    list_box_l = [sub_frm, "会社名", 15, 10, 10, 80, 30, 15, 100, 10, 400, 30, txt_l, None, list_sql]
    ct_1, cb_1 = function.list_box(list_box_l)
    txt_box_l = [sub_frm, "氏名", 15, 520, 10, 50, 30, 15, 580, 10, 150, 30]
    tb_2 = function.txt_box(txt_box_l)
    sub_btn1 = ttk.Button(sub_frm, text="検索", width=100, command=btn1_click)
    sub_btn1.place(x=1220, y=10, width=100, height=30, anchor=tk.NW)
    sub_btn1.bind("<Return>", lambda event: btn1_click())
    txt_box_l = [sub_frm, "会社名", 15, 700, 50, 80, 30, 15, 920, 50, 400, 30]
    tb_3 = function.txt_box(txt_box_l)
    txt_box_l = [sub_frm, "氏名", 15, 700, 90, 50, 30, 15, 920, 90, 400, 30]
    tb_4 = function.txt_box(txt_box_l)
    txt_l = col_l_1
    list_box_l = [sub_frm, "対象", 15, 700, 130, 50, 30, 15, 920, 130, 400, 30, txt_l, lambda event: btn5_click(), None]
    ct_5, cb_5 = function.list_box(list_box_l)
    bln_6 = tk.BooleanVar(master=sub_frm)
    ck_6 = tk.Checkbutton(sub_frm, text='TO送信', variable=bln_6, font=("", 15))
    ck_6.place(x=1000, y=170, width=120, height=30, anchor=tk.NW)
    ck_6.bind("<Return>", function.focus_next_widget)
    bln_7 = tk.BooleanVar(master=sub_frm)
    ck_7 = tk.Checkbutton(sub_frm, text='CC送信', variable=bln_7, font=("", 15))
    ck_7.place(x=1000, y=210, width=120, height=30, anchor=tk.NW)
    ck_7.bind("<Return>", function.focus_next_widget)
    bln_8 = tk.BooleanVar(master=sub_frm)
    ck_8 = tk.Checkbutton(sub_frm, text='BCC送信', variable=bln_8, font=("", 15))
    ck_8.place(x=1000, y=250, width=120, height=30, anchor=tk.NW)
    ck_8.bind("<Return>", function.focus_next_widget)
    sub_btn2 = ttk.Button(sub_frm, text="反映", width=100, command=btn2_click)
    sub_btn2.place(x=1220, y=600, width=100, height=30, anchor=tk.NW)
    sub_btn2.bind("<Return>", lambda event: btn2_click())
    mes = ttk.Entry(sub_frm, font=("", 15))
    mes.place(x=20, y=650, width=1300, height=30, anchor=tk.NW)
    sub_win.bind("<F1>", on_fkey)
    sub_win.bind("<F9>", on_fkey)
    sub_win.bind("<F12>", on_fkey)
