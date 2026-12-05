import tkinter as tk
from tkinter import ttk


from program import p_function_list as function


def open(window, title):

    # 追加・修正
    def btn1_click():
        function.text_entry_display(mes, "更新処理中です")
        text_l = []
        for r in tb_l:
            text_l.append(r.get())
        if text_l[0] == "":
            mes.delete(0, tk.END)
            mes.insert(0, "エラー　　使用箇所が入力されていません")
            return
        if text_l[1] == "":
            mes.delete(0, tk.END)
            mes.insert(0, "エラー　　受信者が入力されていません")
            return
        recipient_l = ["to", "cc", "bcc"]
        if text_l[1] not in recipient_l:
            mes.delete(0, tk.END)
            mes.insert(0, "エラー　　受信者は「to」「cc」「bcc」のみ入力してください")
            return
        if text_l[2] == "":
            mes.delete(0, tk.END)
            mes.insert(0, "エラー　　メールアドレスが入力されていません")
            return
        item = tree.focus()
        if item == "":
            text_dct_where = {'use': text_l[0], 'mail_address': text_l[2]}
            df = function.df_read_sql_con(table_name=table_name, text_dct_where=text_dct_where, row_count=False)
            if not df.empty:
                function.text_entry_display(mes, "同じ内容がすでに存在しますので追加できません")
                return
            search_d = None
        else:
            values = tree.item(item, "values")
            values = list(values)
            search_d = {'use': values[0], 'mail_address': values[2]}
        insert_text_dct = {'use': text_l[0], 'recipients': text_l[1], 'mail_address': text_l[2]}
        try:
            function.text_executor(table_name=table_name, insert_text_dct=insert_text_dct, search_columns_dct=search_d)
        except Exception as ex:
            ans = function.error_proc(contents=str(ex), er_code="ER004", end_process="return")
            mes.delete(0, tk.END)
            mes.insert(0, "システムエラーが発生しました")
            if ans == "NG":
                return
        btn5_click()
        if item != "":
            if saved_selection:
                tree.selection_add(saved_selection)
                tree.focus(saved_selection)
                tree.selection_set(saved_selection)
        function.text_entry_display(mes, "更新処理完了しました")
        function.txt_box_val_del(mes, 5000)

    # 削除
    def btn3_click():
        function.text_entry_display(mes, "削除処理中です")
        mes_txt = "選択されている項目を削除しますが、よろしいですか？"
        c_name_l = ["use", "mail_address"]
        val_l = [0, 2]
        ans = function.tree_item_del(mes_txt, table_name, c_name_l, val_l, tree)
        if ans != "OK":
            mes.delete(0, tk.END)
            mes.insert(0, ans)
            return
        btn5_click()
        function.text_entry_display(mes, "削除処理完了しました")
        function.txt_box_val_del(mes, 5000)

    # 検索
    def btn5_click():
        function.text_entry_display(mes, "検索処理中です")
        text_dct_where = {'use': cb_1.get()}
        df = function.df_read_sql_con(table_name=table_name, text_dct_where=text_dct_where,
                                      sort_dct=sort_d, fillna_execution=True)
        function.tk_tree_display(tree, df, None)
        for i, r in enumerate(tb_l):
            r.delete(0, tk.END)
        function.text_entry_display(mes, "検索処理完了しました")
        function.txt_box_val_del(mes, 5000)

    def on_select(ev):
        item = tree.focus()
        if item == "":
            return
        values = tree.item(item, "values")
        values = list(values)
        # 値をテキストボックスにセット
        for i, r in enumerate(tb_l):
            r.delete(0, tk.END)
            r.insert(0, values[i])
        global saved_selection
        saved_selection = tree.selection()

    def on_fkey(event):
        if event.keysym == "F12":
            btn5_click()

    table_name = 't_automatic_processing.mailing_list'
    sub_win, sub_frm = function.sub_win_generate_main(window, title, __file__)
    text_label = ["使用箇所", "受信者", "メールアドレス"]
    y = 0
    tb_l = []
    for r in text_label:
        txt_box_l = [sub_frm, r, 15, 800, 10 + y, 150, 30, 15, 1000, 10 + y, 250, 30]
        tb = function.txt_box(txt_box_l)
        tb_l.append(tb)
        y += 40
    sort_d = {'use': True}
    x = 10
    y = 10
    height = 580
    width = 700
    df = function.df_read_sql_con(table_name=table_name, sort_dct=sort_d, fillna_execution=True)
    bind = "S"
    btn = on_select
    tree = function.tk_tree(window=sub_frm, tree_lst=text_label, x=x, y=y, height=height, width=width, df=df,
                            bind=bind, btn=btn)
    sub_btn1 = ttk.Button(sub_frm, text="追加・修正", width=100, command=btn1_click)
    sub_btn1.place(x=1220, y=560, width=100, height=30, anchor=tk.NW)
    sub_btn3 = ttk.Button(sub_frm, text="削除", width=100, command=btn3_click)
    sub_btn3.place(x=1220, y=600, width=100, height=30, anchor=tk.NW)
    txt_l = []
    sql = f"select use from {table_name}"
    list_box_l = [sub_frm, "使用箇所", 15, 10, 10, 100, 30, 15, 110, 10, 300, 30, txt_l, None, sql]
    ct_1, cb_1 = function.list_box(list_box_l)
    sub_btn5 = ttk.Button(sub_frm, text="検索", width=100, command=btn5_click)
    sub_btn5.place(x=430, y=10, width=80, height=30, anchor=tk.NW)
    mes = ttk.Entry(sub_frm, font=("", 15))
    mes.place(x=20, y=650, width=1300, height=30, anchor=tk.NW)
    sub_win.bind("<F12>", on_fkey)
