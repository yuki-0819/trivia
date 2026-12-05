import threading
import tkinter as tk
from tkinter import ttk


from program import p_function_list as function


def open(window, title):

    def item_update():
        lock_ans = function.interlock_search(file_name=__file__, action="start")
        if lock_ans != "OK":
            function.text_entry_display(mes, str(lock_ans))
            return
        function.text_entry_display(mes, "更新処理中です")
        text_l = []
        for r in tb_l:
            text_l.append(r.get().replace('\r\n', '').replace('\n', ''))
        if text_l[0] == '':
            mes.delete(0, tk.END)
            mes.insert(0, "エラー　　取引先コードが入力されていません")
            function.interlock_search(file_name=__file__, action="end")
            return
        if text_l[1] == '':
            mes.delete(0, tk.END)
            mes.insert(0, "エラー　　取引先名が入力されていません")
            function.interlock_search(file_name=__file__, action="end")
            return
        if text_l[2] == '':
            mes.delete(0, tk.END)
            mes.insert(0, "エラー　　消費税が入力されていません")
            function.interlock_search(file_name=__file__, action="end")
            return
        item = tree.focus()
        if item == "":
            text_dct_where = {"suppliers_code": text_l[0]}
            df = function.df_read_sql_con(table_name=table_name, text_dct_where=text_dct_where, row_count=False)
            if not df.empty:
                function.text_entry_display(mes, "同じ内容がすでに存在しますので追加できません")
                function.interlock_search(file_name=__file__, action="end")
                return
            search_d = None
        else:
            values = tree.item(item, "values")
            values = list(values)
            search_d = {"suppliers_code": values[0]}
        insert_text_dct = {"suppliers_code": text_l[0], 'suppliers_name': text_l[1], 'tax': text_l[2]}
        try:
            function.text_executor(table_name=table_name, insert_text_dct=insert_text_dct, search_columns_dct=search_d)
        except Exception as ex:
            ans = function.error_proc(contents=str(ex), er_code="ER004", end_process="return")
            mes.delete(0, tk.END)
            mes.insert(0, "システムエラーが発生しました")
            function.interlock_search(file_name=__file__, action="end")
            if ans == "NG":
                return
        df = function.df_read_sql_con(table_name=table_name, columns=col_l, sort_dct=sort_d, fillna_execution=True)
        if not df.empty:
            target_d = {'tax': 0.01}
            df = function.df_rounding_off(df=df, subject_d=target_d)
        function.tk_tree_display(tree, df, None)
        if item != "":
            if saved_selection:
                tree.selection_add(saved_selection)
                tree.focus(saved_selection)
                tree.selection_set(saved_selection)
        function.interlock_search(file_name=__file__, action="end")
        function.text_entry_display(mes, "更新処理完了しました")
        function.txt_box_val_del(mes, 5000)

    def item_del():
        lock_ans = function.interlock_search(file_name=__file__, action="start")
        if lock_ans != "OK":
            function.text_entry_display(mes, str(lock_ans))
            return
        function.text_entry_display(mes, "削除処理中です")
        mes_txt = "選択されている項目を削除しますが、よろしいですか？"
        c_name_l = ["suppliers_code"]
        val_l = [0]
        ans = function.tree_item_del(mes_txt, table_name, c_name_l, val_l, tree)
        if ans != "OK":
            mes.delete(0, tk.END)
            mes.insert(0, ans)
            function.interlock_search(file_name=__file__, action="end")
            return
        df = function.df_read_sql_con(table_name=table_name, columns=col_l, sort_dct=sort_d, fillna_execution=True)
        function.tk_tree_display(tree, df, None)
        for i, r in enumerate(tb_l):
            r.delete(0, tk.END)
        function.interlock_search(file_name=__file__, action="end")
        function.text_entry_display(mes, "削除処理完了しました")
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

    table_name = 'm_code.suppliers_claim_check'
    col_l = 'suppliers_code, suppliers_name, tax'
    sub_win, sub_frm = function.sub_win_generate_main(window, title, __file__)
    tb_l = []
    tree_l = []
    btn_l = []
    text_label = ["取引先コード", "取引先名", "消費税"]
    y = 0
    for r in text_label:
        txt_box_l = [sub_frm, r, 15, 800, 10 + y, 150, 30, 15, 1000, 10 + y, 250, 30]
        tb = function.txt_box(txt_box_l)
        tb_l.append(tb)
        y += 40
    x = 10
    y = 10
    height = 620
    width = 780
    sort_d = {'suppliers_code': True}
    df = function.df_read_sql_con(table_name=table_name, columns=col_l, sort_dct=sort_d, fillna_execution=True)
    if not df.empty:
        target_d = {'tax': 0.01}
        df = function.df_rounding_off(df=df, subject_d=target_d)
    bind = "S"
    btn = on_select
    tree = function.tk_tree(window=sub_frm, tree_lst=text_label, x=x, y=y, height=height, width=width, df=df,
                            bind=bind, btn=btn)
    tree_l.append(tree)
    del df
    sub_btn1 = ttk.Button(sub_frm, text="追加・修正", width=100, command=item_update)
    sub_btn1.place(x=1150, y=500, width=100, height=30, anchor=tk.NW)
    sub_btn1.bind("<Return>", lambda event: item_update())
    btn_l.append(sub_btn1)
    sub_btn3 = ttk.Button(sub_frm, text="削除", width=100, command=item_del)
    sub_btn3.place(x=1150, y=600, width=100, height=30, anchor=tk.NW)
    btn_l.append(sub_btn3)
    mes = ttk.Entry(sub_frm, font=("", 15))
    mes.place(x=20, y=650, width=1300, height=30, anchor=tk.NW)
