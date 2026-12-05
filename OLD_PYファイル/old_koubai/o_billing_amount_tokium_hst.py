"""

請求書金額一覧履歴

各種メーカーから届いた請求書の金額履歴が参照できる

"""


import threading
import tkinter as tk
from tkinter import ttk


from program import mdl_function_list as function
from program import mdl_comment_text_list as C


def open(window, title):

    def item_search(on_complete=None):
        def go_proc():
            function.msg_text_show(main_queue=gui_queue,
                                   root_window=sub_win,
                                   tb_ins=mes,
                                   msg_text=C.ITEM_SEARCH_START,
                                   msg_del=False)
            s_time_d = {'appropriation_year': tb_1.get()}
            e_time_d = {'appropriation_year': tb_2.get()}
            sort_d = {'code': True, 'appropriation_year': True}
            df = function.df_read_sql_con(table_name=table_name,
                                          columns=col_l,
                                          start_time_dct_where=s_time_d,
                                          end_time_dct_where=e_time_d,
                                          sort_dct=sort_d,
                                          fillna_execution=True)
            if df.empty:
                gui_queue.put(lambda: function.widget_conf(action="end",
                                                           tb_l=tb_l,
                                                           btn_l=btn_l,
                                                           tree_l=tree_l))
                sub_win.after(0, lambda: (tree.delete(*tree.get_children())))
                function.msg_text_show(main_queue=gui_queue,
                                       root_window=sub_win,
                                       tb_ins=mes,
                                       msg_text=C.ITEM_SEARCH_NONE)
                return
            sub_win.after(0, lambda df=df: (end_proc(df)))

        def end_proc(df):
            function.widget_conf(action="end",
                                 tb_l=tb_l,
                                 btn_l=btn_l,
                                 tree_l=tree_l)
            function.tk_tree_display(tree, df, None)
            del df
            if on_complete:
                tree.after_idle(on_complete)
            function.msg_text_show(main_queue=gui_queue,
                                   root_window=sub_win,
                                   tb_ins=mes,
                                   msg_text=C.ITEM_SEARCH_END)

        function.widget_conf(action="start",
                             tb_l=tb_l,
                             btn_l=btn_l,
                             tree_l=tree_l)
        threading.Thread(target=go_proc, daemon=True).start()

    def item_output():
        def go_proc():
            function.msg_text_show(main_queue=gui_queue,
                                   root_window=sub_win,
                                   tb_ins=mes,
                                   msg_text=C.ITEM_OUTPUT_START,
                                   msg_del=False)
            s_time_d = {'appropriation_year': tb_1.get()}
            e_time_d = {'appropriation_year': tb_2.get()}
            sort_d = {'code': True, 'appropriation_year': True}
            df = function.df_read_sql_con(table_name=table_name,
                                          columns=col_l,
                                          start_time_dct_where=s_time_d,
                                          end_time_dct_where=e_time_d,
                                          sort_dct=sort_d,
                                          fillna_execution=True)
            if df.empty:
                gui_queue.put(lambda: function.widget_conf(action="end",
                                                           tb_l=tb_l,
                                                           btn_l=btn_l,
                                                           tree_l=tree_l))
                sub_win.after(0, lambda: (tree.delete(*tree.get_children())))
                function.msg_text_show(main_queue=gui_queue,
                                       root_window=sub_win,
                                       tb_ins=mes,
                                       msg_text=C.ITEM_OUTPUT_NONE)
                return
            ans = function.csv_output(df=df,
                                      columns_lst=l_tree,
                                      file_name="材料請求書金額一覧")
            if ans != "OK":
                gui_queue.put(lambda: function.widget_conf(action="end",
                                                           tb_l=tb_l,
                                                           btn_l=btn_l,
                                                           tree_l=tree_l))
                function.msg_text_show(main_queue=gui_queue,
                                       root_window=sub_win,
                                       tb_ins=mes,
                                       msg_text=str(ans))
                return
            sub_win.after(0, lambda: (end_proc()))

        def end_proc():
            function.widget_conf(action="end",
                                 tb_l=tb_l,
                                 btn_l=btn_l,
                                 tree_l=tree_l)
            function.msg_text_show(main_queue=gui_queue,
                                   root_window=sub_win,
                                   tb_ins=mes,
                                   msg_text=C.ITEM_OUTPUT_END)

        function.widget_conf(action="start",
                             tb_l=tb_l,
                             btn_l=btn_l,
                             tree_l=tree_l)
        threading.Thread(target=go_proc, daemon=True).start()

    def item_del():
        def go_proc():
            lock_ans = function.interlock_search(file_name=__file__, action="start")
            if lock_ans != "OK":
                function.msg_text_show(main_queue=gui_queue,
                                       root_window=sub_win,
                                       tb_ins=mes,
                                       msg_text=str(lock_ans),
                                       msg_del=False)
                return
            function.msg_text_show(main_queue=gui_queue,
                                   root_window=sub_win,
                                   tb_ins=mes,
                                   msg_text=C.ITEM_DELETE_START,
                                   msg_del=False)
            c_name_l = ["appropriation_year", "code", "suppliers", "registration_number"]
            val_l = [0, 1, 2, 3]
            ans = function.tree_item_del(C.ITEM_DELETE_CHECK, table_name, c_name_l, val_l, tree)
            if ans != "OK":
                gui_queue.put(lambda: function.widget_conf(action="end",
                                                           tb_l=tb_l,
                                                           btn_l=btn_l,
                                                           tree_l=tree_l))
                function.interlock_search(file_name=__file__, action="end")
                function.msg_text_show(main_queue=gui_queue,
                                       root_window=sub_win,
                                       tb_ins=mes,
                                       msg_text=str(ans))
                return
            function.interlock_search(file_name=__file__, action="end")
            sub_win.after(0, lambda: (item_search(end_proc)))

        def end_proc():
            function.widget_conf(action="end",
                                 tb_l=tb_l,
                                 btn_l=btn_l,
                                 tree_l=tree_l)
            function.msg_text_show(main_queue=gui_queue,
                                   root_window=sub_win,
                                   tb_ins=mes,
                                   msg_text=C.ITEM_DELETE_END)

        function.widget_conf(action="start",
                             tb_l=tb_l,
                             btn_l=btn_l,
                             tree_l=tree_l)
        threading.Thread(target=go_proc, daemon=True).start()

    def on_select(ev):
        item = tree.focus()
        if item == "":
            return
        lb_d = {"計上月": "text",
                "取引先コード": "text",
                "取引先": "text",
                "登録番号": "text",
                "税抜金額": "text",
                "税込金額": "text",
                "備考": "text"}
        values = tree.item(item, "values")
        values = list(values)
        function.edit_window_generate(root_window=window,
                                      title=title,
                                      lb_display_dct=lb_d,
                                      ins_item_lst=values)

    def on_fkey(event):
        if event.keysym == "F12":
            item_search()

    table_name = 't_price.billing_amount_tokium_hst'
    col_l = 'appropriation_year, code, suppliers, registration_number, amount_excluding_tax, money, remarks'
    sub_win, sub_frm = function.sub_win_generate_main(window, title, __file__)
    gui_queue = function.queue_generate(root_window=sub_win)
    tb_l = []
    tree_l = []
    btn_l = []
    l_tree = ["計上月",
              "取引先コード",
              "取引先",
              "登録番号",
              "税抜金額",
              "税込金額",
              "備考"]
    tree = function.tk_tree(window=sub_frm,
                            tree_lst=l_tree,
                            x=10,
                            y=50,
                            height=540,
                            width=1330,
                            bind="D",
                            btn=on_select)
    tree_l.append(tree)
    txt_box_l = [sub_frm, "計上月", 15, 10, 10, 80, 30, 15, 100, 10, 140, 30]
    tb_1 = function.txt_box(txt_box_l)
    tb_1.bind("<FocusOut>", lambda event: function.check_and_format_date(tb_1, mes))
    tb_l.append(tb_1)
    txt_box_l = [sub_frm, "〜", 15, 250, 10, 40, 30, 15, 300, 10, 140, 30]
    tb_2 = function.txt_box(txt_box_l)
    tb_2.bind("<FocusOut>", lambda event: function.check_and_format_date(tb_2, mes))
    tb_l.append(tb_2)
    sub_btn2 = ttk.Button(sub_frm, text="検索", width=80, command=item_search)
    sub_btn2.place(x=1150, y=10, width=80, height=30, anchor=tk.NW)
    btn_l.append(sub_btn2)
    sub_btn3 = ttk.Button(sub_frm, text="出力", width=80, command=item_output)
    sub_btn3.place(x=1250, y=10, width=80, height=30, anchor=tk.NW)
    btn_l.append(sub_btn3)
    sub_btn4 = ttk.Button(sub_frm, text="削除", width=80, command=item_del)
    sub_btn4.place(x=20, y=610, width=80, height=30, anchor=tk.NW)
    btn_l.append(sub_btn4)
    mes = ttk.Entry(sub_frm, font=("", 15))
    mes.place(x=20, y=650, width=1300, height=30, anchor=tk.NW)
    sub_win.bind("<F12>", on_fkey)
