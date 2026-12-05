"""

ユーザー別メールアドレス登録マスター

クライアント別のメールアドレスを登録し各種ログイン時に使用する。
なお、登録がないとrakumoの機能（ワークフローなど）にアクセス不可

"""


import threading
import tkinter as tk
from tkinter import ttk


from program import mdl_function_list as function
from program import mdl_comment_text_list as C


def open(window, title):

    def item_update():
        def go_proc():
            # インターロックチェック
            lock_ans = function.interlock_search(file_name=__file__, action="start")
            if lock_ans != "OK":
                gui_queue.put(lambda: function.widget_conf(action="end",
                                                           tb_l=tb_l,
                                                           btn_l=btn_l,
                                                           tree_l=tree_l))
                function.msg_text_show(main_queue=gui_queue,
                                       root_window=sub_win,
                                       tb_ins=mes,
                                       msg_text=str(lock_ans),
                                       msg_del=False)
                return
            function.msg_text_show(main_queue=gui_queue,
                                   root_window=sub_win,
                                   tb_ins=mes,
                                   msg_text=C.ITEM_UPDATE_START,
                                   msg_del=False)
            # 値をリストへ代入
            text_l = [val.replace('\r\n', '').replace('\n', '') for val in tb_l]
            # 値空白チェック
            if text_l[0] == '':
                gui_queue.put(lambda: function.widget_conf(action="end",
                                                           tb_l=tb_l,
                                                           btn_l=btn_l,
                                                           tree_l=tree_l))
                function.interlock_search(file_name=__file__, action="end")
                function.msg_text_show(main_queue=gui_queue,
                                       root_window=sub_win,
                                       tb_ins=mes,
                                       msg_text=f"{C.ITEM_CONTENT_DEFICIENCY}_登録社員番号")
                return
            if text_l[1] == '':
                gui_queue.put(lambda: function.widget_conf(action="end",
                                                           tb_l=tb_l,
                                                           btn_l=btn_l,
                                                           tree_l=tree_l))
                function.interlock_search(file_name=__file__, action="end")
                function.msg_text_show(main_queue=gui_queue,
                                       root_window=sub_win,
                                       tb_ins=mes,
                                       msg_text=C.USER_ID_KNOW)
                return
            if text_l[2] == '':
                gui_queue.put(lambda: function.widget_conf(action="end",
                                                           tb_l=tb_l,
                                                           btn_l=btn_l,
                                                           tree_l=tree_l))
                function.interlock_search(file_name=__file__, action="end")
                function.msg_text_show(main_queue=gui_queue,
                                       root_window=sub_win,
                                       tb_ins=mes,
                                       msg_text=C.USER_PW_KNOW)
                return
            # 処理振り分け
            if item == "":
                # 明細追加処理
                text_dct_where = {'employee_no': text_l[0]}
                df = function.df_read_sql_con(table_name=table_name,
                                              text_dct_where=text_dct_where,
                                              row_count=False)
                if not df.empty:
                    function.interlock_search(file_name=__file__, action="end")
                    gui_queue.put(lambda: function.widget_conf(action="end",
                                                               tb_l=tb_l,
                                                               btn_l=btn_l,
                                                               tree_l=tree_l))
                    function.msg_text_show(main_queue=gui_queue,
                                           root_window=sub_win,
                                           tb_ins=mes,
                                           msg_text=C.ITEM_INSERT_DOUBLE)
                    return
                search_d = None
            else:
                # 明細更新処理
                values = tree.item(item, "values")
                values = list(values)
                search_d = {'employee_no': values[0],
                            'uid': values[1],
                            'pw': values[2]}
            insert_text_dct = {'employee_no': text_l[0],
                               'uid': text_l[1],
                               'pw': text_l[2]}
            try:
                function.text_executor(table_name=table_name,
                                       insert_text_dct=insert_text_dct,
                                       search_columns_dct=search_d)
            except Exception as ex:
                function.error_proc(contents=str(ex), er_code="ER004", end_process="return")
                function.msg_text_show(main_queue=gui_queue,
                                       root_window=sub_win,
                                       tb_ins=mes,
                                       msg_text=C.DB_INSERT_ERROR,
                                       msg_del=False)
                return
            # 表示用データフレーム取得
            df = function.df_read_sql_con(table_name=table_name,
                                          columns=col_l,
                                          sort_dct={'employee_no': True},
                                          fillna_execution=True)
            function.interlock_search(file_name=__file__, action="end")
            sub_win.after(0, lambda df=df: end_proc(df))

        def end_proc(df):
            function.widget_conf(action="end",
                                 tb_l=tb_l,
                                 btn_l=btn_l,
                                 tree_l=tree_l)
            function.tk_tree_display(tree, df, None)
            del df
            # 明細再選択
            if item != "":
                if saved_selection:
                    tree.selection_add(saved_selection)
                    tree.focus(saved_selection)
                    tree.selection_set(saved_selection)
            function.msg_text_show(main_queue=gui_queue,
                                   root_window=sub_win,
                                   tb_ins=mes,
                                   msg_text=C.ITEM_UPDATE_END)

        item = tree.focus()
        function.widget_conf(action="start",
                             tb_l=tb_l,
                             btn_l=btn_l,
                             tree_l=tree_l)
        threading.Thread(target=go_proc, daemon=True).start()

    def item_del():
        def go_proc():
            # インターロックチェック
            lock_ans = function.interlock_search(file_name=__file__, action="start")
            if lock_ans != "OK":
                gui_queue.put(lambda: function.widget_conf(action="end",
                                                           tb_l=tb_l,
                                                           btn_l=btn_l,
                                                           tree_l=tree_l))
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
            # 明細削除処理
            c_name_l = ["employee_no"]
            val_l = [0]
            ans = function.tree_item_del(C.ITEM_DELETE_CHECK, table_name, c_name_l, val_l, tree)
            if ans != "OK":
                function.interlock_search(file_name=__file__, action="end")
                gui_queue.put(lambda: function.widget_conf(action="end",
                                                           tb_l=tb_l,
                                                           btn_l=btn_l,
                                                           tree_l=tree_l))
                function.msg_text_show(main_queue=gui_queue,
                                       root_window=sub_win,
                                       tb_ins=mes,
                                       msg_text=str(ans),
                                       msg_del=False)
                return
            # 表示用データフレーム取得
            df = function.df_read_sql_con(table_name=table_name,
                                          columns=col_l,
                                          sort_dct={'employee_no': True},
                                          fillna_execution=True)
            function.interlock_search(file_name=__file__, action="end")
            sub_win.after(0, lambda df=df: end_proc(df))

        def end_proc(df):
            function.widget_conf(action="end",
                                 tb_l=tb_l,
                                 btn_l=btn_l,
                                 tree_l=tree_l)
            function.tk_tree_display(tree, df, None)
            del df
            # テキストボックス値削除
            for i, r in enumerate(tb_l):
                r.delete(0, tk.END)
            function.msg_text_show(main_queue=gui_queue,
                                   root_window=sub_win,
                                   tb_ins=mes,
                                   msg_text=C.ITEM_DELETE_END)

        function.widget_conf(action="start",
                             tb_l=tb_l,
                             btn_l=btn_l,
                             tree_l=tree_l)
        threading.Thread(target=go_proc, daemon=True).start()

    def on_select():
        # 値転記
        item = tree.focus()
        if item == "":
            return
        values = tree.item(item, "values")
        values = list(values)
        global saved_selection
        saved_selection = tree.selection()
        for i, r in enumerate(tb_l):
            r.delete(0, tk.END)
            r.insert(0, values[i])

    table_name = 'm_login.g_mail_code'
    col_l = 'employee_no, uid, pw'
    sub_win, sub_frm = function.sub_win_generate_main(window, title, __file__)
    gui_queue = function.queue_generate(root_window=sub_win)
    tb_l = []
    tree_l = []
    btn_l = []
    text_label = ["登録社員番号", "ユーザーID", "パスワード"]
    y = 0
    for r in text_label:
        lb, tb = function.text_box_create(root_window=sub_frm,
                                          lb_text=r,
                                          lb_x_position=800,
                                          lb_y_position=10 + y,
                                          lb_width=150,
                                          tb_x_position=1000,
                                          tb_y_position=10 + y,
                                          tb_width=250,
                                          tb_color="#FFFFE0")
        tb_l.append(tb)
        y += 40
    tree = function.tk_tree(window=sub_frm, 
                            tree_lst=text_label, 
                            x=10, 
                            y=10, 
                            height=620, 
                            width=780, 
                            df=function.df_read_sql_con(table_name=table_name, 
                                                        columns=col_l, 
                                                        sort_dct={'employee_no': True}, 
                                                        fillna_execution=True),
                            bind="S", 
                            btn=lambda event: on_select())
    tree_l.append(tree)
    sub_btn1 = ttk.Button(sub_frm, text="更新", width=80, command=item_update)
    sub_btn1.place(x=1250, y=560, width=80, height=30, anchor=tk.NW)
    btn_l.append(sub_btn1)
    sub_btn3 = ttk.Button(sub_frm, text="削除", width=80, command=item_del)
    sub_btn3.place(x=1250, y=600, width=80, height=30, anchor=tk.NW)
    btn_l.append(sub_btn3)
    mes = ttk.Entry(sub_frm, font=("", 15))
    mes.place(x=20, y=650, width=1300, height=30, anchor=tk.NW)
