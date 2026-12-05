"""

ストラミック、ログインマスター

ストラミックのメインとサブにログインを行う際に使用する各種IDの編集が行える

"""


import threading
import tkinter as tk
from tkinter import ttk


from program import mdl_function_list as function
from program import mdl_comment_text_list as C


def open(window, title):

    def item_update():
        def go_proc():
            lock_ans = function.interlock_search(file_name=__file__, action="start")
            if lock_ans != "OK":
                gui_queue.put(lambda: function.widget_conf(action="end", tb_l=tb_l, btn_l=btn_l, tree_l=tree_l))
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
            text_l = []
            for r in tb_l:
                text_l.append(r.get().replace('\r\n', '').replace('\n', ''))
            if text_l[0] == "":
                gui_queue.put(lambda: function.widget_conf(action="end", tb_l=tb_l, btn_l=btn_l, tree_l=tree_l))
                function.interlock_search(file_name=__file__, action="end")
                function.msg_text_show(main_queue=gui_queue,
                                       root_window=sub_win,
                                       tb_ins=mes,
                                       msg_text=C.USED_SCENE_NONE)
                return
            if text_l[1] == "":
                gui_queue.put(lambda: function.widget_conf(action="end", tb_l=tb_l, btn_l=btn_l, tree_l=tree_l))
                function.interlock_search(file_name=__file__, action="end")
                function.msg_text_show(main_queue=gui_queue,
                                       root_window=sub_win,
                                       tb_ins=mes,
                                       msg_text=C.EMPLOYEE_NO_NONE)
                return
            if text_l[2] == "":
                gui_queue.put(lambda: function.widget_conf(action="end", tb_l=tb_l, btn_l=btn_l, tree_l=tree_l))
                function.interlock_search(file_name=__file__, action="end")
                function.msg_text_show(main_queue=gui_queue,
                                       root_window=sub_win,
                                       tb_ins=mes,
                                       msg_text=C.USER_ID_KNOW)
                return
            if text_l[3] == "":
                gui_queue.put(lambda: function.widget_conf(action="end", tb_l=tb_l, btn_l=btn_l, tree_l=tree_l))
                function.interlock_search(file_name=__file__, action="end")
                function.msg_text_show(main_queue=gui_queue,
                                       root_window=sub_win,
                                       tb_ins=mes,
                                       msg_text=C.USER_PW_KNOW)
                return
            if item == "":
                text_dct_where = {'scene': text_l[0],
                                  'employee_no': text_l[1]}
                df = function.df_read_sql_con(table_name=table_name,
                                              columns='scene, employee_no',
                                              text_dct_where=text_dct_where,
                                              row_count=False)
                if not df.empty:
                    gui_queue.put(lambda: function.widget_conf(action="end", tb_l=tb_l, btn_l=btn_l, tree_l=tree_l))
                    function.interlock_search(file_name=__file__, action="end")
                    function.msg_text_show(main_queue=gui_queue,
                                           root_window=sub_win,
                                           tb_ins=mes,
                                           msg_text=C.ITEM_INSERT_DOUBLE,
                                           msg_del=False)
                    return
                search_d = None
            else:
                values = tree.item(item, "values")
                values = list(values)
                search_d = {'scene': values[0],
                            'employee_no': values[1]}
            text_d = {"scene": text_l[0],
                      "employee_no": text_l[1],
                      "uid": text_l[2],
                      "pw": text_l[3]}
            try:
                function.text_executor(table_name=table_name,
                                       insert_text_dct=text_d,
                                       search_columns_dct=search_d)
            except Exception as ex:
                function.error_proc(contents=str(ex), er_code="ER004", end_process="return")
                function.msg_text_show(main_queue=gui_queue,
                                       root_window=sub_win,
                                       tb_ins=mes,
                                       msg_text=C.DB_INSERT_ERROR,
                                       msg_del=False)
                return
            df = function.df_read_sql_con(table_name=table_name,
                                          columns=col_l,
                                          sort_dct={'scene': True, 'employee_no': True},
                                          fillna_execution=True)
            function.interlock_search(file_name=__file__, action="end")
            sub_win.after(0, lambda df=df: end_proc(df))

        def end_proc(df):
            function.widget_conf(action="end", tb_l=tb_l, btn_l=btn_l, tree_l=tree_l)
            function.tk_tree_display(tree, df, None)
            del df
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
        function.widget_conf(action="start", tb_l=tb_l, btn_l=btn_l, tree_l=tree_l)
        threading.Thread(target=go_proc, daemon=True).start()

    def item_del():
        def go_proc():
            lock_ans = function.interlock_search(file_name=__file__, action="start")
            if lock_ans != "OK":
                gui_queue.put(lambda: function.widget_conf(action="end", tb_l=tb_l, btn_l=btn_l, tree_l=tree_l))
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
            c_name_l = ["scene", "employee_no"]
            val_l = [0, 1]
            ans = function.tree_item_del(C.ITEM_DELETE_CHECK, table_name, c_name_l, val_l, tree)
            if ans != "OK":
                gui_queue.put(lambda: function.widget_conf(action="end", tb_l=tb_l, btn_l=btn_l, tree_l=tree_l))
                function.interlock_search(file_name=__file__, action="end")
                function.msg_text_show(main_queue=gui_queue,
                                       root_window=sub_win,
                                       tb_ins=mes,
                                       msg_text=str(ans),
                                       msg_del=False)
                return
            df = function.df_read_sql_con(table_name=table_name,
                                          columns=col_l,
                                          sort_dct={'scene': True, 'employee_no': True},
                                          fillna_execution=True)
            sub_win.after(0, lambda df=df: end_proc(df))

        def end_proc(df):
            function.widget_conf(action="end", tb_l=tb_l, btn_l=btn_l, tree_l=tree_l)
            function.tk_tree_display(tree, df, None)
            del df
            for i, r in enumerate(tb_l):
                r.delete(0, tk.END)
            function.interlock_search(file_name=__file__, action="end")
            function.msg_text_show(main_queue=gui_queue,
                                   root_window=sub_win,
                                   tb_ins=mes,
                                   msg_text=C.ITEM_DELETE_END)

        function.widget_conf(action="start", tb_l=tb_l, btn_l=btn_l, tree_l=tree_l)
        threading.Thread(target=go_proc, daemon=True).start()

    def on_select(ev):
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

    table_name = 'm_login.str_code'
    col_l = 'scene, employee_no, uid, pw'
    sub_win, sub_frm = function.sub_win_generate_main(window, title, __file__)
    gui_queue = function.queue_generate(root_window=sub_win)
    tb_l = []
    tree_l = []
    btn_l = []
    text_label = ["使用場面", "登録社員番号", "ユーザーID", "パスワード"]
    y = 0
    for r in text_label:
        txt_box_l = [sub_frm, r, 15, 800, 10 + y, 150, 30, 15, 1000, 10 + y, 250, 30]
        tb = function.txt_box(txt_box_l)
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
                                                        sort_dct={'scene': True, 'employee_no': True},
                                                        fillna_execution=True),
                            bind="S",
                            btn=on_select)
    tree_l.append(tree)
    sub_btn1 = ttk.Button(sub_frm, text="追加・修正", width=100, command=item_update)
    sub_btn1.place(x=1220, y=570, width=100, height=30, anchor=tk.NW)
    sub_btn1.bind("<Return>", lambda event: item_update())
    btn_l.append(sub_btn1)
    sub_btn3 = ttk.Button(sub_frm, text="削除", width=100, command=item_del)
    sub_btn3.place(x=1220, y=610, width=100, height=30, anchor=tk.NW)
    btn_l.append(sub_btn3)
    mes = ttk.Entry(sub_frm, font=("", 15))
    mes.place(x=20, y=650, width=1300, height=30, anchor=tk.NW)
