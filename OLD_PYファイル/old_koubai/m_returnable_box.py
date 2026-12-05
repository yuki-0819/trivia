"""

通い箱ログインマスター

マツダスチールの通い箱へログインを行う際に使用するIDの編集が行える

"""

import threading
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox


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
            for i, r in enumerate(tb_l):
                if i == 6:
                    if r.get():
                        text_l.append("ON")
                    else:
                        text_l.append("OFF")
                elif i == 8:
                    if r.get():
                        text_l.append(1)
                    else:
                        text_l.append(0)
                else:
                    text_l.append(r.get().replace('\r\n', '').replace('\n', ''))
            if text_l[0] == "":
                function.interlock_search(file_name=__file__, action="end")
                gui_queue.put(lambda: function.widget_conf(action="end", tb_l=tb_l, btn_l=btn_l, tree_l=tree_l))
                function.msg_text_show(main_queue=gui_queue,
                                       root_window=sub_win,
                                       tb_ins=mes,
                                       msg_text=C.USER_ID_KNOW)
                return
            if text_l[2] == "":
                function.interlock_search(file_name=__file__, action="end")
                gui_queue.put(lambda: function.widget_conf(action="end", tb_l=tb_l, btn_l=btn_l, tree_l=tree_l))
                function.msg_text_show(main_queue=gui_queue,
                                       root_window=sub_win,
                                       tb_ins=mes,
                                       msg_text=C.USER_PW_KNOW)
                return
            if item == "":
                text_dct_where = {'uid': text_l[0]}
                match_d = {'uid': "comp"}
                df = function.df_read_sql_con(table_name=table_name,
                                              columns=col_l,
                                              text_dct_where=text_dct_where,
                                              text_match_conditions=match_d,
                                              row_count=False,
                                              unique_column='uid')
                if not df.empty:
                    del df
                    function.interlock_search(file_name=__file__, action="end")
                    gui_queue.put(lambda: function.widget_conf(action="end", tb_l=tb_l, btn_l=btn_l, tree_l=tree_l))
                    function.msg_text_show(main_queue=gui_queue,
                                           root_window=sub_win,
                                           tb_ins=mes,
                                           msg_text=C.ITEM_INSERT_DOUBLE)
                    return
                del df
                search_d = None
            else:
                values = tree.item(item, "values")
                values = list(values)
                search_d = {'uid': str(values[0])}
            insert_text_dct = {"uid": text_l[0],
                               "id_name": text_l[1],
                               "pw": text_l[2],
                               "user_name": text_l[3],
                               "mail_address": text_l[4],
                               "use_office_name": text_l[5],
                               "open_flag": text_l[6],
                               "process_code": text_l[7],
                               "pw_change": text_l[8],
                               "remarks": text_l[9]}
            try:
                function.text_executor(table_name=table_name,
                                       insert_text_dct=insert_text_dct,
                                       search_columns_dct=search_d)
            except Exception as ex:
                ans = function.error_proc(contents=str(ex), er_code="ER004", end_process="return")
                function.msg_text_show(main_queue=gui_queue,
                                       root_window=sub_win,
                                       tb_ins=mes,
                                       msg_text=C.DB_INSERT_ERROR,
                                       msg_del=False)
                if ans == "NG":
                    return
            df = function.df_read_sql_con(table_name=table_name,
                                          columns=col_l,
                                          sort_dct={'uid': True},
                                          fillna_execution=True,
                                          row_count=False,
                                          unique_column='uid')
            function.interlock_search(file_name=__file__, action="end")
            sub_win.after(0, lambda: end_proc(df))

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
            c_name_l = ["uid"]
            val_l = [0]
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
                                          sort_dct={'uid': True},
                                          fillna_execution=True,
                                          unique_column='uid')
            sub_win.after(0, lambda df=df: end_proc(df))

        def end_proc(df):
            function.widget_conf(action="end", tb_l=tb_l, btn_l=btn_l, tree_l=tree_l)
            function.tk_tree_display(tree, df, None)
            del df
            for i, r in enumerate(tb_l):
                if i == 6:
                    ck_l[0].deselect()
                elif i == 8:
                    ck_l[1].deselect()
                else:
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
            if i == 6:
                ans = values[i]
                if ans == "ON":
                    ck_l[0].select()
                else:
                    ck_l[0].deselect()
            elif i == 8:
                ans = values[i]
                if ans == "1":
                    ck_l[1].select()
                else:
                    ck_l[1].deselect()
            else:
                r.delete(0, tk.END)
                r.insert(0, values[i])

    def on_fkey(event):
        if event.keysym == "F4":  # F1キーの場合
            item_del()
        elif event.keysym == "F1":  # F1キーの場合
            code()

    def code():
        txt = "処理コード：通い箱で各種処理を行う場合のログインの振り分け番号\n\n"
        txt += "1:キ津和野\n"
        txt += "2:キー本社\n"
        txt += "3:キー海田＜海田0_海田1＞\n"
        txt += "4:キー海田＜海田2_海田3＞\n"
        txt += "5:キー海田＜海田4＞\n"
        txt += "6:キー外注\n"
        txt += "7:キー浅原\n"
        txt += "8:矢野B\n"
        txt += "99:その他\n"
        txt += "9999:外注管理番号"
        messagebox.showinfo("ヘルプ", txt)

    table_name = 'm_login.returnable_box_code'
    col_l = 'uid, id_name, pw, user_name, mail_address, use_office_name, open_flag, process_code, pw_change, remarks'
    sub_win, sub_frm = function.sub_win_generate_main(window, title, __file__)
    gui_queue = function.queue_generate(root_window=sub_win)
    tb_l = []
    tree_l = []
    btn_l = []
    text_label = ["ユーザーID",
                  "ID名",
                  "パスワード",
                  "割当ユーザー名",
                  "登録メールアドレス",
                  "使用企業名",
                  "Web使用フラグ",
                  "処理コード",
                  "PW変更対象",
                  "備考"]
    y = 0
    ck_l = []
    for i, r in enumerate(text_label):
        if i == 6:
            lb = ttk.Label(sub_frm, text=r, font=("", 15))
            lb.place(x=800, y=10 + y, width=180, height=30, anchor=tk.NW)
            bln, ck = function.check_box(sub_win, sub_frm, "ON", 15, 1000, 10 + y, 250, 30, None)
            tb_l.append(bln)
            ck_l.append(ck)
        elif i == 8:
            lb = ttk.Label(sub_frm, text=r, font=("", 15))
            lb.place(x=800, y=10 + y, width=180, height=30, anchor=tk.NW)
            bln, ck = function.check_box(sub_win, sub_frm, "対象", 15, 1000, 10 + y, 250, 30, None)
            tb_l.append(bln)
            ck_l.append(ck)
        else:
            txt_box_l = [sub_frm, r, 15, 800, 10 + y, 180, 30, 15, 1000, 10 + y, 250, 30]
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
                                                        sort_dct={'uid': True},
                                                        fillna_execution=True,
                                                        unique_column='uid'),
                            bind="S",
                            btn=on_select)
    tree_l.append(tree)
    sub_btn1 = ttk.Button(sub_frm, text="追加・修正", width=100, command=item_update)
    sub_btn1.place(x=1220, y=600, width=100, height=30, anchor=tk.NW)
    sub_btn1.bind("<Return>", lambda event: item_update())
    btn_l.append(sub_btn1)
    mes = ttk.Entry(sub_frm, font=("", 15))
    mes.place(x=20, y=650, width=1300, height=30, anchor=tk.NW)
    sub_win.bind("<F1>", on_fkey)
    sub_win.bind("<F4>", on_fkey)
