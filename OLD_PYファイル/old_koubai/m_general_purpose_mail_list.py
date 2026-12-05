import os
import shutil
import tkinter as tk
from tkinter import ttk
import tkinter.filedialog as filedialog


from program import p_function_list as function


#  現在このマスター自体不要　件名、内容、添付を自由にできるツールとする

def open():
    function.app_login(__file__, "login")

    # 修正
    def btn1_click():
        try:
            mes.delete(0, tk.END)
            mes.insert(0, "修正処理中です")
            if tb_l[0].get() == "" or tb_l[1].get() == "":
                mes.delete(0, tk.END)
                mes.insert(0, "エラー　　必要項目（番号、内容）が記入されていません")
                return
            table_name = "t_automatic_processing.general_purpose_mail"
            df = function.df_read_sql_con(table_name, "", "main")
            df = df[(df['no'] == int(tb_l[0].get()))]
            if df.empty:
                mes.delete(0, tk.END)
                mes.insert(0, "エラー　　修正を行う番号と一致するものがありません")
                return
            t_l = [tb_l[1].get()]
            for r in df.itertuples():
                send_file_l = [str(r.attachment_1), str(r.attachment_2), str(r.attachment_3), str(r.attachment_4),
                               str(r.attachment_5), str(r.attachment_6), str(r.attachment_7), str(r.attachment_8),
                               str(r.attachment_9), str(r.attachment_10)]
            addr = function.file_keep_addr("汎用メール添付ファイル保存先")
            n = 0
            for i in range(2, 12):
                if tb_l[i].get() != "":
                    if tb_l[i].get() != send_file_l[n]:
                        file = shutil.copy2(tb_l[i].get(), addr + "\\")
                        t_l.append(file)
                    else:
                        t_l.append(send_file_l[n])
                else:
                    t_l.append("")
                n += 1
            col_l = ["content", "attachment_1", "attachment_2", "attachment_3", "attachment_4", "attachment_5",
                     "attachment_6", "attachment_7", "attachment_8", "attachment_9", "attachment_10"]
            col_l_int = []
            col_l_float = []
            col_l_date = []
            col_l_where = {"no": 1}
            val_l_where = [tb_l[0].get()]
            text_l = t_l
            function.tb_sql_update(table_name, col_l, col_l_int, col_l_float, col_l_date, col_l_where, val_l_where,
                                   text_l)
            df = function.df_read_sql_con(table_name, "", "main")
            df = df.sort_values('no', ascending=True)
            function.tk_tree_display(tree, df)
            for i, r in enumerate(tb_l):
                r.delete(0, tk.END)
            if saved_selection:
                tree.selection_add(saved_selection)
                tree.focus(saved_selection)
                tree.selection_set(saved_selection)
            mes.delete(0, tk.END)
            mes.insert(0, "修正処理完了しました")
        except Exception as ex:
            function.error_proc(ex)

    # 追加
    def btn2_click():
        try:
            mes.delete(0, tk.END)
            mes.insert(0, "追加処理中です")
            if tb_l[0].get() == "" or tb_l[1].get() == "":
                mes.delete(0, tk.END)
                mes.insert(0, "エラー　　必要項目（番号、内容）が記入されていません")
                return
            t_l = [tb_l[0].get(), tb_l[1].get()]
            addr = function.file_keep_addr("汎用メール添付ファイル保存先")
            for i in range(2, 12):
                if tb_l[i].get() != "":
                    file = shutil.copy2(tb_l[i].get(), addr + "\\")
                    t_l.append(file)
                else:
                    t_l.append("")
            table_name = "t_automatic_processing.general_purpose_mail"
            col_l = ["no", "content", "attachment_1", "attachment_2", "attachment_3", "attachment_4", "attachment_5",
                     "attachment_6", "attachment_7", "attachment_8", "attachment_9", "attachment_10"]
            col_l_int = []
            col_l_float = []
            col_l_date = []
            text_l = t_l
            function.tb_sql_insert(table_name, col_l, col_l_int, col_l_float, col_l_date, text_l)
            df = function.df_read_sql_con(table_name, "", "main")
            df = df.sort_values('no', ascending=True)
            function.tk_tree_display(tree, df)
            for i, r in enumerate(tb_l):
                r.delete(0, tk.END)
            mes.delete(0, tk.END)
            mes.insert(0, "追加処理完了しました")
        except Exception as ex:
            function.error_proc(ex)

    # 削除
    def btn3_click():
        try:
            item = tree.focus()
            if item == "":
                return
            mes_txt = "選択されている項目を削除しますが、よろしいですか？"
            t_name = "t_automatic_processing.general_purpose_mail"
            c_name_l = ["no"]
            val_l = [0]
            function.tree_item_del(mes_txt, t_name, c_name_l, val_l, tree, mes)
            df = function.df_read_sql(t_name, "", "main")
            df = df.sort_values('no', ascending=True)
            function.tk_tree_display(tree, df)
            for i, r in enumerate(tb_l):
                r.delete(0, tk.END)
        except Exception as ex:
            function.error_proc(ex)

    # 添付_1
    def btn10_click():
        IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
        open_file = tk.filedialog.askopenfilename(initialfile="", initialdir=IDir, title="ファイル選択",
                                                       filetypes=[("ALLファイル", "*.*")])
        if len(open_file) == 0:
            return
        tb_l[2].delete(0, tk.END)
        tb_l[2].insert(0, open_file)

    # 添付_2
    def btn11_click():
        IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
        open_file = tk.filedialog.askopenfilename(initialfile="", initialdir=IDir, title="ファイル選択",
                                                       filetypes=[("ALLファイル", "*.*")])
        if len(open_file) == 0:
            return
        tb_l[3].delete(0, tk.END)
        tb_l[3].insert(0, open_file)

    # 添付_3
    def btn12_click():
        IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
        open_file = tk.filedialog.askopenfilename(initialfile="", initialdir=IDir, title="ファイル選択",
                                                       filetypes=[("ALLファイル", "*.*")])
        if len(open_file) == 0:
            return
        tb_l[4].delete(0, tk.END)
        tb_l[4].insert(0, open_file)

    # 添付_4
    def btn13_click():
        IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
        open_file = tk.filedialog.askopenfilename(initialfile="", initialdir=IDir, title="ファイル選択",
                                                       filetypes=[("ALLファイル", "*.*")])
        if len(open_file) == 0:
            return
        tb_l[5].delete(0, tk.END)
        tb_l[5].insert(0, open_file)

    # 添付_5
    def btn14_click():
        IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
        open_file = tk.filedialog.askopenfilename(initialfile="", initialdir=IDir, title="ファイル選択",
                                                       filetypes=[("ALLファイル", "*.*")])
        if len(open_file) == 0:
            return
        tb_l[6].delete(0, tk.END)
        tb_l[6].insert(0, open_file)

    # 添付_6
    def btn15_click():
        IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
        open_file = tk.filedialog.askopenfilename(initialfile="", initialdir=IDir, title="ファイル選択",
                                                       filetypes=[("ALLファイル", "*.*")])
        if len(open_file) == 0:
            return
        tb_l[7].delete(0, tk.END)
        tb_l[7].insert(0, open_file)

    # 添付_7
    def btn16_click():
        IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
        open_file = tk.filedialog.askopenfilename(initialfile="", initialdir=IDir, title="ファイル選択",
                                                       filetypes=[("ALLファイル", "*.*")])
        if len(open_file) == 0:
            return
        tb_l[8].delete(0, tk.END)
        tb_l[8].insert(0, open_file)

    # 添付_8
    def btn17_click():
        IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
        open_file = tk.filedialog.askopenfilename(initialfile="", initialdir=IDir, title="ファイル選択",
                                                       filetypes=[("ALLファイル", "*.*")])
        if len(open_file) == 0:
            return
        tb_l[9].delete(0, tk.END)
        tb_l[9].insert(0, open_file)

    # 添付_9
    def btn18_click():
        IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
        open_file = tk.filedialog.askopenfilename(initialfile="", initialdir=IDir, title="ファイル選択",
                                                       filetypes=[("ALLファイル", "*.*")])
        if len(open_file) == 0:
            return
        tb_l[10].delete(0, tk.END)
        tb_l[10].insert(0, open_file)

    # 添付_10
    def btn19_click():
        IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
        open_file = tk.filedialog.askopenfilename(initialfile="", initialdir=IDir, title="ファイル選択",
                                                       filetypes=[("ALLファイル", "*.*")])
        if len(open_file) == 0:
            return
        tb_l[11].delete(0, tk.END)
        tb_l[11].insert(0, open_file)

    def on_select(ev):
        try:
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
        except Exception as ex:
            function.error_proc(ex)

    def click_close():
        function.app_login(__file__, "logout")
        sub_win_1.destroy()

    sub_win_1 = tk.Tk()
    sub_win_1.title("汎用メール送信マスター")
    sub_win_1.geometry("1300x700")
    sub_frm_1 = ttk.Frame(sub_win_1)
    sub_frm_1.place(x=0, y=0, width=1300, height=700)
    text_label = ["番号", "内容", "添付ファイル_1", "添付ファイル_2", "添付ファイル_3", "添付ファイル_4", "添付ファイル_5", "添付ファイル_6",
                  "添付ファイル_7", "添付ファイル_8", "添付ファイル_9", "添付ファイル_10"]
    y = 0
    tb_l = []
    for r in text_label:
        txt_box_l = [sub_win_1, r, 15, 800, 10 + y, 150, 30, 15, 960, 10 + y, 250, 30]
        tb = function.txt_box(txt_box_l)
        tb_l.append(tb)
        y += 40
    l_tree = text_label
    df = function.df_read_sql('t_automatic_processing.general_purpose_mail', "", "main")
    df = df.sort_values('no', ascending=True)
    tree = function.tk_tree(sub_win_1, l_tree, 10, 10, 630, 780, df, "S", on_select)
    sub_btn1 = ttk.Button(sub_frm_1, text="修正", width=100, command=btn1_click)
    sub_btn1.place(x=1150, y=500, width=100, height=30, anchor=tk.NW)
    sub_btn2 = ttk.Button(sub_frm_1, text="追加", width=100, command=btn2_click)
    sub_btn2.place(x=1150, y=550, width=100, height=30, anchor=tk.NW)
    sub_btn3 = ttk.Button(sub_frm_1, text="削除", width=100, command=btn3_click)
    sub_btn3.place(x=1150, y=600, width=100, height=30, anchor=tk.NW)
    command_l = [btn10_click, btn11_click, btn12_click, btn13_click, btn14_click, btn15_click, btn16_click,
                 btn17_click, btn18_click, btn19_click]
    y = 0
    for btn in command_l:
        sub_btn = ttk.Button(sub_frm_1, text="参照", width=100, command=btn)
        sub_btn.place(x=1220, y=90 + y, width=50, height=30, anchor=tk.NW)
        y += 40
    mes = ttk.Entry(sub_frm_1, font=("", 15))
    mes.place(x=20, y=650, width=1300, height=30, anchor=tk.NW)
    sub_win_1.columnconfigure(0, weight=1)
    sub_win_1.rowconfigure(0, weight=1)
    sub_frm_1.columnconfigure(1, weight=1)
    sub_win_1.resizable(False, False)
    sub_win_1.protocol("WM_DELETE_WINDOW", click_close)
    sub_win_1.mainloop()
