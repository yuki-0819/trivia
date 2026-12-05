import tkinter as tk
from tkinter import ttk
from tkinter import messagebox


from program import p_function_list as function

# 材料マスターへ統合させる
def open(window, title):

    # 検索
    def btn1_click():
        try:
            mes.delete(0, tk.END)
            mes.insert(0, "検索処理中です")
            code = tb_1.get()
            df = function.df_read_sql_con(table_name, "", "main")
            if code != "":
                df = df[(df['parts_no'].str.contains(code, case=False))]
            df = df[col_l].copy()
            df = df.fillna("").sort_values('parts_no', ascending=True)
            function.tk_tree_display(tree, df, None)
            mes.delete(0, tk.END)
            mes.insert(0, "検索処理完了しました")
            function.txt_box_val_del(mes, 2000)
        except Exception as ex:
            function.error_proc(ex)

    # 追加
    def btn2_click():
        def insert(insert_text_l):
            try:
                mes.delete(0, tk.END)
                mes.insert(0, "追加処理中です")
                text_l = []
                for r in insert_text_l:
                    text_l.append(r.get())
                if text_l[0] == '':
                    mes.delete(0, tk.END)
                    mes.insert(0, "エラー　　部品番号が入力されていません")
                    function.txt_box_val_del(mes, 2000)
                    return
                df = function.df_read_sql_con(table_name, "", "main")
                df = df[(df['parts_no'] == str(text_l[0]))]
                if not df.empty:
                    mes.delete(0, tk.END)
                    mes.insert(0, "エラー　　同じ部品番号が存在します")
                    function.txt_box_val_del(mes, 2000)
                    return
                col_l_int = ["number_of_pieces"]
                col_l_float = ["parts_weight"]
                col_l_date = []
                function.tb_sql_insert(table_name, col_l, col_l_int, col_l_float, col_l_date, text_l)
                code = tb_1.get()
                df = function.df_read_sql_con(table_name, "", "main")
                if code != "":
                    df = df[(df['parts_no'].str.contains(code, case=False))]
                df = df[col_l].copy()
                df = df.fillna("").sort_values('parts_no', ascending=True)
                function.tk_tree_display(tree, df, None)
                mes.delete(0, tk.END)
                mes.insert(0, "追加処理完了しました")
                function.txt_box_val_del(mes, 2000)
            except Exception as ex:
                function.error_proc(ex)

        lb_l = l_tree
        time_text_no_l = []
        function.insert_win(window, title, lb_l, time_text_no_l, insert)

    # 情報転記
    def on_select(ev):

        # 参照追加
        def btn11_click(fixes_text_l):
            try:
                mes.delete(0, tk.END)
                mes.insert(0, "参照追加処理中です")
                text_l = []
                for r in fixes_text_l:
                    text_l.append(r.get())
                if text_l[0] == '':
                    mes.delete(0, tk.END)
                    mes.insert(0, "エラー　　部品番号が入力されていません")
                    function.txt_box_val_del(mes, 2000)
                    return
                df = function.df_read_sql_con(table_name, "", "main")
                df = df[(df['parts_no'] == str(text_l[0]))]
                if not df.empty:
                    mes.delete(0, tk.END)
                    mes.insert(0, "すでに同じ内容が存在します")
                    function.txt_box_val_del(mes, 2000)
                    return
                col_l_int = ["number_of_pieces"]
                col_l_float = ["parts_weight"]
                col_l_date = []
                function.tb_sql_insert(table_name, col_l, col_l_int, col_l_float, col_l_date, text_l)
                code = tb_1.get()
                df = function.df_read_sql_con(table_name, "", "main")
                if code != "":
                    df = df[(df['parts_no'].str.contains(code, case=False))]
                df = df[col_l].copy()
                df = df.fillna("").sort_values('parts_no', ascending=True)
                function.tk_tree_display(tree, df, None)
                mes.delete(0, tk.END)
                mes.insert(0, "参照追加処理完了しました")
                function.txt_box_val_del(mes, 2000)
            except Exception as ex:
                function.error_proc(ex)

        # 修正
        def btn12_click(fixes_text_l):
            try:
                mes.delete(0, tk.END)
                mes.insert(0, "修正処理中です")
                text_l = []
                for r in fixes_text_l:
                    text_l.append(r.get())
                if text_l[0] == '':
                    mes.delete(0, tk.END)
                    mes.insert(0, "エラー　　材料コードが入力されていません")
                    return
                if text_l[2] == '':
                    mes.delete(0, tk.END)
                    mes.insert(0, "エラー　　部品番号が入力されていません")
                    return
                col_l_int = ["number_of_pieces"]
                col_l_float = ["parts_weight"]
                col_l_date = []
                col_l_where = {"parts_no": 1}
                val_l_where = [text_l[0]]
                function.tb_sql_update(table_name, col_l, col_l_int, col_l_float, col_l_date,
                                       col_l_where, val_l_where, text_l)
                code = tb_1.get()
                df = function.df_read_sql_con(table_name, "", "main")
                if code != "":
                    df = df[(df['parts_no'].str.contains(code, case=False))]
                df = df[col_l].copy()
                df = df.fillna("").sort_values('parts_no', ascending=True)
                function.tk_tree_display(tree, df, None)
                mes.delete(0, tk.END)
                mes.insert(0, "修正処理完了しました")
                function.txt_box_val_del(mes, 2000)
            except Exception as ex:
                function.error_proc(ex)

        # 削除
        def btn13_click(fixes_text_l):
            try:
                mes.delete(0, tk.END)
                mes.insert(0, "削除処理中です")
                ans = messagebox.askyesno('確認', "詳細表示されている情報を削除しますか？")
                if ans is False:
                    mes.delete(0, tk.END)
                    mes.insert(0, "削除処理をキャンセルしました")
                    function.txt_box_val_del(mes, 2000)
                    return
                text_l = []
                for r in fixes_text_l:
                    text_l.append(r.get())
                col_t_where = {"parts_no": 1}
                val_l_where = [text_l[0]]
                function.tb_sql_delete(table_name, col_t_where, val_l_where)
                code = tb_1.get()
                df = function.df_read_sql_con(table_name, "", "main")
                if code != "":
                    df = df[(df['parts_no'].str.contains(code, case=False))]
                df = df[col_l].copy()
                df = df.fillna("").sort_values('parts_no', ascending=True)
                function.tk_tree_display(tree, df, None)
                mes.delete(0, tk.END)
                mes.insert(0, "削除処理完了しました")
                function.txt_box_val_del(mes, 2000)
            except Exception as ex:
                function.error_proc(ex)

        first_val = 0
        list_global = False
        win_global = False
        btn_name_l = ["削除", "参照追加", "修正"]
        btn_l = [btn13_click, btn11_click, btn12_click]
        time_text_no_l = []
        function.fixes_win(window, title, tree, first_val, list_global, win_global, l_tree, btn_name_l, btn_l,
                           time_text_no_l)

    def on_fkey(event):
        if event.keysym == "F12":
            btn1_click()

    table_name = "m_code.outsourcing_order_uni_code"
    col_l = ["parts_no", "material_code", "standard", "destination", "plate_thickness", "width", "length",
             "parts_weight", "number_of_pieces"]
    sub_win, sub_frm = function.sub_win_generate_main(window, title, __file__)
    # 確認画面
    l_tree = ["部品番号", "材料コード", "規格", "搬入先", "板厚", "幅", "長さ", "単重", "取個数"]
    tree = function.tk_tree(sub_frm, l_tree, 10, 50, 540, 1330, None, "D", on_select)
    txt_box_l = [sub_frm, "部品番号", 15, 10, 10, 120, 30, 15, 130, 10, 150, 30]
    tb_1 = function.txt_box(txt_box_l)
    sub_btn1 = ttk.Button(sub_frm, text="検索", width=80, command=btn1_click)
    sub_btn1.place(x=1230, y=10, width=80, height=30, anchor=tk.NW)
    sub_btn2 = ttk.Button(sub_frm, text="追加", width=80, command=btn2_click)
    sub_btn2.place(x=1230, y=610, width=80, height=30, anchor=tk.NW)
    mes = ttk.Entry(sub_frm, font=("", 15))
    mes.place(x=20, y=650, width=1300, height=30, anchor=tk.NW)
    sub_win.bind("<F12>", on_fkey)
