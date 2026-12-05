import tkinter as tk
from tkinter import ttk
from tkinter import messagebox


from program import p_function_list as function


def open(window, title):
    # 検索
    def btn1_click():
        try:
            mes.delete(0, tk.END)
            mes.insert(0, "検索処理中です")
            code = tb_1.get()
            df = function.df_read_sql_con(table_name, "", "main")
            if code != "":
                df = df[(df['material_code'].str.contains(code, case=False))]
            df = df[col_l].copy()
            df = df.fillna("").sort_values('material_code', ascending=True)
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
                    mes.insert(0, "エラー　　材料コードが入力されていません")
                    function.txt_box_val_del(mes, 2000)
                    return
                col_l_int = []
                col_l_float = ["unit_price_po", "unit_price_ar"]
                col_l_date = []
                function.tb_sql_insert(table_name, col_l, col_l_int, col_l_float, col_l_date, text_l)
                code = tb_1.get()
                df = function.df_read_sql_con(table_name, "", "main")
                if code != "":
                    df = df[(df['material_code'].str.contains(code, case=False))]
                df = df[col_l].copy()
                df = df.fillna("").sort_values('material_code', ascending=True)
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
                    mes.insert(0, "エラー　　材料コードが入力されていません")
                    function.txt_box_val_del(mes, 2000)
                    return
                df = function.df_read_sql_con(table_name, "", "main")
                df = df[(df['material_code'] == str(text_l[0]))]
                if not df.empty:
                    mes.delete(0, tk.END)
                    mes.insert(0, "すでに同じ内容が存在します")
                    function.txt_box_val_del(mes, 2000)
                    return
                col_l_int = []
                col_l_float = ["unit_price_po", "unit_price_ar"]
                col_l_date = []
                function.tb_sql_insert(table_name, col_l, col_l_int, col_l_float, col_l_date, text_l)
                code = tb_1.get()
                df = function.df_read_sql_con(table_name, "", "main")
                if code != "":
                    df = df[(df['material_code'].str.contains(code))]
                df = df[col_l].copy()
                df = df.fillna("").sort_values('material_code', ascending=True)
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
                col_l_int = []
                col_l_float = ["unit_price_po", "unit_price_ar"]
                col_l_date = []
                col_l_where = {"material_code": 1}
                val_l_where = [text_l[0]]
                function.tb_sql_update(table_name, col_l, col_l_int, col_l_float, col_l_date,
                                       col_l_where, val_l_where, text_l)
                code = tb_1.get()
                df = function.df_read_sql_con(table_name, "", "main")
                if code != "":
                    df = df[(df['material_code'].str.contains(code))]
                df = df[col_l].copy()
                df = df.fillna("").sort_values('material_code', ascending=True)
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
                col_t_where = {"material_code": 1}
                val_l_where = [text_l[0]]
                function.tb_sql_delete(table_name, col_t_where, val_l_where)
                code = tb_1.get()
                df = function.df_read_sql_con(table_name, "", "main")
                if code != "":
                    df = df[(df['material_code'].str.contains(code))]
                df = df[col_l].copy()
                df = df.fillna("").sort_values('material_code', ascending=True)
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

    table_name = "m_code.material_information_str"
    col_l = ["material_code", "material_code_str", "company_id", "department", "unit_price_po",
             "unit_price_ar", "currency", "purchase_po", "payment_po", "payment_department_po",
             "transfer_type_po", "accounts_payable_po", "transaction_type_po", "client_ar",
             "billing_address_ar", "accounts_receivable_ar", "transaction_type_ar",
             "claim_standard_ar", "construction_no_ar"]
    sub_win, sub_frm = function.sub_win_generate_main(window, title, __file__)
    l_tree = ["材料コード", "材料コード_STR", "会社ID_共通", "部門_共通", "仕入単価", "払出単価", "通貨_共通",
              "仕入先_買掛", "支払先_買掛", "支払部門_買掛", "振替タイプ_買掛", "買掛タイプ_買掛", "買掛取引タイプ_買掛",
              "顧客_売掛", "請求先_売掛", "売掛タイプ_売掛", "売掛取引タイプ_売掛", "請求基準_売掛", "工事No_売掛"]
    tree = function.tk_tree(sub_frm, l_tree, 10, 50, 540, 1330, None, "D", on_select)
    txt_box_l = [sub_frm, "材料コード", 15, 10, 10, 120, 30, 15, 130, 10, 100, 30]
    tb_1 = function.txt_box(txt_box_l)
    sub_btn1 = ttk.Button(sub_frm, text="検索", width=100, command=btn1_click)
    sub_btn1.place(x=1220, y=10, width=80, height=30, anchor=tk.NW)
    sub_btn2 = ttk.Button(sub_frm, text="追加", width=100, command=btn2_click)
    sub_btn2.place(x=1220, y=610, width=80, height=30, anchor=tk.NW)
    mes = ttk.Entry(sub_frm, font=("", 15))
    mes.place(x=20, y=650, width=1300, height=30, anchor=tk.NW)
