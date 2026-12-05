import tkinter as tk
from tkinter import ttk
from tkinter import messagebox


import psycopg2


from program import p_function_list as function

# テーブルから作り直し（総合的に作成する）programへ新規作成
def open(window, title):
    # DB接続
    pram = function.db_conn()

    # 検索
    def btn1_click():
        try:
            mes.delete(0, tk.END)
            mes.insert(0, "検索処理中です")
            code = tb_1.get()
            df = function.df_read_sql(table_name, "", "main")
            if code != "":
                df = df[(df['suppliers_code'].str.contains(code))]
            df = df.fillna("")
            function.tk_tree_display(tree, df, None)
            mes.delete(0, tk.END)
            mes.insert(0, "検索処理が完了しました")
            function.txt_box_val_del(mes, 2000)
        except Exception as ex:
            function.error_proc(ex)

    # 追加
    def btn2_click():
        # 追加処理
        def ins_start():
            mes.delete(0, tk.END)
            mes.insert(0, "追加処理中です")
            if tb_l_ins[0].get() == '':
                mes.delete(0, tk.END)
                mes.insert(0, "エラー　　取引先コードが入力されていません")
                function.txt_box_val_del(mes, 2000)
                return
            df = function.df_read_sql(table_name, "", "main")
            df = df[(df['suppliers_code'] == str(tb_l_ins[0].get()))]
            if not df.empty:
                mes.delete(0, tk.END)
                mes.insert(0, "エラー　　同じ情報がすでにあります")
                function.txt_box_val_del(mes, 2000)
                return
            text_l = []
            for i, r in enumerate(tb_l_ins):
                if i == 0 or i == 1 or i == 3 or i == 10:
                    text_l.append(r.get())
                elif i == 2 or i == 9:
                    text_l.append(float(r.get()))
                elif i == 4 or i == 5 or i == 6 or i == 7 or i == 8 or i == 11 or i == 12 or i == 13 or i == 16 or i == 17 or i == 18 or i == 19:
                    if r.get():
                        text_l.append(int(1))
                    else:
                        text_l.append(int(0))
                elif i == 14:
                    if tb_l_ins[i].get():
                        text_l.append(int(1))
                    else:
                        if tb_l_ins[i + 1].get():
                            text_l.append(int(2))
                        else:
                            text_l.append(int(0))
            col_l_int = []
            col_l_float = []
            col_l_date = []
            function.tb_sql_insert(table_name, col_l, col_l_int, col_l_float, col_l_date, text_l)
            code = tb_1.get()
            df = function.df_read_sql(table_name, "", "main")
            if code != "":
                df = df[(df['suppliers_code'].str.contains(code))]
            df = df.fillna("")
            function.tk_tree_display(tree, df, None)
            sub_win.destroy()
            mes.delete(0, tk.END)
            mes.insert(0, "追加処理完了しました")
            function.txt_box_val_del(mes, 2000)

        sub_win, sub_frm = function.sub_win_generate_main(window, title, __file__)
        tb_l_ins, ck_l, ck_1, ck_2 = window_generate(sub_frm)
        sub_btn1 = ttk.Button(sub_frm, text="追加", width=100, command=ins_start)
        sub_btn1.place(x=1230, y=550, width=80, height=30, anchor=tk.NW)

    # 情報転記
    def on_select(ev):
        # 参照追加
        def btn11_click():
            try:
                mes.delete(0, tk.END)
                mes.insert(0, "追加処理中です")
                if tb_l[0].get() == '':
                    mes.delete(0, tk.END)
                    mes.insert(0, "エラー　　取引先コードが入力されていません")
                    function.txt_box_val_del(mes, 2000)
                    return
                df = function.df_read_sql(table_name, "", "main")
                df = df[(df['suppliers_code'] == str(tb_l[0].get()))]
                if not df.empty:
                    mes.delete(0, tk.END)
                    mes.insert(0, "エラー　　同じ情報がすでにあります")
                    function.txt_box_val_del(mes, 2000)
                    return
                text_l = []
                for i, r in enumerate(tb_l):
                    if i == 0 or i == 1 or i == 3 or i == 10:
                        text_l.append(r.get())
                    elif i == 2 or i == 9:
                        text_l.append(float(r.get()))
                    elif i == 4 or i == 5 or i == 6 or i == 7 or i == 8 or i == 11 or i == 12 or i == 13 or i == 16 or i == 17 or i == 18 or i == 19:
                        if r.get():
                            text_l.append(int(1))
                        else:
                            text_l.append(int(0))
                    elif i == 14:
                        if tb_l[i].get():
                            text_l.append(int(1))
                        else:
                            if tb_l[i + 1].get():
                                text_l.append(int(2))
                            else:
                                text_l.append(int(0))
                col_l_int = []
                col_l_float = []
                col_l_date = []
                function.tb_sql_insert(table_name, col_l, col_l_int, col_l_float, col_l_date, text_l)
                code = tb_1.get()
                df = function.df_read_sql(table_name, "", "main")
                if code != "":
                    df = df[(df['suppliers_code'].str.contains(code))]
                df = df.fillna("")
                function.tk_tree_display(tree, df, None)
                sub_win.destroy()
                mes.delete(0, tk.END)
                mes.insert(0, "追加処理完了しました")
                function.txt_box_val_del(mes, 2000)
            except Exception as ex:
                function.error_proc(ex)

        # 修正
        def btn12_click():
            try:
                mes.delete(0, tk.END)
                mes.insert(0, "修正処理中です")
                PGDB = psycopg2.connect(pram["sql"])
                Cur = PGDB.cursor()
                item = tree.focus()
                values = tree.item(item, "values")
                id = values[0]
                try:
                    n = 0
                    ans = ""
                    for i, r in enumerate(tb_l):
                        if col_l[n] == "tax_iron" or col_l[n] == "tax_alm":
                            if r.get() != "":
                                Cur.execute(
                                    f'update m_code.scrap_difference_output set {col_l[n]} = %s where suppliers_code = %s;',
                                    (float(r.get()), id,))
                                n += 1
                            else:
                                Cur.execute(
                                    f'update m_code.scrap_difference_output set {col_l[i]} = %s where suppliers_code = %s;',
                                    (None, id,))
                                n += 1
                        elif col_l[n] == "invoice_iron" or col_l[n] == "invoice_list_iron" or col_l[
                            n] == "difference_list_iron" or col_l[n] == "standard_price_iron" or col_l[
                            n] == "difference_totalling_iron" or col_l[n] == "invoice_alm" or col_l[
                            n] == "invoice_list_alm" or col_l[n] == "difference_list_alm" or col_l[
                            n] == "difference_totalling_alm" or col_l[n] == "paid_send" or col_l[
                            n] == "liquidation_iron" or col_l[n] == "liquidation_alm":
                            if r.get() is True:
                                Cur.execute(
                                    f'update m_code.scrap_difference_output set {col_l[n]} = %s where suppliers_code = %s;',
                                    (int(1), id,))
                                n += 1
                            else:
                                Cur.execute(
                                    f'update m_code.scrap_difference_output set {col_l[n]} = %s where suppliers_code = %s;',
                                    (int(0), id,))
                                n += 1
                        elif col_l[n] == "standard_price_alm":
                            if i == 14:
                                if r.get() is True:
                                    ans = r.get()
                                    Cur.execute(
                                        f'update m_code.scrap_difference_output set {col_l[n]} = %s where suppliers_code = %s;',
                                        (int(1), id,))
                                else:
                                    ans = r.get()
                                    Cur.execute(
                                        f'update m_code.scrap_difference_output set {col_l[n]} = %s where suppliers_code = %s;',
                                        (int(0), id,))
                            elif n == 14:
                                if ans is True:
                                    n += 1
                                    continue
                                elif ans is False:
                                    if r.get() is True:
                                        Cur.execute(
                                            f'update m_code.scrap_difference_output set {col_l[n]} = %s where suppliers_code = %s;',
                                            (int(2), id,))
                                        n += 1
                                    else:
                                        Cur.execute(
                                            f'update m_code.scrap_difference_output set {col_l[n]} = %s where suppliers_code = %s;',
                                            (int(0), id,))
                                        n += 1
                        else:
                            Cur.execute(
                                f'update m_code.scrap_difference_output set {col_l[n]} = %s where suppliers_code = %s;',
                                (r.get(), id,))
                            n += 1
                    PGDB.commit()
                except Exception as ex:
                    Cur.close()
                    PGDB.close()
                    mes.delete(0, tk.END)
                    mes.insert(0, "エラー　　修正した内容を確認してください")
                    function.txt_box_val_del(mes, 2000)
                    return
                Cur.close()
                PGDB.close()
                code = tb_1.get()
                df = function.df_read_sql(table_name, "", "main")
                if code != "":
                    df = df[(df['suppliers_code'].str.contains(code))]
                df = df.fillna("")
                function.tk_tree_display(tree, df, None)
                sub_win.destroy()
                mes.delete(0, tk.END)
                mes.insert(0, "修正処理完了しました")
                function.txt_box_val_del(mes, 2000)
            except Exception as ex:
                function.error_proc(ex)

        # 削除
        def btn13_click():
            try:
                mes.delete(0, tk.END)
                mes.insert(0, "削除処理中です")
                ans = messagebox.askyesno('確認', "詳細表示されている情報を削除しますか？")
                if ans is False:
                    mes.delete(0, tk.END)
                    mes.insert(0, "削除処理をキャンセルしました")
                    function.txt_box_val_del(mes, 2000)
                    return
                col_t_where = {"suppliers_code": 1}
                val_l_where = [tb_l[0].get()]
                function.tb_sql_delete(table_name, col_t_where, val_l_where)
                code = tb_1.get()
                df = function.df_read_sql(table_name, "", "main")
                if code != "":
                    df = df[(df['suppliers_code'].str.contains(code))]
                df = df.fillna("")
                function.tk_tree_display(tree, df, None)
                sub_win.destroy()
                mes.delete(0, tk.END)
                mes.insert(0, "削除処理完了しました")
                function.txt_box_val_del(mes, 2000)
            except Exception as ex:
                function.error_proc(ex)

        sub_win, sub_frm = function.sub_win_generate_main(window, title, __file__)
        tb_l, ck_l, ck_1, ck_2 = window_generate(sub_frm)
        sub_btn1 = ttk.Button(sub_frm, text="追加", width=100, command=btn11_click)
        sub_btn1.place(x=1230, y=550, width=80, height=30, anchor=tk.NW)
        sub_btn2 = ttk.Button(sub_frm, text="修正", width=100, command=btn12_click)
        sub_btn2.place(x=1230, y=600, width=80, height=30, anchor=tk.NW)
        sub_btn4 = ttk.Button(sub_frm, text="削除", width=100, command=btn13_click)
        sub_btn4.place(x=1230, y=650, width=80, height=30, anchor=tk.NW)
        item = tree.focus()
        if item == "":
            return
        values = tree.item(item, "values")
        values = list(values)
        # 値をテキストボックスにセット
        n = 0
        for i, r in enumerate(values):
            if i == 0 or i == 1 or i == 2 or i == 3 or i == 9 or i == 10:
                tb_l[i].delete(0, tk.END)
                tb_l[i].insert(0, str(r))
            else:
                if i == 14:
                    if int(float(r)) == 0:
                        ck_1.deselect()
                        ck_2.deselect()
                    elif int(float(r)) == 1:
                        ck_1.select()
                        ck_2.deselect()
                    elif int(float(r)) == 2:
                        ck_1.deselect()
                        ck_2.select()
                else:
                    if int(float(r)) == 0:
                        ck_l[n].deselect()
                        n += 1
                    elif int(float(r)) == 1:
                        ck_l[n].select()
                        n += 1
        global saved_selection
        saved_selection = tree.selection()

    # 画面構成
    def window_generate(frm):
        tb_l = []
        ck_l = []
        lb_l_1 = ["取引先CD", "取引先名称", "消費税_鉄", "請求先区分_鉄", "請求書出力_鉄", "請求書明細出力_鉄",
                  "額差リスト出力_鉄",
                  "基準単価送付ST_鉄", "額差集計出力_鉄", "消費税_アルミ", "請求書区分_アルミ", "請求書出力_アルミ",
                  "請求書明細出力_アルミ",
                  "額差リスト出力_アルミ", "基準単価送付ST_アルミ", "額差集計出力_アルミ", "有償材送信"]
        lb_l_2 = ["スクラップ差額清算リスト_鉄", "スクラップ差額精算リスト_アルミ"]
        y = 0
        for i, i1 in enumerate(lb_l_1):
            lb_1 = ttk.Label(frm, text=i1, font=("", 12))
            lb_1.place(x=10, y=10 + y, width=190, height=30, anchor=tk.NW)
            if i == 0 or i == 1 or i == 2 or i == 3 or i == 9 or i == 10:
                tb_1 = ttk.Entry(frm, font=("", 15))
                tb_1.place(x=200, y=10 + y, width=200, height=30, anchor=tk.NW)
                tb_l.append(tb_1)
            else:
                if i == 14:
                    bln1 = tk.BooleanVar(master=frm)
                    ck_1 = tk.Checkbutton(frm, text="有効_1", variable=bln1, font=("", 15))
                    ck_1.place(x=200, y=10 + y, width=100, height=30, anchor=tk.NW)
                    tb_l.append(bln1)
                    bln2 = tk.BooleanVar(master=frm)
                    ck_2 = tk.Checkbutton(frm, text="有効_2", variable=bln2, font=("", 15))
                    ck_2.place(x=300, y=10 + y, width=100, height=30, anchor=tk.NW)
                    tb_l.append(bln2)
                else:
                    bln3 = tk.BooleanVar(master=frm)
                    ck_3 = tk.Checkbutton(frm, text="有効_1", variable=bln3, font=("", 15))
                    ck_3.place(x=200, y=10 + y, width=200, height=30, anchor=tk.NW)
                    tb_l.append(bln3)
                    ck_l.append(ck_3)
            y += 40
        y = 0
        for i, i2 in enumerate(lb_l_2):
            if i == 0 or i == 1:
                lb_2 = ttk.Label(frm, text=i2, font=("", 8))
            else:
                lb_2 = ttk.Label(frm, text=i2, font=("", 15))
            lb_2.place(x=400, y=10 + y, width=150, height=30, anchor=tk.NW)
            bln4 = tk.BooleanVar(master=frm)
            ck_4 = tk.Checkbutton(frm, text="有効_1", variable=bln4, font=("", 15))
            ck_4.place(x=560, y=10 + y, width=200, height=30, anchor=tk.NW)
            tb_l.append(bln4)
            ck_l.append(ck_4)
            y += 40
        return tb_l, ck_l, ck_1, ck_2

    def on_fkey(event):
        if event.keysym == "F12":
            btn1_click()

    table_name = 'm_code.scrap_difference_output'
    col_l = ["suppliers_code", "suppliers_name", "tax_iron", "claim_division_iron", "invoice_iron",
             "invoice_list_iron", "difference_list_iron", "standard_price_iron", "difference_totalling_iron",
             "tax_alm", "claim_division_alm", "invoice_alm", "invoice_list_alm", "difference_list_alm",
             "standard_price_alm", "difference_totalling_alm", "paid_send", "liquidation_iron",
             "liquidation_alm"]
    sub_win, sub_frm = function.sub_win_generate_main(window, title, __file__)
    l_tree = ["取引先CD", "取引先名称", "消費税_鉄", "請求先区分_鉄", "請求書出力_鉄", "請求書明細出力_鉄", "額差リスト出力_鉄",
              "基準単価送付ST_鉄", "額差集計出力_鉄", "消費税_アルミ", "請求書区分_アルミ", "請求書出力_アルミ", "請求書明細出力_アルミ",
              "額差リスト出力_アルミ", "基準単価送付ST_アルミ", "額差集計出力_アルミ", "有償材送信", "スクラップ差額清算リスト_鉄",
              "スクラップ差額清算リスト_アルミ"]
    df = function.df_read_sql(table_name, "", "main")
    df = df.sort_values(by=['suppliers_code'], ascending=[True])
    tree = function.tk_tree(sub_frm, l_tree, 10, 50, 580, 1330, df, "D", on_select)
    txt_box_l = [sub_frm, "取引先コード", 15, 10, 10, 120, 30, 15, 130, 10, 100, 30]
    tb_1 = function.txt_box(txt_box_l)
    sub_btn1 = ttk.Button(sub_frm, text="検索", width=100, command=btn1_click)
    sub_btn1.place(x=1220, y=10, width=80, height=30, anchor=tk.NW)
    sub_btn2 = ttk.Button(sub_frm, text="追加", width=100, command=btn2_click)
    sub_btn2.place(x=1230, y=550, width=80, height=30, anchor=tk.NW)
    mes = ttk.Entry(sub_frm, font=("", 15))
    mes.place(x=20, y=650, width=1300, height=30, anchor=tk.NW)
    sub_win.bind("<F12>", on_fkey)
