import tkinter as tk
from tkinter import ttk
import datetime
from tkinter import messagebox


import pandas as pd


from program import p_function_list as function


def proc_open(window, title):
    def item_search():
        function.text_entry_display(mes, "検索処理中です")
        text_d = {'mtrl_code': tb_1.get(), 'parts_no': tb_2.get(), 'supplier_code': tb_3.get()}
        sort_d = {'mtrl_code': True}
        df = function.df_read_sql_con(table_name=table_name, text_dct_where=text_d, sort_dct=sort_d,
                                      fillna_execution=True)
        function.tk_tree_display(tree, df, None)
        function.text_entry_display(mes, "検索処理完了です")
        function.txt_box_val_del(mes, 5000)

    def item_ins():
        def insert(insert_text_l):
            function.text_entry_display(mes, "追加処理中です")
            text_l = []
            for r in insert_text_l:
                text_l.append(r.get())
            if text_l[0] == '':
                function.text_entry_display(mes, "エラー　　材料コードが入力されていません")
                return
            if text_l[2] == '':
                function.text_entry_display(mes, "エラー　　部品番号が入力されていません")
                return
            if text_l[3] == '':
                function.text_entry_display(mes, "エラー　　仕入先コードが入力されていません")
                return
            if text_l[4] == '':
                function.text_entry_display(mes, "エラー　　板厚が入力されていません")
                return
            if text_l[5] == '':
                function.text_entry_display(mes, "エラー　　巾が入力されていません")
                return
            if text_l[6] == '':
                function.text_entry_display(mes, "エラー　　長さが入力されていません")
                return
            if text_l[10] == '' and text_l[11] == "" and text_l[12] == "":
                function.text_entry_display(mes, "エラー　　ワークセンタ、又は払出先・請求先が入力されていません")
                return
            if text_l[14] == '':
                function.text_entry_display(mes, "エラー　　新材単価が入力されていませんん")
                return
            if text_l[15] == '':
                function.text_entry_display(mes, "エラー　　支給区分が入力されていません")
                return
            item = tree.focus()
            if item == "":
                text_dct_where = {"mtrl_code": text_l[0], 'parts_no': text_l[2], 'thickness': text_l[4],
                                  'width': text_l[5], 'length': text_l[6]}
                df = function.df_read_sql_con(table_name=table_name, text_dct_where=text_dct_where, row_count=False)
                if not df.empty:
                    function.text_entry_display(mes, "同じ内容がすでに存在しますので追加できません")
                    return
                search_d = None
            else:
                values = tree.item(item, "values")
                values = list(values)
                search_d = {"mtrl_code": values[0], 'parts_no': values[2], 'thickness': values[4],
                            'width': values[5], 'length': values[6]}
            text_d = {"mtrl_code": text_l[0], "pipe_code": text_l[1], "parts_no": text_l[2], "supplier_code": text_l[3],
                      "thickness": text_l[4], "width": text_l[5], "length": text_l[6], "parts_no_colour": text_l[7],
                      "parts_no_procedure": text_l[8], "adjustment_money": text_l[9], "wc": text_l[10],
                      "billing_address": text_l[11], "payment_destination": text_l[12], "destination_ms": text_l[13],
                      "new_material_price": text_l[14], "provision_division": text_l[15], "shipping_price": text_l[16],
                      "construction_no_klx": text_l[17], "mill_symbol": text_l[18], "remarks": text_l[19]}
            try:
                function.text_executor(table_name=table_name, insert_text_dct=text_d, search_columns_dct=search_d)
            except Exception as ex:
                ans = function.error_proc(contents=str(ex), er_code="ER004", end_process="return")
                mes.delete(0, tk.END)
                mes.insert(0, "システムエラーが発生しました")
                if ans == "NG":
                    return
            item_search()
            function.text_entry_display(mes, "追加処理完了しました")
            function.txt_box_val_del(mes, 5000)

        time_text_no_l = []
        function.insert_win(window, title, l_tree, time_text_no_l, insert)

    def item_del():
        function.text_entry_display(mes, "削除処理中です")
        mes_txt = "選択されている項目を削除しますが、よろしいですか？"
        c_name_l = ["mtrl_code", "parts_no", "thickness", "width", "length"]
        val_l = [0, 2, 4, 5, 6]
        ans = function.tree_item_del(mes_txt, table_name, c_name_l, val_l, tree)
        if ans != "OK":
            mes.delete(0, tk.END)
            mes.insert(0, ans)
            return
        item_search()
        function.text_entry_display(mes, "削除完了しました")
        function.txt_box_val_del(mes, 5000)

    def price_update():
        function.text_entry_display(mes, "単価一括更新処理中です")
        mes_txt = "登録されている明細の新材単価（払出単価）を一括更新してもよろしいですか？"
        answer = messagebox.askyesno("確認", mes_txt)
        if answer is False:
            function.text_entry_display(mes, "処理をキャンセルしました")
            function.txt_box_val_del(mes, 5000)
            return
        col_l_up = 'mtrl_code, new_material_price'
        df = function.df_read_sql_con(table_name=table_name, columns=col_l_up, row_count=False)
        df_price = function.df_read_sql_con(table_name=table_name_price, columns=col_l_price, database="kics",
                                            row_count=False)
        df_price.columns = ['mtrl_code', 'start', 'end', 'new_material_price']
        df_price = df_price.applymap(lambda x: x.strip() if isinstance(x, str) else x)
        df_price["start"] = pd.to_datetime(df_price['start'], format="%Y%m%d").dt.date
        df_price['end'] = df_price['end'].str.replace('29991231', '21001231')
        df_price['end'] = pd.to_datetime(df_price['end'], format="%Y%m%d").dt.date
        dt = datetime.date.today()
        df_price = df_price[(df_price['start'] <= dt) & (df_price['end'] >= dt)]
        df_price = df_price[df_price['mtrl_code'].isin(df['mtrl_code'])]
        del df
        df_price = df_price[['mtrl_code', 'new_material_price']].copy()
        search_l = ['mtrl_code']
        update_l = ['new_material_price']
        float_l = ['new_material_price']
        ans = function.df_bulk_executor(df=df_price, table_name=table_name, proc_type="update", up_search_columns=search_l,
                                        update_columns=update_l, col_lst_float=float_l)
        if ans == "NG":
            return
        item_search()
        function.text_entry_display(mes, "単価一括更新処理完了です")
        function.txt_box_val_del(mes, 5000)

    def tree_select(ev):
        def fix_start(fixes_text_l):
            function.text_entry_display(mes, "内容修正中です")
            text_l = []
            for r in fixes_text_l:
                text_l.append(r.get())
            item = tree.focus()
            if item == "":
                function.text_entry_display(mes, "修正対象が選択されていません")
                function.txt_box_val_del(mes, 5000)
                return
            values = tree.item(item, "values")
            text_d = {"mtrl_code": text_l[0], "pipe_code": text_l[1], "parts_no": text_l[2], "supplier_code": text_l[3],
                      "thickness": text_l[4], "width": text_l[5], "length": text_l[6], "parts_no_colour": text_l[7],
                      "parts_no_procedure": text_l[8], "adjustment_money": text_l[9], "wc": text_l[10],
                      "billing_address": text_l[11], "payment_destination": text_l[12], "destination_ms": text_l[13],
                      "new_material_price": text_l[14], "provision_division": text_l[15], "shipping_price": text_l[16],
                      "construction_no_klx": text_l[17], "mill_symbol": text_l[18], "remarks": text_l[19]}
            search_d = {"mtrl_code": values[0], 'parts_no': values[2], 'thickness': values[4], 'width': values[5],
                        'length': values[6]}
            try:
                function.text_executor(table_name=table_name, insert_text_dct=text_d, search_columns_dct=search_d)
            except Exception as ex:
                ans = function.error_proc(contents=str(ex), er_code="ER004", end_process="return")
                mes.delete(0, tk.END)
                mes.insert(0, "システムエラーが発生しました")
                if ans == "NG":
                    return
            item_search()
            function.text_entry_display(mes, "内容修正完了です")
            function.txt_box_val_del(mes, 5000)

        first_val_del = 0
        list_global = False
        win_global = False
        btn_name_l = ["修正"]
        btn_l = [fix_start]
        time_text_no_l = []
        function.fixes_win(window, title, tree, first_val_del, list_global, win_global, l_tree, btn_name_l,
                           btn_l, time_text_no_l)

    def on_fkey(event):
        if event.keysym == "F12":
            item_search()

    table_name = "m_basic_unit.mtrl_claim_info_kics"
    table_name_price = 'KICS01_PROD.M_MTRL_UNIT'
    col_l = 'mtrl_code, pipe_code, parts_no, supplier_code, thickness, width, length, parts_no_colour, parts_no_procedure, '
    col_l += 'parts_no_procedure, adjustment_money, wc, billing_address, payment_destination, destination_ms, new_material_price, '
    col_l += 'provision_division, shipping_price, construction_no_klx, mill_symbol, remarks'
    col_l_price = 'MTRL_CD, APP_STA_YMD, APP_END_YMD, TRPT_MTRL_WGT_UNIT_STK_IN'
    sub_win, sub_frm = function.sub_win_generate_main(window, title, __file__)
    l_tree = ["材料コード", "パイプ用コード", "部品番号", "仕入先コード", "板厚", "巾", "長さ", "部品番号_色", "部品番号_手順",
              "調整金", "ワークセンタ", "払出先", "請求先", "MS搬入先", "新材単価", "支給区分", "運送単価", "工事番号",
              "ミル記号", "備考"]
    x = 10
    y = 50
    height = 540
    width = 1330
    bind = "D"
    btn = tree_select
    tree = function.tk_tree(window=sub_frm, tree_lst=l_tree, x=x, y=y, height=height, width=width,
                            bind=bind, btn=btn)
    txt_box_l = [sub_frm, "材料コード", 15, 10, 10, 90, 30, 15, 110, 10, 100, 30]
    tb_1 = function.txt_box(txt_box_l)
    txt_box_l = [sub_frm, "部品番号", 15, 230, 10, 90, 30, 15, 330, 10, 150, 30]
    tb_2 = function.txt_box(txt_box_l)
    txt_box_l = [sub_frm, "仕入先コード", 15, 500, 10, 120, 30, 15, 630, 10, 80, 30]
    tb_3 = function.txt_box(txt_box_l)
    sub_btn1 = ttk.Button(sub_frm, text="検索", width=60, command=item_search)
    sub_btn1.place(x=1250, y=10, width=60, height=30, anchor=tk.NW)
    sub_btn2 = ttk.Button(sub_frm, text="削除", width=60, command=item_del)
    sub_btn2.place(x=20, y=610, width=60, height=30, anchor=tk.NW)
    sub_btn3 = ttk.Button(sub_frm, text="追加", width=60, command=item_ins)
    sub_btn3.place(x=1180, y=610, width=60, height=30, anchor=tk.NW)
    sub_btn4 = ttk.Button(sub_frm, text="単価更新", width=60, command=price_update)
    sub_btn4.place(x=1250, y=610, width=60, height=30, anchor=tk.NW)
    mes = ttk.Entry(sub_frm, font=("", 15))
    mes.place(x=20, y=650, width=1300, height=30, anchor=tk.NW)
    sub_win.bind("<F12>", on_fkey)
