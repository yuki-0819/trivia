import datetime
import tkinter as tk
from tkinter import ttk
import getpass


from program import p_function_list as function


def open(window, title):

    # 検索
    def btn1_click():
        try:
            mes.delete(0, tk.END)
            mes.insert(0, "検索処理中です")
            if tb_1.get() != "":
                s_day = datetime.datetime.strptime(tb_1.get(), '%Y-%m-%d').date()
            else:
                s_day = ""
            if tb_2.get() != "":
                e_day = datetime.datetime.strptime(tb_2.get(), '%Y-%m-%d').date()
            else:
                e_day = ""
            o_no = tb_4.get()
            parts = tb_3.get()
            mtrl = tb_5.get()
            thic = tb_6.get()
            wid = tb_7.get()
            leng = tb_8.get()
            order = tb_9.get()
            maker = tb_10.get()
            maker_name = tb_11.get()
            df_hst = function.df_read_sql_con(table_name, "", "main")
            if s_day != "":
                if e_day != "":
                    df_hst = df_hst[(df_hst['deadline'] >= s_day) & (df_hst['deadline'] <= e_day)]
                else:
                    df_hst = df_hst[(df_hst['deadline'] >= s_day)]
            else:
                if e_day != "":
                    df_hst = df_hst[(df_hst['deadline'] <= e_day)]
            if o_no != "":
                df_hst = df_hst[(df_hst['material_code'].str.contains(o_no, case=False))]
            if parts != "":
                df_hst = df_hst[(df_hst['parts_no'].str.contains(parts, case=False))]
            if mtrl != "":
                df_hst = df_hst[(df_hst['mtrl_standard'].str.contains(mtrl, case=False))]
            if thic != "":
                df_hst = df_hst[(df_hst['thickness'] == thic)]
            if wid != "":
                df_hst = df_hst[(df_hst['width'] == wid)]
            if leng != "":
                df_hst = df_hst[(df_hst['length'] == leng)]
            if order != "":
                df_hst = df_hst[(df_hst['orderer'].str.contains(order))]
            if maker != "":
                df_hst = df_hst[(df_hst['address'].str.contains(maker))]
            if maker_name != "":
                df_hst = df_hst[(df_hst['destination_name'].str.contains(maker_name))]
            df_hst = df_hst[col_l].copy()
            df_hst = df_hst.sort_values(by=['material_code', 'deadline'], ascending=[True, True])
            df_hst = df_hst.fillna("")
            function.tk_tree_display(tree, df_hst, None)
            mes.delete(0, tk.END)
            mes.insert(0, "検索完了です")
            function.txt_box_val_del(mes, 2000)
        except Exception as ex:
            function.error_proc(ex)

    # エクスポート
    def btn2_click():
        try:
            mes.delete(0, tk.END)
            mes.insert(0, "出力処理中です")
            if tb_1.get() != "":
                s_day = datetime.datetime.strptime(tb_1.get(), '%Y-%m-%d').date()
            else:
                s_day = ""
            if tb_2.get() != "":
                e_day = datetime.datetime.strptime(tb_2.get(), '%Y-%m-%d').date()
            else:
                e_day = ""
            o_no = tb_4.get()
            parts = tb_3.get()
            mtrl = tb_5.get()
            thic = tb_6.get()
            wid = tb_7.get()
            leng = tb_8.get()
            order = tb_9.get()
            maker = tb_10.get()
            maker_name = tb_11.get()
            df_hst = function.df_read_sql_con(table_name, "", "main")
            if s_day != "":
                if e_day != "":
                    df_hst = df_hst[(df_hst['deadline'] >= s_day) & (df_hst['deadline'] <= e_day)]
                else:
                    df_hst = df_hst[(df_hst['deadline'] >= s_day)]
            else:
                if e_day != "":
                    df_hst = df_hst[(df_hst['deadline'] <= e_day)]
            if o_no != "":
                df_hst = df_hst[(df_hst['material_code'].str.contains(o_no, case=False))]
            if parts != "":
                df_hst = df_hst[(df_hst['parts_no'].str.contains(parts, case=False))]
            if mtrl != "":
                df_hst = df_hst[(df_hst['mtrl_standard'].str.contains(mtrl, case=False))]
            if thic != "":
                df_hst = df_hst[(df_hst['thickness'] == thic)]
            if wid != "":
                df_hst = df_hst[(df_hst['width'] == wid)]
            if leng != "":
                df_hst = df_hst[(df_hst['length'] == leng)]
            if order != "":
                df_hst = df_hst[(df_hst['orderer'].str.contains(order))]
            if maker != "":
                df_hst = df_hst[(df_hst['address'].str.contains(maker))]
            if maker_name != "":
                df_hst = df_hst[(df_hst['destination_name'].str.contains(maker_name))]
            df_hst = df_hst[col_l].copy()
            df_hst = df_hst.sort_values(by=['material_code', 'deadline'], ascending=[True, True])
            df_hst = df_hst.fillna("")
            df_hst = df_hst.drop(columns=['id'], axis=1)
            col = ["注文番号", "材料コード", "部品番号", "材料分類", "材質", "板厚", "巾", "長さ", "注文元",
                   "納品先名", "納品先コード", "納期", "数量", "単位", "通い箱ログイン先", "宛先_御中",
                   "宛先名", "備考_MS", "備考", "処理者", "処理日"]
            function.excel_output_1(df_hst, col, "材料追加要求履歴")
            mes.delete(0, tk.END)
            mes.insert(0, "出力完了しました")
            function.txt_box_val_del(mes, 2000)
        except Exception as ex:
            function.error_proc(ex)

    # 削除
    def btn3_click():
        mes_txt = "選択している項目を削除しますか？"
        c_name_l = ["id"]
        val_l = [0]
        function.tree_item_del(mes_txt, table_name, c_name_l, val_l, tree, mes)
        if tb_1.get() != "":
            s_day = datetime.datetime.strptime(tb_1.get(), '%Y-%m-%d').date()
        else:
            s_day = ""
        if tb_2.get() != "":
            e_day = datetime.datetime.strptime(tb_2.get(), '%Y-%m-%d').date()
        else:
            e_day = ""
        o_no = tb_4.get()
        parts = tb_3.get()
        mtrl = tb_5.get()
        thic = tb_6.get()
        wid = tb_7.get()
        leng = tb_8.get()
        order = tb_9.get()
        maker = tb_10.get()
        maker_name = tb_11.get()
        df_hst = function.df_read_sql_con(table_name, "", "main")
        if s_day != "":
            if e_day != "":
                df_hst = df_hst[(df_hst['deadline'] >= s_day) & (df_hst['deadline'] <= e_day)]
            else:
                df_hst = df_hst[(df_hst['deadline'] >= s_day)]
        else:
            if e_day != "":
                df_hst = df_hst[(df_hst['deadline'] <= e_day)]
        if o_no != "":
            df_hst = df_hst[(df_hst['material_code'].str.contains(o_no, case=False))]
        if parts != "":
            df_hst = df_hst[(df_hst['parts_no'].str.contains(parts, case=False))]
        if mtrl != "":
            df_hst = df_hst[(df_hst['mtrl_standard'].str.contains(mtrl, case=False))]
        if thic != "":
            df_hst = df_hst[(df_hst['thickness'] == thic)]
        if wid != "":
            df_hst = df_hst[(df_hst['width'] == wid)]
        if leng != "":
            df_hst = df_hst[(df_hst['length'] == leng)]
        if order != "":
            df_hst = df_hst[(df_hst['orderer'].str.contains(order))]
        if maker != "":
            df_hst = df_hst[(df_hst['address'].str.contains(maker))]
        if maker_name != "":
            df_hst = df_hst[(df_hst['destination_name'].str.contains(maker_name))]
        df_hst = df_hst[col_l].copy()
        df_hst = df_hst.sort_values(by=['material_code', 'deadline'], ascending=[True, True])
        df_hst = df_hst.fillna("")
        function.tk_tree_display(tree, df_hst, None)

    # 情報転記
    def on_select(ev):
        # 修正
        def btn11_click(fixes_text_l):
            try:
                mes.delete(0, tk.END)
                mes.insert(0, "内容修正中です")
                # メイン更新
                text_l = []
                for r in fixes_text_l:
                    text_l.append(r.get())
                item = tree.focus()
                values = tree.item(item, "values")
                values = list(values)[0]
                col_l_up = ["order_number", "material_code", "parts_no", "mtrl_classification",
                            "mtrl_standard", "thickness", "width", "length", "orderer", "delivery_name",
                            "delivery_code", "deadline", "quantity", "unit", "returnable_box_login",
                            "address", "destination_name", "remarks_ms", "remarks", "processor",
                            "processing_date"]
                col_l_int = []
                col_l_float = []
                col_l_date = []
                col_l_where = {"id": 1}
                val_l_where = [values]
                user = str(getpass.getuser())
                dt = datetime.datetime.now()
                text_l = text_l + [user, dt]
                function.tb_sql_update(table_name, col_l_up, col_l_int, col_l_float, col_l_date,
                                       col_l_where, val_l_where, text_l)
                # システム履歴更新
                col_l_sys = ["material_code", "parts_no", "order_source", "delivery_destination", "deadline",
                             "quantity", "unit", "remarks", "processor", "processing_date"]
                col_l_int = ["quantity"]
                col_l_float = []
                col_l_date = ["deadline", "processing_date"]
                col_l_where = {"order_id": 1}
                val_l_where = ["add_" + str(values)]
                text_l = [text_l[1], text_l[2], text_l[8], text_l[9], text_l[11], text_l[12], text_l[13],
                          text_l[18], user, dt]
                function.tb_sql_update(table_name_sys, col_l_sys, col_l_int, col_l_float, col_l_date,
                                       col_l_where, val_l_where, text_l)
                mes.delete(0, tk.END)
                mes.insert(0, "修正完了です")
                function.txt_box_val_del(mes, 2000)
            except Exception as ex:
                function.error_proc(ex)

        col_l_up = ["注文番号", "材料コード", "部品番号", "材料分類", "材質", "板厚", "巾", "長さ",
                    "注文元", "納品先名", "納品先コード", "納期", "数量", "単位", "通い箱ログイン先", "宛先_御中",
                    "宛先名", "備考_MS", "備考"]
        first_val_del = 1
        list_global = False
        win_global = False
        btn_name_l = ["修正"]
        btn_l = [btn11_click]
        time_text_no_l = [11]
        function.fixes_win(window, title, tree, first_val_del, list_global, win_global, col_l_up, btn_name_l,
                           btn_l, time_text_no_l)

    table_name = 't_material_order.add_material_hst'
    table_name_sys = 't_material_order.order_hst'
    col_l = ["id", "order_number", "material_code", "parts_no", "mtrl_classification", "mtrl_standard",
             "thickness", "width", "length", "orderer", "delivery_name", "delivery_code", "deadline",
             "quantity", "unit", "returnable_box_login", "address", "destination_name", "remarks_ms",
             "remarks"]
    sub_win, sub_frm = function.sub_win_generate_main(window, title, __file__)
    l_tree = ["ID", "注文番号", "材料コード", "部品番号", "材料分類", "材質", "板厚", "巾", "長さ",
              "注文元", "納品先名", "納品先コード", "納期", "数量", "単位", "通い箱ログイン先", "宛先_御中",
              "宛先名", "備考_MS", "備考"]
    tree = function.tk_tree(sub_frm, l_tree, 10, 130, 470, 1330, None, "D", on_select)
    txt_box_l = [sub_frm, "納期", 15, 10, 50, 50, 30, 15, 70, 50, 140, 30]
    tb_1 = function.txt_box(txt_box_l)
    tb_1.bind("<FocusOut>", lambda event: function.check_and_format_date(tb_1, mes))
    txt_box_l = [sub_frm, "〜", 15, 220, 50, 40, 30, 15, 270, 50, 140, 30]
    tb_2 = function.txt_box(txt_box_l)
    tb_2.bind("<FocusOut>", lambda event: function.check_and_format_date(tb_2, mes))
    txt_box_l = [sub_frm, "部品番号", 15, 10, 10, 80, 30, 15, 100, 10, 150, 30]
    tb_3 = function.txt_box(txt_box_l)
    txt_box_l = [sub_frm, "材料コード", 15, 270, 10, 100, 30, 15, 380, 10, 100, 30]
    tb_4 = function.txt_box(txt_box_l)
    txt_box_l = [sub_frm, "材質", 15, 500, 10, 50, 30, 15, 560, 10, 200, 30]
    tb_5 = function.txt_box(txt_box_l)
    txt_box_l = [sub_frm, "板厚", 15, 780, 10, 50, 30, 15, 840, 10, 50, 30]
    tb_6 = function.txt_box(txt_box_l)
    txt_box_l = [sub_frm, "巾", 15, 910, 10, 50, 30, 15, 970, 10, 50, 30]
    tb_7 = function.txt_box(txt_box_l)
    txt_box_l = [sub_frm, "長さ", 15, 1040, 10, 50, 30, 15, 1100, 10, 50, 30]
    tb_8 = function.txt_box(txt_box_l)
    txt_box_l = [sub_frm, "注文元", 15, 560, 50, 70, 30, 15, 640, 50, 150, 30]
    tb_9 = function.txt_box(txt_box_l)
    txt_box_l = [sub_frm, "宛先＿御中", 15, 810, 50, 100, 30, 15, 920, 50, 200, 30]
    tb_10 = function.txt_box(txt_box_l)
    txt_box_l = [sub_frm, "宛先名", 15, 10, 90, 80, 30, 15, 120, 90, 100, 30]
    tb_11 = function.txt_box(txt_box_l)
    sub_btn1 = ttk.Button(sub_frm, text="検索", width=100, command=btn1_click)
    sub_btn1.place(x=1170, y=10, width=60, height=30, anchor=tk.NW)
    sub_btn2 = ttk.Button(sub_frm, text="出力", width=100, command=btn2_click)
    sub_btn2.place(x=1250, y=10, width=60, height=30, anchor=tk.NW)
    sub_btn3 = ttk.Button(sub_frm, text="削除", width=100, command=btn3_click)
    sub_btn3.place(x=20, y=610, width=60, height=30, anchor=tk.NW)
    mes = ttk.Entry(sub_frm, font=("", 15))
    mes.place(x=20, y=650, width=1300, height=30, anchor=tk.NW)
