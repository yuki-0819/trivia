import tkinter as tk
from tkinter import ttk


from program import mdl_function_list as function


def proc_open(window, title):
    def item_search():
        function.text_entry_display(mes, "検索処理中です")
        text_d = {'mtrl_code': tb_1.get().replace('\r\n', '').replace('\n', ''),
                  'fsupplier': tb_2.get().replace('\r\n', '').replace('\n', ''),
                  'fitemno': tb_3.get().replace('\r\n', '').replace('\n', '')}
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
                text_l.append(r.get().replace('\r\n', '').replace('\n', ''))
            if text_l[0] == '':
                function.text_entry_display(mes, "エラー　　材料コードが入力されていません")
                return
            if text_l[5] == '':
                function.text_entry_display(mes, "エラー　　会社IDが入力されていません")
                return
            if text_l[6] == '':
                function.text_entry_display(mes, "エラー　　仕入先が入力されていません")
                return
            if text_l[7] == '':
                function.text_entry_display(mes, "エラー　　支払先が入力されていません")
                return
            if text_l[8] == '':
                function.text_entry_display(mes, "エラー　　支払部門が入力されていません")
                return
            if text_l[10] == '':
                function.text_entry_display(mes, "エラー　　品目No正式名称が入力されていません")
                return
            if text_l[18] == '':
                function.text_entry_display(mes, "エラー　　通貨コードが入力されていません")
                return
            if text_l[19] == '':
                function.text_entry_display(mes, "エラー　　振替タイプが入力されていません")
                return
            if text_l[20] == '':
                function.text_entry_display(mes, "エラー　　買掛タイプが入力されていません")
                return
            if text_l[21] == '':
                function.text_entry_display(mes, "エラー　　買掛取引タイプが入力されていません")
                return
            if text_l[27] == '':
                function.text_entry_display(mes, "エラー　　購買部門が入力されていません")
                return
            if text_l[29] == '':
                function.text_entry_display(mes, "エラー　　材料費単価が入力されていません")
                return
            item = tree.focus()
            if item == "":
                text_dct_where = {"mtrl_code": text_l[0], 'fitemno': text_l[9], 'thickness': text_l[2],
                                  'width': text_l[3], 'length': text_l[4]}
                df = function.df_read_sql_con(table_name=table_name, text_dct_where=text_dct_where, row_count=False)
                if not df.empty:
                    function.text_entry_display(mes, "同じ内容がすでに存在しますので追加できません")
                    return
                search_d = None
            else:
                values = tree.item(item, "values")
                values = list(values)
                search_d = {"mtrl_code": values[0], 'fitemno': values[9], 'thickness': values[2],
                            'width': values[3], 'length': values[4]}
            text_d = {"mtrl_code": text_l[0], "pipe_code": text_l[1], "thickness": text_l[2], "width": text_l[3],
                      "length": text_l[4], "fcompanyid": text_l[5], "fsupplier": text_l[6], "fpaytocd": text_l[7],
                      "fpaydept": text_l[8], "fitemno": text_l[9], "fitemln": text_l[10], "fwhcd": text_l[11],
                      "fprocesscostamt": text_l[12], "fmaterialcostamt": text_l[13], "fpurchasecostamt": text_l[14],
                      "fpaycomamt": text_l[15], "fciamt": text_l[16], "fequipmentdprctionamt": text_l[17],
                      "fcurr": text_l[18], "fchargetyp": text_l[19], "faptyp": text_l[20], "fapbilltyp": text_l[21],
                      "ffreetaxflg": text_l[22], "flmrecordedflg": text_l[23], "fnotaccountingflg": text_l[24],
                      "forigtrndte": text_l[25], "fnote": text_l[26], "fpurdept": text_l[27],
                      "fprocesscostprc": text_l[28], "fmaterialcostprc": text_l[29], "fpurchasecostprc": text_l[30],
                      "fpaycomprc": text_l[31], "fcicostprc": text_l[32]}
            try:
                function.text_executor(table_name=table_name, insert_text_dct=text_d, search_columns_dct=search_d)
            except Exception as ex:
                ans = function.error_proc(contents=str(ex), er_code="ER004", end_process="return")
                mes.delete(0, tk.END)
                mes.insert(0, "システムエラーが発生しました")
                if ans == "NG":
                    return
            function.text_entry_display(mes, "追加処理完了しました")
            function.txt_box_val_del(mes, 5000)

        lb_l = l_tree
        time_text_no_l = []
        function.insert_win(window, title, lb_l, time_text_no_l, insert)

    def item_del():
        function.text_entry_display(mes, "削除処理中です")
        mes_txt = "選択されている項目を削除しますが、よろしいですか？"
        c_name_l = ["mtrl_code", "fitemno", "thickness", "width", "length"]
        val_l = [0, 9, 2, 3, 4]
        ans = function.tree_item_del(mes_txt, table_name, c_name_l, val_l, tree)
        if ans != "OK":
            mes.delete(0, tk.END)
            mes.insert(0, ans)
            return
        item_search()
        function.text_entry_display(mes, "削除完了しました")
        function.txt_box_val_del(mes, 5000)

    def tree_select(ev):
        def fix_start(fixes_text_l):
            function.text_entry_display(mes, "内容修正中です")
            text_l = []
            for r in fixes_text_l:
                text_l.append(r.get().replace('\r\n', '').replace('\n', ''))
            item = tree.focus()
            if item == "":
                function.text_entry_display(mes, "修正対象が選択されていません")
                function.txt_box_val_del(mes, 5000)
                return
            values = tree.item(item, "values")
            values = list(values)
            text_d = {"mtrl_code": text_l[0], "pipe_code": text_l[1], "thickness": text_l[2], "width": text_l[3],
                      "length": text_l[4], "fcompanyid": text_l[5], "fsupplier": text_l[6], "fpaytocd": text_l[7],
                      "fpaydept": text_l[8], "fitemno": text_l[9], "fitemln": text_l[10], "fwhcd": text_l[11],
                      "fprocesscostamt": text_l[12], "fmaterialcostamt": text_l[13], "fpurchasecostamt": text_l[14],
                      "fpaycomamt": text_l[15], "fciamt": text_l[16], "fequipmentdprctionamt": text_l[17],
                      "fcurr": text_l[18], "fchargetyp": text_l[19], "faptyp": text_l[20], "fapbilltyp": text_l[21],
                      "ffreetaxflg": text_l[22], "flmrecordedflg": text_l[23], "fnotaccountingflg": text_l[24],
                      "forigtrndte": text_l[25], "fnote": text_l[26], "fpurdept": text_l[27],
                      "fprocesscostprc": text_l[28], "fmaterialcostprc": text_l[29], "fpurchasecostprc": text_l[30],
                      "fpaycomprc": text_l[31], "fcicostprc": text_l[32]}
            search_d = {"mtrl_code": values[0], 'fitemno': values[9], 'thickness': values[2], 'width': values[3],
                        'length': values[4]}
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

    table_name = "m_basic_unit.mtrl_claim_info_str_po"
    col_l = 'mtrl_code, pipe_code, thickness, width, length, fcompanyid, fsupplier, fpaytocd, fpaydept, fitemno, '
    col_l += 'fitemln, fwhcd, fprocesscostamt, fmaterialcostamt, fpurchasecostamt, fpaycomamt, fciamt, '
    col_l += 'fequipmentdprctionamt, fcurr, fchargetyp, faptyp, fapbilltyp, ffreetaxflg, flmrecordedflg, '
    col_l += 'fnotaccountingflg, forigtrndte, fnote, fpurdept, fprocesscostprc, fmaterialcostprc, fpurchasecostprc, '
    col_l += 'fpaycomprc, fcicostprc'
    sub_win, sub_frm = function.sub_win_generate_main(window, title, __file__)
    l_tree = ["材料コード", "パイプ用コード", "板厚", "巾", "長さ", "会社ID", "仕入先", "支払先", "支払部門", "品目No",
              "品目No正式名称", "納品在庫場所", "加工費金額", "材料費金額", "購入品費金額", "有償社給費金額", "CI額",
              "要具償却費金額", "通貨コード", "振替タイプ", "買掛タイプ", "買掛取引タイプ", "不課税フラグ", "前月計上フラグ",
              "経理計上対象外フラグ", "元取引日", "備考", "購買部門", "加工費単価", "材料費単価", "購入品費単価",
              "有償支給費単価", "CI単価"]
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
    txt_box_l = [sub_frm, "仕入先", 15, 230, 10, 80, 30, 15, 320, 10, 80, 30]
    tb_2 = function.txt_box(txt_box_l)
    txt_box_l = [sub_frm, "品目No", 15, 420, 10, 80, 30, 15, 510, 10, 150, 30]
    tb_3 = function.txt_box(txt_box_l)
    sub_btn1 = ttk.Button(sub_frm, text="検索", width=100, command=item_search)
    sub_btn1.place(x=1230, y=10, width=100, height=30, anchor=tk.NW)
    sub_btn2 = ttk.Button(sub_frm, text="削除", width=100, command=item_del)
    sub_btn2.place(x=20, y=610, width=100, height=30, anchor=tk.NW)
    sub_btn3 = ttk.Button(sub_frm, text="追加", width=100, command=item_ins)
    sub_btn3.place(x=1230, y=610, width=100, height=30, anchor=tk.NW)
    mes = ttk.Entry(sub_frm, font=("", 15))
    mes.place(x=20, y=650, width=1300, height=30, anchor=tk.NW)
    sub_win.bind("<F12>", on_fkey)
