import tkinter as tk
from tkinter import ttk


from program import mdl_function_list as function


def proc_open(window, title):
    def item_search():
        function.text_entry_display(mes, "検索処理中です")
        text_d = {'mtrl_code': tb_1.get().replace('\r\n', '').replace('\n', ''),
                  'fbilltocd': tb_2.get().replace('\r\n', '').replace('\n', ''),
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
                function.text_entry_display(mes, "エラー　　顧客が入力されていません")
                return
            if text_l[7] == '':
                function.text_entry_display(mes, "エラー　　請求先が入力されていません")
                return
            if text_l[11] == '':
                function.text_entry_display(mes, "エラー　　営業部門が入力されていません")
                return
            if text_l[13] == '':
                function.text_entry_display(mes, "エラー　　通貨が入力されていません")
                return
            if text_l[15] == '':
                function.text_entry_display(mes, "エラー　　売掛タイプが入力されていません")
                return
            if text_l[16] == '':
                function.text_entry_display(mes, "エラー　　売掛取引タイプが入力されていません")
                return
            if text_l[17] == '':
                function.text_entry_display(mes, "エラー　　請求基準が入力されていません")
                return
            if text_l[21] == '':
                function.text_entry_display(mes, "エラー　　品目記述が入力されていません")
                return
            if text_l[24] == '':
                function.text_entry_display(mes, "エラー　　材料費単価が入力されていません")
                return
            item = tree.focus()
            if item == "":
                text_dct_where = {"mtrl_code": text_l[0], 'fitemno': text_l[2], 'thickness': text_l[4],
                                  'width': text_l[5], 'length': text_l[6]}
                df = function.df_read_sql_con(table_name=table_name, text_dct_where=text_dct_where, row_count=False)
                if not df.empty:
                    function.text_entry_display(mes, "同じ内容がすでに存在しますので追加できません")
                    return
                search_d = None
            else:
                values = tree.item(item, "values")
                values = list(values)
                search_d = {"mtrl_code": values[0], 'fitemno': values[2], 'thickness': values[4],
                            'width': values[5], 'length': values[6]}
            text_d = {"mtrl_code": text_l[0], "pipe_code": text_l[1], "thickness": text_l[2], "width": text_l[3],
                      "length": text_l[4], "fcompanyid": text_l[5], "fcustcd": text_l[6], "fbilltocd": text_l[7],
                      "fshiptocd": text_l[8], "fdestination": text_l[9], "fprevmnthaccflg": text_l[10],
                      "fslsdept": text_l[11], "fbilldept": text_l[12], "fcurr": text_l[13], "fnote": text_l[14],
                      "fartyp": text_l[15], "farbilltyp": text_l[16], "fbillcondcd": text_l[17],
                      "fcustitem": text_l[18], "fprdcd": text_l[19], "fitemno": text_l[20], "fitemdesc": text_l[21],
                      "finprdcd": text_l[22], "fprcsprc": text_l[23], "fmtrlprc": text_l[24],
                      "fcgdsupprc": text_l[25], "fsspartprc": text_l[26], "fdepprc": text_l[24],
                      "finvcprc": text_l[25], "fplnapply": text_l[26], "fworkno": text_l[27],
                      "fnotaccflg": text_l[28], "fnottaxflg": text_l[29], "fklodrclass": text_l[30],
                      "faccptedflg": text_l[31], "fspfixdflg": text_l[32]}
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
        c_name_l = ["mtrl_code", "fitemno", "thickness", "width", "length"]
        val_l = [0, 20, 2, 3, 4]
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
                      "length": text_l[4], "fcompanyid": text_l[5], "fcustcd": text_l[6], "fbilltocd": text_l[7],
                      "fshiptocd": text_l[8], "fdestination": text_l[9], "fprevmnthaccflg": text_l[10],
                      "fslsdept": text_l[11], "fbilldept": text_l[12], "fcurr": text_l[13], "fnote": text_l[14],
                      "fartyp": text_l[15], "farbilltyp": text_l[16], "fbillcondcd": text_l[17],
                      "fcustitem": text_l[18], "fprdcd": text_l[19], "fitemno": text_l[20], "fitemdesc": text_l[21],
                      "finprdcd": text_l[22], "fprcsprc": text_l[23], "fmtrlprc": text_l[24],
                      "fcgdsupprc": text_l[25], "fsspartprc": text_l[26], "fdepprc": text_l[24], "finvcprc": text_l[25],
                      "fplnapply": text_l[26], "fworkno": text_l[27], "fnotaccflg": text_l[28], "fnottaxflg": text_l[29],
                      "fklodrclass": text_l[30], "faccptedflg": text_l[31], "fspfixdflg": text_l[32]}
            search_d = {"mtrl_code": values[0], 'fitemno': values[20], 'thickness': values[2], 'width': values[3],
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

    table_name = "m_basic_unit.mtrl_claim_info_str_ar"
    col_l = 'mtrl_code, pipe_code, thickness, width, length, fcompanyid, fcustcd, fbilltocd, fshiptocd, fdestination, '
    col_l += 'fprevmnthaccflg, fslsdept, fbilldept, fcurr, fnote, fartyp, farbilltyp, fbillcondcd, fcustitem, '
    col_l += 'fprdcd, fitemno, fitemdesc, finprdcd, fprcsprc, fmtrlprc, fcgdsupprc, fsspartprc, fdepprc, finvcprc, '
    col_l += 'fplnapply, fworkno, fnotaccflg, fnottaxflg, fklodrclass, faccptedflg, fspfixdflg'
    sub_win, sub_frm = function.sub_win_generate_main(window, title, __file__)
    l_tree = ["材料コード", "パイプ用コード", "板厚", "巾", "長さ", "会社ID", "顧客", "請求先", "出荷先", "届け先",
              "前月計上フラグ", "営業部門", "請求部門", "通貨", "備考", "売掛タイプ", "売掛取引タイプ", "請求基準",
              "客先品目No", "製品コード", "品目No", "品目記述", "社内製品コード", "加工費単価", "材料費単価", "有償部品費単価",
              "自給部品費単価", "償却費単価", "合計単価", "計区", "工事番号", "経理計上対象外", "不課税", "受注明細区分",
              "未検収", "特単固定費フラグ"]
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
    txt_box_l = [sub_frm, "請求先", 15, 230, 10, 80, 30, 15, 320, 10, 80, 30]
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
