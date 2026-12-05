import tkinter as tk
from tkinter import ttk


from program import mdl_function_list as function


def proc_open(window, title):

    def item_search():
        function.text_entry_display(mes, "検索処理中です")
        text_d = {'fsupplier': tb_1.get().replace('\r\n', '').replace('\n', ''),
                  'fpaytocd': tb_2.get().replace('\r\n', '').replace('\n', ''),
                  'fitemno': tb_3.get().replace('\r\n', '').replace('\n', ''),
                  'fitemln': tb_4.get().replace('\r\n', '').replace('\n', ''),
                  'fchargetyp': tb_7.get().replace('\r\n', '').replace('\n', ''),
                  'faptyp': tb_8.get().replace('\r\n', '').replace('\n', ''),
                  'fapbilltyp': tb_9.get().replace('\r\n', '').replace('\n', '')}
        match_d = {'fsupplier': "center", 'fpaytocd': "center", 'fitemno': "wildcard", 'fitemln': "start",
                  'fchargetyp': "center", 'faptyp': "center", 'fapbilltyp': "center"}
        s_time_d = {'finvcdte': tb_5.get()}
        e_time_d = {'finvcdte': tb_6.get()}
        sort_d = {'item_no': True}
        df = function.df_read_sql_con(table_name=table_name, columns=col_l, text_dct_where=text_d,
                                      text_match_conditions=match_d, start_time_dct_where=s_time_d,
                                      end_time_dct_where=e_time_d, sort_dct=sort_d, fillna_execution=True,
                                      unique_column='item_no')
        if df.empty:
            tree.delete(*tree.get_children())
            function.text_entry_display(mes, "検索処理が完了しました")
            function.txt_box_val_del(mes, 5000)
            return
        function.tk_tree_display(tree, df, None)
        function.text_entry_display(mes, "検索処理が完了しました")
        function.txt_box_val_del(mes, 5000)

    def export_list():
        function.text_entry_display(mes, "検索処理中です")
        text_d = {'fsupplier': tb_1.get().replace('\r\n', '').replace('\n', ''),
                  'fpaytocd': tb_2.get().replace('\r\n', '').replace('\n', ''),
                  'fitemno': tb_3.get().replace('\r\n', '').replace('\n', ''),
                  'fitemln': tb_4.get().replace('\r\n', '').replace('\n', ''),
                  'fchargetyp': tb_7.get().replace('\r\n', '').replace('\n', ''),
                  'faptyp': tb_8.get().replace('\r\n', '').replace('\n', ''),
                  'fapbilltyp': tb_9.get().replace('\r\n', '').replace('\n', '')}
        match_d = {'fsupplier': "center", 'fpaytocd': "center", 'fitemno': "wildcard", 'fitemln': "start",
                   'fchargetyp': "center", 'faptyp': "center", 'fapbilltyp': "center"}
        s_time_d = {'finvcdte': tb_5.get()}
        e_time_d = {'finvcdte': tb_6.get()}
        sort_d = {'item_no': True}
        df = function.df_read_sql_con(table_name=table_name, columns=col_l, text_dct_where=text_d,
                                      text_match_conditions=match_d, start_time_dct_where=s_time_d,
                                      end_time_dct_where=e_time_d, sort_dct=sort_d, fillna_execution=True,
                                      unique_column='item_no')
        if df.empty:
            function.text_entry_display(mes, "出力する内容がありません")
            function.txt_box_val_del(mes, 5000)
            return
        ans = function.csv_output(df=df, columns_lst=l_tree, file_name="材料突合履歴_STR_PO")
        if ans != "OK":
            function.text_entry_display(mes, ans)
            return
        function.text_entry_display(mes, "検索処理が完了しました")
        function.txt_box_val_del(mes, 5000)

    def item_del():
        lock_ans = function.interlock_search(file_name=__file__, action="start")
        if lock_ans != "OK":
            function.text_entry_display(mes, str(lock_ans))
            return
        function.text_entry_display(mes, "削除処理中です")
        mes_txt = "選択されている項目を削除しますが、よろしいですか？"
        c_name_l = ["item_no"]
        val_l = [0]
        ans = function.tree_item_del(mes_txt, table_name, c_name_l, val_l, tree)
        if ans != "OK":
            mes.delete(0, tk.END)
            mes.insert(0, ans)
            function.interlock_search(file_name=__file__, action="end")
            return
        item_search()
        function.interlock_search(file_name=__file__, action="end")
        function.text_entry_display(mes, "削除完了しました")
        function.txt_box_val_del(mes, 5000)

    def tree_select(ev):
        first_val_del = 0
        list_global = False
        win_global = False
        btn_name_l = []
        btn_l = []
        time_text_no_l = [10, 27]
        function.fixes_win(window, title, tree, first_val_del, list_global, win_global, l_tree, btn_name_l,
                           btn_l, time_text_no_l)

    def on_fkey(event):
        if event.keysym == "F12":
            item_search()

    table_name = "t_price.mtrl_claim_str_po_hst"
    col_l = 'item_no, fcompanyid, finvcno, flineno, fsupplier, fpaytocd, fpaydept, fitemno, fitemln, fwhcd, finvcdte, '
    col_l += 'finvcqty, finvcprc, finvcamt, fprocesscostamt, fmaterialcostamt, fpurchasecostamt, fpaycomamt, fciamt, '
    col_l += 'fequipmentdprctionamt, fcurr, fchargetyp, faptyp, fapbilltyp, ffreetaxflg, flmrecordedflg, '
    col_l += 'fnotaccountingflg, forigtrndte, fnote, fpurdept, fprocesscostprc, fmaterialcostprc, fpurchasecostprc, '
    col_l += 'fpaycomprc, fcicostprc'
    sub_win, sub_frm = function.sub_win_generate_main(window, title, __file__)
    l_tree = ["項目No", "会社ID", "納品書No", "行No", "仕入先", "支払先", "支払部門", "品目No", "品目No正式名称",
              "納入在庫場所", "取引日", "納品書数量", "納品書単価", "納品書金額", "加工費金額", "材料費金額", "購入品費金額",
              "有償社給費金額", "CI額", "要具償却費金額", "通貨コード", "振替タイプ", "買掛タイプ", "買掛取引タイプ",
              "不課税フラグ", "前月計上フラグ", "経理計上対象外フラグ", "元取引日", "備考", "購買部門", "加工費単価",
              "材料費単価", "購入品費単価", "有償支給費単価", "CI単価"]
    x = 10
    y = 90
    height = 500
    width = 1330
    bind = "D"
    btn = tree_select
    tree = function.tk_tree(window=sub_frm, tree_lst=l_tree, x=x, y=y, height=height, width=width,
                            bind=bind, btn=btn)
    txt_box_l = [sub_frm, "仕入先", 15, 10, 10, 70, 30, 15, 90, 10, 100, 30]
    tb_1 = function.txt_box(txt_box_l)
    txt_box_l = [sub_frm, "支払先", 15, 210, 10, 70, 30, 15, 290, 10, 100, 30]
    tb_2 = function.txt_box(txt_box_l)
    txt_box_l = [sub_frm, "品目No", 15, 410, 10, 80, 30, 15, 500, 10, 150, 30]
    tb_3 = function.txt_box(txt_box_l)
    txt_box_l = [sub_frm, "品目No正式名称", 15, 670, 10, 150, 30, 15, 820, 10, 120, 30]
    tb_4 = function.txt_box(txt_box_l)
    txt_box_l = [sub_frm, "取引日", 15, 10, 50, 70, 30, 15, 90, 50, 140, 30]
    tb_5 = function.txt_box(txt_box_l)
    tb_5.bind("<FocusOut>",  lambda event: function.check_and_format_date(tb_5, mes))
    txt_box_l = [sub_frm, "〜", 15, 250, 50, 40, 30, 15, 300, 50, 140, 30]
    tb_6 = function.txt_box(txt_box_l)
    tb_6.bind("<FocusOut>", lambda event: function.check_and_format_date(tb_6, mes))
    txt_box_l = [sub_frm, "振替タイプ", 15, 460, 50, 100, 30, 15, 570, 50, 80, 30]
    tb_7 = function.txt_box(txt_box_l)
    txt_box_l = [sub_frm, "買掛タイプ", 15, 670, 50, 100, 30, 15, 780, 50, 80, 30]
    tb_8 = function.txt_box(txt_box_l)
    txt_box_l = [sub_frm, "買掛取引タイプ", 15, 880, 50, 140, 30, 15, 1030, 50, 80, 30]
    tb_9 = function.txt_box(txt_box_l)
    sub_btn1 = ttk.Button(sub_frm, text="検索", width=100, command=item_search)
    sub_btn1.place(x=1170, y=10, width=60, height=30, anchor=tk.NW)
    sub_btn2 = ttk.Button(sub_frm, text="出力", width=100, command=export_list)
    sub_btn2.place(x=1250, y=10, width=60, height=30, anchor=tk.NW)
    sub_btn3 = ttk.Button(sub_frm, text="削除", width=100, command=item_del)
    sub_btn3.place(x=20, y=610, width=60, height=30, anchor=tk.NW)
    mes = ttk.Entry(sub_frm, font=("", 15))
    mes.place(x=20, y=650, width=1300, height=30, anchor=tk.NW)
    sub_win.bind("<F12>", on_fkey)
