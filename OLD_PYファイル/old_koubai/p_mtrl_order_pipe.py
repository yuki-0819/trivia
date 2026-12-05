import os
import tkinter as tk
from tkinter import ttk
from tkinter import filedialog, messagebox
import datetime
from decimal import Decimal, ROUND_HALF_UP
import shutil


import pandas as pd
import openpyxl
from openpyxl.drawing.image import Image
from openpyxl.styles.borders import Border, Side
from openpyxl.styles import Color, PatternFill, Alignment
import xlwings as xw

from program import p_function_list as function



def proc_open(window, title):

    def display_type():
        display_type = cb_1.get()
        global tree
        if display_type == "1:住商メタルワン鋼管":
            l_tree = l_tree_metal_one
        elif display_type == "2:メタルワン西日本":
            l_tree = l_tree_metal_one_nishi
        else:
            l_tree = []
        x = 10
        y = 50
        height = 400
        width = 1330
        bind = "S"
        btn = on_select
        tree = function.tk_tree(window=sub_frm, tree_lst=l_tree, x=x, y=y, height=height, width=width,
                                bind=bind, btn=btn)
        cb_1.set(display_type)
        item_search()

    def item_list_insert():
        site = cb_1.get()
        if site == "1:住商メタルワン鋼管":
            text_d = {'no': "flag_23", 'flag': "実行"}
            df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
            if not df_auto.empty:
                function.text_entry_display(mes, "すでに自給材パイプ注文（住商メタルワン鋼管）が実行されています。　処理完了後に行ってください")
                function.txt_box_val_del(mes, 5000)
                return
            text_d = {'site': "1:住商メタルワン鋼管"}
            match_d = {'site': "comp"}
            df = function.df_read_sql_con(table_name=table_name, columns=col_l, text_dct_where=text_d,
                                          text_match_conditions=match_d, row_count=False, unique_column="order_number")
            if df.empty:
                function.text_entry_display(mes, "処理を行うデータがありません")
                function.txt_box_val_del(mes, 5000)
                return
        elif site == "2:メタルワン西日本":
            text_d = {'no': "flag_18", 'flag': "実行"}
            df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
            if not df_auto.empty:
                function.text_entry_display(mes, "すでに自給材パイプ注文（メタルワン西日本）が実行されています。　処理完了後に行ってください")
                function.txt_box_val_del(mes, 5000)
                return
            text_d = {'site': "2:メタルワン西日本"}
            match_d = {'site': "comp"}
            df = function.df_read_sql_con(table_name=table_name, columns=col_l, text_dct_where=text_d,
                                          text_match_conditions=match_d, row_count=False, unique_column="order_number")
            if df.empty:
                function.text_entry_display(mes, "処理を行うデータがありません")
                function.txt_box_val_del(mes, 5000)
                return
        else:
            function.text_entry_display(mes, "サイトが選択されていません")
            function.txt_box_val_del(mes, 5000)
            return
        msg_text = "この処理は注文の登録のみを行います。\n注文書の送信を行う場合には「注文+登録」で処理を行ってください。\n処理を続けますか?"
        ans = messagebox.askyesno("確認", msg_text)
        if ans is False:
            function.text_entry_display(mes, "登録処理をキャンセルしました")
            function.txt_box_val_del(mes, 5000)
            return
        user_id, name, dt = function.user_data_get()
        # 注文書転送
        function.text_entry_display(mes, "注文書転送処理中です")
        addr = function.file_keep_addr("注文書_自給材パイプ")
        addr_temp = function.file_keep_addr("temp保存場所")
        if site == "1:住商メタルワン鋼管":
            pdf_file = os.path.join(str(addr_temp), "temp_pipe_1.pdf")
            pdf_file_net = os.path.join(str(addr), f"自給材注文書_住商メタルワン鋼管_{str(dt.date())}.pdf")
        else:
            pdf_file = os.path.join(str(addr_temp), "temp_pipe_2.pdf")
            pdf_file_net = os.path.join(str(addr), f"自給材注文書_住商メタルワン鋼管_{str(dt.date())}.pdf")
        if not os.path.isfile(pdf_file):
            msg_text = "送信用の注文書（pdf）の生成が行われていません。　注文書作成を行ってください。"
            function.text_entry_display(mes, msg_text)
            return
        shutil.copy(pdf_file, pdf_file_net)
        os.remove(pdf_file)
        # 明細情報付与
        function.text_entry_display(mes, "履歴登録処理中です")
        df.columns = ['order_no', 'parts_no', 'mtrl_code', 'standard', 'thickness', 'width', 'length', 'quantity',
                      'unit', 'deadline', 'delivery_destination', 'remarks']
        year = dt.date().strftime('%Y')[2:4]
        month = dt.date().strftime('%m')
        id_year = "pipe_" + str(year) + str(month)
        text_d = {'order_id': id_year}
        match_d = {'order_id': "start"}
        sort_d = {'order_id': False}
        df_hst = function.df_read_sql_con(table_name=table_name_hst, columns=col_l_hst, text_dct_where=text_d,
                                          text_match_conditions=match_d, sort_dct=sort_d, row_count=False,
                                          unique_column='order_id')
        if not df_hst.empty:
            id_no = df_hst['order_id'].iloc[0]
            id_no = int(id_no[9:15])
            if id_no < 9:
                order_id = id_year + "00000" + str(id_no + 1)
            elif id_no < 99:
                order_id = id_year + "0000" + str(id_no + 1)
            elif id_no < 999:
                order_id = id_year + "000" + str(id_no + 1)
            elif id_no < 9999:
                order_id = id_year + "00" + str(id_no + 1)
            elif id_no < 99999:
                order_id = id_year + "0" + str(id_no + 1)
            else:
                order_id = id_year + str(id_no + 1)
        else:
            order_id = id_year + "000001"
        df['order_id'] = ""
        df = df.reset_index(drop=True)
        for i, r in enumerate(df.itertuples()):
            df.at[i, 'order_id'] = order_id
            no = int(order_id[9:15])
            if no < 9:
                order_id = order_id[0:9] + "00000" + str(no + 1)
            elif no < 99:
                order_id = order_id[0:9] + "0000" + str(no + 1)
            elif no < 999:
                order_id = order_id[0:9] + "000" + str(no + 1)
            elif no < 9999:
                order_id = order_id[0:9] + "00" + str(no + 1)
            elif no < 99999:
                order_id = order_id[0:9] + "0" + str(no + 1)
            else:
                order_id = order_id[0:9] + str(no + 1)
        df['length'] = df['length'].replace({"C": "0", "c": "0", "ｃ": "0", "Ｃ": "0"})
        df['order_source'] = "カヤ工業"
        df['mtrl_type'] = "パイプ"
        df['processor'] = str(user_id) + "_" + name
        df['processing_date'] = dt
        df = df.drop(columns=['site'], axis=1)
        float_l = ['quantity']
        date_l = ['deadline']
        ans = function.df_bulk_executor(df=df, table_name=table_name_hst, proc_type="insert", col_lst_float=float_l,
                                        col_lst_date=date_l)
        if ans == "NG":
            function.text_entry_display(mes, "登録処理中にエラーが発生しました。")
            return
        function.text_entry_display(mes, "登録明細削除処理中です")
        where_d = {'site': site}
        function.tb_sql_delete(table_name=table_name, where_dict=where_d)
        tree.delete(*tree.get_children())
        function.text_entry_display(mes, "登録処理が完了しました")
        function.txt_box_val_del(mes, 5000)

    def item_list_order_insert():
        site = cb_1.get()
        if site == "1:住商メタルワン鋼管":
            text_d = {'no': "flag_23", 'flag': "実行"}
            df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
            if not df_auto.empty:
                function.text_entry_display(mes, "すでに自給材パイプ注文（住商メタルワン鋼管）が実行されています。　処理完了後に行ってください")
                function.txt_box_val_del(mes, 5000)
                return
            text_d = {'site': "1:住商メタルワン鋼管"}
            match_d = {'site': "comp"}
            df = function.df_read_sql_con(table_name=table_name, columns=col_l, text_dct_where=text_d,
                                          text_match_conditions=match_d, row_count=False, unique_column="order_number")
            if df.empty:
                function.text_entry_display(mes, "処理を行うデータがありません")
                function.txt_box_val_del(mes, 5000)
                return
        elif site == "2:メタルワン西日本":
            text_d = {'no': "flag_18", 'flag': "実行"}
            df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
            if not df_auto.empty:
                function.text_entry_display(mes, "すでに自給材パイプ注文（メタルワン西日本）が実行されています。　処理完了後に行ってください")
                function.txt_box_val_del(mes, 5000)
                return
            text_d = {'site': "2:メタルワン西日本"}
            match_d = {'site': "comp"}
            df = function.df_read_sql_con(table_name=table_name, columns=col_l, text_dct_where=text_d,
                                          text_match_conditions=match_d, row_count=False, unique_column="order_number")
            if df.empty:
                function.text_entry_display(mes, "処理を行うデータがありません")
                function.txt_box_val_del(mes, 5000)
                return
        else:
            function.text_entry_display(mes, "サイトが選択されていません")
            function.txt_box_val_del(mes, 5000)
            return
        addr_dir = function.file_keep_addr("temp保存場所")
        if site == "1:住商メタルワン鋼管":
            excel_file = os.path.join(str(addr_dir), "temp_pipe_1.xlsx")
            pdf_file = os.path.join(str(addr_dir), "temp_pipe_1.pdf")
        elif site == "2:メタルワン西日本":
            excel_file = os.path.join(str(addr_dir), "temp_pipe_2.xlsx")
            pdf_file = os.path.join(str(addr_dir), "temp_pipe_2.pdf")
        if not os.path.isfile(excel_file):
            msg_text = "送信用の注文書（excel）の生成が行われていません。　注文書作成を行ってください。"
            function.text_entry_display(mes, msg_text)
            return
        if not os.path.isfile(pdf_file):
            msg_text = "送信用の注文書（pdf）の生成が行われていません。　注文書作成を行ってください。"
            function.text_entry_display(mes, msg_text)
            return
        function.text_entry_display(mes, "注文書転送処理中です")
        if site == "1:住商メタルワン鋼管":
            shutil.copy(excel_file, os.path.join(str(addr_dir), "自給材注文書_住商メタルワン鋼管.xlsx"))
            shutil.copy(pdf_file, os.path.join(str(addr_dir), "自給材注文書_住商メタルワン鋼管.pdf"))
            function.text_entry_display(mes, "外部実行フラグ処理中です")
            function.auto_flag("flag_23", "実行", None)
        elif site == "2:メタルワン西日本":
            shutil.copy(excel_file, os.path.join(str(addr_dir), "自給材注文書_メタルワン西日本.xlsx"))
            shutil.copy(pdf_file, os.path.join(str(addr_dir), "自給材注文書_メタルワン西日本.pdf"))
            function.text_entry_display(mes, "外部実行フラグ処理中です")
            function.auto_flag("flag_18", "実行", None)
        os.remove(excel_file)
        os.remove(pdf_file)
        function.text_entry_display(mes, "自給材注文書発注の実行フラグを立てました。　　処理完了のメールが届くまで今しばらくお待ちください。")

    def item_search():
        site = cb_1.get()
        if site == "1:住商メタルワン鋼管":
            text_d = {'site': "1:住商メタルワン鋼管"}
        elif site == "2:メタルワン西日本":
            text_d = {'site': "2:メタルワン西日本"}
        else:
            return
        sort_d = {'order_number': True}
        match_d = {'site': "comp"}
        df = function.df_read_sql_con(table_name=table_name, columns=col_l, text_dct_where=text_d,
                                      text_match_conditions=match_d, sort_dct=sort_d, fillna_execution=True)
        if not df.empty:
            df = df.drop(columns=['site'], axis=1)
            df['quantity'] = df['quantity'].map(lambda x: Decimal(str(x)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))
        function.tk_tree_display(tree, df, None)
        for i, r in enumerate(tb_l):
            r.delete(0, tk.END)

    def item_update():
        site = cb_1.get()
        if site == "1:住商メタルワン鋼管":
            text_d = {'no': "flag_23", 'flag': "実行"}
            df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
            if not df_auto.empty:
                function.text_entry_display(mes, "すでに自給材パイプ注文（住商メタルワン鋼管）が実行されています。　処理完了後に行ってください")
                function.txt_box_val_del(mes, 5000)
                return
        elif site == "2:メタルワン西日本":
            text_d = {'no': "flag_18", 'flag': "実行"}
            df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
            if not df_auto.empty:
                function.text_entry_display(mes, "すでに自給材パイプ注文（メタルワン西日本）が実行されています。　処理完了後に行ってください")
                function.txt_box_val_del(mes, 5000)
                return
        else:
            function.text_entry_display(mes, "サイトが選択されていません")
            function.txt_box_val_del(mes, 5000)
            return
        function.text_entry_display(mes, "更新処理中です")
        text_l = []
        for i, r in enumerate(tb_l):
            text_l.append(r.get())
        item = tree.focus()
        if item != "":
            values = tree.item(item, "values")
            values = list(values)
            text_d = {'parts_no': text_l[1], 'mtrl_code': text_l[2], 'standard': text_l[3], 'inner_diameter': text_l[4],
                      'width': text_l[5], 'length': text_l[6], 'quantity': text_l[7], 'unit': text_l[8],
                      'deadline': text_l[9], 'delivery_destination': text_l[10], 'remarks': text_l[11], 'site': site}
            search_d = {"order_number": values[0]}
        else:
            text_d = {'parts_no': text_l[1], 'mtrl_code': text_l[2], 'standard': text_l[3], 'inner_diameter': text_l[4],
                      'width': text_l[5], 'length': text_l[6], 'quantity': text_l[7], 'unit': text_l[8],
                      'deadline': text_l[9], 'delivery_destination': text_l[10], 'remarks': text_l[11], 'site': site,
                      'order_number': order_number_grant()}
            search_d = None
        try:
            function.text_executor(table_name=table_name, insert_text_dct=text_d, search_columns_dct=search_d)
        except Exception as ex:
            ans = function.error_proc(contents=str(ex), er_code="ER004", end_process="return")
            function.text_entry_display(mes, "システムエラーが発生しました")
            return
        item_search()
        if saved_selection:
            tree.selection_add(saved_selection)
            tree.focus(saved_selection)
            tree.selection_set(saved_selection)
        function.text_entry_display(mes, "更新処理が完了しました")
        function.txt_box_val_del(mes, 5000)

    def item_delete():
        site = cb_1.get()
        if site == "1:住商メタルワン鋼管":
            text_d = {'no': "flag_23", 'flag': "実行"}
            df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
            if not df_auto.empty:
                function.text_entry_display(mes, "すでに自給材パイプ注文（住商メタルワン鋼管）が実行されています。　処理完了後に行ってください")
                function.txt_box_val_del(mes, 5000)
                return
        elif site == "2:メタルワン西日本":
            text_d = {'no': "flag_18", 'flag': "実行"}
            df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
            if not df_auto.empty:
                function.text_entry_display(mes, "すでに自給材パイプ注文（メタルワン西日本）が実行されています。　処理完了後に行ってください")
                function.txt_box_val_del(mes, 5000)
                return
        else:
            function.text_entry_display(mes, "サイトが選択されていません")
            function.txt_box_val_del(mes, 5000)
            return
        function.text_entry_display(mes, "削除処理中です")
        mes_txt = "選択されている項目を削除しますが、よろしいですか？"
        c_name_l = ["order_number"]
        val_l = [0]
        ans = function.tree_item_del(mes_txt, table_name, c_name_l, val_l, tree)
        if ans != "OK":
            mes.delete(0, tk.END)
            mes.insert(0, ans)
            return
        item_search()
        for i, r in enumerate(tb_l):
            r.delete(0, tk.END)
        function.text_entry_display(mes, "削除完了しました")
        function.txt_box_val_del(mes, 5000)

    def item_import():
        site = cb_1.get()
        if site == "1:住商メタルワン鋼管":
            text_d = {'no': "flag_23", 'flag': "実行"}
            df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
            if not df_auto.empty:
                function.text_entry_display(mes, "すでに自給材パイプ注文（住商メタルワン鋼管）が実行されています。　処理完了後に行ってください")
                function.txt_box_val_del(mes, 5000)
                return
        elif site == "2:メタルワン西日本":
            text_d = {'no': "flag_18", 'flag': "実行"}
            df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
            if not df_auto.empty:
                function.text_entry_display(mes, "すでに自給材パイプ注文（メタルワン西日本）が実行されています。　処理完了後に行ってください")
                function.txt_box_val_del(mes, 5000)
                return
        else:
            function.text_entry_display(mes, "サイトが選択されていません")
            function.txt_box_val_del(mes, 5000)
            return
        col = ["部品番号", "材料コード", "材質", "径", "巾", "x", "長さ", "数量", "納期", "納品場所", "備考"]
        df = pd.DataFrame("", index=range(10000), columns=col)
        df = function.sheet_create_to_dataframe(sub_win, title, df=df)
        if df.empty:
            function.text_entry_display(mes, "取込処理をキャンセルしました")
            function.txt_box_val_del(mes, 5000)
            return
        df = df.fillna("")
        df = df[~(df == "").all(axis=1)]
        #df = df.dropna(subset=['x'])
        df = df.drop(columns=['x'], axis=1)
        df.columns = ['parts_no', 'mtrl_code', 'standard', 'inner_diameter', 'width',
                      'length', 'quantity', 'deadline', 'delivery_destination', 'remarks']
        df['site'] = site
        function.text_entry_display(mes, "注文番号を付与しています")
        df['order_number'] = None
        order = order_number_grant()
        for i, r in enumerate(df.itertuples()):
            if i == 0:
                df.at[i, 'order_number'] = order
            else:
                no = int(order[4:6])
                if no < 9:
                    order = str(order[0:4]) + "0" + str(no + 1) + str(order[6:])
                else:
                    order = str(order[0:4]) + str(no + 1) + str(order[6:])
                df.at[i, 'order_number'] = order
        function.text_entry_display(mes, "納期の値をチェック処理中です_データクレンジング処理")
        dt = datetime.date.today()
        for i, r in enumerate(df.itertuples()):
            try:
                if isinstance(r.deadline, datetime.datetime):
                    df.at[i, 'deadline'] = r.deadline.date()
                elif isinstance(r.deadline, int) or isinstance(r.deadline, float):
                    day_time = (datetime.datetime(1899, 12, 30) + datetime.timedelta(int(float(r.deadline)))).date()
                    df.at[i, 'deadline'] = day_time
                elif isinstance(r.deadline, str):
                    day_time = str(r.deadline).replace("-", "").replace("/", "")
                    day_time = day_time.replace("年", "").replace("月", "").replace("日", "")
                    year = dt.strftime('%Y')
                    day_time = year + day_time
                    day_time = datetime.datetime.strptime(day_time, "%Y%m%d").date()
                    df.at[i, 'deadline'] = day_time
                else:
                    df.at[i, 'deadline'] = r.deadline
            except Exception as ex:
                function.text_entry_display(mes, "納期の変換に失敗しました元データを確認してください")
                return
        function.text_entry_display(mes, "数量の数値チェックを実行しています")
        df['quantity'] = df['quantity'].astype(str).replace({"枚": "", "kg": "", "KG": "", "Kg": "", "ｋｇ": "",
                                                             "ＫＧ": "", "㌧": "", "㎏": ""})
        df['length'] = df['length'].astype(str).replace({"c": "0", "C": "0", "ｃ": "0", "Ｃ": "0", "h": "0",
                                                         "H": "0", "ｈ": "0", "Ｈ": "0"})
        df['quantity'] = df['quantity'].apply(lambda x: Decimal(str(x)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))
        df['unit'] = "kg"
        function.text_entry_display(mes, "登録処理中です")
        float_l = ['quantity']
        date_l = ['deadline']
        ans = function.df_bulk_executor(df=df, table_name=table_name, proc_type="insert", col_lst_float=float_l,
                                        col_lst_date=date_l)
        if ans == "NG":
            function.text_entry_display(mes, "取込処理中にエラーが発生しました。")
            return
        item_search()
        function.text_entry_display(mes, "取込処理が完了しました")
        function.txt_box_val_del(mes, 5000)

    def item_order_list():
        site = cb_1.get()
        if site == "1:住商メタルワン鋼管":
            text_d = {'no': "flag_23", 'flag': "実行"}
            df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
            if not df_auto.empty:
                function.text_entry_display(mes, "すでに自給材パイプ注文（住商メタルワン鋼管）が実行されています。　処理完了後に行ってください")
                function.txt_box_val_del(mes, 5000)
                return
            text_d = {'site': "1:住商メタルワン鋼管"}
            match_d = {'site': "comp"}
            sort_d = {'order_number': True}
            df = function.df_read_sql_con(table_name=table_name, columns=col_l, text_dct_where=text_d,
                                          text_match_conditions=match_d, sort_dct=sort_d, row_count=False,
                                          unique_column="order_number")
            if df.empty:
                function.text_entry_display(mes, "処理を行うデータがありません")
                function.txt_box_val_del(mes, 5000)
                return
        elif site == "2:メタルワン西日本":
            text_d = {'no': "flag_18", 'flag': "実行"}
            df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
            if not df_auto.empty:
                function.text_entry_display(mes, "すでに自給材パイプ注文（メタルワン西日本）が実行されています。　処理完了後に行ってください")
                function.txt_box_val_del(mes, 5000)
                return
            text_d = {'site': "2:メタルワン西日本"}
            match_d = {'site': "comp"}
            sort_d = {'order_number': True}
            df = function.df_read_sql_con(table_name=table_name, columns=col_l, text_dct_where=text_d,
                                          text_match_conditions=match_d, sort_dct=sort_d, row_count=False,
                                          unique_column="order_number")
            if df.empty:
                function.text_entry_display(mes, "処理を行うデータがありません")
                function.txt_box_val_del(mes, 5000)
                return
        else:
            function.text_entry_display(mes, "サイトが選択されていません")
            function.txt_box_val_del(mes, 5000)
            return
        user_id, name, dt = function.user_data_get()
        IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
        file_dir = filedialog.asksaveasfilename(initialfile=f"自給材注文書_{site[2:]}_{str(dt.date())}", initialdir=IDir,
                                                title="保存箇所選択", filetypes=[("Excelファイル", "*.xlsx")])
        if len(file_dir) == 0:
            function.text_entry_display(mes, "処理をキャンセルしました")
            function.txt_box_val_del(mes, 5000)
            return
        function.text_entry_display(mes, "注文書作成処理中です")
        addr_file = function.file_keep_addr("帳票フォーマット保存先")
        addr_temp = function.file_keep_addr("temp保存場所")
        if site == "1:住商メタルワン鋼管":
            open_file = os.path.join(str(addr_file), "pipe_order_metal_one.xlsx")
        else:
            open_file = os.path.join(str(addr_file), "pipe_order_metal_one_nishi.xlsx")
        border = Border(top=Side(style='thin', color='000000'), bottom=Side(style='thin', color='000000'),
                        left=Side(style='thin', color='000000'), right=Side(style='thin', color='000000'))
        alignment_r = Alignment(horizontal='right', vertical='center')
        wb = openpyxl.load_workbook(open_file, read_only=False)
        ws = wb['Sheet1']
        ws.cell(row=2, column=16).value = str(dt.date())
        df = df.fillna("")
        for i, r in enumerate(df.itertuples()):
            ws.cell(row=19 + i, column=1).value = str(r.order_number)
            ws.cell(row=19 + i, column=2).value = str(r.parts_no)
            ws.cell(row=19 + i, column=3).value = str(r.mtrl_code)
            ws.cell(row=19 + i, column=4).value = str(r.standard)
            ws.cell(row=19 + i, column=5).value = str(r.inner_diameter)
            ws.cell(row=19 + i, column=6).value = str(r.width)
            ws.cell(row=19 + i, column=7).value = "x"
            ws.cell(row=19 + i, column=8).value = str(r.length)
            ws.cell(row=19 + i, column=9).value = str(r.quantity)
            ws.cell(row=19 + i, column=10).value = str(r.deadline)
            ws.cell(row=19 + i, column=11).value = str(r.delivery_destination)
            ws.merge_cells(start_row=19 + i, start_column=11, end_row=19 + i, end_column=14)
            ws.cell(row=19 + i, column=15).value = str(r.remarks)
            ws.merge_cells(start_row=19 + i, start_column=15, end_row=19 + i, end_column=17)
            ws.cell(row=19 + i, column=12).alignment = alignment_r
            for num_col in range(17):
                ws.cell(row=19 + i, column=1 + num_col).border = border
        df_stmp = function.df_read_sql_con(table_name=table_name_stamp, columns=col_l_stmp)
        # カヤ印生成
        df_stmp_ans_1 = df_stmp[(df_stmp['stamp_level'] == "作成_カヤ")]
        df_stmp_ans_2 = df_stmp[(df_stmp['stamp_level'] == "審査_カヤ")]
        df_stmp_ans_3 = df_stmp[(df_stmp['stamp_level'] == "承認_カヤ")]
        if not df_stmp_ans_1.empty:
            b_name = df_stmp_ans_1['department'].iloc[0]
            u_name = df_stmp_ans_1['seal_imprint'].iloc[0]
            stmp = function.stamp_seal_2(b_name, u_name)
            img_1 = openpyxl.drawing.image.Image(stmp)
            img_1.width = 3 * 22.25
            img_1.height = 2.5 * 19.8
            ws.add_image(img_1, 'Q13')
        if not df_stmp_ans_2.empty:
            b_name = df_stmp_ans_2['department'].iloc[0]
            u_name = df_stmp_ans_2['seal_imprint'].iloc[0]
            stmp = function.stamp_seal_2(b_name, u_name)
            img_2 = openpyxl.drawing.image.Image(stmp)
            img_2.width = 3 * 22.25
            img_2.height = 2.5 * 19.8
            ws.add_image(img_2, 'P13')
        if not df_stmp_ans_3.empty:
            b_name = df_stmp_ans_3['department'].iloc[0]
            u_name = df_stmp_ans_3['seal_imprint'].iloc[0]
            stmp = function.stamp_seal_2(b_name, u_name)
            img_3 = openpyxl.drawing.image.Image(stmp)
            img_3.width = 3 * 22.25
            img_3.height = 2.5 * 19.8
            ws.add_image(img_3, 'O13')
        # KLX印生成
        df_stmp_ans = df_stmp[(df_stmp['employee_no'] == str(user_id)) & (df_stmp['stamp_level'] == "作成")]
        if not df_stmp_ans.empty:
            b_name = df_stmp_ans['department'].iloc[0]
            u_name = df_stmp_ans['seal_imprint'].iloc[0]
            stmp = function.stamp_seal_1(b_name, u_name)
            img_1 = openpyxl.drawing.image.Image(stmp)
            img_1.width = 3.55 * 22.25
            img_1.height = 2.8 * 19.8
            ws.add_image(img_1, 'M13')
        df_stmp_ans = df_stmp[(df_stmp['stamp_level'] == "審査")]
        if not df_stmp_ans.empty:
            b_name = df_stmp_ans['department'].iloc[0]
            u_name = df_stmp_ans['seal_imprint'].iloc[0]
            stmp = function.stamp_seal_1(b_name, u_name)
            img_2 = openpyxl.drawing.image.Image(stmp)
            img_2.width = 3.55 * 22.25
            img_2.height = 2.8 * 19.8
            ws.add_image(img_2, 'L13')
        df_stmp_ans = df_stmp[(df_stmp['stamp_level'] == "承認")]
        if not df_stmp_ans.empty:
            b_name = df_stmp_ans['department'].iloc[0]
            u_name = df_stmp_ans['seal_imprint'].iloc[0]
            stmp = function.stamp_seal_1(b_name, u_name)
            img_3 = openpyxl.drawing.image.Image(stmp)
            img_3.width = 3.55 * 22.25
            img_3.height = 2.8 * 19.8
            ws.add_image(img_3, 'K13')
        if site == "1:住商メタルワン鋼管":
            save_file = os.path.join(str(addr_temp), "temp_pipe_1.xlsx")
        else:
            save_file = os.path.join(str(addr_temp), "temp_pipe_2.xlsx")
        wb.save(save_file)
        wb.save(file_dir + ".xlsx")
        wb.close()
        function.text_entry_display(mes, "注文書変換（PDF）処理中です")
        app = xw.App(visible=False)
        wb = xw.Book(save_file)
        sheet_names = [sheet.name for sheet in wb.sheets]
        for r in sheet_names:
            wb.to_pdf(path=file_dir + ".pdf", include=r, exclude=None, exclude_start_string='#', show=False)
            if site == "1:住商メタルワン鋼管":
                shutil.copy(file_dir + ".pdf", os.path.join(str(addr_temp), "temp_pipe_1.pdf"))
            else:
                shutil.copy(file_dir + ".pdf", os.path.join(str(addr_temp), "temp_pipe_2.pdf"))
        wb.close()
        app.quit()
        function.text_entry_display(mes, "注文書作成処理が完了しました。（同時に送信予定ファイルも保存しています）")
        function.txt_box_val_del(mes, 5000)

    def order_number_grant():
        site = cb_1.get()
        df_order = function.df_read_sql_con(table_name=table_name, columns=col_l, row_count=False,
                                            unique_column="order_number")
        text_d = {'order_id': "pipe"}
        match_d = {'order_id': "start"}
        df_hst = function.df_read_sql_con(table_name=table_name_hst, columns=col_l_hst, text_dct_where=text_d,
                                          text_match_conditions=match_d, row_count=False, unique_column="order_id")
        df_hst['order_code_year_month'] = df_hst['order_no'].str.slice(0, 4)
        dt = datetime.date.today()
        order_year = dt.strftime('%Y')[2:4]
        order_month = dt.strftime('%m')
        if not df_order.empty:
            if site == "1:住商メタルワン鋼管":
                df_order = df_order[df_order["order_number"].str.endswith("S")]
                if not df_order.empty:
                    df_order = df_order.sort_values(by=['order_number'], ascending=[False])
                    order = int(df_order['order_number'].iloc[0][4:6])
                    if order < 9:
                        order = str(order_year) + str(order_month) + "0" + str(order + 1) + "S"
                    else:
                        order = str(order_year) + str(order_month) + str(order + 1) + "S"
                else:
                    df_hst_ans = df_hst[(df_hst['order_code_year_month'] == str(order_year) + str(order_month))]
                    df_hst_ans = df_hst_ans[df_hst_ans["order_no"].str.endswith("S")]
                    if df_hst_ans.empty:
                        order = str(order_year) + str(order_month) + "01S"
                    else:
                        df_hst_ans = df_hst_ans.sort_values(by=['order_no'], ascending=[False])
                        order = int(df_hst_ans['order_no'].iloc[0][4:6])
                        if order < 9:
                            order = str(order_year) + str(order_month) + "0" + str(order + 1) + "S"
                        else:
                            order = str(order_year) + str(order_month) + str(order + 1) + "S"
            else:
                df_order = df_order[df_order["order_number"].str.endswith("M")]
                if not df_order.empty:
                    df_order = df_order.sort_values(by=['order_number'], ascending=[False])
                    order = int(df_order['order_number'].iloc[0][4:6])
                    if order < 9:
                        order = str(order_year) + str(order_month) + "0" + str(order + 1) + "M"
                    else:
                        order = str(order_year) + str(order_month) + str(order + 1) + "M"
                else:
                    df_hst_ans = df_hst[(df_hst['order_code_year_month'] == str(order_year) + str(order_month))]
                    df_hst_ans = df_hst_ans[df_hst_ans["order_no"].str.endswith("M")]
                    if df_hst_ans.empty:
                        order = str(order_year) + str(order_month) + "01M"
                    else:
                        df_hst_ans = df_hst_ans.sort_values(by=['order_no'], ascending=[False])
                        order = int(df_hst_ans['order_no'].iloc[0][4:6])
                        if order < 9:
                            order = str(order_year) + str(order_month) + "0" + str(order + 1) + "M"
                        else:
                            order = str(order_year) + str(order_month) + str(order + 1) + "M"
        else:
            if site == "1:住商メタルワン鋼管":
                df_hst_ans = df_hst[(df_hst['order_code_year_month'] == str(order_year) + str(order_month))]
                df_hst_ans = df_hst_ans[df_hst_ans["order_no"].str.endswith("S")]
                if df_hst_ans.empty:
                    order = str(order_year) + str(order_month) + "01S"
                else:
                    df_hst_ans = df_hst_ans.sort_values(by=['order_no'], ascending=[False])
                    order = int(df_hst_ans['order_no'].iloc[0][4:6])
                    if order < 9:
                        order = str(order_year) + str(order_month) + "0" + str(order + 1) + "S"
                    else:
                        order = str(order_year) + str(order_month) + str(order + 1) + "S"
            else:
                df_hst_ans = df_hst[(df_hst['order_code_year_month'] == str(order_year) + str(order_month))]
                df_hst_ans = df_hst_ans[df_hst_ans["order_no"].str.endswith("M")]
                if df_hst_ans.empty:
                    order = str(order_year) + str(order_month) + "01M"
                else:
                    df_hst_ans = df_hst_ans.sort_values(by=['order_no'], ascending=[False])
                    order = int(df_hst_ans['order_no'].iloc[0][4:6])
                    if order < 9:
                        order = str(order_year) + str(order_month) + "0" + str(order + 1) + "M"
                    else:
                        order = str(order_year) + str(order_month) + str(order + 1) + "M"
        return order

    def on_select(ev):
        item = tree.focus()
        if item == "":
            return
        values = tree.item(item, "values")
        values = list(values)
        for i, r in enumerate(tb_l):
            r.delete(0, tk.END)
            r.insert(0, values[i])
        global saved_selection
        saved_selection = tree.selection()

    table_name = 't_material_order.order_list_pipe'
    table_name_hst = "t_material_order.order_hst"
    table_name_basic = 'm_basic_unit.mtrl_basic_list'
    table_name_stamp = "m_code.stamp_create_list"
    table_name_auto = "t_automatic_processing.auto_start_flag"
    col_l = 'order_number, parts_no, mtrl_code, standard, inner_diameter, width, length, quantity, unit, deadline, '
    col_l += 'delivery_destination, remarks, site'
    col_l_hst = 'order_id, order_no'
    col_l_basic = ''
    col_l_stmp = 'employee_no, stamp_level, department, seal_imprint'
    sub_win, sub_frm = function.sub_win_generate_main(window, title, __file__)
    l_tree_metal_one = ["注文番号", "部品番号", "材料コード", "材質", "径", "巾", "長さ", "数量", "納期", "納品場所", "備考"]
    l_tree_metal_one_nishi = ["注文番号", "部品番号", "材料コード", "材質", "径", "巾", "長さ", "数量", "納期", "納品場所",
                              "備考"]
    txt_l = ["1:住商メタルワン鋼管", "2:メタルワン西日本"]
    list_box_l = [sub_frm, "サイト", 15, 10, 10, 70, 30, 15, 90, 10, 200, 30, txt_l, lambda event: display_type(), None]
    ct_1, cb_1 = function.list_box(list_box_l)
    tb_l = []
    txt_box_l = [sub_frm, "注文番号", 15, 10, 460, 100, 30, 15, 110, 460, 120, 30]
    tb_1 = function.txt_box(txt_box_l)
    tb_l.append(tb_1)
    txt_box_l = [sub_frm, "部品番号", 15, 250, 460, 100, 30, 15, 360, 460, 150, 30]
    tb_2 = function.txt_box(txt_box_l)
    tb_l.append(tb_2)
    txt_box_l = [sub_frm, "材料CD", 15, 530, 460, 80, 30, 15, 620, 460, 100, 30]
    tb_3 = function.txt_box(txt_box_l)
    tb_l.append(tb_3)
    txt_box_l = [sub_frm, "材質", 15, 740, 460, 50, 30, 15, 800, 460, 200, 30]
    tb_4 = function.txt_box(txt_box_l)
    tb_l.append(tb_4)
    txt_box_l = [sub_frm, "径", 15, 10, 500, 50, 30, 15, 70, 500, 50, 30]
    tb_5 = function.txt_box(txt_box_l)
    tb_l.append(tb_5)
    txt_box_l = [sub_frm, "巾", 15, 140, 500, 30, 30, 15, 180, 500, 70, 30]
    tb_6 = function.txt_box(txt_box_l)
    tb_l.append(tb_6)
    txt_box_l = [sub_frm, "長さ", 15, 270, 500, 50, 30, 15, 330, 500, 70, 30]
    tb_7 = function.txt_box(txt_box_l)
    tb_l.append(tb_7)
    txt_box_l = [sub_frm, "数量", 15, 420, 500, 50, 30, 15, 480, 500, 100, 30]
    tb_8 = function.txt_box(txt_box_l)
    tb_l.append(tb_8)
    txt_box_l = [sub_frm, "単位", 15, 600, 500, 50, 30, 15, 660, 500, 50, 30]
    tb_9 = function.txt_box(txt_box_l)
    tb_l.append(tb_9)
    txt_box_l = [sub_frm, "納期", 15, 730, 500, 50, 30, 15, 790, 500, 120, 30]
    tb_10 = function.txt_box(txt_box_l)
    tb_10.bind("<FocusOut>", lambda event: function.check_and_format_date(tb_10, mes))
    tb_l.append(tb_10)
    txt_box_l = [sub_frm, "納品場所", 15, 920, 500, 100, 30, 15, 1030, 500, 200, 30]
    tb_11 = function.txt_box(txt_box_l)
    tb_l.append(tb_11)
    txt_box_l = [sub_frm, "備考", 15, 10, 540, 50, 30, 15, 70, 540, 500, 30]
    tb_12 = function.txt_box(txt_box_l)
    tb_l.append(tb_12)
    sub_btn1 = ttk.Button(sub_frm, text="明細追加・修正", width=100, command=item_update)
    sub_btn1.place(x=1100, y=540, width=100, height=30, anchor=tk.NW)
    sub_btn2 = ttk.Button(sub_frm, text="登録のみ処理", width=100, command=item_list_insert)
    sub_btn2.place(x=1100, y=610, width=100, height=30, anchor=tk.NW)
    sub_btn3 = ttk.Button(sub_frm, text="注文+登録処理", width=100, command=item_list_order_insert)
    sub_btn3.place(x=1220, y=610, width=100, height=30, anchor=tk.NW)
    sub_btn4 = ttk.Button(sub_frm, text="データ取込", width=100, command=item_import)
    sub_btn4.place(x=1220, y=10, width=100, height=30, anchor=tk.NW)
    sub_btn5 = ttk.Button(sub_frm, text="注文書出力", width=100, command=item_order_list)
    sub_btn5.place(x=1220, y=540, width=100, height=30, anchor=tk.NW)
    sub_btn6 = ttk.Button(sub_frm, text="内容削除", width=100, command=item_delete)
    sub_btn6.place(x=20, y=610, width=100, height=30, anchor=tk.NW)
    mes = ttk.Entry(sub_frm, font=("", 15))
    mes.place(x=20, y=650, width=1300, height=30, anchor=tk.NW)
    display_type()
