import os
import datetime
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
import tkinter.filedialog as filedialog
import shutil
from decimal import Decimal, ROUND_HALF_UP

import numpy as np
import pandas as pd
import numpy
import openpyxl
from openpyxl.drawing.image import Image
import xlwings as xw


from program import p_function_list as function

def open(window, title):
    # 修正
    def btn1_click():
        site = cb_1.get()
        if site == "":
            function.text_entry_display(mes, "サイトが選択されていません")
            function.txt_box_val_del(mes, 5000)
            return
        if site != "1:海田工場":
            if site != "2:三刀屋金属":
                if site != "3:フォースワン":
                    function.text_entry_display(mes, "存在しないサイトになっています")
                    function.txt_box_val_del(mes, 5000)
                    return
        if site == "1:海田工場":
            text_d = {'no': "flag_4", 'flag': "実行"}
            df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
            if not df_auto.empty:
                function.text_entry_display(mes, "すでに日特材発注_海田が実行されています。　処理完了後に行ってください")
                function.txt_box_val_del(mes, 5000)
                return
        elif site == "2:三刀屋金属":
            text_d = {'no': "flag_4", 'flag': "実行"}
            df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
            if not df_auto.empty:
                function.text_entry_display(mes, "すでに日特材発注_三刀屋が実行されています。　処理完了後に行ってください")
                function.txt_box_val_del(mes, 5000)
                return
        elif site == "3:フォースワン":
            text_d = {'no': "flag_4", 'flag': "実行"}
            df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
            if not df_auto.empty:
                function.text_entry_display(mes, "すでに日特材発注_フォースワンが実行されています。　処理完了後に行ってください")
                function.txt_box_val_del(mes, 5000)
                return
        item = tree.focus()
        if item == "":
            function.text_entry_display(mes, "修正対象が選択されていません")
            function.txt_box_val_del(mes, 5000)
            return
        function.text_entry_display(mes, "修正処理中です")
        text_l = []
        for i, r in enumerate(tb_l):
            text_l.append(r.get())
        values = tree.item(item, "values")
        values = list(values)
        text_d = {'parts_no': text_l[1], 'mtrl_code': text_l[2], 'standard': text_l[3], 'thickness': text_l[4],
                  'width': text_l[5], 'length': text_l[6], 'quantity': text_l[7], 'unit': text_l[8],
                  'deadline': text_l[9], 'delivery_destination': text_l[10], 'remarks': text_l[11]}
        search_d = {"order_number": values[0]}
        try:
            function.text_executor(table_name=table_name, insert_text_dct=text_d, search_columns_dct=search_d)
        except Exception as ex:
            ans = function.error_proc(contents=str(ex), er_code="ER004", end_process="return")
            function.text_entry_display(mes, "システムエラーが発生しました")
            return
        btn7_click()
        if saved_selection:
            tree.selection_add(saved_selection)
            tree.focus(saved_selection)
            tree.selection_set(saved_selection)
        function.text_entry_display(mes, "修正処理が完了しました")
        function.txt_box_val_del(mes, 5000)

    # 登録処理
    def btn2_click():
        function.text_entry_display(mes, "登録処理中です")
        site = cb_1.get()
        if site == "":
            function.text_entry_display(mes, "サイトが選択されていません")
            function.txt_box_val_del(mes, 5000)
            return
        if site != "1:海田工場":
            if site != "2:三刀屋金属":
                if site != "3:フォースワン":
                    function.text_entry_display(mes, "存在しないサイトになっています")
                    function.txt_box_val_del(mes, 5000)
                    return
        addr_dir = function.file_keep_addr("temp保存場所")
        addr_net_dir = function.file_keep_addr("注文書_日特")
        if site == "1:海田工場":
            text_d = {'no': "flag_4", 'flag': "実行"}
            df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
            if not df_auto.empty:
                function.text_entry_display(mes, "すでに日特材発注_海田が実行されています。　処理完了後に行ってください")
                function.txt_box_val_del(mes, 5000)
                return
            text_d = {'site': "海田工場"}
            site_name = "海田工場"
            excel_file = os.path.join(str(addr_dir), "temp_alm_kaita.xlsx")
            pdf_file = os.path.join(str(addr_dir), "temp_alm_kaita.pdf")
        elif site == "2:三刀屋金属":
            text_d = {'no': "flag_4", 'flag': "実行"}
            df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
            if not df_auto.empty:
                function.text_entry_display(mes, "すでに日特材発注_三刀屋が実行されています。　処理完了後に行ってください")
                function.txt_box_val_del(mes, 5000)
                return
            text_d = {'site': "三刀屋金属"}
            site_name = "三刀屋金属"
            excel_file = os.path.join(str(addr_dir), "temp_alm_mitoya.xlsx")
            pdf_file = os.path.join(str(addr_dir), "temp_alm_mitoya.pdf")
        elif site == "3:フォースワン":
            text_d = {'no': "flag_4", 'flag': "実行"}
            df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
            if not df_auto.empty:
                function.text_entry_display(mes, "すでに日特材発注_フォースワンが実行されています。　処理完了後に行ってください")
                function.txt_box_val_del(mes, 5000)
                return
            text_d = {'site': "フォースワン"}
            site_name = "フォースワン"
            excel_file = os.path.join(str(addr_dir), "temp_alm_force.xlsx")
            pdf_file = os.path.join(str(addr_dir), "temp_alm_force.pdf")
        else:
            function.text_entry_display(mes, "システムエラーが発生しました")
            return
        sort_d = {'order_number': True}
        match_d = {'site': "comp"}
        df = function.df_read_sql_con(table_name=table_name, columns=col_l, text_dct_where=text_d,
                                      text_match_conditions=match_d, sort_dct=sort_d, row_count=False)
        if df.empty:
            function.text_entry_display(mes, "処理を行う内容がありません")
            function.txt_box_val_del(mes, 5000)
            return
        txt = "このボタンは履歴登録のみを行います。\n注文書の送信を行う場合には「注文+登録」で処理を行ってください。\n処理を続けますか?"
        ans = messagebox.askyesno("確認", txt)
        if ans is False:
            function.text_entry_display(mes, "処理をキャンセルしました")
            function.txt_box_val_del(mes, 5000)
            return
        function.text_entry_display(mes, f"承認済みの注文書（{site_name}）を選択してください")
        IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
        subject_file = filedialog.askopenfilename(initialfile="", initialdir=IDir, title="ファイル選択",
                                                  filetypes=[("PDFファイル", "*.pdf")])
        if len(subject_file) == 0:
            function.text_entry_display(mes, "処理をキャンセルしました")
            function.txt_box_val_del(mes, 5000)
            return
        function.text_entry_display(mes, "注文書転送処理中です")
        user_id, name, dt = function.user_data_get()
        # 注文書転送
        pdf_file_net = os.path.join(str(addr_net_dir), f"日特向け注文書_{site_name}_{str(dt.date())}.pdf")
        shutil.copy(pdf_file, pdf_file_net)
        os.remove(pdf_file)
        # hst追加
        function.text_entry_display(mes, "履歴登録処理中です")
        df.columns = ['order_no', 'parts_no', 'material_code', 'standard', 'thickness', 'width', 'length', 'quantity',
                      'unit', 'deadline', 'delivery_destination', 'remarks', 'order_source']
        year = dt.date().strftime('%Y')[2:4]
        month = dt.date().strftime('%m')
        id_year = "alm_" + str(year) + str(month)
        text_d = {'order_id': id_year}
        match_d = {'order_id': "start"}
        sort_d = {'order_id': False}
        df_hst = function.df_read_sql_con(table_name=table_name_hst, columns=col_l_hst, text_dct_where=text_d,
                                          text_match_conditions=match_d, sort_dct=sort_d, row_count=False,
                                          unique_column='order_id')
        if not df_hst.empty:
            id_no = df_hst['order_id'].iloc[0]
            id_no = int(id_no[8:14])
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
            no = int(order_id[8:14])
            if no < 9:
                order_id = order_id[0:8] + "00000" + str(no + 1)
            elif no < 99:
                order_id = order_id[0:8] + "0000" + str(no + 1)
            elif no < 999:
                order_id = order_id[0:8] + "000" + str(no + 1)
            elif no < 9999:
                order_id = order_id[0:8] + "00" + str(no + 1)
            elif no < 99999:
                order_id = order_id[0:8] + "0" + str(no + 1)
            else:
                order_id = order_id[0:8] + str(no + 1)
        df['processor'] = str(user_id) + "_" + name
        df['processing_date'] = dt
        float_l = ['quantity']
        date_l = ['deadline']
        ans = function.df_bulk_executor(df=df, table_name=table_name_hst, proc_type="insert", col_lst_float=float_l,
                                        col_lst_date=date_l)
        if ans == "NG":
            function.text_entry_display(mes, "登録処理中にエラーが発生しました。")
            return
        function.text_entry_display(mes, "履歴登録明細削除処理中です")
        del_d = {'site': site_name}
        function.tb_sql_delete(table_name=table_name, where_dict=del_d)
        btn7_click()
        function.text_entry_display(mes, f"登録処理が完了しました_{site_name}")
        function.txt_box_val_del(mes, 5000)

    # 反映+登録処理
    def btn3_click():
        function.text_entry_display(mes, "登録処理中です")
        site = cb_1.get()
        if site == "":
            function.text_entry_display(mes, "サイトが選択されていません")
            function.txt_box_val_del(mes, 5000)
            return
        if site != "1:海田工場":
            if site != "2:三刀屋金属":
                if site != "3:フォースワン":
                    function.text_entry_display(mes, "存在しないサイトになっています")
                    function.txt_box_val_del(mes, 5000)
                    return
        addr_dir = function.file_keep_addr("temp保存場所")
        if site == "1:海田工場":
            text_d = {'no': "flag_4", 'flag': "実行"}
            df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
            if not df_auto.empty:
                function.text_entry_display(mes, "すでに日特材発注_海田が実行されています。　処理完了後に行ってください")
                function.txt_box_val_del(mes, 5000)
                return
            text_d = {'site': "海田工場"}
            site_name = "海田工場"
            excel_file = os.path.join(str(addr_dir), "temp_alm_kaita.xlsx")
            pdf_file = os.path.join(str(addr_dir), "temp_alm_kaita.pdf")
        elif site == "2:三刀屋金属":
            text_d = {'no': "flag_4", 'flag': "実行"}
            df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
            if not df_auto.empty:
                function.text_entry_display(mes, "すでに日特材発注_三刀屋が実行されています。　処理完了後に行ってください")
                function.txt_box_val_del(mes, 5000)
                return
            text_d = {'site': "三刀屋金属"}
            site_name = "三刀屋金属"
            excel_file = os.path.join(str(addr_dir), "temp_alm_mitoya.xlsx")
            pdf_file = os.path.join(str(addr_dir), "temp_alm_mitoya.pdf")
        elif site == "3:フォースワン":
            text_d = {'no': "flag_4", 'flag': "実行"}
            df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
            if not df_auto.empty:
                function.text_entry_display(mes, "すでに日特材発注_フォースワンが実行されています。　処理完了後に行ってください")
                function.txt_box_val_del(mes, 5000)
                return
            text_d = {'site': "フォースワン"}
            site_name = "フォースワン"
            excel_file = os.path.join(str(addr_dir), "temp_alm_force.xlsx")
            pdf_file = os.path.join(str(addr_dir), "temp_alm_force.pdf")
        else:
            function.text_entry_display(mes, "システムエラーが発生しました")
            return
        sort_d = {'order_number': True}
        match_d = {'site': "comp"}
        df = function.df_read_sql_con(table_name=table_name, columns=col_l, text_dct_where=text_d,
                                      text_match_conditions=match_d, sort_dct=sort_d, row_count=False)
        if df.empty:
            function.text_entry_display(mes, "処理を行う内容がありません")
            function.txt_box_val_del(mes, 5000)
            return
        if not os.path.isfile(excel_file):
            msg_text = f"送信用の注文書（excel）の生成が行われていません。　注文書作成を行ってください。（{site_name})"
            function.text_entry_display(mes, msg_text)
            return
        if not os.path.isfile(pdf_file):
            msg_text = f"送信用の注文書（pdf）の生成が行われていません。　注文書作成を行ってください。（{site_name})"
            function.text_entry_display(mes, msg_text)
            return
        function.text_entry_display(mes, f"承認済みの注文書（{site_name}）を選択してください")
        IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
        subject_file = filedialog.askopenfilename(initialfile="", initialdir=IDir, title="ファイル選択",
                                                  filetypes=[("PDFファイル", "*.pdf")])
        if len(subject_file) == 0:
            function.text_entry_display(mes, "処理をキャンセルしました")
            function.txt_box_val_del(mes, 5000)
            return
        function.text_entry_display(mes, "注文書転送処理中です")
        shutil.copy(excel_file, os.path.join(str(addr_dir), f"日特向け注文書_{site_name}.xlsx"))
        os.remove(excel_file)
        shutil.copy(pdf_file, os.path.join(str(addr_dir), f"日特向け注文書_{site_name}.pdf"))
        os.remove(pdf_file)
        function.text_entry_display(mes, "外部実行フラグ処理中です")
        if site == "1:海田工場":
            function.auto_flag("flag_4", "実行", None)
        elif site == "2:三刀屋金属":
            function.auto_flag("flag_3", "実行", None)
        elif site == "3:フォースワン":
            function.auto_flag("flag_2", "実行", None)
        else:
            function.text_entry_display(mes, "実行フラグ変更中にエラーが発生しました")
            return
        msg_text = f"日特材注文({site_name})の実行フラグを立てました。　　処理完了のメールが届くまで今しばらくお待ちください。"
        function.text_entry_display(mes, msg_text)

    # インポート
    def btn4_click():
        site = cb_1.get()
        if site == "":
            function.text_entry_display(mes, "サイトが選択されていません")
            function.txt_box_val_del(mes, 5000)
            return
        if site != "1:海田工場":
            if site != "2:三刀屋金属":
                if site != "3:フォースワン":
                    function.text_entry_display(mes, "存在しないサイトになっています")
                    function.txt_box_val_del(mes, 5000)
                    return
        if site == "1:海田工場":
            text_d = {'no': "flag_4", 'flag': "実行"}
            df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
            if not df_auto.empty:
                function.text_entry_display(mes, "すでに日特材発注_海田が実行されています。　処理完了後に行ってください")
                function.txt_box_val_del(mes, 5000)
                return
            col = ["部品番号", "材料コード", "材質", "板厚", "巾", "長さ", "数量", "納期", "納品場所", "備考"]
            df = pd.DataFrame("", index=range(10000), columns=col)
            df = function.sheet_create_to_dataframe(sub_win, title, df=df)
            if df.empty:
                function.text_entry_display(mes, "取込処理をキャンセルしました")
                function.txt_box_val_del(mes, 5000)
                return
            df = df.fillna("")
            df = df[~(df == "").all(axis=1)]
            """
            function.text_entry_display(mes, "注文を追記して上書き保存してください")
            open_file = os.path.join(os.getcwd(), "program_flag", "form", "order_list_alumi_kaita.xlsx")
            App1 = xw.App()
            App1.books.open(open_file)
            App1.activate(steal_focus=False)
            msg_text = "処理を実行させる場合には、「OK」をクリックし、\nキャンセルの場合には「NO」をクリックしてください"
            ans = messagebox.askyesno("注意", msg_text)
            if ans is False:
                App1.kill()
                function.text_entry_display(mes, "取込処理をキャンセルしました")
                function.txt_box_val_del(mes, 5000)
                return
            App1.kill()
            df = pd.read_excel(open_file, sheet_name="Sheet1", header=0, engine='openpyxl')
            """
            df = df.replace(np.nan, "")
            df = df.replace("NaN", "")
            df.columns = ['parts_no', 'mtrl_code', 'standard', 'thickness', 'width', 'length', 'quantity',
                          'deadline', 'delivery_destination', 'remarks']
            first_no = "K"
            df['site'] = "海田工場"
        elif site == "2:三刀屋金属":
            text_d = {'no': "flag_4", 'flag': "実行"}
            df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
            if not df_auto.empty:
                function.text_entry_display(mes, "すでに日特材発注_三刀屋が実行されています。　処理完了後に行ってください")
                function.txt_box_val_del(mes, 5000)
                return
            msg_text = "取込するファイル（三刀屋金属より送られてきた注文書）を選んでください。　　（読み取りを行うファイルのシート名を「import」へ変更してください）"
            function.text_entry_display(mes, msg_text)
            df = function.df_read_excel_or_csv_con(excel_columns_row=18, data_start_row=0, import_sheet_name="import")
            if not isinstance(df, pd.DataFrame):
                function.text_entry_display(mes, df)
                return
            df = df[df.columns[:12]]
            df.columns = ['order_number', 'parts_no', 'mtrl_code', 'standard', 'thickness', 'width', 'dammy_1',
                          'length', 'quantity', 'deadline', 'delivery_destination', 'remarks']
            df = df.dropna(subset=['quantity'])
            df['width'] = df['width'].astype("int").astype("str")
            df['length'] = df['length'].astype("int").astype("str")
            df = df.replace(np.nan, "")
            df = df.replace("NaN", "")
            df = df.fillna("")
            df = df.drop(columns=['dammy_1'], axis=1)
            first_no = "M"
            df['site'] = "三刀屋金属"
        elif site == "3:フォースワン":
            text_d = {'no': "flag_4", 'flag': "実行"}
            df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
            if not df_auto.empty:
                function.text_entry_display(mes, "すでに日特材発注_フォースワンが実行されています。　処理完了後に行ってください")
                function.txt_box_val_del(mes, 5000)
                return
            msg_text = "取込するファイル（フォースワンより送られてきた注文書）を選んでください　　（読み取りを行うファイルのシート名を「import」へ変更してください）"
            function.text_entry_display(mes, msg_text)
            df = function.df_read_excel_or_csv_con(excel_columns_row=18, data_start_row=0, import_sheet_name="import")
            if not isinstance(df, pd.DataFrame):
                function.text_entry_display(mes, df)
                return
            df = df[df.columns[:12]]
            df.columns = ['order_number', 'parts_no', 'mtrl_code', 'standard', 'thickness', 'width', 'dammy_1',
                          'length', 'quantity', 'deadline', 'delivery_destination', 'remarks']
            df = df.dropna(subset=['quantity'])
            df['width'] = df['width'].astype("int").astype("str")
            df['length'] = df['length'].astype("int").astype("str")
            df = df.replace(np.nan, "")
            df = df.replace("NaN", "")
            df = df.fillna("")
            df = df.drop(columns=['dammy_1'], axis=1)
            first_no = "F"
            df['site'] = "フォースワン"
        else:
            function.text_entry_display(mes, "存在しないサイトが検出されました")
            return
        if site != "3:フォースワン":
            user_id, name, dt = function.user_data_get()
            year = dt.date().strftime('%Y')[2:4]
            month = dt.date().strftime('%m')
            df_hst = function.df_read_sql_con(table_name=table_name_hst, columns=col_l_hst, row_count=False,
                                              unique_column="order_id")
            df_hst['order_code_year_month'] = df_hst['order_no'].str.slice(0, 5)
            df_hst = df_hst[(df_hst['order_code_year_month'] == first_no + str(year) + str(month))]
            df_hst = df_hst.sort_values('order_no', ascending=False)
            if not df_hst.empty:
                id_no = df_hst['order_no'].iloc[0]
                id_no = int(id_no[5:])
                if id_no < 9:
                    order_no = first_no + str(year) + str(month) + "0" + str(id_no + 1)
                else:
                    order_no = first_no + str(year) + str(month) + str(id_no + 1)
            else:
                order_no = first_no + str(year) + str(month) + "01"
            df['order_number'] = ""
            df = df.reset_index(drop=True)
            for i, r in enumerate(df.itertuples()):
                df.at[i, 'order_number'] = order_no
                no = int(order_no[5:])
                if no < 9:
                    order_no = order_no[0:5] + "0" + str(no + 1)
                else:
                    order_no = order_no[0:5] + str(no + 1)
        for r in df.itertuples():
            if isinstance(r.deadline, datetime.datetime):
                day_time = r.deadline.date()
                df.loc[(df['order_number'] == r.order_number), 'deadline'] = day_time
            elif isinstance(r.deadline, int):
                day_time = (datetime.datetime(1899, 12, 30) + datetime.timedelta(r.deadline)).strftime('%Y-%m-%d')
                df.loc[(df['order_number'] == r.order_number), 'deadline'] = day_time
            elif isinstance(r.deadline, float):
                day_time = (datetime.datetime(1899, 12, 30) + datetime.timedelta(int(r.deadline))).strftime('%Y-%m-%d')
                df.loc[(df['order_number'] == r.order_number), 'deadline'] = day_time
            elif isinstance(r.deadline, str):
                day_time = str(r.deadline).replace("-", "").replace("/", "").replace("年", "").replace("月","").replace("日", "")
                if len(day_time) == 4 or len(day_time) == 3:
                    year_day = dt.strftime('%Y')
                    day_time = datetime.datetime.strptime(str(year_day) + str(day_time), "%Y%m%d").date()
                else:
                    day_time = datetime.datetime.strptime(str(day_time), "%Y%m%d").date()
                df.loc[(df['order_number'] == r.order_number), 'deadline'] = day_time
            else:
                function.text_entry_display(mes, f"エラー　納期の変換に失敗しました。　内容を確認してください_{str(r.deadline)}")
                function.txt_box_val_del(mes, 5000)
                return
        df['quantity'] = df['quantity'].astype(str).replace({"枚": "", "kg": "", "KG": "", "Kg": "", "ｋｇ": "",
                                                             "ＫＧ": "", "㌧": ""})
        df['quantity'] = df['quantity'].apply(round_decimal)
        df['unit'] = "枚"
        df['length'] = df['length'].astype(str).replace({"c": "0", "C": "0", "ｃ": "0", "Ｃ": "0", "h": "0",
                                                         "H": "0", "ｈ": "0", "Ｈ": "0"})
        df_basic = function.df_read_sql_con(table_name=table_name_basic, columns=col_l_basic, row_count=False,
                                            unique_column="mtrl_no")
        for r in df.itertuples():
            ans = df_basic[(df_basic['mtrl_code'] == r.mtrl_code)]
            if not ans.empty:
                df.loc[(df['order_number'] == r.order_number), 'unit'] = r.unit
        float_l = ['quantity']
        date_l = ['deadline']
        ans = function.df_bulk_executor(df=df, table_name=table_name, proc_type="insert", col_lst_float=float_l,
                                        col_lst_date=date_l)
        if ans == "NG":
            function.text_entry_display(mes, "取込処理中にエラーが発生しました。")
            return
        btn7_click()
        function.text_entry_display(mes, "取込処理が完了しました")
        function.txt_box_val_del(mes, 5000)

    # 注文書出力
    def btn5_click():
        function.text_entry_display(mes, "注文書出力処理中です")
        site = cb_1.get()
        if site == "":
            function.text_entry_display(mes, "サイトが選択されていません")
            function.txt_box_val_del(mes, 5000)
            return
        if site != "1:海田工場":
            if site != "2:三刀屋金属":
                if site != "3:フォースワン":
                    function.text_entry_display(mes, "存在しないサイトになっています")
                    function.txt_box_val_del(mes, 5000)
                    return
        addr_file = function.file_keep_addr("帳票フォーマット保存先")
        addr_temp = function.file_keep_addr("temp保存場所")
        if site == "1:海田工場":
            text_d = {'no': "flag_4", 'flag': "実行"}
            df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
            if not df_auto.empty:
                function.text_entry_display(mes, "すでに日特材発注_海田が実行されています。　処理完了後に行ってください")
                function.txt_box_val_del(mes, 5000)
                return
            text_d = {'site': "海田工場"}
            file_name = "海田工場"
            open_file = os.path.join(str(addr_file), 'alumi_order_kaita.xlsx')
            temp_file = os.path.join(str(addr_temp), 'temp_alm_kaita.xlsx')
            temp_pdf_file = os.path.join(str(addr_temp), 'temp_alm_kaita.pdf')
        elif site == "2:三刀屋金属":
            text_d = {'no': "flag_4", 'flag': "実行"}
            df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
            if not df_auto.empty:
                function.text_entry_display(mes, "すでに日特材発注_三刀屋が実行されています。　処理完了後に行ってください")
                function.txt_box_val_del(mes, 5000)
                return
            text_d = {'site': "三刀屋金属"}
            file_name = "三刀屋金属"
            open_file = os.path.join(str(addr_file), "alumi_order_mitoya.xlsx")
            temp_file = os.path.join(str(addr_temp), "temp_alm_mitoya.xlsx")
            temp_pdf_file = os.path.join(str(addr_temp), 'temp_alm_mitoya.pdf')
        elif site == "3:フォースワン":
            text_d = {'no': "flag_4", 'flag': "実行"}
            df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
            if not df_auto.empty:
                function.text_entry_display(mes, "すでに日特材発注_フォースワンが実行されています。　処理完了後に行ってください")
                function.txt_box_val_del(mes, 5000)
                return
            text_d = {'site': "フォースワン"}
            file_name = "フォースワン"
            open_file = os.path.join(str(addr_file), "alumi_order_forceone.xlsx")
            temp_file = os.path.join(str(addr_temp), "temp_alm_force.xlsx")
            temp_pdf_file = os.path.join(str(addr_temp), 'temp_alm_force.pdf')
        else:
            function.text_entry_display(mes, "サイトを選択してください")
            return
        sort_d = {'order_number': True}
        match_d = {'site': "comp"}
        df = function.df_read_sql_con(table_name=table_name, columns=col_l, text_dct_where=text_d,
                                      text_match_conditions=match_d, sort_dct=sort_d, fillna_execution=True)
        df['quantity'] = df['quantity'].map(lambda x: Decimal(str(x)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))
        if df.empty:
            function.text_entry_display(mes, "処理を行うデータがありません")
            function.txt_box_val_del(mes, 5000)
            return
        user_id, name, dt = function.user_data_get()
        IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
        dt = datetime.date.today()
        file_dir = filedialog.asksaveasfilename(initialfile=f"注文書_日本特殊塗料_{file_name}_" + str(dt), initialdir=IDir,
                                                title="保存箇所選択", filetypes=[("Excelファイル", "*.xlsx")])
        if len(file_dir) == 0:
            function.text_entry_display(mes, "処理をキャンセルしました")
            function.txt_box_val_del(mes, 5000)
            return
        function.text_entry_display(mes, "注文書作成処理中です")
        df_stmp = function.df_read_sql_con(table_name=table_name_stamp, columns=col_l_stmp)

        wb = openpyxl.load_workbook(open_file, read_only=False)
        ws = wb['Sheet1']
        if site == "1:海田工場":
            ws.cell(row=3, column=13).value = dt
            for i, r in enumerate(df.itertuples()):
                ws.cell(row=18 + i, column=1).value = str(r.order_number)
                ws.cell(row=18 + i, column=2).value = str(r.parts_no)
                ws.cell(row=18 + i, column=3).value = str(r.mtrl_code)
                ws.cell(row=18 + i, column=4).value = str(r.standard)
                ws.cell(row=18 + i, column=5).value = str(r.thickness)
                ws.cell(row=18 + i, column=6).value = str(r.width)
                ws.cell(row=18 + i, column=8).value = str(r.length)
                ws.cell(row=18 + i, column=9).value = str(r.quantity)
                ws.cell(row=18 + i, column=10).value = str(r.deadline)
                ws.cell(row=18 + i, column=11).value = str(r.delivery_destination)
                ws.cell(row=18 + i, column=12).value = str(r.remarks)
            df_stmp_ans = df_stmp[(df_stmp['employee_no'] == str(user_id)) & (df_stmp['stamp_level'] == "作成")]
            if not df_stmp_ans.empty:
                b_name = df_stmp_ans['department'].iloc[0]
                u_name = df_stmp_ans['seal_imprint'].iloc[0]
                stmp = function.stamp_seal_1(b_name, u_name)
                img_1 = openpyxl.drawing.image.Image(stmp)
                img_1.width = 4.1 * 22.25
                img_1.height = 3 * 19.8
                ws.add_image(img_1, 'N12')
            df_stmp_ans = df_stmp[(df_stmp['stamp_level'] == "審査")]
            if not df_stmp_ans.empty:
                b_name = df_stmp_ans['department'].iloc[0]
                u_name = df_stmp_ans['seal_imprint'].iloc[0]
                stmp = function.stamp_seal_1(b_name, u_name)
                img_2 = openpyxl.drawing.image.Image(stmp)
                img_2.width = 4.1 * 22.25
                img_2.height = 3 * 19.8
                ws.add_image(img_2, 'M12')
            df_stmp_ans = df_stmp[(df_stmp['stamp_level'] == "承認")]
            if not df_stmp_ans.empty:
                b_name = df_stmp_ans['department'].iloc[0]
                u_name = df_stmp_ans['seal_imprint'].iloc[0]
                stmp = function.stamp_seal_1(b_name, u_name)
                img_3 = openpyxl.drawing.image.Image(stmp)
                img_3.width = 4.1 * 22.25
                img_3.height = 3 * 19.8
                ws.add_image(img_3, 'L12')
        elif site == "2:三刀屋金属" or site == "3:フォースワン":
            ws.cell(row=2, column=15).value = dt
            for i, r in enumerate(df.itertuples()):
                ws.cell(row=19 + i, column=1).value = str(r.order_number)
                ws.cell(row=19 + i, column=2).value = str(r.parts_no)
                ws.cell(row=19 + i, column=3).value = str(r.mtrl_code)
                ws.cell(row=19 + i, column=4).value = str(r.standard)
                ws.cell(row=19 + i, column=5).value = str(r.thickness)
                ws.cell(row=19 + i, column=6).value = str(r.width)
                ws.cell(row=19 + i, column=8).value = str(r.length)
                ws.cell(row=19 + i, column=9).value = str(r.quantity)
                ws.cell(row=19 + i, column=10).value = str(r.deadline)
                ws.cell(row=19 + i, column=12).value = str(r.delivery_destination)
                ws.cell(row=19 + i, column=14).value = str(r.remarks)
            #  KLX印生成
            df_stmp_ans = df_stmp[(df_stmp['employee_no'] == str(user_id)) & (df_stmp['stamp_level'] == "作成")]
            if not df_stmp_ans.empty:
                b_name = df_stmp_ans['department'].iloc[0]
                u_name = df_stmp_ans['seal_imprint'].iloc[0]
                stmp = function.stamp_seal_1(b_name, u_name)
                img_1 = openpyxl.drawing.image.Image(stmp)
                img_1.width = 3 * 22.25
                img_1.height = 2.5 * 19.8
                ws.add_image(img_1, 'L13')
            df_stmp_ans = df_stmp[(df_stmp['stamp_level'] == "審査")]
            if not df_stmp_ans.empty:
                b_name = df_stmp_ans['department'].iloc[0]
                u_name = df_stmp_ans['seal_imprint'].iloc[0]
                stmp = function.stamp_seal_1(b_name, u_name)
                img_2 = openpyxl.drawing.image.Image(stmp)
                img_2.width = 3 * 22.25
                img_2.height = 2.5 * 19.8
                ws.add_image(img_2, 'K13')
            df_stmp_ans = df_stmp[(df_stmp['stamp_level'] == "承認")]
            if not df_stmp_ans.empty:
                b_name = df_stmp_ans['department'].iloc[0]
                u_name = df_stmp_ans['seal_imprint'].iloc[0]
                stmp = function.stamp_seal_1(b_name, u_name)
                img_3 = openpyxl.drawing.image.Image(stmp)
                img_3.width = 3 * 22.25
                img_3.height = 2.5 * 19.8
                ws.add_image(img_3, 'J13')
            if site == "2:三刀屋金属":
                # 三刀屋印生成
                df_stmp_ans_1 = df_stmp[(df_stmp['stamp_level'] == "作成_三刀屋")]
                df_stmp_ans_2 = df_stmp[(df_stmp['stamp_level'] == "審査_三刀屋")]
                df_stmp_ans_3 = df_stmp[(df_stmp['stamp_level'] == "承認_三刀屋")]
            elif site == "3:フォースワン":
                df_stmp_ans_1 = df_stmp[(df_stmp['stamp_level'] == "作成_フォースワン")]
                df_stmp_ans_2 = df_stmp[(df_stmp['stamp_level'] == "審査_フォースワン")]
                df_stmp_ans_3 = df_stmp[(df_stmp['stamp_level'] == "承認_フォースワン")]
            else:
                wb.close()
                function.text_entry_display(mes, "承認印作成中にエラーが発生しました。")
                return
            if not df_stmp_ans_1.empty:
                b_name = df_stmp_ans_1['department'].iloc[0]
                u_name = df_stmp_ans_1['seal_imprint'].iloc[0]
                stmp = function.stamp_seal_2(b_name, u_name)
                img_1 = openpyxl.drawing.image.Image(stmp)
                img_1.width = 3 * 22.25
                img_1.height = 2.5 * 19.8
                ws.add_image(img_1, 'P13')
            if not df_stmp_ans_2.empty:
                b_name = df_stmp_ans_2['department'].iloc[0]
                u_name = df_stmp_ans_2['seal_imprint'].iloc[0]
                stmp = function.stamp_seal_2(b_name, u_name)
                img_2 = openpyxl.drawing.image.Image(stmp)
                img_2.width = 3 * 22.25
                img_2.height = 2.5 * 19.8
                ws.add_image(img_2, 'O13')
            if not df_stmp_ans_3.empty:
                b_name = df_stmp_ans_3['department'].iloc[0]
                u_name = df_stmp_ans_3['seal_imprint'].iloc[0]
                stmp = function.stamp_seal_2(b_name, u_name)
                img_3 = openpyxl.drawing.image.Image(stmp)
                img_3.width = 3 * 22.25
                img_3.height = 2.5 * 19.8
                ws.add_image(img_3, 'N13')
        wb.save(temp_file)
        save = file_dir + ".xlsx"
        wb.save(save)
        wb.close()
        app = xw.App(visible=False)
        wb = xw.Book(temp_file)
        sheet_names = [sheet.name for sheet in wb.sheets]
        for r in sheet_names:
            wb.to_pdf(path=file_dir + ".pdf", include=r, exclude=None, exclude_start_string='#', show=False)
            shutil.copy(file_dir + ".pdf", temp_pdf_file)
        wb.close()
        app.quit()
        function.text_entry_display(mes, "注文書作成処理が完了しました。（同時に送信予定ファイルも保存しています）")
        function.txt_box_val_del(mes, 5000)

    # 削除
    def btn6_click():
        site = cb_1.get()
        if site == "1:海田工場":
            text_d = {'no': "flag_4", 'flag': "実行"}
            df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
            if not df_auto.empty:
                function.text_entry_display(mes, "すでに日特材発注_海田が実行されています。　処理完了後に行ってください")
                function.txt_box_val_del(mes, 5000)
                return
        elif site == "2:三刀屋金属":
            text_d = {'no': "flag_4", 'flag': "実行"}
            df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
            if not df_auto.empty:
                function.text_entry_display(mes, "すでに日特材発注_三刀屋が実行されています。　処理完了後に行ってください")
                function.txt_box_val_del(mes, 5000)
                return
        elif site == "3:フォースワン":
            text_d = {'no': "flag_4", 'flag': "実行"}
            df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
            if not df_auto.empty:
                function.text_entry_display(mes, "すでに日特材発注_フォースワンが実行されています。　処理完了後に行ってください")
                function.txt_box_val_del(mes, 5000)
                return
        else:
            function.text_entry_display(mes, "サイトを選択してください")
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
        btn7_click()
        for i, r in enumerate(tb_l):
            r.delete(0, tk.END)
        function.text_entry_display(mes, "削除完了しました")
        function.txt_box_val_del(mes, 5000)

    # 注文表示
    def btn7_click():
        site = cb_1.get()
        if site == "1:海田工場":
            text_d = {'site': "海田工場"}
        elif site == "2:三刀屋金属":
            text_d = {'site': "三刀屋金属"}
        elif site == "3:フォースワン":
            text_d = {'site': "フォースワン"}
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

    # 四捨五入計算
    def round_decimal(x):
        if pd.isna(x):
            return x
        return float(Decimal(str(x)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))

    # 情報転記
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

    table_name = 't_material_order.order_list_alm'
    table_name_hst = "t_material_order.order_hst"
    table_name_basic = 'm_basic_unit.mtrl_basic_list'
    table_name_stamp = "m_code.stamp_create_list"
    table_name_auto = "t_automatic_processing.auto_start_flag"
    col_l = 'order_number, parts_no, mtrl_code, standard, thickness, width, length, quantity, unit, deadline, '
    col_l += 'delivery_destination, remarks, site'
    col_l_hst = 'order_id, order_no'
    col_l_basic = 'mtrl_code, unit, mtrl_no'
    col_l_stmp = 'employee_no, stamp_level, department, seal_imprint'
    sub_win, sub_frm = function.sub_win_generate_main(window, title, __file__)
    l_tree = ["注文番号", "部品番号", "材料コード", "材質", "板厚", "巾", "長さ", "数量", "単位", "納期", "納品先", "備考"]
    x = 10
    y = 50
    height = 400
    width = 1330
    bind = "S"
    btn = on_select
    tree = function.tk_tree(window=sub_frm, tree_lst=l_tree, x=x, y=y, height=height, width=width,
                            bind=bind, btn=btn)
    txt_l = ["1:海田工場", "2:三刀屋金属", "3:フォースワン"]
    list_box_l = [sub_frm, "サイト", 15, 10, 10, 70, 30, 15, 90, 10, 150, 30, txt_l,
                  lambda event: btn7_click(), None]
    ct_1, cb_1 = function.list_box(list_box_l)
    tb_l = []
    txt_box_l = [sub_frm, "注文番号", 15, 10, 460, 100, 30, 15, 110, 460, 120, 30]
    tb_1 = function.txt_box(txt_box_l)
    tb_l.append(tb_1)
    txt_box_l = [sub_frm, "部品番号", 15, 250, 460, 100, 30, 15, 360, 460, 200, 30]
    tb_2 = function.txt_box(txt_box_l)
    tb_l.append(tb_2)
    txt_box_l = [sub_frm, "材料CD", 15, 580, 460, 80, 30, 15, 670, 460, 100, 30]
    tb_3 = function.txt_box(txt_box_l)
    tb_l.append(tb_3)
    txt_box_l = [sub_frm, "材質", 15, 790, 460, 50, 30, 15, 850, 460, 200, 30]
    tb_4 = function.txt_box(txt_box_l)
    tb_l.append(tb_4)
    txt_box_l = [sub_frm, "板厚", 15, 10, 500, 50, 30, 15, 70, 500, 50, 30]
    tb_5 = function.txt_box(txt_box_l)
    tb_l.append(tb_5)
    txt_box_l = [sub_frm, "巾", 15, 140, 500, 30, 30, 15, 180, 500, 70, 30]
    tb_6 = function.txt_box(txt_box_l)
    tb_l.append(tb_6)
    txt_box_l = [sub_frm, "長さ", 15, 270, 500, 50, 30, 15, 330, 500, 70, 30]
    tb_7 = function.txt_box(txt_box_l)
    tb_l.append(tb_7)
    txt_box_l = [sub_frm, "数量", 15, 420, 500, 50, 30, 15, 480, 500, 70, 30]
    tb_8 = function.txt_box(txt_box_l)
    tb_l.append(tb_8)
    txt_box_l = [sub_frm, "単位", 15, 600, 500, 80, 30, 15, 690, 500, 120, 30]
    tb_9 = function.txt_box(txt_box_l)
    tb_l.append(tb_9)
    txt_box_l = [sub_frm, "納期", 15, 830, 500, 80, 30, 15, 910, 500, 120, 30]
    tb_10 = function.txt_box(txt_box_l)
    tb_10.bind("<FocusOut>", lambda event: function.check_and_format_date(tb_10, mes))
    tb_l.append(tb_10)
    txt_box_l = [sub_frm, "納品場所", 15, 1050, 500, 100, 30, 15, 1160, 500, 150, 30]
    tb_11 = function.txt_box(txt_box_l)
    tb_l.append(tb_11)
    txt_box_l = [sub_frm, "備考", 15, 10, 540, 50, 30, 15, 70, 540, 500, 30]
    tb_12 = function.txt_box(txt_box_l)
    tb_l.append(tb_12)
    sub_btn1 = ttk.Button(sub_frm, text="内容修正", width=100, command=btn1_click)
    sub_btn1.place(x=1100, y=540, width=100, height=30, anchor=tk.NW)
    sub_btn2 = ttk.Button(sub_frm, text="登録のみ処理", width=100, command=btn2_click)
    sub_btn2.place(x=1100, y=610, width=100, height=30, anchor=tk.NW)
    sub_btn3 = ttk.Button(sub_frm, text="注文+登録処理", width=100, command=btn3_click)
    sub_btn3.place(x=1220, y=610, width=100, height=30, anchor=tk.NW)
    sub_btn4 = ttk.Button(sub_frm, text="データ取込", width=100, command=btn4_click)
    sub_btn4.place(x=1220, y=10, width=100, height=30, anchor=tk.NW)
    sub_btn5 = ttk.Button(sub_frm, text="注文書出力", width=100, command=btn5_click)
    sub_btn5.place(x=1220, y=540, width=100, height=30, anchor=tk.NW)
    sub_btn6 = ttk.Button(sub_frm, text="内容削除", width=100, command=btn6_click)
    sub_btn6.place(x=20, y=610, width=100, height=30, anchor=tk.NW)
    mes = ttk.Entry(sub_frm, font=("", 15))
    mes.place(x=20, y=650, width=1300, height=30, anchor=tk.NW)
    btn7_click()
