import os
import datetime
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
import tkinter.filedialog as filedialog
import shutil
from decimal import Decimal, ROUND_HALF_UP


import pandas as pd
import numpy as np
import openpyxl
from openpyxl.drawing.image import Image
import xlwings as xw


from program import p_function_list as function


def open(window, title):
    # 修正
    def btn1_click():
        text_d = {'no': "flag_1", 'flag': "実行"}
        df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
        if not df_auto.empty:
            function.text_entry_display(mes, "すでにTMKコイル発注が実行されています。　処理完了後に行ってください")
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
        text_d = {'parts_no': text_l[1], 'material_cd': text_l[2], 'material_colour': text_l[3],
                  'plate_thickness': text_l[4], 'width': text_l[5], 'length': text_l[6], 'quantity': text_l[7],
                  'deadline': text_l[8], 'remarks': text_l[9]}
        search_d = {"order_number": values[0]}
        try:
            function.text_executor(table_name=table_name, insert_text_dct=text_d, search_columns_dct=search_d)
        except Exception as ex:
            ans = function.error_proc(contents=str(ex), er_code="ER004", end_process="return")
            function.text_entry_display(mes, "システムエラーが発生しました")
            return
        df = function.df_read_sql_con(table_name=table_name, columns=col_l, sort_dct=sort_d, fillna_execution=True)
        function.tk_tree_display(tree, df, None)
        if saved_selection:
            tree.selection_add(saved_selection)
            tree.focus(saved_selection)
            tree.selection_set(saved_selection)
        function.text_entry_display(mes, "修正処理が完了しました")
        function.txt_box_val_del(mes, 5000)

    # 登録処理
    def btn2_click():
        function.text_entry_display(mes, "登録処理中です")
        text_d = {'no': "flag_1", 'flag': "実行"}
        df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
        if not df_auto.empty:
            function.text_entry_display(mes, "すでにTMKコイル発注が実行されています。　処理完了後に行ってください")
            function.txt_box_val_del(mes, 5000)
            return
        df = function.df_read_sql_con(table_name=table_name, columns=col_l, row_count=False)
        if df.empty:
            function.text_entry_display(mes, "処理を行うデータがありません")
            function.txt_box_val_del(mes, 5000)
            return
        msg_text = "この処理は注文の登録のみを行います。\n注文書の送信を行う場合には「注文+登録」で処理を行ってください。\n処理を続けますか?"
        ans = messagebox.askyesno("確認", msg_text)
        if ans is False:
            function.text_entry_display(mes, "登録処理をキャンセルしました")
            function.txt_box_val_del(mes, 5000)
            return
        function.text_entry_display(mes, "承認済みの注文書（TMKコイル）を選択してください")
        IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
        subject_file = filedialog.askopenfilename(initialfile="", initialdir=IDir, title="ファイル選択",
                                                  filetypes=[("PDFファイル", "*.pdf")])
        if len(subject_file) == 0:
            function.text_entry_display(mes, "処理をキャンセルしました")
            function.txt_box_val_del(mes, 5000)
            return
        user_id, name, dt = function.user_data_get()
        # 注文書転送
        function.text_entry_display(mes, "注文書転送処理中です")
        addr = function.file_keep_addr("注文書_TMKコイル")
        addr_temp = function.file_keep_addr("temp保存場所")
        pdf_file = os.path.join(str(addr_temp), "temp_tmk.pdf")
        pdf_file_net = os.path.join(str(addr), f"ワイテック向けTMKコイル注文書_{str(dt.date())}.pdf")
        if not os.path.isfile(pdf_file):
            msg_text = "送信用の注文書（pdf）の生成が行われていません。　注文書作成を行ってください。"
            function.text_entry_display(mes, msg_text)
            return
        shutil.copy(pdf_file, pdf_file_net)
        os.remove(pdf_file)
        # 明細情報付与
        function.text_entry_display(mes, "履歴登録処理中です")
        previous_row_values = None
        for i in range(1, len(df)):
            if pd.isna(df.loc[i, 'parts_no']) or df.loc[i, 'parts_no'] == '':
                # A列が空白の場合、前の行のA列、B列、C列の値をコピー
                df.loc[i, ['parts_no', 'material_cd', 'material_colour', 'plate_thickness', 'width', 'length']] = \
                df.loc[i - 1, ['parts_no', 'material_cd', 'material_colour', 'plate_thickness', 'width', 'length']]
            else:
                # A列が空白でない場合、変数にその行の値を代入
                previous_row_values = df.loc[
                    i, ['parts_no', 'material_cd', 'material_colour', 'plate_thickness', 'width', 'length']]
            # 空白の行に変数の値をコピー
            if pd.isna(df.loc[i, 'parts_no']) or df.loc[i, 'parts_no'] == '':
                df.loc[i, ['parts_no', 'material_cd', 'material_colour', 'plate_thickness', 'width',
                           'length']] = previous_row_values
        # hst追加
        df.columns = ['order_no', 'parts_no', 'material_code', 'standard', 'thickness', 'width', 'length', 'quantity',
                      'deadline', 'remarks']
        year = dt.date().strftime('%Y')[2:4]
        month = dt.date().strftime('%m')
        id_year = "tmk_" + str(year) + str(month)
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
        df['length'] = df['length'].replace({"C": "0", "c": "0", "ｃ": "0", "Ｃ": ""})
        df['order_source'] = "海田工場"
        df['delivery_destination'] = "海田工場"
        df['unit'] = "kg"
        df['mtrl_type'] = "コイル材"
        df['processor'] = str(user_id) + "_" + name
        df['processing_date'] = dt
        float_l = ['quantity']
        date_l = ['deadline']
        ans = function.df_bulk_executor(df=df, table_name=table_name_hst, proc_type="insert", col_lst_float=float_l,
                                        col_lst_date=date_l)
        if ans == "NG":
            function.text_entry_display(mes, "登録処理中にエラーが発生しました。")
            return
        function.text_entry_display(mes, "登録明細削除処理中です")
        function.tb_sql_delete(table_name=table_name)
        tree.delete(*tree.get_children())
        function.text_entry_display(mes, "登録処理が完了しました")
        function.txt_box_val_del(mes, 5000)

    # 反映+登録処理
    def btn3_click():
        function.text_entry_display(mes, "登録処理中です")
        text_d = {'no': "flag_1", 'flag': "実行"}
        df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
        if not df_auto.empty:
            function.text_entry_display(mes, "すでにTMKコイル発注が実行されています。　処理完了後に行ってください")
            function.txt_box_val_del(mes, 5000)
            return
        df = function.df_read_sql_con(table_name=table_name, columns=col_l, row_count=False)
        if df.empty:
            function.text_entry_display(mes, "処理を行うデータがありません")
            function.txt_box_val_del(mes, 5000)
            return
        addr_dir = function.file_keep_addr("temp保存場所")
        excel_file = os.path.join(str(addr_dir), "temp_tmk.xlsx")
        pdf_file = os.path.join(str(addr_dir), "temp_tmk.pdf")
        if not os.path.isfile(excel_file):
            msg_text = "送信用の注文書（excel）の生成が行われていません。　注文書作成を行ってください。"
            function.text_entry_display(mes, msg_text)
            return
        if not os.path.isfile(pdf_file):
            msg_text = "送信用の注文書（pdf）の生成が行われていません。　注文書作成を行ってください。"
            function.text_entry_display(mes, msg_text)
            return
        function.text_entry_display(mes, "注文書転送処理中です")
        shutil.copy(excel_file, os.path.join(str(addr_dir), "ワイテック向けTMKコイル注文書.xlsx"))
        os.remove(excel_file)
        shutil.copy(pdf_file, os.path.join(str(addr_dir), "ワイテック向けTMKコイル注文書.pdf"))
        os.remove(pdf_file)
        function.text_entry_display(mes, "外部実行フラグ処理中です")
        function.auto_flag("flag_1", "実行", None)
        function.text_entry_display(mes, "TMKコイル発注の実行フラグを立てました。　　処理完了のメールが届くまで今しばらくお待ちください。")

    # インポート
    def btn4_click():
        text_d = {'no': "flag_1", 'flag': "実行"}
        df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
        if not df_auto.empty:
            function.text_entry_display(mes, "すでにTMKコイル発注が実行されています。　処理完了後に行ってください")
            function.txt_box_val_del(mes, 5000)
            return
        msg_text = "取込するファイル（海田工場より送られてきたTMKコイル注文書）を選んでください\n（読み取りを行うファイルのシート名を「import」へ変更してください）"
        function.text_entry_display(mes, msg_text)
        df = function.df_read_excel_or_csv_con(excel_columns_row=16, data_start_row=0, import_sheet_name="import")
        if not isinstance(df, pd.DataFrame):
            function.text_entry_display(mes, df)
            return
        function.text_entry_display(mes, "取込処理中です")
        df = df[df.columns[:12]]
        df.columns = ['order_number', 'parts_no', 'material_cd', 'material_colour', 'plate_thickness', 'width',
                      'dammy_1', 'length', 'quantity', 'deadline', 'remarks']
        df = df.dropna(subset=['quantity'])
        df = df.replace(np.nan, "")
        df = df.replace("NaN", "")
        df = df.fillna("")
        df = df.drop(columns=['dammy_1'], axis=1)
        text_d = {'order_id': "tmk"}
        match_d = {'order_id': "start"}
        df_hst = function.df_read_sql_con(table_name=table_name_hst, columns=col_l_hst, text_dct_where=text_d,
                                          text_match_conditions=match_d, row_count=False, unique_column="order_id")
        df_hst['order_code_year_month'] = df_hst['order_no'].str.slice(0, 6)
        for i, r in enumerate(df.itertuples()):
            if isinstance(r.deadline, datetime.datetime):
                day_time = r.deadline.date()
                order_year = day_time.strftime('%Y')
                order_month = day_time.strftime('%m')
            elif isinstance(r.deadline, int):
                day_time = (datetime.datetime(1899, 12, 30) + datetime.timedelta(r.deadline)).strftime('%Y-%m-%d')
                order_year = day_time[0:4]
                order_month = day_time[5:7]
            elif isinstance(r.deadline, float):
                day_time = (datetime.datetime(1899, 12, 30) + datetime.timedelta(int(r.deadline))).strftime('%Y-%m-%d')
                order_year = day_time[0:4]
                order_month = day_time[5:7]
            else:
                order_year = r.deadline.strftime('%Y')
                order_month = r.deadline.strftime('%m')
            if i == 0:
                df_hst_ans = df_hst[(df_hst['order_code_year_month'] == str(order_year) + str(order_month))]
                if df_hst_ans.empty:
                    order_no = str(order_year) + str(order_month) + "Y01"
                    df.loc[(df['deadline'] == r.deadline), 'order_number'] = order_no
                else:
                    df_hst_ans = df_hst_ans.sort_values('order_no', ascending=False)
                    order_no = df_hst_ans['order_no'].iloc[0]
                    int_no = int(order_no[7:])
                    if int_no < 9:
                        order_no = str(order_year) + str(order_month) + "Y0" + str(int_no + 1)
                        df.loc[(df['deadline'] == r.deadline), 'order_number'] = order_no
                    else:
                        order_no = str(order_year) + str(order_month) + "Y" + str(int_no + 1)
                        df.loc[(df['deadline'] == r.deadline), 'order_number'] = order_no
            else:
                df_ans = df[(df['order_number'].str.startswith(str(order_year) + str(order_month), na=False))]
                if df_ans.empty:
                    order_no = str(order_year) + str(order_month) + "Y01"
                    df.loc[(df['deadline'] == r.deadline), 'order_number'] = order_no
                else:
                    df_ans = df_ans.sort_values('order_number', ascending=False)
                    order_no = df_ans['order_number'].iloc[0]
                    int_no = int(order_no[7:])
                    if int_no < 9:
                        order_no = str(order_year) + str(order_month) + "Y0" + str(int_no + 1)
                        df.loc[(df['deadline'] == r.deadline), 'order_number'] = order_no
                    else:
                        order_no = str(order_year) + str(order_month) + "Y" + str(int_no + 1)
                        df.loc[(df['deadline'] == r.deadline), 'order_number'] = order_no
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
        df['quantity'] = df['quantity'].replace({"枚": "", "kg": "", "KG": "", "Kg": "", "ｋｇ": "", "ＫＧ": ""})
        df['quantity'] = df['quantity'].apply(round_decimal)
        float_l = ['quantity']
        date_l = ['deadline']
        ans = function.df_bulk_executor(df=df, table_name=table_name, proc_type="insert", col_lst_float=float_l,
                                        col_lst_date=date_l)
        if ans == "NG":
            function.text_entry_display(mes, "取込処理中にエラーが発生しました。")
            return
        df = function.df_read_sql_con(table_name=table_name, columns=col_l, sort_dct=sort_d, fillna_execution=True)
        function.tk_tree_display(tree, df, None)
        function.text_entry_display(mes, "取込処理が完了しました")
        function.txt_box_val_del(mes, 5000)

    # 注文書出力
    def btn5_click():
        function.text_entry_display(mes, "注文書出力処理中です")
        text_d = {'no': "flag_1", 'flag': "実行"}
        df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
        if not df_auto.empty:
            function.text_entry_display(mes, "すでにTMKコイル発注が実行されています。　処理完了後に行ってください")
            function.txt_box_val_del(mes, 5000)
            return
        df = function.df_read_sql_con(table_name=table_name, columns=col_l, sort_dct=sort_d, fillna_execution=True)
        if df.empty:
            function.text_entry_display(mes, "処理を行うデータがありません")
            function.txt_box_val_del(mes, 5000)
            return
        user_id, name, dt = function.user_data_get()
        IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
        dt = datetime.date.today()
        file_dir = filedialog.asksaveasfilename(initialfile="TMKコイル注文書_" + str(dt), initialdir=IDir,
                                                title="保存箇所選択", filetypes=[("Excelファイル", "*.xlsx")])
        if len(file_dir) == 0:
            function.text_entry_display(mes, "処理をキャンセルしました")
            function.txt_box_val_del(mes, 5000)
            return
        function.text_entry_display(mes, "注文書作成処理中です")
        addr_file = function.file_keep_addr("帳票フォーマット保存先")
        addr_temp = function.file_keep_addr("temp保存場所")
        open_file = os.path.join(str(addr_file), "tmk_order_y_tec.xlsx")
        wb = openpyxl.load_workbook(open_file, read_only=False)
        ws = wb['Sheet1']
        ws.cell(row=4, column=13).value = dt
        for i, r in enumerate(df.itertuples()):
            ws.cell(row=17 + i, column=1).value = str(r.order_number)
            ws.cell(row=17 + i, column=2).value = str(r.parts_no)
            ws.cell(row=17 + i, column=3).value = str(r.material_cd)
            ws.cell(row=17 + i, column=4).value = str(r.material_colour)
            ws.cell(row=17 + i, column=5).value = str(r.plate_thickness)
            ws.cell(row=17 + i, column=6).value = str(r.width)
            ws.cell(row=17 + i, column=8).value = str(r.length)
            ws.cell(row=17 + i, column=9).value = str(r.quantity)
            ws.cell(row=17 + i, column=10).value = str(r.deadline)
            ws.cell(row=17 + i, column=11).value = str(r.remarks)
        df_stmp = function.df_read_sql_con(table_name=table_name_stamp, columns=col_l_stmp)
        df_stmp_ans = df_stmp[(df_stmp['employee_no'] == str(user_id)) & (df_stmp['stamp_level'] == "作成")]
        if not df_stmp_ans.empty:
            b_name = df_stmp_ans['department'].iloc[0]
            u_name = df_stmp_ans['seal_imprint'].iloc[0]
            stmp = function.stamp_seal_1(b_name, u_name)
            img_1 = openpyxl.drawing.image.Image(stmp)
            img_1.width = 3.55 * 22.25
            img_1.height = 2.8 * 19.8
            ws.add_image(img_1, 'M12')
        df_stmp_ans = df_stmp[(df_stmp['stamp_level'] == "審査")]
        if not df_stmp_ans.empty:
            b_name = df_stmp_ans['department'].iloc[0]
            u_name = df_stmp_ans['seal_imprint'].iloc[0]
            stmp = function.stamp_seal_1(b_name, u_name)
            img_2 = openpyxl.drawing.image.Image(stmp)
            img_2.width = 3.55 * 22.25
            img_2.height = 2.8 * 19.8
            ws.add_image(img_2, 'L12')
        df_stmp_ans = df_stmp[(df_stmp['stamp_level'] == "承認")]
        if not df_stmp_ans.empty:
            b_name = df_stmp_ans['department'].iloc[0]
            u_name = df_stmp_ans['seal_imprint'].iloc[0]
            stmp = function.stamp_seal_1(b_name, u_name)
            img_3 = openpyxl.drawing.image.Image(stmp)
            img_3.width = 3.55 * 22.25
            img_3.height = 2.8 * 19.8
            ws.add_image(img_3, 'K12')
        save_file = os.path.join(str(addr_temp), "temp_tmk.xlsx")
        wb.save(save_file)
        wb.save(file_dir + ".xlsx")
        wb.close()
        app = xw.App(visible=False)
        wb = xw.Book(save_file)
        sheet_names = [sheet.name for sheet in wb.sheets]
        for r in sheet_names:
            wb.to_pdf(path=file_dir + ".pdf", include=r, exclude=None, exclude_start_string='#', show=False)
            shutil.copy(file_dir + ".pdf", os.path.join(str(addr_temp), "temp_tmk.pdf"))
        wb.close()
        app.quit()
        function.text_entry_display(mes, "注文書作成処理が完了しました。（同時に送信予定ファイルも保存しています）")
        function.txt_box_val_del(mes, 5000)

    # 削除
    def btn6_click():
        text_d = {'no': "flag_1", 'flag': "実行"}
        df_auto = function.df_read_sql_con(table_name=table_name_auto, text_dct_where=text_d)
        if not df_auto.empty:
            function.text_entry_display(mes, "すでにTMKコイル発注が実行されています。　処理完了後に行ってください")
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
        df = function.df_read_sql_con(table_name=table_name, columns=col_l, sort_dct=sort_d, fillna_execution=True)
        function.tk_tree_display(tree, df, None)
        for i, r in enumerate(tb_l):
            r.delete(0, tk.END)
        function.text_entry_display(mes, "削除完了しました")
        function.txt_box_val_del(mes, 5000)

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

    table_name = "t_material_order.order_list_tmk"
    table_name_hst = "t_material_order.order_hst"
    table_name_stamp = "m_code.stamp_create_list"
    table_name_auto = "t_automatic_processing.auto_start_flag"
    col_l = 'order_number, parts_no, material_cd, material_colour, plate_thickness, width, length, quantity, deadline, '
    col_l += 'remarks'
    col_l_hst = 'order_id, order_no'
    col_l_stmp = 'employee_no, stamp_level, department, seal_imprint'
    sub_win, sub_frm = function.sub_win_generate_main(window, title, __file__)
    l_tree = ["注文番号", "部品番号", "材料CD", "材質", "板厚", "巾", "長さ", "数量", "納期", "備考"]
    sort_d = {'order_number': True}
    x = 10
    y = 50
    height = 400
    width = 1330
    df = function.df_read_sql_con(table_name=table_name, columns=col_l, sort_dct=sort_d, fillna_execution=True)
    bind = "S"
    btn = on_select
    tree = function.tk_tree(window=sub_frm, tree_lst=l_tree, x=x, y=y, height=height, width=width, df=df,
                            bind=bind, btn=btn)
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
    txt_box_l = [sub_frm, "納期", 15, 570, 500, 80, 30, 15, 660, 500, 120, 30]
    tb_9 = function.txt_box(txt_box_l)
    tb_9.bind("<FocusOut>", lambda event: function.check_and_format_date(tb_9, mes))
    tb_l.append(tb_9)
    txt_box_l = [sub_frm, "備考", 15, 800, 500, 50, 30, 15, 860, 500, 300, 30]
    tb_10 = function.txt_box(txt_box_l)
    tb_l.append(tb_10)
    sub_btn1 = ttk.Button(sub_frm, text="内容修正", width=100, command=btn1_click)
    sub_btn1.place(x=1100, y=550, width=100, height=30, anchor=tk.NW)
    sub_btn2 = ttk.Button(sub_frm, text="登録のみ処理", width=100, command=btn2_click)
    sub_btn2.place(x=1100, y=610, width=100, height=30, anchor=tk.NW)
    sub_btn3 = ttk.Button(sub_frm, text="注文+登録処理", width=100, command=btn3_click)
    sub_btn3.place(x=1220, y=610, width=100, height=30, anchor=tk.NW)
    sub_btn4 = ttk.Button(sub_frm, text="データ取込", width=100, command=btn4_click)
    sub_btn4.place(x=1220, y=10, width=100, height=30, anchor=tk.NW)
    sub_btn5 = ttk.Button(sub_frm, text="注文書出力", width=100, command=btn5_click)
    sub_btn5.place(x=1220, y=550, width=100, height=30, anchor=tk.NW)
    sub_btn6 = ttk.Button(sub_frm, text="内容削除", width=100, command=btn6_click)
    sub_btn6.place(x=20, y=610, width=100, height=30, anchor=tk.NW)
    mes = ttk.Entry(sub_frm, font=("", 15))
    mes.place(x=20, y=650, width=1300, height=30, anchor=tk.NW)
