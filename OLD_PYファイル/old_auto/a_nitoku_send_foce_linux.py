import os
import shutil
import datetime

import mdl_function_list_linux as function


def open(value_1, value_2):
    table_name = "t_material_order.order_list_alm"
    table_name_hst = "t_material_order.order_hst"
    col_l = 'order_number, parts_no, mtrl_code, standard, thickness, width, length, quantity, unit, deadline, '
    col_l += 'delivery_destination, remarks, site'
    col_l_hst = 'order_id'
    try:
        dt = datetime.datetime.now()
        # 注文書送信
        addr = function.file_keep_addr("system_linux")
        value_1 = os.path.join(str(addr), "temp", str(value_1))
        value_2 = os.path.join(str(addr), "temp", str(value_2))
        addr = function.file_keep_addr("Homeフォルダ_linux")
        value_1 = shutil.copy(value_1, os.path.join(addr, "auto_program", "file", "program_flag", "temp", "order_alm.pdf"))
        value_2 = shutil.copy(value_2, os.path.join(addr, "auto_program", "file", "program_flag", "temp", "order_alm.xlsx"))
        send_l = [value_1, value_2]
        ans = function.mail_send_proc_linux(2, 1, 'mail_send_nitoku_alm', send_l, "")
        if ans == "NG":
            return ans
        addr = function.file_keep_addr("注文書_日特_linux")
        shutil.copy(value_1, os.path.join(addr, f"日特向け注文書_フォースワン_{str(dt.date())}.pdf"))
        os.remove(value_1)
        os.remove(value_2)
    except Exception as ex:
        proc = function.error_proc_linux(contents=str(ex), er_code="ER020", end_process="return")
        return proc
    # 履歴追加
    try:
        text_d = {'site': "フォースワン"}
        match_d = {'site': "comp"}
        sort_d = {'order_number': True}
        df = function.df_read_sql_con(table_name=table_name, columns=col_l, text_dct_where=text_d,
                                      text_match_conditions=match_d, sort_dct=sort_d, fillna_execution=True)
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
        df['processor'] = "SYSTEM"
        df['processing_date'] = dt
        df['length'] = df['length'].astype(str).replace({"c": "0", "C": "0", "ｃ": "0", "Ｃ": "0", "h": "0",
                                                         "H": "0", "ｈ": "0", "Ｈ": "0"})
        float_l = ['quantity']
        date_l = ['deadline']
        ans = function.df_bulk_executor(df=df, table_name=table_name_hst, proc_type="insert", col_lst_float=float_l,
                                        col_lst_date=date_l)
        if ans == "NG":
            plus = "プロセス：日特向け注文書、メール送信\n"
            plus += "処理時刻:" + str(datetime.datetime.now()) + "\n\n"
            plus += "注文履歴（フォースワン）の登録でエラーが発生しました\n"
            plus += "明細内容を確認して手動で履歴登録してください。\n"
            plus += "（メール送信自体は完了しています）"
            function.mail_send_proc_linux(9999, 0, 'mail_send_automation', None, plus)
            return "OK"
        del_d = {'site': "フォースワン"}
        function.tb_sql_delete(table_name=table_name, where_dict=del_d)
        return "OK"
    except Exception as ex:
        proc = function.error_proc_linux(contents=str(ex), er_code="ER002", end_process="return")
        return proc
