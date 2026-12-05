import os
import shutil
import datetime


import pandas as pd

import mdl_function_list_linux as function


def open(value_1, value_2):
    table_name = "t_material_order.order_list_tmk"
    table_name_hst = "t_material_order.order_hst"
    col_l = 'order_number, parts_no, material_cd, material_colour, plate_thickness, width, length, quantity, deadline, '
    col_l += 'remarks'
    col_l_hst = 'order_id'
    try:
        dt = datetime.datetime.now()
        # 注文書送信
        addr = function.file_keep_addr("system_linux")
        value_1 = os.path.join(str(addr), "temp", str(value_1))
        value_2 = os.path.join(str(addr), "temp", str(value_2))
        addr = function.file_keep_addr("Homeフォルダ_linux")
        value_1 = shutil.copy(value_1, os.path.join(addr, "auto_program", "file", "program_flag", "temp", "order_tmk.pdf"))
        value_2 = shutil.copy(value_2, os.path.join(addr, "auto_program", "file", "program_flag", "temp", "order_tmk.xlsx"))
        send_l = [value_1, value_2]
        ans = function.mail_send_proc_linux(4, 1, 'mail_send_tmk', send_l, "")
        if ans == "NG":
            return ans
        addr = function.file_keep_addr("注文書_TMKコイル_linux")
        shutil.copy(value_1, os.path.join(addr, f"ワイテック向けTMKコイル注文書_{str(dt.date())}.pdf"))
        os.remove(value_1)
        os.remove(value_2)
    except Exception as ex:
        proc = function.error_proc_linux(contents=str(ex), er_code="ER020", end_process="return")
        return proc
    df = function.df_read_sql_con(table_name=table_name, columns=col_l)
    # 明細情報付与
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
                                      text_match_conditions=match_d, sort_dct=sort_d, unique_column='order_id')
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
    df['order_source'] = "海田工場"
    df['delivery_destination'] = "海田工場"
    df['unit'] = "kg"
    df['mtrl_type'] = "コイル材"
    df['length'] = df['length'].replace({"C": "0", "Ｃ": "0", "c": "0", "ｃ": "0"})
    df['processor'] = "SYSTEM"
    df['processing_date'] = dt
    float_l = ['quantity']
    date_l = ['deadline']
    ans = function.df_bulk_executor(df=df, table_name=table_name_hst, proc_type="insert", col_lst_float=float_l,
                                    col_lst_date=date_l)
    if ans == "NG":
        plus = "プロセス：TMKコイル注文書、メール送信\n"
        plus += "処理時刻:" + str(datetime.datetime.now()) + "\n\n"
        plus += "注文履歴の登録でエラーが発生しました\n"
        plus += "明細内容を確認して手動で履歴登録してください。\n"
        plus += "（メール送信自体は完了しています）"
        function.mail_send_proc_linux(9999, 0, 'mail_send_automation', None, plus)
        return "OK"
    function.tb_sql_delete(table_name=table_name)
    return "OK"
