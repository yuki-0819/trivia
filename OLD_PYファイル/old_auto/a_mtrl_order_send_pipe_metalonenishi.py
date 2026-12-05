import os
import shutil
import datetime
import zipfile

import mdl_function_list_linux as function


def proc_open(value_1, value_2):
    table_name = "t_material_order.order_list_pipe"
    table_name_hst = "t_material_order.order_hst"
    col_l = 'order_number, parts_no, mtrl_code, standard, inner_diameter, width, length, quantity, unit, deadline, '
    col_l += 'delivery_destination, remarks, site'
    col_l_hst = 'order_id'
    try:
        dt = datetime.datetime.now()
        # 注文書送信
        addr = function.file_keep_addr("system_linux")
        value_1 = os.path.join(str(addr), "temp", str(value_1))
        value_2 = os.path.join(str(addr), "temp", str(value_2))
        addr = function.file_keep_addr("Homeフォルダ_linux")
        zip_filename = os.path.join(addr, "temp", "order_file.zip")
        send_l = [zip_filename]
        file_paths = [value_1, value_2]
        with zipfile.ZipFile(zip_filename, 'w', zipfile.ZIP_STORED) as zipf:
            for file_path in file_paths:
                # ファイル名のみを取得してZIPファイルに追加
                zipf.write(file_path, arcname=os.path.basename(file_path))
        ans = function.mail_send_proc_linux(0000000000000000000000, 1, 'mail_send_pipe_metalonenishi', send_l, "")
        if ans == "NG":
            return ans
        addr = function.file_keep_addr("注文書_自給材パイプ")
        shutil.copy(value_1, os.path.join(addr, f"自給材注文書_メタルワン西日本_{str(dt.date())}.pdf"))
        os.remove(value_1)
        os.remove(value_2)
    except Exception as ex:
        proc = function.error_proc_linux(contents=str(ex), er_code="ER020", end_process="return")
        return proc
    text_d = {'site': "2:メタルワン西日本"}
    match_d = {'site': "comp"}
    df = function.df_read_sql_con(table_name=table_name, columns=col_l, text_dct_where=text_d,
                                  text_match_conditions=match_d, unique_column="order_number")
    # 明細情報付与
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
    df['processor'] = "SYSTEM"
    df['processing_date'] = dt
    df = df.drop(columns=['site'], axis=1)
    float_l = ['quantity']
    date_l = ['deadline']
    ans = function.df_bulk_executor(df=df, table_name=table_name_hst, proc_type="insert", col_lst_float=float_l,
                                    col_lst_date=date_l)
    if ans == "NG":
        plus = "プロセス：自給材注文書送信_メタルワン西日本\n"
        plus += "処理時刻:" + str(datetime.datetime.now()) + "\n\n"
        plus += "注文履歴の登録でエラーが発生しました\n"
        plus += "明細内容を確認して手動で履歴登録してください。\n"
        plus += "（メール送信自体は完了しています）"
        function.mail_send_proc_linux(9999, 0, 'mail_send_automation', None, plus)
        return "OK"
    where_d = {'site': "2:メタルワン西日本"}
    function.tb_sql_delete(table_name=table_name, where_dict=where_d)
    return "OK"
