import os
import datetime
import shutil


import openpyxl

import mdl_function_list_linux as function

ans, val_l = function.auto_start_flag("flag_1011")
table_name = "t_achievements.sms_list"
table_name_cell = "m_code.sms_read_cell"
table_name_only = 't_price.only_price'
col_l = 'report_no'
col_l_cell = 'type, read_name, read_cell'
addr = function.file_keep_addr('SMS_保存_linux')
dir_l = ["type_a", "type_b", "type_c", "type_d", "type_e", "type_f", "type_g", "type_h", "type_i", "type_j", "type_k",
         "type_l", "type_m", "type_n", "type_o", "type_p", "type_q", "type_r", "type_s", "type_t", "type_u", "type_v",
         "type_w", "type_x", "type_y", "type_z"]
type_l = ["タイプA", "タイプB", "タイプC", "タイプD", "タイプE", "タイプF", "タイプG", "タイプH", "タイプI", "タイプJ", "タイプK",
          "タイプL", "タイプM", "タイプN", "タイプO", "タイプP", "タイプQ", "タイプR", "タイプS", "タイプT", "タイプU", "タイプV",
          "タイプW", "タイプX", "タイプY", "タイプZ"]
try:
    df = function.df_read_sql_con(table_name=table_name, columns=col_l)
    df_read = function.df_read_sql_con(table_name=table_name_cell, columns=col_l_cell)
except Exception as ex:
    function.error_proc_linux(contents=str(ex), er_code="ER002", end_process="end")
try:
    # 帳票No付与
    dt = datetime.date.today()
    year = dt.strftime('%Y')[2:4]
    month = dt.strftime('%m')
    order = "CH" + str(year) + str(month)
    if df.empty:
        no_ans = order + "0001"
    else:
        df['order_year_month'] = df['report_no'].str.slice(0, 6)
        df = df[(df['order_year_month'] == order)]
        if df.empty:
            no_ans = order + "0001"
        else:
            df = df.fillna("").sort_values(by=['report_no'], ascending=[False])
            no = df['report_no'].iloc[0]
            no = int(no[6:10])
            if no < 9:
                no_ans = order + "000" + str(no + 1)
            elif no < 99:
                no_ans = order + "00" + str(no + 1)
            elif no < 999:
                no_ans = order + "0" + str(no + 1)
            else:
                no_ans = order + str(no + 1)
    col_l = ["project", "parts_no", "parts_name", "parts_weight", "material_design","tolerancedesign_design",
             "thickness_ms_design", "width_ms_design", "length_ms_design", "thickness_mm_design", "width_mm_design",
             "length_mm_design", "thickness_ms_agree", "width_ms_agree", "length_ms_agree", "thickness_mm_agree",
             "width_mm_agree", "length_mm_agree", "payment_weight_ms_design", "payment_weight_mm_design",
             "payment_weight_ms_agree", "payment_weight_mm_agree", "material_agree", "tolerancedesign_agree",
             "take_quantity_ms_design", "take_quantity_mm_design", "take_quantity_ms_agree",
             "take_quantity_mm_agree", "report_no", "report_file", "remarks", "registration_date"]
    col_l_int = ['take_quantity_ms_design', 'take_quantity_mm_design', 'take_quantity_ms_agree',
                 'take_quantity_mm_agree']
    col_l_float = ['parts_weight', 'payment_weight_ms_design', 'payment_weight_mm_design', 'payment_weight_ms_agree',
                   'payment_weight_mm_agree']
    col_l_date = []
    text_l = []
    for i, dir in enumerate(dir_l):
        files = os.listdir(os.path.join(addr + r"/temp", str(dir)))
        if len(files) == 0:
            continue
        df_read_ans = df_read[(df_read['type'] == type_l[i])]
        if df_read_ans.empty:
            continue
        for file in files:
            val_d = {"開発車種": "", "部品番号": "", "部品名称": "", "製品重量": "", "材質_設計": "", "特別公差_設計": "",
                     "板厚_MS_設計": "", "巾_MS_設計": "", "長さ_MS_設計": "", "板厚_MM_設計": "", "巾_MM_設計": "",
                     "長さ_MM_設計": "", "板厚_MS_合意": "", "巾_MS_合意": "", "長さ_MS_合意": "", "板厚_MM_合意": "",
                     "巾_MM_合意": "", "長さ_MM_合意": "", "払出重量_MS_設計": "", "払出重量_MM_設計": "", "払出重量_MS_合意": "",
                     "払出重量_MM_合意": "", "材質_合意": "", "特別公差_合意": "", "取り個数_MS_設計": "", "取り個数_MM_設計": "",
                     "取り個数_MS_合意": "", "取り個数_MM_合意": ""}
            extension = os.path.splitext(os.path.basename(file))[1]
            if extension == ".xls":
                read_file = os.path.join(addr + r"/temp", str(dir))
                file_name = os.path.splitext(os.path.basename(file))[0]
                old_excel = os.path.join(read_file, file)
                read_file = os.path.join(read_file, file_name + ".xlsx")
                function.old_excel_convert(old_excel, read_file)
                os.remove(old_excel)
            else:
                read_file = os.path.join(addr + r"/temp", str(dir))
                read_file = os.path.join(read_file, file)
            wb = openpyxl.load_workbook(read_file, read_only=False, data_only=True)
            ws = wb.active
            for (key, value) in val_d.items():
                cell_no = df_read_ans[(df_read_ans['read_name'] == key)]
                if cell_no.empty:
                    continue
                for r in cell_no.itertuples():
                    cell_no = r.read_cell
                    break
                val = ws[cell_no].value
                val_d[key] = val
            wb.close()
            read_l = []
            for (key, value) in val_d.items():
                if value is None:
                    read_l.append("")
                else:
                    read_l.append(value)
            # 帳票No登録
            read_l.append(no_ans)
            file_name =no_ans
            no = int(no_ans[6:10])
            if no < 9:
                no_ans = order + "000" + str(no + 1)
            elif no < 99:
                no_ans = order + "00" + str(no + 1)
            elif no < 999:
                no_ans = order + "0" + str(no + 1)
            else:
                no_ans = order + str(no + 1)
            # ファイル保存先登録
            extension = os.path.splitext(os.path.basename(file))[1]
            file_name = file_name + extension
            shutil.move(read_file, os.path.join(addr, file_name))
            read_l.append(file_name)
            # 備考
            read_l.append("")
            # 保存日
            read_l.append(datetime.date.today())
            ans_l = []
            for i, col in enumerate(col_l):
                # colがcol_l_intに含まれる場合は整数型へ変換
                if col in col_l_int and read_l[i] != "":
                    val = str(read_l[i]).replace("kg", "")
                    val = val.replace("KG", "")
                    val = val.replace("ｋｇ", "")
                    val = val.replace("ＫＧ", "")
                    val = val.replace("枚", "")
                    ans_l.append(int(float(val)))
                # colがcol_l_floatに含まれる場合は浮動小数点型へ変換
                elif col in col_l_float and read_l[i] != "":
                    val = str(read_l[i]).replace("kg", "")
                    val = val.replace("KG", "")
                    val = val.replace("ｋｇ", "")
                    val = val.replace("ＫＧ", "")
                    val = val.replace("枚", "")
                    ans_l.append(float(val))
                # colがcol_l_dateに含まれる場合はそのまま追加
                elif col in col_l_date and read_l[i] != "":
                    ans_l.append(read_l[i])
                else:
                    ans_l.append(read_l[i] if read_l[i] != "" else None)  # 空白はNoneに変換
            text_l.append(tuple(ans_l))
except Exception as ex:
    function.error_proc_linux(contents=str(ex), er_code="ER013", end_process="end")
try:
    function.text_sql_bulk_inserts(table_name, col_l, text_l)
except Exception as ex:
    function.error_proc_linux(contents=str(ex), er_code="ER004", end_process="end")
try:
    # オンリー単価計算へ取り個数転記
    df = function.df_read_sql(table_name, '', 'main')
    df_only = function.df_read_sql(table_name_only, '', 'main')
except Exception as ex:
    function.error_proc_linux(contents=str(ex), er_code="ER002", end_process="end")
try:
    df = df.fillna("")
    df_only = df_only.fillna("")
    col_l_up = ['take_quantity']
    text_tuple_up = []
    col_l_where = {'parts_no': 1, 'material': 2}
    for r in df_only.itertuples():
        ans = df[(df['parts_no'] == r.parts_no)]
        if not ans.empty:
            mtrl_ans = ans[(ans['material_agree'] == r.material)]
            if mtrl_ans.empty:
                mtrl_ans = ans[(ans['material_design'] == r.material)]
                if not mtrl_ans.empty:
                    val_l_where = [r.parts_no, r.material]
                    mtrl_ans = mtrl_ans.sort_values(by=['registration_date'], ascending=[False])
                    for row in mtrl_ans.itertuples():
                        ans_l = []
                        value = getattr(row, 'take_quantity_mm_design')
                        ans_l.append(int(float(value)))
                        params = ans_l + val_l_where
                        text_tuple_up.append(tuple(params))
                        break
            else:
                val_l_where = [r.parts_no, r.material]
                mtrl_ans = mtrl_ans.sort_values(by=['registration_date'], ascending=[False])
                for row in mtrl_ans.itertuples():
                    ans_l = []
                    value = getattr(r, 'take_quantity_mm_agree')
                    ans_l.append(int(float(value)))
                    params = ans_l + val_l_where
                    text_tuple_up.append(tuple(params))
                    break
except Exception as ex:
    function.error_proc_linux(contents=str(ex), er_code="ER009", end_process="end")
try:
    function.text_sql_bulk_update(table_name_only, col_l_up, text_tuple_up, col_l_where)
except Exception as ex:
    function.error_proc_linux(contents=str(ex), er_code="ER004", end_process="end")
# メール送信
plus_text = "プロセス：SMS内容読み取り\n"
plus_text += "処理時刻:" + str(datetime.datetime.now())
ans = function.mail_send_proc_linux(13, 0, 'mail_send_automation', None, plus_text)
