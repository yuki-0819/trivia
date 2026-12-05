import datetime


import pandas as pd
from dateutil.relativedelta import relativedelta

import mdl_function_list_linux as function

ans, val_l = function.auto_start_flag("flag_1014")
table_name = 't_achievements.mtrl_acceptance'
table_name_order = 't_material_order.order_hst'
table_name_only = 't_price.only_price'
table_name_code = 'm_code.try_order_department'
col_l = ['mtrl_unit_price']
try:
    df = function.df_read_sql(table_name, '', 'main')
    df_order = function.df_read_sql(table_name_order, '', 'main')
    df_only = function.df_read_sql(table_name_only, '', 'main')
    df_code = function.df_read_sql(table_name_code, '', 'main')
except Exception as ex:
    function.error_proc_linux(contents=str(ex), er_code="ER002", end_process="end")
try:
    code_l = []
    for r in df_code.itertuples():
        code_l.append(r.order_code)
    dt = datetime.date.today()
    now_day = f"{dt.year}{dt.month:02d}"
    previous = dt - relativedelta(months=1)
    previous_day = f"{previous.year}{previous.month:02d}"
    ans_1 = df[(df['appropriation_year'] == now_day)]
    ans_2 = df[(df['appropriation_year'] == previous_day)]
    df = pd.concat([ans_1, ans_2], ignore_index=True)
    df = df.fillna("")
    col_l_int = []
    col_l_float = ['mtrl_unit_price']
    col_l_date = []
    col_l_up_order = ['try_kg_price']
    col_l_up_only = ['kg_price']
    text_tuple_up_order = []
    text_tuple_up_only = []
    col_l_where_order = {'order_no': 1}
    col_l_where_only = {'order_no': 1}
    for code in code_l:
        df_ans = df[(df['order_no'].str.startswith(code))]
        for r in df_ans.itertuples():
            # トライ材注文履歴更新
            ans = df_order[(df_order['order_no'] == r.order_no)]
            if not ans.empty:
                val_l_where = [str(r.order_no)]
                ans_l = []
                for col in col_l:
                    value = getattr(r, col)
                    # colがcol_l_intに含まれる場合は整数型へ変換
                    if col in col_l_int and value != "":
                        ans_l.append(int(float(value)))
                    # colがcol_l_floatに含まれる場合は浮動小数点型へ変換
                    elif col in col_l_float and value != "":
                        ans_l.append(float(value))
                    # colがcol_l_dateに含まれる場合はそのまま追加
                    elif col in col_l_date and value != "":
                        ans_l.append(value)
                    else:
                        ans_l.append(value if value != "" else None)  # 空白はNoneに変換
                params = ans_l + val_l_where
                text_tuple_up_order.append(tuple(params))
            # オンリー単価計算更新
            ans = df_only[(df_only['order_no'] == r.order_no)]
            if not ans.empty:
                val_l_where = [str(r.order_no)]
                ans_l = []
                for col in col_l:
                    value = getattr(r, col)
                    # colがcol_l_intに含まれる場合は整数型へ変換
                    if col in col_l_int and value != "":
                        ans_l.append(int(float(value)))
                    # colがcol_l_floatに含まれる場合は浮動小数点型へ変換
                    elif col in col_l_float and value != "":
                        ans_l.append(float(value))
                    # colがcol_l_dateに含まれる場合はそのまま追加
                    elif col in col_l_date and value != "":
                        ans_l.append(value)
                    else:
                        ans_l.append(value if value != "" else None)  # 空白はNoneに変換
                params = ans_l + val_l_where
                text_tuple_up_only.append(tuple(params))
except Exception as ex:
    function.error_proc_linux(contents=str(ex), er_code="ER013", end_process="end")
try:
    function.text_sql_bulk_update(table_name_order, col_l_up_order, text_tuple_up_order, col_l_where_order)
    function.text_sql_bulk_update(table_name_only, col_l_up_only, text_tuple_up_only, col_l_where_only)
except Exception as ex:
    function.error_proc_linux(contents=str(ex), er_code="ER004", end_process="end")
# 完了メール送信
plus_text = "プロセス：トライ材単価更新\n"
plus_text += "処理時刻:" + str(datetime.datetime.now()) + "\n"
ans = function.mail_send_proc_linux(13, 0, 'mail_send_auto_system', None, plus_text)
