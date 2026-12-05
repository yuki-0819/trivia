import datetime
import calendar
import gc


import pandas as pd
from dateutil.relativedelta import relativedelta

import mdl_function_list_linux as function

ans, val_l = function.auto_start_flag("flag_1015")
table_name = 't_achievements.mtrl_stock_receipt_list'
table_name_two_code = 'm_code.try_outsourcing_code'
table_name_info = 'm_basic_unit.material_information'
table_name_ans = 't_achievements.delivery_answer'
table_name_accept = 't_achievements.mtrl_acceptance'
table_name_order = 't_material_order.mtrl_request_hst'
table_name_acpt_out = 't_achievements.outsourcing_material_acceptance'
table_name_ord_kaita = 'KPK1_PROD.MTRL_ORD_TBL'
table_name_ord_yano = 'KPS1_DVLP.MTRL_ORD_TBL'
table_name_ord_asahara = 'KPA1_PROD.MTRL_ORD_TBL'
table_name_ord_houhu = 'KPS1_PROD.MTRL_ORD_TBL'
table_name_dem_kaita = 'KPK1_PROD.MTRL_DEM_TBL'
table_name_dem_yano = 'KPS1_DVLP.MTRL_DEM_TBL'
table_name_dem_asahara = 'KPA1_PROD.MTRL_DEM_TBL'
table_name_dem_houhu = 'KPS1_PROD.MTRL_DEM_TBL'
table_name_acpt_kaita = 'KPK1_PROD.MTRL_ACPT_RSLT_TBL'
table_name_acpt_yano = 'KPS1_DVLP.MTRL_ACPT_RSLT_TBL'
table_name_acpt_asahara = 'KPA1_PROD.MTRL_ACPT_RSLT_TBL'
table_name_acpt_houhu = 'KPS1_PROD.MTRL_ACPT_RSLT_TBL'
col_l_two_code = 'try_delivery_destination_code, suppliers_name'
col_l_info = 'material_code, standard, thickness, width, length, parts_no'
col_l_ans = 'order_no, instructions, weight, deadline'
col_l_order = 'plan_planner_code, client_order_no, order_received, material_code, standard_name, size, parts_no, delivery_destination_code, delivery_destination_name, deadline, order_number_item, order_weight'
col_l_acpt_out = 'material_code, receipt_date, quantity_1'
col_l_ord = 'ORD_PLN_NO, MAK_RCV_NO, MTRL_CD, ORD_CD, BUYER_CD, MTRL_ACPT_LOC_CD, DLVR_PLN_DT, ORD_QTY, ORD_WGT'
col_l_dem = 'ORD_NO, ORD_PLN_NO'
col_l_acpt = 'ORD_NO, ACPT_DT, ACPT_RSLT_QTY, ACPT_RSLT_WGT'
try:
    df = function.df_read_sql(table_name, '', 'main')
    df_two = function.df_read_sql(table_name_two_code, col_l_two_code, 'main')
    df_info = function.df_read_sql(table_name_info, col_l_info, 'main')
    df_ans = function.df_read_sql(table_name_ans, col_l_ans, 'main')
    df_accept = function.df_read_sql(table_name_accept, '', 'main')
    df_order = function.df_read_sql(table_name_order, col_l_order, 'main')
    df_acpt_out = function.df_read_sql(table_name_acpt_out, col_l_acpt_out, 'main')
    df_ord_kaita = function.df_read_sql(table_name_ord_kaita, col_l_ord, 'prs_k')
    df_ord_yano = function.df_read_sql(table_name_ord_yano, col_l_ord, 'prs_y')
    df_ord_asahara = function.df_read_sql(table_name_ord_asahara, col_l_ord, 'prs_a')
    df_ord_houhu = function.df_read_sql(table_name_ord_houhu, col_l_ord, 'prs_h')
    df_dem_kaita = function.df_read_sql(table_name_dem_kaita, col_l_dem, 'prs_k')
    df_dem_yano = function.df_read_sql(table_name_dem_yano, col_l_dem, 'prs_y')
    df_dem_asahara = function.df_read_sql(table_name_dem_asahara, col_l_dem, 'prs_a')
    df_dem_houhu = function.df_read_sql(table_name_dem_houhu, col_l_dem, 'prs_h')
    df_acpt_kaita = function.df_read_sql(table_name_acpt_kaita, col_l_acpt, 'prs_k')
    df_acpt_yano = function.df_read_sql(table_name_acpt_yano, col_l_acpt, 'prs_y')
    df_acpt_asahara = function.df_read_sql(table_name_acpt_asahara, col_l_acpt, 'prs_a')
    df_acpt_houhu = function.df_read_sql(table_name_acpt_houhu, col_l_acpt, 'prs_h')
except Exception as ex:
    function.error_proc_linux(contents=str(ex), er_code="ER002", end_process="end")
try:
    col_l = ["order_no", "contract_no", "mtrl_code", "standard", "thickness", "width", "length", "parts_no",
             "supplier_code", "supplier_name", "buyer_code", "buyer_name", "delivery_destination_code_two",
             "delivery_destination_name", "scheduled_delivery_date", "mtrl_sheets_quantity_1", "mtrl_weight_quantity_1",
             "expected_answer_delivery_date", "mtrl_sheets_quantity_2", "mtrl_weight_quantity_2", "delivery_date",
             "mtrl_sheets_quantity_3", "mtrl_weight_quantity_3", "inspection_date", "mtrl_sheets_quantity_4",
             "mtrl_weight_quantity_4", "match", "detail_no"]
    col_l_ord = ['order_no', 'contract_no', 'mtrl_code', 'supplier_code', 'buyer_code', 'delivery_destination_code_two',
                 'scheduled_delivery_date', 'mtrl_sheets_quantity_1', 'mtrl_weight_quantity_1']
    col_l_dem = ['detail_no', 'order_no']
    col_l_acpt = ['detail_no', 'delivery_date', 'mtrl_sheets_quantity_3', 'mtrl_weight_quantity_3']
    col_l_order = ['plan_planner_code', 'order_no', 'contract_no', 'mtrl_code', 'standard', 'size', 'parts_no',
                   'delivery_destination_code_two', 'delivery_destination_name', 'scheduled_delivery_date',
                   'mtrl_sheets_quantity_1', 'mtrl_weight_quantity_1']
    col_l_acpt_out = ['mtrl_code', 'delivery_date', 'mtrl_weight_quantity_3']
    df_order.columns = col_l_order
    df_acpt_out.columns = col_l_acpt_out
    df_ord_kaita.columns = col_l_ord
    df_ord_yano.columns = col_l_ord
    df_ord_asahara.columns = col_l_ord
    df_ord_houhu.columns = col_l_ord
    df_dem_kaita.columns = col_l_dem
    df_dem_yano.columns = col_l_dem
    df_dem_asahara.columns = col_l_dem
    df_dem_houhu.columns = col_l_dem
    df_acpt_kaita.columns = col_l_acpt
    df_acpt_yano.columns = col_l_acpt
    df_acpt_asahara.columns = col_l_acpt
    df_acpt_houhu.columns = col_l_acpt
    df_ord = pd.concat([df_ord_kaita, df_ord_yano, df_ord_asahara, df_ord_houhu], ignore_index=True)
    del df_ord_kaita
    del df_ord_yano
    del df_ord_asahara
    del df_ord_houhu
    df_dem = pd.concat([df_dem_kaita, df_dem_yano, df_dem_asahara, df_dem_houhu], ignore_index=True)
    del df_dem_kaita
    del df_dem_yano
    del df_dem_asahara
    del df_dem_houhu
    df_acpt = pd.concat([df_acpt_kaita, df_acpt_yano, df_acpt_asahara, df_acpt_houhu], ignore_index=True)
    del df_acpt_kaita
    del df_acpt_yano
    del df_acpt_asahara
    del df_acpt_houhu
    gc.collect()
    df_ord['year'] = df_ord['scheduled_delivery_date'].str.slice(0, 6)
    df_acpt['year'] = df_acpt['delivery_date'].str.slice(0, 6)
    # 材料要求、明細番号代入&要求日による絞り込み
    dt = datetime.date.today()
    now_day = f"{dt.year}{dt.month:02d}"
    previous = dt - relativedelta(months=1)
    previous_day = f"{previous.year}{previous.month:02d}"
    ans_1 = df_ord[(df_ord['year'] == now_day)]
    ans_2 = df_ord[(df_ord['year'] == previous_day)]
    df_ord = pd.concat([ans_1, ans_2], ignore_index=True)
    del ans_1
    del ans_2
    df_ord = df_ord.drop(columns=['year'], axis=1)
    df_ord = df_ord.fillna("")
    df_ord = df_ord.applymap(lambda x: x.strip() if isinstance(x, str) else x)
    df_ord['detail_no'] = ""
    for r in df_ord.itertuples():
        ans = df_dem[(df_dem['order_no'] == r.order_no)]
        if not ans.empty:
            for row in ans.itertuples():
                df_ord.loc[(df_ord['order_no'] == row.order_no), 'detail_no'] = row.detail_no
    df_ord_ans = df_ord[(df_ord['detail_no'] != "")]
    df_del_list = df_ord[(df_ord['detail_no'] == "")]
    del df_ord
    # 材料不足情報追加
    df_ord_ans["scheduled_delivery_date"] = pd.to_datetime(df_ord_ans["scheduled_delivery_date"], format="%Y%m%d").dt.date
    df_ord_ans['standard'] = ""
    df_ord_ans['thickness'] = ""
    df_ord_ans['width'] = ""
    df_ord_ans['length'] = ""
    df_ord_ans['parts_no'] = ""
    df_ord_ans['supplier_name'] = ""
    df_ord_ans['buyer_name'] = ""
    df_ord_ans['delivery_destination_name'] = ""
    for r in df_ord_ans.itertuples():
        ans = df_info[(df_info['material_code'] == r.mtrl_code)]
        if not ans.empty:
            for row in ans.itertuples():
                df_ord_ans.loc[(df_ord_ans['mtrl_code'] == row.material_code), 'standard'] = row.standard
                df_ord_ans.loc[(df_ord_ans['mtrl_code'] == row.material_code), 'thickness'] = row.thickness
                df_ord_ans.loc[(df_ord_ans['mtrl_code'] == row.material_code), 'width'] = row.width
                df_ord_ans.loc[(df_ord_ans['mtrl_code'] == row.material_code), 'length'] = row.length
                df_ord_ans.loc[(df_ord_ans['mtrl_code'] == row.material_code), 'parts_no'] = row.parts_no
    del df_info
    for r in df_two.itertuples():
        df_ord_ans.loc[(df_ord_ans['delivery_destination_code_two'] == r.try_delivery_destination_code), 'delivery_destination_name'] = r.suppliers_name
    del df_two
    gc.collect()
    # 材料受入実績追記
    df_ord_ans['delivery_date'] = ""
    df_ord_ans['mtrl_sheets_quantity_3'] = 0
    df_ord_ans['mtrl_weight_quantity_3'] = 0
    df_acpt = df_acpt.groupby(["detail_no"], as_index=False).agg({
        "mtrl_sheets_quantity_3": "sum",
        "mtrl_weight_quantity_3": "sum",
        "delivery_date": "first",
    })
    for r in df_ord_ans.itertuples():
        ans = df_acpt[(df_acpt['detail_no'] == r.detail_no)]
        if not ans.empty:
            for row in ans.itertuples():
                df_ord_ans.loc[(df_ord_ans['detail_no'] == row.detail_no), 'delivery_date'] = row.delivery_date
                df_ord_ans.loc[(df_ord_ans['detail_no'] == row.detail_no), 'mtrl_sheets_quantity_3'] = row.mtrl_sheets_quantity_3
                df_ord_ans.loc[(df_ord_ans['detail_no'] == row.detail_no), 'mtrl_weight_quantity_3'] = row.mtrl_weight_quantity_3
    del df_acpt
    df_ord_ans['delivery_date'] = df_ord_ans['delivery_date'].str.slice(0, 8)
    df_ord_ans["delivery_date"] = pd.to_datetime(df_ord_ans["delivery_date"], format="%Y%m%d").dt.date
    # 材料回答済み明細追記
    df_ans['order_no'] = df_ans['order_no'].fillna("")
    df_ans = df_ans[(df_ans['order_no'] != "")]
    df_ans = df_ans.groupby(["order_no"], as_index=False).agg({
            "instructions": "sum",
            "weight": "sum",
            "deadline": "first",
        })
    df_ord_ans['expected_answer_delivery_date'] = ""
    df_ord_ans['mtrl_sheets_quantity_2'] = 0
    df_ord_ans['mtrl_weight_quantity_2'] = 0
    for r in df_ord_ans.itertuples():
        ans = df_ans[(df_ans['order_no'] == r.contract_no)]
        if not ans.empty:
            for row in ans.itertuples():
                df_ord_ans.loc[(df_ord_ans['contract_no'] == row.order_no), 'expected_answer_delivery_date'] = row.deadline
                df_ord_ans.loc[(df_ord_ans['contract_no'] == row.order_no), 'mtrl_sheets_quantity_2'] = row.instructions
                df_ord_ans.loc[(df_ord_ans['contract_no'] == row.order_no), 'mtrl_weight_quantity_2'] = row.weight
    del df_ans
    # 材料検収明細追記
    df_ord_ans['inspection_date'] = ""
    df_ord_ans['mtrl_sheets_quantity_4'] = 0
    df_ord_ans['mtrl_weight_quantity_4'] = 0
    df_accept['order_no'] = df_accept['order_no'].fillna("")
    s_day = datetime.datetime.strptime(previous_day + "01", '%Y%m%d').date()
    ans = calendar.monthrange(int(now_day[0:4]), int(now_day[4:6]))[1]
    e_day = datetime.datetime.strptime(now_day + str(ans), '%Y%m%d').date()
    df_accept = df_accept[(df_accept['delivery_date'] >= s_day) & (df_accept['delivery_date'] <= e_day)]
    df_accept = df_accept.sort_values(by=['order_no', 'mtrl_code', 'delivery_date'], ascending=[True, True, True])
    df_accept_1 = df_accept.groupby(['order_no', 'mtrl_code', 'delivery_date', 'delivery_destination_code_two'], as_index=False).agg({
        "mtrl_sheets_quantity": "sum",
        "mtrl_weight_quantity": "sum",
    })
    for r in df_ord_ans.itertuples():
        ans = df_accept_1[(df_accept_1['order_no'] == r.order_no)]
        if not ans.empty:
            for row in ans.itertuples():
                df_ord_ans.loc[(df_ord_ans['order_no'] == row.order_no), 'inspection_date'] = row.delivery_date
                df_ord_ans.loc[(df_ord_ans['order_no'] == row.order_no), 'mtrl_sheets_quantity_4'] = row.mtrl_sheets_quantity
                df_ord_ans.loc[(df_ord_ans['order_no'] == row.order_no), 'mtrl_weight_quantity_4'] = row.mtrl_weight_quantity
    df_ord_ans_2 = df_ord_ans[(df_ord_ans['mtrl_weight_quantity_4'] == 0)]
    df_accept_2 = df_accept[(df_accept['order_no'] == "")]
    df_accept_2 = df_accept_2.groupby(['mtrl_code', 'delivery_date', 'delivery_destination_code_two'], as_index=False).agg({
        "mtrl_sheets_quantity": "sum",
        "mtrl_weight_quantity": "sum",
        "order_no": "first"
    })
    for r in df_ord_ans_2.itertuples():
        ans = df_accept_2[(df_accept_2['mtrl_code'] == r.mtrl_code) & (df_accept_2['delivery_date'] == r.delivery_date)]
        if not ans.empty:
            for row in ans.itertuples():
                df_ord_ans.loc[(df_ord_ans['mtrl_code'] == r.mtrl_code) & (df_ord_ans['delivery_date'] == r.delivery_date) & (df_ord_ans['mtrl_weight_quantity_4'] == 0), 'inspection_date'] = row.delivery_date
                df_ord_ans.loc[(df_ord_ans['mtrl_code'] == r.mtrl_code) & (df_ord_ans['delivery_date'] == r.delivery_date) & (df_ord_ans['mtrl_weight_quantity_4'] == 0), 'mtrl_sheets_quantity_4'] = row.mtrl_sheets_quantity
                df_ord_ans.loc[(df_ord_ans['mtrl_code'] == r.mtrl_code) & (df_ord_ans['delivery_date'] == r.delivery_date) & (df_ord_ans['mtrl_weight_quantity_4'] == 0), 'mtrl_weight_quantity_4'] = row.mtrl_weight_quantity
    del df_accept_1
    del df_accept_2
    del df_ord_ans_2
    gc.collect()
    # 外注明細編集
    df_order = df_order[(df_order['scheduled_delivery_date'] >= s_day) & (df_order['scheduled_delivery_date'] <= e_day)]
    df_order = df_order.groupby(["order_no"], as_index=False).agg({
        "plan_planner_code": "first",
        "contract_no": "first",
        "mtrl_code": "first",
        "standard": "first",
        "size": "first",
        "parts_no": "first",
        "delivery_destination_code_two": "first",
        "delivery_destination_name": "first",
        "scheduled_delivery_date": "first",
        "mtrl_sheets_quantity_1": "first",
        "mtrl_weight_quantity_1": "first",
    })
    plan_l = ["1423", "9706", "9705", "9921", "6060", "9970"]
    for plan in plan_l:
        df_order = df_order[(df_order['plan_planner_code'] != str(plan))]
    df_order['thickness'] = ""
    df_order['width'] = ""
    df_order['length'] = ""
    df_order[['thickness', 'width', 'length']] = df_order['size'].str.split('x', expand=True)
    df_order['length'] = df_order['length'].str.replace('H', '0', regex=False)
    df_order['length'] = df_order['length'].str.replace('C', '0', regex=False)
    df_order = df_order.drop(columns=['plan_planner_code', 'size'], axis=1)
    df_order['parts_no'] = df_order['parts_no'].str.slice(0, 4) + "-" + df_order['parts_no'].str.slice(4, 6) + "-" + \
                           df_order['parts_no'].str.slice(6, 11)
    # 材料外注受入実績追記
    df_order['delivery_date'] = ""
    df_order['mtrl_sheets_quantity_3'] = 0
    df_order['mtrl_weight_quantity_3'] = 0
    df_acpt_out = df_acpt_out[(df_acpt_out['delivery_date'] >= s_day) & (df_acpt_out['delivery_date'] <= e_day)]
    df_acpt_out = df_acpt_out.groupby(["mtrl_code", "delivery_date"], as_index=False).agg({
        "mtrl_weight_quantity_3": "sum"
    })
    for r in df_order.itertuples():
        ans = df_acpt_out[(df_acpt_out['mtrl_code'] == r.mtrl_code) & (df_acpt_out['delivery_date'] == r.scheduled_delivery_date)]
        if not ans.empty:
            for row in ans.itertuples():
                df_order.loc[(df_order['mtrl_code'] == row.mtrl_code) & (df_order['scheduled_delivery_date'] == row.delivery_date), 'delivery_date'] = row.delivery_date
                df_order.loc[(df_order['mtrl_code'] == row.mtrl_code) & (df_order['scheduled_delivery_date'] == row.delivery_date), 'mtrl_weight_quantity_3'] = row.mtrl_weight_quantity_3
    # 材料外注受入実績追記
    df_order['inspection_date'] = ""
    df_order['mtrl_sheets_quantity_4'] = 0
    df_order['mtrl_weight_quantity_4'] = 0
    for r in df_order.itertuples():
        ans = df_accept[(df_accept['order_no'] == r.order_no)]
        if not ans.empty:
            for row in ans.itertuples():
                df_order.loc[(df_order['order_no'] == row.order_no), 'inspection_date'] = row.delivery_date
                df_order.loc[(df_order['order_no'] == row.order_no), 'mtrl_sheets_quantity_4'] = row.mtrl_sheets_quantity
                df_order.loc[(df_order['order_no'] == row.order_no), 'mtrl_weight_quantity_4'] = row.mtrl_weight_quantity
    # 明細結合_社内&外注
    df_order['supplier_code'] = ""
    df_order['supplier_name'] = ""
    df_order['buyer_code'] = ""
    df_order['buyer_name'] = ""
    df_order['expected_answer_delivery_date'] = ""
    df_order['mtrl_sheets_quantity_2'] = 0
    df_order['mtrl_weight_quantity_2'] = 0
    df_order['detail_no'] = "-"
    df_match = pd.concat([df_ord_ans, df_order], ignore_index=True)
    del df_ord_ans
    del df_order
    del df_acpt_out
    gc.collect()
    # 明細、システム突合処理
    df_match['match'] = ""
    for r in df_match.itertuples():
        if r.mtrl_code.upper().startswith("G") or r.mtrl_code.upper().startswith("H") or r.mtrl_code.upper().startswith("01"):
            if float(r.mtrl_weight_quantity_4) != 0:
                if float(r.mtrl_weight_quantity_3) == float(r.mtrl_weight_quantity_4):
                    df_match.loc[(df_match['order_no'] == r.order_no), 'match'] = "確認済"
                else:
                    df_match.loc[(df_match['order_no'] == r.order_no), 'match'] = "未確認"
            else:
                df_match.loc[(df_match['order_no'] == r.order_no), 'match'] = "未確認"
        else:
            if float(r.mtrl_sheets_quantity_4) != 0:
                if float(r.mtrl_sheets_quantity_3) == float(r.mtrl_sheets_quantity_4):
                    df_match.loc[(df_match['order_no'] == r.order_no), 'match'] = "確認済"
                else:
                    df_match.loc[(df_match['order_no'] == r.order_no), 'match'] = "未確認"
            else:
                df_match.loc[(df_match['order_no'] == r.order_no), 'match'] = "未確認"
except Exception as ex:
    function.error_proc_linux(contents=str(ex), er_code="ER013", end_process="end")
try:
    # キャンセル明細削除_社内
    col_t_where = {'order_no': 1}
    for r in df_del_list.itertuples():
        ans = df[(df['order_no'] == r.order_no)]
        if not ans.empty:
            val_l_where = [r.order_no]
            function.tb_sql_delete(table_name, col_t_where, val_l_where)
    # キャンセル明細削除_社外
    col_t_where = {'order_no': 1}
    df_del_list = df_match[(df_match['detail_no'] == "-")]
    df['detail_no'] = df['detail_no'].fillna("")
    df_check = df[(df['scheduled_delivery_date'] >= s_day) & (df['scheduled_delivery_date'] <= e_day) & (df['detail_no'] == "-")]
    for r in df_check.itertuples():
        ans = df_del_list[(df_del_list['order_no'] == r.order_no)]
        if ans.empty:
            val_l_where = [r.order_no]
            function.tb_sql_delete(table_name, col_t_where, val_l_where)
    del df_del_list
    del df_check
except Exception as ex:
    function.error_proc_linux(contents=str(ex), er_code="ER004", end_process="end")
try:
    # システム再突合処理_MS出庫日に1日加算
    df_match_ans = df_match[(df_match['match'] != "確認済")]
    df_match_ans = df_match_ans[(df_match_ans['mtrl_weight_quantity_4'] == 0)]
    for r in df_accept.itertuples():
        day = r.delivery_date + relativedelta(days=1)
        ans = df_match_ans[(df_match_ans['delivery_date'] == day) & (df_match_ans['mtrl_code'] == r.mtrl_code)]
        if not ans.empty:
            df_match.loc[(df_match['delivery_date'] == day) & (df_match['mtrl_code'] == r.mtrl_code), 'inspection_date'] = r.delivery_date
            df_match.loc[(df_match['delivery_date'] == day) & (df_match['mtrl_code'] == r.mtrl_code), 'mtrl_sheets_quantity_4'] = r.mtrl_sheets_quantity
            df_match.loc[(df_match['delivery_date'] == day) & (df_match['mtrl_code'] == r.mtrl_code), 'mtrl_weight_quantity_4'] = r.mtrl_weight_quantity
    for r in df_match.itertuples():
        if r.mtrl_code.upper().startswith("G") or r.mtrl_code.upper().startswith("H") or r.mtrl_code.upper().startswith("01"):
            if float(r.mtrl_weight_quantity_4) != 0:
                if float(r.mtrl_weight_quantity_3) == float(r.mtrl_weight_quantity_4):
                    df_match.loc[(df_match['order_no'] == r.order_no), 'match'] = "確認済"
                else:
                    df_match.loc[(df_match['order_no'] == r.order_no), 'match'] = "未確認"
            else:
                df_match.loc[(df_match['order_no'] == r.order_no), 'match'] = "未確認"
        else:
            if float(r.mtrl_sheets_quantity_4) != 0:
                if float(r.mtrl_sheets_quantity_3) == float(r.mtrl_sheets_quantity_4):
                    df_match.loc[(df_match['order_no'] == r.order_no), 'match'] = "確認済"
                else:
                    df_match.loc[(df_match['order_no'] == r.order_no), 'match'] = "未確認"
            else:
                df_match.loc[(df_match['order_no'] == r.order_no), 'match'] = "未確認"
    del df_match_ans
    gc.collect()
except Exception as ex:
    function.error_proc_linux(contents=str(ex), er_code="ER013", end_process="end")
try:
    # テーブル代入
    df_match = df_match.fillna("")
    df_match = df_match[(df_match['contract_no'] != "")]
    df['forced_match'] = df['forced_match'].fillna("")
    col_l_int = ["mtrl_sheets_quantity_1", "mtrl_sheets_quantity_2", "mtrl_sheets_quantity_3", "mtrl_sheets_quantity_4"]
    col_l_float = ['mtrl_weight_quantity_1', 'mtrl_weight_quantity_2', 'mtrl_weight_quantity_3', 'mtrl_weight_quantity_4']
    col_l_date = []
    text_tuple_ins = []
    col_l_where = {'order_no': 1}
    text_tuple_up = []
    for r in df_match.itertuples():
        ans = df[(df['order_no'] == str(r.order_no))]
        if ans.empty:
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
            text_tuple_ins.append(tuple(ans_l))
        else:
            val_l_where = [str(r.order_no)]
            ans_l = []
            for col in col_l:
                if col == "match":
                    if r.match != "確認済":
                        for row in ans.itertuples():
                            if str(row.forced_match) != "":
                                value = "確認済"
                            else:
                                value = "未確認"
                    else:
                        value = "確認済"
                else:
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
            text_tuple_up.append(tuple(params))
    function.text_sql_bulk_inserts(table_name, col_l, text_tuple_ins)
    function.text_sql_bulk_update(table_name, col_l, text_tuple_up, col_l_where)
except Exception as ex:
    function.error_proc_linux(contents=str(ex), er_code="ER004", end_process="end")
# 完了メール送信
plus_text = "プロセス：材料入庫一覧更新\n"
plus_text += "処理時刻:" + str(datetime.datetime.now()) + "\n"
ans = function.mail_send_proc_linux(13, 0, 'mail_send_auto_system', None, plus_text)
