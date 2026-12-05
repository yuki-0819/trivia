import sys
import datetime
from decimal import Decimal, ROUND_HALF_UP
import calendar


import pandas as pd
from dateutil.relativedelta import relativedelta

import mdl_function_list_linux as function

ans, val_l = function.auto_start_flag("flag_1018")
site = '12:マツダスチール'
table_name = "t_price.mtrl_claim"
table_name_hst = "t_price.mtrl_claim_hst"
table_name_kics = "t_price.mtrl_claim_kics"
table_name_hst_kics = "t_price.mtrl_claim_hst_kics"
table_name_info = "m_basic_unit.mtrl_claim_info_kics"
table_name_mtrl_info = "m_basic_unit.material_information"
table_name_order_hst = "t_material_order.order_hst"
table_name_out_acc = "t_achievements.outsourcing_material_acceptance"
table_name_two_code = 'm_code.try_outsourcing_code'
table_name_stock = 't_achievements.mtrl_stock_receipt_list'
table_name_dlvr = 'KICS01_PROD.T_MTRL_DLVR_RSLT'
table_name_price = 'KICS01_PROD.M_MTRL_UNIT'
col_l = 'process_year, site, order_number, item_no, claim_check'
col_l_hst = 'order_number, item_no'
col_l_hst_kics = 'material_code, parts_no, thickness, width, length, receipt_date'
col_l_mst = 'material_code, standard'
col_l_code = 'suppliers_code, suppliers_name, try_delivery_destination_code'
col_l_order = 'order_id, order_no, parts_no, material_code, standard, thickness, width, length, deadline, quantity, unit, deadline_change, quantity_change, quantity_achievements, delivery_date, try_construction_no, delivery_code'
col_l_stock = 'order_no, mtrl_code, thickness, width, length, delivery_date, mtrl_sheets_quantity_3, mtrl_weight_quantity_3'
col_l_out_acc = 'code, material_code, parts_no, standard, size, receipt_date, quantity_1, unit_1, quantity_2, unit_2'
col_l_dlvr = 'ORD_NO, PRT_PARTS_NO, MTRL_CD, MTRL_SIZE_THK, MTRL_SIZE_WID, MTRL_SIZE_LENGTH, SALES_YMD, CHD_QTY, PRD_WGT, PRD_UNIT, PRD_AOM, BUYER_CD, BUYER_DLVRTO_CD, DLVRY_NO'
col_l_price = 'MTRL_CD, APP_STA_YMD, APP_END_YMD, TRPT_MTRL_WGT_UNIT_STK_IN'
try:
    df = function.df_read_sql(table_name, col_l, "main")
    df_hst = function.df_read_sql(table_name_hst, col_l_hst, "main")
    df_hst_kics = function.df_read_sql(table_name_hst_kics, col_l_hst_kics, "main")
    df_mst = function.df_read_sql(table_name_mtrl_info, col_l_mst, "main")
    df_code = function.df_read_sql(table_name_two_code, col_l_code, "main")
    df_order = function.df_read_sql(table_name_order_hst, col_l_order, "main")
    df_stock = function.df_read_sql(table_name_stock, col_l_stock, "main")
    df_out_acc = function.df_read_sql(table_name_out_acc, col_l_out_acc, "main")
    df_dlvr = function.df_read_sql(table_name_dlvr, col_l_dlvr, "kics")
    df_price = function.df_read_sql(table_name_price, col_l_price, 'kics')
except Exception as ex:
    function.error_proc_linux(contents=str(ex), er_code="ER002", end_process="end")
try:
    col_l_dlvr = ['order_number', 'parts_no', 'mtrl_code', 'thickness', 'width', 'length', 'delivery_date_claim',
                  'sheets_quantity_claim', 'weight_quantity_claim', 'claim_price_claim', 'claim_money', 'supplier_code',
                  'location_code', 'delivery_number']
    col_l_price = ['mtrl_code', 'start', 'end', 'price']
    col_l_ins = ['item_no', 'process_year', 'mtrl_standard', 'supplier_name', 'location_name',
                 'voucher_number', 'delivery_date_hst', 'sheets_quantity_hst', 'weight_quantity_hst',
                 'claim_price_hst', 'claim_check', 'site', 'processor', 'processing_date']
    col_l_kics = ["item_no", "process_year", "supplier_code", "delivery_number", "material_code", "thickness",
                      "width", "length", "parts_no", "parts_no_colour", "parts_no_procedure", "receipt_date",
                      "adjustment_money", "warehousing_number", "warehousing_weight", "ws", "billing_address",
                      "payment_destination", "destination_ms", "new_material_price", "provision_division",
                      "shipping_price", "coil_no", "order_no_1", "construction_no_klx", "registration_date_1",
                      "mill_symbol", "order_no_2", "remarks"]
    df_dlvr.columns = col_l_dlvr
    df_price.columns = col_l_price
    col_l = col_l_dlvr + col_l_ins
    df_price = df_price.applymap(lambda x: x.strip() if isinstance(x, str) else x)
    dt = datetime.datetime.now()
    now_day = f"{dt.year}{dt.month:02d}"
    previous = dt - relativedelta(months=1)
    previous_day = f"{previous.year}{previous.month:02d}"
    df_price["start"] = pd.to_datetime(df_price['start'], format="%Y%m%d").dt.date
    df_price['end'] = df_price['end'].str.replace('29991231', '21001231')
    df_price['end'] = pd.to_datetime(df_price['end'], format="%Y%m%d").dt.date
    df_dlvr['year'] = df_dlvr['delivery_date_claim'].str.slice(0, 6)
    df_dlvr['process_year'] = ""
    ans_1 = df_dlvr[(df_dlvr['year'] == now_day)]
    ans_1['process_year'] = str(now_day)
    ans_2 = df_dlvr[(df_dlvr['year'] == previous_day)]
    ans_2['process_year'] = str(previous_day)
    df_dlvr = pd.concat([ans_1, ans_2], ignore_index=True)
    if df_dlvr.empty:
        sys.exit()
    df_dlvr = df_dlvr.drop(columns=['year'], axis=1)
    df_dlvr = df_dlvr.applymap(lambda x: x.strip() if isinstance(x, str) else x)
    df_dlvr["delivery_date_claim"] = pd.to_datetime(df_dlvr["delivery_date_claim"], format="%Y%m%d").dt.date
    df_dlvr = df_dlvr.groupby(['mtrl_code', 'thickness', 'width', 'length', 'location_code', 'delivery_date_claim'], as_index=False).agg({
            "order_number": "first",
            "sheets_quantity_claim": "sum",
            "weight_quantity_claim": "sum",
            "claim_price_claim": "first",
            "claim_money": "sum",
            "supplier_code": "first",
            "delivery_number": "first",
            "parts_no": "first",
            "process_year": "first"
        })
    for col in col_l_ins:
        if col == "sheets_quantity_hst" or col == "weight_quantity_hst" or col == "claim_price_hst":
            df_dlvr[col] = 0
        else:
            df_dlvr[col] = ""
    # 明細不足情報追記
    df_dlvr['site'] = str(site)
    df_dlvr['supplier_name'] = "マツダスチール"
    df_dlvr['claim_check'] = "未確認"
    for r in df_mst.itertuples():
        ans = df_dlvr[(df_dlvr['mtrl_code'] == r.material_code)]
        if not ans.empty:
            df_dlvr.loc[(df_dlvr['mtrl_code'] == r.material_code), 'mtrl_standard'] = r.standard
    del df_mst
    for r in df_code.itertuples():
        ans = df_dlvr[(df_dlvr['location_code'] == r.suppliers_code)]
        if not ans.empty:
            df_dlvr.loc[(df_dlvr['location_code'] == r.suppliers_code), 'location_name'] = r.suppliers_name
    for r in df_dlvr.itertuples():
        ans = df_price[(df_price['start'] <= r.delivery_date_claim) & (df_price['end'] >= r.delivery_date_claim) & (df_price['mtrl_code'] == r.mtrl_code)]
        if not ans.empty:
            for row in ans.itertuples():
                df_dlvr.loc[(df_dlvr['delivery_date_claim'] == r.delivery_date_claim) & (df_dlvr['mtrl_code'] == r.mtrl_code), 'claim_price_hst'] = row.price
    del df_price
    ans_1 = df_order[(df_order['order_id'].str.startswith('add'))]
    ans_2 = df_order[(df_order['order_id'].str.startswith('try'))]
    df_order = pd.concat([ans_1, ans_2], ignore_index=True)
    del ans_1
    del ans_2
    df_dlvr['thickness'] = df_dlvr['thickness'].astype('float')
    df_dlvr['width'] = df_dlvr['width'].astype('float')
    df_dlvr['length'] = df_dlvr['length'].astype('float')
    df_order['thickness'] = df_order['thickness'].astype('float')
    df_order['width'] = df_order['width'].astype('float')
    df_order['length'] = df_order['length'].astype('float')
    df_order['deadline_change'] = df_order['deadline_change'].fillna("")
    df_order['delivery_date'] = df_order['delivery_date'].fillna("")
    df_order['quantity_change'] = df_order['quantity_change'].fillna("")
    df_order['quantity_achievements'] = df_order['quantity_achievements'].fillna("")
    for r in df_order.itertuples():
        df_order.loc[(df_order['order_id'] == r.order_id) & (df_order['deadline_change'] != ""), 'deadline'] = r.deadline_change
        df_order.loc[(df_order['order_id'] == r.order_id) & (df_order['delivery_date'] != ""), 'deadline'] = r.delivery_date
        df_order.loc[(df_order['order_id'] == r.order_id) & (df_order['quantity_change'] != ""), 'quantity'] = r.quantity_change
        df_order.loc[(df_order['order_id'] == r.order_id) & (df_order['quantity_achievements'] != ""), 'quantity'] = r.quantity_achievements
    df_order = df_order.drop(columns=['deadline_change', 'quantity_change', 'quantity_achievements',
                                      'delivery_date'], axis=1)
    ans = calendar.monthrange(int(now_day[0:4]), int(now_day[4:6]))[1]
    year_s = datetime.datetime.strptime(str(previous_day[0:4]) + str(previous_day[4:6]) + "01", "%Y%m%d").date()
    year_e = datetime.datetime.strptime(str(now_day[0:4]) + str(now_day[4:6]) + str(ans), "%Y%m%d").date()
    df_order = df_order[(df_order['deadline'] >= year_s) & (df_order['deadline'] <= year_e)]
    for r in df_code.itertuples():
        df_order.loc[(df_order['delivery_code'] == r.try_delivery_destination_code), 'delivery_code'] = r.suppliers_code
    del df_code
    for r in df_dlvr.itertuples():
        ans = df_order[(df_order['order_no'] == r.order_number)]
        if not ans.empty:
            for row in ans.itertuples():
                df_dlvr.loc[(df_dlvr['order_number'] == row.order_no), 'delivery_date_hst'] = row.deadline
                df_dlvr.loc[(df_dlvr['order_number'] == row.order_no), 'voucher_number'] = row.try_construction_no
                df_dlvr.loc[(df_dlvr['order_number'] == row.order_no), 'parts_no'] = row.parts_no
                df_dlvr.loc[(df_dlvr['order_number'] == row.order_no), 'mtrl_standard'] = row.standard
                if row.unit == "枚":
                    df_dlvr.loc[(df_dlvr['order_number'] == row.order_no), 'sheets_quantity_hst'] = row.quantity
                else:
                    df_dlvr.loc[(df_dlvr['order_number'] == row.order_no), 'weight_quantity_hst'] = row.quantity
        else:
            ans = df_order[(df_order['thickness'] == r.thickness) & (df_order['width'] == r.width) & (df_order['length'] == r.length) & (df_order['delivery_code'] == r.location_code)]
            if not ans.empty:
                for row in ans.itertuples():
                    df_dlvr.loc[(df_dlvr['thickness'] == row.thickness) & (df_dlvr['width'] == row.width) & (df_dlvr['length'] == row.length) & (df_order['delivery_code'] == r.location_code), 'order_number'] = row.order_no
                    df_dlvr.loc[(df_dlvr['thickness'] == row.thickness) & (df_dlvr['width'] == row.width) & (df_dlvr['length'] == row.length) & (df_order['delivery_code'] == r.location_code), 'voucher_number'] = row.try_construction_no
                    df_dlvr.loc[(df_dlvr['thickness'] == row.thickness) & (df_dlvr['width'] == row.width) & (df_dlvr['length'] == row.length) & (df_order['delivery_code'] == r.location_code), 'delivery_date_hst'] = row.deadline
                    df_dlvr.loc[(df_dlvr['thickness'] == row.thickness) & (df_dlvr['width'] == row.width) & (df_dlvr['length'] == row.length) & (df_order['delivery_code'] == r.location_code), 'parts_no'] = row.parts_no
                    df_dlvr.loc[(df_dlvr['thickness'] == row.thickness) & (df_dlvr['width'] == row.width) & (df_dlvr['length'] == row.length) & (df_order['delivery_code'] == r.location_code), 'mtrl_standard'] = row.standard
                    if row.unit == "枚":
                        df_dlvr.loc[(df_dlvr['thickness'] == row.thickness) & (df_dlvr['width'] == row.width) & (df_dlvr['length'] == row.length) & (df_order['delivery_code'] == r.location_code), 'sheets_quantity_hst'] = row.quantity
                    else:
                        df_dlvr.loc[(df_dlvr['thickness'] == row.thickness) & (df_dlvr['width'] == row.width) & (df_dlvr['length'] == row.length) & (df_order['delivery_code'] == r.location_code), 'weight_quantity_hst'] = row.quantity
    del df_order
    df_stock = df_stock[(df_stock['delivery_date'] >= year_s) & (df_stock['delivery_date'] <= year_e)]
    for r in df_dlvr.itertuples():
        ans = df_stock[(df_stock['order_no'] == r.order_number)]
        if not ans.empty:
            for row in ans.itertuples():
                df_dlvr.loc[(df_dlvr['order_number'] == row.order_no), 'delivery_date_hst'] = row.delivery_date
                df_dlvr.loc[(df_dlvr['order_number'] == row.order_no), 'sheets_quantity_hst'] = row.mtrl_sheets_quantity_3
                df_dlvr.loc[(df_dlvr['order_number'] == row.order_no), 'weight_quantity_hst'] = row.mtrl_weight_quantity_3
        else:
            ans = df_stock[(df_stock['mtrl_code'] == r.mtrl_code) & (df_stock['thickness'] == r.thickness) & (df_stock['width'] == r.width) & (df_stock['length'] == r.length) & (df_stock['delivery_date'] == r.delivery_date_claim)]
            if not ans.empty:
                for row in ans.itertuples():
                    df_dlvr.loc[(df_dlvr['mtrl_code'] == row.mtrl_code) & (df_dlvr['thickness'] == row.thickness) & (df_dlvr['width'] == row.width) & (df_dlvr['length'] == row.length) & (df_dlvr['delivery_date_claim'] == row.delivery_date), 'delivery_date_hst'] = row.delivery_date
                    df_dlvr.loc[(df_dlvr['mtrl_code'] == row.mtrl_code) & (df_dlvr['thickness'] == row.thickness) & (df_dlvr['width'] == row.width) & (df_dlvr['length'] == row.length) & (df_dlvr['delivery_date_claim'] == row.delivery_date), 'sheets_quantity_hst'] = row.mtrl_sheets_quantity_3
                    df_dlvr.loc[(df_dlvr['mtrl_code'] == row.mtrl_code) & (df_dlvr['thickness'] == row.thickness) & (df_dlvr['width'] == row.width) & (df_dlvr['length'] == row.length) & (df_dlvr['delivery_date_claim'] == row.delivery_date), 'weight_quantity_hst'] = row.mtrl_weight_quantity_3
    del df_stock
    df_out_acc = df_out_acc[(df_out_acc['receipt_date'] >= year_s) & (df_out_acc['receipt_date'] <= year_e)]
    df_out_acc = df_out_acc.groupby(['material_code', 'size', 'receipt_date'], as_index=False).agg({
            "parts_no": "first",
            "standard": "first",
            "quantity_1": "sum",
            "quantity_2": "sum",
            "code": "first",
            "unit_1": "first",
            "unit_2": "first"
        })
    df_out_acc['size'] = df_out_acc['size'].str.replace("*ｱｴﾝ", "")
    df_out_acc['size'] = df_out_acc['size'].str.replace("(3%)", "")
    df_out_acc['size'] = df_out_acc['size'].str.replace("X", "*")
    df_out_acc['size'] = df_out_acc['size'].str.replace("C", "0")
    df_out_acc['size'] = df_out_acc['size'].str.replace(" ", "")
    df_out_acc['size'] = df_out_acc['size'].str.replace("　", "")
    ans_1 = df_out_acc[(df_out_acc['code'] != "2737")]
    ans_2 = df_out_acc[(df_out_acc['code'] == "2737")]
    ans_2['size'] = ans_2['size'] + "*0"
    df_out_acc = pd.concat([ans_1, ans_2], ignore_index=True)
    df_out_acc['thickness'] = ""
    df_out_acc['width'] = ""
    df_out_acc['length'] = ""
    df_out_acc[['thickness', 'width', 'length']] = df_out_acc['size'].str.split('*', n=2, expand=True).fillna("")
    df_out_acc = df_out_acc.applymap(lambda x: x.strip() if isinstance(x, str) else x)
    for r in df_dlvr.itertuples():
        ans = df_out_acc[(df_out_acc['material_code'] == r.mtrl_code) & (df_out_acc['thickness'] == r.thickness) & (df_out_acc['width'] == r.width) & (df_out_acc['length'] == r.length) & (df_out_acc['receipt_date'] == r.delivery_date_claim)]
        if not ans.empty:
            for row in ans.itertuples():
                df_dlvr.loc[(df_dlvr['mtrl_code'] == row.material_code) & (df_dlvr['thickness'] == row.thickness) & (df_dlvr['width'] == row.width) & (df_dlvr['length'] == row.length) & (df_dlvr['delivery_date_claim'] == row.receipt_date), 'delivery_date_hst'] = row.receipt_date
                df_dlvr.loc[(df_dlvr['mtrl_code'] == row.material_code) & (df_dlvr['thickness'] == row.thickness) & (df_dlvr['width'] == row.width) & (df_dlvr['length'] == row.length) & (df_dlvr['delivery_date_claim'] == row.receipt_date), 'sheets_quantity_hst'] = row.quantity_2
                df_dlvr.loc[(df_dlvr['mtrl_code'] == row.material_code) & (df_dlvr['thickness'] == row.thickness) & (df_dlvr['width'] == row.width) & (df_dlvr['length'] == row.length) & (df_dlvr['delivery_date_claim'] == row.receipt_date), 'weight_quantity_hst'] = row.quantity_1
    del ans
    del df_out_acc
    # 連番付与
    year = now_day[2:4]
    month = now_day[4:6]
    order = "NO" + str(year) + str(month)
    df_no = function.df_read_sql(table_name, "", "main")
    no_ans = ""
    for i, r in enumerate(df_dlvr.itertuples()):
        if no_ans == "":
            if df_no is None:
                df_no_hst = function.df_read_sql(table_name_hst, "", "main")
                if df_no_hst is None:
                    no_ans = order + "000001"
                else:
                    df_no_hst['order_year_month'] = df_no_hst['item_no'].str.slice(0, 6)
                    df_no_hst = df_no_hst[(df_no_hst['order_year_month'] == order)]
                    if df_no_hst.empty:
                        no_ans = order + "000001"
                    else:
                        df_no_hst = df_no_hst.fillna("").sort_values(by=['item_no'], ascending=[False])
                        no = ""
                        for row in df_no_hst.itertuples():
                            no = row.item_no
                            break
                        no = int(no[8:14])
                        if no < 9:
                            no_ans = order + "00000" + str(no + 1)
                        elif no < 99:
                            no_ans = order + "0000" + str(no + 1)
                        elif no < 999:
                            no_ans = order + "000" + str(no + 1)
                        elif no < 9999:
                            no_ans = order + "00" + str(no + 1)
                        elif no < 99999:
                            no_ans = order + "0" + str(no + 1)
                        else:
                            no_ans = order + str(no + 1)
            else:
                df_no = df_no.fillna("")
                df_no['order_year_month'] = df_no['item_no'].str.slice(0, 6)
                df_no_ans = df_no[(df_no['order_year_month'] == order)]
                if df_no_ans.empty:
                    no_ans = order + "000001"
                else:
                    df_no_ans = df_no_ans.fillna("").sort_values(by=['item_no'], ascending=[False])
                    no = ""
                    for row in df_no_ans.itertuples():
                        no = row.item_no
                        break
                    no = int(no[8:14])
                    if no < 9:
                        no_ans = order + "00000" + str(no + 1)
                    elif no < 99:
                        no_ans = order + "0000" + str(no + 1)
                    elif no < 999:
                        no_ans = order + "000" + str(no + 1)
                    elif no < 9999:
                        no_ans = order + "00" + str(no + 1)
                    elif no < 99999:
                        no_ans = order + "0" + str(no + 1)
                    else:
                        no_ans = order + str(no + 1)
        else:
            no = int(no_ans[8:14])
            if no < 9:
                no_ans = order + "00000" + str(no + 1)
            elif no < 99:
                no_ans = order + "0000" + str(no + 1)
            elif no < 999:
                no_ans = order + "000" + str(no + 1)
            elif no < 9999:
                no_ans = order + "00" + str(no + 1)
            elif no < 99999:
                no_ans = order + "0" + str(no + 1)
            else:
                no_ans = order + str(no + 1)
        df_dlvr.at[i, 'item_no'] = no_ans
    del df_no
except Exception as ex:
    function.error_proc_linux(contents=str(ex), er_code="ER013", end_process="end")
try:
    df_dlvr['sheets_quantity_claim'] = df_dlvr['sheets_quantity_claim'].fillna(0)
    df_dlvr['weight_quantity_claim'] = df_dlvr['weight_quantity_claim'].fillna(0)
    df_dlvr['sheets_quantity_hst'] = df_dlvr['sheets_quantity_hst'].fillna(0)
    df_dlvr['weight_quantity_hst'] = df_dlvr['weight_quantity_hst'].fillna(0)
    df_dlvr['claim_price_hst'] = df_dlvr['claim_price_hst'].fillna(0)
    df_dlvr['claim_price_claim'] = df_dlvr['claim_price_claim'].fillna(0)
    df_dlvr['sheets_quantity_claim'] = df_dlvr['sheets_quantity_claim'].map(lambda x: int(Decimal(str(x)).quantize(Decimal('0'), rounding=ROUND_HALF_UP)))
    df_dlvr['weight_quantity_claim'] = df_dlvr['weight_quantity_claim'].map(lambda x: int(Decimal(str(x)).quantize(Decimal('0'), rounding=ROUND_HALF_UP)))
    df_dlvr['sheets_quantity_hst'] = df_dlvr['sheets_quantity_hst'].map(lambda x: int(Decimal(str(x)).quantize(Decimal('0'), rounding=ROUND_HALF_UP)))
    df_dlvr['weight_quantity_hst'] = df_dlvr['weight_quantity_hst'].map(lambda x: int(Decimal(str(x)).quantize(Decimal('0'), rounding=ROUND_HALF_UP)))
    df_dlvr['claim_price_hst'] = df_dlvr['claim_price_hst'].map(lambda x: int(Decimal(str(x)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)))
    df_dlvr['claim_price_claim'] = df_dlvr['claim_price_claim'].map(lambda x: int(Decimal(str(x)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)))
except Exception as ex:
    function.error_proc_linux(contents=str(ex), er_code="ER003", end_process="end")
try:
    # 明細突合
    dt = datetime.datetime.now()
    for r in df_dlvr.itertuples():
        if float(r.weight_quantity_claim) != 0:
            if float(r.weight_quantity_claim) == float(r.weight_quantity_hst):
                df_dlvr.loc[(df_dlvr['item_no'] == r.item_no), 'claim_check'] = "確認済"
                df_dlvr.loc[(df_dlvr['item_no'] == r.item_no), 'processor'] = "SYSTEM"
                df_dlvr.loc[(df_dlvr['item_no'] == r.item_no), 'processing_date'] = dt
except Exception as ex:
    function.error_proc_linux(contents=str(ex), er_code="ER013", end_process="end")
try:
    # テーブル代入
    df_dlvr = df_dlvr.fillna("")
    df_dlvr['process_year'] = df_dlvr['delivery_date_claim'].astype("str").str.slice(0, 4) + df_dlvr['delivery_date_claim'].astype("str").str.slice(5, 7)
    df = df[(df['site'] == str(site))]
    col_l_int = ['sheets_quantity_claim', 'weight_quantity_claim', 'claim_money', 'sheets_quantity_hst',
                 'weight_quantity_hst']
    col_l_float = ['claim_price_claim', 'claim_price_hst']
    col_l_date = []
    text_tuple_ins = []
    col_l_where = {'order_number': 1}
    text_tuple_up = []
    for r in df_dlvr.itertuples():
        ans = df_hst[(df_hst['order_number'] == str(r.order_number))]
        if not ans.empty:
            continue
        ans = df[(df['order_number'] == str(r.order_number))]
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
            claim_check = None
            for row in ans.itertuples():
                claim_check = row.claim_check
            if claim_check != "確認済":
                val_l_where = [str(r.order_number)]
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
                text_tuple_up.append(tuple(params))
    function.text_sql_bulk_inserts(table_name, col_l, text_tuple_ins)
    function.text_sql_bulk_update(table_name, col_l, text_tuple_up, col_l_where)
except Exception as ex:
    function.error_proc_linux(contents=str(ex), er_code="ER004", end_process="end")
try:
    # 出力データ追加
    df_kics = pd.DataFrame(columns=col_l_kics)
    df_kics['item_no'] = df_dlvr['item_no']
    df_kics['process_year'] = df_dlvr['process_year']
    df_kics['supplier_code'] = df_dlvr['supplier_code']
    df_kics['delivery_number'] = df_dlvr['delivery_number']
    df_kics['material_code'] = df_dlvr['mtrl_code']
    df_kics['parts_no'] = df_dlvr['parts_no']
    df_kics['thickness'] = df_dlvr['thickness']
    df_kics['width'] = df_dlvr['width']
    df_kics['length'] = df_dlvr['length']
    df_kics['receipt_date'] = df_dlvr['delivery_date_claim']
    df_kics['warehousing_number'] = df_dlvr['sheets_quantity_claim']
    df_kics['warehousing_weight'] = df_dlvr['weight_quantity_claim']
    df_kics['new_material_price'] = df_dlvr['claim_price_claim']
    df_kics['construction_no_klx'] = df_dlvr['voucher_number']
    df_kics['registration_date_1'] = datetime.date.today()
    df_info = function.df_read_sql(table_name_info, "", "main")
    mtrl_l = []
    for r in df_kics.itertuples():
        df_info_ans = df_info[(df_info['mtrl_code'] == r.material_code)]
        if not df_info_ans.empty:
            for row in df_info_ans.itertuples():
                df_kics.loc[(df_kics['material_code'] == row.mtrl_code), 'parts_no_colour'] = row.parts_no_colour
                df_kics.loc[(df_kics['material_code'] == row.mtrl_code), 'parts_no_procedure'] = row.parts_no_procedure
                df_kics.loc[(df_kics['material_code'] == row.mtrl_code), 'adjustment_money'] = row.adjustment_money
                df_kics.loc[(df_kics['material_code'] == row.mtrl_code), 'ws'] = row.wc
                df_kics.loc[(df_kics['material_code'] == row.mtrl_code), 'billing_address'] = row.billing_address
                df_kics.loc[(df_kics['material_code'] == row.mtrl_code), 'payment_destination'] = row.payment_destination
                df_kics.loc[(df_kics['material_code'] == row.mtrl_code), 'destination_ms'] = row.destination_ms
                df_kics.loc[(df_kics['material_code'] == row.mtrl_code), 'provision_division'] = row.provision_division
                df_kics.loc[(df_kics['material_code'] == row.mtrl_code), 'shipping_price'] = row.shipping_price
                df_kics.loc[(df_kics['material_code'] == row.mtrl_code), 'mill_symbol'] = row.mill_symbol
                break
    df_kics = df_kics.fillna("")
except Exception as ex:
    function.error_proc_linux(contents=str(ex), er_code="ER013", end_process="end")
try:
    col_l_int = ["warehousing_number"]
    col_l_float = ["warehousing_weight", "adjustment_money", "new_material_price", "shipping_price"]
    col_l_date = ["receipt_date", "registration_date_1"]
    text_tuple_ins = []
    col_l_where = {'material_code': 1, 'parts_no': 2, 'thickness': 3, 'width': 4, 'length': 5, 'receipt_date': 6}
    text_tuple_up = []
    df_kics_old = function.df_read_sql(table_name_kics, "", "main")
    for r in df_kics.itertuples():
        ans = df_hst_kics[(df_hst_kics['material_code'] == str(r.material_code)) & (df_hst_kics['parts_no'] == str(r.parts_no)) &
                          (df_hst_kics['thickness'] == str(r.thickness)) & (df_hst_kics['width'] == str(r.width)) &
                          (df_hst_kics['length'] == str(r.length)) & (df_hst_kics['receipt_date'] == r.receipt_date)]
        if not ans.empty:
            continue
        ans = df_kics_old[(df_kics_old['material_code'] == str(r.material_code)) & (df_kics_old['parts_no'] == str(r.parts_no)) &
                          (df_kics_old['thickness'] == str(r.thickness)) & (df_kics_old['width'] == str(r.width)) &
                          (df_kics_old['length'] == str(r.length)) & (df_kics_old['receipt_date'] == r.receipt_date)]
        if ans.empty:
            ans_l = []
            for col in col_l_kics:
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
            claim_check = None
            item_no = None
            for row in ans.itertuples():
                item_no = row.item_no
            ans = df[(df['item_no'] == str(item_no))]
            for row in ans.itertuples():
                claim_check = row.claim_check
            if claim_check != "確認済":
                val_l_where = [str(r.material_code), str(r.parts_no), str(r.thickness), str(r.width), str(r.length), r.receipt_date]
                ans_l = []
                for col in col_l_kics:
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
    function.text_sql_bulk_inserts(table_name_kics, col_l_kics, text_tuple_ins)
    function.text_sql_bulk_update(table_name_kics, col_l_kics, text_tuple_up, col_l_where)
except Exception as ex:
    function.error_proc_linux(contents=str(ex), er_code="ER004", end_process="end")
# 完了メール送信
plus_text = "プロセス：材料突合明細更新_マツダスチール\n"
plus_text += "処理時刻:" + str(datetime.datetime.now()) + "\n"
ans = function.mail_send_proc_linux(13, 0, 'mail_send_auto_system', None, plus_text)
