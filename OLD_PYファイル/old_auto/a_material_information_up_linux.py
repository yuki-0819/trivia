import datetime
import gc
from decimal import Decimal, ROUND_HALF_UP

import mdl_function_list_linux as function

ans, val_l = function.auto_start_flag("flag_1005")
table_name = 'm_basic_unit.material_information'
table_name_two_code = 'm_code.try_outsourcing_code'
table_name_m_mtrl = 'KICS01_PROD.M_MTRL'
table_name_item_conf = 'KICS01_PROD.M_ITM_CFG'
table_name_m_price = 'KICS01_PROD.M_MTRL_UNIT'
table_name_m_cd = 'KICS01_PROD.M_CD'
table_name_m_item = 'KP00_PROD.ITM_MST_TBL'
table_name_m_wc = 'KP00_PROD.WK_CNTR_MST_TBL'
col_l_two_code = 'try_delivery_destination_code, suppliers_name'
col_l_m_mtrl = 'MTRL_CD, MTRLPROP, MTRL_SIZE_THK, MTRL_SIZE_WID, MTRL_SIZE_LENGTH, MTRL_CLS, MTRL_STK_OUT_WGT, MTRL_ACPT_LOC_CD, MTRL_ORD_LOT_SIZE, MTRL_ORD_LT, MTRL_UNIT, MS_SIZE, MM_SIZE'
col_l_conf = 'CHD_PARTS_NO, PRT_PARTS_NO'
col_l_price = 'MTRL_CD, APP_END_YMD, TRPT_MTRL_WGT_UNIT_STK_IN'
col_l_cd = 'TYP_CD, CD, CHR_L1'
col_l_item = 'PARTS_NO, MTRL_BUYER_CD'
col_l_wc = 'WK_CNTR_CD, WK_CNTR_NM'
try:
    df_two_code = function.df_read_sql(table_name_two_code, col_l_two_code, 'main')
    df_m_mtrl = function.df_read_sql(table_name_m_mtrl, col_l_m_mtrl, 'kics')
    df_conf = function.df_read_sql(table_name_item_conf, col_l_conf, 'kics')
    df_price = function.df_read_sql(table_name_m_price, col_l_price, 'kics')
    df_cd = function.df_read_sql(table_name_m_cd, col_l_cd, 'kics')
    df_item = function.df_read_sql(table_name_m_item, col_l_item, 'prs_k')
    df_wc = function.df_read_sql(table_name_m_wc, col_l_wc, 'prs_k')
except Exception as ex:
    function.error_proc_linux(contents=str(ex), er_code="ER002", end_process="end")
try:
    function.tb_sql_delete(table_name, None, None)
except Exception as ex:
    function.error_proc_linux(contents=str(ex), er_code="ER004", end_process="end")
try:
    col_l = ["material_code", "parts_no", "standard", "thickness", "width", "length", "material_classification",
             "payout_weight", "delivery_destination", "mill", "steel_maker", "trading_company", "trading_company_name",
             "order_lot", "order_lt", "unit", "new_material_price", "ms_size", "mm_size"]
    col_l_two_code = ['try_delivery_destination_code', 'suppliers_name']
    col_l_m_mtrl = ['material_code', 'standard', 'thickness', 'width', 'length', 'material_classification',
                    'payout_weight', 'delivery_destination', 'order_lot', 'order_lt', 'unit', 'ms_size', 'mm_size']
    col_l_conf = ['material_code', 'parts_no']
    col_l_price = ['mtrl_code', 'end', 'price']
    col_l_cd = ['type_code', 'unit', 'mtrl_type']
    col_l_item = ['mtrl_code', 'buyer_code']
    col_l_wc = ['wc_code', 'wc_name']
    df_two_code.columns = col_l_two_code
    df_m_mtrl.columns = col_l_m_mtrl
    df_conf.columns = col_l_conf
    df_price.columns = col_l_price
    df_cd.columns = col_l_cd
    df_item.columns = col_l_item
    df_wc.columns = col_l_wc
    df = function.df_read_sql(table_name, '', 'main')
    df['material_code'] = df_m_mtrl['material_code'].str.strip()
    df['standard'] = df_m_mtrl['standard'].str.strip()
    df['thickness'] = df_m_mtrl['thickness'].astype("str")
    df['width'] = df_m_mtrl['width'].astype("str")
    df['length'] = df_m_mtrl['length'].astype("str")
    df['material_classification'] = df_m_mtrl['material_classification'].str.strip()
    df['payout_weight'] = df_m_mtrl['payout_weight'].map(lambda x: float(Decimal(str(x)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)))
    df['delivery_destination'] = df_m_mtrl['delivery_destination'].str.strip()
    df['order_lot'] = df_m_mtrl['order_lot'].astype("str")
    df['order_lt'] = df_m_mtrl['order_lt'].astype("str")
    df['unit'] = df_m_mtrl['unit'].str.strip()
    df['ms_size'] = df_m_mtrl['ms_size'].str.strip()
    df['mm_size'] = df_m_mtrl['mm_size'].str.strip()
    del df_m_mtrl
    df_conf['material_code'] = df_conf['material_code'].str.strip()
    df_conf['parts_no'] = df_conf['parts_no'].str.strip()
    for r in df_conf.itertuples():
        df.loc[(df['material_code'] == r.material_code), 'parts_no'] = r.parts_no
    del df_conf
    df_price['mtrl_code'] = df_price['mtrl_code'].str.strip()
    df_price = df_price[(df_price['end'] == "29991231")]
    for r in df_price.itertuples():
        ans = float(Decimal(str(r.price)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))
        df.loc[(df['material_code'] == r.mtrl_code), 'new_material_price'] = ans
    del df_price
    gc.collect()
    df_item['mtrl_code'] = df_item['mtrl_code'].str.strip()
    df_item['buyer_code'] = df_item['buyer_code'].str.strip()
    for r in df_item.itertuples():
        df.loc[(df['material_code'] == r.mtrl_code), 'trading_company'] = r.buyer_code
    del df_item
    df_wc['wc_code'] = df_wc['wc_code'].str.strip()
    df_wc['wc_name'] = df_wc['wc_name'].str.strip()
    for r in df_wc.itertuples():
        df.loc[(df['trading_company'] == r.wc_code), 'trading_company_name'] = r.wc_name
    del df_wc
    for r in df_two_code.itertuples():
        df.loc[(df['delivery_destination'] == r.try_delivery_destination_code), 'delivery_destination'] = r.suppliers_name
    del df_two_code
    df_cd['type_code'] = df_cd['type_code'].str.strip()
    df_cd['unit'] = df_cd['unit'].str.strip()
    df_cd['mtrl_type'] = df_cd['mtrl_type'].str.strip()
    df_ans = df_cd[(df_cd['type_code'] == "GN010")]
    for r in df_ans.itertuples():
        df.loc[(df['unit'] == r.unit), 'unit'] = r.mtrl_type
    df_ans = df_cd[(df_cd['type_code'] == "GN011")]
    for r in df_ans.itertuples():
        df.loc[(df['material_classification'] == r.unit), 'material_classification'] = r.mtrl_type
    del df_cd
    del df_ans
    gc.collect()
except Exception as ex:
    function.error_proc_linux(contents=str(ex), er_code="ER009", end_process="end")
try:
    df = df.fillna("")
    col_l_int = []
    col_l_float = ["payout_weight", "new_material_price"]
    col_l_date = []
    function.df_sql_insert(df, table_name, col_l, col_l_int, col_l_float, col_l_date)
except Exception as ex:
    function.error_proc_linux(contents=str(ex), er_code="ER004", end_process="end")
#############################################################################################################
# メール送信
plus_text = "プロセス：材料原単位リスト更新\n"
plus_text += "処理時刻:" + str(datetime.datetime.now())
ans = function.mail_send_proc_linux(13, 0, 'mail_send_automation', None, plus_text)
