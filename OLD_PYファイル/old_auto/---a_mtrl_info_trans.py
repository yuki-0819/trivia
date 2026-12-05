import datetime
import gc
from dateutil.relativedelta import relativedelta


import pandas as pd

import mdl_function_list_linux as function

ans, val_l = function.auto_start_flag("flag_1012")
if ans == "end":
    exit()
# スレーブテーブル
slave_table_d = {'dlvr': 't_external.mtrl_dlvr_ms', 'ship': 't_external.mtrl_ship_ms',
                 'inv': 't_external.mtrl_inv_ms', 'm_mtrl': 't_external.mtrl_master',
                 'item_conf': 't_external.item_composition', 'mtrl_price': 't_external.mtrl_price_master',
                 'm_cd': 't_external.code_master'}
slave_table_d_prs = {'rslt_kaita': 't_external.prs_achievements_k', 'rslt_yano': 't_external.prs_achievements_y',
                     'rslt_asahara': 't_external.prs_achievements_a', 'rslt_houhu': 't_external.prs_achievements_k',
                     'ord_kaita': 't_external.prs_mtrl_order_k', 'ord_yano': 't_external.prs_mtrl_order_y',
                     'ord_asahara': 't_external.prs_mtrl_order_a', 'ord_houhu': 't_external.prs_mtrl_order_h',
                     'dem_kaita': 't_external.prs_mtrl_request_k', 'dem_yano': 't_external.prs_mtrl_request_y',
                     'dem_asahara': 't_external.prs_mtrl_request_a', 'dem_houhu': 't_external.prs_mtrl_request_h',
                     'acpt_kaita': 't_external.prs_mtrl_acquisition_k', 'acpt_yano': 't_external.prs_mtrl_acquisition_y',
                     'acpt_asahara': 't_external.prs_mtrl_acquisition_a', 'acpt_houhu': 't_external.prs_mtrl_acquisition_h',
                     'm_item': 't_external.prs_mtrl_item_master', 'm_wc': 't_external.prs_mtrl_wc_master',
                     'm_item_new': 't_external.prs_mtrl_item_master_new', 'm_wc_new': 't_external.prs_mtrl_wc_master_new'}
# マスターテーブル
master_table_d_str = {'dlvr': 'STRA_PROD.M2MSDLVNOTE', 'ship': 'STRA_PROD.M2MSACTSHIP',
                      'inv': 'STRA_PROD.M2MSINVOICE'}
master_table_d_kics = {'dlvr': 'KICS01_PROD.T_MTRL_DLVR_RSLT', 'ship': 'KICS01_PROD.T_MTRL_USR_SHIP_RSLT',
                       'inv': 'KICS01_PROD.T_MTRL_USR_INVOICE', 'm_mtrl': 'KICS01_PROD.M_MTRL',
                       'item_conf': 'KICS01_PROD.M_ITM_CFG', 'mtrl_price': 'KICS01_PROD.M_MTRL_UNIT',
                       'm_cd': 'KICS01_PROD.M_CD'}
master_table_d_prs = {'rslt_kaita': 'KPK1_PROD.PRESS_RSLT_DTL_TBL', 'rslt_yano': 'KPS1_DVLP.PRESS_RSLT_DTL_TBL',
                      'rslt_asahara': 'KPA1_PROD.PRESS_RSLT_DTL_TBL', 'rslt_houhu': 'KPS1_PROD.PRESS_RSLT_DTL_TBL',
                      'ord_kaita': 'KPK1_PROD.MTRL_ORD_TBL', 'ord_yano': 'KPS1_DVLP.MTRL_ORD_TBL',
                      'ord_asahara': 'KPA1_PROD.MTRL_ORD_TBL', 'ord_houhu': 'KPS1_PROD.MTRL_ORD_TBL',
                      'dem_kaita': 'KPK1_PROD.MTRL_DEM_TBL', 'dem_yano': 'KPS1_DVLP.MTRL_DEM_TBL',
                      'dem_asahara': 'KPA1_PROD.MTRL_DEM_TBL', 'dem_houhu': 'KPS1_PROD.MTRL_DEM_TBL',
                      'acpt_kaita': 'KPK1_PROD.MTRL_ACPT_RSLT_TBL', 'acpt_yano': 'KPS1_DVLP.MTRL_ACPT_RSLT_TBL',
                      'acpt_asahara': 'KPA1_PROD.MTRL_ACPT_RSLT_TBL', 'acpt_houhu': 'KPS1_PROD.MTRL_ACPT_RSLT_TBL',
                      'm_item': 'KP00_PROD.ITM_MST_TBL', 'm_wc': 'KP00_PROD.WK_CNTR_MST_TBL',
                      'm_item_new': 'KPS0_PROD.ITM_MST_TBL', 'm_wc_new': 'KPS0_PROD.WK_CNTR_MST_TBL'}
# マスターテーブル読み取りカラム名
col_dlvr_master_str = 'FSUPPLIER, FDLVNOTENO1, FDLVNOTENO2, FSLSDTE, FMATLCD, 色, 手順, FTHICKNESS, FWIDTH, FLENGTH, FSUBMATLCD, FPARENTPART, 色, 手順, FMATLTYP, FDLVTOCD, FMFGSECTCD, FBILLTOCD, FCSFLG, FMSSHPTOCD, FDLVTOCD, FDIFFFARE, FFACTSITE, FPICKFLG, FPRDWGHT, FPRDUPRICE, FPRDPRICE, FUNITWGHT, FMUMPER, FPRCLCTID, FLINEID, FAPFID, FPROCNO, FOPTION, FCUSTODRNO, FMSMATLCD, FMSPRDCD, FMSPART1, FMSPART2, FM2FILENO, FM2VDRCD, FM2VDRCD, FM2ODRERCD, FM2ODRERCD, FM2RECID, FM2ISSDTE, 発行回数, 処理済みフラグ, FRECNO, FUPDPRG, FUPDPRG, FCHKFLG1, FENTDTE, FENTUSR, FENTUSR, FUPDDTE, FUPDPRG, FUPDUSR'
col_ship_master_str = ''
col_inv_master_str = ''
col_dlvr_master = 'BUYER_CD, DLVRY_NO, DLVRY_SEQ, SALES_YMD, MTRL_CD, COLOR,ORD, MTRL_SIZE_THK, MTRL_SIZE_WID, MTRL_SIZE_LENGTH, SBST_MTRL_CD, PRT_PARTS_NO, PRT_COLOR, PRT_ORD, DLVRY_MTRL_TYP, PRVTO_CST, PRVTO_WC, CLM_CST,PRV_CLS, BUYER_DLVRTO_CD, DLVRTO_CD, MTRL_TRPT_CST, MTRL_FCT_CLS, RPT_CLS, PRD_WGT, PRD_UNIT, PRD_AOM,WGT, CHD_QTY, PROCTO_CLS, LINE_CLS, PAYAB_CLS, PROC_NO, OPT, ORD_NO, BUYER_MTRL_CD, BUYER_PRD_CD, BUYER_PARTS_NO_L1, BUYER_PARTS_NO_L2, SLP_NO, RCV_CST_CD, RCV_CST_NM, ORD_ORG_CST_CD, ORD_ORG_CST_NM, REC_ID, PR_YMD, PR_NUM, PROC_FIN_FLG, ACPT_MTRL_NO, ENTRY_BAT_PROC_ID, UPD_BAT_PROC_ID, EXCLUSIVE_KEY, ENTRY_DT, ENTRY_PRG_ID, ENTRY_USR_ID, UPD_DT, UPD_PRG_ID, UPD_USR_ID'
col_ship_master = 'BUYER_CD, STK_NO, STK_SEQ, SEQ, SHIP_YMD, ORD_NO, RCV_NO, SBST_MTRL_CLS, PRTM_CD, STND, COIL_NO, MIL_STD, RCV_TO_CD, BUYER_DLVRTO_CD, BUYER_DLVRTO_SUB, PROC_LOC_CLS, PROC_CLASS_CLS, BUYER_PARTS_NO, PRT_PARTS_NO, MTRL_SIZE_THK, MTRL_SIZE_WID, MTRL_SIZE_LENGTH, UNIT_WGT, PCK_QTY, SHIP_WGT, ORD_LOT, SHIP_RSLT_WGT, RGL_MTRL_CD, INVOICE_NO, SHIP_NO, SHIP_RNO, MTRL_CD, COLOR, ORD, SLP_NO, RCV_CST_CD, RCV_CST_NM, ORD_ORG_CST_CD, ORD_ORG_CST_NM, REC_ID, PR_YMD, PR_NUM, PROC_FIN_FLG, ENTRY_BAT_PROC_ID, UPD_BAT_PROC_ID, EXCLUSIVE_KEY, ENTRY_DT, ENTRY_PRG_ID, ENTRY_USR_ID, UPD_DT, UPD_PRG_ID, UPD_USR_ID'
col_inv_master = 'PROC_YM, BUYER_CD, DLVRY_NO, DLVRY_SEQ, SALES_YMD, MTRL_CD, COLOR, ORD, MTRL_SIZE_THK, MTRL_SIZE_WID, MTRL_SIZE_LENGTH, BUYER_DLVRTO_CD, RPT_CLS, PRD_WGT, PRD_UNIT, PRD_AOM, BUYER_PARTS_NO, PRT_PARTS_NO, ORD_NO, SLP_NO, RCV_CST_CD, RCV_CST_NM, ORD_ORG_CST_CD, ORD_ORG_CST_NM, REC_ID, PR_YMD, PR_NUM, PROC_FIN_FLG, ENTRY_BAT_PROC_ID, UPD_BAT_PROC_ID, EXCLUSIVE_KEY, ENTRY_DT, ENTRY_PRG_ID, ENTRY_USR_ID, UPD_DT, UPD_PRG_ID, UPD_USR_ID'
col_m_mtrl_master = 'MTRL_CD, COLOR, ORD, APP_STA_YMD, APP_END_YMD, MTRL_UNIT, MTRL_CLS, MCPRV_MTRL_CLS, MTRLPROP, PRTM_CD, SCRAP_TYP, MTRL_STK_OUT_WGT, MTRL_SIZE_THK, MTRL_SIZE_WID, MTRL_SIZE_LENGTH, MTRL_PCKNUM, MS_SIZE, MM_SIZE, MTRL_DEM_USR_CD, MTRL_ORD_USR_CD, MTRL_ORD_LOT_SIZE, MTRL_ORD_LOT_PLN_MDL, MTRL_ORD_LT, SAFE_STK_TM, SAFE_FEE, DISP_SAFE_FEE, MTRL_ACPT_LOC_CD, ORDTO_CD, BUYER_CD, EXCLUSIVE_KEY, ENTRY_DT, ENTRY_PRG_ID, ENTRY_USR_ID, UPD_DT, UPD_PRG_ID, UPD_USR_ID'
col_item_conf_master = 'PRT_PARTS_NO, PRT_COLOR, PRT_ORD, CHD_PARTS_NO, CHD_COLOR, CHD_ORD, VLD_YMD, INVLD_YMD, CHD_QTY, EXCLUSIVE_KEY, ENTRY_DT, ENTRY_PRG_ID, ENTRY_USR_ID, UPD_DT, UPD_PRG_ID, UPD_USR_ID'
col_mtrl_price_master = 'MTRL_CD, COLOR, ORD, APP_STA_YMD, APP_END_YMD, MTRL_QTY_UNIT_STK_IN, MTRL_WGT_UNIT_STK_IN, TRPT_MTRL_WGT_UNIT_STK_IN, MTRL_QTY_UNIT_STK_OUT, MTRL_WGT_UNIT_STK_OUT, TRPT_MTRL_WGT_UNIT_STK_OUT, PRTM_UNIT, ADJ_AOM_CLS, INDV_ADJ_AOM, RMK, FLCT_RSN_L1, FLCT_RSN_L2, FLCT_RSN_L3, FLCT_RSN_L4, FLCT_RSN_L5, EXCLUSIVE_KEY, ENTRY_DT, ENTRY_PRG_ID, ENTRY_USR_ID, UPD_DT, UPD_PRG_ID, UPD_USR_ID'
col_m_cd_master = 'TYP_CD, CD, CHR_L1, CHR_L2, CHR_L3, NUM_L1, NUM_L2, NUM_L3, DISP_ORD, EXCLUSIVE_KEY, ENTRY_DT, ENTRY_PRG_ID, ENTRY_USR_ID, UPD_DT, UPD_PRG_ID, UPD_USR_ID'
col_rslt_master_k_a = 'DT, TIME, COMP_NM, RSLT_SEQ_NO, PARTS_NO, COLOR, ORD, WK_CNTR_CD, WK_DRCT_NO, TRAY_NO, SLIP_NO, DLVR, PARTS_WRH, RSLT_DT, STK_IN_OUT_DT, PRDC_DUTY, PR_DT, STK_IN_OUT_QTY, DRCT_QTY, BK_HAND_QTY, PROC_SCP_QTY, MTRL_SCP_QTY, USE_COIL_NO, REL_TRAY_NO, REL_WK_CNTR_CD, REL_DT, REL_RSLT_SEQ_NO, RSN_CD, AFT_PROC_WK_DRCT_NO, RTN_FLG, AME_FLG, STK_IN_OUT_TYP, RSLT_TYP, EXCLUSIVE_KEY, ENTRY_TIME, ENTRY_PRG, ENTRY_USR, LAST_UPD_TIME, LAST_UPD_PRG, LAST_UPD_USR, SHIP_DLVR, MTRL_CHK, YP_VAL, TS_VAL, EL_VAL, YP_CHK, TS_CHK, EL_CHK'
col_rslt_master_y_h = 'DT, TIME, COMP_NM, RSLT_SEQ_NO, PARTS_NO, COLOR, ORD, WK_CNTR_CD, WK_DRCT_NO, TRAY_NO, SLIP_NO, DLVR, PARTS_WRH, RSLT_DT, STK_IN_OUT_DT, PRDC_DUTY, PR_DT, STK_IN_OUT_QTY, DRCT_QTY, BK_HAND_QTY, PROC_SCP_QTY, MTRL_SCP_QTY, USE_COIL_NO, REL_TRAY_NO, REL_WK_CNTR_CD, REL_DT, REL_RSLT_SEQ_NO, RSN_CD, AFT_PROC_WK_DRCT_NO, SHIP_DLVR, RTN_FLG, AME_FLG, STK_IN_OUT_TYP, RSLT_TYP, WK_SEQ_NO, PRDC_SFT, EXCLUSIVE_KEY, ENTRY_TIME, ENTRY_PRG, ENTRY_USR, LAST_UPD_TIME, LAST_UPD_PRG, LAST_UPD_USR, MTRL_CHK, YP_VAL, TS_VAL, EL_VAL, YP_CHK, TS_CHK, EL_CHK'
col_ord_master = 'ACPT_FACT_CD, ORD_PLN_NO, MAK_RCV_NO, MTRL_CD, ORD, BUYER_CD, ORD_CD, MTRL_ACPT_LOC_CD, DLVR_PLN_DT, ALT_POS_DT, ORD_MONTH, ORD_QTY, ORD_WGT, ASK_STAT, MAK_ASK_DT, MAK_ACPT_DT, UPD_TYP, MAK_CHG_CNT, CHK_STAT, CHK_DT, ALLC_ORD_NO, ACPT_DLVR_PLN_DT, ACPT_ORD_QTY, ACPT_ORD_WGT, MAK_DLVR_STAT, MAK_ORD_RMND_QTY, MAK_ORD_RMND_WGT, MAK_SHIP_QTY, MAK_SHIP_WGT, ENTRY_TYP, EXCLUSIVE_KEY, ENTRY_TIME, ENTRY_PRG, ENTRY_USR, LAST_UPD_TIME, LAST_UPD_PRG, LAST_UPD_USR'
col_dem_master = 'ACPT_FACT_CD, DEM_SEQ_NO, ORD_NO, MAK_RCV_NO, ORD_PLN_NO, MTRL_CD, ORD, BUYER_CD, DEM_SCH_DT, DEM_DEC_DT, DLVR_PLN_DT, DLVR_PLN_DUTY, HNDR_DT, ORD_LT, ORD_LOT_SIZE, DEM_QTY, DEM_WGT, DEC_QTY, DEC_WGT, PLN_REP_TYP, DEC_TYP, ENTRY_TYP, UPD_TYP, FIX_TYP, COMP_TYP, STOP_TYP, EXCLUSIVE_KEY, ENTRY_TIME, ENTRY_PRG, ENTRY_USR, LAST_UPD_TIME, LAST_UPD_PRG, LAST_UPD_USR'
col_acpt_master_k_a = 'ORD_NO, ORD_SEQ_NO, ACPT_FACT_CD, MTRL_CD, ORD, BUYER_CD, ACPT_DT, ACPT_RSLT_QTY, ACPT_RSLT_WGT, RSLT_CHK_FLG, RSLT_USR_ID, EXCLUSIVE_KEY, ENTRY_TIME, ENTRY_PRG, ENTRY_USR, LAST_UPD_TIME, LAST_UPD_PRG, LAST_UPD_USR'
col_acpt_master_y_h = 'ORD_NO, ORD_SEQ_NO, ACPT_FACT_CD, MTRL_CD, ORD, BUYER_CD, ACPT_DT, ACPT_RSLT_QTY, ACPT_RSLT_WGT, EXCLUSIVE_KEY, ENTRY_TIME, ENTRY_PRG, ENTRY_USR, LAST_UPD_TIME, LAST_UPD_PRG, LAST_UPD_USR'
col_m_item_master = 'PARTS_NO, COLOR, ORD, PARTS_NM, DIES_NO, PARTS_WGT, ITM_TYP, MTRL_TYP, SAME_GET_PARTS_NO, SAME_GET_COLOR, SAME_GET_ORD, SAME_GET_QTY, LEFT_RIGHT_TYP, SHIP_DISP, COIL_ORD_SPCF_TYP, RCV_QTY, TRAY_CD, START_POS_LT, PLN_LT, PRESS_LOT, PARTS_CNSM_TACT_FACT, ITM_STORE, QULTY_MTRL, MTRL_BUYER_CD, MTRL_ORD_CD, MTRL_UNIT, MTRL_ORD_LOT_SIZE, MTRL_ORD_LOT_PLN, MTRL_ORD_LT, MTRL_CNSM_TACT_FACT, MTRL_SIZE_THK, MTRL_SIZE_WIDTH, MTRL_SIZE_LENGTH, MTRL_DEM_USR_CD, MTRL_ORD_USR_CD, MTRL_ACPT_LOC_CD, MTRL_STORE, SORT_VALUE, DISP_TYP, PARTS_TYP, CAR_TYP, EXCLUSIVE_KEY, ENTRY_TIME, ENTRY_PRG, ENTRY_USR, LAST_UPD_TIME, LAST_UPD_PRG, LAST_UPD_USR, SHIP_DLVR, SAFE_STK_HOUR, YP_STD_VAL, TS_STD_VAL, EL_STD_VAL, MTRL_CHK'
col_m_item_master_new = 'PARTS_NO, COLOR, ORD, PARTS_NM, DIES_NO, PARTS_WGT, ITM_TYP, MTRL_TYP, SAME_GET_PARTS_NO, SAME_GET_COLOR, SAME_GET_ORD, SAME_GET_QTY, LEFT_RIGHT_TYP, TAG_RVRS_TYP, SHIP_DISP, COIL_ORD_SPCF_TYP, RCV_QTY, TRAY_CD, START_POS_LT, PLN_LT, PRESS_LOT, PARTS_CNSM_TACT_FACT, SHIP_DLVR, OLD_TYP, TODAY_OUT_PROD, MAX_STK_QTY, SAFE_STK_HOUR, QULTY_MTRL, MTRL_BUYER_CD, MTRL_ORD_CD, MTRL_UNIT, MTRL_ORD_LOT_SIZE, MTRL_ORD_LOT_PLN, MTRL_ORD_LT, MTRL_CNSM_TACT_FACT, MTRL_SIZE_THK, MTRL_SIZE_WIDTH, MTRL_SIZE_LENGTH, MTRL_DEM_USR_CD, MTRL_ORD_USR_CD, MTRL_ACPT_LOC_CD, MTRL_HEAD_SCRAP_WGT, MTRL_LAST_SCRAP_WGT, SORT_VALUE, DISP_TYP, PARTS_TYP, CAR_TYP, EXCLUSIVE_KEY, ENTRY_TIME, ENTRY_PRG, ENTRY_USR, LAST_UPD_TIME, LAST_UPD_PRG, LAST_UPD_USR, YP_STD_VAL, TS_STD_VAL, EL_STD_VAL, MTRL_CHK, CNTL_TYP'
col_m_wc_master = 'WK_CNTR_CD, FACT_CD, JRSD_FACT_CD, WK_CNTR_NM, WK_CNTR_TYP, WK_CNTR_SHRT_CD, CALEN_PAT_CD, HR_PER_SHOT_QTY, OPR_RATE, PARTS_CNSM_TACT_FACT, STF_CNT, START_CHK_MIN, MTRL_ORD_TYP, MTRL_ORD_RNG_TYP, EXCLUSIVE_KEY, ENTRY_TIME, ENTRY_PRG, ENTRY_USR, LAST_UPD_TIME, LAST_UPD_PRG, LAST_UPD_USR'
col_m_wc_master_new = 'WK_CNTR_CD, FACT_CD, JRSD_FACT_CD, WK_CNTR_NM, WK_CNTR_TYP, WK_CNTR_SHRT_CD, CALEN_PAT_CD, HR_PER_SHOT_QTY, OPR_RATE, PARTS_CNSM_TACT_FACT, STF_CNT, START_CHK_MIN, MTRL_ORD_TYP, MTRL_ORD_RNG_TYP, SAFE_STK_HOUR, EXCLUSIVE_KEY, ENTRY_TIME, ENTRY_PRG, ENTRY_USR, LAST_UPD_TIME, LAST_UPD_PRG, LAST_UPD_USR'
col_name_d_str = {'dlvr': col_dlvr_master_str, 'ship': col_ship_master_str, 'inv': col_inv_master_str}
col_name_d_kics = {'dlvr': col_dlvr_master, 'ship': col_ship_master, 'inv': col_inv_master,
                   'm_mtrl': col_m_mtrl_master, 'item_conf': col_item_conf_master,
                   'mtrl_price': col_mtrl_price_master, 'm_cd': col_m_cd_master}
col_name_d_prs = {'rslt_kaita': col_rslt_master_k_a, 'rslt_yano': col_rslt_master_y_h,
                  'rslt_asahara': col_rslt_master_k_a, 'rslt_houhu': col_rslt_master_y_h,
                  'ord_kaita': col_ord_master, 'ord_yano': col_ord_master, 'ord_asahara': col_ord_master,
                  'ord_houhu': col_ord_master, 'dem_kaita': col_dem_master, 'dem_yano': col_dem_master,
                  'dem_asahara': col_dem_master, 'dem_houhu': col_dem_master, 'acpt_kaita': col_acpt_master_k_a,
                  'acpt_yano': col_acpt_master_y_h, 'acpt_asahara': col_acpt_master_k_a,
                  'acpt_houhu': col_acpt_master_y_h, 'm_item': col_m_item_master, 'm_wc': col_m_wc_master,
                  'm_item_new': col_m_item_master_new, 'm_wc_new': col_m_wc_master_new}
# マスターテーブル変更カラム名
col_l_dlvr_master = ["buyer_cd", "dlvry_no", "dlvry_seq", "sales_ymd", "mtrl_cd", "color", "ord", "mtrl_size_thk",
                     "mtrl_size_wid", "mtrl_size_length", "sbst_mtrl_cd", "prt_parts_no", "prt_color", "prt_ord",
                     "dlvry_mtrl_typ", "prvto_cst", "prvto_wc", "clm_cst", "prv_cls", "buyer_dlvrto_cd",
                     "dlvrto_cd", "mtrl_trpt_cst", "mtrl_fct_cls", "rpt_cls", "prd_wgt", "prd_unit", "prd_aom",
                     "wgt", "chd_qty", "procto_cls", "line_cls", "payab_cls", "proc_no", "opt", "ord_no",
                     "buyer_mtrl_cd", "buyer_prd_cd", "buyer_parts_no_l1", "buyer_parts_no_l2", "slp_no",
                     "rcv_cst_cd", "rcv_cst_nm", "ord_org_cst_cd", "ord_org_cst_nm", "rec_id", "pr_ymd", "pr_num",
                     "proc_fin_flg", "acpt_mtrl_no", "entry_bat_proc_id", "upd_bat_proc_id", "exclusive_key",
                     "entry_dt", "entry_prg_id", "entry_usr_id", "upd_dt", "upd_prg_id", "upd_usr_id"]
col_l_ship_master = ["buyer_cd", "stk_no", "stk_seq", "seq", "ship_ymd", "ord_no", "rcv_no",
                     "sbst_mtrl_cls", "prtm_cd", "stnd", "coil_no", "mil_std", "rcv_to_cd", "buyer_dlvrto_cd",
                     "buyer_dlvrto_sub", "proc_loc_cls", "proc_class_cls", "buyer_parts_no", "prt_parts_no",
                     "mtrl_size_thk", "mtrl_size_wid", "mtrl_size_length", "unit_wgt", "pck_qty", "ship_wgt",
                     "ord_lot", "ship_rslt_wgt", "rgl_mtrl_cd", "invoice_no", "ship_no", "ship_rno", "mtrl_cd",
                     "color", "ord", "slp_no", "rcv_cst_cd", "rcv_cst_nm", "ord_org_cst_cd", "ord_org_cst_nm",
                     "rec_id", "pr_ymd", "pr_num", "proc_fin_flg", "entry_bat_proc_id", "upd_bat_proc_id",
                     "exclusive_key", "entry_dt", "entry_prg_id", "entry_usr_id", "upd_dt", "upd_prg_id",
                     "upd_usr_id"]
col_l_inv_master = ["proc_ym", "buyer_cd", "dlvry_no", "dlvry_seq", "sales_ymd", "mtrl_cd", "color", "ord",
                    "mtrl_size_thk", "mtrl_size_wid", "mtrl_size_length", "buyer_dlvrto_cd", "rpt_cls", "prd_wgt",
                    "prd_unit", "prd_aom", "buyer_parts_no", "prt_parts_no", "ord_no", "slp_no", "rcv_cst_cd",
                    "rcv_cst_nm", "ord_org_cst_cd", "ord_org_cst_nm", "rec_id", "pr_ymd", "pr_num", "proc_fin_flg",
                    "entry_bat_proc_id", "upd_bat_proc_id", "exclusive_key", "entry_dt", "entry_prg_id",
                    "entry_usr_id", "upd_dt", "upd_prg_id", "upd_usr_id"]
col_l_m_mtrl_master = ["mtrl_cd", "color", "ord", "app_sta_ymd", "app_end_ymd", "mtrl_unit", "mtrl_cls",
                       "mcprv_mtrl_cls", "mtrlprop", "prtm_cd", "scrap_typ", "mtrl_stk_out_wgt", "mtrl_size_thk",
                       "mtrl_size_wid", "mtrl_size_length", "mtrl_pcknum", "ms_size", "mm_size", "mtrl_dem_usr_cd",
                       "mtrl_ord_usr_cd", "mtrl_ord_lot_size", "mtrl_ord_lot_pln_mdl", "mtrl_ord_lt", "safe_stk_tm",
                       "safe_fee", "disp_safe_fee", "mtrl_acpt_loc_cd", "ordto_cd", "buyer_cd", "exclusive_key",
                       "entry_dt", "entry_prg_id", "entry_usr_id", "upd_dt", "upd_prg_id", "upd_usr_id"]
col_l_item_conf_master = ["prt_parts_no", "prt_color", "prt_ord", "chd_parts_no", "chd_color", "chd_ord",
                          "vld_ymd", "invld_ymd", "chd_qty", "exclusive_key", "entry_dt", "entry_prg_id",
                          "entry_usr_id", "upd_dt", "upd_prg_id", "upd_usr_id"]
col_l_mtrl_price_master = ["mtrl_cd", "color", "ord", "app_sta_ymd", "app_end_ymd", "mtrl_qty_unit_stk_in",
                           "mtrl_wgt_unit_stk_in", "trpt_mtrl_wgt_unit_stk_in", "mtrl_qty_unit_stk_out",
                           "mtrl_wgt_unit_stk_out", "trpt_mtrl_wgt_unit_stk_out", "prtm_unit", "adj_aom_cls",
                           "indv_adj_aom", "rmk", "flct_rsn_l1", "flct_rsn_l2", "flct_rsn_l3", "flct_rsn_l4",
                           "flct_rsn_l5", "exclusive_key", "entry_dt", "entry_prg_id", "entry_usr_id", "upd_dt",
                           "upd_prg_id", "upd_usr_id"]
col_l_m_cd_master = ["typ_cd", "cd", "chr_l1", "chr_l2", "chr_l3", "num_l1", "num_l2", "num_l3", "disp_ord",
                     "exclusive_key", "entry_dt", "entry_prg_id", "entry_usr_id", "upd_dt", "upd_prg_id",
                     "upd_usr_id"]
col_l_rslt_master_k_a = ["dt", "time", "comp_nm", "rslt_seq_no", "parts_no", "color", "ord", "wk_cntr_cd",
                         "wk_drct_no", "tray_no", "slip_no", "dlvr", "parts_wrh", "rslt_dt", "stk_in_out_dt",
                         "prdc_duty", "pr_dt", "stk_in_out_qty", "drct_qty", "bk_hand_qty", "proc_scp_qty",
                         "mtrl_scp_qty", "use_coil_no", "rel_tray_no", "rel_wk_cntr_cd", "rel_dt",
                         "rel_rslt_seq_no", "rsn_cd", "aft_proc_wk_drct_no", "rtn_flg", "ame_flg",
                         "stk_in_out_typ", "rslt_typ", "exclusive_key", "entry_time", "entry_prg", "entry_usr",
                         "last_upd_time", "last_upd_prg", "last_upd_usr", "ship_dlvr", "mtrl_chk", "yp_val",
                         "ts_val", "el_val", "yp_chk", "ts_chk", "el_chk"]
col_l_rslt_master_y_h = ["dt", "time", "comp_nm", "rslt_seq_no", "parts_no", "color", "ord", "wk_cntr_cd",
                         "wk_drct_no", "tray_no", "slip_no", "dlvr", "parts_wrh", "rslt_dt", "stk_in_out_dt",
                         "prdc_duty", "pr_dt", "stk_in_out_qty", "drct_qty", "bk_hand_qty", "proc_scp_qty",
                         "mtrl_scp_qty", "use_coil_no", "rel_tray_no", "rel_wk_cntr_cd", "rel_dt",
                         "rel_rslt_seq_no", "rsn_cd", "aft_proc_wk_drct_no", "ship_dlvr", "rtn_flg", "ame_flg",
                         "stk_in_out_typ", "rslt_typ", "wk_seq_no", "prdc_sft", "exclusive_key", "entry_time",
                         "entry_prg", "entry_usr", "last_upd_time", "last_upd_prg", "last_upd_usr", "mtrl_chk",
                         "yp_val", "ts_val", "el_val", "yp_chk", "ts_chk", "el_chk"]
col_l_ord_master = ["acpt_fact_cd", "ord_pln_no", "mak_rcv_no", "mtrl_cd", "ord", "buyer_cd", "ord_cd",
                    "mtrl_acpt_loc_cd", "dlvr_pln_dt", "alt_pos_dt", "ord_month", "ord_qty", "ord_wgt",
                    "ask_stat", "mak_ask_dt", "mak_acpt_dt", "upd_typ", "mak_chg_cnt", "chk_stat", "chk_dt",
                    "allc_ord_no", "acpt_dlvr_pln_dt", "acpt_ord_qty", "acpt_ord_wgt", "mak_dlvr_stat",
                    "mak_ord_rmnd_qty", "mak_ord_rmnd_wgt", "mak_ship_qty", "mak_ship_wgt", "entry_typ",
                    "exclusive_key", "entry_time", "entry_prg", "entry_usr", "last_upd_time", "last_upd_prg",
                    "last_upd_usr"]
col_l_dem_master = ["acpt_fact_cd", "dem_seq_no", "ord_no", "mak_rcv_no", "ord_pln_no", "mtrl_cd", "ord",
                    "buyer_cd", "dem_sch_dt", "dem_dec_dt", "dlvr_pln_dt", "dlvr_pln_duty", "hndr_dt", "ord_lt",
                    "ord_lot_size", "dem_qty", "dem_wgt", "dec_qty", "dec_wgt", "pln_rep_typ", "dec_typ",
                    "entry_typ", "upd_typ", "fix_typ", "comp_typ", "stop_typ", "exclusive_key", "entry_time",
                    "entry_prg", "entry_usr", "last_upd_time", "last_upd_prg", "last_upd_usr"]
col_l_acpt_master_k_a = ["ord_no", "ord_seq_no", "acpt_fact_cd", "mtrl_cd", "ord", "buyer_cd", "acpt_dt",
                         "acpt_rslt_qty", "acpt_rslt_wgt", "rslt_chk_flg", "rslt_usr_id", "exclusive_key",
                         "entry_time", "entry_prg", "entry_usr", "last_upd_time", "last_upd_prg", "last_upd_usr"]
col_l_acpt_master_y_h = ["ord_no", "ord_seq_no", "acpt_fact_cd", "mtrl_cd", "ord", "buyer_cd", "acpt_dt",
                         "acpt_rslt_qty", "acpt_rslt_wgt", "exclusive_key", "entry_time", "entry_prg",
                         "entry_usr", "last_upd_time", "last_upd_prg", "last_upd_usr"]
col_l_m_item_master = ["parts_no", "color", "ord", "parts_nm", "dies_no", "parts_wgt", "itm_typ", "mtrl_typ",
                       "same_get_parts_no", "same_get_color", "same_get_ord", "same_get_qty", "left_right_typ",
                       "ship_disp", "coil_ord_spcf_typ", "rcv_qty", "tray_cd", "start_pos_lt", "pln_lt",
                       "press_lot", "parts_cnsm_tact_fact", "itm_store", "qulty_mtrl", "mtrl_buyer_cd",
                       "mtrl_ord_cd", "mtrl_unit", "mtrl_ord_lot_size", "mtrl_ord_lot_pln", "mtrl_ord_lt",
                       "mtrl_cnsm_tact_fact", "mtrl_size_thk", "mtrl_size_width", "mtrl_size_length",
                       "mtrl_dem_usr_cd", "mtrl_ord_usr_cd", "mtrl_acpt_loc_cd", "mtrl_store", "sort_value",
                       "disp_typ", "parts_typ", "car_typ", "exclusive_key", "entry_time", "entry_prg",
                       "entry_usr", "last_upd_time", "last_upd_prg", "last_upd_usr", "ship_dlvr", "safe_stk_hour",
                       "yp_std_val", "ts_std_val", "el_std_val", "mtrl_chk"]
col_l_m_item_master_new = ["parts_no", "color", "ord", "parts_nm", "dies_no", "parts_wgt", "itm_typ", "mtrl_typ",
                           "same_get_parts_no", "same_get_color", "same_get_ord", "same_get_qty", "left_right_typ",
                           "tag_rvrs_typ", "ship_disp", "coil_ord_spcf_typ", "rcv_qty", "tray_cd", "start_pos_lt",
                           "pln_lt", "press_lot", "parts_cnsm_tact_fact", "ship_dlvr", "old_typ", "today_out_prod",
                           "max_stk_qty", "safe_stk_hour", "qulty_mtrl", "mtrl_buyer_cd", "mtrl_ord_cd",
                           "mtrl_unit", "mtrl_ord_lot_size", "mtrl_ord_lot_pln", "mtrl_ord_lt",
                           "mtrl_cnsm_tact_fact", "mtrl_size_thk", "mtrl_size_width", "mtrl_size_length",
                           "mtrl_dem_usr_cd", "mtrl_ord_usr_cd", "mtrl_acpt_loc_cd", "mtrl_head_scrap_wgt",
                           "mtrl_last_scrap_wgt", "sort_value", "disp_typ", "parts_typ", "car_typ",
                           "exclusive_key", "entry_time", "entry_prg", "entry_usr", "last_upd_time",
                           "last_upd_prg", "last_upd_usr", "yp_std_val", "ts_std_val", "el_std_val", "mtrl_chk",
                           "cntl_typ"]
col_l_m_wc_master = ["wk_cntr_cd", "fact_cd", "jrsd_fact_cd", "wk_cntr_nm", "wk_cntr_typ", "wk_cntr_shrt_cd",
                     "calen_pat_cd", "hr_per_shot_qty", "opr_rate", "parts_cnsm_tact_fact", "stf_cnt",
                     "start_chk_min", "mtrl_ord_typ", "mtrl_ord_rng_typ", "exclusive_key", "entry_time",
                     "entry_prg", "entry_usr", "last_upd_time", "last_upd_prg", "last_upd_usr"]
col_l_m_wc_master_new = ["wk_cntr_cd", "fact_cd", "jrsd_fact_cd", "wk_cntr_nm", "wk_cntr_typ", "wk_cntr_shrt_cd",
                         "calen_pat_cd", "hr_per_shot_qty", "opr_rate", "parts_cnsm_tact_fact", "stf_cnt",
                         "start_chk_min", "mtrl_ord_typ", "mtrl_ord_rng_typ", "safe_stk_hour", "exclusive_key",
                         "entry_time", "entry_prg", "entry_usr", "last_upd_time", "last_upd_prg", "last_upd_usr"]
col_list_d = {'dlvr': col_l_dlvr_master, 'ship': col_l_ship_master, 'inv': col_l_inv_master,
              'm_mtrl': col_l_m_mtrl_master, 'item_conf': col_l_item_conf_master,
              'mtrl_price': col_l_mtrl_price_master, 'm_cd': col_l_m_cd_master}
col_list_d_prs = {'rslt_kaita': col_l_rslt_master_k_a, 'rslt_yano': col_l_rslt_master_y_h,
                  'rslt_asahara': col_l_rslt_master_k_a, 'rslt_houhu': col_l_rslt_master_y_h,
                  'ord_kaita': col_l_ord_master, 'ord_yano': col_l_ord_master, 'ord_asahara': col_l_ord_master,
                  'ord_houhu': col_l_ord_master, 'dem_kaita': col_l_dem_master, 'dem_yano': col_l_dem_master,
                  'dem_asahara': col_l_dem_master, 'dem_houhu': col_l_dem_master,
                  'acpt_kaita': col_l_acpt_master_k_a, 'acpt_yano': col_l_acpt_master_y_h,
                  'acpt_asahara': col_l_acpt_master_k_a, 'acpt_houhu': col_l_acpt_master_y_h,
                  'm_item': col_l_m_item_master, 'm_wc': col_l_m_wc_master, 'm_item_new': col_l_m_item_master_new,
                  'm_wc_new': col_l_m_wc_master_new}
try:
    col_l_int = []
    col_l_float = []
    col_l_date = []
    if val_l[0] == "kics":
        # KICSテーブル更新
        dict_l = ["dlvr", "ship", "inv", "m_mtrl", "item_conf", "mtrl_price", "m_cd"]
        for d in dict_l:
            df = function.df_read_sql(master_table_d_kics[d], col_name_d_kics[d], 'kics')
            df.columns = col_list_d[d]
            df = df.fillna("")
            text_tuple_ins = []
            for r in df.itertuples():
                ans_l = []
                for col in col_list_d[d]:
                    value = getattr(r, col)
                    if col in col_l_int and value != "":
                        ans_l.append(int(float(value)))
                    elif col in col_l_float and value != "":
                        ans_l.append(float(value))
                    elif col in col_l_date and value != "":
                        if pd.isna(value):  # NaT や NaN を None に変換
                            ans_l.append(None)
                        else:
                            ans_l.append(value)
                    else:
                        check_val = value
                        if str(check_val) == "NaT":
                            value = None
                        ans_l.append(value if value != "" else None)
                text_tuple_ins.append(tuple(ans_l))
            function.tb_sql_delete(slave_table_d[d], None, None)
            function.text_sql_bulk_inserts(slave_table_d[d], col_list_d[d], text_tuple_ins)
            del text_tuple_ins
            del df
        gc.collect()
    elif val_l[0] == "str":
        # ストラミックテーブル更新
        dict_l = [""]
        for d in dict_l:
            df = function.df_read_sql(master_table_d_str[d], col_name_d_str[d], 'str')
            df.columns = col_list_d[d]
            df = df.fillna("")
            text_tuple_ins = []
            for r in df.itertuples():
                ans_l = []
                for col in col_list_d[d]:
                    value = getattr(r, col)
                    if col in col_l_int and value != "":
                        ans_l.append(int(float(value)))
                    elif col in col_l_float and value != "":
                        ans_l.append(float(value))
                    elif col in col_l_date and value != "":
                        if pd.isna(value):  # NaT や NaN を None に変換
                            ans_l.append(None)
                        else:
                            ans_l.append(value)
                    else:
                        check_val = value
                        if str(check_val) == "NaT":
                            value = None
                        ans_l.append(value if value != "" else None)
                text_tuple_ins.append(tuple(ans_l))
            function.tb_sql_delete(slave_table_d[d], None, None)
            function.text_sql_bulk_inserts(slave_table_d[d], col_list_d[d], text_tuple_ins)
            del text_tuple_ins
            del df
        gc.collect()
except Exception as ex:
    function.error_proc_linux(ex, "ER004")
    exit()
# プレスシステムテーブル更新
dict_l = ["m_item", "m_wc", "m_item_new", "m_wc_new", "dem_kaita", "dem_yano", "dem_asahara", "dem_houhu",
          "ord_kaita", "ord_yano", "ord_asahara", "ord_houhu", "acpt_kaita", "acpt_yano", "acpt_asahara",
          "acpt_houhu", "rslt_kaita", "rslt_yano", "rslt_asahara", "rslt_houhu"]
search_l = ['rslt_kaita', 'rslt_yano', 'rslt_asahara', 'rslt_houhu']
db_d = {'rslt_kaita': "prs_k", 'rslt_yano': "prs_y", 'rslt_asahara': "prs_a", 'rslt_houhu': "prs_h",
        'ord_kaita': "prs_k", 'ord_yano': "prs_y", 'ord_asahara': "prs_a", 'ord_houhu': "prs_h",
        'dem_kaita': "prs_k", 'dem_yano': "prs_y", 'dem_asahara': "prs_a", 'dem_houhu': "prs_h",
        'acpt_kaita': "prs_k", 'acpt_yano': "prs_y", 'acpt_asahara': "prs_a", 'acpt_houhu': "prs_h",
        'm_item': "prs_k", 'm_wc': "prs_k", 'm_item_new': "prs_h", 'm_wc_new': "prs_h"}
dt = datetime.datetime.now()
now_day = f"{dt.year}{dt.month:02d}"
previous = dt - relativedelta(months=1)
previous_day = f"{previous.year}{previous.month:02d}"
try:
    for d in dict_l:
        df = function.df_read_sql(master_table_d_prs[d], col_name_d_prs[d], db_d[d])
        df.columns = col_list_d_prs[d]
        df = df.fillna("")
        if d in search_l:
            df['search_day'] = df['dt'].str.slice(0, 6)
            ans_1 = df[(df['search_day'] == now_day)]
            ans_2 = df[(df['search_day'] == previous_day)]
            df = pd.concat([ans_1, ans_2], ignore_index=True)
            df = df.drop(columns=['search_day'], axis=1)
            del ans_1
            del ans_2


        else:
            text_tuple_ins = []
            for r in df.itertuples():
                ans_l = []
                for col in col_list_d_prs[d]:
                    value = getattr(r, col)
                    if col in col_l_int and value != "":
                        ans_l.append(int(float(value)))
                    elif col in col_l_float and value != "":
                        ans_l.append(float(value))
                    elif col in col_l_date and value != "":
                        if pd.isna(value):  # NaT や NaN を None に変換
                            ans_l.append(None)
                        else:
                            ans_l.append(value)
                    else:
                        check_val = value
                        if str(check_val) == "NaT":
                            value = None
                        ans_l.append(value if value != "" else None)
                text_tuple_ins.append(tuple(ans_l))
            function.tb_sql_delete(slave_table_d_prs[d], None, None)
            function.text_sql_bulk_inserts(slave_table_d_prs[d], col_list_d_prs[d], text_tuple_ins)
            del text_tuple_ins
        del df
    gc.collect()
except Exception as ex:
    function.error_proc_linux(ex, "ER004")
    exit()
# 完了メール送信
plus_text = "プロセス：材料情報転送\n"
plus_text += "処理時刻:" + str(datetime.datetime.now()) + "\n"
ans = function.mail_send_proc_linux(13, 0, 'mail_send_auto_system', None, plus_text)
