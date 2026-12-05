import datetime
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
from decimal import Decimal, ROUND_HALF_UP, ROUND_HALF_EVEN
import getpass
import calendar


import psycopg2
from sqlalchemy import create_engine, text
import pandas as pd


from program import p_function_list as function


def open(window, title):
    # 登録処理
    def btn1_click():
        try:
            mes.delete(0, tk.END)
            mes.insert(0, "登録処理中です")
            year = tb_l_1[0].get()
            site = tb_l_1[1].get()
            if site == "伊藤忠丸紅鉄鋼" or site == "ユニプレス_カヤ" or site == "ユニプレス_井口" or site == "ユニプレス_サンテック":
                pass
            elif site == "住商メタルワン鋼管" or site == "メタルワン西日本" or site == "マツダ" or site == "サンキン":
                pass
            elif site == "その他" or site == "マツダスチール":
                pass
            elif site == "ALL":
                pass
            else:
                mes.delete(0, tk.END)
                mes.insert(0, "メーカーが選択されていない、若しくは処理できないメーカーです")
                function.txt_box_val_del(mes, 2000)
                return
            site_d = {"伊藤忠丸紅鉄鋼": "1202", "ユニプレス_カヤ": "7525_1090", "ユニプレス_井口": "7525_5080",
                      "ユニプレス_サンテック": "7525_2737", "住商メタルワン鋼管": "3309", "メタルワン西日本": "3679",
                      "マツダ": "1000", "サンキン": "5714", "その他": "other", "ALL": "", "マツダスチール": "1240"}
            df = function.df_read_sql_con(table_name, "", "main")
            if df is None:
                mes.delete(0, tk.END)
                mes.insert(0, "処理を行うデータがありません")
                function.txt_box_val_del(mes, 2000)
                return
            df_ans = df[(df['claim_check'] == "未確認")]
            if not df_ans.empty:
                mes.delete(0, tk.END)
                mes.insert(0, "未確認の項目があります。　　全項目、確認済にしてください")
                function.txt_box_val_del(mes, 2000)
                return
            ans = messagebox.askyesno("確認", "登録処理を行いますか？")
            if ans is False:
                mes.delete(0, tk.END)
                mes.insert(0, "登録処理をキャンセルしました")
                function.txt_box_val_del(mes, 2000)
                return
            ans = False
            df_hst = function.df_read_sql_con(table_name_hst, "", "main")
            if df_hst is not None:
                for r in df.itertuples():
                    if site == "1:ALL":
                        df_hst_ans = df_hst[(df_hst['process_year'] == year) & (df_hst['site'] == str(r.site))]
                    else:
                        df_hst_ans = df_hst[(df_hst['process_year'] == year) & (df_hst['site'] == site)]
                    if not df_hst_ans.empty:
                        txt = "すでに処理されている年月とサイトがありますが、再度処理を行いますか？\n"
                        txt += "（再度実行すると処理済みのデータは削除されます）"
                        if site == "ALL":
                            txt += "\n処理済み内容：" + str(r.process_year) + "_" + str(r.site)
                        ans = messagebox.askyesno("確認", txt)
                        if ans is False:
                            mes.delete(0, tk.END)
                            mes.insert(0, "登録処理をキャンセルしました")
                            function.txt_box_val_del(mes, 2000)
                            return
            # 買掛テーブル生成
            df_po = function.df_read_sql_con(table_name_po, "", "main")
            df_po = df_po.fillna("")
            df_po['site'] = ""
            df_po['process_year'] = ""
            for i, r in enumerate(df.itertuples()):
                df_ans = df_po[(df_po['item_no'] == r.item_no)]
                if not df_ans.empty:
                    df_po.loc[df_po['item_no'] == r.item_no, 'site'] = str(r.site)
                    df_po.loc[df_po['item_no'] == r.item_no, 'process_year'] = str(r.process_year)
            df_po['finvcdte'] = pd.to_datetime(df_po['finvcdte'])
            df_po['finvcdte'] = df_po['finvcdte'].dt.strftime('%Y/%m/%d')
            # 売掛テーブル生成
            df_ar = function.df_read_sql_con(table_name_ar, "", "main")
            df_ar = df_ar.fillna("")
            df_ar['site'] = ""
            df_ar['process_year'] = ""
            for i, r in enumerate(df.itertuples()):
                df_ans = df_ar[(df_ar['item_no'] == r.item_no)]
                if not df_ans.empty:
                    df_ar.loc[df_ar['item_no'] == r.item_no, 'site'] = str(r.site)
                    df_ar.loc[df_ar['item_no'] == r.item_no, 'process_year'] = str(r.process_year)
            df_ar['finvcdte'] = pd.to_datetime(df_ar['finvcdte'])
            df_ar['finvcdte'] = df_ar['finvcdte'].dt.strftime('%Y/%m/%d')
            # 書き出しテーブル生成_買掛
            if site == "ALL":
                df_po_ans = df_po[(df_po['process_year'] == year)]
            else:
                df_po_ans = df_po[(df_po['site'] == site) & (df_po['process_year'] == year)]
            df_po_ans = df_po_ans.sort_values(by=['item_no'], ascending=[True])
            df_po_ans = df_po_ans.drop(columns=['site', 'process_year', 'item_no'])
            col_l_1 = ["FCOMPANYID", "FINVCNO", "FLINENO", "FSUPPLIER", "FPAYTOCD", "FPAYDEPT", "FITEMNO", "FITEMLN",
                       "FWHCD", "FINVCDTE", "FINVCQTY", "FINVCPRC", "FINVCAMT", "FPROCESSCOSTAMT", "FMATERIALCOSTAMT",
                       "FPURCHASECOSTAMT", "FPAYCOMAMT", "FCIAMT", "FEQUIPMENTDPRCTIONAMT", "FCURR", "FCHARGETYP",
                       "FAPTYP", "FAPBILLTYP", "FFREETAXFLG", "FLMRECORDEDFLG", "FNOTACCOUNTINGFLG", "FORIGTRNDTE",
                       "FNOTE", "FPURDEPT", "FPROCESSCOSTPRC", "FMATERIALCOSTPRC", "FPURCHASECOSTPRC", "FPAYCOMPRC",
                       "FCICOSTPRC"]
            col_l_2 = ["会社ID", "納品書No", "行No", "仕入先", "支払先", "支払部門", "品目No", "品目No正式名称",
                       "納入在庫場所", "取引日", "納品書数量", "納品書単価", "納品書金額", "加工費金額", "材料費金額",
                       "購入品費金額", "有償社給費金額", "CI額", "要具償却費金額", "通貨コード", "振替タイプ", "買掛タイプ",
                       "買掛取引タイプ", "不課税ﾌﾗｸﾞ", "前月計上ﾌﾗｸﾞ", "経理計上対象外ﾌﾗｸﾞ", "元取引日", "備考", "購買部門",
                       "加工費単価", "材料費単価", "購入品費単価", "有償支給費単価", "CI単価"]
            col_l_3 = ["(必須項目)", "(任意項目)", "(任意項目)", "(必須項目)", "(必須項目)", "(必須項目)", "(任意項目)",
                       "(任意項目)", "(任意項目)", "(必須項目)", "(必須項目)", "(必須項目)", "(必須項目)", "(任意項目)",
                       "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(必須項目)", "(必須項目)",
                       "(必須項目)", "(必須項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)",
                       "(必須項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)"]
            # 最初の行に新しいリストを挿入する
            df_po_ans.loc[-1] = col_l_1  # 最後に行を追加
            df_po_ans.index = df_po_ans.index + 1  # インデックスをシフト
            df_po_ans = df_po_ans.sort_index()  # インデックスでソートして最初の行に配置
            # 2行目（インデックス1の位置）に新しいリストを追加
            df_po_ans.loc[1.5] = col_l_2
            df_po_ans = df_po_ans.sort_index().reset_index(drop=True)  # インデックスでソートし、インデックスをリセット
            # 3行目（インデックス2の位置）に新しいリストを追加
            df_po_ans.loc[2.5] = col_l_3
            df_po_ans = df_po_ans.sort_index().reset_index(drop=True)  # インデックスでソートし、インデックスをリセット
            function.excel_output_1(df_po_ans, col_l_1, "KLX_POINVCF_" + str(site_d[site]))
            # 書き出しテーブル生成_売掛
            if site == "ALL":
                df_ar_ans = df_ar[(df_ar['process_year'] == year)]
            else:
                df_ar_ans = df_ar[(df_ar['site'] == site) & (df_ar['process_year'] == year)]
            df_ar_ans = df_ar_ans.sort_values(by=['item_no'], ascending=[True])
            df_ar_ans = df_ar_ans.drop(columns=['site', 'process_year', 'item_no'])
            col_l_1 = ["FCOMPANYID", "FINVCNO", "FARINVCLINENO", "FCUSTCD", "FBILLTOCD", "FSHIPTOCD", "FDESTINATION",
                       "FINVCDTE", "FORGSALESDTE", "FPREVMNTHACCFLG", "FSHIPDATE", "FPLNSALESDTE", "FSLSDEPT",
                       "FBILLDEPT", "FCURR", "FNOTE", "FARTYP", "FARBILLTYP", "FBILLCONDCD", "FCUSTITEM",
                       "FPRDCD", "FITEMNO", "FITEMDESC", "FINPRDCD", "FINVCQTY", "FPRCSPRC", "FMTRLPRC", "FCGDSUPPRC",
                       "FSSPARTPRC", "FDEPPRC", "FINVCPRC", "FPRCSAMT", "FMTRLAMT", "FCGDSUPAMT", "FSSPARTAMT",
                       "FSPFIXDAMT", "FDEPAMT", "FINVCAMT", "FPLNAPPLY", "FWORKNO", "FM2DONO", "FNOTACCFLG",
                       "FNOTTAXFLG", "FMCSLIPNO", "FKLODRCLASS", "FACCPTEDFLG", "FSPFIXDFLG"]
            # 最初の行に新しいリストを挿入する
            df_ar_ans.loc[-1] = col_l_1  # 最後に行を追加
            df_ar_ans.index = df_ar_ans.index + 1  # インデックスをシフト
            df_ar_ans = df_ar_ans.sort_index()  # インデックスでソートして最初の行に配置
            # 2行目（インデックス1の位置）に新しいリストを追加
            df_ar_ans.loc[1.5] = col_l_2
            df_ar_ans = df_ar_ans.sort_index().reset_index(drop=True)  # インデックスでソートし、インデックスをリセット
            # 3行目（インデックス2の位置）に新しいリストを追加
            df_ar_ans.loc[2.5] = col_l_3
            df_ar_ans = df_ar_ans.sort_index().reset_index(drop=True)  # インデックスでソートし、インデックスをリセット
            function.excel_output_1(df_ar_ans, col_l_1, "KLX_ARINVCF_" + str(site_d[site]))
            if site == "ALL":
                col_t_where = {"process_year": 1}
                val_l_where = [year]
                function.tb_sql_delete(table_name, col_t_where, val_l_where)
                df_ans = df[(df['process_year'] == year)]
                col_t_where = {"item_no": 1}
                for r in df_ans.itertuples():
                    val_l_where = [r.item_no]
                    function.tb_sql_delete(table_name_po, col_t_where, val_l_where)
                    function.tb_sql_delete(table_name_ar, col_t_where, val_l_where)
                if ans:
                    col_t_where = {"process_year": 1}
                    val_l_where = [year]
                    function.tb_sql_delete(table_name_hst, col_t_where, val_l_where)
                    col_t_where = {"item_no": 1}
                    df_hst_ans = df_hst[(df_hst['process_year'] == year)]
                    for r in df_hst_ans.itertuples():
                        val_l_where = [r.item_no]
                        function.tb_sql_delete(table_name_hst_po, col_t_where, val_l_where)
                        function.tb_sql_delete(table_name_hst_ar, col_t_where, val_l_where)
            else:
                col_t_where = {"site": 1, "process_year": 2}
                val_l_where = [site, year]
                function.tb_sql_delete(table_name, col_t_where, val_l_where)
                df_ans = df[(df['process_year'] == year) & (df['site'] == site)]
                for r in df_ans.itertuples():
                    function.tb_sql_delete(table_name_po, {"item_no": 1}, [r.item_no])
                    function.tb_sql_delete(table_name_ar, {"item_no": 1}, [r.item_no])
                if ans:
                    function.tb_sql_delete(table_name_hst, col_t_where, val_l_where)
                    df_hst_ans = df_hst[(df_hst['process_year'] == year) & (df_hst['site'] == site)]
                    for r in df_hst_ans.itertuples():
                        function.tb_sql_delete(table_name_hst_po, {"item_no": 1}, [r.item_no])
                        function.tb_sql_delete(table_name_hst_ar, {"item_no": 1}, [r.item_no])
            # hst追加
            col_l_int = ['sheets_quantity_claim', 'weight_quantity_claim', 'claim_money', 'sheets_quantity_hst',
                         'weight_quantity_hst']
            col_l_float = ['claim_price_claim', 'claim_price_hst']
            col_l_date = ['delivery_date_hst']
            function.df_sql_insert(df_ans, table_name_hst, col_l, col_l_int, col_l_float, col_l_date)
            if site == "ALL":
                df_po_ans = df_po[(df_po['process_year'] == year)]
                df_ar_ans = df_ar[(df_ar['process_year'] == year)]
            else:
                df_po_ans = df_po[(df_po['process_year'] == year) & (df_po['site'] == site)]
                df_ar_ans = df_ar[(df_ar['process_year'] == year) & (df_ar['site'] == site)]
            df_po_ans = df_po_ans.drop(columns=['site', 'process_year'], axis=1)
            df_po_ans = df_po_ans.fillna("")
            df_ar_ans = df_ar_ans.drop(columns=['site', 'process_year'], axis=1)
            df_ar_ans = df_ar_ans.fillna("")
            col_l_int = ['finvcqty', 'finvcamt', 'fprocesscostamt', 'fmaterialcostamt', 'fpurchasecostamt',
                         'fpaycomamt', 'fequipmentdprctionamt']
            col_l_float = ['finvcprc', 'fciamt', 'fprocesscostprc', 'fmaterialcostprc', 'fpurchasecostprc',
                           'fpaycomprc', 'fcicostprc']
            col_l_date = ['finvcdte', 'forigtrndte']
            text_l = []
            for r in df_po_ans.itertuples():
                ans_l = []
                for col in col_l_po:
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
                text_l.append(tuple(ans_l))
            function.text_sql_bulk_inserts(table_name_hst_po, col_l_po, text_l)
            col_l_int = ['finvcqty', 'fprcsamt', 'fmtrlamt', 'fcgdsupamt', 'fsspartamt', 'fspfixdamt', 'fdepamt',
                         'finvcamt']
            col_l_float = ['fprcsprc', 'fmtrlprc', 'fcgdsupprc', 'fsspartprc', 'fdepprc', 'finvcprc']
            col_l_date = ['finvcdte', 'forgsalesdte', 'fshipdate', 'fplnsalesdte']
            text_l = []
            for r in df_ar_ans.itertuples():
                ans_l = []
                for col in col_l_ar:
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
                text_l.append(tuple(ans_l))
            function.text_sql_bulk_inserts(table_name_hst_ar, col_l_ar, text_l)
            tree.delete(*tree.get_children())
            mes.delete(0, tk.END)
            mes.insert(0, "登録処理を完了しました")
        except Exception as ex:
            function.error_proc(ex)

    # 内容追加
    def btn2_click():

        # 追加登録
        def insert_start(insert_text_l):
            try:
                mes.delete(0, tk.END)
                mes.insert(0, "追加処理中です")
                text_l = []
                # 項目No付与
                dt = datetime.date.today()
                year = dt.strftime('%Y')[2:4]
                month = dt.strftime('%m')
                order = "NO" + str(year) + str(month)
                df = function.df_read_sql_con(table_name, "", "main")
                if df is None:
                    df_hst = function.df_read_sql_con(table_name_hst, "", "main")
                    if df_hst is None:
                        no_ans = order + "000001"
                    else:
                        df_hst['order_year_month'] = df_hst['item_no'].str.slice(0, 8)
                        df_hst = df_hst[(df_hst['order_year_month'] == order)]
                        if df_hst.empty:
                            no_ans = order + "000001"
                        else:
                            df_hst = df_hst.fillna("").sort_values(by=['order_number'], ascending=[False])
                            no = ""
                            for r in df_hst.itertuples():
                                no = r.order_number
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
                    df['order_year_month'] = df['item_no'].str.slice(0, 8)
                    df = df[(df['order_year_month'] == order)]
                    if df.empty:
                        no_ans = order + "000001"
                    else:
                        df = df.fillna("").sort_values(by=['order_number'], ascending=[False])
                        no = ""
                        for r in df.itertuples():
                            no = r.order_number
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
                user_id, name, dt = function.user_data_get()
                text_l.append(no_ans)
                text_l.append(tb_1.get())
                for r in insert_text_l:
                    text_l.append(r.get())
                text_l.append("未確認")
                text_l.append(cb_2.get())
                text_l.append(user_id)
                text_l.append(dt)
                col_l_ins = col_l + ['processor', 'processing_date']
                col_l_int = []
                col_l_float = []
                col_l_date = []
                function.tb_sql_insert(table_name, col_l_ins, col_l_int, col_l_float, col_l_date, text_l)
                mtrl = text_l[1]
                #買掛・売掛データ追加
                df_po = function.df_read_sql_con(table_name_info_po, "", "main")
                df_po = df_po[(df_po['mtrl_code'] == mtrl)]
                col_l_ins = ["item_no", "fcompanyid", "fsupplier", "fpaytocd", "fpaydept", "fitemln", "finvcdte",
                             "finvcqty", "finvcprc", "finvcamt", "fmaterialcostamt", "fcurr", "fchargetyp",
                             "faptyp", "fapbilltyp", "fpurdept", "fmaterialcostprc"]
                col_l_int = []
                col_l_float = []
                col_l_date = []
                if df_po.empty:
                    messagebox.showerror("警告", "該当の材料コードで買掛データの情報がありません")
                else:
                    text_l = [no_ans]
                    for r in df_po.itertuples():
                        text_l.append(r.fcompanyid)
                        text_l.append(r.fsupplier)
                        text_l.append(r.fpaytocd)
                        text_l.append(r.fpaydept)
                        text_l.append(mtrl)
                        text_l.append(insert_text_l[8].get())
                        text_l.append(int(float(insert_text_l[10].get())))
                        text_l.append(float(insert_text_l[11].get()))
                        ans = int(float(insert_text_l[10].get())) * float(insert_text_l[11].get())
                        ans = Decimal(str(ans))
                        ans = ans.quantize(Decimal('0'), rounding=ROUND_HALF_UP)
                        text_l.append(int(float(ans)))
                        text_l.append(int(float(ans)))
                        text_l.append(r.fcurr)
                        text_l.append(r.fchargetyp)
                        text_l.append(r.faptyp)
                        text_l.append(r.fapbilltyp)
                        text_l.append(r.fpurdept)
                        text_l.append(r.fmaterialcostprc)
                    function.tb_sql_insert(table_name_po, col_l_ins, col_l_int, col_l_float, col_l_date, text_l)
                df_ar = function.df_read_sql_con(table_name_info_ar, "", "main")
                df_ar = df_ar[(df_ar['mtrl_code'] == mtrl)]
                col_l_ins = ["item_no", "fcompanyid", "fcustcd", "fbilltocd", "finvcdte", "fslsdept", "fcurr",
                             "fartyp", "farbilltyp", "fbillcondcd", "fitemdesc", "finvcqty", "fmtrlprc",
                             "finvcprc", "fmtrlamt", "finvcamt", "fm2dono"]
                col_l_int = []
                col_l_float = []
                col_l_date = []
                if df_ar.empty:
                    messagebox.showerror("警告", "該当の材料コードで売掛データの情報がありません")
                else:
                    text_l = [no_ans]
                    for r in df_ar.itertuples():
                        text_l.append(r.fcompanyid)
                        text_l.append(r.fcustcd)
                        text_l.append(r.fbilltocd)
                        text_l.append(insert_text_l[8].get())
                        text_l.append(r.fslsdept)
                        text_l.append(r.fcurr)
                        text_l.append(r.fartyp)
                        text_l.append(r.farbilltyp)
                        text_l.append(r.fbillcondcd)
                        text_l.append(mtrl)
                        text_l.append(int(float(insert_text_l[10].get())))
                        text_l.append(float(insert_text_l[11].get()))
                        text_l.append(float(insert_text_l[11].get()))
                        ans = int(float(insert_text_l[10].get())) * float(insert_text_l[11].get())
                        ans = Decimal(str(ans))
                        ans = ans.quantize(Decimal('0'), rounding=ROUND_HALF_UP)
                        text_l.append(ans)
                        text_l.append(ans)
                        text_l.append(insert_text_l[1].get())
                    function.tb_sql_insert(table_name_ar, col_l_ins, col_l_int, col_l_float, col_l_date, text_l)
                btn6_click()
                mes.delete(0, tk.END)
                mes.insert(0, "追加処理が完了しました")
                function.txt_box_val_del(mes, 2000)
            except Exception as ex:
                function.error_proc(ex)

        lb_l = ["注文番号", "材料コード", "部品番号", "材質", "板厚", "巾", "長さ", "納品日_請求", "納品枚数_請求",
                "納品重量_請求", "請求単価_請求", "請求金額", "仕入先コード", "仕入先名", "納品場所コード",
                "納品場所名", "伝票番号", "納品番号", "納品日_実績", "納品枚数_実績", "納品重量_実績", "請求単価_実績"]
        time_text_no_l = [7, 18]
        function.insert_win(window, title, lb_l, time_text_no_l, insert_start)

    # 内容表示・修正
    def btn3_click(ev):

        # 修正登録
        def fix_start(fixes_text_l):
            try:
                mes.delete(0, tk.END)
                mes.insert(0, "修正処理中です")
                text_l = []
                for r in fixes_text_l:
                    text_l.append(r.get())
                item = tree.focus()
                values = tree.item(item, "values")
                values = list(values)
                user_id, name, dt = function.user_data_get()
                col_l_up = ["order_number", "mtrl_code", "parts_no", "mtrl_standard", "thickness",
                            "width", "length", "delivery_date_claim", "sheets_quantity_claim",
                            "weight_quantity_claim", "claim_price_claim", "claim_money", "supplier_code",
                            "supplier_name", "location_code", "location_name", "voucher_number",
                            "delivery_number", "delivery_date_hst", "sheets_quantity_hst", "weight_quantity_hst",
                            "claim_price_hst", "claim_check", "site", "processor", "processing_date"]
                col_l_int = []
                col_l_float = []
                col_l_date = []
                col_l_where = {"item_no": 1, "process_year": 2}
                val_l_where = [values[0], values[1]]
                text_l = text_l + [user_id, dt]
                function.tb_sql_update(table_name, col_l_up, col_l_int, col_l_float, col_l_date, col_l_where,
                                       val_l_where, text_l)
                btn6_click()
                if saved_selection:
                    tree.selection_add(saved_selection)
                    tree.focus(saved_selection)
                    tree.selection_set(saved_selection)
                mes.delete(0, tk.END)
                mes.insert(0, "修正処理が完了しました")
                function.txt_box_val_del(mes, 2000)
            except Exception as ex:
                function.error_proc(ex)

        global saved_selection
        saved_selection = tree.selection()
        first_val_del = 0
        list_global = False
        win_global = False
        btn_name_l = ["修正"]
        btn_l = [fix_start]
        time_text_no_l = []
        function.fixes_win(window, title, tree, first_val_del, list_global, win_global, l_tree, btn_name_l,
                           btn_l, time_text_no_l)

    # 内容削除
    def btn4_click():
        try:
            mes.delete(0, tk.END)
            mes.insert(0, "内容削除中です")
            item = tree.focus()
            if item == "":
                mes.delete(0, tk.END)
                mes.insert(0, "削除を行いたい項目が選択されていません")
                return
            mes_txt = "選択されている内容を削除しますが、よろしいですか？\n"
            c_name_l = ["item_no"]
            val_l = [0]
            function.tree_item_del(mes_txt, table_name, c_name_l, val_l, tree, mes)
            mes_txt = "買掛データも削除しますか？"
            function.tree_item_del(mes_txt, table_name_po, c_name_l, val_l, tree, mes)
            mes_txt = "売掛データも削除しますか？"
            function.tree_item_del(mes_txt, table_name_ar, c_name_l, val_l, tree, mes)
            btn6_click()
            mes.delete(0, tk.END)
            mes.insert(0, "削除完了しました")
            function.txt_box_val_del(mes, 2000)
        except Exception as ex:
            function.error_proc(ex)

    # 情報取込
    def btn5_click():
        try:
            mes.delete(0, tk.END)
            mes.insert(0, "請求内容取込中です")
            site = tb_l_1[1].get()
            m_year = tb_l_1[0].get()
            if site == "伊藤忠丸紅鉄鋼":
                df_file = function.df_read_excel_con("明細 ", 2, None)
                if df_file is None:
                    mes.delete(0, tk.END)
                    mes.insert(0, "データ取込をキャンセルしました")
                    function.txt_box_val_del(mes, 2000)
                    return
                df_file = df_file.drop(df_file.index[-1])
                col = df_file.shape[1]
                col_l_dammy = []
                for i in range(col):
                    col_l_dammy.append("col_" + str(i))
                df_file.columns = col_l_dammy
                col_l_ins = ['order_number', 'mtrl_code', 'parts_no', 'mtrl_standard', 'thickness', 'width',
                             'length', 'delivery_date_claim', 'sheets_quantity_claim', 'weight_quantity_claim',
                             'claim_price_claim', 'claim_money', 'site', 'process_year', 'delivery_number',
                             'item_no', 'supplier_code', 'supplier_name', 'location_code', 'location_name',
                             'voucher_number', 'delivery_date_hst', 'sheets_quantity_hst', 'weight_quantity_hst',
                             'claim_price_hst', 'claim_check', 'processor', 'processing_date']
                df = pd.DataFrame(columns=col_l_ins)
                df['order_number'] = df_file['col_1']
                df['mtrl_code'] = df_file['col_4']
                df['parts_no'] = df_file['col_3']
                df['mtrl_standard'] = df_file['col_5']
                df['thickness'] = df_file['col_6']
                df['width'] = df_file['col_7']
                df['length'] = df_file['col_9']
                df['delivery_date_claim'] = df_file['col_11']
                df['sheets_quantity_claim'] = df_file['col_10'].astype('str').str.replace('枚', '').astype(
                    'float').astype('int')
                df['weight_quantity_claim'] = df_file['col_13'].astype('str').str.replace('kg', '').astype(
                    'float').astype('int')
                df['claim_price_claim'] = df_file['col_14']
                df['claim_money'] = df_file['col_15']
                df['site'] = site
                df['process_year'] = m_year
                df['processor'] = getpass.getuser()
                df['processing_date'] = datetime.datetime.now()
                for i, r in enumerate(df.itertuples()):
                    if isinstance(r.delivery_date_claim, datetime.datetime):
                        data = r.delivery_date_claim.date()
                        df.loc[(df['order_number'] == r.order_number), 'delivery_date_claim'] = data
                    elif type(r.delivery_date_claim) == datetime.datetime:
                        data = r.delivery_date_claim.date()
                        df.loc[(df['order_number'] == r.order_number), 'delivery_date_claim'] = data
                    elif type(int(r.delivery_date_claim)) == int:
                        data = (datetime.datetime(1899, 12, 30) + datetime.timedelta(r.delivery_date_claim)).strftime('%Y-%m-%d')
                        df.loc[(df['order_number'] == r.order_number), 'delivery_date_claim'] = data
                    else:
                        df.loc[(df['order_number'] == r.order_number), 'delivery_date_claim'] = ""
                df['delivery_date_claim'] = pd.to_datetime(df['delivery_date_claim']).dt.date
                df_mst = function.df_read_sql_con(table_name_mtrl_info, "", "main")
                for r in df_mst.itertuples():
                    ans = df[(df['mtrl_code'] == r.material_code)]
                    if not ans.empty:
                        df.loc[(df['mtrl_code'] == r.material_code), 'supplier_code'] = r.trading_company
                        df.loc[(df['mtrl_code'] == r.material_code), 'supplier_name'] = r.trading_company_name
                        df.loc[(df['mtrl_code'] == r.material_code), 'location_name'] = r.delivery_destination
                # 実績突合
                df_order = function.df_read_sql_con(table_name_order_hst, "", "main")
                df_order = df_order.fillna("")
                data = ""
                for r in df.itertuples():
                    data = str(r.delivery_date_claim).replace("-", "")
                    break
                ans = calendar.monthrange(int(data[0:4]), int(data[4:6]))[1]
                year_s = datetime.datetime.strptime(str(data[0:4]) + "-" + str(data[4:6]) + "-" + "01", "%Y-%m-%d").date()
                year_e = datetime.datetime.strptime(str(data[0:4]) + "-" + str(data[4:6]) + "-" + str(ans), "%Y-%m-%d").date()
                dt = datetime.datetime.now()
                df_order = df_order[(df_order['order_id'].str.startswith('alm'))]
                df_order.loc[(df_order['deadline_change'] != ""), 'deadline'] = df_order['deadline_change']
                df_order.loc[(df_order['delivery_date'] != ""), 'deadline'] = df_order['delivery_date']
                df_order['deadline'] = pd.to_datetime(df_order['deadline']).dt.date
                df_order = df_order[(df_order['deadline'] >= year_s) & (df_order['deadline'] <= year_e)]
                for i, r in enumerate(df_order.itertuples()):
                    if str(r.quantity_achievements) != "":
                        df.loc[(df['order_number'] == r.order_no), 'sheets_quantity_hst'] = r.quantity_achievements
                        df.loc[(df['order_number'] == r.order_no), 'delivery_date_hst'] = r.deadline
                    elif str(r.quantity_change) != "":
                        df.loc[(df['order_number'] == r.order_no), 'sheets_quantity_hst'] = r.quantity_change
                        df.loc[(df['order_number'] == r.order_no), 'delivery_date_hst'] = r.deadline
                    else:
                        df.loc[(df['order_number'] == r.order_no), 'sheets_quantity_hst'] = r.quantity
                        df.loc[(df['order_number'] == r.order_no), 'delivery_date_hst'] = r.deadline
                for r in df.itertuples():
                    if float(r.sheets_quantity_claim) == float(r.sheets_quantity_hst):
                        df.loc[(df['order_number'] == r.order_number), 'claim_check'] = "確認済"
                        df.loc[(df['order_number'] == r.order_number), 'processor'] = "SYSTEM"
                        df.loc[(df['order_number'] == r.order_number), 'processing_date'] = dt
                    else:
                        df.loc[(df['order_number'] == r.order_number), 'claim_check'] = "未確認"
                # 納品番号付与
                no = "I001"
                for i, r in enumerate(df.itertuples()):
                    if i == 0:
                        df.at[i, 'delivery_number'] = no
                    elif 1 <= i <= 8:
                        count = no[1:4]
                        no = "I00" + str(int(count) + 1)
                        df.at[i, 'delivery_number'] = no
                    elif i >= 9 or i <= 98:
                        count = no[1:4]
                        no = "I0" + str(int(count) + 1)
                        df.at[i, 'delivery_number'] = no
                    elif i >= 99:
                        count = no[1:4]
                        no = "I" + str(int(count) + 1)
                        df.at[i, 'delivery_number'] = no
                    else:
                        df.at[i, 'delivery_number'] = None
                # 連番付与
                year = dt.strftime('%Y')[2:4]
                month = dt.strftime('%m')
                order = "NO" + str(year) + str(month)
                df_no = function.df_read_sql_con(table_name, "", "main")
                no_ans = ""
                for r in df.itertuples():
                    if no_ans == "":
                        if df_no is None:
                            df_no_hst = function.df_read_sql_con(table_name_hst, "", "main")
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
                            df.loc[(df['order_number'] == r.order_number), 'item_no'] = no_ans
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
                            df.loc[(df['order_number'] == r.order_number), 'item_no'] = no_ans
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
                        df.loc[(df['order_number'] == r.order_number), 'item_no'] = no_ans
                col_l_int = ["sheets_quantity_claim", "weight_quantity_claim", "claim_money", "sheets_quantity_hst",
                             "weight_quantity_hst"]
                col_l_float = ["claim_price_claim", "claim_price_hst"]
                col_l_date = ["delivery_date_claim", "delivery_date_hst"]
                function.df_sql_insert(df, table_name, col_l_ins, col_l_int, col_l_float, col_l_date)



                # 買掛・売掛データ追加
                df_mst = pd.read_sql(sql=text('SELECT * FROM m_code.material_information_str'), con=engine.connect())
                pgdb = psycopg2.connect(parameter)
                cur = pgdb.cursor()
                error_l = []
                for row in df.itertuples():
                    df_mst_ans = df_mst[(df_mst['material_code'] == row.mtrl_code)]
                    if df_mst_ans.empty:
                        error_l.append("\n" + row.mtrl_code)
                    else:
                        ans_l = [row.item_no]
                        table_name = "t_price.mtrl_claim_str_po"
                        col_l = ["item_no", "fcompanyid", "fsupplier", "fpaytocd", "fpaydept", "fitemln", "finvcdte", "finvcqty",
                                 "finvcprc", "finvcamt", "fmaterialcostamt", "fcurr", "fchargetyp", "faptyp", "fapbilltyp",
                                 "fpurdept", "fmaterialcostprc"]
                        sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
                        for r in df_mst_ans.itertuples():
                            ans_l.append(r.company_id)
                            ans_l.append(r.purchase_po)
                            ans_l.append(r.payment_po)
                            ans_l.append(r.payment_department_po)
                            ans_l.append(row.mtrl_code)
                            ans_l.append(row.delivery_date_claim)
                            ans_l.append(int(float(row.weight_quantity_claim)))
                            ans_l.append(float(row.claim_price_claim))
                            ans = int(float(row.claim_money))
                            ans = Decimal(str(ans))
                            ans = ans.quantize(Decimal('0'), rounding=ROUND_HALF_UP)
                            ans_l.append(int(float(ans)))
                            ans_l.append(int(float(ans)))
                            ans_l.append(r.currency)
                            ans_l.append(r.transfer_type_po)
                            ans_l.append(r.accounts_payable_po)
                            ans_l.append(r.transaction_type_po)
                            ans_l.append(r.department)
                            ans_l.append(r.unit_price_po)
                        cur.execute(sql, ans_l)
                        pgdb.commit()
                        ans_l = [row.item_no]
                        table_name = "t_price.mtrl_claim_str_ar"
                        col_l = ["item_no", "fcompanyid", "fcustcd", "fbilltocd", "finvcdte", "fslsdept", "fcurr", "fartyp",
                                 "farbilltyp", "fbillcondcd", "fitemdesc", "finvcqty", "fmtrlprc", "finvcprc", "fmtrlamt",
                                 "finvcamt", "fm2dono"]
                        sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
                        for r in df_mst_ans.itertuples():
                            ans_l.append(r.company_id)
                            ans_l.append(r.client_ar)
                            ans_l.append(r.billing_address_ar)
                            ans_l.append(row.delivery_date_claim)
                            ans_l.append(r.department)
                            ans_l.append(r.currency)
                            ans_l.append(r.accounts_receivable_ar)
                            ans_l.append(r.transaction_type_ar)
                            ans_l.append(r.claim_standard_ar)
                            ans_l.append(row.mtrl_code)
                            ans_l.append(int(float(row.weight_quantity_claim)))
                            ans_l.append(float(row.claim_price_claim))
                            ans_l.append(float(row.claim_price_claim))
                            ans = int(float(row.claim_money))
                            ans = Decimal(str(ans))
                            ans = ans.quantize(Decimal('0'), rounding=ROUND_HALF_UP)
                            ans_l.append(ans)
                            ans_l.append(ans)
                            ans_l.append(row.delivery_number)
                        cur.execute(sql, ans_l)
                        pgdb.commit()
                cur.close()
                pgdb.close()
                error_l = list(set(error_l))
                error = ""
                for e in error_l:
                    error += e
                if error != "":
                    txt = "該当の材料コードで買掛・売掛データの情報がありません"
                    txt += txt + error
                    messagebox.showerror("警告", txt)



            elif site == "ユニプレス_カヤ":
                data = m_year
                df_order = function.df_read_sql_con(table_name_order_hst, "", "main")
                df_order['deadline_change'] = df_order['deadline_change'].fillna("")
                df_order['delivery_date'] = df_order['delivery_date'].fillna("")
                df_order['quantity_change'] = df_order['quantity_change'].fillna("")
                df_order['quantity_achievements'] = df_order['quantity_achievements'].fillna("")
                ans = calendar.monthrange(int(data[0:4]), int(data[4:6]))[1]
                year_s = datetime.datetime.strptime(str(data[0:4]) + "-" + str(data[4:6]) + "-" + "01", "%Y-%m-%d").date()
                year_e = datetime.datetime.strptime(str(data[0:4]) + "-" + str(data[4:6]) + "-" + str(ans), "%Y-%m-%d").date()
                dt = datetime.datetime.now()
                df_order = df_order[(df_order['order_id'].str.startswith('yuni'))]
                df_order.loc[(df_order['deadline_change'] != ""), 'deadline'] = df_order['deadline_change']
                df_order.loc[(df_order['delivery_date'] != ""), 'deadline'] = df_order['delivery_date']
                df_order['deadline'] = pd.to_datetime(df_order['deadline']).dt.date
                df_order.loc[(df_order['quantity_change'] != ""), 'quantity'] = df_order['quantity_change']
                df_order.loc[(df_order['quantity_achievements'] != ""), 'quantity'] = df_order['quantity_achievements']
                df_order = df_order[(df_order['deadline'] >= year_s) & (df_order['deadline'] <= year_e)]
                df_order = df_order[(df_order['delivery_destination'] == "カヤ工業")]
                df_order = df_order[(df_order['quantity'] != 0)]
                if df_order.empty:
                    mes.delete(0, tk.END)
                    mes.insert(0, "対象年月での要求実績がありません")
                    function.txt_box_val_del(mes, 2000)
                    return
                col_l_ins = ['order_number', 'mtrl_code', 'parts_no', 'mtrl_standard', 'thickness', 'width',
                             'length', 'delivery_date_claim', 'sheets_quantity_claim', 'weight_quantity_claim',
                             'claim_price_claim', 'claim_money', 'site', 'process_year', 'delivery_number',
                             'item_no', 'supplier_code', 'supplier_name', 'location_code', 'location_name',
                             'voucher_number', 'delivery_date_hst', 'sheets_quantity_hst', 'weight_quantity_hst',
                             'claim_price_hst', 'claim_check', 'processor', 'processing_date']
                df = pd.DataFrame(columns=col_l_ins)
                df['mtrl_code'] = df_order['material_code']
                df['parts_no'] = df_order['parts_no']
                df['mtrl_standard'] = df_order['standard']
                df['thickness'] = df_order['thickness']
                df['width'] = df_order['width']
                df['length'] = df_order['length']
                df['delivery_date_claim'] = df_order['deadline']
                df['weight_quantity_claim'] = df_order['quantity']
                df['claim_price_claim'] = 0
                df['site'] = site
                df['process_year'] = m_year
                df = df.fillna("")
                df_mst = function.df_read_sql_con(table_name_mtrl_info, "", "main")
                for r in df_mst.itertuples():
                    ans = df[(df['mtrl_code'] == r.material_code)]
                    if not ans.empty:
                        df.loc[(df['mtrl_code'] == r.material_code), 'supplier_code'] = "7525"
                        df.loc[(df['mtrl_code'] == r.material_code), 'supplier_name'] = "ユニプレス九州"
                        df.loc[(df['mtrl_code'] == r.material_code), 'location_name'] = r.delivery_destination
                        df.loc[(df['mtrl_code'] == r.material_code), 'claim_price_claim'] = r.new_material_price
                df['claim_price_claim'].replace('None', 0, inplace=True)
                df['claim_price_claim'].replace('', 0, inplace=True)
                df['weight_quantity_claim'].replace('None', 0, inplace=True)
                df['weight_quantity_claim'].replace('', 0, inplace=True)
                df['claim_money'] = df['claim_price_claim'] * df['weight_quantity_claim']
                df['claim_money'] = df['claim_money'].apply(lambda x: float(Decimal(x).quantize(Decimal('1'), rounding=ROUND_HALF_UP)))
                # 実績突合
                df_acc = function.df_read_sql_con(table_name_out_acc, "", "main")
                df_acc = df_acc[(df_acc['receipt_date'] >= year_s) & (df_acc['receipt_date'] <= year_e)]
                df_acc = df_acc[(df_acc['material_code'].str.startswith('U'))]
                df_acc = df_acc.fillna("")
                for r in df_acc.itertuples():
                    df.loc[(df['mtrl_code'] == r.material_code) & (df['delivery_date_claim'] == r.receipt_date), 'delivery_date_hst'] = r.receipt_date
                    if r.unit_2 != "kg":
                        df.loc[(df['mtrl_code'] == r.material_code) & (df['delivery_date_claim'] == r.receipt_date), 'sheets_quantity_hst'] = r.quantity_2
                    df.loc[(df['mtrl_code'] == r.material_code) & (df['delivery_date_claim'] == r.receipt_date), 'weight_quantity_hst'] = r.quantity_1
                df = df.fillna("")
                df.replace("None", "", inplace=True)
                df['weight_quantity_claim'].replace('', 0, inplace=True)
                df['weight_quantity_hst'].replace('', 0, inplace=True)
                for r in df.itertuples():
                    if float(r.weight_quantity_claim) != 0:
                        if float(r.weight_quantity_claim) == float(r.weight_quantity_hst):
                            if r.delivery_date_claim == r.delivery_date_hst:
                                df.loc[(df['mtrl_code'] == r.mtrl_code) & (df['delivery_date_claim'] == r.delivery_date_claim), 'claim_check'] = "確認済"
                                df.loc[(df['mtrl_code'] == r.mtrl_code) & (df['delivery_date_claim'] == r.delivery_date_claim), 'processor'] = "SYSTEM"
                                df.loc[(df['mtrl_code'] == r.mtrl_code) & (df['delivery_date_claim'] == r.delivery_date_claim), 'processing_date'] = dt
                            else:
                                df.loc[(df['mtrl_code'] == r.mtrl_code) & (df['delivery_date_claim'] == r.delivery_date_claim), 'claim_check'] = "未確認"
                        else:
                            df.loc[(df['mtrl_code'] == r.mtrl_code) & (df['delivery_date_claim'] == r.delivery_date_claim), 'claim_check'] = "未確認"
                    else:
                        df.loc[(df['mtrl_code'] == r.mtrl_code) & (df['delivery_date_claim'] == r.delivery_date_claim), 'claim_check'] = "未確認"
                # 納品番号付与
                no = "UKK001"
                for i, r in enumerate(df.itertuples()):
                    if i == 0:
                        df.at[i, 'delivery_number'] = no
                    elif 1 <= i <= 8:
                        count = no[3:6]
                        no = "UKK00" + str(int(count) + 1)
                        df.at[i, 'delivery_number'] = no
                    elif i >= 9 or i <= 98:
                        count = no[3:6]
                        no = "UKK0" + str(int(count) + 1)
                        df.at[i, 'delivery_number'] = no
                    elif i >= 99:
                        count = no[3:6]
                        no = "UKK" + str(int(count) + 1)
                        df.at[i, 'delivery_number'] = no
                    else:
                        df.at[i, 'delivery_number'] = None
                # 連番付与
                year = dt.strftime('%Y')[2:4]
                month = dt.strftime('%m')
                order = "NO" + str(year) + str(month)
                df_no = function.df_read_sql_con(table_name, "", "main")
                no_ans = ""
                for r in df.itertuples():
                    if no_ans == "":
                        if df_no is None:
                            df_no_hst = function.df_read_sql_con(table_name_hst, "", "main")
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
                    df.loc[(df['delivery_number'] == r.delivery_number), 'item_no'] = no_ans
                col_l_int = ["sheets_quantity_claim", "weight_quantity_claim", "claim_money", "sheets_quantity_hst",
                             "weight_quantity_hst"]
                col_l_float = ["claim_price_claim", "claim_price_hst"]
                col_l_date = ["delivery_date_claim", "delivery_date_hst"]
                function.df_sql_insert(df, table_name, col_l_ins, col_l_int, col_l_float, col_l_date)
                # 買掛・売掛データ追加
            elif site == "ユニプレス_井口":
                data = m_year
                df_order = function.df_read_sql_con(table_name_order_hst, "", "main")
                df_order['deadline_change'] = df_order['deadline_change'].fillna("")
                df_order['delivery_date'] = df_order['delivery_date'].fillna("")
                df_order['quantity_change'] = df_order['quantity_change'].fillna("")
                df_order['quantity_achievements'] = df_order['quantity_achievements'].fillna("")
                ans = calendar.monthrange(int(data[0:4]), int(data[4:6]))[1]
                year_s = datetime.datetime.strptime(str(data[0:4]) + "-" + str(data[4:6]) + "-" + "01", "%Y-%m-%d").date()
                year_e = datetime.datetime.strptime(str(data[0:4]) + "-" + str(data[4:6]) + "-" + str(ans), "%Y-%m-%d").date()
                dt = datetime.datetime.now()
                df_order = df_order[(df_order['order_id'].str.startswith('yuni'))]
                df_order.loc[(df_order['deadline_change'] != ""), 'deadline'] = df_order['deadline_change']
                df_order.loc[(df_order['delivery_date'] != ""), 'deadline'] = df_order['delivery_date']
                df_order.loc[(df_order['quantity_change'] != ""), 'quantity'] = df_order['quantity_change']
                df_order.loc[(df_order['quantity_achievements'] != ""), 'quantity'] = df_order['quantity_achievements']
                df_order['deadline'] = pd.to_datetime(df_order['deadline']).dt.date
                df_order = df_order[(df_order['deadline'] >= year_s) & (df_order['deadline'] <= year_e)]
                df_order = df_order[(df_order['delivery_destination'] == "井口鉄工所")]
                df_order = df_order[(df_order['quantity'] != 0)]
                if df_order.empty:
                    mes.delete(0, tk.END)
                    mes.insert(0, "対象年月での要求実績がありません")
                    function.txt_box_val_del(mes, 2000)
                    return
                col_l_ins = ['order_number', 'mtrl_code', 'parts_no', 'mtrl_standard', 'thickness', 'width',
                             'length', 'delivery_date_claim', 'sheets_quantity_claim', 'weight_quantity_claim',
                             'claim_price_claim', 'claim_money', 'site', 'process_year', 'delivery_number',
                             'item_no', 'supplier_code', 'supplier_name', 'location_code', 'location_name',
                             'voucher_number', 'delivery_date_hst', 'sheets_quantity_hst', 'weight_quantity_hst',
                             'claim_price_hst', 'claim_check', 'processor', 'processing_date']
                df = pd.DataFrame(columns=col_l_ins)
                df['mtrl_code'] = df_order['material_code']
                df['parts_no'] = df_order['parts_no']
                df['mtrl_standard'] = df_order['standard']
                df['thickness'] = df_order['thickness']
                df['width'] = df_order['width']
                df['length'] = df_order['length']
                df['delivery_date_claim'] = df_order['deadline']
                df['weight_quantity_claim'] = df_order['quantity']
                df['claim_price_claim'] = 0
                df['site'] = site
                df['process_year'] = m_year
                df = df.fillna("")
                df_mst = function.df_read_sql_con(table_name_mtrl_info, "", "main")
                for r in df_mst.itertuples():
                    ans = df[(df['mtrl_code'] == r.material_code)]
                    if not ans.empty:
                        df.loc[(df['mtrl_code'] == r.material_code), 'supplier_code'] = "7525"
                        df.loc[(df['mtrl_code'] == r.material_code), 'supplier_name'] = "ユニプレス九州"
                        df.loc[(df['mtrl_code'] == r.material_code), 'location_name'] = r.delivery_destination
                        df.loc[(df['mtrl_code'] == r.material_code), 'claim_price_claim'] = r.new_material_price
                df['claim_price_claim'].replace('None', 0, inplace=True)
                df['claim_price_claim'].replace('', 0, inplace=True)
                df['weight_quantity_claim'].replace('None', 0, inplace=True)
                df['weight_quantity_claim'].replace('', 0, inplace=True)
                df['claim_money'] = df['claim_price_claim'] * df['weight_quantity_claim']
                df['claim_money'] = df['claim_money'].apply(lambda x: float(Decimal(x).quantize(Decimal('1'), rounding=ROUND_HALF_UP)))
                # 実績突合
                df_acc = function.df_read_sql_con(table_name_out_acc, "", "main")
                df_acc = df_acc[(df_acc['receipt_date'] >= year_s) & (df_acc['receipt_date'] <= year_e)]
                df_acc = df_acc[(df_acc['material_code'].str.startswith('U'))]
                df_acc = df_acc.fillna("")
                for r in df_acc.itertuples():
                    df.loc[(df['mtrl_code'] == r.material_code) & (df['delivery_date_claim'] == r.receipt_date), 'delivery_date_hst'] = r.receipt_date
                    if r.unit_2 != "kg":
                        df.loc[(df['mtrl_code'] == r.material_code) & (df['delivery_date_claim'] == r.receipt_date), 'sheets_quantity_hst'] = r.quantity_2
                    df.loc[(df['mtrl_code'] == r.material_code) & (df['delivery_date_claim'] == r.receipt_date), 'weight_quantity_hst'] = r.quantity_1
                df = df.fillna("")
                df.replace("None", "", inplace=True)
                df['weight_quantity_claim'].replace('', 0, inplace=True)
                df['weight_quantity_hst'].replace('', 0, inplace=True)
                for r in df.itertuples():
                    if float(r.weight_quantity_claim) != 0:
                        if float(r.weight_quantity_claim) == float(r.weight_quantity_hst):
                            if r.delivery_date_claim == r.delivery_date_hst:
                                df.loc[(df['mtrl_code'] == r.mtrl_code) & (df['delivery_date_claim'] == r.delivery_date_claim), 'claim_check'] = "確認済"
                                df.loc[(df['mtrl_code'] == r.mtrl_code) & (df['delivery_date_claim'] == r.delivery_date_claim), 'processor'] = "SYSTEM"
                                df.loc[(df['mtrl_code'] == r.mtrl_code) & (df['delivery_date_claim'] == r.delivery_date_claim), 'processing_date'] = dt
                            else:
                                df.loc[(df['mtrl_code'] == r.mtrl_code) & (df['delivery_date_claim'] == r.delivery_date_claim), 'claim_check'] = "未確認"
                        else:
                            df.loc[(df['mtrl_code'] == r.mtrl_code) & (df['delivery_date_claim'] == r.delivery_date_claim), 'claim_check'] = "未確認"
                    else:
                        df.loc[(df['mtrl_code'] == r.mtrl_code) & (df['delivery_date_claim'] == r.delivery_date_claim), 'claim_check'] = "未確認"
                # 納品番号付与
                no = "UKI001"
                for i, r in enumerate(df.itertuples()):
                    if i == 0:
                        df.at[i, 'delivery_number'] = no
                    elif 1 <= i <= 8:
                        count = no[3:6]
                        no = "UKI00" + str(int(count) + 1)
                        df.at[i, 'delivery_number'] = no
                    elif i >= 9 or i <= 98:
                        count = no[3:6]
                        no = "UKI0" + str(int(count) + 1)
                        df.at[i, 'delivery_number'] = no
                    elif i >= 99:
                        count = no[3:6]
                        no = "UKI" + str(int(count) + 1)
                        df.at[i, 'delivery_number'] = no
                    else:
                        df.at[i, 'delivery_number'] = None
                # 連番付与
                year = dt.strftime('%Y')[2:4]
                month = dt.strftime('%m')
                order = "NO" + str(year) + str(month)
                df_no = function.df_read_sql_con(table_name, "", "main")
                no_ans = ""
                for r in df.itertuples():
                    if no_ans == "":
                        if df_no is None:
                            df_no_hst = function.df_read_sql_con(table_name_hst, "", "main")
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
                    df.loc[(df['delivery_number'] == r.delivery_number), 'item_no'] = no_ans
                col_l_int = ["sheets_quantity_claim", "weight_quantity_claim", "claim_money", "sheets_quantity_hst",
                             "weight_quantity_hst"]
                col_l_float = ["claim_price_claim", "claim_price_hst"]
                col_l_date = ["delivery_date_claim", "delivery_date_hst"]
                function.df_sql_insert(df, table_name, col_l_ins, col_l_int, col_l_float, col_l_date)
                # 買掛・売掛データ追加
            elif site == "ユニプレス_サンテック":
                data = m_year
                df_order = function.df_read_sql_con(table_name_order_hst, "", "main")
                df_order['deadline_change'] = df_order['deadline_change'].fillna("")
                df_order['delivery_date'] = df_order['delivery_date'].fillna("")
                df_order['quantity_change'] = df_order['quantity_change'].fillna("")
                df_order['quantity_achievements'] = df_order['quantity_achievements'].fillna("")
                ans = calendar.monthrange(int(data[0:4]), int(data[4:6]))[1]
                year_s = datetime.datetime.strptime(str(data[0:4]) + "-" + str(data[4:6]) + "-" + "01", "%Y-%m-%d").date()
                year_e = datetime.datetime.strptime(str(data[0:4]) + "-" + str(data[4:6]) + "-" + str(ans), "%Y-%m-%d").date()
                dt = datetime.datetime.now()
                df_order = df_order[(df_order['order_id'].str.startswith('yuni'))]
                df_order.loc[(df_order['deadline_change'] != ""), 'deadline'] = df_order['deadline_change']
                df_order.loc[(df_order['delivery_date'] != ""), 'deadline'] = df_order['delivery_date']
                df_order.loc[(df_order['quantity_change'] != ""), 'quantity'] = df_order['quantity_change']
                df_order.loc[(df_order['quantity_achievements'] != ""), 'quantity'] = df_order['quantity_achievements']
                df_order['deadline'] = pd.to_datetime(df_order['deadline']).dt.date
                df_order = df_order[(df_order['deadline'] >= year_s) & (df_order['deadline'] <= year_e)]
                df_order = df_order[(df_order['delivery_destination'] == "サンテック")]
                df_order = df_order[(df_order['quantity'] != 0)]
                if df_order.empty:
                    mes.delete(0, tk.END)
                    mes.insert(0, "対象年月での要求実績がありません")
                    function.txt_box_val_del(mes, 2000)
                    return
                col_l_ins = ['order_number', 'mtrl_code', 'parts_no', 'mtrl_standard', 'thickness', 'width',
                             'length', 'delivery_date_claim', 'sheets_quantity_claim', 'weight_quantity_claim',
                             'claim_price_claim', 'claim_money', 'site', 'process_year', 'delivery_number',
                             'item_no', 'supplier_code', 'supplier_name', 'location_code', 'location_name',
                             'voucher_number', 'delivery_date_hst', 'sheets_quantity_hst', 'weight_quantity_hst',
                             'claim_price_hst', 'claim_check', 'processor', 'processing_date']
                df = pd.DataFrame(columns=col_l_ins)
                df['mtrl_code'] = df_order['material_code']
                df['parts_no'] = df_order['parts_no']
                df['mtrl_standard'] = df_order['standard']
                df['thickness'] = df_order['thickness']
                df['width'] = df_order['width']
                df['length'] = df_order['length']
                df['delivery_date_claim'] = df_order['deadline']
                df['weight_quantity_claim'] = df_order['quantity']
                df['claim_price_claim'] = 0
                df['site'] = site
                df['process_year'] = m_year
                df = df.fillna("")
                df_mst = function.df_read_sql_con(table_name_mtrl_info, "", "main")
                for r in df_mst.itertuples():
                    ans = df[(df['mtrl_code'] == r.material_code)]
                    if not ans.empty:
                        df.loc[(df['mtrl_code'] == r.material_code), 'supplier_code'] = "7525"
                        df.loc[(df['mtrl_code'] == r.material_code), 'supplier_name'] = "ユニプレス九州"
                        df.loc[(df['mtrl_code'] == r.material_code), 'location_name'] = r.delivery_destination
                        df.loc[(df['mtrl_code'] == r.material_code), 'claim_price_claim'] = r.new_material_price
                df['claim_price_claim'].replace('None', 0, inplace=True)
                df['claim_price_claim'].replace('', 0, inplace=True)
                df['weight_quantity_claim'].replace('None', 0, inplace=True)
                df['weight_quantity_claim'].replace('', 0, inplace=True)
                df['claim_money'] = df['claim_price_claim'] * df['weight_quantity_claim']
                df['claim_money'] = df['claim_money'].apply(lambda x: float(Decimal(x).quantize(Decimal('1'), rounding=ROUND_HALF_UP)))
                # 実績突合
                df_acc = function.df_read_sql_con(table_name_out_acc, "", "main")
                df_acc = df_acc[(df_acc['receipt_date'] >= year_s) & (df_acc['receipt_date'] <= year_e)]
                df_acc = df_acc[(df_acc['material_code'].str.startswith('U'))]
                df_acc = df_acc.fillna("")
                for r in df_acc.itertuples():
                    df.loc[(df['mtrl_code'] == r.material_code) & (df['delivery_date_claim'] == r.receipt_date), 'delivery_date_hst'] = r.receipt_date
                    if r.unit_2 != "kg":
                        df.loc[(df['mtrl_code'] == r.material_code) & (df['delivery_date_claim'] == r.receipt_date), 'sheets_quantity_hst'] = r.quantity_2
                    df.loc[(df['mtrl_code'] == r.material_code) & (df['delivery_date_claim'] == r.receipt_date), 'weight_quantity_hst'] = r.quantity_1
                df = df.fillna("")
                df.replace("None", "", inplace=True)
                df['weight_quantity_claim'].replace('', 0, inplace=True)
                df['weight_quantity_hst'].replace('', 0, inplace=True)
                for r in df.itertuples():
                    if float(r.weight_quantity_claim) != 0:
                        if float(r.weight_quantity_claim) == float(r.weight_quantity_hst):
                            if r.delivery_date_claim == r.delivery_date_hst:
                                df.loc[(df['mtrl_code'] == r.mtrl_code) & (df['delivery_date_claim'] == r.delivery_date_claim), 'claim_check'] = "確認済"
                                df.loc[(df['mtrl_code'] == r.mtrl_code) & (df['delivery_date_claim'] == r.delivery_date_claim), 'processor'] = "SYSTEM"
                                df.loc[(df['mtrl_code'] == r.mtrl_code) & (df['delivery_date_claim'] == r.delivery_date_claim), 'processing_date'] = dt
                            else:
                                df.loc[(df['mtrl_code'] == r.mtrl_code) & (df['delivery_date_claim'] == r.delivery_date_claim), 'claim_check'] = "未確認"
                        else:
                            df.loc[(df['mtrl_code'] == r.mtrl_code) & (df['delivery_date_claim'] == r.delivery_date_claim), 'claim_check'] = "未確認"
                    else:
                        df.loc[(df['mtrl_code'] == r.mtrl_code) & (df['delivery_date_claim'] == r.delivery_date_claim), 'claim_check'] = "未確認"
                # 納品番号付与
                no = "UKS001"
                for i, r in enumerate(df.itertuples()):
                    if i == 0:
                        df.at[i, 'delivery_number'] = no
                    elif 1 <= i <= 8:
                        count = no[3:6]
                        no = "UKS00" + str(int(count) + 1)
                        df.at[i, 'delivery_number'] = no
                    elif i >= 9 or i <= 98:
                        count = no[3:6]
                        no = "UKS0" + str(int(count) + 1)
                        df.at[i, 'delivery_number'] = no
                    elif i >= 99:
                        count = no[3:6]
                        no = "UKS" + str(int(count) + 1)
                        df.at[i, 'delivery_number'] = no
                    else:
                        df.at[i, 'delivery_number'] = None
                # 連番付与
                year = dt.strftime('%Y')[2:4]
                month = dt.strftime('%m')
                order = "NO" + str(year) + str(month)
                df_no = function.df_read_sql_con(table_name, "", "main")
                no_ans = ""
                for r in df.itertuples():
                    if no_ans == "":
                        if df_no is None:
                            df_no_hst = function.df_read_sql_con(table_name_hst, "", "main")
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
                    df.loc[(df['delivery_number'] == r.delivery_number), 'item_no'] = no_ans
                col_l_int = ["sheets_quantity_claim", "weight_quantity_claim", "claim_money", "sheets_quantity_hst",
                             "weight_quantity_hst"]
                col_l_float = ["claim_price_claim", "claim_price_hst"]
                col_l_date = ["delivery_date_claim", "delivery_date_hst"]
                function.df_sql_insert(df, table_name, col_l_ins, col_l_int, col_l_float, col_l_date)
                # 買掛・売掛データ追加
            elif site == "住商メタルワン鋼管":
                df_file = function.df_read_excel_con("DATA", 1, None)
                if df_file is None:
                    mes.delete(0, tk.END)
                    mes.insert(0, "データ取込をキャンセルしました")
                    function.txt_box_val_del(mes, 2000)
                    return
                df_file = df_file.drop(columns=df_file.columns[df_file.columns.get_loc('売上金額') + 1:])
                df_file = df_file.drop(df_file.index[-1])
                num_rows = df_file.shape[0] - 1
                while df_file.iat[num_rows, 0] == "":
                    df_file = df_file.drop(df_file.index[-1])
                    num_rows -= 1
                col = df_file.shape[1]
                col_l_dammy = []
                for i in range(col):
                    col_l_dammy.append("col_" + str(i))
                df_file.columns = col_l_dammy
                col_l_ins = ["item_no", "process_year", "order_number", "mtrl_code", "parts_no",
                             "mtrl_standard", "thickness", "width", "length", "delivery_date_claim",
                             "sheets_quantity_claim", "weight_quantity_claim", "claim_price_claim",
                             "claim_money", "supplier_code", "supplier_name", "location_code",
                             "location_name", "voucher_number", "delivery_date_hst", "sheets_quantity_hst",
                             "weight_quantity_hst", "claim_price_hst", "claim_check", "processor",
                             "processing_date", "site", "delivery_number"]
                df = pd.DataFrame(columns=col_l_ins)
                df['delivery_date_claim'] = pd.to_datetime(df_file['col_0']).dt.date
                df['voucher_number'] = df_file['col_1']
                df['mtrl_standard'] = df_file['col_4']
                df[['thickness', 'width']] = df_file['col_5'].str.split('x', expand=True)
                df['length'] = df_file['col_6']
                df['sheets_quantity_claim'] = df_file['col_7']
                df['weight_quantity_claim'] = df_file['col_8']
                df['claim_price_claim'] = df_file['col_9']
                df['claim_money'] = df_file['col_10']
                df['site'] = site
                df['process_year'] = m_year
                # 材料コード割当
                df_mst = function.df_read_sql_con(table_name_info, "", "main")
                df['thickness'] = df['thickness'].apply(lambda x: str(float(x)) if pd.notnull(x) and x != '' else x)
                df['length'] = df['length'].apply(lambda x: str(float(x)) if pd.notnull(x) and x != '' else x)
                df_mst['thickness'] = df_mst['thickness'].apply(
                    lambda x: str(float(x)) if pd.notnull(x) and x != '' else x)
                df_mst['length'] = df_mst['length'].apply(lambda x: str(float(x)) if pd.notnull(x) and x != '' else x)
                for r in df.itertuples():
                    df_mst_ans = df_mst[
                        (df_mst['pipe_code'] == r.mtrl_standard) & (df_mst['thickness'] == r.thickness) & (df_mst['length'] == r.length)]
                    for row in df_mst_ans.itertuples():
                        df.loc[(df['mtrl_standard'] == r.mtrl_standard) & (df['thickness'] == r.thickness) & (df['length'] == r.length), 'mtrl_code'] = row.mtrl_code  # 材料コード
                        df.loc[(df['mtrl_standard'] == r.mtrl_standard) & (df['thickness'] == r.thickness) & (df['length'] == r.length), 'parts_no'] = row.parts_no  # 部品番号
                        break
                df_mst = function.df_read_sql_con(table_name_mtrl_info, "", "main")
                for r in df_mst.itertuples():
                    ans = df[(df['mtrl_code'] == r.material_code)]
                    if not ans.empty:
                        df.loc[(df['mtrl_code'] == r.material_code), 'supplier_code'] = r.trading_company
                        df.loc[(df['mtrl_code'] == r.material_code), 'supplier_name'] = r.trading_company_name
                        df.loc[(df['mtrl_code'] == r.material_code), 'location_name'] = r.delivery_destination
                        df.loc[(df['mtrl_code'] == r.material_code), 'claim_price_hst'] = r.new_material_price
                # 実績突合
                data = ""
                for r in df_file.itertuples():
                    data = r.col_0
                    break
                ans = calendar.monthrange(int(data[0:4]), int(data[4:6]))[1]
                year_s = datetime.datetime.strptime(str(data[0:4]) + "-" + str(data[4:6]) + "-" + "01","%Y-%m-%d").date()
                year_e = datetime.datetime.strptime(str(data[0:4]) + "-" + str(data[4:6]) + "-" + str(ans),"%Y-%m-%d").date()
                df_acc = function.df_read_sql_con(table_name_out_acc, "", "main")
                df_acc = df_acc[(df_acc['receipt_date'] >= year_s) & (df_acc['receipt_date'] <= year_e)]
                dt = datetime.datetime.now()
                df['thickness'] = df['thickness'].apply(lambda x: str(float(x)) if pd.notnull(x) and x != '' else x)
                df['thickness'] = df['thickness'].str.replace('.0', '', regex=False)
                df['width'] = df['width'].apply(lambda x: str(float(x)) if pd.notnull(x) and x != '' else x)
                df['width'] = df['width'].str.replace('.0', '', regex=False)
                df['length'] = df['length'].apply(lambda x: str(int(float(x))) if pd.notnull(x) and x != '' else x)
                df['size'] = df['thickness'] + "*" + df['width'] + "*" + df['length']
                for r in df_acc.itertuples():
                    size = str(r.size).replace("*ｱｴﾝ", "").replace("(3%)", "")
                    ans = df[(df['size'] == size) & (df['delivery_date_claim'] == r.receipt_date)]
                    if not ans.empty:
                        df.loc[(df['size'] == size) & (df['delivery_date_claim'] == r.receipt_date), 'delivery_date_hst'] = r.receipt_date
                        df.loc[(df['size'] == size) & (df['delivery_date_claim'] == r.receipt_date), 'sheets_quantity_hst'] = r.quantity_2
                        df.loc[(df['size'] == size) & (df['delivery_date_claim'] == r.receipt_date), 'weight_quantity_hst'] = r.quantity_1
                for r in df.itertuples():
                    if float(r.weight_quantity_claim) == float(r.weight_quantity_hst):
                        if r.delivery_date_claim == r.delivery_date_hst:
                            df.loc[(df['size'] == r.size) & (df['delivery_date_claim'] == r.delivery_date_claim), 'claim_check'] = "確認済"
                            df.loc[(df['size'] == r.size) & (df['delivery_date_claim'] == r.delivery_date_claim), 'processor'] = "SYSTEM"
                            df.loc[(df['size'] == r.size) & (df['delivery_date_claim'] == r.delivery_date_claim), 'processing_date'] = dt
                        else:
                            df.loc[(df['size'] == r.size) & (df['delivery_date_claim'] == r.delivery_date_claim), 'claim_check'] = "未確認"
                    else:
                        df.loc[(df['size'] == r.size) & (df['delivery_date_claim'] == r.delivery_date_claim), 'claim_check'] = "未確認"
                df_sum = df.groupby(['mtrl_standard', 'size', 'delivery_date_claim'])[["sheets_quantity_claim", "weight_quantity_claim"]].sum().reset_index()
                for r in df_acc.itertuples():
                    for row in df_sum.itertuples():
                        if r.receipt_date == row.delivery_date_claim and r.size == row.size:
                            if r.quantity_1 == row.weight_quantity_claim:
                                df.loc[(df['size'] == row.size) & (df['delivery_date_claim'] == row.delivery_date_claim) & (df['mtrl_standard'] == row.mtrl_standard), 'claim_check'] = "確認済"
                                df.loc[(df['size'] == row.size) & (df['delivery_date_claim'] == row.delivery_date_claim) & (df['mtrl_standard'] == row.mtrl_standard), 'processor'] = "SYSTEM"
                                df.loc[(df['size'] == row.size) & (df['delivery_date_claim'] == row.delivery_date_claim) & (df['mtrl_standard'] == row.mtrl_standard), 'processing_date'] = dt
                                break
                # 納品番号付与
                no = "MSM001"
                for i, r in enumerate(df.itertuples()):
                    if i == 0:
                        df.at[i, 'delivery_number'] = no
                    elif 1 <= i <= 8:
                        count = no[3:6]
                        no = "MSM00" + str(int(count) + 1)
                        df.at[i, 'delivery_number'] = no
                    elif i >= 9 or i <= 98:
                        count = no[3:6]
                        no = "MSM0" + str(int(count) + 1)
                        df.at[i, 'delivery_number'] = no
                    elif i >= 99:
                        count = no[3:6]
                        no = "MSM" + str(int(count) + 1)
                        df.at[i, 'delivery_number'] = no
                    else:
                        df.at[i, 'delivery_number'] = None
                # 連番付与
                year = dt.strftime('%Y')[2:4]
                month = dt.strftime('%m')
                order = "NO" + str(year) + str(month)
                df_no = function.df_read_sql_con(table_name, "", "main")
                no_ans = ""
                for r in df.itertuples():
                    if no_ans == "":
                        if df_no is None:
                            df_no_hst = function.df_read_sql_con(table_name_hst, "", "main")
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
                    df.loc[(df['delivery_number'] == r.delivery_number), 'item_no'] = no_ans
                df = df.dropna(subset=['voucher_number'])
                col_l_int = ["sheets_quantity_claim", "weight_quantity_claim", "claim_money", "sheets_quantity_hst",
                             "weight_quantity_hst"]
                col_l_float = ["claim_price_claim", "claim_price_hst"]
                col_l_date = ["delivery_date_claim", "delivery_date_hst"]
                function.df_sql_insert(df, table_name, col_l_ins, col_l_int, col_l_float, col_l_date)
                # 買掛・売掛データ追加
            elif site == "メタルワン西日本":
                df_file = function.df_read_excel_con("明細", 3, None)
                if df_file is None:
                    mes.delete(0, tk.END)
                    mes.insert(0, "データ取込をキャンセルしました")
                    function.txt_box_val_del(mes, 2000)
                    return
                df_file = df_file.drop(columns=df_file.columns[df_file.columns.get_loc('金額計') + 1:])
                df_file = df_file.drop(df_file.index[-1])
                num_rows = df_file.shape[0] - 1
                while df_file.iat[num_rows, 0] == "":
                    df_file = df_file.drop(df_file.index[-1])
                    num_rows -= 1
                col = df_file.shape[1]
                col_l_dammy = []
                for i in range(col):
                    col_l_dammy.append('col_' + str(i))
                df_file.columns = col_l_dammy
                col_l_ins = ["item_no", "process_year", "order_number", "mtrl_code", "parts_no",
                             "mtrl_standard", "thickness", "width", "length", "delivery_date_claim",
                             "sheets_quantity_claim", "weight_quantity_claim", "claim_price_claim",
                             "claim_money", "supplier_code", "supplier_name", "location_code", "location_name",
                             "voucher_number", "delivery_date_hst", "sheets_quantity_hst", "weight_quantity_hst",
                             "claim_price_hst", "claim_check", "processor", "processing_date", "site",
                             "delivery_number"]
                df = pd.DataFrame(columns=col_l_ins)
                df['voucher_number'] = df_file['col_0']
                df['delivery_date_claim'] = df_file['col_2']
                df['mtrl_standard'] = df_file['col_3']
                df[['mtrl_standard', 'thickness', 'parts_no']] = df_file['col_3'].str.split(' ', expand=True)
                df[['thickness', 'width', 'length']] = df['thickness'].str.split('X', expand=True)
                df['sheets_quantity_claim'] = df_file['col_4']
                df['weight_quantity_claim'] = df_file['col_5']
                df['claim_price_claim'] = df_file['col_6']
                df['claim_money'] = df_file['col_7']
                df['site'] = site
                df['process_year'] = m_year
                for i, r in enumerate(df.itertuples()):
                    if isinstance(r.delivery_date_claim, datetime.datetime):
                        data = r.delivery_date_claim.date()
                        df.loc[(df['voucher_number'] == r.voucher_number), 'delivery_date_claim'] = data
                    elif type(r.delivery_date_claim) == datetime.datetime:
                        data = r.delivery_date_claim.date()
                        df.loc[(df['voucher_number'] == r.voucher_number), 'delivery_date_claim'] = data
                    elif type(int(r.delivery_date_claim)) == int:
                        data = (datetime.datetime(1899, 12, 30) + datetime.timedelta(r.delivery_date_claim)).strftime('%Y-%m-%d')
                        df.loc[(df['voucher_number'] == r.voucher_number), 'delivery_date_claim'] = data
                    else:
                        df.loc[(df['voucher_number'] == r.voucher_number), 'delivery_date_claim'] = ""
                df['delivery_date_claim'] = pd.to_datetime(df['delivery_date_claim']).dt.date
                # 材料コード割当
                df_mst = function.df_read_sql_con(table_name_mtrl_info, "", "main")
                df_mst['standard'] = df_mst['standard'].str.replace('-H', '', regex=False)
                df_mst['thickness'] = df_mst['thickness'].apply(lambda x: str(float(x)) if pd.notnull(x) and x != '' else x)
                df_mst['width'] = df_mst['width'].apply(lambda x: str(int(float(x))) if pd.notnull(x) and x != '' else x)
                df['thickness'] = df['thickness'].apply(lambda x: str(float(x)) if pd.notnull(x) and x != '' else x)
                df['width'] = df['width'].apply(lambda x: str(int(float(x))) if pd.notnull(x) and x != '' else x)
                for r in df.itertuples():
                    df_mst_ans = df_mst[(df_mst['standard'] == r.mtrl_standard) & (df_mst['thickness'] == r.thickness) & (df_mst['width'] == r.width)]
                    for row in df_mst_ans.itertuples():
                        df.loc[(df['mtrl_standard'] == r.mtrl_standard) & (df['thickness'] == r.thickness) & (df['width'] == r.width), 'mtrl_code'] = row.material_code  # 材料コード
                for r in df_mst.itertuples():
                    ans = df[(df['mtrl_code'] == r.material_code)]
                    if not ans.empty:
                        df.loc[(df['mtrl_code'] == r.material_code), 'supplier_code'] = r.trading_company
                        df.loc[(df['mtrl_code'] == r.material_code), 'supplier_name'] = r.trading_company_name
                        df.loc[(df['mtrl_code'] == r.material_code), 'location_name'] = r.delivery_destination
                        df.loc[(df['mtrl_code'] == r.material_code), 'claim_price_hst'] = r.new_material_price
                # 実績突合
                data = ""
                for r in df.itertuples():
                    data = r.delivery_date_claim
                    break
                df['thickness'] = df['thickness'].str.replace('.0', '', regex=False)
                df['size'] = df['thickness'] + "*" + df['width'] + "*" + df['length']
                ans = calendar.monthrange(data.year, data.month)[1]
                year_s = datetime.datetime.strptime(str(data.year) + "-" + str(data.month) + "-" + "01", "%Y-%m-%d").date()
                year_e = datetime.datetime.strptime(str(data.year) + "-" + str(data.month) + "-" + str(ans), "%Y-%m-%d").date()
                df_acc = function.df_read_sql_con(table_name_out_acc, "", "main")
                df_acc = df_acc[(df_acc['receipt_date'] >= year_s) & (df_acc['receipt_date'] <= year_e)]
                dt = datetime.datetime.now()
                for r in df_acc.itertuples():
                    size = str(r.size).replace("*ｱｴﾝ", "").replace("(3%)", "")
                    ans = df[(df['size'] == size) & (df['delivery_date_claim'] == r.receipt_date)]
                    if not ans.empty:
                        df.loc[(df['size'] == size) & (df['delivery_date_claim'] == r.receipt_date), 'delivery_date_hst'] = r.receipt_date
                        df.loc[(df['size'] == size) & (df['delivery_date_claim'] == r.receipt_date), 'sheets_quantity_hst'] = r.quantity_2
                        df.loc[(df['size'] == size) & (df['delivery_date_claim'] == r.receipt_date), 'weight_quantity_hst'] = r.quantity_1
                for r in df.itertuples():
                    if float(r.weight_quantity_claim) == float(r.weight_quantity_hst):
                        if r.delivery_date_claim == r.delivery_date_hst:
                            df.loc[(df['voucher_number'] == r.voucher_number), 'claim_check'] = "確認済"
                            df.loc[(df['voucher_number'] == r.voucher_number), 'processor'] = "SYSTEM"
                            df.loc[(df['voucher_number'] == r.voucher_number), 'processing_date'] = dt
                        else:
                            df.loc[(df['voucher_number'] == r.voucher_number), 'claim_check'] = "未確認"
                    else:
                        df.loc[(df['voucher_number'] == r.voucher_number), 'claim_check'] = "未確認"
                for r in df_acc.itertuples():
                    df.loc[(df['weight_quantity_claim'] == r.quantity_1) & (df['delivery_date_claim'] == r.receipt_date - datetime.timedelta(days=1)), 'delivery_date_hst'] = r.receipt_date
                    df.loc[(df['weight_quantity_claim'] == r.quantity_1) & (df['delivery_date_claim'] == r.receipt_date - datetime.timedelta(days=1)), 'sheets_quantity_hst'] = r.quantity_2
                    df.loc[(df['weight_quantity_claim'] == r.quantity_1) & (df['delivery_date_claim'] == r.receipt_date - datetime.timedelta(days=1)), 'weight_quantity_hst'] = r.quantity_1
                    df.loc[(df['weight_quantity_claim'] == r.quantity_1) & (df['delivery_date_claim'] == r.receipt_date - datetime.timedelta(days=1)), 'claim_check'] = "確認済"
                    df.loc[(df['weight_quantity_claim'] == r.quantity_1) & (df['delivery_date_claim'] == r.receipt_date - datetime.timedelta(days=1)), 'processor'] = "SYSTEM"
                    df.loc[(df['weight_quantity_claim'] == r.quantity_1) & (df['delivery_date_claim'] == r.receipt_date - datetime.timedelta(days=1)), 'processing_date'] = dt
                # 納品番号付与
                no = "MSSM001"
                for i, r in enumerate(df.itertuples()):
                    if i == 0:
                        df.at[i, 'delivery_number'] = no
                    elif 1 <= i <= 8:
                        count = no[4:7]
                        no = "MSSM00" + str(int(count) + 1)
                        df.at[i, 'delivery_number'] = no
                    elif i >= 9 or i <= 98:
                        count = no[4:7]
                        no = "MSSM0" + str(int(count) + 1)
                        df.at[i, 'delivery_number'] = no
                    elif i >= 99:
                        count = no[4:7]
                        no = "MSSM" + str(int(count) + 1)
                        df.at[i, 'delivery_number'] = no
                    else:
                        df.at[i, 'delivery_number'] = None
                # 連番付与
                year = dt.strftime('%Y')[2:4]
                month = dt.strftime('%m')
                order = "NO" + str(year) + str(month)
                df_no = function.df_read_sql_con(table_name, "", "main")
                no_ans = ""
                for r in df.itertuples():
                    if no_ans == "":
                        if df_no is None:
                            df_no_hst = function.df_read_sql_con(table_name_hst, "", "main")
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
                    df.loc[(df['delivery_number'] == r.delivery_number), 'item_no'] = no_ans
                df = df.dropna(subset=['item_no'])
                col_l_int = ["sheets_quantity_claim", "weight_quantity_claim", "claim_money", "sheets_quantity_hst",
                             "weight_quantity_hst"]
                col_l_float = ["claim_price_claim", "claim_price_hst"]
                col_l_date = ["delivery_date_claim", "delivery_date_hst"]
                function.df_sql_insert(df, table_name, col_l_ins, col_l_int, col_l_float, col_l_date)
                # 買掛・売掛データ追加
            elif site == "マツダ":
                df_file = function.df_read_csv_con(None, None)
                if df_file is None:
                    mes.delete(0, tk.END)
                    mes.insert(0, "データ取込をキャンセルしました")
                    function.txt_box_val_del(mes, 2000)
                    return
                col_l_ins = ["code", "code_name", "year", "month", "material_code", "construction_no",
                             "bat_no", "slip_no", "day", "weight", "dummy_1", "unit_price", "dummy_2",
                             "sales_amount", "dummy_3", "dummy_4", "dummy_5", "tax_district",
                             "registration_number"]
                df_file.columns = col_l_ins
                df_file = df_file[(df_file['code'] == "1423") & (df_file['material_code'] != "")]
                df_file['sales_amount'] = df_file['sales_amount'].str.replace(",", "")
                df_file['weight'] = df_file['weight'].str.replace(",", "").astype('float')
                df_file['unit_price'] = df_file['unit_price'].str.replace(",", "").astype('float')
                df_file['sales_amount'] = df_file['sales_amount'].str.replace(",", "").astype('int')
                df_file = df_file.sort_values(by=["material_code", "day"], ascending=[True, True])
                col_l_ins = ['order_number', 'mtrl_code', 'parts_no', 'mtrl_standard', 'thickness', 'width',
                             'length', 'delivery_date_claim', 'sheets_quantity_claim', 'weight_quantity_claim',
                             'claim_price_claim', 'claim_money', 'site', 'process_year', 'delivery_number',
                             'item_no', 'supplier_code', 'supplier_name', 'location_code', 'location_name',
                             'voucher_number', 'delivery_date_hst', 'sheets_quantity_hst', 'weight_quantity_hst',
                             'claim_price_hst', 'claim_check', 'processor', 'processing_date']
                df = pd.DataFrame(columns=col_l_ins)
                df['mtrl_code'] = df_file['material_code']
                df['voucher_number'] = df_file['slip_no']
                df['sheets_quantity_claim'] = 0
                df['weight_quantity_claim'] = df_file['weight']
                df['claim_price_claim'] = df_file['unit_price']
                df['claim_money'] = df_file['sales_amount']
                df['delivery_date_claim'] = "20" + df_file['day']
                df['delivery_date_claim'] = pd.to_datetime(df['delivery_date_claim'], format='%Y%m%d').dt.date
                df['site'] = site
                df['process_year'] = m_year
                # 材料情報追記
                df_mst = function.df_read_sql_con(table_name_mtrl_info, "", "main")
                for r in df_mst.itertuples():
                    ans = df[(df['mtrl_code'] == r.mtrl_code)]
                    if not ans.empty:
                        df.loc[(df['mtrl_code'] == r.material_code), 'supplier_code'] = r.trading_company
                        df.loc[(df['mtrl_code'] == r.material_code), 'supplier_name'] = r.trading_company_name
                        df.loc[(df['mtrl_code'] == r.material_code), 'location_name'] = r.delivery_destination
                        df.loc[(df['mtrl_code'] == r.material_code), 'parts_no'] = r.parts_no
                        df.loc[(df['mtrl_code'] == r.material_code), 'mtrl_standard'] = r.standard
                        df.loc[(df['mtrl_code'] == r.material_code), 'thickness'] = r.thickness
                        df.loc[(df['mtrl_code'] == r.material_code), 'width'] = r.width
                        df.loc[(df['mtrl_code'] == r.material_code), 'length'] = r.length
                # 実績突合
                data = m_year
                ans = calendar.monthrange(int(data[0:4]), int(data[4:6]))[1]
                year_s = datetime.datetime.strptime(str(data[0:4]) + "-" + str(data[4:6]) + "-" + "01", "%Y-%m-%d").date()
                year_e = datetime.datetime.strptime(str(data[0:4]) + "-" + str(data[4:6]) + "-" + str(ans), "%Y-%m-%d").date()
                dt = datetime.datetime.now()
                df_acc = function.df_read_sql_con(table_name_out_acc, "", "main")
                df_acc = df_acc[(df_acc['receipt_date'] >= year_s) & (df_acc['receipt_date'] <= year_e)]
                for r in df_acc.itertuples():
                    ans = df[(df['mtrl_code'] == r.material_code) & (df['delivery_date_claim'] == r.receipt_date)]
                    if not ans.empty:
                        df.loc[(df['mtrl_code'] == r.material_code) & (df['delivery_date_claim'] == r.receipt_date), 'delivery_date_hst'] = r.receipt_date
                        df.loc[(df['mtrl_code'] == r.material_code) & (df['delivery_date_claim'] == r.receipt_date), 'sheets_quantity_hst'] = r.quantity_2
                        df.loc[(df['mtrl_code'] == r.material_code) & (df['delivery_date_claim'] == r.receipt_date), 'weight_quantity_hst'] = r.quantity_1
                df = df.fillna("")
                df.replace("None", "", inplace=True)
                df['weight_quantity_claim'].replace('', 0, inplace=True)
                df['weight_quantity_hst'].replace('', 0, inplace=True)
                for r in df.itertuples():
                    if float(r.weight_quantity_claim) != 0:
                        if float(r.weight_quantity_claim) == float(r.weight_quantity_hst):
                            if r.delivery_date_claim == r.delivery_date_hst:
                                df.loc[(df['voucher_number'] == r.voucher_number), 'claim_check'] = "確認済"
                                df.loc[(df['voucher_number'] == r.voucher_number), 'processor'] = "SYSTEM"
                                df.loc[(df['voucher_number'] == r.voucher_number), 'processing_date'] = dt
                            else:
                                df.loc[(df['voucher_number'] == r.voucher_number), 'claim_check'] = "未確認"
                        else:
                            df.loc[(df['voucher_number'] == r.voucher_number), 'claim_check'] = "未確認"
                    else:
                        df.loc[(df['voucher_number'] == r.voucher_number), 'claim_check'] = "未確認"
                df_sum = df.groupby(['mtrl_code', 'delivery_date_claim'])[["sheets_quantity_claim", "weight_quantity_claim"]].sum().reset_index()
                for r in df_acc.itertuples():
                    for row in df_sum.itertuples():
                        if r.receipt_date == row.delivery_date_claim and r.material_code == row.mtrl_code:
                            if r.quantity_1 == row.weight_quantity_claim:
                                df.loc[(df['mtrl_code'] == row.mtrl_code) & (df['delivery_date_claim'] == row.delivery_date_claim), 'claim_check'] = "確認済"
                                df.loc[(df['mtrl_code'] == row.mtrl_code) & (df['delivery_date_claim'] == row.delivery_date_claim), 'processor'] = "SYSTEM"
                                df.loc[(df['mtrl_code'] == row.mtrl_code) & (df['delivery_date_claim'] == row.delivery_date_claim), 'processing_date'] = dt
                                break
                # 納品番号付与
                no = "MCK001"
                for i, r in enumerate(df.itertuples()):
                    if i == 0:
                        df.at[i, 'delivery_number'] = no
                    elif 1 <= i <= 8:
                        count = no[3:6]
                        no = "MCK00" + str(int(count) + 1)
                        df.at[i, 'delivery_number'] = no
                    elif i >= 9 or i <= 98:
                        count = no[3:6]
                        no = "MCK0" + str(int(count) + 1)
                        df.at[i, 'delivery_number'] = no
                    elif i >= 99:
                        count = no[3:6]
                        no = "MCK" + str(int(count) + 1)
                        df.at[i, 'delivery_number'] = no
                    else:
                        df.at[i, 'delivery_number'] = None
                # 連番付与
                year = dt.strftime('%Y')[2:4]
                month = dt.strftime('%m')
                order = "NO" + str(year) + str(month)
                df_no = function.df_read_sql_con(table_name, "", "main")
                no_ans = ""
                for r in df.itertuples():
                    if no_ans == "":
                        if df_no is None:
                            df_no_hst = function.df_read_sql_con(table_name_hst, "", "main")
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
                    df.loc[(df['delivery_number'] == r.delivery_number), 'item_no'] = no_ans
                col_l_int = ["sheets_quantity_claim", "weight_quantity_claim", "claim_money", "sheets_quantity_hst",
                             "weight_quantity_hst"]
                col_l_float = ["claim_price_claim", "claim_price_hst"]
                col_l_date = ["delivery_date_claim", "delivery_date_hst"]
                function.df_sql_insert(df, table_name, col_l_ins, col_l_int, col_l_float, col_l_date)
                # 買掛・売掛データ追加
            elif site == "サンキン":
                # 追加
                def btn71_click():
                    for r in tb_l:
                        if r.get() == "":
                            mes_san.delete(0, tk.END)
                            mes_san.insert(0, "未入力項目があります。　　全項目入力してください")
                            function.txt_box_val_del(mes, 2000)
                            return
                    site = tb_l_1[1].get()
                    txt_l = []
                    for r in tb_l:
                        txt_l.append(r.get())
                    col_l_ins = ["order_number", "voucher_number", "mtrl_code", "parts_no", "mtrl_standard",
                                 "thickness", "width", "length", "delivery_date_claim", "sheets_quantity_claim",
                                 "weight_quantity_claim", "claim_price_claim", "supplier_code", "location_code"]
                    new_row = pd.DataFrame(columns=col_l_ins)
                    new_row.loc[len(new_row)] = txt_l
                    col_l_ins = ['order_number', 'mtrl_code', 'parts_no', 'mtrl_standard', 'thickness',
                                 'width', 'length', 'delivery_date_claim', 'sheets_quantity_claim',
                                 'weight_quantity_claim', 'claim_price_claim', 'claim_money', 'site',
                                 'process_year', 'delivery_number', 'item_no', 'supplier_code', 'supplier_name',
                                 'location_code', 'location_name', 'voucher_number', 'delivery_date_hst',
                                 'sheets_quantity_hst', 'weight_quantity_hst', 'claim_price_hst', 'claim_check',
                                 'processor', 'processing_date']
                    df = pd.DataFrame(columns=col_l_ins)
                    df['order_number'] = new_row['order_number']
                    df['voucher_number'] = new_row['voucher_number']
                    df['mtrl_code'] = new_row['mtrl_code']
                    df['parts_no'] = new_row['parts_no']
                    df['mtrl_standard'] = new_row['mtrl_standard']
                    df['thickness'] = new_row['thickness']
                    df['width'] = new_row['width']
                    df['length'] = new_row['length']
                    df['delivery_date_claim'] = pd.to_datetime(new_row['delivery_date_claim']).dt.date
                    df['sheets_quantity_claim'] = new_row['sheets_quantity_claim']
                    df['weight_quantity_claim'] = new_row['weight_quantity_claim'].astype('int')
                    df['claim_price_claim'] = new_row['claim_price_claim'].astype('float')
                    df['supplier_code'] = new_row['supplier_code']
                    df['location_code'] = new_row['location_code']
                    df['claim_money'] = df['weight_quantity_claim'] * df['claim_price_claim']
                    df['claim_money'] = df['claim_money'].apply(
                        lambda x: float(Decimal(x).quantize(Decimal('1'), rounding=ROUND_HALF_UP)))
                    df['site'] = site
                    df['process_year'] = m_year
                    df_mst = function.df_read_sql_con(table_name_mtrl_info, "", "main")
                    for r in df_mst.itertuples():
                        ans = df[(df['mtrl_code'] == r.material_code)]
                        if not ans.empty:
                            df.loc[(df['mtrl_code'] == r.material_code), 'supplier_name'] = r.trading_company_name
                            df.loc[(df['mtrl_code'] == r.material_code), 'claim_price_hst'] = r.new_material_price
                    # 実績突合
                    data = m_year
                    ans = calendar.monthrange(int(data[0:4]), int(data[4:6]))[1]
                    year_s = datetime.datetime.strptime(str(data[0:4]) + "-" + str(data[4:6]) + "-" + "01", "%Y-%m-%d").date()
                    year_e = datetime.datetime.strptime(str(data[0:4]) + "-" + str(data[4:6]) + "-" + str(ans), "%Y-%m-%d").date()
                    dt = datetime.datetime.now()
                    df_acc = function.df_read_sql_con(table_name_out_acc, "", "main")
                    df_acc = df_acc[(df_acc['receipt_date'] >= year_s) & (df_acc['receipt_date'] <= year_e)]
                    for r in df_acc.itertuples():
                        ans = df[(df['mtrl_code'] == r.material_code) & (df['delivery_date_claim'] == r.receipt_date)]
                        if not ans.empty:
                            df.loc[(df['mtrl_code'] == r.material_code) & (df['delivery_date_claim'] == r.receipt_date), 'delivery_date_hst'] = r.receipt_date
                            df.loc[(df['mtrl_code'] == r.material_code) & (df['delivery_date_claim'] == r.receipt_date), 'sheets_quantity_hst'] = r.quantity_2
                            df.loc[(df['mtrl_code'] == r.material_code) & (df['delivery_date_claim'] == r.receipt_date), 'weight_quantity_hst'] = r.quantity_1
                    df = df.fillna("")
                    df.replace("None", "", inplace=True)
                    df['weight_quantity_claim'].replace('', 0, inplace=True)
                    df['weight_quantity_hst'].replace('', 0, inplace=True)
                    for r in df.itertuples():
                        if float(r.weight_quantity_claim) != 0:
                            if float(r.weight_quantity_claim) == float(r.weight_quantity_hst):
                                if r.delivery_date_claim == r.delivery_date_hst:
                                    df.loc[(df['voucher_number'] == r.voucher_number), 'claim_check'] = "確認済"
                                    df.loc[(df['voucher_number'] == r.voucher_number), 'processor'] = "SYSTEM"
                                    df.loc[(df['voucher_number'] == r.voucher_number), 'processing_date'] = dt
                                else:
                                    df.loc[(df['voucher_number'] == r.voucher_number), 'claim_check'] = "未確認"
                            else:
                                df.loc[(df['voucher_number'] == r.voucher_number), 'claim_check'] = "未確認"
                        else:
                            df.loc[(df['voucher_number'] == r.voucher_number), 'claim_check'] = "未確認"
                    df_sum = df.groupby(['mtrl_code', 'delivery_date_claim'])[
                        ["sheets_quantity_claim", "weight_quantity_claim"]].sum().reset_index()
                    for r in df_acc.itertuples():
                        for row in df_sum.itertuples():
                            if r.receipt_date == row.delivery_date_claim and r.material_code == row.mtrl_code:
                                if r.quantity_1 == row.weight_quantity_claim:
                                    df.loc[(df['mtrl_code'] == row.mtrl_code) & (df['delivery_date_claim'] == row.delivery_date_claim), 'claim_check'] = "確認済"
                                    df.loc[(df['mtrl_code'] == row.mtrl_code) & (df['delivery_date_claim'] == row.delivery_date_claim), 'processor'] = "SYSTEM"
                                    df.loc[(df['mtrl_code'] == row.mtrl_code) & (df['delivery_date_claim'] == row.delivery_date_claim), 'processing_date'] = dt
                                    break
                    # 納品番号付与
                    no = "SKK001"
                    for i, r in enumerate(df.itertuples()):
                        if i == 0:
                            df.at[i, 'delivery_number'] = no
                        elif 1 <= i <= 8:
                            count = no[3:6]
                            no = "SKK00" + str(int(count) + 1)
                            df.at[i, 'delivery_number'] = no
                        elif i >= 9 or i <= 98:
                            count = no[3:6]
                            no = "SKK0" + str(int(count) + 1)
                            df.at[i, 'delivery_number'] = no
                        elif i >= 99:
                            count = no[3:6]
                            no = "SKK" + str(int(count) + 1)
                            df.at[i, 'delivery_number'] = no
                        else:
                            df.at[i, 'delivery_number'] = None
                    # 連番付与
                    year = dt.strftime('%Y')[2:4]
                    month = dt.strftime('%m')
                    order = "NO" + str(year) + str(month)
                    df_no = function.df_read_sql_con(table_name, "", "main")
                    no_ans = ""
                    for r in df.itertuples():
                        if no_ans == "":
                            if df_no is None:
                                df_no_hst = function.df_read_sql_con(table_name_hst, "", "main")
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
                        df.loc[(df['delivery_number'] == r.delivery_number), 'item_no'] = no_ans
                    col_l_int = ["sheets_quantity_claim", "weight_quantity_claim", "claim_money", "sheets_quantity_hst",
                                 "weight_quantity_hst"]
                    col_l_float = ["claim_price_claim", "claim_price_hst"]
                    col_l_date = ["delivery_date_claim", "delivery_date_hst"]
                    function.df_sql_insert(df, table_name, col_l_ins, col_l_int, col_l_float, col_l_date)
                    # 買掛・売掛テーブル追加



                    btn6_click()
                    mes.delete(0, tk.END)
                    mes.insert(0, "データ取込完了です_サンキン")
                    san_win.destroy()

                # 情報転記
                def on_select(ev):
                    try:
                        """Treeviewでアイテムが選択された時のコールバック"""
                        # 選択されたアイテムの値を取得
                        item = tree_san.focus()
                        if item == "":
                            return
                        values = tree_san.item(item, "values")
                        values = list(values)
                        tb_3.delete(0, tk.END)
                        tb_3.insert(0, values[0])
                        tb_4.delete(0, tk.END)
                        tb_4.insert(0, values[1])
                        tb_5.delete(0, tk.END)
                        tb_5.insert(0, values[2])
                        tb_6.delete(0, tk.END)
                        tb_6.insert(0, values[3])
                        tb_7.delete(0, tk.END)
                        tb_7.insert(0, values[4])
                        tb_8.delete(0, tk.END)
                        tb_8.insert(0, values[5])
                        tb_13.delete(0, tk.END)
                        tb_13.insert(0, values[6])
                        tb_14.delete(0, tk.END)
                        tb_14.insert(0, values[7])
                        global saved_selection
                        saved_selection = tree_san.selection()
                    except Exception as ex:
                        function.error_proc(ex)

                san_win, san_frm = function.sub_win_generate_main(window, title, __file__)
                col_l_san = ["mtrl_code", "parts_no", "mtrl_standard", "thickness", "width", "length",
                             "supplier_code", "location_code"]
                l_tree_san = ["材料コード", "部品番号", "材質", "板厚", "巾", "長さ", "仕入先コード", "納品場所コード"]
                df = function.df_read_sql_con(table_name_hst, "", "main")
                if df is not None:
                    df = df.drop_duplicates(subset=['mtrl_code'], keep='first')
                    df = df[col_l_san].copy()
                    df = df.fillna("").sort_values('item_no', ascending=False)
                tree_san = function.tk_tree(san_frm, l_tree_san, 10, 10, 400, 1330, None, "S", on_select)
                tb_l = []
                txt_box_l = [san_frm, "注文番号", 15, 10, 420, 90, 30, 15, 100, 420, 100, 30]
                tb_1 = function.txt_box(txt_box_l)
                tb_l.append(tb_1)
                txt_box_l = [san_frm, "伝票番号", 15, 220, 420, 90, 30, 15, 320, 420, 150, 30]
                tb_2 = function.txt_box(txt_box_l)
                tb_l.append(tb_2)
                txt_box_l = [san_frm, "材料コード", 15, 490, 420, 100, 30, 15, 600, 420, 120, 30]
                tb_3 = function.txt_box(txt_box_l)
                tb_l.append(tb_3)
                txt_box_l = [san_frm, "部品番号", 15, 740, 420, 90, 30, 15, 840, 420, 150, 30]
                tb_4 = function.txt_box(txt_box_l)
                tb_l.append(tb_4)
                txt_box_l = [san_frm, "材質", 15, 1010, 420, 60, 30, 15, 1080, 420, 220, 30]
                tb_5 = function.txt_box(txt_box_l)
                tb_l.append(tb_5)
                txt_box_l = [san_frm, "板厚", 15, 10, 460, 60, 30, 15, 80, 460, 70, 30]
                tb_6 = function.txt_box(txt_box_l)
                tb_l.append(tb_6)
                txt_box_l = [san_frm, "巾", 15, 170, 460, 50, 30, 15, 230, 460, 100, 30]
                tb_7 = function.txt_box(txt_box_l)
                tb_l.append(tb_7)
                txt_box_l = [san_frm, "長さ", 15, 350, 460, 60, 30, 15, 420, 460, 100, 30]
                tb_8 = function.txt_box(txt_box_l)
                tb_l.append(tb_8)
                txt_box_l = [san_frm, "納品日", 15, 540, 460, 90, 30, 15, 640, 460, 150, 30]
                tb_9 = function.txt_box(txt_box_l)
                tb_9.bind("<FocusOut>", lambda event: function.check_and_format_date(tb_9, mes_san))
                tb_l.append(tb_9)
                txt_box_l = [san_frm, "枚数", 15, 10, 500, 50, 30, 15, 70, 500, 100, 30]
                tb_10 = function.txt_box(txt_box_l)
                tb_l.append(tb_10)
                txt_box_l = [san_frm, "重量", 15, 190, 500, 50, 30, 15, 250, 500, 100, 30]
                tb_11 = function.txt_box(txt_box_l)
                tb_l.append(tb_11)
                txt_box_l = [san_frm, "単価", 15, 370, 500, 50, 30, 15, 430, 500, 100, 30]
                tb_12 = function.txt_box(txt_box_l)
                tb_l.append(tb_12)
                txt_box_l = [san_frm, "仕入先コード", 15, 550, 500, 120, 30, 15, 680, 500, 100, 30]
                tb_13 = function.txt_box(txt_box_l)
                tb_l.append(tb_13)
                txt_box_l = [san_frm, "納品場所コード", 15, 800, 500, 120, 30, 15, 930, 500, 100, 30]
                tb_14 = function.txt_box(txt_box_l)
                tb_l.append(tb_14)
                sub_btn_71 = ttk.Button(san_frm, text="項目追加", width=100, command=btn71_click)
                sub_btn_71.place(x=1230, y=610, width=80, height=30, anchor=tk.NW)
                mes_san = ttk.Entry(san_frm, font=("", 15))
                mes_san.place(x=20, y=650, width=1300, height=30, anchor=tk.NW)
                mes_san.insert(0, "追加を行いたい明細を入力し「項目追加」を押してください")
            elif site == "その他":
                df_file = function.df_read_csv_con(0, None)
                if df_file is None:
                    mes.delete(0, tk.END)
                    mes.insert(0, "取込処理をキャンセルしました")
                    function.txt_box_val_del(mes, 2000)
                    return
                col_l_ins = ["注文番号", "材料コード", "部品番号", "材質", "板厚", "巾", "長さ", "納品日_請求",
                             "納品枚数_請求", "納品重量_請求", "請求単価_請求", "請求金額", "仕入先コード",
                             "納品場所コード"]
                check_l = []
                for r in df_file.itertuples():
                    check_l.append(r.注文番号)
                    for c in col_l_ins:
                        if getattr(r, c) == "":
                            mes.delete(0, tk.END)
                            mes.insert(0, "取込データ内に空白箇所があります。　　全て入力し取込を行ってください")
                            function.txt_box_val_del(mes, 2000)
                            return
                if len(check_l) != len(set(check_l)):
                    mes.delete(0, tk.END)
                    mes.insert(0, "注文番号に重複が見受けられます。　重複が無いように修正してください")
                    function.txt_box_val_del(mes, 2000)
                    return
                df_file = df_file.applymap(lambda x: x.strip() if isinstance(x, str) else x)
                col_l_ins = ['order_number', 'mtrl_code', 'parts_no', 'mtrl_standard', 'thickness', 'width',
                             'length', 'delivery_date_claim', 'sheets_quantity_claim', 'weight_quantity_claim',
                             'claim_price_claim', 'claim_money', 'site', 'process_year', 'delivery_number',
                             'item_no', 'supplier_code', 'supplier_name', 'location_code', 'location_name',
                             'voucher_number', 'delivery_date_hst', 'sheets_quantity_hst', 'weight_quantity_hst',
                             'claim_price_hst', 'claim_check', 'processor', 'processing_date']
                df = pd.DataFrame(columns=col_l_ins)
                df['order_number'] = df_file['注文番号']
                df['mtrl_code'] = df_file['材料コード']
                df['parts_no'] = df_file['部品番号']
                df['mtrl_standard'] = df_file['材質']
                df['thickness'] = df_file['板厚']
                df['width'] = df_file['巾']
                df['length'] = df_file['長さ']
                df['delivery_date_claim'] = pd.to_datetime(df_file['納品日_請求']).dt.date
                df['sheets_quantity_claim'] = df_file['納品枚数_請求']
                df['weight_quantity_claim'] = df_file['納品重量_請求'].astype('int')
                df['claim_price_claim'] = df_file['請求単価_請求'].astype('float')
                df['claim_money'] = df_file['請求金額']
                df['supplier_code'] = df_file['仕入先コード']
                df['location_code'] = df_file['納品場所コード']
                df['voucher_number'] = df_file['伝票番号']
                df['site'] = site
                df['process_year'] = m_year
                df_mst = function.df_read_sql_con(table_name_mtrl_info, "", "main")
                for r in df_mst.itertuples():
                    ans = df[(df['mtrl_code'] == r.material_code)]
                    if not ans.empty:
                        df.loc[(df['supplier_code'] == r.trading_company), 'supplier_name'] = r.trading_company_name
                # 実績突合_外注
                data = m_year
                ans = calendar.monthrange(int(data[0:4]), int(data[4:6]))[1]
                year_s = datetime.datetime.strptime(str(data[0:4]) + "-" + str(data[4:6]) + "-" + "01", "%Y-%m-%d").date()
                year_e = datetime.datetime.strptime(str(data[0:4]) + "-" + str(data[4:6]) + "-" + str(ans), "%Y-%m-%d").date()
                dt = datetime.datetime.now()
                df_acc = function.df_read_sql_con(table_name_out_acc, "", "main")
                df_acc = df_acc[(df_acc['receipt_date'] >= year_s) & (df_acc['receipt_date'] <= year_e)]
                for r in df_acc.itertuples():
                    ans = df[(df['mtrl_code'] == r.material_code) & (df['delivery_date_claim'] == r.receipt_date)]
                    if not ans.empty:
                        df.loc[(df['mtrl_code'] == r.material_code) & (df['delivery_date_claim'] == r.receipt_date), 'delivery_date_hst'] = r.receipt_date
                        df.loc[(df['mtrl_code'] == r.material_code) & (df['delivery_date_claim'] == r.receipt_date), 'sheets_quantity_hst'] = r.quantity_2
                        df.loc[(df['mtrl_code'] == r.material_code) & (df['delivery_date_claim'] == r.receipt_date), 'weight_quantity_hst'] = r.quantity_1
                df = df.fillna("")
                df.replace("None", "", inplace=True)
                df['weight_quantity_claim'].replace('', 0, inplace=True)
                df['weight_quantity_hst'].replace('', 0, inplace=True)
                for r in df.itertuples():
                    if float(r.weight_quantity_claim) != 0:
                        if float(r.weight_quantity_claim) == float(r.weight_quantity_hst):
                            if r.delivery_date_claim == r.delivery_date_hst:
                                df.loc[(df['voucher_number'] == r.voucher_number), 'claim_check'] = "確認済"
                                df.loc[(df['voucher_number'] == r.voucher_number), 'processor'] = "SYSTEM"
                                df.loc[(df['voucher_number'] == r.voucher_number), 'processing_date'] = dt
                            else:
                                df.loc[(df['voucher_number'] == r.voucher_number), 'claim_check'] = "未確認"
                        else:
                            df.loc[(df['voucher_number'] == r.voucher_number), 'claim_check'] = "未確認"
                    else:
                        df.loc[(df['voucher_number'] == r.voucher_number), 'claim_check'] = "未確認"
                df_sum = df.groupby(['mtrl_code', 'delivery_date_claim'])[["sheets_quantity_claim", "weight_quantity_claim"]].sum().reset_index()
                for r in df_acc.itertuples():
                    for row in df_sum.itertuples():
                        if r.receipt_date == row.delivery_date_claim and r.material_code == row.mtrl_code:
                            if r.quantity_1 == row.weight_quantity_claim:
                                df.loc[(df['mtrl_code'] == row.mtrl_code) & (df['delivery_date_claim'] == row.delivery_date_claim), 'claim_check'] = "確認済"
                                df.loc[(df['mtrl_code'] == row.mtrl_code) & (df['delivery_date_claim'] == row.delivery_date_claim), 'processor'] = "SYSTEM"
                                df.loc[(df['mtrl_code'] == row.mtrl_code) & (df['delivery_date_claim'] == row.delivery_date_claim), 'processing_date'] = dt
                                break
                # 請求突合_SYSTEM
                df_order = function.df_read_sql_con(table_name_order_hst, "", "main")
                df_order = df_order.fillna("")
                data = ""
                for r in df.itertuples():
                    data = str(r.delivery_date_claim).replace("-", "")
                    break
                ans = calendar.monthrange(int(data[0:4]), int(data[4:6]))[1]
                year_s = datetime.datetime.strptime(str(data[0:4]) + "-" + str(data[4:6]) + "-" + "01","%Y-%m-%d").date()
                year_e = datetime.datetime.strptime(str(data[0:4]) + "-" + str(data[4:6]) + "-" + str(ans),"%Y-%m-%d").date()
                dt = datetime.datetime.now()
                df_order = df_order[(df_order['order_id'].str.startswith('alm'))]
                df_order.loc[(df_order['deadline_change'] != ""), 'deadline'] = df_order['deadline_change']
                df_order.loc[(df_order['delivery_date'] != ""), 'deadline'] = df_order['delivery_date']
                df_order.loc[(df_order['quantity_change'] != ""), 'quantity'] = df_order['quantity_change']
                df_order.loc[(df_order['quantity_achievements'] != ""), 'quantity'] = df_order['quantity_achievements']
                df_order['deadline'] = pd.to_datetime(df_order['deadline']).dt.date
                df_order = df_order[(df_order['deadline'] >= year_s) & (df_order['deadline'] <= year_e)]
                for i, r in enumerate(df_order.itertuples()):
                    if str(r.quantity_achievements) != "":
                        df.loc[(df['order_number'] == r.order_no), 'delivery_date_hst'] = r.deadline
                        if r.unit == "枚" or r.unit == "本":
                            df.loc[(df['order_number'] == r.order_no), 'sheets_quantity_hst'] = r.quantity_achievements
                        elif r.unit == "kg":
                            df.loc[(df['order_number'] == r.order_no), 'weight_quantity_claim'] = r.quantity_achievements
                    elif str(r.quantity_change) != "":
                        df.loc[(df['order_number'] == r.order_no), 'delivery_date_hst'] = r.deadline
                        if r.unit == "枚" or r.unit == "本":
                            df.loc[(df['order_number'] == r.order_no), 'sheets_quantity_hst'] = r.quantity_change
                        elif r.unit == "kg":
                            df.loc[(df['order_number'] == r.order_no), 'weight_quantity_claim'] = r.quantity_change
                    else:
                        df.loc[(df['order_number'] == r.order_no), 'delivery_date_hst'] = r.deadline
                        if r.unit == "枚" or r.unit == "本":
                            df.loc[(df['order_number'] == r.order_no), 'sheets_quantity_hst'] = r.quantity
                        elif r.unit == "kg":
                            df.loc[(df['order_number'] == r.order_no), 'weight_quantity_claim'] = r.quantity
                for r in df.itertuples():
                    if isinstance(r.sheets_quantity_claim, float):
                        if isinstance(r.sheets_quantity_hst, float):
                            if float(r.sheets_quantity_claim) == float(r.sheets_quantity_hst):
                                df.loc[(df['order_number'] == r.order_number), 'claim_check'] = "確認済"
                                df.loc[(df['order_number'] == r.order_number), 'processor'] = "SYSTEM"
                                df.loc[(df['order_number'] == r.order_number), 'processing_date'] = dt
                            else:
                                df.loc[(df['order_number'] == r.order_number), 'claim_check'] = "未確認"
                        else:
                            df.loc[(df['order_number'] == r.order_number), 'claim_check'] = "未確認"
                    else:
                        df.loc[(df['order_number'] == r.order_number), 'claim_check'] = "未確認"
                # 納品番号付与
                no = "OTH000001"
                for i, r in enumerate(df.itertuples()):
                    if i == 0:
                        df.at[i, 'delivery_number'] = no
                    elif 1 <= i <= 8:
                        count = no[3:9]
                        no = "OTH00000" + str(int(count) + 1)
                        df.at[i, 'delivery_number'] = no
                    elif i >= 9 or i <= 98:
                        count = no[3:9]
                        no = "OTH0000" + str(int(count) + 1)
                        df.at[i, 'delivery_number'] = no
                    elif i >= 99 or i <= 998:
                        count = no[3:9]
                        no = "OTH000" + str(int(count) + 1)
                        df.at[i, 'delivery_number'] = no
                    elif i >= 999 or i <= 9998:
                        count = no[3:9]
                        no = "OTH00" + str(int(count) + 1)
                        df.at[i, 'delivery_number'] = no
                    elif i >= 9999 or i <= 99998:
                        count = no[3:9]
                        no = "OTH0" + str(int(count) + 1)
                        df.at[i, 'delivery_number'] = no
                    else:
                        count = no[3:9]
                        no = "OTH" + str(int(count) + 1)
                        df.at[i, 'delivery_number'] = no
                # 連番付与
                year = dt.strftime('%Y')[2:4]
                month = dt.strftime('%m')
                order = "NO" + str(year) + str(month)
                df_no = function.df_read_sql_con(table_name, "", "main")
                no_ans = ""
                for r in df.itertuples():
                    if no_ans == "":
                        if df_no is None:
                            df_no_hst = function.df_read_sql_con(table_name_hst, "", "main")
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
                    df.loc[(df['delivery_number'] == r.delivery_number), 'item_no'] = no_ans
                col_l_int = ["sheets_quantity_claim", "weight_quantity_claim", "claim_money", "sheets_quantity_hst",
                             "weight_quantity_hst"]
                col_l_float = ["claim_price_claim", "claim_price_hst"]
                col_l_date = ["delivery_date_claim", "delivery_date_hst"]
                function.df_sql_insert(df, table_name, col_l_ins, col_l_int, col_l_float, col_l_date)
                # 買掛・売掛データ追加
            elif site == "マツダスチール":
                mes.delete(0, tk.END)
                mes.insert(0, "未実装")
                return
            else:
                mes.delete(0, tk.END)
                mes.insert(0, "ALLまたは存在しないサイトではデータ取込は出来ません")
                return
            btn6_click()
            mes.delete(0, tk.END)
            mes.insert(0, "データ取込完了です_" + site)
        except Exception as ex:
            function.error_proc(ex)

    # サイト選択
    def btn6_click():
        try:
            site = tb_l_1[1].get()
            year = tb_l_1[0].get()
            df = function.df_read_sql_con(table_name, "", "main")
            if df is None:
                tree.delete(*tree.get_children())
                return
            text_d = {'site': site, 'process_year': year}
            if site == "伊藤忠丸紅鉄鋼" or site == "ユニプレス_カヤ" or site == "ユニプレス_井口" or site == "ユニプレス_サンテック":
                df = function.df_search(df, text_d, None, None, None, None)
            elif site == "住商メタルワン鋼管" or site == "メタルワン西日本" or site == "マツダ" or site == "サンキン":
                df = function.df_search(df, text_d, None, None, None, None)
            elif site == "その他" or site == "マツダスチール":
                df = function.df_search(df, text_d, None, None, None, None)
            elif site == "ALL":
                pass
            else:
                ck_5.deselect()
                mes.delete(0, tk.END)
                mes.insert(0, "存在しないサイト、または空白では一覧は表示されません")
                function.txt_box_val_del(mes, 2000)
                return
            df = df[col_l].copy()
            df['sheets_quantity_claim'] = df['sheets_quantity_claim'].fillna(0).astype('float').astype('int').astype('str')
            df['weight_quantity_claim'] = df['weight_quantity_claim'].fillna(0).astype('float').astype('int').astype('str')
            df['sheets_quantity_hst'] = df['sheets_quantity_hst'].fillna(0).astype('float').astype('int').astype('str')
            df['weight_quantity_hst'] = df['weight_quantity_hst'].fillna(0).astype('float').astype('int').astype('str')
            df['claim_price_claim'] = df['claim_price_claim'].fillna(0).astype('float').astype('str')
            df['claim_price_hst'] = df['claim_price_hst'].fillna(0).astype('float').astype('str')
            df = df.fillna("").sort_values('item_no', ascending=True)
            tree.delete(*tree.get_children())
            i = 0
            for r in df.itertuples(index=False):
                tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                tree.tag_configure(i, background="#FFFFFF")
                if i & 1:
                    tree.tag_configure(i, background="#CCFFFF")
                if float(r.claim_price_claim) != float(r.claim_price_hst):
                    tree.tag_configure(i, background="#FFF3A4")
                elif int(float(r.claim_price_claim)) == 0:
                    tree.tag_configure(i, background="#FFF3A4")
                elif int(float(r.claim_price_hst)) == 0:
                    tree.tag_configure(i, background="#FFF3A4")
                if str(r.claim_check) == "未確認":
                    tree.tag_configure(i, background="#FFA5E1")
                i = i + 1
            ck_5.deselect()
        except Exception as ex:
            function.error_proc(ex)

    # 突合確認完了
    def btn7_click():
        try:
            mes.delete(0, tk.END)
            mes.insert(0, "確認登録処理中です")
            item = tree.focus()
            if item == "":
                mes.delete(0, tk.END)
                mes.insert(0, "項目が選択されていません")
                function.txt_box_val_del(mes, 2000)
                return
            values = tree.item(item, "values")
            values = list(values)
            val = values[0]
            login_name, name, dt = function.user_data_get()
            text_l = []
            if bln_5.get():
                text_l.append("確認済")
            else:
                text_l.append("未確認")
            text_l.append(login_name)
            text_l.append(dt)
            col_l_up = ['claim_check', 'processor', 'processing_date']
            col_l_int = []
            col_l_float = []
            col_l_date = []
            col_l_where = {"item_no": 1}
            val_l_where = [val]
            function.tb_sql_update(table_name, col_l_up, col_l_int, col_l_float, col_l_date, col_l_where,
                                   val_l_where, text_l)
            btn6_click()
            mes.delete(0, tk.END)
            mes.insert(0, "確認登録処理完了です")
            function.txt_box_val_del(mes, 2000)
        except Exception as ex:
            function.error_proc(ex)

    # 買掛データ確認
    def btn8_click():

        # 買掛データ修正
        def btn81_click(ev):

            # 修正登録
            def fix_start(fixes_text_l):
                try:
                    mes_po.delete(0, tk.END)
                    mes_po.insert(0, "修正処理中です_買掛データ")
                    text_l = []
                    for r in fixes_text_l:
                        text_l.append(r.get())
                    item = tree_po.focus()
                    values = tree_po.item(item, "values")
                    values = list(values)
                    user_id, name, dt = function.user_data_get()
                    col_l_up = []
                    for i, v in enumerate(col_l_po):
                        if i == 0:
                            continue
                        else:
                            col_l_up.append(v)
                    col_l_int = []
                    col_l_float = []
                    col_l_date = []
                    col_l_where = {"item_no": 1}
                    val_l_where = [values[0]]
                    text_l = text_l + [user_id, dt]
                    function.tb_sql_update(table_name_po, col_l_up, col_l_int, col_l_float, col_l_date,
                                           col_l_where, val_l_where, text_l)
                    df = function.df_read_sql_con(table_name, "", "main")
                    df_po = function.df_read_sql_con(table_name_po, "", "main")
                    df_po['site'] = ""
                    df_po['process_year'] = ""
                    for i, r in enumerate(df.itertuples()):
                        ans = df_po[(df_po['item_no'] == r.item_no)]
                        if not ans.empty:
                            df_po.loc[df_po['item_no'] == r.item_no, 'site'] = str(r.site)
                            df_po.loc[df_po['item_no'] == r.item_no, 'process_year'] = str(r.process_year)
                    site = tb_l_1[1].get()
                    year = tb_l_1[0].get()
                    text_d = {'site': site, 'process_year': year}
                    if site == "伊藤忠丸紅鉄鋼" or site == "ユニプレス_カヤ" or site == "ユニプレス_井口" or site == "ユニプレス_サンテック":
                        df_po = function.df_search(df_po, text_d, None, None, None, None)
                    elif site == "住商メタルワン鋼管" or site == "メタルワン西日本" or site == "マツダ" or site == "サンキン":
                        df_po = function.df_search(df_po, text_d, None, None, None, None)
                    elif site == "その他" or site == "マツダスチール":
                        df_po = function.df_search(df_po, text_d, None, None, None, None)
                    elif site == "ALL":
                        pass
                    function.tk_tree_display(tree_po, df_po, None)
                    if saved_selection:
                        tree_po.selection_add(saved_selection)
                        tree_po.focus(saved_selection)
                        tree_po.selection_set(saved_selection)
                    mes_po.delete(0, tk.END)
                    mes_po.insert(0, "修正処理が完了しました_買掛データ")
                    function.txt_box_val_del(mes_po, 2000)
                except Exception as ex:
                    function.error_proc(ex)

            global saved_selection
            saved_selection = tree_po.selection()
            first_val_del = 0
            list_global = False
            win_global = False
            btn_name_l = ["修正"]
            btn_l = [fix_start]
            time_text_no_l = []
            function.fixes_win(window, title, tree_po, first_val_del, list_global, win_global, l_tree_po,
                               btn_name_l, btn_l, time_text_no_l)

        po_win, po_frm = function.sub_win_generate_main(window, title, __file__)
        df = function.df_read_sql_con(table_name, "", "main")
        df_po = function.df_read_sql_con(table_name_po, "", "main")
        if df_po is not None:
            df_po['site'] = ""
            df_po['process_year'] = ""
            for i, r in enumerate(df.itertuples()):
                ans = df_po[(df_po['item_no'] == r.item_no)]
                if not ans.empty:
                    df_po.loc[df_po['item_no'] == r.item_no, 'site'] = str(r.site)
                    df_po.loc[df_po['item_no'] == r.item_no, 'process_year'] = str(r.process_year)
            site = tb_l_1[1].get()
            year = tb_l_1[0].get()
            text_d = {'site': site, 'process_year': year}
            if site == "伊藤忠丸紅鉄鋼" or site == "ユニプレス_カヤ" or site == "ユニプレス_井口" or site == "ユニプレス_サンテック":
                df_po = function.df_search(df_po, text_d, None, None, None, None)
            elif site == "住商メタルワン鋼管" or site == "メタルワン西日本" or site == "マツダ" or site == "サンキン":
                df_po = function.df_search(df_po, text_d, None, None, None, None)
            elif site == "その他" or site == "マツダスチール":
                df_po = function.df_search(df_po, text_d, None, None, None, None)
            elif site == "ALL":
                pass
            df_po = df_po[col_l_po].copy()
            df_po = df_po.fillna("").sort_values('item_no', ascending=True)
        tree_po = function.tk_tree(po_frm, l_tree_po, 10, 10, 630, 1330, df_po, "D", btn81_click)
        mes_po = ttk.Entry(po_frm, font=("", 15))
        mes_po.place(x=20, y=650, width=1300, height=30, anchor=tk.NW)

    # 売掛データ確認
    def btn9_click():

        # 売掛データ修正
        def btn91_click(ev):

            # 修正登録
            def fix_start(fixes_text_l):
                try:
                    mes_ar.delete(0, tk.END)
                    mes_ar.insert(0, "修正処理中です_売掛データ")
                    text_l = []
                    for r in fixes_text_l:
                        text_l.append(r.get())
                    item = tree_ar.focus()
                    values = tree_ar.item(item, "values")
                    values = list(values)
                    user_id, name, dt = function.user_data_get()
                    col_l_up = []
                    for i, v in enumerate(col_l_ar):
                        if i == 0:
                            continue
                        else:
                            col_l_up.append(v)
                    col_l_int = []
                    col_l_float = []
                    col_l_date = []
                    col_l_where = {"item_no": 1}
                    val_l_where = [values[0]]
                    text_l = text_l + [user_id, dt]
                    function.tb_sql_update(table_name_ar, col_l_up, col_l_int, col_l_float, col_l_date,
                                           col_l_where, val_l_where, text_l)
                    df = function.df_read_sql_con(table_name, "", "main")
                    df_ar = function.df_read_sql_con(table_name_ar, "", "main")
                    df_ar['site'] = ""
                    df_ar['process_year'] = ""
                    for i, r in enumerate(df.itertuples()):
                        ans = df_ar[(df_ar['item_no'] == r.item_no)]
                        if not ans.empty:
                            df_ar.loc[df_ar['item_no'] == r.item_no, 'site'] = str(r.site)
                            df_ar.loc[df_ar['item_no'] == r.item_no, 'process_year'] = str(r.process_year)
                    site = tb_l_1[1].get()
                    year = tb_l_1[0].get()
                    text_d = {'site': site, 'process_year': year}
                    if site == "2:伊藤忠丸紅鉄鋼" or site == "6:ユニプレス_カヤ" or site == "7:ユニプレス_井口" or site == "8:ユニプレス_サンテック":
                        df_ar = function.df_search(df_ar, text_d, None, None, None, None)
                    elif site == "3:住商メタルワン鋼管" or site == "4:メタルワン西日本" or site == "9:マツダ" or site == "10:サンキン":
                        df_ar = function.df_search(df_ar, text_d, None, None, None, None)
                    elif site == "99:その他" or site == "12:マツダスチール" or site == "11:ワイテック" or site == "5:ユニプレス":
                        df_ar = function.df_search(df_ar, text_d, None, None, None, None)
                    elif site == "1:ALL":
                        pass
                    function.tk_tree_display(tree_ar, df_ar, None)
                    if saved_selection:
                        tree_ar.selection_add(saved_selection)
                        tree_ar.focus(saved_selection)
                        tree_ar.selection_set(saved_selection)
                    mes_ar.delete(0, tk.END)
                    mes_ar.insert(0, "修正処理が完了しました_売掛データ")
                    function.txt_box_val_del(mes_ar, 2000)
                except Exception as ex:
                    function.error_proc(ex)

            global saved_selection
            saved_selection = tree_ar.selection()
            first_val_del = 0
            list_global = False
            win_global = False
            btn_name_l = ["修正"]
            btn_l = [fix_start]
            time_text_no_l = []
            function.fixes_win(window, title, tree_ar, first_val_del, list_global, win_global, l_tree_ar,
                               btn_name_l, btn_l, time_text_no_l)

        ar_win, ar_frm = function.sub_win_generate_main(window, title, __file__)
        df = function.df_read_sql_con(table_name, "", "main")
        df_ar = function.df_read_sql_con(table_name_ar, "", "main")
        if df_ar is not None:
            df_ar['site'] = ""
            df_ar['process_year'] = ""
            for i, r in enumerate(df.itertuples()):
                ans = df_ar[(df_ar['item_no'] == r.item_no)]
                if not ans.empty:
                    df_ar.loc[df_ar['item_no'] == r.item_no, 'site'] = str(r.site)
                    df_ar.loc[df_ar['item_no'] == r.item_no, 'process_year'] = str(r.process_year)
            site = tb_l_1[1].get()
            year = tb_l_1[0].get()
            text_d = {'site': site, 'process_year': year}
            if site == "伊藤忠丸紅鉄鋼" or site == "ユニプレス_カヤ" or site == "ユニプレス_井口" or site == "ユニプレス_サンテック":
                df_ar = function.df_search(df_ar, text_d, None, None, None, None)
            elif site == "住商メタルワン鋼管" or site == "メタルワン西日本" or site == "マツダ" or site == "サンキン":
                df_ar = function.df_search(df_ar, text_d, None, None, None, None)
            elif site == "その他" or site == "マツダスチール":
                df_ar = function.df_search(df_ar, text_d, None, None, None, None)
            elif site == "ALL":
                pass
            df_ar = df_ar[col_l_ar].copy()
            df_ar = df_ar.fillna("").sort_values('item_no', ascending=True)
        tree_ar = function.tk_tree(ar_frm, l_tree_ar, 10, 10, 630, 1330, df_ar, "D", btn91_click)
        mes_ar = ttk.Entry(ar_frm, font=("", 15))
        mes_ar.place(x=20, y=650, width=1300, height=30, anchor=tk.NW)

    # 選択確認済
    def btn10_click():
        try:
            txt = "選択されている内容を一括確認済にしますが、よろしいですか？"
            Answer1 = messagebox.askyesno("確認", txt)
            if Answer1 is False:
                mes.delete(0, tk.END)
                mes.insert(0, "処理キャンセルしました")
                function.txt_box_val_del(mes, 2000)
                return
            mes.delete(0, tk.END)
            mes.insert(0, "一括確認処理中です")
            login_name, name, dt = function.user_data_get()
            col_l_up = ["claim_check", "processor", "processing_date"]
            col_l_int = []
            col_l_float = []
            col_l_date = []
            col_l_where = {"item_no": 1}
            text_l = ["確認済", login_name, dt]
            selected_items = tree.selection()
            for item in selected_items:
                values = tree.item(item, "values")
                val_l_where = [list(values)[0]]
                function.tb_sql_update(table_name, col_l_up, col_l_int, col_l_float, col_l_date, col_l_where,
                                       val_l_where, text_l)
            btn6_click()
            mes.delete(0, tk.END)
            mes.insert(0, "一括確認処理完了です")
            function.txt_box_val_del(mes, 2000)
        except Exception as ex:
            function.error_proc(ex)

    # その他取込みフォーマット出力
    def btn11_click():
        try:
            mes.delete(0, tk.END)
            mes.insert(0, "取込用CSVファイルの出力処理中です")
            col_l_out = ["注文番号", "材料コード", "部品番号", "材質", "板厚", "巾", "長さ", "納品日_請求",
                         "納品枚数_請求", "納品重量_請求", "請求単価_請求", "請求金額", "仕入先コード",
                         "納品場所コード", "伝票番号"]
            df = pd.DataFrame(columns=col_l_out)
            function.csv_output(df, col_l_out, "請求内容突合データ")
            mes.delete(0, tk.END)
            mes.insert(0, "取込用CSVファイルの出力を完了しました")
            function.txt_box_val_del(mes, 2000)
        except Exception as ex:
            function.error_proc(ex)

    table_name = "t_price.mtrl_claim_str"  # テスト用テーブル選択中
    table_name_hst = "t_price.mtrl_claim_str_hst"  # テスト用テーブル選択中
    table_name_po = "t_price.mtrl_claim_str_po"
    table_name_hst_po = "t_price.mtrl_claim_str_po_hst"
    table_name_ar = "t_price.mtrl_claim_str_ar"
    table_name_hst_ar = "t_price.mtrl_claim_str_ar_hst"
    table_name_info = "m_basic_unit.mtrl_claim_info_kics------------------------------"
    table_name_info_po = "m_basic_unit.mtrl_claim_info_str_po"
    table_name_info_ar = "m_basic_unit.mtrl_claim_info_str_ar"
    table_name_mtrl_info = "m_basic_unit.material_information"
    table_name_order_hst = "t_material_order.order_hst"
    table_name_out_acc = "t_achievements.outsourcing_material_acceptance"
    col_l = ["item_no", "process_year", "order_number", "mtrl_code", "parts_no", "mtrl_standard",
             "thickness", "width", "length", "delivery_date_claim", "sheets_quantity_claim",
             "weight_quantity_claim", "claim_price_claim", "claim_money", "supplier_code", "supplier_name",
             "location_code", "location_name", "voucher_number", "delivery_number", "delivery_date_hst",
             "sheets_quantity_hst", "weight_quantity_hst", "claim_price_hst", "claim_check", "site"]
    col_l_po = ["item_no", "fcompanyid", "finvcno", "flineno", "fsupplier", "fpaytocd", "fpaydept", "fitemno",
                "fitemln", "fwhcd", "finvcdte", "finvcqty", "finvcprc", "finvcamt", "fprocesscostamt",
                "fmaterialcostamt", "fpurchasecostamt", "fpaycomamt", "fciamt", "fequipmentdprctionamt",
                "fcurr", "fchargetyp", "faptyp", "fapbilltyp", "ffreetaxflg", "flmrecordedflg",
                "fnotaccountingflg", "forigtrndte", "fnote", "fpurdept", "fprocesscostprc",
                "fmaterialcostprc", "fpurchasecostprc", "fpaycomprc", "fcicostprc"]
    col_l_ar = ["item_no", "fcompanyid", "finvcno", "farinvclineno", "fcustcd", "fbilltocd", "fshiptocd",
                "fdestination", "finvcdte", "forgsalesdte", "fprevmnthaccflg", "fshipdate", "fplnsalesdte",
                "fslsdept", "fbilldept", "fcurr", "fnote", "fartyp", "farbilltyp", "fbillcondcd", "fcustitem",
                "fprdcd", "fitemno", "fitemdesc", "finvcqty", "fprcsprc", "fmtrlprc", "fcgdsupprc", "fsspartprc",
                "fdepprc", "finvcprc", "fprcsamt", "fmtrlamt", "fcgdsupamt", "fsspartamt", "fspfixdamt",
                "fdepamt", "finvcamt", "fplnapply", "fworkno", "fm2dono", "fnotaccflg", "fnottaxflg",
                "fmcslipno", "fklodrclass", "faccptedflg", "fspfixdflg", "finprdcd"]
    sub_win, sub_frm = function.sub_win_generate_main(window, title, __file__)
    l_tree = ["項目No", "処理年月", "注文番号", "材料コード", "部品番号", "材質", "板厚", "巾", "長さ",
              "納品日_請求", "納品枚数_請求", "納品重量_請求", "請求単価_請求", "請求金額", "仕入先コード",
              "仕入先名", "納品場所コード", "納品場所名", "伝票番号", "納品番号", "納品日_実績", "納品枚数_実績",
              "納品重量_実績", "請求単価_実績", "内容確認状況", "サイト"]
    l_tree_po = ["項目No", "会社ID", "納品書No", "行No", "仕入先", "支払先", "支払部門", "品目No", "品目No正式名称",
                 "納入在庫場所", "取引日", "納品書数量", "納品書単価", "納品書金額", "加工費金額", "材料費金額",
                 "購入品費金額", "有償社給費金額", "CI額", "要具償却費金額", "通貨コード", "振替タイプ", "買掛タイプ",
                 "買掛取引タイプ", "不課税ﾌﾗｸﾞ", "前月計上ﾌﾗｸﾞ", "経理計上対象外ﾌﾗｸﾞ", "元取引日", "備考", "購買部門",
                 "加工費単価", "材料費単価", "購入品費単価", "有償支給費単価", "CI単価"]
    l_tree_ar = ["項目No", "会社ID", "売掛納品書No", "行No", "顧客", "請求先", "出荷先", "届け先", "取引日",
                 "元売上日", "前月計上F", "出荷日", "検収予定日", "営業部門", "請求部門", "通貨", "備考", "売掛タイプ",
                 "売掛取引タイプ", "請求基準", "客先品目No", "製品コード", "品目No", "品目記述", "数量", "加工費単価",
                 "材料費単価", "有償部品費単価", "自給部品費単価", "償却費単価", "合計単価", "加工費金額", "材料費金額",
                 "有償部品費金額", "自給部品費金額", "特単固定費金額", "償却費金額", "合計金額", "計区", "工事番号",
                 "納品番号", "経理計上対象外", "不課税", "マツダ伝票No", "受注明細区分", "未検収", "特単固定費フラグ",
                 "社内製品コード"]
    tree = function.tk_tree(sub_frm, l_tree, 10, 50, 480, 1330, None, "D", btn3_click)
    tb_l_1 = []
    txt_box_l = [sub_frm, "処理年月", 15, 10, 10, 80, 30, 15, 100, 10, 100, 30]
    tb_1 = function.txt_box(txt_box_l)
    date = datetime.date.today()
    year = date.year
    month = date.month
    day = date.day
    date_entry = datetime.date(int(year), int(month), int(day))
    one_months_ago = date_entry - datetime.timedelta(days=1 * 30)
    one_months_ago = one_months_ago.strftime("%Y%m")
    tb_1.delete(0, tk.END)
    tb_1.insert(0, one_months_ago)
    tb_l_1.append(tb_1)
    txt_l = ["ALL", "マツダスチール", "伊藤忠丸紅鉄鋼", "ユニプレス_カヤ", "ユニプレス_井口", "ユニプレス_サンテック",
             "住商メタルワン鋼管", "メタルワン西日本", "マツダ", "サンキン", "その他"]
    list_box_l = [sub_frm, "メーカー", 15, 220, 10, 70, 30, 15, 300, 10, 220, 30, txt_l, lambda event: btn6_click(),
                  None]
    ct_2, cb_2 = function.list_box(list_box_l)
    tb_l_1.append(cb_2)
    sub_btn1 = ttk.Button(sub_frm, text="登録処理", width=100, command=btn1_click)
    sub_btn1.place(x=1220, y=610, width=100, height=30, anchor=tk.NW)
    sub_btn2 = ttk.Button(sub_frm, text="データ取込", width=100, command=btn5_click)
    sub_btn2.place(x=1220, y=10, width=100, height=30, anchor=tk.NW)
    sub_btn3 = ttk.Button(sub_frm, text="内容削除", width=100, command=btn4_click)
    sub_btn3.place(x=20, y=610, width=100, height=30, anchor=tk.NW)
    sub_btn4 = ttk.Button(sub_frm, text="内容追加", width=100, command=btn2_click)
    sub_btn4.place(x=20, y=570, width=100, height=30, anchor=tk.NW)
    bln_5 = tk.BooleanVar(master=sub_frm)
    ck_5 = tk.Checkbutton(sub_frm, text='内容確認済', variable=bln_5, font=("", 15), command=btn7_click)
    ck_5.place(x=20, y=530, width=150, height=30, anchor=tk.NW)
    sub_btn6 = ttk.Button(sub_frm, text="買掛データ参照", width=100, command=btn8_click)
    sub_btn6.place(x=1100, y=570, width=100, height=30, anchor=tk.NW)
    sub_btn7 = ttk.Button(sub_frm, text="売掛データ参照", width=100, command=btn9_click)
    sub_btn7.place(x=1220, y=570, width=100, height=30, anchor=tk.NW)
    sub_btn8 = ttk.Button(sub_frm, text="選択確認済", width=100, command=btn10_click)
    sub_btn8.place(x=140, y=570, width=100, height=30, anchor=tk.NW)
    sub_btn9 = ttk.Button(sub_frm, text="取込用CSVファイル", width=100, command=btn11_click)
    sub_btn9.place(x=1100, y=10, width=100, height=30, anchor=tk.NW)
    mes = ttk.Entry(sub_frm, font=("", 15))
    mes.place(x=20, y=650, width=1300, height=30, anchor=tk.NW)
