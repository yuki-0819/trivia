import os
import io
import datetime
from dateutil.relativedelta import relativedelta
import tkinter
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
from tkinter import font
import tkinter.filedialog as filedialog
import tkinter.simpledialog as simpledialog
import getpass
import socket
from decimal import Decimal, ROUND_HALF_UP, ROUND_HALF_EVEN

import psycopg2
from psycopg2 import extras
import openpyxl
import pandas
import pandas as pd
import numpy
from sqlalchemy import create_engine, text
from sqlalchemy.orm.session import sessionmaker
from sqlalchemy.pool import NullPool

from program import p_db_conn


def open():
    # DB接続
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y, engine_kp01_a = p_db_conn.open()

    # インポート
    def btn1_click():
        try:
            IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
            open_file = tkinter.filedialog.askopenfilename(initialfile="", initialdir=IDir, title="ファイル選択", filetypes=[("XLSXファイル", "*.xlsx")])
            if len(open_file) == 0:
                return
            try:
                df_file = pandas.read_excel(open_file, sheet_name='明細 ', header=2, engine='openpyxl').fillna("")
            except Exception as ex:
                messagebox.showinfo("エラー", "インポート中にエラーが発生しました。\n取込に選択したデータを確認してください。\n(" + str(ex) + ")")
                return
            df_file = df_file.drop(df_file.index[-1])
            r = df_file.shape[1]
            for i in range(r):
                df_file.columns.values[i] = "col_" + str(i)
            df_file["col_11"] = df_file["col_11"].astype(int)
            col_l = ["supplier_code", "delivery_number", "material_code", "thickness", "width", "length", "parts_no",
                     "parts_no_colour", "parts_no_procedure", "receipt_date", "adjustment_money", "warehousing_number",
                     "warehousing_weight", "ws", "billing_address", "payment_destination", "ms_destination",
                     "new_material_price", "provision_division", "shipping_price", "coil_no", "order_no_1",
                     "klx_construction_no", "registration_date_1", "mill_symbol", "order_no_2", "remarks", "order_quantity",
                     "order_deadline", "processor", "registration_date_2", "content_check"]
            df_mst = pandas.read_sql(sql=text('SELECT * FROM m_code.material_information_itou'), con=engine.connect())
            df_hst = pandas.read_sql(sql=text('SELECT * FROM t_material_order.order_hst_nnitoku'), con=engine.connect()).fillna("")
            df = pandas.DataFrame(columns=col_l)
            df['order_no_1'] = df_file['col_1']
            df['material_code'] = df_file['col_4']
            df['warehousing_number'] = df_file['col_10']
            df['receipt_date'] = pandas.to_datetime(df_file['col_11'], origin='1899-12-30', unit='D').dt.date
            df['warehousing_weight'] = df_file['col_13']
            df['new_material_price'] = df_file['col_14']
            for row in df_mst.itertuples():
                df.loc[(df['material_code'] == row.material_code), 'supplier_code'] = row.supplier_code
                df.loc[(df['material_code'] == row.material_code), 'parts_no'] = row.parts_no
                df.loc[(df['material_code'] == row.material_code), 'thickness'] = row.thickness
                df.loc[(df['material_code'] == row.material_code), 'width'] = row.width
                df.loc[(df['material_code'] == row.material_code), 'length'] = row.length
                df.loc[(df['material_code'] == row.material_code), 'ws'] = row.ws
                df.loc[(df['material_code'] == row.material_code), 'billing_address'] = row.billing_address
                df.loc[(df['material_code'] == row.material_code), 'payment_destination'] = row.payment_destination
                #df.loc[(df['material_code'] == row.material_code), 'new_material_price'] = row.new_material_price
                df.loc[(df['material_code'] == row.material_code), 'provision_division'] = row.provision_division
                df.loc[(df['material_code'] == row.material_code), 'klx_construction_no'] = row.klx_construction_no
            q_chang = ""
            d_chang = ""
            for row in df_hst.itertuples():
                if row.quantity_change != "":
                    q_chang = row.quantity_change
                else:
                    q_chang = row.quantity
                df.loc[(df['order_no_1'] == row.order_number), 'order_quantity'] = q_chang
                if row.deadline_change != "":
                    d_chang = row.deadline_change
                else:
                    d_chang = row.deadline_1
                df.loc[(df['order_no_1'] == row.order_number), 'order_deadline'] = d_chang
            no = "I001"
            for i, r in enumerate(df.itertuples()):
                df.loc[(df['order_no_1'] == r.order_no_1), 'delivery_number'] = no
                no = no[1:4]
                if int(no) <= 8:
                    no = int(no) + 1
                    no = "I00" + str(no)
                elif int(no) <= 98:
                    no = int(no) + 1
                    no = "I0" + str(no)
                else:
                    no = int(no) + 1
                    no = "I" + str(no)
            df = df.fillna("")
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            table_name = "t_price.material_claim_itou_str"
            sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
            for r in df.itertuples():
                ans_l = []
                for c in col_l:
                    if c == "thickness" or c == "width" or c == "length" or c == "adjustment_money" or c == "new_material_price" or c == "shipping_price" or c == "order_quantity":
                        if getattr(r, c) != "":
                            ans_l.append(float(getattr(r, c)))
                        else:
                            ans_l.append(None)
                    elif c == "receipt_date" or c == "registration_date_1":
                        if getattr(r, c) != "":
                            ans_l.append(getattr(r, c))
                        else:
                            ans_l.append(None)
                    elif c == "processor" or c == "registration_date_2":
                        ans_l.append(None)
                    elif c == "content_check":
                        ans_l.append(int(0))
                    else:
                        ans_l.append(str(getattr(r, c)))
                Cur.execute(sql, ans_l)
            PGDB.commit()
            Cur.close()
            PGDB.close()
            df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_itou_str'), con=engine.connect())
            df = df.fillna("").sort_values('delivery_number', ascending=True)
            tree.delete(*tree.get_children())
            i = 0
            for r in df.itertuples(index=False):
                tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                if i & 1:
                    tree.tag_configure(i, background="#CCFFFF")
                i = i + 1
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 処理開始
    def btn2_click():
        try:
            df_master = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_itou_str'), con=engine.connect()).fillna("")
            if df_master.empty:
                messagebox.showinfo("エラー", "処理を行うデータがありません。")
                return
            df_ans = df_master[(df_master['content_check'] == int(0))]
            if not df_ans.empty:
                messagebox.showinfo("エラー", "確認できていない内容があります。\n全ての項目に「確認済」のチェックをつけて実行してください")
                return
            IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
            day = str(datetime.date.today())
            Save_file1 = tkinter.filedialog.asksaveasfilename(initialfile=day, initialdir=IDir, title="保存箇所選択",
                                                              filetypes=[("XLSXファイル", "*.xlsx")])
            if len(Save_file1) == 0:
                return
            # 買掛データ生成
            col_l_1 = ["FCOMPANYID", "FINVCNO", "FLINENO", "FSUPPLIER", "FPAYTOCD", "FPAYDEPT", "FITEMNO", "FITEMLN", "FWHCD",
                       "FINVCDTE", "FINVCQTY", "FINVCPRC", "FINVCAMT", "FPROCESSCOSTAMT", "FMATERIALCOSTAMT", "FPURCHASECOSTAMT",
                       "FPAYCOMAMT", "FCIAMT", "FEQUIPMENTDPRCTIONAMT", "FCURR", "FCHARGETYP", "FAPTYP", "FAPBILLTYP",
                       "FFREETAXFLG", "FLMRECORDEDFLG", "FNOTACCOUNTINGFLG", "FORIGTRNDTE", "FNOTE", "FPURDEPT",
                       "FPROCESSCOSTPRC", "FMATERIALCOSTPRC", "FPURCHASECOSTPRC", "FPAYCOMPRC", "FCICOSTPRC"]
            col_l_2 = ["会社ID", "納品書No", "行No", "仕入先", "支払先", "支払部門", "品目No", "品目No正式名称", "納入在庫場所", "取引日",
                       "納品書数量", "納品書単価", "納品書金額", "加工費金額", "材料費金額", "購入品費金額", "有償社給費金額", "CI額",
                       "要具償却費金額", "通貨コード", "振替タイプ", "買掛タイプ", "買掛取引タイプ", "不課税ﾌﾗｸﾞ", "前月計上ﾌﾗｸﾞ",
                       "経理計上対象外ﾌﾗｸﾞ", "元取引日", "備考", "購買部門", "加工費単価", "材料費単価", "購入品費単価", "有償支給費単価",
                       "CI単価"]
            col_l_3 = ["(必須項目)", "(任意項目)", "(任意項目)", "(必須項目)", "(必須項目)", "(必須項目)", "(任意項目)", "(任意項目)",
                       "(任意項目)", "(必須項目)", "(必須項目)", "(必須項目)", "(必須項目)", "(任意項目)", "(任意項目)", "(任意項目)",
                       "(任意項目)", "(任意項目)", "(任意項目)", "(必須項目)", "(必須項目)", "(必須項目)", "(必須項目)", "(任意項目)",
                       "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(必須項目)", "(任意項目)", "(任意項目)", "(任意項目)",
                       "(任意項目)", "(任意項目)"]
            df = pandas.DataFrame(columns=col_l_1)
            df_master['date'] = pd.to_datetime(df_master['receipt_date'], format='%Y%m%d')
            df_master['day'] = df_master['date'].dt.strftime('%Y/%m/%d')
            df_master.drop(columns=['date'], inplace=True)
            df_master['warehousing_weight'] = df_master['warehousing_weight'].astype(float)
            df_master['new_material_price'] = df_master['new_material_price'].astype(float)
            df_master['total'] = df_master['warehousing_weight'] * df_master['new_material_price']
            df_master['total'] = df_master['total'].map(lambda x: int(Decimal(str(x)).quantize(Decimal('0'), rounding=ROUND_HALF_UP)))
            df["FITEMLN"] = df_master["material_code"]  # 材料コード
            df["FINVCDTE"] = df_master["day"]  # 日付
            df["FINVCQTY"] = df_master["warehousing_weight"]  # 納品重量
            df["FINVCPRC"] = df_master["new_material_price"]  # 材料単価
            df["FINVCAMT"] = df_master["total"]  # 請求金額
            df["FMATERIALCOSTAMT"] = df_master["total"]  # 請求金額
            df["FNOTE"] = "/"
            df_info = pandas.read_sql(sql=text('SELECT * FROM m_code.material_information_str'), con=engine.connect())
            for r in df_info.itertuples():
                df_check = df[(df['FITEMLN'] == r.material_code)]
                if df_check.empty:
                    continue
                df.loc[(df['FITEMLN'] == r.material_code), 'FCOMPANYID'] = r.company_id  # 会社ID
                df.loc[(df['FITEMLN'] == r.material_code), 'FSUPPLIER'] = r.purchase_po  # 仕入先
                df.loc[(df['FITEMLN'] == r.material_code), 'FPAYTOCD'] = r.payment_po  # 支払先
                df.loc[(df['FITEMLN'] == r.material_code), 'FPAYDEPT'] = r.payment_department_po  # 支払部門
                df.loc[(df['FITEMLN'] == r.material_code), 'FCURR'] = r.currency  # 通貨コード
                df.loc[(df['FITEMLN'] == r.material_code), 'FCHARGETYP'] = r.transfer_type_po  # 振替タイプ
                df.loc[(df['FITEMLN'] == r.material_code), 'FAPTYP'] = r.accounts_payable_po  # 買掛タイプ
                df.loc[(df['FITEMLN'] == r.material_code), 'FAPBILLTYP'] = r.transaction_type_po  # 買掛取引タイプ
                df.loc[(df['FITEMLN'] == r.material_code), 'FPURDEPT'] = r.department  # 購買部門
                df.loc[(df['FITEMLN'] == r.material_code), 'FMATERIALCOSTPRC'] = r.unit_price_po  # 材料単価
            wb = openpyxl.Workbook()
            ws = wb.worksheets[0]
            for i, c in enumerate(col_l_1):
                ws.cell(row=1, column=1 + i).value = c
            for i, c in enumerate(col_l_2):
                ws.cell(row=2, column=1 + i).value = c
            for i, c in enumerate(col_l_3):
                ws.cell(row=3, column=1 + i).value = c
            array = df.values.tolist()
            for y, row in enumerate(array):
                for x, cell in enumerate(row):
                    ws.cell(row=4 + y, column=1 + x, value=array[y][x])
            Save = Save_file1 + "_KLX_POINVCF_1202.xlsx"
            wb.save(Save)
            wb.close()
            # df.to_csv(Save_file1 + "_3309.csv", index=False, encoding='cp932')
            # 売掛データ生成
            col_l_1 = ["FCOMPANYID", "FINVCNO", "FARINVCLINENO", "FCUSTCD", "FBILLTOCD", "FSHIPTOCD", "FDESTINATION",
                       "FINVCDTE", "FORGSALESDTE", "FPREVMNTHACCFLG", "FSHIPDATE", "FPLNSALESDTE", "FSLSDEPT", "FBILLDEPT",
                       "FCURR", "FNOTE", "FARTYP", "FARBILLTYP", "FBILLCONDCD", "FCUSTITEM", "FPRDCD", "FITEMNO", "FITEMDESC",
                       "FINVCQTY", "FPRCSPRC", "FMTRLPRC", "FCGDSUPPRC", "FSSPARTPRC", "FDEPPRC", "FINVCPRC", "FPRCSAMT",
                       "FMTRLAMT", "FCGDSUPAMT", "FSSPARTAMT", "FSPFIXDAMT", "FDEPAMT", "FINVCAMT", "FPLNAPPLY", "FWORKNO",
                       "FM2DONO", "FNOTACCFLG", "FNOTTAXFLG", "FMCSLIPNO", "FKLODRCLASS", "FACCPTEDFLG", "FSPFIXDFLG"]
            col_l_2 = ["会社ID", "売掛納品書No", "行No", "顧客", "請求先", "出荷先", "届け先", "取引日", "元売上日", "前月計上F", "出荷日",
                       "検収予定日", "営業部門", "請求部門", "通貨", "備考", "売掛タイプ", "売掛取引タイプ", "請求基準", "客先品目No",
                       "製品コード", "品目No", "品目記述", "数量", "加工費単価", "材料費単価", "有償部品費単価", "自給部品費単価",
                       "償却費単価", "合計単価", "加工費金額", "材料費金額", "有償部品費金額", "自給部品費金額", "特単固定費金額", "償却費金額",
                       "合計金額", "計区", "工事番号", "納品番号", "経理計上対象外", "不課税", "マツダ伝票No", "受注明細区分", "未検収",
                       "特単固定費フラグ"]
            col_l_3 = ["(必須項目)", "(任意項目)", "(任意項目)", "(必須項目)", "(必須項目)", "(任意項目)", "(任意項目)", "(必須項目)",
                       "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(必須項目)", "(任意項目)", "(必須項目)", "(任意項目)",
                       "(必須項目)", "(必須項目)", "(必須項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)",
                       "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)",
                       "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)",
                       "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)"]
            df = pandas.DataFrame(columns=col_l_1)
            df_master['date'] = pd.to_datetime(df_master['receipt_date'], format='%Y%m%d')
            df_master['day'] = df_master['date'].dt.strftime('%Y/%m/%d')
            df_master.drop(columns=['date'], inplace=True)
            df["FINVCDTE"] = df_master["day"]  # 日付
            df["FITEMDESC"] = df_master["material_code"]  # 材料コード
            df["FINVCQTY"] = df_master["warehousing_weight"]  # 納品重量
            df['FM2DONO'] = df_master['delivery_number']  # 納品番号
            for r in df_info.itertuples():
                df_check = df[(df['FITEMDESC'] == r.material_code)]
                if df_check.empty:
                    continue
                df.loc[(df['FITEMDESC'] == r.material_code), 'FCOMPANYID'] = r.company_id  # 会社ID
                df.loc[(df['FITEMDESC'] == r.material_code), 'FMTRLPRC'] = r.unit_price_ar  # 払出単価
                df.loc[(df['FITEMDESC'] == r.material_code), 'FINVCPRC'] = r.unit_price_ar  # 合計単価
                df.loc[(df['FITEMDESC'] == r.material_code), 'FCUSTCD'] = r.client_ar  # 顧客コード
                df.loc[(df['FITEMDESC'] == r.material_code), 'FBILLTOCD'] = r.billing_address_ar  # 請求先
                df.loc[(df['FITEMDESC'] == r.material_code), 'FSLSDEPT'] = r.department  # 営業部門
                df.loc[(df['FITEMDESC'] == r.material_code), 'FCURR'] = r.currency  # 通貨
                df.loc[(df['FITEMDESC'] == r.material_code), 'FARTYP'] = r.accounts_receivable_ar  # 売掛タイプ
                df.loc[(df['FITEMDESC'] == r.material_code), 'FARBILLTYP'] = r.transaction_type_ar  # 売掛取引タイプ
                df.loc[(df['FITEMDESC'] == r.material_code), 'FBILLCONDCD'] = r.claim_standard_ar  # 請求基準
                df.loc[(df['FITEMDESC'] == r.material_code), 'FWORKNO'] = r.construction_no_ar  # 工事番号
            df["FMTRLAMT"] = df["FMTRLPRC"] * df['FINVCQTY']  # 材料費金額
            df['FMTRLAMT'] = df['FMTRLAMT'].map(lambda x: int(Decimal(str(x)).quantize(Decimal('0'), rounding=ROUND_HALF_UP)))
            df["FINVCAMT"] = df["FMTRLPRC"] * df['FINVCQTY']  # 合計金額
            df['FINVCAMT'] = df['FINVCAMT'].map(lambda x: int(Decimal(str(x)).quantize(Decimal('0'), rounding=ROUND_HALF_UP)))
            wb = openpyxl.Workbook()
            ws = wb.worksheets[0]
            for i, c in enumerate(col_l_1):
                ws.cell(row=1, column=1 + i).value = c
            for i, c in enumerate(col_l_2):
                ws.cell(row=2, column=1 + i).value = c
            for i, c in enumerate(col_l_3):
                ws.cell(row=3, column=1 + i).value = c
            array = df.values.tolist()
            for y, row in enumerate(array):
                for x, cell in enumerate(row):
                    ws.cell(row=4 + y, column=1 + x, value=array[y][x])
            Save = Save_file1 + "_KLX_ARINVCF_1202.xlsx"
            wb.save(Save)
            wb.close()
            # hstへデータ移行
            df = df_master[["supplier_code", "delivery_number", "material_code", "thickness", "width", "length", "parts_no",
                            "parts_no_colour", "parts_no_procedure", "receipt_date", "adjustment_money", "warehousing_number",
                            "warehousing_weight", "ws", "billing_address", "payment_destination", "ms_destination",
                            "new_material_price", "provision_division", "shipping_price", "coil_no", "order_no_1",
                            "klx_construction_no", "registration_date_1", "mill_symbol", "order_no_2", "remarks", "processor",
                            "registration_date_2"]].copy()
            col_l = ["supplier_code", "delivery_number", "material_code", "thickness", "width", "length", "parts_no",
                     "parts_no_colour", "parts_no_procedure", "receipt_date", "adjustment_money", "warehousing_number",
                     "warehousing_weight", "ws", "billing_address", "payment_destination", "ms_destination",
                     "new_material_price", "provision_division", "shipping_price", "coil_no", "order_no_1",
                     "klx_construction_no", "registration_date_1", "mill_symbol", "order_no_2", "remarks", "processor",
                     "registration_date_2"]
            table_name = "t_price.material_claim_itou_hst_str"
            sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            for r in df.itertuples():
                ans_l = []
                for c in col_l:
                    if c == "thickness" or c == "width" or c == "length" or c == "adjustment_money" or c == "new_material_price" or c == "shipping_price":
                        if getattr(r, c) != "":
                            ans_l.append(float(getattr(r, c)))
                        else:
                            ans_l.append(None)
                    elif c == "receipt_date" or c == "registration_date_1":
                        if getattr(r, c) != "":
                            ans_l.append(getattr(r, c))
                        else:
                            ans_l.append(None)
                    else:
                        ans_l.append(getattr(r, c))
                Cur.execute(sql, ans_l)
            Cur.execute("delete from t_price.material_claim_itou_str;")
            PGDB.commit()
            Cur.close()
            PGDB.close()
            tree.delete(*tree.get_children())
            messagebox.showinfo("完了", "処理完了")
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 内容削除
    def btn3_click():
        try:
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            Cur.execute("delete from t_price.material_claim_itou_str;")
            PGDB.commit()
            Cur.close()
            PGDB.close()
            for i, r in enumerate(tb_l):
                r.delete(0, tk.END)
            tree.delete(*tree.get_children())
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 修正
    def btn4_click():
        try:
            df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_itou_str'), con=engine.connect())
            if df.empty:
                return
            item = tree.focus()
            values = tree.item(item, "values")
            values = list(values)
            id = values[0]
            col_l = ["supplier_code", "delivery_number", "material_code", "thickness", "width", "length", "parts_no",
                     "parts_no_colour", "parts_no_procedure", "receipt_date", "adjustment_money", "warehousing_number",
                     "warehousing_weight", "ws", "billing_address", "payment_destination", "ms_destination",
                     "new_material_price", "provision_division", "shipping_price", "coil_no", "order_no_1",
                     "klx_construction_no", "registration_date_1", "mill_symbol", "order_no_2", "remarks", "order_quantity",
                     "order_deadline", "processor", "registration_date_2", "content_check"]
            login_name = getpass.getuser()
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            try:
                for i, r in enumerate(tb_l):
                    if col_l[i] == "thickness" or col_l[i] == "width" or col_l[i] == "length" or col_l[i] == "adjustment_money" or col_l[i] == "new_material_price" or col_l[i] == "shipping_price" or col_l[i] == "order_quantity":
                        if r.get() != "":
                            Cur.execute(f'update t_price.material_claim_itou_str set {col_l[i]} = %s where id = %s;', (float(r.get()), id,))
                            continue
                        else:
                            Cur.execute(f'update t_price.material_claim_itou_str set {col_l[i]} = %s where id = %s;', (None, id,))
                            continue
                    elif col_l[i] == "registration_date_1":
                        if r.get() != "":
                            Cur.execute(f'update t_price.material_claim_itou_str set {col_l[i]} = %s where id = %s;', (r.get(), id,))
                            continue
                        else:
                            Cur.execute(f'update t_price.material_claim_itou_str set {col_l[i]} = %s where id = %s;', (None, id,))
                            continue
                    elif col_l[i] == "processor":
                        Cur.execute(f'update t_price.material_claim_itou_str set {col_l[i]} = %s where id = %s;', (login_name, id,))
                    elif col_l[i] == "registration_date_2":
                        Cur.execute(f'update t_price.material_claim_itou_str set {col_l[i]} = %s where id = %s;',(datetime.datetime.now(), id,))
                    else:
                        Cur.execute(f'update t_price.material_claim_itou_str set {col_l[i]} = %s where id = %s;', (r.get(), id,))
                PGDB.commit()
            except Exception as ex:
                Cur.close()
                PGDB.close()
                messagebox.showinfo("エラー", "修正中にエラーが発生しました。\n修正内容を確認してください。\n" + str(ex))
                return
            if bln1.get() is True:
                ans = 1
            if bln1.get() is False:
                ans = 0
            Cur.execute(f'update t_price.material_claim_itou_str set content_check = %s where id = %s;', (int(ans), (id,)))
            PGDB.commit()
            Cur.close()
            PGDB.close()
            df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_itou_str'), con=engine.connect())
            df = df.sort_values(by=["delivery_number"], ascending=[True]).fillna("")
            tree.delete(*tree.get_children())
            i = 0
            for r in df.itertuples(index=False):
                tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                if i & 1:
                    tree.tag_configure(i, background="#CCFFFF")
                i = i + 1
            for i, r in enumerate(tb_l):
                r.delete(0, tk.END)
            ck_1.deselect()
            if saved_selection:
                tree.selection_add(saved_selection)
                tree.focus(saved_selection)
                tree.selection_set(saved_selection)
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 情報転記
    def on_select(ev):
        try:
            """Treeviewでアイテムが選択された時のコールバック"""
            # 選択されたアイテムの値を取得
            item = tree.focus()
            if item == "":
                return
            values = tree.item(item, "values")
            values = list(values)
            del values[0]
            # 値をテキストボックスにセット
            for i, r in enumerate(tb_l):
                r.delete(0, tk.END)
                r.insert(0, values[i])
            if int(values[31]) == 0:
                ck_1.deselect()
            else:
                ck_1.select()
            global saved_selection
            saved_selection = tree.selection()
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    def click_close():
        sub_win_2.destroy()
        sub_win_3.destroy()

    # 確認画面
    sub_win_2 = tkinter.Tk()
    sub_win_2.title("請求書突合確認_伊藤忠丸紅鉄鋼")
    sub_win_2.geometry("1350x700")
    sub_frm_2 = ttk.Frame(sub_win_2)
    sub_frm_2.place(x=0, y=0, width=1350, height=700)
    l_tree = ["ID", "仕入先CD", "納品番号", "材料CD", "厚", "巾", "長さ", "部品番号", "部品番号_色", "部品番号_手順", "入庫日", "調整金",
              "入庫枚数", "入庫重量", "ワークセンタ", "請求先", "払出先", "MS搬入先", "新材単価", "支給区分", "運送単価", "コイルNo.",
              "注文No.", "KLX工事No", "登録日", "ミル記号", "オーダーNo.", "備考", "注文・変更数量", "注文・変更納期", "処理者", "処理日",
              "内容確認"]
    tree = ttk.Treeview(sub_win_2)
    l_tree_c = 0
    for r in l_tree:
        l_tree_c += 1
    tree["columns"] = (", ".join([f"{i}" for i in range(l_tree_c)]))
    tree["show"] = "headings"
    i = 0
    for r in l_tree:
        tree.heading(i, text=r)
        tree.column(i, width=100)
        i += 1
    tree.place(x=10, y=50, height=600, width=1330, )
    scroll = tkinter.Scrollbar(tree, orient=tkinter.VERTICAL, command=tree.yview)
    scroll.pack(side=tkinter.RIGHT, fill="y")
    tree["yscrollcommand"] = scroll.set
    scroll2 = tkinter.Scrollbar(tree, orient=tkinter.HORIZONTAL, command=tree.xview)
    scroll2.pack(side=tkinter.BOTTOM, fill="x")
    tree["xscrollcommand"] = scroll2.set
    # ツリーでアイテムが選択されたときにon_select関数を呼び出すように設定
    tree.bind("<<TreeviewSelect>>", on_select)
    sub_win_2.columnconfigure(0, weight=1)
    sub_win_2.rowconfigure(0, weight=1)
    sub_frm_2.columnconfigure(1, weight=1)
    sub_btn1 = ttk.Button(sub_frm_2, text="インポート", width=100, command=btn1_click)
    sub_btn1.place(x=1240, y=10, width=80, height=30, anchor=tkinter.NW)
    sub_btn2 = ttk.Button(sub_frm_2, text="処理開始", width=100, command=btn2_click)
    sub_btn2.place(x=1140, y=650, width=80, height=30, anchor=tkinter.NW)
    sub_btn3 = ttk.Button(sub_frm_2, text="内容削除", width=100, command=btn3_click)
    sub_btn3.place(x=1240, y=650, width=80, height=30, anchor=tkinter.NW)
    df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_itou_str'), con=engine.connect())
    df = df.fillna("").sort_values('id', ascending=True)
    tree.delete(*tree.get_children())
    i = 0
    for r in df.itertuples(index=False):
        tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
        if i & 1:
            tree.tag_configure(i, background="#CCFFFF")
        i = i + 1
    # 修正入力画面
    tb_l = []
    lb_l_1 = ["仕入先CD", "納品番号", "材料CD", "厚", "巾", "長さ", "部品番号", "部品番号_色", "部品番号_手順", "入庫日", "調整金",
              "入庫枚数", "入庫重量", "ワークセンタ", "請求先", "払出先", "MS搬入先"]
    lb_l_2 = ["新材単価", "支給区分", "運送単価", "コイルNo.", "注文No.", "KLX工事No", "登録日", "ミル記号", "オーダーNo.", "備考",
              "注文・変更数量", "注文・変更納期", "処理者", "処理日"]
    sub_win_3 = tkinter.Tk()
    sub_win_3.title("請求書突合編集_伊藤忠丸紅鉄鋼")
    sub_win_3.geometry("1350x700")
    sub_frm_3 = ttk.Frame(sub_win_3)
    sub_frm_3.place(x=0, y=0, width=1350, height=700)
    y = 0
    for i1 in lb_l_1:
        lb_1 = ttk.Label(sub_frm_3, text=i1, font=("", 15))
        lb_1.place(x=10, y=10 + y, width=150, height=30, anchor=tkinter.NW)
        tb_1 = ttk.Entry(sub_frm_3, font=("", 15))
        tb_1.place(x=160, y=10 + y, width=200, height=30, anchor=tkinter.NW)
        tb_l.append(tb_1)
        y += 40
    y = 0
    for i2 in lb_l_2:
        lb_2 = ttk.Label(sub_frm_3, text=i2, font=("", 15))
        lb_2.place(x=400, y=10 + y, width=150, height=30, anchor=tkinter.NW)
        tb_2 = ttk.Entry(sub_frm_3, font=("", 15))
        tb_2.place(x=560, y=10 + y, width=200, height=30, anchor=tkinter.NW)
        tb_l.append(tb_2)
        y += 40
    bln1 = tkinter.BooleanVar(master=sub_frm_3)
    ck_1 = tkinter.Checkbutton(sub_win_3, text='確認済', variable=bln1, font=("", 15), command=btn4_click)
    ck_1.place(x=1200, y=650, width=100, height=30, anchor=tkinter.NW)
    sub_win_3.columnconfigure(0, weight=1)
    sub_win_3.rowconfigure(0, weight=1)
    sub_frm_3.columnconfigure(1, weight=1)
    # 最大化ボタンを無効にする
    sub_win_2.resizable(False, False)
    sub_win_3.resizable(False, False)
    sub_win_2.protocol("WM_DELETE_WINDOW", click_close)
    sub_win_3.protocol("WM_DELETE_WINDOW", click_close)
    sub_win_2.mainloop()
    sub_win_3.mainloop()
