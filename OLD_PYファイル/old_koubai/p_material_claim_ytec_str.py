import os
import io
import datetime
import tkinter
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
from tkinter import font
import tkinter.filedialog as filedialog
import tkinter.simpledialog as simpledialog
import getpass
import socket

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
            open_file = tkinter.filedialog.askopenfilename(initialfile="", initialdir=IDir, title="ファイル選択",
                                                           filetypes=[("XLSXファイル", "*.xlsx")])
            if len(open_file) == 0:
                return
            try:
                df_file = pandas.read_excel(open_file, sheet_name='import', header=0, engine='openpyxl',
                                            dtype={0: str, 1: str, 2: str, 3: str, 4: str, 12: str}).fillna("")
            except Exception as ex:
                messagebox.showinfo("エラー", "インポート中にエラーが発生しました。\n取込に選択したデータを確認してください。\n(" + str(ex) + ")")
                return
            #df_file = df_file.drop(df_file.index[-1])
            df_file.columns = ["data_kinds", "parts_number", "purchase_day", "slip_no", "trader_code", "provision_quantity",
                               "material_price", "taking_out_price", "warehousing_number", "thickness", "width", "length",
                               "input_day"]
            df_hst = pandas.read_sql(sql=text('SELECT * FROM t_material_order.order_hst_tmk'), con=engine.connect()).fillna("")
            df_hst['parts_no'] = df_hst['parts_no'].str.slice(0, 11)
            col_l = ["data_kinds", "parts_number", "purchase_day", "slip_no", "trader_code", "provision_quantity",
                     "material_price", "taking_out_price", "warehousing_number", "thickness", "width", "length", "input_day",
                     "processor", "registration_date", "content_check", "delivery_record", "material_code", "registration_price"]
            df = pandas.DataFrame(columns=col_l)
            df['data_kinds'] = df_file['data_kinds']
            df['parts_number'] = df_file['parts_number']
            df['purchase_day'] = pandas.to_datetime(df_file['purchase_day'], format='%Y%m%d').dt.date
            df['slip_no'] = df_file['slip_no']
            df['trader_code'] = df_file['trader_code']
            df['provision_quantity'] = df_file["provision_quantity"].astype(int)
            df['material_price'] = df_file["material_price"].astype(float)
            df['taking_out_price'] = df_file["taking_out_price"].astype(int)
            df['warehousing_number'] = df_file["warehousing_number"].astype(int)
            df['thickness'] = df_file["thickness"].astype(float)
            df['width'] = df_file["width"].astype(float)
            df['length'] = df_file["length"].astype(float)
            df['input_day'] = df_file['input_day']
            df['content_check'] = int(0)
            today = datetime.date.today()
            first_day = (today.replace(day=1) - datetime.timedelta(days=1)).replace(day=1)
            last_day = today.replace(day=1) - datetime.timedelta(days=1)
            df_hst = df_hst[(df_hst['deadline'] >= first_day) & (df_hst['deadline'] <= last_day)]
            for row in df_hst.itertuples():
                df.loc[(df['parts_number'] == row.parts_no) & (df['purchase_day'] == row.deadline), 'delivery_record'] = int(float(row.delivery_record))
                df.loc[(df['parts_number'] == row.parts_no) & (df['purchase_day'] == row.deadline), 'material_code'] = str(row.material_cd)
            df_mst = pandas.read_sql(sql=text('SELECT * FROM m_code.material_information_str'), con=engine.connect())
            for row in df_mst.itertuples():
                df_check = df[(df['material_code'] == row.material_code)]
                if df_check.empty:
                    continue
                df.loc[(df['material_code'] == row.material_code), 'registration_price'] = float(row.unit_price_po)
            df = df.fillna("")
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            table_name = "t_price.material_claim_ytec"
            Cur.execute("delete from t_price.material_claim_ytec;")
            PGDB.commit()
            sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
            for r in df.itertuples():
                ans_l = []
                for c in col_l:
                    if c == "material_price" or c == "thickness" or c == "width" or c == "length" or c == "registration_price":
                        if getattr(r, c) != "":
                            ans_l.append(float(getattr(r, c)))
                        else:
                            ans_l.append(None)
                    elif c == "provision_quantity" or c == "taking_out_price" or c == "warehousing_number" or c == "delivery_record":
                        if getattr(r, c) != "":
                            ans_l.append(int(getattr(r, c)))
                        else:
                            ans_l.append(None)
                    elif c == "purchase_day":
                        if getattr(r, c) != "":
                            ans_l.append(getattr(r, c))
                        else:
                            ans_l.append(None)
                    elif c == "processor" or c == "registration_date":
                        ans_l.append(None)
                    elif c == "content_check":
                        ans_l.append(int(0))
                    else:
                        ans_l.append(str(getattr(r, c)))
                Cur.execute(sql, ans_l)
            PGDB.commit()
            Cur.close()
            PGDB.close()
            df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_ytec'), con=engine.connect())
            df = df[["id", "material_code", "data_kinds", "parts_number", "purchase_day", "slip_no", "trader_code",
                     "provision_quantity", "material_price", "taking_out_price", "warehousing_number", "thickness", "width",
                     "length", "input_day", "delivery_record", "registration_price", "processor", "registration_date",
                     "content_check"]].copy()
            df = df.fillna("").sort_values('purchase_day', ascending=True)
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
            df_master = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_ytec'), con=engine.connect())
            if df_master.empty:
                messagebox.showinfo("エラー", "処理を行うデータがありません。")
                return
            df_ans = df_master[(df_master['content_check'] == int(0))]
            if not df_ans.empty:
                messagebox.showinfo("エラー", "確認できていない内容があります。\n全ての項目を確認し「確認済」のチェックをつけて実行してください")
                return
            IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
            day = str(datetime.date.today())
            Save_file1 = tkinter.filedialog.asksaveasfilename(initialfile=day, initialdir=IDir, title="保存箇所選択",
                                                              filetypes=[("XLSXファイル", "*.xlsx")])
            # 買掛請求生成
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
            df_master['date'] = pd.to_datetime(df_master['purchase_day'], format='%Y%m%d')
            df_master['day'] = df_master['date'].dt.strftime('%Y/%m/%d')
            df_master.drop(columns=['date'], inplace=True)
            df["FITEMLN"] = df_master["material_code"]  # 材料コード
            df["FINVCDTE"] = df_master["day"]  # 日付
            df["FINVCQTY"] = df_master["provision_quantity"]  # 納品重量
            df["FINVCPRC"] = df_master["material_price"]  # 材料単価
            df["FINVCAMT"] = df_master["taking_out_price"]  # 請求金額
            df["FMATERIALCOSTAMT"] = df_master["taking_out_price"]  # 請求金額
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
                df.loc[(df['FITEMLN'] == r.material_code), 'FMATERIALCOSTPRC'] = r.unit_price_po  # 仕入単価
            df = df.sort_values(by=["FINVCDTE"], ascending=[True])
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
            Save = Save_file1 + "_KLX_POINVCF_1280.xlsx"
            wb.save(Save)
            wb.close()
            # 売掛請求生成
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
            df_master['date'] = pd.to_datetime(df_master['purchase_day'], format='%Y%m%d')
            df_master['day'] = df_master['date'].dt.strftime('%Y/%m/%d')
            df_master.drop(columns=['date'], inplace=True)
            df["FINVCDTE"] = df_master["day"]  # 日付
            df["FITEMDESC"] = df_master["material_code"]  # 材料コード
            df["FINVCQTY"] = df_master["provision_quantity"]  # 納品重量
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
            df["FMTRLAMT"] = df["FINVCQTY"] * df['FMTRLPRC']  # 材料費金額
            df['FMTRLAMT'] = df['FMTRLAMT'].map(lambda x: int(Decimal(str(x)).quantize(Decimal('0'), rounding=ROUND_HALF_UP)))
            df["FINVCAMT"] = df["FINVCQTY"] * df['FINVCPRC']  # 合計金額
            df['FINVCAMT'] = df['FINVCAMT'].map(lambda x: int(Decimal(str(x)).quantize(Decimal('0'), rounding=ROUND_HALF_UP)))
            df = df.sort_values(by=["FINVCDTE"], ascending=[True])
            order_no = "Y01"
            for i, r in enumerate(df.itertuples()):
                if i == 0:
                    df.at[i, 'FM2DONO'] = order_no
                elif i >= 1 and i <= 8:
                    count = order_no[1:3]
                    order_no = "Y0" + str(int(count) + 1)
                    df.at[i, 'FM2DONO'] = order_no
                elif i >= 9 or i <= 98:
                    count = order_no[1:3]
                    order_no = "Y" + str(int(count) + 1)
                    df.at[i, 'FM2DONO'] = order_no
                else:
                    df.at[i, 'FM2DONO'] = None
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
            Save = Save_file1 + "_KLX_ARINVCF_1280.xlsx"
            wb.save(Save)
            wb.close()
            # hstへデータ移行
            df = df_master[["data_kinds", "parts_number", "purchase_day", "slip_no", "trader_code", "provision_quantity",
                            "material_price", "taking_out_price", "warehousing_number", "thickness", "width", "length", "input_day",
                            "delivery_record", "material_code", "registration_price", "processor", "registration_date"]].copy()
            col_l = ["data_kinds", "parts_number", "purchase_day", "slip_no", "trader_code", "provision_quantity",
                     "material_price", "taking_out_price", "warehousing_number", "thickness", "width", "length", "input_day",
                     "delivery_record", "material_code", "registration_price", "processor", "registration_date"]
            table_name = "t_price.material_claim_ytec_hst"
            sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            for r in df.itertuples():
                ans_l = []
                for c in col_l:
                    ans_l.append(getattr(r, c))
                Cur.execute(sql, ans_l)
            Cur.execute("delete from t_price.material_claim_ytec;")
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
            Cur.execute("delete from t_price.material_claim_ytec;")
            PGDB.commit()
            Cur.close()
            PGDB.close()
            for i, r in enumerate(tb_l):
                r.delete(0, tk.END)
            df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_ytec'), con=engine.connect())
            df = df[["id", "material_code", "data_kinds", "parts_number", "purchase_day", "slip_no", "trader_code",
                     "provision_quantity", "material_price", "taking_out_price", "warehousing_number", "thickness", "width",
                     "length", "input_day", "delivery_record", "registration_price", "processor", "registration_date",
                     "content_check"]].copy()
            df = df.sort_values(by=["purchase_day", ], ascending=[True, ]).fillna("")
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
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 修正
    def btn4_click():
        try:
            df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_ytec'), con=engine.connect())
            if df.empty:
                return
            item = tree.focus()
            values = tree.item(item, "values")
            values = list(values)
            id = values[0]
            col_l = ["material_code", "data_kinds", "parts_number", "purchase_day", "slip_no", "trader_code",
                     "provision_quantity", "material_price", "taking_out_price", "warehousing_number", "thickness", "width",
                     "length", "input_day", "delivery_record", "registration_price", "processor", "registration_date"]
            login_name = getpass.getuser()
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            try:
                for i, r in enumerate(tb_l):
                    if col_l[i] == "material_price" or col_l[i] == "thickness" or col_l[i] == "width" or col_l[i] == "length" or col_l[i] == "registration_price":
                        if r.get() != "":
                            Cur.execute(f'update t_price.material_claim_ytec set {col_l[i]} = %s where id = %s;', (float(r.get()), id,))
                            continue
                        else:
                            continue
                    elif col_l[i] == "provision_quantity" or col_l[i] == "taking_out_price" or col_l[i] == "warehousing_number" or col_l[i] == "delivery_record":
                        if r.get() != "":
                            Cur.execute(f'update t_price.material_claim_ytec set {col_l[i]} = %s where id = %s;', (int(float(r.get())), id,))
                            continue
                        else:
                            continue
                    elif col_l[i] == "purchase_day":
                        if r.get() != "":
                            Cur.execute(f'update t_price.material_claim_ytec set {col_l[i]} = %s where id = %s;', (r.get(), id,))
                            continue
                        else:
                            continue
                    elif col_l[i] == "processor":
                        Cur.execute(f'update t_price.material_claim_ytec set {col_l[i]} = %s where id = %s;', (login_name, id,))
                    elif col_l[i] == "registration_date":
                        Cur.execute(f'update t_price.material_claim_ytec set {col_l[i]} = %s where id = %s;',(datetime.datetime.now(), id,))
                    else:
                        Cur.execute(f'update t_price.material_claim_ytec set {col_l[i]} = %s where id = %s;', (r.get(), id,))
                PGDB.commit()
            except Exception as ex:
                Cur.close()
                PGDB.close()
                messagebox.showinfo("エラー", "登録中にエラーが発生しました。\n内容を確認してください。\n" + str(ex))
                return
            if bln1.get() is True:
                ans = 1
            else:
                ans = 0
            Cur.execute(f'update t_price.material_claim_ytec set content_check = %s where id = %s;', (int(ans), (id,)))
            PGDB.commit()
            Cur.close()
            PGDB.close()
            df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_ytec'), con=engine.connect())
            df = df[["id", "material_code", "data_kinds", "parts_number", "purchase_day", "slip_no", "trader_code",
                     "provision_quantity", "material_price", "taking_out_price", "warehousing_number", "thickness", "width",
                     "length", "input_day", "delivery_record", "registration_price", "processor", "registration_date",
                     "content_check"]].copy()
            df = df.sort_values(by=["purchase_day"], ascending=[True]).fillna("")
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

    # フォームDL
    def btn5_click():
        try:
            col_l = ["DATA種別", "品番", "仕入日", "伝票番号", "業者コード", "支給数量", "材料単価", "持出金額", "枚数", "厚", "巾",
                     "長さ", "入力日"]
            wb = openpyxl.Workbook()
            ws = wb.create_sheet(index=0, title="import")
            for i, c in enumerate(col_l):
                ws.cell(row=1, column=1 + i).value = c
            wb.remove(wb['Sheet'])
            IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
            Save_file1 = tkinter.filedialog.asksaveasfilename(initialfile="ワイテック請求明細", initialdir=IDir, title="保存箇所選択",
                                                              filetypes=[("Excelファイル", "*.xlsx")])
            if len(Save_file1) == 0:
                wb.close()
                return
            Save = Save_file1 + ".xlsx"
            wb.save(Save)
            wb.close()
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
            if int(values[18]) == 0:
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
    sub_win_2.title("請求書突合確認_ワイテック")
    sub_win_2.geometry("1350x700")
    sub_frm_2 = ttk.Frame(sub_win_2)
    sub_frm_2.place(x=0, y=0, width=1350, height=700)
    l_tree = ["ID", "材料コード", "DATA種別", "品番", "仕入日", "伝票番号", "業者コード", "支給数", "材料単価", "持出単価", "枚数",
              "厚さ", "巾", "長さ", "入力日", "送り状重量", "登録単価", "処理者", "処理日", "内容確認"]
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
    sub_btn4 = ttk.Button(sub_frm_2, text="原紙エクスポート", width=150, command=btn5_click)
    sub_btn4.place(x=1080, y=10, width=150, height=30, anchor=tkinter.NW)
    df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_ytec'), con=engine.connect())
    df = df[["id", "material_code", "data_kinds", "parts_number", "purchase_day", "slip_no", "trader_code",
             "provision_quantity", "material_price", "taking_out_price", "warehousing_number", "thickness", "width",
             "length", "input_day", "delivery_record", "registration_price", "processor", "registration_date",
             "content_check"]].copy().fillna("")
    tree.delete(*tree.get_children())
    i = 0
    for r in df.itertuples(index=False):
        tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
        if i & 1:
            tree.tag_configure(i, background="#CCFFFF")
        i = i + 1
    # 修正入力画面
    tb_l = []
    lb_l_1 = ["材料コード", "DATA種別", "品番", "仕入日", "伝票番号", "業者コード", "支給数", "材料単価", "持出単価", "枚数", "厚さ",
              "巾", "長さ", "入力日", "送り状重量", "登録単価", "処理者"]
    lb_l_2 = ["処理日"]
    sub_win_3 = tkinter.Tk()
    sub_win_3.title("請求書突合編集_ワイテック")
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
