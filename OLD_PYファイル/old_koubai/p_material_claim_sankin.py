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
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y, engine_kp01_a = p_db_conn.open()

    # 項目追加
    def btn1_click():
        try:
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            col_l = ["material_code", "thickness", "width", "length", "parts_no", "receipt_date", "sheets", "weight",
                     "billing_unit_price", "remarks"]
            table_name = "t_price.material_claim_sankin"
            sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
            ans_l = []
            for r in tb_l:
                ans_l.append(r.get())
            Cur.execute(sql, ans_l)
            PGDB.commit()
            Cur.close()
            PGDB.close()
            df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_sankin'), con=engine.connect())
            df = df.fillna("").sort_values('id', ascending=True)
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

    # 項目修正
    def btn2_click():
        try:
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            item = tree.focus()
            values = tree.item(item, "values")
            id = values[0]
            col_l = ["material_code", "thickness", "width", "length", "parts_no", "receipt_date", "sheets", "weight",
                     "billing_unit_price", "remarks"]
            try:
                for i, r in enumerate(tb_l):
                    if col_l[i] == "weight" or col_l[i] == "billing_unit_price":
                        if r.get() != "":
                            Cur.execute(f'update t_price.material_claim_sankin set {col_l[i]} = %s where id = %s;',
                                        (float(r.get()), id,))
                        else:
                            Cur.execute(f'update t_price.material_claim_sankin set {col_l[i]} = %s where id = %s;',
                                        (None, id,))
                    elif col_l[i] == "sheets":
                        if r.get() != "":
                            Cur.execute(f'update t_price.material_claim_sankin set {col_l[i]} = %s where id = %s;',
                                        (int(float(r.get())), id,))
                        else:
                            Cur.execute(f'update t_price.material_claim_sankin set {col_l[i]} = %s where id = %s;',
                                        (None, id,))
                    else:
                        if r.get() != "":
                            Cur.execute(f'update t_price.material_claim_sankin set {col_l[i]} = %s where id = %s;',
                                        (r.get(), id,))
                        else:
                            Cur.execute(f'update t_price.material_claim_sankin set {col_l[i]} = %s where id = %s;',
                                        (None, id,))
                PGDB.commit()
            except Exception as ex:
                Cur.close()
                PGDB.close()
                messagebox.showinfo("エラー", "登録中にエラーが発生しました。\n内容を確認してください。\n" + str(ex))
                return
            Cur.close()
            PGDB.close()
            df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_sankin'), con=engine.connect())
            df = df.fillna("").sort_values('id', ascending=True)
            tree.delete(*tree.get_children())
            i = 0
            for r in df.itertuples(index=False):
                tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                if i & 1:
                    tree.tag_configure(i, background="#CCFFFF")
                i = i + 1
            for i, r in enumerate(tb_l):
                r.delete(0, tk.END)
            if saved_selection:
                tree.selection_add(saved_selection)
                tree.focus(saved_selection)
                tree.selection_set(saved_selection)
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 処理開始
    def btn3_click():
        try:
            df_master = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_sankin'), con=engine.connect()).fillna("")
            if df_master.empty:
                messagebox.showinfo("エラー", "処理を行うデータがありません。")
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
                       "経理計上対象外ﾌﾗｸﾞ", "元取引日", "備考", "購買部門", "加工費単価", "材料費単価", "購入品費単価",
                       "有償支給費単価", "CI単価"]
            col_l_3 = ["(必須項目)", "(任意項目)", "(任意項目)", "(必須項目)", "(必須項目)", "(必須項目)", "(任意項目)", "(任意項目)",
                       "(任意項目)", "(必須項目)", "(必須項目)", "(必須項目)", "(必須項目)", "(任意項目)", "(任意項目)", "(任意項目)",
                       "(任意項目)", "(任意項目)", "(任意項目)", "(必須項目)", "(必須項目)", "(必須項目)", "(必須項目)", "(任意項目)",
                       "(任意項目)", "(任意項目)", "(任意項目)", "(任意項目)", "(必須項目)", "(任意項目)", "(任意項目)", "(任意項目)",
                       "(任意項目)", "(任意項目)"]
            df = pandas.DataFrame(columns=col_l_1)
            df_master['date'] = pd.to_datetime(df_master['receipt_date'], format='%Y%m%d')
            df_master['day'] = df_master['date'].dt.strftime('%Y/%m/%d')
            df_master.drop(columns=['date'], inplace=True)
            df["FITEMLN"] = df_master["material_code"]  # 材料コード
            df["FINVCDTE"] = df_master["day"]  # 日付
            df["FINVCQTY"] = df_master["weight"]  # 納品重量
            df["FINVCPRC"] = df_master["billing_unit_price"]  # 納品書材料単価
            df["FINVCAMT"] = df_master["billing_unit_price"] * df_master["weight"]  # 納品書請求金額
            df["FMATERIALCOSTAMT"] = df_master["billing_unit_price"] * df_master["weight"]  # 材料費請求金額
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
            Save = Save_file1 + "_KLX_POINVCF_5714.xlsx"
            wb.save(Save)
            wb.close()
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
            df["FINVCQTY"] = df_master["weight"]  # 納品重量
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
            df["FINVCAMT"] = df["FINVCQTY"] * df['FINVCPRC']  # 合計金額
            order_no = "SK001"
            for i, r in enumerate(df.itertuples()):
                if i == 0:
                    df.at[i, 'FM2DONO'] = order_no
                elif i >= 1 and i <= 8:
                    count = order_no[2:5]
                    order_no = "SK00" + str(int(count) + 1)
                    df.at[i, 'FM2DONO'] = order_no
                elif i >= 9 or i <= 98:
                    count = order_no[2:5]
                    order_no = "SK0" + str(int(count) + 1)
                    df.at[i, 'FM2DONO'] = order_no
                elif i >= 99:
                    count = order_no[2:5]
                    order_no = "SK" + str(int(count) + 1)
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
            Save = Save_file1 + "_KLX_ARINVCF_5714.xlsx"
            wb.save(Save)
            wb.close()
            # hstへデータ移行
            df_master = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_sankin'), con=engine.connect())
            col_l = ["material_code", "thickness", "width", "length", "parts_no", "receipt_date", "sheets", "weight",
                     "billing_unit_price", "remarks", "company_id", "department", "currency", "unit_price_po", "purchase_po",
                     "payment_po", "payment_department_po", "transfer_type_po", "accounts_payable_po", "transaction_type_po",
                     "unit_price_ar", "client_ar", "billing_address_ar", "accounts_receivable_ar", "transaction_type_ar",
                     "claim_standard_ar", "construction_no_ar", "processor", "registration_date", "delivery_number"]
            df = pandas.DataFrame(columns=col_l)
            df["material_code"] = df_master["material_code"]  # 材料コード
            df["thickness"] = df_master["thickness"]  # 厚
            df["width"] = df_master["width"]  # 巾
            df["length"] = df_master["length"]  # 長さ
            df["parts_no"] = df_master["parts_no"]  # 部品番号
            df["receipt_date"] = df_master["receipt_date"]  # 入庫日
            df["sheets"] = df_master["sheets"]  # 枚数
            df["weight"] = df_master["weight"]  # 重量
            df["billing_unit_price"] = df_master["billing_unit_price"]  # 重量
            df["remarks"] = df_master["remarks"]  # 重量
            df["processor"] = str(getpass.getuser()) # 処理者
            df["registration_date"] = datetime.datetime.now()  # 処理日
            for r in df_info.itertuples():
                df_check = df[(df['material_code'] == r.material_code)]
                if df_check.empty:
                    continue
                df.loc[(df['material_code'] == r.material_code), 'company_id'] = r.company_id  # 会社ID
                df.loc[(df['material_code'] == r.material_code), 'department'] = r.department  # 部門
                df.loc[(df['material_code'] == r.material_code), 'currency'] = r.currency  # 通貨
                df.loc[(df['material_code'] == r.material_code), 'unit_price_po'] = r.unit_price_po  # 仕入単価_PO
                df.loc[(df['material_code'] == r.material_code), 'purchase_po'] = r.purchase_po  # 仕入先_PO
                df.loc[(df['material_code'] == r.material_code), 'payment_po'] = r.payment_po  # 支払先_PO
                df.loc[(df['material_code'] == r.material_code), 'payment_department_po'] = r.payment_department_po  # 支払部門_PO
                df.loc[(df['material_code'] == r.material_code), 'transfer_type_po'] = r.transfer_type_po  # 振替タイプ_PO
                df.loc[(df['material_code'] == r.material_code), 'accounts_payable_po'] = r.accounts_payable_po  # 買掛タイプ_PO
                df.loc[(df['material_code'] == r.material_code), 'transaction_type_po'] = r.transaction_type_po  # 買掛取引タイプ_PO
                df.loc[(df['material_code'] == r.material_code), 'unit_price_ar'] = r.unit_price_ar  # 払出単価_AR
                df.loc[(df['material_code'] == r.material_code), 'client_ar'] = r.client_ar  # 顧客_AR
                df.loc[(df['material_code'] == r.material_code), 'billing_address_ar'] = r.billing_address_ar  # 請求先_AR
                df.loc[(df['material_code'] == r.material_code), 'accounts_receivable_ar'] = r.accounts_receivable_ar  # 売掛タイプ_AR
                df.loc[(df['material_code'] == r.material_code), 'transaction_type_ar'] = r.transaction_type_ar  # 売掛取引タイプ_AR
                df.loc[(df['material_code'] == r.material_code), 'claim_standard_ar'] = r.claim_standard_ar  # 請求基準_AR
                df.loc[(df['material_code'] == r.material_code), 'construction_no_ar'] = r.construction_no_ar  # 工事No_AR
            order_no = "SK001"
            for i, r in enumerate(df.itertuples()):
                if i == 0:
                    df.at[i, 'delivery_number'] = order_no
                elif i >= 1 and i <= 8:
                    count = order_no[2:5]
                    order_no = "SK00" + str(int(count) + 1)
                    df.at[i, 'delivery_number'] = order_no
                elif i >= 9 or i <= 98:
                    count = order_no[2:5]
                    order_no = "SK0" + str(int(count) + 1)
                    df.at[i, 'delivery_number'] = order_no
                elif i >= 99:
                    count = order_no[2:5]
                    order_no = "SK" + str(int(count) + 1)
                    df.at[i, 'delivery_number'] = order_no
                else:
                    df.at[i, 'delivery_number'] = None
            table_name = "t_price.material_claim_sankin_hst"
            sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            for r in df.itertuples():
                ans_l = []
                for i, c in enumerate(col_l):
                    if c == "weight" or c == "billing_unit_price" or c == "unit_price_po" or c == "unit_price_ar":
                        if getattr(r, c) != "":
                            ans_l.append(float(getattr(r, c)))
                        else:
                            ans_l.append(float(0))
                    elif c == "sheets":
                        if getattr(r, c) != "":
                            ans_l.append(int(float(getattr(r, c))))
                        else:
                            ans_l.append(int(0))
                    else:
                        ans_l.append(getattr(r, c))
                Cur.execute(sql, ans_l)
            Cur.execute("delete from t_price.material_claim_sankin;")
            PGDB.commit()
            Cur.close()
            PGDB.close()
            tree.delete(*tree.get_children())
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 項目削除
    def btn4_click():
        try:
            item = tree.focus()
            if item == "":
                return
            values = tree.item(item, "values")
            values = list(values)
            ans = messagebox.askyesno("確認", "選択されている内容を削除しますが、よろしいですか？")
            if ans is False:
                return
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            Cur.execute("delete from t_price.material_claim_sankin where id = %s;", (values[0],))
            PGDB.commit()
            Cur.close()
            PGDB.close()
            df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_sankin'), con=engine.connect())
            df = df.fillna("").sort_values('receipt_date', ascending=True)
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

    # 内容転記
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
            global saved_selection
            saved_selection = tree.selection()
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 情報取得
    def on_focus_out(ev):
        try:
            code = str(tb_1.get())
            if code == "":
                return
            df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_sankin_hst'), con=engine.connect())
            df = df[(df['material_code'] == code)].sort_values('receipt_date', ascending=False)
            for r in df.itertuples():
                tb_2.delete(0, tk.END)
                tb_2.insert(0, r.thickness)
                tb_3.delete(0, tk.END)
                tb_3.insert(0, r.width)
                tb_4.delete(0, tk.END)
                tb_4.insert(0, r.length)
                tb_5.delete(0, tk.END)
                tb_5.insert(0, r.parts_no)
                tb_9.delete(0, tk.END)
                tb_9.insert(0, r.billing_unit_price)
                break
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    def click_close():
        sub_win_2.destroy()

    # 確認画面
    sub_win_2 = tkinter.Tk()
    sub_win_2.title("請求書突合_サンキン")
    sub_win_2.geometry("1350x700")
    sub_frm_2 = ttk.Frame(sub_win_2)
    sub_frm_2.place(x=0, y=0, width=1350, height=700)
    l_tree = ["ID", "材料コード", "材料寸法-厚", "材料寸法-巾", "材料寸法-長さ", "部品番号", "入庫日", "枚数", "重量", "請求単価", "備考"]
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
    tree.place(x=10, y=50, height=460, width=1330, )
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
    tb_l = []
    lb_1 = ttk.Label(sub_frm_2, text="材料コード", font=("", 15))
    lb_1.place(x=10, y=520, width=100, height=30, anchor=tkinter.NW)
    tb_1 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_1.place(x=120, y=520, width=100, height=30, anchor=tkinter.NW)
    tb_1.bind("<FocusOut>", on_focus_out)
    tb_l.append(tb_1)
    lb_2 = ttk.Label(sub_frm_2, text="材料寸法-厚", font=("", 15))
    lb_2.place(x=230, y=520, width=120, height=30, anchor=tkinter.NW)
    tb_2 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_2.place(x=360, y=520, width=70, height=30, anchor=tkinter.NW)
    tb_l.append(tb_2)
    lb_3 = ttk.Label(sub_frm_2, text="材料寸法-巾", font=("", 15))
    lb_3.place(x=440, y=520, width=120, height=30, anchor=tkinter.NW)
    tb_3 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_3.place(x=570, y=520, width=70, height=30, anchor=tkinter.NW)
    tb_l.append(tb_3)
    lb_4 = ttk.Label(sub_frm_2, text="材料寸法-長さ", font=("", 15))
    lb_4.place(x=650, y=520, width=130, height=30, anchor=tkinter.NW)
    tb_4 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_4.place(x=790, y=520, width=70, height=30, anchor=tkinter.NW)
    tb_l.append(tb_4)
    lb_5 = ttk.Label(sub_frm_2, text="部品番号", font=("", 15))
    lb_5.place(x=870, y=520, width=100, height=30, anchor=tkinter.NW)
    tb_5 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_5.place(x=980, y=520, width=150, height=30, anchor=tkinter.NW)
    tb_l.append(tb_5)
    lb_6 = ttk.Label(sub_frm_2, text="入庫日", font=("", 15))
    lb_6.place(x=10, y=560, width=70, height=30, anchor=tkinter.NW)
    tb_6 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_6.place(x=90, y=560, width=120, height=30, anchor=tkinter.NW)
    tb_l.append(tb_6)
    lb_7 = ttk.Label(sub_frm_2, text="枚数", font=("", 15))
    lb_7.place(x=220, y=560, width=50, height=30, anchor=tkinter.NW)
    tb_7 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_7.place(x=280, y=560, width=100, height=30, anchor=tkinter.NW)
    tb_l.append(tb_7)
    lb_8 = ttk.Label(sub_frm_2, text="重量", font=("", 15))
    lb_8.place(x=390, y=560, width=50, height=30, anchor=tkinter.NW)
    tb_8 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_8.place(x=450, y=560, width=100, height=30, anchor=tkinter.NW)
    tb_l.append(tb_8)
    lb_9 = ttk.Label(sub_frm_2, text="請求単価", font=("", 15))
    lb_9.place(x=560, y=560, width=100, height=30, anchor=tkinter.NW)
    tb_9 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_9.place(x=670, y=560, width=100, height=30, anchor=tkinter.NW)
    tb_l.append(tb_9)
    lb_10 = ttk.Label(sub_frm_2, text="備考", font=("", 15))
    lb_10.place(x=780, y=560, width=50, height=30, anchor=tkinter.NW)
    tb_10 = ttk.Entry(sub_frm_2, font=("", 15))
    tb_10.place(x=840, y=560, width=470, height=30, anchor=tkinter.NW)
    tb_l.append(tb_10)
    sub_btn4 = ttk.Button(sub_frm_2, text="項目追加", width=100, command=btn1_click)
    sub_btn4.place(x=1150, y=600, width=80, height=30, anchor=tkinter.NW)
    sub_btn5 = ttk.Button(sub_frm_2, text="項目修正", width=100, command=btn2_click)
    sub_btn5.place(x=1240, y=600, width=80, height=30, anchor=tkinter.NW)
    sub_btn2 = ttk.Button(sub_frm_2, text="処理開始", width=100, command=btn3_click)
    sub_btn2.place(x=1240, y=650, width=80, height=30, anchor=tkinter.NW)
    sub_btn3 = ttk.Button(sub_frm_2, text="項目削除", width=100, command=btn4_click)
    sub_btn3.place(x=150, y=650, width=80, height=30, anchor=tkinter.NW)
    df = pandas.read_sql(sql=text('SELECT * FROM t_price.material_claim_sankin'), con=engine.connect())
    df = df.fillna("").sort_values('receipt_date', ascending=True)
    tree.delete(*tree.get_children())
    i = 0
    for r in df.itertuples(index=False):
        tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
        if i & 1:
            tree.tag_configure(i, background="#CCFFFF")
        i = i + 1
    # 最大化ボタンを無効にする
    sub_win_2.resizable(False, False)
    sub_win_2.protocol("WM_DELETE_WINDOW", click_close)
    sub_win_2.mainloop()