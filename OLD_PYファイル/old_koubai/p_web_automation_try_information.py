import os
import io
import datetime
import time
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
import pandas
import pandas as pd
import numpy
from sqlalchemy import create_engine, text
from sqlalchemy.pool import NullPool
from sqlalchemy.orm.session import sessionmaker
from selenium import webdriver
from selenium.webdriver.common.keys import Keys as Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.by import By
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.support.select import Select
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.chrome.service import Service as ChromeService
#from selenium.webdriver.chrome import service as fs
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.edge.service import Service as EdgeService
from webdriver_manager.microsoft import EdgeChromiumDriverManager
from selenium.webdriver.edge.options import Options
import pywinauto
from pywinauto import Desktop
import pywinauto.mouse as mouse
import pywinauto.keyboard as keyboard
from pywinauto import Application

from program import p_db_conn, p_mail_send_proc


def open():
    # DB接続
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00, engine_kp01 = p_db_conn.open()

    # Ok
    def btn5_click():
        try:
            df = pandas.read_sql(sql=text('SELECT * FROM t_try_material.material_order'), con=engine.connect())
            for r in df.itertuples():
                if r.import_cd is None:
                    messagebox.showinfo("中断", "外注（2ケタ）コードが選択されていない物があります。\n外注コード選択後、クリックしてください。")
                    return
            sub_win_3.destroy()
            sub_win_2.destroy()
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # NG
    def btn6_click():
        PGDB = psycopg2.connect(parameter)
        Cur = PGDB.cursor()
        Cur.execute("delete from t_try_material.material_order;")
        PGDB.commit()
        Cur.close()
        PGDB.close()
        sub_win_3.destroy()
        sub_win_2.destroy()

    # 修正
    def btn7_click():
        try:
            if cb.get() == "":
                messagebox.showinfo("エラー", "外注コードを選択してください。")
                return
            col_l = ["no", "name", "application_date", "workflow_name", "progress", "part_no", "manager", "car_model",
                     "construction_number",
                     "purpose", "material_type", "material", "plate_thickness", "width", "length", "deadline", "reason",
                     "quantity", "unit",
                     "reference_number", "product_weight", "pitch", "destination", "billing_address",
                     "tri_material_administration_table",
                     "special_matters", "order_details", "kg_price", "sheet_weight"]
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            item = tree.focus()
            toc = cb.get()
            df_toc = pandas.read_sql(sql=text('SELECT * FROM m_code.try_outsourcing_code'), con=engine.connect()).fillna("")
            df_toc = df_toc[(df_toc['suppliers_name'] == str(toc))]
            code = ""
            for r in df_toc.itertuples():
                code = r.try_delivery_destination_code
            values = tree.item(item, "values")
            id = values[0]
            try:
                for i, r in enumerate(tb_l):
                    if i == 27 or i == 28:
                        if r.get() != "":
                            Cur.execute(f'update t_try_material.material_order set {col_l[i]} = %s where id = %s;',
                                        (float(r.get()), id,))
                        else:
                            Cur.execute(f'update t_try_material.material_order set {col_l[i]} = %s where id = %s;',
                                        (float(0), id,))
                    else:
                        Cur.execute(f'update t_try_material.material_order set {col_l[i]} = %s where id = %s;',
                                    (r.get(), id,))
                Cur.execute('update t_try_material.material_order set import_cd = %s where id = %s;', (code, id,))
                PGDB.commit()
                Cur.close()
                PGDB.close()
                df_o = pandas.read_sql(sql=text('SELECT * FROM t_try_material.material_order'),
                                       con=engine.connect()).sort_values('no', ascending=True).fillna("")
                tree.delete(*tree.get_children())
                i = 0
                for r in df_o.itertuples(index=False):
                    tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                    if i & 1:
                        tree.tag_configure(i, background="#CCFFFF")
                    i += 1
                for i, r in enumerate(tb_l):
                    r.delete(0, tk.END)
                cb.delete(0, tk.END)
                if saved_selection:
                    tree.selection_add(saved_selection)
                    tree.focus(saved_selection)
                    tree.selection_set(saved_selection)
            except Exception as ex:
                messagebox.showinfo("エラー", "修正中にエラーが発生しました。\n修正内容を確認してください。\n" + str(ex))
                Cur.close()
                PGDB.close()
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 削除
    def btn8_click():
        try:
            item = tree.focus()
            if item == "":
                return
            values = tree.item(item, "values")
            values = list(values)
            Answer1 = messagebox.askyesno("確認", "選択されている番号を削除しますが、よろしいですか？")
            if Answer1 is False:
                return
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            Cur.execute("delete from t_try_material.material_order where id = %s;", (values[0],))
            PGDB.commit()
            Cur.close()
            PGDB.close()
            df_o = pandas.read_sql(sql=text('SELECT * FROM t_try_material.material_order'), con=engine.connect())
            df_o = df_o.fillna("").sort_values('no', ascending=True)
            tree.delete(*tree.get_children())
            i = 0
            for r in df_o.itertuples(index=False):
                tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                if i & 1:
                    tree.tag_configure(i, background="#CCFFFF")
                i = i + 1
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
            if str(values[29]) != "":
                df_toc = pandas.read_sql(sql=text('SELECT * FROM m_code.try_outsourcing_code'), con=engine.connect())
                df_toc = df_toc[(df_toc['try_delivery_destination_code'] == str(values[29]))]
                for r in df_toc.itertuples():
                    df_toc = str(r.suppliers_name)
                    break
                cb.delete(0, tk.END)
                cb.insert(0, str(df_toc))
            else:
                cb.delete(0, tk.END)
            val = []
            for i, r in enumerate(values):
                if i == 2 or i == 27 or i == 29 or i == 30 or i == 31 or i == 33:
                    continue
                if i == 35:
                    break
                val.append(r)
            # 値をテキストボックスにセット
            for i, r in enumerate(tb_l):
                r.delete(0, tk.END)
                r.insert(0, val[i])
            global saved_selection
            saved_selection = tree.selection()
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    try:
        login_name = getpass.getuser()
        # ワークフローログイン
        df = pandas.read_sql(sql=text('SELECT * FROM m_login.g_mail_code'), con=engine.connect())
        df = df[(df['employee_no'] == str(login_name))]
        uid = ""
        pw = ""
        for r in df.itertuples():
            uid = str(r.uid)
            pw = str(r.pw)
            break
        if df.empty is True:
            messagebox.showinfo("エラー", "該当の社員が登録されていません。")
            return
        # ワークフローログイン
        path = os.getcwd() + r'\program\driver\chromedriver.exe'
        driver = webdriver.Chrome(service=ChromeService(executable_path=path))
        driver.get("https://a-rakumo.appspot.com/workflow#/")
        try:
            WebDriverWait(driver, 15).until(EC.presence_of_all_elements_located)
            driver.implicitly_wait(5)
        except TimeoutException as te:
            messagebox.showinfo("エラー", "Webページの応答がありません。\n時間をおいてやり直してください。")
            return
        driver.find_element(By.XPATH, '/html/body/div/div[2]/div/div[2]/form/input[1]').click()
        driver.find_element(By.XPATH, '/html/body/div/div[2]/div/div[2]/form/input[1]').send_keys("keylex.co.jp")
        driver.find_element(By.XPATH, '/html/body/div/div[2]/div/div[2]/form/div/button').click()
        driver.implicitly_wait(5)
        driver.find_elements(By.ID, 'identifierId')[0].send_keys(uid.replace("@keylex.co.jp", ""))
        driver.find_elements(By.XPATH, '//*[@id="identifierNext"]/div/button')[0].click()
        driver.implicitly_wait(5)
        driver.find_elements(By.XPATH, '//*[@id="password"]/div[1]/div/div[1]/input')[0].send_keys(pw)
        driver.implicitly_wait(5)
        driver.find_elements(By.XPATH, '//*[@id="passwordNext"]/div/button')[0].click()
        # ワークフロー申請内容情報取得 & DB書き込み
        driver.implicitly_wait(5)
        driver.find_element(By.XPATH, '/html/body/apps-workflow-app/div[2]/apps-workflow-views-flow-view/div[1]/apps-workflow-views-flow-menu/div[4]/div[1]/span[1]').click()
        driver.implicitly_wait(5)
        elements = driver.find_elements(By.TAG_NAME, 'apps-workflow-components-flow-drawer-item')
        i = 0
        col_l_1 = ["dummy", "name", "application_date", "dummy", "no", "workflow_name", "progress", "part_no", "manager",
                   "car_model", "construction_number",
                   "purpose", "material_type", "material", "plate_thickness", "width", "length", "deadline", "reason",
                   "quantity", "unit", "reference_number",
                   "product_weight", "pitch", "destination", "billing_address", "special_matters",
                   "tri_material_administration_table", "dummy", "dummy"]
        col_l_2 = ["dummy", "name", "application_date", "dummy", "dummy", "no", "workflow_name", "progress", "part_no",
                   "manager", "car_model", "construction_number",
                   "purpose", "material_type", "material", "plate_thickness", "width", "length", "deadline", "reason",
                   "quantity", "unit", "reference_number",
                   "product_weight", "pitch", "destination", "billing_address", "special_matters",
                   "tri_material_administration_table", "dummy", "dummy"]
        time.sleep(2)
        PGDB = psycopg2.connect(parameter)
        Cur = PGDB.cursor()
        Cur.execute("delete from t_try_material.material_order;")
        PGDB.commit()
        df_hst = pandas.read_sql(sql=text('SELECT * FROM t_try_material.material_order_hst'), con=engine.connect()).sort_values('order_details', ascending=True)
        df_hst['order_code'] = df_hst['order_details'].str[0]
        df_hst['order_code_year_month'] = df_hst['order_details'].str.slice(0, 5)
        try:
            for element in elements:
                driver.implicitly_wait(5)
                driver.find_elements(By.TAG_NAME, 'apps-workflow-components-flow-drawer-item')[i].click()
                time.sleep(1)
                driver.implicitly_wait(5)
                select_1 = driver.find_elements(By.XPATH, "//div[@class='value']")
                driver.implicitly_wait(5)
                select_2 = driver.find_elements(By.XPATH, "//span[@class='value']")
                division_1 = select_1[5].text
                division_2 = select_1[6].text
                if division_1 != "トライアル材料手配依頼":
                    if division_2 != "トライアル材料手配依頼":
                        i += 1
                        continue
                if division_1 == "トライアル材料手配依頼":
                    select_l = []
                    for r in select_1:
                        select_l.append(r.text)
                    for r in select_2:
                        select_l.append(r.text)
                    Cur.execute(f'insert into t_try_material.material_order ("no") values (%s)', (select_l[4],))
                    c = 0
                    for r in select_l:
                        if col_l_1[c] == "dummy":
                            c += 1
                            continue
                        if col_l_1[c] == "width" or col_l_1[c] == "length":
                            r = int(float(r))
                        if col_l_1[c] == "deadline":
                            r = datetime.datetime.strptime(r, '%Y年%m月%d日').date()
                        if col_l_1[c] == "quantity":
                            if type(r) != int:
                                r = r.replace(",", "")
                        if (col_l_1[c] == "billing_address" or col_l_1[c] == "tri_material_administration_table" or
                                col_l_1[c] == "special_matters"):
                            if r == "(入力されていません)":
                                r = ""
                        Cur.execute(f'update t_try_material.material_order set {col_l_1[c]} = %s where no = %s;',
                                    (r, select_l[4],))
                        c += 1
                elif division_2 == "トライアル材料手配依頼":
                    select_l = []
                    for r in select_1:
                        select_l.append(r.text)
                    for r in select_2:
                        select_l.append(r.text)
                    Cur.execute(f'insert into t_try_material.material_order ("no") values (%s)', (select_l[5],))
                    c = 0
                    for r in select_l:
                        if col_l_2[c] == "dummy":
                            c += 1
                            continue
                        if col_l_2[c] == "width" or col_l_2[c] == "length":
                            r = int(float(r))
                        if col_l_2[c] == "deadline":
                            r = datetime.datetime.strptime(r, '%Y年%m月%d日').date()
                        if col_l_2[c] == "tri_material_administration_table":
                            Cur.execute(f'update t_try_material.material_order set {col_l_2[c]} = %s where no = %s;',
                                        ("-", select_l[5],))
                            c += 1
                            continue
                        if col_l_2[c] == "quantity":
                            Cur.execute(f'update t_try_material.material_order set {col_l_2[c]} = %s where no = %s;',
                                        (float(r.replace(",", "")), select_l[5],))
                            c += 1
                            continue
                        if (col_l_2[c] == "billing_address" or col_l_2[c] == "tri_material_administration_table" or
                                col_l_2[c] == "special_matters"):
                            if r == "(入力されていません)":
                                r = ""
                        Cur.execute(f'update t_try_material.material_order set {col_l_2[c]} = %s where no = %s;',
                                    (r, select_l[5],))
                        c += 1
                else:
                    Cur.execute("delete from t_try_material.material_order;")
                    PGDB.commit()
                    driver.close()
                    driver.quit()
                    Cur.close()
                    PGDB.close()
                    messagebox.showinfo("エラー", "処理中にエラーが発生しました。\n処理を中断します。\n（今までの処理は破棄されます）")
                i += 1
                # 連番作成&DB書き込み
                df_tod = pandas.read_sql(sql=text('SELECT * FROM m_code.try_order_department'), con=engine.connect())
                if not df_tod[(df_tod['department_name_1'] == str(select_l[0]))].empty:
                    df_tod = df_tod[(df_tod['department_name_1'] == str(select_l[0]))]
                elif not df_tod[(df_tod['department_name_2'] == str(select_l[0]))].empty:
                    df_tod = df_tod[(df_tod['department_name_2'] == str(select_l[0]))]
                elif not df_tod[(df_tod['department_name_3'] == str(select_l[0]))].empty:
                    df_tod = df_tod[(df_tod['department_name_3'] == str(select_l[0]))]
                elif not df_tod[(df_tod['department_name_4'] == str(select_l[0]))].empty:
                    df_tod = df_tod[(df_tod['department_name_4'] == str(select_l[0]))]
                elif not df_tod[(df_tod['department_name_5'] == str(select_l[0]))].empty:
                    df_tod = df_tod[(df_tod['department_name_5'] == str(select_l[0]))]
                else:
                    messagebox.showinfo("エラー", "トライ材用の申請部門名称が登録されていません\n処理を中断し今までの処理を破棄します\n（トライ材用申請マスターを確認してください）")
                    Cur.execute("delete from t_try_material.material_order;")
                    PGDB.commit()
                    driver.close()
                    driver.quit()
                    Cur.close()
                    PGDB.close()
                    return
                order_code = ""
                for r in df_tod.itertuples():
                    order_code = r.order_code
                    break
                #order_code = df_tod.iat[0, 6]
                # order_code = "Y"
                dt = datetime.date.today()
                year = dt.strftime('%Y')[2:4]
                month = dt.strftime('%m')
                df_o = pandas.read_sql(sql=text('SELECT * FROM t_try_material.material_order'), con=engine.connect()).sort_values('no', ascending=True)
                if not df_o.empty:
                    df_o['order_code_year_month'] = df_o['order_details'].str.slice(0, 5)
                    df_o = df_o[(df_o['order_code_year_month'] == str(order_code) + str(year) + str(month))].sort_values('order_details', ascending=True)
                    if df_o.empty:
                        df_hst = df_hst[(df_hst['order_code_year_month'] == str(order_code) + str(year) + str(month))].sort_values('order_details', ascending=True)
                        if not df_hst.empty:
                            df_hst = df_hst.groupby('order_details').last()
                            df_hst.reset_index(inplace=True)
                            on = str(int(df_hst['order_details'].iloc[-1][5:8]))
                            if int(on) >= 1 and int(on) <= 8:
                                order_no = str(order_code) + str(year) + str(month) + "00" + str(int(df_hst['order_details'].iloc[-1][5:8]) + 1)
                            elif int(on) >= 9 and int(on) <= 98:
                                order_no = str(order_code) + str(year) + str(month) + "0" + str(int(df_hst['order_details'].iloc[-1][5:8]) + 1)
                            else:
                                order_no = str(order_code) + str(year) + str(month) + str(int(df_hst['order_details'].iloc[-1][5:8]) + 1)
                        else:
                            order_no = str(order_code) + str(year) + str(month) + "001"
                    else:
                        df_o = df_o.groupby('order_details').last()
                        df_o.reset_index(inplace=True)
                        on = str(int(df_o['order_details'].iloc[-1][5:8]))
                        if int(on) >= 1 and int(on) <= 8:
                            order_no = str(order_code) + str(year) + str(month) + "00" + str(int(df_o['order_details'].iloc[-1][5:8]) + 1)
                        elif int(on) >= 9 and int(on) <= 98:
                            order_no = str(order_code) + str(year) + str(month) + "0" + str(int(df_o['order_details'].iloc[-1][5:8]) + 1)
                        else:
                            order_no = str(order_code) + str(year) + str(month) + str(int(df_o['order_details'].iloc[-1][5:8]) + 1)
                else:
                    df_hst = df_hst[(df_hst['order_code_year_month'] == str(order_code) + str(year) + str(month))].sort_values('order_details', ascending=True)
                    if df_hst.empty:
                        order_no = str(order_code) + str(year) + str(month) + "001"
                    else:
                        df_hst = df_hst.groupby('order_details').last()
                        df_hst.reset_index(inplace=True)
                        on = str(int(df_hst['order_details'].iloc[-1][5:8]))
                        if int(on) >= 1 and int(on) <= 8:
                            order_no = str(order_code) + str(year) + str(month) + "00" + str(int(df_hst['order_details'].iloc[-1][5:8]) + 1)
                        elif int(on) >= 9 and int(on) <= 98:
                            order_no = str(order_code) + str(year) + str(month) + "0" + str(int(df_hst['order_details'].iloc[-1][5:8]) + 1)
                        else:
                            order_no = str(order_code) + str(year) + str(month) + str(int(df_hst['order_details'].iloc[-1][5:8]) + 1)
                if division_1 == "トライアル材料手配依頼":
                    Cur.execute('update t_try_material.material_order set order_details = %s where no = %s;',
                                (order_no, select_l[4]))
                elif division_2 == "トライアル材料手配依頼":
                    Cur.execute('update t_try_material.material_order set order_details = %s where no = %s;',
                                (order_no, select_l[5]))
                PGDB.commit()
        except Exception as ex:
            Cur.execute("delete from t_try_material.material_order;")
            PGDB.commit()
            driver.close()
            driver.quit()
            Cur.close()
            PGDB.close()
            messagebox.showinfo("エラー", "処理中にエラーが発生しました。\nシステム管理者へ連絡してください。\n（今までの処理内容は破棄されます）\n" + str(ex))
            return
        Cur.execute('update t_try_material.material_order set process_user = %s;', ("WF:" + str(login_name),))
        PGDB.commit()
        Cur.close()
        PGDB.close()
        driver.close()
        driver.quit()
        # 確認画面
        sub_win_2 = tkinter.Tk()
        sub_win_2.title("ワークフロー抽出情報確認_1")
        sub_win_2.geometry("1350x700")
        sub_frm_2 = ttk.Frame(sub_win_2)
        sub_frm_2.place(x=0, y=0, width=1350, height=700)
        l_tree = ["ID", "申請No", "申請者", "申請者No（社員番号）", "申請日", "申請名称", "進行状況", "部品番号", "担当者", "車種",
                  "工事番号", "目的", "材料種類", "材質", "板厚", "幅", "長さ", "納期", "理由", "数量", "単位", "参考台数",
                  "製品重量", "ピッチ", "搬入先", "請求先", "トライ材管理表", "特殊事項", "確定納期",
                  "注文番号", "搬入CD", "通箱", "MS備考", "kg単価", "MS納品日", "払出重量", "納品日", "ミル",
                  "材料コード", "受注No", "加工区", "備考", "注文日", "金額", "コイルNo", "材料単価", "処理者"]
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
        tree.place(x=10, y=10, height=640, width=1330, )
        scroll = tkinter.Scrollbar(tree, orient=tkinter.VERTICAL, command=tree.yview)
        scroll.pack(side=tkinter.RIGHT, fill="y")
        tree["yscrollcommand"] = scroll.set
        scroll2 = tkinter.Scrollbar(tree, orient=tkinter.HORIZONTAL, command=tree.xview)
        scroll2.pack(side=tkinter.BOTTOM, fill="x")
        tree["xscrollcommand"] = scroll2.set
        # ツリーでアイテムが選択されたときにon_select関数を呼び出すように設定
        tree.bind("<<TreeviewSelect>>", on_select)
        df_o = pandas.read_sql(sql=text('SELECT * FROM t_try_material.material_order'), con=engine.connect())
        df_o = df_o.fillna("").sort_values('no', ascending=True)
        tree.delete(*tree.get_children())
        i = 0
        for r in df_o.itertuples(index=False):
            tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
            if i & 1:
                tree.tag_configure(i, background="#CCFFFF")
            i = i + 1
        sub_btn6 = ttk.Button(sub_frm_2, text="削除", width=100, command=btn8_click)
        sub_btn6.place(x=130, y=650, width=80, height=30, anchor=tkinter.NW)
        sub_btn3 = ttk.Button(sub_frm_2, text="OK", width=100, command=btn5_click)
        sub_btn3.place(x=1100, y=650, width=80, height=30, anchor=tkinter.NW)
        sub_btn4 = ttk.Button(sub_frm_2, text="NG", width=100, command=btn6_click)
        sub_btn4.place(x=1200, y=650, width=80, height=30, anchor=tkinter.NW)
        sub_frm_2.columnconfigure(0, weight=1)
        sub_frm_2.rowconfigure(0, weight=1)
        sub_frm_2.columnconfigure(1, weight=1)
        # バツボタンを無効にする
        sub_win_2.protocol('WM_DELETE_WINDOW', lambda: None)
        # 最大化ボタンを無効にする
        sub_win_2.resizable(False, False)
        # 修正入力画面
        tb_l = []
        lb_l_1 = ["申請No", "申請者", "申請日", "申請名称", "進行状況", "部品番号", "担当者", "車種", "工事番号",
                  "目的", "材料種類", "材質", "板厚", "幅", "長さ", "納期", "理由"]
        lb_l_2 = ["数量", "単位", "参考台数", "製品重量", "ピッチ", "搬入先", "請求先", "トライ材管理表", "特殊事項", "注文番号",
                  "kg単価", "払出重量"]
        sub_win_3 = tkinter.Tk()
        sub_win_3.title("ワークフロー抽出情報確認_2")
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
        lb_toc = ttk.Label(sub_frm_3, text="外注コード", font=("", 15))
        lb_toc.place(x=400, y=490, width=150, height=30, anchor=tkinter.NW)
        PGDB = psycopg2.connect(parameter)
        Cur = PGDB.cursor()
        ct = tkinter.StringVar()
        cb = ttk.Combobox(sub_frm_3, textvariable=ct, font=("", 15))
        Cur.execute("select suppliers_name from m_code.try_outsourcing_code where display = 1 order by suppliers_name asc")
        i_l = []
        for item in list(set(Cur)):
            item_mod = item[0].replace("{", "").replace("}", "")
            i_l.append(item_mod)
        cb['values'] = sorted(i_l)
        cb.bind('<<ComboboxSelected>>')
        cb.place(x=560, y=490, width=200, height=30, anchor=tkinter.NW)
        Cur.close()
        PGDB.close()
        sub_btn5 = ttk.Button(sub_frm_3, text="修正", width=100, command=btn7_click)
        sub_btn5.place(x=1200, y=650, width=80, height=30, anchor=tkinter.NW)
        sub_frm_3.columnconfigure(0, weight=1)
        sub_frm_3.rowconfigure(0, weight=1)
        sub_frm_3.columnconfigure(1, weight=1)
        # バツボタンを無効にする
        sub_win_3.protocol('WM_DELETE_WINDOW', lambda: None)
        # 最大化ボタンを無効にする
        sub_win_3.resizable(False, False)
        sub_frm_2.mainloop()
        sub_frm_3.mainloop()
    except Exception as ex:
        from program import p_error_proc
        p_error_proc.open(ex)
