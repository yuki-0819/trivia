import os
import shutil
import io
import datetime
import time
import tkinter
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
import tkinter.filedialog as filedialog
import tkinter.simpledialog as simpledialog
import getpass
import socket

import psycopg2
import pandas
import pandas as pd
import numpy
from sqlalchemy import create_engine, text
from sqlalchemy.pool import NullPool
from selenium import webdriver
from selenium.webdriver.common.keys import Keys as Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.by import By
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.support.select import Select
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.chrome.service import Service as ChromeService
from selenium.webdriver.edge.service import Service as EdgeService
from selenium.webdriver.edge.options import Options as edgeoptions
from selenium.webdriver.chrome.options import Options as chromeoptions
from webdriver_manager.chrome import ChromeDriverManager
from webdriver_manager.microsoft import EdgeChromiumDriverManager
import pywinauto
from pywinauto import Desktop
import pywinauto.mouse as mouse
import pywinauto.keyboard as keyboard
from pywinauto import Application

from program import p_db_conn, p_mail_send_proc


def open():
    # DB接続
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00, engine_kp01 = p_db_conn.open()

    try:
        # Ok
        def btn1_click():
            try:
                df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.try_laser'), con=engine.connect())
                for r in df.itertuples():
                    if r.import_cd is None or r.import_cd == "":
                        messagebox.showinfo("中断", "外注（2ケタ）コードが選択されていない物があります。\n外注コード選択後、クリックしてください。")
                        return
                    if r.machining_diagram is None or r.machining_diagram == "":
                        messagebox.showinfo("中断", "図面が保存されていません。\n図面を保存しクリックしてください。")
                        return
                sub_win_3.destroy()
                sub_win_2.destroy()
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # NG
        def btn2_click():
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            Cur.execute("delete from t_material_order.try_laser;")
            PGDB.commit()
            Cur.close()
            PGDB.close()
            sub_win_3.destroy()
            sub_win_2.destroy()

        # 修正
        def btn3_click():
            try:
                txt_l = []
                for r in tb_l:
                    txt_l.append(r.get())
                col_l = ["no", "name", "application_date", "workflow_name", "parts_no", "manager", "car_model",
                         "construction_number", "purpose", "material_type", "material", "thickness", "width", "length",
                         "deadline", "reason", "quantity", "unit", "reference_number", "product_weight", "pitch",
                         "destination", "billing_address", "machining_diagram", "special_matters", "order_details",
                         "import_cd", "kg_price", "sheet_weight", "remarks", "order_date", "process_user"]
                if txt_l[26] != "":
                    df_toc = pandas.read_sql(sql=text('SELECT * FROM m_code.try_outsourcing_code'), con=engine.connect())
                    df_toc = df_toc[(df_toc['suppliers_name'] == str(txt_l[26]))].fillna("")
                    for r in df_toc.itertuples():
                        txt_l[26] = str(r.try_delivery_destination_code)
                        break
                item = tree.focus()
                if item == "":
                    messagebox.showinfo("エラー", "修正を行いたい対象が選択されていません。")
                    return
                values = tree.item(item, "values")
                PGDB = psycopg2.connect(parameter)
                Cur = PGDB.cursor()
                id = values[0]
                try:
                    for i, r in enumerate(txt_l):
                        if i == 16 or i == 19 or i == 27 or i == 28:
                            if r != "":
                                Cur.execute(f'update t_material_order.try_laser set {col_l[i]} = %s where id = %s;',
                                            (float(r), id,))
                            else:
                                Cur.execute(f'update t_material_order.try_laser set {col_l[i]} = %s where id = %s;',
                                            (None, id,))
                        elif i == 18 or i == 20:
                            if r != "":
                                Cur.execute(f'update t_material_order.try_laser set {col_l[i]} = %s where id = %s;',
                                            (int(float(r)), id,))
                            else:
                                Cur.execute(f'update t_material_order.try_laser set {col_l[i]} = %s where id = %s;',
                                            (None, id,))
                        elif i == 23:
                            if r != "":
                                df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.try_laser'), con=engine.connect())
                                df = df[(df['machining_diagram'] == str(r))]
                                if not df.empty:
                                    continue
                                df = pandas.read_sql(sql=text('SELECT * FROM m_system.keep_place'), con=engine.connect())
                                df = df[(df['keep_name'] == "トライ材図面_レーザー")]
                                keep_dir = ""
                                for r in df.itertuples():
                                    keep_dir = str(r.keep_address)
                                    break
                                file_name = str(txt_l[0]) + ".dxf"
                                file_path = os.path.join(keep_dir, file_name)
                                if not os.path.exists(file_path):
                                    file = shutil.copy(r, file_path)
                                    Cur.execute(f'update t_material_order.try_laser set {col_l[i]} = %s where id = %s;',
                                                (str(file), id,))
                        else:
                            if r != "":
                                Cur.execute(f'update t_material_order.try_laser set {col_l[i]} = %s where id = %s;',
                                            (r, id,))
                            else:
                                Cur.execute(f'update t_material_order.try_laser set {col_l[i]} = %s where id = %s;',
                                            (None, id,))
                    PGDB.commit()
                    Cur.close()
                    PGDB.close()
                    df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.try_laser'), con=engine.connect())
                    df = df.sort_values('no', ascending=True).fillna("")
                    tree.delete(*tree.get_children())
                    i = 0
                    for r in df.itertuples(index=False):
                        tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                        if i & 1:
                            tree.tag_configure(i, background="#CCFFFF")
                        i += 1
                    for i, r in enumerate(tb_l):
                        r.delete(0, tk.END)
                    if saved_selection:
                        tree.selection_add(saved_selection)
                        tree.focus(saved_selection)
                        tree.selection_set(saved_selection)
                except Exception as ex:
                    Cur.close()
                    PGDB.close()
                    messagebox.showinfo("エラー", "修正中にエラーが発生しました。\n修正内容を確認してください。\n" + str(ex))
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # 削除
        def btn4_click():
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
                Cur.execute("delete from t_material_order.try_laser where id = %s;", (values[0],))
                PGDB.commit()
                Cur.close()
                PGDB.close()
                df_o = pandas.read_sql(sql=text('SELECT * FROM t_material_order.try_laser'), con=engine.connect())
                df_o = df_o.fillna("").sort_values('no', ascending=True)
                tree.delete(*tree.get_children())
                i = 0
                for r in df_o.itertuples(index=False):
                    tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                    if i & 1:
                        tree.tag_configure(i, background="#CCFFFF")
                    i = i + 1
                for i, r in enumerate(tb_l):
                    r.delete(0, tk.END)
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

        # ファイル選択
        def btn5_click():
            IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
            open_file = tkinter.filedialog.askopenfilename(initialfile="", initialdir=IDir, title="ファイル選択",
                                                           filetypes=[("DXFファイル", "*.dxf")])
            if len(open_file) == 0:
                return
            tb_l[23].delete(0, tk.END)
            tb_l[23].insert(0, open_file)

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
                if values[26] != "":
                    df_toc = pandas.read_sql(sql=text('SELECT * FROM m_code.try_outsourcing_code'), con=engine.connect())
                    df_toc = df_toc[(df_toc['try_delivery_destination_code'] == str(values[26]))]
                    for r in df_toc.itertuples():
                        df_toc = str(r.suppliers_name)
                        break
                    tb_l[26].delete(0, tk.END)
                    tb_l[26].insert(0, str(df_toc))
                global saved_selection
                saved_selection = tree.selection()
            except Exception as ex:
                from program import p_error_proc
                p_error_proc.open(ex)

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
        df = pandas.read_sql(sql=text('SELECT * FROM m_system.keep_place'), con=engine.connect())
        options = webdriver.ChromeOptions()
        df = df[(df['keep_name'] == "トライ材図面_レーザー")]
        save_dir = ""
        keep_dir = ""
        for r in df.itertuples():
            save_dir = str(r.keep_address) + r'\temp'
            keep_dir = str(r.keep_address)
            break
        prefs = {
            'download.default_directory': save_dir,  # ダウンロード先のフォルダ
            'download.prompt_for_download': False,   # ダウンロード前に保存先を聞かれるのを防ぐ
            'plugins.always_open_pdf_externally': True  # PDFファイルは常に外部プログラムで開く
        }
        options.add_experimental_option('prefs', prefs)
        # ワークフローログイン
        path = os.getcwd() + r'\program\driver\chromedriver.exe'
        driver = webdriver.Chrome(service=ChromeService(executable_path=path), options=options)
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
        time.sleep(2)
        col_l = ["name", "application_date", "no", "workflow_name", "parts_no", "manager", "car_model", "construction_number",
                 "purpose", "material_type", "material", "thickness", "width", "length", "deadline", "reason", "quantity",
                 "unit", "reference_number", "product_weight", "pitch", "destination", "billing_address", "special_matters",
                 "machining_diagram", "order_details", "process_user"]
        table_name = "t_material_order.try_laser"
        sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
        PGDB = psycopg2.connect(parameter)
        cur = PGDB.cursor()
        cur.execute("delete from t_material_order.try_laser;")
        PGDB.commit()
        df_hst = pandas.read_sql(sql=text('SELECT * FROM t_try_material.material_order_hst'), con=engine.connect())
        df_hst = df_hst.sort_values('order_details', ascending=True)
        df_hst['order_code'] = df_hst['order_details'].str[0]
        df_hst['order_code_year_month'] = df_hst['order_details'].str.slice(0, 5)
        try:
            i = 0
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
                    del select_l[29]
                    del select_l[28]
                    del select_l[27]
                    del select_l[6]
                    del select_l[3]
                    try:
                        #link = driver.find_elements(By.TAG_NAME, 'apps-workflow-components-flow-item-file-uploader')
                        links = driver.find_elements(By.XPATH, "//apps-workflow-components-flow-item-file-uploader/div/a[@target='_blank']")
                        url = links[0].get_attribute("href")
                        driver.implicitly_wait(5)
                        driver.get(url)
                        driver.implicitly_wait(5)
                        time.sleep(3)
                        latest_file = None
                        latest_mtime = None
                        for filename in os.listdir(save_dir):
                            file_path = os.path.join(save_dir, filename)
                            if os.path.isfile(file_path):
                                mtime = os.path.getmtime(file_path)
                                if latest_mtime is None or mtime > latest_mtime:
                                    latest_mtime = mtime
                                    latest_file = filename
                                    file = shutil.move(os.path.join(save_dir, latest_file), os.path.join(keep_dir, select_l[3] + '.dxf'))
                                    select_l.append(file)
                    except Exception as ex:
                        messagebox.showinfo("警告", "図面ファイルが保存出来ませんでした。\n手動で保存を行ってください。")
                        select_l.append("")
                elif division_2 == "トライアル材料手配依頼":
                    select_l = []
                    for r in select_1:
                        select_l.append(r.text)
                    for r in select_2:
                        select_l.append(r.text)
                    del select_l[30]
                    del select_l[29]
                    del select_l[28]
                    del select_l[7]
                    del select_l[4]
                    del select_l[2]
                    try:
                        #link = driver.find_elements(By.TAG_NAME, 'apps-workflow-components-flow-item-file-uploader')
                        links = driver.find_elements(By.XPATH, "//apps-workflow-components-flow-item-file-uploader/div/a[@target='_blank']")
                        url = links[0].get_attribute("href")
                        driver.implicitly_wait(5)
                        driver.get(url)
                        driver.implicitly_wait(5)
                        time.sleep(3)
                        latest_file = None
                        latest_mtime = None
                        for filename in os.listdir(save_dir):
                            file_path = os.path.join(save_dir, filename)
                            if os.path.isfile(file_path):
                                mtime = os.path.getmtime(file_path)
                                if latest_mtime is None or mtime > latest_mtime:
                                    latest_mtime = mtime
                                    latest_file = filename
                                    file = shutil.move(os.path.join(save_dir, latest_file), os.path.join(keep_dir, select_l[3] + '.dxf'))
                                    select_l.append(file)
                    except Exception as ex:
                        messagebox.showinfo("警告", "図面ファイルが保存出来ませんでした。\n手動で保存を行ってください。")
                        select_l.append("")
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
                    messagebox.showinfo("エラー",
                                        "トライ材用の申請部門名称が登録されていません\n処理を中断し今までの処理を破棄します\n（トライ材用申請マスターを確認してください）")
                    cur.execute("delete from t_material_order.try_laser;")
                    PGDB.commit()
                    driver.close()
                    driver.quit()
                    cur.close()
                    PGDB.close()
                    return
                del select_l[0]
                order_code = ""
                for r in df_tod.itertuples():
                    order_code = r.order_code
                    break
                dt = datetime.date.today()
                year = dt.strftime('%Y')[2:4]
                month = dt.strftime('%m')
                df_o = pandas.read_sql(sql=text('SELECT * FROM t_material_order.try_laser'), con=engine.connect())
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
                select_l.append(order_no)
                select_l.append("WF:" + str(getpass.getuser()))
                replacement_value = ""
                for c in range(len(select_l)):
                    if select_l[c] == "(入力されていません)":
                        select_l[c] = replacement_value
                ans = select_l[14].replace("年", "-").replace("月", "-").replace("日", "")
                select_l[14] = datetime.datetime.strptime(ans, "%Y-%m-%d").date()
                select_l[16] = float(select_l[16])
                select_l[18] = int(select_l[18])
                select_l[19] = float(select_l[19])
                select_l[20] = int(select_l[20])
                select_l[23] = "ミル不問、LC逆可、レーザーブランク願います。"
                cur.execute(sql, select_l)
            PGDB.commit()
            cur.close()
            PGDB.close()
            driver.close()
            driver.quit()
        except Exception as ex:
            cur.execute("delete from t_material_order.try_laser;")
            PGDB.commit()
            driver.close()
            driver.quit()
            cur.close()
            PGDB.close()
            messagebox.showinfo("エラー", "処理中にエラーが発生しました。\nシステム管理者へ連絡してください。\n（今までの処理内容は破棄されます）\n" + str(ex))
            return
        # 確認画面
        sub_win_2 = tkinter.Tk()
        sub_win_2.title("ワークフロー抽出情報確認_1")
        sub_win_2.geometry("1350x700")
        sub_frm_2 = ttk.Frame(sub_win_2)
        sub_frm_2.place(x=0, y=0, width=1350, height=700)
        l_tree = ["ID", "申請No", "申請者", "申請日", "申請名称", "部品番号", "担当者", "車種", "工事番号", "目的", "材料種類", "材質",
                  "板厚", "幅", "長さ", "納期", "短納期の理由", "数量", "単位", "参考台数", "製品重量", "ピッチ", "搬入先", "請求先",
                  "図面保存場所", "特記事項", "注文番号", "搬入CD", "KG単価", "払出重量", "備考", "注文日", "処理者"]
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
        df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.try_laser'), con=engine.connect())
        df = df.fillna("").sort_values('no', ascending=True)
        tree.delete(*tree.get_children())
        i = 0
        for r in df.itertuples(index=False):
            tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
            if i & 1:
                tree.tag_configure(i, background="#CCFFFF")
            i = i + 1
        sub_btn6 = ttk.Button(sub_frm_2, text="削除", width=100, command=btn4_click)
        sub_btn6.place(x=130, y=650, width=80, height=30, anchor=tkinter.NW)
        sub_btn3 = ttk.Button(sub_frm_2, text="OK", width=100, command=btn1_click)
        sub_btn3.place(x=1100, y=650, width=80, height=30, anchor=tkinter.NW)
        sub_btn4 = ttk.Button(sub_frm_2, text="NG", width=100, command=btn2_click)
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
        lb_l_1 = ["申請No", "申請者", "申請日", "申請名称", "部品番号", "担当者", "車種", "工事番号", "目的", "材料種類", "材質",
                  "板厚", "幅", "長さ", "納期", "短納期の理由", "数量"]
        lb_l_2 = ["単位", "参考台数", "製品重量", "ピッチ", "搬入先", "請求先", "図面保存場所", "特記事項", "注文番号", "搬入CD", "kg単価",
                  "払出重量", "備考", "注文日", "処理者"]
        sub_win_3 = tkinter.Tk()
        sub_win_3.title("ワークフロー抽出情報確認_2")
        sub_win_3.geometry("1350x700")
        sub_frm_3 = ttk.Frame(sub_win_3)
        sub_frm_3.place(x=0, y=0, width=1350, height=700)
        y = 0
        for n in lb_l_1:
            lb = ttk.Label(sub_frm_3, text=n, font=("", 15))
            lb.place(x=10, y=10 + y, width=150, height=30, anchor=tkinter.NW)
            tb = ttk.Entry(sub_frm_3, font=("", 15))
            tb.place(x=160, y=10 + y, width=200, height=30, anchor=tkinter.NW)
            tb_l.append(tb)
            y += 40
        y = 0
        for i, n in enumerate(lb_l_2):
            if i == 6:  # 保存場所
                lb = ttk.Label(sub_frm_3, text=n, font=("", 15))
                lb.place(x=400, y=10 + y, width=150, height=30, anchor=tkinter.NW)
                tb = ttk.Entry(sub_frm_3, font=("", 15))
                tb.place(x=560, y=10 + y, width=200, height=30, anchor=tkinter.NW)
                btn = ttk.Button(sub_frm_3, text="選択", width=100, command=btn5_click)
                btn.place(x=770, y=10 + y, width=50, height=30, anchor=tkinter.NW)
                tb_l.append(tb)
            elif i == 9:  # 搬入CD
                lb = ttk.Label(sub_frm_3, text=n, font=("", 15))
                lb.place(x=400, y=10 + y, width=150, height=30, anchor=tkinter.NW)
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
                cb.place(x=560, y=10 + y, width=200, height=30, anchor=tkinter.NW)
                Cur.close()
                PGDB.close()
                tb_l.append(cb)
            else:
                lb = ttk.Label(sub_frm_3, text=n, font=("", 15))
                lb.place(x=400, y=10 + y, width=150, height=30, anchor=tkinter.NW)
                tb = ttk.Entry(sub_frm_3, font=("", 15))
                tb.place(x=560, y=10 + y, width=200, height=30, anchor=tkinter.NW)
                tb_l.append(tb)
            y += 40
        sub_btn5 = ttk.Button(sub_frm_3, text="修正", width=100, command=btn3_click)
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
