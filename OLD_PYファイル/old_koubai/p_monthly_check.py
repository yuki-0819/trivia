import os
import datetime
import time
from tkinter import messagebox
import tkinter.filedialog as filedialog


import openpyxl
import pandas as pd
import numpy
from selenium import webdriver
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.by import By
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.edge.service import Service as EdgeService


from program import p_function_list as function


def open(window, title):
    function.app_login(__file__, "login")
    try:
        table_name = "m_login.returnable_box_code"
        options = webdriver.EdgeOptions()
        save_dir = os.getcwd() + r'\program\temp'
        prefs = {
                'download.default_directory': save_dir,  # ダウンロード先のフォルダ
                'download.prompt_for_download': False,   # ダウンロード前に保存先を聞かれるのを防ぐ
                'plugins.always_open_pdf_externally': True  # PDFファイルは常に外部プログラムで開く
        }
        options.add_experimental_option('prefs', prefs)
        path = os.getcwd() + r'\program\driver\msedgedriver.exe'
        df_code = function.df_read_sql_con(table_name, "", "main")
        wb = openpyxl.Workbook()
        sheet_col_l = ["訂正区分名", "受注№", "材料名", "分類1", "分類2", "分類3", "材料メーカーコード",
                       "材料メーカ名", "納入状態名", "顧客注文番号", "材料コード", "注文員数", "員数単位名", "注文重量",
                       "質量単位名", "注文者コード", "注文者名", "計画立案者コード", "計画立案者名", "受注者コード",
                       "受注者名", "需要家コード", "需要家名", "緊急区分名", "注文作成日", "注文日", "納期年月日", "部品番号",
                       "注残員数", "員数単位名", "注残重量", "質量単位名", "納入先コード", "納入先名", "出荷元コード",
                       "出荷元名", "形状区分名", "単重", "単重単位", "出荷員数", "員数単位名", "出荷重量", "質量単位名",
                       "寸法", "規格名", "材料特記", "部品名", "備考"]
        no_l = [3, 7]
        sheet_l = ["海田", "浅原"]
        for i, n in enumerate(no_l):
            driver = webdriver.Edge(service=EdgeService(executable_path=path), options=options)
            df_ans = df_code[(df_code['process_code'] == n)]  # 変更によりログイン先変更
            uid = ""
            pw = ""
            for r in df_ans.itertuples():
                uid = str(r.uid)
                pw = str(r.pw)
                break
            driver.get("https://www1.e-kayoibako.com/commons/beforeLoginCheck.jsp")
            try:
                WebDriverWait(driver, 15).until(EC.presence_of_all_elements_located)
                driver.implicitly_wait(5)
            except TimeoutException as te:
                messagebox.showinfo("エラー", "Webページの応答がありません。\n時間をおいてやり直してください。")
                return
            time.sleep(3)
            handle_array = driver.window_handles
            driver.switch_to.window(handle_array[-1])
            driver.find_element(By.XPATH, '//*[@id="LoginUserForm"]/table[1]/tbody/tr[2]/td[3]/div/input').click()
            driver.find_element(By.XPATH, '//*[@id="LoginUserForm"]/table[1]/tbody/tr[2]/td[3]/div/input').clear()
            driver.find_element(By.XPATH, '//*[@id="LoginUserForm"]/table[1]/tbody/tr[2]/td[3]/div/input').send_keys(uid)
            driver.find_element(By.XPATH, '//*[@id="LoginUserForm"]/table[1]/tbody/tr[3]/td[3]/div/input').click()
            driver.find_element(By.XPATH, '//*[@id="LoginUserForm"]/table[1]/tbody/tr[3]/td[3]/div/input').clear()
            driver.find_element(By.XPATH, '//*[@id="LoginUserForm"]/table[1]/tbody/tr[3]/td[3]/div/input').send_keys(pw)
            driver.find_element(By.XPATH, '//*[@id="LoginUserForm"]/table[2]/tbody/tr/td[1]/input').click()
            handle_array = driver.window_handles
            driver.switch_to.window(handle_array[-1])
            try:
                iframe = driver.find_element(By.XPATH, '//*[@id="result"]')
            except Exception as ex:
                messagebox.showinfo("エラー", "通い箱にアクセス出来ません。\n時間をおいて実行してみてください。\n（" + str(ex) + "）")
                driver.close()
                driver.quit()
                return
            driver.switch_to.frame(iframe)
            driver.find_element(By.XPATH, '//*[@id="tableBody"]/table/tbody/tr[4]/td[1]/a').click()
            handle_array = driver.window_handles
            driver.switch_to.window(handle_array[-1])
            date = datetime.date.today()
            year = date.year
            month = date.month
            day = date.day
            date_entry = datetime.date(int(year), int(month), int(day))
            three_months_ago = date_entry - datetime.timedelta(days=3 * 30)  # 3か月は約90日として計算
            three_months_ago = three_months_ago.strftime("%Y%m%d")
            s_year = str(three_months_ago)[0: 4]
            s_month = str(three_months_ago)[4: 6]
            s_day = str(three_months_ago)[6: 8]
            handle_array = driver.window_handles
            driver.switch_to.window(handle_array[-1])
            driver.find_element(By.ID, 'txtYmdFrom').click()
            driver.find_element(By.ID, 'txtYmdFrom').clear()
            driver.find_element(By.ID, 'txtYmdFrom').send_keys(s_year + s_month + "01")
            date = datetime.date(int(year), int(month), int(day))
            next_month_date = date.replace(day=1) + datetime.timedelta(days=32)
            next_month_date = next_month_date.replace(day=1)
            if next_month_date.month == 12:
                last_day = datetime.date(next_month_date.year + 1, 1, 1) - datetime.timedelta(days=1)
            else:
                last_day = datetime.date(next_month_date.year, next_month_date.month + 1, 1) - datetime.timedelta(days=1)
            handle_array = driver.window_handles
            driver.switch_to.window(handle_array[-1])
            driver.find_element(By.ID, 'txtYmdTo').click()
            driver.find_element(By.ID, 'txtYmdTo').clear()
            driver.find_element(By.ID, 'txtYmdTo').send_keys(str(last_day).replace("-", ""))
            driver.find_element(By.ID, 'btnDownload').click()
            time.sleep(5)
            driver.close()
            driver.quit()
            time.sleep(2)
            latest_file = None
            latest_mtime = None
            for filename in os.listdir(save_dir):
                file_path = os.path.join(save_dir, filename)
                if os.path.isfile(file_path):
                    mtime = os.path.getmtime(file_path)
                    if latest_mtime is None or mtime > latest_mtime:
                        latest_mtime = mtime
                        latest_file = filename
            df = pd.read_csv(save_dir + "\\" + latest_file, encoding="cp932", header=1).fillna("")
            for filename in os.listdir(save_dir):
                if filename.endswith('.csv'):
                    file_path = os.path.join(save_dir, filename)
                    os.remove(file_path)
            df['subject_1'] = pd.to_datetime(df['注文作成日']).dt.strftime('%Y-%m')
            df['subject_2'] = pd.to_datetime(df['納期年月日'])
            df = df[(df['subject_1'] == s_year + "-" + s_month)].sort_values('注文作成日', ascending=True)
            df = df[(df['subject_2'] >= datetime.datetime.now())].sort_values('注文作成日', ascending=True)
            df = df.drop(columns='subject_1')
            df = df.drop(columns='subject_2')
            Array1 = df.values.tolist()
            ws = wb.create_sheet(index=i, title=sheet_l[i])
            for x, c in enumerate(sheet_col_l):
                ws.cell(row=1, column=1 + x, value=c)
            for y, row in enumerate(Array1):
                for x, cell in enumerate(row):
                    ws.cell(row=2 + y, column=1 + x, value=Array1[y][x])
        IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
        Save_file1 = filedialog.asksaveasfilename(initialfile="3ヵ月納期確認", initialdir=IDir,
                                                  title="保存箇所選択", filetypes=[("Excelファイル", "*.xlsx")])
        if len(Save_file1) == 0:
            wb.close()
        Save = Save_file1 + ".xlsx"
        wb.save(Save)
        wb.close()
        function.windows_notification("出力処理が完了しました", "材料3ヶ月納期確認")
    except Exception as ex:
        function.error_proc(ex)
    function.app_login(__file__, "logout")
