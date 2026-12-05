import os
import datetime
import shutil
import time


import psycopg2
from sqlalchemy import text
import pandas as pd
from selenium import webdriver
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.by import By
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.chrome.service import Service as ChromeService

import mdl_function_list_linux as function

pram = function.db_conn_linux()
df = pd.read_sql(sql=text('SELECT * FROM t_automatic_processing.auto_start_flag'), con=pram["main"].connect())
df = df[(df['no'] == "flag_1000") & (df['flag'] == "有効")]
if df.empty:
    exit()
login_name = ""
for r in df.itertuples():
    login_name = str(r.value_1)
df = pd.read_sql(sql=text('SELECT * FROM t_material_order.try_material_send'), con=pram["main"].connect())
if not df.empty:
    exit()
df = pd.read_sql(sql=text('SELECT * FROM m_login.g_mail_code'), con=pram["main"].connect())
df = df[(df['employee_no'] == str(login_name))]
if df.empty:
    exit()
uid = ""
pw = ""
for r in df.itertuples():
    uid = str(r.uid)
    pw = str(r.pw)
    break
df = pd.read_sql(sql=text('SELECT * FROM m_system.keep_place'), con=pram["main"].connect())
options = webdriver.ChromeOptions()
df = df[(df['keep_name'] == "トライ材図面_レーザー_linux")]
save_dir = ""
keep_dir = ""
for r in df.itertuples():
    save_dir = str(r.keep_address) + r'/temp'
    keep_dir = str(r.keep_address)
    break
prefs = {
    'download.default_directory': save_dir,  # ダウンロード先のフォルダ
    'download.prompt_for_download': False,   # ダウンロード前に保存先を聞かれるのを防ぐ
    'plugins.always_open_pdf_externally': True  # PDFファイルは常に外部プログラムで開く
}
options.add_experimental_option('prefs', prefs)
# ワークフローログイン
df = pd.read_sql(sql=text('SELECT * FROM m_system.keep_place'), con=pram["main"].connect())
df = df[(df['keep_name'] == "Homeフォルダ_linux")]
addr = ""
for r in df.itertuples():
    addr = r.keep_address
path = addr + r'/auto_program/file/program_flag/driver/chromedriver'
driver = webdriver.Chrome(service=ChromeService(executable_path=path), options=options)
try:
    driver.get("https://a-rakumo.appspot.com/workflow#/")
    try:
        WebDriverWait(driver, 15).until(EC.presence_of_all_elements_located)
        driver.implicitly_wait(5)
    except TimeoutException as te:
        exit()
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
    time.sleep(5)
    col_l = ["name", "application_date", "no", "parts_no", "in_charge", "car_model", "construction_no", "purpose",
             "material_type", "mtrl_standard", "thickness", "width", "length", "deadline", "quick_payment", "quantity",
             "unit", "reference_no", "product_weight", "pitch", "destination", "address", "billing_address", "ms_remarks",
             "remarks", "file_laser", "destination_code", "order_details", "process_user"]
    table_name = "t_material_order.try_material_temp"
    sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
    PGDB = psycopg2.connect(pram["sql_pram"])
    cur = PGDB.cursor()
    cur.execute("delete from t_material_order.try_material_temp;")
    PGDB.commit()
    df_hst = pd.read_sql(sql=text('SELECT * FROM t_material_order.try_material_hst'), con=pram["main"].connect())
    df_hst = df_hst.sort_values('order_details', ascending=True)
    df_hst['order_code'] = df_hst['order_details'].str[0]
    df_hst['order_code_year_month'] = df_hst['order_details'].str.slice(0, 5)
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
            del select_l[31]
            del select_l[30]
            del select_l[29]
            del select_l[6]
            del select_l[5]
            del select_l[3]
            if select_l[9] == "5：レーザー":
                try:
                    links = driver.find_elements(By.XPATH,
                                                 "//apps-workflow-components-flow-item-file-uploader/div/a[@target='_blank']")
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
                                file = shutil.move(os.path.join(save_dir, latest_file),
                                                   os.path.join(keep_dir, select_l[3] + '.dxf'))
                                select_l.append(file)
                except Exception as ex:
                    select_l.append("")
            else:
                select_l.append("")
        elif division_2 == "トライアル材料手配依頼":
            select_l = []
            for r in select_1:
                select_l.append(r.text)
            for r in select_2:
                select_l.append(r.text)
            del select_l[32]
            del select_l[31]
            del select_l[30]
            del select_l[7]
            del select_l[6]
            del select_l[4]
            if select_l[9] == "5：レーザー":
                try:
                    # link = driver.find_elements(By.TAG_NAME, 'apps-workflow-components-flow-item-file-uploader')
                    links = driver.find_elements(By.XPATH,
                                                 "//apps-workflow-components-flow-item-file-uploader/div/a[@target='_blank']")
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
                                file = shutil.move(os.path.join(save_dir, latest_file),
                                                   os.path.join(keep_dir, select_l[3] + '.dxf'))
                                select_l.append(file)
                except Exception as ex:
                    select_l.append("")
            else:
                select_l.append("")
        i += 1
        # 連番作成&DB書き込み
        df_tod = pd.read_sql(sql=text('SELECT * FROM m_code.try_order_department'), con=pram["main"].connect())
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
            cur.execute("delete from t_material_order.try_material_temp;")
            PGDB.commit()
            driver.close()
            driver.quit()
            cur.close()
            PGDB.close()
            # 送信先取得
            to_l = []
            cc_l = []
            bcc_l = []
            df = pd.read_sql(sql=text('SELECT * FROM m_code.address_list'), con=pram["main"].connect())
            df_ans = df[(df['mail_send_automation'] == "to")]
            for r in df_ans.itertuples():
                to_l.append(str(r.mail_address))
            df_ans = df[(df['mail_send_automation'] == "cc")]
            for r in df_ans.itertuples():
                cc_l.append(str(r.mail_address))
            df_ans = df[(df['mail_send_automation'] == "bcc")]
            for r in df_ans.itertuples():
                bcc_l.append(str(r.mail_address))
            # 使用先メール本文
            to_use = 13
            # 添付ファイル
            send_l = []
            # 追加本文
            plus = "プロセス：トライ材要求\n"
            plus += "処理時刻:" + str(datetime.datetime.now())
            plus += "トライ材用の申請部門名称が登録されていません\n処理を中断し今までの処理を破棄します\n（トライ材用申請マスターを確認してください）"
            no = 1
            function.mail_send_proc_linux(to_l, cc_l, bcc_l, to_use, send_l, plus, no)
            exit()
        # 2ケタコード判断
        cd = select_l[21]
        df = pd.read_sql(sql=text('SELECT * FROM m_code.try_outsourcing_code'), con=pram["main"].connect())
        df = df[(df['suppliers_name'] == cd)]
        for r in df.itertuples():
            select_l.append(r.try_delivery_destination_code)
        del select_l[0]
        order_code = ""
        for r in df_tod.itertuples():
            order_code = r.order_code
            break
        # 注文番号付与
        dt = datetime.date.today()
        year = dt.strftime('%Y')[2:4]
        month = dt.strftime('%m')
        df_o = pd.read_sql(sql=text('SELECT * FROM t_material_order.try_material_temp'), con=pram["main"].connect())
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
        select_l.append("")
        replacement_value = ""
        for c in range(len(select_l)):
            if select_l[c] == "(入力されていません)":
                select_l[c] = replacement_value
        ans = select_l[13].replace("年", "-").replace("月", "-").replace("日", "")
        select_l[13] = datetime.datetime.strptime(ans, "%Y-%m-%d").date()
        select_l[15] = int(float(select_l[15].replace(",", "")))
        select_l[17] = int(select_l[17].replace(",", ""))
        select_l[18] = float(select_l[18].replace(",", ""))
        select_l[19] = int(select_l[19].replace(",", ""))
        if select_l[8] == "5：レーザー":
            select_l[23] = "ミル不問、LC逆可、レーザーブランク願います。"
        cur.execute(sql, select_l)
        PGDB.commit()
    driver.close()
    driver.quit()
    cur.close()
    PGDB.close()
    # 送信先取得
    to_l = []
    cc_l = []
    bcc_l = []
    df = pd.read_sql(sql=text('SELECT * FROM m_code.address_list'), con=pram["main"].connect())
    df_ans = df[(df['mail_send_automation'] == "to")]
    for r in df_ans.itertuples():
        to_l.append(str(r.mail_address))
    df_ans = df[(df['mail_send_automation'] == "cc")]
    for r in df_ans.itertuples():
        cc_l.append(str(r.mail_address))
    df_ans = df[(df['mail_send_automation'] == "bcc")]
    for r in df_ans.itertuples():
        bcc_l.append(str(r.mail_address))
    # 使用先メール本文
    to_use = 13
    # 添付ファイル
    send_l = []
    # 追加本文
    plus = "プロセス：トライ材要求\n"
    plus += "処理時刻:" + str(datetime.datetime.now()) + "\n"
    plus += "トライ材要求を受理しました。　　内容の確認を行ってください"
    no = 1
    function.mail_send_proc_linux(to_l, cc_l, bcc_l, to_use, send_l, plus, no)
except Exception as ex:
    function.error_proc_linux(ex)
    driver.close()
    driver.quit()
    cur.close()
    PGDB.close()
