import os
import datetime
import time


import pandas as pd
from selenium import webdriver
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.by import By
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.support.select import Select
from selenium.webdriver.edge.service import Service as EdgeService
import pyvirtualdisplay

import mdl_function_list_linux as function


def open(s_user):
    table_name = 'm_login.returnable_box_code'
    table_name_hst = "t_material_order.material_order_monthly_hst"
    table_name_system = 'm_system.system_pram'
    col_l = 'process_code, uid, pw'
    col_l_system = 'pram_name, pram_1'
    try:
        number_d = {'process_code': 2}
        op_l = ["="]
        df = function.df_read_sql_con(table_name=table_name, columns=col_l, number_dct_where=number_d,
                                      number_op_lst=op_l)
        uid = df['uid'].iloc[0]
        pw = df['pw'].iloc[0]
        df_system = function.df_read_sql_con(table_name=table_name_system, columns=col_l_system)
        home = function.file_keep_addr("Homeフォルダ_linux")
        options = webdriver.EdgeOptions()
        save_dir = os.path.join(home, "auto_program", "file", "program_flag", "temp")
        prefs = {
                'download.default_directory': save_dir,  # ダウンロード先のフォルダ
                'download.prompt_for_download': False,   # ダウンロード前に保存先を聞かれるのを防ぐ
                'plugins.always_open_pdf_externally': True  # PDFファイルは常に外部プログラムで開く
        }
        options.add_experimental_option('prefs', prefs)
        options.add_argument("--disable-dev-shm-usage")
        df_system_ans = df_system[(df_system['pram_name'] == "ユーザーエージェント")]
        user_agent = df_system_ans['pram_1'].iloc[0]
        options.add_argument(f'--user-agent={user_agent}')
        options.use_chromium = True
        df_system_ans = df_system[(df_system['pram_name'] == "web-driver_ロケーション_linux")]
        location = df_system_ans['pram_1'].iloc[0]
        options.binary_location = location
        #  仮想ディスプレイ起動
        display = pyvirtualdisplay.Display(visible=False, size=(1024, 768))
        display.start()
        path = os.path.join(home, "auto_program", "file", "program_flag", "driver", "msedgedriver")
        driver = webdriver.Edge(service=EdgeService(executable_path=path), options=options)
    except Exception as ex:
        proc = function.error_proc_linux(contents=str(ex), er_code="ER018", end_process="return")
        return proc
    try:
        df_system_ans = df_system[(df_system['pram_name'] == "e-通い箱_URL")]
        driver.get(df_system_ans['pram_1'].iloc[0])
        try:
            WebDriverWait(driver, 15).until(EC.presence_of_all_elements_located)
            driver.implicitly_wait(5)
        except TimeoutException as te:
            driver.quit()
            display.stop()
            proc = function.error_proc_linux(contents=str(te), er_code="ER018", end_process="return")
            return proc
        time.sleep(5)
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
        time.sleep(10)
        try:
            iframe = driver.find_element(By.XPATH, '//*[@id="result"]')
            driver.switch_to.frame(iframe)
        except Exception as ex:
            driver.quit()
            display.stop()
            proc = function.error_proc_linux(contents=str(ex), er_code="ER018", end_process="return")
            return proc
        driver.find_element(By.XPATH, '//*[@id="tableBody"]/table/tbody/tr[4]/td[1]/a').click()
        time.sleep(5)
        handle_array = driver.window_handles
        driver.switch_to.window(handle_array[-1])
        driver.find_element(By.ID, 'txtYmdFrom').click()
        driver.find_element(By.ID, 'txtYmdFrom').clear()
        year = str(s_user)[0:4]
        month = str(s_user)[4:6]
        day = "01"
        driver.find_element(By.ID, 'txtYmdFrom').send_keys(year + month + day)
        date = datetime.date(int(year), int(month), int(day))
        last_day = datetime.date(date.year, date.month + 1, 1) - datetime.timedelta(days=1)
        driver.find_element(By.ID, 'txtYmdTo').click()
        driver.find_element(By.ID, 'txtYmdTo').clear()
        driver.find_element(By.ID, 'txtYmdTo').send_keys(str(last_day).replace("-", ""))
        select = Select(driver.find_element(By.XPATH, '//*[@id="cboKks"]'))
        select.select_by_visible_text("")
        driver.find_element(By.ID, 'btnDownload').click()
        time.sleep(15)
        driver.find_element(By.ID, 'logoutLink').click()
        time.sleep(10)
        popup = driver.switch_to.alert
        time.sleep(5)
        popup.accept()
        driver.quit()
        display.stop()
    except Exception as ex:
        driver.quit()
        display.stop()
        proc = function.error_proc_linux(contents=str(ex), er_code="ER021", end_process="return")
        return proc
    try:
        latest_file = None
        latest_mtime = None
        for filename in os.listdir(save_dir):
            file_path = os.path.join(save_dir, filename)
            if os.path.isfile(file_path):
                mtime = os.path.getmtime(file_path)
                if latest_mtime is None or mtime > latest_mtime:
                    latest_mtime = mtime
                    latest_file = filename
        df = pd.read_csv(save_dir + "/" + latest_file, encoding="cp932", header=1).fillna("")
        for filename in os.listdir(save_dir):
            if filename.endswith('.csv'):
                file_path = os.path.join(save_dir, filename)
                os.remove(file_path)
        df['processing_date'] = datetime.datetime.now()
        col_l = ["correction_division", "order_received", "material_name", "classification_1", "classification_2",
                 "classification_3", "material_manufacturer_code", "material_manufacturer_name", "delivery_situation",
                 "client_order_no", "material_code", "order_number_item", "unit_1", "order_weight", "mass_unit_1",
                 "orderer_code", "orderer_name", "plan_planner_code", "plan_planner_name", "contractor_code",
                 "contractor_name", "demand_home_code", "demand_home_name", "emergency_division", "order_created",
                 "order_date", "deadline", "parts_no", "order_remaining", "unit_2", "order_remaining_weight",
                 "mass_unit_2", "delivery_destination_code", "delivery_destination_name", "ship_from_code",
                 "ship_from_name", "shape", "unit_weight", "weight_unit", "shipping", "unit_3", "shipping_weight",
                 "mass_unit_3", "size", "standard_name", "material_special_note", "parts_name", "remarks",
                 "processing_date"]
        df.columns = col_l
        float_l = ["order_number_item", "order_weight", "order_remaining", "order_remaining_weight",
                   "shipping", "shipping_weight", "unit_weight"]
        date_l = ["order_created", "order_date", "deadline"]
    except Exception as ex:
        proc = function.error_proc_linux(contents=str(ex), er_code="ER013", end_process="return")
        return proc
    try:
        ans = function.df_bulk_executor(df=df, table_name=table_name_hst, proc_type="insert", col_lst_float=float_l,
                                        col_lst_date=date_l)
        if ans == "NG":
            return "OK"
    except Exception as ex:
        proc = function.error_proc_linux(contents=str(ex), er_code="ER004", end_process="return")
        return proc
    # 処理完了メール送信
    plus_text = "プロセス：月間要求通い箱反映保存\n"
    plus_text += "処理時刻：" + str(datetime.datetime.now())
    function.mail_send_proc_linux(13, 0, 'mail_send_automation', None, plus_text)
    return "OK"
