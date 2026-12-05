import os
import io
import time
import datetime
from dateutil.relativedelta import relativedelta
import tkinter
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
from tkinter import font
import tkinter.filedialog as filedialog
import tkinter.simpledialog as simpledialog
from decimal import Decimal, ROUND_HALF_UP, ROUND_HALF_EVEN
import getpass
import socket

import psycopg2
from psycopg2 import extras
import pandas
import pandas as pd
import numpy
from sqlalchemy import create_engine, text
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
from selenium.webdriver.edge.service import Service as EdgeService
from selenium.webdriver.edge.options import Options as edgeoptions
from selenium.webdriver.chrome.options import Options as chromeoptions
from webdriver_manager.chrome import ChromeDriverManager
from webdriver_manager.microsoft import EdgeChromiumDriverManager


from program import p_db_conn


def open(window, title):
    s_day = tkinter.simpledialog.askstring(title="開始",
                                           prompt="処理を開始します。\n下記のテキストボックスに計上月を入力してください。\n（YYYYMM）",
                                           initialvalue="")
    if s_day is None:
        return
    s_day = str(s_day) + "01"
    s_day = datetime.datetime.strptime(s_day, "%Y%m%d").date()
    login_name = getpass.getuser()
    s_user = tkinter.simpledialog.askstring(title="開始", prompt="下記のテキストボックスに処理を行う社員番号を入力してください。", initialvalue=str(login_name))
    if s_user is None:
        return
    # ワークフローログイン
    # DB接続
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y, engine_kp01_a = p_db_conn.open()

    # 削除
    def btn1_click():
        try:
            item = tree.focus()
            values = tree.item(item, "values")
            values = list(values)
            if values[0] == "":
                return
            ans = messagebox.askyesno('確認', "選択した項目を削除しますか？")
            if ans is False:
                return
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            Cur.execute("delete from t_price.billing_amount_tokium where appropriation_year = %s and code = %s and suppliers = %s and registration_number = %s and amount_excluding_tax = %s and money = %s;",
                        (values[0], values[1], values[2], values[3], values[4], values[5],))
            PGDB.commit()
            Cur.close()
            PGDB.close()
            tree.delete(*tree.get_children())
            df = pandas.read_sql(sql=text('SELECT * FROM t_price.billing_amount_tokium'), con=engine.connect())
            df = df[["appropriation_year", "code", "suppliers", "registration_number", "amount_excluding_tax", "money",
                     "remarks"]].copy().fillna("")
            i = 0
            for r in df.itertuples(index=False):
                tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                if i & 1:
                    tree.tag_configure(i, background="#CCFFFF")
                i = i + 1
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 登録
    def btn2_click():
        try:
            df = pandas.read_sql(sql=text('SELECT * FROM t_price.billing_amount_tokium'), con=engine.connect())
            col_l = ["appropriation_year", "suppliers", "registration_number", "money", "remarks", "process",
                     "processing_date", "amount_excluding_tax", "code"]
            table_name = "t_price.billing_amount_tokium_hst"
            sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            for i, r in enumerate(df.itertuples()):
                ans_l = []
                for c in col_l:
                    if c == "money" or c == "amount_excluding_tax":
                        ans_l.append(int(getattr(r, c)))
                    elif c == "process":
                        ans_l.append(getpass.getuser())
                    elif c == "processing_date":
                        ans_l.append(datetime.datetime.now())
                    else:
                        ans_l.append(getattr(r, c))
                Cur.execute(sql, ans_l)
            Cur.execute("delete from t_price.billing_amount_tokium;")
            PGDB.commit()
            Cur.close()
            PGDB.close()
            tree.delete(*tree.get_children())
            messagebox.showinfo("完了", "登録完了")
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    try:
        df = pandas.read_sql(sql=text('SELECT * FROM m_login.tokium_code'), con=engine.connect())
        df = df[(df['employee_no'] == str(s_user))]
        if df.empty:
            messagebox.showinfo("エラー", "TOKIUMのログインIDとパスワードがマスターに登録されていません。")
            return
        uid = ""
        pw = ""
        for r in df.itertuples():
            uid = str(r.uid)
            pw = str(r.pw)
            break
        PGDB = psycopg2.connect(parameter)
        Cur = PGDB.cursor()
        Cur.execute("delete from t_price.billing_amount_tokium;")
        PGDB.commit()
        Cur.close()
        PGDB.close()
        # ワークフローログイン
        path = os.getcwd() + r'\program\driver\chromedriver.exe'
        driver = webdriver.Chrome(service=ChromeService(executable_path=path))
        driver.get("https://secure.keihi.com/users/sign_in")
        try:
            WebDriverWait(driver, 15).until(EC.presence_of_all_elements_located)
            driver.implicitly_wait(5)
        except TimeoutException as te:
            messagebox.showinfo("エラー", "Webページの応答がありません。\n時間をおいてやり直してください。")
            return
        driver.find_element(By.XPATH, '//*[@id="sign_in_form"]/div[1]/input[1]').click()
        driver.find_element(By.XPATH, '//*[@id="sign_in_form"]/div[1]/input[1]').send_keys(uid)
        driver.find_element(By.XPATH, '//*[@id="sign_in_form"]/div[1]/input[2]').click()
        driver.find_element(By.XPATH, '//*[@id="sign_in_form"]/div[1]/input[2]').send_keys(pw)
        driver.find_element(By.XPATH, '//*[@id="sign_in_form"]/div[2]/button').click()
        driver.implicitly_wait(5)
        driver.find_element(By.XPATH, '//*[@id="PaymentRequestsReportsIndexPage"]/div/div/div[2]/a/span[1]/span').click()
        driver.implicitly_wait(5)
        driver.find_element(By.XPATH, '//*[@id="target1"]/div/div/div[2]/div[2]/div[1]/div[1]/div/div/div[1]/div').click()
        driver.find_element(By.XPATH, '//*[@id="target1"]/div/div/div[2]/div[2]/div[1]/div[1]/div/div/div[2]/div').click()
        driver.find_element(By.XPATH, '//*[@id="target1"]/div/div/div[2]/div[2]/div[1]/div[1]/div/div/div[3]/div').click()
        driver.find_element(By.XPATH, '//*[@id="target1"]/div/div/div[2]/div[2]/div[1]/div[1]/div/div/div[4]/div').click()
        today = s_day
        first_day_of_next_month = today.replace(day=1) + datetime.timedelta(days=32)
        last_day_last_month = first_day_of_next_month - datetime.timedelta(days=first_day_of_next_month.day)
        f_day = s_day.strftime('%Y/%m/%d')
        l_day = last_day_last_month.strftime('%Y/%m/%d')
        driver.find_element(By.XPATH, '//*[@id="target1"]/div/div/div[2]/div[1]/div/div[3]/div/div/div[1]/div/div/div/span/input').clear()
        driver.find_element(By.XPATH, '//*[@id="target1"]/div/div/div[2]/div[1]/div/div[3]/div/div/div[1]/div/div/div/span/input').click()
        driver.find_element(By.XPATH, '//*[@id="target1"]/div/div/div[2]/div[1]/div/div[3]/div/div/div[1]/div/div/div/span/input').send_keys(f_day)
        driver.find_element(By.XPATH, '//*[@id="target1"]/div/div/div[2]/div[1]/div/div[3]/div/div/div[3]/div/div[1]/div/div/span/input').clear()
        driver.find_element(By.XPATH, '//*[@id="target1"]/div/div/div[2]/div[1]/div/div[3]/div/div/div[3]/div/div[1]/div/div/span/input').click()
        driver.find_element(By.XPATH, '//*[@id="target1"]/div/div/div[2]/div[1]/div/div[3]/div/div/div[3]/div/div[1]/div/div/span/input').send_keys(l_day)
        df = pandas.read_sql(sql=text('SELECT * FROM m_code.suppliers_claim_check'), con=engine.connect())
        col_l = ["appropriation_year", "suppliers", "code", "registration_number", "money", "amount_excluding_tax",
                 "remarks"]
        table_name = "t_price.billing_amount_tokium"
        sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
        PGDB = psycopg2.connect(parameter)
        Cur = PGDB.cursor()
        for i, r in enumerate(df.itertuples()):
            driver.implicitly_wait(5)
            driver.find_element(By.XPATH, '//*[@id="target1"]/div/div/div[1]/div[2]/div[3]/div[1]/div/div/div/div/input').clear()
            driver.implicitly_wait(5)
            driver.find_element(By.XPATH, '//*[@id="target1"]/div/div/div[1]/div[2]/div[3]/div[1]/div/div/div/div/input').send_keys(r.suppliers_code)
            driver.implicitly_wait(5)
            driver.find_element(By.XPATH, '//*[@id="target1"]/div/div/div[3]/div[2]/button').click()
            driver.implicitly_wait(5)
            time.sleep(1.5)
            elem = driver.find_elements(By.XPATH, '//*[@id="PaymentRequestsReportsIndexPage"]/div/div/div[3]/div[4]/div/div/div[1]/div[2]/table/tbody/tr')
            for n, row in enumerate(elem):
                ans_l = []
                try:
                    year = driver.find_element(By.XPATH, f'//*[@id="PaymentRequestsReportsIndexPage"]/div/div/div[3]/div[4]/div/div/div[1]/div[2]/table/tbody/tr[{n + 1}]/td[11]/div').text
                    ans_l.append(year)
                    name = driver.find_element(By.XPATH, f'//*[@id="PaymentRequestsReportsIndexPage"]/div/div/div[3]/div[4]/div/div/div[1]/div[2]/table/tbody/tr[{n + 1}]/td[4]/div').text
                    ans_l.append(name)
                    no = name.replace("(", "").replace(")", "")
                    no = no[-4:]
                    ans_l.append(no)
                    code = driver.find_element(By.XPATH, f'//*[@id="PaymentRequestsReportsIndexPage"]/div/div/div[3]/div[4]/div/div/div[1]/div[2]/table/tbody/tr[{n + 1}]/td[12]/div').text
                    ans_l.append(code)
                    money = driver.find_element(By.XPATH, f'//*[@id="PaymentRequestsReportsIndexPage"]/div/div/div[3]/div[4]/div/div/div[1]/div[2]/table/tbody/tr[{n + 1}]/td[20]/div/span').text
                    money = money.replace(",", "")
                    ans_l.append(money)
                    tax = Decimal((int(money) / (1 + float(r.tax))))
                    tax = tax.quantize(Decimal('0'), rounding=ROUND_HALF_UP)
                    ans_l.append(int(tax))
                    try:
                        remarks = driver.find_element(By.XPATH, f'//*[@id="PaymentRequestsReportsIndexPage"]/div/div/div[3]/div[4]/div/div/div[1]/div[2]/table/tbody/tr[{n + 1}]/td[15]/div/div/div/span').text
                        ans_l.append(remarks)
                    except Exception as ex:
                        ans_l.append("")
                    Cur.execute(sql, ans_l)
                except Exception as ex:
                    continue
        PGDB.commit()
        Cur.close()
        PGDB.close()
        driver.close()
        driver.quit()
        # 確認画面
        sub_win_2 = tkinter.Tk()
        sub_win_2.title("請求書金額確認")
        sub_win_2.geometry("1350x700")
        sub_frm_2 = ttk.Frame(sub_win_2)
        sub_frm_2.place(x=0, y=0, width=1350, height=700)
        l_tree = ["計上月", "取引先コード", "取引先", "登録番号", "税抜金額", "税込金額", "備考"]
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
        tree.place(x=10, y=50, height=600, width=1330)
        scroll = tkinter.Scrollbar(tree, orient=tkinter.VERTICAL, command=tree.yview)
        scroll.pack(side=tkinter.RIGHT, fill="y")
        tree["yscrollcommand"] = scroll.set
        scroll2 = tkinter.Scrollbar(tree, orient=tkinter.HORIZONTAL, command=tree.xview)
        scroll2.pack(side=tkinter.BOTTOM, fill="x")
        tree["xscrollcommand"] = scroll2.set
        tree.delete(*tree.get_children())
        df = pandas.read_sql(sql=text('SELECT * FROM t_price.billing_amount_tokium'), con=engine.connect())
        df = df[["appropriation_year", "code", "suppliers", "registration_number", "amount_excluding_tax", "money",
                 "remarks"]].copy().fillna("")
        i = 0
        for r in df.itertuples(index=False):
            tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
            if i & 1:
                tree.tag_configure(i, background="#CCFFFF")
            i = i + 1
        sub_btn1 = ttk.Button(sub_frm_2, text="削除", width=100, command=btn1_click)
        sub_btn1.place(x=1200, y=650, width=100, height=30, anchor=tkinter.NW)
        sub_btn2 = ttk.Button(sub_frm_2, text="登録", width=100, command=btn2_click)
        sub_btn2.place(x=1200, y=10, width=100, height=30, anchor=tkinter.NW)
        sub_frm_2.columnconfigure(0, weight=1)
        sub_frm_2.rowconfigure(0, weight=1)
        sub_frm_2.columnconfigure(1, weight=1)
        # 最大化ボタンを無効にする
        sub_win_2.resizable(False, False)
        sub_frm_2.mainloop()
    except Exception as ex:
        from program import p_error_proc
        p_error_proc.open(ex)
