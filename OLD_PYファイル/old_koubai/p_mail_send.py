import os
import tkinter
from tkinter import filedialog, simpledialog, messagebox
import openpyxl
import xlwings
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
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.edge.service import Service as EdgeService
from webdriver_manager.microsoft import EdgeChromiumDriverManager
import pywinauto
import pywinauto.mouse as mouse
import pywinauto.keyboard as keyboard

def open():
    user = tkinter.simpledialog.askstring(title="開始", prompt="処理を開始します。\n下記のテキストボックスに処理を行いたい社員番号を入力してください。")
    if user is None:
        return
    engine = create_engine('postgresql://postgres:postgres@localhost:5432/koubai_db', isolation_level="AUTOCOMMIT")
    df1 = pandas.read_sql(sql=text('SELECT * FROM m_login.g_mail_code'), con=engine.connect())
    df1 = df1[(df1['employee_no'] == str(user))]
    if df1.empty is True:
        messagebox.showinfo("エラー", "該当の社員が登録されていません。")
        return
    engine = create_engine('postgresql://postgres:postgres@localhost:5432/koubai_db', isolation_level="AUTOCOMMIT")
    df2 = pandas.read_sql(sql=text('SELECT * FROM t_automatic_processing.mailing_list'), con=engine.connect())
    df3 = pandas.read_sql(sql=text('SELECT * FROM t_automatic_processing.mail_auto_send_text'), con=engine.connect())
    Answer1 = messagebox.askyesno("確認", "添付ファイルはありますか？")
    if Answer1 is True:
        FTyp = [("Excelファイル", "*.xlsx;*.xls;")]
        IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
        File = tkinter.filedialog.askopenfilename(filetypes=FTyp, initialdir=IDir)
        if File == '':
            Answer1 = False
    # Chromeドライバー
    os.environ['WDM_LOCAL'] = '1'
    driver = webdriver.Chrome(service=ChromeService(ChromeDriverManager().install()))
    driver.get("https://mail.google.com/mail/u/0/h/1p1i8tnm40dxs/")
    try:
        WebDriverWait(driver, 15).until(EC.presence_of_all_elements_located)
        driver.implicitly_wait(5)
    except TimeoutException as te:
        messagebox.showinfo("エラー", "Webページの応答がありません。\n時間をおいてやり直してください。")
        return
    driver.find_element(By.XPATH, '/html/body/div[1]/div[1]/div[2]/div/c-wiz/div/div[2]/div/div[1]/div/form/span/section/div/div/div[1]/div/div[1]/div/div[1]/input').click()
    driver.find_element(By.XPATH, '/html/body/div[1]/div[1]/div[2]/div/c-wiz/div/div[2]/div/div[1]/div/form/span/section/div/div/div[1]/div/div[1]/div/div[1]/input').send_keys(df1.iat[0, 1])
    driver.find_element(By.XPATH, '/html/body/div[1]/div[1]/div[2]/div/c-wiz/div/div[2]/div/div[2]/div/div[1]/div/div/button').click()
    driver.find_element(By.XPATH, '/html/body/div[1]/div[1]/div[2]/div/c-wiz/div/div[2]/div/div[1]/div/form/span/section[2]/div/div/div[1]/div[1]/div/div/div/div/div[1]/div/div[1]/input').click()
    driver.find_element(By.XPATH, '/html/body/div[1]/div[1]/div[2]/div/c-wiz/div/div[2]/div/div[1]/div/form/span/section[2]/div/div/div[1]/div[1]/div/div/div/div/div[1]/div/div[1]/input').send_keys(df1.iat[0, 2])
    driver.find_element(By.XPATH, '/html/body/div[1]/div[1]/div[2]/div/c-wiz/div/div[2]/div/div[2]/div/div[1]/div/div/button').click()
    driver.find_element(By.XPATH, '/html/body/table[2]/tbody/tr/td[1]/table[1]/tbody/tr[1]/td/b/a').click()
    handle_array = driver.window_handles
    driver.switch_to.window(handle_array[0])
    q1 = df2[["auto_to"]].copy()
    q2 = df2[["auto_cc"]].copy()
    q3 = df2[["auto_bcc"]].copy()
    if q1.empty is True and q2.empty is True and q3.empty is True:
        messagebox.showinfo("エラー", "送信に使用するメールアドレスが1つも登録されていません")
        return
    for row in q1.itertuples():
        driver.find_element(By.NAME,'to').send_keys(row.auto_to + ',')
    for row in q2.itertuples():
        driver.find_element(By.NAME, 'cc').send_keys(row.auto_cc + ',')
    for row in q3.itertuples():
        driver.find_element(By.NAME, 'bcc').send_keys(row.auto_bcc + ',')
    q4 = df3[(df3['to_use'] >=int(1))] # 使用用途に応じて数値を変更
    if q4.empty is True:
        messagebox.showinfo("エラー", "送信に使用する件名と本文が登録されていません")
        return
    driver.find_element(By.NAME, 'subject').send_keys(q4.iat[0, 1])
    tb = driver.find_element(By.NAME, 'body').get_attribute("value")
    driver.find_element(By.NAME, 'body').clear()
    driver.find_element(By.NAME, 'body').send_keys(q4.iat[0, 2])
    for i in range(3):
        driver.find_element(By.NAME, 'body').send_keys(Keys.ENTER)
    driver.find_element(By.NAME, 'body').send_keys(tb)
    if Answer1 is True:
        findWindow = lambda: pywinauto.findwindows.find_windows(title=u'開く')[0]
        dialog = pywinauto.timings.wait_until_passes(5, 1, findWindow)
        pwa_app = pywinauto.Application(backend='win32', )
        pwa_app.connect(handle=dialog)
        window = pwa_app[u"開く"]
        tb = window[u"開く(&N):"]
        if tb.is_enabled():
            tb.click()
            edit = window.Edit4
            edit.set_focus()
            edit.set_text(File)
            pwa_app[u"開く"].bottun.click()
    #driver.find_element(By.XPATH, '/html/body/table[2]/tbody/tr/td[2]/table[1]/tbody/tr/td[2]/form/table[1]/tbody/tr/td/input[1]').click()
    driver.close()
    driver.quit()
    messagebox.showinfo("終了","終了")