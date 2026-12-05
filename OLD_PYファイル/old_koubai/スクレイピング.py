import os
import sys
import re
import io
import csv
import datetime
import time
import locale
import calendar
import tkinter
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
from tkinter import font
import tkinter.filedialog
import tkinter.simpledialog as simpledialog
import psycopg2
from psycopg2 import extras
import openpyxl
from openpyxl.styles.borders import Border, Side
from openpyxl.styles import Font
from openpyxl.chart import BarChart, Reference, Series, RadarChart, LineChart, PieChart, ProjectedPieChart
from openpyxl.formatting.rule import Rule, ColorScaleRule, CellIsRule, FormulaRule, ColorScale, FormatObject, IconSet
from openpyxl.styles import Color, PatternFill, Alignment
from openpyxl.drawing.image import Image
#from openpyxl.utils import clean
import xlwings
import pandas
import pandas as pd
import numpy
from sqlalchemy import create_engine, text
from sqlalchemy.orm.session import sessionmaker
#import docx
import pyocr
from PIL import Image, ImageTk
from pdf2image import convert_from_path
import PyPDF2
import pdfminer
from pdfminer.high_level import extract_text
import fitz
import cv2
import pytesseract
#import speech_recognition
import struct
from selenium import webdriver
from selenium.webdriver.common.keys import Keys as Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.by import By
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.support.select import Select
from selenium.webdriver.chrome.service import Service as ChromeService
from selenium.webdriver.common.action_chains import ActionChains
from webdriver_manager.chrome import ChromeDriverManager
import shutil
import pywinauto
from pywinauto import Desktop
import pywinauto.mouse as mouse
import pywinauto.keyboard as keyboard
from pywinauto import Application
#from pywinauto import Recorder
import platform
from smb.SMBConnection import SMBConnection
import matplotlib
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg, NavigationToolbar2Tk
from matplotlib.figure import Figure
import japanize_matplotlib
from tqdm import tqdm
import math
import traceback
import oracledb
oracledb.init_oracle_client()
import pprint
import requests
from bs4 import BeautifulSoup

# アマゾン検索
def btn1_click():
    wb = openpyxl.Workbook()
    sheet_names = wb.sheetnames
    wb.remove(wb[sheet_names[0]])
    # 検索キーワード
    list = []
    for r in tb_l_a:
        r = r.get()
        if r == '':
            continue
        list.append(r)
    i = 0
    for keyword in list:
        # 検索キーワード
        # 検索結果ページのURLを生成する関数
        def generate_url(keyword, page):
            url = f'https://www.amazon.co.jp/s?k={keyword}&page={page}'
            return url
        # 商品情報を取得する関数
        def get_product_info(product):
            # 商品名
            name = product.h2.a.span.text.strip()
            # 金額
            try:
                price = int(product.find('span', {'class': 'a-price-whole'}).text.replace(',', ''))
            except:
                price = int(0)
            # アドレス
            address = 'https://www.amazon.co.jp' + product.h2.a.get('href')
            return name, price, address
        # スクレイピングするページ数
        num_pages = 5
        # 商品情報を格納するリスト
        products = []
        # スクレイピングで使用するヘッダー情報
        headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/58.0.3029.110 Safari/537.36 Edge/16.16299'}
        # 各ページをスクレイピングする
        for page in range(1, num_pages + 1):
            url = generate_url(keyword, page)
            r = requests.get(url, headers=headers)
            soup = BeautifulSoup(r.content, 'html.parser')
            # 商品情報を取得する
            for product in soup.find_all('div', {'data-component-type': 's-search-result'}):
                name, price, address = get_product_info(product)
                products.append([name, price, address])
        # 金額でソートする
        products.sort(key=lambda x: x[1])
        # Excelに書き込む
        ws = wb.create_sheet(index=i, title="アマゾン検索結果_" + keyword)
        i += 1
        # ヘッダー
        ws.append(['商品名', '金額', 'アドレス'])
        # 商品情報を書き込む
        for product in products:
            ws.append(product)
        i += 1
    # Excelファイルを保存する
    IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
    Save_file = tkinter.filedialog.asksaveasfilename(initialfile="スクレイピング_アマゾン", initialdir=IDir, title="保存箇所選択", filetypes=[("Excelファイル", "*.xlsx")])
    excel_path = Save_file + ".xlsx"
    wb.save(excel_path)
    messagebox.showinfo("完了", "処理完了")
# モノタロウ検索
def btn2_click():
    wb = openpyxl.Workbook()
    sheet_names = wb.sheetnames
    wb.remove(wb[sheet_names[0]])
    # 検索キーワード
    list = []
    for r in tb_l_mo:
        r = r.get()
        if r == '':
            continue
        list.append(r)
    # 検索ワードとページ数を指定
    i = 0
    for keyword in list:
        # モノタロウの検索結果ページのURL（商品名、価格、アドレスを含む）
        url = "https://www.monotaro.com/s/q-{0}/?sort={1}"
        # ソート順（価格の安い順）
        sort_order = "price"
        # Excelファイルに出力するデータ（商品名、価格、アドレス）
        output_data = []
        # ページ数
        page_num = 1
        # タイトル行を出力するフラグ
        title_written = False
        # ページ番号が指定した数以上になるまで繰り返す
        # スクレイピングで使用するヘッダー情報
        headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/111.0.0.0 Safari/537.36 Edg/111.0.1661.62'}
        while True:
            # 検索結果ページのURLを生成する
            page_url = url.format(keyword, sort_order,)
            # ページを取得する
            response = requests.get(page_url, headers=headers)
            # BeautifulSoupでHTMLを解析する
            soup = BeautifulSoup(response.content, "html.parser")
            # 商品情報が含まれる要素を取得する
            items = soup.find_all('div', {'class': 'l-MainWrapper'})
            # 商品情報を取得する
            for item in items:
                # 商品名を取得する
                name = item.select_one("BrandText BrandText--SearchResultImage span").text.strip()
                # 価格を取得する
                price = item.select_one("Price Price--Md span").text.strip()
                # アドレスを取得する
                address = item.select_one("href a").text.strip()
                # 出力データに追加する
                output_data.append([name, price, address])
            # 次のページが存在するかどうかを判定する
            next_link = soup.select_one(".mod_pager .btn_next")
            if not next_link:
                break
            # ページ番号を更新する
            page_num += 1
        # 出力データをExcelファイルに書き込む
        ws = wb.create_sheet(index=i, title="モノタロウ検索結果_" + keyword)
        i += 1
        for row in output_data:
            # タイトル行を出力する
            if not title_written:
                ws.append(["商品名", "価格", "アドレス"])
                title_written = True
            # データ行を出力する
            ws.append(row)
    # Excelファイルを保存する
    IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
    Save_file = tkinter.filedialog.asksaveasfilename(initialfile="スクレイピング_モノタロウ", initialdir=IDir,
                                                     title="保存箇所選択", filetypes=[("Excelファイル", "*.xlsx")])
    excel_path = Save_file + ".xlsx"
    wb.save(excel_path)
    messagebox.showinfo("完了", "処理完了")
# ミスミ検索
def btn3_click():
    wb = openpyxl.Workbook()
    sheet_names = wb.sheetnames
    wb.remove(wb[sheet_names[0]])
    # 検索キーワード
    list = []
    for r in tb_l_m:
        r = r.get()
        if r == '':
            continue
        list.append(r)
    i = 0
    # 検索ワードを入力
    for keyword in list:
        # 検索キーワードとURLの設定
        url = f"https://jp.misumi-ec.com/vona2/result/?Keyword={keyword}&searchType=product&searchFlow=results&IsSupportPage=1"
        # ページのHTMLを取得
        r = requests.get(url)
        html = r.content
        soup = BeautifulSoup(html, "html.parser")
        # 検索結果の商品一覧を取得
        results = soup.select(".product_data_container")
        # 商品情報を取得してリストに格納
        items = []
        for result in results:
            item = {}
            item["name"] = result.select_one(".product_name").text.strip()
            item["price"] = result.select_one(".product_price").text.strip()
            item["link"] = f"https://jp.misumi-ec.com{result.select_one('.product_name a')['href']}"
            items.append(item)
        # データフレームに変換して金額でソート
        df = pd.DataFrame(items)
        df["price"] = df["price"].str.replace(",", "").astype(int)
        df = df.sort_values("price")
        # Excelに書き込む
        Array = df.values.tolist()
        Sheet = wb.create_sheet(index=i, title="ミスミ検索結果_" + keyword)
        Sheet.cell(row=1, column=1, value="商品名")
        Sheet.cell(row=1, column=2, value="金額")
        Sheet.cell(row=1, column=3, value="アドレス")
        i += 1
        for y, row in enumerate(Array):
            for x, cell in enumerate(row):
                Sheet.cell(row=2 + y, column=1 + x, value=Array[y][x])
    IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
    Save_file = tkinter.filedialog.asksaveasfilename(initialfile="スクレイピング_ミスミ", initialdir=IDir, title="保存箇所選択",
                                                     filetypes=[("Excelファイル", "*.xlsx")])
    excel_path = Save_file + ".xlsx"
    wb.save(excel_path)
    messagebox.showinfo("完了", "処理完了")
# 全検
def btn4_click():
    print()
sub_win_1 = tkinter.Tk()
sub_win_1.title("一般消耗品スクレイピング")
sub_win_1.geometry("1300x700")
sub_frm_1 = ttk.Frame(sub_win_1)
sub_frm_1.place(x=0, y=0, width=1300, height=700)
lb1 = ttk.Label(sub_frm_1, text="アマゾン", font=("", 12))
lb1.place(x=130, y=10, width=100, height=30, anchor=tkinter.NW)
lb2 = ttk.Label(sub_frm_1, text="モノタロウ", font=("", 12))
lb2.place(x=420, y=10, width=100, height=30, anchor=tkinter.NW)
lb3 = ttk.Label(sub_frm_1, text="ミスミ", font=("", 12))
lb3.place(x=740, y=10, width=100, height=30, anchor=tkinter.NW)
lb4 = ttk.Label(sub_frm_1, text="全検", font=("", 12))
lb4.place(x=1050, y=10, width=100, height=30, anchor=tkinter.NW)
y = 0
tb_l_a = []
tb_l_mo = []
tb_l_m = []
tb_l_z = []
for i in range(10):
    tb_a = tk.Entry(sub_frm_1, font=("", 12))
    tb_a.insert(0, '')
    tb_a.place(x=10, y=50 + y, width=300, height=30, anchor=tkinter.NW)
    tb_l_a.append(tb_a)
    tb_mo = tk.Entry(sub_frm_1, font=("", 12))
    tb_mo.insert(0, '')
    tb_mo.place(x=320, y=50 + y, width=300, height=30, anchor=tkinter.NW)
    tb_l_mo.append(tb_mo)
    tb_m = tk.Entry(sub_frm_1, font=("", 12))
    tb_m.insert(0, '')
    tb_m.place(x=630, y=50 + y, width=300, height=30, anchor=tkinter.NW)
    tb_l_m.append(tb_m)
    tb_z = tk.Entry(sub_frm_1, font=("", 12))
    tb_z.insert(0, '')
    tb_z.place(x=940, y=50 + y, width=300, height=30, anchor=tkinter.NW)
    tb_l_z.append(tb_z)
    y += 40
app_btn1 = ttk.Button(sub_frm_1, text="検索", width=20, command=btn1_click)
app_btn1.place(x=200, y=450, width=50, height=30, anchor=tkinter.NW)
app_btn2 = ttk.Button(sub_frm_1, text="検索", width=20, command=btn2_click)
app_btn2.place(x=530, y=450, width=50, height=30, anchor=tkinter.NW)
app_btn3 = ttk.Button(sub_frm_1, text="検索", width=20, command=btn3_click)
app_btn3.place(x=830, y=450, width=50, height=30, anchor=tkinter.NW)
app_btn4 = ttk.Button(sub_frm_1, text="検索", width=20, command=btn4_click)
app_btn4.place(x=1150, y=450, width=50, height=30, anchor=tkinter.NW)
sub_frm_1.columnconfigure(0, weight=1)
sub_frm_1.rowconfigure(0, weight=1)
sub_frm_1.columnconfigure(1, weight=1)
sub_win_1.mainloop()
