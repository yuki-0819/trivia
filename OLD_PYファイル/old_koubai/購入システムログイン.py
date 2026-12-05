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
from selenium.webdriver.common.action_chains import ActionChains
#from selenium.webdriver.chrome.service import Service as ChromeService
from selenium.webdriver.chrome import service as fs
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.edge.service import Service as EdgeService
from webdriver_manager.microsoft import EdgeChromiumDriverManager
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


user = tkinter.simpledialog.askstring(title="開始", prompt="処理を開始します。\n下記のテキストボックスに処理を行いたい社員番号を入力してください。")
if user is None:
    exit()
engine = create_engine('postgresql://postgres:postgres@localhost:5432/koubai_db', isolation_level="AUTOCOMMIT")
df1 = pandas.read_sql(sql=text('SELECT * FROM m_login.hi_per_koubai_code'), con=engine.connect())
df1 = df1[(df1['employee_no'] == str(user))]
if df1.empty is True:
    messagebox.showinfo("エラー", "該当の社員が登録されていません。")
    exit()
engine = create_engine('postgresql://postgres:postgres@localhost:5432/koubai_db', isolation_level="AUTOCOMMIT")
# edge（IE）ドライバー
ieOptions = webdriver.IeOptions()
ieOptions.add_additional_option("ie.edgechromium", True)
ieOptions.add_additional_option("ie.edgepath",'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe')
path_driver = os.getcwd() + '\driver\\IEDriverServer.exe'
# ドライバー指定でEdgeブラウザを開く
ie_service = fs.Service(executable_path=path_driver)
driver = webdriver.Ie(service=ie_service, options=ieOptions)
driver.get("http://ksv14/KBYSV_KX/Action.aspx?Action=KLKV0001")
try:
    WebDriverWait(driver, 15).until(EC.presence_of_all_elements_located)
    driver.implicitly_wait(5)
except TimeoutException as te:
    messagebox.showinfo("エラー", "Webページの応答がありません。\n時間をおいてやり直してください。")
    exit()
driver.find_element(By.NAME, 'TXTUSERID').click()
driver.find_element(By.NAME, 'TXTUSERID').send_keys(df1.iat[0, 1])
driver.find_element(By.XPATH, '(//input[@type="password"])[1]').click()
driver.find_element(By.XPATH, '(//input[@type="password"])[1]').send_keys(df1.iat[0, 2])
driver.find_element(By.NAME, 'BTNACT').click()
handle_array = driver.window_handles
driver.switch_to.window(handle_array[0])



driver.close()
driver.quit()