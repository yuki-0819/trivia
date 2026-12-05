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
from openpyxl.styles import Color, PatternFill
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

#app = Desktop(backend="uia")
#pprint.pprint(app.KICSログイン.print_control_identifiers())
#pprint.pprint(app.KICSログイン.descendants()) # アプリケーションのクラス確認


app_path = "C:\Keylex\KICS\HTR_VAP110.exe bin\KLKC0000.exe"
app = Application(backend='uia').start(app_path, wait_for_idle=True)
main_dlg = app.window(title='KICSログイン')
time.sleep(5)
app = Desktop(backend="uia")
pprint.pprint(app.KICSログイン.print_control_identifiers())
edit = main_dlg.child_window(title="ユーザID", auto_id="txtUsrId", control_type="Edit")
edit.wrapper_object()
edit.set_edit_text("06019")
main_dlg.child_window(title="パスワード", auto_id="txtPsw", control_type="Edit").wrapper_object().set_edit_text("06019")
main_dlg.child_window(title="ﾛｸﾞｲﾝ", auto_id="btnPF_12", control_type="Button").click()



