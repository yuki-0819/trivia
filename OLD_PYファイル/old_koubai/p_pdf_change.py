import os
import re
import tkinter
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
from tkinter import font
import tkinter.filedialog
import tkinter.simpledialog as simpledialog
import openpyxl
from PIL import Image, ImageTk
import PyPDF2
import pdfminer
from pdfminer.high_level import extract_text
import fitz
import cv2
import pytesseract

#if __name__ == '__main__':
def open():
    # PDFファイルのパス
    messagebox.showinfo("開始", "読み取りを行いたいPDFファイルを選択してください")
    FTyp = [("PDFファイル", "*.pdf;")]
    IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
    pdf_path = tkinter.filedialog.askopenfilename(filetypes=FTyp, initialdir=IDir)
    if len(pdf_path) == 0:
        messagebox.showinfo("中止", "選択をキャンセルしました")
        return
    # PyMuPDFを使用してPDFを開く
    pdf_file = fitz.open(pdf_path)
    # Excelブックを作成
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    pytesseract.pytesseract.tesseract_cmd = r'C:\Program Files\Tesseract-OCR\tesseract.exe'
    os.environ['TESSERACT_CMD'] = r'C:\Program Files\Tesseract-OCR\tesseract.exe'
    # 各ページのテキストを抽出し、Excelに書き込む
    for page_num in range(pdf_file.page_count):
        page = pdf_file.load_page(page_num)
        pix = page.get_pixmap(matrix=fitz.Matrix(3.0, 3.0)) # 解像度変更
        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        text = pytesseract.image_to_string(img, lang='jpn', config='--psm 12 --oem 1',) # lang='jpn_vert' 縦書き日本語 lang='jpn' 横書き日本語
        sheet.cell(row=1, column=page_num + 1, value=text)
    # Excelファイルのパス
    time = "PDF_change_"
    Save_file = tkinter.filedialog.asksaveasfilename(initialfile=time, initialdir=IDir,title="保存箇所選択", filetypes=[("Excelファイル", "*.xlsx")])
    excel_path = Save_file + ".xlsx"
    # Excelファイルを保存する
    workbook.save(excel_path)
    # ファイルを閉じる
    pdf_file.close()
    messagebox.showinfo("完了", "処理完了")