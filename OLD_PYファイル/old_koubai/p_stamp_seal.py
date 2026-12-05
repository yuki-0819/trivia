import os
import io
import datetime
from tkinter import messagebox
import getpass
import socket
import time

import psycopg2
import pandas as pd
from sqlalchemy import create_engine, text
from sqlalchemy.orm.session import sessionmaker
from PIL import Image, ImageTk, ImageDraw, ImageFont

from program import p_db_conn


# 生成
def open(b_name, u_name):
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y, engine_kp01_a = p_db_conn.open()
    try:
        df = pd.read_sql(sql=text('SELECT * FROM m_system.keep_place'), con=engine.connect())
        df = df[(df['keep_name'] == "フォントファイル")]
        t_font = ""
        for r in df.itertuples():
            t_font = r.keep_address
            break
        base_W, base_H = (320, 320)
        moji_Upper = b_name
        moji_Lower = u_name
        yohaku = 10

        image = Image.new('RGBA', (base_W, base_H), 'white')
        image.putalpha(0)
        d = ImageDraw.Draw(image)

        d.ellipse([(yohaku, yohaku), (base_W - yohaku, base_H - yohaku)], outline='red', width=6)  # 円を描画

        # はんこ上部の文字を入れる
        adjust = 9
        hight = (((base_H - yohaku * 2) / 3) * 1) + yohaku
        d.line([(0 + yohaku + adjust, hight), (base_W - yohaku - adjust, hight)], fill='red', width=6)  # よこ線を入れる

        fontpath = t_font + r"\meiryob.ttc"
        font = ImageFont.truetype(fontpath, 50)
        moji_W = d.textlength(moji_Upper, font=font)
        moji_H = 60
        moji_W = (base_W / 2) - (moji_W / 2)
        moji_H = hight - moji_H - yohaku
        d.text((moji_W, moji_H), moji_Upper, font=font, fill='red')

        hight = (((base_H - yohaku * 2) / 3) * 2) + yohaku
        d.line([(0 + yohaku + adjust, hight), (base_W - yohaku - adjust, hight)], fill='red', width=6)  # よこ線を入れる

        # 日付を入れる
        now = time.localtime()
        date = time.strftime('%y/%m/%d', now)

        fontpath = t_font + r"\meiryob.ttc"
        font = ImageFont.truetype(fontpath, 50)
        moji_W = d.textlength(date, font=font)
        moji_H = 60
        moji_W = (base_W / 2) - (moji_W / 2)
        moji_H = (base_H / 2) - (moji_H / 2)
        d.text((moji_W, moji_H), date, font=font, fill='red')

        # はんこ下部の文字を入れる
        fontpath = t_font + r"\meiryob.ttc"
        font = ImageFont.truetype(fontpath, 50)
        moji_W = d.textlength(moji_Lower, font=font)
        moji_H = 60
        moji_W = (base_W / 2) - (moji_W / 2)
        moji_H = hight + yohaku
        d.text((moji_W, moji_H), moji_Lower, font=font, fill='red')

        save_file = os.getcwd() + r'\program\temp\temp_stamp_' + str(b_name) + "_" + str(u_name)
        image.save(save_file + '.png')
        return save_file + '.png'
    except Exception as ex:
        from program import p_error_proc
        p_error_proc.open(ex)


def open_2(b_name, u_name):
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y, engine_kp01_a = p_db_conn.open()
    try:
        df = pd.read_sql(sql=text('SELECT * FROM m_system.keep_place'), con=engine.connect())
        df = df[(df['keep_name'] == "フォントファイル")]
        t_font = ""
        for r in df.itertuples():
            t_font = r.keep_address
            break
        base_W, base_H = (320, 320)
        moji_Lower = u_name
        yohaku = 10
        image = Image.new('RGBA', (base_W, base_H), 'white')
        image.putalpha(0)
        d = ImageDraw.Draw(image)
        d.ellipse([(yohaku, yohaku), (base_W - yohaku, base_H - yohaku)], outline='red', width=10)  # 円を描画
        hight = 130
        fontpath = t_font + r"\meiryob.ttc"
        font = ImageFont.truetype(fontpath, 70)
        moji_H = 0
        moji_H = hight - moji_H - yohaku
        moji_count = len(moji_Lower)
        moji_H = moji_H / moji_count
        for n in range(moji_count):
            d.text((120, moji_H * (1 + n) + yohaku), moji_Lower[0 + n:1 + n], font=font, fill='red')
            yohaku += 10 * moji_count
        save_file = os.getcwd() + r'\program\temp\temp_stamp_' + str(b_name) + "_" + str(u_name)
        image.save(save_file + '.png')
        return save_file + '.png'
    except Exception as ex:
        from program import p_error_proc
        p_error_proc.open(ex)
