import os
import base64
import io

import psycopg2
import psycopg2 as pg
from sqlalchemy import create_engine, text
from sqlalchemy.pool import NullPool
from sqlalchemy.orm.session import sessionmaker
import pandas
import pandas as pd
import numpy
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from google.auth.transport.requests import Request
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders

from program_flag import p_db_conn, p_api_google_gmail

def api_open(to_l, cc_l, bcc_l, to_use, send_l, plus, no):  # 宛先、観覧、匿名、件名・本文、添付、追加文章、署名No
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y, engine_kp01_a = p_db_conn.open()
    service = p_api_google_gmail.go_open()
    if service == "NG":
        exit()
    to = to_l  # 受信者のメールアドレスに置き換えてください
    cc = cc_l  # CCのメールアドレスに置き換えてください
    bcc = bcc_l  # BCCのメールアドレスに置き換えてください
    df = pd.read_sql(sql=text('SELECT * FROM t_automatic_processing.mail_auto_send_text'), con=engine.connect())
    df = df[(df['to_use'] == to_use)]
    subject = ""
    txt = ""
    for r in df.itertuples():
        subject = r.subject
        txt = r.mail_text
        break
    df = pd.read_sql(sql=text('SELECT * FROM t_automatic_processing.mail_signature'), con=engine.connect())
    df = df[(df['no'] == no)]
    signature = ""
    for r in df.itertuples():
        signature = r.signature
        break
    body = txt + "\n\n" + plus + "\n\n\n" + signature
    file_paths = send_l  # 添付ファイルのパスをリストで指定してください
    try:
        # メールの作成
        message = MIMEMultipart()
        message['to'] = ", ".join(to)
        message['cc'] = ", ".join(cc)
        message['bcc'] = ", ".join(bcc)
        message['subject'] = subject
        msg = MIMEText(body)
        message.attach(msg)
        # ファイルの添付
        for file_path in file_paths:
            if file_path:
                with open(file_path, 'rb') as f:
                    mime_base = MIMEBase('application', 'octet-stream')
                    mime_base.set_payload(f.read())
                    encoders.encode_base64(mime_base)
                    mime_base.add_header('Content-Disposition', f'attachment; filename={os.path.basename(file_path)}')
                    message.attach(mime_base)
        raw_message = base64.urlsafe_b64encode(message.as_bytes()).decode()
        raw_message = {'raw': raw_message}
        # メールの送信
        send_message = service.users().messages().send(userId="me", body=raw_message).execute()
        print(f"Message Id: {send_message['id']}")
    except HttpError as error:
        from program_flag import p_error_proc
        p_error_proc.open(str(error))
