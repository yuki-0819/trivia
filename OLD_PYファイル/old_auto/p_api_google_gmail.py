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
from dateutil.relativedelta import relativedelta
import numpy
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from google.auth.transport.requests import Request
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError

from program_flag import p_db_conn


def go_open():
    (parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y,
     engine_kp01_a) = p_db_conn.open()
    df = pd.read_sql(sql=text('SELECT * FROM m_system.keep_place'), con=engine.connect())
    df = df[(df['keep_name'] == "Tokenファイル_linux")]
    addr = ""
    for r in df.itertuples():
        addr = str(r.keep_address)
        break
    # 認証とサービスの設定
    SCOPES = ['https://www.googleapis.com/auth/drive', 'https://www.googleapis.com/auth/gmail.modify']
    creds = None
    if os.path.exists(addr + r'/token.json'):
        creds = Credentials.from_authorized_user_file(addr + r'/token.json', SCOPES)
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            flow = InstalledAppFlow.from_client_secrets_file(addr + r'/credentials.json', SCOPES)
            creds = flow.run_local_server(port=0)
        file = addr + r'/token.json'
        with open(file, 'w') as token:
            token.write(creds.to_json())
    try:
        # Gmail APIサービスの構築
        service = build('gmail', 'v1', credentials=creds)
        return service
    except HttpError as error:
        ans = "NG"
        return ans