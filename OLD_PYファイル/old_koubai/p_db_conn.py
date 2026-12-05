import os
import io

import oracledb
from sqlalchemy import create_engine, text
from sqlalchemy.pool import NullPool
import pandas as pd


def open():
    file = os.getcwd() + r'\config\db_conn_conf.txt'
    with io.open(fr'{file}', mode='r', encoding='utf-8') as f:
        lines = f.readlines()
        host = lines[0].strip().replace("host=", "")
        dbname = lines[1].strip().replace("database=", "")
        user = lines[2].strip().replace("user=", "")
        password = lines[3].strip().replace("password=", "")
        port = lines[4].strip().replace("port=", "")
        host_hpbt = lines[7].strip().replace("host=", "")
        dbname_hpbt = lines[8].strip().replace("database=", "")
        user_hpbt = lines[9].strip().replace("user=", "")
        password_hpbt = lines[10].strip().replace("password=", "")
        port_hpbt = lines[11].strip().replace("port=", "")
        host_kics = lines[14].strip().replace("host=", "")
        dbname_kics = lines[15].strip().replace("service_name=", "")
        user_kics = lines[16].strip().replace("user=", "")
        password_kics = lines[17].strip().replace("password=", "")
        port_kics = lines[18].strip().replace("port=", "")
        host_str = lines[21].strip().replace("host=", "")
        dbname_str = lines[22].strip().replace("service_name=", "")
        user_str = lines[23].strip().replace("user=", "")
        password_str = lines[24].strip().replace("password=", "")
        port_str = lines[25].strip().replace("port=", "")
        host_kp00_h = lines[28].strip().replace("host=", "")
        dbname_kp00_h = lines[29].strip().replace("service_name=", "")
        user_kp00_h = lines[30].strip().replace("user=", "")
        password_kp00_h = lines[31].strip().replace("password=", "")
        port_kp00_h = lines[32].strip().replace("port=", "")
        host_kp01_k = lines[35].strip().replace("host=", "")
        dbname_kp01_k = lines[36].strip().replace("service_name=", "")
        user_kp01_k = lines[37].strip().replace("user=", "")
        password_kp01_k = lines[38].strip().replace("password=", "")
        port_kp01_k = lines[39].strip().replace("port=", "")
        host_kp00_y = lines[42].strip().replace("host=", "")
        dbname_kp00_y = lines[43].strip().replace("service_name=", "")
        user_kp00_y = lines[44].strip().replace("user=", "")
        password_kp00_y = lines[45].strip().replace("password=", "")
        port_kp00_y = lines[46].strip().replace("port=", "")
        host_kp01_a = lines[49].strip().replace("host=", "")
        dbname_kp01_a = lines[50].strip().replace("service_name=", "")
        user_kp01_a = lines[51].strip().replace("user=", "")
        password_kp01_a = lines[52].strip().replace("password=", "")
        port_kp01_a = lines[53].strip().replace("port=", "")
    parameter = f"host={host} port={port} dbname={dbname} user={user} password={password}"
    engine = create_engine(f'postgresql://{user}:{password}@{host}:{port}/{dbname}?client_encoding=utf8',
                           isolation_level="AUTOCOMMIT", poolclass=NullPool)
    df = pd.read_sql(sql=text('SELECT * FROM m_system.keep_place'), con=engine.connect())
    df = df[(df['keep_name'] == "オラクルインスタンスクライアント保存場所")]
    addr = ""
    for r in df.itertuples():
        addr = r.keep_address
        break
    oracledb.init_oracle_client(lib_dir=addr)  # lib_dir=addr
    engine_hpbt = create_engine(f'oracle+oracledb://{user_hpbt}:{password_hpbt}@{host_hpbt}:{port_hpbt}/{dbname_hpbt}',
                                isolation_level="AUTOCOMMIT", poolclass=NullPool)
    engine_kics = create_engine(f'oracle+oracledb://{user_kics}:{password_kics}@{host_kics}:{port_kics}/{dbname_kics}',
                                isolation_level="AUTOCOMMIT", poolclass=NullPool)
    engine_str = create_engine(f'oracle+oracledb://{user_str}:{password_str}@{host_str}:{port_str}/{dbname_str}',
                                isolation_level="AUTOCOMMIT", poolclass=NullPool)
    engine_kp00_h = create_engine(f'oracle+oracledb://{user_kp00_h}:{password_kp00_h}@{host_kp00_h}:{port_kp00_h}/{dbname_kp00_h}',
                                isolation_level="AUTOCOMMIT", poolclass=NullPool)
    engine_kp01_k = create_engine(f'oracle+oracledb://{user_kp01_k}:{password_kp01_k}@{host_kp01_k}:{port_kp01_k}/{dbname_kp01_k}',
                                isolation_level="AUTOCOMMIT", poolclass=NullPool)
    engine_kp00_y = create_engine(f'oracle+oracledb://{user_kp00_y}:{password_kp00_y}@{host_kp00_y}:{port_kp00_y}/{dbname_kp00_y}',
                                  isolation_level="AUTOCOMMIT", poolclass=NullPool)
    engine_kp01_a = create_engine(f'oracle+oracledb://{user_kp01_a}:{password_kp01_a}@{host_kp01_a}:{port_kp01_a}/{dbname_kp01_a}',
                                  isolation_level="AUTOCOMMIT", poolclass=NullPool)
    return parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y, engine_kp01_a
