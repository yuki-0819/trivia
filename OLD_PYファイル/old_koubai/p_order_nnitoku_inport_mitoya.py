import os
import io
import datetime
import socket
import tkinter
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
from tkinter import font
import tkinter.filedialog as filedialog
import tkinter.simpledialog as simpledialog
import getpass

import psycopg2
from psycopg2 import extras
import openpyxl
import xlwings as xw
import pandas
import pandas as pd
import numpy
from sqlalchemy import create_engine, text
from sqlalchemy.pool import NullPool
from sqlalchemy.orm.session import sessionmaker

from program import p_db_conn, p_mail_send_proc, p_stamp_seal

def open():
    parameter, engine, engine_hpbt, engine_kics, engine_str, engine_kp00_h, engine_kp01_k, engine_kp00_y, engine_kp01_a = p_db_conn.open()

    # Ok
    def btn5_click():
        try:
            df = pandas.read_sql(sql=text('SELECT * FROM t_material_order.order_list_alumi_mitoya'),
                                 con=engine.connect()).sort_values('order_number', ascending=True).fillna("")
            if df.empty:
                sub_win_3.destroy()
                sub_win_2.destroy()
                return
            param = pandas.read_sql(sql=text('SELECT * FROM m_system.keep_place'), con=engine.connect())
            param = param[(param['keep_name'] == "帳票フォーマット保存先")]
            addr = ""
            for r in param.itertuples():
                addr = r.keep_address
                break
            open_file = str(addr) + r'\alumi_order_mitoya.xlsx'
            wb = openpyxl.load_workbook(open_file, read_only=False)
            ws = wb['Sheet1']
            ws.cell(row=2, column=15).value = datetime.date.today()
            for i, r in enumerate(df.itertuples()):
                ws.cell(row=19 + i, column=1).value = str(r.order_number)
                ws.cell(row=19 + i, column=2).value = str(r.parts_no)
                ws.cell(row=19 + i, column=3).value = str(r.material_cd)
                ws.cell(row=19 + i, column=4).value = str(r.material_colour)
                ws.cell(row=19 + i, column=5).value = str(r.plate_thickness)
                ws.cell(row=19 + i, column=6).value = str(r.width)
                ws.cell(row=19 + i, column=8).value = str(r.length)
                ws.cell(row=19 + i, column=9).value = str(r.quantity)
                ws.cell(row=19 + i, column=10).value = str(r.deadline_1)
                ws.cell(row=19 + i, column=12).value = str(r.place_of_delivery)
                ws.cell(row=19 + i, column=14).value = str(r.remarks)
            df_stmp = pd.read_sql(sql=text('SELECT * FROM m_code.stamp_create_list'), con=engine.connect())
            #  KLX印生成
            df_stmp_ans = df_stmp[(df_stmp['employee_no'] == str(getpass.getuser())) & (df_stmp['stamp_level'] == "作成")]
            for r in df_stmp_ans.itertuples():
                b_name = r.department
                u_name = r.seal_imprint
                stmp = p_stamp_seal.open(b_name, u_name)
                img_1 = openpyxl.drawing.image.Image(stmp)
                img_1.width = 3 * 22.25
                img_1.height = 2.5 * 19.8
                ws.add_image(img_1, 'L13')
                break
            df_stmp_ans = df_stmp[(df_stmp['stamp_level'] == "審査")]
            for r in df_stmp_ans.itertuples():
                b_name = r.department
                u_name = r.seal_imprint
                stmp = p_stamp_seal.open(b_name, u_name)
                img_2 = openpyxl.drawing.image.Image(stmp)
                img_2.width = 3 * 22.25
                img_2.height = 2.5 * 19.8
                ws.add_image(img_2, 'K13')
                break
            df_stmp_ans = df_stmp[(df_stmp['stamp_level'] == "承認")]
            for r in df_stmp_ans.itertuples():
                b_name = r.department
                u_name = r.seal_imprint
                stmp = p_stamp_seal.open(b_name, u_name)
                img_3 = openpyxl.drawing.image.Image(stmp)
                img_3.width = 3 * 22.25
                img_3.height = 2.5 * 19.8
                ws.add_image(img_3, 'J13')
                break
            # 三刀屋印生成
            df_stmp_ans = df_stmp[(df_stmp['stamp_level'] == "作成_三刀屋")]
            for r in df_stmp_ans.itertuples():
                b_name = r.department
                u_name = r.seal_imprint
                stmp = p_stamp_seal.open_2(b_name, u_name)
                img_1 = openpyxl.drawing.image.Image(stmp)
                img_1.width = 3 * 22.25
                img_1.height = 2.5 * 19.8
                ws.add_image(img_1, 'P13')
                break
            df_stmp_ans = df_stmp[(df_stmp['stamp_level'] == "審査_三刀屋")]
            for r in df_stmp_ans.itertuples():
                b_name = r.department
                u_name = r.seal_imprint
                stmp = p_stamp_seal.open_2(b_name, u_name)
                img_2 = openpyxl.drawing.image.Image(stmp)
                img_2.width = 3 * 22.25
                img_2.height = 2.5 * 19.8
                ws.add_image(img_2, 'O13')
                break
            df_stmp_ans = df_stmp[(df_stmp['stamp_level'] == "承認_三刀屋")]
            for r in df_stmp_ans.itertuples():
                b_name = r.department
                u_name = r.seal_imprint
                stmp = p_stamp_seal.open_2(b_name, u_name)
                img_3 = openpyxl.drawing.image.Image(stmp)
                img_3.width = 3 * 22.25
                img_3.height = 2.5 * 19.8
                ws.add_image(img_3, 'N13')
                break
            """
            img_file = os.getcwd() + r'\program\picture\syounin_ran.png'
            img = openpyxl.drawing.image.Image(img_file)
            img.width = 9 * 22.25
            img.height = 4 * 19.8
            ws.add_image(img, 'J12')
            img_file = os.getcwd() + r'\program\picture\syounin_mitoya_yamamoto.png'
            img = openpyxl.drawing.image.Image(img_file)
            img.width = 2.5 * 22.25
            img.height = 2.5 * 19.8
            ws.add_image(img, 'M13')
            img_file = os.getcwd() + r'\program\picture\syounin_mitoya_yamamoto.png'
            img = openpyxl.drawing.image.Image(img_file)
            img.width = 2.5 * 22.25
            img.height = 2.5 * 19.8
            ws.add_image(img, 'N13')
            """
            param = pandas.read_sql(sql=text('SELECT * FROM m_system.keep_place'), con=engine.connect())
            param = param[(param['keep_name'] == "temp保存場所")]
            addr = ""
            for r in param.itertuples():
                addr = r.keep_address
                break
            save_file = str(addr) + r'\temp_alm_mitoya.xlsx'
            wb.save(save_file)
            IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
            dt = datetime.date.today()
            s_f = tkinter.filedialog.asksaveasfilename(initialfile="注文書_日本特殊塗料_三刀屋金属_" + str(dt),
                                                       initialdir=IDir, title="保存箇所選択",
                                                       filetypes=[("Excelファイル", "*.xlsx")])
            if len(s_f) == 0:
                return
            save = s_f + ".xlsx"
            wb.save(save)
            wb.close()
            app = xw.App(visible=False)
            filename = save_file.replace(".xlsx", ".pdf")
            wb = xw.Book(save_file)
            sheet_names = [sheet.name for sheet in wb.sheets]
            for r in sheet_names:
                wb.to_pdf(path=s_f + ".pdf", include=r, exclude=None, exclude_start_string='#', show=False)
                wb.to_pdf(path=addr + r"\temp_alm_mitoya.pdf", include=r, exclude=None, exclude_start_string='#',
                          show=False)
            wb.close()
            app.quit()
            sub_win_3.destroy()
            sub_win_2.destroy()
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # NG
    def btn6_click():
        try:
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            Cur.execute("delete from t_material_order.order_list_alumi_mitoya;")
            PGDB.commit()
            Cur.close()
            PGDB.close()
            sub_win_3.destroy()
            sub_win_2.destroy()
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 修正
    def btn7_click():
        try:
            c_l = ["order_number", "parts_no", "material_cd", "material_colour", "plate_thickness", "width", "length",
                   "quantity", "deadline_1", "place_of_delivery", "remarks", "processor", "processing_date"]
            PGDB = psycopg2.connect(parameter)
            Cur = PGDB.cursor()
            table_name = "t_material_order.order_list_alumi_mitoya"
            order = tb_l[0].get()
            for i, r in enumerate(tb_l):
                Cur.execute(f'update {table_name} set {c_l[i]} = %s where order_number = %s;', (r.get(), order,))
            PGDB.commit()
            Cur.close()
            PGDB.close()
            df_o = pandas.read_sql(sql=text(f'SELECT * FROM {table_name}'), con=engine.connect())
            df_o = df_o.drop('id', axis=1).fillna("").sort_values('order_number', ascending=True)
            tree.delete(*tree.get_children())
            i = 0
            for r in df_o.itertuples(index=False):
                tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
                if i & 1:
                    tree.tag_configure(i, background="#CCFFFF")
                i = i + 1
            if saved_selection:
                tree.selection_add(saved_selection)
                tree.focus(saved_selection)
                tree.selection_set(saved_selection)
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    # 情報転記
    def on_select(ev):
        try:
            """Treeviewでアイテムが選択された時のコールバック"""
            # 選択されたアイテムの値を取得
            item = tree.focus()
            if item == "":
                return
            values = tree.item(item, "values")
            values = list(values)
            # 値をテキストボックスにセット
            for i, r in enumerate(tb_l):
                r.delete(0, tk.END)
                r.insert(0, values[i])
            global saved_selection
            saved_selection = tree.selection()
        except Exception as ex:
            from program import p_error_proc
            p_error_proc.open(ex)

    try:
        messagebox.showinfo("選択", "インポートするファイル（三刀屋金属より送られてきた注文書）を選んでください\n（読み取りを行うファイルのシート名を「inport」へ変更してください）")
        IDir = os.path.join(os.environ['USERPROFILE'], 'Desktop')
        open_file = tkinter.filedialog.askopenfilename(initialfile="", initialdir=IDir, title="ファイル選択",
                                                       filetypes=[("XLSXファイル", "*.xlsx")])
        if len(open_file) == 0:
            return
        wb = openpyxl.load_workbook(open_file, read_only=False)
        try:
            ws = wb['inport']
        except Exception as ex:
            messagebox.showinfo("エラー", "ファイルの読み取りに失敗しました。\nファイルの内容を確認してください\n（" + str(ex) + ")")
            return
        col_l = ["order_number", "parts_no", "material_cd", "material_colour", "plate_thickness", "width", "length",
                 "quantity", "deadline_1", "place_of_delivery", "remarks"]
        df =pandas.DataFrame(data=None, index=None, columns=col_l)
        dt = datetime.date.today()
        year = dt.strftime('%Y')[2:4]
        month = dt.strftime('%m')
        x = 0
        while ws.cell(row=19 + x, column=2).value != None:
            t_l = []
            for c in range(1, 13):
                if c == 1:
                    if not df.empty:
                        df['order_code_year_month'] = df['order_number'].str.slice(0, 5)
                        df = df[(df['order_code_year_month'] == "M" + str(year) + str(month))].sort_values('order_number', ascending=True)
                        if df.empty:
                            order_no = "M" + str(year) + str(month) + "01"
                            t_l.append(order_no)
                            continue
                        else:
                            df = df.groupby('order_number').last()
                            df.reset_index(inplace=True)
                            on = str(int(df['order_number'].iloc[-1][5:7]))
                            if int(on) >= 1 and int(on) <= 8:
                                order_no = "M" + str(year) + str(month) + "0" + str(int(df['order_number'].iloc[-1][5:7]) + 1)
                                t_l.append(order_no)
                                continue
                            else:
                                order_no = "M" + str(year) + str(month) + str(int(df['order_number'].iloc[-1][5:7]) + 1)
                                t_l.append(order_no)
                                continue
                    else:
                        df_o_hst = pandas.read_sql(sql=text('SELECT * FROM t_material_order.order_hst_nnitoku'), con=engine.connect())
                        df_o_hst['order_code_year_month'] = df_o_hst['order_number'].str.slice(0, 5)
                        df_o_hst = df_o_hst[(df_o_hst['order_code_year_month'] == "M" + str(year) + str(month))].sort_values('order_number', ascending=True)
                        if df_o_hst.empty:
                            order_no = "M" + str(year) + str(month) + "01"
                            t_l.append(order_no)
                            continue
                        else:
                            df_o_hst = df_o_hst.groupby('order_number').last()
                            df_o_hst.reset_index(inplace=True)
                            on = str(int(df_o_hst['order_number'].iloc[-1][5:7]))
                            if int(on) >= 1 and int(on) <= 8:
                                order_no = "M" + str(year) + str(month) + "0" + str(int(df_o_hst['order_number'].iloc[-1][5:7]) + 1)
                                t_l.append(order_no)
                                continue
                            else:
                                order_no = "M" + str(year) + str(month) + str(int(df_o_hst['order_number'].iloc[-1][5:7]) + 1)
                                t_l.append(order_no)
                                continue
                if c == 7:
                    continue
                if c == 9:
                    ans = str(ws.cell(row=19 + x, column=0 + c).value)
                    ans = ans.replace("枚", "")
                    ans = ans.replace("kg", "")
                    ans = ans.replace("KG", "")
                    ans = ans.replace("Kg", "")
                    ans = ans.replace("ｋｇ", "")
                    ans = ans.replace("ＫＧ", "")
                    t_l.append(int(float(ans)))
                    continue
                if c == 10:
                    unix = ws.cell(row=19 + x, column=0 + c).value
                    if type(unix) == datetime.datetime:
                        dt = unix.date()
                        t_l.append(dt)
                    elif type(unix) == int:
                        sDateTime = (datetime.datetime(1899, 12, 30) + datetime.timedelta(unix)).strftime('%Y-%m-%d')
                        t_l.append(sDateTime)
                    else:
                        t_l.append("")
                    continue
                t_l.append(ws.cell(row=19 + x, column=0 + c).value)
            if "order_code_year_month" in df.columns:
                df = df.drop('order_code_year_month', axis=1)
            df.loc[len(df)] = t_l
            x += 1
        PGDB = psycopg2.connect(parameter)
        Cur = PGDB.cursor()
        table_name = "t_material_order.order_list_alumi_mitoya"
        Cur.execute(f"delete from {table_name};")
        PGDB.commit()
        login_name = getpass.getuser()
        dt = datetime.datetime.now()
        for row in df.itertuples():
            t_l = []
            for i, r in enumerate(row):
                if i == 0:
                    continue
                t_l.append(r)
            sql = f'INSERT INTO {table_name} ({", ".join(col_l)}) VALUES ({", ".join(["%s"] * len(col_l))})'
            try:
                Cur.execute(sql, t_l)
                Cur.execute(f'update {table_name} set processor = %s, processing_date = %s where order_number = %s;', (login_name, dt, row.order_number))
            except Exception as ex:
                messagebox.showinfo("エラー", "取込中にエラーが発生しました。\nインポートのデータを確認してください。(" + str(ex) + ")")
                Cur.close()
                PGDB.close()
                wb.colse()
                return
        PGDB.commit()
        Cur.close()
        PGDB.close()
        wb.close()
        sub_win_2 = tkinter.Tk()
        sub_win_2.title("日特向け注文内容確認_三刀屋金属")
        sub_win_2.geometry("1350x700")
        sub_frm_2 = ttk.Frame(sub_win_2)
        sub_frm_2.place(x=0, y=0, width=1350, height=700)
        l_tree = ["注文番号", "部品番号", "材料CD", "材質", "板厚", "横幅", "長さ", "数量", "納期", "納入場所", "備考", "処理者", "処理日"]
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
        tree.place(x=10, y=10, height=640, width=1330, )
        scroll = tkinter.Scrollbar(tree, orient=tkinter.VERTICAL, command=tree.yview)
        scroll.pack(side=tkinter.RIGHT, fill="y")
        tree["yscrollcommand"] = scroll.set
        scroll2 = tkinter.Scrollbar(tree, orient=tkinter.HORIZONTAL, command=tree.xview)
        scroll2.pack(side=tkinter.BOTTOM, fill="x")
        tree["xscrollcommand"] = scroll2.set
        # ツリーでアイテムが選択されたときにon_select関数を呼び出すように設定
        tree.bind("<<TreeviewSelect>>", on_select)
        df_o = pandas.read_sql(sql=text('SELECT * FROM t_material_order.order_list_alumi_mitoya'), con=engine.connect())
        df_o = df_o.drop('id', axis=1).fillna("").sort_values('order_number', ascending=True)
        tree.delete(*tree.get_children())
        i = 0
        for r in df_o.itertuples(index=False):
            tree.insert("", "end", values=r, tags=(str(i),), iid="I" + str(i))
            if i & 1:
                tree.tag_configure(i, background="#CCFFFF")
            i = i + 1
        sub_btn3 = ttk.Button(sub_frm_2, text="OK", width=100, command=btn5_click)
        sub_btn3.place(x=1100, y=650, width=80, height=30, anchor=tkinter.NW)
        sub_btn4 = ttk.Button(sub_frm_2, text="NG", width=100, command=btn6_click)
        sub_btn4.place(x=1200, y=650, width=80, height=30, anchor=tkinter.NW)
        sub_frm_2.columnconfigure(0, weight=1)
        sub_frm_2.rowconfigure(0, weight=1)
        sub_frm_2.columnconfigure(1, weight=1)
        #バツボタンを無効にする
        sub_win_2.protocol('WM_DELETE_WINDOW', lambda: None)
        # 最大化ボタンを無効にする
        sub_win_2.resizable(False, False)
        # 修正入力画面
        tb_l = []
        lb_l_1 = ["注文番号", "部品番号", "材料CD", "材質", "板厚", "横幅", "長さ", "数量", "納期",
                  "納入場所", "備考", "処理者", "処理日"]
        sub_win_3 = tkinter.Tk()
        sub_win_3.title("日特向け注文内容修正_三刀屋金属")
        sub_win_3.geometry("1350x700")
        sub_frm_3 = ttk.Frame(sub_win_3)
        sub_frm_3.place(x=0, y=0, width=1350, height=700)
        y = 0
        for i1 in lb_l_1:
            lb_1 = ttk.Label(sub_frm_3, text=i1, font=("", 15))
            lb_1.place(x=10, y=10 + y, width=150, height=30, anchor=tkinter.NW)
            tb_1 = ttk.Entry(sub_frm_3, font=("", 15))
            tb_1.place(x=160, y=10 + y, width=200, height=30, anchor=tkinter.NW)
            tb_l.append(tb_1)
            y += 40
        sub_btn5 = ttk.Button(sub_frm_3, text="修正", width=100, command=btn7_click)
        sub_btn5.place(x=1200, y=650, width=80, height=30, anchor=tkinter.NW)
        sub_frm_3.columnconfigure(0, weight=1)
        sub_frm_3.rowconfigure(0, weight=1)
        sub_frm_3.columnconfigure(1, weight=1)
        # バツボタンを無効にする
        sub_win_3.protocol('WM_DELETE_WINDOW', lambda: None)
        # 最大化ボタンを無効にする
        sub_win_2.resizable(False, False)
        sub_win_3.resizable(False, False)
        sub_frm_2.mainloop()
        sub_frm_3.mainloop()
    except Exception as ex:
        from program import p_error_proc
        p_error_proc.open(ex)
