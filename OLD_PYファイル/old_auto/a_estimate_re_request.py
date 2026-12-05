import datetime

import mdl_function_list_linux as function


def proc_open():

    table_name = "t_consumables_order.estimate_request_ans"
    table_name_addr = "m_code.address_list"
    col_l = 'estimate_re_request, requested_by, requester, orgnl_id, item_name, model, item_maker'
    col_l_addr = 'mail_send_estimate_answer, office_name, address, mail_address'
    try:
        text_d = {'estimate_re_request': "ON"}
        match_d = {'estimate_re_request': "comp"}
        df = function.df_read_sql_con(table_name=table_name, columns=col_l, text_dct_where=text_d,
                                      text_match_conditions=match_d)
        df_addr = function.df_read_sql_con(table_name=table_name_addr, columns=col_l_addr)
    except Exception as ex:
        proc = function.error_proc_linux(contents=str(ex), er_code="ER004", end_process="return")
        return proc
    try:
        req_l = []
        for r in df.itertuples():
            req_l.append(r.requested_by)
        req_l = sorted(list(set(req_l)))
        df_addr_to_ans = df_addr[(df_addr['mail_send_estimate_answer'] == "to")]
        df_addr_cc_ans = df_addr[(df_addr['mail_send_estimate_answer'] == "cc")]
        df_addr_bcc_ans = df_addr[(df_addr['mail_send_estimate_answer'] == "bcc")]
        send_l = []
    except Exception as ex:
        proc = function.error_proc_linux(contents=str(ex), er_code="ER020", end_process="return")
        return proc
    for v in req_l:
        try:
            df_ans = df[(df['requested_by'] == v)]
            name_l = []
            for r in df_ans.itertuples():
                name_l.append(r.requester)
            name_l = sorted(list(set(name_l)))
        except Exception as ex:
            proc = function.error_proc_linux(contents=str(ex), er_code="ER020", end_process="return")
            return proc
        for name in name_l:
            try:
                df_name_ans = df_ans[(df_ans['requester'] == name)]
                plus = "「見積り依頼物品」\n\n"
                to_l = []
                cc_l = []
                bcc_l = []
                # メーカー宛先追加
                df_addr_ans = df_addr[(df_addr['office_name'] == v) & (df_addr['address'].str.startswith("物品見積もり依頼用"))]
                for r in df_addr_ans.itertuples():
                    to_l.append(r.mail_address)
                for r in df_addr_to_ans.itertuples():
                    to_l.append(r.mail_address)
                for r in df_addr_cc_ans.itertuples():
                    cc_l.append(r.mail_address)
                for r in df_addr_bcc_ans.itertuples():
                    bcc_l.append(r.mail_address)
                for row in df_name_ans.itertuples():
                    plus += "見積りID：" + str(row.orgnl_id) + "　　" + "品名：" + str(row.item_name) + "　　"
                    plus += "仕様・型式：" + str(row.model) + "　　" + "メーカー：" + str(row.item_maker) + "　　"
                    plus += "依頼者：" + str(row.requester) + "\n"
                    # 依頼者宛先追加
                    cc_l.append(row.requester_addr)
            except Exception as ex:
                proc = function.error_proc_linux(contents=str(ex), er_code="ER020", end_process="return")
                return "OK"
            proc = function.mail_send_proc_invoice_linux(19, 2, send_l, plus, to_l, cc_l, bcc_l)
            if proc == "NG":
                return proc
    # 再依頼フラグOFF
    text_d = {'estimate_re_request': "OFF"}
    for r in df.itertuples():
        search_d = {"item_no": r.item_no}
        try:
            function.text_executor(table_name=table_name, insert_text_dct=text_d, search_columns_dct=search_d)
        except Exception as ex:
            ans = function.error_proc(contents=str(ex), er_code="ER004", end_process="return")
            plus = "プロセス：物品見積り再依頼送信\n"
            plus += "処理時刻:" + str(datetime.datetime.now()) + "\n\n"
            plus += "再依頼フラグ変更時にエラーが発生しました。\n"
            plus += "再依頼フラグを手動で変更してください。\n"
            plus += "（再依頼自体は完了しています）"
            function.mail_send_proc_linux(9999, 0, 'mail_send_auto_general', None, plus)
            return "OK"
    # 処理完了メール送信
    plus_text = "プロセス：物品見積り再依頼送信\n"
    plus_text += "処理時刻:" + str(datetime.datetime.now())
    function.mail_send_proc_linux(13, 0, 'mail_send_auto_general', None, plus_text)
    return "OK"
