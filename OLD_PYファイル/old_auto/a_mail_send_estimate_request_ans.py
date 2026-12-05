import os
import datetime

import mdl_function_list_linux as function


def proc_open(value_1):
    try:
        table_name = "t_consumables_order.estimate_request_ans"
        table_name_hst = "t_consumables_order.estimate_request_hst"
        table_name_addr = "m_code.address_list"
        table_name_forced = "t_automatic_processing.joint_mail_send_estimate"
        # 見積り御礼メール送信
        df = function.df_read_sql(table_name, '', 'main')
        df = df.fillna("")
        df_ans = df[(df['estimate_send'] == "送信済") & (df['unit_price'] != "") & (df['no_estimate_flag'] == "OFF")]
        req_l = []
        for r in df_ans.itertuples():
            req_l.append(r.requested_by)
        req_l = list(set(req_l))
        to_l = []
        cc_l = []
        bcc_l = []
        df_addr = function.df_read_sql(table_name_addr, '', 'main')
        for req in req_l:
            #df_addr_ans = df_addr[(df_addr['office_name'] == req) & (df_addr['address'].str.startswith("物品見積もり依頼用"))]
            #for r in df_addr_ans.itertuples():
            #    to_l.append(r.mail_address)
            df_addr_ans = df_addr[(df_addr['mail_send_estimate_answer'] == "to")]
            for r in df_addr_ans.itertuples():
                to_l.append(r.mail_address)
            df_addr_ans = df_addr[(df_addr['mail_send_estimate_answer'] == "cc")]
            for r in df_addr_ans.itertuples():
                cc_l.append(r.mail_address)
            df_addr_ans = df_addr[(df_addr['mail_send_estimate_answer'] == "bcc")]
            for r in df_addr_ans.itertuples():
                bcc_l.append(r.mail_address)
            send_l = []
            plus = ""
            function.mail_send_proc_invoice_linux(18, 2, send_l, plus, to_l, cc_l, bcc_l)
        # 強制メール送信該当者メール送信
        df_forced = function.df_read_sql(table_name_forced, '', 'main')
        estimate_l_kaita = []
        estimate_l_yano = []
        estimate_l_asahara = []
        estimate_l_yuu = []
        estimate_l_houhu = []
        for r in df_ans.itertuples():
            if r.request_department == "海田・その他":
                estimate_l_kaita.append(r.written_estimate)
            elif r.request_department == "矢野":
                estimate_l_yano.append(r.written_estimate)
            elif r.request_department == "浅原":
                estimate_l_asahara.append(r.written_estimate)
            elif r.request_department == "由宇":
                estimate_l_yuu.append(r.written_estimate)
            elif r.request_department == "防府":
                estimate_l_houhu.append(r.written_estimate)
        estimate_l_kaita = list(set(estimate_l_kaita))
        estimate_l_yano = list(set(estimate_l_yano))
        estimate_l_asahara = list(set(estimate_l_asahara))
        estimate_l_yuu = list(set(estimate_l_yuu))
        estimate_l_houhu = list(set(estimate_l_houhu))
        addr_l_kaita = []
        addr_l_yano = []
        addr_l_asahara = []
        addr_l_yuu = []
        addr_l_houhu = []
        for r in df_forced.itertuples():
            if r.department == "海田・その他" and r.operation == "見積り回答のみ" or r.operation == "全て":
                addr_l_kaita.append(r.mail_addr)
            elif r.department == "矢野" and r.operation == "見積り回答のみ" or r.operation == "全て":
                addr_l_yano.append(r.mail_addr)
            elif r.department == "浅原" and r.operation == "見積り回答のみ" or r.operation == "全て":
                addr_l_asahara.append(r.mail_addr)
            elif r.department == "由宇" and r.operation == "見積り回答のみ" or r.operation == "全て":
                addr_l_yuu.append(r.mail_addr)
            elif r.department == "防府" and r.operation == "見積り回答のみ" or r.operation == "全て":
                addr_l_houhu.append(r.mail_addr)
        if len(estimate_l_kaita)  != 0:
            if len(addr_l_kaita) != 0:
                id_l = []
                req_l = []
                to_l = []
                cc_l = []
                bcc_l = []
                plus = ""
                df_ans = df[(df['request_department'] == "海田・その他") & (df['written_estimate'] != "")]
                for r in df_ans.itertuples():
                    if r.orgnl_id not in id_l:
                        id_l.append(r.orgnl_id)
                        req_l.append(r.requester)
                for i, r in enumerate(id_l):
                    plus += "見積りID：" + str(r) + "　　依頼者：" + str(req_l[i]) + "\n"
                for r in addr_l_kaita:
                    to_l.append(r)
                df_addr_ans = df_addr[(df_addr['mail_send_estimate_answer'] == "to")]
                for r in df_addr_ans.itertuples():
                    to_l.append(r.mail_address)
                df_addr_ans = df_addr[(df_addr['mail_send_estimate_answer'] == "cc")]
                for r in df_addr_ans.itertuples():
                    cc_l.append(r.mail_address)
                df_addr_ans = df_addr[(df_addr['mail_send_estimate_answer'] == "bcc")]
                for r in df_addr_ans.itertuples():
                    bcc_l.append(r.mail_address)
                function.mail_send_proc_invoice_linux(20, 2, estimate_l_kaita, plus, to_l, cc_l, bcc_l)
        if len(estimate_l_yano)  != 0:
            if len(addr_l_yano) != 0:
                id_l = []
                req_l = []
                to_l = []
                cc_l = []
                bcc_l = []
                plus = ""
                df_ans = df[(df['request_department'] == "矢野") & (df['written_estimate'] != "")]
                for r in df_ans.itertuples():
                    if r.orgnl_id not in id_l:
                        id_l.append(r.orgnl_id)
                        req_l.append(r.requester)
                for i, r in enumerate(id_l):
                    plus += "見積りID：" + str(r) + "　　依頼者：" + str(req_l[i]) + "\n"
                for r in addr_l_yano:
                    to_l.append(r)
                df_addr_ans = df_addr[(df_addr['mail_send_estimate_answer'] == "to")]
                for r in df_addr_ans.itertuples():
                    to_l.append(r.mail_address)
                df_addr_ans = df_addr[(df_addr['mail_send_estimate_answer'] == "cc")]
                for r in df_addr_ans.itertuples():
                    cc_l.append(r.mail_address)
                df_addr_ans = df_addr[(df_addr['mail_send_estimate_answer'] == "bcc")]
                for r in df_addr_ans.itertuples():
                    bcc_l.append(r.mail_address)
                function.mail_send_proc_invoice_linux(20, 2, estimate_l_yano, plus, to_l, cc_l, bcc_l)
        if len(estimate_l_asahara)  != 0:
            if len(addr_l_asahara) != 0:
                id_l = []
                req_l = []
                to_l = []
                cc_l = []
                bcc_l = []
                plus = ""
                df_ans = df[(df['request_department'] == "浅原") & (df['written_estimate'] != "")]
                for r in df_ans.itertuples():
                    if r.orgnl_id not in id_l:
                        id_l.append(r.orgnl_id)
                        req_l.append(r.requester)
                for i, r in enumerate(id_l):
                    plus += "見積りID：" + str(r) + "　　依頼者：" + str(req_l[i]) + "\n"
                for r in addr_l_asahara:
                    to_l.append(r)
                df_addr_ans = df_addr[(df_addr['mail_send_estimate_answer'] == "to")]
                for r in df_addr_ans.itertuples():
                    to_l.append(r.mail_address)
                df_addr_ans = df_addr[(df_addr['mail_send_estimate_answer'] == "cc")]
                for r in df_addr_ans.itertuples():
                    cc_l.append(r.mail_address)
                df_addr_ans = df_addr[(df_addr['mail_send_estimate_answer'] == "bcc")]
                for r in df_addr_ans.itertuples():
                    bcc_l.append(r.mail_address)
                function.mail_send_proc_invoice_linux(20, 2, estimate_l_asahara, plus, to_l, cc_l, bcc_l)
        if len(estimate_l_yuu)  != 0:
            if len(addr_l_yuu) != 0:
                id_l = []
                req_l = []
                to_l = []
                cc_l = []
                bcc_l = []
                plus = ""
                df_ans = df[(df['request_department'] == "由宇") & (df['written_estimate'] != "")]
                for r in df_ans.itertuples():
                    if r.orgnl_id not in id_l:
                        id_l.append(r.orgnl_id)
                        req_l.append(r.requester)
                for i, r in enumerate(id_l):
                    plus += "見積りID：" + str(r) + "　　依頼者：" + str(req_l[i]) + "\n"
                for r in addr_l_yuu:
                    to_l.append(r)
                df_addr_ans = df_addr[(df_addr['mail_send_estimate_answer'] == "to")]
                for r in df_addr_ans.itertuples():
                    to_l.append(r.mail_address)
                df_addr_ans = df_addr[(df_addr['mail_send_estimate_answer'] == "cc")]
                for r in df_addr_ans.itertuples():
                    cc_l.append(r.mail_address)
                df_addr_ans = df_addr[(df_addr['mail_send_estimate_answer'] == "bcc")]
                for r in df_addr_ans.itertuples():
                    bcc_l.append(r.mail_address)
                function.mail_send_proc_invoice_linux(20, 2, estimate_l_yuu, plus, to_l, cc_l, bcc_l)
        if len(estimate_l_houhu)  != 0:
            if len(addr_l_houhu) != 0:
                id_l = []
                req_l = []
                to_l = []
                cc_l = []
                bcc_l = []
                plus = ""
                df_ans = df[(df['request_department'] == "防府") & (df['written_estimate'] != "")]
                for r in df_ans.itertuples():
                    if r.orgnl_id not in id_l:
                        id_l.append(r.orgnl_id)
                        req_l.append(r.requester)
                for i, r in enumerate(id_l):
                    plus += "見積りID：" + str(r) + "　　依頼者：" + str(req_l[i]) + "\n"
                for r in addr_l_houhu:
                    to_l.append(r)
                df_addr_ans = df_addr[(df_addr['mail_send_estimate_answer'] == "to")]
                for r in df_addr_ans.itertuples():
                    to_l.append(r.mail_address)
                df_addr_ans = df_addr[(df_addr['mail_send_estimate_answer'] == "cc")]
                for r in df_addr_ans.itertuples():
                    cc_l.append(r.mail_address)
                df_addr_ans = df_addr[(df_addr['mail_send_estimate_answer'] == "bcc")]
                for r in df_addr_ans.itertuples():
                    bcc_l.append(r.mail_address)
                function.mail_send_proc_invoice_linux(20, 2, estimate_l_houhu, plus, to_l, cc_l, bcc_l)
        # googleスプレッドシート反映
        df_addr = function.df_read_sql("m_code.address_list", "", "main")
        df_addr = df_addr[(df_addr['post_code']) == value_1]
        name = ""
        for r in df_addr.itertuples():
            name = r.manager_name.split('　')[0]
            break
        df_ans = df[(df['written_estimate'] != "")]
        drive_id = function.file_keep_addr("Gdrive共有ドライブID_KEYLEX全社共有")
        dir_id = function.file_keep_addr("見積もり依頼スプレッドシート保存先ID_Gdrive")
        service = function.api_google_gdrive_linux()
        sheet_ids, sheet_names = function.google_sheet_list_linux(service, drive_id, dir_id)
        service = function.api_google_sheet_linux()
        sheet_name = "Sheet1"
        search_range = f'{sheet_name}!A:AA'
        plant_l = []
        for r in df_ans.itertuples():
            plant_l.append(r.request_department)
        plant_l = list(set(plant_l))
        for plant in plant_l:
            if plant == "海田・その他":
                file_name = "海田"
                df_ans = df[(df['written_estimate'] != "") & (df['request_department'] == "海田・その他")]
                for r in df_ans.itertuples():
                    if int(r.item_no[12:13]) == 1:
                        insert_data = {'B': name, 'D': r.item_maker, 'E': r.item_name, 'F': r.model, 'G': r.quantity,
                                       'H': r.unit, 'M': r.unit_price, 'N': r.deadline, 'O': r.requested_by}
                        if r.remarks != "":
                            target_val = r.orgnl_id
                            note_val = r.remarks
                            col_index_no = 12
                            search_no = 0
                            function.google_sheet_memo_insert(service, sheet_ids, file_name, sheet_names, sheet_name,
                                                              search_range, target_val, note_val, col_index_no, search_no)
                    elif int(r.item_no[12:13]) == 2:
                        insert_data = {'B': name, 'D': r.item_maker, 'E': r.item_name, 'F': r.model, 'G': r.quantity,
                                       'H': r.unit, 'P': r.unit_price, 'Q': r.deadline, 'R': r.requested_by}
                        if r.remarks != "":
                            target_val = r.orgnl_id
                            note_val = r.remarks
                            col_index_no = 15
                            search_no = 0
                            function.google_sheet_memo_insert(service, sheet_ids, file_name, sheet_names, sheet_name,
                                                              search_range, target_val, note_val, col_index_no, search_no)
                    elif int(r.item_no[12:13]) == 3:
                        insert_data = {'B': name, 'D': r.item_maker, 'E': r.item_name, 'F': r.model, 'G': r.quantity,
                                       'H': r.unit, 'S': r.unit_price, 'T': r.deadline, 'U': r.requested_by}
                        if r.remarks != "":
                            target_val = r.orgnl_id
                            note_val = r.remarks
                            col_index_no = 18
                            search_no = 0
                            function.google_sheet_memo_insert(service, sheet_ids, file_name, sheet_names, sheet_name,
                                                              search_range, target_val, note_val, col_index_no, search_no)
                    elif int(r.item_no[12:13]) == 4:
                        insert_data = {'B': name, 'D': r.item_maker, 'E': r.item_name, 'F': r.model, 'G': r.quantity,
                                       'H': r.unit, 'V': r.unit_price, 'W': r.deadline, 'X': r.requested_by}
                        if r.remarks != "":
                            target_val = r.orgnl_id
                            note_val = r.remarks
                            col_index_no = 21
                            search_no = 0
                            function.google_sheet_memo_insert(service, sheet_ids, file_name, sheet_names, sheet_name,
                                                              search_range, target_val, note_val, col_index_no, search_no)
                    elif int(r.item_no[12:13]) == 5:
                        insert_data = {'B': name, 'D': r.item_maker, 'E': r.item_name, 'F': r.model, 'G': r.quantity,
                                       'H': r.unit, 'Y': r.unit_price, 'Z': r.deadline, 'AA': r.requested_by}
                        if r.remarks != "":
                            target_val = r.orgnl_id
                            note_val = r.remarks
                            col_index_no = 24
                            search_no = 0
                            function.google_sheet_memo_insert(service, sheet_ids, file_name, sheet_names, sheet_name,
                                                              search_range, target_val, note_val, col_index_no, search_no)
                    else:
                        plus_text = "プロセス：物品見積り回答送信\n"
                        plus_text += "処理時刻:" + str(datetime.datetime.now()) + "\n"
                        plus_text += "システムエラー　　管理No（item_no）以外でGoogleスプレッドシートのフォローを行おうとしています。\n"
                        plus_text += "DB（estimate_request_ans）をチェックしてください。　　item_no：" + str(r.item_no)
                        function.mail_send_proc_linux(13, 0, 'mail_send_auto_system', None, plus_text)
                        return "OK"
                    search_conditions = {0: r.orgnl_id}
                    function.google_sheet_insert(service, sheet_ids, file_name, sheet_names, sheet_name, search_range,
                                                 search_conditions, insert_data)
            elif plant == "矢野":
                file_name = "矢野"
                df_ans = df[(df['written_estimate'] != "") & (df['request_department'] == "矢野")]
                for r in df_ans.itertuples():
                    if int(r.item_no[12:13]) == 1:
                        insert_data = {'B': name, 'D': r.item_maker, 'E': r.item_name, 'F': r.model, 'G': r.quantity,
                                       'H': r.unit, 'M': r.unit_price, 'N': r.deadline, 'O': r.requested_by}
                        if r.remarks != "":
                            target_val = r.orgnl_id
                            note_val = r.remarks
                            col_index_no = 12
                            search_no = 0
                            function.google_sheet_memo_insert(service, sheet_ids, file_name, sheet_names, sheet_name,
                                                              search_range, target_val, note_val, col_index_no, search_no)
                    elif int(r.item_no[12:13]) == 2:
                        insert_data = {'B': name, 'D': r.item_maker, 'E': r.item_name, 'F': r.model, 'G': r.quantity,
                                       'H': r.unit, 'P': r.unit_price, 'Q': r.deadline, 'R': r.requested_by}
                        if r.remarks != "":
                            target_val = r.orgnl_id
                            note_val = r.remarks
                            col_index_no = 15
                            search_no = 0
                            function.google_sheet_memo_insert(service, sheet_ids, file_name, sheet_names, sheet_name,
                                                              search_range, target_val, note_val, col_index_no, search_no)
                    elif int(r.item_no[12:13]) == 3:
                        insert_data = {'B': name, 'D': r.item_maker, 'E': r.item_name, 'F': r.model, 'G': r.quantity,
                                       'H': r.unit, 'S': r.unit_price, 'T': r.deadline, 'U': r.requested_by}
                        if r.remarks != "":
                            target_val = r.orgnl_id
                            note_val = r.remarks
                            col_index_no = 18
                            search_no = 0
                            function.google_sheet_memo_insert(service, sheet_ids, file_name, sheet_names, sheet_name,
                                                              search_range, target_val, note_val, col_index_no, search_no)
                    elif int(r.item_no[12:13]) == 4:
                        insert_data = {'B': name, 'D': r.item_maker, 'E': r.item_name, 'F': r.model, 'G': r.quantity,
                                       'H': r.unit, 'V': r.unit_price, 'W': r.deadline, 'X': r.requested_by}
                        if r.remarks != "":
                            target_val = r.orgnl_id
                            note_val = r.remarks
                            col_index_no = 21
                            search_no = 0
                            function.google_sheet_memo_insert(service, sheet_ids, file_name, sheet_names, sheet_name,
                                                              search_range, target_val, note_val, col_index_no, search_no)
                    elif int(r.item_no[12:13]) == 5:
                        insert_data = {'B': name, 'D': r.item_maker, 'E': r.item_name, 'F': r.model, 'G': r.quantity,
                                       'H': r.unit, 'Y': r.unit_price, 'Z': r.deadline, 'AA': r.requested_by}
                        if r.remarks != "":
                            target_val = r.orgnl_id
                            note_val = r.remarks
                            col_index_no = 24
                            search_no = 0
                            function.google_sheet_memo_insert(service, sheet_ids, file_name, sheet_names, sheet_name,
                                                              search_range, target_val, note_val, col_index_no, search_no)
                    else:
                        plus_text = "プロセス：物品見積り回答送信\n"
                        plus_text += "処理時刻:" + str(datetime.datetime.now()) + "\n"
                        plus_text += "システムエラー　　管理No（item_no）以外でGoogleスプレッドシートのフォローを行おうとしています。\n"
                        plus_text += "DB（estimate_request_ans）をチェックしてください。　　item_no：" + str(r.item_no)
                        function.mail_send_proc_linux(13, 0, 'mail_send_auto_system', None, plus_text)
                        return "OK"
                    search_conditions = {0: r.orgnl_id}
                    function.google_sheet_insert(service, sheet_ids, file_name, sheet_names, sheet_name, search_range,
                                                 search_conditions, insert_data)
            elif plant == "浅原":
                file_name = "浅原"
                df_ans = df[(df['written_estimate'] != "") & (df['request_department'] == "浅原")]
                for r in df_ans.itertuples():
                    if int(r.item_no[12:13]) == 1:
                        insert_data = {'B': name, 'D': r.item_maker, 'E': r.item_name, 'F': r.model, 'G': r.quantity,
                                       'H': r.unit, 'M': r.unit_price, 'N': r.deadline, 'O': r.requested_by}
                        if r.remarks != "":
                            target_val = r.orgnl_id
                            note_val = r.remarks
                            col_index_no = 12
                            search_no = 0
                            function.google_sheet_memo_insert(service, sheet_ids, file_name, sheet_names, sheet_name,
                                                              search_range, target_val, note_val, col_index_no, search_no)
                    elif int(r.item_no[12:13]) == 2:
                        insert_data = {'B': name, 'D': r.item_maker, 'E': r.item_name, 'F': r.model, 'G': r.quantity,
                                       'H': r.unit, 'P': r.unit_price, 'Q': r.deadline, 'R': r.requested_by}
                        if r.remarks != "":
                            target_val = r.orgnl_id
                            note_val = r.remarks
                            col_index_no = 15
                            search_no = 0
                            function.google_sheet_memo_insert(service, sheet_ids, file_name, sheet_names, sheet_name,
                                                              search_range, target_val, note_val, col_index_no, search_no)
                    elif int(r.item_no[12:13]) == 3:
                        insert_data = {'B': name, 'D': r.item_maker, 'E': r.item_name, 'F': r.model, 'G': r.quantity,
                                       'H': r.unit, 'S': r.unit_price, 'T': r.deadline, 'U': r.requested_by}
                        if r.remarks != "":
                            target_val = r.orgnl_id
                            note_val = r.remarks
                            col_index_no = 18
                            search_no = 0
                            function.google_sheet_memo_insert(service, sheet_ids, file_name, sheet_names, sheet_name,
                                                              search_range, target_val, note_val, col_index_no, search_no)
                    elif int(r.item_no[12:13]) == 4:
                        insert_data = {'B': name, 'D': r.item_maker, 'E': r.item_name, 'F': r.model, 'G': r.quantity,
                                       'H': r.unit, 'V': r.unit_price, 'W': r.deadline, 'X': r.requested_by}
                        if r.remarks != "":
                            target_val = r.orgnl_id
                            note_val = r.remarks
                            col_index_no = 21
                            search_no = 0
                            function.google_sheet_memo_insert(service, sheet_ids, file_name, sheet_names, sheet_name,
                                                              search_range, target_val, note_val, col_index_no, search_no)
                    elif int(r.item_no[12:13]) == 5:
                        insert_data = {'B': name, 'D': r.item_maker, 'E': r.item_name, 'F': r.model, 'G': r.quantity,
                                       'H': r.unit, 'Y': r.unit_price, 'Z': r.deadline, 'AA': r.requested_by}
                        if r.remarks != "":
                            target_val = r.orgnl_id
                            note_val = r.remarks
                            col_index_no = 24
                            search_no = 0
                            function.google_sheet_memo_insert(service, sheet_ids, file_name, sheet_names, sheet_name,
                                                              search_range, target_val, note_val, col_index_no, search_no)
                    else:
                        plus_text = "プロセス：物品見積り回答送信\n"
                        plus_text += "処理時刻:" + str(datetime.datetime.now()) + "\n"
                        plus_text += "システムエラー　　管理No（item_no）以外でGoogleスプレッドシートのフォローを行おうとしています。\n"
                        plus_text += "DB（estimate_request_ans）をチェックしてください。　　item_no：" + str(r.item_no)
                        function.mail_send_proc_linux(13, 0, 'mail_send_auto_system', None, plus_text)
                        return "OK"
                    search_conditions = {0: r.orgnl_id}
                    function.google_sheet_insert(service, sheet_ids, file_name, sheet_names, sheet_name, search_range,
                                                 search_conditions, insert_data)
            elif plant == "由宇":
                file_name = "由宇"
                df_ans = df[(df['written_estimate'] != "") & (df['request_department'] == "由宇")]
                for r in df_ans.itertuples():
                    if int(r.item_no[12:13]) == 1:
                        insert_data = {'B': name, 'D': r.item_maker, 'E': r.item_name, 'F': r.model, 'G': r.quantity,
                                       'H': r.unit, 'M': r.unit_price, 'N': r.deadline, 'O': r.requested_by}
                        if r.remarks != "":
                            target_val = r.orgnl_id
                            note_val = r.remarks
                            col_index_no = 12
                            search_no = 0
                            function.google_sheet_memo_insert(service, sheet_ids, file_name, sheet_names, sheet_name,
                                                              search_range, target_val, note_val, col_index_no, search_no)
                    elif int(r.item_no[12:13]) == 2:
                        insert_data = {'B': name, 'D': r.item_maker, 'E': r.item_name, 'F': r.model, 'G': r.quantity,
                                       'H': r.unit, 'P': r.unit_price, 'Q': r.deadline, 'R': r.requested_by}
                        if r.remarks != "":
                            target_val = r.orgnl_id
                            note_val = r.remarks
                            col_index_no = 15
                            search_no = 0
                            function.google_sheet_memo_insert(service, sheet_ids, file_name, sheet_names, sheet_name,
                                                              search_range, target_val, note_val, col_index_no, search_no)
                    elif int(r.item_no[12:13]) == 3:
                        insert_data = {'B': name, 'D': r.item_maker, 'E': r.item_name, 'F': r.model, 'G': r.quantity,
                                       'H': r.unit, 'S': r.unit_price, 'T': r.deadline, 'U': r.requested_by}
                        if r.remarks != "":
                            target_val = r.orgnl_id
                            note_val = r.remarks
                            col_index_no = 18
                            search_no = 0
                            function.google_sheet_memo_insert(service, sheet_ids, file_name, sheet_names, sheet_name,
                                                              search_range, target_val, note_val, col_index_no, search_no)
                    elif int(r.item_no[12:13]) == 4:
                        insert_data = {'B': name, 'D': r.item_maker, 'E': r.item_name, 'F': r.model, 'G': r.quantity,
                                       'H': r.unit, 'V': r.unit_price, 'W': r.deadline, 'X': r.requested_by}
                        if r.remarks != "":
                            target_val = r.orgnl_id
                            note_val = r.remarks
                            col_index_no = 21
                            search_no = 0
                            function.google_sheet_memo_insert(service, sheet_ids, file_name, sheet_names, sheet_name,
                                                              search_range, target_val, note_val, col_index_no, search_no)
                    elif int(r.item_no[12:13]) == 5:
                        insert_data = {'B': name, 'D': r.item_maker, 'E': r.item_name, 'F': r.model, 'G': r.quantity,
                                       'H': r.unit, 'Y': r.unit_price, 'Z': r.deadline, 'AA': r.requested_by}
                        if r.remarks != "":
                            target_val = r.orgnl_id
                            note_val = r.remarks
                            col_index_no = 24
                            search_no = 0
                            function.google_sheet_memo_insert(service, sheet_ids, file_name, sheet_names, sheet_name,
                                                              search_range, target_val, note_val, col_index_no, search_no)
                    else:
                        plus_text = "プロセス：物品見積り回答送信\n"
                        plus_text += "処理時刻:" + str(datetime.datetime.now()) + "\n"
                        plus_text += "システムエラー　　管理No（item_no）以外でGoogleスプレッドシートのフォローを行おうとしています。\n"
                        plus_text += "DB（estimate_request_ans）をチェックしてください。　　item_no：" + str(r.item_no)
                        function.mail_send_proc_linux(13, 0, 'mail_send_auto_system', None, plus_text)
                        return "OK"
                    search_conditions = {0: r.orgnl_id}
                    function.google_sheet_insert(service, sheet_ids, file_name, sheet_names, sheet_name, search_range,
                                                 search_conditions, insert_data)
            elif plant == "防府":
                file_name = "防府"
                df_ans = df[(df['written_estimate'] != "") & (df['request_department'] == "防府")]
                for r in df_ans.itertuples():
                    if int(r.item_no[12:13]) == 1:
                        insert_data = {'B': name, 'D': r.item_maker, 'E': r.item_name, 'F': r.model, 'G': r.quantity,
                                       'H': r.unit, 'M': r.unit_price, 'N': r.deadline, 'O': r.requested_by}
                        if r.remarks != "":
                            target_val = r.orgnl_id
                            note_val = r.remarks
                            col_index_no = 12
                            search_no = 0
                            function.google_sheet_memo_insert(service, sheet_ids, file_name, sheet_names, sheet_name,
                                                              search_range, target_val, note_val, col_index_no, search_no)
                    elif int(r.item_no[12:13]) == 2:
                        insert_data = {'B': name, 'D': r.item_maker, 'E': r.item_name, 'F': r.model, 'G': r.quantity,
                                       'H': r.unit, 'P': r.unit_price, 'Q': r.deadline, 'R': r.requested_by}
                        if r.remarks != "":
                            target_val = r.orgnl_id
                            note_val = r.remarks
                            col_index_no = 15
                            search_no = 0
                            function.google_sheet_memo_insert(service, sheet_ids, file_name, sheet_names, sheet_name,
                                                              search_range, target_val, note_val, col_index_no, search_no)
                    elif int(r.item_no[12:13]) == 3:
                        insert_data = {'B': name, 'D': r.item_maker, 'E': r.item_name, 'F': r.model, 'G': r.quantity,
                                       'H': r.unit, 'S': r.unit_price, 'T': r.deadline, 'U': r.requested_by}
                        if r.remarks != "":
                            target_val = r.orgnl_id
                            note_val = r.remarks
                            col_index_no = 18
                            search_no = 0
                            function.google_sheet_memo_insert(service, sheet_ids, file_name, sheet_names, sheet_name,
                                                              search_range, target_val, note_val, col_index_no, search_no)
                    elif int(r.item_no[12:13]) == 4:
                        insert_data = {'B': name, 'D': r.item_maker, 'E': r.item_name, 'F': r.model, 'G': r.quantity,
                                       'H': r.unit, 'V': r.unit_price, 'W': r.deadline, 'X': r.requested_by}
                        if r.remarks != "":
                            target_val = r.orgnl_id
                            note_val = r.remarks
                            col_index_no = 21
                            search_no = 0
                            function.google_sheet_memo_insert(service, sheet_ids, file_name, sheet_names, sheet_name,
                                                              search_range, target_val, note_val, col_index_no, search_no)
                    elif int(r.item_no[12:13]) == 5:
                        insert_data = {'B': name, 'D': r.item_maker, 'E': r.item_name, 'F': r.model, 'G': r.quantity,
                                       'H': r.unit, 'Y': r.unit_price, 'Z': r.deadline, 'AA': r.requested_by}
                        if r.remarks != "":
                            target_val = r.orgnl_id
                            note_val = r.remarks
                            col_index_no = 24
                            search_no = 0
                            function.google_sheet_memo_insert(service, sheet_ids, file_name, sheet_names, sheet_name,
                                                              search_range, target_val, note_val, col_index_no, search_no)
                    else:
                        plus_text = "プロセス：物品見積り回答送信\n"
                        plus_text += "処理時刻:" + str(datetime.datetime.now()) + "\n"
                        plus_text += "システムエラー　　管理No（item_no）以外でGoogleスプレッドシートのフォローを行おうとしています。\n"
                        plus_text += "DB（estimate_request_ans）をチェックしてください。　　item_no：" + str(r.item_no)
                        function.mail_send_proc_linux(13, 0, 'mail_send_auto_system', None, plus_text)
                        return "OK"
                    search_conditions = {0: r.orgnl_id}
                    function.google_sheet_insert(service, sheet_ids, file_name, sheet_names, sheet_name, search_range,
                                                 search_conditions, insert_data)
        # hst追加
        df = df[(df['written_estimate'] != "")]
        df = df.fillna("")
        for r in df.itertuples():
            name = os.path.splitext(os.path.basename(r.written_estimate))[0]
            extension = os.path.splitext(os.path.basename(r.written_estimate))[1]
            df.loc[(df['written_estimate'] == r.written_estimate), 'written_estimate'] = name + extension
            if r.attached_file_1 != "":
                name = os.path.splitext(os.path.basename(r.attached_file_1))[0]
                extension = os.path.splitext(os.path.basename(r.attached_file_1))[1]
                df.loc[(df['attached_file_1'] == r.attached_file_1), 'attached_file_1'] = name + extension
            if r.attached_file_2 != "":
                name = os.path.splitext(os.path.basename(r.attached_file_2))[0]
                extension = os.path.splitext(os.path.basename(r.attached_file_2))[1]
                df.loc[(df['attached_file_2'] == r.attached_file_2), 'attached_file_2'] = name + extension
            if r.attached_file_3 != "":
                name = os.path.splitext(os.path.basename(r.attached_file_3))[0]
                extension = os.path.splitext(os.path.basename(r.attached_file_3))[1]
                df.loc[(df['attached_file_3'] == r.attached_file_3), 'attached_file_3'] = name + extension
            if r.attached_file_4 != "":
                name = os.path.splitext(os.path.basename(r.attached_file_4))[0]
                extension = os.path.splitext(os.path.basename(r.attached_file_4))[1]
                df.loc[(df['attached_file_4'] == r.attached_file_4), 'attached_file_4'] = name + extension
            if r.attached_file_5 != "":
                name = os.path.splitext(os.path.basename(r.attached_file_5))[0]
                extension = os.path.splitext(os.path.basename(r.attached_file_5))[1]
                df.loc[(df['attached_file_5'] == r.attached_file_5), 'attached_file_5'] = name + extension
        col_l = ["item_no", "item_name", "model", "item_maker", "quantity", "unit", "request_day", "affiliation",
                 "requester", "employee_no", "delivery_place", "estimate_need", "item_type" ,"contractor_request_day",
                 "requested_by", "unit_price", "deadline", "written_estimate", "estimate_send", "responder",
                 "responder_no", "remarks", "request_department", "acquisition_day", "requester_addr", "orgnl_id",
                 "attached_file_1", "attached_file_2", "attached_file_3", "attached_file_4", "attached_file_5"]
        col_l_int = ["quantity"]
        col_l_float = []
        col_l_date = ["request_day"]
        function.df_sql_insert(df, table_name_hst, col_l, col_l_int, col_l_float ,col_l_date)
        for r in df.itertuples():
            function.tb_sql_delete(table_name, {'item_no': 1}, [r.item_no])
        # 処理完了メール送信
        plus_text = "プロセス：物品見積り回答送信\n"
        plus_text += "処理時刻:" + str(datetime.datetime.now())
        function.mail_send_proc_linux(13, 0, 'mail_send_auto_general', None, plus_text)
    except Exception as ex:
        function.error_proc_linux(ex)
        ans = "NG"
        return ans
