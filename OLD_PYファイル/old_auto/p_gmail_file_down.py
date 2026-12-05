import os
import base64

from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from google.auth.transport.requests import Request
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError


def go_open(service, user, label_id, down_dir):
    try:
        # 指定されたラベルのメールを取得
        results = service.users().messages().list(userId=user, labelIds=label_id).execute()
        messages = results.get('messages', [])
        if not messages:
            return
        for message in messages:
            msg_id = message['id']
            msg = service.users().messages().get(userId=user, id=msg_id).execute()
            # メッセージのパーツを調べて、添付ファイルがあれば保存
            for part in msg['payload'].get('parts', []):
                if 'filename' in part and part['filename']:
                    filename = part['filename']
                    if 'data' in part['body']:
                        data = part['body']['data']
                    else:
                        att_id = part['body']['attachmentId']
                        att = service.users().messages().attachments().get(userId=user, messageId=msg_id, id=att_id).execute()
                        data = att['data']
                    file_data = base64.urlsafe_b64decode(data.encode('UTF-8'))
                    path = os.path.join(down_dir, filename)
                    with open(path, 'wb') as f:
                        f.write(file_data)
            # メールを削除（ゴミ箱）
            service.users().messages().trash(userId=user, id=msg_id).execute()
    except HttpError as error:
        ans = "NG"
        return ans

