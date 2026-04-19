#!/usr/bin/env python3
"""
download_gdrive.py
從 Google Drive URL 或 file ID 下載 PDF 檔案。

用法：
  python3 download_gdrive.py "https://drive.google.com/file/d/FILE_ID/view"
  python3 download_gdrive.py "FILE_ID"

輸出：儲存到 /tmp/exam_textbook.pdf，印出絕對路徑
"""
from __future__ import annotations

import re
import sys
import os
import urllib.request
import urllib.error

OUTPUT_PATH = "/tmp/exam_textbook.pdf"

def extract_file_id(url_or_id: str) -> str:
    """從 Google Drive URL 或 file ID 提取 file ID"""
    # 格式：https://drive.google.com/file/d/FILE_ID/view
    match = re.search(r"/file/d/([a-zA-Z0-9_-]+)", url_or_id)
    if match:
        return match.group(1)
    # 格式：https://drive.google.com/open?id=FILE_ID
    match = re.search(r"[?&]id=([a-zA-Z0-9_-]+)", url_or_id)
    if match:
        return match.group(1)
    # 格式：https://drive.google.com/uc?export=download&id=FILE_ID
    match = re.search(r"id=([a-zA-Z0-9_-]+)", url_or_id)
    if match:
        return match.group(1)
    # 假設直接是 file ID（長度通常 25-44 字元）
    if re.match(r"^[a-zA-Z0-9_-]{20,}$", url_or_id.strip()):
        return url_or_id.strip()
    raise ValueError(f"無法從輸入中提取 Google Drive file ID: {url_or_id}")


def download_public(file_id: str, output_path: str) -> bool:
    """嘗試直接下載（適用公開分享的檔案）"""
    url = f"https://drive.google.com/uc?export=download&id={file_id}&confirm=t"
    headers = {
        "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36"
    }
    try:
        req = urllib.request.Request(url, headers=headers)
        with urllib.request.urlopen(req, timeout=60) as resp:
            content = resp.read()
            # 檢查是否真的是 PDF（而非 HTML 錯誤頁面）
            if content[:4] == b'%PDF':
                with open(output_path, 'wb') as f:
                    f.write(content)
                return True
            # Google Drive 對大檔案會有 confirm 頁面，嘗試解析 confirm token
            if b'confirm=' in content:
                match = re.search(rb'confirm=([a-zA-Z0-9_-]+)', content)
                if match:
                    token = match.group(1).decode()
                    url2 = f"https://drive.google.com/uc?export=download&id={file_id}&confirm={token}"
                    req2 = urllib.request.Request(url2, headers=headers)
                    with urllib.request.urlopen(req2, timeout=120) as resp2:
                        content2 = resp2.read()
                        if content2[:4] == b'%PDF':
                            with open(output_path, 'wb') as f:
                                f.write(content2)
                            return True
    except (urllib.error.URLError, OSError) as e:
        print(f"[公開下載失敗] {e}", file=sys.stderr)
    return False


def download_with_oauth(file_id: str, output_path: str) -> bool:
    """使用 Google Drive API + OAuth2 下載（需要 credentials.json）"""
    try:
        from google.oauth2.credentials import Credentials
        from google_auth_oauthlib.flow import InstalledAppFlow
        from google.auth.transport.requests import Request
        from googleapiclient.discovery import build
        from googleapiclient.http import MediaIoBaseDownload
        import io
        import pickle
    except ImportError:
        print("[OAuth2] 缺少套件，請執行：pip3 install google-auth-oauthlib google-auth-httplib2 google-api-python-client", file=sys.stderr)
        return False

    SCOPES = ['https://www.googleapis.com/auth/drive.readonly']
    creds = None
    token_path = os.path.expanduser("~/.claude/skills/english-exam/assets/token.pickle")
    creds_path = os.path.expanduser("~/.claude/skills/english-exam/assets/credentials.json")

    if os.path.exists(token_path):
        with open(token_path, 'rb') as token:
            creds = pickle.load(token)

    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            if not os.path.exists(creds_path):
                print(f"[OAuth2] 找不到 credentials.json，請下載後放到：{creds_path}", file=sys.stderr)
                print("取得方式：Google Cloud Console → APIs & Services → Credentials → 建立 OAuth 2.0 Client ID", file=sys.stderr)
                return False
            flow = InstalledAppFlow.from_client_secrets_file(creds_path, SCOPES)
            creds = flow.run_local_server(port=0)
        with open(token_path, 'wb') as token:
            pickle.dump(creds, token)

    try:
        service = build('drive', 'v3', credentials=creds)
        request = service.files().get_media(fileId=file_id)
        fh = io.BytesIO()
        downloader = MediaIoBaseDownload(fh, request)
        done = False
        while not done:
            status, done = downloader.next_chunk()
            if status:
                print(f"下載進度：{int(status.progress() * 100)}%", file=sys.stderr)
        fh.seek(0)
        with open(output_path, 'wb') as f:
            f.write(fh.read())
        return True
    except Exception as e:
        print(f"[OAuth2 下載失敗] {e}", file=sys.stderr)
        return False


def main():
    if len(sys.argv) < 2:
        print("用法：python3 download_gdrive.py <Google Drive URL 或 file ID>", file=sys.stderr)
        sys.exit(1)

    url_or_id = sys.argv[1]

    try:
        file_id = extract_file_id(url_or_id)
    except ValueError as e:
        print(f"錯誤：{e}", file=sys.stderr)
        sys.exit(1)

    print(f"File ID：{file_id}", file=sys.stderr)
    print("嘗試公開下載...", file=sys.stderr)

    if download_public(file_id, OUTPUT_PATH):
        print(f"下載成功（公開模式）", file=sys.stderr)
        print(OUTPUT_PATH)
        sys.exit(0)

    print("公開下載失敗，嘗試 OAuth2 授權下載...", file=sys.stderr)
    if download_with_oauth(file_id, OUTPUT_PATH):
        print(f"下載成功（OAuth2 模式）", file=sys.stderr)
        print(OUTPUT_PATH)
        sys.exit(0)

    print("下載失敗。請確認：", file=sys.stderr)
    print("  1. Google Drive 連結是否正確", file=sys.stderr)
    print("  2. 檔案是否已分享（任何知道連結的人可檢視）", file=sys.stderr)
    print("  3. 若為私人檔案，請準備 credentials.json 並放到：", file=sys.stderr)
    print(f"     ~/.claude/skills/english-exam/assets/credentials.json", file=sys.stderr)
    sys.exit(1)


if __name__ == "__main__":
    main()
