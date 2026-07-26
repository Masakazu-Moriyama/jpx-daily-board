#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
outputs/最新日付 フォルダを note_assets_YYYYMMDD.zip にまとめて
Googleドライブの指定フォルダへアップロードする（GitHub Actionsから毎日実行）。

必要な環境変数（GitHubのSecretsに設定）:
  GDRIVE_KEY        … サービスアカウントのJSONキーの中身（全文）
  GDRIVE_FOLDER_ID  … 保存先DriveフォルダのID（URLの /folders/ 以降の文字列）

未設定の場合は何もせず正常終了する（Drive連携なしでも日次ビルドは動く）。
同名のzipが既にある場合は置き換える。
"""
import json
import os
import shutil
import sys


def main():
    key = os.environ.get("GDRIVE_KEY", "").strip()
    folder = os.environ.get("GDRIVE_FOLDER_ID", "").strip()
    if not key or not folder:
        print("GDRIVE_KEY / GDRIVE_FOLDER_ID が未設定のため、Driveアップロードをスキップします")
        return 0

    day = open(os.path.join("outputs", "latest.txt")).read().strip()
    src = os.path.join("outputs", day)
    if not os.path.isdir(src):
        print(f"outputs/{day} が見つかりません。スキップします")
        return 0

    zip_path = shutil.make_archive(f"note_assets_{day}", "zip", src)
    name = os.path.basename(zip_path)

    from google.oauth2 import service_account
    from googleapiclient.discovery import build
    from googleapiclient.http import MediaFileUpload

    creds = service_account.Credentials.from_service_account_info(
        json.loads(key), scopes=["https://www.googleapis.com/auth/drive"])
    svc = build("drive", "v3", credentials=creds)

    # 同名の既存ファイルがあれば削除（再実行時の重複防止）
    q = f"name = '{name}' and '{folder}' in parents and trashed = false"
    for f in svc.files().list(q=q, fields="files(id)",
                              supportsAllDrives=True,
                              includeItemsFromAllDrives=True).execute().get("files", []):
        svc.files().delete(fileId=f["id"]).execute()

    meta = {"name": name, "parents": [folder]}
    media = MediaFileUpload(zip_path, mimetype="application/zip", resumable=True)
    fid = svc.files().create(body=meta, media_body=media, fields="id",
                             supportsAllDrives=True).execute()["id"]
    print(f"Google Driveへ保存しました: {name} (id={fid})")
    return 0


if __name__ == "__main__":
    sys.exit(main())
