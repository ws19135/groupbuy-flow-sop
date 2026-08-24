#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
把作業主檔的②③連動到案主看的表
- 用 IMPORTRANGE 活連結：作業主檔①一改，案主表自動跟著變，不必再跑這支
- 這支只負責「建立/重建那兩個新分頁」；既有的『產品開團規劃表』『甘特圖』完全不動
- 執行：cd <你的專案資料夾> && python3 sync_to_client.py
"""
import json, subprocess, os, sys

BASE = os.path.dirname(os.path.abspath(__file__))
SRC = open(os.path.join(BASE, ".spreadsheet_id")).read().strip()   # 作業主檔
DST = "PUT_YOUR_CLIENT_SHEET_ID_HERE"               # 案主看的表

TAB_BOARD = "開團總覽"
TAB_GANTT = "開團時程"
TAB_PLAN = "產品規劃"
N_DAYS = 140
FIRST_DATE_COL = 7          # H
# 直接沿用 build_nx.py 的定義，改欄位/列數不用兩邊對
sys.path.insert(0, BASE)
from build_nx import (PLAN_COLS as _PLAN_COLS,        # noqa: E402
                      GANTT_ROWS as _GANTT_ROWS,
                      N_PRODUCTS as _N_PRODUCTS,
                      S_BOARD as _S_BOARD)
PLAN_COLS = len(_PLAN_COLS)
GANTT_ROWS = _GANTT_ROWS          # 作業主檔③的總列數
PLAN_ROWS = _N_PRODUCTS + 1


def gws(*args, params=None, body=None):
    cmd = ["gws", *args]
    if params is not None:
        cmd += ["--params", json.dumps(params, ensure_ascii=False)]
    if body is not None:
        cmd += ["--json", json.dumps(body, ensure_ascii=False)]
    r = subprocess.run(cmd, capture_output=True, text=True)
    out = r.stdout.replace("Using keyring backend: keyring", "").strip()
    if r.returncode != 0:
        print("FAILED:", " ".join(cmd)[:200], file=sys.stderr)
        print(r.stderr[:1500] or out[:1500], file=sys.stderr)
        sys.exit(1)
    return json.loads(out) if out else {}


def col_letter(n):
    s, n = "", n + 1
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


HDR = {"backgroundColor": {"red": 0.18, "green": 0.36, "blue": 0.31},
       "textFormat": {"bold": True, "foregroundColor": {"red": 1, "green": 1, "blue": 1}, "fontSize": 10}}


def ensure_tabs():
    res = gws("sheets", "spreadsheets", "get",
              params={"spreadsheetId": DST,
                      "fields": "sheets(properties(sheetId,title),conditionalFormats)"})
    have = {s["properties"]["title"]: s for s in res["sheets"]}
    req = []
    for title, rows, cols, fcol in ((TAB_BOARD, _N_PRODUCTS + 10, 8, 2),
                                    (TAB_GANTT, 160, FIRST_DATE_COL + N_DAYS, 7),
                                    (TAB_PLAN, 20, PLAN_COLS, 1)):
        if title not in have:
            req.append({"addSheet": {"properties": {
                "title": title,
                "gridProperties": {"rowCount": rows, "columnCount": cols,
                                   "frozenRowCount": 1, "frozenColumnCount": fcol}}}})
    if req:
        gws("sheets", "spreadsheets", "batchUpdate", params={"spreadsheetId": DST},
            body={"requests": req})
        res = gws("sheets", "spreadsheets", "get",
                  params={"spreadsheetId": DST,
                          "fields": "sheets(properties(sheetId,title),conditionalFormats)"})
        have = {s["properties"]["title"]: s for s in res["sheets"]}
    return have


def main():
    have = ensure_tabs()
    gid_g = have[TAB_GANTT]["properties"]["sheetId"]
    gid_p = have[TAB_PLAN]["properties"]["sheetId"]
    # 甘特與總覽都要去重，否則每跑一次就多疊一條條件格式
    old_cf = {t: len(have[t].get("conditionalFormats", []))
              for t in (TAB_GANTT, TAB_BOARD) if t in have}

    # 欄數可能因改版變多，先把格線撐大，IMPORTRANGE 才展得開
    gws("sheets", "spreadsheets", "batchUpdate", params={"spreadsheetId": DST},
        body={"requests": [
            {"updateSheetProperties": {
                "properties": {"sheetId": gid_p,
                               "gridProperties": {"columnCount": PLAN_COLS}},
                "fields": "gridProperties.columnCount"}},
            # 任務數變多時甘特列數會長，格線不夠 IMPORTRANGE 會展不開
            {"updateSheetProperties": {
                "properties": {"sheetId": gid_g,
                               "gridProperties": {"rowCount": GANTT_ROWS + 20}},
                "fields": "gridProperties.rowCount"}}]})

    # ---- 內容：活連結 ----
    dates = [f'=IMPORTRANGE("{SRC}","設定!B10")'] + [
        f'=IF({col_letter(FIRST_DATE_COL + k - 1)}1="","",{col_letter(FIRST_DATE_COL + k - 1)}1+1)'
        for k in range(1, N_DAYS)]
    gws("sheets", "spreadsheets", "values", "batchUpdate",
        params={"spreadsheetId": DST},
        body={"valueInputOption": "USER_ENTERED", "data": [
            {"range": f"{TAB_GANTT}!A1",
             "values": [[f'=IMPORTRANGE("{SRC}","案主_開團時程!A1:G{GANTT_ROWS}")']]},
            {"range": f"{TAB_GANTT}!{col_letter(FIRST_DATE_COL)}1", "values": [dates]},
            {"range": f"{TAB_BOARD}!A1",
             "values": [[f'=IMPORTRANGE("{SRC}","{_S_BOARD}!A1:H{_N_PRODUCTS + 5}")']]},
            {"range": f"{TAB_PLAN}!A1",
             "values": [[f'=IMPORTRANGE("{SRC}","案主_產品規劃表!'
                         f'A1:{col_letter(PLAN_COLS - 1)}{PLAN_ROWS}")']]},
        ]})
    print("活連結寫入完成")

    # ---- 格式 ----
    dcol = col_letter(FIRST_DATE_COL)
    req = []
    for _t, _n in old_cf.items():
        _gid = have[_t]["properties"]["sheetId"]
        req += [{"deleteConditionalFormatRule": {"sheetId": _gid, "index": i}}
                for i in range(_n - 1, -1, -1)]

    req += [
        {"repeatCell": {
            "range": {"sheetId": gid_g, "startRowIndex": 0, "endRowIndex": 1,
                      "endColumnIndex": FIRST_DATE_COL},
            "cell": {"userEnteredFormat": HDR},
            "fields": "userEnteredFormat(backgroundColor,textFormat)"}},
        {"repeatCell": {
            "range": {"sheetId": gid_p, "startRowIndex": 0, "endRowIndex": 1,
                      "endColumnIndex": PLAN_COLS},
            "cell": {"userEnteredFormat": HDR},
            "fields": "userEnteredFormat(backgroundColor,textFormat)"}},
        # 日期軸
        {"repeatCell": {
            "range": {"sheetId": gid_g, "startRowIndex": 0, "endRowIndex": 1,
                      "startColumnIndex": FIRST_DATE_COL,
                      "endColumnIndex": FIRST_DATE_COL + N_DAYS},
            "cell": {"userEnteredFormat": {
                "numberFormat": {"type": "DATE", "pattern": "m/d"},
                "horizontalAlignment": "CENTER", "textRotation": {"angle": 90},
                "textFormat": {"fontSize": 8,
                               "foregroundColor": {"red": 1, "green": 1, "blue": 1}},
                "backgroundColor": {"red": 0.18, "green": 0.36, "blue": 0.31}}},
            "fields": "userEnteredFormat(numberFormat,horizontalAlignment,textRotation,"
                      "textFormat,backgroundColor)"}},
        {"updateDimensionProperties": {
            "range": {"sheetId": gid_g, "dimension": "COLUMNS",
                      "startIndex": FIRST_DATE_COL, "endIndex": FIRST_DATE_COL + N_DAYS},
            "properties": {"pixelSize": 22}, "fields": "pixelSize"}},
    ]
    # 開始/結束日期欄置中
    for c in (3, 5):
        req.append({"repeatCell": {
            "range": {"sheetId": gid_g, "startRowIndex": 1, "startColumnIndex": c,
                      "endColumnIndex": c + 1},
            "cell": {"userEnteredFormat": {"horizontalAlignment": "CENTER"}},
            "fields": "userEnteredFormat.horizontalAlignment"}})
    for idx, w in ((0, 150), (1, 210), (2, 90), (3, 80), (4, 60), (5, 80), (6, 160)):
        req.append({"updateDimensionProperties": {
            "range": {"sheetId": gid_g, "dimension": "COLUMNS", "startIndex": idx,
                      "endIndex": idx + 1},
            "properties": {"pixelSize": w}, "fields": "pixelSize"}})
    for idx, w in ((0, 170), (1, 200), (2, 260), (9, 260), (10, 200), (12, 240), (13, 200)):
        req.append({"updateDimensionProperties": {
            "range": {"sheetId": gid_p, "dimension": "COLUMNS", "startIndex": idx,
                      "endIndex": idx + 1},
            "properties": {"pixelSize": w}, "fields": "pixelSize"}})

    gantt_range = {"sheetId": gid_g, "startRowIndex": 1, "endRowIndex": GANTT_ROWS,
                   "startColumnIndex": FIRST_DATE_COL,
                   "endColumnIndex": FIRST_DATE_COL + N_DAYS}
    req.append({"addConditionalFormatRule": {"index": 0, "rule": {
        "ranges": [gantt_range],
        "booleanRule": {"condition": {"type": "CUSTOM_FORMULA",
                                      "values": [{"userEnteredValue": f'={dcol}$1=TODAY()'}]},
                        "format": {"backgroundColor": {"red": 0.99, "green": 0.93, "blue": 0.80}}}}}})
    req.append({"addConditionalFormatRule": {"index": 0, "rule": {
        "ranges": [gantt_range],
        "booleanRule": {"condition": {"type": "CUSTOM_FORMULA", "values": [{"userEnteredValue":
                        f'=AND($D2<>"",$F2<>"",{dcol}$1>=$D2,{dcol}$1<=$F2)'}]},
                        "format": {"backgroundColor": {"red": 0.36, "green": 0.60, "blue": 0.47}}}}}})

    gid_b = have[TAB_BOARD]["properties"]["sheetId"]
    req.append({"updateSheetProperties": {
        "properties": {"sheetId": gid_b, "index": 0}, "fields": "index"}})
    req.append({"repeatCell": {
        "range": {"sheetId": gid_b, "startRowIndex": 4, "endRowIndex": 5,
                  "endColumnIndex": 8},
        "cell": {"userEnteredFormat": HDR},
        "fields": "userEnteredFormat(backgroundColor,textFormat)"}})
    req.append({"repeatCell": {
        "range": {"sheetId": gid_b, "startRowIndex": 0, "endRowIndex": 1,
                  "endColumnIndex": 1},
        "cell": {"userEnteredFormat": {"textFormat": {"bold": True, "fontSize": 16}}},
        "fields": "userEnteredFormat.textFormat"}})
    req.append({"repeatCell": {
        "range": {"sheetId": gid_b, "startRowIndex": 3, "endRowIndex": 4,
                  "endColumnIndex": 1},
        "cell": {"userEnteredFormat": {"textFormat": {
            "bold": True, "fontSize": 11,
            "foregroundColor": {"red": 0.12, "green": 0.29, "blue": 0.19}},
            "wrapStrategy": "CLIP"}},
        "fields": "userEnteredFormat(textFormat,wrapStrategy)"}})
    for idx, w in ((0, 110), (1, 190), (2, 180), (3, 80),
                   (4, 170), (5, 90), (6, 280), (7, 220)):
        req.append({"updateDimensionProperties": {
            "range": {"sheetId": gid_b, "dimension": "COLUMNS",
                      "startIndex": idx, "endIndex": idx + 1},
            "properties": {"pixelSize": w}, "fields": "pixelSize"}})
    req.append({"addConditionalFormatRule": {"index": 0, "rule": {
        "ranges": [{"sheetId": gid_b, "startRowIndex": 5,
                    "endRowIndex": _N_PRODUCTS + 6, "endColumnIndex": 8}],
        "booleanRule": {
            "condition": {"type": "CUSTOM_FORMULA",
                          "values": [{"userEnteredValue": '=LEFT($A6,2)="🔴"'}]},
            "format": {"backgroundColor": {"red": 1, "green": 0.93, "blue": 0.90}}}}}})

    gws("sheets", "spreadsheets", "batchUpdate", params={"spreadsheetId": DST},
        body={"requests": req})
    print("格式套用完成")
    print(f"\nhttps://docs.google.com/spreadsheets/d/{DST}/edit#gid={gid_g}")


if __name__ == "__main__":
    main()
