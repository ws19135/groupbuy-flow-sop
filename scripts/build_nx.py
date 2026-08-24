#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
團購作業主檔 產生器
- ①廠商開團資料（內部＋廠商表單填）→ ②案主_產品規劃表 / ③案主_開團時程 全自動連動
- 執行：cd <你的專案資料夾> && python3 build_nx.py
- 已建檔後重跑會覆蓋內容（讀 .spreadsheet_id）
"""
import json, subprocess, os, sys

BASE = os.path.dirname(os.path.abspath(__file__))
ID_FILE = os.path.join(BASE, ".spreadsheet_id")
FOLDER_ID = "PUT_YOUR_DRIVE_FOLDER_ID_HERE"   # 放所有檔案的 Drive 資料夾
TITLE = "團購作業主檔"   # 換成你的檔名

N_PRODUCTS = 20        # 預留商品列數（表單自動收件會填進空列，要留足夠空間）
N_DAYS = 140           # 甘特日期軸天數
TASKS_PER_BLOCK = 11
BLOCK_H = TASKS_PER_BLOCK + 2   # 商品標題列 + 11 任務列 + 1 空白列

S_VENDOR = "廠商開團資料"
S_UNMATCHED = "表單回覆_待處理"
S_UNMATCHED_OLD = "未對應的表單回覆"
S_PLAN = "案主_產品規劃表"
S_GANTT = "案主_開團時程"
S_CFG = "設定"
S_HELP = "填寫說明"
S_BOARD = "案主_開團總覽"
S_POST = "進度貼文"
S_POSTCALC = "_貼文運算"
S_CALC = "_總覽運算"   # 隱藏的逐列運算頁，總覽用它做排序與壓縮


def gws(*args, params=None, body=None):
    cmd = ["gws", *args]
    if params is not None:
        cmd += ["--params", json.dumps(params, ensure_ascii=False)]
    if body is not None:
        cmd += ["--json", json.dumps(body, ensure_ascii=False)]
    r = subprocess.run(cmd, capture_output=True, text=True)
    out = r.stdout.replace("Using keyring backend: keyring", "").strip()
    if r.returncode != 0:
        print("FAILED:", " ".join(cmd)[:300], file=sys.stderr)
        print(r.stderr[:2000], file=sys.stderr)
        print(out[:2000], file=sys.stderr)
        sys.exit(1)
    return json.loads(out) if out else {}


# ---------------------------------------------------------------- 欄位定義
VENDOR_COLS = [
    "商品編號", "登記日期", "廠商／品牌名稱", "公司名稱(開立發票用)", "廠商聯絡人",
    "聯絡方式(電話/LINE/Email)", "廠商官網", "開團品項", "開團形式", "品項與價格明細",
    "品項介紹連結", "產品優點(要被提出的賣點)", "團購合作模式", "商品原價", "團購價",
    "廠商合作%", "業績目標", "是否需回收試用品", "回收方式與期限", "其他合作但書",
    "試用品可寄出日", "實際到貨日(覆寫)", "試用結束日(覆寫)",
    "預計案主可開團時期", "結單日期計算方式",
    "正確開團日", "正確結團日", "Live Talk日期", "資料狀態", "備註",
    "開放案主檢視", "對外顯示名(選填)", "給案主的備註", "還缺什麼(自動)",
]

# 這一格＝案主端的閘門。沒勾，②③與總覽（以及案主表）一律留白。
# 2026-08-17 改義：從「確認開團」改成「開放案主檢視」——案主要在確認開團「之前」
# 就看得到寄送/到貨/試用進度，所以決定寄樣試用就該勾；開不開團改由「正確開團日」代表。
GATE = "開放案主檢視"
# 欄位改過名字時的對照，讓「保留人工欄位」還找得到線上那格舊資料
COL_RENAMES = {"開放案主檢視": ["確認開團・同步案主"]}

# 人工填的欄位：重跑腳本時必須原封不動保留，不可被 SEED 或空值蓋掉
HUMAN_COLS = ["開團品項", "登記日期", "業績目標",
              "實際到貨日(覆寫)", "試用結束日(覆寫)",
              "正確開團日", "正確結團日", "Live Talk日期", "資料狀態", "備註", "對外顯示名(選填)", "給案主的備註", GATE]


def col_letter(n):  # 0-based -> A1
    s = ""
    n += 1
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def VC(name):
    """①欄名 → 欄字母。加減欄位時公式自動跟著移動，不用手改字母。"""
    return col_letter(VENDOR_COLS.index(name))


# 開團前必須齊備的欄位（①欄名, 顯示用短名）
REQUIRED = [("廠商／品牌名稱", "廠商名稱"), ("公司名稱(開立發票用)", "公司名稱"),
            ("廠商聯絡人", "聯絡人"), ("聯絡方式(電話/LINE/Email)", "聯絡方式"),
            ("品項介紹連結", "品項介紹連結"), ("產品優點(要被提出的賣點)", "產品優點"),
            ("商品原價", "商品原價"), ("團購價", "團購價"), ("廠商合作%", "廠商合作%"),
            ("是否需回收試用品", "是否回收試用品"), ("試用品可寄出日", "試用品可寄出日"),
            ("結單日期計算方式", "結單日期計算方式")]

PLAN_COLS = [
    "產品名稱", "廠商官網", "團購合作模式", "商品原價", "團購價", "分潤％",
    "業績目標", "實際達成", "達成率",
    "產品優點", "品項介紹連結", "開團形式", "品項與價格明細",
    "是否需回收試用品", "合作但書", "結單日期計算方式", "資料狀態",
]

GANTT_COLS = ["商品", "任務名稱", "負責人", "開始日期", "天數", "結束日期", "備註"]

CFG_ROWS = [
    ["參數", "值", "說明"],
    ["寄送耗時(天)", 7, "廠商寄出 → 案主收到，預抓天數"],
    ["試用期(天)", 14, "案主收到貨後的試用天數"],
    ["案主回饋期(天)", 3, "試用結束 → 案主回覆是否開團"],
    ["試用品回收期(天)", 7, "僅『需回收試用品』的廠商適用"],
    ["圖文製作(天)", 7, "確認開團 → 團購圖文完成"],
    ["團購天數(天)", 10, "預設開團天數；填了正確開團/結團日則以實際為準"],
    ["結團後廠商結算(天)", 14, "結團 → 廠商後台報表結算完成"],
    ["結算後開發票請款(天)", 14, "結算 → 開發票請款"],
    ["甘特起始日", "2026/6/29", "日期軸第一天"],
]
CFG_STATUS = ["待補資料", "資料已齊", "待案主確認", "已排程", "已開團", "已結團", "已結算", "已結案", "取消"]
CFG_YN = ["是", "否"]
CFG_OWNER = ["Mimi", "維尼", "Andy", "廠商", "案主", "雙方議定"]

# 首次建檔時要放進①的品項（只在全新建檔時用；表已有資料就完全不碰）
DEFAULT_ITEMS = ["品項A", "品項B", "品項C"]   # 換成你要先建的品項

# 廠商還沒填表單前的備援值，**用品項名當 key**（不用列位置，刪列/換位都不會錯亂）。
# 只放「案主原始文件裡真的有的」內容，缺的留空由『還缺什麼』去喊。
# 來源：系統上線前既有的規劃表／甘特圖。
SEED_BY_ITEM = {
    # 範例：系統上線前就已經談定、廠商不會再從表單填一次的品項，
    #       把已知資料寫在這裡當備援。廠商之後真的填了表單，就以表單為準。
    # "某某商品": {
    #     "廠商官網": "https://example.com/",
    #     "團購合作模式": "私域社群開團，為期10天",
    #     "廠商合作%": 0.20,
    #     "試用品可寄出日": "2026/7/14",
    #     "正確開團日": "2026/8/24",
    #     "正確結團日": "2026/9/5",
    #     "資料狀態": "已排程",
    # },
}
SEED_DATE_COLS = {"試用品可寄出日", "正確開團日", "正確結團日"}

# 11 個任務：(任務名, 負責人, 開始日公式模板, 天數公式模板)
# {p}=①的資料列號  {r}=本任務所在列號  {t1}..{t11}=同區塊各任務列號
TASKS = [
    ("確認公關品寄送", "廠商",
     "=IF({V}!{c_ship}{p}=\"\",\"\",{V}!{c_ship}{p})",
     # 有填實際到貨日就以實際為準，否則用設定的寄送天數
     "=IF(AND({V}!{c_arr}{p}<>\"\",{V}!{c_ship}{p}<>\"\"),"
     "{V}!{c_arr}{p}-{V}!{c_ship}{p},{C}!$B$2)"),
    ("公關品到貨・案主試用", "案主",
     "=IF({V}!{c_arr}{p}<>\"\",{V}!{c_arr}{p},IF(D{t1}=\"\",\"\",F{t1}+1))",
     # 有填試用結束日就延長/縮短到那一天
     "=IF({V}!{c_end}{p}<>\"\",{V}!{c_end}{p}-D{t2}+1,{C}!$B$3)"),
    ("試用回饋・確認是否開團", "雙方議定",
     "=IF(D{t2}=\"\",\"\",F{t2}+1)", "={C}!$B$4"),
    ("試用品回收", "廠商",
     "=IF({V}!{c_rec}{p}<>\"是\",\"\",IF(D{t3}=\"\",\"\",F{t3}+1))", "={C}!$B$5"),
    ("完成團購圖文", "案主",
     "=IF(D{t3}=\"\",\"\",F{t3}+1)", "={C}!$B$6"),
    ("團購開團｜群組內曝光", "Mimi",
     "=IF({V}!{c_op}{p}<>\"\",{V}!{c_op}{p},IF(D{t5}=\"\",\"\",F{t5}+1))",
     "=IF(AND({V}!{c_op}{p}<>\"\",{V}!{c_cl}{p}<>\"\"),"
     "{V}!{c_cl}{p}-{V}!{c_op}{p}+1,{C}!$B$7)"),
    # 日期由內部跟案主確認後手填①「Live Talk日期」，沒填就不出現在時程上
    ("Live Talk時間", "案主",
     "=IF({V}!{c_live}{p}=\"\",\"\",{V}!{c_live}{p})", "=1"),
    ("開話題聊商品", "Mimi",
     "=IF(D{t6}=\"\",\"\",D{t6}+2)", "=1"),
    ("催單｜結團前一天", "Mimi",
     "=IF(D{t6}=\"\",\"\",F{t6}-1)", "=1"),
    ("廠商後台報表結算", "Mimi",
     "=IF(D{t6}=\"\",\"\",F{t6}+1)", "={C}!$B$8"),
    ("開發票請款", "Mimi",
     "=IF(D{t10}=\"\",\"\",F{t10}+1)", "={C}!$B$9"),
]

GANTT_FIRST_DATE_COL = 7          # H 欄 (0-based 7)
GANTT_ROWS = 1 + N_PRODUCTS * BLOCK_H


# ---------------------------------------------------------------- 建立/取得檔案
def ensure_spreadsheet():
    if os.path.exists(ID_FILE):
        sid = open(ID_FILE).read().strip()
        if sid:
            print(f"沿用既有檔案 {sid}")
            return sid, False
    body = {
        "properties": {"title": TITLE, "locale": "zh_TW", "timeZone": "Asia/Taipei"},
        "sheets": [
            {"properties": {"title": S_VENDOR, "index": 0,
                            "gridProperties": {"rowCount": N_PRODUCTS + 1, "columnCount": len(VENDOR_COLS),
                                               "frozenRowCount": 1, "frozenColumnCount": 1}}},
            {"properties": {"title": S_PLAN, "index": 1,
                            "gridProperties": {"rowCount": N_PRODUCTS + 1, "columnCount": len(PLAN_COLS),
                                               "frozenRowCount": 1}}},
            {"properties": {"title": S_GANTT, "index": 2,
                            "gridProperties": {"rowCount": GANTT_ROWS,
                                               "columnCount": GANTT_FIRST_DATE_COL + N_DAYS,
                                               "frozenRowCount": 1, "frozenColumnCount": 7}}},
            {"properties": {"title": S_CFG, "index": 3,
                            "gridProperties": {"rowCount": 40, "columnCount": 10, "frozenRowCount": 1}}},
            {"properties": {"title": S_HELP, "index": 4,
                            "gridProperties": {"rowCount": 60, "columnCount": 4}}},
        ],
    }
    res = gws("sheets", "spreadsheets", "create", body=body)
    sid = res["spreadsheetId"]
    open(ID_FILE, "w").write(sid)
    gws("drive", "files", "update",
        params={"fileId": sid, "addParents": FOLDER_ID, "removeParents": "root",
                "supportsAllDrives": True, "fields": "id,parents"})
    print(f"已建立並移入資料夾：{sid}")
    return sid, True


def sheet_ids(sid):
    res = gws("sheets", "spreadsheets", "get",
              params={"spreadsheetId": sid, "fields": "sheets.properties(sheetId,title)"})
    return {s["properties"]["title"]: s["properties"]["sheetId"] for s in res["sheets"]}


# ---------------------------------------------------------------- 內容
# 表單題目 → ①欄名。用「題目文字」對應，不用欄位位置，
# 所以之後表單增減題目、調順序都不會壞（改題目文字才要動這裡）。
FORM_KEY = "開團品項名稱"          # 回應分頁裡拿來跟①「開團品項」比對的欄
FORM_TO_VENDOR = {
    "廠商／品牌名稱": "廠商／品牌名稱",
    "公司名稱（開立發票用）": "公司名稱(開立發票用)",
    "聯絡人": "廠商聯絡人",
    "聯絡方式（電話／LINE／Email）": "聯絡方式(電話/LINE/Email)",
    "廠商官網": "廠商官網",
    "這次開團的形式": "開團形式",
    "品項與價格明細": "品項與價格明細",
    "品項介紹連結": "品項介紹連結",
    "產品優點（希望被提出的賣點）": "產品優點(要被提出的賣點)",
    "團購合作模式": "團購合作模式",
    "商品原價": "商品原價",
    "團購價": "團購價",
    "分潤／合作％": "廠商合作%",
    "試用品可寄出日": "試用品可寄出日",
    "是否需要回收試用品": "是否需回收試用品",
    "若需回收，回收方式與期限": "回收方式與期限",
    "預計可開團時期": "預計案主可開團時期",
    "結單日期如何計算": "結單日期計算方式",
    "其他合作但書": "其他合作但書",
    "備註": "備註",
}
FORM_DATE_COLS = {"試用品可寄出日"}
# 帶進來之後要再加工的欄位（v = 表單抓到的值）。
# 廠商打「20」意思是 20%，但欄位是百分比格式會變成 2000%，所以 >1 的數字自動除以 100。
FORM_POST = {
    "廠商合作%": "IF(ISNUMBER(v),IF(v>1,v/100,v),v)",
}
# SEED 欄位索引 → ①欄名（廠商還沒填表單前，先用已知值當備援）
SEED_TO_COL = {1: "廠商官網", 2: "團購合作模式", 3: "廠商合作%",
               4: "試用品可寄出日", 5: "是否需回收試用品"}


def lit(v, is_date=False):
    """把 python 值轉成 Sheets 公式裡的常數運算式"""
    if v is None or v == "":
        return '""'
    if isinstance(v, (int, float)):
        return str(v)
    s = str(v)
    if is_date:
        y, m, d = (int(x) for x in s.replace("-", "/").split("/"))
        return f"DATE({y},{m},{d})"
    parts = [p.replace('"', '""') for p in s.split("\n")]
    return "&CHAR(10)&".join(f'"{p}"' for p in parts)


def build_values(resp_tab=None, resp_cols=None, live=None, live_hdr=None):
    data = []
    live = live or []          # ①現有內容（第2列起），用來保住人工填的格子
    # 用「線上那張表當下的標題列」定位舊值。欄位順序改過也不會錯位。
    live_idx = {h.strip(): i for i, h in enumerate(live_hdr or []) if h}
    _ii = live_idx.get("開團品項")
    has_live_items = _ii is not None and any(
        str((row[_ii] if _ii < len(row) else "")).strip() for row in live)
    ITEM = VC("開團品項")          # ①的比對鍵欄
    G = VC(GATE)                   # 閘門欄
    resp_cols = resp_cols or {}

    def blocked(p, sheet=S_VENDOR):
        """未填品項、或閘門沒勾 → 對案主端一律留白"""
        pre = f"{sheet}!" if sheet else ""
        return f'OR({pre}${ITEM}{p}="",{pre}${G}{p}<>TRUE)'

    # ① 廠商開團資料
    rows = [VENDOR_COLS]
    for i in range(N_PRODUCTS):
        p = i + 2
        prev = live[i] if i < len(live) else []

        def old_val(name):
            oi = live_idx.get(name)
            for o in COL_RENAMES.get(name, []):
                if oi is None:
                    oi = live_idx.get(o)
            return prev[oi] if (oi is not None and oi < len(prev)) else ""

        # 品項名：線上有就用線上的；只有「整張表都還沒資料」時才放預設清單
        item = old_val("開團品項")
        if not str(item).strip() and not has_live_items and i < len(DEFAULT_ITEMS):
            item = DEFAULT_ITEMS[i]
        item = str(item).strip()

        r = [""] * len(VENDOR_COLS)
        put = lambda name, v: r.__setitem__(VENDOR_COLS.index(name), v)
        r[0] = f'=IF(${ITEM}{p}="","","NX-"&TEXT(ROW()-1,"000"))'
        put("開團品項", item)

        # 備援值以「品項名」查，刪列或換位都不會跑到別人身上
        seed = SEED_BY_ITEM.get(item, {})
        for k, v in seed.items():
            put(k, v)

        # 表單已連結 → 廠商欄位改由表單回應自動帶入；廠商還沒填則沿用備援值
        if resp_tab and resp_cols.get(FORM_KEY):
            kc = resp_cols[FORM_KEY]
            for q_title, v_name in FORM_TO_VENDOR.items():
                rc = resp_cols.get(q_title)
                if not rc or v_name not in VENDOR_COLS:
                    continue
                # ⚠️ 一定要用整欄 $G:$G，不能寫 $G$2:$G——回應分頁被插入/刪除列時，
                # Sheets 會把「$2」錨點往下推（實際踩過變成 $G$6:$G），整個查找範圍
                # 落在資料下方就全部對不到，而且不會報錯。
                x = (f"XLOOKUP(TRIM(${ITEM}{p}),"
                     f"ARRAYFORMULA(TRIM('{resp_tab}'!${kc}:${kc})),"
                     f"'{resp_tab}'!${rc}:${rc})")
                fb = lit(seed.get(v_name, ""), is_date=(v_name in FORM_DATE_COLS))
                post = FORM_POST.get(v_name, "v")
                put(v_name, f'=IFERROR(LET(v,{x},IF(v="",{fb},{post})),{fb})')

        # 表上已經有人填過的人工欄位一律沿用，備援只當「這一格還是空的」時的初值
        for name in HUMAN_COLS:
            v = old_val(name)
            if v not in ("", None):
                put(name, v)

        miss = ",".join(f'IF({VC(n)}{p}="","{label}","")' for n, label in REQUIRED)
        put("還缺什麼(自動)",
            f'=IF(${ITEM}{p}="","",IF(TEXTJOIN("、",TRUE,{miss})="","✅ 資料齊了",'
            f'"缺："&TEXTJOIN("、",TRUE,{miss})))')
        rows.append(r)
    data.append({"range": f"{S_VENDOR}!A1", "values": rows})

    # ② 案主_產品規劃表（欄位順序＝PLAN_COLS，來源用①欄名對應）
    PLAN_SRC = {
        "產品名稱": "開團品項", "廠商官網": "廠商官網", "團購合作模式": "團購合作模式",
        "商品原價": "商品原價", "團購價": "團購價", "分潤％": "廠商合作%",
        "業績目標": "業績目標", "產品優點": "產品優點(要被提出的賣點)",
        "品項介紹連結": "品項介紹連結", "開團形式": "開團形式",
        "品項與價格明細": "品項與價格明細", "是否需回收試用品": "是否需回收試用品",
        "合作但書": "其他合作但書", "結單日期計算方式": "結單日期計算方式",
        "資料狀態": "資料狀態",
    }
    tgt_goal, tgt_act = col_letter(PLAN_COLS.index("業績目標")), col_letter(PLAN_COLS.index("實際達成"))
    rows = [PLAN_COLS]
    for i in range(N_PRODUCTS):
        p = i + 2
        row = []
        for c in PLAN_COLS:
            if c == "實際達成":
                row.append("")                                   # 手填
            elif c == "達成率":
                row.append(f'=IF(OR(${tgt_goal}{p}="",${tgt_goal}{p}=0,${tgt_act}{p}=""),'
                           f'"",${tgt_act}{p}/${tgt_goal}{p})')
            else:
                row.append(f'=IF({blocked(p)},"",{S_VENDOR}!{VC(PLAN_SRC[c])}{p})')
        rows.append(row)
    data.append({"range": f"{S_PLAN}!A1", "values": rows})

    # ④ 設定
    data.append({"range": f"{S_CFG}!A1", "values": CFG_ROWS})
    data.append({"range": f"{S_CFG}!E1",
                 "values": [["資料狀態清單", "是否清單", "負責人清單"]] +
                           [[CFG_STATUS[i] if i < len(CFG_STATUS) else "",
                             CFG_YN[i] if i < len(CFG_YN) else "",
                             CFG_OWNER[i] if i < len(CFG_OWNER) else ""]
                            for i in range(max(len(CFG_STATUS), len(CFG_YN), len(CFG_OWNER)))]})

    # ③ 案主_開團時程
    rows = [GANTT_COLS + [f'={S_CFG}!$B$10'] +
            [f'=IF({col_letter(GANTT_FIRST_DATE_COL + k - 1)}1="","",'
             f'{col_letter(GANTT_FIRST_DATE_COL + k - 1)}1+1)' for k in range(1, N_DAYS)]]
    for i in range(N_PRODUCTS):
        p = i + 2
        base = 2 + i * BLOCK_H          # 商品標題列
        t = {f"t{n+1}": base + 1 + n for n in range(TASKS_PER_BLOCK)}
        rows.append([f'=IF({blocked(p)},"",{S_VENDOR}!{ITEM}{p})',
                     f'=IF({blocked(p)},"",{S_VENDOR}!{VC("團購合作模式")}{p})',
                     "", "", "", "", ""])
        for n, (name, owner, sf, df) in enumerate(TASKS):
            r = base + 1 + n
            fmt = dict(V=S_VENDOR, C=S_CFG, p=p, r=r,
                       c_ship=VC("試用品可寄出日"), c_arr=VC("實際到貨日(覆寫)"),
                       c_end=VC("試用結束日(覆寫)"), c_rec=VC("是否需回收試用品"),
                       c_op=VC("正確開團日"), c_cl=VC("正確結團日"),
                       c_live=VC("Live Talk日期"), **t)
            start = sf.format(**fmt)
            days = df.format(**fmt)
            guard = f'IF({blocked(p)},"",'
            start = "=" + guard + start[1:] + ")"
            days = "=" + guard + days[1:] + ")"
            rows.append([
                "", name, owner, start, days,
                f'=IF(OR(D{r}="",E{r}=""),"",D{r}+E{r}-1)', "",
            ])
        rows.append([""] * 7)
    data.append({"range": f"{S_GANTT}!A1", "values": rows})

    # ⑧ 進度貼文（給案主的更新文，一鍵複製）
    #    逐商品組字串放隱藏頁，進度貼文只有一格＝整篇文章
    NUM = ["1️⃣", "2️⃣", "3️⃣", "4️⃣", "5️⃣", "6️⃣", "7️⃣", "8️⃣", "9️⃣"]
    lastp = N_PRODUCTS + 1
    pcalc = [["品項", "顯示名", "官網", "產品優點", "開團日", "結團日",
              "狀態", "給案主的備註", "分類", "序號", "段落"]]
    for i in range(N_PRODUCTS):
        p = i + 2
        r = i + 2
        v = lambda name: f"{S_VENDOR}!{VC(name)}{p}"
        num = ("CHOOSE(MIN($J%d,9)," % r) + ",".join(f'"{n}"' for n in NUM) + ")"
        pcalc.append([
            f'=IF({v("開團品項")}="","",{v("開團品項")})',
            f'=IF($A{r}="","",IF({v("對外顯示名(選填)")}<>"",'
            f'{v("對外顯示名(選填)")},$A{r}))',
            f'=IF($A{r}="","",{v("廠商官網")})',
            f'=IF($A{r}="","",{v("產品優點(要被提出的賣點)")})',
            f'=IF($A{r}="","",{v("正確開團日")})',
            f'=IF($A{r}="","",{v("正確結團日")})',
            f'=IF($A{r}="","",{v("資料狀態")})',
            f'=IF($A{r}="","",{v("給案主的備註")})',
            # 1=已進行中要完整介紹  2=還要問案主要不要試用  9=不列入（取消）
            f'=IFS($A{r}="",9,$G{r}="取消",9,$G{r}="待案主確認",3,'
            f'OR($C{r}<>"",$D{r}<>"",$E{r}<>""),1,TRUE,2)',
            f'=IFS($I{r}=9,"",$I{r}=1,COUNTIFS($I$2:$I{r},1),'
            f'$I{r}=3,COUNTIF($I$2:$I${lastp},1)+COUNTIFS($I$2:$I{r},3),'
            f'TRUE,COUNTIF($I$2:$I${lastp},1)+COUNTIF($I$2:$I${lastp},3)'
            f'+COUNTIFS($I$2:$I{r},2))',
            f'=IFS($I{r}=9,"",'
            f'$I{r}=2,{num}&$B{r}&IF($C{r}="","","："&$C{r}),'
            f'$I{r}=3,{num}&$B{r}&IF($C{r}="","",CHAR(10)&"網站："&$C{r})'
            f'&IF($H{r}="","",CHAR(10)&$H{r}),'
            f'TRUE,'
            f'{num}&$B{r}&CHAR(10)&'
            f'IF($C{r}="","","網站："&$C{r}&CHAR(10))&'
            f'IF($E{r}="","","📆預計開團日："&TEXT($E{r},"m/d")&'
            f'IF($F{r}="","","-"&TEXT($F{r},"m/d"))&CHAR(10))&'
            f'IF($D{r}="","","📌廠商介紹："&$D{r}&CHAR(10))&'
            f'IF($H{r}="","",$H{r}))',
        ])
    data.append({"range": f"{S_POSTCALC}!A1", "values": pcalc})

    j1 = (f'TEXTJOIN(CHAR(10)&CHAR(10),TRUE,'
          f'IFERROR(SORT(FILTER({S_POSTCALC}!$K$2:$K${lastp},'
          f'{S_POSTCALC}!$I$2:$I${lastp}=1,{S_POSTCALC}!$K$2:$K${lastp}<>""),'
          f'FILTER({S_POSTCALC}!$J$2:$J${lastp},'
          f'{S_POSTCALC}!$I$2:$I${lastp}=1,{S_POSTCALC}!$K$2:$K${lastp}<>""),TRUE),""))')
    j2 = (f'TEXTJOIN(CHAR(10),TRUE,'
          f'IFERROR(SORT(FILTER({S_POSTCALC}!$K$2:$K${lastp},'
          f'{S_POSTCALC}!$I$2:$I${lastp}=2,{S_POSTCALC}!$K$2:$K${lastp}<>""),'
          f'FILTER({S_POSTCALC}!$J$2:$J${lastp},'
          f'{S_POSTCALC}!$I$2:$I${lastp}=2,{S_POSTCALC}!$K$2:$K${lastp}<>""),TRUE),""))')
    j3 = (f'TEXTJOIN(CHAR(10)&CHAR(10),TRUE,'
          f'IFERROR(SORT(FILTER({S_POSTCALC}!$K$2:$K${lastp},'
          f'{S_POSTCALC}!$I$2:$I${lastp}=3,{S_POSTCALC}!$K$2:$K${lastp}<>""),'
          f'FILTER({S_POSTCALC}!$J$2:$J${lastp},'
          f'{S_POSTCALC}!$I$2:$I${lastp}=3,{S_POSTCALC}!$K$2:$K${lastp}<>""),TRUE),""))')
    data.append({"range": f"{S_POST}!A1", "values": [
        ["進度貼文（點一下 A3 → 複製，就可以貼給案主）"],
        ["內容自動來自①：網站/介紹/開團日都從廠商填的表單來；"
         "『給案主的備註』與『對外顯示名(選填)』在①手填；狀態=取消的不會列出。"],
        [f'=LET(a,{j1},b,{j2},c,{j3},'
         f'"案主午安～更新目前各商品團購進度，後續我們同步更新上 cue 表喔："&CHAR(10)&CHAR(10)'
         f'&a&IF(c="","",CHAR(10)&CHAR(10)&c)'
         f'&IF(b="","",CHAR(10)&CHAR(10)&'
         f'"❓以下想問問案主是否有興趣試用："&CHAR(10)&b))'],
    ]})

    # ⑦ 案主_開團總覽（案主點開就看到的那一頁）
    #    逐商品的運算放隱藏頁 _總覽運算，總覽只顯示「有內容的、且等案主的排最前面」
    G = S_GANTT
    calc = [["排序", "狀態", "品項", "目前在哪一步", "這一步到",
             "下一步", "下一步日期", "需要案主做什麼", "備註"]]
    for i in range(N_PRODUCTS):
        p = i + 2
        base = 2 + i * BLOCK_H
        r1, rN = base + 1, base + TASKS_PER_BLOCK
        r = i + 2                                   # _總覽運算的列號
        dd, ff, nn = (f"'{G}'!$D${r1}:$D${rN}", f"'{G}'!$F${r1}:$F${rN}",
                      f"'{G}'!$B${r1}:$B${rN}")
        calc.append([
            f'=IFS($C{r}="",99,$B{r}="🔴 等案主",1,$B{r}="🟡 我們處理中",2,'
            f'$B{r}="⏳ 等待中",3,$B{r}="⚪ 尚未排程",4,TRUE,5)',
            f'=IFS($C{r}="","",$D{r}="尚未排程","⚪ 尚未排程",'
            f'$D{r}="已完成","✅ 已完成",$D{r}="等待下一步","⏳ 等待中",'
            f'$H{r}<>"目前不用行動","🔴 等案主",TRUE,"🟡 我們處理中")',
            f"=IF('{G}'!A{base}=\"\",\"\",'{G}'!A{base})",
            f'=IF($C{r}="","",LET(d,{dd},f,{ff},n,{nn},'
            f'i,IFERROR(MATCH(1,ARRAYFORMULA((d<=TODAY())*(f>=TODAY())),0),0),'
            f'mx,IFERROR(MAX(f),0),'
            f'IF(i>0,INDEX(n,i),IF(mx=0,"尚未排程",'
            f'IF(TODAY()>mx,"已完成","等待下一步")))))',
            f'=IF($D{r}="","",IFERROR(INDEX({ff},MATCH($D{r},{nn},0)),""))',
            f'=IF($C{r}="","",LET(d,{dd},n,{nn},'
            f'nd,IFERROR(MINIFS(d,d,">"&TODAY()),0),'
            f'IF(nd=0,"",INDEX(n,MATCH(nd,d,0)))))',
            f'=IF($C{r}="","",IFERROR(MINIFS({dd},{dd},">"&TODAY()),""))',
            f'=IFS($C{r}="","",'
            f'$D{r}="公關品到貨・案主試用","收到試用品後開始試用，有問題隨時說",'
            f'$D{r}="試用回饋・確認是否開團","請回覆這一團要不要開、希望什麼時候開",'
            f'$D{r}="完成團購圖文","準備貼文內容（照片與素材我們提供）",'
            f'$D{r}="Live Talk時間","依約定時間進行 Live Talk",'
            f'TRUE,"目前不用行動")',
            f'=IF($C{r}="","",{S_VENDOR}!{VC("給案主的備註")}{p})',
        ])
    data.append({"range": f"{S_CALC}!A1", "values": calc})

    lastc = N_PRODUCTS + 1
    board = [
        ["開團總覽"], [], ["今天", "=TODAY()"],
        [f'=LET(n,COUNTIF({S_CALC}!$C$2:$C${lastc},"?*"),'
         f'a,COUNTIF({S_CALC}!$B$2:$B${lastc},"🔴 等案主"),'
         f'IF(n=0,"目前沒有進行中的團購，有新的團會自動出現在這裡",'
         f'"目前有 "&n&" 團在跑"&IF(a=0,"，目前沒有需要案主動作的項目",'
         f'"，其中 "&a&" 團在等案主回覆（已排在最上面）")))'],
        ["狀態", "品項", "目前在哪一步", "這一步到",
         "下一步", "下一步日期", "需要案主做什麼", "備註"],
        [f'=IFERROR(CHOOSECOLS(SORT(FILTER({S_CALC}!$A$2:$I${lastc},'
         f'{S_CALC}!$C$2:$C${lastc}<>""),1,TRUE,7,TRUE),2,3,4,5,6,7,8,9),"")'],
    ]
    data.append({"range": f"{S_BOARD}!A1", "values": board})

    # ⑥ 未對應的表單回覆（廠商填的品項名在①找不到 → 資料進不來，且沒人會發現）
    if resp_tab and resp_cols.get(FORM_KEY):
        kc = resp_cols[FORM_KEY]
        # 同樣用整欄；用「時間戳記是不是數字」區分真實回覆與標題列，不靠列號
        rng = f"'{resp_tab}'!${kc}:${kc}"
        real = f"ISNUMBER('{resp_tab}'!$A:$A)"
        names = f"{S_VENDOR}!${ITEM}$2:${ITEM}${N_PRODUCTS + 1}"
        cnt = (f'=IFERROR(SUMPRODUCT({real}*'
               f'(COUNTIF(ARRAYFORMULA(TRIM({names})),TRIM({rng}))=0)),0)')
        lst = (f'=IFERROR(FILTER(\'{resp_tab}\'!A:{col_letter(len(FORM_TO_VENDOR) + 1)},'
               f'{real},'
               f'COUNTIF(ARRAYFORMULA(TRIM({names})),TRIM({rng}))=0),'
               f'"（目前沒有未對應的回覆）")')
        # B 區：同一個品項名收到 2 筆以上回覆 → 會撞在同一列，第二檔進不去
        dup_cnt = (f'=IFERROR(SUMPRODUCT(({names}<>"")*'
                   f"(COUNTIF({rng},{names})>1)),0)")
        dup_lst = (f'=IFERROR(FILTER({names},{names}<>"",'
                   f'COUNTIF({rng},{names})>1),"（沒有同名重複）")')

        data.append({"range": f"{S_UNMATCHED}!A1", "values": [
            ["① 對不上的回覆　廠商填的「開團品項名稱」在①找不到，資料不會進系統"],
            ["　 處理：把品項補進①的『開團品項』欄（一字不差），或確認自動收件觸發器還在。"],
            [""],
            ["對不上的筆數", cnt],
            [""],
            [f"=ARRAYFORMULA('{resp_tab}'!A1:{col_letter(len(FORM_TO_VENDOR) + 1)}1)"],
            [lst],
        ]})
        data.append({"range": f"{S_UNMATCHED}!A{N_PRODUCTS + 12}", "values": [
            ["② 同名重複　同一個品項名收到 2 筆以上回覆，只有第一筆會生效"],
            ["　 處理：一個品項名＝一檔團。要再開一檔請改名區別，例如「品名｜11月團」。"],
            [""],
            ["同名的品項數", dup_cnt],
            [""],
            ["品項名"],
            [dup_lst],
        ]})

    # ⑤ 填寫說明
    help_rows = [
        ["團購作業主檔　使用說明", "", "", ""],
        ["", "", "", ""],
        ["★ 小編每次只要做兩件事", "", "", ""],
        ["1. 在①『開團品項』欄打上正式品名", "一團一列（廠商填表單也會自動長出來）", "", ""],
        ["2. 把廠商表單連結傳給廠商請他填", "廠商填完，①其他欄位自動長出來", "", ""],
        ["①『還缺什麼』欄會直接告訴你哪一家還沒填完，不用自己核對。", "", "", ""],
        ["⚠️ 廠商填的『開團品項名稱』要跟①的『開團品項』一字不差，才接得上；",
         "對不上的會被抓到『表單回覆_待處理』分頁，記得去看。", "", ""],
        ["", "", "", ""],
        ["★★ 案主端的閘門：①『確認開團・同步案主』勾選框", "", "", ""],
        ["沒勾", "案主完全看不到這個品項", "②③與案主表都留白", "廠商資料仍在①，內部照樣看得到"],
        ["勾了", "資料才同步給案主", "②③與案主表立刻出現", "取消勾選就會馬上收回"],
        ["確定要開這一檔、資料也齊了，才勾。勾選框若變成紅底，表示資料還沒齊就勾了。", "", "", ""],
        ["", "", "", ""],
        ["分頁", "誰填", "做什麼", "備註"],
        ["①廠商開團資料", "小編打品項＋廠商填表單",
         "小編只打『開團品項』，其餘由表單自動帶入", "『還缺什麼』欄＝待辦清單"],
        ["②案主_產品規劃表", "系統自動（只有『實際達成』手填）",
         "對應案主表的『產品開團規劃表』", "全部公式，不要手改"],
        ["③案主_開團時程", "系統自動（只有『備註』手填）",
         "每一團 10 個任務的甘特圖", "日期由①算出來，不要手改 D/E/F 欄"],
        ["④設定", "維尼", "改天數規則（寄送7天、試用14天…）", "改這裡整份時程會一起重算"],
        ["", "", "", ""],
        ["日期怎麼算出來的", "", "", ""],
        ["1. 確認公關品寄送", "← ①試用品可寄出日", "← 設定『寄送耗時』(預設7天)",
         "①填『實際到貨日(覆寫)』可改成實際天數"],
        ["2. 公關品到貨・案主試用", "← 上一步結束+1（或①實際到貨日）", "← 設定『試用期』(預設14天)",
         "①填『試用結束日(覆寫)』可延長或縮短"],
        ["3. 試用回饋・確認是否開團", "← 上一步結束+1", "← 設定『案主回饋期』(預設3天)",
         "這一關決定要不要開團"],
        ["4. 試用品回收", "← 第3步結束+1", "← 設定『試用品回收期』", "只有①填『是』才會出現"],
        ["5. 完成團購圖文", "← 第3步結束+1", "← 設定『圖文製作』(預設7天)", ""],
        ["6. 團購開團", "← ①正確開團日；沒填就用第5步結束+1",
         "← 正確結團日−正確開團日；沒填就用設定『團購天數』", "①填了正確開團/結團日就以實際為準"],
        ["7. 開話題聊商品", "← 開團日+2", "1 天", ""],
        ["8. 催單", "← 結團日−1", "1 天", ""],
        ["9. 廠商後台報表結算", "← 結團日+1", "← 設定『結團後廠商結算』", ""],
        ["10. 開發票請款", "← 上一步結束+1", "← 設定『結算後開發票請款』", ""],
        ["", "", "", ""],
        ["同步到案主表", "", "", ""],
        ["案主看的表", "", "", ""],
        ["https://docs.google.com/spreadsheets/d/PUT_YOUR_CLIENT_SHEET_ID_HERE/edit", "", "", ""],
        ["②③兩個分頁的內容就是要貼過去的版本；同步前先由維尼確認。", "", "", ""],
    ]
    data.append({"range": f"{S_HELP}!A1", "values": help_rows})

    return data


# ---------------------------------------------------------------- 格式
HDR = {"backgroundColor": {"red": 0.18, "green": 0.36, "blue": 0.31},
       "textFormat": {"bold": True, "foregroundColor": {"red": 1, "green": 1, "blue": 1}, "fontSize": 10}}
SOFT = {"backgroundColor": {"red": 0.93, "green": 0.96, "blue": 0.93}}


def build_format(ids, existing_cf):
    # 重跑時先清掉舊的條件格式，避免規則疊加
    req = []
    for title, n in existing_cf.items():
        req += [{"deleteConditionalFormatRule": {"sheetId": ids[title], "index": i}}
                for i in range(n - 1, -1, -1)]
    gid_v, gid_p, gid_g, gid_c, gid_h = (ids[S_VENDOR], ids[S_PLAN], ids[S_GANTT], ids[S_CFG], ids[S_HELP])

    def hdr(gid, ncols):
        return {"repeatCell": {
            "range": {"sheetId": gid, "startRowIndex": 0, "endRowIndex": 1, "endColumnIndex": ncols},
            "cell": {"userEnteredFormat": HDR},
            "fields": "userEnteredFormat(backgroundColor,textFormat)"}}

    req += [hdr(gid_v, len(VENDOR_COLS)), hdr(gid_p, len(PLAN_COLS)),
            hdr(gid_g, GANTT_FIRST_DATE_COL), hdr(gid_c, 8), hdr(gid_h, 4)]

    # 日期欄位格式（①）
    vi = VENDOR_COLS.index
    pi = PLAN_COLS.index
    for c in [vi(n) for n in ("登記日期", "試用品可寄出日", "實際到貨日(覆寫)",
                              "試用結束日(覆寫)", "正確開團日", "正確結團日",
                              "Live Talk日期")]:
        req.append({"repeatCell": {
            "range": {"sheetId": gid_v, "startRowIndex": 1, "startColumnIndex": c, "endColumnIndex": c + 1},
            "cell": {"userEnteredFormat": {"numberFormat": {"type": "DATE", "pattern": "yyyy/m/d"}}},
            "fields": "userEnteredFormat.numberFormat"}})

    # 百分比 / 金額
    for gid, c, kind in ((gid_v, vi("廠商合作%"), "PERCENT"), (gid_p, pi("分潤％"), "PERCENT"),
                         (gid_p, pi("達成率"), "PERCENT"),
                         (gid_v, vi("商品原價"), "NUMBER"), (gid_v, vi("團購價"), "NUMBER"),
                         (gid_v, vi("業績目標"), "NUMBER"),
                         (gid_p, pi("商品原價"), "NUMBER"), (gid_p, pi("團購價"), "NUMBER"),
                         (gid_p, pi("業績目標"), "NUMBER"), (gid_p, pi("實際達成"), "NUMBER")):
        pat = "0.0%" if kind == "PERCENT" else "#,##0"
        req.append({"repeatCell": {
            "range": {"sheetId": gid, "startRowIndex": 1, "startColumnIndex": c, "endColumnIndex": c + 1},
            "cell": {"userEnteredFormat": {"numberFormat": {"type": kind, "pattern": pat}}},
            "fields": "userEnteredFormat.numberFormat"}})

    # ③ 甘特：D/F 日期、日期軸格式與寬度
    for c in (3, 5):
        req.append({"repeatCell": {
            "range": {"sheetId": gid_g, "startRowIndex": 1, "startColumnIndex": c, "endColumnIndex": c + 1},
            "cell": {"userEnteredFormat": {"numberFormat": {"type": "DATE", "pattern": "m/d"},
                                           "horizontalAlignment": "CENTER"}},
            "fields": "userEnteredFormat(numberFormat,horizontalAlignment)"}})
    req.append({"repeatCell": {
        "range": {"sheetId": gid_g, "startRowIndex": 0, "endRowIndex": 1,
                  "startColumnIndex": GANTT_FIRST_DATE_COL,
                  "endColumnIndex": GANTT_FIRST_DATE_COL + N_DAYS},
        "cell": {"userEnteredFormat": {"numberFormat": {"type": "DATE", "pattern": "m/d"},
                                       "horizontalAlignment": "CENTER",
                                       "textRotation": {"angle": 90},
                                       "textFormat": {"fontSize": 8, "bold": False,
                                                      "foregroundColor": {"red": 1, "green": 1, "blue": 1}},
                                       "backgroundColor": {"red": 0.18, "green": 0.36, "blue": 0.31}}},
        "fields": "userEnteredFormat(numberFormat,horizontalAlignment,textRotation,textFormat,backgroundColor)"}})
    req.append({"updateDimensionProperties": {
        "range": {"sheetId": gid_g, "dimension": "COLUMNS",
                  "startIndex": GANTT_FIRST_DATE_COL, "endIndex": GANTT_FIRST_DATE_COL + N_DAYS},
        "properties": {"pixelSize": 22}, "fields": "pixelSize"}})
    for idx, w in ((0, 150), (1, 210), (2, 90), (3, 80), (4, 60), (5, 80), (6, 160)):
        req.append({"updateDimensionProperties": {
            "range": {"sheetId": gid_g, "dimension": "COLUMNS", "startIndex": idx, "endIndex": idx + 1},
            "properties": {"pixelSize": w}, "fields": "pixelSize"}})

    # ① 欄寬
    for idx, w in ((0, 85), (vi("開團品項"), 180), (vi("品項與價格明細"), 260),
                   (vi("品項介紹連結"), 200), (vi("產品優點(要被提出的賣點)"), 260),
                   (vi("團購合作模式"), 260), (vi("其他合作但書"), 260),
                   (vi("結單日期計算方式"), 200), (vi("備註"), 200),
                   (vi("還缺什麼(自動)"), 340)):
        req.append({"updateDimensionProperties": {
            "range": {"sheetId": gid_v, "dimension": "COLUMNS", "startIndex": idx, "endIndex": idx + 1},
            "properties": {"pixelSize": w}, "fields": "pixelSize"}})

    # 商品區塊標題列上色
    for i in range(N_PRODUCTS):
        r = 1 + i * BLOCK_H
        req.append({"repeatCell": {
            "range": {"sheetId": gid_g, "startRowIndex": r, "endRowIndex": r + 1,
                      "endColumnIndex": GANTT_FIRST_DATE_COL},
            "cell": {"userEnteredFormat": {**SOFT, "textFormat": {"bold": True, "fontSize": 11},
                                           "wrapStrategy": "CLIP"}},
            "fields": "userEnteredFormat(backgroundColor,textFormat,wrapStrategy)"}})

    gantt_range = {"sheetId": gid_g, "startRowIndex": 1, "endRowIndex": GANTT_ROWS,
                   "startColumnIndex": GANTT_FIRST_DATE_COL,
                   "endColumnIndex": GANTT_FIRST_DATE_COL + N_DAYS}
    dcol = col_letter(GANTT_FIRST_DATE_COL)
    # 今天
    req.append({"addConditionalFormatRule": {"index": 0, "rule": {
        "ranges": [gantt_range],
        "booleanRule": {"condition": {"type": "CUSTOM_FORMULA",
                                      "values": [{"userEnteredValue": f'={dcol}$1=TODAY()'}]},
                        "format": {"backgroundColor": {"red": 0.99, "green": 0.93, "blue": 0.80}}}}}})
    # 任務長條
    req.append({"addConditionalFormatRule": {"index": 0, "rule": {
        "ranges": [gantt_range],
        "booleanRule": {"condition": {"type": "CUSTOM_FORMULA", "values": [{"userEnteredValue":
                        f'=AND($D2<>"",$F2<>"",{dcol}$1>=$D2,{dcol}$1<=$F2)'}]},
                        "format": {"backgroundColor": {"red": 0.36, "green": 0.60, "blue": 0.47}}}}}})

    # 下拉：是否需回收 / 資料狀態
    req.append({"setDataValidation": {
        "range": {"sheetId": gid_v, "startRowIndex": 1,
                  "startColumnIndex": vi("是否需回收試用品"),
                  "endColumnIndex": vi("是否需回收試用品") + 1},
        "rule": {"condition": {"type": "ONE_OF_LIST",
                               "values": [{"userEnteredValue": v} for v in CFG_YN]},
                 "showCustomUi": True, "strict": False}}})
    # 閘門：勾選框
    req.append({"setDataValidation": {
        "range": {"sheetId": gid_v, "startRowIndex": 1,
                  "startColumnIndex": vi(GATE), "endColumnIndex": vi(GATE) + 1},
        "rule": {"condition": {"type": "BOOLEAN"}, "showCustomUi": True}}})
    req.append({"repeatCell": {
        "range": {"sheetId": gid_v, "startRowIndex": 1,
                  "startColumnIndex": vi(GATE), "endColumnIndex": vi(GATE) + 1},
        "cell": {"userEnteredFormat": {"horizontalAlignment": "CENTER"}},
        "fields": "userEnteredFormat.horizontalAlignment"}})
    # 勾了但資料還沒齊 → 整欄標警示色
    req.append({"addConditionalFormatRule": {"index": 0, "rule": {
        "ranges": [{"sheetId": gid_v, "startRowIndex": 1,
                    "startColumnIndex": vi(GATE), "endColumnIndex": vi(GATE) + 1}],
        "booleanRule": {
            "condition": {"type": "CUSTOM_FORMULA", "values": [{"userEnteredValue":
                f'=AND(${VC(GATE)}2=TRUE,LEFT(${VC("還缺什麼(自動)")}2,1)="缺")'}]},
            "format": {"backgroundColor": {"red": 1, "green": 0.85, "blue": 0.80}}}}}})

    req.append({"setDataValidation": {
        "range": {"sheetId": gid_v, "startRowIndex": 1,
                  "startColumnIndex": vi("資料狀態"), "endColumnIndex": vi("資料狀態") + 1},
        "rule": {"condition": {"type": "ONE_OF_LIST",
                               "values": [{"userEnteredValue": v} for v in CFG_STATUS]},
                 "showCustomUi": True, "strict": False}}})

    # 總覽頁
    if S_BOARD in ids:
        gid_b = ids[S_BOARD]
        req.append({"repeatCell": {
            "range": {"sheetId": gid_b, "startRowIndex": 4, "endRowIndex": 5,
                      "endColumnIndex": 8},
            "cell": {"userEnteredFormat": HDR},
            "fields": "userEnteredFormat(backgroundColor,textFormat)"}})
        req.append({"repeatCell": {
            "range": {"sheetId": gid_b, "startRowIndex": 0, "endRowIndex": 1,
                      "endColumnIndex": 1},
            "cell": {"userEnteredFormat": {
                "textFormat": {"bold": True, "fontSize": 16},
                "wrapStrategy": "CLIP"}},
            "fields": "userEnteredFormat(textFormat,wrapStrategy)"}})
        req.append({"repeatCell": {
            "range": {"sheetId": gid_b, "startRowIndex": 3, "endRowIndex": 4,
                      "endColumnIndex": 1},
            "cell": {"userEnteredFormat": {
                "textFormat": {"bold": True, "fontSize": 11,
                               "foregroundColor": {"red": 0.12, "green": 0.29, "blue": 0.19}},
                "wrapStrategy": "CLIP"}},
            "fields": "userEnteredFormat(textFormat,wrapStrategy)"}})
        for c in (1, 2):   # B3 今天、日期欄
            pass
        req.append({"repeatCell": {
            "range": {"sheetId": gid_b, "startRowIndex": 2, "endRowIndex": 3,
                      "startColumnIndex": 1, "endColumnIndex": 2},
            "cell": {"userEnteredFormat": {"numberFormat": {
                "type": "DATE", "pattern": "yyyy/m/d（ddd）"},
                "horizontalAlignment": "LEFT"}},
            "fields": "userEnteredFormat(numberFormat,horizontalAlignment)"}})
        for c in (3, 5):   # 這一步到、下一步日期
            req.append({"repeatCell": {
                "range": {"sheetId": gid_b, "startRowIndex": 5,
                          "startColumnIndex": c, "endColumnIndex": c + 1},
                "cell": {"userEnteredFormat": {"numberFormat": {
                    "type": "DATE", "pattern": "m/d"},
                    "horizontalAlignment": "CENTER"}},
                "fields": "userEnteredFormat(numberFormat,horizontalAlignment)"}})
        for idx, w in ((0, 110), (1, 190), (2, 180), (3, 80),
                       (4, 170), (5, 90), (6, 280), (7, 220)):
            req.append({"updateDimensionProperties": {
                "range": {"sheetId": gid_b, "dimension": "COLUMNS",
                          "startIndex": idx, "endIndex": idx + 1},
                "properties": {"pixelSize": w}, "fields": "pixelSize"}})
        # 等案主回覆的那一列整列highlight
        req.append({"addConditionalFormatRule": {"index": 0, "rule": {
            "ranges": [{"sheetId": gid_b, "startRowIndex": 5,
                        "endRowIndex": N_PRODUCTS + 6, "endColumnIndex": 8}],
            "booleanRule": {
                "condition": {"type": "CUSTOM_FORMULA",
                              "values": [{"userEnteredValue": '=$A6="🔴 等案主"'}]},
                "format": {"backgroundColor": {"red": 1, "green": 0.93, "blue": 0.90}}}}}})

    # 未對應回覆頁：標題列樣式＋時間戳記格式＋欄寬
    if S_UNMATCHED in ids:
        gid_u = ids[S_UNMATCHED]
        req.append({"repeatCell": {
            "range": {"sheetId": gid_u, "startRowIndex": 5, "endRowIndex": 6,
                      "endColumnIndex": 22},
            "cell": {"userEnteredFormat": HDR},
            "fields": "userEnteredFormat(backgroundColor,textFormat)"}})
        req.append({"repeatCell": {
            "range": {"sheetId": gid_u, "startRowIndex": 6, "startColumnIndex": 0,
                      "endColumnIndex": 1},
            "cell": {"userEnteredFormat": {"numberFormat": {
                "type": "DATE_TIME", "pattern": "yyyy/m/d HH:mm"}}},
            "fields": "userEnteredFormat.numberFormat"}})
        req.append({"repeatCell": {
            "range": {"sheetId": gid_u, "startRowIndex": 0, "endRowIndex": 4,
                      "endColumnIndex": 1},
            "cell": {"userEnteredFormat": {"textFormat": {"bold": True},
                                           "wrapStrategy": "CLIP"}},
            "fields": "userEnteredFormat(textFormat,wrapStrategy)"}})
        req.append({"updateDimensionProperties": {
            "range": {"sheetId": gid_u, "dimension": "COLUMNS",
                      "startIndex": 0, "endIndex": 22},
            "properties": {"pixelSize": 140}, "fields": "pixelSize"}})

    # 說明頁
    req.append({"updateDimensionProperties": {
        "range": {"sheetId": gid_h, "dimension": "COLUMNS", "startIndex": 0, "endIndex": 4},
        "properties": {"pixelSize": 300}, "fields": "pixelSize"}})
    return req


def main():
    sid, created = ensure_spreadsheet()
    ids = sheet_ids(sid)

    res = gws("sheets", "spreadsheets", "get",
              params={"spreadsheetId": sid,
                      "fields": "sheets(properties/title,conditionalFormats)"})
    existing_cf, candidates = {}, []
    for s in res.get("sheets", []):
        t = s["properties"]["title"]
        if t in (S_GANTT, S_VENDOR, S_BOARD):
            existing_cf[t] = len(s.get("conditionalFormats", []))
        if any(t.startswith(x) for x in ("表單回覆", "表單回應", "Form Responses")):
            candidates.append(t)

    # 表單改版會留下舊的回應分頁（綁在舊表單上、API 刪不掉），
    # 所以不是「找到就用」，而是挑標題列對得最多的那個。
    resp_tab, resp_cols = None, {}
    best = -1
    for t in candidates:
        hdr = gws("sheets", "spreadsheets", "values", "get",
                  params={"spreadsheetId": sid, "range": f"'{t}'!1:1"})
        cols = {h.strip(): col_letter(i)
                for i, h in enumerate(hdr.get("values", [[]])[0]) if h}
        score = sum(1 for q in FORM_TO_VENDOR if q in cols) + (100 if FORM_KEY in cols else 0)
        if score > best:
            best, resp_tab, resp_cols = score, t, cols
    if len(candidates) > 1:
        print(f"回應分頁候選 {candidates} → 選用「{resp_tab}」")
    print(f"表單回應分頁：{resp_tab or '（尚未連結，①維持手動）'}")

    if resp_tab:
        unmatched = [q for q in FORM_TO_VENDOR if q not in resp_cols]
        print(f"  對到 {len(FORM_TO_VENDOR) - len(unmatched)}/{len(FORM_TO_VENDOR)} 題"
              + (f"；對不到：{unmatched}" if unmatched else ""))
        if FORM_KEY not in resp_cols:
            print(f"  ⚠️ 找不到比對鍵「{FORM_KEY}」，①維持手動")

    # 欄數可能因改版變多，先確保格線夠大再寫值
    gws("sheets", "spreadsheets", "batchUpdate", params={"spreadsheetId": sid},
        body={"requests": [{"updateSheetProperties": {
            "properties": {"sheetId": ids[S_VENDOR],
                           "gridProperties": {"columnCount": len(VENDOR_COLS)}},
            "fields": "gridProperties.columnCount"}},
            {"updateSheetProperties": {
                "properties": {"sheetId": ids[S_PLAN],
                               "gridProperties": {"columnCount": len(PLAN_COLS)}},
                "fields": "gridProperties.columnCount"}}]})

    # 先把①現有內容讀下來，重寫時才不會蓋掉人工填的格子（尤其是勾選框）
    cur = gws("sheets", "spreadsheets", "values", "get",
              params={"spreadsheetId": sid,
                      "range": f"{S_VENDOR}!A1:{col_letter(len(VENDOR_COLS) + 4)}",
                      "valueRenderOption": "UNFORMATTED_VALUE",
                      "dateTimeRenderOption": "FORMATTED_STRING"})
    rows_now = cur.get("values", [])
    live_hdr = rows_now[0] if rows_now else []
    live = rows_now[1:] if rows_now else []
    hidx = {str(h).strip(): i for i, h in enumerate(live_hdr) if h}
    def _oi(n):
        if n in hidx:
            return hidx[n]
        for o in COL_RENAMES.get(n, []):
            if o in hidx:
                return hidx[o]
        return None
    kept = sum(1 for row in live for n in HUMAN_COLS
               if _oi(n) is not None and _oi(n) < len(row) and row[_oi(n)] not in ("", None))
    gone = [n for n in HUMAN_COLS if _oi(n) is None]
    print(f"  保留人工欄位 {kept} 格（含勾選框）"
          + (f"；新欄位（線上還沒有）：{gone}" if gone else ""))

    for tab, hid, rows, cols in ((S_POST, False, 20, 3),
                                 (S_POSTCALC, True, N_PRODUCTS + 2, 11)):
        if tab not in ids:
            gws("sheets", "spreadsheets", "batchUpdate", params={"spreadsheetId": sid},
                body={"requests": [{"addSheet": {"properties": {
                    "title": tab, "hidden": hid,
                    "gridProperties": {"rowCount": rows, "columnCount": cols}}}}]})
            ids = sheet_ids(sid)
            print(f"  已新增分頁「{tab}」")

    if S_CALC not in ids:
        gws("sheets", "spreadsheets", "batchUpdate", params={"spreadsheetId": sid},
            body={"requests": [{"addSheet": {"properties": {
                "title": S_CALC, "hidden": True,
                "gridProperties": {"rowCount": N_PRODUCTS + 2, "columnCount": 9}}}}]})
        ids = sheet_ids(sid)
        print(f"  已新增隱藏分頁「{S_CALC}」")

    if S_BOARD not in ids:
        gws("sheets", "spreadsheets", "batchUpdate", params={"spreadsheetId": sid},
            body={"requests": [{"addSheet": {"properties": {
                "title": S_BOARD, "index": 0,
                "gridProperties": {"rowCount": N_PRODUCTS + 10, "columnCount": 8,
                                   "frozenRowCount": 5}}}}]})
        ids = sheet_ids(sid)
        print(f"  已新增分頁「{S_BOARD}」")

    if resp_tab and S_UNMATCHED not in ids:
        if S_UNMATCHED_OLD in ids:      # 舊名改新名，不另開一張
            gws("sheets", "spreadsheets", "batchUpdate", params={"spreadsheetId": sid},
                body={"requests": [{"updateSheetProperties": {
                    "properties": {"sheetId": ids[S_UNMATCHED_OLD], "title": S_UNMATCHED},
                    "fields": "title"}}]})
            print(f"  分頁改名 {S_UNMATCHED_OLD} → {S_UNMATCHED}")
        else:
            gws("sheets", "spreadsheets", "batchUpdate", params={"spreadsheetId": sid},
                body={"requests": [{"addSheet": {"properties": {
                    "title": S_UNMATCHED, "index": 1,
                    "gridProperties": {"rowCount": 200, "columnCount": 24}}}}]})
            print(f"  已新增分頁「{S_UNMATCHED}」")
        ids = sheet_ids(sid)

    # 總覽的 A6 是會往右往下展開的陣列公式；舊版留下的逐列公式會擋住它（#REF!），先清乾淨
    if S_BOARD in ids:
        gws("sheets", "spreadsheets", "values", "clear",
            params={"spreadsheetId": sid,
                    "range": f"{S_BOARD}!A6:I{N_PRODUCTS + 10}"})

    gws("sheets", "spreadsheets", "values", "batchUpdate",
        params={"spreadsheetId": sid},
        body={"valueInputOption": "USER_ENTERED",
              "data": build_values(resp_tab, resp_cols, live, live_hdr)})
    print("內容寫入完成")

    gws("sheets", "spreadsheets", "batchUpdate",
        params={"spreadsheetId": sid}, body={"requests": build_format(ids, existing_cf)})
    print("格式套用完成")

    print(f"\nhttps://docs.google.com/spreadsheets/d/{sid}/edit")


if __name__ == "__main__":
    main()
