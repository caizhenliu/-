from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy

doc = Document()

# ── 頁面設定 ──────────────────────────────────────────────────
section = doc.sections[0]
section.page_width  = Cm(21)
section.page_height = Cm(29.7)
section.left_margin = section.right_margin = Cm(2.5)
section.top_margin  = section.bottom_margin = Cm(2.5)

# ── 樣式輔助 ─────────────────────────────────────────────────
def set_font(run, size=12, bold=False, color=None, name="微軟正黑體"):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    if color:
        run.font.color.rgb = RGBColor(*color)
    r = run._r
    rPr = r.get_or_add_rPr()
    rFonts = OxmlElement('w:rFonts')
    rFonts.set(qn('w:eastAsia'), name)
    rPr.insert(0, rFonts)

def heading(text, level=1, color=(31, 78, 121)):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after  = Pt(6)
    run = p.add_run(text)
    sizes = {1: 18, 2: 14, 3: 12}
    set_font(run, size=sizes.get(level, 12), bold=True, color=color)
    return p

def body(text, indent=0, bullet=False, size=11):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4)
    if bullet:
        p.style = doc.styles['List Bullet']
    if indent:
        p.paragraph_format.left_indent = Cm(indent)
    run = p.add_run(text)
    set_font(run, size=size)
    return p

def add_table(headers, rows, col_widths=None):
    t = doc.add_table(rows=1 + len(rows), cols=len(headers))
    t.style = 'Table Grid'
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    # header row
    hdr = t.rows[0]
    for i, h in enumerate(headers):
        cell = hdr.cells[i]
        cell.text = h
        run = cell.paragraphs[0].runs[0]
        set_font(run, size=10, bold=True, color=(255, 255, 255))
        shd = OxmlElement('w:shd')
        shd.set(qn('w:fill'), '1F4E79')
        shd.set(qn('w:color'), 'auto')
        shd.set(qn('w:val'),   'clear')
        cell._tc.get_or_add_tcPr().append(shd)
    # data rows
    for ri, row in enumerate(rows):
        for ci, val in enumerate(row):
            cell = t.rows[ri + 1].cells[ci]
            cell.text = str(val)
            run = cell.paragraphs[0].runs[0]
            set_font(run, size=10)
            if ri % 2 == 0:
                shd = OxmlElement('w:shd')
                shd.set(qn('w:fill'), 'DCE6F1')
                shd.set(qn('w:color'), 'auto')
                shd.set(qn('w:val'),   'clear')
                cell._tc.get_or_add_tcPr().append(shd)
    if col_widths:
        for ci, w in enumerate(col_widths):
            for row in t.rows:
                row.cells[ci].width = Cm(w)
    doc.add_paragraph()
    return t

# ══════════════════════════════════════════════════════════════
# 封面
# ══════════════════════════════════════════════════════════════
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(60)
run = p.add_run("暨大二手書交換平台")
set_font(run, size=26, bold=True, color=(31, 78, 121))

p2 = doc.add_paragraph()
p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
run2 = p2.add_run("系統架構、技術說明與流程文件")
set_font(run2, size=14, color=(89, 89, 89))

p3 = doc.add_paragraph()
p3.alignment = WD_ALIGN_PARAGRAPH.CENTER
p3.paragraph_format.space_before = Pt(8)
run3 = p3.add_run("National Chi Nan University  ·  2026")
set_font(run3, size=11, color=(89, 89, 89))

doc.add_page_break()

# ══════════════════════════════════════════════════════════════
# 1. 系統概述
# ══════════════════════════════════════════════════════════════
heading("一、系統概述", 1)
body("暨大二手書交換平台（bookweb）是專為國立暨南國際大學學生設計的二手教科書買賣媒合系統。"
     "學生可透過網頁瀏覽、搜尋校內同學上架的二手書，並以面交方式完成交易。"
     "系統支援即時聊天、圖片上傳、多時段面交管理等功能。")

# ══════════════════════════════════════════════════════════════
# 2. 技術架構
# ══════════════════════════════════════════════════════════════
heading("二、技術架構總覽", 1)

heading("2.1 前端技術", 2)
body("前端採用「伺服器端渲染（SSR）」架構，由後端 Jinja2 模板引擎產生 HTML，再透過 Bootstrap 進行響應式排版。")

add_table(
    ["分類", "技術 / 套件", "版本 / 說明"],
    [
        ["模板引擎", "Jinja2",            "3.1.3｜由 FastAPI 整合，負責動態 HTML 渲染"],
        ["CSS 框架", "Bootstrap",         "5.3.2｜Grid、元件、響應式佈局"],
        ["圖示庫",   "Bootstrap Icons",   "1.11.3｜全站圖示"],
        ["自訂樣式", "style.css",         "靜態檔：自訂導覽列、卡片、按鈕風格"],
        ["JS 互動",  "main.js",           "靜態檔：Flash 訊息、表單互動邏輯"],
        ["日期選取", "weekpicker.js",     "靜態檔：面交時段週選取器"],
        ["即時通訊", "WebSocket API",     "瀏覽器原生 WebSocket，連接後端聊天 WS 端點"],
        ["CDN",      "jsDelivr",          "載入 Bootstrap CSS/JS（無需本機安裝）"],
    ],
    col_widths=[2.5, 4, 9]
)

heading("2.2 後端技術", 2)
body("後端以 Python FastAPI 框架為核心，搭配 Uvicorn ASGI 伺服器運行，並透過 SQLAlchemy ORM 存取 MySQL 資料庫。")

add_table(
    ["分類", "技術 / 套件", "版本 / 說明"],
    [
        ["Web 框架",  "FastAPI",           "0.110.0｜高效能 Python 非同步框架，支援 WebSocket"],
        ["ASGI 伺服器","Uvicorn",          "0.27.1｜FastAPI 的生產級伺服器"],
        ["ORM",       "SQLAlchemy",        "≥2.0.36｜資料庫模型定義與查詢"],
        ["資料庫驅動","PyMySQL",           "1.1.0｜Python 連接 MySQL"],
        ["密碼雜湊",  "bcrypt",            "≥4.0.0｜使用者密碼加密儲存"],
        ["Session",   "Starlette SessionMiddleware", "Cookie-based 有狀態登入 Session"],
        ["圖片儲存",  "Cloudinary SDK",    "1.40.0｜圖片上傳至 Cloudinary CDN"],
        ["環境變數",  "python-dotenv",     "1.0.1｜讀取 .env 設定"],
        ["表單解析",  "python-multipart",  "0.0.9｜處理 multipart/form-data 檔案上傳"],
        ["加密工具",  "itsdangerous",      "2.1.2｜Session 簽名驗證"],
        ["HTML 模板", "Jinja2",            "3.1.3｜後端模板渲染"],
    ],
    col_widths=[3, 4.5, 8]
)

heading("2.3 資料庫", 2)
add_table(
    ["環境", "資料庫", "說明"],
    [
        ["本機開發", "MySQL (localhost:3306)", "透過 .env 設定連線，預設資料庫名稱 bookweb"],
        ["雲端部署", "Railway MySQL",          "透過 DATABASE_URL / MYSQL_URL 環境變數自動切換"],
    ],
    col_widths=[3, 5, 7.5]
)

heading("2.4 雲端服務與部署", 2)
add_table(
    ["服務", "平台", "說明"],
    [
        ["Web 應用程式", "Render",      "以 render.yaml 定義，uvicorn 啟動，免費方案"],
        ["關聯式資料庫", "Railway",     "MySQL free plan，透過 DATABASE_URL 注入"],
        ["圖片 CDN",     "Cloudinary",  "書籍照片上傳雲端，返回 HTTPS 永久連結"],
    ],
    col_widths=[3.5, 3, 9]
)

# ══════════════════════════════════════════════════════════════
# 3. 資料庫 Schema
# ══════════════════════════════════════════════════════════════
heading("三、資料庫結構（Schema）", 1)
body("系統共有 8 張資料表，以下說明各表欄位與用途。")

tables_info = [
    ("users（使用者）", [
        ["id",            "INT PK",      "使用者唯一識別碼"],
        ["student_id",    "VARCHAR(20)", "學號，唯一索引，作為登入帳號"],
        ["password_hash", "VARCHAR(200)","bcrypt 雜湊後的密碼"],
        ["name",          "VARCHAR(50)", "姓名"],
        ["department",    "VARCHAR(100)","系所"],
        ["phone",         "VARCHAR(20)", "電話（選填）"],
        ["line_id",       "VARCHAR(50)", "LINE ID（選填）"],
        ["created_at",    "DATETIME",    "建立時間"],
    ]),
    ("books（書籍）", [
        ["id",          "INT PK",       "書籍唯一識別碼"],
        ["title",       "VARCHAR(200)", "書名"],
        ["author",      "VARCHAR(100)", "作者（選填）"],
        ["isbn",        "VARCHAR(20)",  "ISBN（選填）"],
        ["price",       "INT",          "定價（元）"],
        ["condition",   "VARCHAR(20)",  "新舊程度：new / like_new / good / fair / acceptable"],
        ["department",  "VARCHAR(100)", "適用系所"],
        ["description", "TEXT",         "補充說明"],
        ["seller_id",   "INT FK→users", "賣家"],
        ["status",      "VARCHAR(20)",  "狀態：available（上架）/ locked（交易中）/ sold（已售）"],
        ["created_at",  "DATETIME",     "上架時間"],
    ]),
    ("book_photos（書籍照片）", [
        ["id",      "INT PK",          "照片識別碼"],
        ["book_id", "INT FK→books",    "所屬書籍"],
        ["filename","VARCHAR(500)",    "Cloudinary 圖片 HTTPS URL"],
    ]),
    ("time_slots（面交時段）", [
        ["id",       "INT PK",       "時段識別碼"],
        ["book_id",  "INT FK→books", "所屬書籍"],
        ["date",     "VARCHAR(50)",  "日期字串"],
        ["time_str", "VARCHAR(50)",  "時間字串"],
        ["location", "VARCHAR(200)", "地點"],
    ]),
    ("orders（訂單）", [
        ["id",               "INT PK",              "訂單識別碼"],
        ["book_id",          "INT FK→books",         "書籍"],
        ["buyer_id",         "INT FK→users",         "買家"],
        ["timeslot_id",      "INT FK→time_slots",    "所選面交時段"],
        ["status",           "VARCHAR(20)",          "pending（進行中）/ completed / cancelled"],
        ["created_at",       "DATETIME",             "下單時間"],
        ["buyer_last_read",  "DATETIME",             "買家最後讀訊息時間（未讀計算用）"],
        ["seller_last_read", "DATETIME",             "賣家最後讀訊息時間（未讀計算用）"],
    ]),
    ("messages（訂單聊天訊息）", [
        ["id",         "INT PK",        "訊息識別碼"],
        ["order_id",   "INT FK→orders", "所屬訂單"],
        ["sender_id",  "INT FK→users",  "發送者"],
        ["content",    "TEXT",          "訊息內容（最多 1000 字）"],
        ["created_at", "DATETIME",      "發送時間"],
    ]),
    ("conversations（詢問對話）", [
        ["id",               "INT PK",        "對話識別碼"],
        ["book_id",          "INT FK→books",  "詢問書籍"],
        ["buyer_id",         "INT FK→users",  "詢問者（潛在買家）"],
        ["created_at",       "DATETIME",      "建立時間"],
        ["buyer_last_read",  "DATETIME",      "買家最後讀訊息時間"],
        ["seller_last_read", "DATETIME",      "賣家最後讀訊息時間"],
    ]),
    ("conv_messages（詢問訊息）", [
        ["id",         "INT PK",               "訊息識別碼"],
        ["conv_id",    "INT FK→conversations", "所屬對話"],
        ["sender_id",  "INT FK→users",          "發送者"],
        ["content",    "TEXT",                  "訊息內容"],
        ["created_at", "DATETIME",              "發送時間"],
    ]),
]

for tname, trows in tables_info:
    heading(tname, 3, color=(89, 89, 89))
    add_table(
        ["欄位名稱", "型別 / 關聯", "說明"],
        trows,
        col_widths=[4, 4.5, 7]
    )

# ══════════════════════════════════════════════════════════════
# 4. 系統功能與流程
# ══════════════════════════════════════════════════════════════
heading("四、系統功能與業務流程", 1)

# 4.1
heading("4.1 使用者註冊與登入", 2)
body("流程說明：")
steps = [
    "使用者至 /register 頁面，填入學號、密碼、姓名、系所（必填），電話（選填）。",
    "後端驗證學號唯一性，以 bcrypt 對密碼進行雜湊後存入 users 資料表。",
    "註冊成功後自動登入，在 Session 中儲存 user_id。",
    "登入（/login）：核對學號與 bcrypt 雜湊，成功後寫入 Session。",
    "登出（/logout）：清除 Session 中的 user_id。",
]
for s in steps:
    body(f"{steps.index(s)+1}. {s}", indent=0.5)

# 4.2
heading("4.2 書籍上架（Sell）", 2)
body("流程說明：")
steps = [
    "賣家至 /sell 頁面，填寫書名、作者、ISBN、價格、新舊程度、適用系所、說明。",
    "上傳書籍照片（支援 PNG/JPG/GIF/WEBP），圖片以 Cloudinary SDK 上傳至雲端 CDN，並將回傳的 HTTPS URL 存入 book_photos 資料表。",
    "至少設定一個面交時段（日期、時間、地點），儲存於 time_slots 資料表。",
    "書籍建立後 status 預設為 available（上架中）。",
    "賣家可隨時至「我的上架」編輯書籍資訊，或刪除書籍（交易中的書籍不可直接刪除）。",
]
for s in steps:
    body(f"{steps.index(s)+1}. {s}", indent=0.5)

# 4.3
heading("4.3 書籍搜尋與瀏覽", 2)
body("首頁（/）提供以下功能：")
features = [
    "關鍵字搜尋：同時比對書名、作者、ISBN、描述欄位（SQL ILIKE 模糊比對）。",
    "篩選條件：依系所（department）、新舊程度（condition）篩選。",
    "價格範圍：輸入最低 / 最高價格區間。",
    "排序方式：最新上架（預設）、價格由低到高、價格由高到低。",
    "書籍詳情頁（/book/{id}）：顯示書籍照片輪播、賣家資訊、面交時段，以及同系所相似書籍推薦（最多 4 本）。",
]
for f in features:
    body(f"• {f}", indent=0.5)

# 4.4
heading("4.4 下單與交易流程", 2)
body("完整的訂單狀態流轉：")

add_table(
    ["訂單狀態", "意義", "觸發動作"],
    [
        ["available（書籍）", "書籍上架中，可接受詢問與下單", "賣家上架 / 交易取消後恢復"],
        ["locked（書籍）",    "書籍已被鎖定，等待面交",        "買家成功下單後"],
        ["pending（訂單）",   "訂單進行中",                    "買家下單（/book/{id}/order）"],
        ["completed（訂單）", "交易完成，書籍轉為 sold",        "賣家確認完成（/order/{id}/complete）"],
        ["cancelled（訂單）", "交易取消，書籍恢復 available",   "買家或賣家取消（/order/{id}/cancel）"],
        ["sold（書籍）",      "書籍已售出，下架",               "賣家確認完成訂單後"],
    ],
    col_widths=[4, 5, 6.5]
)

body("交易流程步驟：")
steps = [
    "買家在書籍詳情頁選擇面交時段，按下「下單」。",
    "系統建立 Order 記錄（status=pending），書籍 status 改為 locked。",
    "買賣雙方可透過訂單聊天室（/chat/{order_id}）溝通交易細節。",
    "買家可更改面交時段（/order/{id}/change-timeslot）。",
    "面交完成後，賣家點選「完成交易」，訂單 status=completed，書籍 status=sold。",
    "任一方取消，訂單 status=cancelled，書籍恢復 available。",
]
for s in steps:
    body(f"{steps.index(s)+1}. {s}", indent=0.5)

# 4.5
heading("4.5 即時聊天系統", 2)
body("系統提供兩種聊天情境，均採用 WebSocket 實現即時雙向通訊：")

add_table(
    ["情境", "路由", "WebSocket 端點", "觸發時機", "資料表"],
    [
        ["詢問對話（下單前）", "/conv/{conv_id}",  "/ws/conv/{conv_id}",  "買家在書籍頁點「聯絡賣家」", "conversations + conv_messages"],
        ["訂單聊天（下單後）", "/chat/{order_id}", "/ws/chat/{order_id}", "訂單建立後雙方進入聊天室",   "orders + messages"],
    ],
    col_widths=[4, 3, 4, 4.5, 4]
)

body("WebSocket 運作流程：")
steps = [
    "前端 JS 建立 WebSocket 連線至對應端點。",
    "後端驗證 Session 中的 user_id，確認有權限後加入對應的「房間」（Room）。",
    "用戶傳送訊息 → 後端存入資料庫 → 廣播至同一房間的所有連線者。",
    "斷線時（WebSocketDisconnect）自動從房間移除。",
    "每次開啟聊天頁面，後端記錄 buyer_last_read / seller_last_read，用於計算未讀訊息數。",
]
for s in steps:
    body(f"{steps.index(s)+1}. {s}", indent=0.5)

# 4.6
heading("4.6 個人資料管理", 2)
body("使用者可於 /profile/edit 更新以下資訊：")
for f in ["姓名（必填）", "系所", "電話（選填）", "LINE ID（選填，顯示於賣家資訊區塊供買家聯繫）"]:
    body(f"• {f}", indent=0.5)

# ══════════════════════════════════════════════════════════════
# 5. API / 路由總表
# ══════════════════════════════════════════════════════════════
heading("五、API 路由總表", 1)

add_table(
    ["方法", "路徑", "功能說明", "需登入"],
    [
        ["GET",       "/",                           "首頁：書籍列表、搜尋、篩選",     "否"],
        ["GET",       "/register",                   "註冊頁面",                       "否"],
        ["POST",      "/register",                   "執行註冊",                       "否"],
        ["GET",       "/login",                      "登入頁面",                       "否"],
        ["POST",      "/login",                      "執行登入",                       "否"],
        ["GET",       "/logout",                     "執行登出",                       "是"],
        ["GET",       "/sell",                       "上架書籍頁面",                   "是"],
        ["POST",      "/sell",                       "執行上架（含圖片上傳）",          "是"],
        ["GET",       "/book/{book_id}",             "書籍詳情頁",                     "否"],
        ["POST",      "/book/{book_id}/order",       "買家下單",                       "是"],
        ["POST",      "/book/{book_id}/edit",        "編輯書籍資訊",                   "是（賣家）"],
        ["POST",      "/book/{book_id}/delete",      "刪除書籍",                       "是（賣家）"],
        ["GET",       "/book/{book_id}/chat",        "建立／進入詢問對話",             "是"],
        ["POST",      "/order/{order_id}/complete",  "賣家確認完成交易",               "是（賣家）"],
        ["POST",      "/order/{order_id}/cancel",    "取消訂單",                       "是（買賣雙方）"],
        ["POST",      "/order/{order_id}/change-timeslot", "更改面交時段",             "是（買家）"],
        ["GET",       "/chat/{order_id}",            "訂單聊天室頁面",                 "是"],
        ["WebSocket", "/ws/chat/{order_id}",         "訂單即時聊天 WS 端點",           "是"],
        ["GET",       "/conv/{conv_id}",             "詢問對話頁面",                   "是"],
        ["WebSocket", "/ws/conv/{conv_id}",          "詢問即時聊天 WS 端點",           "是"],
        ["GET",       "/my-listings",                "我的上架列表",                   "是"],
        ["GET",       "/my-orders",                  "我的訂單列表",                   "是"],
        ["GET",       "/my-chats",                   "我的訊息（所有對話）",            "是"],
        ["GET",       "/profile/edit",               "個人資料編輯頁",                 "是"],
        ["POST",      "/profile/edit",               "儲存個人資料",                   "是"],
        ["GET",       "/guide",                      "使用說明頁",                     "否"],
        ["GET",       "/debug/cloudinary",           "Cloudinary 連線除錯（開發用）",  "否"],
    ],
    col_widths=[2, 5.5, 6, 2]
)

# ══════════════════════════════════════════════════════════════
# 6. 前後端資料流示意
# ══════════════════════════════════════════════════════════════
heading("六、前後端互動架構說明", 1)
body("本系統採用「傳統 SSR + WebSocket 即時通訊」的混合架構：")

add_table(
    ["層次", "技術", "職責"],
    [
        ["瀏覽器（Client）", "HTML + Bootstrap + JS",   "呈現頁面、表單提交、建立 WebSocket 連線"],
        ["ASGI 伺服器",      "Uvicorn",                 "接收 HTTP / WebSocket 請求，交給 FastAPI 處理"],
        ["應用層",           "FastAPI + Jinja2",         "路由分派、業務邏輯、模板渲染、WS 管理"],
        ["ORM 層",           "SQLAlchemy",              "將 Python 物件轉換為 SQL 操作"],
        ["資料層",           "MySQL（PyMySQL）",         "持久化儲存所有資料"],
        ["外部服務",         "Cloudinary",              "圖片上傳與 CDN 分發"],
    ],
    col_widths=[3.5, 4, 8]
)

body("")
body("一般頁面請求流程：")
body("使用者操作 → 瀏覽器發送 HTTP 請求 → Uvicorn → FastAPI 路由函式 → SQLAlchemy 查詢 MySQL → FastAPI 呼叫 Jinja2 渲染 HTML → 回傳給瀏覽器顯示。", indent=0.5)

body("")
body("即時聊天流程：")
body("使用者開啟聊天頁面 → 瀏覽器 JS 建立 WebSocket 連線 → FastAPI WebSocket 端點驗證身份 → 加入對應聊天房間 → 雙方傳訊訊息即時廣播 → 訊息同步寫入 MySQL。", indent=0.5)

body("")
body("圖片上傳流程：")
body("使用者選擇圖片 → 瀏覽器 multipart/form-data 提交 → FastAPI 讀取二進位內容 → 呼叫 Cloudinary SDK 上傳 → 取得 HTTPS URL → 存入 book_photos 資料表。", indent=0.5)

# ══════════════════════════════════════════════════════════════
# 7. 安全機制
# ══════════════════════════════════════════════════════════════
heading("七、安全機制", 1)

add_table(
    ["面向", "實作方式"],
    [
        ["密碼安全",     "bcrypt 雜湊（含 salt），不儲存明文密碼"],
        ["Session 安全", "Starlette SessionMiddleware + SECRET_KEY 簽名驗證，防止竄改"],
        ["權限控管",     "每個需要登入的路由均檢查 session user_id；書籍編輯 / 刪除額外驗證 seller_id"],
        ["圖片類型限制", "僅允許 PNG / JPG / JPEG / GIF / WEBP，非法格式直接拒絕"],
        ["訊息長度限制", "WebSocket 單筆訊息最長 1000 字，超過自動忽略"],
        ["SQL 注入防護", "SQLAlchemy ORM 參數化查詢，無裸 SQL 字串拼接"],
        ["環境變數管理", ".env 檔案儲存機敏資訊（DB 密碼、Cloudinary 金鑰），.gitignore 排除"],
    ],
    col_widths=[4, 11.5]
)

# ══════════════════════════════════════════════════════════════
# 存檔
# ══════════════════════════════════════════════════════════════
out_path = r"D:\bookweb\暨大二手書平台_系統技術說明.docx"
doc.save(out_path)
print(f"已儲存：{out_path}")
