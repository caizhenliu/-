from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import copy

# ── 色彩設定 ──────────────────────────────────────────────
GREEN_DARK  = RGBColor(0x16, 0x63, 0x34)
GREEN_MID   = RGBColor(0x22, 0x8B, 0x57)
GREEN_LIGHT = RGBColor(0xD1, 0xFA, 0xE5)
WHITE       = RGBColor(0xFF, 0xFF, 0xFF)
GRAY        = RGBColor(0x4B, 0x55, 0x63)
DARK        = RGBColor(0x1F, 0x29, 0x37)
YELLOW      = RGBColor(0xF5, 0x9E, 0x0B)
BLUE        = RGBColor(0x02, 0x84, 0xC7)

W = Inches(13.33)
H = Inches(7.5)

prs = Presentation()
prs.slide_width  = W
prs.slide_height = H

BLANK = prs.slide_layouts[6]  # completely blank


def add_rect(slide, x, y, w, h, fill=None, line=None, line_w=None):
    shape = slide.shapes.add_shape(1, x, y, w, h)
    shape.line.fill.background()
    if fill:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill
    else:
        shape.fill.background()
    if line:
        shape.line.color.rgb = line
        if line_w:
            shape.line.width = line_w
    else:
        shape.line.fill.background()
    return shape


def add_text(slide, text, x, y, w, h,
             size=20, bold=False, color=WHITE,
             align=PP_ALIGN.LEFT, wrap=True):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tb.word_wrap = wrap
    tf = tb.text_frame
    tf.word_wrap = wrap
    p  = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    return tb


def slide_cover(prs):
    sl = prs.slides.add_slide(BLANK)
    # 背景
    add_rect(sl, 0, 0, W, H, GREEN_DARK)
    # 裝飾圓
    add_rect(sl, Inches(9.5), Inches(-1.5), Inches(5), Inches(5), GREEN_MID)
    add_rect(sl, Inches(-1),  Inches(5),    Inches(4), Inches(4), GREEN_MID)
    # 主標題
    add_text(sl, "暨大二手教科書平台", Inches(1), Inches(1.8), Inches(9), Inches(1.5),
             size=44, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
    # 副標題
    add_text(sl, "從零到上線的完整開發流程",
             Inches(1), Inches(3.2), Inches(9), Inches(0.8),
             size=24, color=RGBColor(0xA7, 0xF3, 0xD0), align=PP_ALIGN.LEFT)
    # 標籤列
    for i, tag in enumerate(["FastAPI", "MySQL", "Railway", "Cloudinary", "Bootstrap 5"]):
        add_rect(sl, Inches(1 + i * 2.2), Inches(4.5), Inches(1.9), Inches(0.45), GREEN_MID)
        add_text(sl, tag, Inches(1.05 + i * 2.2), Inches(4.52), Inches(1.8), Inches(0.4),
                 size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    # 底部
    add_rect(sl, 0, Inches(6.9), W, Inches(0.6), RGBColor(0x0F, 0x4A, 0x2A))
    add_text(sl, "暨南國際大學  ·  2026", 0, Inches(6.95), W, Inches(0.5),
             size=12, color=RGBColor(0xA7, 0xF3, 0xD0), align=PP_ALIGN.CENTER)


def slide_agenda(prs):
    sl = prs.slides.add_slide(BLANK)
    add_rect(sl, 0, 0, W, H, RGBColor(0xF9, 0xFA, 0xFB))
    add_rect(sl, 0, 0, Inches(0.35), H, GREEN_DARK)
    add_text(sl, "目錄", Inches(0.6), Inches(0.3), Inches(8), Inches(0.7),
             size=32, bold=True, color=GREEN_DARK)

    items = [
        ("01", "專案背景與需求"),
        ("02", "技術架構選型"),
        ("03", "資料庫設計"),
        ("04", "後端功能實作"),
        ("05", "前端 UI 設計"),
        ("06", "部署上線流程"),
        ("07", "成果與心得"),
    ]
    cols = [items[:4], items[4:]]
    for ci, col in enumerate(cols):
        for ri, (num, title) in enumerate(col):
            bx = Inches(0.8 + ci * 6.2)
            by = Inches(1.4 + ri * 1.35)
            add_rect(sl, bx, by, Inches(5.8), Inches(1.1),
                     fill=WHITE, line=GREEN_LIGHT, line_w=Pt(1.5))
            add_rect(sl, bx, by, Inches(0.7), Inches(1.1), GREEN_DARK)
            add_text(sl, num, bx, by + Inches(0.25), Inches(0.7), Inches(0.6),
                     size=18, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
            add_text(sl, title, bx + Inches(0.8), by + Inches(0.28),
                     Inches(4.8), Inches(0.55),
                     size=16, bold=True, color=DARK, align=PP_ALIGN.LEFT)


def section_divider(prs, num, title, subtitle=""):
    sl = prs.slides.add_slide(BLANK)
    add_rect(sl, 0, 0, W, H, GREEN_DARK)
    add_rect(sl, 0, 0, Inches(6), H, RGBColor(0x0F, 0x4A, 0x2A))
    add_text(sl, num, Inches(6.5), Inches(2.8), Inches(5), Inches(1.5),
             size=80, bold=True, color=RGBColor(0x22, 0x8B, 0x57), align=PP_ALIGN.LEFT)
    add_text(sl, title, Inches(0.6), Inches(2.8), Inches(5.2), Inches(1),
             size=32, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
    if subtitle:
        add_text(sl, subtitle, Inches(0.6), Inches(3.8), Inches(5.2), Inches(0.8),
                 size=16, color=RGBColor(0xA7, 0xF3, 0xD0), align=PP_ALIGN.LEFT)


def content_slide(prs, title, bullets, note=""):
    sl = prs.slides.add_slide(BLANK)
    add_rect(sl, 0, 0, W, H, RGBColor(0xF9, 0xFA, 0xFB))
    add_rect(sl, 0, 0, Inches(0.35), H, GREEN_DARK)
    add_rect(sl, 0, 0, W, Inches(1.1), WHITE)
    add_text(sl, title, Inches(0.6), Inches(0.2), Inches(11), Inches(0.75),
             size=26, bold=True, color=GREEN_DARK)
    add_rect(sl, Inches(0.6), Inches(1.0), Inches(2.5), Pt(3), GREEN_MID)

    for i, (icon, text) in enumerate(bullets):
        by = Inches(1.4 + i * 0.9)
        add_rect(sl, Inches(0.6), by, Inches(0.55), Inches(0.55), GREEN_DARK)
        add_text(sl, icon, Inches(0.6), by + Inches(0.04), Inches(0.55), Inches(0.5),
                 size=14, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        add_text(sl, text, Inches(1.3), by + Inches(0.08), Inches(11), Inches(0.65),
                 size=15, color=DARK, align=PP_ALIGN.LEFT)
    if note:
        add_rect(sl, Inches(0.6), Inches(6.7), Inches(11.8), Inches(0.5),
                 GREEN_LIGHT)
        add_text(sl, "💡 " + note, Inches(0.7), Inches(6.72), Inches(11.6), Inches(0.45),
                 size=12, color=GREEN_DARK, align=PP_ALIGN.LEFT)
    return sl


def two_col_slide(prs, title, left_title, left_items, right_title, right_items):
    sl = prs.slides.add_slide(BLANK)
    add_rect(sl, 0, 0, W, H, RGBColor(0xF9, 0xFA, 0xFB))
    add_rect(sl, 0, 0, Inches(0.35), H, GREEN_DARK)
    add_rect(sl, 0, 0, W, Inches(1.1), WHITE)
    add_text(sl, title, Inches(0.6), Inches(0.2), Inches(11), Inches(0.75),
             size=26, bold=True, color=GREEN_DARK)
    add_rect(sl, Inches(0.6), Inches(1.0), Inches(2.5), Pt(3), GREEN_MID)

    for ci, (col_title, items) in enumerate([(left_title, left_items), (right_title, right_items)]):
        cx = Inches(0.6 + ci * 6.4)
        add_rect(sl, cx, Inches(1.3), Inches(6.0), Inches(0.5), GREEN_DARK)
        add_text(sl, col_title, cx + Inches(0.1), Inches(1.33), Inches(5.8), Inches(0.45),
                 size=15, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
        for i, item in enumerate(items):
            add_rect(sl, cx + Inches(0.1), Inches(2.0 + i * 0.75), Inches(0.25), Inches(0.25),
                     GREEN_MID)
            add_text(sl, item, cx + Inches(0.45), Inches(1.98 + i * 0.75),
                     Inches(5.4), Inches(0.6), size=13, color=DARK)
    return sl


# ── 投影片內容 ─────────────────────────────────────────────

slide_cover(prs)
slide_agenda(prs)

# ── 01 專案背景 ──
section_divider(prs, "01", "專案背景與需求", "為暨大學生打造的二手教科書交換平台")

content_slide(prs, "專案背景與目標",
    [
        ("📌", "暨南國際大學學生每學期需要購買大量教科書，費用負擔沈重"),
        ("💡", "建立平台讓同學可以輕鬆買賣二手教科書，降低學習成本"),
        ("👥", "目標用戶：暨大在學學生（以學號為帳號基礎）"),
        ("🎯", "核心訴求：操作簡單、安全面交、即時狀態追蹤"),
        ("📱", "設計原則：電腦優先（Desktop-first），流暢響應式佈局"),
    ],
    note="平台名稱：暨大二手教科書平台  |  開發時間：2026 年 5 月"
)

content_slide(prs, "功能需求清單",
    [
        ("🔐", "帳號系統：學號註冊 / 登入 / 登出，Session 持久化"),
        ("📚", "書籍上架：書名、作者、ISBN、書況、系所、價格、照片、面交時段"),
        ("🔍", "搜尋篩選：關鍵字搜尋 + 系所手風琴側邊欄 + 書況篩選"),
        ("🛒", "下單流程：選擇時段下單 → 書籍鎖定 → 賣家確認完成 / 取消"),
        ("📋", "我的頁面：我的上架管理、我的訂單追蹤"),
        ("📖", "使用說明：完整操作手冊（guide 頁面）"),
    ]
)

# ── 02 技術架構 ──
section_divider(prs, "02", "技術架構選型", "Python FastAPI + MySQL + 雲端服務")

two_col_slide(prs, "技術架構總覽",
    "後端技術",
    [
        "FastAPI 0.110 — 高效能 Python Web Framework",
        "SQLAlchemy 2.0.50 — ORM 資料庫操作",
        "PyMySQL + cryptography — MySQL 驅動",
        "bcrypt 5.0 — 密碼加密（直接呼叫，不透過 passlib）",
        "Starlette SessionMiddleware — Cookie Session",
        "python-dotenv — 環境變數管理",
        "Uvicorn — ASGI 伺服器",
    ],
    "前端技術",
    [
        "Jinja2 3.1 — 伺服器端模板渲染",
        "Bootstrap 5.3.2 — UI 元件框架",
        "Bootstrap Icons 1.11.3 — 圖示庫",
        "CSS Custom Properties — 主題色彩變數",
        "clamp() — 流體字體縮放",
        "Bootstrap Collapse — 手風琴展開",
    ]
)

two_col_slide(prs, "雲端服務架構",
    "部署平台",
    [
        "Railway — 應用程式主機（Python 3.13）",
        "Railway MySQL Plugin — 雲端資料庫",
        "GitHub — 程式碼版本控制與 CI/CD 觸發",
        "GitHub CLI (gh) — 自動化 Repo 建立與推送",
        "Uvicorn + $PORT — Railway 動態 Port 綁定",
    ],
    "媒體存儲",
    [
        "Cloudinary — 書籍照片雲端存儲",
        "cloudinary.uploader.upload() — 圖片上傳",
        "Cloudinary secure_url — 取代本地 /uploads 路徑",
        "自動刪除 — 書籍刪除時同步移除 Cloudinary 圖片",
        "25 GB 免費額度 — 足夠學生專案使用",
    ]
)

# ── 03 資料庫 ──
section_divider(prs, "03", "資料庫設計", "5 張資料表涵蓋完整交易流程")

content_slide(prs, "資料庫 ER 設計（5 張資料表）",
    [
        ("👤", "users — 學號、密碼雜湊、姓名、系所、電話、建立時間"),
        ("📗", "books — 書名、作者、ISBN、價格、書況、系所、狀態（available / locked / sold）"),
        ("🖼", "book_photos — 書籍圖片（一本書多張照片，存 Cloudinary URL）"),
        ("🕐", "time_slots — 賣家提供的面交日期 / 時間 / 地點"),
        ("🛒", "orders — 買家、書籍、時段、訂單狀態（pending / completed / cancelled）"),
    ],
    note="SQLAlchemy ORM 自動建立資料表（metadata.create_all），cascade='all, delete-orphan' 處理關聯刪除"
)

content_slide(prs, "關鍵設計決策",
    [
        ("🔒", "書籍狀態機：available → locked（下單）→ sold（完成）/ available（取消）"),
        ("📸", "BookPhoto 一對多：一本書可上傳多張照片，first_photo 屬性取第一張"),
        ("✅", "active_order 屬性：快速取得書籍目前的 pending 訂單"),
        ("🏫", "DEPARTMENT_GROUPS：按學院分組的系所結構，驅動側邊欄手風琴"),
        ("🔑", "bcrypt 直接呼叫：跳過 passlib（Python 3.13 不相容），自訂 hash/verify"),
    ],
    note="遇到的坑：SQLAlchemy 2.0.27 不相容 Python 3.13，升級至 2.0.50 解決"
)

# ── 04 後端 ──
section_divider(prs, "04", "後端功能實作", "FastAPI 路由設計與核心邏輯")

content_slide(prs, "API 路由設計",
    [
        ("🏠", "GET /  — 首頁，支援 q / department / condition 三參數複合篩選"),
        ("🔐", "POST /register  /login  GET /logout — 帳號認證流程"),
        ("📚", "GET /sell  POST /sell — 書籍上架（含多圖上傳、時段批次新增）"),
        ("📖", "GET /book/{id} — 書籍詳情，含輪播照片與下單表單"),
        ("🛒", "POST /book/{id}/order — 下單（鎖定書籍、防止自購）"),
        ("✅", "POST /order/{id}/complete  /cancel — 賣家確認 / 雙方取消"),
        ("👤", "GET /my-listings  /my-orders — 個人管理頁"),
    ],
    note="所有路由使用統一的 render() 輔助函式注入 user、flash、departments 等共用資料"
)

content_slide(prs, "核心技術解決方案",
    [
        ("⚡", "自訂 _url_for()：解決 FastAPI url_path_for() 與 Flask url_for() 的 filename/path 差異"),
        ("💬", "Session Flash：用 request.session['_flashes'] 實作跨頁訊息，render() 自動彈出"),
        ("☁️", "Cloudinary 上傳：save_upload() 直接串流上傳，回傳 secure_url 存入資料庫"),
        ("🗄", "Railway 多格式 DB URL：自動判斷 mysql:// / mysql2:// 並轉換為 mysql+pymysql://"),
        ("🔧", "個別變數回退：若 DATABASE_URL 無效，從 MYSQLHOST / MYSQLPORT 等組合連線字串"),
    ]
)

# ── 05 前端 UI ──
section_divider(prs, "05", "前端 UI 設計", "Desktop-first 響應式介面")

content_slide(prs, "UI 設計原則與元件",
    [
        ("🎨", "主色系：暨大綠（#166334）搭配白底，建立學術感品牌識別"),
        ("📐", "流體字體：clamp(12px, 0.85vw + 6px, 14px) 依視窗寬度自動縮放"),
        ("🏗", "首頁佈局：Hero 搜尋欄 + 左側篩選 Sidebar + 右側書籍 Grid"),
        ("🏛", "系所手風琴：Bootstrap Collapse 按學院分組展開，active 狀態高亮"),
        ("📱", "響應式斷點：1600 / 1280 / 1024 / 768 / <768px 五個層次"),
        ("🎴", "書籍卡片：Grid auto-fill minmax(175px)，Hover 上移動畫"),
    ],
    note="共 8 個 Jinja2 模板：base / index / book_detail / sell / register / login / my_listings / my_orders / guide"
)

# ── 06 部署 ──
section_divider(prs, "06", "部署上線流程", "GitHub + Railway 全自動 CI/CD")

content_slide(prs, "部署架構與流程",
    [
        ("1️⃣", "建立 .gitignore：排除 .env / uploads / __pycache__ / instance 等敏感資料"),
        ("2️⃣", "安裝 GitHub CLI（gh）：winget install GitHub.cli，用 gh auth login 授權"),
        ("3️⃣", "推上 GitHub：git init → git add → git commit → gh repo create --public --push"),
        ("4️⃣", "Railway 建專案：連結 GitHub repo，新增 MySQL Plugin，設定環境變數"),
        ("5️⃣", "環境變數設定：DATABASE_URL=${{MySQL.MYSQL_URL}} / Cloudinary 三個金鑰"),
        ("6️⃣", "自動 CI/CD：每次 git push 觸發 Railway 自動重新部署"),
    ],
    note="正式網址：https://bookweb-production.up.railway.app"
)

content_slide(prs, "部署過程遇到的問題與解法",
    [
        ("❌→✅", "MySQL URL 格式：Railway 給 mysql://，SQLAlchemy 需要 mysql+pymysql://，加轉換邏輯"),
        ("❌→✅", "caching_sha2_password 驗證失敗：缺少 cryptography 套件，加入 requirements.txt"),
        ("❌→✅", "DATABASE_URL 引用錯誤：MySQL plugin 的變數是 MYSQL_URL，非 DATABASE_URL"),
        ("❌→✅", "圖片存儲：Railway 為 Ephemeral 磁碟，改用 Cloudinary 雲端存儲"),
        ("❌→✅", "passlib 不相容：Python 3.13 + bcrypt 5.0 棄用 passlib，直接呼叫 bcrypt"),
    ],
    note="每次修正後 git push → Railway 自動觸發部署，可即時在 Deploy Logs 觀察錯誤訊息"
)

# ── 07 成果 ──
section_divider(prs, "07", "成果與心得", "完整功能的全端 Web 應用")

content_slide(prs, "專案成果總覽",
    [
        ("🌐", "正式上線網址：https://bookweb-production.up.railway.app"),
        ("⚙️", "技術組合：FastAPI + SQLAlchemy + PyMySQL + Jinja2 + Bootstrap 5"),
        ("☁️", "雲端部署：Railway（應用程式 + MySQL）+ Cloudinary（圖片存儲）"),
        ("📁", "程式碼：https://github.com/April123151/ncnu-bookweb"),
        ("📄", "完整功能：帳號系統、書籍上架、搜尋篩選、下單交易、使用說明"),
        ("🔄", "CI/CD：git push 自動觸發 Railway 重新部署，零停機更新"),
    ],
    note="從需求到上線完整走一遍全端開發 + 雲端部署流程"
)

content_slide(prs, "學習心得與技術挑戰",
    [
        ("💪", "FastAPI 與 Flask 差異：url_for 參數名稱、Session 機制、依賴注入模式"),
        ("🐛", "Python 3.13 相容性：SQLAlchemy 版本、passlib/bcrypt 問題需要實際踩坑才會遇到"),
        ("🔗", "資料庫連線細節：ORM 背後的 URL 格式、連線池、認證方式差異"),
        ("☁️", "雲端 vs 本地差異：Ephemeral 磁碟、環境變數管理、Port 綁定等生產環境眉角"),
        ("🚀", "CI/CD 價值：git push 自動部署大幅提升開發效率，錯誤也能在 logs 快速定位"),
    ]
)

# ── 封底 ──
sl = prs.slides.add_slide(BLANK)
add_rect(sl, 0, 0, W, H, GREEN_DARK)
add_rect(sl, 0, 0, Inches(6), H, RGBColor(0x0F, 0x4A, 0x2A))
add_text(sl, "Thank You", Inches(0.8), Inches(2.5), Inches(5), Inches(1.5),
         size=52, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
add_text(sl, "暨大二手教科書平台", Inches(0.8), Inches(4.0), Inches(5), Inches(0.7),
         size=20, color=RGBColor(0xA7, 0xF3, 0xD0), align=PP_ALIGN.LEFT)
add_text(sl, "🌐  bookweb-production.up.railway.app",
         Inches(7), Inches(3.0), Inches(5.8), Inches(0.6),
         size=14, color=RGBColor(0xA7, 0xF3, 0xD0), align=PP_ALIGN.LEFT)
add_text(sl, "📁  github.com/April123151/ncnu-bookweb",
         Inches(7), Inches(3.7), Inches(5.8), Inches(0.6),
         size=14, color=RGBColor(0xA7, 0xF3, 0xD0), align=PP_ALIGN.LEFT)
add_text(sl, "📧  s112213072@mail1.ncnu.edu.tw",
         Inches(7), Inches(4.4), Inches(5.8), Inches(0.6),
         size=14, color=RGBColor(0xA7, 0xF3, 0xD0), align=PP_ALIGN.LEFT)

out = r"D:\bookweb\暨大二手書平台_開發流程.pptx"
prs.save(out)
print(f"✅ 已儲存：{out}")
