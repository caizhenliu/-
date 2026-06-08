from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy

doc = Document()

# ── 頁面設定 ──────────────────────────────────────────────
section = doc.sections[0]
section.page_width  = Cm(21)
section.page_height = Cm(29.7)
section.left_margin   = Cm(2.5)
section.right_margin  = Cm(2.5)
section.top_margin    = Cm(2.5)
section.bottom_margin = Cm(2.5)

# ── 色彩常數 ──────────────────────────────────────────────
COLOR_TITLE   = RGBColor(0x57, 0x41, 0x44)   # 暨大深紅棕
COLOR_H1      = RGBColor(0x70, 0x58, 0x5B)
COLOR_H2      = RGBColor(0x2E, 0x74, 0xB5)   # 藍色
COLOR_WHITE   = RGBColor(0xFF, 0xFF, 0xFF)
COLOR_GRAY_BG = RGBColor(0xF2, 0xF2, 0xF2)

# ── 輔助函式 ──────────────────────────────────────────────
def set_cell_bg(cell, hex_color):
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd  = OxmlElement('w:shd')
    shd.set(qn('w:val'),   'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'),  hex_color)
    tcPr.append(shd)

def add_heading(doc, text, level=1):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14 if level == 1 else 8)
    p.paragraph_format.space_after  = Pt(4)
    run = p.add_run(text)
    run.bold = True
    if level == 1:
        run.font.size  = Pt(16)
        run.font.color.rgb = COLOR_H1
    else:
        run.font.size  = Pt(13)
        run.font.color.rgb = COLOR_H2
    return p

def add_body(doc, text, bullet=False):
    if bullet:
        p = doc.add_paragraph(style='List Bullet')
    else:
        p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(3)
    run = p.add_run(text)
    run.font.size = Pt(11)
    return p

def add_code(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent  = Cm(1)
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after  = Pt(2)
    run = p.add_run(text)
    run.font.name = 'Courier New'
    run.font.size = Pt(9.5)
    run.font.color.rgb = RGBColor(0x1F, 0x49, 0x7D)
    return p

def add_table(doc, headers, rows, header_color='574144'):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = 'Table Grid'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    # 表頭
    hdr_row = table.rows[0]
    for i, h in enumerate(headers):
        cell = hdr_row.cells[i]
        cell.text = h
        set_cell_bg(cell, header_color)
        run = cell.paragraphs[0].runs[0]
        run.bold            = True
        run.font.color.rgb  = COLOR_WHITE
        run.font.size       = Pt(11)
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

    # 資料列
    for ri, row in enumerate(rows):
        bg = 'F2F2F2' if ri % 2 == 0 else 'FFFFFF'
        for ci, val in enumerate(row):
            cell = table.rows[ri + 1].cells[ci]
            cell.text = val
            set_cell_bg(cell, bg)
            cell.paragraphs[0].runs[0].font.size = Pt(10.5)

    doc.add_paragraph()
    return table

# ═══════════════════════════════════════════════════════════
# 封面
# ═══════════════════════════════════════════════════════════
doc.add_paragraph()
doc.add_paragraph()

title_p = doc.add_paragraph()
title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
title_run = title_p.add_run('暨大二手書平台')
title_run.bold           = True
title_run.font.size      = Pt(28)
title_run.font.color.rgb = COLOR_TITLE

subtitle_p = doc.add_paragraph()
subtitle_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
sub_run = subtitle_p.add_run('功能說明報告')
sub_run.font.size      = Pt(18)
sub_run.font.color.rgb = COLOR_H1

doc.add_paragraph()
doc.add_paragraph()

info_p = doc.add_paragraph()
info_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
info_p.add_run('國立暨南國際大學\n二手書籍交易平台系統設計說明').font.size = Pt(12)

doc.add_page_break()

# ═══════════════════════════════════════════════════════════
# 1. 專案概覽
# ═══════════════════════════════════════════════════════════
add_heading(doc, '一、專案概覽', 1)
add_body(doc, '暨大二手書平台是專為國立暨南國際大學學生設計的二手書籍買賣網站，提供書籍上架、搜尋篩選、訂單管理與即時聊天等完整交易流程。')

doc.add_paragraph()
add_heading(doc, '技術棧', 2)
add_table(doc,
    ['層級', '技術', '說明'],
    [
        ['後端框架', 'FastAPI (Python)', '高效能非同步 API 框架'],
        ['資料庫 ORM', 'SQLAlchemy + MySQL', '物件關聯映射，Railway 雲端 MySQL'],
        ['前端模板', 'Jinja2 + Bootstrap 5', '伺服器端渲染，響應式 UI'],
        ['媒體存儲', 'Cloudinary CDN', '書籍照片雲端存儲與分發'],
        ['部署平台', 'Railway', '自動 CI/CD，GitHub Push 即部署'],
        ['即時通訊', 'WebSocket', '買賣雙方即時聊天'],
    ]
)

# ═══════════════════════════════════════════════════════════
# 2. 檔案架構
# ═══════════════════════════════════════════════════════════
add_heading(doc, '二、檔案架構', 1)
add_table(doc,
    ['檔案 / 資料夾', '說明'],
    [
        ['main.py', '所有 API 路由與業務邏輯（1,061 行）'],
        ['models.py', '資料庫模型定義（8 張資料表，191 行）'],
        ['database.py', '資料庫連線管理，支援多種環境變數格式'],
        ['make_ppt.py', '自動生成開發報告 PowerPoint 的腳本'],
        ['requirements.txt', 'Python 套件依賴清單'],
        ['render.yaml', 'Railway 部署設定檔'],
        ['templates/', '13 個 Jinja2 HTML 頁面模板'],
        ['static/css/style.css', '主要樣式表（300+ 行，響應式設計）'],
        ['static/js/main.js', '通用 JavaScript（Flash 訊息自動隱藏）'],
        ['static/js/weekpicker.js', '週期時段選擇器組件'],
        ['uploads/', '本地圖片暫存（已遷移至 Cloudinary）'],
        ['instance/bookweb.db', 'SQLite 資料庫（本地開發用）'],
    ],
    header_color='2E74B5'
)

# ═══════════════════════════════════════════════════════════
# 3. 帳號系統
# ═══════════════════════════════════════════════════════════
add_heading(doc, '三、帳號系統', 1)
add_body(doc, '相關檔案：main.py、register.html、login.html、profile_edit.html', bullet=False)
doc.add_paragraph()

add_heading(doc, '功能說明', 2)
add_body(doc, '使用學號作為帳號識別，密碼以 bcrypt 雜湊加密儲存，絕不存放明文密碼。', bullet=True)
add_body(doc, '登入後以 Starlette Session 維持登入狀態，跨頁面共享使用者身份。', bullet=True)
add_body(doc, '個人資料可編輯：姓名、系所、電話、LINE ID。', bullet=True)
add_body(doc, '任何需要登入的操作均會驗證 request.session["user_id"]，未登入自動導回登入頁。', bullet=True)

add_heading(doc, '流程', 2)
add_code(doc, '1. 使用者填寫學號 + 密碼 → 送出表單')
add_code(doc, '2. 後端 bcrypt.checkpw() 驗證密碼')
add_code(doc, '3. 驗證成功 → 設定 session["user_id"] → 跳轉首頁')
add_code(doc, '4. 登出 → 清除 session → 跳轉登入頁')

# ═══════════════════════════════════════════════════════════
# 4. 書籍上架
# ═══════════════════════════════════════════════════════════
add_heading(doc, '四、書籍上架功能', 1)
add_body(doc, '相關檔案：sell.html、main.py (POST /sell)')
doc.add_paragraph()

add_heading(doc, '三步驟流程', 2)
add_table(doc,
    ['步驟', '操作', '說明'],
    [
        ['Step 1', '上傳書籍照片', '支援多張照片同時上傳，自動傳送至 Cloudinary CDN'],
        ['Step 2', '填寫書籍資訊', '書名、ISBN、作者、售價、書況（5 等級）、系所、備註'],
        ['Step 3', '設定面交時段', '選擇預設時段或自訂日期、時間、地點'],
    ]
)

add_heading(doc, '書況等級', 2)
add_table(doc,
    ['等級', '說明'],
    [
        ['全新',   '未使用，保持出廠狀態'],
        ['近全新', '幾乎未使用，幾乎看不出使用痕跡'],
        ['良好',   '有輕微使用痕跡，整體狀況良好'],
        ['普通',   '有明顯使用痕跡但不影響閱讀'],
        ['堪用',   '有明顯損耗，仍可正常使用'],
    ],
    header_color='2E74B5'
)

add_heading(doc, '後端處理流程', 2)
add_code(doc, '1. 驗證使用者已登入')
add_code(doc, '2. 驗證至少有一個完整面交時段')
add_code(doc, '3. 建立 Book 物件，狀態初始化為 "available"')
add_code(doc, '4. 批次上傳照片到 Cloudinary，取得 HTTPS URL')
add_code(doc, '5. 將 URL 存入 BookPhoto 資料表')
add_code(doc, '6. 建立 TimeSlot 記錄（日期、時間、地點）')
add_code(doc, '7. 一次 commit 儲存所有資料')

# ═══════════════════════════════════════════════════════════
# 5. 搜尋與篩選
# ═══════════════════════════════════════════════════════════
add_heading(doc, '五、搜尋與篩選功能', 1)
add_body(doc, '相關檔案：index.html、main.py (GET /)')
doc.add_paragraph()

add_heading(doc, '篩選條件', 2)
add_table(doc,
    ['篩選條件', '說明'],
    [
        ['關鍵字搜尋', '對書名、作者、ISBN、描述進行模糊搜尋（ILIKE）'],
        ['系所篩選',   '左側手風琴選單，依學院分組展開'],
        ['書況篩選',   '勾選 5 個書況等級中的一個或多個'],
        ['價格區間',   '自訂最低價格與最高價格'],
        ['排序方式',   '最新上架 / 價格由低到高 / 價格由高到低'],
    ],
    header_color='2E74B5'
)

add_heading(doc, '查詢邏輯（main.py）', 2)
add_code(doc, 'Base: Book.status == "available"（只顯示可購買的書）')
add_code(doc, 'IF q:          title/author/isbn/description ILIKE "%q%"')
add_code(doc, 'IF department: Book.department == department')
add_code(doc, 'IF condition:  Book.condition == condition')
add_code(doc, 'IF price_min:  Book.price >= price_min')
add_code(doc, 'IF price_max:  Book.price <= price_max')
add_code(doc, 'ORDER BY:      created_at DESC / price ASC / price DESC')

add_heading(doc, '前端首頁設計', 2)
add_body(doc, 'Hero 搜尋區：大型搜尋框，可嵌入篩選參數一次送出。', bullet=True)
add_body(doc, '左側 Sidebar：手風琴展開的系所清單 + 書況勾選 + 價格輸入。', bullet=True)
add_body(doc, '右側網格：書籍卡片，Hover 時有上移動畫效果。', bullet=True)
add_body(doc, '響應式設計：書籍卡片使用 CSS Grid auto-fill，自動依螢幕寬度排列。', bullet=True)

# ═══════════════════════════════════════════════════════════
# 6. 書籍詳情頁
# ═══════════════════════════════════════════════════════════
add_heading(doc, '六、書籍詳情頁', 1)
add_body(doc, '相關檔案：book_detail.html')
doc.add_paragraph()

add_heading(doc, '頁面組成', 2)
add_body(doc, '左側照片輪播區：最多 4 張縮圖，點擊縮圖切換主圖。', bullet=True)
add_body(doc, '右側詳情卡：書名、售價、書況、系所、ISBN、出版資訊。', bullet=True)
add_body(doc, '賣家資訊卡：頭像、姓名、系所、電話、LINE ID。', bullet=True)
add_body(doc, '面交時段：顯示所有可用時段，供買家選擇後下單。', bullet=True)
add_body(doc, '下方推薦：自動顯示同系所其他書籍。', bullet=True)

add_heading(doc, '視角差異', 2)
add_table(doc,
    ['使用者角色', '可用操作'],
    [
        ['訪客（未登入）', '只能瀏覽，無法下單或聊天'],
        ['買家（已登入）', '選擇時段 → 下單，或發送購前詢問訊息'],
        ['賣家（書籍擁有者）', '編輯書籍、標記完成交易、取消交易'],
    ],
    header_color='574144'
)

# ═══════════════════════════════════════════════════════════
# 7. 訂單與交易流程
# ═══════════════════════════════════════════════════════════
add_heading(doc, '七、訂單與交易流程', 1)
add_body(doc, '相關檔案：my_listings.html、my_orders.html、main.py')
doc.add_paragraph()

add_heading(doc, '訂單狀態機', 2)
add_code(doc, '流程 A（成功交易）：')
add_code(doc, '  available → locked（買家下單）→ sold（賣家確認完成）')
add_code(doc, '')
add_code(doc, '流程 B（取消交易）：')
add_code(doc, '  locked → available（買家或賣家皆可取消）')

add_heading(doc, '賣家視角（我的上架）', 2)
add_body(doc, '統計卡片：上架中、交易中、已售出、書籍總數。', bullet=True)
add_body(doc, '警示欄：若有書籍處於交易中狀態，頂部顯示提醒。', bullet=True)
add_body(doc, '列表操作：前往聊天室、標記完成、取消交易。', bullet=True)

add_heading(doc, '買家視角（我的訂單）', 2)
add_body(doc, '顯示所有下單紀錄，包含訂單狀態徽章。', bullet=True)
add_body(doc, '可申請修改面交時段、前往聊天室或取消訂單。', bullet=True)

add_heading(doc, '導航欄即時計數', 2)
add_body(doc, '右上角顯示未讀訊息數（紅色徽章），提醒使用者有新訊息。', bullet=True)
add_body(doc, '顯示賣家目前有幾筆待確認交易。', bullet=True)

# ═══════════════════════════════════════════════════════════
# 8. 即時聊天系統
# ═══════════════════════════════════════════════════════════
add_heading(doc, '八、即時聊天系統（WebSocket）', 1)
add_body(doc, '相關檔案：chat.html、my_chats.html、main.py')
doc.add_paragraph()

add_heading(doc, '兩種聊天情境', 2)
add_table(doc,
    ['情境', 'WebSocket 路由', '資料表', '說明'],
    [
        ['購前詢問', '/ws/conv/{conv_id}', 'Conversation + ConvMessage', '下單前買家向賣家提問'],
        ['購後協商', '/ws/chat/{order_id}', 'Order + Message', '確認面交地點與時間細節'],
    ],
    header_color='2E74B5'
)

add_heading(doc, '技術特性', 2)
add_body(doc, '訊息即時送達，不需重整頁面。', bullet=True)
add_body(doc, '訊息已讀追蹤：分別記錄 buyer_last_read、seller_last_read 時間戳。', bullet=True)
add_body(doc, 'Textarea 自動調整高度；Enter 送出訊息，Shift+Enter 換行。', bullet=True)
add_body(doc, '斷線自動重連機制（reconnectDelay）。', bullet=True)
add_body(doc, '發送方訊息靠右（藍色），接收方訊息靠左（灰色），視覺區分清楚。', bullet=True)

add_heading(doc, 'WebSocket 後端實作', 2)
add_code(doc, 'ConnectionManager：管理所有活躍的 WebSocket 連線')
add_code(doc, '訊息接收 → 存入資料庫 → 廣播給同房間所有連線')

# ═══════════════════════════════════════════════════════════
# 9. 圖片雲端存儲
# ═══════════════════════════════════════════════════════════
add_heading(doc, '九、圖片雲端存儲（Cloudinary）', 1)
add_body(doc, '相關檔案：main.py → save_upload() 函式')
doc.add_paragraph()

add_heading(doc, '上傳流程', 2)
add_code(doc, '1. 驗證副檔名：僅接受 jpg / png / gif / webp')
add_code(doc, '2. 讀取檔案內容（await upload.read()）')
add_code(doc, '3. 呼叫 cloudinary.uploader.upload() 上傳至 CDN')
add_code(doc, '4. 取得 secure_url（HTTPS CDN 連結）')
add_code(doc, '5. 將 URL 存入 BookPhoto.filename 欄位')

add_heading(doc, '刪除流程', 2)
add_code(doc, '1. 解析 Cloudinary URL，提取 public_id')
add_code(doc, '2. 呼叫 cloudinary.uploader.destroy(public_id)')
add_code(doc, '3. 刪除資料庫中的 BookPhoto 記錄')

# ═══════════════════════════════════════════════════════════
# 10. 資料庫設計
# ═══════════════════════════════════════════════════════════
add_heading(doc, '十、資料庫設計', 1)
add_body(doc, '相關檔案：models.py（191 行，8 張資料表）')
doc.add_paragraph()

add_heading(doc, '資料表說明', 2)
add_table(doc,
    ['資料表', '主要欄位', '說明'],
    [
        ['User',        '學號、密碼雜湊、姓名、系所、電話、LINE ID', '使用者帳號'],
        ['Book',        '書名、作者、ISBN、售價、書況、系所、狀態', '書籍基本資訊'],
        ['BookPhoto',   'book_id、filename（Cloudinary URL）', '書籍照片（一對多）'],
        ['TimeSlot',    'book_id、日期、時間、地點', '面交時段（一對多）'],
        ['Order',       'book_id、buyer_id、timeslot_id、狀態', '訂單記錄'],
        ['Message',     'order_id、sender_id、內容、時間戳', '訂單聊天訊息'],
        ['Conversation','book_id、buyer_id', '購前詢問對話'],
        ['ConvMessage', 'conv_id、sender_id、內容、時間戳', '購前詢問訊息'],
    ],
    header_color='574144'
)

add_heading(doc, '資料表關聯', 2)
add_code(doc, 'User ──< Book ──< BookPhoto')
add_code(doc, '              ──< TimeSlot')
add_code(doc, '              ──< Order ──< Message')
add_code(doc, '              ──< Conversation ──< ConvMessage')

add_heading(doc, '設計亮點', 2)
add_body(doc, 'Cascade 刪除：設定 cascade="all, delete-orphan"，刪除書籍時自動清除所有關聯資料（照片、時段、訂單）。', bullet=True)
add_body(doc, '自訂屬性：Book.condition_label（書況中文標籤）、Book.first_photo（第一張照片）、Book.active_order（查詢目前 pending 訂單）。', bullet=True)
add_body(doc, 'TimeSlot.display：格式化顯示「日期 時段 @ 地點」。', bullet=True)

# ═══════════════════════════════════════════════════════════
# 11. 前端設計
# ═══════════════════════════════════════════════════════════
add_heading(doc, '十一、前端設計重點', 1)
add_body(doc, '相關檔案：style.css、base.html、main.js')
doc.add_paragraph()

add_heading(doc, '視覺設計', 2)
add_table(doc,
    ['設計項目', '說明'],
    [
        ['主題色彩', '暨大深紅棕 #574144、#70585b'],
        ['標題字體', 'Literata（英文）'],
        ['正文字體', 'Plus Jakarta Sans（英文）、Noto Sans TC（中文）'],
        ['響應式設計', '5 個斷點，支援手機至桌機，使用 clamp() 流體字體'],
        ['卡片動畫', 'Hover 時書籍卡片向上位移，增加互動感'],
        ['Flash 訊息', '操作成功提示，4 秒後自動淡出隱藏'],
    ],
    header_color='2E74B5'
)

add_heading(doc, '頁面清單（13 個模板）', 2)
add_table(doc,
    ['頁面', '檔案', '說明'],
    [
        ['基礎框架', 'base.html',        '固定導航欄、Flash 訊息容器'],
        ['首頁',     'index.html',       'Hero 搜尋、篩選 Sidebar、書籍網格'],
        ['書籍詳情', 'book_detail.html', '照片輪播、詳情卡、下單表單'],
        ['上架表單', 'sell.html',        '三步驟上架流程'],
        ['編輯書籍', 'edit_book.html',   '書籍資訊修改'],
        ['我的上架', 'my_listings.html', '賣家管理頁面'],
        ['我的訂單', 'my_orders.html',   '買家訂單管理'],
        ['聊天室',   'chat.html',        '即時 WebSocket 聊天'],
        ['對話列表', 'my_chats.html',    '所有對話入口'],
        ['個人資料', 'profile_edit.html','編輯個人資訊'],
        ['使用說明', 'guide.html',       '操作教學'],
        ['登入',     'login.html',       '帳號登入'],
        ['註冊',     'register.html',    '新帳號註冊'],
    ],
    header_color='574144'
)

# ═══════════════════════════════════════════════════════════
# 12. 部署架構
# ═══════════════════════════════════════════════════════════
add_heading(doc, '十二、部署架構', 1)
add_body(doc, '相關檔案：render.yaml、database.py、requirements.txt')
doc.add_paragraph()

add_heading(doc, '部署流程', 2)
add_code(doc, 'Git Push to GitHub')
add_code(doc, '  → Railway 偵測到新提交，自動觸發重新部署')
add_code(doc, '  → 安裝 requirements.txt 套件')
add_code(doc, '  → 啟動指令：uvicorn main:app --host 0.0.0.0 --port $PORT')
add_code(doc, '  → 連接 Railway MySQL Plugin')
add_code(doc, '  → 使用 Cloudinary API 處理圖片')

add_heading(doc, '環境變數', 2)
add_table(doc,
    ['環境變數', '說明'],
    [
        ['DATABASE_URL',          'Railway MySQL 連線字串（自動注入）'],
        ['CLOUDINARY_CLOUD_NAME', 'Cloudinary 帳號名稱'],
        ['CLOUDINARY_API_KEY',    'Cloudinary API 金鑰'],
        ['CLOUDINARY_API_SECRET', 'Cloudinary API 密鑰'],
        ['SECRET_KEY',            'Session 加密簽名金鑰'],
    ],
    header_color='2E74B5'
)

add_heading(doc, 'database.py 連線轉換', 2)
add_body(doc, 'Railway 提供的 MySQL 連線字串格式為 mysql:// 或 mysql2://，但 SQLAlchemy 需要 mysql+pymysql:// 格式。database.py 自動處理此轉換，確保相容性。', bullet=False)

# ═══════════════════════════════════════════════════════════
# 13. 主要套件說明
# ═══════════════════════════════════════════════════════════
add_heading(doc, '十三、主要套件說明', 1)
add_table(doc,
    ['套件', '版本', '用途'],
    [
        ['fastapi',          '0.110.0', '後端 API 框架'],
        ['uvicorn',          '0.27.1',  'ASGI 伺服器，負責執行 FastAPI'],
        ['sqlalchemy',       '>=2.0.36','ORM，操作資料庫'],
        ['pymysql',          '1.1.0',   'Python MySQL 驅動'],
        ['bcrypt',           '>=4.0.0', '密碼雜湊加密'],
        ['python-multipart', '0.0.9',   '處理表單與檔案上傳'],
        ['jinja2',           '3.1.3',   'HTML 模板引擎'],
        ['python-dotenv',    '1.0.1',   '讀取 .env 環境變數'],
        ['cloudinary',       '1.40.0',  '雲端圖片上傳與管理'],
        ['cryptography',     '>=42.0.0','Session 加密依賴'],
    ],
    header_color='574144'
)

# ═══════════════════════════════════════════════════════════
# 14. 報告建議順序
# ═══════════════════════════════════════════════════════════
add_heading(doc, '十四、報告建議順序', 1)
add_table(doc,
    ['段落', '主題', '重點內容'],
    [
        ['1', '背景與動機', '為什麼暨大需要這個平台？解決什麼問題？'],
        ['2', '技術選型',   'FastAPI vs Django、Railway 部署優勢'],
        ['3', '資料庫設計', '8 張資料表的關聯圖與設計邏輯'],
        ['4', '核心功能',   '上架 → 搜尋 → 下單 → 聊天 → 完成交易'],
        ['5', '技術亮點',   'WebSocket 即時聊天、Cloudinary 圖片管理'],
        ['6', '部署流程',   'Railway CI/CD 自動化，零停機更新'],
        ['7', '成果展示',   'Live Demo 或截圖展示'],
    ],
    header_color='2E74B5'
)

# 儲存
output_path = r'D:\bookweb\暨大二手書平台_功能說明報告.docx'
doc.save(output_path)
print(f'已儲存：{output_path}')
