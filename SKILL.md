---
name: outlook-style-skill-builder
description: >-
  Interactive builder meta-skill that guides a colleague step by step to create
  their own personalized Windows Classic Outlook business email reply & draft
  skill from their own Sent Items history. Use when a user asks to set up,
  initialize, or build their personal Outlook reply skill using
  outlook-style-skill-builder. Do NOT use for directly sending emails, webmail
  (New Outlook / OWA / Gmail), or modifying an already customized personal skill
  unless explicitly asked to rebuild it.
---

# Outlook 個人回信技能互動建置指南 (`outlook-style-skill-builder`)

本母技能用於引導使用 **Windows 本機 Classic Outlook** 的同事，從零建立一套**完全貼合其個人寫作習慣**的專屬商務回信與草稿技能。

---

## 最高安全紅線（建置過程與產出技能皆須嚴格遵守）

1. **絕對禁止自動寄信**：所有產出腳本永遠只允許呼叫 `.Display()` 開啟 Outlook 編輯視窗並停住供人工確認，**嚴禁在任何腳本或臨時程式碼中呼叫 `.Send()`**。
2. **嚴格保護個人與公司隱私**：
   - 匯出的原始信件只可存放在本機目標技能目錄下的 `references/_raw_export/`。
   - 撰寫 `references/style_*.md` 風格指南時，所有範例信**必須徹底去識別化**（遮蔽真實姓名、信箱、電話、帳號、單價／金額、專屬單號與雲端連結）。
   - 目標技能目錄必須包含 `.gitignore`，排除 `references/_raw_export/`、`*.json`、`*.tmp`、`temp_body*.txt`、`config.json`。
   - 若使用者要求備份至 GitHub，**一律必須建立為 Private（私人）儲存庫**，且推送前須確認無任何原始匯出檔或個人 `config.json` 被提交。

---

## 階段一：互動訪談收集個人設定（務必一次只問一個問題）

啟動本技能時，先簡短向使用者說明接下來的建置步驟，接著**嚴格遵守「一次只問一個問題」原則**，等使用者回答後再進下一題，絕不一次拋出整張問卷：

### 第 1 題：案件索引 Excel 追蹤表
- 詢問使用者平時是否使用桌面或本機的 Excel 追蹤表來管理案件信件主旨。
- **若有**：確認以下資訊：
  - 檔名（不含副檔名）與副檔名（`.xlsx`／`.xlsm`）
  - 存放位置（預設桌面，或自訂完整路徑）
  - 工作表名稱與資料起始列（例如第 3 列）
  - 商品／案件名稱欄位（例如 `A` 欄）
  - 各對象的主旨欄位與對應名稱（例如 `G` 欄對客戶、`H` 欄對供應商）
  - 需自動略過的無效儲存格值（預設略過空白、`0`、`#N/A`）
- **若無**：將 `excel_tracker.enabled` 設為 `false`（產出的 `reply_outlook_email.py` 仍可直接用 `--subject` 關鍵字搜尋收件匣）。

### 第 2 題：語言與對象分類規則
- 詢問使用者平時商務信件使用的語言與對象分類方式，例如：
  - 是否需要區分「繁體中文」、「日文社內」、「日文對客」？（或純中文、中英文等）
  - 哪些 Email 網域或關鍵字視為**社內／同集團人員**（例如 `@yourcompany.com`、關係企業網域關鍵字）？
  - 說明內建邏輯：若同一封日文信同時包含外部對象與社內副本（Cc），系統會自動以外部對客禮儀歸入外部類。

### 第 3 題：專屬 AI 編輯標記（選填）
- 詢問使用者是否希望所有由 AI 透過本技能帶入 Outlook 視窗的信件，都在**內文最末尾（落款下方空一行）**固定加上一句專屬標記（例如某段小提醒或助手標示）。
- **若需要**：記下使用者指定的精確文字，寫入 `config.json` 的 `formatting.ai_footer`（腳本會自動防呆補齊）。
- **若不需要**：保持 `formatting.ai_footer` 為空字串 `""`。

### 第 4 題：簽名檔與個人落款習慣
- 詢問使用者希望：
  - **不自動加制式簽名檔**（只由 AI 依風格指南加上個人簡短落款），或
  - **保留 Outlook 預設簽名檔**（設定 `formatting.keep_outlook_signature: true`）。
- 同題順便確認：新建立的個人技能資料夾名稱（預設可建議 `outlook-business-reply`）與欲放置的技能目錄（預設為本機全域技能目錄 `~/.gemini/config/skills/`，或目前工作區 `.agents/skills/`）。

---

## 階段二：環境檢查與套件安裝

1. 檢查本機 Python（建議 3.10 以上，64-bit）：
   - 若尚未安裝 Python，徵得使用者同意後可透過 `winget install --id Python.Python.3.12 -e --scope user --accept-package-agreements --accept-source-agreements` 安裝。
2. 檢查並安裝必要套件：`pywin32` 與 `openpyxl`。
3. 驗證 `import win32com.client, pythoncom, openpyxl` 成功無誤。

---

## 階段三：建立個人目標技能資料夾與 `config.json`

在確認的技能根目錄下建立 `<target_skill_name>/`（**切勿修改 `outlook-style-skill-builder/` 母資料夾本身**）：

```text
<target_skill_name>/
├── SKILL.md
├── .gitignore
├── config.json
├── references/
│   └── style_<category>.md    # 依第 2 題分類建立，先寫入對應標題
└── scripts/
    ├── export_sent_emails.py  # 複製自 ./templates/export_sent_emails.py
    ├── reply_outlook_email.py # 複製自 ./templates/reply_outlook_email.py
    └── new_outlook_email.py   # 複製自 ./templates/new_outlook_email.py
```

1. 依 [config.example.json](./config.example.json) 結構與階段一收集到的回答，產生個人專屬的 `<target_skill_name>/config.json`。
2. 複製 `./templates/` 底下的三支腳本至 `<target_skill_name>/scripts/`。
3. 複製或寫入 `.gitignore`，至少包含：
   ```gitignore
   references/_raw_export/
   *.json
   *.tmp
   temp_body*.txt
   config.json
   ```
4. 為使用者量身撰寫 `<target_skill_name>/SKILL.md`（含 YAML frontmatter、語言／對象分類規則、Excel 規格（若啟用）、`--attach` 附檔與開新信草稿規則、AI 編輯標記規則（若有設定）、以及**嚴禁 `.Send()`** 的最高安全紅線）。
5. 對三支腳本執行 `python -m py_compile` 語法檢查，確認皆回傳 Exit Code `0`。

---

## 階段四：匯出寄件備份並建立個人風格指南

1. 確認 Windows Classic Outlook（`OUTLOOK.EXE`）正在執行中。
2. 執行 `<target_skill_name>/scripts/export_sent_emails.py`，匯出使用者近 180 天的寄件備份（每類最多保留最近 60 封）至 `references/_raw_export/*.json`。
3. 向使用者回報各類匯出筆數、檔案路徑，並抽查每類最新 1 封的「分類結果、收件人網域／對象、主旨」（遮蔽敏感金額與個資），請使用者確認分類規則（特別是社內網域判定）皆正確。
4. 獲使用者確認後，讀取 `references/_raw_export/*.json`，分別歸納並寫入對應的 `references/style_*.md`，每份至少包含：
   1. 常用開頭問候語
   2. 常用結尾用語（含簽名檔／短落款與 AI 標記說明）
   3. 敬語層級與語氣特徵（若某類樣本數偏少，明確註明並保留擴充空間）
   4. 段落與條列排版習慣
   5. 高頻用詞與應避免的 AI 腔用語
   6. 3～5 封**完全去識別化**後的代表性範例信
5. 檢查所有 `references/style_*.md` 確認無真實個資、電話、金額、帳號或內部機密網址外洩，並向使用者摘要回報確認。

---

## 階段五：端到端實測與收尾

1. 請使用者挑選一個實際案件（或測試新信），依新建立的個人 `SKILL.md` 流程撰寫測試內文至暫存檔 `temp_body_test.txt`。
2. 執行 `reply_outlook_email.py`（或 `new_outlook_email.py`）：
   - 確認 `GetTable()` 掃描速度與命中信件資訊（所在資料夾、主旨、寄件者、接收時間）正確。
   - 確認僅呼叫 `.Display()` 停留在編輯視窗（**絕不寄出**），且 AI 編輯標記／簽名設定符合預期。
3. 測試完成後**立即刪除**暫存檔 `temp_body_test.txt`。
4. 若使用者需要將個人技能備份到 GitHub：
   - 嚴格確認 `.gitignore` 生效且 `references/_raw_export/`、`config.json`、`*.json`、`*.tmp`、`temp_body*.txt` 皆未納入提交。
   - 一律建立 **Private（私人）** 儲存庫，推送完成後回報網址、Private 可見性與實際檔案清單。
