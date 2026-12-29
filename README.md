# Outlook 個人商務回信技能建置器（3 分鐘上手指南）

這個資料夾是一個**母技能範本**，專門給同樣使用 **Windows 傳統版（Classic）Outlook + Antigravity** 的同事使用。

只要把它交給你的 Antigravity，AI 會一步一步問你幾個簡單問題、自動分析你最近 180 天的寄件備份，幫你「長出」一套**完全符合你個人說話習慣**的專屬 Outlook 回信／草稿技能！

---

## 使用前確認

1. **作業系統**：Windows（需安裝本機 **Classic Outlook**，不支援 New Outlook 或網頁版 OWA）。
2. **工具**：已安裝並登入 **Antigravity**。
3. **Python 環境**：不需要先自己裝，建置過程中 Antigravity 會自動幫你檢查並安裝 Python、`pywin32` 與 `openpyxl`。

---

## 3 分鐘上手步驟

### 第 1 步：放進你的 Antigravity 技能目錄
將整個 `outlook-style-skill-builder` 資料夾複製到以下任一位置（建議放全域目錄，所有對話都能用）：
- **全域技能目錄（推薦）**：`C:\Users\<你的帳號>\.gemini\config\skills\outlook-style-skill-builder`
- **或目前工作區內**：`<你的專案>\.agents\skills\outlook-style-skill-builder`

### 第 2 步：開啟 Classic Outlook，啟動 Antigravity 引導
確認你的 Windows Classic Outlook 已經打開，然後在 Antigravity 對話框輸入：

> 「請依照 `outlook-style-skill-builder` 的流程，幫我建立我個人的 Outlook 商務回信技能。」

### 第 3 步：跟著回答 4 個簡單問題（一次只問一題）
Antigravity 會依序跟你確認：
1. **有沒有在用案件追蹤 Excel？**（有的話給檔名、工作表跟欄位；沒有也沒關係，照樣能直接用主旨關鍵字搜尋）
2. **平常寫哪些語言與對象分類？**（例如中文、日文社內／對客、英文，以及哪些網域算公司內部）
3. **想不想在信件最底下加上專屬 AI 編輯標記？**（可自訂，不加也可以）
4. **要不要保留 Outlook 預設簽名檔？**

回答完後，Antigravity 會自動幫你：
- 安裝必要套件並建立你的專屬技能資料夾與 `config.json`
- 匯出你近 180 天的寄件備份（只留你自己寫的段落，最多每類 60 封）
- 歸納出你的個人口吻、常用開頭結尾與去識別化範例，寫進專屬風格指南
- 幫你做一次端到端實測，確認能秒開 Outlook 編輯視窗！

---

## 你最關心的安全與隱私保障

- **絕對不會自動寄信**：所有腳本都只會把回信或新信視窗「打開停住（`.Display()`）」，等你親自檢查完才手動按寄出，程式碼中**完全沒有**自動寄信功能。
- **高速不卡頓**：搜尋收件匣採用 Outlook 原生 `GetTable()` 輕量查表技術，即使有上萬封歷史信件也只要幾秒鐘即可定位，不佔用大量記憶體。
- **真實信件不外流**：匯出的原始信件只暫存在你本機的 `references/_raw_export/`，且 `.gitignore` 已自動排除原始匯出檔、所有 `*.json`（含 `config.json`）與暫存文字檔。
- **雲端備份務必私人**：如果你之後想用 GitHub 備份自己的個人技能，請一律建立 **Private（私人）** 儲存庫，並保留 `.gitignore`。

---

## 資料夾內容一覽

```text
outlook-style-skill-builder/
├── SKILL.md                   # 給 Antigravity 執行的互動建置說明書
├── README.md                  # 本文件（給同事看的 3 分鐘上手指南）
├── .gitignore                 # 排除真實匯出信件、個人設定檔與暫存檔
├── config.example.json        # 個人設定檔範本
└── templates/
    ├── export_sent_emails.py  # 匯出近 180 天寄件備份（讀取 config.json）
    ├── reply_outlook_email.py # GetTable() 高速搜尋並開啟「全部回覆」視窗
    └── new_outlook_email.py   # 建立全新郵件草稿並支援附加多個檔案
```
