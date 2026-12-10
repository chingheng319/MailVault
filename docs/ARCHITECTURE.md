# MailVault — 企業本地端郵件歸檔與管理系統架構設計書

> **定位**：專為地端 Microsoft Exchange Server (2016/2019) 環境打造的 **100% Local-First 跨平台（Windows / macOS）個人郵件歸檔、秒搜與自動化管理系統**。
> **核心目標**：徹底解決 5~10GB 伺服器空間限制與 Outlook 搜尋失靈問題，讓每個人都能在本機安全留存數十年郵件，並可一鍵分享安裝檔給同事各自獨立使用。

---

## 1. 系統總覽與核心設計原則

1. **100% Local-First（資安與合規優先）**
   - 所有信件、附件、資料庫與索引 **100% 存放在使用者個人電腦本機**，不經任何第三方雲端、不架設集中式伺服器。
   - 公司帳密使用作業系統原生憑證庫保存（macOS Keychain / Windows Credential Manager），絕不以明文寫入設定檔。
   - 支援選配本機資料庫加密（SQLCipher）與啟動鎖定，符合科技業供應鏈資安稽核要求。
2. **開放格式、數十年可讀（Future-Proof Storage）**
   - 原始郵件以標準 **RFC 5322 (`.eml`)** 搭配 `zstd` 壓縮保存，徹底擺脫 `.pst` 檔案超過 50GB 易損毀且受限於專有格式的風險。
   - 附件以 **SHA-256 Content-Addressable Storage** 分離去重，實測可節省 40%～60% 硬碟空間。
3. **跨平台一致體驗（Win / Mac 零差異）**
   - 直接透過 **Exchange Web Services (EWS)** 與地端 Exchange Server 通訊，不依賴本機 Outlook 版本（免去 Windows COM 與 Mac New Outlook 封閉的相容性問題）。
   - 打包為單一跨平台桌面應用程式（Windows `.msi` / macOS `.dmg`），同事雙擊即可安裝，無須手動安裝 Python 或其他環境。

---

## 2. 系統架構圖

```mermaid
flowchart TD
    EX["地端 Exchange Server\n(EWS: /EWS/Exchange.asmx)"]

    subgraph DesktopApp ["MailVault 桌面應用 (Windows / macOS)"]
        UI["前端介面\nReact + TypeScript + Tailwind\n(三欄式高速介面 / 規則設定 / 預覽)"]
        Shell["桌面外殼 (Tauri v2 / Electron)\n系統匣常駐 + OS 原生 Keychain"]

        subgraph Backend ["本機後端引擎 (Python FastAPI Sidecar)"]
            Sync["EWS 同步引擎\n(exchangelib + SyncFolderItems)"]
            Parser["郵件與附件解析器\n(.eml / PDF / Office / TXT 抽取)"]
            Policy["Policy 規則引擎\n(自動標籤 / 歸檔 / 轉寄 / 匯出)"]
            Cleaner["空間釋放助手\n(雙重驗證後安全清理伺服器)"]
        end

        subgraph Storage ["本機資料儲存層 (Local Vault)"]
            DB[("SQLite + FTS5\nMetadata / 標籤 / 規則 / 全文索引")]
            EML["原始郵件庫\n/eml/YYYY/MM/<id>.eml.zst"]
            Blobs["附件去重庫\n/blobs/<sha256[:2]>/<sha256>"]
        end
    end

    SP["本機 OneDrive / SharePoint\n同步資料夾"]

    EX <-->|"HTTPS + NTLM/Basic\n增量同步 / 轉寄 / 清理"| Sync
    Shell <--> UI
    UI <-->|"127.0.0.1 REST / SSE"| Backend
    Sync --> Parser
    Parser --> EML
    Parser --> Blobs
    Parser --> DB
    Parser --> Policy
    Policy -->|"匯出專案信件包"| SP
    SP -.->|"選配：納入本機索引"| DB
    Cleaner -->|"驗證 SHA-256 + 已歸檔"| EX
```

---

## 3. 核心模組設計

### 3.1 EWS 增量同步引擎 (`ews_sync`)
- **驗證方式**：支援 NTLM / Basic Auth，支援 `DOMAIN\user` 或 `user@company.com` 格式；密碼透過 `keyring` 讀取系統鑰匙圈。
- **增量同步機制**：
  - 使用 EWS `SyncFolderItems` API 並持久化 `sync_state` token，每次同步僅拉取新增/修改的信件，將伺服器負載降至最低。
  - 支援多資料夾同步（收件匣、寄件備份、自訂資料夾），並記錄 `ews_item_id` 與 `internet_message_id`（防止同一封信重複歸檔）。
- **速率控制與斷線重試**：內建 backoff 重試與批次節流（例如初次歷史同步每次 50 封），避免觸發 Exchange Server 的 EWS Throttling Policy。

### 3.2 開放格式儲存與附件去重 (`vault_storage`)
本機 Vault 目錄結構（可由使用者自由指定到外接硬碟、D 槽或 NAS）：

```text
MailVault_Data/
├── vault.db                 # SQLite 資料庫（Metadata + FTS5 全文索引）
├── eml/
│   └── 2026/
│       └── 12/
│           └── <msg_uuid>.eml.zst   # 原始 MIME 郵件（zstd 壓縮，保留完整 Header 與簽章）
├── blobs/
│   └── a3/
│       └── a3f9c2...91b     # 附件原始檔（依 SHA-256 去重存放，同一份簡報轉寄 20 次只佔一份空間）
└── exports/                 # 匯出的專案信件包
```

### 3.3 中英文混合 + 料號極速搜尋引擎 (`search_engine`)
針對 Outlook 搜尋常失效與科技業中英文/料號混排的痛點：
- **索引欄位**：`subject`、`sender`、`recipients`、`body_text`、`attachment_names`、`attachment_text`（抽取 PDF / `.docx` / `.xlsx` / `.pptx` / `.txt` 純文字）。
- **雙重斷詞策略（解決中英文與料號搜尋）**：
  - 使用 SQLite `FTS5` 搭配 **`trigram` tokenizer**（原生支援中文任意字詞匹配 + 料號/工單編號中間子字串搜尋，例如搜 `100234` 即可秒出 `CASE-100234`，無須複雜外部字典）。
  - 進階查詢語法支援：`from:vendor`、`has:attachment`、`tag:ClientA`、`after:2025-01-01`、`ext:pdf`。

### 3.4 自訂自動化規則引擎 (`policy_engine`)
- 採用 **多標籤（Multi-Tag）** 取代傳統單一資料夾限制（一封信可同時貼上 `#ClientA`、`#N3專案`、`#待簽核`）。
- 規則以結構化 JSON 儲存，支援 UI 視覺化建立與「對歷史信件一鍵重跑（Backfill）」：

```json
{
  "name": "ClientA 專案信件自動分類與歸檔",
  "enabled": true,
  "match": "ALL",
  "conditions": [
    { "field": "subject", "op": "regex", "value": "(ClientA|N3E|LOT-\\d+)" },
    { "field": "has_attachment", "op": "eq", "value": true }
  ],
  "actions": [
    { "type": "add_tag", "value": "ClientA" },
    { "type": "add_tag", "value": "重要附件" }
  ]
}
```
- 支援動作：`add_tag`、`set_category`、`forward_via_ews`（自動轉寄）、`export_to_folder`（匯出成 `.eml` / PDF + 附件到 SharePoint 同步目錄）、`mark_cleanable`（標記為可從伺服器清理）。

### 3.5 伺服器空間安全釋放助手 (`quota_cleaner`)
> **核心防呆原則：寧可多留，絕不誤刪。**

1. **三道驗證才允許清理**：
   - 該信件的 `.eml.zst` 存在且通過 SHA-256 校驗無損。
   - 該信件所有附件皆已完整寫入 `blobs/` 並通過校驗。
   - 距離收信時間已超過使用者設定的安全緩衝期（預設 90 天）。
2. **兩階段刪除**：先由系統列出「可釋放清單與預計騰出空間（例如 2.4 GB）」，經使用者確認後，先移至 Exchange 的「刪除的郵件」或直接軟刪除（Soft Delete），保留最後挽救窗口。

### 3.6 SharePoint 整合設計
採用 **「透過 OneDrive / SharePoint 本機同步資料夾」** 的零權限摩擦方案：
- **輸出（Mail → SharePoint）**：單封或批次將專案信件匯出為 `YYYYMMDD_主旨/` 資料夾（內含 PDF 閱讀版、原始 `.eml` 與附件），直接落入本機 SharePoint 同步目錄，自動同步給專案團隊。
- **輸入（SharePoint → 統一搜尋）**：使用者可勾選數個本機 SharePoint 同步目錄納入唯讀索引，日後在 MailVault 搜尋框輸入料號或專案代碼，**相關信件與 SharePoint 文件一次列出**。

---

## 4. 資料庫 Schema 設計（SQLite）

```sql
-- 1. 郵件主表
CREATE TABLE messages (
    id                  TEXT PRIMARY KEY,          -- UUID
    ews_item_id         TEXT UNIQUE,               -- Exchange EWS Item ID
    ews_change_key      TEXT,
    internet_message_id TEXT,                      -- RFC 5322 Message-ID (跨資料夾去重)
    folder_name         TEXT NOT NULL,             -- 來源資料夾 (Inbox, Sent, etc.)
    subject             TEXT,
    sender_name         TEXT,
    sender_email        TEXT,
    recipients_to       TEXT,                      -- JSON array
    recipients_cc       TEXT,                      -- JSON array
    received_at         TEXT NOT NULL,             -- ISO-8601 UTC
    size_bytes          INTEGER DEFAULT 0,
    has_attachments     INTEGER DEFAULT 0,
    eml_rel_path        TEXT NOT NULL,             -- 相對路徑 e.g. eml/2026/12/xxx.eml.zst
    eml_sha256          TEXT NOT NULL,             -- 完整性校驗碼
    body_text           TEXT,                      -- 純文字內容（供預覽與索引）
    body_html           TEXT,                      -- 淨化後 HTML（或按需由 .eml 解析）
    is_on_server        INTEGER DEFAULT 1,         -- 是否仍存在於 Exchange 伺服器
    archived_at         TEXT NOT NULL
);

-- 2. 附件去重表 (Content-Addressable)
CREATE TABLE blobs (
    sha256              TEXT PRIMARY KEY,
    size_bytes          INTEGER NOT NULL,
    rel_path            TEXT NOT NULL,             -- blobs/ab/abcdef...
    extracted_text      TEXT                       -- PDF/Office 抽取文字
);

-- 3. 郵件與附件關聯表
CREATE TABLE message_attachments (
    id                  INTEGER PRIMARY KEY AUTOINCREMENT,
    message_id          TEXT NOT NULL REFERENCES messages(id) ON DELETE CASCADE,
    filename            TEXT NOT NULL,
    content_type        TEXT,
    blob_sha256         TEXT NOT NULL REFERENCES blobs(sha256),
    is_inline           INTEGER DEFAULT 0
);

-- 4. 標籤與規則表
CREATE TABLE tags (
    id                  INTEGER PRIMARY KEY AUTOINCREMENT,
    name                TEXT UNIQUE NOT NULL,
    color               TEXT DEFAULT '#3b82f6'
);

CREATE TABLE message_tags (
    message_id          TEXT NOT NULL REFERENCES messages(id) ON DELETE CASCADE,
    tag_id              INTEGER NOT NULL REFERENCES tags(id) ON DELETE CASCADE,
    PRIMARY KEY (message_id, tag_id)
);

CREATE TABLE policies (
    id                  INTEGER PRIMARY KEY AUTOINCREMENT,
    name                TEXT NOT NULL,
    priority            INTEGER DEFAULT 100,
    enabled             INTEGER DEFAULT 1,
    rule_json           TEXT NOT NULL,
    created_at          TEXT NOT NULL
);

-- 5. EWS 增量同步狀態表
CREATE TABLE sync_states (
    folder_name         TEXT PRIMARY KEY,
    sync_state_token    TEXT,
    last_synced_at      TEXT
);

-- 6. FTS5 全文檢索虛擬表 (trigram 支援中英文與料號子字串秒搜)
CREATE VIRTUAL TABLE messages_fts USING fts5(
    message_id UNINDEXED,
    subject,
    sender,
    recipients,
    body_text,
    attachment_names,
    attachment_text,
    tokenize = 'trigram'
);
```

---

## 5. 分階段開發路線圖（Roadmap）

| 階段 | 目標 | 交付項目 |
| :--- | :--- | :--- |
| **Phase 0（已完成）** | 唯讀 EWS POC 驗證 | 專案骨架 + 唯讀 CLI 工具：驗證連上地端 Exchange、抓取最新 N 封信存為 `.eml.zst`、附件 SHA-256 去重、SQLite FTS5 秒搜。 |
| **Phase 1（MVP 核心）** | 本機引擎與 Web UI | FastAPI 本機服務 + React 三欄式郵件介面 + 完整歷史同步（斷點續傳）+ PDF/Office 附件內容索引。 |
| **Phase 2（自動化與管理）** | Policy 與 SharePoint | 視覺化 Policy 規則編輯器、多標籤管理、一鍵匯出至 SharePoint 同步目錄、透過 EWS 撰寫/轉寄信件。 |
| **Phase 3（空間釋放與打包）** | 團隊分發正式版 | 伺服器空間安全釋放助手 + OS Keychain 整合 + 打包為 Windows (`.msi`) 與 macOS (`.dmg`) 安裝檔分享給同事。 |
