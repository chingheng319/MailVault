# MailVault

專為企業環境打造的 **100% Local-First 跨平台（Windows / macOS）本機郵件歸檔、去重、Policy 自動分類與極速搜尋系統**。

- 完整架構設計書：[docs/ARCHITECTURE.md](docs/ARCHITECTURE.md)

## 核心特性
- **零 IT 權限依賴**：支援直接匯入 `.eml`（單檔或整個資料夾遞迴）、Mac Outlook `.olm`、以及 `.mbox`；架構同時預留 EWS OAuth2 擴充點。
- **永遠可讀 + 省 40%~60% 空間**：原始信件存成標準 `.eml.zst`（zstd 壓縮），附件以 **SHA-256 去重**存放。
- **徹底取代 Outlook 搜尋**：SQLite FTS5 (`trigram`) 支援中文、英文、料號/工單子字串秒搜，並自動抽取 **PDF / Word / Excel / PPT / TXT** 附件內文納入索引。
- **自訂分類 Policy + 多標籤**：支援多條件組合（AND / OR）自動貼標，新增規則立即自動套用到所有舊信。

---

## 快速開始

### 1. 安裝相依套件
```bash
cd /Users/chingheng/Documents/AI_Project/MailVault
uv sync --extra dev
```

### 2. 啟動本機引擎與三欄式郵件介面
```bash
uv run mailvault serve
```
執行後會自動在瀏覽器開啟 `http://127.0.0.1:9958`：
- 點右上角 **「+ 匯入郵件」** 可直接拖曳 `.eml` / `.olm` / `.mbox` 檔案，或指定本機資料夾批次匯入。
- 點 **「載入範例」** 可立即體驗附件去重、料號秒搜與分類 Policy。

### 3. 命令列批次匯入 / 搜尋 / 查看統計
```bash
# 匯入整個資料夾或 Mac Outlook .olm 備份檔
uv run mailvault import ~/Desktop/Outlook_Archive

# 命令列秒搜（含附件內文）
uv run mailvault search "100234"

# 查看壓縮與附件去重節省空間統計
uv run mailvault stats
```

### 4. 執行自動化測試
```bash
uv run pytest -v
```
