# 🌐 APEC 綜合查詢系統

整合 APEC 提案項目與 FSMM 宣言內容的檢索網站，提案資料每日自動從 [pdb.apec.org](https://pdb.apec.org) 同步。

**網址：https://cormort.github.io/apec-query-system/**

## 功能

- **📊 統計儀表板**：提案總數、歷年分佈、主辦經濟體 TOP 15（點擊跳轉查詢）、最近 30 天新增提案
- **🍎 政策文件查詢**：搜尋歷年 FSMM 宣言與聲明段落，可依年份、類型、檔案篩選或看全文
- **📋 APEC 提案查詢**：依關鍵字、年份、主辦經濟體搜尋（Chinese Taipei 置頂）
- **⭐ 我國提案追蹤**：Chinese Taipei 主辦／共同提案的歷年統計、狀態分佈與清單
- **📈 議題年度分析**：依 8 大農業議題類別（ATCWG 七大優先合作領域＋其他）用關鍵字自動分類，逐年統計次數與占比；資料可選農業論壇提案、全部提案或政策文件段落，點數字看明細，可匯出 CSV
- 關鍵字空白分隔＝AND，**可輸入中文**（依對照表轉英文）；有中英快速關鍵字按鈕
- 查詢結果可**匯出 CSV**，查詢條件會寫進網址，可**複製連結**分享

## 資料更新

| 資料 | 方式 |
|---|---|
| APEC 提案 `proposals_data.json` | Action「Sync PDB proposals」每天台灣時間 02:00 從 PDB 同步；有新增提案時自動開 Issue 通知。可在 Actions 頁手動 Run workflow |
| 政策文件 `fsmm_data.json` | 把 PDF/DOCX 放進 [`documents/`](documents/) 並 push，Action「Ingest policy documents」自動拆段併入；檔名規則見該資料夾 README |

## 檔案

| 檔案 | 用途 |
|---|---|
| `index.html` | 整個網站（純前端，讀兩個 JSON） |
| `sync_pdb.py` | PDB 同步腳本（標準庫） |
| `ingest_docs.py` | 文件拆段腳本（需 `pdfminer.six`、`python-docx`） |
| `.github/workflows/` | 上述兩個自動化流程 |

## 自訂

- 快速關鍵字：`index.html` 的 `QUICK` 陣列
- 中文對照詞：`index.html` 的 `ZH` 清單
- 議題分類與關鍵字：`index.html` 的 `TOPICS` 清單

## 本機預覽

```bash
python3 -m http.server 8000
```

開 http://localhost:8000

> 舊版 Hugging Face Space（Gradio）已改為導向本站。
