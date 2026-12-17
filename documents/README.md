# 政策文件上傳區

把宣言／聲明的 **PDF 或 DOCX** 放進這個資料夾並 push（或在 GitHub 網頁按 Add file → Upload files），
GitHub Action 會自動拆段併入 `fsmm_data.json`，約 1–2 分鐘後網站就查得到。

**檔名決定年份與類型：**

| 檔名範例 | 年份 | 類型 |
|---|---|---|
| `26_fsmm_jms.pdf` | 2026 | Joint Ministerial Statement (聯合部長聲明) |
| `26_fsmm_stmt.pdf` | 2026 | Statement (聲明) |
| `2026_fsmm_declaration.docx` | 2026 | Declaration (宣言) |
| `26_fsmm_roadmap.pdf` | 2026 | Roadmap (路徑圖) |
| `26_fsmm_principles.pdf` | 2026 | FSMM Principles (原則) |
| 含 `Lima Roadmap`、`Trujillo Principles` 等已知名稱 | 依文件 | 依文件 |
| 其他含年份的檔名，如 `APEC 2026 report.pdf` | 2026 | Other Document (其他文件) |

- 同檔名再上傳會整份替換。
- 檔名沒有年份、掃描檔（抽不到文字）會讓 Action 顯示失敗並列出檔名，其他檔案照常匯入。
