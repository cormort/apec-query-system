---
title: APEC 綜合查詢系統
emoji: 🌐
colorFrom: blue
colorTo: green
sdk: gradio
sdk_version: 5.9.1
app_file: app.py
pinned: false
license: mit
---

# 🌐 APEC 綜合查詢系統

整合 APEC 提案項目與 FSMM 宣言內容的統一檢索平台。

## 功能特色

- **📊 統計儀表板**：即時顯示提案統計、經濟體分佈、熱門搜尋關鍵字
- **🍎 FSMM 宣言查詢**：搜尋歷年 FSMM 部長級會議宣言與聲明
- **📋 APEC 提案查詢**：依年份、經濟體、關鍵字搜尋 APEC 提案
- **☁️ 上傳更新**：支援批次上傳 PDF/DOCX/HTML 文件自動解析

## 技術架構

- **前端**: Gradio
- **資料處理**: pandas, pdfminer, python-docx
- **視覺化**: Plotly

## 使用方式

1. 點擊「統計儀表板」查看整體數據概覽
2. 點擊儀表板中的年份或經濟體可直接跳轉查詢
3. 使用搜尋功能輸入關鍵字進行全文檢索
