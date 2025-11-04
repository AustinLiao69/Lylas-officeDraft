# 單字卡學習應用程式 (Flashcard Learning App)

## 專案概述

這是一個基於Node.js、Express和React的全功能單字卡學習應用程式，支援隨機抽卡、卡片翻面、答錯記錄和Excel批次匯入功能。

**建立日期**: 2025年11月4日
**技術架構**: Node.js + Express + React + PostgreSQL + Drizzle ORM

## MVP功能

✅ **隨機抽卡**: 每次學習時會隨機打亂卡片順序
✅ **翻面答案**: 點擊卡片可看到3D翻轉動畫並查看答案
✅ **答錯記錄**: 可標記答錯的題目並儲存到資料庫
✅ **Excel批次匯入**: 上傳Excel檔案批次匯入單字和答案
✅ **進度追蹤**: 顯示學習進度和答錯題目數量
✅ **學習統計**: 完成後顯示總卡片數和正確率

## 專案結構

### 前端 (Client)
- `client/src/pages/Home.tsx` - 首頁，顯示卡片數量和開始學習按鈕
- `client/src/pages/Study.tsx` - 學習頁面，包含卡片翻面、答題和進度追蹤
- `client/src/pages/Import.tsx` - Excel匯入頁面，支援拖放和預覽
- `client/src/components/FlashCard.tsx` - 3D翻轉卡片組件
- `client/src/components/ProgressBar.tsx` - 進度條組件
- `client/src/components/WrongAnswersPanel.tsx` - 答錯題目側邊欄

### 後端 (Server)
- `server/routes.ts` - API路由定義
- `server/storage.ts` - 資料存取層 (Storage Interface)
- `server/db.ts` - 資料庫連接設定

### 資料模型 (Shared)
- `shared/schema.ts` - Drizzle ORM資料表定義和類型

## 資料庫架構

### flashcards 表
- `id` (varchar UUID) - 主鍵
- `word` (text) - 單字/問題
- `answer` (text) - 答案/翻譯

### wrong_answers 表
- `id` (varchar UUID) - 主鍵
- `flashcard_id` (varchar) - 外鍵，關聯到flashcards
- `marked_at` (timestamp) - 標記時間

## API端點

- `GET /api/flashcards` - 獲取所有單字卡
- `POST /api/flashcards/import` - 批次匯入單字卡
- `GET /api/wrong-answers` - 獲取所有答錯記錄（包含關聯的單字卡）
- `POST /api/wrong-answers` - 標記一張卡片為答錯
- `DELETE /api/wrong-answers` - 清除所有答錯記錄

## 使用說明

### 匯入單字卡
1. 準備Excel檔案(.xlsx或.xls)，格式如下：
   - 欄位A: 單字/問題
   - 欄位B: 答案/翻譯
   - 第一列可以是標題列（系統會自動識別）
2. 從首頁點擊「匯入卡片」
3. 拖放或選擇Excel檔案
4. 預覽資料後點擊「確認匯入」

### 開始學習
1. 從首頁點擊「開始學習」
2. 點擊卡片翻面查看答案
3. 選擇「答對了」或「答錯了」
4. 完成所有卡片後查看統計結果

### 複習答錯題目
- 在學習過程中或完成後，點擊「答錯題目」按鈕
- 查看所有標記為答錯的卡片
- 可以點擊卡片重新學習

## 技術特色

### 前端
- **React + TypeScript**: 類型安全的組件開發
- **TanStack Query**: 高效的資料獲取和快取管理
- **Framer Motion**: 流暢的3D卡片翻轉動畫
- **Shadcn UI**: 精美的UI組件庫
- **XLSX (SheetJS)**: 前端Excel檔案解析

### 後端
- **Express**: 輕量級Web框架
- **Drizzle ORM**: 類型安全的ORM
- **PostgreSQL (Neon)**: 可靠的關聯式資料庫
- **Zod**: 資料驗證

### 設計系統
- 遵循Material Design 3原則
- 使用Inter字體確保中英文可讀性
- 響應式設計，支援桌面和移動裝置
- 深色/淺色模式支援（基礎配置已完成）

## 開發指令

- `npm run dev` - 啟動開發伺服器
- `npm run db:push` - 推送資料庫架構變更

## 測試狀態

✅ 所有MVP功能已通過端到端測試
✅ 用戶旅程驗證完成（匯入→學習→答錯記錄→複習）
✅ 所有API端點正常運作

## 未來改進建議

1. **間隔重複演算法**: 實作Spaced Repetition System (SRS)
2. **卡片分組**: 支援多個卡片組和分類管理
3. **學習統計圖表**: 視覺化學習進度和成效
4. **多媒體支援**: 在卡片中加入圖片和音效
5. **匯出功能**: 將學習記錄和答錯題目匯出為Excel
6. **用戶帳號系統**: 多用戶支援和雲端同步

## 已知問題

無重大問題。應用程式運行穩定，所有核心功能正常。

## 注意事項

- 資料儲存在PostgreSQL資料庫中，不會在重新整理後遺失
- Excel匯入在前端完成解析，無需後端處理檔案上傳
- 卡片會在每次開始學習時重新隨機排序
- 答錯記錄會永久保存直到手動清除
