# Maliyaw - 一天一點 自我改變

## 專案概述

這是一個基於Node.js、Express和React的**多用戶單字卡學習應用程式**，支援Replit Auth認證、隨機抽卡、卡片翻面、答錯記錄、Excel批次匯入和專屬錯題練習模式。

**建立日期**: 2025年11月4日  
**技術架構**: Node.js + Express + React + PostgreSQL + Drizzle ORM + Replit Auth  
**品牌名稱**: Maliyaw（一天一點 自我改變）

## MVP功能

✅ **多用戶認證**: Replit Auth整合（支援Email/密碼、Google、GitHub等登入）  
✅ **隨機抽卡**: 每次學習時會隨機打亂卡片順序  
✅ **翻面答案**: 點擊卡片可看到3D翻轉動畫並查看答案  
✅ **自動復位**: 答題後卡片自動翻回正面再進入下一張  
✅ **答錯記錄**: 可標記答錯的題目並儲存到資料庫  
✅ **錯題練習**: 專門的錯誤題型練習模式（/study/wrong）  
✅ **Excel批次匯入**: 上傳Excel檔案批次匯入單字和答案  
✅ **卡片管理**: 清除所有卡片功能（含確認對話框）  
✅ **錯題管理**: 清除所有答錯記錄功能  
✅ **進度追蹤**: 顯示學習進度和答錯題目數量  
✅ **學習統計**: 完成後顯示總卡片數和正確率  
✅ **資料隔離**: 每個用戶擁有獨立的卡片和學習記錄

## 專案結構

### 前端 (Client)
- `client/src/pages/Landing.tsx` - 登入/註冊頁面（未認證用戶）
- `client/src/pages/Home.tsx` - 首頁，顯示卡片數量、開始學習、清除功能
- `client/src/pages/Study.tsx` - 學習頁面，包含卡片翻面、答題和進度追蹤
- `client/src/pages/Import.tsx` - Excel匯入頁面，支援拖放和預覽
- `client/src/components/FlashCard.tsx` - 3D翻轉卡片組件
- `client/src/components/ProgressBar.tsx` - 進度條組件
- `client/src/components/WrongAnswersPanel.tsx` - 答錯題目側邊欄
- `client/src/hooks/useAuth.ts` - 認證狀態管理Hook
- `client/src/lib/authUtils.ts` - 認證輔助函數

### 後端 (Server)
- `server/routes.ts` - API路由定義（所有端點都有認證保護）
- `server/storage.ts` - 資料存取層（所有查詢都按userId隔離）
- `server/replitAuth.ts` - Replit Auth設定和認證中間件
- `server/db.ts` - 資料庫連接設定

### 資料模型 (Shared)
- `shared/schema.ts` - Drizzle ORM資料表定義和類型

## 資料庫架構

### users 表
- `id` (text) - 主鍵，來自Replit Auth的user ID
- `email` (text) - 用戶電子郵件
- `firstName` (text) - 用戶名字
- `lastName` (text, nullable) - 用戶姓氏
- `profilePictureUrl` (text, nullable) - 頭像URL
- `createdAt` (timestamp) - 創建時間
- `updatedAt` (timestamp) - 更新時間

### flashcards 表
- `id` (varchar UUID) - 主鍵
- `word` (text) - 單字/問題
- `answer` (text) - 答案/翻譯
- `userId` (text) - 外鍵，關聯到users.id

### wrong_answers 表
- `id` (varchar UUID) - 主鍵
- `flashcardId` (varchar) - 外鍵，關聯到flashcards.id
- `userId` (text) - 外鍵，關聯到users.id
- `markedAt` (timestamp) - 標記時間

### sessions 表
- PostgreSQL session store (由connect-pg-simple管理)

## API端點

所有API端點都受到`isAuthenticated`中間件保護，只能訪問當前用戶的資料。

### 認證
- `GET /auth/login` - Replit OAuth登入流程
- `GET /auth/callback` - OAuth回調處理
- `POST /auth/signup` - Email/密碼註冊
- `POST /auth/signin` - Email/密碼登入
- `GET /api/auth/user` - 獲取當前用戶資訊
- `POST /api/auth/logout` - 登出

### 單字卡
- `GET /api/flashcards` - 獲取當前用戶的所有單字卡
- `POST /api/flashcards/import` - 批次匯入單字卡（自動關聯到當前用戶）
- `DELETE /api/flashcards` - 清除當前用戶的所有單字卡

### 答錯記錄
- `GET /api/wrong-answers` - 獲取當前用戶的所有答錯記錄（包含關聯的單字卡）
- `POST /api/wrong-answers` - 標記一張卡片為答錯（驗證卡片所有權）
- `DELETE /api/wrong-answers` - 清除當前用戶的所有答錯記錄

## 使用說明

### 首次使用
1. 訪問應用程式首頁
2. 選擇登入方式：
   - 使用Email和密碼註冊新帳號
   - 或使用Google/GitHub等OAuth登入
3. 登入後即可開始使用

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
3. 選擇「答對了」、「答錯了」或「跳過」
4. 卡片會自動翻回正面並進入下一張
5. 完成所有卡片後查看統計結果

### 錯題練習模式
1. 從首頁或學習頁面點擊「錯題練習」按鈕
2. 系統會載入所有標記為答錯的卡片
3. 專注練習曾經答錯的題目
4. 完成後查看進步統計

### 卡片管理
- **清除所有卡片**: 從首頁點擊「清除所有卡片」（會顯示確認對話框）
- **清除答錯記錄**: 從首頁或錯題練習頁面清除所有答錯標記

## 技術特色

### 前端
- **React + TypeScript**: 類型安全的組件開發
- **TanStack Query**: 高效的資料獲取和快取管理
- **Framer Motion**: 流暢的3D卡片翻轉動畫
- **Shadcn UI**: 精美的UI組件庫
- **XLSX (SheetJS)**: 前端Excel檔案解析

### 後端
- **Express**: 輕量級Web框架
- **Replit Auth**: OAuth + Email/密碼認證整合
- **Passport.js**: 認證中間件
- **Express Session**: Session管理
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

## 安全性

✅ **多用戶資料隔離**: 所有資料庫查詢都使用`and()`正確組合userId條件  
✅ **認證保護**: 所有API端點都受isAuthenticated中間件保護  
✅ **所有權驗證**: 創建答錯記錄時驗證flashcard屬於當前用戶  
✅ **Session安全**: 使用connect-pg-simple將session儲存在PostgreSQL  
✅ **無跨用戶洩漏**: 所有查詢都正確過濾userId，防止資料外洩

### 關鍵安全修復（2025-11-04）
- 修復`storage.getFlashcard`使用`and()`組合id和userId條件
- 修復`GET /api/wrong-answers`使用`and()`同時過濾wrongAnswers.userId和flashcards.userId
- `POST /api/wrong-answers`已驗證flashcard所有權

## 測試狀態

✅ 所有MVP功能已實作完成  
✅ 多用戶認證流程驗證完成  
✅ 資料隔離經architect審查通過  
✅ 用戶旅程驗證完成（註冊→匯入→學習→答錯記錄→錯題練習）  
✅ 所有API端點正常運作並受保護  
✅ 卡片翻面邏輯正確（答題後自動復位）

## 未來改進建議

1. **間隔重複演算法**: 實作Spaced Repetition System (SRS)
2. **卡片分組**: 支援多個卡片組和分類管理
3. **學習統計圖表**: 視覺化學習進度和成效
4. **多媒體支援**: 在卡片中加入圖片和音效
5. **匯出功能**: 將學習記錄和答錯題目匯出為Excel
6. **社群功能**: 分享卡片組、協作學習

## 已知問題

無重大問題。應用程式運行穩定，所有核心功能正常，安全性已驗證。

## 注意事項

- 每個用戶擁有獨立的卡片和學習記錄，資料完全隔離
- 資料儲存在PostgreSQL資料庫中，不會在重新整理後遺失
- Excel匯入在前端完成解析，無需後端處理檔案上傳
- 卡片會在每次開始學習時重新隨機排序
- 答錯記錄會永久保存直到手動清除
- 所有資料庫查詢都通過storage層，確保一致的用戶隔離
