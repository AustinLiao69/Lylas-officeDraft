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
✅ **錯題練習**: 專門的錯誤題型練習模式（/study?mode=wrong）  
✅ **智能錯題清除**: 在錯題練習中答對時自動移除該錯題記錄  
✅ **Excel批次匯入**: 上傳Excel檔案批次匯入單字和答案（支援大檔案，限制10MB）  
✅ **卡片組（Deck）系統**: 將卡片組織成不同的集合（如日語單字、英語片語等）  
✅ **按卡片組學習**: 可選擇特定卡片組進行獨立學習  
✅ **卡片組管理**: 創建、查看、刪除卡片組  
✅ **卡片管理**: 清除所有卡片功能（含確認對話框）  
✅ **錯題管理**: 清除所有答錯記錄功能  
✅ **進度追蹤**: 顯示學習進度和答錯題目數量  
✅ **學習統計**: 完成後顯示總卡片數和正確率  
✅ **資料隔離**: 每個用戶擁有獨立的卡片、卡片組和學習記錄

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

### decks 表 (新增 2025-11-04)
- `id` (varchar UUID) - 主鍵
- `userId` (text) - 外鍵，關聯到users.id
- `name` (text) - 卡片組名稱
- `description` (text, nullable) - 卡片組描述
- `createdAt` (timestamp) - 創建時間

### flashcards 表
- `id` (varchar UUID) - 主鍵
- `userId` (text) - 外鍵，關聯到users.id
- `deckId` (varchar, nullable) - 外鍵，關聯到decks.id（可為null以保持向後兼容）
- `word` (text) - 單字/問題
- `answer` (text) - 答案/翻譯
- `createdAt` (timestamp) - 創建時間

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

### 卡片組 (新增 2025-11-04)
- `GET /api/decks` - 獲取當前用戶的所有卡片組
- `POST /api/decks` - 創建新卡片組
- `PATCH /api/decks/:id` - 更新卡片組資訊
- `DELETE /api/decks/:id` - 刪除卡片組（不會刪除關聯的卡片，只會清除deckId）

### 單字卡
- `GET /api/flashcards` - 獲取當前用戶的所有單字卡
- `GET /api/flashcards/deck/:deckId` - 獲取特定卡片組的所有單字卡
- `POST /api/flashcards/import` - 批次匯入單字卡（可指定deckId，自動關聯到當前用戶）
- `DELETE /api/flashcards` - 清除當前用戶的所有單字卡

### 答錯記錄
- `GET /api/wrong-answers` - 獲取當前用戶的所有答錯記錄（包含關聯的單字卡）
- `POST /api/wrong-answers` - 標記一張卡片為答錯（驗證卡片所有權）
- `DELETE /api/wrong-answers/:flashcardId` - 刪除特定錯題記錄（用於答對後自動清除）
- `DELETE /api/wrong-answers` - 清除當前用戶的所有答錯記錄

## 使用說明

### 首次使用
1. 訪問應用程式首頁
2. 選擇登入方式：
   - 使用Email和密碼註冊新帳號
   - 或使用Google/GitHub等OAuth登入
3. 登入後即可開始使用

### 創建和管理卡片組
1. 在匯入頁面，輸入新卡片組名稱（如「日語單字」、「英語片語」）
2. 點擊「創建卡片組」
3. 系統會自動選擇新創建的卡片組
4. 首頁會顯示所有卡片組及其卡片數量

### 匯入單字卡
1. 準備Excel檔案(.xlsx或.xls)，格式如下：
   - 欄位A: 單字/問題
   - 欄位B: 答案/翻譯
   - 第一列可以是標題列（系統會自動識別）
2. 從首頁點擊「匯入卡片」
3. 選擇要匯入到的卡片組（或創建新卡片組）
4. 拖放或選擇Excel檔案（支援最大10MB）
5. 預覽資料後點擊「確認匯入」

### 開始學習
**全部學習**：
1. 從首頁點擊「開始學習」（學習所有卡片）
2. 點擊卡片翻面查看答案
3. 選擇「答對了」、「答錯了」或「跳過」
4. 卡片會自動翻回正面並進入下一張
5. 完成所有卡片後查看統計結果

**按卡片組學習**：
1. 從首頁點擊特定卡片組的「學習」按鈕
2. 只會學習該卡片組的卡片
3. 學習流程與全部學習相同

### 錯題練習模式
1. 從首頁或學習頁面點擊「錯題練習」按鈕
2. 系統會載入所有標記為答錯的卡片
3. 專注練習曾經答錯的題目
4. **答對後會自動清除該錯題記錄**（智能學習）
5. 完成後查看進步統計

### 卡片與卡片組管理
- **刪除卡片組**: 從首頁點擊卡片組的刪除按鈕（卡片不會被刪除，只會清除deckId）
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
✅ **卡片組隔離**: 所有deck操作都正確驗證userId所有權

### 關鍵安全修復（2025-11-04）
- 修復`storage.getFlashcard`使用`and()`組合id和userId條件
- 修復`GET /api/wrong-answers`使用`and()`同時過濾wrongAnswers.userId和flashcards.userId
- `POST /api/wrong-answers`已驗證flashcard所有權
- 所有deck CRUD操作都正確實施userId隔離

## 測試狀態

✅ 所有MVP功能已實作完成  
✅ 卡片組系統完整實現（創建、查看、學習、刪除）  
✅ 按卡片組篩選學習功能正常  
✅ 錯題自動清除功能已實現並通過e2e測試  
✅ 空卡片組顯示友善錯誤訊息  
✅ 多用戶認證流程驗證完成  
✅ 資料隔離經architect審查通過（2次全面審查）  
✅ 用戶旅程驗證完成（註冊→創建卡片組→匯入→按組學習→答錯記錄→錯題練習→自動清除）  
✅ 所有API端點正常運作並受保護  
✅ 卡片翻面邏輯正確（答題後自動復位）  
✅ Excel大檔案匯入支援（10MB limit）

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

- 每個用戶擁有獨立的卡片、卡片組和學習記錄，資料完全隔離
- 資料儲存在PostgreSQL資料庫中，不會在重新整理後遺失
- Excel匯入在前端完成解析，無需後端處理檔案上傳（限制10MB）
- 卡片會在每次開始學習時重新隨機排序
- 錯題記錄在錯題練習中答對時自動清除（智能學習機制）
- 刪除卡片組時，關聯的卡片不會被刪除，只會清除deckId
- 所有資料庫查詢都通過storage層，確保一致的用戶隔離
- 前後端都有詳細的debug日誌（console.log），便於追蹤問題

## 最近更新（2025-11-04）

### 新增功能
1. **卡片組（Deck）系統**
   - 新增decks資料表和完整CRUD API
   - 首頁顯示所有卡片組及卡片數量
   - 匯入頁面可選擇或創建卡片組
   - 支援按卡片組獨立學習

2. **錯題練習改進**
   - 在錯題練習模式中答對時，自動刪除該錯題記錄
   - 新增DELETE /api/wrong-answers/:flashcardId端點
   - 智能學習機制：只保留真正需要練習的題目

3. **用戶體驗優化**
   - 空卡片組顯示友善的錯誤訊息
   - Excel匯入支援大檔案（10MB limit）
   - 改進陣列式Excel解析（使用header:1選項）

### Bug修復
- 修復Excel匯入顯示0張卡片的問題
- 修復按卡片組篩選時的空狀態處理
- 新增完整的錯誤處理和unauthorized檢查
