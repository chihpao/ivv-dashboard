# AGENTS.md — ivv-dashboard

> 繼承上層 [../AGENTS.md](../AGENTS.md) 的繁體中文、誠實與安全原則；本檔補充本專案專屬邊界。

## 專案快照
- 名稱：IVV Dashboard（月度資料儀表板）
- 技術棧：React 19、TypeScript、Vite、Recharts、TanStack React Query、PapaParse、Day.js、html2canvas
- 部署與狀態：GitHub Pages `https://chihpao.github.io/ivv-dashboard/`（`../PROJECTS.md` 標記為暫留維護來源）

## 核心目錄與入口
- `src/`：React 儀表板元件、圖表與 CSV 解析／資料查詢邏輯
- `public/`：靜態資源
- `vite.config.ts`：Vite 設定（本機 dev 與 preview 固定 port `5175`、`strictPort: true`）

## 常用指令（從 `package.json` 讀取，未於本輪實跑）
```powershell
npm install
npm run dev       # vite（預設 port 5175）
npm run build     # tsc -b && vite build
npm run lint      # eslint .
npm run preview   # vite preview（port 5175）
```

## 開發與修改邊界
- **暫留維護來源**：維持現有資料解析與圖表呈現，未經要求不做無關架構改動。
- **建置檢查**：修改 TypeScript 程式碼後，確認 `tsc -b && vite build` 與 `eslint .` 通過再回報完成。

## 上層同步提醒
- 若更新資料來源、重新發布 GitHub Pages 或決定封存，同步更新 `../PROJECTS.md`。
