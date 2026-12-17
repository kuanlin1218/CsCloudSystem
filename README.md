# 詮栩 CNC 雲端系統

單人使用的 CNC 雲端管理工具，整合加工管理、庫存管理與 Excel 完整備份／還原。採用 React、TypeScript、Vite 與 Supabase，透過 GitHub Pages 部署。管理員可讀寫，訪客唯讀。

## 專案文件

所有經常更新的說明文件集中於 [`docs/`](docs/)；根目錄保留此入口及 AI 共用規則。

| 文件 | 用途 |
|---|---|
| [AGENTS.md](AGENTS.md) | AI 共用開發規則與驗證流程 |
| [系統操作手冊](docs/系統操作手冊.md) | 完整操作、安裝、Supabase 與部署說明 |
| [PROJECT.md](docs/PROJECT.md) | 系統架構與程式入口 |
| [PROGRESS.md](docs/PROGRESS.md) | 最新進度、待辦與驗證狀態 |
| [CHANGELOG.md](docs/CHANGELOG.md) | 近期修改與測試紀錄 |
| [工作交接紀錄](docs/工作交接紀錄.md) | 歷史交接與決策 |
| [專案修改紀錄](docs/專案修改紀錄.txt) | 完整歷史修改時間軸 |
| [新對話接續指令](docs/新對話接續指令.txt) | 新對話共用指令 |

接續開發時先讀取 `AGENTS.md` 與 `docs/PROGRESS.md`，再依需求查閱其他文件。各 npm 指令仍在專案根目錄執行。
