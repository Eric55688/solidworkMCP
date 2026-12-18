# SOLIDWORKS MCP 伺服器（VS Code 用）

讓 Claude 或 VS Code Copilot 用一般中文指令操作 SOLIDWORKS（1.2.0 起也有不用 VS Code 的獨立操作介面，見「三之一」）：畫草圖、伸長、旋轉、除料、圓角、倒角、薄殼、鑽孔、陣列、鏡射、改尺寸、存檔或匯出 STEP/STL。

目前版本：**1.2.1**（看版本：叫 AI「檢查更新」，或執行 `update.bat`）

> ⚠️ 這份程式（包含 1.1.0 新增的旋轉、倒角、薄殼、鑽孔、陣列、鏡射等功能）是在沒有 SOLIDWORKS 的環境寫的，**還沒在真的 SOLIDWORKS 上測試過**。工具清單和 MCP 連線都檢查過了，但 COM 呼叫要等你第一次實際跑起來才知道。遇到錯誤時，請把錯誤訊息貼回來，我再幫你修。

## 一、需要準備

- Windows，並已安裝、授權 SOLIDWORKS（2018 以後的版本都可以）
- Python 3.10 以上（[python.org](https://www.python.org/downloads/) 安裝時記得勾選 *Add to PATH*）
- VS Code，再加上以下其中一種：
  - **Claude Code 擴充功能**（推薦），或
  - **GitHub Copilot Chat**（Agent 模式支援 MCP）

## 二、安裝

1. 下載程式（二選一）：
   - **推薦**：有裝 Git 的話，`git clone https://github.com/Eric55688/solidworkMCP.git`，之後更新最快
   - 或到 [GitHub](https://github.com/Eric55688/solidworkMCP) 按 **Code > Download ZIP**，解壓縮到例如 `C:\Users\你\Documents\solidworks-mcp`
2. 在資料夾裡雙擊 **`setup.bat`**，它會建立 `.venv` 並安裝 `mcp` 和 `pywin32`
3. 先開啟 SOLIDWORKS（沒開也可以，伺服器會自動啟動它，只是比較慢）

## 三、接到 VS Code

### 方式 A：Claude Code（VS Code 擴充功能或終端機）

在 `solidworks-mcp` 資料夾開啟終端機（PowerShell），執行：

```powershell
claude mcp add solidworks --scope user -- "$PWD\.venv\Scripts\python.exe" "$PWD\server.py"
```

`--scope user` 表示在任何資料夾都能用。之後輸入 `/mcp`，應該會看到 `solidworks` 顯示為 connected。

### 方式 B：VS Code 內建 MCP（Copilot Chat）

資料夾裡已經有 `.vscode/mcp.json`。用 VS Code **開啟 `solidworks-mcp` 資料夾**，打開 `mcp.json` 後點上方的 **Start**，接著在 Copilot Chat 切換到 **Agent** 模式，就能看到 solidworks 的工具。

## 三之一、獨立操作介面（不用 VS Code）

雙擊 **`ui.bat`**，瀏覽器會打開 `http://127.0.0.1:8765`，畫面分三欄：

- **左：特徵樹與尺寸**。尺寸數字**點兩下**就能直接改，按 Enter 套用並重建。
- **中：模型畫面**。「SOLIDWORKS 畫面」是 SOLIDWORKS 視窗目前的截圖，每次操作後、以及每 4 秒自動更新（在 SOLIDWORKS 或 VS Code 裡改模型，這邊也會跟著變）；上方按鈕可切換等角/前/上/右視角。「3D 預覽」會匯出 STL，可以用滑鼠旋轉、縮放（第一次要連網下載 three.js）。
- **右：下指令**。
  - 「AI 指令」：跟在 VS Code 裡一樣直接用中文講，例如「把四條垂直邊做 R5 圓角」，會顯示 Claude 呼叫了哪些工具和結果，畫面跟著更新。執行中可以按「■ 停止」。
  - 「工具表單」：不用 AI，選一個工具、填參數、按執行。
- 上方按鈕：連線、新零件、開啟、存檔/匯出、復原、重建、設定。

**AI 指令用的是你電腦上已登入的 Claude Code**（跟 VS Code 擴充功能同一個 `claude`），用你原本的 Claude 方案，**不需要 API 金鑰**。只要在終端機輸入 `claude` 能正常開啟就可以。如果你只裝了 VS Code 的 Claude Code 擴充功能、終端機找不到 `claude`，請依 [Claude Code 安裝說明](https://code.claude.com/docs/en/setup) 安裝命令列版本並登入一次。「⚙ 設定」可以選模型（預設 / Opus / Sonnet）。「新對話」會讓 Claude 忘記之前的對話，模型不會被改動。

介面和 VS Code 的 MCP 用的是同一套工具，可以同時開，操作的是同一個 SOLIDWORKS 視窗。介面只開在本機 (127.0.0.1)，其他電腦連不到。

## 四、更新到最新版

已經安裝過的人，用下面任一種方式更新，**不用重新安裝**，`.venv` 和你的設定都會保留：

- **在對話裡更新**：跟 AI 說「檢查 SOLIDWORKS MCP 有沒有更新」→ 它會呼叫 `check_update`；說「幫我更新」→ 呼叫 `update_server`。更新完要**重新啟動 MCP 伺服器**（VS Code：`Ctrl+Shift+P` > *Developer: Reload Window*；Claude Code：輸入 `/mcp` 重新連線）。
- **雙擊 `update.bat`**（建議先關掉 VS Code）：會自動下載最新程式並更新套件。
- 每次 `connect` 時也會順便檢查，有新版會提醒。

更新方式：資料夾是用 `git clone` 下載的就執行 `git pull`；用 ZIP 下載的就從 GitHub 下載最新 ZIP 覆蓋程式檔（`.venv`、`.git`、你改過的 `.vscode/mcp.json` 不會被動到）。

> **1.0 版（沒有 `update.bat` 的舊版）使用者**：第一次要手動更新一次。到 GitHub 下載 ZIP，把裡面的檔案覆蓋到原本的資料夾（`.venv` 不用動），之後就能用上面的方式自動更新了。

### 給維護者：發佈新版

1. 改 `server.py` 裡的 `VERSION = "x.y.z"`（一定要調高，使用者端是比對這個數字）
2. 有新增套件就改 `requirements.txt`（更新程式會自動重裝）
3. **同步更新這份 README**（版本號、工具表格、範例、介面說明、常見問題）
4. push 到 GitHub 的 `main` 分支，使用者就能更新了

（這些規則也寫在 `CLAUDE.md`，用 Claude Code 改程式時會自動遵守。）

## 五、可以下的指令（範例）

直接用中文講就可以：

- 「建一個新零件，在前基準面畫 100×60 的矩形，伸長 20mm」
- 「在 z=20 的頂面四個角各打一個直徑 8mm 的貫穿孔，孔中心離邊 10mm」
- 「把四條垂直邊做 R5 圓角」
- 「列出目前模型的所有尺寸，把厚度改成 25mm」
- 「存成 C:/CAD/block.sldprt，再匯出一份 STEP」
- 「把頂面 z=20 的所有邊倒角 C1」
- 「在右基準面畫一個半剖面加中心線，繞 Y 軸旋轉 360 度做一個軸」
- 「把方塊薄殼成 2mm，頂面開口」
- 「在頂面 (20,20) 打一個 M6 沉頭孔：孔 6.6、沉頭 11 深 6.5」
- 「把剛剛那個孔沿 X 方向陣列 4 個，間距 25mm」、「繞 Z 軸環狀陣列 6 個」
- 「把整個零件對右基準面鏡射」

小技巧：
- 長度一律是 **mm**。
- 要在模型的某一面上畫草圖，告訴它面上的一個點（例如「在 z=20 的頂面」），它會用 `face_point` 選面。
- 不確定位置時，先叫它「看一下模型資訊」，它會呼叫 `get_model_info` 取得特徵、尺寸和包絡範圍。
- 圓角/倒角選邊可以直接講條件：「所有垂直邊」(`parallel_z`)、「z=20 那一圈邊」(`z=20`)、「直徑 8 的圓邊」(`circle d=8`)，或先叫它 `list_edges` 列出邊再挑編號。

## 六、目前支援的工具

| 工具 | 功能 |
|---|---|
| `connect` | 連線/啟動 SOLIDWORKS |
| `new_part` / `open_document` | 新零件 / 開啟檔案 |
| `sketch_rectangle` | 中心矩形草圖 |
| `sketch_circle` / `sketch_circles` | 單一圓 / 多個同尺寸圓（孔位） |
| `sketch_polygon` | 任意封閉折線輪廓（L 形、T 形…） |
| `sketch_profile` | 一張草圖混合直線、中心線、圓弧、圓、矩形、橢圓、槽口、折線 |
| `sketch_slot` / `sketch_ellipse` | 直槽口（腰形孔）/ 橢圓 |
| `extrude` | 伸長填料（可兩側對稱、拔模角） |
| `cut_extrude` | 伸長除料（指定深度或完全貫穿） |
| `extrude_thin` | 薄件伸長（開放或封閉輪廓 + 壁厚） |
| `revolve` | 旋轉填料 / 旋轉除料（草圖需含一條中心線） |
| `fillet` / `chamfer` | 圓角 / 倒角（邊上的點、條件篩選或編號選邊） |
| `list_edges` | 列出模型的邊（編號、座標、長度、直徑） |
| `shell` | 薄殼（可指定開口面） |
| `hole` | 鑽孔：貫穿/指定深度、沉頭孔、錐坑，可一次多個孔位 |
| `linear_pattern` / `circular_pattern` | 直線陣列（可雙方向）/ 環狀陣列 |
| `mirror` | 鏡射特徵或整個實體 |
| `get_model_info` | 特徵樹、所有尺寸、包絡範圍 |
| `set_dimension` | 修改尺寸並重建 |
| `save_part` | 存檔或匯出（.sldprt/.step/.stl/.igs/.x_t…） |
| `undo` / `rebuild_and_zoom` | 復原 / 重建並縮放 |
| `run_macro` | 執行你現有的 VBA 巨集 (.swp) |
| `check_update` / `update_server` | 檢查 / 更新到 GitHub 最新版 |

座標說明：前基準面草圖的 X/Y 等於模型 X/Y；上基準面草圖 X = 模型 X、草圖 Y = 模型 −Z；右基準面草圖 X = 模型 −Z、草圖 Y = 模型 Y。基準面是依特徵樹順序抓的，所以中文版、英文版 SOLIDWORKS 都能用。

## 七、常見問題

- **`pywintypes.com_error` / 找不到 SldWorks.Application**：SOLIDWORKS 沒裝好或版本註冊有問題，先手動開一次 SOLIDWORKS。
- **伸長或除料失敗**：草圖必須是封閉輪廓；除料方向錯了可以叫它用 `reverse=True` 再試。
- **找不到預設範本**：到 SOLIDWORKS「選項 > 系統選項 > 預設範本」設定零件範本，或在指令裡提供 `.prtdot` 的路徑。
- **陣列方向反了**：叫它加 `reverse=True`。`x/y/z` 方向會自動建立名為 `MCP_Axis_X/Y/Z` 的參考軸。
- **鑽孔方向不對**：叫它加 `reverse=True` 再試。`hole` 是用草圖 + 除料做的，不是 Hole Wizard 特徵。
- **更新失敗（pip 錯誤）**：伺服器執行中時套件檔被鎖住，關掉 VS Code 和 `ui.bat` 的視窗後雙擊 `update.bat`。
- **介面打不開 / 連接埠被占用**：`ui.bat` 可能已經開著了，直接到瀏覽器開 `http://127.0.0.1:8765`；或用 `ui.bat --port 8800` 換一個連接埠。
- **介面畫面是空白或舊的**：按「↻ 更新畫面」；SOLIDWORKS 視窗被最小化時截圖可能是空白，把它還原即可（不用在最上層）。
- **想加新功能**（組合件、工程圖、掃出、疊層拉伸…）：在 `server.py` 仿照現有工具加一個 `@com_tool` 函式即可，或直接跟我說要什麼功能。
