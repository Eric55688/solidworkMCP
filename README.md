# SOLIDWORKS MCP 伺服器（VS Code 用）

讓 Claude 或 VS Code Copilot 用一般中文指令操作 SOLIDWORKS（1.2.0 起也有不用 VS Code 的獨立操作介面，見「三之一」）：畫草圖、伸長、旋轉、除料、圓角、倒角、薄殼、鑽孔、陣列、鏡射、改尺寸、存檔或匯出 STEP/STL。

目前版本：**1.3.0**（看版本：叫 AI「檢查更新」，或執行 `update.bat`）

**1.3.0 修正重點**：`reverse=True` 現在真的是反轉伸長/除料方向（舊版會變成「切輪廓外側」）；角度尺寸正確顯示為度、整數尺寸（例如陣列數量）不再被當成 mm；指令失敗時只撤回這個指令建立的草圖與特徵；改尺寸失敗會自動改回原值；矩形與圓會自帶可修改的驅動尺寸；VS Code、操作介面與介面裡的 AI 共用一把鎖，不會同時改模型。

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

- **左：特徵樹與尺寸**。尺寸數字**點兩下**就能直接改，按 Enter 套用並重建。長度顯示 mm、角度顯示 °、整數尺寸（例如陣列數量）只顯示數字；單位由伺服器依 SOLIDWORKS 回報的尺寸類型判斷。改了之後重建失敗會自動改回原值。如果出現紅色「建模已停止」橫幅，代表之前有一次自動復原沒成功，請先在 SOLIDWORKS 檢查模型，確認沒問題後在「工具表單」執行 `resume_modeling`。
- **中：模型畫面**。「SOLIDWORKS 畫面」是 SOLIDWORKS 視窗目前的截圖，每次操作後、以及每 4 秒自動更新（在 SOLIDWORKS 或 VS Code 裡改模型，這邊也會跟著變）；上方按鈕可切換等角/前/上/右視角。「3D 預覽」會匯出 STL，可以用滑鼠旋轉、縮放（第一次要連網下載 three.js）。
- **右：下指令**。
  - 「AI 指令」：跟在 VS Code 裡一樣直接用中文講，例如「把四條垂直邊做 R5 圓角」，會顯示 Claude 呼叫了哪些工具和結果，畫面跟著更新。執行中可以按「■ 停止」。
  - 「工具表單」：不用 AI，選一個工具、填參數、按執行。
- 上方按鈕：連線、新零件、開啟、存檔/匯出、復原、重建、設定。

**AI 指令用的是你電腦上已登入的 Claude Code**（跟 VS Code 擴充功能同一個 `claude`），用你原本的 Claude 方案，**不需要 API 金鑰**。只要在終端機輸入 `claude` 能正常開啟就可以。如果你只裝了 VS Code 的 Claude Code 擴充功能、終端機找不到 `claude`，請依 [Claude Code 安裝說明](https://code.claude.com/docs/en/setup) 安裝命令列版本並登入一次。「⚙ 設定」可以選模型（預設 / Opus / Sonnet）。「新對話」會讓 Claude 忘記之前的對話，模型不會被改動。

介面和 VS Code 的 MCP 用的是同一套工具，可以同時開，操作的是同一個 SOLIDWORKS 視窗。三個入口（VS Code 的 MCP、介面的工具表單、介面的 AI 指令）共用同一把「跨程式的鎖」：一個工具從頭到尾（例如鑽沉頭孔的「選面→畫草圖→除料→再畫草圖→再除料」）做完，另一邊才會開始；別人正在建模時，介面會暫停更新畫面。這把鎖擋不住你在 SOLIDWORKS 視窗裡手動操作，建模指令執行時請不要手動點 SOLIDWORKS。介面只開在本機 (127.0.0.1)，其他電腦連不到。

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
- 「把剛剛那個矩形的寬度改成 120」（矩形草圖會自帶寬度、高度尺寸，中心固定，改寬度不會偏移）
- 「把旋轉角度改成 120 度」、「把陣列數量改成 6 個」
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
| `sketch_rectangle` | 中心矩形草圖，自帶「寬度」「高度」驅動尺寸、中心固定 |
| `sketch_circle` / `sketch_circles` | 單一圓 / 多個同尺寸圓（孔位），自帶「直徑」驅動尺寸、圓心固定；多個圓會加「相等」拘束 |
| `sketch_polygon` | 任意封閉折線輪廓（L 形、T 形…） |
| `sketch_profile` | 一張草圖混合直線、中心線、圓弧、圓、矩形、橢圓、槽口、折線 |
| `sketch_slot` / `sketch_ellipse` | 直槽口（腰形孔）/ 橢圓 |
| `extrude` | 伸長填料（可反向、兩側對稱、拔模角） |
| `cut_extrude` | 伸長除料（指定深度或完全貫穿，可反向；只切輪廓內側） |
| `extrude_thin` | 薄件伸長（開放或封閉輪廓 + 壁厚） |
| `revolve` | 旋轉填料 / 旋轉除料（草圖需含一條中心線） |
| `fillet` / `chamfer` | 圓角 / 倒角（邊上的點、條件篩選或編號選邊） |
| `list_edges` | 列出模型的邊（編號、座標、長度、直徑） |
| `shell` | 薄殼（可指定開口面） |
| `hole` | 鑽孔：貫穿/指定深度、沉頭孔、錐坑，可一次多個孔位；參數先檢查，任何一步失敗整個撤回 |
| `linear_pattern` / `circular_pattern` | 直線陣列（可雙方向）/ 環狀陣列 |
| `mirror` | 鏡射特徵或整個實體 |
| `get_model_info` | 特徵樹、所有尺寸、包絡範圍 |
| `set_dimension` | 修改尺寸並重建：長度用 mm、角度用度、整數尺寸用整數（自動判斷）；失敗自動改回原值 |
| `save_part` | 存檔或匯出（.sldprt/.step/.stl/.igs/.x_t…） |
| `undo` / `rebuild_and_zoom` | 復原 / 重建並縮放（建模指令失敗時伺服器已自動撤回，不用再 undo） |
| `resume_modeling` | 解除「建模已停止」狀態（只有使用者確認模型後才用；AI 不會自己呼叫） |
| `run_macro` | 執行你現有的 VBA 巨集 (.swp) |
| `check_update` / `update_server` | 檢查 / 更新到 GitHub 最新版 |

座標說明：前基準面草圖的 X/Y 等於模型 X/Y；上基準面草圖 X = 模型 X、草圖 Y = 模型 −Z；右基準面草圖 X = 模型 −Z、草圖 Y = 模型 Y。基準面是依特徵樹順序抓的，所以中文版、英文版 SOLIDWORKS 都能用。

## 七、常見問題

- **`pywintypes.com_error` / 找不到 SldWorks.Application**：SOLIDWORKS 沒裝好或版本註冊有問題，先手動開一次 SOLIDWORKS。
- **伸長或除料失敗**：草圖必須是封閉輪廓；除料方向錯了可以叫它用 `reverse=True` 再試。`reverse=True` 是反轉伸長/除料的方向（1.3.0 起；舊版會誤變成「切掉輪廓外側」）。
- **指令失敗後模型會怎樣**：每個建模指令執行前會記下特徵樹，失敗時只刪除這個指令新建立的草圖與特徵（依名稱比對，不用 undo 猜步數），原有模型不動；結果會在回覆裡寫明「已撤回…」。參數明顯錯誤（例如沉頭孔沒給深度、沉頭直徑小於孔徑、座標不是數字）會在動模型之前就拒絕。
- **出現「建模已停止」**：自動復原或改尺寸後的還原沒有成功，模型狀態不確定，所以之後的建模與存檔指令都會被拒絕（讀資料仍可用）。請在 SOLIDWORKS 檢查模型（必要時手動復原或重新開檔），確認後叫它「解除停止狀態」或在介面工具表單執行 `resume_modeling`。
- **出現「另一個程式正在操作 SOLIDWORKS」**：VS Code 的 MCP、介面或介面裡的 AI 有一邊正在建模，等它做完再試（最多等 120 秒）。
- **SOLIDWORKS 正在編輯草圖時下指令被拒絕**：伺服器不會自己去退出你手動打開的草圖，請先在 SOLIDWORKS 退出草圖。
- **多個指令之間被別人插隊**：鎖只保護「單一工具」從頭到尾。畫草圖和伸長是兩個工具，所以 AI 會把草圖工具回傳的名稱傳給 `sketch_name`，不靠「最後一個草圖」去猜。
- **矩形改寬度後位置不對 / 草圖不是完全定義**：矩形中心與圓心是用「固定」拘束定位的，回覆裡會寫出草圖狀態；若不是「完全定義」，請把回覆貼給我。
- **找不到預設範本**：到 SOLIDWORKS「選項 > 系統選項 > 預設範本」設定零件範本，或在指令裡提供 `.prtdot` 的路徑。
- **陣列方向反了**：叫它加 `reverse=True`。`x/y/z` 方向會自動建立名為 `MCP_Axis_X/Y/Z` 的參考軸。
- **鑽孔方向不對**：叫它加 `reverse=True` 再試。`hole` 是用草圖 + 除料做的，不是 Hole Wizard 特徵。
- **更新失敗（pip 錯誤）**：伺服器執行中時套件檔被鎖住，關掉 VS Code 和 `ui.bat` 的視窗後雙擊 `update.bat`。
- **介面打不開 / 連接埠被占用**：`ui.bat` 可能已經開著了，直接到瀏覽器開 `http://127.0.0.1:8765`；或用 `ui.bat --port 8800` 換一個連接埠。
- **介面畫面是空白或舊的**：按「↻ 更新畫面」；SOLIDWORKS 視窗被最小化時截圖可能是空白，把它還原即可（不用在最上層）。
- **想加新功能**（組合件、工程圖、掃出、疊層拉伸…）：在 `server.py` 仿照現有工具加一個 `@com_tool` 函式即可，或直接跟我說要什麼功能。

## 八、測試

測試分兩種，結果要分開看：

**1. 模擬測試（不需要 SOLIDWORKS，任何電腦都能跑）**

```powershell
.venv\Scripts\python.exe -m unittest discover -s tests -v
```

用假的 SOLIDWORKS 物件（`tests/fake_sw.py`）檢查程式邏輯：伸長/除料/鑽孔傳給 API 的反向參數位置、尺寸類型換算（長度 0、角度 1、整數 2）、參數檢查、草圖失敗退出、只撤回本次特徵、改尺寸失敗還原、停止狀態、共用鎖、操作中切換文件。它只證明程式照設計呼叫 API，不證明 SOLIDWORKS 實際做出的幾何正確。

**2. SOLIDWORKS 實機驗收（Windows + SOLIDWORKS）**

```powershell
.venv\Scripts\python.exe tests\sw_acceptance.py
```

每一項都在新零件裡做，不會動到你開著的檔案，結果寫到 `tests\acceptance_report.txt`。執行時請關掉介面裡的 AI、不要手動操作 SOLIDWORKS。驗收項目：

| 項目 | 怎麼判斷 |
|---|---|
| 正向 / 反向伸長 | 包絡範圍分別是 z 0→20 與 z −20→0 |
| 正向 / 反向除料 | 正向只挖掉圓柱體積；反向不會變成切掉圓外的板子；在頂面上正反兩個方向結果不同 |
| 90° 角度顯示與修改 | 旋轉 90° 的角度尺寸顯示 90°，改成 120° 後讀回 120° |
| 故意給錯草圖 / 沉頭孔參數 | 錯誤在動模型前被拒絕；沉頭第二步失敗時連第一個孔一起撤回，特徵與體積和之前相同 |
| 尺寸修改造成重建失敗 | 圓角改成 R100 失敗後，尺寸與體積都回到原值 |
| 驅動尺寸 | 矩形完全定義，寬度改成 120 後仍以原點為中心 |
| STEP 匯出後重新開啟 | 包絡尺寸與體積和匯出前相同 |
| 板件流程 | README 範例的板件（伸長、四孔、圓角、倒角）全部成功且沒有特徵錯誤 |
