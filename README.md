# SOLIDWORKS MCP 伺服器（VS Code 用）

讓 Claude 或 VS Code Copilot 用一般中文指令操作 SOLIDWORKS：畫草圖、伸長、除料、圓角、改尺寸、存檔或匯出 STEP/STL。

> ⚠️ 這份程式是在沒有 SOLIDWORKS 的環境寫的，**還沒在真的 SOLIDWORKS 上測試過**。工具清單和 MCP 連線都檢查過了，但 COM 呼叫要等你第一次實際跑起來才知道。遇到錯誤時，請把錯誤訊息貼回來，我再幫你修。

## 一、需要準備

- Windows，並已安裝、授權 SOLIDWORKS（2018 以後的版本都可以）
- Python 3.10 以上（[python.org](https://www.python.org/downloads/) 安裝時記得勾選 *Add to PATH*）
- VS Code，再加上以下其中一種：
  - **Claude Code 擴充功能**（推薦），或
  - **GitHub Copilot Chat**（Agent 模式支援 MCP）

## 二、安裝

1. 把整個 `solidworks-mcp` 資料夾放到電腦上，例如 `C:\Users\你\Documents\solidworks-mcp`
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

## 四、可以下的指令（範例）

直接用中文講就可以：

- 「建一個新零件，在前基準面畫 100×60 的矩形，伸長 20mm」
- 「在 z=20 的頂面四個角各打一個直徑 8mm 的貫穿孔，孔中心離邊 10mm」
- 「把四條垂直邊做 R5 圓角」
- 「列出目前模型的所有尺寸，把厚度改成 25mm」
- 「存成 C:/CAD/block.sldprt，再匯出一份 STEP」

小技巧：
- 長度一律是 **mm**。
- 要在模型的某一面上畫草圖，告訴它面上的一個點（例如「在 z=20 的頂面」），它會用 `face_point` 選面。
- 不確定位置時，先叫它「看一下模型資訊」，它會呼叫 `get_model_info` 取得特徵、尺寸和包絡範圍。

## 五、目前支援的工具

| 工具 | 功能 |
|---|---|
| `connect` | 連線/啟動 SOLIDWORKS |
| `new_part` / `open_document` | 新零件 / 開啟檔案 |
| `sketch_rectangle` | 中心矩形草圖 |
| `sketch_circle` / `sketch_circles` | 單一圓 / 多個同尺寸圓（孔位） |
| `sketch_polygon` | 任意封閉折線輪廓（L 形、T 形…） |
| `extrude` | 伸長填料（可兩側對稱、拔模角） |
| `cut_extrude` | 伸長除料（指定深度或完全貫穿） |
| `fillet` | 圓角（用邊上的點選邊） |
| `get_model_info` | 特徵樹、所有尺寸、包絡範圍 |
| `set_dimension` | 修改尺寸並重建 |
| `save_part` | 存檔或匯出（.sldprt/.step/.stl/.igs/.x_t…） |
| `undo` / `rebuild_and_zoom` | 復原 / 重建並縮放 |
| `run_macro` | 執行你現有的 VBA 巨集 (.swp) |

座標說明：前基準面草圖的 X/Y 等於模型 X/Y；上基準面草圖 X = 模型 X、草圖 Y = 模型 −Z；右基準面草圖 X = 模型 −Z、草圖 Y = 模型 Y。基準面是依特徵樹順序抓的，所以中文版、英文版 SOLIDWORKS 都能用。

## 六、常見問題

- **`pywintypes.com_error` / 找不到 SldWorks.Application**：SOLIDWORKS 沒裝好或版本註冊有問題，先手動開一次 SOLIDWORKS。
- **伸長或除料失敗**：草圖必須是封閉輪廓；除料方向錯了可以叫它用 `reverse=True` 再試。
- **找不到預設範本**：到 SOLIDWORKS「選項 > 系統選項 > 預設範本」設定零件範本，或在指令裡提供 `.prtdot` 的路徑。
- **想加新功能**（旋轉、陣列、組合件、工程圖…）：在 `server.py` 仿照現有工具加一個 `@com_tool` 函式即可，或直接跟我說要什麼功能。
