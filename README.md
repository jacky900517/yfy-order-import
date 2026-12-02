# yfy-order-import：永豐餘訂貨單匯入

把永豐餘每週給的訂貨單 Excel（對方的原始檔，不用先整理）轉成御圃系統可以匯入的檔案。
這是一個給 AI agent（Claude Code、Codex）用的 skill：你把 Excel 交給 agent，它幫你轉好、核對總數，你再到系統按「匯入」。

> 這個 repo 含客戶的品項代碼與我們的品項對應，**請保持私人（private），不要公開**。訂貨單和匯入檔不要 commit 進來。

## 它做什麼

1. 讀對方的訂貨單：每個出貨日、每個太陽日的品項數量（一般、百寶、裸菜）。
2. 核對：每一列的合計＝各門市加總、各太陽日合計＝表上的「零售總數」「百寶總數」、日期和星期對得上。
3. 把對方的項目代碼對到我們系統的品項（`references/item-map.json`）。
4. 全部對得上才產生匯入檔（JSON），並列出核對表給你看。
5. 同時產生一份**整理版 Excel**（一個出貨日一頁、A4 橫式），要紙本作業時直接列印。

它**不會**登入系統、不會直接改訂單。匯入檔要由你在系統的頁面上選取，檢查後自己按保存。

## 安裝（每台電腦做一次）

需要三樣東西：Git、Python、這個 repo。

### 1. 安裝 Git 和 Python

- **Windows**
  - Git：到 <https://git-scm.com/download/win> 下載安裝，一路按下一步即可。
  - Python：到 <https://www.python.org/downloads/> 下載 3.9 以上的版本。安裝時**勾選「Add python.exe to PATH」**。
  - 裝好後開「命令提示字元」或 PowerShell，輸入 `python --version` 和 `git --version`，都有顯示版本就可以。
- **macOS**
  - 打開「終端機」，輸入 `git --version`；沒安裝的話系統會問你要不要裝開發者工具，按安裝。Git 和 Python（`python3`）會一起裝好。

### 2. 把 repo 放進 skill 資料夾

skill 要放在 agent 會讀的資料夾裡，資料夾名稱要是 `yfy-order-import`。

**Claude Code**（Windows 用 PowerShell；macOS 用終端機）：

```bash
git clone git@github.com:jacky900517/yfy-order-import.git ~/.claude/skills/yfy-order-import
```

**Codex**：

```bash
git clone git@github.com:jacky900517/yfy-order-import.git ~/.codex/skills/yfy-order-import
```

- 兩個都用的話，各 clone 一份，或 clone 一份後另一邊做捷徑（symlink）。
- `~` 是你的使用者資料夾：Windows 是 `C:\Users\你的名字`，macOS 是 `/Users/你的名字`。
- 這台電腦的 GitHub 還沒設定 SSH 金鑰時，改用 HTTPS 網址，第一次會跳出視窗請你登入 GitHub：

  ```bash
  git clone https://github.com/jacky900517/yfy-order-import.git ~/.claude/skills/yfy-order-import
  ```

### 3. 安裝 Python 套件

Windows：

```bash
python -m pip install --user -r "%USERPROFILE%\.claude\skills\yfy-order-import\requirements.txt"
```

macOS：

```bash
python3 -m pip install --user -r ~/.claude/skills/yfy-order-import/requirements.txt
```

（只需要 `openpyxl` 這一個套件。沒先裝也沒關係，agent 第一次用的時候會發現並問你要不要裝。）

### 4. 確認裝好了

重新開啟 Claude Code（或 Codex），輸入 `/yfy-order-import`，或直接說「匯入永豐餘訂單」。有看到它開始問你檔案在哪裡，就是裝好了。

## 使用（每週）

1. 把對方給的訂貨單 Excel 存在電腦上（**原始檔**，不要先整理）。
2. 在 Claude Code 裡說「匯入永豐餘訂單」，並告訴它檔案在哪裡（把檔案拖進去，或貼上路徑）。
3. agent 會列出核對表：每個出貨日、每個太陽日的品項與數量，以及和表上總數的比對。請看一下數字對不對。
   - 它問「這是我們的哪個品項？」時，代表訂貨單上出現沒看過的品項，告訴它對應到哪個品項就好，它會記下來。
   - 它說數字對不上時，通常是對方的表本身有問題，照它指出的那幾列去確認。
4. 核對沒問題後，它會在訂貨單旁邊產生兩個檔案：
   - 「原檔名.訂單匯入.json」：給系統匯入用（下一步選這個）。
   - 「原檔名.整理.xlsx」：整理好的訂單表，給人看與列印。每個出貨日一頁：品項｜單品規格｜各太陽日｜合計，下面接百寶（有裸菜時再接裸菜）。
5. 打開系統 → 永豐餘頁 →「訂單」分頁 → 按「匯入訂貨單」→ 選剛剛那個檔。
   頁面會跳到那一週，把數量和太陽日代號填好，狀態是「尚未保存」。
6. 檢查、有換品項就改、勾轉型，最後按保存。

要紙本時，用 Excel 打開「原檔名.整理.xlsx」直接列印就好（版面已經設成 A4 橫式、一天一頁）。
注意：整理版是訂貨單當下的內容，之後在系統訂單頁換品項或改數量**不會**回寫到這份 Excel；
重跑一次 skill 會覆蓋同名的整理版（跑之前先把 Excel 裡開著的那個檔關掉）。

### 不用 agent，自己直接跑也可以

```bash
python ~/.claude/skills/yfy-order-import/scripts/parse_yfy_order.py "訂貨單.xlsx"
```

（macOS 用 `python3`。）螢幕上會印出核對表；成功的話匯入檔與整理版 Excel 寫在訂貨單旁邊。
加 `--out 路徑` 可以指定匯入檔的位置，加 `--print-out 路徑` 可以指定整理版 Excel 的位置。

## 更新（讓每台電腦一致）

品項對照表和解析程式都在這個 repo 裡。某一台電腦加了新的品項對應之後，要同步到其他電腦：

- **有改動的那台**：agent 改完會問你要不要 commit 並 push；或自己執行

  ```bash
  cd ~/.claude/skills/yfy-order-import
  git add -A
  git commit -m "對照表新增品項"
  git push
  ```

- **其他電腦**：

  ```bash
  cd ~/.claude/skills/yfy-order-import
  git pull
  ```

沒有同步的話不會出錯，只是同一個新品項在別台電腦上會再被問一次。

## 資料夾內容

| 檔案 | 用途 |
|---|---|
| `SKILL.md` | 給 agent 看的操作說明 |
| `scripts/parse_yfy_order.py` | 解析程式（只讀 Excel，不連資料庫） |
| `scripts/print_sheet.py` | 把解析結果寫成整理版 Excel（列印用） |
| `references/item-map.json` | 對方的項目代碼／品名 → 我們的品項 |
| `references/format-notes.md` | 目前認得的訂貨單格式、遇過的變化 |
| `references/import-format.md` | 匯入檔的格式 |
| `tests/test_parse_yfy_order.py` | 解析程式的測試 |
| `requirements.txt` | 需要的 Python 套件 |

## 品項對照表要注意的事

- `itemId` 是系統「品項主檔」的編號，`variant` 是系統「通路價格 → 這個通路的品名」裡細分的編號（例如羽衣：1 捲葉、2 恐龍葉）。
  這些編號要和系統一致，不能自己編。
- 只加確認過的對應。對照表對錯品項，訂單就會填到錯的品項上。
- 系統匯入時會再檢查一次：品項或細分的編號不存在，整份不會匯入。

## 常見狀況

| 狀況 | 怎麼處理 |
|---|---|
| 「這看起來是整理過的檔案」 | 給它對方的原始檔，不要用自己整理過的版本 |
| 「有 N 格公式沒有計算結果」 | 用 Excel 打開那個檔案、另存新檔，再試一次 |
| 「日期和星期對不上」 | 檔名要有民國年（例如 `115Y`），或確認表上的日期、星期有沒有打錯 |
| 「百寶的太陽日 #37 不在這一天的太陽日裡」 | 對方的百寶表頭代號沒改到，告訴 agent 百寶兩欄各是哪個太陽日 |
| `ModuleNotFoundError: No module named 'openpyxl'` | 還沒裝套件，照「安裝」第 3 步 |
| Windows 上 `python` 找不到 | 重新安裝 Python 並勾選「Add python.exe to PATH」，或改用 `py -3` |
| 對方改了表格格式，解析不出來 | 請 agent 依 `SKILL.md` 的「格式改了」調整解析程式，測試通過後 commit、push |

## 開發

```bash
python -m unittest discover -s tests -p "test_*.py"
```

改解析程式時不要放寬核對（合計＝各門市加總、各太陽日合計＝表上總數）；那些檢查是用來抓解析錯誤的。
