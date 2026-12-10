# 極域提交檢查工具（Mythware Submission Checker）

一個給老師用的桌面工具：掃描極域電子教室收集到的作業資料夾，對照機器清單，即時顯示誰已交、誰未交、哪些檔案格式錯誤，並可通知老師檢查異常檔名。

- **版本：** v3.3
- **平台：** Windows 10 / 11（單一 exe，免安裝）
- **介面：** 繁體中文／英文，可即時切換

---

## 功能特色

- **繳交檢查**：掃描提交資料夾，自動比對機器清單，分出「已交／未交／格式錯誤」三類
- **統計卡**：頂部即時顯示應交、已交、未交、格式錯誤、提交率
- **頂部 banner**：直接列出未交機器名稱；全部交齊顯示「全部已交 ✓」
- **異常通知**：發現無法識別的檔名時彈窗通知老師，可選播放提示音
- **格式檢查**：可限定接受的副檔名（Word／Excel／PPT／PDF／圖片／壓縮／TXT 或自訂）
- **自動刷新**：可設定間隔秒數，資料夾內容有變動才重新檢查
- **考試計時模式**：老師可啟用考試模式並設定時長（1–300 分鐘），標題列顯示紅色倒數，時間到自動提醒；考試模式下強制靜音，避免干擾
- **機器名稱產生器**：可選 A–Z 字母＋數字範圍一次產生清單（如 A01–A30），亦可手動輸入或從檔案載入
- **雙語介面**：標題列下拉即時切換中文／英文，所有文字、報告、CSV 表頭同步切換
- **統計報告**：分頁顯示完整明細，可一鍵匯出 CSV
- **自動更新**：支援 GitHub／網址／本機資料夾三種更新來源，啟動時可選擇是否更新
- **啟動即全視窗**：打開就是最大化，左右固定 3:7 比例，視窗縮放時自動重排

---

## 快速開始

1. 雙擊 `Mythware_Submission_Checker.exe` 啟動（程式會自動最大化）
2. 在左側「① 提交資料夾」按 **選擇資料夾**，挑選極域收集作業的資料夾
   - 路徑欄是唯讀的，只能透過按鈕選擇，不能直接輸入
3. 在「② 機器清單」輸入期望收到的機器名稱，**每行一個**，例如：
   ```
   A01
   A02
   A03
   ```
   也可以按「載入檔案」從 txt 讀入清單
4. 按左下角 **▶ 檢查誰沒交** 開始檢查
5. 右側查看統計卡與分頁結果；需要存檔時按 **匯出 CSV**

> 設定會自動儲存到 exe 同目錄的 `submission_checker_settings.json`，下次開啟沿用。

---

## 檔案命名規則

程式靠檔名判斷是哪台機器交的。正確格式：

```
***(機器名稱)_檔案名稱.副檔名
```

範例：

| 檔名                  | 識别的機器 |
| ------------------- | ----- |
| `***(A01)_作業.docx`  | A01   |
| `xxx(PC02)_報告.pptx` | PC02  |
| `(PC03)_test.txt`   | PC03  |

規則說明：

- 括號可以是中文 `（）` 或英文 `()`，程式會優先取括號內文字作為機器名稱
- 若沒有括號，則以底線 `_` 前的文字（去掉開頭的 `*` 和空白）作為機器名稱
- 檔名符合格式但機器名稱不在清單中，或完全無法識別 → 歸入「無法識別檔案」
- 機器名稱正確但副檔名不在允許清單 → 歸入「格式錯誤」

若勾選「發現無法識別檔案時通知老師」，檢查完成後會彈窗列出最多 12 個異常檔名並引導到統計報告查看完整清單。

---

## 介面說明

### 左側控制台（可捲動，約佔 30% 寬）

| 卡片      | 用途                         |
| ------- | -------------------------- |
| ① 提交資料夾 | 選擇作業資料夾（唯讀路径欄＋選擇按鈕）        |
| ② 機器清單  | 輸入期望收到的機器名稱，每行一個；或用 A–Z＋數字範圍一次產生 |
| ③ 格式檢查  | 開關格式檢查、快速選擇常用副檔名、自訂允許清單    |
| ④ 自動刷新  | 開關自動刷新、設定間隔秒數、異常通知與提示音     |
| ⑤ 考試計時  | 開關考試模式（強制靜音）、設定時長、開始／停止計時 |
| ⑥ 軟件更新  | 選擇更新來源（GitHub／網址／資料夾）並檢查更新 |

底部固定三個按鈕：**檢查誰沒交**、**匯出 CSV**、**儲存設定**（不隨控制台捲動）。

### 右側結果區（約佔 70% 寬）

頂部五張統計卡：應交／已交／未交／格式錯誤／提交率。

四個分頁：

1. **統計報告** — 統計摘要、未交清單、格式錯誤明細、無法識別檔案
2. **未提交** — 列出未交機器
3. **格式錯誤** — 列出檔名對但格式不對的檔案
4. **已提交** — 列出每台機器交了哪些檔案

表格的颜色：未交紅色、格式錯誤橙色、已交綠色。

---

## 語言切換

標題列右上角有「語言 / Language」下拉：

- 選 **中文** → 繁體中文介面（預設）
- 選 **English** → 英文介面

切換即時生效，不用重開程式；已選資料夾、機器清單、檢查結果都會保留，若自動刷新開著也會自動接回。選擇會存入設定檔，下次開啟沿用。

翻譯對照表在 `src/i18n.py`，要改翻譯或加第三種語言都在這裡。

---

## 設定檔

exe 同目錄的 `submission_checker_settings.json`：

```json
{
  "folder": "",
  "machines": "",
  "check_format": true,
  "allowed_exts": ".docx,.doc",
  "update_source": "https://github.com/ronaldkaden0709/Mythware_Submission_Checker",
  "update_mode": "github",
  "auto_check_update": true,
  "alert_unknown": true,
  "sound_alert": false,
  "language": "zh",
  "exam_mode": false,
  "exam_minutes": 60,
  "machine_letter": "A",
  "machine_range_start": 1,
  "machine_range_end": 30
}
```

| 欄位                  | 說明                      | 預設           |
| ------------------- | ----------------------- | ------------ |
| `folder`            | 提交資料夾路徑                 | 空            |
| `machines`          | 機器清單（換行分隔）              | 空            |
| `check_format`      | 是否檢查副檔名                 | `true`       |
| `allowed_exts`      | 允許的副檔名，逗號分隔             | `.docx,.doc` |
| `update_source`     | 更新來源                    | 專案 GitHub 網址 |
| `update_mode`       | `github`／`url`／`folder` | `github`     |
| `auto_check_update` | 啟動時檢查更新並詢問              | `true`       |
| `alert_unknown`     | 無法識別檔案時通知老師             | `true`       |
| `sound_alert`       | 通知時播放提示音                | `false`      |
| `language`          | `zh`／`en`               | `zh`         |
| `exam_mode`         | 考試模式（強制靜音、顯示倒數）        | `false`      |
| `exam_minutes`      | 考試時長（分鐘）                | `60`         |
| `machine_letter`    | 產生器的字母（A–Z）             | `A`          |
| `machine_range_start` | 產生器數字起始               | `1`          |
| `machine_range_end` | 產生器數字結束                 | `30`         |

提示音是內嵌在 exe 裡的 `src/alert.mp3`（約 2.7 秒語音），不用另外帶音效檔。

---

## 自動更新

「⑥ 軟件更新」支援三種來源：

- **GitHub**：填 `用戶名/倉庫名`（例如 `ronaldkaden0709/Mythware_Submission_Checker`），程式會抓最新 release
- **網址**：填 `version.txt` 的完整網址，內容第一行是版本號，第二行是 exe 下載網址
- **資料夾**：選擇本機資料夾，裡面要有 `version.txt` 與新版 exe

啟動時若 `auto_check_update` 為 `true`，背景檢查到新版本才會彈窗問是否更新，可選「否」略過，之後仍可手動更新。檢查失敗不會打擾使用者。

> v3.3 已推送到 [GitHub Release](https://github.com/ronaldkaden0709/Mythware_Submission_Checker/releases/tag/v3.3)，程式內「檢查更新」可抓到新版。



---

## 開發與建置

原始碼：

- `src/mythware_checker.py` — 主程式（掃描、介面、更新、匯出）
- `src/i18n.py` — 中英翻譯對照
- `src/alert.mp3` — 內嵌提示音

建置環境：Python 3.8 + PyInstaller 3.6（系統 Python 位於 `C:\Program Files\python`）。

```bash
pyinstaller --onefile --noconsole \
  --name Mythware_Submission_Checker \
  --add-data "C:/absolute/path/to/src/alert.mp3;." \
  src/mythware_checker.py
```

注意：

- `--add-data` 配合 `--specpath` 時必須用**絕對路徑**
- 避免用 `--clean` 或覆蓋既有 dist exe（沙箱 safe-delete 可能報錯）；改用新的 `dist_vN`／`build_vN`／`spec_vN` 目錄
- 打包後務必檢查 exe 時間戳並實際啟動截圖，確認改動生效

詳細變更記錄見 [`CHANGELOG.md`](CHANGELOG.md)。
