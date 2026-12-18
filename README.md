# 出納憑證黏存單產製系統

南投縣草屯地政事務所「收入（支出）憑證黏存單」桌面產製程式（Python + customtkinter 現代化介面），
比照地政公文報表產製系統（land-report-generator）維護方式：分支開發、CHANGELOG 紀錄、程式內檢查更新。

## 功能
- 表單項目選單：內建憑證黏存單＋出納 11 種項目分類（五日縣庫繳款書、公保費、其他收入納庫、健保、執行業務所得扣繳稅額、勞保、勞退提繳、補充保費、獎金/津貼/補助費、薪資所得扣繳稅額、舊制勞退），每種帶年月型用途格式，選了依起迄日期欄位自動組好（如「115年12月公保費」、五日縣庫繳款書帶日期區間）；分類可自行新增/修改/刪除（「＋新增分類」/「修改分類」/「刪除」，內建 11 種也可改），另有「還原預設分類」
- 自行新增表單種類：「＋新增表單」上傳 Word 範本，先在範本裡把要填的位置寫成 `{{欄位名}}`（例如 `{{姓名}}`、`{{金額}}`，表格裡也可以），程式自動偵測欄位，之後切換表單填寫產出；定義存本機 `forms.json`、範本存 `forms/` 資料夾，不需改程式碼
- 起迄日期欄位（起日與迄日各自民國年/月/日，預設起日今天、迄日今天，可跨月跨年，如 115.12.28~116.1.3）：選分類後用途說明自動組好，改日期即時重組，手打過的用途不被覆蓋；分類用途格式佔位符可用 {起年}{起月}{起日}{迄年}{迄月}{迄日}，舊 {年}{月} 相容
- 「使用日期」勾選框：不勾選時不使用日期格式，用途說明只帶分類名稱（如「公保費」）、起迄日期欄位停用；勾選狀態存 settings.json 記住
- 「產出後自動開啟」勾選框（預設勾選）：產出成功後用系統預設程式自動開啟 Word 檔；不勾選只顯示成功訊息與路徑；勾選狀態存 settings.json 記住
- 憑證黏存單欄位：憑證編號、預算科目（可編輯下拉，常用科目記在本機 settings.json）、金額、用途說明、傳票號數（支字第__號）
- 金額自動拆格（百萬～分，$ 貼最高位、角分為零填「-」）＋中文大寫金額即時顯示
- 即時預覽照表單實際版面繪製（A4 白紙、金額逐格表格、簽章欄六格、憑證黏貼處、注意事項 17 條），輸入即時反映
- 外觀可自行調整（右上「🎨 外觀設定」）：主題淺色/深色/跟隨系統、主色藍/綠/紫/橘/灰、字體大小小/標準/大，存 settings.json 下次開啟記住
- 以原範本 docx 為底填入，產出 Word 版面與原表一致
- 資料只存本機，不上傳網路（財務資料不出機關電腦）

## 使用（原始碼版）
1. 安裝 Python（勾選 Add to PATH）
2. 雙擊 `start.bat`（或「啟動出納程式.bat」），第一次會自動安裝套件（python-docx、customtkinter）
3. 填欄位 →「產出 Word」，檔案在 `output/` 資料夾

## 打包成 EXE（給同事用，不用裝 Python）
- 本機打包：雙擊 `build.bat`，完成後 exe 在 `dist/cashier-voucher.exe`，傳給同事雙擊就能用
  （settings.json 與 output 會存在 exe 旁邊）
- 雲端自動打包：repo 為 https://github.com/stwebber/cashier-voucher ，
  `.github/workflows/build-exe.yml` 推到 main 就會用 windows-latest 自動打包並發布到 Releases；
  `version.py` 的 `GITHUB_REPO` 已填 `stwebber/cashier-voucher`，exe 版檢查更新即查此 repo

## 使用者資料檔（沿用與備份）
- `forms.json`：項目分類（含自訂新增/修改）與自訂表單定義；`forms/`：自訂表單範本；`settings.json`：常用科目/用途與外觀設定。都在程式資料夾（exe 版在 exe 旁邊）
- 程式更新不會覆蓋這些檔案：git pull 不動未追蹤的資料檔、exe 更新只替換 exe 本體，更新前還會自動備份 `forms.json.bak`／`settings.json.bak`
- 換電腦或備份時，把 `forms.json`、`settings.json`、`forms/` 資料夾複製過去即可沿用；下載新版 zip 解壓時不要覆蓋這幾個檔案（zip 本身不含空白 forms.json／settings.json）

### 放在網路磁碟／共用資料夾
- 程式可以放在機關共用資料夾（UNC 路徑，如 `\\All-share1\第二課共用\...`）直接雙擊 `start.bat` 執行（v1.6 起支援）；設定（settings.json／forms.json）與產出（output）都存在程式資料夾旁邊，多人共用同一份程式時設定會共用
- bat 視窗訊息是英文（純 ASCII，避免部分電腦中文編碼錯位導致指令被截斷），中文說明看本 README
- 打包 exe（build.bat）建議先把程式複製到一般硬碟（C:／D:）再打包，速度較快也較穩定；打包好的 exe 放回共用資料夾給同事雙擊即可，同事不用裝 Python
- 若出現「Python 3 was not found」：該電腦尚未安裝 Python，請先安裝（勾選 Add python.exe to PATH）再執行；或直接用打包好的 exe

## 更新
- 程式內「🔄 檢查更新」按鈕：原始碼版 git pull；exe 版查 GitHub Releases 下載新版自動替換（舊檔留 .old 備份）
- 或雙擊「更新程式.bat」（原始碼版）

## 檔案
- `app.py` 現代化 GUI（表單項目切換/新增、外觀設定、表單樣即時預覽）
- `doc_generator.py` Word 產製核心（金額拆格、中文大寫）
- `templates/template.docx` 原表範本（英文檔名，避免解壓縮中文檔名跑掉）；
  GitHub 上另存 `templates/template.docx.b64`（base64 文字版），clone 下來缺 docx 時程式與打包設定會自動還原
- `version.py` / `updater.py` 版本與更新機制
- `cashier-voucher.spec` / `build.bat` PyInstaller 打包設定與本機一鍵打包
- `.github/workflows/build-exe.yml` GitHub Actions 自動打包發布
