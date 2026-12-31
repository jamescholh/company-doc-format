# 公司文件排版 Skill

這個工具依照公司的第二版排版規則，整理 Word 文件或純文字。工具會判斷標題層級、表格標題列和日期，直接產生帶**追蹤修訂**的 Word 檔和檢查報告。不要的改動可以在 Word 裡拒絕。原檔保留，用語問題只提醒。

第一次使用，建議先用 **Claude 免費版**或 **Antigravity 個人免費版**試排。安裝包已附範例，不用先上傳公司文件。已安裝的使用者可直接看[試排與日常使用](#試排與日常使用)。

## 選擇平台與下載

點選平台名稱看安裝步驟。請用表內的下載連結，GitHub 的「Code → Download ZIP」會下載整份專案，不能直接當成安裝包。

| 平台 | 免費方案能做什麼 | 需要的檔案 |
|---|---|---|
| [Claude](#claude) | 可上傳 Skill，需開啟程式執行與檔案建立 | [下載通用包][standard]，直接上傳 ZIP |
| [Antigravity](#antigravity) | 個人帳號可在 Google 雲端執行 | [下載通用包][standard]，解壓後上傳資料夾 |
| [Gemini](#gemini) | 可試匯入，能否產生 Word 要先試排 | [下載 Gemini 專用包][gemini]，直接上傳 ZIP |
| [ChatGPT](#chatgpt) | 可用一般對話協助檢查，製檔受工具和額度限制 | [複製網頁版提示](網頁版提示.txt)，免安裝 |
| [Codex](#codex) | 可用電腦桌面版，命令列、編輯器擴充和 Codex Cloud 列在 Plus 以上方案 | [下載通用包][standard]，解壓後放進專案 |
| [Claude Code](#claude-code) | 網頁版及 App 的雲端工作階段需要 Pro 等支援方案 | 免費使用者請改用 [Claude](#claude) |

> **公司文件不能上雲時，請勿上傳。** 排版程式會讀取原檔，預設回傳給 AI 的摘要不含段落或表格原文。但平台仍可能解析、保存上傳的檔案。可改用[本機離線排版](安裝說明.md)，全程不用 AI 帳號。

## 各平台安裝方式

### Claude

1. 登入 [Claude](https://claude.ai/)，在設定中開啟「建立及編輯檔案」或「程式碼執行與檔案建立」。
2. 點 **Plugins → Add → Upload plugin**，選擇下載的 `company-doc-format.zip`，不用解壓。舊介面請到 **Customize → Skills → ＋ → Upload a skill**。
3. 啟用 `company-doc-format`，開新對話，照下方「試排與日常使用」操作。

免費版有用量限制。公司帳號若沒有上傳或執行選項，請先確認管理員設定。[Claude 官方說明](https://support.claude.com/en/articles/12512180-use-skills-in-claude)

### Antigravity

1. 解壓 `company-doc-format.zip`，找到裡面直接放著 `SKILL.md` 的 `company-doc-format` 資料夾。
2. 登入 [Antigravity 網頁版](https://antigravity.google.com/)，選 **Remote Agents**，在 **Plugins → Skills → Add Skill** 上傳整個資料夾。
3. 開一個雲端對話試排。可用同一帳號在 App 選 Remote Agents 繼續操作。

個人免費帳號有用量限制。公司帳號須符合方案和管理員設定。**Remote Control** 會在自己的電腦上執行，電腦必須保持開機。[Antigravity 官方說明](https://antigravity.google/docs/remote-agents/)

### Gemini

1. 年滿 18 歲並登入 [Gemini 網頁版](https://gemini.google.com/)，點 **Customize → Skills → Create → Upload**。
2. 上傳 `company-doc-format-gemini.zip`，檢查名稱後按 **Create**。這個包的最外層就有 `SKILL.md`。
3. 開新對話，輸入 `/` 或 `@` 選取 `company-doc-format`，再試排。手機和 Mac 版可用同一帳號查看技能。

若匯入後無法執行隨附程式，可改貼[網頁版提示](網頁版提示.txt)檢查段落，或換到 Claude、Antigravity 試排。[Gemini 官方說明](https://support.google.com/gemini/answer/17094296?hl=zh-Hant)

### ChatGPT

1. 在 [ChatGPT](https://chatgpt.com/) 免費網頁版或 App 開新對話，貼上[網頁版提示](網頁版提示.txt)的全文。
2. 貼上[範例文字](sample.txt)，或只提供已移除機密資訊的段號、標題與表格結構，請它列出判定表。
3. 若你同意平台直接讀檔，且對話支援 Word 製檔，可附上[公司 Word 範本](assets/style-template-v2.docx)與獲准上傳的文件。確認判定後說「照這樣排，請另存 Word 草稿」。

個人免費版有[檔案上傳與資料分析額度](https://help.openai.com/en/articles/9275245-chatgpt-free-tier-faq)，[自訂 Skill 上傳](https://help.openai.com/en/articles/20001066-skills-in-chatgpt)未列為個人免費版功能。一般對話產生的草稿須自行核對格式。沒有製檔工具時，只能取得檢查結果。

### Codex

1. 使用 ChatGPT 免費帳號，在電腦的 ChatGPT 桌面版選 **Codex**，開啟本機專案。命令列和編輯器擴充功能列在 Plus 以上方案（[OpenAI 價格頁](https://learn.chatgpt.com/docs/pricing)）。
2. 解壓通用包，把資料夾放到專案的 `.agents/skills/company-doc-format/`，確認裡面有 `SKILL.md`。
3. 開新對話，指定使用 `company-doc-format` 試排。本機需有 Python。

網頁版或 App 選用 **Codex Cloud** 時，須具備符合資格的 Plus 或其他支援方案。只在本機執行程式，仍可能把對話送到雲端模型。需完全離線時請看[本機操作](安裝說明.md)。[Codex 官方說明](https://help.openai.com/en/articles/11369540-using-codex-with-your-chatgpt-plan)

### Claude Code

免費帳號請使用上方的 [Claude 一般對話](#claude)。[Claude Code 網頁版](https://claude.ai/code)與 App 的 **Cloud** 工作階段需要 Pro 等支援方案。

已有資格者，把通用包解壓至專案的 `.claude/skills/company-doc-format/`。確認雲端專案內看得到這個資料夾後，開新工作階段試排。請勿把公司文件提交到 GitHub。[Claude Code 官方說明](https://code.claude.com/docs/en/claude-code-on-the-web)

## 試排與日常使用

**第一次先試排。** 安裝好 Skill 後，把這句貼到新對話。

> 請用 company-doc-format 裡的 sample.txt 試排。不要安裝套件或連網搜尋。

範例有 **8 段、2 個一級標題、1 個二級標題、1 項日期提醒**。月份刻意寫成「03」，排版後應保留原文，並有一則註解提醒。確認能下載並開啟 Word 和檢查報告，再處理正式文件。

**平常只需三步。**

1. **選擇文件。** 附上獲准上傳的 `.docx`、`.doc` 或 `.txt`，說「請用 company-doc-format 排版」。只想檢查時說「只檢查，不要排版」。
2. **下載成品。** 有 `原檔名_排版.docx` 和 `原檔名_排版_檢查報告.md`，環境有 LibreOffice 時另附 `原檔名_排版_預覽.pdf`，是全部接受後的樣子。
3. **在 Word 檢視修訂。** 開啟「校閱」，先看註解標出的地方。沒問題就按「接受 → 接受所有變更」，不要的個別拒絕，最後刪除註解。修訂太多看不清楚時，把標記顯示改成「簡單標記」。

整段判錯時，直接說「第 4 段改成二級標題，表 1 前兩列是標題列」，會重新產生一份。段號可以查檢查報告。

## 使用限制

- **檔案格式**　支援 `.docx`、UTF-8 的 `.txt` 和 `.md`。純文字每行一段。舊版 `.doc` 在有 LibreOffice 的環境會自動轉換，其他環境請先用 Word 另存成 `.docx`。單檔上限 1 GB，圖片以外的內容上限 96 MB。圖片很多時不附 PDF 預覽，成品裡的圖片和原檔相同。平台可能另有較低上限，例如網頁版上傳的大小限制。
- **基本模式**　有 Python 就能處理文字和簡單表格，無須安裝套件。表格改為等寬，編號從一開始，不支援圖片、超連結、合併儲存格、分章換頁或附件獨立頁碼。
- **進階模式**　環境已有 `python-docx` 時會自動使用，可處理更多表格、圖片、分章和附件，原有的超連結、註解、目錄、頁首和註腳會保留。含文字方塊、圖表或公式的文件會停止處理。
- **檢查範圍**　報告會檢查標題、日期和段落層級。沒有編號的標題、內文開頭的日期和附件清單由程式依格式推測，拿不準時先當內文，並用 Word 註解標出。無法保證原檔每個字型、縮排或實際分頁都符合規範。
- **標題與層級**　原稿有目錄時逐條對照目錄，沒有目錄時看大綱階層（至少 3 段），兩者都沒有才用編號格式判斷。前兩種情況下，會議紀錄裡的「壹、」或「第二單元」這類文字不會變成標題，只套清單的編號和縮排。目錄過期、漏列標題時會在說明中列出段號。
- **照原稿保留**　分頁符號、段落前分頁、分節換頁、置中與靠右、原稿設好的表格標題列。目錄前面自成一頁的封面整頁不動。置中的 14 號以上短句套用「公司/表單名稱」樣式。第一列是圖片的表格不設標題列。
- **編號與目錄**　Word 自動編號依格式對應規範的五級，例如「壹、」是一級、「1.」是四級，號碼照原稿，原稿重新從頭編號、漏號或標題沒有編號的地方也一樣，號碼接不上時加註解提醒（基本模式例外，一律依序遞增）。項目符號等對不上的格式保留原編號，暫作五級內文並加註解。目錄的文字保留原樣，只對齊編號和頁碼，不會自動更新，接受所有修訂後，請在 Word 的目錄上按右鍵，選「更新功能變數」→「更新整個目錄」。原稿沒有目錄和大綱階層時，超過 40 字或以句號結尾的條列有編號，但不列入目錄。
- **追蹤修訂**　全部接受等於排版結果，全部拒絕會回到原稿的文字與格式。樣式庫、佈景主題字型和奇偶頁頁尾設定屬於整份文件的設定，拒絕修訂不會還原，要完整的原稿請用原檔。原檔已經有修訂時會停止處理，請先在 Word 接受或拒絕。
- **頁數**　環境已有 LibreOffice、`python-docx` 和 `pypdf` 時，用轉檔後的實際頁數，並附 PDF 預覽。沒有時改用估算，接近一頁時頁碼可能判斷錯誤。兩種情況都請用 Word 核對。
- **資料保護**　隨附排版程式不需連網、安裝套件或存取雲端硬碟。檢查報告有原文節錄，請和原檔一樣保管。

方案資訊於 2026 年 12 月 29 日依各平台官方文件整理，Codex 於 12 月 30 日更新，排版流程於 12 月 31 日更新。帳號、地區、額度和管理員設定會影響可用功能。未逐一用各平台的免費帳號實測，請先用範例確認。

[本機排版與更新方式](安裝說明.md) · [排版規範摘要](spec-summary.md) · [第二版規範表](assets/format-rules-v2.xlsx) · [Word 樣式範本](assets/style-template-v2.docx)

[standard]: https://raw.githubusercontent.com/jamescholh/company-doc-format/main/dist/company-doc-format.zip
[gemini]: https://raw.githubusercontent.com/jamescholh/company-doc-format/main/dist/company-doc-format-gemini.zip
