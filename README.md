# 生成式 AI 協作軟體工程人才培育計畫（B 類）申請書

教育部「創新典範資訊軟體人才培育計畫」AI 跨域實踐人才培育示範系所（B 類）申請書。
申請單位：國立高雄師範大學 軟體工程與管理學系；計畫主持人：郭家旭教授。

課群（AI 協作軟體開發主題式課群，4 門 12 學分）：

| 層次 | 課程 | 開課 | 授課教師 | 創新模式 |
| --- | --- | --- | --- | --- |
| 基礎（知能） | 生成式人工智慧 | 115-2・三下・選修 | 簡碩辰 | 產出 |
| 核心（實作） | 軟體設計 | 115-2・三下・必修 | 鄭伯壎 | 導入並改編 |
| 核心（實作） | 網際網路應用 | 115-2・三下・選修 | 李哲瑋 | 導入並改編 |
| 進階（應用） | 軟體品質與測試 | 116-1・四上・必修 | 李文廷 | 導入並改編 |

## 檔案

| 路徑 | 說明 |
| --- | --- |
| `生成式AI協作軟體工程人才培育計畫_B類申請書_公開版.docx` | 申請書公開版（封面、目次、壹至柒），A4 共 43 頁；貳至肆章 25 頁（第 5–29 頁）。聯絡電話與電子郵件、受領人帳戶資訊及主要參與人員簡歷以「未納入公開版本」標示 |
| `src/build_docx.js` | 產生申請書之腳本（全部內文、表格與經費資料皆在此檔；圖表編號自動產生） |
| `src/docx_kit.js` | 共用排版工具（字型、段落、表格、圖表編號、文件組裝與輸出） |
| `src/update_toc_pages.py` | 依排版後之 PDF 計算目次頁碼，並回報貳至肆章頁數 |
| `src/toc_entries.json`、`src/toc_pages.json` | 目次標題與頁碼（由上列腳本產生） |
| `src/figs/` | 圖 1 為計畫架構圖；圖 2–5 由 HTML/SVG 繪製後轉為 PNG |

## 公開版與完整版

本儲存庫為公開專案，因此不收錄個人與帳戶資料：計畫主持人與聯絡人之電話、電子郵件與傳真，受領人金融機構、戶名、帳號與統一編號，以及主要參與人員簡歷，皆存放於 `src/private_data.json`，並已列入 `.gitignore`。

- 本機有 `src/private_data.json` 時，`node src/build_docx.js` 產生完整版 `生成式AI協作軟體工程人才培育計畫_B類申請書.docx`；此檔同樣不納入版本控制。
- 沒有該檔時，或加上 `--public` 參數時，則產生公開版 `…_公開版.docx`。

兩版排版與頁碼完全相同，提交教育部時請使用完整版。

## 待補資料

文件中以**黃色螢光**標示須由計畫團隊填寫或確認之處：

- 教材共同發展教師（陳立偉、馬尚彬、李信杰、陳錫民、薛念林）之服務單位與實績（壹、表 3）
- 鄭伯壎教授、李哲瑋助理教授之近五年教學實績（表 3）
- 跨域教師、業界專家與場域導師姓名（表 3）
- 候選合作場域名稱（表 16）
- 教材發展規劃表第 3、5 件之撰寫者（肆、二）
- 簡碩辰助理教授簡歷第（五）項（完整版）；系課程委員會會議紀錄（附件二）

## 重新產生

### 環境需求

本儲存庫沒有 `package.json`，需自行安裝下列工具：

- Node.js 與 npm 套件 `docx`（`src/build_docx.js`、`src/docx_kit.js` 使用）
- npm 套件 `playwright` 與其 Chromium（僅重新繪製圖 2–5 時需要，`src/figs/render.js` 使用）
- LibreOffice（`soffice`，將 docx 轉成 PDF 以計算頁碼）
- Python 3 與 `pdftotext`（poppler-utils；`src/update_toc_pages.py` 以它讀取 PDF 文字）

### 步驟

```bash
# 需安裝 docx（npm）；圖 2–5 另需 playwright（Chromium）
node src/figs/render.js src/figs/fig2_org.html src/figs/fig3_map.html src/figs/fig4_fde.html src/figs/fig5_microsystem.html
node src/build_docx.js            # 有 src/private_data.json 時產生完整版，否則產生公開版（加 --public 可強制產生公開版）
soffice --headless --convert-to pdf <產生的 docx>
python3 src/update_toc_pages.py <轉出的 pdf>   # 更新目次頁碼
node src/build_docx.js            # 以正確頁碼重新產生
```

在 Word 中也可於目次上按右鍵「更新功能變數」重新計算頁碼。`src/build_docx.js` 中的 `LINE_SCALE` 可微調整體行距；目前設定在行高 ±2% 的排版差異下，貳至肆章仍維持 25 頁。
