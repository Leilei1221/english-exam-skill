# 英文科段考出題 Skill（english-exam）

> 適用於高中/高職英文科期中期末段考出題，搭配 [Claude Code](https://claude.ai/code) 使用。
>
> 觸發後，Claude 會引導老師提供考試資訊、下載課本 PDF、確認題型配分，最後自動產出兩份 Word 檔（題目卷 + 答案及解析卷）到桌面。

---

## 安裝步驟

### 第一步：安裝 Claude Code

從官網下載並安裝 [Claude Code](https://claude.ai/code)（支援 Mac / Windows / Linux）。

---

### 第二步：下載本 Skill

打開終端機（Mac 的 Terminal），執行以下指令：

```bash
mkdir -p ~/.claude/skills/english-exam
git clone https://github.com/Leilei1221/english-exam-skill.git ~/.claude/skills/english-exam
```

---

### 第三步：安裝 Python 套件

```bash
pip3 install python-docx pdfplumber
```

若需從私人 Google Drive 下載 PDF（OAuth2），另外安裝：

```bash
pip3 install google-auth-oauthlib google-api-python-client
```

---

### 第四步：設定考卷範本（選用，可略過）

1. 開啟 Google Docs 考卷範本：
   https://docs.google.com/document/d/1xKE8tPlxdJX4-Fe4HcqySNJeDJ_f1O0I/edit
2. 點選「**檔案 → 下載 → Microsoft Word (.docx)**」
3. 將下載的檔案**重新命名為 `考卷範本.docx`**
4. 放到以下位置：

   ```
   ~/.claude/skills/english-exam/assets/考卷範本.docx
   ```

> 若略過此步驟，腳本仍可正常執行，會使用預設格式。

---

### 第五步：在 Claude Code 設定 Skill

在 Claude Code 的使用者設定中，加入以下設定：

```json
{
  "skills": [
    {
      "name": "english-exam",
      "path": "~/.claude/skills/english-exam/skill.md"
    }
  ]
}
```

或直接在 Claude Code 中輸入：`/add-skill ~/.claude/skills/english-exam/skill.md`

---

## 使用方式

在 Claude Code 對話框中，輸入以下任一句話即可觸發：

- **「幫我出英文期中考題目」**
- 「出英文考試題目」
- 「英文段考出題」
- 「幫我出英文考卷」
- 「英文期末考出題」

Claude 會依序引導您完成整個出題流程。

---

## 功能說明

| 功能 | 說明 |
|------|------|
| PDF 下載 | 支援公開 Google Drive 連結直接下載 |
| PDF 閱讀 | 用 pdfplumber 提取課文文字供 Claude 分析 |
| 題型涵蓋 | 字彙選擇、對話選擇、綜合測驗、閱讀測驗、填空、句子重組、中翻英 |
| 答案平衡 | 自動洗牌，使 A/B/C/D 各佔約 25% |
| Word 輸出 | 自動產出**題目卷**與**答案及解析卷**（B4 尺寸）到桌面 |
| 答案卷 | 可選：產出學生作答用答案卷 |

---

## 目錄結構

```
~/.claude/skills/english-exam/
├── skill.md                  ← Skill 主定義
├── assets/
│   └── 考卷範本.docx         ← 自行下載放置（選用）
└── scripts/
    ├── download_gdrive.py    ← 從 Google Drive 下載 PDF
    ├── read_pdf.py           ← 讀取 PDF 文字
    └── create_exam_doc.py    ← 產生 Word 考卷
```

---

## 依賴套件

- `python-docx` ≥ 1.0
- `pdfplumber` ≥ 0.10
- `google-api-python-client`（選用，私人 Drive 才需要）

---

## 問題排除

| 問題 | 解決方式 |
|------|---------|
| PDF 下載失敗 | 確認 Google Drive 連結設為「知道連結的人可檢視」 |
| PDF 文字無法提取 | 請改用可複製文字的 PDF（非掃描圖片） |
| Word 格式跑版 | 在 Word 中手動微調，或告知 Claude 調整格式 |
| 需要 OAuth2 授權 | 將 `credentials.json` 放到 `assets/` 資料夾 |

---

## 授權

MIT License — 歡迎自由使用與修改。
