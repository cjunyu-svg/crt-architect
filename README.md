# CRT-Architect 文化回應課程協作

協助教師設計文化回應教案、學習單、評量與備課健檢。內容結合臺灣課綱、Banks 多元文化教育與在地文化，請核實文化資料及課綱代碼。

## 安裝與呼叫

將整個儲存庫複製到下列專案技能路徑，確定 SKILL.md 位於技能資料夾根目錄。安裝前請檢查目的地，避免覆寫既有檔案。

| 平台 | 專案技能資料夾 | 呼叫方式 |
| --- | --- | --- |
| Antigravity | .agents/skills/crt-architect/ | /crt-architect |
| Codex | .agents/skills/crt-architect/ | $crt-architect |
| OpenCode | .opencode/skills/crt-architect/ 或 .agents/skills/crt-architect/ | 提及 @crt-architect |
| Claude Code | .claude/skills/crt-architect/ | /crt-architect |
| Gemini CLI | .gemini/skills/crt-architect/ 或 .agents/skills/crt-architect/ | 以自然語言要求使用技能，依提示啟用 |

例如在專案中安裝供 Antigravity、Codex、OpenCode 或 Gemini CLI 使用：

```powershell
git clone https://github.com/cjunyu-svg/crt-architect.git .agents/skills/crt-architect
```

Gemini 網頁版若帳戶支援技能匯入，可上傳包含根目錄 SKILL.md、references/ 及 scripts/ 的資料夾或 ZIP。圖像、Google 文件與 Word 功能取決於環境工具與權限。Word 匯出需要 Python 和 python-docx，未安裝依賴時請依環境規定取得同意。

相關文件：[Gemini CLI](https://geminicli.com/docs/cli/skills/)、[Gemini 網頁版](https://support.google.com/gemini/answer/17094296)、[Antigravity](https://codelabs.developers.google.com/getting-started-google-antigravity)、[OpenCode](https://opencode.ai/docs/skills/)、[Claude Code](https://code.claude.com/docs/en/skills)。
