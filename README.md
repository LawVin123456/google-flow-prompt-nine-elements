# Google Flow 提示詞九件套（社區大學 AI 漫劇實作課）

講師：林文彬。靜態教學網頁（20 頁），無需 build，GitHub Pages 直接發佈；全部使用相對路徑。

- 一頁一張：上一頁／下一頁、頁碼（3 / 20）、目錄跳頁；手機左右滑動、鍵盤 ← →；網址 `#3` 直接開第 3 頁
- 每段提示詞（中文範例、角色檔案、運鏡句、構圖句、完整九件套、ChatGPT 範本、填空模板）都有「一鍵複製」，只複製純提示詞文字；`navigator.clipboard`，不支援時改用 textarea + `execCommand('copy')`（iOS Safari、LINE 內建瀏覽器）
- 響應式：手機直式／平板／電腦皆無橫向捲動；字型微軟正黑體優先（不使用標楷體）
- 內容與圖片取自《Google Flow 提示詞九件套》投影片 v3（文字與備忘稿）；沒有虛構的 Flow 畫面，點數、按鈕位置以上課當天畫面為準

`tools/build.py` 會從投影片 pptx 直接抽出提示詞並產生 `index.html`：`python3 tools/build.py <deck.pptx>`（需要 python-pptx）。
