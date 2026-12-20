# BlocksTower 代墊帳本 流程圖

> 依 `Code.js`（全文）與 `index.html`（函式結構掃描）整理。僅描述流程，不含試算表名稱、欄位與設定鍵名。

```mermaid
flowchart TD
    Open(["開啟網頁"]) --> Load["apiGet getData"]
    Load --> Render["首頁：左右兩座積木塔<br/>（兩位使用者各一座）<br/>顯示各自總額與差額（誰該付給誰）"]

    Render -->|"輸入金額／算式 + 項目"| Add["apiPost addRecord<br/>驗證付款人・金額>0・項目非空<br/>防公式注入・併發鎖"]
    Add --> Load

    Render -->|"點擊積木"| Del["確認刪除"]
    Del -->|"deleteRecord<br/>僅標記刪除，不實際移除"| Load

    Render -->|"結清"| Settle["確認視窗"]
    Settle -->|"settle(expectedCount)<br/>筆數不符 → 請重新整理"| Done["標記全部已結清<br/>寫入結清紀錄（差額）"]
    Done --> Load
```

## 觀察重點
- 前端以 `fetch` 呼叫 GAS Web App（`getData` / `ping` 走 GET，寫入走 POST）。
- 結清帶 `expectedCount` 防止畫面過期誤結。
