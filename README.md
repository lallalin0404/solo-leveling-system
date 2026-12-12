# Solo Leveling System｜獨自升級

把日常計畫、請假與休息安排、目標和遊戲化成長整合在同一套 Google Apps Script 網頁應用，使用 Google Sheets 儲存資料。

- 排定每日計畫與休息時段，並在行事曆中查看目標與紀錄。
- 把計畫連到目標與計分規則，依時間或次數結算點數；取消完成時撤回該次得分。
- 自訂獎勵、兌換點數，並查看歷史紀錄。

## 部署

1. 建立自己的 Google 試算表與 Apps Script 專案。
2. 將 `Code example.gs`、`planner.gs` 和 `upgrade.gs` 加入專案，並把 `index.html` 新增為名為 `Index` 的 HTML 檔。
3. 在 `Code example.gs` 的副本填入自己的試算表 ID。整合版會在寫入時建立所需工作表。
4. 部署為網頁應用程式，存取權選擇「僅限自己」。

## 測試

```sh
node --test score-logic.test.cjs tests/*.cjs tests/*.mjs
```
