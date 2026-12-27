# 中部五縣市國高中職招生生源地圖

南開科技大學教務處開發

南投縣、彰化縣、臺中市、苗栗縣、雲林縣公私立國中與高中職各年級、各科別學生人數的互動地圖，供招生使用。

網站：https://david594david-netizen.github.io/nkut-enrollment-map/

## 檔案

- `index.html`：網頁
- `runtime.js`：讀取資料並重畫圖表
- `data/students.csv`：各校各科別各年級男女學生數
- `data/status.json`：資料學年度、更新日期與檢查日期
- `data/towns.json`、`data/outlines.json`：鄉鎮市區與縣市界線
- `d3.min.js`：D3 v7（ISC 授權）

## 自動更新

`.github/workflows/update.yml` 每天台灣時間 10:17 查詢教育部統計處，1、2 月每天加查 13:17、16:17、19:17（教育部通常在 1 月底公布當學年度資料）。已開啟的網頁每小時及切回分頁時會檢查一次，有新資料就自動重新載入。GitHub 忙碌時可能延後。也可以到 **Actions → 自動抓取教育部最新資料 → Run workflow** 立即執行。

`scripts/update_data.py` 會先檢查學年度、欄位、每列男女加總，以及與現有資料的差異（各縣市校數或人數變動超過 15% 視為異常）。任何一項不通過就保留原有資料，並把該次執行標示為失敗，GitHub 會寄信通知。

四技各系對口科別寫在 `scripts/update_data.py` 的 `SYS` 與 `kind()`；五專科別寫在 `index.html` 的 `FIVE` 與 `five`。

## 資料來源

- 教育部統計處「高級中等學校科別資料」「國民中學校別資料」，標準日為各學年度 9 月 30 日
- 內政部鄉鎮市區界線，取自 taiwan-atlas（2021 年版，MIT 授權），已簡化

距離為本校概略位置到各鄉鎮市區中心的直線距離；人數依學校所在地計算，不是學生居住地。「本校對口系」與「對口類別」欄位為本網頁自行分類。
