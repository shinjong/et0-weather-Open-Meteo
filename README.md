# ET₀ 氣象預測系統

依 GPS 位置取得 Google 氣象預報，以 FAO-56 Penman-Monteith 計算每日與逐時參考蒸散量 ET₀。資料可匯出 Excel、CSV，也能同步並定時記錄到 Google 試算表。

開發製作：桃園區農業改良場

## 使用方式

1. 開啟本專案的 GitHub Pages 網址（`https://<帳號>.github.io/et0-weather/`）。
2. 用 GPS 定位、搜尋地名或輸入座標，就會顯示預報與 ET₀。預設資料來源是 Open-Meteo，**不需要任何金鑰**。
3. 想改用 Google 氣象預報，可在「設定」把資料來源改成 Google Weather API，並貼上自己的金鑰。金鑰只存在使用者自己的瀏覽器，不會寫進這個網站或上傳。

## 氣象資料來源

| 來源 | 金鑰 | 每次更新呼叫 | 太陽輻射 |
| --- | --- | --- | --- |
| Open-Meteo（預設） | 不需要 | 1 次 | 有，直接用於 ET₀ |
| Google Weather API | 需要 | 3 次 | 無，以雲量推估 |

Open-Meteo 天氣資料採 CC BY 4.0 授權（https://open-meteo.com），免費方案限非商業用途、每日 10,000 次。

## 檔案

| 檔案 | 用途 |
| --- | --- |
| `index.html` | 系統網頁（單一檔案） |
| `ET0-sheet-script.gs` | 選用：貼到 Google 試算表的 Apps Script，負責接收同步、寫入四張工作表、定時排程 |

## 金鑰安全建議

在 Google Cloud Console 編輯金鑰：

- **API 限制**：只允許 Weather API。
- **應用程式限制**：選「網站」，加入 `https://<帳號>.github.io/*`。限制後，這把金鑰在其他網站就無法使用。

## API 用量

- Open-Meteo 每次更新呼叫 1 次；Google 每次更新呼叫 3 次（逐日、逐時、過去 24 小時）。
- 同一地點在「預報快取時間」（預設 1 小時）內重新開啟或切換，都不會再呼叫。
- 按「更新」也至少間隔 10 分鐘。

## 試算表與排程

請參考網頁「設定」頁下方的步驟，貼上 `ET0-sheet-script.gs` 並部署為網頁應用程式。部署時「誰可以存取」選「任何人」，再把 `…/exec` 網址貼回網頁設定。
