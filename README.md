# 護理排班工具箱

每月護理排班用的網頁工具，集中在同一個專案。純前端，不用安裝，檔案只在使用者的瀏覽器裡處理，不會上傳。

| 資料夾 | 工具 | 要放的檔案 | 會拿到 |
|---|---|---|---|
| `monthend/` | 月底班轉換器 | 上個月派班表 PDF 或 Excel | 月底班、剩餘天數、班表 |
| `needs/` | 排班需求整理 | 這個月要班、上個月班表 | 4 個 CSV、給 AI 助理的訊息 |
| `nhrs/` | 班表轉 NHRS | 排好的班表、人員名冊 | NHRS 上傳檔 |

`index.html` 是入口頁。病房和 ICU 的排班本身在 [nurse-scheduling](https://github.com/j3soon/nurse-scheduling) 的 AI 助理進行。

## 在自己的電腦開

```
python3 -m http.server
```

再開 http://localhost:8000 。直接點兩下 `index.html` 也看得到入口頁，但工具的高度不會自動調整。

第一次載入需要網路（讀 Excel 和 PDF 的函式庫來自 cdnjs）。

## 注意

- 不要把班表、名冊、CSV 或任何含姓名、身分證、卡號的檔案放進來。`.gitignore` 已經擋掉常見格式。
- 填過的規則存在瀏覽器裡，換電腦或清除瀏覽資料就要重填。
- 三個工具的共用樣式是「護理排班工具箱共用樣式」那一段，每個工具各有一份，要改請一起改。

## 首頁的 3D 圖

`img/` 的圖是用 Blender（`pip install bpy`）算的，模型和打光在 `art/`。在 `art/` 裡執行 `python3 posters.py f drip pill bell badge hero` 再執行 `python3 post.py` 就能重算。
