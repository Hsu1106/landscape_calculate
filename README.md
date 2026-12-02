# landscape_calculate

把土地謄本整理成「標準匯入 Excel」，自動計算持分面積、現值，檢查持分總和，產生個案總表。

## 安裝

```powershell
python -m pip install -r requirements-dev.txt
```

只要執行、不跑測試的話，裝 `requirements.txt` 就夠了。

## 使用

```powershell
# 產生空白的標準匯入 Excel
python -m landscape_calc template 標準匯入範本.xlsx

# 讀填好的 Excel，產生個案總表（含「檢核」分頁）
python -m landscape_calc summary 我的資料.xlsx 個案總表.xlsx

# 用合成資料產生範例（範本 + 總表）
python -m landscape_calc demo examples/
```

`summary` 遇到「錯誤」會停下來，先修正資料；加 `--force` 可以照樣產生。
輸出檔已存在時要加 `--overwrite`；輸出檔不能和輸入檔同一個。
總表預設不遮蔽（給危老案的少數關係人看）；要給更多人看時加 `--mask`，自然人姓名和身分證會遮蔽。

## 個資

真實資料（謄本、照片、填好的 Excel、產出的總表）都不能放進 repo（repo 是公開的）。
`.gitignore` 是白名單：只放行 `landscape_calc/`、`tests/` 和說明文件，其他一律不進 git；
程式資料夾裡的 xlsx、pdf、圖片、txt、json 等資料檔也一律排除。
測試和範例只用 `landscape_calc/demo.py` 裡的虛構資料：數字和地名與任何真實案件無關，
假身分證的檢查碼刻意是錯的。

## 結構

| 檔案 | 內容 |
|---|---|
| `landscape_calc/models.py` | 資料結構：土地、所有權人、持分、他項權利、建物 |
| `landscape_calc/calc.py` | 權利範圍解析、坪換算、持分面積、現值、持分總和檢核 |
| `landscape_calc/parcels.py` | 地號正規化、排序、範圍壓縮（34~42+164~188） |
| `landscape_calc/importer.py` | 標準匯入 Excel：產生範本、讀取、驗證 |
| `landscape_calc/summary.py` | 個案總表的版面與 Excel 輸出 |
| `landscape_calc/xlsx_util.py` | 寫 Excel 的共用函式（字串一律當文字，不會變成公式） |
| `landscape_calc/demo.py` | 虛構範例資料 |

## 測試

```powershell
python -m pytest
```

## 還沒做

- 土地謄本 PDF 轉換器（文字型 PDF，需要 Big5 解碼）
- 建物謄本匯入與房地對應檢查
- 同意比例
- 別人的 Excel 對應匯入
