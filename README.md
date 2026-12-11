# PDF 表格轉 Excel — Extract a PDF Table to Clean Excel

## 問題 / Problem

客戶收到供應商的 PDF 進貨明細，要把裡面的表格貼到 Excel 才能對帳：

- 手動複製貼上很花時間，數字裡的千分位逗號還會被 Excel 誤判
- 貼過去之後還要一筆一筆檢查「金額 = 數量 × 單價」對不對
- 一個月有很多張發票，全部手動做很容易出錯

## 做法 / What the script does

`extract_pdf_table.py`（pdfplumber + pandas + openpyxl）會做以下事：

1. 用 pdfplumber 從 `invoice_nov2026.pdf` 抓出表格
2. 清理數字：去掉千分位逗號與 `NT$`，轉成真正的數字
3. 逐筆驗算 `金額 = 數量 × 單價`，不符的標示 `CHECK`（這份範例 8 筆全數相符）
4. 輸出 `invoice_clean.xlsx`：標題列上色、金額千分位格式、最後一列有總計

`create_sample_pdf.py` 可以重新產生範例 PDF（reportlab）。

## 怎麼跑 / How to run

```bash
pip install pdfplumber pandas openpyxl reportlab
python create_sample_pdf.py   # 產生 invoice_nov2026.pdf（已附在專案裡，可跳過）
python extract_pdf_table.py
```

- 輸入：`invoice_nov2026.pdf`（1 張發票，8 筆進貨）
- 輸出：`invoice_clean.xlsx`

## 成果 / Before & after

| 項目 | 結果 |
| --- | --- |
| 擷取筆數 | 8 筆 |
| 金額驗算 | 8 筆 OK，0 筆不符 |
| 總金額 | NT$147,200 |
| 交付物 | 一份格式化 Excel：明細 + 驗算欄 + 總計 |

備註：範例 PDF 用英文商品名，是為了讓 PDF 不需中文字型就能正常顯示；擷取本身與語言無關，中文表格用同一個流程一樣可以抓（pdfplumber 抓的是文字，不是字型）。
