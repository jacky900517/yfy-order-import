# 訂單匯入檔的格式

`scripts/parse_yfy_order.py` 寫出的 JSON；系統（ShedenOrganic）永豐餘頁「訂單」分頁的「匯入訂貨單」讀這個格式（系統 repo 的 `docs/channel-orders.js`，`channelOrderImportPlan`）。
改格式時兩邊要一起改，並把 `version` 加一。

```json
{
  "format": "sheden-channel-orders-import",
  "version": 1,
  "channel": "永豐餘",
  "sourceFile": "原始訂貨單的檔名",
  "weekStart": "2026-11-30",
  "days": [
    {
      "date": "2026-11-30",
      "label": "11/30 週一到貨三貴",
      "solarDays": [{"slot": 1, "code": "#57"}, {"slot": 2, "code": "#51"}],
      "orders": [
        {"point": "yfy:greenSafe", "slot": 1, "itemId": 27, "quantity": 100, "name": "有機A菜(零售)", "code": "FAA0209TWBZ"}
      ],
      "totals": {"一般": 1066, "百寶": 127, "裸菜": 0}
    }
  ]
}
```

- `weekStart`：那一週的週一；`days[].date` 都要在這一週內。
- `solarDays`：這個出貨日的太陽日，`slot` 是第幾個（1 起算），`code` 是代號。
- `orders[].point`：送貨點的來源代號（不是編號，因為各環境的送貨點編號不同）——
  `yfy:greenSafe` 一般、`yfy:greenSafeBaibao` 百寶、`yfy:loose` 裸菜（裸菜的 `slot` 固定 1，數量是公斤）。
- `orders[].itemId`：品項主檔的 `item_id`。`name`、`code` 是對方表上的品名與項目代碼，只給人核對，匯入時不使用。
- `orders[].variant`（選填）：這個通路把品項細分時是第幾種（例如羽衣 `itemId` 32：`variant` 1 捲葉羽衣甘藍、2 恐龍葉羽衣甘藍）。
  沒有細分的品項不帶這一欄。編號是系統裡通路價格頁「這個通路的品名」的細分編號；頁面匯入時會確認這個編號存在。
- `totals`：各送貨點的合計，頁面匯入後用來提示「共幾包」。

頁面匯入時：只取代匯入檔裡有的出貨日的數量與太陽日代號；轉型勾選不動；匯入後是「尚未保存」，使用者檢查後自己保存。
