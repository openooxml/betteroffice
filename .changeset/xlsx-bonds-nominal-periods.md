---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

`PRICE`, `YIELD`, `DURATION`, `MDURATION`, `ODDLPRICE` and `ODDLYIELD` give Excel's values on the actual/360 and actual/365 day counts (basis 2 and 3). `PRICE` takes simple interest when one coupon is left, as Excel does.
