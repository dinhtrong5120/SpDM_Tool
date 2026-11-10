# Phân tích lần thay bảng bookmark ngày 10/11/2026

Nguồn đối chiếu là các sheet `Summary`, `Backup_before`, `Targets` và `Planned_rows` trong [bookmark_replace_20261110_034759_222111.xlsx](/Users/TrongKieu/untitled/XX0_SPDM-Backend-/utils/output/bookmark_replace/bookmark_replace_20261110_034759_222111.xlsx). Trạng thái `COMMITTED` trên `spdm@localhost` xác nhận lần chạy ghi dữ liệu đã hoàn tất.

## Đối chiếu số dòng

| Giai đoạn | Số bookmark | Số dòng category | Thay đổi dòng category |
| --- | ---: | ---: | ---: |
| Bảng trước khi chạy | 775 | 5.019 | — |
| Giữ các bookmark xuất hiện trong query | 728 | 4.678 | −341 |
| Chọn một giá trị cho mỗi category bằng `MAX()` | 728 | 4.368 | −310 |
| Gộp bookmark trùng sau khi chọn giá trị | 644 | 3.864 | −504 |

Tổng giảm **1.155 dòng category**. `DELETE FROM bookmark` xoá toàn bộ **5.019** dòng vì script chạy chế độ thay bảng. Script sau đó chèn lại **3.864** dòng, gồm sáu category cho mỗi bookmark. Số `bookmark_number` mới được đánh lại theo từng user. Có nhiều giá trị trong một category chỉ cho thấy query đã chọn một trong các giá trị cũ. Báo cáo không xác định giá trị nào user muốn giữ.

Nếu so chính xác cả bốn cột `(employee_number, bookmark_number, category, value)`, có **2.943** dòng xuất hiện ở cả hai bản, **2.076** dòng chỉ có trong bản cũ và **921** dòng chỉ có trong bản mới. So sánh này bao gồm cả thay đổi do đánh lại số bookmark.

Trước khi chạy có 177 user có bookmark. Sau khi chạy còn 175. Hai user có bookmark trong bản cũ nhưng không có dòng nào được chèn lại là `KNT06610`, `N204725`.

## 47 bookmark không xuất hiện trong query

Danh sách dưới đây được xác định bằng cách lấy cặp `(employee_number, bookmark_number)` trong `Backup_before` và loại các cặp `(Username, source_bookmark_number)` đã có trong `Targets`. Có **341 dòng category** thuộc **47 bookmark của 23 user**. Trong số đó, **1** bookmark thiếu category và **8** bookmark có nhiều giá trị trong ít nhất một category.

Query yêu cầu `INNER JOIN` thành công với project theo Project, Powertrain, Destination, Drivetrain và Lot sau khi gom bằng `MAX()`. Workbook chỉ lưu kết quả khớp và dữ liệu cũ của bảng bookmark. Do đó, ngoài trường hợp thiếu Powertrain có thể thấy trực tiếp, workbook chưa đủ để xác định cột hoặc bảng danh mục nào làm từng tổ hợp bị loại tại thời điểm chạy.


| Username | Bookmark cũ | Dòng cũ | Powertrain | Project | Destination ID | Drivetrain ID | Lot ID | Phase ID | Category thiếu | Category nhiều giá trị |
| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| BSN00147 | 2 | 11 | HEV · ICE | H62B · P13C | 11 · 2 | 1 | 11 · 13 | 25 · 9 | — | Powertrain, Project, Destination ID, Lot ID, Phase ID |
| BSN00147 | 4 | 10 | BEV · HEV | [J32V]_shadow · WC2E | 1 | 1 | 11 · 4 | 23 · 3 | — | Powertrain, Project, Lot ID, Phase ID |
| BSN00147 | 5 | 11 | BEV · HEV | [J32V] · WC2E | 1 | 1 · 2 | 11 · 4 | 19 · 3 | — | Powertrain, Project, Drivetrain ID, Lot ID, Phase ID |
| IEG00072 | 5 | 6 | HEV | P13C | 11 | 1 | 11 | 25 | — | — |
| KNT06610 | 1 | 6 | HEV | P13C | 1 | 1 | 1 | 17 | — | — |
| KNT07244 | 1 | 5 | — | [J32V] | 1 | 1 | 11 | 15 | Powertrain | — |
| KNT18051 | 3 | 10 | HEV · ICE | H62B · P62A · P62C | 2 | 1 · 2 | 4 | 30 | — | Powertrain, Project, Drivetrain ID |
| N184567 | 1 | 37 | BEV · HEV · ICE · PHEV | [H61P] · [J32V] · [J32V]_shadow · [J32V]_Test · [X-TERRA] · D-SUV · P02H · P13C | 1 · 101 · 102 · 11 · 2 · 7 | 1 · 2 | 1 · 11 · 12 · 2 · 4 | 15 · 16 · 17 · 20 · 21 · 22 · 24 · 25 · 27 · 4 · 6 · 7 | — | Powertrain, Project, Destination ID, Drivetrain ID, Lot ID, Phase ID |
| N185839 | 7 | 6 | HEV | [P13C](HEV) | 101 | 2 | 11 | 27 | — | — |
| N185839 | 8 | 6 | HEV | [P13C](HEV) | 101 | 1 | 11 | 27 | — | — |
| N193753 | 2 | 11 | HEV | [J32V] · P13C | 1 · 2 | 1 · 2 | 1 · 11 | 17 · 3 | — | Project, Destination ID, Drivetrain ID, Lot ID, Phase ID |
| N194000 | 15 | 6 | HEV | [P13C](HEV) | 101 | 2 | 11 | 27 | — | — |
| N194143 | 9 | 6 | HEV | CLW_[P13C](HEV_MR20k) | 101 | 2 | 11 | 16 | — | — |
| N195167 | 9 | 6 | HEV | P13C | 11 | 1 | 11 | 25 | — | — |
| N196270 | 11 | 6 | ICE | P13C | 101 | 1 | 11 | 27 | — | — |
| N196695 | 17 | 6 | HEV | CLW_[P13C](HEV_MR20k) | 101 | 2 | 11 | 16 | — | — |
| N196695 | 18 | 6 | HEV | CLW_[P13C](HEV_MR20k) | 102 | 1 | 11 | 16 | — | — |
| N196695 | 19 | 6 | HEV | CLW_[P13C](HEV_MR20k) | 102 | 1 | 11 | 16 | — | — |
| N196695 | 20 | 6 | HEV | CLW_[P13C](HEV_MR20k) | 102 | 2 | 11 | 16 | — | — |
| N196695 | 21 | 6 | HEV | CLW_[L21C](HEV_MR20k) | 102 | 1 | 11 | 16 | — | — |
| N196959 | 11 | 6 | HEV | CLW_[P13C](HEV_MR20k) | 101 | 2 | 11 | 16 | — | — |
| N196959 | 13 | 6 | HEV | CLW_[P13C](HEV_MR20k) | 102 | 1 | 11 | 16 | — | — |
| N196959 | 14 | 6 | HEV | CLW_[P13C](HEV_MR20k) | 102 | 2 | 11 | 16 | — | — |
| N196959 | 15 | 6 | HEV | CLW_[P02H](HEV_HR14) | 110 | 1 | 11 | 16 | — | — |
| N196959 | 16 | 6 | HEV | CLW_[P02H](HEV_HR14) | 110 | 2 | 11 | 16 | — | — |
| N196959 | 17 | 6 | HEV | CLW_[B13G](HEV_HR14) | 110 | 1 | 11 | 16 | — | — |
| N196959 | 18 | 6 | HEV | CLW_[B13G](HEV_HR14) | 110 | 2 | 11 | 16 | — | — |
| N196959 | 19 | 6 | HEV | CLW_[L21C](HEV_MR20k) | 102 | 1 | 11 | 16 | — | — |
| N196959 | 23 | 6 | HEV | CLW_[P02H](HEV_HR14) | 102 | 1 | 11 | 16 | — | — |
| N196994 | 2 | 9 | HEV | P13C e-POWER L | 2 | 1 · 2 | 1 · 4 | 17 · 6 | — | Drivetrain ID, Lot ID, Phase ID |
| N198586 | 1 | 6 | HEV | P13C | 11 | 1 | 11 | 25 | — | — |
| N200173 | 3 | 6 | HEV | P13C | 2 | 2 | 4 | 6 | — | — |
| N200173 | 6 | 6 | HEV | P13C | 11 | 1 | 11 | 25 | — | — |
| N202551 | 8 | 6 | HEV | P13C | 11 | 1 | 11 | 25 | — | — |
| N203915 | 5 | 9 | BEV · HEV · PHEV | [J32V] | 1 | 1 · 2 | 11 | 3 | — | Powertrain, Drivetrain ID |
| N204725 | 1 | 6 | HEV | P13C | 1 | 1 | 1 | 17 | — | — |
| N207513 | 1 | 6 | HEV | CLW_[P13C](HEV_MR20k) | 101 | 2 | 11 | 16 | — | — |
| N207513 | 2 | 6 | HEV | CLW_[P13C](HEV_MR20k) | 102 | 2 | 11 | 16 | — | — |
| N207513 | 3 | 6 | HEV | CLW_[L21C](HEV_MR20k) | 102 | 1 | 11 | 16 | — | — |
| N207513 | 8 | 6 | HEV | CLW_[P13C](HEV_MR20k) | 102 | 1 | 11 | 16 | — | — |
| N207513 | 9 | 6 | HEV | CLW_[P02H](HEV_HR14) | 110 | 1 | 11 | 16 | — | — |
| N207513 | 10 | 6 | HEV | CLW_[P02H](HEV_HR14) | 110 | 2 | 11 | 16 | — | — |
| N207513 | 11 | 6 | HEV | CLW_[B13G](HEV_HR14) | 110 | 1 | 11 | 16 | — | — |
| N207513 | 12 | 6 | HEV | CLW_[B13G](HEV_HR14) | 110 | 2 | 11 | 16 | — | — |
| N207513 | 14 | 6 | HEV | CLW_[P02H](HEV_HR14) | 102 | 1 | 11 | 16 | — | — |
| N912637 | 1 | 6 | HEV | CLW_[P13C](HEV_MR20k) | 101 | 2 | 11 | 16 | — | — |
| admin | 4 | 6 | HEV | CLW_[P13C](HEV_MR20k) | 101 | 2 | 11 | 16 | — | — |

## 84 bookmark cũ bị gộp vì trùng

84 dòng `SKIP_EXACT_DUPLICATE` đến từ **84 số bookmark cũ khác** với dòng được giữ. Sau khi query lấy một giá trị cho mỗi category, các dòng này có cùng nội dung bookmark với một dòng đã chọn của cùng user. Chúng được gộp vào **66 bookmark đích**, giảm **504 dòng category** ở bước này. Hai bookmark cũ có thể có dữ liệu gốc khác nhau trước khi `MAX()` chọn giá trị.


| Dòng query bị bỏ | Username | Bookmark cũ bị gộp | Bookmark cũ đại diện | Bookmark mới | Project | Destination | Drivetrain | Powertrain | Lot | Phase |
| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| 15 | BSN00147 | 9 | 8 | 5 | P13C e-POWER S | US | 4WD | HEV | UC-Lot | 性能レビュー |
| 25 | GWE00224 | 18 | 17 | 5 | [J32V] | JPN | 4WD | HEV | Pre-Pro | PTシステムレビュー#1 |
| 36 | JT60244 | 7 | 2 | 2 | [J32V] | JPN | 4WD | HEV | Pre-Pro | PTシステムレビュー#2 |
| 43 | KNT02911 | 3 | 2 | 2 | [J32V] | JPN | 4WD | HEV | Pre-Pro | PTシステムレビュー#1 |
| 68 | KNT07513 | 3 | 2 | 2 | [J32V] | JPN | 4WD | HEV | Pre-Pro | PTシステムレビュー#1 |
| 73 | KNT12274 | 37 | 35 | 1 | [J32V] | JPN | 2WD | HEV | Pre-Pro | PTシステムレビュー#1 |
| 74 | KNT12274 | 38 | 35 | 1 | [J32V] | JPN | 2WD | HEV | Pre-Pro | PTシステムレビュー#1 |
| 75 | KNT12274 | 39 | 35 | 1 | [J32V] | JPN | 2WD | HEV | Pre-Pro | PTシステムレビュー#1 |
| 88 | KNT18051 | 2 | 1 | 1 | P13C e-POWER S | US | 4WD | HEV | UC-Lot | 性能レビュー |
| 92 | KNT20094 | 3 | 2 | 1 | [J32V] | JPN | 2WD | HEV | Pre-Pro | PTシステムレビュー#1 |
| 109 | N158588 | 18 | 17 | 3 | [J32V] | JPN | 4WD | HEV | Pre-Pro | PTシステムレビュー#2 |
| 122 | N178382 | 3 | 2 | 1 | [J32V] | JPN | 4WD | HEV | Pre-Pro | PTシステムレビュー#1 |
| 124 | N178382 | 5 | 2 | 1 | [J32V] | JPN | 4WD | HEV | Pre-Pro | PTシステムレビュー#1 |
| 135 | N179231 | 4 | 3 | 2 | [J32V] | JPN | 2WD | HEV | Pre-Pro | PTシステムレビュー#1 |
| 136 | N179231 | 5 | 3 | 2 | [J32V] | JPN | 2WD | HEV | Pre-Pro | PTシステムレビュー#1 |
| 138 | N179231 | 7 | 3 | 2 | [J32V] | JPN | 2WD | HEV | Pre-Pro | PTシステムレビュー#1 |
| 147 | N181995 | 3 | 2 | 2 | [J32V] | JPN | 2WD | HEV | Pre-Pro | PTシステムレビュー#1 |
| 149 | N181995 | 5 | 4 | 3 | [J32V] | JPN | 4WD | HEV | Pre-Pro | PTシステムレビュー#2 |
| 171 | N183022 | 3 | 2 | 2 | [J32V] | JPN | 4WD | HEV | Pre-Pro | PTシステムレビュー#2 |
| 172 | N183022 | 4 | 2 | 2 | [J32V] | JPN | 4WD | HEV | Pre-Pro | PTシステムレビュー#2 |
| 173 | N183022 | 5 | 2 | 2 | [J32V] | JPN | 4WD | HEV | Pre-Pro | PTシステムレビュー#2 |
| 174 | N183022 | 6 | 2 | 2 | [J32V] | JPN | 4WD | HEV | Pre-Pro | PTシステムレビュー#2 |
| 175 | N183022 | 7 | 2 | 2 | [J32V] | JPN | 4WD | HEV | Pre-Pro | PTシステムレビュー#2 |
| 200 | N184941 | 2 | 1 | 1 | [H61P] | US | 4WD | HEV | UD-Lot | Frame電動化PT構想検討会 |
| 201 | N184941 | 3 | 1 | 1 | [H61P] | US | 4WD | HEV | UD-Lot | Frame電動化PT構想検討会 |
| 208 | N185615 | 4 | 3 | 3 | [X-TERRA] | US | 4WD | HEV | Pro-Proj | Frame電動化PT構想検討会 |
| 211 | N185685 | 2 | 1 | 1 | P13C e-POWER S | US | 4WD | HEV | UC-Lot | 性能レビュー |
| 212 | N185685 | 3 | 1 | 1 | P13C e-POWER S | US | 4WD | HEV | UC-Lot | 性能レビュー |
| 217 | N185765 | 3 | 2 | 2 | [J32V] | JPN | 4WD | HEV | Pre-Pro | 中間確認会#1 |
| 239 | N186849 | 2 | 1 | 1 | [J32V] | JPN | 2WD | HEV | Pre-Pro | PTシステムレビュー#1 |
| 253 | N187242 | 2 | 1 | 1 | [J32V] | JPN | 4WD | HEV | Pre-Pro | 中間確認会#1 |
| 265 | N187487 | 13 | 12 | 10 | P13C e-POWER S | US | 4WD | HEV | UC-Lot | 性能レビュー |
| 273 | N188263 | 3 | 2 | 2 | WC2E | JPN | 2WD | BEV | UC-Lot | UC_DCS[N2] |
| 283 | N188366 | 2 | 1 | 1 | [J32V] | JPN | 4WD | HEV | Pre-Pro | PTシステムレビュー#1 |
| 292 | N189293 | 3 | 2 | 1 | [J32V] | JPN | 2WD | HEV | Pre-Pro | PTシステムレビュー#1 |
| 294 | N189293 | 5 | 4 | 2 | P13C e-POWER S | US | 4WD | HEV | UC-Lot | 性能レビュー |
| 300 | N189397 | 2 | 1 | 1 | [J32V] | JPN | 4WD | HEV | Pre-Pro | PTシステムレビュー#1 |
| 307 | N190166 | 3 | 2 | 2 | [J32V] | JPN | 2WD | HEV | Pre-Pro | 中間確認会#1 |
| 310 | N190166 | 10 | 9 | 4 | P13C e-POWER S | US | 4WD | HEV | UC-Lot | 性能レビュー |
| 313 | N190248 | 2 | 1 | 1 | P62C | US | 4WD | HEV | UC-Lot | PTシステムレビュー |
| 318 | N191073 | 2 | 1 | 1 | [J32V] | JPN | 4WD | HEV | Pre-Pro | PTシステムレビュー#1 |
| 319 | N191073 | 3 | 1 | 1 | [J32V] | JPN | 4WD | HEV | Pre-Pro | PTシステムレビュー#1 |
| 320 | N191073 | 4 | 1 | 1 | [J32V] | JPN | 4WD | HEV | Pre-Pro | PTシステムレビュー#1 |
| 322 | N191073 | 6 | 5 | 2 | [J32V] | JPN | 4WD | HEV | Pre-Pro | PTシステムレビュー#2 |
| 324 | N191089 | 2 | 1 | 1 | [H61P] | US | 4WD | HEV | UD-Lot | Frame電動化PT構想検討会 |
| 336 | N192729 | 2 | 1 | 1 | P62C | US | 4WD | HEV | UC-Lot | PTシステムレビュー |
| 339 | N192762 | 2 | 1 | 1 | WC2E | JPN | 2WD | BEV | UC-Lot | DCS [N′] |
| 344 | N193153 | 5 | 2 | 2 | [J32V] | JPN | 4WD | HEV | Pre-Pro | PTシステムレビュー#1 |
| 363 | N194000 | 8 | 5 | 4 | P62C | US | 4WD | HEV | UC-Lot | PTシステムレビュー |
| 364 | N194000 | 9 | 5 | 4 | P62C | US | 4WD | HEV | UC-Lot | PTシステムレビュー |
| 366 | N194000 | 11 | 10 | 7 | P13C e-POWER S | US | 4WD | HEV | UC-Lot | 性能レビュー |
| 367 | N194000 | 12 | 10 | 7 | P13C e-POWER S | US | 4WD | HEV | UC-Lot | 性能レビュー |
| 377 | N194046 | 3 | 2 | 1 | [J32V] | JPN | 4WD | HEV | Pre-Pro | PTシステムレビュー#1 |
| 381 | N194143 | 4 | 1 | 1 | [J32V] | JPN | 2WD | HEV | Pre-Pro | PTシステムレビュー#1 |
| 384 | N194143 | 7 | 6 | 5 | [J32V] | JPN | 4WD | HEV | Pre-Pro | PTシステムレビュー#2 |
| 397 | N194768 | 2 | 1 | 1 | [Kei] | JPN | 4WD | BEV | Pre-Pro | PT構想審査 |
| 402 | N195167 | 6 | 5 | 2 | [J32V] | JPN | 4WD | HEV | Pre-Pro | 中間確認会#2 |
| 404 | N195167 | 8 | 7 | 3 | [J32V] | JPN | 4WD | HEV | Pre-Pro | PTシステムレビュー#1 |
| 408 | N195167 | 13 | 12 | 6 | [J32V] | JPN | 4WD | HEV | Pre-Pro | PTシステムレビュー#2 |
| 417 | N196270 | 17 | 13 | 1 | P62C | US | 4WD | HEV | UC-Lot | 性能レビュー |
| 437 | N196695 | 23 | 15 | 15 | CLW_[L21C](HEV_MR20k) | US/CAN | 2WD | HEV | Pre-Pro | 中間確認会#2 |
| 461 | N198586 | 4 | 3 | 2 | [J32V] | JPN | 4WD | HEV | Pre-Pro | PTシステムレビュー#2 |
| 462 | N198586 | 5 | 3 | 2 | [J32V] | JPN | 4WD | HEV | Pre-Pro | PTシステムレビュー#2 |
| 463 | N198586 | 6 | 3 | 2 | [J32V] | JPN | 4WD | HEV | Pre-Pro | PTシステムレビュー#2 |
| 473 | N200173 | 14 | 13 | 7 | [J32V] | JPN | 4WD | HEV | Pre-Pro | PTシステムレビュー#2 |
| 479 | N200236 | 6 | 3 | 3 | P62C | US | 4WD | HEV | UC-Lot | PTシステムレビュー |
| 480 | N200236 | 7 | 4 | 4 | P62D | US | 4WD | HEV | UC-Lot | PTシステムレビュー |
| 493 | N201344 | 3 | 2 | 2 | P13C e-POWER S | US | 4WD | HEV | UC-Lot | 性能レビュー |
| 503 | N202551 | 6 | 4 | 3 | [J32V] | JPN | 4WD | HEV | Pre-Pro | 中間確認会#2 |
| 508 | N203915 | 7 | 6 | 3 | P13C e-POWER S | US | 2WD | HEV | UC-Lot | 性能レビュー |
| 517 | N204716 | 7 | 2 | 2 | P62C | US | 4WD | HEV | UC-Lot | PTシステムレビュー |
| 526 | N204744 | 3 | 2 | 2 | [J32V] | JPN | 4WD | HEV | Pre-Pro | PTシステムレビュー#2 |
| 537 | N205897 | 4 | 1 | 1 | WC2E | JPN | 2WD | BEV | UC-Lot | DCS [N′] |
| 544 | N206253 | 2 | 1 | 1 | P62C | US | 4WD | HEV | UC-Lot | PTシステムレビュー |
| 554 | N206661 | 4 | 1 | 1 | P62C | US | 4WD | HEV | UC-Lot | PTシステムレビュー |
| 565 | N207276 | 2 | 1 | 1 | P62C | US | 4WD | HEV | UC-Lot | PTシステムレビュー |
| 573 | N207513 | 15 | 6 | 2 | CLW_[L21C](HEV_MR20k) | US/CAN | 2WD | HEV | Pre-Pro | 中間確認会#2 |
| 590 | N208088 | 2 | 1 | 1 | [J32V] | JPN | 4WD | HEV | Pre-Pro | 中間確認会#2 |
| 606 | N209372 | 2 | 1 | 1 | [J32V] | JPN | 2WD | HEV | Pre-Pro | PTシステムレビュー#1 |
| 607 | N209372 | 3 | 1 | 1 | [J32V] | JPN | 2WD | HEV | Pre-Pro | PTシステムレビュー#1 |
| 609 | N209372 | 5 | 4 | 2 | [J32V] | JPN | 2WD | HEV | Pre-Pro | PTシステムレビュー#2 |
| 651 | N911859 | 8 | 7 | 5 | WC2E | JPN | 2WD | BEV | UC-Lot | UC_DCS[N2] |
| 665 | N912277 | 2 | 1 | 1 | [H61P] | US | 4WD | HEV | UD-Lot | Frame電動化PT構想検討会 |
| 672 | N912277 | 9 | 6 | 5 | P62C | US | 4WD | HEV | UC-Lot | PTシステムレビュー |

## 2 dòng query thêm do khớp nhiều project

Mỗi trường hợp dưới đây là **một bookmark cũ** xuất hiện hai lần vì khớp hai `project_id`. Hai dòng chỉ khác dữ liệu hiển thị và cùng trỏ về một bookmark mới. Vì vậy, hai dòng này giải thích chênh lệch từ **730 dòng query** xuống **728 bookmark nguồn**, không làm giảm thêm 12 dòng category.


| Username | Bookmark cũ | Bookmark mới | Project ID dòng đại diện | Body type dòng đại diện | Project ID dòng gộp | Body type dòng gộp |
| --- | --- | --- | --- | --- | --- | --- |
| BSN00147 | 3 | 2 | 1001 | SUV | 1035 | Hatch |
| N505919 | 9 | 7 | 1001 | SUV | 1035 | Hatch |

## 310 giá trị category không được chọn

Các dòng sau thuộc **173 bookmark cũ** đã xuất hiện trong query. Mỗi dòng ghi một giá trị cũ bị bỏ khi `MAX()` chỉ chọn một giá trị trong category. Đối chiếu cột giá trị chọn từ `Planned_rows` qua số bookmark mới.


| Category | Số giá trị bị bỏ |
| --- | --- |
| Powertrain | 3 |
| Project | 50 |
| Destination ID | 19 |
| Drivetrain ID | 118 |
| Lot ID | 30 |
| Phase ID | 90 |

| Username | Bookmark cũ | Bookmark mới | Category | Giá trị cũ bị bỏ | Giá trị được chọn |
| --- | --- | --- | --- | --- | --- |
| BIF00799 | 2 | 2 | Project | [H61P] | P62E |
| BIF00799 | 2 | 2 | Project | P62C | P62E |
| BIF00799 | 2 | 2 | Project | P62D | P62E |
| BIF00799 | 2 | 2 | Lot ID | 2 | 4 |
| BIF00799 | 2 | 2 | Phase ID | 21 | 30 |
| BSN00147 | 3 | 2 | Project | P13C | TEST_01 |
| BSN00147 | 3 | 2 | Phase ID | 28 | 6 |
| BSN00147 | 6 | 3 | Drivetrain ID | 1 | 2 |
| BSN00147 | 6 | 3 | Phase ID | 15 | 4 |
| BSN00147 | 6 | 3 | Phase ID | 16 | 4 |
| BSN00147 | 6 | 3 | Phase ID | 3 | 4 |
| BSN00147 | 7 | 4 | Project | [J32V] | P62C |
| BSN00147 | 7 | 4 | Destination ID | 1 | 2 |
| BSN00147 | 7 | 4 | Drivetrain ID | 1 | 2 |
| BSN00147 | 7 | 4 | Lot ID | 11 | 4 |
| BSN00147 | 7 | 4 | Phase ID | 30 | 4 |
| BSN00147 | 8 | 5 | Project | [J32V] | P13C e-POWER S |
| BSN00147 | 8 | 5 | Destination ID | 1 | 2 |
| BSN00147 | 8 | 5 | Drivetrain ID | 1 | 2 |
| BSN00147 | 8 | 5 | Lot ID | 11 | 4 |
| BSN00147 | 8 | 5 | Phase ID | 4 | 6 |
| BSN00147 | 9 | 5 | Project | [J32V]_Test | P13C e-POWER S |
| BSN00147 | 9 | 5 | Destination ID | 1 | 2 |
| BSN00147 | 9 | 5 | Drivetrain ID | 1 | 2 |
| BSN00147 | 9 | 5 | Lot ID | 12 | 4 |
| BSN00147 | 9 | 5 | Phase ID | 3 | 6 |
| GWE00224 | 18 | 5 | Drivetrain ID | 1 | 2 |
| JT60244 | 1 | 1 | Drivetrain ID | 1 | 2 |
| JT60244 | 2 | 2 | Drivetrain ID | 1 | 2 |
| JT60244 | 2 | 2 | Phase ID | 3 | 4 |
| JT60244 | 6 | 3 | Drivetrain ID | 1 | 2 |
| JT60244 | 7 | 2 | Drivetrain ID | 1 | 2 |
| JT60244 | 7 | 2 | Phase ID | 3 | 4 |
| KNT02808 | 1 | 1 | Drivetrain ID | 1 | 2 |
| KNT02808 | 2 | 2 | Drivetrain ID | 1 | 2 |
| KNT02974 | 1 | 1 | Drivetrain ID | 1 | 2 |
| KNT02974 | 3 | 2 | Drivetrain ID | 1 | 2 |
| KNT02974 | 4 | 3 | Drivetrain ID | 1 | 2 |
| KNT02974 | 5 | 4 | Drivetrain ID | 1 | 2 |
| KNT04885 | 2 | 2 | Drivetrain ID | 1 | 2 |
| KNT05697 | 3 | 3 | Drivetrain ID | 1 | 2 |
| KNT07244 | 5 | 3 | Drivetrain ID | 1 | 2 |
| KNT07244 | 7 | 5 | Drivetrain ID | 1 | 2 |
| KNT07513 | 1 | 1 | Drivetrain ID | 1 | 2 |
| KNT07513 | 1 | 1 | Phase ID | 14 | 19 |
| KNT07513 | 3 | 2 | Phase ID | 22 | 3 |
| KNT16931 | 1 | 1 | Drivetrain ID | 1 | 2 |
| KNT16931 | 1 | 1 | Lot ID | 11 | 12 |
| KNT16931 | 3 | 3 | Drivetrain ID | 1 | 2 |
| KNT16931 | 3 | 3 | Phase ID | 3 | 4 |
| KNT16931 | 4 | 4 | Drivetrain ID | 1 | 2 |
| KNT18051 | 1 | 1 | Drivetrain ID | 1 | 2 |
| KNT18051 | 2 | 1 | Drivetrain ID | 1 | 2 |
| KNT18524 | 1 | 1 | Drivetrain ID | 1 | 2 |
| KNT20094 | 4 | 2 | Drivetrain ID | 1 | 2 |
| KNT21123 | 1 | 1 | Drivetrain ID | 1 | 2 |
| N158588 | 18 | 3 | Drivetrain ID | 1 | 2 |
| N177445 | 1 | 1 | Phase ID | 3 | 30 |
| N178234 | 2 | 2 | Project | [H61P] | P62E |
| N178234 | 2 | 2 | Project | [X-TERRA] | P62E |
| N178234 | 2 | 2 | Project | P62C | P62E |
| N178234 | 2 | 2 | Project | P62D | P62E |
| N178382 | 2 | 1 | Drivetrain ID | 1 | 2 |
| N178382 | 3 | 1 | Drivetrain ID | 1 | 2 |
| N178382 | 7 | 4 | Project | [P13C](HEV) | P13C e-POWER S |
| N178382 | 7 | 4 | Destination ID | 101 | 2 |
| N178382 | 7 | 4 | Lot ID | 11 | 4 |
| N178382 | 7 | 4 | Phase ID | 27 | 6 |
| N179231 | 8 | 4 | Project | P62C | P62E |
| N179231 | 8 | 4 | Phase ID | 3 | 30 |
| N181995 | 5 | 3 | Drivetrain ID | 1 | 2 |
| N182002 | 1 | 1 | Drivetrain ID | 1 | 2 |
| N182403 | 1 | 1 | Drivetrain ID | 1 | 2 |
| N183012 | 1 | 1 | Phase ID | 15 | 16 |
| N183012 | 2 | 2 | Drivetrain ID | 1 | 2 |
| N183022 | 1 | 1 | Phase ID | 3 | 4 |
| N183022 | 2 | 2 | Drivetrain ID | 1 | 2 |
| N183022 | 2 | 2 | Phase ID | 3 | 4 |
| N183022 | 3 | 2 | Phase ID | 3 | 4 |
| N183022 | 4 | 2 | Phase ID | 3 | 4 |
| N184453 | 2 | 2 | Drivetrain ID | 1 | 2 |
| N184567 | 2 | 1 | Lot ID | 11 | 12 |
| N184567 | 2 | 1 | Phase ID | 20 | 4 |
| N184567 | 2 | 1 | Phase ID | 24 | 4 |
| N184567 | 2 | 1 | Phase ID | 3 | 4 |
| N184567 | 3 | 2 | Drivetrain ID | 1 | 2 |
| N184567 | 3 | 2 | Phase ID | 3 | 4 |
| N185615 | 1 | 1 | Powertrain | BEV | HEV |
| N185615 | 5 | 4 | Phase ID | 3 | 30 |
| N185685 | 1 | 1 | Project | CLW_[P13C](HEV) | P13C e-POWER S |
| N185685 | 1 | 1 | Destination ID | 101 | 2 |
| N185685 | 1 | 1 | Drivetrain ID | 1 | 2 |
| N185685 | 1 | 1 | Lot ID | 11 | 4 |
| N185685 | 1 | 1 | Phase ID | 27 | 6 |
| N185685 | 2 | 1 | Project | [P13C](HEV) | P13C e-POWER S |
| N185685 | 2 | 1 | Project | CLW_[P13C](HEV) | P13C e-POWER S |
| N185685 | 2 | 1 | Destination ID | 101 | 2 |
| N185685 | 2 | 1 | Drivetrain ID | 1 | 2 |
| N185685 | 2 | 1 | Lot ID | 11 | 4 |
| N185685 | 2 | 1 | Phase ID | 27 | 6 |
| N185685 | 3 | 1 | Drivetrain ID | 1 | 2 |
| N185685 | 4 | 2 | Project | P13C e-POWER S | P33C |
| N185765 | 2 | 2 | Drivetrain ID | 1 | 2 |
| N185765 | 5 | 3 | Drivetrain ID | 1 | 2 |
| N185765 | 6 | 4 | Drivetrain ID | 1 | 2 |
| N185765 | 7 | 5 | Drivetrain ID | 1 | 2 |
| N185765 | 8 | 6 | Drivetrain ID | 1 | 2 |
| N186849 | 3 | 2 | Project | [J32V] | P62C |
| N186849 | 3 | 2 | Destination ID | 1 | 2 |
| N186849 | 3 | 2 | Lot ID | 11 | 4 |
| N186849 | 3 | 2 | Phase ID | 30 | 4 |
| N186976 | 1 | 1 | Project | [Kei] | WC2E |
| N186976 | 1 | 1 | Drivetrain ID | 1 | 2 |
| N186976 | 1 | 1 | Lot ID | 11 | 4 |
| N186976 | 1 | 1 | Phase ID | 14 | 19 |
| N187242 | 1 | 1 | Drivetrain ID | 1 | 2 |
| N187242 | 2 | 1 | Drivetrain ID | 1 | 2 |
| N187331 | 1 | 1 | Drivetrain ID | 1 | 2 |
| N187487 | 11 | 9 | Project | [J32V] | P62C |
| N187487 | 11 | 9 | Destination ID | 1 | 2 |
| N187487 | 11 | 9 | Lot ID | 11 | 4 |
| N187487 | 11 | 9 | Phase ID | 30 | 4 |
| N187487 | 12 | 10 | Drivetrain ID | 1 | 2 |
| N188263 | 1 | 1 | Drivetrain ID | 1 | 2 |
| N188366 | 1 | 1 | Drivetrain ID | 1 | 2 |
| N189293 | 4 | 2 | Drivetrain ID | 1 | 2 |
| N189322 | 1 | 1 | Drivetrain ID | 1 | 2 |
| N189322 | 1 | 1 | Phase ID | 14 | 19 |
| N189397 | 1 | 1 | Drivetrain ID | 1 | 2 |
| N189397 | 2 | 1 | Drivetrain ID | 1 | 2 |
| N190166 | 4 | 3 | Lot ID | 11 | 12 |
| N190166 | 9 | 4 | Drivetrain ID | 1 | 2 |
| N190248 | 1 | 1 | Phase ID | 3 | 30 |
| N191073 | 1 | 1 | Drivetrain ID | 1 | 2 |
| N191073 | 2 | 1 | Drivetrain ID | 1 | 2 |
| N191073 | 3 | 1 | Drivetrain ID | 1 | 2 |
| N191073 | 4 | 1 | Drivetrain ID | 1 | 2 |
| N191073 | 5 | 2 | Drivetrain ID | 1 | 2 |
| N191073 | 5 | 2 | Phase ID | 3 | 4 |
| N191073 | 6 | 2 | Drivetrain ID | 1 | 2 |
| N192139 | 2 | 2 | Drivetrain ID | 1 | 2 |
| N192729 | 1 | 1 | Phase ID | 3 | 30 |
| N193153 | 2 | 2 | Drivetrain ID | 1 | 2 |
| N193153 | 3 | 3 | Drivetrain ID | 1 | 2 |
| N193402 | 1 | 1 | Drivetrain ID | 1 | 2 |
| N193402 | 2 | 2 | Drivetrain ID | 1 | 2 |
| N193402 | 3 | 3 | Drivetrain ID | 1 | 2 |
| N193753 | 1 | 1 | Project | P13C e-POWER S | P33C |
| N193753 | 1 | 1 | Drivetrain ID | 1 | 2 |
| N193753 | 3 | 2 | Project | P13C | P13C e-POWER S |
| N193753 | 4 | 3 | Project | P13C | P13C e-POWER S |
| N194000 | 5 | 4 | Project | [H61P] | P62C |
| N194000 | 5 | 4 | Lot ID | 2 | 4 |
| N194000 | 5 | 4 | Phase ID | 21 | 30 |
| N194000 | 5 | 4 | Phase ID | 3 | 30 |
| N194000 | 8 | 4 | Project | Frame_test_0519-0529 | P62C |
| N194000 | 8 | 4 | Lot ID | 11 | 4 |
| N194000 | 8 | 4 | Phase ID | 3 | 30 |
| N194000 | 10 | 7 | Drivetrain ID | 1 | 2 |
| N194000 | 11 | 7 | Project | [J32V] | P13C e-POWER S |
| N194000 | 11 | 7 | Destination ID | 1 | 2 |
| N194000 | 11 | 7 | Lot ID | 11 | 4 |
| N194000 | 11 | 7 | Phase ID | 4 | 6 |
| N194000 | 12 | 7 | Project | Dummy_P62C | P13C e-POWER S |
| N194000 | 12 | 7 | Drivetrain ID | 1 | 2 |
| N194000 | 12 | 7 | Phase ID | 30 | 6 |
| N194000 | 13 | 8 | Project | P13C e-POWER S | P62C |
| N194000 | 13 | 8 | Phase ID | 31 | 6 |
| N194046 | 2 | 1 | Drivetrain ID | 1 | 2 |
| N194046 | 3 | 1 | Drivetrain ID | 1 | 2 |
| N194143 | 3 | 3 | Project | [H61P] | P62C |
| N194143 | 3 | 3 | Lot ID | 2 | 4 |
| N194143 | 3 | 3 | Phase ID | 21 | 30 |
| N194143 | 3 | 3 | Phase ID | 3 | 30 |
| N194143 | 5 | 4 | Project | [J32V] | P62C |
| N194143 | 5 | 4 | Destination ID | 1 | 2 |
| N194143 | 5 | 4 | Drivetrain ID | 1 | 2 |
| N194143 | 5 | 4 | Lot ID | 11 | 4 |
| N194143 | 5 | 4 | Phase ID | 31 | 4 |
| N194143 | 6 | 5 | Drivetrain ID | 1 | 2 |
| N194143 | 6 | 5 | Phase ID | 3 | 4 |
| N194150 | 1 | 1 | Project | [J32V] | P62C |
| N194150 | 1 | 1 | Destination ID | 1 | 2 |
| N194150 | 1 | 1 | Lot ID | 11 | 4 |
| N194150 | 1 | 1 | Phase ID | 30 | 4 |
| N194768 | 1 | 1 | Drivetrain ID | 1 | 2 |
| N194768 | 2 | 1 | Drivetrain ID | 1 | 2 |
| N195167 | 5 | 2 | Drivetrain ID | 1 | 2 |
| N195167 | 8 | 3 | Drivetrain ID | 1 | 2 |
| N195167 | 11 | 5 | Project | [J32V] | P62C |
| N195167 | 11 | 5 | Destination ID | 1 | 2 |
| N195167 | 11 | 5 | Drivetrain ID | 1 | 2 |
| N195167 | 11 | 5 | Lot ID | 11 | 4 |
| N195167 | 11 | 5 | Phase ID | 3 | 30 |
| N195167 | 12 | 6 | Drivetrain ID | 1 | 2 |
| N196270 | 13 | 1 | Project | P13C e-POWER S | P62C |
| N196270 | 13 | 1 | Drivetrain ID | 1 | 2 |
| N196270 | 13 | 1 | Phase ID | 3 | 6 |
| N196270 | 13 | 1 | Phase ID | 30 | 6 |
| N196270 | 15 | 2 | Project | P13C e-POWER S | P13C e-POWER S(TEST) |
| N196270 | 16 | 3 | Project | [J32V] | P62C |
| N196270 | 16 | 3 | Destination ID | 1 | 2 |
| N196270 | 16 | 3 | Drivetrain ID | 1 | 2 |
| N196270 | 16 | 3 | Lot ID | 11 | 4 |
| N196270 | 16 | 3 | Phase ID | 30 | 4 |
| N196270 | 17 | 1 | Project | P13C e-POWER S | P62C |
| N196270 | 17 | 1 | Drivetrain ID | 1 | 2 |
| N196270 | 17 | 1 | Phase ID | 30 | 6 |
| N196270 | 22 | 4 | Project | CLW_[P13C](HEV) | P13C e-POWER S |
| N196270 | 22 | 4 | Destination ID | 101 | 2 |
| N196270 | 22 | 4 | Lot ID | 11 | 4 |
| N196270 | 22 | 4 | Phase ID | 27 | 6 |
| N196695 | 1 | 1 | Drivetrain ID | 1 | 2 |
| N196695 | 1 | 1 | Phase ID | 3 | 4 |
| N196695 | 2 | 2 | Drivetrain ID | 1 | 2 |
| N196926 | 1 | 1 | Drivetrain ID | 1 | 2 |
| N196926 | 1 | 1 | Phase ID | 19 | 23 |
| N196994 | 1 | 1 | Drivetrain ID | 1 | 2 |
| N196994 | 1 | 1 | Phase ID | 3 | 4 |
| N196994 | 3 | 2 | Drivetrain ID | 1 | 2 |
| N198164 | 1 | 1 | Phase ID | 3 | 30 |
| N198586 | 2 | 1 | Phase ID | 3 | 4 |
| N198586 | 3 | 2 | Phase ID | 3 | 4 |
| N198586 | 4 | 2 | Phase ID | 3 | 4 |
| N198586 | 5 | 2 | Drivetrain ID | 1 | 2 |
| N198586 | 5 | 2 | Phase ID | 3 | 4 |
| N198586 | 6 | 2 | Drivetrain ID | 1 | 2 |
| N198586 | 7 | 3 | Drivetrain ID | 1 | 2 |
| N200173 | 14 | 7 | Drivetrain ID | 1 | 2 |
| N200173 | 14 | 7 | Phase ID | 3 | 4 |
| N200236 | 3 | 3 | Phase ID | 3 | 30 |
| N200236 | 4 | 4 | Project | P62C | P62D |
| N200236 | 4 | 4 | Phase ID | 3 | 30 |
| N201344 | 1 | 1 | Project | [P13C](HEV) | P13C e-POWER S |
| N201344 | 1 | 1 | Destination ID | 101 | 2 |
| N201344 | 1 | 1 | Lot ID | 11 | 4 |
| N201344 | 1 | 1 | Phase ID | 27 | 6 |
| N201344 | 2 | 2 | Project | [P13C](HEV) | P13C e-POWER S |
| N201344 | 2 | 2 | Destination ID | 101 | 2 |
| N201344 | 2 | 2 | Lot ID | 11 | 4 |
| N201344 | 2 | 2 | Phase ID | 27 | 6 |
| N201344 | 3 | 2 | Drivetrain ID | 1 | 2 |
| N202551 | 2 | 1 | Drivetrain ID | 1 | 2 |
| N202551 | 3 | 2 | Drivetrain ID | 1 | 2 |
| N202551 | 4 | 3 | Drivetrain ID | 1 | 2 |
| N202551 | 7 | 5 | Drivetrain ID | 1 | 2 |
| N203915 | 7 | 3 | Powertrain | BEV | HEV |
| N203915 | 7 | 3 | Project | [Kei] | P13C e-POWER S |
| N203915 | 7 | 3 | Destination ID | 1 | 2 |
| N203915 | 7 | 3 | Lot ID | 11 | 4 |
| N203915 | 7 | 3 | Phase ID | 2 | 6 |
| N203915 | 8 | 4 | Drivetrain ID | 1 | 2 |
| N204716 | 2 | 2 | Project | [H61P] | P62C |
| N204716 | 2 | 2 | Lot ID | 2 | 4 |
| N204716 | 2 | 2 | Phase ID | 21 | 30 |
| N204716 | 2 | 2 | Phase ID | 3 | 30 |
| N204716 | 3 | 3 | Drivetrain ID | 1 | 2 |
| N204744 | 1 | 1 | Drivetrain ID | 1 | 2 |
| N204744 | 1 | 1 | Phase ID | 22 | 3 |
| N204744 | 2 | 2 | Drivetrain ID | 1 | 2 |
| N204744 | 2 | 2 | Phase ID | 3 | 4 |
| N204744 | 3 | 2 | Drivetrain ID | 1 | 2 |
| N204744 | 3 | 2 | Phase ID | 3 | 4 |
| N204744 | 4 | 3 | Drivetrain ID | 1 | 2 |
| N204814 | 1 | 1 | Project | P62C | P62D |
| N204814 | 1 | 1 | Phase ID | 30 | 31 |
| N206253 | 1 | 1 | Phase ID | 3 | 30 |
| N206437 | 1 | 1 | Drivetrain ID | 1 | 2 |
| N206661 | 1 | 1 | Phase ID | 3 | 30 |
| N207267 | 1 | 1 | Project | CLW_[P13C](HEV) | P13C e-POWER S |
| N207267 | 1 | 1 | Destination ID | 101 | 2 |
| N207267 | 1 | 1 | Lot ID | 11 | 4 |
| N207267 | 1 | 1 | Phase ID | 27 | 6 |
| N207276 | 1 | 1 | Project | [H61P] | P62C |
| N207276 | 1 | 1 | Lot ID | 2 | 4 |
| N207276 | 1 | 1 | Phase ID | 21 | 30 |
| N207276 | 1 | 1 | Phase ID | 3 | 30 |
| N207551 | 1 | 1 | Drivetrain ID | 1 | 2 |
| N207551 | 1 | 1 | Phase ID | 3 | 4 |
| N207551 | 3 | 2 | Phase ID | 3 | 30 |
| N207551 | 4 | 3 | Project | P13C e-POWER S | P62C |
| N207551 | 4 | 3 | Drivetrain ID | 1 | 2 |
| N207551 | 4 | 3 | Phase ID | 30 | 6 |
| N208088 | 1 | 1 | Drivetrain ID | 1 | 2 |
| N208088 | 2 | 1 | Drivetrain ID | 1 | 2 |
| N208088 | 3 | 2 | Drivetrain ID | 1 | 2 |
| N208088 | 4 | 3 | Drivetrain ID | 1 | 2 |
| N209372 | 4 | 2 | Powertrain | BEV | HEV |
| N209372 | 4 | 2 | Phase ID | 3 | 4 |
| N505900 | 1 | 1 | Phase ID | 3 | 30 |
| N910944 | 1 | 1 | Drivetrain ID | 1 | 2 |
| N911859 | 8 | 5 | Phase ID | 19 | 23 |
| N912188 | 1 | 1 | Drivetrain ID | 1 | 2 |
| N912188 | 2 | 2 | Project | [Kei] | WC2E |
| N912188 | 2 | 2 | Drivetrain ID | 1 | 2 |
| N912188 | 2 | 2 | Lot ID | 11 | 4 |
| N912188 | 2 | 2 | Phase ID | 19 | 7 |
| N912189 | 1 | 1 | Drivetrain ID | 1 | 2 |
| N912277 | 6 | 5 | Phase ID | 3 | 30 |
| N912442 | 1 | 1 | Phase ID | 19 | 23 |
| N912618 | 4 | 2 | Phase ID | 3 | 30 |
| N912620 | 1 | 1 | Project | [H61P] | P62C |
| N912620 | 1 | 1 | Project | [X-TERRA] | P62C |
| N912620 | 1 | 1 | Lot ID | 1 | 4 |
| N912620 | 1 | 1 | Phase ID | 21 | 30 |
| N912640 | 1 | 1 | Phase ID | 3 | 30 |
| N912640 | 2 | 2 | Project | [J32V] | Frame_test_0519-0529 |
| N912640 | 2 | 2 | Destination ID | 1 | 2 |
| N912640 | 2 | 2 | Drivetrain ID | 1 | 2 |
| admin | 3 | 1 | Phase ID | 3 | 30 |
