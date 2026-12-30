# Quy trình tạo báo cáo Capacity hàng tháng

> **Đã được người rà soát phê duyệt.** Dùng tài liệu này làm căn cứ nghiệp vụ cho lần phát triển tiếp theo của Capacity HQ.

### Áp dụng trên ứng dụng web

- Chọn model và tính Lean riêng cho ASS và STT theo mục 3, bước 4.1. Hiển thị các mã đã xét, dòng nguồn CTB và lý do chọn để người lập báo cáo kiểm tra.
- Cho phép người lập báo cáo xác nhận ngày đại diện, cách tách 8H/OT và các điều chỉnh Lean. Giữ trạng thái `DRAFT` khi còn ngoại lệ chưa được xử lý.
- Dùng ví dụ tháng 01/2027 ở mục 6 để kiểm thử. Ngày 04/01 và 09/01 là giả định của bản thử. Không cố định các ngày này, model, sản lượng hoặc số người của tháng mẫu trong ứng dụng.

Tài liệu chuẩn hóa quy trình lập báo cáo **Capacity (디자인캐파 대비 생산계획)** hàng tháng tại An Giang Samho, tổng hợp từ bộ file thực tế tháng 12/2026, tháng 01/2027 (`3차`) và tài liệu `Hướng dẫn Capacity.pptx`.

> **Bảo mật:** File HR gốc từ ERP chứa tên nhân viên. Tuyệt đối **không** lưu tên nhân viên vào báo cáo Capacity hoặc đưa vào kho mã nguồn (Git). Chỉ sử dụng số liệu tổng hợp theo `Deptnm / Teamnm / Worknm`.

---

## 1. Nguồn dữ liệu và điều kiện chốt báo cáo

| STT | File nguồn | Vai trò | Sheet sử dụng chính |
|---|---|---|---|
| 1 | File Capacity tháng trước (ví dụ `12월 ...xlsx`) | Khung gốc (template công thức & định dạng) | Toàn bộ 10 sheet |
| 2 | File HR ERP mới nhất (ví dụ `17-12 - LEAN.xls`) | Tổng hợp nhân sự thực tế theo bộ phận/chuyền | Sheet dữ liệu thô + PivotTable (`Sheet2`) |
| 3 | File Production Plan tháng mới (ví dụ `4. PLAN 2027. 01 (12.24) ALL.xlsx`) | Kế hoạch sản xuất theo ngày/chuyền/model | `ASS`, `STT`, `STF`, `CUT`, `PRESTT(ass)`, `OS`, `PL` |
| 4 | `Database CTB_YYYYMM.xlsx` | Định mức Lean để chọn model và định mức CBD để đối chiếu | `Database`, `CBD Labor Count` |
| 5 | Kế hoạch chia line Stockfit (từ phụ trách kế hoạch) | Phân bổ model & line cho khu vực Stockfit | Nhập trực tiếp vào `제조준비 Stockfit` |

Trước khi nhập, ghi rõ kỳ báo cáo, ngày chốt HR, ngày phát hành Plan, kỳ CBD và người xác nhận phân bổ chuyền. Đối chiếu ngày trong file với tên file. Nếu chưa có dữ liệu mới hoặc chưa xác nhận thông số, thêm `DRAFT` vào tên bản sao và lập danh sách phần còn dùng số tháng trước. Chỉ bỏ `DRAFT` sau khi hoàn tất mục 5.

> **Nguyên tắc chỉnh sửa file:** Luôn **sao chép** file tháng trước sang file mới trước khi chỉnh sửa. Không ghi đè file gốc của tháng cũ.

---

## 2. Cấu trúc 10 sheet trong file báo cáo Capacity

| STT | Tên sheet | Trạng thái | Vai trò |
|---|---|---|---|
| 1 | `표지` | Hiện | Bảng tổng hợp toàn bộ nhà máy (Design, Running, Plan, CBD, Lean, HC hiện tại, Diff, PPH) |
| 2 | `NB 제조 재봉 Lasting-may ` | Hiện | Chi tiết từng chuyền Assembly (제조) & Stitching (재봉) của xưởng A (P1), B (P2), F (P6) |
| 3 | `제조준비 Stockfit` | Hiện | Chi tiết 6 khu vực: `STOCKFIT`, `MID WASH + UV`, `OUTSOLE WASHING`, `EVA CUTTING`, `PAINTING`, `BUFFING` |
| 4 | `기술동 OS PHY ` | Hiện | Chi tiết sản lượng, nhân sự, PPH của O/S và Phylon (kéo capa từ `Cycle OS-Phy`) |
| 5 | `Cycle OS-Phy` | Hiện | Tính cycle & capa theo khuôn, cavity, curing/heat/cool/op time cho O/S và Phylon |
| 6 | `Pre-STT` | Hiện | Chi tiết các công đoạn Pre-Stitching: `Nosew`, `HF 5kW/15kW`, `Nosew Vaccum`, `HF Fusion`, `SCR`, `EMB`, `INSOLE` |
| 7 | `기타인원 구분 - nhân sự khác` | Hiện | Tự động lọc & phân loại nhân sự khác từ `HR_Cuong`, có cột kiểm tra `Đúng / Sai` |
| 8 | `HR_Cuong (DD-MM)` | Hiện | Bảng tổng hợp nhân sự từ PivotTable HR (Direct, Indirect, Total, Maternity) |
| 9 | `CBD Labor Count` | Ẩn | Bảng tra cứu định mức nhân công CBD theo model |
| 10 | `Master Data Pre-STT` | Ẩn | Định mức chuẩn thời gian/sản lượng cho các công đoạn Pre-STT |

---

## 3. Các bước thực hiện hàng tháng

### Bước 1: Tạo bản sao & cập nhật tiêu đề tháng
1. Sao chép file Capacity tháng trước, đổi tên theo định dạng:
   ```text
   MM월 디자인캐파 대비 생산계획 1차_(HR_YYMMDD PlanYYMMDD)_YYYYMMDD.xlsx
   ```
2. Cập nhật duy nhất ô **`표지!E2`** theo đúng định dạng **`YYYY년 MM월`** (bắt buộc có số `0` trước tháng `01`–`09`):
   ```text
   2027년 01월 가동라인 디자인 케파 대비 생산계획
   ```
   > **Lưu ý lỗi thực tế:** Nếu gõ thiếu số `0` (ví dụ `2027년 1월`), công thức `MID($E$2,7,2)` tại `표지!E3` sẽ hiển thị lỗi `tháng 1월/2027`.
3. Toàn bộ tiêu đề ở `표지!E3`, `NB 제조 재봉 Lasting-may !B2/AH2`, `제조준비 Stockfit!D1`, `기술동 OS PHY !C1`, `Cycle OS-Phy!D1`, và `기타인원 구분 - nhân sự khác!C3` sẽ tự động cập nhật theo `표지!E2`.
4. Đảm bảo Excel tính lại công thức khi mở (`fullCalcOnLoad="1"`).

### Bước 2: Cập nhật nhân sự HR (`HR_Cuong`)
1. HR xuất dữ liệu nhân sự mới nhất từ ERP.
2. Tạo **PivotTable** tổng hợp theo 3 cột: `Deptnm`, `Teamnm`, `Worknm` với các giá trị `Direct`, `Indirect`, `Maternity`, `Grand Total` (chỉ lấy tổng số người, **không** copy danh sách tên nhân viên).
3. Dán bảng tổng hợp vào sheet `HR_Cuong` (đổi tên tab theo ngày chốt HR, ví dụ `HR_Cuong (17-12)`).
4. Giữ nguyên các công thức phân nhóm ở cột `S:AC` (`Nhan su khac`, `OS PHY`, `Stockfit`, `NB/AD Lasting-may ASS/STT`, `COMBINE`).
5. **Quy ước nhân sự Gián tiếp (`Indirect`):** bao gồm toàn bộ người không nằm trực tiếp trong chuyền, kể cả quản lý.
6. Kiểm tra tổng độc lập: cộng cột `M` (Direct) và `N` (Indirect) từ dòng 3 đến dòng chi tiết cuối, kể cả dòng bị lọc. Loại các dòng tổng và tổng phụ nếu có. Đối chiếu lần lượt với `표지!P96`, `Q96` và tổng hai cột với `R96`. Không cộng Maternity. `SUBTOTAL` ở dòng 1 có thể chỉ phản ánh phần đang hiển thị.

### Bước 3: Cập nhật định mức CBD (`CBD Labor Count`)
1. Đối chiếu sheet ẩn `CBD Labor Count` với file `Database CTB_YYYYMM.xlsx`.
2. Chỉ bổ sung model mới hoặc cập nhật lại khi có thay đổi costing.
3. Công thức chuẩn trong `CBD Labor Count`:
   - `Target/day = 128 * 8 = 1024`
   - `Labor count = Costing * 0.95`

### Bước 4: Cập nhật từng sheet công đoạn từ Production Plan

#### 4.1. `NB 제조 재봉 Lasting-may ` (Xưởng A/P1, B/P2, F/P6)
1. Đọc riêng `ASS` và `STT`. Ghép theo **công đoạn + xưởng + số chuyền**. Ví dụ `P101` là xưởng A, chuyền 01. Kiểm tra mã từng dòng trong mỗi nhóm `Total`: nếu mã khác nhóm, ghi lại và xác nhận trước khi phân bổ. Không cộng cả chi tiết lẫn dòng tổng.
2. Liệt kê tất cả model có sản lượng dương trong tháng theo từng chuyền. Tra đúng mã tại cột `B` của sheet `Database` trong `Database CTB_YYYYMM.xlsx`. **Chọn model có tổng nhân sự tiêu chuẩn cao nhất, riêng cho ASS và STT.** Ví dụ một mã cần 44 người, mã kia cần 45 người thì chọn mã 45 người, kể cả khi chạy ít ngày hơn.

   | Công đoạn | Direct | Indirect | Tổng dùng để chọn model |
   |---|---|---|---|
   | ASS (Assembly) | AE | AF | AG = AE + AF |
   | STT (Stitching) | T | U | V = T + U |

   Kiểm tra tiêu đề cột mỗi kỳ. Lấy Direct và Indirect của **cùng model đã chọn** để nhập Lean 8H. Không cộng người của các model, lấy giá trị lớn nhất riêng từng cột hoặc dùng `CBD Labor Count` để xếp hạng. Việc chọn model không quyết định sản lượng 8H hay OT.

   | Tình huống | Cách xử lý trước khi chốt |
   |---|---|
   | Một model xuất hiện nhiều ngày | So sánh định mức một lần cho mỗi model trong cùng chuyền và công đoạn. Tính cả mã chỉ chạy một ngày. |
   | Không tìm thấy mã, mã có nhiều dòng định mức hoặc tổng khác Direct + Indirect | Ghi mã và dòng nguồn cần kiểm tra. Không coi định mức thiếu là 0 hoặc tự thay bằng mã gần giống. Xin xác nhận của người phụ trách định mức. |
   | Nhiều model cùng có tổng cao nhất | Liệt kê các mã đồng hạng và cơ cấu Direct/Indirect của từng mã. Ghi lại mã được xác nhận và người xác nhận. |
   | Mã chuyền trên dòng chi tiết khác nhóm `Total` | Đối chiếu với phụ trách kế hoạch trước khi gán model cho chuyền. Kiểm tra để tránh tính trùng hoặc bỏ sót. |

   Khi còn ngoại lệ, giữ trạng thái `DRAFT`. Ghi trong bảng đối chiếu: công đoạn, chuyền, các model, ngày chạy, sản lượng từng ngày, dòng `Database`, Direct, Indirect, Total, mã tạm chọn và lý do cần xác nhận.

3. Xác nhận riêng Design, Running 8H/OT, Plan 8H/OT và Lean trực tiếp/gián tiếp theo model, chuyền và công đoạn. Nếu Plan chỉ có tổng ngày, cần xác nhận cách tách ca. Không lấy tổng tháng chia số ngày làm việc để điền Plan 8H, lấy phần vượt Running cũ làm OT hay mặc định Plan bằng Running.
4. Nhập đúng cột theo mẫu tháng 01/2027. Kiểm tra tiêu đề nếu mẫu thay đổi:

   | Công đoạn | Model | Chuyền | Design | Running 8H / OT | Plan 8H / OT | Lean 8H trực tiếp / gián tiếp |
   |---|---|---|---|---|---|---|
   | ASS | B | C | E | G / H | J / K | P / Q |
   | STT | AH | AI | AK | AM / AN | AP / AQ | AV / AW |

5. Chuyền xác nhận nghỉ cả tháng do không có kế hoạch: ghi `No Plan`, để trống Plan 8H và OT. Phân biệt với trạng thái `No Run` hoặc chuyền chuyên dụng đã có trong mẫu. Không đổi trạng thái chỉ vì thiếu dòng Plan.
6. Kiểm tra `CBD Standard` và `Số người hiện tại` sau khi Excel tính lại. Nếu kết quả trống, kiểm tra mã model, khóa HR và công thức `VLOOKUP`/`SUMIF` trước khi kết luận bằng 0.
7. Đối chiếu riêng tổng 8H, OT và 8H + OT theo xưởng và công đoạn. Trong mẫu này `표지!J20` (ASS), `J40` (STT) và `J96` phản ánh **Plan 8H**. Không cộng ASS với STT để tính số đôi toàn nhà máy.

#### 4.2. `제조준비 Stockfit`
- Lấy từ kế hoạch tháng + kế hoạch chia từng line của phụ trách Stockfit.
- Cập nhật đủ 6 khu vực: `STOCKFIT`, `MID WASH + UV`, `OUTSOLE WASHING`, `EVA CUTTING`, `PAINTING`, `BUFFING`.
- Nhập: `Model`, `Design Capa`, `Running Capa`, `Plan`, `CBD`, `Tiêu chuẩn Lean`.
- `Số người hiện tại` tự link từ `HR_Cuong`.
- Kiểm tra `Y66:Z66` và `Y73:Z73` sau khi tính lại. Nếu nhân sự MID WASH + UV hoặc OUTSOLE WASHING về 0 bất thường, kiểm tra phiên bản Excel có hỗ trợ `LET`, `TEXTBEFORE`, `XLOOKUP` và kiểm tra khóa tra cứu. `IFERROR` có thể che lỗi. Nếu phải thay công thức, đối chiếu từng chuyền với HR trước khi chốt.

#### 4.3. `Cycle OS-Phy` và `기술동 OS PHY `
- Cập nhật thông số khuôn, `Layer`, `Cavity`, `Curing / Heat / Cool / Operation time` trong `Cycle OS-Phy`.
- `기술동 OS PHY ` tự kéo capa 1 ca / 3 ca từ `Cycle OS-Phy` bằng `SUMIF`.
- **Nhập riêng:** `Model`, tiêu chuẩn người Lean, và các khu vực phụ trợ (`Trimming/Punching`, `Heat Cutting`, `Cutting`, `Cut 2nd O/S`, `Paint`, `Roll` — Phylon tương tự).
- Đối chiếu `OS` và `PL` với phân bổ khuôn, máy và ca tháng mới. Kiểm tra riêng tổng O/S và Phylon tại `표지!J82` và `J90`. Chỉ giữ thông số tháng trước khi đã xác nhận còn hiệu lực.

#### 4.4. `Pre-STT`
- Bao gồm: `Nosew`, `HF 5kW`, `15kW`, `Nosew Vaccum`, `HF Fusion`, `SCR`, `EMB`, `INSOLE`.
- Nhận kế hoạch từ sản xuất; nhập `Model`, `Component`, `Design Capa`, `Running Capa`, `Plan`, `Tiêu chuẩn Lean`.
- **Ngoại lệ bắt buộc:** do cấu trúc tên chuyền không thể chạy công thức tự động từ `HR_Cuong`, phải **kiểm tra và nhập tay số người thực tế**.

### Bước 5: Nhập các khu vực tính riêng trên `표지`
Một số khu vực không có sheet tính chi tiết riêng, cần tự tính bên ngoài rồi nhập trực tiếp vào `표지`:
- Nhà A, B, F: `CompSTT`, `Cutting Manual`, `Semi Cutting`, chuyền chống thấp.
- Nhà D / Pre-STT: `Comp Stitching-D`, `Cutting Manual-CompSTT`, `Cutting Manual-D`, `Cutting Atom-D`, `Booties-A`, `Booties-B`.

### Bước 6: Kiểm tra sheet `기타인원 구분 - nhân sự khác`
- Sheet tự động lọc phần nhân sự chưa thuộc các chuyền sản xuất chính từ `HR_Cuong` theo mã (`P1`, `P2`, `P4`, `P5`, `P6`, `PHYLON`, `PRE #`) và từ khóa (`CUTTING`, `ATOM`, `SEMI`, `LASER`, `BOOTIES`, `HF`, `EMB`, `INSOLE`, `SCREEN`, `BUFFING`, `WAREHOUSE`, `LEAN`, `TPM`...).
- Rà soát cột kiểm tra **`Đúng / Sai`** để phát hiện các mã bộ phận mới chưa được phân loại.

---

## 4. Công thức tính toán lõi

| Chỉ số | Khu vực | Công thức Excel |
|---|---|---|
| Takt Time (giây) | Lasting / Stitching (8H) | `=IFERROR(ROUND(28800*0.95/Plan_8H, 2), "")` |
| Takt Time (giây) | Stockfit (8H) | `=IFERROR(ROUND(27000*0.95/Plan_8H, 2), "")` |
| CBD Standard | Lasting / Stitching | `=IFERROR(VLOOKUP(Model, 'CBD Labor Count'!A:P, 10, FALSE), "")` |
| HR Direct / Indirect | Lasting, Stockfit, OS/Phy | `=SUMIF('HR_Cuong'!$H:$H, <key>, 'HR_Cuong'!$M:$M)` (Direct) / `$N:$N` (Indirect) |
| Cycle/mold (1 ca) | Outsole (`Cycle OS-Phy`) | `=IFERROR(ROUND((7.5*3600*0.9)/TotalTime, 0), "")` |
| Cycle/mold (3 ca) | Outsole (`Cycle OS-Phy`) | `=IFERROR(((7.5+7.5+7.25)*3600)*0.9/TotalTime, "")` |
| Cycle/mold (1 ca / 3 ca) | Phylon (`Cycle OS-Phy`) | 1 ca: `ROUNDDOWN((7.5*3600*0.9)/TotalTime, 0)` / 3 ca: `=AI*3` |
| Capa khuôn | OS / Phylon | `Cycle × Layer × Cavity × Mold` |
| PPH | Tất cả công đoạn | `=IFERROR(Capa_8H / HC_Total / 8, "")` |
| Diff | Tất cả công đoạn | `CBD - LEAN` và `Hiện tại - LEAN` (Direct / Indirect / Total) |

---

## 5. Checklist kiểm tra trước khi gửi báo cáo

- [ ] `표지!E2` có đúng định dạng `YYYY년 MM월` (có số `0` trước tháng 1–9) và `표지!E3` hiển thị đúng `tháng MM/YYYY`.
- [ ] Tên tab `HR_Cuong (DD-MM)` khớp ngày chốt file HR mới nhất.
- [ ] Tổng nhân sự `표지!R96` (`Total Samho NB`) khớp tổng `Direct + Indirect` (không gồm thai sản) của PivotTable HR. *(Lưu ý: không dựa mù vào ô tổng ở dòng 1 của `HR_Cuong` nếu bảng đang bật lọc/`SUBTOTAL`.)*
- [ ] Đã kiểm tra và nhập tay số người thực tế cho `Pre-STT` và các khu vực lẻ (`CompSTT`, `Cut Plant D`, `Booties A/B`).
- [ ] Các chuyền không chạy trong tháng đã ghi rõ `No Plan` và xóa số `Plan` 8H/OT.
- [ ] Đã rà soát cột `Đúng / Sai` ở sheet `기타인원 구분 - nhân sự khác`.
- [ ] Đã xác nhận model, Plan 8H, OT và Lean riêng cho ASS và STT. Đã đối chiếu Plan 8H với `J20`, `J40`, `J96` trên `표지`.
- [ ] Đã xét đủ model chạy trong tháng. Với từng chuyền, kiểm tra `R` (ASS) bằng `AG` của mã chọn trong `Database`, `AX` (STT) bằng `V` của mã chọn. Đối chiếu cả Direct và Indirect, kể cả khi tổng bằng nhau.
- [ ] Đã rà soát các ô Lean OT nhập tay `S:T` (ASS), `AY:AZ` (STT) sau khi đổi model. Xác nhận định mức OT riêng trước khi dùng lại số 8H.
- [ ] Đã cập nhật hoặc xác nhận lại Stockfit, Cycle, OS/Phylon, Pre-STT và các khu vực nhập tay. Không còn số tạm chưa xác nhận.
- [ ] Mở bản sao bằng Excel, tính lại toàn bộ (`Ctrl+Alt+F9`), lưu rồi mở lại. Kiểm tra `#REF!`, `#N/A`, `#DIV/0!`, `#NAME?`, các ô trống hoặc số 0 bất thường trên cả sheet ẩn.
- [ ] Với từng lỗi hoặc dòng `Sai`, ghi sheet, ô, nguyên nhân và ảnh hưởng. Sửa và đối chiếu lại hoặc ghi nhận ngoại lệ đã được duyệt. Chưa phát hành khi còn sai lệch chưa giải thích.
- [ ] Đã xóa bỏ hoàn toàn thông tin tên nhân viên khỏi file báo cáo trước khi chia sẻ.

## 6. Ví dụ đối chiếu tháng 01/2027, lần 3

Nguồn: `4. PLAN 2027. 01 (12.24) ALL.xlsx` và file Capacity `3차` ngày 28/12/2026, tab `HR_Cuong (17-12)`. Các số dưới đây chỉ dùng để kiểm tra lại kỳ này.

| Kiểm tra | Kết quả đối chiếu |
|---|---|
| Model P101 | ASS `ULDELR V3`, STT `MWTHIER V9`. Trong Plan, nhóm trước `P101 Total` có cả dòng mang mã `P102`, cần xác nhận khi phân bổ. |
| Bình quân Plan tháng | 602.500 đôi / 25 ngày = 24.100 đôi/ngày. Đây là bình quân tháng, không phải giá trị nhập `표지!J96`. |
| Plan theo bản lần 3 | Mỗi công đoạn ASS và STT: 23.724 đôi 8H + 1.200 đôi OT = 24.924 đôi/ngày. |
| Nhân sự | 6.644 Direct + 1.562 Indirect = 8.206 người, khớp `표지!R96`. Khi lọc, `HR_Cuong!O1` chỉ hiện 1.563. |
| Điểm cần rà soát trong bản lần 3 | `E2` thiếu số 0 khiến `E3` hiện `1월/2027`. Có 32 ô `#REF!` ở cột phụ A/B/D trên `표지`, 57 ô lỗi trên `Pre-STT` và 69 ô `Sai` ở sheet nhân sự khác. Cần kiểm tra ảnh hưởng trước khi dùng làm mẫu. |

### Kiểm tra theo phản hồi người lập Capacity và Database CTB_202612

| Chuyền | ASS: mã chọn và tổng người | STT: mã chọn và tổng người |
|---|---|---|
| B2 | MR530: 44 | MR530: 58 |
| B3 | PAFCPR V5: 41 | GT/PTRVL V4: 48 |
| B4 | U740 V2: 43 | PZ740: 59 |
| B11 | MWELPS: 47 | GR740: 53 |

**Ví dụ B11 (P211):** Trong `Database`, dòng 85 là MWELPS và dòng 71 là GR740. Ráp chọn MWELPS vì 44 + 3 = 47 người, cao hơn 40 + 3 = 43 người của GR740. May chọn GR740 vì 51 + 2 = 53 người, cao hơn 45 + 2 = 47 người của MWELPS.

**Các ngoại lệ của tháng 01/2027:** P101 có dòng MWTHIER V9 ghi P102 trong nhóm P101. Cần đối chiếu thêm các mã UJMP, UMDELRS V3 ở P101 và M950 V4, UTL900C ở P201 vì chưa tìm thấy mã khớp chính xác trong `Database`. ASS P101 và STT P110 có các mã đồng hạng trong số đã tra được.

**Cần xác nhận riêng:** ngày đại diện, cách tách OT, định mức OT khi khác 8H và cách xử lý đồng hạng. Các ví dụ trên dùng định mức của kỳ 202612.
