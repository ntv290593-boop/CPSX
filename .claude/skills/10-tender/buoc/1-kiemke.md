# Bước 1 — kiemke: vai trò từng file, đợt hiệu lực

**Ghi:** `FILE_INDEX.kiemke.json` (cột `Vai trò`, `Thay thế cho`, `Ghi chú`), `VIEC_MO.kiemke.json`, và các mục "Đầu vào / Đợt hồ sơ hiệu lực / Bẫy đã biết" trong `<GOC>\10_TENDER\README.md`.
**Không đọc nội dung bản vẽ/spec.** Chỉ tên file, thư mục, mail, trang đầu khi cần.

## Làm
1. Đọc `<GOC>\10_TENDER\README.md`. Tool `kiemke` đã chạy (điều phối chạy). Xem kết quả:
   - `py -I "<TOOL>" loc <GOC> FILE_INDEX "Vai trò=" --cot ID,Đường dẫn,Trong zip --max 400` — file chưa có vai trò.
   - Thư mục trong khóa `bo_thu_muc` (`_data\_cauhinh.json`) không được quét, không có trong FILE_INDEX. Thấy thư mục lạ không phải hồ sơ thầu (form, file học, dữ liệu dự án khác) → hỏi user, không tự thêm. Tool in `XEM: bo_thu_muc …` → báo user.
   - Tool đã gán theo lớp (cột `Nguồn vai trò`): **Cấu hình** (file boq → Chính, tcq/takenote → Làm rõ), **Cấu trúc** (trùng nội dung với file đợt trước → Bản cũ/Trùng, giữ bản đầu; cùng Số BV ở nhiều đợt/batch → bản mới Bổ sung/Thay thế + `Thay thế cho`, bản cũ Bản cũ/Trùng; file Làm rõ cùng tên chuẩn ở nhiều đợt → bản mới nhất / bản trong `_cauhinh` giữ Làm rõ, còn lại Bản cũ/Trùng; DWG trùng PDF cùng ngày issue), **Luật chung** (kho `_MASTER\kiemke\luat_vaitro.json`; vd Mail .msg, Scope PVCV / phạm vi công việc, Làm rõ TCQ, Tham khảo as-built/tiến độ/nội quy, Ngoài scope zip MEP/LIGHTING và mẫu hợp đồng specimen, DWG có PDF → Bản cũ/Trùng). `Cờ vai trò` = `XEM: …` là chỗ máy không chắc (không xếp được đợt nào trước, lớp khác nói vai trò khác) → xem kỹ trước khi giữ. Đoán sai → ghi đè; chỉ ghi file máy để trống hoặc gán sai.
2. Đọc **mail của từng đợt** (`py -I "<TOOL>" mail "<file.msg>"`) — mail nói đợt đó gửi gì, thay gì, link nào chưa đính kèm.
3. Gán `Vai trò` cho file máy để trống hoặc gán sai (L5), ưu tiên dòng `_loc` theo thư mục. Cách lọc dùng lại được cho chính dự án này ở đợt sau (tên thư mục, mã dự án, tên tư vấn) → ghi thành **luật riêng** trong `_data\luat_vaitro.local.json` thay vì `_loc`:
   ```json
   {"luat": [{"id": "rieng-batch-duyet", "vai_tro": "Chính", "dk": [{"dac_trung": "duong_dan", "rx": "Approved with comment - Batch \\d+/"}], "uu_tien": 50}]}
   ```
   Luật riêng đứng trên cấu trúc (L3) và luật chung. **Không** sửa `_MASTER\kiemke` (kho chung, người quản lý duyệt). Xong bước chạy `kiemke <GOC> --de-xuat-luat` để máy gom luật đề xuất; báo số luật CHUNG đề xuất trong kết quả (người quản lý duyệt sau). Dòng ghi tay:
   ```json
   {"_loc": {"Trong zip": "/PDF/"}, "Vai trò": "Chính"}
   {"_loc": {"Đường dẫn": "^6\\.261016_TCQ04/20261015_Carpet"}, "Vai trò": "Bổ sung/Thay thế", "Thay thế cho": "Thảm trong bộ FF&E 20260605", "Ghi chú": "TCQ04"}
   ```
   | Vai trò | Khi nào |
   |---|---|
   | Chính | bộ thiết kế phát hành gốc dùng để chào giá (IDD, FF&E, Finishes Schedule, BOQ CĐT, HSMT) |
   | Bổ sung/Thay thế | đợt sau phát hành bổ sung hoặc thay một phần bộ chính (addendum, bản vẽ/spec cập nhật) → ghi `Thay thế cho` |
   | Làm rõ | TCQ, bản dịch nội bộ |
   | Scope | file phân chia phạm vi công việc (PVCV), CĐT hoặc tender lập |
   | Tham khảo | as-built, VE list, tiến độ, nội quy, logistic, rendering |
   | Ngoài scope | thuộc gói khác (MEP, lighting…), annex hợp đồng mẫu |
   | Bản cũ/Trùng | bản bị đợt sau thay, file trùng, DWG đã có PDF |
   | Mail | .msg |
   | Chưa có (link) | dòng `L01…` do bước tcq thêm (link ngoài chưa tải) |
   PDF ưu tiên; DWG chỉ "Chính" khi tờ đó không có PDF.
4. **Đợt hiệu lực** — thứ tự đợt theo tiền tố số + yymmdd của thư mục. Ghi README mục "Đợt hồ sơ hiệu lực": mỗi đợt 1 dòng (ngày, gửi gì, thay gì, nguồn = mail/file). Thư mục input cũ của dự án (nếu ACTIVE.md nói đã bị thay) ghi rõ "bị thay bởi …".
5. **Bẫy** thấy được từ tên file/thư mục (vd 2 bộ đánh số Area khác nhau cho cùng khu) → README mục "Bẫy đã biết", kèm nguồn.
6. Hạng mục có bộ bản vẽ nhưng BOQ CĐT không có sheet tương ứng (tên sheet BOQ: các khóa trong `"sheet"` của `<GOC>\10_TENDER\_data\_boq_map.json`) → 1 dòng VIEC_MO (`Cần ai trả lời` = Nội bộ), không tự xử lý.

## Trang 1 (L4)
- File máy còn để trống được máy đọc trang 1 (PDF: chữ + khung tên trang đầu; xlsx: 20 dòng đầu) và áp luật dùng đặc trưng `tieu_de_trang1`, `chu_trang1`, `lop_trang1`, `cot_xlsx` (`Nguồn vai trò` = `Trang 1`). Ghi chú `scan: trang 1 không có lớp chữ` = cần xem bằng hình, máy không đổi vai trò vì cờ này.
- Thấy tiêu đề trang 1 đủ để phân loại cả nhóm file của dự án → ghi luật riêng dùng đặc trưng trang 1 thay vì từng dòng ID.

## Nguồn vai trò, cờ
- Tool ghi `Nguồn vai trò` (lớp máy đã gán) và `Cờ vai trò`. Hai cột này máy tính lại mỗi lần ghép: không ghi tay. Dòng LLM ghi `Vai trò` khác nháp máy → máy tự ghi `Cờ vai trò` = `XEM: <nguồn> nói <vai trò>` để user xem; user sửa tay thì không cờ.
- PDF để trống `Vai trò` sẽ **không** được đọc chữ / tìm trang ở các bước sau (cổng). Mọi PDF phải có vai trò trước khi chạy `trang`.

## Trước khi trả kết quả
- `check --den kiemke` không còn LỖI "thiếu Vai trò".
- Trả về: số file theo vai trò, các đợt và quan hệ thay thế (1 dòng/đợt), câu cần hỏi user.
