# PLAN — Kiemke lọc nhiều lớp + luật vai trò dùng chung (10-tender, bước 1)

Ngày: 2026-12-01 · Trạng thái: **ĐÃ LÀM P1–P4 02/12/2026** (commit ade949e P1, ebf62b3 P2, e61bb96 P3, P4 xem git log; Q4 user duyệt 02/12; thay đổi plan đã duyệt: mục 12) — trước đó: (user duyệt hướng 01/12; Q1, Q2, Q3 trả lời 01/12; P0 đo tay xong 01/12; phản biện 01/12 đã nhập, xem mục 7; đối chiếu sơ đồ kiến trúc 01/12, xem mục 8; phản biện lần 2, xem mục 9; phản biện lần 3 02/12, xem mục 10; P1 chờ Q4; chưa code) · Skill: `SKILL\10-tender` (01-scan đóng băng, không đụng `_core` trừ khi user cho)

## 0. Bối cảnh (nguồn)
- Máy đoán vai trò bằng regex viết cứng: `SKILL\10-tender\tool\td.py:583` (`vai_tro_doan`). LLM gán phần còn lại bằng `_loc` trong `<GOC>\10_TENDER\_data\FILE_INDEX.kiemke.json` (theo `buoc\1-kiemke.md`).
- GBIA: máy đoán 0/23 file (`FILE_INDEX.kiemke-tool.json`); LLM viết 9 dòng, ~7 dòng máy làm được (BOQ trong `_cauhinh`, Số BV trùng Batch 1/2, "PDF scan" = `lop KHÔNG`).
- `VT_DOC` (`td.py:1639`) có `""` → PDF chưa có vai trò vẫn được đọc. `VT_DOC` đi qua `pdf_rows` (`td.py:1645`), dùng chung cho `trang` (`td.py:1657`), `nap_trang` (`td.py:1697`: `tim`, `ungvien`, `docsau`) và `dwg_trang` (`td.py:1405`) → bỏ `""` thì cả các bước này cùng bỏ PDF chưa có vai trò.
- Luật dự án A không sang dự án B. Mẫu học chung đã có: Code ID (`_MASTER\code_id\luat.json`, `nho.json`, `nho_local.json`).

## 1. Nguyên tắc: CHUNG và RIÊNG (yêu cầu user 01/12)
Mọi thứ phát sinh ở một dự án phải quy về **chuẩn chung**. Chỉ phần không thể chung mới để riêng.

| | CHUNG (mọi dự án) | RIÊNG (1 dự án) |
|---|---|---|
| Nơi lưu | `SKILL\10-tender\tool\td.py` (code) + `_MASTER\kiemke\luat_vaitro.json` (luật) | `<GOC>\10_TENDER\_data\luat_vaitro.local.json` |
| Nội dung | **Đặc trưng** (cách đo: tên file, thư mục, Số BV, đợt, lớp chữ, tiêu đề trang 1, tiêu đề cột xlsx) + luật chỉ dùng từ vựng chung (`as-built`, `material status`, `batch \d+`, `rev`) | Luật có token riêng: mã dự án (GBIA), tên tư vấn/nhà thầu (Falcon, NIKKEN), mã khối/tầng (B05, LV1), tên thư mục đợt cụ thể |
| Ai sửa | Người quản lý duyệt **trong cửa sổ chat với model** (CLI/IDE), model chạy lệnh ghi (mục 1b). Máy người dùng **không ghi** `_MASTER` (như Code ID: `nho_local.json` vs `nho.json`, `SKILL.md:53`) | Phiên làm dự án (LLM/user) |
| Bộ đếm | Người quản lý gộp từ các dự án bằng script (kiểu `nap_codeid.py`) → `_MASTER\kiemke\_thongke_gop.json` (`{id_luat: {du_an: {trung, bi_sua, ngay}}}`), `--luat-cho-duyet` đọc file này | `trung`/`bi_sua` từng luật chung ghi ở `<GOC>\10_TENDER\_data\_luat_thongke.json` |
| Ở dự án mới | Áp ngay, `Cờ vai trò` = `Luật chưa duyệt` + highlight tới khi user xem và chạy `kiemke <GOC> --da-xem-luat` (ghi `kiemke_luat_da_xem: true` vào `_cauhinh.json`, như `phanloai --duyet-luat` ở `td.py:1188`) | Không áp |

**Quy tắc code:** dự án mới **không viết hàm riêng cho dự án**. Thiếu cách lọc thì:
1. Trước hết viết luật dữ liệu bằng các đặc trưng có sẵn (JSON, không code).
2. Đặc trưng có sẵn không đủ thì thêm **đặc trưng mới dạng tổng quát** vào `td.py` (có tham số, không có tên dự án trong code) + ca kiểm thử trong `DOCS\scan-toi-uu\tender-test\kiemthu.py`.
3. Cấm: `if du_an == ...`, đường dẫn/tên file cụ thể trong code.

**Máy tự xếp luật đề xuất vào CHUNG hay RIÊNG** (MÁY):
- **RIÊNG** khi regex có: tên `du_an` trong `_cauhinh`; tên thư mục đợt (dạng `dot_of` `^\d+\.\d{6}` hoặc `^\d{6}_`); đường dẫn neo `^` vào thư mục cụ thể; chữ số ≥ 3 ký tự; ngày.
- **Từ vựng chung** = `_MASTER\kiemke\tu_vung.json` (khởi tạo từ regex của `vai_tro_doan` + bảng vai trò `buoc\1-kiemke.md` + các dạng chung ghi sẵn trong plan này: ví dụ mục 1, luật 4b, cột "Dạng chung đề xuất" của 4c; chỉ lớn lên khi người quản lý duyệt luật; từ vựng chỉ dựng luật ĐỀ XUẤT, không tự áp). Token có trong đó → ứng viên CHUNG.
- Token không thuộc 2 nhóm trên: có trong tên file ≥ 2 dự án của bộ mẫu `kiemke_mau` → ứng viên CHUNG; còn lại **mặc định RIÊNG** (an toàn: luật riêng sai chỉ hỏng 1 dự án). Vd `Định hướng BOQ`, `Ke hoach tinh khoi luong` chỉ có ở TCX → RIÊNG.
- Ứng viên CHUNG chờ người quản lý duyệt. Có thể đề xuất bản tổng quát hóa (vd `batch 1` → `batch \d+`).
- Mỗi dự án đếm `trung` / `bi_sua` của luật CHUNG vào `_data\_luat_thongke.json` (không ghi `_MASTER`). Người quản lý gộp: `bi_sua` ≥ 2 và > 30% `trung` → `--luat-cho-duyet` đề xuất hạ xuống chỉ XEM; người quản lý quyết.

Dạng 1 luật (bộ đếm không nằm trong file luật chung):
```json
{"id": "chung-material-status", "ten": "MAR material status", "vai_tro": "Tham khảo", "pham_vi": "chung",
 "dk": [{"dac_trung": "ten_file", "rx": "material[ _-]*status"},
        {"dac_trung": "loai", "rx": "^xlsx?$"},
        {"dac_trung": "co_pdf_cung_ten", "khong": true}],
 "uu_tien": 50, "co": "XEM",
 "tu_du_an": "GBIA", "trang_thai": "de_xuat|duyet"}
```
- `id`: khóa ổn định giữa các dự án (khóa của `_thongke_gop.json`, `_luat_thongke.json`), đặt một lần khi duyệt, không đổi khi sửa `ten`/`dk`; luật riêng có tiền tố `rieng-`.
- `dk`: AND các điều kiện; `khong: true` = phủ định. Đặc trưng cấu trúc (`co_pdf_cung_ten`, `co_so_bv`, `trung_noi_dung_dot_truoc`…) là hàm tổng quát trong `td.py`, luật chỉ gọi tên.
- `uu_tien`: số lớn thắng giữa các luật cùng lớp (vd `Ngoài scope` > ảnh → Tham khảo).
- `co`: cờ ghi vào cột `Cờ vai trò` khi luật trúng (vd luôn XEM).
- Bộ máy áp luật: regex biên dịch với `re.I` (muốn phân biệt hoa thường thì viết `(?-i:...)` trong luật); đặc trưng `ten_file` = `os.path.basename(inner or rel)` (như `vai_tro_doan`), áp được cho file trong zip.

## 1b. Duyệt luật chung trong chat (Q1, user trả lời 01/12)
Không có giao diện Excel. Người quản lý làm việc bằng Claude Code (CLI hoặc IDE).
```
 kiemke <GOC> --de-xuat-luat  (MÁY) ─► _data\_luat_de_xuat.json (CHUNG/RIÊNG máy tự xếp)
        │
 kiemke <GOC> --luat-cho-duyet (MÁY) ─► in bảng gọn: id, luật, vai trò, phạm vi, từ dự án,
        │                               số file trúng ở dự án này, ví dụ 3 tên file
        ▼
 Model trình bảng trong chat ─► người quản lý trả lời: "duyệt 1,3 · sửa 2 thành batch \d+ · bỏ 4"
        │                                                            (NGƯỜI)
        ▼
 kiemke <GOC> --duyet-luat-chung 1,3 / --sua-luat 2 "<rx>" / --bo-luat 4   (MÁY ghi _MASTER\kiemke\luat_vaitro.json; chỉ chạy ở máy người quản lý)
        │  mỗi luật ghi: ngay_duyet, duyet_qua = "chat", tu_du_an
        ▼
 Chạy lại kiemke trên dự án để thấy tác dụng; kiemthu phải xanh
```
- Cú pháp: GOC luôn đứng ngay sau `kiemke` (`main()` lấy `rest[0]` làm GOC, `td.py:3778`); cờ đứng sau GOC.
- Tên lệnh tách hẳn khỏi `phanloai --duyet-luat` và `kiemke --da-xem-luat` (2 việc đó chỉ tắt highlight trên 1 dự án).
- Model **không tự duyệt**: chỉ chạy `--duyet-luat-chung` khi trong chat có câu duyệt rõ ràng của người dùng, dẫn id cụ thể.
- Luật đã ghi vào kho chung nhưng bị sửa ngược ở dự án sau: `--luat-cho-duyet` liệt kê lại để quyết hạ / sửa / giữ.
- Ghi file JSON bằng lệnh, không sửa tay (tránh hỏng định dạng, giữ lịch sử `_MASTER\kiemke\_lichsu\`).

## 2. Các lớp lọc
```
L0 Bỏ rác ................ MÁY  bo_thu_muc, BO_TEN, BO_DUOI (đã có)
L1 Cấu hình .............. MÁY  file boq/tcq/takenote trong _cauhinh → Chính / Làm rõ
L2 Luật (riêng > chung) .. MÁY  luat_vaitro.local.json rồi _MASTER\kiemke\luat_vaitro.json
L3 Cấu trúc bộ hồ sơ ..... MÁY  cùng Số BV ở nhiều đợt/batch → mới = Bổ sung/Thay thế (+Thay thế cho), cũ = Bản cũ/Trùng; DWG trùng PDF (đã có)
                                thứ tự cũ→mới: số đợt `dot_of` (khi ≠ 999) → ngày (dot_of / `^\d{6}_` đầu thư mục / Ngày issue) → `batch \d+` trong đường dẫn;
                                `(gốc)` (file ở thư mục gốc, `dot_of` trả 0, `td.py:244`) coi như không xếp được (= 999), không phải đợt sớm nhất — quy đổi `0 → 999` **chỉ trong hàm khóa xếp của L3**, không sửa `dot_of` (`td.py:241-248`, dùng chung ở `td.py:661`, `:717`, `dwg_trang` `:1413`, `cmd_dwg` `:1446`);
                                "khác đợt" = khác chuỗi cột `Đợt`, không so số `dot_of` (Blanca 2 đợt cùng 999);
                                ưu tiên trong L3: trùng nội dung khác đợt chạy TRƯỚC → bản gửi lại y nguyên = Bản cũ/Trùng, giữ bản đầu; chuỗi Số BV / tên chuẩn chỉ xếp các file nội dung khác nhau;
                                so chữ ký: md5 với md5, CRC với CRC; đĩa vs zip cùng size → tính CRC32 file đĩa để so (không đọc lại zip);
                                không xếp được (bằng nhau ở cả 3) → Cờ vai trò XEM. (Blanca `261027_…`/`261106_…` có stt 999; GBIA Batch 1/2 cùng đợt `01. HSMT_20261114`)
L4 Nội dung trang 1 ...... MÁY  khung tên/tiêu đề (AS-BUILT, SCHEDULE…), xlsx có cột Qty/Unit/Rate, lop KHÔNG → Ghi chú "scan"
                                (chạy TRONG kiemke, chỉ file còn trống sau L1–L3: đọc trang 1 bằng doc_pdf đã import ở td.py:10,
                                 cache _data\_trang1.json theo chữ ký; không đợi `trang` vì `trang` chỉ đọc file đã có vai trò)
L5 LLM ................... LLM  file còn trống, đọc mail đợt, quan hệ thay thế cần phán đoán
L6 Cổng .................. MÁY  bỏ "" khỏi VT_DOC; lớp bất đồng → Cờ vai trò XEM; cột "Nguồn vai trò"
```
Ghép: máy **chạy đủ L1–L4** cho mọi file, rồi lấy vai trò của lớp cao nhất có kết quả theo thứ tự user > LLM (L5) > L1 > L2 riêng > L3 > L2 chung > L4 (lớp thấp không đè). Nếu một lớp thấp hơn cho vai trò khác → `Cờ vai trò` ghi `XEM: <lớp> nói <vai trò>`. `Vai trò` là DS đóng (`COT.json:16`) nên không bao giờ ghi chữ XEM vào đó.

## 3. Việc
- [x] **P1 – L6 cổng**: bỏ `""` khỏi `VT_DOC`; `trang` (`td.py:1657`) **và** dòng `ĐÃ LOẠI khỏi đọc` của `docsau` (`docsau.py:1601`, hiện chỉ đếm `Ngoài scope`, `Bản cũ/Trùng`) báo PDF bị bỏ vì thiếu vai trò (`check` đã báo LỖI nhờ `bat_buoc: "kiemke"`, `COT.json:16`) (ảnh hưởng cả `tim`/`ungvien`/`docsau`/`dwg_trang`, mục 0). Sửa `form\COT.json` (user đã duyệt cột này 01/12; `SKILL.md:136` form chỉ đổi khi user yêu cầu → xác nhận lại 3 ý dưới trước khi code — **Q4, mục 6**):
  - thêm `Nguồn vai trò`: `DS`, `buoc: ["kiemke-tool"]`, `ds: ["User","LLM","Cấu hình","Luật riêng","Cấu trúc","Luật chung","Trang 1"]`; máy tính lại mỗi lần ghép (user sửa tay `Vai trò` qua `pull_user` → `User`);
  - thêm `Cờ vai trò`: `CHU`, `buoc: ["kiemke-tool"]` (như `Cờ phân loại`);
  - `Thay thế cho`: thêm `"kiemke-tool"` vào `buoc` (L3 tự điền), hiện chỉ có `["kiemke"]` (`COT.json:18`).
  - Nối vào `td.py` (phản biện 2, mục 9):
    - `COT_PHANLOAI_TU_TINH` (`td.py:2889`) thêm `"Nguồn vai trò"`, `"Cờ vai trò"` → `pull_user` (`td.py:2541`) không kéo sửa tay 2 cột máy tính này vào `FILE_INDEX.user.json`. Đổi tên hằng thành `COT_TU_TINH` cho đúng nghĩa (dùng cả cho FILE_INDEX).
    - `write_reg` (`td.py:2841`) mới tô `MAU_CO` cho SCOPE; thêm nhánh `sheet == "FILE_INDEX"`: tô ô `Vai trò` khi `Cờ vai trò` khác rỗng.
    - Nguồn vai trò: `kiemke-tool` tự ghi `Nguồn vai trò` = lớp đã thắng (L1–L4) cùng `Vai trò`. Cuối `merge()` (`td.py:336`, trước `return`), với mỗi dòng FILE_INDEX: `b = src["FILE_INDEX"][fid]["Vai trò"]`; `b == "user"` → `User`; `b` không đuôi `-tool` (`kiemke`, `kiemke-<n>`) → `LLM`; còn lại giữ giá trị của tool. Nháp máy = `tool_val["FILE_INDEX"][fid]["Vai trò"][0]` (`tool_val` lưu tuple `(v, buoc)`). Vai trò cuối rỗng (LLM/user ghi `(xóa)`, `row.pop`) → xóa `Nguồn vai trò`, không ghi `LLM`/`User`. `b == "user"` → `Cờ vai trò` rỗng, kể cả `Luật chưa duyệt`, **không** ghi `XEM` (như `code_id.co_highlight`: "User không bao giờ highlight", `_core/code_id.py:217-219`); việc user sửa khác nháp máy chỉ cộng `bi_sua` cho luật. Còn lại (`LLM`): ghi trùng nháp máy → giữ cờ máy; khác nháp máy → `Cờ vai trò` = `XEM: <nguồn máy> nói <vai trò máy>`. Chỉ đổi `res`, không ghi JSON.
  - Thứ tự: `trang` chỉ chạy **sau** khi ghép vai trò của bước 1 (LLM, L5) — đúng như `SKILL.md:21` và luồng đợt mới `SKILL.md:129`. Sau cổng, chạy `trang` trước bước 1 sẽ bỏ mọi PDF còn trống. `trang` đã cache theo chữ ký từng file (`td.py:1665`) nên file được gán vai trò muộn vẫn được đọc ở lần chạy sau, không cần sửa cache.
- [x] **P2 – L1 + L3**: vai trò từ `_cauhinh`; Số BV trùng giữa các đợt/batch (thứ tự ở mục 2, L3). Đo lại trên GBIA: P2 riêng phải ra 5/9 dòng LLM; sau P3 (luật `material status`, `approved` + Số BV) ≥ 8/9.
- [x] **P3 – L2 + CHUNG/RIÊNG**: `luat_vaitro.json` + `.local.json`; đưa regex hiện có của `vai_tro_doan` sang file luật chung (code chỉ còn bộ máy áp luật); lệnh `kiemke --de-xuat-luat` (so vai trò cuối với đoán của máy → luật đề xuất, tự xếp CHUNG/RIÊNG); lệnh duyệt cho người quản lý; đếm `trung`/`bi_sua`.
- [x] **P4 – L4**: đặc trưng trang 1 / cột xlsx, viết trong `td.py` (không sửa `_core`, chỉ dùng `doc_pdf` đã import). Chạy trong `kiemke`, chỉ trên file còn trống, cache theo chữ ký. **Không gọi `doc_pdf`** (`scan_core.py:178` lặp mọi trang, file 200 trang tốn vô ích): viết `trang1(path|data)` trong `td.py` mở `pymupdf`, chỉ lấy `d[0]`, dùng lại `title_guess` + `TOK_SO` import từ `scan_core` (thêm vào dòng import `td.py:10`; không sửa `_core`), trả cùng dạng `{text, so, ten, lop}` như `doc_pdf`. xlsx: mở `openpyxl` 1 lần trong `trang1` (read_only, nhận đường dẫn hoặc `BytesIO` cho file trong zip), lấy ~20 dòng đầu sheet đầu; **không** dùng `doc_file.xem` (không truyền sheet thì chỉ trả danh sách sheet, `doc_file.py:109-126` → mở 2 lần). `.xls` (openpyxl không đọc) → bỏ qua, cờ XEM (4 dự án hiện 0 file `.xls`, 0 xlsx trong zip). PDF: mở qua `doc_file.dai(path)` (đường dẫn ≥ 260 ký tự), `len(d) == 0` → bỏ, `try/except` quanh `title_guess` như `scan_core.py:181-184`. Có sẵn `_data\_text\<FID>.json` cùng chữ ký (file từng có vai trò rồi bị bỏ, hoặc chạy lại) thì lấy trang 1 từ đó, không đọc lại PDF; `_trang1.json` chỉ giữ file chưa có `_text`. `lop KHÔNG` ở trang 1 chỉ ghi `Ghi chú` "scan", không đổi vai trò (bìa ảnh không chắc cả file là scan).
- [x] Mỗi bước: sửa `buoc\1-kiemke.md` (LLM chỉ còn L5, ghi thêm luật dạng `.local`), `SKILL.md`, flowchart `DOCS\Flowchart\10-tender_flowchart.md` + `10-tender_kien-truc.html` (việc cụ thể ở mục 8) + 1 dòng `CHANGELOG.md`; `kiemthu` xanh. `.claude\skills\10-tender` là junction tới `SKILL\10-tender` nên không cần chép; git theo dõi cả 2 đường dẫn → commit cả hai.

## 4. P0 — Đo tay trên 4 dự án (01/12, Q2 + Q3: user cho đọc, đã chép về `_ACTIVE`)
Chỉ đọc tên file, vai trò, chữ ký file. Nguồn mỗi dự án: `_ACTIVE\<DA>\10_TENDER\_data\FILE_INDEX.kiemke.json`, `FILE_INDEX.kiemke-tool.json`, `_chuky.json`, `_cauhinh.json`. Vai trò cuối = nháp máy rồi áp dòng LLM (`_loc` theo `row_match`, `td.py:298`). Đo bằng script tạm trong REPL, chưa ghi vào repo.

### 4a. Hiện trạng
| Dự án | File | Máy đoán (đúng) | LLM viết | Kiểu LLM viết |
|---|---|---|---|---|
| Blanca_City | 773 | 1 (1) | **773 dòng** | từng ID, không `_loc` → tốn nhất |
| SOFITEL | 1175 | 818 (804) | 39 dòng | 11 `_loc` + 28 ID |
| TCX | 529 | 1 (1) | 10 dòng | 10 `_loc` theo thư mục |
| GBIA_VVIP | 23 | 0 | 9 dòng | 2 `_loc` + 7 ID |

Máy cũ đoán sai ở SOFITEL (14): 4 annex mẫu hợp đồng `Tham khảo`→`Ngoài scope`; 9 file TCQ đợt cũ `Làm rõ`→`Bản cũ/Trùng`; 1 khác.

### 4b. Thử luật mới (mô phỏng, chưa code)
| Luật | Lớp | Blanca | SOFITEL | GBIA | Ghi chú |
|---|---|---|---|---|---|
| File BOQ trong `_cauhinh` → Chính | L1 | 1/1 | 1/1 | 1/1 | TCX 1/1 |
| Trùng nội dung (md5/size, CRC trong zip) với file **đợt trước** → Bản cũ/Trùng, giữ bản đầu | L3 | 219/219 | 0 lần áp | – | Phải **khác đợt**: trùng cùng đợt ở SOFITEL (Preamble ở cả Phase 1 và 2, logo trong zip MEP) là đúng cả 2 → bản đầu 23/23 sai khi không có điều kiện này. Không đè `Ngoài scope` |
| Cùng Số BV, PDF ở thư mục/đợt khác → cũ = Bản cũ/Trùng, mới = Bổ sung/Thay thế | L3 | – | – | 4/4 | thứ tự theo đợt/batch |
| DWG có PDF cùng tên/Số BV → Bản cũ/Trùng; không có PDF → để trống + cờ XEM | L2 chung (đặc trưng `co_pdf_cung_ten`) | **0/306** (kiểm lại 02/12; 295/296 cũ là nhãn LLM "DWG, đã có PDF", máy không tự ra; 306 = 507 − 201 DWG trùng khác đợt, mục 11) | (tool cũ đã gán) | – | Blanca có **507** DWG, 24 PDF; 0 DWG có `Số BV`, 0 DWG trùng tên PDF (PDF gộp nhiều tờ, DWG từng tờ trong `CAD_…/`). Cần đặc trưng mới, xem mục 10. Sai 1 = F0435 (DWG không có PDF). **Không** rẽ theo mẫu: TCX (`mau: tu_lap_vn`) LLM cũng gán `\.dwg$` → Bản cũ/Trùng vì đã có PDF (`TCX FILE_INDEX.kiemke.json`) |
| Ảnh jpg/png/heic → Tham khảo | L2 chung | 224/224 | – | – | thấp hơn `Ngoài scope` (SOFITEL ảnh trong zip MEP) |
| Chuỗi Làm rõ cùng **tên chuẩn** ở nhiều đợt → bản mới nhất (hoặc bản trong `_cauhinh.tcq` / `_cauhinh.takenote`) giữ Làm rõ + `Thay thế cho`, bản còn lại Bản cũ/Trùng | L1+L3 | – | **8/9** lỗi máy cũ (kiểm lại 01/12) | – | Tên chuẩn (MÁY): chỉ tên file, NFC, chữ thường, bỏ hậu tố `[-_ .]+(updated?\|final\|rev(?:[-_. ]+\w+\|\d+)\|r\d+\|v\d+)$` ngay trước đuôi (bắt buộc có dấu tách: bản cũ `[-_ ]*` cắt `floor1→floo`, `preview→p`, gộp sai `floor1`/`floor2`; `rev` phải theo sau bởi dấu tách hoặc số để bắt `_Rev-05`/`REV.00`/`rev01` mà không ăn `_review`/`_revised` — chạy thử 02/12); **giữ số** (`tcq.05` ≠ `tcq.01`) và giữ đuôi. Nhóm SOFITEL ra: `tcq.xlsx` 7 file (anchor `tcq` F0604, 6 bản cũ), `takenote` F0002 (anchor) + F0634, `tcq.05-replied.pdf` F1161 (đợt 7) + **F1165** (`-updated`, đợt 8) → F1165 mới hơn giữ Làm rõ, `Thay thế cho` F1161. File replied từng đợt (F0603/F0606/F0609/F0632/F1149/F1173), F0013, F0630 mỗi file 1 nhóm → không đụng. Anchor `_cauhinh` không phải bản mới nhất, hoặc không xếp được đợt → Cờ XEM. Lỗi thứ 9 **F0607** (`tcq.01-replied.xlsx`, bị gộp vào TCQ gộp F0604) không có tên chung với file nào → để L5 (luật cho 1 ca là khớp ép) |
| Annex / specimen of contract → Ngoài scope (thay vì Tham khảo) | L2 chung | – | sửa được 4 | – | theo bảng vai trò bước 1: "annex hợp đồng mẫu" = Ngoài scope |

**Kết quả:** ~~Blanca máy tự gán 751/773, đúng 750 (99,9%)~~ → sửa 02/12: 750/773 = **97,0%** độ phủ (99,9% là độ chính xác trên file đã gán), và chỉ đạt nếu có đặc trưng DWG thay `co_pdf_cung_ten`; không có luật DWG chỉ còn **445/773 (57,6%)** = 1 BOQ + 1 msg + 219 L3 (201 DWG, 12 png, 3 pdf, 3 jpg) + 224 ảnh, còn 306 DWG + 22 file (21 PDF, 1 xlsx) cần đọc mail; tính riêng file không phải DWG: 244/266 = 91,7% (mục 11). GBIA: L1 (F0001) + L3 Số BV trùng (F0007, F0008, F0014, F0015) = 5/9 dòng LLM; thêm luật 4c `material status` (F0003) = 6/9; thêm `approved` + có Số BV (2 dòng `_loc` Batch 1/2) = 8/9; còn F0002 (Basic Design) cho LLM. Ghi chú "PDF scan" của 2 dòng Batch cần L4 nhưng không ảnh hưởng vai trò. TCX gần như toàn luật thư mục riêng dự án → vẫn LLM, nhưng chỉ 10 dòng `_loc` nên rẻ.

### 4c. Luật ứng viên xếp CHUNG / RIÊNG (từ `_loc` LLM đã viết)
| Luật LLM đã viết | Dự án | Xếp | Dạng chung đề xuất |
|---|---|---|---|
| `\.dwg$` → Bản cũ/Trùng | TCX | CHUNG **có điều kiện** | đặc trưng DWG mới (thư mục CAD ↔ PDF cùng cấp, mục 10, đo ở P2); `co_pdf_cung_ten` đã loại (0/306 Blanca). Không đạt → không thành luật chung, DWG để L5 1 dòng `_loc` |
| `/Render/` → Tham khảo | TCX | CHUNG | `render|concept|perspective` → Tham khảo |
| `^PHẠM VI CÔNG VIỆC` → Scope | TCX | CHUNG | `ph[aạ]m vi c[oô]ng vi[eệ]c` (cùng nghĩa PVCV) → Scope |
| `09[b-e] ` annex → Ngoài scope | SOFITEL | CHUNG | `specimen|annex|mẫu hợp đồng` → Ngoài scope |
| `SSP-ID works-Tender queries TCQ.xlsx` đợt 3–9 → Bản cũ | SOFITEL | CHUNG (dạng L3) | TCQ nhiều đợt (bảng 4b) |
| `Drawing Register.pdf` → Chính | SOFITEL | CHUNG | `drawing register|drawing list` → Chính |
| `material status` (ghi chú F0003) → Tham khảo | GBIA | CHUNG | `material[ _-]*(status\|approval)\|(?-i:\bMAR\b)` → Tham khảo (cờ XEM). `MAR` phải có `\b` **và** phân biệt hoa thường: `\bmar\b` không cờ i vẫn trúng tháng "Mar" trong tên file (`15 Mar 2026`) |
| `Approved with comment - Batch n/` → Chính | GBIA | CHUNG có điều kiện | `approved` + có Số BV → Chính; batch sau thay batch trước theo L3 |
| `OneDrive_1_6-10-2026.zip`, `PHASE 1/20260605…`, `5.261014_ADD01/MAIN LOBBY`, `AREA 51` | SOFITEL | RIÊNG | tên thư mục/đợt cụ thể |
| `^2.261030_HSTK ID/260731`, `L1/L6 General Plans`, `Định hướng BOQ`, `Ke hoach tinh khoi luong` | TCX | RIÊNG | |

Máy xếp CHUNG/RIÊNG theo mục 1 sẽ phải ra đúng bảng này: đây là ca kiểm thử của P3.

### 4d. Bộ đáp án đo
- P0 chính thức (khi code): chép 4 bộ FILE_INDEX (chỉ ID, Đường dẫn, Trong zip, Loại, Số BV, Đợt, Vai trò cuối, Thay thế cho) + chữ ký → `DOCS\scan-toi-uu\tender-test\kiemke_mau\<DA>\`; `do_kiemke.py` (MÁY) in bảng 4a/4b.
- Chỉ số: % file máy tự gán đúng; số dòng LLM phải viết; số luật CHUNG trúng ở dự án khác dự án sinh ra nó; luật CHUNG nào sai > 0 ở dự án nào.
- Cổng nhận: mỗi luật CHUNG đúng 100% trên 4 dự án (sai thì thêm điều kiện hoặc hạ xuống XEM). Blanca: có đặc trưng DWG → ≥ 95% máy tự gán trên 773 file; không có → cổng đổi thành **số dòng LLM ≤ 23** (1 dòng `_loc` DWG + 22 file), không dùng % vì phần không DWG chỉ đạt 244/266 = 91,7% (mục 11).

## 5. Thứ tự làm (sửa sau P0)
1. P1 cổng L6.  2. P2 L1 + L3 (trùng nội dung khác đợt, Số BV, chuỗi TCQ) — lợi lớn nhất (Blanca −219 dòng LLM).  3. P3 luật CHUNG/RIÊNG + đưa luật 4b/4c vào kho chung (duyệt trong chat).  4. P4 L4 (PDF scan, tiêu đề trang 1).

## 6. Câu hỏi mở
- Q1–Q3 đã trả lời 01/12. Session 01/12 không code theo yêu cầu user.
- **Q4 (đã trả lời 02/12: đồng ý cả 3):** user xác nhận sửa `form\COT.json`: thêm `Nguồn vai trò` (DS 7 giá trị), `Cờ vai trò` (CHU), thêm `"kiemke-tool"` vào `buoc` của `Thay thế cho`.

## 7. Phản biện 01/12 (nhận xét ngoài, đã kiểm với code + dữ liệu)
| Ý phản biện | Kết luận | Đã sửa ở |
|---|---|---|
| Dán lặp dòng 1–75 vào giữa bảng 4c | Đúng (dòng `\.dwg$` mất `$`) | 4c |
| Bỏ `""` khỏi `VT_DOC` ảnh hưởng ngoài `trang` | Đúng: `pdf_rows` dùng cho trang/nap_trang/dwg_trang. Đây là chủ ý (cổng), nhưng plan phải ghi rõ | mục 0, P1 |
| `COT.json` thiếu `Nguồn vai trò`; `Thay thế cho` thiếu `kiemke-tool` | Đúng (`COT.json:18`) | P1 |
| "Không đè" mâu thuẫn "bất đồng → XEM"; `Vai trò` là DS không ghi được XEM | Đúng | mục 2 (ghép), cột `Cờ vai trò` |
| L4 cần trang 1 trước khi có `_text` | Đúng về thứ tự. **Sai** ý "trùng code đọc PDF": `td.py:10` đã import `doc_pdf` từ `scan_core`. Không chuyển L4 sang `trang` được vì `trang` chỉ đọc file có vai trò (vòng lặp) | mục 2 L4, P4 |
| Đồng bộ `.claude\skills` ↔ `SKILL` thừa | Đúng (junction). Nhưng git theo dõi cả 2 đường dẫn → vẫn commit cả hai | mục 3 |
| Chưa định nghĩa "từ vựng chung" | Đúng | mục 1 |
| Schema luật thiếu phủ định / ưu tiên / cờ | Đúng | mục 1 (dạng luật) |
| Máy người dùng ghi bộ đếm vào `_MASTER` | Đúng ý (trích `SKILL.md:140` chưa trúng: dòng đó nói `SKILL\`; căn cứ đúng là mẫu `nho_local`/`nho.json`, `SKILL.md:53`) | mục 1 |
| Trùng tên `--duyet-luat` | Một nửa: khác lệnh (`phanloai` vs `kiemke`) nên không đụng nhau, nhưng dễ nhầm → đổi tên | mục 1, 1b |
| Luật TCQ sẽ gán sai F0002/F1165/F0013/F0630 SOFITEL | Đúng nếu áp cho mọi file Làm rõ → giới hạn "cùng tên" | 4b |
| Luật DWG "không áp `tu_lap_vn`" ngược dữ liệu TCX | Đúng | 4b |
| Blanca DWG 507 chứ không phải 296 | Đúng (kiểm `FILE_INDEX.kiemke-tool.json`: 507 DWG), 296 là sau L3 | 4b |
| GBIA đã đạt 6/9, có thể 8/9 | Một nửa: 8/9 đúng **sau P3**; "đã đạt 6/9" sai vì luật `material status` chưa có, L1+L3 chỉ 5/9 | 4b kết quả, P2 |
| Thứ tự `dot_of` / ngày / Batch chưa rõ | Đúng (Blanca stt 999, GBIA 2 batch cùng đợt) | mục 2 L3 |

## 8. Đối chiếu sơ đồ kiến trúc `DOCS\Flowchart\10-tender_kien-truc.html` (01/12)
Sơ đồ vẽ đúng code **hiện tại** (chưa có L0–L6). Kiểm từng ý với code:

| Ý | Kết luận | Xử lý |
|---|---|---|
| Ô MÁY cột ① gộp `init · kiemke · trang`, mũi tên "vai trò, chữ trang" đi thẳng sang bước 2, bỏ qua ô LLM "1 kiemke" | **Sai thứ tự** so với `SKILL.md:21` (`trang` chạy sau bước 1). Hiện vô hại vì `VT_DOC` có `""`; sau P1 thành lỗi thật (`trang` trước bước 1 = bỏ hết PDF trống) | P1 ghi thứ tự; sơ đồ tách `trang` thành ô MÁY sau ô LLM 1, mũi tên vai trò đi LLM 1 → trang → bước 2 |
| Ô LLM "1 kiemke: gán vai trò file, **bỏ thư mục rác**" | Sai: `bo_thu_muc` là MÁY (`_cauhinh.json`, = L0); LLM thấy thư mục lạ chỉ hỏi user, không tự thêm (`buoc\1-kiemke.md` mục 1) | sơ đồ sửa chữ ô LLM 1 |
| Ô LLM 1 không nhắc README (đợt hiệu lực, bẫy) | Đúng, thiếu đầu ra (`buoc\1-kiemke.md` mục 4–5) | thêm vào ô LLM 1 khi vẽ lại |
| Không có nguồn `_MASTER\kiemke` và vai "người quản lý" ghi kho chung | Đúng với hiện tại (chưa có); Code ID cũng thiếu đường `nap_codeid.py` → `nho.json` | P3: thêm (xem dưới) |
| Ô LLM 1 ghi "1 subagent" cho cả bộ file | Đúng hiện tại; sau plan LLM chỉ còn L5 (Blanca ~22/773 file) | P2–P4 sửa chữ ô |

**Việc sửa sơ đồ theo từng bước** (MÁY = code, LLM = suy luận, theo quy ước sơ đồ):
- Ngay khi làm P1 (sửa cả lỗi hiện tại): tách ô `trang` sau ô LLM 1; ô LLM 1 bỏ "bỏ thư mục rác", thêm "README: đợt hiệu lực, bẫy"; ô MÁY ghi `L6 cổng: PDF thiếu vai trò không đọc`; ô Lưu trữ ① thêm cột `Nguồn vai trò` / `Cờ vai trò`.
- P2: ô MÁY `kiemke` ghi `L0 rác · L1 cấu hình · L3 cấu trúc bộ hồ sơ (Số BV, đợt/batch, trùng nội dung khác đợt)`.
- P3: thêm ô Nguồn `_MASTER\kiemke` (`luat_vaitro.json`, `tu_vung.json`) → mũi tên "luật chung" vào `kiemke`; ô Lưu trữ thêm `luat_vaitro.local.json`, `_luat_thongke.json`, `_luat_de_xuat.json`; nhánh nét đứt NGƯỜI "Người quản lý duyệt trong chat" → MÁY `--duyet-luat-chung` → `_MASTER\kiemke` (vẽ chung với `nap_codeid.py` → `nho.json`); ô "Tender sửa tay" thêm `kiemke --da-xem-luat`.
- P4: ô MÁY thêm `L4 trang 1 (từ _text nếu có)`, Lưu trữ thêm `_trang1.json`; ô LLM 1 đổi thành `L5: file còn trống + quan hệ thay thế cần đọc mail`.

## 9. Phản biện lần 2 01/12 (sau mục 8; đã kiểm với code + dữ liệu)
| Ý phản biện | Kết luận | Đã sửa ở |
|---|---|---|
| P1 còn chờ xác nhận `COT.json` | Đúng; ghi thành Q4, chặn P1 | mục 6, P1 |
| `COT_PHANLOAI_TU_TINH` thiếu 2 cột mới → `pull_user` kéo nhầm | Đúng (`td.py:2889`, `td.py:2541`: chỉ bỏ cột `build` và cột trong hằng này) | P1 |
| `write_reg` chưa tô FILE_INDEX | Đúng (`td.py:2841` chỉ nhánh SCOPE/CAU_TAO) | P1 |
| Chưa nói `merge` giữ nguồn L1–L4 ra sao | Đúng. Cách làm: dùng `src` + `tool_val` có sẵn trong `merge` (`td.py:342-343`) | P1 |
| Luật TCQ không giải thích 9/9; F1165 có thể bị đánh nhầm | Đúng một phần: luật "cùng tên với `tcq`" chỉ ra 6/9 (takenote cũng cần, F1161 cần bỏ hậu tố `-updated`). Chạy thử tên chuẩn trên 19 file Làm rõ SOFITEL: 8/9, F1165 giữ Làm rõ (là bản mới). F0607 không có luật chung hợp lý → L5; con số "9" trong plan cũ sai | 4b |
| `doc_pdf` đọc mọi trang | Đúng (`scan_core.py:178`). Chọn hàm `trang1` trong `td.py` + import `title_guess`, không xin sửa `_core` | P4 |
| `MAR` thiếu `\b` | Đúng; thêm: `\b` thôi chưa đủ nếu so không phân biệt hoa thường (tháng "Mar") | 4c |

## 10. Phản biện lần 3 02/12 (audit ngoài; đã kiểm với code + dữ liệu)
| Ý phản biện | Kết luận | Đã sửa ở |
|---|---|---|
| Luật DWG `co_pdf_cung_ten` khớp 0/306 ở Blanca (ghi 296 là sai, sửa ở mục 11), không phải 295/296 | **Đúng, chặn cổng Blanca ≥ 95%**. 507 DWG, 24 PDF; 0 `Số BV`, 0 trùng tên (`_ACTIVE\Blanca_City\10_TENDER\_data\FILE_INDEX.kiemke-tool.json`); 303 ghi chú LLM "DWG, đã có PDF" (`FILE_INDEX.kiemke.json`). 99,9% là độ chính xác, độ phủ là 97,0% | 4b, Kết quả |
| L3: "trùng nội dung giữ bản đầu" ngược "Số BV / tên chuẩn giữ bản mới" | Đúng. Chốt: trùng nội dung chạy trước; md5↔CRC so bằng CRC32 file đĩa khi cùng size; "khác đợt" = chuỗi cột `Đợt` | mục 2 L3 |
| `(gốc)` có `dot_of` = 0 → F0002 bị xếp cũ hơn F0634 | Đúng cơ chế (`td.py:244`), hậu quả chỉ là **cờ XEM thừa** (anchor `_cauhinh` vẫn giữ Làm rõ). "F0002 mới hơn" chưa chứng minh (F0002 8,9 MB, mtime sớm hơn F0634 154 s, `_chuky.json`). Chốt `(gốc)` = 999 | mục 2 L3 |
| Cú pháp CLI đặt GOC sai/thiếu | Đúng (`td.py:3778` lấy `rest[0]` làm GOC) | 1b |
| `doc_file` cho xlsx | Một phần: `xem()` không sheet chỉ trả tên sheet (đúng); "chỉ nhận đường dẫn" sai (openpyxl nhận BytesIO); `.xls`/xlsx trong zip = 0 file ở 4 dự án. Thêm `doc_file.dai`, PDF 0 trang, try/except | P4 |
| `merge()`: `tool_val` là tuple, `(xóa)`, cờ khi user sửa | Đúng | P1 |
| Regex tên chuẩn `[-_ ]*` ăn chữ, không bắt `Rev-05` | Đúng, chạy thử: `lv1→l`, `floor1→floo`, `preview→p`, `x_rev-05` giữ nguyên | 4b |
| Thiếu file gộp bộ đếm; chưa ghi `re.I` + basename | Đúng | mục 1 |
| `check` đã bắt thiếu Vai trò; chỗ cần sửa là `trang` + `docsau` | Đúng (`COT.json:16` `bat_buoc`; `docsau.py:1601`, không phải 1599) | P1 |
| `COT.json` modified ở `.claude\skills` | **Sai**: 2 đường dẫn cùng blob `9a1215b…`, `git diff` rỗng; chỉ lệch stat qua junction | – |

**Đặc trưng DWG thay `co_pdf_cung_ten` (đo thử 02/12, script tạm, chưa code):** "nhánh thư mục có PDF" (đi lên thư mục cha tới khi gặp thư mục chứa PDF) trúng 306/306 DWG sau L3, nhưng 149 chỉ trúng ở cấp 2 (ngay dưới đợt) và **F0435 cũng trúng** → quá rộng; cấp ≥ 3 chỉ 157. Hướng đo ở P2: so tên **thư mục CAD với PDF cùng cấp** (`CAD_BUILT-IN&DOOR-REV.00` ↔ `1BR_BUILT-IN&DOOR.pdf`, `…/CAD/` ↔ `…/PDF/`). Không đạt ≥ 95% thì DWG để L5 với 1 dòng `_loc` (như TCX) — vẫn rẻ; cổng Blanca khi đó = số dòng LLM ≤ 23 (không tính lại % không gồm DWG: chỉ 91,7%, mục 11).

## 11. Phản biện lần 4 02/12 (audit ngoài; đã kiểm với code + dữ liệu)
| Ý phản biện | Kết luận | Đã sửa ở |
|---|---|---|
| Blanca: DWG sau L3 là 306, không phải 296; máy gán khi không có luật DWG = 445/773 (57,6%), không phải ~455 (58,9%); 4c + cổng còn giữ luật DWG cũ | **Đúng**, đo lại bằng script tạm (`_chuky.json` md5+size, cột `Đợt`, `FILE_INDEX.kiemke-tool.json`): 507 DWG; trùng khác đợt 219 = 201 DWG + 12 png + 3 pdf + 3 jpg; 10 DWG trùng cùng đợt (296 = 507 − 201 − 10 là con số sai); ảnh 239, 15 nằm trong 219 → 224. **Thêm:** cổng dự phòng "tính lại không gồm DWG" cũng rớt (244/266 = 91,7%) → đổi cổng dự phòng sang số dòng LLM | 4b, Kết quả, 4c, 4d, mục 10 |
| `merge()`: `b == "user"` vừa xóa cờ vừa ghi `XEM` | **Đúng**. Chốt theo `code_id.co_highlight` (`_core/code_id.py:217-219`, User không highlight): user → cờ rỗng, không `XEM`, không giữ `Luật chưa duyệt`; chỉ LLM khác nháp máy mới ghi `XEM` | P1 |
| Regex `rev[-_. ]*\w+` ăn `_review`/`_revised` | **Đúng**, chạy thử: cũ `x_review→x`, `x_revised→x`; mới `rev(?:[-_. ]+\w+\|\d+)` giữ nguyên 2 tên này, vẫn bắt `Rev-05`, `REV.00`, `rev01`, `rev_final`. Nhóm 8/9 SOFITEL không đổi (chỉ dùng `-updated`) | 4b |
| Luật thiếu trường `id` | **Đúng** | mục 1 |
| `(gốc)` quy đổi ở đâu; dòng `dot_of` | **Đúng**: `dot_of` = `td.py:241-248`, `(gốc)` trả 0 ở `:244`; còn dùng ở `:661`, `:717`, `:1413`, `:1446` → chỉ quy đổi trong L3 | mục 2 L3 |

## 12. Thay đổi plan đã duyệt
- 02/12/2026: mục 1 thêm nguồn khởi tạo từ vựng chung = các dạng chung ghi sẵn trong plan (user chốt trong chat), vì 4c đòi máy xếp CHUNG cho `drawing register`, `material status`, `approved` mà 2 nguồn cũ không có các từ này.
- 02/12/2026 (quyết định cổng 4d, user chốt trong chat): giữ 2 luật chung cũ `chung-tcq` (sai F0607) và `chung-tien-do-noi-quy` (sai F1050) không hạ XEM, 2 file để L5; không duyệt luật ảnh → cổng Blanca ≥ 95% không đạt theo lựa chọn user (máy tự gán 526/773 = 68%).
- 02/12/2026 (chiều, user "duyệt hết"): duyệt luật ảnh `chung-tham-khao-jpe-g-png-heic-gif-bmp-tiff` → Blanca máy tự gán 750/773 = 97,0%, dòng LLM bước 1 còn 23 → **cổng Blanca đạt**. Giữ 2 luật cũ (F0607, F1050 để L5). Chuyển 2 file build nằm nhầm trong `Blanca_City\00_input\261106_Lan2` (BOQ_TRACK, DMVT 261109, trùng md5 bản ở 03_boq) sang `10_TENDER\03_boq\_backup\tu_00_input_261202\`. Chạy `kiemke --da-xem-luat` trên GBIA thật: máy gán 22/23, check 0 LỖI.
