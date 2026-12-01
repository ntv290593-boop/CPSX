# PLAN — Kiemke lọc nhiều lớp + luật vai trò dùng chung (10-tender, bước 1)

Ngày: 2026-12-01 · Trạng thái: **CHỜ LÀM** (user duyệt hướng 01/12; Q1, Q2, Q3 trả lời 01/12; P0 đo tay xong 01/12; phản biện 01/12 đã nhập, xem mục 7; chưa code) · Skill: `SKILL\10-tender` (01-scan đóng băng, không đụng `_core` trừ khi user cho)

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
| Bộ đếm | Người quản lý gộp từ các dự án bằng script (kiểu `nap_codeid.py`) | `trung`/`bi_sua` từng luật chung ghi ở `<GOC>\10_TENDER\_data\_luat_thongke.json` |
| Ở dự án mới | Áp ngay, `Cờ vai trò` = `Luật chưa duyệt` + highlight tới khi user xem và chạy `kiemke <GOC> --da-xem-luat` (ghi `kiemke_luat_da_xem: true` vào `_cauhinh.json`, như `phanloai --duyet-luat` ở `td.py:1188`) | Không áp |

**Quy tắc code:** dự án mới **không viết hàm riêng cho dự án**. Thiếu cách lọc thì:
1. Trước hết viết luật dữ liệu bằng các đặc trưng có sẵn (JSON, không code).
2. Đặc trưng có sẵn không đủ thì thêm **đặc trưng mới dạng tổng quát** vào `td.py` (có tham số, không có tên dự án trong code) + ca kiểm thử trong `kiemthu.py`.
3. Cấm: `if du_an == ...`, đường dẫn/tên file cụ thể trong code.

**Máy tự xếp luật đề xuất vào CHUNG hay RIÊNG** (MÁY):
- **RIÊNG** khi regex có: tên `du_an` trong `_cauhinh`; tên thư mục đợt (dạng `dot_of` `^\d+\.\d{6}` hoặc `^\d{6}_`); đường dẫn neo `^` vào thư mục cụ thể; chữ số ≥ 3 ký tự; ngày.
- **Từ vựng chung** = `_MASTER\kiemke\tu_vung.json` (khởi tạo từ regex của `vai_tro_doan` + bảng vai trò `buoc\1-kiemke.md`; chỉ lớn lên khi người quản lý duyệt luật). Token có trong đó → ứng viên CHUNG.
- Token không thuộc 2 nhóm trên: có trong tên file ≥ 2 dự án của bộ mẫu `kiemke_mau` → ứng viên CHUNG; còn lại **mặc định RIÊNG** (an toàn: luật riêng sai chỉ hỏng 1 dự án). Vd `Định hướng BOQ`, `Ke hoach tinh khoi luong` chỉ có ở TCX → RIÊNG.
- Ứng viên CHUNG chờ người quản lý duyệt. Có thể đề xuất bản tổng quát hóa (vd `batch 1` → `batch \d+`).
- Mỗi dự án đếm `trung` / `bi_sua` của luật CHUNG vào `_data\_luat_thongke.json` (không ghi `_MASTER`). Người quản lý gộp: `bi_sua` ≥ 2 và > 30% `trung` → `--luat-cho-duyet` đề xuất hạ xuống chỉ XEM; người quản lý quyết.

Dạng 1 luật (bộ đếm không nằm trong file luật chung):
```json
{"ten": "MAR material status", "vai_tro": "Tham khảo", "pham_vi": "chung",
 "dk": [{"dac_trung": "ten_file", "rx": "material[ _-]*status"},
        {"dac_trung": "loai", "rx": "^xlsx?$"},
        {"dac_trung": "co_pdf_cung_ten", "khong": true}],
 "uu_tien": 50, "co": "XEM",
 "tu_du_an": "GBIA", "trang_thai": "de_xuat|duyet"}
```
- `dk`: AND các điều kiện; `khong: true` = phủ định. Đặc trưng cấu trúc (`co_pdf_cung_ten`, `co_so_bv`, `trung_noi_dung_dot_truoc`…) là hàm tổng quát trong `td.py`, luật chỉ gọi tên.
- `uu_tien`: số lớn thắng giữa các luật cùng lớp (vd `Ngoài scope` > ảnh → Tham khảo).
- `co`: cờ ghi vào cột `Cờ vai trò` khi luật trúng (vd luôn XEM).

## 1b. Duyệt luật chung trong chat (Q1, user trả lời 01/12)
Không có giao diện Excel. Người quản lý làm việc bằng Claude Code (CLI hoặc IDE).
```
 kiemke --de-xuat-luat <GOC>  (MÁY) ─► _data\_luat_de_xuat.json (CHUNG/RIÊNG máy tự xếp)
        │
 kiemke --luat-cho-duyet       (MÁY) ─► in bảng gọn: id, luật, vai trò, phạm vi, từ dự án,
        │                               số file trúng ở dự án này, ví dụ 3 tên file
        ▼
 Model trình bảng trong chat ─► người quản lý trả lời: "duyệt 1,3 · sửa 2 thành batch \d+ · bỏ 4"
        │                                                            (NGƯỜI)
        ▼
 kiemke --duyet-luat-chung 1,3 / --sua-luat 2 "<rx>" / --bo-luat 4   (MÁY ghi _MASTER\kiemke\luat_vaitro.json; chỉ chạy ở máy người quản lý)
        │  mỗi luật ghi: ngay_duyet, duyet_qua = "chat", tu_du_an
        ▼
 Chạy lại kiemke trên dự án để thấy tác dụng; kiemthu phải xanh
```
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
                                không xếp được (bằng nhau ở cả 3) → Cờ vai trò XEM. (Blanca `261027_…`/`261106_…` có stt 999; GBIA Batch 1/2 cùng đợt `01. HSMT_20261114`)
L4 Nội dung trang 1 ...... MÁY  khung tên/tiêu đề (AS-BUILT, SCHEDULE…), xlsx có cột Qty/Unit/Rate, lop KHÔNG → Ghi chú "scan"
                                (chạy TRONG kiemke, chỉ file còn trống sau L1–L3: đọc trang 1 bằng doc_pdf đã import ở td.py:10,
                                 cache _data\_trang1.json theo chữ ký; không đợi `trang` vì `trang` chỉ đọc file đã có vai trò)
L5 LLM ................... LLM  file còn trống, đọc mail đợt, quan hệ thay thế cần phán đoán
L6 Cổng .................. MÁY  bỏ "" khỏi VT_DOC; lớp bất đồng → Cờ vai trò XEM; cột "Nguồn vai trò"
```
Ghép: máy **chạy đủ L1–L4** cho mọi file, rồi lấy vai trò của lớp cao nhất có kết quả theo thứ tự user > LLM (L5) > L1 > L2 riêng > L3 > L2 chung > L4 (lớp thấp không đè). Nếu một lớp thấp hơn cho vai trò khác → `Cờ vai trò` ghi `XEM: <lớp> nói <vai trò>`. `Vai trò` là DS đóng (`COT.json:16`) nên không bao giờ ghi chữ XEM vào đó.

## 3. Việc
- [ ] **P1 – L6 cổng**: bỏ `""` khỏi `VT_DOC`; `trang` **và** `check` báo PDF bị bỏ vì thiếu vai trò (ảnh hưởng cả `tim`/`ungvien`/`docsau`/`dwg_trang`, mục 0). Sửa `form\COT.json` (user đã duyệt cột này 01/12; `SKILL.md:136` form chỉ đổi khi user yêu cầu → xác nhận lại 2 ý dưới trước khi code):
  - thêm `Nguồn vai trò`: `DS`, `buoc: ["kiemke-tool"]`, `ds: ["User","LLM","Cấu hình","Luật riêng","Cấu trúc","Luật chung","Trang 1"]`; máy tính lại mỗi lần ghép (user sửa tay `Vai trò` qua `pull_user` → `User`);
  - thêm `Cờ vai trò`: `CHU`, `buoc: ["kiemke-tool"]` (như `Cờ phân loại`);
  - `Thay thế cho`: thêm `"kiemke-tool"` vào `buoc` (L3 tự điền), hiện chỉ có `["kiemke"]` (`COT.json:18`).
- [ ] **P2 – L1 + L3**: vai trò từ `_cauhinh`; Số BV trùng giữa các đợt/batch (thứ tự ở mục 2, L3). Đo lại trên GBIA: P2 riêng phải ra 5/9 dòng LLM; sau P3 (luật `material status`, `approved` + Số BV) ≥ 8/9.
- [ ] **P3 – L2 + CHUNG/RIÊNG**: `luat_vaitro.json` + `.local.json`; đưa regex hiện có của `vai_tro_doan` sang file luật chung (code chỉ còn bộ máy áp luật); lệnh `kiemke --de-xuat-luat` (so vai trò cuối với đoán của máy → luật đề xuất, tự xếp CHUNG/RIÊNG); lệnh duyệt cho người quản lý; đếm `trung`/`bi_sua`.
- [ ] **P4 – L4**: đặc trưng trang 1 / cột xlsx, viết trong `td.py` (không sửa `_core`, chỉ dùng `doc_pdf` đã import). Chạy trong `kiemke`, chỉ trên file còn trống, cache theo chữ ký. `lop KHÔNG` ở trang 1 chỉ ghi `Ghi chú` "scan", không đổi vai trò (bìa ảnh không chắc cả file là scan).
- [ ] Mỗi bước: sửa `buoc\1-kiemke.md` (LLM chỉ còn L5, ghi thêm luật dạng `.local`), `SKILL.md`, flowchart `DOCS\Flowchart\10-tender_flowchart.md` + `10-tender_kien-truc.html` + 1 dòng `CHANGELOG.md`; `kiemthu` xanh. `.claude\skills\10-tender` là junction tới `SKILL\10-tender` nên không cần chép; git theo dõi cả 2 đường dẫn → commit cả hai.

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
| DWG có PDF cùng tên/Số BV → Bản cũ/Trùng; không có PDF → để trống + cờ XEM | L2 chung (đặc trưng `co_pdf_cung_ten`) | 295/296 | (tool cũ đã gán) | – | Blanca có **507** DWG; 296 = phần còn lại sau luật trùng nội dung L3. Sai 1 = F0435 (DWG không có PDF). **Không** rẽ theo mẫu: TCX (`mau: tu_lap_vn`) LLM cũng gán `\.dwg$` → Bản cũ/Trùng vì đã có PDF (`TCX FILE_INDEX.kiemke.json`) |
| Ảnh jpg/png/heic → Tham khảo | L2 chung | 224/224 | – | – | thấp hơn `Ngoài scope` (SOFITEL ảnh trong zip MEP) |
| Cùng tên file TCQ gộp (chuẩn hóa tên) ở nhiều đợt → bản trong `_cauhinh.tcq` là Làm rõ, các bản cùng tên đợt khác là Bản cũ/Trùng | L1+L3 | – | sửa được 9 lỗi máy cũ | – | Chỉ áp cho file **cùng tên** với `tcq`. Không đụng file Làm rõ khác tên: `takenote` F0002 (chuỗi riêng, so với F0634), TCQ05 update F1165, mẫu TCQ trống F0013, file kèm TCQ03 F0630 |
| Annex / specimen of contract → Ngoài scope (thay vì Tham khảo) | L2 chung | – | sửa được 4 | – | theo bảng vai trò bước 1: "annex hợp đồng mẫu" = Ngoài scope |

**Kết quả:** Blanca máy tự gán 751/773, đúng 750 (99,9%); LLM còn ~22 file (PDF/xlsx cần đọc mail). GBIA: L1 (F0001) + L3 Số BV trùng (F0007, F0008, F0014, F0015) = 5/9 dòng LLM; thêm luật 4c `material status` (F0003) = 6/9; thêm `approved` + có Số BV (2 dòng `_loc` Batch 1/2) = 8/9; còn F0002 (Basic Design) cho LLM. Ghi chú "PDF scan" của 2 dòng Batch cần L4 nhưng không ảnh hưởng vai trò. TCX gần như toàn luật thư mục riêng dự án → vẫn LLM, nhưng chỉ 10 dòng `_loc` nên rẻ.

### 4c. Luật ứng viên xếp CHUNG / RIÊNG (từ `_loc` LLM đã viết)
| Luật LLM đã viết | Dự án | Xếp | Dạng chung đề xuất |
|---|---|---|---|
| `\.dwg$` → Bản cũ/Trùng | TCX | CHUNG | DWG có PDF cùng tên/Số BV (bảng 4b) |
| `/Render/` → Tham khảo | TCX | CHUNG | `render|concept|perspective` → Tham khảo |
| `^PHẠM VI CÔNG VIỆC` → Scope | TCX | CHUNG | `ph[aạ]m vi c[oô]ng vi[eệ]c` (cùng nghĩa PVCV) → Scope |
| `09[b-e] ` annex → Ngoài scope | SOFITEL | CHUNG | `specimen|annex|mẫu hợp đồng` → Ngoài scope |
| `SSP-ID works-Tender queries TCQ.xlsx` đợt 3–9 → Bản cũ | SOFITEL | CHUNG (dạng L3) | TCQ nhiều đợt (bảng 4b) |
| `Drawing Register.pdf` → Chính | SOFITEL | CHUNG | `drawing register|drawing list` → Chính |
| `material status` (ghi chú F0003) → Tham khảo | GBIA | CHUNG | `material status|MAR` → Tham khảo (cờ XEM) |
| `Approved with comment - Batch n/` → Chính | GBIA | CHUNG có điều kiện | `approved` + có Số BV → Chính; batch sau thay batch trước theo L3 |
| `OneDrive_1_6-10-2026.zip`, `PHASE 1/20260605…`, `5.261014_ADD01/MAIN LOBBY`, `AREA 51` | SOFITEL | RIÊNG | tên thư mục/đợt cụ thể |
| `^2.261030_HSTK ID/260731`, `L1/L6 General Plans`, `Định hướng BOQ`, `Ke hoach tinh khoi luong` | TCX | RIÊNG | |

Máy xếp CHUNG/RIÊNG theo mục 1 sẽ phải ra đúng bảng này: đây là ca kiểm thử của P3.

### 4d. Bộ đáp án đo
- P0 chính thức (khi code): chép 4 bộ FILE_INDEX (chỉ ID, Đường dẫn, Trong zip, Loại, Số BV, Đợt, Vai trò cuối, Thay thế cho) + chữ ký → `DOCS\scan-toi-uu\tender-test\kiemke_mau\<DA>\`; `do_kiemke.py` (MÁY) in bảng 4a/4b.
- Chỉ số: % file máy tự gán đúng; số dòng LLM phải viết; số luật CHUNG trúng ở dự án khác dự án sinh ra nó; luật CHUNG nào sai > 0 ở dự án nào.
- Cổng nhận: mỗi luật CHUNG đúng 100% trên 4 dự án (sai thì thêm điều kiện hoặc hạ xuống XEM), Blanca ≥ 95% máy tự gán.

## 5. Thứ tự làm (sửa sau P0)
1. P1 cổng L6.  2. P2 L1 + L3 (trùng nội dung khác đợt, Số BV, chuỗi TCQ) — lợi lớn nhất (Blanca −219 dòng LLM).  3. P3 luật CHUNG/RIÊNG + đưa luật 4b/4c vào kho chung (duyệt trong chat).  4. P4 L4 (PDF scan, tiêu đề trang 1).

## 6. Câu hỏi mở
- (hết) Q1–Q3 đã trả lời 01/12. Session 01/12 không code theo yêu cầu user.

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
