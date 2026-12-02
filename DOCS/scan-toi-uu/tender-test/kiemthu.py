"""Kiểm thử skill 10-tender (plan DOCS\\PLAN_TENDER-CODEID-DMVT_2026-10-31.md, mục 8a).

Chạy:  py -I kiemthu.py            cả bộ (--sofitel tự bỏ qua nếu máy không có _ACTIVE)
       py -I kiemthu.py --mau      chỉ logic thuần, dữ liệu mẫu tự dựng
       py -I kiemthu.py --sofitel  chỉ phần cần dữ liệu thật
       thêm --chi=<tiền tố>         chỉ chạy phép kiểm có tên bắt đầu bằng tiền tố (vd --chi=kl1), lặp được

--mau không dùng số liệu dự án. --sofitel chỉ đọc hồ sơ thật, mọi thứ ghi ra thư mục tạm;
script kiểm chữ ký _data thật trước/sau để chắc không ghi vào 10_TENDER thật.
Mỗi GĐ thêm phần kiểm của mình vào đây. GĐ chỉ tính xong khi cả bộ vẫn đạt.
"""
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import traceback
import zipfile

sys.stdout.reconfigure(encoding="utf-8")
ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
TD = os.path.join(ROOT, "SKILL", "10-tender", "tool", "td.py")
GOC_SOFITEL = os.path.join(ROOT, "_ACTIVE", "SOFITEL")

BO_KIEM = []


def kiem(gd, loai):
    def dk(fn):
        BO_KIEM.append((gd, loai, fn))
        return fn
    return dk


def td_that(*args):
    """Chạy td.py đúng tham số, trả (mã thoát, stdout + stderr)."""
    r = subprocess.run([sys.executable, "-I", TD, *args], capture_output=True, encoding="utf-8", errors="replace")
    return r.returncode, r.stdout + r.stderr


def td(*args):
    """Như td_that, nhưng build mặc định bỏ DMVT: các phép kiểm BOQ không cần mở Excel. Kiểm DMVT trong build thì dùng td_that."""
    if args[0] == "build" and "--khong-dmvt" not in args:
        args = (*args, "--khong-dmvt")
    return td_that(*args)


def td_ok(*args):
    rc, out = td(*args)
    assert rc == 0, f"td.py {args[0]} thoát {rc}:\n{out}"
    return out


def doc_index(goc):
    with open(os.path.join(goc, "10_TENDER", "_data", "FILE_INDEX.kiemke-tool.json"), encoding="utf-8") as fh:
        return json.load(fh)["rows"]


def doc_json(goc, ten):
    with open(os.path.join(goc, "10_TENDER", "_data", ten), encoding="utf-8") as fh:
        return json.load(fh)


def duong_dan(rows):
    return {r["Đường dẫn"] for r in rows}


def tao_file(goc_input, rel, noi_dung=b"x"):
    path = os.path.join(goc_input, *rel.split("/"))
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "wb") as fh:
        fh.write(noi_dung)
    return path


def dung_mau(tmp):
    """Dự án giả: 1 thư mục cần loại ở gốc, 1 thư mục cùng tên nằm sâu hơn, 1 thư mục trùng tiền tố."""
    goc = os.path.join(tmp, "DA")
    inp = os.path.join(goc, "hoso")
    for rel in ("boq.xlsx", "tcq.xlsx", "HSMT/spec.pdf", "HSMT/New folder/giu.pdf",
                "New folder/khac_du_an_PVCV.xlsx", "New folder/con/sau.pdf", "New folder 2/giu.pdf"):
        tao_file(inp, rel)
    with zipfile.ZipFile(os.path.join(inp, "New folder", "bo.zip"), "w") as z:
        z.writestr("trong_zip.pdf", b"y")
    td_ok("init", goc, "--input", "hoso", "--boq", "boq.xlsx", "--tcq", "tcq.xlsx", "--du-an", "T")
    return goc


# ---------------------------------------------------------------- GĐ0
BI_LOAI = {"New folder/khac_du_an_PVCV.xlsx", "New folder/con/sau.pdf", "New folder/bo.zip"}
PHAI_GIU = {"boq.xlsx", "tcq.xlsx", "HSMT/spec.pdf", "HSMT/New folder/giu.pdf", "New folder 2/giu.pdf"}


@kiem(0, "mau")
def gd0_chua_cau_hinh_thi_van_quet_het(tmp):
    """Mốc đối chứng: thiếu dòng này thì các phép kiểm 'không có file' dưới đây vô nghĩa."""
    goc = dung_mau(tmp)
    td_ok("kiemke", goc)
    assert BI_LOAI | PHAI_GIU == duong_dan(doc_index(goc))


@kiem(0, "mau")
def gd0_loai_dung_thu_muc_ke_ca_trong_zip(tmp):
    goc = dung_mau(tmp)
    td_ok("init", goc, "--bo-thu-muc", "New folder")
    td_ok("kiemke", goc)
    rows = doc_index(goc)
    assert duong_dan(rows) == PHAI_GIU, duong_dan(rows)
    assert not any(r.get("Trong zip") for r in rows), "file trong zip của thư mục đã loại vẫn vào FILE_INDEX"
    assert set(doc_json(goc, "_chuky.json")) == {r["ID"] for r in rows}, "_chuky có file đã loại"


@kiem(0, "mau")
def gd0_khong_phan_biet_hoa_thuong_va_gach_cheo(tmp):
    goc = dung_mau(tmp)
    td_ok("init", goc, "--bo-thu-muc", "new FOLDER\\;HSMT\\New folder")
    td_ok("kiemke", goc)
    assert duong_dan(doc_index(goc)) == PHAI_GIU - {"HSMT/New folder/giu.pdf"}


@kiem(0, "mau")
def gd0_gia_tri_nguy_hiem_bi_tu_choi(tmp):
    """'.' hay '' mà lọt qua sẽ loại cả bộ hồ sơ; '..' thoát khỏi thư mục input."""
    goc = dung_mau(tmp)
    td_ok("kiemke", goc)
    truoc = doc_index(goc)
    duong_cauhinh = os.path.join(goc, "10_TENDER", "_data", "_cauhinh.json")
    goc_cfg = doc_json(goc, "_cauhinh.json")
    for xau in ("", ".", "..", "a/../b", "/", "C:/abc"):
        cfg = dict(goc_cfg, bo_thu_muc=[xau])
        with open(duong_cauhinh, "w", encoding="utf-8") as fh:
            json.dump(cfg, fh, ensure_ascii=False)
        rc, out = td("kiemke", goc)
        assert rc != 0 and "bo_thu_muc" in out, f"kiemke nhận {xau!r}: rc={rc}\n{out}"
        assert doc_index(goc) == truoc, f"{xau!r}: kiemke vẫn ghi FILE_INDEX"
    with open(duong_cauhinh, "w", encoding="utf-8") as fh:
        json.dump(goc_cfg, fh, ensure_ascii=False)
    rc, out = td("init", goc, "--bo-thu-muc", "..")
    assert rc != 0 and "bo_thu_muc" in out, f"init nhận '..': rc={rc}\n{out}"
    assert doc_json(goc, "_cauhinh.json") == goc_cfg, "init lỗi nhưng vẫn ghi cấu hình"


@kiem(0, "mau")
def gd0_go_sai_ten_phai_duoc_bao(tmp):
    """Gõ sai mà im lặng thì file dự án khác lọt vào FILE_INDEX mà không ai biết."""
    goc = dung_mau(tmp)
    td_ok("init", goc, "--bo-thu-muc", "New foldr")
    out = td_ok("kiemke", goc)
    assert "XEM" in out and "New foldr" in out, out


@kiem(0, "mau")
def gd0_init_lai_khong_lam_mat_cau_hinh(tmp):
    """SKILL.md mục 4: có TCQ mới thì chạy lại init --tcq; bo_thu_muc phải còn."""
    goc = dung_mau(tmp)
    td_ok("init", goc, "--bo-thu-muc", "New folder")
    td_ok("init", goc, "--tcq", "tcq.xlsx")
    assert doc_json(goc, "_cauhinh.json")["bo_thu_muc"] == ["New folder"]


@kiem(0, "mau")
def gd0_loai_sau_khi_da_quet_giu_nguyen_id(tmp):
    """Thêm bo_thu_muc khi thư mục đã có trong FILE_INDEX: ID file còn lại không đổi, file đã loại báo mất."""
    goc = dung_mau(tmp)
    td_ok("kiemke", goc)
    cu = {(r["Đường dẫn"], r.get("Trong zip", "")): r["ID"] for r in doc_index(goc)}
    td_ok("init", goc, "--bo-thu-muc", "New folder")
    td_ok("kiemke", goc)
    moi = {(r["Đường dẫn"], r.get("Trong zip", "")): r["ID"] for r in doc_index(goc)}
    assert all(cu[k] == v for k, v in moi.items()), "ID file còn lại bị đổi"
    td_doi = doc_json(goc, "_thaydoi.json")
    assert not td_doi["moi"], td_doi
    assert set(td_doi["mat"]) == {v for k, v in cu.items() if k[0] in BI_LOAI}, td_doi


def chu_ky_thu_muc(d):
    out = {}
    for ten in sorted(os.listdir(d)):
        p = os.path.join(d, ten)
        if os.path.isfile(p):
            with open(p, "rb") as fh:
                out[ten] = hashlib.md5(fh.read()).hexdigest()
    return out


def ban_sao_sofitel(tmp, bo_thu_muc=None):
    """Bản sao: chỉ chép dữ liệu kiemke vào thư mục tạm; hồ sơ giữ nguyên chỗ cũ, chỉ đọc."""
    data_that = os.path.join(GOC_SOFITEL, "10_TENDER", "_data")
    goc = os.path.join(tmp, "SOFITEL_copy")
    data = os.path.join(goc, "10_TENDER", "_data")
    os.makedirs(data)
    for ten in ("FILE_INDEX.kiemke-tool.json", "_chuky.json"):
        shutil.copy2(os.path.join(data_that, ten), data)
    with open(os.path.join(data_that, "_cauhinh.json"), encoding="utf-8") as fh:
        cfg = json.load(fh)
    cfg["input"] = os.path.abspath(os.path.join(GOC_SOFITEL, cfg["input"]))  # join với đường dẫn tuyệt đối trả về chính nó
    if bo_thu_muc is not None:
        cfg["bo_thu_muc"] = bo_thu_muc
    with open(os.path.join(data, "_cauhinh.json"), "w", encoding="utf-8") as fh:
        json.dump(cfg, fh, ensure_ascii=False)
    return goc, cfg


@kiem(0, "sofitel")
def gd0_sofitel_kiemke_khong_them_file_new_folder(tmp):
    data_that = os.path.join(GOC_SOFITEL, "10_TENDER", "_data")
    truoc = chu_ky_thu_muc(data_that)

    goc, cfg = ban_sao_sofitel(tmp)
    assert "New folder" in cfg.get("bo_thu_muc", []), "_cauhinh.json của SOFITEL chưa có bo_thu_muc"
    thu_muc = os.path.join(cfg["input"], "New folder")
    so_file = sum(len(f) for _, _, f in os.walk(thu_muc))
    assert so_file > 0, "New folder rỗng: phép kiểm này không chứng minh được gì"

    cu = {(r["Đường dẫn"], r.get("Trong zip", "")): r["ID"] for r in doc_index(goc)}
    td_ok("kiemke", goc)
    rows = doc_index(goc)
    lot = sorted(r["Đường dẫn"] for r in rows if r["Đường dẫn"].lower().startswith("new folder"))
    assert not lot, f"{len(lot)} file từ New folder vào FILE_INDEX: {lot[:5]}"
    moi = {(r["Đường dẫn"], r.get("Trong zip", "")): r["ID"] for r in rows}
    doi_id = {k: (cu[k], v) for k, v in moi.items() if k in cu and cu[k] != v}
    assert not doi_id, f"ID đổi: {list(doi_id.items())[:5]}"
    mat = [k for k in cu if k not in moi]
    assert not mat, f"file trong FILE_INDEX cũ bị mất: {mat[:5]}"

    # Đối chứng: cùng hồ sơ, không có bo_thu_muc thì New folder phải lọt vào.
    tmp2 = os.path.join(tmp, "doi_chung")
    goc2, _ = ban_sao_sofitel(tmp2, bo_thu_muc=[])
    td_ok("kiemke", goc2)
    lot2 = [r for r in doc_index(goc2) if r["Đường dẫn"].lower().startswith("new folder")]
    assert len(lot2) >= so_file, f"đối chứng chỉ có {len(lot2)} dòng, trên đĩa {so_file} file"

    assert chu_ky_thu_muc(data_that) == truoc, "_data thật đã bị ghi"
    print(f"      SOFITEL: {so_file} file trong New folder, 0 vào FILE_INDEX (không cấu hình: {len(lot2)}); "
          f"FILE_INDEX {len(cu)} → {len(moi)} dòng, ID cũ giữ nguyên")


# ---------------------------------------------------------------- GĐ1
sys.path.insert(0, os.path.join(ROOT, "SKILL", "_core"))


def ghi_cache(goc, rel, pages):
    """Ghi cache chữ giả của 1 file đã có trong FILE_INDEX (thay cho lệnh trang, khỏi cần PDF thật)."""
    row = next(r for r in doc_index(goc) if r["Đường dẫn"] == rel and not r.get("Trong zip"))
    fid = row["ID"]
    if not row.get("Vai trò"):  # cổng L6: trang chỉ đọc PDF có vai trò → file giả phải có vai trò như bước 1 đã gán
        f_vt = os.path.join(goc, "10_TENDER", "_data", "FILE_INDEX.kiemke-99.json")
        cu = json.load(open(f_vt, encoding="utf-8"))["rows"] if os.path.exists(f_vt) else []
        with open(f_vt, "w", encoding="utf-8") as fh:
            json.dump({"rows": cu + [{"ID": fid, "Vai trò": "Chính"}]}, fh, ensure_ascii=False)
    d = os.path.join(goc, "10_TENDER", "_data", "_text")
    os.makedirs(d, exist_ok=True)
    with open(os.path.join(d, fid + ".json"), "w", encoding="utf-8") as fh:
        json.dump({"ck": {}, "pages": [{"text": t, "so": "", "ten": "", "lop": "CÓ"} for t in pages]}, fh, ensure_ascii=False)
    return fid


def trang_tim(out):
    """Kết quả lệnh tim -> {'F0001 p3', ...}."""
    return {ln.split("\t")[0] for ln in out.splitlines() if "\t" in ln}


@kiem(1, "mau")
def gd1_chuan_hoa_ma(tmp):
    from scan_core import ma_chuan
    dung = {"51 - 500B": "51-500B", "51-500B": "51-500B", "51–500b": "51-500B", "51 500B": "51-500B",
            "ST 01": "ST-01", "ST-01": "ST-01", "st01": "ST-01", "ST-1": "ST-01", "CR-01A": "CR-01A", "zh 49b": "ZH-49B",
            "AREA53": "AREA 53", "AREA 53": "AREA 53", "Area_53": "AREA 53", "area-1": "AREA 01"}
    for vao, ra in dung.items():
        assert ma_chuan(vao) == ra, f"{vao!r} -> {ma_chuan(vao)!r}, cần {ra!r}"
    for vao in ("", None, "500-200", "ID-GA-L18-001", "51-500BX", "hello", "1-200", "SOFA 12", "51500"):
        assert ma_chuan(vao) is None, f"{vao!r} -> {ma_chuan(vao)!r}, cần None"


@kiem(1, "mau")
def gd1_regex_ma_khong_bat_nham(tmp):
    from scan_core import regex_ma
    bang = {
        "51-500B": (["51-500B", "51 - 500B", "51- 500B", "51 -500B", "53\n51 -\n500B", "x 51–500B y", "(51-500B)"],
                    ["51-500", "51-500C", "151-500B", "51-5001B", "51-500BX", "51 500B", "A-51-500B", "51-500B-2"]),
        "51-500": (["51-500", "51 - 500", "51-500 Bed"], ["51-500B", "51-5000", "44 51 500"]),
        "ST-01": (["ST-01", "ST 01", "ST01", "ST–01"], ["ST-011", "ST-01A", "ST-1", "st 01", "ST\n01", "XST-01", "ST-01-2"]),
        "AREA 53": (["AREA 53", "AREA53", "Area 53", "AREA_53", "AREA\n53"], ["AREA 530", "AREA 5", "SUBAREA 53"]),
    }
    for ma, (co, khong) in bang.items():
        rx = regex_ma(ma)
        for t in co:
            assert rx.search(t), f"{ma}: phải khớp {t!r}"
        for t in khong:
            assert not rx.search(t), f"{ma}: không được khớp {t!r}"


def dung_mau_tim(tmp):
    goc = dung_mau(tmp)
    inp = os.path.join(goc, "hoso")
    tao_file(inp, "HSMT/AREA53_spec.pdf")
    td_ok("kiemke", goc)
    a = ghi_cache(goc, "HSMT/AREA53_spec.pdf", ["51 - 500B", "51-500B", "51-500", "151-500B", "51 500B", "khong co"])
    b = ghi_cache(goc, "HSMT/spec.pdf", ["ITEM\n51 -\n500B", "AREA53 ST 01"])
    return goc, a, b


@kiem(1, "mau")
def gd1_tim_ma_du_trang_khong_thua(tmp):
    goc, a, b = dung_mau_tim(tmp)
    out = td_ok("tim", goc, "--ma", "51 - 500B")
    assert trang_tim(out) == {f"{a} p1", f"{a} p2", f"{b} p1"}, out


@kiem(1, "mau")
def gd1_tim_ma_cu_phap_loi_va_nhac(tmp):
    goc, a, b = dung_mau_tim(tmp)
    rc, out = td("tim", goc, "--ma", "khong phai ma")
    assert rc != 0 and "--ma" in out, f"mã sai không báo lỗi: rc={rc}\n{out}"
    # Regex cũ vẫn chạy như trước, nhưng truyền mã trơn thì nhắc vì dễ sót trang.
    out = td_ok("tim", goc, "51-500B")
    assert trang_tim(out) == {f"{a} p2", f"{a} p4"}, out  # regex trơn khớp cả chuỗi con 151-500B ở p4, đúng hành vi cũ
    assert "XEM" in out and "--ma" in out, out
    out = td_ok("tim", goc, r"51\s*-\s*500B")
    assert "XEM" not in out, out


@kiem(1, "mau")
def gd1_tim_file_coi_area53_la_area_53(tmp):
    goc, a, b = dung_mau_tim(tmp)
    for loc in ("AREA 53", "AREA53", "area_53"):
        out = td_ok("tim", goc, "--ma", "51-500B", "--file", loc)
        assert trang_tim(out) == {f"{a} p1", f"{a} p2"}, f"--file {loc}: {out}"


@kiem(1, "mau")
def gd1_nhan_file_pvcv_la_scope(tmp):
    goc = dung_mau(tmp)
    inp = os.path.join(goc, "hoso")
    la_scope = ["DA_PVCV BOHO.xlsx", "pvcv chung.pdf", "HSMT/261007-PVCV.xls", "PVCV as-built.pdf", "TCQ PVCV.xlsx", "PVCV.docx"]
    khong = {"SPVCV2.xlsx": None, "THU_MUC_PVCV/ban_ve.pdf": None, "mail PVCV.msg": "Mail", "PVCV anh.png": "không Scope"}
    for rel in la_scope + list(khong):
        tao_file(inp, rel)
    with zipfile.ZipFile(os.path.join(inp, "bo.zip"), "w") as z:
        z.writestr("con/PVCV trong zip.xlsx", b"y")
        z.writestr("con/khac.xlsx", b"y")
    tao_file(inp, "bo_qua/x_PVCV.xlsx")
    td_ok("init", goc, "--bo-thu-muc", "bo_qua;New folder")
    td_ok("kiemke", goc)
    rows = doc_index(goc)
    vt = {r["Đường dẫn"]: r.get("Vai trò") for r in rows if not r.get("Trong zip")}
    for rel in la_scope:
        assert vt.get(rel) == "Scope", f"{rel}: {vt.get(rel)!r}"
    for rel, cho in khong.items():
        if cho == "không Scope":  # ảnh: luật ảnh chung (duyệt 02/12) gán Tham khảo; điều cần giữ là PVCV trong tên ảnh không thành Scope
            assert vt.get(rel) != "Scope", f"{rel}: {vt.get(rel)!r}"
            continue
        assert vt.get(rel) == cho, f"{rel}: {vt.get(rel)!r}, cần {cho!r}"
    zvt = {r["Trong zip"]: r.get("Vai trò") for r in rows if r.get("Trong zip")}
    assert zvt == {"con/PVCV trong zip.xlsx": "Scope", "con/khac.xlsx": None}, zvt
    assert "bo_qua/x_PVCV.xlsx" not in vt, "file PVCV trong thư mục đã loại vẫn được nhận"

    # check chấp nhận Scope; đối chứng: giá trị lạ phải bị bắt, không thì phép kiểm trên vô nghĩa.
    _, out = td("check", goc, "--den", "kiemke")
    assert "Scope" not in out, out
    fid = next(r["ID"] for r in rows if r["Đường dẫn"] == "SPVCV2.xlsx")
    with open(os.path.join(goc, "10_TENDER", "_data", "FILE_INDEX.kiemke.json"), "w", encoding="utf-8") as fh:
        json.dump({"rows": [{"ID": fid, "Vai trò": "XYZ"}]}, fh, ensure_ascii=False)
    _, out = td("check", goc, "--den", "kiemke")
    assert "XYZ" in out, f"check không bắt giá trị lạ:\n{out}"


@kiem(1, "mau")
def gd1_pdf_scope_duoc_doc_chu(tmp):
    """PVCV dạng PDF phải vào cache chữ và tim được, bước doichieu sau này mới đọc được."""
    goc = dung_mau(tmp)
    tao_file(os.path.join(goc, "hoso"), "PVCV goi.pdf")
    td_ok("kiemke", goc)
    fid = ghi_cache(goc, "PVCV goi.pdf", ["ST-01 thuoc nha thau"])
    assert trang_tim(td_ok("tim", goc, "--ma", "ST-01")) == {f"{fid} p1"}


def ban_sao_du_lieu(tmp):
    """Bản sao _data (cả cache chữ, bỏ _zip) để chạy lệnh đọc trên dữ liệu thật mà không chạm 10_TENDER."""
    data_that = os.path.join(GOC_SOFITEL, "10_TENDER", "_data")
    goc = os.path.join(tmp, "SOFITEL_copy")
    data = os.path.join(goc, "10_TENDER", "_data")
    # bỏ _dmvt*: có _dmvt.json thì build dựng cả DMVT bằng Excel; phép kiểm cần DMVT tự chép file cấu hình
    shutil.copytree(data_that, data, ignore=shutil.ignore_patterns("_zip", "_dmvt*"))
    cau_hinh = os.path.join(data, "_cauhinh.json")
    with open(cau_hinh, encoding="utf-8") as fh:
        cfg = json.load(fh)
    cfg["input"] = os.path.abspath(os.path.join(GOC_SOFITEL, cfg["input"]))
    with open(cau_hinh, "w", encoding="utf-8") as fh:
        json.dump(cfg, fh, ensure_ascii=False)
    return goc


@kiem(1, "sofitel")
def gd1_sofitel_tim_ma_du_7_trang(tmp):
    goc = ban_sao_du_lieu(tmp)
    out = td_ok("tim", goc, "--ma", "51-500B")
    can = {"F0046 p6", "F0046 p9", "F0046 p60", "F0046 p66", "F0046 p67", "F0046 p74", "F1167 p3"}
    co = trang_tim(out)
    assert can <= co, f"thiếu {sorted(can - co)}\n{out}"
    print(f"      SOFITEL: tim --ma \"51-500B\" ra {len(co)} trang (cần đủ {len(can)})")


@kiem(1, "sofitel")
def gd1_sofitel_khong_mat_trang_so_voi_tim_chu_y_nguyen(tmp):
    """Mỗi mã xuất hiện trong cache: regex_ma phải ra ít nhất các trang có đúng chữ đó."""
    import glob
    import re
    from scan_core import ma_chuan, regex_ma
    goc = ban_sao_du_lieu(tmp)
    trang = []
    for f in glob.glob(os.path.join(goc, "10_TENDER", "_data", "_text", "*.json")):
        with open(f, encoding="utf-8") as fh:
            trang.extend(x["text"] for x in json.load(fh)["pages"])
    tho = re.compile(r"(?<![\w-])(\d{2}-\d{3}[A-Z]?|[A-Z]{2,3}-\d{2}[A-Z]?)(?![\w-])")
    ma_co = {m for t in trang for m in tho.findall(t)}
    assert len(ma_co) > 100, f"chỉ thấy {len(ma_co)} mã, phép kiểm không đủ mẫu"
    thieu, n_tho, n_ma = [], 0, 0
    for ma in sorted(ma_co):
        chuan = ma_chuan(ma)
        assert chuan == ma, f"{ma} -> {chuan}"
        # GĐ4 (plan mục 4): mã con 52-500.1 không còn tính vào mã cha 52-500, nên chữ y nguyên cũng không đếm trang chỉ có mã con
        rx, rx_tho = regex_ma(ma), re.compile(rf"(?<![\w-]){re.escape(ma)}(?!\.\d)(?![\w-])")
        a = {i for i, t in enumerate(trang) if rx_tho.search(t)}
        b = {i for i, t in enumerate(trang) if rx.search(t)}
        n_tho, n_ma = n_tho + len(a), n_ma + len(b)
        if a - b:
            thieu.append(ma)
    assert not thieu, f"--ma sót trang của {thieu[:10]}"
    print(f"      SOFITEL: {len(ma_co)} mã; {n_tho} lượt trang theo chữ y nguyên → {n_ma} lượt trang theo --ma")


@kiem(1, "sofitel")
def gd1_sofitel_chua_co_pvcv_that(tmp):
    """SOFITEL chưa có PVCV thật (plan GĐ1); file Sarene trong New folder không được thành Scope của dự án này."""
    goc, _ = ban_sao_sofitel(tmp)
    td_ok("kiemke", goc)
    scope = [r["Đường dẫn"] for r in doc_index(goc) if r.get("Vai trò") == "Scope"]
    assert not scope, scope


# ---------------------------------------------------------------- GĐ2
BANG_MAU = [{"cap3": t, "ma": m} for t, m in (("Tên user", "US.ER"), ("Tên luật", "LU.AT"), ("Tên mô tả local", "MT.LO"),
                                              ("Tên mô tả chung", "MT.CH"), ("Tên đầu mục local", "DM.LO"),
                                              ("Tên đầu mục chung", "DM.CH"), ("Tên LLM", "LL.M"), ("Mã có cách", "LS. HA"))]
LUAT_MAU = {"rows": [{"ten": "bàn", "ma": "LU.AT", "dk": [{"cot": ["Mô tả BOQ"], "rx": "^Luat ap dung"}]}]}
DONG_MAU = {"Khóa": "S!1", "Sheet": "S", "Dòng": 1, "Item": "1", "Nhóm": "NHOM", "Mục phụ": "Dau muc",
            "Mô tả BOQ": "ST-04 Cai ban 12 cai", "ĐV": "Nr", "Mã VL": "ST-04"}
MT_KHOA = {"nhom": "nhom", "mo_ta": "st-# cai ban # cai"}
DM_KHOA = {"nhom": "nhom", "dau_muc": "dau muc", "tien_to": "ST"}


def ghi(path, obj):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(obj, fh, ensure_ascii=False)


def dung_code(tmp, dong=(DONG_MAU,), luat=LUAT_MAU):
    """Dự án giả + thư mục Code ID giả. TD_CODE_ID_DIR để không chạm _MASTER thật; main() xóa biến này sau mỗi phép kiểm."""
    goc = dung_mau(tmp)
    cd = os.path.join(tmp, "code_id")
    os.environ["TD_CODE_ID_DIR"] = cd
    ghi(os.path.join(cd, "bang_ma.json"), {"rows": BANG_MAU})
    ghi(os.path.join(cd, "luat.json"), luat)
    ghi(os.path.join(goc, "10_TENDER", "_data", "SCOPE.boq-tool.json"), {"rows": list(dong)})
    return goc, cd


def ket_qua(goc):
    rows = doc_json(goc, "SCOPE.phanloai-tool.json")["rows"]
    return {r["Khóa"]: r for r in rows}


@kiem(2, "mau")
def gd2_thu_tu_lop_tung_lop_mot(tmp):
    """Thêm dần từ lớp thấp lên lớp cao: mỗi lần thêm, lớp mới phải thắng. Sai thứ tự là ra mã sai trông như đúng."""
    goc, cd = dung_code(tmp)
    data = os.path.join(goc, "10_TENDER", "_data")
    local, chung = {"mo_ta": [], "dau_muc": []}, {"mo_ta": [], "dau_muc": []}

    def chay(ma_can, nguon_can):
        ghi(os.path.join(cd, "nho_local.json"), local)
        ghi(os.path.join(cd, "nho.json"), chung)
        td_ok("phanloai", goc)
        r = ket_qua(goc)["S!1"]
        ten = next((b["cap3"] for b in BANG_MAU if b["ma"] == ma_can), None)
        assert r.get("Mã cấp 3") == ten and r.get("Nguồn phân loại") == nguon_can, f"cần {ten}/{nguon_can}, ra {r}"

    chay(None, None)
    assert ket_qua(goc)["S!1"]["Cờ phân loại"] == "Chờ LLM"
    ghi(os.path.join(data, "_phanloai_llm.json"), {"rows": [{"Khóa": "S!1", "Mã cấp 3": "Tên LLM"}]})
    chay("LL.M", "LLM")
    chung["dau_muc"].append(dict(DM_KHOA, ma="DM.CH", du_an="T"))
    chay("DM.CH", "Nhớ-đầu-mục")
    local["dau_muc"].append(dict(DM_KHOA, ma="DM.LO", du_an="T"))
    chay("DM.LO", "Nhớ-đầu-mục")
    chung["mo_ta"].append(dict(MT_KHOA, ma="MT.CH", du_an="T"))
    chay("MT.CH", "Nhớ-mô-tả")
    local["mo_ta"].append(dict(MT_KHOA, ma="MT.LO", du_an="T"))
    chay("MT.LO", "Nhớ-mô-tả")
    ghi(os.path.join(cd, "luat.json"), {"rows": [{"ten": "x", "ma": "LU.AT", "dk": [{"cot": ["Mô tả BOQ"], "rx": "Cai ban"}]}]})
    chay("LU.AT", "Luật")
    ghi(os.path.join(data, "SCOPE.user.json"), {"rows": [{"Khóa": "S!1", "Mã cấp 3": "Tên user"}]})
    chay("US.ER", "User")


@kiem(2, "mau")
def gd2_user_vao_nho_local_con_llm_va_doan_thi_khong(tmp):
    """Quyết định 5: chỉ ô user sửa mới vào bộ nhớ; không ghi vào nho.json chung."""
    d2 = dict(DONG_MAU, **{"Khóa": "S!2", "Dòng": 2, "Mô tả BOQ": "ST-04 Cai ghe"})
    d3 = dict(DONG_MAU, **{"Khóa": "S!3", "Dòng": 3, "Mô tả BOQ": "ST-04 Cai tu", "Mục phụ": "Muc khac"})
    goc, cd = dung_code(tmp, (DONG_MAU, d2, d3))
    data = os.path.join(goc, "10_TENDER", "_data")
    ghi(os.path.join(data, "SCOPE.user.json"), {"rows": [{"Khóa": "S!1", "Mã cấp 3": "Tên user"}, {"Khóa": "S!3", "Mã cấp 3": "KHÔNG RÕ"}]})
    ghi(os.path.join(data, "_phanloai_llm.json"), {"rows": [{"Khóa": "S!2", "Mã cấp 3": "Tên LLM"}]})
    td_ok("phanloai", goc)
    with open(os.path.join(cd, "nho_local.json"), encoding="utf-8") as fh:
        local = json.load(fh)
    assert [x["ma"] for x in local["mo_ta"]] == ["US.ER"] and not local["dau_muc"], local
    assert local["mo_ta"][0]["mo_ta"] == MT_KHOA["mo_ta"] and not any(c.isdigit() for c in local["mo_ta"][0]["mo_ta"]), local
    assert not os.path.exists(os.path.join(cd, "nho.json")), "phanloai không được tự tạo nho.json"
    # Chạy lại không nhân đôi dòng nhớ; đổi ý thì cập nhật, không thêm.
    td_ok("phanloai", goc)
    ghi(os.path.join(data, "SCOPE.user.json"), {"rows": [{"Khóa": "S!1", "Mã cấp 3": "Tên luật"}]})
    td_ok("phanloai", goc)
    with open(os.path.join(cd, "nho_local.json"), encoding="utf-8") as fh:
        assert [x["ma"] for x in json.load(fh)["mo_ta"]] == ["LU.AT"]


@kiem(2, "mau")
def gd2_highlight_dung_cac_lop(tmp):
    """Plan mục 3. Sót highlight thì tender duyệt theo ngoại lệ sẽ bỏ qua dòng máy không chắc."""
    goc, cd = dung_code(tmp)
    data = os.path.join(goc, "10_TENDER", "_data")
    nho = os.path.join(cd, "nho.json")
    luat = os.path.join(cd, "luat.json")
    rong = {"rows": []}

    def co():
        td_ok("phanloai", goc)
        return ket_qua(goc)["S!1"].get("Cờ phân loại", "")

    ghi(luat, rong)
    ghi(nho, {"mo_ta": [dict(MT_KHOA, ma="MT.CH", du_an="T")]})
    assert co() == "", "nhớ mô tả cùng dự án không highlight"
    ghi(nho, {"mo_ta": [dict(MT_KHOA, ma="MT.CH", du_an="DA_KHAC")]})
    assert co() == "Dự án khác"
    ghi(nho, {"dau_muc": [dict(DM_KHOA, ma="DM.CH", du_an="T")]})
    assert co() == "Nhớ-đầu-mục", "nhớ đầu mục luôn highlight, kể cả cùng dự án"
    ghi(nho, {})
    assert co() == "Chờ LLM"
    ghi(os.path.join(data, "_phanloai_llm.json"), {"rows": [{"Khóa": "S!1", "Mã cấp 3": "Tên LLM"}]})
    assert co() == "LLM"
    ghi(os.path.join(data, "_phanloai_llm.json"), {"rows": [{"Khóa": "S!1", "Mã cấp 3": "KHÔNG RÕ"}]})
    assert co() == "KHÔNG RÕ"
    assert ket_qua(goc)["S!1"]["Mã cấp 3"] == "KHÔNG RÕ"
    ghi(luat, {"rows": [{"ten": "x", "ma": "LU.AT", "dk": [{"cot": ["Mô tả BOQ"], "rx": "Cai ban"}]}]})
    assert co() == "Luật chưa duyệt", "dự án mới: luật phải highlight"
    td_ok("phanloai", goc, "--duyet-luat")
    assert ket_qua(goc)["S!1"].get("Cờ phân loại", "") == ""
    assert doc_json(goc, "_cauhinh.json")["luat_da_duyet"] is True
    ghi(os.path.join(data, "SCOPE.user.json"), {"rows": [{"Khóa": "S!1", "Mã cấp 3": "Tên user"}]})
    assert co() == "", "user đã chọn thì không highlight"


@kiem(2, "mau")
def gd2_pham_vi_dong(tmp):
    """Quyết định 4: mọi dòng có đơn vị, kể cả loại trừ; GR&Prelims và Provisional sum để trống."""
    dong = [dict(DONG_MAU, **{"Khóa": f"{sh}!1", "Sheet": sh}) for sh in ("2. Finishing", "3. Furniture", "1. GR&Prelims", "4. Provisional sum")]
    khong_dv = {k: v for k, v in DONG_MAU.items() if k != "ĐV"}
    dong.append(dict(khong_dv, **{"Khóa": "2. Finishing!2", "Sheet": "2. Finishing", "Dòng": 2}))
    goc, _ = dung_code(tmp, dong)
    ghi(os.path.join(goc, "10_TENDER", "_data", "SCOPE.doichieu-1.json"), {"rows": [{"Khóa": "3. Furniture!1", "Trạng thái": "Loại trừ"}]})
    td_ok("phanloai", goc)
    assert set(ket_qua(goc)) == {"2. Finishing!1", "3. Furniture!1"}, set(ket_qua(goc))


@kiem(2, "mau")
def gd2_llm_chi_trong_danh_sach_dong(tmp):
    goc, _ = dung_code(tmp)
    data = os.path.join(goc, "10_TENDER", "_data")
    td_ok("phanloai", goc)
    truoc = doc_json(goc, "SCOPE.phanloai-tool.json")
    for xau in ({"Khóa": "S!1", "Mã cấp 3": "Tên lạ"}, {"Khóa": "S!99", "Mã cấp 3": "Tên LLM"}):
        ghi(os.path.join(data, "_phanloai_llm.json"), {"rows": [xau]})
        rc, out = td("phanloai", goc)
        assert rc != 0 and "_phanloai_llm.json" in out, f"{xau}: rc={rc}\n{out}"
        assert doc_json(goc, "SCOPE.phanloai-tool.json") == truoc, "LLM sai nhưng vẫn ghi kết quả"
    # check báo dòng chờ LLM; user chọn giá trị ngoài danh sách thì là LỖI.
    os.remove(os.path.join(data, "_phanloai_llm.json"))
    _, out = td("check", goc, "--den", "boq")
    assert "chưa có Mã cấp 3" in out and "phanloai-tool" not in out, out
    ghi(os.path.join(data, "SCOPE.user.json"), {"rows": [{"Khóa": "S!1", "Mã cấp 3": "Tên lạ"}]})
    _, out = td("check", goc, "--den", "boq")
    assert "Tên lạ" in out and "LỖI" in out, out


@kiem(2, "mau")
def gd2_dong_kich_thuoc_khong_dung_chung_cau_tra_loi(tmp):
    """'overall size #' ở 2 đầu mục là 2 món: không qua nhớ mô tả, câu LLM không lan sang đầu mục khác."""
    kt = {"Mô tả BOQ": "overall size 1460x180x2500mmH", "Mã VL": ""}
    a = dict(DONG_MAU, **kt, **{"Khóa": "S!1", "Mục phụ": "Tu ao"})
    b = dict(DONG_MAU, **kt, **{"Khóa": "S!2", "Dòng": 2, "Mục phụ": "Tu ao"})
    c = dict(DONG_MAU, **kt, **{"Khóa": "S!3", "Dòng": 3, "Mục phụ": "Vach"})
    goc, cd = dung_code(tmp, (a, b, c))
    ghi(os.path.join(cd, "nho.json"), {"mo_ta": [{"nhom": "nhom", "mo_ta": "overall size #x#x#mmh", "ma": "MT.CH", "du_an": "T"}]})
    ghi(os.path.join(goc, "10_TENDER", "_data", "_phanloai_llm.json"), {"rows": [{"Khóa": "S!1", "Mã cấp 3": "Tên LLM"}]})
    td_ok("phanloai", goc)
    kq = ket_qua(goc)
    assert kq["S!1"]["Mã cấp 3"] == kq["S!2"]["Mã cấp 3"] == "Tên LLM", kq
    assert "Mã cấp 3" not in kq["S!3"], kq


@kiem(2, "mau")
def gd2_ma_co_dau_cach_va_ma_khong_co_trong_bang(tmp):
    goc, cd = dung_code(tmp)
    ghi(os.path.join(cd, "nho.json"), {"mo_ta": [dict(MT_KHOA, ma="LS.HA", du_an="T")]})
    td_ok("phanloai", goc)
    assert ket_qua(goc)["S!1"]["Mã cấp 3"] == "Mã có cách", "'LS.HA' phải khớp 'LS. HA' của bảng mã"
    ghi(os.path.join(cd, "nho.json"), {"mo_ta": [dict(MT_KHOA, ma="XX.YY", du_an="T")]})
    out = td_ok("phanloai", goc)
    assert "XX.YY" in out and ket_qua(goc)["S!1"]["Cờ phân loại"] == "Chờ LLM", out


@kiem(2, "mau")
def gd2_ham_thuan(tmp):
    import code_id as ci
    for t in ("overall size 1460x180x2500mmH", "size 1500x2700mmH", "overall size (1485+830)x2500mmH", "100mm thick",
              "overall 1200x580x900mmH", "overall size D450x550mmH", "overall size 500x500; refer drawing no ID-GA-001"):
        assert ci.chi_kich_thuoc(t), f"phải là dòng kích thước: {t}"
    for t in ("", None, "to bathroom floor", "ST-04 Marble in honed finish", "Bench, overall size 900x450mmH",
              "51-500 L-shaped sofa, 1440x1800x820mmH", "overall size", "WD-01 to corridor"):
        assert not ci.chi_kich_thuoc(t), f"không phải dòng kích thước: {t}"
    bang = {"ST-04 Marble": "ST", "GL-03; MT-02": "GL"}
    for vl, tt in bang.items():
        assert ci.tien_to_ma({"Mã VL": vl}) == tt
    assert ci.tien_to_ma({"Mô tả BOQ": "51-400 Table"}) == "F4"
    assert ci.tien_to_ma({"Mô tả BOQ": "Plain"}) == ""
    # Bộ nhớ không giữ số; nhãn hòa nhau thì bỏ, không đoán.
    dong = [{"Nhóm": "N", "Mô tả BOQ": "ST-04 Marble 20mm", "Mục phụ": "A", "Mã VL": "ST-04", "_ma": m} for m in ("X.A", "X.B")]
    nho = ci.hoc(dong + [{"Nhóm": "N", "Mô tả BOQ": "Khac 12", "_ma": "X.C"}], "T")
    assert [x["ma"] for x in nho["mo_ta"]] == ["X.C"] and not nho["dau_muc"], nho
    assert not any(c.isdigit() for x in nho["mo_ta"] for c in x["mo_ta"]), nho


@kiem(2, "mau")
def gd2_du_lieu_master_hop_le(tmp):
    """Dữ liệu thật trong _MASTER, không phải số liệu dự án: bảng mã đọc được, luật chỉ trỏ tới mã có thật."""
    import code_id as ci
    bang = ci.nap_bang()
    assert bang and len(bang.rows) == 81, "cần 81 mã từ Datawork cột G"
    assert len(bang.ten) == len(bang.rows) == len(bang.ma), "D hoặc G bị trùng"
    assert any(r["ma"] == "LS. HA" for r in bang.rows), "quyết định 3: giữ đúng cột G"
    for x in ci._doc("luat.json")["rows"]:
        assert bang.co(x["ma"]), f"luật {x['ten']} trỏ mã không có: {x['ma']}"
        for d in x["dk"]:
            assert d["cot"] and re.compile(d["rx"]), x
    ban = ci.nap_luat()
    assert ban.xet({"Mô tả BOQ": "x", "Mục phụ": "51 - 200 Floor rug"})[0] == "LO.RUG"
    assert ban.xet({"Mô tả BOQ": "x", "Mục phụ": "52-200 wall to wall carpet"})[0] == "FF.CP"
    assert ban.xet({"Mô tả BOQ": "size 1x2", "Mục phụ": "51-300 Blackout"})[0] == "DE.CU"
    assert ban.xet({"Mô tả BOQ": "51-400 Table"})[0] is None, "plan chưa có luật 4xx"
    # Đúng cách chạy qua junction .claude\skills: lấy đúng _MASTER, không phải .claude\_MASTER.
    qua_junction = os.path.join(ROOT, ".claude", "skills", "10-tender", "tool", "td.py")
    if os.path.exists(qua_junction):
        os.environ.pop("TD_CODE_ID_DIR", None)
        r = subprocess.run([sys.executable, "-I", qua_junction, "cot", "--buoc", "phanloai-tool"], capture_output=True, encoding="utf-8", errors="replace")
        assert r.returncode == 0 and "Renovation" in r.stdout, r.stdout + r.stderr


def chu_ky_master():
    d = os.path.join(ROOT, "_MASTER", "code_id")
    return {t: hashlib.md5(open(os.path.join(d, t), "rb").read()).hexdigest() for t in sorted(os.listdir(d))}


@kiem(2, "sofitel")
def gd2_sofitel_dat_moc_hoc_cheo(tmp):
    """Mốc không nới sau khi thấy kết quả (quyết định 17). do_codeid.py đọc đáp án SSF, không dùng nho.json."""
    r = subprocess.run([sys.executable, "-I", os.path.join(os.path.dirname(os.path.realpath(__file__)), "do_codeid.py")],
                       capture_output=True, encoding="utf-8", errors="replace")
    dong = [x for x in r.stdout.splitlines() if x.startswith(("Mốc GĐ2", "GỘP"))]
    assert r.returncode == 0, "\n".join(dong) or r.stdout + r.stderr
    print("      SOFITEL:", dong[0])
    print("      SOFITEL:", dong[-1])


@kiem(2, "sofitel")
def gd2_sofitel_phanloai_tren_ban_sao(tmp):
    data_that = os.path.join(GOC_SOFITEL, "10_TENDER", "_data")
    truoc, truoc_master = chu_ky_thu_muc(data_that), chu_ky_master()
    goc = ban_sao_du_lieu(tmp)
    # Thư mục Code ID tạm: bảng mã + luật thật, chưa có nho.json (chưa nạp SSF).
    cd = os.path.join(tmp, "code_id")
    os.makedirs(cd)
    for t in ("bang_ma.json", "luat.json"):
        shutil.copy2(os.path.join(ROOT, "_MASTER", "code_id", t), cd)
    os.environ["TD_CODE_ID_DIR"] = cd
    llm = os.path.join(goc, "10_TENDER", "_data", "_phanloai_llm.json")  # phép kiểm này đo lúc chưa có bộ nhớ, chưa có câu LLM
    if os.path.exists(llm):
        os.remove(llm)
    _, truoc_check = td("check", goc)
    out = td_ok("phanloai", goc)
    kq = ket_qua(goc)
    assert len(kq) == 659, f"plan quyết định 4 có 659 dòng, ra {len(kq)}\n{out}"
    assert not [k for k in kq if k.startswith(("1. GR", "4. Prov"))], "GR&Prelims hoặc Provisional sum bị gán"
    assert all(r.get("Nguồn phân loại") == "Luật" or r.get("Cờ phân loại") == "Chờ LLM" for r in kq.values()), "chưa có bộ nhớ thì chỉ có Luật hoặc Chờ LLM"
    n_luat = sum(1 for r in kq.values() if r.get("Nguồn phân loại") == "Luật")
    assert all(r["Cờ phân loại"] == "Luật chưa duyệt" for r in kq.values() if r.get("Nguồn phân loại") == "Luật")
    _, sau_check = td("check", goc)
    loi_truoc = {x for x in truoc_check.splitlines() if x.startswith("LỖI")}
    loi_moi = [x for x in sau_check.splitlines() if x.startswith("LỖI") and x not in loi_truoc]
    assert not loi_moi, f"check thêm LỖI sau phanloai: {loi_moi[:5]}"
    assert chu_ky_thu_muc(data_that) == truoc, "_data thật đã bị ghi"
    assert chu_ky_master() == truoc_master, "_MASTER thật đã bị ghi"
    print(f"      SOFITEL: 659 dòng, {n_luat} theo Luật, {len(kq) - n_luat} chờ nhớ/LLM; check không thêm LỖI")


@kiem(2, "sofitel")
def gd2_sofitel_build_khong_doi_ngay_cap_nhat(tmp):
    """Phân loại không phải thay đổi nội dung: build sau phanloai không được đổi Ngày cập nhật của dòng nào."""
    data_that = os.path.join(GOC_SOFITEL, "10_TENDER", "_data")
    truoc = chu_ky_thu_muc(data_that)
    goc = ban_sao_du_lieu(tmp)
    cd = os.path.join(tmp, "code_id")
    os.makedirs(cd)
    for t in ("bang_ma.json", "luat.json"):
        shutil.copy2(os.path.join(ROOT, "_MASTER", "code_id", t), cd)
    os.environ["TD_CODE_ID_DIR"] = cd
    duong = os.path.join(goc, "10_TENDER", "_data", "_snapshot.json")
    snap = doc_json(goc, "_snapshot.json")
    snap.pop("boq_track", None)  # không kéo sửa tay từ file thật; lệch hàng ở file thật là chuyện riêng của build thật
    snap.pop("file_index", None)
    ghi(duong, snap)
    td_ok("build", goc)
    s1 = doc_json(goc, "_snapshot.json")
    td_ok("phanloai", goc)
    td_ok("build", goc)
    s2 = doc_json(goc, "_snapshot.json")
    moi, cu = s2["reg"]["SCOPE"], s1["reg"]["SCOPE"]
    co_ma = sum(1 for r in moi.values() if r.get("Mã cấp 3"))
    assert co_ma > 100, f"sheet SCOPE chỉ có {co_ma} dòng có Mã cấp 3: phép kiểm không chứng minh được gì"
    doi = [k for k in moi if moi[k].get("Ngày cập nhật") != cu[k].get("Ngày cập nhật")]
    assert not doi, f"{len(doi)} dòng đổi ngày: {doi[:5]}"
    for sh, info in s2["ct"].items():
        assert {"Mã cấp 3", "Bên thực hiện"} <= set(info["cols"]), f"{sh}: GĐ3 phải có 2 cột nhập ở sheet BOQ"
        assert not {"Nguồn phân loại", "Cờ phân loại", "Code ID"} & set(info["cols"]), f"{sh}: cột máy tính không được kéo ngược"
    assert chu_ky_thu_muc(data_that) == truoc, "_data thật đã bị ghi"
    print(f"      SOFITEL: {len(moi)} dòng SCOPE, {co_ma} có Mã cấp 3, 0 dòng đổi Ngày cập nhật")


# ---------------------------------------------------------------- GĐ3
CHUYEN = os.path.join(os.path.dirname(os.path.realpath(__file__)), "chuyen_ben.py")
COT_NOI_BO = ("Vùng", "Nhóm", "Mã phòng", "Mã cấp 3", "Code ID", "Bên thực hiện", "Mã cấu tạo", "Bản vẽ hiệu lực", "Link vật liệu",
              "Trạng thái", "Mã TCQ", "Nội dung cuối (VN)", "Loại thay đổi", "Việc còn mở", "Rev/ngày/đợt", "Ngày cập nhật")
SH = "2. Finishing"


def chuyen(goc, lenh="ghi"):
    r = subprocess.run([sys.executable, "-I", CHUYEN, lenh, goc], capture_output=True, encoding="utf-8", errors="replace")
    return r.returncode, r.stdout + r.stderr


def dung_cu(tmp):
    """Dữ liệu dạng cũ: đủ các ca của plan mục 6, kể cả dòng mẫu _loc bị dòng cụ thể ghi đè."""
    keys = [f"{SH}!{i}" for i in range(1, 9)]
    dong = [dict(DONG_MAU, **{"Khóa": k, "Sheet": SH, "Dòng": i, "Nhóm": "PHA DO" if i <= 2 else "NHOM"}) for i, k in enumerate(keys, 1)]
    goc, cd = dung_code(tmp, dong)
    data = os.path.join(goc, "10_TENDER", "_data")
    ghi(os.path.join(data, "SCOPE.doichieu-1.json"), {"rows": [
        {"_loc": {"Nhóm": "^PHA DO"}, "Nhóm thực hiện": "NTP", "NTP chi tiết": "Phá dỡ", "Trạng thái": "Base"},
        {"Khóa": keys[1], "Nhóm thực hiện": "Owner", "Trạng thái": "Loại trừ"},  # chi tiết thừa hưởng từ _loc: bỏ
        {"Khóa": keys[2], "Nhóm thực hiện": "NTP", "NTP chi tiết": "Đá", "Mã TCQ": "TCQ01-1"},
        {"Khóa": keys[3], "Nhóm thực hiện": "Nhà máy"},  # dòng chỉ có cột cũ: bỏ cả dòng
        {"Khóa": keys[4], "Nhóm thực hiện": "Gói khác", "Việc còn mở": "giữ"},
    ]})
    ghi(os.path.join(data, "SCOPE.doichieu-2.json"), {"rows": [
        {"Khóa": keys[5], "Nhóm thực hiện": "Chung", "Trạng thái": "Base"},
        {"Khóa": keys[6], "Nhóm thực hiện": "NTP", "Trạng thái": "Base"},  # NTP không có chi tiết: không được mất
        {"Khóa": keys[7], "Nhóm thực hiện": "Nhà máy", "NTP chi tiết": "Gương", "Trạng thái": "Base"},  # 2 bên ghi rõ: giữ cả 2
    ]})
    ghi(os.path.join(data, "MAT.mat.json"), {"rows": [{"Mã VL": "ST-04", "Mô tả": "giữ", "Nhóm thực hiện": "Nhà máy", "Trạng thái cuối": "Theo spec"}]})
    can = {keys[0]: "Phá dỡ", keys[1]: "Owner", keys[2]: "Đá", keys[3]: "Nhà máy", keys[4]: "Gói khác", keys[6]: "NTP", keys[7]: "Nhà máy; Gương"}
    return goc, data, keys, can


@kiem(3, "mau")
def gd3_chuyen_tung_gia_tri_khong_mat(tmp):
    """Sai ở đây là mất dữ liệu trong khi check vẫn báo 0 LỖI, nên so từng khóa, không chỉ đếm."""
    goc, data, keys, can = dung_cu(tmp)
    _, out = td("check", goc)
    assert "cột lạ 'Nhóm thực hiện'" in out, f"đối chứng: dữ liệu cũ phải bị check bắt\n{out}"
    with open(os.path.join(data, "SCOPE.doichieu-1.json"), encoding="utf-8") as fh:
        goc_1 = fh.read()
    rc, out = chuyen(goc, "xem")
    assert rc == 0 and not os.path.exists(os.path.join(data, "SCOPE.ben.json")), f"lệnh xem không được ghi\n{out}"
    with open(os.path.join(data, "SCOPE.doichieu-1.json"), encoding="utf-8") as fh:
        assert fh.read() == goc_1, "lệnh xem đã đổi file"
    rc, out = chuyen(goc)
    assert rc == 0, out
    ben = {r["Khóa"]: r["Bên thực hiện"] for r in doc_json(goc, "SCOPE.ben.json")["rows"]}
    assert ben == can, f"{ben}\ncần {can}"
    for t in ("SCOPE.doichieu-1.json", "SCOPE.doichieu-2.json", "MAT.mat.json"):
        with open(os.path.join(data, t), encoding="utf-8") as fh:
            noi = fh.read()
        assert "Nhóm thực hiện" not in noi and "NTP chi tiết" not in noi, t
    rows1 = doc_json(goc, "SCOPE.doichieu-1.json")["rows"]
    assert not any(r.get("Khóa") == keys[3] for r in rows1), "dòng chỉ còn khóa phải bỏ"
    assert any(r.get("Khóa") == keys[2] and r.get("Mã TCQ") == "TCQ01-1" for r in rows1), "cột khác bị mất"
    assert doc_json(goc, "MAT.mat.json")["rows"][0]["Mô tả"] == "giữ"
    _, out = td("check", goc)
    assert "cột lạ" not in out and "không được ghi" not in out, out
    # Sao lưu đúng bản cũ; chạy lần 2 phải từ chối.
    bk = os.listdir(os.path.join(data, "_backup"))
    assert len(bk) == 1
    with open(os.path.join(data, "_backup", bk[0], "SCOPE.doichieu-1.json"), encoding="utf-8") as fh:
        assert fh.read() == goc_1, "sao lưu sai"
    rc, out = chuyen(goc)
    assert rc != 0 and "lần 2" in out, out


@kiem(3, "mau")
def gd3_chay_lai_doichieu_khong_mat_ben(tmp):
    """SKILL.md mục 4 cho xóa JSON của bước khi chạy lại; bên thực hiện không được nằm trong file doichieu."""
    goc, data, keys, can = dung_cu(tmp)
    assert chuyen(goc)[0] == 0
    os.remove(os.path.join(data, "SCOPE.doichieu-1.json"))
    os.remove(os.path.join(data, "SCOPE.doichieu-2.json"))
    out = td_ok("loc", goc, "SCOPE", "--cot", "Khóa,Bên thực hiện", "--max", "99")
    co = {json.loads(x)["Khóa"]: json.loads(x)["Bên thực hiện"] for x in out.splitlines()[1:]}
    assert {k: v for k, v in co.items() if v} == can, co
    # doichieu ghi cột này là lỗi, tránh LLM gán lại.
    ghi(os.path.join(data, "SCOPE.doichieu-1.json"), {"rows": [{"Khóa": keys[0], "Bên thực hiện": "X"}]})
    _, out = td("check", goc)
    assert "không được ghi cột 'Bên thực hiện'" in out, out


def dung_boq(tmp, nho=True):
    """BOQ xlsx mẫu thật + bảng mã giả. 7 dòng cần mã (mỗi lớp 1 dòng), 1 dòng không đơn vị, 1 dòng prelims."""
    import openpyxl
    goc, cd = dung_code(tmp)
    inp = os.path.join(goc, "hoso")
    wb = openpyxl.Workbook()
    wb.active.title = SH
    ws = wb.active
    ws.append(["Tieu de"])
    ws.append([])
    ws.append(["Item", "Description", None, None, "Quantity", "Unit"])
    ws.append([])
    ws.append([None, "VUNG"])
    ws.append([None, None, "NHOM A"])
    ws.append([None, None, None, "Dau muc"])
    for i, (mt, kl, dv) in enumerate([("Luat ap dung 1", 5, "Nr"), ("Cai ghe go", 3, "m2"), ("Cai tu 12", 2, "Nr"), ("Cai ke", 1, "Nr"),
                                      ("Cai ke", 4, "Nr"), ("Chu thich khong don vi", None, None), ("Cai cua", 2, "Nr")], 1):
        ws.append([i, mt, None, None, kl, dv])
    w2 = wb.create_sheet("1. GR&Prelims")
    w2.append(["Item", "Description", None, None, "Quantity", "Unit"])
    w2.append([])
    w2.append([1, "Bao hiem", None, None, 1, "Item"])
    wb.save(os.path.join(inp, "boq.xlsx"))
    td_ok("boq", goc)
    if nho:
        ghi(os.path.join(cd, "nho.json"), {"mo_ta": [{"nhom": "nhom a", "mo_ta": "cai ghe go", "ma": "MT.CH", "du_an": "T"}]})
    data = os.path.join(goc, "10_TENDER", "_data")
    ghi(os.path.join(data, "SCOPE.ben.json"), {"rows": [{"Khóa": f"{SH}!8", "Bên thực hiện": "Nhà máy"}]})
    td_ok("phanloai", goc)
    return goc, cd, data


def file_track(goc):
    import glob
    return glob.glob(os.path.join(goc, "10_TENDER", "03_boq", "T_BOQ_TRACK_*.xlsx"))[0]


def cot_cua(ws, hang=3):
    return {c.value: c.column_letter for c in ws[hang] if c.value}


def co_mau(o):
    return o.fill is not None and o.fill.fgColor is not None and o.fill.fill_type == "solid"


@kiem(3, "mau")
def gd3_cot_moi_o_sheet_boq_va_scope(tmp):
    import openpyxl
    goc, cd, data = dung_boq(tmp)
    td_ok("build", goc)
    wb = openpyxl.load_workbook(file_track(goc))
    ws = wb[SH]
    c = cot_cua(ws)
    for x in COT_NOI_BO:
        assert x in c, f"thiếu cột {x}"
    thu_tu = [c[x] for x in ("Mã cấp 3", "Code ID", "Bên thực hiện", "Mã cấu tạo", "Bản vẽ hiệu lực")]
    assert [ws[f"{l}3"].column for l in thu_tu] == list(range(ws[f"{thu_tu[0]}3"].column, ws[f"{thu_tu[0]}3"].column + 5)), "sai thứ tự plan mục 3"
    for x in COT_NOI_BO:
        assert not ws.column_dimensions[c[x]].hidden, f"{x} bị ẩn, user muốn thấy đủ cột như BOQ_TONGHOP"
    # Dòng 8–11, 13–14 cần mã; 13 không có đơn vị ở fixture là hàng 13.
    m, ci = c["Mã cấp 3"], c["Code ID"]
    assert ws[f"{m}8"].value == "Tên luật" and not str(ws[f"{m}8"].value).startswith("="), "Mã cấp 3 phải là giá trị thật"
    assert ws[f"{ci}8"].value == f'=IFERROR(INDEX(_CODE!$G:$G,MATCH({m}8,_CODE!$D:$D,0))&"","")', ws[f"{ci}8"].value
    assert ws[f"{c['Bên thực hiện']}8"].value == "Nhà máy"
    dv = [d for d in ws.data_validations.dataValidation if d.formula1 and "_CODE!$D" in d.formula1]
    assert len(dv) == 1 and dv[0].type == "list" and dv[0].formula1 == f"=_CODE!$D$2:$D${len(BANG_MAU) + 2}", dv
    co_dv = {str(x) for x in dv[0].sqref.ranges}
    can_co = {f"{m}{i}" for i in (8, 9, 10, 11, 12, 14)}
    assert co_dv == can_co, f"droplist {sorted(co_dv)}, cần {sorted(can_co)}"
    w2 = wb["1. GR&Prelims"]
    c2 = cot_cua(w2, 1)
    assert not w2[f"{c2['Code ID']}3"].value and not w2[f"{c2['Mã cấp 3']}3"].value, "prelims phải để trống"
    assert not [d for d in w2.data_validations.dataValidation if d.formula1 and "_CODE" in d.formula1], "prelims không có droplist"
    with zipfile.ZipFile(file_track(goc)) as z:  # openpyxl đọc được nhưng Excel từ chối mở cả file
        rong = [n for n in z.namelist() if n.startswith("xl/worksheets/sheet") and b'<dataValidations count="0"' in z.read(n)]
    assert not rong, f"thẻ droplist rỗng ở {rong}"
    # _CODE theo đúng cột Datawork; SCOPE có cùng droplist + công thức.
    wc = wb["_CODE"]
    assert (wc["D1"].value, wc["G1"].value) == ("Mã cấp 3", "Code ID")
    assert [(wc[f"D{i}"].value, wc[f"G{i}"].value) for i in range(2, len(BANG_MAU) + 2)] == [(b["cap3"], b["ma"]) for b in BANG_MAU]
    assert wc[f"D{len(BANG_MAU) + 2}"].value == "KHÔNG RÕ" and wc[f"G{len(BANG_MAU) + 2}"].value is None
    sc = wb["SCOPE"]
    cs = cot_cua(sc, 1)
    i = next(r for r in range(2, sc.max_row + 1) if sc[f"A{r}"].value == f"{SH}!8")
    assert sc[f"{cs['Code ID']}{i}"].value.startswith("=IFERROR(INDEX(_CODE"), "SCOPE: Code ID phải nhảy theo droplist"
    assert [d for d in sc.data_validations.dataValidation if "_CODE" in (d.formula1 or "")], "SCOPE thiếu droplist"
    assert "Nhóm thực hiện" not in cs and "NTP chi tiết" not in cs and "Nhóm thực hiện" not in cot_cua(wb["MAT"], 1)
    th = [x.value for x in wb["BOQ_TONGHOP"][1]]
    assert "Bên thực hiện" in th and "Code ID" in th and "Nhóm thực hiện" not in th, th
    i_ci = th.index("Code ID") + 1
    i_k = next(r for r in range(2, 20) if wb["BOQ_TONGHOP"].cell(r, 1).value == f"{SH}!8")
    assert wb["BOQ_TONGHOP"].cell(i_k, i_ci).value == "LU.AT", "BOQ_TONGHOP chỉ xem nên Code ID là giá trị"


def khoang_cot(path, ten_sheet):
    """Các khai báo <col> thô của 1 sheet trong file xlsx: [(min, max, hidden)]."""
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True)
    i = wb.sheetnames.index(ten_sheet) + 1
    wb.close()
    with zipfile.ZipFile(path) as z:
        t = z.read(f"xl/worksheets/sheet{i}.xml").decode("utf-8")
    ra = []
    for m in re.findall(r"<col [^>]*>", t):
        a = dict(re.findall(r'(\w+)="([^"]*)"', m))
        ra.append((int(a["min"]), int(a["max"]), a.get("hidden") in ("1", "true")))
    return sorted(ra)


@kiem(3, "mau")
def gd3_sheet_boq_du_cot_nhu_tonghop(tmp):
    """Sheet BOQ có mọi cột BOQ_TONGHOP, cùng thứ tự, trừ cột đã có trên chính hàng đó. Link vật liệu trỏ file gốc, không qua sheet MAT."""
    import openpyxl
    goc, cd, data = dung_boq(tmp)
    ghi(os.path.join(data, "SCOPE.doichieu.json"), {"rows": [{"Khóa": f"{SH}!8", "Mã VL": "ST-04", "Trạng thái": "Base"}]})
    ghi(os.path.join(data, "MAT.mat.json"), {"rows": [{"Mã VL": "ST-04", "Mô tả": "Da mau", "Trạng thái cuối": "Omit", "Nguồn spec": ["Spec p3", "spec.pdf", 3]}]})
    td_ok("build", goc)
    wb = openpyxl.load_workbook(file_track(goc))
    ws = wb[SH]
    c = cot_cua(ws)
    tren_hang = {"Dòng BOQ gốc", "Item", "Mô tả BOQ", "ĐV", "KL BOQ", "Mô tả NT – Base"}
    th = [x.value for x in wb["BOQ_TONGHOP"][1] if x.value not in tren_hang]
    thieu = [x for x in th if x not in c]
    assert not thieu, f"thiếu cột {thieu}"
    assert sorted(th, key=lambda x: ws[f"{c[x]}3"].column) == th, "khác thứ tự BOQ_TONGHOP"
    o = f"{c['Link vật liệu']}8"
    assert ws[o].value == "ST-04: Da mau [Omit]", ws[o].value
    assert ws[f"{c['Nhóm']}8"].value.startswith("=IFERROR(INDEX(SCOPE!"), "Nhóm phải tra SCOPE"
    for x in ("Mã VL", "Spec · VL", "Link spec", "Mã spec/FF&E"):
        assert x not in c, f"cột {x} đã gộp vào Link vật liệu"
    dong = [r for r in wb["_LINKS"].iter_rows(min_row=2, values_only=True) if r[0] == f"{SH}!{o}"]
    assert len(dong) == 1 and "spec.pdf" in dong[0][4] and dong[0][5] == 3, f"phải trỏ file gốc đúng trang: {dong}"
    assert "MAT" not in f"{ws[o].hyperlink.target} {ws[o].hyperlink.location}", "không được trỏ sheet MAT"


@kiem(3, "mau")
def gd3_ffe_san_pham_o_ban_ve_spec_o_vat_lieu(tmp):
    """Dòng FF&E: trang ảnh của tập mới nhất ở cột bản vẽ; trang spec và trang tập FF&E banve đã ghi ở Link vật liệu. Dòng thường không đổi; dữ liệu gốc không đổi."""
    import importlib.util
    sp = importlib.util.spec_from_file_location("td_mod", TD)
    td_mod = importlib.util.module_from_spec(sp)
    sp.loader.exec_module(td_mod)
    moi, cu, bv = "F_MOI", "F_CU", "F_BV"
    goc_bv = [["MB FF&E", bv, 1], ["FF&E p1", moi, 1], ["FF&E p60", moi, 60]]
    res = {"AREA": {"51": {}}, "MAT": {"ST-04": {"Nguồn spec": ["Spec ST-04", "F_ST", 3]}},
           "FILE_INDEX": {moi: {}, cu: {}, bv: {"Số BV": "ID-1"}},
           "VL_XUATHIEN": {"a": {"Mã VL": "51-500", "Loại trang": "Định nghĩa", "Hiệu lực": "Mới nhất", "File": ["51-500 p60", moi, 60]},
                           "b": {"Mã VL": "51-500", "Loại trang": "Định nghĩa", "Hiệu lực": "Bản cũ", "File": ["51-500 cu p5", cu, 5]},
                           "c": {"Mã VL": "51-500", "Loại trang": "Ảnh", "File": ["51-500 p62", moi, 62]},
                           "d": {"Mã VL": "51-500", "Loại trang": "Ảnh", "File": ["51-500 cu p7", cu, 7]},
                           "e": {"Mã VL": "51-999", "Loại trang": "Định nghĩa", "Hiệu lực": "Mới nhất", "File": ["51-999 p9", moi, 9]}},
           "SCOPE": {"ffe": {"Mã spec/FF&E": "51-500", "Bản vẽ hiệu lực": goc_bv},
                     "khong_anh": {"Mã spec/FF&E": "51-999"},
                     "vl": {"Mã VL": "ST-04", "Bản vẽ hiệu lực": [["FF&E p1", moi, 1]]}}}
    td_mod.gan_link_vat_lieu(res)
    f = res["SCOPE"]["ffe"]
    assert [(l[1], l[2]) for l in td_mod.ban_ve_hien(f)] == [(moi, 62), (bv, 1)], td_mod.ban_ve_hien(f)
    assert [(l[1], l[2]) for l in f["Link vật liệu"]] == [(moi, 60), (moi, 1)], f["Link vật liệu"]
    assert f["Bản vẽ hiệu lực"] is goc_bv and len(goc_bv) == 3, "không được đổi dữ liệu gốc: goi đọc số BV từ đây"
    assert not f["_khong_sp"] and res["SCOPE"]["khong_anh"]["_khong_sp"], "phải đếm dòng FF&E không có link sản phẩm"
    v = res["SCOPE"]["vl"]
    assert td_mod.ban_ve_hien(v) == [["FF&E p1", moi, 1]] and [l[1] for l in v["Link vật liệu"]] == ["F_ST"], v


@kiem(3, "mau")
def gd3_khai_bao_cot_goc_khong_lan_cot_them(tmp):
    """File gốc ẩn 1 khoảng cột sau cột cuối: không được ẩn cột tool thêm, không được chồng khai báo, phần ngoài vẫn giữ."""
    import openpyxl
    from openpyxl.worksheet.dimensions import ColumnDimension
    goc, cd, data = dung_boq(tmp)
    src = os.path.join(goc, "hoso", "boq.xlsx")
    wb = openpyxl.load_workbook(src)
    ws = wb[SH]
    ws.column_dimensions["C"] = ColumnDimension(ws, index="C", min=3, max=4, width=9)  # không lấn, phải giữ
    ws.column_dimensions["I"] = ColumnDimension(ws, index="I", min=9, max=60, width=7, hidden=True)
    wb.save(src)
    td_ok("build", goc, "--cdt")
    import glob
    for f, cuoi_it in ((file_track(goc), 19), (glob.glob(os.path.join(goc, "10_TENDER", "04_out", "*_CDT.xlsx"))[0], 3)):
        wb = openpyxl.load_workbook(f)
        c = cot_cua(wb[SH])
        moi = [openpyxl.utils.column_index_from_string(c[x]) for x in ("Mô tả NT – Base", "Mô tả NT – Đề xuất", "KL – Đề xuất")]
        cuoi = max(openpyxl.utils.column_index_from_string(l) for x, l in c.items() if x not in ("Item", "Description", "Quantity", "Unit"))
        assert cuoi - min(moi) + 1 >= cuoi_it, f"{f}: chỉ có {cuoi - min(moi) + 1} cột thêm"
        kb = khoang_cot(f, SH)
        for a, b in zip(kb, kb[1:]):
            assert a[1] < b[0], f"{f}: khai báo cột chồng nhau {a} {b}"
        for lo, hi, an in kb:
            if an:
                assert hi < min(moi) or lo > cuoi, f"{f}: khoảng ẩn {lo}-{hi} lấn cột thêm {min(moi)}-{cuoi}"
        assert any(lo == cuoi + 1 and hi == 60 and an for lo, hi, an in kb), f"{f}: mất phần ẩn của CĐT ngoài cột thêm: {kb}"
        assert any(lo == 3 and hi == 4 for lo, hi, _ in kb), f"{f}: mất khai báo cột của CĐT: {kb}"


@kiem(3, "mau")
def gd3_highlight_khop_dashboard(tmp):
    """Sót highlight là tender bỏ qua dòng máy không chắc; DASHBOARD lệch thì duyệt theo ngoại lệ không tin được."""
    import openpyxl
    goc, cd, data = dung_boq(tmp)
    ghi(os.path.join(data, "_phanloai_llm.json"), {"rows": [{"Khóa": f"{SH}!10", "Mã cấp 3": "Tên LLM"}, {"Khóa": f"{SH}!14", "Mã cấp 3": "KHÔNG RÕ"}]})
    td_ok("build", goc)
    cho = {r["Khóa"]: r.get("Cờ phân loại", "") for r in doc_json(goc, "SCOPE.phanloai-tool.json")["rows"]}
    can = {f"{SH}!8": "Luật chưa duyệt", f"{SH}!9": "", f"{SH}!10": "LLM", f"{SH}!11": "Chờ LLM", f"{SH}!12": "Chờ LLM", f"{SH}!14": "KHÔNG RÕ"}
    assert cho == can, cho
    wb = openpyxl.load_workbook(file_track(goc))
    ws = wb[SH]
    m = cot_cua(ws)["Mã cấp 3"]
    to = {f"{SH}!{i}" for i in range(8, 15) if co_mau(ws[f"{m}{i}"])}
    assert to == {k for k, v in can.items() if v}, f"sheet BOQ tô {sorted(to)}"
    sc = wb["SCOPE"]
    cs = cot_cua(sc, 1)
    to2 = {sc[f"A{r}"].value for r in range(2, sc.max_row + 1) if co_mau(sc[f"{cs['Mã cấp 3']}{r}"])}
    assert to2 == to, f"SCOPE tô {sorted(to2)}"
    d = wb["DASHBOARD"]
    hang = [[c.value for c in r[:3]] for r in d.iter_rows()]
    tong = next(h for h in hang if h[0] == "Code ID highlight")
    assert tong[1] == f"{len(to)} dòng", tong
    dem = {h[1]: h[2] for h in hang if h[0] == "  Cờ phân loại"}
    assert dem == {"Luật chưa duyệt": 1, "LLM": 1, "Chờ LLM": 2, "KHÔNG RÕ": 1}, dem
    assert sum(dem.values()) == len(to)
    ben = {h[1]: h[2] for h in hang if h[0] == "  Bên thực hiện"}
    assert ben["Nhà máy"] == 1 and ben["(chưa gán)"] == 7, ben  # 7 dòng + 1 prelims - 1 có bên
    assert not any(h[0] == "  Nhóm thực hiện" for h in hang)
    # Duyệt luật xong thì hết highlight ở cả 2 nơi, số đếm giảm theo.
    td_ok("phanloai", goc, "--duyet-luat")
    td_ok("build", goc)
    wb = openpyxl.load_workbook(file_track(goc))
    assert not co_mau(wb[SH][f"{m}8"]), "duyệt luật rồi vẫn tô"
    hang = [[c.value for c in r[:3]] for r in wb["DASHBOARD"].iter_rows()]
    assert next(h for h in hang if h[0] == "Code ID highlight")[1] == f"{len(to) - 1} dòng"


def sua_o(goc, sheet, hang, cot, gt, hang_tieu_de=3):
    import openpyxl
    f = file_track(goc)
    wb = openpyxl.load_workbook(f)
    ws = wb[sheet]
    ws[f"{cot_cua(ws, hang_tieu_de)[cot]}{hang}"] = gt
    wb.save(f)


@kiem(3, "mau")
def gd3_sua_droplist_giu_qua_build_lai(tmp):
    """Plan GĐ3: đổi droplist → *.user.json + nho_local.json; build lại vẫn giữ; dòng cùng mô tả nhận mã mới; Code ID không nhập tay."""
    import openpyxl
    goc, cd, data = dung_boq(tmp)
    td_ok("build", goc)
    sua_o(goc, SH, 11, "Mã cấp 3", "Tên user")
    out = td_ok("build", goc)
    assert "sửa tay user giữ 1" in out, out
    u = {r["Khóa"]: r for r in doc_json(goc, "SCOPE.user.json")["rows"]}
    assert u == {f"{SH}!11": {"Khóa": f"{SH}!11", "Mã cấp 3": "Tên user"}}, u
    with open(os.path.join(cd, "nho_local.json"), encoding="utf-8") as fh:
        loc = json.load(fh)
    assert [(x["mo_ta"], x["ma"]) for x in loc["mo_ta"]] == [("cai ke", "US.ER")], loc
    assert not os.path.exists(os.path.join(cd, "nho_khac.json"))
    kq = ket_qua(goc)
    assert kq[f"{SH}!11"]["Nguồn phân loại"] == "User" and "Cờ phân loại" not in kq[f"{SH}!11"], kq[f"{SH}!11"]
    assert kq[f"{SH}!12"]["Mã cấp 3"] == "Tên user" and kq[f"{SH}!12"]["Nguồn phân loại"] == "Nhớ-mô-tả", "dòng cùng mô tả phải nhận mã ngay"
    wb = openpyxl.load_workbook(file_track(goc))
    ws = wb[SH]
    c = cot_cua(ws)
    assert ws[f"{c['Mã cấp 3']}11"].value == "Tên user" and not co_mau(ws[f"{c['Mã cấp 3']}11"]), "user đã chọn thì hết tô"
    assert ws[f"{c['Code ID']}11"].value.startswith("=IFERROR"), "Code ID phải còn công thức"
    # Build thêm lần nữa: không phát sinh sửa tay giả, giá trị còn nguyên.
    out = td_ok("build", goc)
    assert "sửa tay user giữ 0" in out, out
    assert load_gt(goc, SH, 11, "Mã cấp 3") == "Tên user"
    # Sửa ở sheet SCOPE cũng nhận.
    sc = openpyxl.load_workbook(file_track(goc))["SCOPE"]
    i = next(r for r in range(2, sc.max_row + 1) if sc[f"A{r}"].value == f"{SH}!10")
    sua_o(goc, "SCOPE", i, "Mã cấp 3", "Tên mô tả chung", 1)
    td_ok("build", goc)
    assert load_gt(goc, SH, 10, "Mã cấp 3") == "Tên mô tả chung" and ket_qua(goc)[f"{SH}!10"]["Nguồn phân loại"] == "User"


def load_gt(goc, sheet, hang, cot, hang_tieu_de=3):
    import openpyxl
    ws = openpyxl.load_workbook(file_track(goc))[sheet]
    return ws[f"{cot_cua(ws, hang_tieu_de)[cot]}{hang}"].value


@kiem(3, "mau")
def gd3_xoa_o_va_sua_ben(tmp):
    goc, cd, data = dung_boq(tmp)
    td_ok("build", goc)
    sua_o(goc, SH, 9, "Mã cấp 3", None)  # user xóa: máy không được đoán lại
    sua_o(goc, SH, 10, "Bên thực hiện", "NTP đá")
    td_ok("build", goc)
    assert not load_gt(goc, SH, 9, "Mã cấp 3"), "ô user xóa bị máy điền lại"
    assert f"{SH}!9" not in ket_qua(goc)
    assert load_gt(goc, SH, 10, "Bên thực hiện") == "NTP đá"
    assert load_gt(goc, SH, 8, "Bên thực hiện") == "Nhà máy", "giá trị chuyển từ dữ liệu cũ phải còn"
    u = {r["Khóa"]: r for r in doc_json(goc, "SCOPE.user.json")["rows"]}
    assert u[f"{SH}!9"]["Mã cấp 3"] == "(xóa)" and u[f"{SH}!10"]["Bên thực hiện"] == "NTP đá", u
    # Cột nội bộ khác là công thức tra: gõ đè không vào user.json, build lại trả về công thức.
    sua_o(goc, SH, 8, "Trạng thái", "Omit")
    td_ok("build", goc)
    u2 = {r["Khóa"]: r for r in doc_json(goc, "SCOPE.user.json")["rows"]}
    assert f"{SH}!8" not in u2, u2
    assert str(load_gt(goc, SH, 8, "Trạng thái")).startswith("=IFERROR(INDEX(SCOPE!"), "cột tra phải giữ công thức"


@kiem(3, "mau")
def gd3_chen_hang_thi_dung_khong_nhan_sua(tmp):
    import openpyxl
    goc, cd, data = dung_boq(tmp)
    td_ok("build", goc)
    f = file_track(goc)
    wb = openpyxl.load_workbook(f)
    wb[SH].insert_rows(9)
    wb.save(f)
    rc, out = td("build", goc)
    assert rc != 0 and "bị dời" in out, f"chèn hàng mà build vẫn chạy:\n{out}"
    assert not os.path.exists(os.path.join(data, "SCOPE.user.json")), "hàng lệch mà vẫn nhận sửa tay"


@kiem(3, "mau")
def gd3_doi_cho_hang_trung_mo_ta_van_dung(tmp):
    """Rà soát 09/11: hàng 11, 12 cùng mô tả 'Cai ke' nên chữ ký mô tả như nhau — đổi chỗ 2 hàng thì trước đây lọt và sửa tay
    gắn nhầm dòng. Khóa dòng trong công thức cột nội bộ bắt được."""
    import openpyxl
    goc, cd, data = dung_boq(tmp)
    td_ok("build", goc)
    f = file_track(goc)
    wb = openpyxl.load_workbook(f)
    ws = wb[SH]
    ws[f"{cot_cua(ws)['Bên thực hiện']}11"] = "NTP-X"
    for j in range(1, ws.max_column + 1):
        a, b = ws.cell(row=11, column=j), ws.cell(row=12, column=j)
        a.value, b.value = b.value, a.value
    wb.save(f)
    rc, out = td("build", goc)
    assert rc != 0 and "bị dời" in out and f"{SH}!11" in out, f"đổi chỗ 2 hàng trùng mô tả mà build vẫn chạy:\n{out}"
    assert not os.path.exists(os.path.join(data, "SCOPE.user.json")), "hàng lệch mà vẫn nhận sửa tay"


@kiem(3, "mau")
def gd3_xoa_o_noi_bo_khong_tinh_la_doi_hang(tmp):
    """User xóa các ô công thức nội bộ của 1 hàng (không chèn/xóa hàng): không có khóa thì so chữ ký mô tả, vẫn nhận sửa tay."""
    import openpyxl
    goc, cd, data = dung_boq(tmp)
    td_ok("build", goc)
    f = file_track(goc)
    wb = openpyxl.load_workbook(f)
    ws = wb[SH]
    for o in ws[10]:
        if isinstance(o.value, str) and "SCOPE!$A:$A" in o.value:
            o.value = None
    ws[f"{cot_cua(ws)['Bên thực hiện']}10"] = "NTP-Y"
    wb.save(f)
    td_ok("build", goc)
    u = {r["Khóa"]: r for r in doc_json(goc, "SCOPE.user.json")["rows"]}
    assert u.get(f"{SH}!10", {}).get("Bên thực hiện") == "NTP-Y", u


@kiem(3, "mau")
def gd3_chen_cot_thi_dung(tmp):
    """Chèn cột trước các cột tool thêm: trước đây đọc nhầm cột (giá trị cột bên cạnh thành 'sửa tay'). Giờ dừng."""
    import openpyxl
    goc, cd, data = dung_boq(tmp)
    td_ok("build", goc)
    f = file_track(goc)
    wb = openpyxl.load_workbook(f)
    wb[SH].insert_cols(3)
    wb.save(f)
    rc, out = td("build", goc)
    assert rc != 0 and "chèn/xóa cột" in out, f"chèn cột mà build vẫn chạy:\n{out}"
    assert not os.path.exists(os.path.join(data, "SCOPE.user.json")), "cột lệch mà vẫn nhận sửa tay"


@kiem(3, "mau")
def gd3_json_hong_check_bao_khong_van_loi(tmp):
    """JSON bước LLM hỏng / dòng không phải object: check báo LỖI có cấu trúc, không văng traceback lúc ghép."""
    goc, cd, data = dung_boq(tmp)
    with open(os.path.join(data, "SCOPE.banve-1.json"), "w", encoding="utf-8") as fh:
        fh.write('{"rows": [{"Khóa": "x",')
    ghi(os.path.join(data, "SCOPE.banve-2.json"), {"rows": ["không phải object"]})
    ghi(os.path.join(data, "SCOPE.banve-3.json"), {"rows": [{"_loc": {"Mô tả BOQ": "(hỏng"}, "Việc còn mở": "x"}]})
    rc, out = td("check", goc)
    assert rc == 1 and "Traceback" not in out, out
    assert "SCOPE.banve-1.json: JSON hỏng" in out and "SCOPE.banve-2.json: thiếu 'rows'" in out, out


@kiem(3, "mau")
def gd3_sheet_boq_bi_bo_thi_check_bao(tmp):
    """Sheet có số liệu mà boq không nhận ra tiêu đề: trước chỉ in lúc chạy boq; giờ check báo XEM tới khi khai boq_bo_sheet."""
    import openpyxl
    goc, cd, data = dung_boq(tmp)
    f = os.path.join(goc, "hoso", "boq.xlsx")
    wb = openpyxl.load_workbook(f)
    w = wb.create_sheet("Phu luc")
    for i in range(8):
        w.append([f"Hang muc {i}", i + 1, 10 * i])
    wb.save(f)
    td_ok("boq", goc)
    rc, out = td("check", goc)
    assert "sheet 'Phu luc' bị bỏ" in out, out
    assert "1. GR&Prelims' bị bỏ" not in out, out


def nap_td():
    tool = os.path.join(ROOT, "SKILL", "10-tender", "tool")
    if tool not in sys.path:
        sys.path.insert(0, tool)
    import td as td_mod
    return td_mod


@kiem(3, "mau")
def gd3_tcq_trung_stt_khong_mat_cau(tmp):
    """Rà soát 09/11: 2 câu cùng (đợt, STT) khác nội dung — trước câu trước bị ghi đè mất. Câu sau giữ mã, câu trước mã có đuôi @hàng.
    Trùng y hệt thì không thêm dòng."""
    import openpyxl
    t = nap_td()
    f = os.path.join(tmp, "tcq.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "TC No.3"
    for r in (["No.", "Query", "Response"], [1, "Q1", "A1"], [2, "Q2", "A2"], [1, "Q1 khac", "A1 khac"], [2, "Q2", "A2"]):
        ws.append(r)
    wb.save(f)
    out = t.tcq_parse(f)
    assert out[(3, "1")]["q"] == "Q1 khac" and out[(3, "1@2")]["q"] == "Q1", dict(out)
    assert len(out) == 3, list(out)


@kiem(3, "mau")
def gd3_ngay_phai_co_that(tmp):
    t = nap_td()
    assert t.check_val("Ngày", {"kieu": "NGAY"}, "2026-13-45", {}), "ngày 2026-13-45 lọt"
    assert not t.check_val("Ngày", {"kieu": "NGAY"}, "2026-11-09", {})


@kiem(5, "mau")
def gd5_spec_boc_khong_mat_ma_phu_cua_khoi(tmp):
    """Rà soát 09/11: khối schedule có 2 mã ở cột trái — mã sau (ma_khac) trước bị bỏ. Giờ thành bản ghi riêng, cung_khoi = mã đầu;
    mã sau đã có khối riêng thì giữ khối riêng."""
    tool = os.path.join(ROOT, "SKILL", "10-tender", "tool")
    if tool not in sys.path:
        sys.path.insert(0, tool)
    import spec_boc
    ds = [{"ma": "LX-2001", "item desc": "Ghe", "ma_khac": ["LX-2002", "LX-2003"]}, {"ma": "LX-2003", "item desc": "Ban"}]
    bang = {k["ma"]: k for k in ds}
    spec_boc.them_ma_khac(ds, bang)
    assert bang["LX-2002"]["item desc"] == "Ghe" and bang["LX-2002"]["cung_khoi"] == "LX-2001", bang
    assert bang["LX-2003"]["item desc"] == "Ban" and "cung_khoi" not in bang["LX-2003"], bang
    assert len(ds) == 3 and all("ma_khac" not in k for k in ds if k.get("cung_khoi")), ds


@kiem(5, "mau")
def gd5_bang_xlsx_qua_3000_hang(tmp):
    """Rà soát 09/11: boc_xlsx cắt cứng 3000 hàng, mã phía sau mất không báo."""
    import openpyxl
    dmvt, _ = nap_dmvt()
    f = os.path.join(tmp, "ms.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Item code", "Description"])
    for i in range(1, 3201):
        ws.append([f"PT-{i:04d}", f"Son {i}"])
    wb.save(f)
    out = dmvt.boc_xlsx(f, "F0001", None)
    assert len(out) == 3200 and "PT-3200" in out, len(out)


@kiem(3, "mau")
def gd3_ban_cdt_khong_co_noi_bo(tmp):
    """Bản gửi CĐT là chỗ lộ thông tin: kiểm cả nội dung XML, không chỉ tên cột.
    User 09/11: mặc định build không dựng bản CĐT, chỉ khi --cdt."""
    import glob
    import openpyxl
    goc, cd, data = dung_boq(tmp)
    ghi(os.path.join(data, "SCOPE.ben.json"), {"rows": [{"Khóa": f"{SH}!8", "Bên thực hiện": "NTP-BI-MAT"}]})
    td_ok("build", goc)
    assert not glob.glob(os.path.join(goc, "10_TENDER", "04_out", "*_CDT.xlsx")), "không --cdt mà vẫn dựng bản CĐT"
    du = [x for d in ("03_boq", "01_index", "04_out") for x in os.listdir(os.path.join(goc, "10_TENDER", d)) if x.startswith("_dang_ghi_")]
    assert not du, f"còn file tạm: {du}"
    td_ok("build", goc, "--cdt")
    f = glob.glob(os.path.join(goc, "10_TENDER", "04_out", "T_BOQ_*_CDT.xlsx"))[0]
    wb = openpyxl.load_workbook(f)
    assert set(wb.sheetnames) == {SH, "1. GR&Prelims"}, wb.sheetnames
    ws = wb[SH]
    c = cot_cua(ws)
    for x in COT_NOI_BO + ("Nguồn phân loại", "Cờ phân loại"):
        assert x not in c, f"bản CĐT có cột {x}"
    assert "Mô tả NT – Base" in c, "bản CĐT phải còn cột chính thức"
    assert not ws.data_validations.dataValidation, "bản CĐT có droplist"
    with zipfile.ZipFile(f) as z:
        for n in z.namelist():
            if n.endswith(".xml"):
                t = z.read(n).decode("utf-8", "replace")
                for x in ("_CODE", "NTP-BI-MAT", "Bên thực hiện", "Mã cấp 3", "Tên luật", "LU.AT"):
                    assert x not in t, f"{n} chứa '{x}'"


@kiem(3, "mau")
def gd3_ra_khong_doi_du_lieu(tmp):
    """--ra để xuất thử: không kéo sửa tay, không chạy phanloai, không ghi nho_local."""
    goc, cd, data = dung_boq(tmp)
    td_ok("build", goc)
    sua_o(goc, SH, 11, "Mã cấp 3", "Tên user")
    truoc, truoc_cd = chu_ky_thu_muc(data), chu_ky_thu_muc(cd)
    td_ok("build", goc, "--ra", os.path.join(tmp, "ra"))
    assert chu_ky_thu_muc(data) == truoc, "--ra đã ghi _data"
    assert chu_ky_thu_muc(cd) == truoc_cd, "--ra đã ghi bộ nhớ"


@kiem(3, "mau")
def gd3_cot_moi_khong_doi_ngay_lan_dau(tmp):
    """Snapshot cũ chưa có cột mới: không đổi ngày. Đổi bên, đổi phân loại: không đổi ngày; đổi nội dung thì có."""
    goc, cd, data = dung_boq(tmp)
    td_ok("build", goc)
    duong = os.path.join(data, "_snapshot.json")
    snap = doc_json(goc, "_snapshot.json")
    snap.pop("boq_track")  # không so với file đã build, chỉ thử derive
    snap.pop("file_index")
    for r in snap["reg"]["SCOPE"].values():
        r["Ngày cập nhật"] = "2000-01-01"
        r.pop("Bên thực hiện")
    ghi(duong, snap)
    td_ok("build", goc)
    s2 = doc_json(goc, "_snapshot.json")
    assert {r["Ngày cập nhật"] for r in s2["reg"]["SCOPE"].values()} == {"2000-01-01"}, "cột mới làm đổi Ngày cập nhật"
    assert s2["reg"]["SCOPE"][f"{SH}!8"]["Bên thực hiện"] == "Nhà máy"
    s2.pop("boq_track")
    s2.pop("file_index")
    ghi(duong, s2)
    ghi(os.path.join(data, "SCOPE.ben.json"), {"rows": [{"Khóa": f"{SH}!8", "Bên thực hiện": "Owner"}]})
    ghi(os.path.join(data, "_phanloai_llm.json"), {"rows": [{"Khóa": f"{SH}!10", "Mã cấp 3": "Tên LLM"}]})
    ghi(os.path.join(data, "SCOPE.doichieu-1.json"), {"rows": [{"Khóa": f"{SH}!11", "Trạng thái": "Omit"}]})
    td_ok("build", goc)
    s3 = doc_json(goc, "_snapshot.json")["reg"]["SCOPE"]
    assert s3[f"{SH}!8"]["Ngày cập nhật"] == "2000-01-01", "đổi bên không phải thay đổi nội dung BOQ (danh sách bên sẽ còn đổi)"
    assert s3[f"{SH}!10"]["Ngày cập nhật"] == "2000-01-01", "đổi phân loại không phải thay đổi nội dung"
    assert s3[f"{SH}!11"]["Ngày cập nhật"] != "2000-01-01", "đổi nội dung mà không đổi ngày: phép kiểm vô nghĩa"


def mo_excel():
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        return None
    pythoncom.CoInitialize()
    try:
        xl = win32com.client.DispatchEx("Excel.Application")
    except Exception:
        return None
    xl.Visible, xl.DisplayAlerts = False, False
    return xl


@kiem(3, "mau")
def gd3_excel_doi_droplist_code_id_nhay(tmp):
    """Openpyxl không tính công thức: chỉ Excel mới chứng minh được Code ID nhảy và droplist liên sheet được chấp nhận."""
    goc, cd, data = dung_boq(tmp)
    td_ok("build", goc)
    xl = mo_excel()
    if not xl:
        print("      BỎ QUA: máy không có Excel COM")
        return
    f = file_track(goc)
    try:
        wb = xl.Workbooks.Open(f)
        ws = wb.Worksheets(SH)
        hdr = {ws.Cells(3, j).Value: j for j in range(1, 60) if ws.Cells(3, j).Value}
        m, ci = hdr["Mã cấp 3"], hdr["Code ID"]
        assert ws.Cells(8, ci).Value == "LU.AT", ws.Cells(8, ci).Value
        assert ws.Cells(8, m).Validation.Type == 3, "ô không có droplist"
        ws.Cells(8, m).Value = "Tên user"
        assert ws.Cells(8, ci).Value == "US.ER", f"Code ID không nhảy: {ws.Cells(8, ci).Value}"
        ws.Cells(10, m).Value = "Mã có cách"
        assert ws.Cells(10, ci).Value == "LS. HA", "phải giữ đúng cột G"
        ws.Cells(11, m).Value = "KHÔNG RÕ"
        assert (ws.Cells(11, ci).Value or "") == "", f"KHÔNG RÕ phải ra trống, đang là {ws.Cells(11, ci).Value!r}"
        wb.Saved = False
        wb.Save()
        wb.Close(False)
    finally:
        xl.Quit()
    out = td_ok("build", goc)
    assert "sửa tay user giữ 3" in out, out
    assert load_gt(goc, SH, 8, "Mã cấp 3") == "Tên user"
    assert ket_qua(goc)[f"{SH}!8"]["Nguồn phân loại"] == "User"


def excel_mo_khong_loi(xl, f):
    """CorruptLoad=1 + đọc báo cáo: bản lành chỉ có dòng chung, lỗi thật có repairedRecord/removedPart (memory com-build-gotchas)."""
    import glob
    d = os.environ.get("TEMP", "")
    cu = set(glob.glob(os.path.join(d, "error*.xml")))
    wb = xl.Workbooks.Open(f, 0, True, None, None, None, True, None, None, None, None, None, None, None, 1)
    wb.Close(False)
    for x in set(glob.glob(os.path.join(d, "error*.xml"))) - cu:
        with open(x, encoding="utf-8", errors="replace") as fh:
            t = fh.read()
        assert "<repairedRecord" not in t and "<removedPart" not in t, f"{f}: {t[:600]}"


def ban_sao_gd3(tmp, nho=False):
    goc = ban_sao_du_lieu(tmp)
    cd = os.path.join(tmp, "code_id")
    os.makedirs(cd)
    for t in ("bang_ma.json", "luat.json") + (("nho.json",) if nho else ()):
        shutil.copy2(os.path.join(ROOT, "_MASTER", "code_id", t), cd)
    os.environ["TD_CODE_ID_DIR"] = cd
    return goc, cd


@kiem(3, "sofitel")
def gd3_sofitel_doi_chieu_gia_tri_cu(tmp):
    """Đối chiếu từng khóa: bản sao lưu dạng cũ, tính lại theo quy tắc độc lập, so với SCOPE.ben.json thật."""
    import glob
    data_that = os.path.join(GOC_SOFITEL, "10_TENDER", "_data")
    bk = sorted(glob.glob(os.path.join(data_that, "_backup", "truoc-gd3-*")))
    assert bk, "SOFITEL chưa chuyển: không có _backup\\truoc-gd3-*"
    truoc = chu_ky_thu_muc(data_that)
    goc, _ = ban_sao_gd3(tmp)
    data = os.path.join(goc, "10_TENDER", "_data")
    os.remove(os.path.join(data, "SCOPE.ben.json"))
    shutil.rmtree(os.path.join(data, "_backup"))
    n_cu = 0
    for f in glob.glob(os.path.join(bk[-1], "*.json")):
        shutil.copy2(f, data)
        with open(f, encoding="utf-8") as fh:
            n_cu += sum(1 for r in json.load(fh)["rows"] if "Nhóm thực hiện" in r or "NTP chi tiết" in r)
    out = td_ok("loc", goc, "SCOPE", "--cot", "Khóa,Nhóm thực hiện,NTP chi tiết", "--max", "9999")
    cu = {json.loads(x)["Khóa"]: json.loads(x) for x in out.splitlines()[1:]}
    ghi_ro = {r["Khóa"] for f in glob.glob(os.path.join(bk[-1], "SCOPE.*.json")) for r in json.load(open(f, encoding="utf-8"))["rows"]
              if "Khóa" in r and "NTP chi tiết" in r}
    with open(os.path.join(data_that, "SCOPE.ben.json"), encoding="utf-8") as fh:
        ben = {r["Khóa"]: r["Bên thực hiện"] for r in json.load(fh)["rows"]}
    sai = []
    for k, r in cu.items():
        n, c = r.get("Nhóm thực hiện"), r.get("NTP chi tiết")
        if n == "NTP":
            can = c or "NTP"
        elif n == "Chung" or not n:
            can = None
        else:
            can = f"{n}; {c}" if c and k in ghi_ro else n
        if ben.get(k) != can:
            sai.append((k, n, c, ben.get(k)))
    assert not sai, f"{len(sai)} dòng sai: {sai[:5]}"
    assert set(ben) <= set(cu)
    co = [k for k, r in cu.items() if r.get("Nhóm thực hiện") not in (None, "Chung")]
    assert set(co) == set(ben), f"khóa có nhóm khác khóa có bên: {sorted(set(co) ^ set(ben))[:5]}"
    assert ben.get("2. Finishing-L4-17!81") == "Owner", "plan mục 6: 3 dòng IR-01 giữ Owner"
    # Chạy lại công cụ trên bản cũ phải ra đúng file thật.
    rc, o = chuyen(goc)
    assert rc == 0, o
    assert {r["Khóa"]: r["Bên thực hiện"] for r in doc_json(goc, "SCOPE.ben.json")["rows"]} == ben, "chuyen_ben không tái lập được"
    assert chu_ky_thu_muc(data_that) == truoc, "_data thật đã bị ghi"
    print(f"      SOFITEL: {n_cu} dòng JSON có cột cũ, {len(cu)} khóa đối chiếu từng giá trị, {len(ben)} có Bên, 0 sai")


@kiem(3, "sofitel")
def gd3_sofitel_build_that_tren_ban_sao(tmp):
    """Plan GĐ3: check 0 LỖI; lần build đầu không đổi Ngày cập nhật do cột mới; bản CĐT sạch; file mở trong Excel không báo lỗi."""
    import glob
    import openpyxl
    data_that = os.path.join(GOC_SOFITEL, "10_TENDER", "_data")
    truoc, truoc_master = chu_ky_thu_muc(data_that), chu_ky_master()
    goc, cd = ban_sao_gd3(tmp)
    rc, out = td("check", goc)
    assert rc == 0, f"check sau chuyển phải 0 LỖI:\n{out[-1500:]}"
    td_ok("phanloai", goc)
    snap_cu = doc_json(goc, "_snapshot.json")
    snap_cu.pop("boq_track", None)  # không kéo sửa tay từ file thật; lệch hàng ở file thật là chuyện riêng của build thật
    snap_cu.pop("file_index", None)
    ghi(os.path.join(goc, "10_TENDER", "_data", "_snapshot.json"), snap_cu)
    out = td_ok("build", goc, "--cdt")
    assert "0 LỖI" in out, out[-800:]
    moi = doc_json(goc, "_snapshot.json")["reg"]["SCOPE"]
    cu = snap_cu["reg"]["SCOPE"]
    doi = [k for k in moi if moi[k]["Ngày cập nhật"] != cu[k]["Ngày cập nhật"]]
    assert not doi, f"{len(doi)} dòng đổi ngày: {doi[:5]}"
    f = glob.glob(os.path.join(goc, "10_TENDER", "03_boq", "SSP_BOQ_TRACK_*.xlsx"))[0]
    wb = openpyxl.load_workbook(f)
    assert "_CODE" in wb.sheetnames
    dv = to = 0
    for sh in ("2. Finishing-L4-17", "2.1 Finishing-L18-20", "3. Furniture-L4-17", "3.1 Furniture-suite-L18-20"):
        ws = wb[sh]
        for d in ws.data_validations.dataValidation:
            if "_CODE!$D" in (d.formula1 or ""):
                dv += sum((r.max_row - r.min_row + 1) * (r.max_col - r.min_col + 1) for r in d.sqref.ranges)
        h = cot_cua(ws, next(i for i in range(1, 25) if any(c.value == "Mã cấp 3" for c in ws[i])))
        to += sum(1 for row in ws.iter_rows(min_col=ws[f"{h['Mã cấp 3']}1"].column, max_col=ws[f"{h['Mã cấp 3']}1"].column) if co_mau(row[0]) and row[0].value != "Mã cấp 3" and row[0].row > 5)
    assert dv == 659, f"droplist {dv} ô, cần 659"
    kq = ket_qua(goc)
    n_co = sum(1 for r in kq.values() if r.get("Cờ phân loại"))
    n_ngoai = sum(1 for k, r in moi.items() if r.get("Cờ phân loại"))
    assert n_ngoai == n_co
    assert sum(1 for r in moi.values() if r.get("Bên thực hiện")) == 659, "659 dòng Bên thực hiện phải lên sheet"
    dash = [[c.value for c in r[:3]] for r in wb["DASHBOARD"].iter_rows()]
    assert next(h for h in dash if h[0] == "Code ID highlight")[1] == f"{n_co} dòng"
    fc = glob.glob(os.path.join(goc, "10_TENDER", "04_out", "SSP_BOQ_*_CDT.xlsx"))[0]
    wc = openpyxl.load_workbook(fc, read_only=True)
    assert not {"_CODE", "SCOPE", "DASHBOARD", "_LINKS"} & set(wc.sheetnames), wc.sheetnames
    xl = mo_excel()
    if xl:
        try:
            excel_mo_khong_loi(xl, f)
            excel_mo_khong_loi(xl, fc)
        finally:
            xl.Quit()
    else:
        print("      BỎ QUA kiểm mở Excel: máy không có Excel COM")
    assert chu_ky_thu_muc(data_that) == truoc, "_data thật đã bị ghi"
    assert chu_ky_master() == truoc_master, "_MASTER thật đã bị ghi"
    print(f"      SOFITEL: {len(moi)} dòng, droplist {dv} ô, tô {to} ô, highlight {n_co}, 0 dòng đổi Ngày cập nhật, check 0 LỖI")


# ---------------------------------------------------------------- GĐ3b
BEN_MAU = {"ds": ["Nhà máy", "NTP đá", "NTP sắt", "NCC giấy", "Owner"], "gop": {"Đá cũ": "NTP đá"},
           "loai": {"Đá": "NTP đá", "Gỗ/Veneer": "Nhà máy"}, "tam": True}


def dung_ben(tmp):
    """Dòng 8, 9: 2 dòng BOQ dùng chung mẫu WC-01 3 thành phần; 10: 1 bên; 11: chữ cũ cần gộp; 12: Loại trừ; 14: chưa có bên."""
    goc, cd, data = dung_boq(tmp)
    ghi(os.path.join(data, "_ben.json"), BEN_MAU)
    ghi(os.path.join(data, "SCOPE.ben.json"), {"rows": [{"Khóa": f"{SH}!10", "Bên thực hiện": "Nhà máy"}, {"Khóa": f"{SH}!11", "Bên thực hiện": "Đá cũ"},
                                                        {"Khóa": f"{SH}!12", "Bên thực hiện": "NTP đá"}]})
    ghi(os.path.join(data, "SCOPE.doichieu-1.json"), {"rows": [{"Khóa": f"{SH}!{i}", "Trạng thái": "Base"} for i in (8, 9, 10, 11, 14)]
                                                      + [{"Khóa": f"{SH}!12", "Trạng thái": "Loại trừ"}]})
    td_ok("build", goc)
    return goc, cd, data


def them_mau(goc):
    import openpyxl
    f = file_track(goc)
    wb = openpyxl.load_workbook(f)
    ws = wb["CAU_TAO"]
    c = cot_cua(ws, 1)
    for i, (k, tp, vl, b) in enumerate([("WC-01#1", "Giấy dán tường", "WC-01", "NCC giấy"), ("WC-01#2", "Khung gỗ", None, "Nhà máy"),
                                        ("WC-01#3", "Khung sắt", "MT-02", "NTP sắt")], 2):
        ws[f"A{i}"], ws[f"{c['Thành phần']}{i}"], ws[f"{c['Mã VL']}{i}"], ws[f"{c['Bên thực hiện']}{i}"] = k, tp, vl, b
    bq = wb[SH]
    cb = cot_cua(bq)
    bq[f"{cb['Mã cấu tạo']}8"] = "WC-01"
    bq[f"{cb['Mã cấu tạo']}9"] = "WC-01"
    wb.save(f)


@kiem("3b", "mau")
def gd3b_sua_mau_mot_lan_ca_hai_dong_doi(tmp):
    import openpyxl
    goc, cd, data = dung_ben(tmp)
    them_mau(goc)
    td_ok("build", goc)
    can = "NCC giấy; Nhà máy; NTP sắt"
    assert load_gt(goc, SH, 8, "Bên thực hiện") == can and load_gt(goc, SH, 9, "Bên thực hiện") == can, load_gt(goc, SH, 8, "Bên thực hiện")
    assert load_gt(goc, SH, 11, "Bên thực hiện") == "NTP đá", "chữ cũ phải gộp theo _ben.json"
    with open(os.path.join(data, "SCOPE.ben.json"), encoding="utf-8") as fh:
        assert "Đá cũ" in fh.read(), "không được ghi đè chữ gốc"
    # Sửa mẫu 1 lần: cả 2 dòng đổi; build lại vẫn giữ.
    f = file_track(goc)
    wb = openpyxl.load_workbook(f)
    ws = wb["CAU_TAO"]
    c = cot_cua(ws, 1)
    i = next(r for r in range(2, 9) if ws[f"A{r}"].value == "WC-01#3")
    ws[f"{c['Bên thực hiện']}{i}"] = "NTP đá"
    wb.save(f)
    td_ok("build", goc)
    td_ok("build", goc)
    can = "NCC giấy; Nhà máy; NTP đá"
    assert load_gt(goc, SH, 8, "Bên thực hiện") == can and load_gt(goc, SH, 9, "Bên thực hiện") == can
    wb = openpyxl.load_workbook(file_track(goc))
    ws = wb["CAU_TAO"]
    assert ws["B2"].value == "WC-01" and ws["A2"].value == "WC-01#1", "cột Mã cấu tạo phải tự có"
    # Sửa Bên ở dòng có mẫu: không tác dụng và bị báo.
    sua_o(goc, SH, 8, "Bên thực hiện", "Owner")
    out = td_ok("build", goc)
    assert load_gt(goc, SH, 8, "Bên thực hiện") == can, "sửa ở BOQ không được thắng mẫu"
    _, ck = td("check", goc)
    assert "không có tác dụng" in ck, ck
    # Xóa dòng mẫu trong xlsx thì mất thành phần đó.
    f = file_track(goc)
    wb = openpyxl.load_workbook(f)
    ws = wb["CAU_TAO"]
    i = next(r for r in range(2, 9) if ws[f"A{r}"].value == "WC-01#2")
    ws.delete_rows(i)
    wb.save(f)
    td_ok("build", goc)
    assert load_gt(goc, SH, 9, "Bên thực hiện") == "NCC giấy; NTP đá", load_gt(goc, SH, 9, "Bên thực hiện")


@kiem("3b", "mau")
def gd3b_phan_viec_va_dashboard(tmp):
    import openpyxl
    goc, cd, data = dung_ben(tmp)
    them_mau(goc)
    td_ok("build", goc, "--cdt")
    wb = openpyxl.load_workbook(file_track(goc))
    assert wb.sheetnames[:3] == ["DASHBOARD", "BOQ_TONGHOP", "PHAN_VIEC"], wb.sheetnames
    pv = [r for r in wb["PHAN_VIEC"].iter_rows(min_row=2, values_only=True)]
    d8 = [(r[0], r[4]) for r in pv if r[1] == f"{SH}!8"]
    assert d8 == [("NCC giấy", "Giấy dán tường"), ("Nhà máy", "Khung gỗ"), ("NTP sắt", "Khung sắt")], d8
    assert [(r[0], r[4]) for r in pv if r[1] == f"{SH}!10"] == [("Nhà máy", "Cả dòng")]
    assert [r[0] for r in pv if r[1] == f"{SH}!14"] == [None], "dòng chưa có bên phải hiện để lọc"
    assert "PHAN_VIEC" not in doc_json(goc, "_snapshot.json")["reg"], "PHAN_VIEC không được vào snapshot"
    hang = [[c.value for c in r[:3]] for r in wb["DASHBOARD"].iter_rows()]
    assert next(h for h in hang if h[0] == "Dòng Base chưa có bên")[1] == 1, "đếm sai dòng Base chưa có bên"
    assert next(h for h in hang if h[0] == "  Danh sách bên")[1] == "TẠM"
    ben = {h[1]: h[2] for h in hang if h[0] == "  Bên thực hiện"}
    assert ben["NCC giấy; Nhà máy; NTP sắt"] == 2, ben
    # Droplist bên, mã cấu tạo; _CODE có cả 2 danh sách.
    bq = wb[SH]
    c = cot_cua(bq)
    dv = {d.formula1: {str(x) for x in d.sqref.ranges} for d in bq.data_validations.dataValidation}
    assert f"{c['Bên thực hiện']}10" in dv[f"=_CODE!$L$2:$L${len(BEN_MAU['ds']) + 1}"], dv
    assert f"{c['Mã cấu tạo']}10" in dv["=_CODE!$N$2:$N$500"], dv
    assert not bq.column_dimensions[c["Mã cấu tạo"]].hidden
    wc = wb["_CODE"]
    assert wc["L2"].value == "Nhà máy" and wc["N2"].value == "WC-01"
    # Bản CĐT không có CAU_TAO, PHAN_VIEC.
    import glob
    fc = glob.glob(os.path.join(goc, "10_TENDER", "04_out", "T_BOQ_*_CDT.xlsx"))[0]
    wc = openpyxl.load_workbook(fc)
    assert not {"CAU_TAO", "PHAN_VIEC"} & set(wc.sheetnames) and "Mã cấu tạo" not in cot_cua(wc[SH])


@kiem("3b", "mau")
def gd3b_co_nhieu_ben(tmp):
    import code_id  # noqa: F401
    goc, cd, data = dung_ben(tmp)
    ghi(os.path.join(data, "MAT.mat.json"), {"rows": [{"Mã VL": "ST-04", "Loại": "Đá"}, {"Mã VL": "WD-01", "Loại": "Gỗ/Veneer"}, {"Mã VL": "WD-02", "Loại": "Gỗ/Veneer"}]})
    dong = doc_json(goc, "SCOPE.boq-tool.json")["rows"]
    theo = {r["Khóa"]: r for r in dong}
    theo[f"{SH}!8"]["Mã VL"] = "ST-04; WD-01"  # 2 mã VL khác bên
    theo[f"{SH}!10"]["Mã VL"] = "WD-01; WD-02"  # 2 mã VL cùng bên: không cờ
    theo[f"{SH}!11"]["Mô tả BOQ"] = "Painting to plywood/MDF, including framework"
    theo[f"{SH}!12"]["Mô tả BOQ"] = "Metal frame, consisting of"  # Loại trừ: không cờ
    ghi(os.path.join(data, "SCOPE.boq-tool.json"), {"rows": dong})
    td_ok("build", goc)
    snap = doc_json(goc, "_snapshot.json")["reg"]["SCOPE"]
    co = {k for k, r in snap.items() if r.get("Cờ bên")}
    assert co == {f"{SH}!8", f"{SH}!11"}, co
    # Đã chọn mẫu thì hết cờ.
    sua_o(goc, SH, 8, "Mã cấu tạo", "CT-09")
    td_ok("build", goc)
    assert not doc_json(goc, "_snapshot.json")["reg"]["SCOPE"][f"{SH}!8"].get("Cờ bên")
    _, ck = td("check", goc)
    assert "'CT-09' chưa có ở sheet CAU_TAO" in ck, ck


@kiem("3b", "mau")
def gd3b_nhap_ben_tu_mat(tmp):
    """Dự án mới: nháp từ Mã VL → Loại → bên, luôn gắn cờ; không có Mã VL thì trống; không đụng ô đã có."""
    goc, cd, data = dung_ben(tmp)
    os.remove(os.path.join(data, "SCOPE.ben.json"))
    ghi(os.path.join(data, "MAT.mat.json"), {"rows": [{"Mã VL": "ST-04", "Loại": "Đá"}]})
    dong = doc_json(goc, "SCOPE.boq-tool.json")["rows"]
    theo = {r["Khóa"]: r for r in dong}
    theo[f"{SH}!8"]["Mã VL"] = "ST-04"
    theo[f"{SH}!9"]["Mã VL"] = "ST-04"
    ghi(os.path.join(data, "SCOPE.boq-tool.json"), {"rows": dong})
    ghi(os.path.join(data, "SCOPE.user.json"), {"rows": [{"Khóa": f"{SH}!9", "Bên thực hiện": "Owner"}]})
    td_ok("ben", goc)
    kq = {r["Khóa"]: r for r in doc_json(goc, "SCOPE.ben-tool.json")["rows"]}
    assert list(kq) == [f"{SH}!8"] and kq[f"{SH}!8"] == {"Khóa": f"{SH}!8", "Bên thực hiện": "NTP đá", "Cờ bên": "Nháp"}, kq
    td_ok("build", goc)
    assert doc_json(goc, "_snapshot.json")["reg"]["SCOPE"][f"{SH}!8"]["Cờ bên"] == "Nháp"
    # User sửa đè nháp: build lại không ghi đè, hết cờ nháp.
    sua_o(goc, SH, 8, "Bên thực hiện", "Nhà máy")
    td_ok("build", goc)
    s8 = doc_json(goc, "_snapshot.json")["reg"]["SCOPE"][f"{SH}!8"]
    assert s8["Bên thực hiện"] == "Nhà máy" and not s8.get("Cờ bên"), s8


def doc_goi(goc, ben):
    import glob
    import openpyxl
    ten = re.sub(r"[^\w. -]+", "_", ben).strip()
    f = glob.glob(os.path.join(goc, "10_TENDER", "04_out", f"T_GOI_{ten}_*.xlsx"))[0]
    wb = openpyxl.load_workbook(f)
    assert wb.sheetnames == ["GOI"], wb.sheetnames
    rows = list(wb["GOI"].iter_rows(values_only=True))
    i = next(j for j, r in enumerate(rows) if r[0] == "Dòng BOQ")
    return f, rows[i], rows[i + 1:]


@kiem("3b", "mau")
def gd3b_goi_chi_co_phan_cua_ben(tmp):
    """Sai ở đây là lộ thông tin ra nhà thầu phụ: kiểm cả XML trong zip, không chỉ ô nhìn thấy."""
    goc, cd, data = dung_ben(tmp)
    them_mau(goc)
    # Mô tả có mã TCQ, dòng có giá trị nội bộ để thử lộ.
    ghi(os.path.join(data, "SCOPE.doichieu-2.json"), {"rows": [{"Khóa": f"{SH}!10", "Mô tả NT – Base": "Cai tu moi (standard, TCQ02-9); LED (TCQ04-10)",
                                                                "Nội dung cuối (VN)": "NOIBO-BIMAT", "Việc còn mở": "NOIBO-BIMAT", "Mã TCQ": "TCQ02-9"}]})
    td_ok("build", goc)
    ky_vong = {"NCC giấy": ("Giấy dán tường", 2), "NTP sắt": ("Khung sắt", 2), "Nhà máy": ("Khung gỗ", 3)}
    tat_ca = {b: td_ok("goi", goc, b) for b in ky_vong}
    for b, (pv, n) in ky_vong.items():
        f, hdr, rows = doc_goi(goc, b)
        assert len(rows) == n, f"{b}: {len(rows)} dòng, cần {n}\n{rows}"
        assert list(hdr) == ["Dòng BOQ", "Item BOQ", "Mô tả", "Phần việc của bên", "Mã VL", "Bản vẽ", "ĐV", "KL BOQ (tham khảo)", "Ghi chú", "ĐV NTP", "KL NTP", "Đơn giá"], hdr
        assert pv in {r[3] for r in rows}, rows
        for r in rows:
            assert r[9] is None and r[10] is None and r[11] is None, "cột của bên nhận phải trống"
        with zipfile.ZipFile(f) as z:
            for x in z.namelist():
                t = z.read(x).decode("utf-8", "replace")
                for cam in ("NOIBO-BIMAT", "TCQ", "LU.AT", "Tên luật", "Mã cấp 3", "Code ID", "Trạng thái", "_LINKS", "hyperlink", "10_TENDER"):
                    assert cam not in t, f"file {b}, {x} có '{cam}'"
                for khac in set(ky_vong) - {b}:
                    assert khac not in t, f"file {b} có tên bên khác '{khac}'"
    _, _, r = doc_goi(goc, "Nhà máy")
    d10 = next(x for x in r if x[0] == f"{SH}!10")
    assert d10[2] == "Cai tu moi (standard); LED" and d10[3] == "Cả dòng", d10
    # Loại trừ không vào; bên không có dòng thì báo.
    td_ok("goi", goc, "NTP đá")
    _, _, r = doc_goi(goc, "NTP đá")
    assert {x[0] for x in r} == {f"{SH}!11"}, "dòng Loại trừ không được gửi"
    rc, out = td("goi", goc, "Bên lạ")
    assert rc != 0 and "Nhà máy" in out, out
    # Máy soát phải bắt thật: đối chứng bằng cách nhét Code ID vào Mã VL.
    ghi(os.path.join(data, "SCOPE.doichieu-3.json"), {"rows": [{"Khóa": f"{SH}!14", "Mã VL": "LU.AT"}]})
    ghi(os.path.join(data, "SCOPE.ben.json"), {"rows": [{"Khóa": f"{SH}!14", "Bên thực hiện": "Owner"}]})
    rc, out = td("goi", goc, "Owner")
    assert rc != 0 and "Code ID" in out, f"máy soát không bắt:\n{out}"
    assert not [x for x in os.listdir(os.path.join(goc, "10_TENDER", "04_out")) if "GOI_Owner" in x], "file lỗi phải bị xóa"


@kiem("3b", "mau")
def gd3b_goi_ve_cho_va_nhieu_ben_khong_mau(tmp):
    goc, cd, data = dung_ben(tmp)
    ghi(os.path.join(data, "SCOPE.doichieu-1.json"), {"rows": [{"Khóa": f"{SH}!8", "Trạng thái": "VE"}, {"Khóa": f"{SH}!9", "Trạng thái": "Chờ"},
                                                               {"Khóa": f"{SH}!10", "Trạng thái": "Omit"}, {"Khóa": f"{SH}!11", "Trạng thái": "Base"}]})
    ghi(os.path.join(data, "SCOPE.ben.json"), {"rows": [{"Khóa": f"{SH}!{i}", "Bên thực hiện": "Nhà máy; NTP đá"} for i in (8, 9, 10, 11)]})
    td_ok("build", goc)
    td_ok("goi", goc, "NTP đá")
    _, _, r = doc_goi(goc, "NTP đá")
    assert {x[0]: x[8] for x in r} == {f"{SH}!8": "VE", f"{SH}!9": "Chờ xác nhận", f"{SH}!11": None}, r
    assert all(x[3] == "Một phần của dòng, xem mô tả" for x in r), r


@kiem("3b", "mau")
def gd3b_excel_mo_duoc_va_droplist_ben(tmp):
    goc, cd, data = dung_ben(tmp)
    them_mau(goc)
    td_ok("build", goc)
    td_ok("goi", goc, "Nhà máy")
    xl = mo_excel()
    if not xl:
        print("      BỎ QUA: máy không có Excel COM")
        return
    try:
        excel_mo_khong_loi(xl, file_track(goc))
        excel_mo_khong_loi(xl, doc_goi(goc, "Nhà máy")[0])
        wb = xl.Workbooks.Open(file_track(goc))
        ws = wb.Worksheets(SH)
        hdr = {ws.Cells(3, j).Value: j for j in range(1, 60) if ws.Cells(3, j).Value}
        assert ws.Cells(10, hdr["Bên thực hiện"]).Validation.Type == 3
        assert ws.Cells(10, hdr["Mã cấu tạo"]).Validation.Type == 3
        wb.Close(False)
    finally:
        xl.Quit()


@kiem("3b", "sofitel")
def gd3b_sofitel_danh_sach_tam_va_goi(tmp):
    """Danh sách tạm gộp hết chữ cũ; goi trên dữ liệu thật qua máy soát; chữ gốc không đổi."""
    data_that = os.path.join(GOC_SOFITEL, "10_TENDER", "_data")
    truoc, truoc_master = chu_ky_thu_muc(data_that), chu_ky_master()
    goc, cd = ban_sao_gd3(tmp, nho=True)
    snap = doc_json(goc, "_snapshot.json")
    snap.pop("boq_track", None)
    snap.pop("file_index", None)
    ghi(os.path.join(goc, "10_TENDER", "_data", "_snapshot.json"), snap)
    out = td_ok("build", goc)
    assert "0 LỖI, 1 XEM" in out, out[-600:]  # 1 XEM duy nhất: nhắc chưa đọc sâu (GĐ7)
    assert "XEM  Chưa đọc sâu" in td("check", goc)[1]
    moi = doc_json(goc, "_snapshot.json")["reg"]["SCOPE"]
    ds = set(doc_json(goc, "_ben.json")["ds"])
    la = {b for r in moi.values() for b in str(r.get("Bên thực hiện") or "").split("; ") if b and b not in ds}
    assert not la, f"bên ngoài danh sách: {la}"
    so_ben = sum(1 for r in moi.values() if r.get("Bên thực hiện"))
    assert so_ben == 659, so_ben
    tong = 0
    co = [b for b in sorted(ds) if not td("goi", goc, b)[0]]
    assert "NTP đá" in co and "Nhà máy" in co, co
    for b in co:
        _, _, r = doc_goi_du_an(goc, b)
        tong += len(r)
    n_co = sum(1 for r in moi.values() if "Nhiều bên?" in str(r.get("Cờ bên") or ""))
    assert chu_ky_thu_muc(data_that) == truoc, "_data thật đã bị ghi"
    assert chu_ky_master() == truoc_master, "_MASTER thật đã bị ghi"
    print(f"      SOFITEL: {len(ds)} bên tạm, {so_ben} dòng có bên, {len(co)} file goi = {tong} dòng, {n_co} dòng cờ nhiều bên; máy soát đạt cả {len(co)} file")


def doc_goi_du_an(goc, ben):
    import glob
    import openpyxl
    ten = re.sub(r"[^\w. -]+", "_", ben).strip()
    f = glob.glob(os.path.join(goc, "10_TENDER", "04_out", f"*_GOI_{ten}_*.xlsx"))[0]
    rows = list(openpyxl.load_workbook(f)["GOI"].iter_rows(values_only=True))
    i = next(j for j, r in enumerate(rows) if r[0] == "Dòng BOQ")
    return f, rows[i], rows[i + 1:]


# ---------------------------------------------------------------- GĐ4
TRANG_FFE_51 = "SPECIFICATION\nArea:\nStandard King\nItem:\n51 - 500B\nDate:\nFabric. Ghi chu kem PT-01 va 51 - 501\nLondon Postcode: SW10 0XE\nTel 44 - 207"


def dung_xh(tmp):
    """Dự án giả có đủ: FF&E AREA 51, IDD Area 51 (cùng số, khác khu), Schedule, thảm, TCQ, MAT."""
    goc, cd, data = dung_boq(tmp)
    inp = os.path.join(goc, "hoso")
    for rel in ("FFE/AREA 51 cu.pdf", "FFE/AREA 51 moi.pdf", "Sch/Finishes.pdf", "IDD/Area 51 - Lift Lobby/ID-LL-51-101.pdf", "TCQ/tcq.pdf"):
        tao_file(inp, rel)
    td_ok("kiemke", goc)
    fid = {r["Đường dẫn"]: r["ID"] for r in doc_index(goc)}
    f_cu = ghi_cache(goc, "FFE/AREA 51 cu.pdf", [TRANG_FFE_51, "MATERIAL REFERENCE\nITEM\n51 - 500B\nDesign No: X", "Image (s) provided for design intent\n51 - 500B"])
    f_moi = ghi_cache(goc, "FFE/AREA 51 moi.pdf", ["SPECIFICATION\nItem:\n51 - 500B\nRev moi", "ITEM SCHEDULE\n51 - 500B\n51 - 600\n52 - 500.1"])
    f_sch = ghi_cache(goc, "Sch/Finishes.pdf", ["DRAWING REFERENCE: ST-01\nMarble", "DRAWING REFERENCE:\nBasin\nDURAVIT\nSW-05 ghi cuoi trang", "Room schedule Standard Twin ST-01 90 keys"])
    f_idd = ghi_cache(goc, "IDD/Area 51 - Lift Lobby/ID-LL-51-101.pdf", ["ban ve khong co ma"])
    ghi_cache(goc, "TCQ/tcq.pdf", ["51 - 500B trong ban PDF TCQ"])
    idx = doc_json(goc, "FILE_INDEX.kiemke-tool.json")
    for r in idx["rows"]:
        r["Ngày issue"] = {f_cu: "2026-06-05", f_moi: "2026-10-19", f_sch: "2026-06-23"}.get(r["ID"], r.get("Ngày issue", "2026-01-01"))
        if r["ID"] == fid["TCQ/tcq.pdf"]:
            r["Vai trò"] = "Làm rõ"
        if r["ID"] == f_idd:
            r["Số BV"] = "ID-LL-51-101"
    ghi(os.path.join(data, "FILE_INDEX.kiemke-tool.json"), idx)
    ghi(os.path.join(data, "DWG.dwg-tool.json"), {"rows": [{"Số BV": "ID-LL-51-101", "Khu (thư mục)": "Area 51 - Lift Lobby", "File PDF": [["ID-LL-51-101 PDF", f_idd]], "Trạng thái": "Hiệu lực"}]})
    ghi(os.path.join(data, "KHU.dwg.json"), {"rows": [
        {"Khu": "Area 51 - Lift Lobby", "Bộ hồ sơ": "IDD", "Mã phòng": "Sảnh thang L4"},
        {"Khu": "FF&E AREA 51 (cu)", "Bộ hồ sơ": "FF&E", "Mã phòng": "SK-01; ST-01", "Nguồn": [["FF&E 51", f_cu, 1]]},
        {"Khu": "FF&E AREA 51 (moi)", "Bộ hồ sơ": "FF&E", "Mã phòng": "SK-01; ST-01", "Nguồn": [["FF&E 51 moi", f_moi, 1]]},
        {"Khu": "AREA51 tham", "Bộ hồ sơ": "Thảm", "Mã phòng": "SK-01; ST-01", "Nguồn": [["dan FF&E lam can cu", f_cu, 1]]},
        {"Khu": "Schedules", "Bộ hồ sơ": "Schedule", "Mã phòng": "Toàn gói", "Nguồn": [["Finishes", f_sch, 1]]}]})
    ghi(os.path.join(data, "MAT.mat.json"), {"rows": [
        {"Mã VL": "PT-01", "Mô tả": "Son", "Trạng thái cuối": "Theo spec", "Nguồn spec": ["Finishes PT-01", f_sch, 1]},
        {"Mã VL": "SW-10", "Mô tả": "Lavabo", "Trạng thái cuối": "Theo spec"}, {"Mã VL": "ST-01", "Mô tả": "Da", "Trạng thái cuối": "Theo spec"}]})
    ghi(os.path.join(data, "_boq_map.json"), dict(doc_json(goc, "_boq_map.json"), ma_phong=["SK-01", "ST-01"]))
    ghi(os.path.join(data, "SCOPE.boq.json"), {"rows": [
        {"Khóa": f"{SH}!8", "Mã phòng": "SK-01:2 | CR-09:1"},
        {"Khóa": f"{SH}!9", "Mã phòng": "ST-01:3"}]})
    ghi(os.path.join(data, "SCOPE.banve-1.json"), {"rows": [
        {"Khóa": f"{SH}!8", "Mã spec/FF&E": "51-500B", "Bản vẽ hiệu lực": [["ID-LL-51-101 p1", f_idd, 1]]},
        {"Khóa": f"{SH}!9", "Mã VL": "PT-01; ST-01"}]})
    td_ok("area", goc)
    td_ok("xuathien", goc)
    return goc, data, dict(cu=f_cu, moi=f_moi, sch=f_sch, idd=f_idd, tcq=fid["TCQ/tcq.pdf"])


@kiem(4, "mau")
def gd4_ma_con_khong_tinh_vao_ma_cha(tmp):
    from scan_core import ma_chuan, regex_ma, tach_ma
    assert ma_chuan("52 - 500.1") == "52-500.1"
    assert not regex_ma("52-500").search("52 - 500.1"), "mã con bị tính vào mã cha"
    assert regex_ma("52-500").search("52 - 500 Sofa"), "mã cha phải khớp"
    assert regex_ma("52-500.1").search("x 52 - 500.1 y") and not regex_ma("52-500.1").search("52-500.2")
    d = {x[0]: x[3] for x in tach_ma("51 - 500B, ST-01, GL 02, SW10 0XE, 52 - 500.1")}
    assert d == {"51-500B": "ffe", "ST-01": "gach", "GL-02": "cach", "SW-10": "lien", "52-500.1": "ffe"}, d


@kiem(4, "mau")
def gd4_area_khong_noi_khac_bo_ho_so(tmp):
    """IDD Area 51 = sảnh thang không được lẫn vào tiền tố 51 của bộ FF&E."""
    goc, data, f = dung_xh(tmp)
    a = {r["Tiền tố"]: r for r in doc_json(goc, "AREA.area-tool.json")["rows"]}
    assert set(a) == {"51"}, a
    assert a["51"]["Mã phòng"] == "SK-01; ST-01", a["51"]
    assert "Sảnh" not in a["51"]["Mã phòng"] and "IDD" not in a["51"]["Bộ hồ sơ"]
    v = {r["Khóa"]: r for r in doc_json(goc, "VL_XUATHIEN.xuathien-tool.json")["rows"]}
    bv = v[f"51-500B|{f['idd']}|1"]
    assert bv["Bộ hồ sơ"] == "IDD" and bv["Mã phòng"] == "Sảnh thang L4", bv
    tr = v[f"51-500B|{f['cu']}|1"]
    assert tr["Bộ hồ sơ"] == "FF&E" and "Sảnh" not in tr["Mã phòng"], tr


@kiem(4, "mau")
def gd4_bay_st01_ma_da_va_ma_phong(tmp):
    goc, data, f = dung_xh(tmp)
    v = {r["Khóa"]: r for r in doc_json(goc, "VL_XUATHIEN.xuathien-tool.json")["rows"]}
    da = v[f"ST-01|{f['sch']}|1"]
    assert da["Loại trang"] == "Định nghĩa" and da["Mã phòng"] == "Toàn gói", da
    assert f"ST-01|{f['sch']}|3" not in v, "trang room schedule: ST-01 là mã phòng, không được ghi là mã đá"
    # chiều ngược: mã phòng trong tập phòng của tiền tố là phòng thật, không phải vật liệu
    assert "ST-01" in doc_json(goc, "AREA.area-tool.json")["rows"][0]["Mã phòng"]
    assert all(r["Mã VL"] != "SK-01" for r in v.values()), "mã phòng SK-01 bị ghi thành mã VL"


@kiem(4, "mau")
def gd4_so_khong_co_dong_khong_nguon_khong_bat_nham(tmp):
    goc, data, f = dung_xh(tmp)
    rows = doc_json(goc, "VL_XUATHIEN.xuathien-tool.json")["rows"]
    assert rows and all(r.get("File") and r["File"][1] for r in rows), "có dòng không nguồn"
    ma = {r["Mã VL"] for r in rows}
    v = {r["Khóa"]: r for r in rows}
    assert f"SW-10|{f['cu']}|1" not in v, "SW10 0XE là mã bưu điện, không được ghi"
    assert "44-207" not in ma, "số điện thoại bị nhận là mã"
    assert not any(r["File"][1] == f["tcq"] for r in rows), "bản PDF TCQ không dùng, TCQ đọc từ TCQ_LOG"
    assert "52-500.1" in ma and "52-500" not in ma, ma
    assert v[f"51-500B|{f['idd']}|1"]["Cờ"].startswith("Qua dòng BOQ"), "bản vẽ qua dòng BOQ phải có cờ"
    # mã trên trang spec nhưng không phải mã của trang: Nhắc tới, không phải Định nghĩa
    assert v[f"PT-01|{f['cu']}|1"]["Loại trang"] == "Nhắc tới"
    assert v[f"51-500B|{f['cu']}|3"]["Loại trang"] == "Ảnh"
    assert v[f"SW-05|{f['sch']}|2"]["Loại trang"] == "Định nghĩa", "trang DR có đúng 1 mã nằm chỗ khác"


@kiem(4, "mau")
def gd4_lech_area_va_hieu_luc_theo_tung_ma(tmp):
    goc, data, f = dung_xh(tmp)
    v = {r["Khóa"]: r for r in doc_json(goc, "VL_XUATHIEN.xuathien-tool.json")["rows"]}
    assert v[f"51-500B|{f['moi']}|1"]["Hiệu lực"] == "Mới nhất"
    assert v[f"51-500B|{f['cu']}|1"]["Hiệu lực"] == "Bản cũ"
    assert v[f"51-500B|{f['cu']}|2"]["Hiệu lực"] == "Bản cũ", "trang MATERIAL REFERENCE của file cũ"
    assert v[f"51-500B|BOQ|{SH}!8"]["Cờ"] == "Lệch Area: CR-09", v[f"51-500B|BOQ|{SH}!8"]


@kiem(4, "mau")
def gd4_link_spec_va_sua_area_qua_build(tmp):
    import glob
    import openpyxl
    goc, data, f = dung_xh(tmp)
    out = td_ok("build", goc)
    assert "VL_XUATHIEN" in out
    fn = file_track(goc)
    wb = openpyxl.load_workbook(fn)
    assert {"AREA", "VL_XUATHIEN"} <= set(wb.sheetnames), wb.sheetnames
    ws = wb[SH]
    h = cot_cua(ws)
    o8, o9 = f"{SH}!{h['Link vật liệu']}8", f"{SH}!{h['Link vật liệu']}9"
    dong = [r for r in wb["_LINKS"].iter_rows(min_row=2, values_only=True)]
    d8 = [r for r in dong if r[0] == o8]
    d9 = [r for r in dong if r[0] == o9]
    assert d8 and all(r[5] == 1 and "AREA 51 moi" in r[4] for r in d8), f"dòng 8 phải mở trang mới nhất: {d8}"
    # PT-01 và ST-01 cùng ở trang 1 của Finishes: 1 trang 1 link, nhãn theo mã đầu
    assert len(d9) == 1 and d9[0][5] == 1 and "Finishes" in d9[0][4] and d9[0][3].startswith("PT-01"), f"MAT Nguồn spec phải thắng: {d9}"
    assert not ws[f"{h['Link vật liệu']}7"].value
    # sổ VL_XUATHIEN không vào snapshot: sửa tay không thành user.json
    snap = doc_json(goc, "_snapshot.json")
    assert "VL_XUATHIEN" not in snap["reg"]
    ngay = {k: r["Ngày cập nhật"] for k, r in snap["reg"]["SCOPE"].items()}
    # sửa Area ở sheet giữ qua build, kể cả khi chạy lại area
    wa = wb["AREA"]
    hd = [c.value for c in wa[1]]
    wa.cell(row=2, column=hd.index("Mã phòng") + 1, value="SK-01")
    wb.save(fn)
    td_ok("build", goc, "--cdt")
    a = {r["Tiền tố"]: r for r in doc_json(goc, "AREA.user.json")["rows"]}
    assert a["51"]["Mã phòng"] == "SK-01", a
    td_ok("area", goc)
    wb2 = openpyxl.load_workbook(file_track(goc))
    ga = {r[0]: r[hd.index("Mã phòng")] for r in wb2["AREA"].iter_rows(min_row=2, values_only=True)}
    assert ga["51"] == "SK-01", ga
    moi = doc_json(goc, "_snapshot.json")["reg"]["SCOPE"]
    assert all(moi[k]["Ngày cập nhật"] == ngay[k] for k in ngay), "Link vật liệu không được làm đổi Ngày cập nhật"
    wc = openpyxl.load_workbook(glob.glob(os.path.join(goc, "10_TENDER", "04_out", "*_CDT.xlsx"))[0])
    assert all(c.value != "Link vật liệu" for row in wc[SH].iter_rows() for c in row), "bản CĐT lộ Link vật liệu"
    assert not {"AREA", "VL_XUATHIEN"} & set(wc.sheetnames)


@kiem(4, "mau")
def gd4_hang_khong_gian(tmp):
    """Cột thêm vào sheet BOQ không wrap (wrap làm hàng của CĐT tự giãn); sheet của tool cao cố định, kể cả bản CĐT."""
    import glob
    import openpyxl
    goc, data, f = dung_xh(tmp)
    td_ok("build", goc, "--cdt")
    wb = openpyxl.load_workbook(file_track(goc))
    ws = wb[SH]
    h = cot_cua(ws)
    for c, l in h.items():
        if c in ("Mô tả NT – Base", "Mã cấp 3", "Bên thực hiện", "Bản vẽ hiệu lực", "Link vật liệu"):
            assert not ws[f"{l}8"].alignment.wrap_text, f"cột {c} đang wrap"
    assert ws.row_dimensions[8].height is None, "hàng BOQ bị đặt chiều cao"
    for sh in ("SCOPE", "BOQ_TONGHOP", "VL_XUATHIEN", "MAT"):
        assert wb[sh].row_dimensions[2].height == 15, f"{sh}: {wb[sh].row_dimensions[2].height}"
    wc = openpyxl.load_workbook(glob.glob(os.path.join(goc, "10_TENDER", "04_out", "*_CDT.xlsx"))[0])
    assert not any(c.alignment.wrap_text for row in wc[SH].iter_rows(min_row=8) for c in row if c.value is not None and c.column > 6)


def o_co_link(ws):
    """Sau khi nạp file, ws._hyperlinks rỗng; link nằm ở từng ô."""
    return [c for row in ws.iter_rows() for c in row if c.hyperlink]


def khong_link_toi_sheet_an(wb, ten_file):
    """Link tới sheet ẩn không nhảy và không báo gì: cả hyperlink thường lẫn dòng _LINKS trỏ trong chính file. Đếm để phép kiểm không rỗng."""
    an = {s for s in wb.sheetnames if wb[s].sheet_state != "visible"}
    n = 0
    for ws in wb.worksheets:
        for c in o_co_link(ws):
            l = c.hyperlink
            dich = l.location or (l.target[1:] if l.target and l.target.startswith("#") else None)
            if dich:
                n += 1
                assert dich.split("!")[0].strip("'") not in an, f"{ws.title}!{c.coordinate} link tới sheet ẩn: {dich}"
    for r in wb["_LINKS"].iter_rows(min_row=2, values_only=True):
        if r[4] == ten_file and r[6]:
            n += 1
            assert str(r[6]).split("!")[0].strip("'") not in an, f"_LINKS trỏ sheet ẩn: {r}"
    assert n and any(o_co_link(ws) for ws in wb.worksheets), "không có link nào trong file, phép kiểm rỗng"
    return an


@kiem(4, "mau")
def gd4_sheet_an_va_nhe_file(tmp):
    import openpyxl
    goc, data, f = dung_xh(tmp)
    td_ok("build", goc)
    wb = openpyxl.load_workbook(file_track(goc))
    an = khong_link_toi_sheet_an(wb, os.path.basename(file_track(goc)))
    assert an == {"SCOPE", "DWG", "KHU", "AREA", "VL_XUATHIEN", "_LINKS", "_CODE", "CAU_TAO", "PHAN_VIEC"}, an
    assert wb.active.title == "DASHBOARD"
    assert {"DASHBOARD", "BOQ_TONGHOP", "MAT", "TCQ_LOG", "VIEC_MO", SH} <= {s for s in wb.sheetnames if s not in an}
    for sh in ("SCOPE", "DWG", "KHU", "AREA", "VL_XUATHIEN", "_LINKS"):
        assert not o_co_link(wb[sh]), f"{sh} còn hyperlink"
    assert wb["_LINKS"].max_column == 8, wb["_LINKS"].max_column  # A:G + H = BASE_DIR, không có cột mở dự phòng
    assert wb["_LINKS"]["H1"].value == "BASE_DIR" and os.path.isabs(wb["_LINKS"]["H2"].value), wb["_LINKS"]["H2"].value
    hd = [c.value for c in wb["VL_XUATHIEN"][1]]
    assert not {"Khóa", "Dòng BOQ", "Chữ gốc"} & set(hd) and "Mã VL" in hd, hd
    r0 = doc_json(goc, "VL_XUATHIEN.xuathien-tool.json")["rows"][0]
    assert "Khóa" in r0 and "File" in r0, "JSON phải giữ đủ"
    assert any(str(x[0]).startswith(SH) for x in wb["_LINKS"].iter_rows(min_row=2, values_only=True)), "link ở sheet BOQ phải còn"
    dash = {r[0] for r in wb["DASHBOARD"].iter_rows(values_only=True)}
    assert "SHEET ẨN" in dash and "  SCOPE" in dash
    # có mẫu cấu tạo: CAU_TAO và PHAN_VIEC hiện lại; sửa ở sheet ẩn vẫn được kéo vào
    w2 = wb["SCOPE"]
    h = [c.value for c in w2[1]]
    ghi(os.path.join(data, "CAU_TAO.user.json"), {"rows": [{"Khóa mẫu": "CT-01#1", "Thành phần": "Khung", "Bên thực hiện": "Nhà máy"}]})
    hang = next(i for i, r in enumerate(w2.iter_rows(min_row=2, values_only=True), 2) if r[0] == f"{SH}!8")
    w2.cell(row=hang, column=h.index("Mô tả NT – Base") + 1, value="Sua o sheet an")
    wb.save(file_track(goc))
    td_ok("build", goc)
    wb = openpyxl.load_workbook(file_track(goc))
    assert wb["CAU_TAO"].sheet_state == "visible" and wb["PHAN_VIEC"].sheet_state == "visible"
    assert wb["SCOPE"].sheet_state == "hidden"
    u = {r["Khóa"]: r for r in doc_json(goc, "SCOPE.user.json")["rows"]}
    assert u[f"{SH}!8"]["Mô tả NT – Base"] == "Sua o sheet an", "sửa ở sheet ẩn bị mất"


def trang_cache(goc, fid, pg):
    return doc_json(goc, os.path.join("_text", fid + ".json"))["pages"][pg - 1]["text"]


@kiem(4, "sofitel")
def gd4_sofitel_so_xuat_hien_va_link_spec(tmp):
    """Plan GĐ4: không dòng không nguồn; bẫy ST-01; không nối Area khác bộ hồ sơ; Link spec mở đúng trang (trang đích có chữ mã)."""
    import glob
    import openpyxl
    from scan_core import regex_ma
    data_that = os.path.join(GOC_SOFITEL, "10_TENDER", "_data")
    truoc = chu_ky_thu_muc(data_that)
    goc, cd = ban_sao_gd3(tmp, nho=True)
    snap = doc_json(goc, "_snapshot.json")
    cu = snap["reg"]["SCOPE"]
    snap.pop("boq_track", None)
    snap.pop("file_index", None)
    ghi(os.path.join(goc, "10_TENDER", "_data", "_snapshot.json"), snap)
    out = td_ok("build", goc, "--cdt")
    assert "0 LỖI, 1 XEM" in out, out[-800:]  # 1 XEM duy nhất: nhắc chưa đọc sâu (GĐ7)
    assert "XEM  Chưa đọc sâu" in td("check", goc)[1]
    rows = doc_json(goc, "VL_XUATHIEN.xuathien-tool.json")["rows"]
    assert all(r.get("File") and r["File"][1] for r in rows), "có dòng không nguồn"
    v = {r["Khóa"]: r for r in rows}
    # ST-01: F0003 p99 là Room schedule (mã phòng), F0042 p10 là trang đá
    assert "ST-01|F0003|99" not in v, "Room schedule bị ghi thành mã đá"
    assert v["ST-01|F0042|10"]["Loại trang"] == "Định nghĩa" and "ST-01" not in v["ST-01|F0042|10"]["Mã phòng"].split("; ")
    assert "ST-01|F0003|95" in v
    area = {r["Tiền tố"]: r for r in doc_json(goc, "AREA.area-tool.json")["rows"]}
    assert "Sảnh" not in area["51"]["Mã phòng"] and "IDD" not in area["51"]["Bộ hồ sơ"]
    assert area["51"]["Mã phòng"].split("; ") == ["SK-01", "SK-02", "ST-01", "CR-01A"], area["51"]
    dn51 = [r for r in rows if r["Mã VL"] == "51-500B" and r["Nguồn"] == "Spec"]
    assert dn51 and all("Sảnh" not in r.get("Mã phòng", "") for r in dn51), dn51
    assert not any(r["Mã VL"].startswith(("SW-10|", "ST-09")) for r in rows if r.get("Chữ gốc", "").find("0XE") >= 0)
    # 51-500B đủ 7 trang gốc của GĐ1: mọi trang spec có mã
    trang = {(r["File"][1], r["Trang"]) for r in rows if r["Mã VL"] == "51-500B" and r["Nguồn"] == "Spec"}
    assert {("F0046", 9), ("F0046", 66), ("F0046", 67), ("F1167", 3)} <= trang, trang
    # Link spec mở đúng trang
    f = glob.glob(os.path.join(goc, "10_TENDER", "03_boq", "SSP_BOQ_TRACK_*.xlsx"))[0]
    moi = doc_json(goc, "_snapshot.json")["reg"]["SCOPE"]
    doi = [k for k in moi if moi[k]["Ngày cập nhật"] != cu[k]["Ngày cập nhật"]]
    assert not doi, f"{len(doi)} dòng đổi ngày: {doi[:5]}"
    import importlib.util
    n_link = n_trang = 0
    sai = []
    sp = importlib.util.spec_from_file_location("td_mod", TD)
    td_mod = importlib.util.module_from_spec(sp)
    sp.loader.exec_module(td_mod)
    data = td_mod.merge(td_mod.P(goc))[0]
    td_mod.gan_link_vat_lieu(data)
    co_ma = [r for r in data["SCOPE"].values() if td_mod.ma_cua_dong(r, data["AREA"])]
    for r in co_ma:
        for l in r.get("Link vật liệu") or []:
            n_link += 1
            ma = l[0].split(" · ")[0]
            if " · " not in l[0]:  # trang tập FF&E chuyển từ Bản vẽ hiệu lực, nhãn do bước banve đặt, không phải mã
                continue
            if len(l) > 2 and l[2] and os.path.exists(os.path.join(goc, "10_TENDER", "_data", "_text", l[1] + ".json")):
                n_trang += 1
                if not regex_ma(ma).search(trang_cache(goc, l[1], int(l[2]))):
                    sai.append((r["Khóa"], l))
    assert not sai, f"{len(sai)} link spec trỏ trang không có mã: {sai[:5]}"
    assert n_trang > 500, f"chỉ kiểm {n_trang} link, không đủ mẫu"
    trong = [r["Khóa"] for r in co_ma if not r.get("Link vật liệu")]
    # các link _LINKS của cột Link spec trong sheet BOQ: file đích tồn tại, trang đúng
    wb = openpyxl.load_workbook(f, read_only=True)
    assert {"SCOPE", "VL_XUATHIEN", "_LINKS", "_CODE"} <= {s for s in wb.sheetnames if wb[s].sheet_state == "hidden"}
    wb_day = openpyxl.load_workbook(f)
    khong_link_toi_sheet_an(wb_day, os.path.basename(f))
    wb_day.close()
    lk_dong = [r for r in wb["_LINKS"].iter_rows(min_row=2, values_only=True) if r[3] and " · " in str(r[3])]
    thieu = [r[4] for r in lk_dong[:400] if r[4] and not os.path.exists(os.path.join(os.path.dirname(f), r[4]))]
    assert not thieu, f"{len(thieu)} file đích không có: {thieu[:3]}"
    lech = {}
    xl = mo_excel()
    if xl:
        try:
            excel_mo_khong_loi(xl, f)
            goc_cfg = doc_json(goc, "_cauhinh.json")
            a = xl.Workbooks.Open(os.path.join(goc_cfg["input"], goc_cfg["boq"]), 0, True)
            fc = glob.glob(os.path.join(goc, "10_TENDER", "04_out", "SSP_BOQ_*_CDT.xlsx"))[0]
            for ff in (f, fc):
                b = xl.Workbooks.Open(ff, 0, True)
                for ws in a.Worksheets:
                    n = ws.UsedRange.Row + ws.UsedRange.Rows.Count
                    sb = b.Worksheets(ws.Name)
                    d = sum(1 for i in range(1, n + 1) if abs(ws.Rows(i).RowHeight - sb.Rows(i).RowHeight) > 0.5)
                    if d:
                        lech[f"{os.path.basename(ff)[:12]} {ws.Name}"] = d
                b.Close(False)
            a.Close(False)
        finally:
            xl.Quit()
    assert not lech, f"hàng BOQ khác chiều cao so với file gốc: {lech}"
    assert chu_ky_thu_muc(data_that) == truoc, "_data thật đã bị ghi"
    print(f"      SOFITEL: hàng BOQ giữ đúng chiều cao gốc; VL_XUATHIEN {len(rows)} dòng, {n_link} link spec, kiểm trang {n_trang}/{n_link} đúng, {len(trong)}/{len(co_ma)} dòng có mã chưa có link spec")


# ---------------------------------------------------------------- GĐ5: DMVT
def nap_dmvt():
    tool = os.path.join(ROOT, "SKILL", "10-tender", "tool")
    if tool not in sys.path:
        sys.path.insert(0, tool)
    import dmvt
    import dmvt_xlsx
    return dmvt, dmvt_xlsx


def res_mau():
    return {"AREA": {"51": {"Mã phòng": "SK-01; SK-02"}, "52": {"Mã phòng": "GK-01"}},
            "MAT": {"WD-05": {"Trạng thái cuối": "Omit", "Nội dung cuối (VN)": "WD-05 bỏ (TCQ9-9)"},
                    "ST-07": {"Trạng thái cuối": "Đổi theo TCQ", "Nội dung cuối (VN)": "Đổi mẫu (TCQ9-8)"},
                    "GL-03": {"Trạng thái cuối": "VE", "Nội dung cuối (VN)": "Dùng acrylic"},
                    "PT-01": {"Trạng thái cuối": "Theo spec"}, "MR-05": {"Trạng thái cuối": "Không thấy spec", "Mô tả": "Kính gân"}},
            "SCOPE": {"S!1": {"Mã VL": "PT-01", "Mã phòng": "SK-01:2 | GK-01:1"}, "S!2": {"Mã VL": "WD-05", "Mã phòng": "SK-02:1"}},
            "TCQ_LOG": {"TCQ9-1": {"Mã VL": "51-500A", "Bị thay bởi": ""}, "TCQ9-2": {"Mã VL": "51-500B", "Bị thay bởi": "TCQ9-3"}, "TCQ9-3": {"Mã VL": "", "Bị thay bởi": ""}}}


def nguon_dr(ma, mo_ta="Vật liệu mẫu"):
    return {"loai": "DR", "fid": "F1", "trang": 1, "ngay": "2026-01-01", "bo": "FINISHES", "mo_ta": mo_ta, "ref": ["Mẫu A"], "finish": ["Mờ"], "ncc": "NCC A", "vi_tri": "As shown", "note": ""}


@kiem(5, "mau")
def gd5_ap_trang_thai_mat(tmp):
    """Mã đã Omit hoặc đã đổi không được hiện như spec gốc; FF&E chưa có ở MAT có cờ, không suy (plan mục 5, 8a)."""
    dmvt, _ = nap_dmvt()
    res = res_mau()
    moi = {m: nguon_dr(m) for m in ("WD-05", "ST-07", "GL-03", "PT-01")}
    moi["51-500A"] = {"loai": "MR", "fid": "F2", "trang": 1, "ngay": "2026-01-01", "bo": "FF&E", "tieu_de": "Sofa - Fabric", "kv": [["Design No", "Mau"], ["Colour", "1"]]}
    moi["51-501A"] = {"loai": "MR", "fid": "F2", "trang": 2, "ngay": "2026-01-01", "bo": "FF&E", "tieu_de": "Stool - OMITTED", "kv": [["Design No", "Da"], ["Colour", "2"]]}
    moi["51-500B"] = {"loai": "MR", "fid": "F2", "trang": 3, "ngay": "2026-01-01", "bo": "FF&E", "tieu_de": "Sofa - Cushion", "kv": [["Design No", "X"], ["Colour", "3"]]}
    d = lambda m: dmvt.viet_dong([m], moi, res, {}, [])
    x = d("WD-05")
    assert x["Omit"] and "Omit" in x["Cờ"] and "OMITTED" in x["Remarks"] and x["Material"], x
    x = d("ST-07")
    assert not x["Omit"] and "Đổi theo TCQ" in x["Cờ"] and "Đổi mẫu" in x["Remarks"] and "Mẫu A" in x["Description"], "phải giữ nội dung spec, ghi kết luận vào Remarks"
    x = d("GL-03")
    assert "VE" in x["Cờ"] and "acrylic" in x["Remarks"]
    x = d("PT-01")
    assert not x["Remarks"] and "Omit" not in x["Cờ"]
    assert x["Area"] == "GK-01\nSK-01" or set(x["Area"].split()) == {"GK-01", "SK-01"}, x["Area"]
    assert "Area theo dòng BOQ" in x["Cờ"]
    x = d("51-500A")
    assert "Chưa qua MAT" in x["Cờ"] and "TCQ nhắc mã" in x["Cờ"] and "TCQ9-1" in x["Remarks"] and "Area theo tiền tố" in x["Cờ"]
    x = d("51-500B")
    assert "TCQ nhắc mã" not in x["Cờ"], "câu TCQ đã bị thay thì không tính"
    x = d("51-501A")
    assert x["Omit"], "spec ghi thẳng OMITTED thì giữ dòng và tô xám"
    x = dmvt.viet_dong(["MR-05"], moi, res, {}, [])
    assert "Không thấy spec" in x["Cờ"] and x["Material"] == "Kính gân"


@kiem(5, "mau")
def gd5_doc_khoi_va_gop_design_colour(tmp):
    dmvt, _ = nap_dmvt()
    t = "MATERIAL REFERENCE\nArea:\n51\nITEM\n51 - 300A\nDate: 30/01/2026\nRevised: \nBlind - Fabric\nDesign No:\nMercuro\nColour:\n44\nContent:\nPolyester\nWidth:\n255 cm\nRepeat:\n-\nSupplier:\nSilent - SG\nTel:\n+65 1\nFax:\nContact:\nPauline\nE-Mail:\np@x.sg\nITEM\n51 - 500A\nDate: 30/01/2026\nRevised: 05/06/2026 A\nSofa - Fabric\nDesign No:\nRuskin\nColour:\n7757/58\nSupplier:\nRomo\n"
    k = dmvt.ma_khoi_mr(t)
    assert [m for m, _ in k] == ["51-300A", "51-500A"], k
    td_, kv = dmvt.doc_khoi_mr(*k[0])
    assert td_ == "Blind - Fabric", td_
    assert dmvt.thong_so(kv) == "Design No: Mercuro\nColour: 44\nContent: Polyester\nWidth: 255 cm", dmvt.thong_so(kv)
    assert dmvt.lien_he(kv) == "Silent - SG\nContact: Pauline\nTel: +65 1\nE: p@x.sg", dmvt.lien_he(kv)
    sp = dmvt.doc_spec("SPECIFICATION\nItem:\n51 - 200\nDate:\n30/01/2026\nDescription: \nRug\nSupplier:\nRoyal\nRef:\nCustom\nContent:\n80% Wool\nSPECIAL INSTRUCTIONS:\nGlass top 6mm")
    assert sp["ma"] == "51-200" and sp["mo_ta"] == "Rug" and "Glass top" in sp["si"], sp
    assert dmvt.doc_spec("SPECIFICATION\nManufacturer to provide...\nItem\n51 - 707") is None, "trang tiếp theo của spec không phải trang định nghĩa"


@kiem(5, "mau")
def gd5_chon_anh_uu_tien_anh_chup_va_hash(tmp):
    from PIL import Image, ImageDraw
    import random
    dmvt, _ = nap_dmvt()
    net = Image.new("RGB", (800, 800), "white")
    ImageDraw.Draw(net).line((0, 0, 800, 800), fill="black", width=3)
    rnd = random.Random(1)
    chup = Image.new("RGB", (200, 200))
    chup.putdata([(rnd.randrange(255), rnd.randrange(255), rnd.randrange(255)) for _ in range(40000)])
    ung = [{"img": net}, {"img": chup}]
    assert dmvt.chon_mot(ung) == 1, "ưu tiên ảnh chụp dù bản vẽ lớn hơn (quyết định 12)"
    assert dmvt.chon_mot(ung, "lon_nhat") == 0
    assert dmvt.chon_mot([]) is None
    nen = Image.new("RGB", (400, 400), "white")
    ImageDraw.Draw(nen).rectangle((50, 50, 200, 300), fill="black")
    assert dmvt.lech(dmvt.phash(nen), dmvt.phash(nen.resize((230, 230)))) <= dmvt.HASH_LECH, "khác độ phân giải vẫn phải trúng"
    assert dmvt.lech(dmvt.phash(nen), dmvt.phash(nen.transpose(Image.ROTATE_90))) > dmvt.HASH_LECH


def dong_may(ma, **o):
    d = {"C": "SK-01", "D": "Mô tả", "E": "Vị trí", "F": "Spec", "G": "NCC", "I": ""}
    d.update(o)
    return {"Khóa": " / ".join(ma), "Mã": ma, "o": d, "Cờ": [], "Cờ ảnh": [], "Mục": "I", "Tên mục": "M", "Omit": False, "Ảnh": "a.png"}


def dong_cu(ma, hang=8, anh=None, sau=None, duoi=None, **o):
    d = {"C": "SK-01", "D": "Mô tả", "E": "Vị trí", "F": "Spec", "G": "NCC", "I": ""}
    d.update(o)
    return {"hang": hang, "loai": "ma", "tap": frozenset(ma), "ai": dict(d, A=1, B="\n".join(ma)), "sau": sau or {}, "duoi": duoi or [], "cao": 160, "anh": anh}


def snap_cua(ma, anh=b"", **o):
    d = {"C": "SK-01", "D": "Mô tả", "E": "Vị trí", "F": "Spec", "G": "NCC", "I": "", "_ma": ma}
    d.update(o)
    import hashlib as h
    d["anh"] = h.md5(anh).hexdigest() if anh else ""
    return {" / ".join(ma): d}


@kiem(5, "mau")
def gd5_giu_o_sua_tay_va_bao_spec_moi(tmp):
    _, x = nap_dmvt()
    A = ["51-300A"]
    # không ai sửa: lấy chữ máy mới
    ra, tk = x.gop_sua_tay([dong_may(A, F="Spec mới")], [dong_cu(A)], snap_cua(A))
    assert ra[0]["o"]["F"] == "Spec mới" and not ra[0]["spec_moi"], ra[0]
    # người sửa, spec không đổi: giữ, không báo
    ra, tk = x.gop_sua_tay([dong_may(A)], [dong_cu(A, F="Người sửa")], snap_cua(A))
    assert ra[0]["o"]["F"] == "Người sửa" and not ra[0]["spec_moi"] and tk["ô sửa tay giữ"] == 1
    # người sửa, spec đổi: giữ chữ người, báo spec mới, không đè
    ra, tk = x.gop_sua_tay([dong_may(A, F="Spec mới")], [dong_cu(A, F="Người sửa")], snap_cua(A))
    assert ra[0]["o"]["F"] == "Người sửa" and ra[0]["spec_moi"] == ["F: Spec mới"], ra[0]
    # J trở đi, dòng không mã đi theo dòng có mã phía trên
    ra, tk = x.gop_sua_tay([dong_may(A)], [dong_cu(A, sau={10: "91 days", 39: "cột tender thêm"}, duoi=[{"ai": {"C": "Ray trượt"}, "sau": {}, "cao": 50, "anh": None}])], snap_cua(A))
    assert ra[0]["sau"] == {10: "91 days", 39: "cột tender thêm"} and ra[0]["duoi"][0]["ai"]["C"] == "Ray trượt", ra[0]
    # thứ tự mã người gõ ở cột B không làm mất khớp
    ra, tk = x.gop_sua_tay([dong_may(["51-1", "52-1"], F="m")], [dong_cu(["52-1", "51-1"], F="tay")], {"51-1 / 52-1": snap_cua(["51-1", "52-1"])["51-1 / 52-1"]})
    assert ra[0]["o"]["F"] == "tay", ra[0]


@kiem(5, "mau")
def gd5_sua_tay_song_qua_nhieu_lan_build(tmp):
    """Mốc snapshot phải là chữ máy: ghi chữ người vào mốc thì build lần 2 tưởng chưa ai sửa và đè mất."""
    _, x = nap_dmvt()
    A = ["51-300A"]
    goc, nguoi = (b"anh may", "png"), (b"anh nguoi", "jpg")
    snap = {" / ".join(A): dict(snap_cua(A, anh=goc[0])[A[0]], hash="h1")}
    cu = [dong_cu(A, F="Người sửa", anh=nguoi)]
    for vong in range(3):
        may = dong_may(A, F="Spec mới")
        may["Hash ảnh"] = "h2"
        ra, tk = x.gop_sua_tay([may], cu, snap)
        r = ra[0]
        assert r["o"]["F"] == "Người sửa", f"vòng {vong}: mất chữ người"
        assert r["anh_cu"] == nguoi, f"vòng {vong}: mất ảnh người"
        assert r["spec_moi"] == ["F: Spec mới", "H: ảnh trong spec đã đổi"], f"vòng {vong}: báo spec mới phải còn tới khi người xử lý: {r['spec_moi']}"
        sn = x.moc_snapshot(r)
        assert sn["F"] == "Spec" and sn["anh"] == snap[A[0]]["anh"] and sn["hash"] == "h1", sn
        snap = {A[0]: sn}
    # người gõ đúng chữ spec mới: thôi báo
    ra, tk = x.gop_sua_tay([dong_may(A, F="Spec mới")], [dong_cu(A, F="Spec mới")], {A[0]: snap_cua(A)[A[0]]})
    assert not ra[0]["spec_moi"], ra[0]["spec_moi"]


@kiem(5, "mau")
def gd5_giu_anh_nguoi_thay(tmp):
    _, x = nap_dmvt()
    A = ["51-300A"]
    goc, moi = (b"anh may", "png"), (b"anh nguoi", "jpg")
    ra, tk = x.gop_sua_tay([dong_may(A)], [dong_cu(A, anh=goc)], snap_cua(A, anh=goc[0]))
    assert ra[0]["anh_cu"] is None, "ảnh không đổi thì dùng ảnh máy cắt"
    ra, tk = x.gop_sua_tay([dong_may(A)], [dong_cu(A, anh=moi)], snap_cua(A, anh=goc[0]))
    assert ra[0]["anh_cu"] == moi and tk["ảnh sửa tay giữ"] == 1, ra[0]
    ra, tk = x.gop_sua_tay([dong_may(A)], [dong_cu(A)], snap_cua(A, anh=goc[0]))
    assert ra[0]["anh_cu"] == ("xoa",), "người xóa ảnh thì build lại không chèn lại"


@kiem(5, "mau")
def gd5_excel_nen_lai_anh_khong_tinh_la_sua(tmp):
    """Excel nén lại ảnh khi lưu nên bytes đổi dù không ai sửa; tính nhầm thì ảnh bị đóng băng, spec đổi cũng không cập nhật."""
    import io
    from PIL import Image, ImageDraw
    _, x = nap_dmvt()

    def anh(mau, q):
        im = Image.new("RGB", (300, 300), mau)
        ImageDraw.Draw(im).ellipse((60, 60, 240, 240), fill=(40, 90, 160))
        b = io.BytesIO()
        im.save(b, "JPEG", quality=q)
        return b.getvalue()
    goc, nen, khac = anh((200, 180, 160), 95), anh((200, 180, 160), 60), anh((30, 160, 60), 95)
    assert goc != nen
    A = ["51-300A"]
    sn = dict(snap_cua(A)[A[0]], anh=x.dau_anh(goc))
    ra, _ = x.gop_sua_tay([dong_may(A)], [dong_cu(A, anh=(nen, "jpg"))], {A[0]: sn})
    assert ra[0]["anh_cu"] is None, "nén lại không phải sửa tay"
    ra, _ = x.gop_sua_tay([dong_may(A)], [dong_cu(A, anh=(khac, "jpg"))], {A[0]: sn})
    assert ra[0]["anh_cu"] == (khac, "jpg"), "ảnh khác thật phải được giữ"


@kiem(5, "mau")
def gd5_tach_gop_tap_ma_co_co_khong_tu_chuyen(tmp):
    _, x = nap_dmvt()
    cu = [dong_cu(["51-1", "52-1"], F="tay", sau={10: "91 days"})]
    snap = snap_cua(["51-1", "52-1"])
    ra, tk = x.gop_sua_tay([dong_may(["51-1"], F="m1"), dong_may(["52-1"], F="m2")], cu, snap)
    moi = {r["Khóa"]: r for r in ra}
    assert moi["51-1"]["o"]["F"] == "m1" and not moi["51-1"]["sau"], "tách mã: không tự chuyển sửa tay"
    assert any("Tập mã đổi" in c for c in moi["51-1"]["Cờ"]) and any("Tập mã đổi" in c for c in moi["52-1"]["Cờ"]), moi
    giu = [r for r in ra if r["Tên mục"].startswith("DÒNG CŨ")]
    assert len(giu) == 1 and giu[0]["sau"] == {10: "91 days"}, "công người phải còn ở dòng cũ giữ lại"
    # gộp
    ra, tk = x.gop_sua_tay([dong_may(["51-1", "52-1"])], [dong_cu(["51-1"]), dong_cu(["52-1"], hang=9)], {**snap_cua(["51-1"]), **snap_cua(["52-1"])})
    assert any("Tập mã đổi" in c for c in ra[0]["Cờ"]), ra[0]
    assert tk["dòng cũ bỏ"] == 2, "dòng cũ không có công người thì bỏ"


@kiem(5, "mau")
def gd5_dong_cu_mat_ma_va_dong_user_them(tmp):
    _, x = nap_dmvt()
    ra, tk = x.gop_sua_tay([dong_may(["51-1"])], [dong_cu(["51-1"]), dong_cu(["59-9"], hang=9), dong_cu(["58-8"], hang=10, sau={10: "x"}), dong_cu(["57-7"], hang=11)],
                           {**snap_cua(["51-1"]), **snap_cua(["59-9"]), **snap_cua(["58-8"])})
    k = {r["Khóa"]: r for r in ra}
    assert "59-9" not in k, "máy ghi, không ai sửa, không còn trong spec: bỏ"
    assert k["58-8"]["Cờ"] == ["Không còn trong spec"] and k["58-8"]["sau"] == {10: "x"}
    assert k["57-7"]["Cờ"] == ["Dòng user thêm"]


@kiem(5, "mau")
def gd5_form_sach_khong_co_du_lieu_du_an(tmp):
    f = os.path.join(ROOT, "SKILL", "10-tender", "form", "DMVT_form.xlsx")
    with zipfile.ZipFile(f) as z:
        ten = z.namelist()
        assert not [n for n in ten if "/media/" in n or "comments" in n], "form còn ảnh hoặc comment"
        chu = z.read("xl/sharedStrings.xml").decode("utf-8") + z.read("xl/workbook.xml").decode("utf-8")
    for x in ("SOFITEL", "Sofitel", "KAWAJUN", "Royal Thai", "CHECK VE"):
        assert x not in chu, x
    assert os.path.getsize(f) < 100_000
    with open(os.path.join(ROOT, ".gitignore"), encoding="utf-8") as fh:
        assert "!SKILL/10-tender/form/DMVT_form.xlsx" in fh.read(), "form phải lên git"


@kiem(5, "sofitel")
def gd5_sofitel_bao_toan_build_lai_va_link(tmp):
    """Vòng thật trên bản sao: build, người sửa bằng Excel, build lại; Omit tô xám, TCQ có Remarks; ảnh nằm đúng ô; Link vật tư tới đúng dòng."""
    import glob
    import openpyxl
    dmvt, x = nap_dmvt()
    data_that = os.path.join(GOC_SOFITEL, "10_TENDER", "_data")
    truoc = chu_ky_thu_muc(data_that)
    goc, cd = ban_sao_gd3(tmp, nho=True)
    data = os.path.join(goc, "10_TENDER", "_data")
    for t in ("_dmvt.json", "_dmvt_llm.json"):
        shutil.copy2(os.path.join(data_that, t), data)
    td_ok("dmvt", goc)
    f = glob.glob(os.path.join(goc, "10_TENDER", "03_boq", "*_DMVT_*.xlsx"))[0]
    wb = openpyxl.load_workbook(f)
    ws = wb["DMVT"]
    hang = {}
    for h in range(8, ws.max_row + 1):
        for m in x.tap_ma(ws.cell(h, 2).value):
            hang[m] = h
    # trạng thái MAT trên file thật
    for m, co in (("WD-05", "Omit"), ("ST-09", "Omit"), ("ST-07", "Đổi theo TCQ"), ("WD-01", "Đổi theo TCQ"), ("GL-03", "VE")):
        assert co in str(ws.cell(hang[m], 34).value), (m, ws.cell(hang[m], 34).value)
        assert ws.cell(hang[m], 9).value, f"{m} thiếu Remarks"
    assert str(ws.cell(hang["WD-05"], 1).fill.fgColor.rgb).endswith("D9D9D9"), "Omit phải tô xám"
    assert str(ws.cell(hang["PT-01"], 1).fill.fgColor.rgb) in ("00000000", "None") or not ws.cell(hang["PT-01"], 1).fill.fill_type
    assert "Omit" in str(ws.cell(hang["51-501A"], 34).value), "mã spec ghi OMITTED"
    assert set(wb.sheetnames) == {"DMVT", "_SOI_ANH", "_LINKS"} and wb.sheetnames[0] == "DMVT" and wb["_LINKS"].sheet_state == "hidden", wb.sheetnames
    # _LINKS: đích có thật, trang có chữ mã
    ws_l = wb["_LINKS"]
    so = 0
    for r in ws_l.iter_rows(min_row=2, values_only=True):
        assert os.path.exists(os.path.normpath(os.path.join(os.path.dirname(f), r[4]))), r
        so += 1
    assert so > 150, so
    n_anh = len(x.anh_trong_file(f))
    wb.close()
    # người sửa bằng Excel
    xl = mo_excel()
    assert xl, "cần Excel"
    h_f, h_a, h_i = hang["ST-07"], hang["PT-01"], hang["IR-07"]
    anh_nguoi = os.path.join(tmp, "nguoi.png")
    from PIL import Image
    Image.new("RGB", (120, 90), (200, 30, 30)).save(anh_nguoi)
    try:
        excel_mo_khong_loi(xl, f)
        wb = xl.Workbooks.Open(f)
        w = wb.Worksheets("DMVT")
        w.Cells(h_f, 6).Value = "SỬA TAY F"
        w.Cells(h_f, 10).Value = "91 days"
        w.Cells(h_a, 12).Value = "ghi chú giá"
        w.Rows(h_i + 1).Insert()
        w.Cells(h_i + 1, 3).Value = "Ray trượt cửa WC"
        for i in range(1, w.Shapes.Count + 1):
            sh = w.Shapes.Item(i)
            if sh.Type == 13 and sh.TopLeftCell.Row == h_a:
                sh.Delete()
                break
        c = w.Cells(h_a, 8)
        p = w.Shapes.AddPicture(anh_nguoi, False, True, c.Left + 2, c.Top + 2, 60, 45)
        p.Placement = 1
        wb.Saved = False
        wb.Save()
        wb.Close(False)
    finally:
        xl.Quit()
    os.utime(f)
    out = td_ok("dmvt", goc)
    wb = openpyxl.load_workbook(f)
    ws = wb["DMVT"]
    hang = {}
    for h in range(8, ws.max_row + 1):
        for m in x.tap_ma(ws.cell(h, 2).value):
            hang[m] = h
    assert ws.cell(hang["ST-07"], 6).value == "SỬA TAY F" and ws.cell(hang["ST-07"], 10).value == "91 days"
    assert ws.cell(hang["PT-01"], 12).value == "ghi chú giá"
    assert ws.cell(hang["IR-07"] + 1, 3).value == "Ray trượt cửa WC", "dòng không mã phải đi theo dòng có mã phía trên"
    anh = x.anh_trong_file(f)
    im = Image.open(__import__("io").BytesIO(anh[hang["PT-01"]][0])).convert("RGB")
    assert im.getpixel((5, 5))[0] > 150 and im.getpixel((5, 5))[1] < 80, "ảnh người thay phải còn"
    assert len(anh) == n_anh, (len(anh), n_anh)
    wb.close()
    assert "'ô sửa tay giữ': 1" in out and "'ảnh sửa tay giữ': 1" in out, f"chỉ sửa 1 ô, 1 ảnh, nếu nhiều hơn là nhận nhầm: {out}"
    # build lại lần nữa: không có gì trôi
    out2 = td_ok("dmvt", goc)
    assert "'ô sửa tay giữ': 1" in out2 and "'ảnh sửa tay giữ': 1" in out2, out2
    wb = openpyxl.load_workbook(f)
    ws = wb["DMVT"]
    assert ws.cell(hang["ST-07"], 6).value == "SỬA TAY F"
    assert ws.cell(hang["IR-07"] + 1, 3).value == "Ray trượt cửa WC"
    im = Image.open(__import__("io").BytesIO(x.anh_trong_file(f)[hang["PT-01"]][0])).convert("RGB")
    assert im.getpixel((5, 5))[0] > 150 and im.getpixel((5, 5))[1] < 80, "ảnh người thay mất ở lần build thứ 2"
    wb.close()
    # Link vật tư: BOQ_TRACK trỏ đúng dòng DMVT
    td_ok("build", goc, "--khong-dmvt")
    t = glob.glob(os.path.join(goc, "10_TENDER", "03_boq", "*_BOQ_TRACK_*.xlsx"))
    t = max(t, key=os.path.getmtime)
    wb = openpyxl.load_workbook(t)
    wl = wb["_LINKS"]
    wd = openpyxl.load_workbook(f)["DMVT"]
    kq = n = 0
    for r in wl.iter_rows(min_row=2, values_only=True):
        if r[6] and "'DMVT'!A" in str(r[6]) and r[1] != "SCOPE":
            n += 1
            assert os.path.normcase(os.path.normpath(os.path.join(os.path.dirname(t), r[4]))) == os.path.normcase(os.path.normpath(f)), r
            ma = str(r[3]).split(" · ")[0]
            h = int(str(r[6]).split("!A")[1])
            assert ma in x.tap_ma(wd.cell(h, 2).value), (r, wd.cell(h, 2).value)
            kq += 1
    assert kq > 300, kq
    wb.close()
    assert chu_ky_thu_muc(data_that) == truoc, "_data thật đã bị ghi"
    print(f"      SOFITEL: {len(hang)} mã; giữ sửa tay qua 2 lần build; {kq} link vật tư trỏ đúng dòng")


# ---------------------------------------------------------------- GĐ6: đọc file qua _core
PD = os.path.join(ROOT, "SKILL", "01-scan", "tool", "pd.py")


def chay_goc(tool, args):
    """(mã thoát khác 0?, stdout dạng byte): so từng byte, không qua giải mã. Mã lỗi chỉ so có lỗi hay không, vì traceback khác nhau."""
    r = subprocess.run([sys.executable, "-I", tool, *args], capture_output=True)
    return r.returncode != 0, r.stdout


def so_voi_ban_cu(args, png=None, moi=None):
    """Chạy cùng lệnh qua pd.py và td.py (hoặc script đối chứng moi), cùng đầu vào. Trả chuỗi mô tả chỗ khác, giống hệt thì None."""
    kq = []
    for tool in (PD, moi or TD):
        if png and os.path.exists(png):
            os.remove(png)
        loi, ra = chay_goc(tool, args)
        anh = b""
        if png and os.path.exists(png):
            with open(png, "rb") as fh:
                anh = fh.read()
        kq.append((loi, ra, anh))
    (l0, r0, a0), (l1, r1, a1) = kq
    if l0 != l1:
        return f"{args}: pd.py lỗi={l0}, td.py lỗi={l1}"
    if r0 != r1:
        return f"{args}: stdout khác ({len(r0)} / {len(r1)} byte)"
    if a0 != a1:
        return f"{args}: ảnh khác ({len(a0)} / {len(a1)} byte)"
    return None


def so_nhieu(ca):
    """ca = [(args, png)], chạy song song vì mỗi lệnh phải khởi động 2 tiến trình. -> [chỗ khác]."""
    from concurrent.futures import ThreadPoolExecutor
    with ThreadPoolExecutor(8) as ex:
        return [k for k in ex.map(lambda c: so_voi_ban_cu(*c), ca) if k]


def ca_pdf(pdf, trang, tmp, ten):
    png = os.path.join(tmp, f"{ten}_{trang}.png")
    png2 = os.path.join(tmp, f"{ten}_{trang}_clip.png")
    return [
        (["chu", pdf, str(trang)], None),
        (["chu", pdf, str(trang), "--clip", "0.1,0.2,0.9,0.8"], None),
        (["anh", pdf, str(trang), png, "--dpi", "50"], png),
        (["anh", pdf, str(trang), png2, "--dpi", "72", "--clip", "0.5,0.5,1,1"], png2),
    ]


@kiem(6, "mau")
def gd6_tender_khong_con_goi_pd(tmp):
    goc = os.path.join(ROOT, "SKILL", "10-tender")
    sot = []
    for d, _, ten in os.walk(goc):
        if "__pycache__" in d:
            continue
        for t in ten:
            if t.lower().endswith((".md", ".py", ".json")):
                with open(os.path.join(d, t), encoding="utf-8") as fh:
                    noi_dung = fh.read()
                if "pd.py" in noi_dung or re.search(r"01-scan[\\/]+tool", noi_dung):
                    sot.append(os.path.relpath(os.path.join(d, t), goc))
    assert not sot, f"10-tender còn gọi pd.py: {sot}"
    for buoc, lenh in (("1-kiemke", "mail"), ("2-boq", "xem"), ("4-dwg", "chu"), ("5-mat", "chu"), ("6-banve", "anh")):
        with open(os.path.join(goc, "buoc", buoc + ".md"), encoding="utf-8") as fh:
            assert f'py -I "<TOOL>" {lenh} ' in fh.read(), f"{buoc}.md không còn hướng dẫn lệnh {lenh}"


@kiem(6, "mau")
def gd6_mau_giong_ban_cu(tmp):
    import openpyxl
    import pymupdf
    d = os.path.join(tmp, "thư mục có dấu")
    os.makedirs(d)
    pdf = os.path.join(d, "mẫu đọc.pdf")
    with pymupdf.open() as doc:
        doc.new_page().insert_text((72, 100), "A-101 chu mau 51 - 500B")
        xoay = doc.new_page(width=600, height=400)  # trang xoay: clip tính theo rect sau khi xoay
        xoay.insert_text((50, 50), "ST-01 trang xoay")
        xoay.set_rotation(90)
        doc.new_page()  # trang trắng
        doc.save(pdf)
    xlsx = os.path.join(d, "mẫu.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet có dấu"
    ws.append(["Item", None, "x" * 100, 1.5])
    ws.append([])
    ws.append([None, "Mô tả tiếng Việt", "", 0])
    wb.create_sheet("Trống")
    wb.save(xlsx)
    ca = [c for tr in (1, 2, 3) for c in ca_pdf(pdf, tr, d, "mau")]
    ca += [(a, None) for a in (
        ["xem", xlsx], ["xem", xlsx, "Sheet có dấu"], ["xem", xlsx, "Sheet có dấu", "B1:C3"], ["xem", xlsx, "Trống"],
        ["xem", xlsx, "Không có sheet này"], ["chu", pdf, "9"], ["anh", pdf, "9", os.path.join(d, "x.png")],
        ["chu", os.path.join(d, "không có.pdf"), "1"], ["mail", os.path.join(d, "không có.msg")])]
    khac = so_nhieu(ca)
    assert not khac, "\n".join(khac)

    # đối chứng: phép so phải bắt được khi đầu ra lệch, nếu không thì "giống hệt" ở trên không có giá trị
    gia = os.path.join(d, "gia.py")
    png = os.path.join(d, "dc.png")
    with open(gia, "w", encoding="utf-8") as fh:
        fh.write("import sys\nprint('khác')\n")
    assert so_voi_ban_cu(["xem", xlsx], moi=gia), "không bắt được stdout lệch"
    with open(gia, "w", encoding="utf-8") as fh:
        fh.write("import sys\nsys.exit(1)\n")
    assert "lỗi" in (so_voi_ban_cu(["xem", xlsx], moi=gia) or ""), "không bắt được lệnh báo lỗi"
    lenh_anh = ["anh", pdf, "1", png, "--dpi", "36", "--clip", "0,0,0.5,0.5"]
    _, ra_dung = chay_goc(PD, lenh_anh)
    with open(gia, "w", encoding="utf-8") as fh:  # stdout đúng từng byte, ảnh sai
        fh.write(f"import sys\nopen({png!r},'wb').write(b'x')\nsys.stdout.buffer.write({ra_dung!r})\n")
    assert "ảnh" in (so_voi_ban_cu(lenh_anh, png, gia) or ""), "không bắt được ảnh lệch"
    print(f"      {len(ca)} lệnh giống pd.py từng byte, kể cả ảnh; ca lỗi cùng báo lỗi; đối chứng bắt được lệch")


@kiem(6, "sofitel")
def gd6_sofitel_giong_ban_cu(tmp):
    data = os.path.join(GOC_SOFITEL, "10_TENDER", "_data")
    with open(os.path.join(data, "_cauhinh.json"), encoding="utf-8") as fh:
        cfg = json.load(fh)
    inp = os.path.join(GOC_SOFITEL, cfg["input"])
    rows = doc_index(GOC_SOFITEL)
    msg = [os.path.join(inp, r["Đường dẫn"]) for r in rows if r["Đường dẫn"].lower().endswith(".msg") and not r.get("Trong zip")]
    assert msg, "không thấy file .msg"
    ca = [(["mail", m], None) for m in msg]
    n_mail = len(ca)

    n_xem = 0
    for rel in (cfg["boq"], cfg["tcq"]):
        x = os.path.join(inp, rel)
        loi, ra = chay_goc(TD, ["xem", x])
        assert not loi and ra, f"xem {rel} không ra gì"
        ten_sheet = re.findall(r"^\[(.+)\] ", ra.decode("utf-8"), re.M)
        ca.append((["xem", x], None))
        ca += [(["xem", x, t], None) for t in ten_sheet]
        ca += [(["xem", x, t, "A1:AP40"], None) for t in ten_sheet]
        n_xem += 1 + 2 * len(ten_sheet)

    pdfs = sorted(f for f in os.listdir(os.path.join(data, "_zip")) if f.lower().endswith(".pdf"))
    assert len(pdfs) >= 8, f"chỉ có {len(pdfs)} PDF trong _zip"
    import pymupdf
    chon = pdfs[:: len(pdfs) // 8][:8]  # rải đều: có spec, bản vẽ nhiều lớp, ảnh
    n_pdf = 0
    for i, f in enumerate(chon):
        p = os.path.join(data, "_zip", f)
        with pymupdf.open(p) as doc:
            n = doc.page_count
        for tr in sorted({1, (n + 1) // 2, n}):
            ca += ca_pdf(p, tr, tmp, f"p{i}")
            n_pdf += 4
    khac = so_nhieu(ca)
    assert not khac, f"{len(khac)}/{len(ca)} lệnh khác:\n" + "\n".join(khac[:20])
    print(f"      SOFITEL: {len(ca)} lệnh giống pd.py từng byte: mail {n_mail} file, xem {n_xem}, chu + anh {n_pdf} ({len(chon)} PDF)")


# ---------------------------------------------------------------- build ra đủ 2 file (user yêu cầu 01/11)
def file_dmvt(goc):
    import glob
    return glob.glob(os.path.join(goc, "10_TENDER", "03_boq", "*_DMVT_*.xlsx"))


@kiem(6, "mau")
def gd6_build_khong_cau_hinh_van_ra_2_file(tmp):
    goc, _, data = dung_boq(tmp)
    assert not os.path.exists(os.path.join(data, "_dmvt.json"))
    rc, out = td_that("build", goc)
    assert rc == 0, out
    assert file_dmvt(goc), f"thiếu DMVT:\n{out}"
    assert file_track(goc), "thiếu BOQ_TRACK"
    assert os.path.basename(file_dmvt(goc)[0]) in out.split("Đã ghi:")[-1], "phần báo kết quả phải nêu file DMVT"
    assert "Chưa có _data" in out, "dùng mặc định phải báo XEM"


@kiem(6, "mau")
def gd6_dmvt_hong_thi_thoat_loi_van_giu_boq(tmp):
    goc, _, data = dung_boq(tmp)
    with open(os.path.join(data, "_dmvt.json"), "w", encoding="utf-8") as fh:
        fh.write("{hỏng")
    rc, out = td_that("build", goc)
    assert rc != 0, "thiếu DMVT mà vẫn báo thành công"
    assert "chưa đủ 2 file" in out, out
    assert file_track(goc), "DMVT hỏng không được làm mất BOQ_TRACK"
    assert not file_dmvt(goc)


@kiem(6, "mau")
def gd6_khong_dmvt_chi_khi_yeu_cau(tmp):
    goc, _, _ = dung_boq(tmp)
    rc, out = td_that("build", goc, "--khong-dmvt")
    assert rc == 0 and not file_dmvt(goc) and "--khong-dmvt" in out, out


@kiem(6, "sofitel")
def gd6_sofitel_khong_cau_hinh_van_ra_2_file(tmp):
    """Giả lập dự án chưa tạo _dmvt.json: bản sao SOFITEL bỏ mọi file _dmvt*."""
    import openpyxl
    data_that = os.path.join(GOC_SOFITEL, "10_TENDER", "_data")
    truoc = chu_ky_thu_muc(data_that)
    goc, _ = ban_sao_gd3(tmp, nho=True)
    rc, out = td_that("build", goc)
    assert rc == 0, out[-1500:]
    import glob
    f = file_dmvt(goc)
    assert f and glob.glob(os.path.join(goc, "10_TENDER", "03_boq", "*_BOQ_TRACK_*.xlsx")), out[-1500:]
    wb = openpyxl.load_workbook(f[0], read_only=True)
    n = sum(1 for r in wb["DMVT"].iter_rows(min_row=8, max_col=2, values_only=True) if r[1])
    wb.close()
    assert n > 100, f"DMVT chỉ có {n} dòng có mã"
    assert chu_ky_thu_muc(data_that) == truoc, "_data thật đã bị ghi"
    print(f"      SOFITEL không có _dmvt.json: đủ 2 file, DMVT {n} hàng có chữ ở cột B (gồm hàng tiêu đề mục)")


# ---------------------------------------------------------------- chạy
# ---------------------------------------------------------------- GĐ7: đọc sâu (chuyển từ 01-scan)
def khoa_cua(data, mo_ta):
    with open(os.path.join(data, "SCOPE.boq-tool.json"), encoding="utf-8") as fh:
        return [r["Khóa"] for r in json.load(fh)["rows"] if r.get("Mô tả BOQ") == mo_ta]


def agy_gia(tmp, ten, dong):
    """agy giả: in đúng 1 dòng rồi thoát; dòng rỗng = thoát lỗi không in gì."""
    f = os.path.join(tmp, ten + ".bat")
    with open(f, "w", encoding="ascii") as fh:
        fh.write(f"@echo {dong}\n" if dong else "@exit /b 1\n")
    return f


def png_gia(tmp, ten):
    f = os.path.join(tmp, ten + ".png")
    with open(f, "wb") as fh:
        fh.write(ten.encode("utf-8"))  # mỗi ảnh 1 nội dung: cache Gemini theo nội dung, cùng byte = cùng ảnh
    return f


def dong_qs(cum, truong, gia_tri, tt="CÓ", nguon="HÌNH", to=True):
    r = {"Cụm đọc": cum, "Trường": truong, "Giá trị": gia_tri, "Trạng thái": tt, "Nguồn": nguon}
    if to:
        r["Tờ · Chi tiết"] = ["p1", "F0001", 1]
    return r


def du_an_doc_sau(tmp):
    goc, cd, data = dung_boq(tmp)
    ghi(os.path.join(data, "FILE_INDEX.kiemke-tool.json"), {"rows": [{"ID": "F0001", "Đường dẫn": "bv.pdf", "Vai trò": "Chính"}]})
    return goc, data


@kiem(7, "mau")
def gd7_ham_tach_so_giong_pd(tmp):
    import importlib.util
    sys.path.insert(0, os.path.join(ROOT, "SKILL", "_core"))
    spec = importlib.util.spec_from_file_location("pd_cu", os.path.join(ROOT, "SKILL", "01-scan", "tool", "pd.py"))
    pd = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(pd)
    import neo
    import gemini_doc
    mau = ["900×550×440", "1,200 x 600", "1.200x600mm", "W900 D550", "450+450=900", "1540 (R) × 2375 (C)", "900×?×440", "±130x200", "12/10/2026 900",
           "ID-SK-52-101 1200", "010 900", "Rev 3 2000", "WD-01 và PT1, GL 2", "WD1a 51-400 MK630 18mm F024 p11 900x650mmH", "", None, "+84 28 3824 1525 1200x300"]
    for x in mau:
        assert neo.neo_tach_so(x) == pd.neo_tach_so(x), x
        assert neo.neo_kt_gt(x) == pd.neo_kt_gt(x), x
        assert neo.neo_mavl(x, {"WD", "PT", "GL"}) == pd.neo_mavl(x, {"WD", "PT", "GL"}), x
        assert neo.neo_ma(x) == pd.neo_ma(x), x
    assert (gemini_doc.GEM_SO, gemini_doc.GEM_QS, gemini_doc.GEM_TRUONG, gemini_doc.GEM_MODEL) == (pd.GEM_SO, pd.GEM_QS, pd.GEM_TRUONG, pd.GEM_MODEL)
    assert gemini_doc.gem_doc('x ["900", "?"] y') == pd.gem_doc('x ["900", "?"] y') and gemini_doc.gem_doc("LỖI agy") is None


@kiem(7, "mau")
def gd7_so_giong_pd(tmp):
    import pymupdf
    f = os.path.join(tmp, "a.pdf")
    d = pymupdf.open()
    t = d.new_page()
    t.insert_text((50, 50), "900 x 450 1,200 WD-01 2375")
    d.save(f)
    d.close()
    a = subprocess.run([sys.executable, "-I", os.path.join(ROOT, "SKILL", "01-scan", "tool", "pd.py"), "so", f, "1"], capture_output=True).stdout
    b = subprocess.run([sys.executable, "-I", TD, "so", f, "1"], capture_output=True).stdout
    assert a.strip() and a.split() == b.split(), (a, b)


@kiem(7, "mau")
def gd7_gom_cum_dung_pham_vi(tmp):
    goc, data = du_an_doc_sau(tmp)
    ke = khoa_cua(data, "Cai ke")
    assert len(ke) == 2
    tu, cua = khoa_cua(data, "Cai tu 12")[0], khoa_cua(data, "Cai cua")[0]
    ghi(os.path.join(data, "SCOPE.doichieu.json"), {"rows": [{"Khóa": cua, "Trạng thái": "Omit"}]})
    td_ok("docsau", goc)
    cum = doc_json(goc, "_docsau.json")["cum"]
    assert cum[ke[0]]["khoa"] == ke, "2 dòng giống hệt phải 1 cụm, đại diện là dòng đầu"
    assert tu in cum and cua not in cum, "dòng Omit không đọc sâu"
    assert not any("Prelims" in k for k in cum), "sheet Prelims không đọc sâu"
    assert not khoa_cua(data, "Chu thich khong don vi")[0] in cum, "dòng không đơn vị không đọc sâu"
    # khác tờ là khác món: tách cụm
    ghi(os.path.join(data, "SCOPE.banve.json"), {"rows": [{"Khóa": ke[0], "Bản vẽ hiệu lực": [["A-101", "F0001", 1]]}, {"Khóa": ke[1], "Bản vẽ hiệu lực": [["A-102", "F0001", 2]]}]})
    td_ok("docsau", goc)
    cum = doc_json(goc, "_docsau.json")["cum"]
    assert ke[0] in cum and ke[1] in cum
    # lọc chỉ đổi phần giao, không đổi cụm
    n = len(cum)
    td_ok("docsau", goc, "--sheet", "không có")
    d = doc_json(goc, "_docsau.json")
    assert d["trang_nhom"] == {} and d["so_nhom"] == {} and d["tim_to"] == {} and len(d["cum"]) == n


@kiem(7, "mau")
def gd7_check_du_an_chua_doc_sau_khong_loi(tmp):
    import openpyxl
    goc, cd, data = dung_boq(tmp)
    ghi(os.path.join(data, "SCOPE.doichieu.json"), {"rows": [{"_loc": {"Khóa": "."}, "Trạng thái": "Base"}]})
    rc, out = td("check", goc)
    assert "Chưa đọc sâu" in out, out[-500:]
    assert not re.search(r"LỖI .*(QUAN_SAT|Độ tin cậy|Kiểm chéo)", out), out[-800:]
    td_ok("build", goc)
    wb = openpyxl.load_workbook(file_track(goc))
    assert not {"QUAN_SAT", "BOQ_MAP", "ISSUES", "RFI_LOG", "ASK_USER", "SPEC", "PAGES", "DAY_TUONG"} & set(wb.sheetnames), wb.sheetnames


@kiem(7, "mau")
def gd7_check_doi_du_quan_sat(tmp):
    goc, data = du_an_doc_sau(tmp)
    td_ok("docsau", goc)
    k = khoa_cua(data, "Cai tu 12")[0]
    rc, out = td("check", goc, "--den", "docsau")
    assert rc == 1 and f"{k}: chưa có dòng QUAN_SAT" in out, out[-600:]
    rc, out = td("check", goc, "--den", "doichieu")
    assert "chưa có dòng QUAN_SAT" not in out, "bước trước docsau không đòi đọc sâu"
    ghi(os.path.join(data, "QUAN_SAT.docsau-1.json"), {"rows": [dong_qs(k, "Kích thước BV", "900×450×2000", to=False), dong_qs(k, "Dày", "450+450=1000")]})
    rc, out = td("check", goc, "--den", "docsau")
    assert "không ghi tờ/chi tiết" in out and "chuỗi cộng sai" in out and f"{k}: thiếu dòng QUAN_SAT 'Kiểm chéo Gemini'" in out, out[-800:]
    # sai cột, sai giá trị danh sách vẫn bị bắt như mọi sheet
    ghi(os.path.join(data, "QUAN_SAT.docsau-2.json"), {"rows": [{"Cụm đọc": k, "Trường": "X", "Giá trị": "y", "Trạng thái": "có", "Nguồn": "HÌNH", "Lạ": 1}]})
    rc, out = td("check", goc, "--den", "docsau")
    assert "cột lạ 'Lạ'" in out and "'Trạng thái' = 'có'" in out, out[-800:]
    # BOQ_MAP không được thêm khóa mới
    ghi(os.path.join(data, "BOQ_MAP.docsau-1.json"), {"rows": [{"Khóa KL": "khong|co", "KL theo BV": 1}]})
    rc, out = td("check", goc, "--den", "docsau")
    assert "khóa 'khong|co' không có trong nháp tool" in out, out[-800:]


@kiem(7, "mau")
def gd7_gemini_doc_lap_va_tin_cay(tmp):
    goc, data = du_an_doc_sau(tmp)
    td_ok("docsau", goc)
    k = khoa_cua(data, "Cai tu 12")[0]
    ke = khoa_cua(data, "Cai ke")[0]
    os.environ["TD_AGY"] = agy_gia(tmp, "agy1", '["900","450","2000","?"]')
    try:
        rc, out = td("gemini", png_gia(tmp, "c0"), "--cum", k, "--goc", goc)
        assert rc != 0 and "Ghi số của Claude" in out, "phải buộc Claude ghi trước để Gemini độc lập: " + out[-300:]
        hang = [dong_qs(c, "Kích thước BV", "900×450×2000") for c in (k, ke)] + [dong_qs(c, "Kiểm chéo Gemini", "khớp: Có cánh; lệch: không; crop: p1", nguon="GEMINI", to=False) for c in (k, ke)]
        hang += [dong_qs(c, t, v) for c in (k, ke) for t, v in (("Mã hoàn thiện trên BV", "WD-01"), ("Khu", "SK-01"))]  # trường bắt buộc của hợp đồng kiểm
        ghi(os.path.join(data, "QUAN_SAT.docsau-1.json"), {"rows": hang})
        ghi(os.path.join(data, "SCOPE.docsau-1.json"), {"rows": [{"Khóa": c, "Bản vẽ đối chứng": [["A-101", "F0001", 1]], "Kích thước BV": "900×450×2000"} for c in (k, ke)]})
        out = td_ok("gemini", png_gia(tmp, "c1"), "--cum", k, "--goc", goc)
        assert "khớp: 450, 900, 2000" in out, out[-300:]
        os.environ["TD_AGY"] = agy_gia(tmp, "agy2", '["900","450"]')
        # cache theo nội dung: cùng byte ảnh c1 ở đường dẫn khác (agent khác) -> không gọi agy lại
        os.makedirs(os.path.join(tmp, "agent_khac"), exist_ok=True)
        ban_sao = os.path.join(tmp, "agent_khac", "c1_copy.png")
        shutil.copy(png_gia(tmp, "c1"), ban_sao)
        out = td_ok("gemini", ban_sao, "--goc", goc)
        assert "so: 900, 450, 2000, ?" in out, "ảnh cùng nội dung phải lấy cache, không gọi agy2: " + out[-300:]
        assert os.listdir(os.path.join(data, "_gemini_cache")), "cache phải nằm ở _data\\_gemini_cache"
        # chế độ hỏi (cùng cơ chế với --quansat; agy giả .bat không nhận dấu | trong câu quansat): lần sau vẫn lấy cache, đổi câu thì gọi lại
        os.environ["TD_AGY"] = agy_gia(tmp, "agy_qs", "YES 2 drawers")
        q = png_gia(tmp, "q1")
        assert "YES" in td_ok("gemini", q, "--hoi", "Count drawers A", "--goc", goc)
        os.environ["TD_AGY"] = agy_gia(tmp, "agy_loi", "")
        assert "YES" in td_ok("gemini", q, "--hoi", "Count drawers A", "--goc", goc), "cùng ảnh + cùng câu hỏi phải lấy cache"
        assert "LỖI" in td_ok("gemini", q, "--hoi", "Count drawers B", "--goc", goc), "đổi câu hỏi phải gọi lại agy"
        assert "LỖI" in td_ok("gemini", q, "--hoi", "Count drawers B", "--goc", goc), "trả lời lỗi không được lưu cache"
        os.environ["TD_AGY"] = agy_gia(tmp, "agy2", '["900","450"]')
        out = td_ok("gemini", png_gia(tmp, "c2"), "--cum", ke, "--goc", goc)
        assert "chỉ Claude: 2000" in out, out[-300:]
        bm = doc_json(goc, "BOQ_MAP.docsau-tool.json")["rows"]
        ghi(os.path.join(data, "BOQ_MAP.docsau-1.json"), {"rows": [{"Khóa KL": r["Khóa KL"], "KL theo BV": r["KL BOQ"]} for r in bm if r["Khóa"] == k]})
        td_ok("tincay", goc)
        ct = doc_json(goc, "_tincay.json")
        assert ct["muc"][k] == "CAO", ct["ly_do"][k]
        assert ct["muc"][ke] == "THAP" and any("Gemini không đọc ra số: 2000" in x for x in ct["ly_do"][ke]), ct["ly_do"][ke]
        chua = khoa_cua(data, "Cai ghe go")[0]
        assert ct["muc"][chua] == "THAP" and any("chưa có quan sát" in x for x in ct["ly_do"][chua])
        iss = doc_json(goc, "ISSUES.tincay-tool.json")["rows"]
        assert any(r["Cụm đọc"] == ke and "2000" in r["Nội dung"] for r in iss), iss
        # chạy lại không nhân đôi issue, dòng Gemini số
        td_ok("tincay", goc)
        iss2, gs = doc_json(goc, "ISSUES.tincay-tool.json")["rows"], doc_json(goc, "QUAN_SAT.tincay-tool.json")["rows"]
        assert len(iss2) == len(iss) and len({r["Cụm đọc"] for r in gs}) == len(gs), (len(iss2), len(iss), gs)
        assert doc_json(goc, "_tincay.json")["muc"] == ct["muc"], "chạy lại phải cùng kết quả"
        # agy lỗi: không được CAO, không phải THAP vì chưa có bằng chứng lệch
        os.environ["TD_AGY"] = agy_gia(tmp, "agy3", "")
        os.remove(os.path.join(data, "_gemini_so", re.sub(r'[\\/:*?"<>|]', "_", k) + ".json"))
        td_ok("gemini", png_gia(tmp, "c3"), "--cum", k, "--goc", goc)
        td_ok("tincay", goc)
        ct = doc_json(goc, "_tincay.json")
        assert ct["muc"][k] == "TB" and any("LỖI" in x for x in ct["ly_do"][k]), ct["ly_do"][k]
    finally:
        os.environ.pop("TD_AGY", None)


@kiem(7, "mau")
def gd7_manifest_trang_va_du_to(tmp):
    goc, data = du_an_doc_sau(tmp)
    td_ok("docsau", goc)
    k, ke, ghe = khoa_cua(data, "Cai tu 12")[0], khoa_cua(data, "Cai ke")[0], khoa_cua(data, "Cai ghe go")[0]
    chung = ["A-501", "F0001", 5]
    nhieu = [[f"A-{100 + i}", "F0001", 10 + i] for i in range(1, 9)]
    ghi(os.path.join(data, "SCOPE.banve-1.json"), {"rows": [
        {"Khóa": k, "Bản vẽ hiệu lực": nhieu + [chung]}, {"Khóa": ke, "Bản vẽ hiệu lực": [chung]}, {"Khóa": ghe, "Bản vẽ hiệu lực": [chung, ["A-600", "F0001", 6]]}]})
    out = td_ok("docsau", goc, "--trang", "4")
    m = doc_json(goc, "_doc_trang.json")
    t = m["trang"]["F0001|5"]
    assert t["so_cum"] == 3 and set(t["cum"]) == {k, ke, ghe} and t["to"] == "A-501", t
    assert m["tong"]["luot"] == 9 + 1 + 2 and m["tong"]["trang"] == 10, m["tong"]
    ds = doc_json(goc, "_docsau.json")
    chu = [x for v in ds["trang_nhom"].values() for x in v]
    assert sorted(chu) == sorted(m["trang"]) and len(chu) == len(set(chu)), "mỗi trang đúng 1 nhóm chủ: " + str(ds["trang_nhom"])
    assert all(len(v) <= 4 for v in ds["trang_nhom"].values()) and all(m["trang"][x]["chu"] == int(n) for n, v in ds["trang_nhom"].items() for x in v)
    assert "mỗi trang đúng 1 nhóm" in out, out[-400:]
    with open(os.path.join(data, "_docsau.txt"), encoding="utf-8") as fh:
        txt = fh.read()
    assert "TRANG F0001|18 | A-108" in txt and "TRANG F0001|17 | A-107" in txt, "mọi tờ của cụm phải có trong danh sách trang"


@kiem(7, "mau")
def gd7_danh_sach_can_kiem_theo_profile_va_loai_to(tmp):
    """Danh sách cần kiểm của trang: món + trường theo profile (Mã cấp 3) và loại tờ; không lộ kích thước / mã VL của BOQ."""
    goc, data = du_an_doc_sau(tmp)
    k, ke, ghe = khoa_cua(data, "Cai tu 12")[0], khoa_cua(data, "Cai ke")[0], khoa_cua(data, "Cai ghe go")[0]
    ghi(os.path.join(data, "SCOPE.user.json"), {"rows": [{"Khóa": k, "Mã cấp 3": "Tủ áo"}]})
    ghi(os.path.join(data, "SCOPE.banve-1.json"), {"rows": [
        {"Khóa": k, "Bản vẽ hiệu lực": [["A-501 MB tầng 1", "F0001", 5], ["A-700 mặt đứng tủ", "F0001", 7]]},
        {"Khóa": ke, "Bản vẽ hiệu lực": [["A-501 MB tầng 1", "F0001", 5]]}]})
    out = td_ok("docsau", goc)
    assert "Profile: {" in out and "'TU': 1" in out and "CHƯA PHÂN LOẠI" in out, out[-600:]
    ds = doc_json(goc, "_docsau.json")
    assert ds["cum"][k]["profile"] == "TU" and ds["cum"][ke]["profile"] == "CHƯA PHÂN LOẠI"
    tr = ds["cum"][k]["truong"]
    assert tr["Kích thước BV"]["muc"] == "BB" and tr["KL theo BV"]["muc"] == "BB", "Nr là đơn vị đếm: KL theo BV bắt buộc"
    assert ds["cum"][ghe]["truong"]["KL theo BV"]["muc"] == "DK", "m2: KL chỉ khi có bảng thống kê"
    with open(os.path.join(data, "_docsau.txt"), encoding="utf-8") as fh:
        txt = fh.read()
    mb = txt.split("TRANG F0001|5")[1].split("TRANG ")[0]
    md = txt.split("TRANG F0001|7")[1].split("==")[0]
    assert "loại tờ: MB" in mb and "loại tờ: MĐ" in md, txt
    dong_mb = [x for x in mb.splitlines() if k in x][0]
    dong_md = [x for x in md.splitlines() if k in x][0]
    assert "cần: Lắp đặt, Khu, KL theo BV" in dong_mb and "Có cánh" not in dong_mb.split("nếu có")[0], dong_mb
    assert "Kích thước BV" in dong_md and "Có cánh" in dong_md and "KL theo BV" not in dong_md, dong_md
    # tên món không lộ đáp án: kích thước, mã hoàn thiện của BOQ
    sys.path.insert(0, os.path.join(ROOT, "SKILL", "10-tender", "tool"))
    sys.modules.pop("docsau", None)
    import docsau
    t = docsau.ten_mon({"Mô tả BOQ": "BF-01B tủ LA1 W 1500 × H 3000 × D 600mm, 1200x600x850, finish WD-01, cánh D01", "Mã VL": "WD-01"})
    assert not re.search(r"1500|3000|600|1200|850|WD-01", t) and "LA1" in t and "D01" in t and "BF-01B" in t, t
    assert docsau.loai_to(docsau.nap_profile(), "FUR-0003 p2 MB trần FUR-1512") == ["MBT"]


@kiem(7, "mau")
def gd7_trang_rev_loai_va_trung_ten(tmp):
    """HANDOFF 7D-TOKEN-ANH P0: Số BV/Rev từ nhãn + sổ DWG (regex dự án) → không crop khung tên; Tên tờ DWG chỉ dùng khi 1 số BV = 1 trang;
    xemtrang --loai; món trùng tên in Mã VL để phân biệt; ghep giữ dẫn chiếu không cụm."""
    goc, data = du_an_doc_sau(tmp)
    k, ke, ke2 = khoa_cua(data, "Cai tu 12")[0], khoa_cua(data, "Cai ke")[0], khoa_cua(data, "Cai ke")[1]
    f = os.path.join(data, "SCOPE.boq-tool.json")
    boq = json.load(open(f, encoding="utf-8"))
    for r in boq["rows"]:
        if r["Khóa"] in (ke, ke2):
            r["Mã VL"] = "WD-01" if r["Khóa"] == ke else "WP-02"
    ghi(f, boq)
    cfg = os.path.join(data, "_cauhinh.json")
    c0 = json.load(open(cfg, encoding="utf-8")) if os.path.exists(cfg) else {}
    ghi(cfg, dict(c0, dwg_regex=r"(?<![0-9])(FUR-\d{4})(?![0-9])"))
    ghi(os.path.join(data, "DWG.user.json"), {"rows": [
        {"Số BV": "FUR-0003", "Tên tờ": "VIP lounge – setting out plan (bộ 3 tờ)", "Ngày issue hiệu lực": "2026-11-07", "Đợt hiệu lực": "HSMT"},
        {"Số BV": "FUR-0009", "Tên tờ": "Tủ áo BF-01 – elevation & section", "Ngày issue hiệu lực": "2026-11-07", "Đợt hiệu lực": "HSMT"}]})
    ghi(os.path.join(data, "SCOPE.banve-1.json"), {"rows": [
        {"Khóa": k, "Bản vẽ hiệu lực": [["FUR-0003 p5 BF-01 tủ FUR-1561", "F0001", 5], ["FUR-0009 p7 BF-01 FUR-1571", "F0001", 7]]},
        {"Khóa": ke, "Bản vẽ hiệu lực": [["FUR-0003 p5 BF-01 tủ FUR-1561", "F0001", 5], ["FUR-0003 p6 FUR-1562", "F0001", 6]]},
        {"Khóa": ke2, "Bản vẽ hiệu lực": [["FUR-0003 p5 BF-01 tủ FUR-1561", "F0001", 5]]}]})
    out = td_ok("docsau", goc)
    assert "có Rev từ sổ DWG: 3, có số tờ trong nhãn: 3" in out, out[-500:]
    m = doc_json(goc, "_doc_trang.json")["trang"]
    assert m["F0001|5"]["so_to"] == "FUR-1561" and m["F0001|5"]["rev"] == "FUR-0003 2026-11-07 (HSMT)", m["F0001|5"]
    assert m["F0001|5"]["loai"] == [], "tên bộ (FUR-0003, 2 trang) không được quyết loại từng tờ: " + str(m["F0001|5"])
    assert m["F0001|7"]["loai"] == ["MĐ", "MC"], "FUR-0009 chỉ 1 trang: dùng Tên tờ của sổ: " + str(m["F0001|7"])
    out = td_ok("xemtrang", goc, "F0001", "5")
    assert "Số BV / Rev (từ nhãn + sổ DWG — chép vào PAGES, KHÔNG crop khung tên): FUR-1561 · FUR-0003 2026-11-07 (HSMT)" in out, out
    assert "loại tờ ? (chưa rõ — nhìn ảnh cả trang rồi chạy lại với --loai" in out, out
    dke = [x for x in out.splitlines() if ke in x][0]
    dke2 = [x for x in out.splitlines() if ke2 in x][0]
    assert "(trùng tên, phân biệt: WD-01)" in dke and "(trùng tên, phân biệt: WP-02)" in dke2, out
    assert "trùng tên" not in [x for x in out.splitlines() if k in x and "- " in x][0], "món không trùng tên thì không lộ mã"
    out = td_ok("xemtrang", goc, "F0001", "5", "--loai", "MB")
    assert "loại tờ MB (agent đặt --loai)" in out, out
    assert "Có cánh" not in [x for x in out.splitlines() if k in x and "- " in x][0].split("nếu có")[0], out
    rc, out = td("xemtrang", goc, "F0001", "5", "--loai", "XYZ")
    assert rc != 0 and "không có trong PROFILE.json" in out, out
    # dẫn chiếu không cụm: ghep không bỏ, báo số BV chưa trang nào đọc
    L5 = [["FUR-1561", "F0001", 5]]
    ghi(os.path.join(data, "TRANG_QS.docsau-1.json"), {"rows": [
        {"Khóa trang": "F0001|5", "Món": "mặt cắt tường W1", "Trường": "Dẫn chiếu", "Giá trị": "3/FUR-1441", "Trạng thái": "CÓ", "Nguồn": "HÌNH", "Tờ · Chi tiết": L5},
        {"Khóa trang": "F0001|5", "Món": "kệ", "Cụm ứng viên": ke, "Trường": "Dẫn chiếu", "Giá trị": "FUR-1562", "Trạng thái": "CÓ", "Nguồn": "HÌNH", "Tờ · Chi tiết": L5}]})
    ghi(os.path.join(data, "PAGES.docsau-1.json"), {"rows": [{"Khóa trang": "F0001|5", "File ID": "F0001", "Trang": 5}]})
    out = td_ok("ghep", goc)
    assert "dẫn chiếu chưa gán cụm: 2 dòng (2 số BV chưa trang nào đọc)" in out, out
    g = doc_json(goc, "_ghep.json")
    x = [d for d in g["dan_chieu_khong_cum"] if d["mon"] == "kệ"][0]
    assert x["so_bv"] == {"FUR-1562": {"cum": [ke], "da_doc": False}} and x["ung_vien"] == [ke], x
    assert g["dan_chieu_khong_cum_chua_doc"] == ["FUR-1441", "FUR-1562"], g["dan_chieu_khong_cum_chua_doc"]
    rc, out = td("check", goc, "--den", "docsau")
    assert "Dẫn chiếu chưa gán cụm tới tờ chưa trang nào đọc: FUR-1441, FUR-1562" in out, out[-900:]
    out = td_ok("xemcum", goc, ke)
    assert "dẫn chiếu chưa gán cụm (cụm này là ứng viên): [F0001|5] kệ → FUR-1562 | FUR-1562: CHƯA ĐỌC" in out, out


def luu(goc, n, kt, obj, *opt):
    r = subprocess.run([sys.executable, "-I", TD, "luu", goc, n, kt, *opt], input=json.dumps(obj, ensure_ascii=False).encode("utf-8"),
                       capture_output=True)
    return r.returncode, (r.stdout + r.stderr).decode("utf-8", "replace")


@kiem(7, "mau")
def gd7_luu_ghi_trang(tmp):
    """luu (agent doc-trang, 16/11): kiểm như check → lỗi thì không ghi; tự điền Khóa trang + PAGES từ manifest; gửi lại thay dòng cũ của trang
    (kể cả nhóm _chung), giữ PAGES cũ; --them nối; trang khác không bị đụng; báo món chưa có dòng."""
    goc, data = du_an_doc_sau(tmp)
    k, ke = khoa_cua(data, "Cai tu 12")[0], khoa_cua(data, "Cai ke")[0]
    ghi(os.path.join(data, "SCOPE.banve-1.json"), {"rows": [
        {"Khóa": k, "Bản vẽ hiệu lực": [["A-501", "F0001", 5], ["A-700", "F0001", 7]]}, {"Khóa": ke, "Bản vẽ hiệu lực": [["A-501", "F0001", 5]]}]})
    td_ok("docsau", goc)
    L5 = [["A-501 CT3", "F0001", 5]]
    rc, out = luu(goc, "1", "F0001|5", {"TRANG_QS": [{"Món": "Tu 12", "Cụm đọc": k, "Trường": "Kích thước BV", "Giá trị": "450+450=1000",
                                                       "Trạng thái": "CÓ", "Nguồn": "HÌNH", "Cột lạ": 1}]})
    assert rc != 0 and "chưa ghi gì" in out and "cột lạ 'Cột lạ'" in out and "chuỗi cộng sai" in out and "không ghi Tờ · Chi tiết" in out, out
    assert not os.path.exists(os.path.join(data, "TRANG_QS.docsau-1.json")), "lỗi thì không ghi gì"
    rc, out = luu(goc, "1", "F0001|5", {"PAGES": {"Loại tờ": "MĐ", "Đã đọc bằng": "HÌNH"}, "TRANG_QS": [
        {"_chung": {"Món": "Tu 12", "Cụm đọc": k, "Nguồn": "HÌNH", "Tờ · Chi tiết": L5},
         "dong": [{"Trường": "Lắp đặt", "Giá trị": "liền tường", "Trạng thái": "CÓ"}, {"Trường": "Kích thước BV", "Giá trị": "900x600x2400; 450+450=900 ✓", "Trạng thái": "CÓ"}]}]})
    assert rc == 0 and "XEM: 1 món" in out and ke in out, out
    rc, out = luu(goc, "1", "F0001|7", {"TRANG_QS": [{"Món": "Tu 12", "Cụm đọc": k, "Trường": "Lắp đặt", "Giá trị": "x", "Trạng thái": "CÓ", "Nguồn": "HÌNH", "Tờ · Chi tiết": L5}]})
    assert rc == 0, out
    pg = {r["Khóa trang"]: r for r in doc_json(goc, "PAGES.docsau-1.json")["rows"]}
    assert pg["F0001|5"]["File ID"] == "F0001" and pg["F0001|5"]["Trang"] == 5 and pg["F0001|5"]["Loại tờ"] == "MĐ", pg
    rc, out = luu(goc, "1", "F0001|5", {"TRANG_QS": [{"Món": "ke", "Cụm đọc": ke, "Trường": "Món trên tờ", "Giá trị": "không có trên tờ", "Trạng thái": "KHÔNG THẤY", "Nguồn": "HÌNH", "Tờ · Chi tiết": L5}]})
    assert rc == 0 and "XEM: 1 món" in out and k in out, "gửi lại thay cả nhóm _chung cũ → tủ 12 mất dòng: " + out
    rc, out = luu(goc, "1", "F0001|5", {"TRANG_QS": [{"Món": "Tu 12", "Cụm đọc": k, "Trường": "Kiểm chéo Gemini", "Giá trị": "khớp", "Trạng thái": "CÓ", "Nguồn": "GEMINI"}],
                                        "ISSUES": [{"ID": "V1-01", "Nội dung": "thử"}]}, "--them")
    assert rc == 0 and "XEM" not in out, out
    rows = doc_json(goc, "TRANG_QS.docsau-1.json")["rows"]
    assert len(rows) == 3 and all(r.get("Khóa trang") for r in rows), rows
    assert [r["Khóa trang"] for r in rows].count("F0001|7") == 1, "trang khác không bị đụng"
    pg = {r["Khóa trang"]: r for r in doc_json(goc, "PAGES.docsau-1.json")["rows"]}
    assert pg["F0001|5"]["Loại tờ"] == "MĐ", "gửi lại không kèm PAGES thì giữ PAGES cũ: " + str(pg)
    assert doc_json(goc, "ISSUES.docsau-1.json")["rows"][0]["ID"] == "V1-01"


@kiem(7, "mau")
def gd7_doc_theo_trang_ghep_va_do_phu(tmp):
    """Đọc trang → TRANG_QS → ghep (tool) → QUAN_SAT/SCOPE/BOQ_MAP; check đòi đủ trang, đủ món trên trang, đủ trường bắt buộc."""
    goc, data = du_an_doc_sau(tmp)
    k, ke, ghe = khoa_cua(data, "Cai tu 12")[0], khoa_cua(data, "Cai ke")[0], khoa_cua(data, "Cai ghe go")[0]
    ke2 = khoa_cua(data, "Cai ke")[1]
    ghi(os.path.join(data, "SCOPE.user.json"), {"rows": [{"Khóa": k, "Mã cấp 3": "Tủ áo"}]})
    ghi(os.path.join(data, "SCOPE.banve-1.json"), {"rows": [
        {"Khóa": k, "Bản vẽ hiệu lực": [["A-501", "F0001", 5], ["A-700", "F0001", 7]], "Mã phòng": "SK-01:1 | SK-02:1"},
        {"Khóa": ke, "Bản vẽ hiệu lực": [["A-501", "F0001", 5]]}, {"Khóa": ke2, "Bản vẽ hiệu lực": [["A-501", "F0001", 5]]}]})
    out = td_ok("docsau", goc, "--trang", "1")
    ds = doc_json(goc, "_docsau.json")
    assert ds["trang_nhom"] == {"1": ["F0001|5"], "2": ["F0001|7"]}, ds["trang_nhom"]
    assert ghe in [c for v in ds["tim_to"].values() for c in v] and min(map(int, ds["tim_to"])) == 3, "cụm không có tờ vào nhóm tìm tờ, số sau nhóm trang"
    assert min(map(int, ds["so_nhom"])) == 4 and k in [c for v in ds["so_nhom"].values() for c in v], "đối chiếu đánh số sau cùng"
    with open(os.path.join(data, "_docsau.txt"), encoding="utf-8") as fh:
        txt = fh.read()
    assert "== Trang · Nhóm 1" in txt and "== Tìm tờ · Nhóm 3" in txt and "== Đối chiếu · Nhóm 4" in txt, txt[:800]
    rc, out = td("check", goc, "--den", "docsau")
    assert "Đọc trang · nhóm 1: 1/1 trang được giao chưa có TRANG_QS/PAGES" in out and "Đọc trang · nhóm 2: 1/1 trang" in out, out[-800:]
    rc, out = td("check", goc, "--den", "docsau", "--nhom", "1")  # agent chỉ thấy lỗi nhóm mình
    assert "check --nhom 1" in out and "nhóm 1: 1/1 trang" in out and "nhóm 2:" not in out, out[-800:]
    L5 = [["A-501 CT3", "F0001", 5]]
    ghi(os.path.join(data, "TRANG_QS.docsau-1.json"), {"rows": [
        {"_chung": {"Khóa trang": "F0001|5", "Chi tiết": "MB", "Món": "Tu 12", "Cụm đọc": k, "Nguồn": "HÌNH", "Tờ · Chi tiết": L5, "Trạng thái": "CÓ"},
         "dong": [{"Trường": "Khu", "Giá trị": "SK-01; SK-02"}, {"Trường": "Lắp đặt", "Giá trị": "liền tường"},
                  {"Trường": "KL theo BV", "Giá trị": "1", "Khu": "SK-01"}, {"Trường": "KL theo BV", "Giá trị": "2", "Khu": "SK-02"},
                  {"Trường": "Dẫn chiếu", "Giá trị": "chi tiết 3/A-900"},
                  {"Trường": "Kiểm chéo Gemini", "Giá trị": "khớp: Lắp đặt; lệch: không; crop: CT3", "Nguồn": "GEMINI"}]},
        {"Khóa trang": "F0001|5", "Món": "kệ góc", "Cụm ứng viên": f"{ke}; {ke2}", "Trường": "Kệ/đợt", "Giá trị": "3 đợt", "Trạng thái": "CÓ", "Nguồn": "HÌNH", "Tờ · Chi tiết": L5}]})
    ghi(os.path.join(data, "PAGES.docsau-1.json"), {"rows": [{"Khóa trang": "F0001|5", "File ID": "F0001", "Trang": 5, "Số BV": "A-501", "Loại tờ": "mặt bằng"}]})
    rc, out = td("check", goc, "--den", "docsau")
    assert "nhóm 2: 1/1 trang được giao chưa có" in out and "nhóm 1: " not in out and "chạy `ghep <GOC>`" in out, out[-800:]
    out = td_ok("ghep", goc)
    assert "chưa gán cụm (chỉ có Cụm ứng viên): 1" in out and "số BV dẫn chiếu ngoài bộ tờ: 1" in out, out
    qs = doc_json(goc, "QUAN_SAT.ghep-tool.json")["rows"]
    mine = [r for r in qs if r["Cụm đọc"] == k]
    assert any(r["Trường"] == "Lắp đặt" and r["Nguồn"] == "HÌNH" and r["Tờ · Chi tiết"] for r in mine), "LLM không chép: tool ghép"
    tcd = [r for r in mine if r["Trường"] == "Tờ chưa đọc"][0]["Giá trị"]
    assert "A-700" in tcd and "A-900 (dẫn chiếu" in tcd, tcd
    assert [r for r in mine if r["Trường"] == "Kiểm chéo Gemini"][0]["Giá trị"].startswith("F0001|5: khớp")
    assert not any(r["Cụm đọc"] == ghe for r in qs), "cụm chưa ai đọc không được sinh dòng (check vẫn báo chưa có QUAN_SAT)"
    bm = {r["Khóa KL"]: r for r in doc_json(goc, "BOQ_MAP.ghep-tool.json")["rows"]}
    assert bm[f"{k}|SK-01"]["KL theo BV"] == 1 and bm[f"{k}|SK-02"]["KL theo BV"] == 2, bm
    rc, out = td("check", goc, "--den", "docsau")
    assert f"Đọc trang F0001|5: món được giao không có dòng nào" not in out, "ke, ke2 có Cụm ứng viên = đã ghi trên trang: " + out[-900:]
    assert "1 quan sát chỉ có Cụm ứng viên" in out and "Dẫn chiếu tới số BV ngoài bộ tờ" in out, out[-900:]
    assert re.search(re.escape(k) + r" \[TU\]: trường bắt buộc chưa có kết luận: Kích thước BV, Có cánh, Ngăn kéo, Kệ/đợt, Mã hoàn thiện trên BV", out), out[-1200:]
    n_dc = [n for n, cs in ds["so_nhom"].items() if k in cs][0]
    rc, out = td("check", goc, "--den", "docsau", "--nhom", n_dc)  # đối chiếu: lỗi của cụm mình + trang của cụm
    assert re.search(re.escape(k) + r" \[TU\]: trường bắt buộc", out) and "nhóm 2: 1/1 trang" in out, out[-1200:]
    rc, out = td("check", goc, "--den", "docsau", "--nhom", "1")
    assert not re.search(re.escape(k) + r" \[TU\]", out) and "\n0 LỖI" in out, "nhóm trang 1 đã xong: không thấy lỗi cụm/trang khác: " + out[-800:]
    # cùng khu ở 2 trang: bằng nhau lấy 1 lần (không cộng), khác nhau = mâu thuẫn; món giao mà trang không ghi = LỖI
    L7 = [["A-700 MĐ1", "F0001", 7]]
    ghi(os.path.join(data, "TRANG_QS.docsau-2.json"), {"rows": [
        {"_chung": {"Khóa trang": "F0001|7", "Chi tiết": "MĐ1", "Món": "Tu 12", "Cụm đọc": k, "Nguồn": "HÌNH", "Tờ · Chi tiết": L7, "Trạng thái": "CÓ"},
         "dong": [{"Trường": "Kích thước BV", "Giá trị": "900×600×2400"}, {"Trường": "Có cánh", "Giá trị": "2 cánh"},
                  {"Trường": "Ngăn kéo", "Giá trị": "không", "Trạng thái": "KHÔNG CÓ"}, {"Trường": "Kệ/đợt", "Giá trị": "4 đợt"},
                  {"Trường": "Mã hoàn thiện trên BV", "Giá trị": "WD-01"},
                  {"Trường": "KL theo BV", "Giá trị": "1", "Khu": "SK-01"}, {"Trường": "KL theo BV", "Giá trị": "3", "Khu": "SK-02"}]}]})
    ghi(os.path.join(data, "PAGES.docsau-2.json"), {"rows": [{"Khóa trang": "F0001|7", "File ID": "F0001", "Trang": 7, "Số BV": "A-700"}]})
    rc, out = td("check", goc, "--den", "docsau")
    assert "TRANG_QS/PAGES mới hơn lần ghép cuối" in out, out[-600:]
    td_ok("ghep", goc)
    g = doc_json(goc, "_ghep.json")
    assert g["kl_mau_thuan"] == [{"cum": k, "khu": "SK-02", "trang": {"F0001|5": 2.0, "F0001|7": 3.0}}], g["kl_mau_thuan"]
    bm = {r["Khóa KL"]: r for r in doc_json(goc, "BOQ_MAP.ghep-tool.json")["rows"]}
    assert bm[f"{k}|SK-01"]["KL theo BV"] == 1 and f"{k}|SK-02" not in bm, "khu trùng giá trị lấy 1 lần; mâu thuẫn thì không ghi"
    sc = {r["Khóa"]: r for r in doc_json(goc, "SCOPE.ghep-tool.json")["rows"]}
    assert sc[k]["Kích thước BV"] == "900×600×2400" and sc[k]["Bản vẽ đối chứng"][0] == L7[0], sc[k]
    rc, out = td("check", goc, "--den", "docsau")
    assert not re.search(re.escape(k) + r" \[TU\]: trường bắt buộc", out), "đủ trường bắt buộc: hết LỖI hợp đồng: " + out[-900:]
    # xemcum --gon: TRANG_QS gom theo trang/chi tiết/món/khu, ẩn QUAN_SAT do ghep chép; nhiều cụm 1 lệnh, PDF in 1 lần
    full, gon = td_ok("xemcum", goc, k), td_ok("xemcum", goc, k, "--gon")
    assert len(gon) < len(full) and "Trường: Lắp đặt" in full and "Trường: Lắp đặt" not in gon, gon
    assert "* [F0001|7] CT MĐ1 · Tu 12 · crop" not in gon and "* [F0001|7] CT MĐ1 · Tu 12\n       Kích thước BV = 900×600×2400\n       Có cánh = 2 cánh" in gon, gon
    assert "Ngăn kéo = không [KHÔNG CÓ]" in gon and "--gon ẩn " in gon and "CÒN THIẾU: không" in gon, gon
    out = td_ok("xemcum", goc, k, ke, "--gon")
    assert f"== CỤM {k} " in out and f"== CỤM {ke} " in out and "PDF F0001: (đã in ở cụm trên)" in out, out
    out = td_ok("xemcum", goc, "--nhom", n_dc, "--gon")
    assert out.count("== CỤM ") == len(ds["so_nhom"][n_dc]), out[:600]
    rc, out = td("xemcum", goc, "--nhom", "99")
    assert rc != 0 and "không có nhóm đối chiếu 99" in out, out
    # tincay: trường bắt buộc quyết định giá chưa có dòng nào → THAP, không phải "tốt" vì không có dòng KHÔNG THẤY
    td_ok("tincay", goc)
    ct = doc_json(goc, "_tincay.json")
    assert ct["muc"][k] != "THAP" or not any("chưa kết luận" in x for x in ct["ly_do"][k]), ct["ly_do"][k]
    ghi(os.path.join(data, "QUAN_SAT.docsau-4.json"), {"rows": [dong_qs(ke, "Khu", "SK-01")]})
    td_ok("tincay", goc)
    ct = doc_json(goc, "_tincay.json")
    assert ct["muc"][ke] == "THAP" and any("chưa kết luận (bắt buộc, quyết định giá): Mã hoàn thiện trên BV" in x for x in ct["ly_do"][ke]), ct["ly_do"][ke]


@kiem(7, "mau")
def gd7_gemini_theo_trang(tmp):
    """gemini --trang: Claude ghi số vào TRANG_QS trước; số lưu theo trang; ghep chia về cụm có Kích thước BV trên trang."""
    goc, data = du_an_doc_sau(tmp)
    k = khoa_cua(data, "Cai tu 12")[0]
    ghi(os.path.join(data, "SCOPE.banve-1.json"), {"rows": [{"Khóa": k, "Bản vẽ hiệu lực": [["A-700", "F0001", 7]]}]})
    td_ok("docsau", goc)
    os.environ["TD_AGY"] = agy_gia(tmp, "agyt", '["900","600","2400"]')
    try:
        rc, out = td("gemini", png_gia(tmp, "t0"), "--trang", "F0001|7", "--goc", goc)
        assert rc != 0 and "Ghi số của Claude vào TRANG_QS" in out, out[-300:]
        ghi(os.path.join(data, "TRANG_QS.docsau-1.json"), {"rows": [{"Khóa trang": "F0001|7", "Món": "Tu 12", "Cụm đọc": k, "Trường": "Kích thước BV",
                                                                       "Giá trị": "900×600×2400", "Trạng thái": "CÓ", "Nguồn": "HÌNH", "Tờ · Chi tiết": [["A-700", "F0001", 7]]}]})
        out = td_ok("gemini", png_gia(tmp, "t1"), "--trang", "F0001|7", "--goc", goc)
        assert "khớp 600, 900, 2400" in out, out[-300:]
        td_ok("ghep", goc)
        f = os.path.join(data, "_gemini_so", re.sub(r'[\\/:*?"<>|]', "_", k) + ".json")
        assert os.path.exists(f) and json.load(open(f, encoding="utf-8"))["tu_trang"] == ["F0001|7"]
        out = td_ok("xemcum", goc, k)
        assert "Gemini số: khớp: 600, 900, 2400" in out, out[-500:]
    finally:
        os.environ.pop("TD_AGY", None)


@kiem(7, "mau")
def gd7_xem_gop_giao_va_nhom_chung(tmp):
    """xemcum (đối chiếu), xemtrang (đọc trang), giao in 1 lần đủ thứ agent cần; nhóm dòng _chung bung đúng; Gemini quan sát in gọn."""
    goc, data = du_an_doc_sau(tmp)
    td_ok("docsau", goc)
    k, ke, ghe = khoa_cua(data, "Cai tu 12")[0], khoa_cua(data, "Cai ke")[0], khoa_cua(data, "Cai ghe go")[0]
    chung, rieng = ["A-501", "F0001", 5], ["A-700", "F0001", 7]
    ghi(os.path.join(data, "SCOPE.banve-1.json"), {"rows": [
        {"Khóa": k, "Bản vẽ hiệu lực": [chung, rieng]}, {"Khóa": ke, "Bản vẽ hiệu lực": [chung]}, {"Khóa": ghe, "Bản vẽ hiệu lực": [chung, rieng]}]})
    td_ok("docsau", goc, "--doichieu", "2")
    ds = doc_json(goc, "_docsau.json")
    n1 = [n for n, cs in ds["so_nhom"].items() if k in cs][0]
    # nhóm _chung: 2 dòng TRANG_QS cùng trang/món/nguồn; dòng riêng thắng cột chung
    ghi(os.path.join(data, "TRANG_QS.docsau-1.json"), {"rows": [
        {"_chung": {"Khóa trang": "F0001|5", "Chi tiết": "3", "Món": "Tu 12", "Cụm đọc": k, "Nguồn": "HÌNH", "Tờ · Chi tiết": [["A-501 CT3", "F0001", 5]],
                    "Crop": "5 --clip 0,0,0.5,0.5 --dpi 150", "Trạng thái": "CÓ"},
         "dong": [{"Trường": "Kích thước BV", "Giá trị": "900×450×2000; 450+450=900 ✓"}, {"Trường": "Có cánh", "Giá trị": "2 cánh", "Trạng thái": "KHÔNG THẤY"}]},
        {"Khóa trang": "F0001|5", "Chi tiết": "4", "Món": "Ke", "Trường": "Kệ/đợt", "Giá trị": "3 đợt", "Trạng thái": "CÓ", "Nguồn": "HÌNH",
         "Tờ · Chi tiết": [["A-501 CT4", "F0001", 5]]}]})
    out = td_ok("loc", goc, "TRANG_QS", "Món=Tu 12")
    assert out.startswith("2 dòng") and '"Trạng thái": "KHÔNG THẤY"' in out and '"Cụm đọc": "' + k in out, out
    rc, out = td("check", goc, "--den", "docsau")
    assert "TRANG_QS.docsau-1.json" not in out, "nhóm _chung đúng dạng không được báo lỗi: " + out[-800:]
    ghi(os.path.join(data, "QUAN_SAT.docsau-9.json"), {"rows": [{"_chung": {"Cụm đọc": k}, "dong": "sai", "Thừa": 1}]})
    rc, out = td("check", goc, "--den", "docsau")
    assert "QUAN_SAT.docsau-9.json dòng 1: cột lạ '_chung'" in out, out[-800:]
    os.remove(os.path.join(data, "QUAN_SAT.docsau-9.json"))
    # xemcum: nhận cả khóa dòng; tờ đã đọc / CHƯA; TRANG_QS của cụm (* đã gán); hợp đồng kiểm còn thiếu
    out = td_ok("xemcum", goc, k)
    assert f"== CỤM {k} · 1 dòng · profile CHƯA PHÂN LOẠI · nhóm đối chiếu {n1}" in out and "Cai tu 12" in out, out[:400]
    assert "[đã đọc] A-501 | F0001|5" in out and "[CHƯA]   A-700 | F0001|7" in out and "PDF F0001: " in out, out
    assert "* [F0001|5] CT 3 · Tu 12 · Kích thước BV = 900×450×2000" in out and "Ke · Kệ/đợt" not in out, out
    assert "QUAN_SAT (ghep + đối chiếu): 0 dòng" in out and "CÒN THIẾU: Mã hoàn thiện trên BV, Khu, KL theo BV" in out and "-- BOQ_MAP" in out, out
    rc, out = td("xemcum", goc, "khong!co")
    assert rc != 0 and "không phải cụm" in out, out
    # xemtrang: danh sách cần kiểm (món + trường), TRANG_QS; trang chưa có chữ thì nói rõ
    out = td_ok("xem-trang", goc, "F0001", "5")
    assert "CẦN KIỂM: 3 món · nhóm chủ 1" in out and k in out and ke in out and "cần: " in out, out
    assert "CT 3 · Tu 12 · Kích thước BV" in out and "chưa có chữ trang" in out, out
    # giao: nhóm trang chỉ cột TRANG_QS/PAGES/ISSUES; nhóm đối chiếu không có TRANG_QS; có khối việc, thư mục ảnh, không bắt đọc JSON.md
    out = td_ok("giao", goc, "1")
    assert "ĐỌC TRANG, nhóm 1" in out and "[TRANG_QS]" in out and "[QUAN_SAT]" not in out and "== Trang · Nhóm 1" in out, out
    assert "agent doc-trang" in out and "KHÔNG đọc 7d-docsau.md" in out and 'luu <GOC> 1 "<FID>|<trang>"' in out, out  # agent doc-trang: luật trong system prompt
    assert os.path.isdir(os.path.join(goc, "10_TENDER", "_png", "n1")) and "Bước [" not in out, out
    out = td_ok("giao", goc, n1)
    assert f"ĐỐI CHIẾU (không mở ảnh, trừ chỗ thiếu), nhóm {n1}" in out and "[QUAN_SAT]" in out and "[TRANG_QS]" not in out and f"== Đối chiếu · Nhóm {n1} (" in out and k in out, out
    assert "tool tự dừng trước khi output quá dài" in out and f"--nhom {n1}`" in out, out
    rc, out = td("giao", goc, "99")
    assert rc != 0 and "không có Nhóm 99" in out, out
    # Gemini quan sát in gọn: 1 dòng mỗi trường; không phải JSON thì in nguyên văn
    sys.path.insert(0, os.path.join(ROOT, "SKILL", "10-tender", "tool"))
    sys.modules.pop("docsau", None)
    import docsau
    g = docsau.gem_gon('```json\n{"Kính": {"value": "2 tấm", "status": "YES", "where": "D3 trái"}, "Gương": {"value": "", "status": "NOT VISIBLE"}}\n```', vat="Tu")
    assert g == "  Kính: 2 tấm [YES] @ D3 trái\n  Gương:  [NOT VISIBLE]", g
    assert docsau.gem_gon("xin lỗi", vat="Tu") == "xin lỗi" and docsau.gem_gon('["900", "?"]') == "so: 900, ?"
    assert docsau.gem_gon("LỖI agy: x") == "LỖI agy: x" and docsau.gem_gon("2 leaves", hoi="?") == "2 leaves"


@kiem(7, "mau")
def gd7_xemcum_trung_so_boq_cum_khac(tmp):
    """xemcum báo số trên trang = kích thước BOQ cụm khác (len 150 dưới WP-04 3727 ↔ bục L3727×H150); 600/3000 và số của chính cụm không báo."""
    sys.path.insert(0, os.path.join(ROOT, "SKILL", "10-tender", "tool"))
    sys.modules.pop("docsau", None)
    import docsau
    len_, buc, tu, xa = "S!31", "S!24", "S!21", "K!5"
    cmap = {c: {} for c in (len_, buc, tu, xa)}
    res = {"SCOPE": {len_: {"Kích thước BoQ": "H150"}, buc: {"Kích thước BoQ": "L3727×H150×W600"},
                     tu: {"Mô tả BOQ": "BF-01B cabinet W 1500 × H 3000 × D 600 mm, detail FUR-1523"}, xa: {"Kích thước BoQ": "L3727"}},
           "TRANG_QS": []}
    tq = [{"Khóa trang": "F1|7", "Cụm đọc": len_, "Giá trị": "len chân cao 150 dưới vùng WP-04 3727 (FUR-1523)"},
          {"Khóa trang": "F1|8", "Cụm đọc": len_, "Giá trị": "tấm 600 sát góc, cao tới CH 3000, len 150"},
          {"Khóa trang": "F1|9", "Cụm ứng viên": len_, "Giá trị": "dải 3727"}]
    ra = dict(docsau.trung_kt_cum_khac(res, cmap, len_, tq))
    assert list(ra) == [buc], ra  # tủ 600/3000 (bội 50) không báo; K!5 khác sheet, không cùng trang; dòng chỉ ứng viên không xét
    assert ra[buc] == [("F1|7", [150, 3727], "len chân cao 150 dưới vùng WP-04 3727 (FUR-1523)")], ra
    assert docsau._so_kt("FUR-1523 WD-01 SW3 F0004 12.5 mm 15×10 5%") == set()
    assert docsau._so_kt("L3727×H150×W600") == {3727, 150, 600} and docsau._so_kt("W1500 x D600") == {1500, 600}
    # số của chính cụm không tính: bục có 3727 thì dòng của bục không báo ngược về cụm len
    res["SCOPE"][len_]["Kích thước BoQ"] = "L3727×H150"
    assert docsau.trung_kt_cum_khac(res, cmap, len_, tq) == [], "số trùng thuộc kích thước của chính cụm → không báo"
    # cụm khác sheet mà cùng trang (theo TRANG_QS) thì có xét
    res["SCOPE"][len_]["Kích thước BoQ"] = "H150"
    res["TRANG_QS"] = [{"Khóa trang": "F1|7", "Cụm đọc": xa}]
    assert set(dict(docsau.trung_kt_cum_khac(res, cmap, len_, tq))) == {buc, xa}


@kiem(7, "mau")
def gd7_anh_gioi_han_pixel(tmp):
    import pymupdf
    pdf = os.path.join(tmp, "a3.pdf")
    with pymupdf.open() as doc:
        doc.new_page(width=1191, height=842)  # A3 ngang
        doc.save(pdf)
    png = os.path.join(tmp, "p.png")
    out = td_ok("anh", pdf, "1", png, "--dpi", "150")
    w, h = pymupdf.Pixmap(png).width, pymupdf.Pixmap(png).height
    assert max(w, h) <= 1000 and "dpi 150 →" in out, (w, h, out)
    out = td_ok("anh", pdf, "1", png, "--dpi", "400", "--clip", "0,0,0.5,0.5")
    w, h = pymupdf.Pixmap(png).width, pymupdf.Pixmap(png).height
    assert w * h <= 1_150_000 and max(w, h) <= 1568 and "dpi 400 →" in out, (w, h, out)
    out = td_ok("anh", pdf, "1", png, "--dpi", "200", "--clip", "0.4,0.4,0.5,0.5")  # vùng nhỏ: giữ dpi xin
    assert "giới hạn" not in out and abs(pymupdf.Pixmap(png).width - 1191 * 0.1 * 200 / 72) <= 2, out
    out = td_ok("anh", pdf, "1", png, "--dpi", "50")  # dưới ngưỡng: không đổi (giống pd.py)
    assert "giới hạn" not in out, out


@kiem(7, "mau")
def gd7_anh_duong_dan_dai(tmp):
    """Hồ sơ lồng sâu: đường dẫn PDF > 260 ký tự (GBIA 15/11 báo FileNotFoundError) vẫn đọc được."""
    import pymupdf
    if os.name != "nt":
        return
    thu_muc = os.path.join(os.path.abspath(tmp), *(["Thư mục hồ sơ lồng sâu tiếng Việt"] * 8))
    pdf = os.path.join(thu_muc, "ban ve.pdf")
    assert len(pdf) > 260, len(pdf)
    os.makedirs("\\\\?\\" + thu_muc)
    with pymupdf.open() as doc:
        doc.new_page(width=595, height=842).insert_text((72, 72), "FUR-4251 900 450")
        doc.save("\\\\?\\" + pdf)
    png = os.path.join(tmp, "dai.png")
    td_ok("anh", pdf, "1", png, "--dpi", "50")
    assert os.path.exists(png)
    assert "FUR-4251" in td_ok("chu", pdf, "1")


@kiem(7, "mau")
def gd7_neo_bat_so_sai_tren_trang_co_chu(tmp):
    goc, data = du_an_doc_sau(tmp)
    td_ok("docsau", goc)
    k = khoa_cua(data, "Cai tu 12")[0]
    ke = khoa_cua(data, "Cai ke")[0]
    chu = "A-101 PLAN\n" + "\n".join(str(x) for x in (900, 450, 2000, 300, 600, 750, 1200, 1500, 1800, 2100, 2400)) + "\nWD-01 PT-02\n"
    ghi(os.path.join(data, "_text", "F0001.json"), {"ck": "x", "pages": [{"text": chu, "so": "A-101", "ten": "PLAN", "lop": "CÓ"}, {"text": "khong co gi o day " * 3, "so": "A-102", "ten": "", "lop": "CÓ"}]})
    ghi(os.path.join(data, "QUAN_SAT.docsau-1.json"), {"rows": [dong_qs(k, "Kích thước BV", "900×450×2000"), dong_qs(ke, "Kích thước BV", "900×777×2000"),
                                                               dong_qs(k, "Mã hoàn thiện trên BV", "WD-01"), dong_qs(ke, "Mã hoàn thiện trên BV", "PT-02"), dong_qs(ke, "Mã hoàn thiện trên BV", "WD-09")]})
    ghi(os.path.join(data, "SCOPE.docsau-1.json"), {"rows": [{"Khóa": k, "Bản vẽ đối chứng": [["A-101", "F0001", 1]]}, {"Khóa": ke, "Bản vẽ đối chứng": [["A-101", "F0001", 2]]}]})
    out = td_ok("neo", goc)
    n = doc_json(goc, "_neo.json")
    ly = " | ".join(l["ly_do"] for l in n["lech"])
    assert "777" in ly, out[-900:]
    assert "WD-09" in ly, out[-900:]
    assert "không có số tờ A-101" in ly, "link trỏ tờ khác phải LỆCH: " + out[-900:]
    assert n["theo_kieu"]["kt"]["CÓ NEO"] == 1, n["theo_kieu"]
    rc, x = td("check", goc, "--den", "docsau")
    assert "NEO LỆCH" in x, x[-500:]
    # link đổi: phải nhắc chạy lại, không in kết quả cũ
    ghi(os.path.join(data, "SCOPE.docsau-1.json"), {"rows": [{"Khóa": k, "Bản vẽ đối chứng": [["A-101", "F0001", 2]]}]})
    rc, x = td("check", goc, "--den", "docsau")
    assert "chạy lại lệnh neo" in x and "NEO LỆCH" not in x, x[-500:]


@kiem(7, "mau")
def gd7_build_co_doc_sau(tmp):
    import glob
    import openpyxl
    goc, data = du_an_doc_sau(tmp)
    ghi(os.path.join(data, "SCOPE.doichieu.json"), {"rows": [{"_loc": {"Khóa": "."}, "Trạng thái": "Base"}]})
    td_ok("docsau", goc)
    ke = khoa_cua(data, "Cai ke")
    ghi(os.path.join(data, "SCOPE.docsau-1.json"), {"rows": [{"Khóa": ke[0], "Kích thước BV": "900×450×2000", "Bản vẽ đối chứng": [["A-101", "F0001", 1]], "Phạm vi nhà máy": "TRONG SCOPE – mộc"}]})
    ghi(os.path.join(data, "QUAN_SAT.docsau-1.json"), {"rows": [dong_qs(ke[0], t, v) for t, v in (("Kích thước BV", "900×450×2000"), ("Mã hoàn thiện trên BV", "WD-01"), ("Khu", "SK-01"))]})
    ghi(os.path.join(data, "BOQ_MAP.docsau-1.json"), {"rows": [{"Khóa KL": f"{ke[0]}|(cả dòng)", "KL theo BV": 3}, {"Khóa KL": f"{ke[1]}|(cả dòng)", "KL theo BV": 4}]})
    ghi(os.path.join(data, "ASK_USER.tincay.json"), {"rows": [{"ID": "A01", "Câu hỏi": "Tính hay loại trừ?"}]})
    ghi(os.path.join(data, "RFI_LOG.tincay.json"), {"rows": [{"RFI": "RFI-01", "Câu hỏi": "Kích thước?", "Trạng thái": "Nháp"}]})
    td_ok("tincay", goc)
    assert doc_json(goc, "_tincay.json")["muc"][ke[0]] == "TB"
    td_ok("build", goc)
    f = file_track(goc)
    wb = openpyxl.load_workbook(f)
    an = {x for x in wb.sheetnames if wb[x].sheet_state == "hidden"}
    assert {"QUAN_SAT", "BOQ_MAP"} <= an, wb.sheetnames
    assert {"ISSUES", "RFI_LOG", "ASK_USER"} <= set(wb.sheetnames) - an, wb.sheetnames
    ws = wb["BOQ_TONGHOP"]
    c = {x.value: x.column for x in ws[1]}
    dong = {ws.cell(r, 1).value: r for r in range(2, ws.max_row + 1)}
    for k in ke:  # dòng thành viên nhận kết quả của đại diện
        assert ws.cell(dong[k], c["Kích thước BV"]).value == "900×450×2000", k
        assert ws.cell(dong[k], c["Độ tin cậy"]).value == "TB", k
    assert ws.cell(dong[ke[0]], c["Phạm vi nhà máy"]).value == "TRONG SCOPE – mộc"
    assert ws.cell(dong[ke[0]], c["KL theo BV"]).value == 3 and ws.cell(dong[ke[0]], c["Lệch KL"]).value == 2, "BOQ 1, BV 3"
    assert ws.cell(dong[ke[1]], c["Lệch KL"]).value == 0
    d = "\n".join(str(x.value) for r in wb["DASHBOARD"].iter_rows() for x in r if x.value is not None)
    assert "ĐỌC SÂU" in d and "Tính hay loại trừ?" in d, d[-500:]
    # sửa tay giữ qua build, không bị dòng đại diện đè
    sc = wb["SCOPE"]
    h = {x.value: x.column for x in sc[1]}
    r_ = next(r for r in range(2, sc.max_row + 1) if sc.cell(r, 1).value == ke[1])
    sc.cell(r_, h["Kích thước BV"], "800×400×1000")
    wa = wb["ASK_USER"]
    wa.cell(2, [x.value for x in wa[1]].index("Trả lời") + 1, "Tính")
    wb.save(f)
    td_ok("build", goc, "--cdt")
    wb = openpyxl.load_workbook(f)
    ws = wb["BOQ_TONGHOP"]
    assert ws.cell(dong[ke[1]], c["Kích thước BV"]).value == "800×400×1000" and ws.cell(dong[ke[0]], c["Kích thước BV"]).value == "900×450×2000"
    assert wb["ASK_USER"].cell(2, [x.value for x in wb["ASK_USER"][1]].index("Trả lời") + 1).value == "Tính"
    # bản gửi CĐT không lộ đọc sâu
    wc = openpyxl.load_workbook(glob.glob(os.path.join(goc, "10_TENDER", "04_out", "T_BOQ_*_CDT.xlsx"))[0])
    nd = {x.value for w in wc.worksheets for r in w.iter_rows() for x in r if isinstance(x.value, str)}
    lo = nd & {"Độ tin cậy", "Kích thước BV", "Giả định tính giá", "Tính hay loại trừ?", "900×450×2000"}
    assert not lo, lo
    assert not {"QUAN_SAT", "ISSUES", "ASK_USER", "RFI_LOG"} & set(wc.sheetnames)


def _nap_tool():
    """Nạp td/docsau/kiem_boq/code_id trong tiến trình (kiểm hàm thuần, không qua CLI)."""
    for d in (os.path.join(ROOT, "SKILL", "10-tender", "tool"), os.path.join(ROOT, "SKILL", "_core")):
        if d not in sys.path:
            sys.path.insert(0, d)
    import td as td_mod, docsau, kiem_boq, code_id
    return td_mod, docsau, kiem_boq, code_id


@kiem(7, "mau")
def gd7_profile_phu_kien(tmp):
    """01/12: HẠNG MỤC PHỤ KIỆN (HW.DO 'Cửa', HW.FU 'Đồ nội thất', HW.OT) vào nhóm PHU_KIEN, không vào CUA/LOOSE; so tên theo NFC."""
    import unicodedata
    _, docsau, _, _ = _nap_tool()
    prof = docsau.nap_profile()
    bm = json.load(open(os.path.join(ROOT, "_MASTER", "code_id", "bang_ma.json"), encoding="utf-8"))["rows"]
    pc = lambda c3: docsau.profile_cum(prof, {"Mã cấp 3": c3})
    for ma in ("HW.DO", "HW.FU", "HW.OT"):  # tên lấy nguyên từ bang_ma (HW.OT dựng kiểu NFD)
        c3 = next(r["cap3"] for r in bm if r["ma"] == ma)
        assert pc(c3) == "PHU_KIEN", (ma, pc(c3))
    assert pc("Công tác cửa gỗ") == "CUA" and pc("Loose sản xuất - Bàn") == "LOOSE" and pc("Biển hiệu") == "MUA"
    ten = {unicodedata.normalize("NFC", r["cap3"]) for r in bm}
    tat = [unicodedata.normalize("NFC", c) for x in prof["profile"].values() for c in x["cap3"]]
    assert len(tat) == len(set(tat)), "cap3 trùng giữa 2 profile"
    assert not [c for c in tat if c not in ten], [c for c in tat if c not in ten]


@kiem(7, "mau")
def gd7_boq_moi_xoa_dai_dien_cum(tmp):
    """01/12: BOQ bản mới xóa dòng đại diện cụm -> cụm chuyển sang dòng còn lại (QUAN_SAT, ISSUES, _gemini_so, ô cấp cụm giữ);
    cụm mất hết dòng -> bỏ khỏi _docsau.json để check báo QUAN_SAT mồ côi ngay."""
    import contextlib
    import io
    td_mod, docsau, _, _ = _nap_tool()

    class FP:
        d, cfg = tmp, {"boq": "x.xlsx"}
        def f(self, n):
            return os.path.join(tmp, n)
    p = FP()
    W = lambda fn, o: (os.makedirs(os.path.dirname(os.path.join(tmp, fn)), exist_ok=True), ghi(os.path.join(tmp, fn), o))
    R = lambda fn: json.load(open(os.path.join(tmp, fn), encoding="utf-8"))
    dong = lambda k, muc, mo="Tu ao go": {"Khóa": k, "Sheet": "S", "Item": "", "Vùng": "V", "Nhóm": "N", "Mục phụ": muc, "Mô tả BOQ": mo,
                                          "ĐV": "cái", "KL BOQ": 1, "Mã phòng": "SK-01:1", "Ghi chú BOQ": ""}
    cu = [dong("S!5", "A"), dong("S!6", "B"), dong("S!7", "C"), dong("S!9", "D", "Ke sach"), dong("S!11", "E", "Ban tra")]
    moi = [dong("S!5", "B"), dong("S!6", "C"), dong("S!8", "D", "Ke sach")]  # xóa S!5 (đại diện cụm 3 dòng) và S!11 (cụm 1 dòng)
    W("SCOPE.boq-tool.json", {"rows": cu})
    W("_docsau.json", {"phien_ban": 3, "cum": {"S!5": {"khoa": ["S!5", "S!6", "S!7"]}, "S!9": {"khoa": ["S!9"]}, "S!11": {"khoa": ["S!11"]}}})
    W("SCOPE.docsau-tool.json", {"rows": [{"Khóa": k, "Cụm đọc": c} for k, c in (("S!5", "S!5"), ("S!6", "S!5"), ("S!7", "S!5"), ("S!9", "S!9"), ("S!11", "S!11"))]})
    W("SCOPE.docsau-1.json", {"rows": [{"Khóa": "S!5", "Kích thước BV": "600x400", "Mã hoàn thiện": "WD-01", "Trạng thái": "Base"},
                                       {"Khóa": "S!6", "Mã hoàn thiện": "WD-09"}]})
    W("SCOPE.tincay-tool.json", {"rows": [{"Khóa": k, "Độ tin cậy": "CAO"} for k in ("S!5", "S!6", "S!7", "S!9", "S!11")]})
    W("QUAN_SAT.docsau-1.json", {"rows": [
        {"Cụm đọc": "S!5", "Trường": "Kích thước BV", "Trạng thái": "CÓ", "Giá trị": "600x400", "Nguồn": "HÌNH", "Tờ · Chi tiết": "A-501"},
        {"_chung": {"Cụm đọc": "S!9", "Nguồn": "HÌNH", "Tờ · Chi tiết": "A-502"}, "dong": [{"Trường": "Khu", "Trạng thái": "CÓ", "Giá trị": "SK-01"}]},
        {"Cụm đọc": "S!11", "Trường": "Khu", "Trạng thái": "CÓ", "Giá trị": "SK-01", "Nguồn": "HÌNH", "Tờ · Chi tiết": "A-503"}]})
    W("ISSUES.tincay.json", {"rows": [{"ID": "D01", "Cụm đọc": "S!5", "Nội dung": "lệch ở S!5"}]})
    W("_gemini_so/S!5.json", {"so": [600]})
    W("_gemini_so/S!9.json", {"so": [900]})
    out = io.StringIO()
    with contextlib.redirect_stdout(out):
        td_mod.chuyen_dot_boq(p, cu, moi, thu=True)
        assert R("_docsau.json")["cum"]["S!5"]["khoa"] == ["S!5", "S!6", "S!7"], "--thu không được ghi"
        td_mod.chuyen_dot_boq(p, cu, moi)
    assert "S!5 → S!5" in out.getvalue(), out.getvalue()[-500:]
    ds = R("_docsau.json")["cum"]
    assert ds == {"S!5": {"khoa": ["S!5", "S!6"]}, "S!8": {"khoa": ["S!8"]}}, ds
    qs = R("QUAN_SAT.docsau-1.json")["rows"]
    assert qs[0]["Cụm đọc"] == "S!5" and qs[1]["_chung"]["Cụm đọc"] == "S!8" and "đã xóa" in qs[2]["Cụm đọc"], qs
    iss = R("ISSUES.tincay.json")["rows"][0]
    assert iss["Cụm đọc"] == "S!5" and "S!5" in iss["Nội dung"], iss
    sc = {r["Khóa"]: r for r in R("SCOPE.docsau-1.json")["rows"]}
    assert sc == {"S!5": {"Khóa": "S!5", "Mã hoàn thiện": "WD-09", "Kích thước BV": "600x400"}}, sc  # ô riêng của dòng còn lại thắng; Trạng thái dòng xóa không theo
    assert {r["Khóa"]: r["Cụm đọc"] for r in R("SCOPE.docsau-tool.json")["rows"]} == {"S!5": "S!5", "S!6": "S!5", "S!8": "S!8"}
    assert sorted(os.listdir(os.path.join(tmp, "_gemini_so"))) == ["S!5.json", "S!8.json"]
    W("SCOPE.boq-tool.json", {"rows": moi})
    res, _ = td_mod.merge(p)
    assert res["SCOPE"]["S!6"].get("Kích thước BV") == "600x400", res["SCOPE"]["S!6"]
    e, x = docsau.kiem(p, res, ["tincay"])
    assert any("không còn trong _docsau.json" in t and "dòng 11" in t for t in x), x  # cụm S!11 mất hết dòng: báo ngay, không chờ docsau
    assert not any("'S!5'" in t or "'S!8'" in t for t in x), x


@kiem(7, "mau")
def gd7_check_tin_cay_lech_trong_cum(tmp):
    """01/12: check báo XEM khi các dòng cùng cụm có Độ tin cậy khác nhau (7e phải ghi cho mọi Khóa)."""
    td_mod, docsau, _, _ = _nap_tool()

    class FP:
        d, cfg = tmp, {}
        def f(self, n):
            return os.path.join(tmp, n)
    p = FP()
    ghi(os.path.join(tmp, "_docsau.json"), {"phien_ban": 3, "cum": {"S!5": {"khoa": ["S!5", "S!6"]}}})
    ghi(os.path.join(tmp, "SCOPE.boq-tool.json"), {"rows": [{"Khóa": "S!5", "Sheet": "S"}, {"Khóa": "S!6", "Sheet": "S"}]})
    ghi(os.path.join(tmp, "SCOPE.tincay-tool.json"), {"rows": [{"Khóa": "S!5", "Độ tin cậy": "CAO"}, {"Khóa": "S!6", "Độ tin cậy": "CAO"}]})
    _, x = docsau.kiem(p, td_mod.merge(p)[0], ["tincay"])
    assert not any("Độ tin cậy khác nhau" in t for t in x), x
    ghi(os.path.join(tmp, "SCOPE.tincay.json"), {"rows": [{"Khóa": "S!6", "Độ tin cậy": "THAP"}]})
    _, x = docsau.kiem(p, td_mod.merge(p)[0], ["tincay"])
    assert any("Độ tin cậy khác nhau" in t and "S!5" in t for t in x), x


@kiem(9, "mau")
def gd9_kiem_boq_file_rieng_va_ghi_tam(tmp):
    """01/12: kiem_boq ghi VIEC_MO.kiemboq-tool.json (không trùng nhóm 2 bước 7); tên cũ chỉ xóa khi toàn dòng kiem_boq;
    kiem_boq và code_id.ghi_nho_local ghi tạm rồi thay."""
    import contextlib
    import io
    td_mod, _, kiem_boq, code_id = _nap_tool()
    assert td_mod.file_buoc(kiem_boq.FILE_VIEC_MO) == ("VIEC_MO", "kiemboq-tool", "kiemboq-tool", 0)
    cu = os.path.join(tmp, kiem_boq.FILE_VIEC_MO_CU)
    with contextlib.redirect_stdout(io.StringIO()):
        ghi(cu, {"rows": [{"Liên quan": "K1", "Nội dung": kiem_boq.DAU_KIEM + " thấy 2 chỗ"}]})
        assert kiem_boq.bo_file_cu(tmp) and not os.path.exists(cu)
        ghi(cu, {"rows": [{"Liên quan": "TCQ 12", "Nội dung": "câu nhóm 2 của LLM"}]})
        assert not kiem_boq.bo_file_cu(tmp) and os.path.exists(cu)
    os.remove(cu)
    kiem_boq.ghi_json(os.path.join(tmp, "a.json"), {"rows": []})
    os.environ["TD_CODE_ID_DIR"] = tmp
    goc_tm, goc_doc = code_id.thu_muc, code_id._doc
    code_id.thu_muc = lambda: tmp
    code_id._doc = lambda fn: json.load(open(os.path.join(tmp, fn), encoding="utf-8")) if os.path.exists(os.path.join(tmp, fn)) else None
    try:
        assert code_id.ghi_nho_local({"Mô tả BOQ": "Tu ao go soi", "Nhóm": "N", "Mục phụ": "A"}, "FU.WA", "MAU")
    finally:
        code_id.thu_muc, code_id._doc = goc_tm, goc_doc
    assert sorted(os.listdir(tmp)) == ["a.json", "nho_local.json"], os.listdir(tmp)


# ---------------------------------------------------------------- Kiemke lọc nhiều lớp (plan DOCS\PLAN_KIEMKE-LOC-NHIEU-LOP_2026-12-01.md)
class _PT:
    """P giả cho hàm thuần: chỉ thư mục _data + cấu hình."""
    def __init__(self, d, cfg=None):
        self.d, self.cfg, self.goc, self.inp = d, cfg or {}, d, d

    def f(self, n):
        return os.path.join(self.d, n)


@kiem("KL1", "mau")
def kl1_cot_moi_trong_form(tmp):
    """P1: COT.json có Nguồn vai trò (DS 7 giá trị), Cờ vai trò (CHU), Thay thế cho nhận kiemke-tool; pull_user bỏ 2 cột máy tính."""
    td_mod = _nap_tool()[0]
    c = td_mod.SHEETS["FILE_INDEX"]["cot"]
    assert c["Nguồn vai trò"]["kieu"] == "DS" and c["Nguồn vai trò"]["buoc"] == ["kiemke-tool"], c.get("Nguồn vai trò")
    assert c["Nguồn vai trò"]["ds"] == ["User", "LLM", "Cấu hình", "Luật riêng", "Cấu trúc", "Luật chung", "Trang 1"]
    assert c["Cờ vai trò"] == {"kieu": "CHU", "buoc": ["kiemke-tool"]}, c.get("Cờ vai trò")
    assert "kiemke-tool" in c["Thay thế cho"]["buoc"] and "kiemke" in c["Thay thế cho"]["buoc"]
    assert {"Nguồn vai trò", "Cờ vai trò", "Nguồn phân loại", "Cờ phân loại", "Cờ bên"} <= set(td_mod.COT_TU_TINH)
    assert not hasattr(td_mod, "COT_PHANLOAI_TU_TINH")


@kiem("KL1", "mau")
def kl1_merge_nguon_va_co_vai_tro(tmp):
    """P1 (plan mục 3): user → User, không cờ; LLM trùng nháp → giữ cờ máy; LLM khác nháp → XEM: <nguồn> nói <vai trò>; (xóa) → bỏ Nguồn."""
    td_mod = _nap_tool()[0]
    p = _PT(tmp)
    ghi(p.f("FILE_INDEX.kiemke-tool.json"), {"rows": [
        {"ID": "F1", "Vai trò": "Chính", "Nguồn vai trò": "Luật chung", "Cờ vai trò": "Luật chưa duyệt"},
        {"ID": "F2", "Vai trò": "Chính", "Nguồn vai trò": "Cấu trúc"},
        {"ID": "F3", "Vai trò": "Tham khảo", "Nguồn vai trò": "Luật chung", "Cờ vai trò": "Luật chưa duyệt"},
        {"ID": "F4", "Vai trò": "Chính", "Nguồn vai trò": "Cấu hình", "Cờ vai trò": "XEM: Cấu trúc nói Bản cũ/Trùng"},
        {"ID": "F5", "Loại": "msg"},
        {"ID": "F6", "Vai trò": "Làm rõ", "Nguồn vai trò": "Luật riêng"}]})
    ghi(p.f("FILE_INDEX.kiemke.json"), {"rows": [
        {"ID": "F1", "Vai trò": "Chính"},
        {"ID": "F2", "Vai trò": "Bản cũ/Trùng"},
        {"ID": "F3", "Vai trò": "Chính"},
        {"ID": "F4", "Vai trò": "(xóa)"},
        {"ID": "F5", "Vai trò": "Mail"}]})
    ghi(p.f("FILE_INDEX.user.json"), {"rows": [{"ID": "F3", "Vai trò": "Chính"}]})
    fi = td_mod.merge(p)[0]["FILE_INDEX"]
    xem = lambda f: (fi[f].get("Nguồn vai trò"), fi[f].get("Cờ vai trò"))
    assert xem("F1") == ("LLM", "Luật chưa duyệt"), fi["F1"]
    assert xem("F2") == ("LLM", "XEM: Cấu trúc nói Chính"), fi["F2"]
    assert xem("F3") == ("User", None), fi["F3"]
    assert "Vai trò" not in fi["F4"] and "Nguồn vai trò" not in fi["F4"] and "Cờ vai trò" not in fi["F4"], fi["F4"]
    assert xem("F5") == ("LLM", None), fi["F5"]
    assert xem("F6") == ("Luật riêng", None), fi["F6"]


@kiem("KL1", "mau")
def kl1_cong_pdf_thieu_vai_tro(tmp):
    """P1 L6: PDF chưa có vai trò không vào pdf_rows (trang/tim/ungvien/docsau/dwg_trang); trang và docsau báo."""
    goc = dung_mau(tmp)
    td_ok("kiemke", goc)
    td_mod, docsau, _, _ = _nap_tool()
    assert "" not in td_mod.VT_DOC
    res = td_mod.merge(td_mod.P(goc))[0]
    assert td_mod.pdf_rows(res) == {}, td_mod.pdf_rows(res)
    out = td_ok("trang", goc)
    assert "chưa có vai trò" in out and "HSMT/spec.pdf" in out and "không đọc được" not in out, out
    ghi(td_mod.P(goc).f("_docsau.json"), {"phien_ban": 3, "cum": {"S!5": {"khoa": ["S!5"]}}})  # dòng ĐÃ LOẠI chỉ in khi đã có docsau
    _, x = docsau.kiem(td_mod.P(goc), res, ["kiemke"])
    assert any("ĐÃ LOẠI khỏi đọc" in t and "chưa có vai trò" in t for t in x), x


@kiem("KL1", "mau")
def kl1_to_mau_o_vai_tro_khi_co_co(tmp):
    """P1: write_reg tô MAU_CO ô Vai trò của FILE_INDEX khi Cờ vai trò khác rỗng."""
    import openpyxl
    td_mod = _nap_tool()[0]
    wb = openpyxl.Workbook()
    rows = [{"ID": "F1", "Vai trò": "Chính", "Cờ vai trò": "XEM: Cấu trúc nói Bản cũ/Trùng"}, {"ID": "F2", "Vai trò": "Chính"}]
    ws = td_mod.write_reg(wb, "FILE_INDEX", rows, _PT(tmp), {}, {})
    c = td_mod.cols_of("FILE_INDEX").index("Vai trò") + 1
    assert str(ws.cell(row=2, column=c).fill.fgColor.rgb).endswith(td_mod.MAU_CO), ws.cell(row=2, column=c).fill.fgColor.rgb
    assert ws.cell(row=3, column=c).fill.fill_type is None

def _may_tren_mau(ten, kho=False):
    """Chạy các lớp máy trên bộ mẫu kiemke_mau\\<ten>.json (không cần hồ sơ thật) -> (máy, dòng mẫu theo ID).
    kho=False: chỉ luật chung chuyển từ code cũ (vai_tro_doan) — phép kiểm P2 không đổi khi kho chung lớn lên; kho=True: cả kho hiện tại."""
    td_mod = _nap_tool()[0]
    m = json.load(open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "kiemke_mau", ten + ".json"), encoding="utf-8"))
    rows = [{k: v for k, v in r.items() if not k.endswith("cuối")} for r in m["rows"]]
    chung = td_mod.nap_luat()[0]
    luat = (chung if kho else [l for l in chung if l.get("tu_du_an") == "(code cũ)"], [])
    return td_mod.gan_vai_tro_may(rows, m["ck"], m["cfg"], crc_dia=lambda r: m["ck"].get(r["ID"], {}).get("crc"), luat=luat), {r["ID"]: r for r in m["rows"]}


@kiem("KL2", "mau")
def kl2_ten_chuan_va_thu_tu(tmp):
    """P2 (plan mục 2 L3, 4b): tên chuẩn bắt buộc dấu tách, giữ số; (gốc) = 999 chỉ trong L3; cũ→mới: số đợt → ngày → batch."""
    td_mod = _nap_tool()[0]
    tc = td_mod.ten_chuan
    giu = ["floor1.pdf", "floor2.pdf", "preview.pdf", "x_review.pdf", "x_revised.pdf", "lv1.pdf", "tcq.05.pdf", "tcq.01-replied.xlsx"]
    for t in giu:
        assert tc(t) == t, (t, tc(t))
    assert tc("Floor1.PDF") == "floor1.pdf"
    bo = {"x_Rev-05.pdf": "x.pdf", "A REV.00.pdf": "a.pdf", "b_rev01.xlsx": "b.xlsx", "c_rev_final.pdf": "c.pdf",
          "tcq.05-replied-updated.pdf": "tcq.05-replied.pdf", "d-final.xlsx": "d.xlsx", "e_v2.pdf": "e.pdf", "f r3.pdf": "f.pdf"}
    for a, b in bo.items():
        assert tc(a) == b, (a, tc(a), b)
    k = td_mod.khoa_l3
    assert k({"Đường dẫn": "a.xlsx"})[0] == 999 and td_mod.dot_of("a.xlsx")[2] == 0
    assert k({"Đường dẫn": "3.261010_TCQ01/a.xlsx"})[:2] == (3, "2026-10-10")
    assert k({"Đường dẫn": "261106_Lan2/x/a.pdf"})[:2] == (999, "2026-11-06")
    assert k({"Đường dẫn": "01. HSMT/Approved - Batch 2/a.pdf"})[2] == 2
    so = td_mod.so_l3
    assert so((3, "2026-10-10", None), (7, "2026-10-01", None)) == -1  # số đợt thắng ngày
    assert so((999, "2026-10-27", None), (999, "2026-11-06", None)) == -1
    assert so((1, None, 2), (999, None, 1)) == 1  # stt 999 không so, rơi xuống batch
    assert so((999, None, None), (3, "2026-10-10", None)) == 0  # (gốc) không ngày: không xếp được


def _du_an_l3(tmp):
    goc = os.path.join(tmp, "DA")
    inp = os.path.join(goc, "hoso")
    for rel, nd in [("1.261001_HSMT/boq.xlsx", b"boq"), ("1.261001_HSMT/a.pdf", b"AAA"), ("2.261010_ADD01/a_copy.pdf", b"AAA"),
                    ("1.261001_HSMT/p1/pre.pdf", b"PRE"), ("1.261001_HSMT/p2/pre.pdf", b"PRE"),
                    ("1.261001_HSMT/x.pdf", b"XXXX"),
                    ("1.261001_HSMT/Batch 1/ID-L01-101.pdf", b"b1"), ("1.261001_HSMT/Batch 2/ID-L01-101.pdf", b"b2 moi"),
                    ("Bo A/ID-L01-102.pdf", b"c1"), ("Bo B/ID-L01-102.pdf", b"c2 khac"),
                    ("3.261010_TCQ01/P tcq.xlsx", b"t1"), ("4.261015_TCQ02/P tcq.xlsx", b"t22"), ("5.261020_TCQ03/P tcq.xlsx", b"t333"),
                    ("4.261015_TCQ02/tcq.05-replied.pdf", b"r1"), ("5.261020_TCQ03/tcq.05-replied-updated.pdf", b"r2 moi"),
                    ("tcq_takenote.xlsx", b"tn moi"), ("3.261010_TCQ01/tcq_takenote.xlsx", b"tn"),
                    ("1.261001_HSMT/m/hvac/h.pdf", b"HV"), ("2.261010_ADD01/m/hvac/h.pdf", b"HV")]:
        tao_file(inp, rel, nd)
    with zipfile.ZipFile(os.path.join(inp, "2.261010_ADD01", "bo.zip"), "w") as z:
        z.writestr("trong/x2.pdf", b"XXXX")
    td_ok("init", goc, "--input", "hoso", "--boq", "1.261001_HSMT/boq.xlsx", "--tcq", "5.261020_TCQ03/P tcq.xlsx",
          "--takenote", "tcq_takenote.xlsx", "--du-an", "T")
    td_ok("kiemke", goc)
    rows = doc_index(goc)
    return {(r["Đường dẫn"] + ("::" + r["Trong zip"] if r.get("Trong zip") else "")): r for r in rows}


@kiem("KL2", "mau")
def kl2_l1_l3_tren_du_an_gia(tmp):
    """P2: L1 cấu hình; L3 trùng nội dung khác đợt (giữ bản đầu, md5 và đĩa↔zip qua CRC), cùng đợt không đụng; Số BV theo batch;
    không xếp được → cờ XEM không vai trò; chuỗi tên chuẩn có mốc _cauhinh; không đè Ngoài scope; lớp thấp khác → XEM."""
    f = _du_an_l3(tmp)
    vt = lambda k: (f[k].get("Vai trò"), f[k].get("Nguồn vai trò"))
    assert vt("1.261001_HSMT/boq.xlsx") == ("Chính", "Cấu hình"), f["1.261001_HSMT/boq.xlsx"]
    assert vt("2.261010_ADD01/a_copy.pdf") == ("Bản cũ/Trùng", "Cấu trúc"), f["2.261010_ADD01/a_copy.pdf"]
    assert f["1.261001_HSMT/a.pdf"].get("Vai trò") is None, f["1.261001_HSMT/a.pdf"]
    assert f["1.261001_HSMT/p1/pre.pdf"].get("Vai trò") is None and f["1.261001_HSMT/p2/pre.pdf"].get("Vai trò") is None
    z = f["2.261010_ADD01/bo.zip::trong/x2.pdf"]
    assert (z.get("Vai trò"), z.get("Nguồn vai trò")) == ("Bản cũ/Trùng", "Cấu trúc") and f["1.261001_HSMT/x.pdf"]["ID"] in z.get("Ghi chú", ""), z
    b1, b2 = f["1.261001_HSMT/Batch 1/ID-L01-101.pdf"], f["1.261001_HSMT/Batch 2/ID-L01-101.pdf"]
    assert (b1.get("Vai trò"), b2.get("Vai trò"), b2.get("Thay thế cho")) == ("Bản cũ/Trùng", "Bổ sung/Thay thế", b1["ID"]), (b1, b2)
    for k in ("Bo A/ID-L01-102.pdf", "Bo B/ID-L01-102.pdf"):
        assert f[k].get("Vai trò") is None and f[k].get("Cờ vai trò", "").startswith("XEM"), f[k]
    t1, t2, t3 = (f[f"{d}/P tcq.xlsx"] for d in ("3.261010_TCQ01", "4.261015_TCQ02", "5.261020_TCQ03"))
    assert (t3.get("Vai trò"), t3.get("Nguồn vai trò")) == ("Làm rõ", "Cấu hình"), t3
    assert t3.get("Thay thế cho") == f"{t1['ID']}, {t2['ID']}", t3
    for t in (t1, t2):
        assert (t.get("Vai trò"), t.get("Nguồn vai trò")) == ("Bản cũ/Trùng", "Cấu trúc"), t
        assert t.get("Cờ vai trò") == "XEM: Luật chung nói Làm rõ", t
    r1, r2 = f["4.261015_TCQ02/tcq.05-replied.pdf"], f["5.261020_TCQ03/tcq.05-replied-updated.pdf"]
    assert (r1.get("Vai trò"), r2.get("Vai trò"), r2.get("Thay thế cho")) == ("Bản cũ/Trùng", "Làm rõ", r1["ID"]), (r1, r2)
    n_goc, n_cu = f["tcq_takenote.xlsx"], f["3.261010_TCQ01/tcq_takenote.xlsx"]
    assert (n_goc.get("Vai trò"), n_cu.get("Vai trò")) == ("Làm rõ", "Bản cũ/Trùng"), (n_goc, n_cu)
    assert "XEM" in n_goc.get("Cờ vai trò", ""), n_goc  # (gốc) = 999, không ngày: mốc _cauhinh không chắc là mới nhất
    h2 = f["2.261010_ADD01/m/hvac/h.pdf"]
    assert (h2.get("Vai trò"), h2.get("Nguồn vai trò")) == ("Ngoài scope", "Luật chung"), h2


@kiem("KL2", "mau")
def kl2_do_tren_mau_gbia_sofitel_blanca(tmp):
    """P2 đo (plan mục 4b, 'P2 riêng'): GBIA L1+L3 = 5/9 dòng LLM (F0001, F0007, F0008, F0014, F0015);
    SOFITEL chuỗi tên chuẩn sửa 8/9 lỗi máy cũ (F0607 để L5); Blanca trùng nội dung khác đợt 219 file, đúng hết."""
    may, mau = _may_tren_mau("GBIA_VVIP")
    for fid in ("F0001", "F0007", "F0008", "F0014", "F0015"):
        assert may.get(fid, {}).get("Vai trò") == mau[fid]["Vai trò cuối"], (fid, may.get(fid), mau[fid]["Vai trò cuối"])
    assert may["F0014"].get("Thay thế cho") == "F0007" and may["F0015"].get("Thay thế cho") == "F0008", (may["F0014"], may["F0015"])
    sai = {f: (x.get("Vai trò"), mau[f]["Vai trò cuối"]) for f, x in may.items() if x.get("Vai trò") and x["Vai trò"] != mau[f]["Vai trò cuối"]}
    assert not sai, sai
    may, mau = _may_tren_mau("SOFITEL")
    for fid in ("F0610", "F0633", "F1150", "F1162", "F1166", "F1174", "F0634", "F1161"):
        assert may.get(fid, {}).get("Vai trò") == "Bản cũ/Trùng", (fid, may.get(fid))
    assert may["F0604"]["Vai trò"] == "Làm rõ" and may["F1165"]["Vai trò"] == "Làm rõ" and may["F1165"].get("Thay thế cho") == "F1161"
    assert may["F0002"]["Vai trò"] == "Làm rõ" and "XEM" in may["F0002"].get("Cờ vai trò", ""), may["F0002"]
    assert may.get("F0607", {}).get("Vai trò") != "Bản cũ/Trùng"  # gộp vào TCQ gộp: không có tên chung → L5
    may, mau = _may_tren_mau("Blanca_City")
    l3 = {f for f, x in may.items() if x.get("Nguồn vai trò") == "Cấu trúc"}
    assert len(l3) == 219, len(l3)
    assert all(mau[f]["Vai trò cuối"] == "Bản cũ/Trùng" for f in l3), [f for f in l3 if mau[f]["Vai trò cuối"] != "Bản cũ/Trùng"][:5]


@kiem("KL2", "mau")
def kl2_dac_trung_dwg_co_pdf(tmp):
    """P2 đo (plan mục 10): đặc trưng thư mục CAD ↔ PDF. Giả: 3 kiểu khớp + 1 DWG không có PDF (như F0435). Mẫu Blanca: 305/306 DWG
    còn trống sau L3 trúng, đều là Bản cũ/Trùng, F0435 không trúng; SOFITEL, TCX, GBIA không trúng sai file nào."""
    td_mod = _nap_tool()[0]
    rows = [{"ID": f"F{i}", "Đường dẫn": d, "Loại": d.rsplit(".", 1)[1]} for i, d in enumerate([
        "1.x/Bo/CAD/a.dwg", "1.x/Bo/PDF/a.pdf",
        "1.x/CAN 1BR_REV.0/CAD_BUILT-IN&DOOR-REV.00/b.dwg", "1.x/CAN 1BR_REV.0/1BR_BUILT-IN&DOOR.pdf",
        "1.x/BAN VE/TYPE 1A/c.dwg", "2.y/Goi/PDF/BLANCA CITY-TYPE 1A.pdf", "1.x/BAN VE/BLANCA CITY-TYPE 1A/c2.dwg",
        "2.y/05. HOP CHE/05. HOP CHE/d.dwg", "2.y/Khac/CAD/e.dwg"])]
    co = td_mod.dwg_co_pdf(rows)
    assert co == {"F0", "F2", "F6"}, co  # F4 'TYPE 1A' ⊄ tên PDF cạnh nó, ≠ tên PDF nào; F7, F8 không có PDF
    for ten, ky_vong in (("Blanca_City", 305), ("SOFITEL", None), ("TCX", 0), ("GBIA_VVIP", 0)):
        may, mau = _may_tren_mau(ten)
        m = json.load(open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "kiemke_mau", ten + ".json"), encoding="utf-8"))
        rows = [{k: v for k, v in r.items() if not k.endswith("cuối")} for r in m["rows"]]
        trung = td_mod.dwg_co_pdf(rows)
        sai = [f for f in trung if mau[f]["Vai trò cuối"] != "Bản cũ/Trùng"]
        assert not sai, (ten, sai[:5])
        con = {f for f in trung if not may.get(f, {}).get("Vai trò")}
        if ky_vong is not None:
            assert len(con) == ky_vong, (ten, len(con))
    assert "F0435" not in td_mod.dwg_co_pdf([{k: v for k, v in r.items() if not k.endswith("cuối")} for r in json.load(open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "kiemke_mau", "Blanca_City.json"), encoding="utf-8"))["rows"]])


@kiem("KL2", "mau")
def kl2_bien_thu_tu_l3(tmp):
    """Audit P2 vòng 1: ngày yymmdd_ chỉ lấy từ THƯ MỤC (không từ tên file); 'batch' sau dấu _ vẫn nhận;
    nhóm trùng nội dung có file (gốc) không xếp được thì bản giữ là bản cũ nhất xếp được, không phải file (gốc)."""
    td_mod = _nap_tool()[0]
    assert td_mod.khoa_l3({"Đường dẫn": "Bo/261101_ten file.pdf"})[1] is None, td_mod.khoa_l3({"Đường dẫn": "Bo/261101_ten file.pdf"})
    assert td_mod.khoa_l3({"Đường dẫn": "x.zip", "Trong zip": "261101_tm/a.pdf"})[1] == "2026-11-01"
    assert td_mod.khoa_l3({"Đường dẫn": "Bo/20261028_Batch 2/a.pdf"})[2] == 2
    rows = [{"ID": "F1", "Đợt": "(gốc)", "Đường dẫn": "a.pdf", "Loại": "pdf"},
            {"ID": "F2", "Đợt": "2.261010_ADD01", "Đường dẫn": "2.261010_ADD01/a.pdf", "Loại": "pdf"},
            {"ID": "F3", "Đợt": "3.261020_ADD02", "Đường dẫn": "3.261020_ADD02/a.pdf", "Loại": "pdf"}]
    ck = {f: {"size": 9, "md5": "m"} for f in ("F1", "F2", "F3")}
    may = td_mod.gan_vai_tro_may(rows, ck, {})
    assert may.get("F3", {}).get("Vai trò") == "Bản cũ/Trùng" and "F2" in may["F3"].get("Ghi chú", ""), may
    assert "Vai trò" not in may.get("F2", {}), may.get("F2")
    assert "Vai trò" not in may.get("F1", {}) and may["F1"].get("Cờ vai trò", "").startswith("XEM"), may.get("F1")


@kiem("KL2", "mau")
def kl2_thu_tu_vong_khong_xep_duoc(tmp):
    """Audit P2 vòng 2: so_l3 có thể vòng (F1 (gốc) ngày 10-15, F2 đợt 2 ngày 10-20, F3 đợt 3 ngày 10-10: F1<F2<F3<F1)
    → chuỗi Số BV không xếp được → XEM cả nhóm, không gán; trùng nội dung toàn file không xếp được → cờ cả bản giữ."""
    td_mod = _nap_tool()[0]
    rows = [{"ID": "F1", "Đợt": "(gốc)", "Đường dẫn": "a/ID-L01-101.pdf", "Loại": "pdf", "Số BV": "ID-L01-101", "Ngày issue": "2026-10-15"},
            {"ID": "F2", "Đợt": "2.261020_X", "Đường dẫn": "2.261020_X/ID-L01-101.pdf", "Loại": "pdf", "Số BV": "ID-L01-101"},
            {"ID": "F3", "Đợt": "3.261010_Y", "Đường dẫn": "3.261010_Y/ID-L01-101.pdf", "Loại": "pdf", "Số BV": "ID-L01-101"}]
    rows[0]["Đường dẫn"] = "a.pdf"  # (gốc): dot_of trả 0 → 999
    k = td_mod.khoa_l3
    so = td_mod.so_l3
    assert so(k(rows[0]), k(rows[1])) == -1 and so(k(rows[1]), k(rows[2])) == -1 and so(k(rows[2]), k(rows[0])) == -1  # vòng thật
    ck = {"F1": {"size": 1, "md5": "a"}, "F2": {"size": 2, "md5": "b"}, "F3": {"size": 3, "md5": "c"}}
    may = td_mod.gan_vai_tro_may(rows, ck, {})
    for f in ("F1", "F2", "F3"):
        assert "Vai trò" not in may.get(f, {}) and may[f].get("Cờ vai trò", "").startswith("XEM"), (f, may.get(f))
    rows2 = [{"ID": "G1", "Đợt": "Bo A", "Đường dẫn": "Bo A/x.pdf", "Loại": "pdf"}, {"ID": "G2", "Đợt": "Bo B", "Đường dẫn": "Bo B/x.pdf", "Loại": "pdf"}]
    may = td_mod.gan_vai_tro_may(rows2, {"G1": {"size": 5, "md5": "z"}, "G2": {"size": 5, "md5": "z"}}, {})
    for f in ("G1", "G2"):
        assert "Vai trò" not in may.get(f, {}) and may[f].get("Cờ vai trò", "").startswith("XEM"), (f, may.get(f))


@kiem("KL2", "mau")
def kl2_moc_cau_hinh_trung_noi_dung(tmp):
    """Audit P2 vòng mù: file tcq trong _cauhinh trùng byte với bản đợt trước thì vẫn là mốc chuỗi tên chuẩn (giữ Làm rõ + Thay thế cho),
    không bị L3 trùng nội dung gọi là Bản cũ/Trùng."""
    td_mod = _nap_tool()[0]
    rows = [{"ID": "F1", "Đợt": "3.261010_TCQ01", "Đường dẫn": "3.261010_TCQ01/P tcq.xlsx", "Loại": "xlsx"},
            {"ID": "F2", "Đợt": "4.261015_TCQ02", "Đường dẫn": "4.261015_TCQ02/P tcq.xlsx", "Loại": "xlsx"},
            {"ID": "F3", "Đợt": "5.261020_TCQ03", "Đường dẫn": "5.261020_TCQ03/P tcq.xlsx", "Loại": "xlsx"}]
    ck = {"F1": {"size": 1, "md5": "a"}, "F2": {"size": 2, "md5": "b"}, "F3": {"size": 2, "md5": "b"}}
    may = td_mod.gan_vai_tro_may(rows, ck, {"tcq": "5.261020_TCQ03/P tcq.xlsx"})
    assert (may["F3"]["Vai trò"], may["F3"].get("Thay thế cho")) == ("Làm rõ", "F1, F2"), may["F3"]
    assert "Cờ vai trò" not in may["F3"], may["F3"]
    assert may["F1"]["Vai trò"] == may["F2"]["Vai trò"] == "Bản cũ/Trùng", may


def _kho_tam(kho):
    """Kho chung tạm cho phép kiểm CLI: từ vựng thật + CHỈ 6 luật chuyển từ code cũ (kết quả không đổi khi kho thật lớn lên)."""
    shutil.copytree(os.path.join(ROOT, "_MASTER", "kiemke"), kho, ignore=shutil.ignore_patterns("_lichsu", "_thongke_gop.json"))
    f = os.path.join(kho, "luat_vaitro.json")
    d = json.load(open(f, encoding="utf-8"))
    d["luat"] = [l for l in d["luat"] if l.get("tu_du_an") == "(code cũ)"]
    ghi(f, d)


@kiem("KL3", "mau")
def kl3_bo_may_ap_luat(tmp):
    """P3 (plan mục 1): luật là dữ liệu; dk AND, khong = phủ định, re.I (muốn phân biệt hoa thường: (?-i:)), uu_tien lớn thắng, cờ của luật;
    luật hỏng bị bỏ + báo; kho chung chỉ áp luật 'duyet', luật riêng (.local) áp hết; vai_tro_doan đã bỏ khỏi code."""
    td_mod = _nap_tool()[0]
    assert not hasattr(td_mod, "vai_tro_doan")
    rows = [{"ID": "F1", "Đường dẫn": "a/GBIA-MAR-Material status.xlsx", "Loại": "xlsx"},
            {"ID": "F2", "Đường dẫn": "a/Report 15 Mar 2026.xlsx", "Loại": "xlsx"},
            {"ID": "F3", "Đường dẫn": "a/MAR list.pdf", "Loại": "pdf"}]
    dts = td_mod.tinh_dac_trung(rows)
    mar = {"id": "c-mar", "vai_tro": "Tham khảo", "dk": [{"dac_trung": "ten_file", "rx": "(?-i:\\bMAR\\b)"}, {"dac_trung": "loai", "rx": "^PDF$", "khong": True}], "co": "XEM"}
    tk = {"id": "c-x", "vai_tro": "Ngoài scope", "dk": [{"dac_trung": "ten_file", "rx": "status"}], "uu_tien": 60}
    r = td_mod.ap_luat([mar, tk], dts)
    assert r["F1"] == ("Ngoài scope", {"luat": "c-x", "co": None}), r  # uu_tien 60 > 50
    assert "F2" not in r and "F3" not in r, r  # 'Mar' tháng không trúng (?-i:), MAR.pdf bị 'khong'
    assert td_mod.ap_luat([mar], dts)["F1"] == ("Tham khảo", {"luat": "c-mar", "co": "XEM: luật c-mar"})
    d = os.path.join(tmp, "kho")
    os.makedirs(d)
    ghi(os.path.join(d, "luat_vaitro.json"), {"luat": [dict(mar, trang_thai="duyet"), dict(tk, trang_thai="de_xuat"),
                                                       {"id": "hong", "vai_tro": "Chính", "dk": [{"dac_trung": "ten_file", "rx": "(("}], "trang_thai": "duyet"},
                                                       {"id": "la", "vai_tro": "XYZ", "dk": [{"dac_trung": "ten_file", "rx": "a"}], "trang_thai": "duyet"}]})
    p = _PT(tmp)
    ghi(p.f("luat_vaitro.local.json"), {"luat": [{"id": "rieng-x", "vai_tro": "Chính", "dk": [{"dac_trung": "dot", "rx": "^1\\."}]}]})
    os.environ["TD_KIEMKE_DIR"] = d
    try:
        chung, rieng, loi = td_mod.nap_luat(p)
    finally:
        os.environ.pop("TD_KIEMKE_DIR", None)
    assert [l["id"] for l in chung] == ["c-mar"] and [l["id"] for l in rieng] == ["rieng-x"], (chung, rieng)
    assert any("hong" in e and "regex" in e for e in loi) and any("XYZ" in e for e in loi), loi


@kiem("KL3", "mau")
def kl3_kho_chung_bang_luat_cu(tmp):
    """P3: kho chung khởi tạo = đúng regex vai_tro_doan cũ → trên 4 bộ mẫu luật chung gán y như code cũ (SOFITEL 491 file, đúng 485;
    6 sai đã biết: 4 annex specimen, F0607, F1050 — plan mục 4a)."""
    may, mau = _may_tren_mau("SOFITEL")
    lc = {f for f, x in may.items() if x.get("Nguồn vai trò") == "Luật chung"}
    sai = sorted(f for f in lc if may[f]["Vai trò"] != mau[f]["Vai trò cuối"])
    assert len(lc) == 491 and sai == ["F0008", "F0009", "F0010", "F0011", "F0607", "F1050"], (len(lc), sai)
    assert all(may[f]["Cờ vai trò"].endswith("Luật chưa duyệt") or "Luật chưa duyệt" in may[f]["Cờ vai trò"] for f in lc)


def _de_xuat_mau(ten):
    td_mod = _nap_tool()[0]
    m = json.load(open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "kiemke_mau", ten + ".json"), encoding="utf-8"))
    may, mau = _may_tren_mau(ten)
    rows = [dict({k: v for k, v in r.items() if not k.endswith("cuối")}, **{"Vai trò": may.get(r["ID"], {}).get("Vai trò", "")}) for r in m["rows"]]
    dong = [x for x in m["llm"] if td_mod.file_buoc(x["_file"])[2] in ("kiemke", "user")]
    return td_mod.de_xuat_luat(rows, {f: r["Vai trò cuối"] for f, r in mau.items()}, dong, m["cfg"])


@kiem("KL3", "mau")
def kl3_xep_chung_rieng_bang_4c(tmp):
    """P3 ca kiểm thử của plan mục 4c: máy xếp luật LLM đã viết ra đúng bảng CHUNG / RIÊNG."""
    def tim(ds, vt, chu):
        x = [l for l in ds if l["vai_tro"] == vt and any(chu.lower() in json.dumps(d, ensure_ascii=False).lower() for d in l["dk"])]
        assert x, (vt, chu, [(l["vai_tro"], l["dk"]) for l in ds])
        return x[0]
    tcx, so, gb, bl = (_de_xuat_mau(t) for t in ("TCX", "SOFITEL", "GBIA_VVIP", "Blanca_City"))
    dwg = tim(bl, "Bản cũ/Trùng", "dwg_co_pdf")
    assert dwg["pham_vi"] == "chung" and {"dac_trung": "dwg_co_pdf"} in dwg["dk"], dwg  # CHUNG có điều kiện
    assert tim(tcx, "Tham khảo", "render")["pham_vi"] == "chung"
    assert tim(tcx, "Scope", "ph[aạ]m vi")["pham_vi"] == "chung"
    assert tim(so, "Ngoài scope", "specimen")["pham_vi"] == "chung"
    assert tim(so, "Chính", "drawing[")["pham_vi"] == "chung"
    assert tim(gb, "Tham khảo", "material")["pham_vi"] == "chung" and tim(gb, "Tham khảo", "material").get("co") == "XEM"
    ap = tim(gb, "Chính", "approved")
    assert ap["pham_vi"] == "chung" and {"dac_trung": "co_so_bv"} in ap["dk"], ap  # CHUNG có điều kiện
    assert not [l for l in so if "tender queries" in json.dumps(l["dk"], ensure_ascii=False).lower()]  # TCQ gộp các đợt: L3 đã làm
    for ds, chu in ((so, "onedrive_1_6"), (so, "main lobby"), (so, "area 51"), (tcx, "hstk id/260731"), (tcx, "l1 general plans"),
                    (tcx, "định hướng boq"), (tcx, "ke hoach tinh khoi luong")):
        x = [l for l in ds if chu in json.dumps(l["dk"], ensure_ascii=False).lower()]
        assert x and all(l["pham_vi"] == "rieng" for l in x), (chu, [(l["pham_vi"], l["ly_do"]) for l in x])


@kiem("KL3", "mau")
def kl3_lenh_de_xuat_duyet_va_dem(tmp):
    """P3 mục 1b qua CLI: luật riêng > cấu trúc; 'Luật chưa duyệt' tới khi --da-xem-luat; --de-xuat-luat → --luat-cho-duyet →
    --duyet-luat-chung ghi kho (bản cũ vào _lichsu), --bo-luat không đề xuất lại; số sai báo lỗi; bộ đếm trung/bi_sua ở _data dự án."""
    kho = os.path.join(tmp, "kho")
    _kho_tam(kho)
    os.environ["TD_KIEMKE_DIR"] = kho
    goc = os.path.join(tmp, "DA")
    inp = os.path.join(goc, "hoso")
    for rel, nd in [("1.261001_HSMT/boq.xlsx", b"b"), ("1.261001_HSMT/mail.msg", b"m"), ("1.261001_HSMT/Render/r1.jpg", b"1"),
                    ("1.261001_HSMT/Render/r2.jpg", b"22"), ("1.261001_HSMT/Anh/x.jpg", b"333"), ("1.261001_HSMT/Batch 1/ID-L01-101.pdf", b"a"),
                    ("1.261001_HSMT/Batch 2/ID-L01-101.pdf", b"bb"), ("1.261001_HSMT/tcq.xlsx", b"t")]:
        tao_file(inp, rel, nd)
    td_ok("init", goc, "--input", "hoso", "--boq", "1.261001_HSMT/boq.xlsx", "--tcq", "1.261001_HSMT/tcq.xlsx", "--du-an", "T")
    td_ok("kiemke", goc)
    f = {r["Đường dẫn"]: r for r in doc_index(goc)}
    assert f["1.261001_HSMT/mail.msg"].get("Cờ vai trò") == "Luật chưa duyệt", f["1.261001_HSMT/mail.msg"]
    assert doc_json(goc, "_luat_thongke.json")["chung-mail"]["trung"] == 1
    # luật riêng đè cấu trúc: Batch 1 bị L3 gọi Bản cũ, luật riêng nói Chính → Chính, nguồn Luật riêng, cờ XEM: Cấu trúc nói …
    ghi(os.path.join(goc, "10_TENDER", "_data", "luat_vaitro.local.json"),
        {"luat": [{"id": "rieng-b1", "vai_tro": "Chính", "dk": [{"dac_trung": "duong_dan", "rx": "Batch 1/"}]}]})
    td_ok("kiemke", goc, "--da-xem-luat")
    f = {r["Đường dẫn"]: r for r in doc_index(goc)}
    b1 = f["1.261001_HSMT/Batch 1/ID-L01-101.pdf"]
    assert (b1["Vai trò"], b1["Nguồn vai trò"], b1.get("Cờ vai trò")) == ("Chính", "Luật riêng", "XEM: Cấu trúc nói Bản cũ/Trùng"), b1
    assert "Cờ vai trò" not in f["1.261001_HSMT/mail.msg"], f["1.261001_HSMT/mail.msg"]
    assert doc_json(goc, "_cauhinh.json")["kiemke_luat_da_xem"] is True
    # LLM gán ảnh: 2 render + 1 ảnh khác → đề xuất CHUNG (từ vựng) render và ảnh
    fid = {r["Đường dẫn"]: r["ID"] for r in doc_index(goc)}
    ghi(os.path.join(goc, "10_TENDER", "_data", "FILE_INDEX.kiemke.json"), {"rows": [
        {"_loc": {"Đường dẫn": "/Render/"}, "Vai trò": "Tham khảo"}, {"ID": fid["1.261001_HSMT/Anh/x.jpg"], "Vai trò": "Tham khảo"}]})
    out = td_ok("kiemke", goc, "--de-xuat-luat")
    assert "CHUNG" in out and "render" in out, out
    out = td_ok("kiemke", goc, "--luat-cho-duyet")
    so_dong = [ln for ln in out.splitlines() if re.match(r"\s+\d+\. \[", ln)]
    assert len(so_dong) >= 2, out
    rc, out = td("kiemke", goc, "--duyet-luat-chung", "99")
    assert rc != 0 and "không có trong bảng" in out, out
    n_render = next(ln.split(".")[0].strip() for ln in so_dong if "render" in ln)
    n_khac = next(ln.split(".")[0].strip() for ln in so_dong if "render" not in ln)
    truoc = json.load(open(os.path.join(kho, "luat_vaitro.json"), encoding="utf-8"))["luat"]
    td_ok("kiemke", goc, "--duyet-luat-chung", n_render)
    sau = json.load(open(os.path.join(kho, "luat_vaitro.json"), encoding="utf-8"))["luat"]
    moi = [l for l in sau if l["id"] not in {x["id"] for x in truoc}]
    assert len(moi) == 1 and moi[0]["duyet_qua"] == "chat" and moi[0]["trang_thai"] == "duyet" and moi[0]["vai_tro"] == "Tham khảo", moi
    assert os.listdir(os.path.join(kho, "_lichsu")), "không lưu bản cũ"
    td_ok("kiemke", goc, "--bo-luat", n_khac)
    td_ok("kiemke", goc, "--de-xuat-luat")
    out = td_ok("kiemke", goc, "--luat-cho-duyet")
    assert "render" not in out.split("->")[0].lower() or "Không có" in out, out  # render đã duyệt: máy tự gán, không đề xuất lại
    de = doc_json(goc, "_luat_de_xuat.json")["luat"]
    assert all(l.get("bo") for l in de if "jpe?g" in json.dumps(l["dk"])), de  # luật đã bỏ giữ dấu bỏ
    td_ok("kiemke", goc)
    f = {r["Đường dẫn"]: r for r in doc_index(goc)}
    assert (f["1.261001_HSMT/Render/r1.jpg"].get("Vai trò"), f["1.261001_HSMT/Render/r1.jpg"].get("Nguồn vai trò")) == ("Tham khảo", "Luật chung")
    tk = doc_json(goc, "_luat_thongke.json")
    assert tk[moi[0]["id"]]["trung"] == 2 and tk[moi[0]["id"]]["bi_sua"] == 0, tk


@kiem("KL3", "mau")
def kl3_gop_bo_dem_va_de_xuat_ha(tmp):
    """P3: người quản lý gộp _luat_thongke.json các dự án → _MASTER\\kiemke\\_thongke_gop.json (ở đây thư mục tạm);
    luật bị sửa ngược ≥ 2 và > 30% số trúng → --luat-cho-duyet liệt kê để hạ / sửa / giữ; --ha-luat gắn cờ XEM."""
    import contextlib
    import io
    td_mod = _nap_tool()[0]
    import gop_luat
    kho = os.path.join(tmp, "kho")
    os.makedirs(kho)
    ghi(os.path.join(kho, "luat_vaitro.json"), {"luat": [{"id": "chung-a", "vai_tro": "Tham khảo", "dk": [{"dac_trung": "loai", "rx": "^jpg$"}], "trang_thai": "duyet"},
                                                        {"id": "chung-b", "vai_tro": "Mail", "dk": [{"dac_trung": "loai", "rx": "^msg$"}], "trang_thai": "duyet"}]})
    gocs = []
    for ten, tk in (("A", {"chung-a": {"trung": 3, "bi_sua": 2}, "chung-b": {"trung": 10, "bi_sua": 1}}), ("B", {"chung-a": {"trung": 1, "bi_sua": 1}})):
        g = os.path.join(tmp, ten)
        ghi(os.path.join(g, "10_TENDER", "_data", "_luat_thongke.json"), tk)
        ghi(os.path.join(g, "10_TENDER", "_data", "_cauhinh.json"), {"input": "x", "du_an": ten})
        gocs.append(g)
    os.environ["TD_KIEMKE_DIR"] = kho
    with contextlib.redirect_stdout(io.StringIO()):
        gop_luat.gop(gocs)
    gop = json.load(open(os.path.join(kho, "_thongke_gop.json"), encoding="utf-8"))
    assert gop == {"chung-a": {"A": {"trung": 3, "bi_sua": 2}, "B": {"trung": 1, "bi_sua": 1}}, "chung-b": {"A": {"trung": 10, "bi_sua": 1}}}, gop
    ds = td_mod.bang_cho_duyet(_PT(os.path.join(gocs[0], "10_TENDER", "_data")))
    assert [(l["loai"], l["id"], l["bi_sua"]) for l in ds] == [("kho", "chung-a", 3)], ds  # chung-b: 1 lần sửa / 10 không đủ


@kiem("KL3", "mau")
def kl3_do_sau_khi_duyet_02_12(tmp):
    """P3 đo sau khi user duyệt trong chat 02/12 (luật 1 DWG có PDF, 3 specimen, 5 approved+Số BV, 6 material status, 7 drawing register
    kèm XEM, 8 phạm vi công việc kèm XEM; không duyệt ảnh, render): GBIA máy gán đúng 22/23, chỉ còn F0002 cho LLM (8/9 dòng);
    Blanca DWG có PDF 305 file đều Bản cũ/Trùng; SOFITEL specimen sửa 4 lỗi máy cũ; sai đã biết: F1052 (drawing register, có cờ XEM), TCX F0008 (có cờ XEM)."""
    may, mau = _may_tren_mau("GBIA_VVIP", kho=True)
    gan = {f for f, x in may.items() if x.get("Vai trò")}
    assert gan == set(mau) - {"F0002"} and all(may[f]["Vai trò"] == mau[f]["Vai trò cuối"] for f in gan), sorted(set(mau) - gan)
    assert "XEM" in may["F0003"].get("Cờ vai trò", ""), may["F0003"]
    may, mau = _may_tren_mau("Blanca_City", kho=True)
    dwg = [f for f, x in may.items() if x.get("Nguồn vai trò") == "Luật chung" and mau[f]["Loại"] == "dwg"]
    assert len(dwg) == 305 and all(mau[f]["Vai trò cuối"] == "Bản cũ/Trùng" for f in dwg) and "F0435" not in may, (len(dwg), may.get("F0435"))
    may, mau = _may_tren_mau("SOFITEL", kho=True)
    assert all(may[f]["Vai trò"] == "Ngoài scope" for f in ("F0008", "F0009", "F0010", "F0011"))
    assert may["F1052"]["Vai trò"] == "Chính" and may["F1052"]["Cờ vai trò"].startswith("XEM: luật"), may["F1052"]
    may, mau = _may_tren_mau("TCX", kho=True)
    assert may["F0008"]["Vai trò"] == "Scope" and "XEM" in may["F0008"]["Cờ vai trò"], may["F0008"]


@kiem("KL3", "mau")
def kl3_lenh_sua_va_ha_luat(tmp):
    """Audit P3 vòng 1: --sua-luat N "<rx>" ghi luật với regex mới (không văng lỗi); thiếu/hỏng regex → LỖI không ghi;
    --ha-luat N gắn cờ XEM cho luật kho bị sửa ngược nhiều; chỉ file luật chung THẮNG mới vào bộ đếm (L3 đè thì không đếm)."""
    kho = os.path.join(tmp, "kho")
    _kho_tam(kho)
    os.environ["TD_KIEMKE_DIR"] = kho
    goc = os.path.join(tmp, "DA")
    inp = os.path.join(goc, "hoso")
    for rel, nd in [("1.261001_HSMT/boq.xlsx", b"b"), ("1.261001_HSMT/tcq.xlsx", b"t"), ("1.261001_HSMT/Render/r1.jpg", b"1"),
                    ("1.261001_HSMT/Render/r2.jpg", b"22"), ("1.261001_HSMT/m.msg", b"m"), ("2.261010_ADD01/m2.msg", b"m")]:
        tao_file(inp, rel, nd)
    td_ok("init", goc, "--input", "hoso", "--boq", "1.261001_HSMT/boq.xlsx", "--tcq", "1.261001_HSMT/tcq.xlsx", "--du-an", "T")
    td_ok("kiemke", goc)
    tk = doc_json(goc, "_luat_thongke.json")
    assert tk.get("chung-mail", {}).get("trung") == 1, tk  # m2.msg trùng nội dung đợt trước: L3 thắng, không đếm cho luật mail
    fid_m = next(r["ID"] for r in doc_index(goc) if r["Đường dẫn"] == "1.261001_HSMT/m.msg")
    ghi(os.path.join(goc, "10_TENDER", "_data", "FILE_INDEX.kiemke-5.json"), {"rows": [{"ID": fid_m, "Vai trò": "Tham khảo"}]})
    td_ok("kiemke", goc, "--de-xuat-luat")  # cuối bước 1: đếm lại sau khi LLM ghi
    assert doc_json(goc, "_luat_thongke.json")["chung-mail"]["bi_sua"] == 1, doc_json(goc, "_luat_thongke.json")
    os.remove(os.path.join(goc, "10_TENDER", "_data", "FILE_INDEX.kiemke-5.json"))
    ghi(os.path.join(goc, "10_TENDER", "_data", "FILE_INDEX.kiemke.json"), {"rows": [{"_loc": {"Đường dẫn": "/Render/"}, "Vai trò": "Tham khảo"}]})
    td_ok("kiemke", goc, "--de-xuat-luat")
    out = td_ok("kiemke", goc, "--luat-cho-duyet")
    n = next(ln.split(".")[0].strip() for ln in out.splitlines() if re.match(r"\s+\d+\. \[", ln) and "render" in ln)
    rc, out = td("kiemke", goc, "--sua-luat", n)
    assert rc != 0 and "regex" in out, out
    rc, out = td("kiemke", goc, "--sua-luat", n, "((")
    assert rc != 0 and "regex" in out, out
    td_ok("kiemke", goc, "--sua-luat", n, "/render/")
    l = [x for x in json.load(open(os.path.join(kho, "luat_vaitro.json"), encoding="utf-8"))["luat"] if x["duyet_qua"] == "chat" and x["dk"][0]["rx"] == "/render/"]
    assert len(l) == 1 and l[0]["vai_tro"] == "Tham khảo", l
    ghi(os.path.join(kho, "_thongke_gop.json"), {l[0]["id"]: {"A": {"trung": 4, "bi_sua": 3}}})
    out = td_ok("kiemke", goc, "--luat-cho-duyet")
    n = next(ln.split(".")[0].strip() for ln in out.splitlines() if "[KHO " + l[0]["id"] in ln)
    td_ok("kiemke", goc, "--ha-luat", n)
    l = [x for x in json.load(open(os.path.join(kho, "luat_vaitro.json"), encoding="utf-8"))["luat"] if x["id"] == l[0]["id"]]
    assert l[0].get("co") == "XEM", l


@kiem("KL3", "mau")
def kl3_audit_vong2(tmp):
    """Audit P3 vòng 2: --sua-luat luật đề xuất thô ghi regex MỚI vào từ vựng; luật chỉ có đặc trưng đúng/sai → LỖI rõ, không văng;
    luật kho đã hạ (cờ XEM) không liệt kê lại; dòng ID cùng thư mục mà tên khớp từ vựng → luật dạng chung, không phải luật thư mục."""
    td_mod = _nap_tool()[0]
    tu_vung = td_mod.nap_tu_vung()
    rows = [{"ID": f"F{i}", "Đường dẫn": f"1.261001_HSMT/Tai lieu/{t}", "Loại": t.rsplit(".", 1)[1], "Vai trò": ""} for i, t in enumerate(
        ["09b Specimen of Contract.docx", "09c Specimen of Bond.docx", "khac a.docx", "khac b.docx"])]
    dong = [{"ID": f"F{i}", "Vai trò": "Ngoài scope"} for i in range(4)]
    ds = td_mod.de_xuat_luat(rows, {f"F{i}": "Ngoài scope" for i in range(4)}, dong, {"du_an": "T"}, tu_vung, {})
    assert any(l["nguon"] == "từ vựng" and "specimen" in l["dk"][0]["rx"] for l in ds), ds
    assert any(l["nguon"] == "dòng ID cùng thư mục" and l["so_file"] == 4 for l in ds), ds  # 2 file 'khac' gom thư mục
    kho = os.path.join(tmp, "kho")
    _kho_tam(kho)
    os.environ["TD_KIEMKE_DIR"] = kho
    p = _PT(tmp)
    ghi(p.f("_luat_de_xuat.json"), {"luat": [
        {"vai_tro": "Tham khảo", "dk": [{"dac_trung": "ten_file", "rx": "abc"}], "pham_vi": "chung", "nguon": "_loc", "tu_du_an": "T", "so_file": 1, "dung": 1, "sai": [], "sua_duoc": 1, "vi_du": [], "ly_do": ""},
        {"vai_tro": "Chính", "dk": [{"dac_trung": "co_so_bv"}], "pham_vi": "chung", "nguon": "_loc", "tu_du_an": "T", "so_file": 1, "dung": 1, "sai": [], "sua_duoc": 1, "vi_du": [], "ly_do": ""}]})
    import contextlib
    import io
    with contextlib.redirect_stdout(io.StringIO()):
        td_mod.lenh_luat(p, ["--luat-cho-duyet"])
        td_mod.lenh_luat(p, ["--sua-luat", "1", "abcd"])
    tv = json.load(open(os.path.join(kho, "tu_vung.json"), encoding="utf-8"))["tu"]
    assert tv[-1]["rx_luat"] == "abcd", tv[-1]
    assert json.load(open(p.f("_luat_de_xuat.json"), encoding="utf-8"))["luat"][0].get("da_duyet") is True  # sửa rồi duyệt: không đề xuất lại
    n_ls = len(os.listdir(os.path.join(kho, "_lichsu")))
    with contextlib.redirect_stdout(io.StringIO()):
        td_mod.lenh_luat(p, ["--luat-cho-duyet"])  # còn 1 dòng: luật chỉ có co_so_bv
    try:
        with contextlib.redirect_stdout(io.StringIO()):
            td_mod.lenh_luat(p, ["--sua-luat", "1", "x"])
        raise AssertionError("không báo lỗi luật không có regex")
    except SystemExit as e:
        assert "không có điều kiện regex" in str(e), e
    with contextlib.redirect_stdout(io.StringIO()):
        td_mod.lenh_luat(p, ["--bo-luat", "1"])
    assert len(os.listdir(os.path.join(kho, "_lichsu"))) == n_ls, "bỏ luật đề xuất mà vẫn ghi kho"
    kl = json.load(open(os.path.join(kho, "luat_vaitro.json"), encoding="utf-8"))["luat"]
    kl[0]["co"] = "XEM"
    ghi(os.path.join(kho, "luat_vaitro.json"), {"luat": kl})
    ghi(os.path.join(kho, "_thongke_gop.json"), {kl[0]["id"]: {"A": {"trung": 4, "bi_sua": 4}}})
    assert not [l for l in td_mod.bang_cho_duyet(p) if l["loai"] == "kho"]


def _pdf_mau(path, trang):
    import pymupdf
    doc = pymupdf.open()
    for t in trang:
        pg = doc.new_page()
        if t:
            pg.insert_text((72, 100), "\n".join(t[i:i + 60] for i in range(0, len(t), 60)))  # xuống dòng: chữ dài không tràn khỏi trang
    doc.save(path)
    doc.close()


@kiem("KL4", "mau")
def kl4_doc_trang_1(tmp):
    """P4 (plan mục 2 L4, mục 3 P4): trang1 chỉ đọc trang ĐẦU (không lặp mọi trang như doc_pdf), cùng dạng {text, so, ten, lop};
    trang trắng → lop KHÔNG; xlsx đọc ~20 dòng đầu sheet đầu, nhận đường dẫn hoặc bytes (file trong zip); .xls → None."""
    import openpyxl
    td_mod = _nap_tool()[0]
    pdf = os.path.join(tmp, "a.pdf")
    _pdf_mau(pdf, ["AS-BUILT DRAWING trang mot " + "x" * 250, "trang hai KHONG DOC"])
    t = td_mod.trang1(pdf, loai="pdf")
    assert set(t) >= {"text", "so", "ten", "lop"} and "trang mot" in t["text"] and "trang hai" not in t["text"] and t["lop"] == "CÓ", t
    with open(pdf, "rb") as fh:
        assert td_mod.trang1(data=fh.read(), loai="pdf")["text"] == t["text"]
    trang = os.path.join(tmp, "scan.pdf")
    _pdf_mau(trang, ["", "co chu"])
    assert td_mod.trang1(trang, loai="pdf")["lop"] == "KHÔNG"
    x = os.path.join(tmp, "b.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Item", "Description", "Qty", "Unit", "Rate"])
    for i in range(30):
        ws.append([i, f"dong {i}"])
    wb.create_sheet("Sheet2").append(["khong doc"])
    wb.save(x)
    t = td_mod.trang1(x, loai="xlsx")
    assert "Qty" in t["text"] and "dong 18" in t["text"] and "dong 25" not in t["text"] and "khong doc" not in t["text"], t
    with open(x, "rb") as fh:
        assert td_mod.trang1(data=fh.read(), loai="xlsx")["text"] == t["text"]
    assert td_mod.trang1(os.path.join(tmp, "c.xls"), loai="xls") is None


@kiem("KL4", "mau")
def kl4_l4_trong_kiemke(tmp):
    """P4: kiemke chỉ đọc trang 1 của file còn trống sau L1–L3 + luật; luật dùng đặc trưng trang 1 → Nguồn 'Trang 1';
    trang 1 không có lớp chữ → Ghi chú 'scan', KHÔNG đổi vai trò; cache _trang1.json theo chữ ký (chạy lại không đọc lại);
    có _text\\<FID>.json cùng chữ ký thì lấy trang 1 từ đó; file đã có vai trò không bị đọc."""
    goc = os.path.join(tmp, "DA")
    inp = os.path.join(goc, "hoso")
    os.makedirs(os.path.join(inp, "1.261001_HSMT"))
    _pdf_mau(os.path.join(inp, "1.261001_HSMT", "a.pdf"), ["AS-BUILT DRAWING ban ve hoan cong " + "x" * 250, "trang 2"])
    _pdf_mau(os.path.join(inp, "1.261001_HSMT", "scan.pdf"), [""])
    _pdf_mau(os.path.join(inp, "1.261001_HSMT", "tcq 1.pdf"), ["AS-BUILT nhung la tcq " + "x" * 250])
    _pdf_mau(os.path.join(inp, "1.261001_HSMT", "c.pdf"), ["noi dung goc " + "x" * 250])
    tao_file(inp, "1.261001_HSMT/boq.xlsx", b"b")
    tao_file(inp, "1.261001_HSMT/tcq.xlsx", b"t")
    td_ok("init", goc, "--input", "hoso", "--boq", "1.261001_HSMT/boq.xlsx", "--tcq", "1.261001_HSMT/tcq.xlsx", "--du-an", "T")
    ghi(os.path.join(goc, "10_TENDER", "_data", "luat_vaitro.local.json"), {"luat": [
        {"id": "rieng-asbuilt-trang1", "vai_tro": "Tham khảo", "dk": [{"dac_trung": "chu_trang1", "rx": "as-?built"}]},
        {"id": "rieng-c", "vai_tro": "Chính", "dk": [{"dac_trung": "chu_trang1", "rx": "noi dung tu text cache"}]}]})
    td_ok("kiemke", goc)
    f = {r["Đường dẫn"]: r for r in doc_index(goc)}
    a = f["1.261001_HSMT/a.pdf"]
    assert (a.get("Vai trò"), a.get("Nguồn vai trò")) == ("Tham khảo", "Trang 1"), a
    sc = f["1.261001_HSMT/scan.pdf"]
    assert "Vai trò" not in sc and "scan" in sc.get("Ghi chú", ""), sc
    t1 = doc_json(goc, "_trang1.json")
    assert f["1.261001_HSMT/tcq 1.pdf"]["Vai trò"] == "Làm rõ" and f["1.261001_HSMT/tcq 1.pdf"]["ID"] not in t1, t1  # đã có vai trò: không đọc
    assert a["ID"] in t1 and sc["ID"] in t1 and f["1.261001_HSMT/c.pdf"]["ID"] in t1
    # _text cùng chữ ký: trang 1 lấy từ cache chữ của lệnh trang (không đọc lại PDF)
    fc = f["1.261001_HSMT/c.pdf"]["ID"]
    ck = doc_json(goc, "_chuky.json")[fc]
    ghi(os.path.join(goc, "10_TENDER", "_data", "_text", fc + ".json"), {"ck": ck, "pages": [{"text": "noi dung tu text cache", "so": "", "ten": "", "lop": "CÓ"}]})
    td_ok("kiemke", goc)
    f = {r["Đường dẫn"]: r for r in doc_index(goc)}
    assert (f["1.261001_HSMT/c.pdf"].get("Vai trò"), f["1.261001_HSMT/c.pdf"].get("Nguồn vai trò")) == ("Chính", "Trang 1"), f["1.261001_HSMT/c.pdf"]
    assert fc not in doc_json(goc, "_trang1.json"), "đã có _text mà _trang1.json vẫn giữ"
    t2 = doc_json(goc, "_trang1.json")
    assert t2[a["ID"]] == t1[a["ID"]], "chạy lại đọc lại trang 1 dù chữ ký không đổi"


@kiem("KL4", "mau")
def kl4_zip_xls_va_luat_chung_trang1(tmp):
    """Audit P4 vòng 1: PDF trong zip đọc trang 1 bằng bytes; .xls còn trống → Cờ vai trò XEM; luật CHUNG dùng đặc trưng trang 1
    vẫn có cờ 'Luật chưa duyệt' và vào bộ đếm (chi_tiet) như luật chung thường; luật riêng cùng lớp thắng luật chung."""
    td_mod = _nap_tool()[0]
    goc = os.path.join(tmp, "DA")
    inp = os.path.join(goc, "hoso")
    os.makedirs(os.path.join(inp, "1.261001_HSMT"))
    pdf = os.path.join(tmp, "z.pdf")
    _pdf_mau(pdf, ["AS-BUILT trong zip " + "x" * 250])
    with zipfile.ZipFile(os.path.join(inp, "1.261001_HSMT", "goi.zip"), "w") as z:
        z.write(pdf, "con/z.pdf")
    tao_file(inp, "1.261001_HSMT/cu.xls", b"xls")
    tao_file(inp, "1.261001_HSMT/boq.xlsx", b"b")
    tao_file(inp, "1.261001_HSMT/tcq.xlsx", b"t")
    td_ok("init", goc, "--input", "hoso", "--boq", "1.261001_HSMT/boq.xlsx", "--tcq", "1.261001_HSMT/tcq.xlsx", "--du-an", "T")
    ghi(os.path.join(goc, "10_TENDER", "_data", "luat_vaitro.local.json"), {"luat": [{"id": "rieng-z", "vai_tro": "Tham khảo", "dk": [{"dac_trung": "chu_trang1", "rx": "trong zip"}]}]})
    out = td_ok("kiemke", goc)
    f = {(r["Đường dẫn"], r.get("Trong zip", "")): r for r in doc_index(goc)}
    z = f[("1.261001_HSMT/goi.zip", "con/z.pdf")]
    assert (z.get("Vai trò"), z.get("Nguồn vai trò")) == ("Tham khảo", "Trang 1"), z
    x = f[("1.261001_HSMT/cu.xls", "")]
    assert "Vai trò" not in x and "XEM" in x.get("Cờ vai trò", "") and ".xls" in out, (x, out)
    rows = [{"ID": "F1", "Đường dẫn": "a.pdf", "Loại": "pdf"}, {"ID": "F2", "Đường dẫn": "b.pdf", "Loại": "pdf"}]
    chung = [{"id": "chung-t1", "vai_tro": "Tham khảo", "dk": [{"dac_trung": "tieu_de_trang1", "rx": "as-?built"}], "trang_thai": "duyet"}]
    rieng = [{"id": "rieng-t1", "vai_tro": "Chính", "dk": [{"dac_trung": "tieu_de_trang1", "rx": "chinh"}]}]
    ct = {}
    may = td_mod.gan_vai_tro_may(rows, {}, {}, luat=(chung, rieng), chi_tiet=ct,
                                 trang1={"F1": {"tieu_de_trang1": "A-1 AS-BUILT"}, "F2": {"tieu_de_trang1": "AS-BUILT chinh"}})
    assert (may["F1"]["Vai trò"], may["F1"]["Nguồn vai trò"], may["F1"].get("Cờ vai trò")) == ("Tham khảo", "Trang 1", "Luật chưa duyệt"), may["F1"]
    assert ct == {"F1": ("Tham khảo", "chung-t1")}, ct
    assert may["F2"]["Vai trò"] == "Chính" and "XEM: Trang 1" not in may["F2"].get("Cờ vai trò", ""), may["F2"]


def main():
    args = set(sys.argv[1:])
    chi = [a.split("=", 1)[1] for a in args if a.startswith("--chi=")]  # --chi=kl1: chỉ chạy phép kiểm có tên bắt đầu bằng chuỗi này
    args -= {a for a in args if a.startswith("--chi=")}
    if args - {"--mau", "--sofitel"}:
        sys.exit(__doc__)
    chon = {a.lstrip("-") for a in args} or {"mau", "sofitel"}
    co_du_lieu = os.path.isdir(os.path.join(GOC_SOFITEL, "10_TENDER", "_data"))
    if "sofitel" in chon and not co_du_lieu:
        if args:
            sys.exit(f"LỖI: không có dữ liệu {GOC_SOFITEL}")
        print("BỎ QUA --sofitel: máy này không có _ACTIVE\\SOFITEL")
        chon.discard("sofitel")
    dat = hong = 0
    for gd, loai, fn in BO_KIEM:
        if loai not in chon or (chi and not any(fn.__name__.startswith(c) for c in chi)):
            continue
        tmp = tempfile.mkdtemp(prefix="tender_test_")
        try:
            fn(tmp)
            dat += 1
            print(f"ĐẠT   GĐ{gd} {fn.__name__}")
        except AssertionError as e:
            hong += 1
            print(f"HỎNG  GĐ{gd} {fn.__name__}\n      {e}")
        except Exception:
            hong += 1
            print(f"LỖI   GĐ{gd} {fn.__name__}\n{traceback.format_exc()}")
        finally:
            os.environ.pop("TD_CODE_ID_DIR", None)
            os.environ.pop("TD_KIEMKE_DIR", None)
            shutil.rmtree(tmp, ignore_errors=True)
    print(f"\n{dat} đạt, {hong} hỏng")
    sys.exit(1 if hong else 0)


if __name__ == "__main__":
    main()
