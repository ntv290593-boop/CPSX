"""Kiểm nội dung BOQ tự lập, độc lập với lap_boq.py: đọc lại file BOQ đã ghi và so với tag gốc, spec, PDF.

`td.py check` chỉ kiểm cấu trúc (cột, kiểu, link hợp lệ). File này kiểm đúng sai:
 K1 Tờ link của dòng có thật chứa mã của dòng không (dữ liệu tag DWG).
 K2 Dòng không có nguồn tờ.
 K3 PDF của tờ link có mở được và khung tên có đúng số tờ không.
 K4 Mã tag thuộc họ trong phạm vi có mặt trên tờ mặt đứng/trần của khu mà BOQ không có dòng (sót).
 K5 Mã đồ rời trong lịch FF&E (họ được tick) mà BOQ không có dòng (sót).
 K6 Đếm lại số lượng đồ rời và cửa từ tag gốc, so với cột Số lượng.
 K7 Kích thước đồ rời so lại với chữ spec.
Ghi _data\\_kiem_boq.json + VIEC_MO.kiemboq-tool.json (tên cũ VIEC_MO.doichieu-2.json tự bỏ nếu chỉ chứa dòng kiem_boq). Lập lại BOQ thì chạy lại.
  py -I kiem_boq.py <GOC>
"""
import collections
import json
import os
import re
import sys

import openpyxl
import pymupdf as fitz

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))  # chạy với py -I
from lap_boq import Du, ma_cua, ma_tag, so_to, kich_thuoc_do_roi

FILE_VIEC_MO = "VIEC_MO.kiemboq-tool.json"  # file tool riêng, không trùng nhóm LLM bước 7 (VIEC_MO.doichieu-<n>.json)
FILE_VIEC_MO_CU = "VIEC_MO.doichieu-2.json"
DAU_KIEM = "Kiểm máy (kiem_boq.py)"


def bo_file_cu(d):
    """Tên cũ VIEC_MO.doichieu-2.json trùng nhóm 2 bước 7: chỉ xóa khi mọi dòng do kiem_boq ghi. -> True nếu đã xóa."""
    cu = os.path.join(d, FILE_VIEC_MO_CU)
    if not os.path.exists(cu):
        return False
    try:
        cu_rows = json.load(open(cu, encoding="utf-8")).get("rows")
    except (ValueError, OSError, AttributeError):
        cu_rows = None
    if isinstance(cu_rows, list) and all(isinstance(r, dict) and s_(r.get("Nội dung")).startswith(DAU_KIEM) for r in cu_rows):
        os.remove(cu)
        print(f"Đã bỏ {FILE_VIEC_MO_CU} (tên cũ của kiem_boq) -> {FILE_VIEC_MO}")
        return True
    print(f"XEM: {FILE_VIEC_MO_CU} có dòng không do kiem_boq ghi (nhóm 2 bước 7?) — giữ nguyên, xóa tay dòng kiem_boq cũ nếu còn")
    return False


def s_(v):
    return "" if v is None else str(v)


def ghi_json(path, obj):
    """Ghi file tạm rồi thay: lỗi giữa chừng không để lại JSON hỏng."""
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(obj, fh, ensure_ascii=False, indent=0)
    os.replace(tmp, path)


def main(goc):
    du = Du(goc)
    canh = json.load(open(os.path.join(du.d, "_lap_boq_dong.json"), encoding="utf-8"))
    tag_to = collections.defaultdict(collections.Counter)  # số tờ -> Counter mã
    for rel, v in du.tag.items():
        for ten, l in v["to"].items():
            so = so_to(ten)
            for t in l["tag"]:
                m = ma_tag(t) or ma_cua(t)
                if m:
                    tag_to[so][m] += 1
    f_cabin = os.path.join(du.d, "_dwg_tag_cabin.json")  # tag cabin thang máy: dự án không có cabin thì không có file
    p = json.load(open(f_cabin, encoding="utf-8")) if os.path.exists(f_cabin) else {}
    for v in p.values():
        for ten, l in v["to"].items():
            for t in l["tag"]:
                m = ma_tag(t)
                if m:
                    tag_to[so_to(ten)][m] += 1
    loi = collections.defaultdict(list)
    co_ma = collections.defaultdict(set)
    for k, r in canh.items():
        ma, to = r["ma"], r["to"]
        co_ma[r["khu"]].add(ma)
        la_ma = bool(re.fullmatch(r"[A-Z]{2}-\d{2,4}|D\d+[a-z]?", ma or ""))
        if not to:
            loi["K2 Dòng không có nguồn tờ"].append(f"{k} {ma} ({r['ct']})")
        if la_ma and r["ct"] not in ("HW.DO",):
            khong = [x for x in to if not tag_to[x].get(ma) and not re.fullmatch(r"8\d{3}", x)]
            if to and len(khong) == len(to):
                loi["K1 Mọi tờ link đều không có mã của dòng"].append(f"{k} {ma}: {', '.join(to[:4])}")
            elif khong:
                loi["K1b Một số tờ link không có mã"].append(f"{k} {ma}: {', '.join(khong[:4])}")
    # K3
    da = set()
    for r in canh.values():
        da.update(r["to"])
    for so in sorted(da):
        fs = du.pdf_to([so]) or du.pdf_to([so + ".1"]) or du.pdf_to([so.split(".")[0]])
        if not fs:
            loi["K3 Tờ không có PDF lẻ"].append(so)
            continue
        t = fitz.open(fs[0])[0].get_text()
        if not re.search(rf"_{re.escape(so.split('.')[0])}", t) and so.split(".")[0] not in t:
            loi["K3 Khung tên PDF không có số tờ"].append(f"{so}: {os.path.basename(fs[0])}")
    # K4 sót vật liệu: chỉ xét tờ mặt đứng, WC, trần của từng khu
    luat = du.cfg["vat_lieu"]
    for (t, kh, lv), tos in du.khu.items():
        k_ten = f"{du.cfg['thap'][t]['ten']} — {du.cfg['khu'].get(kh, kh)}"
        for so, o in tos.items():
            if so.startswith("model:") or not so[:1] or so[:1] not in du.to_dau:
                continue
            for (c, bm) in o["bm"]:
                if (bm not in ("tuong", "tran", "portal", "can_soat", "khong_ro") and not (bm == "san" and c in (du.cfg.get("san_tinh") or {})) and not (bm == "khac" and c in (du.cfg.get("chi_tiet") or {}))) or "XX" in c or not (luat["ma"].get(c) or luat["ho"].get(c.split("-")[0])):
                    continue
                if c not in co_ma.get(k_ten, ()) and not (bm == "tran" and "CF." not in " ".join(du.cong_tac)):
                    loi["K4 Tag có trên tờ, BOQ không có dòng"].append(f"{k_ten}: {c} tờ {so}")
        # K6 đồ rời: đếm lại trên tờ FF&E
        dem = collections.Counter()
        for so, o in tos.items():
            if o["loai"] == "ffe":
                for c, n in o["tuong"].items():
                    if du.rx_do_roi.match(c):
                        dem[c] = max(dem[c], n)
        for k, r in canh.items():
            if r["khu"] == k_ten and r["ma"] in dem and r["sl"] != dem[r["ma"]]:
                loi["K6 Số lượng đồ rời khác số đếm lại trên tờ FF&E"].append(f"{k} {r['ma']}: BOQ {r['sl']}, tờ FF&E {dem[r['ma']]}")
    # K5 sót đồ rời
    bo = du.cfg["loose"]["bo"]
    dang_co = {r["ma"] for r in canh.values()}
    for (k, m), x in du.lf.items():
        if m[:2] not in bo and m not in dang_co:
            loi["K5 Có trong lịch FF&E, BOQ không có dòng"].append(f"{k} {m} {x.get('item desc', '')[:40]}")
    # K7 kích thước đọc lại từ file BOQ
    ds_ra = [os.path.join(dp, f) for dp, _, fs in os.walk(os.path.join(du.inp, "0.BOQ_TU_LAP")) for f in fs if f.endswith(".xlsx") and not f.startswith("~$")]
    if not ds_ra:
        sys.exit("LỖI: chưa có file BOQ tự lập trong <input>\\0.BOQ_TU_LAP — chạy lap_boq.py trước rồi mới kiem_boq.py")
    ra = max(ds_ra, key=os.path.getmtime)
    wb = openpyxl.load_workbook(ra, data_only=True)
    thieu = collections.Counter()
    for k, r in canh.items():
        sh, dong = k.rsplit("!", 1)
        o = wb[sh]
        dai, rong = o.cell(row=int(dong), column=5).value, o.cell(row=int(dong), column=6).value
        if r["ct"].startswith(("LO.", "DE.LI")) or r["ct"] == "DO.WD" or r["ct"].startswith("FUR.OT"):
            if not dai:
                thieu[r["ct"]] += 1
        if r["ct"].startswith(("LO.", "DE.LI")):
            cac = [v for (kk, m), v in du.lf.items() if m == r["ma"]]
            if len(cac) > 1:
                loi["K8 Một mã FF&E có ở nhiều file LF"].append(f"{r['ma']}: " + ", ".join(v["file"][16:22] for v in cac))
            kts = [kich_thuoc_do_roi(v.get("dimensions"), v.get("item desc")) for v in cac]
            if kts and any(q[0] for q in kts) and not any(q[0] == dai and q[1] == rong for q in kts):
                loi["K7 Kích thước đồ rời khác spec"].append(f"{k} {r['ma']}: BOQ {dai}x{rong}, spec {kts[0][0]}x{kts[0][1]}")
    ghi_json(os.path.join(du.d, "_kiem_boq.json"), {"loi": loi, "thieu_kich_thuoc": thieu, "so_dong": len(canh)})
    print(f"Kiểm {len(canh)} dòng. Thiếu kích thước theo công tác: {dict(thieu)}")
    for k in sorted(loi):
        print(f"{k}: {len(loi[k])}")
        for x in loi[k][:12]:
            print("   ", x)
    if not loi:
        print("Không có lỗi nội dung ở các phép kiểm trên.")
    rows = [{"Bước": "doichieu", "Liên quan": k, "Nội dung": f"{DAU_KIEM} thấy {len(v)} chỗ, ví dụ: " + "; ".join(v[:5]), "Cần ai trả lời": "Nội bộ"} for k, v in sorted(loi.items())]
    ghi_json(os.path.join(du.d, FILE_VIEC_MO), {"rows": rows})
    bo_file_cu(du.d)


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main(sys.argv[1])
