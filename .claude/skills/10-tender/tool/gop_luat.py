"""gop_luat.py — người quản lý gộp bộ đếm luật CHUNG của các dự án (plan DOCS\\PLAN_KIEMKE-LOC-NHIEU-LOP_2026-12-01.md mục 1). MÁY.

Chạy: py -I gop_luat.py [<GOC> ...]   không có GOC = mọi dự án _ACTIVE\\*\\10_TENDER\\_data\\_luat_thongke.json
Ghi:  _MASTER\\kiemke\\_thongke_gop.json = {id_luat: {dự án: {trung, bi_sua, ngay}}}; 'kiemke <GOC> --luat-cho-duyet' đọc file này
      để đề xuất hạ luật bị sửa ngược nhiều (bi_sua ≥ 2 và > 30% trung). Máy người dùng không ghi _MASTER: họ chỉ ghi _luat_thongke.json.
"""
import glob
import os
import sys

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import td  # noqa: E402


def gop(goc_ds=None):
    files = [os.path.join(g, "10_TENDER", "_data", "_luat_thongke.json") for g in goc_ds] if goc_ds else \
        glob.glob(os.path.join(td.ROOT_REPO, "_ACTIVE", "*", "10_TENDER", "_data", "_luat_thongke.json"))
    out = {}
    for f in files:
        du_an = os.path.basename(os.path.dirname(os.path.dirname(os.path.dirname(f))))
        cfg = td.jload(os.path.join(os.path.dirname(f), "_cauhinh.json")) or {}
        du_an = cfg.get("du_an") or du_an
        for i, v in (td.jload(f) or {}).items():
            out.setdefault(i, {})[du_an] = v
    path = os.path.join(td.thu_muc_kiemke(), "_thongke_gop.json")
    td.jdump(path, out)
    print(f"Đã gộp {len(files)} dự án, {len(out)} luật → {path}")
    for i, theo in sorted(out.items()):
        t, b = sum(x.get("trung", 0) for x in theo.values()), sum(x.get("bi_sua", 0) for x in theo.values())
        print(f"  {i}: trúng {t}, bị sửa {b} ({len(theo)} dự án)" + ("  ← đề xuất hạ" if b >= 2 and b > 0.3 * t else ""))
    return out


if __name__ == "__main__":
    gop(sys.argv[1:] or None)
