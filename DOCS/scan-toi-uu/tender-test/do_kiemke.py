"""Đo lọc vai trò file nhiều lớp (plan DOCS\\PLAN_KIEMKE-LOC-NHIEU-LOP_2026-12-01.md, mục 4d). MÁY.

Chạy:  py -I do_kiemke.py --tao-mau   chép 4 dự án ở _ACTIVE → kiemke_mau\\<DA>.json (chỉ cột cần đo + chữ ký, không Ghi chú)
       py -I do_kiemke.py             đo trên kiemke_mau: máy tự gán bao nhiêu file, đúng bao nhiêu, còn bao nhiêu dòng LLM
       py -I do_kiemke.py --chi-tiet  in thêm file máy gán sai / dòng LLM còn phải viết

Vai trò cuối = ghép tool cũ + LLM + user lúc tạo mẫu (đáp án). Bộ mẫu không đổi khi code đổi: đo lại thì chạy không tham số.
"""
import json
import os
import re
import sys
import zipfile
from collections import Counter, defaultdict

sys.stdout.reconfigure(encoding="utf-8")
ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "SKILL", "10-tender", "tool"))
import td  # noqa: E402

MAU = os.path.join(os.path.dirname(os.path.abspath(__file__)), "kiemke_mau")
DU_AN = {"Blanca_City": "Blanca_City", "SOFITEL": "SOFITEL", "TCX": "TCX", "GBIA_VVIP": "GBIA_VVIP"}
COT = ("ID", "Đợt", "Ngày đợt", "Đường dẫn", "Trong zip", "Loại", "Số BV", "Ngày issue")
CFG = ("boq", "tcq", "takenote", "du_an", "dwg_regex", "mau")


def crc_file(path):
    c = 0
    with open(path, "rb") as fh:
        for b in iter(lambda: fh.read(1 << 20), b""):
            c = zipfile.crc32(b, c)
    return c


def tao_mau():
    os.makedirs(MAU, exist_ok=True)
    for ten, thu_muc in DU_AN.items():
        p = td.P(os.path.join(ROOT, "_ACTIVE", thu_muc))
        res, _ = td.merge(p)
        tool = {r["ID"]: r for r in td.jload(p.f("FILE_INDEX.kiemke-tool.json"))["rows"]}
        ck = td.jload(p.f("_chuky.json"))
        rows = []
        for fid, r in tool.items():
            x = {c: r[c] for c in COT if r.get(c) not in (None, "")}
            f = res["FILE_INDEX"].get(fid, {})
            x["Vai trò cuối"] = td.s(f.get("Vai trò"))
            if td.s(f.get("Thay thế cho")):
                x["Thay thế cho cuối"] = td.s(f.get("Thay thế cho"))
            rows.append(x)
        # dòng LLM / user (chỉ khóa + Vai trò): đếm số dòng còn phải viết
        llm = []
        for fn in sorted(os.listdir(p.d)):
            fb = td.file_buoc(fn) if fn.endswith(".json") and not fn.startswith("_") else None
            if not fb or fb[0] != "FILE_INDEX" or fb[1].endswith("-tool"):
                continue
            for r in td.jload_rows(p.f(fn))[1]:
                if "Vai trò" in r:
                    llm.append({k: r[k] for k in ("_loc", "ID", "Vai trò") if k in r} | {"_file": fn})
        # chữ ký: bỏ mtime; file đĩa cùng size với 1 file trong zip thì thêm crc (L3 so đĩa ↔ zip bằng CRC32)
        size_zip = {v["size"] for v in ck.values() if "crc" in v}
        c2 = {}
        for fid, v in ck.items():
            c2[fid] = {k: v[k] for k in ("size", "md5", "crc") if k in v}
            r = tool.get(fid)
            if r and "md5" in v and v["size"] in size_zip and not r.get("Trong zip"):
                c2[fid]["crc"] = crc_file(os.path.join(p.inp, r["Đường dẫn"]))
        out = {"cfg": {k: p.cfg[k] for k in CFG if p.cfg.get(k)}, "rows": rows, "llm": llm, "ck": c2}
        with open(os.path.join(MAU, ten + ".json"), "w", encoding="utf-8") as fh:
            json.dump(out, fh, ensure_ascii=False, indent=0)
        print(f"{ten}: {len(rows)} file, {len(llm)} dòng LLM/user, {sum(1 for v in c2.values() if 'crc' in v and 'md5' in v)} file đĩa có thêm CRC")


if __name__ == "__main__" and "--tao-mau" in sys.argv:
    tao_mau()


def do(chi_tiet=False):
    for ten in DU_AN:
        m = json.load(open(os.path.join(MAU, ten + ".json"), encoding="utf-8"))
        rows = [{k: v for k, v in r.items() if not k.endswith("cuối")} for r in m["rows"]]
        dap = {r["ID"]: r.get("Vai trò cuối", "") for r in m["rows"]}
        may = td.gan_vai_tro_may(rows, m["ck"], m["cfg"], crc_dia=lambda r: m["ck"].get(r["ID"], {}).get("crc"))
        gan = {f: x["Vai trò"] for f, x in may.items() if x.get("Vai trò")}
        dung = {f for f, v in gan.items() if v == dap.get(f)}
        nguon = Counter(may[f]["Nguồn vai trò"] for f in gan)
        nguon_dung = Counter(may[f]["Nguồn vai trò"] for f in dung)
        co = sum(1 for x in may.values() if x.get("Cờ vai trò"))
        # dòng LLM bước kiemke còn phải viết: dòng phủ file mà máy gán khác vai trò của dòng
        theo_id = {r["ID"]: r for r in rows}
        llm = [x for x in m["llm"] if td.file_buoc(x["_file"])[2] == "kiemke"]
        con = []
        for x in llm:
            ids = [x["ID"]] if "ID" in x else [f for f, r in theo_id.items() if td.row_match(r, x["_loc"])]
            if any(dap.get(f) == x["Vai trò"] and gan.get(f) != x["Vai trò"] for f in ids):  # dòng còn cần = có file mà nó quyết vai trò cuối, máy chưa ra
                con.append(x)
        print(f"{ten}: {len(rows)} file · máy gán {len(gan)} ({100 * len(gan) / len(rows):.1f}%), đúng {len(dung)}"
              f" ({100 * len(dung) / max(len(gan), 1):.1f}% trên file đã gán) · cờ {co} · dòng LLM bước 1: {len(llm)} → còn {len(con)}")
        print("   theo lớp (gán/đúng):", ", ".join(f"{k} {v}/{nguon_dung[k]}" for k, v in nguon.most_common()))
        dw = [r["ID"] for r in rows if r.get("Loại") == "dwg" and r["ID"] not in gan]
        co_pdf = td.dwg_co_pdf(rows) & set(dw)
        if dw:
            print(f"   đặc trưng DWG có PDF (chưa thành luật, P3): {len(co_pdf)}/{len(dw)} DWG còn trống trúng, sai {sum(1 for f in co_pdf if dap.get(f) != 'Bản cũ/Trùng')}")
        if chi_tiet:
            for f in sorted(set(gan) - dung)[:15]:
                print(f"   SAI {f}: máy {gan[f]} ({may[f]['Nguồn vai trò']}) · đáp án {dap.get(f)!r} · {theo_id[f]['Đường dẫn'][-60:]} {theo_id[f].get('Trong zip', '')[-40:]}")
            for x in con[:12]:
                print("   CÒN", {k: v for k, v in x.items() if k != "_file"})


if __name__ == "__main__" and "--tao-mau" not in sys.argv and "--de-xuat" not in sys.argv:
    do("--chi-tiet" in sys.argv)


def nap_mau(ten):
    m = json.load(open(os.path.join(MAU, ten + ".json"), encoding="utf-8"))
    rows = [{k: v for k, v in r.items() if not k.endswith("cuối")} for r in m["rows"]]
    return m, rows, {r["ID"]: r.get("Vai trò cuối", "") for r in m["rows"]}


def de_xuat(chi_tiet=False, luat=None):
    """Chạy --de-xuat-luat trên 4 bộ mẫu rồi chấm mỗi luật CHUNG trên cả 4 dự án (cổng: đúng 100% ở mọi dự án). -> {khóa: luật}."""
    gop = {}
    for ten in DU_AN:
        m, rows, dap = nap_mau(ten)
        may = td.gan_vai_tro_may(rows, m["ck"], m["cfg"], crc_dia=lambda r: m["ck"].get(r["ID"], {}).get("crc"), luat=luat)
        tool = [dict(r, **{"Vai trò": may.get(r["ID"], {}).get("Vai trò", "")}) for r in rows]
        dong = [x for x in m["llm"] if td.file_buoc(x["_file"])[2] in ("kiemke", "user")]
        ds = td.de_xuat_luat(tool, dap, dong, m["cfg"])
        print(f"{ten}: {len(ds)} luật đề xuất ({sum(1 for l in ds if l['pham_vi'] == 'chung')} CHUNG)")
        for l in ds:
            k = json.dumps([l["vai_tro"], l["dk"]], ensure_ascii=False, sort_keys=True)
            g = gop.setdefault(k, dict(l, tu=[]))
            g["tu"].append(ten)
            if chi_tiet or l["pham_vi"] == "chung":
                print(f"   [{l['pham_vi'].upper()}] {l['vai_tro']} ← " + " & ".join(d['dac_trung'] + ('~' + d['rx'] if 'rx' in d else '') for d in l['dk'])
                      + f" · sửa được {l['sua_duoc']}, sai {len(l['sai'])} · {l['ly_do']}")
    print("\nLuật CHUNG chấm trên 4 dự án, file luật THẮNG khi áp thật (thắng/đúng/sai):")
    for k, l in gop.items():
        if l["pham_vi"] != "chung":
            continue
        o = []
        chung = td.nap_luat()[0] + [dict(l, id="ung", trang_thai="duyet")]
        for ten in DU_AN:  # chấm như khi áp thật: chỉ file luật này THẮNG (không lớp cao hơn: cấu hình, luật riêng, cấu trúc, luật chung ưu tiên hơn)
            m, rows, dap = nap_mau(ten)
            ct = {}
            may = td.gan_vai_tro_may(rows, m["ck"], m["cfg"], crc_dia=lambda r: m["ck"].get(r["ID"], {}).get("crc"), luat=(chung, []), chi_tiet=ct)
            thang = [f for f, x in may.items() if x.get("Nguồn vai trò") == "Luật chung" and ct.get(f, (0, 0))[1] == "ung"]
            sai = [f for f in thang if dap.get(f) and dap[f] != l["vai_tro"]]
            l.setdefault("sai_4", {})[ten] = sai
            o.append(f"{ten} {len(thang)}/{len(thang) - len(sai)}/{len(sai)}" + (f" {sai[:4]}" if sai else ""))
        l["cham"] = o
        print(f"   {l['vai_tro']} ← " + " & ".join(d['dac_trung'] + ('~' + d['rx'] if 'rx' in d else '') for d in l['dk']) + f" (từ {', '.join(l['tu'])}): " + " · ".join(o))
    return gop


if __name__ == "__main__" and "--de-xuat" in sys.argv:
    de_xuat("--chi-tiet" in sys.argv)
