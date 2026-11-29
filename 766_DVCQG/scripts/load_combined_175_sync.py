import json
import os
import re

SCRATCH = r"C:\Users\K\.gemini\antigravity\brain\fedb68f0-1620-4c50-abbe-e029b927ca6e\scratch"


def load_combined_khoitao_ec0() -> tuple[dict[str, dict], dict[str, dict], dict[str, str]]:
    """
    Merge KhoiTaoHoSoBN (Trạng thái mới đăng ký, ErrorCode=0) from:
      1) /integration/dvcqg175/logs/completed (cache_175_dst1_all.json)
      2) Self-generated / modified XML runs sent directly via /integration/dvcqg175/mapi/--send-dvcqg
         (which bypass logs/completed).
    Returns: (kt_ec0_map, kt_any_last_map, kt_source_map)
    """
    dst1_recs = json.load(open(os.path.join(SCRATCH, "cache_175_dst1_all.json"), encoding="utf-8"))
    kt_ec0: dict[str, dict] = {}
    kt_any_last: dict[str, dict] = {}
    kt_src: dict[str, str] = {}

    for r in dst1_recs:
        if r["svc"] != "KhoiTaoHoSoBN" or not r["code"]:
            continue
        c = r["code"]
        kt_any_last[c] = r
        if not r["has_err"] and r["ec"] == "0":
            rec = dict(r)
            rec["source"] = "175_logs_completed"
            kt_ec0[c] = rec
            kt_src[c] = "175_logs_completed"

    def add_selfgen(code: str, dt: str, kenh: str, n_tln: int, dsh: list[str], tsd: list[str], kho: list[str], csdl: list[str], script_tag: str) -> None:
        if not code:
            return
        rec = {
            "id": f"selfgen_{script_tag}",
            "code": code,
            "svc": "KhoiTaoHoSoBN",
            "dt": dt,
            "st": 2,
            "st175": "SELFGEN_EC0",
            "ec": "0",
            "has_err": 0,
            "unit": code.split("-")[0],
            "tthc": "",
            "kenh": kenh,
            "noi": "2",
            "hssh": "1",
            "vneid": "0",
            "tttt": "1",
            "lephi": "",
            "csdl": csdl,
            "n_tln": n_tln,
            "dsh": dsh,
            "tsd": tsd,
            "kho": kho,
            "source": f"TuGen_XML ({script_tag})",
        }
        kt_any_last[code] = rec
        if code not in kt_ec0:
            kt_ec0[code] = rec
            kt_src[code] = f"TuGen_XML ({script_tag})"

    # 1. JSONL fast-sync logs (all hardcoded KenhThucHien=2, DuocSoHoa=1, DuocTaiSuDung=2, DuocLayTuKhoDMQG=1, MaCSDL=1)
    for fn, tag in [
        ("batch_2b_fast_sync_log.jsonl", "batch_2b"),
        ("batch_2c_fast_sync_log.jsonl", "batch_2c"),
        ("batch_464_p1_log.jsonl", "batch_464"),
        ("batch_750_check_log.jsonl", "batch_750"),
    ]:
        fp = os.path.join(SCRATCH, fn)
        if not os.path.exists(fp):
            continue
        for line in open(fp, encoding="utf-8"):
            line = line.strip()
            if not line:
                continue
            row = json.loads(line)
            s1 = (row.get("steps") or {}).get("1_KhoiTaoHoSoBN") or {}
            if s1.get("ec") == 0:
                add_selfgen(row.get("code", "").strip(), row.get("ts", ""), "2", 1, ["1"], ["2"], ["1"], ["1"], tag)

    # 2. Pilot 5
    p5_fp = os.path.join(SCRATCH, "pilot_5_fast_sync_result.json")
    if os.path.exists(p5_fp):
        p5 = json.load(open(p5_fp, encoding="utf-8"))
        for c, info in (p5.get("results") or {}).items():
            s1 = (info.get("steps") or {}).get("1_KhoiTaoHoSoBN") or {}
            if s1.get("ec") == 0:
                add_selfgen(c.strip(), info.get("ts", "2026-11-29T08:00:00+0700"), "2", 1, ["1"], ["2"], ["1"], ["1"], "pilot_5")

    # 3. dvcqg_send_results.json + tphs_modified_xml.json (parse exact XML tags)
    ds_fp = os.path.join(SCRATCH, "dvcqg_send_results.json")
    tm_fp = os.path.join(SCRATCH, "tphs_modified_xml.json")
    if os.path.exists(ds_fp) and os.path.exists(tm_fp):
        ds = json.load(open(ds_fp, encoding="utf-8"))
        tm = json.load(open(tm_fp, encoding="utf-8"))
        mod_by_code = {r["code"].strip(): r for r in tm.get("records", []) if r.get("code")}
        sent_at = ds.get("sentAt", "2026-11-28T20:01:47+0700")
        for res in ds.get("results", []):
            c = (res.get("code") or "").strip()
            if str(res.get("errorCode")) == "0" and c in mod_by_code:
                x = mod_by_code[c].get("modifiedXml") or ""
                mk = re.search(r"<KenhThucHien>([^<]*)</KenhThucHien>", x)
                kenh = mk.group(1).strip() if mk else "2"
                n_tln = len(re.findall(r"<TaiLieuNop\b", x))
                dsh = sorted({v.strip() for v in re.findall(r"<DuocSoHoa>([^<]*)</DuocSoHoa>", x) if v.strip()})
                tsd = sorted({v.strip() for v in re.findall(r"<DuocTaiSuDung>([^<]*)</DuocTaiSuDung>", x) if v.strip()})
                kho = sorted({v.strip() for v in re.findall(r"<DuocLayTuKhoDMQG>([^<]*)</DuocLayTuKhoDMQG>", x) if v.strip()})
                csdl = sorted({v.strip() for v in re.findall(r"<MaCSDL>([^<]*)</MaCSDL>", x) if v.strip()})
                add_selfgen(c, sent_at, kenh, n_tln, dsh, tsd, kho, csdl, "tphs_modified")

    # 4. results_36_tphs.json
    r36_fp = os.path.join(SCRATCH, "results_36_tphs.json")
    if os.path.exists(r36_fp):
        for r in json.load(open(r36_fp, encoding="utf-8")):
            s1 = r.get("s1")
            if isinstance(s1, (list, tuple)) and len(s1) >= 1 and s1[0] == 0:
                add_selfgen(r.get("code", "").strip(), "2026-11-29T02:00:00+0700", "2", 1, ["1"], ["2"], ["1"], ["1"], "tphs_36")

    return kt_ec0, kt_any_last, kt_src


if __name__ == "__main__":
    ec0, any_last, src = load_combined_khoitao_ec0()
    from collections import Counter
    print(f"Combined KhoiTaoHoSoBN (ec=0): {len(ec0):,}")
    print("By source:", Counter(src.values()))
