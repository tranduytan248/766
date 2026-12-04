# -*- coding: utf-8 -*-
"""Trích các danh sách Cổng trong thư mục 766/ ra JSON (danh_sach_cong/l*.json) cho classify4.py.

  python -X utf8 trich_json.py            # trích tất cả
  python -X utf8 trich_json.py l41 l42    # chỉ trích vài danh sách

Mỗi JSON: {'src', 'meta', 'hdr', 'rows'} (fastx.parse_list). Chạy lại mỗi khi đã nạp dữ liệu Cổng mới.
"""
import glob, json, os, sys, time
from concurrent.futures import ProcessPoolExecutor, as_completed

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import fastx  # noqa: E402
import nap_du_lieu_quantricong as nap  # noqa: E402

DST = nap.DST_DEFAULT
OUT = os.path.join(HERE, 'danh_sach_cong')


def t(crit, kind):
    return nap.target_path(DST, crit, kind)


def so_hoa_files():
    """Danh sách 4.x nhận dạng theo dòng meta (Chỉ số / Danh sách / Số liệu), không theo tên thư mục —
    vì trước 04/12 danh sách 4.5 hồ sơ từng nằm nhầm trong thư mục 'TTHC TRIỂN KHAI…'."""
    best = {}
    for f in glob.glob(os.path.join(DST, nap.SH, '*', '*.xlsx')):
        if os.path.basename(f).startswith('~'):
            continue
        b = nap.Book(f)
        meta, _, hdr, _ = nap.head(b, b.names[0])
        cs = str((meta.get('Chỉ số') or [''])[0])[:3]
        ds = (meta.get('Danh sách') or [''])[0]
        sl = (meta.get('Số liệu') or [''])[0]
        if not cs.startswith('4.') or sl not in ('Mẫu số', 'Tử số'):
            continue
        key = ('l45' if cs == '4.5' and ds == 'Hồ sơ' else 'l45tthc' if cs == '4.5' else 'l' + cs.replace('.', '')) \
            + ('_mau' if sl == 'Mẫu số' else '_tu')
        if key not in best or os.path.getmtime(f) > os.path.getmtime(best[key]):
            best[key] = f
    return {k: (v, None) for k, v in best.items()}


def jobs():
    j = {
        'l11_mau': (t('1.1', 'Mẫu số'), None),
        'l11_con': (t('1.1', 'Còn lại'), None),
        'l31_mau': (t('3.1', 'Mẫu số'), '3.1 TTHC'),
        'l32_all': (t('DV:tong', 'Tổng hợp'), '3.2 DVC'),
        'l3_tong': (t('DV:tong', 'Tổng hợp'), 'Tổng hợp'),
        'l33_mau': (t('3.3', 'Mẫu số'), '3.3 Hồ sơ'),
        'l33_tu': (t('3.3', 'Tử số'), '3.3 Hồ sơ'),
        'l63_mau': (t('6.3', 'Mẫu số'), None),
        'l63_con': (t('6.3', 'Còn lại'), None),
    }
    for c, pre in (('6.1', 'l61'), ('6.2', 'l62')):
        for k, short in (('Mẫu số', 'Mẫu'), ('Tử số', 'Tử'), ('Còn lại', 'Còn')):
            j[f'{pre}_{short}'] = (t(c, k), None)
    j.update(so_hoa_files())
    return j


def run(name, src, sheet):
    t0 = time.time()
    meta, hdr, data = fastx.parse_list(src, sheet)
    json.dump({'src': src, 'meta': meta, 'hdr': hdr, 'rows': data},
              open(os.path.join(OUT, name + '.json'), 'w', encoding='utf-8'), ensure_ascii=False)
    return name, len(data), time.time() - t0


if __name__ == '__main__':
    os.makedirs(OUT, exist_ok=True)
    J = jobs()
    want = sys.argv[1:]
    if want:
        J = {k: v for k, v in J.items() if any(k.startswith(w) for w in want)}
    miss = [k for k, (f, _) in J.items() if not f or not os.path.exists(f)]
    for k in miss:
        print(f'  ! thiếu file cho {k}: {J[k][0]}')
        J.pop(k)
    print(f'Trích {len(J)} danh sách vào {OUT} ...', flush=True)
    with ProcessPoolExecutor(max_workers=4) as pool:
        fs = {pool.submit(run, k, f, sh): k for k, (f, sh) in J.items()}
        for f in as_completed(fs):
            try:
                k, n, sec = f.result()
                print(f'  ✓ {k}: {n:,} dòng ({sec:.0f}s) <- {os.path.relpath(J[k][0], DST)}', flush=True)
            except Exception as e:  # noqa
                print(f'  ! {fs[f]}: {e}', flush=True)
