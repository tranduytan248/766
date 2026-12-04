# -*- coding: utf-8 -*-
"""Nạp file xuất từ quantricong.dichvucong.gov.vn (Đánh giá chất lượng phục vụ – 766) vào thư mục 766/.

Cổng xuất danh sách lớn thành .zip gồm nhiều phần "..._phan_N_trong_M.xlsx" (mỗi phần lặp lại các dòng tiêu đề).
Script này:
  1. tìm các file Cổng trong thư mục tải về (mặc định ~/Downloads),
  2. nhận dạng file thuộc chỉ tiêu nào, là Tổng hợp / Mẫu số / Tử số / Còn lại
     (theo tên sheet, dòng "Số liệu", số dòng so với bảng tổng hợp, hoặc nội dung cột trạng thái),
  3. gộp các phần (giữ dòng tiêu đề 1 lần, nối dữ liệu theo thứ tự phần),
  4. ghi đè vào đúng file trong 766/<Tiêu chí>/... (bản cũ chuyển sang 766/_BanCu/<thời điểm>/).

Mặc định CHỈ IN KẾ HOẠCH, không ghi gì. Thêm --ghi để ghi đè.

  python -X utf8 nap_du_lieu_quantricong.py                       # xem kế hoạch
  python -X utf8 nap_du_lieu_quantricong.py --tu-ngay 03/12/2026  # chỉ lấy file xuất từ ngày này
  python -X utf8 nap_du_lieu_quantricong.py --tu-ngay 03/12/2026 --ghi
"""
import argparse, datetime as D, io, json, os, re, shutil, sys, zipfile
from concurrent.futures import ProcessPoolExecutor, as_completed
from xml.etree.ElementTree import iterparse

HERE = os.path.dirname(os.path.abspath(__file__))
DST_DEFAULT = os.path.normpath(os.path.join(HERE, '..', '..', '766'))
SRC_DEFAULT = os.path.join(os.path.expanduser('~'), 'Downloads')
NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
RNS = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
KINDS = ('Mẫu số', 'Tử số', 'Còn lại')

TD, SH, DV, TT = 'Tiến độ giải quyết', 'Số hóa hồ sơ', 'Dịch vụ công trực tuyến', 'Thanh toán trực tuyến'

# Đích: (thư mục nhóm, thư mục con hoặc tiền tố thư mục con, {loại: tên file})
# Thư mục con của Số hóa có hậu tố điểm/tỷ lệ thay đổi theo đợt -> khớp theo tiền tố.
TARGETS = {
    'TD:tong': (TD, '', {'Tổng hợp': 'Tổng hợp.xlsx'}),
    'SH:tong': (SH, '', {'Tổng hợp': 'TongHop.xlsx'}),
    'DV:tong': (DV, '', {'Tổng hợp': 'Tổng hợp.xlsx'}),
    'TT:tong': (TT, '', {'Tổng hợp': 'Tổng hợp.xlsx'}),
    '1.1': (TD, 'ChiTiet', {'Mẫu số': 'Mẫu số - Tổng số hồ sơ.xlsx', 'Tử số': 'Tử số - Hồ sơ đúng hạn - trong hạn.xlsx',
                            'Còn lại': 'Còn lại - Quá hạn.xlsx'}),
    '3.1': (DV, 'TỶ LỆ TTHC CUNG CẤP DỊCH VỤ CÔNG TRỰC TUYẾN', {
        'Mẫu số': 'Mẫu số - Tổng số TTHC trong phạm vi.xlsx', 'Tử số': 'Tử số - TTHC cung cấp DVCTT.xlsx',
        'Còn lại': 'Còn lại - TTHC chưa cung cấp DVCTT.xlsx'}),
    '3.2': (DV, 'TỶ LỆ DVCTT CÓ PHÁT SINH HỒ SƠ TRỰC TUYẾN', {
        'Mẫu số': 'Mẫu số - Tổng số DVCTT trong phạm vi.xlsx', 'Tử số': 'Tử số - DVCTT có phát sinh hồ sơ trực tuyến.xlsx',
        'Còn lại': 'Còn lại - DVCTT chưa phát sinh hồ sơ trực tuyến.xlsx'}),
    '3.3': (DV, 'TỶ LỆ HỒ SƠ TTHC THEO HÌNH THỨC NỘP HỒ SƠ', {
        'Mẫu số': 'Mẫu số - Tổng số hồ sơ.xlsx', 'Tử số': 'Tử số - Hồ sơ nộp trực tuyến.xlsx',
        'Còn lại': 'Còn lại - Hồ sơ nộp trực tiếp và theo hình thức khác.xlsx'}),
    '4.1': (SH, 'TỶ LỆ HỒ SƠ THỦ TỤC HÀNH CHÍNH CÓ CẤP KẾT QUẢ*', {
        'Mẫu số': 'Mẫu số - Tổng hồ sơ đủ điều kiện.xlsx', 'Tử số': 'Tử số - Hồ sơ có kết quả điện tử.xlsx'}),
    '4.2': (SH, 'TỶ LỆ HỒ SƠ THỦ TỤC HÀNH CHÍNH THỰC HIỆN SỐ HÓA*', {
        'Mẫu số': 'Mẫu số - Tổng hồ sơ thuộc thẩm quyền.xlsx', 'Tử số': 'Tử số - Hồ sơ đã số hóa.xlsx'}),
    '4.3': (SH, 'TỶ LỆ HỒ SƠ KHAI THÁC*', {
        'Mẫu số': 'Mẫu số - Tổng số hồ sơ tiếp nhận.xlsx', 'Tử số': 'Tử số - Hồ sơ khai thác, sử dụng lại dữ liệu số hóa.xlsx'}),
    '4.4': (SH, 'TỶ LỆ HỒ SƠ TTHC ĐƯỢC SỐ HÓA*', {
        'Mẫu số': 'Mẫu số - Tổng hồ sơ tiếp nhận.xlsx', 'Tử số': 'Tử số - Hồ sơ đã số hóa có kết nối, chia sẻ dữ liệu.xlsx'}),
    '4.5 HS': (SH, 'TỶ LỆ HỒ SƠ TTHC CÓ SỬ DỤNG THÔNG TIN*', {
        'Mẫu số': 'Mẫu số - Tổng hồ sơ thuộc phạm vi.xlsx', 'Tử số': 'Tử số - Hồ sơ sử dụng dữ liệu dân cư.xlsx'}),
    '4.5 TTHC': (SH, 'TỶ LỆ TTHC TRIỂN KHAI KẾT NỐI*', {
        'Mẫu số': 'Mẫu số - Tổng TTHC thuộc phạm vi.xlsx', 'Tử số': 'Tử số - TTHC kết nối, chia sẻ dữ liệu dân cư.xlsx'}),
    '6.1': (TT, 'Tỷ lệ TTHC có giao dịch thanh toán trực tuyến', {
        'Mẫu số': 'Mẫu số - TTHC có hồ sơ phát sinh nghĩa vụ tài chính.xlsx',
        'Tử số': 'Tử số - TTHC có giao dịch thanh toán trực tuyến.xlsx',
        'Còn lại': 'Còn lại - TTHC chưa có giao dịch thanh toán trực tuyến.xlsx'}),
    '6.2': (TT, 'Tỷ lệ TTHC có yêu cầu nghĩa vụ tài chính', {
        'Mẫu số': 'Mẫu số - TTHC có cấu hình phí, lệ phí.xlsx', 'Tử số': 'Tử số - TTHC có yêu cầu nghĩa vụ tài chính.xlsx',
        'Còn lại': 'Còn lại - TTHC chưa phát sinh yêu cầu nghĩa vụ tài chính.xlsx'}),
    '6.3': (TT, 'Tỷ lệ hồ sơ thanh toán trực tuyến', {
        'Mẫu số': 'Mẫu số - Tổng số hồ sơ phát sinh nghĩa vụ tài chính.xlsx', 'Tử số': 'Tử số - Hồ sơ thanh toán trực tuyến.xlsx',
        'Còn lại': 'Còn lại - Hồ sơ thanh toán theo hình thức khác.xlsx'}),
}

# Cột dùng để biết danh sách là Mẫu/Tử/Còn lại khi file không ghi rõ: (tên cột, hàm "dòng đạt")
KEYCOL = {
    '1.1': ('Tình trạng hạn', lambda v: v not in ('Quá hạn',)),
    '3.2': ('Có phát sinh hồ sơ trực tuyến không?', lambda v: str(v).strip().lower() in ('có', 'x', '1', 'true')),
    '3.3': ('Hình thức nộp', lambda v: v == 'Trực tuyến'),
    '6.2': ('Số hồ sơ có phí', lambda v: _num(v) > 0),
    '6.3': ('Hình thức TT', lambda v: v == 'Trực tuyến'),
}


def _num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0


# ---------------------------------------------------------------------------------------------------
# Đọc xlsx nhanh, giữ kiểu dữ liệu (số, ngày, chuỗi)
# ---------------------------------------------------------------------------------------------------
class Book:
    def __init__(self, data):
        self.z = zipfile.ZipFile(io.BytesIO(data) if isinstance(data, bytes) else data)
        names = set(self.z.namelist())
        wbx = self.z.read('xl/workbook.xml').decode('utf-8')
        rels = self.z.read('xl/_rels/workbook.xml.rels').decode('utf-8')
        tg = {}
        for m in re.finditer(r'<Relationship [^>]*>', rels):
            a = m.group(0)
            i = re.search(r'Id="([^"]+)"', a); t = re.search(r'Target="([^"]+)"', a)
            if i and t:
                p = t.group(1).lstrip('/')
                tg[i.group(1)] = p if p.startswith('xl/') else 'xl/' + p
        self.sheets = []
        for m in re.finditer(r'<sheet [^>]*>', wbx):
            a = m.group(0)
            nm = re.search(r'name="([^"]+)"', a).group(1)
            rid = re.search(r'r:id="([^"]+)"', a).group(1)
            nm = nm.replace('&amp;', '&').replace('&lt;', '<').replace('&gt;', '>').replace('&quot;', '"')
            if tg.get(rid) in names:
                self.sheets.append((nm, tg[rid]))
        self._ss = None
        self._dates = None

    @property
    def names(self):
        return [n for n, _ in self.sheets]

    def ss(self):
        if self._ss is None:
            self._ss = []
            if 'xl/sharedStrings.xml' in self.z.namelist():
                for ev, el in iterparse(self.z.open('xl/sharedStrings.xml')):
                    if el.tag == NS + 'si':
                        self._ss.append(''.join(t.text or '' for t in el.iter(NS + 't'))); el.clear()
        return self._ss

    def dates(self):
        """Tập chỉ số style (thuộc tính s) là định dạng ngày."""
        if self._dates is None:
            self._dates = set()
            if 'xl/styles.xml' in self.z.namelist():
                st = self.z.read('xl/styles.xml').decode('utf-8')
                fmt = {int(a): b for a, b in re.findall(r'<numFmt [^>]*numFmtId="(\d+)"[^>]*formatCode="([^"]*)"', st)}
                xfs = re.search(r'<cellXfs[^>]*>(.*?)</cellXfs>', st, re.S)
                if xfs:
                    for i, x in enumerate(re.findall(r'<xf [^>]*?/?>', xfs.group(1))):
                        m = re.search(r'numFmtId="(\d+)"', x)
                        fid = int(m.group(1)) if m else 0
                        code = re.sub(r'"[^"]*"|\[[^\]]*\]', '', fmt.get(fid, ''))
                        if 14 <= fid <= 22 or 45 <= fid <= 47 or (fid in fmt and re.search(r'[dyhs]|mm?m', code, re.I)
                                                                  and 'General' not in code):
                            self._dates.add(i)
        return self._dates

    def rows(self, sheet, limit=None):
        """Sinh (số dòng Excel, [giá trị...]) — bỏ dòng trống."""
        path = dict(self.sheets)[sheet]
        ss = self.ss(); dts = self.dates(); n = 0
        for ev, el in iterparse(self.z.open(path)):
            if el.tag != NS + 'row':
                continue
            r = {}
            for c in el.iter(NS + 'c'):
                typ = c.get('t'); v = c.find(NS + 'v')
                if typ == 'inlineStr':
                    val = ''.join(x.text or '' for x in c.iter(NS + 't'))
                elif v is None or v.text is None:
                    continue
                elif typ == 's':
                    val = ss[int(v.text)]
                elif typ in ('str', 'e'):
                    val = v.text
                elif typ == 'b':
                    val = v.text == '1'
                else:
                    t = v.text
                    f = float(t)
                    if int(c.get('s') or 0) in dts:
                        val = D.datetime(1899, 12, 30) + D.timedelta(days=f)
                        if val.microsecond:
                            val = val.replace(microsecond=0) + D.timedelta(seconds=round(val.microsecond / 1e6))
                    elif f.is_integer() and 'E' not in t and '.' not in t:
                        val = int(t)
                    else:
                        val = f
                ref = c.get('r'); k = 0
                for ch in ref:
                    if ch.isalpha():
                        k = k * 26 + ord(ch) - 64
                    else:
                        break
                r[k - 1] = val
            rn = int(el.get('r') or 0)
            el.clear()
            if r and any(x not in (None, '') for x in r.values()):
                yield rn, [r.get(i) for i in range(max(r) + 1)]
                n += 1
                if limit and n >= limit:
                    return

    def row_numbers(self, sheet):
        data = self.z.read(dict(self.sheets)[sheet])
        return [int(x) for x in re.findall(rb'<row [^>]*?r="(\d+)"', data)]


LIST_KEYS = ('Mã hồ sơ', 'Mã TTHC', 'Mã thủ tục', 'Mã', 'Mã DVC')


def is_header(r):
    """Dòng tiêu đề của danh sách (không tính bảng tổng hợp 'STT | Mã chỉ số')."""
    return len(r) > 1 and r[0] == 'STT' and r[1] in LIST_KEYS


def head(book, sheet, n=12):
    """(meta dict, các dòng trước tiêu đề, dòng tiêu đề, số dòng Excel của tiêu đề)."""
    meta = {}; pre = []
    for rn, r in book.rows(sheet, limit=n):
        if is_header(r):
            return meta, pre, r, rn
        pre.append(r)
        v = [x for x in r if x not in (None, '')]
        for i in range(0, len(v) - 1, 2):  # các cặp "Nhãn | Giá trị" trên cùng dòng
            if isinstance(v[i], str):
                meta.setdefault(v[i], v[i + 1:i + 2] + ([v[i + 2]] if v[i] == 'Số liệu' and len(v) > i + 2 else []))
    return meta, pre, None, None


# ---------------------------------------------------------------------------------------------------
# Tìm và nhận dạng file Cổng
# ---------------------------------------------------------------------------------------------------
PAT_UBND = re.compile(r'^UBND .+_Thời điểm xuất (\d{1,2})h(\d{2}) (\d{2})-(\d{2})-(\d{4})(?: ?\(\d+\))?\.(zip|xlsx)$')
PAT_H = re.compile(r'^H\d{2}_[A-Za-z]+_(\d{2})(\d{2})(\d{4})_(\d{2})(\d{2})(\d{2})(?: ?\(\d+\))?\.(zip|xlsx)$')
PAT_PART = re.compile(r'_phan_(\d+)_trong_(\d+)\.xlsx$')


def export_time(name):
    m = PAT_UBND.match(name)
    if m:
        h, mi, d, mo, y = map(int, m.groups()[:5]); return D.datetime(y, mo, d, h, mi)
    m = PAT_H.match(name)
    if m:
        d, mo, y, h, mi, s = map(int, m.groups()[:6]); return D.datetime(y, mo, d, h, mi, s)
    return None


class Export:
    def __init__(self, path):
        self.path = path; self.name = os.path.basename(path)
        self.time = export_time(self.name)
        self.err = None; self.parts = []
        if path.lower().endswith('.zip'):
            z = zipfile.ZipFile(path)
            ps = []
            for n in z.namelist():
                m = PAT_PART.search(n)
                if m:
                    ps.append((int(m.group(1)), int(m.group(2)), n))
                elif n.lower().endswith('.xlsx'):
                    ps.append((1, 1, n))
            ps.sort()
            tot = {t for _, t, _ in ps}
            if not ps:
                self.err = 'zip không có file xlsx'
            elif len(tot) > 1 or len(ps) != max(tot) or [p for p, _, _ in ps] != list(range(1, len(ps) + 1)):
                self.err = f'zip thiếu phần ({len(ps)} phần / ghi {sorted(tot)}) — tải lại'
            self.parts = [('zip', path, n) for _, _, n in ps]
        else:
            self.parts = [('file', path, None)]

    def book(self, i):
        kind, p, n = self.parts[i]
        if kind == 'zip':
            with zipfile.ZipFile(p) as z:
                return Book(z.read(n))
        return Book(open(p, 'rb').read())


def count_data_rows(ex, sheet):
    """Số dòng dữ liệu của 1 sheet trên mọi phần (đếm thẻ <row> sau dòng tiêu đề)."""
    n = 0; hdr_rn = None
    for i in range(len(ex.parts)):
        b = ex.book(i)
        if sheet not in b.names:
            continue
        if hdr_rn is None:
            _, _, hdr, hdr_rn = head(b, sheet)
            if hdr is None:
                return None
        n += sum(1 for r in b.row_numbers(sheet) if r > hdr_rn)
    return n


def province_counts(book, group):
    """Đọc bảng tổng hợp: {chỉ tiêu: {'Mẫu số': a, 'Tử số': b, 'Còn lại': a-b}} cho cấp tỉnh."""
    out = {}
    if group == 'TD' and 'Tổng hợp' in book.names:
        hdr = None
        for _, r in book.rows('Tổng hợp', limit=30):
            if r and r[0] == 'Tên chỉ số':
                hdr = r; continue
            if hdr and r and r[0]:
                d = dict(zip(hdr, r))
                if 'Tổng hồ sơ kỳ' in d:
                    out['1.1'] = {'Mẫu số': d['Tổng hồ sơ kỳ'], 'Tử số': d.get('Đúng/trong hạn'), 'Còn lại': d.get('Quá hạn')}
                    break
    if group == 'DV' and 'Tổng hợp' in book.names:
        hdr = None
        for _, r in book.rows('Tổng hợp', limit=30):
            if r and 'Mã chỉ số' in r:
                hdr = r; continue
            if hdr and r:
                d = dict(zip(hdr, r)); k = str(d.get('Mã chỉ số') or '')
                if re.match(r'^3\.\d$', k) and isinstance(d.get('Mẫu số'), (int, float)):
                    out[k] = {'Mẫu số': d['Mẫu số'], 'Tử số': d['Tử số'], 'Còn lại': d['Mẫu số'] - d['Tử số']}
    if group == 'TT' and 'Tổng hợp 6.x' in book.names:
        hdr = None
        for _, r in book.rows('Tổng hợp 6.x', limit=400):
            if r and r[0] == 'Đơn vị':
                hdr = r; continue
            if hdr and r and r[0] and str(r[0]).startswith('UBND tỉnh'):
                d = dict(zip(hdr, r)); k = str(d.get('Chỉ số') or '')[:3]
                if k not in out and isinstance(d.get('Tổng số'), (int, float)):
                    out[k] = {'Mẫu số': d['Tổng số'], 'Tử số': d['Số đạt'], 'Còn lại': d.get('Còn lại', d['Tổng số'] - d['Số đạt'])}
    if group == 'SH' and 'Tổng hợp' in book.names:
        hdr = None
        for _, r in book.rows('Tổng hợp', limit=30):
            if r and 'Mã' in r and 'Tổng số' in r:
                hdr = r; continue
            if hdr and r:
                d = dict(zip(hdr, r)); k = str(d.get('Mã') or '')
                if k == '4.5':
                    k = '4.5 TTHC' if 'Thủ tục' in str(d.get('Chỉ số')) else '4.5 HS'
                if isinstance(d.get('Tổng số'), (int, float)) and d.get('Cấp đơn vị') == 'Tỉnh/Thành phố':
                    out[k] = {'Mẫu số': d['Tổng số'], 'Tử số': d['Số đạt điều kiện'], 'Còn lại': d['Tổng số'] - d['Số đạt điều kiện']}
    return out


def identify(ex):
    """Trả về dict: crit, group/kind hoặc lý do không nhận dạng được."""
    b = ex.book(0)
    names = b.names; S = set(names)
    info = dict(sheets=names)
    if {'Tổng hợp', 'Kết quả xử lý hồ sơ'} <= S:
        return dict(info, crit='TD:tong', kind='Tổng hợp', counts=province_counts(b, 'TD'))
    if 'Tổng hợp' in S and {'4.1', '4.2'} <= S:
        return dict(info, crit='SH:tong', kind='Tổng hợp', counts=province_counts(b, 'SH'))
    if 'Tổng hợp' in S and {'3.1 TTHC', '3.2 DVC'} <= S:
        return dict(info, crit='DV:tong', kind='Tổng hợp', counts=province_counts(b, 'DV'))
    if 'Tổng hợp 6.x' in S and len(S) > 2:
        return dict(info, crit='TT:tong', kind='Tổng hợp', counts=province_counts(b, 'TT'))
    lists = [n for n in names if n not in ('Tổng hợp', 'Tổng hợp 6.x')]
    if len(lists) != 1:
        return dict(info, crit=None, why='không rõ loại file (sheet: %s)' % ', '.join(names))
    sh = lists[0]
    meta, pre, hdr, _ = head(b, sh)
    if hdr is None:
        return dict(info, crit=None, why=f'sheet {sh} không có dòng tiêu đề STT/Mã…')
    info.update(sheet=sh, hdr=hdr)
    crit = None; kind = None
    if sh == 'Kết quả xử lý hồ sơ':
        crit = '1.1'
    elif sh == '3.1 TTHC':
        crit = '3.1'
    elif sh == '3.2 DVC':
        crit = '3.2'
    elif sh == '3.3 Hồ sơ':
        crit = '3.3'
    elif sh.startswith('6.1'):
        crit = '6.1'
    elif sh.startswith('6.2'):
        crit = '6.2'
    elif sh.startswith('6.3'):
        crit = '6.3'
    elif 'Chỉ số' in meta:
        cs = str(meta['Chỉ số'][0]); m = re.match(r'^(4\.\d)', cs)
        if m:
            crit = m.group(1)
            if crit == '4.5':
                crit = '4.5 TTHC' if (meta.get('Danh sách') or [''])[0] == 'TTHC' else '4.5 HS'
        sl = meta.get('Số liệu') or []
        if sl and sl[0] in KINDS:
            kind = sl[0]
            info['expect'] = sl[1] if len(sl) > 1 else None
        elif sl and sl[0] == 'Tổng số':
            kind = 'Mẫu số'; info['expect'] = sl[1] if len(sl) > 1 else None
    if crit is None:
        return dict(info, crit=None, why=f'không nhận dạng được chỉ tiêu của sheet {sh}')
    own = province_counts(b, 'DV') if crit.startswith('3.') else {}
    return dict(info, crit=crit, kind=kind, own_counts=own.get(crit))


def resolve_kind(ex, info, counts):
    """Xác định Mẫu/Tử/Còn lại cho danh sách không ghi rõ. Trả về (list kinds, cách xác định, n)."""
    n = count_data_rows(ex, info['sheet'])
    if info.get('kind'):
        exp = info.get('expect')
        note = 'dòng "Số liệu" trong file' + ('' if exp in (None, n) else f' (ghi {exp:,} nhưng có {n:,} dòng!)')
        return [info['kind']], note, n
    cnt = info.get('own_counts') or counts.get(info['crit'])
    if cnt:
        ks = [k for k in KINDS if cnt.get(k) == n]
        if ks:
            return ks, 'số dòng khớp bảng tổng hợp (%s)' % ', '.join(f'{k} {cnt[k]:,}' for k in KINDS if cnt.get(k) is not None), n
    if info['crit'] in KEYCOL:
        col, good = KEYCOL[info['crit']]
        if col in info['hdr']:
            j = info['hdr'].index(col); g = b_ = 0
            for i in range(len(ex.parts)):
                bk = ex.book(i)
                if info['sheet'] not in bk.names:
                    continue
                past = False
                for _, r in bk.rows(info['sheet']):
                    if not past:
                        past = is_header(r); continue
                    v = r[j] if j < len(r) else None
                    if good(v):
                        g += 1
                    else:
                        b_ += 1
            k = 'Tử số' if b_ == 0 else ('Còn lại' if g == 0 else 'Mẫu số')
            return [k], f'nội dung cột "{col}" ({g:,} đạt / {b_:,} không đạt)', n
    return [], 'không xác định được (không có bảng tổng hợp cùng đợt khớp số dòng %s)' % (f'{n:,}' if n is not None else '?'), n


def target_path(dst, crit, kind):
    grp, sub, files = TARGETS[crit]
    fn = files.get(kind)
    if not fn:
        return None
    base = os.path.join(dst, grp)
    if sub.endswith('*'):
        pre = sub[:-1]
        cand = [d for d in os.listdir(base) if os.path.isdir(os.path.join(base, d)) and d.upper().startswith(pre.upper())] \
            if os.path.isdir(base) else []
        sub = sorted(cand)[0] if cand else pre.rstrip(' -')
    return os.path.join(base, sub, fn) if sub else os.path.join(base, fn)


# ---------------------------------------------------------------------------------------------------
# Gộp và ghi
# ---------------------------------------------------------------------------------------------------
def merge_write(src, out_tmp):
    """Gộp mọi phần của export vào 1 file xlsx (giữ các dòng tiêu đề của phần đầu, nối dữ liệu các phần sau).
    Trả về {sheet: (số dòng dữ liệu | None nếu sheet tổng hợp, STT đầu, STT cuối, STT liên tục?)}."""
    from openpyxl import Workbook
    from openpyxl.cell import WriteOnlyCell
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter
    ex = Export(src)
    wb = Workbook(write_only=True)
    bold = Font(bold=True)
    st = {}  # sheet -> trạng thái
    for i in range(len(ex.parts)):
        b = ex.book(i)
        for sh in b.names:
            s = st.get(sh)
            if s is None:
                s = st[sh] = dict(ws=wb.create_sheet(sh[:31]), first_part=True, has_hdr=False, closed=False,
                                  n=0, first=None, prev=None, cont=True)
            if s['closed']:
                continue
            ws = s['ws']; past = False; last_rn = 0
            for rn, r in b.rows(sh):
                if not past:
                    if s['first_part']:
                        for _ in range(rn - last_rn - 1):
                            ws.append([])  # giữ dòng trống như file gốc
                        last_rn = rn
                    if is_header(r):
                        past = True
                        if s['first_part']:
                            widths = [8, 30, 60] + [22] * max(0, len(r) - 3)
                            for k in range(len(r)):
                                ws.column_dimensions[get_column_letter(k + 1)].width = widths[k]
                            cells = []
                            for v in r:
                                c = WriteOnlyCell(ws, value=v); c.font = bold; cells.append(c)
                            ws.append(cells); s['has_hdr'] = True
                        continue
                    if s['first_part']:
                        ws.append(r)
                    continue
                cells = []
                for v in r:
                    c = WriteOnlyCell(ws, value=v)
                    if isinstance(v, D.datetime):
                        c.number_format = 'dd/mm/yyyy hh:mm:ss'
                    cells.append(c)
                ws.append(cells)
                s['n'] += 1
                v0 = r[0] if isinstance(r[0], int) else None
                if s['first'] is None:
                    s['first'] = v0
                if s['prev'] is not None and v0 is not None and v0 != s['prev'] + 1:
                    s['cont'] = False
                s['prev'] = v0
            if not s['has_hdr']:
                s['closed'] = True  # sheet tổng hợp (không có dòng STT): chỉ lấy từ phần đầu tiên
            s['first_part'] = False
    wb.save(out_tmp)
    return {sh: ((s['n'] if s['has_hdr'] else None), s['first'], s['prev'], s['cont']) for sh, s in st.items()}


def do_job(job):
    src, targets, dst, backup_dir = job
    tmp = os.path.join(os.path.dirname(targets[0]), '~tmp_nap_' + os.path.basename(targets[0]))
    os.makedirs(os.path.dirname(targets[0]), exist_ok=True)
    stats = merge_write(src, tmp)
    done = []
    for t in targets:
        os.makedirs(os.path.dirname(t), exist_ok=True)
        if os.path.exists(t):
            rel = os.path.relpath(t, dst)
            bk = os.path.join(backup_dir, rel)
            os.makedirs(os.path.dirname(bk), exist_ok=True)
            try:
                shutil.move(t, bk)
            except PermissionError:
                raise RuntimeError(f'Không ghi được {rel}: file đang mở trong Excel? Đóng file rồi chạy lại.')
        shutil.copyfile(tmp, t)
        done.append(t)
    os.remove(tmp)
    return src, done, stats


# ---------------------------------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--nguon', default=SRC_DEFAULT, help='thư mục chứa file tải từ Cổng (mặc định ~/Downloads)')
    ap.add_argument('--dich', default=DST_DEFAULT, help='thư mục 766 (mặc định ../../766)')
    ap.add_argument('--tu-ngay', help='chỉ lấy file xuất từ ngày này (dd/mm/yyyy)')
    ap.add_argument('--file', nargs='*', help='chỉ xử lý các file này (tên hoặc đường dẫn)')
    ap.add_argument('--don-vi', default='UBND tỉnh Khánh Hòa', help='chỉ lấy file xuất của đơn vị này (mặc định UBND tỉnh Khánh Hòa)')
    ap.add_argument('--ghi', action='store_true', help='thực hiện gộp và ghi đè (mặc định chỉ in kế hoạch)')
    ap.add_argument('--so-luong', type=int, default=3, help='số tiến trình gộp song song (mặc định 3)')
    a = ap.parse_args()

    tu = D.datetime.strptime(a.tu_ngay, '%d/%m/%Y') if a.tu_ngay else None
    if a.file:
        files = [f if os.path.isabs(f) else os.path.join(a.nguon, f) for f in a.file]
    else:
        files = [os.path.join(a.nguon, f) for f in os.listdir(a.nguon)
                 if export_time(f) and (not PAT_UBND.match(f) or f.startswith(a.don_vi + '_'))]
    exs = []
    for f in sorted(files):
        ex = Export(f)
        if ex.time is None:
            ex.time = D.datetime.fromtimestamp(os.path.getmtime(f))
        if tu and ex.time < tu:
            continue
        exs.append(ex)
    print(f'Nguồn: {a.nguon}\nĐích : {a.dich}\nSố file Cổng tìm thấy: {len(exs)}' + (f' (xuất từ {a.tu_ngay})' if tu else ''))

    infos = []
    for ex in exs:
        if ex.err:
            print(f'  ! {ex.name}: {ex.err}'); continue
        try:
            infos.append((ex, identify(ex)))
        except Exception as e:  # noqa
            print(f'  ! {ex.name}: lỗi đọc ({e})')
    # bảng tổng hợp mới nhất của từng nhóm (trong đợt tải, nếu không có thì lấy file đang có trong 766/)
    counts = {}
    for ex, inf in sorted(infos, key=lambda x: x[0].time):
        if inf.get('kind') == 'Tổng hợp':
            counts.update(inf.get('counts') or {})
    for crit, grp in (('TD:tong', 'TD'), ('DV:tong', 'DV'), ('TT:tong', 'TT'), ('SH:tong', 'SH')):
        p = target_path(a.dich, crit, 'Tổng hợp')
        if os.path.exists(p):
            try:
                for k, v in province_counts(Book(p), grp).items():
                    counts.setdefault(k, v)
            except Exception:
                pass

    plan = {}  # đích -> (ex, mô tả)
    skipped = []
    for ex, inf in infos:
        if not inf.get('crit'):
            skipped.append((ex, inf['why'])); continue
        if inf.get('kind') == 'Tổng hợp':
            kinds, how, n = ['Tổng hợp'], 'file tổng hợp nhóm (%s)' % ', '.join(inf['sheets']), None
        else:
            kinds, how, n = resolve_kind(ex, inf, counts)
        if not kinds:
            skipped.append((ex, f"{inf['crit']}: {how}")); continue
        for k in kinds:
            t = target_path(a.dich, inf['crit'], k)
            if not t:
                skipped.append((ex, f"{inf['crit']}: không có file đích cho loại {k}")); continue
            old = plan.get(t)
            if old and (old[0].time, old[2] or 0) >= (ex.time, n or 0):
                skipped.append((ex, f'cũ hơn/trùng với {old[0].name}')); continue
            if old:
                skipped.append((old[0], f'cũ hơn/trùng với {ex.name}'))
            plan[t] = (ex, f"{inf['crit']} · {k} · {how}", n)

    print('\nKẾ HOẠCH GHI ĐÈ:')
    for t in sorted(plan):
        ex, desc, n = plan[t]
        print(f'  {os.path.relpath(t, a.dich)}\n      <- {ex.name}  [{len(ex.parts)} phần, xuất {ex.time:%d/%m/%Y %H:%M}'
              + (f', {n:,} dòng' if n is not None else '') + f']\n         {desc}')
    if skipped:
        print('\nBỎ QUA:')
        for ex, why in skipped:
            print(f'  - {ex.name}: {why}')
    if not a.ghi:
        print('\n(Chưa ghi gì. Kiểm tra kế hoạch rồi chạy lại với --ghi.)')
        return

    stamp = D.datetime.now().strftime('%Y%m%d_%H%M%S')
    backup = os.path.join(a.dich, '_BanCu', stamp)
    jobs = {}
    for t, (ex, desc, n) in plan.items():
        jobs.setdefault(ex.path, []).append(t)
    manifest_p = os.path.join(a.dich, '_nguon_du_lieu_cong.json')
    manifest = json.load(open(manifest_p, encoding='utf-8')) if os.path.exists(manifest_p) else {}
    print(f'\nĐang gộp {len(jobs)} file (bản cũ chuyển vào {os.path.relpath(backup, a.dich)})...', flush=True)
    errs = 0
    with ProcessPoolExecutor(max_workers=max(1, a.so_luong)) as pool:
        futs = {pool.submit(do_job, (src, ts, a.dich, backup)): src for src, ts in jobs.items()}
        for f in as_completed(futs):
            src = futs[f]
            try:
                _, done, stats = f.result()
            except Exception as e:  # noqa
                errs += 1; print(f'  ! {os.path.basename(src)}: {e}', flush=True); continue
            for t in done:
                ex, desc, n = plan[t]
                rel = os.path.relpath(t, a.dich)
                st = '; '.join(f'{k}: {v[0]:,} dòng' + ('' if v[3] else ' (STT không liên tục!)') for k, v in stats.items() if v[0] is not None)
                warn = ''
                lst = [v[0] for k, v in stats.items() if v[0] is not None and k not in ('Tổng hợp', 'Tổng hợp 6.x')]
                if n is not None and lst and lst[-1] != n:
                    warn = f'  !! số dòng gộp khác số dòng đếm ({n:,})'
                print(f'  ✓ {rel}: {st}{warn}', flush=True)
                manifest[rel.replace(os.sep, '/')] = dict(nguon=ex.name, xuat=ex.time.strftime('%d/%m/%Y %H:%M'), so_phan=len(ex.parts),
                                                          nap_luc=D.datetime.now().strftime('%d/%m/%Y %H:%M'), mo_ta=desc,
                                                          so_dong={k: v[0] for k, v in stats.items()})
    json.dump(manifest, open(manifest_p, 'w', encoding='utf-8'), ensure_ascii=False, indent=1, sort_keys=True)
    print(f'\nXong. Lỗi: {errs}. Nhật ký nguồn: {os.path.relpath(manifest_p, a.dich)}')
    print('Bước tiếp theo: python -X utf8 trich_json.py  →  classify4.py  →  build4.py')


if __name__ == '__main__':
    main()
