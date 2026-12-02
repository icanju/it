"""내려받은 첨부(HWP·HWPX·PDF·DOCX)에서 글자를 뽑고 성취기준을 찾아 엑셀로 정리한다.
사용: python extract_standards.py out/*/rows.csv   (자동 수집 결과)
      python extract_standards.py 내려받은폴더       (직접 받은 파일 모음)
결과: 성취기준_정리.xlsx, out/텍스트/*.txt(원문 텍스트, 점검용)
"""
import sys, csv, glob, re, zlib, struct, zipfile, pathlib, collections
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from classify import SW

# ---------- 글자 추출 ----------
def hwp5_text(path):
    import olefile
    ole = olefile.OleFileIO(str(path))
    hdr = ole.openstream('FileHeader').read()
    flags = struct.unpack('<I', hdr[36:40])[0]
    if flags & 0x04:
        raise ValueError('배포용(암호화) 문서')
    compressed = bool(flags & 0x01)
    secs = sorted([e for e in ole.listdir() if e[0] == 'BodyText'], key=lambda e: int(e[1].replace('Section', '')))
    out = []
    for e in secs:
        data = ole.openstream(e).read()
        if compressed:
            data = zlib.decompress(data, -15)
        i = 0
        while i + 4 <= len(data):
            h = struct.unpack('<I', data[i:i + 4])[0]; i += 4
            tag, size = h & 0x3FF, (h >> 20) & 0xFFF
            if size == 0xFFF:
                size = struct.unpack('<I', data[i:i + 4])[0]; i += 4
            if tag == 67:  # HWPTAG_PARA_TEXT
                out.append(_para(data[i:i + size]))
            i += size
    return '\n'.join(out)

def _para(b):
    s, i, n = [], 0, len(b) // 2
    while i < n:
        c = struct.unpack('<H', b[2 * i:2 * i + 2])[0]
        if c < 32:
            if c in (0, 10, 13, 24, 25, 26, 27, 28, 29, 30, 31):
                if c in (10, 13): s.append('\n')
                i += 1
            elif c == 9:
                s.append('\t'); i += 8
            else:
                i += 8   # 확장·인라인 컨트롤은 8글자 크기
        else:
            s.append(chr(c)); i += 1
    return ''.join(s)

def hwpx_text(path):
    z = zipfile.ZipFile(path)
    names = sorted([n for n in z.namelist() if re.match(r'Contents/section\d+\.xml', n)],
                   key=lambda n: int(re.findall(r'\d+', n)[0]))
    out = []
    for n in names:
        x = z.read(n).decode('utf-8')
        for p in re.findall(r'<hp:p[ >].*?</hp:p>', x, flags=re.S):
            t = ''.join(re.findall(r'<hp:t(?: [^>]*)?>(.*?)</hp:t>', p, flags=re.S))
            t = re.sub(r'<[^>]+>', '', t)
            out.append(t.replace('&lt;', '<').replace('&gt;', '>').replace('&amp;', '&'))
    return '\n'.join(out)

def pdf_text(path):
    from pypdf import PdfReader
    return '\n'.join((pg.extract_text() or '') for pg in PdfReader(str(path)).pages)

def docx_text(path):
    x = zipfile.ZipFile(path).read('word/document.xml').decode('utf-8')
    return '\n'.join(re.sub(r'<[^>]+>', '', p) for p in re.findall(r'<w:p[ >].*?</w:p>', x, flags=re.S))

def extract(path):
    ext = path.suffix.lower()
    if ext == '.hwp': return hwp5_text(path)
    if ext == '.hwpx': return hwpx_text(path)
    if ext == '.pdf': return pdf_text(path)
    if ext == '.docx': return docx_text(path)
    raise ValueError(f'지원하지 않는 형식 {ext}')

# ---------- 성취기준 찾기 ----------
CODE = re.compile(r'\[\s*(\d{1,2}\s*[가-힣A-Za-z·]{1,12}\s*-?\s*\d{1,2}\s*-\s*\d{1,2})\s*\]')
def standards(text):
    flat = re.sub(r'\s+', ' ', text)
    ms = list(CODE.finditer(flat))
    found = collections.OrderedDict()
    for k, m in enumerate(ms):
        code = re.sub(r'\s+', '', m.group(1))
        if code in found:            # 해설 등에서 다시 나온 코드는 처음 것만
            continue
        end = ms[k + 1].start() if k + 1 < len(ms) else len(flat)
        body = flat[m.end():end].strip()
        cut = body.find('다.')
        stmt = body[:cut + 2] if 0 <= cut < 400 else body[:200]
        found[code] = (stmt, 0 <= cut < 400)
    return found

def credits(text):
    m = re.search(r'(\d)\s*학점', text)
    return m.group(1) if m else ''

def has_sw(s):
    return [w for w in SW if (re.search(r'(?<![A-Za-z])' + w + r'(?![A-Za-z])', s) if w.isascii() else w in s)]

# ---------- 실행 ----------
def main(csvs):
    txtdir = pathlib.Path('out/텍스트'); txtdir.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    s1 = wb.active; s1.title = '과목별 요약'
    s1.append(['교육청', '과목명', '판정(규칙)', '파일', '추출', '성취기준 수', '코드 예', '학점 후보',
               'SW어 포함 성취기준 비율', '확인 필요'])
    s2 = wb.create_sheet('성취기준')
    s2.append(['교육청', '과목명', '파일', '코드', '성취기준', 'SW어', '문장 끝 확인'])
    jobs = []
    for c in csvs:
        c = pathlib.Path(c)
        if c.is_dir():   # 직접 내려받은 파일을 모은 폴더: 파일 이름을 과목명으로 쓴다
            for f in sorted(c.iterdir()):
                if f.suffix.lower() in ('.hwp', '.hwpx', '.pdf', '.docx'):
                    jobs.append((c.parent, {'소속(기관)': '', '과목명': f.stem, '판정(규칙)': '', '첨부파일': f.name}, c.name))
        else:
            for r in csv.DictReader(open(c, encoding='utf-8-sig')):
                jobs.append((c.parent, r, '첨부'))
    for run, r, sub in jobs:
        if True:
            files = [f for f in (r.get('첨부파일') or '').split('; ') if f and not f.startswith('실패')]
            if not files:
                if r.get('첨부파일'):
                    s1.append([r.get('소속(기관)'), r.get('과목명'), r.get('판정(규칙)'), r.get('첨부파일'), '내려받기 실패', '', '', '', '', '다시 받기'])
                continue
            for f in files:
                p = run / sub / f
                try:
                    text = extract(p); status = '성공'
                except Exception as e:
                    s1.append([r.get('소속(기관)'), r.get('과목명'), r.get('판정(규칙)'), f, f'실패: {e}', '', '', '', '', '직접 열어 확인'])
                    continue
                (txtdir / (p.stem + '.txt')).write_text(text, encoding='utf-8')
                st = standards(text)
                sw_n = sum(1 for v in st.values() if has_sw(v[0]))
                memo = []
                if not st: memo.append('성취기준 코드 못 찾음(형식 확인)')
                if any(not ok for _, ok in st.values()): memo.append('문장 끝 못 찾은 성취기준 있음')
                if len(text.strip()) < 200: memo.append('글자 거의 없음(스캔본?)')
                s1.append([r.get('소속(기관)'), r.get('과목명'), r.get('판정(규칙)'), f, status, len(st),
                           next(iter(st), ''), credits(text), f'{sw_n}/{len(st)}' if st else '', ', '.join(memo)])
                if memo:
                    for cell in s1[s1.max_row]: cell.fill = PatternFill('solid', fgColor='FFF2CC')
                for code, (stmt, ok) in st.items():
                    s2.append([r.get('소속(기관)'), r.get('과목명'), f, code, stmt, ', '.join(has_sw(stmt)), '' if ok else '확인'])
    for ws, widths in ((s1, [18, 30, 10, 36, 12, 10, 14, 8, 14, 30]), (s2, [16, 26, 30, 14, 90, 16, 10])):
        for c in ws[1]: c.font = Font(bold=True)
        for i, w in enumerate(widths): ws.column_dimensions[chr(65 + i)].width = w
        ws.freeze_panes = 'A2'; ws.auto_filter.ref = ws.dimensions
    for row in s2.iter_rows(min_row=2):
        row[4].alignment = Alignment(wrap_text=True, vertical='top')
    wb.save('성취기준_정리.xlsx')
    print('성취기준_정리.xlsx 저장', s1.max_row - 1, '파일', s2.max_row - 1, '성취기준')

if __name__ == '__main__':
    main([f for a in sys.argv[1:] for f in (glob.glob(a) or [a])])   # 윈도우용 * 펼치기
