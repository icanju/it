"""collect.py 결과(rows.csv 여러 개)를 합쳐 중복을 없애고 판정 규칙을 적용해 엑셀로 만든다.
사용: python to_sheet.py out/*/rows.csv
"""
import sys, csv, glob, collections
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from classify import classify, RULES
def g(r, *names):
    for n in names:
        if n in r and r[n] is not None: return r[n].strip()
    return ''
rows = []
for path in [f for a in sys.argv[1:] for f in (glob.glob(a) or [a])]:   # 윈도우는 *를 펼쳐 주지 않으므로 직접 펼침
    with open(path, encoding='utf-8-sig') as f:
        rows += list(csv.DictReader(f))
uniq, src = {}, collections.defaultdict(list)
for r in rows:
    k = (g(r, '소속(기관)', '소속'), g(r, '과목명'))
    src[k].append(f"{g(r,'검색어')} {g(r,'번호')}")
    uniq.setdefault(k, r)
wb = Workbook(); ws = wb.active; ws.title = '판정'
ws.append(['과목명', '교육청', '교육과정', '관련교과(원문)', '상태', '작성일', '잡힌 검색어·번호', '판정(규칙)', '근거', '검토자 1', '검토자 2', '메모'])
out_scope = wb.create_sheet('범위 밖'); out_scope.append(['과목명', '교육청', '교육과정', '관련교과', '상태', '작성일'])
fill = {'포함': 'E2F0D9', '경계': 'FFF2CC', '제외': 'F2F2F2'}
cnt = collections.Counter()
for (off, name), r in sorted(uniq.items()):
    cur, subj, st, dt = g(r, '교육과정'), g(r, '관련교과'), g(r, '상태'), g(r, '작성일')
    if '2022' not in cur or st != '승인완료' or g(r, '학교급') not in ('', '고등학교'):
        out_scope.append([name, off, cur, subj, st, dt]); continue
    j, why = classify(subj, name); cnt[j] += 1
    ws.append([name, off, cur, subj, st, dt, '; '.join(src[(off, name)]), j, why, '', '', ''])
    for c in ws[ws.max_row]: c.fill = PatternFill('solid', fgColor=fill[j])
for c in ws[1]: c.font = Font(bold=True)
ws.freeze_panes = 'A2'; ws.auto_filter.ref = ws.dimensions
s = wb.create_sheet('요약'); s.append(['판정', '과목 수'])
for k in ['포함', '경계', '제외']: s.append([k, cnt[k]])
r2 = wb.create_sheet('규칙'); r2.append(['항목', '내용'])
for x in RULES: r2.append(list(x))
wb.save('고시외과목_판정.xlsx'); print('고시외과목_판정.xlsx', dict(cnt))
