"""고시 외 과목 목록 수집기 (Playwright).
- 목록 표를 글자 그대로 읽어 CSV로 저장하고, 쪽마다 화면을 캡처해 증빙으로 남긴다.
- 검색어를 비우면 전체 목록(전수)을 모은다.
사용: python collect.py --url <목록 페이지 주소> [--keyword 인공지능] [--tab 승인완료] [--max-pages 500] [--headed]
처음 실행 때 사이트 구조에 맞춰 SELECTORS를 고쳐야 할 수 있다(CLAUDE.md 참고).
"""
import argparse, csv, time, datetime, pathlib, re
from playwright.sync_api import sync_playwright
from classify import classify

SELECTORS = {
    # 비워 두면 기본 탐색을 쓴다. 사이트를 열어 본 뒤 정확한 선택자로 바꾸면 더 안정적이다.
    # 에듀넷 교육감 승인 과목(https://www.edunet.net/sprApprSbjct/list/11) 화면 구조에 맞춘 값
    'keyword_input': '#pstTtl',               # 과목명 입력칸
    'search_button': '#searchBtn',            # 검색 버튼
    'school_level_select': '#pstSchlLvlCd',   # 학교급 선택(일반 select)
    'school_level_value': '고등학교',
    'tab': '.sub_tab_box a:has-text("{tab}")',  # 승인 상태 탭(전체·승인완료 등)
    'current_page': '.pagination_box a.current_page',
    'next_page': '.pagination_box a.btn_next',  # 다음 묶음(11쪽 등)으로 넘어가는 버튼
}
LIST_API = 'getSprApprSbjctList'   # 목록 데이터를 주는 요청. 전체 건수 확인용
HEADER_KEYS = ['번호', '과목명', '작성일']
DELAY = 1.5   # 쪽 넘김 사이 대기(초). 사이트에 부담 주지 않게 줄이지 말 것

def find_table(page):
    for t in page.query_selector_all('table'):
        head = t.inner_text()[:300]
        if all(k in head for k in HEADER_KEYS):
            return t
    return None

def read_rows(table):
    heads = [h.inner_text().strip() for h in table.query_selector_all('thead th')] or \
            [h.inner_text().strip() for h in table.query_selector_all('tr')[0].query_selector_all('th,td')]
    rows, elems = [], []
    for tr in table.query_selector_all('tbody tr'):
        tds = tr.query_selector_all('td')
        cells = [c.inner_text().strip().replace('\n', ' ') for c in tds]
        if len(cells) == len(heads):
            rows.append(dict(zip(heads, cells))); elems.append(tds)
    return heads, rows, elems

def safe(s):
    return re.sub(r'[\\/:*?"<>|\s]+', '_', s).strip('_')[:60]

def download_attachments(page, heads, row, tds, folder):
    """첨부 칸의 링크·아이콘을 하나씩 눌러 내려받는다. 저장한 파일 이름 목록을 돌려준다."""
    if '첨부' not in heads: return []
    cell = tds[heads.index('첨부')]
    links = cell.query_selector_all('a, button, img[onclick], span[onclick]')
    saved = []
    for k, el in enumerate(links, 1):
        try:
            with page.expect_download(timeout=20000) as dl:
                el.click()
            d = dl.value
            ext = pathlib.Path(d.suggested_filename).suffix or '.bin'
            name = f"{safe(row.get('소속(기관)',''))}_{safe(row.get('과목명',''))}_{k}{ext}"
            d.save_as(str(folder / name)); saved.append(name)
            time.sleep(DELAY)
        except Exception as e:
            saved.append(f'실패:{type(e).__name__}')
    return saved

def go_next(page):
    cands = [SELECTORS['next_page']] if SELECTORS['next_page'] else \
            ['a[title*="다음"]', 'button[title*="다음"]', 'a[aria-label*="다음"]', 'a.next', 'button.next', 'a:has-text("›")', 'a:has-text(">")']
    # 숫자 쪽 링크가 있으면 현재 쪽 다음 숫자를 먼저 누른다
    cur = page.query_selector(SELECTORS.get('current_page') or '[aria-current="page"], .paging .on, .pagination .active, strong.on')
    if cur:
        try:
            n = int(cur.inner_text().strip())
            box = '.pagination_box ' if SELECTORS.get('current_page') else ''
            nxt = page.query_selector(f'{box}a:text-is("{n+1}")')
            if nxt:
                nxt.click(); return True
        except ValueError:
            pass
        if SELECTORS.get('current_page'):   # 다음 숫자가 없으면 다음 묶음 버튼. 마지막 쪽이면 끝
            el = page.query_selector(SELECTORS['next_page'])
            before = cur.inner_text().strip()
            if el and el.is_visible():
                el.click(); page.wait_for_load_state('networkidle'); time.sleep(DELAY)
                now = page.query_selector(SELECTORS['current_page'])
                return bool(now and now.inner_text().strip() != before)
            return False
    for sel in cands:
        el = page.query_selector(sel)
        if el and el.is_visible():
            el.click(); return True
    return False

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--url', required=True)
    ap.add_argument('--keyword', default='')
    ap.add_argument('--tab', default='승인완료')
    ap.add_argument('--max-pages', type=int, default=500)
    ap.add_argument('--headed', action='store_true', help='브라우저 창을 띄워 로그인 등을 직접 할 때')
    ap.add_argument('--login-wait', type=int, default=600, help='--headed에서 로그인을 기다리는 최대 초')
    ap.add_argument('--one-page', action='store_true', help='첫 쪽만 읽고 멈춤(구조 확인용)')
    ap.add_argument('--download', choices=['none', 'sw', 'all'], default='none',
                    help='첨부(과목 교육과정·성취기준) 내려받기: sw=판정 포함·경계만, all=전부')
    a = ap.parse_args()
    stamp = datetime.datetime.now().strftime('%Y%m%d_%H%M')
    tag = a.keyword or '전수'
    out = pathlib.Path(f'out/{stamp}_{tag}'); (out / 'shots').mkdir(parents=True, exist_ok=True)
    att = out / '첨부'; att.mkdir(exist_ok=True)
    with sync_playwright() as p:
        b = p.chromium.launch(headless=not a.headed)
        page = b.new_page(viewport={'width': 1600, 'height': 2000}, accept_downloads=True)
        total = {}
        def on_resp(resp):   # 사이트가 주는 전체 건수를 기록해 수집 건수와 대조한다
            if LIST_API in resp.url:
                try:
                    pp = (resp.json().get('data') or resp.json()).get('pagingProperty') or {}
                    if 'countItem' in pp: total['n'] = pp['countItem']
                except Exception:
                    pass
        page.on('response', on_resp)
        page.goto(a.url, wait_until='networkidle')
        if a.headed:
            # 창에서 사용자가 직접 로그인(교육 디지털 원패스)할 때까지 기다린다. 목록 표가 보이면 진행.
            # Enter 입력이 필요 없어 Claude Code가 실행해도 멈추지 않는다. 최대 --login-wait 초.
            print(f'브라우저 창에서 로그인하세요. 목록 표가 보이면 자동으로 진행합니다(최대 {a.login_wait}초).', flush=True)
            deadline = time.time() + a.login_wait
            while time.time() < deadline:
                try:
                    if '/sprApprSbjct/list' in page.url and find_table(page) and \
                       not page.query_selector('text=교사만 이용가능한 서비스입니다'):
                        break
                    if 'edunet.net' in page.url and '/sprApprSbjct/list' not in page.url \
                       and 'login' not in page.url.lower() and page.query_selector('text=로그아웃'):
                        page.goto(a.url, wait_until='networkidle')   # 로그인 후 다른 화면이면 목록으로
                except Exception:
                    pass   # 로그인 중 화면 이동
                page.wait_for_timeout(3000)
            page.wait_for_load_state('networkidle')
        page.wait_for_timeout(2000)
        if not find_table(page):
            print('목록 표가 보이지 않습니다. 로그인이 필요하면 --headed로 실행해 창에서 로그인하세요.'); b.close(); return
        if SELECTORS['school_level_select']:
            page.select_option(SELECTORS['school_level_select'], label=SELECTORS['school_level_value'])
        if a.keyword and SELECTORS['keyword_input']:
            page.fill(SELECTORS['keyword_input'], a.keyword)
        if SELECTORS['search_button']:
            page.click(SELECTORS['search_button']); page.wait_for_load_state('networkidle'); time.sleep(DELAY)
        if a.tab:
            t = page.query_selector(SELECTORS['tab'].format(tab=a.tab)) or page.query_selector(f'text="{a.tab}"')
            if t: t.click(); page.wait_for_load_state('networkidle'); time.sleep(DELAY)
            else: print(f'"{a.tab}" 탭을 찾지 못해 현재 탭 그대로 수집합니다')
        all_rows, seen, heads = [], set(), None
        for i in range(1, a.max_pages + 1):
            table = find_table(page)
            if not table:
                print('목록 표를 찾지 못함: CLAUDE.md의 1단계로 선택자를 확인하세요'); break
            heads, rows, elems = read_rows(table)
            key = tuple(r.get('번호', '') + r.get('과목명', '') for r in rows)
            if key in seen: break          # 같은 쪽이 다시 나오면 끝
            seen.add(key)
            page.screenshot(path=str(out / 'shots' / f'p{i:03d}.png'), full_page=True)
            for r, tds in zip(rows, elems):
                r['검색어'] = tag; r['탭'] = a.tab; r['수집일시'] = stamp
                j, _ = classify(r.get('관련교과', ''), r.get('과목명', ''))
                r['판정(규칙)'] = j
                if a.download == 'all' or (a.download == 'sw' and j in ('포함', '경계')):
                    if '2022' in r.get('교육과정', '') and r.get('상태', '승인완료') == '승인완료':
                        r['첨부파일'] = '; '.join(download_attachments(page, heads, r, tds, att))
            all_rows += rows
            print(f'{i}쪽 {len(rows)}행', flush=True)
            if a.one_page or not go_next(page): break
            page.wait_for_load_state('networkidle'); time.sleep(DELAY)
        b.close()
    if all_rows:
        cols = list(dict.fromkeys(['검색어', '탭', '수집일시'] + (heads or []) + ['판정(규칙)', '첨부파일']))
        with open(out / 'rows.csv', 'w', newline='', encoding='utf-8-sig') as f:
            w = csv.DictWriter(f, fieldnames=cols, extrasaction='ignore'); w.writeheader(); w.writerows(all_rows)
        print('저장:', out / 'rows.csv', len(all_rows), '행')
    if total.get('n') is not None:
        msg = f"화면 전체 건수 {total['n']}건, 수집 {len(all_rows)}행" + ('' if total['n'] == len(all_rows) else '  ← 다름! 쪽 넘김을 확인하세요')
        print(msg); (out / '건수확인.txt').write_text(msg, encoding='utf-8')

if __name__ == '__main__':
    main()
