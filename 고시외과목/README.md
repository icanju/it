# 고시 외 과목 자동 수집·판정 도구

준비(한 번만)
    pip install playwright openpyxl olefile pypdf
    playwright install chromium

실행
    python collect.py --url "https://www.edunet.net/sprApprSbjct/list/11" --tab 승인완료 --headed
    (뜬 창에서 교육 디지털 원패스로 로그인하면 목록 표가 보일 때 자동으로 진행)
    python to_sheet.py out/*/rows.csv

성취기준까지 받을 때
    python collect.py --url "<주소>" --tab 승인완료 --headed --download sw
    python extract_standards.py out/*/rows.csv          → 성취기준_정리.xlsx
직접 받은 파일만 정리할 때
    python extract_standards.py <파일을 모은 폴더>

Claude Code에서 쓸 때는 이 폴더에서 claude를 실행하고
"CLAUDE.md대로 고시 외 과목을 전수 수집해서 판정 엑셀 만들어 줘"라고 요청하면 된다.
처음 한 번은 사이트 구조에 맞춰 선택자를 고치는 단계가 필요하다.
