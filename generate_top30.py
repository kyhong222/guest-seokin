#!/usr/bin/env python3
"""1~30번 프로젝트 - 시공사/시행사/건설사 상세 엑셀"""
import csv
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill

# (번호, 시공사, 시행사, 건설사(건축주), 한화메모)
data = {
    1: ("", "", "", ""),
    2: ("", "", "", ""),
    3: ("코오롱글로벌", "코오롱글로벌", "코오롱글로벌 (하늘채 스카이앤)", ""),
    4: ("미정", "에이젯원", "", ""),
    5: ("동부건설", "태원이앤씨", "동부건설", ""),
    6: ("HDC현대산업개발", "하나자산신탁, 제이케이미래", "HDC현대산업개발 (아이파크 스위트)", ""),
    7: ("대림건설(현 DL이앤씨)", "LH(한국토지주택공사)", "대림건설 (e편한세상 지제역)", ""),
    8: ("미확인", "LH(한국토지주택공사)", "", ""),
    9: ("GS건설", "DCRE(OCI 자회사)", "GS건설 (송도자이 크리스탈오션)", ""),
    10: ("태영건설", "용인8구역 주택재개발정비사업조합", "태영건설", ""),
    11: ("", "", "", ""),
    12: ("롯데건설", "원당4구역 주택재개발정비사업조합", "롯데건설 (원당역 롯데캐슬 스카이엘)", ""),
    13: ("HDC현대산업개발, 현대건설, 포스코건설", "DCRE(OCI 자회사)", "HDC현대산업개발 컨소시엄 (시티오씨엘)", ""),
    14: ("롯데건설", "백송홀딩스(시행)", "롯데건설 (르엘 리버파크 센텀)", ""),
    15: ("동일하이빌", "", "동일하이빌 (동일하이빌 파크테라스)", ""),
    16: ("현대엔지니어링", "㈜엠.이.에이치(M.E.H)", "현대엔지니어링", ""),
    17: ("HDC현대산업개발, 현대건설, 포스코건설", "DCRE(OCI 자회사)", "HDC현대산업개발 컨소시엄 (시티오씨엘)", ""),
    18: ("GS건설", "", "GS건설 (대구역자이 더 스타)", ""),
    19: ("미확인", "LH(한국토지주택공사)", "", ""),
    20: ("", "", "", ""),
    21: ("대우건설, 롯데건설, 현대엔지니어링", "광명제2R구역 주택재개발정비사업조합", "대우건설 컨소시엄 (트리우스 광명)", ""),
    22: ("중흥건설", "천호1 도시환경정비사업조합", "중흥건설", ""),
    23: ("현대건설, 포스코이앤씨", "구리 수택동 재개발정비사업조합", "현대건설 컨소시엄", ""),
    24: ("", "", "", ""),
    25: ("", "", "", ""),
    26: ("", "", "", ""),
    27: ("", "", "", ""),
    28: ("호반건설", "광명제10R구역 주택재개발정비사업조합", "호반건설 (호반써밋 그랜드에비뉴)", ""),
    29: ("", "", "", ""),
    30: ("", "", "", ""),
}

# CSV 로드
projects = []
with open('/Users/mighty/codes/guest-seokin/projects_raw.csv', 'r', encoding='utf-8-sig') as f:
    for row in csv.DictReader(f):
        projects.append(row)

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "건설사 조사 (1-30)"

header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
header_font = Font(bold=True, size=11, color="FFFFFF")
thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
wrap = Alignment(wrap_text=True, vertical='top')
hanwha_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

headers = ["번호", "날짜", "Project Code", "프로젝트명", "대지위치", "시공사", "시행사", "건설사(건축주)", "한화건설 메모"]
col_widths = [6, 10, 14, 45, 50, 35, 35, 40, 30]

for col, (h, w) in enumerate(zip(headers, col_widths), 1):
    cell = ws.cell(row=1, column=col, value=h)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal='center', vertical='center')
    cell.border = thin_border
    ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = w

for row_idx, proj in enumerate(projects[:30], 2):
    num = int(proj['num'])
    sigong, sihaeng, builder, hanwha = data.get(num, ("", "", "", ""))
    values = [num, proj['date'], proj['code'], proj['name'], proj['location'], sigong, sihaeng, builder, hanwha]
    for col_idx, val in enumerate(values, 1):
        cell = ws.cell(row=row_idx, column=col_idx, value=val)
        cell.border = thin_border
        cell.alignment = wrap
        if hanwha:
            cell.fill = hanwha_fill

output = "/Users/mighty/codes/guest-seokin/건설사_조사_1-30_상세.xlsx"
wb.save(output)
print(f"생성 완료: {output}")
