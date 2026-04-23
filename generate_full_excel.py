#!/usr/bin/env python3
"""315개 전체 프로젝트에 대해 건설사 정보를 포함한 엑셀 생성"""
import csv
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill

# 검색으로 확인된 건설사 정보 (번호: (건설사, 한화메모))
found = {
    3: ("코오롱글로벌 / 현대건설", ""),
    5: ("동부건설", ""),
    6: ("HDC현대산업개발", ""),
    7: ("대림건설", ""),
    9: ("GS건설", ""),
    10: ("태영건설", ""),
    12: ("롯데건설", ""),
    13: ("HDC현대산업개발, 현대건설, 포스코건설", ""),
    14: ("롯데건설", ""),
    17: ("HDC현대산업개발, 현대건설, 포스코건설", ""),
    18: ("GS건설", ""),
    21: ("대우건설, 롯데건설, 현대엔지니어링", ""),
    22: ("중흥건설", ""),
    23: ("현대건설, 포스코이앤씨", ""),
    28: ("호반건설", ""),
    31: ("동원개발", ""),
    35: ("범양건영", ""),
    39: ("한양건설", ""),
    40: ("코오롱글로벌", ""),
    41: ("라온건설", ""),
    42: ("대명종합건설", ""),
    43: ("DL건설", ""),
    44: ("HL디앤아이한라 / 대우건설", ""),
    45: ("제일건설", ""),
    47: ("제일건설", ""),
    61: ("미정 (시행: 신세계프라퍼티)", ""),
    65: ("HDC현대산업개발, 현대건설, 포스코건설", ""),
    67: ("HDC현대산업개발, 현대건설, 포스코건설", ""),
    69: ("GS건설", ""),
    90: ("포스코이앤씨", ""),
    98: ("DL이앤씨", ""),
    106: ("", ""),
    137: ("포스코이앤씨", ""),
    152: ("호반건설", ""),
    154: ("포스코이앤씨", ""),
    155: ("포스코이앤씨", ""),
    156: ("롯데건설", ""),
    179: ("롯데건설", ""),
    216: ("포스코이앤씨", ""),
    220: ("포스코이앤씨", ""),
    226: ("BS한양", ""),
    227: ("DL이앤씨", ""),
    230: ("CJ대한통운 건설부문", ""),
    233: ("", ""),
    241: ("한신공영", ""),
    250: ("쌍용건설", "한화그룹 63빌딩 별관 리모델링 (퐁피두센터 한화)"),
    254: ("포스코이앤씨", ""),
    256: ("GS건설, SK에코플랜트", ""),
    258: ("", ""),
    261: ("대우건설", ""),
    265: ("DL이앤씨", ""),
    269: ("부영주택", ""),
    271: ("대우건설", ""),
    282: ("HJ중공업", ""),
    293: ("현대건설 컨소시엄", ""),
    308: ("", ""),
    309: ("대우건설", ""),
    310: ("포스코이앤씨", ""),
}

# CSV에서 프로젝트 데이터 로드
projects = []
with open('/Users/mighty/codes/guest-seokin/projects_raw.csv', 'r', encoding='utf-8-sig') as f:
    reader = csv.DictReader(f)
    for row in reader:
        projects.append(row)

# 엑셀 생성
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "건설사 조사 (1-315)"

# 스타일
header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
header_font = Font(bold=True, size=11, color="FFFFFF")
thin_border = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'), bottom=Side(style='thin')
)
wrap = Alignment(wrap_text=True, vertical='top')
hanwha_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

# 헤더
headers = ["번호", "날짜", "Project Code", "프로젝트명", "대지위치", "건설사/시공사", "한화건설 메모"]
col_widths = [6, 10, 14, 50, 55, 40, 35]

for col, (h, w) in enumerate(zip(headers, col_widths), 1):
    cell = ws.cell(row=1, column=col, value=h)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal='center', vertical='center')
    cell.border = thin_border
    ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = w

# 데이터 입력
for row_idx, proj in enumerate(projects, 2):
    num = int(proj['num'])
    builder = ""
    hanwha_memo = ""
    if num in found:
        builder, hanwha_memo = found[num]

    values = [num, proj['date'], proj['code'], proj['name'], proj['location'], builder, hanwha_memo]
    for col_idx, val in enumerate(values, 1):
        cell = ws.cell(row=row_idx, column=col_idx, value=val)
        cell.border = thin_border
        cell.alignment = wrap
        if hanwha_memo:
            cell.fill = hanwha_fill

# 저장
output_path = "/Users/mighty/codes/guest-seokin/건설사_조사_전체.xlsx"
wb.save(output_path)
print(f"엑셀 파일 생성 완료: {output_path}")
print(f"총 {len(projects)}개 프로젝트, 건설사 확인: {len(found)}개")
