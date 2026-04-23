#!/usr/bin/env python3
"""315개 전체 프로젝트 - 시공사/시행사/건설사 상세 엑셀"""
import csv
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill

# (시공사, 시행사, 건설사(건축주), 한화메모)
data = {
    3: ("코오롱글로벌", "코오롱글로벌", "코오롱글로벌 (하늘채 스카이앤)", ""),
    5: ("동부건설", "태원이앤씨", "동부건설", ""),
    6: ("HDC현대산업개발", "하나자산신탁, 제이케이미래", "HDC현대산업개발 (아이파크 스위트)", ""),
    7: ("대림건설(현 DL이앤씨)", "LH", "대림건설 (e편한세상 지제역)", ""),
    8: ("", "LH", "", ""),
    9: ("GS건설", "DCRE(OCI 자회사)", "GS건설 (송도자이 크리스탈오션)", ""),
    10: ("태영건설", "용인8구역 재개발정비사업조합", "태영건설", ""),
    12: ("롯데건설", "원당4구역 재개발정비사업조합", "롯데건설 (원당역 롯데캐슬 스카이엘)", ""),
    13: ("HDC현대산업개발, 현대건설, 포스코건설", "DCRE(OCI 자회사)", "HDC현대산업개발 컨소시엄 (시티오씨엘)", ""),
    14: ("롯데건설", "백송홀딩스", "롯데건설 (르엘 리버파크 센텀)", ""),
    15: ("동일하이빌", "", "동일하이빌 (파크테라스)", ""),
    16: ("현대엔지니어링", "㈜엠.이.에이치", "현대엔지니어링", ""),
    17: ("HDC현대산업개발, 현대건설, 포스코건설", "DCRE(OCI 자회사)", "HDC현대산업개발 컨소시엄 (시티오씨엘)", ""),
    18: ("GS건설", "", "GS건설 (대구역자이 더 스타)", ""),
    19: ("", "LH", "", ""),
    21: ("대우건설, 롯데건설, 현대엔지니어링", "광명제2R구역 재개발정비사업조합", "대우건설 컨소시엄 (트리우스 광명)", ""),
    22: ("중흥건설", "천호1 도시환경정비사업조합", "중흥건설", ""),
    23: ("현대건설, 포스코이앤씨", "구리 수택동 재개발정비사업조합", "현대건설 컨소시엄", ""),
    28: ("호반건설", "광명제10R구역 재개발정비사업조합", "호반건설 (호반써밋 그랜드에비뉴)", ""),
    31: ("동원개발", "신세기건설", "동원개발 (SKY.V 센텀)", ""),
    35: ("범양건영", "", "범양건영 (범양레우스 센트럴포레)", ""),
    37: ("두산중공업", "한국자산신탁", "두산중공업 (트리마제 양산)", ""),
    39: ("한양건설", "오산세교 지역주택조합", "한양건설", ""),
    40: ("코오롱글로벌", "", "코오롱글로벌 (하늘채 스카이앤 2차)", ""),
    41: ("라온건설", "인천 신흥동3가 지역주택조합", "라온건설 (숭의역 라온프라이빗)", ""),
    42: ("대명종합건설", "", "대명종합건설 (대명루첸)", ""),
    43: ("DL건설", "홍익이노빌드", "DL건설 (e편한세상 시티 천안아산역)", ""),
    44: ("HL디앤아이한라 / 대우건설", "", "HL디앤아이한라 (한라비발디) / 대우건설", ""),
    45: ("제일건설", "인천계양효성PFV", "제일건설 (제일풍경채 인천 계양)", ""),
    47: ("제일건설", "인천계양효성PFV", "제일건설 (제일풍경채 인천 계양)", ""),
    62: ("GS건설", "", "GS건설", ""),
    64: ("", "LH, SH, 영등포구 (공동시행)", "", ""),
    65: ("HDC현대산업개발, 현대건설, 포스코건설", "DCRE(OCI 자회사)", "HDC현대산업개발 컨소시엄 (시티오씨엘)", ""),
    67: ("HDC현대산업개발, 현대건설, 포스코건설", "DCRE(OCI 자회사)", "HDC현대산업개발 컨소시엄 (시티오씨엘)", ""),
    69: ("GS건설", "", "GS건설", ""),
    90: ("포스코이앤씨", "", "포스코이앤씨 (더샵)", ""),
    98: ("DL이앤씨", "천호3 재건축정비사업조합", "DL이앤씨 (e편한세상 강동 프레스티지원)", ""),
    137: ("포스코이앤씨", "시빅센터PFV(시티코어)", "포스코이앤씨", ""),
    152: ("호반건설", "", "호반건설 (호반써밋 인천검단)", ""),
    154: ("포스코이앤씨", "느티마을3단지 리모델링조합", "포스코이앤씨", ""),
    155: ("포스코이앤씨", "느티마을4단지 리모델링조합", "포스코이앤씨", ""),
    156: ("롯데건설", "백송홀딩스", "롯데건설 (르엘 리버파크 센텀)", ""),
    179: ("롯데건설", "울산남구 B-08구역 재개발조합", "롯데건설", ""),
    216: ("포스코이앤씨", "", "포스코이앤씨 (녹양역 더씨엘59)", ""),
    220: ("포스코이앤씨", "시빅센터PFV(시티코어)", "포스코이앤씨", ""),
    226: ("BS한양", "금송구역 재개발정비사업조합", "BS한양", ""),
    227: ("DL이앤씨", "파라다이스그룹", "DL이앤씨", ""),
    230: ("CJ대한통운 건설부문", "캡스톤자산운용", "CJ대한통운 건설부문", ""),
    241: ("한신공영", "회원2구역 재개발정비사업조합", "한신공영", ""),
    250: ("쌍용건설", "한화생명(63빌딩 소유)", "쌍용건설", "63빌딩 별관 리모델링 (퐁피두센터 한화 서울) - 한화그룹 소유 건물"),
    254: ("포스코이앤씨", "수지보원 리모델링조합", "포스코이앤씨", ""),
    256: ("GS건설, SK에코플랜트", "노량진6구역 재개발조합", "GS건설 컨소시엄 (라클라체 자이드파인)", ""),
    261: ("대우건설", "㈜청라스마트시티", "대우건설", ""),
    265: ("DL이앤씨", "코리안리재보험", "DL이앤씨", ""),
    269: ("부영주택", "", "부영주택", ""),
    271: ("대우건설", "두산우성한신 리모델링조합", "대우건설", ""),
    282: ("HJ중공업", "사모1구역 재개발정비사업조합", "HJ중공업", ""),
    293: ("현대건설 컨소시엄", "LH", "현대건설 컨소시엄", ""),
    309: ("대우건설", "십정4구역 재개발정비사업조합", "대우건설", ""),
    310: ("포스코이앤씨", "상록타워 리모델링조합", "포스코이앤씨", ""),
}

projects = []
with open('/Users/mighty/codes/guest-seokin/projects_raw.csv', 'r', encoding='utf-8-sig') as f:
    for row in csv.DictReader(f):
        projects.append(row)

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "건설사 조사 (1-315)"

header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
header_font = Font(bold=True, size=11, color="FFFFFF")
thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
wrap = Alignment(wrap_text=True, vertical='top')
hanwha_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

headers = ["번호", "날짜", "Project Code", "프로젝트명", "대지위치", "시공사", "시행사", "건설사(건축주)", "한화건설 메모"]
col_widths = [6, 10, 14, 45, 50, 35, 35, 40, 35]

for col, (h, w) in enumerate(zip(headers, col_widths), 1):
    cell = ws.cell(row=1, column=col, value=h)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal='center', vertical='center')
    cell.border = thin_border
    ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = w

confirmed = 0
for row_idx, proj in enumerate(projects, 2):
    num = int(proj['num'])
    sigong, sihaeng, builder, hanwha = data.get(num, ("", "", "", ""))
    if sigong or sihaeng or builder:
        confirmed += 1
    values = [num, proj['date'], proj['code'], proj['name'], proj['location'], sigong, sihaeng, builder, hanwha]
    for col_idx, val in enumerate(values, 1):
        cell = ws.cell(row=row_idx, column=col_idx, value=val)
        cell.border = thin_border
        cell.alignment = wrap
        if hanwha:
            cell.fill = hanwha_fill

output = "/Users/mighty/codes/guest-seokin/건설사_조사_전체_상세.xlsx"
wb.save(output)
print(f"생성 완료: {output}")
print(f"총 {len(projects)}개 중 {confirmed}개 확인")
