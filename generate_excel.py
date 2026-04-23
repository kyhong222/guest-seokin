#!/usr/bin/env python3
"""1~10번 프로젝트에 대해 건설사 정보를 포함한 엑셀 생성"""
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill

# 데이터: (번호, 날짜, 코드, 프로젝트명, 대지위치, 건설사/시공사, 한화건설 메모)
projects = [
    (1, "2020.5", "HA20002", "수성구 중동 179 주거복합시설",
     "대구광역시 수성구 중동 179번지",
     "", ""),

    (2, "2020.5", "HA20003", "광산구 하남동 506-11 오피스텔",
     "경기도 광주시 광산구 하남동 506-11",
     "", ""),

    (3, "2020.6", "HA20005", "대전 중구 선화동 106-1번지 일원 주상복합",
     "대전 중구 선화동 106-1외 86필지",
     "코오롱글로벌 (하늘채 스카이앤) / 현대건설 (힐스테이트 선화 더와이즈)",
     ""),

    (4, "2020.7", "HA20006", "천안 쌍용지구 주상복합 신축공사",
     "천안 사북구 충무로 204일원",
     "에이젯원(시행), 라온프라이빗 쌍용 센트럴타워 (49층 민간임대)",
     ""),

    (5, "2020.7", "HA20008", "대구광역시 서구 내당동 965 주거복합 신축공사",
     "대구광역시 서구 내당동 965번지",
     "동부건설 (시공) / 태원이앤씨 (발주)",
     ""),

    (6, "2020.8", "HA20011", "남양주 별내지구 상업시설",
     "남양주시 별내지구 특별계획구역",
     "HDC현대산업개발 (별내역 아이파크 스위트 주상복합 등)",
     ""),

    (7, "2020.8", "HA20015", "평택 영신지구 도시개발사업 A3블록 아파트",
     "경기도 평택시 영신지구 도시개발사업부지 내 A3블록",
     "대림건설 (e편한세상 지제역, 1,516가구)",
     ""),

    (8, "2020.9", "HA20009", "성남판교대장지구 A-10BL 공동주택",
     "경기도 성남시 분당구 대장동 성남 판교대장지구 A-10BL",
     "LH 신혼희망타운 (시행: 한국토지주택공사, 시공사 미확인)",
     ""),

    (9, "2020.9", "HA20017", "송도랜드마크시티 A10블록 공동주택 신축공사",
     "인천광역시 연수구 송도동 396-7",
     "GS건설 (송도자이 크리스탈오션, 1,503가구)",
     ""),

    (10, "2020.10", "HA20013", "용인 8구역 주택재개발 정비사업",
      "경기도 용인시 처인구 김량장동 309번지 일원",
      "태영건설 (8개동, 지하2층~지상37층, 1,308세대)",
      ""),
]

# 엑셀 생성
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "건설사 조사 (1-10)"

# 스타일 설정
header_font = Font(bold=True, size=11)
header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
header_font_white = Font(bold=True, size=11, color="FFFFFF")
thin_border = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)
wrap_alignment = Alignment(wrap_text=True, vertical='top')
hanwha_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

# 헤더
headers = ["번호", "날짜", "Project Code", "프로젝트명", "대지위치", "건설사/시공사", "한화건설 메모"]
col_widths = [6, 10, 14, 45, 50, 50, 30]

for col, (header, width) in enumerate(zip(headers, col_widths), 1):
    cell = ws.cell(row=1, column=col, value=header)
    cell.font = header_font_white
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal='center', vertical='center')
    cell.border = thin_border
    ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = width

# 데이터 입력
for row_idx, proj in enumerate(projects, 2):
    for col_idx, value in enumerate(proj, 1):
        cell = ws.cell(row=row_idx, column=col_idx, value=value)
        cell.border = thin_border
        cell.alignment = wrap_alignment
        # 한화건설 메모가 있으면 해당 행 강조
        if proj[6]:  # 한화건설 메모 컬럼
            cell.fill = hanwha_fill

# 저장
output_path = "/Users/mighty/codes/guest-seokin/건설사_조사_1-10.xlsx"
wb.save(output_path)
print(f"엑셀 파일 생성 완료: {output_path}")
