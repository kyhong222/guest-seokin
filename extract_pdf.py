#!/usr/bin/env python3
"""PDF에서 프로젝트 리스트를 추출하여 CSV로 저장"""
import fitz
import csv
import re

def extract_projects(pdf_path):
    doc = fitz.open(pdf_path)
    projects = []

    for page in doc:
        text = page.get_text()
        lines = [l.strip() for l in text.split('\n') if l.strip()]

        i = 0
        while i < len(lines):
            # 번호를 찾음 (1~315)
            if lines[i].isdigit():
                num = int(lines[i])
                if 1 <= num <= 315:
                    # 다음 줄들에서 연도, 월, 프로젝트코드, 프로젝트명, 대지위치 추출
                    # 패턴: 번호 -> 연도. -> 월 -> 프로젝트코드 -> 프로젝트명 -> 대지위치
                    j = i + 1
                    year_month = ""
                    proj_code = ""
                    proj_name = ""
                    location = ""

                    # 연도 (예: 2020.)
                    if j < len(lines) and re.match(r'20\d{2}\.', lines[j]):
                        year = lines[j]
                        j += 1
                        # 월
                        if j < len(lines) and lines[j].isdigit():
                            month = lines[j]
                            year_month = f"{year}{month}"
                            j += 1

                    # 프로젝트 코드 (HA로 시작하거나 숫자로 시작)
                    if j < len(lines) and (lines[j].startswith('HA') or re.match(r'\d+-\d+', lines[j])):
                        proj_code = lines[j]
                        j += 1

                    # 프로젝트명
                    if j < len(lines):
                        proj_name = lines[j]
                        j += 1

                    # 대지위치
                    if j < len(lines):
                        location = lines[j]
                        j += 1

                    if proj_name and location:
                        projects.append({
                            'num': num,
                            'date': year_month,
                            'code': proj_code,
                            'name': proj_name,
                            'location': location
                        })

                    i = j
                    continue
            i += 1

    return projects

if __name__ == '__main__':
    pdf_path = '/Users/mighty/codes/guest-seokin/.claude-uploads/1776928451151-260423.pdf'
    projects = extract_projects(pdf_path)

    # CSV로 저장
    csv_path = '/Users/mighty/codes/guest-seokin/projects_raw.csv'
    with open(csv_path, 'w', newline='', encoding='utf-8-sig') as f:
        writer = csv.DictWriter(f, fieldnames=['num', 'date', 'code', 'name', 'location'])
        writer.writeheader()
        writer.writerows(projects)

    print(f"Total projects extracted: {len(projects)}")
    for p in projects[:5]:
        print(p)
    print("...")
    for p in projects[-3:]:
        print(p)
