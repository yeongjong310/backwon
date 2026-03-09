import re
import urllib.request
from copy import copy
from datetime import datetime, timedelta
from importlib import resources

import openpyxl


def fetch_html(url: str) -> str:
    """URL에서 HTML을 가져와 CP949로 디코딩."""
    req = urllib.request.Request(
        url,
        headers={
            "User-Agent": (
                "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/120.0.0.0 Safari/537.36"
            ),
            "Accept": "text/html,application/xhtml+xml,*/*",
            "Accept-Language": "ko-KR,ko;q=0.9",
            "Accept-Encoding": "identity",
            "Connection": "keep-alive",
        },
    )
    with urllib.request.urlopen(req, timeout=15) as resp:
        raw = resp.read()

    for enc in ("euc-kr", "cp949", "utf-8"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


def date_to_excel_serial(year: int, month: int, day: int) -> int:
    """날짜를 Excel 시리얼 번호로 변환."""
    base = datetime(1899, 12, 30)
    target = datetime(year, month, day)
    return (target - base).days


def parse_saju_data(html: str) -> dict:
    """HTML에서 두 사람의 사주 정보를 파싱."""
    data = {}

    # 이름 추출 (외부 테이블의 strong 태그, 한글 이름만)
    names = re.findall(r"<strong>([가-힣]+)</strong>", html)
    data["name1"] = names[0] if len(names) > 0 else ""
    data["name2"] = names[1] if len(names) > 1 else ""

    # 사주정보 테이블 2개 추출 (<!-- 1부분 -->, <!-- 2부분 -->)
    saju_tables = re.findall(
        r'<table width="328"[^>]*bgcolor="999999"[^>]*>(.*?)</table>',
        html,
        re.DOTALL,
    )

    for i, table_html in enumerate(saju_tables):
        prefix = f"p{i + 1}_"
        rows = re.findall(r"<tr[^>]*>(.*?)</tr>", table_html, re.DOTALL)

        # 행 0: 양력 날짜, 시, 명
        row0_tds = re.findall(r"<td[^>]*>(.*?)</td>", rows[0], re.DOTALL)
        solar_date_str = row0_tds[1].strip()  # "2005년 01월 15일"
        m = re.search(r"(\d+)년\s*(\d+)월\s*(\d+)일", solar_date_str)
        if m:
            data[prefix + "solar_year"] = int(m.group(1))
            data[prefix + "solar_month"] = int(m.group(2))
            data[prefix + "solar_day"] = int(m.group(3))

        si_text = row0_tds[2].strip()  # "未時生"
        data[prefix + "si"] = si_text.replace("生", "")  # "未時"

        myeong = row0_tds[3].strip()  # "坤命" or "乾命"
        data[prefix + "myeong"] = myeong

        # 행 1: 음력 날짜
        row1_tds = re.findall(r"<td[^>]*>(.*?)</td>", rows[1], re.DOTALL)
        lunar_date_str = row1_tds[1].strip()
        m = re.search(r"(\d+)년\s*(\d+)월\s*(\d+)일", lunar_date_str)
        if m:
            data[prefix + "lunar_year"] = int(m.group(1))
            data[prefix + "lunar_month"] = int(m.group(2))
            data[prefix + "lunar_day"] = int(m.group(3))

        # 행 3: 사주 천간/지지 (辛<br>未 형태)
        row3_tds = re.findall(r"<td[^>]*>(.*?)</td>", rows[3], re.DOTALL)
        saju_cols = []
        for td in row3_tds:
            parts = re.findall(r"[\u4e00-\u9fff]", td)
            if len(parts) == 2:
                saju_cols.append(f"{parts[0]}\n{parts[1]}")
        # 순서: 時, 日, 月, 年
        data[prefix + "saju_si"] = saju_cols[0] if len(saju_cols) > 0 else ""
        data[prefix + "saju_il"] = saju_cols[1] if len(saju_cols) > 1 else ""
        data[prefix + "saju_wol"] = saju_cols[2] if len(saju_cols) > 2 else ""
        data[prefix + "saju_nyeon"] = saju_cols[3] if len(saju_cols) > 3 else ""

        # 행 4: 오행 상단 - 처음 4개 (마지막은 "五行")
        row4_tds = [td.strip() for td in re.findall(r"<td[^>]*>(.*?)</td>", rows[4], re.DOTALL)]
        data[prefix + "oh_top"] = row4_tds[:4]

        # 행 5: 오행 하단 - 처음 4개
        row5_tds = [td.strip() for td in re.findall(r"<td[^>]*>(.*?)</td>", rows[5], re.DOTALL)]
        data[prefix + "oh_bot"] = row5_tds[:4]

        # 행 6: 육신 상단 - 처음 4개 (마지막은 "六神")
        row6_tds = [td.strip() for td in re.findall(r"<td[^>]*>(.*?)</td>", rows[6], re.DOTALL)]
        data[prefix + "yuk_top"] = row6_tds[:4]

        # 행 7: 육신 하단 - 처음 4개
        row7_tds = [td.strip() for td in re.findall(r"<td[^>]*>(.*?)</td>", rows[7], re.DOTALL)]
        data[prefix + "yuk_bot"] = row7_tds[:4]

        # 행 8: 대운 숫자 - 처음 8개 (마지막은 "大運")
        row8_tds = [td.strip() for td in re.findall(r"<td[^>]*>(.*?)</td>", rows[8], re.DOTALL)]
        data[prefix + "daeun_nums"] = [int(x) for x in row8_tds[:8]]

        # 행 9: 대운 간지 - 8개
        row9_tds = [td.strip() for td in re.findall(r"<td[^>]*>(.*?)</td>", rows[9], re.DOTALL)]
        data[prefix + "daeun_ganji"] = row9_tds[:8]

    return data


def fill_excel(template_path: str, output_path: str, data: dict):
    """template.xlsx 템플릿에 데이터를 채워넣기."""
    wb = openpyxl.load_workbook(template_path)
    ws = wb["Sheet1"]

    # === 왼쪽 (p1 - 김여자) ===
    # A2: 이름
    ws["A2"] = data["name1"]
    # O2: 이름
    ws["O2"] = data["name2"]

    # B3: 양력 날짜 (Excel 시리얼)
    ws["B3"] = date_to_excel_serial(
        data["p1_solar_year"], data["p1_solar_month"], data["p1_solar_day"]
    )
    # I3: 시
    ws["I3"] = data["p1_si"]

    # B4: 음력 날짜 (Excel 시리얼)
    ws["B4"] = date_to_excel_serial(
        data["p1_lunar_year"], data["p1_lunar_month"], data["p1_lunar_day"]
    )

    # 사주 (행 6): A6, C6, E6, G6
    ws["A6"] = data["p1_saju_si"]
    ws["C6"] = data["p1_saju_il"]
    ws["E6"] = data["p1_saju_wol"]
    ws["G6"] = data["p1_saju_nyeon"]

    # 오행 상단 (행 9): A9, C9, E9, G9
    oh_top = data["p1_oh_top"]
    for j, col in enumerate(["A", "C", "E", "G"]):
        if j < len(oh_top):
            ws[f"{col}9"] = oh_top[j]

    # 오행 하단 (행 11): A11, C11, E11, G11
    oh_bot = data["p1_oh_bot"]
    for j, col in enumerate(["A", "C", "E", "G"]):
        if j < len(oh_bot):
            ws[f"{col}11"] = oh_bot[j]

    # 육신 상단 (행 13): A13, C13, E13, G13
    yuk_top = data["p1_yuk_top"]
    for j, col in enumerate(["A", "C", "E", "G"]):
        if j < len(yuk_top):
            ws[f"{col}13"] = yuk_top[j]

    # 육신 하단 (행 15): A15, C15, E15, G15
    yuk_bot = data["p1_yuk_bot"]
    for j, col in enumerate(["A", "C", "E", "G"]):
        if j < len(yuk_bot):
            ws[f"{col}15"] = yuk_bot[j]

    # 대운 숫자 (행 17): A~H
    daeun_nums = data["p1_daeun_nums"]
    for j, col in enumerate(["A", "B", "C", "D", "E", "F", "G", "H"]):
        if j < len(daeun_nums):
            ws[f"{col}17"] = daeun_nums[j]

    # 대운 간지 (행 18): A~H
    daeun_ganji = data["p1_daeun_ganji"]
    for j, col in enumerate(["A", "B", "C", "D", "E", "F", "G", "H"]):
        if j < len(daeun_ganji):
            ws[f"{col}18"] = daeun_ganji[j]

    # === 오른쪽 (p2 - 김남자) ===
    # P3: 양력 날짜
    ws["P3"] = date_to_excel_serial(
        data["p2_solar_year"], data["p2_solar_month"], data["p2_solar_day"]
    )
    # W3: 시
    ws["W3"] = data["p2_si"]

    # P4: 음력 날짜
    ws["P4"] = date_to_excel_serial(
        data["p2_lunar_year"], data["p2_lunar_month"], data["p2_lunar_day"]
    )

    # 사주 (행 6): O6, Q6, S6, U6
    ws["O6"] = data["p2_saju_si"]
    ws["Q6"] = data["p2_saju_il"]
    ws["S6"] = data["p2_saju_wol"]
    ws["U6"] = data["p2_saju_nyeon"]

    # 오행 상단 (행 9): O9, Q9, S9, U9
    oh_top2 = data["p2_oh_top"]
    for j, col in enumerate(["O", "Q", "S", "U"]):
        if j < len(oh_top2):
            ws[f"{col}9"] = oh_top2[j]

    # 오행 하단 (행 11): O11, Q11, S11, U11
    oh_bot2 = data["p2_oh_bot"]
    for j, col in enumerate(["O", "Q", "S", "U"]):
        if j < len(oh_bot2):
            ws[f"{col}11"] = oh_bot2[j]

    # 육신 상단 (행 13): O13, Q13, S13, U13
    yuk_top2 = data["p2_yuk_top"]
    for j, col in enumerate(["O", "Q", "S", "U"]):
        if j < len(yuk_top2):
            ws[f"{col}13"] = yuk_top2[j]

    # 육신 하단 (행 15): O15, Q15, S15, U15
    yuk_bot2 = data["p2_yuk_bot"]
    for j, col in enumerate(["O", "Q", "S", "U"]):
        if j < len(yuk_bot2):
            ws[f"{col}15"] = yuk_bot2[j]

    # 대운 숫자 (행 17): O~V
    daeun_nums2 = data["p2_daeun_nums"]
    for j, col in enumerate(["O", "P", "Q", "R", "S", "T", "U", "V"]):
        if j < len(daeun_nums2):
            ws[f"{col}17"] = daeun_nums2[j]

    # 대운 간지 (행 18): O~V
    daeun_ganji2 = data["p2_daeun_ganji"]
    for j, col in enumerate(["O", "P", "Q", "R", "S", "T", "U", "V"]):
        if j < len(daeun_ganji2):
            ws[f"{col}18"] = daeun_ganji2[j]

    wb.save(output_path)
    print(f"저장 완료: {output_path}")
