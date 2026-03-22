import re
import shutil
import urllib.request
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime
from io import BytesIO
from xml.sax.saxutils import escape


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


def date_to_datetime(year: int, month: int, day: int) -> datetime:
    """날짜를 datetime 객체로 변환."""
    return datetime(year, month, day)


def _date_to_serial(year: int, month: int, day: int) -> int:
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
        for td in row3_tds[:4]:
            parts = re.findall(r"[\u4e00-\u9fff]", td)
            if len(parts) == 2:
                saju_cols.append(f"{parts[0]}\n{parts[1]}")
            else:
                saju_cols.append("")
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


# ---------------------------------------------------------------------------
# XML 직접 조작 방식의 fill_excel
# openpyxl load/save가 보더, 셀 타입 등을 변경하는 문제를 회피
# ---------------------------------------------------------------------------

_SS_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def _parse_shared_strings(xml_bytes: bytes) -> tuple[ET.Element, list[str]]:
    """sharedStrings.xml 파싱 → (root element, 문자열 리스트)."""
    ET.register_namespace("", _SS_NS)
    root = ET.fromstring(xml_bytes)
    strings = []
    for si in root.findall(f"{{{_SS_NS}}}si"):
        t = si.find(f"{{{_SS_NS}}}t")
        strings.append(t.text if t is not None else "")
    return root, strings


def _add_shared_string(root: ET.Element, strings: list[str], text: str) -> int:
    """공유 문자열 추가, 이미 있으면 기존 인덱스 반환."""
    if text in strings:
        return strings.index(text)
    idx = len(strings)
    strings.append(text)
    si = ET.SubElement(root, f"{{{_SS_NS}}}si")
    t = ET.SubElement(si, f"{{{_SS_NS}}}t")
    if text and (text[0] == " " or text[-1] == " " or "\n" in text):
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    # count, uniqueCount 업데이트
    root.set("count", str(int(root.get("count", "0")) + 1))
    root.set("uniqueCount", str(len(strings)))
    return idx


def _set_cell_in_xml(sheet_xml: str, coord: str, value, shared_strings=None, ss_root=None, ss_list=None) -> str:
    """sheet1.xml 문자열에서 특정 셀의 값을 교체.

    value가 str이면 shared string으로, int/float이면 숫자로 설정.
    """
    # 셀 찾기: <c r="A2" ...>...</c> 또는 <c r="A2" ... />
    cell_pattern = re.compile(
        rf'(<c\s+r="{re.escape(coord)}"[^>]*?)(/>|>(.*?)</c>)',
        re.DOTALL,
    )
    match = cell_pattern.search(sheet_xml)
    if not match:
        return sheet_xml

    tag_open = match.group(1)  # <c r="A2" s="48" t="s"
    # 기존 속성에서 t="..." 제거
    tag_clean = re.sub(r'\s+t="[^"]*"', "", tag_open)

    if isinstance(value, str):
        # shared string 방식
        idx = _add_shared_string(ss_root, ss_list, value)
        new_cell = f'{tag_clean} t="s"><v>{idx}</v></c>'
    elif isinstance(value, (int, float)):
        new_cell = f'{tag_clean}><v>{value}</v></c>'
    else:
        return sheet_xml

    sheet_xml = sheet_xml[: match.start()] + new_cell + sheet_xml[match.end() :]
    return sheet_xml


def fill_excel(template_path: str, output_path: str, data: dict):
    """template.xlsx 템플릿에 데이터를 채워넣기 (XML 직접 조작)."""
    # zip 읽기
    with zipfile.ZipFile(template_path, "r") as zin:
        file_data = {}
        for name in zin.namelist():
            file_data[name] = zin.read(name)

    # shared strings 파싱
    ss_root, ss_list = _parse_shared_strings(file_data["xl/sharedStrings.xml"])

    # sheet1.xml을 문자열로
    sheet_xml = file_data["xl/worksheets/sheet1.xml"].decode("utf-8")

    # 셀 값 매핑 구성
    cell_map = {}

    # === 왼쪽 (p1) ===
    cell_map["A2"] = data["name1"] + "님" if data["name1"] else ""
    cell_map["O2"] = data["name2"] + "님" if data["name2"] else ""

    cell_map["B3"] = _date_to_serial(data["p1_solar_year"], data["p1_solar_month"], data["p1_solar_day"])
    cell_map["I3"] = data["p1_si"]
    cell_map["B4"] = _date_to_serial(data["p1_lunar_year"], data["p1_lunar_month"], data["p1_lunar_day"])

    # 사주
    cell_map["A6"] = data["p1_saju_si"]
    cell_map["C6"] = data["p1_saju_il"]
    cell_map["E6"] = data["p1_saju_wol"]
    cell_map["G6"] = data["p1_saju_nyeon"]

    # 오행
    for j, col in enumerate(["A", "C", "E", "G"]):
        if j < len(data["p1_oh_top"]):
            cell_map[f"{col}9"] = data["p1_oh_top"][j]
        if j < len(data["p1_oh_bot"]):
            cell_map[f"{col}11"] = data["p1_oh_bot"][j]

    # 육신
    for j, col in enumerate(["A", "C", "E", "G"]):
        if j < len(data["p1_yuk_top"]):
            cell_map[f"{col}13"] = data["p1_yuk_top"][j]
        if j < len(data["p1_yuk_bot"]):
            cell_map[f"{col}15"] = data["p1_yuk_bot"][j]

    # 대운
    for j, col in enumerate(["A", "B", "C", "D", "E", "F", "G", "H"]):
        if j < len(data["p1_daeun_nums"]):
            cell_map[f"{col}17"] = data["p1_daeun_nums"][j]
        if j < len(data["p1_daeun_ganji"]):
            cell_map[f"{col}18"] = data["p1_daeun_ganji"][j]

    # === 오른쪽 (p2) ===
    cell_map["P3"] = _date_to_serial(data["p2_solar_year"], data["p2_solar_month"], data["p2_solar_day"])
    cell_map["W3"] = data["p2_si"]
    cell_map["P4"] = _date_to_serial(data["p2_lunar_year"], data["p2_lunar_month"], data["p2_lunar_day"])

    cell_map["O6"] = data["p2_saju_si"]
    cell_map["Q6"] = data["p2_saju_il"]
    cell_map["S6"] = data["p2_saju_wol"]
    cell_map["U6"] = data["p2_saju_nyeon"]

    for j, col in enumerate(["O", "Q", "S", "U"]):
        if j < len(data["p2_oh_top"]):
            cell_map[f"{col}9"] = data["p2_oh_top"][j]
        if j < len(data["p2_oh_bot"]):
            cell_map[f"{col}11"] = data["p2_oh_bot"][j]

    for j, col in enumerate(["O", "Q", "S", "U"]):
        if j < len(data["p2_yuk_top"]):
            cell_map[f"{col}13"] = data["p2_yuk_top"][j]
        if j < len(data["p2_yuk_bot"]):
            cell_map[f"{col}15"] = data["p2_yuk_bot"][j]

    for j, col in enumerate(["O", "P", "Q", "R", "S", "T", "U", "V"]):
        if j < len(data["p2_daeun_nums"]):
            cell_map[f"{col}17"] = data["p2_daeun_nums"][j]
        if j < len(data["p2_daeun_ganji"]):
            cell_map[f"{col}18"] = data["p2_daeun_ganji"][j]

    # 셀 값 적용
    for coord, value in cell_map.items():
        sheet_xml = _set_cell_in_xml(
            sheet_xml, coord, value,
            ss_root=ss_root, ss_list=ss_list,
        )

    # shared strings XML 직렬화
    ss_bytes = ET.tostring(ss_root, encoding="UTF-8", xml_declaration=True)

    # 새 zip 쓰기
    with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name in file_data:
            if name == "xl/worksheets/sheet1.xml":
                zout.writestr(name, sheet_xml.encode("utf-8"))
            elif name == "xl/sharedStrings.xml":
                zout.writestr(name, ss_bytes)
            else:
                zout.writestr(name, file_data[name])

    print(f"저장 완료: {output_path}")
