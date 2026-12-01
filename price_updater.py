"""
중고 부품 단가 자동 수집기 (v2)
- worldmemory.co.kr 매입 단가표를 가져와 '단가표' 시트를 갱신합니다.
- 제품명 기준으로 제조사/계열을 규칙으로 추정해 E열에 씁니다 (추정값은 '(추정)' 표시).
- 실행: python price_updater.py 부품시세_견적표.xlsx
- 결과: 원본 파일명_갱신_YYYYMMDD.xlsx 와 단가_백업_YYYY-MM-DD.csv
"""
import re
import sys
import datetime as dt
from pathlib import Path

import requests
from bs4 import BeautifulSoup
from openpyxl import load_workbook


def app_dir():
    """exe로 실행하면 exe가 있는 폴더, 파이썬으로 실행하면 스크립트가 있는 폴더."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).parent
    return Path(__file__).resolve().parent


def run_with_pause(func):
    """오류가 나도 창이 바로 닫히지 않도록 메시지를 보여주고 Enter를 기다립니다."""
    try:
        func()
    except SystemExit as e:
        if e.code not in (None, 0):
            print(f"\n종료 코드: {e.code}")
    except Exception:
        import traceback
        traceback.print_exc()
    finally:
        input("\n[Enter]를 누르면 창이 닫힙니다...")

BASE = "https://www.worldmemory.co.kr/m/price/mobileComputer.do?ctgry_no1={}"
CATEGORIES = {  # 카테고리명 : 사이트 ctgry_no1
    "CPU": 8,
    "VGA": 14,
    "RAM": 1,
    "메인보드": 12,
    "HDD": 4277,
    "SSD": 4273,
}
HEADERS = {"User-Agent": "Mozilla/5.0 (compatible; price-check/1.0)"}
PRICE_RE = re.compile(r"[\d,]+")


def guess_maker(cat, name):
    """제품명 규칙으로 제조사/계열을 추정. 확실하지 않으면 빈 문자열."""
    n = name.upper()
    if cat == "CPU":
        if "울트라" in name or "INTEL" in n or "인텔" in name or "CORE" in n:
            return "Intel (추정)"
        if "RYZEN" in n or "라이젠" in name or "AMD" in n:
            return "AMD (추정)"
    elif cat == "VGA":
        if re.search(r"\b(RTX|GTX)\b", n) or re.search(r"RTX\s*\d|GTX\s*\d", n):
            return "NVIDIA 칩셋 (추정)"
        if "RX" in n or "라데온" in name:
            return "AMD 칩셋 (추정)"
        if "ARC" in n or "아크" in name:
            return "Intel 칩셋 (추정)"
    elif cat == "메인보드":
        m = re.search(r"\b([ZBHQXA])\d{3}\b", n)
        if m:
            code = m.group(1)
            if code in ("Z", "B", "H", "Q"):
                return "Intel 칩셋 (추정)"
            if code in ("X", "A"):
                return "AMD 칩셋 (추정)"
    else:  # RAM, SSD, HDD
        if "삼성" in name or "SAMSUNG" in n:
            return "삼성전자"
        if "WD" in n or "웨스턴" in name:
            return "Western Digital"
        if "시게이트" in name or "SEAGATE" in n:
            return "Seagate"
        if "마이크론" in name or "CRUCIAL" in n:
            return "Micron"
    return ""


def fetch_category(cat, ctgry_no):
    resp = requests.get(BASE.format(ctgry_no), headers=HEADERS, timeout=20)
    resp.raise_for_status()
    soup = BeautifulSoup(resp.text, "html.parser")
    rows = []
    for tr in soup.find_all("tr"):
        cells = [c.get_text(" ", strip=True) for c in tr.find_all(["td", "th"])]
        if len(cells) < 2:
            continue
        name, price_txt = cells[0], cells[1]
        m = PRICE_RE.search(price_txt)
        if not m or not name or name in ("제품명", "구분"):
            continue
        price = int(m.group().replace(",", ""))
        if price <= 0:  # '0원' = 별도 문의 항목
            continue
        rows.append((cat, name, guess_maker(cat, name), price))
    return rows


def main():
    if len(sys.argv) >= 2:
        src = Path(sys.argv[1])
    else:
        src = app_dir() / "부품시세_견적표.xlsx"
    if not src.exists():
        sys.exit(f"엑셀 파일을 찾을 수 없습니다: {src}\n(프로그램과 같은 폴더에 부품시세_견적표.xlsx를 두세요)")
    print(f"사용 파일: {src}")
    today = dt.date.today().strftime("%Y-%m-%d")

    all_rows = []
    for cat, no in CATEGORIES.items():
        try:
            got = fetch_category(cat, no)
            print(f"[{cat}] {len(got)}개 항목")
            all_rows.extend(got)
        except Exception as e:  # 한 카테고리 실패가 전체를 막지 않도록
            print(f"[{cat}] 실패: {e}")

    if not all_rows:
        print("수집된 항목이 없습니다. 사이트 구조가 바뀌었거나 접속이 막혔을 수 있습니다.")
        sys.exit(2)

    csv_path = src.parent / f"단가_백업_{today}.csv"
    with csv_path.open("w", encoding="utf-8-sig") as f:
        f.write("카테고리,제품명,제조사/계열,매입단가(원)\n")
        for cat, name, maker, price in all_rows:
            f.write(f'{cat},"{name}","{maker}",{price}\n')

    wb = load_workbook(src)
    ws = wb["단가표"]
    ws["E1"] = "제조사/계열 (추정 포함)"
    ws["E1"].font = ws["D1"].font.copy()
    ws["E1"].fill = ws["D1"].fill.copy()
    ws["E1"].alignment = ws["D1"].alignment.copy()
    ws.column_dimensions["E"].width = 24
    for row in ws.iter_rows(min_row=2, max_row=300, max_col=5):
        for c in row:
            c.value = None
    for i, (cat, name, maker, price) in enumerate(all_rows, start=2):
        ws[f"A{i}"] = cat
        ws[f"B{i}"] = name
        ws[f"C{i}"] = price
        ws[f"C{i}"].number_format = '#,##0;(#,##0);"-"'
        ws[f"D{i}"] = f"worldmemory.co.kr 매입 단가표 / {today}"
        ws[f"E{i}"] = maker
    out = src.with_name(f"{src.stem}_갱신_{today.replace('-', '')}.xlsx")
    wb.save(out)
    print(f"완료: {out} (총 {len(all_rows)}개), 백업: {csv_path}")
    print("엑셀을 열면 수식이 다시 계산됩니다.")


if __name__ == "__main__":
    run_with_pause(main)
