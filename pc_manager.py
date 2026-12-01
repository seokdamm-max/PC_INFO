"""
컴퓨터 사양 관리기 (맥주소 기준)
- 컴퓨터는 맥주소(MAC)로 구분하며 중복 등록은 막습니다.
- 부품은 '단가표' 시트의 제품명과 맞춰 등록하고, 수량 x 단가로 합계를 냅니다.
- 실행: python pc_manager.py 부품시세_견적표.xlsx
- 데이터는 같은 엑셀 파일의 '컴퓨터', '부품' 시트에 저장됩니다. 저장 전 .bak 백업을 만듭니다.
- 실행 전에 엑셀 파일을 닫아 두세요 (열린 상태에서는 저장이 안 됩니다).
"""
import re
import sys
import json
import uuid
import shutil
import socket
import platform
import subprocess
import datetime as dt
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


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

FONT = "Arial"
MAC_RE = re.compile(r"^[0-9A-F]{12}$")
CATS = ["CPU", "VGA", "RAM", "메인보드", "HDD", "SSD", "기타"]
PRICE_MAX_ROW = 300
DATA_MAX_ROW = 5000

thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
F_HEAD = Font(name=FONT, size=10, bold=True, color="FFFFFF")
FILL_HEAD = PatternFill("solid", fgColor="1F4E78")
F_BODY = Font(name=FONT, size=10)
MONEY = '#,##0;(#,##0);"-"'


# ---------- 공통 ----------
def norm_mac(text):
    t = re.sub(r"[^0-9A-Fa-f]", "", text or "").upper()
    if not MAC_RE.match(t):
        return None
    return ":".join(t[i:i + 2] for i in range(0, 12, 2))


def ask(prompt, default=None):
    s = input(prompt).strip()
    return s if s else (default or "")


def ask_int(prompt, default=1):
    while True:
        s = ask(prompt, str(default))
        if s.isdigit() and int(s) > 0:
            return int(s)
        print("  1 이상의 숫자를 입력하세요.")


def style_header(ws, headers, widths):
    ws.append(headers)
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=1, column=i)
        c.font = F_HEAD
        c.fill = FILL_HEAD
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
        ws.column_dimensions[c.column_letter].width = widths[i - 1]
    ws.freeze_panes = "A2"


def ensure_sheets(wb):
    if "단가표" not in wb.sheetnames:
        sys.exit("'단가표' 시트가 없습니다. 부품시세_견적표 파일을 지정하세요.")
    if "컴퓨터" not in wb.sheetnames:
        style_header(wb.create_sheet("컴퓨터"),
                     ["맥주소(MAC)", "컴퓨터명", "메모", "등록일", "부품합계(원)"],
                     [20, 22, 28, 12, 16])
    if "부품" not in wb.sheetnames:
        style_header(wb.create_sheet("부품"),
                     ["맥주소(MAC)", "카테고리", "제품명", "수량", "단가(원)", "금액(원)", "확인"],
                     [20, 12, 40, 8, 14, 14, 12])


# ---------- 데이터 로드 / 가격 ----------
def load_prices(wb):
    prices, names = {}, []
    for r in wb["단가표"].iter_rows(min_row=2, max_row=PRICE_MAX_ROW, values_only=True):
        cat, name, price = r[0], r[1], r[2]
        if not name or not isinstance(price, (int, float)):
            continue
        if name not in prices:
            prices[name] = int(price)
            names.append((cat or "", name, int(price)))
    return prices, names


def load_data(wb):
    comps = {}
    for r in wb["컴퓨터"].iter_rows(min_row=2, max_row=DATA_MAX_ROW, values_only=True):
        mac = norm_mac(str(r[0])) if r[0] else None
        if not mac:
            continue
        comps[mac] = {"name": r[1] or "", "memo": r[2] or "", "date": str(r[3] or "")}
    parts = []
    for r in wb["부품"].iter_rows(min_row=2, max_row=DATA_MAX_ROW, values_only=True):
        mac = norm_mac(str(r[0])) if r[0] else None
        if not mac or not r[2]:
            continue
        parts.append({"mac": mac, "cat": r[1] or "", "name": r[2], "qty": int(r[3] or 1)})
    return comps, parts


def part_total(p, prices):
    return p["qty"] * prices.get(p["name"], 0)


def comp_total(mac, parts, prices):
    return sum(part_total(p, prices) for p in parts if p["mac"] == mac)


# ---------- 저장 ----------
def save(path, wb, comps, parts):
    ws_c = wb["컴퓨터"]
    ws_p = wb["부품"]
    ws_c.delete_rows(2, ws_c.max_row)
    ws_p.delete_rows(2, ws_p.max_row)
    for i, mac in enumerate(sorted(comps), start=2):
        c = comps[mac]
        ws_c[f"A{i}"] = mac
        ws_c[f"B{i}"] = c["name"]
        ws_c[f"C{i}"] = c["memo"]
        ws_c[f"D{i}"] = c["date"]
        ws_c[f"E{i}"] = f"=SUMIFS(부품!$F$2:$F${DATA_MAX_ROW},부품!$A$2:$A${DATA_MAX_ROW},A{i})"
        ws_c[f"E{i}"].number_format = MONEY
        for col in "ABCDE":
            ws_c[f"{col}{i}"].font = F_BODY
            ws_c[f"{col}{i}"].border = BORDER
    for i, p in enumerate(parts, start=2):
        ws_p[f"A{i}"] = p["mac"]
        ws_p[f"B{i}"] = p["cat"]
        ws_p[f"C{i}"] = p["name"]
        ws_p[f"D{i}"] = p["qty"]
        ws_p[f"E{i}"] = f"=IFERROR(INDEX(단가표!$C$2:$C${PRICE_MAX_ROW},MATCH(C{i},단가표!$B$2:$B${PRICE_MAX_ROW},0)),0)"
        ws_p[f"F{i}"] = f"=D{i}*E{i}"
        ws_p[f"G{i}"] = f'=IF(E{i}=0,"단가없음","")'
        for col in "ABCDEFG":
            ws_p[f"{col}{i}"].font = F_BODY
            ws_p[f"{col}{i}"].border = BORDER
        ws_p[f"E{i}"].number_format = MONEY
        ws_p[f"F{i}"].number_format = MONEY
    tmp = path.with_suffix(".tmp.xlsx")
    wb.save(tmp)
    tmp.replace(path)


def safe_save(path, wb, comps, parts):
    bak = path.with_suffix(".bak.xlsx")
    if path.exists():
        shutil.copy(path, bak)
    while True:
        try:
            save(path, wb, comps, parts)
            print(f"  저장 완료 ({path.name}, 백업: {bak.name})")
            return
        except PermissionError:
            input("  엑셀 파일이 열려 있어 저장하지 못했습니다. 닫은 뒤 Enter를 누르세요...")


# ---------- 부품 선택 ----------
def choose_product(names, cat):
    pool = [n for n in names if n[0] == cat or cat == "기타"] or names
    while True:
        kw = ask("  제품명 검색어 (빈칸=목록, 제품명 직접 입력 가능): ")
        cands = [n for n in pool if kw.lower() in n[1].lower()] if kw else pool
        if not cands:
            if kw:
                print("  검색 결과가 없습니다. 그대로 쓰려면 제품명을 정확히 입력하세요.")
                return kw, False
            continue
        for i, (c, n, p) in enumerate(cands[:30], start=1):
            print(f"  {i:>2}. {n}  ({p:,}원)")
        if len(cands) > 30:
            print(f"  ... 외 {len(cands) - 30}개 (검색어를 좁혀 보세요)")
        s = ask("  번호 선택 (다시 검색은 n, 직접 입력은 이름 입력): ")
        if s.isdigit() and 1 <= int(s) <= min(30, len(cands)):
            return cands[int(s) - 1][1], True
        if s.lower() == "n":
            continue
        if s:
            return s, any(s == n[1] for n in names)


def add_part(mac, parts, names, prices):
    print("  카테고리:")
    for i, c in enumerate(CATS, start=1):
        print(f"   {i}. {c}")
    ci = ask("  번호 선택: ")
    cat = CATS[int(ci) - 1] if ci.isdigit() and 1 <= int(ci) <= len(CATS) else "기타"
    name, known = choose_product(names, cat)
    if not known:
        print("  주의: 단가표에 없는 제품입니다. 단가는 0원으로 계산됩니다.")
    qty = ask_int("  수량 (기본 1): ", 1)
    parts.append({"mac": mac, "cat": cat, "name": name, "qty": qty})
    print("  부품 추가됨.")


def show_parts(mac, parts, prices):
    rows = [p for p in parts if p["mac"] == mac]
    if not rows:
        print("  (등록된 부품 없음)")
    for i, p in enumerate(rows, start=1):
        print(f"  {i:>2}. [{p['cat']}] {p['name']} x{p['qty']}  "
              f"= {part_total(p, prices):,}원"
              + ("  (단가없음)" if prices.get(p["name"], 0) == 0 else ""))
    return rows


def manage_parts(mac, parts, names, prices):
    while True:
        print(f"\n  -- 부품 목록 ({mac}) --")
        rows = show_parts(mac, parts, prices)
        print(f"  합계: {sum(part_total(p, prices) for p in rows):,}원")
        s = ask("  a=추가, 번호=수정/삭제, b=돌아가기: ", "b").lower()
        if s == "b":
            return
        if s == "a":
            add_part(mac, parts, names, prices)
            continue
        if s.isdigit() and 1 <= int(s) <= len(rows):
            p = rows[int(s) - 1]
            act = ask("  1=수량 변경, 2=제품 변경, 3=삭제, 그 외=취소: ", "")
            if act == "1":
                p["qty"] = ask_int(f"  새 수량 (현재 {p['qty']}): ", p["qty"])
            elif act == "2":
                p["name"], _ = choose_product(names, p["cat"])
            elif act == "3":
                if ask("  정말 삭제할까요? (y/n): ", "n").lower() == "y":
                    parts.remove(p)
                    print("  삭제됨.")
        else:
            print("  잘못된 입력입니다.")


# ---------- 자동 감지 (Windows) ----------
CREATE_NO_WINDOW = 0x08000000


def ps_json(cmd):
    """PowerShell 명령 결과를 JSON 목록으로 받습니다. Windows가 아니면 빈 목록."""
    if platform.system() != "Windows":
        return []
    try:
        out = subprocess.run(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command",
             cmd + " | ConvertTo-Json -Compress"],
            capture_output=True, text=True, timeout=60,
            creationflags=CREATE_NO_WINDOW,
        ).stdout.strip()
        if not out:
            return []
        data = json.loads(out)
        return data if isinstance(data, list) else [data]
    except Exception:
        return []


def detect_macs():
    """물리 네트워크 카드의 맥주소 목록 [(어댑터명, 맥주소)]."""
    found = []
    for r in ps_json("Get-NetAdapter -Physical | Where-Object {$_.Status -eq 'Up'} "
                     "| Select-Object Name,MacAddress"):
        mac = norm_mac(str(r.get("MacAddress") or ""))
        if mac:
            found.append((r.get("Name") or "", mac))
    if not found:  # 감지 실패 시 파이썬 기본 값 (가상 주소일 수 있음)
        node = uuid.getnode()
        found.append(("기본 어댑터", ":".join(f"{(node >> sh) & 0xFF:02X}" for sh in range(40, -1, -8))))
    return found


def detect_specs():
    """부품별 감지 이름과 수량: {카테고리: [(이름, 수량), ...]}"""
    from collections import Counter
    specs = {"CPU": [], "VGA": [], "메인보드": [], "RAM": [], "SSD": [], "HDD": []}
    for r in ps_json("Get-CimInstance Win32_Processor | Select-Object Name"):
        specs["CPU"].append((str(r.get("Name") or "").strip(), 1))
    for r in ps_json("Get-CimInstance Win32_VideoController | Select-Object Name"):
        name = str(r.get("Name") or "").strip()
        if name and "Basic" not in name and "Microsoft" not in name:
            specs["VGA"].append((name, 1))
    for r in ps_json("Get-CimInstance Win32_BaseBoard | Select-Object Manufacturer,Product"):
        specs["메인보드"].append((f"{r.get('Manufacturer', '')} {r.get('Product', '')}".strip(), 1))
    ram = Counter()
    for r in ps_json("Get-CimInstance Win32_PhysicalMemory | Select-Object Manufacturer,Capacity,Speed"):
        gb = int(r.get("Capacity") or 0) // (1024 ** 3)
        ram[f"{gb}GB {r.get('Speed') or ''}MHz {str(r.get('Manufacturer') or '').strip()}".strip()] += 1
    specs["RAM"] = [(k, v) for k, v in ram.items()]
    for r in ps_json("Get-CimInstance Win32_DiskDrive | Select-Object Model,Size"):
        model = str(r.get("Model") or "").strip()
        gb = int(r.get("Size") or 0) // (1000 ** 3)
        cat = "SSD" if re.search(r"SSD|NVME|990|980|970|870|860|PRO|EVO|QVO", model.upper()) else "HDD"
        specs[cat].append((f"{model} {gb}GB" if gb else model, 1))
    return specs


# ---------- 감지 이름 -> 단가표 제품명 매칭 ----------
ALIAS = {"ULTRA": "울트라", "SAMSUNG": "삼성", "삼성전자": "삼성"}
STOP = {"INTEL", "CORE", "TM", "R", "NVIDIA", "GEFORCE", "AMD", "CPU", "MEMORY", "MHZ", "GB", "ASUS", "MSI", "GIGABYTE"}


def tokens(text):
    t = text.upper().replace("GB", "G")
    toks = re.findall(r"[가-힣]+|[A-Z]+\d+[A-Z]*|\d+[A-Z]*|[A-Z]{2,}", t)
    out = set()
    for x in toks:
        x = ALIAS.get(x, x)
        if x and x not in STOP:
            out.add(x)
    return out


def jaccard(a, b):
    return len(a & b) / len(a | b) if a and b else 0.0


def resolve(detected, cat, names):
    """(제품명, 방식) 반환. 방식: 자동 / 선택 / 직접 / 미매칭"""
    pool = [n for n in names if n[0] == cat] or names
    scored = sorted(((jaccard(tokens(detected), tokens(n[1])), n[1]) for n in pool), reverse=True)
    best = scored[0] if scored else (0.0, "")
    second = scored[1][0] if len(scored) > 1 else 0.0
    if best[0] >= 0.6 and best[0] - second >= 0.15:
        return best[1], "자동"
    print(f"  확인 필요 - 감지된 이름: {detected}")
    top = [x for x in scored[:5] if x[0] > 0]
    for i, (sc, n) in enumerate(top, start=1):
        print(f"   {i}. {n}  (일치도 {sc:.0%})")
    default = "1" if top else "0"
    s = ask(f"   번호 선택 (Enter={default}번 / 0=감지 이름 그대로 / 다른 제품명 직접 입력): ", default)
    if s.isdigit() and 1 <= int(s) <= len(top):
        return top[int(s) - 1][1], "선택"
    if s == "0":
        return detected, "미매칭"
    if s.isdigit():
        return detected, "미매칭"
    return s, "직접"


def export_spec(mac, parts, prices, out_dir):
    """이 PC의 감지된 사양과 금액을 별도 엑셀 파일로 저장합니다."""
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "사양"
    ws["A1"] = f"맥주소: {mac}"
    ws["A1"].font = Font(name=FONT, size=11, bold=True)
    ws["A2"] = f"작성일: {dt.date.today().isoformat()}  (단가는 매입단가표 기준, 검수 후 확정)"
    ws["A2"].font = Font(name=FONT, size=9, italic=True, color="595959")
    headers = ["카테고리", "제품명", "수량", "단가(원)", "금액(원)", "확인"]
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=4, column=i, value=h)
        c.font = F_HEAD
        c.fill = FILL_HEAD
        c.alignment = Alignment(horizontal="center")
        c.border = BORDER
    rows = [p for p in parts if p["mac"] == mac]
    for r, p in enumerate(rows, start=5):
        unit = prices.get(p["name"], 0)
        ws[f"A{r}"] = p["cat"]
        ws[f"B{r}"] = p["name"]
        ws[f"C{r}"] = p["qty"]
        ws[f"D{r}"] = unit
        ws[f"E{r}"] = f"=C{r}*D{r}"
        ws[f"F{r}"] = '=IF(D%d=0,"단가없음","")' % r
        for col in "ABCDEF":
            ws[f"{col}{r}"].font = F_BODY
            ws[f"{col}{r}"].border = BORDER
        ws[f"D{r}"].number_format = MONEY
        ws[f"E{r}"].number_format = MONEY
    last = 4 + len(rows)
    tot = last + 1
    ws[f"D{tot}"] = "합계"
    ws[f"D{tot}"].font = Font(name=FONT, size=10, bold=True)
    ws[f"E{tot}"] = f"=SUM(E5:E{last})" if rows else 0
    ws[f"E{tot}"].font = Font(name=FONT, size=10, bold=True)
    ws[f"E{tot}"].number_format = MONEY
    for col, w in zip("ABCDEF", [12, 44, 8, 14, 16, 12]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A5"
    out = Path(out_dir) / f"사양_{mac.replace(':', '')}.xlsx"
    wb.save(out)
    return out


def auto_register(comps, parts, names, prices, out_dir):
    print("  이 컴퓨터의 맥주소와 사양을 읽는 중...")
    macs = detect_macs()
    if len(macs) == 1:
        mac = macs[0][1]
    else:
        for i, (adapter, m) in enumerate(macs, start=1):
            print(f"   {i}. {adapter}  {m}")
        idx = ask_int("  어느 네트워크 카드를 기준으로 할까요? 번호: ", 1)
        mac = macs[min(idx, len(macs)) - 1][1]
    print(f"  맥주소: {mac}")
    if mac in comps:
        c = comps[mac]
        print(f"  이미 등록된 컴퓨터입니다 ({c['name'] or '이름 없음'}). 수정 메뉴(3)를 이용하세요.")
        return

    specs = detect_specs()
    # 컴퓨터명과 메모는 묻지 않고 빈칸으로 둡니다 (맥주소는 중복 확인을 위해 자동으로 저장)
    comps[mac] = {"name": "", "memo": "", "date": dt.date.today().isoformat()}

    print("  부품 매칭:")
    added = 0
    for cat in ["CPU", "VGA", "메인보드", "RAM", "SSD", "HDD"]:
        for detected, qty in specs.get(cat, []):
            product, how = resolve(detected, cat, names)
            parts.append({"mac": mac, "cat": cat, "name": product, "qty": qty})
            added += 1
            tag = {"자동": "자동", "선택": "선택", "직접": "직접", "미매칭": "단가없음"}[how]
            print(f"   [{cat}] {product} x{qty}  ({tag})")
    if added == 0:
        print("  감지된 부품이 없습니다. (Windows에서 실행했는지 확인하세요)")
    total = comp_total(mac, parts, prices)
    print(f"  등록 완료. 합계: {total:,}원")
    out = export_spec(mac, parts, prices, out_dir)
    print(f"  사양 엑셀 저장: {out}")


# ---------- 컴퓨터 ----------
def input_mac(comps, must_exist):
    while True:
        raw = ask("  맥주소 (예: AA:BB:CC:DD:EE:FF, 빈칸=취소): ")
        if not raw:
            return None
        mac = norm_mac(raw)
        if not mac:
            print("  형식이 맞지 않습니다. 12자리 16진수를 입력하세요.")
            continue
        if must_exist and mac not in comps:
            print("  등록되지 않은 맥주소입니다.")
            continue
        if not must_exist and mac in comps:
            print(f"  이미 등록된 맥주소입니다 ({comps[mac]['name'] or '이름 없음'}).")
            continue
        return mac


def add_computer(comps, parts, names, prices):
    mac = input_mac(comps, must_exist=False)
    if not mac:
        return
    name = ask("  컴퓨터명: ", "")
    memo = ask("  메모: ", "")
    comps[mac] = {"name": name, "memo": memo, "date": dt.date.today().isoformat()}
    print(f"  {mac} 등록. 부품을 추가합니다.")
    while True:
        add_part(mac, parts, names, prices)
        if ask("  부품 계속 추가할까요? (y/n): ", "n").lower() != "y":
            break
    print(f"  합계: {comp_total(mac, parts, prices):,}원")


def edit_computer(comps, parts, names, prices):
    mac = input_mac(comps, must_exist=True)
    if not mac:
        return
    c = comps[mac]
    print(f"  현재: 이름={c['name']}, 메모={c['memo']}")
    c["name"] = ask(f"  새 컴퓨터명 (현재 {c['name']}): ", c["name"])
    c["memo"] = ask(f"  새 메모 (현재 {c['memo']}): ", c["memo"])
    if ask("  부품도 수정할까요? (y/n): ", "y").lower() == "y":
        manage_parts(mac, parts, names, prices)


def delete_computer(comps, parts):
    mac = input_mac(comps, must_exist=True)
    if not mac:
        return
    n = sum(1 for p in parts if p["mac"] == mac)
    print(f"  {mac} ({comps[mac]['name']}) 와 부품 {n}개가 삭제됩니다.")
    if ask("  정말 삭제할까요? (y/n): ", "n").lower() != "y":
        return
    del comps[mac]
    parts[:] = [p for p in parts if p["mac"] != mac]
    print("  삭제됨.")


def list_computers(comps, parts, prices):
    if not comps:
        print("  등록된 컴퓨터가 없습니다.")
        return
    print(f"  {'맥주소':<20}{'컴퓨터명':<18}{'부품수':>6}{'합계(원)':>16}")
    grand = 0
    for mac in sorted(comps):
        cnt = sum(1 for p in parts if p["mac"] == mac)
        tot = comp_total(mac, parts, prices)
        grand += tot
        print(f"  {mac:<20}{comps[mac]['name'][:16]:<18}{cnt:>6}{tot:>16,}")
    print(f"  전체 합계: {grand:,}원")


def main():
    if len(sys.argv) >= 2:
        path = Path(sys.argv[1])
    else:  # 인자 없이 더블클릭 실행하면 실행 파일과 같은 폴더의 기본 파일 사용
        path = app_dir() / "부품시세_견적표.xlsx"
    if not path.exists():
        print(f"파일을 찾을 수 없습니다: {path}")
        input("Enter를 누르면 종료합니다...")
        sys.exit(1)
    print(f"사용 파일: {path}")
    wb = load_workbook(path)
    ensure_sheets(wb)
    prices, names = load_prices(wb)
    comps, parts = load_data(wb)
    print(f"불러옴: 컴퓨터 {len(comps)}대, 부품 {len(parts)}개, 단가 {len(names)}종")

    while True:
        print("\n=== 컴퓨터 사양 관리 ===")
        print("1. 목록/합계 보기")
        print("2. 이 컴퓨터 자동 등록 (맥주소·사양 자동 감지)")
        print("3. 컴퓨터 수정 (이름/메모/부품)")
        print("4. 컴퓨터 삭제")
        print("5. 직접 입력으로 추가")
        print("0. 저장하고 종료")
        choice = ask("선택: ")
        if choice == "1":
            list_computers(comps, parts, prices)
        elif choice == "2":
            auto_register(comps, parts, names, prices, path.parent)
        elif choice == "5":
            add_computer(comps, parts, names, prices)
        elif choice == "3":
            edit_computer(comps, parts, names, prices)
        elif choice == "4":
            delete_computer(comps, parts)
        elif choice == "0":
            safe_save(path, wb, comps, parts)
            break
        else:
            print("  잘못된 선택입니다.")


if __name__ == "__main__":
    run_with_pause(main)
