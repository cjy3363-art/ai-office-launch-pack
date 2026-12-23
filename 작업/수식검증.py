"""손익표.xlsx의 수식을 작은 평가기로 다시 계산해 인계/재무요약.json 값과 대조한다.
(LibreOffice·formulas 패키지가 없는 환경용. 쓰인 함수: SUM SUMPRODUCT ROUNDUP MAX IF ABS)
"""
import json
import math
import os
import re
import sys

from openpyxl import load_workbook
from openpyxl.utils import range_boundaries, get_column_letter

sys.stdout.reconfigure(encoding="utf-8")
BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
wb = load_workbook(os.path.join(BASE, "출시패키지", "손익표.xlsx"))
cache = {}

REF = re.compile(r"(?:'([^']+)'!)?\$?([A-Z]{1,2})\$?(\d+)(?::\$?([A-Z]{1,2})\$?(\d+))?")


def cell(sheet, addr):
    k = (sheet, addr)
    if k in cache:
        return cache[k]
    v = wb[sheet][addr].value
    if isinstance(v, str) and v.startswith("="):
        v = evaluate(sheet, v[1:])
    cache[k] = v
    return v


def rng(sheet, a, b):
    c1, r1, c2, r2 = range_boundaries(f"{a}:{b}")
    return [[cell(sheet, f"{get_column_letter(c)}{r}") for c in range(c1, c2 + 1)] for r in range(r1, r2 + 1)]


def flat(args):
    out = []
    for a in args:
        if isinstance(a, list):
            for row in a:
                out.extend(row if isinstance(row, list) else [row])
        else:
            out.append(a)
    return [x if x is not None else 0 for x in out]


def SUM(*a):
    return sum(x for x in flat(a) if isinstance(x, (int, float)))


def SUMPRODUCT(a, b):
    return sum((x or 0) * (y or 0) for x, y in zip(flat([a]), flat([b])))


def ROUNDUP(x, n):
    return math.ceil(round(x, 9))


def MAX(*a):
    return max(flat(a))


ABS = abs


def IF(c, a, b):
    return a if c else b


def evaluate(sheet, f):
    parts = re.split(r'("[^"]*")', f)   # 문자열 리터럴 보호
    out = []
    for p in parts:
        if p.startswith('"'):
            out.append(p)
            continue

        def sub(m):
            sh = m.group(1) or sheet
            if m.group(4):
                return f'rng("{sh}","{m.group(2)}{m.group(3)}","{m.group(4)}{m.group(5)}")'
            return f'cell("{sh}","{m.group(2)}{m.group(3)}")'

        p = REF.sub(sub, p)
        p = re.sub(r"(?<![<>=!])=(?!=)", "==", p)
        p = p.replace("<>", "!=").replace("^", "**")
        out.append(p)
    return eval("".join(out), globals())


J = json.load(open(os.path.join(BASE, "인계", "재무요약.json"), encoding="utf-8"))
bad = n = 0


def walk(o):
    global bad, n
    if isinstance(o, dict):
        if "값" in o and "근거" in o and re.fullmatch(r"[A-Z]+\d+", o["근거"]["셀"]):
            v = cell(o["근거"]["시트"], o["근거"]["셀"])
            n += 1
            if abs(float(v) - float(o["값"])) > 0.011:
                bad += 1
                print("불일치", o["근거"], v, o["값"])
        for x in o.values():
            walk(x)
    elif isinstance(o, list):
        for x in o:
            walk(x)


walk(J)
print(f"JSON 숫자 대조 {n}개, 불일치 {bad}개")
# 모든 수식 셀이 오류 없이 계산되는지, 검산 셀 확인
cnt = 0
for ws in wb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                cell(ws.title, c.coordinate)
                cnt += 1
print("수식 셀", cnt, "개 모두 계산됨")
print("손익분기 B25/C25:", cell("손익분기", "B25"), cell("손익분기", "C25"))
print("손익분기 B22/C22:", cell("손익분기", "B22"), cell("손익분기", "C22"))
print("런칭예산 검산:", [cell("가정", f"B{r}") for r in range(1, 80) if wb["가정"][f"A{r}"].value == "런칭예산 합계 = 대표메모? (검산)"])
print("판매 비중 합:", [cell("가정", f"B{r}") for r in range(1, 80) if str(wb["가정"][f"A{r}"].value).startswith("판매 비중 합계")])
