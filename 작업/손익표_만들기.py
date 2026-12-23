"""손익표.xlsx(수식) + 재무요약.json 생성.
입력: 자료/원가_물류비.xlsx (읽기만), 인계/근거숫자.json (proposed_price)
실행: python 작업/손익표_만들기.py
"""
import json, math, os, shutil, subprocess, sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

sys.stdout.reconfigure(encoding="utf-8")
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, "자료", "원가_물류비.xlsx")
OUT = os.path.join(ROOT, "출시패키지", "손익표.xlsx")
OUTJ = os.path.join(ROOT, "인계", "재무요약.json")
SRCJ = os.path.join(ROOT, "인계", "근거숫자.json")

# ---------- 입력 읽기 (원본은 읽기만) ----------
src = openpyxl.load_workbook(SRC, data_only=True)
raw, pk, co, lg, ch, bg = (src[n] for n in ["원재료", "포장재", "위탁제조", "물류", "채널수수료", "런칭예산"])
price = next(x["값"] for x in json.load(open(SRCJ, encoding="utf-8"))["숫자"] if x["id"] == "proposed_price")
F = "원가_물류비.xlsx"

# (키, 항목, 값, 단위, 구분, 출처)
A = [
 ("price", "판매가(전 채널 동일)", price, "원", "확정", "인계/근거숫자.json proposed_price. 채널별 가격 차등은 가정하지 않음"),
 ("bean_p", "디카페인 원두 단가", raw["D2"].value, "원/kg", "자료", F + " 원재료!D2"),
 ("bean_q", "디카페인 원두 500ml당 사용량", raw["E2"].value, "kg", "자료", F + " 원재료!E2"),
 ("loss", "추출 손실 가산(원두 원가에)", 0.08, "비율", "자료", F + " 원재료!H5 («원두 원가에 8% 가산»)"),
 ("reg_p", "일반 원두 단가", raw["D3"].value, "원/kg", "자료", F + " 원재료!D3"),
 ("reg_q", "일반 원두 500ml당 사용량", raw["E3"].value, "kg", "자료", F + " 원재료!E3 (단일 원두 기준 0)"),
 ("wat_p", "정제수 단가", raw["D4"].value, "원/L", "자료", F + " 원재료!D4"),
 ("wat_q", "정제수 500ml당 사용량", raw["E4"].value, "L", "자료", F + " 원재료!E4"),
 ("pet", "PET 병 500ml", pk["D2"].value, "원", "자료", F + " 포장재!D2"),
 ("cap1", "캡(일반)", pk["D3"].value, "원", "자료", F + " 포장재!D3"),
 ("cap2", "캡(이중 실링) - 채택 미정, 기준에서 제외", pk["D4"].value, "원", "자료", F + " 포장재!D4"),
 ("label", "라벨", pk["D5"].value, "원", "자료", F + " 포장재!D5"),
 ("consign", "추출·충전 위탁비(초도)", co["C2"].value, "원/병", "자료", F + " 위탁제조!C2"),
 ("qc", "품질검사(초도 1로트)", co["C5"].value, "원", "자료", F + " 위탁제조!C5"),
 ("plate", "라벨 디자인·인쇄판(1회)", co["C6"].value, "원", "자료", F + " 위탁제조!C6"),
 ("lot", "초도 생산 병수", 5000, "병", "자료", "대표메모.md 3번 / " + F + " 위탁제조!D2"),
 ("ice", "완충재·아이스팩(주문당)", pk["D7"].value, "원/주문", "자료", F + " 포장재!D7"),
 ("out", "출고 작업비(주문당)", lg["C4"].value, "원/주문", "자료", F + " 물류!C4"),
 ("ship", "냉장 택배비(2병 이하, 주문당)", lg["C5"].value, "원/주문", "자료", F + " 물류!C5"),
 ("opo", "평균 주문당 병수", 1.8, "병", "자료", F + " 물류!D5 («평균 주문 1.8병»)"),
 ("store", "3PL 냉장 보관료", lg["C2"].value, "원/팔레트/월", "자료", F + " 물류!C2"),
 ("ppp", "팔레트당 병수", 600, "병", "자료", F + " 물류!D2 («1팔레트 = 600병»)"),
 ("inb", "입고 작업비", lg["C3"].value, "원/팔레트", "자료", F + " 물류!C3"),
 ("months", "보관 개월 수(재고 전량을 3개월 보관)", 3, "개월", "가정", "첫 3개월 전체 보관으로 보수적 가정. 자료에 재고 소진 속도 없음"),
 ("o_fee", "오픈마켓 판매수수료율", ch["B2"].value, "비율", "자료", F + " 채널수수료!B2 (광고비 별도 → 런칭예산 광고에 포함)"),
 ("o_pg", "오픈마켓 결제수수료율", ch["C2"].value, "비율", "자료", F + " 채널수수료!C2"),
 ("o_mix", "오픈마켓 판매 비중", ch["E2"].value, "비율", "가정", F + " 채널수수료!E2 «예상_판매비중» (예상치, 실적 아님)"),
 ("m_fee", "종합몰 판매수수료율", ch["B3"].value, "비율", "자료", F + " 채널수수료!B3"),
 ("m_pg", "종합몰 결제수수료율", ch["C3"].value, "비율", "자료", F + " 채널수수료!C3"),
 ("m_mix", "종합몰 판매 비중", ch["E3"].value, "비율", "가정", F + " 채널수수료!E3 «예상_판매비중»"),
 ("s_fee", "자사몰 판매수수료율", ch["B4"].value, "비율", "자료", F + " 채널수수료!B4"),
 ("s_pg", "자사몰 결제수수료율", ch["C4"].value, "비율", "자료", F + " 채널수수료!C4"),
 ("s_mix", "자사몰 판매 비중", ch["E4"].value, "비율", "가정", F + " 채널수수료!E4 «예상_판매비중»"),
 ("b1", "런칭예산 - 퍼포먼스 광고", bg["B2"].value, "원", "자료", F + " 런칭예산!B2"),
 ("b2", "런칭예산 - 체험단·인플루언서", bg["B3"].value, "원", "자료", F + " 런칭예산!B3"),
 ("b3", "런칭예산 - 상세 페이지·촬영", bg["B4"].value, "원", "자료", F + " 런칭예산!B4"),
 ("b4", "런칭예산 - 샘플 증정분(원가 기준)", bg["B5"].value, "원", "자료", F + " 런칭예산!B5. 샘플로 나가는 병이 판매 가능 병수를 줄이는 효과는 반영하지 않음"),
 ("sold", "첫 3개월 판매 병수(= 초도 전량 판매)", "=B17", "병", "가정", "판매 속도 자료 없음. 초도 5,000병 전량 판매로 둔 가정. 손익분기와는 별개"),
 ("shipinc", "고객 부담 배송비 수입(병당)", 0, "원/병", "가정", "채널별 배송비 정책이 미정(종합몰 «3,000원 또는 무료», 자사몰 «3만 원 이상 무료»)이라 수입 0으로 둠"),
 ("dmg_rate", "파손·반품 발생률(주문 대비)", 0, "비율", "가정", "자사 실적 없음(물류!D7). 0으로 두고 비용 미반영. 처리비 건당 7,500원"),
 ("dmg_cost", "반품·파손 처리비(건당)", lg["C7"].value, "원/건", "자료", F + " 물류!C7"),
]
R = {k: i + 2 for i, (k, *_r) in enumerate(A)}   # 키 -> 가정 시트 행
assert R["lot"] == 17 and R["sold"] == 39  # 'sold' 수식이 =B17 을 가리킴
def a(k): return "가정!$B$%d" % R[k]

wb = openpyxl.Workbook()
hf = Font(bold=True, color="FFFFFF"); hfill = PatternFill("solid", fgColor="404040")
gfill = PatternFill("solid", fgColor="FFF2CC")   # 가정 칸
def head(ws, row, vals):
    for j, v in enumerate(vals, 1):
        c = ws.cell(row=row, column=j, value=v); c.font = hf; c.fill = hfill

# ---------- 가정 ----------
ws = wb.active; ws.title = "가정"
head(ws, 1, ["항목", "값", "단위", "구분", "출처 / 메모"])
for i, (k, name, val, unit, kind, srcs) in enumerate(A, 2):
    ws.cell(i, 1, name); ws.cell(i, 2, val); ws.cell(i, 3, unit); ws.cell(i, 4, kind); ws.cell(i, 5, srcs)
    if kind == "가정":
        for j in range(1, 6): ws.cell(i, j).fill = gfill
rr = len(A) + 2
ws.cell(rr, 1, "참고(계산): 이중 실링 캡 채택 시 병당 원가 증가분"); ws.cell(rr, 2, "=%s-%s" % (a("cap2"), a("cap1")))
ws.cell(rr, 3, "원/병"); ws.cell(rr, 4, "계산"); ws.cell(rr, 5, "채택 여부는 대표 결정. 기준 시나리오는 미채택")
R["cap_delta"] = rr
ws.cell(rr + 2, 1, "노란 칸 = «가정». 구분이 «자료»인 값은 자료/원가_물류비.xlsx에서 옮긴 값, «확정»은 근거숫자.json 값.")
for col, w in zip("ABCDE", [46, 14, 14, 8, 90]): ws.column_dimensions[col].width = w

# ---------- 병당원가 ----------
w2 = wb.create_sheet("병당원가")
head(w2, 1, ["항목", "금액(원/병)", "산식"])
rows2 = [
 ("디카페인 원두", "=%s*%s*(1+%s)" % (a("bean_p"), a("bean_q"), a("loss")), "단가 × 사용량 × (1+추출 손실 8%)"),
 ("일반 원두(보정)", "=%s*%s*(1+%s)" % (a("reg_p"), a("reg_q"), a("loss")), "사용량 0이면 0"),
 ("정제수", "=%s*%s" % (a("wat_p"), a("wat_q")), "단가 × 사용량"),
 ("원재료 소계", "=SUM(B2:B4)", ""),
 ("PET 병", "=" + a("pet"), ""),
 ("캡(일반)", "=" + a("cap1"), "이중 실링 캡 미채택 기준"),
 ("라벨", "=" + a("label"), ""),
 ("포장재 소계", "=SUM(B6:B8)", "단상자(자사몰 선물 옵션)·아이스팩(주문당)은 제외, 아이스팩은 물류비에 반영"),
 ("위탁 제조(추출·충전)", "=" + a("consign"), ""),
 ("품질검사·인쇄판 배분", "=(%s+%s)/%s" % (a("qc"), a("plate"), a("lot")), "(품질검사 + 인쇄판) ÷ 초도 병수"),
 ("병당 원가 - 이중 캡 미채택(기준)", "=B5+B9+B10+B11", "원재료 + 포장재 + 위탁 + 배분"),
 ("병당 원가 - 이중 캡 채택(참고)", "=B12+%s" % ("가정!$B$%d" % R["cap_delta"]), "기준 + (이중 캡 92 − 일반 캡 48)"),
 ("채택 시 병당 증가분", "=B13-B12", ""),
 ("변동 병당 원가(품질검사·인쇄판 제외)", "=B12-B11", "손익분기에서 품질검사·인쇄판을 고정비로 따로 잡기 위한 값"),
]
for i, (n, f, m) in enumerate(rows2, 2):
    w2.cell(i, 1, n); w2.cell(i, 2, f); w2.cell(i, 3, m); w2.cell(i, 2).number_format = "#,##0.00"
for col, w in zip("ABC", [42, 16, 70]): w2.column_dimensions[col].width = w

# ---------- 손익 ----------
w3 = wb.create_sheet("손익")
head(w3, 1, ["채널별 병당 (원/병)", "오픈마켓", "종합몰", "자사몰", "가중평균(판매비중)"])
chs = [("B", "o"), ("C", "m"), ("D", "s")]
logi = "((%s+%s+%s)+%s*%s)/%s" % (a("ice"), a("out"), a("ship"), a("dmg_rate"), a("dmg_cost"), a("opo"))
labels = ["판매가", "판매 비중", "채널 수수료(판매+결제)", "고객 부담 배송비 수입", "물류비(아이스팩+출고+택배+파손기대)/병",
          "병당 원가(미채택, 품질검사·인쇄판 배분 포함)", "병당 이익", "병당 이익률", "병당 기여이익(품질검사·인쇄판 제외)"]
for i, l in enumerate(labels, 2): w3.cell(i, 1, l)
for col, p in chs:
    w3[col + "2"] = "=" + a("price")
    w3[col + "3"] = "=" + a(p + "_mix")
    w3[col + "4"] = "=%s2*(%s+%s)" % (col, a(p + "_fee"), a(p + "_pg"))
    w3[col + "5"] = "=" + a("shipinc")
    w3[col + "6"] = "=" + logi
    w3[col + "7"] = "=병당원가!$B$12"
    w3[col + "8"] = "=%s2+%s5-%s4-%s6-%s7" % ((col,) * 5)
    w3[col + "9"] = "=%s8/%s2" % (col, col)
    w3[col + "10"] = "=%s2+%s5-%s4-%s6-병당원가!$B$15" % ((col,) * 4)
w3["E3"] = "=SUM(B3:D3)"
for r in (2, 4, 5, 6, 7, 8, 10): w3["E%d" % r] = "=SUMPRODUCT($B$3:$D$3,B%d:D%d)" % (r, r)
w3["E9"] = "=E8/E2"
for r in range(2, 11):
    for col in "BCDE": w3[col + str(r)].number_format = "0.0%" if r in (3, 9) else "#,##0.00"

head(w3, 13, ["첫 3개월 손익(가정: 초도 전량 판매)", "금액(원)", "산식"])
rows3 = [
 (14, "판매 병수(가정)", "=" + a("sold"), "가정 시트 «첫 3개월 판매 병수»"),
 (15, "매출", "=B14*(E2+E5)", "병수 × 가중평균 판매가(+배송비 수입)"),
 (16, "채널 수수료", "=B14*E4", ""),
 (17, "물류비(변동)", "=B14*E6", ""),
 (18, "매출원가(원재료+포장재+위탁)", "=B14*병당원가!B15", "품질검사·인쇄판 제외"),
 (19, "품질검사·인쇄판", "=%s+%s" % (a("qc"), a("plate")), "초도 1회"),
 (20, "3PL 보관료", "=ROUNDUP(%s/%s,0)*%s*%s" % (a("lot"), a("ppp"), a("store"), a("months")), "팔레트 수 × 월 보관료 × 개월(가정)"),
 (21, "3PL 입고 작업비", "=ROUNDUP(%s/%s,0)*%s" % (a("lot"), a("ppp"), a("inb")), "팔레트 수 × 입고비"),
 (22, "런칭 마케팅", "=SUM(가정!$B$%d:$B$%d)" % (R["b1"], R["b4"]), "런칭예산 4개 항목 합(3,000만 원)"),
 (23, "영업손익(3개월)", "=B15-B16-B17-B18-B19-B20-B21-B22", "음수 = 손실"),
 (24, "영업이익률", "=B23/B15", ""),
]
for r, n, f, m in rows3:
    w3.cell(r, 1, n); w3.cell(r, 2, f); w3.cell(r, 3, m)
    w3.cell(r, 2).number_format = "0.0%" if r == 24 else "#,##0"
w3.column_dimensions["A"].width = 46
for col in "BCDE": w3.column_dimensions[col].width = 18
w3.column_dimensions["C"].width = 36

# ---------- 손익분기 ----------
w4 = wb.create_sheet("손익분기")
head(w4, 1, ["항목", "값", "산식"])
rows4 = [
 (2, "런칭 마케팅", "=손익!B22", "고정비"),
 (3, "품질검사·인쇄판", "=손익!B19", "고정비"),
 (4, "3PL 보관·입고", "=손익!B20+손익!B21", "고정비(초도 5,000병 기준, 병수가 늘면 증가분 미반영)"),
 (5, "고정비 합계", "=SUM(B2:B4)", ""),
 (6, "병당 가중 기여이익", "=손익!E10", "채널 비중 가중, 품질검사·인쇄판 제외"),
 (7, "손익분기 판매 병수(소수)", "=B5/B6", "고정비 ÷ 병당 기여이익"),
 (8, "손익분기 판매 병수(올림)", "=ROUNDUP(B7,0)", ""),
 (9, "초도 생산 병수", "=" + a("lot"), ""),
 (10, "손익분기 − 초도 생산", "=B8-B9", "양수 = 초도 5,000병만으로는 손익분기 못 넘음"),
 (11, "손익분기 ÷ 초도 생산", "=B8/B9", ""),
 (12, "참고: 오픈마켓만 팔 때 손익분기 병수", "=ROUNDUP(B5/손익!B10,0)", "채널 비중 가정 무시한 단일 채널"),
 (13, "참고: 종합몰만 팔 때", "=ROUNDUP(B5/손익!C10,0)", ""),
 (14, "참고: 자사몰만 팔 때", "=ROUNDUP(B5/손익!D10,0)", ""),
]
for r, n, f, m in rows4:
    w4.cell(r, 1, n); w4.cell(r, 2, f); w4.cell(r, 3, m)
    w4.cell(r, 2).number_format = "0.00" if r in (7, 11) else "#,##0"
for col, w in zip("ABC", [44, 18, 70]): w4.column_dimensions[col].width = w

wb.save(OUT)

# ---------- 같은 계산을 파이썬으로 (JSON 값, 검산) ----------
v = {k: val for k, _n, val, *_r in A}
v["sold"] = v["lot"]
bean = v["bean_p"] * v["bean_q"] * (1 + v["loss"]); reg = v["reg_p"] * v["reg_q"] * (1 + v["loss"])
wat = v["wat_p"] * v["wat_q"]
raw_sub = bean + reg + wat; pack = v["pet"] + v["cap1"] + v["label"]
alloc = (v["qc"] + v["plate"]) / v["lot"]
unit = raw_sub + pack + v["consign"] + alloc
unit_dual = unit + (v["cap2"] - v["cap1"]); var_unit = unit - alloc
logi_v = ((v["ice"] + v["out"] + v["ship"]) + v["dmg_rate"] * v["dmg_cost"]) / v["opo"]
cc = {}
for col, p, nm in [("B", "o", "오픈마켓"), ("C", "m", "종합몰"), ("D", "s", "자사몰")]:
    fee = v["price"] * (v[p + "_fee"] + v[p + "_pg"])
    cc[nm] = dict(col=col, fee=fee, profit=v["price"] + v["shipinc"] - fee - logi_v - unit,
                  contrib=v["price"] + v["shipinc"] - fee - logi_v - var_unit, mix=v[p + "_mix"])
w_contrib = sum(c["mix"] * c["contrib"] for c in cc.values())
w_profit = sum(c["mix"] * c["profit"] for c in cc.values())
w_fee = sum(c["mix"] * c["fee"] for c in cc.values())
n = v["sold"]; rev = n * (v["price"] + v["shipinc"])
pallets = math.ceil(v["lot"] / v["ppp"])
store = pallets * v["store"] * v["months"]; inbound = pallets * v["inb"]
mkt = v["b1"] + v["b2"] + v["b3"] + v["b4"]; qcp = v["qc"] + v["plate"]
op = rev - n * w_fee - n * logi_v - n * var_unit - qcp - store - inbound - mkt
fixed = mkt + qcp + store + inbound
be = fixed / w_contrib; be_up = math.ceil(be)
assert mkt == 30000000, mkt

def r2(x): return round(x, 2)
def item(val, unit_, sheet, cell, kind, note=""):
    d = {"값": val, "단위": unit_, "근거": {"시트": sheet, "셀": cell}, "구분": kind}
    if note: d["메모"] = note
    return d

js = {
 "생성": "작업/손익표_만들기.py → 출시패키지/손익표.xlsx (수식 시트, 값은 같은 계산을 파이썬으로 검산한 것)",
 "기준": "판매가 14,900원(근거숫자.json proposed_price), 이중 실링 캡 미채택, 초도 5,000병 전량 판매 가정",
 "병당_원가": {
   "원재료": item(r2(raw_sub), "원/병", "병당원가", "B5", "계산", "디카페인 원두 단가×사용량×1.08 + 정제수. «500ml당_원가_원» 빈 칸을 직접 계산"),
   "포장재": item(pack, "원/병", "병당원가", "B9", "계산", "PET+일반 캡+라벨"),
   "위탁_제조": item(v["consign"], "원/병", "병당원가", "B10", "계산"),
   "품질검사_인쇄판_배분": item(r2(alloc), "원/병", "병당원가", "B11", "계산", "(420,000+900,000)÷5,000"),
   "병당_원가_미채택_기준": item(r2(unit), "원/병", "병당원가", "B12", "계산"),
 },
 "채널별_병당_이익": {
   nm: {"병당_이익": item(r2(c["profit"]), "원/병", "손익", c["col"] + "8", "계산", "병당 원가(배분 포함) 기준"),
        "병당_이익률": item(round(c["profit"] / v["price"], 4), "비율", "손익", c["col"] + "9", "계산"),
        "채널_수수료": item(r2(c["fee"]), "원/병", "손익", c["col"] + "4", "계산"),
        "판매_비중": item(c["mix"], "비율", "손익", c["col"] + "3", "가정", "채널수수료!E 예상_판매비중")}
   for nm, c in cc.items()},
 "가중평균_병당_이익": item(r2(w_profit), "원/병", "손익", "E8", "계산", "판매 비중 55/15/30 가중"),
 "물류비_병당": item(r2(logi_v), "원/병", "손익", "B6", "계산", "(아이스팩650+출고900+택배4,200)÷1.8, 파손 기대비용 0"),
 "첫3개월_손익": {
   "전제": "초도 5,000병 전량 판매(가정)",
   "매출": item(round(rev), "원", "손익", "B15", "가정", "판매 병수가 가정이므로 매출·손익도 가정 기반"),
   "채널_수수료": item(round(n * w_fee), "원", "손익", "B16", "계산"),
   "물류비": item(round(n * logi_v), "원", "손익", "B17", "계산"),
   "매출원가": item(round(n * var_unit), "원", "손익", "B18", "계산"),
   "품질검사_인쇄판": item(qcp, "원", "손익", "B19", "계산"),
   "보관료": item(store, "원", "손익", "B20", "가정", "팔레트 9개 × 3개월 전량 보관 가정"),
   "입고_작업비": item(inbound, "원", "손익", "B21", "계산"),
   "런칭_마케팅": item(mkt, "원", "손익", "B22", "계산", "런칭예산 4개 항목 합 = 대표메모 3,000만 원과 일치"),
   "영업손익": item(round(op), "원", "손익", "B23", "가정", "음수 = 손실"),
 },
 "손익분기": {
   "손익분기_판매_병수": item(be_up, "병", "손익분기", "B8", "계산", "고정비 ÷ 가중 기여이익, 올림. 판매 속도와 무관하게 계산"),
   "소수_값": item(round(be, 2), "병", "손익분기", "B7", "계산"),
   "고정비_합계": item(round(fixed), "원", "손익분기", "B5", "계산", "런칭 3,000만 + 품질검사·인쇄판 132만 + 보관·입고"),
   "병당_가중_기여이익": item(r2(w_contrib), "원/병", "손익분기", "B6", "계산"),
   "초도_대비": item(be_up - v["lot"], "병", "손익분기", "B10", "계산", "양수 = 초도 5,000병만으로는 손익분기 미달. 추가 생산(2차) 필요"),
   "단일채널_손익분기": {nm: item(math.ceil(fixed / c["contrib"]), "병", "손익분기", "B%d" % (12 + i), "계산", "참고. 비중 가정 무시")
                        for i, (nm, c) in enumerate(cc.items())},
 },
 "가정_목록": [
   {"가정": "채널 판매 비중 오픈마켓 55% / 종합몰 15% / 자사몰 30%", "근거": {"시트": "가정", "셀": "B%d, B%d, B%d" % (R["o_mix"], R["m_mix"], R["s_mix"])},
    "메모": "자료의 «예상_판매비중». 실적 아님"},
   {"가정": "첫 3개월 판매 병수 5,000병(초도 전량 판매)", "근거": {"시트": "가정", "셀": "B%d" % R["sold"]},
    "메모": "판매 속도 자료 없음. 손익표 3개월 손익만 이 가정에 기대고 손익분기 병수는 영향 없음"},
   {"가정": "전 채널 판매가 14,900원 동일", "근거": {"시트": "가정", "셀": "B%d" % R["price"]}},
   {"가정": "고객 부담 배송비 수입 0원(셀러가 택배비 부담)", "근거": {"시트": "가정", "셀": "B%d" % R["shipinc"]},
    "메모": "배송비 정책 미정. 받으면 병당 이익이 늘어남"},
   {"가정": "파손·반품 발생률 0%(비용 미반영)", "근거": {"시트": "가정", "셀": "B%d" % R["dmg_rate"]},
    "메모": "자사 실적 없음. 건당 처리비 7,500원은 자료"},
   {"가정": "재고 5,000병(9팔레트) 3개월 전량 보관", "근거": {"시트": "가정", "셀": "B%d" % R["months"]}, "메모": "보수적"},
   {"가정": "손익분기 병수가 5,000병을 넘으면 추가 생산분의 품질검사·보관 등 추가 고정비는 미반영", "근거": {"시트": "손익분기", "셀": "B10"}},
   {"가정": "샘플 증정분 병은 런칭예산 원가로만 반영, 판매 가능 병수 감소는 미반영", "근거": {"시트": "가정", "셀": "B%d" % R["b4"]}},
   {"가정": "이중 실링 캡 채택 시 병당 원가 +%d원(%s → %s원), 기준 시나리오는 미채택" % (v["cap2"] - v["cap1"], f"{unit:,.2f}", f"{unit_dual:,.2f}"),
    "근거": {"시트": "병당원가", "셀": "B13, B14"}, "메모": "채택 여부는 대표 결정"},
 ],
}
json.dump(js, open(OUTJ, "w", encoding="utf-8"), ensure_ascii=False, indent=1)

print("병당 원가 %.2f / 이중캡 %.2f" % (unit, unit_dual))
for nm, c in cc.items(): print(nm, "병당이익 %.2f 기여 %.2f" % (c["profit"], c["contrib"]))
print("영업손익", round(op), "고정비", round(fixed), "손익분기", be, be_up)

# ---------- 수식 재계산 검증 (LibreOffice 있을 때만) ----------
so = shutil.which("soffice") or shutil.which("libreoffice")
if so:
    tmp = os.path.join(ROOT, "작업", "재계산")
    os.makedirs(tmp, exist_ok=True)
    subprocess.run([so, "--headless", "--convert-to", "xlsx", "--outdir", tmp, OUT], check=False, capture_output=True)
    chk = os.path.join(tmp, "손익표.xlsx")
    if os.path.exists(chk):
        c = openpyxl.load_workbook(chk, data_only=True)
        print("재계산 병당원가 B12:", c["병당원가"]["B12"].value, "/ 손익분기 B8:", c["손익분기"]["B8"].value, "/ 손익 B23:", c["손익"]["B23"].value)
else:
    print("LibreOffice 없음: 수식 재계산 검증 생략 (엑셀에서 열면 계산됨)")
