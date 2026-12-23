import pandas as pd, numpy as np, re, json, io, sys
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")
ROOT = __import__("os").path.dirname(__import__("os").path.dirname(__import__("os").path.abspath(__file__)))
B = ROOT + r"\자료"
p = pd.read_csv(B + r"\경쟁제품_가격추적.csv")
r = pd.read_csv(B + r"\경쟁제품_리뷰.csv")
s = pd.read_csv(B + r"\고객설문_응답.csv")
R = {}

# ---------- 1. 가격 ----------
d = p[p.카페인구분 == "디카페인"].copy()
g = d[d.용량_ml == 500]
R["가격_디카_행수"] = len(d)
R["가격_디카500_행수"] = len(g)
R["가격_기간"] = [d.수집일.min(), d.수집일.max()]
R["가격_일수"] = int(d.수집일.nunique())
R["가격_디카500_제품수"] = int(g.제품코드.nunique())
R["가격_일반_행수"] = int((p.카페인구분 == "일반").sum())

def chan(df):
    out = {}
    for ch, x in df.groupby("채널"):
        out[ch] = dict(n=len(x), 제품수=int(x.제품코드.nunique()), 판매가_평균=round(x.판매가.mean()), 판매가_중앙=float(x.판매가.median()),
                       정가_평균=round(x.정가.mean()), 할인율_평균=round(x.할인율.mean() * 100, 1), 배송비_평균=round(x.배송비.mean()),
                       배송비_부과비율=round((x.배송비 > 0).mean() * 100, 1),
                       실지불_평균=round((x.판매가 + x.배송비).mean()))
    return out
R["채널_디카500"] = chan(g)
R["채널_디카1L"] = chan(d[d.용량_ml == 1000])
R["채널_일반_참고"] = chan(p[(p.카페인구분 == "일반") & (p.용량_ml == 500)])
R["전체_디카500"] = dict(판매가_평균=round(g.판매가.mean()), 판매가_중앙=float(g.판매가.median()), 정가_평균=round(g.정가.mean()),
                      할인율_평균=round(g.할인율.mean() * 100, 1), 판매가_최소=int(g.판매가.min()), 판매가_최대=int(g.판매가.max()),
                      실지불_평균=round((g.판매가 + g.배송비).mean()))
# 제품별
pr = g.groupby(["채널", "브랜드", "제품코드"]).agg(n=("판매가", "size"), 판매가_평균=("판매가", "mean"), 정가=("정가", "mean"), 할인=("할인율", "mean"), 배송비=("배송비", "mean"), 품절일=("품절여부", lambda x: int((x == "Y").sum()))).round(1)
print(pr)
# 정가 기준 (제품 단위)
lst = g.groupby("제품코드").정가.first()
print("정가", lst.to_dict(), "평균", lst.mean(), "중앙", lst.median())
R["정가_디카500_제품별"] = lst.to_dict()
R["정가_디카500_평균"] = round(float(lst.mean()))
R["정가_디카500_최소"] = int(lst.min()); R["정가_디카500_최대"] = int(lst.max())
# 품절 제외 민감도
gn = g[g.품절여부 == "N"]
R["전체_디카500_품절제외"] = dict(n=len(gn), 판매가_평균=round(gn.판매가.mean()), 판매가_중앙=float(gn.판매가.median()))
# 일 단위 할인 분포
R["할인율_25이상_비율_디카500"] = round((g.할인율 >= 0.25).mean() * 100, 1)
R["할인율_분포"] = g.할인율.describe().round(3).to_dict()
# 디카 1L 500ml 환산
l = d[d.용량_ml == 1000]
R["디카1L_500환산_판매가_평균"] = round((l.판매가 / 2).mean())
R["디카1L_500환산_정가"] = round((l.drop_duplicates("제품코드").정가 / 2).mean())
# 일반 500
n5 = p[(p.카페인구분 == "일반") & (p.용량_ml == 500)]
R["일반500_판매가_평균"] = round(n5.판매가.mean()); R["일반500_행수"] = len(n5); R["일반500_정가_평균"] = round(n5.drop_duplicates("제품코드").정가.mean())

# ---------- 2. 리뷰 ----------
rv = r[r.카페인구분 == "디카페인"].copy()
R["리뷰_디카_n"] = len(rv); R["리뷰_전체_n"] = len(r); R["리뷰_일반_n"] = int((r.카페인구분 == "일반").sum())
R["리뷰_기간"] = [rv.작성일.min(), rv.작성일.max()]
R["리뷰_디카_별점평균"] = round(rv.별점.mean(), 2)
R["리뷰_디카_별점3이하"] = int((rv.별점 <= 3).sum())
R["리뷰_디카_별점2이하"] = int((rv.별점 <= 2).sum())
R["리뷰_제품별_n"] = rv.groupby("제품코드").size().to_dict()
R["리뷰_용량별_n"] = {k: int(v) for k, v in rv.groupby(rv.구매옵션.str.extract(r"(\d+)ml")[0]).size().items()}

THEMES = {
    "가격(비싸다·할인 의존)": r"비싸|비싼|정가 주고|가격이 계속 올라|가격 때문|손이 잘 안 가는 가격|가격이 조금만 내려가면",
    "맛이 연함·디카페인 티": r"밍밍|맛이 너무 가벼워|향이 약|연해서|연해요|우유 맛만|비어 있는|보리차|디카페인 특유의 맛|디카페인 맛이 티|디카페인이라 맛은 포기|싱거|향이 빨리 날아가|탄 맛이 좀 나요",
    "카페인 제거율 표기 없음": r"제거율",
    "배송·포장(아이스팩 녹음·지연)": r"녹아서 왔|이틀 늦|일주일 걸",
    "용기 누수·캡 불량": r"새요|새서|샜어요|젖어|캡 불량|캡이 불량",
    "산미 강함·시큼": r"시큼|산미가 너무 강",
    "마신 뒤 두근거림": r"마시고 나서 좀 두근거",
}
for k, pat in THEMES.items():
    rv[k] = rv.리뷰내용.str.contains(pat, regex=True)
R["리뷰_불만"] = {k: int(rv[k].sum()) for k in THEMES}
R["리뷰_불만_비율"] = {k: round(rv[k].mean() * 100, 1) for k in THEMES}
low = rv[rv.별점 <= 3]
R["리뷰_별점3이하_불만"] = {k: int(low[k].sum()) for k in THEMES}
R["리뷰_별점3이하_n"] = len(low)
anyc = rv[list(THEMES)].any(axis=1)
R["리뷰_불만_하나이상"] = int(anyc.sum())
# 가격 불만 세부 문장
for k, pat in {"정가 주고는 못 사겠어요": "정가 주고", "배송비까지 하면 비싸요": "배송비까지 하면 비싸요", "별 하나 뺀 건 가격": "별 하나 뺀 건 가격", "할인 안 하면 손이 잘 안 가는 가격": "할인 안 하면", "1L 제품이랑 비교하면 500ml가 너무 비싸요": "1L 제품이랑 비교", "양에 비해 비싸요": "양에 비해 비싸요", "가격이 계속 올라요": "가격이 계속 올라"}.items():
    R.setdefault("리뷰_가격세부", {})[k] = int(rv.리뷰내용.str.contains(pat).sum())
# 채널별 가격 불만
R["리뷰_가격불만_채널별"] = {ch: [int(x["가격(비싸다·할인 의존)"].sum()), len(x)] for ch, x in rv.groupby("채널")}
# 정기배송 요청
R["리뷰_정기배송요청"] = int(rv.리뷰내용.str.contains("정기배송 생기면").sum())
# 일반 참고
rg = r[r.카페인구분 == "일반"]
R["참고_일반리뷰_가격불만"] = int(rg.리뷰내용.str.contains(THEMES["가격(비싸다·할인 의존)"], regex=True).sum())
R["참고_일반리뷰_제거율언급"] = int(rg.리뷰내용.str.contains("제거율").sum())
# 미분류 저별점 문장 확인용
def sents(t):
    return [x.strip().rstrip(".") for x in re.split(r"(?<=[.!?])\s*|\n|(?<=요)\s+|(?<=다)\s+", t) if x.strip()]
un = {}
for t in low[~low[list(THEMES)].any(axis=1)].리뷰내용:
    for x in sents(t): un[x] = un.get(x, 0) + 1
R["_미분류_저별점_문장_상위"] = sorted(un.items(), key=lambda kv: -kv[1])[:40]
print("n low unclassified reviews", len(low[~low[list(THEMES)].any(axis=1)]))
# 별점 평균 by theme
R["리뷰_테마별_별점평균"] = {k: round(rv[rv[k]].별점.mean(), 2) for k in THEMES}

# ---------- 3. 설문 ----------
Q = ["가격_너무싸서의심_500ml", "가격_싸다_500ml", "가격_비싸다_500ml", "가격_너무비싸서안삼_500ml"]
def vw(df):
    tc, ch, ex, te = (df[q].values for q in Q)
    grid = np.arange(5000, 35001, 100)
    f_tc = np.array([(tc >= x).mean() for x in grid])      # 너무 싸다(이 가격 이하면 의심)
    f_ch = np.array([(ch >= x).mean() for x in grid])      # 싸다 이하
    f_nch = 1 - f_ch                                         # 싸지 않다
    f_ex = np.array([(ex <= x).mean() for x in grid])      # 비싸다 이상
    f_nex = 1 - f_ex
    f_te = np.array([(te <= x).mean() for x in grid])
    def cross(a, b):
        i = np.argmax((a - b) <= 0) if a[0] > b[0] else np.argmax((a - b) >= 0)
        return int(grid[i])
    return dict(n=len(df),
                PMC=cross(f_tc, f_nch),  # 너무 싸다 vs 싸지 않다
                OPP=cross(f_tc, f_te),
                IPP=cross(f_ch, f_ex),
                PME=cross(f_nex, f_te),
                중앙값={q: float(df[q].median()) for q in Q},
                평균={q: round(float(df[q].mean())) for q in Q})
R["설문_전체"] = vw(s)
R["설문_디카경험"] = vw(s[s.디카페인_구매경험 == "있음"])
R["설문_디카미경험"] = vw(s[s.디카페인_구매경험 == "없음"])
for ch, x in s.groupby("주구매채널"):
    R.setdefault("설문_채널별", {})[ch] = vw(x)
R["설문_기간"] = [s.응답일시.min(), s.응답일시.max()]
# 후보가 수용률
def acc(df, price):
    tc, ch, ex, te = (df[q].values for q in Q)
    return dict(가격=price,
                너무싸다미만_의심=round(float((tc >= price).mean() * 100), 1),
                싸다_이하=round(float((ch >= price).mean() * 100), 1),
                비싸다_이상=round(float((ex <= price).mean() * 100), 1),
                너무비싸다_이상=round(float((te <= price).mean() * 100), 1),
                수용_비싸다미만_비율=round(float((ex > price).mean() * 100), 1),
                수용_의심아님_비싸다미만=round(float(((ex > price) & (tc < price)).mean() * 100), 1))
R["설문_후보가"] = {str(x): {"전체": acc(s, x), "디카경험": acc(s[s.디카페인_구매경험 == "있음"], x)} for x in [11900, 12900, 13900, 14900, 15900, 16900]}
R["설문_구매의향_평균"] = round(s.구매의향_5점.mean(), 2)
R["설문_구매의향_4이상_비율"] = round((s.구매의향_5점 >= 4).mean() * 100, 1)
R["설문_구매고려_1순위"] = s.구매고려_1순위.value_counts().to_dict()
R["설문_구매고려_1순위_디카경험"] = s[s.디카페인_구매경험 == "있음"].구매고려_1순위.value_counts().to_dict()
R["설문_구매고려_상위2_가격"] = int(((s.구매고려_1순위 == "가격") | (s.구매고려_2순위 == "가격")).sum())
R["설문_디카경험_n"] = int((s.디카페인_구매경험 == "있음").sum())

json.dump(R, open(ROOT + r"\작업\집계결과.json", "w", encoding="utf-8"), ensure_ascii=False, indent=1, default=str)
print(json.dumps(R, ensure_ascii=False, indent=1, default=str))
