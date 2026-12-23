import csv, os
base = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '자료')
with open(os.path.join(base, '고객설문_응답.csv'), encoding='utf-8-sig') as f:
    S = list(csv.DictReader(f))
def col(n):
    return [float(r[n]) for r in S]
tc, ch, ex, te = (col('가격_너무싸서의심_500ml'), col('가격_싸다_500ml'), col('가격_비싸다_500ml'), col('가격_너무비싸서안삼_500ml'))
n = len(S)
def show(name, lo, hi, a, b):
    print(name)
    for p in range(lo, hi + 1, 100):
        print(p, round(a(p), 4), round(b(p), 4))
tcf = lambda p: sum(1 for v in tc if v >= p) / n
ncf = lambda p: sum(1 for v in ch if v < p) / n
chf = lambda p: sum(1 for v in ch if v >= p) / n
exf = lambda p: sum(1 for v in ex if v <= p) / n
nef = lambda p: sum(1 for v in ex if v > p) / n
tef = lambda p: sum(1 for v in te if v <= p) / n
show('PMC tooCheap vs notCheap', 10000, 10800, tcf, ncf)
show('OPP tooCheap vs tooExp', 13000, 13600, tcf, tef)
show('PME tooExp vs notExp', 19400, 20100, tef, nef)
