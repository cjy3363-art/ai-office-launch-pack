import csv, re, json
from pathlib import Path
ROOT = Path(__file__).resolve().parent.parent
brands = set()
for f in ["경쟁제품_가격추적.csv", "경쟁제품_리뷰.csv"]:
    with open(ROOT / "자료" / f, encoding="utf-8-sig") as fh:
        r = csv.DictReader(fh)
        for row in r:
            if "브랜드" in row:
                brands.add(row["브랜드"])
print("brands", sorted(brands))
files = [ROOT/"출시패키지/영상/자막.md", ROOT/"작업/briefing.html"]
forb = ["숙면","불면","수면","피로","다이어트","건강","0%","무카페인","제로","걱정","임산부","수유","어린이","안심","안전","최고","1위","유일","최초","최저","보다","경쟁사"]
for fp in files:
    txt = fp.read_text(encoding="utf-8")
    for b in brands:
        if b and b in txt: print(fp.name, "BRAND", b)
    for w in forb:
        for m in re.finditer(re.escape(w), txt):
            s = txt[max(0,m.start()-20):m.end()+20].replace("\n"," ")
            print(fp.name, "FORB", w, "|", s)
    if re.search(r"!{2,}|!!", txt): print(fp.name, "EXCL")
    if re.search("[\U0001F300-\U0001FAFF\u2600-\u27BF]", txt): print(fp.name, "EMOJI")
    for m in re.finditer(r"(했어|했다|이야|해요\b|거든)", txt):
        print(fp.name, "TONE", m.group(0))
# number recheck
d = {x["id"]: x["값"] for x in json.load(open(ROOT/"인계/근거숫자.json", encoding="utf-8"))["숫자"]}
chk = {"price_open_sale_mean":13084,"price_own_sale_mean":16237,"price_mall_sale_mean":14521,"price_list_mean":15820,
"rev_decaf_n":2220,"rev_c_taste_share":25.3,"rev_c_ship_share":25.5,"rev_c_price_share":21.6,"rev_c_leak_share":5.8,
"rev_c_removal_share":3.5,"rev_c_ship":567,"rev_c_taste":562,"rev_c_price":479,"rev_c_leak":129,"rev_c_removal":78,
"svy_IPP":14600,"svy_OPP":13500,"svy_PMC":10600,"svy_PME":20000,"proposed_price":14900,"svy_14900_expensive":11.7,"svy_14900_cheap":10.7}
for k,v in chk.items(): print(k, d[k], "OK" if d[k]==v else "DIFF")
fixed=33723000; slope=5695.39
print("BEP", fixed/slope, 5922-5000, slope*5000-fixed, 74500000-7956600-15972222-22094250-1320000-2295000-108000-30000000)
