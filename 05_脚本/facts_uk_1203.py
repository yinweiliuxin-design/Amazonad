# Pass 2: independent recomputation of every number in the 12-03 doc + independent check of file 1 and 4
import sys, glob, openpyxl; sys.path.insert(0, "/home/claude/work")
from load import load
f = lambda x: float(x or 0)
N = load("/home/claude/data/d1202/data.xlsx"); O = load("/home/claude/data/prev/1129.xlsx")
SP, SPo = N["商品推广活动"], O["商品推广活动"]
INSTOCK = {"V1-DS9X-ZY88", "02-H1HJ-R28I"}  # white, solid wood (other colours not advertised)
def camp(D):
    return {str(r["广告活动编号"]): r for r in D["商品推广活动"] if r["实体层级"] == "广告活动"}
cN, cO = camp(N), camp(O)
print("== 1. delta per SP campaign (1202 - 1129)")
T = [0, 0, 0, 0]
for k, r in cN.items():
    o = cO.get(k, {}); d = [f(r[x]) - f(o.get(x)) for x in ("展示量", "点击量", "订单数量", "花费")]
    if any(d): print(f'   {r["广告活动名称（仅供参考）"]}: {d[0]:.0f} 展示 {d[1]:.0f} 点击 {d[2]:.0f} 单 £{d[3]:.2f}')
    T = [a + b for a, b in zip(T, d)]
print(f"   SP total {T[0]:.0f} imp {T[1]:.0f} clk {T[2]:.0f} ord £{T[3]:.2f}")
sbN = [r for r in N["品牌推广活动"] if r["实体层级"] == "广告活动"][0]; sbO = [r for r in O["品牌推广活动"] if r["实体层级"] == "广告活动"][0]
sbd = [f(sbN[x]) - f(sbO[x]) for x in ("展示量", "点击量", "订单数量", "花费")]
print(f"   SB {sbd[0]:.0f} imp {sbd[1]:.0f} clk {sbd[2]:.0f} ord £{sbd[3]:.2f}")
sdd = sum(f(r["花费"]) for r in N["展示型推广活动"] if r["实体层级"] == "广告活动") - sum(f(r["花费"]) for r in O["展示型推广活动"] if r["实体层级"] == "广告活动")
print(f"   SD spend delta £{sdd:.2f}")
ords = T[2] + sbd[2]; sp_ = T[3] + sbd[3]
print(f"   ACCOUNT recent: {ords:.0f} orders, £{sp_:.2f}, CPA £{sp_/ords:.2f}")
L = [sum(f(r[x]) for r in cO.values()) for x in ("点击量", "订单数量", "花费")]
print(f"   lifetime to 11-28 SP: {L[0]:.0f} clk {L[1]:.0f} ord £{L[2]:.2f} CPA £{L[2]/L[1]:.2f}")
print("== 2. ad-level: in-stock SKU lifetime / OOS SKU delta impressions")
agg = {}
for r in SP:
    if r["实体层级"] == "商品广告":
        o = next((x for x in SPo if x["实体层级"] == "商品广告" and str(x["广告编号"]) == str(r["广告编号"])), {})
        a = agg.setdefault((r["SKU"], "auto" if r["广告活动名称（仅供参考）"] == "英国广告自动" else ("PT" if "商品投放" in r["广告活动名称（仅供参考）"] else "kw")), [0, 0, 0, 0])
        a[0] += f(r["点击量"]); a[1] += f(r["订单数量"]); a[2] += f(r["花费"]); a[3] += f(r["展示量"]) - f(o.get("展示量"))
for k, v in sorted(agg.items()):
    print(f"   {k}: life {v[0]:.0f}c {v[1]:.0f}o £{v[2]:.2f} CPA {v[2]/v[1] if v[1] else 0:.2f} CVR {v[1]/v[0]*100 if v[0] else 0:.1f}% CPC {v[2]/v[0] if v[0] else 0:.2f} | delta imp {v[3]:.0f}")
OOS_LIFE = sum(v[1] for k, v in agg.items() if k[0] in ("HEI-CSQ-4/4", "17-EDY4-EPEG")); ALL = sum(v[1] for v in agg.values())
print(f"   OOS SKUs lifetime orders {OOS_LIFE:.0f} of {ALL:.0f}")
print("== 3. placements delta")
for r in SP:
    if r["实体层级"] == "竞价调整":
        o = next((x for x in SPo if x["实体层级"] == "竞价调整" and str(x["广告活动编号"]) == str(r["广告活动编号"]) and x["广告位"] == r["广告位"]), {})
        di = f(r["展示量"]) - f(o.get("展示量"))
        if di: print(f'   {r["广告活动名称（仅供参考）"]} {r["广告位"]}: delta {di:.0f} imp {f(r["点击量"]) - f(o.get("点击量")):.0f} clk {f(r["订单数量"]) - f(o.get("订单数量")):.0f} o | life {f(r["点击量"]):.0f}c {f(r["订单数量"]):.0f}o £{f(r["花费"]):.2f}')
print("== 4. independent selection of +15% entities")
en_c = {k for k, r in cN.items() if r["状态"] == "已启用"}
en_ag = {str(r["广告组编号"]) for r in SP if r["实体层级"] == "广告组" and r["状态"] == "已启用"}
serving_ag = {str(r["广告组编号"]) for r in SP if r["实体层级"] == "商品广告" and r["状态"] == "已启用" and r["SKU"] in INSTOCK}
exp = {}
for r in SP:
    if r["实体层级"] in ("关键词", "商品定向") and r["状态"] == "已启用" and str(r["广告活动编号"]) in en_c and str(r["广告组编号"]) in en_ag & serving_ag:
        c, o, s, bid = f(r["点击量"]), f(r["订单数量"]), f(r["花费"]), f(r["竞价"])
        if o >= 1 and s / o <= 15:
            new = round(bid * 1.15 + 1e-9, 2); okcap = new <= 0.95
            print(f'   {r.get("关键词文本") or r.get("拓展商品投放编号")}: CPA {s/o:.2f} ({c:.0f}c) bid {bid}→{new} {"OK" if okcap else "SKIP cap 0.95"}')
            if okcap: exp[str(r.get("关键词编号") or r.get("商品投放 ID"))] = (bid, new)
for r in N["品牌推广活动"]:
    if r["实体层级"] == "关键词" and r["状态"] == "已启用" and f(r["订单数量"]) >= 1 and f(r["花费"]) / f(r["订单数量"]) <= 15:
        bid = f(r["竞价"]); new = round(bid * 1.15 + 1e-9, 2)
        print(f'   SB {r["关键词文本"]}: CPA {f(r["花费"])/f(r["订单数量"]):.2f} ({f(r["点击量"]):.0f}c) bid {bid}→{new}')
        if new <= 0.95: exp[str(r["关键词编号"])] = (bid, new)
def rows(path):
    wb = openpyxl.load_workbook(path); out = {}
    for ws in wb.worksheets:
        H = [c.value for c in ws[1]]
        for row in ws.iter_rows(min_row=2, values_only=True):
            d = dict(zip(H, row)); out[d.get("Keyword ID") or d.get("Product Targeting ID")] = d
    return out
F = sorted(glob.glob("/home/claude/out1203/out/*.xlsx"))
f1, f2, f3, f4 = [rows(p) for p in F]
ok = set(f1) == set(exp) and all(abs(f1[k]["Bid"] - exp[k][1]) < 1e-9 for k in exp) and all(abs(f4[k]["Bid"] - exp[k][0]) < 1e-9 for k in exp) and set(f4) == set(exp)
ok &= all(f1[k]["State"] == "enabled" and f1[k]["Operation"] == "Update" for k in f1)
ok &= set(f2) == set(f3) and all(abs(f2[k]["Bid"] - round(f3[k]["Bid"] * 0.7 + 1e-9, 2)) < 1e-9 for k in f3 if f3[k].get("Bid") is not None)
ok &= all(abs(f3[k]["Bid"] - exp[k][1]) < 1e-9 for k in exp)
print("== FILES 1/4 match independent selection; 2 = 3 x0.7; 3 carries raises:", ok)
