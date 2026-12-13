# Pass 2: independent recomputation for 12-13 (rules re-applied from raw data; files checked against the result)
import sys, os, glob, openpyxl; sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from load import load
f = lambda x: float(x or 0)
W = load("/home/claude/data/d1213/data.xlsx")            # window ~11-27..12-10 (not lifetime)
L2 = load("/home/claude/data/d1202/data.xlsx"); L1 = load("/home/claude/data/prev/1129.xlsx")   # lifetime snapshots
M = ("点击量", "订单数量", "花费")
def tot(D):
    t = [0, 0, 0, 0]
    for sh in ("商品推广活动", "品牌推广活动", "展示型推广活动"):
        for r in D[sh]:
            if r["实体层级"] == "广告活动":
                for i, x in enumerate(("展示量",) + M): t[i] += f(r[x])
    return t
w = tot(W); d = [a - b for a, b in zip(tot(L2), tot(L1))]
print(f"window: {w[0]:.0f} imp {w[1]:.0f} clk {w[2]:.0f} ord £{w[3]:.2f} CPA £{w[3]/w[2]:.2f}")
print(f"11-29..12-02: {d[2]:.0f} ord £{d[3]:.2f}; window minus that: {w[2]-d[2]:.0f} ord £{w[3]-d[3]:.2f} CPA £{(w[3]-d[3])/(w[2]-d[2]):.2f}")
print("per campaign (window):")
for sh in ("商品推广活动", "品牌推广活动"):
    for r in W[sh]:
        if r["实体层级"] == "广告活动" and f(r["展示量"]):
            print(f'   {r.get("广告活动名称（仅供参考）") or r.get("广告活动名称")}: {f(r["展示量"]):.0f}i {f(r["点击量"]):.0f}c {f(r["订单数量"]):.0f}o £{f(r["花费"]):.2f}')
print("OOS SKUs window impressions:", sum(f(r["展示量"]) for r in W["商品推广活动"] if r["实体层级"] == "商品广告" and r["SKU"] in ("HEI-CSQ-4/4", "17-EDY4-EPEG")))
print("orders by search term (window):")
for sh in ("商品推广搜索词报告", "品牌推广搜索词报告"):
    for r in W[sh]:
        if f(r["订单数量"]): print("   ", r.get("广告活动名称（仅供参考）"), "|", r.get("关键词文本") or r.get("拓展商品投放名称（仅供参考）"), "|", r["顾客搜索词"], f(r["点击量"]), f(r["订单数量"]), f(r["花费"]))
# --- independent rule application
def idx(D, sh, ents):
    return {str(r.get("关键词编号") or r.get("商品投放 ID")): r for r in D[sh] if r["实体层级"] in ents}
SPENT = ("关键词", "商品定向")
wS, aS, bS = idx(W, "商品推广活动", SPENT), idx(L2, "商品推广活动", SPENT), idx(L1, "商品推广活动", SPENT)
wB, aB, bB = idx(W, "品牌推广活动", ("关键词",)), idx(L2, "品牌推广活动", ("关键词",)), idx(L1, "品牌推广活动", ("关键词",))
SWITCHED = {"英国广告自动", "英国广告手动", "SP-UK-主词violin"}   # serving SKU changed on 11-30 -> judge on window
camp_on = {str(r["广告活动编号"]) for r in W["商品推广活动"] if r["实体层级"] == "广告活动" and r["状态"] == "已启用"}
ag_on = {str(r["广告组编号"]) for r in W["商品推广活动"] if r["实体层级"] == "广告组" and r["状态"] == "已启用"}
def basis(k, w, a, b, name):
    W_ = [f(w[k][x]) for x in M]
    if name in SWITCHED: return W_, "window"
    return [f(a[k][x]) + W_[i] - (f(a[k][x]) - f(b[k][x])) for i, x in enumerate(M)], "lifetime est"
exp = {}
for k, r in wS.items():
    if r["状态"] != "已启用" or str(r["广告活动编号"]) not in camp_on or str(r["广告组编号"]) not in ag_on: continue
    (c, o, s), how = basis(k, wS, aS, bS, r["广告活动名称（仅供参考）"])
    bid = f(r["竞价"]); act = None
    if c >= 15 and o == 0: act = ("paused", bid)
    elif c >= 15 and s / o < 10 and round(bid * 1.15 + 1e-9, 2) <= 0.95: act = ("enabled", round(bid * 1.15 + 1e-9, 2))
    if c >= 15 or act: print(f'   SP {r.get("关键词文本") or r.get("拓展商品投放编号")}: {how} {c:.0f}c {o:.0f}o £{s:.2f} CPA {s/o if o else 0:.2f} -> {act}')
    if act: exp[k] = act
for k, r in wB.items():
    if r["状态"] != "已启用": continue
    (c, o, s), how = basis(k, wB, aB, bB, "SB")
    bid = f(r["竞价"]); act = None
    if c >= 15 and o == 0: act = ("paused", bid)
    elif c >= 15 and s / o < 10 and round(bid * 1.15 + 1e-9, 2) <= 0.95: act = ("enabled", round(bid * 1.15 + 1e-9, 2))
    print(f'   SB {r["关键词文本"]}: {how} {c:.0f}c {o:.0f}o £{s:.2f} -> {act}')
    if act: exp[k] = act
def rows(p):
    out = {}
    for ws in openpyxl.load_workbook(p).worksheets:
        H = [c.value for c in ws[1]]
        for v in ws.iter_rows(min_row=2, values_only=True):
            d_ = dict(zip(H, v)); out[d_.get("Keyword ID") or d_.get("Product Targeting ID") or ("TOS", d_["Campaign ID"]) if d_["Entity"] == "Bidding Adjustment" else (d_.get("Keyword ID") or d_.get("Product Targeting ID") or d_.get("Ad Group ID"))] = d_
    return out
F = sorted(glob.glob("/home/claude/out1213/out/*.xlsx")); f1, f2, f3, f4 = [rows(p) for p in F]
ok1 = set(f1) == set(exp) and all((f1[k]["State"], f1[k]["Bid"]) == exp[k] for k in exp)
raised = {k for k, v in exp.items() if v[0] == "enabled"}
ok4 = set(f4) == raised and all(abs(f4[k]["Bid"] - f(wS[k]["竞价"])) < 1e-9 for k in raised)
ok23 = set(f2) == set(f3) and all(f2[k]["State"] == f3[k]["State"] for k in f3 if "State" in f3[k]) and all(abs(f2[k]["Bid"] - round(f3[k]["Bid"] * 0.7 + 1e-9, 2)) < 1e-9 for k in f3 if f3[k].get("Bid") is not None)
ok3 = all((f3[k]["State"], f3[k]["Bid"]) == exp[k] for k in exp)
print("file1 == independent selection:", ok1, "| file4 reverts raises only:", ok4, "| file2 = file3 x0.7, same states:", ok23, "| file3 carries changes:", ok3)
# serve check: every enabled ad group in an enabled campaign keeps an in-stock enabled ad (file 1 touches no ads)
INSTOCK = {"V1-DS9X-ZY88", "02-H1HJ-R28I"}; SP = W["商品推广活动"]
for r in SP:
    if r["实体层级"] == "广告组" and r["状态"] == "已启用" and str(r["广告活动编号"]) in camp_on:
        ads = {a["SKU"] for a in SP if a["实体层级"] == "商品广告" and str(a["广告组编号"]) == str(r["广告组编号"]) and a["状态"] == "已启用"}
        print("   AG", r["广告组名称"], "OK" if ads & INSTOCK else "!! no in-stock ad")
