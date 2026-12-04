import sys; sys.path.insert(0, "/home/claude/work")
from load import load
f = lambda x: float(x or 0)
N = load("/home/claude/data/d1202/data.xlsx"); O = load("/home/claude/data/prev/1129.xlsx")
for sh in ("商品推广搜索词报告", "品牌推广搜索词报告"):
    H = list(N[sh][0].keys()); print(sh, [h for h in H if "搜索" in h or "订单" in h or "活动名称" in h][:6])
    def key(r): return tuple(str(r.get(h)) for h in H if h in ("广告活动名称（仅供参考）", "广告活动名称", "广告组名称（仅供参考）", "关键词文本", "匹配类型", "顾客搜索词", "商品投放表达式", "拓展商品投放名称（仅供参考）"))
    old = {key(r): r for r in O[sh]}
    for r in N[sh]:
        o = old.get(key(r), {})
        do = f(r.get("订单数量") or r.get("订单")) - f(o.get("订单数量") or o.get("订单"))
        if do: print("  ORDER", key(r), do)
# serve check on current live state (file 1 changes no ads/ad groups)
SP = N["商品推广活动"]; INSTOCK = {"V1-DS9X-ZY88", "02-H1HJ-R28I"}
ec = {str(r["广告活动编号"]) for r in SP if r["实体层级"] == "广告活动" and r["状态"] == "已启用"}
for r in SP:
    if r["实体层级"] == "广告组" and r["状态"] == "已启用" and str(r["广告活动编号"]) in ec:
        ads = [a["SKU"] for a in SP if a["实体层级"] == "商品广告" and str(a["广告组编号"]) == str(r["广告组编号"]) and a["状态"] == "已启用"]
        print("  AG", r["广告活动名称（仅供参考）"], r["广告组名称"], "in-stock ads:", [s for s in ads if s in INSTOCK], "OK" if set(ads) & INSTOCK else "!! NO IN-STOCK AD")
pl = {}
for r in SP:
    if r["实体层级"] == "竞价调整":
        o = next((x for x in O["商品推广活动"] if x["实体层级"] == "竞价调整" and str(x["广告活动编号"]) == str(r["广告活动编号"]) and x["广告位"] == r["广告位"]), {})
        pl[r["广告位"]] = pl.get(r["广告位"], 0) + f(r["展示量"]) - f(o.get("展示量"))
print(pl, sum(pl.values()))
