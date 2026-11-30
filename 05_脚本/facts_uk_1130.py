import sys, collections; sys.path.insert(0, "work")
from load import load
D = load("d1129/data.xlsx"); SP = D["商品推广活动"]
f = {}
C = [d for d in SP if d["实体层级"] == "广告活动"]
tot = [sum(d[k] or 0 for d in C) for k in ("展示量", "点击量", "订单数量", "花费", "销量")]
f["SP 合计 展示/点击/订单/花费/销售"] = [round(x, 2) for x in tot]
f["SP ACOS"] = round(tot[3] / tot[4] * 100, 1); f["SP 每单"] = round(tot[3] / tot[2], 2); f["SP 转化率"] = round(tot[2] / tot[1] * 100, 1)
for d in C: f["活动 " + d["广告活动名称"]] = [d["展示量"], d["点击量"], d["订单数量"], round(d["花费"], 2), d["销量"], round(d["花费"] / d["销量"] * 100, 1) if d["销量"] else None, round(d["花费"] / d["订单数量"], 2) if d["订单数量"] else None]
pl = collections.defaultdict(lambda: [0, 0, 0, 0])
for d in SP:
    if d["实体层级"] == "竞价调整" and d.get("点击量") is not None and "企业购" not in d["广告位"]:
        p = pl[d["广告位"]]; p[0] += d["展示量"]; p[1] += d["点击量"]; p[2] += d["订单数量"]; p[3] += d["花费"]
for k, v in pl.items(): f["位置 " + k] = [v[0], v[1], v[2], round(v[3], 2), round(v[3] / v[1], 2) if v[1] else None, round(v[3] / v[2], 2) if v[2] else None]
sku = collections.defaultdict(lambda: [0, 0, 0, 0])
bycamp = collections.defaultdict(lambda: [0, 0, 0, 0])
for d in SP:
    if d["实体层级"] == "商品广告":
        for agg in (sku[(d["SKU"], d["ASIN（仅供参考）"])], bycamp[(d["SKU"], d["广告活动名称（仅供参考）"])]):
            agg[0] += d["展示量"]; agg[1] += d["点击量"]; agg[2] += d["订单数量"]; agg[3] += d["花费"]
for k, v in sku.items(): f["商品 " + " ".join(k)] = [v[0], v[1], v[2], round(v[3], 2), round(v[2] / v[1] * 100, 1) if v[1] else 0, round(v[3] / v[2], 2) if v[2] else None]
for k, v in bycamp.items():
    if k[0] in ("V1-DS9X-ZY88", "02-H1HJ-R28I") and v[1]: f["分活动 " + " ".join(k)] = [v[1], v[2], round(v[3], 2)]
def grp(name, pred):
    v = [0, 0, 0]
    for d in SP:
        if pred(d): v[0] += d["点击量"]; v[1] += d["订单数量"]; v[2] += d["花费"]
    f[name] = [v[0], v[1], round(v[2], 2), round(v[2] / v[1], 2) if v[1] else None]
grp("violin 三处合计", lambda d: d["实体层级"] == "关键词" and d["关键词文本"] == "violin" and d["匹配类型"] == "精准")
for t in ("full size violin", "beginners violin", "violin starter kit", "violin for beginners"):
    grp("关键词 " + t, lambda d, t=t: d["实体层级"] == "关键词" and d["关键词文本"] == t and d["匹配类型"] == "精准" and d["广告活动名称（仅供参考）"] == "英国广告手动")
grp("礼品 violin for adults", lambda d: str(d.get("关键词编号")) == "67157434285473")
for e in ("close-match", "loose-match", "substitutes"): grp("自动 " + e, lambda d, e=e: d["实体层级"] == "商品定向" and d["拓展商品投放编号"] == e)
grp("竞品投放活动", lambda d: d["实体层级"] == "广告活动" and d["广告活动名称"] == "SP-UK-商品投放")
grp("白色 关键词活动", lambda d: d["实体层级"] == "商品广告" and d["SKU"] == "V1-DS9X-ZY88" and d["广告活动名称（仅供参考）"] in ("SP-UK-礼品Q4", "英国广告手动", "SP-UK-词组拓展"))
grp("白色 自动+竞品投放", lambda d: d["实体层级"] == "商品广告" and d["SKU"] == "V1-DS9X-ZY88" and d["广告活动名称（仅供参考）"] in ("英国广告自动", "SP-UK-商品投放"))
grp("实木 自动", lambda d: d["实体层级"] == "商品广告" and d["SKU"] == "02-H1HJ-R28I" and d["广告活动名称（仅供参考）"] == "英国广告自动")
grp("实木 其他", lambda d: d["实体层级"] == "商品广告" and d["SKU"] == "02-H1HJ-R28I" and d["广告活动名称（仅供参考）"] != "英国广告自动")
SD = [d for d in D["展示型推广活动"] if d["实体层级"] == "广告活动"][0]; f["展示 合计"] = [SD["点击量"], SD["订单数量"], round(SD["花费"], 2)]
SB = [d for d in D["品牌推广活动"] if d["实体层级"] == "广告活动"][0]; f["品牌 合计"] = [SB["展示量"], SB["点击量"], SB["订单数量"], round(SB["花费"], 2)]
for k, v in f.items(): print(k, v)
