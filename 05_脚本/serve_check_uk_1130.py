import sys, openpyxl, collections; sys.path.insert(0, "work")
from load import load
D = load("d1129/data.xlsx"); SP = D["商品推广活动"]
OOS = {"HEI-CSQ-4/4", "17-EDY4-EPEG"}
camp = {str(d["广告活动编号"]): (d["广告活动名称"], d["状态"]) for d in SP if d["实体层级"] == "广告活动"}
ags = {str(d["广告组编号"]): [str(d["广告活动编号"]), d["广告组名称"], d["状态"]] for d in SP if d["实体层级"] == "广告组"}
ads = {str(d["广告编号"]): [str(d["广告组编号"]), d["SKU"], d["状态"]] for d in SP if d["实体层级"] == "商品广告"}
kwc = collections.Counter(str(d["广告组编号"]) for d in SP if d["实体层级"] in ("关键词", "商品定向") and d["状态"] == "已启用")
def check(label):
    print(f"== {label}")
    for agid, (cid, name, st) in ags.items():
        if camp[cid][1] != "已启用" or st != "已启用": continue
        en = [s for (g, s, a) in ads.values() if g == agid and a == "已启用"]
        ok = [s for s in en if s not in OOS]
        print(f'{"OK " if ok else "!! "}{camp[cid][0]} / {name}: 在投广告 {en} → 有货 {ok}; 在投词/投放 {kwc[agid]}')
check("11-29 现状")
wb = openpyxl.load_workbook("out1130/out/VELLEN_UK_1_1130_断货应急_现在上传.xlsx"); ws = wb["Sponsored Products Campaigns"]
H = [c.value for c in ws[1]]
n = 0
for r in ws.iter_rows(min_row=2, values_only=True):
    d = dict(zip(H, r))
    if d["Entity"] == "Product Ad":
        st = "已启用" if d["State"] == "enabled" else "已暂停"
        if d["Operation"] == "Create": n += 1; ads[f"new{n}"] = [d["Ad Group ID"], d["SKU"], st]
        else: ads[d["Ad ID"]][2] = st
check("传完第 1 个文件后")
