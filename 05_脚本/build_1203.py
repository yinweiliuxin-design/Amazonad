import sys, os
sys.path.insert(0, "/home/claude/work")
import build_1118 as b
from build_1118 import kw, pt, sbkw, write, tos, agbid
AUTO, AUTO_AG, MAN, AI, SPEC, VIO, VIO_AG, GIFT, GIFT_AG, GIFT_ADULT = b.AUTO, b.AUTO_AG, b.MAN, b.AI, b.SPEC, b.VIO, b.VIO_AG, b.GIFT, b.GIFT_AG, b.GIFT_ADULT
NEW = {"adult violin": "214009228820911", "violin adult": "44857337183805", "adult beginner violin": "230908371073217",
       "violin for adult beginners": "205988607464590", "violin full set": "273141474031279", "violin set": "112760739790755"}
CLOSE = "176313668105615"; FSV = "156138128538792"
def levels(L):
    s = [kw(VIO, VIO_AG, b.VIO_KW, "violin", L["violin"]), tos(VIO, L["vtos"]), tos(AUTO, L["atos"]), tos(MAN, L["mtos"]),
         pt(AUTO, AUTO_AG, CLOSE, "close-match", L["close"]),
         pt(AUTO, AUTO_AG, "8384754637153", "loose-match", L["loose"]),
         pt(AUTO, AUTO_AG, "65635971890494", "substitutes", L["subs"]),
         kw(MAN, AI, FSV, "full size violin", L["fsv"]),
         kw(MAN, AI, "264460227097585", "beginners violin", L["beg"]),
         kw(MAN, AI, "62677920243743", "violin for beginners", L["vfb"]),
         kw(MAN, AI, "83813070560166", "violin starter kit", L["vsk"]),
         kw(MAN, SPEC, "35531464760178", "violin full size", L["vfs"]),
         kw(MAN, SPEC, "253970660888522", "violin outfit", L["vfs"]),
         agbid(MAN, SPEC, "规格词", L["spec"])]
    s += [kw(MAN, SPEC, kid, t, L["new"]) for t, kid in NEW.items()]
    s.append(kw(GIFT, GIFT_AG, GIFT_ADULT, "violin for adults", L["gift"], "phrase"))
    return s, [sbkw(t, L["sbfsv"] if t == "full size violin" else L["sb"]) for t in b.SB_KW]
# 11-30 levels (what is live now)
old = dict(violin=0.38, vtos=70, atos=120, mtos=60, close=0.70, loose=0.32, subs=0.34, fsv=0.58, beg=0.55, vfb=0.40, vsk=0.95,
           vfs=0.45, spec=0.55, new=0.55, gift=0.63, sb=0.80, sbfsv=0.80)
# 12-03: +15% only on entities with lifetime CPA <= £15, at least 1 order, and bid still <= £0.95 after the raise
base = dict(old, close=0.81, fsv=0.67, gift=0.72, sbfsv=0.92)
cut = {k: (v if k in ("vtos", "atos", "mtos") else round(v * 0.7 + 1e-9, 2)) for k, v in base.items()}
def changed(A, B):
    sA, bA = levels(A); sB, bB = levels(B)
    key = lambda r: (r.get("Entity"), r.get("Campaign ID"), r.get("Keyword ID"), r.get("Product Targeting ID"), r.get("Ad Group ID"), r.get("Placement"))
    oldS = {key(r): r for r in sB}; oldB = {key(r): r for r in bB}
    return [r for r in sA if r != oldS.get(key(r))], [r for r in bA if r != oldB.get(key(r))]
out = "/home/claude/out1203/"
os.makedirs(out + "out", exist_ok=True)
b.write.__globals__.update(B=out)
up, upsb = changed(base, old); back, backsb = changed(old, base)
files = {"1_1203_加量_现在上传": (up, upsb, []),
         "2_圣诞送不到那天_降价": levels(cut) + ([],),
         "3_1226_节礼日恢复": levels(base) + ([],),
         "4_备用_1210检查每单超15镑才传_回退": (back, backsb, [])}
if __name__ == "__main__":
    import shutil; shutil.rmtree(out + "out"); os.makedirs(out + "out")
    for n, (x, y, z) in files.items(): print(write(n, x, y, z))
    for r in up + upsb: print("UP ", r.get("Keyword Text") or r.get("Product Targeting Expression"), r["Bid"])
    print("cut", cut)
