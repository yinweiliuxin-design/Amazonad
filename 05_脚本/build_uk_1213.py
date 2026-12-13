import sys, os, shutil
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import build_1118 as b
from build_1118 import write
import build_1203 as p          # 12-03 levels() and the live 12-03 bid table
SUBS = "65635971890494"; SB_BEG = "20183012039583"
def levels(L):
    s, sbr = p.levels(L)
    for r in s:
        if r.get("Product Targeting ID") == SUBS: r["State"] = L["subs_state"]
    for r in sbr:
        if r.get("Keyword ID") == SB_BEG: r["State"] = L["sbbeg_state"]
    return s, sbr
old = dict(p.base, subs_state="enabled", sbbeg_state="enabled")      # what is live now (12-03 file applied)
# 12-13: CPA<£10 with >=15 clicks -> +15%; >=15 clicks and 0 orders -> pause
base = dict(old, close=0.93, violin=0.44, gift=0.83, subs_state="paused", sbbeg_state="paused")
cut = {k: (v if (k in ("vtos", "atos", "mtos") or isinstance(v, str)) else round(v * 0.7 + 1e-9, 2)) for k, v in base.items()}
revert = dict(base, close=old["close"], violin=old["violin"], gift=old["gift"])   # undo the raises only, keep pauses
key = lambda r: (r.get("Entity"), r.get("Campaign ID"), r.get("Keyword ID"), r.get("Product Targeting ID"), r.get("Ad Group ID"), r.get("Placement"))
def changed(A, B):
    sA, bA = levels(A); sB, bB = levels(B)
    oS = {key(r): r for r in sB}; oB = {key(r): r for r in bB}
    return [r for r in sA if r != oS.get(key(r))], [r for r in bA if r != oB.get(key(r))]
out = "/home/claude/out1213/"
up, upsb = changed(base, old); back, backsb = changed(revert, base)
files = {"1_1213_加量止损_现在上传": (up, upsb, []),
         "2_圣诞送不到那天_降价": levels(cut) + ([],),
         "3_1226_节礼日恢复": levels(base) + ([],),
         "4_备用_1220检查每单超15镑才传_回退": (back, backsb, [])}
if __name__ == "__main__":
    shutil.rmtree(out, ignore_errors=True); os.makedirs(out + "out")
    b.write.__globals__.update(B=out)
    for n, (x, y, z) in files.items(): print(write(n, x, y, z))
    for r in up + upsb: print("  UP ", r.get("Keyword Text") or r.get("Product Targeting Expression"), r["State"], r["Bid"])
    for r in back + backsb: print("  BACK", r.get("Keyword Text") or r.get("Product Targeting Expression"), r["State"], r["Bid"])
    print("cut", cut)
