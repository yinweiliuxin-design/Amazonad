import sys
sys.path.insert(0, "/tmp/claude-0/-home-claude/c54da192-4a1a-535e-b769-ae849e7895f0/scratchpad/work")
import build_1118 as b
from build_1118 import sp, sb, kw, pt, tos, agbid, ad, sbkw, write, STRAT, SD_H, mk
AUTO, AUTO_AG, MAN, AI, SPEC, VIO, VIO_AG, GIFT, GIFT_AG, GIFT_ADULT = b.AUTO, b.AUTO_AG, b.MAN, b.AI, b.SPEC, b.VIO, b.VIO_AG, b.GIFT, b.GIFT_AG, b.GIFT_ADULT
SD_C, SD_AG, SD_EXACT = "92054206571906", "376658876390970", "74535790350551"
NEW = {"adult violin": "214009228820911", "violin adult": "44857337183805", "adult beginner violin": "230908371073217",
       "violin for adult beginners": "205988607464590", "violin full set": "273141474031279", "violin set": "112760739790755"}
def levels(L):
    s = [kw(VIO, VIO_AG, b.VIO_KW, "violin", L["violin"]), tos(VIO, L["vtos"]), tos(AUTO, L["atos"]), tos(MAN, L["mtos"]),
         pt(AUTO, AUTO_AG, "176313668105615", "close-match", L["close"]),
         pt(AUTO, AUTO_AG, "8384754637153", "loose-match", L["loose"]),
         pt(AUTO, AUTO_AG, "65635971890494", "substitutes", L["subs"]),
         kw(MAN, AI, "156138128538792", "full size violin", L["fsv"]),
         kw(MAN, AI, "264460227097585", "beginners violin", L["beg"]),
         kw(MAN, AI, "62677920243743", "violin for beginners", L["vfb"]),
         kw(MAN, AI, "83813070560166", "violin starter kit", L["vsk"]),
         kw(MAN, SPEC, "35531464760178", "violin full size", L["vfs"]),
         kw(MAN, SPEC, "253970660888522", "violin outfit", L["vfs"]),
         agbid(MAN, SPEC, "规格词", L["spec"])]
    s += [kw(MAN, SPEC, kid, t, L["new"]) for t, kid in NEW.items()]
    s.append(kw(GIFT, GIFT_AG, GIFT_ADULT, "violin for adults", L["gift"], "phrase"))
    return s, [sbkw(t, L["sb"]) for t in b.SB_KW]
base = dict(violin=0.38, vtos=70, atos=120, mtos=60, close=0.70, loose=0.32, subs=0.34, fsv=0.58, beg=0.55, vfb=0.40, vsk=0.95, vfs=0.45, spec=0.55, new=0.55, gift=0.63, sb=0.80)
cut = {k: (v if k in ("vtos", "atos", "mtos") else round(v * 0.7 + 1e-9, 2)) for k, v in base.items()}
sA, _ = levels(base)
sA += [
    sp(**{"Entity":"Product Ad","Operation":"Create","Campaign ID":VIO,"Ad Group ID":VIO_AG,"State":"enabled","SKU":"V1-DS9X-ZY88"}),
    ad(MAN, AI, "521784471659665", "V1-DS9X-ZY88", "enabled"),
    ad(MAN, SPEC, "447505358938581", "V1-DS9X-ZY88", "enabled"),
    ad(AUTO, AUTO_AG, "558823372257993", "02-H1HJ-R28I", "enabled"),
    ad(AUTO, AUTO_AG, "320427465429012", "HEI-CSQ-4/4", "paused"),
    sp(**{"Entity":"Campaign","Operation":"Update","Campaign ID":GIFT,"Campaign Name":"SP-UK-礼品Q4","State":"enabled","Daily Budget":5,"Bidding Strategy":STRAT,"End Date":"20261231"}),
]
sdA = [mk(SD_H, "Sponsored Display", {"Entity":"Audience Targeting","Operation":"Update","Campaign ID":SD_C,"Ad Group ID":SD_AG,"Targeting ID":SD_EXACT,"State":"paused","Bid":0.40,"Targeting Expression":"views=(exact-product lookback=30)"})]
b.B = "/tmp/claude-0/-home-claude/c54da192-4a1a-535e-b769-ae849e7895f0/scratchpad/out1130/"
import os; os.makedirs(b.B + "out", exist_ok=True)
files = {
  "1_1130_断货应急_现在上传": (sA, [], sdA),
  "2_圣诞送不到那天_降价": levels(cut) + ([],),
  "3_1226_节礼日恢复": levels(base) + ([],),
}
for n, (x, y, z) in files.items():
    print(b.write.__globals__.update(B=b.B) or write(n, x, y, z))
print("cut", cut)
