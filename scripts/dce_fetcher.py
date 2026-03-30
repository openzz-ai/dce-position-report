#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
大商所持仓排名日报生成器
用法: python3 dce_fetcher.py --date 20260328 [--contract c2605] [--output ./]
输出: Excel + HTML可视化 + JSON摘要(stdout)
"""
import argparse, datetime, json, os, sys, traceback
import requests
import pandas as pd
from io import StringIO

# ── 配置 ─────────────────────────────────────────
VARIETY_CN       = "玉米"
DEFAULT_CONTRACT = "c2605"
DCE_HTML   = "http://www.dce.com.cn/publicweb/quotesdata/memberDealPosiQuotes.html"
DCE_EXPORT = "http://www.dce.com.cn/publicweb/quotesdata/exportMemberDealPosiQuotesData.html"
UA = "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36"
HEADERS = {"User-Agent": UA, "Referer": "http://www.dce.com.cn/dce/channel/list/176.html",
           "Content-Type": "application/x-www-form-urlencoded"}

# ── 工具函数 ──────────────────────────────────────
def parse_date(s):
    return datetime.datetime.strptime(s, "%Y%m%d").date()

def _int(v):
    try: return int(float(v))
    except: return 0

def form_data(dt, contract):
    v = contract.rstrip("0123456789")
    return {
        "memberDealPosiQuotes.variety": v,
        "memberDealPosiQuotes.trade_type": "0",
        "year": str(dt.year), "month": str(dt.month - 1),
        "day": str(dt.day).zfill(2),
        "contract.contract_id": contract,
        "contract.variety_id": v, "contract": "",
    }

# ── 数据抓取 ──────────────────────────────────────
def fetch_export(dt, contract):
    r = requests.post(DCE_EXPORT, data=form_data(dt, contract), headers=HEADERS, timeout=30)
    ct = r.headers.get("Content-Type", "")
    if "vnd" in ct or "octet" in ct:
        p = f"/tmp/dce_{dt:%Y%m%d}.xls"
        open(p, "wb").write(r.content)
        df = pd.read_excel(p); os.remove(p); return df
    r.encoding = "utf-8"
    if "无相关" in r.text or len(r.text.strip()) < 50:
        raise ValueError("无数据")
    try:    return pd.read_csv(StringIO(r.text), sep="\t")
    except: return pd.read_csv(StringIO(r.text))

def fetch_html(dt, contract):
    r = requests.post(DCE_HTML, data=form_data(dt, contract), headers=HEADERS, timeout=30)
    r.encoding = "utf-8"
    if "无相关" in r.text or "暂无" in r.text:
        raise ValueError(f"DCE无{dt}数据(非交易日?)")
    tables = pd.read_html(StringIO(r.text), header=0)
    if not tables: raise ValueError("未解析到表格")
    names = ["成交量排名", "持买单量排名", "持卖单量排名"]
    frames = []
    for i, t in enumerate(tables[:3]):
        t = t.copy()
        if i < len(names): t["排名类型"] = names[i]
        frames.append(t)
    df = pd.concat(frames, ignore_index=True).dropna(how="all")
    return df[~df.iloc[:, 0].astype(str).str.contains("合计|总计", na=False)]

def fetch(dt, contract):
    for name, fn in [("导出接口", fetch_export), ("HTML解析", fetch_html)]:
        try:
            df = fn(dt, contract)
            print(f"  ✅ {name}成功({len(df)}行)"); return df
        except Exception as e:
            print(f"  ⚠️ {name}: {e}")
    raise RuntimeError("所有抓取方式均失败")

# ── 数据标准化 ────────────────────────────────────
def normalize(df, dt, contract):
    data = {"date": dt.strftime("%Y-%m-%d"), "contract": contract,
            "variety": VARIETY_CN, "volume": [], "long": [], "short": []}
    cols = df.columns.tolist()
    if "排名类型" not in cols:
        print(f"  ℹ️ 通用解析, 列: {cols}")
        return data
    for rtype, key, vkey in [("成交量排名","volume","volume"),
                              ("持买单量排名","long","position"),
                              ("持卖单量排名","short","position")]:
        sub = df[df["排名类型"] == rtype]
        sc = [c for c in sub.columns if c != "排名类型"]
        for _, row in sub.iterrows():
            v = [row[c] for c in sc]
            try: rank = int(v[0])
            except: continue
            member = str(v[1]) if len(v) > 1 else ""
            val = _int(v[2]) if len(v) > 2 and pd.notna(v[2]) else 0
            chg = _int(v[3]) if len(v) > 3 and pd.notna(v[3]) else 0
            data[key].append({"rank": rank, "member": member, vkey: val, "change": chg})
    return data

# ── Excel ─────────────────────────────────────────
def gen_excel(data, out):
    fn = f"{data['variety']}{data['contract']}持仓排名_{data['date'].replace('-','')}.xlsx"
    fp = os.path.join(out, fn)
    with pd.ExcelWriter(fp, engine="openpyxl") as w:
        for key, sheet, vcol in [("volume","成交量排名","成交量"),
                                  ("long","持买单量排名","持买单量"),
                                  ("short","持卖单量排名","持卖单量")]:
            if data[key]:
                df = pd.DataFrame(data[key])
                rn = {"rank":"名次","member":"会员简称","change":"增减"}
                if "volume" in df.columns: rn["volume"] = vcol
                if "position" in df.columns: rn["position"] = vcol
                df.rename(columns=rn, inplace=True)
                df.to_excel(w, sheet_name=sheet, index=False)
        # 多空对比
        ld = {r["member"]: r for r in data.get("long", [])}
        sd = {r["member"]: r for r in data.get("short", [])}
        rows = []
        for m in sorted(set(list(ld) + list(sd))):
            lp, sp = ld.get(m, {}).get("position", 0), sd.get(m, {}).get("position", 0)
            rows.append({"会员": m, "多单": lp, "多单增减": ld.get(m, {}).get("change", 0),
                         "空单": sp, "空单增减": sd.get(m, {}).get("change", 0), "净多头": lp - sp})
        if rows:
            pd.DataFrame(rows).sort_values("净多头", ascending=False).to_excel(
                w, sheet_name="多空对比", index=False)
    print(f"  📊 {fp}"); return fp

# ── HTML 可视化 ───────────────────────────────────
def gen_html(data, out):
    fp = os.path.join(out, "每日持仓报告.html")
    vj = json.dumps(data.get("volume", []), ensure_ascii=False)
    lj = json.dumps(data.get("long", []),   ensure_ascii=False)
    sj = json.dumps(data.get("short", []),  ensure_ascii=False)
    ld = {r["member"]: r for r in data.get("long", [])}
    sd = {r["member"]: r for r in data.get("short", [])}
    comp = []
    for m in sorted(set(list(ld) + list(sd)),
                    key=lambda m: ld.get(m, {}).get("position", 0) - sd.get(m, {}).get("position", 0),
                    reverse=True):
        comp.append({"member": m, "long": ld.get(m, {}).get("position", 0),
                     "short": sd.get(m, {}).get("position", 0),
                     "net": ld.get(m, {}).get("position", 0) - sd.get(m, {}).get("position", 0)})
    cj = json.dumps(comp, ensure_ascii=False)
    tl  = sum(r.get("position", 0) for r in data.get("long", []))
    ts  = sum(r.get("position", 0) for r in data.get("short", []))
    tlc = sum(r.get("change", 0) for r in data.get("long", []))
    tsc = sum(r.get("change", 0) for r in data.get("short", []))
    net, tv = tl - ts, sum(r.get("volume", 0) for r in data.get("volume", []))
    cc = lambda v: "up" if v > 0 else ("down" if v < 0 else "neutral")
    si = lambda v: f"+{v:,}" if v > 0 else f"{v:,}"

    html = f"""<!DOCTYPE html>
<html lang="zh-CN"><head><meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1.0">
<title>{data['variety']} {data['contract']} 持仓日报 {data['date']}</title>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.1/dist/chart.umd.min.js"></script>
<style>
*{{margin:0;padding:0;box-sizing:border-box}}
body{{font-family:-apple-system,BlinkMacSystemFont,'PingFang SC',sans-serif;background:#f0f2f5;color:#333}}
.hdr{{background:linear-gradient(135deg,#1a1a2e,#0f3460);color:#fff;padding:28px 36px}}
.hdr h1{{font-size:26px;margin-bottom:6px}}.hdr .sub{{font-size:13px;color:#a0b4d0}}
.kpi{{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:14px;padding:18px 36px;margin-top:-16px}}
.k{{background:#fff;border-radius:10px;padding:18px;box-shadow:0 2px 10px rgba(0,0,0,.07);text-align:center}}
.k .lb{{font-size:11px;color:#888;letter-spacing:1px;margin-bottom:4px}}
.k .vl{{font-size:26px;font-weight:700}}
.k .ch{{font-size:12px;margin-top:3px}}
.up{{color:#e74c3c}}.down{{color:#27ae60}}.neutral{{color:#888}}
.charts{{padding:16px 36px;display:grid;grid-template-columns:1fr 1fr;gap:16px}}
.cc{{background:#fff;border-radius:10px;padding:18px;box-shadow:0 2px 10px rgba(0,0,0,.07)}}
.cc.full{{grid-column:1/-1}}
.cc h3{{font-size:15px;margin-bottom:12px;border-left:4px solid #0f3460;padding-left:8px}}
.tbls{{padding:16px 36px;display:grid;grid-template-columns:1fr 1fr 1fr;gap:16px}}
.tc{{background:#fff;border-radius:10px;padding:18px;box-shadow:0 2px 10px rgba(0,0,0,.07);overflow-x:auto}}
.tc h3{{font-size:15px;margin-bottom:12px;border-left:4px solid #0f3460;padding-left:8px}}
table{{width:100%;border-collapse:collapse;font-size:12px}}
th{{background:#f8f9fa;padding:8px 10px;text-align:left;font-weight:600;border-bottom:2px solid #dee2e6}}
td{{padding:6px 10px;border-bottom:1px solid #eee}}
tr:hover td{{background:#f8f9fa}}
.ft{{text-align:center;padding:16px;color:#999;font-size:11px}}
@media(max-width:1024px){{.charts,.tbls{{grid-template-columns:1fr}}.kpi{{grid-template-columns:repeat(2,1fr)}}}}
</style></head><body>
<div class="hdr"><h1>{data['variety']} {data['contract']} 持仓日报</h1>
<div class="sub">数据日期: {data['date']} | 大连商品交易所 | 前20名会员</div></div>
<div class="kpi">
<div class="k"><div class="lb">成交量(前20)</div><div class="vl">{tv:,}</div></div>
<div class="k"><div class="lb">多头合计</div><div class="vl">{tl:,}</div><div class="ch {cc(tlc)}">{si(tlc)}</div></div>
<div class="k"><div class="lb">空头合计</div><div class="vl">{ts:,}</div><div class="ch {cc(tsc)}">{si(tsc)}</div></div>
<div class="k"><div class="lb">净多头</div><div class="vl {cc(net)}">{si(net)}</div>
<div class="ch">{'多头占优' if net>0 else '空头占优' if net<0 else '多空均衡'}</div></div>
</div>
<div class="charts">
<div class="cc full"><h3>多空持仓对比</h3><canvas id="cmp"></canvas></div>
<div class="cc"><h3>成交量排名</h3><canvas id="vol"></canvas></div>
<div class="cc"><h3>持仓增减</h3><canvas id="chg"></canvas></div>
</div>
<div class="tbls">
<div class="tc"><h3>成交量排名</h3><table id="tV"><thead><tr><th>#</th><th>会员</th><th>成交量</th><th>增减</th></tr></thead><tbody></tbody></table></div>
<div class="tc"><h3>持买单量排名</h3><table id="tL"><thead><tr><th>#</th><th>会员</th><th>持买单量</th><th>增减</th></tr></thead><tbody></tbody></table></div>
<div class="tc"><h3>持卖单量排名</h3><table id="tS"><thead><tr><th>#</th><th>会员</th><th>持卖单量</th><th>增减</th></tr></thead><tbody></tbody></table></div>
</div>
<div class="ft">自动生成 {datetime.datetime.now():%Y-%m-%d %H:%M} | 数据仅供参考</div>
<script>
const V={vj},L={lj},S={sj},C={cj};
const BL='rgba(15,52,96,.85)',RD='rgba(231,76,60,.85)',GN='rgba(39,174,96,.85)';
new Chart(document.getElementById('cmp'),{{type:'bar',data:{{labels:C.map(d=>d.member),
datasets:[{{label:'多单',data:C.map(d=>d.long),backgroundColor:RD}},
{{label:'空单',data:C.map(d=>-d.short),backgroundColor:GN}}]}},
options:{{indexAxis:'y',responsive:true,maintainAspectRatio:false,
scales:{{x:{{ticks:{{callback:v=>Math.abs(v).toLocaleString()}}}}}}}}}});
document.getElementById('cmp').parentElement.style.height=Math.max(400,C.length*28+80)+'px';
document.getElementById('cmp').style.maxHeight='none';
new Chart(document.getElementById('vol'),{{type:'bar',data:{{labels:V.map(d=>d.member),
datasets:[{{label:'成交量',data:V.map(d=>d.volume),backgroundColor:BL}}]}},
options:{{indexAxis:'y',responsive:true,plugins:{{legend:{{display:false}}}}}}}});
const lm=Object.fromEntries(L.map(d=>[d.member,d.change])),
      sm=Object.fromEntries(S.map(d=>[d.member,d.change])),
      am=[...new Set([...L.map(d=>d.member),...S.map(d=>d.member)])];
new Chart(document.getElementById('chg'),{{type:'bar',data:{{labels:am,
datasets:[{{label:'多单增减',data:am.map(m=>lm[m]||0),backgroundColor:RD}},
{{label:'空单增减',data:am.map(m=>sm[m]||0),backgroundColor:GN}}]}},
options:{{indexAxis:'y',responsive:true}}}});
function fill(id,d,vk){{const tb=document.querySelector('#'+id+' tbody');
d.forEach(r=>{{const c=r.change,cl=c>0?'up':c<0?'down':'neutral';
tb.innerHTML+=`<tr><td>${{r.rank}}</td><td>${{r.member}}</td><td>${{(r[vk]||0).toLocaleString()}}</td><td class="${{cl}}">${{(c>0?'+':'')+c.toLocaleString()}}</td></tr>`}})}}
fill('tV',V,'volume');fill('tL',L,'position');fill('tS',S,'position');
</script></body></html>"""
    open(fp, "w", encoding="utf-8").write(html)
    print(f"  📈 {fp}"); return fp

# ── 主流程 ────────────────────────────────────────
def main():
    ap = argparse.ArgumentParser(description="大商所持仓排名日报")
    ap.add_argument("--date", required=True, help="YYYYMMDD")
    ap.add_argument("--contract", default=DEFAULT_CONTRACT)
    ap.add_argument("--output", default=".")
    a = ap.parse_args()
    dt = parse_date(a.date)
    out = os.path.abspath(a.output)
    os.makedirs(out, exist_ok=True)
    print(f"{'='*50}\n  {VARIETY_CN} {a.contract} 持仓日报 | {dt}\n  输出: {out}\n{'='*50}")
    print("\n📡 抓取数据...")
    raw = fetch(dt, a.contract)
    print("🔄 标准化...")
    data = normalize(raw, dt, a.contract)
    print(f"  成交量:{len(data['volume'])}条 多单:{len(data['long'])}条 空单:{len(data['short'])}条")
    print("📊 生成Excel...")
    xp = gen_excel(data, out)
    print("📈 生成HTML...")
    hp = gen_html(data, out)
    tl = sum(r.get("position", 0) for r in data.get("long", []))
    ts = sum(r.get("position", 0) for r in data.get("short", []))
    summary = {
        "status": "success", "date": data["date"], "contract": a.contract,
        "excel": xp, "html": hp,
        "total_long": tl, "total_short": ts, "net": tl - ts,
        "long_chg": sum(r.get("change", 0) for r in data.get("long", [])),
        "short_chg": sum(r.get("change", 0) for r in data.get("short", [])),
        "top3_long":  [r["member"] for r in data.get("long", [])[:3]],
        "top3_short": [r["member"] for r in data.get("short", [])[:3]],
    }
    print(f"\n{'='*50}\n✅ 完成!")
    print(json.dumps(summary, ensure_ascii=False, indent=2))

if __name__ == "__main__":
    try: main()
    except Exception as e:
        print(f"\n❌ {e}"); traceback.print_exc(); sys.exit(1)
