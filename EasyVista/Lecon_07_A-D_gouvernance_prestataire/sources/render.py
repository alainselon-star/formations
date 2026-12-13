# -*- coding: utf-8 -*-
import html, json, os, sys, shutil, zipfile
from playwright.sync_api import sync_playwright
sys.path.insert(0, os.path.dirname(__file__))
from content import MODULES

E = html.escape
CSS = """
*{box-sizing:border-box;margin:0;padding:0}
body{width:1600px;height:900px;font-family:Carlito,Lato,Calibri,sans-serif;color:#1B2733;background:#fff;overflow:hidden}
.s{position:relative;width:1600px;height:900px;padding:56px 90px 40px}
h1{font-size:50px;color:#0F3D6E;font-weight:700;line-height:1.1;max-width:1150px}
.pill{position:absolute;right:90px;top:52px;background:#E8F1FA;color:#0067B8;font-weight:700;font-size:24px;padding:14px 32px;border-radius:40px}
.body{margin-top:44px}
.band{position:absolute;left:90px;right:90px;bottom:48px;background:#FFF6DD;border-left:8px solid #F2A900;padding:18px 26px;font-size:27px;line-height:1.3}
/* title */
.title{background:#0F3D6E;color:#fff;padding:0 110px;display:flex;flex-direction:column;justify-content:center}
.title h1{color:#fff;font-size:76px;max-width:1400px}
.title .sub{font-style:italic;font-size:36px;margin-top:30px;opacity:.95}
.title .foot{position:absolute;left:110px;bottom:70px;font-size:22px;opacity:.75}
.final{background:#0F3D6E;color:#fff;padding:120px 110px}
.final h1{color:#fff;font-size:68px}
.final .sub{font-size:34px;margin-top:34px;max-width:1300px;line-height:1.35;opacity:.95}
/* dialogue */
.q{border-left:8px solid #F2A900;padding:6px 0 6px 34px;margin-bottom:46px}
.q p{font-style:italic;font-size:38px;line-height:1.35}
.q .who{font-size:24px;color:#5B6B7D;margin-top:14px}
.q.h{border-color:#0067B8}
/* bullets */
ul.b{list-style:none}
ul.b li{font-size:36px;line-height:1.3;padding:18px 0 18px 54px;position:relative;border-bottom:1px solid #E3E8EE}
ul.b li:before{content:"";position:absolute;left:8px;top:32px;width:18px;height:18px;border-radius:50%;background:#0067B8}
/* table */
table{width:100%;border-collapse:collapse;font-size:27px}
th{background:#0067B8;color:#fff;text-align:left;padding:16px 20px;font-size:25px}
td{padding:18px 20px;border:1px solid #D5DDE5;line-height:1.25;vertical-align:middle}
td.f{color:#0F3D6E;font-weight:700}
table.sm{font-size:23px} table.sm td{padding:9px 18px} table.sm th{padding:11px 18px;font-size:22px}
/* rows */
.row{display:flex;margin-bottom:22px;border-radius:12px;overflow:hidden;background:#F3F5F7;min-height:112px}
.row .l{width:400px;flex:none;color:#fff;font-weight:700;font-size:32px;padding:0 34px;display:flex;align-items:center;line-height:1.15}
.row .r{padding:18px 34px;display:flex;flex-direction:column;justify-content:center}
.row .m{font-size:30px}
.row .x{font-size:25px;font-style:italic;color:#5B6B7D;margin-top:6px}
/* cards */
.cards{display:flex;gap:40px}
.card{flex:1;border-radius:14px;overflow:hidden;background:#F3F5F7}
.card .h{color:#fff;font-weight:700;font-size:31px;padding:22px 30px}
.card ul{list-style:none;padding:16px 30px 20px}
.card li{font-size:28px;line-height:1.3;padding:11px 0 11px 34px;position:relative}
.card li:before{content:"›";position:absolute;left:4px;top:7px;color:#0067B8;font-weight:700;font-size:32px}
.c4{display:grid;grid-template-columns:1fr 1fr;gap:30px}
.c4 div.k{background:#F3F5F7;border-radius:14px;padding:28px 32px;border-top:8px solid #C0392B;min-height:230px}
.c4 .t{font-size:33px;font-weight:700;color:#0F3D6E}
.c4 .d{font-size:28px;margin-top:14px;line-height:1.3}
/* verbs */
.verbs{display:flex;gap:22px}
.verbs div{flex:1;color:#fff;font-size:36px;font-weight:700;text-align:center;padding:34px 10px;border-radius:14px}
.facts{margin-top:40px}
.facts div{display:flex;font-size:29px;padding:16px 0;border-bottom:1px solid #E3E8EE}
.facts b{width:190px;flex:none;color:#0067B8}
/* flow */
.flow{display:flex;align-items:stretch;gap:0}
.st{flex:1;background:#F3F5F7;border-radius:14px;padding:30px 30px;position:relative}
.st .n{width:62px;height:62px;border-radius:50%;background:#0067B8;color:#fff;font-weight:700;font-size:34px;display:flex;align-items:center;justify-content:center}
.st .t{font-size:34px;font-weight:700;color:#0F3D6E;margin-top:20px}
.st .d{font-size:27px;margin-top:12px;line-height:1.3}
.arr{width:70px;flex:none;display:flex;align-items:center;justify-content:center;font-size:50px;color:#F2A900;font-weight:700}
.f6{display:flex;align-items:center;margin-top:10px}
.f6 .c{background:#0067B8;color:#fff;font-size:30px;font-weight:700;padding:30px 10px;border-radius:12px;flex:1;text-align:center}
.f6 .c.last{background:#1E7B3A}
.f6 .a{width:44px;text-align:center;color:#F2A900;font-size:40px;font-weight:700;flex:none}
.txt{font-size:33px;line-height:1.4;margin-top:60px;max-width:1350px}
.chips{display:flex;flex-wrap:wrap;gap:24px}
.chips span{background:#E8F1FA;color:#0F3D6E;font-size:34px;font-weight:700;padding:26px 38px;border-radius:14px;border-left:8px solid #0067B8}
.side{margin-top:34px;font-size:30px;color:#5B6B7D}
.side span{display:inline-block;background:#F3F5F7;border:2px dashed #8A9AAB;padding:16px 30px;border-radius:12px;color:#1B2733;font-weight:700;margin-left:14px}
.ba{display:flex;gap:40px}
.ba .col{flex:1;border-radius:14px;padding:26px 34px}
.ba .col.b{background:#FBECEA;border-top:8px solid #C0392B}
.ba .col.a{background:#E6F4EA;border-top:8px solid #1E7B3A}
.ba h3{font-size:34px;margin-bottom:12px}
.ba li{font-size:28px;line-height:1.3;padding:9px 0;list-style:none}
"""
ROWCOL = ["#0F3D6E", "#0067B8", "#5B6B7D", "#8A9AAB", "#A7B4C2"]

def head(s):
    return f'<h1>{E(s["title"])}</h1>' + (f'<div class="pill">{E(s["pill"])}</div>' if s.get("pill") else "")

def band(s):
    return f'<div class="band">{E(s["band"])}</div>' if s.get("band") else ""

def slide_html(s):
    t = s["type"]
    if t == "title":
        return f'<div class="s title"><h1>{E(s["title"])}</h1><div class="sub">{E(s["sub"])}</div><div class="foot">{E(s["foot"])}</div></div>'
    if t == "final":
        return f'<div class="s final"><h1>{E(s["title"])}</h1><div class="sub">{E(s["sub"])}</div></div>'
    b = ""
    if t == "dialogue":
        b = "".join(f'<div class="q{" h" if i % 2 else ""}"><p>« {E(q)} »</p><div class="who">{E(w)}</div></div>' for i, (q, w) in enumerate(s["quotes"]))
    elif t == "bullets":
        b = '<ul class="b">' + "".join(f"<li>{E(i)}</li>" for i in s["items"]) + "</ul>"
    elif t == "table":
        cls = ' class="sm"' if s.get("small") else ""
        cols = "".join(f'<col style="width:{w}%">' for w in s["widths"])
        th = "".join(f"<th>{E(h)}</th>" for h in s["head"])
        rows = ""
        for r in s["rows"]:
            rows += "<tr>" + "".join(f'<td{" class=f" if (j == 0 and not s.get("nofirst")) else ""}>{E(c)}</td>' for j, c in enumerate(r)) + "</tr>"
        b = f"<table{cls}><colgroup>{cols}</colgroup><tr>{th}</tr>{rows}</table>"
    elif t == "rows":
        b = "".join(f'<div class="row"><div class="l" style="background:{ROWCOL[i]}">{E(l)}</div><div class="r"><div class="m">{E(m)}</div><div class="x">{E(x)}</div></div></div>' for i, (l, m, x) in enumerate(s["rows"]))
    elif t == "cards":
        b = '<div class="cards">' + "".join(f'<div class="card"><div class="h" style="background:{c}">{E(h)}</div><ul>' + "".join(f"<li>{E(i)}</li>" for i in items) + "</ul></div>" for h, items, c in s["cards"]) + "</div>"
    elif t == "cards4":
        b = '<div class="c4">' + "".join(f'<div class="k"><div class="t">{E(a)}</div><div class="d">{E(d)}</div></div>' for a, d in s["cards"]) + "</div>"
    elif t == "verbs":
        b = '<div class="verbs">' + "".join(f'<div style="background:{s["color"]}">{E(v)}</div>' for v in s["verbs"]) + '</div><div class="facts">' + "".join(f"<div><b>{E(k)}</b><span>{E(v)}</span></div>" for k, v in s["facts"]) + "</div>"
    elif t == "flow":
        parts = []
        for i, (n, ti, d) in enumerate(s["steps"]):
            if i: parts.append('<div class="arr">→</div>')
            parts.append(f'<div class="st"><div class="n">{E(n)}</div><div class="t">{E(ti)}</div><div class="d">{E(d)}</div></div>')
        b = '<div class="flow">' + "".join(parts) + "</div>"
    elif t == "flow6":
        parts = []
        for i, st in enumerate(s["steps"]):
            if i: parts.append('<div class="a">→</div>')
            parts.append(f'<div class="c{" last" if i == len(s["steps"]) - 1 else ""}">{E(st)}</div>')
        b = '<div class="f6">' + "".join(parts) + f'</div><div class="txt">{E(s["text"])}</div>'
    elif t == "status":
        parts = []
        for i, st in enumerate(s["steps"]):
            if i: parts.append('<div class="a">→</div>')
            parts.append(f'<div class="c{" last" if i == len(s["steps"]) - 1 else ""}">{E(st)}</div>')
        b = '<div class="f6">' + "".join(parts) + f'</div><div class="side">À tout moment : <span>{E(s["side"])}</span></div>'
    elif t == "chips":
        b = '<div class="chips">' + "".join(f"<span>{E(c)}</span>" for c in s["chips"]) + "</div>"
    elif t == "beforeafter":
        (bt, bl), (at, al) = s["before"], s["after"]
        b = f'<div class="ba"><div class="col b"><h3>{E(bt)}</h3><ul>' + "".join(f"<li>{E(i)}</li>" for i in bl) + f'</ul></div><div class="col a"><h3>{E(at)}</h3><ul>' + "".join(f"<li>{E(i)}</li>" for i in al) + "</ul></div></div>"
    else:
        raise ValueError(t)
    return f'<div class="s">{head(s)}<div class="body">{b}</div>{band(s)}</div>'

def nb(t):
    for a,b in ((' »','\u00a0»'),('« ','«\u00a0'),(' ?','\u00a0?'),(' !','\u00a0!'),(' :','\u00a0:'),(' %','\u00a0%'),(' ;','\u00a0;')):
        t=t.replace(a,b)
    return t

def page(inner):
    inner = nb(inner)
    return f'<!doctype html><html><head><meta charset="utf-8"><style>{CSS}</style></head><body>{inner}</body></html>'

def lines_json(lines):
    out = []
    for l in lines:
        d = {"who": l[0], "text": l[1], "say": l[2] if len(l) > 2 else l[1]}
        out.append(d)
    return out

MANIFEST = """<?xml version="1.0" encoding="UTF-8"?>
<manifest identifier="{ident}" version="1.0"
 xmlns="http://www.imsproject.org/xsd/imscp_rootv1p1p2"
 xmlns:adlcp="http://www.adlnet.org/xsd/adlcp_rootv1p2"
 xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
 xsi:schemaLocation="http://www.imsproject.org/xsd/imscp_rootv1p1p2 imscp_rootv1p1p2.xsd http://www.imsglobal.org/xsd/imsmd_rootv1p2p1 imsmd_rootv1p2p1.xsd http://www.adlnet.org/xsd/adlcp_rootv1p2 adlcp_rootv1p2.xsd">
 <metadata><schema>ADL SCORM</schema><schemaversion>1.2</schemaversion></metadata>
 <organizations default="ORG1">
  <organization identifier="ORG1">
   <title>{title}</title>
   <item identifier="ITEM1" identifierref="RES1"><title>{title}</title></item>
  </organization>
 </organizations>
 <resources>
  <resource identifier="RES1" type="webcontent" adlcp:scormtype="sco" href="index.html">
{files}
  </resource>
 </resources>
</manifest>
"""

def build(atelier_urls=None, only=None):
    atelier_urls = atelier_urls or {}
    player = open(os.path.join(os.path.dirname(__file__), "player.html"), encoding="utf-8").read()
    out = os.path.join(os.path.dirname(__file__), "out"); os.makedirs(out, exist_ok=True)
    with sync_playwright() as p:
        br = p.chromium.launch(); pg = br.new_page(viewport={"width": 1600, "height": 900})
        for m in MODULES:
            if only and m["code"] not in only: continue
            d = os.path.join(out, m["slug"]); shutil.rmtree(d, ignore_errors=True); os.makedirs(d + "/slides")
            slides = []
            for i, s in enumerate(m["slides"]):
                pg.set_content(page(slide_html(s))); pg.wait_for_timeout(80)
                # contrôle de débordement
                over = pg.evaluate("()=>{const s=document.querySelector('.s');const b=document.querySelector('.band');const bd=document.querySelector('.body');let r=[];if(bd){const bb=bd.getBoundingClientRect();if(bb.bottom>(b?b.getBoundingClientRect().top-10:880))r.push('body '+Math.round(bb.bottom));}return r.join(',')}")
                if over: print("  ! débordement", m["code"], i + 1, over)
                fn = f"slides/s-{i+1:02d}.png"; pg.screenshot(path=os.path.join(d, fn))
                slides.append({"img": fn, "title": s["title"], "lines": lines_json(s["lines"])})
            qs = [{"q": q["q"], "opts": [{"t": t, "ok": ok, "fb": fb} for t, ok, fb in q["opts"]]} for q in m["questions"]]
            data = {"title": m["title"], "slides": slides, "quizAfter": m["quizAfter"], "questions": qs, "pass": m["pass"],
                    "review": m["review"], "reviewFrom": m["reviewFrom"],
                    "atelier": atelier_urls.get(m["code"], "https://moodle.178-32-39-98.sslip.io/course/view.php?id=15"),
                    "names": m["names"]}
            open(os.path.join(d, "data.js"), "w", encoding="utf-8").write("window.LESSON=" + json.dumps(data, ensure_ascii=False) + ";")
            open(os.path.join(d, "index.html"), "w", encoding="utf-8").write(player.replace("__BTN__", E(m["final_btn"])))
            files = ["index.html", "data.js"] + [s["img"] for s in slides]
            open(os.path.join(d, "imsmanifest.xml"), "w", encoding="utf-8").write(MANIFEST.format(
                ident="VALDOR_" + m["code"], title=E(m["short"]), files="\n".join(f'   <file href="{f}"/>' for f in files)))
            z = os.path.join(out, m["slug"] + ".zip")
            with zipfile.ZipFile(z, "w", zipfile.ZIP_DEFLATED) as zf:
                for f in ["imsmanifest.xml"] + files: zf.write(os.path.join(d, f), f)
            print(m["code"], len(slides), "diapos,", os.path.getsize(z) // 1024, "Ko")
        br.close()

if __name__ == "__main__":
    urls = json.load(open(sys.argv[1])) if len(sys.argv) > 1 else {}
    build(urls)
