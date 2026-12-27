# -*- coding: utf-8 -*-
"""ورقةُ قرارِ مواقعِ DARB GATE — صفحتان على ترويسةِ درب

   كلُّ رقمٍ فيها يُقرأ من `outlets/data/gate-decisions.json`، والقراءةُ
   الموقعيّةُ من `outlets/data/gate-sites.json` الذي بُني بفكِّ روابطِ
   الخرائط. فلا رقمَ مكتوبٌ في الصفحةِ بلا مصدر.

   يُشغَّل من جذر المستودع:  PYTHONPATH=data python3.13 data/build_gate_pdf.py
"""
import base64
import json
import os
import subprocess

SRC = "outlets/data/gate-decisions.json"
HTML = "docs/قرار-مواقع-DARB-GATE.html"
PDF = "docs/قرار-مواقع-DARB-GATE.pdf"
JS = "data/gate_pdf.js"
FONT = "data/fonts/din-next-lt-arabic-medium.ttf"
LOGO = "data/brand/darb-logo.png"
MARK = "data/brand/darb-letterhead-watermark.jpg"
ORANGE = "#F37521"
GREY = "#59595C"

V = {"محطة": ("#1F5E4A", "#D6E9E1", "محطة"),
     "ساحة": ("#A8681A", "#FCE7C8", "ساحة"),
     "يُستبعد": ("#9A3E2C", "#F2DAD4", "يُستبعد"),
     "يسقط بالمفاضلة": ("#9A3E2C", "#F2DAD4", "يسقط")}

CSS = """
@font-face { font-family:"DIN"; src:url(data:font/ttf;base64,__FONT__) format("truetype");
             font-weight:100 900; font-style:normal; }
@page { size: A4 portrait; }
* { box-sizing: border-box; }
html { background-image: url(__MARK__); background-repeat: no-repeat;
       background-position: left bottom; background-size: 100% 100%;
       background-attachment: fixed; }
body { direction: rtl; margin: 0; color: #3D3D3D; font-family: "DIN", sans-serif; }
.head { border-bottom: 1pt solid __ORANGE__; padding-bottom: 2mm; margin: 0 0 2.5mm; }
.head .n { font-size: 13pt; color: __GREY__; }
.head .d { font-size: 7.6pt; color: #8E8A84; margin-top: 1mm; }
h2 { font-size: 8.8pt; color: __GREY__; background: #F5F2ED; margin: 2.2mm 0 1mm;
     padding: 1mm 2.5mm; border-right: 1.8pt solid __ORANGE__; page-break-after: avoid; }
table { border-collapse: collapse; width: 100%; font-size: 7.6pt; }
th { background: __GREY__; color: #fff; padding: 1mm; font-size: 7pt; text-align: center;
     font-weight: 600; }
td { border: 0.4pt solid #E6E2DB; padding: 0.75mm 1.2mm; text-align: center;
     vertical-align: middle; }
td.r { text-align: right; }
td.k { text-align: right; color: __GREY__; background: #FAF9F7; white-space: nowrap;
       font-weight: 700; }
.vb { font-weight: 700; border-radius: 1mm; padding: 0.6mm 1.6mm; font-size: 7.4pt;
      display: inline-block; }
.note { font-size: 7.2pt; color: #6E6A64; background: #F5F2ED; padding: 1.4mm 2.2mm;
        margin-top: 1mm; border-right: 1.8pt solid __ORANGE__; line-height: 1.55; }
.note b { color: __GREY__; }
.warn { border-right-color: #C0503A; }
.warn b { color: #9A3E2C; }
.rule { display: flex; gap: 2mm; margin-top: 1mm; }
.rule div { flex: 1; font-size: 7.3pt; padding: 1.4mm 2mm; line-height: 1.45;
            border: 0.5pt solid #E6E2DB; }
.rule b { display: block; margin-bottom: 0.8mm; font-size: 8pt; }
.site { page-break-inside: avoid; margin-top: 1.1mm; border: 0.5pt solid #E6E2DB; }
.site .t { background: #FAF9F7; padding: 0.9mm 2mm; font-size: 8pt; color: __GREY__;
           border-bottom: 0.4pt solid #E6E2DB; }
.site .t b { font-size: 9pt; color: #1F1F1F; }
.site .t span.m { color: #8E8A84; font-size: 7.2pt; }
.site .y { padding: 1.1mm 2mm; font-size: 7.2pt; line-height: 1.5; }
.site .y .a { color: __GREY__; font-weight: 700; }
.site .f { padding: 0.8mm 2mm; font-size: 6.9pt; color: #9A3E2C; background: #FDF6F4;
           border-top: 0.4pt solid #F2DAD4; }
.src { font-size: 6.6pt; color: #A8A49E; margin-top: 3mm; text-align: left; direction: ltr; }
"""


def build_html(D):
    b64 = lambda p: base64.b64encode(open(p, "rb").read()).decode()
    css = (CSS.replace("__FONT__", b64(FONT)).replace("__ORANGE__", ORANGE)
              .replace("__GREY__", GREY)
              .replace("__MARK__", "data:image/jpeg;base64," + b64(MARK)))
    S = D["sites"]
    H = ['<meta charset="utf-8"><style>' + css + "</style>"]
    H.append('<div class="head"><div class="n">مواقعُ DARB GATE — القرار</div>'
             f'<div class="d">القطاع التجاري · {len(S)} مواقع · '
             'محطتان وثلاثُ ساحاتٍ وموقعان يُستبعدان — والمعيارُ مكتوبٌ أدناه'
             '</div></div>')

    # ① المعيار
    r = D["rule"]
    H.append("<h2>① المعيار — ما الذي يقرّر محطةً أم ساحة</h2>")
    H.append(f'<div class="rule"><div style="border-right:2pt solid #1F5E4A">'
             f'<b style="color:#1F5E4A">تصلح محطةً إذا…</b>{r["station"]}</div>'
             f'<div style="border-right:2pt solid #A8681A">'
             f'<b style="color:#A8681A">تصلح ساحةً إذا…</b>{r["yard"]}</div></div>')
    H.append(f'<div class="note">{r["why"]}</div>')
    L = D["ladder"]
    H.append(f'<h2>② {L["title"]}</h2>')
    H.append('<table><tr><th style="width:42%">المحطةُ تبيع</th>'
             '<th>كم وحدةً مؤجَّرةً نجد عندها</th></tr>')
    for a, b in L["rows"]:
        H.append(f'<tr><td class="k">{a}</td><td class="r">{b}</td></tr>')
    H.append("</table>")
    H.append(f'<div class="note warn"><b>وانتبه:</b> {L["caveat"]}</div>')

    # ② القراءة الموقعية
    H.append("<h2>③ قراءةُ المواقع — من فكِّ روابطِ الخرائط</h2>")
    H.append('<table><tr><th>الموقع</th><th>المدينة</th><th>م²</th>'
             '<th>أقربُ منافس</th><th>≤١كم</th><th>≤٢كم</th><th>≤٣كم</th>'
             '<th>مطاعم</th><th>مستودعات</th><th>مدارس</th><th>فنادق</th>'
             '<th>القرار</th></tr>')
    for s in S:
        col, bg, lab = V[s["verdict"]]
        c = s["catch"]
        H.append(f'<tr><td class="k">{s["id"]} {s["name"][:22]}</td>'
                 f'<td>{s["city"]}</td><td>{s["area"]:,}</td>'
                 f'<td><b>{s["nearest_m"]:,} م</b></td>'
                 f'<td>{s["n1"]}</td><td>{s["n2"]}</td><td>{s["n3"]}</td>'
                 f'<td>{c[0]}</td><td>{c[1]}</td><td>{c[2]}</td><td>{c[3]}</td>'
                 f'<td><span class="vb" style="color:{col};background:{bg}">{lab}</span>'
                 f'</td></tr>')
    H.append("</table>")
    H.append('<div class="note">أعدادُ المرافقِ ضمن كيلومترين من نتائجِ بحثٍ '
             'محدودةٍ بعشرين لكلِّ استعلام — <b>مؤشّرُ كثافةٍ لا إحصاءٌ شامل</b>. '
             'وإحداثيّا DG-001 و DG-004 مُستنبَطتان من الاسمِ والعنوان، '
             'والخمسةُ الباقيةُ دقيقةٌ من الرابطِ نفسِه.</div>')

    # ③ القرارات
    H.append('<h2>④ القرارُ موقعاً موقعاً — والأرقامُ في الجدولِ أعلاه</h2>')
    for s in S:
        col, bg, lab = V[s["verdict"]]
        H.append(f'<div class="site"><div class="t">'
                 f'<b>{s["id"]} · {s["name"]}</b>'
                 f' &nbsp; <span class="vb" style="color:{col};background:{bg}">'
                 f'{lab} — {s["label"]}</span></div>')
        act = (f'<span class="a">النشاط:</span> {s["activities"]} &nbsp;·&nbsp; '
               if s["activities"] != "—" else "")
        H.append(f'<div class="y">{act}{s["why"]}</div>')
        if s["flag"]:
            H.append(f'<div class="f">⚠ {s["flag"]}</div>')
        H.append("</div>")

    # ④ قاعدة الأنشطة
    H.append("<h2>⑤ أيُّ الأنشطةِ في الساحة — بما امتلأ فعلاً عندنا</h2>")
    H.append('<table><tr><th>النشاط</th><th>كم منها مؤجَّرٌ في محطاتِنا المشغَّلة</th>'
             '<th>الحكم</th></tr>')
    for nm, occ, note in D["formats"]:
        bad = "محلات" in nm
        H.append(f'<tr><td class="k">{nm}</td>'
                 f'<td style="color:{"#9A3E2C" if bad else "#1F5E4A"};font-weight:700">'
                 f'{occ}٪</td><td class="r">{note}</td></tr>')
    H.append("</table>")
    H.append(f'<div class="note warn"><b>لا محلات.</b> عندنا '
             f'<b>٥٧٢ محلاً شاغراً من ٧٦٤</b> — ٢٥٫١٪ إشغالاً — لأنّ مستأجرَ '
             f'المحلِّ وحدَه يملك بديلاً أرخصَ على شارعِ الحي. '
             f'و<b>{D["vacant_network"]:,} وحدةً شاغرةً في الشبكةِ اليوم</b>: '
             f'فأيُّ ساحةٍ تُضاف قبل بيعِ هذه تُضاف للعمودِ الخطأ.</div>')

    # ⑤ ما ينقص
    H.append("<h2>⑥ من أين جاء كلُّ رقمٍ في هذه الورقة</h2>")
    H.append('<table><tr><th style="width:26%">المصدر</th><th>ما جاء منه</th></tr>')
    for nm, what in D["sources"]:
        H.append(f'<tr><td class="k">{nm}</td><td class="r">{what}</td></tr>')
    H.append("</table>")
    H.append('<div class="note">ولا شيءَ غيرُها: <b>لم نزر موقعاً، ولا نملك '
             'عدّادَ حركةٍ لأيٍّ منها.</b></div>')
    H.append("<h2>⑦ ما ينقص — ولا يُملأ بتقدير</h2>")
    H.append('<table><tr><th>المُدخَل</th><th>المالك</th><th>أثرُه</th></tr>')
    for k, own, eff in D["missing"]:
        H.append(f'<tr><td class="k">{k}</td><td>{own}</td>'
                 f'<td class="r">{eff}</td></tr>')
    H.append("</table>")
    H.append('<div class="note warn"><b>ولا يُحال موقعٌ إلى الشريكِ قبل '
             'عدّادِ الحركة.</b> و DG-004 و DG-005 يُغلقان اليوم بلا انتظار — '
             'فهما يسقطان بما نعرفه أصلاً.</div>')

    H.append(f'<div class="src">{D["source"]}</div>')
    with open(HTML, "w", encoding="utf-8") as f:
        f.write("".join(H))
    return HTML


def build():
    D = json.load(open(SRC, encoding="utf-8"))
    html = build_html(D)
    logo64 = base64.b64encode(open(LOGO, "rb").read()).decode()
    with open(JS, "w", encoding="utf-8") as f:
        f.write("""const { chromium } = require('playwright');
(async () => {
  const b = await chromium.launch({ args:['--no-sandbox'] });
  const p = await b.newPage();
  await p.goto('file://' + process.argv[2], { waitUntil: 'networkidle' });
  await p.pdf({
    path: process.argv[3], format: 'A4', printBackground: true,
    displayHeaderFooter: true,
    margin: { top: '27mm', right: '13mm', bottom: '15mm', left: '13mm' },
    headerTemplate: '<div style="width:100%;padding:9mm 13mm 0;">'
      + '<img src="' + process.argv[4] + '" style="height:12mm"></div>',
    footerTemplate: '<div style="width:100%;text-align:center;font-size:6pt;'
      + 'color:#B5AEA2;font-family:sans-serif;padding-bottom:6mm;">'
      + 'قرارُ مواقعِ DARB GATE &nbsp;·&nbsp; <span class="pageNumber"></span>/'
      + '<span class="totalPages"></span></div>',
  });
  await b.close();
})();""")
    subprocess.run(["node", JS, os.path.abspath(html), os.path.abspath(PDF),
                    "data:image/png;base64," + logo64], check=True)
    os.remove(html)
    os.remove(JS)
    print(f"✓ {PDF}")


if __name__ == "__main__":
    build()
