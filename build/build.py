# -*- coding: utf-8 -*-
import pandas as pd, html, json, os

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, 'data', 'Car_Sales_Data_Dashboard_FIXED.xlsx')
OUT = os.path.join(ROOT, 'build', 'car.html')
df = pd.read_excel(SRC, sheet_name='Car Data', header=1, nrows=1000)
S = df[df.Status=='Sold']
N = len(df)

def money(v): return "${:,.0f}".format(v)
def m2(v): return "${:,.2f}M".format(v/1e6)

# ---- derived facts, computed once ----
F = {}
F['rows']=N
F['sold']=int((df.Status=='Sold').sum())
F['avail']=int((df.Status=='Available').sum())
F['res']=int((df.Status=='Reserved').sum())
F['serv']=int((df.Status=='In Service').sum())
F['rev']=int(S['Price ($)'].sum())
F['cost_sold']=int(S['Cost ($)'].sum())
F['profit']=int(S['Profit ($)'].sum())
F['cost_all']=int(df['Cost ($)'].sum())
F['list_all']=int(df['Price ($)'].sum())
F['unsold_cost']=int(df.loc[df.Status!='Sold','Cost ($)'].sum())
F['unsold_list']=int(df.loc[df.Status!='Sold','Price ($)'].sum())
F['margin']=F['profit']/F['rev']*100
F['avg_price']=F['rev']/F['sold']
F['avg_profit']=F['profit']/F['sold']
F['sellthru']=F['sold']/N*100
F['brands']=df['Brand'].nunique(); F['models']=df['Model'].nunique(); F['dealers']=df['Dealer'].nunique()
F['countries']=df['Country'].nunique(); F['colours']=df['Color'].nunique(); F['cats']=df['Category'].nunique()
F['regions']=df['Region'].nunique()
F['rating']=df['Rating'].mean()
F['dup_ids']=int(df['ID'].duplicated().sum())
F['blank_svc']=int(df['Service History'].isna().sum())
F['ev_fuel']=int((df['Fuel Type']=='Electric').sum())
F['ev_cat']=int((df['Category']=='Electric').sum())
F['ev_split']=int(((df['Fuel Type']=='Electric')&(df['Category']!='Electric')).sum())
F['engine0']=int((df['Engine (L)']==0).sum())

def agg(col, by='n'):
    g=df.groupby(col).agg(n=('ID','size'),
        sold=('Status',lambda s:(s=='Sold').sum()),
        rev=('Price ($)',lambda s: s[df.loc[s.index,'Status']=='Sold'].sum()),
        profit=('Profit ($)','sum'))
    g['st']=(g.sold/g.n*100)
    return g.sort_values(by,ascending=False)

brand=agg('Brand'); cat=agg('Category'); country=agg('Country'); dealer=agg('Dealer')
month=pd.DataFrame({'sold':S.groupby('Sale Month').size()}).reindex(
    ['January','February','March','April','May','June','July','August','September','October','November','December']).fillna(0).astype(int)
year=df.groupby('Year').agg(n=('ID','size'),sold=('Status',lambda s:(s=='Sold').sum()))
col=agg('Color'); fuel=agg('Fuel Type'); trans=agg('Transmission')

def rows_html(g, first, label, extra=None, numfmt=None):
    out=[]
    for i,(k,r) in enumerate(g.iterrows(),1):
        cells=[f'<td class="n">{i}</td>',f'<td class="k">{html.escape(str(k))}</td>',
               f'<td class="n">{int(r.n):,}</td>',f'<td class="n">{int(r.sold):,}</td>',
               f'<td class="n">{r.st:.1f}%</td>',f'<td class="n">{money(r.profit)}</td>']
        if extra: cells.append(extra(r))
        out.append('<tr>'+''.join(cells)+'</tr>')
    return '\n'.join(out)

CSS = r"""
@page { size: 210mm 297mm; margin: 0; }
* { box-sizing: border-box; }
html,body { margin:0; padding:0; }
body { font-family: Carlito, Calibri, 'DejaVu Sans', sans-serif; color:#15181c; font-size:9.2pt; line-height:1.48; -webkit-font-smoothing:antialiased; }
.page { position:relative; width:210mm; height:297mm; padding:19mm 17mm 15mm 17mm; page-break-after:always; overflow:hidden; background:#fff; }
.page:last-child { page-break-after:auto; }
.hdr { position:absolute; top:9mm; left:17mm; right:17mm; display:flex; justify-content:space-between; align-items:baseline;
       font-size:6.6pt; letter-spacing:.14em; text-transform:uppercase; color:#16794f; border-bottom:.5pt solid #e2e6e4; padding-bottom:2.2mm; }
.hdr .code { color:#9aa3a0; letter-spacing:.1em; }
.ftr { position:absolute; bottom:8mm; left:17mm; right:17mm; display:flex; justify-content:space-between;
       font-size:6.6pt; color:#9aa3a0; border-top:.5pt solid #eceeed; padding-top:2mm; }
.eyebrow { font-size:6.8pt; letter-spacing:.16em; text-transform:uppercase; color:#16794f; font-weight:700; margin:0 0 2mm 0; }
h1 { font-size:25pt; line-height:1.06; font-weight:700; margin:0 0 3.4mm 0; letter-spacing:-.015em; }
.deck { font-size:10.2pt; color:#5d6663; margin:0 0 6.5mm 0; line-height:1.42; max-width:158mm; }
h2 { font-size:11.6pt; font-weight:700; margin:5.6mm 0 2.2mm 0; letter-spacing:-.005em; }
h3 { font-size:9.4pt; font-weight:700; margin:4mm 0 1.4mm 0; }
p { margin:0 0 2.6mm 0; }
ul { margin:0 0 2.6mm 0; padding-left:4.4mm; }
li { margin:0 0 1.2mm 0; }
.small { font-size:8pt; color:#5d6663; }
.mono, .src { font-family:'DejaVu Sans Mono', monospace; }
table { width:100%; border-collapse:collapse; margin:1.5mm 0 3mm 0; font-size:7.9pt; }
th { background:#15181c; color:#fff; font-weight:700; text-align:left; padding:1.7mm 2mm; font-size:6.9pt;
     letter-spacing:.06em; text-transform:uppercase; }
td { padding:1.5mm 2mm; border-bottom:.4pt solid #e8eae9; vertical-align:top; }
tr:nth-child(even) td { background:#fafbfa; }
td.n, th.n { text-align:right; font-variant-numeric:tabular-nums; }
td.k { font-weight:700; }
table.tight td, table.tight th { padding:1.1mm 1.6mm; font-size:7.5pt; }
table.fi { table-layout:fixed; font-size:__FIF__pt; }
table.fi td, table.fi th { padding:.85mm 1.5mm; }
table.fi td.mono { word-break:break-all; overflow-wrap:anywhere; }
.kpis { display:flex; gap:3mm; margin:0 0 5mm 0; }
.kpi { flex:1; border-top:2.2pt solid #16794f; background:#f7f9f8; padding:2.6mm 2.8mm 2.4mm; }
.kpi .v { font-size:15pt; font-weight:700; letter-spacing:-.02em; }
.kpi .l { font-size:6.4pt; letter-spacing:.12em; text-transform:uppercase; color:#5d6663; margin-top:.8mm; }
.kpi .s { font-size:6.6pt; color:#8b9491; margin-top:.6mm; }
.callout { border-left:2.6pt solid #d99b34; background:#fdf7ec; padding:3mm 4mm; margin:3.5mm 0; font-size:8.4pt; }
.callout.green { border-color:#16794f; background:#f1f7f4; }
.callout b { font-weight:700; }
figure { margin:3.4mm 0 3mm 0; }
figure img { width:100%; display:block; border:.5pt solid #d7dbd9; }
figcaption { font-size:7.6pt; color:#3d4543; margin-top:1.8mm; line-height:1.4; }
.src { font-size:6.5pt; color:#8b9491; margin-top:.9mm; display:block; }
.two { display:flex; gap:7mm; }
.two > div { flex:1; }
.inshort { position:absolute; left:17mm; right:17mm; bottom:15mm; border-top:.9pt solid #16794f; padding-top:2.4mm;
           font-size:8.6pt; color:#15181c; }
.inshort span { display:block; font-size:6.4pt; letter-spacing:.16em; text-transform:uppercase; color:#16794f; margin-bottom:1.2mm; }
.divider { position:absolute; inset:0; background:#15181c; color:#fff; padding:0; }
.divider .inner { position:absolute; left:17mm; right:17mm; bottom:38mm; }
.divider .num { font-size:66pt; font-weight:700; color:#16794f; line-height:.9; }
.divider h1 { color:#fff; font-size:30pt; margin-top:4mm; }
.divider .deck { color:#a8b0ad; max-width:140mm; }
.divider .top { position:absolute; top:19mm; left:17mm; right:17mm; font-size:6.8pt; letter-spacing:.16em;
                text-transform:uppercase; color:#7e8783; display:flex; justify-content:space-between; }
.cover { position:absolute; inset:0; background:#fff; }
.cover .band { position:absolute; left:0; right:0; top:0; height:196mm; background:#f2f5f3; border-bottom:2.6pt solid #16794f; }
.cover .wrap { position:absolute; left:17mm; right:17mm; top:24mm; }
.cover .code { font-size:7pt; letter-spacing:.16em; text-transform:uppercase; color:#16794f; }
.cover h1 { font-size:44pt; line-height:.98; margin:14mm 0 0 0; letter-spacing:-.03em; }
.cover .sub { font-size:19pt; font-weight:700; color:#16794f; margin-top:5mm; letter-spacing:-.01em; }
.cover .blurb { font-size:10.4pt; color:#3d4543; margin-top:6mm; max-width:150mm; line-height:1.45; }
.cover .meta { position:absolute; left:17mm; right:17mm; top:150mm; display:flex; gap:12mm; font-size:7.4pt; }
.cover .meta div span { display:block; font-size:6.4pt; letter-spacing:.12em; text-transform:uppercase; color:#8b9491; margin-bottom:1mm; }
.cover .meta div b { font-size:8.6pt; font-weight:700; }
.cover .figs { position:absolute; left:17mm; right:17mm; top:212mm; display:flex; gap:8mm; }
.cover .figs div { flex:1; }
.cover .figs .v { font-size:21pt; font-weight:700; letter-spacing:-.02em; }
.cover .figs .l { font-size:6.4pt; letter-spacing:.12em; text-transform:uppercase; color:#5d6663; margin-top:1.2mm; }
.cover .foot { position:absolute; left:17mm; right:17mm; bottom:12mm; font-size:6.8pt; color:#8b9491; display:flex; justify-content:space-between; }
.toc { font-size:__TOCF__pt; }
.toc2 { display:grid; grid-template-columns:1fr 1fr; gap:0 9mm; align-items:start; }
.toc2 .col { min-width:0; }
.readguide { display:grid; grid-template-columns:repeat(3,1fr); gap:6mm; margin-top:8mm; border-top:1pt solid #dfe3e1; padding-top:4.5mm; font-size:7.5pt; line-height:1.5; color:#3d4543; }
.readguide b { color:#15181c; }
.leftout { margin-top:7mm; border-top:1pt solid #dfe3e1; padding-top:3.5mm; font-size:7.6pt; line-height:1.5; color:#3d4543; }
.leftout b { color:#15181c; }
.toc .grp { font-size:6.6pt; letter-spacing:.16em; text-transform:uppercase; color:#16794f; font-weight:700;
            margin:3mm 0 1.2mm 0; border-bottom:.5pt solid #e2e6e4; padding-bottom:1.2mm; }
.toc .row { display:flex; justify-content:space-between; padding:__TOCP__mm 0; border-bottom:.3pt dotted #dfe3e1; }
.toc .row .pg { color:#8b9491; font-variant-numeric:tabular-nums; }
.cols2 { column-count:2; column-gap:8mm; }
.cols2 p, .cols2 li { break-inside:avoid; }
.idx { font-size:6.9pt; line-height:1.38; column-count:2; column-gap:7mm; font-family:'DejaVu Sans Mono', monospace; }
.idx b { font-family:Carlito, Calibri, sans-serif; font-size:7.6pt; }
.badge { display:inline-block; font-size:6.3pt; letter-spacing:.08em; text-transform:uppercase; padding:.6mm 1.6mm;
         border:.5pt solid #16794f; color:#16794f; font-weight:700; margin-right:2mm; }
.badge.warn { border-color:#c0392b; color:#c0392b; }
.q { font-size:8.4pt; color:#3d4543; }
"""

def page(inner, eyebrow='', code='CIS-AD-01', foot='Car Inventory & Sales', pageno=None, hdr_right=None, cls=''):
    right = hdr_right if hdr_right is not None else code
    h = f'<div class="hdr"><div>Car Inventory &amp; Sales · Analysis &amp; Design</div><div class="code">{right}</div></div>' if eyebrow else ''
    f = f'<div class="ftr"><div>Adham Reda · Car Inventory &amp; Sales</div><div>Page {pageno} of {TOTAL}</div></div>' if pageno else ''
    return f'<div class="page {cls}">{h}{inner}{f}</div>'

PAGES = []   # (eyebrow, inner html)
def add(eyebrow, inner): PAGES.append((eyebrow, inner))

# ---------------------------------------------------------------- 1 COVER
cover = f"""
<div class="page" style="padding:0"><div class="cover">
  <div class="band"></div>
  <div class="wrap">
    <div class="code">Document CIS-AD-01 · Version 1.0</div>
    <h1>Analysis &amp; Design<br>Document</h1>
    <div class="sub">Car Inventory &amp; Sales</div>
    <div class="blurb">One Excel workbook holding 1,000 vehicle records, six sheets and 36 charts, and the
    decisions behind every one of them. This document records what the workbook computes, how each figure
    was checked, and where the workbook would break.</div>
  </div>
  <div class="meta">
    <div><span>Owner</span><b>Adham Reda</b></div>
    <div><span>Date</span><b>9 December 2026</b></div>
    <div><span>Workbook</span><b>6 sheets, 36 charts</b></div>
    <div><span>Data</span><b>1,000 vehicles, model years 2019-2025</b></div>
  </div>
  <div class="figs">
    <div><div class="v">1,000</div><div class="l">Vehicles recorded</div></div>
    <div><div class="v">575</div><div class="l">Sold, 57.5% of stock</div></div>
    <div><div class="v">$27.37M</div><div class="l">Revenue on sold units</div></div>
    <div><div class="v">$9.13M</div><div class="l">Realised profit</div></div>
  </div>
  <div class="foot"><div>Analysis and design of the Car Inventory &amp; Sales workbook</div><div>Adham Reda</div></div>
</div></div>"""
PAGES.append(('', cover))

# ---------------------------------------------------------------- 2 DOCUMENT CONTROL
add('Front matter', f"""
<div class="eyebrow">Front matter</div>
<h1>Document control</h1>
<p class="deck">What this document is, what it was built from, and how its figures were checked.</p>
<table>
<tr><th style="width:34%">Field</th><th>Value</th></tr>
<tr><td class="k">Document code</td><td>CIS-AD-01</td></tr>
<tr><td class="k">Version</td><td>1.0, first issue</td></tr>
<tr><td class="k">Date</td><td>9 December 2026</td></tr>
<tr><td class="k">Owner</td><td>Adham Reda</td></tr>
<tr><td class="k">Project</td><td>Car Inventory &amp; Sales: an Excel dashboard over 1,000 vehicle records, built with worksheet formulas, dynamic arrays, a PivotTable and 36 charts</td></tr>
<tr><td class="k">Scope of this document</td><td>Analysis, data design, calculation design, page design, reconciliation, validation, risks</td></tr>
<tr><td class="k">Status</td><td>Final, issued with the workbook</td></tr>
<tr><td class="k">Workbook</td><td>Car_Sales_Data_Dashboard_FIXED.xlsx, six sheets, 1,097,671 bytes</td></tr>
</table>

<h2>Source material read for this document</h2>
<table>
<tr><th style="width:30%">Source</th><th style="width:14%">Size</th><th>What it contributes</th></tr>
<tr><td class="k">Car_Sales_Data_Dashboard_FIXED.xlsx</td><td>1,097,671 bytes</td><td>The whole project. Six sheets, 1,000 records, 36 charts, one PivotTable, 4 Power Query connections, 8 embedded images</td></tr>
<tr><td class="k">Car Data</td><td>1,000 rows x 24 fields</td><td>Every number in this document, read row by row</td></tr>
<tr><td class="k">Count</td><td>90 rows x 90 columns</td><td>The calculation layer every chart reads</td></tr>
<tr><td class="k">Dash_Count</td><td>134 columns x 373 rows</td><td>The dashboard canvas: 36 charts and 60 shapes</td></tr>
</table>

<h2>How the figures in this document were verified</h2>
<p>Every figure is traceable to one of two places. Figures about the data were recomputed from the 1,000 rows of
Car Data and are stated with the check beside them, so each one can be reproduced from the workbook. Figures about
the workbook were read from the sheet and cell named beside them, and the file itself is the reference for what it
actually shows. Where the two disagree, this document says so rather than picking one quietly: section 19 is that
reconciliation.</p>
<p class="small"><b>Reading conventions.</b> Sheet names appear as they do in the workbook: <span class="mono">Main</span>,
<span class="mono">Dash_Count</span>, <span class="mono">Pivot</span>, <span class="mono">Feasibility $</span>,
<span class="mono">Count</span>, <span class="mono">Car Data</span>. Cell references are written in the sheet's own
coordinate space, for example <span class="mono">Count!Q83</span>. Money is quoted as the workbook displays it, with a
dollar sign and no currency conversion; the workbook records no currency, so this document does not assert one.</p>
""")

# ---------------------------------------------------------------- 3 CONTENTS
toc_rows = [
 ('Analysis', [(5,'Executive summary'),(6,'Business context and the problem'),(7,'Objectives, scope and success criteria'),
   (8,'Users, questions and decisions'),(9,'The source: one workbook, six sheets'),(10,'Data dictionary: the vehicle record'),
   (11,'Data dictionary: the commercial record'),(12,'Data quality: what holds'),(13,'Data quality: four defects that matter'),
   (14,'Data preparation and cleaning design'),(15,'Calculation architecture'),(16,'How a number reaches a chart'),
   (17,'The PivotTable: what it actually covers'),(18,'The Feasibility sheet: what it actually computes'),
   (19,'Reconciliation: where two definitions disagree'),(20,'KPI definitions'),(21,'Validation'),(22,'Risks, assumptions and limitations'),
   (23,'Non-functional design: ten times the rows')]),
 ('Design', [(25,'Information architecture'),(26,'Design system'),(27,'Main: the cover sheet'),(28,'Dash_Count: canvas and KPI band'),
   (29,'Dash_Count: brand, model and dealer'),(30,'Dash_Count: category and mix'),(31,'Dash_Count: trend and country'),
   (32,'Dash_Count: colour, service history and the stranded charts'),(33,'Count: the brand table'),(34,'Count: the search-driven table'),
   (35,'Count: the distribution blocks'),(36,'Count: the summary answers block'),(37,'Pivot: the PivotTable page'),
   (38,'Feasibility $: the page as it stands'),(39,'Car Data: the source table'),(40,'Car Data: the two totals rows')]),
 ('Assurance', [(42,'Chart inventory (1 of 2)'),(43,'Chart inventory (2 of 2)'),(44,'Formula index (1 of 2)'),(45,'Formula index (2 of 2)'),
   (46,'File manifest: the archive as received'),(47,'Sheet inventory'),(48,'What "FIXED" records, and what it does not'),
   (49,'Delivery, deployment and roadmap'),(50,'Appendix: verify any number in ten minutes')]),
]
def toc_col(groups):
    h=''
    for grp, items in groups:
        h += f'<div class="grp">{grp}</div>'
        for pg,t in items:
            h += f'<div class="row"><div>{t}</div><div class="pg">{pg}</div></div>'
    return h
toc = ('<div class="col">' + toc_col([toc_rows[0]]) + '</div>'
       '<div class="col">' + toc_col(toc_rows[1:]) + '</div>')
add('Contents', f"""
<div class="eyebrow">Contents</div>
<h1>Contents</h1>
<p class="deck">23 sections and an appendix, 50 pages, in three parts: the analysis the workbook rests on, the design of every sheet and chart, and the assurance record.</p>
<div class="toc toc2">{toc}</div>
<p class="small" style="margin-top:6mm"><b>Where to start.</b> Section 5 is the argument in one page; section 19 is the reconciliation, where two parts of the workbook give different answers to the same question and this document says which to trust.</p>
<div class="readguide">
<div><b>Every figure has an address.</b> Each number carries the sheet and cell it came from, so any claim here can be checked against the workbook in under a minute.</div>
<div><b>Every section closes with a line.</b> The green band at the foot of each page states the one thing worth carrying away from that page.</div>
<div><b>Defects are named, not smoothed over.</b> Where the workbook disagrees with itself, the document shows both answers and says which one to trust, and why.</div>
</div>
""")

# ---------------------------------------------------------------- 4 DIVIDER
PAGES.append(('', """<div class="page" style="padding:0"><div class="divider">
<div class="top"><div>Car Inventory &amp; Sales</div><div>CIS-AD-01</div></div>
<div class="inner"><div class="num">01</div><h1>Analysis</h1>
<div class="deck">What the workbook is for, what it was built from, what the data actually says,
and where its own answers disagree with each other.</div></div></div></div>"""))

# ---------------------------------------------------------------- 5 EXECUTIVE SUMMARY
add('Section 1 · Executive summary', f"""
<div class="eyebrow">Section 1 · Executive summary</div>
<h1>Executive summary</h1>
<p class="deck">What the project is, what it proves, and what this document settles.</p>

<p>A car dealership holds stock it has already paid for. Every vehicle on the list is cash tied up until it sells, and
the questions a manager asks are short: what have we got, what has moved, what did it earn, and what is still sitting
there. This project answers those questions in a single Excel workbook: 1,000 vehicle records, six sheets, and a
dashboard of 36 charts driven by worksheet formulas rather than by a data model.</p>

<p>The numbers are consistent and they are checkable. Of 1,000 vehicles, 575 have sold (57.5%), 249 are available,
112 are reserved and 64 are in service. The 575 sales took {money(F['rev'])}, at a cost of {money(F['cost_sold'])},
for a realised profit of {money(F['profit'])} and a margin of {F['margin']:.1f}%. The 425 unsold vehicles are
{money(F['unsold_cost'])} of stock at cost, and {money(F['unsold_list'])} at list price.</p>

<div class="kpis">
  <div class="kpi"><div class="v">1,000</div><div class="l">Vehicles</div><div class="s">24 fields, Table3</div></div>
  <div class="kpi"><div class="v">575</div><div class="l">Sold</div><div class="s">57.5% sell-through</div></div>
  <div class="kpi"><div class="v">$27.37M</div><div class="l">Revenue</div><div class="s">Car Data L3:L1002</div></div>
  <div class="kpi"><div class="v">$9.13M</div><div class="l">Profit</div><div class="s">Car Data N1003</div></div>
  <div class="kpi"><div class="v">{F['margin']:.1f}%</div><div class="l">Margin</div><div class="s">profit / revenue</div></div>
  <div class="kpi"><div class="v">$13.88M</div><div class="l">Stock at cost</div><div class="s">425 unsold units</div></div>
</div>

<h2>What this document settles</h2>
<table class="tight">
<tr><th style="width:26%">Part</th><th>The question it answers</th></tr>
<tr><td class="k">Analysis (sections 5-8)</td><td>What the dealership needed to know, and which decision each page supports</td></tr>
<tr><td class="k">The source (9-11)</td><td>What the six sheets are, and what each of the 24 fields means</td></tr>
<tr><td class="k">Data quality (12-14)</td><td>What in the 1,000 rows is clean, what is not, and what the workbook does about it</td></tr>
<tr><td class="k">Calculation design (15-18)</td><td>How a number gets from a cell to a chart, and what the PivotTable and the Feasibility sheet really cover</td></tr>
<tr><td class="k">Reconciliation (19)</td><td>Where the workbook gives two answers to one question, and which one to use</td></tr>
<tr><td class="k">Page design (25-40)</td><td>Every sheet and every chart, with what it shows and what it cannot</td></tr>
<tr><td class="k">Assurance (42-50)</td><td>The full chart inventory, the formula index, and how to re-check any figure</td></tr>
</table>

<div class="callout green"><b>The three numbers that anchor the workbook.</b> Revenue is {money(F['rev'])}, the sum of
Price on the 575 rows whose Status is Sold. Profit is {money(F['profit'])}, the sum of the Profit column, which is itself
a formula: Price minus Cost, but only on a sold row. Margin is {F['margin']:.2f}%, and it is the one figure the dashboard
displays wrongly (67%): section 19 shows why, and which cell to fix.</div>

<div class="inshort"><span>In short</span>
One workbook, 1,000 vehicles, 575 sold for {money(F['rev'])} at {F['margin']:.1f}% margin, with 425 units still held at
{money(F['unsold_cost'])} of cost, and one number on the dashboard that does not agree with the data behind it.</div>
""")

# ---------------------------------------------------------------- 6 CONTEXT
add('Section 2 · Business context', f"""
<div class="eyebrow">Section 2 · Business context</div>
<h1>Business context and the problem</h1>
<p class="deck">A dealership buys cars, holds them, and sells them. The workbook exists to make the holding visible.</p>

<p>A used-car business makes its money on the gap between what it pays for a vehicle and what it sells it for, and it
loses money on the gap between buying and selling. Every car on the list is capital already spent: it has a cost, a list
price, a place on the lot and a date it joined the stock. A manager reading a stock list wants four things from it:
how much capital is tied up, how quickly it turns, which part of the range earns, and what is not moving.</p>

<p>The workbook answers those four questions for 1,000 vehicles across 20 brands, 145 models, 10 dealers and 10 countries
of origin. It does it with worksheet formulas and 36 charts on a single canvas, plus a PivotTable and a brand list. There
is no database behind it and no refresh: the numbers are live formulas over one table, recalculated by Excel as the
reader changes a filter.</p>

<h2>The four questions the workbook is built around</h2>
<table class="tight">
<tr><th style="width:30%">Question</th><th style="width:26%">Where it is answered</th><th>What the answer is today</th></tr>
<tr><td class="k">How much capital is tied up?</td><td>Dash_Count KPI band; Count!Q83:R83</td><td>{money(F['unsold_cost'])} of stock at cost across 425 unsold vehicles, {money(F['unsold_list'])} at list</td></tr>
<tr><td class="k">How quickly does stock turn?</td><td>Count!J56:L59; the four status doughnuts</td><td>57.5% of the list has sold; 24.9% is available, 11.2% reserved, 6.4% in service</td></tr>
<tr><td class="k">Which part of the range earns?</td><td>Brand table Count!A4:G24; category charts</td><td>SUV is 509 of 1,000 vehicles and {money(4157800)} of profit; Porsche earns most per brand at {money(912300)} on 25 sales</td></tr>
<tr><td class="k">What is not moving?</td><td>Dealer charts; model charts; month line</td><td>Kia (48.8%) and Mazda (47.5%) have the lowest sell-through; AutoHub holds 79 units, the smallest book</td></tr>
</table>

<div class="callout"><b>The constraint that shapes everything.</b> The workbook is one file, opened in Excel, recalculated
on change. That rules out a database, a refresh pipeline and a shared semantic layer, and it is why every chart reads a
cell on the Count sheet rather than a query. Section 15 sets out what that choice buys and what it costs.</div>

<div class="inshort"><span>In short</span>
The workbook is a stock-and-margin instrument: four questions, six sheets, and no pipeline between the data and the chart
except the formulas on one sheet.</div>
""")

# ---------------------------------------------------------------- 7 OBJECTIVES
add('Section 3 · Objectives and scope', f"""
<div class="eyebrow">Section 3 · Objectives and scope</div>
<h1>Objectives, scope and success criteria</h1>
<p class="deck">What the project set out to do, what it deliberately left out, and how a reader can tell whether it worked.</p>

<h2>Objectives</h2>
<table class="tight">
<tr><th style="width:8%">No</th><th style="width:34%">Objective</th><th>How the workbook meets it</th></tr>
<tr><td class="n">O1</td><td class="k">Hold every vehicle once, in one table</td><td>Car Data, 1,000 rows x 24 fields, structured as Excel Table3 so ranges extend with the data</td></tr>
<tr><td class="n">O2</td><td class="k">Make stock position readable at a glance</td><td>Dash_Count KPI band: 1,000 vehicles, 575 sold, revenue, profit, cost, margin, four status doughnuts</td></tr>
<tr><td class="n">O3</td><td class="k">Show performance by brand, model, category, dealer, country, region, colour, fuel and transmission</td><td>31 of the 36 charts; the distribution blocks on Count</td></tr>
<tr><td class="n">O4</td><td class="k">Let a reader filter the whole report to one brand and one year</td><td>Two controls on Dash_Count: the brand box at R1 and the year box at Y1, both feeding Count</td></tr>
<tr><td class="n">O5</td><td class="k">Give a brand-level view with a live search</td><td>The Feasibility $ sheet: a dynamic brand list, sorted by count (section 18)</td></tr>
<tr><td class="n">O6</td><td class="k">Keep every figure auditable to a cell</td><td>Every chart reads a named range on Count; section 44 indexes the formulas</td></tr>
</table>

<h2>Out of scope, and why</h2>
<ul>
<li><b>Cost of holding.</b> There is no field for days in stock, financing cost or depreciation, so the workbook cannot
price the cost of slow stock. It can only show that stock is slow.</li>
<li><b>A calendar.</b> Sale Month exists as a name with no year attached, so there is no true time series (section 13).</li>
<li><b>Customer records.</b> One row is one vehicle, not one buyer; there is no repeat-purchase or customer dimension.</li>
<li><b>Refresh.</b> The workbook is a snapshot. Nothing pulls new stock in.</li>
</ul>

<h2>Success criteria</h2>
<p>Applied to the workbook as it stands, four of the six objectives are met outright, one is met in part, and one is not.
The search box works (O4): typing a brand in Dash_Count!R1 validates against the brand list and drives all of Count. The
Feasibility sheet's search box (O5) does not: nothing in the workbook reads it. That gap is the subject of section 18.</p>

<div class="inshort"><span>In short</span>
Six objectives, four fully met, one met in part, and one, the Feasibility search, present as a control but not wired to
anything.</div>
""")

# ---------------------------------------------------------------- 8 USERS
add('Section 4 · Users and decisions', f"""
<div class="eyebrow">Section 4 · Users and decisions</div>
<h1>Users, questions and decisions</h1>
<p class="deck">Who opens this workbook, what they ask it, and what they do next.</p>

<table>
<tr><th style="width:20%">Reader</th><th style="width:36%">The question they arrive with</th><th>What the workbook gives them</th></tr>
<tr><td class="k">Sales manager</td><td>Which models are moving, and which dealers are clearing them?</td><td>Five model charts (count, sold, available, reserved, in service) and five dealer charts, each sorted by its own measure</td></tr>
<tr><td class="k">Stock controller</td><td>What is on the list that is not selling?</td><td>The Available and In Service doughnuts, the four status columns in every distribution block, and the 425-unit unsold base at {money(F['unsold_cost'])}</td></tr>
<tr><td class="k">Brand principal</td><td>How is my brand doing against the others?</td><td>The brand table, sorted by count, with sold, available, reserved and in service beside it; the brand search box drives every chart</td></tr>
<tr><td class="k">Finance</td><td>What did the sold stock earn, and what is the stock still worth?</td><td>Revenue {money(F['rev'])}, profit {money(F['profit'])}, margin {F['margin']:.1f}%; stock at cost {money(F['unsold_cost'])}</td></tr>
<tr><td class="k">A reader judging the project</td><td>Is any of this real, and can I check it?</td><td>Every chart names the Count range it reads; every Count figure is a formula over Car Data; the archive is one file</td></tr>
</table>

<h2>The decision each page supports</h2>
<p>The dashboard is organised so that a reader moves from the total to the exception. The KPI band answers "how are we
doing" in one line. The category and dealer rows answer "where". The two trend lines answer "is it getting better". The
colour, fuel and transmission doughnuts answer "what is the mix", which is the question a buyer asks before ordering the
next batch of stock.</p>

<div class="callout"><b>One question the workbook cannot answer, and should not pretend to.</b> It cannot say whether a
slow-selling model is unprofitable, because Profit is only computed on a sold row: an unsold car has a cost and a list
price but no realised margin. Section 20 defines the two measures that carry that limit openly.</div>

<div class="inshort"><span>In short</span>
Five readers, five questions, one shared answer set, with the limits of a stock list stated rather than hidden.</div>
""")

# ---------------------------------------------------------------- 9 THE SOURCE
add('Section 5 · The source', f"""
<div class="eyebrow">Section 5 · The source</div>
<h1>The source: one workbook, six sheets</h1>
<p class="deck">The archive is a single Excel file. Each of its six sheets is a decision someone made about how to hold the data.</p>

<table class="tight">
<tr><th style="width:15%">Sheet</th><th style="width:11%">Tab</th><th style="width:13%">Extent</th><th>What it is, and what it holds</th></tr>
<tr><td class="k">Dash_Count</td><td class="n">1</td><td class="mono">A1:ED373</td><td>The dashboard canvas. 36 charts and 60 shapes over 15 non-empty cells; every chart reads Count, not the data</td></tr>
<tr><td class="k">Pivot</td><td class="n">2</td><td class="mono">A6:U82</td><td>One PivotTable (PivotTable7) over the Excel Data Model, with five page filters and four values</td></tr>
<tr><td class="k">Feasibility $</td><td class="n">3</td><td class="mono">A1:P24</td><td>A brand list of 20 rows sorted by count, five empty measure columns, and a search box</td></tr>
<tr><td class="k">Count</td><td class="n">4</td><td class="mono">A1:CL90</td><td>The calculation layer: brand table, a second table driven by the search box, eight distribution blocks and a summary answers block</td></tr>
<tr><td class="k">Car Data</td><td class="n">5</td><td class="mono">A1:X1004</td><td>The source table: 1,000 rows, 24 fields, Table3 spanning A2:X1004, two totals rows inside it</td></tr>
<tr><td class="k">Main</td><td class="n">6</td><td class="mono">B2:I17</td><td>The front door: title, four KPI cells, and a guide that names the other five sheets</td></tr>
</table>

<h2>What the archive is, byte for byte</h2>
<p>The file arrived as a 563,850-byte zip containing one folder and one workbook. The workbook inside is 1,097,671 bytes
with an MD5 of <span class="mono">ca02dd724e40708bf64e4544b51ac0e3</span>. It was created on 11 June 2026 by a script
(the file's creator property reads <span class="mono">openpyxl</span>), last modified on 19 August 2026 by a user
account named <span class="mono">adhas</span>, and last printed on 23 June 2026. Section 46 records the manifest and
section 48 deals with the one thing the file cannot tell us: what "FIXED" fixed.</p>

<h2>What sits inside the file</h2>
<table class="tight">
<tr><th style="width:30%">Part</th><th class="n" style="width:12%">Count</th><th>Why it matters</th></tr>
<tr><td class="k">Worksheets</td><td class="n">6</td><td>Two of them, Main and Dash_Count, hold no data at all</td></tr>
<tr><td class="k">Charts</td><td class="n">36</td><td>15 bar, 3 line, 18 doughnut; two sit outside the dashboard area</td></tr>
<tr><td class="k">PivotTable</td><td class="n">1</td><td>Backed by the Data Model, not by the worksheet</td></tr>
<tr><td class="k">Power Query connections</td><td class="n">5</td><td>Four point at a workbook that is not in the archive: Car_Sales_Data_only.xlsx</td></tr>
<tr><td class="k">Excel tables</td><td class="n">2</td><td>Table3 (Car Data) and a one-row table on Count</td></tr>
<tr><td class="k">Embedded images</td><td class="n">8</td><td>Logo and icon artwork; none carries data</td></tr>
<tr><td class="k">Conditional formats</td><td class="n">22</td><td>17 on Count, 4 on Car Data, 1 on Feasibility</td></tr>
<tr><td class="k">Cell comments</td><td class="n">0</td><td>Nothing in the workbook explains itself in a note</td></tr>
</table>

<div class="inshort"><span>In short</span>
Six sheets with six different jobs: a canvas, a pivot, a brand list, a calculation layer, the data, and a front door that
is the last tab rather than the first.</div>
""")

# ---------------------------------------------------------------- 10 DICTIONARY 1
def drow(n, f, typ, dom, note):
    return f'<tr><td class="n">{n}</td><td class="k">{f}</td><td class="mono">{typ}</td><td>{dom}</td><td>{note}</td></tr>'
add('Section 6 · Data dictionary (1 of 2)', f"""
<div class="eyebrow">Section 6 · Data dictionary (1 of 2)</div>
<h1>Data dictionary: the vehicle record</h1>
<p class="deck">The first twelve fields describe the car. Each row of the table below is one column of Car Data, with the domain read from the 1,000 values.</p>
<table class="tight">
<tr><th class="n" style="width:6%">Col</th><th style="width:17%">Field</th><th style="width:11%">Type</th><th style="width:26%">Domain in the data</th><th>What it means and how it is used</th></tr>
{drow('B','Brand','text','20 values, Mercedes (60) to Hyundai (35)','The make. Drives the brand table, the search box and 15 charts')}
{drow('C','Model','text','145 values across the 20 brands, 4 to 8 per brand','The model within the make. The model charts read this')}
{drow('D','Year','int','2019 to 2025, seven values','Model year of the vehicle, not the year of sale. Used by the year line and the year selector')}
{drow('E','Category','text','7 values: SUV 509, Sedan 282, Sports 65, Truck 60, Electric 59, Hatchback 22, Minivan 3','Body type. Note that Electric appears here as a body type (section 13)')}
{drow('F','Color','text','15 values, Orange 77 to Blue 52','Exterior colour. Five doughnuts read it, one per status')}
{drow('G','Engine (L)','float','0.0 to 6.2, 0 on 83 rows','Displacement in litres. Zero on the battery-electric rows, which is why the pivot should not average it')}
{drow('H','Horsepower','int','108 to 600, mean 294','Power output. Present on every row and used by no chart')}
{drow('I','Fuel Type','text','Petrol 847, Electric 83, Hybrid 70','Drives one doughnut and one distribution block')}
{drow('J','Transmission','text','Automatic 258, Manual 192, CVT 190, DCT 182, PDK 178','Gearbox. Five values, evenly spread, one doughnut')}
{drow('K','Mileage (km)','int','369 to 119,023, mean 57,838','Odometer. Present on every row and used by no chart')}
{drow('L','Price ($)','int','14,400 to 156,800, mean 48,111','The sale price on a sold row and the list price on an unsold one. Revenue is its sum over sold rows')}
</table>

<div class="callout"><b>Two fields carry no chart.</b> Horsepower and Mileage are populated on all 1,000 rows and nothing in
the workbook reads either. They are the cheapest place to add a fifth question, because the data is already there and
already clean.</div>

<div class="inshort"><span>In short</span>
Twelve descriptive fields, all populated, all clean, and two of them, horsepower and mileage, that no chart uses.</div>
""")

# ---------------------------------------------------------------- 11 DICTIONARY 2
add('Section 6 · Data dictionary (2 of 2)', f"""
<div class="eyebrow">Section 6 · Data dictionary (2 of 2)</div>
<h1>Data dictionary: the commercial record</h1>
<p class="deck">The remaining twelve fields describe what the car cost, what it earned and where it sits. These are the fields every measure depends on.</p>
<table class="tight">
<tr><th class="n" style="width:6%">Col</th><th style="width:17%">Field</th><th style="width:11%">Type</th><th style="width:26%">Domain in the data</th><th>What it means and how it is used</th></tr>
{drow('M','Cost ($)','int','9,400 to 102,600, mean 32,120','What the dealership paid. Summed over all 1,000 rows it is the capital in the book')}
{drow('N','Profit ($)','formula','0 to 65,300, sum 9,127,800','<span class="mono">=IF(O3="Sold",L3-M3,0)</span>. Realised margin only: zero on every unsold row by design')}
{drow('O','Status','text','Sold 575, Available 249, Reserved 112, In Service 64','The single most used field: every status split, every sell-through figure and 18 charts read it')}
{drow('P','Sale Month','text','12 month names, filled on all 1,000 rows','Intended as the month of sale. It is filled on unsold rows too, so it cannot be that (section 13)')}
{drow('Q','Rating','float','3.2 to 5.0, mean 4.08, 35 rows at 5.0','A customer or inspection rating. Displayed as stars; never averaged into a measure')}
{drow('R','Region','text','5 values: South 223, Central 203, North 201, East 187, West 186','Sales region. The regional doughnut reads it')}
{drow('S','Dealer','text','10 dealers, StarDrive 114 to AutoHub 79','The selling dealer. Five dealer charts and one distribution block')}
{drow('T','Country','text','10 origins, Japan 113 to Australia 86','Country of origin, not market. The country line and one block read it')}
{drow('U','Warranty (yr)','int','1 to 5','Warranty length. Present on every row, used by no chart')}
{drow('V','Previous Owners','int','1 to 4','Owner count. Present on every row, used by no chart')}
{drow('W','Service History','text','Full 326, Partial 346, blank 328','Service record. The blank third is the largest data-quality fact in the file')}
{drow('X','Seats','int','2, 4, 5, 7, 8','Seating capacity. Present on every row, used by no chart')}
</table>

<div class="inshort"><span>In short</span>
Twelve commercial fields, of which Status, Price, Cost and Profit carry the whole report, and four, warranty, owners,
seats and service history, carry data that no chart reads.</div>
""")

# ---------------------------------------------------------------- 12 QUALITY: WHAT HOLDS
add('Section 7 · Data quality', f"""
<div class="eyebrow">Section 7 · Data quality (1 of 2)</div>
<h1>Data quality: what holds</h1>
<p class="deck">Before the defects, the things that are right. A reader should know how much of the file is trustworthy.</p>

<p>The 1,000 rows were checked field by field. The structural checks all pass: the table is complete, the identifiers are
unique, and the arithmetic inside each row is internally consistent.</p>

<table>
<tr><th style="width:38%">Check</th><th style="width:14%">Result</th><th>Evidence</th></tr>
<tr><td class="k">Rows and identifiers</td><td>1,000 rows, IDs 1 to 1,000</td><td>No duplicate ID, no duplicate row</td></tr>
<tr><td class="k">Completeness</td><td>23 of 24 fields complete</td><td>Only Service History has blanks (328 rows)</td></tr>
<tr><td class="k">Status domain</td><td>4 values, no others</td><td>Sold, Available, Reserved, In Service; the counts sum to 1,000</td></tr>
<tr><td class="k">Row arithmetic</td><td>Profit = Price - Cost on every sold row</td><td>0 rows where cost exceeds price; 0 sold rows with zero profit</td></tr>
<tr><td class="k">Value ranges</td><td>Plausible throughout</td><td>Price 14,400 to 156,800; mileage 369 to 119,023 km; rating 3.2 to 5.0</td></tr>
<tr><td class="k">Totals tie</td><td>Both totals rows agree with the data</td><td>Revenue 27,365,500 and profit 9,127,800 recomputed row by row match Car Data L1003 and N1003</td></tr>
</table>

<h2>One pattern a reviewer should notice</h2>
<p>Cost is not an independent record. On all 1,000 rows the cost sits between 57.9% and 75.9% of the price, and no row has
a margin below 24.1% or above 42.1%. Real dealer books do not behave that way: a part-exchange can be bought well below
the market and a mispriced car can be sold at a loss. A band that tight means cost was derived from price by a ratio, not
read from an invoice.</p>

<div class="callout"><b>What that means for the document, not for the dashboard.</b> Every figure in this document is a true
sum of the values in the file, and the dashboard's arithmetic is sound. But the margin of 33.4% is a property of how the
data was generated, not evidence that this dealership earns 33%. The distinction matters the moment the workbook is shown
to someone who reads margins for a living.</div>

<div class="inshort"><span>In short</span>
The file is structurally clean: complete, unique, internally consistent, and with a cost column that was derived from price
rather than observed.</div>
""")

# ---------------------------------------------------------------- 13 QUALITY: DEFECTS
add('Section 7 · Data quality', f"""
<div class="eyebrow">Section 7 · Data quality (2 of 2)</div>
<h1>Data quality: four defects that matter</h1>
<p class="deck">Four issues change what the workbook says. Each is named with the cell where it starts.</p>

<h3>1. Two totals rows sit inside the table, and the second one doubles</h3>
<p>Table3 spans <span class="mono">A2:X1004</span>, which includes two rows of totals: row 1003 sums the columns, and row
1004 runs <span class="mono">SUBTOTAL(109,...)</span> over the table's own columns. Because the table now contains row
1003, row 1004 sums row 1003 as well: price 96,221,800 is exactly twice 48,110,900, cost 64,239,000 is twice 32,119,500,
and profit 18,255,600 is twice 9,127,800.</p>

<h3>2. Sale Month is filled on unsold rows</h3>
<p>All 1,000 rows carry a month name, including the 425 vehicles that have not sold. A sold car has a sale month; an
available one does not. The monthly chart on the dashboard avoids the trap by counting only <span class="mono">Status =
"Sold"</span> rows, but the field itself cannot be trusted as a sale date, and there is no year beside it.</p>

<h3>3. A third of the service history is blank, and the workbook renames it</h3>
<p>328 rows have no Service History value. Count labels that group <span class="mono">None</span>
(<span class="mono">Count!Z38</span>), which reads as "no service history recorded" but could equally mean "no service
needed". The dashboard's three service doughnuts therefore show a category that is an absence.</p>

<h3>4. Electric is both a body type and a fuel</h3>
<p>Category includes Electric (59 vehicles) and Fuel Type includes Electric (83). The two do not agree: 24 rows are
fuelled by electricity but categorised as SUV, Sedan or another body type. Any question of the form "how many electric
cars" has two correct answers depending on the column, and the workbook never says which one it means.</p>

<div class="callout"><b>A fifth, smaller: the engine column is zero on battery cars.</b> Engine (L) is 0 on the 83 electric
rows, and the PivotTable carries <span class="mono">Sum of Engine (L)</span> as one of its four values. Summing a
displacement that is zero by definition gives a number, 250.2 litres across the pivot's range, that means nothing.</div>

<div class="inshort"><span>In short</span>
Two totals rows that double, a sale month on cars that have not sold, a third of service history missing and relabelled,
and one word, electric, carrying two different meanings.</div>
""")

# ---------------------------------------------------------------- 14 PREPARATION
add('Section 8 · Preparation', f"""
<div class="eyebrow">Section 8 · Preparation</div>
<h1>Data preparation and cleaning design</h1>
<p class="deck">What the workbook does to the data before it counts it, and what it would need to do to be ready for a second year.</p>

<p>There is no cleaning step in this project. Car Data is the file as received, and every calculation reads it directly:
no staging sheet, no helper columns, no query between the rows and the counts. That is a defensible choice for a
1,000-row snapshot, and it is why the workbook opens instantly and can be audited cell by cell. It is also why the four
defects in section 13 are still visible on the canvas instead of being absorbed by a cleaning layer.</p>

<h2>The five rules the workbook applies implicitly</h2>
<table class="tight">
<tr><th style="width:30%">Rule</th><th style="width:26%">Where it lives</th><th>What it does</th></tr>
<tr><td class="k">A car is sold or it is not</td><td>Profit column, <span class="mono">N3:N1002</span></td><td><span class="mono">=IF(O="Sold",L-M,0)</span> zeroes the margin on 425 rows</td></tr>
<tr><td class="k">Revenue is price on sold rows only</td><td><span class="mono">Main!F8</span>, <span class="mono">Count!T83</span></td><td><span class="mono">SUMIF(Status,"Sold",Price)</span>, giving 27,365,500</td></tr>
<tr><td class="k">Blank means none</td><td><span class="mono">Count!Z38</span></td><td>The 328 blank service histories become the label <span class="mono">None</span></td></tr>
<tr><td class="k">Brands are trimmed and title-cased</td><td><span class="mono">Count!I5</span>, <span class="mono">B5</span></td><td>The search box trims, upper-cases, matches, then returns PROPER case</td></tr>
<tr><td class="k">Lists are de-duplicated live</td><td><span class="mono">Count!J22</span>, <span class="mono">R24</span>, <span class="mono">J40</span></td><td><span class="mono">UNIQUE(FILTER(...))</span> builds the country, colour and category lists from the rows</td></tr>
</table>

<h2>What a second year would need</h2>
<p>The workbook assumes one file and one period. Before a second period arrives, four things need to exist that do not
exist now: a sale date with a year, a stock-in date so that days-in-stock can be measured, a single definition of electric
(one column, not two), and a totals row that sits outside the table instead of inside it. Each of those is a change to
Car Data, not to the dashboard, which is the right order: the data first, then the counts, then the charts.</p>

<div class="inshort"><span>In short</span>
No cleaning layer at all: the calculations read the raw table and apply five rules implicitly, which keeps the workbook
auditable and keeps its defects visible.</div>
""")

# ---------------------------------------------------------------- 15 CALC ARCHITECTURE
add('Section 9 · Calculation architecture', f"""
<div class="eyebrow">Section 9 · Calculation architecture (1 of 4)</div>
<h1>Calculation architecture</h1>
<p class="deck">Why this is a formula workbook rather than a data model, what that choice buys, and what it costs.</p>

<p>Every number on the dashboard is a worksheet formula over Car Data. There is no semantic layer, no measure table and no
refresh: <span class="mono">COUNTIFS</span>, <span class="mono">SUMIFS</span>, <span class="mono">SUBTOTAL</span> and
dynamic arrays do the work, and Excel recalculates them when a control changes. The one exception is the PivotTable,
which is built on the Data Model and covers a different slice of the data entirely (section 17).</p>

<h2>The four techniques in use</h2>
<table class="tight">
<tr><th style="width:24%">Technique</th><th style="width:24%">Where</th><th>What it is doing there</th></tr>
<tr><td class="k">Conditional aggregation</td><td><span class="mono">Count!C5:G24</span>, <span class="mono">K22:O31</span></td><td><span class="mono">COUNTIFS</span> and <span class="mono">SUMIFS</span> on Status, Brand, Month and Year. This is 80% of the workbook</td></tr>
<tr><td class="k">Dynamic arrays</td><td><span class="mono">Count!J22</span>, <span class="mono">R24</span>, <span class="mono">J40</span>, <span class="mono">B5</span></td><td><span class="mono">UNIQUE</span> and <span class="mono">FILTER</span> build every list from the rows, so a new country appears without a formula edit</td></tr>
<tr><td class="k">Let and Lambda</td><td><span class="mono">Count!B5</span>, <span class="mono">I5</span>; <span class="mono">Feasibility $!B5</span></td><td>A brand list sorted by frequency, and a search box that validates a typed brand before using it</td></tr>
<tr><td class="k">Structured references</td><td><span class="mono">Car Data!B1003</span>, <span class="mono">M1004</span></td><td><span class="mono">SUBTOTAL(103,Table3[Brand])</span> counts visible rows, so the totals follow a filter</td></tr>
</table>

<h2>What the choice buys</h2>
<ul>
<li><b>Auditability.</b> Any figure can be clicked and read as a formula over a named range. There is no hidden layer.</li>
<li><b>No refresh.</b> The workbook is always current with its own rows; nothing needs to run.</li>
<li><b>Portability.</b> One file, no server, no credentials, opens on any machine with Excel.</li>
</ul>

<h2>What it costs</h2>
<ul>
<li><b>One sheet carries the whole report.</b> Count holds 90 rows by 90 columns of formulas; if it is edited, 36 charts
change together, with no way to tell which one broke.</li>
<li><b>Ranges disagree with each other.</b> The same idea is written three ways: <span class="mono">3:1002</span> in the
sums, <span class="mono">3:10002</span> in the counts, and <span class="mono">N3:1003</span> in one total that should stop
at 1002. That last one is the doubling in section 19.</li>
<li><b>Excel 365 only.</b> LET, FILTER, UNIQUE and SORTBY do not exist in older Excel or in LibreOffice, where the brand
list and the search box fail outright. A reader on a different spreadsheet sees #NAME? on the Feasibility sheet.</li>
</ul>

<div class="inshort"><span>In short</span>
Formulas instead of a model buy auditability and no refresh, and cost one overloaded sheet, ranges that disagree, and a
workbook that only works in Excel 365.</div>
""")

# ---------------------------------------------------------------- 16 NUMBER PATH
add('Section 9 · Calculation architecture', f"""
<div class="eyebrow">Section 9 · Calculation architecture (2 of 4)</div>
<h1>How a number reaches a chart</h1>
<p class="deck">One worked example, traced from a row of data to a bar on the dashboard, with every cell named.</p>

<p>Take the count of sold SUV vehicles, the first bar in the second chart of the category row. The path has four steps and
each one can be inspected.</p>

<table>
<tr><th class="n" style="width:7%">Step</th><th style="width:24%">Cell</th><th>What it holds</th></tr>
<tr><td class="n">1</td><td class="mono">Car Data!E3:E1002</td><td>The Category column: 1,000 values, 509 of them SUV</td></tr>
<tr><td class="n">2</td><td class="mono">Car Data!O3:O1002</td><td>The Status column: 575 Sold, 249 Available, 112 Reserved, 64 In Service</td></tr>
<tr><td class="n">3</td><td class="mono">Count!L41</td><td><span class="mono">COUNTIFS(Category,"SUV",Status,"Sold")</span> = 282</td></tr>
<tr><td class="n">4</td><td class="mono">chart13</td><td>"Sold By Category", series <span class="mono">Count!$L$40:$L$46</span>, categories <span class="mono">Count!$J$40:$J$46</span></td></tr>
</table>

<h2>The same path when a brand is typed</h2>
<p>The search box on the dashboard is a merged cell at <span class="mono">Dash_Count!R1</span>. What it types lands in
<span class="mono">Count!K1</span>, and a LET formula at <span class="mono">Count!I5</span> trims it, upper-cases it, tests
whether any row matches, and returns the brand in proper case or an empty string. Everything else in the workbook keys off
<span class="mono">I5</span>: the brand table filters to that brand, the distribution blocks rebuild their lists from the
rows that match, and the status shares recompute. One cell decides the whole report, which is elegant and fragile in the
same breath.</p>

<div class="callout"><b>Two charts do not read Count at all.</b> Every chart on the canvas reads a Count range, but chart 13
reads it as a multi-area reference, <span class="mono">(Count!$J$40:$J$46,Count!$L$40:$L$46)</span>, which some
spreadsheets cannot plot. In Excel it works; it is the one chart that behaves differently from its four neighbours.</div>

<div class="inshort"><span>In short</span>
Four steps from row to bar, with one cell, Count!I5, deciding what every other cell in the report means.</div>
""")

# ---------------------------------------------------------------- 17 PIVOT
add('Section 9 · Calculation architecture', f"""
<div class="eyebrow">Section 9 · Calculation architecture (3 of 4)</div>
<h1>The PivotTable: what it actually covers</h1>
<p class="deck">Main calls the Pivot sheet the core PivotTable powering the dashboard. It is a real PivotTable, and it does not power the dashboard.</p>

<p>The Pivot sheet holds one table, <span class="mono">PivotTable7</span>, at <span class="mono">A12:U82</span>. Its cache
is not the worksheet: it is the workbook's Data Model (<span class="mono">cacheSource type="external"</span>,
connection 1), fed by Power Query connections whose source tables live in a separate workbook,
<span class="mono">Car_Sales_Data_only.xlsx</span>, which is not in the archive.</p>

<table>
<tr><th style="width:26%">Element</th><th>What it is set to</th></tr>
<tr><td class="k">Rows</td><td>Brand, then Model, then Category</td></tr>
<tr><td class="k">Columns</td><td>Status, four values</td></tr>
<tr><td class="k">Values</td><td>Sum of Profit, Sum of Price, Sum of Cost, Sum of Engine (L)</td></tr>
<tr><td class="k">Page filters</td><td>Year, Sale Month, Transmission, Service History, Fuel Type, all set to All</td></tr>
<tr><td class="k">Grand total</td><td>Sold profit 1,068,500; sold price 3,205,300; sold cost 2,136,800</td></tr>
</table>

<h2>What it covers, and what that means</h2>
<p>The cache holds seven brands, nine models and exactly one category: Sports. Every row of the pivot is a sports car
(BMW M3, M5, Chevrolet Camaro, Dodge Challenger, Charger, Ford Mustang, Mercedes AMG GT, Porsche 911, Subaru WRX). Its
1,068,500 of profit is the profit on 42 sports-car sales, not on the 575 sales the dashboard reports. The workbook's own
guide describes the sheet as "the core PivotTable powering the dashboard": it powers nothing, and it covers 65 of the
1,000 rows.</p>

<div class="callout"><b>Why it is still worth keeping.</b> The pivot is the only place in the workbook where cost, price and
profit sit side by side by status, and the only one that can be refreshed from a model rather than recalculated cell by
cell. Its problem is scope, not construction. Either it should be pointed at all 1,000 rows, or the guide should stop
calling it the engine.</div>

<div class="inshort"><span>In short</span>
A genuine Data Model PivotTable covering 9 sports-car models, described in the workbook as the thing that powers a
dashboard it has no connection to.</div>
""")

# ---------------------------------------------------------------- 18 FEASIBILITY
add('Section 9 · Calculation architecture', f"""
<div class="eyebrow">Section 9 · Calculation architecture (4 of 4)</div>
<h1>The Feasibility sheet: what it actually computes</h1>
<p class="deck">The sheet is called Brand &amp; Feasibility. It computes one of those two things.</p>

<p>The Feasibility $ sheet is 20 rows by 16 columns. It has a title, a search box at <span class="mono">L1:N2</span>, a
header row at row 4 (<span class="mono">No, Brand, Count, Sold, Available, Reserved, In Service</span>), and twenty brand
names in column B, sorted by how often each brand appears in the data: Mercedes 60, Tesla 59, Genesis 58, down to Hyundai
35.</p>

<h2>What is there</h2>
<table class="tight">
<tr><th style="width:30%">Element</th><th style="width:16%">Cells</th><th>What it does</th></tr>
<tr><td class="k">Row number</td><td class="mono">A5:A24</td><td>Counts rows, blank when the brand beside it is blank</td></tr>
<tr><td class="k">Brand list</td><td class="mono">B5</td><td>LET with UNIQUE, MAP and SORTBY: every brand, trimmed, counted, sorted by count</td></tr>
<tr><td class="k">Five measure headers</td><td class="mono">C4:G4</td><td>Count, Sold, Available, Reserved, In Service</td></tr>
<tr><td class="k">Search box</td><td class="mono">L1:N2</td><td>A label and an input cell</td></tr>
</table>

<h2>What is missing</h2>
<p>Columns C to G have headers and no formulas. Not one cell under them is populated: the brand list works and the five
measures it promises are empty. And nothing in the workbook reads the search box at N1: no formula anywhere references
it. The sheet is a brand list wearing the frame of a feasibility table.</p>

<div class="callout"><b>This is the one unfinished thing in the workbook, and it is worth saying plainly.</b> A reader who
opens the sheet sees five empty columns under five confident headings. The fix is small, five COUNTIFS per row keyed on
the brand in column B, and it would turn the sheet into what its title claims. Until then the document describes the
sheet as it is.</div>

<div class="inshort"><span>In short</span>
Twenty brands sorted by frequency, five measure columns with nothing under them, and a search box that no formula reads.</div>
""")

# ---------------------------------------------------------------- 19 RECONCILIATION
add('Section 10 · Reconciliation', f"""
<div class="eyebrow">Section 10 · Reconciliation</div>
<h1>Reconciliation: where two definitions disagree</h1>
<p class="deck">The workbook answers five questions twice. In four of the five, the two answers differ.</p>

<table class="tight">
<tr><th style="width:20%">Question</th><th style="width:24%">Answer A</th><th style="width:24%">Answer B</th><th>Which is right, and why</th></tr>
<tr><td class="k">Total profit</td><td class="mono">Car Data!N1003 = 9,127,800</td><td class="mono">Count!Q83 = 18,255,600</td><td><b>A.</b> Q83 sums N3:N1003, which includes row 1003's own total. The range should stop at 1002</td></tr>
<tr><td class="k">Profit margin</td><td>33.36%, profit over revenue</td><td class="mono">Count!V83 = 66.71%</td><td><b>A.</b> V83 divides the doubled profit by revenue; the dashboard prints 67%</td></tr>
<tr><td class="k">Total cost</td><td class="mono">Car Data!M1003 = 32,119,500</td><td class="mono">Car Data!M1004 = 64,239,000</td><td><b>A.</b> Row 1004 subtotals the table that already contains row 1003</td></tr>
<tr><td class="k">Top country by count</td><td>Japan, 113 vehicles</td><td class="mono">Count!Z73 = Italy, 113</td><td><b>A.</b> Z73 looks up the highest <i>sold</i> figure and pairs it with the count of the highest-count country</td></tr>
<tr><td class="k">Most expensive model</td><td>Porsche 911, 156,800</td><td class="mono">Count!AC61 = Model 3</td><td><b>A.</b> AC61 matches the maximum price inside a two-cell range, L2:L3, instead of the column</td></tr>
</table>

<h2>The unit error on top of it</h2>
<p>The dashboard's two money cards read <span class="mono">$18.26 B</span> for profit and <span class="mono">$32.12 B</span>
for cost. Both figures are millions: 18,255,600 and 32,119,500. The cards are typed text, not linked cells, so they will
not correct themselves when the numbers do. Three things therefore need fixing to make the KPI band true: the range at
Q83, the letter B on two cards, and the margin doughnut that reads V83:W83.</p>

<div class="callout green"><b>The rule this document follows.</b> Where two cells disagree, the row-level sum wins, because
it can be recomputed from the 1,000 rows. Every figure quoted in this document was recomputed that way: revenue
{money(F['rev'])}, profit {money(F['profit'])}, margin {F['margin']:.2f}%, stock at cost {money(F['unsold_cost'])}.</div>

<div class="inshort"><span>In short</span>
Five questions with two answers each, and in every case the answer built from the 1,000 rows is the one to trust.</div>
""")

# ---------------------------------------------------------------- 20 KPI DEFINITIONS
add('Section 11 · KPI definitions', f"""
<div class="eyebrow">Section 11 · KPI definitions</div>
<h1>KPI definitions</h1>
<p class="deck">Every measure the workbook displays, with its definition, the cell that holds it, and the caveat that belongs beside it.</p>

<table class="tight">
<tr><th style="width:24%">Measure</th><th style="width:30%">Definition</th><th style="width:18%">Cell</th><th class="n" style="width:12%">Value</th><th>Caveat</th></tr>
<tr><td class="k">Total vehicles</td><td>Rows visible in Table3</td><td class="mono">Car Data!B1003</td><td class="n">1,000</td><td>SUBTOTAL(103) so it follows a filter</td></tr>
<tr><td class="k">Total sold</td><td>Rows where Status is Sold</td><td class="mono">Main!D8</td><td class="n">575</td><td>Counts rows, not units delivered</td></tr>
<tr><td class="k">Revenue</td><td>Sum of Price on sold rows</td><td class="mono">Main!F8</td><td class="n">27,365,500</td><td>List price is excluded by design</td></tr>
<tr><td class="k">Cost, all stock</td><td>Sum of Cost on every row</td><td class="mono">Car Data!M1003</td><td class="n">32,119,500</td><td>Includes the 425 unsold cars</td></tr>
<tr><td class="k">Realised profit</td><td>Sum of Profit, sold rows only</td><td class="mono">Car Data!N1003</td><td class="n">9,127,800</td><td>Zero on unsold rows by formula</td></tr>
<tr><td class="k">Profit margin</td><td>Realised profit / revenue</td><td>computed</td><td class="n">{F['margin']:.2f}%</td><td>The dashboard shows 67% (section 19)</td></tr>
<tr><td class="k">Average sale price</td><td>Revenue / 575</td><td class="mono">Count!U83</td><td class="n">47,592</td><td>Mean, not median; no median exists in the file</td></tr>
<tr><td class="k">Average profit</td><td>Realised profit / 575</td><td class="mono">Count!S83</td><td class="n">15,874</td><td>Correct: divides 9,127,800, not the doubled total</td></tr>
<tr><td class="k">Sell-through</td><td>Sold / all vehicles</td><td class="mono">Count!L56</td><td class="n">57.5%</td><td>A stock measure, not a period measure</td></tr>
<tr><td class="k">Stock at cost</td><td>Cost of the 425 unsold rows</td><td>computed</td><td class="n">13,881,800</td><td>Not in the workbook; derived here from the rows</td></tr>
<tr><td class="k">Brands, models, dealers</td><td>Distinct counts</td><td class="mono">Count!K65:L65, J65</td><td class="n">20 / 145 / 10</td><td>Live, from UNIQUE over the rows</td></tr>
<tr><td class="k">Average rating</td><td>Mean of Rating</td><td class="mono">Count!AA58</td><td class="n">{F['rating']:.2f}</td><td>Rendered as stars; the number is never shown</td></tr>
<tr><td class="k">"Avr Rate"</td><td>Selected brands / all brands</td><td class="mono">Count!AA57</td><td class="n">100%</td><td>Mislabelled: it is a filter indicator, not a rating</td></tr>
</table>

<div class="callout"><b>Two measures in this table do not exist in the workbook.</b> Profit margin and stock at cost are
computed here from the rows, because the workbook either gets them wrong (margin, at V83) or does not compute them at all
(stock at cost). They are named as derived so no reader thinks they can be clicked.</div>

<div class="inshort"><span>In short</span>
Thirteen measures, eleven of them cells in the workbook, two derived here, and one, the profit margin, displayed at twice
its true value.</div>
""")

# ---------------------------------------------------------------- 21 VALIDATION
add('Section 12 · Validation', f"""
<div class="eyebrow">Section 12 · Validation</div>
<h1>Validation: how the figures here were checked</h1>
<p class="deck">The method, so a reader can repeat it, and the four checks that caught something.</p>

<h2>The method</h2>
<p>The workbook was read twice, once for formulas and once for cached values, and the 1,000 rows of Car Data were loaded
into a separate analysis and recomputed from scratch. Every figure quoted in this document is either a value recomputed
from those rows or a cell read from the workbook, and where the two disagree the document reports both. The charts were
read from the chart definitions, not from their pictures, so the range behind each bar is known exactly.</p>

<table class="tight">
<tr><th style="width:32%">Check</th><th style="width:14%">Result</th><th>What it caught</th></tr>
<tr><td class="k">Recompute every total from the rows</td><td>Matches</td><td>Revenue, cost, profit and the four status counts all tie to the row-level sums</td></tr>
<tr><td class="k">Compare the two totals rows</td><td>Differs</td><td>Row 1004 is exactly twice row 1003 (section 13)</td></tr>
<tr><td class="k">Compare Count!Q83 with Car Data!N1003</td><td>Differs</td><td>The doubled profit and the 67% margin (section 19)</td></tr>
<tr><td class="k">Check each summary answer against the rows</td><td>2 of 6 differ</td><td>Top country and most expensive model are both wrong (section 19)</td></tr>
<tr><td class="k">Check every chart's source range</td><td>35 of 36 valid</td><td>One chart uses a multi-area reference; two sit outside the canvas (section 32)</td></tr>
<tr><td class="k">Render every sheet and read it</td><td>Done</td><td>The Feasibility measure columns are empty (section 18)</td></tr>
</table>

<h2>What was not checked, and cannot be from this file</h2>
<ul>
<li><b>Whether the numbers are true of a real business.</b> There is no source system, invoice or ledger to compare with;
the archive is one workbook.</li>
<li><b>Whether the pivot still refreshes.</b> Its source workbook is not in the archive, so a refresh here is untested.</li>
<li><b>What "FIXED" refers to.</b> Nothing in the file records it (section 48).</li>
</ul>

<div class="inshort"><span>In short</span>
Six checks, four of which found something, and three questions this file cannot answer at all.</div>
""")

# ---------------------------------------------------------------- 22 RISKS
add('Section 13 · Risks', f"""
<div class="eyebrow">Section 13 · Risks</div>
<h1>Risks, assumptions and limitations</h1>
<p class="deck">Ten risks, ordered by what they would cost a reader who trusted the workbook without this document.</p>

<table class="tight">
<tr><th style="width:8%">Ref</th><th style="width:30%">Risk</th><th style="width:10%">Severity</th><th>Where it lives, and what it would take to fix</th></tr>
<tr><td class="n">R1</td><td class="k">Profit is reported at twice its true value, and margin at 67% instead of 33%</td><td>High</td><td><span class="mono">Count!Q83</span> sums <span class="mono">N3:N1003</span>, which includes row 1003's own total. Change the range to N3:N1002 and V83 corrects itself</td></tr>
<tr><td class="n">R2</td><td class="k">Two KPI cards label millions as billions</td><td>High</td><td><span class="mono">$18.26 B</span> and <span class="mono">$32.12 B</span> are typed shapes on Dash_Count, not formulas</td></tr>
<tr><td class="n">R3</td><td class="k">The Feasibility sheet has five empty measure columns</td><td>Medium</td><td><span class="mono">Feasibility $!C5:G24</span>; five COUNTIFS per row would fill them</td></tr>
<tr><td class="n">R4</td><td class="k">The PivotTable covers 9 sports-car models, not the book</td><td>Medium</td><td>Data Model table filtered to Category = Sports; repoint it at all 1,000 rows or relabel it</td></tr>
<tr><td class="n">R5</td><td class="k">Sale Month is populated on unsold cars and carries no year</td><td>Medium</td><td><span class="mono">Car Data!P3:P1002</span>; needs a real sale date</td></tr>
<tr><td class="n">R6</td><td class="k">Electric is both a body type and a fuel, and they disagree on 24 rows</td><td>Medium</td><td><span class="mono">Category</span> vs <span class="mono">Fuel Type</span>; pick one</td></tr>
<tr><td class="n">R7</td><td class="k">The brand list and search fail outside Excel 365</td><td>Medium</td><td>LET, FILTER, UNIQUE, SORTBY; older Excel and LibreOffice show #NAME?</td></tr>
<tr><td class="n">R8</td><td class="k">The pivot's source workbook is not in the archive</td><td>Low</td><td>Connections to <span class="mono">Car_Sales_Data_only.xlsx</span>; a refresh may fail</td></tr>
<tr><td class="n">R9</td><td class="k">Two colour charts sit outside the dashboard canvas</td><td>Low</td><td>chart35 and chart36 anchor at row 290, below the canvas that ends at row 205</td></tr>
<tr><td class="n">R10</td><td class="k">Nothing records what "FIXED" fixed</td><td>Low</td><td>No changelog, no comments, no version history in the file</td></tr>
</table>

<div class="callout"><b>R1 is the one to fix first.</b> It is a single range, it changes a headline number, and it is the
only defect here that makes the workbook tell a story that is not true: that this dealership earns 67% on every car it
sells.</div>

<div class="inshort"><span>In short</span>
Ten risks, two of them headline-level, and one fix, a range that stops one row too late, that clears the worst of them.</div>
""")

# ---------------------------------------------------------------- 23 NON-FUNCTIONAL
add('Section 14 · Non-functional design', f"""
<div class="eyebrow">Section 14 · Non-functional design</div>
<h1>Where this breaks at ten times the rows</h1>
<p class="deck">The workbook is sized for 1,000 rows. This page says what happens at 10,000, and why.</p>

<p>The workbook holds 1,788 formulas: 1,010 on Car Data, 749 on Count, 21 on Feasibility, 4 each on Main and Dash_Count.
Of those, 486 are COUNTIFS on Count, each scanning a range that runs to row 10,002. At 1,000 rows that is trivial. At
10,000 the same formulas scan ten times as far, on every recalculation, and the workbook recalculates on every keystroke in
the search box because Dash_Count carries <span class="mono">TODAY()</span>, <span class="mono">NOW()</span> and
<span class="mono">RANDBETWEEN()</span>.</p>

<table class="tight">
<tr><th style="width:26%">Pressure</th><th style="width:26%">At 1,000 rows</th><th>At 10,000 rows</th></tr>
<tr><td class="k">Fixed ranges</td><td>Every range covers the data</td><td>Revenue, cost and profit sums stop at row 1002 and silently report a tenth of the book</td></tr>
<tr><td class="k">COUNTIFS volume</td><td>486 formulas over 1,000 rows</td><td>486 formulas over 10,000 rows, on every recalculation</td></tr>
<tr><td class="k">Chart categories</td><td>145 models fit the model rows</td><td>Roughly 1,450 models; the model block holds 12 rows</td></tr>
<tr><td class="k">Canvas</td><td>134 columns by 373 rows</td><td>Same canvas; a tenth of the charts would be legible</td></tr>
<tr><td class="k">Volatile functions</td><td>Three cells recalculate constantly</td><td>Same, but each recalc now costs ten times as much</td></tr>
<tr><td class="k">File size</td><td>1.1 MB</td><td>Roughly 4 to 6 MB with the charts, and slower to open</td></tr>
</table>

<h2>The three changes that would carry it</h2>
<ul>
<li><b>Structured references everywhere.</b> <span class="mono">Table3[Price ($)]</span> grows with the data; the fixed
ranges <span class="mono">L3:L1002</span> do not.</li>
<li><b>Aggregate once, chart from the aggregate.</b> The Count sheet already does this; what it needs is a range that
follows the table, and a category list built from UNIQUE rather than a fixed 12 rows.</li>
<li><b>Remove the volatile functions.</b> A clock and a random number on the canvas force a recalculation of 749 formulas
every time anything changes.</li>
</ul>

<div class="inshort"><span>In short</span>
1,788 formulas over fixed ranges: fine at 1,000 rows, silently wrong at 10,000, and slow before it gets there.</div>
""")

# ---------------------------------------------------------------- 24 DIVIDER
PAGES.append(('', """<div class="page" style="padding:0"><div class="divider">
<div class="top"><div>Car Inventory &amp; Sales</div><div>CIS-AD-01</div></div>
<div class="inner"><div class="num">02</div><h1>Design</h1>
<div class="deck">Six sheets and 36 charts, one at a time: what each one shows, what it reads,
and what a reader can and cannot take from it.</div></div></div></div>"""))

# ---------------------------------------------------------------- 25 IA
add('Section 15 · Information architecture', f"""
<div class="eyebrow">Section 15 · Information architecture</div>
<h1>Information architecture</h1>
<p class="deck">Six sheets, three layers: a front door, a dashboard, and a calculation layer over one table.</p>

<table class="tight">
<tr><th style="width:18%">Layer</th><th style="width:20%">Sheet</th><th>Job</th></tr>
<tr><td class="k">Front door</td><td>Main</td><td>Says what the workbook is, shows four headline figures, and names the other five sheets with a sentence each</td></tr>
<tr><td class="k">Presentation</td><td>Dash_Count</td><td>One canvas: KPI band, then rows of charts by dimension, then trend lines. Reads Count only</td></tr>
<tr><td class="k">Analysis</td><td>Count</td><td>Every count, sum and share the dashboard needs, plus eight distribution blocks and a summary answers block</td></tr>
<tr><td class="k">Alternate views</td><td>Pivot, Feasibility $</td><td>A Data Model PivotTable and a brand list. Neither feeds the dashboard</td></tr>
<tr><td class="k">Source</td><td>Car Data</td><td>The 1,000 rows and 24 fields, as one Excel table</td></tr>
</table>

<h2>How a reader is meant to move</h2>
<p>The workbook's own guide, on Main, lists the sheets in the order a reader should open them: Dash_Count first, then Pivot,
Feasibility, Count, and Car Data last. The tab strip runs the other way: Dash_Count is tab one and Main is tab six. A reader
who opens the file lands on the dashboard with no cover, which is a small thing with a large effect on first impressions,
and the reason Main exists as a sheet at all.</p>

<div class="callout"><b>One dependency to know before editing anything.</b> Dash_Count reads Count, Count reads Car Data,
and nothing reads Dash_Count except the two controls on it. So the flow is one way: data, then counts, then pictures. Change
a cell on Count and a chart moves; change a chart and nothing else does.</div>

<div class="inshort"><span>In short</span>
A one-way chain from Car Data to Count to Dash_Count, with a cover sheet that is the last tab and two alternate views that
sit outside the chain.</div>
""")

# ---------------------------------------------------------------- 26 DESIGN SYSTEM
add('Section 16 · Design system', f"""
<div class="eyebrow">Section 16 · Design system</div>
<h1>Design system</h1>
<p class="deck">The rules the workbook follows on every sheet, and the four places it breaks them.</p>

<h2>Colour</h2>
<p>The workbook uses a navy for structure and four status colours that stay with the same meaning everywhere: blue for
sold, green for available, red for reserved, and a teal for in service. The status colours are the strongest idea in the
design, because a reader learns them once on the KPI band and then reads every chart on the page without a legend. Where
the design breaks its own rule is in the category and dealer rows, where the same blue is used for count, sold and in
service, so the four-colour language collapses back into one.</p>

<h2>Type and grid</h2>
<table class="tight">
<tr><th style="width:24%">Element</th><th>Treatment</th></tr>
<tr><td class="k">Chart titles</td><td>Short phrases in a filled box, 9 to 10 pt, sentence case: "Sold By Dealer", "Count By Category"</td></tr>
<tr><td class="k">Data labels</td><td>On every bar and line point, integer or one decimal; no axis titles except on the two lines</td></tr>
<tr><td class="k">Cards</td><td>Rounded rectangles with a light fill, a large number and a small label underneath</td></tr>
<tr><td class="k">Grid</td><td>Charts are anchored to cell blocks rather than aligned to a pixel grid, so rows are even but gaps are not</td></tr>
<tr><td class="k">Section titles</td><td>None: the canvas has no band saying "by brand" or "by dealer". The reader infers it from the chart titles</td></tr>
</table>

<h2>The four breaks</h2>
<ul>
<li><b>Two stranded charts.</b> chart35 and chart36 anchor at row 290, eighty-five rows below the canvas, and are never seen.</li>
<li><b>Typed numbers on cards.</b> The profit and cost cards are text, not links, so they cannot follow the data.</li>
<li><b>Two clocks.</b> <span class="mono">TODAY()</span> and <span class="mono">NOW()</span> sit in the header, so the canvas
shows the date it was opened rather than the period it describes.</li>
<li><b>One chart per colour.</b> Five doughnuts repeat the same 15-colour list for five statuses, where one chart with a
status selector would say more.</li>
</ul>

<div class="inshort"><span>In short</span>
A consistent navy and a four-colour status language, with the language dropped in two chart rows and two charts left where
nobody will scroll.</div>
""")

# ---------------------------------------------------------------- 27 MAIN
add('Section 17 · Page specification (1 of 14)', f"""
<div class="eyebrow">Section 17 · Page specification (1 of 14)</div>
<h1>Main: the cover sheet</h1>
<p class="deck">What the workbook is, four live totals, and a guide to the other five sheets.</p>

<figure>
<img src="figs/main.png" alt="Main sheet">
<figcaption>Figure 1. Main, the front door: title, four live totals, and a guide to the other five sheets.</figcaption>
<span class="src">Source: Car_Sales_Data_Dashboard_FIXED.xlsx, sheet Main, B2:I17</span>
</figure>

<table class="tight">
<tr><th style="width:24%">Element</th><th style="width:14%">Cell</th><th>What it holds</th></tr>
<tr><td class="k">Title and subtitle</td><td class="mono">B2, B4</td><td>Names the workbook, and claims 1,000 vehicles, 20 brands, 10 countries and FY 2024</td></tr>
<tr><td class="k">Four KPI cells</td><td class="mono">B8, D8, F8, H8</td><td>1,000 vehicles, 575 sold, 27,365,500 revenue, 9,127,800 profit, all formulas</td></tr>
<tr><td class="k">Workbook guide</td><td class="mono">B11:D15</td><td>One line per sheet saying what it is for</td></tr>
<tr><td class="k">Footer line</td><td class="mono">B17</td><td>Pivot Tables, Dynamic Arrays, Data Model, Power Query</td></tr>
</table>

<div class="callout"><b>The subtitle claims a fiscal year the data cannot support.</b> "FY 2024" appears in the header of both
Main and Car Data, but the file has no sale-year field at all: Year is the vehicle's model year and spans 2019 to 2025, and
Sale Month has no year beside it. The claim should read "model years 2019-2025" or be removed.</div>

<div class="inshort"><span>In short</span>
A clean cover with four live totals, one guide line per sheet, and a fiscal-year claim the data behind it does not support.</div>
""")

# ---------------------------------------------------------------- 28 DASH KPI
add('Section 17 · Page specification (2 of 14)', f"""
<div class="eyebrow">Section 17 · Page specification (2 of 14)</div>
<h1>Dash_Count: the canvas and the KPI band</h1>
<p class="deck">The first screen a reader sees: eleven cards, four doughnuts and two controls, across 56 columns.</p>

<figure>
<img src="figs/dash_kpi.png" alt="Dashboard header and KPI band">
<figcaption>Figure 2. The header strip and KPI band: brand search, year selector, four headline cards, the status split, and the margin doughnut.</figcaption>
<span class="src">Source: Car_Sales_Data_Dashboard_FIXED.xlsx, sheet Dash_Count, rows 1-25</span>
</figure>

<table class="tight">
<tr><th style="width:26%">Card</th><th class="n" style="width:16%">Shows</th><th>Reads</th></tr>
<tr><td class="k">All Brands</td><td class="n">text</td><td>The brand search box at <span class="mono">R1</span>; empty means all</td></tr>
<tr><td class="k">Total</td><td class="n">1,000</td><td><span class="mono">Count!J5</span>, a SUM of the brand table</td></tr>
<tr><td class="k">Model: 20 / 145 / 10</td><td class="n">counts</td><td><span class="mono">Count!K65, J65, L65</span>: brands, models, dealers</td></tr>
<tr><td class="k">Profit / Cost</td><td class="n">$18.26 B / $32.12 B</td><td>Typed text. The figures are millions, and the profit figure is doubled (section 19)</td></tr>
<tr><td class="k">Status doughnuts</td><td class="n">58 / 25 / 11 / 6%</td><td><span class="mono">Count!L56:M59</span>, shares of the 1,000</td></tr>
<tr><td class="k">Avr Revenue / Avr Profit</td><td class="n">$47.59 K / $15.87 K</td><td><span class="mono">Count!U83, S83</span>, correct</td></tr>
<tr><td class="k">Profit Margin</td><td class="n">67%</td><td><span class="mono">Count!V83:W83</span>, wrong by a factor of two</td></tr>
</table>

<div class="inshort"><span>In short</span>
Eleven cards that mostly tell the truth, two that label millions as billions, and one that reports a 67% margin on a
33% business.</div>
""")

# ---------------------------------------------------------------- 29 DEALER + MODEL
add('Section 17 · Page specification (3 of 14)', f"""
<div class="eyebrow">Section 17 · Page specification (3 of 14)</div>
<h1>Dash_Count: dealer and model</h1>
<p class="deck">Ten bar charts in two rows, one row for where the stock sits, one for which models move.</p>

<figure>
<img src="figs/dash_dealer.png" alt="Dealer charts">
<figcaption>Figure 3. The dealer row: count, sold, available, reserved and in service, sorted independently in each chart.</figcaption>
<span class="src">Source: Dash_Count, rows 51-77; charts 6-10; ranges Count!R48:R57 with S:T, U, V and W</span>
</figure>

<figure>
<img src="figs/dash_model.png" alt="Model charts">
<figcaption>Figure 4. The model row as the workbook opens: five charts with no bars, because their category list is empty until a brand is typed.</figcaption>
<span class="src">Source: Dash_Count, rows 151-205; charts 1-5; categories Count!R7:R18</span>
</figure>

<h2>What the dealer row says</h2>
<p>StarDrive holds the largest book (114) and earns the most (1,064,100). AutoHub holds the smallest (79). The five charts
are sorted by their own measure, so the dealer at the top of "Sold By Dealer" is not the dealer at the top of "Available
By Dealer": the reader has to look twice, which is the point of splitting them, and also the reason the row is hard to scan
in one pass.</p>

<div class="callout"><b>The model row is blank on purpose, and that is a design fault.</b> Its categories come from
<span class="mono">Count!R7:R18</span>, which fills only when a brand is selected, so the default view shows five empty
charts. A reader who does not know to type a brand sees a broken row and no explanation.</div>

<div class="inshort"><span>In short</span>
Five dealer charts that work and answer different questions, and five model charts that stay empty until someone types a
brand into a box on another part of the canvas.</div>
""")

# ---------------------------------------------------------------- 30 CATEGORY
add('Section 17 · Page specification (4 of 14)', f"""
<div class="eyebrow">Section 17 · Page specification (4 of 14)</div>
<h1>Dash_Count: category and mix</h1>
<p class="deck">Five category charts and three mix doughnuts: the part of the dashboard that says what the book is made of.</p>

<figure>
<img src="figs/dash_cat.png" alt="Category charts">
<figcaption>Figure 5. The category row: 509 SUVs against 3 minivans, in count and in each of the four statuses.</figcaption>
<span class="src">Source: Dash_Count, rows 29-49; charts 12-16; ranges Count!J40:J46 with K, L, M, N and O</span>
</figure>

<table class="tight">
<tr><th style="width:22%">Category</th><th class="n">Count</th><th class="n">Sold</th><th class="n">Sell-through</th><th class="n">Profit</th></tr>
{''.join(f'<tr><td class="k">{k}</td><td class="n">{int(r.n):,}</td><td class="n">{int(r.sold):,}</td><td class="n">{r.st:.1f}%</td><td class="n">{money(r.profit)}</td></tr>' for k,r in cat.iterrows())}
</table>

<p>Two things fall out of the table that the charts do not say. The minivan category is three vehicles, so its 100%
sell-through and its 3-of-3 bar mean nothing. And the Electric category, 59 vehicles, is a body type in this workbook, not
a fuel: 83 vehicles run on electricity (section 13).</p>

<div class="inshort"><span>In short</span>
The clearest row on the dashboard: SUV is half the book and 46% of the profit, and the smallest categories are too small
to read anything into.</div>
""")

# ---------------------------------------------------------------- 31 TREND + COUNTRY
add('Section 17 · Page specification (5 of 14)', f"""
<div class="eyebrow">Section 17 · Page specification (5 of 14)</div>
<h1>Dash_Count: trend and country</h1>
<p class="deck">Three lines that answer "is it getting better" and "where does it come from", with a label that is wrong.</p>

<figure>
<img src="figs/dash_trend.png" alt="Trend lines">
<figcaption>Figure 6. Sales by month and by model year. July is the peak at 60; the year line falls from 2025 back to 2019.</figcaption>
<span class="src">Source: Dash_Count, rows 78-98; charts 17-18; ranges Count!AH22:AI33 and AG7:AI13</span>
</figure>

<figure>
<img src="figs/dash_country.png" alt="Country line">
<figcaption>Figure 7. The country line: five series over ten countries of origin, with the top country called out above it.</figcaption>
<span class="src">Source: Dash_Count, rows 101-131; chart 11; range Count!J22:O31</span>
</figure>

<p>The month line is flat within a band of 38 to 60 sales, which is what a 1,000-row sample looks like: no season worth
naming. The year line descends because the labels are generated from a fixed base, <span class="mono">2026-(ROW()-ROW(AG6))</span>,
and the data happens to span exactly the seven years that formula produces.</p>

<div class="callout"><b>"Top Country: Italy" is half wrong.</b> Japan has the most vehicles (113) and Italy the most sales
(68). The callout pairs Italy with 113, the count that belongs to Japan. The chart itself is correct; the label above it is
not (section 19).</div>

<div class="inshort"><span>In short</span>
Two honest trend lines with nothing seasonal in them, and a country chart that is right with a label above it that is not.</div>
""")

# ---------------------------------------------------------------- 32 COLOUR + STRAY
add('Section 17 · Page specification (6 of 14)', f"""
<div class="eyebrow">Section 17 · Page specification (6 of 14)</div>
<h1>Dash_Count: colour, service history and the stranded charts</h1>
<p class="deck">Five colour doughnuts, three service doughnuts, and two charts nobody will ever see.</p>

<div class="two">
<div style="flex:0 0 52mm">
<figure style="margin-top:1mm">
<img src="figs/dash_colour.png" alt="Colour doughnuts">
<figcaption>Figure 8. Three of the five colour doughnuts: sold, available, reserved.</figcaption>
<span class="src">Source: Dash_Count, columns 40-56; charts 32-34</span>
</figure>
</div>
<div>
<h3>What the colour charts say</h3>
<p>Orange leads the book at 77 vehicles, then White 74, Beige 72 and Black 72. Red sells best of the top group at 54
sales, which is the one genuinely useful thing in this block: colour is a buying decision, and a colour that sells is
worth stocking.</p>
<p>Five doughnuts repeat the same 15-name list for count, sold, available, reserved and in service. Two of them, count and
in service, sit at row 290: below the canvas, invisible in normal use, and only found by scrolling past the end of the
dashboard.</p>
<h3>Service history</h3>
<p>Three doughnuts show Full 33%, None 33% and Partial 35% of the book. "None" is the 328 blank cells relabelled
(section 13), so a third of the chart is an absence rather than a category.</p>
</div>
</div>

<figure>
<img src="figs/dash_stray.png" alt="Stranded charts">
<figcaption>Figure 9. The two charts anchored at row 290: Colors Count and Colors In Service, 85 rows below the canvas.</figcaption>
<span class="src">Source: Dash_Count, rows 290-335; charts 35-36</span>
</figure>

<div class="inshort"><span>In short</span>
A colour block that earns its place, a service block built on a blank third, and two charts anchored below the dashboard
where they cannot be seen.</div>
""")

# ---------------------------------------------------------------- 33 COUNT BRAND
add('Section 17 · Page specification (7 of 14)', f"""
<div class="eyebrow">Section 17 · Page specification (7 of 14)</div>
<h1>Count: the brand table</h1>
<p class="deck">The one table on the calculation sheet a reader can look at directly: 20 brands, five measures each.</p>

<div class="two">
<div style="flex:0 0 84mm">
<figure style="margin-top:1mm">
<img src="figs/count_brand.png" alt="Brand table">
<figcaption>Figure 10. The brand table, sorted by count, with the status split and the share row beneath it.</figcaption>
<span class="src">Source: Count, A4:G32</span>
</figure>
</div>
<div>
<h3>How it is built</h3>
<p>Column B is a LET formula that trims and de-duplicates the brand column, counts each brand with SUMPRODUCT, and sorts
the result by that count. The five measure columns are COUNTIFS over Car Data, and the totals row at row 32 sums them.</p>
<h3>What it says</h3>
<p>Mercedes leads on 60 vehicles but sells 33 of them (55%). Dodge leads on sell-through at 69.1% from 55 vehicles. The
bottom of the table is where the interesting reading is: Kia at 48.8% and Mazda at 47.5% are the two brands clearing
fewer than half their stock.</p>
<h3>What it does not say</h3>
<p>Count and sold are different denominators. A brand with 60 vehicles and 33 sales looks stronger than one with 40 and
19, and the table puts them in count order, so the reader has to compute the ratio in their head. The share row at
<span class="mono">C31:F32</span> gives the overall split, not a per-brand one.</p>
</div>
</div>

<div class="inshort"><span>In short</span>
A live brand table sorted by how much stock each brand carries, with sell-through left for the reader to work out.</div>
""")

# ---------------------------------------------------------------- 34 COUNT SEARCH
add('Section 17 · Page specification (8 of 14)', f"""
<div class="eyebrow">Section 17 · Page specification (8 of 14)</div>
<h1>Count: the search-driven table</h1>
<p class="deck">The second table on Count exists only to be filtered. It is what changes when someone types a brand.</p>

<div class="two">
<div style="flex:0 0 84mm">
<figure style="margin-top:1mm">
<img src="figs/count_search.png" alt="Search-driven table">
<figcaption>Figure 11. The filtered table at I4:N24 and, beneath it, the regional block it rebuilds from the rows that match.</figcaption>
<span class="src">Source: Count, I4:O32</span>
</figure>
</div>
<div>
<h3>How the search works</h3>
<p><span class="mono">Dash_Count!R1</span> holds whatever is typed. <span class="mono">Count!K1</span> copies it, and
<span class="mono">Count!I5</span> runs a LET that trims, upper-cases, tests the brand list with SUMPRODUCT, and returns the
brand in proper case, or an empty string if nothing matches. Everything downstream reads I5.</p>
<h3>What a bad entry does</h3>
<p>An unmatched brand returns an empty string, which makes every dependent formula return an empty cell, so the dashboard
goes blank rather than showing an error. That is a kind reading of a typo, and it is also why a reader who mistypes sees a
blank dashboard with no message saying why.</p>
<h3>The cost</h3>
<p>The filtered table and the eight distribution blocks all rebuild from FILTER and UNIQUE over ranges that run to row
10,002. Each keystroke in the search box recalculates all of them.</p>
</div>
</div>

<div class="inshort"><span>In short</span>
One typed cell drives a validated brand filter that blanks the report on a typo and recalculates 749 formulas on every
keystroke.</div>
""")

# ---------------------------------------------------------------- 35 COUNT DIST
add('Section 17 · Page specification (9 of 14)', f"""
<div class="eyebrow">Section 17 · Page specification (9 of 14)</div>
<h1>Count: the distribution blocks</h1>
<p class="deck">Eight blocks, each a list built from the rows, each carrying the same five columns: count and the four statuses.</p>

<figure>
<img src="figs/count_dist.png" alt="Distribution blocks">
<figcaption>Figure 12. Four of the eight distribution blocks: colour, transmission and fuel on the left, year, month and service history on the right.</figcaption>
<span class="src">Source: Count, Q6:AL47</span>
</figure>

<table class="tight">
<tr><th style="width:22%">Block</th><th style="width:18%">Range</th><th class="n" style="width:10%">Rows</th><th>What it feeds</th></tr>
<tr><td class="k">Transmission</td><td class="mono">Z6:AE11</td><td class="n">5</td><td>The transmission doughnut (chart 19)</td></tr>
<tr><td class="k">Fuel type</td><td class="mono">Z21:AE25</td><td class="n">3</td><td>The fuel doughnut (chart 20)</td></tr>
<tr><td class="k">Region</td><td class="mono">J9:O14</td><td class="n">5</td><td>The regional doughnut (chart 21)</td></tr>
<tr><td class="k">Colour</td><td class="mono">R23:W39</td><td class="n">15</td><td>Five colour doughnuts (charts 32-36)</td></tr>
<tr><td class="k">Service history</td><td class="mono">Z37:AE41</td><td class="n">3</td><td>Three service doughnuts (charts 27-29)</td></tr>
<tr><td class="k">Year</td><td class="mono">AG6:AL14</td><td class="n">7</td><td>The year line (chart 18)</td></tr>
<tr><td class="k">Month</td><td class="mono">AH19:AI34</td><td class="n">12</td><td>The month line (chart 17)</td></tr>
<tr><td class="k">Dealer</td><td class="mono">R47:W58</td><td class="n">10</td><td>Five dealer charts (charts 6-10)</td></tr>
<tr><td class="k">Country</td><td class="mono">J21:O32</td><td class="n">10</td><td>The country line (chart 11)</td></tr>
<tr><td class="k">Category</td><td class="mono">J39:O47</td><td class="n">7</td><td>Five category charts (charts 12-16)</td></tr>
</table>

<div class="callout"><b>The blocks are the workbook's real strength.</b> Each one is a small, self-describing table with the
same shape, built from the rows rather than typed, and each one is the single source for the charts that read it. If a
reader wants to know what a chart will show before looking at it, this page is where to look.</div>

<div class="inshort"><span>In short</span>
Ten blocks in one shape, each built from the rows and each feeding named charts, which is the most disciplined part of the
workbook.</div>
""")

# ---------------------------------------------------------------- 36 COUNT SUMMARY
add('Section 17 · Page specification (10 of 14)', f"""
<div class="eyebrow">Section 17 · Page specification (10 of 14)</div>
<h1>Count: the summary answers block</h1>
<p class="deck">Twenty cells that answer the questions a reader asks out loud, and the four of them that are wrong.</p>

<figure>
<img src="figs/count_summary.png" alt="Summary answers">
<figcaption>Figure 13. The summary block: top model, top brand, top country, the money totals, and the top three colours.</figcaption>
<span class="src">Source: Count, Q60:W90</span>
</figure>

<table class="tight">
<tr><th style="width:30%">Answer</th><th style="width:20%">Cell</th><th style="width:26%">What it returns</th><th>What is true</th></tr>
<tr><td class="k">Most expensive model</td><td class="mono">AC61</td><td>Model 3</td><td>Porsche 911, at 156,800</td></tr>
<tr><td class="k">Top country by count</td><td class="mono">Z73:Z74</td><td>Italy, 113</td><td>Japan, 113; Italy has 110</td></tr>
<tr><td class="k">Top category</td><td class="mono">AB69</td><td>Sedan</td><td>SUV, 509, if the question is the whole book</td></tr>
<tr><td class="k">Top model</td><td class="mono">AA69</td><td>S-Class</td><td>Cybertruck, 17, if the question is the whole book</td></tr>
<tr><td class="k">Top brand</td><td class="mono">Z69</td><td>Mercedes</td><td>Correct: 60 vehicles</td></tr>
<tr><td class="k">Top dealer</td><td class="mono">AC69</td><td>CarWorld</td><td>StarDrive, 114, if the question is the whole book</td></tr>
<tr><td class="k">Total profit</td><td class="mono">Q83</td><td>18,255,600</td><td>9,127,800</td></tr>
<tr><td class="k">Profit margin</td><td class="mono">V83</td><td>66.7%</td><td>{F['margin']:.1f}%</td></tr>
</table>

<p>The three "top" answers that look wrong are answering a narrower question than their labels suggest: they return the
top model, category and dealer <i>within the top brand</i>, which is a reasonable thing to compute and a misleading thing to
label "top category". The two money cells are a different problem: they are simply wrong.</p>

<div class="inshort"><span>In short</span>
A useful block of answers with three labels that hide their scope and two totals that double what they should be.</div>
""")

# ---------------------------------------------------------------- 37 PIVOT PAGE
add('Section 17 · Page specification (11 of 14)', f"""
<div class="eyebrow">Section 17 · Page specification (11 of 14)</div>
<h1>Pivot: the PivotTable page</h1>
<p class="deck">The one place where price, cost and profit sit side by side by status, over nine models.</p>

<figure>
<img src="figs/pivot.png" alt="PivotTable">
<figcaption>Figure 14. PivotTable7: brand, model and category down the rows, status across the columns, four values in each.</figcaption>
<span class="src">Source: Pivot, A12:U82; PivotTable7 over the Excel Data Model</span>
</figure>

<table class="tight">
<tr><th style="width:34%">Reading the table</th><th>What it shows</th></tr>
<tr><td class="k">Rows</td><td>Brand, then model, then category: BMW M3, M5, Chevrolet Camaro, Dodge Challenger, Charger, Ford Mustang, Mercedes AMG GT, Porsche 911, Subaru WRX</td></tr>
<tr><td class="k">Columns</td><td>Status, four values, each with its own Sum of Profit, Price, Cost and Engine</td></tr>
<tr><td class="k">Grand total, sold</td><td>Profit 1,068,500 on price 3,205,300 and cost 2,136,800</td></tr>
<tr><td class="k">Grand total, all statuses</td><td>Profit 1,068,500; price 5,164,100; cost 3,423,600</td></tr>
</table>

<p>The table is well built and it is the only view in the workbook where a reader can see that profit is zero on every
non-sold status, which is the Profit column's formula made visible. Its scope is the problem: nine models, all Sports, 65
of the 1,000 rows. Section 17 sets out what that means for the claim on Main that it powers the dashboard.</p>

<div class="inshort"><span>In short</span>
A properly built PivotTable on a filtered model table, showing the zero-profit-on-unsold rule better than any chart does.</div>
""")

# ---------------------------------------------------------------- 38 FEASIBILITY PAGE
add('Section 17 · Page specification (12 of 14)', f"""
<div class="eyebrow">Section 17 · Page specification (12 of 14)</div>
<h1>Feasibility $: the page as it stands</h1>
<p class="deck">A title, a search box, twenty brands and five columns waiting for measures.</p>

<figure>
<img src="figs/feas.png" alt="Feasibility sheet">
<figcaption>Figure 15. The Feasibility sheet as the workbook opens: the brand list is live and the five measure columns are empty.</figcaption>
<span class="src">Source: Feasibility $, A1:R24</span>
</figure>

<table class="tight">
<tr><th style="width:30%">Part</th><th>State</th></tr>
<tr><td class="k">Brand list, B5:B24</td><td>Live. Sorted by count: Mercedes 60, Tesla 59, Genesis 58, down to Hyundai 35</td></tr>
<tr><td class="k">Row numbers, A5:A24</td><td>Live. Counted with ROW() and blank when the brand beside it is blank</td></tr>
<tr><td class="k">Count, Sold, Available, Reserved, In Service</td><td>Headers only. No formula under any of them</td></tr>
<tr><td class="k">Search box, L1:N2</td><td>Present. No formula in the workbook reads it</td></tr>
</table>

<p>The brand list is the interesting half. It is a LET formula that trims non-breaking spaces and line breaks out of the
brand column, de-duplicates it, counts every brand with MAP and LAMBDA, and sorts by that count. That is the most advanced
formula in the workbook, and it works. What it does not do is the five columns of arithmetic the sheet is named for.</p>

<div class="callout"><b>What it would take.</b> Five COUNTIFS per row keyed on the brand in column B, one per measure, and
the sheet becomes a brand scorecard. The search box would then need one more formula to filter the list by what is typed
into it. Both are small, and both are changes to this sheet alone.</div>

<div class="inshort"><span>In short</span>
The workbook's most advanced formula producing a brand list, surrounded by five empty measures and a search box that
nothing reads.</div>
""")

# ---------------------------------------------------------------- 39 CAR DATA
add('Section 17 · Page specification (13 of 14)', f"""
<div class="eyebrow">Section 17 · Page specification (13 of 14)</div>
<h1>Car Data: the source table</h1>
<p class="deck">One thousand rows, twenty-four fields, and a profit formula repeated on every one of them.</p>

<figure>
<img src="figs/cardata_top.png" alt="Car Data top rows">
<figcaption>Figure 16. The header row and the first rows of Car Data, with the table banner above them.</figcaption>
<span class="src">Source: Car Data, A1:X14</span>
</figure>

<table class="tight">
<tr><th style="width:26%">Property</th><th>Value</th></tr>
<tr><td class="k">Table</td><td>Table3, <span class="mono">A2:X1004</span>, so the totals rows are inside the table</td></tr>
<tr><td class="k">Data rows</td><td>3 to 1002, one per vehicle, ID 1 to 1,000</td></tr>
<tr><td class="k">Formulas</td><td>1,010: the Profit column on every row, plus ten totals cells in rows 1003 and 1004</td></tr>
<tr><td class="k">Freeze panes</td><td><span class="mono">A3</span>, so the header row stays visible when scrolling</td></tr>
<tr><td class="k">Conditional formats</td><td>4, none of which change a value</td></tr>
<tr><td class="k">Sort order</td><td>None applied: the rows are in ID order, which is the order they were generated</td></tr>
</table>

<p>The Profit formula is the one piece of business logic in the data layer: <span class="mono">=IF(O3="Sold",L3-M3,0)</span>.
It is correct, and it is also the reason a reader cannot ask "what would this car earn if it sold": the answer is stored as
zero until it does.</p>

<div class="inshort"><span>In short</span>
A clean, complete, unsorted table of 1,000 vehicles with one business rule, expressed as a formula on every row.</div>
""")

# ---------------------------------------------------------------- 40 CAR DATA TOTALS
add('Section 17 · Page specification (14 of 14)', f"""
<div class="eyebrow">Section 17 · Page specification (14 of 14)</div>
<h1>Car Data: the two totals rows</h1>
<p class="deck">The single most consequential detail in the workbook: two rows of totals, both inside the table, one of them double.</p>

<figure>
<img src="figs/cardata_totals.png" alt="Car Data totals rows">
<figcaption>Figure 17. The bottom of Car Data: the last data rows, then the sum row at 1003, then the subtotal row at 1004.</figcaption>
<span class="src">Source: Car Data, A991:X1004</span>
</figure>

<table class="tight">
<tr><th style="width:22%">Row</th><th style="width:30%">Formula</th><th class="n" style="width:16%">Price</th><th class="n" style="width:16%">Cost</th><th class="n">Profit</th></tr>
<tr><td class="k">1003</td><td class="mono">SUM(L3:L1002), SUM(M3:M1002), SUM(N3:N1002)</td><td class="n">48,110,900</td><td class="n">32,119,500</td><td class="n">9,127,800</td></tr>
<tr><td class="k">1004</td><td class="mono">SUBTOTAL(109,Table3[...])</td><td class="n">96,221,800</td><td class="n">64,239,000</td><td class="n">18,255,600</td></tr>
</table>

<p>Row 1003 is right. Row 1004 is exactly twice row 1003, because <span class="mono">Table3</span> now contains row 1003 and
the SUBTOTAL adds it a second time. The intent behind 1004 is sound, since a SUBTOTAL follows a filter where a SUM does
not, but it cannot be achieved by putting the SUBTOTAL inside the table it subtotals.</p>

<div class="callout"><b>Where the doubling travels.</b> <span class="mono">Count!Q83</span> sums
<span class="mono">N3:N1003</span>, catching row 1003; the margin at <span class="mono">V83</span> divides that by revenue
and lands on 66.7%; the dashboard prints it as 67% in a doughnut. Three cells and one card, all wrong, from one row that
should not be in the table.</div>

<div class="inshort"><span>In short</span>
A correct sum row, a subtotal row that doubles it, and one formula on Count that reaches one row too far, which is where
the 67% on the dashboard comes from.</div>
""")

# ---------------------------------------------------------------- 41 DIVIDER
PAGES.append(('', """<div class="page" style="padding:0"><div class="divider">
<div class="top"><div>Car Inventory &amp; Sales</div><div>CIS-AD-01</div></div>
<div class="inner"><div class="num">03</div><h1>Assurance</h1>
<div class="deck">The inventory of every chart and every formula, the manifest of the file as received,
and the method for checking any number in this document against the workbook.</div></div></div></div>"""))

# ---------------------------------------------------------------- 42-43 CHART INVENTORY
CHARTS = [
 (1,'Count &amp; Model','Bar','Count!R7:R16, S7:S18','Rows 151-205','How many of each model are in the book'),
 (2,'Sold By Model','Bar','Count!R7:R18, T7:T18','Rows 151-205','Which models have sold'),
 (3,'Available By Model','Bar','Count!R7:R18, U7:U18','Rows 151-205','Which models are still on the list'),
 (4,'Reserved By Model','Bar','Count!R7:R18, V7:V18','Rows 151-205','Which models are held for a buyer'),
 (5,'In Service By Model','Bar','Count!R7:R18, W7:W18','Rows 151-205','Which models are in the workshop'),
 (6,'Sold By Dealer','Bar','Count!R48:R57, T48:T57','Rows 51-77','Which dealer clears the most stock'),
 (7,'Available By Dealer','Bar','Count!R48:R57, U48:U57','Rows 51-77','Where unsold stock is concentrated'),
 (8,'Reserved By Dealer','Bar','Count!R48:R57, V48:V57','Rows 51-77','Which dealer holds the reservations'),
 (9,'Count By Dealer','Bar','Count!R48:R57, S48:S57','Rows 51-77','How big each dealer book is'),
 (10,'Dealer In Service','Bar','Count!R48:R57, W48:W57','Rows 51-77','Which dealer has cars in the workshop'),
 (11,'Country-Distribution','Line','Count!J22:J31, K:O 22:31','Rows 101-131','Origin mix across five measures'),
 (12,'Count By Category','Bar','Count!J40:J46, K40:K46','Rows 29-49','What the book is made of'),
 (13,'Sold By Category','Bar','Count!J40:J46, L40:L46','Rows 29-49','Which body types sell'),
 (14,'Available By Category','Bar','Count!J40:J46, M40:M46','Rows 29-49','Which body types sit'),
 (15,'Reserved By Category','Bar','Count!J40:J46, N40:N46','Rows 29-49','Which body types are held'),
 (16,'Category By In Service','Bar','Count!J40:J46, O40:O46','Rows 29-49','Which body types need work'),
 (17,'Count Distribution -Month - Sold','Line','Count!AH22:AH33, AI22:AI33','Rows 78-98','How sales move through the year'),
 (18,'Count Distribution -Years = Sold','Line','Count!AG7:AG13, AI7:AI13','Rows 78-98','How sales move across model years'),
 (19,'Transmission','Doughnut','Count!Z7:Z11, AA7:AA11','Rows 20-25','Gearbox mix'),
 (20,'Fuel Type','Doughnut','Count!Z22:Z24, AA22:AA24','Rows 20-25','Petrol, electric, hybrid split'),
 (21,'Regional','Doughnut','Count!J10:J14, K10:K14','Rows 21-25','Sales region split'),
 (22,'(status share, available)','Doughnut','Count!L57:M57','KPI band','Available as a share of the book'),
 (23,'(status share, sold)','Doughnut','Count!L56:M56','KPI band','Sold as a share of the book'),
 (24,'(status share, reserved)','Doughnut','Count!L58:M58','KPI band','Reserved as a share of the book'),
 (25,'(status share, in service)','Doughnut','Count!L59:M59','KPI band','In service as a share of the book'),
 (26,'(rating gauge)','Doughnut','Count!AA57:AB57','KPI band','A filter indicator labelled "Avr Rate"'),
 (27,'(service share, full)','Doughnut','Count!AA51:AB51','Rows 20-24','Share with full service history'),
 (28,'(service share, none)','Doughnut','Count!AA52:AB52','Rows 20-24','Share with no service history'),
 (29,'(service share, partial)','Doughnut','Count!AA53:AB53','Rows 20-24','Share with partial history'),
 (30,'(profit margin)','Doughnut','Count!V83:W83','Rows 3-17','Margin, shown at twice its value'),
 (31,'(brand share)','Doughnut','Count!J6:K6','Rows 31-37','Selected brand as a share of all brands'),
 (32,'Colors Sold','Doughnut','Count!R24:R38, T24:T38','Rows 32-46','Which colours sell'),
 (33,'Colors Available','Doughnut','Count!R24:R38, U24:U38','Rows 46-57','Which colours sit'),
 (34,'Colors Reserved','Doughnut','Count!R24:R38, V24:V38','Rows 59-77','Which colours are held'),
 (35,'Colors Count','Doughnut','Count!R24:R38, S24:S38','Row 290, outside','Colour mix of the whole book'),
 (36,'Colors In Service','Doughnut','Count!R24:R38, W24:W38','Row 290, outside','Colour mix in the workshop'),
]
def chart_page(sub, rows, idx):
    body=''.join(f'<tr><td class="n">{n}</td><td class="k">{t}</td><td>{ty}</td><td class="mono" style="font-size:6.6pt">{rng}</td><td>{loc}</td><td>{q}</td></tr>' for n,t,ty,rng,loc,q in rows)
    return f"""
<div class="eyebrow">Section 18 · Chart inventory ({sub})</div>
<h1>Chart inventory</h1>
<p class="deck">All 36 charts, with the range each one reads. A chart not listed here does not exist in the workbook.</p>
<table class="tight">
<tr><th class="n" style="width:5%">No</th><th style="width:19%">Title as shown</th><th style="width:9%">Type</th><th style="width:22%">Source range</th><th style="width:13%">Where it sits</th><th>Question it answers</th></tr>
{body}
</table>

<div class="inshort"><span>In short</span>
{'Eighteen of 36: five model charts, five dealer charts and eight mix charts, with the range behind each.' if idx==1 else 'The remaining 18: category, trend, status shares, service history, colour, and two that sit outside the canvas.'}</div>
"""
PAGES.append(('Section 18 · Chart inventory (1 of 2)', chart_page('1 of 2', CHARTS[:18], 1)))
PAGES.append(('Section 18 · Chart inventory (2 of 2)', chart_page('2 of 2', CHARTS[18:], 2)))

# ---------------------------------------------------------------- 44-45 FORMULA INDEX
FORM = [
 ('Car Data','N3:N1002','=IF(O3="Sold",L3-M3,0)','Realised profit on a sold row, zero otherwise'),
 ('Car Data','B1003','=SUBTOTAL(103,Table3[Brand])','Counts visible rows, follows a filter'),
 ('Car Data','L1003','=SUM(L3:L1002)','Total list value of all 1,000 vehicles'),
 ('Car Data','M1003','=SUM(M3:M1002)','Total cost of all 1,000 vehicles'),
 ('Car Data','N1003','=SUM(N3:N1002)','Total realised profit, 9,127,800'),
 ('Car Data','L1004','=SUBTOTAL(109,Table3[Price ($)])','Subtotal inside the table: double counts row 1003'),
 ('Main','B8',"='Car Data'!B1003",'Total vehicles on the cover'),
 ('Main','D8','=COUNTIF(\'Car Data\'!O3:O1002,"Sold")','Sold vehicles on the cover'),
 ('Main','F8','=SUMIF(\'Car Data\'!O3:O1002,"Sold",\'Car Data\'!L3:L1002)','Revenue on the cover'),
 ('Main','H8',"='Car Data'!N1003",'Profit on the cover'),
 ('Count','B5','=LET(b,TRIM(...),u,UNIQUE(FILTER(...)),c,MAP(u,LAMBDA(...)),SORTBY(u,c,-1))','The 20 brands, sorted by count'),
 ('Count','C5','=COUNTIF(\'Car Data\'!$B$3:$B$10002,$B5)','Vehicles per brand'),
 ('Count','D5','=COUNTIFS(Brand,$B5,Status,"Sold")','Sold per brand'),
 ('Count','I5','=IF($K$1="","All",LET(...))','Validates the typed brand and returns proper case'),
 ('Count','J5','=IF($I$5="All",SUM(C5:C24),COUNTIFS(...))','Total vehicles for the current filter'),
 ('Count','K5','=IF($I$5="All",SUM(D5:D24),COUNTIFS(...))','Total sold for the current filter'),
 ('Count','L56','=IFERROR(K56/$J$5,0)','Sold as a share of the book, 57.5%'),
 ('Count','M56','=100%-L56','Everything not sold, 42.5%'),
 ('Count','J22','=UNIQUE(FILTER(\'Car Data\'!T3:T10002,...))','The country list, built from the rows'),
 ('Count','R24','=UNIQUE(FILTER(\'Car Data\'!F3:F10002,...))','The 15-colour list'),
 ('Count','J40','=UNIQUE(FILTER(TRIM(\'Car Data\'!E3:E10002),...))','The category list'),
 ('Count','K22','=COUNTIFS(\'Car Data\'!T3:T10002,J22)','Vehicles per country'),
 ('Count','L22','=COUNTIFS(Country,J22,Status,"Sold")','Sold per country'),
 ('Count','AI22','=COUNTIFS(Status,"Sold",Month,AH22[,Year,Y1])','Sold per month, optionally filtered by year'),
 ('Count','AG7','=IF($I$5="","",2026-(ROW()-ROW(Count!$AG$6)))','Year labels, generated from a fixed 2026'),
 ('Count','Q83','=IF($I$5="All",SUM(\'Car Data\'!N3:N1003),...)','Total profit: range runs one row too far'),
 ('Count','S83','=SUMIFS(Profit,Status,"Sold")/COUNTIFS(Status,"Sold")','Average profit, 15,874'),
 ('Count','T83','=SUMIFS(Cost,Status,"Sold")+SUMIFS(Profit,Status,"Sold")','Revenue, as cost plus profit'),
 ('Count','U83','=T83/COUNTIFS(Status,"Sold")','Average sale price, 47,592'),
 ('Count','V83','=IF(I5="","",Q83/T83)','Profit margin, 66.7% because Q83 is doubled'),
 ('Count','W83','=1-V83','The remainder, 33.3%'),
 ('Count','Z69','=IF(I5="All",B5,I5)','Top brand by count'),
 ('Count','AA69','=INDEX(Model,MATCH(MAX(COUNTIFS(Brand,$Z$69,Model,...)),...))','Top model within the top brand'),
 ('Count','AB69','=INDEX(Category,MATCH(MAX(COUNTIFS(Brand,$Z$69,Category,...)),...))','Top category within the top brand'),
 ('Count','AC61','=INDEX(Model,MATCH(MAX(Price),L3:L1002,0))','Most expensive model: 911'),
 ('Count','AD61','=IF($I$5="All",MAX(Year),...)','Latest model year, 2025'),
 ('Count','Z73','=INDEX(J22:J31,MATCH(AA74,L22:L31,0))','Country with the most sales: Italy'),
 ('Count','Z74','=MAX(K22:K31)','Highest count: 113, which belongs to Japan'),
 ('Count','J65','=COUNTA(UNIQUE(FILTER(Model,...)))','145 models'),
 ('Count','K65','=COUNTA(ANCHORARRAY(B5))','20 brands'),
 ('Feasibility $','B5','=LET(b,TRIM(SUBSTITUTE(...)),u,UNIQUE(FILTER(...)),c,MAP(...),SORTBY(u,c,-1))','Brand list sorted by count'),
 ('Feasibility $','A5','=IF($B5="","",ROW()-ROW($A$4))','Row number, blank when the brand is blank'),
 ('Dash_Count','AB1','=TODAY()','The date the canvas was opened'),
 ('Dash_Count','AF1','=TEXT(NOW(),"hh:mm:ssAM/PM")','The clock in the header'),
 ('Dash_Count','ED43','=RANDBETWEEN(1,100)','A volatile cell that serves no visible purpose'),
 ('Dash_Count','B145','="Model Distribution - "&UPPER(R1)','Title of the model block, from the search box'),
]
def form_page(sub, rows, idx):
    body=''.join(f'<tr><td class="k">{s}</td><td class="mono" style="font-size:.92em">{c}</td><td class="mono" style="font-size:.9em">{f}</td><td>{d}</td></tr>' for s,c,f,d in rows)
    return f"""
<div class="eyebrow">Section 19 · Formula index ({sub})</div>
<h1>Formula index</h1>
<p class="deck">The calculations that matter, by sheet and cell, with what each one computes. Long formulas are abbreviated at the ellipsis.</p>
<table class="fi">
<tr><th style="width:12%">Sheet</th><th style="width:15%">Cell</th><th style="width:40%">Formula</th><th style="width:33%">What it computes</th></tr>
{body}
</table>
{'<div class="leftout"><b>What this index leaves out.</b> The workbook holds 1,788 formulas; 46 are here. The rest are the chart series references (36 charts, each pointing at a range on Count or Car Data), the roughly 1,600 COUNTIFS cells that fill the distribution blocks row by row, the hidden Power Query names, the conditional-formatting rules and the eight ink annotations. They follow the same pattern as the cells above, and none of them carries a number the document quotes.</div>' if idx==2 else ''}
<div class="inshort"><span>In short</span>
{'Twenty-five of 46 calculations in the order a reader would audit them: the data layer, the links to the cover, then Count.' if idx==1 else 'The remaining 21: the rest of Count, both Feasibility cells, and the four canvas cells, three of them volatile.'}</div>
"""
PAGES.append(('Section 19 · Formula index (1 of 2)', form_page('1 of 2', FORM[:25], 1)))
PAGES.append(('Section 19 · Formula index (2 of 2)', form_page('2 of 2', FORM[25:], 2)))

# ---------------------------------------------------------------- 46 MANIFEST
add('Section 20 · File manifest', f"""
<div class="eyebrow">Section 20 · File manifest</div>
<h1>File manifest: the archive as received</h1>
<p class="deck">One file arrived. This is what is inside it, down to the byte.</p>

<table>
<tr><th style="width:44%">Part</th><th class="n" style="width:18%">Size</th><th>Note</th></tr>
<tr><td class="k">file-490a9181.bin (as received)</td><td class="n">563,850 bytes</td><td>A deflated zip holding one folder and one workbook</td></tr>
<tr><td class="k">CAR INVENTORY &amp; SALES/</td><td class="n">0 bytes</td><td>The folder, dated 9 December 2026</td></tr>
<tr><td class="k">Car_Sales_Data_Dashboard_FIXED.xlsx</td><td class="n">1,097,671 bytes</td><td>The workbook; 563,390 bytes deflated; dated 19 August 2026</td></tr>
<tr><td class="k">MD5 of the workbook</td><td class="n">ca02dd72…</td><td>ca02dd724e40708bf64e4544b51ac0e3</td></tr>
</table>

<h2>Properties recorded in the file</h2>
<table class="tight">
<tr><th style="width:34%">Property</th><th>Value</th></tr>
<tr><td class="k">Creator</td><td class="mono">openpyxl</td></tr>
<tr><td class="k">Last modified by</td><td class="mono">adhas</td></tr>
<tr><td class="k">Created</td><td>11 June 2026, 01:18:48 UTC</td></tr>
<tr><td class="k">Last modified</td><td>19 August 2026, 19:03:59 UTC</td></tr>
<tr><td class="k">Last printed</td><td>23 June 2026, 12:37:45 UTC</td></tr>
<tr><td class="k">Application</td><td>Microsoft Excel 16.0300</td></tr>
<tr><td class="k">Pivot cache refreshed</td><td>19 August 2026, by <span class="mono">adhas</span></td></tr>
</table>

<h2>What the parts of the file hold</h2>
<table class="tight">
<tr><th style="width:30%">Part</th><th class="n" style="width:10%">Count</th><th>Detail</th></tr>
<tr><td class="k">Worksheets</td><td class="n">6</td><td>Dash_Count, Pivot, Feasibility $, Count, Car Data, Main</td></tr>
<tr><td class="k">Charts</td><td class="n">36</td><td>15 bar, 3 line, 18 doughnut, each with its own style and colour part</td></tr>
<tr><td class="k">Pivot caches and tables</td><td class="n">1 / 1</td><td>One cache on the Data Model, one PivotTable</td></tr>
<tr><td class="k">Connections</td><td class="n">5</td><td>One Data Model, three to an external workbook, one to a range on Count</td></tr>
<tr><td class="k">Tables</td><td class="n">2</td><td>Table3 on Car Data, a one-row table on Count</td></tr>
<tr><td class="k">Images</td><td class="n">8</td><td>PNG artwork, no data</td></tr>
<tr><td class="k">Ink annotations</td><td class="n">8</td><td>Saved pen strokes on the canvas</td></tr>
<tr><td class="k">Theme overrides</td><td class="n">30</td><td>One per chart, carrying its palette</td></tr>
<tr><td class="k">Defined names</td><td class="n">4</td><td>All four hidden, all four Power Query plumbing</td></tr>
</table>

<div class="inshort"><span>In short</span>
One workbook of 1,097,671 bytes created by a script in June and last touched in August, with 36 charts, one pivot, and
four connections to a file that is not here.</div>
""")

# ---------------------------------------------------------------- 47 SHEET INVENTORY
add('Section 21 · Sheet inventory', f"""
<div class="eyebrow">Section 21 · Sheet inventory</div>
<h1>Sheet inventory</h1>
<p class="deck">Every sheet with its extent, its formulas, its charts and its formatting, so a reader knows what to expect before opening it.</p>

<table class="tight">
<tr><th style="width:15%">Sheet</th><th style="width:12%">Extent</th><th class="n" style="width:9%">Formulas</th><th class="n" style="width:8%">Charts</th><th class="n" style="width:8%">Merges</th><th class="n" style="width:8%">Cond. fmt</th><th>Notes</th></tr>
<tr><td class="k">Dash_Count</td><td class="mono">A1:ED373</td><td class="n">4</td><td class="n">36</td><td class="n">9</td><td class="n">0</td><td>15 non-empty cells and 60 shapes; the rest is canvas</td></tr>
<tr><td class="k">Pivot</td><td class="mono">A6:U82</td><td class="n">0</td><td class="n">0</td><td class="n">0</td><td class="n">0</td><td>One PivotTable, no formulas of its own</td></tr>
<tr><td class="k">Feasibility $</td><td class="mono">A1:P24</td><td class="n">21</td><td class="n">0</td><td class="n">3</td><td class="n">1</td><td>Brand list and five empty measure columns</td></tr>
<tr><td class="k">Count</td><td class="mono">A1:CL90</td><td class="n">749</td><td class="n">0</td><td class="n">14</td><td class="n">17</td><td>486 COUNTIFS, 19 FILTER, 12 UNIQUE, one Excel table</td></tr>
<tr><td class="k">Car Data</td><td class="mono">A1:X1004</td><td class="n">1,010</td><td class="n">0</td><td class="n">1</td><td class="n">4</td><td>Table3 A2:X1004; two totals rows inside the table</td></tr>
<tr><td class="k">Main</td><td class="mono">B2:I17</td><td class="n">4</td><td class="n">0</td><td class="n">23</td><td class="n">0</td><td>Cover and guide; the most merged sheet in the file</td></tr>
<tr><td class="k">Total</td><td class="mono">6 sheets</td><td class="n">1,788</td><td class="n">36</td><td class="n">50</td><td class="n">22</td><td>1,000 data rows, 145 models, 20 brands</td></tr>
</table>

<h2>Two things this table makes visible</h2>
<p>First, the formula weight is all in two sheets: 1,010 on Car Data and 749 on Count. Everything else is decoration or a
single table. Second, Dash_Count has four formulas in 134 columns: the canvas is pictures, and every picture is reading a
cell somewhere else. That separation is the workbook's best structural decision, because it means the numbers can be
audited on Count without touching a chart.</p>

<div class="inshort"><span>In short</span>
1,788 formulas concentrated on two sheets, 36 charts on a canvas that holds almost no formulas, and 50 merged ranges
across the file.</div>
""")

# ---------------------------------------------------------------- 48 FIXED
add('Section 22 · Provenance', f"""
<div class="eyebrow">Section 22 · Provenance</div>
<h1>What "FIXED" records, and what it does not</h1>
<p class="deck">The file is called FIXED, which implies an earlier version had a defect. This page says what the file can and cannot tell us about it.</p>

<p>The name <span class="mono">Car_Sales_Data_Dashboard_FIXED.xlsx</span> suggests a repair. The workbook itself carries no
record of one: no changelog sheet, no cell comment, no version history, no named range or hidden sheet describing a fix.
There are eight ink annotations saved on the canvas, but they are strokes, not notes, and they carry no text.</p>

<table class="tight">
<tr><th style="width:34%">Evidence a repair would leave</th><th style="width:14%">Present?</th><th>What we find instead</th></tr>
<tr><td class="k">A changelog or notes sheet</td><td>No</td><td>Six sheets, none of them documentation</td></tr>
<tr><td class="k">Cell comments</td><td>No</td><td>Zero comments in the whole workbook</td></tr>
<tr><td class="k">Revision history</td><td>No</td><td>The file records a creation and a last modification, nothing between</td></tr>
<tr><td class="k">A second copy of the data</td><td>No</td><td>One table, one pivot cache, no staging sheet</td></tr>
<tr><td class="k">Leftover formulas pointing at a deleted range</td><td>No</td><td>No #REF! anywhere in the file</td></tr>
</table>

<div class="callout"><b>So this document does not say what was fixed, because the file does not.</b> What it can say is what
is still wrong: the four data defects in section 13 and the five reconciliations in section 19 are all present in the
version called FIXED. If the repair was to the dashboard's layout, it succeeded and left no trace. If it was to the
numbers, it did not reach the profit total.</div>

<div class="inshort"><span>In short</span>
The name promises a repair and the file records none, so the document describes what is there rather than guessing at what
changed.</div>
""")

# ---------------------------------------------------------------- 49 DELIVERY
add('Section 23 · Delivery', f"""
<div class="eyebrow">Section 23 · Delivery</div>
<h1>Delivery, deployment and roadmap</h1>
<p class="deck">How the workbook is handed over, what a reader needs to open it, and the order the remaining work should go in.</p>

<h2>What ships</h2>
<table class="tight">
<tr><th style="width:32%">Artefact</th><th>What it is for</th></tr>
<tr><td class="k">Car_Sales_Data_Dashboard_FIXED.xlsx</td><td>The workbook: data, counts, pivot, brand list and dashboard</td></tr>
<tr><td class="k">This document</td><td>The analysis and design record, 50 pages, with the reconciliation and the risk register</td></tr>
<tr><td class="k">Repository</td><td>The workbook, this document and a rendered cover image, with the README leading on the document</td></tr>
</table>

<h2>What a reader needs</h2>
<p>Excel 365 on Windows or Mac. The brand list and the search box use LET, FILTER, UNIQUE and SORTBY, which older versions
and other spreadsheet applications do not have; on those, two sheets show #NAME? and the dashboard's brand filter stops
working. Nothing needs to be installed, refreshed or connected: the workbook is self-contained except for the pivot's
source connections, which point at a file that does not ship with it.</p>

<h2>The order the remaining work should go in</h2>
<table class="tight">
<tr><th class="n" style="width:6%">No</th><th style="width:34%">Change</th><th>Why it comes at this point in the order</th></tr>
<tr><td class="n">1</td><td class="k">Move the two totals rows out of Table3</td><td>Fixes the doubling at its source, so every downstream figure corrects itself</td></tr>
<tr><td class="n">2</td><td class="k">Point Count!Q83 at N3:N1002</td><td>One range; corrects the margin to {F['margin']:.1f}% and the doughnut with it</td></tr>
<tr><td class="n">3</td><td class="k">Correct the two money cards to millions</td><td>They are typed text and will not follow the data</td></tr>
<tr><td class="n">4</td><td class="k">Fill the five Feasibility measures</td><td>Turns a brand list into the scorecard the sheet is named for</td></tr>
<tr><td class="n">5</td><td class="k">Give Sale Month a year, or rename it</td><td>Until then no time series in the workbook can be trusted</td></tr>
<tr><td class="n">6</td><td class="k">Repoint or relabel the PivotTable</td><td>Either all 1,000 rows or a title that says sports cars</td></tr>
<tr><td class="n">7</td><td class="k">Move the two stranded charts onto the canvas</td><td>Cosmetic, and the cheapest win on the list</td></tr>
</table>

<div class="inshort"><span>In short</span>
One workbook, one document, Excel 365 required, and seven changes in an order where the first two clear the numbers and
the rest improve the reading.</div>
""")

# ---------------------------------------------------------------- 50 APPENDIX
add('Appendix A · Verification', f"""
<div class="eyebrow">Appendix A · Verification</div>
<h1>Appendix: verify any number in ten minutes</h1>
<p class="deck">Six steps that reproduce every figure in this document from the workbook alone.</p>

<table>
<tr><th class="n" style="width:6%">Step</th><th style="width:30%">Do this</th><th>What you should see</th></tr>
<tr><td class="n">1</td><td class="k">Open Car Data and check the last data row</td><td>Row 1002 holds ID 1000. Row 1003 is a SUM row and row 1004 is a SUBTOTAL row</td></tr>
<tr><td class="n">2</td><td class="k">Read <span class="mono">L1003, M1003, N1003</span></td><td>48,110,900 / 32,119,500 / 9,127,800: the whole book at list, at cost, and its realised profit</td></tr>
<tr><td class="n">3</td><td class="k">Filter Status to Sold and read the same three cells</td><td>They do not move: these are SUMs, not SUBTOTALs, so they ignore the filter</td></tr>
<tr><td class="n">4</td><td class="k">Compare <span class="mono">N1003</span> with <span class="mono">Count!Q83</span></td><td>9,127,800 against 18,255,600. Click Q83 and look at the range: it ends at N1003</td></tr>
<tr><td class="n">5</td><td class="k">Read <span class="mono">Count!V83</span></td><td>66.7%, which is 18,255,600 divided by 27,365,500. The dashboard's doughnut reads this cell</td></tr>
<tr><td class="n">6</td><td class="k">Type "Porsche" into the box at <span class="mono">Dash_Count!R1</span></td><td>The brand table, the distributions and the model charts all rebuild around 57 vehicles</td></tr>
</table>

<h2>The numbers this document quotes, and where each one comes from</h2>
<table class="tight">
<tr><th style="width:34%">Figure</th><th style="width:22%">Source</th><th class="n">Value</th></tr>
<tr><td class="k">Vehicles</td><td class="mono">Car Data!B1003</td><td class="n">1,000</td></tr>
<tr><td class="k">Sold / available / reserved / in service</td><td>recomputed from Status</td><td class="n">575 / 249 / 112 / 64</td></tr>
<tr><td class="k">Revenue</td><td class="mono">Main!F8</td><td class="n">27,365,500</td></tr>
<tr><td class="k">Realised profit</td><td class="mono">Car Data!N1003</td><td class="n">9,127,800</td></tr>
<tr><td class="k">Margin</td><td>recomputed</td><td class="n">{F['margin']:.2f}%</td></tr>
<tr><td class="k">Cost of all stock</td><td class="mono">Car Data!M1003</td><td class="n">32,119,500</td></tr>
<tr><td class="k">Stock at cost, unsold</td><td>recomputed</td><td class="n">13,881,800</td></tr>
<tr><td class="k">Models / brands / dealers</td><td class="mono">Count!J65, K65, L65</td><td class="n">145 / 20 / 10</td></tr>
</table>

<div class="inshort"><span>In short</span>
Six steps and eight cells: anyone with the workbook can reproduce every figure in this document without asking its author
anything.</div>
""")


EXTRAS = {
16: """<h2>Where the same path breaks</h2>
<table class="tight">
<tr><th style="width:34%">Stage</th><th>What goes wrong, and what a reader sees</th></tr>
<tr><td class="k">The row</td><td>Sale Month is filled on unsold rows, so a month is never proof of a sale</td></tr>
<tr><td class="k">The count</td><td>Count!L41 is a COUNTIFS over 1,000 rows; the same figure is written again in the pivot over 65 rows</td></tr>
<tr><td class="k">The chart</td><td>chart13 reads a multi-area reference, the only one of the 36 that does</td></tr>
<tr><td class="k">The card</td><td>Profit and cost are typed text, so the last step in the chain is the one that is not a formula</td></tr>
</table>
<p class="small">Three of the four stages are live. The fourth, the KPI card, is where the chain stops being data and
becomes a picture of data, which is exactly why the unit error in section 19 could survive.</p>""",
18: """<h2>Feasibility against Count</h2>
<table class="tight">
<tr><th style="width:26%">Question</th><th style="width:34%">Feasibility $ answers</th><th>Count answers</th></tr>
<tr><td class="k">How many of each brand?</td><td>No: the count column is empty</td><td>Yes, Count!C5:C24</td></tr>
<tr><td class="k">How many sold?</td><td>No</td><td>Yes, Count!D5:D24</td></tr>
<tr><td class="k">Which brands exist?</td><td>Yes, sorted by count</td><td>Yes, in the brand table</td></tr>
<tr><td class="k">Can I search a brand?</td><td>A box, with nothing behind it</td><td>Yes, through the dashboard box</td></tr>
</table>
<p class="small">Every measure the Feasibility sheet promises already exists on Count, five columns to the left of the same
kind of table. The sheet is not missing the data; it is missing the link to it.</p>""",
19: """<h2>The KPI band, card by card</h2>
<table class="tight">
<tr><th style="width:22%">Card</th><th style="width:16%">Shows</th><th style="width:20%">Should show</th><th>Cause</th></tr>
<tr><td class="k">Profit $</td><td class="mono">$18.26 B</td><td class="mono">$9.13 M</td><td>Doubled range and a B where an M belongs</td></tr>
<tr><td class="k">Cost $</td><td class="mono">$32.12 B</td><td class="mono">$32.12 M</td><td>The unit only</td></tr>
<tr><td class="k">Profit Margin</td><td class="n">67%</td><td class="n">33.4%</td><td>V83 divides the doubled profit</td></tr>
<tr><td class="k">Avr Profit $</td><td class="mono">$15.87 K</td><td class="mono">$15.87 K</td><td>Correct: S83 divides by 575</td></tr>
</table>
<p class="small">Of these four, one is right: two are wrong in the unit and one is wrong in the arithmetic. That mix is why the
reconciliation is worth writing down: a reader cannot tell which cards to trust by looking at them.</p>""",
21: """<h2>Four spot checks a reviewer can run in five minutes</h2>
<table class="tight">
<tr><th style="width:36%">Check</th><th>What a wrong answer would mean</th></tr>
<tr><td class="k">Filter Car Data to Sold and watch Main!F8</td><td>If revenue moves, the formula is a SUBTOTAL, not a SUMIF</td></tr>
<tr><td class="k">Type a brand into Dash_Count!R1 and read Count!I5</td><td>If I5 stays blank, the search validation has failed</td></tr>
<tr><td class="k">Read Count!Q83 and Count!Q84</td><td>The second should be empty; a value there means a second total exists</td></tr>
<tr><td class="k">Open Feasibility $ and click C5</td><td>An empty cell confirms the measure columns are unbuilt</td></tr>
</table>""",
23: """<h2>What one recalculation costs</h2>
<table class="tight">
<tr><th style="width:30%">Component</th><th class="n" style="width:16%">At 1,000 rows</th><th class="n" style="width:16%">At 10,000 rows</th><th>Why</th></tr>
<tr><td class="k">486 COUNTIFS</td><td class="n">486k comparisons</td><td class="n">4.86M</td><td>Each scans a fixed range to row 10,002</td></tr>
<tr><td class="k">19 FILTER and 12 UNIQUE</td><td class="n">small</td><td class="n">large</td><td>They rebuild whole lists on every change</td></tr>
<tr><td class="k">36 charts</td><td class="n">instant</td><td class="n">visible pause</td><td>Each redraws when its source range changes</td></tr>
<tr><td class="k">3 volatile cells</td><td class="n">constant</td><td class="n">constant</td><td>TODAY, NOW and RANDBETWEEN fire on every recalculation</td></tr>
</table>""",
27: """<div class="two">
<div><h3>What the reader does here</h3>
<p>Checks four numbers, then clicks a sheet name. The guide is written as an instruction, which is the right instinct: a
cover sheet's job is to send the reader somewhere, not to explain the project.</p></div>
<div><h3>What to change</h3>
<p>Replace the FY 2024 claim with the model-year range, link the four KPI cells to the cards on Dash_Count so the two
sheets cannot disagree, and move Main to the first tab.</p></div>
</div>""",
28: """<h2>The two controls</h2>
<table class="tight">
<tr><th style="width:24%">Control</th><th style="width:16%">Cell</th><th style="width:22%">Feeds</th><th>What it changes</th></tr>
<tr><td class="k">Brand search</td><td class="mono">R1</td><td class="mono">Count!K1 to I5</td><td>Every count, every distribution block and every chart on the canvas</td></tr>
<tr><td class="k">Year selector</td><td class="mono">Y1</td><td class="mono">Count!AI22:AI33</td><td>The month line only; nothing else in the workbook reads it</td></tr>
</table>
<p class="small">Two controls, one of which is nearly inert. The year box changes one chart out of 36, which a reader will
not guess from its position beside the title.</p>""",
34: """<h2>What changes when a brand is typed</h2>
<table class="tight">
<tr><th style="width:30%">Part of the workbook</th><th>Effect</th></tr>
<tr><td class="k">Brand table, A4:G24</td><td>Collapses to the single brand, with its count and status split</td></tr>
<tr><td class="k">Distribution blocks</td><td>Rebuild every list from the rows that match, so only that brand's colours and countries appear</td></tr>
<tr><td class="k">Status shares, J56:M59</td><td>Recomputed against the brand's own total, not the 1,000</td></tr>
<tr><td class="k">Model charts</td><td>Fill for the first time: their category list only exists when a brand is chosen</td></tr>
</table>""",
39: """<h2>What the table does not carry</h2>
<table class="tight">
<tr><th style="width:34%">Missing field</th><th>What it would make possible</th></tr>
<tr><td class="k">Stock-in date</td><td>Days in stock, the only way to price the cost of slow stock</td></tr>
<tr><td class="k">Sale date with a year</td><td>A real time series instead of a month name repeated on 1,000 rows</td></tr>
<tr><td class="k">Buyer or customer reference</td><td>Repeat purchases, which is where a dealer's margin actually compounds</td></tr>
<tr><td class="k">A single electric flag</td><td>One answer to "how many electric cars" instead of two</td></tr>
</table>""",
47: """<h2>How to read this table</h2>
<p>A sheet with many formulas and no charts is where the numbers live; a sheet with many charts and no formulas is where
they are shown. The ratio between the two columns is a fair summary of how the workbook is built: 1,759 formulas produce
36 charts, and the charts themselves compute nothing.</p>
<table class="tight">
<tr><th style="width:30%">Measure</th><th class="n" style="width:16%">Value</th><th>Note</th></tr>
<tr><td class="k">Formulas per chart</td><td class="n">49</td><td>1,788 formulas behind 36 charts</td></tr>
<tr><td class="k">Charts per formula sheet</td><td class="n">36</td><td>All of them read Count or Car Data</td></tr>
<tr><td class="k">Merged ranges</td><td class="n">50</td><td>23 of them on Main alone, for the cover layout</td></tr>
</table>""",
48: """<h2>What a change record would have needed</h2>
<table class="tight">
<tr><th style="width:34%">Field</th><th>Why it matters here</th></tr>
<tr><td class="k">What was wrong</td><td>So a reader knows which of the defects in section 13 were in the earlier file</td></tr>
<tr><td class="k">What changed</td><td>A range, a formula, a card: one line each would settle every question on this page</td></tr>
<tr><td class="k">When, and by whom</td><td>The file records a last save on 19 August, and nothing about what it contained</td></tr>
<tr><td class="k">What was re-checked</td><td>The difference between a repair and a change that looks like one</td></tr>
</table>
<p class="small">None of this is unusual for a working spreadsheet, and all of it is what separates a file someone can
audit from a file someone has to trust.</p>""",
}
for idx, block in EXTRAS.items():
    eyebrow, inner = PAGES[idx-1]
    assert '<div class="inshort">' in inner, idx
    PAGES[idx-1] = (eyebrow, inner.replace('<div class="inshort">', block + '\n<div class="inshort">', 1))

# ---------------------------------------------------------------- RENDER
TOTAL = len(PAGES)
out=[]
for i,(eyebrow,inner) in enumerate(PAGES, start=1):
    if inner.lstrip().startswith('<div class="page"') or inner.lstrip().startswith('<div class="cover"'):
        out.append(inner)
    else:
        out.append(page(inner, eyebrow=eyebrow, pageno=i))
doc = f"""<!doctype html><html lang="en"><head><meta charset="utf-8">
<title>Car Inventory &amp; Sales - Analysis &amp; Design</title>
<style>{CSS}</style></head><body>{''.join(out)}</body></html>"""
os.makedirs(os.path.dirname(OUT), exist_ok=True)
open(OUT,'w').write(doc)
print("pages:", TOTAL, "bytes:", len(doc))
