import subprocess, time, os, sys, uno

# Paths default to this repository; override with CAR_RENDER_XLSX and CAR_FIG_PDF_DIR.
HERE = os.path.dirname(os.path.abspath(__file__))
RENDER_XLSX = os.environ.get('CAR_RENDER_XLSX', os.path.join(HERE, '..', 'fig', 'car_render.xlsx'))
PDF_DIR = os.environ.get('CAR_FIG_PDF_DIR', os.path.join(HERE, '..', 'fig', 'pdf'))
os.makedirs(PDF_DIR, exist_ok=True)
from com.sun.star.beans import PropertyValue
def prop(n,v):
    p=PropertyValue(); p.Name=n; p.Value=v; return p
local=uno.getComponentContext()
resolver=local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
ctx=resolver.resolve("uno:socket,host=127.0.0.1,port=2002;urp;StarOffice.ComponentContext")
desktop=ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
SRC="file://" + os.path.abspath(RENDER_XLSX)
FIGS={
 "main":("Main",1,1,8,16),
 "dash_full":("Dash_Count",0,0,56,205),
 "dash_kpi":("Dash_Count",0,0,49,25),
 "dash_cat":("Dash_Count",0,28,39,49),
 "dash_dealer":("Dash_Count",0,50,39,77),
 "dash_trend":("Dash_Count",0,77,59,99),
 "dash_country":("Dash_Count",0,100,60,132),
 "dash_colour":("Dash_Count",39,30,57,78),
 "dash_model":("Dash_Count",0,150,40,206),
 "dash_stray":("Dash_Count",0,286,20,337),
 "count_brand":("Count",0,0,6,32),
 "count_search":("Count",8,0,14,32),
 "count_dist":("Count",16,5,37,47),
 "count_summary":("Count",16,59,22,90),
 "pivot":("Pivot",0,5,20,82),
 "feas":("Feasibility $",0,0,17,24),
 "cardata_top":("Car Data",0,0,23,14),
 "cardata_totals":("Car Data",0,990,23,1003),
}
sel=sys.argv[1:] or list(FIGS)
for name in sel:
    sh,c1,r1,c2,r2=FIGS[name]
    doc=desktop.loadComponentFromURL(SRC,"_blank",0,(prop("Hidden",True),))
    sheets=doc.Sheets
    target=sheets.getByName(sh)
    doc.CurrentController.setActiveSheet(target)
    for i in range(sheets.Count):
        s=sheets.getByIndex(i)
        if s.Name!=sh: s.IsVisible=False
    target.IsVisible=True
    a=uno.createUnoStruct("com.sun.star.table.CellRangeAddress")
    a.Sheet=0; a.StartColumn=c1; a.StartRow=r1; a.EndColumn=c2; a.EndRow=r2
    target.setPrintAreas((a,))
    cols=target.Columns; rows=target.Rows
    w=sum(cols.getByIndex(i).Width for i in range(c1,c2+1))
    h=sum(rows.getByIndex(i).Height for i in range(r1,r2+1))
    st=doc.StyleFamilies.getByName("PageStyles").getByName(target.PageStyle)
    st.IsLandscape=w>h
    st.Width=int(w*1.02)+600
    st.Height=int(h*1.02)+600
    st.ScaleToPages=0; st.ScaleToPagesX=0; st.ScaleToPagesY=0
    st.LeftMargin=150; st.RightMargin=150; st.TopMargin=150; st.BottomMargin=150
    out=os.path.join(PDF_DIR, f"{name}.pdf")
    doc.storeToURL("file://"+out,(prop("FilterName","calc_pdf_Export"),prop("Overwrite",True)))
    doc.close(False)
    print(name,int(w),int(h),os.path.getsize(out),flush=True)
