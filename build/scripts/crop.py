from PIL import Image, ImageChops
import subprocess, os, glob
names=["main","dash_full","dash_kpi","dash_cat","dash_dealer","dash_trend","dash_country","dash_colour","dash_model","dash_stray","count_brand","count_search","count_dist","count_summary","pivot","feas","cardata_top","cardata_totals"]
os.makedirs('/downloads/figs',exist_ok=True)
for name in names:
    info=subprocess.run(['pdfinfo',f'/tmp/fig/{name}.pdf'],capture_output=True,text=True).stdout
    if 'Pages' not in info: print(name,'MISSING'); continue
    wpt=float([l for l in info.splitlines() if l.startswith('Page size')][0].split()[2])
    dpi=max(60,min(300,int(6000/(wpt/72))))
    for f in glob.glob(f'/tmp/fig/raw_{name}*.png'): os.remove(f)
    subprocess.run(['pdftoppm','-r',str(dpi),'-png',f'/tmp/fig/{name}.pdf',f'/tmp/fig/raw_{name}'],check=True)
    f=glob.glob(f'/tmp/fig/raw_{name}*.png')[0]
    im=Image.open(f).convert('RGB')
    bbox=ImageChops.difference(im,Image.new('RGB',im.size,(255,255,255))).getbbox()
    if bbox:
        pad=8
        im=im.crop((max(0,bbox[0]-pad),max(0,bbox[1]-pad),min(im.size[0],bbox[2]+pad),min(im.size[1],bbox[3]+pad)))
    im.save(f'/downloads/figs/{name}.png')
    print(f"{name}: {im.size} dpi{dpi}")
