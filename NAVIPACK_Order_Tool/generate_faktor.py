import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter

# desc, colour, type, pcs/box, box_vol(m3), box/layer(H), layer/pallet(I), weight_gr/pc, price EUR/1000, family, price_known, hint
P=[
 # ---- ECO CUTLERY (PALET) ----
 ("ECO DESSERT SPOON (small 125mm)","WHITE / TRANSP.","PALET",2000,0.008,None,None,1.2,4.5,"ECO",True,"Kutu 270x185x170. Palet dizilimi FAKTOR volume tablosundan doldurun."),
 ("ECO FORK","WHITE / TRANSP.","PALET",2000,0.013,None,None,1.5,5.0,"ECO",True,"Kutu 340x225x175. Gecmis: 7x9=63 koli/palet (7000'lik koli konfig.) - 2000'lik koli icin yeniden teyit."),
 ("ECOPLUS FORK","WHITE / TRANSP.","PALET",2000,0.015,None,None,2.0,5.75,"ECO",True,"Kutu 350x225x190."),
 ("ECO SPOON","WHITE / TRANSP.","PALET",2000,0.021,None,None,1.9,5.75,"ECO",True,"Kutu 350x245x240."),
 ("ECO KNIFE","WHITE / TRANSP.","PALET",2000,0.012,None,None,1.6,5.5,"ECO",True,"Kutu 350x210x160."),
 # ---- PREMIUM CUTLERY (PALET) ----
 ("PREMIUM DESSERT SPOON","TRANSP./WHITE/BLACK","PALET",2000,0.0194,None,None,2.5,7.75,"PREMIUM",True,"Kutu 305x270x235. Analog (NAVIPACK) ~7x9; FAKTOR tablosundan teyit edin."),
 ("PREMIUM FORK","TRANSP./WHITE/BLACK","PALET",2000,0.0239,7,10,2.8,7.75,"PREMIUM",True,"Kutu 370x300x215. FAKTOR volume: 7 koli x 10 sira = 70 (onayli)."),
 ("PREMIUM SPOON","TRANSP./WHITE/BLACK","PALET",2000,0.0277,7,8,2.7,7.75,"PREMIUM",True,"Kutu 360x285x270. FAKTOR volume: 7 x 8 = 56 (onayli)."),
 ("PREMIUM KNIFE","TRANSP./WHITE/BLACK","PALET",2000,0.0178,7,11,2.7,7.5,"PREMIUM",True,"Kutu 360x275x180. FAKTOR volume: 7 x 11 = 77 (onayli)."),
 # ---- DIAMOND CUTLERY (PALET) ----
 ("DIAMOND FORK","TRANSP./WHITE/BLACK","PALET",2000,0.024,None,None,3.9,10.0,"DIAMOND",True,"Kutu 375x310x210 (premium forka cok yakin ~7/sira beklenir). FAKTOR tablosundan teyit."),
 ("DIAMOND SPOON","TRANSP./WHITE/BLACK","PALET",2000,0.031,None,None,3.8,10.0,"DIAMOND",True,"Kutu 375x305x275."),
 ("DIAMOND KNIFE","TRANSP./WHITE/BLACK","PALET",2000,0.020,None,None,3.7,10.0,"DIAMOND",True,"Kutu 375x305x175."),
 # ---- ELEGANT CUTLERY (PALET) ----
 ("ELEGANT FORK","TRANSP./WHITE/BLACK","PALET",2000,0.023,None,None,3.5,9.5,"ELEGANT",True,"Kutu 380x280x220."),
 ("ELEGANT SPOON","TRANSP./WHITE/BLACK","PALET",2000,0.028,None,None,3.5,9.5,"ELEGANT",True,"Kutu 380x280x270."),
 ("ELEGANT KNIFE","TRANSP./WHITE/BLACK","PALET",2000,0.017,None,None,3.5,9.5,"ELEGANT",True,"Kutu 380x265x170."),
 # ---- SETS WITH NAPKIN (PALET) ----
 ("ECO SET 3in1 (Fork+Knife+Napkin)","WHITE","PALET",500,0.048,None,None,5.0,21.0,"SET-ECO",True,"Kutu 400x300x400, 500 set/koli. Gecmis ~ 25-60 koli/palet (konfige gore)."),
 ("ECO SET 4in1 (Fork+Spoon+Knife+Napkin)","WHITE","PALET",500,0.048,None,None,6.0,30.0,"SET-ECO",True,"Kutu 400x300x400, 500 set/koli. Gecmis: ~60 koli/palet (500'luk)."),
 ("PREMIUM SET 3in1 (Fork+Knife+Napkin)","WHITE / TRANSP.","PALET",500,0.048,None,None,7.9,26.0,"SET-PREMIUM",True,"Kutu 400x300x400, 500 set/koli. Gecmis: 9x5=45 (1000'lik) / 30 koli-palet."),
 ("PREMIUM SET 4in1 (Fork+Spoon+Knife+Napkin)","WHITE / TRANSP.","PALET",500,0.048,None,None,10.8,37.0,"SET-PREMIUM",True,"Kutu 400x300x400, 500 set/koli. Gecmis: 5x5=25 (1000'lik) / 24 koli-palet."),
 ("DIAMOND SET 3in1 (Fork+Knife+Napkin)","WHITE","PALET",500,0.072,None,None,11.0,31.0,"SET-DIAMOND",True,"Kutu 600x400x300, 500 set/koli."),
 ("DIAMOND SET 4in1 (Fork+Spoon+Knife+Napkin)","WHITE","PALET",500,0.072,None,None,13.8,44.0,"SET-DIAMOND",True,"Kutu 600x400x300, 500 set/koli. Gecmis: 4x4=16 (1000'lik)."),
 # ---- SETS WITHOUT NAPKIN (PALET) ----
 ("PREMIUM SET 1in1 (Dessert Spoon)","WHITE","PALET",500,0.032,None,None,2.5,14.0,"SET-PREMIUM",True,"Kutu 400x200x400. Koli ici adet teklifte net degil (100x5=500 alindi) - teyit edin."),
 ("PREMIUM SET 1in1 (Spoon)","WHITE","PALET",500,0.032,None,None,2.8,14.0,"SET-PREMIUM",True,"Kutu 400x200x400. Koli ici adet teyit edin."),
 ("PREMIUM SET 2in1 (Fork+Knife)","WHITE","PALET",500,0.048,None,None,5.5,24.0,"SET-PREMIUM",True,"Kutu 400x300x400. Koli ici adet teyit edin."),
 ("DIAMOND SET 1in1 (Spoon)","WHITE","PALET",500,0.032,None,None,3.8,16.5,"SET-DIAMOND",True,"Kutu 400x200x400. Koli ici adet teyit edin."),
 ("DIAMOND SET 2in1 (Fork+Knife)","WHITE","PALET",500,0.048,None,None,7.6,28.0,"SET-DIAMOND",True,"Kutu 400x300x400. Koli ici adet teyit edin."),
 # ---- FOAM TRAYS (DOKME / BULK) ----
 ("MOD 2 REGULAR TRAY SMALL","WHITE","DOKME",250,0.05,None,None,2.8,3.0,"FOAM",True,"XPS kopuk - dokme yuklenir, palet olusturmaz."),
 ("MOD 1 REGULAR TRAY MEDIUM","WHITE","DOKME",250,0.06,None,None,3.6,3.8,"FOAM",True,"XPS kopuk - dokme."),
 ("MOD 16-A REGULAR TRAY BIG","WHITE","DOKME",150,0.06,None,None,5.8,3.8,"FOAM",True,"XPS kopuk - dokme."),
 ("MOD 7 REGULAR TRAY DEEP","WHITE","DOKME",200,0.065,None,None,5.5,4.8,"FOAM",True,"XPS kopuk - dokme."),
 ("MOD 122-B DEEP TRAY","WHITE","DOKME",100,0.1,None,None,12.5,6.0,"FOAM",True,"XPS kopuk - dokme."),
 ("MOD 8-C BIG TRAY","WHITE","DOKME",75,0.055,None,None,12.0,4.2,"FOAM",True,"XPS kopuk - dokme."),
 # ---- FOAM MEAL BOXES (DOKME / BULK) ----
 ("MB-1 MEAL BOX 1 COMP.","WHITE","DOKME",100,0.075,None,None,10.0,4.2,"FOAM",True,"XPS kopuk - dokme."),
 ("MB-2 MEAL BOX 2 COMP.","WHITE","DOKME",100,0.075,None,None,10.0,4.2,"FOAM",True,"XPS kopuk - dokme."),
 ("MB-3 MEAL BOX 3 COMP.","WHITE","DOKME",100,0.075,None,None,10.0,4.2,"FOAM",True,"XPS kopuk - dokme."),
 ("HB-6 HAMBURGER BOX","WHITE","DOKME",500,0.13,None,None,4.5,12.6,"FOAM",True,"XPS kopuk - dokme (2 pack/box)."),
 ("HB-10 SANDWICH BOX","WHITE","DOKME",200,0.075,None,None,7.0,7.0,"FOAM",True,"XPS kopuk - dokme (2 pack/box)."),
]
TRUCK_DEFAULT=90
CUR="EUR"

BRAND="1F3864"; HEADER="305496"; INPUTBG="FFF2CC"; INPUTHD="BF8F00"
OUTBG="E2EFDA"; OUTHD="548235"; REFBG="F2F2F2"; REFHD="A6A6A6"; KPIBG="DDEBF7"
DOKMEBG="FCE4D6"; WHITE="FFFFFF"
thin=Side(style="thin",color="BFBFBF"); med=Side(style="medium",color="808080")
b_all=Border(left=thin,right=thin,top=thin,bottom=thin); b_box=Border(left=med,right=med,top=med,bottom=med)
def Hd(c,fill=HEADER,color=WHITE,size=10):
    c.font=Font(bold=True,color=color,size=size); c.fill=PatternFill("solid",fgColor=fill)
    c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True); c.border=b_all
def money(c):c.number_format='#,##0.00'
def num0(c):c.number_format='#,##0'
def vol(c):c.number_format='0.000'
def wt(c):c.number_format='#,##0.0'
def pal(c):c.number_format='0.00'
def pct(c):c.number_format='0.0%'

wb=openpyxl.Workbook()
ws=wb.active; ws.title="SIPARIS - ORDER"; ws.sheet_view.showGridLines=False

ws.merge_cells("A1:E4")
t=ws["A1"]; t.value="FAKTOR D.O.O.\nSIPARIS & HACIM HESAPLAMA\nORDER & VOLUME CALCULATOR"
t.font=Font(bold=True,color=WHITE,size=13); t.fill=PatternFill("solid",fgColor=BRAND)
t.alignment=Alignment(horizontal="left",vertical="center",wrap_text=True)
def lbl(cell,txt):
    ws[cell]=txt; ws[cell].font=Font(bold=True,size=9); ws[cell].alignment=Alignment(horizontal="right",vertical="center")
def inp(cell,val,fmt=None):
    c=ws[cell]; c.value=val; c.fill=PatternFill("solid",fgColor=INPUTBG); c.border=b_box
    c.alignment=Alignment(horizontal="center",vertical="center"); c.font=Font(bold=True)
    if fmt:fmt(c)
    return c
lbl("F1","MUSTERI / CUSTOMER:"); ws.merge_cells("G1:I1"); inp("G1","FAKTOR D.O.O.")
lbl("F2","TARIH / DATE:"); inp("G2","=TODAY()"); ws["G2"].number_format="dd.mm.yyyy"
lbl("F3","TIR KAPASITESI (m3):"); inp("G3",TRUCK_DEFAULT)
_tc=Comment("FAKTOR yuklemesi PALETLI + DOKME karisik.\nPaletli tir pratikte ~70 m3 kullanilabilir.\nStandart tir = 90 m3, cift dorse = 120 m3.\nDolum HACME gore hesaplanir - bu hucreyi degistirebilirsiniz.","Smartpack")
_tc.width=250;_tc.height=100; ws["G3"].comment=_tc

HR=6
cols=[("A","NO",4),("B","URUN / PRODUCT",30),("C","RENK / COLOUR",18),("D","YUKLEME\nTIPI",10),
 ("E","ADET/KOLI\n(pcs/box)",10),("F","KOLI HACMI\nm3",9),("G","KOLI NET\nkg",8),
 ("H","KOLI/SIRA\n(box/layer)",10),("I","SIRA/PALET\n(layer/pal)",10),("J","KOLI/PALET\n(box/pal)",9),
 ("K","FIYAT/1000\nEUR",10),("L","SIPARIS\n(KOLI) ***",12),
 ("M","SIPARIS\n(ADET)",11),("N","PALET\n(esdeger)",9),("O","TAM SIRA\n(rows)",8),
 ("P","NET AGIRLIK\nkg",11),("Q","HACIM\nm3",9),("R","TUTAR\nEUR",12),("S","AILE",12)]
for col,txt,w in cols:
    ws.column_dimensions[col].width=w; c=ws[f"{col}{HR}"]; c.value=txt
    if col=="D": Hd(c,fill="833C00")
    elif col in ("L","K","H","I"): Hd(c,fill=INPUTHD)
    elif col in "MNOPQR": Hd(c,fill=OUTHD)
    elif col=="S": Hd(c,fill=REFHD,size=9)
    else: Hd(c)
ws.row_dimensions[HR].height=30

first=HR+1
for i,row in enumerate(P):
    r=first+i
    desc,colour,typ,pcsbox,bvol,bpl,lpp,wgr,price,fam,pk,hint=row
    ws[f"A{r}"]=i+1; ws[f"B{r}"]=desc; ws[f"C{r}"]=colour; ws[f"D{r}"]=typ
    ws[f"E{r}"]=pcsbox; ws[f"F{r}"]=bvol; ws[f"G{r}"]=f"=E{r}*{wgr}/1000"
    if bpl is not None: ws[f"H{r}"]=bpl
    if lpp is not None: ws[f"I{r}"]=lpp
    ws[f"J{r}"]=f'=IF(OR(H{r}="",I{r}=""),0,H{r}*I{r})'
    ws[f"K{r}"]=price if pk else None
    ws[f"L{r}"]=0
    ws[f"M{r}"]=f"=L{r}*E{r}"
    ws[f"N{r}"]=f'=IF(D{r}="DOKME",0,IF(J{r}=0,0,L{r}/J{r}))'
    ws[f"O{r}"]=f'=IF(D{r}="DOKME",0,IF(OR(H{r}="",H{r}=0),0,L{r}/H{r}))'
    ws[f"P{r}"]=f"=L{r}*G{r}"
    ws[f"Q{r}"]=f"=L{r}*F{r}"
    ws[f"R{r}"]=f'=IF(K{r}="",0,M{r}/1000*K{r})'
    ws[f"S{r}"]=fam
    num0(ws[f"E{r}"]); vol(ws[f"F{r}"]); wt(ws[f"G{r}"]); money(ws[f"K{r}"])
    num0(ws[f"L{r}"]); num0(ws[f"M{r}"]); pal(ws[f"N{r}"]); ws[f"O{r}"].number_format='0'
    wt(ws[f"P{r}"]); vol(ws[f"Q{r}"]); money(ws[f"R{r}"])
    for col in "ABCDEFGHIJK": ws[f"{col}{r}"].border=b_all
    ws[f"S{r}"].border=b_all; ws[f"S{r}"].fill=PatternFill("solid",fgColor=REFBG)
    # input cells
    for col in "L":
        kc=ws[f"{col}{r}"]; kc.fill=PatternFill("solid",fgColor=INPUTBG); kc.border=b_box
        kc.font=Font(bold=True); kc.alignment=Alignment(horizontal="center")
    # H/I editable (yellow) - these are the pallet-arrangement inputs
    for col in "HI":
        hc=ws[f"{col}{r}"]; hc.fill=PatternFill("solid",fgColor=INPUTBG); hc.border=b_box
        hc.alignment=Alignment(horizontal="center")
    if typ=="DOKME":
        # dokme rows: arrangement not needed -> grey them out
        for col in "HI":
            ws[f"{col}{r}"].fill=PatternFill("solid",fgColor=REFBG); ws[f"{col}{r}"]="-"
            ws[f"{col}{r}"].font=Font(color="A6A6A6"); ws[f"{col}{r}"].alignment=Alignment(horizontal="center")
    for col in "MNOPQR": ws[f"{col}{r}"].fill=PatternFill("solid",fgColor=OUTBG); ws[f"{col}{r}"].border=b_all
    ws[f"B{r}"].font=Font(bold=True); ws[f"A{r}"].alignment=Alignment(horizontal="center")
    ws[f"C{r}"].font=Font(size=9); ws[f"C{r}"].alignment=Alignment(wrap_text=True,vertical="center")
    for col in "DEFGJK": ws[f"{col}{r}"].alignment=Alignment(horizontal="center")
    dcell=ws[f"D{r}"]
    if typ=="DOKME":
        dcell.fill=PatternFill("solid",fgColor=DOKMEBG); dcell.font=Font(bold=True,color="833C00")
    else:
        dcell.font=Font(size=9,color="833C00")
    if hint:
        cm=Comment(hint,"Smartpack"); cm.width=300;cm.height=90; ws[f"B{r}"].comment=cm

last=first+len(P)-1; tr=last+1
ws.merge_cells(f"A{tr}:K{tr}")
a=ws[f"A{tr}"]; a.value="TOPLAM / GRAND TOTAL"; a.font=Font(bold=True,color=WHITE,size=11)
a.fill=PatternFill("solid",fgColor=BRAND); a.alignment=Alignment(horizontal="right",vertical="center")
for col,fn in [("L",num0),("M",num0),("N",pal),("P",wt),("Q",vol),("R",money)]:
    ws[f"{col}{tr}"]=f"=SUM({col}{first}:{col}{last})"; fn(ws[f"{col}{tr}"])
for col in "LMNOPQR":
    c=ws[f"{col}{tr}"]; c.font=Font(bold=True); c.fill=PatternFill("solid",fgColor="D9E1F2"); c.border=b_box
ws.row_dimensions[tr].height=20

def kpi(anchor,label,formula,kind):
    r=int(anchor[1:]); col=anchor[0]
    ws.merge_cells(f"{col}{r}:{chr(ord(col)+1)}{r}")
    lc=ws[anchor]; lc.value=label; lc.font=Font(bold=True,size=9,color=BRAND); lc.fill=PatternFill("solid",fgColor=KPIBG)
    lc.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True); lc.border=b_all
    vcol=chr(ord(col)+2); ws.merge_cells(f"{vcol}{r}:{chr(ord(col)+3)}{r}")
    vc=ws[f"{vcol}{r}"]; vc.value=formula.format(tr=tr); vc.font=Font(bold=True,size=12,color="C00000")
    vc.alignment=Alignment(horizontal="center",vertical="center"); vc.fill=PatternFill("solid",fgColor=WHITE); vc.border=b_box
    {"vol":vol,"pct":pct,"money":money}.get(kind,lambda c:setattr(c,"number_format","0"))(vc)
kpi("L1","TOPLAM\nHACIM m3","=Q{tr}","vol")
kpi("L3","GEREKEN\nTIR ADEDI","=IF($G$3=0,0,CEILING(Q{tr}/$G$3,1))","int")
kpi("P1","TIR\nDOLULUK %","=IF($G$3=0,0,Q{tr}/$G$3)","pct")
kpi("P3",f"TOPLAM\nTUTAR {CUR}","=R{tr}","money")
ws.row_dimensions[1].height=26; ws.row_dimensions[3].height=26

nr=tr+1
ws.merge_cells(f"A{nr}:S{nr}")
ws[f"A{nr}"]=("*** PALET urunlerinde SIPARIS (KOLI), KOLI/SIRA (H) degerinin KATI olmalidir (1 palet sirasi = 1 tam sira, tek urun). "
 "DOKME (kopuk / bulk) urunlerde her adet girilebilir; palet olusturmaz, sadece HACME katkida bulunur. "
 "SARI H/I hucreleri (KOLI/SIRA, SIRA/PALET) palet dizilimidir - onayli olanlar dolu, digerlerini FAKTOR volume tablosundan doldurun (urun adi uzerindeki nota bakin). "
 "H/I bos ise hacim/agirlik/fiyat yine hesaplanir, sadece palet sayisi 0 kalir.")
ws[f"A{nr}"].font=Font(italic=True,size=9,color="C00000"); ws[f"A{nr}"].alignment=Alignment(wrap_text=True,vertical="center")
ws.row_dimensions[nr].height=58

# order-qty validation: PALET rows w/ H filled -> multiple of H; else any
dv=DataValidation(type="custom",
    formula1=f'=IF(D{first}="DOKME",L{first}>=0,IF(OR(H{first}="",H{first}=0),L{first}>=0,AND(L{first}>=0,MOD(L{first},H{first})=0)))',
    allow_blank=True,showInputMessage=True,showErrorMessage=True)
dv.promptTitle="SIPARIS (KOLI)"; dv.prompt=("PALET urun (dizilim girili): KOLI/SIRA (H) KATI girin (or. 7,14,21,28).\n"
 "DOKME urun: istediginiz adet - palet olusturmaz, sadece hacme katilir.")
dv.errorTitle="GECERSIZ ADET"; dv.error="PALET urununde (dizilim girili) sayi KOLI/SIRA (H) katindan olmali."
ws.add_data_validation(dv); dv.sqref=f"L{first}:L{last}"
dvt=DataValidation(type="list",formula1='"PALET,DOKME"',allow_blank=False)
ws.add_data_validation(dvt); dvt.sqref=f"D{first}:D{last}"
kc=Comment("Siparisi KOLI cinsinden girin. Dizilimi girili PALET urunlerde sadece KOLI/SIRA katlari kabul edilir.","Smartpack")
kc.width=260;kc.height=90; ws[f"L{HR}"].comment=kc
dtc=Comment("PALET = paletli yuklenir (tam sira zorunlu). DOKME = kopuk/bulk (serbest adet, palet olusturmaz).","Smartpack")
dtc.width=240;dtc.height=70; ws[f"D{HR}"].comment=dtc
hic=Comment("Palet dizilimi: KOLI/SIRA = bir palet katinda kac koli; SIRA/PALET = kac kat. KOLI/PALET = ikisinin carpimi.\nOnayli degerler dolu; bos olanlari FAKTOR volume tablosundan girin.","Smartpack")
hic.width=280;hic.height=90; ws[f"H{HR}"].comment=hic

ws.freeze_panes=f"A{first}"

# ---------------- SHEET 2 : PALLET & TRUCK ----------------
ps=wb.create_sheet("PALET & TIR OZETI"); ps.sheet_view.showGridLines=False
ps.merge_cells("A1:G2"); ps["A1"]="PALET & TIR OZETI / PALLET & TRUCK SUMMARY"
ps["A1"].font=Font(bold=True,color=WHITE,size=13); ps["A1"].fill=PatternFill("solid",fgColor=BRAND); ps["A1"].alignment=Alignment(horizontal="left",vertical="center")
ps.merge_cells("A3:G4")
ps["A3"]=("Yarim paletler ONCELIKLE ayni urun ailesi icinde birlestirilir (Diamond-Diamond, Premium-Premium, set-set). "
 "DOKME kopuk urunler palet olusturmaz; tir boslukuna / paletlerin ustune dokme yuklenir, sadece hacme katkida bulunur. "
 "'GERCEK PALET' = her ailenin palet-esdegerinin yukari yuvarlanmisi (palet dizilimi girili urunler icin).")
ps["A3"].font=Font(italic=True,size=9,color="404040"); ps["A3"].alignment=Alignment(wrap_text=True,vertical="center")
oref="'SIPARIS - ORDER'"
ph=6
phdr=["AILE / FAMILY","SIPARIS KOLI","PALET ESDEGER","TAM PALET","GERCEK PALET","NET AGIRLIK kg","HACIM m3"]
pw=[24,13,14,11,15,14,12]
for j,(txt,w) in enumerate(zip(phdr,pw)):
    col=get_column_letter(j+1); ps.column_dimensions[col].width=w; Hd(ps[f"{col}{ph}"])
ps.row_dimensions[ph].height=30
fams=["ECO","PREMIUM","DIAMOND","ELEGANT","SET-ECO","SET-PREMIUM","SET-DIAMOND"]
flabel={"ECO":"ECO CUTLERY","PREMIUM":"PREMIUM CUTLERY","DIAMOND":"DIAMOND CUTLERY","ELEGANT":"ELEGANT CUTLERY",
 "SET-ECO":"ECO SETS","SET-PREMIUM":"PREMIUM SETS","SET-DIAMOND":"DIAMOND SETS"}
p0=ph+1
for k,fam in enumerate(fams):
    r=p0+k
    ps[f"A{r}"]=flabel[fam]; ps[f"A{r}"].font=Font(bold=True); ps[f"I{r}"]=fam
    ps[f"B{r}"]=f'=SUMIFS({oref}!$L${first}:$L${last},{oref}!$S${first}:$S${last},$I{r},{oref}!$D${first}:$D${last},"PALET")'
    ps[f"C{r}"]=f"=SUMIF({oref}!$S${first}:$S${last},$I{r},{oref}!$N${first}:$N${last})"
    ps[f"D{r}"]=f"=INT(C{r})"; ps[f"E{r}"]=f"=IF(C{r}=0,0,CEILING(C{r},1))"
    ps[f"F{r}"]=f"=SUMIF({oref}!$S${first}:$S${last},$I{r},{oref}!$P${first}:$P${last})"
    ps[f"G{r}"]=f"=SUMIF({oref}!$S${first}:$S${last},$I{r},{oref}!$Q${first}:$Q${last})"
    num0(ps[f"B{r}"]); pal(ps[f"C{r}"]); ps[f"D{r}"].number_format='0'; ps[f"E{r}"].number_format='0'; wt(ps[f"F{r}"]); vol(ps[f"G{r}"])
    for col in "ABCDEFG":
        cc=ps[f"{col}{r}"]; cc.border=b_all
        if col=="E": cc.fill=PatternFill("solid",fgColor=OUTBG); cc.font=Font(bold=True)
ps.column_dimensions["I"].hidden=True
dr=p0+len(fams)
ps[f"A{dr}"]="KOPUK / FOAM (DOKME)"; ps[f"A{dr}"].font=Font(bold=True,color="833C00")
ps[f"A{dr}"].fill=PatternFill("solid",fgColor=DOKMEBG)
ps[f"B{dr}"]=f'=SUMIF({oref}!$D${first}:$D${last},"DOKME",{oref}!$L${first}:$L${last})'
ps[f"C{dr}"]=0; ps[f"D{dr}"]=0; ps[f"E{dr}"]=0
ps[f"F{dr}"]=f'=SUMIF({oref}!$D${first}:$D${last},"DOKME",{oref}!$P${first}:$P${last})'
ps[f"G{dr}"]=f'=SUMIF({oref}!$D${first}:$D${last},"DOKME",{oref}!$Q${first}:$Q${last})'
num0(ps[f"B{dr}"]); pal(ps[f"C{dr}"]); wt(ps[f"F{dr}"]); vol(ps[f"G{dr}"])
for col in "ABCDEFG":
    ps[f"{col}{dr}"].border=b_all
    if col!="A": ps[f"{col}{dr}"].fill=PatternFill("solid",fgColor="FBE9DD")
pt=dr+1
ps[f"A{pt}"]="TOPLAM / GRAND TOTAL"; ps[f"A{pt}"].font=Font(bold=True,color=WHITE)
ps[f"A{pt}"].fill=PatternFill("solid",fgColor=BRAND); ps[f"A{pt}"].alignment=Alignment(horizontal="right")
for col in "BCDEFG": ps[f"{col}{pt}"]=f"=SUM({col}{p0}:{col}{pt-1})"
num0(ps[f"B{pt}"]); pal(ps[f"C{pt}"]); ps[f"D{pt}"].number_format='0'; ps[f"E{pt}"].number_format='0'; wt(ps[f"F{pt}"]); vol(ps[f"G{pt}"])
for col in "BCDEFG":
    c=ps[f"{col}{pt}"]; c.font=Font(bold=True); c.fill=PatternFill("solid",fgColor="D9E1F2"); c.border=b_box

tb=pt+2
ps.merge_cells(f"A{tb}:G{tb}"); ps[f"A{tb}"]="TIR / TRUCK YUKLEME (hacme gore / by volume)"
ps[f"A{tb}"].font=Font(bold=True,color=WHITE,size=11); ps[f"A{tb}"].fill=PatternFill("solid",fgColor="833C00")
ps[f"A{tb}"].alignment=Alignment(vertical="center"); ps.row_dimensions[tb].height=20
def trow(r,label,formula,kind,hl=False):
    ps.merge_cells(f"A{r}:D{r}"); ps[f"A{r}"]=label; ps[f"A{r}"].font=Font(bold=True,size=10); ps[f"A{r}"].alignment=Alignment(horizontal="right",vertical="center")
    ps.merge_cells(f"E{r}:G{r}"); c=ps[f"E{r}"]; c.value=formula; c.alignment=Alignment(horizontal="center",vertical="center")
    c.font=Font(bold=True,size=12,color="C00000" if hl else "000000"); c.border=b_box
    if hl: c.fill=PatternFill("solid",fgColor=DOKMEBG)
    {"vol":vol,"pct":pct,"m":money}.get(kind,lambda x:setattr(x,"number_format","0"))(c)
    for col in "ABCD": ps[f"{col}{r}"].border=b_all
trow(tb+1,"TIR KAPASITESI (m3):","='SIPARIS - ORDER'!$G$3","vol")
trow(tb+2,"TOPLAM SIPARIS HACMI (m3):",f"=G{pt}","vol")
trow(tb+3,"TIR DOLULUK ORANI:",f"=IF(E{tb+1}=0,0,G{pt}/E{tb+1})","pct")
trow(tb+4,"GEREKEN TIR ADEDI:",f"=IF(E{tb+1}=0,0,CEILING(G{pt}/E{tb+1},1))","int",hl=True)
trow(tb+5,"SON TIR'DA BOS HACIM (m3):",f"=IF(E{tb+1}=0,0,E{tb+4}*E{tb+1}-G{pt})","vol")
note=tb+7
ps.merge_cells(f"A{note}:G{note+3}")
ps[f"A{note}"]=("NOT: TIR dolulugu HACME gore hesaplanir. FAKTOR yuklemesi PALETLI + DOKME karisiktir. "
 "Paletli tirda pratik kullanilabilir hacim ~70 m3; standart tir 90 m3, cift dorse 120 m3 - ust sayfadaki TIR KAPASITESI hucresinden ayarlayin. "
 "DOKME kopuk urunlerin hacmi toplama dahildir ancak palet sayisina eklenmez. Nihai istifleme fabrikada teyit edilir.")
ps[f"A{note}"].font=Font(italic=True,size=9,color="404040"); ps[f"A{note}"].alignment=Alignment(wrap_text=True,vertical="top")

# ---------------- SHEET 3 : NOTES ----------------
nt=wb.create_sheet("ACIKLAMA - NOTES"); nt.sheet_view.showGridLines=False
nt.column_dimensions["A"].width=3; nt.column_dimensions["B"].width=112
lines=[
 ("FAKTOR - SIPARIS & HACIM HESAPLAMA / ORDER & VOLUME CALCULATOR","title"),("",""),
 ("NASIL KULLANILIR / HOW TO USE","h"),
 ("1) 'SIPARIS - ORDER' sayfasinda sari 'SIPARIS (KOLI)' sutununu (L) doldurun.","n"),
 ("   Ustten Musteri, Tarih ve TIR Kapasitesini girin (paletli ~70, standart 90, cift dorse 120 m3).","n"),
 ("2) Ust bantta KPI: Toplam Hacim, TIR Doluluk %, Gereken TIR adedi, Toplam Tutar (EUR).","n"),
 ("3) 'PALET & TIR OZETI' paletleri aile bazinda birlestirir + TIR dolulugunu gosterir.","n"),("",""),
 ("YUKLEME TIPI: PALET vs DOKME (karisik yukleme)","h"),
 ("FAKTOR yuklemesi PALETLI + DOKME karisiktir.","n"),
 ("PALET = Cutlery (ECO/PREMIUM/DIAMOND/ELEGANT + setler) paletli yuklenir; tam sira zorunlu.","n"),
 ("DOKME = XPS kopuk urunler (tepsi, meal box, hamburger/sandwich box) dokme yuklenir;","n"),
 ("   palet olusturmaz, serbest adet girilir, sadece HACME katkida bulunur.","n"),("",""),
 ("PALET DIZILIMI (sari H / I hucreleri)","h"),
 ("KOLI/SIRA (H) = bir palet katinda kac koli. SIRA/PALET (I) = kac kat. KOLI/PALET (J)=H x I (otomatik).","n"),
 ("ONAYLI (FAKTOR volume): Premium Fork 7x10=70, Premium Spoon 7x8=56, Premium Knife 7x11=77.","n"),
 ("DIGER urunlerde H/I bos - FAKTOR volume tablosundan / fabrikadan doldurun (urun adi uzerindeki nota bakin).","n"),
 ("Dikkat: dizilim KOLI KONFIGURASYONUNA gore degisir (or. 20'li vs 50'li pack farkli sonuc verir).","n"),
 ("H/I bos olsa bile hacim, agirlik, fiyat ve TIR doluluk hesaplanir; sadece palet sayisi 0 kalir.","n"),("",""),
 ("NEDEN KOLI/SIRA KATLARI?","h"),
 ("Bir palet sirasina farkli urun dizilirse koli yukseklikleri farkli olur, palet dengesiz yukselir.","n"),
 ("Her sira TEK urunle dolu olmali; siparis tam sira (KOLI/SIRA kati) girilir. Or. Premium 7/sira -> 7,14,21,28...","n"),("",""),
 ("FIYATLAR","h"),
 ("Fiyatlar FAKTOR Price Offer 28.12.2026, EUR / 1.000 adet, FCA Istanbul.","n"),
 ("TUTAR = (Siparis Adet / 1000) x Fiyat. Setlerde 'adet' = set adedidir.","n"),("",""),
 ("HESAPLAMALAR","h"),
 ("SIPARIS (ADET) = Koli x Adet/Koli | PALET (esdeger)=Koli/(Koli/Palet) | TAM SIRA=Koli/(Koli/Sira)","n"),
 ("NET AGIRLIK=Koli x (Adet/Koli x gr /1000) | HACIM=Koli x Koli Hacmi | TUTAR=(Adet/1000) x Fiyat","n"),("",""),
 ("RENK KODLARI","h"),
 ("Sari=veri girisi (siparis + palet dizilimi) | Yesil=otomatik sonuc | Turuncu=DOKME/kopuk | Gri=referans | Mavi=KPI.","n"),("",""),
 ("KAYNAKLAR","h"),
 ("FAKTOR Price Offer 28.12.2026 + FAKTOR Volume Calculation tablolari (11.06.26, 27.04.26 vb.).","n"),
 ("Setlerde agirlik/koli-ici-adet degerleri yaklasik olabilir - proforma oncesi teyit edin.","n"),
]
r=1
for txt,kind in lines:
    c=nt[f"B{r}"]; c.value=txt
    if kind=="title": c.font=Font(bold=True,color=WHITE,size=13); c.fill=PatternFill("solid",fgColor=BRAND); nt.row_dimensions[r].height=24; c.alignment=Alignment(vertical="center")
    elif kind=="h": c.font=Font(bold=True,color=BRAND,size=11); c.fill=PatternFill("solid",fgColor="D9E1F2")
    else: c.font=Font(size=10)
    r+=1

wb.active=wb.sheetnames.index("SIPARIS - ORDER")
out="FAKTOR_Siparis_Hacim_Hesaplama.xlsx"; wb.save(out); print("SAVED",out,"| rows",first,"-",last,"| total row",tr)
