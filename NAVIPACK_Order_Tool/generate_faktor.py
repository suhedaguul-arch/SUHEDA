import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter

# desc, colour, type, pcs/box, box_vol(m3), box/layer(H), layer/pallet(I), src('C'=confirmed/'E'=estimate),
# weight_gr/pc, price EUR/1000, family, hint
P=[
 # ---- ECO CUTLERY (PALLET) ----
 ("ECO DESSERT SPOON (small 125mm)","WHITE / TRANSP.","PALLET",2000,0.008,27,12,"C",1.2,4.5,"ECO","Box 270x185x170. Arrangement 27x12=324/pallet confirmed from FAKTOR volume 27.04.26 (2000/box)."),
 ("ECO FORK","WHITE / TRANSP.","PALLET",2000,0.013,9,12,"E",1.5,5.0,"ECO","Box 340x225x175. Estimate (no current 2000/box data; old 7000/box = 63/pallet). Confirm with factory."),
 ("ECOPLUS FORK","WHITE / TRANSP.","PALLET",2000,0.015,9,11,"E",2.0,5.75,"ECO","Box 350x225x190. Estimate from box size. Confirm with factory."),
 ("ECO SPOON","WHITE / TRANSP.","PALLET",2000,0.021,9,9,"E",1.9,5.75,"ECO","Box 350x245x240. Estimate from box size. Confirm with factory."),
 ("ECO KNIFE","WHITE / TRANSP.","PALLET",2000,0.012,9,13,"E",1.6,5.5,"ECO","Box 350x210x160. Estimate from box size. Confirm with factory."),
 # ---- PREMIUM CUTLERY (PALLET) ----
 ("PREMIUM DESSERT SPOON","TRANSP./WHITE/BLACK","PALLET",2000,0.0194,7,9,"E",2.5,7.75,"PREMIUM","Box 305x270x235. Estimate (analog to Premium cutlery). Confirm with factory."),
 ("PREMIUM FORK","TRANSP./WHITE/BLACK","PALLET",2000,0.0239,7,10,"C",2.8,7.75,"PREMIUM","Box 370x300x215. 7x10=70/pallet CONFIRMED from FAKTOR volume 11.06.26 (50pcs/pack, 2000/box)."),
 ("PREMIUM SPOON","TRANSP./WHITE/BLACK","PALLET",2000,0.0277,7,8,"C",2.7,7.75,"PREMIUM","Box 360x285x270. 7x8=56/pallet CONFIRMED (FAKTOR volume 11.06.26)."),
 ("PREMIUM KNIFE","TRANSP./WHITE/BLACK","PALLET",2000,0.0178,7,11,"C",2.7,7.5,"PREMIUM","Box 360x275x180. 7x11=77/pallet CONFIRMED (FAKTOR volume 11.06.26)."),
 # ---- DIAMOND CUTLERY (PALLET) ----
 ("DIAMOND FORK","TRANSP./WHITE/BLACK","PALLET",2000,0.024,7,10,"E",3.9,10.0,"DIAMOND","Box 375x310x210 (almost identical to Premium Fork). Estimate = mirror Premium. Confirm with factory."),
 ("DIAMOND SPOON","TRANSP./WHITE/BLACK","PALLET",2000,0.031,7,8,"E",3.8,10.0,"DIAMOND","Box 375x305x275. Estimate = mirror Premium Spoon. Confirm with factory."),
 ("DIAMOND KNIFE","TRANSP./WHITE/BLACK","PALLET",2000,0.020,7,12,"E",3.7,10.0,"DIAMOND","Box 375x305x175. Estimate. Confirm with factory."),
 # ---- ELEGANT CUTLERY (PALLET) ----
 ("ELEGANT FORK","TRANSP./WHITE/BLACK","PALLET",2000,0.023,7,10,"E",3.5,9.5,"ELEGANT","Box 380x280x220. Estimate from box size. Confirm with factory."),
 ("ELEGANT SPOON","TRANSP./WHITE/BLACK","PALLET",2000,0.028,7,8,"E",3.5,9.5,"ELEGANT","Box 380x280x270. Estimate from box size. Confirm with factory."),
 ("ELEGANT KNIFE","TRANSP./WHITE/BLACK","PALLET",2000,0.017,7,12,"E",3.5,9.5,"ELEGANT","Box 380x265x170. Estimate from box size. Confirm with factory."),
 # ---- SETS WITH NAPKIN (PALLET) ----
 ("ECO SET 3in1 (Fork+Knife+Napkin)","WHITE","PALLET",500,0.048,12,5,"E",5.0,21.0,"SET-ECO","Box 400x300x400, 500 sets/box. Estimate = same box as Eco Set 4in1. Confirm with factory."),
 ("ECO SET 4in1 (Fork+Spoon+Knife+Napkin)","WHITE","PALLET",500,0.048,12,5,"C",6.0,30.0,"SET-ECO","Box 400x300x400, 500 sets/box. 60/pallet CONFIRMED from FAKTOR volume 10.06.26 (500/box)."),
 ("PREMIUM SET 3in1 (Fork+Knife+Napkin)","WHITE / TRANSP.","PALLET",500,0.048,9,5,"E",7.9,26.0,"SET-PREMIUM","Box 400x300x400, 500 sets/box. Estimate (vol 1000/box=45; 500/box box is smaller, expect more). Confirm."),
 ("PREMIUM SET 4in1 (Fork+Spoon+Knife+Napkin)","WHITE / TRANSP.","PALLET",500,0.048,5,5,"E",10.8,37.0,"SET-PREMIUM","Box 400x300x400, 500 sets/box. Estimate (vol 1000/box=25). Confirm with factory."),
 ("DIAMOND SET 3in1 (Fork+Knife+Napkin)","WHITE","PALLET",500,0.072,8,5,"E",11.0,31.0,"SET-DIAMOND","Box 600x400x300, 500 sets/box. Estimate from box size. Confirm with factory."),
 ("DIAMOND SET 4in1 (Fork+Spoon+Knife+Napkin)","WHITE","PALLET",500,0.072,4,4,"E",13.8,44.0,"SET-DIAMOND","Box 600x400x300, 500 sets/box. Estimate (vol 27.04.26 1000/box=16). Confirm with factory."),
 # ---- SETS WITHOUT NAPKIN (PALLET) ----
 ("PREMIUM SET 1in1 (Dessert Spoon)","WHITE","PALLET",500,0.032,10,6,"E",2.5,14.0,"SET-PREMIUM","Box 400x200x400. Est (vol 05.01.26 1000/box=60). Box pcs (100x5=500) to confirm."),
 ("PREMIUM SET 1in1 (Spoon)","WHITE","PALLET",500,0.032,5,8,"E",2.8,14.0,"SET-PREMIUM","Box 400x200x400. Est (vol 1000/box=40). Box pcs to confirm."),
 ("PREMIUM SET 2in1 (Fork+Knife)","WHITE","PALLET",500,0.048,5,8,"E",5.5,24.0,"SET-PREMIUM","Box 400x300x400. Est (vol 1000/box=40). Box pcs to confirm."),
 ("DIAMOND SET 1in1 (Spoon)","WHITE","PALLET",500,0.032,10,6,"E",3.8,16.5,"SET-DIAMOND","Box 400x200x400. Estimate. Box pcs to confirm."),
 ("DIAMOND SET 2in1 (Fork+Knife)","WHITE","PALLET",500,0.048,5,8,"E",7.6,28.0,"SET-DIAMOND","Box 400x300x400. Estimate. Box pcs to confirm."),
 # ---- FOAM TRAYS (BULK) ----
 ("MOD 2 REGULAR TRAY SMALL","WHITE","BULK",250,0.05,None,None,"-",2.8,3.0,"FOAM","XPS foam - loaded in bulk, no pallet."),
 ("MOD 1 REGULAR TRAY MEDIUM","WHITE","BULK",250,0.06,None,None,"-",3.6,3.8,"FOAM","XPS foam - bulk."),
 ("MOD 16-A REGULAR TRAY BIG","WHITE","BULK",150,0.06,None,None,"-",5.8,3.8,"FOAM","XPS foam - bulk."),
 ("MOD 7 REGULAR TRAY DEEP","WHITE","BULK",200,0.065,None,None,"-",5.5,4.8,"FOAM","XPS foam - bulk."),
 ("MOD 122-B DEEP TRAY","WHITE","BULK",100,0.1,None,None,"-",12.5,6.0,"FOAM","XPS foam - bulk."),
 ("MOD 8-C BIG TRAY","WHITE","BULK",75,0.055,None,None,"-",12.0,4.2,"FOAM","XPS foam - bulk."),
 # ---- FOAM MEAL BOXES (BULK) ----
 ("MB-1 MEAL BOX 1 COMP.","WHITE","BULK",100,0.075,None,None,"-",10.0,4.2,"FOAM","XPS foam - bulk."),
 ("MB-2 MEAL BOX 2 COMP.","WHITE","BULK",100,0.075,None,None,"-",10.0,4.2,"FOAM","XPS foam - bulk."),
 ("MB-3 MEAL BOX 3 COMP.","WHITE","BULK",100,0.075,None,None,"-",10.0,4.2,"FOAM","XPS foam - bulk."),
 ("HB-6 HAMBURGER BOX","WHITE","BULK",500,0.13,None,None,"-",4.5,12.6,"FOAM","XPS foam - bulk (2 packs/box)."),
 ("HB-10 SANDWICH BOX","WHITE","BULK",200,0.075,None,None,"-",7.0,7.0,"FOAM","XPS foam - bulk (2 packs/box)."),
]
TRUCK_DEFAULT=90
CUR="EUR"

BRAND="1F3864"; HEADER="305496"; INPUTBG="FFF2CC"; INPUTHD="BF8F00"
OUTBG="E2EFDA"; OUTHD="548235"; REFBG="F2F2F2"; REFHD="A6A6A6"; KPIBG="DDEBF7"
BULKBG="FCE4D6"; WHITE="FFFFFF"; CONFBG="C6EFCE"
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
ws=wb.active; ws.title="ORDER"; ws.sheet_view.showGridLines=False

ws.merge_cells("A1:E4")
t=ws["A1"]; t.value="FAKTOR D.O.O.\nORDER & VOLUME CALCULATOR\n(palletized + bulk)"
t.font=Font(bold=True,color=WHITE,size=13); t.fill=PatternFill("solid",fgColor=BRAND)
t.alignment=Alignment(horizontal="left",vertical="center",wrap_text=True)
def lbl(cell,txt):
    ws[cell]=txt; ws[cell].font=Font(bold=True,size=9); ws[cell].alignment=Alignment(horizontal="right",vertical="center")
def inp(cell,val,fmt=None):
    c=ws[cell]; c.value=val; c.fill=PatternFill("solid",fgColor=INPUTBG); c.border=b_box
    c.alignment=Alignment(horizontal="center",vertical="center"); c.font=Font(bold=True)
    if fmt:fmt(c)
    return c
lbl("F1","CUSTOMER:"); ws.merge_cells("G1:I1"); inp("G1","FAKTOR D.O.O.")
lbl("F2","DATE:"); inp("G2","=TODAY()"); ws["G2"].number_format="dd.mm.yyyy"
lbl("F3","TRUCK CAPACITY (m3):"); inp("G3",TRUCK_DEFAULT)
_tc=Comment("FAKTOR loading is PALLETIZED + BULK (mixed).\nPalletized truck ~ 70 m3 usable.\nStandard truck = 90 m3, double trailer = 120 m3.\nFill is calculated BY VOLUME - edit this cell as needed.","Smartpack")
_tc.width=250;_tc.height=100; ws["G3"].comment=_tc

HR=6
cols=[("A","NO",4),("B","PRODUCT",30),("C","COLOUR",18),("D","LOADING\nTYPE",10),
 ("E","PCS/BOX",10),("F","BOX VOL\nm3",9),("G","BOX NET\nkg",8),
 ("H","BOX/LAYER",10),("I","LAYER/\nPALLET",9),("J","BOX/\nPALLET",8),
 ("K","PRICE/1000\nEUR",10),("L","ORDER\n(BOXES) ***",12),
 ("M","ORDER\n(PCS)",11),("N","PALLETS\n(equiv.)",9),("O","FULL\nLAYERS",8),
 ("P","NET WEIGHT\nkg",11),("Q","VOLUME\nm3",9),("R","AMOUNT\nEUR",12),("S","FAMILY",12)]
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
    desc,colour,typ,pcsbox,bvol,bpl,lpp,src,wgr,price,fam,hint=row
    ws[f"A{r}"]=i+1; ws[f"B{r}"]=desc; ws[f"C{r}"]=colour; ws[f"D{r}"]=typ
    ws[f"E{r}"]=pcsbox; ws[f"F{r}"]=bvol; ws[f"G{r}"]=f"=E{r}*{wgr}/1000"
    if bpl is not None: ws[f"H{r}"]=bpl
    if lpp is not None: ws[f"I{r}"]=lpp
    ws[f"J{r}"]=f'=IF(OR(H{r}="",I{r}="",H{r}="-"),0,H{r}*I{r})'
    ws[f"K{r}"]=price
    ws[f"L{r}"]=0
    ws[f"M{r}"]=f"=L{r}*E{r}"
    ws[f"N{r}"]=f'=IF(D{r}="BULK",0,IF(J{r}=0,0,L{r}/J{r}))'
    ws[f"O{r}"]=f'=IF(D{r}="BULK",0,IF(OR(H{r}="",H{r}=0,H{r}="-"),0,L{r}/H{r}))'
    ws[f"P{r}"]=f"=L{r}*G{r}"
    ws[f"Q{r}"]=f"=L{r}*F{r}"
    ws[f"R{r}"]=f'=IF(K{r}="",0,M{r}/1000*K{r})'
    ws[f"S{r}"]=fam
    num0(ws[f"E{r}"]); vol(ws[f"F{r}"]); wt(ws[f"G{r}"]); money(ws[f"K{r}"])
    num0(ws[f"L{r}"]); num0(ws[f"M{r}"]); pal(ws[f"N{r}"]); ws[f"O{r}"].number_format='0'
    wt(ws[f"P{r}"]); vol(ws[f"Q{r}"]); money(ws[f"R{r}"])
    for col in "ABCDEFGHIJK": ws[f"{col}{r}"].border=b_all
    ws[f"S{r}"].border=b_all; ws[f"S{r}"].fill=PatternFill("solid",fgColor=REFBG)
    # order input (L) always yellow
    kc=ws[f"L{r}"]; kc.fill=PatternFill("solid",fgColor=INPUTBG); kc.border=b_box
    kc.font=Font(bold=True); kc.alignment=Alignment(horizontal="center")
    # H/I: confirmed=green, estimate=yellow(editable), bulk=grey
    for col in "HI":
        hc=ws[f"{col}{r}"]; hc.border=b_box; hc.alignment=Alignment(horizontal="center")
        if typ=="BULK":
            hc.fill=PatternFill("solid",fgColor=REFBG); hc.font=Font(color="A6A6A6")
        elif src=="C":
            hc.fill=PatternFill("solid",fgColor=CONFBG); hc.font=Font(bold=True,color="006100")
        else:
            hc.fill=PatternFill("solid",fgColor=INPUTBG)
    for col in "MNOPQR": ws[f"{col}{r}"].fill=PatternFill("solid",fgColor=OUTBG); ws[f"{col}{r}"].border=b_all
    ws[f"B{r}"].font=Font(bold=True); ws[f"A{r}"].alignment=Alignment(horizontal="center")
    ws[f"C{r}"].font=Font(size=9); ws[f"C{r}"].alignment=Alignment(wrap_text=True,vertical="center")
    for col in "DEFGJK": ws[f"{col}{r}"].alignment=Alignment(horizontal="center")
    dcell=ws[f"D{r}"]
    if typ=="BULK":
        dcell.fill=PatternFill("solid",fgColor=BULKBG); dcell.font=Font(bold=True,color="833C00")
    else:
        dcell.font=Font(size=9,color="833C00")
    if hint:
        cm=Comment(hint,"Smartpack"); cm.width=300;cm.height=95; ws[f"B{r}"].comment=cm

last=first+len(P)-1; tr=last+1
ws.merge_cells(f"A{tr}:K{tr}")
a=ws[f"A{tr}"]; a.value="GRAND TOTAL"; a.font=Font(bold=True,color=WHITE,size=11)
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
kpi("L1","TOTAL\nVOLUME m3","=Q{tr}","vol")
kpi("L3","TRUCKS\nNEEDED","=IF($G$3=0,0,CEILING(Q{tr}/$G$3,1))","int")
kpi("P1","TRUCK\nFILL %","=IF($G$3=0,0,Q{tr}/$G$3)","pct")
kpi("P3",f"TOTAL\nAMOUNT {CUR}","=R{tr}","money")
ws.row_dimensions[1].height=26; ws.row_dimensions[3].height=26

nr=tr+1
ws.merge_cells(f"A{nr}:S{nr}")
ws[f"A{nr}"]=("*** For PALLET items, ORDER (BOXES) must be a MULTIPLE of BOX/LAYER (H): one pallet layer = one full single-product row. "
 "BULK (foam) items accept any quantity; they do not form pallets, they only add VOLUME. "
 "BOX/LAYER & LAYER/PALLET cells: GREEN = confirmed from FAKTOR volume tables; YELLOW = estimate from box size (editable - confirm with factory). "
 "Even if H/I are empty, volume / weight / price / truck fill are still calculated; only the pallet count stays 0.")
ws[f"A{nr}"].font=Font(italic=True,size=9,color="C00000"); ws[f"A{nr}"].alignment=Alignment(wrap_text=True,vertical="center")
ws.row_dimensions[nr].height=58

dv=DataValidation(type="custom",
    formula1=f'=IF(D{first}="BULK",L{first}>=0,IF(OR(H{first}="",H{first}=0,H{first}="-"),L{first}>=0,AND(L{first}>=0,MOD(L{first},H{first})=0)))',
    allow_blank=True,showInputMessage=True,showErrorMessage=True)
dv.promptTitle="ORDER (BOXES)"; dv.prompt=("PALLET item (arrangement set): enter a MULTIPLE of BOX/LAYER (H) e.g. 7,14,21,28.\n"
 "BULK item: any quantity - no pallet, volume only.")
dv.errorTitle="INVALID QUANTITY"; dv.error="For a PALLET item (arrangement set), the number must be a multiple of BOX/LAYER (H)."
ws.add_data_validation(dv); dv.sqref=f"L{first}:L{last}"
dvt=DataValidation(type="list",formula1='"PALLET,BULK"',allow_blank=False)
ws.add_data_validation(dvt); dvt.sqref=f"D{first}:D{last}"
kc=Comment("Enter the order in BOXES. For PALLET items with an arrangement set, only multiples of BOX/LAYER are accepted.","Smartpack")
kc.width=260;kc.height=90; ws[f"L{HR}"].comment=kc
dtc=Comment("PALLET = loaded on pallets (full single-product rows). BULK = foam, loose loading (any qty, no pallet).","Smartpack")
dtc.width=240;dtc.height=70; ws[f"D{HR}"].comment=dtc
hic=Comment("Pallet arrangement. BOX/LAYER = boxes in one pallet layer; LAYER/PALLET = number of layers; BOX/PALLET = product.\nGREEN = confirmed (FAKTOR volume tables). YELLOW = estimate, edit after factory confirmation.","Smartpack")
hic.width=290;hic.height=100; ws[f"H{HR}"].comment=hic

ws.freeze_panes=f"A{first}"

# ---------------- SHEET 2 : PALLET & TRUCK ----------------
ps=wb.create_sheet("PALLET & TRUCK"); ps.sheet_view.showGridLines=False
ps.merge_cells("A1:G2"); ps["A1"]="PALLET & TRUCK SUMMARY"
ps["A1"].font=Font(bold=True,color=WHITE,size=13); ps["A1"].fill=PatternFill("solid",fgColor=BRAND); ps["A1"].alignment=Alignment(horizontal="left",vertical="center")
ps.merge_cells("A3:G4")
ps["A3"]=("Half pallets are consolidated FIRST within the same product family (Diamond with Diamond, Premium with Premium, set with set). "
 "BULK foam items do not form pallets; they are loaded loose into the truck space / on top of pallets and only add volume. "
 "'REAL PALLETS' = each family's pallet-equivalent rounded up (for items with an arrangement set).")
ps["A3"].font=Font(italic=True,size=9,color="404040"); ps["A3"].alignment=Alignment(wrap_text=True,vertical="center")
oref="ORDER"
ph=6
phdr=["FAMILY","ORDER BOXES","PALLET EQUIV.","FULL PALLETS","REAL PALLETS","NET WEIGHT kg","VOLUME m3"]
pw=[24,13,14,13,14,14,12]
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
    ps[f"B{r}"]=f'=SUMIFS({oref}!$L${first}:$L${last},{oref}!$S${first}:$S${last},$I{r},{oref}!$D${first}:$D${last},"PALLET")'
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
ps[f"A{dr}"]="FOAM (BULK)"; ps[f"A{dr}"].font=Font(bold=True,color="833C00")
ps[f"A{dr}"].fill=PatternFill("solid",fgColor=BULKBG)
ps[f"B{dr}"]=f'=SUMIF({oref}!$D${first}:$D${last},"BULK",{oref}!$L${first}:$L${last})'
ps[f"C{dr}"]=0; ps[f"D{dr}"]=0; ps[f"E{dr}"]=0
ps[f"F{dr}"]=f'=SUMIF({oref}!$D${first}:$D${last},"BULK",{oref}!$P${first}:$P${last})'
ps[f"G{dr}"]=f'=SUMIF({oref}!$D${first}:$D${last},"BULK",{oref}!$Q${first}:$Q${last})'
num0(ps[f"B{dr}"]); pal(ps[f"C{dr}"]); wt(ps[f"F{dr}"]); vol(ps[f"G{dr}"])
for col in "ABCDEFG":
    ps[f"{col}{dr}"].border=b_all
    if col!="A": ps[f"{col}{dr}"].fill=PatternFill("solid",fgColor="FBE9DD")
pt=dr+1
ps[f"A{pt}"]="GRAND TOTAL"; ps[f"A{pt}"].font=Font(bold=True,color=WHITE)
ps[f"A{pt}"].fill=PatternFill("solid",fgColor=BRAND); ps[f"A{pt}"].alignment=Alignment(horizontal="right")
for col in "BCDEFG": ps[f"{col}{pt}"]=f"=SUM({col}{p0}:{col}{pt-1})"
num0(ps[f"B{pt}"]); pal(ps[f"C{pt}"]); ps[f"D{pt}"].number_format='0'; ps[f"E{pt}"].number_format='0'; wt(ps[f"F{pt}"]); vol(ps[f"G{pt}"])
for col in "BCDEFG":
    c=ps[f"{col}{pt}"]; c.font=Font(bold=True); c.fill=PatternFill("solid",fgColor="D9E1F2"); c.border=b_box

tb=pt+2
ps.merge_cells(f"A{tb}:G{tb}"); ps[f"A{tb}"]="TRUCK LOADING (by volume)"
ps[f"A{tb}"].font=Font(bold=True,color=WHITE,size=11); ps[f"A{tb}"].fill=PatternFill("solid",fgColor="833C00")
ps[f"A{tb}"].alignment=Alignment(vertical="center"); ps.row_dimensions[tb].height=20
def trow(r,label,formula,kind,hl=False):
    ps.merge_cells(f"A{r}:D{r}"); ps[f"A{r}"]=label; ps[f"A{r}"].font=Font(bold=True,size=10); ps[f"A{r}"].alignment=Alignment(horizontal="right",vertical="center")
    ps.merge_cells(f"E{r}:G{r}"); c=ps[f"E{r}"]; c.value=formula; c.alignment=Alignment(horizontal="center",vertical="center")
    c.font=Font(bold=True,size=12,color="C00000" if hl else "000000"); c.border=b_box
    if hl: c.fill=PatternFill("solid",fgColor=BULKBG)
    {"vol":vol,"pct":pct,"m":money}.get(kind,lambda x:setattr(x,"number_format","0"))(c)
    for col in "ABCD": ps[f"{col}{r}"].border=b_all
trow(tb+1,"TRUCK CAPACITY (m3):","=ORDER!$G$3","vol")
trow(tb+2,"TOTAL ORDER VOLUME (m3):",f"=G{pt}","vol")
trow(tb+3,"TRUCK FILL RATE:",f"=IF(E{tb+1}=0,0,G{pt}/E{tb+1})","pct")
trow(tb+4,"TRUCKS NEEDED:",f"=IF(E{tb+1}=0,0,CEILING(G{pt}/E{tb+1},1))","int",hl=True)
trow(tb+5,"EMPTY SPACE IN LAST TRUCK (m3):",f"=IF(E{tb+1}=0,0,E{tb+4}*E{tb+1}-G{pt})","vol")
note=tb+7
ps.merge_cells(f"A{note}:G{note+3}")
ps[f"A{note}"]=("NOTE: Truck fill is calculated BY VOLUME. FAKTOR loading is PALLETIZED + BULK (mixed). "
 "Usable volume of a palletized truck is ~70 m3; standard truck 90 m3, double trailer 120 m3 - set the TRUCK CAPACITY cell on the ORDER sheet. "
 "BULK foam volume is included in the total but not added to the pallet count. Final stacking is confirmed at the factory.")
ps[f"A{note}"].font=Font(italic=True,size=9,color="404040"); ps[f"A{note}"].alignment=Alignment(wrap_text=True,vertical="top")

# ---------------- SHEET 3 : NOTES ----------------
nt=wb.create_sheet("NOTES"); nt.sheet_view.showGridLines=False
nt.column_dimensions["A"].width=3; nt.column_dimensions["B"].width=112
lines=[
 ("FAKTOR - ORDER & VOLUME CALCULATOR (palletized + bulk)","title"),("",""),
 ("HOW TO USE","h"),
 ("1) On the 'ORDER' sheet, fill the yellow 'ORDER (BOXES)' column (L).","n"),
 ("   At the top set Customer, Date and Truck Capacity (palletized ~70, standard 90, double trailer 120 m3).","n"),
 ("2) Top banner KPIs: Total Volume, Truck Fill %, Trucks Needed, Total Amount (EUR).","n"),
 ("3) 'PALLET & TRUCK' consolidates pallets per family + shows truck loading.","n"),("",""),
 ("LOADING TYPE: PALLET vs BULK (mixed load)","h"),
 ("FAKTOR loading is PALLETIZED + BULK (mixed).","n"),
 ("PALLET = cutlery (ECO/PREMIUM/DIAMOND/ELEGANT + sets) is loaded on pallets; full rows required.","n"),
 ("BULK = XPS foam items (trays, meal boxes, hamburger/sandwich boxes) are loaded loose;","n"),
 ("   they do not form pallets, any quantity is allowed, they only add VOLUME.","n"),("",""),
 ("PALLET ARRANGEMENT (BOX/LAYER & LAYER/PALLET cells)","h"),
 ("BOX/LAYER (H) = boxes in one pallet layer. LAYER/PALLET (I) = number of layers. BOX/PALLET (J)=H x I (auto).","n"),
 ("GREEN cells = CONFIRMED from FAKTOR volume tables:","n"),
 ("   Premium Fork 7x10=70, Premium Spoon 7x8=56, Premium Knife 7x11=77, Eco Set 4in1 = 60/pallet.","n"),
 ("YELLOW cells = ESTIMATE from box dimensions - editable. Confirm with the factory before the proforma.","n"),
 ("Important: arrangement depends on BOX CONFIG (e.g. 20pcs/pack vs 50pcs/pack give different results).","n"),
 ("Even with empty H/I, volume, weight, price and truck fill are still calculated; only pallet count stays 0.","n"),("",""),
 ("WHY MULTIPLES OF BOX/LAYER?","h"),
 ("If a pallet layer mixes different products, box heights differ and the pallet becomes unstable.","n"),
 ("Each layer must be a single product; order in full layers (multiples of BOX/LAYER). E.g. Premium 7/layer -> 7,14,21,28...","n"),("",""),
 ("PRICES","h"),
 ("Prices from FAKTOR Price Offer 28.12.2026, EUR / 1,000 pcs, FCA Istanbul.","n"),
 ("AMOUNT = (Order Pcs / 1000) x Price. For sets, 'pcs' means number of sets.","n"),("",""),
 ("CALCULATIONS","h"),
 ("ORDER (PCS) = Boxes x Pcs/Box | PALLETS (equiv.) = Boxes / (Box/Pallet) | FULL LAYERS = Boxes / (Box/Layer)","n"),
 ("NET WEIGHT = Boxes x (Pcs/Box x gr /1000) | VOLUME = Boxes x Box Vol | AMOUNT = (Pcs/1000) x Price","n"),("",""),
 ("COLOUR KEY","h"),
 ("Yellow = input (order + estimated arrangement) | Green = confirmed arrangement | Light green/green output = result","n"),
 ("Orange = BULK/foam | Grey = reference | Blue = KPI.","n"),("",""),
 ("SOURCES","h"),
 ("FAKTOR Price Offer 28.12.2026 + FAKTOR Volume Calculation tables (11.06.26, 10.06.26, 27.04.26, etc.).","n"),
 ("Set weights / box-piece counts may be approximate - confirm before issuing the proforma.","n"),
]
r=1
for txt,kind in lines:
    c=nt[f"B{r}"]; c.value=txt
    if kind=="title": c.font=Font(bold=True,color=WHITE,size=13); c.fill=PatternFill("solid",fgColor=BRAND); nt.row_dimensions[r].height=24; c.alignment=Alignment(vertical="center")
    elif kind=="h": c.font=Font(bold=True,color=BRAND,size=11); c.fill=PatternFill("solid",fgColor="D9E1F2")
    else: c.font=Font(size=10)
    r+=1

wb.active=wb.sheetnames.index("ORDER")
out="FAKTOR_Order_Volume_Calculator.xlsx"; wb.save(out); print("SAVED",out,"| rows",first,"-",last,"| total row",tr)
