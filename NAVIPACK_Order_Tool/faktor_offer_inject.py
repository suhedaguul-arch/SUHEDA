import re
XDIR="x2"
S1=f"{XDIR}/xl/worksheets/sheet1.xml"
S2=f"{XDIR}/xl/worksheets/sheet2.xml"
ST=f"{XDIR}/xl/styles.xml"

# ---- styles: yellow input fill + xf ----
st=open(ST,encoding="utf-8").read()
st=re.sub(r'(<fills count=")(\d+)(">)(.*?)(</fills>)',
   lambda m:m.group(1)+str(int(m.group(2))+1)+m.group(3)+m.group(4)+
   '<fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/><bgColor indexed="64"/></patternFill></fill>'+m.group(5),
   st, flags=re.S)
YELLOW=6
inp_xf=f'<xf numFmtId="1" fontId="11" fillId="{YELLOW}" borderId="3" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>'
pct_xf='<xf numFmtId="166" fontId="11" fillId="0" borderId="3" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>'
# add 0.0% numFmt
st=st.replace('<numFmt numFmtId="165" formatCode="[$€-2]\\ #,##0.00"/>',
              '<numFmt numFmtId="165" formatCode="[$€-2]\\ #,##0.00"/><numFmt numFmtId="166" formatCode="0.0%"/>')
st=re.sub(r'<numFmts count="(\d+)">', lambda m:f'<numFmts count="{int(m.group(1))+1}">', st)
m=re.search(r'<cellXfs count="(\d+)">',st); base=int(m.group(1))
S_INPUT=base; S_PCT=base+1
st=re.sub(r'(<cellXfs count=")(\d+)(">)', lambda mm:mm.group(1)+str(int(mm.group(2))+2)+mm.group(3), st)
st=st.replace('</cellXfs>', inp_xf+pct_xf+'</cellXfs>')
open(ST,"w",encoding="utf-8").write(st)

S_HDR=27; S_INT=10; S_THOU=17; S_VOL=11; S_EUR=58
def esc(t): return t.replace("&","&amp;").replace("<","&lt;").replace(">","&gt;")
def c_str(ref,s,text): return f'<c r="{ref}" s="{s}" t="inlineStr"><is><t xml:space="preserve">{esc(text)}</t></is></c>'
def c_num(ref,s,v): return f'<c r="{ref}" s="{s}"><v>{v}</v></c>'
def c_f(ref,s,f): return f'<c r="{ref}" s="{s}"><f>{esc(f)}</f></c>'
def c_empty(ref,s): return f'<c r="{ref}" s="{s}"/>'
def col_idx(L):
    i=0
    for ch in L: i=i*26+(ord(ch)-64)
    return i
def strip_from(rowxml, minidx):
    def keep(m):
        ref=re.match(r'<c r="([A-Z]+)\d+"',m.group(0)).group(1)
        return "" if col_idx(ref)>=minidx else m.group(0)
    return re.sub(r'<c r="[A-Z]+\d+"(?:\s[^>]*)?(?:/>|>.*?</c>)', keep, rowxml, flags=re.S)
def edit_row(xml, rownum, cells_xml, minstrip):
    m=re.compile(r'(<row r="%d"[^>]*>)(.*?)(</row>)'%rownum, re.S).search(xml)
    if not m: return xml, False
    body=strip_from(m.group(2), minstrip)
    return xml[:m.start()]+m.group(1)+body+cells_xml+m.group(3)+xml[m.end():], True
def insert_row(xml, rownum, cells_xml, spans):
    rowxml=f'<row r="{rownum}" spans="{spans}" x14ac:dyDescent="0.2">{cells_xml}</row>'
    for m in re.finditer(r'<row r="(\d+)"', xml):
        if int(m.group(1))>rownum:
            return xml[:m.start()]+rowxml+xml[m.start():]
    return xml.replace("</sheetData>", rowxml+"</sheetData>")
def add_merges(xml, refs):
    if "<mergeCells" in xml:
        xml=re.sub(r'(<mergeCells count=")(\d+)(">)', lambda m:m.group(1)+str(int(m.group(2))+len(refs))+m.group(3), xml)
        xml=xml.replace('</mergeCells>', "".join(f'<mergeCell ref="{r}"/>' for r in refs)+'</mergeCells>')
    return xml

# ================= CUTLERY (sheet1) : order block O..Y (15..25) =================
s1=open(S1,encoding="utf-8").read()
# box/layer, layer/pallet per data row
ARR={8:(27,12),9:(9,12),10:(9,11),11:(9,9),12:(9,13),
 15:(7,9),16:(7,10),17:(7,8),18:(7,11),21:(7,10),22:(7,8),23:(7,12),
 26:(7,10),27:(7,8),28:(7,12),31:(12,5),32:(12,5),33:(9,5),34:(5,5),35:(8,5),36:(4,4),
 39:(10,6),40:(5,8),41:(5,8),42:(10,6),43:(5,8)}
HDRROWS=[7,14,20,25,30,38]
SECT={6:"PS ECO CUTLERY",13:"PS PREMIUM CUTLERY",19:"PS DIAMOND CUTLERY",
 24:"PS ELEGANT CUTLERY",29:"PS CUTLERY SET WITH NAPKIN",37:"PS CUTLERY SET WITHOUT NAPKIN"}
HDRS=[("O","BOX QTY PER LAYER"),("P","LAYER QTY PER PALLET"),("Q","BOX QTY PER PALLET"),
 ("R","PUT YOUR BOX ORDER HERE"),("S","BOX PRICE"),("T","ORDER OF BOX"),("U","ORDER OF QUANTITY"),
 ("V","ORDER NET WEIGHT (kg)"),("W","ORDER PALLET QTY"),("X","ORDER VOLUME (m3)"),("Y","TOTAL AMOUNT")]
# title band O1:Y5
s1,ok=edit_row(s1,1, c_str("O1",S_HDR,"ORDER CALCULATION  (fill only the yellow PUT YOUR BOX ORDER HERE column)"),15); assert ok
# section title repeats
for r,txt in SECT.items():
    s1,ok=edit_row(s1,r, c_str(f"O{r}",S_HDR,txt),15); assert ok,f"sect {r}"
# column headers on each header row
for h in HDRROWS:
    cells="".join(c_str(f"{c}{h}",S_HDR,t) for c,t in HDRS)
    s1,ok=edit_row(s1,h,cells,15); assert ok,f"hdr {h}"
# data rows
for n,(bl,lp) in ARR.items():
    cells=(c_num(f"O{n}",S_INT,bl)+c_num(f"P{n}",S_INT,lp)+c_f(f"Q{n}",S_INT,f"O{n}*P{n}")+
      c_num(f"R{n}",S_INPUT,0)+c_f(f"S{n}",S_EUR,f"M{n}/1000*J{n}")+
      c_f(f"T{n}",S_INT,f'IF(N(R{n})=0,0,CEILING(R{n},O{n}))')+
      c_f(f"U{n}",S_THOU,f"T{n}*J{n}")+c_f(f"V{n}",S_THOU,f"U{n}*G{n}/1000")+
      c_f(f"W{n}",S_VOL,f"IF(Q{n}=0,0,T{n}/Q{n})")+c_f(f"X{n}",S_VOL,f"L{n}*T{n}")+
      c_f(f"Y{n}",S_EUR,f"S{n}*T{n}"))
    s1,ok=edit_row(s1,n,cells,15); assert ok,f"data {n}"
# totals row 44
tot=(c_str("O44",S_HDR,"TOTAL")+c_empty("P44",S_HDR)+c_empty("Q44",S_HDR)+c_empty("R44",S_HDR)+c_empty("S44",S_HDR)+
 c_f("T44",S_INT,"SUM(T8:T43)")+c_f("U44",S_THOU,"SUM(U8:U43)")+c_f("V44",S_THOU,"SUM(V8:V43)")+
 c_f("W44",S_VOL,"SUM(W8:W43)")+c_f("X44",S_VOL,"SUM(X8:X43)")+c_f("Y44",S_EUR,"SUM(Y8:Y43)"))
s1=insert_row(s1,44,tot,"15:25")
# truck summary rows 46-49
s1=insert_row(s1,46, c_str("O46",S_HDR,"TOTAL VOLUME m3 (CUTLERY + FOAM)")+c_f("X46",S_VOL,"X44+'FOAM PRODUCTS'!Q22"),"15:25")
s1=insert_row(s1,47, c_str("O47",S_HDR,"TRUCK CAPACITY m3 (edit)")+c_num("X47",S_INPUT,90),"15:25")
s1=insert_row(s1,48, c_str("O48",S_HDR,"TRUCK FILL %")+c_f("X48",S_PCT,"IF(X47=0,0,X46/X47)"),"15:25")
s1=insert_row(s1,49, c_str("O49",S_HDR,"TRUCKS NEEDED")+c_f("X49",S_INT,"IF(X47=0,0,CEILING(X46/X47,1))"),"15:25")
s1=re.sub(r'<dimension ref="[^"]*"/>','<dimension ref="A1:Y49"/>',s1)
# col widths 15..25
widths="".join(f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>' for i,w in
  [(15,11),(16,12),(17,12),(18,16),(19,10),(20,11),(21,13),(22,14),(23,12),(24,13),(25,13)])
s1=s1.replace('</cols>', widths+'</cols>')
# merges: title band + section repeats + totals label + summary labels
mg=["O1:Y5"]+[f"O{r}:Y{r}" for r in SECT]+["O44:S44","O46:W46","O47:W47","O48:W48","O49:W49"]
s1=add_merges(s1,mg)
open(S1,"w",encoding="utf-8").write(s1)

# ================= FOAM (sheet2) : bulk order block M..R (13..18) =================
s2=open(S2,encoding="utf-8").read()
FHDRROWS=[8,16]; FDATA=list(range(9,15))+list(range(17,22))
FSECT={7:"XPS FOAM TRAYS",15:"XPS MEAL BOX"}
FHDRS=[("M","PUT YOUR BOX ORDER HERE"),("N","BOX PRICE"),("O","ORDER OF QUANTITY"),
 ("P","ORDER NET WEIGHT (kg)"),("Q","ORDER VOLUME (m3)"),("R","TOTAL AMOUNT")]
s2,ok=edit_row(s2,1, c_str("M1",S_HDR,"ORDER CALCULATION  (BULK - loose loading, any quantity)"),13); assert ok
for r,txt in FSECT.items():
    s2,ok=edit_row(s2,r, c_str(f"M{r}",S_HDR,txt),13); assert ok,f"fsect {r}"
for h in FHDRROWS:
    cells="".join(c_str(f"{c}{h}",S_HDR,t) for c,t in FHDRS)
    s2,ok=edit_row(s2,h,cells,13); assert ok,f"fhdr {h}"
for n in FDATA:
    cells=(c_num(f"M{n}",S_INPUT,0)+c_f(f"N{n}",S_EUR,f"L{n}/1000*J{n}")+
      c_f(f"O{n}",S_THOU,f"M{n}*J{n}")+c_f(f"P{n}",S_THOU,f"O{n}*G{n}/1000")+
      c_f(f"Q{n}",S_VOL,f"K{n}*M{n}")+c_f(f"R{n}",S_EUR,f"N{n}*M{n}"))
    s2,ok=edit_row(s2,n,cells,13); assert ok,f"fdata {n}"
tot2=(c_str("M22",S_HDR,"TOTAL")+c_empty("N22",S_HDR)+
  c_f("O22",S_THOU,"SUM(O9:O21)")+c_f("P22",S_THOU,"SUM(P9:P21)")+
  c_f("Q22",S_VOL,"SUM(Q9:Q21)")+c_f("R22",S_EUR,"SUM(R9:R21)"))
s2=insert_row(s2,22,tot2,"13:18")
s2=re.sub(r'<dimension ref="[^"]*"/>','<dimension ref="A1:R22"/>',s2)
fw="".join(f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>' for i,w in
  [(13,16),(14,11),(15,13),(16,14),(17,12),(18,13)])
if '<cols>' in s2:
    s2=s2.replace('</cols>', fw+'</cols>')
else:
    s2=re.sub(r'(<sheetData>)', '<cols>'+fw+'</cols>\\1', s2, count=1)
s2=add_merges(s2, ["M1:R6"]+[f"M{r}:R{r}" for r in FSECT])
open(S2,"w",encoding="utf-8").write(s2)
print("OK  S_INPUT",S_INPUT,"S_PCT",S_PCT)
