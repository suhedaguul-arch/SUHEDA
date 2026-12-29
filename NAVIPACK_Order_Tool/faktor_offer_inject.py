import re, shutil, subprocess, os
XDIR="x"
S1=f"{XDIR}/xl/worksheets/sheet1.xml"
S2=f"{XDIR}/xl/worksheets/sheet2.xml"
ST=f"{XDIR}/xl/styles.xml"

# ---------- 1) styles.xml: add yellow fill + input xf + percent xf ----------
st=open(ST,encoding="utf-8").read()
# numFmt 166 = 0.0%
st=st.replace('<numFmt numFmtId="165" formatCode="[$€-2]\\ #,##0.00"/>',
              '<numFmt numFmtId="165" formatCode="[$€-2]\\ #,##0.00"/><numFmt numFmtId="166" formatCode="0.0%"/>')
st=re.sub(r'<numFmts count="(\d+)">', lambda m:f'<numFmts count="{int(m.group(1))+1}">', st)
# add yellow fill -> becomes fillId 6
st=re.sub(r'(<fills count=")(\d+)(">)(.*?)(</fills>)',
   lambda m:m.group(1)+str(int(m.group(2))+1)+m.group(3)+m.group(4)+
   '<fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/><bgColor indexed="64"/></patternFill></fill>'+m.group(5),
   st, flags=re.S)
YELLOW_FILL=6
# append two cellXfs: input(147) percent(148)
inp_xf=f'<xf numFmtId="1" fontId="11" fillId="{YELLOW_FILL}" borderId="3" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>'
pct_xf='<xf numFmtId="166" fontId="11" fillId="0" borderId="3" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>'
m=re.search(r'<cellXfs count="(\d+)">',st); base=int(m.group(1))
S_INPUT=base      # 147
S_PCT=base+1      # 148
st=re.sub(r'(<cellXfs count=")(\d+)(">)', lambda m:m.group(1)+str(int(m.group(2))+2)+m.group(3), st)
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

def strip_cols_from(rowxml, minidx):
    # remove <c r="XX.."> cells whose column index >= minidx
    def keep(m):
        ref=re.match(r'<c r="([A-Z]+)\d+"',m.group(0)).group(1)
        return "" if col_idx(ref)>=minidx else m.group(0)
    return re.sub(r'<c r="[A-Z]+\d+"(?:\s[^>]*)?(?:/>|>.*?</c>)', keep, rowxml, flags=re.S)

def edit_row(xml, rownum, cells_xml, minstrip):
    pat=re.compile(r'(<row r="%d"[^>]*>)(.*?)(</row>)'%rownum, re.S)
    m=pat.search(xml)
    if not m:
        return xml, False
    body=strip_cols_from(m.group(2), minstrip)
    return xml[:m.start()]+m.group(1)+body+cells_xml+m.group(3)+xml[m.end():], True

def insert_row(xml, rownum, cells_xml, spans):
    # build a <row> and insert before first row with r>rownum, else before </sheetData>
    rowxml=f'<row r="{rownum}" spans="{spans}" x14ac:dyDescent="0.2">{cells_xml}</row>'
    for m in re.finditer(r'<row r="(\d+)"', xml):
        if int(m.group(1))>rownum:
            return xml[:m.start()]+rowxml+xml[m.start():]
    return xml.replace("</sheetData>", rowxml+"</sheetData>")

# ---------- 2) sheet1 (CUTLERY) ----------
s1=open(S1,encoding="utf-8").read()
BL={8:27,9:9,10:9,11:9,12:9,15:7,16:7,17:7,18:7,21:7,22:7,23:7,26:7,27:7,28:7,
    31:12,32:12,33:9,34:5,35:8,36:4,39:10,40:5,41:5,42:10,43:5}
HEADERS=[7,14,20,25,30,38]
hdr_cells=lambda: (c_str(f"O{h}",S_HDR,"BOX / LAYER")+c_str(f"P{h}",S_HDR,"ORDER (boxes)")+
    c_str(f"Q{h}",S_HDR,"ORDER full layers")+c_str(f"R{h}",S_HDR,"ORDER (pcs)")+
    c_str(f"S{h}",S_HDR,"VOLUME (m\u00b3)")+c_str(f"T{h}",S_HDR,"AMOUNT (\u20ac)"))
for h in HEADERS:
    s1,ok=edit_row(s1,h, c_str(f"O{h}",S_HDR,"BOX / LAYER")+c_str(f"P{h}",S_HDR,"ORDER (boxes)")+
        c_str(f"Q{h}",S_HDR,"ORDER full layers")+c_str(f"R{h}",S_HDR,"ORDER (pcs)")+
        c_str(f"S{h}",S_HDR,"VOLUME (m\u00b3)")+c_str(f"T{h}",S_HDR,"AMOUNT (\u20ac)"),15)
    assert ok, f"hdr {h}"
for n,bl in BL.items():
    cells=(c_num(f"O{n}",S_INT,bl)+c_empty(f"P{n}",S_INPUT)+
        c_f(f"Q{n}",S_INT,f'IF(OR(P{n}="",O{n}=""),0,CEILING(P{n},O{n}))')+
        c_f(f"R{n}",S_THOU,f'Q{n}*J{n}')+c_f(f"S{n}",S_VOL,f'Q{n}*L{n}')+
        c_f(f"T{n}",S_EUR,f'R{n}/1000*M{n}'))
    s1,ok=edit_row(s1,n,cells,15); assert ok,f"data {n}"
# totals row 44 (new)
tot=(c_str("O44",S_HDR,"TOTAL")+c_empty("P44",S_HDR)+c_empty("Q44",S_HDR)+
     c_f("R44",S_THOU,"SUM(R8:R43)")+c_f("S44",S_VOL,"SUM(S8:S43)")+c_f("T44",S_EUR,"SUM(T8:T43)"))
s1=insert_row(s1,44,tot,"15:20")
# summary rows 46-49 (new)
s1=insert_row(s1,46, c_str("O46",S_HDR,"TOTAL VOLUME m\u00b3 (cutlery + foam)")+c_empty("P46",S_HDR)+c_empty("Q46",S_HDR)+c_empty("R46",S_HDR)+c_empty("S46",S_HDR)+c_f("T46",S_VOL,"S44+'FOAM PRODUCTS'!O22"),"15:20")
s1=insert_row(s1,47, c_str("O47",S_HDR,"TRUCK CAPACITY m\u00b3 (edit)")+c_empty("P47",S_HDR)+c_empty("Q47",S_HDR)+c_empty("R47",S_HDR)+c_empty("S47",S_HDR)+c_num("T47",S_INPUT,90),"15:20")
s1=insert_row(s1,48, c_str("O48",S_HDR,"TRUCK FILL %")+c_empty("P48",S_HDR)+c_empty("Q48",S_HDR)+c_empty("R48",S_HDR)+c_empty("S48",S_HDR)+c_f("T48",S_PCT,"IF(T47=0,0,T46/T47)"),"15:20")
s1=insert_row(s1,49, c_str("O49",S_HDR,"TRUCKS NEEDED")+c_empty("P49",S_HDR)+c_empty("Q49",S_HDR)+c_empty("R49",S_HDR)+c_empty("S49",S_HDR)+c_f("T49",S_INT,"IF(T47=0,0,CEILING(T46/T47,1))"),"15:20")
# dimension
s1=re.sub(r'<dimension ref="[^"]*"/>','<dimension ref="A1:T49"/>',s1)
# col widths O-T (15-20)
s1=s1.replace('</cols>', '<col min="15" max="15" width="11" customWidth="1"/><col min="16" max="16" width="13" customWidth="1"/><col min="17" max="17" width="13" customWidth="1"/><col min="18" max="18" width="13" customWidth="1"/><col min="19" max="19" width="12" customWidth="1"/><col min="20" max="20" width="13" customWidth="1"/></cols>')
# merge label cells O:S for summary + totals
s1=re.sub(r'(<mergeCells count=")(\d+)(">)', lambda m:m.group(1)+str(int(m.group(2))+5)+m.group(3), s1)
s1=s1.replace('</mergeCells>', '<mergeCell ref="O44:Q44"/><mergeCell ref="O46:S46"/><mergeCell ref="O47:S47"/><mergeCell ref="O48:S48"/><mergeCell ref="O49:S49"/></mergeCells>')
open(S1,"w",encoding="utf-8").write(s1)

# ---------- 3) sheet2 (FOAM) ----------
s2=open(S2,encoding="utf-8").read()
FHDR=[8,16]; FDATA=list(range(9,15))+list(range(17,22))
for h in FHDR:
    s2,ok=edit_row(s2,h, c_str(f"M{h}",S_HDR,"ORDER (boxes)")+c_str(f"N{h}",S_HDR,"ORDER (pcs)")+
        c_str(f"O{h}",S_HDR,"VOLUME (m\u00b3)")+c_str(f"P{h}",S_HDR,"AMOUNT (\u20ac)"),13); assert ok,f"fhdr {h}"
for n in FDATA:
    cells=(c_empty(f"M{n}",S_INPUT)+c_f(f"N{n}",S_THOU,f'M{n}*J{n}')+
           c_f(f"O{n}",S_VOL,f'M{n}*K{n}')+c_f(f"P{n}",S_EUR,f'N{n}/1000*L{n}'))
    s2,ok=edit_row(s2,n,cells,13); assert ok,f"fdata {n}"
tot2=(c_str("M22",S_HDR,"TOTAL")+c_f("N22",S_THOU,"SUM(N9:N21)")+c_f("O22",S_VOL,"SUM(O9:O21)")+c_f("P22",S_EUR,"SUM(P9:P21)"))
s2=insert_row(s2,22,tot2,"13:16")
s2=re.sub(r'<dimension ref="[^"]*"/>','<dimension ref="A1:P22"/>',s2)
if '<cols>' in s2:
    s2=s2.replace('</cols>','<col min="13" max="13" width="13" customWidth="1"/><col min="14" max="14" width="13" customWidth="1"/><col min="15" max="15" width="12" customWidth="1"/><col min="16" max="16" width="13" customWidth="1"/></cols>')
else:
    s2=re.sub(r'(<sheetData>)', '<cols><col min="13" max="13" width="13" customWidth="1"/><col min="14" max="14" width="13" customWidth="1"/><col min="15" max="15" width="12" customWidth="1"/><col min="16" max="16" width="13" customWidth="1"/></cols>\\1', s2, count=1)
open(S2,"w",encoding="utf-8").write(s2)
print("XML edited OK. S_INPUT",S_INPUT,"S_PCT",S_PCT)
