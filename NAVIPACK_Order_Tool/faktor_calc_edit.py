import warnings; warnings.filterwarnings("ignore")
import openpyxl, re, copy
from openpyxl.utils import get_column_letter, column_index_from_string

SRC="/root/.claude/uploads/ccc6d73c-6c89-5f59-be09-67f553c70fb3/a9c782c8-FAKTOR_Order_Volume_Calculator.xlsx"
OUT="/tmp/claude-0/s/545339360655/scratchpad/FAKTOR_Order_Volume_Calculator.xlsx"
wb=openpyxl.load_workbook(SRC)
ws=wb["ORDER"]

# --- 1) remove the custom (multiple-of-layer) data validation; keep the PALLET/BULK list ---
keep=[dv for dv in list(ws.data_validations.dataValidation) if dv.type!="custom"]
ws.data_validations.dataValidation=keep

# --- capture KPI cell styles before we touch them (label=L1, value=N1) ---
def grab(cell):
    return dict(font=copy.copy(cell.font),fill=copy.copy(cell.fill),
               align=copy.copy(cell.alignment),border=copy.copy(cell.border),nf=cell.number_format)
lab_sty=grab(ws["L1"]); val_sty=grab(ws["N1"])

# --- 2) unmerge KPI + banner merges (they span the column we delete) ---
for mr in ["L1:M1","N1:O1","P1:Q1","R1:S1","L3:M3","N3:O3","P3:Q3","R3:S3","A45:S45"]:
    if mr in [str(m) for m in ws.merged_cells.ranges]:
        ws.unmerge_cells(mr)
# clear old KPI cells
for c in ["L1","M1","N1","O1","P1","Q1","R1","S1","L3","M3","N3","O3","P3","Q3","R3","S3"]:
    ws[c].value=None

# --- 3) delete the FULL LAYERS column (O = col 15) ---
ws.delete_cols(15,1)
# columns after: ... N(pallets), O(net wt), P(volume), Q(amount), R(family)

# --- 4) rebuild GRAND TOTAL row (row 44): fix shifted SUM formulas ---
def setf(ref,f,nf,bold=True):
    c=ws[ref]; c.value=f; c.number_format=nf
    if bold: c.font=copy.copy(c.font)
ws["O44"]="=SUM(O7:O43)"; ws["O44"].number_format='#,##0.0'
ws["P44"]="=SUM(P7:P43)"; ws["P44"].number_format='0.000'
ws["Q44"]="=SUM(Q7:Q43)"; ws["Q44"].number_format='#,##0.00'

# --- 5) re-create KPI block within new table width (L..R) ---
def kpi(lcell,label,vcell,formula,nf,lmerge,vmerge):
    ws.merge_cells(lmerge)
    if vmerge: ws.merge_cells(vmerge)
    L=ws[lcell]; L.value=label; L.font=lab_sty["font"]; L.fill=lab_sty["fill"]; L.alignment=lab_sty["align"]; L.border=lab_sty["border"]
    V=ws[vcell]; V.value=formula; V.font=val_sty["font"]; V.fill=val_sty["fill"]; V.alignment=val_sty["align"]; V.border=val_sty["border"]; V.number_format=nf
# table is now 7 cols wide (L..R): vol/trucks value = 1 cell (N), fill/amount value = 2 cells (Q:R)
kpi("L1","TOTAL\nVOLUME m3","N1","=P44",'0.000',"L1:M1",None)
kpi("L3","TRUCKS\nNEEDED","N3","=IF($G$3=0,0,CEILING(P44/$G$3,1))",'0',"L3:M3",None)
kpi("O1","TRUCK\nFILL %","Q1","=IF($G$3=0,0,P44/$G$3)",'0.0%',"O1:P1","Q1:R1")
kpi("O3","TOTAL\nAMOUNT EUR","Q3","=Q44",'#,##0.00',"O3:P3","Q3:R3")

# --- 6) fix banner note (was: multiple-of-layer rule) + re-merge to new width ---
ws["A45"]=("*** ORDER (BOXES): the quantity is used EXACTLY as entered - no rounding to pallet layers. "
 "BOX/LAYER, LAYER/PALLET and PALLETS (equiv.) are shown for information only (a partial pallet appears as a fraction). "
 "BULK (foam) items do not form pallets; they only add VOLUME. BOX/LAYER cells: GREEN = confirmed, YELLOW = estimate (editable).")
ws.merge_cells("A45:R45")

# --- 7) fix PALLET & TRUCK sheet references to shifted ORDER columns ---
ps=wb["PALLET & TRUCK"]
colmap={"P":"O","Q":"P","S":"R"}  # netwt P->O, volume Q->P, family S->R (L,N,D,G unchanged)
# remap every absolute column token $X$ (start AND end of each ORDER range). Only P/Q/S occur, all inside ORDER! refs.
def fix(f):
    return re.sub(r'\$([PQS])\$', lambda m:"$"+colmap[m.group(1)]+"$", f)
for row in ps.iter_rows():
    for c in row:
        if isinstance(c.value,str) and "ORDER!" in c.value:
            c.value=fix(c.value)

wb.save(OUT)
print("SAVED",OUT)
