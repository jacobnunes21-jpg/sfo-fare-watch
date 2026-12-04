# Builds SFO_Weekly_Fare_Tracker.xlsx from fare_log.csv (one row per report date x destination x travel month).
# Usage: python3 build_tracker.py fare_log.csv SFO_Weekly_Fare_Tracker.xlsx
import csv, sys, datetime as dt
from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.workbook.properties import CalcProperties
src, dst = sys.argv[1], sys.argv[2]
A="Arial"; f=Font(name=A); b=Font(name=A,bold=True); hb=Font(name=A,bold=True,color="FFFFFF")
fill=PatternFill("solid",fgColor="1F4E79"); blue=Font(name=A,color="0000FF"); yel=PatternFill("solid",fgColor="FFF2CC")
D=lambda s: dt.date.fromisoformat(s) if s else None
import base64
CODES={"Lisbon":"LIS","Mexico City":"MEX","Rome":"FCO","London":"LHR","Lima":"LIM","Warsaw":"WAW","Berlin":"BER","Istanbul":"IST","Tokyo":"NRT","Paris":"CDG","Porto":"OPO"}
import os as _os
_dp=_os.path.join(_os.path.dirname(_os.path.abspath(__file__)),"destinations.csv")
if _os.path.exists(_dp):
    for _w in csv.DictReader(open(_dp)):
        if _w.get("code") and _w.get("city"): CODES[_w["city"].strip()]=_w["code"].strip()
def _leg(date,o,d):
    loc=lambda c: b'\x08\x01\x12\x03'+c.encode()
    body=b'\x12\x0a'+date.encode()+b'\x6a\x07'+loc(o)+b'\x72\x07'+loc(d)
    return b'\x1a'+bytes([len(body)])+body
def gf_url(dep,ret,dest):
    # Same Google Flights search link the weekly report email uses (SFO round trip, 2 adults + 2 children, economy)
    c=CODES.get(dest)
    if not (c and dep and ret): return ""
    m=b'\x08\x1c\x10\x02'+_leg(dep,"SFO",c)+_leg(ret,c,"SFO")+b'\x40\x01\x40\x01\x40\x02\x40\x02\x48\x01\x70\x01\x98\x01\x01'
    return "https://www.google.com/travel/flights?tfs="+base64.urlsafe_b64encode(m).decode().rstrip("=")+"&hl=en&gl=US&curr=USD"
rows=list(csv.DictReader(open(src)))
for r_ in rows:
    if not (r_.get("book_url") or "").strip(): r_["book_url"]=gf_url(r_["depart_date"],r_["return_date"],r_["destination"])
rows.sort(key=lambda r:(r["report_date"],r["travel_month"],float(r["lowest_usd"] or 0)))
wb=Workbook(); ws=wb.active; ws.title="Latest Chart"
hw=wb.create_sheet("How to Update"); lg=wb.create_sheet("Fare Log")
# How to
lines=[("Weekly SFO Fare Tracker",Font(name=A,bold=True,size=14)),("",f),("How it works",b),
("• Updated automatically at 6 AM on the 5th and 19th of each month by a Claude cloud task that scans Google Flights for the cheapest 10-day trip in each month.",f),
("• 'Fare Log' keeps every weekly report (one row per destination per travel month) as your price history.",f),
("• 'Latest Chart' finds the newest Report Date in the log and redraws the line chart from that week. Travel months roll forward on their own.",f),
("• It also compares each destination's cheapest fare against the previous week's report.",f),("",f),
("Manual edits",b),
("The master data lives in fare_log.csv in this same OneDrive folder; this workbook is rebuilt from it after every scan, so edits made here are overwritten.",f),
("To fix or add data permanently, edit fare_log.csv (or paste the email into Claude). To view an older week, type its date into the yellow cell B1 on 'Latest Chart'.",f),("",f),
("Booking links",b),("'Buy tickets' (Latest Chart col L) opens Google Flights for each destination's cheapest month; the grid under the table links every destination and month. Fare Log column N has the link for every row. Google Flights then hands off to the airline or booking site.",f),("",f),
("Legend",b),("Blue text in 'Fare Log' = values from the reports. Black = formulas. Yellow (Latest Chart B1) = report date shown; default is the newest.",f),("",f),
("Source: Google Flights scans. Fares = lowest round-trip total, USD, 2 adults + 2 children, economy, cheapest 10-day trip found in each month (dates vary).",Font(name=A,italic=True,size=9)),
("Last rebuilt: "+dt.date.today().isoformat(),Font(name=A,italic=True,size=9))]
for i,(t,ft) in enumerate(lines,1): hw.cell(i,1,t).font=ft
hw.column_dimensions['A'].width=125
# Log
cols=["Report Date","Travel Month","Depart Date","Return Date","Destination","Lowest Fare (USD)","vs Last Wk","Avg Top 5 (USD)","Cheapest Airline","Stops","Results (n)","Label","Notes","Book","Booking URL","Key"]
widths=[12,13,12,12,13,14,11,14,24,7,10,10,40,11,30,10]
for c,(v,w) in enumerate(zip(cols,widths),1):
    x=lg.cell(1,c,v); x.font=hb; x.fill=fill; x.alignment=Alignment(horizontal="center",wrap_text=True)
    lg.column_dimensions[x.column_letter].width=w
num=lambda s,t=int: (t(float(s)) if s not in ("",None) else None)
for r,row in enumerate(rows,2):
    vals=[D(row["report_date"]),D(row["travel_month"]),D(row["depart_date"]),D(row["return_date"]),row["destination"],
          num(row["lowest_usd"]),num(row["vs_last_wk"],float),num(row["avg_top5_usd"]),row["airline"],num(row["stops"]),num(row["n"]),row["label"],row["notes"]]
    for c,v in enumerate(vals,1): lg.cell(r,c,v).font=blue
    u=(row.get("book_url") or "").strip()
    if u:
        x=lg.cell(r,14,"View fares"); x.hyperlink=u; x.font=Font(name=A,color="0563C1",underline="single")
        lg.cell(r,15,u).font=Font(name=A,size=8,color="808080")
    lg.cell(r,16,row["report_date"]+"|"+row["destination"]+"|"+row["travel_month"]).font=Font(name=A,size=8,color="808080")
    for c,fmt in ((1,"m/d/yyyy"),(2,"mmm yyyy"),(3,"m/d/yyyy"),(4,"m/d/yyyy"),(6,"$#,##0"),(7,"+0.0%;-0.0%;0.0%"),(8,"$#,##0")): lg.cell(r,c).number_format=fmt
lg.freeze_panes="A2"; lg.auto_filter.ref=f"A1:P{max(2,len(rows)+1)}"
lg.column_dimensions['O'].hidden=True; lg.column_dimensions['P'].hidden=True
# Latest chart
L="'Fare Log'!"; UR=L+"$O$2:$O$20000"; KY=L+"$P$2:$P$20000"; RD=L+"$A$2:$A$20000"; TM=L+"$B$2:$B$20000"; DS=L+"$E$2:$E$20000"; LF=L+"$F$2:$F$20000"
ws["A1"]="Report date shown"; ws["A1"].font=b
ws["B1"]=f"=MAX({RD})"; ws["B1"].number_format="mmm d, yyyy"; ws["B1"].fill=yel; ws["B1"].font=b
ws["A2"]="Previous report"; ws["A2"].font=f
ws["B2"]=f"=IFERROR(_xlfn.MAXIFS({RD},{RD},\"<\"&$B$1),0)"; ws["B2"].number_format='mmm d, yyyy;;"None yet"'; ws["B2"].font=f
ws["D1"]="Updates automatically on the 5th and 19th of each month."; ws["D1"].font=Font(name=A,italic=True,size=9)
ws["A3"]="(month helper)"; ws["A3"].font=Font(name=A,size=8,color="808080")
C="BCDEFG"
for i,col in enumerate(C):
    fm=f"=_xlfn.MINIFS({TM},{RD},$B$1)" if i==0 else f"=_xlfn.MINIFS({TM},{RD},$B$1,{TM},\">\"&{C[i-1]}3)"
    c=ws[f"{col}3"]; c.value=fm; c.number_format="m/d/yyyy"; c.font=Font(name=A,size=8,color="808080")
    ws[f"{col}4"]=f'=IF({col}3=0,"",TEXT({col}3,"mmm yyyy"))'
for k,v in {"A4":"Destination","H4":"Lowest","I4":"Cheapest Month","J4":"Lowest (prev. report)","K4":"Change vs prev.","L4":"Buy tickets"}.items(): ws[k]=v
for c in "ABCDEFGHIJKL":
    x=ws[f"{c}4"]; x.font=hb; x.fill=fill; x.alignment=Alignment(horizontal="center",wrap_text=True)
ORDER=["Mexico City","Lisbon","Rome","Warsaw","Berlin","London","Lima","Istanbul","Tokyo","Paris"]
_latest=max((r_["report_date"] for r_ in rows),default="")
_have=[r_["destination"] for r_ in rows if r_["report_date"]==_latest]
dests=[d for d in ORDER if d in _have]+sorted(set(_have)-set(ORDER))  # only cities in the newest report
N=len(dests); LAST=4+N; NOTE=LAST+2; BT=NOTE+1; BH=BT+1; BG=BH+1; CH=BG+N+2
for j,dn in enumerate(dests):
    r=5+j; ws[f"A{r}"]=dn; ws[f"A{r}"].font=f
    for col in C:
        x=ws[f"{col}{r}"]; x.value=f"=SUMIFS({LF},{RD},$B$1,{DS},$A{r},{TM},{col}$3)"; x.number_format='$#,##0;;"-"'; x.font=f
    ws[f"H{r}"]=f"=_xlfn.MINIFS({LF},{RD},$B$1,{DS},$A{r})"; ws[f"H{r}"].number_format="$#,##0"
    ws[f"I{r}"]=f"=IFERROR(INDEX($B$4:$G$4,MATCH(H{r},B{r}:G{r},0)),\"\")"
    ws[f"J{r}"]=f"=IF(COUNTIFS({RD},$B$2,{DS},$A{r})=0,\"N/A\",_xlfn.MINIFS({LF},{RD},$B$2,{DS},$A{r}))"; ws[f"J{r}"].number_format="$#,##0"
    ws[f"K{r}"]=f"=IF(ISNUMBER(J{r}),H{r}-J{r},\"N/A\")"; ws[f"K{r}"].number_format='+$#,##0;-$#,##0;$0'
    for c in "HIJK": ws[f"{c}{r}"].font=f
    kc=f'TEXT($B$1,"yyyy-mm-dd")&"|"&$A{r}&"|"&TEXT(INDEX($B$3:$G$3,MATCH(H{r},B{r}:G{r},0)),"yyyy-mm-dd")'
    ws[f"L{r}"]=f'=IFERROR(HYPERLINK(INDEX({UR},MATCH({kc},{KY},0)),"Book cheapest"),"")'
    ws[f"L{r}"].font=Font(name=A,color="0563C1",underline="single")
ws[f"A{BT}"]="Buy tickets — Google Flights for each destination and month (2 adults + 2 children, economy). Confirm the party size and price before booking."
ws[f"A{BT}"].font=b
for i,col in enumerate(C):
    ws[f"{col}{BH}"]=f"={col}4"
for c in "ABCDEFG":
    x=ws[f"{c}{BH}"]; x.font=hb; x.fill=fill; x.alignment=Alignment(horizontal="center")
ws[f"A{BH}"]="Destination"
for j,dn in enumerate(dests):
    r=BG+j; ws[f"A{r}"]=dn; ws[f"A{r}"].font=f
    for col in C:
        k=f'TEXT($B$1,"yyyy-mm-dd")&"|"&$A{r}&"|"&TEXT({col}$3,"yyyy-mm-dd")'
        x=ws[f"{col}{r}"]; x.value=f'=IFERROR(HYPERLINK(INDEX({UR},MATCH({k},{KY},0)),"Book"),"")'
        x.font=Font(name=A,color="0563C1",underline="single"); x.alignment=Alignment(horizontal="center")
ws[f"A{NOTE}"]="Change vs prev. compares each destination's cheapest fare (any month) vs. the previous report. Single-result fares can spike the chart; see Notes in 'Fare Log'."
ws[f"A{NOTE}"].font=Font(name=A,italic=True,size=9)
ws.column_dimensions['A'].width=16
for c in C: ws.column_dimensions[c].width=11
for c,w in zip("HIJKL",(10,15,13,13,14)): ws.column_dimensions[c].width=w
ws.row_dimensions[4].height=30
ch=LineChart(); ch.title="Lowest SFO Round-Trip Fare for 4 — Latest Scan"
ch.y_axis.title="Whole-party fare (USD)"; ch.x_axis.title="Travel month"; ch.y_axis.number_format='$#,##0'
ch.height=12; ch.width=26
ch.add_data(Reference(ws,min_col=1,max_col=7,min_row=5,max_row=LAST),from_rows=True,titles_from_data=True)
ch.set_categories(Reference(ws,min_col=2,max_col=7,min_row=4))
for s in ch.series: s.smooth=False; s.marker.symbol="circle"
ch.roundedCorners=False; ch.legend.position="r"; ch.legend.overlay=False
ch.title.overlay=False; ch.x_axis.title.overlay=False; ch.y_axis.title.overlay=False
ch.x_axis.delete=False; ch.y_axis.delete=False
ws.add_chart(ch,f"A{CH}"); ws.freeze_panes="A5"
wb.calculation=CalcProperties(fullCalcOnLoad=True)
wb.active=0
wb.save(dst)
print("built",dst,len(rows),"rows")
