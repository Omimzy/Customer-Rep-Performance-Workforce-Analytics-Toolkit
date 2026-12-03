from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.comments import Comment

F="Arial"
NAVY="0B3C49"; LT="EEF4F3"
def f(**k): return Font(name=F,size=k.pop("size",10),**k)
BLUE=dict(color="0000FF"); GREEN=dict(color="008000")
hdr_fill=PatternFill("solid",fgColor=NAVY); lt_fill=PatternFill("solid",fgColor=LT); yel=PatternFill("solid",fgColor="FFFF00")
thin=Side(style="thin",color="C9D8D5"); box=Border(left=thin,right=thin,top=thin,bottom=thin)
wrap=Alignment(wrap_text=True,vertical="center"); ctr=Alignment(horizontal="center",vertical="center",wrap_text=True)
def head(ws,row,vals,col=1):
    for i,v in enumerate(vals):
        c=ws.cell(row=row,column=col+i,value=v); c.font=f(bold=True,color="FFFFFF"); c.fill=hdr_fill; c.alignment=ctr; c.border=box
def title(ws,t,sub=None):
    ws["A1"]=t; ws["A1"].font=f(size=16,bold=True,color=NAVY)
    if sub: ws["A2"]=sub; ws["A2"].font=f(italic=True,color="6B7C82")

wb=Workbook()
# ---------- How to Use
ws=wb.active; ws.title="How to Use"
title(ws,"Customer Representative KPI Scorecard & Awards","Cushy Access | Prepared for Customer Rep Supervisors | Based on the Employee Induction Training Manual")
rows=[("PURPOSE",None),
("","Score each customer rep monthly against eight weighted KPIs, rank eligible reps and identify award winners fairly."),
("HOW TO USE",None),
("1","Review KPI weights, targets, rating bands and award rules on the 'KPI Framework' sheet. Change the blue cells to suit your SOP."),
("2","On 'Monthly Scorecard', set the month in B2, replace the sample reps, and enter each KPI score from 0 to 100 (see 'Scoring guide')."),
("3","Answer the three Yes/No eligibility questions for every rep. Reps with an integrity breach, low attendance or an open warning are ranked out of awards."),
("4","Total score, rating band, rank and award helper columns calculate automatically. Do not overwrite black cells."),
("5","Open 'Awards' for winners. Enter manual award winners (yellow cells) after supervisor nomination or peer vote."),
("COLOUR LEGEND",None),
("Blue text","Input you can change (weights, thresholds, scores, Yes/No answers)"),
("Black text","Formula - do not overwrite"),
("Green text","Link to another sheet"),
("Yellow fill","Cell to fill in (manual award winners)"),
("ASSUMPTIONS & NOTES",None),
("a","Targets and weights are suggested starting points, not company policy. Calibrate them against your baseline data and approved SOP before launch."),
("b","The sample reps (Sample Rep A-F) and their scores are illustrative only. Replace them with real data."),
("c","KPI scores are entered as 0-100 (for example, 96 = 96% of orders acknowledged within target). Use CRM data, spot-checks and feedback, not one person's opinion."),
("d","Pair speed with accuracy: the Speed Star award requires a minimum Accuracy score (set on 'KPI Framework')."),
("e","Rep of the Year, Ownership Award and Team Player are entered manually; Rep of the Year should use the average of the 12 monthly totals."),
("SAFEGUARDS",None),
("-","Integrity gate: falsified records, false updates or confidentiality breaches disqualify a rep for the period regardless of score."),
("-","Compare reps on rates, not raw counts, and adjust for group size and order mix."),
("-","Publish the criteria in advance, share scores with each rep and allow a short window to query results."),
("-","HR or management should review the monthly shortlist before winners are announced.")]
r=4
for a,b in rows:
    if b is None:
        ws.cell(row=r,column=1,value=a).font=f(bold=True,color="FFFFFF"); ws.cell(row=r,column=1).fill=hdr_fill; ws.cell(row=r,column=2).fill=hdr_fill
    else:
        ca=ws.cell(row=r,column=1,value=a); cb=ws.cell(row=r,column=2,value=b)
        ca.font=f(bold=True); cb.font=f(); cb.alignment=wrap; ca.alignment=Alignment(vertical="top")
        if a=="Blue text": ca.font=f(bold=True,**BLUE)
        if a=="Green text": ca.font=f(bold=True,**GREEN)
        if a=="Yellow fill": ca.fill=yel
    r+=1
ws.column_dimensions["A"].width=16; ws.column_dimensions["B"].width=110
for rr in range(4,r): ws.row_dimensions[rr].height=None

# ---------- KPI Framework
kf=wb.create_sheet("KPI Framework")
title(kf,"KPI Framework","Weights total 100. Blue cells are editable. Targets are suggested starting points - calibrate to your SOP and baseline data.")
head(kf,4,["#","KPI","Weight (points)","How to measure","Suggested starting target","Scoring guide (enter 0-100)"])
kpis=[("Speed of acknowledgement",20,"Time from order posting or tag to first acknowledgement","Within 5 minutes, or the SOP target","% of orders acknowledged within target"),
("Early customer contact",15,"Time from assignment to first call; call attempts logged and retried","95% contacted within the SOP window","% of orders contacted on time with attempts logged"),
("Accuracy of updates and stock info",15,"Supervisor spot-checks of updates, stock confirmations and order details","95% or more correct","% of sampled items found correct"),
("Order completion",15,"Successful deliveries as a share of assigned orders; failed deliveries followed up","Set from your team average","Completion rate vs target (100 = target met or beaten)"),
("Record and CRM accuracy",10,"Daily sample of CRM entries compared with what actually happened","95% or more match","% of sampled CRM entries that match reality"),
("Complaint handling",10,"Complaints resolved or escalated correctly, with follow-up until closed","100% followed up","% of complaints handled and closed per process"),
("Attitude and teamwork",10,"Review of chats and calls, plus feedback from sellers, riders and peers","Rated 4 out of 5 or higher","Average rating converted to 0-100 (4/5 = 80)"),
("Punctuality and reporting",5,"Attendance, resumption time, end-of-day handovers and reports","100% on time","% of shifts and reports on time")]
for i,(k,w,m,t,s) in enumerate(kpis):
    r=5+i
    vals=[i+1,k,w,m,t,s]
    for j,v in enumerate(vals):
        c=kf.cell(row=r,column=1+j,value=v); c.font=f(**(BLUE if j==2 else {})); c.alignment=wrap if j>=1 else ctr; c.border=box
        if j==2: c.alignment=ctr
        if j==1: c.font=f(bold=True)
kf["B13"]="Total weight"; kf["B13"].font=f(bold=True); kf["C13"]="=SUM(C5:C12)"; kf["C13"].font=f(bold=True); kf["C13"].alignment=ctr
kf["D13"]='=IF(C13=100,"OK - weights total 100","Check: weights must total 100")'; kf["D13"].font=f(italic=True)
kf["B16"]="Rating bands"; kf["B16"].font=f(bold=True,color="FFFFFF"); kf["B16"].fill=hdr_fill; kf["C16"].fill=hdr_fill
kf["C16"]="Minimum score"; kf["C16"].font=f(bold=True,color="FFFFFF"); kf["C16"].alignment=ctr
for r,(lab,v) in zip((17,18,19),(("Outstanding",90),("Meets Expectations",75),("Needs Coaching",60))):
    kf.cell(row=r,column=2,value=lab).font=f(); c=kf.cell(row=r,column=3,value=v); c.font=f(**BLUE); c.alignment=ctr
kf["B20"]="Improvement Plan"; kf["B20"].font=f(); kf["C20"]="Below Needs Coaching"; kf["C20"].font=f(italic=True)
kf["B22"]="Award rule"; kf["B22"].font=f(bold=True,color="FFFFFF"); kf["B22"].fill=hdr_fill; kf["C22"].fill=hdr_fill
kf["B23"]="Minimum Accuracy score for Speed Star"; kf["B23"].font=f(); kf["C23"]=90; kf["C23"].font=f(**BLUE); kf["C23"].alignment=ctr
for col,w in zip("ABCDEF",(5,34,16,52,34,46)): kf.column_dimensions[col].width=w
for r in range(5,13): kf.row_dimensions[r].height=42
kf.freeze_panes="A5"

# ---------- Monthly Scorecard
sc=wb.create_sheet("Monthly Scorecard")
title(sc,"Monthly Scorecard")
sc["A2"]="Month:"; sc["A2"].font=f(bold=True); sc["B2"]="December 2026"; sc["B2"].font=f(**BLUE)
sc["B2"].comment=Comment("Sample value. Enter the scoring month.","Claude")
sc["A3"]="Weight (points)"; sc["A3"].font=f(bold=True)
cols="CDEFGHIJ"
for i,c in enumerate(cols):
    sc[f"{c}3"]=f"='KPI Framework'!C{5+i}"; sc[f"{c}3"].font=f(bold=True,**GREEN); sc[f"{c}3"].alignment=ctr
H=["Rep name","Group / account"]+[k[0] for k in kpis]+["Integrity breach?","Attendance meets minimum?","Open disciplinary warning?","Previous month total","Total score","Rating","Award eligible?","Rank (eligible)","Change vs previous","Speed Star score","Accuracy Ace score","Customer Champion score","Most Improved value","Rep of Month score"]
head(sc,4,H); sc.row_dimensions[4].height=54
sample=[("Sample Rep A","Group 1",96,94,92,90,95,100,88,100,"No","Yes","No",84),
("Sample Rep B","Group 1",88,90,96,85,97,90,92,100,"No","Yes","No",86),
("Sample Rep C","Group 2",99,97,80,92,82,85,75,90,"No","Yes","No",78),
("Sample Rep D","Group 2",70,72,75,80,70,65,80,85,"No","Yes","No",68),
("Sample Rep E","Group 3",98,96,95,95,96,100,95,100,"Yes","Yes","No",90),
("Sample Rep F","Group 3",82,80,85,78,88,80,84,95,"No","No","No",74)]
FIRST,LAST=5,24
for r in range(FIRST,LAST+1):
    i=r-FIRST
    vals=sample[i] if i<len(sample) else [None]*14
    for j,v in enumerate(vals):
        c=sc.cell(row=r,column=1+j,value=v); c.font=f(**BLUE); c.border=box
        if j>=2 and j!=10 and j!=11 and j!=12: c.alignment=ctr
        if 10<=j<=12: c.alignment=ctr
    forms={
    15:f'=IF($A{r}="","",SUMPRODUCT(C{r}:J{r},$C$3:$J$3)/100)',
    16:f'=IF(O{r}="","",IF(O{r}>=\'KPI Framework\'!$C$17,"Outstanding",IF(O{r}>=\'KPI Framework\'!$C$18,"Meets Expectations",IF(O{r}>=\'KPI Framework\'!$C$19,"Needs Coaching","Improvement Plan"))))',
    17:f'=IF($A{r}="","",IF(AND(K{r}="No",L{r}="Yes",M{r}="No"),"Yes","No"))',
    18:f'=IF(Q{r}="Yes",COUNTIFS($Q${FIRST}:$Q${LAST},"Yes",$O${FIRST}:$O${LAST},">"&O{r})+1,IF(Q{r}="No","-",""))',
    19:f'=IF(OR($A{r}="",N{r}=""),"",O{r}-N{r})',
    20:f'=IF(AND(Q{r}="Yes",E{r}>=\'KPI Framework\'!$C$23),C{r},"")',
    21:f'=IF(Q{r}="Yes",AVERAGE(E{r},G{r}),"")',
    22:f'=IF(Q{r}="Yes",AVERAGE(H{r},I{r}),"")',
    23:f'=IF(AND(Q{r}="Yes",S{r}<>""),S{r},"")',
    24:f'=IF(Q{r}="Yes",O{r},"")'}
    for col,fm in forms.items():
        c=sc.cell(row=r,column=col,value=fm); c.border=box; c.alignment=ctr
        c.font=f(**(GREEN if col==16 else {}),bold=(col in (15,16)))
        c.number_format='+0.0;-0.0;0.0' if col==19 else '0.0'
        if col in (16,17,18): c.number_format="General"
    sc.cell(row=r,column=14).number_format="0.0"
dv=DataValidation(type="list",formula1='"Yes,No"',allow_blank=True); sc.add_data_validation(dv); dv.add(f"K{FIRST}:M{LAST}")
dn=DataValidation(type="decimal",operator="between",formula1="0",formula2="100",allow_blank=True,showErrorMessage=True,errorTitle="Score",error="Enter a score from 0 to 100"); sc.add_data_validation(dn); dn.add(f"C{FIRST}:J{LAST}"); dn.add(f"N{FIRST}:N{LAST}")
rng=f"P{FIRST}:P{LAST}"
for txt,col in (("Outstanding","C6EFCE"),("Meets Expectations","DDEBF7"),("Needs Coaching","FFEB9C"),("Improvement Plan","FFC7CE")):
    sc.conditional_formatting.add(rng,CellIsRule(operator="equal",formula=[f'"{txt}"'],fill=PatternFill("solid",bgColor=col,fgColor=col)))
sc["A26"]="Note: Sample Rep A-F and all scores are illustrative. Columns T-X are helper columns feeding the Awards sheet. Sample Rep E shows the integrity gate (high score, not eligible); Sample Rep F fails the attendance minimum."
sc["A26"].font=f(italic=True,color="6B7C82")
widths=[18,14]+[13]*8+[11,13,13,12,10,18,10,10,11,11,12,12,11,11]
for i,w in enumerate(widths): sc.column_dimensions[sc.cell(row=4,column=i+1).column_letter].width=w
sc.freeze_panes="C5"

# ---------- Awards
aw=wb.create_sheet("Awards")
title(aw,"Awards")
aw["A2"]="=\"Period: \"&'Monthly Scorecard'!B2"; aw["A2"].font=f(bold=True,**GREEN)
head(aw,4,["Award","Basis","Winner","Score / value","Suggested reward (editable)"])
S="'Monthly Scorecard'!"
def win(col):
    rg=f"{S}{col}{FIRST}:{col}{LAST}"; nm=f"{S}$A${FIRST}:$A${LAST}"
    return (f'=IF(COUNT({rg})=0,"No eligible rep",INDEX({nm},MATCH(MAX({rg}),{rg},0)))', f'=IF(COUNT({rg})=0,"",MAX({rg}))')
aws=[("Rep of the Month","Highest total score among eligible reps","X","Cash or voucher + public recognition"),
("Speed Star","Best Speed score, with Accuracy at or above the minimum","T","Voucher + recognition"),
("Accuracy Ace","Best average of Accuracy and CRM scores","U","Voucher + recognition"),
("Customer Champion","Best average of Complaint Handling and Attitude scores","V","Voucher + recognition"),
("Most Improved","Biggest total-score gain vs previous month (eligible reps)","W","Training opportunity + recognition"),
("Ownership Award","Supervisor nomination: took ownership and escalated problems early",None,"Recognition + development opportunity"),
("Team Player","Peer nomination: helped colleagues without neglecting own work",None,"Recognition + development opportunity"),
("Rep of the Year","Highest average of the 12 monthly totals (enter manually)",None,"Cash award + fast-track consideration")]
for i,(a,b,col,rw) in enumerate(aws):
    r=5+i
    aw.cell(row=r,column=1,value=a).font=f(bold=True); aw.cell(row=r,column=2,value=b).font=f()
    if col:
        w_,s_=win(col); aw.cell(row=r,column=3,value=w_).font=f(**GREEN); aw.cell(row=r,column=4,value=s_).font=f(**GREEN)
        aw.cell(row=r,column=4).number_format='+0.0;-0.0;0.0' if col=="W" else '0.0'
    else:
        aw.cell(row=r,column=3).fill=yel; aw.cell(row=r,column=4).fill=yel
        aw.cell(row=r,column=3).font=f(**BLUE); aw.cell(row=r,column=4).font=f(**BLUE)
    aw.cell(row=r,column=5,value=rw).font=f(**BLUE)
    for c in range(1,6):
        cell=aw.cell(row=r,column=c); cell.border=box; cell.alignment=wrap
    aw.row_dimensions[r].height=32
aw["A14"]="Yellow cells are entered manually after nomination or vote. Rewards are suggestions; HR or management should approve the shortlist before announcement."
aw["A14"].font=f(italic=True,color="6B7C82")
for col,w in zip("ABCDE",(22,58,22,14,40)): aw.column_dimensions[col].width=w
wb.save("Customer_Rep_KPI_Scorecard.xlsx")
