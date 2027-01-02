"""WAI project - Schneider Electric FY2015-2025: builds the source-linked dataset workbook.
Inputs are typed from company filings (see Sources tab); every derived number is an Excel formula."""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L

F="Times New Roman"; BLUE=Font(name=F,size=11,color="0000FF"); BLK=Font(name=F,size=11)
GRN=Font(name=F,size=11,color="008000"); B=Font(name=F,size=11,bold=True)
H=Font(name=F,size=11,bold=True,color="FFFFFF"); HF=PatternFill("solid",fgColor="1F4E3D")
KEY=PatternFill("solid",fgColor="E8F1EC"); thin=Side(style="thin",color="D0D0D0")
wb=Workbook()
def sheet(name,title,note,heads,widths,first=False):
    ws=wb.active if first else wb.create_sheet()
    ws.title=name; ws["A1"]=title; ws["A1"].font=Font(name=F,size=14,bold=True)
    ws["A2"]=note; ws["A2"].font=Font(name=F,size=10,italic=True,color="555555")
    ws["A2"].alignment=Alignment(wrap_text=True,vertical="top")
    ws.merge_cells(start_row=2,start_column=1,end_row=2,end_column=max(len(heads),2)); ws.row_dimensions[2].height=48
    for i,h in enumerate(heads,1):
        c=ws.cell(4,i,h); c.font=H; c.fill=HF; c.alignment=Alignment(wrap_text=True,horizontal="center",vertical="center")
    for i,w in enumerate(widths,1): ws.column_dimensions[L(i)].width=w
    if heads: ws.row_dimensions[4].height=48; ws.freeze_panes="B5"
    ws.sheet_view.showGridLines=False
    return ws
def put(ws,r,c,v,fmt=None,font=None,wrap=False):
    x=ws.cell(r,c,v); x.font=font or (BLK if isinstance(v,str) else BLUE)
    if fmt: x.number_format=fmt
    x.alignment=Alignment(wrap_text=wrap,vertical="center",indent=1 if isinstance(v,str) and not v.startswith("=") else 0); x.border=Border(bottom=thin); return x
P='0.0%;(0.0%);0.0%'; N='#,##0'

# ---- README
ws=sheet("Read me","Schneider Electric dataset, FY2015-FY2025","Green Strategy or AI Boom? Testing what really drove Schneider Electric's revenue. Himanshu Rai, IIM Ranchi EMBA 2025-27.",[],[30,105],True)
for i,(a,b) in enumerate([
("Tab","What it holds"),
("Revenue","Reported revenue split into organic growth, acquisitions/disposals (scope) and currency, with a check that the parts rebuild the reported figure."),
("ESG metrics","Impact revenues, SSI score, circular take-back, customer CO2, EU Taxonomy alignment, access to energy."),
("Rival explanations","For every year: what else could explain the revenue change, and how strong the ESG link is."),
("ESG vs data centres","The central test: compares two explanations for growth since 2022."),
("Peers","Legrand and Eaton over the same period, as a rough control group."),
("Rival test","Organic growth of Schneider, Legrand and Eaton, 2015-2025, and how much of the speed-up they shared."),
("2026 check","Growth and Impact share in 2026, used only to test the conclusion."),
("Data issues","Conflicts, redefinitions and gaps found while collecting. Use this for the 'critical evaluation of AI output' section."),
("Sources","Every source with its link. IDs such as S01 are used across the tabs."),
("",""),
("Colour code","Blue = figure typed from a source. Black = formula or text. Green = link to another tab."),
("Currency","EUR million unless stated. Eaton is in USD million."),
("How it was collected","Figures were extracted from company filings with AI-assisted search. Every figure carries a source ID, and the Sources tab links to the document."),
("Small sample","11 annual observations. Correlations here are descriptive only and cannot establish causation."),
],4):
    put(ws,i,1,a,font=B); put(ws,i,2,b,wrap=True,font=B if i==4 else BLK)

# ---- Revenue
yrs=list(range(2015,2026))
prior=[24939,None,24459]  # 2014 ; 2016 uses 2015 ; 2017 uses restated 2016
rev=[26640,24693,24743,25720,27158,25159,28905,34176,35902,38153,40152]
rep=[.068,-.073,.012,.039,.056,-.074,.149,.182,.051,.063,.052]
org=[-.010,-.009,.032,.066,.042,-.047,.127,.122,.127,.084,.089]
sco=[0,-.039,-.004,.018,-.006,-.002,.035,-.002,-.025,-.007,.008]
fx=[.078,-.025,-.016,-.045,.020,-.025,-.013,.057,-.043,-.012,-.041]
ebita=[.137,.141,.148,.151,.156,.156,.173,.176,.179,.186,.187]
src=["S01","S02, S03","S04, S05","S06, S07","S08, S09","S10","S11","S12","S13","S14","S15"]
R=sheet("Revenue","Revenue bridge","Growth parts compound rather than add: (1+organic) x (1+scope) x (1+currency) - 1. FY2017 growth is measured against FY2016 restated to 24,459 after the Solar activity moved to discontinued operations.",
 ["Year","Revenue (EUR m)","Prior-year base (EUR m)","Reported growth (company)","Organic growth","Scope effect","Currency effect","Growth recomputed from revenue","Growth rebuilt from parts","Gap: rebuilt vs company","Check (within 0.5 pt)","Gap: reported less organic","Reported index (2015=100)","Organic index (2015=100)","Adj. EBITA margin","Source"],
 [9,13,14,13,11,11,11,15,14,13,13,14,13,13,12,12])
for i,y in enumerate(yrs):
    r=5+i
    put(R,r,1,str(y),font=B); put(R,r,2,rev[i],N)
    if i==0: put(R,r,3,24939,N)
    elif i==2: put(R,r,3,24459,N)
    else: put(R,r,3,f"=B{r-1}",N)
    for c,v in zip((4,5,6,7),(rep[i],org[i],sco[i],fx[i])): put(R,r,c,v,P)
    put(R,r,8,f"=B{r}/C{r}-1",P); put(R,r,9,f"=(1+E{r})*(1+F{r})*(1+G{r})-1",P)
    put(R,r,10,f"=I{r}-D{r}",'0.00%;(0.00%);0.00%'); put(R,r,11,f'=IF(AND(ABS(J{r})<=0.005,ABS(H{r}-D{r})<=0.001),"OK","REVIEW")')
    put(R,r,12,f"=D{r}-E{r}",P)
    put(R,r,13,100 if i==0 else f"=M{r-1}*(1+D{r})",'0.0',BLK); put(R,r,14,100 if i==0 else f"=N{r-1}*(1+E{r})",'0.0',BLK)
    put(R,r,15,ebita[i],P); put(R,r,16,src[i])
rows=[("Total growth 2015-2025, as published","=B15/B5-1",P),("CAGR 2015-2025, as published","=(B15/B5)^(1/10)-1",P),
("Cumulative organic growth 2015-2025","=N15/100-1",P),("CAGR, organic","=(N15/100)^(1/10)-1",P),
("Average organic growth 2016-2020","=AVERAGE(E6:E10)",P),("Average organic growth 2021-2025","=AVERAGE(E11:E15)",P)]
put(R,18,1,"Summary",font=B)
for i,(a,f,m) in enumerate(rows): 
    put(R,19+i,1,a); R.merge_cells(start_row=19+i,start_column=1,end_row=19+i,end_column=4)
    x=put(R,19+i,5,f,m); x.fill=KEY; x.font=B

# ---- ESG
E=sheet("ESG metrics","ESG metrics","Blank = not disclosed on this basis or not yet found; no figure has been estimated. SSI scores restart with each programme, so they must not be read as one continuous series.",
["Year","Impact revenues (% of revenue)","Change in share (pts)","Implied Impact revenues (EUR m)","Implied other revenues (EUR m)","Programme score /10","Score programme","Resources avoided via take-back since 2017 (t, cumulative)","Customer CO2 saved and avoided since 2018 (Mt, cumulative)","EU Taxonomy-aligned revenue (EUR m)","EU Taxonomy-aligned (%)","People given access to energy since 2009 (m)","Source"],
[14,14,11,15,15,12,24,18,18,15,13,15,22])
imp=[None]*4+[.70,.72,.71,.72,.74,.74,.75]
ssi=[None,8.48,None,6.10,7.77,9.32,3.92,4.91,6.13,7.55,8.86]
prog=[None,"Planet & Society 2015-17",None]+["SSI 2018-2020"]*3+["SSI 2021-2025"]*5
res=[None,None,None,43572,97439,157588,203881,None,311229,359080,428450]
co2=[None]*5+[263,347,440,553,679,862]
tax=[None]*9+[10737,12664]; acc=[None]*9+[53.4,61.7]
es=["","S16","","S17, S18","S19, S18, S20","S18, S20","S21, S20","S20","S22, S23","S24, S25","S26"]
for i,y in enumerate(yrs):
    r=5+i; put(E,r,1,str(y),font=B)
    put(E,r,2,imp[i],'0%'); put(E,r,3,f"=(B{r}-B{r-1})*100" if i>4 else None,'+0;-0;0')
    if imp[i]: put(E,r,4,f"=B{r}*Revenue!B{r}",N,GRN); put(E,r,5,f"=Revenue!B{r}-D{r}",N,GRN)
    else: put(E,r,4,None); put(E,r,5,None)
    put(E,r,6,ssi[i],'0.00'); put(E,r,7,prog[i]); put(E,r,8,res[i],N); put(E,r,9,co2[i],N); put(E,r,10,tax[i],N)
    put(E,r,11,f"=J{r}/Revenue!B{r}" if tax[i] else None,P,GRN); put(E,r,12,acc[i],'0.0'); put(E,r,13,es[i])
put(E,16,1,"2025 target",font=B); put(E,16,2,.80,'0%'); put(E,16,8,420000,N); put(E,16,9,800,N); put(E,16,6,8.88,'0.00')
put(E,17,1,"Result",font=B)
put(E,17,2,'=IF(B15>=B16,"Met","Missed")',font=B); put(E,17,8,'=IF(H15>=H16,"Met","Missed")',font=B); put(E,17,9,'=IF(I15>=I16,"Met","Missed")',font=B); put(E,17,6,'=IF(F15>=F16,"Met","Missed")',font=B)
put(E,18,1,"2021 CO2 (347 Mt) is derived: 440 Mt in 2022 less the 93 Mt increase disclosed for 2022.")
put(E,19,1,"2018 and 2019 CO2 (51 and 89 Mt) are left out: they use an earlier method that gives 134 Mt for 2020, against 263 Mt on the current basis.")
put(E,20,1,"Pay link: the programme score has been part of variable pay since 2011; its weight in the collective part of annual incentives rose from 6% to 20% in 2019 (S26).")

# ---- Rival explanations
X=sheet("Rival explanations","What else explains each year's revenue change?","ESG evidence rating: 0 = no visible link; 1 = same time only (correlation); 2 = plausible mechanism, not isolated; 3 = isolated causal evidence. Ratings are judgements.",
["Year","Reported","Organic","ESG milestone in or near the year","Rival explanations (documented)","Type","ESG evidence rating (0-3)","Reasoning","Source"],[9,11,11,42,58,20,14,48,16])
ex=[
("Planet & Society barometer 2015-17 in use","Currency added 7.8 points; organic revenue fell 1.0%.","Currency",0,"All reported growth came from currency.","S01"),
("Barometer reaches 8.48/10","Delixi deconsolidated; Juno Lighting and Telvent Transportation sold; weaker yuan and pound; fewer selective projects.","Disposals, currency",0,"The score reached 8.48 while revenue fell 7.3%.","S02, S03, S16"),
("Take-back tonnage starts being counted","Recovery across regions; weaker US dollar and yuan; Solar activity moved to discontinued operations.","Demand, currency",1,"Timing only.","S04, S05"),
("SSI 2018-2020 launched; score 6.10","Strong Asia-Pacific (+10.3%) and North America (+7.7%); AVEVA and ASCO added through acquisitions; currency cost 4.5 points.","Demand, acquisitions, currency",1,"Energy & Sustainability Services rose 13.8%, but its share of revenue is not disclosed here.","S06, S07, S17"),
("Impact revenues first disclosed (70%); SSI pay weight raised from 6% to 20%","Data centre demand named as a key driver; currency added 2.0 points; Pelco and US Panels sold.","Data centres, currency",1,"Services growth is consistent with a mechanism, not proof of one.","S08, S09, S26"),
("SSI 2018-2020 closes at 9.32, above target; Impact share up 2 points","Covid; stronger euro; L&T E&A, RIB Software and ProLeiT acquired late in the year.","Covid, currency",0,"Best ESG score of the programme and the worst organic year of the decade.","S10, S18"),
("SSI 2021-2025 launched with an 80% Impact target","Rebound from the Covid low; RIB, L&T E&A, OSIsoft and ETAP added 3.5 points.","Base effect, acquisitions",1,"Impact share fell 1 point as revenue surged.","S11, S21"),
("Impact share 72%; SSI 4.91","Currency added 5.7 points; net price added more to operating profit (EUR 1,348m) than volume (EUR 761m); exit from Russia.","Currency, inflation pricing",1,"Pricing is a major rival; energy-crisis demand may be a mechanism.","S12, S20"),
("Impact share 74%; SSI 6.13","Systems demand in data centres and grid; price carry-over; disposals and currency cost 6.8 points before compounding.","Data centres, pricing",2,"Largest rise in Impact share alongside strong organic growth, but it overlaps with data centres.","S13, S22"),
("Impact share flat at 74%; named world's most sustainable company by TIME and Statista; EUR 207m antitrust fine in France","Data centre and infrastructure systems; weak discrete automation.","Data centres",1,"8.4% organic growth with no rise in Impact share. The fine is a governance counterpoint; companies said they may appeal.","S14, S24, S25, S27, S35, S38"),
("Programme closes at 8.86; Impact share 75% against an 80% target; take-back target met","Data centres the main driver; North America +15.0%; Motivair acquired; currency cost 4.1 points.","Data centres (AI)",2,"Efficiency products may qualify as Impact revenues and also be data centre sales. The overlap is unresolved.","S15, S26"),
]
for i,(m,rv,t,s,why,so) in enumerate(ex):
    r=5+i; put(X,r,1,str(yrs[i]),font=B); put(X,r,2,f"=Revenue!D{r}",P,GRN); put(X,r,3,f"=Revenue!E{r}",P,GRN)
    put(X,r,4,m,wrap=True); put(X,r,5,rv,wrap=True); put(X,r,6,t,wrap=True); put(X,r,7,s,'0'); put(X,r,8,why,wrap=True); put(X,r,9,so,wrap=True); X.row_dimensions[r].height=66

# ---- DC test
D=sheet("ESG vs data centres","Two explanations, the same euros?","Data centre share is a share of ORDERS, applied to revenue as a proxy. The Impact share is Schneider's own definition. The two overlap, so their contributions must not be added together.",
["Year","Revenue (EUR m)","Impact share of revenue","Data centre & networks share of orders","Implied Impact revenues (EUR m)","Implied data centre revenue, proxy (EUR m)","Source"],[34,14,14,18,16,18,16])
for i,(y,rr,dc,so) in enumerate([(2022,12,.19,"S28"),(2023,13,.21,"S29"),(2024,14,.24,"S30"),(2025,15,.30,"S31, S32")]):
    r=5+i; put(D,r,1,str(y),font=B); put(D,r,2,f"=Revenue!B{rr}",N,GRN); put(D,r,3,f"='ESG metrics'!B{rr}",'0%',GRN); put(D,r,4,dc,'0%')
    put(D,r,5,f"=B{r}*C{r}",N); put(D,r,6,f"=B{r}*D{r}",N); put(D,r,7,so)
for i,(a,f,m) in enumerate([
("Revenue added, 2022 to 2025 (EUR m)","=B8-B5",N),
("Change in Impact share (points)","=(C8-C5)*100",'0'),
("Change in data centre share (points)","=(D8-D5)*100",'0'),
("Implied Impact share of added revenue","=(E8-E5)/B11",'0%'),
("Implied data centre share of added revenue","=(F8-F5)/B11",'0%'),
("Sum of the two (far above 100%, so they overlap)","=B14+B15",'0%')]):
    put(D,11+i,1,a,wrap=True); x=put(D,11+i,2,f,m); x.fill=KEY; x.font=B; D.row_dimensions[11+i].height=30
put(D,19,1,"Descriptive correlations (n = 6, 2020-2025)",font=B)
put(D,20,1,"Change in Impact share vs organic growth",wrap=True); x=put(D,20,2,"=CORREL('ESG metrics'!C10:C15,Revenue!E10:E15)",'0.00',GRN); x.fill=KEY
put(D,21,1,"Impact share LEVEL vs revenue LEVEL",wrap=True); x=put(D,21,2,"=CORREL('ESG metrics'!B10:B15,Revenue!B10:B15)",'0.00',GRN); x.fill=KEY
put(D,22,1,"Change in Impact share vs organic growth, without 2020",wrap=True); x=put(D,22,2,"=CORREL('ESG metrics'!C11:C15,Revenue!E11:E15)",'0.00',GRN); x.fill=KEY
for r in (20,21,22): D.row_dimensions[r].height=30
put(D,23,1,"Two rising series correlate in levels almost automatically, so the change-on-change test is fairer. Its negative sign comes from Covid-hit 2020 alone. These few points cannot support inference.")

# ---- Peers
Q=sheet("Peers","Peer comparison","Legrand history is from a secondary database, checked against company filings for 2024 and 2025 only. Eaton is in USD and includes vehicle and aerospace. ABB and Siemens are excluded: major divestments break their series.",
["Year","Schneider (EUR m)","Legrand (EUR m)","Eaton (USD m)","Schneider index","Legrand index","Eaton index"],[34,15,15,15,14,14,14])
leg=[4810,5019,5521,5997,6622,6100,6994,8339,8417,8649,9481]; eat=[20855,19747,20404,21609,21390,17858,19628,20752,23196,24878,27448]
for i,y in enumerate(yrs):
    r=5+i; put(Q,r,1,str(y),font=B); put(Q,r,2,f"=Revenue!B{r}",N,GRN); put(Q,r,3,leg[i],N); put(Q,r,4,eat[i],N)
    for c,s in ((5,"B"),(6,"C"),(7,"D")): put(Q,r,c,f"={s}{r}/{s}$5*100",'0.0')
put(Q,17,1,"CAGR 2015-2025",font=B)
for c,s in ((2,"B"),(3,"C"),(4,"D")): x=put(Q,17,c,f"=({s}15/{s}5)^(1/10)-1",P); x.fill=KEY
put(Q,18,1,"Organic growth 2025",font=B); put(Q,18,2,"=Revenue!E15",P,GRN); put(Q,18,3,.077,P); put(Q,18,4,.08,P)
put(Q,19,1,"Driver each company cites, 2025",font=B)
for c in (2,3,4): put(Q,19,c,"Data centres")
put(Q,20,1,"Sources",font=B); put(Q,20,2,"S15"); put(Q,20,3,"S33, S34"); put(Q,20,4,"S36, S37")

# ---- Rival test
V=sheet("Rival test","Organic growth against rivals, 2015-2025","Organic growth removes acquisitions and currency. Eaton reports whole percentages. The test asks how much of Schneider's faster growth after 2020 its rivals shared.",["Year","Schneider","Legrand","Eaton","Rivals' average","Schneider's lead"],[44,14,14,14,16,18])
lo=[.5,1.8,3.1,4.9,2.6,-8.7,13.6,9.7,2.7,1.0,7.7]; eo=[-2,-4,3,6,0,-11,10,13,12,8,8]
for i,y in enumerate(yrs):
    r=5+i; put(V,r,1,str(y),font=B); put(V,r,2,f"=Revenue!E{r}",P,GRN); put(V,r,3,lo[i]/100,P); put(V,r,4,eo[i]/100,P); put(V,r,5,f"=AVERAGE(C{r}:D{r})",P); put(V,r,6,f"=B{r}-E{r}",P)
for r,n,a_,b_ in ((17,"Average 2016-2020",6,10),(18,"Average 2021-2025",11,15)):
    put(V,r,1,n,font=B)
    for c in "BCDEF": put(V,r,"ABCDEF".index(c)+1,f"=AVERAGE({c}{a_}:{c}{b_})",P)
put(V,19,1,"Acceleration (points a year)",font=B)
for c in "BCDEF": x=put(V,19,"ABCDEF".index(c)+1,f"={c}18-{c}17",P); x.fill=KEY
put(V,21,1,"Share of acceleration that rivals had too",font=B); x=put(V,21,2,"=E19/B19",'0%'); x.fill=KEY
put(V,22,1,"Correlation: Schneider and rivals' average",font=B); put(V,22,2,"=CORREL(B5:B15,E5:E15)",'0.00')
put(V,23,1,"Correlation: lead and change in Impact share",font=B); put(V,23,2,"=CORREL(F10:F15,'ESG metrics'!C10:C15)",'0.00')
put(V,24,1,"Sources",font=B); put(V,24,2,"S15"); put(V,24,3,"S34, S46-S51"); put(V,24,4,"S36, S52-S59")
put(V,26,1,"Does the answer depend on the years compared?",font=B)
for c,h in enumerate(["Years compared","Schneider speed-up","Rivals' speed-up","Shared by rivals","Schneider only (points)"],1): put(V,27,c,h,font=B)
for i,(n,a1,a2,b1,b2) in enumerate([("2016-20 against 2021-25 (main test)",6,10,11,15),("2016-19 against 2021-25 (2020 left out)",6,9,11,15),("2016-19 against 2022-25 (2020, 2021 left out)",6,9,12,15),("2016-19 against 2020-25",6,9,10,15),("2017-19 against 2023-25",7,9,13,15)]):
    r=28+i; put(V,r,1,n)
    put(V,r,2,f"=AVERAGE(B{b1}:B{b2})-AVERAGE(B{a1}:B{a2})",P); put(V,r,3,f"=AVERAGE(E{b1}:E{b2})-AVERAGE(E{a1}:E{a2})",P); put(V,r,4,f"=C{r}/B{r}",'0%'); put(V,r,5,f"=B{r}-C{r}",P)

# ---- Issues
I=sheet("Data issues","Conflicts and traps found in the data","These are real problems met while collecting. Each one is material for the section on critically evaluating AI output.",["#","Issue","What was found","How it is handled","Status"],[6,34,70,56,16])
iss=[
("SSI scores restart","The score falls from 9.32 (2020) to 3.92 (2021). Performance did not collapse: a new programme began from a 3/10 baseline.","Shown as separate programmes. Never plotted as one line.","Resolved"),
("Two take-back figures for 2024","Schneider's 2024 report gives both 359,080 t and 334,364 t. The 2025 report (428,450 t, up 69,370 t) supports 359,080 t.","359,080 t used. An early draft quoted 334,364 t; that figure is superseded.","Resolved"),
("Customer CO2 method changed","2020 is 134 Mt under the 2018-2020 programme and 263 Mt under the next one.","Only the current basis is used, from 2020.","Resolved"),
("Growth parts do not add up","For 2025, 8.9% + 0.8% - 4.1% gives 5.6%, not the reported 5.2%.","The parts compound. Rebuilt that way, every year matches within 0.3 point.","Resolved"),
("FY2016 was restated","24,693 was published; 24,459 is the restated comparative.","Published figure shown; restated figure used as the FY2017 base.","Resolved"),
("Impact revenues are self-defined","74% of 2024 revenue is Impact revenue, but only 28% is EU Taxonomy-aligned. The two measure different things.","Both are reported, and Section 6.3 of the report explains the gap.","Resolved"),
("Orders are not revenue","Data centre exposure is a share of orders, not of sales.","Used only as a proxy and labelled as such.","Limitation"),
("Overlap of Impact and data centre sales","No disclosed figure for how much data centre revenue counts as Impact revenue.","Treated as unresolved; contributions are not added.","Limitation"),
("Impact share before 2019","Not disclosed: the measure was created in 2019.","Left blank, not estimated.","Limitation"),
("Take-back tonnage for 2022","Not found.","Left blank.","Limitation"),
("AI-assisted extraction","Filings were read through AI-assisted extraction.","Every figure carries a source link so that it can be checked.","Limitation"),
]
for i,(a,b,c,d) in enumerate(iss):
    r=5+i; put(I,r,1,i+1,'0',BLK); 
    for k,v in enumerate((a,b,c,d),2): put(I,r,k,v,wrap=True,font=B if k==2 else BLK)
    I.row_dimensions[r].height=50

# ---- Sources
S=sheet("Sources","Sources","Primary = published by the company or a regulator. Secondary = press or database.",["ID","Document","Used for","Type","Link"],[7,58,46,12,90])
A="https://echanges.dila.gouv.fr/OPENDATA/AMF/"; W="https://www.se.com/ww/en/assets/564/document/"
so=[
("FY2015 results release","2015 revenue, organic, scope, currency, margin","Primary",A+"BWR/2016/02/FCBWR090987_20160217.pdf"),
("FY2016 results release (French)","2016 revenue bridge","Primary","https://www.bnains.org/archives/communiques/Schneider_Electric/20170216_Communique_resultats_annuels_2016_Schneider_Electric.pdf"),
("FY2016 results, trade press reprint","2016 disposals, margin","Secondary","https://tedmag.com/?p=11648"),
("FY2017 results release (French)","2017 revenue bridge","Primary","https://www.bnains.org/archives/communiques/Schneider_Electric/20180215_Communique_resultats_annuels_2017_Schneider_Electric.pdf"),
("FY2017 consolidated accounts","2017 bridge cross-check, 2016 restatement","Primary",A+"ECO/2018/02/FCECO045916_20180215.pdf"),
("FY2018 results release (French)","2018 revenue bridge","Primary","https://www.bnains.org/archives/communiques/Schneider_Electric/20190214_Communique_resultats_annuels_2018_Schneider_Electric.pdf"),
("FY2018 results, trade press reprint","2018 regions and margin","Secondary","https://tedmag.com/?p=18775"),
("FY2019 results release (reprint)","2019 revenue bridge and drivers","Secondary","https://oilandgas360.com/successful-execution-of-strategy-drives-record-2019-performance-revenue-euro27-2bn-reported-revenue-growth-6-adj-ebita-net-income-and-fcf-at-all-time-high-levels"),
("FY2019 annual financial report","2019 revenue","Primary",A+"ECO/2020/02/FCECO053921_20200220.pdf"),
("FY2020 results release","2020 revenue bridge, acquisitions","Primary",A+"ECO/2021/02/FCECO057790_20210211.pdf"),
("FY2021 results release","2021 revenue bridge, acquisitions","Primary",A+"ECO/2022/02/FCECO062185_20220217.pdf"),
("FY2022 results release","2022 revenue bridge, price and volume, Russia","Primary",A+"ECO/2023/02/FCECO070106_20230216.pdf"),
("FY2023 results release","2023 revenue bridge, drivers","Primary",A+"ECO/2024/02/FCECO073782_20240215.pdf"),
("FY2024 results release (regulated news)","2024 revenue bridge","Primary","https://webdisclosure.com/press-release/schneider-electric-epa-su-full-year-2024-results-press-release-3LLakvRKH72"),
("FY2025 results release","2025 revenue bridge, drivers",  "Primary",A+"ECO/2026/02/FCECO081066_20260226.pdf"),
("Planet & Society barometer 2016","2016 score","Secondary","https://www.voltimum.co.uk/news/schneider-electric/schneider-electrics-non-financial-results"),
("SSI 2018 results","2018 score, services growth","Secondary","https://energydigital.com/sustainability/schneider-sustainability-impact-report-sees-targets-exceeded"),
("2020 sustainable development report","2020 score and green revenues; take-back 2018-2020","Primary",W+"235880/annual-report-strategic-report-sustainable-development-report.pdf"),
("SSI Q4 2019 release","2019 score","Primary","https://www.3blmedia.com/News/Schneider-Sustainability-Impact-2018-2020"),
("2022 sustainability report","2019 baseline, 2021-2022 shares and scores, CO2, definition","Primary",W+"396659/2022-sustainability-report.pdf"),
("2021 Universal Registration Document","2021 Impact share, take-back","Primary",W+"319364/2021-universal-registration-document.pdf"),
("2023 sustainability report","2023 Impact share, take-back, CO2","Primary",W+"466155/2023-sustainability-report.pdf"),
("SSI Q4 2023 results","2023 score","Primary",W+"453359/schneider-sustainability-impact-q4-2023-results.pdf"),
("2024 sustainability report","2024 Impact share, take-back, CO2, Taxonomy","Primary",W+"513141/2024-sustainability-report.pdf"),
("2024 sustainability results release","2024 score, access to energy","Primary","https://www.3blmedia.com/news/schneider-electric-exceeds-its-2024-sustainability-target-and-approaches-end-its-current"),
("2025 sustainability report","2025 Impact share, score, take-back, CO2, pay link, Taxonomy","Primary","https://download.se.com/files?p_Doc_Ref=2025_Sustainability_Report"),
("Autorite de la concurrence, 30 October 2024","Antitrust decision (EUR 470m total)","Primary","https://www.autoritedelaconcurrence.fr/en/ressource/electrical-equipment-autorite-imposes-fines-eu470-million-manufacturers-schneider"),
("Capital Markets Day 2023 strategy presentation","Data centre share of 2022 orders","Primary","https://www.se.com/ww/en/Images/cmd-2023-strategy-presentation_tcm564-441711.pdf"),
("FY2023 results presentation","Data centre share of 2023 orders","Primary",W+"453166/presentation-fy-results-2023.pdf"),
("FY2024 results presentation","Data centre share of 2024 orders","Primary",W+"505718/presentation-fy-results-2024.pdf"),
("FY2025 results presentation","Data centre share, 2025","Primary",W+"528239/presentation-fy-results-2025.pdf"),
("Utility Dive on FY2025","Confirms the 30% is based on 2025 orders","Secondary","https://www.utilitydive.com/news/data-centers-remain-standout-industry-for-schneider-electric/813629"),
("Mergr company profile","Legrand revenue 2015-2025","Secondary","https://mergr.com/company/legrand"),
("Legrand FY2025 results release","Legrand 2025 organic growth; 2024-2025 cross-check","Primary","https://www.legrand.com/sites/default/files/Documents_PDF_Legrand/Finance/2025/1Y/Legrand_Press_Release_Full-Year_Results-2025_1770814869.pdf"),
("Bloomberg, 30 October 2024","Schneider's EUR 207m share of the fine; company response","Secondary","https://bnnbloomberg.ca/business/company-news/2024/10/30/schneider-among-firms-fined-470-million-in-french-cartel-case"),
("Eaton 2025 annual report","Eaton 2023-2025 sales, organic growth, drivers","Primary","https://www.eaton.com/content/dam/eaton/company/investor-relations/annual-report/eaton-2025-annual-report.pdf"),
("Macrotrends Eaton revenue","Eaton 2015-2022 sales","Secondary","https://www.macrotrends.net/stocks/charts/ETN/ETN/revenue"),
("Eureka Magazine on 2024 results","TIME and Statista recognition, 2024","Secondary","https://www.eurekamagazine.co.uk/content/news/schneider-electric-exceeds-its-2024-sustainability-target-and-approaches-the-end-of-its-current-programme"),
("Schneider HY2026 sustainability results","Impact share, H1 2026 and 2025 baseline","Primary","https://download.se.com/files?p_Doc_Ref=sustainability-report-H1-2026"),
("Schneider HY2026 results release","H1 2026 organic growth","Primary","https://www.se.com/ww/en/assets/pdf/release-hy-results-2026"),
("Schneider Q3 2026 revenue release","Q3 and nine-month 2026 growth, data centre demand","Primary","https://www.se.com/ww/en/assets/pdf/release-Q3-revenues-2026"),
("Legrand nine-month 2026 results release","Legrand 2026 organic growth","Primary","https://www.legrand.com/sites/default/files/Documents_PDF_Legrand/Finance/2026/9m/Legrand_Press_Release_Results_9M2026_1793791550.pdf"),
("investing.com on Legrand Q3 2026","Legrand Q3 2026 organic growth of 19%","Secondary","https://ca.investing.com/news/earnings/legrand-shares-soar-on-raised-guidance-and-strong-q3-beat-4933557"),
("Eaton Q3 2026 results, Form 8-K Exhibit 99","Eaton Q3 2026 organic growth","Primary","https://www.sec.gov/Archives/edgar/data/0001551182/000155118226000037/etn09302026exhibit99.htm"),
("Schneider release on the TIME ranking, June 2025","World's most sustainable company, second year","Primary","https://www.se.com/ww/en/about-us/newsroom/news/press-releases/schneider-electric-named-the-world%E2%80%99s-most-sustainable-company-by-time-magazine-and-statista-6859f4ce9c61cb6e810d655a"),
('Legrand 2016 registration document','Legrand organic growth 2015, 2016','Primary','https://www.legrand.com/sites/default/files/Documents_PDF_Legrand/Finance/2016/document_de_reference/DDR_2016_EN.pdf'),
('Legrand FY2017 results release','Legrand organic growth 2017','Primary','https://www.legrand.com/sites/default/files/Documents_PDF_Legrand/Finance/2017/1Y/Legrand_Press_Release_Results_FY2017-Governance_Inside_Information.pdf'),
('Legrand FY2018 results presentation','Legrand organic growth 2018','Primary','https://www.legrand.com/sites/default/files/Documents_PDF_Legrand/Finance/2019/1Y/Legrand_Slideshow_FY2018_EN_1550090279.pdf'),
('Legrand FY2019 results release','Legrand organic growth 2019','Primary','https://www.legrand.com/sites/default/files/Documents_PDF_Legrand/Finance/2020/1Y/Legrand_Press_Release_Results_FY2019_1581536587.pdf'),
('Legrand 2024 consolidated financial information','Legrand organic growth 2020 to 2023','Primary','https://www.legrand.com/sites/default/files/Documents_PDF_Legrand/Finance/2024/1Y/LEGRAND_Consolidated_financial_information_2024_1740488954.pdf'),
('Legrand FY2024 results release','Legrand organic growth, building market and data centres 2024','Primary','https://www.legrand.com/sites/default/files/Documents_PDF_Legrand/Finance/2024/1Y/Legrand_Press_Release_Results_12M2024-v2_1739806167.pdf'),
('Eaton FY2016 Form 10-K','Eaton organic growth 2015, 2016','Primary','https://www.sec.gov/Archives/edgar/data/0001551182/000155118217000014/etn12312016form10-k.htm'),
('Eaton 2018 annual report','Eaton organic growth 2017, 2018','Primary','https://documents.eaton.com/content/dam/eaton/company/investor-relations/annual-report/eaton-complete-annual-report-2018-final.pdf'),
('Eaton FY2019 results, Form 8-K','Eaton organic growth 2019','Primary','https://www.sec.gov/Archives/edgar/data/1551182/000115752320000141/a52167789ex99.htm'),
('Eaton 2020 Irish statutory accounts','Eaton organic growth 2020','Primary','https://www.eaton.com/content/dam/eaton/company/investor-relations/eaton-2020-irish-statutory-accounts.pdf'),
('Eaton FY2021 results, Form 8-K','Eaton organic growth 2021','Primary','https://www.sec.gov/Archives/edgar/data/1551182/000115752322000149/a52574065ex99.htm'),
('Eaton FY2022 results, Form 8-K','Eaton organic growth 2022','Primary','https://www.sec.gov/Archives/edgar/data/1551182/000115752323000204/a53306075ex99.htm'),
('Eaton FY2023 results, Form 8-K','Eaton organic growth 2023','Primary','https://www.sec.gov/Archives/edgar/data/1551182/000115752324000149/a53890459ex99.htm'),
('Eaton FY2024 results, Form 8-K','Eaton organic growth 2024','Primary','https://www.sec.gov/Archives/edgar/data/1551182/000155118225000003/etn12312024exhibit99.htm'),
('Vertiv FY2024 results, Form 8-K','Vertiv organic growth 2024 (17.5%)','Primary','https://www.sec.gov/Archives/edgar/data/1674101/000162828025005006/exhibit991vrt02122025.htm'),
('Vertiv FY2025 results, Form 8-K','Vertiv organic growth 2025 (26%)','Primary','https://www.sec.gov/Archives/edgar/data/1674101/000167410126000006/exhibit991vrt02112026.htm'),
('Schneider release on completing the APC acquisition, 14 February 2007','Power and cooling business bought in 2007, before the study period','Primary','https://www.sec.gov/Archives/edgar/data/835910/000119312507031531/dex991.htm')
]
for i,(a,b,t,u) in enumerate(so):
    r=5+i; put(S,r,1,f"S{i+1:02d}",font=B); put(S,r,2,a,wrap=True); put(S,r,3,b,wrap=True); put(S,r,4,t); c=put(S,r,5,u); c.hyperlink=u; c.font=Font(name=F,size=10,color="0563C1",underline="single")
Z=sheet("2026 check","2026: a check not used to form the view","If ESG offers led growth, their share should rise when growth does.",["Measure","FY2025","2026","Period","Source"],[52,14,14,24,16])
for i,(m,x1,x2,per,so_) in enumerate([("Schneider organic growth",.089,.140,"First half","S15, S40"),("Schneider Impact revenue share",.75,.75,"First half","S26, S39"),("Schneider organic growth",.089,.150,"Nine months","S15, S41"),("Schneider organic growth",.089,.169,"Third quarter","S15, S41"),("Legrand organic growth",.077,.19,"Third quarter","S34, S43"),("Legrand organic growth",.077,.127,"Nine months","S34, S42"),("Eaton organic growth",.08,.19,"Third quarter","S36, S44")]):
    r=5+i; put(Z,r,1,m); put(Z,r,2,x1,P); put(Z,r,3,x2,P); put(Z,r,4,per); put(Z,r,5,so_)
for w in wb:
    w.page_setup.orientation="landscape"; w.page_setup.fitToWidth=1; w.page_setup.fitToHeight=0; w.sheet_properties.pageSetUpPr.fitToPage=True
wb.properties.creator="Himanshu Rai"; wb.properties.title="Schneider Electric ESG and revenue dataset, FY2015-FY2025"
wb.save("../data/Himanshu_Rai_XW013-25_Schneider_ESG_Revenue_Dataset.xlsx")
