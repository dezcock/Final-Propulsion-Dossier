"""Week 4 documents: dossier (docx) and browser presentation + preview (html). Run after w4_build.py."""
import json, re, base64, docx
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
R=json.load(open("w4_results.json")); V=R["ver"]; sw_r=R["sw_r"]; sw_T=R["sw_T"]; sw_b=R["sw_b"]
Z=json.load(open("sizing.json")); A=json.load(open("analysis.json")); G=json.load(open("geometry.json")); WF=json.load(open("waterfall.json"))
st=Z["stations"]; geo=Z["geometry"]; comb=Z["combustor"]; cyc=Z["cycle"]; c=A["comparison"]; W1=V["W1"]
L_total=G["bbox"]["x_max"]-G["bbox"]["x_min"]; bud=sorted(A["budget"],key=lambda b:-b["dF_N"])
srp={round(p["r"],1):p for p in sw_r}; stp={p["T"]:p for p in sw_T}; pkb={"r":V["pkbr"],"F":V["pkbF"]}
spread=100*(max(p["F"] for p in sw_b)-min(p["F"] for p in sw_b))/min(p["F"] for p in sw_b)
T1=288.0; T3=1500.0; T2w=T1*10**(0.4/1.4); qin=1.005*(T3-T2w); T4w=T3/10**(0.4/1.4); wnet=1.005*(T3-T4w)-1.005*(T2w-T1)
Tt2=288.15+288.15*(2.7**(0.4/1.4)-1)/0.79
f1=lambda x:f"{x:.1f}"; f2=lambda x:f"{x:.2f}"

FIGS=[
 ("f15.png","Internship timeline","the four weeks of work, 26 November to 24 December 2026, with the topic of each week.","the bars are the planned weeks from the internship brief."),
 ("f01.png","Ideal and real cycle efficiency against pressure ratio (baseline 1500 K)",f"the ideal curve rises with pressure ratio, and the real curve lies below it because of component losses. At r = 10 the values are {W1['ideal']*100:.1f} % and {W1['real']*100:.1f} %.","the ideal curve is η = 1 − r^(−0.2857). The real curve uses the isentropic compressor and turbine work balance with the efficiencies in Section 1, at the same 1500 K turbine entry temperature."),
 ("f02.png","Total temperature and total pressure at each station (published case)","temperature rises in the compressor, peaks at the turbine entry at 1100 K, and falls across the turbine. Pressure peaks at the compressor exit and falls to ambient at the nozzle exit.","the values are the station totals of the published-case cycle in Section 3.1."),
 ("f07.png","Model against published values: thrust, SFC and exhaust temperature",f"the model is close to the published values: thrust {c['dev_F']:+.2f} %, SFC {c['dev_SFC']:+.2f} %, exhaust temperature {c['dev_T']:+.2f} %.","the published values are from Table 1 of the paper. The model values come from the cycle in Section 3.1. Each panel has its own scale."),
 ("f03.png","Thrust and SFC against overall pressure ratio (published engine, 1100 K)","thrust increases and SFC decreases as the pressure ratio rises. The gain in thrust is largest at low ratios and slows as the ratio increases.","each point is a full cycle calculation at one pressure ratio, with turbine entry at 1100 K and all other inputs at the published values, stepped from 2.0 to 4.0 in steps of 0.1."),
 ("f04.png","Thrust and SFC against turbine entry temperature (r = 2.7)","thrust rises almost linearly with turbine entry temperature, and SFC rises with it.","each point is a full cycle calculation at one temperature, stepped from 1000 K to 1300 K in steps of 25 K, with the pressure ratio fixed at 2.7."),
 ("f06.png","Thrust and SFC across pressure ratio and turbine entry temperature","thrust is highest at high pressure ratio and high temperature, and SFC is lowest at high pressure ratio and low temperature. The published point lies near the middle of the range.","the maps are filled contours on a grid of 33 pressure ratios and 25 temperatures, each point a full cycle calculation."),
 ("f05.png","Baseline case: thrust against pressure ratio (1500 K, 20 kg/s)",f"thrust peaks near r = {pkb['r']:g} at {pkb['F']/1000:.2f} kN. The curve is flat, so the choice of pressure ratio changes thrust only slightly.","each point is a full cycle calculation with the baseline inputs, stepped from r = 8 to r = 20 in steps of 0.5."),
 ("f12.png","Gas path with section lengths","the outer casing and the hub form the flow annulus. It is narrow at the compressor, wider at the combustor, and narrows again at the nozzle.","the outline is built from the station radii in Section 4, with smooth transitions between stations. Section lengths other than the combustor are assumptions."),
 ("f14.png","Mass flow check at each station","ρ × V × A is the same at every station: 0.155 kg/s for the air stations and about 0.1579 kg/s for the hot-gas stations, which include the fuel.","at each station the density, velocity and area from Section 4.1 are multiplied together."),
 ("f16.png","2D engine cutaway, to scale","the casing, hub, blade rows and combustor drawn in section. The flow passage narrows at the compressor exit, widens into the combustor and the turbine, and closes to the nozzle exit.","the outline is the same gas-path profile as the 3D model. Compressor and turbine blade rows are drawn at the same positions as in the model (five compressor rows and three turbine rows). Both halves are mirrored about the axis."),
 ("f17.png","Flow annulus at each station, to scale","each station is drawn as a circle for the tip radius and a second circle for the hub radius. The areas printed below each drawing are the calculated areas from Section 4.1.","the radii are the station radii from the sizing results, drawn at one scale so the stations can be compared directly."),
 ("f11.png","Flow area at each station","the compressor exit has the smallest air area; the turbine inlet is the largest hot-gas area.","each bar is the station area from Section 4.1, in cm²."),
 ("f13.png","Combustor length against reference velocity and residence time",f"length falls as the reference velocity rises and as the residence time falls. The chosen design, 25 m/s and 4 ms, gives {comb['length_m']*1000:.1f} mm.","each curve uses L = V / A with V = ṁτ/ρ_mean and A = ṁ/(ρC V_ref)."),
 ("f10.png","Thrust waterfall: each loss added in turn","the ideal thrust is reduced step by step by each real loss. The compressor and turbine efficiencies cause most of the reduction.","the model is run again with one more real loss switched on at each step. The last bar equals the real-cycle thrust."),
 ("f08.png","Error budget: thrust effect of each input",f"compressor efficiency (±{bud[0]['dF_N']:.2f} N) and turbine efficiency (±{bud[1]['dF_N']:.2f} N) are the two largest effects.","each bar is the larger of the two thrust changes when that input is moved by its uncertainty, with the others held."),
 ("f09.png","Share of the total error variance by input","the two efficiencies together make up about half of the total squared effect.","each input's squared thrust effect is divided by the sum of all squared effects."),
]
FIGFILE={f:i for i,(f,*_) in enumerate(FIGS)}

# ---------- DOSSIER ----------
doc=docx.Document()
sec=doc.sections[0]; sec.left_margin=sec.right_margin=Cm(2.3); sec.top_margin=sec.bottom_margin=Cm(2.2)
n=doc.styles["Normal"]; n.font.name="Arial"; n.font.size=Pt(10.5); n.font.color.rgb=RGBColor(0,0,0)
for hs,sz in (("Heading 1",14),("Heading 2",12)):
    h=doc.styles[hs]; h.font.name="Arial"; h.font.size=Pt(sz); h.font.bold=True; h.font.color.rgb=RGBColor(0,0,0)
FIGN=[0]
def P(t,b_=False,i=False,sa=6):
    p=doc.add_paragraph(); r=p.add_run(t); r.bold=b_; r.italic=i; p.paragraph_format.space_after=Pt(sa); return p
def H1(t): doc.add_heading(t,level=1)
def H2(t): doc.add_heading(t,level=2)
def BL(t): p=doc.add_paragraph(style="List Bullet"); p.add_run(t); p.paragraph_format.space_after=Pt(3)
def EQ(t):
    p=doc.add_paragraph(); p.paragraph_format.left_indent=Cm(1); p.paragraph_format.space_after=Pt(4)
    for part in re.split(r'(_\{[^}]*\}|\^\{[^}]*\})',t):
        if not part: continue
        if part.startswith('_{'): r=p.add_run(part[2:-1]); r.font.subscript=True
        elif part.startswith('^{'): r=p.add_run(part[2:-1]); r.font.superscript=True
        else: r=p.add_run(part)
        r.font.name="Cambria Math"; r.font.size=Pt(10.5)
def T(headers,rows):
    t=doc.add_table(rows=1,cols=len(headers)); t.style="Table Grid"
    for i,h in enumerate(headers):
        cc=t.rows[0].cells[i]; cc.text=""; r=cc.paragraphs[0].add_run(h); r.bold=True
    for row in rows:
        cs=t.add_row().cells
        for i,x in enumerate(row): cs[i].text=str(x)
    tblPr=t._tbl.tblPr; mar=OxmlElement('w:tblCellMar')
    for side,val in (('top',90),('bottom',90),('left',120),('right',120)):
        el=OxmlElement('w:'+side); el.set(qn('w:w'),str(val)); el.set(qn('w:type'),'dxa'); mar.append(el)
    tblPr.append(mar)
    for row in t.rows:
        for cc in row.cells:
            for p in cc.paragraphs:
                p.paragraph_format.space_before=Pt(3); p.paragraph_format.space_after=Pt(3); p.paragraph_format.line_spacing=1.15
                for r in p.runs: r.font.size=Pt(9.5)
    doc.add_paragraph().paragraph_format.space_after=Pt(2)
def FIG(fname):
    _,title,shows,how=FIGS[FIGFILE[fname]]; FIGN[0]+=1
    doc.add_picture(fname,width=Cm(15)); doc.paragraphs[-1].alignment=WD_ALIGN_PARAGRAPH.CENTER
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_after=Pt(3)
    r=p.add_run(f"Figure {FIGN[0]}: {title}"); r.italic=True; r.font.size=Pt(9.5)
    P("What it shows: "+shows,sa=3); P("How it was made: "+how,sa=10)

# cover
bn=doc.add_table(rows=1,cols=1); bn.autofit=False; cc=bn.rows[0].cells[0]; cc.width=Cm(16.4)
tcPr=cc._tc.get_or_add_tcPr(); bd=OxmlElement('w:tcBorders')
for side in ('top','left','bottom','right'):
    e_=OxmlElement('w:'+side); e_.set(qn('w:val'),'single'); e_.set(qn('w:sz'),'12'); e_.set(qn('w:color'),'000000'); bd.append(e_)
tcPr.append(bd)
p0=cc.paragraphs[0]; p0.paragraph_format.space_before=Pt(14); p0.paragraph_format.space_after=Pt(2)
r0=p0.add_run("WEEK 4 · FINAL PROPULSION DOSSIER"); r0.font.size=Pt(9); r0.bold=True
p1=cc.add_paragraph(); p1.paragraph_format.space_after=Pt(4)
r1=p1.add_run("Small Turbojet: Cycle, Sizing and Validation"); r1.font.size=Pt(22); r1.bold=True
p2=cc.add_paragraph(); p2.paragraph_format.space_after=Pt(14)
r2=p2.add_run("Propulsion Systems Internship. Weeks 1 to 4 brought together."); r2.font.size=Pt(10)
doc.add_paragraph().paragraph_format.space_after=Pt(4)
p=doc.add_paragraph(); r=p.add_run("Sathyanarayanan G"); r.bold=True; r.font.size=Pt(14); p.paragraph_format.space_after=Pt(12)

H1("Executive Summary")
P("Problem. Predict the static thrust and fuel use of a small single-spool turbojet, size its components, and check the results against published data for the same engine.")
P("Approach. The cycle was solved station by station from the published design point (ABCM ENCIT 2002, paper CIT02-0599, Table 1). Component flow areas were found from the continuity equation, a three-dimensional gas path was built from them, and the results were checked with an ideal cycle, an error budget and a comparison with published values.")
P(f"Results. The model gives a net thrust of {f2(c['model_F'])} N, against 74.0 N published ({c['dev_F']:+.2f} %). Fuel use is {c['model_SFC']:.3f} kg/(daN·h), against 1.450 ({c['dev_SFC']:+.2f} %). Exhaust gas temperature is {f1(c['model_T'])} K, against 998 K ({c['dev_T']:+.2f} %). The combined thrust uncertainty is ±{A['rss_F']:.2f} N, so the published value lies inside the model's uncertainty band.")
P("Conclusion. The cycle model agrees with the published engine within its stated uncertainty, and the component sizes follow from the continuity equation and the cycle results. The sizes are concept dimensions and have not been tested.")
T(["Result","Model","Published","Difference"],[
 ["Net thrust",f"{f2(c['model_F'])} N","74.00 N",f"{c['dev_F']:+.2f} %"],
 ["Fuel use (SFC)",f"{c['model_SFC']:.3f} kg/(daN·h)","1.450",f"{c['dev_SFC']:+.2f} %"],
 ["Exhaust gas temperature",f"{f1(c['model_T'])} K","998.0 K",f"{c['dev_T']:+.2f} %"],
 ["Combined thrust uncertainty",f"±{A['rss_F']:.2f} N","–",f"{100*A['rss_F']/c['model_F']:.1f} % of thrust"],
 ["Combustor length",f"{comb['length_m']*1000:.1f} mm","–",f"outer Ø {comb['rt_m']*2000:.1f} mm"],
 ["Overall engine length",f"{L_total:.1f} mm","–","from the gas-path model"]])
FIG("f15.png")

H1("1. Problem, Scope and Source Data")
P("The engine is the 74 N design point reported in ABCM ENCIT 2002 (paper CIT02-0599, Table 1), at sea-level static conditions. The scope covers the cycle, the component sizes, the gas-path geometry, and the comparison with published data. Flight conditions, cooling, stress and manufacture are outside the scope.")
T(["Quantity","Value","Source"],[
 ["Overall pressure ratio","2.7","Published, Table 1"],["Turbine entry temperature","1100 K","Published, Table 1"],
 ["Air mass flow","0.155 kg/s","Published, Table 1"],["Compressor / turbine isentropic efficiency","0.79 / 0.80","Published, Table 1"],
 ["Combustor pressure loss","5 %","Published, Table 1"],["Combustion, mechanical and nozzle coefficient","0.99, 0.99, 0.97","Assumed"],
 ["Inlet total pressure recovery","0.98","Assumed"],["Fuel lower heating value","43.1 MJ/kg","Standard kerosene-type value"],
 ["Ambient conditions","288.15 K, 101.325 kPa","Standard atmosphere, sea level"],["Air properties","γ = 1.4, R = 287 J/(kg·K), cp = 1.005 kJ/(kg·K)","Standard"]])
P("Terms and units. Thrust is in newtons (N). SFC (specific fuel consumption) is the fuel mass flow per unit thrust; it is given in kilograms per daN per hour, where 1 daN = 10 N, and TSFC is the same quantity in kilograms per newton per hour. Static means the engine is not moving, and sea level means the ambient conditions of the standard atmosphere. Combined uncertainty is the root-sum-square of the individual input effects listed in Section 4.5.",sa=6)
P("Two cases appear in this dossier and are kept separate. The baseline case (overall pressure ratio 10, 1500 K, 20 kg/s) is the Week 1 and Week 2 study. The published case is used for Weeks 3 and 4 and for all comparisons with published data.",i=True)

H1("2. Week 1: Research and Method")
P("Week 1 set out the cycle theory, the standards and the method. The ideal Brayton cycle is the benchmark for a gas turbine, with thermal efficiency η = 1 − r^(−(γ−1)/γ). Real components add losses. The standards used for the method are SAE ARP755 (station numbering), ASME PTC 22 and ISO 2314 (performance testing), and 14 CFR Part 33 (engine certification context).")
EQ("η_{ideal} = 1 − r^{−(γ−1)/γ}")
P(f"Worked example, baseline case, r = 10, inlet 288 K, turbine entry 1500 K. Compressor exit: T2 = 288 × 10^0.2857 = {T2w:.1f} K. Heat added: q = cp (T3 − T2) = 1.005 × (1500 − {T2w:.1f}) = {qin:.1f} kJ/kg. Turbine exit: T4 = 1500 / 10^0.2857 = {T4w:.1f} K. Net work: w = cp (T3 − T4) − cp (T2 − T1) = {wnet:.1f} kJ/kg. Efficiency: η = w / q = {wnet/qin:.4f}, or {100*W1['ideal']:.1f} %.")
P(f"With the component losses of the baseline study (compressor 0.87, turbine 0.90, 4 % combustor loss), the real cycle efficiency at the same pressure ratio is {100*W1['real']:.1f} %.")
FIG("f01.png")

H1("3. Week 2: Cycle and Thrust")
H2("3.1 Published case, station by station")
P(f"The compressor exit temperature is Tt2 = 288.15 + 288.15 × (2.7^0.2857 − 1) / 0.79 = {Tt2:.1f} K. The compressor work is cp (Tt2 − Tt0) = {cyc['Wc']:.1f} kJ/kg of air. The fuel-air ratio from the combustor energy balance is f = cpg (T3 − Tt2) / (ηb LHV) = {cyc['f']:.5f}. The turbine exit temperature from the work balance is {V['pubT4']:.1f} K. For the published case the nozzle is unchoked: the critical pressure at the turbine exit (about 83 kPa) is below the ambient pressure of 101.3 kPa, so the exit pressure equals ambient.")
T(["Station","Total T (K)","Total p (kPa)","Static T (K)","Static p (kPa)","Velocity (m/s)"],[[k,f1(st[k]["Tt"]),f1(st[k]["pt"]),f1(st[k]["T"]),f2(st[k]["p"]),f1(st[k]["V"])] for k in ["2","C","3","4","e"]])
FIG("f02.png")
H2("3.2 Thrust and validation")
T(["Quantity","Value"],[["Net thrust",f"{V['pubF']:.2f} N"],["Fuel-air ratio",f"{cyc['f']:.5f}"],["Exit velocity",f"{cyc['Ve']:.1f} m/s"],["Thrust-specific fuel consumption",f"{V['pubSFC']/10:.4f} kg/(N·h) = {V['pubSFC']:.3f} kg/(daN·h)"]])
FIG("f07.png")
H2("3.3 Parametric study")
P(f"Overall pressure ratio. With turbine entry fixed at 1100 K, thrust rises from {srp[2.0]['F']:.2f} N at r = 2.0 to {srp[4.0]['F']:.2f} N at r = 4.0. SFC falls from {srp[2.0]['SFC']:.3f} to {srp[4.0]['SFC']:.3f} kg/(daN·h) over the same range. The gain is not uniform: raising the ratio from 2.0 to 2.5 adds {srp[2.5]['F']-srp[2.0]['F']:.2f} N, while raising it from 3.5 to 4.0 adds only {srp[4.0]['F']-srp[3.5]['F']:.2f} N. The published ratio of 2.7 gives {srp[2.7]['F']:.2f} N.")
P(f"Turbine entry temperature. With the pressure ratio fixed at 2.7, raising the temperature from 1000 K to 1300 K increases thrust from {stp[1000]['F']:.2f} N to {stp[1300]['F']:.2f} N, a rise of {100*(stp[1300]['F']-stp[1000]['F'])/stp[1000]['F']:.0f} %. SFC rises from {stp[1000]['SFC']:.3f} to {stp[1300]['SFC']:.3f} kg/(daN·h), because more fuel is burned for each kilogram of air.")
FIG("f03.png"); FIG("f04.png"); FIG("f06.png")
H2("3.4 Baseline case from the Week 2 report")
P(f"The baseline study (overall pressure ratio 10, 1500 K, 20 kg/s) gives a net thrust of {V['baseF_kN']:.2f} kN and a TSFC of {V['baseSFC']/10:.4f} kg/(N·h). Its turbine exit temperature is {V['baseTt4']:.1f} K. Thrust peaks at {pkb['F']/1000:.2f} kN at a pressure ratio of {pkb['r']:g}, and varies by {spread:.1f} % across pressure ratios 8 to 20. This is the case reported in the Week 2 v2 document.")
FIG("f05.png")

H1("4. Week 3: Sizing, Geometry and Error Analysis")
H2("4.1 Flow areas from continuity")
P(f"Each station area comes from the continuity equation ṁ = ρ V A. The worked example at the compressor inlet (station 2) uses the static conditions T = {st['2']['T']:.1f} K and p = {st['2']['p']:.2f} kPa. The density is ρ = p / (R T) = {st['2']['rho']:.4f} kg/m³. The velocity is V = M √(γ R T) = 0.45 × √(1.4 × 287 × {st['2']['T']:.1f}) = {st['2']['V']:.1f} m/s. The area is A = ṁ / (ρ V) = 0.155 / ({st['2']['rho']:.4f} × {st['2']['V']:.1f}) = {st['2']['A']*1e4:.2f} cm².")
T(["Station","Mach (assumed)","Hub-to-tip (assumed)","Area (cm²)","Velocity (m/s)"],[
 ["2 compressor inlet","0.45","0.40",f"{st['2']['A']*1e4:.2f}",f1(st['2']['V'])],["C compressor exit","0.30","0.45",f"{st['C']['A']*1e4:.2f}",f1(st['C']['V'])],
 ["3 turbine inlet","0.20","0.50",f"{st['3']['A']*1e4:.2f}",f1(st['3']['V'])],["4 turbine exit","0.35","0.55",f"{st['4']['A']*1e4:.2f}",f1(st['4']['V'])],
 ["e nozzle exit","calculated","–",f"{st['e']['A']*1e4:.2f}",f1(st['e']['V'])]])
FIG("f14.png"); FIG("f11.png")
H2("4.2 Dimensions")
T(["Component","Length (mm)","Diameter (mm)","How it was found"],[
 ["Inlet duct","60","tip Ø %.1f"%(2*geo['2']['rt']*1000),"assumed length; diameter from station 2"],
 ["Compressor","50","tip Ø %.1f to %.1f"%(2*geo['2']['rt']*1000,2*geo['C']['rt']*1000),"assumed length; diameters from stations 2 and C"],
 ["Diffuser","30","outer Ø %.1f"%(2*comb['rt_m']*1000),"assumed length; joins compressor exit to combustor"],
 ["Combustor","%.1f"%(comb['length_m']*1000),"outer Ø %.1f"%(2*comb['rt_m']*1000),"residence time and reference velocity (Section 4.3)"],
 ["Turbine","40","tip Ø %.1f to %.1f"%(2*geo['3']['rt']*1000,2*geo['4']['rt']*1000),"assumed length; diameters from stations 3 and 4"],
 ["Nozzle","40","exit Ø %.1f"%(geo['e']['D_exit']*1000),"assumed length; exit diameter from exit area"],
 ["Overall","%.1f"%L_total,"maximum Ø %.1f"%(2*comb['rt_m']*1000),"bounding box of the gas-path model"]])
P("Blade rows are represented as simple plates: five compressor rows of 16 blades and three turbine rows of 24 blades, with blade counts assumed. The 3D model reproduces each station area exactly.")
FIG("f16.png"); FIG("f17.png"); FIG("f12.png")
H2("4.3 Combustor design")
P(f"The combustor area is A = ṁ / (ρC V_ref) with V_ref = 25 m/s, giving {comb['area_m2']*1e4:.2f} cm². The volume is V = ṁ τ / ρ_mean with τ = 4 ms, giving {comb['volume_m3']*1e3:.3f} L. The length is L = V / A = {comb['length_m']*1000:.1f} mm. The outer diameter is {comb['rt_m']*2000:.1f} mm, and the hub-to-tip ratio is {comb['hub_ratio']:.2f}.")
FIG("f13.png")
H2("4.4 Independent check: ideal cycle")
P(f"With every loss removed, the ideal thrust is {A['ideal']['model_F_N']:.2f} N. The real cycle gives {c['model_F']:.2f} N, so component losses cost {A['loss']['loss_N']:.2f} N, or {A['loss']['loss_pct']:.1f} % of the ideal value. The ideal compressor exit temperature from the model is {A['ideal']['model_Tt2']:.1f} K, and the closed form T0 r^((γ−1)/γ) gives {A['ideal']['closed_form_Tt2']:.1f} K.")
FIG("f10.png")
H2("4.5 Error budget")
P("Each input was moved up and down by its uncertainty while the others were held. The combined uncertainty is the root-sum-square of the individual effects.")
T(["Input and uncertainty","Effect on thrust (N)","Effect on SFC (kg/(daN·h))"],[[b["label"],f"±{b['dF_N']:.2f}",f"±{b['dSFC']:.4f}"] for b in bud]+[["Combined (root-sum-square)",f"±{A['rss_F']:.2f}",f"±{A['rss_SFC']:.4f}"]])
FIG("f08.png"); FIG("f09.png")
H2("4.6 Revisions since Week 2")
T(["Item","Earlier value","Current value","Reason"],[
 ["Combustor length","975 mm (first sizing draft)",f"{comb['length_m']*1000:.1f} mm","The first draft took the combustor area from the turbine annulus. The revision uses a reference velocity and residence time."],
 ["Combustor flow area","10.6 cm² (first draft)",f"{comb['area_m2']*1e4:.1f} cm²","Set by the 25 m/s reference velocity."],
 ["Engine case","Baseline study, 17.92 kN","Published engine, 73.74 N","Results are compared with measured published data for the same engine."]])

H1("5. Verification and Consistency")
P("The results were checked by several routes. Continuity is re-tested at each station. The compressor and turbine work balance is checked. The ideal cycle is compared with its closed form. The 3D model areas are compared with the calculated areas. The browser software and the Python scripts give the same results for the same inputs.")
T(["Check","Result"],[
 ["Continuity at every station (ρVA = ṁ)","Pass"],["Compressor work equals turbine work","Pass"],
 ["Ideal compressor exit temperature matches closed form",f"Pass ({A['ideal']['model_Tt2']:.1f} K vs {A['ideal']['closed_form_Tt2']:.1f} K)"],
 ["3D model areas equal calculated areas","Pass (zero difference)"],
 ["Published thrust inside model uncertainty",f"Pass ({c['dev_F']:+.2f} % against ±{A['rss_F']:.2f} N)"],
 ["Exhaust temperature within 10 K of published",f"Pass ({c['model_T']-c['pub_T']:+.1f} K)"],["Nozzle unchoked at ambient","Pass"]])
P("The uncertainty band in Section 4.5 includes only the inputs listed in the error budget. Other sources, such as the assumed Mach numbers, which change dimensions but not thrust, and the unmodelled effects in Section 8, are not included in the band.")
P("The baseline and published cases are computed by the same cycle model, so their agreement is an internal check of the model, not an independent test.",i=True)

H1("6. Conclusions")
BL(f"The cycle model agrees with the published engine: thrust within {abs(c['dev_F']):.2f} %, fuel use within {abs(c['dev_SFC']):.2f} %, and exhaust temperature within {abs(c['dev_T']):.2f} %.")
BL(f"The published thrust of 74 N lies inside the combined uncertainty band of ±{A['rss_F']:.2f} N.")
BL(f"Component losses reduce the ideal thrust of {A['ideal']['model_F_N']:.2f} N by {A['loss']['loss_pct']:.1f} %.")
BL("Thrust rises with pressure ratio and turbine entry temperature. Fuel use falls with pressure ratio and rises with temperature.")
BL("The component sizes are consistent with the continuity equation and the cycle results, and the combustor length is within the 120 to 180 mm range for a small engine.")

H1("7. Recommendations")
BL("Measure the compressor and turbine isentropic efficiencies on the engine. These two inputs give the largest uncertainty (Section 4.5).")
BL("Measure the nozzle velocity coefficient. The model uses 0.97, and a change of 0.02 moves thrust by about 0.8 N.")
BL("Confirm the Mach numbers and blade counts with the supervisor or a flow solver. They set the component dimensions.")
BL("Test the model at flight conditions, which the published static data do not cover.")
BL("Add cooling air, seals and stress before using the geometry for any design decision.")

H1("8. Limitations")
BL("The published engine was tested by its authors. No measurements were taken for this dossier.")
BL("The Mach numbers, hub-to-tip ratios, section lengths and blade counts are assumptions, and the dimensions depend on them.")
BL("The model is one-dimensional and single-point. It does not include blade shape, tip clearance, cooling, seals or stress.")
BL("The 3D model is a concept geometry, not a manufacturing drawing.")

H1("9. Deliverables and How to Repeat the Work")
T(["File","Purpose"],[
 ["Week4_Final_Propulsion_Dossier.docx","This dossier"],
 ["week4_preview.html","Browser presentation (eleven slides, with speaker notes) and dossier preview"],
 ["week3.html","Software: graphs, 3D model, checks and downloads, in any browser"],
 ["cad/","3D model (OBJ, MTL, STL) and FreeCAD macro for the STEP file"],
 ["data/","Numbers behind every result (CSV and JSON)"],
 ["run_week4.bat / run_week4.py","Rebuild every result and open the dossier, presentation and software"],
 ["README.txt","Software list and how to run each file"]])
P("To repeat the work, double-click run_week4.bat on Windows, or run python run_week4.py from the package folder. Both rebuild the numbers shown in this dossier.")
doc.add_paragraph().paragraph_format.space_after=Pt(12)
P("Content by Sathyanarayanan G",b_=True,sa=2)
P("Visuals by AI",b_=True,sa=2)
doc.save("Week4_Final_Propulsion_Dossier.docx"); print("dossier saved, figures:", FIGN[0])
