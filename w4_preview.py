"""Builds week4_preview.html: ten-slide presentation with speaker notes, plus a dossier preview tab."""
import json, base64, html
R=json.load(open("w4_results.json")); V=R["ver"]
A=json.load(open("analysis.json")); G=json.load(open("geometry.json")); Z=json.load(open("sizing.json")); c=A["comparison"]; st=Z["stations"]; comb=Z["combustor"]
def img(f): return "data:image/png;base64,"+base64.b64encode(open(f,"rb").read()).decode()
bud=sorted(A["budget"],key=lambda b:-b["dF_N"])
slides=[
 dict(title="Small Turbojet: Cycle, Sizing and Validation",sub="Final propulsion dossier, Week 4 · Sathyanarayanan G",body=["Published 74 N engine as the reference","Cycle, component sizes and error analysis, checked against the published data"],img=None,
      notes="0:00 to 0:30. Introduce the project: a small turbojet, its published 74 N design point, and the four weeks of work this talk covers."),
 dict(title="The problem",sub="What the work set out to do",body=["Engine: 74 N, static, sea level (ABCM ENCIT 2002, paper CIT02-0599)","Goal 1: model the cycle and compare with the published thrust","Goal 2: size every component and build a 3D model of the gas path","Goal 3: test how much each assumption can move the answer"],img=None,
      notes="0:30 to 1:15. State the three goals. The published values are the reference for every comparison."),
 dict(title="Week 1: the benchmark",sub="Ideal and real cycle efficiency at pressure ratio 10",body=[f"Ideal cycle efficiency: {V['W1']['ideal']*100:.1f} %",f"Real cycle efficiency with component losses: {V['W1']['real']*100:.1f} %","Baseline study: overall pressure ratio 10, 1500 K"],img="f01.png",
      notes="1:15 to 2:00. Show the ideal curve and the real curve. The gap between them is the effect of the component losses."),
 dict(title="Week 2: the cycle reproduces the published engine",sub="Model against published values",body=[f"Net thrust {c['model_F']:.2f} N against 74.00 N ({c['dev_F']:+.2f} %)",f"Fuel use {c['model_SFC']:.3f} against 1.450 kg/(daN·h) ({c['dev_SFC']:+.2f} %)",f"Exhaust temperature {c['model_T']:.1f} K against 998 K ({c['dev_T']:+.2f} %)"],img="f07.png",
      notes="2:00 to 3:00. Read the three comparisons. The published thrust lies inside the model's uncertainty band of plus or minus 2.58 newtons."),
 dict(title="Week 2: how thrust responds",sub="Parametric study, published engine",body=["Pressure ratio 2.0 to 4.0: thrust 63.35 N to 81.13 N","Gain is largest at low ratios: 2.0 to 2.5 adds 8.19 N; 3.5 to 4.0 adds 1.85 N","Turbine entry 1000 K to 1300 K: thrust 65.13 N to 88.65 N, SFC rises with temperature"],img="f03.png",
      notes="3:00 to 3:45. Explain the two trends. Thrust rises with pressure ratio, but the gain slows. Higher temperature gives more thrust and more fuel use."),
 dict(title="Week 3: component sizes from continuity",sub="Area = mass flow / (density × velocity)",body=[f"Station 2 compressor inlet: {st['2']['A']*1e4:.2f} cm²",f"Station C compressor exit: {st['C']['A']*1e4:.2f} cm²",f"Station 3 turbine inlet: {st['3']['A']*1e4:.2f} cm²",f"Combustor: {comb['length_m']*1000:.1f} mm long, {comb['rt_m']*2000:.1f} mm outer diameter"],img="f11.png",
      notes="3:45 to 4:30. Explain continuity. The Mach numbers are assumptions, and they set the dimensions."),
 dict(title="Week 3: the 3D gas path",sub="Built from the same numbers as the table",body=[f"Overall length {G['bbox']['x_max']-G['bbox']['x_min']:.1f} mm","Every station area in the model matches the calculated area exactly","Blade counts and section lengths are assumptions","Software: week3.html shows the model and lets you rotate it"],img="f12.png",
      notes="4:30 to 5:15. Point to the length and diameter. Say that the model is a concept geometry, not a manufacturing drawing."),
 dict(title="Week 3: where the uncertainty comes from",sub="Thrust effect of each input, one at a time",body=[f"{b['label']}: ±{b['dF_N']:.2f} N" for b in bud[:4]]+[f"Combined uncertainty: ±{A['rss_F']:.2f} N"],img="f08.png",
      notes="5:15 to 6:00. The two efficiencies dominate. Measuring them first would reduce the uncertainty most."),
 dict(title=f"Losses cost {A['loss']['loss_pct']:.0f} % of the ideal thrust",sub="Independent check: ideal, loss-free cycle",body=[f"Ideal thrust {A['ideal']['model_F_N']:.2f} N",f"Real thrust {c['model_F']:.2f} N",f"Lost to component losses {A['loss']['loss_N']:.2f} N"],img="f10.png",
      notes="6:00 to 6:45. The ideal case removes every loss. The difference is what the losses cost."),
 dict(title="Conclusions and recommendations",sub=None,body=["The cycle model agrees with the published engine within its uncertainty","The sizes follow from continuity and the cycle results","Next: measure the compressor and turbine efficiencies, then the nozzle coefficient","Next: confirm Mach numbers and blade counts; test at flight conditions","Limitation: no test data was taken by this work; the geometry is a concept"],img=None,
      notes="6:45 to 8:15. Summarise the conclusions and the recommendations. State the limitations clearly."),
 dict(title="Questions",sub="Thank you",body=["Dossier: Week4_Final_Propulsion_Dossier.docx","Presentation and preview: week4_preview.html","Software: week3.html"],img=None,
      notes="8:15 to 9:00. Invite questions. Answer from the numbers on the earlier slides."),
]
def slide_html(i,s):
    body="".join(f"<li>{html.escape(b)}</li>" for b in s["body"])
    im=f'<img class="fig" src="{img(s["img"])}" alt="">' if s["img"] else ""
    sub=f'<p class="sub">{html.escape(s["sub"])}</p>' if s.get("sub") else ""
    return f'<section class="slide" data-i="{i}"><h1>{html.escape(s["title"])}</h1>{sub}<div class="row"><ul>{body}</ul>{im}</div></section>'
slides_html="".join(slide_html(i,s) for i,s in enumerate(slides))
notes_js=json.dumps([s["notes"] for s in slides])
dossier_sections=[
 ("Executive Summary",f"Net thrust {c['model_F']:.2f} N against 74.00 N published ({c['dev_F']:+.2f} %). Fuel use {c['model_SFC']:.3f} against 1.450 kg/(daN·h) ({c['dev_SFC']:+.2f} %). Exhaust temperature {c['model_T']:.1f} K against 998 K ({c['dev_T']:+.2f} %). Combined thrust uncertainty ±{A['rss_F']:.2f} N."),
 ("1. Problem, scope and source data","The 74 N design point of ABCM ENCIT 2002 (paper CIT02-0599, Table 1), sea-level static. Flight conditions, cooling, stress and manufacture are outside the scope."),
 ("2. Week 1: research and method",f"Ideal cycle efficiency at r = 10: {V['W1']['ideal']*100:.1f} %. Real cycle with baseline losses: {V['W1']['real']*100:.1f} %."),
 ("3. Week 2: cycle and thrust",f"Published case thrust {V['pubF']:.2f} N. Baseline case {V['baseF_kN']:.2f} kN at 20 kg/s (Week 2 v2). Parametric study: pressure ratio and turbine entry temperature, with contour maps."),
 ("4. Week 3: sizing, geometry and error analysis",f"Station areas from continuity; combustor {comb['length_m']*1000:.1f} mm long; ideal check: losses cost {A['loss']['loss_N']:.2f} N; combined uncertainty ±{A['rss_F']:.2f} N."),
 ("5. Verification",f"Continuity at every station; compressor and turbine work balance; ideal Tt2 against closed form ({A['ideal']['model_Tt2']:.1f} K vs {A['ideal']['closed_form_Tt2']:.1f} K); 3D areas equal calculated areas."),
 ("6. Conclusions and recommendations","The model agrees with the published engine within its uncertainty. Measure compressor and turbine efficiencies first, then the nozzle coefficient; confirm Mach numbers; test at flight conditions."),
 ("7. Limitations","No test was run. Mach numbers, hub-to-tip ratios, section lengths and blade counts are assumptions. The model is one-dimensional and single-point. The 3D model is a concept geometry."),
]
dossier_html="".join(f"<h3>{html.escape(t)}</h3><p>{html.escape(x)}</p>" for t,x in dossier_sections)
dossier_figs="".join(f'<figure><img src="{img(f)}" alt=""><figcaption>{html.escape(cap)}</figcaption></figure>' for f,cap in [
 ("f15.png","Internship timeline"),("f01.png","Week 1: ideal and real cycle efficiency"),("f02.png","Station total temperature and pressure"),("f07.png","Model against published values"),("f03.png","Thrust and SFC against pressure ratio"),("f04.png","Thrust and SFC against turbine entry temperature"),("f06.png","Contour maps: thrust and SFC"),("f05.png","Baseline case thrust against pressure ratio"),("f14.png","Mass flow check"),("f11.png","Flow area at each station"),("f12.png","Gas path"),("f16.png","2D engine cutaway"),("f17.png","Station cross-sections"),("f13.png","Combustor design"),("f10.png","Thrust waterfall"),("f08.png","Error budget"),("f09.png","Share of variance")])
page=f"""<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Week 4: Presentation and Dossier Preview</title>
<style>
body{{margin:0;font-family:Arial,Helvetica,sans-serif;color:#000;background:#F4F4F4}}
header{{background:#000;color:#fff;padding:14px 24px;display:flex;gap:14px;align-items:center;flex-wrap:wrap}}
header b{{margin-right:auto}} button{{background:#FF6B1A;color:#000;border:0;padding:8px 14px;border-radius:6px;font-weight:bold;cursor:pointer}}
button.g{{background:#fff}} .tabs{{display:flex;gap:8px;padding:12px 24px}} .tab{{padding:8px 14px;background:#fff;border:1px solid #000;cursor:pointer}} .tab.on{{background:#000;color:#fff}}
.view{{display:none;padding:12px 24px 40px}} .view.on{{display:block}}
.deck{{position:relative;width:100%;max-width:1100px;margin:0 auto;aspect-ratio:16/9;background:#fff;border:2px solid #000;overflow:hidden}}
.slide{{display:none;position:absolute;inset:0;padding:40px 52px;box-sizing:border-box}} .slide.on{{display:block}}
.slide h1{{margin:0;font-size:30px}} .sub{{color:#555;font-size:16px;margin:6px 0 18px;border-left:4px solid #FF6B1A;padding-left:10px}}
.row{{display:flex;gap:24px;align-items:flex-start}} ul{{font-size:18px;line-height:1.6;flex:1}} img.fig{{width:45%;border:1px solid #ccc}}
.notes{{max-width:1100px;margin:12px auto;padding:12px 16px;background:#fff;border-left:4px solid #FF6B1A;font-size:15px;display:none}} .notes.on{{display:block}}
.ctrl{{max-width:1100px;margin:10px auto;display:flex;justify-content:space-between;align-items:center}}
.dossier{{max-width:1000px;margin:0 auto;background:#fff;padding:30px 40px;border:1px solid #ccc}} .dossier h3{{margin:20px 0 6px;font-size:17px}} .dossier p{{font-size:14px;line-height:1.6}}
figure{{margin:18px 0}} figure img{{width:100%;border:1px solid #ddd}} figcaption{{font-size:13px;font-style:italic;color:#333;margin-top:4px}}
</style></head><body>
<header><b>Week 4 · Final Propulsion Dossier</b>
<button class="g" data-tab="deck">Presentation</button><button class="g" data-tab="doss">Dossier preview</button></header>
<div class="tabs"><div class="tab on" data-tab="deck">Presentation</div><div class="tab" data-tab="doss">Dossier preview</div></div>
<div class="view on" id="deck">
 <div class="deck" id="deckbox">{slides_html}</div>
 <div class="ctrl"><button onclick="go(-1)">‹ Previous</button><span id="pos"></span><button onclick="go(1)">Next ›</button></div>
 <div style="text-align:center"><button class="g" onclick="toggleNotes()">Show speaker notes</button> <span style="font-size:13px;color:#555">Arrow keys also move between slides.</span></div>
 <div class="notes" id="notes"></div>
</div>
<div class="view" id="doss"><div class="dossier"><h2>Week 4 · Final Propulsion Dossier</h2><p>Sathyanarayanan G · Small Turbojet: Cycle, Sizing and Validation</p>{dossier_html}<h2>Figures</h2>{dossier_figs}</div></div>
<script>
const NOTES={notes_js}; let cur=0; const slides=[...document.querySelectorAll('.slide')];
function show(i){{ cur=(i+slides.length)%slides.length; slides.forEach((s,k)=>s.classList.toggle('on',k===cur));
  document.getElementById('pos').textContent=(cur+1)+' / '+slides.length; document.getElementById('notes').textContent='Speaker notes: '+NOTES[cur]; }}
function go(d){{ show(cur+d); }}
function toggleNotes(){{ document.getElementById('notes').classList.toggle('on'); }}
document.querySelectorAll('[data-tab]').forEach(b=>b.addEventListener('click',()=>{{
  const t=b.dataset.tab; document.querySelectorAll('.view').forEach(v=>v.classList.toggle('on',v.id===t));
  document.querySelectorAll('.tab').forEach(x=>x.classList.toggle('on',x.dataset.tab===t)); }}));
document.addEventListener('keydown',e=>{{ if(e.key==='ArrowRight'||e.key===' ') go(1); if(e.key==='ArrowLeft') go(-1); }});
show(0);
</script></body></html>"""
open("week4_preview.html","w",encoding="utf-8").write(page)
print("week4_preview.html written:", len(page)//1024, "KB,", len(slides), "slides")
