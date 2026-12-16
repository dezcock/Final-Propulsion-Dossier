"""Week 4 build: verifies numbers, makes figures, writes the dossier and the HTML presentation/preview.
Run from the package folder: python w4_build.py   (needs numpy, matplotlib, python-docx)"""
import json, re, math, copy, base64, os, glob
import numpy as np, matplotlib
matplotlib.use("Agg"); import matplotlib.pyplot as plt
import docx
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import engine_verify as ev, geometry as GEO

# ---------- 1. numbers from the model code ----------
AMB=dict(M0=0.0,T0=288.15,p0=101.325)
PUB=copy.deepcopy(ev.SPEC); PUB.update(r=2.7,Tt3=1100.0,mdot=0.155,eta_c=0.79,eta_t=0.80,dp=0.05)
BASE=copy.deepcopy(ev.SPEC)
def week1_eff(r,ec=1.0,et=1.0,loss=0.0,T1=288.0,T3=1500.0):
    g,cp=1.4,1.005; ex=(g-1)/g; T2s=T1*r**ex; Wc=cp*(T2s-T1)/ec; T2=T1+Wc/cp; T4s=T3*(1/r)**ex; Wt=et*cp*(T3-T4s); T4=T3-Wc/cp
    return (Wt-Wc)/(cp*(T3*(1-loss)-T2))
W1=dict(ideal=week1_eff(10),real=week1_eff(10,0.87,0.90,0.04))
xb=ev.cycle(10.0,**AMB,s=BASE)
xp=ev.cycle(2.7,**AMB,s=PUB)
PUBF=xp["F"]*1000; PUBSFC=xp["TSFC"]*10; PUBT4=xp["Tt4"]
sw_r=[]; 
for i in range(21):
    r=round(2.0+0.1*i,2); x=ev.cycle(r,**AMB,s=PUB); sw_r.append(dict(r=r,F=x["F"]*1000,SFC=x["TSFC"]*10))
sw_T=[]
for i in range(13):
    T=1000+25*i; x=ev.cycle(2.7,**AMB,s=dict(PUB,Tt3=float(T))); sw_T.append(dict(T=T,F=x["F"]*1000,SFC=x["TSFC"]*10))
sw_b=[]
for i in range(25):
    r=8+0.5*i; x=ev.cycle(r,**AMB,s=BASE); sw_b.append(dict(r=r,F=x["F"]*1000))
pkb=max(sw_b,key=lambda p:p["F"])
# Week 3 sizing outputs (produced by sizing.py / analysis.py / geometry.py in this folder)
Z=json.load(open("sizing.json")); A=json.load(open("analysis.json")); G=json.load(open("geometry.json")); WF=json.load(open("waterfall.json"))
st=Z["stations"]; geo=Z["geometry"]; comb=Z["combustor"]; c=A["comparison"]
L_total=G["bbox"]["x_max"]-G["bbox"]["x_min"]
bud=sorted(A["budget"],key=lambda b:-b["dF_N"])
srp={round(p["r"],1):p for p in sw_r}; stp={p["T"]:p for p in sw_T}
ver=dict(W1=W1,baseF_kN=xb["F"],baseSFC=xb["TSFC"]*10,baseTt4=xb["Tt4"],pkbF=pkb["F"],pkbr=pkb["r"],
         pubF=PUBF,pubSFC=PUBSFC,pubT4=PUBT4,rss=A["rss_F"],rssS=A["rss_SFC"])
json.dump(dict(ver=ver,sw_r=sw_r,sw_T=sw_T,sw_b=sw_b),open("w4_results.json","w"),indent=1,default=float)
print("verified: W1 ideal %.4f real %.4f | baseline %.3f kN | published %.3f N, SFC %.4f | rss %.3f" % (W1["ideal"],W1["real"],xb["F"],PUBF,PUBSFC,A["rss_F"]))

# ---------- 2. figures ----------
NAVY="#1F4E79"; BLUE="#2E75B6"; ORANGE="#C55A11"; AMBER="#F4A259"; STEEL="#9DC3E6"; GREY="#7F7F7F"; INK="#1B1F24"; LG="#D7DDE6"
plt.rcParams.update({"font.family":"DejaVu Sans","font.size":10,"axes.edgecolor":"#9AA4B2","axes.labelcolor":INK,"xtick.color":"#5A6470","ytick.color":"#5A6470"})
def sp(ax):
    for s in ("top","right"): ax.spines[s].set_visible(False)
    ax.grid(alpha=.25,color=LG)
def save(fig,name): fig.tight_layout(); fig.savefig(name); plt.close(fig)
FIGS=[]
def fig_add(name): FIGS.append(name)
# f01 Week 1
rs=np.linspace(2,12,60)
fig,ax=plt.subplots(figsize=(8,3.8),dpi=200)
ax.plot(rs,[(1-r**(-0.4/1.4))*100 for r in rs],color=NAVY,lw=2.2,label="Ideal cycle")
ax.plot(rs,[week1_eff(r,0.87,0.90,0.04)*100 for r in rs],color=ORANGE,lw=2.2,ls="--",label="Real cycle (ηc 0.87, ηt 0.90, 4 % loss)")
ax.plot([10],[W1["ideal"]*100],"o",color=NAVY); ax.plot([10],[W1["real"]*100],"o",color=ORANGE)
ax.annotate(f"{W1['ideal']*100:.1f} %",(10,W1['ideal']*100),xytext=(6,4),textcoords="offset points",fontsize=9)
ax.annotate(f"{W1['real']*100:.1f} %",(10,W1['real']*100),xytext=(6,-12),textcoords="offset points",fontsize=9)
ax.set_xlabel("Overall pressure ratio"); ax.set_ylabel("Thermal efficiency (%)"); ax.legend(frameon=False,fontsize=8.5,loc="lower right")
ax.set_title("Ideal and real cycle efficiency (baseline 1500 K)",fontweight="bold",loc="left",color=INK); sp(ax); save(fig,"f01.png"); fig_add("f01.png")
# f02 stations
ks=["2","C","3","4","e"]
fig,(a,b)=plt.subplots(1,2,figsize=(8.5,3.4),dpi=200)
Tt=[st[k]["Tt"] for k in ks]; pt=[st[k]["pt"] for k in ks]
a.plot(ks,Tt,"o-",color=NAVY,lw=2.2); a.set_ylabel("Total temperature (K)"); a.set_title("Total temperature",fontweight="bold",fontsize=10,loc="left",color=INK); sp(a)
for x_,y_ in zip(ks,Tt): a.annotate(f"{y_:.0f}",(x_,y_),xytext=(0,7),textcoords="offset points",ha="center",fontsize=8)
b.plot(ks,pt,"o-",color=ORANGE,lw=2.2); b.set_ylabel("Total pressure (kPa)"); b.set_title("Total pressure",fontweight="bold",fontsize=10,loc="left",color=INK); sp(b)
for x_,y_ in zip(ks,pt): b.annotate(f"{y_:.0f}",(x_,y_),xytext=(0,7),textcoords="offset points",ha="center",fontsize=8)
save(fig,"f02.png"); fig_add("f02.png")
# f03 pressure ratio sweep
fig,ax=plt.subplots(figsize=(8,3.8),dpi=200); ax2=ax.twinx()
ax.plot([p["r"] for p in sw_r],[p["F"] for p in sw_r],color=NAVY,lw=2.2,label="Thrust")
ax2.plot([p["r"] for p in sw_r],[p["SFC"] for p in sw_r],color=ORANGE,lw=2.2,ls="--")
ax.axvline(2.7,color=GREY,ls=":",lw=1); ax.text(2.75,64,"published r = 2.7",fontsize=8,color=GREY)
ax.set_xlabel("Overall pressure ratio"); ax.set_ylabel("Thrust (N)",color=NAVY); ax2.set_ylabel("SFC (kg/(daN·h))",color=ORANGE)
ax.set_title("Published engine: thrust and SFC against pressure ratio (1100 K)",fontweight="bold",fontsize=10,loc="left",color=INK); sp(ax)
save(fig,"f03.png"); fig_add("f03.png")
# f04 turbine temperature sweep
fig,ax=plt.subplots(figsize=(8,3.8),dpi=200); ax2=ax.twinx()
ax.plot([p["T"] for p in sw_T],[p["F"] for p in sw_T],color=NAVY,lw=2.2)
ax2.plot([p["T"] for p in sw_T],[p["SFC"] for p in sw_T],color=ORANGE,lw=2.2,ls="--")
ax.axvline(1100,color=GREY,ls=":",lw=1); ax.text(1105,66,"published 1100 K",fontsize=8,color=GREY)
ax.set_xlabel("Turbine entry temperature (K)"); ax.set_ylabel("Thrust (N)",color=NAVY); ax2.set_ylabel("SFC (kg/(daN·h))",color=ORANGE)
ax.set_title("Published engine: turbine entry temperature (r = 2.7)",fontweight="bold",fontsize=10,loc="left",color=INK); sp(ax)
save(fig,"f04.png"); fig_add("f04.png")
# f05 baseline sweep
fig,ax=plt.subplots(figsize=(8,3.6),dpi=200)
ax.plot([p["r"] for p in sw_b],[p["F"]/1000 for p in sw_b],color=NAVY,lw=2.2)
ax.plot(pkb["r"],pkb["F"]/1000,"o",color=ORANGE); ax.annotate(f"peak {pkb['F']/1000:.2f} kN at r = {pkb['r']:g}",(pkb["r"],pkb["F"]/1000),xytext=(8,6),textcoords="offset points",fontsize=9)
ax.set_xlabel("Overall pressure ratio"); ax.set_ylabel("Thrust at 20 kg/s (kN)")
ax.set_title("Baseline case (1500 K): thrust against pressure ratio",fontweight="bold",fontsize=10,loc="left",color=INK); sp(ax)
save(fig,"f05.png"); fig_add("f05.png")
# f06 contours
Rg=np.linspace(2.0,4.0,33); Tg=np.linspace(1000,1300,25)
F=np.zeros((25,33)); SF=np.zeros_like(F)
for i,T in enumerate(Tg):
    for j,r in enumerate(Rg):
        x=ev.cycle(r,**AMB,s=dict(PUB,Tt3=float(T))); F[i,j]=x["F"]*1000; SF[i,j]=x["TSFC"]*10
fig,(a,b)=plt.subplots(1,2,figsize=(9,3.8),dpi=200)
cf=a.contourf(Rg,Tg,F,levels=14,cmap="Blues"); cs=a.contour(Rg,Tg,F,levels=cf.levels[::2],colors="#1F2D3D",linewidths=0.6); a.clabel(cs,fmt="%.0f N",fontsize=7)
a.plot(2.7,1100,"o",color=ORANGE,ms=7); a.set_title("Thrust (N)",fontweight="bold",fontsize=10,loc="left"); a.set_xlabel("Pressure ratio"); a.set_ylabel("Turbine entry temperature (K)"); fig.colorbar(cf,ax=a,fraction=0.046,pad=0.03)
cf2=b.contourf(Rg,Tg,SF,levels=14,cmap="Oranges"); cs2=b.contour(Rg,Tg,SF,levels=cf2.levels[::2],colors="#4A2A12",linewidths=0.6); b.clabel(cs2,fmt="%.2f",fontsize=7)
b.plot(2.7,1100,"o",color=NAVY,ms=7); b.set_title("SFC (kg/(daN·h))",fontweight="bold",fontsize=10,loc="left"); b.set_xlabel("Pressure ratio"); fig.colorbar(cf2,ax=b,fraction=0.046,pad=0.03)
save(fig,"f06.png"); fig_add("f06.png")
# f07 validation
items=[("Net thrust (N)",74.0,c["model_F"],"{:.2f}"),("SFC (kg/(daN·h))",1.45,c["model_SFC"],"{:.3f}"),("Exhaust temperature (K)",998.0,c["model_T"],"{:.1f}")]
fig,axs=plt.subplots(1,3,figsize=(9,3.2),dpi=200)
for ax,(lbl,pub,mod,fm) in zip(axs,items):
    ax.bar([0,1],[pub,mod],color=[STEEL,NAVY],width=0.6); ax.set_xticks([0,1]); ax.set_xticklabels(["Published","Model"],fontsize=9)
    top=max(pub,mod); ax.set_ylim(0,top*1.2)
    for x_,y_ in ((0,pub),(1,mod)): ax.text(x_,y_+top*0.02,fm.format(y_),ha="center",fontsize=8.5)
    ax.set_title(lbl,fontsize=9,fontweight="bold",loc="left"); ax.grid(axis="y",alpha=.2); sp(ax)
save(fig,"f07.png"); fig_add("f07.png")
# f08 budget
b_=sorted(A["budget"],key=lambda b:b["dF_N"])
fig,ax=plt.subplots(figsize=(8,4.2),dpi=200)
ax.barh([b["label"] for b in b_],[b["dF_N"] for b in b_],color=NAVY)
for i,b in enumerate(b_): ax.text(b["dF_N"]+0.03,i,f"±{b['dF_N']:.2f} N",va="center",fontsize=8.5)
ax.set_xlabel("Thrust effect (N), one input at a time"); ax.tick_params(axis="y",labelsize=8.5)
ax.set_title(f"Error budget (combined ±{A['rss_F']:.2f} N)",fontweight="bold",fontsize=10,loc="left",color=INK); sp(ax)
save(fig,"f08.png"); fig_add("f08.png")
# f09 variance share
sq=[b["dF_N"]**2 for b in A["budget"]]; tot=sum(sq); order=np.argsort(sq)
fig,ax=plt.subplots(figsize=(7,4),dpi=200)
ax.barh([A["budget"][i]["label"].split(" (")[0] for i in order],[100*sq[i]/tot for i in order],color=ORANGE)
for k,i in enumerate(order): ax.text(100*sq[i]/tot+0.4,k,f"{100*sq[i]/tot:.1f} %",va="center",fontsize=8.5)
ax.set_xlabel("Share of total variance (%)"); ax.tick_params(axis="y",labelsize=8.5)
ax.set_title("Which input matters most",fontweight="bold",fontsize=10,loc="left",color=INK); sp(ax)
save(fig,"f09.png"); fig_add("f09.png")
# f10 waterfall
fig,ax=plt.subplots(figsize=(9,4),dpi=200)
Fid=WF["F_id"]; run=Fid; labs=["Ideal"]; ax.bar(0,Fid,color=GREY,width=0.6); ax.text(0,Fid+1,f"{Fid:.2f}",ha="center",fontsize=8.5)
short={"Compressor efficiency":"Compressor","Turbine efficiency":"Turbine","Combustor pressure loss":"Comb. loss","Nozzle coefficient":"Nozzle","Mechanical efficiency":"Mechanical","Inlet recovery":"Inlet","Combustion efficiency":"Comb. eff."}
for i,(lab,d) in enumerate(WF["deltas"]):
    ax.bar(i+1,abs(d),bottom=min(run,run+d),color=ORANGE if d<0 else BLUE,width=0.6); ax.text(i+1,max(run,run+d)+0.8,f"{d:+.2f}",ha="center",fontsize=8); run+=d; labs.append(short.get(lab,lab))
ax.bar(len(WF["deltas"])+1,WF["F_final"],color=NAVY,width=0.6); ax.text(len(WF["deltas"])+1,WF["F_final"]+1,f"{WF['F_final']:.2f}",ha="center",fontsize=8.5)
labs.append("Real"); ax.set_xticks(range(len(labs))); ax.set_xticklabels(labs,fontsize=8,rotation=25,ha="right"); ax.set_ylabel("Net thrust (N)"); ax.set_ylim(0,110)
ax.set_title("Thrust waterfall: each loss added in turn",fontweight="bold",fontsize=10,loc="left",color=INK); sp(ax)
save(fig,"f10.png"); fig_add("f10.png")
# f11 areas
ar=[st[k]["A"]*1e4 for k in ks]
fig,ax=plt.subplots(figsize=(8,3.4),dpi=200)
ax.bar(["2 inlet","C exit","3 turbine in","4 turbine out","e nozzle"],ar,color=[NAVY,BLUE,ORANGE,AMBER,STEEL],width=0.55)
for i,v in enumerate(ar): ax.text(i,v+0.25,f"{v:.2f}",ha="center",fontsize=9)
ax.set_ylabel("Flow area (cm²)"); ax.set_ylim(0,max(ar)*1.2); ax.set_title("Flow area at each station (continuity)",fontweight="bold",fontsize=10,loc="left",color=INK); sp(ax)
save(fig,"f11.png"); fig_add("f11.png")
# f12 gas path
o=GEO.profile_outer(); h=GEO.profile_hub(); Lay=G["layout"]
fig,ax=plt.subplots(figsize=(9,3.6),dpi=200)
ax.fill_between(o[:,0],o[:,1],-o[:,1],color="#E8EEF5"); ax.fill_between(h[:,0],h[:,1],-h[:,1],color="white")
for p_ in (o,h): ax.plot(p_[:,0],p_[:,1],color=NAVY,lw=1.5); ax.plot(p_[:,0],-p_[:,1],color=NAVY,lw=1.5)
for name,(a_,b2) in Lay.items():
    ax.axvline(a_,color=GREY,lw=0.6,ls=":"); ax.text((a_+b2)/2,-30,f"{name}\n{b2-a_:.0f} mm",ha="center",va="top",fontsize=8)
ax.set_xlabel("Axial position (mm)"); ax.set_ylabel("Radius (mm)"); ax.set_aspect("equal"); ax.set_ylim(-42,42)
ax.set_title(f"Gas path (overall length {L_total:.1f} mm)",fontweight="bold",fontsize=10,loc="left",color=INK); sp(ax)
save(fig,"f12.png"); fig_add("f12.png")
# f13 combustor
rho_mean=0.5*(st["C"]["rho"]+st["3"]["rho"]); rhoC=st["C"]["rho"]; mdot=Z["mdot_air"]; V=np.linspace(15,30,40)
fig,ax=plt.subplots(figsize=(8,3.6),dpi=200)
for tau,col in zip([2,4,6,10],[STEEL,BLUE,NAVY,ORANGE]):
    ax.plot(V,(mdot*tau/1000/rho_mean)/(mdot/(rhoC*V))*1000,color=col,lw=2,label=f"{tau} ms")
ax.axvline(25,color=GREY,ls=":",lw=1); ax.text(25.3,300,f"chosen 25 m/s, 4 ms\n= {comb['length_m']*1000:.1f} mm",fontsize=8)
ax.set_xlabel("Reference velocity (m/s)"); ax.set_ylabel("Combustor length (mm)"); ax.legend(frameon=False,fontsize=8.5,title="residence time",title_fontsize=8.5)
ax.set_title("Combustor length against design choices",fontweight="bold",fontsize=10,loc="left",color=INK); sp(ax)
save(fig,"f13.png"); fig_add("f13.png")
# f14 continuity
mf=[st[k]["rho"]*st[k]["V"]*st[k]["A"] for k in ks]
fig,ax=plt.subplots(figsize=(8,3.4),dpi=200)
ax.bar(ks,mf,color=[NAVY,BLUE,ORANGE,AMBER,STEEL],width=0.55)
ax.axhline(Z["mdot_air"],color=GREY,ls="--",lw=1); ax.axhline(Z["mdot_gas"],color=GREY,ls=":",lw=1)
for i,v in enumerate(mf): ax.text(i,v+0.0003,f"{v:.4f}",ha="center",fontsize=8)
ax.set_ylim(0.150,0.162); ax.set_ylabel("ρ × V × A (kg/s)"); ax.set_title("Mass flow check at each station",fontweight="bold",fontsize=10,loc="left",color=INK); sp(ax)
save(fig,"f14.png"); fig_add("f14.png")
# f15 timeline
weeks=[("Week 1","Planning and research",(0,7),NAVY),("Week 2","Cycle and thrust",(7,14),BLUE),("Week 3","Sizing and validation",(14,21),ORANGE),("Week 4","Final dossier",(21,28),AMBER)]
fig,ax=plt.subplots(figsize=(9,2.6),dpi=200)
for i,(w,lab,(a_,b2),col) in enumerate(weeks):
    ax.barh(i,b2-a_,left=a_,color=col,height=0.55); ax.text(b2+0.4,i,f"{w}: {lab}",va="center",color=INK,fontsize=9,fontweight="bold")
ax.set_yticks([]); ax.invert_yaxis(); ax.set_xlim(0,40); ax.set_xticks([0,7,14,21,28]); ax.set_xticklabels(["26 Nov","3 Dec","10 Dec","17 Dec","24 Dec"],fontsize=8.5)
ax.set_title("Internship timeline (26 Nov to 24 Dec 2026)",fontweight="bold",fontsize=10,loc="left",color=INK); sp(ax)
save(fig,"f15.png"); fig_add("f15.png")
print("figures:", len(FIGS))
