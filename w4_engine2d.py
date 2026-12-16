"""2D engine drawings from the same geometry as the 3D model: f16 cutaway, f17 station sections."""
import json, math, numpy as np, matplotlib
matplotlib.use("Agg"); import matplotlib.pyplot as plt
from matplotlib.patches import Polygon, Circle, Rectangle
import geometry as GEO
Z=json.load(open("sizing.json")); G=json.load(open("geometry.json")); geo=Z["geometry"]; st=Z["stations"]; comb=Z["combustor"]
NAVY="#1F4E79"; BLUE="#2E75B6"; ORANGE="#C55A11"; AMBER="#F4A259"; STEEL="#9DC3E6"; GREY="#7F7F7F"; INK="#1B1F24"
plt.rcParams.update({"font.family":"DejaVu Sans","font.size":10})
o=GEO.profile_outer(); h=GEO.profile_hub(); L=G["layout"]
# f16: cutaway with blade rows (half-section, top view), mm
fig,ax=plt.subplots(figsize=(10,4.0),dpi=200)
ax.fill_between(o[:,0],o[:,1],-o[:,1],color="#E8EEF5",zorder=0)
ax.fill_between(h[:,0],h[:,1],-h[:,1],color="white",zorder=1)
for p_ in (o,h):
    ax.plot(p_[:,0],p_[:,1],color=NAVY,lw=1.6,zorder=3); ax.plot(p_[:,0],-p_[:,1],color=NAVY,lw=1.6,zorder=3)
# combustor liner shading
xc=[L["combustor"][0],L["combustor"][1]]
ax.add_patch(Rectangle((xc[0],-2),xc[1]-xc[0],4,color=ORANGE,alpha=0.12,zorder=2))
for xr in [L["inlet"][1]+8+10*i for i in range(5)]:
    t=(xr-L["compressor"][0])/(L["compressor"][1]-L["compressor"][0]); rt=GEO.ease(GEO.profile_outer()[0,1],GEO.profile_outer()[0,1],0)
    rt=np.interp(xr,o[:,0],o[:,1]); rh=np.interp(xr,h[:,0],h[:,1])
    ax.plot([xr,xr],[rh,rt],color=BLUE,lw=1.2,zorder=4); ax.plot([xr,xr],[-rh,-rt],color=BLUE,lw=1.2,zorder=4)
for xr in [L["turbine"][0]+8+10*i for i in range(3)]:
    rt=np.interp(xr,o[:,0],o[:,1]); rh=np.interp(xr,h[:,0],h[:,1])
    ax.plot([xr,xr],[rh,rt],color=ORANGE,lw=1.4,zorder=4); ax.plot([xr,xr],[-rh,-rt],color=ORANGE,lw=1.4,zorder=4)
ax.text(np.mean(L["compressor"]),-33,"compressor (5 blade rows)",ha="center",fontsize=8,color=BLUE)
ax.text(np.mean(L["turbine"]),-33,"turbine (3 blade rows)",ha="center",fontsize=8,color=ORANGE)
ax.text(np.mean(L["combustor"]),-33,f"combustor {L['combustor'][1]-L['combustor'][0]:.0f} mm",ha="center",fontsize=8,color=INK)
for name,(a_,b_) in L.items(): ax.axvline(a_,color=GREY,lw=0.5,ls=":",zorder=0)
for lab,x_,y_ in [("0",0,22),("2",L["compressor"][0],22),("C",L["diffuser"][0],17),("3",L["turbine"][0],30),("4",L["nozzle"][0],28),("e",L["nozzle"][1],18)]:
    ax.text(x_,y_,lab,ha="center",fontsize=11,fontweight="bold",color=NAVY)
ax.set_xlabel("Axial position (mm)"); ax.set_ylabel("Radius (mm)"); ax.set_aspect("equal"); ax.set_ylim(-42,42)
ax.set_title("Engine cutaway (2D, to scale): casing, hub, blade rows and combustor",fontweight="bold",loc="left",color=INK)
for s in ("top","right"): ax.spines[s].set_visible(False)
fig.tight_layout(); fig.savefig("f16.png"); plt.close(fig)
# f17: station cross-sections to scale
fig,axs=plt.subplots(1,5,figsize=(11,3.2),dpi=200)
sec=[("2",geo["2"]["rt"],geo["2"]["rh"]),("C",geo["C"]["rt"],geo["C"]["rh"]),("3",geo["3"]["rt"],geo["3"]["rh"]),("4",geo["4"]["rt"],geo["4"]["rh"]),("e",geo["e"]["D_exit"]/2,0.0)]
for ax,(k,rt,rh) in zip(axs,sec):
    ax.set_aspect("equal"); ax.axis("off"); ax.set_xlim(-30,30); ax.set_ylim(-30,30)
    ax.add_patch(Circle((0,0),rt*1000,fc="#E8EEF5",ec=NAVY,lw=1.5))
    if rh>0: ax.add_patch(Circle((0,0),rh*1000,fc="white",ec=NAVY,lw=1.2))
    ax.set_title(f"Station {k}",fontsize=10,fontweight="bold",color=INK)
    lab=(f"tip Ø {2*rt*1000:.1f} mm\nhub Ø {2*rh*1000:.1f} mm\narea {math.pi*((rt*1000)**2-(rh*1000)**2)/100:.2f} cm²" if rh>0 else f"exit Ø {2*rt*1000:.1f} mm\narea {math.pi*(rt*1000)**2/100:.2f} cm²")
    ax.text(0,-29,lab,ha="center",va="top",fontsize=7.5,color=INK)
fig.suptitle("Flow annulus at each station, drawn to scale (mm)",fontsize=11,fontweight="bold",x=0.02,ha="left",color=INK)
fig.tight_layout(rect=(0,0,1,0.93)); fig.savefig("f17.png"); plt.close(fig)
print("f16, f17 written")
