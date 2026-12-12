import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch
import numpy as np, os
plt.rcParams.update({"font.family":"DejaVu Sans","font.size":7.5,"axes.linewidth":0.7})
fig=plt.figure(figsize=(7.6,2.6),dpi=300)
gs=fig.add_gridspec(1,3,width_ratios=[1.0,1.45,1.15],wspace=0.38)
# A flow
ax=fig.add_subplot(gs[0]); ax.set_xlim(0,10); ax.set_ylim(0,10); ax.axis("off")
ax.set_title("A  Proposed blinded RCT",loc="left",fontsize=8.5,fontweight="bold")
boxes=[(5,9.0,"Screen + consent\nBaseline PCL-5 / SUDs"),(5,7.15,"Adaptation PSG night\n+ trauma-cue recording"),
(5,5.3,"Randomise 1:1\n(stratified, concealed)"),(2.55,3.15,"Active SES\nin N3,\nuncapped dose"),(7.45,3.15,"Sham control\nmatched sound\nin N2 / yoked"),
(5,1.05,"Blinded follow-up\n1 wk · 1 mo · 3 mo")]
for x,y,t in boxes:
    w=4.3 if y not in (3.15,) else 4.1
    ax.add_patch(FancyBboxPatch((x-w/2,y-0.72),w,1.44,boxstyle="round,pad=0.06,rounding_size=0.18",fc="#eef3f8",ec="#33526e",lw=0.8))
    ax.text(x,y,t,ha="center",va="center",fontsize=6.8,linespacing=1.25)
for (x1,y1,x2,y2) in [(5,8.28,5,7.9),(5,6.43,5,6.05),(4.2,4.58,2.7,3.9),(5.8,4.58,7.3,3.9),(2.7,2.43,4.2,1.8),(7.3,2.43,5.8,1.8)]:
    ax.annotate("",xy=(x2,y2),xytext=(x1,y1),arrowprops=dict(arrowstyle="->",lw=0.8,color="#33526e"))
# B hypnogram schematic
ax=fig.add_subplot(gs[1])
ax.set_title("B  N3 targeting (schematic)",loc="left",fontsize=8.5,fontweight="bold")
# stage y: Wake4 REM3 N1 2.4 N2 1.6 N3 0.6 ; segments hours
segs=[(0,0.3,4),(0.3,0.6,2.4),(0.6,1.1,1.6),(1.1,2.2,0.6),(2.2,2.6,1.6),(2.6,3.0,3),(3.0,3.4,1.6),(3.4,4.3,0.6),(4.3,4.8,1.6),(4.8,5.3,3),(5.3,5.8,1.6),(5.8,6.4,0.6),(6.4,7.0,1.6),(7.0,7.6,3),(7.6,8.0,4)]
for a,b,y in segs:
    if y==0.6: ax.axvspan(a,b,color="#bcd3e8",alpha=0.65,zorder=0)
    ax.plot([a,b],[y,y],color="#1f3a52",lw=1.4)
for (a,b,y),(c,d,y2) in zip(segs,segs[1:]): ax.plot([b,b],[y,y2],color="#1f3a52",lw=0.9)
rng=np.random.default_rng(7)
for a,b,y in segs:
    if y==0.6:
        xs=np.sort(rng.uniform(a+0.04,b-0.04,26))
        ax.plot(xs,[0.18]*len(xs),"|",color="#c0392b",ms=7,mew=1.1)
ax.set_xlim(0,8); ax.set_ylim(-0.15,4.45); ax.set_xticks(range(0,9,2)); ax.set_xlabel("Hours from lights-out",fontsize=7)
ax.set_yticks([0.6,1.6,2.4,3,4]); ax.set_yticklabels(["N3","N2","N1","REM","Wake"],fontsize=7)
ax.tick_params(labelsize=7); ax.spines[["top","right"]].set_visible(False); ax.grid(axis="x",alpha=0.18)
ax.text(1.65,3.85,"shaded = N3",ha="center",fontsize=6.8,color="#33526e")
ax.text(1.65,0.18,"",ha="center")
ax.plot([],[],"|",color="#c0392b",ms=8,label="sound epochs")
ax.legend(loc="upper right",fontsize=6.5,frameon=False,handlelength=0.8)
# C outcomes reference
gsc=gs[2].subgridspec(1,2,wspace=0.55)
for i,(title,a,b,ylab) in enumerate([("SUDs (%)",15.5,-50.0,""),("PCL-5 (pts)",0.5,-13.5,"")]):
    ax=fig.add_subplot(gsc[i])
    if i==0: ax.text(-0.15,1.14,"C  Feasibility reference",transform=ax.transAxes,ha="left",fontsize=8.5,fontweight="bold")
    vals=[a,b]; cols=["#9db3c6","#1f6f5b"]
    ax.bar([0,1],vals,color=cols,width=0.62,edgecolor="white")
    ax.axhline(0,color="black",lw=0.8)
    for x,v in enumerate(vals):
        ax.text(x,v+(2.2 if v>=0 else -4.2),f"{v:+.1f}",ha="center",fontsize=7,fontweight="bold")
    ax.set_xticks([0,1]); ax.set_xticklabels(["A","B"],fontsize=6.5)
    ax.set_ylabel(ylab,fontsize=7); ax.text(0.5,1.02,title,transform=ax.transAxes,ha="center",fontsize=7.4)
    ax.tick_params(labelsize=7); ax.spines[["top","right"]].set_visible(False); ax.grid(axis="y",alpha=0.18)
    ax.set_ylim(min(vals)*1.35-4,max(vals)*1.6+8)
out=os.path.expanduser("~/workspace/your_files/kobe-assignment-report/.src/media/figure1.png")
os.makedirs(os.path.dirname(out),exist_ok=True)
fig.savefig(out,bbox_inches="tight",facecolor="white")
print(out)
