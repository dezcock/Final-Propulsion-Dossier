"""Rebuild the Week 4 package in order, then remove the temporary PNG files.
Run from the package folder:  python run_week4.py   (needs numpy, matplotlib, python-docx)"""
import subprocess, sys, os, glob
here=os.path.dirname(os.path.abspath(__file__))
steps=["sizing.py","geometry.py","analysis.py","w3figs2.py","w4_engine2d.py","w4_build.py","w4_docs.py","w4_preview.py"]
for s in steps:
    print("running", s); r=subprocess.run([sys.executable, os.path.join(here,s)], cwd=here)
    if r.returncode!=0: print("FAILED at", s); sys.exit(r.returncode)
for f in glob.glob(os.path.join(here,"*.png")): os.remove(f)
print("done. Dossier: Week4_Final_Propulsion_Dossier.docx | Preview: week4_preview.html | Software: week3.html")
