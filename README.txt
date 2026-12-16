WEEK 4 PACKAGE: FINAL PROPULSION DOSSIER
========================================

FILES
  Week4_Final_Propulsion_Dossier.docx   The dossier (Word): executive summary, Weeks 1 to 3,
                                        verification, conclusions, recommendations, limitations.
                                        Fifteen figures, each with what it shows and how it was made.
  week4_preview.html                    Open in any browser. Presentation tab: eleven slides with
                                        speaker notes (arrow keys move between slides). Dossier
                                        preview tab: the dossier sections and figures.
  week3.html                            Software from Week 3: graphs, 3D model, checks, downloads.
  cad/                                  3D model (OBJ, MTL, STL) and a FreeCAD macro for STEP.
  data/                                 Numbers behind the results (CSV and JSON).
  sizing.py, geometry.py, analysis.py   Week 3 calculations used by the dossier.
  w3figs2.py                            Makes the waterfall data used by the dossier.
  w4_build.py                           Checks the numbers and makes the Week 4 figures.
  w4_docs.py                            Writes the dossier.
  w4_preview.py                         Writes week4_preview.html.
  run_week4.py, run_week4.bat           Rebuild everything in order.

HOW TO OPEN
  Double-click run_week4.bat (Windows). It checks for Python, installs any missing libraries
  (numpy, matplotlib, python-docx), rebuilds the package, and opens the preview, the software
  and the dossier.
  Without the launcher: open week4_preview.html or week3.html directly in a browser.

HOW TO REBUILD
  python run_week4.py      (from this folder)

SOFTWARE TO OPEN THE 3D MODEL (all free)
  FreeCAD 0.21 or later (freecad.org): opens OBJ and STL; run cad/build_gas_path.FCMacro for STEP.
  MeshLab, Blender, Windows 3D Viewer: open OBJ and STL.
  The FreeCAD macro has not been run in FreeCAD in the environment where this package was built.
