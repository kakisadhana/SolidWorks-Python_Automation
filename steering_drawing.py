import os
import win32com.client

sw = win32com.client.Dispatch("SldWorks.Application")
folder = os.path.dirname(os.path.abspath(__file__))
asm_path = os.path.join(folder, "steering_assembly.SLDASM")
template = r"C:\ProgramData\SolidWorks\SOLIDWORKS 2021\templates\Drawing.drwdot"

# 12 = custom sheet size; 0.42 x 0.297 m = A3
sw.NewDocument(template, 12, 0.42, 0.297)
drw = sw.ActiveDoc

# front, top and side views (first angle, as used in India)ss
ok = drw.Create1stAngleViews2(asm_path)
# 3D view
iso = drw.CreateDrawViewFromModelView3(asm_path, "*Isometric", 0.32, 0.08, 0)

print("Standard views:", ok)
print("Isometric view:", iso is not None)

drw.ForceRebuild3(False)
drw.SaveAs3(os.path.join(folder, "steering_drawing.SLDDRW"), 0, 1)
drw.SaveAs3(os.path.join(folder, "steering_drawing.PDF"), 0, 1)
print("Drawing saved!")