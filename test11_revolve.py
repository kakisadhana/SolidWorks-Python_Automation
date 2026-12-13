import math
import win32com.client
import pythoncom

Sadhana = win32com.client.Dispatch("SldWorks.Application")
Sadhana.Visible = True

template = r"C:\ProgramData\SolidWorks\SOLIDWORKS 2021\templates\Part.prtdot"
part = Sadhana.NewDocument(template, 0, 0, 0)
model = Sadhana.ActiveDoc

nothing = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)
model.Extension.SelectByID2("Front Plane", "PLANE", 0, 0, 0, False, 0, nothing, 0)

model.SketchManager.InsertSketch(True)
model.SketchManager.CreateCenterLine(0, 0, 0, 0, 0.05, 0)
model.SketchManager.CreateCornerRectangle(0.02, 0, 0, 0.04, 0.02, 0)
model.SketchManager.InsertSketch(True)

feature = model.FeatureManager.FeatureRevolve2(
    True, True, False, False, False, False,
    0, 0,
    2 * math.pi, 0,     # exactly 360 degrees
    False, False, 0, 0,
    0, 0, 0,
    True, True, True)

if feature is None:
    print("Revolve failed.")
else:
    print("Revolve created successfully!")