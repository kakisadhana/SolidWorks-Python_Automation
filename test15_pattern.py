import win32com.client
import pythoncom

Sadhana = win32com.client.Dispatch("SldWorks.Application")
Sadhana.Visible = True

template = r"C:\ProgramData\SolidWorks\SOLIDWORKS 2021\templates\Part.prtdot"
part = Sadhana.NewDocument(template, 0, 0, 0)
model = Sadhana.ActiveDoc
nothing = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)

# plate: 100 x 50 x 10 mm
model.Extension.SelectByID2("Front Plane", "PLANE", 0, 0, 0, False, 0, nothing, 0)
model.SketchManager.InsertSketch(True)
model.SketchManager.CreateCornerRectangle(-0.05, -0.025, 0, 0.05, 0.025, 0)
model.SketchManager.InsertSketch(True)
model.FeatureManager.FeatureExtrusion2(
    True, False, False, 0, 0, 0.01, 0,
    False, False, False, False, 0, 0,
    False, False, False, False,
    True, True, True, 0, 0, False)

# first hole on the left (radius 6 mm)
model.ClearSelection2(True)
model.Extension.SelectByRay(0, 0, 0.1, 0, 0, -1, 0.001, 2, False, 0, 0)
model.SketchManager.InsertSketch(True)
model.SketchManager.CreateCircle(-0.035, 0, 0, -0.029, 0, 0)
model.SketchManager.InsertSketch(True)
cut = model.FeatureManager.FeatureCut4(
    True, False, False, 1, 0, 0.01, 0.01,
    False, False, False, False, 0, 0,
    False, False, False, False,
    False, True, True, True, True, False,
    0, 0, False, False)

# feature = mark 4, direction edge = mark 1
model.ClearSelection2(True)
cut.Select2(False, 4)
model.Extension.SelectByID2("", "EDGE", 0, -0.025, 0.01, True, 1, nothing, 0)

# 4 holes, 23 mm apart
pattern = model.FeatureManager.FeatureLinearPattern4(
    3, 0.03, 1, 0, False, False, "", "", False, False,
    False, False, False, False, False, False, False, False, 0, 0)

if pattern is None:
    print("Pattern failed.")
else:
    print("Pattern created successfully!")