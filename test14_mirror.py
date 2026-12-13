import win32com.client
import pythoncom

Sadhana = win32com.client.Dispatch("SldWorks.Application")
Sadhana.Visible = True

template = r"C:\ProgramData\SolidWorks\SOLIDWORKS 2021\templates\Part.prtdot"
part = Sadhana.NewDocument(template, 0, 0, 0)
model = Sadhana.ActiveDoc
nothing = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)

# plate: 100 x 50 x 10 mm, centred on the origin
model.Extension.SelectByID2("Front Plane", "PLANE", 0, 0, 0, False, 0, nothing, 0)
model.SketchManager.InsertSketch(True)
model.SketchManager.CreateCornerRectangle(-0.05, -0.025, 0, 0.05, 0.025, 0)
model.SketchManager.InsertSketch(True)
model.FeatureManager.FeatureExtrusion2(
    True, False, False, 0, 0, 0.01, 0,
    False, False, False, False, 0, 0,
    False, False, False, False,
    True, True, True, 0, 0, False)

# one hole on the right side (radius 8 mm)
model.ClearSelection2(True)
model.Extension.SelectByRay(0, 0, 0.1, 0, 0, -1, 0.001, 2, False, 0, 0)
model.SketchManager.InsertSketch(True)
model.SketchManager.CreateCircle(0.03, 0, 0, 0.038, 0, 0)
model.SketchManager.InsertSketch(True)
cut = model.FeatureManager.FeatureCut4(
    True, False, False, 1, 0, 0.01, 0.01,
    False, False, False, False, 0, 0,
    False, False, False, False,
    False, True, True, True, True, False,
    0, 0, False, False)

# mirror the hole about the Right Plane
model.ClearSelection2(True)
cut.Select2(False, 1)
model.Extension.SelectByID2("Right Plane", "PLANE", 0, 0, 0, True, 2, nothing, 0)
model.FeatureManager.InsertMirrorFeature2(False, False, False, False, 0)

print("Mirror code finished. Check SolidWorks.")