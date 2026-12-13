import win32com.client
import pythoncom

Sadhana = win32com.client.Dispatch("SldWorks.Application")
Sadhana.Visible = True

template = r"C:\ProgramData\SolidWorks\SOLIDWORKS 2021\templates\Part.prtdot"
part = Sadhana.NewDocument(template, 0, 0, 0)
model = Sadhana.ActiveDoc
nothing = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)

# Sketch 1 and Boss Extrude
model.Extension.SelectByID2("Front Plane", "PLANE", 0, 0, 0, False, 0, nothing, 0)
model.SketchManager.InsertSketch(True)
model.SketchManager.CreateCircle(0, 0, 0, 0.05, 0, 0)
model.SketchManager.InsertSketch(True)
model.FeatureManager.FeatureExtrusion2(
    True, False, False, 0, 0, 0.05, 0,
    False, False, False, False, 0, 0,
    False, False, False, False,
    True, True, True, 0, 0, False)

# Select front face (ray from outside, pointing to the part)
model.ClearSelection2(True)
model.Extension.SelectByRay(0, 0, 0.1, 0, 0, -1, 0.01, 2, False, 0, 0)

# Sketch 2
model.SketchManager.InsertSketch(True)
model.SketchManager.CreateCircle(0, 0, 0, 0.025, 0, 0)
model.SketchManager.InsertSketch(True)

# Extrude Cut (1 = Through All)
cut = model.FeatureManager.FeatureCut4(
    True, False, False, 1, 0, 0.05, 0.05,
    False, False, False, False,
    1.74532925199433E-02, 1.74532925199433E-02,
    False, False, False, False,
    False, True, True, True, True, False,
    0, 0, False, False)

if cut is None:
    print("Cut failed.")
else:
    print("Hollow cylinder created successfully!")