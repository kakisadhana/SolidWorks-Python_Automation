import win32com.client
import pythoncom

Sadhana = win32com.client.Dispatch("SldWorks.Application")
Sadhana.Visible = True

template = r"C:\ProgramData\SolidWorks\SOLIDWORKS 2021\templates\Part.prtdot"
part = Sadhana.NewDocument(template, 0, 0, 0)
model = Sadhana.ActiveDoc

nothing = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)
model.Extension.SelectByID2("Front Plane", "PLANE", 0, 0, 0, False, 0, nothing, 0)

# make a solid block: 100 x 50 x 30 mm
model.SketchManager.InsertSketch(True)
model.SketchManager.CreateCornerRectangle(0, 0, 0, 0.1, 0.05, 0)
model.SketchManager.InsertSketch(True)
model.FeatureManager.FeatureExtrusion2(
    True, False, False, 0, 0, 0.03, 0,
    False, False, False, False, 0, 0,
    False, False, False, False,
    True, True, True, 0, 0, False)

# select the front face and shell it
model.ClearSelection2(True)
model.Extension.SelectByRay(0.05, 0.025, 0.1, 0, 0, -1, 0.001, 2, False, 0, 0)
model.InsertFeatureShell(0.002, False)

print("Shell code finished. Check SolidWorks.")