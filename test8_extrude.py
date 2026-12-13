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
model.SketchManager.CreateCircle(0, 0, 0, 0.05, 0, 0)
model.SketchManager.InsertSketch(True)

feature = model.FeatureManager.FeatureExtrusion2(
    True, False, False,
    0, 0,
    0.05, 0,          # 0.05 = extrude depth
    False, False, False, False,
    0, 0,
    False, False, False, False,
    True, True, True,
    0, 0, False
)

if feature is None:
    print("Extrude failed.")
else:
    print("Cylinder created successfully!")