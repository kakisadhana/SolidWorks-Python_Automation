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
model.SketchManager.CreateLine(0, 0.03, 0, 0, 0, 0)        # left wall
model.SketchManager.CreateLine(0, 0, 0, 0.05, 0, 0)        # base
model.SketchManager.CreateLine(0.05, 0, 0, 0.05, 0.02, 0)  # new wall

fm = model.FeatureManager
fm._FlagAsMethod("CreateCustomBendAllowance")
allowance = fm.CreateCustomBendAllowance()
allowance.KFactor = 0.5

flange = fm.InsertSheetMetalBaseFlange2(
    0.002, False, 0.003, 0.04, 0.01, False, 0, 0, 1,
    allowance, False, 0, 0.0001, 0.0001, 0.5,
    True, False, True, True)

if flange is None:
    print("U channel failed.")
else:
    print("U channel created successfully!")