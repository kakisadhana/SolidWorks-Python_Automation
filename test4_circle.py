import win32com.client
import pythoncom

Sadhana = win32com.client.Dispatch("SldWorks.Application")
Sadhana.Visible = True

template = r"C:\ProgramData\SolidWorks\SOLIDWORKS 2021\templates\Part.prtdot"
part = Sadhana.NewDocument(template, 0, 0, 0)
model = Sadhana.ActiveDoc

# select Front Plane
nothing = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)
model.Extension.SelectByID2("Front Plane", "PLANE", 0, 0, 0, False, 0, nothing, 0)

model.SketchManager.InsertSketch(True)
model.SketchManager.CreateCircle(0, 0, 0, 0.1, 0, 0)
model.SketchManager.InsertSketch(True)

print("Circle drawn successfully!")