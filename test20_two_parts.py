import os
import win32com.client
import pythoncom

Sadhana = win32com.client.Dispatch("SldWorks.Application")
Sadhana.Visible = True

template = r"C:\ProgramData\SolidWorks\SOLIDWORKS 2021\templates\Part.prtdot"
folder = os.path.dirname(os.path.abspath(__file__))
nothing = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)

def start_part():
    Sadhana.NewDocument(template, 0, 0, 0)
    model = Sadhana.ActiveDoc
    model.Extension.SelectByID2("Front Plane", "PLANE", 0, 0, 0, False, 0, nothing, 0)
    model.SketchManager.InsertSketch(True)
    return model

def extrude_and_save(model, depth, name):
    model.SketchManager.InsertSketch(True)
    model.FeatureManager.FeatureExtrusion2(
        True, False, False, 0, 0, depth, 0,
        False, False, False, False, 0, 0,
        False, False, False, False,
        True, True, True, 0, 0, False)
    model.SaveAs3(os.path.join(folder, name), 0, 1)
    print("Saved", name)

# Part 1: plate 100 x 50 x 10 with a hole (radius 8)
plate = start_part()
plate.SketchManager.CreateCornerRectangle(-0.05, -0.025, 0, 0.05, 0.025, 0)
plate.SketchManager.CreateCircle(0, 0, 0, 0.008, 0, 0)
extrude_and_save(plate, 0.01, "plate.SLDPRT")

# Part 2: pin (radius 7.9, length 30)
pin = start_part()
pin.SketchManager.CreateCircle(0, 0, 0, 0.0079, 0, 0)
extrude_and_save(pin, 0.03, "pin.SLDPRT")