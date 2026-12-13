import win32com.client
import pythoncom

Sadhana = win32com.client.Dispatch("SldWorks.Application")
model = Sadhana.ActiveDoc
nothing = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)

model.ClearSelection2(True)
found = model.Extension.SelectByID2(
    "Flat-Pattern1", "BODYFEATURE", 0, 0, 0, False, 0, nothing, 0)

if found:
    model._FlagAsMethod("EditUnsuppress2")
    model.EditUnsuppress2()
    print("Flattened!")
else:
    print("Flat-Pattern1 not found. Check its name in the left panel.")