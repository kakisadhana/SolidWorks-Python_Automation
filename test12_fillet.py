import win32com.client
import pythoncom

Sadhana = win32com.client.Dispatch("SldWorks.Application")
model = Sadhana.ActiveDoc

# select the top ring face, shooting downwards
model.ClearSelection2(True)
model.Extension.SelectByRay(0.03, 0.1, 0, 0, -1, 0, 0.001, 2, False, 1, 0)

E = pythoncom.Empty   # for the unused lists
fillet = model.FeatureManager.FeatureFillet3(
    195, 0.003, 0.003, 0, 0, 0, 0,
    E, E, E, E, E, E, E)

if fillet is None:
    print("Fillet failed.")
else:
    print("Fillet created successfully!")