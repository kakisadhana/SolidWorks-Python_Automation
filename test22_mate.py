import win32com.client
import pythoncom

Sadhana = win32com.client.Dispatch("SldWorks.Application")
assembly = Sadhana.ActiveDoc
assembly.ClearSelection2(True)

# face 1: hole wall (laser starts inside the hole)
a = assembly.Extension.SelectByRay(0, 0, 0.001, 1, 0, 0, 0.001, 2, False, 1, 0)
# face 2: pin surface (laser comes from the right)
b = assembly.Extension.SelectByRay(0.15, 0, 0.001, -1, 0, 0, 0.001, 2, True, 1, 0)
print("Selected:", a, b)

error = win32com.client.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
mate = assembly.AddMate5(
    1, 2, False,          # 1 = concentric, 2 = closest alignment
    0, 0, 0, 0, 0,
    0, 0, 0,
    False, False, 0, error)

assembly.ForceRebuild3(False)

if mate is None:
    print("Mate failed. Error code:", error.value)
else:
    print("Concentric mate added!")