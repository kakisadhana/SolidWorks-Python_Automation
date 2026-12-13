import win32com.client

Sadhana = win32com.client.Dispatch("SldWorks.Application")
model = Sadhana.ActiveDoc

# select the front ring face (x = 0.0375 avoids the hole)
model.ClearSelection2(True)
model.Extension.SelectByRay(0.0375, 0, 0.1, 0, 0, -1, 0.001, 2, False, 0, 0)

# 2 mm x 45 degree chamfer
chamfer = model.FeatureManager.InsertFeatureChamfer(
    4, 1, 0.002, 0.785398, 0, 0, 0, 0)

if chamfer is None:
    print("Chamfer failed.")
else:
    print("Chamfer created successfully!")