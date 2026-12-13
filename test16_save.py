import os
import win32com.client

Sadhana = win32com.client.Dispatch("SldWorks.Application")
model = Sadhana.ActiveDoc

# save in the same folder as this script
folder = os.path.dirname(os.path.abspath(__file__))

part_path = os.path.join(folder, "my_part.SLDPRT")
step_path = os.path.join(folder, "my_part.STEP")

result1 = model.SaveAs3(part_path, 0, 1)
result2 = model.SaveAs3(step_path, 0, 1)

if result1 == 0 and result2 == 0:
    print("Saved successfully in", folder)
else:
    print("Save problem. Error codes:", result1, result2)