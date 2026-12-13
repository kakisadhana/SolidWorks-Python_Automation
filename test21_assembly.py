import os
import win32com.client

Sadhana = win32com.client.Dispatch("SldWorks.Application")
Sadhana.Visible = True

folder = os.path.dirname(os.path.abspath(__file__))
template = r"C:\ProgramData\SolidWorks\SOLIDWORKS 2021\templates\Assembly.asmdot"

Sadhana.NewDocument(template, 0, 0, 0)
assembly = Sadhana.ActiveDoc

plate_path = os.path.join(folder, "plate.SLDPRT")
pin_path = os.path.join(folder, "pin.SLDPRT")

# the last three numbers are the position (x, y, z)
plate = assembly.AddComponent5(plate_path, 0, "", False, "", 0, 0, 0)
pin = assembly.AddComponent5(pin_path, 0, "", False, "", 0.1, 0, 0)

if plate is None or pin is None:
    print("A part was not inserted.")
else:
    assembly.SaveAs3(os.path.join(folder, "my_assembly.SLDASM"), 0, 1)
    print("Assembly created and saved!")