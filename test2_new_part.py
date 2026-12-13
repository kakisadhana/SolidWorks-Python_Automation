import win32com.client

swApp = win32com.client.Dispatch("SldWorks.Application")
swApp.Visible = True

template = r"C:\ProgramData\SolidWorks\SOLIDWORKS 2021\templates\Part.prtdot"
part = swApp.NewDocument(template, 0, 0, 0)

if part is None:
    print("Part not created. Check the template path.")
else:
    print("Created a new part successfully!")