import tkinter as tk
from tkinter import messagebox
import win32com.client
import pythoncom
from win32com.client import VARIANT

TEMPLATE = r"C:\ProgramData\SolidWorks\SOLIDWORKS 2021\templates\Part.prtdot"


def create_part():
    try:
        # 1. Read the three numbers from the boxes (in mm)
        length = float(box_length.get()) / 1000   # API uses metres
        width = float(box_width.get()) / 1000
        thickness = float(box_thick.get()) / 1000

        # 2. Connect to SolidWorks and make a new part
        sw = win32com.client.Dispatch("SldWorks.Application")
        sw.Visible = True
        model = sw.NewDocument(TEMPLATE, 0, 0, 0)

        # 3. Select the Front Plane and open a sketch
        model.Extension.SelectByID2(
            "Front Plane", "PLANE", 0, 0, 0, False, 0,
            VARIANT(pythoncom.VT_DISPATCH, None), 0)
        model.SketchManager.InsertSketch(True)

        # 4. Draw a rectangle centred on the origin
        model.SketchManager.CreateCenterRectangle(
            0, 0, 0, length / 2, width / 2, 0)
        model.SketchManager.InsertSketch(True)   # close the sketch

        # 5. Extrude it by the thickness
        model.FeatureManager.FeatureExtrusion2(
            True, False, False, 0, 0, thickness, 0,
            False, False, False, False, 0, 0,
            False, False, False, False,
            True, True, True, 0, 0, False)

        model.ViewZoomtofit2()
        status.config(text="Done: part created")

    except ValueError:
        messagebox.showerror("Error", "Please type numbers only in all 3 boxes.")
    except Exception as e:
        messagebox.showerror("Error", str(e))


# ---------- the window ----------
root = tk.Tk()
root.title("Part Creator")
root.geometry("300x230")

tk.Label(root, text="Length (mm)").pack(pady=(15, 0))
box_length = tk.Entry(root)
box_length.insert(0, "100")
box_length.pack()

tk.Label(root, text="Width (mm)").pack(pady=(10, 0))
box_width = tk.Entry(root)
box_width.insert(0, "50")
box_width.pack()

tk.Label(root, text="Thickness (mm)").pack(pady=(10, 0))
box_thick = tk.Entry(root)
box_thick.insert(0, "10")
box_thick.pack()

tk.Button(root, text="Create Part", command=create_part).pack(pady=15)
status = tk.Label(root, text="")
status.pack()

root.mainloop()