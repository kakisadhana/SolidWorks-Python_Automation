import os, math
import win32com.client, pythoncom

sw = win32com.client.Dispatch("SldWorks.Application")
sw.Visible = True
base = r"C:\ProgramData\SolidWorks\SOLIDWORKS 2021\templates"
folder = os.path.dirname(os.path.abspath(__file__))
nothing = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)

def lines(s, pts):
    for (x1, y1), (x2, y2) in zip(pts, pts[1:] + pts[:1]):
        s.CreateLine(x1/1000, y1/1000, 0, x2/1000, y2/1000, 0)

def circle(s, r, x=0, y=0):
    s.CreateCircle(x/1000, y/1000, 0, (x+r)/1000, y/1000, 0)

def box(s, w, h):
    lines(s, [(-w/2, -h/2), (w/2, -h/2), (w/2, h/2), (-w/2, h/2)])

def part(name, plane, draw, depth):
    sw.NewDocument(base + r"\Part.prtdot", 0, 0, 0)
    m = sw.ActiveDoc
    m.Extension.SelectByID2(plane, "PLANE", 0, 0, 0, False, 0, nothing, 0)
    s = m.SketchManager
    s.InsertSketch(True)
    s.AddToDB = True
    draw(s)
    s.AddToDB = False
    s.InsertSketch(True)
    m.FeatureManager.FeatureExtrusion2(
        True, False, False, 0, 0, depth/1000, 0,
        False, False, False, False, 0, 0,
        False, False, False, False,
        True, True, True, 0, 0, False)
    path = os.path.join(folder, name + ".SLDPRT")
    m.SaveAs3(path, 0, 1)
    return path

p = 2 * math.pi
rack = [(-150, -18), (-150, -2.5)]
for i in range(20):
    c = -10*p + (i+0.5)*p
    rack += [(c-2.48, -2.5), (c-0.84, 2), (c+0.84, 2), (c+2.48, -2.5)]
rack += [(150, -2.5), (150, -18)]

pinion = []
for i in range(18):
    a = math.radians(i*20 - 90)
    for r, d in [(15.5, -0.13), (20, -0.038), (20, 0.038), (15.5, 0.13)]:
        pinion.append((r*math.cos(a+d), r*math.sin(a+d)))

front, side = "Front Plane", "Right Plane"
R = part("st_rack", front, lambda s: lines(s, rack), 15)
P = part("st_pinion", front, lambda s: (lines(s, pinion), circle(s, 6)), 15)
C = part("st_column", front, lambda s: circle(s, 6), 300)
B = part("st_backplate", front, lambda s: (box(s, 170, 80), circle(s, 7, 0, 10)), 8)
T = part("st_tierod", side, lambda s: (circle(s, 8), circle(s, 6)), 330)
K = part("st_knuckle", side, lambda s: (box(s, 60, 140), circle(s, 22)), 20)

sw.NewDocument(base + r"\Assembly.asmdot", 0, 0, 0)
asm = sw.ActiveDoc

# part, centre position in mm
layout = [(B, 0, 8, -13.5), (R, 0, -8, 0), (P, 0, 18, 0), (C, 0, 18, -142.5),
          (T, -315, -8, 0), (T, 315, -8, 0),
          (K, -490, 40, 0), (K, 490, 40, 0)]
for path, x, y, z in layout:
    if asm.AddComponent5(path, 0, "", False, "", x/1000, y/1000, z/1000) is None:
        print("Not inserted:", path)

asm.SaveAs3(os.path.join(folder, "steering_assembly.SLDASM"), 0, 1)
print("Steering assembly finished!")