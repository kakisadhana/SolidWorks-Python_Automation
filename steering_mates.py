import win32com.client, pythoncom

sw = win32com.client.Dispatch("SldWorks.Application")
V = win32com.client.VARIANT
nothing = V(pythoncom.VT_DISPATCH, None)

# 1. add an axis inside two parts
def add_axis(part, x, y, z):
    err = V(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
    m = sw.ActivateDoc3(part + ".SLDPRT", False, 0, err)
    m.ClearSelection2(True)
    m.Extension.SelectByRay(x, y, z, 1, 0, 0, 0.0001, 2, False, 0, 0)
    m._FlagAsMethod("InsertAxis2")
    print(part, "axis:", m.InsertAxis2(True))

add_axis("st_backplate", 0, 0.010, 0.004)
add_axis("st_pinion", 0, 0, 0.0075)

# 2. mates
err = V(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
asm = sw.ActivateDoc3("steering_assembly.SLDASM", False, 0, err)

def pick(item, comp, kind, add):
    name = item + "@" + comp + "-1@steering_assembly" if comp else item
    return asm.Extension.SelectByID2(name, kind, 0, 0, 0, add, 1, nothing, 0)

def mate(label, a, b, type, dist=0):
    asm.ClearSelection2(True)
    ok1 = pick(a[0], a[1], a[2], False)
    ok2 = pick(b[0], b[1], b[2], True)
    e = V(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
    r = asm.AddMate5(type, 2, False, dist, dist, dist,
                     0, 0, 0, 0, 0, False, False, 0, e)
    print(label, "selected:", ok1, ok2, "-", "done" if r else "FAILED")

def comp(name):
    asm.ClearSelection2(True)
    return (name + "-1@steering_assembly", "", "COMPONENT")

mate("Pinion axis", ("Axis1", "st_pinion", "AXIS"),
     ("Axis1", "st_backplate", "AXIS"), 0)
mate("Rack height", ("Top Plane", "st_rack", "PLANE"),
     ("Top Plane", "", "PLANE"), 0)
mate("Rack depth", ("Front Plane", "st_rack", "PLANE"),
     ("Front Plane", "st_backplate", "PLANE"), 5, 0.010)
mate("Pinion depth", ("Front Plane", "st_pinion", "PLANE"),
     ("Front Plane", "st_rack", "PLANE"), 0)
mate("Column lock", comp("st_column"), comp("st_pinion"), 16)

asm.ForceRebuild3(False)