import win32com.client
SWAPP= win32com.client.Dispatch("SldWorks.Application")
SWAPP.Visible= True
print("connected to Solidworks succesfully!")