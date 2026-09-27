"""Close only the named docs that live under %TEMP%\\revaa_sw or revab_sw (mine). Never Peter's."""
import sys, pythoncom, win32com.client as w
sw = w.dynamic.Dispatch(pythoncom.GetActiveObject("SldWorks.Application").QueryInterface(pythoncom.IID_IDispatch))
sw._FlagAsMethod("CloseDoc")
for t in sys.argv[1:]:
    d = sw.GetFirstDocument; hit = None
    while d is not None:
        if d.GetTitle.lower().startswith(t.lower()) and ("revaa_sw" in d.GetPathName.lower() or "revab_sw" in d.GetPathName.lower()): hit = (d.GetTitle, d.GetSaveFlag)
        d = d.GetNext
    if hit: sw.CloseDoc(hit[0]); print("closed", hit)
    else: print("not found / not mine:", t)
d = sw.GetFirstDocument
while d is not None: print("OPEN", d.GetTitle, d.GetPathName); d = d.GetNext
