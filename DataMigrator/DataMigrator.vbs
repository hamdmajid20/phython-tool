' DataMigrator launcher - opens the GUI with NO console/cmd window at all.
' Double-click this file to run the utility. AUTO-DETECTS the installed Python (any version).
Set sh  = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
folder  = fso.GetParentFolderName(WScript.ScriptFullName)

pyw = ""
' 1) scan the per-user Python install folders for the newest pythonw.exe (Python313, Python312, ...)
base = sh.ExpandEnvironmentStrings("%LOCALAPPDATA%") & "\Programs\Python"
If fso.FolderExists(base) Then
  best = ""
  For Each d In fso.GetFolder(base).SubFolders
    cand = d.Path & "\pythonw.exe"
    If fso.FileExists(cand) Then
      If d.Name > best Then
        best = d.Name : pyw = cand
      End If
    End If
  Next
End If
' 2) common machine-wide locations
If pyw = "" Then
  For Each p In Array("C:\Python313\pythonw.exe","C:\Python312\pythonw.exe","C:\Python311\pythonw.exe","C:\Python310\pythonw.exe")
    If fso.FileExists(p) Then pyw = p : Exit For
  Next
End If
' 3) fall back to whatever pythonw is on PATH
If pyw = "" Then pyw = "pythonw.exe"

sh.Run """" & pyw & """ """ & folder & "\DataMigrator.py""", 0, False
