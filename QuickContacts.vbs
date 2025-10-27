Set WshShell = CreateObject("WScript.Shell")

' Get vbs folder (main QuickContacts folder)
Set fso = CreateObject("Scripting.FileSystemObject")
rootFolder = fso.GetParentFolderName(WScript.ScriptFullName)
WshShell.CurrentDirectory = rootFolder & "\files"

' Run bat file silently (0 = hidden, False = don't wait)
WshShell.Run "run_QuickContacts.bat", 0, False
