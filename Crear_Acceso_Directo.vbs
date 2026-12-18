Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")
folder = fso.GetParentFolderName(WScript.ScriptFullName)
desktop = shell.SpecialFolders("Desktop")

Set lnk = shell.CreateShortcut(desktop & "\Scrolleo de Info.lnk")
lnk.TargetPath = folder & "\Iniciar_Scrolleo.vbs"
lnk.WorkingDirectory = folder
lnk.IconLocation = "shell32.dll, 137"
lnk.Description = "Scrolleo de Info - Grupos, WhatsApp y OCR"
lnk.Save

MsgBox "Acceso directo creado en el Escritorio.", vbInformation