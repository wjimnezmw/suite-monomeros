' Lanzador corto: use este .vbs si prefiere doble clic (mismo efecto que el .bat).
' Si TAMBIEN sale "Acceso denegado" con este archivo, TI bloquea todo .vbs desde red:
' copie la carpeta a disco local o pida excepcion en la politica.
Option Explicit
Dim sh, fso, folder, bat
Set sh = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
folder = fso.GetParentFolderName(WScript.ScriptFullName)
bat = fso.BuildPath(folder, "Ejecutar_Suite_Monomeros.bat")
If Not fso.FileExists(bat) Then
 MsgBox "No se encuentra Ejecutar_Suite_Monomeros.bat en:" & vbCrLf & folder, 16, "Suite Monomeros"
 WScript.Quit 1
End If
sh.Run Chr(34) & bat & Chr(34), 1, False
