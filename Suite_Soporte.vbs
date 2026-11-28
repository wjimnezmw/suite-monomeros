Option Explicit
' Abre la ventana de soporte (2 pestañas: SOPORTE = hardware, REPORTE = LDAP / reporte).
' El HTML se genera en el script principal con /SOPORTE_HTABUILD (misma lógica de datos).
Dim sh, fso, dirSelf, mainVbs, wsExe, cmd, rootCand, pHta, rc
Set sh = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
dirSelf = fso.GetParentFolderName(WScript.ScriptFullName)
mainVbs = dirSelf & "\Suite_TI_Monomeros_v2_CB.vbs"
If Not fso.FileExists(mainVbs) Then
 rootCand = Trim(sh.ExpandEnvironmentStrings("%SUITE_MONOMEROS_ROOT%"))
 If Len(rootCand) > 0 And Left(rootCand, 1) <> "%" Then
  If Right(rootCand, 1) = "\" Then rootCand = Left(rootCand, Len(rootCand) - 1)
  mainVbs = rootCand & "\Suite_TI_Monomeros_v2_CB.vbs"
 End If
End If
If Not fso.FileExists(mainVbs) Then
 MsgBox "No se encuentra Suite_TI_Monomeros_v2_CB.vbs en:" & vbCrLf & dirSelf, 16, "Suite Soporte"
 WScript.Quit 1
End If
wsExe = sh.ExpandEnvironmentStrings("%SystemRoot%") & "\Sysnative\wscript.exe"
If Not fso.FileExists(wsExe) Then wsExe = sh.ExpandEnvironmentStrings("%SystemRoot%") & "\System32\wscript.exe"
If Not fso.FileExists(wsExe) Then wsExe = "wscript.exe"
pHta = sh.ExpandEnvironmentStrings("%TEMP%") & "\suite_soporte_tabs.hta"
On Error Resume Next
If fso.FileExists(pHta) Then fso.DeleteFile pHta, True
On Error GoTo 0
cmd = Chr(34) & wsExe & Chr(34) & " //nologo " & Chr(34) & mainVbs & Chr(34) & " /SOPORTE_HTABUILD"
rc = sh.Run(cmd, 0, True)
If rc <> 0 Or Not fso.FileExists(pHta) Then
 MsgBox "No se pudo generar la ventana de soporte (codigo " & rc & ")." & vbCrLf & vbCrLf & "Compruebe que el script principal no este bloqueado por antivirus.", 48, "Suite Soporte"
 WScript.Quit 1
End If
sh.Run Chr(34) & pHta & Chr(34), 1, False
