' Modo solo emision del auxiliar Word/PDF (al pulsar GENERAR): evita trabajo pesado al abrir la Suite
' /SOPORTE_HTABUILD: genera %%TEMP%%\suite_soporte_tabs.hta (pestañas SOPORTE + REPORTE) para Suite_Soporte.vbs
Dim blnEmitAuxArg, blnLoadHardwareArg, blnSoporteHtaBuild
blnEmitAuxArg = False
blnLoadHardwareArg = False
blnSoporteHtaBuild = False
If WScript.Arguments.Count >= 1 Then
 Dim arg0, ixArg0
 For ixArg0 = 0 To WScript.Arguments.Count - 1
  arg0 = UCase(Trim(WScript.Arguments(ixArg0)))
  If arg0 = "/EMITAUX" Then blnEmitAuxArg = True
  If arg0 = "/LOADHARDWARE" Then blnLoadHardwareArg = True
  If arg0 = "/SOPORTE_HTABUILD" Then blnSoporteHtaBuild = True
 Next
End If
' mshta.exe es de 32 bits y suele lanzar SysWOW64\wscript.exe: WMI devuelve colecciones vacias en muchas clases.
' Re-ejecutar una sola vez con Sysnative\wscript.exe (64 bits real) antes de conectar WMI.
Dim shRel64, fsoRel64, pWscript64, ixRel64, cmdRel64
Set shRel64 = CreateObject("WScript.Shell")
Set fsoRel64 = CreateObject("Scripting.FileSystemObject")
pWscript64 = shRel64.ExpandEnvironmentStrings("%SystemRoot%") & "\Sysnative\wscript.exe"
Dim procArch6432
procArch6432 = Trim(shRel64.ExpandEnvironmentStrings("%PROCESSOR_ARCHITEW6432%"))
If fsoRel64.FileExists(pWscript64) And (InStr(LCase(WScript.FullName), "syswow64") > 0 Or Len(procArch6432) > 0) Then
 cmdRel64 = Chr(34) & pWscript64 & Chr(34) & " //nologo " & Chr(34) & WScript.ScriptFullName & Chr(34)
 For ixRel64 = 0 To WScript.Arguments.Count - 1
  cmdRel64 = cmdRel64 & " " & Chr(34) & WScript.Arguments(ixRel64) & Chr(34)
 Next
 shRel64.Run cmdRel64, 1, True
 WScript.Quit 0
End If

' Carpeta donde estan BAT, logo, suite_hw_cim.ps1 (p. ej. V:\...\). Si el .vbs se ejecuta desde %%TEMP%%, definir SUITE_MONOMEROS_ROOT antes (vea Ejecutar_Suite_Monomeros.bat).
Dim strSuiteInstallDir, rootCandInstall
strSuiteInstallDir = ""
rootCandInstall = Trim(shRel64.ExpandEnvironmentStrings("%SUITE_MONOMEROS_ROOT%"))
If Len(rootCandInstall) > 0 And Left(rootCandInstall, 1) <> "%" Then
 If Right(rootCandInstall, 1) = "\" Then rootCandInstall = Left(rootCandInstall, Len(rootCandInstall) - 1)
 If fsoRel64.FolderExists(rootCandInstall) Then strSuiteInstallDir = rootCandInstall
End If
If Len(strSuiteInstallDir) = 0 Then strSuiteInstallDir = fsoRel64.GetParentFolderName(WScript.ScriptFullName)
' Launcher de soporte: copia local desde BAT (%%TEMP%%) si existe, si no carpeta de instalacion
Dim strSoporteVbsResolved
strSoporteVbsResolved = Trim(shRel64.ExpandEnvironmentStrings("%SUITE_SOPORTE_RUN%"))
If Len(strSoporteVbsResolved) = 0 Or Left(strSoporteVbsResolved, 1) = "%" Or Not fsoRel64.FileExists(strSoporteVbsResolved) Then
 strSoporteVbsResolved = strSuiteInstallDir & "\Suite_Soporte.vbs"
End If

Set WshNtwk = WScript.CreateObject("WScript.Network")
Set objWMIService = GetObject("winmgmts://./root/CIMV2")
Set oReg = GetObject("winmgmts:!root/default:StdRegProv")
' Hardware: si las variables solo se asignan dentro de Sub sin declarar aqui, VBScript las trata como LOCALES
' y la pestaña HTA / HardwareFilasHtml lee globales vacias.
Dim serviceTag, manufacturer, model, totalRAM, strComputerSystemDomain
Dim strSlotsHTML, strSlotsPlano, strCPUInfoHTML, strCPUPlano
Dim strMonitoresHTML, strMonitoresPlano, strSaludDisco, strSaludColor
Dim strDiscosFisicosHTML, strDiscosFisicosPlano, strParticionesHTML, strParticionesPlano, strDiscoPlano
Dim strFilaBateria, strBateriaPlano, strBateriaHTML
Dim pref, esLaptop
Dim objWMIMon
Dim strUserAccountSid
strUserAccountSid = ""
' --- 1. RECOLECCIÓN DE DATOS GENERALES ---
Const HKEY_LOCAL_MACHINE = &H80000002
strKeyPath = "SOFTWARE\Microsoft\Windows NT\CurrentVersion"
computerName = UCase(WshNtwk.ComputerName)
' Solo inventario hardware (HTA carga diferida): sin pestaña Usuario ni resto del script
If blnLoadHardwareArg Then
 ' Inventario solo con CIM (PowerShell): evita WMI VB vacio o mixto (CPU si, marca no).
 RecolectarHardwareDesdePowerShell
 EscribirArchivosHardwareSuite
 WScript.Quit 0
End If
' Usuario
userName = WshNtwk.UserName 
userDomain = WshNtwk.UserDomain 
fullName = "No detectado"
strUserQuery = "Select FullName, SID from Win32_UserAccount Where Name = '" & userName & "' AND Domain = '" & userDomain & "'"
For Each objUser In objWMIService.ExecQuery(strUserQuery)
 fullName = objUser.FullName
 strUserAccountSid = objUser.SID & ""
 Exit For
Next
userInfoBase = fullName & " (" & userName & ")"
If EsUsuarioMiembroAdministradoresLocal() Then
 strTipoUsuarioPlano = " tipo: Admin"
 strTipoUsuarioHTML = " <span style='color:#d32f2f;font-weight:bold;'>tipo: Admin</span>"
Else
 strTipoUsuarioPlano = " tipo: Estandar"
 strTipoUsuarioHTML = " tipo: Est&aacute;ndar"
End If
userInfo = userInfoBase & strTipoUsuarioPlano
userInfoHTML = userInfoBase & strTipoUsuarioHTML
' --- 2. MÓDULO HARDWARE ---
If blnEmitAuxArg Then
 RecolectarHardwareCompleto
 If HardwareVaciosPostRecolectar() Then RecolectarHardwareDesdePowerShell
Else
 InicializarHardwareDiferido
End If

Sub RecolectarHardwareCompleto()
 Dim objStorage, storageOk, dictMediaType, colPhysAll, pObj, mt, kDiskId
 Dim colPartitions, colDrives, colLog, colArray, colMem, colMonitors, objPart, objDrive, objL, objArray, objMem
 Dim objSMBIOS, objComputer, objProc, objMon
 Dim objWMIBat, oB, colBat
 Dim tamMod, tamW, tamC, tP, lP, pU, cU, strType, strSimboloOS, strLabelOS, strColorT
 Dim serial, modelo, marca, i, maxSpeed, numCores, numThreads, strCPUName
 Dim slotsTotales, slotsOcupados, detallesRAM, discoSistemaIndex, cD, cA, cargaA, statusBat, salN, colS, msgS
' Marca, Modelo, RAM
For Each objSMBIOS in objWMIService.ExecQuery("Select SerialNumber, Manufacturer from Win32_SystemEnclosure")
 serviceTag = replace(objSMBIOS.SerialNumber, ",", ".")
 manufacturer = replace(objSMBIOS.Manufacturer, ",", ".")
Next
strComputerSystemDomain = ""
For Each objComputer in objWMIService.ExecQuery("Select Model, Manufacturer, TotalPhysicalMemory, Domain from Win32_ComputerSystem")
 model = trim(replace(objComputer.Model, ",", "."))
 If Len(Trim(manufacturer & "")) = 0 Then manufacturer = trim(replace(objComputer.Manufacturer & "", ",", "."))
 If Not IsNull(objComputer.TotalPhysicalMemory) Then
  totalRAM = Round(objComputer.TotalPhysicalMemory / 1073741824, 0)
 Else
  totalRAM = 0
 End If
 strComputerSystemDomain = Trim(objComputer.Domain & "")
Next
' --- BLOQUE DE SLOTS DE MEMORIA RAM ---
slotsTotales = 0
Set colArray = objWMIService.ExecQuery("Select MemoryDevices from Win32_PhysicalMemoryArray")
For Each objArray In colArray
 slotsTotales = objArray.MemoryDevices
Next
slotsOcupados = 0
detallesRAM = ""
Set colMem = objWMIService.ExecQuery("Select Capacity, Speed from Win32_PhysicalMemory")
For Each objMem In colMem
 slotsOcupados = slotsOcupados + 1
 tamMod = Round(objMem.Capacity / 1073741824, 0)
 detallesRAM = detallesRAM & tamMod & "GB (" & objMem.Speed & "MHz) "
Next
' Formato visual
strSlotsHTML = "<b>" & slotsOcupados & " de " & slotsTotales & "</b> ocupados <small>[" & Trim(detallesRAM) & "]</small>"
strSlotsPlano = slotsOcupados & "/" & slotsTotales & " [" & Trim(detallesRAM) & "]"
' --- BLOQUE CPU AVANZADO ---
strCPUInfoHTML = "No detectado"
For Each objProc In objWMIService.ExecQuery("Select Name, NumberOfCores, NumberOfLogicalProcessors, MaxClockSpeed from Win32_Processor")
 strCPUName = Trim(objProc.Name)
 numCores = objProc.NumberOfCores
 numThreads = objProc.NumberOfLogicalProcessors
 maxSpeed = Round(objProc.MaxClockSpeed / 1000, 2) & " GHz"
 strCPUInfoHTML = strCPUName & " <br><small>(" & numCores & " Cores / " & numThreads & " Hilos @ " & maxSpeed & ")</small>"
 strCPUPlano = strCPUName & " [" & numCores & "C/" & numThreads & "T @ " & maxSpeed & "]"
Next
' --- BLOQUE MONITORES AVANZADO (Marca, Modelo y Serial) ---
strMonitoresHTML = ""
strMonitoresPlano = ""
On Error Resume Next
Set objWMIMon = GetObject("winmgmts:\\.\root\wmi")
Set colMonitors = objWMIMon.ExecQuery("Select * from WmiMonitorID Where Active=True")
If colMonitors.Count = 0 Then
 strMonitoresHTML = "Solo pantalla integrada"
 strMonitoresPlano = "Monitores: Solo integrada"
Else
 For Each objMon In colMonitors
 serial = ""
 For i = 0 To UBound(objMon.SerialNumberID)
  If objMon.SerialNumberID(i) <> 0 Then serial = serial & Chr(objMon.SerialNumberID(i))
 Next
 modelo = ""
 For i = 0 To UBound(objMon.UserFriendlyName)
  If objMon.UserFriendlyName(i) <> 0 Then modelo = modelo & Chr(objMon.UserFriendlyName(i))
 Next
 marca = ""
 For i = 0 To UBound(objMon.ManufacturerName)
  If objMon.ManufacturerName(i) <> 0 Then marca = marca & Chr(objMon.ManufacturerName(i))
 Next
 serial = Trim(serial)
 modelo = Trim(modelo)
 marca = Trim(marca)
 If marca = "DEL" Then marca = "DELL"
 If marca = "SAM" Then marca = "SAMSUNG"
 If marca = "HPN" Then marca = "HP"
 If serial <> "" Then
  strMonitoresHTML = strMonitoresHTML & "&#128421; " & modelo & " (S/N: <b>" & serial & "</b>)<br>"
  strMonitoresPlano = strMonitoresPlano & modelo & " [" & serial & "] | "
 End If
 Next
End If
On Error GoTo 0
' Disco C (Espacio, Salud) — estado SMART se evalua en el mismo bucle que listado de discos
strSaludDisco = "OK"
strSaludColor = "#007D32"
' --- BLOQUE ALMACENAMIENTO MULTIDISCO ---
strDiscosFisicosHTML = ""
strDiscosFisicosPlano = ""
discoSistemaIndex = -1
On Error Resume Next
Set colPartitions = objWMIService.ExecQuery("Select DiskIndex from Win32_DiskPartition Where BootPartition = True")
For Each objPart In colPartitions
 discoSistemaIndex = objPart.DiskIndex
Next
' Una sola conexion WMI Storage (antes: GetObject por cada disco; muy lento)
Set objStorage = Nothing
storageOk = False
Set objStorage = GetObject("winmgmts:\\.\root\Microsoft\Windows\Storage")
If Err.Number = 0 Then storageOk = True
Err.Clear
Set dictMediaType = Nothing
If storageOk Then
 On Error Resume Next
 Set colPhysAll = objStorage.ExecQuery("SELECT DeviceId, MediaType FROM MSFT_PhysicalDisk")
 Set dictMediaType = CreateObject("Scripting.Dictionary")
 For Each pObj In colPhysAll
  kDiskId = CStr(pObj.DeviceId)
  If Not dictMediaType.Exists(kDiskId) Then dictMediaType.Add kDiskId, pObj.MediaType
 Next
 If Err.Number <> 0 Then Err.Clear : Set dictMediaType = Nothing
 On Error GoTo 0
End If
Set colDrives = objWMIService.ExecQuery("Select Model, Size, Index, Status from Win32_DiskDrive")
For Each objDrive In colDrives
 If objDrive.Status <> "OK" Then
 strSaludDisco = "FALLA"
 strSaludColor = "#d32f2f"
 End If
 strType = "Disco"
 If Not dictMediaType Is Nothing Then
  kDiskId = CStr(objDrive.Index)
  If dictMediaType.Exists(kDiskId) Then
   mt = dictMediaType(kDiskId)
   If mt = 3 Then strType = "HDD"
   If mt = 4 Then strType = "SSD"
  End If
 End If
 tamW = Round(objDrive.Size / 1073741824, 0)
 If tamW > 900 Then
 tamC = "1 TB"
 ElseIf tamW > 440 Then
 tamC = "512 GB"
 ElseIf tamW > 220 Then
 tamC = "256 GB"
 ElseIf tamW > 110 Then
 tamC = "128 GB"
 Else
 tamC = tamW & " GB"
 End If
 strSimboloOS = "" : strLabelOS = "" : strColorT = "#555"
 If objDrive.Index = discoSistemaIndex Then
 strSimboloOS = "&#11088; "
 strLabelOS = " [SISTEMA]"
 strColorT = "#007D32"
 End If
 strDiscosFisicosHTML = strDiscosFisicosHTML & strSimboloOS & "<b style='color:" & strColorT & ";'>[" & strType & "]</b> " & objDrive.Model & " (<b>" & tamC & "</b>)<br>"
 strDiscosFisicosPlano = strDiscosFisicosPlano & "[" & strType & "] " & objDrive.Model & " (<b>" & tamC & "</b>)" & strLabelOS & " | "
Next
strParticionesHTML = "" : strParticionesPlano = ""
Set colLog = objWMIService.ExecQuery("Select DeviceID, Size, FreeSpace from Win32_LogicalDisk Where DriveType=3")
For Each objL In colLog
 tP = Round(objL.Size / 1073741824, 0) : lP = Round(objL.FreeSpace / 1073741824, 1)
 pU = Round(((objL.Size - objL.FreeSpace) / objL.Size) * 100, 1)
 cU = "#333" : If pU >= 85 Then cU = "#d32f2f"
 strParticionesHTML = strParticionesHTML & "<b>" & objL.DeviceID & "</b> " & lP & " GB libres de " & tP & " GB (<span style='color:" & cU & "; font-weight:bold;'>" & pU & "%</span>)<br>"
 strParticionesPlano = strParticionesPlano & objL.DeviceID & " (" & pU & "% uso) | "
Next
On Error GoTo 0
strDiscoPlano = strDiscosFisicosPlano & strParticionesPlano
' Batería (Solo Laptops)
pref = Left(computerName, 2)
esLaptop = (pref = "ML" Or pref = "EL" Or pref = "SL")
strFilaBateria = "" : strBateriaPlano = ""
If esLaptop Then
 On Error Resume Next
 Set objWMIBat = objWMIMon
 If objWMIBat Is Nothing Then Set objWMIBat = GetObject("winmgmts:\\.\root\wmi")
 cD = 0 : cA = 0
 For Each oB In objWMIBat.ExecQuery("Select DesignedCapacity from BatteryStaticData"): cD = oB.DesignedCapacity : Next
 For Each oB In objWMIBat.ExecQuery("Select FullChargedCapacity from BatteryFullChargedCapacity"): cA = oB.FullChargedCapacity : Next
 cargaA = 0 : statusBat = "Desconectado"
 Set colBat = objWMIService.ExecQuery("Select EstimatedChargeRemaining, BatteryStatus from Win32_Battery")
 For Each oB In colBat
 cargaA = oB.EstimatedChargeRemaining
 If oB.BatteryStatus = 2 Then statusBat = "Conectado" Else statusBat = "En Bateria"
 Next
 If cD > 0 Then
 salN = Round((cA / cD) * 100, 0)
 colS = "#007D32" : msgS = "Optima"
 If salN < 70 Then colS = "#d32f2f" : msgS = "Desgastada"
 strBateriaHTML = cargaA & "% (" & statusBat & ") - <b>Salud:</b> <span style='color:" & colS & "; font-weight:bold;'>" & salN & "% (" & msgS & ")</span>"
 strBateriaPlano = "Bateria: " & cargaA & "% | Salud: " & salN & "%"
 strFilaBateria = "<div class='row'><span class='label'>Bater&iacute;a:</span><span class='data'>" & strBateriaHTML & "</span></div>"
 End If
 On Error GoTo 0
End If
End Sub

Sub InicializarHardwareDiferido()
 Dim objComputer
 strComputerSystemDomain = ""
 For Each objComputer in objWMIService.ExecQuery("Select Domain from Win32_ComputerSystem")
  strComputerSystemDomain = Trim(objComputer.Domain & "")
  Exit For
 Next
 serviceTag = ""
 manufacturer = ""
 model = ""
 totalRAM = ""
 strSlotsHTML = ""
 strSlotsPlano = ""
 strCPUInfoHTML = ""
 strCPUPlano = ""
 strMonitoresHTML = ""
 strMonitoresPlano = ""
 strSaludDisco = ""
 strSaludColor = "#888888"
 strDiscosFisicosHTML = ""
 strDiscosFisicosPlano = ""
 strParticionesHTML = ""
 strParticionesPlano = ""
 strDiscoPlano = ""
 strFilaBateria = ""
 strBateriaPlano = ""
 pref = Left(computerName, 2)
 esLaptop = (pref = "ML" Or pref = "EL" Or pref = "SL")
End Sub

Function HardwareFilasHtml()
 Dim salCol
 salCol = strSaludColor
 If Len(Trim(salCol)) = 0 Then salCol = "#007D32"
 HardwareFilasHtml = "<div class='row'><span class='label'>Marca / Modelo:</span><span class='data'>" & manufacturer & " / " & model & "</span></div>" & _
 "<div class='row'><span class='label'>Procesador:</span><span class='data'>" & strCPUInfoHTML & "</span></div>" & _
 "<div class='row'><span class='label'>Monitores:</span><span class='data'>" & strMonitoresHTML & "</span></div>" & _
 "<div class='row'><span class='label'>Memoria RAM:</span><span class='data'>" & totalRAM & " GB</span></div>" & _
 "<div class='row'><span class='label'>Slots de Memoria:</span><span class='data'>" & strSlotsHTML & "</span></div>" & _
 "<div class='row'><span class='label'>Discos Fisicos:</span><span class='data'>" & strDiscosFisicosHTML & "</span></div>" & _
 "<div class='row'><span class='label'>Salud S.M.A.R.T:</span><span class='data' style='color:" & salCol & ";font-weight:bold;'>" & strSaludDisco & "</span></div>" & _
 "<div class='row'><span class='label'>Particiones:</span><span class='data'>" & strParticionesHTML & "</span></div>" & _
 strFilaBateria & _
 "<div class='row'><span class='label'>Serial:</span><span class='data'><b>" & serviceTag & "</b></span></div>"
End Function

Function HardwareTextoPortapapeles()
 HardwareTextoPortapapeles = "Marca / Modelo: " & manufacturer & " / " & model & vbCrLf & _
  "Procesador: " & strCPUPlano & vbCrLf & _
  "Monitores: " & strMonitoresPlano & vbCrLf & _
  "RAM: " & totalRAM & " GB" & vbCrLf & _
  "Slots RAM: " & strSlotsPlano & vbCrLf & _
  "Discos Fisicos: " & strDiscosFisicosPlano & vbCrLf & _
  "Salud SMART: " & strSaludDisco & vbCrLf & _
  "Particiones: " & strDiscoPlano & vbCrLf
 If Len(Trim(strBateriaPlano)) > 0 Then HardwareTextoPortapapeles = HardwareTextoPortapapeles & strBateriaPlano & vbCrLf
 HardwareTextoPortapapeles = HardwareTextoPortapapeles & "Serial: " & serviceTag & vbCrLf
End Function

Sub EscribirArchivosHardwareSuite()
 Dim sh, fso, f, pH, pC
 Set sh = CreateObject("WScript.Shell")
 Set fso = CreateObject("Scripting.FileSystemObject")
 pH = sh.ExpandEnvironmentStrings("%TEMP%") & "\suite_monomeros_hw.html"
 pC = sh.ExpandEnvironmentStrings("%TEMP%") & "\suite_monomeros_hw_clip.txt"
 On Error Resume Next
 If fso.FileExists(pH) Then fso.DeleteFile pH, True
 If fso.FileExists(pC) Then fso.DeleteFile pC, True
 On Error GoTo 0
 Set f = fso.CreateTextFile(pH, True, False)
 f.Write HardwareFilasHtml()
 f.Close
 Set f = fso.CreateTextFile(pC, True, False)
 f.Write HardwareTextoPortapapeles()
 f.Close
End Sub

Function HardwareVaciosPostRecolectar()
 ' No usar solo serviceTag: WMI 32-bit suele devolver serial OEM pero dejar marca/modelo/CPU vacios.
 Dim ok
 ok = (Len(Trim(manufacturer & "")) > 0 Or Len(Trim(model & "")) > 0 Or Len(Trim(strCPUPlano & "")) > 0)
 If Len(Trim(CStr(totalRAM & ""))) > 0 Then ok = True
 HardwareVaciosPostRecolectar = Not ok
End Function

Function PathPowerShellNativo(ByRef fsoX, ByRef shX)
 Dim pN, p32
 pN = shX.ExpandEnvironmentStrings("%SystemRoot%") & "\Sysnative\WindowsPowerShell\v1.0\powershell.exe"
 If fsoX.FileExists(pN) Then PathPowerShellNativo = pN : Exit Function
 p32 = shX.ExpandEnvironmentStrings("%SystemRoot%") & "\System32\WindowsPowerShell\v1.0\powershell.exe"
 If fsoX.FileExists(p32) Then PathPowerShellNativo = p32 : Exit Function
 PathPowerShellNativo = "powershell.exe"
End Function

Function SuiteHwCimBase64Embedded()
 SuiteHwCimBase64Embedded = "IyBJbnZvY2FkbyBwb3IgU3VpdGVfVElfTW9ub21lcm9zX3YyX0NCLnZicyAoL0xPQURIQVJEV0FSRSBvIGZhbGxiYWNrIHNpIFdNSSBWQiBlc3RhIHZhY2lvKQojIFVzYSBDSU0gKDY0IGJpdHMpIHkgZXNjcmliZSAlVEVNUCVcc3VpdGVfaHdfcHNfa3YudHh0ICBjbGF2ZSBbQ2hyKDEpXSB2YWxvcgokRXJyb3JBY3Rpb25QcmVmZXJlbmNlID0gJ1NpbGVudGx5Q29udGludWUnCiRUID0gW0Vudmlyb25tZW50XTo6R2V0RW52aXJvbm1lbnRWYXJpYWJsZSgnVEVNUCcpCiRrdiA9IEpvaW4tUGF0aCAkVCAnc3VpdGVfaHdfcHNfa3YudHh0JwppZiAoVGVzdC1QYXRoICRrdikgeyBSZW1vdmUtSXRlbSAka3YgLUZvcmNlIC1FcnJvckFjdGlvbiBTaWxlbnRseUNvbnRpbnVlIH0KJHNjcmlwdDpzb3V0ID0gQCgpCmZ1bmN0aW9uIFcoW3N0cmluZ10kaywgW3N0cmluZ10kdikgewogaWYgKCRudWxsIC1lcSAkdikgeyAkdiA9ICcnIH0KICR2ID0gKCIkdiIgLXJlcGxhY2UgJ1tcclxuXScsICcgJykKICRzY3JpcHQ6c291dCArPSAiJGskKFtjaGFyXTEpJHYiCn0KCiRlID0gR2V0LUNpbUluc3RhbmNlIFdpbjMyX1N5c3RlbUVuY2xvc3VyZSB8IFNlbGVjdC1PYmplY3QgLUZpcnN0IDEKaWYgKCRlKSB7CiBXICdTRVJJQUwnICRlLlNlcmlhbE51bWJlcgogVyAnRU5DX01BTicgJGUuTWFudWZhY3R1cmVy" _
 & "Cn0KCiRjcyA9IEdldC1DaW1JbnN0YW5jZSBXaW4zMl9Db21wdXRlclN5c3RlbSB8IFNlbGVjdC1PYmplY3QgLUZpcnN0IDEKaWYgKCRjcykgewogVyAnQ1NfTUFOJyAkY3MuTWFudWZhY3R1cmVyCiBXICdNT0RFTCcgJGNzLk1vZGVsCiBpZiAoJGNzLlRvdGFsUGh5c2ljYWxNZW1vcnkpIHsKICBXICdSQU1HQicgKFtzdHJpbmddKFtpbnRdKFttYXRoXTo6Um91bmQoJGNzLlRvdGFsUGh5c2ljYWxNZW1vcnkgLyAxR0IsIDApKSkpCiB9Cn0KCiRwciA9IEdldC1DaW1JbnN0YW5jZSBXaW4zMl9Qcm9jZXNzb3IgfCBTZWxlY3QtT2JqZWN0IC1GaXJzdCAxCmlmICgkcHIpIHsKICRjbiA9ICRwci5OYW1lLlRyaW0oKQogJG5jID0gJHByLk51bWJlck9mQ29yZXMKICRudCA9ICRwci5OdW1iZXJPZkxvZ2ljYWxQcm9jZXNzb3JzCiAkZ2h6ID0gW21hdGhdOjpSb3VuZCgkcHIuTWF4Q2xvY2tTcGVlZCAvIDEwMDAsIDIpCiBXICdDUFVfUExBSU4nICgiJGNuIFskbmNgQy8ke250fVQgQCAke2doen0gR0h6XSIpCiBXICdDUFVfSFRNTCcgKCIkY24gPGJyPjxzbWFsbD4oJG5jIENvcmVzIC8gJG50IEhpbG9zIEAgJHtnaHp9IEdIeik8L3NtYWxsPiIpCn0KCiRwdGEgPSBAKEdldC1DaW1JbnN0YW5jZSBXaW4zMl9QaHlzaWNhbE1lbW9yeUFycmF5KQokc2xvdHNUb3QgPSAwCmlmICgkcHRhLkNvdW50IC1n" _
 & "dCAwKSB7ICRzbG90c1RvdCA9ICRwdGFbMF0uTWVtb3J5RGV2aWNlcyB9CiRtb2RzID0gQChHZXQtQ2ltSW5zdGFuY2UgV2luMzJfUGh5c2ljYWxNZW1vcnkpCiRvY2MgPSAkbW9kcy5Db3VudAokZGV0ID0gKCRtb2RzIHwgRm9yRWFjaC1PYmplY3QgeyAiezB9R0IgKHsxfU1IeikiIC1mIChbaW50XSgkXy5DYXBhY2l0eSAvIDFHQikpLCAkXy5TcGVlZCB9KSAtam9pbiAnICcKJGRldCA9ICRkZXQuVHJpbSgpClcgJ1NMT1RTX0hUTUwnICgiPGI+JG9jYyBkZSAkc2xvdHNUb3Q8L2I+IG9jdXBhZG9zIDxzbWFsbD5bJGRldF08L3NtYWxsPiIpClcgJ1NMT1RTX1BMQUlOJyAoIiRvY2MvJHNsb3RzVG90IFskZGV0XSIpCgokZEJvb3QgPSAtMQokYnAgPSBHZXQtQ2ltSW5zdGFuY2UgV2luMzJfRGlza1BhcnRpdGlvbiB8IFdoZXJlLU9iamVjdCB7ICRfLkJvb3RQYXJ0aXRpb24gLWVxICR0cnVlIH0gfCBTZWxlY3QtT2JqZWN0IC1GaXJzdCAxCmlmICgkYnApIHsgJGRCb290ID0gW2ludF0kYnAuRGlza0luZGV4IH0KCiRwaHlzID0gQHt9CnRyeSB7CiBHZXQtQ2ltSW5zdGFuY2UgLU5hbWVzcGFjZSByb290L01pY3Jvc29mdC9XaW5kb3dzL1N0b3JhZ2UgTVNGVF9QaHlzaWNhbERpc2sgfCBGb3JFYWNoLU9iamVjdCB7CiAgJHBoeXNbJF8uRGV2aWNlSWQuVG9TdHJpbmcoKV0gPSAkXy5NZWRpYVR5" _
 & "cGUKIH0KfSBjYXRjaCB7fQoKJHNhbE9rID0gJ09LJwokc2FsQ29sID0gJyMwMDdEMzInCiRodG1sRCA9ICcnCiRwbEQgPSAnJwpHZXQtQ2ltSW5zdGFuY2UgV2luMzJfRGlza0RyaXZlIHwgRm9yRWFjaC1PYmplY3QgewogaWYgKCRfLlN0YXR1cyAtbmUgJ09LJykgeyAkc2FsT2sgPSAnRkFMTEEnOyAkc2FsQ29sID0gJyNkMzJmMmYnIH0KICRpZHggPSBbaW50XSRfLkluZGV4CiAkdHlwID0gJ0Rpc2NvJwogJGtzID0gW3N0cmluZ10kaWR4CiBpZiAoJHBoeXMuQ29udGFpbnNLZXkoJGtzKSkgewogICRtdCA9ICRwaHlzWyRrc10KICBpZiAoJG10IC1lcSAzKSB7ICR0eXAgPSAnSEREJyB9CiAgZWxzZWlmICgkbXQgLWVxIDQpIHsgJHR5cCA9ICdTU0QnIH0KIH0KICRzaXplID0gJF8uU2l6ZQogaWYgKC1ub3QgJHNpemUpIHsgcmV0dXJuIH0KICRndyA9IFtpbnRdKCRzaXplIC8gMUdCKQogJHRhbSA9IGlmICgkZ3cgLWd0IDkwMCkgeyAnMSBUQicgfSBlbHNlaWYgKCRndyAtZ3QgNDQwKSB7ICc1MTIgR0InIH0gZWxzZWlmICgkZ3cgLWd0IDIyMCkgeyAnMjU2IEdCJyB9IGVsc2VpZiAoJGd3IC1ndCAxMTApIHsgJzEyOCBHQicgfSBlbHNlIHsgIiRndyBHQiIgfQogJHN0YXIgPSAnJzsgJGxibCA9ICcnOyAkY29sID0gJyM1NTUnCiBpZiAoJGlkeCAtZXEgJGRCb290KSB7ICRzdGFyID0gJyYj" _
 & "MTEwODg7ICc7ICRsYmwgPSAnIFtTSVNURU1BXSc7ICRjb2wgPSAnIzAwN0QzMicgfQogJG1kbCA9ICRfLk1vZGVsCiAkaHRtbEQgKz0gIiRzdGFyPGIgc3R5bGU9J2NvbG9yOiRjb2w7Jz5bJHR5cF08L2I+ICRtZGwgKDxiPiR0YW08L2I+KTxicj4iCiAkcGxEICs9ICJbJHR5cF0gJG1kbCAoPGI+JHRhbTwvYj4pJGxibCB8ICIKfQpXICdESVNLU19IVE1MJyAkaHRtbEQKVyAnRElTS1NfUExBSU4nICRwbEQKVyAnU0FMVUQnICRzYWxPawpXICdTQUxVRF9DT0wnICRzYWxDb2wKCiRodG1sUCA9ICcnCiRwbFAgPSAnJwpHZXQtQ2ltSW5zdGFuY2UgV2luMzJfTG9naWNhbERpc2sgLUZpbHRlciAnRHJpdmVUeXBlPTMnIHwgRm9yRWFjaC1PYmplY3QgewogaWYgKC1ub3QgJF8uU2l6ZSAtb3IgJF8uU2l6ZSAtZXEgMCkgeyByZXR1cm4gfQogJHQgPSBbaW50XSgkXy5TaXplIC8gMUdCKQogJGwgPSBbbWF0aF06OlJvdW5kKCRfLkZyZWVTcGFjZSAvIDFHQiwgMSkKICRwdSA9IFttYXRoXTo6Um91bmQoKCgkXy5TaXplIC0gJF8uRnJlZVNwYWNlKSAvICRfLlNpemUpICogMTAwLCAxKQogJGN1ID0gaWYgKCRwdSAtZ2UgODUpIHsgJyNkMzJmMmYnIH0gZWxzZSB7ICcjMzMzJyB9CiAkZHYgPSAkXy5EZXZpY2VJRAogJGh0bWxQICs9ICI8Yj4kZHY8L2I+ICRsIEdCIGxpYnJlcyBkZSAkdCBHQiAoPHNw" _
 & "YW4gc3R5bGU9J2NvbG9yOiRjdTsgZm9udC13ZWlnaHQ6Ym9sZDsnPiRwdSU8L3NwYW4+KTxicj4iCiAkcGxQICs9ICIkZHYgKCRwdSUgdXNvKSB8ICIKfQpXICdQQVJUX0hUTUwnICRodG1sUApXICdQQVJUX1BMQUlOJyAkcGxQCgpmdW5jdGlvbiBEZWNvZGUtV21pQ2hhcjE2KCRhKSB7CiBpZiAoJG51bGwgLWVxICRhKSB7IHJldHVybiAnJyB9CiAoJGEgfCBXaGVyZS1PYmplY3QgeyAkXyAtbmUgMCB9IHwgRm9yRWFjaC1PYmplY3QgeyBbY2hhcl0kXyB9KSAtam9pbiAnJwp9CgokaHRtbE0gPSAnJwokcGxNID0gJycKdHJ5IHsKIEdldC1DaW1JbnN0YW5jZSAtTmFtZXNwYWNlIHJvb3Qvd21pIFdtaU1vbml0b3JJRCB8IFdoZXJlLU9iamVjdCB7ICRfLkFjdGl2ZSB9IHwgRm9yRWFjaC1PYmplY3QgewogICRzZXIgPSBEZWNvZGUtV21pQ2hhcjE2ICRfLlNlcmlhbE51bWJlcklECiAgJG1vZCA9IERlY29kZS1XbWlDaGFyMTYgJF8uVXNlckZyaWVuZGx5TmFtZQogICRtYXIgPSAoRGVjb2RlLVdtaUNoYXIxNiAkXy5NYW51ZmFjdHVyZXJOYW1lKS5UcmltKCkKICBpZiAoJG1hciAtZXEgJ0RFTCcpIHsgJG1hciA9ICdERUxMJyB9CiAgaWYgKCRtYXIgLWVxICdTQU0nKSB7ICRtYXIgPSAnU0FNU1VORycgfQogIGlmICgkbWFyIC1lcSAnSFBOJykgeyAkbWFyID0gJ0hQJyB9CiAgaWYgKFtzdHJp" _
 & "bmddOjpJc051bGxPcldoaXRlU3BhY2UoJHNlcikpIHsgcmV0dXJuIH0KICAkaHRtbE0gKz0gIiYjMTI4NDIxOyAkbW9kIChTL046IDxiPiRzZXI8L2I+KTxicj4iCiAgJHBsTSArPSAiJG1vZCBbJHNlcl0gfCAiCiB9Cn0gY2F0Y2gge30KaWYgKFtzdHJpbmddOjpJc051bGxPcldoaXRlU3BhY2UoJGh0bWxNKSkgewogVyAnTU9OX0hUTUwnICdTb2xvIHBhbnRhbGxhIGludGVncmFkYScKIFcgJ01PTl9QTEFJTicgJ01vbml0b3JlczogU29sbyBpbnRlZ3JhZGEnCn0gZWxzZSB7CiBXICdNT05fSFRNTCcgJGh0bWxNCiBXICdNT05fUExBSU4nICRwbE0KfQoKIyBBTlNJIChzaW4gQk9NKTogZWwgVkJTY3JpcHQgYWJyZSBlbCBhcmNoaXZvIGNvbW8gQVNDSUkgeSBkZWJlIGVuY29udHJhciBlbCBzZXBhcmFkb3IgQ2hyKDEpLgokc2NyaXB0OnNvdXQgfCBPdXQtRmlsZSAtRmlsZVBhdGggJGt2IC1FbmNvZGluZyBhc2NpaSAtRm9yY2UK"
End Function

Sub EscribirPs1HardwareDesdeEmpotrado(ByVal destPath)
 Dim xml, node, stm, fsox, par, bin
 On Error Resume Next
 Set fsox = CreateObject("Scripting.FileSystemObject")
 par = fsox.GetParentFolderName(destPath)
 If Len(par) > 0 And Not fsox.FolderExists(par) Then fsox.CreateFolder par
 Set xml = CreateObject("MSXML2.DOMDocument.6.0")
 If xml Is Nothing Then Set xml = CreateObject("MSXML2.DOMDocument.3.0")
 If xml Is Nothing Then Set xml = CreateObject("MSXML2.DOMDocument")
 If Err.Number <> 0 Then Err.Clear
 If xml Is Nothing Then Exit Sub
 Set node = xml.CreateElement("base64")
 node.DataType = "bin.base64"
 node.Text = SuiteHwCimBase64Embedded()
 If Err.Number <> 0 Then Err.Clear : Exit Sub
 bin = node.NodeTypedValue
 Set stm = CreateObject("ADODB.Stream")
 stm.Type = 1
 stm.Open
 stm.Write bin
 stm.SaveToFile destPath, 2
 stm.Close
 On Error GoTo 0
End Sub

Sub RecolectarHardwareDesdePowerShell()
 Dim sh, fso, psExe, ps1Path, kvPath, rc, tf, ln, sepPos, k, v, gEnc, gCs, tmpDir, errPath, cmdDot, psEsc
 gEnc = "" : gCs = ""
 Set sh = CreateObject("WScript.Shell")
 Set fso = CreateObject("Scripting.FileSystemObject")
 psExe = PathPowerShellNativo(fso, sh)
 ps1Path = fso.BuildPath(strSuiteInstallDir, "suite_hw_cim.ps1")
 If Not fso.FileExists(ps1Path) Then
  tmpDir = sh.ExpandEnvironmentStrings("%TEMP%") & "\suite_monomeros_embed"
  If Not fso.FolderExists(tmpDir) Then fso.CreateFolder tmpDir
  ps1Path = fso.BuildPath(tmpDir, "suite_hw_cim.ps1")
  EscribirPs1HardwareDesdeEmpotrado ps1Path
 End If
 If Not fso.FileExists(ps1Path) Then Exit Sub
 kvPath = sh.ExpandEnvironmentStrings("%TEMP%") & "\suite_hw_ps_kv.txt"
 errPath = sh.ExpandEnvironmentStrings("%TEMP%") & "\suite_hw_last_err.txt"
 On Error Resume Next
 If fso.FileExists(kvPath) Then fso.DeleteFile kvPath, True
 If fso.FileExists(errPath) Then fso.DeleteFile errPath, True
 On Error GoTo 0
 rc = sh.Run(Chr(34) & psExe & Chr(34) & " -NoProfile -ExecutionPolicy Bypass -File " & Chr(34) & ps1Path & Chr(34), 0, True)
 If Not fso.FileExists(kvPath) Then
  psEsc = Replace(ps1Path, "'", "''")
  cmdDot = Chr(34) & psExe & Chr(34) & " -NoProfile -ExecutionPolicy Bypass -Command " & Chr(34) & "& { . '" & psEsc & "' }" & Chr(34)
  rc = sh.Run(cmdDot, 0, True)
 End If
 If Not fso.FileExists(kvPath) Then
  On Error Resume Next
  Set tf = fso.CreateTextFile(errPath, True)
  tf.WriteLine "No se genero suite_hw_ps_kv.txt (codigo " & rc & ")."
  tf.WriteLine "PowerShell: " & psExe
  tf.WriteLine "Script: " & ps1Path
  tf.WriteLine "Si TI bloquea scripts, copie suite_hw_cim.ps1 junto al .vbs o pida excepcion."
  tf.Close
  On Error GoTo 0
  Exit Sub
 End If
 Dim txtKv, arrKv, ixKv
 Set tf = fso.OpenTextFile(kvPath, 1, False, 0)
 txtKv = tf.ReadAll()
 tf.Close
 txtKv = Replace(Replace(txtKv, vbCrLf, vbLf), vbCr, vbLf)
 arrKv = Split(txtKv, vbLf)
 For ixKv = 0 To UBound(arrKv)
  ln = arrKv(ixKv)
  sepPos = InStr(ln, Chr(1))
  If sepPos > 0 Then
   k = UCase(Trim(Left(ln, sepPos - 1)))
   v = Mid(ln, sepPos + 1)
   Select Case k
    Case "SERIAL": serviceTag = Trim(v)
    Case "ENC_MAN": gEnc = v
    Case "CS_MAN": gCs = v
    Case "MODEL": model = Trim(Replace(v, ",", "."))
    Case "RAMGB": totalRAM = v
    Case "CPU_HTML": strCPUInfoHTML = v
    Case "CPU_PLAIN": strCPUPlano = v
    Case "SLOTS_HTML": strSlotsHTML = v
    Case "SLOTS_PLAIN": strSlotsPlano = v
    Case "DISKS_HTML": strDiscosFisicosHTML = v
    Case "DISKS_PLAIN": strDiscosFisicosPlano = v
    Case "PART_HTML": strParticionesHTML = v
    Case "PART_PLAIN": strParticionesPlano = v
    Case "SALUD": strSaludDisco = v
    Case "SALUD_COL": strSaludColor = v
    Case "MON_HTML": strMonitoresHTML = v
    Case "MON_PLAIN": strMonitoresPlano = v
   End Select
  End If
 Next
 If Len(Trim(manufacturer & "")) = 0 Then manufacturer = Trim(gEnc)
 If Len(Trim(manufacturer & "")) = 0 Then manufacturer = Trim(gCs)
 strDiscoPlano = strDiscosFisicosPlano & strParticionesPlano
 If Len(Trim(strSaludColor & "")) = 0 Then strSaludColor = "#007D32"
 If Len(Trim(strSaludDisco & "")) = 0 Then strSaludDisco = "OK"
End Sub
' ---3. RECOLECCIÓN DE OS, REINICIO E IDIOMA ---
For Each objOS in objWMIService.ExecQuery("Select Caption, BuildNumber, OSLanguage, LastBootUpTime from Win32_OperatingSystem")
 caption = objOS.Caption 
 buildNumber = CLng(objOS.BuildNumber)
 Select Case objOS.OSLanguage
 Case 1033: osLanguage = "en-US"
 Case 2057: osLanguage = "en-GB"
 Case 3082: osLanguage = "es-ES"
 Case 9226: osLanguage = "es-CO"
 Case 2058: osLanguage = "es-MX"
 Case Else: osLanguage = "ID: " & objOS.OSLanguage
 End Select
 dtm = objOS.LastBootUpTime 
 dAnio = Left(dtm, 4) : dMes = Mid(dtm, 5, 2) : dDia = Mid(dtm, 7, 2)
 hRaw = CInt(Mid(dtm, 9, 2)) : mRaw = Mid(dtm, 11, 2)
 ampm = "AM"
 h12 = hRaw
 If h12 >= 12 Then
 ampm = "PM"
 If h12 > 12 Then h12 = h12 - 12
 End If
 If h12 = 0 Then h12 = 12
 fechaHoraStr = dDia & "/" & dMes & "/" & dAnio & " - " & h12 & ":" & mRaw & " " & ampm
 dtBootDate = DateSerial(dAnio, dMes, dDia) + TimeSerial(hRaw, CInt(mRaw), 0)
 diasSin = DateDiff("d", dtBootDate, Now)
 lastBootHTML = fechaHoraStr
 lastBootPlano = fechaHoraStr
 If diasSin >= 30 Then 
 lastBootHTML = fechaHoraStr & " <span style='color:#d32f2f; font-weight:bold;'>(Reinicio Necesario)</span>"
 lastBootPlano = fechaHoraStr & " (REINICIO NECESARIO)"
 End If
Next
oReg.GetDWORDValue HKEY_LOCAL_MACHINE,strKeyPath,"UBR",dwValueUBR 
oReg.GetStringValue HKEY_LOCAL_MACHINE,strKeyPath,"DisplayVersion",strDisplayVer
SO = caption & " " & strDisplayVer & " (" & buildNumber & "." & dwValueUBR & ")"
' Antivirus KES 12
strAVNombre = "No detectado" : strAVVersion = "---" : avNecesitaActualizar = False
strAVEstado = "<span style='color:#d32f2f; font-weight:bold;'>No detectado</span>"
strAVEstadoPlano = "No detectado"
On Error Resume Next
Set colAV = GetObject("winmgmts:\\.\root\SecurityCenter2").ExecQuery("Select * from AntiVirusProduct")
For Each objAV In colAV
 If InStr(LCase(objAV.displayName), "kaspersky") > 0 Then
 strAVNombre = Replace(objAV.displayName, "Kaspersky Endpoint Security", "KES")
 stateHex = Right("000000" & Hex(objAV.productState), 6)
 If Mid(stateHex, 3, 2) = "10" Or Mid(stateHex, 3, 2) = "11" Then 
  strAVEstado = "<span style='color:#007D32; font-weight:bold;'>Activado (Protegido)</span>"
  strAVEstadoPlano = "Activado (Protegido)"
 Else 
  strAVEstado = "<span style='color:#d32f2f; font-weight:bold;'>Suspendido (Riesgo)</span>"
  strAVEstadoPlano = "Suspendido (Riesgo)"
 End If
 End If
Next
arrPaths = Array("SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall", "SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall")
For Each strP In arrPaths
 oReg.EnumKey HKEY_LOCAL_MACHINE, strP, arrSubKeys
 If Not IsNull(arrSubKeys) Then
 For Each subkey In arrSubKeys
  oReg.GetStringValue HKEY_LOCAL_MACHINE, strP & "\" & subkey, "DisplayName", sN
  If InStr(LCase(sN), "kaspersky") > 0 Then
  oReg.GetStringValue HKEY_LOCAL_MACHINE, strP & "\" & subkey, "DisplayVersion", sV
  If Left(sV, 3) = "12." Then
   strAVVersion = sV
   Dim arrVer : arrVer = Split(sV, ".")
   If UBound(arrVer) >= 1 Then
    Dim verMayor : verMayor = CInt(arrVer(0))
    Dim verMenor : verMenor = CInt(arrVer(1))
    ' Necesita actualizar solo si la version menor es estrictamente menor a 8
    ' Ej: 12.0-12.7 => Actualizar | 12.8, 12.12 => OK
    If verMayor = 12 And verMenor < 8 Then avNecesitaActualizar = True
   End If
   Exit For
  End If
  End If
 Next
 End If
Next
strAVVersionHTML = strAVVersion
If avNecesitaActualizar Then strAVVersionHTML = strAVVersion & " <span style='color:#d32f2f; font-weight:bold;'>(Actualizar)</span>"
strAVHTML = strAVNombre & " [" & strAVVersionHTML & "] - " & strAVEstado
strAVPlano = strAVNombre & " [" & strAVVersion & "] - " & strAVEstadoPlano
' --- BLOQUE RED AVANZADA ---
strIP = ""
strMAC = ""
strGateway = "No detectado"
Set colNet = objWMIService.ExecQuery("SELECT IPAddress, MACAddress, DefaultIPGateway FROM Win32_NetworkAdapterConfiguration WHERE IPEnabled = True")
For Each objItem In colNet
 esFiltroMonomeros = False
 tempIPs = ""
 If IsArray(objItem.IPAddress) Then 
 For Each addr In objItem.IPAddress 
  If Left(addr, 4) = "172." Then 
  tempIPs = tempIPs & addr & "<br>"
  esFiltroMonomeros = True
  End If
 Next 
 End If
 If esFiltroMonomeros Then
 strIP = strIP & tempIPs
 strMAC = strMAC & objItem.MACAddress & "<br>"
 If Not IsNull(objItem.DefaultIPGateway) Then 
  strGateway = objItem.DefaultIPGateway(0)
 End If
 End If
Next
If strIP = "" Then strIP = "<span style='color:#d32f2f; font-weight:bold;'>Fuera de Red Corporativa</span>"
If strMAC = "" Then strMAC = "No detectada"
' Versión Forti (misma para fila Software y observaciones PDF) cuando DisplayVersion del desinstalador viene vacío
Function FortinetVersOReg()
 Dim pRf, nV, vF
 FortinetVersOReg = ""
 For Each pRf In Array("SOFTWARE\Fortinet\FortiClient", "SOFTWARE\WOW6432Node\Fortinet\FortiClient", "SOFTWARE\Fortinet\FortiClient\CurrentVersion", "SOFTWARE\WOW6432Node\Fortinet\FortiClient\CurrentVersion")
  For Each nV In Array("Version", "DisplayVersion", "ProductVersion", "Build", "build")
   oReg.GetStringValue HKEY_LOCAL_MACHINE, pRf, nV, vF
   If Not IsNull(vF) And Len(Trim(CStr(vF))) > 0 Then
    FortinetVersOReg = Trim(CStr(vF))
    Exit Function
   End If
  Next
 Next
End Function
Function FortinetVersionDesdeExe(ByVal rutaExe)
 Dim svc, col, o, vTry
 FortinetVersionDesdeExe = ""
 If Len(Trim(rutaExe)) = 0 Then Exit Function
 On Error Resume Next
 Set svc = objWMIService
 For Each vTry In Array(Replace(rutaExe, "\", "\\"), Replace(LCase(rutaExe), "\", "\\"))
  Set col = svc.ExecQuery("SELECT Version FROM CIM_DataFile WHERE Name='" & Replace(vTry, "'", "''") & "'")
  For Each o In col
   FortinetVersionDesdeExe = Trim(CStr(o.Version & ""))
   Exit For
  Next
  If Len(FortinetVersionDesdeExe) > 0 Then Exit For
 Next
 If Err.Number <> 0 Then Err.Clear
 On Error GoTo 0
 If Len(FortinetVersionDesdeExe) = 0 Then FortinetVersionDesdeExe = FortinetVersionDesdeExePS(rutaExe)
End Function
Function FortinetVersionDesdeExePS(ByVal rutaExe)
 Dim sh, ex, ln, psPath
 FortinetVersionDesdeExePS = ""
 If Len(Trim(rutaExe)) = 0 Then Exit Function
 psPath = Replace(rutaExe, "'", "''")
 On Error Resume Next
 Set sh = CreateObject("WScript.Shell")
 Set ex = sh.Exec("powershell.exe -NoProfile -ExecutionPolicy Bypass -Command ""try { (Get-Item -LiteralPath '" & psPath & "').VersionInfo.FileVersion } catch { }""")
 Do While ex.Status = 0
  WScript.Sleep 40
 Loop
 ln = Trim(Replace(Replace(ex.StdOut.ReadAll(), vbCr, ""), vbLf, ""))
 If Len(ln) > 0 And InStr(LCase(ln), "get-item") = 0 And InStr(LCase(ln), "error") = 0 Then FortinetVersionDesdeExePS = ln
 If Err.Number <> 0 Then Err.Clear
 On Error GoTo 0
End Function
Function FortinetVersionDesdeExeBuscar()
 Dim sh, fso, r
 FortinetVersionDesdeExeBuscar = ""
 Set sh = CreateObject("WScript.Shell")
 Set fso = CreateObject("Scripting.FileSystemObject")
 For Each r In Array( _
  sh.ExpandEnvironmentStrings("%ProgramW6432%") & "\Fortinet\FortiClient\FortiClient.exe", _
  sh.ExpandEnvironmentStrings("%ProgramFiles%") & "\Fortinet\FortiClient\FortiClient.exe", _
  sh.ExpandEnvironmentStrings("%ProgramFiles(x86)%") & "\Fortinet\FortiClient\FortiClient.exe")
  If InStr(r, "%") = 0 And fso.FileExists(r) Then
   FortinetVersionDesdeExeBuscar = FortinetVersionDesdeExe(r)
   Exit Function
  End If
 Next
End Function
' VPN FortiClient: registro Desinstalar + nombres habituales Fortinet; respaldo exe si no hay clave visible (p. ej. WOW64)
strVPNHTML = "" : encontradoVPN = False
For Each strP In arrPaths
 oReg.EnumKey HKEY_LOCAL_MACHINE, strP, vSubKeys
 If Not IsNull(vSubKeys) Then
 For Each sk In vSubKeys
  oReg.GetStringValue HKEY_LOCAL_MACHINE, strP & "\" & sk, "DisplayName", vN
  If IsNull(vN) Then vN = ""
  oReg.GetStringValue HKEY_LOCAL_MACHINE, strP & "\" & sk, "QuietDisplayName", vQ
  If IsNull(vQ) Then vQ = ""
  vnComb = LCase(Trim(CStr(vN & "")) & " " & Trim(CStr(vQ & "")))
  If InStr(vnComb, "forticlient") > 0 Or (InStr(vnComb, "forti") > 0 And InStr(vnComb, "vpn") > 0) Or (InStr(vnComb, "fortinet") > 0 And InStr(vnComb, "client") > 0) Then
   oReg.GetStringValue HKEY_LOCAL_MACHINE, strP & "\" & sk, "DisplayVersion", vV
   If IsNull(vV) Then vV = ""
   strVPNHTML = Trim(CStr(vV))
   encontradoVPN = True : Exit For
  End If
 Next
 End If
 If encontradoVPN Then Exit For
Next
If Not encontradoVPN Then
 Dim shVpn, fsoVpn, rutaFc, vRegVpn
 Set shVpn = CreateObject("WScript.Shell")
 Set fsoVpn = CreateObject("Scripting.FileSystemObject")
 For Each rutaFc In Array( _
  shVpn.ExpandEnvironmentStrings("%ProgramW6432%") & "\Fortinet\FortiClient\FortiClient.exe", _
  shVpn.ExpandEnvironmentStrings("%ProgramFiles%") & "\Fortinet\FortiClient\FortiClient.exe", _
  shVpn.ExpandEnvironmentStrings("%ProgramFiles(x86)%") & "\Fortinet\FortiClient\FortiClient.exe")
  If InStr(rutaFc, "%") = 0 And fsoVpn.FileExists(rutaFc) Then
   encontradoVPN = True
   strVPNHTML = ""
   For Each pRutaFc In Array("SOFTWARE\Fortinet\FortiClient", "SOFTWARE\WOW6432Node\Fortinet\FortiClient", "SOFTWARE\Fortinet\FortiClient\CurrentVersion", "SOFTWARE\WOW6432Node\Fortinet\FortiClient\CurrentVersion")
    For Each nomVer In Array("Version", "DisplayVersion", "ProductVersion", "Build", "build")
     oReg.GetStringValue HKEY_LOCAL_MACHINE, pRutaFc, nomVer, vRegVpn
     If Not IsNull(vRegVpn) And Len(Trim(CStr(vRegVpn))) > 0 Then
      strVPNHTML = Trim(CStr(vRegVpn))
      Exit For
     End If
    Next
    If Len(strVPNHTML) > 0 Then Exit For
   Next
   Exit For
  End If
 Next
End If
' Igual que en la pestaña Software: completar versión (p. ej. 7.4.3.4726) para strVPNPlano / observaciones
If encontradoVPN And Len(Trim(strVPNHTML)) = 0 Then strVPNHTML = FortinetVersOReg()
If encontradoVPN And Len(Trim(strVPNHTML)) = 0 Then strVPNHTML = FortinetVersionDesdeExeBuscar()
' HTA Software: VPN solo en portátiles (prefijo ML / EL / SL); el reporte de mantenimiento sigue usando strVPNHTML / encontradoVPN igual
strFilaVPN = ""
If esLaptop Then
 strFilaVPN = "<div class='row'><span class='label'>VPN FortiClient:</span><span class='data'>"
 If Not encontradoVPN Then
  strFilaVPN = strFilaVPN & "<span style='color:#d32f2f; font-weight:bold;'>No Instalada</span>"
 Else
  If Len(strVPNHTML) = 0 Then strVPNHTML = "FortiClient"
  strFilaVPN = strFilaVPN & strVPNHTML
 End If
 strFilaVPN = strFilaVPN & "</span></div>"
End If
' BitLocker y Licencia
strFilaBit = "" : If buildNumber >= 10240 And esLaptop Then
 btSt = CreateObject("Shell.Application").NameSpace("C:").Self.ExtendedProperty("System.Volume.BitLockerProtection")
 If btSt = 1 Then strBitL = "<span style='color:#007D32; font-weight:bold;'>Activado (Protegido)</span>" Else strBitL = "<span style='color:#d32f2f; font-weight:bold;'>Suspendido (Riesgo)</span>"
 strFilaBit = "<div class='row'><span class='label'>BitLocker:</span><span class='data'>" & strBitL & "</span></div>"
End If
strWinLic = "No Activado" : strLicColor = "#d32f2f"
For Each objL In objWMIService.ExecQuery("Select LicenseStatus from SoftwareLicensingProduct Where PartialProductKey IS NOT NULL AND ApplicationID = '55c92734-d682-4d71-983e-d6ec3f16059f'")
 If objL.LicenseStatus = 1 Then strWinLic = "Activado" : strLicColor = "#007D32"
Next

' Dominio del ADsPath WinNT://DOMINIO/cuenta,tipo
Function AdsPathWinNTDominio(ByVal ads)
 Dim p1, p2
 AdsPathWinNTDominio = ""
 If Len(ads) < 9 Then Exit Function
 If LCase(Left(ads, 8)) <> "winnt://" Then Exit Function
 p1 = 9
 p2 = InStr(p1, ads, "/")
 If p2 > p1 Then AdsPathWinNTDominio = Mid(ads, p1, p2 - p1)
End Function

Function UsuarioEnGrupoADSIRec(ByVal domGrupo, ByVal nomGrupo, ByVal uDom, ByVal uNam, ByRef visited, ByVal depth)
 Dim clave, g, m, dMem
 UsuarioEnGrupoADSIRec = False
 If depth > 20 Then Exit Function
 If Len(domGrupo) = 0 Or Len(nomGrupo) = 0 Then Exit Function
 clave = LCase(domGrupo) & Chr(1) & LCase(nomGrupo)
 If visited.Exists(clave) Then Exit Function
 visited.Add clave, True
 On Error Resume Next
 Set g = GetObject("WinNT://" & domGrupo & "/" & nomGrupo & ",group")
 If Err.Number <> 0 Then Err.Clear: Set g = Nothing: Exit Function
 On Error GoTo 0
 For Each m In g.Members
  If LCase(m.Class) = "user" Then
   If LCase(Trim(m.Name)) = LCase(Trim(uNam)) Then
    dMem = AdsPathWinNTDominio(m.ADsPath)
    If LCase(Trim(dMem)) = LCase(Trim(uDom)) Then UsuarioEnGrupoADSIRec = True: Exit Function
   End If
  ElseIf LCase(m.Class) = "group" Then
   If UsuarioEnGrupoADSIRec(AdsPathWinNTDominio(m.ADsPath), m.Name, uDom, uNam, visited, depth + 1) Then UsuarioEnGrupoADSIRec = True: Exit Function
  End If
 Next
End Function

' Miembro efectivo de Administradores (SID S-1-5-32-544), incl. grupos de dominio anidados.
' whoami /groups refleja el token actual y evita recursión ADSI (muy lenta en dominio).
Function EsUsuarioMiembroAdministradoresLocal()
 Dim sh, txt, whoamiExe, fsoW, tmpWho, comspec, tf, cmdLine
 EsUsuarioMiembroAdministradoresLocal = False
 On Error Resume Next
 Set sh = CreateObject("WScript.Shell")
 Set fsoW = CreateObject("Scripting.FileSystemObject")
 whoamiExe = sh.ExpandEnvironmentStrings("%SystemRoot%") & "\System32\whoami.exe"
 If Not fsoW.FileExists(whoamiExe) Then whoamiExe = "whoami.exe"
 tmpWho = fsoW.BuildPath(sh.ExpandEnvironmentStrings("%TEMP%"), "suite_monomeros_whoami_groups.txt")
 If fsoW.FileExists(tmpWho) Then fsoW.DeleteFile tmpWho, True
 Err.Clear
 comspec = sh.ExpandEnvironmentStrings("%ComSpec%")
 ' Run oculto + salida a archivo: Exec() puede bloquear si el pipe stdout se llena (muchos grupos en dominio).
 cmdLine = comspec & " /c " & Chr(34) & whoamiExe & Chr(34) & " /groups 1>" & Chr(34) & tmpWho & Chr(34) & " 2>&1"
 sh.Run cmdLine, 0, True
 If Err.Number <> 0 Then
  Err.Clear
  EsUsuarioMiembroAdministradoresLocal = EsUsuarioMiembroAdministradoresLocalWmiAdsi()
  On Error GoTo 0
  Exit Function
 End If
 txt = ""
 If fsoW.FileExists(tmpWho) Then
  Set tf = fsoW.OpenTextFile(tmpWho, 1, False, 0)
  txt = tf.ReadAll()
  tf.Close
  On Error Resume Next
  fsoW.DeleteFile tmpWho, True
  On Error GoTo 0
 End If
 If Len(Trim(txt)) = 0 Then
  EsUsuarioMiembroAdministradoresLocal = EsUsuarioMiembroAdministradoresLocalWmiAdsi()
  On Error GoTo 0
  Exit Function
 End If
 If InStr(txt, "S-1-5-32-544") > 0 Then EsUsuarioMiembroAdministradoresLocal = True
 On Error GoTo 0
End Function

' Respaldo: WMI + recursión ADSI por cada grupo en Administradores (lento; solo si whoami falla).
Function EsUsuarioMiembroAdministradoresLocalWmiAdsi()
 Dim colG, objG, colM, objM, q, strSidActual, vis, colU, u
 EsUsuarioMiembroAdministradoresLocalWmiAdsi = False
 strSidActual = ""
 On Error Resume Next
 If Len(strUserAccountSid) > 0 Then
  strSidActual = strUserAccountSid
 Else
  Set colU = objWMIService.ExecQuery("SELECT SID FROM Win32_UserAccount WHERE Name='" & Replace(userName, "'", "''") & "' AND Domain='" & Replace(userDomain, "'", "''") & "'")
  For Each u In colU
   strSidActual = u.SID
   Exit For
  Next
  Err.Clear
 End If
 Set colG = objWMIService.ExecQuery("SELECT Domain,Name FROM Win32_Group WHERE SID='S-1-5-32-544'")
 For Each objG In colG
  q = "Associators of {Win32_Group.Domain='" & Replace(objG.Domain, "'", "''") & "',Name='" & Replace(objG.Name, "'", "''") & "'} WHERE AssocClass=Win32_GroupUser"
  Set colM = objWMIService.ExecQuery(q)
  If Err.Number = 0 Then
   For Each objM In colM
    If objM.Path_.Class = "Win32_UserAccount" Then
     If Len(strSidActual) > 0 And Len(objM.SID) > 0 Then
      If strSidActual = objM.SID Then EsUsuarioMiembroAdministradoresLocalWmiAdsi = True: On Error GoTo 0: Exit Function
     End If
     If LCase(Trim(objM.Domain)) = LCase(Trim(userDomain)) And LCase(Trim(objM.Name)) = LCase(Trim(userName)) Then EsUsuarioMiembroAdministradoresLocalWmiAdsi = True: On Error GoTo 0: Exit Function
    ElseIf objM.Path_.Class = "Win32_Group" Then
     Set vis = CreateObject("Scripting.Dictionary")
     If UsuarioEnGrupoADSIRec(objM.Domain, objM.Name, userDomain, userName, vis, 0) Then EsUsuarioMiembroAdministradoresLocalWmiAdsi = True: On Error GoTo 0: Exit Function
    End If
   Next
  Else
   Err.Clear
  End If
 Next
 On Error GoTo 0
End Function

Function ObtenerDatosCertificadoUsuario()
 Dim info, sh, cmd, runCmd, salida, partes, i, fsoTmp, tmpFile, fTmp
 ReDim info(6)
 For i = 0 To 6
  info(i) = "N/D"
 Next

 On Error Resume Next
 Set sh = CreateObject("WScript.Shell")
cmd = "powershell -NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -Command " & Chr(34) & _
       "$ErrorActionPreference='SilentlyContinue'; " & _
       "$cert = Get-ChildItem Cert:\CurrentUser\My | Where-Object { $_.HasPrivateKey -and $_.NotAfter -gt (Get-Date) } | Sort-Object NotAfter -Descending | Select-Object -First 1; " & _
       "if ($cert) { " & _
       "  $cn = ($cert.Subject -split ',\s*' | Where-Object { $_ -like 'CN=*' } | Select-Object -First 1); " & _
       "  if ($cn) { $cn = $cn.Substring(3) } else { $cn = $cert.Subject }; " & _
       "  $nb = $cert.NotBefore.ToString('dd/MM/yyyy HH:mm'); " & _
       "  $na = $cert.NotAfter.ToString('dd/MM/yyyy HH:mm'); " & _
       "  Write-Output ($cn + '|' + $cert.Subject + '|' + $cert.Issuer + '|' + $cert.SerialNumber + '|' + $cert.Thumbprint + '|' + $nb + '|' + $na) " & _
       "}" & Chr(34)
 Set fsoTmp = CreateObject("Scripting.FileSystemObject")
 tmpFile = sh.ExpandEnvironmentStrings("%TEMP%") & "\cert_monomeros_out.txt"
 On Error Resume Next
 If fsoTmp.FileExists(tmpFile) Then fsoTmp.DeleteFile tmpFile, True
 On Error GoTo 0
 runCmd = "cmd /c " & cmd & " > " & Chr(34) & tmpFile & Chr(34) & " 2>nul"
 sh.Run runCmd, 0, True
 If fsoTmp.FileExists(tmpFile) Then
  Set fTmp = fsoTmp.OpenTextFile(tmpFile, 1, False)
  salida = Trim(fTmp.ReadAll())
  fTmp.Close
  On Error Resume Next
  fsoTmp.DeleteFile tmpFile, True
  On Error GoTo 0
  If InStr(salida, "|") > 0 Then
   partes = Split(salida, "|")
   If UBound(partes) >= 6 Then
    For i = 0 To 6
     info(i) = CStr(partes(i))
    Next
   End If
  End If
 End If
 On Error GoTo 0

 ObtenerDatosCertificadoUsuario = info
End Function

' Salida de net user: probar codificaciones y elegir la que contiene texto reconocible (UTF-16 primero suele leer mal salidas ANSI de cmd).
Function PuntuacionTextoNetUser(ByVal t)
 Dim s
 s = 0
 If Len(t) < 10 Then PuntuacionTextoNetUser = 0 : Exit Function
 If InStr(t, "contrase") > 0 Or InStr(t, "Contrase") > 0 Then s = s + 10
 If InStr(LCase(t), "ultimo cambio") > 0 Then s = s + 5
 If InStr(LCase(t), "expira") > 0 Then s = s + 5
 If InStr(LCase(t), "password") > 0 Then s = s + 4
 If InStr(LCase(t), "usuario") > 0 Or InStr(LCase(t), "user name") > 0 Then s = s + 2
 If InStr(t, "/") > 0 And InStr(t, "202") > 0 Then s = s + 3
 PuntuacionTextoNetUser = s
End Function

Function LeerArchivoNetUser(path)
 Dim stm, t, arrCh, ix, bestT, bestSc, sc
 bestT = "" : bestSc = -1
 arrCh = Array("windows-1252", "ibm850", "utf-8", "utf-16le")
 For ix = 0 To UBound(arrCh)
  t = ""
  On Error Resume Next
  Set stm = CreateObject("ADODB.Stream")
  stm.Type = 2
  stm.Charset = arrCh(ix)
  stm.Open
  stm.LoadFromFile path
  If Err.Number = 0 Then t = stm.ReadText
  stm.Close
  Set stm = Nothing
  Err.Clear
  On Error GoTo 0
  sc = PuntuacionTextoNetUser(t)
  If sc > bestSc Then bestSc = sc : bestT = t
  If bestSc >= 16 Then Exit For
 Next
 LeerArchivoNetUser = bestT
End Function

Function ExtraerValorDespuesFechaEnLinea(ByVal ln)
 Dim re, ms
 ExtraerValorDespuesFechaEnLinea = ""
 On Error Resume Next
 Set re = CreateObject("VBScript.RegExp")
 re.Pattern = "\d{1,2}/\d{1,2}/\d{4}"
 re.Global = False
 re.IgnoreCase = True
 Set ms = re.Execute(ln)
 If Err.Number <> 0 Then Err.Clear : Set re = Nothing : Exit Function
 If ms.Count > 0 Then
  ExtraerValorDespuesFechaEnLinea = Trim(Mid(ln, ms(0).FirstIndex + 1))
 End If
 On Error GoTo 0
End Function

Function NormalizaLineaNetUser(ByVal ln)
 NormalizaLineaNetUser = LCase(Replace(Replace(Replace(Replace(ln, "Ú", "u"), "ú", "u"), "Ó", "o"), "ó", "o"))
End Function

' Acumula nombres de grupo (salida net user, lineas con *) en blob separado por vbLf, sin duplicados.
Sub NetUserAnexarGruposLinea(ByVal ln, ByRef blob)
 Dim q, nombre, resto
 resto = ln
 Do
  q = InStr(resto, "*")
  If q = 0 Then Exit Do
  nombre = Trim(Mid(resto, q + 1))
  If Len(nombre) = 0 Then Exit Do
  If InStr(nombre, "*") > 0 Then nombre = Trim(Left(nombre, InStr(nombre, "*") - 1))
  If Len(nombre) > 0 Then
   If Len(blob) = 0 Then
    blob = nombre
   ElseIf InStr(vbLf & blob & vbLf, vbLf & nombre & vbLf) = 0 Then
    blob = blob & vbLf & nombre
   End If
  End If
  resto = Mid(resto, q + 1)
 Loop
End Sub

Function EsFinSeccionGruposGlobalesNetUser(ByVal t)
 Dim u
 EsFinSeccionGruposGlobalesNetUser = False
 u = LCase(Trim(t))
 If Len(u) = 0 Then Exit Function
 If InStr(u, "miembros del grupo local") > 0 Then EsFinSeccionGruposGlobalesNetUser = True : Exit Function
 If InStr(u, "local group memberships") > 0 Then EsFinSeccionGruposGlobalesNetUser = True : Exit Function
 If InStr(u, "comando completado") > 0 Then EsFinSeccionGruposGlobalesNetUser = True : Exit Function
 If InStr(u, "command completed") > 0 Then EsFinSeccionGruposGlobalesNetUser = True : Exit Function
 If InStr(u, "perfil de usuario") > 0 Then EsFinSeccionGruposGlobalesNetUser = True : Exit Function
 If InStr(u, "user profile") > 0 Then EsFinSeccionGruposGlobalesNetUser = True : Exit Function
End Function

' Texto tras la etiqueta Comentario / Comment (salida net user), para mostrar como Cargo en HTA.
Function NetUserExtraerComentarioLinea(ByVal ln)
 Dim p, val, pl
 NetUserExtraerComentarioLinea = ""
 pl = LCase(ln)
 p = InStr(pl, "comentario")
 If p > 0 Then
  val = Trim(Mid(ln, p + Len("comentario")))
 Else
  p = InStr(pl, "comment")
  If p > 0 Then val = Trim(Mid(ln, p + Len("comment")))
 End If
 If Len(val) > 0 Then NetUserExtraerComentarioLinea = val
End Function

' Rellena variables planas + HTML (seguro) para ultimo cambio y expiracion dominio; outGruposHTML = grupos globales net user (solo HTA); outCargoHTML = Comentario (Cargo).
Sub ObtenerNetUserDominioContrasena(ByRef outUltimo, ByRef outExpira, ByRef htmlUltimo, ByRef htmlExpira, ByRef outGruposHTML, ByRef outCargoHTML)
 Dim sh, fso, tmpFile, runCmd, fullText, lines, i, ln, t, pl2
 Dim vUlt, vExp, vCom
 Dim enSecGrupos, blobGr, arrG, k
 outUltimo = "N/D"
 outExpira = "N/D"
 htmlUltimo = "<span style='color:#666;'>N/D</span>"
 htmlExpira = "<span style='color:#666;'>N/D</span>"
 outGruposHTML = "<span style='color:#666;'>N/D</span>"
 outCargoHTML = "<span style='color:#666;'>N/D</span>"
 vUlt = ""
 vExp = ""
 vCom = ""
 enSecGrupos = False
 blobGr = ""
 Set sh = CreateObject("WScript.Shell")
 Set fso = CreateObject("Scripting.FileSystemObject")
 tmpFile = sh.ExpandEnvironmentStrings("%TEMP%") & "\netuser_monomeros.txt"
 On Error Resume Next
 If fso.FileExists(tmpFile) Then fso.DeleteFile tmpFile, True
 On Error GoTo 0
 runCmd = "cmd /c net user " & Chr(34) & userName & Chr(34) & " "
 If UCase(Trim(userDomain)) <> UCase(Trim(computerName)) Then runCmd = runCmd & "/domain "
 runCmd = runCmd & ">" & Chr(34) & tmpFile & Chr(34) & " 2>&1"
 sh.Run runCmd, 0, True
 fullText = ""
 If fso.FileExists(tmpFile) Then
  fullText = LeerArchivoNetUser(tmpFile)
  On Error Resume Next
  fso.DeleteFile tmpFile, True
  On Error GoTo 0
 End If
 If Len(fullText) > 0 Then
  fullText = Replace(fullText, vbCr, "")
  lines = Split(fullText, vbLf)
  For i = 0 To UBound(lines)
   ln = lines(i)
   t = NormalizaLineaNetUser(ln)
   If enSecGrupos Then
    If EsFinSeccionGruposGlobalesNetUser(t) Then
     enSecGrupos = False
    Else
     NetUserAnexarGruposLinea ln, blobGr
    End If
   Else
    If InStr(LCase(t), "miembros del grupo global") > 0 Or InStr(LCase(t), "global group memberships") > 0 Then
     enSecGrupos = True
     NetUserAnexarGruposLinea ln, blobGr
    End If
   End If
   If InStr(t, "ultimo cambio de contrase") > 0 Or InStr(t, "ltimo cambio de contrase") > 0 Then
    vUlt = ExtraerValorDespuesFechaEnLinea(ln)
   ElseIf InStr(t, "la contrase") > 0 And InStr(t, "expira") > 0 And InStr(t, "ultimo cambio") = 0 Then
    vExp = ExtraerValorDespuesFechaEnLinea(ln)
   ElseIf InStr(1, t, "password last set", vbTextCompare) > 0 Then
    If Len(vUlt) = 0 Then vUlt = ExtraerValorDespuesFechaEnLinea(ln)
   ElseIf InStr(1, t, "password expires", vbTextCompare) > 0 Then
    If Len(vExp) = 0 Then vExp = ExtraerValorDespuesFechaEnLinea(ln)
   End If
   If Len(vCom) = 0 Then
    pl2 = LCase(Trim(ln))
    If Left(pl2, 10) = "comentario" Or Left(pl2, 7) = "comment" Or InStr(pl2, "comentario") > 0 Then
     vCom = NetUserExtraerComentarioLinea(ln)
    ElseIf InStr(pl2, "comment") > 0 Then
     vCom = NetUserExtraerComentarioLinea(ln)
    End If
   End If
  Next
 End If
 If Len(vUlt) > 0 Then
  outUltimo = vUlt
  htmlUltimo = HtmlEncodeDom(vUlt)
 End If
 If Len(vExp) > 0 Then
  If UCase(Trim(vExp)) = "N/A" Then
   outExpira = "La Contrase" & ChrW(&H00F1) & "a Nunca Expira"
   htmlExpira = "<span style='color:#d32f2f; font-weight:bold;'>" & HtmlEncodeDom(outExpira) & "</span>"
  Else
   outExpira = vExp
   htmlExpira = HtmlEncodeDom(vExp)
  End If
 ElseIf Len(fullText) > 0 Then
  outExpira = "La Contrase" & ChrW(&H00F1) & "a Nunca Expira"
  htmlExpira = "<span style='color:#d32f2f; font-weight:bold;'>" & HtmlEncodeDom(outExpira) & "</span>"
 End If
 If Len(Trim(blobGr)) > 0 Then
  arrG = Split(Trim(blobGr), vbLf)
  outGruposHTML = ""
  For k = 0 To UBound(arrG)
   If Len(Trim(arrG(k))) > 0 Then outGruposHTML = outGruposHTML & "&#8226; " & HtmlEncodeDom(Trim(arrG(k))) & "<br/>"
  Next
 End If
 If Len(Trim(vCom)) > 0 Then
  outCargoHTML = "<span style='color:#000000;'>" & HtmlEncodeDom(Trim(vCom)) & "</span>"
 End If
End Sub

Function HtmlEncodeDom(ByVal s)
 Dim r
 r = Replace(s, "&", "&amp;")
 r = Replace(r, "<", "&lt;")
 r = Replace(r, ">", "&gt;")
 r = Replace(r, Chr(34), "&quot;")
 HtmlEncodeDom = r
End Function

' Texto plano para datos del reporte (evita que queden etiquetas HTML y falle el SI/NO del checklist VPN).
Function TextoPlanoSinHTML(ByVal s)
 Dim re, t
 TextoPlanoSinHTML = Trim(CStr(s))
 If Len(TextoPlanoSinHTML) = 0 Then Exit Function
 On Error Resume Next
 Set re = CreateObject("VBScript.RegExp")
 re.Pattern = "<[^>]*>"
 re.Global = True
 t = Trim(re.Replace(TextoPlanoSinHTML, ""))
 If Err.Number = 0 Then TextoPlanoSinHTML = t
 Err.Clear
 On Error GoTo 0
 TextoPlanoSinHTML = Trim(Replace(Replace(TextoPlanoSinHTML, "&nbsp;", " "), Chr(160), " "))
End Function

' Primera fecha dd/mm/aaaa en texto (salida net user); sin I/O adicional.
Function PrimerFechaDDMMAAAAEnTexto(ByVal s)
 Dim re, ms
 PrimerFechaDDMMAAAAEnTexto = ""
 On Error Resume Next
 Set re = CreateObject("VBScript.RegExp")
 re.Pattern = "\d{1,2}/\d{1,2}/\d{4}"
 re.Global = False
 re.IgnoreCase = True
 Set ms = re.Execute(s)
 If Err.Number <> 0 Then Err.Clear : Set re = Nothing : Exit Function
 If ms.Count > 0 Then PrimerFechaDDMMAAAAEnTexto = ms(0).Value
 On Error GoTo 0
End Function

' Dias de calendario hasta la fecha de expiracion (999 = no aplica / sin fecha).
Function DiasCalendarioHastaFechaNetUser(ByVal s)
 Dim p, d
 DiasCalendarioHastaFechaNetUser = 999
 If Len(Trim(s)) = 0 Then Exit Function
 If InStr(LCase(s), "nunca") > 0 Or InStr(LCase(s), "never") > 0 Then Exit Function
 p = PrimerFechaDDMMAAAAEnTexto(s)
 If Len(p) = 0 Then Exit Function
 On Error Resume Next
 d = CDate(p)
 If Err.Number <> 0 Then Err.Clear: Exit Function
 On Error GoTo 0
 DiasCalendarioHastaFechaNetUser = DateDiff("d", Date, d)
End Function

' ==============================================================================
' --- NUEVO: FUNCIÓN PARA GENERAR PDF DE REPORTE DE MANTENIMIENTO ---
' Genera/actualiza un VBS auxiliar con los datos ya embebidos.
' Usa Microsoft Word (COM) - compatible con Office 2013 64-bit en adelante.
' ==============================================================================
Function GenerarReporteMantenimiento()
 Dim strFecha, strTipoEquipo, strVPNPlano
 Dim strPDFPath, strAuxPath
 Dim fsoAux, fAux, oShell
 Dim L, Q, s
 Dim certInfo
 ' Largo unificado linea firma / linea punteada (columna derecha; ajustar nFirmaLin si hace falta)
 Dim nFirmaLin, strLinFirma, strTokResp
 nFirmaLin = 54
 strLinFirma = String(nFirmaLin, "_")
 strTokResp = "strResponsable"

 Dim hora24, hora12, sufijoAMPM
 hora24 = Hour(Now)
 hora12 = hora24 Mod 12
 If hora12 = 0 Then hora12 = 12
 sufijoAMPM = "AM"
 If hora24 >= 12 Then sufijoAMPM = "PM"
 strFecha      = Day(Now) & "/" & Month(Now) & "/" & Year(Now) & " - " & Right("0" & hora12,2) & ":" & Right("0" & Minute(Now),2) & " " & sufijoAMPM
 strTipoEquipo = "PC"
If esLaptop Then strTipoEquipo = "Portatil"
If Left(UCase(computerName),2)="MW" Or Left(UCase(computerName),2)="EW" Or Left(UCase(computerName),2)="SW" Then strTipoEquipo = "Workstation"
 ' VPN en .dat / checklist: mismo criterio que Copy.vbs (valor plano desde strVPNHTML, sin TextoPlanoSinHTML); aplica a todo equipo (no solo esLaptop)
 If encontradoVPN Then
  strVPNPlano = Trim(CStr(strVPNHTML & ""))
  If Len(strVPNPlano) = 0 Then strVPNPlano = "FortiClient"
 Else
  strVPNPlano = "No Instalada"
 End If
 certInfo = ObtenerDatosCertificadoUsuario()

 strPDFPath = CreateObject("WScript.Shell").ExpandEnvironmentStrings("%USERPROFILE%\Reporte_Mantenimiento_" & computerName & ".pdf")
 strAuxPath = CreateObject("WScript.Shell").ExpandEnvironmentStrings("%TEMP%") & "\gen_reporte_monomeros.vbs"
 Dim fsoLogoSrc, strLogoPath, strLogoPathAlt
 Set fsoLogoSrc = CreateObject("Scripting.FileSystemObject")
 strLogoPath = strSuiteInstallDir & "\Logo_MCV.png"
 strLogoPathAlt = strSuiteInstallDir & "\assets\Logo_MCV.png"
 If (Not fsoLogoSrc.FileExists(strLogoPath)) And fsoLogoSrc.FileExists(strLogoPathAlt) Then
  strLogoPath = strLogoPathAlt
 End If

 L = Chr(13) & Chr(10)
 Q = Chr(34)
 s = ""

 ' Limpiar datos - solo eliminar saltos de línea que romperían el CSV
 Dim dFecha    : dFecha    = strFecha
 Dim dResp     : dResp     = Replace(Replace(fullName,           Chr(13),""), Chr(10),"")
 Dim dOper     : dOper     = Replace(Replace(userInfoBase,       Chr(13),""), Chr(10),"")
 Dim dMarca    : dMarca    = Replace(Replace(manufacturer,       Chr(13),""), Chr(10),"")
 Dim dModelo   : dModelo   = Replace(Replace(model,              Chr(13),""), Chr(10),"")
 Dim dNombre   : dNombre   = Replace(Replace(computerName,       Chr(13),""), Chr(10),"")
 Dim dSerial   : dSerial   = Replace(Replace(serviceTag,         Chr(13),""), Chr(10),"")
 Dim dSO       : dSO       = Replace(Replace(SO,                 Chr(13),""), Chr(10),"")
 Dim dAVNom    : dAVNom    = Replace(Replace(strAVNombre,        Chr(13),""), Chr(10),"")
 Dim dAVVer    : dAVVer    = Replace(Replace(strAVVersion,       Chr(13),""), Chr(10),"")
 Dim dAVEst    : dAVEst    = Replace(Replace(strAVEstadoPlano,   Chr(13),""), Chr(10),"")
 Dim dVPN      : dVPN      = Replace(Replace(strVPNPlano,        Chr(13),""), Chr(10),"")
 Dim dMon      : dMon      = Replace(Replace(strMonitoresPlano,  Chr(13),""), Chr(10),"")
 Dim dSMART    : dSMART    = Replace(Replace(strSaludDisco,      Chr(13),""), Chr(10),"")
 Dim dRein     : dRein     = Replace(Replace(lastBootPlano,      Chr(13),""), Chr(10),"")
 Dim dTipo     : dTipo     = strTipoEquipo
 Dim dPDF      : dPDF      = strPDFPath
 Dim dCertCN   : dCertCN   = Replace(Replace(CStr(certInfo(0)), Chr(13),""), Chr(10),"")
 Dim dCertSubj : dCertSubj = Replace(Replace(CStr(certInfo(1)), Chr(13),""), Chr(10),"")
 Dim dCertIss  : dCertIss  = Replace(Replace(CStr(certInfo(2)), Chr(13),""), Chr(10),"")
 Dim dCertSer  : dCertSer  = Replace(Replace(CStr(certInfo(3)), Chr(13),""), Chr(10),"")
 Dim dCertTh   : dCertTh   = Replace(Replace(CStr(certInfo(4)), Chr(13),""), Chr(10),"")
 Dim dCertNB   : dCertNB   = Replace(Replace(CStr(certInfo(5)), Chr(13),""), Chr(10),"")
 Dim dCertNA   : dCertNA   = Replace(Replace(CStr(certInfo(6)), Chr(13),""), Chr(10),"")
 Dim dCPU      : dCPU      = Replace(Replace(strCPUPlano, Chr(13),""), Chr(10),"")
 Dim dRAM      : dRAM      = CStr(totalRAM) & " GB"
 Dim dSlots    : dSlots    = Replace(Replace(strSlotsPlano, Chr(13),""), Chr(10),"")
 Dim dDiscos   : dDiscos   = Replace(Replace(Replace(Replace(strDiscosFisicosPlano, "<b>", ""), "</b>", ""), Chr(13),""), Chr(10),"")
 Dim dParts    : dParts    = Replace(Replace(strParticionesPlano, Chr(13),""), Chr(10),"")
 Dim dBat      : dBat      = Replace(Replace(strBateriaPlano, Chr(13),""), Chr(10),"")
 If Trim(dBat) = "" Then dBat = "N/A"
 ' Guardar datos en archivo separado usando Chr(1) como separador seguro
 Dim strDatosPath : strDatosPath = CreateObject("WScript.Shell").ExpandEnvironmentStrings("%TEMP%") & "\datos_reporte.dat"
 Dim SEP : SEP = Chr(1)
 Dim fsoDat : Set fsoDat = CreateObject("Scripting.FileSystemObject")
 Dim fDat : Set fDat = fsoDat.CreateTextFile(strDatosPath, True, False)
 fDat.Write dFecha  & SEP & dResp   & SEP & dOper   & SEP & dMarca  & SEP & _
            dModelo & SEP & dNombre & SEP & dSerial  & SEP & dSO     & SEP & _
            dAVNom  & SEP & dAVVer  & SEP & dAVEst   & SEP & dVPN    & SEP & _
           dMon    & SEP & dSMART  & SEP & dRein     & SEP & dTipo   & SEP & dPDF & SEP & _
           dCertCN & SEP & dCertSubj & SEP & dCertIss & SEP & dCertSer & SEP & dCertTh & SEP & dCertNB & SEP & dCertNA & SEP & _
           dCPU & SEP & dRAM & SEP & dSlots & SEP & dDiscos & SEP & dParts & SEP & dBat & SEP & dSerial
 fDat.Close

 ' ============================================================
 ' SCRIPT AUXILIAR - encabezado y constantes
 ' ============================================================
 s = s & "Const wdAlignParagraphCenter = 1" & L
 s = s & "Const wdAlignParagraphLeft   = 0" & L
 s = s & "Const wdLineStyleSingle      = 1" & L
 s = s & "Const wdColorGreen      = 510976"   & L
 s = s & "Const wdColorLightGreen = 13434828" & L
 s = s & "Const wdColorGray       = 15921906" & L
s = s & "Const wdColorRed        = 255"      & L
 s = s & "Const wdColorWhite      = 16777215" & L
 s = s & "Const wdColorBlack      = 0"        & L
 s = s & "Const wdCellAlignVerticalCenter = 1" & L
 s = s & "Const wdExportFormatPDF = 17"       & L
 s = s & "" & L

 ' Variables de datos - leídas desde archivo .dat (evita problemas con caracteres especiales)
 Dim strDatosPathAux : strDatosPathAux = CreateObject("WScript.Shell").ExpandEnvironmentStrings("%TEMP%") & "\datos_reporte.dat"
 s = s & "Dim fsoDat : Set fsoDat=CreateObject(" & Q & "Scripting.FileSystemObject" & Q & ")" & L
 s = s & "Dim fDat : Set fDat=fsoDat.OpenTextFile(" & Q & strDatosPathAux & Q & ",1)" & L
 s = s & "Dim arrD : arrD=Split(fDat.ReadAll(),Chr(1))" & L
 s = s & "fDat.Close" & L
 s = s & "strFecha       = arrD(0)"  & L
 s = s & "strResponsable = arrD(1)"  & L
 s = s & "strNombreFirmaUsr = Replace(Replace(strResponsable, " & Q & " " & Q & ", Chr(160)), vbTab, Chr(160))" & L
 s = s & "strOperadoPor  = arrD(2)"  & L
 s = s & "strMarca       = arrD(3)"  & L
 s = s & "strModelo      = arrD(4)"  & L
 s = s & "strNombreEq    = arrD(5)"  & L
 s = s & "strSerial      = arrD(6)"  & L
 s = s & "strSO          = arrD(7)"  & L
 s = s & "strAVNom2      = arrD(8)"  & L
 s = s & "strAVVer2      = arrD(9)"  & L
 s = s & "strAVEst2      = arrD(10)" & L
 s = s & "strVPN2        = arrD(11)" & L
 s = s & "strMon2        = arrD(12)" & L
 s = s & "strSMART2      = arrD(13)" & L
 s = s & "strRein2       = arrD(14)" & L
 s = s & "strTipo2       = arrD(15)" & L
 s = s & "strPDFPath     = arrD(16)" & L
s = s & "strCertCN      = arrD(17)" & L
s = s & "strCertSubj    = arrD(18)" & L
s = s & "strCertIss     = arrD(19)" & L
s = s & "strCertSer     = arrD(20)" & L
s = s & "strCertThumb   = arrD(21)" & L
s = s & "strCertNB      = arrD(22)" & L
s = s & "strCertNA      = arrD(23)" & L
s = s & "strCPU2        = arrD(24)" & L
s = s & "strRAM2        = arrD(25)" & L
s = s & "strSlots2      = arrD(26)" & L
s = s & "strDiscos2     = arrD(27)" & L
s = s & "strPart2       = arrD(28)" & L
s = s & "strBat2        = arrD(29)" & L
s = s & "strSerialHW2   = arrD(30)" & L
s = s & "strCertThumbL1 = strCertThumb" & L
s = s & "strCertThumbL2 = " & Q & Q & L
s = s & "strLogoPath    = " & Q & Replace(strLogoPath, Q, Q & Q) & Q & L
s = s & "Set fsoLogo=CreateObject(" & Q & "Scripting.FileSystemObject" & Q & ")" & L
s = s & "If Len(strCertThumb) > 0 Then" & L
s = s & " pHuella = Int((Len(strCertThumb)+1)/2)" & L
s = s & " strCertThumbL1 = Left(strCertThumb,pHuella)" & L
s = s & " strCertThumbL2 = Mid(strCertThumb,pHuella+1)" & L
s = s & "End If" & L
 s = s & "" & L

 ' Checks automaticos
s = s & "boxOff=ChrW(9744) : boxOn=ChrW(9745)" & L
s = s & "avSI=boxOff : avNO=boxOn" & L
s = s & "If Trim(LCase(strAVNom2))<>" & Q & "no detectado" & Q & " And Trim(strAVNom2)<>" & Q & "---" & Q & " Then avSI=boxOn : avNO=boxOff" & L
s = s & "vpnSI=boxOff : vpnNO=boxOn" & L
s = s & "If strVPN2<>" & Q & "No Instalada" & Q & " And strVPN2<>" & Q & "N/A" & Q & " Then vpnSI=boxOn : vpnNO=boxOff" & L
s = s & "diagSI=boxOff : diagNO=boxOn" & L
s = s & "If strSMART2=" & Q & "OK" & Q & " Then diagSI=boxOn : diagNO=boxOff" & L
s = s & "tipoPC=" & Q & "PC " & Q & " & boxOff : If strTipo2=" & Q & "PC" & Q & " Then tipoPC=" & Q & "PC " & Q & " & boxOn" & L
s = s & "tipoWS=" & Q & "Workstation " & Q & " & boxOff : If strTipo2=" & Q & "Workstation" & Q & " Then tipoWS=" & Q & "Workstation " & Q & " & boxOn" & L
s = s & "tipoLap=" & Q & "Portatil " & Q & " & boxOff : If strTipo2=" & Q & "Portatil" & Q & " Then tipoLap=" & Q & "Portatil " & Q & " & boxOn" & L
 s = s & "" & L

 ' ============================================================
 ' Iniciar Word
 ' ============================================================
 s = s & "On Error Resume Next" & L
 s = s & "Set oWord=CreateObject(" & Q & "Word.Application" & Q & ")" & L
 s = s & "If Err.Number<>0 Then MsgBox " & Q & "No se pudo abrir Word." & Q & ",16," & Q & "Error" & Q & " : WScript.Quit" & L
 s = s & "On Error GoTo 0" & L
 s = s & "oWord.Visible=False" & L
 s = s & "Set oDoc=oWord.Documents.Add()" & L
 s = s & "With oDoc.PageSetup" & L
 s = s & " .PageWidth=oWord.CentimetersToPoints(21)" & L
 s = s & " .PageHeight=oWord.CentimetersToPoints(29.7)" & L
 s = s & " .TopMargin=oWord.CentimetersToPoints(1.5)" & L
 s = s & " .BottomMargin=oWord.CentimetersToPoints(1.5)" & L
 s = s & " .LeftMargin=oWord.CentimetersToPoints(1.5)" & L
 s = s & " .RightMargin=oWord.CentimetersToPoints(1.5)" & L
 s = s & "End With" & L
 s = s & "" & L

 ' Función auxiliar para aplicar borde a tabla
 s = s & "Sub SetBorder(t)" & L
 s = s & " t.Borders.InsideLineStyle=wdLineStyleSingle" & L
 s = s & " t.Borders.OutsideLineStyle=wdLineStyleSingle" & L
 s = s & "End Sub" & L
 s = s & "" & L

 ' Función auxiliar para celda con fondo verde y texto blanco
 s = s & "Sub CeldaVerde(cel, txt, negrita)" & L
 s = s & " cel.Shading.BackgroundPatternColor=RGB(0,110,56)" & L
 s = s & " cel.VerticalAlignment=wdCellAlignVerticalCenter" & L
 s = s & " cel.Range.Text=txt" & L
 s = s & " cel.Range.Font.Bold=negrita" & L
 s = s & " cel.Range.Font.Size=9" & L
 s = s & " cel.Range.Font.Color=wdColorWhite" & L
 s = s & "End Sub" & L
 s = s & "" & L

 ' ============================================================
 ' ENCABEZADO - tabla 1 fila x 3 columnas
 ' ============================================================
 s = s & "Set oTbl=oDoc.Tables.Add(oDoc.Content,1,3)" & L
 s = s & "oTbl.PreferredWidthType=2 : oTbl.PreferredWidth=100" & L
s = s & "oTbl.Columns(1).PreferredWidthType=2 : oTbl.Columns(1).PreferredWidth=30" & L
s = s & "oTbl.Columns(2).PreferredWidthType=2 : oTbl.Columns(2).PreferredWidth=60" & L
s = s & "oTbl.Columns(3).PreferredWidthType=2 : oTbl.Columns(3).PreferredWidth=10" & L
s = s & "oTbl.Rows(1).HeightRule=1 : oTbl.Rows(1).Height=oWord.CentimetersToPoints(2.2)" & L
 s = s & "With oTbl.Cell(1,1)" & L
s = s & " .Shading.BackgroundPatternColor=wdColorWhite" & L
 s = s & " .VerticalAlignment=wdCellAlignVerticalCenter" & L
s = s & " If fsoLogo.FileExists(strLogoPath) Then" & L
s = s & "  .Range.Text=" & Q & Q & L
s = s & "  Set rgLogo=.Range" & L
s = s & "  rgLogo.ParagraphFormat.Alignment=wdAlignParagraphCenter" & L
s = s & "  rgLogo.ParagraphFormat.SpaceBefore=0 : rgLogo.ParagraphFormat.SpaceAfter=0" & L
s = s & "  Set ilsLogo=rgLogo.InlineShapes.AddPicture(strLogoPath,False,True)" & L
s = s & "  ilsLogo.LockAspectRatio=True" & L
s = s & "  ilsLogo.Width=oWord.CentimetersToPoints(5.0)" & L
s = s & " Else" & L
s = s & "  .Range.Text=" & Q & "MONOMEROS" & Q & " & Chr(13) & " & Q & "Filial de Pequiven" & Q & L
s = s & "  .Range.Paragraphs(1).Range.Font.Bold=True" & L
s = s & "  .Range.Paragraphs(1).Range.Font.Name=" & Q & "Arial Black" & Q & L
s = s & "  .Range.Paragraphs(1).Range.Font.Size=18" & L
s = s & "  .Range.Paragraphs(1).Range.Font.Color=RGB(0,110,56)" & L
s = s & "  .Range.Paragraphs(2).Range.Font.Bold=False" & L
s = s & "  .Range.Paragraphs(2).Range.Font.Name=" & Q & "Calibri" & Q & L
s = s & "  .Range.Paragraphs(2).Range.Font.Size=10" & L
s = s & "  .Range.Paragraphs(2).Range.Font.Color=RGB(95,95,95)" & L
s = s & "  .Range.Paragraphs(2).Range.Font.Italic=True" & L
s = s & "  .Range.Paragraphs(1).Format.SpaceAfter=0" & L
s = s & "  .Range.Paragraphs(2).Format.SpaceBefore=0 : .Range.Paragraphs(2).Format.SpaceAfter=0" & L
s = s & "  Set rPQ=.Range.Paragraphs(2).Range.Duplicate" & L
s = s & "  With rPQ.Find" & L
s = s & "   .ClearFormatting : .Text=" & Q & "Pequiven" & Q & " : .Forward=True : .Wrap=0" & L
s = s & "  End With" & L
s = s & "  If rPQ.Find.Execute Then rPQ.Font.Color=RGB(170,25,25) : rPQ.Font.Bold=True : rPQ.Font.Italic=False : rPQ.Font.Size=11" & L
s = s & "  .Range.ParagraphFormat.Alignment=wdAlignParagraphCenter" & L
s = s & " End If" & L
 s = s & "End With" & L
 s = s & "With oTbl.Cell(1,2)" & L
s = s & " .Shading.BackgroundPatternColor=wdColorWhite" & L
 s = s & " .VerticalAlignment=wdCellAlignVerticalCenter" & L
s = s & " .Range.Text=" & Q & "CHECK LIST MANTENIMIENTO DE EQUIPOS DE COMPUTO" & Q & " & Chr(13) & " & Q & "ESTACIONES DE TRABAJO" & Q & L
 s = s & " .Range.Font.Bold=True : .Range.Font.Size=10" & L
 s = s & " .Range.ParagraphFormat.Alignment=wdAlignParagraphCenter" & L
 s = s & "End With" & L
 s = s & "With oTbl.Cell(1,3)" & L
s = s & " .Shading.BackgroundPatternColor=wdColorWhite" & L
 s = s & " .VerticalAlignment=wdCellAlignVerticalCenter" & L
 s = s & " .Range.Text=" & Q & "Ver 1.2026" & Q & L
 s = s & " .Range.Font.Size=9" & L
 s = s & " .Range.ParagraphFormat.Alignment=wdAlignParagraphCenter" & L
 s = s & "End With" & L
  ' Bordes del encabezado: borde exterior completo, divisores internos visibles
 s = s & "oTbl.Borders.OutsideLineStyle=wdLineStyleSingle" & L
 s = s & "oTbl.Borders.OutsideLineWidth=6" & L
 s = s & "oTbl.Borders.OutsideColor=wdColorBlack" & L
 s = s & "oTbl.Borders.InsideLineStyle=wdLineStyleSingle" & L
 s = s & "oTbl.Borders.InsideLineWidth=6" & L
 s = s & "oTbl.Borders.InsideColor=wdColorBlack" & L
 s = s & "" & L
 's = s & "SetBorder oTbl" & L
's = s & "oTbl.Cell(1,1).Borders(2).LineStyle=0" & L
's = s & "oTbl.Cell(1,2).Borders(1).LineStyle=0" & L
's = s & "oTbl.Cell(1,1).Borders(1).LineStyle=wdLineStyleSingle : oTbl.Cell(1,1).Borders(1).LineWidth=12 : oTbl.Cell(1,1).Borders(1).Color=wdColorGreen" & L
's = s & "oTbl.Cell(1,2).Borders(3).LineStyle=wdLineStyleSingle : oTbl.Cell(1,2).Borders(3).LineWidth=12 : oTbl.Cell(1,2).Borders(3).Color=wdColorGreen" & L
' s = s & "" & L

 ' ============================================================
 ' DATOS GENERALES - tabla 4 filas x 4 columnas
 ' ============================================================
 s = s & "oDoc.Content.InsertAfter Chr(13)" & L
 s = s & "Set oTbl=oDoc.Tables.Add(oDoc.Paragraphs.Last.Range,4,4)" & L
 s = s & "oTbl.PreferredWidthType=2 : oTbl.PreferredWidth=100" & L
 s = s & "Dim gd(3,3)" & L
s = s & "gd(0,0)=" & Q & "Fecha del Mantenimiento:    " & Q & "   : gd(0,1)=strFecha : gd(0,2)=" & Q & Q & " : gd(0,3)=" & Q & Q & L
s = s & "gd(1,0)=" & Q & "Operado por:" & Q & " : gd(1,1)=strOperadoPor : gd(1,2)=" & Q & "Operado por el Responsable:" & Q & " : gd(1,3)=" & Q & "SI " & Q & " & boxOff & " & Q & "  NO " & Q & " & boxOff" & L
s = s & "gd(2,0)=" & Q & "Responsable del Equipo:" & Q & " : gd(2,1)=" & Q & "" & Q & " : gd(2,2)=" & Q & "Nombre Soporte Tecnico:" & Q & " : gd(2,3)=" & Q & "" & Q & L
s = s & "gd(3,0)=" & Q & "Ciudad:" & Q & " : gd(3,1)=" & Q & "" & Q & " : gd(3,2)=" & Q & Q & " : gd(3,3)=" & Q & Q & L
 s = s & "Dim gr,gc" & L
 s = s & "For gr=0 To 3" & L
 s = s & " For gc=0 To 3" & L
 s = s & "  With oTbl.Cell(gr+1,gc+1)" & L
 s = s & "   .VerticalAlignment=wdCellAlignVerticalCenter" & L
 s = s & "   .Range.Text=gd(gr,gc)" & L
 s = s & "   .Range.Font.Size=9" & L
 s = s & "   If gc=0 Or gc=2 Then" & L
 s = s & "    .Range.Font.Bold=True" & L
 s = s & "   Else" & L
 s = s & "    .Range.Font.Bold=False" & L
 s = s & "   End If" & L
 s = s & "  End With" & L
 s = s & " Next" & L
 s = s & "Next" & L
 s = s & "SetBorder oTbl" & L
 s = s & "" & L

 ' ============================================================
 ' SECCIÓN 1: DATOS DEL EQUIPO - tabla 4 filas x 2 columnas
 ' (sin Merge para evitar error 800A1735)
 ' ============================================================
 s = s & "oDoc.Content.InsertAfter Chr(13)" & L
 s = s & "Set oPar=oDoc.Paragraphs.Last" & L
 s = s & "oPar.Range.Text=" & Q & "1. DATOS DEL EQUIPO" & Q & L
 ' Título en negrita
 s = s & "oPar.Range.Font.Bold=True : oPar.Range.Font.Size=10 : oPar.Range.Font.Color=wdColorBlack" & L
 
 s = s & "oDoc.Content.InsertAfter Chr(13)" & L
 s = s & "Set oTbl=oDoc.Tables.Add(oDoc.Paragraphs.Last.Range,3,1)" & L
 s = s & "oTbl.PreferredWidthType=2 : oTbl.PreferredWidth=100" & L
 s = s & "oTbl.Range.Font.Bold=False" & L ' Reset general para la tabla

  ' --- Función para aplicar negrita a un texto específico dentro de una celda ---
 s = s & "Sub PonerNegrita(rng, buscar)" & L
 s = s & "  inicio = InStr(rng.Text, buscar)" & L
 s = s & "  If inicio > 0 Then" & L
 s = s & "    oDoc.Range(rng.Start + inicio - 1, rng.Start + inicio + Len(buscar) - 1).Font.Bold = True" & L
 s = s & "  End If" & L
 s = s & "End Sub" & L

 ' CELDA 1: Marca, Modelo, Nombre
 s = s & "With oTbl.Cell(1,1).Range" & L
 s = s & " .Text=" & Q & "Marca: " & Q & " & strMarca & " & Q & "     |     Modelo: " & Q & " & strModelo & " & Q & "     |     Nombre del equipo: " & Q & " & strNombreEq" & L
 s = s & " .Font.Size=9 : .Font.Bold=False" & L
 s = s & "End With" & L
 s = s & "PonerNegrita oTbl.Cell(1,1).Range, " & Q & "Marca:" & Q & L
 s = s & "PonerNegrita oTbl.Cell(1,1).Range, " & Q & "Modelo:" & Q & L
 s = s & "PonerNegrita oTbl.Cell(1,1).Range, " & Q & "Nombre del equipo:" & Q & L

' CELDA 2: Serial y SO (una sola linea; alinea altura con filas 1 y 3)
 s = s & "With oTbl.Cell(2,1).Range" & L
 s = s & " .Text=" & Q & "Serial: " & Q & " & strSerial & " & Q & "     |     Sistema Operativo: " & Q & " & strSO & " & Q & " [" & osLanguage & "]" & Q & L
 s = s & " .Font.Size=9 : .Font.Bold=False" & L
 s = s & "End With" & L
 s = s & "PonerNegrita oTbl.Cell(2,1).Range, " & Q & "Serial:" & Q & L
 s = s & "PonerNegrita oTbl.Cell(2,1).Range, " & Q & "Sistema Operativo:" & Q & L

 ' CELDA 3: Tipo de equipo
 s = s & "With oTbl.Cell(3,1).Range" & L
 s = s & " .Text=" & Q & "Tipo de equipo: " & Q & " & tipoPC & " & Q & " " & Q & " & tipoLap & " & Q & " " & Q & " & tipoWS & " & Q & "     |     Otro: __________________" & Q & L
 s = s & " .Font.Size=9 : .Font.Bold=False" & L
 s = s & "End With" & L
 s = s & "PonerNegrita oTbl.Cell(3,1).Range, " & Q & "Tipo de equipo:" & Q & L
 s = s & "PonerNegrita oTbl.Cell(3,1).Range, " & Q & "Otro:" & Q & L

 s = s & "SetBorder oTbl" & L
 ' Altura automatica en las 3 filas (evita hueco residual si antes hubo varias lineas)
 s = s & "Dim ixDatosEq : For ixDatosEq=1 To 3 : oTbl.Rows(ixDatosEq).HeightRule=0 : Next" & L


 ' ============================================================
 ' SECCIÓN 2: CHECKLIST - tabla 10 filas x 4 columnas
 ' Columna 3: SI/NO | Columna 4: Observaciones
 ' Se mantiene intacta la logica de checkboxes automaticos
 ' ============================================================
 s = s & "oDoc.Content.InsertAfter Chr(13)" & L
 s = s & "Set oPar=oDoc.Paragraphs.Last" & L
 s = s & "oPar.Range.Text=" & Q & "2. CHECKLIST DE MANTENIMIENTO" & Q & L
 s = s & "oPar.Range.Font.Bold=True : oPar.Range.Font.Size=10 : oPar.Range.Font.Color=wdColorBlack" & L
 s = s & "oDoc.Content.InsertAfter Chr(13)" & L
 s = s & "Set oTbl=oDoc.Tables.Add(oDoc.Paragraphs.Last.Range,10,4)" & L
 s = s & "oTbl.PreferredWidthType=2 : oTbl.PreferredWidth=100" & L
 s = s & "oTbl.Columns(1).PreferredWidthType=2 : oTbl.Columns(1).PreferredWidth=6" & L
 s = s & "oTbl.Columns(2).PreferredWidthType=2 : oTbl.Columns(2).PreferredWidth=44" & L
 s = s & "oTbl.Columns(3).PreferredWidthType=2 : oTbl.Columns(3).PreferredWidth=18" & L
 s = s & "oTbl.Columns(4).PreferredWidthType=2 : oTbl.Columns(4).PreferredWidth=32" & L
 ' Fila 1: tipo mantenimiento (sin cambios funcionales)
 s = s & "CeldaVerde oTbl.Cell(1,1)," & Q & "Tipo:" & Q & ",True" & L
 s = s & "CeldaVerde oTbl.Cell(1,2)," & Q & "Fisico (En Sitio) " & Q & " & boxOff & " & Q & "   Logico (Remoto) " & Q & " & boxOff,True" & L
 s = s & "CeldaVerde oTbl.Cell(1,3)," & Q & Q & ",False" & L
 s = s & "CeldaVerde oTbl.Cell(1,4)," & Q & Q & ",False" & L
 ' Fila 2: cabecera columnas
 s = s & "CeldaVerde oTbl.Cell(2,1)," & Q & "Item" & Q & ",True" & L
 s = s & "CeldaVerde oTbl.Cell(2,2)," & Q & "Actividad" & Q & ",True" & L
 s = s & "CeldaVerde oTbl.Cell(2,3)," & Q & "SI / NO" & Q & ",True" & L
 s = s & "CeldaVerde oTbl.Cell(2,4)," & Q & "Observaciones" & Q & ",True" & L
 ' Items 1-8 (filas 3 a 10)
 ' itCheck: "SI ☐  NO ☐" manual, o con ☑ para automáticos
 ' itObs:   texto libre que se concatena tras el check
 s = s & "Dim itAct(7), itCheck(7), itObs(7)" & L
 ' Ítems 1-5: manuales — ambos boxOff, sin observación predefinida
 s = s & "itAct(0)=" & Q & "Limpieza externa (pantalla, teclado, mouse)" & Q & " : itCheck(0)=" & Q & "SI " & Q & " & boxOff & " & Q & "  NO " & Q & " & boxOff : itObs(0)=" & Q & Q & L
 s = s & "itAct(1)=" & Q & "Limpieza interna (polvo, ventiladores)" & Q & "       : itCheck(1)=" & Q & "SI " & Q & " & boxOff & " & Q & "  NO " & Q & " & boxOff : itObs(1)=" & Q & Q & L
 s = s & "itAct(2)=" & Q & "Eliminacion de archivos temporales" & Q & "           : itCheck(2)=" & Q & "SI " & Q & " & boxOff & " & Q & "  NO " & Q & " & boxOff : itObs(2)=" & Q & Q & L
s = s & "itAct(3)=" & Q & "Revisi" & Chr(243) & "n de programas instalados" & Q & "             : itCheck(3)=" & Q & "SI " & Q & " & boxOff & " & Q & "  NO " & Q & " & boxOff : itObs(3)=" & Q & Q & L
 s = s & "itAct(4)=" & Q & "Prueba de encendido/apagado" & Q & "                  : itCheck(4)=" & Q & "SI " & Q & " & boxOff & " & Q & "  NO " & Q & " & boxOff : itObs(4)=" & Q & Q & L
 ' Ítem 6: automático antivirus
s = s & "itAct(5)=" & Q & "Revisi" & Chr(243) & "n de antivirus" & Q & " : itCheck(5)=" & Q & "SI " & Q & " & avSI & " & Q & "  NO " & Q & " & avNO : itObs(5)=strAVNom2 & " & Q & " " & Q & " & strAVVer2" & L
 ' Ítem 7: automático VPN
s = s & "itAct(6)=" & Q & "Revisi" & Chr(243) & "n de VPN" & Q & " : itCheck(6)=" & Q & "SI " & Q & " & vpnSI & " & Q & "  NO " & Q & " & vpnNO : itObs(6)=strVPN2" & L
 ' Ítem 8: periféricos — SI fijo, observación con monitor
s = s & "itAct(7)=" & Q & "Revisi" & Chr(243) & "n de perifericos" & Q & " : itCheck(7)=" & Q & "SI " & Q & " & boxOn & " & Q & "  NO " & Q & " & boxOff : itObs(7)=strMon2" & L
 s = s & "Dim ir" & L
 s = s & "For ir=0 To 7" & L
 ' Columna 1: número de ítem
 s = s & " With oTbl.Cell(ir+3,1)" & L
 s = s & "  .Range.Text=CStr(ir+1)" & L
 s = s & "  .Range.Font.Size=9" & L
 s = s & "  .Range.ParagraphFormat.Alignment=wdAlignParagraphCenter" & L
 s = s & "  .VerticalAlignment=wdCellAlignVerticalCenter" & L
 s = s & " End With" & L
 ' Columna 2: actividad
 s = s & " With oTbl.Cell(ir+3,2)" & L
 s = s & "  .Range.Text=itAct(ir)" & L
 s = s & "  .Range.Font.Size=9" & L
 s = s & "  .VerticalAlignment=wdCellAlignVerticalCenter" & L
 s = s & " End With" & L
 ' Columna 3: checks SI/NO (sin alterar calculo automatico)
 s = s & " With oTbl.Cell(ir+3,3)" & L
 s = s & "  .Range.Text=itCheck(ir)" & L
 s = s & "  .Range.Font.Size=9" & L
 s = s & "  .Range.ParagraphFormat.Alignment=wdAlignParagraphCenter" & L
 s = s & "  .VerticalAlignment=wdCellAlignVerticalCenter" & L
 s = s & " End With" & L
 ' Columna 4: observaciones
 s = s & " With oTbl.Cell(ir+3,4)" & L
 s = s & "  .Range.Text=itObs(ir)" & L
 s = s & "  .Range.Font.Size=9" & L
 s = s & "  .VerticalAlignment=wdCellAlignVerticalCenter" & L
 s = s & " End With" & L
 s = s & "Next" & L
 s = s & "SetBorder oTbl" & L
 s = s & "" & L

 ' ============================================================
 ' SECCIÓN 3: DIAGNÓSTICO GENERAL
 ' ============================================================
 s = s & "oDoc.Content.InsertAfter Chr(13)" & L
 s = s & "Set oPar=oDoc.Paragraphs.Last" & L
 s = s & "oPar.Range.Text=" & Q & "3. DIAGNOSTICO GENERAL" & Q & L
 s = s & "oPar.Range.Font.Bold=True : oPar.Range.Font.Size=10 : oPar.Range.Font.Color=wdColorBlack" & L
 s = s & "oDoc.Content.InsertAfter Chr(13)" & L
 s = s & "Set oTbl=oDoc.Tables.Add(oDoc.Paragraphs.Last.Range,2,3)" & L
 s = s & "oTbl.PreferredWidthType=2 : oTbl.PreferredWidth=60" & L
 s = s & "CeldaVerde oTbl.Cell(1,1)," & Q & "Equipo Funcional" & Q & ",True" & L
 s = s & "CeldaVerde oTbl.Cell(1,2)," & Q & "SI" & Q & ",True" & L
 s = s & "CeldaVerde oTbl.Cell(1,3)," & Q & "NO" & Q & ",True" & L
 s = s & "oTbl.Cell(2,1).Range.Text=" & Q & "Estado general" & Q & L
 s = s & "oTbl.Cell(2,1).Range.Font.Size=9" & L
 s = s & "oTbl.Cell(2,2).Range.Text=diagSI : oTbl.Cell(2,2).Range.Font.Size=9" & L
 s = s & "oTbl.Cell(2,2).Range.ParagraphFormat.Alignment=wdAlignParagraphCenter" & L
 s = s & "oTbl.Cell(2,3).Range.Text=diagNO : oTbl.Cell(2,3).Range.Font.Size=9" & L
 s = s & "oTbl.Cell(2,3).Range.ParagraphFormat.Alignment=wdAlignParagraphCenter" & L
 s = s & "SetBorder oTbl" & L
 s = s & "" & L

 ' ============================================================
 ' SECCIÓN 4: RECOMENDACIONES
 ' ============================================================
  ' ============================================================
 ' SECCIÓN 4: RECOMENDACIONES
 ' ============================================================
 s = s & "oDoc.Content.InsertAfter Chr(13)" & L
 s = s & "Set oPar=oDoc.Paragraphs.Last" & L
 s = s & "oPar.Range.Text=" & Q & "4. RECOMENDACIONES DEL SOPORTE TECNICO" & Q & L
 ' Aplicamos negrita al título
 s = s & "oPar.Range.Font.Bold=True : oPar.Range.Font.Size=10 : oPar.Range.Font.Color=wdColorBlack" & L
 
 s = s & "oDoc.Content.InsertAfter Chr(13)" & L
 s = s & "Set oPar=oDoc.Paragraphs.Last" & L
 ' IMPORTANTE: Desactivamos la negrita para lo que sigue
 s = s & "oPar.Range.Font.Bold=False" & L 

 s = s & "Set oTbl=oDoc.Tables.Add(oDoc.Paragraphs.Last.Range,2,1)" & L
 s = s & "oTbl.PreferredWidthType=2 : oTbl.PreferredWidth=100" & L
 
 ' Aseguramos que las celdas no tengan negrita explícitamente
 s = s & "oTbl.Range.Font.Bold=False" & L
s = s & "oTbl.Cell(1,1).Range.Text=" & Q & Q & L
 s = s & "oTbl.Cell(1,1).Range.Font.Size=9" & L
 s = s & "oTbl.Cell(2,1).Range.Text=" & Q & Q & L
 s = s & "oTbl.Cell(2,1).Height=oWord.CentimetersToPoints(1.5)" & L
 s = s & "SetBorder oTbl" & L
s = s & "" & L

' ============================================================
' SECCIÓN 5: INFORMACION GENERAL DE HARDWARE
' ============================================================
s = s & "oDoc.Content.InsertAfter Chr(13)" & L
s = s & "Set oPar=oDoc.Paragraphs.Last" & L
s = s & "oPar.Range.Text=" & Q & "5. INFORMACION GENERAL DE HARDWARE" & Q & L
s = s & "oPar.Range.Font.Bold=True : oPar.Range.Font.Size=10 : oPar.Range.Font.Color=wdColorBlack" & L
s = s & "oDoc.Content.InsertAfter Chr(13)" & L
s = s & "Set oTbl=oDoc.Tables.Add(oDoc.Paragraphs.Last.Range,8,2)" & L
s = s & "oTbl.PreferredWidthType=2 : oTbl.PreferredWidth=100" & L
s = s & "oTbl.Columns(1).PreferredWidthType=2 : oTbl.Columns(1).PreferredWidth=28" & L
s = s & "oTbl.Columns(2).PreferredWidthType=2 : oTbl.Columns(2).PreferredWidth=72" & L
s = s & "Dim hw(7,1)" & L
s = s & "hw(0,0)=" & Q & "Procesador:" & Q & " : hw(0,1)=strCPU2" & L
s = s & "hw(1,0)=" & Q & "Memoria RAM:" & Q & " : hw(1,1)=strRAM2" & L
s = s & "hw(2,0)=" & Q & "Slots de Memoria:" & Q & " : hw(2,1)=strSlots2" & L
s = s & "hw(3,0)=" & Q & "Discos Fisicos:" & Q & " : hw(3,1)=strDiscos2" & L
s = s & "hw(4,0)=" & Q & "Salud S.M.A.R.T:" & Q & " : hw(4,1)=strSMART2" & L
s = s & "hw(5,0)=" & Q & "Particiones:" & Q & " : hw(5,1)=strPart2" & L
s = s & "hw(6,0)=" & Q & "Bateria:" & Q & " : hw(6,1)=strBat2" & L
s = s & "hw(7,0)=" & Q & "Ultimo reinicio:" & Q & " : hw(7,1)=strRein2" & L
s = s & "Dim hr,hc" & L
s = s & "For hr=0 To 7" & L
s = s & " For hc=0 To 1" & L
s = s & "  With oTbl.Cell(hr+1,hc+1)" & L
s = s & "   .VerticalAlignment=wdCellAlignVerticalCenter" & L
s = s & "   .Range.Text=hw(hr,hc)" & L
s = s & "   .Range.Font.Size=9" & L
s = s & "   If hc=0 Then .Range.Font.Bold=True Else .Range.Font.Bold=False" & L
s = s & "  End With" & L
s = s & " Next" & L
s = s & "Next" & L
s = s & "SetBorder oTbl" & L


 ' ============================================================
 ' OBSERVACIONES ENTREGA
 ' ============================================================
 s = s & "oDoc.Content.InsertAfter Chr(13)" & L
 s = s & "Set oTbl=oDoc.Tables.Add(oDoc.Paragraphs.Last.Range,2,1)" & L
 s = s & "oTbl.PreferredWidthType=2 : oTbl.PreferredWidth=100" & L
 s = s & "oTbl.Cell(1,1).Range.Text=" & Q & "OBSERVACIONES (Entrega del equipo al Usuario)" & Q & L
 s = s & "oTbl.Cell(1,1).Range.Font.Bold=True : oTbl.Cell(1,1).Range.Font.Size=9 : oTbl.Cell(1,1).Range.Font.Color=wdColorBlack" & L
 s = s & "oTbl.Cell(2,1).Range.Text=" & Q & Q & L
 s = s & "oTbl.Cell(2,1).Height=oWord.CentimetersToPoints(2)" & L
 s = s & "SetBorder oTbl" & L
 s = s & "" & L

 ' ============================================================
 ' NOTA LEGAL Y FIRMAS
 ' ============================================================
 s = s & "oDoc.Content.InsertAfter Chr(13)" & L
 s = s & "Set oPar=oDoc.Paragraphs.Last" & L
s = s & "oPar.Range.Text=" & Q & "Durante la ejecucion del procedimiento y/o las pruebas de funcionamiento, el usuario debera estar presente para acompa" & Chr(241) & "ar y validar la actividad." & Q & L
 s = s & "oPar.Range.Font.Size=8 : oPar.Range.Font.Bold=False" & L
 s = s & "oPar.Range.ParagraphFormat.Alignment=wdAlignParagraphCenter" & L
 s = s & "oDoc.Content.InsertAfter Chr(13)" & L
 s = s & "oDoc.Content.InsertAfter Chr(13)" & L
 s = s & "Set oTbl=oDoc.Tables.Add(oDoc.Paragraphs.Last.Range,2,1)" & L
 s = s & "oTbl.PreferredWidthType=2 : oTbl.PreferredWidth=100" & L
s = s & "oTbl.Cell(1,1).LeftPadding=oWord.MillimetersToPoints(1.5) : oTbl.Cell(1,1).RightPadding=oWord.MillimetersToPoints(1.5)" & L
s = s & "oTbl.Cell(1,1).Range.Text=strNombreFirmaUsr & Chr(13) & " & Q & strLinFirma & Q & " & Chr(13) & " & Q & "Firma Digital Autom" & Chr(225) & "tica del Certificado AD" & Q & " & Chr(13) & " & Q & "Serie: " & Q & " & strCertSer & Chr(13) & " & Q & "Huella: " & Q & " & strCertThumbL1 & Chr(13) & strCertThumbL2 & Chr(13) & " & Q & "Vigencia: " & Q & " & Left(strCertNB,10) & " & Q & " al " & Q & " & Left(strCertNA,10) & Chr(13) & Chr(13) & Chr(13) & " & Q & strLinFirma & Q & " & Chr(13) & " & Q & "Firma del Soporte" & Q & L
s = s & "oTbl.Cell(1,1).Range.Font.Size=8" & L
s = s & "oTbl.Cell(1,1).Range.Font.Bold=False" & L
s = s & "On Error Resume Next" & L
s = s & "With oTbl.Cell(1,1).Range.Paragraphs(1).Range" & L
s = s & " With .Font" & L
s = s & "  .Name = " & Q & "Segoe Script" & Q & L
s = s & "  .Size = 10" & L
s = s & "  .Bold = False" & L
s = s & "  .Italic = False" & L
s = s & " End With" & L
s = s & " .ParagraphFormat.SpaceAfter = 0" & L
s = s & " .ParagraphFormat.SpaceBefore = 0" & L
s = s & " .ParagraphFormat.LeftIndent = 0" & L
s = s & " .ParagraphFormat.RightIndent = 0" & L
s = s & "End With" & L
s = s & "If Err.Number <> 0 Then Err.Clear : oTbl.Cell(1,1).Range.Paragraphs(1).Range.Font.Name = " & Q & "Lucida Handwriting" & Q & " : oTbl.Cell(1,1).Range.Paragraphs(1).Range.Font.Size = 10" & L
s = s & "Err.Clear" & L
s = s & "On Error GoTo 0" & L
s = s & "Dim rNf" & L
s = s & "Set rNf = oTbl.Cell(1,1).Range.Paragraphs(1).Range" & L
s = s & "Do While rNf.ComputeStatistics(1) > 1 And rNf.Font.Size > 4" & L
s = s & " rNf.Font.Size = rNf.Font.Size - 1" & L
s = s & "Loop" & L
s = s & "With oTbl.Cell(1,1).Range.Paragraphs(2).Range.ParagraphFormat" & L
s = s & " .SpaceBefore = 0" & L
s = s & " .SpaceAfter = 0" & L
s = s & "End With" & L
s = s & "Dim iC, nC" & L
s = s & "nC=oTbl.Cell(1,1).Range.Paragraphs.Count" & L
s = s & "For iC=1 To nC" & L
s = s & " With oTbl.Cell(1,1).Range.Paragraphs(iC).Range.ParagraphFormat" & L
s = s & "  .Alignment=wdAlignParagraphCenter" & L
s = s & "  .LeftIndent=0" & L
s = s & "  .RightIndent=0" & L
s = s & " End With" & L
s = s & "Next" & L
s = s & "For iC=1 To nC" & L
s = s & " If InStr(1,oTbl.Cell(1,1).Range.Paragraphs(iC).Range.Text," & Q & "Firma Digital Autom" & Q & ",vbTextCompare)>0 Then oTbl.Cell(1,1).Range.Paragraphs(iC).Range.Font.Bold=True" & L
s = s & " If InStr(1,oTbl.Cell(1,1).Range.Paragraphs(iC).Range.Text," & Q & "Firma del Soporte" & Q & ",vbTextCompare)>0 Then oTbl.Cell(1,1).Range.Paragraphs(iC).Range.Font.Bold=True" & L
s = s & "Next" & L
 s = s & "oTbl.Cell(2,1).Range.Text=" & Q & Q & L
 s = s & "oTbl.Cell(2,1).Range.Font.Bold=True : oTbl.Cell(2,1).Range.Font.Size=9" & L
 s = s & "oTbl.Cell(2,1).Range.ParagraphFormat.Alignment=wdAlignParagraphCenter" & L
 s = s & "oTbl.Cell(2,1).Range.ParagraphFormat.LeftIndent=0" & L
 s = s & "oTbl.Borders.OutsideLineStyle=0 : oTbl.Borders.InsideLineStyle=0" & L
 s = s & "" & L
s = s & "oDoc.Content.Font.Underline=0" & L

 ' ============================================================
 ' EXPORTAR PDF
 ' ============================================================
 s = s & "On Error Resume Next" & L
 s = s & "Set fsoX=CreateObject(" & Q & "Scripting.FileSystemObject" & Q & ")" & L
 s = s & "If fsoX.FileExists(strPDFPath) Then fsoX.DeleteFile strPDFPath,True" & L
 s = s & "On Error GoTo 0" & L
 s = s & "On Error Resume Next" & L
 s = s & "oDoc.ExportAsFixedFormat strPDFPath,wdExportFormatPDF" & L
 s = s & "Dim eN : eN=Err.Number" & L
 s = s & "Dim eD : eD=Err.Description" & L
 s = s & "On Error GoTo 0" & L
 s = s & "oDoc.Close False" & L
 s = s & "oWord.Quit" & L
 s = s & "If eN<>0 Then" & L
 s = s & " MsgBox " & Q & "Error al guardar PDF: " & Q & " & eD,16," & Q & "Error" & Q & " : WScript.Quit" & L
 s = s & "End If" & L
 s = s & "CreateObject(" & Q & "WScript.Shell" & Q & ").Run Chr(34) & strPDFPath & Chr(34)" & L
 s = s & "MsgBox " & Q & "Reporte guardado en:" & Q & " & Chr(13) & strPDFPath,64," & Q & "Listo" & Q & L

 ' Escribir el script auxiliar (se ejecuta desde el boton de la interfaz)
 Set fsoAux = CreateObject("Scripting.FileSystemObject")
 Set fAux   = fsoAux.CreateTextFile(strAuxPath, True, False)
 fAux.Write s
 fAux.Close
End Function


Function EscapeJS(ByVal txt)
 txt = CStr(txt)
 txt = Replace(txt, "\", "\\")
 txt = Replace(txt, "'", "\'")
 txt = Replace(txt, vbCrLf, "\n")
 txt = Replace(txt, vbCr, "\n")
 txt = Replace(txt, vbLf, "\n")
 EscapeJS = txt
End Function

' HTA de 2 pestañas (SOPORTE=hardware, REPORTE=LDAP/reporte) para Suite_Soporte.vbs vía /SOPORTE_HTABUILD
Sub EscribirHtaSoporteDosPestanas()
 Dim fsoW, shW, pHta, fOut, s, jsHw, sRep, sSopExtra
 Set fsoW = CreateObject("Scripting.FileSystemObject")
 Set shW = CreateObject("WScript.Shell")
 pHta = shW.ExpandEnvironmentStrings("%TEMP%") & "\suite_soporte_tabs.hta"
 jsHw = EscapeJS(HardwareTextoPortapapeles())
 sSopExtra = "<div class='row'><span class='label'>OS / Idioma:</span> <span class='data'>" & SO & " [<b>" & osLanguage & "</b>]</span></div>" & _
  "<div class='row' style='border:none'><span class='label' style='vertical-align:top;'>Miembro de:</span><span class='data' style='font-size:11px;line-height:1.35;'>" & strNetUserGruposHTML & "</span></div>"
 sRep = "<div class='row' style='border:none'><span class='label'>Generaci&oacute;n -<br/>Reporte de Mantenimiento:</span><span class='data rep-auth' style='font-size:11px;'>Dominio LDAP: <b>" & strDnsLdap & "</b><br/>" & _
  "Usuario:&nbsp;&nbsp;<input type='text' id='repUsuario' size='28' autocomplete='off' value='" & strRepUsuarioDef & "' readonly='readonly' style='background:#f3f3f3;color:#555;border:1px solid #cfcfcf;'/><br/>" & _
  "Contrase&ntilde;a:&nbsp;&nbsp;<input type='password' id='repClave' size='20' autocomplete='off'/><br/>" & _
  "<small>Debe ingresar su contrase&ntilde;a de Dominio para generar el reporte.</small><br/>" & _
  "<button id='btnGenerar' class='btn-generar' onclick='generarReporte()'>GENERAR</button><div id='estadoReporte' style='margin-top:4px;font-size:11px;color:#555;'></div></span></div>" & _
  "<div class='row' style='border:none'><span class='label'>Limpieza (Cookies):</span><span class='data'><span class='link-action' onclick='ejecutarBAT2()'>&#128736; Ejecutar Limpieza de Temporales</span></span></div>"
 s = "<html><head><meta http-equiv='X-UA-Compatible' content='IE=9' /><meta charset='Windows-1252'>" & _
  "<title>Suite TI Monomeros - Soporte</title><hta:application id='oHTA' border='thin' scroll='yes' maximizebutton='no' resizable='yes' />" & _
  "<style>body{font-family:'Segoe UI',sans-serif;background-color:#f8f9fa;margin:0;overflow-x:hidden;overflow-y:auto;}" & _
  ".header{background-color:#007D32;color:#fff;padding:10px;text-align:center;font-weight:bold;font-size:17px;border-bottom:3px solid #fff;}" & _
  ".tab-container{display:flex;background-color:#e9ecef;border-bottom:1px solid #ccc;}" & _
  ".tab{padding:10px;cursor:pointer;border:none;background:none;font-weight:bold;color:#666;font-size:12px;flex:1;}" & _
  ".tab.active{background-color:#fff;color:#007D32;border-bottom:3px solid #007D32;}" & _
  ".content{display:none;padding:15px;background-color:#fff;height:auto;}" & _
  ".card{border:1px solid #eee;padding:10px;border-radius:5px;box-shadow:0 2px 5px rgba(0,0,0,0.05);margin-bottom:10px;}" & _
  ".row{border-bottom:1px solid #f5f5f5;padding:5px 0;font-size:12px;display:table;width:100%;}" & _
  ".label{font-weight:bold;color:#555;width:130px;display:table-cell;}" & _
  ".data{display:table-cell;text-align:left;}" & _
  ".btn-aceptar{background-color:#007D32;color:#fff;border:none;padding:8px 60px;border-radius:4px;cursor:pointer;font-weight:bold;font-size:14px;margin-top:10px;}" & _
  ".btn-generar{background-color:#007D32;color:#fff;border:none;padding:0 14px;border-radius:3px;cursor:pointer;font-weight:bold;font-size:11px;height:22px;line-height:22px;}" & _
  ".btn-generar:disabled{opacity:0.6;cursor:default;}" & _
  ".link-action{color:#007D32;text-decoration:underline;cursor:pointer;font-weight:bold;font-size:11px;}" & _
  ".rep-auth input{font-size:11px;padding:2px 4px;margin:2px 6px 2px 0;}" & _
  "</style>" & strVbAuthBlock & "<script>" & _
  "function ajustarVentana(){var h=document.getElementById('contenedor_maestro').offsetHeight+100;if(h<480)h=480;if(h>900)h=900;window.resizeTo(600,h);}" & _
  "function openTab(evt,name){var i,c,t;c=document.getElementsByClassName('content');for(i=0;i<c.length;i++)c[i].style.display='none';" & _
  "t=document.getElementsByClassName('tab');for(i=0;i<t.length;i++)t[i].className=t[i].className.replace(' active','');" & _
  "document.getElementById(name).style.display='block';evt.currentTarget.className+=' active';ajustarVentana();}" & _
  "function initEnterReporte(){var u=document.getElementById('repUsuario');var c=document.getElementById('repClave');var b=document.getElementById('btnGenerar');" & _
  "var onKey=function(ev){ev=ev||window.event;var k=ev.keyCode||ev.which;if(k===13){if(ev.preventDefault)ev.preventDefault();ev.returnValue=false;if(b&&!b.disabled){b.click();}else{generarReporte();}return false;}};" & _
  "if(u){u.onkeydown=onKey;}if(c){c.onkeydown=onKey;}}" & _
  "function copiarInfoSoporte(){var t='=== HARDWARE (SOPORTE) ===\\n'+'" & jsHw & "';window.clipboardData.setData('Text',t);var b=document.getElementById('btnC');if(b){b.innerHTML='Info copiada!';setTimeout(function(){b.innerHTML='Copiar informaci\u00f3n de hardware';},2000);}}" & _
  "function ejecutarBAT2(){var sh=new ActiveXObject('WScript.Shell');var p='" & strBatPath2 & "';sh.Run('cmd /c '+String.fromCharCode(34)+p+String.fromCharCode(34),0,false);}" & _
  strFnReporte & "</script></head><body><div id='contenedor_maestro'>" & _
  "<div class='header'>&#9881; Herramienta de Soporte TI &#9881;</div>" & _
  "<div class='tab-container'>" & _
  "<button class='tab active' onclick=""openTab(event,'TAB_SOP')"">SOPORTE</button>" & _
  "<button class='tab' onclick=""openTab(event,'TAB_REP')"">REPORTE</button></div>" & _
  "<div id='TAB_SOP' class='content' style='display:block;'><div class='card'>" & sSopExtra & HardwareFilasHtml() & "</div>" & _
  "<center style='margin-top:10px;'><span id='btnC' class='link-action' onclick='copiarInfoSoporte()'>&#128190; Copiar informaci&oacute;n de hardware &#128190;</span></center></div>" & _
  "<div id='TAB_REP' class='content' style='display:none;'><div class='card'>" & sRep & "</div></div>" & _
  "<center style='padding:14px;'><button class='btn-aceptar' onclick='window.close()'>Aceptar</button></center>" & _
  "</div><div style='text-align:center;font-size:12px;color:#333;padding:8px;'><b>Mon&oacute;meros S.A. | Superintendencia TI</b></div>" & _
  "<script>window.onload=function(){ajustarVentana();initEnterReporte();};var w=600;window.moveTo((screen.availWidth-w)/2,(screen.availHeight-700)/2);</script></body></html>"
 Set fOut = fsoW.CreateTextFile(pHta, True, False)
 fOut.Write s
 fOut.Close
End Sub


' --- Función JS generarReporte: embebe la ruta carácter a carácter con Chr() ---
' Esto evita cualquier problema de espacios, comillas o barras en la ruta
Dim strFnReporte

Dim strAuxPathJS
strAuxPathJS = CreateObject("WScript.Shell").ExpandEnvironmentStrings("%TEMP%") & "\gen_reporte_monomeros.vbs"
strAuxPathJS = Replace(strAuxPathJS, "\", "\\")
Dim strScriptPathJS
strScriptPathJS = Replace(WScript.ScriptFullName, "\", "\\")
Dim strSoporteVbsJS
strSoporteVbsJS = Replace(strSoporteVbsResolved, "\", "\\")
Dim strBatPathJS, strBatPath2
strBatPathJS = strSuiteInstallDir & "\abrir_pdf.bat"
strBatPathJS = Replace(strBatPathJS, "\", "\\")
' Ruta del segundo BAT (ponle el nombre que necesites)
strBatPath2 = strSuiteInstallDir & "\limpiar_temp_analizar.vbs"
strBatPath2 = Replace(strBatPath2, "\", "\\")

Dim jsUserInfo, jsAVPlano, jsComputerName, jsIP, jsSO, jsLastBoot
jsUserInfo = EscapeJS(userInfo)
jsAVPlano = EscapeJS(strAVPlano)
jsComputerName = EscapeJS(computerName)
jsIP = EscapeJS(Replace(strIP, "<br>", " / "))
jsSO = EscapeJS(SO)
jsLastBoot = EscapeJS(lastBootPlano)
Dim jsMAC, jsGateway, jsOSLanguage
jsMAC = EscapeJS(strMAC)
jsGateway = EscapeJS(strGateway)
jsOSLanguage = EscapeJS(osLanguage)

Dim strDomPwdUltimo, strDomPwdExpira, strDomPwdUltimoHTML, strDomPwdExpiraHTML
Dim strNetUserGruposHTML, strNetUserCargoHTML
Dim jsPwdUlt, jsPwdExp
Call ObtenerNetUserDominioContrasena(strDomPwdUltimo, strDomPwdExpira, strDomPwdUltimoHTML, strDomPwdExpiraHTML, strNetUserGruposHTML, strNetUserCargoHTML)
jsPwdUlt = EscapeJS(strDomPwdUltimo)
jsPwdExp = EscapeJS(strDomPwdExpira)
Dim diasPwdExp, strDomPwdExpiraHTMLMostrar, jsPwdExpCopiarAviso
diasPwdExp = DiasCalendarioHastaFechaNetUser(strDomPwdExpira)
strDomPwdExpiraHTMLMostrar = strDomPwdExpiraHTML
jsPwdExpCopiarAviso = ""
If diasPwdExp <= 8 And diasPwdExp >= 0 Then
 strDomPwdExpiraHTMLMostrar = "<span style='color:#d32f2f;font-weight:bold;'>" & strDomPwdExpiraHTML & "</span><br><span style='color:#d32f2f;font-size:11px;'>Aviso: contrase&ntilde;a por vencer.</span>"
 jsPwdExpCopiarAviso = " t+='Aviso: contrase\u00f1a por vencer.\n';"
End If

' Solo generar .dat + aux Word/PDF (sin abrir HTA): se invoca con /EMITAUX desde GENERAR
If blnEmitAuxArg Then
 GenerarReporteMantenimiento()
 WScript.Quit
End If

' DNS del dominio para validacion LDAP (sin PowerShell)
Dim strDnsLdap, strDnsLdapVbs, strRepUsuarioDef
strDnsLdap = Trim(CreateObject("WScript.Shell").ExpandEnvironmentStrings("%USERDNSDOMAIN%"))
If Len(strDnsLdap) = 0 Or Left(strDnsLdap, 1) = "%" Then
 strDnsLdap = strComputerSystemDomain
End If
If Len(strDnsLdap) = 0 Then strDnsLdap = userDomain
strDnsLdapVbs = Replace(strDnsLdap, """", """""")
strRepUsuarioDef = Replace(Replace(Replace(userDomain & "\" & userName, "&", "&amp;"), """", "&quot;"), "<", "&lt;")

Dim strVbAuthBlock
strVbAuthBlock = "<script language=""VBScript"">" & vbCrLf & _
 "Function Monomeros_ValidarCredencialesAD(sUsuario, sClave)" & vbCrLf & _
 " On Error Resume Next" & vbCrLf & _
 " Monomeros_ValidarCredencialesAD = False" & vbCrLf & _
 " If Len(Trim(sUsuario)) = 0 Or Len(sClave) = 0 Then Exit Function" & vbCrLf & _
 " Dim ldapPath, objDSO, objDE" & vbCrLf & _
 " ldapPath = ""LDAP://" & strDnsLdapVbs & "/rootDSE""" & vbCrLf & _
 " Set objDSO = GetObject(""LDAP:"")" & vbCrLf & _
 " If Err.Number <> 0 Then Err.Clear: Exit Function" & vbCrLf & _
 " Set objDE = objDSO.OpenDSObject(ldapPath, Trim(sUsuario), sClave, 1)" & vbCrLf & _
 " If Err.Number = 0 Then Monomeros_ValidarCredencialesAD = True" & vbCrLf & _
 " Set objDE = Nothing" & vbCrLf & _
 " Set objDSO = Nothing" & vbCrLf & _
 " On Error GoTo 0" & vbCrLf & _
 "End Function" & vbCrLf & _
 "</script>" & vbCrLf

strFnReporte = "function generarReporte(){" & _
 "var u=document.getElementById('repUsuario');" & _
 "var c=document.getElementById('repClave');" & _
 "var st=document.getElementById('estadoReporte');" & _
 "var lk=document.getElementById('btnGenerar');" & _
 "if(!u||!c){alert('Error interno: faltan campos de autorizacion.');return;}" & _
 "if(!u.value||!c.value){if(st){st.innerHTML='Ingrese su contrase\u00f1a de dominio para autorizar el reporte.';st.style.color='#d32f2f';}return;}" & _
 "var okAuth=false;try{okAuth=Monomeros_ValidarCredencialesAD(u.value,c.value);}catch(exAuth){okAuth=false;}" & _
 "if(!okAuth){if(st){st.innerHTML='Credenciales no validas o no se pudo contactar el directorio.';st.style.color='#d32f2f';}c.value='';return;}" & _
 "try{var fso=new ActiveXObject('Scripting.FileSystemObject');var shl=new ActiveXObject('WScript.Shell');var lp=shl.ExpandEnvironmentStrings('%USERPROFILE%')+'\\Monomeros_reporte_audit.log';var t=fso.OpenTextFile(lp,8,true);t.WriteLine((new Date()).toString()+'\t" & Replace(jsComputerName, "'", "\'") & "\t'+u.value+'\tOK');t.Close();}catch(logE){}" & _
 "c.value='';" & _
 "if(st){st.innerHTML='Generando reporte, por favor espere...';st.style.color='#555';}" & _
 "if(lk){lk.disabled=true;lk.style.opacity='0.6';}" & _
 "try{" & _
 "var sh=new ActiveXObject('WScript.Shell');" & _
 "var selfP='" & strScriptPathJS & "';" & _
 "var aux=" & Chr(34) & strAuxPathJS & Chr(34) & ";" & _
 "var f64=new ActiveXObject('Scripting.FileSystemObject');var sysR=sh.ExpandEnvironmentStrings('%SystemRoot%');var wsExe=sysR+'\\\\Sysnative\\\\wscript.exe';if(!f64.FileExists(wsExe)) wsExe=sysR+'\\\\System32\\\\wscript.exe';if(!f64.FileExists(wsExe)) wsExe='wscript.exe';" & _
 "var rc=sh.Run(wsExe+' //nologo '+String.fromCharCode(34)+selfP+String.fromCharCode(34)+' /EMITAUX',1,true);" & _
 "if(rc!==0){if(st){st.innerHTML='No se pudo preparar el reporte (codigo '+rc+').';st.style.color='#d32f2f';}if(lk){lk.disabled=false;lk.style.opacity='1';}return;}" & _
 "sh.Run(wsExe+' //nologo '+String.fromCharCode(34)+aux+String.fromCharCode(34),1,false);" & _
 "setTimeout(function(){" & _
 "if(st){st.innerHTML='Proceso finalizado. Revise el mensaje de confirmacion.';st.style.color='#007D32';}" & _
 "if(lk){lk.disabled=false;lk.style.opacity='1';}" & _
 "},12000);" & _
 "}catch(e){" & _
 "if(st){st.innerHTML='No se pudo iniciar la generacion del reporte.';st.style.color='#d32f2f';}" & _
 "if(lk){lk.disabled=false;lk.style.opacity='1';}" & _
 "}" & _
 "}"

If blnSoporteHtaBuild Then
 RecolectarHardwareCompleto
 If HardwareVaciosPostRecolectar() Then RecolectarHardwareDesdePowerShell
 EscribirHtaSoporteDosPestanas
 WScript.Quit 0
End If

' ==============================================================================
' --- 4. CONSTRUCCIÓN DEL HTA ---
' ==============================================================================
Dim strHtaTitle, strFilaBtnSoporte, H4FIN, strFnAbrirSoporte
strHtaTitle = "Suite TI Monomeros"
strFilaBtnSoporte = "<div class='row' style='border:none;text-align:center;padding-top:10px;'><button type='button' class='btn-hw' onclick=""abrirHerramientaSoporte()"">Herramienta de Soporte</button></div>" & _
 "<div style='text-align:center;font-size:10px;color:#666;margin-bottom:4px;'>Abre reportes y opciones avanzadas de TI en otra ventana.</div>"
H4FIN = "</div>" & _
"<div style='text-align:center; font-size:12px; color:#333; padding:10px;'><b>Mon&oacute;meros S.A. | Superintendencia TI</b></div>" & _
"<script>window.onload = function(){ajustarVentana();initEnterReporte();}; var w=580; window.moveTo((screen.availWidth-w)/2, (screen.availHeight-600)/2);</script></body></html>"
strFnAbrirSoporte = "function abrirHerramientaSoporte(){try{" & _
 "var sh=new ActiveXObject('WScript.Shell');var fso=new ActiveXObject('Scripting.FileSystemObject');" & _
 "var sup='" & strSoporteVbsJS & "';" & _
 "if(!fso.FileExists(sup)){alert('No se encuentra Suite_Soporte.vbs');return;}" & _
 "var sysR=sh.ExpandEnvironmentStrings('%SystemRoot%');var ws=sysR+'\\\\Sysnative\\\\wscript.exe';if(!fso.FileExists(ws)) ws=sysR+'\\\\System32\\\\wscript.exe';if(!fso.FileExists(ws)) ws='wscript.exe';" & _
 "sh.Run(ws+' //nologo '+String.fromCharCode(34)+sup+String.fromCharCode(34),1,false);" & _
 "}catch(e){alert('No se pudo abrir la herramienta de soporte.');}}" 

H1 = "<html><head><meta http-equiv='X-UA-Compatible' content='IE=9' /><meta charset='Windows-1252'>" & _
"<title>" & strHtaTitle & "</title><hta:application id='oHTA' border='thin' scroll='yes' maximizebutton='no' resizable='yes' />" & _
"<style>body{font-family:'Segoe UI',sans-serif;background-color:#f8f9fa;margin:0;overflow-x:hidden;overflow-y:auto;}" & _
".header{background-color:#007D32;color:#fff;padding:10px;text-align:center;font-weight:bold;font-size:17px;border-bottom:3px solid #fff;}" & _
".main-pane{padding:15px;background-color:#fff;}" & _
".card{border:1px solid #eee;padding:10px;border-radius:5px;box-shadow:0 2px 5px rgba(0,0,0,0.05);margin-bottom:10px;}" & _
".row{border-bottom:1px solid #f5f5f5;padding:5px 0;font-size:12px;display:table;width:100%;}" & _
".label{font-weight:bold;color:#555;width:130px;display:table-cell;}" & _
".data{display:table-cell;text-align:left;}" & _
".btn-aceptar{background-color:#007D32;color:#fff;border:none;padding:8px 60px;border-radius:4px;cursor:pointer;font-weight:bold;font-size:14px;margin-top:10px;}" & _
".btn-generar{background-color:#007D32;color:#fff;border:none;padding:0 14px;border-radius:3px;cursor:pointer;font-weight:bold;font-size:11px;height:22px;line-height:22px;}" & _
".btn-generar:disabled{opacity:0.6;cursor:default;}" & _
".link-action{color:#007D32;text-decoration:underline;cursor:pointer;font-weight:bold;font-size:11px;}" & _
".rep-auth input{font-size:11px;padding:2px 4px;margin:2px 6px 2px 0;}" & _
".pwd-section{font-weight:bold;color:#007D32;font-size:12px;padding:10px 0 4px 0;margin-top:6px;border-top:1px solid #e8e8e8;}" & _
".btn-hw{background-color:#007D32;color:#fff;border:none;padding:10px 22px;border-radius:4px;cursor:pointer;font-weight:bold;font-size:13px;margin-top:8px;}" & _
".btn-hw:disabled{opacity:0.6;cursor:default;}" & _
"</style>" & strVbAuthBlock & "<script>" & _
"function ajustarVentana() {" & _
" var h=document.getElementById('contenedor_maestro').offsetHeight+100;" & _
" if(h<420)h=420; if(h>820)h=820;" & _
" window.resizeTo(580,h);" & _
"}" & _
"function initEnterReporte(){" & _
" var u=document.getElementById('repUsuario');" & _
" var c=document.getElementById('repClave');" & _
" var b=document.getElementById('btnGenerar');" & _
" var onKey=function(ev){" & _
"  ev=ev||window.event; var k=ev.keyCode||ev.which;" & _
"  if(k===13){ if(ev.preventDefault)ev.preventDefault(); ev.returnValue=false; if(b&&!b.disabled){b.click();} else {generarReporte();} return false; }" & _
" };" & _
" if(u){u.onkeydown=onKey;}" & _
" if(c){c.onkeydown=onKey;}" & _
"}" & _
"function copiarInfo(){" & _
" var t='=== INFO EQUIPO MONOMEROS ===\n';" & _
" t+='Usuario: " & jsUserInfo & "\n';" & _
" t+='Contrase\u00f1a\n';" & _
" t+='Ultimo Cambio: " & jsPwdUlt & "\n';" & _
" t+='Expira en: " & jsPwdExp & "\n';" & _
jsPwdExpCopiarAviso & _
" t+='Equipo: " & jsComputerName & "\n';" & _
" t+='Antivirus: " & jsAVPlano & "\n';" & _
" t+='Red / IP: " & jsIP & "\n';" & _
" t+='Gateway: " & jsGateway & "\n';" & _
" t+='MAC: " & jsMAC & "\n';" & _
" t+='OS / Idioma: " & jsSO & " [" & jsOSLanguage & "]\n';" & _
" t+='Ultimo Reinicio: " & jsLastBoot & "\n';" & _
" window.clipboardData.setData('Text',t);document.getElementById('btnC').innerHTML='Info Copiada!';setTimeout(function(){document.getElementById('btnC').innerHTML='Copiar Informaci\u00f3n';},2000);" & _
"}" & _
"function ejecutarBAT(){var sh=new ActiveXObject('WScript.Shell');var p='" & strBatPathJS & "';sh.Run('cmd /c '+String.fromCharCode(34)+p+String.fromCharCode(34),0,false);}" & _
"function ejecutarBAT2(){var sh=new ActiveXObject('WScript.Shell');var p='" & strBatPath2 & "';sh.Run('cmd /c '+String.fromCharCode(34)+p+String.fromCharCode(34),0,false);}" & _
strFnAbrirSoporte & strFnReporte & _
"</script></head><body><div id='contenedor_maestro'>"

H2 = "<div class='header'>&#9881; Informaci&oacute;n del Sistema &#9881;</div>" & _
"<div class='main-pane'>"

H4 = "<div class='card'>" & _
"<div class='row'><span class='label'>Usuario:</span><span class='data' style='color:#007D32;font-weight:bold;'>" & userInfoHTML & "</span></div>" & _
"<div class='row'><span class='label' style='color:#000000;'>Cargo:</span><span class='data' style='color:#000000;'>" & strNetUserCargoHTML & "</span></div>" & _
"<div class='pwd-section'>Contrase&ntilde;a</div>" & _
"<div class='row'><span class='label'>&Uacute;ltimo Cambio:</span><span class='data'>" & strDomPwdUltimoHTML & "</span></div>" & _
"<div class='row'><span class='label'>Expira en:</span><span class='data'>" & strDomPwdExpiraHTMLMostrar & "</span></div>" & _
"<div class='row'><span class='label'>Equipo:</span><span class='data'><b>" & computerName & "</b> <span style='color:#adb5bd;font-size:11px;font-weight:normal;margin-left:6px;'>*Nombre del Equipo para Soporte Remoto*</span></span></div>" & _
"<div class='row'><span class='label'>Antivirus:</span><span class='data'>" & strAVHTML & "</span></div>" & _
strFilaBit & _
strFilaVPN & _
"<div class='row'><span class='label'>Red / IP:</span><span class='data'>" & strIP & "</span></div>" & _
"<div class='row'><span class='label'>Gateway:</span><span class='data'>" & strGateway & "</span></div>" & _
"<div class='row'><span class='label'>Direcci&oacute;n MAC:</span><span class='data'>" & strMAC & "</span></div>" & _
"<div class='row'><span class='label'>&Uacute;ltimo Reinicio:</span><span class='data'>" & lastBootHTML & "</span></div>" & _
"<div class='row' style='border:none'><span class='label'>Manual:</span><span class='data'><span class='link-action' onclick='ejecutarBAT()'>&#128196; Ver Instructivo de Inventario TI</span></span></div>" & _
strFilaBtnSoporte & _
"</div>" & _
"<center style='margin-top:12px;'><span id='btnC' class='link-action' onclick='copiarInfo()'>&#128190; Copiar Informaci&oacute;n &#128190;</span><br><br>" & _
"<button class='btn-aceptar' onclick='window.close()'>Aceptar</button></center></div>" & H4FIN

Set fso = CreateObject("Scripting.FileSystemObject")
tempFile = CreateObject("WScript.Shell").ExpandEnvironmentStrings("%TEMP%") & "\suite_monomeros.hta"
Set f = fso.CreateTextFile(tempFile, True, False) 
f.Write H1 & H2 & H4
f.Close
CreateObject("WScript.Shell").Run tempFile, 1, True
fso.DeleteFile tempFile
