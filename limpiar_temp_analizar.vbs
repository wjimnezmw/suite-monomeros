Option Explicit

Dim fso, shell, tempPath, failedItems, report, reportPath, deletedCount

Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")
Set failedItems = CreateObject("Scripting.Dictionary")
Set report = CreateObject("Scripting.Dictionary")
deletedCount = 0

Call ShowStartupCountdown(8)

tempPath = shell.ExpandEnvironmentStrings("%TEMP%")

If Not fso.FolderExists(tempPath) Then
    shell.Popup "No existe la carpeta TEMP: " & tempPath, 4, "Limpieza TEMP", 48
    WScript.Quit 1
End If

Call CleanTempFolder(tempPath, failedItems, deletedCount)

reportPath = WriteReportToDesktop(tempPath, deletedCount, failedItems.Count)

Call OpenAndDeleteReport(reportPath)

Sub ShowStartupCountdown(ByVal totalSeconds)
    Dim tempDir, splashPath, tf, html, command

    If totalSeconds < 1 Then Exit Sub

    tempDir = shell.ExpandEnvironmentStrings("%TEMP%")
    splashPath = tempDir & "\cleanup_splash_" & Replace(CStr(Timer), ".", "_") & ".hta"

    Set tf = fso.CreateTextFile(splashPath, True, False)
    html = "<html>" & vbCrLf
    html = html & "<head>" & vbCrLf
    html = html & "<hta:application border='none' caption='no' showintaskbar='no' singleinstance='yes' sysmenu='no' scroll='no' windowstate='normal'/>" & vbCrLf
    html = html & "<meta http-equiv='X-UA-Compatible' content='IE=edge'/>" & vbCrLf
    html = html & "<style>" & vbCrLf
    html = html & "body{margin:0;background:#007D32;font-family:'Segoe UI',Arial,sans-serif;color:#fff;overflow:hidden;}" & vbCrLf
    html = html & ".wrap{height:100vh;display:flex;align-items:center;justify-content:center;padding:18px;box-sizing:border-box;}" & vbCrLf
    html = html & ".box{display:flex;align-items:center;gap:12px;background:rgba(255,255,255,0.15);border:1px solid rgba(255,255,255,0.35);border-radius:12px;padding:16px 18px;font-size:20px;font-weight:600;text-align:center;}" & vbCrLf
    html = html & ".icon{font-size:30px;line-height:1;}" & vbCrLf
    html = html & "</style>" & vbCrLf
    html = html & "<script>" & vbCrLf
    html = html & "function centerWindow(){try{var w=560,h=140;window.resizeTo(w,h);window.moveTo((screen.availWidth-w)/2,(screen.availHeight-h)/2);}catch(e){}}" & vbCrLf
    html = html & "window.onload=function(){centerWindow();setTimeout(function(){window.close();}," & CStr(totalSeconds * 1000) & ");};" & vbCrLf
    html = html & "</script>" & vbCrLf
    html = html & "</head>" & vbCrLf
    html = html & "<body>" & vbCrLf
    html = html & "<div class='wrap'><div class='box'><span class='icon'>&#x1F9F9;</span><span>&iexcl;Iniciando limpieza...... Por favor espere!</span></div></div>" & vbCrLf
    html = html & "</body>" & vbCrLf
    html = html & "</html>"
    tf.Write html
    tf.Close

    command = "mshta.exe """ & splashPath & """"
    shell.Run command, 1, True

    On Error Resume Next
    fso.DeleteFile splashPath, True
    On Error GoTo 0
End Sub

Sub CleanTempFolder(ByVal folderPath, ByRef failedDict, ByRef deletedCounter)
    Dim folderObj, subFolder, fileObj, key

    On Error Resume Next
    Set folderObj = fso.GetFolder(folderPath)
    If Err.Number <> 0 Then
        failedDict(folderPath) = "No se pudo acceder a la carpeta: " & Err.Description
        Err.Clear
        Exit Sub
    End If
    On Error GoTo 0

    Dim protectedFiles(2)
    protectedFiles(0) = "gen_reporte_monomeros.vbs"
    protectedFiles(1) = "suite_monomeros.hta"
    protectedFiles(2) = "datos_reporte.dat"

    Dim fileName, isProtected, p
    On Error Resume Next
    For Each fileObj In folderObj.Files
        If Err.Number <> 0 Then Err.Clear
        key = ""
        key = fileObj.Path
        If Err.Number <> 0 Then
            Err.Clear
        ElseIf Len(key) > 0 Then
            fileName = LCase(fso.GetFileName(key))
            isProtected = False
            For Each p In protectedFiles
                If fileName = LCase(p) Then
                    isProtected = True
                    Exit For
                End If
            Next
            If Not isProtected Then
                fileObj.Delete True
                If Err.Number <> 0 Then
                    failedDict(key) = "Archivo bloqueado/no borrado: " & Err.Description
                    Err.Clear
                Else
                    deletedCounter = deletedCounter + 1
                End If
            End If
        End If
    Next
    On Error GoTo 0

    On Error Resume Next
    For Each subFolder In folderObj.SubFolders
        If Err.Number <> 0 Then Err.Clear
        key = ""
        key = subFolder.Path
        If Err.Number <> 0 Then
            Err.Clear
        ElseIf Len(key) > 0 Then
            Call CleanTempFolder(key, failedDict, deletedCounter)
            subFolder.Delete True
            If Err.Number <> 0 Then
                failedDict(key) = "Carpeta bloqueada/no borrada: " & Err.Description
                Err.Clear
            Else
                deletedCounter = deletedCounter + 1
            End If
        End If
    Next
    On Error GoTo 0
End Sub

Sub AnalyzeResidues(ByRef failedDict, ByRef reportDict)
    Dim path, itemData

    For Each path In failedDict.Keys
        Set itemData = CreateObject("Scripting.Dictionary")
        itemData("error") = failedDict(path)
        itemData("owner") = GetFileOwner(path)
        itemData("candidates") = GetCandidateProcesses(path)
        Set reportDict(path) = itemData
    Next
End Sub

Function GetFileOwner(ByVal fullPath)
    Dim svc, queryPath, col, obj, rc, ownerName, ownerDomain
    GetFileOwner = "Desconocido"

    On Error Resume Next
    Set svc = GetObject("winmgmts:\\.\root\cimv2")
    If Err.Number <> 0 Then
        GetFileOwner = "No se pudo abrir WMI: " & Err.Description
        Err.Clear
        Exit Function
    End If

    queryPath = Replace(fullPath, "\", "\\")
    queryPath = Replace(queryPath, "'", "''")

    Set col = svc.ExecQuery("SELECT * FROM CIM_DataFile WHERE Name='" & queryPath & "'")
    If Err.Number <> 0 Then
        GetFileOwner = "No se pudo consultar CIM_DataFile: " & Err.Description
        Err.Clear
        Exit Function
    End If

    For Each obj In col
        ownerName = ""
        ownerDomain = ""
        rc = obj.GetOwner(ownerName, ownerDomain)
        If rc = 0 Then
            If Len(ownerDomain) > 0 Then
                GetFileOwner = ownerDomain & "\" & ownerName
            Else
                GetFileOwner = ownerName
            End If
        Else
            GetFileOwner = "No disponible (GetOwner rc=" & rc & ")"
        End If
        Exit Function
    Next

    GetFileOwner = "No encontrado en WMI (puede estar eliminado o inaccesible)"
    On Error GoTo 0
End Function

Function GetCandidateProcesses(ByVal fullPath)
    Dim svc, folderPath, fileName, escFolder, escName, q, col, p, list, ownerUser, ownerDomain, rc
    GetCandidateProcesses = "Sin candidatos claros"

    folderPath = ""
    fileName = ""
    On Error Resume Next
    folderPath = fso.GetParentFolderName(fullPath)
    fileName = fso.GetFileName(fullPath)
    On Error GoTo 0

    If Len(folderPath) = 0 And Len(fileName) = 0 Then Exit Function

    On Error Resume Next
    Set svc = GetObject("winmgmts:\\.\root\cimv2")
    If Err.Number <> 0 Then
        GetCandidateProcesses = "No se pudo consultar procesos WMI: " & Err.Description
        Err.Clear
        Exit Function
    End If

    escFolder = Replace(folderPath, "\", "\\")
    escFolder = Replace(escFolder, "'", "''")
    escName = Replace(fileName, "'", "''")

    q = "SELECT ProcessId, Name, ExecutablePath, CommandLine FROM Win32_Process WHERE " & _
        "(CommandLine LIKE '%" & escFolder & "%' OR CommandLine LIKE '%" & escName & "%' OR ExecutablePath LIKE '%" & escFolder & "%')"

    Set col = svc.ExecQuery(q)
    If Err.Number <> 0 Then
        GetCandidateProcesses = "Consulta de procesos fallida: " & Err.Description
        Err.Clear
        Exit Function
    End If
    On Error GoTo 0

    list = ""
    For Each p In col
        ownerUser = ""
        ownerDomain = ""
        rc = p.GetOwner(ownerUser, ownerDomain)
        If Len(list) > 0 Then list = list & " | "

        If rc = 0 Then
            If Len(ownerDomain) > 0 Then
                list = list & p.Name & " (PID " & p.ProcessId & ", " & ownerDomain & "\" & ownerUser & ")"
            Else
                list = list & p.Name & " (PID " & p.ProcessId & ", " & ownerUser & ")"
            End If
        Else
            list = list & p.Name & " (PID " & p.ProcessId & ", usuario no disponible)"
        End If
    Next

    If Len(list) > 0 Then
        GetCandidateProcesses = list
    End If
End Function

Function WriteReportToDesktop(ByVal tempFolderPath, ByVal deletedItems, ByVal failedCount)
    Dim desktopPath, filePath, stamp, tf, html

    On Error Resume Next
    desktopPath = shell.SpecialFolders("Desktop")
    If Err.Number <> 0 Or Len(desktopPath) = 0 Then
        Err.Clear
        desktopPath = shell.ExpandEnvironmentStrings("%USERPROFILE%") & "\Desktop"
    End If
    On Error GoTo 0

    stamp = Year(Now) & Right("0" & Month(Now), 2) & Right("0" & Day(Now), 2) & "_" & _
            Right("0" & Hour(Now), 2) & Right("0" & Minute(Now), 2) & Right("0" & Second(Now), 2)
    filePath = desktopPath & "\reporte_limpieza_temp_" & stamp & ".html"

    Set tf = fso.CreateTextFile(filePath, True, False)

    html = "<!DOCTYPE html>" & vbCrLf
    html = html & "<html lang='es'>" & vbCrLf
    html = html & "<head>" & vbCrLf
    html = html & "  <meta charset='UTF-8'>" & vbCrLf
    html = html & "  <meta name='viewport' content='width=device-width, initial-scale=1.0'>" & vbCrLf
    html = html & "  <title>RESUMEN DE LA LIMPIEZA</title>" & vbCrLf
    html = html & "  <script>" & vbCrLf
    html = html & "    function salir(){ window.close(); }" & vbCrLf
    html = html & "    window.onload=function(){try{var w=980,h=700;window.resizeTo(w,h);window.moveTo((screen.availWidth-w)/2,(screen.availHeight-h)/2);}catch(e){}};" & vbCrLf
    html = html & "  </script>" & vbCrLf
    html = html & "  <style>" & vbCrLf
    html = html & "    :root { color-scheme: light; }" & vbCrLf
    html = html & "    body { margin: 0; font-family: 'Segoe UI', Arial, sans-serif; background: #edf5ef; color: #10291b; }" & vbCrLf
    html = html & "    .container { max-width: 920px; margin: 20px auto; padding: 0 16px 22px 16px; box-sizing: border-box; }" & vbCrLf
    html = html & "    .header { background: #e9f6ee; border: 2px solid #007D32; color: #007D32; padding: 20px; border-radius: 14px; box-shadow: 0 8px 20px rgba(0,125,50,0.18); text-align: center; }" & vbCrLf
    html = html & "    .title { margin: 0 0 8px 0; font-size: 2rem; font-weight: 800; letter-spacing: 0.02em; color: #007D32; }" & vbCrLf
    html = html & "    .subtitle { margin: 0; font-size: 1rem; color: #007D32; opacity: 0.95; }" & vbCrLf
    html = html & "    .summary { display: grid; grid-template-columns: repeat(2,minmax(280px,1fr)); gap: 14px; margin-top: 16px; }" & vbCrLf
    html = html & "    .card { background: #fff; border: 1px solid #cbe4d4; border-radius: 12px; padding: 16px; box-shadow: 0 3px 10px rgba(0,0,0,0.05); min-height: 92px; box-sizing: border-box; }" & vbCrLf
    html = html & "    .label { font-size: 0.84rem; text-transform: uppercase; color: #007D32; letter-spacing: 0.04em; font-weight: 700; }" & vbCrLf
    html = html & "    .value { margin-top: 8px; font-size: 1.2rem; font-weight: 700; line-height: 1.3; word-break: break-word; color: #123726; }" & vbCrLf
    html = html & "    code { background: #e9f4ec; padding: 2px 5px; border-radius: 6px; }" & vbCrLf
    html = html & "    .actions { margin-top: 20px; text-align: center; }" & vbCrLf
    html = html & "    .btn-salir { background: #007D32; color: #fff; border: none; border-radius: 10px; padding: 11px 28px; font-size: 1rem; font-weight: 700; cursor: pointer; box-shadow: 0 6px 14px rgba(0,125,50,0.28); }" & vbCrLf
    html = html & "    .btn-salir:hover { background: #006428; }" & vbCrLf
    html = html & "    @media (max-width: 760px) { .summary { grid-template-columns: 1fr; } .title { font-size: 1.6rem; } }" & vbCrLf
    html = html & "  </style>" & vbCrLf
    html = html & "</head>" & vbCrLf
    html = html & "<body>" & vbCrLf
    html = html & "  <div class='container'>" & vbCrLf
    html = html & "    <div class='header'>" & vbCrLf
    html = html & "      <h1 class='title'>RESUMEN DE LA LIMPIEZA</h1>" & vbCrLf
    html = html & "      <p class='subtitle'>&#9888; Resultado de Limpieza Generado Autom&#225;ticamente &#9888;</p>" & vbCrLf
    html = html & "    </div>" & vbCrLf
    html = html & "    <div class='summary'>" & vbCrLf
    html = html & "      <div class='card'><div class='label'>&#128338; - Fecha y hora</div><div class='value'>" & HtmlEncode(CStr(Now)) & "</div></div>" & vbCrLf
    html = html & "      <div class='card'><div class='label'>&#128421; - Carpeta TEMP</div><div class='value'><code>" & HtmlEncode(tempFolderPath) & "</code></div></div>" & vbCrLf
    html = html & "      <div class='card'><div class='label'>&#9989; - Elementos eliminados</div><div class='value'>" & deletedItems & "</div></div>" & vbCrLf
    html = html & "      <div class='card'><div class='label'><span style='color:#d32f2f;'>&#10060;</span> - Elementos no eliminados</div><div class='value'>" & failedCount & "</div><div style='font-size:17px; color:#888; margin-top:4px;'>* Estos elementos son utilizados por el sistema y aplicaciones en ejecuci&#243;n.</div></div>" & vbCrLf

    html = html & "    </div>" & vbCrLf
    html = html & "    <div class='actions'><button class='btn-salir' onclick='salir()'>Salir</button></div>" & vbCrLf

    html = html & "  </div>" & vbCrLf
    html = html & "</body>" & vbCrLf
    html = html & "</html>" & vbCrLf

    tf.Write html
    tf.Close
    WriteReportToDesktop = filePath
End Function

Function HtmlEncode(ByVal text)
    Dim encoded
    encoded = CStr(text)
    encoded = Replace(encoded, "&", "&amp;")
    encoded = Replace(encoded, "<", "&lt;")
    encoded = Replace(encoded, ">", "&gt;")
    encoded = Replace(encoded, """", "&quot;")
    HtmlEncode = encoded
End Function

Sub OpenAndDeleteReport(ByVal filePath)
    Dim command, safePath, waitCycles

    If Len(filePath) = 0 Then Exit Sub
    If Not fso.FileExists(filePath) Then Exit Sub

    safePath = Replace(filePath, """", """""")
    command = "mshta.exe """ & safePath & """"

    On Error Resume Next
    ' Abre el HTML en ventana HTA y espera hasta que el usuario la cierre.
    shell.Run command, 1, True

    If Err.Number <> 0 Then
        Err.Clear
        Exit Sub
    End If
    On Error GoTo 0

    On Error Resume Next
    fso.DeleteFile filePath, True
    Err.Clear
    ' Reintentos insistentes para asegurar eliminacion del HTML tras cerrar la ventana.
    For waitCycles = 1 To 60
        If Not fso.FileExists(filePath) Then Exit For
        WScript.Sleep 500
        fso.DeleteFile filePath, True
        Err.Clear
    Next
    On Error GoTo 0
    ' --- BORRAR REPORTES DE MANTENIMIENTO SI EXISTEN ---
    Call DeleteMaintenanceReports()
End Sub

Sub DeleteMaintenanceReports()
    Dim userProfile, equipo, targetPdf
    Dim retry, deletedOk

    userProfile = shell.ExpandEnvironmentStrings("%USERPROFILE%")
    equipo = shell.ExpandEnvironmentStrings("%COMPUTERNAME%")
    targetPdf = userProfile & "\Reporte_Mantenimiento_" & equipo & ".pdf"

    If Not fso.FileExists(targetPdf) Then Exit Sub

    On Error Resume Next
    deletedOk = False
    For retry = 1 To 20
        fso.DeleteFile targetPdf, True
        If Err.Number = 0 Then
            deletedOk = True
            Exit For
        End If
        Err.Clear
        WScript.Sleep 300
    Next

    If Not deletedOk Then
        failedItems(targetPdf) = "PDF de mantenimiento en uso/no borrado (cierre el visor PDF e intente de nuevo)."
    End If
    On Error GoTo 0
End Sub
