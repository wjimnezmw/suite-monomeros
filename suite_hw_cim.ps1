# Invocado por Suite_TI_Monomeros_v2_CB.vbs (/LOADHARDWARE o fallback si WMI VB esta vacio)
# Usa CIM (64 bits) y escribe %TEMP%\suite_hw_ps_kv.txt  clave [Chr(1)] valor
$ErrorActionPreference = 'SilentlyContinue'
$T = [Environment]::GetEnvironmentVariable('TEMP')
$kv = Join-Path $T 'suite_hw_ps_kv.txt'
if (Test-Path $kv) { Remove-Item $kv -Force -ErrorAction SilentlyContinue }
$script:sout = @()
function W([string]$k, [string]$v) {
 if ($null -eq $v) { $v = '' }
 $v = ("$v" -replace '[\r\n]', ' ')
 $script:sout += "$k$([char]1)$v"
}

$e = Get-CimInstance Win32_SystemEnclosure | Select-Object -First 1
if ($e) {
 W 'SERIAL' $e.SerialNumber
 W 'ENC_MAN' $e.Manufacturer
}

$cs = Get-CimInstance Win32_ComputerSystem | Select-Object -First 1
if ($cs) {
 W 'CS_MAN' $cs.Manufacturer
 W 'MODEL' $cs.Model
 if ($cs.TotalPhysicalMemory) {
  W 'RAMGB' ([string]([int]([math]::Round($cs.TotalPhysicalMemory / 1GB, 0))))
 }
}

$pr = Get-CimInstance Win32_Processor | Select-Object -First 1
if ($pr) {
 $cn = $pr.Name.Trim()
 $nc = $pr.NumberOfCores
 $nt = $pr.NumberOfLogicalProcessors
 $ghz = [math]::Round($pr.MaxClockSpeed / 1000, 2)
 W 'CPU_PLAIN' ("$cn [$nc`C/${nt}T @ ${ghz} GHz]")
 W 'CPU_HTML' ("$cn <br><small>($nc Cores / $nt Hilos @ ${ghz} GHz)</small>")
}

$pta = @(Get-CimInstance Win32_PhysicalMemoryArray)
$slotsTot = 0
if ($pta.Count -gt 0) { $slotsTot = $pta[0].MemoryDevices }
$mods = @(Get-CimInstance Win32_PhysicalMemory)
$occ = $mods.Count
$det = ($mods | ForEach-Object { "{0}GB ({1}MHz)" -f ([int]($_.Capacity / 1GB)), $_.Speed }) -join ' '
$det = $det.Trim()
W 'SLOTS_HTML' ("<b>$occ de $slotsTot</b> ocupados <small>[$det]</small>")
W 'SLOTS_PLAIN' ("$occ/$slotsTot [$det]")

$dBoot = -1
$bp = Get-CimInstance Win32_DiskPartition | Where-Object { $_.BootPartition -eq $true } | Select-Object -First 1
if ($bp) { $dBoot = [int]$bp.DiskIndex }

$phys = @{}
try {
 Get-CimInstance -Namespace root/Microsoft/Windows/Storage MSFT_PhysicalDisk | ForEach-Object {
  $phys[$_.DeviceId.ToString()] = $_.MediaType
 }
} catch {}

$salOk = 'OK'
$salCol = '#007D32'
$htmlD = ''
$plD = ''
Get-CimInstance Win32_DiskDrive | ForEach-Object {
 if ($_.Status -ne 'OK') { $salOk = 'FALLA'; $salCol = '#d32f2f' }
 $idx = [int]$_.Index
 $typ = 'Disco'
 $ks = [string]$idx
 if ($phys.ContainsKey($ks)) {
  $mt = $phys[$ks]
  if ($mt -eq 3) { $typ = 'HDD' }
  elseif ($mt -eq 4) { $typ = 'SSD' }
 }
 $size = $_.Size
 if (-not $size) { return }
 $gw = [int]($size / 1GB)
 $tam = if ($gw -gt 900) { '1 TB' } elseif ($gw -gt 440) { '512 GB' } elseif ($gw -gt 220) { '256 GB' } elseif ($gw -gt 110) { '128 GB' } else { "$gw GB" }
 $star = ''; $lbl = ''; $col = '#555'
 if ($idx -eq $dBoot) { $star = '&#11088; '; $lbl = ' [SISTEMA]'; $col = '#007D32' }
 $mdl = $_.Model
 $htmlD += "$star<b style='color:$col;'>[$typ]</b> $mdl (<b>$tam</b>)<br>"
 $plD += "[$typ] $mdl (<b>$tam</b>)$lbl | "
}
W 'DISKS_HTML' $htmlD
W 'DISKS_PLAIN' $plD
W 'SALUD' $salOk
W 'SALUD_COL' $salCol

$htmlP = ''
$plP = ''
Get-CimInstance Win32_LogicalDisk -Filter 'DriveType=3' | ForEach-Object {
 if (-not $_.Size -or $_.Size -eq 0) { return }
 $t = [int]($_.Size / 1GB)
 $l = [math]::Round($_.FreeSpace / 1GB, 1)
 $pu = [math]::Round((($_.Size - $_.FreeSpace) / $_.Size) * 100, 1)
 $cu = if ($pu -ge 85) { '#d32f2f' } else { '#333' }
 $dv = $_.DeviceID
 $htmlP += "<b>$dv</b> $l GB libres de $t GB (<span style='color:$cu; font-weight:bold;'>$pu%</span>)<br>"
 $plP += "$dv ($pu% uso) | "
}
W 'PART_HTML' $htmlP
W 'PART_PLAIN' $plP

function Decode-WmiChar16($a) {
 if ($null -eq $a) { return '' }
 ($a | Where-Object { $_ -ne 0 } | ForEach-Object { [char]$_ }) -join ''
}

$htmlM = ''
$plM = ''
try {
 Get-CimInstance -Namespace root/wmi WmiMonitorID | Where-Object { $_.Active } | ForEach-Object {
  $ser = Decode-WmiChar16 $_.SerialNumberID
  $mod = Decode-WmiChar16 $_.UserFriendlyName
  $mar = (Decode-WmiChar16 $_.ManufacturerName).Trim()
  if ($mar -eq 'DEL') { $mar = 'DELL' }
  if ($mar -eq 'SAM') { $mar = 'SAMSUNG' }
  if ($mar -eq 'HPN') { $mar = 'HP' }
  if ([string]::IsNullOrWhiteSpace($ser)) { return }
  $htmlM += "&#128421; $mod (S/N: <b>$ser</b>)<br>"
  $plM += "$mod [$ser] | "
 }
} catch {}
if ([string]::IsNullOrWhiteSpace($htmlM)) {
 W 'MON_HTML' 'Solo pantalla integrada'
 W 'MON_PLAIN' 'Monitores: Solo integrada'
} else {
 W 'MON_HTML' $htmlM
 W 'MON_PLAIN' $plM
}

# ANSI (sin BOM): el VBScript abre el archivo como ASCII y debe encontrar el separador Chr(1).
$script:sout | Out-File -FilePath $kv -Encoding ascii -Force
