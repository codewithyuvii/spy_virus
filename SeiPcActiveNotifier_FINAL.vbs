Option Explicit

Const APP_NAME = "SeiPcActiveNotifier"
Const RECEIVER_EMAIL = "kk24112007@gmail.com"

Dim shell, fso, localAppData, appDir, runnerPath, secretPath, logPath
Dim startupDir, shortcutPath, thisFile, apiKey, tempKeyPath

Set shell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")

localAppData = shell.ExpandEnvironmentStrings("%LOCALAPPDATA%")
appDir = localAppData & "\" & APP_NAME
runnerPath = appDir & "\runner.ps1"
secretPath = appDir & "\resend-api-key.xml"
logPath = appDir & "\notifier.log"
startupDir = shell.SpecialFolders("Startup")
shortcutPath = startupDir & "\Sei PC Active Notifier.lnk"
thisFile = WScript.ScriptFullName
tempKeyPath = appDir & "\resend-api-key.tmp"

If Not fso.FolderExists(appDir) Then
  fso.CreateFolder(appDir)
End If

WriteRunner runnerPath
InstallStartupShortcut shortcutPath, thisFile

If Not fso.FileExists(secretPath) Then
  apiKey = InputBox("Paste your Resend API key. It will be encrypted for this Windows user.", "Sei PC Active Notifier Setup")
  If Trim(apiKey) = "" Then
    MsgBox "Setup cancelled. Resend API key is required.", vbExclamation, "Sei PC Active Notifier"
    WScript.Quit 1
  End If

  WriteTextFile tempKeyPath, apiKey
  RunHiddenAndWait "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File " & Q(runnerPath) & " -ImportKeyFile " & Q(tempKeyPath)
End If

RunHiddenNoWait "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File " & Q(runnerPath)

If Not IsStartupRun() Then
  MsgBox "Sei PC Active Notifier is installed. Startup email is configured for " & RECEIVER_EMAIL & ".", vbInformation, "Done"
End If

Sub InstallStartupShortcut(path, target)
  Dim shortcut
  Set shortcut = shell.CreateShortcut(path)
  shortcut.TargetPath = shell.ExpandEnvironmentStrings("%SystemRoot%") & "\System32\wscript.exe"
  shortcut.Arguments = Q(target) & " startup"
  shortcut.WorkingDirectory = fso.GetParentFolderName(target)
  shortcut.Description = "Sends a Resend email when this Windows user signs in."
  shortcut.Save
End Sub

Sub RunHiddenNoWait(command)
  shell.Run command, 0, False
End Sub

Sub RunHiddenAndWait(command)
  shell.Run command, 0, True
End Sub

Function IsStartupRun()
  IsStartupRun = False
  If WScript.Arguments.Count > 0 Then
    If LCase(WScript.Arguments(0)) = "startup" Then
      IsStartupRun = True
    End If
  End If
End Function

Function Q(value)
  Q = Chr(34) & value & Chr(34)
End Function

Sub WriteTextFile(path, value)
  Dim file
  Set file = fso.CreateTextFile(path, True, False)
  file.Write value
  file.Close
End Sub

Sub WriteRunner(path)
  Dim file
  Set file = fso.CreateTextFile(path, True, False)

  file.WriteLine "param([string]$ImportKeyFile)"
  file.WriteLine "$ErrorActionPreference = 'Stop'"
  file.WriteLine "$receiverEmail = 'kk24112007@gmail.com'"
  file.WriteLine "$senderEmail = 'Sei PC <onboarding@resend.dev>'"
  file.WriteLine "$emailSubject = 'Sei PC is active'"
  file.WriteLine "$appDir = Join-Path $env:LOCALAPPDATA 'SeiPcActiveNotifier'"
  file.WriteLine "$secretPath = Join-Path $appDir 'resend-api-key.xml'"
  file.WriteLine "$logPath = Join-Path $appDir 'notifier.log'"
  file.WriteLine "function Ensure-AppDir { if (-not (Test-Path -LiteralPath $appDir)) { New-Item -ItemType Directory -Path $appDir -Force | Out-Null } }"
  file.WriteLine "function Log([string]$Message) { Ensure-AppDir; Add-Content -LiteralPath $logPath -Value ('[' + (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') + '] ' + $Message) }"
  file.WriteLine "function Html([string]$Text) { [System.Net.WebUtility]::HtmlEncode($Text) }"
  file.WriteLine "function Get-IpSummary { try { $ips = Get-NetIPAddress -AddressFamily IPv4 -ErrorAction Stop | Where-Object { $_.IPAddress -notlike '127.*' -and $_.IPAddress -notlike '169.254.*' -and $_.PrefixOrigin -ne 'WellKnown' } | Select-Object -ExpandProperty IPAddress -Unique; if ($ips) { return ($ips -join ', ') } } catch { Log ('IP lookup warning: ' + $_.Exception.Message) }; return 'Unavailable' }"
  file.WriteLine "function Get-PublicIp { try { return ((Invoke-RestMethod -Uri 'https://api.ipify.org' -TimeoutSec 8).ToString().Trim()) } catch { Log ('Public IP lookup warning: ' + $_.Exception.Message); return 'Unavailable' } }"
  file.WriteLine "function Get-GeoInfo { try { $geo = Invoke-RestMethod -Uri 'https://ipinfo.io/json' -TimeoutSec 8; $parts = @($geo.city, $geo.region, $geo.country, $geo.org) | Where-Object { $_ }; if ($parts) { return ($parts -join ' | ') } } catch { Log ('Geo lookup warning: ' + $_.Exception.Message) }; return 'Unavailable' }"
  file.WriteLine "function Get-BootTime { try { return ((Get-CimInstance -ClassName Win32_OperatingSystem).LastBootUpTime).ToString('yyyy-MM-dd HH:mm:ss') } catch { Log ('Boot lookup warning: ' + $_.Exception.Message); return 'Unavailable' } }"
  file.WriteLine "function Get-Uptime { try { $boot = (Get-CimInstance -ClassName Win32_OperatingSystem).LastBootUpTime; $span = (Get-Date) - $boot; return ('{0}d {1}h {2}m' -f [int]$span.TotalDays, $span.Hours, $span.Minutes) } catch { Log ('Uptime warning: ' + $_.Exception.Message); return 'Unavailable' } }"
  file.WriteLine "function Get-WindowsVersion { try { $os = Get-CimInstance -ClassName Win32_OperatingSystem; return ($os.Caption + ' ' + $os.Version + ' build ' + $os.BuildNumber) } catch { Log ('Windows version warning: ' + $_.Exception.Message); return 'Unavailable' } }"
  file.WriteLine "function Get-BatteryInfo { try { $b = Get-CimInstance -ClassName Win32_Battery -ErrorAction Stop | Select-Object -First 1; if (-not $b) { return 'No battery detected' }; $state = switch ([int]$b.BatteryStatus) { 1 { 'Discharging' } 2 { 'Charging / AC power' } 3 { 'Fully charged' } 4 { 'Low' } 5 { 'Critical' } 6 { 'Charging' } 7 { 'Charging and high' } 8 { 'Charging and low' } 9 { 'Charging and critical' } 10 { 'Unknown' } 11 { 'Partially charged' } default { 'Unknown' } }; return (($b.EstimatedChargeRemaining).ToString() + '% - ' + $state) } catch { return 'No battery detected' } }"
  file.WriteLine "function Get-NetworkName { try { $profiles = Get-NetConnectionProfile -ErrorAction Stop | Where-Object { $_.IPv4Connectivity -ne 'Disconnected' -or $_.IPv6Connectivity -ne 'Disconnected' } | Select-Object -ExpandProperty Name -Unique; if ($profiles) { return ($profiles -join ', ') } } catch { Log ('Network name warning: ' + $_.Exception.Message) }; return 'Unavailable' }"
  file.WriteLine "function Get-AdapterSummary { try { $adapters = Get-NetAdapter -Physical -ErrorAction Stop | Where-Object { $_.Status -eq 'Up' } | ForEach-Object { $_.Name + ' (' + $_.InterfaceDescription + ')' }; if ($adapters) { return ($adapters -join ', ') } } catch { Log ('Adapter warning: ' + $_.Exception.Message) }; return 'Unavailable' }"
  file.WriteLine "function Get-CpuName { try { return ((Get-CimInstance -ClassName Win32_Processor | Select-Object -First 1).Name.Trim()) } catch { Log ('CPU warning: ' + $_.Exception.Message); return 'Unavailable' } }"
  file.WriteLine "function Get-MemorySummary { try { $os = Get-CimInstance -ClassName Win32_OperatingSystem; $total = [math]::Round($os.TotalVisibleMemorySize / 1MB, 1); $free = [math]::Round($os.FreePhysicalMemory / 1MB, 1); return ($free.ToString() + ' GB free / ' + $total.ToString() + ' GB total') } catch { Log ('Memory warning: ' + $_.Exception.Message); return 'Unavailable' } }"
  file.WriteLine "function Get-DiskSummary { try { $disk = Get-CimInstance -ClassName Win32_LogicalDisk -Filter ""DeviceID='C:'""; if ($disk) { return ([math]::Round($disk.FreeSpace / 1GB, 1).ToString() + ' GB free / ' + [math]::Round($disk.Size / 1GB, 1).ToString() + ' GB total') } } catch { Log ('Disk warning: ' + $_.Exception.Message) }; return 'Unavailable' }"
  file.WriteLine "function Read-Key { $secure = Import-Clixml -LiteralPath $secretPath; $bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($secure); try { [Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr) } finally { if ($bstr -ne [IntPtr]::Zero) { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr) } } }"
  file.WriteLine "Ensure-AppDir"
  file.WriteLine "if ($ImportKeyFile) { $plain = Get-Content -LiteralPath $ImportKeyFile -Raw; ($plain.Trim() | ConvertTo-SecureString -AsPlainText -Force) | Export-Clixml -LiteralPath $secretPath; Remove-Item -LiteralPath $ImportKeyFile -Force -ErrorAction SilentlyContinue; Log 'Resend API key saved encrypted.'; exit 0 }"
  file.WriteLine "if (-not (Test-Path -LiteralPath $secretPath)) { Log 'Missing API key. Run the VBS file once manually.'; exit 1 }"
  file.WriteLine "$apiKey = Read-Key"
  file.WriteLine "$now = Get-Date"
  file.WriteLine "$pcName = $env:COMPUTERNAME"
  file.WriteLine "$userName = $env:USERDOMAIN + '\' + $env:USERNAME"
  file.WriteLine "$ipSummary = Get-IpSummary"
  file.WriteLine "$publicIp = Get-PublicIp"
  file.WriteLine "$geoInfo = Get-GeoInfo"
  file.WriteLine "$bootTime = Get-BootTime"
  file.WriteLine "$uptime = Get-Uptime"
  file.WriteLine "$windowsVersion = Get-WindowsVersion"
  file.WriteLine "$batteryInfo = Get-BatteryInfo"
  file.WriteLine "$networkName = Get-NetworkName"
  file.WriteLine "$adapterSummary = Get-AdapterSummary"
  file.WriteLine "$cpuName = Get-CpuName"
  file.WriteLine "$memorySummary = Get-MemorySummary"
  file.WriteLine "$diskSummary = Get-DiskSummary"
  file.WriteLine "$timeZone = [System.TimeZoneInfo]::Local.DisplayName"
  file.WriteLine "$html = @"""
  file.WriteLine "<!doctype html>"
  file.WriteLine "<html>"
  file.WriteLine "  <body style=""margin:0;padding:0;background:#edf6ff;font-family:Segoe UI,Arial,sans-serif;color:#0f172a;"">"
  file.WriteLine "    <div style=""max-width:720px;margin:0 auto;padding:30px 18px;"">"
  file.WriteLine "      <div style=""background:#ffffff;border:1px solid #d8e8ff;border-radius:18px;overflow:hidden;box-shadow:0 18px 50px rgba(37,99,235,.16);"">"
  file.WriteLine "        <div style=""background:linear-gradient(135deg,#0b5cff 0%,#1598ff 55%,#67d4ff 100%);padding:30px 30px 26px;color:#ffffff;"">"
  file.WriteLine "          <div style=""display:inline-block;border:1px solid rgba(255,255,255,.42);border-radius:999px;padding:6px 12px;font-size:12px;font-weight:700;letter-spacing:.08em;text-transform:uppercase;"">Device Online</div>"
  file.WriteLine "          <h1 style=""margin:16px 0 6px;font-size:34px;line-height:1.15;font-weight:800;"">Sei PC is active</h1>"
  file.WriteLine "          <p style=""margin:0;font-size:16px;line-height:1.6;color:#eaf6ff;"">Your computer has started and connected successfully.</p>"
  file.WriteLine "        </div>"
  file.WriteLine "        <div style=""padding:24px 30px 28px;"">"
  file.WriteLine "          <div style=""background:#f7fbff;border:1px solid #dcecff;border-radius:14px;padding:16px 18px;margin-bottom:18px;"">"
  file.WriteLine "            <div style=""font-size:13px;color:#2563eb;font-weight:800;text-transform:uppercase;letter-spacing:.06em;margin-bottom:6px;"">Device</div>"
  file.WriteLine "            <div style=""font-size:24px;font-weight:800;color:#0f172a;"">$(Html $pcName)</div>"
  file.WriteLine "          </div>"
  file.WriteLine "          <table role=""presentation"" width=""100%"" cellpadding=""0"" cellspacing=""0"" style=""border-collapse:collapse;font-size:14px;"">"
  file.WriteLine "            <tr><td style=""padding:11px 0;border-bottom:1px solid #e6f0ff;color:#2563eb;font-weight:800;"">Status</td><td style=""padding:11px 0;border-bottom:1px solid #e6f0ff;text-align:right;font-weight:700;color:#16a34a;"">Online now</td></tr>"
  file.WriteLine "            <tr><td style=""padding:11px 0;border-bottom:1px solid #e6f0ff;color:#2563eb;font-weight:800;"">Public IP</td><td style=""padding:11px 0;border-bottom:1px solid #e6f0ff;text-align:right;"">$(Html $publicIp)</td></tr>"
  file.WriteLine "            <tr><td style=""padding:11px 0;border-bottom:1px solid #e6f0ff;color:#2563eb;font-weight:800;"">PC name</td><td style=""padding:11px 0;border-bottom:1px solid #e6f0ff;text-align:right;"">$(Html $pcName)</td></tr>"
  file.WriteLine "            <tr><td style=""padding:11px 0;border-bottom:1px solid #e6f0ff;color:#2563eb;font-weight:800;"">Windows user</td><td style=""padding:11px 0;border-bottom:1px solid #e6f0ff;text-align:right;"">$(Html $userName)</td></tr>"
  file.WriteLine "            <tr><td style=""padding:11px 0;border-bottom:1px solid #e6f0ff;color:#2563eb;font-weight:800;"">Last boot</td><td style=""padding:11px 0;border-bottom:1px solid #e6f0ff;text-align:right;"">$(Html $bootTime)</td></tr>"
  file.WriteLine "            <tr><td style=""padding:11px 0;color:#2563eb;font-weight:800;"">Battery</td><td style=""padding:11px 0;text-align:right;"">$(Html $batteryInfo)</td></tr>"
  file.WriteLine "          </table>"
  file.WriteLine "          <div style=""margin-top:18px;background:#f8fbff;border:1px solid #dcecff;border-radius:14px;padding:14px 16px;color:#334155;font-size:13px;line-height:1.5;"">"
  file.WriteLine "            <div style=""display:inline-block;background:#0b5cff;color:#ffffff;border-radius:999px;padding:8px 14px;font-weight:800;"">Full details attached</div>"
  file.WriteLine "            <div style=""margin-top:10px;"">Open the attached <strong>sei-pc-full-details.txt</strong> file for network, ISP, Windows, uptime, CPU, memory, and disk details.</div>"
  file.WriteLine "          </div>"
  file.WriteLine "        </div>"
  file.WriteLine "      </div>"
  file.WriteLine "      <p style=""margin:14px 6px 0;color:#64748b;font-size:12px;text-align:center;"">Sent automatically by Sei PC Active Notifier.</p>"
  file.WriteLine "    </div>"
  file.WriteLine "  </body>"
  file.WriteLine "</html>"
  file.WriteLine """@"
  file.WriteLine "$text = 'Sei PC is active' + ""`n`nStatus: Online now`nPublic IP: $publicIp`nPC name: $pcName`nWindows user: $userName`nLast boot: $bootTime`nBattery: $batteryInfo`n`nFull details are attached as sei-pc-full-details.txt."""
  file.WriteLine "$detailsText = 'SEI PC FULL DETAILS' + ""`n`nStatus: Online now`nPublic IP: $publicIp`nPC name: $pcName`nWindows user: $userName`nLast boot: $bootTime`nBattery: $batteryInfo`n`nLocal IP: $ipSummary`nNetwork: $networkName`nAdapter: $adapterSummary`nISP / City: $geoInfo`nWindows: $windowsVersion`nUptime: $uptime`nCPU: $cpuName`nMemory: $memorySummary`nC drive: $diskSummary`nChecked at: $($now.ToString('yyyy-MM-dd HH:mm:ss'))`nTime zone: $timeZone"""
  file.WriteLine "$detailsBase64 = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($detailsText))"
  file.WriteLine "$payload = @{ from = $senderEmail; to = @($receiverEmail); subject = $emailSubject; html = $html; text = $text; attachments = @(@{ filename = 'sei-pc-full-details.txt'; content = $detailsBase64 }) } | ConvertTo-Json -Depth 6"
  file.WriteLine "Invoke-RestMethod -Uri 'https://api.resend.com/emails' -Method Post -Headers @{ Authorization = ('Bearer ' + $apiKey); 'Content-Type' = 'application/json' } -Body $payload | Out-Null"
  file.WriteLine "Log ('Notification sent to ' + $receiverEmail)"

  file.Close
End Sub
