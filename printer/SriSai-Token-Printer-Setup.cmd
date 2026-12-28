<# : Sri Sai token printer - one-time set-up for this computer
@echo off
title Sri Sai token printer set-up
set "SSTP=%LOCALAPPDATA%\SriSaiTokenPrinter"
if not exist "%SSTP%" mkdir "%SSTP%"
copy /y "%~f0" "%SSTP%\helper.ps1" >nul
powershell -NoProfile -ExecutionPolicy Bypass -File "%SSTP%\helper.ps1" -Setup
echo.
pause
exit /b
#>
# Lets the clinic app print token slips with one press and no print window.
# - Runs for the signed-in Windows user only; needs no administrator rights.
# - Listens on this computer only (127.0.0.1), so no other computer can reach it.
# - Accepts one thing: a slip picture sent by the clinic app's own web address,
#   and prints it on the one printer chosen here. It cannot read files or run anything.
# To remove it: press Windows+R, type shell:startup, delete "Sri Sai token printer", restart.
param([switch]$Setup, [string]$ExtraOrigin = '', [string]$PrinterName = '', [string]$PrintToFile = '')

$ErrorActionPreference = 'Stop'
$Port = 17831
$Version = 1
$Origins = @('https://srisaihealthcare2027-crypto.github.io', 'https://srisaihealthcare.netlify.app')
if ($ExtraOrigin) { $Origins += $ExtraOrigin }
$Dir = Split-Path -Parent $MyInvocation.MyCommand.Path
$PrinterFile = Join-Path $Dir 'printer.txt'

function Get-SlipPrinter {
  if ($PrinterName) { return $PrinterName }
  if (Test-Path $PrinterFile) { return ([IO.File]::ReadAllText($PrinterFile)).Trim() }
  return ''
}

# A sentence saying why the printer cannot print now, or an empty text when it can.
function Get-PrinterProblem([string]$Name) {
  if (-not $Name) { return 'No token printer is chosen on this computer. Run the set-up file again.' }
  $p = @(Get-CimInstance Win32_Printer | Where-Object { $_.Name -eq $Name })
  if ($p.Count -eq 0) { return "The printer $Name is not on this computer any more. Run the set-up file again." }
  if ($p[0].WorkOffline) { return "The printer $Name is off or unplugged. Switch it on and print again." }
  return ''
}

function Send-Slip([byte[]]$Bytes) {
  Add-Type -AssemblyName System.Drawing
  $name = Get-SlipPrinter
  $problem = Get-PrinterProblem $name
  if ($problem) { throw $problem }
  $stream = New-Object IO.MemoryStream (, $Bytes)
  $script:slip = $null
  $doc = $null
  try {
    $script:slip = [Drawing.Image]::FromStream($stream)
    if ($script:slip.Width -gt 1200 -or $script:slip.Height -gt 4000) { throw 'The slip picture is too large.' }
    $doc = New-Object Drawing.Printing.PrintDocument
    $doc.DocumentName = 'Clinic token'
    $doc.PrintController = New-Object Drawing.Printing.StandardPrintController
    $doc.PrinterSettings.PrinterName = $name
    if (-not $doc.PrinterSettings.IsValid) { throw "Windows cannot use the printer $name." }
    if ($PrintToFile) { $doc.PrinterSettings.PrintToFile = $true; $doc.PrinterSettings.PrintFileName = $PrintToFile }
    # Sizes are in 1/100 inch. The clinic's choice is the driver's 72 x 210 mm roll (283 x 827).
    # Naming it here means the long 3276 mm roll set in Windows is not used for tokens.
    $roll = $null
    foreach ($s in $doc.PrinterSettings.PaperSizes) {
      if ([Math]::Abs($s.Width - 283) -le 6 -and [Math]::Abs($s.Height - 827) -le 6) { $roll = $s }
    }
    if (-not $roll) { $roll = New-Object Drawing.Printing.PaperSize ('Token slip', 283, 827) }
    $doc.DefaultPageSettings.PaperSize = $roll
    $doc.DefaultPageSettings.Landscape = $false
    $doc.DefaultPageSettings.Margins = New-Object Drawing.Printing.Margins (0, 0, 0, 0)
    $script:drawError = $null
    $doc.add_PrintPage({
      param($sender, $e)
      try {
        # The picture is made at 180 dots an inch, the printer's own resolution.
        $w = $script:slip.Width / 180 * 100
        $room = [Math]::Min($e.PageSettings.PrintableArea.Width, $e.PageBounds.Width)
        if ($room -gt 100 -and $w -gt $room) { $w = $room }
        $h = $w * $script:slip.Height / $script:slip.Width
        $e.Graphics.InterpolationMode = [Drawing.Drawing2D.InterpolationMode]::NearestNeighbor
        $e.Graphics.PixelOffsetMode = [Drawing.Drawing2D.PixelOffsetMode]::Half
        $e.Graphics.DrawImage($script:slip, (New-Object Drawing.RectangleF (0, 0, $w, $h)))
        $e.HasMorePages = $false
      } catch { $script:drawError = $_.Exception.Message; $e.Cancel = $true }
    })
    $doc.Print()
    if ($script:drawError) { throw $script:drawError }
  } finally {
    if ($doc) { $doc.Dispose() }
    if ($script:slip) { $script:slip.Dispose() }
    $stream.Dispose()
  }
}

function Send-Reply($Socket, [int]$Code, [string]$Origin, $Data) {
  $body = [Text.Encoding]::UTF8.GetBytes($(if ($null -eq $Data) { '' } else { $Data | ConvertTo-Json -Compress }))
  $text = @{ 200 = 'OK'; 204 = 'No Content'; 400 = 'Bad Request'; 403 = 'Forbidden'; 404 = 'Not Found'; 500 = 'Error' }[$Code]
  $head = "HTTP/1.1 $Code $text`r`nConnection: close`r`nCache-Control: no-store`r`nContent-Type: application/json; charset=utf-8`r`nContent-Length: $($body.Length)`r`n"
  if ($Origin) { $head += "Access-Control-Allow-Origin: $Origin`r`nVary: Origin`r`nAccess-Control-Allow-Methods: GET, POST`r`nAccess-Control-Allow-Headers: Content-Type`r`n" }
  $bytes = [Text.Encoding]::ASCII.GetBytes($head + "`r`n") + $body
  $sent = 0
  while ($sent -lt $bytes.Length) { $sent += $Socket.Send($bytes, $sent, $bytes.Length - $sent, 'None') }
}

function Read-Request($Socket) {
  $Socket.ReceiveTimeout = 4000; $Socket.SendTimeout = 4000
  $all = New-Object IO.MemoryStream
  $buf = New-Object byte[] 65536
  $end = -1; $need = 0; $head = ''
  while ($true) {
    $n = $Socket.Receive($buf)
    if ($n -le 0) { if ($end -lt 0) { return $null }; throw 'The slip did not arrive completely.' }
    $all.Write($buf, 0, $n)
    if ($end -lt 0) {
      $head = [Text.Encoding]::ASCII.GetString($all.ToArray())
      $end = $head.IndexOf("`r`n`r`n")
      if ($end -lt 0) { if ($all.Length -gt 32768) { throw 'Bad request' }; continue }
      $head = $head.Substring(0, $end)
      if ($head -match '(?im)^Content-Length:\s*(\d{1,9})\s*$') { $need = [int]$Matches[1] }
      if ($need -gt 2MB) { throw 'The slip picture is too large.' }
    }
    if ($all.Length -ge $end + 4 + $need) { break }
  }
  $body = New-Object byte[] $need
  [Array]::Copy($all.ToArray(), $end + 4, $body, 0, $need)
  $first = ($head -split "`r`n")[0] -split ' '
  $origin = ''; if ($head -match '(?im)^Origin:\s*(\S+)\s*$') { $origin = $Matches[1] }
  $hostName = ''; if ($head -match '(?im)^Host:\s*(\S+)\s*$') { $hostName = $Matches[1] }
  return @{ Method = $first[0]; Path = $first[1]; Origin = $origin; Host = $hostName; Body = $body }
}

function Invoke-Request($Socket) {
  $origin = ''
  try {
    $r = Read-Request $Socket
    if ($null -eq $r) { return }
    if ($Origins -notcontains $r.Origin -or $r.Host -ne "127.0.0.1:$Port") { Send-Reply $Socket 403 '' @{ ok = $false; error = 'Only the clinic app can print here.' }; return }
    $origin = $r.Origin
    if ($r.Method -eq 'OPTIONS') { Send-Reply $Socket 204 $origin $null; return }
    if ($r.Method -eq 'GET' -and $r.Path -eq '/status') {
      $name = Get-SlipPrinter
      Send-Reply $Socket 200 $origin @{ ok = $true; version = $Version; printer = $name; problem = (Get-PrinterProblem $name) }; return
    }
    if ($r.Method -eq 'POST' -and $r.Path -eq '/print') {
      Send-Slip $r.Body
      Send-Reply $Socket 200 $origin @{ ok = $true; printer = (Get-SlipPrinter) }; return
    }
    Send-Reply $Socket 404 $origin @{ ok = $false; error = 'Not found' }
  } catch {
    $msg = $_.Exception.Message
    try { Send-Reply $Socket 500 $origin @{ ok = $false; error = $msg } } catch { }
  }
}

function Start-Helper {
  $listener = New-Object Net.Sockets.Socket ([Net.Sockets.AddressFamily]::InterNetwork, [Net.Sockets.SocketType]::Stream, [Net.Sockets.ProtocolType]::Tcp)
  $listener.ExclusiveAddressUse = $true
  $listener.Bind((New-Object Net.IPEndPoint ([Net.IPAddress]::Loopback, $Port)))
  $listener.Listen(20)
  # Browsers open spare connections and leave them silent; those wait here without holding up a print.
  $open = New-Object Collections.ArrayList
  while ($true) {
    $ready = New-Object Collections.ArrayList
    [void]$ready.Add($listener)
    foreach ($o in $open) { [void]$ready.Add($o.Socket) }
    try { [Net.Sockets.Socket]::Select($ready, $null, $null, 15000000) } catch { $ready.Clear() }
    foreach ($s in @($ready)) {
      if ([object]::ReferenceEquals($s, $listener)) {
        try { [void]$open.Add([pscustomobject]@{ Socket = $listener.Accept(); At = [DateTime]::UtcNow }) } catch { }
      } else {
        try { Invoke-Request $s } finally { foreach ($o in @($open)) { if ([object]::ReferenceEquals($o.Socket, $s)) { $open.Remove($o) } }; try { $s.Shutdown('Send') } catch { }; $s.Close() }
      }
    }
    foreach ($o in @($open)) { if (([DateTime]::UtcNow - $o.At).TotalSeconds -gt 60) { $open.Remove($o); $o.Socket.Close() } }
  }
}

function Install-Helper {
  Write-Host 'Sri Sai token printer set-up' -ForegroundColor Green
  Write-Host ''
  $all = @(Get-CimInstance Win32_Printer | Sort-Object Name | ForEach-Object { $_.Name })
  if ($all.Count -eq 0) { Write-Host 'No printer is installed on this computer. Install the RP3150 printer first, then open this file again.' -ForegroundColor Red; return }
  $match = @($all | Where-Object { $_ -like '*RP3150*' })
  if ($PrinterName) { $name = $PrinterName }
  elseif ($match.Count -eq 1) { $name = $match[0] }
  else {
    Write-Host 'Which printer prints the tokens?'
    for ($i = 0; $i -lt $all.Count; $i++) { Write-Host ("  {0}. {1}" -f ($i + 1), $all[$i]) }
    do { $n = 0; $ok = [int]::TryParse((Read-Host 'Type its number and press Enter'), [ref]$n) } until ($ok -and $n -ge 1 -and $n -le $all.Count)
    $name = $all[$n - 1]
  }
  [IO.File]::WriteAllText($PrinterFile, $name)
  # an earlier copy of this helper, if one is running
  Get-CimInstance Win32_Process -Filter "Name = 'powershell.exe'" | Where-Object { $_.ProcessId -ne $PID -and $_.CommandLine -like '*SriSaiTokenPrinter\helper.ps1*' -and $_.CommandLine -notlike '*-Setup*' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force }
  $exe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
  $arguments = '-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + (Join-Path $Dir 'helper.ps1') + '"'
  $link = (New-Object -ComObject WScript.Shell).CreateShortcut((Join-Path ([Environment]::GetFolderPath('Startup')) 'Sri Sai token printer.lnk'))
  $link.TargetPath = $exe; $link.Arguments = $arguments; $link.WindowStyle = 7; $link.Description = 'Prints clinic tokens without a print window'; $link.Save()
  Start-Process -FilePath $exe -ArgumentList $arguments -WindowStyle Hidden
  $up = $false
  for ($i = 0; $i -lt 40 -and -not $up; $i++) { Start-Sleep -Milliseconds 250; try { $c = New-Object Net.Sockets.TcpClient; $c.Connect('127.0.0.1', $Port); $up = $true; $c.Close() } catch { } }
  if ($up) {
    Write-Host "Ready. Tokens will print on: $name" -ForegroundColor Green
    Write-Host 'It starts by itself every time you sign in to Windows.'
    Write-Host 'Now open the clinic app > Settings > Printer set-up, and press "Print a test slip".'
  } else { Write-Host 'The helper did not start. Please send a photo of this window.' -ForegroundColor Red }
}

if ($Setup) { try { Install-Helper } catch { Write-Host ('Set-up stopped: ' + $_.Exception.Message) -ForegroundColor Red } }
else { Start-Helper }
