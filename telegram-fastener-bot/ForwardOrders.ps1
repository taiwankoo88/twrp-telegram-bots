# Forwards web-order emails to procurement (added 2026-11-30, user request).
# The order page's Google Apps Script mails each order to the administrator's Outlook from the Gmail account in
# forward.json "from". This script, run by bot.mjs every few minutes, finds those emails in the Outlook Inbox and
# sends a new email from the Outlook profile (the administrator's company mailbox): To forward.json "to", CC the
# "cc" list plus the requester email written in the order email, the original subject, forward.json "body" text,
# and the order's Excel file attached.
# Only emails received after forward-state.json "since" (set on the first run) are forwarded, each once.
# -Draft saves the newest matching email's forward in Drafts instead of sending, and records nothing (for testing).
# The last output line is JSON: {forwarded: [{subject, cc, requester}], errors: [..]}.
param([string]$ConfigFile, [string]$StateFile, [switch]$Draft)
$ErrorActionPreference = 'Stop'
$cfg = Get-Content -Raw -LiteralPath $ConfigFile -Encoding UTF8 | ConvertFrom-Json
$state = $null
if (Test-Path -LiteralPath $StateFile) { $state = Get-Content -Raw -LiteralPath $StateFile -Encoding UTF8 | ConvertFrom-Json }
if (-not $state -or -not $state.since) {
  if (-not $Draft) {
    @{since = [DateTime]::UtcNow.ToString('o'); done = @()} | ConvertTo-Json | Set-Content -LiteralPath $StateFile -Encoding UTF8
    @{forwarded = @(); errors = @(); started = $true} | ConvertTo-Json -Compress
    return
  }
  $state = [pscustomobject]@{since = [DateTime]::UtcNow.AddDays(-30).ToString('o'); done = @()}
}
$since = [DateTime]::Parse($state.since).ToUniversalTime()
$done = [Collections.Generic.List[string]]::new()
foreach ($id in @($state.done)) { if ($id) { $done.Add([string]$id) } }

# Attach to the running Outlook (COM activation fails on this PC since 2026-10-07; see SendMail.ps1).
function Get-RunningOutlook { try { [Runtime.InteropServices.Marshal]::GetActiveObject('Outlook.Application') } catch { $null } }
Add-Type -Namespace ForwardOrders -Name Win -MemberDefinition '[DllImport("user32.dll")] public static extern bool ShowWindow(System.IntPtr h, int cmd);'
function Register-Outlook {
  $p = Get-Process OUTLOOK -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne 0 } | Select-Object -First 1
  if (-not $p) { return }
  [void](New-Object -ComObject WScript.Shell).AppActivate($p.Id)
  Start-Sleep -Milliseconds 500
  [void][ForwardOrders.Win]::ShowWindow($p.MainWindowHandle, 6)
}
$outlook = Get-RunningOutlook
if (-not $outlook) {
  if (-not (Get-Process OUTLOOK -ErrorAction SilentlyContinue)) {
    $exe = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE').'(default)'
    Start-Process -FilePath $exe -WindowStyle Minimized
  }
  for ($i = 0; $i -lt 60 -and -not $outlook; $i++) {
    Start-Sleep -Seconds 1
    $outlook = Get-RunningOutlook
    if (-not $outlook -and $i % 5 -eq 4) { Register-Outlook }
  }
  if (-not $outlook) { throw 'Outlook is not running and could not be attached to.' }
}

$forwarded = @(); $errors = @()
$tmp = Join-Path $PSScriptRoot 'forward-tmp'
try {
  $session = $outlook.GetNamespace('MAPI')
  $inbox = $session.GetDefaultFolder(6)
  $filter = "@SQL=""urn:schemas:httpmail:datereceived"" >= '" + $since.AddMinutes(-1).ToString('yyyy-MM-dd HH:mm') + "'"
  $items = @($inbox.Items.Restrict($filter)) | Where-Object {
    $_.Class -eq 43 -and ([string]$_.SenderEmailAddress).ToLower() -eq ([string]$cfg.from).ToLower() -and $_.Subject -match '^C3D[12] ' -and $_.ReceivedTime.ToUniversalTime() -ge $since
  } | Sort-Object ReceivedTime
  if ($Draft) { $items = @($items | Select-Object -Last 1) }
  foreach ($item in $items) {
    $key = [string]$item.PropertyAccessor.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x1035001F')
    if (-not $key) { $key = [string]$item.EntryID }
    if (-not $Draft -and $done.Contains($key)) { continue }
    try {
      $xlsx = $null
      foreach ($a in $item.Attachments) { if ($a.FileName -like '*.xlsx') { $xlsx = $a; break } }
      if (-not $xlsx) { throw "No Excel file attached: $($item.Subject)" }
      $folder = Join-Path $tmp ([guid]::NewGuid().ToString('N'))
      New-Item -ItemType Directory -Force -Path $folder | Out-Null
      $file = Join-Path $folder $xlsx.FileName
      $xlsx.SaveAsFile($file)
      $requester = $null
      if ([string]$item.Body -match 'Requester email:\s*([A-Za-z0-9._%+-]+@uesh\.sg)') { $requester = $Matches[1].ToLower() }
      $cc = @(@($cfg.cc) + @($requester)) | Where-Object { $_ } | ForEach-Object { $_.ToLower() } | Where-Object { $_ -ne ([string]$cfg.to).ToLower() } | Select-Object -Unique
      $mail = $outlook.CreateItem(0)
      $mail.To = $cfg.to
      $mail.CC = ($cc -join '; ')
      $mail.Subject = $item.Subject
      $mail.Body = $cfg.body
      [void]$mail.Attachments.Add($file)
      if ($Draft) { $mail.Save() } else { $mail.Send() }
      Remove-Item -LiteralPath $folder -Recurse -Force -ErrorAction SilentlyContinue
      $forwarded += @{subject = $item.Subject; cc = ($cc -join '; '); requester = $requester; draft = [bool]$Draft}
    } catch {
      $errors += "$($item.Subject): $($_.Exception.Message)"
    }
    # Each order email is handled once, also when it failed (the error is reported once; forward it by hand).
    if (-not $Draft) {
      $done.Add($key)
      while ($done.Count -gt 500) { $done.RemoveAt(0) }
      @{since = $state.since; done = @($done)} | ConvertTo-Json | Set-Content -LiteralPath $StateFile -Encoding UTF8
    }
  }
} finally {
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($outlook)
}
@{forwarded = @($forwarded); errors = @($errors)} | ConvertTo-Json -Compress -Depth 4
