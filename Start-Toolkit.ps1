<#
    Start-Toolkit.ps1  -  M365 Support Toolkit
    Not sure which script you need? Run this one.
    It asks what is wrong, downloads the right script from the toolkit website,
    runs it in its own window, and opens the report when it is done.
    It does not sign in to Microsoft 365 by itself and changes nothing.
    How to run: right-click the file > Run with PowerShell.
    Designed by Khaled Wefky
#>
$ToolName    = 'Start-Toolkit'
$ToolVersion = '1.0'
$Site        = 'https://eg-cloud-support.github.io/M365-Support-Toolkit'
$ErrorActionPreference = 'Stop'
$ProgressPreference    = 'SilentlyContinue'
$Started = Get-Date
$Reports = Join-Path ([Environment]::GetFolderPath('Desktop')) 'M365 Toolkit Reports'
$Store   = Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'M365 Support Toolkit\Scripts'
$LogList = New-Object System.Collections.ArrayList

# ---------------- catalog ----------------
$S = [ordered]@{
    'Diagnose-SignIn'            = @{ T = 'Check'; D = 'Explains every failed sign-in and the policy that blocked it' }
    'Get-UserInfo'               = @{ T = 'Check'; D = 'Full picture of a user: account, licenses, storage, security' }
    'Trace-MessageDelivery'      = @{ T = 'Check'; D = 'Follows an email: delivered, bounced, quarantine or spam' }
    'Check-MailboxIssues'        = @{ T = 'Check'; D = 'Forwarding, inbox rules, full mailbox, blocked senders' }
    'Check-DomainDNS'            = @{ T = 'Check'; D = 'MX, SPF, DKIM, DMARC and Autodiscover for a domain' }
    'Enable-MailboxArchive'      = @{ T = 'Fix';   D = 'Turns on the archive mailbox for extra storage' }
    'Check-CompromisedAccount'   = @{ T = 'Check'; D = 'Signs that an account was hacked, with a clear verdict' }
    'Secure-CompromisedAccount'  = @{ T = 'Fix';   D = 'Locks a hacked account down: block, sign out, new password' }
    'Get-LicenseReport'          = @{ T = 'Check'; D = 'All licenses: total, used, free, and wasted' }
    'Remove-BlockedUserLicenses' = @{ T = 'Fix';   D = 'Frees licenses held by blocked users, safely' }
    'Get-MFAStatus'              = @{ T = 'Check'; D = 'Who has no MFA, especially admins' }
    'Offboard-User'              = @{ T = 'Fix';   D = 'Everything for an employee who is leaving, in one run' }
    'Get-TenantHealthCheck'      = @{ T = 'Check'; D = 'Score out of 100 for the whole tenant, with a to-do list' }
}
$Problems = @(
    @{ K = '1'; N = "A user can't sign in";      L = @('Diagnose-SignIn', 'Get-UserInfo') }
    @{ K = '2'; N = "An email didn't arrive";    L = @('Trace-MessageDelivery', 'Check-MailboxIssues', 'Check-DomainDNS') }
    @{ K = '3'; N = 'Mailbox is full';           L = @('Get-UserInfo', 'Enable-MailboxArchive') }
    @{ K = '4'; N = 'Account may be hacked';     L = @('Check-CompromisedAccount', 'Secure-CompromisedAccount', 'Diagnose-SignIn') }
    @{ K = '5'; N = 'Licenses';                  L = @('Get-LicenseReport', 'Remove-BlockedUserLicenses') }
    @{ K = '6'; N = 'An employee is leaving';    L = @('Offboard-User') }
    @{ K = '7'; N = 'Domain and DNS';            L = @('Check-DomainDNS') }
    @{ K = '8'; N = 'Full tenant check';         L = @('Get-TenantHealthCheck', 'Get-MFAStatus', 'Get-LicenseReport') }
)
$Codes = @{
    'AADSTS50126' = 'Wrong username or password'; 'AADSTS50053' = 'Account locked: too many wrong passwords'; 'AADSTS50057' = 'The account is disabled'
    'AADSTS50055' = 'The password has expired'; 'AADSTS50034' = 'The user does not exist in this tenant'; 'AADSTS53003' = 'Blocked by a Conditional Access policy'
    'AADSTS53000' = 'The device must be compliant or registered'; 'AADSTS500121' = 'MFA was not completed'; 'AADSTS50079' = 'The user must register MFA'
    'AADSTS65001' = 'The app needs admin consent'; '5.1.1' = 'The recipient address does not exist'; '5.1.10' = 'The recipient was not found'
    '5.1.8' = 'The sender is blocked from sending'; '5.2.2' = 'The recipient mailbox is full'; '5.2.3' = 'The message is too big'
    '5.4.1' = 'Relay denied (domain or MX problem)'; '5.7.1' = 'Delivery not allowed'; '5.7.23' = 'SPF check failed'; '5.7.509' = 'Rejected by DMARC'
    '5.7.520' = 'External forwarding is blocked'; '5.7.708' = 'Sending blocked (low reputation)'
}
$CodeScript = @{ '5.2.2' = 'Enable-MailboxArchive'; '5.4.1' = 'Check-DomainDNS'; '5.7.23' = 'Check-DomainDNS'; '5.7.509' = 'Check-DomainDNS'; '5.7.520' = 'Check-MailboxIssues' }

# ---------------- screen helpers ----------------
function Log { param($k, $x) [void]$LogList.Add([pscustomobject]@{ Time = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'); Kind = $k; Text = "$x" }) }
function W { try { $w = [Console]::WindowWidth - 8 } catch { $w = 80 }; if ($w -lt 50) { $w = 50 }; if ($w -gt 90) { $w = 90 }; return $w }
function Box { param([string]$Text, [string]$Color = 'Cyan', [string]$Title = '')
    $w = W; Write-Host ''
    Write-Host ('   +' + ('-' * ($w + 2)) + '+') -ForegroundColor $Color
    if ($Title) { Write-Host ('   | ' + $Title.ToUpper().PadRight($w) + ' |') -ForegroundColor $Color }
    foreach ($p in ($Text -split "`n")) {
        $line = ''
        foreach ($word in ($p -split ' ')) {
            if (($line.Length + $word.Length + 1) -gt $w -and $line) { Write-Host ('   | ' + $line.PadRight($w) + ' |') -ForegroundColor $Color; $line = $word }
            elseif ($line) { $line = "$line $word" } else { $line = $word }
        }
        Write-Host ('   | ' + $line.PadRight($w) + ' |') -ForegroundColor $Color
    }
    Write-Host ('   +' + ('-' * ($w + 2)) + '+') -ForegroundColor $Color
    Log 'screen' $Text
}
function Ask { param([string]$P, [string[]]$Valid = @())
    while ($true) {
        $a = "$(Read-Host "   $P")".Trim()
        if (-not $Valid.Count -or ($Valid | Where-Object { $_ -ieq $a })) { Log 'answer' "$P = $a"; return $a }
        Write-Host ('   Please type one of: ' + ($Valid -join ', ')) -ForegroundColor Yellow
    }
}
function Banner {
    Clear-Host
    try { $Host.UI.RawUI.WindowTitle = "M365 Support Toolkit - Start" } catch { }
    Write-Host ''
    Write-Host '   ' -NoNewline; Write-Host ' >_ ' -ForegroundColor White -BackgroundColor DarkRed -NoNewline; Write-Host '  M365 Support Toolkit' -ForegroundColor White
    Write-Host ''
    $h = (Get-Date).Hour; $g = 'Good evening'; if ($h -lt 12) { $g = 'Good morning' } elseif ($h -lt 17) { $g = 'Good afternoon' }
    Write-Host "   $g, $([Environment]::UserName)! What can we help you with today?" -ForegroundColor Cyan
    Write-Host ('   ' + ('-' * (W))) -ForegroundColor DarkGray
}
function Tag { param($name) $x = $S[$name]; if ($x.T -eq 'Fix') { Write-Host ' FIX   ' -ForegroundColor White -BackgroundColor DarkYellow -NoNewline } else { Write-Host ' CHECK ' -ForegroundColor White -BackgroundColor DarkGreen -NoNewline } }

# ---------------- work ----------------
function Test-Update {
    try {
        $v = Invoke-RestMethod -Uri "$Site/versions.json" -TimeoutSec 4 -UseBasicParsing
        $script:Versions = $v
        if ($v.$ToolName -and ([version]"$($v.$ToolName)" -gt [version]$ToolVersion)) { Box -Color Cyan -Title 'A newer Start-Toolkit is ready' -Text "Download it from $Site" }
    } catch { $script:Versions = $null }
}
function Get-ToolScript { param([string]$Name)
    if (-not (Test-Path $Store)) { New-Item -ItemType Directory -Path $Store -Force | Out-Null }
    $path = Join-Path $Store "$Name.ps1"
    Write-Host "   Please wait, we are getting $Name for you..." -ForegroundColor DarkYellow
    try {
        $tmp = "$path.download"
        Invoke-WebRequest -Uri "$Site/$Name.ps1" -OutFile $tmp -UseBasicParsing -TimeoutSec 60
        $head = Get-Content -LiteralPath $tmp -TotalCount 40 -ErrorAction Stop | Out-String
        if ($head -notmatch [regex]::Escape($Name)) { Remove-Item $tmp -Force; throw 'The downloaded file is not the expected script.' }
        Move-Item -LiteralPath $tmp -Destination $path -Force
        try { Unblock-File -LiteralPath $path } catch { }
        Write-Host "   [OK] Latest $Name is ready" -ForegroundColor Green
        Log 'download' $Name
        return $path
    } catch {
        if (Test-Path $path) { Write-Host "   [!]  Could not get the latest copy, using the one from last time." -ForegroundColor Yellow; return $path }
        Box -Color Red -Title 'Download failed' -Text ("Could not download $Name. Check the internet connection, or download it from the website: $Site/?s=$Name`n($($_.Exception.Message))")
        return $null
    }
}
function Open-LatestReport { param([string]$Name, [datetime]$After)
    if (-not (Test-Path $Reports)) { return }
    # Newer scripts name the folder "<Tool> <date>", older ones "<Tool>_<user>_<date>". Take the newest folder made during this run.
    $d = Get-ChildItem -LiteralPath $Reports -Directory | Where-Object { $_.Name -ne 'Session logs' -and $_.LastWriteTime -ge $After.AddSeconds(-5) } | Sort-Object LastWriteTime -Descending | Select-Object -First 1
    if (-not $d) { return }
    $r = Get-ChildItem -LiteralPath $d.FullName -File | Where-Object { $_.Extension -in @('.docx', '.xlsx') -and $_.Name -notlike 'BACKUP*' } | Select-Object -First 1
    if (-not $r) { $r = Get-ChildItem -LiteralPath $d.FullName -File -Filter '*.html' | Select-Object -First 1 }
    Box -Color Green -Title 'Report ready' -Text ("Folder: $($d.FullName)`nTip: open the .json file in the Report viewer on the website for an interactive view.`nSend this folder to support if they ask for it.")
    if ($r -and ((Ask 'Open the report now? (Y/N)' @('Y', 'N', 'y', 'n')) -ieq 'Y')) { Invoke-Item -LiteralPath $r.FullName }
}
function Run-Tool { param([string]$Name)
    Write-Host ''
    Tag $Name; Write-Host " $Name" -ForegroundColor White
    Write-Host "         $($S[$Name].D)" -ForegroundColor Gray
    if ($S[$Name].T -eq 'Fix') { Box -Color Yellow -Title 'This tool makes changes' -Text 'It shows a preview, saves a BACKUP, and asks you to type a number before any change.' }
    if ((Ask 'Start it now? (Y/N)' @('Y', 'N', 'y', 'n')) -ine 'Y') { return }
    $p = Get-ToolScript $Name; if (-not $p) { return }
    $t0 = Get-Date
    Write-Host "   It opens in a new window. When it is done, press Enter there and come back here." -ForegroundColor Cyan
    Log 'run' $Name
    $exe = (Get-Process -Id $PID).Path; if (-not $exe) { $exe = 'powershell.exe' }
    Start-Process -FilePath $exe -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$p`"") -Wait
    Write-Host "   [OK] $Name finished" -ForegroundColor Green
    Open-LatestReport $Name $t0
}
function Pick-From { param([string[]]$List, [string]$Title)
    Box -Color Cyan -Title $Title -Text 'Start with number 1. Check scripts only read. Fix tools change things, safely.'
    $i = 0
    foreach ($n in $List) { $i++; Write-Host "   $i  " -NoNewline -ForegroundColor White; Tag $n; Write-Host " $n" -NoNewline -ForegroundColor White; Write-Host "  $($S[$n].D)" -ForegroundColor Gray }
    Write-Host '   B  Back' -ForegroundColor DarkGray
    $valid = @('B', 'b') + (1..$List.Count | ForEach-Object { "$_" })
    $a = Ask 'Choose' $valid
    if ($a -ieq 'B') { return }
    Run-Tool $List[[int]$a - 1]
}
function Code-Help {
    $c = (Ask 'Paste the error code (for example AADSTS50126 or 5.1.1)').ToUpper().Trim()
    if ($c -match 'AADSTS\s*(\d+)') { $c = 'AADSTS' + $matches[1] } elseif ($c -match '\b([45])\.(\d{1,3})\.(\d{1,3})\b') { $c = $matches[0] } elseif ($c -match '^\d{5,6}$') { $c = "AADSTS$c" }
    $m = $Codes[$c]
    $tool = 'Diagnose-SignIn'
    if ($c -match '^[45]\.') { $tool = 'Trace-MessageDelivery'; if ($CodeScript[$c]) { $tool = $CodeScript[$c] } }
    if ($m) { Box -Color Green -Title $c -Text "$m.`nThe best script for this: $tool" }
    else { Box -Color Cyan -Title $c -Text "We do not know this exact code yet. The best script to explain it: $tool" }
    Run-Tool $tool
}

# ---------------- main ----------------
try {
    try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch { }
    Banner
    Test-Update
    while ($true) {
        Write-Host ''
        foreach ($p in $Problems) { Write-Host ("   " + $p.K + "  ") -NoNewline -ForegroundColor White; Write-Host $p.N -ForegroundColor Gray }
        Write-Host ''
        Write-Host '   E  I have an error code' -ForegroundColor Gray
        Write-Host '   A  Show all scripts' -ForegroundColor Gray
        Write-Host '   R  Open my reports folder' -ForegroundColor Gray
        Write-Host '   W  Open the toolkit website' -ForegroundColor Gray
        Write-Host '   Q  Quit' -ForegroundColor Gray
        $c = Ask "What's the problem?" @('1', '2', '3', '4', '5', '6', '7', '8', 'E', 'A', 'R', 'W', 'Q', 'e', 'a', 'r', 'w', 'q')
        switch ($c.ToUpper()) {
            'Q' { return }
            'E' { Code-Help }
            'A' { Pick-From @($S.Keys) 'All scripts' }
            'R' { if (-not (Test-Path $Reports)) { New-Item -ItemType Directory -Path $Reports -Force | Out-Null }; Invoke-Item $Reports }
            'W' { Start-Process $Site }
            default { $p = $Problems | Where-Object { $_.K -eq $c } | Select-Object -First 1; Pick-From $p.L $p.N }
        }
        Banner
    }
}
catch { Box -Color Red -Title 'Something went wrong' -Text $_.Exception.Message }
finally {
    try {
        $dir = Join-Path $Reports 'Session logs'
        if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        $o = [ordered]@{ tool = $ToolName; version = $ToolVersion; started = $Started.ToString('s'); ended = (Get-Date).ToString('s'); computer = $env:COMPUTERNAME; events = $LogList }
        [IO.File]::WriteAllText((Join-Path $dir ("$ToolName " + $Started.ToString('yyyy-MM-dd HHmmss') + '.json')), ($o | ConvertTo-Json -Depth 4), (New-Object Text.UTF8Encoding($false)))
    } catch { }
    Write-Host ''
    Write-Host '   Thank you for using M365 Support Toolkit.' -ForegroundColor DarkGray
    [void](Read-Host '   Press Enter to close this window')
}
