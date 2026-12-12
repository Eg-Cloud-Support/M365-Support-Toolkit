<#
.SYNOPSIS
    Trace-MessageDelivery.ps1 - Finds out what happened to an email: delivered, failed, in quarantine, or marked as spam.
    Search by sender, recipient, or subject. Every bounce (NDR) code is explained in simple words with the fix.
.DESCRIPTION
    READ-ONLY. This script does NOT change anything in your tenant.
    Search   : Sender and/or recipient (one or many), part of the subject, and how many days back (1 to 90).
    Setup    : Prepares PowerShell automatically on first run (TLS 1.2, NuGet, PowerShell Gallery, modules).
    Report   : Excel (one row per email + the delivery steps of the problem emails) + web report + .json file
    Role     : Exchange Administrator (or Global Reader / Security Reader)
    Modules  : ExchangeOnlineManagement (installed automatically if missing)
    How to run: Right-click the file > Run with PowerShell
.NOTES
    Version 1.0 - M365 Support Toolkit - Designed by Khaled Wefky
#>

#region ================= Shared helpers (M365 Support Toolkit) =================
# You don't need to change anything in this section.
$Script:ToolkitVersion = '2.5'
$Script:ReportRoot     = Join-Path ([Environment]::GetFolderPath('Desktop')) 'M365 Toolkit Reports'
$Script:Inv            = [Globalization.CultureInfo]::InvariantCulture
$Script:G              = 'https://graph.microsoft.com/v1.0'
$Script:WaitText       = 'Please wait, we are working for you...'
$Script:Quiet          = $false

# =====================================================================
#  ACTIVITY LOG
#  Records everything shown on screen and every choice the user types,
#  with the time. Saved inside every report .json (activityLog) and as a
#  separate file in "M365 Toolkit Reports\Session logs". The file is
#  updated after every answer, so it exists even if the window is closed.
# =====================================================================
$Script:ActivityLog   = New-Object System.Collections.ArrayList
$Script:LogLineBuffer = ''
$Script:LogMax        = 20000
$Script:LogDropped    = 0
$Script:SavedReports  = New-Object System.Collections.ArrayList
$Script:SessionStart  = Get-Date
$Script:ScriptFile    = if ($PSCommandPath) { Split-Path $PSCommandPath -Leaf } else { 'Unknown script' }
$Script:ScriptVersion = ''
try { if ($PSCommandPath) { $vl = Select-String -LiteralPath $PSCommandPath -Pattern 'Version\s+(\d+(\.\d+)+)' -List -ErrorAction Stop; if ($vl) { $Script:ScriptVersion = $vl.Matches[0].Groups[1].Value } } } catch {}
$Script:Session = [ordered]@{
    sessionId      = [guid]::NewGuid().ToString()
    script         = $Script:ScriptFile
    scriptVersion  = $Script:ScriptVersion
    toolkitVersion = $Script:ToolkitVersion
    computer       = $env:COMPUTERNAME
    windowsUser    = "$env:USERDOMAIN\$env:USERNAME"
    powershell     = "$($PSVersionTable.PSVersion) ($($PSVersionTable.PSEdition))"
    adminAccount   = ''
    tenant         = ''
    started        = $Script:SessionStart.ToString('yyyy-MM-dd HH:mm:ss', $Script:Inv)
    ended          = ''
    durationMinutes = 0
    outcome        = 'Running'
    reports        = @()
}
$Script:SessionLogPath = Join-Path (Join-Path $Script:ReportRoot 'Session logs') ("{0}_{1}_{2}.json" -f ($Script:ScriptFile -replace '\.ps1$', ''), $Script:SessionStart.ToString('yyyy-MM-dd_HHmmss', $Script:Inv), $Script:Session.sessionId.Substring(0, 8))

function Add-ToolkitLog {
    param([string]$Type, [string]$Text, [string]$Answer)
    if ($Script:ActivityLog.Count -ge $Script:LogMax) { $Script:LogDropped++; return }
    $e = [ordered]@{ time = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss', $Script:Inv); type = $Type; text = $Text }
    if ($PSBoundParameters.ContainsKey('Answer')) { $e['answer'] = $Answer }
    [void]$Script:ActivityLog.Add($e)
}

function Clear-ToolkitLogBuffer {
    if ($Script:LogLineBuffer) {
        $t = $Script:LogLineBuffer.TrimEnd()
        $Script:LogLineBuffer = ''
        if ($t.Trim() -and $t -notmatch '^\s*[=\-]{10,}\s*$') { Add-ToolkitLog -Type 'Screen' -Text $t }
    }
}

function Write-Host {
    # Same as the normal Write-Host, but also records the text in the activity log.
    [CmdletBinding()]
    param([Parameter(Position = 0)][object]$Object, [switch]$NoNewline, [object]$Separator, [System.ConsoleColor]$ForegroundColor, [System.ConsoleColor]$BackgroundColor)
    Microsoft.PowerShell.Utility\Write-Host @PSBoundParameters
    $txt = if ($null -eq $Object) { '' } elseif ($Object -is [string]) { $Object } else { (@($Object) | ForEach-Object { [string]$_ }) -join ' ' }
    $Script:LogLineBuffer += $txt
    if ($txt -match '^\s*Something went wrong') { $Script:Session.outcome = 'Error' }
    elseif ($txt -match '^\s*Sign-in failed') { $Script:Session.outcome = 'Sign-in failed' }
    if (-not $NoNewline) { Clear-ToolkitLogBuffer }
}

function Read-Host {
    # Same as the normal Read-Host, but records the question and the answer in the activity log.
    [CmdletBinding()]
    param([Parameter(Position = 0)][object]$Prompt, [switch]$AsSecureString)
    Clear-ToolkitLogBuffer
    if ($AsSecureString) {
        $s = if ($PSBoundParameters.ContainsKey('Prompt')) { Microsoft.PowerShell.Utility\Read-Host -Prompt $Prompt -AsSecureString } else { Microsoft.PowerShell.Utility\Read-Host -AsSecureString }
        Add-ToolkitLog -Type 'Input' -Text ([string]$Prompt) -Answer '(hidden)'
        Save-SessionLog
        return $s
    }
    $a = if ($PSBoundParameters.ContainsKey('Prompt')) { Microsoft.PowerShell.Utility\Read-Host -Prompt $Prompt } else { Microsoft.PowerShell.Utility\Read-Host }
    Add-ToolkitLog -Type 'Input' -Text ([string]$Prompt).Trim() -Answer $(if ([string]$a -eq '') { '(Enter)' } else { [string]$a })
    Save-SessionLog
    return $a
}

function Get-ActivityLogObject {
    Clear-ToolkitLogBuffer
    $now = Get-Date
    $Script:Session.durationMinutes = [math]::Round(($now - $Script:SessionStart).TotalMinutes, 1)
    $Script:Session.reports = @($Script:SavedReports | ForEach-Object { $_.Path })
    [ordered]@{
        session = $Script:Session
        note    = 'Everything shown on screen (Screen), every question and answer (Input), and important events (Event), in order.'
        droppedEntries = $Script:LogDropped
        steps   = @($Script:ActivityLog.ToArray())
    }
}

function ConvertTo-ToolkitJson {
    param($Object)
    $json = ConvertTo-Json -InputObject $Object -Depth 10
    $json -replace '\\u0027', "'" -replace '\\u003c', '<' -replace '\\u003e', '>' -replace '\\u0026', '&'
}

function Save-SessionLog {
    try {
        $dir = Split-Path $Script:SessionLogPath -Parent
        if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        [System.IO.File]::WriteAllText($Script:SessionLogPath, (ConvertTo-ToolkitJson (Get-ActivityLogObject)), (New-Object System.Text.UTF8Encoding($false)))
    } catch {}
}

function Complete-ToolkitSession {
    # Called once at the end: writes the full activity log into every report .json of this session.
    $Script:Session.ended = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss', $Script:Inv)
    if ($Script:Session.outcome -eq 'Running') { $Script:Session.outcome = $(if ($Script:SavedReports.Count) { 'Completed' } else { 'Ended without a report' }) }
    Add-ToolkitLog -Type 'Event' -Text "Session ended: $($Script:Session.outcome)"
    $log = Get-ActivityLogObject
    foreach ($r in $Script:SavedReports) {
        try {
            $r.Object['activityLog'] = $log
            [System.IO.File]::WriteAllText($r.Path, (ConvertTo-ToolkitJson $r.Object), (New-Object System.Text.UTF8Encoding($false)))
        } catch {}
    }
    Save-SessionLog
    if ($Script:SavedReports.Count) {
        try { Copy-Item -LiteralPath $Script:SessionLogPath -Destination (Join-Path (Split-Path $Script:SavedReports[$Script:SavedReports.Count - 1].Path -Parent) 'Activity log.json') -Force } catch {}
    }
}

# ---------------- Console helpers ----------------
function Wait-BeforeExit {
    Complete-ToolkitSession
    Microsoft.PowerShell.Utility\Write-Host ""
    Microsoft.PowerShell.Utility\Write-Host "  Activity log saved: $($Script:SessionLogPath)" -ForegroundColor DarkGray
    Read-Host "Press Enter to close this window" | Out-Null
}

function Write-Wait {
    param([string]$Text)
    if ($Script:Quiet) { return }
    if ($Text) { Write-Host "`n  $Text" -ForegroundColor Cyan }
    Write-Host "  $($Script:WaitText)" -ForegroundColor Yellow
}

function Read-YesNo {
    param([string]$Question)
    while ($true) {
        $a = ([string](Read-Host "$Question (Y/N)")).Trim().ToLower()
        if ($a -eq 'y' -or $a -eq 'yes') { return $true }
        if ($a -eq 'n' -or $a -eq 'no')  { return $false }
        Write-Host "  Please type Y or N." -ForegroundColor DarkGray
    }
}

function Write-Title {
    param([string]$Text)
    Write-Host ""
    Write-Host ("=" * 70) -ForegroundColor DarkCyan
    Write-Host "  $Text" -ForegroundColor Cyan
    Write-Host ("=" * 70) -ForegroundColor DarkCyan
}

function Write-Step {
    param([ValidateSet('OK','Fix','Warn','Fail','Info')][string]$State, [string]$Text)
    switch ($State) {
        'OK'   { Write-Host "  [OK]   $Text" -ForegroundColor Green }
        'Fix'  { Write-Host "  [FIX]  $Text" -ForegroundColor Cyan }
        'Warn' { Write-Host "  [!]    $Text" -ForegroundColor Yellow }
        'Fail' { Write-Host "  [X]    $Text" -ForegroundColor Red }
        'Info' { Write-Host "  [i]    $Text" -ForegroundColor Gray }
    }
}

function Split-TextLines {
    param([string]$Text, [int]$Width = 62)
    $out = @(); $line = ''
    foreach ($w in ($Text -split '\s+')) {
        if (($line.Length + $w.Length + 1) -gt $Width -and $line) { $out += $line; $line = $w }
        elseif ($line) { $line += " $w" } else { $line = $w }
    }
    if ($line) { $out += $line }
    $out
}

function Write-Highlight {
    <#
      Prints a colored box so important text stands out.
      Danger = red (changes that are hard to undo), Change = yellow (the script will change something),
      Safe = green (nothing will change), Notice = blue (please read).
    #>
    param([ValidateSet('Danger','Change','Safe','Notice')][string]$Level, [string[]]$Lines)
    switch ($Level) {
        'Danger' { $bg = 'DarkRed';    $fg = 'White'; $tag = '!! DANGER' }
        'Change' { $bg = 'DarkYellow'; $fg = 'Black'; $tag = 'CHANGE' }
        'Safe'   { $bg = 'DarkGreen';  $fg = 'White'; $tag = 'SAFE' }
        default  { $bg = 'DarkBlue';   $fg = 'White'; $tag = 'NOTE' }
    }
    $w = 66
    Write-Host ""
    Write-Host ("  " + (" {0,-$($w - 1)}" -f $tag)) -BackgroundColor $bg -ForegroundColor $fg
    foreach ($l in @($Lines)) {
        foreach ($p in (Split-TextLines $l ($w - 4))) { Write-Host ("  " + ("   {0,-$($w - 3)}" -f $p)) -BackgroundColor $bg -ForegroundColor $fg }
    }
    Write-Host ("  " + (" " * $w)) -BackgroundColor $bg
}

function Show-Steps {
    param([string[]]$Steps)
    Write-Title "HOW THIS SCRIPT WORKS"
    $i = 0
    foreach ($s in $Steps) { $i++; Write-Host ("  {0}. {1}" -f $i, $s) }
}

# ---------------- PowerShell environment setup ----------------
function Initialize-Toolkit {
    <#
      Prepares this PC to run the script, even if PowerShell was never used before:
      PowerShell version, security mode, TLS 1.2, execution policy (this window only), proxy,
      NuGet provider, PowerShell Gallery, PowerShellGet, and the required modules (install / update / load).
      Nothing is changed for the whole PC: everything is for the current user or this window only.
    #>
    param([string[]]$Modules = @(), [hashtable]$MinVersions = @{})
    Write-Title "CHECKING POWERSHELL ON THIS PC"
    Write-Step Info "Activity log is ON: what is shown and what you choose is saved on this PC (Desktop\M365 Toolkit Reports\Session logs)."

    $v = $PSVersionTable.PSVersion
    if ($v.Major -lt 5 -or ($v.Major -eq 5 -and $v.Minor -lt 1)) {
        Write-Step Fail "PowerShell $v is too old. Install Windows Management Framework 5.1 or PowerShell 7, then try again."
        return $false
    }
    Write-Step OK "PowerShell $v ($($PSVersionTable.PSEdition))"

    if ($ExecutionContext.SessionState.LanguageMode -ne 'FullLanguage') {
        Write-Step Fail "PowerShell is in '$($ExecutionContext.SessionState.LanguageMode)' mode on this PC (set by your IT policy). Run the script from another PC or ask IT."
        return $false
    }

    if ($PSVersionTable.PSEdition -eq 'Desktop') {
        $rel = 0
        try { $rel = [int](Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full' -ErrorAction Stop).Release } catch {}
        if ($rel -and $rel -lt 461808) { Write-Step Warn ".NET Framework is older than 4.7.2. Install the latest .NET Framework from Microsoft if sign-in fails." }
        else { Write-Step OK ".NET Framework is up to date" }
    }

    try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12; Write-Step OK "TLS 1.2 enabled" }
    catch { Write-Step Warn "Could not enable TLS 1.2: $($_.Exception.Message)" }

    try { Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force -ErrorAction Stop } catch {}
    $eff = Get-ExecutionPolicy
    if ($eff -in 'Restricted','AllSigned') { Write-Step Warn "Execution policy is '$eff' (set by your IT policy). Modules may fail to load." }
    else { Write-Step OK "Execution policy allows scripts in this window ($eff)" }
    try { if ($PSCommandPath) { Unblock-File -Path $PSCommandPath -ErrorAction SilentlyContinue } } catch {}

    try { [System.Net.WebRequest]::DefaultWebProxy.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials } catch {}
    try { $global:MaximumFunctionCount = 32768 } catch {}

    if (-not $Modules.Count) { return $true }

    $todo = @()
    foreach ($m in $Modules) {
        $have = Get-Module -ListAvailable -Name $m | Sort-Object Version -Descending | Select-Object -First 1
        $min  = if ($MinVersions[$m]) { [version]$MinVersions[$m] } else { $null }
        if (-not $have) { $todo += [pscustomobject]@{ Name = $m; Why = 'not installed' } }
        elseif ($min -and $have.Version -lt $min) { $todo += [pscustomobject]@{ Name = $m; Why = "version $($have.Version) is too old (needs $min or newer)" } }
        else { Write-Step OK "Module $m $($have.Version)" }
    }

    if ($todo.Count) {
        Write-Host ""
        foreach ($t in $todo) { Write-Step Warn "Module $($t.Name): $($t.Why)" }
        Write-Host "  These modules are free and official. They install for your Windows account only (no admin rights needed)." -ForegroundColor Gray
        if (-not (Read-YesNo "  Install them now?")) {
            Write-Step Fail "The script cannot run without these modules."
            return $false
        }
        if (-not (Test-ToolkitGallery)) { return $false }
        foreach ($t in $todo) {
            try {
                Write-Step Fix "Installing $($t.Name) (this can take a few minutes)"
                Write-Host "         $($Script:WaitText)" -ForegroundColor Yellow
                $p = @{ Name = $t.Name; Scope = 'CurrentUser'; Force = $true; AllowClobber = $true; Repository = 'PSGallery'; ErrorAction = 'Stop' }
                if ($MinVersions[$t.Name]) { $p['MinimumVersion'] = $MinVersions[$t.Name] }
                Install-Module @p
                Write-Step OK "$($t.Name) installed"
            } catch {
                Write-Step Fail "Could not install $($t.Name): $($_.Exception.Message)"
                Write-Host "  Check the internet connection, then try again. If your company uses a proxy, ask IT to allow www.powershellgallery.com." -ForegroundColor Gray
                return $false
            }
        }
    }

    foreach ($m in $Modules) {
        $have = Get-Module -ListAvailable -Name $m | Sort-Object Version -Descending | Select-Object -First 1
        try {
            if (-not (Get-Module -Name $m | Where-Object { $_.Version -eq $have.Version })) {
                Import-Module -Name $m -RequiredVersion $have.Version -Force -ErrorAction Stop -WarningAction SilentlyContinue
            }
            Write-Step OK "Loaded $m $($have.Version)"
        } catch {
            Write-Step Fail "Could not load $m : $($_.Exception.Message)"
            if ($_.Exception.Message -match 'already loaded|Assembly|could not load file') {
                Write-Host "  Close ALL PowerShell windows, then run the script again in a new window." -ForegroundColor Yellow
            }
            return $false
        }
    }
    return $true
}

function Test-ToolkitGallery {
    Write-Host "         $($Script:WaitText)" -ForegroundColor Yellow
    try {
        $ng = Get-PackageProvider -ListAvailable -Name NuGet -ErrorAction SilentlyContinue | Where-Object { $_.Version -ge [version]'2.8.5.201' }
        if (-not $ng) {
            Write-Step Fix "Installing the NuGet package provider (one time)"
            Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Scope CurrentUser -Force -ForceBootstrap -ErrorAction Stop | Out-Null
        }
        Write-Step OK "NuGet package provider ready"
    } catch {
        Write-Step Fail "Could not install the NuGet provider: $($_.Exception.Message)"
        Write-Host "  Check the internet connection or proxy, then try again." -ForegroundColor Gray
        return $false
    }
    try {
        $repo = Get-PSRepository -Name PSGallery -ErrorAction SilentlyContinue
        if (-not $repo) { Write-Step Fix "Registering the PowerShell Gallery"; Register-PSRepository -Default -ErrorAction Stop; $repo = Get-PSRepository -Name PSGallery }
        if ($repo.InstallationPolicy -ne 'Trusted') { Write-Step Fix "Trusting the PowerShell Gallery (for your account only)"; Set-PSRepository -Name PSGallery -InstallationPolicy Trusted -ErrorAction Stop }
        Write-Step OK "PowerShell Gallery ready"
    } catch { Write-Step Warn "PowerShell Gallery setup: $($_.Exception.Message)" }
    try {
        $pg = Get-Module -ListAvailable -Name PowerShellGet | Sort-Object Version -Descending | Select-Object -First 1
        if ($pg -and $pg.Version -lt [version]'2.2.5') {
            Write-Step Fix "Updating PowerShellGet (the tool that installs modules)"
            Install-Module -Name PowerShellGet -Scope CurrentUser -Force -AllowClobber -Repository PSGallery -ErrorAction Stop -WarningAction SilentlyContinue
            Write-Step OK "PowerShellGet updated (fully active from the next run)"
        }
    } catch { Write-Step Info "PowerShellGet update skipped: $($_.Exception.Message)" }
    return $true
}

# ---------------- Sign-in + Welcome ----------------
function Show-Welcome {
    param([string]$Name, [string]$Account, [string]$Tenant, [string]$Service)
    $n = if ($Name) { $Name } elseif ($Account) { ($Account -split '@')[0] } else { 'there' }
    Write-Host ""
    Write-Host ("  " + ("-" * 60)) -ForegroundColor DarkGreen
    Write-Host "   Welcome, $n!" -ForegroundColor Green
    if ($Account) { Write-Host "   Signed in as : $Account" -ForegroundColor Gray }
    if ($Tenant)  { Write-Host "   Tenant       : $Tenant" -ForegroundColor Gray }
    if ($Service) { Write-Host "   Connected to : $Service" -ForegroundColor Gray }
    Write-Host ("  " + ("-" * 60)) -ForegroundColor DarkGreen
}

function Set-SessionIdentity {
    param([string]$Account, [string]$Tenant, [string]$Service)
    if ($Account -and -not $Script:Session.adminAccount) { $Script:Session.adminAccount = $Account }
    if ($Tenant -and $Tenant -ne 'Unknown tenant' -and -not $Script:Session.tenant) { $Script:Session.tenant = $Tenant }
    Add-ToolkitLog -Type 'Event' -Text "Signed in to $Service as $Account (tenant: $Tenant)"
    Save-SessionLog
}

function Connect-ToolkitGraph {
    param([string[]]$Scopes)
    Write-Host "`nSigning in to Microsoft 365 (Microsoft Graph)... a sign-in window will open." -ForegroundColor Cyan
    Write-Host "$($Script:WaitText)" -ForegroundColor Yellow
    Connect-MgGraph -Scopes (@('User.Read') + $Scopes | Select-Object -Unique) -NoWelcome -ErrorAction Stop
    $me = $null; try { $me = Invoke-Graph "$($Script:G)/me?`$select=displayName,userPrincipalName" } catch {}
    $tenant = Get-TenantName
    $acct = if ($me) { $me['userPrincipalName'] } else { (Get-MgContext).Account }
    Show-Welcome -Name $(if ($me) { $me['displayName'] }) -Account $acct -Tenant $tenant -Service 'Microsoft Graph'
    Set-SessionIdentity -Account $acct -Tenant $tenant -Service 'Microsoft Graph'
    [pscustomobject]@{ Tenant = $tenant; Account = $acct; Name = $(if ($me) { $me['displayName'] } else { '' }) }
}

function Connect-ToolkitExchange {
    param([switch]$Quiet)
    Write-Host "`nSigning in to Exchange Online... a sign-in window will open." -ForegroundColor Cyan
    Write-Host "$($Script:WaitText)" -ForegroundColor Yellow
    Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop
    $acct = ''; $name = ''; $tenant = ''
    try { $ci = Get-ConnectionInformation -ErrorAction Stop | Select-Object -First 1; $acct = $ci.UserPrincipalName } catch {}
    try { if ($acct) { $name = (Get-User -Identity $acct -ErrorAction Stop).DisplayName } } catch {}
    try { $oc = Get-OrganizationConfig -ErrorAction Stop; $tenant = $(if ($oc.DisplayName) { $oc.DisplayName } else { $oc.Name }) } catch {}
    if (-not $Quiet) { Show-Welcome -Name $name -Account $acct -Tenant $tenant -Service 'Exchange Online' }
    else { Write-Step OK "Connected to Exchange Online" }
    Set-SessionIdentity -Account $acct -Tenant $tenant -Service 'Exchange Online'
    [pscustomobject]@{ Tenant = $(if ($tenant) { $tenant } else { 'Unknown tenant' }); Account = $acct; Name = $name }
}

function Show-ConnectError {
    param($Err)
    $msg = $Err.Exception.Message
    Write-Host "`nSign-in failed: $msg" -ForegroundColor Red
    if ($msg -match 'Method not found|Could not load|assembly') { Write-Host "Close ALL PowerShell windows and run the script again in a new window." -ForegroundColor Yellow }
    elseif ($msg -match 'AADSTS65001|consent') { Write-Host "An admin must approve the permissions the first time (Global Administrator), or tick 'Consent on behalf of your organization'." -ForegroundColor Yellow }
    elseif ($msg -match 'cancel') { Write-Host "The sign-in window was closed. Run the script again and complete the sign-in." -ForegroundColor Yellow }
}

# ---------------- Choosing users (one, many, file, group, all) ----------------
function ConvertTo-IdentityList {
    param([string]$Text)
    @(([string]$Text -split '[,;\s]+') | ForEach-Object { $_.Trim().Trim('"').Trim("'") } | Where-Object { $_ -match '^[^@\s]+@[^@\s]+\.[^@\s]+$' } | Select-Object -Unique)
}

function New-UserTemplate {
    if (-not (Test-Path $Script:ReportRoot)) { New-Item -ItemType Directory -Path $Script:ReportRoot -Force | Out-Null }
    $p = Join-Path $Script:ReportRoot 'Users-Template.csv'
    "UserPrincipalName`r`nuser1@contoso.com`r`nuser2@contoso.com`r`n" | Set-Content -LiteralPath $p -Encoding UTF8
    Write-Step OK "Template created: $p"
    Write-Host "  1. Replace the examples with the real email addresses (one per row)." -ForegroundColor Gray
    Write-Host "  2. Keep the first row as it is: UserPrincipalName" -ForegroundColor Gray
    Write-Host "  3. Save the file, then choose option [3] and drag the file into this window." -ForegroundColor Gray
    if (Read-YesNo "  Open the template now?") { Invoke-Item $p }
}

function Import-IdentityFile {
    Write-Host "  Drag the file into this window (or type its full path), then press Enter." -ForegroundColor Gray
    Write-Host "  Supported: .csv, .xlsx, .txt (one email per line)." -ForegroundColor DarkGray
    $p = ([string](Read-Host "  File")).Trim().Trim('"').Trim("'").Trim()
    if (-not $p -or -not (Test-Path -LiteralPath $p)) { Write-Step Fail "File not found: $p"; return @() }
    $ext = [IO.Path]::GetExtension($p).ToLower()
    $rows = @()
    try {
        if ($ext -eq '.xlsx') {
            if (-not (Get-Module -ListAvailable -Name ImportExcel)) { if (-not (Initialize-Toolkit -Modules @('ImportExcel'))) { return @() } }
            Import-Module ImportExcel -ErrorAction Stop
            $rows = @(Import-Excel -Path $p)
        } elseif ($ext -eq '.csv') {
            $rows = @(Import-Csv -LiteralPath $p)
            if ($rows.Count -and @($rows[0].PSObject.Properties).Count -eq 1 -and $rows[0].PSObject.Properties.Name -match ';') { $rows = @(Import-Csv -LiteralPath $p -Delimiter ';') }
        } else {
            $ids = ConvertTo-IdentityList ((Get-Content -LiteralPath $p) -join ',')
            Add-ToolkitLog -Type 'Event' -Text "Read $(@($ids).Count) email address(es) from file: $p"
            return $ids
        }
    } catch { Write-Step Fail "Could not read the file: $($_.Exception.Message)"; return @() }
    if (-not $rows.Count) { Write-Step Fail "The file is empty."; return @() }
    $cols = @($rows[0].PSObject.Properties.Name)
    $col = $cols | Where-Object { $_ -match '^\s*(UserPrincipalName|UPN|Email|E-mail|EmailAddress|Mail|PrimarySmtpAddress|User|Mailbox)\s*$' } | Select-Object -First 1
    if ($col) { Write-Step OK "Using the column: $col" } else { $col = $cols[0]; Write-Step Info "No 'UserPrincipalName' column found. Using the first column: $col" }
    $ids = ConvertTo-IdentityList (($rows | ForEach-Object { $_.$col }) -join ',')
    Add-ToolkitLog -Type 'Event' -Text "Read $(@($ids).Count) email address(es) from file: $p"
    $ids
}

function Get-GroupIdentities {
    param([ValidateSet('Graph','Exchange')][string]$Source)
    $g = ([string](Read-Host "  Enter the group name or email address")).Trim()
    if (-not $g) { return @() }
    Write-Wait "Reading the group members"
    if ($Source -eq 'Exchange') {
        $m = @()
        try { $m = @(Get-DistributionGroupMember -Identity $g -ResultSize Unlimited -ErrorAction Stop) } catch {
            try { $m = @(Get-UnifiedGroupLinks -Identity $g -LinkType Members -ResultSize Unlimited -ErrorAction Stop) } catch { Write-Step Fail "Group '$g' was not found."; return @() }
        }
        return ConvertTo-IdentityList (($m | ForEach-Object { [string]$_.PrimarySmtpAddress }) -join ',')
    }
    $f = [uri]::EscapeDataString("mail eq '$($g -replace "'", "''")' or displayName eq '$($g -replace "'", "''")'")
    $found = @()
    try { $found = @(Invoke-Graph "$($Script:G)/groups?`$filter=$f&`$select=id,displayName,mail" -List) } catch {}
    if (-not $found.Count) { Write-Step Fail "Group '$g' was not found. Type the exact name or email address."; return @() }
    $grp = $found[0]
    if ($found.Count -gt 1) {
        $i = 0; foreach ($x in $found) { $i++; Write-Host ("  [{0}] {1}  {2}" -f $i, $x['displayName'], $x['mail']) }
        $n = 0; [void][int]::TryParse((Read-Host "  More than one group has this name. Choose a number"), [ref]$n)
        if ($n -lt 1 -or $n -gt $found.Count) { return @() }
        $grp = $found[$n - 1]
    }
    $members = @()
    try { $members = @(Invoke-Graph "$($Script:G)/groups/$($grp['id'])/transitiveMembers?`$select=id,userPrincipalName&`$top=999" -List) } catch { Write-Step Fail "Could not read the members: $($_.Exception.Message)"; return @() }
    $ups = @($members | Where-Object { $_['@odata.type'] -eq '#microsoft.graph.user' } | ForEach-Object { $_['userPrincipalName'] })
    Write-Step OK "Group '$($grp['displayName'])': $($ups.Count) user(s), including members of nested groups"
    ConvertTo-IdentityList ($ups -join ',')
}

function Get-AllIdentities {
    param([ValidateSet('Graph','Exchange')][string]$Source)
    if ($Source -eq 'Exchange') {
        Write-Host "  [1] All user mailboxes"
        Write-Host "  [2] All shared mailboxes"
        Write-Host "  [3] User and shared mailboxes"
        Write-Host "  [4] Only mailboxes in one email domain"
        $c = ([string](Read-Host "  Choose")).Trim()
        $types = if ($c -eq '2') { 'SharedMailbox' } elseif ($c -eq '3') { 'UserMailbox','SharedMailbox' } else { 'UserMailbox' }
        $dom = if ($c -eq '4') { ([string](Read-Host "  Domain (example: contoso.com)")).Trim().TrimStart('@') } else { '' }
        Write-Wait "Reading the mailboxes"
        $m = @()
        try { $m = @(Get-EXOMailbox -ResultSize Unlimited -RecipientTypeDetails $types -Properties PrimarySmtpAddress -ErrorAction Stop) }
        catch { try { $m = @(Get-Mailbox -ResultSize Unlimited -RecipientTypeDetails $types -ErrorAction Stop) } catch { Write-Step Fail "Could not read the mailboxes: $($_.Exception.Message)"; return @() } }
        $ids = @($m | ForEach-Object { [string]$_.PrimarySmtpAddress })
        if ($dom) { $ids = @($ids | Where-Object { $_ -like "*@$dom" }) }
        return ConvertTo-IdentityList ($ids -join ',')
    }
    Write-Host "  [1] All active users with a license (recommended)"
    Write-Host "  [2] Only users in one department"
    Write-Host "  [3] Only users in one email domain"
    Write-Host "  [4] All member users (including blocked and unlicensed)"
    $c = ([string](Read-Host "  Choose")).Trim()
    $dep = if ($c -eq '2') { ([string](Read-Host "  Department name (as written in Microsoft 365)")).Trim() } else { '' }
    $dom = if ($c -eq '3') { ([string](Read-Host "  Domain (example: contoso.com)")).Trim().TrimStart('@') } else { '' }
    Write-Wait "Reading the users"
    $u = @()
    try { $u = @(Invoke-Graph "$($Script:G)/users?`$select=userPrincipalName,accountEnabled,department,userType,assignedLicenses&`$top=999" -List) }
    catch { Write-Step Fail "Could not read the users: $($_.Exception.Message)"; return @() }
    $u = @($u | Where-Object { $_['userType'] -ne 'Guest' })
    if ($c -eq '1')  { $u = @($u | Where-Object { $_['accountEnabled'] -and @($_['assignedLicenses']).Count -gt 0 }) }
    if ($dep)        { $u = @($u | Where-Object { [string]$_['department'] -eq $dep }) }
    if ($dom)        { $u = @($u | Where-Object { [string]$_['userPrincipalName'] -like "*@$dom" }) }
    ConvertTo-IdentityList (@($u | ForEach-Object { $_['userPrincipalName'] }) -join ',')
}

function Select-ToolkitUsers {
    <#
      Asks who to check: one, several, a file, a group, or everyone.
      Returns a list of email addresses (empty list = the user chose to quit).
    #>
    param([ValidateSet('Graph','Exchange')][string]$Source, [string]$Noun = 'user', [int]$SecondsEach = 5, [string]$Question = 'WHO DO YOU WANT TO CHECK?')
    while ($true) {
        Write-Title $Question
        Write-Host "  [1] One $Noun"
        Write-Host "  [2] Several ${Noun}s (type the email addresses, separated by commas)"
        Write-Host "  [3] From a file (CSV, Excel, or TXT)"
        Write-Host "  [4] Members of a group or distribution list"
        Write-Host "  [5] All ${Noun}s (you can filter them)"
        Write-Host "  [T] Create a CSV template to fill in" -ForegroundColor DarkGray
        Write-Host "  [Q] Quit" -ForegroundColor DarkGray
        $c = ([string](Read-Host "  Choose")).Trim().ToUpper()
        $list = @(); $valid = $true
        if     ($c -eq '1') { $x = ([string](Read-Host "  Enter the email address")).Trim(); if ($x) { $list = @($x) } }
        elseif ($c -eq '2') { $list = @(ConvertTo-IdentityList (Read-Host "  Enter the email addresses, separated by commas")) }
        elseif ($c -eq '3') { $list = @(Import-IdentityFile) }
        elseif ($c -eq '4') { $list = @(Get-GroupIdentities -Source $Source) }
        elseif ($c -eq '5') { $list = @(Get-AllIdentities -Source $Source) }
        elseif ($c -eq 'T') { New-UserTemplate; $valid = $false }
        elseif ($c -eq 'Q') { Add-ToolkitLog -Type 'Event' -Text 'User chose to quit at the selection menu'; return @() }
        else { Write-Host "  Please type 1, 2, 3, 4, 5, T, or Q." -ForegroundColor DarkGray; $valid = $false }
        if (-not $valid) { continue }

        $list = @($list | Where-Object { $_ } | Select-Object -Unique)
        if (-not $list.Count) { Write-Step Warn "No valid email addresses were found. Please try again."; continue }
        if ($list.Count -eq 1) { Add-ToolkitLog -Type 'Event' -Text "Selected 1 ${Noun}: $($list[0])"; return $list }

        Write-Host ""
        Write-Step OK "$($list.Count) ${Noun}s selected"
        $list | Select-Object -First 10 | ForEach-Object { Write-Host "         - $_" -ForegroundColor Gray }
        if ($list.Count -gt 10) { Write-Host "         ... and $($list.Count - 10) more" -ForegroundColor DarkGray }
        $mins = [math]::Ceiling(($list.Count * $SecondsEach) / 60)
        if ($list.Count -ge 20) { Write-Highlight Notice @("This will process $($list.Count) ${Noun}s and can take about $mins minute(s).", "Keep this window open until it finishes.") }
        if (Read-YesNo "  Continue with these $($list.Count) ${Noun}s?") {
            Add-ToolkitLog -Type 'Event' -Text "Selected $($list.Count) ${Noun}s: $(($list | Select-Object -First 500) -join ', ')"
            return $list
        }
    }
}

function Write-BatchLine {
    param([int]$Index, [int]$Total, [string]$Name, $Result)
    $w = ([string]$Total).Length
    $prefix = "  [{0}/{1}] " -f ([string]$Index).PadLeft($w), $Total
    if (-not $Result.Ok) { Write-Host ($prefix + "$Name  ->  NOT CHECKED: $($Result.Error)") -ForegroundColor Red; return }
    $c = @($Result.Findings | Where-Object { $_.Level -eq 'Critical' }).Count
    $wn = @($Result.Findings | Where-Object { $_.Level -eq 'Warning' }).Count
    if ($c) { Write-Host ($prefix + "$Name  ->  Critical: $c, Warning: $wn") -ForegroundColor Red }
    elseif ($wn) { Write-Host ($prefix + "$Name  ->  Warning: $wn") -ForegroundColor Yellow }
    else { Write-Host ($prefix + "$Name  ->  Healthy") -ForegroundColor Green }
}

function Get-WorstLevel {
    param($Findings)
    $f = @($Findings)
    if ($f | Where-Object { $_.Level -eq 'Critical' }) { return 'Critical' }
    if ($f | Where-Object { $_.Level -eq 'Warning' })  { return 'Warning' }
    return 'Healthy'
}

# ---------------- Formatting helpers ----------------
function ConvertTo-PlainText {
    param($Value)
    if ($null -eq $Value) { return '' }
    if ($Value -is [bool]) { if ($Value) { return 'Yes' } else { return 'No' } }
    if ($Value -is [datetime]) { return $Value.ToString('yyyy-MM-dd HH:mm', $Script:Inv) }
    if ($Value -is [System.DateTimeOffset]) { return $Value.LocalDateTime.ToString('yyyy-MM-dd HH:mm', $Script:Inv) }
    if ($Value -is [string]) { return $Value }
    if ($Value -is [System.Collections.IDictionary]) { return (@($Value.Keys | ForEach-Object { "$_=$(ConvertTo-PlainText $Value[$_])" }) -join '; ') }
    if ($Value -is [System.Collections.IEnumerable]) { return (@($Value) | ForEach-Object { ConvertTo-PlainText $_ }) -join '; ' }
    return [string]$Value
}

function ConvertTo-HtmlSafe { param($Value) [System.Net.WebUtility]::HtmlEncode((ConvertTo-PlainText $Value)) }

function Format-Date {
    param($Value)
    if (-not $Value) { return '' }
    try { return ([datetime]$Value).ToLocalTime().ToString('yyyy-MM-dd HH:mm', $Script:Inv) } catch { return [string]$Value }
}

function Format-Size {
    param($Bytes)
    if ($null -eq $Bytes -or [string]$Bytes -eq '') { return '' }
    $b = [double]$Bytes
    if ($b -ge 1TB) { return [string]::Format($Script:Inv, '{0:N2} TB', $b / 1TB) }
    if ($b -ge 1GB) { return [string]::Format($Script:Inv, '{0:N2} GB', $b / 1GB) }
    if ($b -ge 1MB) { return [string]::Format($Script:Inv, '{0:N1} MB', $b / 1MB) }
    if ($b -ge 1KB) { return [string]::Format($Script:Inv, '{0:N0} KB', $b / 1KB) }
    return [string]::Format($Script:Inv, '{0:N0} bytes', $b)
}

function Get-FreeBytes {
    param($Total, $Used)
    $f = [double]$Total - [double]$Used
    if ($f -lt 0) { return [double]0 }
    return $f
}

function Format-Percent { param([double]$Value) ([math]::Round($Value, 1)).ToString($Script:Inv) + '%' }

function Get-PercentValue {
    param($Text)
    $t = ([string]$Text) -replace '[^\d\.]', ''
    $v = 0.0
    if ($t -and [double]::TryParse($t, [Globalization.NumberStyles]::Float, $Script:Inv, [ref]$v)) { return $v }
    return $null
}

function Get-Bytes {
    param($Value)
    $s = [string]$Value
    if ($s -match '\(([\d,\.\s]+)\s*bytes\)') { return [double]($Matches[1] -replace '[^\d]', '') }
    return $null
}

function Get-SizeText { param($Value) if ($null -eq $Value) { return '' }; return ([string]$Value -replace '\s*\(.*\)', '') }

function New-UsageRow {
    param([string]$Name, $Used, $Total)
    $pct = $null
    if ($Total -and $null -ne $Used -and [double]$Total -gt 0) { $pct = ([double]$Used / [double]$Total) * 100 }
    [pscustomobject][ordered]@{
        'Storage' = $Name
        'Used'    = $(if ($null -ne $Used) { Format-Size $Used } else { 'Could not read' })
        'Free'    = $(if ($Total -and $null -ne $Used) { Format-Size (Get-FreeBytes $Total $Used) } else { '' })
        'Total'   = $(if ($Total) { Format-Size $Total } else { 'Unlimited / unknown' })
        'Used %'  = $(if ($null -ne $pct) { Format-Percent $pct } else { '' })
    }
}

function Show-KeyValue {
    param($Data)
    $p = Get-SectionPairs $Data
    foreach ($k in $p.Keys) { Write-Host ("  {0,-36} {1}" -f $k, $p[$k]) }
}

function Show-Usage {
    param($Rows)
    foreach ($r in @($Rows)) {
        $pct = Get-PercentValue $r.'Used %'
        $w = 24
        if ($null -ne $pct) {
            $c100 = $pct; if ($c100 -gt 100) { $c100 = 100 }; if ($c100 -lt 0) { $c100 = 0 }
            $f = [int][math]::Round(($c100 / 100) * $w)
            $bar = '[' + ('#' * $f) + ('-' * ($w - $f)) + ']'
            $c = if ($pct -ge 90) { 'Red' } elseif ($pct -ge 75) { 'Yellow' } else { 'Green' }
        } else { $bar = '[' + (' ' * $w) + ']'; $c = 'Gray' }
        Write-Host ("  {0,-34} " -f $r.Storage) -NoNewline
        Write-Host $bar -ForegroundColor $c -NoNewline
        Write-Host (" {0,6}  Used {1} | Free {2} | Total {3}" -f $r.'Used %', $r.Used, $r.Free, $r.Total)
    }
}

function New-Finding {
    param([ValidateSet('Critical','Warning','Healthy','Info')][string]$Level, [string]$Text)
    [pscustomobject]@{ Level = $Level; Text = $Text }
}

function Show-Findings {
    param($Findings)
    Write-Title "FINDINGS"
    if (-not $Findings) { Write-Host "  No findings."; return }
    foreach ($f in $Findings) {
        switch ($f.Level) {
            'Critical' { Write-Host "  [X]  $($f.Text) " -BackgroundColor DarkRed -ForegroundColor White }
            'Warning'  { Write-Host "  [!]  $($f.Text)" -ForegroundColor Yellow }
            'Healthy'  { Write-Host "  [OK] $($f.Text)" -ForegroundColor Green }
            default    { Write-Host "  [i]  $($f.Text)" -ForegroundColor Gray }
        }
    }
}

# ---------------- Microsoft Graph helper ----------------
function Invoke-Graph {
    param([string]$Uri, [switch]$List, [int]$MaxItems = 0, [hashtable]$Headers)
    $p = @{ Method = 'GET'; Uri = $Uri; OutputType = 'Hashtable'; ErrorAction = 'Stop' }
    if ($Headers) { $p['Headers'] = $Headers }
    $r = Invoke-MgGraphRequest @p
    if (-not $List) { return $r }
    $items = New-Object System.Collections.ArrayList
    while ($true) {
        if ($r['value']) { foreach ($v in $r['value']) { [void]$items.Add($v) } }
        if ($MaxItems -gt 0 -and $items.Count -ge $MaxItems) { break }
        $next = $r['@odata.nextLink']
        if (-not $next) { break }
        $p['Uri'] = $next
        $r = Invoke-MgGraphRequest @p
    }
    return $items.ToArray()
}

function Get-TenantName {
    try { $o = Invoke-Graph "$($Script:G)/organization?`$select=displayName" -List | Select-Object -First 1; if ($o['displayName']) { return $o['displayName'] } } catch {}
    return 'Unknown tenant'
}

# ---------------- Report sections ----------------
function New-ReportSection {
    param([string]$Title, [ValidateSet('KeyValue','Table','Text','Usage')][string]$Type, $Data, [string]$Note)
    [pscustomobject]@{ Title = $Title; Type = $Type; Data = $Data; Note = $Note }
}

function Get-SectionPairs {
    param($Data)
    $h = [ordered]@{}
    if ($null -eq $Data) { return $h }
    if ($Data -is [System.Collections.IDictionary]) { foreach ($k in $Data.Keys) { $h[[string]$k] = ConvertTo-PlainText $Data[$k] } }
    else { foreach ($p in $Data.PSObject.Properties) { $h[$p.Name] = ConvertTo-PlainText $p.Value } }
    return $h
}

function Get-SectionRows {
    param($Data)
    foreach ($o in @($Data)) {
        if ($null -eq $o) { continue }
        $h = [ordered]@{}
        if ($o -is [System.Collections.IDictionary]) { foreach ($k in $o.Keys) { $h[[string]$k] = ConvertTo-PlainText $o[$k] } }
        else { foreach ($p in $o.PSObject.Properties) { $h[$p.Name] = ConvertTo-PlainText $p.Value } }
        [pscustomobject]$h
    }
}

function Get-StatusStyle {
    param([string]$Level)
    switch ($Level) {
        'Critical' { return 'background:#FDECEA;color:#B71C1C;font-weight:bold;' }
        'Warning'  { return 'background:#FFF4E0;color:#9A5B00;font-weight:bold;' }
        'Healthy'  { return 'background:#E8F5E9;color:#1B5E20;font-weight:bold;' }
        'Info'     { return 'background:#ECEFF1;color:#37474F;font-weight:bold;' }
        default    { return '' }
    }
}

function Get-BarHtml {
    param($Percent)
    if ($null -eq $Percent) { return '' }
    $d = [double]$Percent; if ($d -gt 100) { $d = 100 }; if ($d -lt 0) { $d = 0 }
    $p = [int][math]::Round($d)
    $color = if ($p -ge 90) { '#DC2626' } elseif ($p -ge 75) { '#D97706' } else { '#16A34A' }
    $cell = 'height:9pt;border:none;padding:0;font-size:1pt;'
    if ($p -le 0)   { return "<table class='bar' style='width:100%;border-collapse:collapse'><tr><td style='background:#E5E7EB;$cell'>&nbsp;</td></tr></table>" }
    if ($p -ge 100) { return "<table class='bar' style='width:100%;border-collapse:collapse'><tr><td style='background:$color;$cell'>&nbsp;</td></tr></table>" }
    "<table class='bar' style='width:100%;border-collapse:collapse'><tr><td style='width:$p%;background:$color;$cell'>&nbsp;</td><td style='width:$(100 - $p)%;background:#E5E7EB;$cell'>&nbsp;</td></tr></table>"
}

function New-ReportBody {
    param($Findings, $Sections, [int]$MaxHtmlRows = 2000)
    $sb = New-Object System.Text.StringBuilder
    $f = @($Findings)
    $counts = @(
        @('Critical', @($f | Where-Object { $_.Level -eq 'Critical' }).Count),
        @('Warning',  @($f | Where-Object { $_.Level -eq 'Warning' }).Count),
        @('Healthy',  @($f | Where-Object { $_.Level -eq 'Healthy' }).Count),
        @('Info',     @($f | Where-Object { $_.Level -eq 'Info' }).Count))
    [void]$sb.Append("<table class='score'><tr>")
    foreach ($x in $counts) { [void]$sb.Append("<td class='num' style='$(Get-StatusStyle $x[0])'>$($x[1])<br><span style='font-size:9pt'>$($x[0])</span></td>") }
    [void]$sb.Append("</tr></table>")

    if ($f.Count) {
        [void]$sb.Append("<h2>Findings</h2><div class='tw'><table><tr><th style='width:13%'>Status</th><th>Finding</th></tr>")
        foreach ($x in $f) { [void]$sb.Append("<tr><td style='$(Get-StatusStyle $x.Level)'>$($x.Level)</td><td>$(ConvertTo-HtmlSafe $x.Text)</td></tr>") }
        [void]$sb.Append("</table></div>")
    }

    foreach ($s in @($Sections)) {
        [void]$sb.Append("<h2>$(ConvertTo-HtmlSafe $s.Title)</h2>")
        if ($s.Type -eq 'Text') { [void]$sb.Append("<p>$(ConvertTo-HtmlSafe $s.Data)</p>") }
        elseif ($s.Type -eq 'KeyValue') {
            $p = Get-SectionPairs $s.Data
            [void]$sb.Append("<div class='tw'><table>")
            foreach ($k in $p.Keys) { [void]$sb.Append("<tr><td class='key'>$(ConvertTo-HtmlSafe $k)</td><td>$(ConvertTo-HtmlSafe $p[$k])</td></tr>") }
            [void]$sb.Append("</table></div>")
        }
        else {
            $rows = @(Get-SectionRows $s.Data)
            if ($rows.Count -eq 0) { [void]$sb.Append("<p class='note'>No items found.</p>") }
            else {
                $cols = @($rows[0].PSObject.Properties.Name)
                $isUsage = $s.Type -eq 'Usage'
                [void]$sb.Append("<div class='tw'><table><tr>")
                foreach ($c in $cols) {
                    [void]$sb.Append("<th>$(ConvertTo-HtmlSafe $c)</th>")
                    if ($isUsage -and $c -eq 'Storage') { [void]$sb.Append("<th style='width:26%'>Usage</th>") }
                }
                [void]$sb.Append("</tr>")
                $n = 0
                foreach ($r in $rows) {
                    $n++; if ($n -gt $MaxHtmlRows) { break }
                    [void]$sb.Append("<tr>")
                    foreach ($c in $cols) {
                        $v = $r.$c
                        $style = if ($c -eq 'Status') { Get-StatusStyle ([string]$v) } else { '' }
                        [void]$sb.Append("<td style='$style'>$(ConvertTo-HtmlSafe $v)</td>")
                        if ($isUsage -and $c -eq 'Storage') { [void]$sb.Append("<td>$(Get-BarHtml (Get-PercentValue $r.'Used %'))</td>") }
                    }
                    [void]$sb.Append("</tr>")
                }
                [void]$sb.Append("</table></div>")
                if ($rows.Count -gt $MaxHtmlRows) { [void]$sb.Append("<p class='note'>Showing the first $MaxHtmlRows of $($rows.Count) rows. All rows are in the Excel and JSON files.</p>") }
            }
        }
        if ($s.Note) { [void]$sb.Append("<p class='note'>$(ConvertTo-HtmlSafe $s.Note)</p>") }
    }
    $sb.ToString()
}

# ---------------- JSON data ----------------
function New-ReportObject {
    param($Meta, $Findings, $Sections)
    $data = [ordered]@{}
    foreach ($s in @($Sections)) {
        if ($s.Type -eq 'KeyValue') { $data[$s.Title] = Get-SectionPairs $s.Data }
        elseif ($s.Type -eq 'Text') { $data[$s.Title] = ConvertTo-PlainText $s.Data }
        else { $data[$s.Title] = @(Get-SectionRows $s.Data) }
    }
    [ordered]@{
        report      = $Meta.Title
        tenant      = $Meta.Tenant
        subject     = $Meta.Subject
        generated   = $Meta.Generated
        generatedBy = "M365 Support Toolkit v$($Meta.Version)"
        findings    = @(@($Findings) | ForEach-Object { [ordered]@{ level = $_.Level; finding = $_.Text } })
        data        = $data
        activityLog = (Get-ActivityLogObject)
    }
}

function New-ReportJson {
    param($Meta, $Findings, $Sections)
    ConvertTo-ToolkitJson (New-ReportObject -Meta $Meta -Findings $Findings -Sections $Sections)
}

# ---------------- Report files ----------------
$Script:LogoSvg = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64" width="36" height="36"><defs><linearGradient id="kwg" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#E60000"/><stop offset="1" stop-color="#FF7A59"/></linearGradient></defs><rect width="64" height="64" rx="16" fill="url(#kwg)"/><path d="M15 21l12 11-12 11" fill="none" stroke="#fff" stroke-width="5.5" stroke-linecap="round" stroke-linejoin="round"/><rect x="30" y="39" width="17" height="5.5" rx="2.75" fill="#fff"/><circle cx="47" cy="19" r="9.5" fill="#fff"/><path d="M42.6 19.3l3.2 3.1 5.6-6" fill="none" stroke="#16A34A" stroke-width="3" stroke-linecap="round" stroke-linejoin="round"/></svg>'

function New-ViewerHtml {
    param($Meta, $Body, [string]$Json)
    $css = @'
*{box-sizing:border-box}body{margin:0;background:#F6F7FB;color:#0F172A;font-family:"Segoe UI",Arial,sans-serif;font-size:14px;line-height:1.55}
.wrap{max-width:1250px;margin:0 auto;padding:26px 22px 40px}
.top{display:flex;justify-content:space-between;align-items:center;gap:14px;flex-wrap:wrap;margin-bottom:18px}
.brand{display:flex;align-items:center;gap:10px;font-weight:700;font-size:16px}
.actions{display:flex;gap:10px;flex-wrap:wrap}
.btn{border:1px solid #E3E7EF;background:#fff;color:#0F172A;padding:10px 16px;border-radius:10px;font-weight:600;font-size:14px;cursor:pointer}
.btn:focus-visible{outline:2px solid #E60000;outline-offset:2px}
.btn.primary{background:#E60000;border-color:#E60000;color:#fff}
.btn.ok{background:#16A34A;border-color:#16A34A;color:#fff}
h1{font-size:28px;margin:6px 0 4px;letter-spacing:-.4px}
.meta{color:#5B6478;margin:0 0 16px}
h2{font-size:17px;margin:26px 0 10px;padding-bottom:6px;border-bottom:2px solid #E60000;display:inline-block}
.tw{overflow-x:auto;background:#fff;border:1px solid #E3E7EF;border-radius:12px}
table{border-collapse:collapse;width:100%}
th{background:#1F2937;color:#fff;text-align:start;padding:9px 11px;font-size:13px;white-space:nowrap}
td{padding:8px 11px;border-top:1px solid #EEF1F6;vertical-align:top;font-size:13px}
td.key{background:#F8FAFC;font-weight:600;width:34%}
table.score{margin:6px 0 4px;border-collapse:separate;border-spacing:10px 0;margin-inline:-10px}
table.score td{border:none;border-radius:12px}
td.num{font-size:26px;text-align:center;padding:12px}
table.bar td{border:none!important;border-radius:0}
.note{color:#5B6478;font-size:12.5px;font-style:italic;margin:6px 0 0}
details{background:#fff;border:1px solid #E3E7EF;border-radius:12px;padding:12px 14px}
summary{cursor:pointer;font-weight:600}
pre{white-space:pre-wrap;word-break:break-word;font-family:Consolas,monospace;font-size:12px;background:#0D1117;color:#C9D1D9;padding:14px;border-radius:10px;max-height:420px;overflow:auto}
.offscreen{position:absolute;left:-9999px;top:0;width:10px;height:10px}
footer{margin-top:34px;color:#94A3B8;font-size:12.5px;text-align:center}
footer b{color:#0F172A}
@media print{.actions,details,#jsonData{display:none!important}body{background:#fff}.tw{border:none}}
'@
    $js = @'
(function(){var b=document.getElementById('copyJson'),t=document.getElementById('jsonData');
function done(){b.textContent='Copied \u2713';b.classList.add('ok');setTimeout(function(){b.textContent='Copy JSON';b.classList.remove('ok')},2200)}
function fb(){try{t.select();document.execCommand('copy');done()}catch(e){alert('Open "Raw data (JSON)" below and copy the text manually.')}}
b.addEventListener('click',function(){var v=t.value;if(navigator.clipboard&&window.isSecureContext){navigator.clipboard.writeText(v).then(done,fb)}else{fb()}});
document.getElementById('printBtn').addEventListener('click',function(){window.print()});})();
'@
    $j = [System.Net.WebUtility]::HtmlEncode($Json)
    $title = ConvertTo-HtmlSafe $Meta.Title
    @"
<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><title>$title - $(ConvertTo-HtmlSafe $Meta.Subject)</title><style>$css</style></head><body><div class="wrap">
<div class="top"><div class="brand">$($Script:LogoSvg)<span>M365 Support Toolkit</span></div>
<div class="actions"><button id="copyJson" class="btn primary" type="button">Copy JSON</button><button id="printBtn" class="btn" type="button">Print / Save as PDF</button></div></div>
<h1>$title</h1>
<p class="meta"><b>$(ConvertTo-HtmlSafe $Meta.Subject)</b> &nbsp;&middot;&nbsp; Tenant: $(ConvertTo-HtmlSafe $Meta.Tenant) &nbsp;&middot;&nbsp; Generated: $(ConvertTo-HtmlSafe $Meta.Generated)</p>
$Body
<h2>Raw data (JSON)</h2>
<details><summary>Show the JSON data</summary><pre>$j</pre></details>
<textarea id="jsonData" class="offscreen" readonly aria-hidden="true">$j</textarea>
<footer>Generated by M365 Support Toolkit v$($Meta.Version) &nbsp;&middot;&nbsp; Designed by <b>Khaled Wefky</b></footer>
</div><script>$js</script></body></html>
"@
}

function New-WordHtml {
    param($Meta, $Body, [string]$Json)
    $css = @'
body{font-family:'Segoe UI',Calibri,Arial,sans-serif;font-size:10pt;color:#1F2937;}
h1{font-size:22pt;color:#E60000;margin:0 0 2pt 0;}
h2{font-size:13pt;color:#111827;border-bottom:2pt solid #E60000;padding-bottom:3pt;margin:16pt 0 6pt 0;}
p.meta{color:#6B7280;font-size:9.5pt;margin:0 0 10pt 0;}
table{border-collapse:collapse;width:100%;margin-bottom:6pt;}
th{background:#1F2937;color:#FFFFFF;text-align:left;padding:4pt 6pt;font-size:9pt;border:1pt solid #1F2937;}
td{padding:4pt 6pt;border:1pt solid #D1D5DB;font-size:9pt;vertical-align:top;}
td.key{background:#F3F4F6;font-weight:bold;width:32%;}
td.num{font-size:18pt;font-weight:bold;text-align:center;}
p.note{color:#6B7280;font-size:8.5pt;font-style:italic;}
pre{font-family:Consolas,'Courier New',monospace;font-size:7.5pt;background:#F3F4F6;border:1pt solid #D1D5DB;padding:6pt;white-space:pre-wrap;}
p.footer{color:#9CA3AF;font-size:8.5pt;margin-top:20pt;border-top:1pt solid #E5E7EB;padding-top:6pt;}
'@
    $j = [System.Net.WebUtility]::HtmlEncode($Json)
    @"
<html><head><meta charset="utf-8"><title>$(ConvertTo-HtmlSafe $Meta.Title)</title><style>$css</style></head><body>
<h1>$(ConvertTo-HtmlSafe $Meta.Title)</h1>
<p class="meta"><b>$(ConvertTo-HtmlSafe $Meta.Subject)</b> | Tenant: $(ConvertTo-HtmlSafe $Meta.Tenant) | Generated: $(ConvertTo-HtmlSafe $Meta.Generated)</p>
$Body
<h2>Raw data (JSON)</h2>
<p class="note">The same data in JSON format. It is also saved as a .json file in the same folder (with the full activity log).</p>
<pre>$j</pre>
<p class="footer">Generated by M365 Support Toolkit v$($Meta.Version) | Designed by Khaled Wefky</p>
</body></html>
"@
}

function Export-WordDocument {
    param([string]$Html, [string]$DocxPath, [switch]$Landscape)
    $tmp = [System.IO.Path]::ChangeExtension($DocxPath, 'word.html')
    [System.IO.File]::WriteAllText($tmp, $Html, (New-Object System.Text.UTF8Encoding($true)))
    $word = $null
    try {
        Write-Wait "Creating the Word document"
        $word = New-Object -ComObject Word.Application -ErrorAction Stop
        $word.Visible = $false
        $word.DisplayAlerts = 0
        $doc = $word.Documents.Open($tmp, $false, $true)
        try { $doc.ActiveWindow.View.Type = 3 } catch {}
        if ($Landscape) { $doc.PageSetup.Orientation = 1 }
        $doc.PageSetup.TopMargin = 40; $doc.PageSetup.BottomMargin = 40
        $doc.PageSetup.LeftMargin = 40; $doc.PageSetup.RightMargin = 40
        $doc.SaveAs2($DocxPath, 16)
        $doc.Close($false)
        return $true
    } catch {
        if (-not $Script:Quiet) { Write-Host "  Microsoft Word is not installed, so no .docx was created. The web report has everything." -ForegroundColor Yellow }
        return $false
    } finally {
        if ($word) {
            try { $word.Quit() } catch {}
            try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) } catch {}
        }
        Remove-Item $tmp -Force -ErrorAction SilentlyContinue
    }
}

function Get-SheetName {
    param([string]$Name, [hashtable]$Used)
    $n = ($Name -replace '[\[\]\:\*\?\/\\]', ' ').Trim()
    if ($n.Length -gt 28) { $n = $n.Substring(0, 28).Trim() }
    $base = $n; $i = 2
    while ($Used.ContainsKey($n.ToLower())) { $n = "$base $i"; $i++ }
    $Used[$n.ToLower()] = $true
    $n
}

function Get-SheetRows {
    param($Section)
    if ($Section.Type -eq 'KeyValue') { $p = Get-SectionPairs $Section.Data; foreach ($k in $p.Keys) { [pscustomobject][ordered]@{ 'Field' = $k; 'Value' = $p[$k] } } }
    elseif ($Section.Type -eq 'Text') { [pscustomobject]@{ 'Text' = (ConvertTo-PlainText $Section.Data) } }
    else { Get-SectionRows $Section.Data }
}

function Export-ExcelFromSections {
    param([string]$Path, $Meta, $Findings, $Sections)
    if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
        Write-Host "  Excel reports use the free 'ImportExcel' module (Excel itself is not required)." -ForegroundColor Cyan
        if (-not (Initialize-Toolkit -Modules @('ImportExcel'))) { return $false }
    }
    try {
        Write-Wait "Creating the Excel workbook"
        Import-Module ImportExcel -ErrorAction Stop
        $ct = @(
            New-ConditionalText -Text 'Critical' -ConditionalTextColor DarkRed       -BackgroundColor MistyRose
            New-ConditionalText -Text 'Warning'  -ConditionalTextColor DarkGoldenrod -BackgroundColor LemonChiffon
            New-ConditionalText -Text 'Healthy'  -ConditionalTextColor DarkGreen     -BackgroundColor Honeydew
        )
        $used = @{}
        $sheets = [ordered]@{}
        $sheets[(Get-SheetName 'Findings' $used)] = @(@($Findings) | ForEach-Object { [pscustomobject][ordered]@{ 'Status' = $_.Level; 'Finding' = $_.Text } })
        foreach ($s in @($Sections)) { $sheets[(Get-SheetName $s.Title $used)] = @(Get-SheetRows $s) }
        $i = 0
        foreach ($name in $sheets.Keys) {
            $i++
            $data = @($sheets[$name])
            if ($data.Count -eq 0) { $data = @([pscustomobject]@{ 'Result' = 'No items found' }) }
            $data | Export-Excel -Path $Path -WorksheetName $name -TableName ("T$i") -TableStyle Medium2 -AutoSize -FreezeTopRow -ConditionalText $ct
        }
        [pscustomobject][ordered]@{
            'Report' = $Meta.Title; 'Subject' = $Meta.Subject; 'Tenant' = $Meta.Tenant; 'Generated' = $Meta.Generated
            'Generated by' = "M365 Support Toolkit v$($Meta.Version) - Designed by Khaled Wefky"
        } | Export-Excel -Path $Path -WorksheetName 'About' -AutoSize
        return $true
    } catch {
        Write-Host "  Excel export failed: $($_.Exception.Message)" -ForegroundColor Yellow
        return $false
    }
}

function Copy-ToClipboard {
    param([string]$Text)
    try { Set-Clipboard -Value $Text -ErrorAction Stop; return $true } catch {}
    try { $Text | clip.exe; return $true } catch { return $false }
}

function Get-SafeName {
    param([string]$Text, [int]$Max = 60)
    $s = ($Text -replace '[\\/:*?"<>|\s]', '_')
    if ($s.Length -gt $Max) { $s = $s.Substring(0, $Max) }
    $s
}

function New-ReportFolder {
    param([string]$Tool, [string]$Subject)
    $base = "{0}_{1}_{2}" -f $Tool, (Get-SafeName $Subject), (Get-Date -Format 'yyyy-MM-dd_HHmmss')
    $folder = Join-Path $Script:ReportRoot $base
    New-Item -ItemType Directory -Path $folder -Force | Out-Null
    $folder
}

function Save-ToolkitReport {
    <#
      Always saves: Word or Excel report + web report (with a Copy JSON button) + .json data file.
      The .json file also contains the activity log (activityLog) and is updated again when the script ends.
      -Folder : save inside an existing folder.  -NoMenu : save quietly without the Open/Copy menu.
    #>
    param([string]$Tool, [string]$Title, [string]$Subject, [string]$Tenant, $Findings, $Sections,
          [ValidateSet('Word','Excel')][string]$Format, [switch]$Landscape, [string]$Folder, [switch]$NoMenu)
    if (-not $NoMenu) { Write-Title "SAVING THE REPORT"; Write-Host "  $($Script:WaitText)" -ForegroundColor Yellow }
    if ($Folder) { if (-not (Test-Path $Folder)) { New-Item -ItemType Directory -Path $Folder -Force | Out-Null } }
    else { $Folder = New-ReportFolder -Tool $Tool -Subject $Subject }
    $base = "{0}_{1}" -f $Tool, (Get-SafeName $Subject)

    $meta = [pscustomobject]@{ Tool = $Tool; Title = $Title; Subject = $Subject; Tenant = $Tenant; Generated = (Get-Date).ToString('yyyy-MM-dd HH:mm', $Script:Inv); Version = $Script:ToolkitVersion }

    $jsonPath = Join-Path $Folder "$base.json"
    [void]$Script:SavedReports.Add([pscustomobject]@{ Path = $jsonPath; Object = $null })
    Add-ToolkitLog -Type 'Event' -Text "Report saved: $jsonPath"
    $obj = New-ReportObject -Meta $meta -Findings $Findings -Sections $Sections
    $Script:SavedReports[$Script:SavedReports.Count - 1].Object = $obj
    $json = ConvertTo-ToolkitJson $obj
    [System.IO.File]::WriteAllText($jsonPath, $json, (New-Object System.Text.UTF8Encoding($false)))

    $body = New-ReportBody -Findings $Findings -Sections $Sections
    $viewPath = Join-Path $Folder "$base.html"
    [System.IO.File]::WriteAllText($viewPath, (New-ViewerHtml -Meta $meta -Body $body -Json $json), (New-Object System.Text.UTF8Encoding($true)))

    $main = $viewPath
    if ($Format -eq 'Word') {
        $docx = Join-Path $Folder "$base.docx"
        if (Export-WordDocument -Html (New-WordHtml -Meta $meta -Body $body -Json $json) -DocxPath $docx -Landscape:$Landscape) { $main = $docx }
    } else {
        $xlsx = Join-Path $Folder "$base.xlsx"
        if (Export-ExcelFromSections -Path $xlsx -Meta $meta -Findings $Findings -Sections $Sections) { $main = $xlsx }
        else {
            Write-Host "  Saving CSV files instead (they open in Excel)." -ForegroundColor Yellow
            foreach ($s in @($Sections)) {
                $n = ($s.Title -replace '[^A-Za-z0-9]+', '_')
                @(Get-SheetRows $s) | Export-Csv -Path (Join-Path $Folder "$n.csv") -NoTypeInformation -Encoding UTF8
            }
        }
    }
    Save-SessionLog
    if ($NoMenu) { return $main }

    Write-Host ""
    Write-Host "  Report saved in:" -ForegroundColor Green
    Write-Host "  $Folder" -ForegroundColor Green
    Write-Host "    - $(Split-Path $main -Leaf)"
    if ($main -ne $viewPath) { Write-Host "    - $(Split-Path $viewPath -Leaf)   (web view with a 'Copy JSON' button)" }
    Write-Host "    - $(Split-Path $jsonPath -Leaf)   (raw data in JSON format + activity log)"
    Write-Host "    - Activity log.json   (what was shown and chosen - saved when the script closes)"
    if (Test-Path (Join-Path $Folder 'Per-user reports')) { Write-Host "    - Per-user reports\   (one Word report for each one)" }
    Write-Host "  Send this folder to your support team if you need help." -ForegroundColor DarkGray

    while ($true) {
        Write-Host ""
        Write-Host "  [O] Open report   [W] Open web view   [F] Open folder   [J] Copy JSON   [Enter] Continue" -ForegroundColor Cyan
        $k = ([string](Read-Host "  Choose")).Trim().ToUpper()
        if     ($k -eq 'O') { Invoke-Item $main }
        elseif ($k -eq 'W') { Invoke-Item $viewPath }
        elseif ($k -eq 'F') { Invoke-Item $Folder }
        elseif ($k -eq 'J') { if (Copy-ToClipboard $json) { Write-Host "  JSON copied to the clipboard." -ForegroundColor Green } else { Write-Host "  Could not copy. Open the .json file instead." -ForegroundColor Yellow } }
        elseif ($k -eq '')  { return $main }
        else { Write-Host "  Please type O, W, F, J, or just press Enter." -ForegroundColor DarkGray }
    }
}

# ---------------- License names ----------------
$Script:LicenseNames = @{
    'SPE_E3'='Microsoft 365 E3'; 'SPE_E5'='Microsoft 365 E5'; 'SPE_F1'='Microsoft 365 F3'; 'SPE_E3_NOPSTNCONF'='Microsoft 365 E3'
    'SPB'='Microsoft 365 Business Premium'; 'O365_BUSINESS_PREMIUM'='Microsoft 365 Business Standard'
    'O365_BUSINESS_ESSENTIALS'='Microsoft 365 Business Basic'; 'O365_BUSINESS'='Microsoft 365 Apps for business'
    'OFFICESUBSCRIPTION'='Microsoft 365 Apps for enterprise'; 'ENTERPRISEPACK'='Office 365 E3'
    'ENTERPRISEPREMIUM'='Office 365 E5'; 'STANDARDPACK'='Office 365 E1'; 'DESKLESSPACK'='Office 365 F3'
    'EXCHANGESTANDARD'='Exchange Online (Plan 1)'; 'EXCHANGEENTERPRISE'='Exchange Online (Plan 2)'
    'EXCHANGEDESKLESS'='Exchange Online Kiosk'; 'EXCHANGEARCHIVE_ADDON'='Exchange Online Archiving'; 'EXCHANGEARCHIVE'='Exchange Online Archiving'
    'Microsoft_365_Copilot'='Microsoft 365 Copilot'
    'POWER_BI_PRO'='Power BI Pro'; 'POWER_BI_STANDARD'='Power BI (free)'; 'FLOW_FREE'='Power Automate (free)'
    'TEAMS_EXPLORATORY'='Teams Exploratory'; 'AAD_PREMIUM'='Entra ID P1'; 'AAD_PREMIUM_P2'='Entra ID P2'
    'EMS'='Enterprise Mobility + Security E3'; 'EMSPREMIUM'='Enterprise Mobility + Security E5'
    'INTUNE_A'='Intune Plan 1'; 'VISIOCLIENT'='Visio Plan 2'; 'PROJECTPROFESSIONAL'='Project Plan 3'
    'MCOEV'='Teams Phone Standard'; 'MCOMEETADV'='Teams Audio Conferencing'; 'Microsoft_Teams_Premium'='Teams Premium'
    'Microsoft_Teams_Rooms_Pro'='Teams Rooms Pro'; 'Microsoft_Teams_Enterprise_New'='Microsoft Teams Enterprise'
}
function Get-LicenseName { param([string]$Sku) if ($Script:LicenseNames[$Sku]) { $Script:LicenseNames[$Sku] } else { $Sku } }
Add-ToolkitLog -Type 'Event' -Text "Script started: $($Script:ScriptFile) $($Script:ScriptVersion) on $env:COMPUTERNAME by $env:USERDOMAIN\$env:USERNAME"
#endregion ======================================================================


# ---------------- Bounce (NDR) codes in simple words ----------------
$Script:NdrCodes = [ordered]@{
    '5.1.1'   = @('The recipient address does not exist.', 'Check the spelling of the address. If the recipient is internal, check the mailbox exists and the address is on it.')
    '5.1.10'  = @('The recipient was not found.', 'Check the address. For an internal user, check the mailbox and its email aliases.')
    '5.1.8'   = @('The sender is blocked from sending (usually because of spam from this account).', 'Check Microsoft Defender > Restricted entities. The account may be hacked: reset the password first.')
    '5.2.2'   = @('The recipient mailbox is full.', 'The recipient must free space, or enable the archive (Enable-MailboxArchive).')
    '5.2.3'   = @('The message is too big.', 'Send smaller attachments, or share a OneDrive link instead.')
    '5.4.1'   = @('The recipient domain does not accept this email (relay denied).', 'Check the domain is added in Microsoft 365 and the MX record is correct (Check-DomainDNS).')
    '5.4.14'  = @('A mail loop was found (the email went round in circles).', 'Check forwarding rules and connectors that send the email back and forth.')
    '5.4.300' = @('The email expired before it could be delivered.', 'The receiving server did not answer for a long time. Check the recipient domain.')
    '5.4.316' = @('The receiving server refused or did not answer.', 'The problem is on the recipient side. Ask them to check their mail server.')
    '5.7.1'   = @('Delivery is not allowed (the recipient or group only accepts certain senders).', 'Check delivery restrictions on the recipient or the group.')
    '5.7.12'  = @('The group does not accept email from outside the organization.', 'In the group settings, allow external senders.')
    '5.7.23'  = @('SPF check failed: the sending server is not allowed for the sender domain.', 'Fix the SPF record of the sender domain (Check-DomainDNS).')
    '5.7.509' = @('Rejected by DMARC: the sender domain failed authentication.', 'Fix SPF and DKIM of the sender domain (Check-DomainDNS).')
    '5.7.511' = @('The sending IP address is blocked.', 'Use the delist portal from the bounce message, or send from another server.')
    '5.7.520' = @('Automatic forwarding to outside addresses is blocked by the organization.', 'Microsoft Defender > Anti-spam > Outbound policy: allow forwarding for this user only if it is needed.')
    '5.7.57'  = @('The app or device was not signed in when it tried to send (SMTP AUTH).', 'Turn on SMTP AUTH for the mailbox, or use a connector.')
    '5.7.64'  = @('The connector rejected the email (relay not allowed).', 'Check the inbound connector settings in Exchange admin center > Mail flow > Connectors.')
    '5.7.708' = @('Sending is blocked because the IP or tenant has a low reputation.', 'Contact Microsoft support.')
    '5.7.750' = @('Sending is blocked from a domain that is not verified in the tenant.', 'Verify the sender domain in Microsoft 365 admin center > Settings > Domains.')
    '5.6.11'  = @('The email contains invalid characters (bare line feeds).', 'Fix the app or device that sends the email.')
    '4.4.7'   = @('The email is delayed and still being retried.', 'Wait. If it keeps failing, it will bounce with a 5.x.x code.')
}
$Script:StatusText = @{
    'Delivered'      = @('Healthy',  'Delivered to the mailbox.')
    'Expanded'       = @('Healthy',  'Sent to a group and expanded to its members.')
    'Resolved'       = @('Healthy',  'The address was resolved to another recipient (forwarding or alias).')
    'Failed'         = @('Critical', 'NOT delivered. See the bounce reason.')
    'Quarantined'    = @('Critical', 'Held in QUARANTINE. Release it from Microsoft Defender > Quarantine.')
    'FilteredAsSpam' = @('Warning',  'Marked as spam (check the Junk Email folder).')
    'Pending'        = @('Warning',  'Still trying to deliver.')
    'GettingStatus'  = @('Info',     'Microsoft 365 is still getting the status. Try again in a few minutes.')
    'None'           = @('Info',     'No delivery event yet.')
}

function Get-NdrInfo {
    param([string]$Text)
    $m = [regex]::Match([string]$Text, '\b([45]\.\d{1,3}\.\d{1,3})\b')
    if (-not $m.Success) { return $null }
    $code = $m.Groups[1].Value
    $i = $Script:NdrCodes[$code]
    if (-not $i -and $code -match '^5\.7\.(6\d\d)$') { $i = @('The sending IP address is on a block list.', 'Ask the sender to contact their email provider or IT.') }
    [pscustomobject]@{ Code = $code; Meaning = $(if ($i) { $i[0] } else { 'See the bounce message for details.' }); Fix = $(if ($i) { $i[1] } else { "Search for 'NDR $code Exchange Online' on Microsoft Learn." }) }
}

function Invoke-Trace {
    # Uses Get-MessageTraceV2 (current). Falls back to Get-MessageTrace on older module versions.
    param([string[]]$Senders, [string[]]$Recipients, [string]$Subject, [datetime]$Start, [datetime]$End)
    $p = @{ StartDate = $Start; EndDate = $End; ErrorAction = 'Stop' }
    if ($Senders.Count)    { $p['SenderAddress'] = $Senders }
    if ($Recipients.Count) { $p['RecipientAddress'] = $Recipients }
    if (Get-Command Get-MessageTraceV2 -ErrorAction SilentlyContinue) {
        $q = $p.Clone(); $q['ResultSize'] = 5000
        if ($Subject) { $q['Subject'] = $Subject; $q['SubjectFilterType'] = 'Contains' }
        $Script:TraceV2 = $true
        return @(Get-MessageTraceV2 @q)
    }
    $Script:TraceV2 = $false
    $q = $p.Clone(); $q['PageSize'] = 5000
    $r = @(Get-MessageTrace @q)
    if ($Subject) { $r = @($r | Where-Object { $_.Subject -like "*$Subject*" }) }
    return $r
}

function Get-TraceSteps {
    param($Msg)
    try {
        if ($Script:TraceV2) { return @(Get-MessageTraceDetailV2 -MessageTraceId $Msg.MessageTraceId -RecipientAddress $Msg.RecipientAddress -ErrorAction Stop) }
        return @(Get-MessageTraceDetail -MessageTraceId $Msg.MessageTraceId -RecipientAddress $Msg.RecipientAddress -ErrorAction Stop)
    } catch { return @() }
}

# =====================================================================
#  MAIN
# =====================================================================
try {
    Write-Title "M365 SUPPORT TOOLKIT  |  Trace Message Delivery"
    Write-Highlight Safe @('READ-ONLY: this script only reads information.', 'It does NOT change anything in your Microsoft 365 tenant.')
    Show-Steps @(
        'Check PowerShell on this PC and install what is missing (one time).'
        'Sign in to Exchange Online with an admin account.'
        'Type the sender and/or the recipient (one or several), and part of the subject if you know it.'
        'Choose how many days back to search (1 to 90).'
        'See what happened to every email: delivered, failed, quarantine, or spam - with the reason and the fix.'
        'The report is saved automatically on your Desktop in "M365 Toolkit Reports".'
    )
    if (-not (Initialize-Toolkit -Modules @('ExchangeOnlineManagement','ImportExcel') -MinVersions @{ 'ExchangeOnlineManagement' = '3.2.0' })) { return }

    try { $conn = Connect-ToolkitExchange } catch { Show-ConnectError $_; return }
    $tenant = $conn.Tenant

    do {
        Write-Title "WHAT ARE YOU LOOKING FOR?"
        Write-Host "  Fill in at least the sender or the recipient. Press Enter to skip a question." -ForegroundColor Gray
        $senders = @(); $recipients = @()
        while (-not ($senders.Count -or $recipients.Count)) {
            $senders    = @(ConvertTo-IdentityList (Read-Host "  Sender email (one or more, separated by commas)"))
            $recipients = @(ConvertTo-IdentityList (Read-Host "  Recipient email (one or more, separated by commas)"))
            if (-not ($senders.Count -or $recipients.Count)) { Write-Step Warn 'Please type at least one valid sender or recipient email address.' }
        }
        $subject = ([string](Read-Host "  Part of the subject (optional)")).Trim()
        $days = 0
        while ($days -lt 1 -or $days -gt 90) {
            $a = ([string](Read-Host "  How many days back? (1-90, Enter = 2)")).Trim()
            if (-not $a) { $days = 2 } else { [void][int]::TryParse($a, [ref]$days) }
            if ($days -lt 1 -or $days -gt 90) { Write-Host "  Please type a number from 1 to 90." -ForegroundColor DarkGray }
        }
        if ($days -gt 10) { Write-Highlight Notice @("Searching $days days is done in 10-day steps and can take a few minutes.") }

        # ---------- Search (10-day windows) ----------
        Write-Wait "Searching the message trace"
        $end = (Get-Date).ToUniversalTime(); $start = $end.AddDays(-$days)
        $msgs = @(); $from = $start; $searchErr = ''
        while ($from -lt $end) {
            $to = $from.AddDays(10); if ($to -gt $end) { $to = $end }
            try { $msgs += @(Invoke-Trace -Senders $senders -Recipients $recipients -Subject $subject -Start $from -End $to) }
            catch { $searchErr = $_.Exception.Message; break }
            $from = $to
        }
        if ($searchErr) { Write-Step Fail "The search failed: $searchErr" }
        $msgs = @($msgs | Sort-Object Received -Descending)
        if ($msgs.Count -ge 5000) { Write-Highlight Notice @('5,000 or more emails matched. Only the first 5,000 per 10 days are shown. Add the subject or a shorter period to narrow it down.') }

        # ---------- Build rows ----------
        $rows = @(); $steps = @(); $i = 0
        $problem = @($msgs | Where-Object { [string]$_.Status -notin 'Delivered','Expanded','Resolved' })
        $detailFor = @{}; foreach ($m in ($problem | Select-Object -First 50)) { $detailFor["$($m.MessageTraceId)|$($m.RecipientAddress)"] = $true }
        foreach ($m in $msgs) {
            $i++
            if ($msgs.Count -gt 20) { Write-Progress -Activity $Script:WaitText -Status "Email $i of $($msgs.Count)" -PercentComplete (($i / $msgs.Count) * 100) }
            $stat = [string]$m.Status
            $si = $Script:StatusText[$stat]; if (-not $si) { $si = @('Info', $stat) }
            $ndr = $null; $last = ''
            if ($detailFor["$($m.MessageTraceId)|$($m.RecipientAddress)"]) {
                $d = Get-TraceSteps $m
                foreach ($x in $d) {
                    $steps += [pscustomobject][ordered]@{ 'Received' = Format-Date $m.Received; 'Sender' = $m.SenderAddress; 'Recipient' = $m.RecipientAddress; 'Subject' = $m.Subject; 'Step time' = Format-Date $x.Date; 'Event' = $x.Event; 'Action' = $x.Action; 'Detail' = $x.Detail }
                    if (-not $ndr) { $ndr = Get-NdrInfo $x.Detail }
                    if ($x.Detail) { $last = [string]$x.Detail }
                }
            }
            $rows += [pscustomobject][ordered]@{
                'Received'      = Format-Date $m.Received
                'Sender'        = $m.SenderAddress
                'Recipient'     = $m.RecipientAddress
                'Subject'       = $m.Subject
                'Delivery'      = $stat
                'What it means' = $(if ($ndr) { "$($si[1]) $($ndr.Code): $($ndr.Meaning)" } else { $si[1] })
                'How to fix'    = $(if ($ndr) { $ndr.Fix } elseif ($stat -eq 'Quarantined') { 'Microsoft Defender > Email & collaboration > Review > Quarantine > select the email > Release.' } elseif ($stat -eq 'FilteredAsSpam') { 'Check the Junk Email folder. If the sender is safe, add it to the allowed senders.' } else { '' })
                'Size'          = Format-Size $m.Size
                'From IP'       = $m.FromIP
                'Message ID'    = $m.MessageId
                'Status'        = $si[0]
            }
        }
        Write-Progress -Activity $Script:WaitText -Completed

        # ---------- Findings ----------
        $findings = @()
        $cnt = { param($s) @($rows | Where-Object { $_.Delivery -eq $s }).Count }
        $nDel = (& $cnt 'Delivered') + (& $cnt 'Expanded') + (& $cnt 'Resolved')
        $nFail = & $cnt 'Failed'; $nQ = & $cnt 'Quarantined'; $nSpam = & $cnt 'FilteredAsSpam'; $nPend = & $cnt 'Pending'
        if (-not $rows.Count) {
            $findings += New-Finding Warning "No emails found in the last $days day(s) for this search. Check the spelling of the addresses, try more days, or the email was never sent to Microsoft 365 (check the sender's Sent Items and the MX record)."
        } else {
            if ($nFail) { $findings += New-Finding Critical "$nFail email(s) FAILED. See the 'What it means' and 'How to fix' columns." }
            if ($nQ)    { $findings += New-Finding Critical "$nQ email(s) are in QUARANTINE. Release them from Microsoft Defender > Quarantine if they are safe." }
            if ($nSpam) { $findings += New-Finding Warning "$nSpam email(s) were marked as spam and went to Junk Email." }
            if ($nPend) { $findings += New-Finding Warning "$nPend email(s) are still pending. Check again later." }
            if ($nDel)  { $findings += New-Finding Healthy "$nDel email(s) were delivered. If the user still can't see them, check inbox rules and forwarding (Check-MailboxIssues)." }
            $codes = @($rows | Where-Object { $_.'What it means' -match '\b([45]\.\d+\.\d+)\b' } | ForEach-Object { [regex]::Match($_.'What it means', '\b([45]\.\d+\.\d+)\b').Value } | Group-Object | Sort-Object Count -Descending)
            foreach ($c in ($codes | Select-Object -First 3)) { $ni = Get-NdrInfo $c.Name; $findings += New-Finding Info "Bounce $($c.Name) ($($c.Count) time(s)): $($ni.Meaning) Fix: $($ni.Fix)" }
        }
        if ($problem.Count -gt 50) { $findings += New-Finding Info "Delivery steps were read for the first 50 problem emails only." }
        if (-not $Script:TraceV2) { $findings += New-Finding Info 'The older message trace command was used. Update the ExchangeOnlineManagement module for the newest one.' }

        # ---------- Show ----------
        Write-Title "RESULT: $($rows.Count) EMAIL(S)"
        Write-Host ("  Delivered: {0}   Failed: {1}   Quarantine: {2}   Spam: {3}   Pending: {4}" -f $nDel, $nFail, $nQ, $nSpam, $nPend)
        foreach ($r in ($rows | Select-Object -First 15)) {
            $col = switch ($r.Status) { 'Healthy' { 'Green' } 'Critical' { 'Red' } 'Warning' { 'Yellow' } default { 'Gray' } }
            $subj = [string]$r.Subject; if ($subj.Length -gt 40) { $subj = $subj.Substring(0, 40) + '...' }
            Write-Host ("  {0}  {1,-14} {2} -> {3}  '{4}'" -f $r.Received, $r.Delivery, $r.Sender, $r.Recipient, $subj) -ForegroundColor $col
            if ($r.Status -ne 'Healthy' -and $r.'How to fix') { Write-Host "                    $($r.'What it means')  Fix: $($r.'How to fix')" -ForegroundColor DarkGray }
        }
        if ($rows.Count -gt 15) { Write-Host "  ... and $($rows.Count - 15) more in the report" -ForegroundColor DarkGray }
        Show-Findings $findings

        $search = [ordered]@{
            'Sender' = $(if ($senders.Count) { $senders -join ', ' } else { 'Any' })
            'Recipient' = $(if ($recipients.Count) { $recipients -join ', ' } else { 'Any' })
            'Subject contains' = $(if ($subject) { $subject } else { 'Any' })
            'Period' = "Last $days day(s): $(Format-Date $start) to $(Format-Date $end)"
            'Emails found' = $rows.Count; 'Delivered' = $nDel; 'Failed' = $nFail; 'Quarantine' = $nQ; 'Spam' = $nSpam; 'Pending' = $nPend
        }
        $sections = @(
            New-ReportSection -Title 'Search' -Type KeyValue -Data $search
            New-ReportSection -Title 'Problem emails' -Type Table -Data @($rows | Where-Object { $_.Status -ne 'Healthy' })
            New-ReportSection -Title 'All emails' -Type Table -Data $rows
            New-ReportSection -Title 'Delivery steps (problem emails)' -Type Table -Data $steps -Note 'Each step Microsoft 365 took with the email. The Detail column has the exact bounce text.'
        )
        $subj = if ($recipients.Count -eq 1) { $recipients[0] } elseif ($senders.Count -eq 1) { $senders[0] } else { 'search' }
        [void](Save-ToolkitReport -Tool 'MessageTrace' -Title 'Message Delivery Trace' -Subject $subj -Tenant $tenant -Findings $findings -Sections $sections -Format Excel)

        $again = Read-YesNo "`nSearch again?"
    } while ($again)
}
catch {
    Write-Host "`nSomething went wrong: $($_.Exception.Message)" -ForegroundColor Red
}
finally {
    try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null } catch {}
    Wait-BeforeExit
}
