<#
.SYNOPSIS
    Get-UserInfo.ps1 - Everything about one user in one report: profile, account and security, licenses
    (manual or automatic), license change history (what changed, when, and who did it), mailbox and archive
    storage (used / free / total), OneDrive, MFA, admin roles, groups, Teams, devices, delegates, inbox rules,
    and recent sign-ins.
.DESCRIPTION
    READ-ONLY. This script does NOT change anything in your tenant.
    Setup    : Prepares PowerShell automatically on first run (TLS 1.2, NuGet, PowerShell Gallery, modules).
    Report   : Saved automatically -> Word report + web report (with a "Copy JSON" button) + .json data file
    Role     : Global Reader + Exchange Administrator (for the 180-day license history: View-Only Audit Logs)
    Modules  : ExchangeOnlineManagement, Microsoft.Graph.Authentication (installed automatically if missing)
    Sign-in  : You sign in twice: once for Exchange Online, once for Microsoft Graph.
    How to run: Right-click the file > Run with PowerShell
.NOTES
    Version 3.2 - M365 Support Toolkit - Designed by Khaled Wefky
#>
param([string]$UserPrincipalName)

#region ================= Shared helpers (M365 Support Toolkit) =================
# You don't need to change anything in this section.
$Script:ToolkitVersion = '2.2'
$Script:ReportRoot     = Join-Path ([Environment]::GetFolderPath('Desktop')) 'M365 Toolkit Reports'
$Script:Inv            = [Globalization.CultureInfo]::InvariantCulture
$Script:G              = 'https://graph.microsoft.com/v1.0'

# ---------------- Console helpers ----------------
function Wait-BeforeExit {
    Write-Host ""
    Read-Host "Press Enter to close this window" | Out-Null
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

    # 1) PowerShell version
    $v = $PSVersionTable.PSVersion
    if ($v.Major -lt 5 -or ($v.Major -eq 5 -and $v.Minor -lt 1)) {
        Write-Step Fail "PowerShell $v is too old. Install Windows Management Framework 5.1 or PowerShell 7, then try again."
        return $false
    }
    Write-Step OK "PowerShell $v ($($PSVersionTable.PSEdition))"

    # 2) Security mode (some company PCs block scripts completely)
    if ($ExecutionContext.SessionState.LanguageMode -ne 'FullLanguage') {
        Write-Step Fail "PowerShell is in '$($ExecutionContext.SessionState.LanguageMode)' mode on this PC (set by your IT policy). Run the script from another PC or ask IT."
        return $false
    }

    # 3) .NET Framework 4.7.2+ (needed by Microsoft Graph on Windows PowerShell 5.1)
    if ($PSVersionTable.PSEdition -eq 'Desktop') {
        $rel = 0
        try { $rel = [int](Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full' -ErrorAction Stop).Release } catch {}
        if ($rel -and $rel -lt 461808) { Write-Step Warn ".NET Framework is older than 4.7.2. Install the latest .NET Framework from Microsoft if sign-in fails." }
        else { Write-Step OK ".NET Framework is up to date" }
    }

    # 4) TLS 1.2 (required by the PowerShell Gallery and Microsoft 365)
    try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12; Write-Step OK "TLS 1.2 enabled" }
    catch { Write-Step Warn "Could not enable TLS 1.2: $($_.Exception.Message)" }

    # 5) Execution policy (this window only - the PC setting is not changed)
    try { Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force -ErrorAction Stop } catch {}
    $eff = Get-ExecutionPolicy
    if ($eff -in 'Restricted','AllSigned') { Write-Step Warn "Execution policy is '$eff' (set by your IT policy). Modules may fail to load." }
    else { Write-Step OK "Execution policy allows scripts in this window ($eff)" }
    try { if ($PSCommandPath) { Unblock-File -Path $PSCommandPath -ErrorAction SilentlyContinue } } catch {}

    # 6) Company proxy (uses your Windows sign-in)
    try { [System.Net.WebRequest]::DefaultWebProxy.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials } catch {}
    try { $global:MaximumFunctionCount = 32768 } catch {}

    if (-not $Modules.Count) { return $true }

    # 7) Which modules are missing or too old?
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
        Write-Host "  These modules are free and official from Microsoft. They install for your Windows account only (no admin rights needed)." -ForegroundColor Gray
        if (-not (Read-YesNo "  Install them now?")) {
            Write-Step Fail "The script cannot run without these modules."
            return $false
        }
        if (-not (Test-ToolkitGallery)) { return $false }
        foreach ($t in $todo) {
            try {
                Write-Step Fix "Installing $($t.Name) ... (this can take a few minutes)"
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

    # 8) Load the newest version of each module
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
    # NuGet provider + PowerShell Gallery + PowerShellGet - the usual reasons Install-Module fails on a new PC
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

function Connect-ToolkitGraph {
    param([string[]]$Scopes)
    Write-Host "`nSigning in to Microsoft 365 (Microsoft Graph)... a sign-in window will open." -ForegroundColor Cyan
    Connect-MgGraph -Scopes (@('User.Read') + $Scopes | Select-Object -Unique) -NoWelcome -ErrorAction Stop
    $me = $null; try { $me = Invoke-Graph "$($Script:G)/me?`$select=displayName,userPrincipalName" } catch {}
    $tenant = Get-TenantName
    $acct = if ($me) { $me['userPrincipalName'] } else { (Get-MgContext).Account }
    Show-Welcome -Name $(if ($me) { $me['displayName'] }) -Account $acct -Tenant $tenant -Service 'Microsoft Graph'
    [pscustomobject]@{ Tenant = $tenant; Account = $acct; Name = $(if ($me) { $me['displayName'] } else { '' }) }
}

function Connect-ToolkitExchange {
    param([switch]$Quiet)
    Write-Host "`nSigning in to Exchange Online... a sign-in window will open." -ForegroundColor Cyan
    Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop
    $acct = ''; $name = ''; $tenant = ''
    try { $ci = Get-ConnectionInformation -ErrorAction Stop | Select-Object -First 1; $acct = $ci.UserPrincipalName } catch {}
    try { if ($acct) { $name = (Get-User -Identity $acct -ErrorAction Stop).DisplayName } } catch {}
    try { $oc = Get-OrganizationConfig -ErrorAction Stop; $tenant = $(if ($oc.DisplayName) { $oc.DisplayName } else { $oc.Name }) } catch {}
    if (-not $Quiet) { Show-Welcome -Name $name -Account $acct -Tenant $tenant -Service 'Exchange Online' }
    else { Write-Step OK "Connected to Exchange Online" }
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

function Format-Percent { param([double]$Value) ([math]::Round($Value, 1)).ToString($Script:Inv) + '%' }

function Get-PercentValue {
    param($Text)
    $t = ([string]$Text) -replace '[^\d\.]', ''
    $v = 0.0
    if ($t -and [double]::TryParse($t, [Globalization.NumberStyles]::Float, $Script:Inv, [ref]$v)) { return $v }
    return $null
}

function Get-Bytes {
    # Exchange sizes look like "1.5 GB (1,610,612,736 bytes)". Returns bytes, or $null for Unlimited.
    param($Value)
    $s = [string]$Value
    if ($s -match '\(([\d,\.\s]+)\s*bytes\)') { return [double]($Matches[1] -replace '[^\d]', '') }
    return $null
}

function Get-SizeText { param($Value) if ($null -eq $Value) { return '' }; return ([string]$Value -replace '\s*\(.*\)', '') }

function New-UsageRow {
    param([string]$Name, $Used, $Total)
    $pct = $null
    if ($Total -and $null -ne $Used -and $Total -gt 0) { $pct = ($Used / $Total) * 100 }
    [pscustomobject][ordered]@{
        'Storage' = $Name
        'Used'    = $(if ($null -ne $Used) { Format-Size $Used } else { 'Could not read' })
        'Free'    = $(if ($Total -and $null -ne $Used) { Format-Size ([math]::Max(0, $Total - $Used)) } else { '' })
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
            $f = [int][math]::Round(([math]::Min(100, [math]::Max(0, $pct)) / 100) * $w)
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
            'Critical' { $c = 'Red';    $i = '[X] ' }
            'Warning'  { $c = 'Yellow'; $i = '[!] ' }
            'Healthy'  { $c = 'Green';  $i = '[OK]' }
            default    { $c = 'Gray';   $i = '[i] ' }
        }
        Write-Host "  $i $($f.Text)" -ForegroundColor $c
    }
}

# ---------------- Microsoft Graph helper ----------------
function Invoke-Graph {
    # Calls Microsoft Graph. Use -List to get all pages of a list (or -MaxItems to stop early).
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
    # Type: KeyValue (field/value list), Table (rows), Text (paragraph), Usage (storage bars)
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
    $p = [int][math]::Round([math]::Max(0, [math]::Min(100, [double]$Percent)))
    $color = if ($p -ge 90) { '#DC2626' } elseif ($p -ge 75) { '#D97706' } else { '#16A34A' }
    $cell = 'height:9pt;border:none;padding:0;font-size:1pt;'
    if ($p -le 0)   { return "<table class='bar' style='width:100%;border-collapse:collapse'><tr><td style='background:#E5E7EB;$cell'>&nbsp;</td></tr></table>" }
    if ($p -ge 100) { return "<table class='bar' style='width:100%;border-collapse:collapse'><tr><td style='background:$color;$cell'>&nbsp;</td></tr></table>" }
    "<table class='bar' style='width:100%;border-collapse:collapse'><tr><td style='width:$p%;background:$color;$cell'>&nbsp;</td><td style='width:$(100 - $p)%;background:#E5E7EB;$cell'>&nbsp;</td></tr></table>"
}

function New-ReportBody {
    param($Findings, $Sections)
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
        switch ($s.Type) {
            'Text' { [void]$sb.Append("<p>$(ConvertTo-HtmlSafe $s.Data)</p>") }
            'KeyValue' {
                $p = Get-SectionPairs $s.Data
                [void]$sb.Append("<div class='tw'><table>")
                foreach ($k in $p.Keys) { [void]$sb.Append("<tr><td class='key'>$(ConvertTo-HtmlSafe $k)</td><td>$(ConvertTo-HtmlSafe $p[$k])</td></tr>") }
                [void]$sb.Append("</table></div>")
            }
            default {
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
                    foreach ($r in $rows) {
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
                }
            }
        }
        if ($s.Note) { [void]$sb.Append("<p class='note'>$(ConvertTo-HtmlSafe $s.Note)</p>") }
    }
    $sb.ToString()
}

# ---------------- JSON data ----------------
function New-ReportJson {
    param($Meta, $Findings, $Sections)
    $data = [ordered]@{}
    foreach ($s in @($Sections)) {
        switch ($s.Type) {
            'KeyValue' { $data[$s.Title] = Get-SectionPairs $s.Data }
            'Text'     { $data[$s.Title] = ConvertTo-PlainText $s.Data }
            default    { $data[$s.Title] = @(Get-SectionRows $s.Data) }
        }
    }
    $obj = [ordered]@{
        report      = $Meta.Title
        tenant      = $Meta.Tenant
        subject     = $Meta.Subject
        generated   = $Meta.Generated
        generatedBy = "M365 Support Toolkit v$($Meta.Version)"
        findings    = @(@($Findings) | ForEach-Object { [ordered]@{ level = $_.Level; finding = $_.Text } })
        data        = $data
    }
    $json = ConvertTo-Json -InputObject $obj -Depth 8
    $json -replace '\\u0027', "'" -replace '\\u003c', '<' -replace '\\u003e', '>' -replace '\\u0026', '&'
}

# ---------------- Report files ----------------
$Script:LogoSvg = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64" width="36" height="36"><defs><linearGradient id="kwg" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#E60000"/><stop offset="1" stop-color="#FF7A59"/></linearGradient></defs><rect width="64" height="64" rx="16" fill="url(#kwg)"/><path d="M15 21l12 11-12 11" fill="none" stroke="#fff" stroke-width="5.5" stroke-linecap="round" stroke-linejoin="round"/><rect x="30" y="39" width="17" height="5.5" rx="2.75" fill="#fff"/><circle cx="47" cy="19" r="9.5" fill="#fff"/><path d="M42.6 19.3l3.2 3.1 5.6-6" fill="none" stroke="#16A34A" stroke-width="3" stroke-linecap="round" stroke-linejoin="round"/></svg>'

function New-ViewerHtml {
    param($Meta, $Body, [string]$Json)
    $css = @'
*{box-sizing:border-box}body{margin:0;background:#F6F7FB;color:#0F172A;font-family:"Segoe UI",Arial,sans-serif;font-size:14px;line-height:1.55}
.wrap{max-width:1150px;margin:0 auto;padding:26px 22px 40px}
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
th{background:#1F2937;color:#fff;text-align:start;padding:9px 11px;font-size:13px}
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
<p class="note">The same data in JSON format. It is also saved as a .json file in the same folder.</p>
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
        Write-Host "  Creating the Word document..." -ForegroundColor Cyan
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
        Write-Host "  Microsoft Word is not installed, so no .docx was created. The web report has everything." -ForegroundColor Yellow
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
    switch ($Section.Type) {
        'KeyValue' { $p = Get-SectionPairs $Section.Data; foreach ($k in $p.Keys) { [pscustomobject][ordered]@{ 'Field' = $k; 'Value' = $p[$k] } } }
        'Text'     { [pscustomobject]@{ 'Text' = (ConvertTo-PlainText $Section.Data) } }
        default    { Get-SectionRows $Section.Data }
    }
}

function Export-ExcelFromSections {
    param([string]$Path, $Meta, $Findings, $Sections)
    if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
        Write-Host "  Excel reports use the free 'ImportExcel' module (Excel itself is not required)." -ForegroundColor Cyan
        if (-not (Initialize-Toolkit -Modules @('ImportExcel'))) { return $false }
    }
    try {
        Write-Host "  Creating the Excel workbook..." -ForegroundColor Cyan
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

function Save-ToolkitReport {
    # Always saves: Word or Excel report + web report (with a Copy JSON button) + .json data file.
    param([string]$Tool, [string]$Title, [string]$Subject, [string]$Tenant, $Findings, $Sections,
          [ValidateSet('Word','Excel')][string]$Format, [switch]$Landscape)
    Write-Title "SAVING THE REPORT"
    $stamp = Get-Date -Format 'yyyy-MM-dd_HHmmss'
    $safe = ($Subject -replace '[\\/:*?"<>|\s]', '_')
    if ($safe.Length -gt 60) { $safe = $safe.Substring(0, 60) }
    $base = "{0}_{1}_{2}" -f $Tool, $safe, $stamp
    $folder = Join-Path $Script:ReportRoot $base
    New-Item -ItemType Directory -Path $folder -Force | Out-Null

    $meta = [pscustomobject]@{ Tool = $Tool; Title = $Title; Subject = $Subject; Tenant = $Tenant; Generated = (Get-Date).ToString('yyyy-MM-dd HH:mm', $Script:Inv); Version = $Script:ToolkitVersion }
    $utf8 = New-Object System.Text.UTF8Encoding($false)

    $json = New-ReportJson -Meta $meta -Findings $Findings -Sections $Sections
    $jsonPath = Join-Path $folder "$base.json"
    [System.IO.File]::WriteAllText($jsonPath, $json, $utf8)

    $body = New-ReportBody -Findings $Findings -Sections $Sections
    $viewPath = Join-Path $folder "$base.html"
    [System.IO.File]::WriteAllText($viewPath, (New-ViewerHtml -Meta $meta -Body $body -Json $json), (New-Object System.Text.UTF8Encoding($true)))

    $main = $viewPath
    if ($Format -eq 'Word') {
        $docx = Join-Path $folder "$base.docx"
        if (Export-WordDocument -Html (New-WordHtml -Meta $meta -Body $body -Json $json) -DocxPath $docx -Landscape:$Landscape) { $main = $docx }
    } else {
        $xlsx = Join-Path $folder "$base.xlsx"
        if (Export-ExcelFromSections -Path $xlsx -Meta $meta -Findings $Findings -Sections $Sections) { $main = $xlsx }
        else {
            Write-Host "  Saving CSV files instead (they open in Excel)." -ForegroundColor Yellow
            foreach ($s in @($Sections)) {
                $n = ($s.Title -replace '[^A-Za-z0-9]+', '_')
                @(Get-SheetRows $s) | Export-Csv -Path (Join-Path $folder "$n.csv") -NoTypeInformation -Encoding UTF8
            }
        }
    }

    Write-Host ""
    Write-Host "  Report saved in:" -ForegroundColor Green
    Write-Host "  $folder" -ForegroundColor Green
    Write-Host "    - $(Split-Path $main -Leaf)"
    if ($main -ne $viewPath) { Write-Host "    - $(Split-Path $viewPath -Leaf)   (web view with a 'Copy JSON' button)" }
    Write-Host "    - $(Split-Path $jsonPath -Leaf)   (raw data in JSON format)"
    Write-Host "  Send this folder to your support team if you need help." -ForegroundColor DarkGray

    while ($true) {
        Write-Host ""
        Write-Host "  [O] Open report   [W] Open web view   [F] Open folder   [J] Copy JSON   [Enter] Continue" -ForegroundColor Cyan
        $k = ([string](Read-Host "  Choose")).Trim().ToUpper()
        switch ($k) {
            'O' { Invoke-Item $main }
            'W' { Invoke-Item $viewPath }
            'F' { Invoke-Item $folder }
            'J' { if (Copy-ToClipboard $json) { Write-Host "  JSON copied to the clipboard." -ForegroundColor Green } else { Write-Host "  Could not copy. Open the .json file instead." -ForegroundColor Yellow } }
            ''  { return }
            default { Write-Host "  Please type O, W, F, J, or just press Enter." -ForegroundColor DarkGray }
        }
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
#endregion ======================================================================


$G = $Script:G

$Script:ServiceNames = @{
    'EXCHANGE_S_STANDARD'   = 'Exchange Online - mailbox (Plan 1)'
    'EXCHANGE_S_ENTERPRISE' = 'Exchange Online - mailbox (Plan 2)'
    'EXCHANGE_S_DESKLESS'   = 'Exchange Online - mailbox (Kiosk)'
    'EXCHANGE_S_ESSENTIALS' = 'Exchange Online Essentials'
    'EXCHANGE_S_ARCHIVE_ADDON' = 'Exchange Online Archiving (extra archive storage)'
    'TEAMS1'                = 'Microsoft Teams'
    'SHAREPOINTSTANDARD'    = 'SharePoint and OneDrive'
    'SHAREPOINTENTERPRISE'  = 'SharePoint and OneDrive'
    'SHAREPOINTDESKLESS'    = 'SharePoint (Kiosk)'
    'OFFICESUBSCRIPTION'    = 'Microsoft 365 Apps (desktop Office)'
    'OFFICE_BUSINESS'       = 'Microsoft 365 Apps for business (desktop Office)'
    'SHAREPOINTWAC'         = 'Office for the web'
    'INTUNE_A'              = 'Intune'
    'AAD_PREMIUM'           = 'Entra ID P1'
    'AAD_PREMIUM_P2'        = 'Entra ID P2'
    'MCOSTANDARD'           = 'Teams meetings and calling'
    'MCOEV'                 = 'Teams Phone'
    'FORMS_PLAN_E3'         = 'Microsoft Forms'
    'PROJECTWORKMANAGEMENT' = 'Microsoft Planner'
    'YAMMER_ENTERPRISE'     = 'Viva Engage'
}
$Script:ExchangePlanInfo = [ordered]@{
    'EXCHANGE_S_ENTERPRISE' = 'Exchange Online Plan 2 (normally 100 GB mailbox + auto-expanding archive up to 1.5 TB)'
    'EXCHANGE_S_STANDARD'   = 'Exchange Online Plan 1 (normally 50 GB mailbox + 50 GB archive)'
    'EXCHANGE_S_DESKLESS'   = 'Exchange Online Kiosk (normally 2 GB mailbox, no archive)'
    'EXCHANGE_S_ESSENTIALS' = 'Exchange Online Essentials'
}

function Get-MethodName {
    param([string]$Type)
    switch ($Type -replace '#microsoft.graph.', '') {
        'passwordAuthenticationMethod'                { 'Password' }
        'microsoftAuthenticatorAuthenticationMethod'  { 'Microsoft Authenticator' }
        'phoneAuthenticationMethod'                   { 'Phone (SMS / call)' }
        'fido2AuthenticationMethod'                   { 'FIDO2 security key / passkey' }
        'windowsHelloForBusinessAuthenticationMethod' { 'Windows Hello for Business' }
        'emailAuthenticationMethod'                   { 'Email (password reset only)' }
        'softwareOathAuthenticationMethod'            { 'Authenticator app (code)' }
        'temporaryAccessPassAuthenticationMethod'     { 'Temporary Access Pass' }
        'platformCredentialAuthenticationMethod'      { 'Platform credential (Mac)' }
        default                                       { $Type -replace '#microsoft.graph.', '' }
    }
}

function Get-JoinType {
    param([string]$Trust)
    switch ($Trust) { 'AzureAd' { 'Entra joined' } 'ServerAd' { 'Hybrid joined' } 'Workplace' { 'Entra registered' } default { $Trust } }
}

# ---------------- License history helpers ----------------
function Get-AuditSkus {
    # Audit values look like: ["[SkuName=SPB, AccountId=..., SkuId=..., DisabledPlans=[...]]", ...]
    param($Value)
    $out = @()
    foreach ($m in [regex]::Matches([string]$Value, 'SkuName=([^,\]\s]+)')) { $out += $m.Groups[1].Value }
    @($out | Select-Object -Unique)
}

function Get-ActorType {
    param([string]$Actor)
    if (-not $Actor) { return 'Unknown' }
    if ($Actor -match 'Group-Based Licensing|group-based') { return 'Automatic (group-based licensing)' }
    if ($Actor -match '@') { return 'Manual (by an admin)' }
    return 'Automatic (app or service)'
}

function New-LicenseChange {
    param($When, [string]$By, $OldValue, $NewValue, [string]$Source)
    $old = @(Get-AuditSkus $OldValue); $new = @(Get-AuditSkus $NewValue)
    $added   = @($new | Where-Object { $old -notcontains $_ } | ForEach-Object { Get-LicenseName $_ })
    $removed = @($old | Where-Object { $new -notcontains $_ } | ForEach-Object { Get-LicenseName $_ })
    $what = @()
    if ($added.Count)   { $what += "Added: $($added -join ', ')" }
    if ($removed.Count) { $what += "Removed: $($removed -join ', ')" }
    if (-not $what.Count) {
        if ([string]$OldValue -ne [string]$NewValue) { $what += 'Apps (service plans) turned on/off inside the license' } else { $what += 'License updated' }
    }
    [pscustomobject][ordered]@{
        'Date'       = Format-Date $When
        'Change'     = ($what -join ' | ')
        'Before'     = $(if ($old.Count) { ($old | ForEach-Object { Get-LicenseName $_ }) -join ', ' } else { 'No license' })
        'After'      = $(if ($new.Count) { ($new | ForEach-Object { Get-LicenseName $_ }) -join ', ' } else { 'No license' })
        'Changed by' = $By
        'How'        = Get-ActorType $By
        'Source'     = $Source
        '_time'      = [datetime]$When
    }
}

function Get-LicenseHistory {
    param([string]$UserId, [string]$Upn, [bool]$UseExchange)
    $rows = @(); $notes = @()

    # Entra ID audit log (Graph) - kept 7 days (free) or 30 days (Entra ID P1/P2)
    try {
        $audits = @(Invoke-Graph "$G/auditLogs/directoryAudits?`$filter=targetResources/any(t:t/id%20eq%20'$UserId')&`$top=100" -List -MaxItems 500)
        foreach ($a in $audits) {
            if ($a['activityDisplayName'] -notin 'Update user','Change user license') { continue }
            $by = ''
            $ib = $a['initiatedBy']
            if ($ib -and $ib['user'] -and $ib['user']['userPrincipalName']) { $by = $ib['user']['userPrincipalName'] }
            elseif ($ib -and $ib['app']) { $by = $ib['app']['displayName'] }
            foreach ($t in @($a['targetResources'])) {
                foreach ($mp in @($t['modifiedProperties'])) {
                    if ($mp -and $mp['displayName'] -eq 'AssignedLicense') {
                        $rows += New-LicenseChange -When $a['activityDateTime'] -By $by -OldValue $mp['oldValue'] -NewValue $mp['newValue'] -Source 'Entra ID audit log'
                    }
                }
            }
        }
    } catch { $notes += 'Entra ID audit log could not be read (needs AuditLog.Read.All).' }

    # Unified audit log (Exchange Online) - usually kept 180 days
    if ($UseExchange) {
        try {
            $ual = @(Search-UnifiedAuditLog -StartDate (Get-Date).AddDays(-180) -EndDate (Get-Date).AddMinutes(5) -ObjectIds $Upn -Operations 'Update user.','Change user license.' -ResultSize 1000 -ErrorAction Stop)
            foreach ($e in $ual) {
                $d = $null; try { $d = $e.AuditData | ConvertFrom-Json } catch { continue }
                foreach ($mp in @($d.ModifiedProperties)) {
                    if ($mp.Name -eq 'AssignedLicense') {
                        $by = [string]$d.UserId
                        if ($by -like 'ServicePrincipal_*' -or $by -match '^[0-9a-f\-]{36}$') {
                            $app = @($d.Actor | Where-Object { $_.Type -eq 1 -and $_.ID -notmatch '^[0-9a-f\-]{36}$' } | Select-Object -First 1).ID
                            $by = $(if ($app) { $app } else { 'System / app' })
                        }
                        $rows += New-LicenseChange -When ([datetime]$d.CreationTime).ToUniversalTime() -By $by -OldValue $mp.OldValue -NewValue $mp.NewValue -Source 'Unified audit log'
                    }
                }
            }
        } catch { $notes += 'Unified audit log (180 days) could not be searched. It needs the "View-Only Audit Logs" role and auditing turned on.' }
    }

    $seen = @{}; $final = @()
    foreach ($r in @($rows | Sort-Object _time -Descending)) {
        $key = '{0:yyyyMMddHHmm}|{1}' -f $r._time, $r.Change
        if ($seen[$key]) { continue }
        $seen[$key] = $true
        $final += $r
    }
    [pscustomobject]@{ Rows = @($final | Select-Object * -ExcludeProperty _time); Notes = $notes }
}

try {
    Write-Title "M365 SUPPORT TOOLKIT  |  User Info"
    if (-not (Initialize-Toolkit -Modules @('ExchangeOnlineManagement','Microsoft.Graph.Authentication') -MinVersions @{ 'ExchangeOnlineManagement' = '3.2.0'; 'Microsoft.Graph.Authentication' = '2.0.0' })) { return }

    # ---------- Connect (Exchange first, then Graph - avoids a known module conflict) ----------
    $exoOk = $false; $orgAutoExpand = $false
    try {
        [void](Connect-ToolkitExchange -Quiet)
        $exoOk = $true
        try { $orgAutoExpand = [bool](Get-OrganizationConfig -ErrorAction Stop).AutoExpandingArchiveEnabled } catch {}
    } catch {
        Show-ConnectError $_
        Write-Host "Mailbox details and the 180-day license history will be skipped. Everything else still works." -ForegroundColor Yellow
    }
    try { $conn = Connect-ToolkitGraph -Scopes 'User.Read.All','Directory.Read.All','AuditLog.Read.All','UserAuthenticationMethod.Read.All','Files.Read.All','Team.ReadBasic.All' }
    catch { Show-ConnectError $_; return }
    $tenant = $conn.Tenant

    $skuNames = @{}
    try { foreach ($s in @(Invoke-Graph "$G/subscribedSkus" -List)) { $skuNames[[string]$s['skuId']] = Get-LicenseName $s['skuPartNumber'] } } catch {}

    do {
        $again = $true
        if (-not $UserPrincipalName) { $UserPrincipalName = ([string](Read-Host "`nEnter the user's email (UPN)")).Trim() }
        if (-not $UserPrincipalName) { continue }

        # ================= USER =================
        $enc = [uri]::EscapeDataString($UserPrincipalName)
        $sel = 'id,displayName,givenName,surname,userPrincipalName,mail,jobTitle,department,companyName,officeLocation,mobilePhone,businessPhones,city,country,employeeId,accountEnabled,createdDateTime,usageLocation,preferredLanguage,userType,externalUserState,onPremisesSyncEnabled,onPremisesLastSyncDateTime,lastPasswordChangeDateTime,passwordPolicies,proxyAddresses,assignedLicenses,licenseAssignmentStates'
        $user = $null; $signInReadable = $true
        try { $user = Invoke-Graph "$G/users/${enc}?`$select=$sel,signInActivity" } catch {
            $signInReadable = $false
            try { $user = Invoke-Graph "$G/users/${enc}?`$select=$sel" } catch {}
        }
        if (-not $user) {
            Write-Host "User '$UserPrincipalName' was not found. Check the spelling and try again." -ForegroundColor Red
            $UserPrincipalName = $null
            continue
        }
        $uid = $user['id']; $upn = $user['userPrincipalName']
        Write-Host "Collecting everything about $upn ... please wait." -ForegroundColor Cyan
        $findings = @()

        # ---------- Manager and direct reports ----------
        $manager = ''; $reports = 0
        try { $m = Invoke-Graph "$G/users/$uid/manager"; $manager = "$($m['displayName']) ($($m['userPrincipalName']))" } catch {}
        try { $reports = @(Invoke-Graph "$G/users/$uid/directReports" -List).Count } catch {}

        # ---------- Groups and admin roles ----------
        $groups = @(); $roles = @(); $groupNames = @{}
        try {
            foreach ($g in @(Invoke-Graph "$G/users/$uid/memberOf" -List)) {
                $t = $g['@odata.type']
                if ($t -eq '#microsoft.graph.directoryRole') {
                    $roles += [pscustomobject][ordered]@{ 'Admin role' = $g['displayName']; 'Description' = $g['description'] }
                } elseif ($t -eq '#microsoft.graph.group') {
                    $groupNames[[string]$g['id']] = $g['displayName']
                    $gt = @($g['groupTypes']); $rpo = @($g['resourceProvisioningOptions'])
                    $type = if ($gt -contains 'Unified') { if ($rpo -contains 'Team') { 'Microsoft 365 group (Team)' } else { 'Microsoft 365 group' } }
                            elseif ($g['securityEnabled'] -and $g['mailEnabled']) { 'Mail-enabled security group' }
                            elseif ($g['securityEnabled']) { 'Security group' } else { 'Distribution list' }
                    $groups += [pscustomobject][ordered]@{
                        'Group' = $g['displayName']; 'Type' = $type
                        'Membership' = $(if ($gt -contains 'DynamicMembership') { 'Dynamic' } else { 'Assigned' })
                        'Email' = $g['mail']
                    }
                }
            }
        } catch { $findings += New-Finding Info 'Could not read group memberships.' }
        $groups = @($groups | Sort-Object Group)

        $teams = @()
        try { $teams = @(Invoke-Graph "$G/users/$uid/joinedTeams" -List | ForEach-Object { [pscustomobject][ordered]@{ 'Team' = $_['displayName']; 'Description' = $_['description'] } } | Sort-Object Team) } catch {}

        # ---------- Licenses: manual or automatic ----------
        $licRows = @(); $planRows = @(); $planNames = @(); $licErrors = @()
        foreach ($s in @($user['licenseAssignmentStates'])) {
            if (-not $s) { continue }
            $sid = [string]$s['skuId']
            $name = if ($skuNames[$sid]) { $skuNames[$sid] } else { $sid }
            $gid = [string]$s['assignedByGroup']
            $how = if ($gid) { 'Automatic (group-based)' } else { 'Manual (assigned directly)' }
            $via = '-'
            if ($gid) { $via = $groupNames[$gid]; if (-not $via) { try { $via = (Invoke-Graph "$G/groups/${gid}?`$select=displayName")['displayName'] } catch { $via = $gid } } }
            $err = if ($s['error'] -and $s['error'] -ne 'None') { [string]$s['error'] } else { '' }
            if ($err) { $licErrors += "$name ($err)" }
            $licRows += [pscustomobject][ordered]@{
                'License'         = $name
                'How assigned'    = $how
                'Through group'   = $via
                'Last updated'    = Format-Date $s['lastUpdatedDateTime']
                'State'           = $s['state']
                'Error'           = $err
                'Apps turned off' = @($s['disabledPlans']).Count
                'Status'          = $(if ($err) { 'Critical' } else { 'Healthy' })
            }
        }
        try {
            foreach ($l in @(Invoke-Graph "$G/users/$uid/licenseDetails" -List)) {
                $lname = Get-LicenseName $l['skuPartNumber']
                if (-not ($licRows | Where-Object { $_.License -eq $lname })) {
                    $licRows += [pscustomobject][ordered]@{ 'License' = $lname; 'How assigned' = 'Unknown'; 'Through group' = ''; 'Last updated' = ''; 'State' = 'Active'; 'Error' = ''; 'Apps turned off' = ''; 'Status' = 'Healthy' }
                }
                foreach ($p in @($l['servicePlans'])) {
                    $pn = [string]$p['servicePlanName']; $ps = [string]$p['provisioningStatus']
                    if ($ps -eq 'Success') { $planNames += $pn }
                    $what = $Script:ServiceNames[$pn]
                    $status = switch -Wildcard ($ps) { 'Success' { 'Healthy' } 'Disabled' { if ($what) { 'Warning' } else { 'Info' } } 'Pending*' { 'Warning' } 'Error' { 'Critical' } default { 'Info' } }
                    $planRows += [pscustomobject][ordered]@{ 'License' = $lname; 'App / service plan' = $pn; 'What it is' = $what; 'Provisioning' = $ps; 'Status' = $status }
                }
            }
        } catch {}
        $planRows = @($planRows | Sort-Object @{ Expression = { if ($_.'What it is') { 0 } else { 1 } } }, License, 'App / service plan')
        $coreOff = @($planRows | Where-Object { $_.'What it is' -and $_.Provisioning -eq 'Disabled' } | ForEach-Object { $_.'What it is' } | Select-Object -Unique)
        $manualCount = @($licRows | Where-Object { $_.'How assigned' -like 'Manual*' }).Count
        $groupCount  = @($licRows | Where-Object { $_.'How assigned' -like 'Automatic*' }).Count

        $exPlan = 'No Exchange license'
        foreach ($k in $Script:ExchangePlanInfo.Keys) { if ($planNames -contains $k) { $exPlan = $Script:ExchangePlanInfo[$k]; break } }
        $hasArchiveAddon = $planNames -contains 'EXCHANGE_S_ARCHIVE_ADDON'
        $hasExchange = $exPlan -ne 'No Exchange license'

        # ---------- License change history ----------
        Write-Host "Reading license change history from the audit logs..." -ForegroundColor Cyan
        $hist = Get-LicenseHistory -UserId $uid -Upn $upn -UseExchange $exoOk
        $licHistory = @($hist.Rows)
        $lastChange = $licHistory | Select-Object -First 1
        $histNote = 'Audit logs keep history for a limited time: Entra ID audit log 7 days (free) or 30 days (Entra ID P1/P2), Unified audit log about 180 days. Older changes cannot be shown.'
        if ($hist.Notes.Count) { $histNote += ' ' + ($hist.Notes -join ' ') }

        # ---------- Sign-in methods ----------
        $methods = @(); $methodsRead = $true
        try {
            $methods = @(Invoke-Graph "$G/users/$uid/authentication/methods" -List | ForEach-Object {
                [pscustomobject][ordered]@{
                    'Method'  = Get-MethodName $_['@odata.type']
                    'Details' = (@($_['displayName'], $_['phoneNumber'], $_['emailAddress'], $_['model']) | Where-Object { $_ }) -join ' '
                    'Added'   = Format-Date $_['createdDateTime']
                }
            })
        } catch { $methodsRead = $false }
        $mfa = @($methods | Where-Object { $_.Method -ne 'Password' -and $_.Method -notlike 'Email*' })

        # ---------- OneDrive ----------
        $storage = @(); $odUrl = ''; $odPct = $null
        try {
            $od = Invoke-Graph "$G/users/$uid/drive?`$select=quota,webUrl"
            $q = $od['quota']; $odUrl = $od['webUrl']
            if ($q) {
                $storage += New-UsageRow -Name 'OneDrive' -Used $q['used'] -Total $q['total']
                if ($q['total']) { $odPct = ($q['used'] / $q['total']) * 100 }
            }
        } catch { $storage += [pscustomobject][ordered]@{ 'Storage' = 'OneDrive'; 'Used' = 'Not set up or no access'; 'Free' = ''; 'Total' = ''; 'Used %' = '' } }

        # ---------- Devices ----------
        $devices = @()
        try {
            $devices = @(Invoke-Graph "$G/users/$uid/registeredDevices" -List | ForEach-Object {
                [pscustomobject][ordered]@{
                    'Device' = $_['displayName']; 'OS' = "$($_['operatingSystem']) $($_['operatingSystemVersion'])".Trim()
                    'Join type' = Get-JoinType $_['trustType']; 'Managed' = [bool]$_['isManaged']; 'Compliant' = [bool]$_['isCompliant']
                    'Enabled' = [bool]$_['accountEnabled']; 'Last activity' = Format-Date $_['approximateLastSignInDateTime']
                }
            })
        } catch {}

        # ---------- Recent sign-ins ----------
        $signIns = @(); $signInNote = 'Last 15 sign-ins from the Entra ID sign-in log.'
        try {
            $r = Invoke-Graph "$G/auditLogs/signIns?`$filter=userId%20eq%20'$uid'&`$top=15"
            foreach ($s in @($r['value'])) {
                $stH = $s['status']; $locH = $s['location']; $devH = $s['deviceDetail']
                if (-not $stH) { $stH = @{} }; if (-not $locH) { $locH = @{} }; if (-not $devH) { $devH = @{} }
                $ok = ([int]$stH['errorCode'] -eq 0)
                $loc = @($locH['city'], $locH['countryOrRegion']) | Where-Object { $_ }
                $signIns += [pscustomobject][ordered]@{
                    'Time' = Format-Date $s['createdDateTime']; 'App' = $s['appDisplayName']; 'Client' = $s['clientAppUsed']
                    'IP address' = $s['ipAddress']; 'Location' = ($loc -join ', ')
                    'Device' = (@($devH['operatingSystem'], $devH['browser']) | Where-Object { $_ }) -join ' / '
                    'Result' = $(if ($ok) { 'Success' } else { "Failed ($($stH['errorCode'])): $($stH['failureReason'])" })
                    'MFA' = $(if ($s['authenticationRequirement'] -eq 'multiFactorAuthentication') { 'Required' } else { 'Single factor' })
                    'Status' = $(if ($ok) { 'Healthy' } else { 'Warning' })
                }
            }
        } catch { $signInNote = 'Sign-in log is not available. It needs an Entra ID P1 license and the AuditLog.Read.All permission.' }
        $failed = @($signIns | Where-Object { $_.Status -eq 'Warning' })

        # ================= MAILBOX (Exchange Online) =================
        $mbxInfo = [ordered]@{}; $access = [ordered]@{}; $delegates = @(); $rules = @(); $mobile = @()
        $mbxPct = $null; $archPct = $null; $recPct = $null; $mbx = $null; $archOn = $false; $autoExpand = $false
        if ($exoOk) {
            try { $mbx = Get-Mailbox -Identity $upn -ErrorAction Stop } catch {}
            if ($mbx) {
                $st = $null; try { $st = Get-MailboxStatistics -Identity $upn -ErrorAction Stop } catch {}
                $used   = if ($st) { Get-Bytes $st.TotalItemSize } else { $null }
                $delB   = if ($st) { Get-Bytes $st.TotalDeletedItemSize } else { $null }
                $total  = Get-Bytes $mbx.ProhibitSendReceiveQuota
                $recQ   = Get-Bytes $mbx.RecoverableItemsQuota
                $storage = @(New-UsageRow -Name 'Mailbox' -Used $used -Total $total) + $storage
                if ($total -and $null -ne $used) { $mbxPct = ($used / $total) * 100 }

                $archOn = ([string]$mbx.ArchiveStatus -eq 'Active') -or ([string]$mbx.ArchiveGuid -and [string]$mbx.ArchiveGuid -ne '00000000-0000-0000-0000-000000000000')
                $autoExpand = [bool]$mbx.AutoExpandingArchiveEnabled -or $orgAutoExpand
                $aUsed = $null; $aTotal = $null
                if ($archOn) {
                    try { $ast = Get-MailboxStatistics -Identity $upn -Archive -ErrorAction Stop; $aUsed = Get-Bytes $ast.TotalItemSize } catch {}
                    $aTotal = Get-Bytes $mbx.ArchiveQuota
                    $storage = @($storage[0], (New-UsageRow -Name 'Archive mailbox (extra storage)' -Used $aUsed -Total $aTotal)) + @($storage | Select-Object -Skip 1)
                    if ($aTotal -and $null -ne $aUsed) { $archPct = ($aUsed / $aTotal) * 100 }
                }
                $storage += New-UsageRow -Name 'Recoverable Items (deleted items)' -Used $delB -Total $recQ
                if ($recQ -and $null -ne $delB) { $recPct = ($delB / $recQ) * 100 }

                $fwd = @()
                if ($mbx.ForwardingSmtpAddress) { $fwd += "External: $([string]$mbx.ForwardingSmtpAddress -replace '^smtp:', '')" }
                if ($mbx.ForwardingAddress)     { $fwd += "Internal: $($mbx.ForwardingAddress)" }
                $auto = $null; try { $auto = Get-MailboxAutoReplyConfiguration -Identity $upn -ErrorAction Stop } catch {}

                $mbxInfo = [ordered]@{
                    'Mailbox type'                     = $mbx.RecipientTypeDetails
                    'Exchange license plan'            = $exPlan
                    'Mailbox size limit (total)'       = $(if ($total) { Format-Size $total } else { Get-SizeText $mbx.ProhibitSendReceiveQuota })
                    'Used'                             = $(if ($null -ne $used) { Format-Size $used } else { 'Could not read' })
                    'Free (remaining)'                 = $(if ($total -and $null -ne $used) { Format-Size ([math]::Max(0, $total - $used)) } else { '' })
                    'Used %'                           = $(if ($null -ne $mbxPct) { Format-Percent $mbxPct } else { '' })
                    'Warning email sent at'            = Get-SizeText $mbx.IssueWarningQuota
                    'Stops sending at'                 = Get-SizeText $mbx.ProhibitSendQuota
                    'Stops sending and receiving at'   = Get-SizeText $mbx.ProhibitSendReceiveQuota
                    'Items in mailbox'                 = $(if ($st) { $st.ItemCount } else { '' })
                    'Archive mailbox (extra storage)'  = $(if ($archOn) { 'Enabled' } else { 'Not enabled' })
                    'Archive size limit'               = $(if ($archOn) { if ($aTotal) { Format-Size $aTotal } else { Get-SizeText $mbx.ArchiveQuota } } else { '-' })
                    'Archive used'                     = $(if ($archOn -and $null -ne $aUsed) { Format-Size $aUsed } else { '-' })
                    'Archive free'                     = $(if ($archOn -and $aTotal -and $null -ne $aUsed) { Format-Size ([math]::Max(0, $aTotal - $aUsed)) } else { '-' })
                    'Auto-expanding archive'           = $(if ([bool]$mbx.AutoExpandingArchiveEnabled) { 'Yes (this mailbox)' } elseif ($orgAutoExpand) { 'Yes (whole organization)' } else { 'No' })
                    'Exchange Online Archiving license'= $(if ($hasArchiveAddon) { 'Yes' } else { 'No' })
                    'Deleted items (Recoverable Items)'= $(if ($null -ne $delB) { "$(Format-Size $delB) of $(Format-Size $recQ)" } else { '' })
                    'Litigation hold'                  = [bool]$mbx.LitigationHoldEnabled
                    'Retention policy'                 = $mbx.RetentionPolicy
                    'Forwarding'                       = $(if ($fwd.Count) { $fwd -join ' | ' } else { 'None' })
                    'Keep a copy when forwarding'      = [bool]$mbx.DeliverToMailboxAndForward
                    'Automatic replies (Out of Office)'= $(if ($auto) { $auto.AutoReplyState } else { '' })
                    'Hidden from address book'         = [bool]$mbx.HiddenFromAddressListsEnabled
                    'Email aliases'                    = (@($mbx.EmailAddresses) | Where-Object { $_ -like 'smtp:*' } | ForEach-Object { $_.Substring(5) }) -join ', '
                    'Mailbox created'                  = $mbx.WhenMailboxCreated
                }

                $cas = $null; try { $cas = Get-CASMailbox -Identity $upn -ErrorAction Stop } catch {}
                if ($cas) {
                    $access = [ordered]@{
                        'Outlook desktop (MAPI)' = [bool]$cas.MAPIEnabled; 'Outlook on the web (OWA)' = [bool]$cas.OWAEnabled
                        'Mobile (ActiveSync)' = [bool]$cas.ActiveSyncEnabled; 'EWS' = [bool]$cas.EwsEnabled
                        'POP' = [bool]$cas.PopEnabled; 'IMAP' = [bool]$cas.ImapEnabled
                        'SMTP sending (SMTP AUTH)' = $(if ($null -eq $cas.SmtpClientAuthenticationDisabled) { 'Organization default' } elseif ($cas.SmtpClientAuthenticationDisabled) { 'Disabled' } else { 'Enabled' })
                    }
                }

                try {
                    Get-MailboxPermission -Identity $upn -ErrorAction Stop | Where-Object { $_.User -notlike 'NT AUTHORITY\*' -and -not $_.IsInherited -and $_.User -notlike 'S-1-5-*' } | ForEach-Object {
                        $delegates += [pscustomobject][ordered]@{ 'Who' = [string]$_.User; 'Access' = (@($_.AccessRights) -join ', ') }
                    }
                } catch {}
                try { Get-RecipientPermission -Identity $upn -ErrorAction Stop | Where-Object { $_.Trustee -notlike 'NT AUTHORITY\*' } | ForEach-Object { $delegates += [pscustomobject][ordered]@{ 'Who' = [string]$_.Trustee; 'Access' = 'Send As' } } } catch {}
                foreach ($s in @($mbx.GrantSendOnBehalfTo)) { if ($s) { $delegates += [pscustomobject][ordered]@{ 'Who' = [string]$s; 'Access' = 'Send on behalf' } } }

                try {
                    foreach ($r in @(Get-InboxRule -Mailbox $upn -ErrorAction Stop)) {
                        $act = @()
                        if ($r.DeleteMessage -or $r.SoftDeleteMessage) { $act += 'Deletes' }
                        if ($r.MoveToFolder) { $act += "Moves to $($r.MoveToFolder)" }
                        if ($r.ForwardTo -or $r.ForwardAsAttachmentTo -or $r.RedirectTo) { $act += "Forwards/redirects to $((@($r.ForwardTo) + @($r.ForwardAsAttachmentTo) + @($r.RedirectTo) | Where-Object { $_ }) -join ', ')" }
                        if ($r.MarkAsRead) { $act += 'Marks as read' }
                        $risky = $r.Enabled -and ($r.DeleteMessage -or $r.SoftDeleteMessage -or $r.ForwardTo -or $r.RedirectTo -or $r.ForwardAsAttachmentTo -or ($r.MoveToFolder -match 'RSS|Deleted Items|Conversation History|Junk'))
                        $rules += [pscustomobject][ordered]@{ 'Rule' = $r.Name; 'Enabled' = [bool]$r.Enabled; 'Action' = ($act -join ' | '); 'Status' = $(if ($risky) { 'Warning' } else { 'Healthy' }) }
                    }
                } catch {}

                try {
                    $mobile = @(Get-MobileDevice -Mailbox $upn -ErrorAction Stop | ForEach-Object {
                        [pscustomobject][ordered]@{ 'Device' = $_.FriendlyName; 'Model' = $_.DeviceModel; 'OS' = $_.DeviceOS; 'App' = $_.ClientType; 'Access' = $_.DeviceAccessState; 'First sync' = $_.FirstSyncTime }
                    })
                } catch {}

                if ($null -ne $mbxPct) {
                    if ($mbxPct -ge 98) { $findings += New-Finding Critical "Mailbox is FULL ($(Format-Percent $mbxPct)). The user cannot send, and soon cannot receive emails." }
                    elseif ($mbxPct -ge 85) { $findings += New-Finding Warning "Mailbox is $(Format-Percent $mbxPct) full. Only $(Format-Size ([math]::Max(0, $total - $used))) left." }
                }
                if ($archOn -and $null -ne $archPct -and $archPct -ge 90 -and -not $autoExpand) { $findings += New-Finding Warning "Archive mailbox is $(Format-Percent $archPct) full and auto-expanding archive is off." }
                if (-not $archOn -and $hasExchange -and $exPlan -notlike '*Kiosk*') { $findings += New-Finding Info 'Archive mailbox is NOT enabled. Enabling it gives extra storage (50 GB on Plan 1, up to 1.5 TB with Plan 2 or Exchange Online Archiving).' }
                if ($null -ne $recPct -and $recPct -ge 90) { $findings += New-Finding Warning "Recoverable Items (deleted items) is $(Format-Percent $recPct) full. This can stop the user from deleting emails." }
                if ($mbx.ForwardingSmtpAddress) { $findings += New-Finding Warning "Mail is forwarded to an EXTERNAL address: $([string]$mbx.ForwardingSmtpAddress -replace '^smtp:', '')" }
                $risk = @($rules | Where-Object { $_.Status -eq 'Warning' })
                if ($risk.Count) { $findings += New-Finding Warning "$($risk.Count) inbox rule(s) delete, forward, or hide emails: $(($risk.Rule) -join ', ')" }
            } elseif ($hasExchange) {
                $findings += New-Finding Warning 'The user has an Exchange license but no mailbox was found. It may still be creating, or the license was just assigned.'
            }
        }

        # ---------- Account findings ----------
        $sia = $user['signInActivity']
        $lastSignIn = if ($sia) { $sia['lastSignInDateTime'] } else { $null }
        if (-not $user['accountEnabled']) { $findings += New-Finding Critical 'The account is BLOCKED from signing in.' }
        if ($licErrors.Count) { $findings += New-Finding Critical "License assignment error: $($licErrors -join ', ')" }
        if ($licRows.Count -eq 0 -and $user['userType'] -ne 'Guest') { $findings += New-Finding Warning 'The user has no licenses (no mailbox, Teams, or Office apps).' }
        if ($lastChange) { $findings += New-Finding Info "Last license change: $($lastChange.Date) by $($lastChange.'Changed by') - $($lastChange.Change)" }
        else { $findings += New-Finding Info 'No license changes found in the available audit history.' }
        if (-not $user['usageLocation']) { $findings += New-Finding Warning 'Usage location is empty. Licenses cannot be assigned until it is set.' }
        if ($methodsRead -and $mfa.Count -eq 0) {
            if ($roles.Count) { $findings += New-Finding Critical 'This user is an ADMIN and has no MFA method registered.' }
            else { $findings += New-Finding Warning 'No MFA method registered (password only).' }
        }
        if (-not $methodsRead) { $findings += New-Finding Info 'Could not read sign-in methods (missing permission).' }
        if ($lastSignIn -and ((Get-Date) - [datetime]$lastSignIn).TotalDays -gt 90) { $findings += New-Finding Warning "No sign-in for more than 90 days (last: $(Format-Date $lastSignIn)). The account may be inactive." }
        if ($failed.Count -ge 3) { $findings += New-Finding Warning "$($failed.Count) of the last $($signIns.Count) sign-ins FAILED. Check the 'Recent sign-ins' table." }
        if ($null -ne $odPct -and $odPct -ge 90) { $findings += New-Finding Warning "OneDrive is $(Format-Percent $odPct) full." }
        if ($coreOff.Count) { $findings += New-Finding Info "These apps are turned off in the user's license: $($coreOff -join ', ')" }
        if ($user['onPremisesSyncEnabled']) { $findings += New-Finding Info 'This user is synced from local Active Directory. Change name, password, and attributes there, not in the cloud.' }
        if ([string]$user['passwordPolicies'] -match 'DisablePasswordExpiration') { $findings += New-Finding Info 'Password is set to never expire.' }
        if ($roles.Count) { $findings += New-Finding Info "Admin roles: $(($roles.'Admin role') -join ', ')" }
        if (-not ($findings | Where-Object { $_.Level -in 'Critical','Warning' })) { $findings += New-Finding Healthy 'No problems found for this user.' }

        # ---------- Build sections ----------
        $userProfile = [ordered]@{
            'Display name' = $user['displayName']; 'User principal name' = $upn; 'Email' = $user['mail']
            'First name' = $user['givenName']; 'Last name' = $user['surname']; 'Job title' = $user['jobTitle']
            'Department' = $user['department']; 'Company' = $user['companyName']; 'Office' = $user['officeLocation']
            'Employee ID' = $user['employeeId']; 'Mobile' = $user['mobilePhone']; 'Business phone' = (@($user['businessPhones']) -join ', ')
            'City' = $user['city']; 'Country' = $user['country']; 'Usage location' = $user['usageLocation']
            'Preferred language' = $user['preferredLanguage']; 'Manager' = $manager; 'Direct reports' = $reports
        }
        $licSummary = if (-not $licRows.Count) { 'None' } else {
            ($licRows | ForEach-Object {
                $tag = if ($_.'How assigned' -like 'Manual*') { 'manual' } elseif ($_.'How assigned' -like 'Automatic*') { 'automatic via ' + $_.'Through group' } else { 'unknown' }
                "$($_.License) [$tag]"
            }) -join ', '
        }
        $account = [ordered]@{
            'Account enabled' = [bool]$user['accountEnabled']
            'User type' = $(if ($user['userType'] -eq 'Guest') { "Guest ($($user['externalUserState']))" } else { $user['userType'] })
            'Created' = Format-Date $user['createdDateTime']
            'Last sign-in (interactive)' = $(if ($sia) { $(if ($sia['lastSignInDateTime']) { Format-Date $sia['lastSignInDateTime'] } else { 'Never' }) } elseif (-not $signInReadable) { 'Not available (needs Entra ID P1)' } else { 'Never' })
            'Last sign-in (background apps)' = $(if ($sia) { Format-Date $sia['lastNonInteractiveSignInDateTime'] } else { '' })
            'Last password change' = Format-Date $user['lastPasswordChangeDateTime']
            'Password expires' = $(if ([string]$user['passwordPolicies'] -match 'DisablePasswordExpiration') { 'Never' } else { 'Follows the organization policy' })
            'Synced from local AD' = [bool]$user['onPremisesSyncEnabled']
            'Last sync from AD' = Format-Date $user['onPremisesLastSyncDateTime']
            'MFA registered' = $(if (-not $methodsRead) { 'Could not read' } elseif ($mfa.Count) { "Yes ($(($mfa.Method | Select-Object -Unique) -join ', '))" } else { 'No' })
            'Admin roles' = $(if ($roles.Count) { ($roles.'Admin role') -join ', ' } else { 'None' })
            'Licenses' = $licSummary
            'License assignment' = $(if (-not $licRows.Count) { '-' } elseif ($manualCount -and $groupCount) { "Mixed: $manualCount manual, $groupCount automatic (group-based)" } elseif ($groupCount) { 'Automatic (group-based licensing)' } else { 'Manual (assigned directly)' })
            'Last license change' = $(if ($lastChange) { "$($lastChange.Date) - $($lastChange.Change)" } else { 'Not found in the available audit history' })
            'License changed by' = $(if ($lastChange) { "$($lastChange.'Changed by') ($($lastChange.How))" } else { '-' })
            'Exchange license plan' = $exPlan
            'OneDrive URL' = $odUrl
        }

        $sections = @(
            New-ReportSection -Title 'Profile' -Type KeyValue -Data $userProfile
            New-ReportSection -Title 'Account and security' -Type KeyValue -Data $account
            New-ReportSection -Title 'Storage (used / free / total)' -Type Usage -Data $storage -Note 'Mailbox and archive limits come from Exchange Online. Recoverable Items holds deleted emails and has its own limit that does not count against the mailbox.'
        )
        if ($exoOk -and $mbx) {
            $sections += New-ReportSection -Title 'Mailbox' -Type KeyValue -Data $mbxInfo
            $sections += New-ReportSection -Title 'Mail apps allowed' -Type KeyValue -Data $access
        } elseif ($exoOk) {
            $sections += New-ReportSection -Title 'Mailbox' -Type Text -Data 'No mailbox found for this user.'
        } else {
            $sections += New-ReportSection -Title 'Mailbox' -Type Text -Data 'Not checked: could not connect to Exchange Online.'
        }
        $sections += @(
            New-ReportSection -Title 'Licenses' -Type Table -Data $licRows -Note 'Manual = an admin assigned the license directly to the user. Automatic = the user gets it from a group (group-based licensing). To remove an automatic license, remove the user from that group.'
            New-ReportSection -Title 'License change history' -Type Table -Data $licHistory -Note $histNote
            New-ReportSection -Title 'Apps included in the licenses' -Type Table -Data $planRows -Note 'Warning = an important app is turned off for this user. Info = a less common app is turned off.'
            New-ReportSection -Title 'Sign-in methods (MFA)' -Type Table -Data $methods
            New-ReportSection -Title 'Admin roles' -Type Table -Data $roles
            New-ReportSection -Title 'Who can access this mailbox (delegates)' -Type Table -Data $delegates
            New-ReportSection -Title 'Inbox rules' -Type Table -Data $rules
            New-ReportSection -Title 'Teams' -Type Table -Data $teams
            New-ReportSection -Title 'Groups' -Type Table -Data $groups
            New-ReportSection -Title 'Devices (Entra ID)' -Type Table -Data $devices
            New-ReportSection -Title 'Phones and tablets using the mailbox' -Type Table -Data $mobile
            New-ReportSection -Title 'Recent sign-ins' -Type Table -Data $signIns -Note $signInNote
        )

        # ---------- Show on screen ----------
        Write-Title "USER: $($user['displayName'])"
        Show-KeyValue $account
        Write-Title "STORAGE"
        Show-Usage $storage
        if ($exoOk -and $mbx) {
            Write-Host ""
            foreach ($k in 'Exchange license plan','Archive mailbox (extra storage)','Auto-expanding archive','Exchange Online Archiving license','Forwarding') { Write-Host ("  {0,-36} {1}" -f $k, $mbxInfo[$k]) }
        }
        Write-Title "LICENSES ($($licRows.Count))"
        foreach ($l in $licRows) {
            $via = if ($l.'How assigned' -like 'Automatic*') { "Automatic via group: $($l.'Through group')" } else { $l.'How assigned' }
            Write-Host "  - $($l.License)  [$via]  $(if ($l.Error) { 'ERROR: ' + $l.Error })" -ForegroundColor $(if ($l.Error) { 'Red' } else { 'Gray' })
        }
        Write-Title "LICENSE CHANGE HISTORY ($($licHistory.Count))"
        if ($licHistory.Count) {
            $licHistory | Select-Object -First 5 | ForEach-Object { Write-Host ("  {0}  {1}" -f $_.Date, $_.Change); Write-Host ("                    by {0}  ({1})" -f $_.'Changed by', $_.How) -ForegroundColor DarkGray }
            if ($licHistory.Count -gt 5) { Write-Host "  ... and $($licHistory.Count - 5) more in the report" -ForegroundColor DarkGray }
        } else { Write-Host "  No license changes found in the available audit history." -ForegroundColor DarkGray }
        foreach ($n in $hist.Notes) { Write-Host "  Note: $n" -ForegroundColor Yellow }
        Write-Host ("`n  Groups: {0}   Teams: {1}   Devices: {2}   Delegates: {3}   Inbox rules: {4}" -f $groups.Count, $teams.Count, $devices.Count, $delegates.Count, $rules.Count)
        if ($signIns.Count) {
            Write-Title "LAST 5 SIGN-INS"
            $signIns | Select-Object -First 5 | ForEach-Object { Write-Host ("  {0}  {1,-28} {2}" -f $_.Time, $_.App, $_.Result) -ForegroundColor $(if ($_.Status -eq 'Warning') { 'Yellow' } else { 'Gray' }) }
        }
        Show-Findings $findings

        # ---------- Save the report (always) ----------
        Save-ToolkitReport -Tool 'UserInfo' -Title 'User Information Report' -Subject $upn -Tenant $tenant -Findings $findings -Sections $sections -Format Word -Landscape

        $UserPrincipalName = $null
        $again = Read-YesNo "`nCheck another user?"
    } while ($again)
}
catch {
    Write-Host "`nSomething went wrong: $($_.Exception.Message)" -ForegroundColor Red
}
finally {
    try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch {}
    try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null } catch {}
    Wait-BeforeExit
}
