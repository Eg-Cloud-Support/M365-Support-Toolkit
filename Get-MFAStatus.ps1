<#
.SYNOPSIS
    Get-MFAStatus.ps1 - Lists every user and whether MFA is registered, highlights admins without MFA, and checks if MFA is actually enforced.
.DESCRIPTION
    READ-ONLY. This script does NOT change anything in your tenant.
    Export   : Excel workbook (Summary, All users, Users without MFA, Admins)
    Role     : Global Reader (or Security Reader + Reports Reader)
    Modules  : Microsoft.Graph (the script offers to install what is missing)
    How to run: Right-click the file > Run with PowerShell
.NOTES
    Version 1.0 - M365 Support Toolkit - Designed by Khaled Wefky
#>

#region ================= Shared helpers (M365 Support Toolkit) =================
# You don't need to change anything in this section.
$Script:ReportFolder = Join-Path ([Environment]::GetFolderPath('Desktop')) 'M365 Toolkit Reports'
try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch {}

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
    Write-Host ("=" * 64) -ForegroundColor DarkCyan
    Write-Host "  $Text" -ForegroundColor Cyan
    Write-Host ("=" * 64) -ForegroundColor DarkCyan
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

function Confirm-Modules {
    param([string[]]$Names)
    $missing = @($Names | Where-Object { -not (Get-Module -ListAvailable -Name $_) })
    if ($missing.Count -eq 0) { return $true }
    Write-Host ""
    Write-Host "  This script needs these PowerShell modules: $($missing -join ', ')" -ForegroundColor Yellow
    if (Read-YesNo "  Install them now for your account only? (one time, no admin rights needed)") {
        foreach ($m in $missing) {
            try {
                Write-Host "  Installing $m ... please wait" -ForegroundColor Cyan
                Install-Module -Name $m -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
            } catch {
                Write-Host "  Could not install $m : $($_.Exception.Message)" -ForegroundColor Red
                return $false
            }
        }
        return $true
    }
    Write-Host "  You can install them later with: Install-Module $($missing -join ',') -Scope CurrentUser" -ForegroundColor Yellow
    return $false
}

function Get-ReportPath {
    param([string]$BaseName, [string]$Extension)
    if (-not (Test-Path $Script:ReportFolder)) { New-Item -ItemType Directory -Path $Script:ReportFolder -Force | Out-Null }
    $safe = ($BaseName -replace '[\\/:*?"<>|@\s]', '_')
    Join-Path $Script:ReportFolder ("{0}_{1:yyyy-MM-dd_HHmmss}.{2}" -f $safe, (Get-Date), $Extension)
}

function ConvertTo-PlainText {
    param($Value)
    if ($null -eq $Value) { return '' }
    if ($Value -is [System.Array] -or $Value -is [System.Collections.IList]) {
        return (@($Value) | ForEach-Object { [string]$_ }) -join '; '
    }
    return [string]$Value
}

function ConvertTo-HtmlSafe {
    param($Value)
    [System.Net.WebUtility]::HtmlEncode((ConvertTo-PlainText $Value))
}

function ConvertTo-FlatObject {
    # Turns lists inside objects into readable text so Excel shows them nicely
    param($InputObject)
    foreach ($o in @($InputObject)) {
        $h = [ordered]@{}
        foreach ($p in $o.PSObject.Properties) { $h[$p.Name] = ConvertTo-PlainText $p.Value }
        [pscustomobject]$h
    }
}

function New-ReportSection {
    param([string]$Title, [ValidateSet('KeyValue','Table','Text')][string]$Type, $Data, [string]$Note)
    [pscustomobject]@{ Title = $Title; Type = $Type; Data = $Data; Note = $Note }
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

function New-ReportHtml {
    param([string]$Title, [string]$Subject, [string]$Tenant, $Findings, $Sections)
    $sb = New-Object System.Text.StringBuilder
    $date = Get-Date -Format 'dd MMM yyyy, HH:mm'
    [void]$sb.Append(@"
<html><head><meta charset="utf-8"><title>$(ConvertTo-HtmlSafe $Title)</title>
<style>
body{font-family:'Segoe UI',Calibri,Arial,sans-serif;font-size:10.5pt;color:#1F2937;}
h1{font-size:22pt;color:#E60000;margin:0 0 2pt 0;}
h2{font-size:13pt;color:#111827;border-bottom:2pt solid #E60000;padding-bottom:3pt;margin:18pt 0 8pt 0;}
p.meta{color:#6B7280;font-size:9.5pt;margin:0 0 12pt 0;}
table{border-collapse:collapse;width:100%;margin-bottom:8pt;}
th{background:#1F2937;color:#FFFFFF;text-align:left;padding:5pt 7pt;font-size:9.5pt;border:1pt solid #1F2937;}
td{padding:5pt 7pt;border:1pt solid #D1D5DB;font-size:9.5pt;vertical-align:top;}
td.key{background:#F3F4F6;font-weight:bold;width:32%;}
td.num{font-size:18pt;font-weight:bold;text-align:center;}
p.note{color:#6B7280;font-size:9pt;font-style:italic;}
p.footer{color:#9CA3AF;font-size:8.5pt;margin-top:24pt;border-top:1pt solid #E5E7EB;padding-top:6pt;}
</style></head><body>
<h1>$(ConvertTo-HtmlSafe $Title)</h1>
<p class="meta"><b>$(ConvertTo-HtmlSafe $Subject)</b>&nbsp;&nbsp;|&nbsp;&nbsp;Tenant: $(ConvertTo-HtmlSafe $Tenant)&nbsp;&nbsp;|&nbsp;&nbsp;Generated: $date</p>
"@)

    # Score boxes
    $f = @($Findings)
    $nC = @($f | Where-Object Level -eq 'Critical').Count
    $nW = @($f | Where-Object Level -eq 'Warning').Count
    $nH = @($f | Where-Object Level -eq 'Healthy').Count
    [void]$sb.Append("<table><tr>")
    [void]$sb.Append("<td class='num' style='$(Get-StatusStyle 'Critical')'>$nC<br><span style='font-size:9pt'>Critical</span></td>")
    [void]$sb.Append("<td class='num' style='$(Get-StatusStyle 'Warning')'>$nW<br><span style='font-size:9pt'>Warning</span></td>")
    [void]$sb.Append("<td class='num' style='$(Get-StatusStyle 'Healthy')'>$nH<br><span style='font-size:9pt'>Healthy</span></td>")
    [void]$sb.Append("</tr></table>")

    if ($f.Count -gt 0) {
        [void]$sb.Append("<h2>Findings</h2><table><tr><th style='width:14%'>Status</th><th>Finding</th></tr>")
        foreach ($x in $f) {
            [void]$sb.Append("<tr><td style='$(Get-StatusStyle $x.Level)'>$($x.Level)</td><td>$(ConvertTo-HtmlSafe $x.Text)</td></tr>")
        }
        [void]$sb.Append("</table>")
    }

    foreach ($s in @($Sections)) {
        [void]$sb.Append("<h2>$(ConvertTo-HtmlSafe $s.Title)</h2>")
        switch ($s.Type) {
            'Text' { [void]$sb.Append("<p>$(ConvertTo-HtmlSafe $s.Data)</p>") }
            'KeyValue' {
                [void]$sb.Append("<table>")
                if ($s.Data -is [System.Collections.IDictionary]) {
                    foreach ($k in $s.Data.Keys) { [void]$sb.Append("<tr><td class='key'>$(ConvertTo-HtmlSafe $k)</td><td>$(ConvertTo-HtmlSafe $s.Data[$k])</td></tr>") }
                } else {
                    foreach ($p in $s.Data.PSObject.Properties) { [void]$sb.Append("<tr><td class='key'>$(ConvertTo-HtmlSafe $p.Name)</td><td>$(ConvertTo-HtmlSafe $p.Value)</td></tr>") }
                }
                [void]$sb.Append("</table>")
            }
            'Table' {
                $rows = @($s.Data | Where-Object { $null -ne $_ })
                if ($rows.Count -eq 0) {
                    [void]$sb.Append("<p class='note'>No items found.</p>")
                } else {
                    $cols = @($rows[0].PSObject.Properties.Name)
                    [void]$sb.Append("<table><tr>")
                    foreach ($c in $cols) { [void]$sb.Append("<th>$(ConvertTo-HtmlSafe $c)</th>") }
                    [void]$sb.Append("</tr>")
                    foreach ($r in $rows) {
                        [void]$sb.Append("<tr>")
                        foreach ($c in $cols) {
                            $v = $r.$c
                            $style = ''
                            if ($c -eq 'Status') { $style = Get-StatusStyle ([string]$v) }
                            [void]$sb.Append("<td style='$style'>$(ConvertTo-HtmlSafe $v)</td>")
                        }
                        [void]$sb.Append("</tr>")
                    }
                    [void]$sb.Append("</table>")
                }
            }
        }
        if ($s.Note) { [void]$sb.Append("<p class='note'>$(ConvertTo-HtmlSafe $s.Note)</p>") }
    }
    [void]$sb.Append("<p class='footer'>Generated by M365 Support Toolkit &nbsp;|&nbsp; Designed by Khaled Wefky</p></body></html>")
    $sb.ToString()
}

function Export-WordReport {
    param([string]$BaseName, [string]$Title, [string]$Subject, [string]$Tenant, $Findings, $Sections, [switch]$Landscape)
    $html = New-ReportHtml -Title $Title -Subject $Subject -Tenant $Tenant -Findings $Findings -Sections $Sections
    $htmlPath = Get-ReportPath -BaseName $BaseName -Extension 'html'
    [System.IO.File]::WriteAllText($htmlPath, $html, (New-Object System.Text.UTF8Encoding($true)))
    $docxPath = [System.IO.Path]::ChangeExtension($htmlPath, 'docx')
    $word = $null
    try {
        Write-Host "  Creating the Word document..." -ForegroundColor Cyan
        $word = New-Object -ComObject Word.Application -ErrorAction Stop
        $word.Visible = $false
        $word.DisplayAlerts = 0
        $doc = $word.Documents.Open($htmlPath)
        try { $doc.ActiveWindow.View.Type = 3 } catch {}
        if ($Landscape) { $doc.PageSetup.Orientation = 1 }
        $doc.PageSetup.TopMargin = 45; $doc.PageSetup.BottomMargin = 45
        $doc.PageSetup.LeftMargin = 45; $doc.PageSetup.RightMargin = 45
        $doc.SaveAs2($docxPath, 16)
        $doc.Close($false)
        Remove-Item $htmlPath -Force -ErrorAction SilentlyContinue
        return $docxPath
    } catch {
        Write-Host "  Microsoft Word was not found on this PC, so the report was saved as a web page." -ForegroundColor Yellow
        Write-Host "  It opens in any browser, and you can also open it with Word later." -ForegroundColor Yellow
        return $htmlPath
    } finally {
        if ($word) {
            try { $word.Quit() } catch {}
            try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) } catch {}
        }
    }
}

function Export-ExcelReport {
    # $Sheets = [ordered]@{ 'Sheet name' = $data; ... }
    param([string]$BaseName, [System.Collections.IDictionary]$Sheets, [string]$Title, [string]$Tenant)
    if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
        Write-Host "  Excel export uses the free 'ImportExcel' module (Excel itself is not required)." -ForegroundColor Cyan
        [void](Confirm-Modules -Names @('ImportExcel'))
    }
    if (Get-Module -ListAvailable -Name ImportExcel) {
        Import-Module ImportExcel -ErrorAction Stop
        $path = Get-ReportPath -BaseName $BaseName -Extension 'xlsx'
        $ct = @(
            New-ConditionalText -Text 'Critical' -ConditionalTextColor DarkRed       -BackgroundColor MistyRose
            New-ConditionalText -Text 'Warning'  -ConditionalTextColor DarkGoldenrod -BackgroundColor LemonChiffon
            New-ConditionalText -Text 'Healthy'  -ConditionalTextColor DarkGreen     -BackgroundColor Honeydew
        )
        $i = 0
        foreach ($name in $Sheets.Keys) {
            $i++
            $data = @($Sheets[$name] | Where-Object { $null -ne $_ })
            if ($data.Count -eq 0) { $data = @([pscustomobject]@{ Result = 'No items found' }) }
            $tbl = 'T' + $i + '_' + ($name -replace '[^A-Za-z0-9]', '')
            ConvertTo-FlatObject $data | Export-Excel -Path $path -WorksheetName $name -TableName $tbl -TableStyle Medium2 -AutoSize -FreezeTopRow -ConditionalText $ct
        }
        [pscustomobject][ordered]@{
            'Report'       = $Title
            'Tenant'       = $Tenant
            'Generated'    = (Get-Date -Format 'dd MMM yyyy, HH:mm')
            'Generated by' = 'M365 Support Toolkit - Designed by Khaled Wefky'
        } | Export-Excel -Path $path -WorksheetName 'About' -AutoSize
        return $path
    }
    # Fallback: CSV files
    Write-Host "  Saving as CSV files instead (they open in Excel)." -ForegroundColor Yellow
    $first = $null
    foreach ($name in $Sheets.Keys) {
        $p = Get-ReportPath -BaseName "$BaseName-$name" -Extension 'csv'
        ConvertTo-FlatObject @($Sheets[$name]) | Export-Csv -Path $p -NoTypeInformation -Encoding UTF8
        if (-not $first) { $first = $p }
    }
    return $first
}

function Show-ExportDone {
    param([string]$Path)
    if (-not $Path) { return }
    Write-Host "  Saved: $Path" -ForegroundColor Green
    if (Read-YesNo "  Open it now?") { Invoke-Item $Path }
}

function Get-TenantName {
    try { $o = Get-MgOrganization -ErrorAction Stop | Select-Object -First 1; if ($o.DisplayName) { return $o.DisplayName } } catch {}
    return 'Unknown tenant'
}

$Script:LicenseNames = @{
    'SPE_E3'='Microsoft 365 E3'; 'SPE_E5'='Microsoft 365 E5'; 'SPE_F1'='Microsoft 365 F3'
    'SPB'='Microsoft 365 Business Premium'; 'O365_BUSINESS_PREMIUM'='Microsoft 365 Business Standard'
    'O365_BUSINESS_ESSENTIALS'='Microsoft 365 Business Basic'; 'O365_BUSINESS'='Microsoft 365 Apps for business'
    'OFFICESUBSCRIPTION'='Microsoft 365 Apps for enterprise'; 'ENTERPRISEPACK'='Office 365 E3'
    'ENTERPRISEPREMIUM'='Office 365 E5'; 'STANDARDPACK'='Office 365 E1'; 'DESKLESSPACK'='Office 365 F3'
    'EXCHANGESTANDARD'='Exchange Online (Plan 1)'; 'EXCHANGEENTERPRISE'='Exchange Online (Plan 2)'
    'EXCHANGEDESKLESS'='Exchange Online Kiosk'; 'Microsoft_365_Copilot'='Microsoft 365 Copilot'
    'POWER_BI_PRO'='Power BI Pro'; 'POWER_BI_STANDARD'='Power BI (free)'; 'FLOW_FREE'='Power Automate (free)'
    'TEAMS_EXPLORATORY'='Teams Exploratory'; 'AAD_PREMIUM'='Entra ID P1'; 'AAD_PREMIUM_P2'='Entra ID P2'
    'EMS'='Enterprise Mobility + Security E3'; 'EMSPREMIUM'='Enterprise Mobility + Security E5'
    'INTUNE_A'='Intune Plan 1'; 'VISIOCLIENT'='Visio Plan 2'; 'PROJECTPROFESSIONAL'='Project Plan 3'
    'MCOEV'='Teams Phone Standard'; 'MCOMEETADV'='Teams Audio Conferencing'; 'Microsoft_Teams_Premium'='Teams Premium'
    'Microsoft_Teams_Rooms_Pro'='Teams Rooms Pro'; 'WINDOWS_STORE'='Windows Store for Business'
}
function Get-LicenseName { param([string]$Sku) if ($Script:LicenseNames[$Sku]) { $Script:LicenseNames[$Sku] } else { $Sku } }
#endregion ======================================================================


function Get-MethodShortName {
    param([string]$Name)
    switch ($Name) {
        'password'                    { 'Password' }
        'microsoftAuthenticatorPush'  { 'Authenticator (push)' }
        'microsoftAuthenticatorPasswordless' { 'Authenticator (passwordless)' }
        'softwareOneTimePasscode'     { 'Authenticator app (code)' }
        'mobilePhone'                 { 'Phone (SMS / call)' }
        'alternateMobilePhone'        { 'Alternate phone' }
        'officePhone'                 { 'Office phone' }
        'fido2SecurityKey'            { 'FIDO2 / passkey' }
        'passKeyDeviceBound'          { 'Passkey' }
        'passKeyDeviceBoundAuthenticator' { 'Passkey (Authenticator)' }
        'windowsHelloForBusiness'     { 'Windows Hello' }
        'email'                       { 'Email (reset only)' }
        'temporaryAccessPass'         { 'Temporary Access Pass' }
        'microsoftAuthenticatorAuthenticationMethod' { 'Microsoft Authenticator' }
        'phoneAuthenticationMethod'   { 'Phone (SMS / call)' }
        'fido2AuthenticationMethod'   { 'FIDO2 / passkey' }
        'windowsHelloForBusinessAuthenticationMethod' { 'Windows Hello' }
        'softwareOathAuthenticationMethod' { 'Authenticator app (code)' }
        'emailAuthenticationMethod'   { 'Email (reset only)' }
        'passwordAuthenticationMethod' { 'Password' }
        'temporaryAccessPassAuthenticationMethod' { 'Temporary Access Pass' }
        default                       { $Name }
    }
}

try {
    Write-Title "M365 SUPPORT TOOLKIT  |  MFA Status"
    $mods = @('Microsoft.Graph.Authentication','Microsoft.Graph.Users','Microsoft.Graph.Reports','Microsoft.Graph.Identity.SignIns','Microsoft.Graph.Identity.DirectoryManagement')
    if (-not (Confirm-Modules -Names $mods)) { return }

    Write-Host "`nConnecting to Microsoft 365... (sign in with an admin account)" -ForegroundColor Cyan
    Connect-MgGraph -Scopes "User.Read.All","UserAuthenticationMethod.Read.All","AuditLog.Read.All","Policy.Read.All","RoleManagement.Read.Directory","Organization.Read.All" -NoWelcome -ErrorAction Stop
    $tenant = Get-TenantName
    Write-Host "Connected to: $tenant" -ForegroundColor Green
    $findings = @()

    # ---------- Is MFA enforced? ----------
    $secDefaults = $null; $caCount = $null
    try { $secDefaults = (Get-MgPolicyIdentitySecurityDefaultEnforcementPolicy -ErrorAction Stop).IsEnabled } catch {}
    try { $caCount = @(Get-MgIdentityConditionalAccessPolicy -All -ErrorAction Stop | Where-Object { $_.State -eq 'enabled' }).Count } catch {}

    # ---------- Users ----------
    Write-Host "`nReading users... please wait." -ForegroundColor Cyan
    $users = @(Get-MgUser -All -Property Id,DisplayName,UserPrincipalName,AccountEnabled,UserType,Department -ErrorAction Stop)

    # ---------- Admins ----------
    $adminRoles = @{}
    try {
        foreach ($r in (Get-MgDirectoryRole -All -ErrorAction Stop)) {
            foreach ($m in (Get-MgDirectoryRoleMember -DirectoryRoleId $r.Id -All -ErrorAction SilentlyContinue)) {
                if (-not $adminRoles[$m.Id]) { $adminRoles[$m.Id] = @() }
                $adminRoles[$m.Id] += $r.DisplayName
            }
        }
    } catch {}

    # ---------- MFA registration ----------
    $reg = @{}; $usedReport = $false
    try {
        foreach ($d in (Get-MgReportAuthenticationMethodUserRegistrationDetail -All -ErrorAction Stop)) { $reg[$d.Id] = $d }
        $usedReport = $true
        Write-Host "Using the Microsoft registration report (fast mode)." -ForegroundColor DarkGray
    } catch {
        Write-Host "Registration report not available (needs Entra ID P1). Checking users one by one - this can take a while..." -ForegroundColor Yellow
    }

    $rows = @(); $i = 0
    foreach ($u in $users) {
        $i++
        Write-Progress -Activity "Checking MFA" -Status "$i of $($users.Count): $($u.UserPrincipalName)" -PercentComplete (($i / [math]::Max($users.Count,1)) * 100)
        $methods = @(); $default = ''; $sspr = ''; $pwdless = ''
        if ($usedReport) {
            $d = $reg[$u.Id]
            if ($d) {
                $methods = @($d.MethodsRegistered | ForEach-Object { Get-MethodShortName $_ })
                $default = Get-MethodShortName $d.DefaultMfaMethod
                $sspr = $(if ($d.IsSsprRegistered) { 'Yes' } else { 'No' })
                $pwdless = $(if ($d.IsPasswordlessCapable) { 'Yes' } else { 'No' })
            }
        } elseif ($u.AccountEnabled) {
            try {
                $methods = @(Get-MgUserAuthenticationMethod -UserId $u.Id -ErrorAction Stop | ForEach-Object { Get-MethodShortName (($_.AdditionalProperties['@odata.type']) -replace '#microsoft.graph.', '') })
            } catch { $methods = @('Could not read') }
        }
        $strong = @($methods | Where-Object { $_ -notin 'Password','Email (reset only)','Could not read' })
        $hasMfa = $strong.Count -gt 0
        $isAdmin = [bool]$adminRoles[$u.Id]

        $status = 'Healthy'
        if (-not $u.AccountEnabled) { $status = 'Info' }
        elseif (-not $hasMfa -and $isAdmin) { $status = 'Critical' }
        elseif (-not $hasMfa) { $status = 'Warning' }

        $rows += [pscustomobject][ordered]@{
            'Display name'        = $u.DisplayName
            'UPN'                 = $u.UserPrincipalName
            'Department'          = $u.Department
            'User type'           = $u.UserType
            'Account enabled'     = $u.AccountEnabled
            'Admin'               = $(if ($isAdmin) { 'Yes' } else { 'No' })
            'Admin roles'         = (@($adminRoles[$u.Id]) -join '; ')
            'MFA registered'      = $(if ($hasMfa) { 'Yes' } else { 'No' })
            'Methods'             = ($methods -join '; ')
            'Default MFA method'  = $default
            'Password reset (SSPR) registered' = $sspr
            'Passwordless capable' = $pwdless
            'Status'              = $status
        }
    }
    Write-Progress -Activity "Checking MFA" -Completed
    $rows = @($rows | Sort-Object @{Expression={ @{Critical=0;Warning=1;Healthy=2;Info=3}[$_.Status] }}, 'Display name')

    $active   = @($rows | Where-Object { $_.'Account enabled' })
    $noMfa    = @($active | Where-Object { $_.'MFA registered' -eq 'No' })
    $admins   = @($rows | Where-Object { $_.Admin -eq 'Yes' })
    $adminNo  = @($admins | Where-Object { $_.'MFA registered' -eq 'No' -and $_.'Account enabled' })
    $pct      = if ($active.Count) { [math]::Round((($active.Count - $noMfa.Count) / $active.Count) * 100) } else { 0 }

    # ---------- Findings ----------
    if ($adminNo.Count) { $findings += New-Finding Critical "$($adminNo.Count) ADMIN account(s) have no MFA. Fix these first - they are the biggest risk." }
    if ($noMfa.Count)   { $findings += New-Finding Warning "$($noMfa.Count) of $($active.Count) active users have no MFA method registered." }
    if ($secDefaults -eq $false -and $caCount -eq 0) { $findings += New-Finding Critical 'MFA is NOT enforced: Security Defaults are off and there are no enabled Conditional Access policies.' }
    elseif ($secDefaults -eq $true) { $findings += New-Finding Healthy 'Security Defaults are ON - MFA is enforced for all users.' }
    elseif ($caCount -gt 0) { $findings += New-Finding Info "$caCount Conditional Access policy(ies) are enabled. Make sure one of them requires MFA for all users." }
    if (-not $noMfa.Count -and -not $adminNo.Count) { $findings += New-Finding Healthy 'All active users have MFA registered.' }

    $summary = @(
        [pscustomobject][ordered]@{ 'Metric' = 'Active users';                   'Value' = $active.Count }
        [pscustomobject][ordered]@{ 'Metric' = 'Active users with MFA';          'Value' = ($active.Count - $noMfa.Count) }
        [pscustomobject][ordered]@{ 'Metric' = 'Active users WITHOUT MFA';       'Value' = $noMfa.Count }
        [pscustomobject][ordered]@{ 'Metric' = 'MFA coverage';                   'Value' = "$pct%" }
        [pscustomobject][ordered]@{ 'Metric' = 'Admin accounts';                 'Value' = $admins.Count }
        [pscustomobject][ordered]@{ 'Metric' = 'Admins WITHOUT MFA';             'Value' = $adminNo.Count }
        [pscustomobject][ordered]@{ 'Metric' = 'Security Defaults';              'Value' = $(if ($null -eq $secDefaults) { 'Could not read' } elseif ($secDefaults) { 'On' } else { 'Off' }) }
        [pscustomobject][ordered]@{ 'Metric' = 'Enabled Conditional Access policies'; 'Value' = $(if ($null -eq $caCount) { 'Could not read' } else { $caCount }) }
    )

    # ---------- Show on screen ----------
    Write-Title "MFA SUMMARY"
    $summary | Format-Table -AutoSize
    if ($adminNo.Count) {
        Write-Host "  Admins without MFA:" -ForegroundColor Red
        $adminNo | ForEach-Object { Write-Host "   - $($_.UPN)  ($($_.'Admin roles'))" -ForegroundColor Red }
    }
    if ($noMfa.Count) {
        Write-Host "`n  Users without MFA (first 20):" -ForegroundColor Yellow
        $noMfa | Select-Object -First 20 | ForEach-Object { Write-Host "   - $($_.UPN)" -ForegroundColor Yellow }
        if ($noMfa.Count -gt 20) { Write-Host "   ... and $($noMfa.Count - 20) more (all of them are in the export)" -ForegroundColor DarkGray }
    }
    Show-Findings $findings
    Write-Host "`n  Note: this shows who has REGISTERED MFA. Enforcement comes from Security Defaults or Conditional Access." -ForegroundColor DarkGray

    # ---------- Export ----------
    Write-Host ""
    if (Read-YesNo "Export the full report to Excel?") {
        $sheets = [ordered]@{
            'Summary'           = $summary
            'Users Without MFA' = $noMfa
            'Admins'            = $admins
            'All Users'         = $rows
            'Findings'          = @($findings | ForEach-Object { [pscustomobject][ordered]@{ 'Status' = $_.Level; 'Finding' = $_.Text } })
        }
        $file = Export-ExcelReport -BaseName 'MFAStatus' -Sheets $sheets -Title 'MFA Status Report' -Tenant $tenant
        Show-ExportDone $file
    }
}
catch {
    Write-Host "`nSomething went wrong: $($_.Exception.Message)" -ForegroundColor Red
}
finally {
    try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch {}
    Wait-BeforeExit
}
