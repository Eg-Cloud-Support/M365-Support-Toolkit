<#
.SYNOPSIS
    Check-DomainDNS.ps1 - Checks a domain's email DNS records for Microsoft 365: MX, SPF, DKIM, DMARC, and Autodiscover.
.DESCRIPTION
    READ-ONLY. It only reads public DNS. No sign-in and no admin role needed.
    Export   : Word report (falls back to a web page if Word is not installed)
    Modules  : None (uses the built-in Windows DNS tools)
    How to run: Right-click the file > Run with PowerShell
.NOTES
    Version 1.0 - M365 Support Toolkit - Designed by Khaled Wefky
#>
param([string]$Domain)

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


$Script:DnsServer = '8.8.8.8'   # public DNS, so results match what the internet sees

function Resolve-Record {
    param([string]$Name, [string]$Type)
    $r = $null
    try { $r = Resolve-DnsName -Name $Name -Type $Type -Server $Script:DnsServer -DnsOnly -ErrorAction Stop } catch {
        try { $r = Resolve-DnsName -Name $Name -Type $Type -DnsOnly -ErrorAction Stop } catch {}
    }
    @($r | Where-Object { $_.Type -eq $Type })
}

function Get-TxtRecords {
    param([string]$Name)
    @(Resolve-Record -Name $Name -Type TXT | ForEach-Object { (@($_.Strings) -join '') })
}

function Get-SpfLookupCount {
    param([string]$Name, [int]$Depth = 0)
    if ($Depth -gt 8) { return 0 }
    $spf = Get-TxtRecords $Name | Where-Object { $_ -like 'v=spf1*' } | Select-Object -First 1
    if (-not $spf) { return 0 }
    $count = 0
    foreach ($t in ($spf -split '\s+')) {
        if ($t -match '^[+\-~?]?(include:|redirect=)(.+)$') { $count++; $count += Get-SpfLookupCount -Name $Matches[2] -Depth ($Depth + 1) }
        elseif ($t -match '^[+\-~?]?(a|mx|ptr|exists)([:/].*)?$') { $count++ }
    }
    $count
}

try {
    Write-Title "M365 SUPPORT TOOLKIT  |  Domain DNS Check"

    do {
        $again = $true
        if (-not $Domain) { $Domain = ([string](Read-Host "`nEnter the domain (example: contoso.com)")).Trim().ToLower() }
        $Domain = ($Domain -replace '^https?://', '' -replace '^.*@', '' -replace '/.*$', '').Trim()
        if (-not $Domain) { continue }
        Write-Host "Checking $Domain ..." -ForegroundColor Cyan

        $records  = @()
        $findings = @()
        function Add-Row { param($Record, $Status, $Value, $Advice)
            $script:records += [pscustomobject][ordered]@{ 'Record' = $Record; 'Status' = $Status; 'Value found' = $Value; 'What to do' = $Advice } }

        # ---------- MX ----------
        $mx = @(Resolve-Record -Name $Domain -Type MX | Sort-Object Preference)
        if (-not $mx.Count) {
            $any = Resolve-Record -Name $Domain -Type SOA
            if (-not $any.Count -and -not (Resolve-Record -Name $Domain -Type NS).Count) {
                Write-Host "The domain '$Domain' does not exist in public DNS. Check the spelling." -ForegroundColor Red
                $Domain = $null; continue
            }
            Add-Row 'MX' 'Critical' 'No MX record' 'Add the MX record from Microsoft 365 admin center > Settings > Domains. Without it, no email can be received.'
            $findings += New-Finding Critical 'No MX record - this domain cannot receive email.'
        } else {
            $mxText = ($mx | ForEach-Object { "$($_.Preference) $($_.NameExchange)" }) -join ' | '
            if ($mx[0].NameExchange -like '*.mail.protection.outlook.com') {
                Add-Row 'MX' 'Healthy' $mxText 'Email is delivered directly to Microsoft 365.'
                $findings += New-Finding Healthy 'MX points to Microsoft 365.'
            } else {
                Add-Row 'MX' 'Info' $mxText 'Email goes to another server first (for example a spam filter or another provider). This is fine if it is planned.'
                $findings += New-Finding Info "MX does not point directly to Microsoft 365 ($($mx[0].NameExchange))."
            }
        }

        # ---------- SPF ----------
        $spf = @(Get-TxtRecords $Domain | Where-Object { $_ -like 'v=spf1*' })
        if ($spf.Count -eq 0) {
            Add-Row 'SPF' 'Critical' 'No SPF record' 'Add a TXT record: v=spf1 include:spf.protection.outlook.com -all'
            $findings += New-Finding Critical 'No SPF record - emails from this domain may go to spam or be rejected.'
        } elseif ($spf.Count -gt 1) {
            Add-Row 'SPF' 'Critical' ($spf -join ' | ') 'There must be only ONE SPF record. Merge them into a single TXT record.'
            $findings += New-Finding Critical "There are $($spf.Count) SPF records. Having more than one makes SPF fail."
        } else {
            $s = $spf[0]; $st = 'Healthy'; $adv = @()
            if ($s -notmatch 'include:spf\.protection\.outlook\.com') { $st = 'Warning'; $adv += 'Add include:spf.protection.outlook.com so Microsoft 365 is allowed to send.' }
            if ($s -match '\+all') { $st = 'Critical'; $adv += '+all allows ANYONE to send as your domain. Change it to -all or ~all.' }
            elseif ($s -match '\?all') { if ($st -eq 'Healthy') { $st = 'Warning' }; $adv += '?all gives no protection. Use -all or ~all.' }
            elseif ($s -notmatch '[\-~]all') { if ($st -eq 'Healthy') { $st = 'Warning' }; $adv += 'The record should end with -all or ~all.' }
            $lookups = Get-SpfLookupCount $Domain
            if ($lookups -gt 10) { $st = 'Critical'; $adv += "SPF uses $lookups DNS lookups (limit is 10). SPF will fail - remove some include: entries." }
            if (-not $adv) { $adv += "SPF looks good ($lookups of 10 DNS lookups used)." }
            Add-Row 'SPF' $st $s ($adv -join ' ')
            $findings += New-Finding $st "SPF: $($adv -join ' ')"
        }

        # ---------- DKIM ----------
        $dkimOk = 0; $dkimVals = @()
        foreach ($sel in 'selector1', 'selector2') {
            $c = Resolve-Record -Name "$sel._domainkey.$Domain" -Type CNAME | Select-Object -First 1
            if ($c) {
                $dkimVals += "$sel -> $($c.NameHost)"
                if ($c.NameHost -match 'onmicrosoft\.com$|dkim\.mail\.microsoft$') { $dkimOk++ }
            }
        }
        if ($dkimOk -eq 2) {
            Add-Row 'DKIM' 'Healthy' ($dkimVals -join ' | ') 'Both Microsoft 365 DKIM records exist. Make sure DKIM signing is enabled in Microsoft Defender > Email authentication.'
            $findings += New-Finding Healthy 'DKIM records for Microsoft 365 are published.'
        } else {
            Add-Row 'DKIM' 'Warning' $(if ($dkimVals) { $dkimVals -join ' | ' } else { 'No Microsoft 365 DKIM records' }) 'Publish the selector1 and selector2 CNAME records shown in Microsoft Defender > Email & collaboration > Policies > Email authentication settings > DKIM, then enable signing.'
            $findings += New-Finding Warning 'DKIM for Microsoft 365 is not fully set up.'
        }

        # ---------- DMARC ----------
        $dmarc = @(Get-TxtRecords "_dmarc.$Domain" | Where-Object { $_ -like 'v=DMARC1*' })
        if (-not $dmarc.Count) {
            Add-Row 'DMARC' 'Warning' 'No DMARC record' "Start with a TXT record at _dmarc.$Domain : v=DMARC1; p=none; rua=mailto:dmarc@$Domain - then move to quarantine/reject."
            $findings += New-Finding Warning 'No DMARC record - others can more easily spoof this domain.'
        } else {
            $d = $dmarc[0]
            $p = if ($d -match 'p=\s*(\w+)') { $Matches[1].ToLower() } else { '' }
            switch ($p) {
                'reject'     { Add-Row 'DMARC' 'Healthy' $d 'Best protection: spoofed emails are rejected.'; $findings += New-Finding Healthy 'DMARC policy is reject.' }
                'quarantine' { Add-Row 'DMARC' 'Healthy' $d 'Good: spoofed emails go to junk. Move to p=reject when ready.'; $findings += New-Finding Healthy 'DMARC policy is quarantine.' }
                default      { Add-Row 'DMARC' 'Warning' $d 'p=none only monitors. Change to p=quarantine, then p=reject.'; $findings += New-Finding Warning 'DMARC is in monitor mode only (p=none).' }
            }
        }

        # ---------- Autodiscover ----------
        $ad = Resolve-Record -Name "autodiscover.$Domain" -Type CNAME | Select-Object -First 1
        if ($ad -and $ad.NameHost -like 'autodiscover.outlook.com') {
            Add-Row 'Autodiscover' 'Healthy' "autodiscover -> $($ad.NameHost)" 'Outlook can find the mailbox settings automatically.'
        } elseif ($ad) {
            Add-Row 'Autodiscover' 'Warning' "autodiscover -> $($ad.NameHost)" 'Should point to autodiscover.outlook.com for Microsoft 365.'
            $findings += New-Finding Warning 'Autodiscover does not point to Microsoft 365. Outlook setup may fail.'
        } else {
            Add-Row 'Autodiscover' 'Warning' 'No CNAME record' 'Add CNAME: autodiscover -> autodiscover.outlook.com'
            $findings += New-Finding Warning 'No Autodiscover record. Outlook may struggle to set up accounts.'
        }

        # ---------- Microsoft 365 verification ----------
        $ms = @(Get-TxtRecords $Domain | Where-Object { $_ -like 'MS=*' })
        if ($ms.Count) { Add-Row 'M365 verification' 'Info' ($ms -join ' | ') 'Domain ownership TXT record (can be kept or removed after verification).' }

        # ---------- Show on screen ----------
        Write-Title "DNS RESULTS FOR $($Domain.ToUpper())"
        foreach ($r in $records) {
            $c = switch ($r.Status) { 'Critical' {'Red'} 'Warning' {'Yellow'} 'Healthy' {'Green'} default {'Gray'} }
            Write-Host ("  {0,-18} {1}" -f $r.Record, $r.Status) -ForegroundColor $c
            Write-Host "      Found : $($r.'Value found')" -ForegroundColor DarkGray
            Write-Host "      Advice: $($r.'What to do')" -ForegroundColor DarkGray
        }
        Show-Findings $findings

        # ---------- Export ----------
        Write-Host ""
        if (Read-YesNo "Export this report to Word?") {
            $sections = @(
                New-ReportSection -Title 'DNS records' -Type Table -Data $records -Note "Checked against public DNS ($Script:DnsServer). Changes can take up to 48 hours to appear."
            )
            $file = Export-WordReport -BaseName "DomainDNS_$Domain" -Title 'Domain Email DNS Report' -Subject $Domain -Tenant 'Public DNS check' -Findings $findings -Sections $sections -Landscape
            Show-ExportDone $file
        }

        $Domain = $null
        $again = Read-YesNo "`nCheck another domain?"
    } while ($again)
}
catch {
    Write-Host "`nSomething went wrong: $($_.Exception.Message)" -ForegroundColor Red
}
finally {
    Wait-BeforeExit
}
