<#
.SYNOPSIS
    Check-MailboxIssues.ps1 - Finds the usual reasons for "missing emails": forwarding, hidden inbox rules, full mailbox, blocked senders, delegates, and more.
.DESCRIPTION
    READ-ONLY. This script does NOT change anything in your tenant.
    Export   : Word report (falls back to a web page if Word is not installed)
    Role     : Exchange Administrator (or View-Only Organization Management / Global Reader)
    Modules  : ExchangeOnlineManagement (the script offers to install it)
    How to run: Right-click the file > Run with PowerShell
.NOTES
    Version 1.0 - M365 Support Toolkit - Designed by Khaled Wefky
#>
param([string]$Mailbox)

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


function Get-Bytes {
    # "1.5 GB (1,610,612,736 bytes)" -> 1610612736
    param($Value)
    if ($Value -match '\(([\d,\.]+) bytes\)') { return [double]($Matches[1] -replace '[,\.]', '') }
    return $null
}

function Get-SizeText {
    param($Value)
    if ($null -eq $Value) { return '' }
    return ([string]$Value -replace '\s*\(.*\)', '')
}

try {
    Write-Title "M365 SUPPORT TOOLKIT  |  Mailbox Issues Check"
    if (-not (Confirm-Modules -Names @('ExchangeOnlineManagement'))) { return }

    Write-Host "`nConnecting to Exchange Online... (sign in with an admin account)" -ForegroundColor Cyan
    Import-Module ExchangeOnlineManagement -ErrorAction Stop
    Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop
    $tenant = 'Unknown tenant'
    try { $oc = Get-OrganizationConfig -ErrorAction Stop; $tenant = $(if ($oc.DisplayName) { $oc.DisplayName } else { $oc.Name }) } catch {}
    Write-Host "Connected to: $tenant" -ForegroundColor Green

    do {
        $again = $true
        if (-not $Mailbox) { $Mailbox = ([string](Read-Host "`nEnter the mailbox email address")).Trim() }
        if (-not $Mailbox) { continue }

        $mbx = $null
        try { $mbx = Get-Mailbox -Identity $Mailbox -ErrorAction Stop } catch {}
        if (-not $mbx) {
            Write-Host "Mailbox '$Mailbox' was not found. Check the spelling and try again." -ForegroundColor Red
            $Mailbox = $null
            continue
        }
        Write-Host "Checking $($mbx.PrimarySmtpAddress) ..." -ForegroundColor Cyan
        $findings = @()

        # ---------- Size and quota ----------
        $stats = $null
        try { $stats = Get-MailboxStatistics -Identity $mbx.Identity -ErrorAction Stop } catch {}
        $sizeB  = if ($stats) { Get-Bytes $stats.TotalItemSize } else { $null }
        $quotaB = Get-Bytes $mbx.ProhibitSendQuota
        $pct    = if ($sizeB -and $quotaB) { [math]::Round(($sizeB / $quotaB) * 100, 1) } else { $null }
        if ($pct -ne $null) {
            if ($pct -ge 98) { $findings += New-Finding Critical "Mailbox is FULL ($pct% of the send limit). The user cannot send, and soon cannot receive." }
            elseif ($pct -ge 85) { $findings += New-Finding Warning "Mailbox is $pct% full. Archive or clean up soon." }
        }

        # ---------- Forwarding ----------
        $fwd = @()
        if ($mbx.ForwardingSmtpAddress) { $fwd += "To external/SMTP: $($mbx.ForwardingSmtpAddress -replace '^smtp:', '')" }
        if ($mbx.ForwardingAddress)     { $fwd += "To internal recipient: $($mbx.ForwardingAddress)" }
        if ($fwd.Count) {
            if ($mbx.DeliverToMailboxAndForward) { $findings += New-Finding Warning "Mail forwarding is ON (a copy is kept): $($fwd -join ' | ')" }
            else { $findings += New-Finding Critical "Mail forwarding is ON and NO copy is kept in the mailbox: $($fwd -join ' | ')" }
        }

        # ---------- Inbox rules ----------
        $rules = @()
        try {
            foreach ($r in @(Get-InboxRule -Mailbox $mbx.Identity -ErrorAction Stop)) {
                $actions = @()
                if ($r.DeleteMessage)            { $actions += 'Deletes message' }
                if ($r.MoveToFolder)             { $actions += "Moves to: $($r.MoveToFolder)" }
                if ($r.CopyToFolder)             { $actions += "Copies to: $($r.CopyToFolder)" }
                if ($r.ForwardTo)                { $actions += "Forwards to: $(@($r.ForwardTo) -join ', ')" }
                if ($r.ForwardAsAttachmentTo)    { $actions += "Forwards as attachment to: $(@($r.ForwardAsAttachmentTo) -join ', ')" }
                if ($r.RedirectTo)               { $actions += "Redirects to: $(@($r.RedirectTo) -join ', ')" }
                if ($r.MarkAsRead)               { $actions += 'Marks as read' }
                if ($r.SoftDeleteMessage)        { $actions += 'Soft-deletes message' }
                $conds = @()
                if ($r.From)                     { $conds += "From: $(@($r.From) -join ', ')" }
                if ($r.SubjectContainsWords)     { $conds += "Subject has: $(@($r.SubjectContainsWords) -join ', ')" }
                if ($r.SubjectOrBodyContainsWords) { $conds += "Subject/body has: $(@($r.SubjectOrBodyContainsWords) -join ', ')" }
                if ($r.SentTo)                   { $conds += "Sent to: $(@($r.SentTo) -join ', ')" }
                if (-not $conds.Count)           { $conds += 'ALL messages' }

                $status = 'Healthy'
                $risky = $r.Enabled -and ($r.DeleteMessage -or $r.SoftDeleteMessage -or $r.ForwardTo -or $r.RedirectTo -or $r.ForwardAsAttachmentTo -or ($r.MarkAsRead -and $r.MoveToFolder) -or ($r.MoveToFolder -match 'RSS|Deleted Items|Conversation History|Archive|Junk'))
                if ($risky) { $status = 'Warning' }
                if ($risky -and $conds -contains 'ALL messages') { $status = 'Critical' }
                $rules += [pscustomobject][ordered]@{
                    'Rule'      = $r.Name
                    'Enabled'   = $r.Enabled
                    'When'      = ($conds -join ' | ')
                    'Action'    = ($actions -join ' | ')
                    'Status'    = $status
                }
            }
        } catch { $findings += New-Finding Info 'Could not read inbox rules (missing permission).' }
        $badRules = @($rules | Where-Object { $_.Status -ne 'Healthy' })
        foreach ($b in $badRules) { $findings += New-Finding $b.Status "Inbox rule '$($b.Rule)' may hide emails: $($b.Action)" }

        # ---------- Junk / blocked senders ----------
        $junk = $null; $blocked = @()
        try {
            $junk = Get-MailboxJunkEmailConfiguration -Identity $mbx.Identity -ErrorAction Stop
            $blocked = @($junk.BlockedSendersAndDomains)
            if ($blocked.Count -gt 0) { $findings += New-Finding Info "$($blocked.Count) blocked sender(s)/domain(s) in Junk settings. Check if the missing sender is one of them." }
        } catch {}

        # ---------- Delegates ----------
        $perms = @()
        try {
            Get-MailboxPermission -Identity $mbx.Identity -ErrorAction Stop | Where-Object { $_.User -notlike 'NT AUTHORITY\*' -and -not $_.IsInherited -and $_.User -notlike 'S-1-5-*' } | ForEach-Object {
                $perms += [pscustomobject][ordered]@{ 'Who' = [string]$_.User; 'Access' = (@($_.AccessRights) -join ', '); 'Type' = 'Mailbox permission' }
            }
        } catch {}
        try {
            Get-RecipientPermission -Identity $mbx.Identity -ErrorAction Stop | Where-Object { $_.Trustee -notlike 'NT AUTHORITY\*' } | ForEach-Object {
                $perms += [pscustomobject][ordered]@{ 'Who' = [string]$_.Trustee; 'Access' = 'SendAs'; 'Type' = 'Send as' }
            }
        } catch {}
        foreach ($s in @($mbx.GrantSendOnBehalfTo)) { $perms += [pscustomobject][ordered]@{ 'Who' = [string]$s; 'Access' = 'Send on behalf'; 'Type' = 'Send on behalf' } }
        if ($perms.Count) { $findings += New-Finding Info "$($perms.Count) delegate permission(s) on this mailbox. Delegates can read, move, or delete emails." }

        # ---------- Auto reply and access ----------
        $auto = $null; try { $auto = Get-MailboxAutoReplyConfiguration -Identity $mbx.Identity -ErrorAction Stop } catch {}
        if ($auto -and $auto.AutoReplyState -ne 'Disabled') { $findings += New-Finding Info "Automatic replies (Out of Office) are $($auto.AutoReplyState)." }
        $cas = $null; try { $cas = Get-CASMailbox -Identity $mbx.Identity -ErrorAction Stop } catch {}
        if ($cas) {
            $off = @()
            if (-not $cas.OWAEnabled)        { $off += 'Outlook on the web' }
            if (-not $cas.MAPIEnabled)       { $off += 'Outlook desktop (MAPI)' }
            if (-not $cas.ActiveSyncEnabled) { $off += 'Mobile (ActiveSync)' }
            if (-not $cas.EwsEnabled)        { $off += 'EWS' }
            if ($off.Count) { $findings += New-Finding Warning "These access methods are DISABLED: $($off -join ', ')" }
        }
        if ($mbx.HiddenFromAddressListsEnabled) { $findings += New-Finding Info 'Mailbox is hidden from the address book (GAL).' }
        if ($mbx.AccountDisabled) { $findings += New-Finding Critical 'The account linked to this mailbox is disabled.' }

        if (-not ($findings | Where-Object { $_.Level -in 'Critical','Warning' })) { $findings += New-Finding Healthy 'No forwarding, risky rules, or quota problems found.' }

        $details = [ordered]@{
            'Display name'           = $mbx.DisplayName
            'Primary email'          = [string]$mbx.PrimarySmtpAddress
            'Mailbox type'           = $mbx.RecipientTypeDetails
            'Mailbox size'           = $(if ($stats) { Get-SizeText $stats.TotalItemSize } else { 'Could not read' })
            'Items'                  = $(if ($stats) { $stats.ItemCount } else { '' })
            'Send limit (quota)'     = Get-SizeText $mbx.ProhibitSendQuota
            'Used'                   = $(if ($pct -ne $null) { "$pct%" } else { '' })
            'Archive'                = $mbx.ArchiveStatus
            'Litigation hold'        = $mbx.LitigationHoldEnabled
            'Retention policy'       = $mbx.RetentionPolicy
            'Forwarding'             = $(if ($fwd.Count) { $fwd -join ' | ' } else { 'None' })
            'Keep copy when forwarding' = $mbx.DeliverToMailboxAndForward
            'Automatic replies'      = $(if ($auto) { $auto.AutoReplyState } else { '' })
            'Hidden from address book' = $mbx.HiddenFromAddressListsEnabled
            'Inbox rules'            = $rules.Count
            'Blocked senders'        = $blocked.Count
            'Last logon'             = $(if ($stats) { $stats.LastLogonTime } else { '' })
        }
        $access = if ($cas) { [ordered]@{
            'Outlook on the web' = $cas.OWAEnabled; 'Outlook desktop (MAPI)' = $cas.MAPIEnabled; 'Mobile (ActiveSync)' = $cas.ActiveSyncEnabled
            'EWS' = $cas.EwsEnabled; 'POP' = $cas.PopEnabled; 'IMAP' = $cas.ImapEnabled } } else { [ordered]@{ 'Access' = 'Could not read' } }

        # ---------- Show on screen ----------
        Write-Title "MAILBOX DETAILS"
        [pscustomobject]$details | Format-List
        Write-Title "INBOX RULES ($($rules.Count))"
        foreach ($r in $rules) {
            $c = switch ($r.Status) { 'Critical' {'Red'} 'Warning' {'Yellow'} default {'Gray'} }
            Write-Host "  - $($r.Rule)  [Enabled: $($r.Enabled)]" -ForegroundColor $c
            Write-Host "      When: $($r.When)" -ForegroundColor DarkGray
            Write-Host "      Then: $($r.Action)" -ForegroundColor DarkGray
        }
        Write-Title "DELEGATES ($($perms.Count))"
        $perms | ForEach-Object { Write-Host "  - $($_.Who): $($_.Access)" }
        Show-Findings $findings

        # ---------- Export ----------
        Write-Host ""
        if (Read-YesNo "Export this report to Word?") {
            $sections = @(
                New-ReportSection -Title 'Mailbox details' -Type KeyValue -Data $details
                New-ReportSection -Title 'Inbox rules'     -Type Table    -Data $rules -Note 'Rules marked Warning or Critical can delete, move, or forward emails without the user noticing.'
                New-ReportSection -Title 'Delegates'       -Type Table    -Data $perms
                New-ReportSection -Title 'Access methods'  -Type KeyValue -Data $access
                New-ReportSection -Title 'Blocked senders and domains' -Type Text -Data $(if ($blocked.Count) { ($blocked | Select-Object -First 200) -join ', ' } else { 'None' })
            )
            $file = Export-WordReport -BaseName "MailboxCheck_$($mbx.PrimarySmtpAddress)" -Title 'Mailbox Health Report' -Subject "$($mbx.DisplayName) <$($mbx.PrimarySmtpAddress)>" -Tenant $tenant -Findings $findings -Sections $sections -Landscape
            Show-ExportDone $file
        }

        $Mailbox = $null
        $again = Read-YesNo "`nCheck another mailbox?"
    } while ($again)
}
catch {
    Write-Host "`nSomething went wrong: $($_.Exception.Message)" -ForegroundColor Red
}
finally {
    try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null } catch {}
    Wait-BeforeExit
}
