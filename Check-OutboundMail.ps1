<#
  M365 Support Toolkit - Emails not sent or going to spam
  File   : Check-OutboundMail.ps1   Version 1.1
  What   : Checks why a mailbox cannot send to outside people, gets bounces, or lands in spam: blocked senders, sending limits, sent-mail results, SPF/DKIM/DMARC, connectors and mail rules. Read-only.
  Role   : Exchange Administrator (Security Administrator to read the blocked-senders list)
  How    : Right-click the file > Run with PowerShell. The window stays open until you press Enter.
  Reports: Desktop\M365 Toolkit Reports
  Designed by Khaled Wefky
#>

#region ===== M365 Support Toolkit shared helper (same in every tool) =====
$ErrorActionPreference = 'Stop'
$Script:ReportDir = $null; $Script:LogFile = $null; $Script:Tenant = ''; $Script:RunBy = ''

function Add-ToolkitLog([string]$Text) {
    if ($Script:LogFile) { try { Add-Content -LiteralPath $Script:LogFile -Value ('{0:HH:mm:ss}  {1}' -f (Get-Date), $Text) -Encoding UTF8 } catch {} }
}
function Write-Line([string]$Text, [string]$Color = 'Gray') { Write-Host $Text -ForegroundColor $Color; Add-ToolkitLog $Text }
function Write-Step([string]$Text) { Write-Host ''; Write-Line "=== $Text ===" 'Cyan' }
function Write-Ok([string]$Text)   { Write-Line "  [OK] $Text" 'Green' }
function Write-Wrn([string]$Text)  { Write-Line "  [!]  $Text" 'Yellow' }
function Write-Bad([string]$Text)  { Write-Line "  [X]  $Text" 'Red' }
function Write-Inf([string]$Text)  { Write-Line "  $Text" 'Gray' }

function Initialize-Toolkit {
    param([string[]]$Modules = @())
    try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch {}
    try { Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force -ErrorAction SilentlyContinue } catch {}
    try { $Host.UI.RawUI.WindowTitle = "M365 Support Toolkit - $($Script:Tool.Title)" } catch {}
    try { Clear-Host } catch {}
    Write-Host ''
    Write-Host '  M365 Support Toolkit' -ForegroundColor Red
    Write-Host ('  {0}   v{1}' -f $Script:Tool.Title, $Script:Tool.Version) -ForegroundColor White
    Write-Host '  Designed by Khaled Wefky' -ForegroundColor DarkGray
    Write-Host ('  ' + ('-' * 60)) -ForegroundColor DarkGray
    Write-Host ('  ' + $Script:Tool.Intro) -ForegroundColor Gray
    $desk = [Environment]::GetFolderPath('Desktop'); if (-not $desk) { $desk = $HOME }
    $Script:ReportDir = Join-Path $desk ('M365 Toolkit Reports\{0} {1}' -f $Script:Tool.Name, (Get-Date -Format 'yyyy-MM-dd HHmm'))
    New-Item -ItemType Directory -Path $Script:ReportDir -Force | Out-Null
    $Script:LogFile = Join-Path $Script:ReportDir 'Activity log.txt'
    Add-ToolkitLog ('{0} v{1} started by {2} on {3}' -f $Script:Tool.Name, $Script:Tool.Version, $env:USERNAME, $env:COMPUTERNAME)
    if ($Modules.Count) { Install-ToolkitModules $Modules }
}

function Install-ToolkitModules([string[]]$Modules) {
    $missing = @($Modules | Where-Object { -not (Get-Module -ListAvailable -Name $_) })
    if (-not $missing.Count) { return }
    Write-Step 'First-time setup'
    Write-Inf 'This tool needs these official Microsoft modules:'
    foreach ($m in $missing) { Write-Inf "   - $m" }
    Write-Inf 'They are installed for your Windows account only. No admin rights on this PC are needed.'
    $a = Read-Host '  Install them now? (Y/N)'
    if ($a -notmatch '^(y|yes)$') { throw 'Setup was cancelled. Nothing was changed.' }
    try {
        $nuget = Get-PackageProvider -ListAvailable -Name NuGet -ErrorAction SilentlyContinue | Where-Object { $_.Version -ge [version]'2.8.5.201' }
        if (-not $nuget) { Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Scope CurrentUser -Force | Out-Null }
    } catch {}
    foreach ($m in $missing) {
        Write-Inf "Installing $m ... this can take a few minutes."
        Install-Module -Name $m -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
        Write-Ok "$m installed"
    }
}

function Connect-ToolkitGraph([string[]]$Scopes) {
    Write-Step 'Sign in'
    Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
    Write-Inf 'A Microsoft sign-in window will open. Sign in with an admin account.'
    Connect-MgGraph -Scopes $Scopes -NoWelcome -ErrorAction Stop
    $ctx = Get-MgContext
    $Script:RunBy = $ctx.Account
    try {
        $org = (Invoke-MgGraphRequest -Method GET -Uri 'v1.0/organization?$select=displayName' -OutputType PSObject).value | Select-Object -First 1
        $Script:Tenant = $org.displayName
    } catch { $Script:Tenant = $ctx.TenantId }
    Write-Ok "Welcome! Connected to $($Script:Tenant) as $($Script:RunBy)"
}

function Connect-ToolkitExchange {
    Write-Step 'Sign in to Exchange Online'
    Import-Module ExchangeOnlineManagement -ErrorAction Stop
    Write-Inf 'A Microsoft sign-in window will open. Sign in with an admin account.'
    Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop
    try { $ci = Get-ConnectionInformation | Where-Object { $_.State -eq 'Connected' } | Select-Object -First 1; $Script:RunBy = $ci.UserPrincipalName } catch {}
    try { $Script:Tenant = (Get-OrganizationConfig).DisplayName } catch { $Script:Tenant = '' }
    Write-Ok "Welcome! Connected to $($Script:Tenant) as $($Script:RunBy)"
}

function Get-GraphAll([string]$Uri) {
    $items = New-Object System.Collections.Generic.List[object]
    while ($Uri) {
        $r = Invoke-MgGraphRequest -Method GET -Uri $Uri -OutputType PSObject
        if ($r.value) { foreach ($v in $r.value) { $items.Add($v) } }
        $Uri = $r.'@odata.nextLink'
    }
    return ,$items.ToArray()
}

function Read-AddressList([string]$Prompt) {
    $raw = Read-Host $Prompt
    return @($raw -split '[,;\s]+' | ForEach-Object { $_.Trim().Trim('"').Trim("'") } | Where-Object { $_ -match '^[^@\s]+@[^@\s]+\.[^@\s]+$' } | Select-Object -Unique)
}

function Read-FileAddresses {
    $p = (Read-Host '  Drag the file into this window (CSV, XLSX or TXT) and press Enter').Trim().Trim('"').Trim("'")
    if (-not $p -or -not (Test-Path -LiteralPath $p)) { throw "File not found: $p" }
    $ext = [IO.Path]::GetExtension($p).ToLower()
    if ($ext -eq '.txt') { return @(Get-Content -LiteralPath $p | ForEach-Object { $_.Trim() } | Where-Object { $_ -match '@' } | Select-Object -Unique) }
    if ($ext -eq '.xlsx') {
        if (-not (Get-Module -ListAvailable -Name ImportExcel)) { throw 'Reading Excel files needs the ImportExcel module. Save the file as CSV and try again.' }
        Import-Module ImportExcel; $rows = @(Import-Excel -Path $p)
    } else { $rows = @(Import-Csv -LiteralPath $p) }
    $out = foreach ($r in $rows) {
        $v = $null
        foreach ($c in 'UserPrincipalName','UPN','Email','EmailAddress','Mail','PrimarySmtpAddress','User','Mailbox') {
            if ($r.PSObject.Properties[$c] -and $r.$c) { $v = $r.$c; break }
        }
        if (-not $v) { $v = ($r.PSObject.Properties | Where-Object { "$($_.Value)" -match '@' } | Select-Object -First 1).Value }
        if ($v) { "$v".Trim() }
    }
    return @($out | Select-Object -Unique)
}

function Get-GroupAddresses([string]$Group, [string]$Via) {
    if ($Via -eq 'Exchange') {
        $g = Get-Recipient -Identity $Group -ErrorAction Stop
        if ("$($g.RecipientTypeDetails)" -eq 'GroupMailbox') { $m = Get-UnifiedGroupLinks -Identity $g.Identity -LinkType Members -ResultSize Unlimited }
        else { $m = Get-DistributionGroupMember -Identity $g.Identity -ResultSize Unlimited }
        return @($m | Where-Object { $_.PrimarySmtpAddress } | ForEach-Object { "$($_.PrimarySmtpAddress)" })
    }
    $f = [uri]::EscapeDataString(("mail eq '{0}' or displayName eq '{0}'" -f $Group.Replace("'", "''")))
    $g = @((Invoke-MgGraphRequest -Method GET -Uri ('v1.0/groups?$filter=' + $f + '&$select=id,displayName') -OutputType PSObject).value) | Select-Object -First 1
    if (-not $g) { throw "Group not found: $Group" }
    Write-Inf "Group: $($g.displayName) (members of groups inside it are included)"
    return @(Get-GraphAll ('v1.0/groups/' + $g.id + '/transitiveMembers/microsoft.graph.user?$select=userPrincipalName') | ForEach-Object { $_.userPrincipalName })
}

function Read-Targets {
    param([string]$What = 'users', [ValidateSet('Graph','Exchange')][string]$Via = 'Graph', [switch]$NoAll)
    Write-Step "Choose the $What"
    Write-Inf '1) One       - type one email address'
    Write-Inf '2) Several   - type addresses separated by commas'
    Write-Inf '3) From file - drag a CSV, Excel or TXT file'
    Write-Inf '4) A group   - all members of a group'
    if (-not $NoAll) { Write-Inf '5) Everyone  - all of them in the tenant' }
    $c = (Read-Host '  Your choice').Trim()
    switch ($c) {
        '1' { $l = Read-AddressList '  Email address' }
        '2' { $l = Read-AddressList '  Email addresses, separated by commas' }
        '3' { $l = Read-FileAddresses }
        '4' { $l = Get-GroupAddresses ((Read-Host '  Group email address or name').Trim()) $Via }
        '5' {
            if ($NoAll) { throw 'That is not one of the choices.' }
            if ($Via -eq 'Exchange') { $l = @(Get-EXOMailbox -ResultSize Unlimited -RecipientTypeDetails UserMailbox,SharedMailbox | ForEach-Object { "$($_.PrimarySmtpAddress)" }) }
            else { $l = @(Get-GraphAll 'v1.0/users?$select=userPrincipalName&$filter=userType%20eq%20%27Member%27' | ForEach-Object { $_.userPrincipalName }) }
        }
        default { throw 'That is not one of the choices. Run the tool again and type a number from the list.' }
    }
    $l = @($l | Where-Object { $_ })
    if (-not $l.Count) { throw 'No valid email addresses were found.' }
    Write-Ok "$($l.Count) selected"
    Add-ToolkitLog ('Selected: ' + (($l | Select-Object -First 50) -join ', ') + $(if ($l.Count -gt 50) { ' ...' } else { '' }))
    return ,$l
}

function Read-YesNo([string]$Prompt, [bool]$Default = $false) {
    $hint = if ($Default) { '(Y/N, Enter = Y)' } else { '(Y/N, Enter = N)' }
    $a = (Read-Host "  $Prompt $hint").Trim()
    if (-not $a) { return $Default }
    return ($a -match '^(y|yes)$')
}

function Save-ToolkitReport {
    param([string]$Title, [string]$Summary, $Data, [hashtable]$Tables = @{})
    $payload = [ordered]@{ tool = $Script:Tool.Name; version = $Script:Tool.Version; title = $Title; tenant = $Script:Tenant; runBy = $Script:RunBy; time = (Get-Date).ToString('s'); summary = $Summary; data = $Data }
    $json = $payload | ConvertTo-Json -Depth 8
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    [IO.File]::WriteAllText((Join-Path $Script:ReportDir 'Report.json'), $json, $utf8)
    $html = $Script:HtmlTemplate.Replace('__TITLE__', [Net.WebUtility]::HtmlEncode($Title)).Replace('__JSON__', $json.Replace('</', '<\/'))
    [IO.File]::WriteAllText((Join-Path $Script:ReportDir 'Report.html'), $html, $utf8)
    $keys = @($Tables.Keys | Where-Object { @($Tables[$_]).Count })
    if ($keys.Count) {
        if (Get-Module -ListAvailable -Name ImportExcel) {
            try {
                Import-Module ImportExcel -ErrorAction Stop
                $x = Join-Path $Script:ReportDir 'Report.xlsx'
                foreach ($k in $keys) {
                    $ws = $k.Substring(0, [Math]::Min(31, $k.Length))
                    @($Tables[$k]) | Export-Excel -Path $x -WorksheetName $ws -AutoSize -FreezeTopRow -BoldTopRow -TableStyle Medium2 -TableName ('T' + ($k -replace '[^A-Za-z0-9]', ''))
                }
                Write-Ok 'Excel report saved'
            } catch { Write-Wrn "Excel could not be created ($($_.Exception.Message)). CSV files are saved instead."; $keys | ForEach-Object { @($Tables[$_]) | Export-Csv -LiteralPath (Join-Path $Script:ReportDir "$_.csv") -NoTypeInformation -Encoding UTF8 } }
        } else {
            foreach ($k in $keys) { @($Tables[$k]) | Export-Csv -LiteralPath (Join-Path $Script:ReportDir "$k.csv") -NoTypeInformation -Encoding UTF8 }
            Write-Ok 'CSV files saved (they open in Excel)'
        }
    }
    Write-Ok 'Web report saved: Report.html (works offline)'
}

# ---------- safety helpers for Fix tools ----------
function Confirm-Count([int]$Count, [string]$What) {
    Write-Host ''
    Write-Host ("  You are about to change {0} {1}." -f $Count, $What) -ForegroundColor Yellow
    $a = (Read-Host ("  Type {0} to continue, or press Enter to cancel" -f $Count)).Trim()
    $ok = ($a -eq "$Count")
    Add-ToolkitLog ("Confirmation for {0} {1}: {2}" -f $Count, $What, $(if ($ok) { 'confirmed' } else { 'cancelled' }))
    return $ok
}
function Save-Backup($Object) {
    $p = Join-Path $Script:ReportDir ('BACKUP {0} {1}.json' -f $Script:Tool.Name, (Get-Date -Format 'yyyyMMdd-HHmmss'))
    [IO.File]::WriteAllText($p, ($Object | ConvertTo-Json -Depth 8), (New-Object System.Text.UTF8Encoding($false)))
    Write-Ok "BACKUP saved: $p"
    return $p
}
function Write-ChangeLog([string]$Target, [string]$Action, [string]$Result, [string]$Detail) {
    [pscustomobject]@{ Time = (Get-Date).ToString('s'); By = $Script:RunBy; Target = $Target; Action = $Action; Result = $Result; Detail = $Detail } |
        Export-Csv -LiteralPath (Join-Path $Script:ReportDir 'Change log.csv') -NoTypeInformation -Append -Encoding UTF8
}
function Invoke-ToolkitChanges {
    param([object[]]$Items, [scriptblock]$Do, [scriptblock]$Label, [string]$Action = 'Change')
    $results = New-Object System.Collections.Generic.List[object]
    $streak = 0; $i = 0; $n = $Items.Count
    foreach ($it in $Items) {
        $i++; $name = & $Label $it
        try {
            $detail = & $Do $it
            $results.Add([pscustomobject]@{ Item = $name; Result = 'Done'; Detail = "$detail" })
            Write-Ok "[$i/$n] $name"; Write-ChangeLog $name $Action 'Done' "$detail"; $streak = 0
        } catch {
            $msg = $_.Exception.Message
            $results.Add([pscustomobject]@{ Item = $name; Result = 'Failed'; Detail = $msg })
            Write-Bad "[$i/$n] $name - $msg"; Write-ChangeLog $name $Action 'Failed' $msg; $streak++
            if ($streak -ge 5) {
                $a = Read-Host '  Safety stop: 5 errors in a row. Type C to continue, or press Enter to stop'
                if ($a -notmatch '^c$') { Write-Wrn 'Stopped by the safety stop.'; break }
                $streak = 0
            }
        }
        if ($i -eq 1 -and $n -gt 1) {
            Write-Host ''
            Write-Host '  The first one is done. You can check it now before the rest.' -ForegroundColor Cyan
            if (-not (Read-YesNo 'Continue with the rest?' $false)) { Write-Wrn 'Stopped after the first one, as you asked.'; break }
        }
    }
    return ,$results.ToArray()
}
function Read-BackupFile {
    $p = (Read-Host '  Drag the BACKUP file into this window and press Enter').Trim().Trim('"').Trim("'")
    if (-not $p -or -not (Test-Path -LiteralPath $p)) { throw "File not found: $p" }
    $b = Get-Content -LiteralPath $p -Raw -Encoding UTF8 | ConvertFrom-Json
    if ($b.tool -ne $Script:Tool.Name) { throw "This BACKUP was made by another tool ($($b.tool))." }
    return $b
}

function Complete-Toolkit {
    if ($Script:ReportDir -and (Test-Path -LiteralPath $Script:ReportDir)) {
        Write-Host ''
        Write-Host "  Report folder: $Script:ReportDir" -ForegroundColor Cyan
        $h = Join-Path $Script:ReportDir 'Report.html'
        if (Test-Path -LiteralPath $h) { try { Start-Process -FilePath $h } catch {} }
    }
    try { if (Get-Module -Name Microsoft.Graph.Authentication) { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } } catch {}
    try { if (Get-Module -Name ExchangeOnlineManagement) { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null } } catch {}
    Write-Host ''
    Read-Host '  Press Enter to close' | Out-Null
}

# ===== M365TK-PATCH-B1 (v1.1): Word report, Excel, protected activity log =====
# Added by Patch-Toolkit-B1. Functions below replace the older versions above.
$Script:TkEvents  = New-Object System.Collections.ArrayList
$Script:TkPrev    = ('0' * 64)
$Script:TkSealed  = $false
$Script:TkSession = [guid]::NewGuid().ToString()
$Script:TkApps    = @{}
function Get-GraphAll([string]$Uri) {
    # Fixed in v1.1: sends every item down the pipeline one by one.
    # The old version sent the whole list as ONE item, so "Get-GraphAll ... | ForEach-Object" saw everything as one row.
    while ($Uri) {
        $r = Invoke-MgGraphRequest -Method GET -Uri $Uri -OutputType PSObject
        if ($r.value) { foreach ($v in @($r.value)) { $v } }
        $Uri = $r.'@odata.nextLink'
    }
}
function Get-TkSha([string]$s) {
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try { return (-join ($sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($s)) | ForEach-Object { $_.ToString('x2') })) }
    finally { $sha.Dispose() }
}
function Add-TkEvent([string]$Type, [string]$Text, [string]$Answer = '') {
    if ($Script:TkSealed) { return }
    $n = $Script:TkEvents.Count + 1
    $t = (Get-Date).ToString("yyyy-MM-dd'T'HH:mm:ss.fffzzz")
    $h = Get-TkSha ($Script:TkPrev + '|' + $n + '|' + $t + '|' + $Type + '|' + $Text + '|' + $Answer)
    [void]$Script:TkEvents.Add([ordered]@{ n = $n; time = $t; type = $Type; text = $Text; answer = $Answer; prev = $Script:TkPrev; hash = $h })
    $Script:TkPrev = $h
}
function Save-TkLog([bool]$Seal = $false) {
    if (-not $Script:ReportDir) { return }
    try {
        $o = [ordered]@{
            format      = 'M365 Support Toolkit activity log v1'
            tool        = $Script:Tool.Name
            version     = $Script:Tool.Version
            session     = $Script:TkSession
            computer    = $env:COMPUTERNAME
            windowsUser = ('{0}\{1}' -f $env:USERDOMAIN, $env:USERNAME)
            tenant      = $Script:Tenant
            runBy       = $Script:RunBy
            hashMethod  = 'SHA-256 chain. hash = SHA256(prev|n|time|type|text|answer). seal = SHA256(SEAL|session|eventCount|lastHash)'
            sealed      = $Seal
            eventCount  = $Script:TkEvents.Count
            lastHash    = $Script:TkPrev
            seal        = $(if ($Seal) { Get-TkSha ('SEAL|' + $Script:TkSession + '|' + $Script:TkEvents.Count + '|' + $Script:TkPrev) } else { '' })
            events      = @($Script:TkEvents)
        }
        [System.IO.File]::WriteAllText((Join-Path $Script:ReportDir 'Activity log.json'), ($o | ConvertTo-Json -Depth 6), (New-Object System.Text.UTF8Encoding($false)))
    } catch {}
}
function Add-ToolkitLog([string]$Text) {
    if ($Script:LogFile) { try { Add-Content -LiteralPath $Script:LogFile -Value ('{0:HH:mm:ss}  {1}' -f (Get-Date), $Text) -Encoding UTF8 } catch {} }
    Add-TkEvent 'Event' $Text
}
function Read-Host {
    param([Parameter(Position = 0)][object]$Prompt, [switch]$AsSecureString)
    $p = if ($null -ne $Prompt) { [string]$Prompt } else { '' }
    if ($AsSecureString) {
        if ($p) { $s = Microsoft.PowerShell.Utility\Read-Host -Prompt $p -AsSecureString } else { $s = Microsoft.PowerShell.Utility\Read-Host -AsSecureString }
        Add-TkEvent 'Input' $p.Trim() '(hidden)'; Save-TkLog
        return $s
    }
    if ($p) { $a = Microsoft.PowerShell.Utility\Read-Host -Prompt $p } else { $a = Microsoft.PowerShell.Utility\Read-Host }
    $shown = if ("$a" -eq '') { '(Enter)' } else { "$a" }
    if ($Script:LogFile) { try { Add-Content -LiteralPath $Script:LogFile -Value ('{0:HH:mm:ss}  INPUT  {1} -> {2}' -f (Get-Date), $p.Trim(), $shown) -Encoding UTF8 } catch {} }
    Add-TkEvent 'Input' $p.Trim() $shown
    Save-TkLog
    return $a
}
function Get-AppName([string]$Id) {
    switch ($Id) { 'All' { return 'All apps' } 'None' { return 'None' } 'Office365' { return 'Office 365' } 'MicrosoftAdminPortals' { return 'Microsoft admin portals' } }
    if ($Id -notmatch '^[0-9a-fA-F-]{36}$') { return $Id }
    if ($Script:TkApps.ContainsKey($Id)) { return $Script:TkApps[$Id] }
    $name = $Id
    try {
        $f = [uri]::EscapeDataString(("appId eq '{0}'" -f $Id))
        $r = Invoke-MgGraphRequest -Method GET -Uri ('v1.0/servicePrincipals?$filter=' + $f + '&$select=displayName') -OutputType PSObject
        $sp = @($r.value) | Select-Object -First 1
        if ($sp -and $sp.displayName) { $name = "$($sp.displayName)" }
    } catch {}
    $Script:TkApps[$Id] = $name
    return $name
}
function ConvertTo-TkXml([string]$s) {
    if ($null -eq $s) { return '' }
    $s = [regex]::Replace($s, '[\x00-\x08\x0B\x0C\x0E-\x1F]', '')
    return [System.Security.SecurityElement]::Escape($s)
}
function Get-TkRun([string]$Text, [bool]$Bold = $false, [string]$Color = '', [int]$Size = 0) {
    $rpr = ''
    if ($Bold -or $Color -or $Size) {
        $rpr = '<w:rPr>'
        if ($Bold) { $rpr += '<w:b/>' }
        if ($Color) { $rpr += '<w:color w:val="' + $Color + '"/>' }
        if ($Size) { $rpr += '<w:sz w:val="' + $Size + '"/><w:szCs w:val="' + $Size + '"/>' }
        $rpr += '</w:rPr>'
    }
    $parts = @(([string]$Text) -split "`r?`n" | ForEach-Object { '<w:r>' + $rpr + '<w:t xml:space="preserve">' + (ConvertTo-TkXml $_) + '</w:t></w:r>' })
    return ($parts -join '<w:r><w:br/></w:r>')
}
function Get-TkPara([string]$Text, [bool]$Bold = $false, [string]$Color = '', [int]$Size = 0, [int]$Before = 0) {
    $ppr = if ($Before) { '<w:pPr><w:spacing w:before="' + $Before + '"/></w:pPr>' } else { '' }
    return '<w:p>' + $ppr + (Get-TkRun $Text $Bold $Color $Size) + '</w:p>'
}
function Get-TkNice([string]$k) { return ([regex]::Replace($k, '([a-z])([A-Z])', '$1 $2')) }
function Get-TkCols($Rows) {
    $cols = New-Object System.Collections.Generic.List[string]
    foreach ($r in @($Rows | Select-Object -First 50)) {
        if ($null -eq $r) { continue }
        if ($r -is [System.Collections.IDictionary]) { $names = @($r.Keys) }
        elseif ($r -is [string] -or $r.GetType().IsValueType) { $names = @('Value') }
        else { $names = @($r.PSObject.Properties | ForEach-Object { $_.Name }) }
        foreach ($nm in $names) { if (-not $cols.Contains("$nm") -and -not "$nm".StartsWith('_')) { $cols.Add("$nm") } }
    }
    return ,$cols.ToArray()
}
function Get-TkCell($Row, [string]$Col) {
    if ($null -eq $Row) { return '' }
    if ($Row -is [string] -or $Row.GetType().IsValueType) { return "$Row" }
    if ($Row -is [System.Collections.IDictionary]) { $v = $Row[$Col] } else { $v = $Row.$Col }
    if ($null -eq $v) { return '' }
    if ($v -is [System.Collections.IEnumerable] -and $v -isnot [string]) { return ((@($v) | ForEach-Object { "$_" }) -join ', ') }
    return "$v"
}
function Get-TkTable($Rows, [int]$Max = 500) {
    $rows = @($Rows | Where-Object { $null -ne $_ })
    $cols = Get-TkCols $rows
    if (-not $cols.Count -or -not $rows.Count) { return (Get-TkPara 'Nothing found.' $false '5B6478') }
    $b = '<w:top w:val="single" w:sz="4" w:space="0" w:color="D0D5DD"/><w:left w:val="single" w:sz="4" w:space="0" w:color="D0D5DD"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="D0D5DD"/><w:right w:val="single" w:sz="4" w:space="0" w:color="D0D5DD"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="D0D5DD"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="D0D5DD"/>'
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblBorders>' + $b + '</w:tblBorders><w:tblCellMar><w:left w:w="80" w:type="dxa"/><w:right w:w="80" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>')
    foreach ($c in $cols) { [void]$sb.Append('<w:gridCol/>') }
    [void]$sb.Append('</w:tblGrid><w:tr><w:trPr><w:tblHeader/></w:trPr>')
    foreach ($c in $cols) { [void]$sb.Append('<w:tc><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="1F2937"/></w:tcPr><w:p>' + (Get-TkRun (Get-TkNice $c) $true 'FFFFFF' 18) + '</w:p></w:tc>') }
    [void]$sb.Append('</w:tr>')
    $i = 0
    foreach ($r in $rows) {
        $i++; if ($i -gt $Max) { break }
        [void]$sb.Append('<w:tr><w:trPr><w:cantSplit/></w:trPr>')
        foreach ($c in $cols) {
            $v = Get-TkCell $r $c
            $fill = ''
            if ($c -match '^(Level|Status|Risk|Result|MFA|SPF|DKIM|DMARC)$') {
                if ($v -match '^(Problem|Critical|High|Failed|Missing|No\b|Off\b|Blocked)') { $fill = 'FDE2E2' }
                elseif ($v -match '^(Warning|Medium|Skipped|Unknown|p=none)') { $fill = 'FDF0D8' }
                elseif ($v -match '^(OK|Healthy|Low|Done|Yes\b|On\b|Enabled)') { $fill = 'DCFCE7' }
                elseif ($v -match '^Info') { $fill = 'DBEAFE' }
            }
            $tcpr = if ($fill) { '<w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="' + $fill + '"/></w:tcPr>' } else { '' }
            [void]$sb.Append('<w:tc>' + $tcpr + '<w:p>' + (Get-TkRun $v $false '' 18) + '</w:p></w:tc>')
        }
        [void]$sb.Append('</w:tr>')
    }
    [void]$sb.Append('</w:tbl>')
    if ($rows.Count -gt $Max) { [void]$sb.Append((Get-TkPara ('Showing the first {0} of {1} rows. All rows are in Report.xlsx and Report.json.' -f $Max, $rows.Count) $false '5B6478' 18)) }
    return $sb.ToString()
}
function Save-TkWord([string]$Title, [string]$Summary, [hashtable]$All) {
    Add-Type -AssemblyName System.IO.Compression -ErrorAction SilentlyContinue
    Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
    $red = 'E60000'; $grey = '5B6478'
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append((Get-TkPara 'M365 Support Toolkit' $true $red 20))
    [void]$sb.Append((Get-TkPara $Title $true '111827' 40))
    [void]$sb.Append((Get-TkPara ('Tenant: {0}    Run by: {1}    Date: {2}' -f $Script:Tenant, $Script:RunBy, (Get-Date).ToString('yyyy-MM-dd HH:mm')) $false $grey 18))
    [void]$sb.Append((Get-TkPara ('Tool: {0}  v{1}    Computer: {2}    Session: {3}' -f $Script:Tool.Name, $Script:Tool.Version, $env:COMPUTERNAME, $Script:TkSession) $false $grey 18))
    [void]$sb.Append((Get-TkPara 'Summary' $true $red 28 240))
    [void]$sb.Append((Get-TkPara $Summary))
    $find = @(); if ($All.ContainsKey('Findings')) { $find = @($All['Findings']) }
    $todo = @($find | Where-Object { "$($_.Level)" -in 'Problem', 'Warning' -and "$($_.Fix)" })
    [void]$sb.Append((Get-TkPara 'What to do now' $true $red 28 240))
    if ($todo.Count) {
        $k = 0
        foreach ($t in $todo) {
            $k++
            $who = if ($t.PSObject.Properties['Sender'] -and $t.Sender) { ' (' + $t.Sender + ')' } else { '' }
            [void]$sb.Append((Get-TkPara ('{0}. [{1}] {2}{3}: {4}' -f $k, $t.Level, $t.Check, $who, $t.Found) $true $(if ("$($t.Level)" -eq 'Problem') { 'B91C1C' } else { 'B45309' }) 0 120))
            [void]$sb.Append((Get-TkPara ('How to fix: ' + $t.Fix)))
        }
    } else { [void]$sb.Append((Get-TkPara 'Nothing urgent was found.' $false '15803D')) }
    $keys = @($All.Keys | Where-Object { $_ -eq 'Findings' }) + @($All.Keys | Where-Object { $_ -ne 'Findings' } | Sort-Object)
    foreach ($key in $keys) {
        $rows = @($All[$key] | Where-Object { $null -ne $_ })
        [void]$sb.Append((Get-TkPara ('{0} ({1})' -f (Get-TkNice $key), $rows.Count) $true $red 26 240))
        [void]$sb.Append((Get-TkTable $rows))
    }
    [void]$sb.Append((Get-TkPara 'About this report' $true $red 26 240))
    [void]$sb.Append((Get-TkPara ($Script:Tool.Intro + ' The same results are in Report.xlsx, Report.json and Report.html. Every step and every answer typed during the run is in Activity log.json (protected with a SHA-256 chain).') $false $grey 18))
    [void]$sb.Append((Get-TkPara 'Made with M365 Support Toolkit - Designed by Khaled Wefky' $false $grey 16))
    $ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
    $doc = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ' + $ns + '><w:body>' + $sb.ToString() + '<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="850" w:right="850" w:bottom="850" w:left="850" w:header="400" w:footer="400" w:gutter="0"/></w:sectPr></w:body></w:document>'
    $parts = [ordered]@{
        '[Content_Types].xml' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>'
        '_rels/.rels' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
        'word/_rels/document.xml.rels' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'
        'word/styles.xml' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Segoe UI" w:hAnsi="Segoe UI" w:eastAsia="Segoe UI" w:cs="Segoe UI"/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="80" w:line="264" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style></w:styles>'
        'word/document.xml' = $doc
    }
    $path = Join-Path $Script:ReportDir 'Report.docx'
    if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path -Force }
    $fs = [System.IO.File]::Open($path, [System.IO.FileMode]::Create)
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            foreach ($e in $parts.GetEnumerator()) {
                $entry = $zip.CreateEntry($e.Key)
                $w = New-Object System.IO.StreamWriter($entry.Open(), (New-Object System.Text.UTF8Encoding($false)))
                try { $w.Write($e.Value) } finally { $w.Dispose() }
            }
        } finally { $zip.Dispose() }
    } finally { $fs.Dispose() }
}
function Save-TkExcel([hashtable]$All) {
    $keys = @($All.Keys | Where-Object { $_ -eq 'Findings' -and @($All[$_]).Count }) + @($All.Keys | Where-Object { $_ -ne 'Findings' -and @($All[$_]).Count } | Sort-Object)
    if (-not $keys.Count) { return }
    if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
        Write-Inf 'The Excel report needs the free ImportExcel module. It is installed for your Windows account only.'
        if (Read-YesNo 'Install it now?' $true) {
            try {
                $nuget = Get-PackageProvider -ListAvailable -Name NuGet -ErrorAction SilentlyContinue | Where-Object { $_.Version -ge [version]'2.8.5.201' }
                if (-not $nuget) { Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Scope CurrentUser -Force | Out-Null }
            } catch {}
            try { Install-Module -Name ImportExcel -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop; Write-Ok 'ImportExcel installed' }
            catch { Write-Wrn "ImportExcel could not be installed ($($_.Exception.Message))." }
        }
    }
    if (Get-Module -ListAvailable -Name ImportExcel) {
        try {
            Import-Module ImportExcel -ErrorAction Stop
            $x = Join-Path $Script:ReportDir 'Report.xlsx'
            if (Test-Path -LiteralPath $x) { Remove-Item -LiteralPath $x -Force }
            foreach ($k in $keys) {
                $ws = $k.Substring(0, [Math]::Min(31, $k.Length))
                @($All[$k]) | Export-Excel -Path $x -WorksheetName $ws -AutoSize -FreezeTopRow -BoldTopRow -TableStyle Medium2 -TableName ('T' + ($k -replace '[^A-Za-z0-9]', ''))
            }
            Write-Ok 'Excel report saved: Report.xlsx'
            return
        } catch { Write-Wrn "Excel could not be created ($($_.Exception.Message)). CSV files are saved instead." }
    }
    foreach ($k in $keys) { @($All[$k]) | Export-Csv -LiteralPath (Join-Path $Script:ReportDir "$k.csv") -NoTypeInformation -Encoding UTF8 }
    Write-Ok 'CSV files saved (they open in Excel)'
}
function Save-ToolkitReport {
    param([string]$Title, [string]$Summary, $Data, [hashtable]$Tables = @{})
    $payload = [ordered]@{ tool = $Script:Tool.Name; version = $Script:Tool.Version; title = $Title; tenant = $Script:Tenant; runBy = $Script:RunBy; time = (Get-Date).ToString('s'); session = $Script:TkSession; activityLog = 'Activity log.json'; summary = $Summary; data = $Data }
    $json = $payload | ConvertTo-Json -Depth 8
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText((Join-Path $Script:ReportDir 'Report.json'), $json, $utf8)
    $html = $Script:HtmlTemplate.Replace('__TITLE__', [System.Net.WebUtility]::HtmlEncode($Title)).Replace('__JSON__', $json.Replace('</', '<\/'))
    [System.IO.File]::WriteAllText((Join-Path $Script:ReportDir 'Report.html'), $html, $utf8)
    Write-Ok 'Web report saved: Report.html (works offline)'
    $all = @{}
    foreach ($k in @($Tables.Keys)) { $all["$k"] = @($Tables[$k]) }
    if ($Data -is [System.Collections.IDictionary]) {
        foreach ($k in @($Data.Keys)) {
            if ($all.ContainsKey("$k")) { continue }
            $v = $Data[$k]
            if ($v -is [System.Collections.IDictionary]) { $all["$k"] = @($v.Keys | ForEach-Object { [pscustomobject]@{ Setting = "$_"; Value = "$($v[$_])" } }) }
            elseif ($v -is [array] -and @($v).Count) { $all["$k"] = @($v) }
        }
    }
    Save-TkExcel $all
    try { Save-TkWord -Title $Title -Summary $Summary -All $all; Write-Ok 'Word report saved: Report.docx' }
    catch { Write-Wrn "The Word report could not be created ($($_.Exception.Message))." }
    Add-TkEvent 'Event' 'Reports saved: Report.docx, Report.xlsx, Report.json, Report.html'
    Save-TkLog
}
function Complete-Toolkit {
    Add-TkEvent 'Event' 'Session ended'
    Save-TkLog
    if ($Script:ReportDir -and (Test-Path -LiteralPath $Script:ReportDir)) {
        Write-Host ''
        Write-Host "  Report folder: $Script:ReportDir" -ForegroundColor Cyan
        foreach ($nm in 'Report.docx', 'Report.xlsx', 'Report.html', 'Report.json', 'Activity log.json') {
            if (Test-Path -LiteralPath (Join-Path $Script:ReportDir $nm)) { Write-Host "    - $nm" -ForegroundColor Gray }
        }
        $h = Join-Path $Script:ReportDir 'Report.html'
        if (Test-Path -LiteralPath $h) { try { Start-Process -FilePath $h } catch {} }
    }
    try { if (Get-Module -Name Microsoft.Graph.Authentication) { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } } catch {}
    try { if (Get-Module -Name ExchangeOnlineManagement) { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null } } catch {}
    Write-Host ''
    Read-Host '  Press Enter to close' | Out-Null
    Save-TkLog $true
    $Script:TkSealed = $true
}
# ===== end of M365TK-PATCH-B1 =====
$Script:HtmlTemplate = @'
<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>__TITLE__</title>
<style>body{margin:0;padding:20px;background:#f7f8fb}@media (prefers-color-scheme:dark){body{background:#0b0f19}}.wrap{max-width:1180px;margin:0 auto}
.tkr{--bd:#e4e8ef;--mu:#5b6478;--s1:#fff;--s2:#f3f5f9;--tx:#0f172a;color:var(--tx);font:14px/1.55 "Segoe UI",system-ui,Arial,sans-serif}
.tkr.dark{--bd:#243049;--mu:#9aa4ba;--s1:#121826;--s2:#1a2233;--tx:#e6e9f2}
.tkr .hero{border-radius:18px;padding:22px;color:#fff;background:linear-gradient(120deg,#15803d,#22c55e);margin-bottom:14px}
.tkr .hero.wa{background:linear-gradient(120deg,#b45309,#f59e0b)}.tkr .hero.ba{background:linear-gradient(120deg,#b91c1c,#ef4444)}
.tkr .hrow{display:flex;gap:18px;align-items:center;flex-wrap:wrap}.tkr .hero small{opacity:.85}.tkr .hero h1{margin:2px 0;font-size:24px;color:#fff}
.tkr .hero .meta{opacity:.9;font-size:13px}.tkr .verdict{margin-top:6px;font-weight:700}
.tkr .ring{position:relative;width:96px;height:96px;flex:none}.tkr .ring svg{width:96px;height:96px;transform:rotate(-90deg)}.tkr .ring b{position:absolute;inset:0;display:grid;place-items:center;font-size:28px}
.tkr .bar{display:flex;gap:8px;flex-wrap:wrap;margin-top:14px}.tkr .bar button{border:1px solid rgba(255,255,255,.5);background:rgba(255,255,255,.15);color:#fff;border-radius:9px;padding:7px 12px;font:inherit;font-weight:600;cursor:pointer}
.tkr .kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(130px,1fr));gap:10px;margin-bottom:12px}
.tkr .kpi{background:var(--s1);border:1px solid var(--bd);border-radius:14px;padding:12px}.tkr .kpi b{display:block;font-size:22px}.tkr .kpi span{color:var(--mu);font-size:12.5px}
.tkr .find input{width:100%;box-sizing:border-box;padding:11px 14px;border:1px solid var(--bd);border-radius:12px;background:var(--s1);color:var(--tx);font:inherit;margin-bottom:12px}
.tkr details.sec{background:var(--s1);border:1px solid var(--bd);border-radius:14px;margin-bottom:10px;overflow:hidden}
.tkr summary{cursor:pointer;padding:13px 16px;font-weight:700;display:flex;gap:8px;align-items:center}.tkr summary .n{background:var(--s2);border-radius:999px;padding:0 8px;font-size:12px;color:var(--mu)}.tkr summary .dots{margin-inline-start:auto;display:flex;gap:4px}
.tkr .tw{overflow-x:auto}.tkr table{border-collapse:collapse;width:100%}.tkr th{background:var(--s2);text-align:start;padding:8px 11px;font-size:12.5px;cursor:pointer;white-space:nowrap}.tkr td{border-top:1px solid var(--bd);padding:8px 11px;vertical-align:top;font-size:13px}
.tkr .kv{display:grid;grid-template-columns:minmax(120px,32%) 1fr}.tkr .kv>div{padding:8px 14px;border-top:1px solid var(--bd)}.tkr .kv>div:nth-child(odd){color:var(--mu);background:var(--s2)}
.tkr .chip{display:inline-block;border-radius:999px;padding:1px 9px;font-size:12px;font-weight:700;background:var(--s2)}
.tkr .c-ba{background:#fde2e2;color:#b91c1c}.tkr .c-wa{background:#fdf0d8;color:#b45309}.tkr .c-ok{background:#dcfce7;color:#15803d}.tkr .c-in{background:#dbeafe;color:#1d4ed8}
.tkr .empty{padding:14px 16px;color:var(--mu)}.tkr .foot{color:var(--mu);font-size:12px;text-align:center;margin-top:16px}
@media print{.tkr .bar,.tkr .find{display:none}.tkr details.sec{break-inside:avoid}}
</style></head><body><div class="wrap" id="root"></div>
<script type="application/json" id="tkdata">__JSON__</script>
<script>
/* M365 Support Toolkit - report renderer (same code on the website and inside the reports) */
window.TKRender=function(root,P,opts){
opts=opts||{};
var esc=function(s){return String(s==null?'':s).replace(/[&<>"']/g,function(m){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[m];});};
var nice=function(k){return String(k).replace(/([a-z])([A-Z])/g,'$1 $2').replace(/^./,function(c){return c.toUpperCase();});};
var forced=null,raw=P;
if(P&&!P.tool&&(P.report||P.findings)){
 var fs=Array.isArray(P.findings)?P.findings:[],cnt={Critical:0,Warning:0,Healthy:0,Info:0};
 fs.forEach(function(f){if(cnt[f.level]!=null)cnt[f.level]++;});
 var Q={tool:String(P.generatedBy||'').replace(/^M365 Support Toolkit\s*/,''),version:'',title:(P.report||'Report')+(P.subject?' \u2013 '+P.subject:''),tenant:P.tenant||'',time:String(P.generated||'').replace(' ','T'),data:{}};
 Q.summary=fs.length?'Critical: '+cnt.Critical+'  Warning: '+cnt.Warning+'  Healthy: '+cnt.Healthy+'  Info: '+cnt.Info:'';
 if(fs.length)Q.data.Findings=fs.map(function(f){return {Level:f.level,Finding:f.finding};});
 Object.keys(P.data||{}).forEach(function(k){Q.data[k]=P.data[k];});
 forced=cnt.Critical?'ba':cnt.Warning?'wa':'';P=Q;
}
var sum=String(P.summary||''),score=(sum.match(/Score:\s*(\d+)/i)||[])[1],verdict=(sum.match(/Verdict:\s*([^\n]+)/i)||[])[1]||'';
var tone='';
if(forced!=null)tone=forced;else if(score!=null)tone=+score>=80?'':+score>=55?'wa':'ba';
else if(/HIGH/i.test(verdict))tone='ba';else if(/MEDIUM|Problem(s)?:\s*[1-9]|Failed:\s*[1-9]|Errors:\s*[1-9]/i.test(verdict+' '+sum))tone='wa';else if(/Warning(s)?:\s*[1-9]/i.test(sum))tone='wa';
var kpis=[];sum.split('\n').forEach(function(l){var m=l.match(/^([^:]{2,40}):\s*(.+)$/);if(m&&!/Verdict|Tenant|Score/i.test(m[1]))m[2].split(/\s{2,}/).forEach(function(part){var mm=part.match(/^([^:]+):\s*(.+)$/);if(mm)kpis.push([mm[1],mm[2]]);else kpis.push([m[1],part]);});});
function level(v){v=String(v);if(/^(critical|high|problem|failed|false|bad|no|missing|off|blocked)\b/i.test(v))return 'c-ba';if(/^(medium|warning|warn|unknown|skipped|p=none)/i.test(v))return 'c-wa';if(/^(healthy|ok|low|done|yes|true|on|success|active|removed|restored|enabled)\b/i.test(v))return 'c-ok';if(/^info/i.test(v))return 'c-in';return '';}
var CHIP=/^(level|status|risk|result|mfa|enabled|dkim|spf|dmarc)$/i,data=P.data||{},secs=[];
Object.keys(data).forEach(function(k){var v=data[k];
 if(Array.isArray(v))secs.push({t:nice(k),a:v});
 else if(v&&typeof v==='object'){var ks=Object.keys(v);if(ks.every(function(x){return v[x]==null||typeof v[x]!=='object';}))secs.push({t:nice(k),kv:v,a:ks});else ks.forEach(function(x){secs.push({t:nice(x),a:Array.isArray(v[x])?v[x]:[v[x]]});});}
 else if(typeof v==='string'&&v.length>40)secs.push({t:nice(k),tx:v,a:[v]});});
var scal=Object.keys(data).filter(function(k){var v=data[k];return v!=null&&typeof v!=='object'&&!(typeof v==='string'&&v.length>40)&&!(score!=null&&/^score$/i.test(k));});
var dark=opts.dark||(window.matchMedia&&matchMedia('(prefers-color-scheme: dark)').matches);
var h='<div class="tkr'+(dark?' dark':'')+'"><div class="hero '+tone+'"><div class="hrow">';
if(score!=null){var c=2*Math.PI*42,off=c*(1-Math.min(100,+score)/100);h+='<div class="ring"><svg viewBox="0 0 96 96"><circle cx="48" cy="48" r="42" fill="none" stroke="rgba(255,255,255,.25)" stroke-width="10"/><circle cx="48" cy="48" r="42" fill="none" stroke="#fff" stroke-width="10" stroke-linecap="round" stroke-dasharray="'+c+'" stroke-dashoffset="'+off+'"/></svg><b>'+esc(score)+'</b></div>';}
h+='<div style="flex:1;min-width:200px"><small>M365 Support Toolkit'+(P.tool?' \u00b7 '+esc(P.tool):'')+(P.version?' v'+esc(P.version):'')+'</small><h1>'+esc(P.title||nice(String(P.tool||'Report').replace(/^[A-Za-z]+-/,'')))+'</h1><div class="meta">'+esc(P.tenant||'')+(P.runBy?' \u00b7 '+esc(P.runBy):'')+(P.time?' \u00b7 '+esc(new Date(P.time).toLocaleString()):'')+'</div>'+(verdict?'<div class="verdict">'+esc(verdict)+'</div>':'')+'</div></div>';
h+='<div class="bar"><button type="button" data-a="print">Print / PDF</button><button type="button" data-a="copy">Copy JSON</button><button type="button" data-a="dl">Download JSON</button><button type="button" data-a="open">Open all</button></div></div>';
if(kpis.length||scal.length)h+='<div class="kpis">'+kpis.slice(0,8).map(function(x){return '<div class="kpi"><b>'+esc(x[1])+'</b><span>'+esc(x[0])+'</span></div>';}).join('')+scal.slice(0,4).map(function(k){return '<div class="kpi"><b>'+esc(data[k])+'</b><span>'+esc(nice(k))+'</span></div>';}).join('')+'</div>';
h+='<div class="find"><input type="search" placeholder="Search everything in this report..." aria-label="Search the report"></div>';
secs.forEach(function(s,si){
 var a=s.a.filter(function(x){return x!=null;}),objs=!s.kv&&a.length&&a.every(function(x){return typeof x==='object'&&!Array.isArray(x);}),bad=0,warn=0;
 if(objs)a.forEach(function(r){Object.keys(r).forEach(function(c){if(CHIP.test(c)){var l=level(r[c]);if(l==='c-ba')bad++;else if(l==='c-wa')warn++;}});});
 h+='<details class="sec"'+(si<3||bad?' open':'')+'><summary>'+esc(s.t)+' <span class="n">'+a.length+'</span><span class="dots">'+(bad?'<span class="chip c-ba">'+bad+'</span>':'')+(warn?'<span class="chip c-wa">'+warn+'</span>':'')+'</span></summary>';
 if(s.kv)h+='<div class="kv">'+s.a.map(function(k){var v=s.kv[k],l=/^(yes|no|true|false|on|off|enabled|blocked)$/i.test(String(v))?level(v):'';return '<div>'+esc(k)+'</div><div>'+(l?'<span class="chip '+l+'">'+esc(v)+'</span>':esc(v))+'</div>';}).join('')+'</div>';
 else if(s.tx!=null)h+='<div class="empty" style="white-space:pre-wrap;color:inherit">'+esc(s.tx)+'</div>';
 else if(!a.length)h+='<div class="empty">Nothing found.</div>';
 else if(objs){var cols=[];a.forEach(function(r){Object.keys(r).forEach(function(c){if(cols.indexOf(c)<0&&c.charAt(0)!=='_')cols.push(c);});});
  h+='<div class="tw"><table><thead><tr>'+cols.map(function(c,ci){return '<th data-c="'+ci+'">'+esc(c)+'</th>';}).join('')+'</tr></thead><tbody>'+a.map(function(r){return '<tr>'+cols.map(function(c){var v=r[c];if(Array.isArray(v))v=v.join(', ');else if(v&&typeof v==='object')v=JSON.stringify(v);var l=CHIP.test(c)?level(v):'';return '<td>'+(CHIP.test(c)&&v!==''&&v!=null?'<span class="chip '+l+'">'+esc(v)+'</span>':esc(v))+'</td>';}).join('')+'</tr>';}).join('')+'</tbody></table></div>';}
 else h+='<div class="kv">'+a.map(function(v,i){return '<div>'+(i+1)+'</div><div>'+esc(typeof v==='object'?JSON.stringify(v):v)+'</div>';}).join('')+'</div>';
 h+='</details>';});
h+='<div class="foot">Made with M365 Support Toolkit \u00b7 This page works offline and does not send your data anywhere.</div></div>';
root.innerHTML=h;var R=root.querySelector('.tkr'),json=JSON.stringify(raw,null,2);
R.querySelector('.bar').addEventListener('click',function(e){var b=e.target.closest('button');if(!b)return;var a=b.getAttribute('data-a');
 if(a==='print')window.print();
 if(a==='open')R.querySelectorAll('details.sec').forEach(function(d){d.open=true;});
 if(a==='dl'){var u=URL.createObjectURL(new Blob([json],{type:'application/json'})),l=document.createElement('a');l.href=u;l.download=(P.tool||'Report')+'.json';document.body.appendChild(l);l.click();l.remove();setTimeout(function(){URL.revokeObjectURL(u);},3000);}
 if(a==='copy'){var done=function(){b.textContent='Copied \u2713';setTimeout(function(){b.textContent='Copy JSON';},1800);};var fb=function(){var t=document.createElement('textarea');t.value=json;document.body.appendChild(t);t.select();try{document.execCommand('copy');done();}catch(x){}t.remove();};if(navigator.clipboard&&window.isSecureContext)navigator.clipboard.writeText(json).then(done,fb);else fb();}});
var inp=R.querySelector('.find input');inp.addEventListener('input',function(){var q=inp.value.trim().toLowerCase();R.querySelectorAll('details.sec').forEach(function(d){var hit=0;d.querySelectorAll('tbody tr').forEach(function(r){var ok=!q||r.textContent.toLowerCase().indexOf(q)>-1;r.style.display=ok?'':'none';if(ok)hit++;});var all=d.textContent.toLowerCase().indexOf(q)>-1;d.style.display=(!q||hit||all)?'':'none';if(q&&(hit||all))d.open=true;});});
R.querySelectorAll('th').forEach(function(th){th.addEventListener('click',function(){var tb=th.closest('table').tBodies[0],i=+th.getAttribute('data-c'),dir=th.getAttribute('data-d')==='1'?-1:1;th.setAttribute('data-d',dir===1?'1':'0');var rows=[].slice.call(tb.rows);rows.sort(function(x,y){var p=x.cells[i].textContent,q=y.cells[i].textContent,np=parseFloat(p),nq=parseFloat(q);return (!isNaN(np)&&!isNaN(nq)?np-nq:p.localeCompare(q))*dir;});rows.forEach(function(r){tb.appendChild(r);});});});
};
TKRender(document.getElementById('root'),JSON.parse(document.getElementById('tkdata').textContent));
</script></body></html>
'@
#endregion =================================================================


$Script:Tool = @{ Name = 'Check-OutboundMail'; Version = '1.1'; Title = 'Emails not sent or going to spam'; Intro = 'Finds out why emails are not sent to outside people, bounce, or land in spam. It only reads - nothing is changed.' }

function Get-TxtRecords([string]$Name) {
    try { return @(Resolve-DnsName -Name $Name -Type TXT -DnsOnly -ErrorAction Stop | Where-Object { $_.Type -eq 'TXT' } | ForEach-Object { ($_.Strings -join '') }) } catch { return @() }
}

function Main {
    Initialize-Toolkit -Modules @('ExchangeOnlineManagement')
    Connect-ToolkitExchange
    $senders = Read-Targets -What 'senders (the mailboxes that send the emails)' -Via Exchange
    $d = (Read-Host '  How many days of sent emails should I look at? (1-10, Enter = 2)').Trim()
    $days = 2; if ($d -match '^\d+$') { $days = [Math]::Max(1, [Math]::Min(10, [int]$d)) }

    $F = New-Object System.Collections.Generic.List[object]
    function Add-F($Level, $Sender, $Area, $Check, $Found, $Fix) { $F.Add([pscustomobject]@{ Level = $Level; Sender = $Sender; Area = $Area; Check = $Check; Found = "$Found"; Fix = "$Fix" }) }

    Write-Step 'Reading tenant settings'
    $accepted = @(Get-AcceptedDomain | ForEach-Object { "$($_.DomainName)".ToLower() })
    $blocked = $null
    try { $blocked = @(Get-BlockedSenderAddress -ErrorAction Stop | ForEach-Object { "$($_.SenderAddress)".ToLower() }); Write-Ok "Blocked senders list read ($($blocked.Count) blocked)" }
    catch { Write-Wrn 'Could not read the blocked senders list (needs Security Administrator). That check is Skipped.' }
    $policies = @(Get-HostedOutboundSpamFilterPolicy)
    $rules = @(Get-HostedOutboundSpamFilterRule -ErrorAction SilentlyContinue | Where-Object { "$($_.State)" -eq 'Enabled' } | Sort-Object Priority)
    $connectors = @(Get-OutboundConnector -ErrorAction SilentlyContinue | Where-Object { $_.Enabled })
    $dkim = @{}; try { Get-DkimSigningConfig | ForEach-Object { $dkim["$($_.Domain)".ToLower()] = [bool]$_.Enabled } } catch {}
    $mailRules = @(Get-TransportRule -ResultSize Unlimited -ErrorAction SilentlyContinue | Where-Object { "$($_.State)" -eq 'Enabled' -and ($_.RejectMessageReasonText -or $_.DeleteMessage -or $_.Quarantine -or $_.RedirectMessageTo -or $_.RouteMessageOutboundConnector -or $_.ModerateMessageByUser -or $_.ModerateMessageByManager) })
    Write-Ok "Read $($policies.Count) outbound spam policies, $($connectors.Count) outbound connectors and $($mailRules.Count) mail rules that can stop emails"

    $limits = New-Object System.Collections.Generic.List[object]
    $traffic = New-Object System.Collections.Generic.List[object]
    $failed = New-Object System.Collections.Generic.List[object]
    $domainRows = New-Object System.Collections.Generic.List[object]
    $doneDomains = @{}
    $start = (Get-Date).AddDays(-$days); $end = Get-Date
    $useV2 = [bool](Get-Command Get-MessageTraceV2 -ErrorAction SilentlyContinue)

    foreach ($s in $senders) {
        Write-Step "Sender: $s"
        try { $mb = Get-Mailbox -Identity $s -ErrorAction Stop } catch { Add-F 'Problem' $s 'Mailbox' 'Mailbox found' 'Not found' 'Check the address. It must be a mailbox in this tenant.'; Write-Bad 'Mailbox not found'; continue }
        $addr = "$($mb.PrimarySmtpAddress)".ToLower(); $dom = $addr.Split('@')[1]

        # 1) blocked by Microsoft
        if ($null -eq $blocked) { Add-F 'Skipped' $addr 'Restricted' 'Blocked from sending' 'Could not read the list' 'Sign in with Security Administrator to check.' }
        elseif ($blocked -contains $addr) {
            Add-F 'Problem' $addr 'Restricted' 'Blocked from sending' 'YES - Microsoft blocked this sender (Restricted entities)' 'This usually means the account sent spam. Run the Hacked account check first. Then release it in Microsoft Defender > Email & collaboration > Review > Restricted entities.'
            Write-Bad 'This sender is BLOCKED by Microsoft (Restricted entities)'
        } else { Add-F 'OK' $addr 'Restricted' 'Blocked from sending' 'Not blocked' ''; Write-Ok 'Not on the blocked senders list' }

        # 2) mailbox state
        if ("$($mb.RecipientTypeDetails)" -eq 'UserMailbox' -and $mb.AccountDisabled) { Add-F 'Warning' $addr 'Mailbox' 'Sign-in' 'Sign-in is blocked for this account' 'A blocked user cannot send from Outlook. Unblock the account if this is not on purpose.'; Write-Wrn 'Sign-in is blocked' }
        Add-F 'Info' $addr 'Mailbox' 'Largest email it can send' "$($mb.MaxSendSize)" 'Emails above this size are bounced with 5.2.3.'

        # 3) which outbound spam policy applies
        $applied = $null; $why = 'Default policy'
        foreach ($r in $rules) {
            $hit = ($r.From -and (@($r.From | ForEach-Object { "$_".ToLower() }) -contains $addr)) -or ($r.SenderDomainIs -and (@($r.SenderDomainIs | ForEach-Object { "$_".ToLower() }) -contains $dom))
            if ($hit) { $applied = $policies | Where-Object { $_.Name -eq $r.HostedOutboundSpamFilterPolicy } | Select-Object -First 1; $why = "Rule: $($r.Name)"; break }
            if ($r.FromMemberOf) { $why = "Default policy (a group-based rule '$($r.Name)' may apply instead)" }
        }
        if (-not $applied) { $applied = $policies | Where-Object { $_.IsDefault } | Select-Object -First 1 }
        if ($applied) {
            $lim = { param($v) if ([int]$v -eq 0) { 'Microsoft default' } else { "$v" } }
            $limits.Add([pscustomobject]@{ Sender = $addr; Policy = $applied.Name; Why = $why; ExternalPerHour = (& $lim $applied.RecipientLimitExternalPerHour); InternalPerHour = (& $lim $applied.RecipientLimitInternalPerHour); PerDay = (& $lim $applied.RecipientLimitPerDay); WhenCrossed = "$($applied.ActionWhenThresholdReached)"; AutoForwarding = "$($applied.AutoForwardingMode)" })
            if ("$($applied.ActionWhenThresholdReached)" -eq 'BlockUser') { Add-F 'Warning' $addr 'Limits' 'When the sending limit is crossed' 'The user is blocked until an admin releases them' 'Consider "Restrict the user from sending until the following day" so users are not blocked for long.' }
            else { Add-F 'OK' $addr 'Limits' 'Sending limits' "$($applied.Name): $($applied.ActionWhenThresholdReached)" '' }
            if ("$($applied.AutoForwardingMode)" -eq 'Off' -or "$($applied.AutoForwardingMode)" -eq 'Automatic') { Add-F 'Info' $addr 'Limits' 'Forwarding to outside' "$($applied.AutoForwardingMode) (outside forwarding is blocked)" 'Forwarded emails to outside addresses bounce with 5.7.520. This is the safe setting.' }
        }

        # 4) sent emails in the last days
        Write-Inf "Reading emails sent in the last $days day(s) ..."
        try {
            if ($useV2) { $tr = @(Get-MessageTraceV2 -SenderAddress $addr -StartDate $start -EndDate $end -ResultSize 5000 -ErrorAction Stop) }
            else { $tr = @(Get-MessageTrace -SenderAddress $addr -StartDate $start -EndDate $end -PageSize 5000 -ErrorAction Stop) }
            $ext = @($tr | Where-Object { $accepted -notcontains ("$($_.RecipientAddress)".Split('@')[-1].ToLower()) })
            $cnt = { param($set, $st) @($set | Where-Object { "$($_.Status)" -eq $st }).Count }
            $row = [pscustomobject]@{ Sender = $addr; Total = $tr.Count; ToOutside = $ext.Count; Delivered = (& $cnt $tr 'Delivered'); Failed = (& $cnt $tr 'Failed'); Pending = (& $cnt $tr 'Pending'); Spam = (& $cnt $tr 'FilteredAsSpam'); Quarantined = (& $cnt $tr 'Quarantined') }
            $traffic.Add($row)
            if (-not $tr.Count) { Add-F 'Info' $addr 'Sent emails' "Emails sent in the last $days day(s)" 'None found' 'If the user says they sent emails, they may be stuck in Outbox. Check Outlook is connected.' }
            elseif ($row.Failed -gt 0) { Add-F 'Warning' $addr 'Sent emails' 'Failed emails' "$($row.Failed) of $($tr.Count) failed" 'Open the Failed emails table. Use "Track an email" to read the bounce reason of each one.'; Write-Wrn "$($row.Failed) of $($tr.Count) emails failed" }
            else { Add-F 'OK' $addr 'Sent emails' 'Failed emails' "0 of $($tr.Count) failed" ''; Write-Ok "$($tr.Count) emails sent, none failed" }
            if ($row.Spam -gt 0) { Add-F 'Warning' $addr 'Sent emails' 'Sent emails flagged as spam' "$($row.Spam) email(s)" 'Microsoft thought these looked like spam. Check the account is not hacked, and check SPF/DKIM/DMARC below.' }
            foreach ($m in ($tr | Where-Object { "$($_.Status)" -in 'Failed','FilteredAsSpam','Quarantined' } | Select-Object -First 50)) {
                $failed.Add([pscustomobject]@{ Time = "$($m.Received)"; Sender = $addr; Recipient = "$($m.RecipientAddress)"; Subject = "$($m.Subject)"; Status = "$($m.Status)" })
            }
        } catch { Add-F 'Skipped' $addr 'Sent emails' 'Emails sent' 'Could not read message trace' "$($_.Exception.Message)" }

        # 5) the sender's domain
        if (-not $doneDomains.ContainsKey($dom)) {
            $doneDomains[$dom] = $true
            if ($dom -like '*.onmicrosoft.com') { $domainRows.Add([pscustomobject]@{ Domain = $dom; SPF = 'OK'; DKIM = 'OK'; DMARC = 'Microsoft domain'; Note = 'Microsoft manages this domain.' }) }
            else {
                $spf = @(Get-TxtRecords $dom | Where-Object { $_ -match '^v=spf1' })
                $dm = @(Get-TxtRecords "_dmarc.$dom" | Where-Object { $_ -match '^v=DMARC1' }) | Select-Object -First 1
                if ($spf.Count -eq 0) { $spfS = 'Missing'; Add-F 'Problem' $addr 'Domain' "SPF for $dom" 'No SPF record' 'Add TXT record: v=spf1 include:spf.protection.outlook.com -all' }
                elseif ($spf.Count -gt 1) { $spfS = 'Problem'; Add-F 'Problem' $addr 'Domain' "SPF for $dom" "$($spf.Count) SPF records" 'Merge them into ONE SPF record. Two records make SPF fail.' }
                elseif ($spf[0] -notmatch 'spf\.protection\.outlook\.com') { $spfS = 'Warning'; Add-F 'Warning' $addr 'Domain' "SPF for $dom" $spf[0] 'Add include:spf.protection.outlook.com to the SPF record.' }
                else { $spfS = 'OK'; Add-F 'OK' $addr 'Domain' "SPF for $dom" $spf[0] '' }
                $dk = if ($dkim.ContainsKey($dom)) { if ($dkim[$dom]) { 'On' } else { 'Off' } } else { 'Off' }
                if ($dk -eq 'Off') { Add-F 'Warning' $addr 'Domain' "DKIM for $dom" 'DKIM is off' 'Turn on DKIM in Microsoft Defender > Email authentication settings > DKIM (add the 2 CNAME records first).' } else { Add-F 'OK' $addr 'Domain' "DKIM for $dom" 'On' '' }
                if (-not $dm) { $dmS = 'Missing'; Add-F 'Warning' $addr 'Domain' "DMARC for $dom" 'No DMARC record' 'Add TXT record _dmarc with: v=DMARC1; p=none; then move to quarantine and reject.' }
                else { $p = if ($dm -match 'p=(\w+)') { $Matches[1] } else { '?' }; $dmS = "p=$p"; Add-F $(if ($p -eq 'none') { 'Info' } else { 'OK' }) $addr 'Domain' "DMARC for $dom" $dm $(if ($p -eq 'none') { 'p=none only reports. Move to quarantine when ready.' } else { '' }) }
                $domainRows.Add([pscustomobject]@{ Domain = $dom; SPF = $spfS; DKIM = $dk; DMARC = $dmS; Note = '' })
                Write-Inf "Domain $dom - SPF: $spfS  DKIM: $dk  DMARC: $dmS"
            }
        }
    }

    foreach ($c in $connectors) { Add-F 'Info' '(all)' 'Connectors' "Outbound connector: $($c.Name)" ("Sends to: " + (@($c.RecipientDomains) -join ', ') + $(if ($c.SmartHosts) { ' via ' + (@($c.SmartHosts) -join ', ') } else { '' })) 'If emails fail to some domains only, check this connector and its smart host.' }
    foreach ($r in $mailRules) { Add-F 'Info' '(all)' 'Mail rules' "Mail rule that can stop emails: $($r.Name)" ("$($r.Description)" -replace '\s+', ' ') 'Check if this rule matches the problem emails.' }

    $pb = @($F | Where-Object { $_.Level -eq 'Problem' }).Count; $wn = @($F | Where-Object { $_.Level -eq 'Warning' }).Count; $ok = @($F | Where-Object { $_.Level -eq 'OK' }).Count
    $isBlocked = @($F | Where-Object { $_.Area -eq 'Restricted' -and $_.Level -eq 'Problem' }).Count
    $verdict = if ($isBlocked) { 'HIGH - at least one sender is blocked by Microsoft. Check the account for a hack first.' } elseif ($pb) { 'Problems found - see the list.' } elseif ($wn) { 'Some warnings - see the list.' } else { 'No problems found for sending.' }
    $summary = "Checked: $($senders.Count) sender(s)  Days: $days`nProblems: $pb  Warnings: $wn  OK: $ok`nVerdict: $verdict"
    $data = [ordered]@{ Findings = @($F | Sort-Object @{ Expression = { @{ Problem = 0; Warning = 1; Skipped = 2; Info = 3; OK = 4 }[$_.Level] } }); SendingLimits = @($limits); SentEmails = @($traffic); FailedEmails = @($failed); Domains = @($domainRows) }
    Write-Step 'Saving the report'
    Save-ToolkitReport -Title 'Emails not sent or going to spam' -Summary $summary -Data $data -Tables @{ Findings = $data.Findings; Limits = @($limits); SentEmails = @($traffic); FailedEmails = @($failed); Domains = @($domainRows) }
    Write-Host ''
    Write-Host "  Result: $verdict" -ForegroundColor $(if ($isBlocked -or $pb) { 'Red' } elseif ($wn) { 'Yellow' } else { 'Green' })
}

#region ===== Run =====
try { Main }
catch { Write-Host ''; Write-Bad ('Error: ' + $_.Exception.Message); Add-ToolkitLog ("$($_.ScriptStackTrace)") }
finally { Complete-Toolkit }
#endregion
