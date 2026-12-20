<#
    Get-TenantHealthCheck.ps1  -  M365 Support Toolkit
    Read-only. One report with a score for the whole tenant: admins, MFA, Conditional Access,
    app consent, guests, licenses, audit log, mailbox forwarding, DKIM, SPF and DMARC.
    How to run: right-click the file > Run with PowerShell.
    Designed by Khaled Wefky
#>
$ToolName    = 'Get-TenantHealthCheck'
$ToolVersion = '1.0'
#region ===== M365 Support Toolkit shared helpers v3.0 (the same block is in every script) =====
$ErrorActionPreference = 'Stop'
$ProgressPreference    = 'SilentlyContinue'
$script:TK = [ordered]@{
    Tool = $ToolName; Version = $ToolVersion; Started = Get-Date
    Log = New-Object System.Collections.ArrayList
    Changes = New-Object System.Collections.ArrayList
    Folder = $null; Tenant = ''; TenantName = ''; Admin = ''; AdminName = ''
    Graph = $false; Exchange = $false
}

function Add-TKLog { param([string]$Kind, [string]$Text)
    [void]$script:TK.Log.Add([pscustomobject]@{ Time = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'); Kind = $Kind; Text = $Text })
}

function Get-TKWidth { try { $w = [Console]::WindowWidth - 6 } catch { $w = 80 }; if ($w -lt 50) { $w = 50 }; if ($w -gt 96) { $w = 96 }; return $w }

function Split-TKText { param([string]$Text, [int]$Width)
    $out = New-Object System.Collections.ArrayList
    foreach ($para in ($Text -split "`n")) {
        $line = ''
        foreach ($word in ($para -split ' ')) {
            if (($line.Length + $word.Length + 1) -gt $Width -and $line.Length -gt 0) { [void]$out.Add($line); $line = $word }
            elseif ($line.Length -eq 0) { $line = $word } else { $line = "$line $word" }
        }
        [void]$out.Add($line)
    }
    return $out
}

# Green = safe, Blue = please read, Yellow = will change something, Red = hard or impossible to undo
function Write-Box { param([string]$Text, [ValidateSet('Green','Blue','Yellow','Red','Gray')][string]$Color = 'Blue', [string]$Title = '')
    $fc = @{ Green = 'Green'; Blue = 'Cyan'; Yellow = 'Yellow'; Red = 'Red'; Gray = 'Gray' }[$Color]
    $w = Get-TKWidth
    Write-Host ''
    Write-Host ('+' + ('-' * ($w + 2)) + '+') -ForegroundColor $fc
    if ($Title) {
        Write-Host ('| ' + $Title.ToUpper().PadRight($w) + ' |') -ForegroundColor $fc
        Write-Host ('|' + (' ' * ($w + 2)) + '|') -ForegroundColor $fc
    }
    foreach ($l in (Split-TKText $Text $w)) { Write-Host ('| ' + $l.PadRight($w) + ' |') -ForegroundColor $fc }
    Write-Host ('+' + ('-' * ($w + 2)) + '+') -ForegroundColor $fc
    Add-TKLog 'screen' ((@($Title, $Text) | Where-Object { $_ }) -join ': ')
}

function Write-Step { param([string]$Text) Write-Host ''; Write-Host ">> $Text" -ForegroundColor White; Add-TKLog 'step' $Text }
function Write-Wait { param([string]$Text = '') $t = 'Please wait, we are working for you...'; if ($Text) { $t = "$t ($Text)" }; Write-Host "   $t" -ForegroundColor DarkYellow }
function Write-Ok   { param([string]$Text) Write-Host "   [OK] $Text" -ForegroundColor Green; Add-TKLog 'ok' $Text }
function Write-Warn { param([string]$Text) Write-Host "   [!]  $Text" -ForegroundColor Yellow; Add-TKLog 'warning' $Text }
function Write-Bad  { param([string]$Text) Write-Host "   [X]  $Text" -ForegroundColor Red; Add-TKLog 'problem' $Text }
function Write-Info { param([string]$Text) Write-Host "        $Text" -ForegroundColor Gray }

function Read-TK { param([string]$Prompt, [string[]]$Valid = @(), [string]$Default = '', [switch]$AllowEmpty)
    while ($true) {
        $p = $Prompt; if ($Default) { $p = "$Prompt [$Default]" }
        $a = Read-Host "   $p"
        if ($null -eq $a) { $a = '' }
        $a = $a.Trim()
        if (-not $a -and $Default) { $a = $Default }
        if (-not $a -and -not $AllowEmpty -and -not $Valid.Count) { Write-Host '   Please type an answer.' -ForegroundColor Yellow; continue }
        if ($Valid.Count -and -not ($Valid | Where-Object { $_ -ieq $a })) { Write-Host ('   Please type one of: ' + ($Valid -join ', ')) -ForegroundColor Yellow; continue }
        Add-TKLog 'question' $Prompt
        Add-TKLog 'answer' $a
        return $a
    }
}

function Read-YesNo { param([string]$Prompt, [string]$Default = 'N') return ((Read-TK "$Prompt (Y/N)" -Valid @('Y','N','y','n') -Default $Default).ToUpper() -eq 'Y') }

function Read-FilePath { param([string]$Prompt)
    $p = Read-TK $Prompt
    $p = $p.Trim().Trim('"').Trim("'").Trim()
    if (-not (Test-Path -LiteralPath $p -PathType Leaf)) { throw "File not found: $p" }
    return (Resolve-Path -LiteralPath $p).Path
}

function Show-Banner { param([string]$What, [string]$Kind = 'Check')
    Clear-Host
    $w = Get-TKWidth
    Write-Host ('=' * ($w + 4)) -ForegroundColor DarkRed
    Write-Host ("  M365 Support Toolkit  |  $ToolName v$ToolVersion") -ForegroundColor White
    Write-Host ("  $What") -ForegroundColor Gray
    Write-Host ('=' * ($w + 4)) -ForegroundColor DarkRed
    if ($Kind -eq 'Fix') {
        Write-Box -Color Yellow -Title 'This tool makes changes' -Text 'It will show you a preview first and save a BACKUP before any change. Nothing changes until you type the number to confirm.'
    } else {
        Write-Box -Color Green -Title 'Read-only' -Text 'This script only reads information. It does not change anything in your tenant.'
    }
}

#---------------- environment ----------------
function Initialize-TKEnvironment { param([string[]]$Modules)
    Write-Step 'Preparing PowerShell on this PC'
    if ($PSVersionTable.PSVersion.Major -lt 5 -or ($PSVersionTable.PSVersion.Major -eq 5 -and $PSVersionTable.PSVersion.Minor -lt 1)) {
        throw 'PowerShell 5.1 or newer is needed. Install Windows Management Framework 5.1, or use PowerShell 7.'
    }
    try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch { }
    try { Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force -ErrorAction Stop } catch { }
    $missing = @($Modules | Where-Object { -not (Get-Module -ListAvailable -Name $_) })
    if ($missing.Count) {
        Write-Box -Color Blue -Title 'First run on this PC' -Text ("These official modules are needed: " + ($missing -join ', ') + ". They are installed for your Windows account only. No admin rights on the PC are needed.")
        if (-not (Read-YesNo 'Install them now?' 'Y')) { throw 'The needed modules were not installed. Run the script again and type Y.' }
        Write-Wait 'installing, this can take a few minutes the first time'
        $nuget = Get-PackageProvider -ListAvailable -Name NuGet -ErrorAction SilentlyContinue | Where-Object { $_.Version -ge [version]'2.8.5.201' }
        if (-not $nuget) { Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Scope CurrentUser -Force | Out-Null }
        try { if ((Get-PSRepository -Name PSGallery).InstallationPolicy -ne 'Trusted') { Set-PSRepository -Name PSGallery -InstallationPolicy Trusted } } catch { }
        foreach ($m in $missing) {
            Write-Info "Installing $m ..."
            Install-Module -Name $m -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
            Write-Ok "$m installed"
        }
    }
    foreach ($m in $Modules) {
        try { Import-Module $m -ErrorAction Stop -WarningAction SilentlyContinue | Out-Null }
        catch { throw "Could not load $m. Close ALL PowerShell windows and run the script again. ($($_.Exception.Message))" }
    }
    Write-Ok 'PowerShell is ready'
}

#---------------- sign in ----------------
function Connect-TK { param([string[]]$Scopes, [switch]$Exchange)
    Write-Step 'Sign in'
    Write-Info 'A Microsoft sign-in window will open. Use an admin account of the tenant you want to check.'
    if ($Scopes) {
        Connect-MgGraph -Scopes $Scopes -NoWelcome -ContextScope Process -ErrorAction Stop | Out-Null
        $script:TK.Graph = $true
        $ctx = Get-MgContext
        $me  = Invoke-G '/v1.0/me?$select=displayName,userPrincipalName'
        $org = (Invoke-G '/v1.0/organization?$select=id,displayName').value | Select-Object -First 1
        $script:TK.Tenant = $ctx.TenantId; $script:TK.TenantName = $org.displayName
        $script:TK.Admin = $me.userPrincipalName; $script:TK.AdminName = $me.displayName
        $miss = @($Scopes | Where-Object { $ctx.Scopes -notcontains $_ })
        if ($miss.Count) { Write-Warn ('These permissions were not granted, some checks may be skipped: ' + ($miss -join ', ')) }
    }
    if ($Exchange) {
        Write-Wait 'connecting to Exchange Online'
        $upn = $script:TK.Admin
        if ($upn) { Connect-ExchangeOnline -UserPrincipalName $upn -ShowBanner:$false -ErrorAction Stop | Out-Null }
        else { Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop | Out-Null }
        $script:TK.Exchange = $true
        if (-not $script:TK.TenantName) { try { $script:TK.TenantName = (Get-OrganizationConfig).DisplayName } catch { } }
    }
    $name = $script:TK.AdminName; if (-not $name) { $name = 'there' }
    Write-Box -Color Green -Title "Welcome, $name" -Text ("You are connected to: " + $script:TK.TenantName + "`nSigned in as: " + $script:TK.Admin)
}

function Disconnect-TK {
    if ($script:TK.Exchange) { try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null } catch { } }
    if ($script:TK.Graph)    { try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch { } }
}

#---------------- Microsoft Graph ----------------
function Invoke-G { param([string]$Uri, [string]$Method = 'GET', $Body = $null, [switch]$Eventual)
    $h = @{}; if ($Eventual) { $h['ConsistencyLevel'] = 'eventual' }
    for ($i = 1; $i -le 4; $i++) {
        try {
            if ($null -ne $Body) {
                $json = $Body | ConvertTo-Json -Depth 10 -Compress
                return Invoke-MgGraphRequest -Method $Method -Uri $Uri -Headers $h -Body $json -ContentType 'application/json' -OutputType PSObject -ErrorAction Stop
            }
            return Invoke-MgGraphRequest -Method $Method -Uri $Uri -Headers $h -OutputType PSObject -ErrorAction Stop
        } catch {
            $m = $_.Exception.Message
            if ($i -lt 4 -and ($m -match '429|TooManyRequests|503|504|ServiceUnavailable|GatewayTimeout')) { Start-Sleep -Seconds (3 * $i); continue }
            throw
        }
    }
}

function Get-GAll { param([string]$Uri, [switch]$Eventual, [int]$Max = 100000)
    $all = New-Object System.Collections.ArrayList
    $next = $Uri
    while ($next -and $all.Count -lt $Max) {
        $r = Invoke-G $next -Eventual:$Eventual
        if ($r.value) { foreach ($v in $r.value) { [void]$all.Add($v) } }
        $next = $r.'@odata.nextLink'
    }
    return $all
}

function Get-GError { param($Err)
    $m = "$($Err.Exception.Message)"
    if ($m -match 'Authorization_RequestDenied|Forbidden|403') { return 'Access denied (the signed-in admin does not have the right role or permission).' }
    if ($m -match 'Request_ResourceNotFound|NotFound|404') { return 'Not found.' }
    if ($m -match 'premium|P1|P2|license') { return 'This needs an Entra ID P1 or P2 license.' }
    if ($m.Length -gt 220) { $m = $m.Substring(0, 220) + '...' }
    return $m
}

function Get-GUser { param([string]$Id, [string]$Select = 'id,displayName,userPrincipalName,mail,accountEnabled,userType,assignedLicenses,usageLocation,jobTitle,department,createdDateTime,lastPasswordChangeDateTime')
    $enc = [uri]::EscapeDataString($Id.Trim())
    return Invoke-G "/v1.0/users/$enc`?`$select=$Select"
}

#---------------- who to work on ----------------
function Get-TKTemplatePath {
    $root = Join-Path ([Environment]::GetFolderPath('Desktop')) 'M365 Toolkit Reports'
    if (-not (Test-Path $root)) { New-Item -ItemType Directory -Path $root -Force | Out-Null }
    $t = Join-Path $root 'Users template.csv'
    "UserPrincipalName`r`nuser1@contoso.com`r`nuser2@contoso.com" | Set-Content -Path $t -Encoding UTF8
    return $t
}

function Read-TKListFile { param([string]$Path)
    $ext = [IO.Path]::GetExtension($Path).ToLower()
    $vals = @()
    if ($ext -eq '.txt') { $vals = Get-Content -LiteralPath $Path }
    elseif ($ext -eq '.csv' -or $ext -eq '.xlsx') {
        if ($ext -eq '.csv') { $rows = @(Import-Csv -LiteralPath $Path) }
        else {
            if (-not (Get-Module -ListAvailable -Name ImportExcel)) { throw 'Reading Excel files needs the ImportExcel module. Save the file as CSV, or run any Excel-report script once.' }
            Import-Module ImportExcel; $rows = @(Import-Excel -Path $Path)
        }
        if ($rows.Count) {
            $cols = @($rows[0].PSObject.Properties.Name)
            $col = $cols | Where-Object { $_ -match '^(userprincipalname|upn|email|e-mail|mail|emailaddress|user|primarysmtpaddress)$' } | Select-Object -First 1
            if (-not $col) { $col = $cols[0] }
            $vals = $rows | ForEach-Object { $_.$col }
        }
    } else { throw 'Use a CSV, Excel (.xlsx) or TXT file.' }
    return @($vals | ForEach-Object { "$_".Trim() } | Where-Object { $_ -match '@' } | Select-Object -Unique)
}

# Returns Graph user objects. -Single asks for one user only.
function Select-TKUsers { param([switch]$Single, [string]$Noun = 'user', [string]$Select = 'id,displayName,userPrincipalName,mail,accountEnabled,userType,assignedLicenses')
    if ($Single) {
        while ($true) {
            $u = Read-TK "Type the email address of the $Noun"
            try { $o = Get-GUser $u $Select; Write-Ok "$($o.displayName) <$($o.userPrincipalName)>"; return $o }
            catch { Write-Bad "Could not find $u. $(Get-GError $_)" }
        }
    }
    Write-Box -Color Blue -Title "Which ${Noun}s?" -Text "1  One: type one email address`n2  Several: type email addresses, separated by commas`n3  From a file: drag a CSV, Excel or TXT file (type T for a template)`n4  A group: all members of a group, including nested groups`n5  Everyone: all ${Noun}s, with filters"
    $c = Read-TK 'Choose 1-5' -Valid @('1','2','3','4','5')
    $ids = @()
    switch ($c) {
        '1' { $ids = @(Read-TK "Email address of the $Noun") }
        '2' { $ids = @((Read-TK 'Email addresses, separated by commas') -split '[,;\s]+' | Where-Object { $_ }) }
        '3' {
            $p = Read-TK 'Drag the file here and press Enter (or type T for a template)'
            if ($p -ieq 'T') {
                $t = Get-TKTemplatePath; Write-Ok "Template saved: $t"; try { Invoke-Item $t } catch { }
                $p = Read-TK 'Fill it in, save it, then drag it here and press Enter'
            }
            $p = $p.Trim().Trim('"').Trim("'")
            if (-not (Test-Path -LiteralPath $p)) { throw "File not found: $p" }
            $ids = Read-TKListFile $p
            Write-Ok "$($ids.Count) addresses found in the file"
        }
        '4' {
            $g = Read-TK 'Group name or group email address'
            $f = [uri]::EscapeDataString("displayName eq '$($g.Replace("'","''"))' or mail eq '$($g.Replace("'","''"))'")
            $grp = @((Invoke-G "/v1.0/groups?`$filter=$f&`$select=id,displayName,mail").value)
            if (-not $grp.Count) { throw "Group not found: $g" }
            if ($grp.Count -gt 1) { Write-Warn "$($grp.Count) groups have this name. Using the first: $($grp[0].displayName) $($grp[0].mail)" }
            Write-Wait 'reading the group members'
            $m = Get-GAll "/v1.0/groups/$($grp[0].id)/transitiveMembers/microsoft.graph.user?`$select=$Select&`$top=999"
            Write-Ok "$($m.Count) people in $($grp[0].displayName) (including nested groups)"
            return $m
        }
        '5' {
            $en = Read-YesNo 'Only users who can sign in (not blocked)?' 'Y'
            $lic = Read-YesNo 'Only users with a license?' 'Y'
            Write-Wait 'reading all users'
            $all = Get-GAll "/v1.0/users?`$select=$Select&`$filter=userType eq 'Member'&`$top=999"
            $r = @($all | Where-Object { (-not $en -or $_.accountEnabled) -and (-not $lic -or @($_.assignedLicenses).Count -gt 0) })
            Write-Ok "$($r.Count) users selected"
            return $r
        }
    }
    $out = New-Object System.Collections.ArrayList
    $i = 0
    foreach ($id in $ids) {
        $i++; Write-Progress -Activity 'Finding users' -Status $id -PercentComplete ([int](100 * $i / [Math]::Max(1, $ids.Count)))
        try { [void]$out.Add((Get-GUser $id $Select)) } catch { Write-Bad "Not found: $id" }
    }
    Write-Progress -Activity 'Finding users' -Completed
    if (-not $out.Count) { throw 'None of the addresses were found.' }
    return $out
}

#---------------- reports ----------------
function New-TKFolder { param([string]$Label = '')
    $root = Join-Path ([Environment]::GetFolderPath('Desktop')) 'M365 Toolkit Reports'
    $name = "$ToolName " + (Get-Date -Format 'yyyy-MM-dd HHmm')
    if ($Label) { $name = "$name $($Label -replace '[\\/:*?""<>|@]', '_')" }
    $f = Join-Path $root $name
    New-Item -ItemType Directory -Path $f -Force | Out-Null
    $script:TK.Folder = $f
    return $f
}

function ConvertTo-XmlText { param([string]$s) if ($null -eq $s) { return '' }; return [Security.SecurityElement]::Escape($s) }

# Blocks: @{T='h1'|'h2'|'p'|'good'|'warn'|'bad'|'table'; X='text'; H=@(headers); R=@(@(row),@(row))}
function New-TKDocx { param([string]$Path, [object[]]$Blocks)
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    $run = { param($t, $b, $sz, $col)
        $rp = ''; if ($b) { $rp += '<w:b/>' }; if ($col) { $rp += "<w:color w:val=""$col""/>" }; if ($sz) { $rp += "<w:sz w:val=""$sz""/>" }
        return "<w:r><w:rPr><w:rFonts w:ascii=""Segoe UI"" w:hAnsi=""Segoe UI"" w:cs=""Segoe UI""/>$rp</w:rPr><w:t xml:space=""preserve"">$(ConvertTo-XmlText $t)</w:t></w:r>"
    }
    $sb = New-Object System.Text.StringBuilder
    foreach ($b in $Blocks) {
        switch ($b.T) {
            'h1'   { [void]$sb.Append('<w:p><w:pPr><w:spacing w:before="120" w:after="120"/></w:pPr>' + (& $run $b.X $true 36 'C00000') + '</w:p>') }
            'h2'   { [void]$sb.Append('<w:p><w:pPr><w:spacing w:before="280" w:after="80"/></w:pPr>' + (& $run $b.X $true 26 '1F2937') + '</w:p>') }
            'p'    { [void]$sb.Append('<w:p>' + (& $run $b.X $false 20 '374151') + '</w:p>') }
            'good' { [void]$sb.Append('<w:p>' + (& $run ('OK   ' + $b.X) $false 20 '15803D') + '</w:p>') }
            'warn' { [void]$sb.Append('<w:p>' + (& $run ('!    ' + $b.X) $true 20 'B45309') + '</w:p>') }
            'bad'  { [void]$sb.Append('<w:p>' + (& $run ('X    ' + $b.X) $true 20 'B91C1C') + '</w:p>') }
            'table' {
                if (-not $b.R -or -not @($b.R).Count) { [void]$sb.Append('<w:p>' + (& $run '(nothing found)' $false 18 '6B7280') + '</w:p>'); break }
                $bd = '<w:tblBorders><w:top w:val="single" w:sz="4" w:color="D1D5DB"/><w:left w:val="single" w:sz="4" w:color="D1D5DB"/><w:bottom w:val="single" w:sz="4" w:color="D1D5DB"/><w:right w:val="single" w:sz="4" w:color="D1D5DB"/><w:insideH w:val="single" w:sz="4" w:color="D1D5DB"/><w:insideV w:val="single" w:sz="4" w:color="D1D5DB"/></w:tblBorders>'
                $nc = [Math]::Max(1, @($b.H).Count); $cw = [int](9900 / $nc)
                [void]$sb.Append("<w:tbl><w:tblPr><w:tblW w:w=""5000"" w:type=""pct""/>$bd<w:tblLayout w:type=""autofit""/></w:tblPr><w:tblGrid>" + ((1..$nc | ForEach-Object { "<w:gridCol w:w=""$cw""/>" }) -join '') + '</w:tblGrid>')
                [void]$sb.Append('<w:tr>')
                foreach ($h in $b.H) { [void]$sb.Append('<w:tc><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="F3F4F6"/></w:tcPr><w:p>' + (& $run "$h" $true 18 '111827') + '</w:p></w:tc>') }
                [void]$sb.Append('</w:tr>')
                foreach ($r in $b.R) {
                    [void]$sb.Append('<w:tr>')
                    foreach ($c in @($r)) { [void]$sb.Append('<w:tc><w:p>' + (& $run "$c" $false 18 '1F2937') + '</w:p></w:tc>') }
                    [void]$sb.Append('</w:tr>')
                }
                [void]$sb.Append('</w:tbl><w:p/>')
            }
        }
    }
    [void]$sb.Append('<w:p>' + (& $run ("Made with M365 Support Toolkit - $ToolName v$ToolVersion - " + (Get-Date -Format 'dd MMM yyyy HH:mm')) $false 16 '9CA3AF') + '</w:p>')
    $doc = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' + $sb.ToString() +
           '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1000" w:right="1000" w:bottom="1000" w:left="1000" w:header="500" w:footer="500" w:gutter="0"/></w:sectPr></w:body></w:document>'
    $ct = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
    $rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
    if (Test-Path -LiteralPath $Path) { Remove-Item -LiteralPath $Path -Force }
    $zip = [IO.Compression.ZipFile]::Open($Path, 'Create')
    try {
        foreach ($e in @(@('[Content_Types].xml', $ct), @('_rels/.rels', $rels), @('word/document.xml', $doc))) {
            $entry = $zip.CreateEntry($e[0]); $w = New-Object IO.StreamWriter($entry.Open(), (New-Object Text.UTF8Encoding($false)))
            $w.Write($e[1]); $w.Close()
        }
    } finally { $zip.Dispose() }
}

# Sheets: ordered hashtable  'Sheet name' = array of objects
function Save-TKExcel { param([string]$Path, $Sheets)
    $ok = $false
    if (Get-Module -ListAvailable -Name ImportExcel) {
        try {
            Import-Module ImportExcel -ErrorAction Stop
            if (Test-Path -LiteralPath $Path) { Remove-Item -LiteralPath $Path -Force }
            foreach ($k in $Sheets.Keys) {
                $rows = @($Sheets[$k]); if (-not $rows.Count) { $rows = @([pscustomobject]@{ Result = 'Nothing found' }) }
                $tn = ($k -replace '[^A-Za-z0-9]', ''); if (-not $tn) { $tn = 'Sheet' }
                $rows | Export-Excel -Path $Path -WorksheetName $k -AutoSize -FreezeTopRow -BoldTopRow -TableName ("t" + $tn) -TableStyle Medium2
            }
            $ok = $true
        } catch { Write-Warn "Excel file could not be made ($($_.Exception.Message)). Saving CSV files instead." }
    }
    if (-not $ok) {
        $dir = Split-Path $Path
        foreach ($k in $Sheets.Keys) { @($Sheets[$k]) | Export-Csv -Path (Join-Path $dir "$k.csv") -NoTypeInformation -Encoding UTF8 }
    }
    return $ok
}

function Save-TKOutputs { param([string]$Title, $Data, [string]$Summary = '')
    $f = $script:TK.Folder; if (-not $f) { $f = New-TKFolder }
    $payload = [ordered]@{
        tool = $ToolName; version = $ToolVersion; tenant = $script:TK.TenantName; tenantId = $script:TK.Tenant
        runBy = $script:TK.Admin; time = (Get-Date).ToString('s'); summary = $Summary; data = $Data
    }
    $json = $payload | ConvertTo-Json -Depth 8
    [IO.File]::WriteAllText((Join-Path $f 'Report.json'), $json, (New-Object Text.UTF8Encoding($false)))
    $safe = ConvertTo-XmlText $json
    $html = @"
<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><title>$(ConvertTo-XmlText $Title)</title>
<style>body{font-family:Segoe UI,Arial,sans-serif;max-width:980px;margin:30px auto;padding:0 18px;color:#111827}h1{color:#C00000;font-size:22px}
.s{background:#F3F4F6;border-radius:10px;padding:12px 16px;white-space:pre-wrap}button{background:#E60000;color:#fff;border:0;border-radius:8px;padding:9px 16px;font:inherit;cursor:pointer}
pre{background:#0F172A;color:#E2E8F0;padding:14px;border-radius:10px;max-height:420px;overflow:auto;font-size:12px}small{color:#6B7280}</style></head><body>
<h1>$(ConvertTo-XmlText $Title)</h1><p><small>$(ConvertTo-XmlText $script:TK.TenantName) &middot; $(Get-Date -Format 'dd MMM yyyy HH:mm') &middot; $ToolName v$ToolVersion</small></p>
<div class="s">$(ConvertTo-XmlText $Summary)</div>
<p><button type="button" id="cp">Copy JSON</button> <small id="st"></small></p><pre id="js">$safe</pre>
<script>document.getElementById('cp').onclick=function(){var t=document.getElementById('js').textContent;var a=document.createElement('textarea');a.value=t;document.body.appendChild(a);a.select();document.execCommand('copy');a.remove();document.getElementById('st').textContent='Copied';};</script>
</body></html>
"@
    [IO.File]::WriteAllText((Join-Path $f 'Report.html'), $html, (New-Object Text.UTF8Encoding($false)))
}

function Save-TKSession {
    try {
        $root = Join-Path ([Environment]::GetFolderPath('Desktop')) 'M365 Toolkit Reports\Session logs'
        if (-not (Test-Path $root)) { New-Item -ItemType Directory -Path $root -Force | Out-Null }
        $log = [ordered]@{ tool = $ToolName; version = $ToolVersion; started = $script:TK.Started.ToString('s'); ended = (Get-Date).ToString('s')
                           tenant = $script:TK.TenantName; runBy = $script:TK.Admin; computer = $env:COMPUTERNAME; events = $script:TK.Log }
        $j = $log | ConvertTo-Json -Depth 5
        $enc = New-Object Text.UTF8Encoding($false)
        [IO.File]::WriteAllText((Join-Path $root ("$ToolName " + $script:TK.Started.ToString('yyyy-MM-dd HHmmss') + '.json')), $j, $enc)
        if ($script:TK.Folder -and (Test-Path $script:TK.Folder)) {
            [IO.File]::WriteAllText((Join-Path $script:TK.Folder 'Activity log.json'), $j, $enc)
            if ($script:TK.Changes.Count) { $script:TK.Changes | Export-Csv -Path (Join-Path $script:TK.Folder 'Change log.csv') -NoTypeInformation -Encoding UTF8 }
        }
    } catch { }
}

#---------------- Fix Tool safety ----------------
function Add-TKChange { param([string]$Target, [string]$Action, [string]$Before, [string]$After, [string]$Result)
    [void]$script:TK.Changes.Add([pscustomobject]@{ Time = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'); ChangedBy = $script:TK.Admin; Target = $Target; Action = $Action; Before = $Before; After = $After; Result = $Result })
    if ($script:TK.Folder) { try { $script:TK.Changes | Export-Csv -Path (Join-Path $script:TK.Folder 'Change log.csv') -NoTypeInformation -Encoding UTF8 } catch { } }
}

function Save-TKBackup { param($Items, [string]$Label = '')
    $f = $script:TK.Folder; if (-not $f) { $f = New-TKFolder }
    $name = "BACKUP $ToolName " + (Get-Date -Format 'yyyy-MM-dd HHmmss')
    if ($Label) { $name = "$name $($Label -replace '[\\/:*?""<>|@]', '_')" }
    $p = Join-Path $f "$name.json"
    $o = [ordered]@{ tool = $ToolName; version = $ToolVersion; tenantId = $script:TK.Tenant; tenant = $script:TK.TenantName; time = (Get-Date).ToString('s'); by = $script:TK.Admin; items = @($Items) }
    [IO.File]::WriteAllText($p, ($o | ConvertTo-Json -Depth 10), (New-Object Text.UTF8Encoding($false)))
    Write-Ok "BACKUP saved: $p"
    return $p
}

function Read-TKBackup {
    $p = Read-FilePath 'Drag the file whose name starts with BACKUP here and press Enter'
    $o = Get-Content -LiteralPath $p -Raw -Encoding UTF8 | ConvertFrom-Json
    if ($o.tool -ne $ToolName) { throw "This BACKUP was made by $($o.tool), not $ToolName." }
    if ($script:TK.Tenant -and $o.tenantId -and $o.tenantId -ne $script:TK.Tenant) { throw "This BACKUP is from another tenant ($($o.tenant))." }
    Write-Ok ("BACKUP from " + $o.time + ' by ' + $o.by + ' - ' + @($o.items).Count + ' item(s)')
    return $o
}

function Confirm-TKCount { param([int]$Count, [string]$What, [switch]$Red)
    $c = 'Yellow'; if ($Red) { $c = 'Red' }
    Write-Box -Color $c -Title 'Confirm' -Text "You are about to change $Count $What. To continue, type the number $Count. To cancel, press Enter."
    $a = Read-TK "Type $Count to confirm" -AllowEmpty
    if ($a -ne "$Count") { Write-Box -Color Green -Text 'Cancelled. Nothing was changed.'; return $false }
    return $true
}

# Call after every item. Returns $false if the admin chooses to stop.
$script:TKErrRow = 0
function Test-TKSafety { param([bool]$Failed)
    if ($Failed) { $script:TKErrRow++ } else { $script:TKErrRow = 0 }
    if ($script:TKErrRow -ge 5) {
        Write-Box -Color Red -Title 'Safety stop' -Text '5 errors in a row. Something may be wrong (permissions, throttling or a bad list).'
        $script:TKErrRow = 0
        return (Read-YesNo 'Continue anyway?' 'N')
    }
    return $true
}
#endregion ===== shared helpers =====

$SkuNames = @{
    'SPB' = 'Microsoft 365 Business Premium'; 'O365_BUSINESS_PREMIUM' = 'Microsoft 365 Business Standard'; 'O365_BUSINESS_ESSENTIALS' = 'Microsoft 365 Business Basic'
    'O365_BUSINESS' = 'Microsoft 365 Apps for business'; 'OFFICESUBSCRIPTION' = 'Microsoft 365 Apps for enterprise'; 'SPE_E3' = 'Microsoft 365 E3'; 'SPE_E5' = 'Microsoft 365 E5'
    'SPE_F1' = 'Microsoft 365 F3'; 'M365_F1' = 'Microsoft 365 F1'; 'ENTERPRISEPACK' = 'Office 365 E3'; 'ENTERPRISEPREMIUM' = 'Office 365 E5'; 'STANDARDPACK' = 'Office 365 E1'
    'DESKLESSPACK' = 'Office 365 F3'; 'EXCHANGESTANDARD' = 'Exchange Online (Plan 1)'; 'EXCHANGEENTERPRISE' = 'Exchange Online (Plan 2)'; 'EXCHANGEARCHIVE_ADDON' = 'Exchange Online Archiving'
    'EXCHANGEDESKLESS' = 'Exchange Online Kiosk'; 'EMS' = 'Enterprise Mobility + Security E3'; 'EMSPREMIUM' = 'Enterprise Mobility + Security E5'; 'AAD_PREMIUM' = 'Entra ID P1'
    'AAD_PREMIUM_P2' = 'Entra ID P2'; 'POWER_BI_PRO' = 'Power BI Pro'; 'POWER_BI_STANDARD' = 'Power BI (free)'; 'FLOW_FREE' = 'Power Automate Free'; 'TEAMS_EXPLORATORY' = 'Teams Exploratory'
    'VISIOCLIENT' = 'Visio Plan 2'; 'PROJECTPROFESSIONAL' = 'Project Plan 3'; 'MCOEV' = 'Teams Phone Standard'; 'MCOMEETADV' = 'Teams Audio Conferencing'
    'Microsoft_Teams_Premium' = 'Teams Premium'; 'Microsoft_365_Copilot' = 'Microsoft 365 Copilot'; 'INTUNE_A' = 'Intune Plan 1'; 'ATP_ENTERPRISE' = 'Defender for Office 365 (Plan 1)'
}
$script:SkuMap = @{}
function Get-SkuMap {
    if ($script:SkuMap.Count) { return $script:SkuMap }
    foreach ($s in @((Invoke-G '/v1.0/subscribedSkus').value)) {
        $n = $SkuNames["$($s.skuPartNumber)"]; if (-not $n) { $n = "$($s.skuPartNumber)" }
        $script:SkuMap["$($s.skuId)"] = [pscustomobject]@{ Id = "$($s.skuId)"; Part = "$($s.skuPartNumber)"; Name = $n; Total = [int]$s.prepaidUnits.enabled; Used = [int]$s.consumedUnits; Status = "$($s.capabilityStatus)" }
    }
    return $script:SkuMap
}
function Get-SkuName { param([string]$Id) $m = Get-SkuMap; if ($m.ContainsKey($Id)) { return $m[$Id].Name }; return $Id }

# Direct licenses can be removed by the tool. Group licenses must be removed from the group.
function Split-UserLicenses { param($User)
    $direct = @(); $group = @()
    foreach ($l in @($User.assignedLicenses)) {
        $sid = "$($l.skuId)"
        $st = @($User.licenseAssignmentStates | Where-Object { "$($_.skuId)" -eq $sid })
        $isDirect = (-not $st.Count) -or @($st | Where-Object { -not $_.assignedByGroup }).Count -gt 0
        $grp = @($st | Where-Object { $_.assignedByGroup } | ForEach-Object { "$($_.assignedByGroup)" })
        if ($isDirect) { $direct += [pscustomobject]@{ skuId = $sid; disabledPlans = @($l.disabledPlans | ForEach-Object { "$_" }) } }
        if ($grp.Count) { $group += [pscustomobject]@{ skuId = $sid; groups = $grp } }
    }
    return [pscustomobject]@{ Direct = $direct; Group = $group }
}
$script:GroupNames = @{}
function Get-GroupName { param([string]$Id)
    if (-not $script:GroupNames.ContainsKey($Id)) { try { $script:GroupNames[$Id] = (Invoke-G "/v1.0/groups/$Id`?`$select=displayName").displayName } catch { $script:GroupNames[$Id] = $Id } }
    return $script:GroupNames[$Id]
}

# Is it safe to remove all licenses from this mailbox? Returns Safe (bool), Type, SizeGB, Reason.
function Get-MailboxLicenseNeed { param([string]$Upn)
    $m = $null
    try { $m = Get-EXOMailbox -Identity $Upn -Properties LitigationHoldEnabled, InPlaceHolds, ArchiveStatus, RecipientTypeDetails -ErrorAction Stop } catch { }
    if (-not $m) { return [pscustomobject]@{ Safe = $true; Type = 'No mailbox'; SizeGB = 0; Reason = '' } }
    $gb = 0
    try {
        $st = Get-EXOMailboxStatistics -Identity $Upn -ErrorAction Stop
        if ("$($st.TotalItemSize)" -match '\(([\d,\. ]+) bytes\)') { $gb = [math]::Round(([double]($matches[1] -replace '[^\d]', '')) / 1GB, 1) }
    } catch { }
    $type = "$($m.RecipientTypeDetails)"
    $r = ''
    if ($type -eq 'UserMailbox') { $r = 'User mailbox: without a license it is deleted after 30 days. Convert it to a shared mailbox first (Offboard-User does this).' }
    elseif ($m.LitigationHoldEnabled -or @($m.InPlaceHolds).Count) { $r = 'The mailbox is on hold. A hold needs a license.' }
    elseif ("$($m.ArchiveStatus)" -eq 'Active') { $r = 'The mailbox has an archive. An archive needs a license.' }
    elseif ($gb -gt 50) { $r = "The mailbox is $gb GB. Over 50 GB needs a license." }
    return [pscustomobject]@{ Safe = (-not $r); Type = $type; SizeGB = $gb; Reason = $r }
}


$GA = '62e90394-69f5-4237-9190-012177145e10'

function Main {
    Show-Banner 'One report with a score for the whole tenant' 'Check'
    Initialize-TKEnvironment @('Microsoft.Graph.Authentication', 'ExchangeOnlineManagement')
    Connect-TK -Scopes @('Directory.Read.All', 'Policy.Read.All', 'AuditLog.Read.All', 'UserAuthenticationMethod.Read.All', 'Organization.Read.All', 'RoleManagement.Read.Directory') -Exchange
    New-TKFolder | Out-Null

    $C = New-Object System.Collections.ArrayList
    function Add-C { param($Area, $Check, $Status, $Found, $Why, $Fix, [int]$Weight)
        [void]$C.Add([pscustomobject]@{ Area = $Area; Check = $Check; Status = $Status; Found = $Found; Why = $Why; Fix = $Fix; Weight = $Weight })
        switch ($Status) { 'OK' { Write-Ok "$Check - $Found" } 'Warning' { Write-Warn "$Check - $Found" } 'Problem' { Write-Bad "$Check - $Found" } default { Write-Info "$Check - $Found" } }
    }
    $D = [ordered]@{}   # details for the report

    # ---------- admins ----------
    Write-Step 'Admins'
    Write-Wait 'reading admin roles'
    $admins = @{}
    try {
        $roles = @(Get-GAll "/v1.0/directoryRoles?`$select=id,displayName,roleTemplateId")
        foreach ($r in $roles) {
            foreach ($m in @(Get-GAll "/v1.0/directoryRoles/$($r.id)/members?`$select=id,displayName,userPrincipalName,accountEnabled")) {
                if ("$($m.'@odata.type')" -ne '#microsoft.graph.user') { continue }
                if (-not $admins.ContainsKey($m.id)) { $admins[$m.id] = [pscustomobject]@{ Id = $m.id; Name = $m.displayName; UPN = $m.userPrincipalName; Enabled = $m.accountEnabled; Roles = @(); Global = $false; MFA = '' } }
                $admins[$m.id].Roles += $r.displayName
                if ($r.roleTemplateId -eq $GA) { $admins[$m.id].Global = $true }
            }
        }
        $gaList = @($admins.Values | Where-Object { $_.Global -and $_.Enabled })
        $n = $gaList.Count
        if ($n -lt 2) { Add-C 'Admins' 'Global Administrators' 'Warning' "$n active Global Administrator" 'With only one, you can be locked out of the tenant.' 'Keep 2 to 4 Global Administrators, one of them a break-glass account.' 5 }
        elseif ($n -le 4) { Add-C 'Admins' 'Global Administrators' 'OK' "$n active Global Administrators" 'Between 2 and 4 is recommended.' '' 10 }
        else { Add-C 'Admins' 'Global Administrators' 'Problem' "$n active Global Administrators" 'Every Global Administrator is a full key to the tenant.' 'Keep 2 to 4. Give the others a smaller role (User, Exchange, Billing administrator).' 10 }

        Write-Wait 'checking MFA for each admin'
        foreach ($a in $admins.Values) {
            try {
                $ms = @((Invoke-G "/v1.0/users/$($a.Id)/authentication/methods").value | ForEach-Object { "$($_.'@odata.type')" } | Where-Object { $_ -notmatch 'password|email' })
                $a.MFA = $(if ($ms.Count) { 'Yes' } else { 'No' })
            } catch { $a.MFA = 'Unknown' }
        }
        $noMfa = @($admins.Values | Where-Object { $_.Enabled -and $_.MFA -eq 'No' })
        if ($noMfa.Count) { Add-C 'Admins' 'Admins without MFA' 'Problem' ("$($noMfa.Count): " + (($noMfa | ForEach-Object { $_.UPN }) -join ', ')) 'An admin without MFA is the biggest risk in any tenant.' 'Register MFA for these admins today.' 20 }
        else { Add-C 'Admins' 'Admins without MFA' 'OK' "All $(@($admins.Values | Where-Object { $_.Enabled }).Count) active admins have MFA" '' '' 20 }
        $D['Admins'] = @($admins.Values | Sort-Object { -[int]$_.Global }, Name | ForEach-Object { [pscustomobject]@{ Name = $_.Name; UPN = $_.UPN; Roles = ($_.Roles -join ', '); Enabled = $_.Enabled; MFA = $_.MFA } })
    } catch { Add-C 'Admins' 'Admin roles' 'Skipped' (Get-GError $_) '' '' 0 }

    # ---------- MFA enforcement ----------
    Write-Step 'MFA and sign-in protection'
    $sd = $null; $ca = @(); $caOk = $true
    try { $sd = (Invoke-G '/v1.0/policies/identitySecurityDefaultsEnforcementPolicy').isEnabled } catch { }
    try { $ca = @((Invoke-G '/v1.0/identity/conditionalAccess/policies').value | Where-Object { $_.state -eq 'enabled' }) } catch { $caOk = $false }
    $caMfaAll = @($ca | Where-Object { (@($_.grantControls.builtInControls) -contains 'mfa' -or $_.grantControls.authenticationStrength) -and (@($_.conditions.users.includeUsers) -contains 'All') })
    $caMfaAny = @($ca | Where-Object { @($_.grantControls.builtInControls) -contains 'mfa' -or $_.grantControls.authenticationStrength })
    $caLegacy = @($ca | Where-Object { @($_.grantControls.builtInControls) -contains 'block' -and (@($_.conditions.clientAppTypes) -contains 'exchangeActiveSync' -or @($_.conditions.clientAppTypes) -contains 'other') })
    if ($sd) { Add-C 'Sign-in' 'MFA is enforced' 'OK' 'Security Defaults are on' 'Every user must use MFA.' '' 20 }
    elseif ($caMfaAll.Count) { Add-C 'Sign-in' 'MFA is enforced' 'OK' "Conditional Access: $(($caMfaAll | ForEach-Object { $_.displayName }) -join ', ')" 'A policy asks every user for MFA.' '' 20 }
    elseif ($caMfaAny.Count) { Add-C 'Sign-in' 'MFA is enforced' 'Warning' "Only some users: $(($caMfaAny | ForEach-Object { $_.displayName }) -join ', ')" 'Users outside these policies can sign in with a password only.' 'Make a Conditional Access policy that requires MFA for all users (exclude one break-glass account).' 20 }
    else { Add-C 'Sign-in' 'MFA is enforced' 'Problem' $(if ($caOk) { 'No Security Defaults and no MFA policy' } else { 'Security Defaults are off and Conditional Access could not be read' }) 'A stolen password is enough to get in.' 'Turn on Security Defaults (Entra admin center > Overview > Properties), or use Conditional Access.' 20 }
    if ($sd -or $caLegacy.Count) { Add-C 'Sign-in' 'Old sign-in methods (legacy authentication) blocked' 'OK' $(if ($sd) { 'Blocked by Security Defaults' } else { "Blocked by: $(($caLegacy | ForEach-Object { $_.displayName }) -join ', ')" }) '' '' 5 }
    else { Add-C 'Sign-in' 'Old sign-in methods (legacy authentication) blocked' 'Warning' 'Not blocked' 'Old protocols like POP, IMAP and basic SMTP skip MFA.' 'Block legacy authentication with Conditional Access or Security Defaults.' 5 }

    try {
        $reg = @(Get-GAll '/v1.0/reports/authenticationMethods/userRegistrationDetails?$top=999' | Where-Object { $_.userType -eq 'member' })
        if ($reg.Count) {
            $pct = [math]::Round(100 * @($reg | Where-Object { $_.isMfaRegistered }).Count / $reg.Count)
            $st = 'OK'; $w = 10; if ($pct -lt 90) { $st = 'Warning' }; if ($pct -lt 60) { $st = 'Problem' }
            Add-C 'Sign-in' 'Users registered for MFA' $st "$pct% of $($reg.Count) users" 'Users without MFA cannot be protected even when MFA is enforced.' $(if ($st -ne 'OK') { 'Ask the remaining users to register at https://aka.ms/mysecurityinfo. Get-MFAStatus lists them.' } else { '' }) $w
        }
    } catch { Add-C 'Sign-in' 'Users registered for MFA' 'Skipped' (Get-GError $_) 'Needs Entra ID P1 or P2.' 'Run Get-MFAStatus for this list.' 0 }

    # ---------- apps and guests ----------
    Write-Step 'Apps and guests'
    try {
        $ap = Invoke-G '/v1.0/policies/authorizationPolicy'
        $grant = @($ap.defaultUserRolePermissions.permissionGrantPoliciesAssigned)
        if ($grant -match 'legacy') { Add-C 'Apps' 'Users can give apps access to company data' 'Problem' 'Any user can consent to any app' 'Phishing apps trick users into giving them access to mail and files.' 'Entra admin center > Enterprise applications > Consent and permissions: allow only verified publishers, or admin consent.' 8 }
        elseif ($grant -match 'low') { Add-C 'Apps' 'Users can give apps access to company data' 'OK' 'Only low-risk permissions from verified publishers' '' '' 8 }
        else { Add-C 'Apps' 'Users can give apps access to company data' 'OK' 'Users cannot consent' '' '' 8 }
        if ("$($ap.allowInvitesFrom)" -eq 'everyone') { Add-C 'Guests' 'Who can invite guests' 'Warning' 'Everyone, including guests' 'Guests can invite other outside people.' 'External collaboration settings: allow only members or admins to invite.' 3 }
        else { Add-C 'Guests' 'Who can invite guests' 'OK' "$($ap.allowInvitesFrom)" '' '' 3 }
    } catch { Add-C 'Apps' 'App consent settings' 'Skipped' (Get-GError $_) '' '' 0 }
    try {
        $guests = @(Get-GAll "/v1.0/users?`$filter=userType eq 'Guest'&`$select=id,mail,createdDateTime,externalUserState&`$top=999")
        $pend = @($guests | Where-Object { $_.externalUserState -eq 'PendingAcceptance' }).Count
        Add-C 'Guests' 'Guest accounts' 'Info' "$($guests.Count) guests ($pend never accepted the invite)" 'Old guests keep access to Teams and files.' 'Review guests every few months (Access reviews or the admin center).' 0
    } catch { }

    # ---------- licenses ----------
    Write-Step 'Licenses'
    try {
        $m = Get-SkuMap
        $paid = @($m.Values | Where-Object { $_.Total -gt 0 -and $_.Total -lt 10000 })
        $unused = @($paid | Where-Object { $_.Total -gt $_.Used } | ForEach-Object { [pscustomobject]@{ License = $_.Name; Total = $_.Total; Used = $_.Used; Free = $_.Total - $_.Used; Status = $_.Status } })
        $bad = @($m.Values | Where-Object { $_.Status -in @('Suspended', 'Warning', 'LockedOut') })
        $D['Licenses'] = @($m.Values | Sort-Object Name | ForEach-Object { [pscustomobject]@{ License = $_.Name; Total = $_.Total; Used = $_.Used; Free = $_.Total - $_.Used; Status = $_.Status } })
        if ($bad.Count) { Add-C 'Licenses' 'Subscriptions with a problem' 'Warning' (($bad | ForEach-Object { "$($_.Name) ($($_.Status))" }) -join ', ') 'Expired or suspended subscriptions stop working for users.' 'Check billing in the admin center > Billing > Your products.' 3 }
        $sumFree = ($unused | Measure-Object Free -Sum).Sum; if (-not $sumFree) { $sumFree = 0 }
        if ($sumFree) { Add-C 'Licenses' 'Unused paid licenses' 'Warning' "$sumFree unused: $(($unused | ForEach-Object { "$($_.License) $($_.Free)" }) -join ', ')" 'You pay for licenses nobody uses.' 'Lower the count at renewal, or assign them. Get-LicenseReport has the details.' 3 }
        else { Add-C 'Licenses' 'Unused paid licenses' 'OK' 'None' '' '' 3 }
        $bl = @(Get-GAll "/v1.0/users?`$filter=accountEnabled eq false&`$select=id,assignedLicenses&`$top=999" | Where-Object { @($_.assignedLicenses).Count })
        if ($bl.Count) { Add-C 'Licenses' 'Blocked users with licenses' 'Warning' "$($bl.Count) blocked users" 'Licenses on blocked accounts are paid for but not used.' 'Run Remove-BlockedUserLicenses (it skips mailboxes that still need a license).' 5 }
        else { Add-C 'Licenses' 'Blocked users with licenses' 'OK' 'None' '' '' 5 }
    } catch { Add-C 'Licenses' 'Licenses' 'Skipped' (Get-GError $_) '' '' 0 }
    try {
        $act = @(Get-GAll "/v1.0/users?`$select=id,userPrincipalName,accountEnabled,assignedLicenses,signInActivity,createdDateTime,userType&`$top=120" -Max 20000)
        $cut = (Get-Date).AddDays(-90)
        $stale = @($act | Where-Object { $_.accountEnabled -and $_.userType -eq 'Member' -and @($_.assignedLicenses).Count -and ([datetime]$_.createdDateTime) -lt $cut -and (-not $_.signInActivity.lastSignInDateTime -or ([datetime]$_.signInActivity.lastSignInDateTime) -lt $cut) })
        if ($stale.Count) { Add-C 'Licenses' 'Licensed users with no sign-in for 90 days' 'Warning' "$($stale.Count) users" 'They may have left, and their license is wasted.' 'Check with the customer, then offboard them (Offboard-User).' 3; $D['No sign-in 90 days'] = @($stale | ForEach-Object { [pscustomobject]@{ UPN = $_.userPrincipalName; LastSignIn = "$($_.signInActivity.lastSignInDateTime)" } }) }
        else { Add-C 'Licenses' 'Licensed users with no sign-in for 90 days' 'OK' 'None' '' '' 3 }
    } catch { Add-C 'Licenses' 'Licensed users with no sign-in for 90 days' 'Skipped' (Get-GError $_) 'Needs Entra ID P1.' '' 0 }

    # ---------- Exchange ----------
    Write-Step 'Email security'
    try {
        $aud = (Get-AdminAuditLogConfig).UnifiedAuditLogIngestionEnabled
        if ($aud) { Add-C 'Audit' 'Audit log' 'OK' 'On' '' '' 10 } else { Add-C 'Audit' 'Audit log' 'Problem' 'Off' 'Without it you cannot investigate a hacked account.' 'Microsoft Purview > Audit > Start recording user and admin activity.' 10 }
    } catch { Add-C 'Audit' 'Audit log' 'Skipped' $_.Exception.Message '' '' 0 }
    try {
        $oc = Get-OrganizationConfig
        if ($oc.AuditDisabled) { Add-C 'Audit' 'Mailbox auditing' 'Problem' 'Off for the whole organization' 'Mailbox actions are not recorded.' 'Set-OrganizationConfig -AuditDisabled $false' 5 } else { Add-C 'Audit' 'Mailbox auditing' 'OK' 'On' '' '' 5 }
    } catch { }
    try {
        $pol = @(Get-HostedOutboundSpamFilterPolicy)
        $on = @($pol | Where-Object { "$($_.AutoForwardingMode)" -eq 'On' })
        if ($on.Count) { Add-C 'Email' 'Automatic forwarding to outside addresses' 'Warning' "Allowed by: $(($on | ForEach-Object { $_.Name }) -join ', ')" 'Attackers forward mail out of hacked mailboxes.' 'Defender > Policies > Anti-spam > Outbound policy: Automatic forwarding = Off (allow only the mailboxes that need it).' 8 }
        else { Add-C 'Email' 'Automatic forwarding to outside addresses' 'OK' 'Blocked (Off or Automatic)' '' '' 8 }
    } catch { }
    $domains = @(); try { $domains = @(Get-AcceptedDomain | ForEach-Object { "$($_.DomainName)".ToLower() }) } catch { }
    try {
        Write-Wait 'checking forwarding on every mailbox'
        $mb = @(Get-EXOMailbox -ResultSize Unlimited -Properties ForwardingSmtpAddress, DeliverToMailboxAndForward -ErrorAction Stop | Where-Object { $_.ForwardingSmtpAddress })
        $ext = @($mb | Where-Object { $a = ("$($_.ForwardingSmtpAddress)" -replace '^smtp:', ''); -not ($domains -contains $a.Split('@')[-1].ToLower()) })
        $D['Mailboxes forwarding outside'] = @($ext | ForEach-Object { [pscustomobject]@{ Mailbox = $_.UserPrincipalName; ForwardsTo = ("$($_.ForwardingSmtpAddress)" -replace '^smtp:', ''); KeepsCopy = $_.DeliverToMailboxAndForward } })
        if ($ext.Count) { Add-C 'Email' 'Mailboxes forwarding outside' 'Warning' "$($ext.Count) mailboxes" 'Check each one is expected. A hacked mailbox often forwards everything out.' 'Remove unknown forwarding. Check-CompromisedAccount checks one mailbox in depth.' 8 }
        else { Add-C 'Email' 'Mailboxes forwarding outside' 'OK' 'None' '' '' 8 }
        $shared = @(Get-EXOMailbox -RecipientTypeDetails SharedMailbox -ResultSize Unlimited -Properties ExternalDirectoryObjectId -ErrorAction Stop)
        $openShared = @()
        foreach ($s in $shared) { if ($s.ExternalDirectoryObjectId) { try { if ((Invoke-G "/v1.0/users/$($s.ExternalDirectoryObjectId)?`$select=accountEnabled").accountEnabled) { $openShared += $s.UserPrincipalName } } catch { } } }
        if ($openShared.Count) { Add-C 'Email' 'Shared mailboxes that allow sign-in' 'Warning' "$($openShared.Count): $(($openShared | Select-Object -First 10) -join ', ')" 'Nobody should sign in to a shared mailbox directly.' 'Block sign-in for these accounts (people still open them through their own account).' 3 }
        elseif ($shared.Count) { Add-C 'Email' 'Shared mailboxes that allow sign-in' 'OK' "None of $($shared.Count)" '' '' 3 }
    } catch { Add-C 'Email' 'Mailbox forwarding' 'Skipped' $_.Exception.Message '' '' 0 }

    # ---------- domains ----------
    Write-Step 'Domains: DKIM, SPF and DMARC'
    $dk = @{}; try { foreach ($x in @(Get-DkimSigningConfig)) { $dk["$($x.Domain)".ToLower()] = [bool]$x.Enabled } } catch { }
    $dRows = @()
    $custom = @($domains | Where-Object { $_ -notmatch '\.onmicrosoft\.com$|\.mail\.onmicrosoft\.com$' })
    $canDns = [bool](Get-Command Resolve-DnsName -ErrorAction SilentlyContinue)
    foreach ($d in $custom) {
        $spf = 'Unknown'; $dmarc = 'Unknown'
        if ($canDns) {
            try { $t = @(Resolve-DnsName -Name $d -Type TXT -DnsOnly -ErrorAction Stop | ForEach-Object { $_.Strings -join '' } | Where-Object { $_ -match '^v=spf1' }); $spf = $(if (-not $t.Count) { 'Missing' } elseif ($t.Count -gt 1) { 'More than one' } elseif ($t[0] -match 'spf\.protection\.outlook\.com') { 'OK' } else { 'No Microsoft 365' }) } catch { $spf = 'Missing' }
            try { $t = @(Resolve-DnsName -Name "_dmarc.$d" -Type TXT -DnsOnly -ErrorAction Stop | ForEach-Object { $_.Strings -join '' } | Where-Object { $_ -match '^v=DMARC1' }); $dmarc = $(if (-not $t.Count) { 'Missing' } elseif ($t[0] -match 'p=(quarantine|reject)') { 'OK' } else { 'p=none' }) } catch { $dmarc = 'Missing' }
        }
        $dkim = 'Off'; if ($dk.ContainsKey($d) -and $dk[$d]) { $dkim = 'On' }
        $dRows += [pscustomobject]@{ Domain = $d; DKIM = $dkim; SPF = $spf; DMARC = $dmarc }
    }
    $D['Domains'] = $dRows
    if ($custom.Count) {
        $dkOff = @($dRows | Where-Object { $_.DKIM -ne 'On' })
        $spfBad = @($dRows | Where-Object { $_.SPF -notin @('OK', 'Unknown') })
        $dmBad = @($dRows | Where-Object { $_.DMARC -notin @('OK', 'Unknown') })
        if ($dkOff.Count) { Add-C 'Domains' 'DKIM' 'Warning' "Off for: $(($dkOff.Domain) -join ', ')" 'Unsigned mail is more likely to land in junk and is easier to fake.' 'Defender > Email authentication settings > DKIM: add the 2 CNAME records, then turn it on.' 5 } else { Add-C 'Domains' 'DKIM' 'OK' 'On for all custom domains' '' '' 5 }
        if ($spfBad.Count) { Add-C 'Domains' 'SPF' 'Warning' (($spfBad | ForEach-Object { "$($_.Domain): $($_.SPF)" }) -join ', ') 'Without a correct SPF record, mail can fail or be faked.' 'One TXT record: v=spf1 include:spf.protection.outlook.com -all (add other senders if needed). Check-DomainDNS shows the fix.' 4 } elseif ($canDns) { Add-C 'Domains' 'SPF' 'OK' 'Correct for all custom domains' '' '' 4 }
        if ($dmBad.Count) { Add-C 'Domains' 'DMARC' 'Warning' (($dmBad | ForEach-Object { "$($_.Domain): $($_.DMARC)" }) -join ', ') 'Without DMARC enforcement, anyone can send mail that looks like it comes from you.' 'Start with p=none, then move to quarantine, then reject. Check-DomainDNS shows the record.' 4 } elseif ($canDns) { Add-C 'Domains' 'DMARC' 'OK' 'Enforced for all custom domains' '' '' 4 }
    } else { Add-C 'Domains' 'Custom domains' 'Info' 'Only the onmicrosoft.com domain is used' '' '' 0 }

    # ---------- score ----------
    $lost = 0; foreach ($x in $C) { if ($x.Status -eq 'Problem') { $lost += $x.Weight } elseif ($x.Status -eq 'Warning') { $lost += [math]::Ceiling($x.Weight / 2) } }
    $max = ($C | Where-Object { $_.Status -in @('OK', 'Warning', 'Problem') } | Measure-Object Weight -Sum).Sum
    if (-not $max) { $max = 1 }
    $score = [math]::Max(0, [math]::Round(100 * ($max - $lost) / $max))
    $grade = $(if ($score -ge 90) { 'A' } elseif ($score -ge 80) { 'B' } elseif ($score -ge 70) { 'C' } elseif ($score -ge 55) { 'D' } else { 'F' })
    $p = @($C | Where-Object { $_.Status -eq 'Problem' }).Count; $w = @($C | Where-Object { $_.Status -eq 'Warning' }).Count; $o = @($C | Where-Object { $_.Status -eq 'OK' }).Count
    $summary = "Tenant: $($script:TK.TenantName)`nScore: $score / 100 (grade $grade)`nProblems: $p   Warnings: $w   OK: $o"

    Write-Step 'Saving the report'
    Write-Wait
    $rank = @{ Problem = 0; Warning = 1; Info = 2; Skipped = 3; OK = 4 }
    $sorted = @($C | Sort-Object { $rank["$($_.Status)"] }, { -$_.Weight })
    $todo = @($sorted | Where-Object { $_.Status -in @('Problem', 'Warning') -and $_.Fix })
    $blocks = @(
        @{ T = 'h1'; X = 'Tenant health check' },
        @{ T = 'p'; X = "Tenant: $($script:TK.TenantName). Checked by $($script:TK.Admin) on $(Get-Date -Format 'dd MMM yyyy HH:mm')." },
        @{ T = $(if ($score -ge 80) { 'good' } elseif ($score -ge 55) { 'warn' } else { 'bad' }); X = "Score: $score / 100 (grade $grade). Problems: $p. Warnings: $w. OK: $o." },
        @{ T = 'h2'; X = 'To-do list (most important first)' },
        @{ T = 'table'; H = @('#', 'Check', 'Found', 'What to do'); R = @($k = 0; $todo | ForEach-Object { $k++; , @($k, $_.Check, $_.Found, $_.Fix) }) },
        @{ T = 'h2'; X = 'All checks' },
        @{ T = 'table'; H = @('Status', 'Area', 'Check', 'Found', 'Why it matters'); R = @($sorted | ForEach-Object { , @($_.Status, $_.Area, $_.Check, $_.Found, $_.Why) }) }
    )
    foreach ($k2 in $D.Keys) {
        $rows = @($D[$k2]); if (-not $rows.Count) { continue }
        $cols = @($rows[0].PSObject.Properties.Name)
        $blocks += @{ T = 'h2'; X = $k2 }
        $blocks += @{ T = 'table'; H = $cols; R = @($rows | Select-Object -First 200 | ForEach-Object { $r = $_; , @($cols | ForEach-Object { "$($r.$_)" }) }) }
    }
    New-TKDocx -Path (Join-Path $script:TK.Folder 'Report.docx') -Blocks $blocks
    Save-TKOutputs -Title "Tenant health check - $($script:TK.TenantName)" -Summary $summary -Data ([ordered]@{ score = $score; grade = $grade; checks = $sorted; details = $D })
    Write-Ok 'Report saved (Word, web page, JSON)'
    $col = 'Green'; if ($score -lt 80) { $col = 'Yellow' }; if ($score -lt 55) { $col = 'Red' }
    Write-Box -Color $col -Title 'Result' -Text $summary
    try { Invoke-Item (Join-Path $script:TK.Folder 'Report.docx') } catch { }
}

try { Main }
catch {
    $msg = $_.Exception.Message
    if ($msg -match 'AADSTS|authentication|sign-in was canceled|User canceled') { $msg = "Sign-in did not finish: $msg" }
    Write-Box -Color Red -Title 'Something went wrong' -Text $msg
}
finally {
    Disconnect-TK
    Save-TKSession
    if ($script:TK.Folder) { Write-Host ''; Write-Host "   Report folder: $($script:TK.Folder)" -ForegroundColor Cyan }
    Write-Host ''
    [void](Read-Host '   Press Enter to close this window')
}
