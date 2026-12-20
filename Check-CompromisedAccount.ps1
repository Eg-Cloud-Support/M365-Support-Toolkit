<#
    Check-CompromisedAccount.ps1  -  M365 Support Toolkit
    Read-only. Checks one account for signs that it was hacked:
    sign-ins from new countries, failed sign-in bursts, new MFA methods, risky inbox rules,
    forwarding to outside addresses, mailbox permissions and apps with mail access.
    How to run: right-click the file > Run with PowerShell.
    Designed by Khaled Wefky
#>
$ToolName    = 'Check-CompromisedAccount'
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


$Interrupts = @(50074, 50076, 50079, 50140, 50072, 50097, 16000, 16001, 50199, 81010, 81012, 50058, 50125, 0)
$CodeText = @{
    50126 = 'Wrong username or password'; 50053 = 'Account locked (too many wrong passwords)'; 50057 = 'Account is disabled'
    50055 = 'Password expired'; 53003 = 'Blocked by Conditional Access'; 500121 = 'MFA was not completed'; 50034 = 'User does not exist'
    53000 = 'Device not compliant'; 50173 = 'Old token (password changed)'; 50133 = 'Session invalid (password changed)'; 530032 = 'Blocked by security policy'
    50105 = 'User not assigned to the app'; 65001 = 'App needs consent'; 7000218 = 'App credentials missing'
}
$LegacyClients = @('Exchange ActiveSync', 'IMAP4', 'POP3', 'Authenticated SMTP', 'Other clients', 'MAPI Over HTTP', 'Offline Address Book', 'Exchange Online PowerShell', 'Outlook Anywhere (RPC over HTTP)', 'AutoDiscover', 'Exchange Web Services')
$BadWords = 'invoice|payment|bank|wire|transfer|password|hack|phish|compromis|spam|unusual|swift|iban|remittance|security alert'

function Main {
    Show-Banner 'Checks one account for signs that it was hacked' 'Check'
    Initialize-TKEnvironment @('Microsoft.Graph.Authentication', 'ExchangeOnlineManagement')
    Connect-TK -Scopes @('User.Read.All', 'Directory.Read.All', 'AuditLog.Read.All', 'UserAuthenticationMethod.Read.All', 'IdentityRiskyUser.Read.All') -Exchange

    Write-Step 'Which account do you want to check?'
    $u = @(Select-TKUsers -Single)[0]
    $days = [int](Read-TK 'How many days back? (1-30)' -Valid (1..30 | ForEach-Object { "$_" }) -Default '14')
    $since = (Get-Date).ToUniversalTime().AddDays(-$days)
    $iso = $since.ToString('yyyy-MM-ddTHH:mm:ssZ')
    New-TKFolder $u.userPrincipalName | Out-Null

    $F = New-Object System.Collections.ArrayList   # findings
    function Add-F { param($Level, $Area, $Text, $Fix = '') [void]$F.Add([pscustomobject]@{ Level = $Level; Area = $Area; Finding = $Text; Fix = $Fix }) }

    # ---------- account ----------
    Write-Step 'Account'
    if ($u.accountEnabled) { Write-Ok 'Sign-in is allowed' } else { Write-Warn 'Sign-in is blocked (already)'; Add-F 'Info' 'Account' 'Sign-in is already blocked.' }
    $pwdAt = $u.lastPasswordChangeDateTime
    if ($pwdAt) {
        $pd = [datetime]$pwdAt
        Write-Info ('Password last changed: ' + $pd.ToString('dd MMM yyyy HH:mm'))
        if ($pd -gt $since.ToLocalTime()) { Add-F 'Info' 'Account' ('The password was changed on ' + $pd.ToString('dd MMM yyyy HH:mm') + '. Check that the user or an admin did it.') }
    }

    # ---------- risk ----------
    Write-Step 'Microsoft risk detection'
    $risk = $null
    try {
        $risk = Invoke-G "/v1.0/identityProtection/riskyUsers/$($u.id)"
        if ($risk.riskLevel -in @('high', 'medium') -and $risk.riskState -in @('atRisk', 'confirmedCompromised')) {
            Write-Bad "Microsoft marks this user as $($risk.riskLevel) risk ($($risk.riskState))"
            Add-F 'High' 'Risk' "Microsoft Entra ID Protection marks this user as $($risk.riskLevel) risk ($($risk.riskState))." 'Treat the account as hacked. Run Secure-CompromisedAccount.'
        } else { Write-Ok "Risk level: $($risk.riskLevel) ($($risk.riskState))" }
    } catch {
        $e = Get-GError $_
        if ($e -eq 'Not found.') { Write-Ok 'Not on the risky users list' } else { Write-Info "Risk check skipped: $e (needs Entra ID P2)" }
    }

    # ---------- sign-ins ----------
    Write-Step "Sign-ins in the last $days days"
    Write-Wait 'reading the sign-in log'
    $signins = @()
    $signinNote = ''
    try {
        $flt = [uri]::EscapeDataString("userId eq '$($u.id)' and createdDateTime ge $iso")
        $signins = @(Get-GAll "/v1.0/auditLogs/signIns?`$filter=$flt&`$top=500" -Max 3000)
        Write-Ok "$($signins.Count) sign-ins found"
    } catch { $signinNote = Get-GError $_; Write-Warn "Sign-in log not available: $signinNote (the sign-in log needs Entra ID P1)" }

    $rows = @($signins | ForEach-Object {
        $code = 0; if ($_.status) { $code = [int]$_.status.errorCode }
        $res = 'Success'; if ($code -ne 0) { if ($Interrupts -contains $code) { $res = 'MFA / prompt' } else { $res = 'Failed' } }
        [pscustomobject]@{
            Time = ([datetime]$_.createdDateTime).ToLocalTime().ToString('yyyy-MM-dd HH:mm'); Result = $res; Code = $code
            Reason = $(if ($CodeText.ContainsKey($code)) { $CodeText[$code] } elseif ($code) { "$($_.status.failureReason)" } else { '' })
            Country = "$($_.location.countryOrRegion)"; City = "$($_.location.city)"; IP = "$($_.ipAddress)"
            App = "$($_.appDisplayName)"; Client = "$($_.clientAppUsed)"
            Device = (@($_.deviceDetail.operatingSystem, $_.deviceDetail.browser) | Where-Object { $_ }) -join ' / '
            Risk = "$($_.riskLevelDuringSignIn)"; CA = "$($_.conditionalAccessStatus)"
        }
    })
    $ok = @($rows | Where-Object { $_.Result -eq 'Success' })
    $fail = @($rows | Where-Object { $_.Result -eq 'Failed' })
    $byCountry = @($ok | Where-Object { $_.Country } | Group-Object Country | Sort-Object Count -Descending | ForEach-Object {
        [pscustomobject]@{ Country = $_.Name; Successful = $_.Count; IPs = (@($_.Group.IP | Select-Object -Unique) -join ', '); Last = ($_.Group | Sort-Object Time -Descending | Select-Object -First 1).Time }
    })
    if ($byCountry.Count -gt 1) {
        Write-Bad ('Successful sign-ins from ' + $byCountry.Count + ' countries: ' + (($byCountry | ForEach-Object { "$($_.Country) ($($_.Successful))" }) -join ', '))
        Add-F 'High' 'Sign-ins' ('Successful sign-ins from ' + $byCountry.Count + ' countries: ' + (($byCountry | ForEach-Object { $_.Country }) -join ', ') + '.') 'Ask the user if they travelled or use a VPN. If not, treat the account as hacked.'
    } elseif ($byCountry.Count -eq 1) { Write-Ok "All successful sign-ins are from $($byCountry[0].Country)" }
    $riskySI = @($rows | Where-Object { $_.Risk -in @('high', 'medium') })
    if ($riskySI.Count) { Write-Bad "$($riskySI.Count) sign-ins were marked risky by Microsoft"; Add-F 'High' 'Sign-ins' "$($riskySI.Count) sign-ins were marked medium or high risk by Microsoft." 'Review them in Entra admin center > Users > the user > Sign-in logs.' }
    if ($fail.Count -ge 20) { Write-Warn "$($fail.Count) failed sign-ins"; Add-F 'Medium' 'Sign-ins' "$($fail.Count) failed sign-ins. Someone may be guessing the password." 'Make sure the user has MFA. Consider a new password.' }
    elseif ($fail.Count) { Write-Info "$($fail.Count) failed sign-ins" }
    $legacy = @($ok | Where-Object { $LegacyClients -contains $_.Client })
    if ($legacy.Count) {
        $lc = (@($legacy.Client | Select-Object -Unique)) -join ', '
        Write-Warn "Successful sign-ins with old protocols: $lc"
        Add-F 'Medium' 'Sign-ins' "Successful sign-ins with old protocols that skip MFA: $lc." 'Block legacy authentication with Security Defaults or Conditional Access.'
    }
    $failReasons = @($fail | Group-Object Reason | Sort-Object Count -Descending | ForEach-Object { [pscustomobject]@{ Reason = $_.Name; Count = $_.Count; Countries = (@($_.Group.Country | Where-Object { $_ } | Select-Object -Unique) -join ', ') } })

    # ---------- MFA methods ----------
    Write-Step 'MFA methods'
    $methods = @()
    try {
        $raw = @((Invoke-G "/v1.0/users/$($u.id)/authentication/methods").value)
        $methods = @($raw | ForEach-Object {
            $t = ("$($_.'@odata.type')" -replace '#microsoft.graph.', '' -replace 'AuthenticationMethod', '')
            $d = @($_.displayName, $_.phoneNumber, $_.emailAddress, $_.model) | Where-Object { $_ } | Select-Object -First 1
            $c = ''; if ($_.createdDateTime) { $c = ([datetime]$_.createdDateTime).ToLocalTime().ToString('yyyy-MM-dd HH:mm') }
            [pscustomobject]@{ Method = $t; Detail = "$d"; Added = $c }
        })
        $strong = @($methods | Where-Object { $_.Method -notin @('password', 'email') })
        if (-not $strong.Count) { Write-Bad 'No MFA method'; Add-F 'Medium' 'MFA' 'The user has no MFA method. A stolen password is enough to get in.' 'Register MFA for the user and enforce it.' }
        else { Write-Ok ('MFA methods: ' + (($strong.Method | Select-Object -Unique) -join ', ')) }
        $newM = @($methods | Where-Object { $_.Added -and ([datetime]$_.Added) -gt $since.ToLocalTime() })
        foreach ($m in $newM) { Write-Warn "New MFA method added $($m.Added): $($m.Method) $($m.Detail)"; Add-F 'Medium' 'MFA' "A new MFA method was added on $($m.Added): $($m.Method) $($m.Detail)." 'Ask the user if they added it. If not, remove it right away.' }
    } catch { Write-Info "MFA check skipped: $(Get-GError $_)" }

    # ---------- directory changes ----------
    Write-Step 'Changes made to the account'
    $audits = @()
    try {
        $flt = [uri]::EscapeDataString("activityDateTime ge $iso and targetResources/any(t:t/id eq '$($u.id)')")
        $audits = @(Get-GAll "/v1.0/auditLogs/directoryAudits?`$filter=$flt&`$top=200" -Max 600 | ForEach-Object {
            $by = $_.initiatedBy.user.userPrincipalName; if (-not $by) { $by = $_.initiatedBy.app.displayName }
            [pscustomobject]@{ Time = ([datetime]$_.activityDateTime).ToLocalTime().ToString('yyyy-MM-dd HH:mm'); Activity = "$($_.activityDisplayName)"; By = "$by"; Result = "$($_.result)" }
        })
        Write-Ok "$($audits.Count) changes found"
        foreach ($a in @($audits | Where-Object { $_.Activity -match 'security info|authentication method|StrongAuthentication' })) { Add-F 'Medium' 'MFA' "$($a.Time): $($a.Activity) (by $($a.By))." 'Check the user made this change.' }
        foreach ($a in @($audits | Where-Object { $_.Activity -match 'Add member to role|Add eligible member' })) { Write-Bad "$($a.Activity) at $($a.Time)"; Add-F 'High' 'Roles' "$($a.Time): $($a.Activity) (by $($a.By))." 'Check if this admin role is expected. Remove it if not.' }
    } catch { Write-Info "Audit log skipped: $(Get-GError $_)" }

    # ---------- apps ----------
    Write-Step 'Apps the user gave access to'
    $apps = @()
    try {
        $grants = @((Invoke-G "/v1.0/users/$($u.id)/oauth2PermissionGrants").value)
        foreach ($g in $grants) {
            $sp = $null; try { $sp = Invoke-G "/v1.0/servicePrincipals/$($g.clientId)?`$select=displayName,appOwnerOrganizationId,publisherName" } catch { }
            $n = "$($g.clientId)"; if ($sp) { $n = $sp.displayName }
            $ms = $sp -and $sp.appOwnerOrganizationId -eq 'f8cdef31-a31e-4b4a-93e4-5f571e91255a'
            $risky = "$($g.scope)" -match 'Mail\.(Read|ReadWrite|Send)|full_access_as_user|Files\.ReadWrite\.All|MailboxSettings\.ReadWrite|EWS\.AccessAsUser'
            $apps += [pscustomobject]@{ App = $n; Publisher = "$($sp.publisherName)"; Microsoft = $(if ($ms) { 'Yes' } else { 'No' }); Permissions = ("$($g.scope)".Trim()) }
            if ($risky -and -not $ms) { Write-Warn "App with mail or file access: $n"; Add-F 'Medium' 'Apps' "The user gave the app '$n' access to: $("$($g.scope)".Trim())." 'If the user does not know this app, remove it: Entra admin center > Enterprise applications.' }
        }
        if (-not $apps.Count) { Write-Ok 'No apps' } else { Write-Info "$($apps.Count) apps" }
    } catch { Write-Info "App check skipped: $(Get-GError $_)" }

    # ---------- mailbox ----------
    Write-Step 'Mailbox: forwarding, inbox rules and permissions'
    $fwd = @(); $rules = @(); $perms = @()
    $domains = @(); try { $domains = @(Get-AcceptedDomain | ForEach-Object { "$($_.DomainName)".ToLower() }) } catch { }
    function Test-External { param([string]$Addr) if (-not $Addr) { return $false }; $a = ($Addr -replace '^smtp:', '' -replace '.*<', '' -replace '>.*', '' -replace '"', '').Trim(); if ($a -notmatch '@') { return $false }; return -not ($domains -contains ($a.Split('@')[-1].ToLower())) }
    $mbx = $null
    try { $mbx = Get-EXOMailbox -Identity $u.userPrincipalName -Properties ForwardingSmtpAddress, ForwardingAddress, DeliverToMailboxAndForward -ErrorAction Stop } catch { Write-Info 'This user has no mailbox' }
    if ($mbx) {
        if ($mbx.ForwardingSmtpAddress -or $mbx.ForwardingAddress) {
            $to = "$($mbx.ForwardingSmtpAddress)$($mbx.ForwardingAddress)"
            $ext = Test-External $to
            $fwd += [pscustomobject]@{ To = $to; KeepCopy = $mbx.DeliverToMailboxAndForward; Outside = $(if ($ext) { 'Yes' } else { 'No' }) }
            if ($ext) { Write-Bad "All mail is forwarded outside to $to"; Add-F 'High' 'Mailbox' "All mail is forwarded to an outside address: $to." 'Remove the forwarding (Secure-CompromisedAccount does it).' }
            else { Write-Warn "All mail is forwarded to $to"; Add-F 'Medium' 'Mailbox' "All mail is forwarded to $to." 'Check this forwarding is expected.' }
        } else { Write-Ok 'No mailbox forwarding' }
        try {
            $ir = @(Get-InboxRule -Mailbox $u.userPrincipalName -ErrorAction Stop)
            foreach ($r in $ir) {
                $why = @()
                $targets = @($r.ForwardTo) + @($r.ForwardAsAttachmentTo) + @($r.RedirectTo) | Where-Object { $_ }
                $extT = @($targets | Where-Object { Test-External "$_" })
                if ($extT.Count) { $why += 'forwards outside' } elseif ($targets.Count) { $why += 'forwards' }
                if ($r.DeleteMessage) { $why += 'deletes mail' }
                if ("$($r.MoveToFolder)" -match 'RSS|Conversation History|Archive|Deleted Items|Junk|Notes') { $why += "moves to '$($r.MoveToFolder)'" }
                if ($r.MarkAsRead) { $why += 'marks as read' }
                if ("$($r.Name)".Trim().Length -le 2 -or "$($r.Name)" -notmatch '[A-Za-z0-9\u0600-\u06FF]') { $why += 'strange name' }
                $words = (@($r.SubjectContainsWords) + @($r.SubjectOrBodyContainsWords) + @($r.BodyContainsWords)) -join ', '
                if ($words -match $BadWords) { $why += "looks for: $words" }
                $lvl = 'OK'
                if ($extT.Count -or ($why -contains 'strange name') -or ($words -match $BadWords) -or (($why -join ' ') -match 'RSS|Conversation History' -and $r.MarkAsRead)) { $lvl = 'High' }
                elseif ($why.Count -ge 2 -or $r.DeleteMessage -or $targets.Count) { $lvl = 'Medium' }
                $rules += [pscustomobject]@{ Rule = "$($r.Name)"; On = $r.Enabled; Risk = $lvl; Why = ($why -join '; '); Description = ("$($r.Description)" -replace '\s+', ' ').Trim() }
                if ($lvl -ne 'OK') { Write-Bad "Rule '$($r.Name)': $($why -join ', ')"; Add-F $lvl 'Mailbox' "Inbox rule '$($r.Name)' $($why -join ', ')." 'If the user did not make it, turn it off (Secure-CompromisedAccount does it).' }
            }
            if (-not @($rules | Where-Object { $_.Risk -ne 'OK' }).Count) { Write-Ok "$($rules.Count) inbox rules, none look risky" }
        } catch { Write-Info "Inbox rules skipped: $($_.Exception.Message)" }
        try {
            $perms += @(Get-EXOMailboxPermission -Identity $u.userPrincipalName -ErrorAction Stop | Where-Object { -not $_.IsInherited -and $_.User -notmatch 'NT AUTHORITY|S-1-5' } | ForEach-Object { [pscustomobject]@{ Who = "$($_.User)"; Access = ($_.AccessRights -join ', ') } })
            $perms += @(Get-EXORecipientPermission -Identity $u.userPrincipalName -ErrorAction Stop | Where-Object { $_.Trustee -notmatch 'NT AUTHORITY|S-1-5' } | ForEach-Object { [pscustomobject]@{ Who = "$($_.Trustee)"; Access = 'SendAs' } })
            if ($perms.Count) { Write-Info ('Others with access: ' + (($perms | ForEach-Object { "$($_.Who) ($($_.Access))" }) -join ', ')); Add-F 'Info' 'Mailbox' ('Others with access to the mailbox: ' + (($perms | ForEach-Object { "$($_.Who) ($($_.Access))" }) -join ', ') + '.') 'Check each one is expected.' }
            else { Write-Ok 'Nobody else has access to the mailbox' }
        } catch { Write-Info "Permissions skipped: $($_.Exception.Message)" }
        try {
            $cas = Get-EXOCASMailbox -Identity $u.userPrincipalName -Properties PopEnabled, ImapEnabled, SmtpClientAuthenticationDisabled -ErrorAction Stop
            $old = @(); if ($cas.PopEnabled) { $old += 'POP' }; if ($cas.ImapEnabled) { $old += 'IMAP' }; if ($cas.SmtpClientAuthenticationDisabled -eq $false) { $old += 'SMTP AUTH' }
            if ($old.Count) { Write-Info ('Old protocols turned on for this mailbox: ' + ($old -join ', ')) }
        } catch { }
    }

    # ---------- verdict ----------
    $high = @($F | Where-Object { $_.Level -eq 'High' }).Count
    $med = @($F | Where-Object { $_.Level -eq 'Medium' }).Count
    if ($high) { $verdict = 'HIGH: this account shows clear signs of being hacked'; $vc = 'Red' }
    elseif ($med) { $verdict = 'MEDIUM: some things need a closer look'; $vc = 'Yellow' }
    else { $verdict = 'LOW: no signs of a hacked account were found'; $vc = 'Green' }
    $summary = "$($u.displayName) <$($u.userPrincipalName)>`nPeriod: last $days days`nVerdict: $verdict`nHigh: $high  Medium: $med  Sign-ins: $($rows.Count) (failed $($fail.Count))"

    # ---------- report ----------
    Write-Step 'Saving the report'
    Write-Wait
    $order = @{ High = 0; Medium = 1; Info = 2 }
    $Fs = @($F | Sort-Object { $order["$($_.Level)"] })
    $blocks = @(
        @{ T = 'h1'; X = 'Hacked account check' },
        @{ T = 'p'; X = "$($u.displayName) - $($u.userPrincipalName)" },
        @{ T = 'p'; X = "Tenant: $($script:TK.TenantName). Period: last $days days. Checked by $($script:TK.Admin) on $(Get-Date -Format 'dd MMM yyyy HH:mm')." },
        @{ T = $(if ($high) { 'bad' } elseif ($med) { 'warn' } else { 'good' }); X = $verdict },
        @{ T = 'h2'; X = 'What we found' },
        @{ T = 'table'; H = @('Level', 'Area', 'Finding', 'What to do'); R = @($Fs | ForEach-Object { , @($_.Level, $_.Area, $_.Finding, $_.Fix) }) },
        @{ T = 'h2'; X = 'Successful sign-ins by country' },
        @{ T = 'table'; H = @('Country', 'Successful', 'IP addresses', 'Last'); R = @($byCountry | ForEach-Object { , @($_.Country, $_.Successful, $_.IPs, $_.Last) }) },
        @{ T = 'h2'; X = 'Why sign-ins failed' },
        @{ T = 'table'; H = @('Reason', 'Count', 'Countries'); R = @($failReasons | ForEach-Object { , @($_.Reason, $_.Count, $_.Countries) }) },
        @{ T = 'h2'; X = 'Latest 40 sign-ins' },
        @{ T = 'table'; H = @('Time', 'Result', 'Reason', 'Country', 'IP', 'App', 'Client'); R = @($rows | Select-Object -First 40 | ForEach-Object { , @($_.Time, $_.Result, $_.Reason, $_.Country, $_.IP, $_.App, $_.Client) }) },
        @{ T = 'h2'; X = 'MFA methods' },
        @{ T = 'table'; H = @('Method', 'Detail', 'Added'); R = @($methods | ForEach-Object { , @($_.Method, $_.Detail, $_.Added) }) },
        @{ T = 'h2'; X = 'Changes made to the account' },
        @{ T = 'table'; H = @('Time', 'Activity', 'By', 'Result'); R = @($audits | Select-Object -First 60 | ForEach-Object { , @($_.Time, $_.Activity, $_.By, $_.Result) }) },
        @{ T = 'h2'; X = 'Inbox rules' },
        @{ T = 'table'; H = @('Rule', 'On', 'Risk', 'Why'); R = @($rules | ForEach-Object { , @($_.Rule, $_.On, $_.Risk, $_.Why) }) },
        @{ T = 'h2'; X = 'Forwarding and mailbox access' },
        @{ T = 'table'; H = @('Forwarded to', 'Keeps a copy', 'Outside'); R = @($fwd | ForEach-Object { , @($_.To, $_.KeepCopy, $_.Outside) }) },
        @{ T = 'table'; H = @('Who', 'Access'); R = @($perms | ForEach-Object { , @($_.Who, $_.Access) }) },
        @{ T = 'h2'; X = 'Apps with access' },
        @{ T = 'table'; H = @('App', 'Publisher', 'Microsoft', 'Permissions'); R = @($apps | ForEach-Object { , @($_.App, $_.Publisher, $_.Microsoft, $_.Permissions) }) },
        @{ T = 'h2'; X = 'Next steps' }
    )
    if ($high -or $med) { $blocks += @{ T = 'p'; X = '1. Run Secure-CompromisedAccount.ps1: it blocks sign-in, signs out all sessions, resets the password, removes forwarding and turns off risky rules, with a preview and a BACKUP.' } }
    $blocks += @{ T = 'p'; X = '2. Remove any MFA method the user did not add: Entra admin center > Users > the user > Authentication methods.' }
    $blocks += @{ T = 'p'; X = '3. Check the Sent Items folder for emails the user did not send, and warn the people who received them.' }
    if ($signinNote) { $blocks += @{ T = 'warn'; X = "The sign-in log was not available: $signinNote. It needs Entra ID P1 (Business Premium, E3 or E5)." } }
    New-TKDocx -Path (Join-Path $script:TK.Folder 'Report.docx') -Blocks $blocks
    Save-TKOutputs -Title "Hacked account check - $($u.userPrincipalName)" -Summary $summary -Data ([ordered]@{
        user = $u.userPrincipalName; days = $days; verdict = $verdict; findings = $Fs; signInsByCountry = $byCountry; failedReasons = $failReasons
        mfaMethods = $methods; directoryChanges = $audits; inboxRules = $rules; forwarding = $fwd; mailboxAccess = $perms; apps = $apps; signIns = @($rows | Select-Object -First 300)
    })
    Write-Ok 'Report saved (Word, web page, JSON)'
    Write-Box -Color $vc -Title 'Result' -Text $summary
    if ($high -or $med) { Write-Box -Color Blue -Title 'Next step' -Text 'Run Secure-CompromisedAccount.ps1 to lock the account down. It shows a preview and saves a BACKUP first.' }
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
