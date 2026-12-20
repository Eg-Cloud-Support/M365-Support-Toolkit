<#
    Offboard-User.ps1  -  M365 Support Toolkit
    FIX TOOL: makes changes. For an employee who is leaving:
    blocks sign-in, signs out all devices, converts the mailbox to shared, gives the manager access,
    sets an automatic reply, hides the user from the address book and removes licenses when it is safe.
    Shows a preview, saves a BACKUP, and can Undo.
    How to run: right-click the file > Run with PowerShell.
    Designed by Khaled Wefky
#>
$ToolName    = 'Offboard-User'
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


function New-TKPassword {
    $all = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnpqrstuvwxyz23456789!@#%*?-+='
    $rng = New-Object System.Security.Cryptography.RNGCryptoServiceProvider
    $out = 'Aa9!'
    while ($out.Length -lt 20) { $b = New-Object byte[] 4; $rng.GetBytes($b); $out += $all[[int]([BitConverter]::ToUInt32($b, 0) % [uint32]$all.Length)] }
    return $out
}

function Main {
    Show-Banner 'Offboards an employee who is leaving (Fix Tool)' 'Fix'
    Initialize-TKEnvironment @('Microsoft.Graph.Authentication', 'ExchangeOnlineManagement')
    Connect-TK -Scopes @('User.ReadWrite.All', 'Directory.AccessAsUser.All', 'Organization.Read.All', 'Group.Read.All') -Exchange

    Write-Box -Color Blue -Title 'What do you want to do?' -Text "1  Offboard an employee`n2  Undo a previous run (uses the BACKUP file)"
    if ((Read-TK 'Choose 1 or 2' -Valid @('1', '2')) -eq '2') { Invoke-Undo; return }

    Write-Step 'Who is leaving?'
    $sel = 'id,displayName,userPrincipalName,mail,accountEnabled,assignedLicenses,licenseAssignmentStates,usageLocation'
    $u = @(Select-TKUsers -Single -Select $sel)[0]
    New-TKFolder $u.userPrincipalName | Out-Null
    Write-Wait 'reading the account and mailbox'
    $null = Get-SkuMap
    $lic = Split-UserLicenses $u
    $mbx = $null; try { $mbx = Get-EXOMailbox -Identity $u.userPrincipalName -Properties RecipientTypeDetails, HiddenFromAddressListsEnabled, ArchiveStatus, LitigationHoldEnabled, InPlaceHolds -ErrorAction Stop } catch { }
    $need = Get-MailboxLicenseNeed $u.userPrincipalName
    $ar = $null; if ($mbx) { try { $ar = Get-MailboxAutoReplyConfiguration -Identity $u.userPrincipalName -ErrorAction Stop } catch { } }
    $mgr = $null; try { $mgr = Invoke-G "/v1.0/users/$($u.id)/manager?`$select=displayName,userPrincipalName,mail" } catch { }

    Write-Box -Color Blue -Title "$($u.displayName)" -Text ("Sign-in allowed: $($u.accountEnabled)" +
        "`nMailbox: " + $(if ($mbx) { "$($mbx.RecipientTypeDetails), $($need.SizeGB) GB, archive: $($mbx.ArchiveStatus), on hold: " + [bool]($mbx.LitigationHoldEnabled -or @($mbx.InPlaceHolds).Count) } else { 'none' }) +
        "`nLicenses: " + $(if (@($u.assignedLicenses).Count) { (@($u.assignedLicenses) | ForEach-Object { Get-SkuName "$($_.skuId)" }) -join ', ' } else { 'none' }) +
        "`nManager in Entra: " + $(if ($mgr) { "$($mgr.displayName) <$($mgr.userPrincipalName)>" } else { 'not set' }))

    Write-Step 'Choose what to do'
    $plan = New-Object System.Collections.ArrayList
    function Add-P { param($Key, $Action, $Undo) [void]$plan.Add([pscustomobject]@{ Key = $Key; Action = $Action; Undo = $Undo }) }
    if ($u.accountEnabled -and (Read-YesNo 'Block sign-in?' 'Y')) { Add-P 'block' 'Block sign-in' 'Yes' }
    if (Read-YesNo 'Sign out of all devices and apps?' 'Y') { Add-P 'revoke' 'Sign out of all sessions' 'No' }
    if (Read-YesNo 'Reset the password to a random one nobody knows?' 'N') { Add-P 'pwd' 'Reset password' 'No' }
    $toShared = $false; $delegate = $null; $sendAs = $false; $replyText = ''; $hide = $false
    if ($mbx) {
        if ($mbx.RecipientTypeDetails -eq 'UserMailbox' -and (Read-YesNo 'Convert the mailbox to a shared mailbox? (keeps the emails without a license, up to 50 GB)' 'Y')) { $toShared = $true; Add-P 'shared' 'Convert mailbox to shared' 'Yes' }
        $dDefault = ''; if ($mgr) { $dDefault = $mgr.userPrincipalName }
        if (Read-YesNo 'Give someone (usually the manager) access to the mailbox?' 'Y') {
            while (-not $delegate) {
                $who = Read-TK 'Email of the person who gets access' -Default $dDefault
                try { $delegate = Get-GUser $who 'id,displayName,userPrincipalName,mail'; Write-Ok "$($delegate.displayName)" } catch { Write-Bad "Not found: $who" }
            }
            Add-P 'access' "Give $($delegate.userPrincipalName) Full Access" 'Yes'
            if (Read-YesNo 'Also allow them to Send As this mailbox?' 'N') { $sendAs = $true; Add-P 'sendas' "Give $($delegate.userPrincipalName) Send As" 'Yes' }
        }
        if (Read-YesNo 'Set an automatic reply?' 'Y') {
            $orgName = $script:TK.TenantName
            $contact = ''; if ($delegate) { $contact = " Please contact $($delegate.displayName) at $(@($delegate.mail, $delegate.userPrincipalName) | Where-Object { $_ } | Select-Object -First 1)." }
            $def = "Thank you for your email. $($u.displayName) is no longer with $orgName.$contact"
            Write-Info "Suggested text: $def"
            $t = Read-TK 'Press Enter to use it, or type your own text' -AllowEmpty
            if ($t) { $replyText = $t } else { $replyText = $def }
            Add-P 'reply' 'Set automatic reply (inside and outside)' 'Yes'
        }
        if (-not $mbx.HiddenFromAddressListsEnabled -and (Read-YesNo 'Hide the user from the address book?' 'N')) { $hide = $true; Add-P 'hide' 'Hide from the address book' 'Yes' }
    }
    $licOk = $false; $licWhy = ''
    if (@($lic.Direct).Count) {
        if (-not $mbx) { $licOk = $true }
        elseif ($toShared -and $need.SizeGB -le 50 -and -not ($mbx.LitigationHoldEnabled -or @($mbx.InPlaceHolds).Count) -and "$($mbx.ArchiveStatus)" -ne 'Active') { $licOk = $true }
        elseif ($mbx.RecipientTypeDetails -ne 'UserMailbox' -and $need.Safe) { $licOk = $true }
        else {
            if (-not $toShared -and $mbx.RecipientTypeDetails -eq 'UserMailbox') { $licWhy = 'The mailbox stays a user mailbox. Without a license it is deleted after 30 days.' }
            elseif ($need.SizeGB -gt 50) { $licWhy = "The mailbox is $($need.SizeGB) GB. Over 50 GB needs a license." }
            elseif ("$($mbx.ArchiveStatus)" -eq 'Active') { $licWhy = 'The mailbox has an archive. An archive needs a license.' }
            else { $licWhy = 'The mailbox is on hold. A hold needs a license.' }
        }
        if ($licOk) { if (Read-YesNo ('Remove the licenses at the end? (' + ((@($lic.Direct) | ForEach-Object { Get-SkuName $_.skuId }) -join ', ') + ')') 'Y') { Add-P 'lic' 'Remove licenses (last step)' 'Yes' } }
        else { Write-Warn "Licenses are kept: $licWhy" }
    }
    foreach ($g in @($lic.Group)) { Write-Warn ((Get-SkuName $g.skuId) + ' comes from group(s): ' + ((@($g.groups) | ForEach-Object { Get-GroupName $_ }) -join ', ') + '. Remove the user from the group to free it.') }
    if (-not $plan.Count) { Write-Box -Color Green -Text 'Nothing selected. Nothing was changed.'; return }

    Write-Box -Color Yellow -Title 'Preview' -Text "For $($u.userPrincipalName). Nothing has changed yet."
    $plan | Select-Object Action, @{ n = 'Can be undone'; e = { $_.Undo } } | Format-Table -AutoSize | Out-Host
    if ($replyText) { Write-Info "Automatic reply: $replyText" }
    Add-TKLog 'preview' (($plan | ForEach-Object { $_.Action }) -join ' | ')
    Write-Box -Color Blue -Title 'Before you continue' -Text 'Move any important OneDrive files first: Microsoft 365 admin center > Users > the user > OneDrive > Create link to files.'
    $red = @($plan | Where-Object { $_.Undo -eq 'No' }).Count -gt 0
    if (-not (Confirm-TKCount -Count $plan.Count -What 'setting(s) for this employee' -Red:$red)) { return }

    $backup = [ordered]@{
        userId = $u.id; upn = $u.userPrincipalName; name = $u.displayName; accountEnabled = [bool]$u.accountEnabled
        mailboxType = $(if ($mbx) { "$($mbx.RecipientTypeDetails)" } else { '' }); hidden = $(if ($mbx) { [bool]$mbx.HiddenFromAddressListsEnabled } else { $false })
        autoReply = $(if ($ar) { [ordered]@{ state = "$($ar.AutoReplyState)"; internal = "$($ar.InternalMessage)"; external = "$($ar.ExternalMessage)"; audience = "$($ar.ExternalAudience)" } } else { $null })
        delegate = $(if ($delegate) { $delegate.userPrincipalName } else { '' }); sendAs = $sendAs
        licenses = @($lic.Direct); steps = @($plan | ForEach-Object { $_.Key })
    }
    Save-TKBackup @($backup) $u.userPrincipalName | Out-Null

    Write-Step 'Making the changes'
    $results = @(); $newPwd = $null
    foreach ($p in $plan) {
        $okk = $true; $msg = 'Done'
        try {
            switch ($p.Key) {
                'block'  { Invoke-G "/v1.0/users/$($u.id)" 'PATCH' @{ accountEnabled = $false } | Out-Null }
                'revoke' { Invoke-G "/v1.0/users/$($u.id)/revokeSignInSessions" 'POST' @{} | Out-Null }
                'pwd'    { $newPwd = New-TKPassword; Invoke-G "/v1.0/users/$($u.id)" 'PATCH' @{ passwordProfile = @{ password = $newPwd; forceChangePasswordNextSignIn = $true } } | Out-Null; $newPwd = $null; $msg = 'Done (random password, not saved)' }
                'shared' {
                    Set-Mailbox -Identity $u.userPrincipalName -Type Shared -ErrorAction Stop
                    Write-Wait 'waiting for Exchange to finish the conversion'
                    $okType = $false
                    for ($w = 0; $w -lt 12 -and -not $okType; $w++) { Start-Sleep -Seconds 10; try { $okType = "$((Get-EXOMailbox -Identity $u.userPrincipalName -Properties RecipientTypeDetails).RecipientTypeDetails)" -eq 'SharedMailbox' } catch { } }
                    if (-not $okType) { throw 'The mailbox is not shared yet. Licenses will be kept. Check it again in a few minutes.' }
                }
                'access' { Add-MailboxPermission -Identity $u.userPrincipalName -User $delegate.userPrincipalName -AccessRights FullAccess -InheritanceType All -AutoMapping $true -Confirm:$false -ErrorAction Stop | Out-Null }
                'sendas' { Add-RecipientPermission -Identity $u.userPrincipalName -Trustee $delegate.userPrincipalName -AccessRights SendAs -Confirm:$false -ErrorAction Stop | Out-Null }
                'reply'  { $h = '<html><body><p>' + [Security.SecurityElement]::Escape($replyText) + '</p></body></html>'; Set-MailboxAutoReplyConfiguration -Identity $u.userPrincipalName -AutoReplyState Enabled -InternalMessage $h -ExternalMessage $h -ExternalAudience All -ErrorAction Stop }
                'hide'   { Set-Mailbox -Identity $u.userPrincipalName -HiddenFromAddressListsEnabled $true -ErrorAction Stop }
                'lic'    {
                    if ($toShared -and -not @($results | Where-Object { $_.Key -eq 'shared' -and $_.Result -eq 'Done' }).Count) { throw 'Skipped because the mailbox was not converted to shared.' }
                    Invoke-G "/v1.0/users/$($u.id)/assignLicense" 'POST' @{ addLicenses = @(); removeLicenses = @($lic.Direct | ForEach-Object { $_.skuId }) } | Out-Null
                    $msg = 'Removed: ' + ((@($lic.Direct) | ForEach-Object { Get-SkuName $_.skuId }) -join ', ')
                }
            }
            Write-Ok "$($p.Action)"
        } catch { $okk = $false; $msg = "Failed: $(Get-GError $_)"; Write-Bad "$($p.Action): $(Get-GError $_)" }
        Add-TKChange $u.userPrincipalName $p.Action '' '' $msg
        $results += [pscustomobject]@{ Key = $p.Key; Action = $p.Action; Result = $msg }
        if (-not (Test-TKSafety (-not $okk))) { break }
    }

    $blocks = @(
        @{ T = 'h1'; X = 'Employee offboarding' },
        @{ T = 'p'; X = "$($u.displayName) - $($u.userPrincipalName). Done by $($script:TK.Admin) on $(Get-Date -Format 'dd MMM yyyy HH:mm')." },
        @{ T = 'table'; H = @('Step', 'Result'); R = @($results | ForEach-Object { , @($_.Action, $_.Result) }) }
    )
    if ($replyText) { $blocks += @{ T = 'p'; X = "Automatic reply: $replyText" } }
    if ($licWhy) { $blocks += @{ T = 'warn'; X = "Licenses were kept: $licWhy" } }
    foreach ($g in @($lic.Group)) { $blocks += @{ T = 'warn'; X = ((Get-SkuName $g.skuId) + ' comes from group(s): ' + ((@($g.groups) | ForEach-Object { Get-GroupName $_ }) -join ', ') + '. Remove the user from the group to free it.') } }
    $blocks += @(
        @{ T = 'h2'; X = 'Still to do' },
        @{ T = 'p'; X = '1. OneDrive: move important files, or give the manager access (admin center > Users > the user > OneDrive).' },
        @{ T = 'p'; X = '2. Devices: wipe or retire company phones and laptops (Intune), and collect the devices.' },
        @{ T = 'p'; X = '3. Teams and groups the user owned: add a new owner.' },
        @{ T = 'p'; X = '4. Later, when nobody needs the data, delete the account.' },
        @{ T = 'p'; X = 'The BACKUP file in this folder is needed for Undo. Keep it.' }
    )
    New-TKDocx -Path (Join-Path $script:TK.Folder 'Report.docx') -Blocks $blocks
    Save-TKOutputs -Title "Offboarding - $($u.userPrincipalName)" -Summary (($results | ForEach-Object { "$($_.Action): $($_.Result)" }) -join "`n") -Data ([ordered]@{ user = $u.userPrincipalName; results = $results; autoReply = $replyText; licensesKeptReason = $licWhy })
    $c = 'Green'; if (@($results | Where-Object { $_.Result -like 'Failed*' }).Count) { $c = 'Yellow' }
    Write-Box -Color $c -Title 'Finished' -Text 'The report, the BACKUP and the change log are in the report folder. Do not forget OneDrive and the devices.'
    try { Invoke-Item (Join-Path $script:TK.Folder 'Report.docx') } catch { }
}

function Invoke-Undo {
    $b = Read-TKBackup
    $i = @($b.items)[0]
    New-TKFolder ("UNDO " + $i.upn) | Out-Null
    $steps = @($i.steps)
    $plan = @()
    if ($steps -contains 'lic' -and @($i.licenses).Count) { $plan += [pscustomobject]@{ Key = 'lic'; Action = 'Give the licenses back' } }
    if ($steps -contains 'shared' -and $i.mailboxType -eq 'UserMailbox') { $plan += [pscustomobject]@{ Key = 'shared'; Action = 'Convert the mailbox back to a user mailbox' } }
    if ($steps -contains 'access' -and $i.delegate) { $plan += [pscustomobject]@{ Key = 'access'; Action = "Remove Full Access for $($i.delegate)" } }
    if ($steps -contains 'sendas' -and $i.delegate) { $plan += [pscustomobject]@{ Key = 'sendas'; Action = "Remove Send As for $($i.delegate)" } }
    if ($steps -contains 'reply') { $plan += [pscustomobject]@{ Key = 'reply'; Action = 'Put the old automatic reply back' } }
    if ($steps -contains 'hide') { $plan += [pscustomobject]@{ Key = 'hide'; Action = 'Show the user in the address book again' } }
    if ($steps -contains 'block' -and $i.accountEnabled) { $plan += [pscustomobject]@{ Key = 'block'; Action = 'Allow sign-in again' } }
    if (-not $plan.Count) { Write-Box -Color Green -Text 'There is nothing in this BACKUP that can be undone.'; return }
    Write-Box -Color Yellow -Title 'Preview' -Text ("Employee: $($i.upn)`nSign-out and password reset cannot be undone. If a new password was set, reset it again in the admin center.")
    $plan | Select-Object Action | Format-Table -AutoSize | Out-Host
    if (-not (Confirm-TKCount -Count $plan.Count -What 'setting(s)')) { return }
    foreach ($p in $plan) {
        $okk = $true
        try {
            switch ($p.Key) {
                'lic'    { $add = @(@($i.licenses) | ForEach-Object { @{ skuId = "$($_.skuId)"; disabledPlans = @(@($_.disabledPlans) | Where-Object { $_ } | ForEach-Object { "$_" }) } }); Invoke-G "/v1.0/users/$($i.userId)/assignLicense" 'POST' @{ addLicenses = $add; removeLicenses = @() } | Out-Null }
                'shared' { Set-Mailbox -Identity $i.upn -Type Regular -ErrorAction Stop }
                'access' { Remove-MailboxPermission -Identity $i.upn -User $i.delegate -AccessRights FullAccess -InheritanceType All -Confirm:$false -ErrorAction Stop }
                'sendas' { Remove-RecipientPermission -Identity $i.upn -Trustee $i.delegate -AccessRights SendAs -Confirm:$false -ErrorAction Stop }
                'reply'  {
                    if ($i.autoReply -and $i.autoReply.state) {
                        $aud = $i.autoReply.audience; if (-not $aud) { $aud = 'All' }
                        Set-MailboxAutoReplyConfiguration -Identity $i.upn -AutoReplyState $i.autoReply.state -InternalMessage $i.autoReply.internal -ExternalMessage $i.autoReply.external -ExternalAudience $aud -ErrorAction Stop
                    } else { Set-MailboxAutoReplyConfiguration -Identity $i.upn -AutoReplyState Disabled -ErrorAction Stop }
                }
                'hide'   { Set-Mailbox -Identity $i.upn -HiddenFromAddressListsEnabled $false -ErrorAction Stop }
                'block'  { Invoke-G "/v1.0/users/$($i.userId)" 'PATCH' @{ accountEnabled = $true } | Out-Null }
            }
            Write-Ok $p.Action; Add-TKChange $i.upn ("UNDO: " + $p.Action) '' '' 'Done'
        } catch { $okk = $false; Write-Bad "$($p.Action): $(Get-GError $_)"; Add-TKChange $i.upn ("UNDO: " + $p.Action) '' '' ("Failed: " + (Get-GError $_)) }
        if (-not (Test-TKSafety (-not $okk))) { break }
    }
    Write-Box -Color Green -Title 'Undo finished' -Text 'See Change log.csv in the report folder.'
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
