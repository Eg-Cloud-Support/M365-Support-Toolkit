<#
    Get-TenantHealthCheck.ps1  -  M365 Support Toolkit
    Read-only. One full report with a score for the whole tenant:
    tenant details, users, guests, admins, MFA, Conditional Access, sign-in methods, apps and consents,
    licenses and subscriptions, devices, groups, SharePoint sharing, Exchange security, mailboxes,
    mail flow rules, connectors, DKIM / SPF / DMARC / MX, Secure Score and open service issues.
    Reports: Word (Report.docx), Excel (Report.xlsx), web page, JSON, and a protected activity log.
    How to run: right-click the file > Run with PowerShell.
    Designed by Khaled Wefky
#>
$ToolName    = 'Get-TenantHealthCheck'
$ToolVersion = '2.0'

#region ===== M365 Support Toolkit shared helpers v3.1 =====
$ErrorActionPreference = 'Stop'
$ProgressPreference    = 'SilentlyContinue'
$script:TK = [ordered]@{
    Tool = $ToolName; Version = $ToolVersion; Started = Get-Date
    Log = New-Object System.Collections.ArrayList
    Changes = New-Object System.Collections.ArrayList
    Folder = $null; Tenant = ''; TenantName = ''; Admin = ''; AdminName = ''
    Graph = $false; Exchange = $false
}
# Activity log: every event is chained to the one before it with SHA-256.
# If any event is edited, removed or moved, the chain no longer matches.
$script:TKSha    = [Security.Cryptography.SHA256]::Create()
$script:TKPrev   = ('0' * 64)
$script:TKBadXml = '[\x00-\x08\x0B\x0C\x0E-\x1F]'
function Get-TKHash { param([string]$Text)
    $bytes = [Text.Encoding]::UTF8.GetBytes($Text)
    return (($script:TKSha.ComputeHash($bytes) | ForEach-Object { $_.ToString('x2') }) -join '')
}
function Add-TKLog { param([string]$Kind, [string]$Text)
    $seq  = $script:TK.Log.Count + 1
    $time = (Get-Date).ToString('yyyy-MM-ddTHH:mm:ss.fffzzz')
    $hash = Get-TKHash ("$seq|$time|$Kind|$Text|" + $script:TKPrev)
    [void]$script:TK.Log.Add([pscustomobject][ordered]@{ Seq = $seq; Time = $time; Kind = $Kind; Text = $Text; PrevHash = $script:TKPrev; Hash = $hash })
    $script:TKPrev = $hash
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
function Write-Wait { param([string]$Text = '') $t = 'Please wait, we are working for you...'; if ($Text) { $t = "$t ($Text)" }; Write-Host "   $t" -ForegroundColor DarkYellow; Add-TKLog 'wait' $t }
function Write-Ok   { param([string]$Text) Write-Host "   [OK] $Text" -ForegroundColor Green; Add-TKLog 'ok' $Text }
function Write-Warn { param([string]$Text) Write-Host "   [!]  $Text" -ForegroundColor Yellow; Add-TKLog 'warning' $Text }
function Write-Bad  { param([string]$Text) Write-Host "   [X]  $Text" -ForegroundColor Red; Add-TKLog 'problem' $Text }
function Write-Info { param([string]$Text) Write-Host "        $Text" -ForegroundColor Gray; Add-TKLog 'info' $Text }
function Read-TK { param([string]$Prompt, [string[]]$Valid = @(), [string]$Default = '', [switch]$AllowEmpty)
    while ($true) {
        $p = $Prompt; if ($Default) { $p = "$Prompt [$Default]" }
        $a = Read-Host "   $p"
        if ($null -eq $a) { $a = '' }
        $a = $a.Trim()
        if (-not $a -and $Default) { $a = $Default }
        if (-not $a -and -not $AllowEmpty -and -not $Valid.Count) { Write-Host '   Please type an answer.' -ForegroundColor Yellow; Add-TKLog 'input-rejected' "$Prompt (empty answer)"; continue }
        if ($Valid.Count -and -not ($Valid | Where-Object { $_ -ieq $a })) { Write-Host ('   Please type one of: ' + ($Valid -join ', ')) -ForegroundColor Yellow; Add-TKLog 'input-rejected' "$Prompt (typed: $a)"; continue }
        Add-TKLog 'question' $Prompt
        Add-TKLog 'answer' $a
        return $a
    }
}
function Read-YesNo { param([string]$Prompt, [string]$Default = 'N') return ((Read-TK "$Prompt (Y/N)" -Valid @('Y','N','y','n') -Default $Default).ToUpper() -eq 'Y') }
function Show-Banner { param([string]$What)
    Clear-Host
    $w = Get-TKWidth
    Write-Host ('=' * ($w + 4)) -ForegroundColor DarkRed
    Write-Host ("  M365 Support Toolkit  |  $ToolName v$ToolVersion") -ForegroundColor White
    Write-Host ("  $What") -ForegroundColor Gray
    Write-Host ('=' * ($w + 4)) -ForegroundColor DarkRed
    Write-Box -Color Green -Title 'Read-only' -Text 'This script only reads information. It does not change anything in your tenant.'
}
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
        Add-TKLog 'signin' ("Graph: " + $me.userPrincipalName + " / tenant " + $ctx.TenantId)
        $miss = @($Scopes | Where-Object { $ctx.Scopes -notcontains $_ })
        if ($miss.Count) { Write-Warn ('These permissions were not granted, some checks may be skipped: ' + ($miss -join ', ')) }
    }
    if ($Exchange) {
        Write-Wait 'connecting to Exchange Online'
        $upn = $script:TK.Admin
        if ($upn) { Connect-ExchangeOnline -UserPrincipalName $upn -ShowBanner:$false -ErrorAction Stop | Out-Null }
        else { Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop | Out-Null }
        $script:TK.Exchange = $true
        Add-TKLog 'signin' 'Exchange Online connected'
        if (-not $script:TK.TenantName) { try { $script:TK.TenantName = (Get-OrganizationConfig).DisplayName } catch { } }
    }
    $name = $script:TK.AdminName; if (-not $name) { $name = 'there' }
    Write-Box -Color Green -Title "Welcome, $name" -Text ("You are connected to: " + $script:TK.TenantName + "`nSigned in as: " + $script:TK.Admin)
}
function Disconnect-TK {
    if ($script:TK.Exchange) { try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null } catch { } }
    if ($script:TK.Graph)    { try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch { } }
    Add-TKLog 'signout' 'Disconnected'
}
function Invoke-G { param([string]$Uri, [string]$Method = 'GET', [switch]$Eventual)
    $h = @{}; if ($Eventual) { $h['ConsistencyLevel'] = 'eventual' }
    for ($i = 1; $i -le 4; $i++) {
        try { return Invoke-MgGraphRequest -Method $Method -Uri $Uri -Headers $h -OutputType PSObject -ErrorAction Stop }
        catch {
            $m = $_.Exception.Message
            if ($i -lt 4 -and ($m -match '429|TooManyRequests|503|504|ServiceUnavailable|GatewayTimeout')) { Start-Sleep -Seconds (3 * $i); continue }
            throw
        }
    }
}
# Sends every item to the pipeline on its own. Use:  $x = @(Get-GAll '...')
function Get-GAll { param([string]$Uri, [switch]$Eventual, [int]$Max = 100000)
    $count = 0
    $next = $Uri
    while ($next -and $count -lt $Max) {
        $r = Invoke-G $next -Eventual:$Eventual
        foreach ($v in @($r.value)) { if ($null -ne $v) { $count++; $v } }
        $next = $r.'@odata.nextLink'
    }
}
function Get-GError { param($Err)
    $m = "$($Err.Exception.Message)"
    if ($m -match 'Authorization_RequestDenied|Forbidden|403') { return 'Access denied (the signed-in admin does not have the right role or permission).' }
    if ($m -match 'Request_ResourceNotFound|NotFound|404') { return 'Not found.' }
    if ($m -match 'premium|P1|P2|license') { return 'This needs an Entra ID P1 or P2 license.' }
    if ($m.Length -gt 220) { $m = $m.Substring(0, 220) + '...' }
    return $m
}
function ConvertTo-TKDate { param($Value)
    if ($null -eq $Value -or "$Value" -eq '') { return $null }
    if ($Value -is [datetime]) { return $Value }
    try { return [datetime]"$Value" } catch { return $null }
}
function Format-TKDate { param($Value) $d = ConvertTo-TKDate $Value; if ($d) { return $d.ToString('yyyy-MM-dd') }; return '' }
function Format-TKValue { param($v)
    if ($null -eq $v) { return '' }
    if ($v -is [bool]) { if ($v) { return 'Yes' } else { return 'No' } }
    if ($v -is [datetime]) { return $v.ToString('yyyy-MM-dd HH:mm') }
    if ($v -is [System.Collections.IEnumerable] -and $v -isnot [string]) { return ((@($v) | ForEach-Object { "$_" }) -join ', ') }
    return "$v"
}
function New-TKFolder { param([string]$Label = '')
    $root = Join-Path ([Environment]::GetFolderPath('Desktop')) 'M365 Toolkit Reports'
    $name = "$ToolName " + (Get-Date -Format 'yyyy-MM-dd HHmm')
    if ($Label) { $name = "$name $($Label -replace '[\\/:*?""<>|@]', '_')" }
    $f = Join-Path $root $name
    New-Item -ItemType Directory -Path $f -Force | Out-Null
    $script:TK.Folder = $f
    Add-TKLog 'folder' $f
    return $f
}
function ConvertTo-XmlText { param([string]$s) if ($null -eq $s) { return '' }; return [Security.SecurityElement]::Escape(($s -replace $script:TKBadXml, '')) }
#---------------- Word report ----------------
# Blocks: @{T='h1'|'h2'|'h3'|'p'|'small'|'good'|'warn'|'bad'|'pb'|'table'; X='text'; O=objects; H=@(columns); S=font size}
function New-TKDocx { param([string]$Path, [object[]]$Blocks)
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    $run = { param($t, $b, $sz, $col)
        $rp = ''; if ($b) { $rp += '<w:b/>' }; if ($col) { $rp += "<w:color w:val=""$col""/>" }; if ($sz) { $rp += "<w:sz w:val=""$sz""/>" }
        return "<w:r><w:rPr><w:rFonts w:ascii=""Segoe UI"" w:hAnsi=""Segoe UI"" w:cs=""Segoe UI""/>$rp</w:rPr><w:t xml:space=""preserve"">$(ConvertTo-XmlText $t)</w:t></w:r>"
    }
    $statusColor = @{ Problem = 'B91C1C'; Warning = 'B45309'; OK = '15803D'; Info = '1D4ED8'; Skipped = '6B7280' }
    $sb = New-Object System.Text.StringBuilder
    foreach ($b in $Blocks) {
        switch ($b.T) {
            'h1'    { [void]$sb.Append('<w:p><w:pPr><w:spacing w:before="120" w:after="120"/></w:pPr>' + (& $run $b.X $true 40 'C00000') + '</w:p>') }
            'h2'    { [void]$sb.Append('<w:p><w:pPr><w:keepNext/><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="2" w:color="E60000"/></w:pBdr><w:spacing w:before="320" w:after="100"/></w:pPr>' + (& $run $b.X $true 28 '1F2937') + '</w:p>') }
            'h3'    { [void]$sb.Append('<w:p><w:pPr><w:keepNext/><w:spacing w:before="220" w:after="60"/></w:pPr>' + (& $run $b.X $true 22 '374151') + '</w:p>') }
            'p'     { [void]$sb.Append('<w:p>' + (& $run $b.X $false 20 '374151') + '</w:p>') }
            'small' { [void]$sb.Append('<w:p>' + (& $run $b.X $false 16 '6B7280') + '</w:p>') }
            'good'  { [void]$sb.Append('<w:p>' + (& $run ('OK   ' + $b.X) $true 24 '15803D') + '</w:p>') }
            'warn'  { [void]$sb.Append('<w:p>' + (& $run ('!    ' + $b.X) $true 24 'B45309') + '</w:p>') }
            'bad'   { [void]$sb.Append('<w:p>' + (& $run ('X    ' + $b.X) $true 24 'B91C1C') + '</w:p>') }
            'pb'    { [void]$sb.Append('<w:p><w:r><w:br w:type="page"/></w:r></w:p>') }
            'table' {
                $objs = @($b.O | Where-Object { $null -ne $_ })
                if (-not $objs.Count) { [void]$sb.Append('<w:p>' + (& $run '(nothing found)' $false 18 '6B7280') + '</w:p>'); break }
                $cols = @($b.H); if (-not $cols.Count) { $cols = @($objs[0].PSObject.Properties.Name) }
                $sz = 18; if ($b.S) { $sz = [int]$b.S }
                $bd = '<w:tblBorders><w:top w:val="single" w:sz="4" w:color="D1D5DB"/><w:left w:val="single" w:sz="4" w:color="D1D5DB"/><w:bottom w:val="single" w:sz="4" w:color="D1D5DB"/><w:right w:val="single" w:sz="4" w:color="D1D5DB"/><w:insideH w:val="single" w:sz="4" w:color="D1D5DB"/><w:insideV w:val="single" w:sz="4" w:color="D1D5DB"/></w:tblBorders>'
                $nc = [Math]::Max(1, $cols.Count); $cw = [int](9900 / $nc)
                [void]$sb.Append("<w:tbl><w:tblPr><w:tblW w:w=""5000"" w:type=""pct""/>$bd<w:tblLayout w:type=""autofit""/><w:tblCellMar><w:left w:w=""80"" w:type=""dxa""/><w:right w:w=""80"" w:type=""dxa""/></w:tblCellMar></w:tblPr><w:tblGrid>" + ((1..$nc | ForEach-Object { "<w:gridCol w:w=""$cw""/>" }) -join '') + '</w:tblGrid>')
                [void]$sb.Append('<w:tr><w:trPr><w:tblHeader/></w:trPr>')
                foreach ($h in $cols) { [void]$sb.Append('<w:tc><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="F3F4F6"/></w:tcPr><w:p>' + (& $run "$h" $true $sz '111827') + '</w:p></w:tc>') }
                [void]$sb.Append('</w:tr>')
                foreach ($o in $objs) {
                    [void]$sb.Append('<w:tr><w:trPr><w:cantSplit/></w:trPr>')
                    foreach ($c in $cols) {
                        $txt = Format-TKValue $o.$c
                        $colr = '1F2937'; $bold = $false
                        if ($c -eq 'Status' -and $statusColor.ContainsKey($txt)) { $colr = $statusColor[$txt]; $bold = $true }
                        [void]$sb.Append('<w:tc><w:p>' + (& $run $txt $bold $sz $colr) + '</w:p></w:tc>')
                    }
                    [void]$sb.Append('</w:tr>')
                }
                [void]$sb.Append('</w:tbl><w:p/>')
            }
        }
    }
    [void]$sb.Append('<w:p>' + (& $run ("Made with M365 Support Toolkit - $ToolName v$ToolVersion - " + (Get-Date -Format 'dd MMM yyyy HH:mm')) $false 16 '9CA3AF') + '</w:p>')
    $doc = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' + $sb.ToString() +
           '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="900" w:right="900" w:bottom="900" w:left="900" w:header="500" w:footer="500" w:gutter="0"/></w:sectPr></w:body></w:document>'
    $ct = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
    $rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
    Save-TKZip -Path $Path -Parts @(@('[Content_Types].xml', $ct), @('_rels/.rels', $rels), @('word/document.xml', $doc))
}
function Save-TKZip { param([string]$Path, [object[]]$Parts)
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    if (Test-Path -LiteralPath $Path) { Remove-Item -LiteralPath $Path -Force }
    $zip = [IO.Compression.ZipFile]::Open($Path, 'Create')
    try {
        foreach ($e in $Parts) {
            $entry = $zip.CreateEntry($e[0]); $w = New-Object IO.StreamWriter($entry.Open(), (New-Object Text.UTF8Encoding($false)))
            $w.Write($e[1]); $w.Close()
        }
    } finally { $zip.Dispose() }
}
#---------------- Excel report (no extra module needed) ----------------
function Get-TKColName { param([int]$n) $s = ''; while ($n -gt 0) { $m = ($n - 1) % 26; $s = [string][char](65 + $m) + $s; $n = [int][math]::Floor(($n - 1) / 26) }; return $s }
# Sheets: ordered hashtable  'Sheet name' = array of objects
function New-TKXlsx { param([string]$Path, $Sheets)
    $ns  = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    $rns = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $parts = New-Object System.Collections.ArrayList
    $sheetList = ''; $relList = ''; $ctList = ''; $defNames = ''
    $used = @{}; $i = 0
    foreach ($k in @($Sheets.Keys)) {
        $rows = @($Sheets[$k] | Where-Object { $null -ne $_ })
        if (-not $rows.Count) { $rows = @([pscustomobject]@{ Result = 'Nothing found' }) }
        $cols = @($rows[0].PSObject.Properties.Name)
        $i++
        $name = ("$k" -replace '[\[\]:\*\?/\\]', '-').Trim()
        if (-not $name) { $name = "Sheet$i" }
        if ($name.Length -gt 31) { $name = $name.Substring(0, 31) }
        $base = $name; $n2 = 2
        while ($used.ContainsKey($name.ToLower())) { $suf = " ($n2)"; $name = $base.Substring(0, [Math]::Min($base.Length, 31 - $suf.Length)) + $suf; $n2++ }
        $used[$name.ToLower()] = $true
        $letters = @(1..$cols.Count | ForEach-Object { Get-TKColName $_ })
        $widths = @($cols | ForEach-Object { [Math]::Max(10, [Math]::Min(60, "$_".Length + 4)) })
        $sb = New-Object System.Text.StringBuilder
        [void]$sb.Append('<row r="1">')
        for ($j = 0; $j -lt $cols.Count; $j++) { [void]$sb.Append('<c r="' + $letters[$j] + '1" t="inlineStr" s="1"><is><t xml:space="preserve">' + [Security.SecurityElement]::Escape(($cols[$j] -replace $script:TKBadXml, '')) + '</t></is></c>') }
        [void]$sb.Append('</row>')
        $r = 1
        foreach ($row in $rows) {
            $r++
            [void]$sb.Append('<row r="' + $r + '">')
            for ($j = 0; $j -lt $cols.Count; $j++) {
                $v = $row.($cols[$j])
                if ($null -eq $v) { continue }
                $ref = $letters[$j] + $r
                if ($v -is [int] -or $v -is [long] -or $v -is [double] -or $v -is [decimal] -or $v -is [single]) {
                    $t = [Convert]::ToString($v, [Globalization.CultureInfo]::InvariantCulture)
                    [void]$sb.Append('<c r="' + $ref + '"><v>' + $t + '</v></c>')
                } else {
                    $t = Format-TKValue $v
                    if ($t.Length -gt 32000) { $t = $t.Substring(0, 32000) }
                    [void]$sb.Append('<c r="' + $ref + '" t="inlineStr"><is><t xml:space="preserve">' + [Security.SecurityElement]::Escape(($t -replace $script:TKBadXml, '')) + '</t></is></c>')
                }
                if (($t.Length + 2) -gt $widths[$j]) { $widths[$j] = [Math]::Min(60, $t.Length + 2) }
            }
            [void]$sb.Append('</row>')
        }
        $colsXml = ''
        for ($j = 0; $j -lt $cols.Count; $j++) { $colsXml += '<col min="' + ($j + 1) + '" max="' + ($j + 1) + '" width="' + $widths[$j] + '" customWidth="1"/>' }
        $last = $letters[-1]
        $sel = ''; if ($i -eq 1) { $sel = ' tabSelected="1"' }
        $ws = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="' + $ns + '" xmlns:r="' + $rns + '"><sheetViews><sheetView workbookViewId="0"' + $sel + '><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>' + $colsXml + '</cols><sheetData>' + $sb.ToString() + '</sheetData><autoFilter ref="A1:' + $last + $r + '"/></worksheet>'
        [void]$parts.Add(@("xl/worksheets/sheet$i.xml", $ws))
        $xn = [Security.SecurityElement]::Escape($name)
        $sheetList += '<sheet name="' + $xn + '" sheetId="' + $i + '" r:id="rId' + $i + '"/>'
        $relList   += '<Relationship Id="rId' + $i + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + $i + '.xml"/>'
        $ctList    += '<Override PartName="/xl/worksheets/sheet' + $i + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        $defNames  += '<definedName name="_xlnm._FilterDatabase" localSheetId="' + ($i - 1) + '" hidden="1">' + [Security.SecurityElement]::Escape("'" + $name.Replace("'", "''") + "'!`$A`$1:`$$last`$$r") + '</definedName>'
    }
    $stId = $i + 1
    $wb = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="' + $ns + '" xmlns:r="' + $rns + '"><bookViews><workbookView/></bookViews><sheets>' + $sheetList + '</sheets><definedNames>' + $defNames + '</definedNames></workbook>'
    $wbRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + $relList + '<Relationship Id="rId' + $stId + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'
    $styles = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="' + $ns + '"><fonts count="2"><font><sz val="10"/><name val="Segoe UI"/></font><font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Segoe UI"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFC00000"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'
    $ct = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' + $ctList + '</Types>'
    $rootRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
    $all = @(@('[Content_Types].xml', $ct), @('_rels/.rels', $rootRels), @('xl/workbook.xml', $wb), @('xl/_rels/workbook.xml.rels', $wbRels), @('xl/styles.xml', $styles)) + @($parts)
    Save-TKZip -Path $Path -Parts $all
}
#---------------- JSON report, web page, activity log ----------------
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
<p><small>The full report is in Report.docx (Word) and Report.xlsx (Excel) in the same folder.</small></p>
<p><button type="button" id="cp">Copy JSON</button> <small id="st"></small></p><pre id="js">$safe</pre>
<script>document.getElementById('cp').onclick=function(){var t=document.getElementById('js').textContent;var a=document.createElement('textarea');a.value=t;document.body.appendChild(a);a.select();document.execCommand('copy');a.remove();document.getElementById('st').textContent='Copied';};</script>
</body></html>
"@
    [IO.File]::WriteAllText((Join-Path $f 'Report.html'), $html, (New-Object Text.UTF8Encoding($false)))
}
function Save-TKSession {
    try {
        Add-TKLog 'end' 'Session finished'
        $root = Join-Path ([Environment]::GetFolderPath('Desktop')) 'M365 Toolkit Reports\Session logs'
        if (-not (Test-Path $root)) { New-Item -ItemType Directory -Path $root -Force | Out-Null }
        $log = [ordered]@{
            tool = $ToolName; version = $ToolVersion; started = $script:TK.Started.ToString('s'); ended = (Get-Date).ToString('s')
            tenant = $script:TK.TenantName; tenantId = $script:TK.Tenant; runBy = $script:TK.Admin; computer = $env:COMPUTERNAME; windowsUser = $env:USERNAME
            chain = [ordered]@{
                algorithm = 'SHA-256'; events = $script:TK.Log.Count; finalHash = $script:TKPrev
                howToCheck = 'For every event, SHA-256 of the UTF-8 text  Seq|Time|Kind|Text|PrevHash  must equal Hash, and PrevHash must equal the Hash of the event before it (the first PrevHash is 64 zeros). finalHash must equal the Hash of the last event and the value in Activity log fingerprint.txt.'
            }
            events = $script:TK.Log
        }
        $j = $log | ConvertTo-Json -Depth 6
        $enc = New-Object Text.UTF8Encoding($false)
        $fp = "Activity log fingerprint (SHA-256 of the last event): $($script:TKPrev)`r`nEvents: $($script:TK.Log.Count)`r`nTool: $ToolName v$ToolVersion`r`nSaved: $((Get-Date).ToString('s'))"
        $base = "$ToolName " + $script:TK.Started.ToString('yyyy-MM-dd HHmmss')
        [IO.File]::WriteAllText((Join-Path $root "$base.json"), $j, $enc)
        [IO.File]::WriteAllText((Join-Path $root "$base fingerprint.txt"), $fp, $enc)
        if ($script:TK.Folder -and (Test-Path $script:TK.Folder)) {
            [IO.File]::WriteAllText((Join-Path $script:TK.Folder 'Activity log.json'), $j, $enc)
            [IO.File]::WriteAllText((Join-Path $script:TK.Folder 'Activity log fingerprint.txt'), $fp, $enc)
        }
    } catch { Write-Host "   Activity log could not be saved: $($_.Exception.Message)" -ForegroundColor Yellow }
}
#endregion ===== shared helpers =====

#region ===== Tenant health check =====
$SkuNames = @{
    'SPB' = 'Microsoft 365 Business Premium'; 'O365_BUSINESS_PREMIUM' = 'Microsoft 365 Business Standard'; 'O365_BUSINESS_ESSENTIALS' = 'Microsoft 365 Business Basic'
    'O365_BUSINESS' = 'Microsoft 365 Apps for business'; 'OFFICESUBSCRIPTION' = 'Microsoft 365 Apps for enterprise'; 'SPE_E3' = 'Microsoft 365 E3'; 'SPE_E5' = 'Microsoft 365 E5'
    'SPE_F1' = 'Microsoft 365 F3'; 'M365_F1' = 'Microsoft 365 F1'; 'ENTERPRISEPACK' = 'Office 365 E3'; 'ENTERPRISEPREMIUM' = 'Office 365 E5'; 'STANDARDPACK' = 'Office 365 E1'
    'DESKLESSPACK' = 'Office 365 F3'; 'EXCHANGESTANDARD' = 'Exchange Online (Plan 1)'; 'EXCHANGEENTERPRISE' = 'Exchange Online (Plan 2)'; 'EXCHANGEARCHIVE_ADDON' = 'Exchange Online Archiving'
    'EXCHANGEDESKLESS' = 'Exchange Online Kiosk'; 'EMS' = 'Enterprise Mobility + Security E3'; 'EMSPREMIUM' = 'Enterprise Mobility + Security E5'; 'AAD_PREMIUM' = 'Entra ID P1'
    'AAD_PREMIUM_P2' = 'Entra ID P2'; 'POWER_BI_PRO' = 'Power BI Pro'; 'POWER_BI_STANDARD' = 'Power BI (free)'; 'FLOW_FREE' = 'Power Automate Free'; 'TEAMS_EXPLORATORY' = 'Teams Exploratory'
    'VISIOCLIENT' = 'Visio Plan 2'; 'PROJECTPROFESSIONAL' = 'Project Plan 3'; 'MCOEV' = 'Teams Phone Standard'; 'MCOMEETADV' = 'Teams Audio Conferencing'
    'Microsoft_Teams_Premium' = 'Teams Premium'; 'Microsoft_365_Copilot' = 'Microsoft 365 Copilot'; 'INTUNE_A' = 'Intune Plan 1'; 'ATP_ENTERPRISE' = 'Defender for Office 365 (Plan 1)'
    'BUSINESS_PREMIUM_AND_MICROSOFT_365_COPILOT_FOR_BUSINESS' = 'Microsoft 365 Business Premium + Copilot'
}
$GA = '62e90394-69f5-4237-9190-012177145e10'
$MsTenants = @('f8cdef31-a31e-4b4a-93e4-5f571e91255a', '72f988bf-86f1-41af-91ab-2d7cd011db47')
$script:Checks  = New-Object System.Collections.ArrayList
$script:Details = [ordered]@{}
$script:Glance  = [ordered]@{}
$script:WordFullListOnlyInExcel = @('Users', 'MFA registration', 'Devices', 'Groups', 'Mailboxes')
$script:HS = @{ UserById = @{}; RowById = @{}; HasSignIn = $false; AcceptedDomains = @(); DeepScan = $false; Note = '' }
$script:Saved = $false
$script:SkuMap = @{}
$script:SkuTried = $false

function Get-SkuMap {
    if ($script:SkuMap.Count -or $script:SkuTried) { return $script:SkuMap }
    $script:SkuTried = $true
    try {
        foreach ($s in @((Invoke-G '/v1.0/subscribedSkus').value)) {
            $n = $SkuNames["$($s.skuPartNumber)"]; if (-not $n) { $n = "$($s.skuPartNumber)" }
            $script:SkuMap["$($s.skuId)"] = [pscustomobject]@{ Id = "$($s.skuId)"; Part = "$($s.skuPartNumber)"; Name = $n; Total = [int]$s.prepaidUnits.enabled; Suspended = [int]$s.prepaidUnits.suspended; Warning = [int]$s.prepaidUnits.warning; Used = [int]$s.consumedUnits; Status = "$($s.capabilityStatus)"; AppliesTo = "$($s.appliesTo)" }
        }
    } catch { Write-Info "Licenses could not be read: $(Get-GError $_)" }
    return $script:SkuMap
}
function Get-SkuName { param([string]$Id) $m = Get-SkuMap; if ($m.ContainsKey($Id)) { return $m[$Id].Name }; return $Id }
function Add-C { param([string]$Area, [string]$Check, [string]$Status, [string]$Found, [string]$Why = '', [string]$Fix = '', [int]$Weight = 0)
    [void]$script:Checks.Add([pscustomobject][ordered]@{ Area = $Area; Check = $Check; Status = $Status; Found = $Found; Why = $Why; Fix = $Fix; Weight = $Weight })
    switch ($Status) {
        'OK'      { Write-Ok "$Check - $Found" }
        'Warning' { Write-Warn "$Check - $Found" }
        'Problem' { Write-Bad "$Check - $Found" }
        'Skipped' { Write-Host "   [-]  $Check - skipped: $Found" -ForegroundColor DarkGray; Add-TKLog 'skipped' "$Check - $Found" }
        default   { Write-Info "$Check - $Found" }
    }
}
function Set-Glance { param([string]$Name, $Value) $script:Glance[$Name] = (Format-TKValue $Value) }
function Invoke-Section { param([string]$Name, [scriptblock]$Body)
    Write-Step $Name
    try { & $Body }
    catch {
        $e = Get-GError $_
        Add-TKLog 'error' "$Name : $($_.Exception.Message) | line $($_.InvocationInfo.ScriptLineNumber)"
        Add-C $Name "$Name (part of this section)" 'Skipped' $e '' '' 0
    }
}
function Join-Short { param($Items, [int]$Max = 10)
    $a = @($Items | Where-Object { $_ }); if (-not $a.Count) { return '' }
    $t = ($a | Select-Object -First $Max) -join ', '
    if ($a.Count -gt $Max) { $t += " and $($a.Count - $Max) more" }
    return $t
}

# ---------- 1. tenant ----------
function Test-Tenant {
    Write-Wait 'reading tenant details'
    $org = @((Invoke-G '/v1.0/organization').value)[0]
    $vd = @($org.verifiedDomains)
    $def = ($vd | Where-Object { $_.isDefault } | Select-Object -First 1).name
    $ini = ($vd | Where-Object { $_.isInitial } | Select-Object -First 1).name
    $tech = Join-Short @($org.technicalNotificationMails) 5
    $lastSync = ConvertTo-TKDate $org.onPremisesLastSyncDateTime
    $script:Details['Tenant'] = @(
        [pscustomobject][ordered]@{ Item = 'Name'; Value = "$($org.displayName)" }
        [pscustomobject][ordered]@{ Item = 'Tenant ID'; Value = "$($org.id)" }
        [pscustomobject][ordered]@{ Item = 'Created'; Value = (Format-TKDate $org.createdDateTime) }
        [pscustomobject][ordered]@{ Item = 'Country'; Value = "$($org.countryLetterCode)" }
        [pscustomobject][ordered]@{ Item = 'Preferred language'; Value = "$($org.preferredLanguage)" }
        [pscustomobject][ordered]@{ Item = 'Default domain'; Value = "$def" }
        [pscustomobject][ordered]@{ Item = 'First domain (onmicrosoft.com)'; Value = "$ini" }
        [pscustomobject][ordered]@{ Item = 'Technical contact'; Value = $(if ($tech) { $tech } else { 'Not set' }) }
        [pscustomobject][ordered]@{ Item = 'Directory sync from on-premises'; Value = $(if ($org.onPremisesSyncEnabled) { 'On' } else { 'Off (cloud only)' }) }
        [pscustomobject][ordered]@{ Item = 'Last directory sync'; Value = $(if ($lastSync) { $lastSync.ToString('yyyy-MM-dd HH:mm') } else { '' }) }
    )
    Set-Glance 'Tenant' "$($org.displayName)"
    Set-Glance 'Tenant ID' "$($org.id)"
    Set-Glance 'Created' (Format-TKDate $org.createdDateTime)
    Set-Glance 'Default domain' "$def"
    if ($org.onPremisesSyncEnabled) {
        if (-not $lastSync) { Add-C 'Tenant' 'Directory sync' 'Problem' 'Turned on but never synced' 'Changes in on-premises AD do not reach Microsoft 365.' 'Check the Entra Connect server and its service. Check-DirectorySync has the details.' 5 }
        else {
            $hrs = [math]::Round(((Get-Date) - $lastSync).TotalHours, 1)
            if ($hrs -gt 3) { Add-C 'Tenant' 'Directory sync' 'Problem' "Last sync $hrs hours ago" 'Sync normally runs every 30 minutes. New users, password changes and leavers are not updated.' 'Check the Entra Connect server and its service. Check-DirectorySync has the details.' 5 }
            else { Add-C 'Tenant' 'Directory sync' 'OK' "Last sync $hrs hours ago" '' '' 5 }
        }
    } else { Add-C 'Tenant' 'Directory sync' 'Info' 'Cloud-only tenant (no sync from on-premises)' '' '' 0 }
    if (-not $tech) { Add-C 'Tenant' 'Technical contact' 'Warning' 'Not set' 'Microsoft sends important service and security notices to this address.' 'Admin center > Settings > Org settings > Organization profile > Organization information.' 1 }
    else { Add-C 'Tenant' 'Technical contact' 'OK' $tech '' '' 1 }

    $doms = @(Get-GAll '/v1.0/domains')
    $script:Details['Domains in Entra'] = @($doms | ForEach-Object {
        $pv = $_.passwordValidityPeriodInDays
        [pscustomobject][ordered]@{ Domain = "$($_.id)"; Default = [bool]$_.isDefault; Verified = [bool]$_.isVerified; SignIn = "$($_.authenticationType)"
            PasswordExpires = $(if (-not $pv -or [long]$pv -ge 2147483647) { 'Never' } else { "Every $pv days" }); Services = (Format-TKValue $_.supportedServices) }
    })
    Set-Glance 'Domains' "$($doms.Count) ($(@($doms | Where-Object { $_.isVerified }).Count) verified)"
    $unv = @($doms | Where-Object { -not $_.isVerified })
    if ($unv.Count) { Add-C 'Tenant' 'Domains not verified' 'Warning' (Join-Short ($unv | ForEach-Object { $_.id })) 'An unverified domain cannot be used for email or sign-in.' 'Finish verification in the admin center > Settings > Domains, or remove the domain.' 1 }
    $fed = @($doms | Where-Object { "$($_.authenticationType)" -eq 'Federated' })
    if ($fed.Count) { Add-C 'Tenant' 'Federated domains' 'Info' (Join-Short ($fed | ForEach-Object { $_.id })) 'Sign-in for these domains is handled by another system (for example AD FS).' '' 0 }
    $exp = @($doms | Where-Object { $_.isVerified -and $_.passwordValidityPeriodInDays -and [long]$_.passwordValidityPeriodInDays -lt 2147483647 })
    if ($exp.Count) { Add-C 'Tenant' 'Passwords expire' 'Info' (Join-Short ($exp | ForEach-Object { "$($_.id) ($($_.passwordValidityPeriodInDays) days)" })) 'Microsoft recommends passwords that do not expire when MFA is on. Forced changes lead to weaker passwords.' 'Only after MFA is enforced: admin center > Settings > Org settings > Security and privacy > Password expiration policy.' 0 }
}

# ---------- 2. users and guests ----------
function Test-Users {
    Write-Wait 'reading all users (this can take a few minutes in big tenants)'
    $sel = 'id,displayName,userPrincipalName,mail,userType,accountEnabled,assignedLicenses,createdDateTime,onPremisesSyncEnabled,passwordPolicies,lastPasswordChangeDateTime,externalUserState,department,jobTitle,usageLocation'
    $users = @()
    try { $users = @(Get-GAll "/v1.0/users?`$select=$sel,signInActivity&`$top=120" -Max 50000); $script:HS.HasSignIn = $true }
    catch {
        Write-Info "Last sign-in dates could not be read ($(Get-GError $_)). Reading users without them."
        $users = @(Get-GAll "/v1.0/users?`$select=$sel&`$top=999" -Max 50000)
    }
    $null = Get-SkuMap
    $cut = (Get-Date).AddDays(-90)
    $rows = New-Object System.Collections.ArrayList
    $blocked = New-Object System.Collections.ArrayList
    $stale = New-Object System.Collections.ArrayList
    $oldGuests = New-Object System.Collections.ArrayList
    $neverExp = 0; $i = 0
    foreach ($u in $users) {
        $i++; if ($i % 200 -eq 0) { Write-Progress -Activity 'Reading users' -Status "$i of $($users.Count)" -PercentComplete ([int](100 * $i / [Math]::Max(1, $users.Count))) }
        $last = $null
        if ($script:HS.HasSignIn -and $u.signInActivity) {
            $a1 = ConvertTo-TKDate $u.signInActivity.lastSignInDateTime
            $a2 = ConvertTo-TKDate $u.signInActivity.lastNonInteractiveSignInDateTime
            $last = $a1; if ($a2 -and (-not $last -or $a2 -gt $last)) { $last = $a2 }
        }
        $created = ConvertTo-TKDate $u.createdDateTime
        $lic = @($u.assignedLicenses | Where-Object { $_ })
        $lastText = $(if (-not $script:HS.HasSignIn) { 'Unknown' } elseif ($last) { $last.ToString('yyyy-MM-dd') } else { 'Never' })
        $row = [pscustomobject][ordered]@{
            Name = "$($u.displayName)"; UPN = "$($u.userPrincipalName)"; Type = "$($u.userType)"; Enabled = [bool]$u.accountEnabled
            Licenses = (($lic | ForEach-Object { Get-SkuName "$($_.skuId)" }) -join ', '); Source = $(if ($u.onPremisesSyncEnabled) { 'On-premises (synced)' } else { 'Cloud' })
            Created = (Format-TKDate $u.createdDateTime); LastSignIn = $lastText; PasswordNeverExpires = ("$($u.passwordPolicies)" -match 'DisablePasswordExpiration')
            LastPasswordChange = (Format-TKDate $u.lastPasswordChangeDateTime); Department = "$($u.department)"; JobTitle = "$($u.jobTitle)"; UsageLocation = "$($u.usageLocation)"; GuestInvite = "$($u.externalUserState)"
        }
        [void]$rows.Add($row)
        $script:HS.UserById["$($u.id)"] = $u
        $script:HS.RowById["$($u.id)"] = $row
        if (-not $u.accountEnabled -and $lic.Count) { [void]$blocked.Add([pscustomobject][ordered]@{ Name = $row.Name; UPN = $row.UPN; Licenses = $row.Licenses }) }
        if ($script:HS.HasSignIn -and $u.accountEnabled -and $created -and $created -lt $cut -and (-not $last -or $last -lt $cut)) {
            if ("$($u.userType)" -eq 'Member' -and $lic.Count) { [void]$stale.Add([pscustomobject][ordered]@{ Name = $row.Name; UPN = $row.UPN; LastSignIn = $lastText; Licenses = $row.Licenses }) }
            elseif ("$($u.userType)" -eq 'Guest') { [void]$oldGuests.Add([pscustomobject][ordered]@{ Guest = $row.UPN; Created = $row.Created; LastSignIn = $lastText; Invite = $row.GuestInvite }) }
        }
        if ("$($u.userType)" -eq 'Member' -and $u.accountEnabled -and -not $u.onPremisesSyncEnabled -and $row.PasswordNeverExpires) { $neverExp++ }
    }
    Write-Progress -Activity 'Reading users' -Completed
    $script:Details['Users'] = $rows
    $members = @($rows | Where-Object { $_.Type -eq 'Member' })
    $guests  = @($rows | Where-Object { $_.Type -eq 'Guest' })
    $licensed = @($members | Where-Object { $_.Licenses }).Count
    Set-Glance 'Users (members)' "$($members.Count) ($(@($members | Where-Object { $_.Enabled }).Count) can sign in, $licensed licensed)"
    Set-Glance 'Synced from on-premises' "$(@($members | Where-Object { $_.Source -ne 'Cloud' }).Count)"
    Set-Glance 'Guests' "$($guests.Count)"
    $pend = @($guests | Where-Object { $_.GuestInvite -eq 'PendingAcceptance' }).Count
    Add-C 'Guests' 'Guest accounts' 'Info' "$($guests.Count) guests ($pend never accepted the invite)" 'Old guests keep access to Teams and files.' 'Review guests every few months (Access reviews or the admin center).' 0
    if ($blocked.Count) { Add-C 'Licenses' 'Blocked users with licenses' 'Warning' "$($blocked.Count) blocked users" 'Licenses on blocked accounts are paid for but not used.' 'Run Remove-BlockedUserLicenses (it skips mailboxes that still need a license).' 5; $script:Details['Blocked users with licenses'] = $blocked }
    else { Add-C 'Licenses' 'Blocked users with licenses' 'OK' 'None' '' '' 5 }
    if (-not $script:HS.HasSignIn) {
        Add-C 'Licenses' 'Licensed users with no sign-in for 90 days' 'Skipped' 'Sign-in dates need Entra ID P1' '' '' 0
    } elseif ($stale.Count) {
        Add-C 'Licenses' 'Licensed users with no sign-in for 90 days' 'Warning' "$($stale.Count) users" 'They may have left, and their license is wasted.' 'Check with the customer, then offboard them (Offboard-User).' 3
        $script:Details['No sign-in for 90 days'] = $stale
    } else { Add-C 'Licenses' 'Licensed users with no sign-in for 90 days' 'OK' 'None' '' '' 3 }
    if ($script:HS.HasSignIn) {
        if ($oldGuests.Count) { Add-C 'Guests' 'Guests with no sign-in for 90 days' 'Warning' "$($oldGuests.Count) guests" 'Guests nobody uses can still open shared files and Teams.' 'Remove guests that are no longer needed (Entra admin center > Users > filter: Guest).' 2; $script:Details['Inactive guests'] = $oldGuests }
        else { Add-C 'Guests' 'Guests with no sign-in for 90 days' 'OK' 'None' '' '' 2 }
    }
    if ($neverExp) { Add-C 'Users' 'Users whose password never expires' 'Info' "$neverExp cloud users" 'This is fine when MFA is on for them.' '' 0 }
}

# ---------- 3. admins ----------
function Test-Admins {
    Write-Wait 'reading admin roles'
    $admins = @{}; $others = New-Object System.Collections.ArrayList
    $roles = @(Get-GAll "/v1.0/directoryRoles?`$select=id,displayName,roleTemplateId")
    foreach ($r in $roles) {
        foreach ($m in @(Get-GAll "/v1.0/directoryRoles/$($r.id)/members?`$select=id,displayName,userPrincipalName,accountEnabled,userType,onPremisesSyncEnabled")) {
            if ("$($m.'@odata.type')" -ne '#microsoft.graph.user') { [void]$others.Add([pscustomobject][ordered]@{ Role = "$($r.displayName)"; Member = "$($m.displayName)"; Kind = ("$($m.'@odata.type')" -replace '#microsoft.graph.', '') }); continue }
            $id = "$($m.id)"
            if (-not $admins.ContainsKey($id)) { $admins[$id] = [pscustomobject]@{ Id = $id; Name = "$($m.displayName)"; UPN = "$($m.userPrincipalName)"; Enabled = [bool]$m.accountEnabled; Type = "$($m.userType)"; Synced = [bool]$m.onPremisesSyncEnabled; Roles = @(); Global = $false; MFA = '' } }
            $admins[$id].Roles += "$($r.displayName)"
            if ("$($r.roleTemplateId)" -eq $GA) { $admins[$id].Global = $true }
        }
    }
    $active = @($admins.Values | Where-Object { $_.Enabled })
    $gaList = @($active | Where-Object { $_.Global })
    $n = $gaList.Count
    Set-Glance 'Admins' "$($active.Count) active ($n Global Administrators)"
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
    $noMfa = @($active | Where-Object { $_.MFA -eq 'No' })
    if ($noMfa.Count) { Add-C 'Admins' 'Admins without MFA' 'Problem' ("$($noMfa.Count): " + (Join-Short ($noMfa | ForEach-Object { $_.UPN }))) 'An admin without MFA is the biggest risk in any tenant.' 'Register MFA for these admins today.' 20 }
    else { Add-C 'Admins' 'Admins without MFA' 'OK' "All $($active.Count) active admins have MFA" '' '' 20 }
    $gAdm = @($active | Where-Object { $_.Type -eq 'Guest' })
    if ($gAdm.Count) { Add-C 'Admins' 'Guests with admin roles' 'Problem' (Join-Short ($gAdm | ForEach-Object { $_.UPN })) 'An outside account controls part of your tenant.' 'Remove the role, or use a member account for this person.' 8 }
    else { Add-C 'Admins' 'Guests with admin roles' 'OK' 'None' '' '' 8 }
    $sAdm = @($active | Where-Object { $_.Synced })
    if ($sAdm.Count) { Add-C 'Admins' 'Admins synced from on-premises' 'Warning' (Join-Short ($sAdm | ForEach-Object { $_.UPN })) 'If the on-premises AD is hacked, these cloud admins are hacked too.' 'Use cloud-only accounts (name@tenant.onmicrosoft.com) for admin roles.' 3 }
    $script:Details['Admins'] = @($admins.Values | Sort-Object { -[int]$_.Global }, Name | ForEach-Object {
        $last = ''; if ($script:HS.RowById.ContainsKey($_.Id)) { $last = $script:HS.RowById[$_.Id].LastSignIn }
        [pscustomobject][ordered]@{ Name = $_.Name; UPN = $_.UPN; Roles = ($_.Roles -join ', '); GlobalAdmin = $_.Global; Enabled = $_.Enabled; MFA = $_.MFA; Source = $(if ($_.Synced) { 'On-premises' } else { 'Cloud' }); LastSignIn = $last }
    })
    if ($others.Count) { $script:Details['Apps and groups with admin roles'] = $others }
    try {
        $el = @(Get-GAll '/v1.0/roleManagement/directory/roleEligibilitySchedules')
        Add-C 'Admins' 'Eligible admin roles (PIM)' 'Info' "$($el.Count) eligible assignments" 'Eligible roles are only active when the person asks for them. This is good practice.' '' 0
    } catch { }
}

# ---------- 4. MFA and sign-in ----------
function Test-SignIn {
    $sd = $null; $caAll = @(); $caOk = $true
    try { $sd = [bool](Invoke-G '/v1.0/policies/identitySecurityDefaultsEnforcementPolicy').isEnabled } catch { }
    try { $caAll = @(Get-GAll '/v1.0/identity/conditionalAccess/policies') } catch { $caOk = $false; Write-Info "Conditional Access could not be read: $(Get-GError $_)" }
    $ca = @($caAll | Where-Object { $_.state -eq 'enabled' })
    $ro = @($caAll | Where-Object { $_.state -eq 'enabledForReportingButNotEnforced' })
    Set-Glance 'Security Defaults' $(if ($sd) { 'On' } elseif ($null -eq $sd) { 'Unknown' } else { 'Off' })
    Set-Glance 'Conditional Access policies' $(if ($caOk) { "$($ca.Count) on, $($ro.Count) report-only, $($caAll.Count - $ca.Count - $ro.Count) off" } else { 'Could not be read' })
    $caMfaAll = @($ca | Where-Object { (@($_.grantControls.builtInControls) -contains 'mfa' -or $_.grantControls.authenticationStrength) -and (@($_.conditions.users.includeUsers) -contains 'All') })
    $caMfaAny = @($ca | Where-Object { @($_.grantControls.builtInControls) -contains 'mfa' -or $_.grantControls.authenticationStrength })
    $caLegacy = @($ca | Where-Object { @($_.grantControls.builtInControls) -contains 'block' -and (@($_.conditions.clientAppTypes) -contains 'exchangeActiveSync' -or @($_.conditions.clientAppTypes) -contains 'other') })
    if ($sd) { Add-C 'Sign-in' 'MFA is enforced' 'OK' 'Security Defaults are on' 'Every user must use MFA.' '' 20 }
    elseif ($caMfaAll.Count) { Add-C 'Sign-in' 'MFA is enforced' 'OK' "Conditional Access: $(Join-Short ($caMfaAll | ForEach-Object { $_.displayName }))" 'A policy asks every user for MFA.' '' 20 }
    elseif ($caMfaAny.Count) { Add-C 'Sign-in' 'MFA is enforced' 'Warning' "Only some users: $(Join-Short ($caMfaAny | ForEach-Object { $_.displayName }))" 'Users outside these policies can sign in with a password only.' 'Make a Conditional Access policy that requires MFA for all users (exclude one break-glass account).' 20 }
    else { Add-C 'Sign-in' 'MFA is enforced' 'Problem' $(if ($caOk) { 'No Security Defaults and no MFA policy' } else { 'Security Defaults are off and Conditional Access could not be read' }) 'A stolen password is enough to get in.' 'Turn on Security Defaults (Entra admin center > Overview > Properties), or use Conditional Access.' 20 }
    if ($sd -or $caLegacy.Count) { Add-C 'Sign-in' 'Old sign-in methods (legacy authentication) blocked' 'OK' $(if ($sd) { 'Blocked by Security Defaults' } else { "Blocked by: $(Join-Short ($caLegacy | ForEach-Object { $_.displayName }))" }) '' '' 5 }
    else { Add-C 'Sign-in' 'Old sign-in methods (legacy authentication) blocked' 'Warning' 'Not blocked' 'Old protocols like POP, IMAP and basic SMTP skip MFA.' 'Block legacy authentication with Conditional Access or Security Defaults.' 5 }
    if ($ro.Count) { Add-C 'Sign-in' 'Conditional Access policies in report-only mode' 'Info' (Join-Short ($ro | ForEach-Object { $_.displayName })) 'Report-only policies are tested but do not protect anyone yet.' 'Turn them on after checking the sign-in logs.' 0 }
    $stMap = @{ enabled = 'On'; disabled = 'Off'; enabledForReportingButNotEnforced = 'Report-only' }
    $script:Details['Conditional Access'] = @($caAll | ForEach-Object {
        $g = @($_.grantControls.builtInControls | Where-Object { $_ }); if ($_.grantControls.authenticationStrength) { $g += "strength: $($_.grantControls.authenticationStrength.displayName)" }
        [pscustomobject][ordered]@{ Policy = "$($_.displayName)"; State = $stMap["$($_.state)"]; Users = (Format-TKValue $_.conditions.users.includeUsers); Excluded = (Format-TKValue $_.conditions.users.excludeUsers); Apps = (Format-TKValue $_.conditions.applications.includeApplications); ClientApps = (Format-TKValue $_.conditions.clientAppTypes); Grant = ($g -join ', '); Modified = (Format-TKDate $_.modifiedDateTime) }
    })
    try {
        $reg = @(Get-GAll '/v1.0/reports/authenticationMethods/userRegistrationDetails?$top=999' | Where-Object { "$($_.userType)" -eq 'member' })
        if ($reg.Count) {
            $mfaN = @($reg | Where-Object { $_.isMfaRegistered }).Count
            $pct = [math]::Round(100 * $mfaN / $reg.Count)
            $st = 'OK'; if ($pct -lt 90) { $st = 'Warning' }; if ($pct -lt 60) { $st = 'Problem' }
            Add-C 'Sign-in' 'Users registered for MFA' $st "$pct% of $($reg.Count) users" 'Users without MFA cannot be protected even when MFA is enforced.' $(if ($st -ne 'OK') { 'Ask the remaining users to register at https://aka.ms/mysecurityinfo. Get-MFAStatus lists them.' } else { '' }) 10
            $sspr = [math]::Round(100 * @($reg | Where-Object { $_.isSsprRegistered }).Count / $reg.Count)
            Add-C 'Sign-in' 'Users registered for self-service password reset' 'Info' "$sspr% of $($reg.Count) users" 'Users who are registered can reset a forgotten password without calling support.' '' 0
            Set-Glance 'MFA registered' "$pct% of members"
            $script:Details['MFA registration'] = @($reg | ForEach-Object { [pscustomobject][ordered]@{ Name = "$($_.userDisplayName)"; UPN = "$($_.userPrincipalName)"; MFA = [bool]$_.isMfaRegistered; SSPR = [bool]$_.isSsprRegistered; Passwordless = [bool]$_.isPasswordlessCapable; Admin = [bool]$_.isAdmin; Methods = (Format-TKValue $_.methodsRegistered); DefaultMethod = "$($_.userPreferredMethodForSecondaryAuthentication)" } })
            $no = @($reg | Where-Object { -not $_.isMfaRegistered } | ForEach-Object {
                $en = ''; if ($script:HS.UserById.ContainsKey("$($_.id)")) { $en = [bool]$script:HS.UserById["$($_.id)"].accountEnabled }
                [pscustomobject][ordered]@{ Name = "$($_.userDisplayName)"; UPN = "$($_.userPrincipalName)"; CanSignIn = $en; Admin = [bool]$_.isAdmin } })
            if ($no.Count) { $script:Details['Users without MFA'] = $no }
        }
    } catch { Add-C 'Sign-in' 'Users registered for MFA' 'Skipped' (Get-GError $_) 'Needs Entra ID P1 or P2.' 'Run Get-MFAStatus for this list.' 0 }
    try {
        $amp = Invoke-G '/v1.0/policies/authenticationMethodsPolicy'
        $names = @{ MicrosoftAuthenticator = 'Microsoft Authenticator'; Fido2 = 'Passkeys (FIDO2)'; Sms = 'Text message (SMS)'; Voice = 'Phone call'; Email = 'Email one-time code'; TemporaryAccessPass = 'Temporary Access Pass'; SoftwareOath = 'Other authenticator apps'; HardwareOath = 'Hardware tokens'; X509Certificate = 'Certificates'; QRCodePin = 'QR code' }
        $cfg = @($amp.authenticationMethodConfigurations)
        $script:Details['Sign-in methods'] = @($cfg | ForEach-Object { $nm = $names["$($_.id)"]; if (-not $nm) { $nm = "$($_.id)" }; [pscustomobject][ordered]@{ Method = $nm; State = $(if ($_.state -eq 'enabled') { 'On' } else { 'Off' }) } })
        $weak = @($cfg | Where-Object { $_.state -eq 'enabled' -and @('Sms', 'Voice') -contains "$($_.id)" })
        if ($weak.Count) { Add-C 'Sign-in' 'Text message and phone call are allowed for MFA' 'Info' (Join-Short ($weak | ForEach-Object { $names["$($_.id)"] })) 'These are the weakest MFA methods and can be stolen with SIM swap.' 'Move users to Microsoft Authenticator or passkeys, then turn these off.' 0 }
    } catch { }
}

# ---------- 5. apps and guest settings ----------
function Test-Apps {
    $ap = Invoke-G '/v1.0/policies/authorizationPolicy'
    $dp = $ap.defaultUserRolePermissions
    $grant = @($dp.permissionGrantPoliciesAssigned)
    if ($grant -match 'legacy') { Add-C 'Apps' 'Users can give apps access to company data' 'Problem' 'Any user can consent to any app' 'Phishing apps trick users into giving them access to mail and files.' 'Entra admin center > Enterprise applications > Consent and permissions: allow only verified publishers, or admin consent.' 8 }
    elseif ($grant -match 'low') { Add-C 'Apps' 'Users can give apps access to company data' 'OK' 'Only low-risk permissions from verified publishers' '' '' 8 }
    else { Add-C 'Apps' 'Users can give apps access to company data' 'OK' 'Users cannot consent' '' '' 8 }
    if ($dp.allowedToCreateApps) { Add-C 'Apps' 'Users can register apps' 'Warning' 'Yes' 'Any user can create an app that can later ask for access to company data.' 'Entra admin center > Users > User settings: Users can register applications = No.' 3 }
    else { Add-C 'Apps' 'Users can register apps' 'OK' 'No' '' '' 3 }
    if ($null -ne $dp.allowedToCreateTenants) {
        if ($dp.allowedToCreateTenants) { Add-C 'Apps' 'Users can create new tenants' 'Warning' 'Yes' 'Users can create tenants outside your control and become their admin.' 'Entra admin center > Users > User settings: Restrict non-admin users from creating tenants = Yes.' 2 }
        else { Add-C 'Apps' 'Users can create new tenants' 'OK' 'No' '' '' 2 }
    }
    if ($ap.allowEmailVerifiedUsersToJoinOrganization) { Add-C 'Guests' 'Self-service sign-up with an email address' 'Warning' 'On' 'People with an email on your domain can join the tenant on their own.' 'Turn off with Update-MgPolicyAuthorizationPolicy -AllowEmailVerifiedUsersToJoinOrganization:$false.' 2 }
    if ("$($ap.allowInvitesFrom)" -eq 'everyone') { Add-C 'Guests' 'Who can invite guests' 'Warning' 'Everyone, including guests' 'Guests can invite other outside people.' 'External collaboration settings: allow only members or admins to invite.' 3 }
    else { Add-C 'Guests' 'Who can invite guests' 'OK' "$($ap.allowInvitesFrom)" '' '' 3 }
    $gr = "$($ap.guestUserRoleId)"
    if ($gr -eq 'a0b1b346-4d3e-4e8b-98f8-753987be4970') { Add-C 'Guests' 'What guests can see' 'Problem' 'Same as members' 'Guests can read your whole directory: all users, groups and their details.' 'External collaboration settings: Guest user access = limited, or restricted.' 5 }
    elseif ($gr -eq '2af84b1e-32c8-42b7-82bc-daa82404023b') { Add-C 'Guests' 'What guests can see' 'OK' 'Restricted (most secure)' '' '' 5 }
    else { Add-C 'Guests' 'What guests can see' 'OK' 'Limited (default)' '' '' 5 }
    $script:Details['Tenant settings for users and guests'] = @(
        [pscustomobject][ordered]@{ Setting = 'Users can consent to apps'; Value = (Format-TKValue $grant) }
        [pscustomobject][ordered]@{ Setting = 'Users can register apps'; Value = [bool]$dp.allowedToCreateApps }
        [pscustomobject][ordered]@{ Setting = 'Users can create security groups'; Value = [bool]$dp.allowedToCreateSecurityGroups }
        [pscustomobject][ordered]@{ Setting = 'Users can read other users'; Value = [bool]$dp.allowedToReadOtherUsers }
        [pscustomobject][ordered]@{ Setting = 'Who can invite guests'; Value = "$($ap.allowInvitesFrom)" }
        [pscustomobject][ordered]@{ Setting = 'Self-service sign-up with email'; Value = [bool]$ap.allowEmailVerifiedUsersToJoinOrganization }
        [pscustomobject][ordered]@{ Setting = 'Users can reset their own password'; Value = [bool]$ap.allowedToUseSSPR }
        [pscustomobject][ordered]@{ Setting = 'Old MSOnline PowerShell blocked'; Value = [bool]$ap.blockMsolPowerShell }
    )
    Write-Wait 'reading app registrations and their secrets'
    $soon = (Get-Date).AddDays(30); $now = Get-Date
    $creds = New-Object System.Collections.ArrayList
    $apps = @(Get-GAll "/v1.0/applications?`$select=displayName,appId,createdDateTime,passwordCredentials,keyCredentials&`$top=999" -Max 5000)
    foreach ($a in $apps) {
        foreach ($c in @($a.passwordCredentials | Where-Object { $_ })) { $e = ConvertTo-TKDate $c.endDateTime; [void]$creds.Add([pscustomobject][ordered]@{ App = "$($a.displayName)"; Kind = 'Secret'; Name = "$($c.displayName)"; Expires = (Format-TKDate $e); Status = $(if (-not $e) { 'Unknown' } elseif ($e -lt $now) { 'Expired' } elseif ($e -lt $soon) { 'Expires in 30 days' } else { 'OK' }) }) }
        foreach ($c in @($a.keyCredentials | Where-Object { $_ })) { $e = ConvertTo-TKDate $c.endDateTime; [void]$creds.Add([pscustomobject][ordered]@{ App = "$($a.displayName)"; Kind = 'Certificate'; Name = "$($c.displayName)"; Expires = (Format-TKDate $e); Status = $(if (-not $e) { 'Unknown' } elseif ($e -lt $now) { 'Expired' } elseif ($e -lt $soon) { 'Expires in 30 days' } else { 'OK' }) }) }
    }
    Set-Glance 'App registrations' "$($apps.Count)"
    if ($creds.Count) { $script:Details['App secrets and certificates'] = $creds }
    $exp = @($creds | Where-Object { $_.Status -eq 'Expires in 30 days' })
    if ($exp.Count) { Add-C 'Apps' 'App secrets that expire in 30 days' 'Warning' (Join-Short ($exp | ForEach-Object { "$($_.App) ($($_.Expires))" })) 'The app or integration stops working when the secret expires.' 'Make a new secret or certificate and update the app that uses it.' 3 }
    else { Add-C 'Apps' 'App secrets that expire in 30 days' 'OK' 'None' '' '' 3 }
    $old = @($creds | Where-Object { $_.Status -eq 'Expired' })
    if ($old.Count) { Add-C 'Apps' 'Expired app secrets' 'Info' "$($old.Count) expired" 'Expired secrets are not a risk, but they show apps that may be broken or unused.' 'Remove secrets and apps that are no longer used.' 0 }
    Write-Wait 'reading permissions that users and admins gave to apps'
    $grants = @(Get-GAll '/v1.0/oauth2PermissionGrants?$top=999' -Max 10000)
    $risky = New-Object System.Collections.ArrayList
    $rows = New-Object System.Collections.ArrayList
    $n = 0
    foreach ($g in @($grants | Group-Object clientId)) {
        $sp = $null
        if ($n -lt 300) { $n++; try { $sp = Invoke-G "/v1.0/servicePrincipals/$($g.Name)?`$select=displayName,appOwnerOrganizationId,publisherName,verifiedPublisher" } catch { } }
        $isMs = $sp -and ($MsTenants -contains "$($sp.appOwnerOrganizationId)")
        $scopes = @($g.Group | ForEach-Object { "$($_.scope)".Trim() -split '\s+' } | Where-Object { $_ } | Select-Object -Unique)
        $allUsers = @($g.Group | Where-Object { $_.consentType -eq 'AllPrincipals' }).Count -gt 0
        $people = @($g.Group | Where-Object { $_.consentType -eq 'Principal' }).Count
        $pub = ''; if ($sp) { $pub = "$($sp.verifiedPublisher.displayName)"; if (-not $pub) { $pub = "$($sp.publisherName)" } }
        $row = [pscustomobject][ordered]@{ App = $(if ($sp) { "$($sp.displayName)" } else { "$($g.Name)" }); Publisher = $pub; MicrosoftApp = [bool]$isMs; GivenFor = $(if ($allUsers) { 'All users (admin)' } else { "$people user(s)" }); Permissions = ($scopes -join ' ') }
        [void]$rows.Add($row)
        if (-not $isMs -and @($scopes | Where-Object { $_ -match '^(Mail\.|Files\.|Sites\.|Directory\.|User\.ReadWrite|MailboxSettings\.ReadWrite|full_access_as_user|EWS\.|Contacts\.ReadWrite|Calendars\.ReadWrite)' }).Count) { [void]$risky.Add($row) }
    }
    if ($rows.Count) { $script:Details['App permissions given'] = @($rows | Sort-Object MicrosoftApp, App) }
    if ($risky.Count) { Add-C 'Apps' 'Outside apps with access to mail, files or the directory' 'Warning' (Join-Short ($risky | ForEach-Object { $_.App })) 'Check every app is known and still needed. A bad app keeps access even after a password reset.' 'Entra admin center > Enterprise applications > the app > Permissions: review or remove.' 4 }
    else { Add-C 'Apps' 'Outside apps with access to mail, files or the directory' 'OK' 'None found' '' '' 4 }
}

# ---------- 6. licenses and subscriptions ----------
function Test-Licenses {
    $m = Get-SkuMap
    if (-not $m.Count) { throw 'Licenses could not be read.' }
    $paid = @($m.Values | Where-Object { $_.Total -gt 0 -and $_.Total -lt 10000 })
    $unused = @($paid | Where-Object { $_.Total -gt $_.Used } | ForEach-Object { [pscustomobject]@{ License = $_.Name; Free = $_.Total - $_.Used } })
    $bad = @($m.Values | Where-Object { $_.Status -in @('Suspended', 'Warning', 'LockedOut') })
    $script:Details['Licenses'] = @($m.Values | Sort-Object Name | ForEach-Object { [pscustomobject][ordered]@{ License = $_.Name; Code = $_.Part; Total = $_.Total; Used = $_.Used; Free = ($_.Total - $_.Used); Status = $_.Status; InGracePeriod = $_.Warning; Suspended = $_.Suspended } })
    Set-Glance 'Licenses' "$($m.Count) products, $(($paid | Measure-Object Used -Sum).Sum) of $(($paid | Measure-Object Total -Sum).Sum) assigned"
    if ($bad.Count) { Add-C 'Licenses' 'Subscriptions with a problem' 'Warning' (Join-Short ($bad | ForEach-Object { "$($_.Name) ($($_.Status))" })) 'Expired or suspended subscriptions stop working for users.' 'Check billing in the admin center > Billing > Your products.' 3 }
    else { Add-C 'Licenses' 'Subscriptions with a problem' 'OK' 'None' '' '' 3 }
    $sumFree = ($unused | Measure-Object Free -Sum).Sum; if (-not $sumFree) { $sumFree = 0 }
    if ($sumFree) { Add-C 'Licenses' 'Unused paid licenses' 'Warning' "$sumFree unused: $(Join-Short ($unused | ForEach-Object { "$($_.License) $($_.Free)" }))" 'You pay for licenses nobody uses.' 'Lower the count at renewal, or assign them. Get-LicenseReport has the details.' 3 }
    else { Add-C 'Licenses' 'Unused paid licenses' 'OK' 'None' '' '' 3 }
    try {
        $subs = @(Get-GAll '/v1.0/directory/subscriptions')
        $soon = (Get-Date).AddDays(30)
        $script:Details['Subscriptions'] = @($subs | ForEach-Object {
            $nm = $SkuNames["$($_.skuPartNumber)"]; if (-not $nm) { $nm = "$($_.skuPartNumber)" }
            [pscustomobject][ordered]@{ Subscription = $nm; Status = "$($_.status)"; Licenses = [int]$_.totalLicenses; Trial = [bool]$_.isTrial; Started = (Format-TKDate $_.createdDateTime); NextDate = (Format-TKDate $_.nextLifecycleDateTime) } })
        $ending = @($subs | Where-Object { $d = ConvertTo-TKDate $_.nextLifecycleDateTime; $d -and $d -lt $soon -and "$($_.status)" -ne 'Enabled' })
        $trial = @($subs | Where-Object { $_.isTrial -and "$($_.status)" -eq 'Enabled' })
        if ($ending.Count) { Add-C 'Licenses' 'Subscriptions ending soon' 'Warning' (Join-Short ($ending | ForEach-Object { "$($_.skuPartNumber) ($(Format-TKDate $_.nextLifecycleDateTime))" })) 'Users lose access when the subscription ends.' 'Renew or move users to another license before the date.' 3 }
        if ($trial.Count) { Add-C 'Licenses' 'Trial subscriptions' 'Info' (Join-Short ($trial | ForEach-Object { "$($_.skuPartNumber) (until $(Format-TKDate $_.nextLifecycleDateTime))" })) 'Trials end on their own. Users of these products lose the features.' 'Buy the product or move users before the trial ends.' 0 }
    } catch { Write-Info "Subscription dates could not be read: $(Get-GError $_)" }
}

# ---------- 7. devices ----------
function Test-Devices {
    Write-Wait 'reading devices'
    $dev = @(Get-GAll "/v1.0/devices?`$select=displayName,operatingSystem,operatingSystemVersion,trustType,isCompliant,isManaged,approximateLastSignInDateTime,accountEnabled,registrationDateTime&`$top=999" -Max 50000)
    $join = @{ AzureAd = 'Entra joined'; ServerAd = 'Hybrid joined'; Workplace = 'Registered (personal)' }
    $cut = (Get-Date).AddDays(-90)
    $rows = @($dev | ForEach-Object {
        $l = ConvertTo-TKDate $_.approximateLastSignInDateTime
        $jt = $join["$($_.trustType)"]; if (-not $jt) { $jt = "$($_.trustType)" }
        [pscustomobject][ordered]@{ Device = "$($_.displayName)"; OS = "$($_.operatingSystem)"; Version = "$($_.operatingSystemVersion)"; Join = $jt; Managed = [bool]$_.isManaged; Compliant = [bool]$_.isCompliant; Enabled = [bool]$_.accountEnabled; LastActivity = (Format-TKDate $l); Registered = (Format-TKDate $_.registrationDateTime); Stale = [bool]($l -and $l -lt $cut) } })
    $script:Details['Devices'] = $rows
    Set-Glance 'Devices' "$($rows.Count) ($(@($rows | Where-Object { $_.Managed }).Count) managed by Intune)"
    $script:Details['Devices summary'] = @($rows | Group-Object OS, Join | Sort-Object Count -Descending | ForEach-Object { [pscustomobject][ordered]@{ OSAndJoin = $_.Name; Devices = $_.Count } })
    $stale = @($rows | Where-Object { $_.Stale -and $_.Enabled })
    if ($stale.Count) { Add-C 'Devices' 'Devices not used for 90 days' 'Warning' "$($stale.Count) of $($rows.Count) devices" 'Old devices make the list messy and can still hold company data.' 'Disable them, then delete after 30 more days (Entra admin center > Devices).' 2 }
    elseif ($rows.Count) { Add-C 'Devices' 'Devices not used for 90 days' 'OK' 'None' '' '' 2 }
    $nc = @($rows | Where-Object { $_.Managed -and -not $_.Compliant })
    if ($nc.Count) { Add-C 'Devices' 'Managed devices that are not compliant' 'Info' "$($nc.Count) devices" 'These devices do not meet the Intune compliance rules.' 'Check them in Intune > Devices > Compliance.' 0 }
}

# ---------- 8. groups and Teams ----------
function Test-Groups {
    Write-Wait 'reading groups'
    $grp = @(Get-GAll "/v1.0/groups?`$select=id,displayName,mail,groupTypes,mailEnabled,securityEnabled,visibility,createdDateTime,resourceProvisioningOptions&`$top=999" -Max 50000)
    $rows = New-Object System.Collections.ArrayList
    foreach ($g in $grp) {
        $types = @($g.groupTypes)
        $kind = $(if ($types -contains 'Unified') { $(if (@($g.resourceProvisioningOptions) -contains 'Team') { 'Team' } else { 'Microsoft 365 group' }) } elseif ($g.mailEnabled -and $g.securityEnabled) { 'Mail-enabled security' } elseif ($g.mailEnabled) { 'Distribution list' } else { 'Security' })
        [void]$rows.Add([pscustomobject][ordered]@{ Id = "$($g.id)"; Group = "$($g.displayName)"; Email = "$($g.mail)"; Kind = $kind; Dynamic = ($types -contains 'DynamicMembership'); Visibility = "$($g.visibility)"; Created = (Format-TKDate $g.createdDateTime); Owners = '' })
    }
    $m365 = @($rows | Where-Object { $_.Kind -in @('Team', 'Microsoft 365 group') })
    Write-Wait "checking owners of $($m365.Count) Microsoft 365 groups and Teams"
    $noOwner = New-Object System.Collections.ArrayList; $i = 0
    foreach ($g in ($m365 | Select-Object -First 1000)) {
        $i++; Write-Progress -Activity 'Checking group owners' -Status $g.Group -PercentComplete ([int](100 * $i / [Math]::Max(1, [Math]::Min(1000, $m365.Count))))
        try { $o = @((Invoke-G "/v1.0/groups/$($g.Id)/owners?`$select=id&`$top=5").value); $g.Owners = $o.Count; if (-not $o.Count) { [void]$noOwner.Add([pscustomobject][ordered]@{ Group = $g.Group; Kind = $g.Kind; Email = $g.Email; Created = $g.Created }) } } catch { $g.Owners = '?' }
    }
    Write-Progress -Activity 'Checking group owners' -Completed
    $script:Details['Groups'] = @($rows | Select-Object Group, Email, Kind, Dynamic, Visibility, Owners, Created)
    $teams = @($rows | Where-Object { $_.Kind -eq 'Team' }).Count
    Set-Glance 'Groups' "$($rows.Count) ($teams Teams, $($m365.Count - $teams) other Microsoft 365, $(@($rows | Where-Object { $_.Kind -eq 'Distribution list' }).Count) distribution lists, $(@($rows | Where-Object { $_.Kind -like '*ecurity' }).Count) security)"
    if ($noOwner.Count) { Add-C 'Groups' 'Teams and Microsoft 365 groups without an owner' 'Warning' "$($noOwner.Count) groups" 'Nobody can manage members or answer access requests.' 'Add an owner (admin center > Teams and groups > Active teams and groups).' 2; $script:Details['Groups without an owner'] = $noOwner }
    elseif ($m365.Count) { Add-C 'Groups' 'Teams and Microsoft 365 groups without an owner' 'OK' 'None' '' '' 2 }
    $pub = @($m365 | Where-Object { $_.Visibility -eq 'Public' })
    if ($pub.Count) { Add-C 'Groups' 'Public Teams and Microsoft 365 groups' 'Info' "$($pub.Count) public" 'Anyone in the company can join a public team and read its files.' 'Make teams with sensitive data Private.' 0 }
}

# ---------- 9. SharePoint and OneDrive ----------
function Test-SharePoint {
    $s = Invoke-G '/v1.0/admin/sharepoint/settings'
    $map = @{ disabled = 'Only people in the company'; existingExternalUserSharingOnly = 'Existing guests only'; externalUserSharingOnly = 'New and existing guests (sign-in needed)'; externalUserAndGuestSharing = 'Anyone (links without sign-in)' }
    $cap = "$($s.sharingCapability)"; $capT = $map[$cap]; if (-not $capT) { $capT = $cap }
    $script:Details['SharePoint and OneDrive'] = @(
        [pscustomobject][ordered]@{ Setting = 'External sharing'; Value = $capT }
        [pscustomobject][ordered]@{ Setting = 'Domain limits for sharing'; Value = "$($s.sharingDomainRestrictionMode)" }
        [pscustomobject][ordered]@{ Setting = 'Allowed domains'; Value = (Format-TKValue $s.sharingAllowedDomainList) }
        [pscustomobject][ordered]@{ Setting = 'Blocked domains'; Value = (Format-TKValue $s.sharingBlockedDomainList) }
        [pscustomobject][ordered]@{ Setting = 'Guests can share again'; Value = [bool]$s.isResharingByExternalUsersEnabled }
        [pscustomobject][ordered]@{ Setting = 'Old sign-in protocols allowed'; Value = [bool]$s.isLegacyAuthProtocolsEnabled }
        [pscustomobject][ordered]@{ Setting = 'Sync only on domain-joined PCs'; Value = [bool]$s.isUnmanagedSyncAppForTenantRestricted }
        [pscustomobject][ordered]@{ Setting = 'OneDrive kept after user is deleted (days)'; Value = "$($s.deletedUserPersonalSiteRetentionPeriodInDays)" }
    )
    Set-Glance 'SharePoint external sharing' $capT
    if ($cap -eq 'externalUserAndGuestSharing') { Add-C 'SharePoint' 'Anyone links (no sign-in)' 'Warning' 'Allowed' 'Files can be opened by anyone who gets the link, even outside the company.' 'SharePoint admin center > Policies > Sharing: New and existing guests. Or set Anyone links to expire.' 4 }
    else { Add-C 'SharePoint' 'Anyone links (no sign-in)' 'OK' $capT '' '' 4 }
    if ($s.isLegacyAuthProtocolsEnabled) { Add-C 'SharePoint' 'Old sign-in protocols for SharePoint' 'Warning' 'Allowed' 'Apps that cannot do MFA can still open SharePoint.' 'Set-SPOTenant -LegacyAuthProtocolsEnabled $false (SharePoint Online PowerShell).' 3 }
    else { Add-C 'SharePoint' 'Old sign-in protocols for SharePoint' 'OK' 'Blocked' '' '' 3 }
    if ($s.isResharingByExternalUsersEnabled) { Add-C 'SharePoint' 'Guests can share your files with others' 'Info' 'Yes' 'A guest can pass your files on to more outside people.' 'SharePoint admin center > Policies > Sharing > More external sharing settings.' 0 }
}

# ---------- 10. Exchange Online ----------
function Get-TKBytes { param($s) if ("$s" -match '\(([\d,\. ]+) bytes\)') { return [double]($matches[1] -replace '[^\d]', '') }; return $null }
function Test-Email {
    $domains = @(); try { $domains = @(Get-AcceptedDomain | ForEach-Object { "$($_.DomainName)".ToLower() }); $script:HS.AcceptedDomains = $domains } catch { }
    try { $script:Details['Accepted domains'] = @(Get-AcceptedDomain | ForEach-Object { [pscustomobject][ordered]@{ Domain = "$($_.DomainName)"; Type = "$($_.DomainType)"; Default = [bool]$_.Default } }) } catch { }
    try {
        $aud = (Get-AdminAuditLogConfig).UnifiedAuditLogIngestionEnabled
        if ($aud) { Add-C 'Audit' 'Audit log' 'OK' 'On' '' '' 10 } else { Add-C 'Audit' 'Audit log' 'Problem' 'Off' 'Without it you cannot investigate a hacked account.' 'Microsoft Purview > Audit > Start recording user and admin activity.' 10 }
    } catch { Add-C 'Audit' 'Audit log' 'Skipped' $_.Exception.Message '' '' 0 }
    try {
        $oc = Get-OrganizationConfig
        if ($oc.AuditDisabled) { Add-C 'Audit' 'Mailbox auditing' 'Problem' 'Off for the whole organization' 'Mailbox actions are not recorded.' 'Set-OrganizationConfig -AuditDisabled $false' 5 } else { Add-C 'Audit' 'Mailbox auditing' 'OK' 'On' '' '' 5 }
        if ($oc.OAuth2ClientProfileEnabled -eq $false) { Add-C 'Email' 'Modern sign-in for Outlook (modern authentication)' 'Problem' 'Off' 'Outlook uses the old sign-in that cannot do MFA.' 'Set-OrganizationConfig -OAuth2ClientProfileEnabled $true' 5 }
        else { Add-C 'Email' 'Modern sign-in for Outlook (modern authentication)' 'OK' 'On' '' '' 5 }
        $script:HS.Lockbox = [bool]$oc.CustomerLockBoxEnabled
    } catch { }
    try {
        $tc = Get-TransportConfig
        if ($tc.SmtpClientAuthenticationDisabled) { Add-C 'Email' 'SMTP AUTH for the whole organization' 'OK' 'Off (turn on only for mailboxes that need it)' '' '' 3 }
        else { Add-C 'Email' 'SMTP AUTH for the whole organization' 'Warning' 'On' 'SMTP AUTH is an old way to send mail with a password only. Attackers use it to send spam.' 'Set-TransportConfig -SmtpClientAuthenticationDisabled $true, then turn it on only for printers or apps that need it.' 3 }
    } catch { }
    try {
        $pol = @(Get-HostedOutboundSpamFilterPolicy)
        $on = @($pol | Where-Object { "$($_.AutoForwardingMode)" -eq 'On' })
        if ($on.Count) { Add-C 'Email' 'Automatic forwarding to outside addresses' 'Warning' "Allowed by: $(Join-Short ($on | ForEach-Object { $_.Name }))" 'Attackers forward mail out of hacked mailboxes.' 'Defender > Policies > Anti-spam > Outbound policy: Automatic forwarding = Off (allow only the mailboxes that need it).' 8 }
        else { Add-C 'Email' 'Automatic forwarding to outside addresses' 'OK' 'Blocked (Off or Automatic)' '' '' 8 }
    } catch { }
    Write-Wait 'reading every mailbox'
    $mbx = @(Get-EXOMailbox -ResultSize Unlimited -Properties ForwardingSmtpAddress, ForwardingAddress, DeliverToMailboxAndForward, RecipientTypeDetails, LitigationHoldEnabled, ArchiveStatus, WhenCreated, ProhibitSendQuota, ExternalDirectoryObjectId -ErrorAction Stop)
    $byType = $mbx | Group-Object RecipientTypeDetails
    Set-Glance 'Mailboxes' ((@($byType | Sort-Object Count -Descending | ForEach-Object { "$($_.Count) $($_.Name -replace 'Mailbox$', '')" })) -join ', ')
    $ext = @($mbx | Where-Object { $_.ForwardingSmtpAddress } | Where-Object { $a = ("$($_.ForwardingSmtpAddress)" -replace '^smtp:', ''); -not ($domains -contains $a.Split('@')[-1].ToLower()) })
    if ($ext.Count) { Add-C 'Email' 'Mailboxes forwarding outside' 'Warning' "$($ext.Count) mailboxes" 'Check each one is expected. A hacked mailbox often forwards everything out.' 'Remove unknown forwarding. Check-CompromisedAccount checks one mailbox in depth.' 8
        $script:Details['Mailboxes forwarding outside'] = @($ext | ForEach-Object { [pscustomobject][ordered]@{ Mailbox = "$($_.UserPrincipalName)"; ForwardsTo = ("$($_.ForwardingSmtpAddress)" -replace '^smtp:', ''); KeepsCopy = [bool]$_.DeliverToMailboxAndForward } }) }
    else { Add-C 'Email' 'Mailboxes forwarding outside' 'OK' 'None' '' '' 8 }
    $shared = @($mbx | Where-Object { "$($_.RecipientTypeDetails)" -eq 'SharedMailbox' })
    $openShared = @($shared | Where-Object { $id = "$($_.ExternalDirectoryObjectId)"; $id -and $script:HS.UserById.ContainsKey($id) -and $script:HS.UserById[$id].accountEnabled })
    if ($openShared.Count) { Add-C 'Email' 'Shared mailboxes that allow sign-in' 'Warning' "$($openShared.Count): $(Join-Short ($openShared | ForEach-Object { $_.UserPrincipalName }))" 'Nobody should sign in to a shared mailbox directly.' 'Block sign-in for these accounts (people still open them through their own account).' 3 }
    elseif ($shared.Count) { Add-C 'Email' 'Shared mailboxes that allow sign-in' 'OK' "None of $($shared.Count)" '' '' 3 }
    $rows = @{}
    foreach ($x in $mbx) {
        $rows["$($x.UserPrincipalName)"] = [pscustomobject][ordered]@{ Name = "$($x.DisplayName)"; Email = "$($x.PrimarySmtpAddress)"; Type = ("$($x.RecipientTypeDetails)" -replace 'Mailbox$', ''); Forwarding = ("$($x.ForwardingSmtpAddress)" -replace '^smtp:', ''); KeepsCopy = [bool]$x.DeliverToMailboxAndForward
            Archive = "$($x.ArchiveStatus)"; LitigationHold = [bool]$x.LitigationHoldEnabled; Created = (Format-TKDate $x.WhenCreated); SizeGB = ''; Items = ''; QuotaUsed = '' }
    }
    if ($script:HS.DeepScan) {
        $scan = @($mbx | Where-Object { "$($_.RecipientTypeDetails)" -in @('UserMailbox', 'SharedMailbox') })
        $full = New-Object System.Collections.ArrayList; $fwRules = New-Object System.Collections.ArrayList; $i = 0
        foreach ($x in $scan) {
            $i++; Write-Progress -Activity 'Deep mailbox scan' -Status "$i of $($scan.Count): $($x.UserPrincipalName)" -PercentComplete ([int](100 * $i / [Math]::Max(1, $scan.Count)))
            $row = $rows["$($x.UserPrincipalName)"]
            try {
                $st = Get-EXOMailboxStatistics -Identity "$($x.ExternalDirectoryObjectId)" -ErrorAction Stop
                $b = Get-TKBytes $st.TotalItemSize; $q = Get-TKBytes $x.ProhibitSendQuota
                if ($null -ne $b) { $row.SizeGB = [math]::Round($b / 1GB, 2) }
                $row.Items = [int]$st.ItemCount
                if ($null -ne $b -and $q) { $row.QuotaUsed = "$([math]::Round(100 * $b / $q))%"; if ($b / $q -ge 0.9) { [void]$full.Add($row) } }
            } catch { Add-TKLog 'error' "Size of $($x.UserPrincipalName): $($_.Exception.Message)" }
            try {
                foreach ($r in @(Get-InboxRule -Mailbox "$($x.ExternalDirectoryObjectId)" -ErrorAction Stop -WarningAction SilentlyContinue)) {
                    if (-not $r.Enabled) { continue }
                    $targets = @(@($r.ForwardTo) + @($r.ForwardAsAttachmentTo) + @($r.RedirectTo) | Where-Object { $_ })
                    $addr = @($targets | ForEach-Object { [regex]::Matches("$_", 'SMTP:([^\]\s"]+)') | ForEach-Object { $_.Groups[1].Value.ToLower() } })
                    $out = @($addr | Where-Object { -not ($domains -contains $_.Split('@')[-1]) })
                    if ($out.Count) { [void]$fwRules.Add([pscustomobject][ordered]@{ Mailbox = "$($x.UserPrincipalName)"; Rule = "$($r.Name)"; SendsTo = ($out -join ', ') }) }
                }
            } catch { Add-TKLog 'error' "Inbox rules of $($x.UserPrincipalName): $($_.Exception.Message)" }
        }
        Write-Progress -Activity 'Deep mailbox scan' -Completed
        if ($fwRules.Count) { Add-C 'Email' 'Inbox rules that send mail outside' 'Problem' "$($fwRules.Count) rules in $(@($fwRules | Select-Object -ExpandProperty Mailbox -Unique).Count) mailboxes" 'Hidden inbox rules that forward mail are the most common sign of a hacked mailbox.' 'Check each rule with the user. Remove unknown ones and run Check-CompromisedAccount.' 8; $script:Details['Inbox rules sending mail outside'] = $fwRules }
        else { Add-C 'Email' 'Inbox rules that send mail outside' 'OK' "None in $($scan.Count) mailboxes" '' '' 8 }
        if ($full.Count) { Add-C 'Email' 'Mailboxes almost full (90% or more)' 'Warning' "$($full.Count) mailboxes" 'When a mailbox is full, the user cannot send mail and soon cannot receive it.' 'Turn on the archive, or clean up large items. Get-MailboxSize has the details.' 2; $script:Details['Mailboxes almost full'] = $full }
        else { Add-C 'Email' 'Mailboxes almost full (90% or more)' 'OK' 'None' '' '' 2 }
    } else { Add-C 'Email' 'Inbox rules and mailbox sizes' 'Info' 'Not checked (deep scan was not chosen)' '' 'Run again and type Y for the deep scan.' 0 }
    $script:Details['Mailboxes'] = @($rows.Values | Sort-Object Type, Name)
    try {
        $tr = @(Get-TransportRule)
        $script:Details['Mail flow rules'] = @($tr | ForEach-Object { [pscustomobject][ordered]@{ Rule = "$($_.Name)"; State = "$($_.State)"; Mode = "$($_.Mode)"; Priority = [int]$_.Priority; SkipsSpamFilter = ("$($_.SetSCL)" -eq '-1'); Description = ("$($_.Description)" -replace '\s+', ' ') } })
        $skip = @($tr | Where-Object { "$($_.SetSCL)" -eq '-1' -and "$($_.State)" -eq 'Enabled' })
        if ($skip.Count) { Add-C 'Email' 'Mail flow rules that skip spam filtering' 'Warning' (Join-Short ($skip | ForEach-Object { $_.Name })) 'Mail that matches these rules is never checked for spam or phishing.' 'Limit the rule to exact sending servers, or use the allow list in Defender instead.' 3 }
        Add-C 'Email' 'Mail flow rules' 'Info' "$($tr.Count) rules ($(@($tr | Where-Object { "$($_.State)" -eq 'Enabled' }).Count) on)" '' '' 0
    } catch { }
    try {
        $con = @()
        $con += @(Get-InboundConnector | ForEach-Object { [pscustomobject][ordered]@{ Direction = 'Inbound'; Name = "$($_.Name)"; Enabled = [bool]$_.Enabled; Type = "$($_.ConnectorType)"; Details = (Format-TKValue $_.SenderDomains) } })
        $con += @(Get-OutboundConnector | ForEach-Object { [pscustomobject][ordered]@{ Direction = 'Outbound'; Name = "$($_.Name)"; Enabled = [bool]$_.Enabled; Type = "$($_.ConnectorType)"; Details = (Format-TKValue $_.SmartHosts) } })
        if ($con.Count) { $script:Details['Connectors'] = $con; Add-C 'Email' 'Mail connectors' 'Info' "$($con.Count) connectors: $(Join-Short ($con | ForEach-Object { "$($_.Direction) $($_.Name)" }))" 'Connectors change how mail enters or leaves. Wrong ones cause mail loss.' '' 0 }
    } catch { }
    if (Get-Command Get-SafeLinksPolicy -ErrorAction SilentlyContinue) {
        try { $sl = @(Get-SafeLinksPolicy); $sa = @(Get-SafeAttachmentPolicy); Add-C 'Email' 'Defender for Office 365' 'Info' "Safe Links policies: $($sl.Count), Safe Attachments policies: $($sa.Count)" 'Safe Links and Safe Attachments check links and files in mail.' '' 0 } catch { }
    } else { Add-C 'Email' 'Defender for Office 365' 'Info' 'Not in this tenant' 'Business Premium or Defender for Office 365 adds checks for links and attachments.' '' 0 }
}

# ---------- 11. domains: DKIM, SPF, DMARC, MX ----------
function Test-Domains {
    $domains = @($script:HS.AcceptedDomains)
    if (-not $domains.Count) { $domains = @(@($script:Details['Domains in Entra']) | Where-Object { $_.Verified } | ForEach-Object { $_.Domain.ToLower() }) }
    $dk = @{}; try { foreach ($x in @(Get-DkimSigningConfig)) { $dk["$($x.Domain)".ToLower()] = [bool]$x.Enabled } } catch { }
    $custom = @($domains | Where-Object { $_ -notmatch '\.onmicrosoft\.com$' })
    $canDns = [bool](Get-Command Resolve-DnsName -ErrorAction SilentlyContinue)
    $dRows = New-Object System.Collections.ArrayList
    foreach ($dom in $custom) {
        Write-Wait "checking DNS for $dom"
        $spf = 'Unknown'; $dmarc = 'Unknown'; $mx = 'Unknown'; $auto = 'Unknown'; $spfTxt = ''; $dmTxt = ''; $mxTxt = ''
        if ($canDns) {
            try { $t = @(Resolve-DnsName -Name $dom -Type TXT -DnsOnly -ErrorAction Stop | Where-Object { "$($_.Type)" -eq 'TXT' } | ForEach-Object { ($_.Strings -join '') } | Where-Object { $_ -match '^v=spf1' })
                  $spfTxt = $t -join ' | '
                  $spf = $(if (-not $t.Count) { 'Missing' } elseif ($t.Count -gt 1) { 'More than one' } elseif ($t[0] -match 'spf\.protection\.outlook\.com') { 'OK' } else { 'No Microsoft 365' }) } catch { $spf = 'Missing' }
            try { $t = @(Resolve-DnsName -Name "_dmarc.$dom" -Type TXT -DnsOnly -ErrorAction Stop | Where-Object { "$($_.Type)" -eq 'TXT' } | ForEach-Object { ($_.Strings -join '') } | Where-Object { $_ -match '^v=DMARC1' })
                  $dmTxt = $t -join ' | '
                  $dmarc = $(if (-not $t.Count) { 'Missing' } elseif ($t[0] -match 'p=(quarantine|reject)') { 'OK' } else { 'p=none' }) } catch { $dmarc = 'Missing' }
            try { $t = @(Resolve-DnsName -Name $dom -Type MX -DnsOnly -ErrorAction Stop | Where-Object { "$($_.Type)" -eq 'MX' } | Sort-Object Preference | ForEach-Object { "$($_.NameExchange)".ToLower() })
                  $mxTxt = $t -join ', '
                  $mx = $(if (-not $t.Count) { 'Missing' } elseif ($t[0] -match 'mail\.protection\.outlook\.com|mx\.microsoft') { 'Microsoft 365' } else { 'Another service' }) } catch { $mx = 'Missing' }
            try { $t = @(Resolve-DnsName -Name "autodiscover.$dom" -Type CNAME -DnsOnly -ErrorAction Stop | Where-Object { "$($_.Type)" -eq 'CNAME' } | ForEach-Object { "$($_.NameHost)".ToLower() })
                  $auto = $(if ($t -match 'autodiscover\.outlook\.com') { 'OK' } elseif ($t.Count) { 'Points elsewhere' } else { 'Missing' }) } catch { $auto = 'Missing' }
        }
        $dkim = 'Off'; if ($dk.ContainsKey($dom) -and $dk[$dom]) { $dkim = 'On' }
        [void]$dRows.Add([pscustomobject][ordered]@{ Domain = $dom; MX = $mx; SPF = $spf; DKIM = $dkim; DMARC = $dmarc; Autodiscover = $auto; MXRecords = $mxTxt; SPFRecord = $spfTxt; DMARCRecord = $dmTxt })
    }
    $script:Details['Domains and DNS'] = $dRows
    if (-not $custom.Count) { Add-C 'Domains' 'Custom domains' 'Info' 'Only the onmicrosoft.com domain is used' '' '' 0; return }
    if (-not $canDns) { Write-Info 'DNS checks need Windows (Resolve-DnsName). Only DKIM was checked.' }
    $dkOff = @($dRows | Where-Object { $_.DKIM -ne 'On' })
    $spfBad = @($dRows | Where-Object { $_.SPF -notin @('OK', 'Unknown') })
    $dmBad = @($dRows | Where-Object { $_.DMARC -notin @('OK', 'Unknown') })
    $mxOther = @($dRows | Where-Object { $_.MX -in @('Another service', 'Missing') })
    $autoBad = @($dRows | Where-Object { $_.Autodiscover -in @('Missing', 'Points elsewhere') })
    if ($dkOff.Count) { Add-C 'Domains' 'DKIM' 'Warning' "Off for: $(Join-Short ($dkOff | ForEach-Object { $_.Domain }))" 'Unsigned mail is more likely to land in junk and is easier to fake.' 'Defender > Email authentication settings > DKIM: add the 2 CNAME records, then turn it on.' 5 } else { Add-C 'Domains' 'DKIM' 'OK' 'On for all custom domains' '' '' 5 }
    if ($spfBad.Count) { Add-C 'Domains' 'SPF' 'Warning' (Join-Short ($spfBad | ForEach-Object { "$($_.Domain): $($_.SPF)" })) 'Without a correct SPF record, mail can fail or be faked.' 'One TXT record: v=spf1 include:spf.protection.outlook.com -all (add other senders if needed). Check-DomainDNS shows the fix.' 4 } elseif ($canDns) { Add-C 'Domains' 'SPF' 'OK' 'Correct for all custom domains' '' '' 4 }
    if ($dmBad.Count) { Add-C 'Domains' 'DMARC' 'Warning' (Join-Short ($dmBad | ForEach-Object { "$($_.Domain): $($_.DMARC)" })) 'Without DMARC enforcement, anyone can send mail that looks like it comes from you.' 'Start with p=none, then move to quarantine, then reject. Check-DomainDNS shows the record.' 4 } elseif ($canDns) { Add-C 'Domains' 'DMARC' 'OK' 'Enforced for all custom domains' '' '' 4 }
    if ($mxOther.Count) { Add-C 'Domains' 'MX record (where mail arrives)' 'Info' (Join-Short ($mxOther | ForEach-Object { "$($_.Domain): $($_.MX)" })) 'Mail for these domains does not go straight to Microsoft 365. This is fine if a mail filter is used on purpose.' 'If it is not on purpose, point MX to the value in admin center > Settings > Domains.' 0 }
    if ($autoBad.Count) { Add-C 'Domains' 'Autodiscover record' 'Warning' (Join-Short ($autoBad | ForEach-Object { "$($_.Domain): $($_.Autodiscover)" })) 'Outlook and phones use it to find the mailbox. Without it, setup asks for server details.' 'CNAME autodiscover -> autodiscover.outlook.com' 1 }
}

# ---------- 12. Secure Score and service health ----------
function Test-SecureScore {
    $s = @((Invoke-G '/v1.0/security/secureScores?$top=1').value)[0]
    if (-not $s) { throw 'No Secure Score yet.' }
    $pct = $(if ($s.maxScore) { [math]::Round(100 * $s.currentScore / $s.maxScore) } else { 0 })
    $avg = @($s.averageComparativeScores | Where-Object { "$($_.basis)" -eq 'AllTenants' } | Select-Object -First 1)
    $cmp = ''; if ($avg.Count -and $s.maxScore) { $cmp = " (average of all tenants: $([math]::Round(100 * $avg[0].averageScore / $s.maxScore))%)" }
    Set-Glance 'Microsoft Secure Score' "$pct% ($([math]::Round($s.currentScore, 1)) of $($s.maxScore))"
    Add-C 'Secure Score' 'Microsoft Secure Score' 'Info' "$pct%$cmp" 'Microsoft own score for this tenant. The full list of actions is in Defender > Secure Score.' '' 0
}
function Test-ServiceHealth {
    $iss = @()
    try { $iss = @(Get-GAll "/v1.0/admin/serviceAnnouncement/issues?`$filter=isResolved eq false" -Max 500) }
    catch { $iss = @(Get-GAll '/v1.0/admin/serviceAnnouncement/issues' -Max 1000 | Where-Object { -not $_.isResolved }) }
    $script:Details['Open Microsoft service issues'] = @($iss | Sort-Object startDateTime -Descending | ForEach-Object { [pscustomobject][ordered]@{ Id = "$($_.id)"; Service = "$($_.service)"; Kind = "$($_.classification)"; Title = "$($_.title)"; Status = "$($_.status)"; Started = (Format-TKDate $_.startDateTime) } })
    $inc = @($iss | Where-Object { "$($_.classification)" -eq 'incident' })
    Set-Glance 'Open Microsoft service issues' "$($iss.Count) ($($inc.Count) incidents)"
    Add-C 'Service health' 'Open Microsoft service issues' 'Info' "$($iss.Count) open ($($inc.Count) incidents, $($iss.Count - $inc.Count) advisories)" 'Before you troubleshoot a customer problem, check it is not a Microsoft issue.' '' 0
}

# ---------- report ----------
function Save-HealthReport { param([string]$StoppedBecause = '')
    if ($script:Saved) { return }
    $script:Saved = $true
    Write-Step 'Saving the reports'
    Write-Wait 'making Word, Excel, web page and JSON files'
    if (-not $script:TK.Folder) { New-TKFolder | Out-Null }
    $C = @($script:Checks)
    $lost = 0; foreach ($x in $C) { if ($x.Status -eq 'Problem') { $lost += $x.Weight } elseif ($x.Status -eq 'Warning') { $lost += [math]::Ceiling($x.Weight / 2) } }
    $max = ($C | Where-Object { $_.Status -in @('OK', 'Warning', 'Problem') } | Measure-Object Weight -Sum).Sum
    if (-not $max) { $max = 1 }
    $score = [math]::Max(0, [math]::Round(100 * ($max - $lost) / $max))
    $grade = $(if ($score -ge 90) { 'A' } elseif ($score -ge 80) { 'B' } elseif ($score -ge 70) { 'C' } elseif ($score -ge 55) { 'D' } else { 'F' })
    $nP = @($C | Where-Object { $_.Status -eq 'Problem' }).Count; $nW = @($C | Where-Object { $_.Status -eq 'Warning' }).Count; $nO = @($C | Where-Object { $_.Status -eq 'OK' }).Count
    $nI = @($C | Where-Object { $_.Status -eq 'Info' }).Count; $nS = @($C | Where-Object { $_.Status -eq 'Skipped' }).Count
    $summary = "Tenant: $($script:TK.TenantName)`nScore: $score / 100 (grade $grade)`nProblems: $nP   Warnings: $nW   OK: $nO   Info: $nI   Skipped: $nS"
    if ($StoppedBecause) { $summary += "`nNOT COMPLETE - the script stopped early: $StoppedBecause" }
    $rank = @{ Problem = 0; Warning = 1; Info = 2; Skipped = 3; OK = 4 }
    $sorted = @($C | Sort-Object { $rank["$($_.Status)"] }, { -$_.Weight })
    $k = 0
    $todo = @($sorted | Where-Object { $_.Status -in @('Problem', 'Warning') -and $_.Fix } | ForEach-Object { $k++; [pscustomobject][ordered]@{ '#' = $k; Status = $_.Status; Area = $_.Area; Check = $_.Check; Found = $_.Found; 'What to do' = $_.Fix } })
    Add-TKLog 'report' "Score $score ($grade). Problems $nP, warnings $nW, OK $nO"
    $fpSeq = $script:TK.Log.Count; $fpHash = $script:TKPrev
    $glance = @($script:Glance.Keys | ForEach-Object { [pscustomobject][ordered]@{ Item = $_; Value = $script:Glance[$_] } })
    # ----- Word -----
    $blocks = New-Object System.Collections.ArrayList
    [void]$blocks.Add(@{ T = 'h1'; X = 'Microsoft 365 tenant health check' })
    [void]$blocks.Add(@{ T = 'p'; X = "Tenant: $($script:TK.TenantName)   |   Checked by: $($script:TK.AdminName) ($($script:TK.Admin))   |   $(Get-Date -Format 'dd MMM yyyy HH:mm')" })
    if ($script:HS.Note) { [void]$blocks.Add(@{ T = 'p'; X = "Case / note: $($script:HS.Note)" }) }
    [void]$blocks.Add(@{ T = $(if ($score -ge 80) { 'good' } elseif ($score -ge 55) { 'warn' } else { 'bad' }); X = "Score: $score / 100 (grade $grade)" })
    [void]$blocks.Add(@{ T = 'p'; X = "Problems: $nP    Warnings: $nW    OK: $nO    Info: $nI    Skipped: $nS" })
    if ($StoppedBecause) { [void]$blocks.Add(@{ T = 'bad'; X = "This report is not complete. The script stopped early: $StoppedBecause" }) }
    [void]$blocks.Add(@{ T = 'small'; X = 'The score counts only checks marked OK, Warning or Problem. A Problem loses all its points, a Warning loses half. Info and Skipped do not change the score.' })
    [void]$blocks.Add(@{ T = 'h2'; X = 'Tenant at a glance' })
    [void]$blocks.Add(@{ T = 'table'; O = $glance; S = 18 })
    [void]$blocks.Add(@{ T = 'h2'; X = 'To-do list (most important first)' })
    [void]$blocks.Add(@{ T = 'table'; O = $todo; H = @('#', 'Check', 'Found', 'What to do'); S = 17 })
    [void]$blocks.Add(@{ T = 'pb' })
    [void]$blocks.Add(@{ T = 'h2'; X = 'All checks by area' })
    foreach ($area in @($C | Select-Object -ExpandProperty Area -Unique)) {
        [void]$blocks.Add(@{ T = 'h3'; X = $area })
        [void]$blocks.Add(@{ T = 'table'; O = @($sorted | Where-Object { $_.Area -eq $area }); H = @('Status', 'Check', 'Found', 'Why it matters'); S = 17 })
    }
    [void]$blocks.Add(@{ T = 'pb' })
    [void]$blocks.Add(@{ T = 'h2'; X = 'Details' })
    foreach ($dk in @($script:Details.Keys)) {
        $rows = @($script:Details[$dk] | Where-Object { $null -ne $_ }); if (-not $rows.Count) { continue }
        [void]$blocks.Add(@{ T = 'h3'; X = "$dk ($($rows.Count))" })
        if ($script:WordFullListOnlyInExcel -contains $dk) { [void]$blocks.Add(@{ T = 'small'; X = "The full list of $($rows.Count) rows is in Report.xlsx, sheet: $dk." }); continue }
        $cols = @($rows[0].PSObject.Properties.Name | Select-Object -First 7)
        [void]$blocks.Add(@{ T = 'table'; O = @($rows | Select-Object -First 200); H = $cols; S = 16 })
        if ($rows.Count -gt 200) { [void]$blocks.Add(@{ T = 'small'; X = "Showing 200 of $($rows.Count). The full list is in Report.xlsx." }) }
        elseif (@($rows[0].PSObject.Properties.Name).Count -gt 7) { [void]$blocks.Add(@{ T = 'small'; X = 'More columns are in Report.xlsx.' }) }
    }
    [void]$blocks.Add(@{ T = 'h2'; X = 'About this report' })
    [void]$blocks.Add(@{ T = 'p'; X = 'This check is read-only. Nothing was changed in the tenant.' })
    [void]$blocks.Add(@{ T = 'p'; X = 'Files in this folder: Report.docx (this report), Report.xlsx (every list in full), Report.html and Report.json (the same data), Activity log.json (every step and every answer typed during the run, protected with a SHA-256 chain).' })
    [void]$blocks.Add(@{ T = 'small'; X = "Activity log fingerprint when this report was made: event $fpSeq, SHA-256 $fpHash" })
    New-TKDocx -Path (Join-Path $script:TK.Folder 'Report.docx') -Blocks $blocks.ToArray()
    # ----- Excel -----
    $sheets = [ordered]@{}
    $sheets['Summary'] = @(
        [pscustomobject][ordered]@{ Item = 'Score'; Value = "$score / 100 (grade $grade)" }
        [pscustomobject][ordered]@{ Item = 'Problems / Warnings / OK / Info / Skipped'; Value = "$nP / $nW / $nO / $nI / $nS" }
        [pscustomobject][ordered]@{ Item = 'Checked by'; Value = "$($script:TK.AdminName) ($($script:TK.Admin))" }
        [pscustomobject][ordered]@{ Item = 'Date'; Value = (Get-Date -Format 'yyyy-MM-dd HH:mm') }
        [pscustomobject][ordered]@{ Item = 'Case / note'; Value = "$($script:HS.Note)" }
        [pscustomobject][ordered]@{ Item = 'Complete'; Value = $(if ($StoppedBecause) { "No - stopped early: $StoppedBecause" } else { 'Yes' }) }
    ) + $glance
    $sheets['To-do'] = $todo
    $sheets['All checks'] = @($sorted | Select-Object Status, Area, Check, Found, Why, Fix, Weight)
    foreach ($dk in @($script:Details.Keys)) { $sheets[$dk] = @($script:Details[$dk]) }
    $xlOk = $true
    try { New-TKXlsx -Path (Join-Path $script:TK.Folder 'Report.xlsx') -Sheets $sheets }
    catch {
        $xlOk = $false
        Write-Warn "Excel file could not be made ($($_.Exception.Message)). Saving CSV files instead."
        foreach ($sk in $sheets.Keys) { try { @($sheets[$sk]) | Export-Csv -Path (Join-Path $script:TK.Folder (($sk -replace '[\\/:*?""<>|]', '_') + '.csv')) -NoTypeInformation -Encoding UTF8 } catch { } }
    }
    # ----- web page and JSON -----
    Save-TKOutputs -Title "Tenant health check - $($script:TK.TenantName)" -Summary $summary -Data ([ordered]@{ score = $score; grade = $grade; complete = (-not $StoppedBecause); glance = $script:Glance; checks = $sorted; details = $script:Details })
    Write-Ok ('Reports saved: Word, ' + $(if ($xlOk) { 'Excel' } else { 'CSV' }) + ', web page, JSON')
    $col = 'Green'; if ($score -lt 80) { $col = 'Yellow' }; if ($score -lt 55) { $col = 'Red' }
    Write-Box -Color $col -Title 'Result' -Text $summary
    try { Invoke-Item (Join-Path $script:TK.Folder 'Report.docx') } catch { }
}

function Main {
    Show-Banner 'Full tenant report with a score'
    Initialize-TKEnvironment @('Microsoft.Graph.Authentication', 'ExchangeOnlineManagement')
    Connect-TK -Scopes @('Directory.Read.All', 'Policy.Read.All', 'AuditLog.Read.All', 'UserAuthenticationMethod.Read.All', 'Organization.Read.All', 'RoleManagement.Read.Directory', 'SecurityEvents.Read.All', 'SharePointTenantSettings.Read.All', 'ServiceHealth.Read.All') -Exchange
    Write-Step 'Before we start'
    $script:HS.Note = Read-TK 'Case number or a short note for the report (press Enter to skip)' -AllowEmpty
    Write-Box -Color Blue -Title 'Deep mailbox scan (optional)' -Text 'It reads the size of every mailbox and looks for inbox rules that send mail outside the company. It is slower: about 1 to 2 seconds per mailbox.'
    $script:HS.DeepScan = Read-YesNo 'Do the deep mailbox scan?' 'N'
    $label = $script:HS.Note; if ($label.Length -gt 40) { $label = $label.Substring(0, 40) }
    New-TKFolder $label | Out-Null
    Invoke-Section 'Tenant'                       { Test-Tenant }
    Invoke-Section 'Users and guests'             { Test-Users }
    Invoke-Section 'Admins'                       { Test-Admins }
    Invoke-Section 'MFA and sign-in protection'   { Test-SignIn }
    Invoke-Section 'Apps and guest settings'      { Test-Apps }
    Invoke-Section 'Licenses and subscriptions'   { Test-Licenses }
    Invoke-Section 'Devices'                      { Test-Devices }
    Invoke-Section 'Groups and Teams'             { Test-Groups }
    Invoke-Section 'SharePoint and OneDrive'      { Test-SharePoint }
    Invoke-Section 'Email security'               { Test-Email }
    Invoke-Section 'Domains: DKIM, SPF, DMARC and MX' { Test-Domains }
    Invoke-Section 'Microsoft Secure Score'       { Test-SecureScore }
    Invoke-Section 'Microsoft service health'     { Test-ServiceHealth }
    Save-HealthReport
}
#endregion

try { Main }
catch {
    $msg = $_.Exception.Message
    if ($msg -match 'AADSTS|authentication|sign-in was canceled|User canceled') { $msg = "Sign-in did not finish: $msg" }
    Add-TKLog 'error' "$msg | line $($_.InvocationInfo.ScriptLineNumber)"
    Write-Box -Color Red -Title 'Something went wrong' -Text $msg
    if ($script:Checks.Count -and -not $script:Saved) { try { Save-HealthReport -StoppedBecause $msg } catch { Write-Warn "The partial report could not be saved: $($_.Exception.Message)" } }
}
finally {
    Disconnect-TK
    Save-TKSession
    if ($script:TK.Folder) { Write-Host ''; Write-Host "   Report folder: $($script:TK.Folder)" -ForegroundColor Cyan }
    Write-Host ''
    [void](Read-Host '   Press Enter to close this window')
}
