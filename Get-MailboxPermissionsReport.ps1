<#
    Get-MailboxPermissionsReport.ps1  -  M365 Support Toolkit
    Read-only. Full Access, Send As and Send on behalf for the mailboxes you choose, blocked accounts that still have access, and forwarding.
    Role: Exchange Administrator (or View-Only Organization Management)
    Report: interactive web page (works offline) + Excel + JSON, saved in Desktop\M365 Toolkit Reports
    How to run: right-click the file > Run with PowerShell
    Designed by Khaled Wefky
#>
$ToolName    = 'Get-MailboxPermissionsReport'
$ToolTitle   = 'Who can access mailboxes'
$ToolVersion = '1.0'
#region ===== M365 Support Toolkit shared helpers v3.1 (the same block is in every new script) =====
$ErrorActionPreference = 'Stop'
$script:TK = [ordered]@{
    Started = Get-Date; Log = New-Object System.Collections.ArrayList
    Folder = $null; Tenant = ''; TenantName = ''; Admin = ''; AdminName = ''; Graph = $false; Exchange = $false
}
function Add-TKLog { param([string]$Kind, [string]$Text)
    [void]$script:TK.Log.Add([pscustomobject]@{ Time = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'); Kind = $Kind; Text = $Text })
}
function Get-TKWidth { try { $w = [Console]::WindowWidth - 6 } catch { $w = 80 }; if ($w -lt 50) { $w = 50 }; if ($w -gt 96) { $w = 96 }; return $w }
# Green = safe, Cyan = please read, Yellow = will change something, Red = problem
function Write-Box { param([string]$Text, [string]$Color = 'Cyan', [string]$Title = '')
    $w = Get-TKWidth
    Write-Host ''
    Write-Host ('+' + ('-' * ($w + 2)) + '+') -ForegroundColor $Color
    if ($Title) { Write-Host ('| ' + $Title.ToUpper().PadRight($w) + ' |') -ForegroundColor $Color }
    foreach ($para in ($Text -split "`n")) {
        $line = ''
        foreach ($word in ($para -split ' ')) {
            if (($line.Length + $word.Length + 1) -gt $w -and $line.Length) { Write-Host ('| ' + $line.PadRight($w) + ' |') -ForegroundColor $Color; $line = $word }
            elseif ($line.Length) { $line = "$line $word" } else { $line = $word }
        }
        Write-Host ('| ' + $line.PadRight($w) + ' |') -ForegroundColor $Color
    }
    Write-Host ('+' + ('-' * ($w + 2)) + '+') -ForegroundColor $Color
    Add-TKLog 'screen' ((@($Title, $Text) | Where-Object { $_ }) -join ': ')
}
function Write-Step { param([string]$Text) Write-Host ''; Write-Host ">> $Text" -ForegroundColor White; Add-TKLog 'step' $Text }
function Write-Wait { param([string]$Text = '') $t = 'Please wait, we are working for you...'; if ($Text) { $t = "$t ($Text)" }; Write-Host "   $t" -ForegroundColor DarkYellow }
function Write-Ok   { param([string]$Text) Write-Host "   [OK] $Text" -ForegroundColor Green; Add-TKLog 'ok' $Text }
function Write-Warn { param([string]$Text) Write-Host "   [!]  $Text" -ForegroundColor Yellow; Add-TKLog 'warning' $Text }
function Write-Bad  { param([string]$Text) Write-Host "   [X]  $Text" -ForegroundColor Red; Add-TKLog 'problem' $Text }
function Write-Info { param([string]$Text) Write-Host "        $Text" -ForegroundColor Gray }
function Read-TK { param([string]$Prompt, [string[]]$Valid = @(), [string]$Default = '')
    while ($true) {
        $p = $Prompt; if ($Default) { $p = "$Prompt [$Default]" }
        $a = Read-Host "   $p"
        if ($null -eq $a) { $a = '' }
        $a = $a.Trim().Trim('"').Trim("'")
        if (-not $a -and $Default) { $a = $Default }
        if (-not $a) { Write-Host '   Please type an answer.' -ForegroundColor Yellow; continue }
        if ($Valid.Count -and -not ($Valid | Where-Object { $_ -ieq $a })) { Write-Host ('   Please type one of: ' + ($Valid -join ', ')) -ForegroundColor Yellow; continue }
        Add-TKLog 'question' $Prompt; Add-TKLog 'answer' $a
        return $a
    }
}
function Read-YesNo { param([string]$Prompt, [string]$Default = 'N') return ((Read-TK "$Prompt (Y/N)" -Valid @('Y', 'N') -Default $Default).ToUpper() -eq 'Y') }
function Read-TKNumber { param([string]$Prompt, [int]$Min, [int]$Max, [int]$Default)
    while ($true) { $a = Read-TK "$Prompt ($Min-$Max)" -Default "$Default"; $n = 0
        if ([int]::TryParse($a, [ref]$n) -and $n -ge $Min -and $n -le $Max) { return $n }
        Write-Host "   Please type a number from $Min to $Max." -ForegroundColor Yellow }
}
function Show-Banner { param([string]$What, [string[]]$Steps)
    Clear-Host
    $w = Get-TKWidth
    Write-Host ('=' * ($w + 4)) -ForegroundColor DarkRed
    Write-Host ("  M365 Support Toolkit  |  $ToolTitle  (v$ToolVersion)") -ForegroundColor White
    Write-Host ("  $What") -ForegroundColor Gray
    Write-Host ('=' * ($w + 4)) -ForegroundColor DarkRed
    Write-Box -Color Green -Title 'Read-only' -Text 'This tool only reads information. It does not change anything in your tenant.'
    if ($Steps) { Write-Host ''; Write-Host '  HOW THIS TOOL WORKS' -ForegroundColor White; $i = 0; foreach ($s in $Steps) { $i++; Write-Host "  $i. $s" -ForegroundColor Gray } }
}
function Initialize-TKEnvironment { param([string[]]$Modules)
    Write-Step 'Preparing PowerShell on this PC'
    if ($PSVersionTable.PSVersion.Major -lt 5 -or ($PSVersionTable.PSVersion.Major -eq 5 -and $PSVersionTable.PSVersion.Minor -lt 1)) { throw 'PowerShell 5.1 or newer is needed.' }
    try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch { }
    try { Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force -ErrorAction Stop } catch { }
    try { if ($PSCommandPath) { Unblock-File -Path $PSCommandPath -ErrorAction SilentlyContinue } } catch { }
    $missing = @($Modules | Where-Object { -not (Get-Module -ListAvailable -Name $_) })
    if ($missing.Count) {
        Write-Box -Color Cyan -Title 'First run on this PC' -Text ('These official modules are needed: ' + ($missing -join ', ') + '. They are installed for your Windows account only. No admin rights on the PC are needed.')
        if (-not (Read-YesNo 'Install them now?' 'Y')) { throw 'The needed modules were not installed. Run the tool again and type Y.' }
        Write-Wait 'installing, this can take a few minutes the first time'
        $nuget = Get-PackageProvider -ListAvailable -Name NuGet -ErrorAction SilentlyContinue | Where-Object { $_.Version -ge [version]'2.8.5.201' }
        if (-not $nuget) { Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Scope CurrentUser -Force | Out-Null }
        try { if ((Get-PSRepository -Name PSGallery).InstallationPolicy -ne 'Trusted') { Set-PSRepository -Name PSGallery -InstallationPolicy Trusted } } catch { }
        foreach ($m in $missing) { Write-Info "Installing $m ..."; Install-Module -Name $m -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop; Write-Ok "$m installed" }
    }
    foreach ($m in $Modules) {
        try { Import-Module $m -ErrorAction Stop -WarningAction SilentlyContinue | Out-Null }
        catch { throw "Could not load $m. Close ALL PowerShell windows and run the tool again. ($($_.Exception.Message))" }
    }
    Write-Ok 'PowerShell is ready'
}
function Invoke-G { param([string]$Uri)
    for ($i = 1; $i -le 4; $i++) {
        try { return Invoke-MgGraphRequest -Method GET -Uri $Uri -OutputType PSObject -ErrorAction Stop }
        catch { if ($i -lt 4 -and ("$($_.Exception.Message)" -match '429|TooManyRequests|503|504')) { Start-Sleep -Seconds (3 * $i); continue }; throw }
    }
}
function Get-GAll { param([string]$Uri)
    $all = New-Object System.Collections.ArrayList; $next = $Uri
    while ($next) { $r = Invoke-G $next; if ($r.value) { foreach ($v in $r.value) { [void]$all.Add($v) } }; $next = $r.'@odata.nextLink' }
    return $all
}
function Connect-TK { param([string[]]$Scopes, [switch]$Exchange)
    Write-Step 'Sign in'
    Write-Info 'A Microsoft sign-in window will open. Use an admin account of the tenant you want to check.'
    if ($Scopes) {
        Connect-MgGraph -Scopes $Scopes -NoWelcome -ContextScope Process -ErrorAction Stop | Out-Null
        $script:TK.Graph = $true
        $me = Invoke-G '/v1.0/me?$select=displayName,userPrincipalName'
        $org = @((Invoke-G '/v1.0/organization?$select=id,displayName').value)[0]
        $script:TK.Tenant = $org.id; $script:TK.TenantName = $org.displayName
        $script:TK.Admin = $me.userPrincipalName; $script:TK.AdminName = $me.displayName
    }
    if ($Exchange) {
        Write-Wait 'connecting to Exchange Online'
        Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop | Out-Null
        $script:TK.Exchange = $true
        try { $ci = Get-ConnectionInformation | Select-Object -First 1; if (-not $script:TK.Admin) { $script:TK.Admin = $ci.UserPrincipalName } } catch { }
        try { $oc = Get-OrganizationConfig; if (-not $script:TK.TenantName) { $script:TK.TenantName = $oc.DisplayName } } catch { }
        if (-not $script:TK.AdminName) { try { $script:TK.AdminName = (Get-User -Identity $script:TK.Admin).DisplayName } catch { } }
    }
    $name = $script:TK.AdminName; if (-not $name) { $name = 'there' }
    Write-Box -Color Green -Title "Welcome, $name" -Text ("You are connected to: " + $script:TK.TenantName + "`nSigned in as: " + $script:TK.Admin)
}
function Disconnect-TK {
    if ($script:TK.Exchange) { try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null } catch { } }
    if ($script:TK.Graph) { try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch { } }
}
function New-TKFolder {
    $root = Join-Path ([Environment]::GetFolderPath('Desktop')) 'M365 Toolkit Reports'
    $f = Join-Path $root ("$ToolName " + (Get-Date -Format 'yyyy-MM-dd HHmm'))
    New-Item -ItemType Directory -Path $f -Force | Out-Null
    $script:TK.Folder = $f
    return $f
}
function ConvertTo-TKDate { param($d) if (-not $d) { return $null }; try { return ([datetime]$d).ToLocalTime() } catch { return $null } }
# Saves: Report.html (interactive, works offline), Report.json, and an Excel file (or CSV files)
function Save-TKOutputs { param([string]$Title, [string]$Summary, $Data)
    $f = $script:TK.Folder; if (-not $f) { $f = New-TKFolder }
    $payload = [ordered]@{ tool = $ToolName; version = $ToolVersion; title = $Title; tenant = $script:TK.TenantName; tenantId = $script:TK.Tenant; runBy = $script:TK.Admin; time = (Get-Date).ToString('s'); summary = $Summary; data = $Data }
    $json = $payload | ConvertTo-Json -Depth 8
    $enc = New-Object Text.UTF8Encoding($false)
    [IO.File]::WriteAllText((Join-Path $f 'Report.json'), $json, $enc)
    $safe = $json -replace '</', '<\/'
    $html = '<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><title>' + [Security.SecurityElement]::Escape($Title) + '</title><style>body{margin:0;background:#f6f7fb;padding:24px}.w{max-width:1150px;margin:0 auto}@media(prefers-color-scheme:dark){body{background:#0b0f19}}' + $script:TKCss + '</style></head><body><div class="w" id="r"></div><script type="application/json" id="tkdata">' + $safe + '</script><script>' + $script:TKJs + 'TKRender(document.getElementById("r"),JSON.parse(document.getElementById("tkdata").textContent));</script></body></html>'
    [IO.File]::WriteAllText((Join-Path $f 'Report.html'), $html, $enc)
    $sheets = @($Data.Keys | Where-Object { $Data[$_] -is [System.Collections.IEnumerable] -and $Data[$_] -isnot [string] })
    $xl = $false
    if (Get-Module -ListAvailable -Name ImportExcel) {
        try {
            Import-Module ImportExcel -ErrorAction Stop
            $p = Join-Path $f 'Report.xlsx'; $i = 0
            foreach ($k in $sheets) { $i++; $rows = @($Data[$k]); if (-not $rows.Count) { $rows = @([pscustomobject]@{ Result = 'Nothing found' }) }
                $n = ($k -replace '[\[\]\:\*\?\/\\]', ' '); if ($n.Length -gt 30) { $n = $n.Substring(0, 30) }
                $rows | Export-Excel -Path $p -WorksheetName $n -TableName ("T$i") -TableStyle Medium2 -AutoSize -FreezeTopRow }
            $xl = $true
        } catch { Write-Warn "The Excel file could not be made ($($_.Exception.Message)). Saving CSV files instead." }
    }
    if (-not $xl) { foreach ($k in $sheets) { @($Data[$k]) | Export-Csv -Path (Join-Path $f (($k -replace '[^A-Za-z0-9]+', '_') + '.csv')) -NoTypeInformation -Encoding UTF8 } }
    Write-Ok 'Report saved (web page, JSON and Excel)'
}
function Save-TKSession {
    try {
        $root = Join-Path ([Environment]::GetFolderPath('Desktop')) 'M365 Toolkit Reports\Session logs'
        if (-not (Test-Path $root)) { New-Item -ItemType Directory -Path $root -Force | Out-Null }
        $log = [ordered]@{ tool = $ToolName; version = $ToolVersion; started = $script:TK.Started.ToString('s'); ended = (Get-Date).ToString('s'); tenant = $script:TK.TenantName; runBy = $script:TK.Admin; computer = $env:COMPUTERNAME; events = $script:TK.Log }
        $j = $log | ConvertTo-Json -Depth 5; $enc = New-Object Text.UTF8Encoding($false)
        [IO.File]::WriteAllText((Join-Path $root ("$ToolName " + $script:TK.Started.ToString('yyyy-MM-dd HHmmss') + '.json')), $j, $enc)
        if ($script:TK.Folder -and (Test-Path $script:TK.Folder)) { [IO.File]::WriteAllText((Join-Path $script:TK.Folder 'Activity log.json'), $j, $enc) }
    } catch { }
}
function Complete-TK { param([string]$Summary, [string]$Color = 'Green')
    Write-Box -Color $Color -Title 'Result' -Text $Summary
    $r = Join-Path $script:TK.Folder 'Report.html'
    if ((Test-Path $r) -and (Read-YesNo 'Open the report now?' 'Y')) { try { Invoke-Item -LiteralPath $r } catch { } }
}
#endregion ===== shared helpers =====

$script:TKCss = @'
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
'@
$script:TKJs = @'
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
'@
function Main {
    Show-Banner 'Who can open, send as, or send on behalf of other mailboxes' @(
        'Prepare PowerShell on this PC (first time only).',
        'Sign in to Exchange Online with an admin account.',
        'Choose the mailboxes: one, several, from a file, or all.',
        'You get a report: every permission, people with access to many mailboxes, blocked accounts and forwarding.')
    Initialize-TKEnvironment @('ExchangeOnlineManagement', 'ImportExcel')
    Connect-TK -Exchange
    Write-Box -Color Cyan -Title 'Which mailboxes?' -Text "1  One: type one email address`n2  Several: type addresses separated by commas`n3  From a file: drag a CSV or TXT file`n4  All user and shared mailboxes"
    $c = Read-TK 'Choose 1-4' -Valid @('1', '2', '3', '4')
    $ids = @()
    switch ($c) {
        '1' { $ids = @(Read-TK 'Email address of the mailbox') }
        '2' { $ids = @((Read-TK 'Email addresses, separated by commas') -split '[,;\s]+' | Where-Object { $_ }) }
        '3' { $p = Read-TK 'Drag the file here and press Enter'
              if (-not (Test-Path -LiteralPath $p)) { throw "File not found: $p" }
              if ($p -like '*.csv') { $rows = @(Import-Csv -LiteralPath $p); if ($rows.Count) { $col = @($rows[0].PSObject.Properties.Name)[0]; $ids = @($rows | ForEach-Object { "$($_.$col)" }) } }
              else { $ids = @(Get-Content -LiteralPath $p) }
              $ids = @($ids | ForEach-Object { $_.Trim() } | Where-Object { $_ -match '@' } | Select-Object -Unique) }
    }
    Write-Step 'Finding the mailboxes'
    Write-Wait
    $props = @('DisplayName', 'PrimarySmtpAddress', 'RecipientTypeDetails', 'GrantSendOnBehalfTo', 'ForwardingSmtpAddress', 'ForwardingAddress', 'DeliverToMailboxAndForward')
    $mbx = @()
    if ($c -eq '4') { $mbx = @(Get-EXOMailbox -ResultSize Unlimited -RecipientTypeDetails UserMailbox, SharedMailbox -Properties $props) }
    else { foreach ($i in $ids) { try { $mbx += Get-EXOMailbox -Identity $i -Properties $props } catch { Write-Bad "Not found: $i" } } }
    if (-not $mbx.Count) { throw 'No mailboxes were found.' }
    Write-Ok "$($mbx.Count) mailbox(es) to check"
    $disabled = @{}
    try { foreach ($u in @(Get-User -ResultSize Unlimited -Filter "AccountDisabled -eq `$true")) { foreach ($k in @($u.UserPrincipalName, $u.WindowsEmailAddress, $u.Name, $u.DisplayName)) { if ("$k") { $disabled["$k".ToLower()] = $true } } } } catch { Write-Warn 'Could not read blocked accounts. That column will be empty.' }
    New-TKFolder | Out-Null
    Write-Step 'Reading the permissions'
    $all = New-Object System.Collections.ArrayList; $fwd = New-Object System.Collections.ArrayList; $n = 0
    foreach ($m in $mbx) {
        $n++; Write-Progress -Activity 'Reading mailbox permissions' -Status "$n of $($mbx.Count): $($m.PrimarySmtpAddress)" -PercentComplete ([int](100 * $n / $mbx.Count))
        $smtp = "$($m.PrimarySmtpAddress)"; $type = "$($m.RecipientTypeDetails)"
        $add = { param($who, $access, $how)
            $bl = $disabled.ContainsKey("$who".ToLower())
            [void]$all.Add([pscustomobject][ordered]@{ 'Mailbox' = $smtp; 'Mailbox type' = $type; 'Who' = "$who"; 'Access' = $access; 'Given as' = $how; 'Who is blocked' = $(if ($bl) { 'Yes' } else { 'No' }); 'Status' = $(if ($bl) { 'Problem' } else { 'OK' }) }) }
        try { foreach ($p in @(Get-EXOMailboxPermission -Identity $smtp | Where-Object { -not $_.IsInherited -and "$($_.User)" -notlike 'NT AUTHORITY\*' -and "$($_.User)" -notmatch '^S-1-5' })) { & $add $p.User ((@($p.AccessRights) -join ', ')) 'Mailbox permission' } } catch { Write-Warn "$smtp : could not read Full Access ($($_.Exception.Message))" }
        try { foreach ($p in @(Get-EXORecipientPermission -Identity $smtp | Where-Object { "$($_.Trustee)" -notlike 'NT AUTHORITY\*' })) { & $add $p.Trustee 'Send As' 'Send As' } } catch { }
        foreach ($s in @($m.GrantSendOnBehalfTo)) { if ($s) { & $add $s 'Send on behalf' 'Send on behalf' } }
        if ($m.ForwardingSmtpAddress -or $m.ForwardingAddress) {
            $to = "$($m.ForwardingSmtpAddress)" -replace '^smtp:', ''; if (-not $to) { $to = "$($m.ForwardingAddress)" }
            [void]$fwd.Add([pscustomobject][ordered]@{ 'Mailbox' = $smtp; 'Forwards to' = $to; 'Keeps a copy' = $(if ($m.DeliverToMailboxAndForward) { 'Yes' } else { 'No' }); 'Status' = $(if ($m.ForwardingSmtpAddress) { 'Warning' } else { 'Info' }) })
        }
    }
    Write-Progress -Activity 'Reading mailbox permissions' -Completed
    $many = @($all | Where-Object { $_.Access -match 'FullAccess' } | Group-Object Who | Where-Object { $_.Count -ge 5 } | Sort-Object Count -Descending | ForEach-Object { [pscustomobject][ordered]@{ 'Who' = $_.Name; 'Mailboxes with Full Access' = $_.Count; 'Status' = 'Warning' } })
    $review = @($all | Where-Object { $_.Status -eq 'Problem' })
    foreach ($r in $review | Select-Object -First 10) { Write-Bad "$($r.Who) is blocked but still has $($r.Access) on $($r.Mailbox)" }
    foreach ($f in $fwd | Where-Object { $_.Status -eq 'Warning' } | Select-Object -First 10) { Write-Warn "$($f.Mailbox) forwards to $($f.'Forwards to')" }
    $summary = "Mailboxes: $($mbx.Count)  Permissions: $($all.Count)  Blocked accounts with access: $($review.Count)  Access to 5+ mailboxes: $($many.Count)  Forwarding: $($fwd.Count)"
    Write-Step 'Saving the report'
    $data = [ordered]@{ 'Blocked accounts with access' = $review; 'People with access to many mailboxes' = $many; 'Forwarding' = @($fwd); 'All permissions' = @($all) }
    Save-TKOutputs -Title "Mailbox permissions - $($script:TK.TenantName)" -Summary $summary -Data $data
    $col = 'Green'; if ($many.Count -or $fwd.Count) { $col = 'Yellow' }; if ($review.Count) { $col = 'Red' }
    Complete-TK -Summary $summary -Color $col
}

try { Main }
catch {
    $msg = $_.Exception.Message
    if ($msg -match 'AADSTS|authentication|canceled|cancelled') { $msg = "Sign-in did not finish: $msg" }
    Write-Box -Color Red -Title 'Something went wrong' -Text $msg
}
finally {
    Disconnect-TK
    Save-TKSession
    if ($script:TK.Folder) { Write-Host ''; Write-Host "   Report folder: $($script:TK.Folder)" -ForegroundColor Cyan }
    Write-Host ''
    [void](Read-Host '   Press Enter to close this window')
}
