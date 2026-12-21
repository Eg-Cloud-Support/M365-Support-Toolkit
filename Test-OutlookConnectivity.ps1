<#
  M365 Support Toolkit - Outlook connection check
  File   : Test-OutlookConnectivity.ps1   Version 1.0
  What   : Run on the PC that has the problem. Checks network, clock, Autodiscover, Office version, registry settings, saved passwords and the work-account status. Read-only, no admin sign-in.
  Role   : None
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


$Script:Tool = @{ Name = 'Test-OutlookConnectivity'; Version = '1.0'; Title = 'Outlook connection check'; Intro = 'Run this on the PC that has the problem. No admin sign-in is needed, and nothing is changed.' }

function Get-RegValues([string]$Path) {
    $o = @{}
    try { $k = Get-ItemProperty -LiteralPath $Path -ErrorAction Stop; foreach ($p in $k.PSObject.Properties) { if ($p.Name -notlike 'PS*') { $o[$p.Name] = $p.Value } } } catch {}
    return $o
}
function Test-Port([string]$HostName, [int]$Port = 443) {
    $c = New-Object System.Net.Sockets.TcpClient
    try { $t = $c.BeginConnect($HostName, $Port, $null, $null); $ok = $t.AsyncWaitHandle.WaitOne(4000) -and $c.Connected; return $ok } catch { return $false } finally { $c.Close() }
}

function Main {
    Initialize-Toolkit
    $Script:RunBy = "$env:USERDOMAIN\$env:USERNAME on $env:COMPUTERNAME"
    Write-Step 'Which email address has the problem?'
    $email = ''
    while ($email -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { $email = (Read-Host '  Email address').Trim() }
    $dom = $email.Split('@')[1].ToLower()
    $F = New-Object System.Collections.Generic.List[object]
    function Add-F($Level, $Area, $Check, $Found, $Fix) {
        $F.Add([pscustomobject]@{ Level = $Level; Area = $Area; Check = $Check; Found = "$Found"; Fix = "$Fix" })
        $c = @{ Problem = 'Red'; Warning = 'Yellow'; OK = 'Green'; Info = 'Gray'; Skipped = 'DarkYellow' }[$Level]
        Write-Line ("  [{0}] {1}: {2}" -f $Level, $Check, $Found) $c
    }
    $details = [ordered]@{ Email = $email; Computer = $env:COMPUTERNAME; WindowsUser = "$env:USERDOMAIN\$env:USERNAME" }

    Write-Step 'Microsoft 365 account'
    try {
        $realm = Invoke-RestMethod -Uri ('https://login.microsoftonline.com/getuserrealm.srf?login=' + [uri]::EscapeDataString($email) + '&json=1') -UseBasicParsing -TimeoutSec 20
        $Script:Tenant = "$($realm.FederationBrandName)"
        $details.Tenant = $Script:Tenant; $details.SignInType = "$($realm.NameSpaceType)"
        switch ("$($realm.NameSpaceType)") {
            'Managed'   { Add-F 'OK' 'Account' 'Domain is in Microsoft 365' "Yes ($($realm.FederationBrandName))" '' }
            'Federated' { Add-F 'Info' 'Account' 'Sign-in goes to another server (federated)' "$($realm.AuthURL)" 'If the password prompt comes from this server, the problem may be there (for example ADFS).' }
            default     { Add-F 'Problem' 'Account' 'Domain is in Microsoft 365' 'Not found' 'Check the email address spelling. This domain is not known to Microsoft 365.' }
        }
    } catch { Add-F 'Problem' 'Network' 'Reach Microsoft sign-in' "$($_.Exception.Message)" 'This PC cannot reach login.microsoftonline.com. Check the internet, proxy or firewall.' }

    Write-Step 'Network and clock'
    foreach ($h in 'login.microsoftonline.com', 'outlook.office365.com', 'outlook.office.com', 'autodiscover-s.outlook.com') {
        if (Test-Port $h 443) { Add-F 'OK' 'Network' "Connect to $h" 'Port 443 open' '' }
        else { Add-F 'Problem' 'Network' "Connect to $h" 'Blocked or too slow' 'Ask the network team to allow this address on port 443 (HTTPS).' }
    }
    try {
        $req = [Net.HttpWebRequest]::Create('https://login.microsoftonline.com/common/discovery/instance?api-version=1.1')
        $req.Method = 'GET'; $req.Timeout = 15000
        try { $resp = $req.GetResponse() } catch [Net.WebException] { $resp = $_.Exception.Response }
        $srv = [DateTime]::Parse($resp.Headers['Date']).ToUniversalTime(); $resp.Close()
        $diff = [Math]::Round([Math]::Abs(((Get-Date).ToUniversalTime() - $srv).TotalMinutes), 1)
        if ($diff -gt 5) { Add-F 'Problem' 'Clock' 'PC clock' "$diff minutes off" 'Fix the date, time and time zone in Windows Settings > Time & language. A wrong clock breaks sign-in.' }
        else { Add-F 'OK' 'Clock' 'PC clock' "Correct (off by $diff min)" '' }
    } catch { Add-F 'Skipped' 'Clock' 'PC clock' 'Could not compare' '' }
    $inet = Get-RegValues 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Internet Settings'
    if ($inet.ProxyEnable -eq 1 -or $inet.AutoConfigURL) { Add-F 'Info' 'Network' 'Proxy' ("$($inet.ProxyServer) $($inet.AutoConfigURL)").Trim() 'If Outlook cannot connect, check that the proxy allows Microsoft 365 addresses.' }
    else { Add-F 'OK' 'Network' 'Proxy' 'No proxy' '' }

    Write-Step 'Autodiscover (how Outlook finds the mailbox)'
    try {
        $ad = Invoke-RestMethod -Uri ('https://outlook.office365.com/autodiscover/autodiscover.json/v1.0/' + [uri]::EscapeDataString($email) + '?Protocol=Autodiscoverv1') -UseBasicParsing -TimeoutSec 20 -Headers @{ 'User-Agent' = 'M365SupportToolkit' }
        if ("$($ad.Url)" -match 'outlook\.office365\.com') { Add-F 'OK' 'Autodiscover' 'Microsoft 365 answer' "$($ad.Url)" '' }
        else { Add-F 'Warning' 'Autodiscover' 'Microsoft 365 answer' "$($ad.Url)" 'The answer points to another server (maybe an on-premises Exchange). Check where this mailbox lives.' }
    } catch { Add-F 'Problem' 'Autodiscover' 'Microsoft 365 answer' "$($_.Exception.Message)" 'Outlook will not find the mailbox. Check the address is a mailbox in Microsoft 365.' }
    try {
        $cn = Resolve-DnsName -Name "autodiscover.$dom" -Type CNAME -DnsOnly -ErrorAction Stop | Where-Object { $_.Type -eq 'CNAME' } | Select-Object -First 1
        if ($cn -and "$($cn.NameHost)" -match '^autodiscover\.outlook\.com\.?$') { Add-F 'OK' 'Autodiscover' "DNS autodiscover.$dom" "$($cn.NameHost)" '' }
        elseif ($cn) { Add-F 'Warning' 'Autodiscover' "DNS autodiscover.$dom" "$($cn.NameHost)" 'For Microsoft 365 it should be a CNAME to autodiscover.outlook.com (unless you have hybrid Exchange).' }
        else { Add-F 'Warning' 'Autodiscover' "DNS autodiscover.$dom" 'No CNAME record' 'Add a CNAME: autodiscover -> autodiscover.outlook.com' }
    } catch { Add-F 'Warning' 'Autodiscover' "DNS autodiscover.$dom" 'No record' 'Add a CNAME: autodiscover -> autodiscover.outlook.com' }

    Write-Step 'Outlook and Office on this PC'
    $c2r = Get-RegValues 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration'
    if ($c2r.VersionToReport) {
        $cdn = "$($c2r.UpdateChannel) $($c2r.CDNBaseUrl)"
        $channel = switch -Regex ($cdn) { '492350f6-3a01-4f97-b9c0-c7c6ddf67d60' { 'Current Channel'; break } '55336b82-a18d-4dd6-b5f6-9e5095c314a6' { 'Monthly Enterprise Channel'; break } '7ffbc6bf-bc32-4f92-8982-f9dd17fd3114' { 'Semi-Annual Enterprise Channel'; break } '64256afe-f5d9-4f86-8936-8840a6a4f5be' { 'Current Channel (Preview)'; break } 'b8f9b850-328d-4355-9145-c59439a0c4cf' { 'Semi-Annual Enterprise Channel (Preview)'; break } '5440fd1f-7ecb-4221-8110-145efaa6372f' { 'Beta Channel'; break } default { 'Unknown' } }
        $details.Office = "$($c2r.VersionToReport) ($($c2r.Platform))"; $details.OfficeChannel = $channel; $details.OfficeProducts = "$($c2r.ProductReleaseIds)"
        Add-F 'Info' 'Office' 'Office version' "$($c2r.VersionToReport), $channel" 'Keep Office updated: File > Office Account > Update Options > Update Now.'
    } else { Add-F 'Info' 'Office' 'Office version' 'Microsoft 365 Apps (Click-to-Run) not found' 'Older or MSI versions of Outlook may not support modern sign-in.' }
    try { $exe = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE' -ErrorAction Stop).'(default)'; $details.ClassicOutlook = (Get-Item -LiteralPath $exe).VersionInfo.ProductVersion } catch { $details.ClassicOutlook = 'Not installed' }
    try { $newO = Get-AppxPackage -Name 'Microsoft.OutlookForWindows' -ErrorAction Stop; $details.NewOutlook = $(if ($newO) { "$($newO.Version)" } else { 'Not installed' }) } catch { $details.NewOutlook = 'Unknown' }
    if (Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue) { $details.OutlookRunning = 'Yes' } else { $details.OutlookRunning = 'No' }

    $prof = 'HKCU:\Software\Microsoft\Office\16.0\Outlook\Profiles'
    $profiles = @(); try { $profiles = @(Get-ChildItem -LiteralPath $prof -ErrorAction Stop | ForEach-Object { $_.PSChildName }) } catch {}
    $def = (Get-RegValues 'HKCU:\Software\Microsoft\Office\16.0\Outlook').DefaultProfile
    $details.OutlookProfiles = ($profiles -join ', '); $details.DefaultProfile = "$def"
    if (-not $profiles.Count) { Add-F 'Info' 'Outlook' 'Outlook profiles' 'None' 'Outlook (classic) has no profile yet. It will create one at first start.' }
    else { Add-F 'Info' 'Outlook' 'Outlook profiles' ("$($profiles.Count): " + ($profiles -join ', ')) 'If one profile is broken, create a new one: Control Panel > Mail > Show Profiles > Add.' }

    Write-Step 'Settings that cause password prompts'
    $adKeys = @{}
    foreach ($p in 'HKCU:\Software\Microsoft\Office\16.0\Outlook\AutoDiscover', 'HKCU:\Software\Policies\Microsoft\Office\16.0\Outlook\AutoDiscover') { (Get-RegValues $p).GetEnumerator() | ForEach-Object { $adKeys[$_.Key] = $_.Value } }
    if ($adKeys['ExcludeExplicitO365Endpoint'] -eq 1) { Add-F 'Problem' 'Registry' 'ExcludeExplicitO365Endpoint = 1' 'Outlook skips the Microsoft 365 Autodiscover' 'Remove this value from HKCU\Software\Microsoft\Office\16.0\Outlook\AutoDiscover (or the policy).' }
    if ($adKeys['PreferLocalXML'] -eq 1) { Add-F 'Warning' 'Registry' 'PreferLocalXML = 1' 'Outlook uses a local XML file' 'Remove this unless it was set on purpose.' }
    $other = @($adKeys.Keys | Where-Object { $_ -notin 'ExcludeExplicitO365Endpoint', 'PreferLocalXML' -and $adKeys[$_] -eq 1 })
    if ($other.Count) { Add-F 'Info' 'Registry' 'Other Autodiscover settings' ($other -join ', ') 'These change how Outlook finds the mailbox. Remove them if Outlook cannot set up the account.' }
    elseif (-not $adKeys.Count) { Add-F 'OK' 'Registry' 'Autodiscover settings' 'Default' '' }
    $id = Get-RegValues 'HKCU:\Software\Microsoft\Office\16.0\Common\Identity'
    if ($id.ContainsKey('EnableADAL') -and $id.EnableADAL -eq 0) { Add-F 'Problem' 'Registry' 'EnableADAL = 0' 'Modern sign-in is turned off' 'Delete EnableADAL from HKCU\Software\Microsoft\Office\16.0\Common\Identity. Microsoft 365 needs modern sign-in.' }
    if ($id.DisableAADWAM -eq 1) { Add-F 'Warning' 'Registry' 'DisableAADWAM = 1' 'An old workaround is set' 'Remove it unless Microsoft support asked for it. It often causes password prompts.' }
    if ($id.DisableADALatopWAMOverride -eq 1) { Add-F 'Warning' 'Registry' 'DisableADALatopWAMOverride = 1' 'An old workaround is set' 'Remove it unless Microsoft support asked for it.' }
    if (-not ($id.EnableADAL -eq 0 -or $id.DisableAADWAM -eq 1 -or $id.DisableADALatopWAMOverride -eq 1)) { Add-F 'OK' 'Registry' 'Modern sign-in settings' 'Default' '' }

    $creds = @(); try { $creds = @(cmdkey /list 2>$null | Where-Object { $_ -match 'Target:.*MicrosoftOffice1[56]' }) } catch {}
    if ($creds.Count) { Add-F 'Info' 'Passwords' 'Saved Office sign-ins in Credential Manager' "$($creds.Count) saved" 'If Outlook keeps asking: close Outlook, open Control Panel > Credential Manager > Windows Credentials, remove the ones that start with MicrosoftOffice16_Data, then open Outlook again.' }
    else { Add-F 'OK' 'Passwords' 'Saved Office sign-ins in Credential Manager' 'None' '' }

    Write-Step 'Work account on this PC'
    try {
        $ds = (dsregcmd /status) -join "`n"
        $get = { param($n) if ($ds -match ('(?m)^\s*' + $n + '\s*:\s*(\S+)')) { $Matches[1] } else { '' } }
        $aad = & $get 'AzureAdJoined'; $wp = & $get 'WorkplaceJoined'; $prt = & $get 'AzureAdPrt'; $dj = & $get 'DomainJoined'
        $details.EntraJoined = $aad; $details.DomainJoined = $dj; $details.WorkplaceJoined = $wp; $details.SignInToken = $prt
        if ($aad -eq 'YES' -and $prt -ne 'YES') { Add-F 'Warning' 'Device' 'Windows sign-in token (PRT)' 'Missing' 'Sign out of Windows and sign in again while connected to the internet. Then open Outlook.' }
        elseif ($aad -eq 'YES') { Add-F 'OK' 'Device' 'PC joined to Microsoft Entra' 'Yes, sign-in token present' '' }
        else { Add-F 'Info' 'Device' 'PC joined to Microsoft Entra' "Entra: $aad  Domain: $dj  Work account added: $wp" 'Not a problem by itself. On personal PCs Outlook asks for the password once and then remembers it.' }
    } catch { Add-F 'Skipped' 'Device' 'Work account status' 'dsregcmd not available' '' }
    try { $os = Get-CimInstance Win32_OperatingSystem; $details.Windows = "$($os.Caption) $($os.Version)" } catch {}

    $pb = @($F | Where-Object { $_.Level -eq 'Problem' }).Count; $wn = @($F | Where-Object { $_.Level -eq 'Warning' }).Count; $ok = @($F | Where-Object { $_.Level -eq 'OK' }).Count
    $verdict = if ($pb) { 'Problems found on this PC - fix the red items first.' } elseif ($wn) { 'Some warnings - see the list.' } else { 'This PC looks fine. If Outlook still asks for the password, check the account with the Sign-in problem diagnosis.' }
    Write-Step 'Saving the report'
    $rows = @($F | Sort-Object @{ Expression = { @{ Problem = 0; Warning = 1; Skipped = 2; Info = 3; OK = 4 }[$_.Level] } })
    Save-ToolkitReport -Title "Outlook connection check - $email" -Summary "Problems: $pb  Warnings: $wn  OK: $ok`nVerdict: $verdict" -Data ([ordered]@{ Findings = $rows; ThisPC = $details }) -Tables @{ Findings = $rows }
    Write-Host ''
    Write-Host "  Result: $verdict" -ForegroundColor $(if ($pb) { 'Red' } elseif ($wn) { 'Yellow' } else { 'Green' })
}

#region ===== Run =====
try { Main }
catch { Write-Host ''; Write-Bad ('Error: ' + $_.Exception.Message); Add-ToolkitLog ("$($_.ScriptStackTrace)") }
finally { Complete-Toolkit }
#endregion
