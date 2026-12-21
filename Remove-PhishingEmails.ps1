<#
  M365 Support Toolkit - Remove phishing emails
  File   : Remove-PhishingEmails.ps1   Version 1.0
  What   : Finds a phishing email in the mailboxes that received it and soft-deletes it with Microsoft Purview search and purge. Preview, typed confirmation and change log.
  Role   : Exchange Administrator + Search And Purge (Microsoft Purview)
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

function Connect-ToolkitExchange {
    Write-Step 'Sign in to Exchange Online'
    Import-Module ExchangeOnlineManagement -ErrorAction Stop
    Write-Inf 'A Microsoft sign-in window will open. Sign in with an admin account.'
    Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop
    try { $ci = Get-ConnectionInformation | Where-Object { $_.State -eq 'Connected' } | Select-Object -First 1; $Script:RunBy = $ci.UserPrincipalName } catch {}
    try { $Script:Tenant = (Get-OrganizationConfig).DisplayName } catch { $Script:Tenant = '' }
    Write-Ok "Welcome! Connected to $($Script:Tenant) as $($Script:RunBy)"
}

function Read-AddressList([string]$Prompt) {
    $raw = Read-Host $Prompt
    return @($raw -split '[,;\s]+' | ForEach-Object { $_.Trim().Trim('"').Trim("'") } | Where-Object { $_ -match '^[^@\s]+@[^@\s]+\.[^@\s]+$' } | Select-Object -Unique)
}
function Read-Number([string]$Prompt, [int]$Default, [int]$Min, [int]$Max) {
    $x = (Read-Host "  $Prompt (Enter = $Default)").Trim()
    if ($x -match '^\d+$') { return [Math]::Max($Min, [Math]::Min($Max, [int]$x)) }
    return $Default
}

$Script:F = New-Object System.Collections.Generic.List[object]
function Add-Finding($Level, $Area, $Check, $Found, $Fix) {
    $Script:F.Add([pscustomobject]@{ Level = $Level; Area = $Area; Check = $Check; Found = "$Found"; Fix = "$Fix" })
    $c = @{ Problem = 'Red'; Warning = 'Yellow'; OK = 'Green'; Info = 'Gray'; Skipped = 'DarkYellow' }[$Level]
    Write-Line ("  [{0}] {1}: {2}" -f $Level, $Check, $Found) $c
}
function Get-SortedFindings { return @($Script:F | Sort-Object @{ Expression = { @{ Problem = 0; Warning = 1; Skipped = 2; Info = 3; OK = 4 }[$_.Level] } }) }
function Get-FindingCounts {
    $pb = @($Script:F | Where-Object { $_.Level -eq 'Problem' }).Count; $wn = @($Script:F | Where-Object { $_.Level -eq 'Warning' }).Count; $ok = @($Script:F | Where-Object { $_.Level -eq 'OK' }).Count
    return [pscustomobject]@{ Problems = $pb; Warnings = $wn; OK = $ok; Text = "Problems: $pb  Warnings: $wn  OK: $ok" }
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

function Complete-Toolkit {
    if ($Script:ReportDir -and (Test-Path -LiteralPath $Script:ReportDir)) {
        Write-Host ''
        Write-Host "  Report folder: $Script:ReportDir" -ForegroundColor Cyan
        $h = Join-Path $Script:ReportDir 'Report.html'
        if (Test-Path -LiteralPath $h) { try { Start-Process -FilePath $h } catch {} }
    }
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


$Script:Tool = @{ Name = 'Remove-PhishingEmails'; Version = '1.0'; Title = 'Remove phishing emails'; Intro = 'Finds a bad email in the mailboxes that received it and removes it (soft delete). Preview and confirmation first.' }

function Main {
    Initialize-Toolkit -Modules @('ExchangeOnlineManagement')
    Connect-ToolkitExchange
    Write-Step 'Sign in to Microsoft Purview (for search and remove)'
    Write-Inf 'Your account needs the "Search And Purge" role (Organization Management in Microsoft Purview has it).'
    Connect-IPPSSession -ErrorAction Stop | Out-Null
    Write-Ok 'Connected to Microsoft Purview'

    Write-Step 'Which email should be removed?'
    $from = @((Read-Host '  Sender email address(es) or domain(s), comma separated') -split '[,;\s]+' | ForEach-Object { $_.Trim().ToLower() } | Where-Object { $_ })
    if (-not $from.Count) { throw 'A sender or domain is needed.' }
    $subject = (Read-Host '  Exact words from the subject (Enter = any subject)').Trim().Replace('"', '')
    $days = Read-Number 'Received in the last how many days? (1-30)' 10 1 30
    $since = (Get-Date).AddDays(-$days)

    Write-Step 'Finding the mailboxes that received it'
    $recips = @()
    foreach ($f in $from) {
        $sa = if ($f -match '@') { $f } else { "*@$f" }
        try {
            $st = (Get-Date).AddDays(-[Math]::Min($days, 10))
            $r = if (Get-Command Get-MessageTraceV2 -ErrorAction SilentlyContinue) { @(Get-MessageTraceV2 -SenderAddress $sa -StartDate $st -EndDate (Get-Date) -ResultSize 5000) } else { @(Get-MessageTrace -SenderAddress $sa -StartDate $st -EndDate (Get-Date) -PageSize 5000) }
            $recips += @($r | Where-Object { "$($_.Status)" -eq 'Delivered' } | ForEach-Object { "$($_.RecipientAddress)".ToLower() })
        } catch { Write-Wrn $_.Exception.Message }
    }
    $recips = @($recips | Select-Object -Unique)
    Write-Inf "Delivered to: $(if ($recips.Count) { $recips -join ', ' } else { 'none found in message trace' })"
    $extra = Read-AddressList '  Add more mailboxes to search (comma separated, Enter = none)'
    $recips = @(($recips + $extra) | Select-Object -Unique)
    if (-not $recips.Count) { Write-Wrn 'No mailboxes to search. Nothing to remove.'; return }

    $fq = (@($from | ForEach-Object { "from:`"$_`"" }) -join ' OR ')
    $query = "($fq) AND received>=$($since.ToString('yyyy-MM-dd'))" + $(if ($subject) { " AND subject:`"$subject`"" } else { '' })
    $name = 'Toolkit-Phish-' + (Get-Date -Format 'yyyyMMdd-HHmmss')
    Write-Step 'Searching the mailboxes'
    Write-Inf "Search: $query"
    New-ComplianceSearch -Name $name -ExchangeLocation $recips -ContentMatchQuery $query -ErrorAction Stop | Out-Null
    Start-ComplianceSearch -Identity $name -ErrorAction Stop
    $t = 0; do { Start-Sleep -Seconds 10; $t += 10; $cs = Get-ComplianceSearch -Identity $name; Write-Inf "Status: $($cs.Status) ($t s)" } while ($cs.Status -ne 'Completed' -and $t -lt 900)
    if ($cs.Status -ne 'Completed') { throw "The search did not finish in 15 minutes. Check it later in Microsoft Purview > Content search: $name" }
    $rows = @(([regex]::Matches("$($cs.SuccessResults)", 'Location:\s*([^,]+),\s*Item count:\s*(\d+)')) | ForEach-Object { [pscustomobject]@{ Mailbox = $_.Groups[1].Value.Trim(); Items = [int]$_.Groups[2].Value } } | Where-Object { $_.Items -gt 0 })
    $total = ($rows | Measure-Object Items -Sum).Sum
    if (-not $total) { Write-Ok 'The email was not found in any mailbox. It may be deleted already.'; Save-ToolkitReport -Title 'Remove phishing emails' -Summary 'Found: 0' -Data ([ordered]@{ Search = [ordered]@{ Name = $name; Query = $query; Mailboxes = ($recips -join ', ') } }); return }

    Write-Step 'Preview - nothing has changed yet'
    $rows | Format-Table -AutoSize | Out-String | Write-Host
    if (@($rows | Where-Object { $_.Items -gt 10 }).Count) { Write-Wrn 'Microsoft removes at most 10 items per mailbox in one run. Run the tool again for the rest, or make the search narrower.' }
    Write-Host '  Removed emails go to the Recoverable Items folder (soft delete). An admin can bring them back for 14 days by default.' -ForegroundColor Yellow
    Save-Backup ([ordered]@{ tool = $Script:Tool.Name; created = (Get-Date).ToString('s'); by = $Script:RunBy; search = $name; query = $query; found = @($rows); note = 'Soft-deleted emails can be restored from Recoverable Items (Outlook: Deleted Items > Recover items deleted from this folder, or an admin restore).' }) | Out-Null
    if (-not (Confirm-Count $total 'email(s)')) { Write-Wrn "Cancelled. Nothing was removed. The search '$name' stays in Microsoft Purview." ; return }

    Write-Step 'Removing'
    New-ComplianceSearchAction -SearchName $name -Purge -PurgeType SoftDelete -Confirm:$false -Force -ErrorAction Stop | Out-Null
    $t = 0; do { Start-Sleep -Seconds 10; $t += 10; $a = Get-ComplianceSearchAction -Identity ($name + '_Purge') -ErrorAction SilentlyContinue; Write-Inf "Status: $($a.Status) ($t s)" } while ($a -and $a.Status -ne 'Completed' -and $t -lt 900)
    $ok = $a -and $a.Status -eq 'Completed'
    foreach ($r in $rows) { Write-ChangeLog $r.Mailbox 'Remove phishing email' $(if ($ok) { 'Done' } else { 'Pending' }) "$($r.Items) item(s), search $name" }
    if ($ok) { Write-Ok "Removed $total email(s)" } else { Write-Wrn "Still running. Check Microsoft Purview > Content search > $name > Actions." }
    Write-Step 'Saving the report'
    $res = @($rows | ForEach-Object { [pscustomobject]@{ Mailbox = $_.Mailbox; Items = $_.Items; Result = $(if ($ok) { 'Done' } else { 'Pending' }) } })
    Save-ToolkitReport -Title 'Remove phishing emails' -Summary "Mailboxes: $($rows.Count)  Emails removed: $(if ($ok) { $total } else { 0 })  Status: $(if ($ok) { 'Done' } else { 'Pending' })" -Data ([ordered]@{ Results = $res; Search = [ordered]@{ Name = $name; Query = $query; Mailboxes = ($recips -join ', ') }; NextSteps = 'Run the Hacked account check on every user who received the email. Make sure the sender, domain and IP are blocked (Phishing email investigation tool shows this).' }) -Tables @{ Results = $res }
}

#region ===== Run =====
try { Main }
catch { Write-Host ''; Write-Bad ('Error: ' + $_.Exception.Message); Add-ToolkitLog ("$($_.ScriptStackTrace)") }
finally { Complete-Toolkit }
#endregion
