/* =====================================================================
   M365 Support Toolkit - toolkit-plus.js  v1.0
   Adds: Report viewer, download guide, Start-Toolkit, "downloaded" marks.
   Add ONE line before </body> in index.html:
     <script src="toolkit-plus.js" defer></script>
   Designed by Khaled Wefky
   ===================================================================== */
(function(){
'use strict';
if (window.__tkPlus) return; window.__tkPlus = true;
var D = document, H = D.documentElement;
var TK_RENDER_CSS = ".tkr{--bg:#f6f7fb;--sf:#fff;--sf2:#f1f3f8;--tx:#0f172a;--mu:#5b6478;--ln:#e4e8ef;--br:#e60000;--ok:#16a34a;--wa:#d97706;--ba:#dc2626;--in:#2563eb;font-family:\"Segoe UI Variable\",\"Segoe UI\",system-ui,Arial,sans-serif;color:var(--tx);line-height:1.55}\n.tkr.dark{--bg:#0b0f19;--sf:#121826;--sf2:#1a2233;--tx:#e6e9f2;--mu:#9aa4ba;--ln:#243049}\n.tkr *{box-sizing:border-box}\n.tkr .hero{position:relative;overflow:hidden;border-radius:20px;padding:26px 28px;color:#fff;background:linear-gradient(135deg,#7f1d1d,#e60000 55%,#ff7a59)}\n.tkr .hero.ok{background:linear-gradient(135deg,#14532d,#16a34a 60%,#4ade80)}\n.tkr .hero.wa{background:linear-gradient(135deg,#78350f,#d97706 60%,#fbbf24)}\n.tkr .hero:after{content:\"\";position:absolute;right:-60px;top:-60px;width:240px;height:240px;border-radius:50%;background:rgba(255,255,255,.12)}\n.tkr .hero small{opacity:.85;font-size:12.5px;letter-spacing:.6px;text-transform:uppercase}\n.tkr .hero h1{margin:6px 0 4px;font-size:clamp(22px,3vw,30px);line-height:1.2}\n.tkr .hero .meta{opacity:.9;font-size:13.5px}\n.tkr .hrow{display:flex;gap:22px;align-items:center;flex-wrap:wrap;position:relative;z-index:1}\n.tkr .ring{width:118px;height:118px;flex:none;position:relative}\n.tkr .ring svg{width:100%;height:100%;transform:rotate(-90deg)}\n.tkr .ring b{position:absolute;inset:0;display:grid;place-items:center;font-size:30px}\n.tkr .ring b span{display:block;font-size:11px;font-weight:600;opacity:.85;margin-top:-30px}\n.tkr .verdict{display:inline-block;margin-top:10px;background:rgba(255,255,255,.18);border:1px solid rgba(255,255,255,.35);padding:5px 12px;border-radius:999px;font-weight:700;font-size:13.5px}\n.tkr .bar{display:flex;gap:8px;flex-wrap:wrap;margin:14px 0 0;position:relative;z-index:1}\n.tkr .bar button,.tkr .tb{border:1px solid rgba(255,255,255,.4);background:rgba(255,255,255,.14);color:#fff;border-radius:10px;padding:7px 13px;font:inherit;font-size:13px;font-weight:600;cursor:pointer}\n.tkr .bar button:hover{background:rgba(255,255,255,.26)}\n.tkr .kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:10px;margin:16px 0}\n.tkr .kpi{background:var(--sf);border:1px solid var(--ln);border-radius:14px;padding:12px 14px}\n.tkr .kpi b{display:block;font-size:22px;font-feature-settings:\"tnum\"}\n.tkr .kpi span{font-size:12.5px;color:var(--mu)}\n.tkr .find{display:flex;gap:10px;margin:6px 0 14px}\n.tkr .find input{flex:1;padding:11px 14px;border-radius:12px;border:1px solid var(--ln);background:var(--sf);color:var(--tx);font:inherit;font-size:14.5px}\n.tkr .sec{background:var(--sf);border:1px solid var(--ln);border-radius:16px;margin:0 0 12px;overflow:hidden}\n.tkr .sec>summary{list-style:none;cursor:pointer;display:flex;align-items:center;gap:10px;padding:14px 18px;font-weight:700}\n.tkr .sec>summary::-webkit-details-marker{display:none}\n.tkr .sec>summary .n{font-size:12px;font-weight:700;background:var(--sf2);color:var(--mu);border-radius:999px;padding:1px 9px}\n.tkr .sec>summary .dots{margin-inline-start:auto;display:flex;gap:4px}\n.tkr .sec>summary:after{content:\"\\25BE\";color:var(--mu);transition:transform .2s}\n.tkr .sec:not([open])>summary:after{transform:rotate(-90deg)}\n.tkr .tw{overflow:auto;max-height:520px;border-top:1px solid var(--ln)}\n.tkr table{border-collapse:collapse;width:100%;font-size:13.5px}\n.tkr th{position:sticky;top:0;background:var(--sf2);text-align:start;font-weight:600;color:var(--mu);padding:9px 12px;cursor:pointer;white-space:nowrap;user-select:none}\n.tkr th:hover{color:var(--tx)}\n.tkr td{padding:9px 12px;border-top:1px solid var(--ln);vertical-align:top;word-break:break-word}\n.tkr tr:hover td{background:color-mix(in srgb,var(--sf2) 60%,transparent)}\n.tkr .chip{display:inline-block;font-size:11.5px;font-weight:700;padding:2px 9px;border-radius:999px;background:var(--sf2);color:var(--mu);white-space:nowrap}\n.tkr .c-ba{background:color-mix(in srgb,var(--ba) 14%,transparent);color:var(--ba)}\n.tkr .c-wa{background:color-mix(in srgb,var(--wa) 16%,transparent);color:var(--wa)}\n.tkr .c-ok{background:color-mix(in srgb,var(--ok) 14%,transparent);color:var(--ok)}\n.tkr .c-in{background:color-mix(in srgb,var(--in) 13%,transparent);color:var(--in)}\n.tkr .empty{padding:14px 18px;color:var(--mu);font-size:13.5px;border-top:1px solid var(--ln)}\n.tkr .kv{display:grid;grid-template-columns:minmax(140px,220px) 1fr;border-top:1px solid var(--ln)}\n.tkr .kv div{padding:8px 18px;border-top:1px solid var(--ln);font-size:13.5px}\n.tkr .kv div:nth-child(-n+2){border-top:0}\n.tkr .kv div:nth-child(odd){color:var(--mu)}\n.tkr .foot{text-align:center;color:var(--mu);font-size:12px;margin:18px 0 6px}\n.tkr mark{background:#fde68a;color:#111;border-radius:3px}\n.tkr .tl{border-top:1px solid var(--ln);padding:6px 18px 12px}\n.tkr .tl div{display:flex;gap:12px;font-size:13px;padding:5px 0;border-bottom:1px dashed var(--ln)}\n.tkr .tl span{color:var(--mu);min-width:150px;font-feature-settings:\"tnum\"}\n@media print{.tkr .bar,.tkr .find{display:none}.tkr .sec{break-inside:avoid}.tkr .tw{max-height:none}}\n";
/* M365 Support Toolkit - report renderer (same code in the reports and on the website) */
window.TKRender=function(root,P,opts){
  opts=opts||{};
  /* older reports (shared helpers v2.x): {report, subject, generated, generatedBy, findings, data} */
  var forced=null;
  if(P&&!P.tool&&(P.report||P.findings)){
    var Q={},fs=Array.isArray(P.findings)?P.findings:[],cnt={Critical:0,Warning:0,Healthy:0,Info:0};
    fs.forEach(function(f){if(cnt[f.level]!=null)cnt[f.level]++;});
    Q.tool=String(P.generatedBy||'').replace(/^M365 Support Toolkit\s*/,'')||'';Q.version='';
    Q.title=(P.report||'Report')+(P.subject?' \u2013 '+P.subject:'');Q.tenant=P.tenant||'';Q.time=String(P.generated||'').replace(' ','T');
    Q.summary=fs.length?('Critical: '+cnt.Critical+'  Warning: '+cnt.Warning+'  Healthy: '+cnt.Healthy+'  Info: '+cnt.Info):'';
    Q.data={};if(fs.length)Q.data.Findings=fs.map(function(f){return {Level:f.level,Finding:f.finding};});
    Object.keys(P.data||{}).forEach(function(k){Q.data[k]=P.data[k];});
    forced=cnt.Critical?'':cnt.Warning?'wa':'ok';P=Q;
  }
  var esc=function(s){return String(s==null?'':s).replace(/[&<>"']/g,function(m){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[m];});};
  var nice=function(k){return String(k).replace(/([a-z])([A-Z])/g,'$1 $2').replace(/^./,function(c){return c.toUpperCase();});};
  var sum=String(P.summary||'');
  var score=(sum.match(/Score:\s*(\d+)/i)||[])[1];
  var verdict=(sum.match(/Verdict:\s*([^\n]+)/i)||[])[1]||'';
  var tone='ok';
  if(forced!=null){tone=forced;}
  else if(score!=null){tone=+score>=80?'ok':+score>=55?'wa':'';}
  else if(/HIGH|Failed|Problem/i.test(verdict+' '+sum)&&!/Errors:\s*0\b/.test(sum)){tone=/HIGH/i.test(verdict)?'':'wa';}
  else if(/MEDIUM|Warning|Skipped:\s*[1-9]|Errors:\s*[1-9]/i.test(verdict+' '+sum)){tone='wa';}
  var lines=sum.split('\n').filter(Boolean);
  var kpis=[];lines.forEach(function(l){var m=l.match(/^([^:]{2,40}):\s*(.+)$/);if(m&&!/Verdict|Tenant|Score/i.test(m[1]))m[2].split(/\s{2,}/).forEach(function(part){var mm=part.match(/^([^:]+):\s*(.+)$/);if(mm)kpis.push([mm[1],mm[2]]);else kpis.push([m[1],part]);});});
  var data=P.data||{};
  function level(v){v=String(v);if(/^(critical|high|problem|failed|false|bad|no|missing|off|blocked)\b/i.test(v)||/^Failed/.test(v))return 'c-ba';if(/^(medium|warning|warn|more than one|p=none|unknown|skipped|mfa \/ prompt)/i.test(v))return 'c-wa';if(/^(healthy|ok|low|done|yes|true|on|success|active|removed|restored|enabled)\b/i.test(v))return 'c-ok';if(/^(info)/i.test(v))return 'c-in';return '';}
  var CHIP=/^(level|status|risk|result|mfa|enabled|on|outside|dkim|spf|dmarc|microsoft|keepscopy|keepcopy)$/i;
  var secs=[];
  function addSec(title,arr){secs.push({t:title,a:arr});}
  Object.keys(data).forEach(function(k){
    var v=data[k];
    if(Array.isArray(v)) addSec(nice(k),v);
    else if(v&&typeof v==='object'){var ks=Object.keys(v);if(ks.length&&ks.every(function(k2){return v[k2]==null||typeof v[k2]!=='object';}))secs.push({t:nice(k),kv:v,a:ks});else ks.forEach(function(k2){if(Array.isArray(v[k2]))addSec(nice(k2),v[k2]);else addSec(nice(k)+': '+nice(k2),[v[k2]]);});}
    else if(typeof v==='string'&&v.length>40) secs.push({t:nice(k),tx:v,a:[v]});
  });
  var scal=Object.keys(data).filter(function(k){var v=data[k];return v!=null&&typeof v!=='object'&&!(typeof v==='string'&&v.length>40)&&!(score!=null&&/^score$/i.test(k));});
  var dark=opts.dark||(window.matchMedia&&matchMedia('(prefers-color-scheme: dark)').matches);
  var h='<div class="tkr'+(dark?' dark':'')+'"><div class="hero '+tone+'"><div class="hrow">';
  if(score!=null){var c=2*Math.PI*52,off=c*(1-Math.min(100,+score)/100);h+='<div class="ring"><svg viewBox="0 0 120 120"><circle cx="60" cy="60" r="52" fill="none" stroke="rgba(255,255,255,.25)" stroke-width="12"/><circle cx="60" cy="60" r="52" fill="none" stroke="#fff" stroke-width="12" stroke-linecap="round" stroke-dasharray="'+c+'" stroke-dashoffset="'+c+'" data-off="'+off+'" style="transition:stroke-dashoffset 1.2s cubic-bezier(.2,.8,.2,1)"/></svg><b>'+esc(score)+'</b></div>';}
  h+='<div style="flex:1;min-width:220px"><small>M365 Support Toolkit \u00b7 '+esc(P.tool)+(P.version?' v'+esc(P.version):'')+'</small><h1>'+esc(opts.title||P.title||P.tool||'Report')+'</h1><div class="meta">'+esc(P.tenant||'')+(P.runBy?' \u00b7 run by '+esc(P.runBy):'')+(P.time?' \u00b7 '+esc(new Date(P.time).toLocaleString()):'')+'</div>'+(verdict?'<div class="verdict">'+esc(verdict)+'</div>':'')+'</div></div>';
  h+='<div class="bar"><button type="button" data-a="print">Print / PDF</button><button type="button" data-a="copy">Copy JSON</button><button type="button" data-a="dl">Download JSON</button><button type="button" data-a="theme">Light / dark</button><button type="button" data-a="open">Open all</button></div></div>';
  if(kpis.length||scal.length){h+='<div class="kpis">'+kpis.slice(0,8).map(function(x){return '<div class="kpi"><b>'+esc(x[1])+'</b><span>'+esc(x[0])+'</span></div>';}).join('')+scal.slice(0,4).map(function(k){return '<div class="kpi"><b style="font-size:15px">'+esc(data[k])+'</b><span>'+esc(nice(k))+'</span></div>';}).join('')+'</div>';}
  h+='<div class="find"><input type="search" placeholder="Search everything in this report..." aria-label="Search the report"></div><div class="secs">';
  secs.forEach(function(s,si){
    var a=s.a.filter(function(x){return x!=null;});
    var objs=a.length&&a.every(function(x){return typeof x==='object'&&!Array.isArray(x);});
    var bad=0,warn=0;
    if(objs)a.forEach(function(r){Object.keys(r).forEach(function(c){if(CHIP.test(c)){var l=level(r[c]);if(l==='c-ba')bad++;else if(l==='c-wa')warn++;}});});
    var dots=(bad?'<span class="chip c-ba">'+bad+'</span>':'')+(warn?'<span class="chip c-wa">'+warn+'</span>':'');
    h+='<details class="sec" data-i="'+si+'"'+(si<3||bad?' open':'')+'><summary>'+esc(s.t)+' <span class="n">'+a.length+'</span><span class="dots">'+dots+'</span></summary>';
    if(s.kv)h+='<div class="kv">'+s.a.map(function(k2){var v=s.kv[k2];var l=level(v);return '<div>'+esc(k2)+'</div><div>'+(l&&/^(yes|no|true|false|on|off|enabled|blocked)$/i.test(String(v))?'<span class="chip '+l+'">'+esc(v)+'</span>':esc(v))+'</div>';}).join('')+'</div>';
    else if(s.tx!=null)h+='<div class="kv"><div></div><div style="white-space:pre-wrap">'+esc(s.tx)+'</div></div>';
    else if(!a.length)h+='<div class="empty">Nothing found.</div>';
    else if(/activity|events/i.test(s.t)&&objs&&a[0].Time&&a[0].Kind){h+='<div class="tl">'+a.map(function(e){return '<div><span>'+esc(e.Time)+'</span><b>'+esc(e.Kind)+'</b> '+esc(e.Text)+'</div>';}).join('')+'</div>';}
    else if(objs){
      var cols=[];a.forEach(function(r){Object.keys(r).forEach(function(c){if(cols.indexOf(c)<0)cols.push(c);});});
      h+='<div class="tw"><table><thead><tr>'+cols.map(function(c,ci){return '<th data-c="'+ci+'">'+esc(nice(c))+'</th>';}).join('')+'</tr></thead><tbody>'+a.map(function(r){return '<tr>'+cols.map(function(c){var v=r[c];if(Array.isArray(v))v=v.join(', ');else if(v&&typeof v==='object')v=JSON.stringify(v);var l=CHIP.test(c)?level(v):'';return '<td>'+(l||(CHIP.test(c)&&v!==''&&v!=null)?'<span class="chip '+l+'">'+esc(v)+'</span>':esc(v))+'</td>';}).join('')+'</tr>';}).join('')+'</tbody></table></div>';
    } else h+='<div class="kv">'+a.map(function(v,i){return '<div>'+(i+1)+'</div><div>'+esc(typeof v==='object'?JSON.stringify(v):v)+'</div>';}).join('')+'</div>';
    h+='</details>';
  });
  h+='</div><div class="foot">Made with M365 Support Toolkit \u00b7 Designed by Khaled Wefky \u00b7 This page works offline and never sends your data anywhere.</div></div>';
  root.innerHTML=h;
  var R=root.querySelector('.tkr');
  setTimeout(function(){var ci=R.querySelector('[data-off]');if(ci)ci.setAttribute('stroke-dashoffset',ci.getAttribute('data-off'));},80);
  var json=JSON.stringify(P,null,2);
  function copy(t){var x=document.createElement('textarea');x.value=t;document.body.appendChild(x);x.select();try{document.execCommand('copy');}catch(e){}x.remove();}
  R.querySelector('.bar').addEventListener('click',function(e){var b=e.target.closest('button');if(!b)return;var a=b.getAttribute('data-a');
    if(a==='print')window.print();
    if(a==='copy'){copy(json);b.textContent='Copied \u2713';setTimeout(function(){b.textContent='Copy JSON';},1600);}
    if(a==='dl'){var u=URL.createObjectURL(new Blob([json],{type:'application/json'}));var l=document.createElement('a');l.href=u;l.download=(P.tool||'Report')+'.json';document.body.appendChild(l);l.click();l.remove();setTimeout(function(){URL.revokeObjectURL(u);},3000);}
    if(a==='theme')R.classList.toggle('dark');
    if(a==='open'){var all=R.querySelectorAll('details.sec'),any=[].some.call(all,function(d){return !d.open;});[].forEach.call(all,function(d){d.open=any;});b.textContent=any?'Close all':'Open all';}
  });
  R.querySelectorAll('table').forEach(function(t){var dir={};t.querySelector('thead').addEventListener('click',function(e){var th=e.target.closest('th');if(!th)return;var ci=+th.getAttribute('data-c');dir[ci]=!dir[ci];var tb=t.tBodies[0];[].slice.call(tb.rows).sort(function(x,y){var a=x.cells[ci].textContent,b=y.cells[ci].textContent,na=parseFloat(a),nb=parseFloat(b);var r=(!isNaN(na)&&!isNaN(nb))?na-nb:a.localeCompare(b);return dir[ci]?r:-r;}).forEach(function(r){tb.appendChild(r);});});});
  var inp=R.querySelector('.find input');
  inp.addEventListener('input',function(){var q=inp.value.trim().toLowerCase();R.querySelectorAll('details.sec').forEach(function(d){var hit=0;d.querySelectorAll('tbody tr,.kv div:nth-child(even),.tl div').forEach(function(r){var ok=!q||r.textContent.toLowerCase().indexOf(q)>-1;r.style.display=ok?'':'none';if(ok)hit++;});d.style.display=(!q||hit||d.querySelector('summary').textContent.toLowerCase().indexOf(q)>-1)?'':'none';if(q&&hit)d.open=true;});});
  return R;
};

var TX = {
 en: {
  nav: 'Report viewer',
  cta_t: 'Not sure which script you need?',
  cta_d: 'Get <b>Start-Toolkit</b>. It asks what is wrong, downloads the right script and runs it for you.',
  cta_b: 'Download Start-Toolkit',
  rv_eyebrow: 'Report viewer', rv_title: 'Open a report in your browser',
  rv_sub: 'Drag the <b>Report.json</b> (or Report.html) from the report folder here. You get a clear, searchable view. The file is opened on this PC only and is never uploaded.',
  rv_drop: 'Drop Report.json here', rv_or: 'or', rv_pick: 'Choose a file', rv_sample: 'See a sample report',
  rv_bad: 'This file is not a toolkit report. Use Report.json or Report.html from the report folder.',
  rv_close: 'Close report', rv_private: 'Opened on this PC only',
  m_title: 'Downloading', m_s1t: 'Run it', m_s1d: 'Open your <b>Downloads</b> folder, right-click the file and choose <b>Run with PowerShell</b>.',
  m_s2t: 'Sign in', m_s2d: 'First time only: type <b>Y</b> to install what is needed. Then sign in with an admin account.',
  m_s3t: 'Read the report', m_s3d: 'It opens by itself when the script finishes. It is saved in <code>Desktop\\M365 Toolkit Reports</code>.',
  m_role: 'Admin role needed', m_time: 'Takes', m_fix: 'This tool makes changes. It shows a preview, saves a BACKUP and asks you to type a number before any change.',
  m_block: 'Windows says the file is blocked? Right-click it > <b>Properties</b> > tick <b>Unblock</b> > <b>OK</b>.',
  m_ok: 'Got it', m_copy: 'Copy the steps for a customer', m_copied: 'Steps copied',
  done: 'Downloaded', start_use: 'Asks what is wrong and runs the right script', key: 'Press / to search'
 },
 ar: {
  nav: 'عارض التقارير',
  cta_t: 'مش عارف تحتاج أنهي script؟',
  cta_d: 'نزّل <b>Start-Toolkit</b>: بيسألك المشكلة إيه، وبينزّل الـ script المناسب ويشغّله لك.',
  cta_b: 'تحميل Start-Toolkit',
  rv_eyebrow: 'عارض التقارير', rv_title: 'افتح أي تقرير في المتصفح',
  rv_sub: 'اسحب ملف <b>Report.json</b> (أو Report.html) من فولدر التقرير هنا، وهيظهرلك بشكل واضح وتقدر تدوّر فيه. الملف بيتفتح على جهازك بس ومش بيترفع في أي مكان.',
  rv_drop: 'اسحب Report.json هنا', rv_or: 'أو', rv_pick: 'اختار ملف', rv_sample: 'شوف تقرير تجريبي',
  rv_bad: 'الملف ده مش تقرير من الـ Toolkit. استخدم Report.json أو Report.html من فولدر التقرير.',
  rv_close: 'اقفل التقرير', rv_private: 'بيتفتح على جهازك بس',
  m_title: 'بيتحمّل', m_s1t: 'شغّله', m_s1d: 'افتح فولدر <b>Downloads</b>، واعمل Right-click على الملف، واختار <b>Run with PowerShell</b>.',
  m_s2t: 'Sign in', m_s2d: 'أول مرة بس: اكتب <b>Y</b> علشان يسطّب اللي محتاجه. وبعدين ادخل بحساب Admin.',
  m_s3t: 'اقرا التقرير', m_s3d: 'بيفتح لوحده لما الـ script يخلص، وبيتحفظ في <code>Desktop\\M365 Toolkit Reports</code>.',
  m_role: 'الصلاحية المطلوبة', m_time: 'بياخد', m_fix: 'الأداة دي بتغيّر حاجات. بتعرض Preview، وبتحفظ BACKUP، وبتطلب منك تكتب رقم قبل أي تغيير.',
  m_block: 'Windows بيقول إن الملف Blocked؟ اعمل Right-click > <b>Properties</b> > علّم على <b>Unblock</b> > <b>OK</b>.',
  m_ok: 'تمام', m_copy: 'انسخ الخطوات علشان تبعتها لعميل', m_copied: 'اتنسخت الخطوات',
  done: 'اتحمّل', start_use: 'بيسأل المشكلة إيه وبيشغّل الـ script المناسب', key: 'دوس / علشان تدوّر'
 }
};
var lang = function(){ return H.lang === 'ar' ? 'ar' : 'en'; };
var t = function(k){ return TX[lang()][k]; };
var esc = function(s){ return String(s == null ? '' : s).replace(/[&<>"']/g, function(m){ return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[m]; }); };
var SC = (typeof SCRIPTS !== 'undefined') ? SCRIPTS : [];
var byFile = function(f){ for (var i = 0; i < SC.length; i++) if (SC[i].file === f) return SC[i]; return null; };
var store = { get: function(k){ try { return JSON.parse(localStorage.getItem(k) || 'null'); } catch(e){ return null; } }, set: function(k, v){ try { localStorage.setItem(k, JSON.stringify(v)); } catch(e){} } };

/* ---------- styles ---------- */
var css = D.createElement('style');
css.textContent = TK_RENDER_CSS + `
.tkp-cta{max-width:660px;margin:16px auto 0;display:flex;align-items:center;gap:14px;text-align:start;background:var(--surface);border:1px solid var(--border);border-radius:16px;padding:12px 14px;box-shadow:var(--shadow)}
.tkp-cta .ic{width:44px;height:44px;flex:none;border-radius:12px;display:grid;place-items:center;background:linear-gradient(135deg,#e60000,#ff7a59);color:#fff;font:700 15px Consolas,monospace}
.tkp-cta b.t{display:block;font-size:15px}.tkp-cta p{margin:0;font-size:13.5px;color:var(--muted)}.tkp-cta .grow{flex:1;min-width:0}
.tkp-drop{border:2px dashed var(--border);border-radius:18px;background:var(--surface);padding:30px 20px;text-align:center;transition:border-color .2s,background .2s,transform .2s;cursor:pointer}
.tkp-drop.over{border-color:var(--brand);background:color-mix(in srgb,var(--brand) 6%,var(--surface));transform:scale(1.01)}
.tkp-drop .big{font-size:38px;line-height:1}.tkp-drop b{display:block;font-size:17px;margin:8px 0 4px}.tkp-drop .row{display:flex;gap:8px;justify-content:center;flex-wrap:wrap;margin-top:12px}
.tkp-drop small{display:block;color:var(--muted);margin-top:10px}
.tkp-err{display:none;margin-top:10px;color:#b91c1c;font-weight:600}.tkp-err.on{display:block}
.tkp-view{margin-top:16px}.tkp-vbar{display:flex;justify-content:space-between;align-items:center;gap:10px;margin-bottom:10px;flex-wrap:wrap}
.tkp-vbar span{font-size:13px;color:var(--muted)}
.tkp-ov{position:fixed;inset:0;z-index:200;background:rgba(15,23,42,.55);backdrop-filter:blur(3px);display:none;align-items:center;justify-content:center;padding:16px}
.tkp-ov.on{display:flex;animation:tkpf .2s}@keyframes tkpf{from{opacity:0}}
.tkp-m{width:min(560px,100%);max-height:calc(100vh - 32px);overflow:auto;background:var(--surface);color:var(--text);border-radius:20px;box-shadow:0 30px 80px rgba(0,0,0,.35);animation:tkpu .3s cubic-bezier(.2,.8,.2,1)}
@keyframes tkpu{from{transform:translateY(18px) scale(.98);opacity:0}}
.tkp-mh{padding:20px 22px;border-radius:20px 20px 0 0;color:#fff;background:linear-gradient(135deg,#7f1d1d,#e60000 60%,#ff7a59)}
.tkp-mh.fx{background:linear-gradient(135deg,#7c2d12,#c2410c 60%,#fb923c)}
.tkp-mh small{opacity:.85;font-size:12.5px}.tkp-mh h3{margin:4px 0 0;font:700 18px Consolas,"Cascadia Code",monospace;direction:ltr;unicode-bidi:isolate;word-break:break-all}
.tkp-mh .bar{height:4px;border-radius:4px;background:rgba(255,255,255,.25);margin-top:12px;overflow:hidden}.tkp-mh .bar i{display:block;height:100%;width:0;background:#fff;border-radius:4px;animation:tkpb 1.4s cubic-bezier(.2,.8,.2,1) forwards}@keyframes tkpb{to{width:100%}}
.tkp-mb{padding:18px 22px}.tkp-st{display:flex;gap:12px;margin-bottom:14px}.tkp-st .n{flex:none;width:30px;height:30px;border-radius:10px;background:var(--surface2);color:var(--brand);display:grid;place-items:center;font-weight:800}
.tkp-st>div>b{display:block}.tkp-st p{margin:2px 0 0;font-size:14px;color:var(--muted)}
.tkp-ctx{display:inline-block;margin-top:8px;border:1px solid var(--border);border-radius:8px;background:var(--bg);font:12.5px "Segoe UI",system-ui;box-shadow:0 6px 18px rgba(0,0,0,.12);overflow:hidden;direction:ltr}
.tkp-ctx div{padding:5px 14px;color:var(--muted)}.tkp-ctx div.hl{background:color-mix(in srgb,var(--brand) 14%,transparent);color:var(--text);font-weight:600}
.tkp-meta{display:flex;flex-wrap:wrap;gap:8px;margin:4px 0 14px}.tkp-meta span{font-size:12.5px;background:var(--surface2);border-radius:999px;padding:4px 11px}
.tkp-note{font-size:13.5px;border-radius:12px;padding:10px 12px;margin-bottom:10px;background:var(--surface2);color:var(--muted)}.tkp-note.fx{background:color-mix(in srgb,var(--chg) 10%,transparent);color:var(--chg);font-weight:600}
.tkp-mf{display:flex;gap:8px;justify-content:flex-end;flex-wrap:wrap;padding:0 22px 20px}
.tkp-done{display:inline-flex;align-items:center;gap:4px;font-size:11.5px;font-weight:700;padding:2px 9px;border-radius:999px;background:color-mix(in srgb,var(--ok) 12%,transparent);color:var(--ok)}
.tkp-key{position:absolute;inset-inline-end:46px;top:50%;transform:translateY(-50%);font:600 11px Consolas,monospace;color:var(--muted);border:1px solid var(--border);border-radius:6px;padding:1px 6px;pointer-events:none}
@media (max-width:640px){.tkp-cta{flex-wrap:wrap}.tkp-cta .btn{width:100%}.tkp-key{display:none}}
`;
D.head.appendChild(css);

/* ---------- Start-Toolkit (shown in the hero, and known to the download guide) ---------- */
var START = { file: 'Start-Toolkit.ps1', type: 'Check', role: 'Any admin account (each script asks for its own role)', time: { en: 'You choose', ar: 'على حسب اختيارك' } };
function cta(){
  var ex = D.getElementById('examples'); if (!ex) return;
  var c = D.getElementById('tkpCta');
  if (!c) { c = D.createElement('div'); c.id = 'tkpCta'; c.className = 'tkp-cta'; ex.parentNode.insertBefore(c, ex.nextSibling); }
  c.innerHTML = '<div class="ic" aria-hidden="true">&gt;_</div><div class="grow"><b class="t">' + t('cta_t') + '</b><p>' + t('cta_d') + '</p></div>' +
    '<a class="btn primary" href="Start-Toolkit.ps1" download="Start-Toolkit.ps1" data-tkp-dl="Start-Toolkit.ps1">\u2B07 ' + t('cta_b') + '</a>';
}

/* ---------- Report viewer ---------- */
function viewer(){
  var sec = D.getElementById('reports');
  if (!sec) {
    sec = D.createElement('section'); sec.id = 'reports'; sec.style.paddingTop = '10px';
    var how = D.getElementById('how'); if (how) how.parentNode.insertBefore(sec, how); else D.body.appendChild(sec);
  }
  var open = sec.__payload;
  sec.innerHTML = '<div class="container"><div class="head"><div class="eyebrow">' + t('rv_eyebrow') + '</div><h2>' + t('rv_title') + '</h2><p class="sub">' + t('rv_sub') + '</p></div>' +
    '<div class="tkp-drop" id="tkpDrop" tabindex="0" role="button" aria-label="' + esc(t('rv_drop')) + '"><div class="big" aria-hidden="true">\uD83D\uDCC4</div><b>' + t('rv_drop') + '</b>' +
    '<div class="row"><button type="button" class="btn" id="tkpPick">' + t('rv_pick') + '</button><button type="button" class="btn" id="tkpSample">' + t('rv_sample') + '</button></div>' +
    '<small>\uD83D\uDD12 ' + t('rv_private') + '</small><input type="file" id="tkpFile" accept=".json,.html,.htm,application/json,text/html" hidden></div>' +
    '<div class="tkp-err" id="tkpErr" role="alert">' + t('rv_bad') + '</div><div class="tkp-view" id="tkpView" dir="ltr"></div></div>';
  var drop = D.getElementById('tkpDrop'), file = D.getElementById('tkpFile');
  D.getElementById('tkpPick').addEventListener('click', function(e){ e.stopPropagation(); file.click(); });
  D.getElementById('tkpSample').addEventListener('click', function(e){ e.stopPropagation(); show(SAMPLE); });
  drop.addEventListener('click', function(){ file.click(); });
  drop.addEventListener('keydown', function(e){ if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); file.click(); } });
  file.addEventListener('change', function(){ if (file.files[0]) read(file.files[0]); file.value = ''; });
  ['dragenter','dragover'].forEach(function(n){ drop.addEventListener(n, function(e){ e.preventDefault(); drop.classList.add('over'); }); });
  ['dragleave','drop'].forEach(function(n){ drop.addEventListener(n, function(e){ e.preventDefault(); drop.classList.remove('over'); }); });
  drop.addEventListener('drop', function(e){ var f = e.dataTransfer && e.dataTransfer.files[0]; if (f) read(f); });
  if (open) show(open, true);
}
function parseReport(text){
  text = String(text || '').replace(/^\uFEFF/, '').trim();
  var j = null;
  if (text.charAt(0) === '{') { try { j = JSON.parse(text); } catch(e){ j = null; } }
  else {
    var doc = new DOMParser().parseFromString(text, 'text/html');
    var n = doc.getElementById('tkdata') || doc.getElementById('jsonData') || doc.getElementById('js');
    if (n) { try { j = JSON.parse(n.textContent); } catch(e){ j = null; } }
  }
  if (j && typeof j === 'object' && (j.tool || j.data || j.report)) return j;
  return null;
}
function read(f){
  var r = new FileReader();
  r.onload = function(){ var p = parseReport(r.result); var err = D.getElementById('tkpErr'); if (!p) { err.classList.add('on'); return; } err.classList.remove('on'); show(p); };
  r.readAsText(f);
}
function show(p, quiet){
  var sec = D.getElementById('reports'); sec.__payload = p;
  var v = D.getElementById('tkpView');
  v.innerHTML = '<div class="tkp-vbar"><span>\uD83D\uDD12 ' + t('rv_private') + '</span><button type="button" class="btn sm" id="tkpClose">\u2715 ' + t('rv_close') + '</button></div><div id="tkpR"></div>';
  window.TKRender(D.getElementById('tkpR'), p, { dark: H.getAttribute('data-theme') === 'dark' });
  D.getElementById('tkpClose').addEventListener('click', function(){ sec.__payload = null; v.innerHTML = ''; D.getElementById('tkpDrop').scrollIntoView({ behavior: 'smooth', block: 'center' }); });
  if (!quiet) v.scrollIntoView({ behavior: 'smooth', block: 'start' });
}

/* ---------- download guide ---------- */
var ov = D.createElement('div'); ov.className = 'tkp-ov'; ov.setAttribute('role', 'dialog'); ov.setAttribute('aria-modal', 'true'); D.body.appendChild(ov);
var lastFocus = null;
function closeGuide(){ ov.classList.remove('on'); ov.innerHTML = ''; if (lastFocus) try { lastFocus.focus(); } catch(e){} }
ov.addEventListener('click', function(e){ if (e.target === ov) closeGuide(); });
D.addEventListener('keydown', function(e){ if (e.key === 'Escape' && ov.classList.contains('on')) closeGuide(); });
function steps(s){
  var L = lang(), role = s.role || '', time = s.time ? s.time[L] : '';
  return (L === 'ar'
    ? ['1. افتح فولدر Downloads، واعمل Right-click على ' + s.file + ' واختار Run with PowerShell.', '2. أول مرة بس: اكتب Y علشان يسطّب اللي محتاجه. وبعدين ادخل بحساب Admin' + (role ? ' (' + role + ')' : '') + '.', '3. التقرير بيفتح لوحده، وبيتحفظ في Desktop\\M365 Toolkit Reports. ابعتلنا الفولدر ده.', 'لو Windows قال إن الملف Blocked: Right-click > Properties > Unblock > OK.']
    : ['1. Open your Downloads folder, right-click ' + s.file + ' and choose Run with PowerShell.', '2. First time only: type Y to install what is needed. Then sign in with an admin account' + (role ? ' (' + role + ')' : '') + '.', '3. The report opens by itself and is saved in Desktop\\M365 Toolkit Reports. Send us that folder.', 'If Windows says the file is blocked: right-click > Properties > Unblock > OK.']
  ).join('\n') + '\n\n' + location.origin + location.pathname + '?s=' + s.file.replace(/\.ps1$/i, '') + (time ? '\n(' + time + ')' : '');
}
function guide(fileName){
  var s = fileName === START.file ? START : (byFile(fileName) || { file: fileName, type: 'Check' });
  var L = lang(), fx = s.type === 'Fix';
  lastFocus = D.activeElement;
  ov.innerHTML = '<div class="tkp-m"><div class="tkp-mh' + (fx ? ' fx' : '') + '"><small>' + t('m_title') + '</small><h3>' + esc(s.file) + '</h3><div class="bar"><i></i></div></div><div class="tkp-mb">' +
    ((s.role || s.time) ? '<div class="tkp-meta">' + (s.role ? '<span>\uD83D\uDD11 ' + t('m_role') + ': <b>' + esc(s.role) + '</b></span>' : '') + (s.time ? '<span>\u23F1 ' + t('m_time') + ': ' + esc(s.time[L]) + '</span>' : '') + '</div>' : '') +
    (fx ? '<div class="tkp-note fx">\u26A0 ' + t('m_fix') + '</div>' : '') +
    '<div class="tkp-st"><span class="n">1</span><div><b>' + t('m_s1t') + '</b><p>' + t('m_s1d') + '</p><div class="tkp-ctx" aria-hidden="true"><div>Open</div><div class="hl">Run with PowerShell</div><div>Edit</div><div>Properties</div></div></div></div>' +
    '<div class="tkp-st"><span class="n">2</span><div><b>' + t('m_s2t') + '</b><p>' + t('m_s2d') + '</p></div></div>' +
    '<div class="tkp-st"><span class="n">3</span><div><b>' + t('m_s3t') + '</b><p>' + t('m_s3d') + '</p></div></div>' +
    '<div class="tkp-note">' + t('m_block') + '</div></div>' +
    '<div class="tkp-mf"><button type="button" class="btn" id="tkpCopy">\uD83D\uDCCB ' + t('m_copy') + '</button><button type="button" class="btn primary" id="tkpOk">' + t('m_ok') + '</button></div></div>';
  ov.setAttribute('aria-label', t('m_title') + ' ' + s.file);
  ov.classList.add('on');
  D.getElementById('tkpOk').addEventListener('click', closeGuide);
  D.getElementById('tkpOk').focus();
  D.getElementById('tkpCopy').addEventListener('click', function(){
    var b = this, x = D.createElement('textarea'); x.value = steps(s); D.body.appendChild(x); x.select(); try { D.execCommand('copy'); } catch(e){} x.remove();
    b.textContent = '\u2713 ' + t('m_copied'); setTimeout(function(){ b.textContent = '\uD83D\uDCCB ' + t('m_copy'); }, 1800);
  });
  var tl = D.getElementById('toast'); if (tl) setTimeout(function(){ tl.classList.remove('show'); }, 30);
  var done = store.get('tk-dl') || {}; done[s.file] = Date.now(); store.set('tk-dl', done); setTimeout(marks, 50);
}
D.addEventListener('click', function(e){
  var a = e.target.closest && e.target.closest('[data-dl],[data-tkp-dl]'); if (!a) return;
  guide(a.getAttribute('data-dl') || a.getAttribute('data-tkp-dl'));
}, true);

/* ---------- "Downloaded" marks on cards ---------- */
function marks(){
  var done = store.get('tk-dl') || {};
  D.querySelectorAll('#grid article.card').forEach(function(c){
    var h = c.querySelector('h3'); if (!h) return; var f = h.textContent.trim(), tg = c.querySelector('.tags');
    var old = c.querySelector('.tkp-done'); if (old) old.remove();
    if (done[f] && tg) { var sp = D.createElement('span'); sp.className = 'tkp-done'; sp.textContent = '\u2713 ' + t('done') + ' \u00B7 ' + new Date(done[f]).toLocaleDateString(lang() === 'ar' ? 'ar-EG' : 'en-GB', { day: 'numeric', month: 'short' }); tg.appendChild(sp); }
  });
}

/* ---------- nav link + "/" shortcut ---------- */
function nav(){
  var nr = D.querySelector('.nav-right'); if (!nr) return;
  var a = D.getElementById('tkpNav');
  if (!a) { a = D.createElement('a'); a.id = 'tkpNav'; a.href = '#reports'; var faq = nr.querySelector('a[href="#faq"]'); if (faq) nr.insertBefore(a, faq); else nr.insertBefore(a, nr.firstChild); }
  a.textContent = t('nav');
  var s = D.querySelector('label.search'), k = D.getElementById('tkpKey');
  if (s && !k) { k = D.createElement('span'); k.id = 'tkpKey'; k.className = 'tkp-key'; k.textContent = '/'; s.appendChild(k); }
  if (k) k.title = t('key');
}
D.addEventListener('keydown', function(e){
  if (e.key !== '/' || e.ctrlKey || e.metaKey || e.altKey) return;
  var tg = e.target, tag = tg && tg.tagName; if (tag === 'INPUT' || tag === 'TEXTAREA' || (tg && tg.isContentEditable)) return;
  var q = D.getElementById('q'); if (q) { e.preventDefault(); q.focus(); q.select(); }
});

/* ---------- sample report (made-up data, for the demo button) ---------- */
var SAMPLE = {
  tool: 'Get-TenantHealthCheck', version: '1.0', tenant: 'Contoso Ltd (sample)', runBy: 'admin@contoso.com', time: new Date().toISOString(),
  title: 'Tenant health check - sample', summary: 'Tenant: Contoso Ltd (sample)\nScore: 72 / 100 (grade C)\nProblems: 2   Warnings: 4   OK: 9',
  data: { score: 72, grade: 'C', checks: [
    { Status: 'Problem', Area: 'Admins', Check: 'Admins without MFA', Found: '1: it.admin@contoso.com', Fix: 'Register MFA for this admin today.' },
    { Status: 'Problem', Area: 'Audit', Check: 'Audit log', Found: 'Off', Fix: 'Microsoft Purview > Audit > Start recording.' },
    { Status: 'Warning', Area: 'Sign-in', Check: 'MFA is enforced', Found: 'Only some users', Fix: 'Require MFA for all users with Conditional Access.' },
    { Status: 'Warning', Area: 'Licenses', Check: 'Blocked users with licenses', Found: '6 blocked users', Fix: 'Run Remove-BlockedUserLicenses.' },
    { Status: 'Warning', Area: 'Domains', Check: 'DMARC', Found: 'contoso.com: p=none', Fix: 'Move to quarantine, then reject.' },
    { Status: 'Warning', Area: 'Email', Check: 'Mailboxes forwarding outside', Found: '2 mailboxes', Fix: 'Remove unknown forwarding.' },
    { Status: 'OK', Area: 'Admins', Check: 'Global Administrators', Found: '3 active Global Administrators', Fix: '' },
    { Status: 'OK', Area: 'Domains', Check: 'DKIM', Found: 'On for all custom domains', Fix: '' },
    { Status: 'OK', Area: 'Apps', Check: 'Users can give apps access to company data', Found: 'Only verified publishers', Fix: '' }
  ], details: { Domains: [ { Domain: 'contoso.com', DKIM: 'On', SPF: 'OK', DMARC: 'p=none' }, { Domain: 'contoso.eg', DKIM: 'On', SPF: 'OK', DMARC: 'OK' } ] } }
};

/* ---------- start + follow the language ---------- */
function all(){ cta(); viewer(); nav(); marks(); }
all();
new MutationObserver(function(m){ for (var i = 0; i < m.length; i++) if (m[i].attributeName === 'lang') { all(); if (ov.classList.contains('on')) closeGuide(); return; } }).observe(H, { attributes: true });
var g = D.getElementById('grid'); if (g) new MutationObserver(function(){ if (!g.__busy) { g.__busy = 1; setTimeout(function(){ marks(); g.__busy = 0; }, 0); } }).observe(g, { childList: true });
if (location.hash === '#reports') setTimeout(function(){ var r = D.getElementById('reports'); if (r) r.scrollIntoView(); }, 300);
})();
