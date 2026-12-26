/* M365 Toolkit report format adapters and integrity verification. No network calls. */
(function(){'use strict';
const str=x=>x==null?'':String(x), zero='0'.repeat(64);
function normalize(o){if(!o||typeof o!=='object')return {format:'unsupported',findings:[],events:[],reason:'Not a JSON object'};
 let fs=[],events=[],format='unsupported',meta={tool:o.tool||o.session?.script||'',tenant:o.tenant||o.session?.tenant||'',outcome:o.session?.outcome||'',started:o.started||o.session?.started||''};
 if(o.data&&Array.isArray(o.data.Findings)){format='structured-report';fs=o.data.Findings.map(x=>({title:x.Check||x.Area||'Finding',description:'Found: '+str(x.Found)+' | Suggested action: '+str(x.Fix),severity:x.Level||'Info',area:x.Area||'',fix:x.Fix||''}));}
 else if(Array.isArray(o.findings)||Array.isArray(o.Findings)||Array.isArray(o.issues)||Array.isArray(o.Issues)||Array.isArray(o.alerts)||Array.isArray(o.Alerts)){format='generic-findings';fs=o.findings||o.Findings||o.issues||o.Issues||o.alerts||o.Alerts;}
 if(Array.isArray(o.events)){events=o.events; if(format==='unsupported')format='event-log';}
 if(Array.isArray(o.steps)){events=o.steps;if(format==='unsupported')format='session-log';}
 if(format==='event-log'||format==='session-log'){
   let isTenant=!!(o.tool&&/TenantHealthCheck/i.test(o.tool));
   fs=events.filter(e=>{let k=str(e.Kind||e.type).toLowerCase();return ['problem','warning'].includes(k)||(k==='screen'&&/something went wrong|error:/i.test(str(e.Text||e.text)))}).map(e=>({title:str(e.Text||e.text).slice(0,200),description:str(e.Text||e.text),severity:/problem|error/i.test(str(e.Kind||e.type)+' '+str(e.Text||e.text))?'high':'medium',time:e.Time||e.time||''}));
   if(!isTenant&&o.session&&/Diagnose-SignIn/i.test(str(o.session.script))){
     events.forEach(e=>{let text=str(e.text||e.Text);if(/AADSTS\d{5}/.test(text)&&(/x\d+/.test(text)||/Most common failure/.test(text))){fs.push({title:text.slice(0,160),description:text,severity:/65001/.test(text)?'high':'medium'});}});
   }
 }
 return {format,findings:fs,events,meta,reason:format==='unsupported'?'Unsupported report structure':''};
}
async function digest(text){const bytes=new TextEncoder().encode(text);let hash=await crypto.subtle.digest('SHA-256',bytes);return Array.from(new Uint8Array(hash),x=>x.toString(16).padStart(2,'0')).join('');}
async function verify(o, trustedFingerprint){if(!o||!Array.isArray(o.events))return {state:'unsupported',message:'No events array'};
 let e=o.events,method='',previous=zero;if(!e.length)return {state:'unsupported',message:'Empty log'};
 if(e[0].Hash&&e[0].PrevHash)method='tenant';else if(e[0].hash&&e[0].prev)method='sharing';else return {state:'unsupported',message:'No recognized SHA-256 chain'};
 if(!globalThis.crypto?.subtle)return {state:'unsupported',message:'SHA-256 unavailable in this browser context'};
 for(let i=0;i<e.length;i++){
  let x=e[i],n=method==='tenant'?x.Seq:x.n,prev=method==='tenant'?x.PrevHash:x.prev,h=method==='tenant'?x.Hash:x.hash;
  if(n!==i+1||str(prev).toLowerCase()!==previous)return {state:'failed',message:'Sequence or previous hash mismatch at event '+(i+1)};
  let input=method==='tenant'?[x.Seq,x.Time,x.Kind,x.Text,x.PrevHash].map(str).join('|'):[x.prev,x.n,x.time,x.type,x.text,x.answer||''].map(str).join('|');
  let actual=await digest(input);if(actual!==str(h).toLowerCase())return {state:'failed',message:'Hash mismatch at event '+(i+1)};previous=actual;
 }
 let expected=method==='tenant'?o.chain?.finalHash:o.lastHash;
 if(expected&&str(expected).toLowerCase()!==previous)return {state:'failed',message:'Final hash mismatch'};
 if(method==='tenant'&&o.chain?.events!==undefined&&o.chain.events!==e.length)return {state:'failed',message:'Event count mismatch'};
 if(method==='sharing'){
  if(o.eventCount!==undefined&&o.eventCount!==e.length)return {state:'failed',message:'Event count mismatch'};
  if(o.sealed){let seal=await digest(['SEAL',o.session,o.eventCount,o.lastHash].map(str).join('|'));if(seal!==str(o.seal).toLowerCase())return {state:'failed',message:'Seal mismatch'};}
 }
 if(trustedFingerprint&&trustedFingerprint.trim().toLowerCase()!==previous)return {state:'failed',message:'External fingerprint mismatch'};
 return {state:trustedFingerprint?'verified':'chain-valid',message:trustedFingerprint?'Hash chain matches supplied fingerprint.':'Hash chain internally consistent. No independently trusted fingerprint supplied.',events:e.length,method};
}
window.M365ReportAdapter={normalize,verify};})();