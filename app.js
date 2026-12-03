"use strict";
const $=id=>document.getElementById(id);
const AR_DIG="٠١٢٣٤٥٦٧٨٩";
const fmt=n=>n==null||isNaN(n)?"-":Math.abs(n)>=1000?Math.round(n).toLocaleString("en-US"):(Math.round(n*100)/100).toString();
const norm=s=>String(s||"").toLowerCase().replace(/[\u064B-\u0652ـ]/g,"").replace(/[أإآ]/g,"ا").replace(/ة/g,"ه").replace(/ى/g,"ي").replace(/[؟?]/g,"");
const esc=s=>String(s).replace(/[&<>]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;"}[c]));
const WD=["الأحد","الاثنين","الثلاثاء","الأربعاء","الخميس","الجمعة","السبت"];
let S={raw:[],rows:[],cols:[],name:"",types:{},charts:[],vcharts:[],V:null,insights:[],recs:[]};

function num(v){
  if(v==null||v==="")return NaN; if(typeof v==="number")return v;
  let s=String(v).trim().replace(/[٠-٩]/g,d=>AR_DIG.indexOf(d)).replace(/٫/g,".").replace(/٬|,|\s|%|ج\.م|EGP|\$/g,"");
  return /^-?\d*\.?\d+(e-?\d+)?$/i.test(s)?parseFloat(s):NaN;
}
function parseDate(v){
  if(v instanceof Date&&!isNaN(v))return v;
  if(v==null||v==="")return null; const s=String(v).trim();
  let m=s.match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})(?:[ T](\d{1,2}):(\d{2}))?/);
  if(m)return new Date(+m[1],m[2]-1,+m[3],+(m[4]||0),+(m[5]||0));
  m=s.match(/^(\d{1,2})[-\/](\d{1,2})[-\/](\d{4})(?:[ T](\d{1,2}):(\d{2}))?/);
  if(m)return new Date(+m[3],m[2]-1,+m[1],+(m[4]||0),+(m[5]||0));
  return null;
}
const isEmpty=v=>v==null||String(v).trim()===""||/^(nan|null|n\/a|-)$/i.test(String(v).trim());
const median=a=>{if(!a.length)return NaN;const b=[...a].sort((x,y)=>x-y),m=b.length>>1;return b.length%2?b[m]:(b[m-1]+b[m])/2};
const mean=a=>a.length?a.reduce((x,y)=>x+y,0)/a.length:NaN;
const sd=a=>{const m=mean(a);return Math.sqrt(mean(a.map(x=>(x-m)**2)))};
const q=(a,p)=>{const b=[...a].sort((x,y)=>x-y);const i=(b.length-1)*p,l=Math.floor(i);return b[l]+(b[Math.min(l+1,b.length-1)]-b[l])*(i-l)};
function corr(x,y){const n=x.length;const mx=mean(x),my=mean(y);let a=0,b=0,c=0;for(let i=0;i<n;i++){a+=(x[i]-mx)*(y[i]-my);b+=(x[i]-mx)**2;c+=(y[i]-my)**2}return b&&c?a/Math.sqrt(b*c):0}
function slope(y){const n=y.length;const x=[...Array(n).keys()];const mx=mean(x),my=mean(y);let a=0,b=0;for(let i=0;i<n;i++){a+=(x[i]-mx)*(y[i]-my);b+=(x[i]-mx)**2}return b?a/b:0}

function inferTypes(rows,cols){
  const t={};
  for(const c of cols){
    const vals=rows.map(r=>r[c]).filter(v=>!isEmpty(v));
    if(!vals.length){t[c]="empty";continue}
    const nn=vals.filter(v=>!isNaN(num(v))).length/vals.length;
    const dd=vals.filter(v=>parseDate(v)).length/vals.length;
    const uniq=new Set(vals.map(String)).size;
    if(dd>=.8&&nn<.8)t[c]="date";
    else if(nn>=.8)t[c]="num";
    else if(uniq<=Math.max(20,vals.length*.3))t[c]="cat";
    else t[c]="text";
  }
  return t;
}

/* ---------- load ---------- */
function readFile(f){
  S.name=f.name;
  if(/\.(xlsx|xls)$/i.test(f.name)){
    const r=new FileReader();r.onload=e=>{const wb=XLSX.read(e.target.result,{type:"array",cellDates:true});
      load(XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{defval:""}),f.name)};r.readAsArrayBuffer(f);
  }else Papa.parse(f,{header:true,skipEmptyLines:true,dynamicTyping:false,complete:r=>load(r.data,f.name)});
}
function load(rows,name){
  $("fbcard")&&$("fbcard").classList.add("hide");S.name=name;S.raw=rows.map(r=>{const o={};for(const k in r)o[String(k).trim()]=r[k];return o});
  S.cols=Object.keys(S.raw[0]||{});
  clean();
  $("fname").textContent=name;$("app").classList.remove("hide");
}
function clean(){
  const log=[];let rows=S.raw.map(r=>{const o={};for(const c of S.cols){let v=r[c];if(typeof v==="string")v=v.trim();o[c]=v}return o});
  const n0=rows.length;
  if($("oDup").checked){const seen=new Set();rows=rows.filter(r=>{const k=JSON.stringify(S.cols.map(c=>r[c]));if(seen.has(k))return false;seen.add(k);return true});
    if(n0-rows.length)log.push(`حُذف ${n0-rows.length} صف مكرر`)}
  S.types=inferTypes(rows,S.cols);
  for(const c of S.cols){
    if(S.types[c]==="num")rows.forEach(r=>{const v=num(r[c]);r[c]=isNaN(v)?"":v});
    if(S.types[c]==="date")rows.forEach(r=>{const d=parseDate(r[c]);r[c]=d||""});
  }
  if($("oFill").checked){
    for(const c of S.cols){const t=S.types[c];const miss=rows.filter(r=>isEmpty(r[c]));if(!miss.length||t==="empty"||t==="date"||t==="text")continue;
      let f;if(t==="num")f=median(rows.filter(r=>r[c]!=="").map(r=>r[c]));else{const m={};rows.forEach(r=>{if(!isEmpty(r[c]))m[r[c]]=(m[r[c]]||0)+1});f=Object.entries(m).sort((a,b)=>b[1]-a[1])[0][0]}
      miss.forEach(r=>r[c]=f);log.push(`عمود «${c}»: مُلئ ${miss.length} فراغ بـ ${t==="num"?"الوسيط":"الأكثر تكرارا"} (${fmt(f)})`)}
  }
  S.rows=rows;S.nMissing=S.raw.length*S.cols.length-S.raw.reduce((a,r)=>a+S.cols.filter(c=>!isEmpty(r[c])).length,0);
  $("cleanLog").innerHTML=log.map(l=>`<div class="ins ok">${esc(l)}</div>`).join("")||'<div class="ins">لا حاجة لتنظيف إضافي.</div>';
  analyze();
}

/* ---------- generic analysis ---------- */
const numCols=()=>S.cols.filter(c=>S.types[c]==="num");
const colVals=c=>S.rows.map(r=>r[c]).filter(v=>v!==""&&v!=null);
function outliers(c){const v=colVals(c);if(v.length<8)return[];const a=q(v,.25),b=q(v,.75),i=b-a;const lo=a-1.5*i,hi=b+1.5*i;
  return S.rows.map((r,idx)=>({idx,v:r[c]})).filter(o=>o.v!==""&&(o.v<lo||o.v>hi))}
function analyze(){
  const nc=numCols();
  $("kpis").innerHTML=[["الصفوف",S.rows.length],["الأعمدة",S.cols.length],["رقمية",nc.length],["فراغات في الأصل",S.nMissing],["صفوف مكررة في الأصل",S.raw.length-new Set(S.raw.map(r=>JSON.stringify(r))).size]]
    .map(([a,b])=>`<div class="kpi"><b>${fmt(b)}</b><span>${a}</span></div>`).join("");
  // profile
  let h="<tr><th>العمود</th><th>النوع</th><th>فراغ</th><th>مختلف</th><th>الأدنى</th><th>الوسيط</th><th>المتوسط</th><th>الأعلى</th><th>الانحراف</th><th>الأكثر تكرارا</th></tr>";
  const tn={num:"رقم",cat:"تصنيف",date:"تاريخ",text:"نص",empty:"فارغ"};
  for(const c of S.cols){const v=colVals(c);const t=S.types[c];let st=["","","","",""],top="";
    if(t==="num"){st=[Math.min(...v),median(v),mean(v),Math.max(...v),sd(v)].map(fmt)}
    if(t==="date"){st=[v.reduce((a,b)=>a<b?a:b).toISOString().slice(0,10),"","",v.reduce((a,b)=>a>b?a:b).toISOString().slice(0,10),""]}
    if(t==="cat"||t==="text"){const m={};v.forEach(x=>m[x]=(m[x]||0)+1);const e=Object.entries(m).sort((a,b)=>b[1]-a[1])[0];top=e?`${e[0]} (${e[1]})`:""}
    h+=`<tr><td>${esc(c)}</td><td>${tn[t]}</td><td>${S.rows.length-v.length}</td><td>${new Set(v.map(String)).size}</td><td>${st[0]}</td><td>${st[1]}</td><td>${st[2]}</td><td>${st[3]}</td><td>${st[4]}</td><td>${esc(top)}</td></tr>`}
  $("prof").innerHTML=h;
  $("prev").innerHTML="<tr>"+S.cols.map(c=>`<th>${esc(c)}</th>`).join("")+"</tr>"+S.rows.slice(0,50).map(r=>"<tr>"+S.cols.map(c=>`<td>${esc(r[c] instanceof Date?r[c].toISOString().slice(0,10):r[c])}</td>`).join("")+"</tr>").join("");
  // correlations
  const pairs=[];for(let i=0;i<nc.length;i++)for(let j=i+1;j<nc.length;j++){const a=[],b=[];S.rows.forEach(r=>{if(r[nc[i]]!==""&&r[nc[j]]!==""){a.push(r[nc[i]]);b.push(r[nc[j]])}});if(a.length>5)pairs.push([nc[i],nc[j],corr(a,b)])}
  pairs.sort((x,y)=>Math.abs(y[2])-Math.abs(x[2]));S.pairs=pairs;
  $("corr").innerHTML=pairs.length?"<table><tr><th>العمودان</th><th>الارتباط</th><th>التفسير</th></tr>"+pairs.slice(0,8).map(p=>{const a=Math.abs(p[2]);return`<tr><td>${esc(p[0])} ↔ ${esc(p[1])}</td><td>${p[2].toFixed(2)}</td><td>${a>.7?"قوي":a>.4?"متوسط":"ضعيف"} ${p[2]>0?"طردي":"عكسي"}</td></tr>`}).join("")+"</table>":"لا توجد أعمدة رقمية كافية.";
  // anomalies
  let an="",ac=0;S.anoms=[];for(const c of nc){const o=outliers(c);if(o.length){ac+=o.length;S.anoms.push([c,o.length]);an+=`<div class="ins warn"><b>${esc(c)}</b>: ${o.length} قيمة شاذة. أمثلة: ${o.slice(0,5).map(x=>`${fmt(x.v)} (صف ${x.idx+2})`).join("، ")}</div>`}}
  $("anoms").innerHTML=an||'<div class="ins ok">لا قيم شاذة واضحة.</div>';
  // insights
  const ins=[];
  const mp=S.nMissing/(S.raw.length*S.cols.length);
  ins.push([mp>.05?"warn":"ok",`جودة البيانات: ${(mp*100).toFixed(1)}% فراغات.`]);
  if(S.pairs[0]&&Math.abs(S.pairs[0][2])>.5)ins.push(["",`أقوى ارتباط: «${S.pairs[0][0]}» و«${S.pairs[0][1]}» (${S.pairs[0][2].toFixed(2)}).`]);
  const dc=S.cols.find(c=>S.types[c]==="date");
  if(dc){for(const c of nc.slice(0,4)){const m=timeSeries(dc,c,"month",true);if(m.length>=4){const sl=slope(m.map(x=>x[1]));const rel=sl/(mean(m.map(x=>x[1]))||1)*m.length;ins.push([rel>.1?"ok":rel<-.1?"bad":"",`اتجاه «${c}» عبر الزمن: ${rel>.1?"صاعد":rel<-.1?"هابط":"مستقر"} (${(rel*100).toFixed(0)}% على الفترة).`])}}}
  for(const c of S.cols.filter(c=>S.types[c]==="cat").slice(0,3)){const m={};colVals(c).forEach(x=>m[x]=(m[x]||0)+1);const e=Object.entries(m).sort((a,b)=>b[1]-a[1]);if(e.length>1)ins.push(["",`في «${c}»: الأكثر ظهورا «${e[0][0]}» (${(e[0][1]/S.rows.length*100).toFixed(0)}%).`])}
  if(ac)ins.push(["warn",`تم رصد ${ac} قيمة شاذة في ${S.anoms.length} عمود.`]);
  S.insights=ins;
  $("insights").innerHTML=ins.map(([k,t])=>`<div class="ins ${k}">${esc(t)}</div>`).join("");
  $("chips").innerHTML="";
  const ex=[];if(nc[0]&&S.cols.find(c=>S.types[c]==="cat")){const cc=S.cols.find(c=>S.types[c]==="cat");ex.push(`إجمالي ${nc[0]} حسب ${cc}`,`متوسط ${nc[0]} حسب ${cc}`,`أعلى ${nc[0]}`,`عدد الصفوف حسب ${cc}`)}
  $("chips").innerHTML=ex.map(e=>`<span class="chip">${esc(e)}</span>`).join("");
  document.querySelectorAll(".chip").forEach(ch=>ch.onclick=()=>{$("q").value=ch.textContent;ask()});
  genericCharts();videoAnalysis();
}
function timeSeries(dc,c,bucket,avg){const m={};S.rows.forEach(r=>{if(r[dc] instanceof Date&&r[c]!==""){const d=r[dc];const k=bucket==="day"?d.toISOString().slice(0,10):d.getFullYear()+"-"+String(d.getMonth()+1).padStart(2,"0");(m[k]=m[k]||[]).push(r[c])}});
  return Object.entries(m).sort().map(([k,v])=>[k,v.reduce((a,b)=>a+b,0)/(avg?v.length:1)])}
function mk(id,type,labels,data,label,color){
  const d=document.createElement("div");d.className="chart";d.innerHTML=`<h3>${esc(label)}</h3><canvas></canvas>`;$(id).appendChild(d);
  const ch=new Chart(d.querySelector("canvas"),{type,data:{labels,datasets:[{label,data,backgroundColor:color||"#3b82f6",borderColor:color||"#2563eb",tension:.3,fill:false}]},options:{animation:false,plugins:{legend:{display:false}},scales:type==="line"||type==="bar"?{x:{ticks:{maxTicksLimit:12}}}:{}}});
  (id==="charts"?S.charts:S.vcharts).push(ch);return ch}
function genericCharts(){
  S.charts.forEach(c=>c.destroy());S.charts=[];$("charts").innerHTML="";
  const ex=$("oOut").checked;const nc=numCols();
  for(const c of nc.slice(0,4)){let v=colVals(c);if(ex){const a=q(v,.25),b=q(v,.75);v=v.filter(x=>x>=a-1.5*(b-a)&&x<=b+1.5*(b-a))}
    if(v.length<2)continue;const mn=Math.min(...v),mx=Math.max(...v),k=10,w=(mx-mn)/k||1;const bins=Array(k).fill(0);v.forEach(x=>bins[Math.min(k-1,Math.floor((x-mn)/w))]++);
    mk("charts","bar",bins.map((_,i)=>fmt(mn+i*w)),bins,`توزيع ${c}`)}
  const cc=S.cols.filter(c=>S.types[c]==="cat").slice(0,3);
  for(const c of cc){const m={};colVals(c).forEach(x=>m[x]=(m[x]||0)+1);const e=Object.entries(m).sort((a,b)=>b[1]-a[1]).slice(0,8);mk("charts","bar",e.map(x=>x[0]),e.map(x=>x[1]),`أكثر قيم ${c}`,"#10b981")}
  const dc=S.cols.find(c=>S.types[c]==="date");
  if(dc&&nc[0]){const ts=timeSeries(dc,nc[0],"day");const mm=ts.length>400?timeSeries(dc,nc[0]):ts;mk("charts","line",mm.map(x=>x[0]),mm.map(x=>x[1]),`${nc[0]} عبر الزمن`,"#f59e0b")}
}

/* ---------- Arabic Q&A ---------- */
function ask(){
  const raw=$("q").value.trim();if(!raw)return;const Q=norm(raw);
  const colsN=S.cols.map(c=>[c,norm(c)]).sort((a,b)=>b[1].length-a[1].length);
  const found=[];let rest=Q;for(const [c,n] of colsN){const i=rest.indexOf(n);if(n&&i>=0){found.push([i,c]);rest=rest.replace(n," ".repeat(n.length))}}
  found.sort((a,b)=>a[0]-b[0]);
  const gi=Q.search(/(حسب|لكل|بحسب|عبر)/);
  let gcol=null,mcol=null;
  const after=found.filter(f=>gi>=0&&f[0]>gi),before=found.filter(f=>gi<0||f[0]<gi);
  if(after.length)gcol=after[0][1];
  mcol=(before.find(f=>S.types[f[1]]==="num")||found.find(f=>S.types[f[1]]==="num"&&f[1]!==gcol)||[0,null])[1];
  if(!gcol){const c=found.find(f=>["cat","date"].includes(S.types[f[1]])&&f[1]!==mcol);if(c)gcol=c[1]}
  if(!gcol&&/(افضل|اعلي|اكثر).*(ساعه|يوم|منصه|موضوع)/.test(Q)){}
  let agg="sum";
  if(/(متوسط|معدل|average)/.test(Q))agg="mean";else if(/(عدد|كم)/.test(Q))agg="count";else if(/(اعلي|اكبر|اكثر|افضل|ماكس)/.test(Q))agg="max";else if(/(اقل|ادني|اضعف)/.test(Q))agg="min";else if(/(وسيط)/.test(Q))agg="median";
  const names={sum:"الإجمالي",mean:"المتوسط",count:"العدد",max:"الأعلى",min:"الأدنى",median:"الوسيط"};
  const out=$("ans");
  if(!mcol&&agg!=="count"){out.innerHTML='<div class="ins warn">لم أجد عمودا رقميا في سؤالك. الأعمدة الرقمية: '+numCols().map(esc).join("، ")+"</div>";return}
  const f=a=>agg==="count"?a.length:agg==="sum"?a.reduce((x,y)=>x+y,0):agg==="mean"?mean(a):agg==="median"?median(a):agg==="max"?Math.max(...a):Math.min(...a);
  const top=/(افضل|اعلي|اكثر)/.test(Q)&&gcol,bot=/(اقل|اضعف|ادني)/.test(Q)&&gcol;
  if(gcol){
    if(S.types[gcol]==="date"){gcol=null}
  }
  if(gcol){
    const m={};S.rows.forEach(r=>{const k=r[gcol];if(k===""||k==null)return;const v=agg==="count"?1:r[mcol];if(v===""&&agg!=="count")return;(m[k]=m[k]||[]).push(v)});
    let e=Object.entries(m).map(([k,v])=>[k,f(v)]);
    e=(agg==="max"||agg==="min")&&!top&&!bot?e:e.sort((a,b)=>bot?a[1]-b[1]:b[1]-a[1]);
    const cap=(top||bot)&&!/(افضل|اعلي|اكثر)\s*(ساعه|يوم|منصه|موضوع)\s*$/.test("")?e:e;
    out.innerHTML=`<div class="ins ok"><b>${names[agg]} ${esc(mcol||"")} حسب ${esc(gcol)}</b>: الأعلى «${esc(e[0][0])}» (${fmt(e[0][1])})${e.length>1?`، الأدنى «${esc(e[e.length-1][0])}» (${fmt(e[e.length-1][1])})`:""}</div><table><tr><th>${esc(gcol)}</th><th>${names[agg]}</th></tr>${e.slice(0,15).map(x=>`<tr><td>${esc(x[0])}</td><td>${fmt(x[1])}</td></tr>`).join("")}</table>`;
    const cv=document.createElement("div");cv.className="chart";cv.innerHTML="<canvas></canvas>";out.appendChild(cv);
    if(S.qchart)S.qchart.destroy();S.qchart=new Chart(cv.querySelector("canvas"),{type:"bar",data:{labels:e.slice(0,15).map(x=>x[0]),datasets:[{data:e.slice(0,15).map(x=>x[1]),backgroundColor:"#6366f1"}]},options:{animation:false,plugins:{legend:{display:false}}}});
  }else{
    const v=agg==="count"?S.rows:S.rows.map(r=>r[mcol]).filter(x=>x!=="");const val=agg==="count"?v.length:f(v);
    let extra="";if(agg==="max"||agg==="min"){const r=S.rows.find(r=>r[mcol]===val);const lab=S.cols.find(c=>S.types[c]==="text"||S.types[c]==="cat");if(r&&lab)extra=` (${esc(r[lab])})`}
    out.innerHTML=`<div class="ins ok"><b>${names[agg]} ${esc(mcol||"الصفوف")}</b> = ${fmt(val)}${extra}</div>`;
  }
}

/* ---------- Video analytics ---------- */
const VM={
  title:/عنوان|title|caption|video title|وصف/i,
  views:/^(?!.*نسبه|.*%).*(مشاهد|views|plays|play count)/i,
  likes:/اعجاب|إعجاب|like|reaction/i,
  comments:/تعليق|comment/i,
  shares:/مشارك|share/i,
  impr:/ظهور|impression|reach/i,
  ctr:/نقر|ctr|click/i,
  ret:/نسبه المشاهده|نسبة المشاهدة|retention|average percentage|avg.*view.*%|احتفاظ|average view.*%/i,
  dur:/مده|مدة|duration|length/i,
  hour:/ساعه|ساعة|hour/i,
  platform:/منصه|منصة|platform|source/i,
  topic:/موضوع|topic|category|series|تصنيف|سلسله/i,
  date:/تاريخ|date|publish|نشر/i
};
function mapVideo(){
  const m={};const used=new Set();
  for(const k of ["views","ret","ctr","impr","likes","comments","shares","dur","hour","platform","topic","title","date"]){
    const c=S.cols.find(c=>!used.has(c)&&VM[k].test(c)&&(k==="date"?S.types[c]==="date":["views","ret","ctr","impr","likes","comments","shares","dur","hour"].includes(k)?S.types[c]==="num":true));
    if(c){m[k]=c;used.add(c)}}
  return m.views&&(m.title||m.date)?m:null}
const median_by=(rows,keyf,valf,min=3)=>{const g={};rows.forEach(r=>{const k=keyf(r),v=valf(r);if(k==null||k===""||v==null||isNaN(v))return;(g[k]=g[k]||[]).push(v)});
  return Object.entries(g).filter(([k,v])=>v.length>=min).map(([k,v])=>({k,n:v.length,m:median(v)})).sort((a,b)=>b.m-a.m)};
function videoAnalysis(){
  S.vcharts.forEach(c=>c.destroy());S.vcharts=[];$("vcharts").innerHTML="";
  const M=mapVideo();S.V=M;
  if(!M){$("vid").classList.add("hide");return}
  $("vid").classList.remove("hide");
  $("vmap").textContent="الأعمدة المُتعرَّف عليها: "+Object.entries(M).map(([k,v])=>v).join("، ");
  const R=S.rows.filter(r=>r[M.views]!=="");const V=r=>r[M.views];
  const views=R.map(V),med=median(views),tot=views.reduce((a,b)=>a+b,0);
  const eng=M.likes?R.filter(r=>r[M.likes]!==""&&V(r)>0).map(r=>((r[M.likes]||0)+(M.comments?r[M.comments]||0:0))/V(r)):[];
  const kp=[["عدد الفيديوهات",R.length],["إجمالي المشاهدات",tot],["الوسيط لكل فيديو",med],["أعلى فيديو",Math.max(...views)]];
  if(eng.length)kp.push(["معدل التفاعل %",mean(eng)*100]);
  if(M.ctr)kp.push(["متوسط نسبة النقر %",mean(R.map(r=>r[M.ctr]).filter(x=>x!==""))]);
  if(M.ret)kp.push(["متوسط نسبة المشاهدة %",mean(R.map(r=>r[M.ret]).filter(x=>x!==""))]);
  $("vkpis").innerHTML=kp.map(([a,b])=>`<div class="kpi"><b>${fmt(b)}</b><span>${a}</span></div>`).join("");
  const recs=[];const rel=(g)=>g.length>1?g[0].m/(g[g.length-1].m||1):1;
  const dateOf=r=>M.date&&r[M.date] instanceof Date?r[M.date]:null;
  // hour
  let byHour=null;
  if(M.hour)byHour=median_by(R,r=>r[M.hour],V,3);else if(M.date&&R.some(r=>dateOf(r)&&dateOf(r).getHours()))byHour=median_by(R,r=>dateOf(r)?.getHours(),V,3);
  const byDay=M.date?median_by(R,r=>dateOf(r)?WD[dateOf(r).getDay()]:null,V,3):null;
  const byPlat=M.platform?median_by(R,r=>r[M.platform],V,3):null;
  const byTopic=M.topic?median_by(R,r=>r[M.topic],V,3):null;
  const dgrp=M.dur?median_by(R,r=>r[M.dur]<=60?"قصير (≤60 ث)":r[M.dur]<=300?"متوسط (1-5 د)":"طويل (>5 د)",V,2):null;
  // hooks
  const isQ=t=>/[؟?]|^(هل|لماذا|كيف|ماذا|ليه|ازاي|من)\s/.test(t),hasNum=t=>/[0-9٠-٩]/.test(t);
  let hookG=[];
  if(M.title){const f=(name,fn)=>{const a=R.filter(r=>fn(String(r[M.title]))).map(V),b=R.filter(r=>!fn(String(r[M.title]))).map(V);if(a.length>=3&&b.length>=3)hookG.push({k:name,w:median(a),wo:median(b),n:a.length})};
    f("عنوان سؤال",isQ);f("عنوان فيه رقم",hasNum);f("عنوان قصير (≤3 كلمات)",t=>t.trim().split(/\s+/).length<=3);f("عنوان طويل (≥6 كلمات)",t=>t.trim().split(/\s+/).length>=6);f("«هل تعلم / سر / أسرار»",t=>/هل تعلم|سر|أسرار|لا تعلم|لن تصدق/.test(t))}
  // keywords
  let kw=[];
  if(M.title){const stop=new Set("في من على الى عن مع هل ما هو هي كان قصه ؟ و".split(" "));const g={};R.forEach(r=>{new Set(norm(r[M.title]).split(/\s+/).filter(w=>w.length>2&&!stop.has(w))).forEach(w=>(g[w]=g[w]||[]).push(V(r)))});
    kw=Object.entries(g).filter(([w,v])=>v.length>=3).map(([w,v])=>({k:w,n:v.length,m:median(v)})).sort((a,b)=>b.m-a.m)}
  // trend
  let trend=null;
  if(M.date){const s=R.filter(dateOf).sort((a,b)=>dateOf(a)-dateOf(b));if(s.length>=8){const half=s.length>>1;const a=median(s.slice(0,half).map(V)),b=median(s.slice(half).map(V));trend={a,b,ch:(b-a)/(a||1)}}}
  // charts
  const add=(g,t,col)=>{if(g&&g.length>1)mk("vcharts","bar",g.map(x=>x.k),g.map(x=>Math.round(x.m)),t,col)};
  if(byHour)add([...byHour].sort((a,b)=>a.k-b.k).map(x=>({...x,k:x.k+":00"})),"وسيط المشاهدات حسب ساعة النشر","#2563eb");
  add(byDay,"وسيط المشاهدات حسب يوم النشر","#7c3aed");add(byPlat,"وسيط المشاهدات حسب المنصة","#10b981");add(byTopic,"وسيط المشاهدات حسب الموضوع","#f59e0b");add(dgrp,"وسيط المشاهدات حسب طول الفيديو","#ef4444");
  if(hookG.length)mk("vcharts","bar",hookG.map(h=>h.k),hookG.map(h=>Math.round((h.w/(h.wo||1)-1)*100)),"تأثير نوع العنوان على المشاهدات (% مقارنة بدونه)","#ec4899");
  if(kw.length>=4){const sel=[...kw.slice(0,4),...kw.slice(-3)];mk("vcharts","bar",sel.map(x=>x.k),sel.map(x=>Math.round(x.m)),"كلمات العنوان: الأعلى والأدنى (وسيط المشاهدات)","#0ea5e9")}
  if(M.date){const s=R.filter(dateOf).sort((a,b)=>dateOf(a)-dateOf(b));if(s.length>3){const ys=s.map(V);const ma=ys.map((_,i)=>mean(ys.slice(Math.max(0,i-6),i+1)));const d=mk("vcharts","line",s.map(r=>dateOf(r).toISOString().slice(5,10)),ys,"المشاهدات عبر الزمن + متوسط متحرك 7","#94a3b8");d.data.datasets.push({label:"متوسط",data:ma,borderColor:"#dc2626",backgroundColor:"#dc2626",tension:.3,fill:false});d.update()}}
  // recommendations
  const P=(k,t)=>recs.push([k,t]);
  if(byTopic&&byTopic.length>1){const b=byTopic[0],w=byTopic[byTopic.length-1];P("ok",`الموضوع الأقوى: «${b.k}» (وسيط ${fmt(b.m)} مشاهدة، ${rel(byTopic).toFixed(1)}× أعلى من «${w.k}»). اصنع منه الجزء الأكبر من الفيديوهات القادمة، وقلل «${w.k}».`)}
  if(byHour&&byHour.length>1)P("ok",`أفضل ساعة نشر: ${byHour[0].k}:00 (وسيط ${fmt(byHour[0].m)})، ثم ${byHour[1].k}:00. أضعف ساعة: ${byHour[byHour.length-1].k}:00.`);
  if(byDay&&byDay.length>1)P("",`أفضل يوم نشر: ${byDay[0].k}، وأضعف يوم: ${byDay[byDay.length-1].k}.`);
  if(byPlat&&byPlat.length>1)P("",`أفضل منصة: «${byPlat[0].k}» (وسيط ${fmt(byPlat[0].m)}). ركّز الجهد عليها وأعد نشر الفيديو الناجح على الباقي.`);
  if(dgrp&&dgrp.length>1)P("",`أفضل طول فيديو: ${dgrp[0].k}.`);
  for(const h of hookG){const d=h.w/(h.wo||1)-1;if(Math.abs(d)>.15)P(d>0?"ok":"warn",d>0?`${h.k}: يرفع المشاهدات ${(d*100).toFixed(0)}% (${h.n} فيديو). استخدمه أكثر.`:`${h.k}: يخفض المشاهدات ${(-d*100).toFixed(0)}%. تجنبه.`)}
  if(kw.length>=2)P("",`كلمات عناوين ناجحة: ${kw.slice(0,3).map(x=>"«"+x.k+"»").join("، ")}. وكلمات ضعيفة: ${kw.slice(-2).map(x=>"«"+x.k+"»").join("، ")}.`);
  if(trend)P(trend.ch>.1?"ok":trend.ch<-.1?"bad":"",`الاتجاه: وسيط النصف الأحدث ${fmt(trend.b)} مقابل ${fmt(trend.a)} للأقدم (${(trend.ch*100).toFixed(0)}%). ${trend.ch<-.1?"الأداء يهبط: غيّر الأفكار أو الهوك.":trend.ch>.1?"الأداء يتحسن: استمر على نفس الخط.":"الأداء مستقر."}`);
  const viral=R.filter(r=>V(r)>Math.max(med*5,50)).sort((a,b)=>V(b)-V(a));
  if(viral.length&&M.title)P("ok",`فيديوهات انفجرت (أكثر من 5× الوسيط): ${viral.slice(0,3).map(r=>"«"+r[M.title]+"» ("+fmt(V(r))+")").join("، ")}. حلل الهوك والموضوع وكرّرهما بصيغ جديدة.`);
  if(M.ctr&&M.ret){const ok=R.filter(r=>r[M.ctr]!==""&&r[M.ret]!=="");const mc=median(ok.map(r=>r[M.ctr])),mr=median(ok.map(r=>r[M.ret]));
    const lowC=ok.filter(r=>r[M.ctr]<mc*.8&&r[M.ret]>mr*1.1);if(lowC.length)P("warn",`${lowC.length} فيديو محتواه جيد (احتفاظ أعلى من الوسيط) لكن نقرها منخفض: عنوانها أو صورتها المصغرة تحتاج تحسين، مثل «${lowC[0][M.title||M.cols]}».`);
    const lowR=ok.filter(r=>r[M.ctr]>mc*1.1&&r[M.ret]<mr*.8);if(lowR.length)P("warn",`${lowR.length} فيديو عنوانها جذاب لكن المشاهد يترك سريعا: المحتوى لا يحقق وعد العنوان، قوّ أول 3 ثواني.`)}
  if(M.ret&&M.dur){const ok=R.filter(r=>r[M.ret]!==""&&r[M.dur]!=="");if(ok.length>8){const c=corr(ok.map(r=>r[M.dur]),ok.map(r=>r[M.ret]));if(c<-.4)P("",`كلما طال الفيديو قل الاحتفاظ (ارتباط ${c.toFixed(2)}). اقطع الأجزاء البطيئة.`)}}
  if(R.length<30)P("warn",`العينة صغيرة (${R.length} فيديو): النتائج إشارات أولية، تأكد بعد 30 فيديو على الأقل.`);
  if(R.length<15){const keep=recs.filter(r=>/انفجرت|العينة|محتواه|عنوانها/.test(r[1]));recs.length=0;recs.push(...keep);
    const t=sorted0(R);if(t&&M.title)recs.unshift(["ok",`حاليا ${fmt(t.v/(tot||1)*100)}% من كل مشاهداتك جاءت من فيديو واحد: «${t.r[M.title]}». ركّز على فهم سبب نجاحه (الموضوع، أول ثانيتين، وقت النشر) وكرّره بدل التخمين من أرقام متقاربة.`]);
    recs.push(["warn","عدد الفيديوهات قليل جدا لتحليل أنماط (أفضل ساعة أو موضوع). التوصيات الإحصائية الكاملة تظهر تلقائيا بعد 15 فيديو أو أكثر."])}
  S.recs=recs;$("vrec").innerHTML=recs.map(([k,t],i)=>`<div class="ins ${k}"><b>${i+1}.</b> ${esc(t)}</div>`).join("");
  // top/bottom
  const sorted=[...R].sort((a,b)=>V(b)-V(a));const tb=rs=>"<tr><th>العنوان</th><th>المشاهدات</th></tr>"+rs.map(r=>`<tr><td>${esc(r[M.title||S.cols[0]])}</td><td>${fmt(V(r))}</td></tr>`).join("");
  $("vtop").innerHTML=tb(sorted.slice(0,5));$("vbot").innerHTML=tb(sorted.slice(-5).reverse());
  const opts=sorted.map((r,i)=>`<option value="${S.rows.indexOf(r)}">${esc(r[M.title||S.cols[0]])} (${fmt(V(r))})</option>`).join("");
  $("cmpA").innerHTML=opts;$("cmpB").innerHTML=opts;$("cmpB").selectedIndex=Math.min(sorted.length-1,sorted.length-1);
  S.vsave={kp,recs}
}
function sorted0(R){const M=S.V;let b=null;R.forEach(r=>{if(!b||r[M.views]>b.v)b={r,v:r[M.views]}});return b}
function compare(){
  const M=S.V;const a=S.rows[+$("cmpA").value],b=S.rows[+$("cmpB").value];const keys=[["views","المشاهدات"],["likes","الإعجابات"],["comments","التعليقات"],["impr","الظهور"],["ctr","نسبة النقر"],["ret","نسبة المشاهدة"],["dur","المدة"],["hour","ساعة النشر"],["platform","المنصة"],["topic","الموضوع"]].filter(k=>M[k[0]]);
  let h=`<table><tr><th></th><th>${esc(a[M.title||S.cols[0]])}</th><th>${esc(b[M.title||S.cols[0]])}</th></tr>`+keys.map(([k,n])=>`<tr><td>${n}</td><td>${fmt(a[M[k]])}</td><td>${fmt(b[M[k]])}</td></tr>`).join("")+"</table>";
  const d=[];if(M.ctr&&M.ret){if(a[M.ctr]>b[M.ctr])d.push("الأول أقوى في جذب النقر")}
  $("cmpOut").innerHTML=h+(a[M.views]&&b[M.views]?`<div class="ins">الأول ${(a[M.views]/(b[M.views]||1)).toFixed(1)}× مشاهدات الثاني.</div>`:"")}

/* ---------- export ---------- */
function exportXlsx(){
  const wb=XLSX.utils.book_new();
  const data=S.rows.map(r=>{const o={};S.cols.forEach(c=>o[c]=r[c] instanceof Date?r[c].toISOString().slice(0,10):r[c]);return o});
  XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(data),"البيانات النظيفة");
  const prof=S.cols.map(c=>{const v=colVals(c);const t=S.types[c];return{العمود:c,النوع:t,فراغات:S.rows.length-v.length,مختلف:new Set(v.map(String)).size,الأدنى:t==="num"?Math.min(...v):"",الوسيط:t==="num"?median(v):"",المتوسط:t==="num"?mean(v):"",الأعلى:t==="num"?Math.max(...v):""}});
  XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(prof),"وصف الأعمدة");
  const ins=[...S.insights.map(i=>({النوع:"نتيجة",النص:i[1]})),...S.recs.map(i=>({النوع:"توصية",النص:i[1]}))];
  XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(ins),"النتائج والتوصيات");
  XLSX.writeFile(wb,"تقرير-تحليل.xlsx")}
function dl(name,txt,type){const a=document.createElement("a");a.href=URL.createObjectURL(new Blob(["\ufeff"+txt],{type}));a.download=name;a.click()}

/* ---------- wiring ---------- */
$("drop").onclick=()=>$("file").click();
$("file").onchange=e=>e.target.files[0]&&readFile(e.target.files[0]);
$("drop").ondragover=e=>{e.preventDefault();$("drop").classList.add("over")};
$("drop").ondragleave=()=>$("drop").classList.remove("over");
$("drop").ondrop=e=>{e.preventDefault();$("drop").classList.remove("over");e.dataTransfer.files[0]&&readFile(e.dataTransfer.files[0])};
$("btnClean").onclick=clean;$("oOut").onchange=genericCharts;
$("btnAsk").onclick=ask;$("q").onkeydown=e=>e.key==="Enter"&&ask();
$("btnCmp").onclick=compare;$("btnXlsx").onclick=exportXlsx;$("btnPdf").onclick=()=>window.print();
$("btnCsv").onclick=()=>dl("clean.csv",Papa.unparse(S.rows.map(r=>{const o={};S.cols.forEach(c=>o[c]=r[c] instanceof Date?r[c].toISOString().slice(0,10):r[c]);return o})),"text/csv");
const sample=f=>fetch(f).then(r=>r.text()).then(t=>load(Papa.parse(t,{header:true,skipEmptyLines:true}).data,f)).catch(()=>alert("افتح الصفحة عبر خادم محلي لتحميل العينة، أو ارفع الملف يدويا"));
$("btnSample").onclick=()=>sample("sample_sales.csv");$("btnVid").onclick=()=>sample("sample_videos.csv");

$("btnReal").onclick=()=>loadReal();
function loadReal(){
  fetch("data/videos.csv?"+Date.now()).then(r=>{if(!r.ok)throw 0;return r.text()}).then(t=>{
    load(Papa.parse(t.replace(/^\ufeff/,""),{header:true,skipEmptyLines:true}).data,"قنواتي الحقيقية");
    fetch("data/meta.json?"+Date.now()).then(r=>r.json()).then(m=>{$("fname").textContent="قنواتي الحقيقية · آخر تحديث "+m.updated}).catch(()=>{});
  }).catch(()=>{});
}
loadReal();

/* ---------- Facebook vs YouTube ---------- */
const FM={title:/عنوان|title|caption|text|post|منشور|وصف/i,views:/مشاهد|views|plays/i,impr:/ظهور|impression|reach|وصول/i,likes:/اعجاب|إعجاب|like|reaction|تفاعل/i,comments:/تعليق|comment/i,date:/تاريخ|date/i,time:/وقت|time|ساعة|hour/i};
function fbMap(cols){const m={},u=new Set();for(const k of ["title","views","impr","likes","comments","date","time"]){const c=cols.find(c=>!u.has(c)&&FM[k].test(c));if(c){m[k]=c;u.add(c)}}return m}
const ORD={"الاولي":1,"الثانيه":2,"الثالثه":3,"الرابعه":4,"الخامسه":5};
const epOf=t=>{const raw=String(t).replace(/[٠-٩]/g,d=>AR_DIG.indexOf(d));let m=raw.match(/(?:الحلقه|الحلقة|episode|ep\.?)\s*(\d+)/i);if(m)return +m[1];
  m=norm(raw).match(/الحلقه\s+(الاولي|الثانيه|الثالثه|الرابعه|الخامسه)/);if(m)return ORD[m[1]];m=norm(raw).match(/(\d+)\s*(?:من|فى|في)?\s*بدايه التاريخ/);return null};
const toks=t=>new Set(norm(t).replace(/[^\u0600-\u06FFa-z0-9\s]/g," ").split(/\s+/).filter(w=>w.length>2&&!["الحلقه","بدايه","التاريخ","shorts"].includes(w)));
function jac(a,b){let i=0;a.forEach(x=>b.has(x)&&i++);return i/(a.size+b.size-i||1)}
function renderFB(fbRows){
  const card=$("fbcard");if(!fbRows||!fbRows.length||!S.V){card.classList.add("hide");return}
  const cols=Object.keys(fbRows[0]);const F=fbMap(cols);if(!F.title||!F.views){card.classList.add("hide");return}
  card.classList.remove("hide");const M=S.V;const ytAll=S.rows.filter(r=>r[M.title]&&r[M.views]!=="");
  const fb=fbRows.map(r=>({t:String(r[F.title]||"").trim(),v:num(r[F.views]),i:F.impr?num(r[F.impr]):NaN,l:F.likes?num(r[F.likes]):NaN,c:F.comments?num(r[F.comments]):NaN,d:F.date?r[F.date]:""})).filter(x=>x.t&&!isNaN(x.v));
  const used=new Set();const pairs=[];const fbOnly=[];
  for(const f of fb){let best=null,bs=0;const fe=epOf(f.t),ft=toks(f.t);
    for(const y of ytAll){if(used.has(y))continue;const ye=epOf(y[M.title]);let sc=0;
      if(fe!=null&&ye!=null&&/تاريخ/.test(norm(f.t))&&/تاريخ/.test(norm(y[M.title])))sc=fe===ye?1:0;else sc=jac(ft,toks(y[M.title]));
      if(sc>bs){bs=sc;best=y}}
    if(best&&bs>=.5){used.add(best);pairs.push({f,y:best})}else fbOnly.push(f)}
  const ytOnly=ytAll.filter(y=>!used.has(y));
  $("fbsrc").textContent=`${fb.length} منشور فيسبوك · ${pairs.length} مطابق`;
  const sf=pairs.reduce((a,p)=>a+p.f.v,0),sy=pairs.reduce((a,p)=>a+p.y[M.views],0);
  $("fbsum").innerHTML=pairs.length?`<div class="ins ${sf>sy?"warn":"ok"}">على نفس الحلقات (${pairs.length}): فيسبوك <b>${fmt(sf)}</b> مشاهدة مقابل يوتيوب <b>${fmt(sy)}</b>${sy?` (الفرق ${(sf/sy).toFixed(1)}×)`:""}.</div>`:'<div class="ins warn">لم أستطع مطابقة أي منشور فيسبوك مع فيديو يوتيوب بالعنوان.</div>';
  const rows=[...pairs.map(p=>({t:p.y[M.title],f:p.f.v,y:p.y[M.views],fi:p.f.i,fl:p.f.l,yl:M.likes?p.y[M.likes]:NaN})),...fbOnly.map(f=>({t:/no text content/i.test(f.t)?"منشور فيسبوك بدون نص ("+(f.d||"")+")":f.t,f:f.v,y:null,fi:f.i,fl:f.l,yl:NaN,only:"فيسبوك فقط"}))];
  const nm=x=>x==null||x===""||isNaN(x)?"-":fmt(x);
  $("fbtab").innerHTML="<tr><th>الحلقة</th><th>فيسبوك</th><th>يوتيوب</th><th>الفرق</th><th>إعجاب فيسبوك</th><th>إعجاب يوتيوب</th></tr>"+rows.map(r=>`<tr><td>${esc(r.t)}${r.only?` <span class="tag">${r.only}</span>`:""}</td><td><b>${nm(r.f)}</b></td><td><b>${nm(r.y)}</b></td><td>${r.y?(r.f/r.y).toFixed(1)+"×":"-"}</td><td>${nm(r.fl)}</td><td>${nm(r.yl)}</td></tr>`).join("");
  (S.fbch||[]).forEach(c=>c.destroy());S.fbch=[];$("fbchart").innerHTML='<div class="chart"><h3>المشاهدات لكل حلقة: فيسبوك مقابل يوتيوب</h3><canvas></canvas></div>';
  const pr=rows.filter(r=>r.y!=null);
  S.fbch.push(new Chart($("fbchart").querySelector("canvas"),{type:"bar",data:{labels:pr.map(r=>{const e=epOf(r.t);return e?"حلقة "+e:r.t.slice(0,14)}),datasets:[{label:"فيسبوك",data:pr.map(r=>r.f),backgroundColor:"#2563eb"},{label:"يوتيوب",data:pr.map(r=>r.y),backgroundColor:"#dc2626"}]},options:{animation:false}}));
  S.fbSummary={pairs:pairs.length,sf,sy};
}
function loadFB(){fetch("data/facebook.csv?"+Date.now()).then(r=>{if(!r.ok)throw 0;return r.text()}).then(t=>{S.fbRows=Papa.parse(t.replace(/^\ufeff/,""),{header:true,skipEmptyLines:true}).data.map(r=>{const o={};for(const k in r)o[k.trim()]=r[k];return o});renderFB(S.fbRows)}).catch(()=>{})}
$("btnReal").onclick=()=>{loadReal();setTimeout(loadFB,1000)};setTimeout(loadFB,1200);
