(function(){var u=["xlsx.full.min.js","https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js","https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"],i=0;function n(){if(window.XLSX||i>=u.length)return;var s=document.createElement("script");s.src=u[i++];s.onload=function(){if(!window.XLSX)n()};s.onerror=n;document.head.appendChild(s)}n()})();
"use strict";
const T={
en:{title:"Spreadsheet Data Quality Checker",tag:"Audit Excel and CSV files and catch errors before they reach your reports",user:"Workspace name",drop:"Choose a file (xlsx / xls / csv) or drop it here",rules:"Validation rules (one per line)",rulesPh:"Discount %: 0..100\nQuantity: required\nOrder date < Delivery date\nif country = UAE then currency = AED\nstatus in paid, pending, cancelled\ntotal = qty * price",factor:"Outlier limit (× median)",score:"Data quality",sheets:"Sheets",rows:"Rows",cols:"Columns",issues:"Issues",all:"All",search:"Search…",sheet:"Sheet",cell:"Cell",type:"Type",msg:"Issue",more:"Show more",none:"✅ No issues found",hist:"Your scan history (stored on this device)",clear:"Clear history",noHist:"No history yet",cmp:"Compare two files (before / after transfer)",cmpA:"Before",cmpB:"After",cmpRun:"Compare",export:"Export CSV",big:"File is over the {0} MB limit for this device; split it or use a more powerful device",err:"Could not read the file",work:"Analyzing…",done:"Scan complete",
t:{outlier:"Outlier",manual:"Manual",formula:"Formula",date:"Date",order:"Order",rule:"Rule",empty:"Empty",dup:"Duplicate",mixed:"Mixed type",missing:"Missing"},
m:{outlier:"Cell {0} in “{1}” is {2}, more than {4}× the median ({3})",manual:"Cell {0} looks hand-typed while the rest of “{1}” are formulas",formula:"Cell {0} uses {2}, which differs from the pattern of “{1}”",date:"Cell {0} in “{1}” has an implausible date: {2}",order:"Cell {0}: “{1}” is before “{2}”",rule:"Cell {0}: value {2} is outside the allowed range ({3}..{4}) in “{1}”",empty:"Cell {0} is empty but “{1}” is required",dup:"Row {0} duplicates row {1}",mixed:"Cell {0} in “{1}” is text among numbers",missing:"Column “{0}”: {1}% of cells are empty"},
c:{rows:"Row count: {0} → {1}",cols:"Column count: {0} → {1}",head:"Header of column {0}: “{1}” → “{2}”",sum:"Sum of “{0}”: {1} → {2}",cell:"Cell {0}: {1} → {2}",ok:"✅ The files match"}},
};
const $=id=>document.getElementById(id);
const fmt=(s,a)=>s.replace(/\{(\d)\}/g,(_,i)=>a[+i]);
const sget=(k,d)=>{try{const v=localStorage.getItem(k);return v===null?d:v}catch(e){return d}};
const sset=(k,v)=>{try{localStorage.setItem(k,v)}catch(e){}};

const X={
en:{h1:"Catch spreadsheet errors before they reach your reports",sub:"Upload an Excel or CSV file and get an instant quality score, with every suspicious cell located and explained.",f1:"Excel and CSV files",f2:"Custom validation rules",f3:"Before / after comparison",up:"Check a file",hist:"Recent scans",polLink:"Privacy & Terms",accept:"Got it",polTitle:"Privacy & Terms of Use",polDate:"Last updated: December 2026",pbText:"We don’t upload your files. Your scan history stays in your browser. Results are automated and provided as is.",polMore:"Full policy"},
};
for(const k in X)Object.assign(T[k],X[k]);
Object.assign(T.en,{err:"Could not read the file. It may be password-protected or damaged.",libErr:"A required component failed to load. Check your connection and reload the page.",badType:"Please choose an .xlsx, .xls or .csv file.",cta:"Check a file"});
T.en.t.big="Too large";T.en.m.big="Sheet “{0}” is too large to analyze in the browser and was skipped";
Object.assign(T.en.t,{dupid:"Duplicate ID",calc:"Calculation",allowed:"Not allowed",format:"Format",chrono:"Date order",contra:"Contradiction",illogical:"Illogical value",logic:"Logic conflict",rulelogic:"Logic rule",email:"Email",baddate:"Invalid date",datefmt:"Date format",neg:"Negative",age:"Age",blank:"Missing value",notnum:"Not a number",badcat:"Invalid value"});
Object.assign(T.en.m,{dupid:"Cell {0}: ID “{2}” in “{1}” is already used in cell {3}",calc:"Cell {0}: {1} is wrong, {2} should give {3}",allowed:"Cell {0}: “{1}” is not an allowed value for “{2}” (allowed: {3})",format:"Cell {0}: “{1}” is written differently from the rest of the column",chrono:"Cell {0}: “{2}” ({1}) is earlier than “{3}”",contra:"Cell {0}: age {1} contradicts “{2}” (expected about {3})",illogical:"Cell {0}: {1} is not a logical value for “{2}”",logic:"Cell {0}: currency “{1}” does not match “{2}” (expected {3})",rulelogic:"Cell {0}: value “{1}” breaks the rule: if {2} = {3}, expected {4}",email:"Cell {0} in “{1}” is not a valid email: {2}",baddate:"Cell {0} in “{1}” is not a real date: {2}",datefmt:"Cell {0} in “{1}” uses a different date format: {2}",neg:"Cell {0} in “{1}” is negative: {2}",age:"Cell {0} in “{1}” is an implausible age: {2}",blank:"Cell {0} in “{1}” is empty",notnum:"Cell {0} in “{1}” should be a number: {2}",badcat:"Cell {0} in “{1}” has an unexpected value: {2}"});
const P={
en:[["Your files stay on your device","This site checks your spreadsheets entirely inside your web browser. Your files, and the data in them, are not uploaded to, sent to, or stored on our servers."],
["What is saved on your device","To work properly, the site saves a few items in your browser’s local storage: a note that you have seen this notice, and a history of your recent scans (file name, date, quality score and number of issues). File contents are never saved. You can clear the history with the “Clear history” button, or by clearing the site data in your browser."],
["Visit statistics and technical services","We may count visits using Cloudflare Web Analytics, which does not use cookies and does not track individual visitors. Our hosting provider, and the content delivery network that serves the spreadsheet-reading library (cdnjs), may process technical data such as your IP address when the page loads."],
["No accounts, no selling of data","There are no accounts on this site. We do not sell or share personal data, and we do not use your files for advertising or to train any model."],
["Accuracy and responsibility","Results are produced by automated rules and may miss errors or flag data that is correct. This site is provided “as is”, without warranties of any kind. Please verify important results yourself. You are responsible for your data and for any decisions made using the results. Do not upload files that you do not have the right to use."]],
};
function renderPolicy(){
  const L=T[lang],b=$("polB");
  $("polT").textContent=L.polTitle;b.textContent="";
  (P[lang]||P.en).forEach(([h,t])=>{
    const e=document.createElement("h3");e.textContent=h;
    const p=document.createElement("p");p.textContent=t;b.append(e,p);
  });
  const d=document.createElement("p");d.className="mut";d.style.marginTop="14px";d.textContent=L.polDate;b.append(d);
}
function openPolicy(){renderPolicy();showBar();$("pbd").classList.remove("hide")}
let lang="en",last=null,filt="all",shown=100;
if(!T[lang])lang="en";

function applyLang(){
  const L=T[lang];
  document.documentElement.lang="en";
  document.querySelectorAll("[data-i]").forEach(e=>{e.textContent=L[e.dataset.i]});
  document.querySelectorAll("[data-p]").forEach(e=>{e.placeholder=L[e.dataset.p]});
  if(last)render();renderHist();renderPolicy();
}

const tick=()=>new Promise(r=>setTimeout(r));
let lastT=0;const maybeTick=async()=>{const n=performance.now();if(n-lastT>40){await tick();lastT=performance.now()}};
const prog=(p,t)=>{$("pg").style.width=p+"%";$("st").textContent=t||""};
const colL=n=>{let t="";n++;while(n>0){const m=(n-1)%26;t=String.fromCharCode(65+m)+t;n=Math.floor((n-1)/26)}return t};
const REF=/(?<![A-Za-z_.\d])\$?([A-Z]{1,3})\$?(\d+)(?![\d(A-Za-z_])/g;
const relPat=(f,r,c)=>f.slice(0,4000).replace(/(?:'[^']*'|[A-Za-z_][\w.]*)!/g,"S!").replace(REF,(_,cl,rw)=>"C["+(XLSX.utils.decode_col(cl)-c)+"]R["+(+rw-1-r)+"]");
const isNum=v=>typeof v==="number"&&isFinite(v);
const dstr=d=>d.toISOString().slice(0,10);

const MOBILE=/Android|iPhone|iPad|iPod|Mobi/i.test(navigator.userAgent)||matchMedia("(pointer:coarse)").matches;
const MAXMB=MOBILE?40:150,MAXCSV=MOBILE?300:2048;
async function readFile(f){
  if(f.size>MAXMB*1048576)throw new Error("big:"+MAXMB);
  const buf=await f.arrayBuffer();
  return XLSX.read(buf,{type:"array",cellFormula:true,cellDates:true});
}
function parseRules(txt){
  const R={cols:new Map(),req:new Set(),ord:[]};
  txt.split("\n").slice(0,200).forEach(l=>{
    l=l.trim();if(!l)return;
    const w=l.match(/^if\s+(.+?)\s*=\s*(.+?)\s+then\s+(.+?)\s*=\s*(.+)$/i);if(w){(R.iff||(R.iff=[])).push(w.slice(1,5));return}
    if(!/[<:]/.test(l)){
      const c=l.match(/^(.+?)\s*=\s*(.+?)\s*(\*|\+|\/|\s-\s)\s*(.+)$/);if(c){(R.calc||(R.calc=[])).push([c[1],c[2],c[3].trim(),c[4]]);return}
      const n=l.match(/^(.+?)\s+in\s+(.+)$/i);if(n){(R.allow||(R.allow=[])).push([n[1],n[2].split(/[,،]/).map(x=>x.trim()).filter(Boolean)]);return}
    }
    if(l.includes("<")){const [a,b]=l.split("<");R.ord.push([a.trim(),b.trim()]);return}
    const i=l.lastIndexOf(":");if(i<1)return;
    const k=l.slice(0,i).trim(),v=l.slice(i+1).trim();
    if(/^required$/i.test(v))R.req.add(k);
    else{const m=v.match(/^(-?\d+(?:\.\d+)?)?\s*\.\.\s*(-?\d+(?:\.\d+)?)?$/);if(m)R.cols.set(k,[m[1]===undefined?null:+m[1],m[2]===undefined?null:+m[2]])}
  });
  return R;
}

async function analyze(wb,R,factor,isCsv){
  const out=[];let rows=0,cols=0,total=wb.SheetNames.length;
  const add=(sheet,cell,type,p)=>{if(out.length<5000)out.push({sheet,cell,type,p});else out.over=true;};
  for(let s=0;s<total;s++){
    const name=wb.SheetNames[s],ws=wb.Sheets[name];
    if(!ws||!ws["!ref"])continue;
    const rg=XLSX.utils.decode_range(ws["!ref"]);
    if((rg.e.r-rg.s.r+1)*(rg.e.c-rg.s.c+1)>25e6){add(name,"A1","big",[name]);continue}
    const a=XLSX.utils.sheet_to_json(ws,{header:1,raw:true,defval:null,blankrows:true});
    const n=a.length,w=rg.e.c-rg.s.c+1;rows+=Math.max(0,n-1);cols+=w;
    const hd=[],byName=new Map();
    for(let j=0;j<w;j++){const h=a[0]&&a[0][j]!=null?String(a[0][j]):colL(rg.s.c+j);hd.push(h);byName.set(h,j)}
    const addr=(i,j)=>colL(rg.s.c+j)+(rg.s.r+i+1);
    for(let j=0;j<w;j++){
      prog(Math.round((s+j/w)/total*90),T[lang].work);await maybeTick();
      const h=hd[j],fs=[];let empty=0,nums=[],strs=[],dates=[];
      for(let i=1;i<n;i++){
        const v=a[i]?a[i][j]:null;
        let f=null;
        if(!isCsv){const c=ws[XLSX.utils.encode_cell({r:rg.s.r+i,c:rg.s.c+j})];if(c&&c.f)f=c.f}
        if(f){fs.push([i,f]);continue}
        if(v===null||v===""){empty++;continue}
        if(isNum(v))nums.push([i,v]);
        else if(v instanceof Date)dates.push([i,v]);
        else strs.push(i);
      }
      const filled=n-1-empty;
      if(n>1&&empty/(n-1)>0.3&&empty<n-1)add(name,colL(rg.s.c+j),"missing",[h,Math.round(empty/(n-1)*100)]);
      if(R.req.has(h))for(let i=1;i<n;i++){const v=a[i]?a[i][j]:null;if(v===null||v==="")add(name,addr(i,j),"empty",[addr(i,j),h])}
      // outliers
      if(nums.length>=5){
        const arr=Float64Array.from(nums,x=>x[1]).sort();const med=arr[arr.length>>1];
        if(med>0)for(const [i,v] of nums)if(v>factor*med)add(name,addr(i,j),"outlier",[addr(i,j),h,v,med,factor]);
      }
      // rules
      const rr=R.cols.get(h);
      if(rr)for(const [i,v] of nums)if((rr[0]!==null&&v<rr[0])||(rr[1]!==null&&v>rr[1]))add(name,addr(i,j),"rule",[addr(i,j),h,v,rr[0]===null?"…":rr[0],rr[1]===null?"…":rr[1]]);
      // mixed
      if(nums.length&&strs.length&&Math.min(nums.length,strs.length)/filled<0.1){
        const minor=strs.length<nums.length?strs:nums.map(x=>x[0]);
        minor.slice(0,20).forEach(i=>add(name,addr(i,j),"mixed",[addr(i,j),h]));
      }
      // formulas
      if(fs.length>=3&&fs.length/filled>=0.6){
        const fi=new Set(fs.map(x=>x[0]));
        for(let i=1;i<n;i++){const v=a[i]?a[i][j]:null;if(v!==null&&v!==""&&!fi.has(i))add(name,addr(i,j),"manual",[addr(i,j),h])}
        const cnt=new Map(),pats=fs.map(([i,f])=>{const p=relPat(f,rg.s.r+i,rg.s.c+j);cnt.set(p,(cnt.get(p)||0)+1);return [i,f,p]});
        let best=null,bc=0;cnt.forEach((c,p)=>{if(c>bc){bc=c;best=p}});
        pats.forEach(([i,f,p])=>{if(p!==best)add(name,addr(i,j),"formula",[addr(i,j),h,"="+f])});
      }
      // dates
      if(dates.length&&dates.length/filled>0.6){
        const max=Date.now()+5*365*864e5;
        dates.forEach(([i,d])=>{const y=d.getFullYear();if((y>=1900&&y<1990)||d.getTime()>max)add(name,addr(i,j),"date",[addr(i,j),h,dstr(d)])});
      }
    }
    // date order rules
    for(const [x,y] of R.ord){
      const jx=byName.get(x),jy=byName.get(y);if(jx===undefined||jy===undefined)continue;
      for(let i=1;i<n;i++){const dx=a[i]&&a[i][jx],dy=a[i]&&a[i][jy];if(dx instanceof Date&&dy instanceof Date&&dy<dx)add(name,addr(i,jy),"order",[addr(i,jy),y,x])}
    }
    // duplicates
    const seen=new Map();
    for(let i=1;i<n;i++){
      const r=a[i];if(!r||r.every(v=>v===null||v===""))continue;
      const k=h53(JSON.stringify(r));
      if(seen.has(k))add(name,"A"+(rg.s.r+i+1),"dup",[rg.s.r+i+1,seen.get(k)]);else seen.set(k,rg.s.r+i+1);
      if(i%50000===0)await tick();
    }
  }
  const pen=out.length/Math.max(1,rows*Math.max(1,cols))*1000;
  return {out,rows,cols,sheets:total,score:Math.max(0,Math.round(100-Math.min(100,pen))),over:!!out.over};
}

/* streaming CSV: the file is never fully loaded in memory */
async function streamCsv(file,onRow,onProg){
  const CH=1048576;
  const head=new TextDecoder().decode(new Uint8Array(await file.slice(0,65536).arrayBuffer()));
  const dec=new TextDecoder(head.slice(0,-4).includes("\ufffd")?"windows-1256":"utf-8");
  let row=[],f="",q=false,pq=false,d=null;
  const endRow=()=>{row.push(f);f="";const r=row;row=[];onRow(r)};
  const feed=s=>{
    if(d===null&&s){const h=s.split("\n")[0];d=[",",";","\t"].map(c=>[h.split(c).length,c]).sort((x,y)=>y[0]-x[0])[0][1]}
    for(let k=0;k<s.length;k++){
      const ch=s[k];
      if(pq){pq=false;if(ch==='"'){f+='"';q=true;continue}}
      if(q){if(ch==='"'){q=false;pq=true}else f+=ch;continue}
      if(ch==='"'&&f==="")q=true;
      else if(ch===d){row.push(f);f=""}
      else if(ch==="\n")endRow();
      else if(ch!=="\r")f+=ch;
    }
  };
  for(let off=0;off<file.size;off+=CH){
    feed(dec.decode(new Uint8Array(await file.slice(off,off+CH).arrayBuffer()),{stream:true}));
    onProg(Math.min(1,(off+CH)/file.size));
  }
  feed(dec.decode());
  if(f!==""||row.length)endRow();
}
const h53=s=>{let a=0xdeadbeef,b=0x41c6ce57;for(let i=0;i<s.length;i++){const c=s.charCodeAt(i);a=Math.imul(a^c,2654435761);b=Math.imul(b^c,1597334677)}a=Math.imul(a^(a>>>16),2246822507)^Math.imul(b^(b>>>13),3266489909);b=Math.imul(b^(b>>>16),2246822507)^Math.imul(a^(a>>>13),3266489909);return 4294967296*(2097151&b)+(a>>>0)};
async function analyzeCsv(file,R,factor){
  const out=[];let over=false,hd=null,st=[],rows=0,ri=0,ordI=[];
  const add=(cell,type,p)=>{if(out.length<5000)out.push({sheet:file.name,cell,type,p});else over=true};
  const NUM=/^-?\d+(\.\d+)?([eE][+-]?\d+)?$/,ISO=/^\d{4}-\d{2}-\d{2}/,maxY=new Date().getFullYear()+5,seen=new Map();
  await streamCsv(file,row=>{
    ri++;
    if(ri===1){hd=row.map((h,j)=>h||colL(j));st=hd.map(h=>({e:0,n:0,res:[],rr:R.cols.get(h),req:R.req.has(h),med:0}));ordI=R.ord.map(([x,y])=>[hd.indexOf(x),hd.indexOf(y),y]).filter(z=>z[0]>=0&&z[1]>=0);return}
    if(row.length===1&&row[0]==="")return;
    rows++;
    for(let j=0;j<hd.length;j++){
      const v=row[j],s=st[j],c=colL(j)+ri;
      if(v===undefined||v===""){s.e++;if(s.req)add(c,"empty",[c,hd[j]]);continue}
      if(NUM.test(v)){const x=+v;s.n++;
        if(s.res.length<20000)s.res.push(x);else{const k=Math.floor(Math.random()*s.n);if(k<20000)s.res[k]=x}
        if(s.rr&&((s.rr[0]!==null&&x<s.rr[0])||(s.rr[1]!==null&&x>s.rr[1])))add(c,"rule",[c,hd[j],x,s.rr[0]===null?"…":s.rr[0],s.rr[1]===null?"…":s.rr[1]]);
      }else if(ISO.test(v)){const y=+v.slice(0,4);if(y<1990||y>maxY)add(c,"date",[c,hd[j],v.slice(0,10)])}
    }
    for(const [a,b,y] of ordI){const x=row[a],z=row[b];if(x&&z&&ISO.test(x)&&ISO.test(z)&&z.slice(0,10)<x.slice(0,10))add(colL(b)+ri,"order",[colL(b)+ri,y,hd[a]])}
    if(seen.size<1e6){const k=h53(row.join("\u0001"));if(seen.has(k))add("A"+ri,"dup",[ri,seen.get(k)]);else seen.set(k,ri)}
  },q=>prog(Math.round(q*50),T[lang].work));
  if(!hd)throw new Error("empty");
  st.forEach((s,j)=>{
    if(rows&&s.e/rows>0.3&&s.e<rows)add(colL(j),"missing",[hd[j],Math.round(s.e/rows*100)]);
    if(s.n>=5){const a=Float64Array.from(s.res).sort();s.med=a[a.length>>1]}
  });
  const cand=st.map((s,j)=>s.n>=5&&s.med>0?j:-1).filter(j=>j>=0);
  if(cand.length){let r2=0;
    await streamCsv(file,row=>{r2++;if(r2===1)return;for(const j of cand){const v=row[j];if(v&&NUM.test(v)){const x=+v;if(x>factor*st[j].med){const c=colL(j)+r2;add(c,"outlier",[c,hd[j],x,st[j].med,factor])}}}},q=>prog(50+Math.round(q*48),T[lang].work));
  }
  const cols=hd.length,pen=out.length/Math.max(1,rows*Math.max(1,cols))*1000;
  return {out,rows,cols,sheets:1,score:Math.max(0,Math.round(100-Math.min(100,pen))),over};
}
const cellKey=c=>{const m=/^([A-Z]+)(\d+)$/.exec(c);if(!m)return 0;let n=0;for(const ch of m[1])n=n*26+ch.charCodeAt(0)-64;return (+m[2])*20000+n};
const sortOut=o=>o.sort((a,b)=>a.sheet<b.sheet?-1:a.sheet>b.sheet?1:cellKey(a.cell)-cellKey(b.cell));
const CUR={AED:"uae|united arab emirates|emirates|dubai|abu dhabi|sharjah|الإمارات|دبي|أبوظبي|أبو ظبي|الشارقة|dirham|درهم إماراتي|د.إ",SAR:"saudi arabia|saudi|ksa|riyadh|jeddah|السعودية|الرياض|جدة|ريال سعودي|ر.س",QAR:"qatar|doha|قطر|الدوحة|ريال قطري",KWD:"kuwait|الكويت|دينار كويتي",BHD:"bahrain|manama|البحرين|المنامة|دينار بحريني",OMR:"oman|muscat|عمان|مسقط|ريال عماني",EGP:"egypt|cairo|مصر|القاهرة|جنيه مصري",JOD:"jordan|amman|الأردن|عمّان|دينار أردني",MAD:"morocco|المغرب|درهم مغربي",USD:"united states|usa|us|new york|أمريكا|الولايات المتحدة|دولار|$",EUR:"germany|france|italy|spain|netherlands|berlin|paris|rome|madrid|ألمانيا|فرنسا|إيطاليا|إسبانيا|يورو|€",GBP:"united kingdom|uk|england|london|بريطانيا|لندن|£",INR:"india|mumbai|delhi|الهند",JPY:"japan|tokyo|اليابان",CNY:"china|beijing|shanghai|الصين",TRY:"turkey|türkiye|istanbul|تركيا",CAD:"canada|toronto|كندا",AUD:"australia|sydney|أستراليا",CHF:"switzerland|zurich|سويسرا"};
const norm=v=>v===null||v===undefined?"":String(v).trim().toLowerCase();
const CURMAP=new Map();for(const k in CUR){CURMAP.set(k.toLowerCase(),k);CUR[k].split("|").forEach(n=>CURMAP.set(n,k))}
const shapeOf=s=>s.replace(/[A-Za-z\u0600-\u06FF]/g,"A").replace(/\d/g,"9");
const toNum=v=>{if(typeof v==="number")return v;const t=norm(v).replace(/,/g,"");return /^-?\d+(\.\d+)?$/.test(t)?+t:null};
const toTime=v=>{if(v instanceof Date)return v.getTime();const t=norm(v);let m=t.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/),y,mo,d;if(m){y=+m[1];mo=+m[2];d=+m[3]}else if((m=t.match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{4})$/))){d=+m[1];mo=+m[2];y=+m[3]}else return null;const x=new Date(Date.UTC(y,mo-1,d));return x.getUTCMonth()===mo-1&&x.getUTCDate()===d?x.getTime():null};
const PAIRS=[[/order|الطلب/,/deliver|ship|التسليم|الشحن/],[/start|begin|البداية|البدء/,/end|finish|النهاية|الانتهاء/],[/check.?in/,/check.?out/],[/created|opened/,/closed|resolved|completed/],[/birth|dob|الميلاد/,/join|hire|register|التوظيف|الانضمام|التسجيل/]];
function crossChecker(hd,R,add){
  const low=hd.map(norm),find=(re,not)=>low.findIndex((h,j)=>re.test(h)&&!(not&&not.test(h))&&j>=0),col=n=>low.indexOf(norm(n));
  const calc=(R.calc||[]).map(([t,a,op,b])=>[col(t),col(a),op,col(b),a+" "+op+" "+b]).filter(x=>x[0]>=0&&x[1]>=0&&x[3]>=0);
  const allow=(R.allow||[]).map(([c,l])=>[col(c),new Set(l.map(norm)),l.join(", ")]).filter(x=>x[0]>=0);
  const tot=find(/total|الإجمالي|المجموع/,/sub/),qty=find(/qty|quantity|الكمية/),price=find(/price|سعر|السعر/,/total/),disc=find(/discount|الخصم/),tax=find(/tax|vat|الضريبة/);
  const auto=tot>=0&&qty>=0&&price>=0&&!calc.some(x=>x[0]===tot);
  const pairs=[];for(const [a,b] of PAIRS){const i=find(a,/status|by|id/),j=find(b,/status|by|id/);if(i>=0&&j>=0&&i!==j&&!R.ord.some(([x,y])=>col(x)===i&&col(y)===j))pairs.push([i,j])}
  const birth=find(/birth|dob|الميلاد/),age=find(/(^|[^a-z])age([^a-z]|$)|العمر/);
  return (row,cellOf)=>{
    const put=(j,type,extra)=>{const c=cellOf(j);add(c,type,[c,String(row[j]??""),...extra])};
    for(const [j,set,shown] of allow)if(norm(row[j])&&!set.has(norm(row[j])))put(j,"allowed",[hd[j],shown]);
    for(const [t,a,op,b,text] of calc){const x=toNum(row[a]),y=toNum(row[b]),z=toNum(row[t]);if(x===null||y===null||z===null)continue;const e=op==="*"?x*y:op==="+"?x+y:op==="-"?x-y:x/y;if(isFinite(e)&&Math.abs(e-z)>Math.max(0.011,Math.abs(e)*0.001))put(t,"calc",[text,+e.toFixed(2)])}
    if(auto){const q=toNum(row[qty]),pr=toNum(row[price]),z=toNum(row[tot]);
      if(q!==null&&pr!==null&&z!==null){const base=q*pr,d=disc>=0?toNum(row[disc]):null,v=tax>=0?toNum(row[tax]):null;
        const net=[base];if(d!==null)net.push(base*(1-(d<1?d:d/100)),base-d);
        const all=[...net];if(v!==null)for(const n of net)all.push(n+v,n*(1+(v<1?v:v/100)));
        if(!all.some(e=>Math.abs(e-z)<=Math.max(0.011,Math.abs(e)*0.001)))put(tot,"calc",[hd[qty]+" * "+hd[price],+base.toFixed(2)])}}
    for(const [i,j] of pairs){const a=toTime(row[i]),b=toTime(row[j]);if(a!==null&&b!==null&&b<a)put(j,"chrono",[hd[j],hd[i]])}
    if(birth>=0){const b=toTime(row[birth]);
      if(b!==null){const yrs=(Date.now()-b)/31556952000;
        if(yrs<0||yrs>120)put(birth,"illogical",[hd[birth]]);
        else if(age>=0){const g=toNum(row[age]);if(g!==null&&Math.abs(Math.floor(yrs)-g)>1)put(age,"contra",[hd[birth],Math.floor(yrs)])}}}
  };
}
function logicChecker(hd,R,add){
  const low=hd.map(norm);
  const ci=low.findIndex(h=>/currency|العملة|عملة/.test(h));
  const places=[];low.forEach((h,j)=>{if(j!==ci&&/country|region|city|location|الدولة|البلد|المنطقة|المدينة/.test(h))places.push(j)});
  const iff=(R.iff||[]).map(([a,av,b,bv])=>[low.indexOf(norm(a)),norm(av),low.indexOf(norm(b)),norm(bv),a,av]).filter(x=>x[0]>=0&&x[2]>=0);
  return (row,cellOf)=>{
    if(ci>=0){
      const cur=CURMAP.get(norm(row[ci]));
      if(cur)for(const j of places){
        const exp=CURMAP.get(norm(row[j]));
        if(exp&&exp!==cur){const c=cellOf(ci);add(c,"logic",[c,String(row[ci]),String(row[j]),exp]);break}
      }
    }
    for(const [ai,av,bi,bv,an,shown] of iff)
      if(norm(row[ai])===av&&norm(row[bi])!==bv){const c=cellOf(bi);add(c,"rulelogic",[c,String(row[bi]??""),an,shown,bv])}
  };
}
function smartChecker(hd,R,add){
  const NUMS=/^-?(\d+|\d{1,3}(,\d{3})+)(\.\d+)?$/,ISO=/^(\d{4})-(\d{1,2})-(\d{1,2})([ T].*)?$/,DMY=/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{4})$/;
  const HOLDER=/^(unknown|n\/?a|null|none|nan|undefined|tbd|\?+|-{1,3}|غير معروف)$/i;
  const AGE=/(^|[^a-z])age([^a-z]|$)|العمر/,POS=/amount|price|qty|quantity|total|salary|cost|stock|count|المبلغ|السعر|الكمية/;
  const blank=v=>v===null||v===undefined||(typeof v==="string"&&v.trim()==="");
  const P=hd.map(h=>({h:String(h),n:0,empty:0,num:0,date:0,iso:0,dmy:0,email:0,many:false,vals:new Map(),forms:new Map(),shapes:new Map(),isId:/(^|[^A-Za-z])[Ii][Dd]([^A-Za-z]|$)|[a-z](Id|ID)$|معرف|المعرف|رقم الهوية/.test(String(h)),ids:new Set(),first:new Map()}));
  return {
    see(j,v){
      const p=P[j];if(blank(v)){p.empty++;return}
      p.n++;
      if(v instanceof Date){p.date++;p.iso++;return}
      const s=String(v).trim();
      if(p.isId&&p.ids.size<1e6)p.ids.add(s);
      if(typeof v==="number"||NUMS.test(s))p.num++;
      else if(ISO.test(s)){p.date++;p.iso++}
      else if(DMY.test(s)){p.date++;p.dmy++}
      if(s.includes("@"))p.email++;
      if(p.forms.size<300||p.forms.has(String(v)))p.forms.set(String(v),(p.forms.get(String(v))||0)+1);
      if(/phone|mobile|tel\b|zip|postal|sku|code|iban|هاتف|جوال|رمز/i.test(p.h)){const sh=shapeOf(s);p.shapes.set(sh,(p.shapes.get(sh)||0)+1)}
      const k=s.toLowerCase().replace(/\s+/g," ");
      if(p.vals.has(k))p.vals.set(k,p.vals.get(k)+1);else if(p.vals.size<200)p.vals.set(k,1);else p.many=true;
    },
    finish(){
      for(const p of P){
        const h=p.h.toLowerCase(),share=x=>p.n?x/p.n:0;
        p.type=/e-?mail|البريد|بريد/.test(h)||share(p.email)>0.6?"email"
          :share(p.date)>0.6||(/date|تاريخ|dob|birth/.test(h)&&share(p.date)>=0.3)?"date"
          :share(p.num)>0.6||((AGE.test(h)||POS.test(h))&&share(p.num)>=0.3)?"num":"text";
        let rep=0;p.vals.forEach(c=>{if(c>1)rep+=c});
        p.cat=p.type==="text"&&!p.many&&/categor|status|gender|type|segment|department|الفئة|الحالة/.test(h)&&share(rep)>=0.6;
        p.filled=p.n/Math.max(1,p.n+p.empty)>=0.7;
        p.uid=p.isId&&p.ids.size/Math.max(1,Math.min(p.n,1e6))>=0.8;
        p.shapes.forEach((c,sh)=>{if(p.n>=5&&c/p.n>=0.8)p.shape=sh});
        p.canon=new Map();if(p.type==="text"&&!p.many&&p.vals.size<=30)p.forms.forEach((c,f)=>{const k=f.trim().toLowerCase().replace(/\s+/g," "),b=p.canon.get(k);if(!b||c>b[1])p.canon.set(k,[f,c])});
      }
    },
    check(j,v,cell){
      const p=P[j];
      if(blank(v)){if(p.filled&&!R.req.has(p.h))add(cell,"blank",[cell,p.h]);return}
      if(v instanceof Date)return;
      const s=String(v).trim(),h=p.h.toLowerCase(),info=[cell,p.h,s.slice(0,60)];
      if(p.uid){if(p.first.has(s))add(cell,"dupid",[...info,p.first.get(s)]);else if(p.first.size<1e6)p.first.set(s,cell)}
      if(HOLDER.test(s)){add(cell,"badcat",info);return}
      if(p.shape&&shapeOf(s)!==p.shape){add(cell,"format",info);return}
      const can=p.canon.get(s.toLowerCase().replace(/\s+/g," "));
      if(can&&can[0]!==String(v)){add(cell,"format",info);return}
      if(/discount|percent|%|الخصم|نسبة/.test(h)&&NUMS.test(s)&&(+s<0||+s>100)){add(cell,"illogical",info);return}
      if(p.type==="email"){if(!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(s))add(cell,"email",info)}
      else if(p.type==="date"){
        if(typeof v==="number")return;
        let m=ISO.exec(s),y,mo,d;
        if(m){if(p.dmy>p.iso){add(cell,"datefmt",info);return}y=+m[1];mo=+m[2];d=+m[3]}
        else if((m=DMY.exec(s))){
          if(p.iso>p.dmy){add(cell,"datefmt",info);return}
          d=+m[1];mo=+m[2];y=+m[3];if(mo>12&&d<=12){const x=d;d=mo;mo=x}
        }else{add(cell,"baddate",info);return}
        const t=new Date(Date.UTC(y,mo-1,d));
        if(t.getUTCMonth()!==mo-1||t.getUTCDate()!==d)add(cell,"baddate",info);
      }else if(p.type==="num"){
        if(!(typeof v==="number"||NUMS.test(s))){add(cell,"notnum",info);return}
        const x=typeof v==="number"?v:+s.replace(/,/g,"");
        if(x<0&&(AGE.test(h)||POS.test(h)))add(cell,"neg",info);
        else if(AGE.test(h)&&x>120)add(cell,"age",info);
      }else if(p.cat&&!(R.allow||[]).some(a=>a[0].trim().toLowerCase()===h.trim())&&p.vals.get(s.toLowerCase().replace(/\s+/g," "))===1)add(cell,"badcat",info);
    }
  };
}
const adder=(res,sheet)=>(cell,type,p)=>{if(res.out.length<5000)res.out.push({sheet,cell,type,p});else res.over=true};
function finishSmart(res){
  const HARD=new Set(["notnum","email","baddate","datefmt","badcat"]),key=o=>o.sheet+"!"+o.cell;
  const hard=new Set(res.out.filter(o=>HARD.has(o.type)).map(key)),req=new Set(res.out.filter(o=>o.type==="empty").map(key));
  res.out=res.out.filter(o=>!(o.type==="mixed"&&hard.has(key(o)))&&!(o.type==="blank"&&req.has(key(o))));
  const bad=new Set(res.out.map(key)).size;
  res.score=res.out.length?Math.min(99,Math.max(0,Math.floor(100*(1-bad/Math.max(1,res.rows*res.cols))))):100;
}
async function smartCsv(file,R,res){
  let hd=null,C=null,line=0;const add=adder(res,file.name);
  await streamCsv(file,r=>{
    if(r.length===1&&r[0]==="")return;
    if(!hd){hd=r.map((h,j)=>h.trim()||colL(j));C=smartChecker(hd,R,add);return}
    for(let j=0;j<hd.length;j++)C.see(j,r[j]);
  },()=>{});
  if(!C)return;
  C.finish();const g1=logicChecker(hd,R,add),g2=crossChecker(hd,R,add),G=(r,f)=>{g1(r,f);g2(r,f)};let started=false;
  await streamCsv(file,r=>{
    line++;if(r.length===1&&r[0]==="")return;
    if(!started){started=true;return}
    for(let j=0;j<hd.length;j++)C.check(j,r[j],colL(j)+line);
    G(r,j=>colL(j)+line);
  },()=>{});
  finishSmart(res);
}
function smartXlsx(wb,R,res){
  for(const name of wb.SheetNames){
    const ws=wb.Sheets[name];if(!ws||!ws["!ref"])continue;
    const rg=XLSX.utils.decode_range(ws["!ref"]),w=rg.e.c-rg.s.c+1;
    if((rg.e.r-rg.s.r+1)*w>25e6)continue;
    const a=XLSX.utils.sheet_to_json(ws,{header:1,raw:true,defval:null,blankrows:true});
    if(a.length<2)continue;
    const hd=[];for(let j=0;j<w;j++)hd.push(a[0]&&a[0][j]!=null?String(a[0][j]):colL(rg.s.c+j));
    const C=smartChecker(hd,R,adder(res,name));
    const each=fn=>{for(let i=1;i<a.length;i++){const r=a[i]||[];
      const cells=hd.map((_,j)=>ws[XLSX.utils.encode_cell({r:rg.s.r+i,c:rg.s.c+j})]);
      if(r.every(v=>v===null||v==="")&&!cells.some(c=>c&&c.f))continue;
      for(let j=0;j<w;j++)if(!(cells[j]&&cells[j].f))fn(j,r[j],colL(rg.s.c+j)+(rg.s.r+i+1))}};
    each((j,v)=>C.see(j,v));C.finish();each((j,v,cell)=>C.check(j,v,cell));
    const g1=logicChecker(hd,R,adder(res,name)),g2=crossChecker(hd,R,adder(res,name)),G=(r,f)=>{g1(r,f);g2(r,f)};for(let i=1;i<a.length;i++)G(a[i]||[],j=>colL(rg.s.c+j)+(rg.s.r+i+1));
  }
  finishSmart(res);
}
function msg(a){return fmt(T[lang].m[a.type],a.p.map(String))}
function render(){
  const L=T[lang],r=last;
  $("res").classList.remove("hide");
  const k=$("kpis");k.textContent="";
  [[L.score,r.score+"/100"],[L.sheets,r.sheets],[L.rows,r.rows.toLocaleString()],[L.cols,r.cols],[L.issues,r.out.length.toLocaleString()+(r.over?"+":"")]].forEach(([a,b],ix)=>{
    const d=document.createElement("div");d.className="kpi"+(ix===0?(r.score>=90?" s-ok":r.score>=70?" s-mid":" s-bad"):"");const x=document.createElement("b");x.textContent=b;d.append(x,a);k.append(d)});
  const cnt={};r.out.forEach(o=>cnt[o.type]=(cnt[o.type]||0)+1);
  const ch=$("chips");ch.textContent="";
  [["all",L.all+" ("+r.out.length+")"],...Object.keys(cnt).map(t=>[t,L.t[t]+" ("+cnt[t]+")"])].forEach(([t,txt])=>{
    const b=document.createElement("button");b.className="chip"+(filt===t?" on":"");b.textContent=txt;b.onclick=()=>{filt=t;shown=100;render()};ch.append(b)});
  const q=$("q").value.trim().toLowerCase();
  const rowsF=r.out.filter(o=>(filt==="all"||o.type===filt)&&(!q||msg(o).toLowerCase().includes(q)));
  const tb=$("tb");tb.textContent="";
  if(!rowsF.length){const tr=document.createElement("tr"),td=document.createElement("td");td.colSpan=4;td.textContent=L.none;tr.append(td);tb.append(tr)}
  rowsF.slice(0,shown).forEach(o=>{
    const tr=document.createElement("tr");
    [o.sheet,o.cell,L.t[o.type]||o.type,msg(o)].forEach((v,i)=>{const td=document.createElement("td");td.dataset.l=[L.sheet,L.cell,L.type,L.msg][i];if(i===2){const s=document.createElement("span");s.className="tg";s.textContent=v;td.append(s)}else td.textContent=v;tr.append(td)});
    tb.append(tr)});
  $("more").classList.toggle("hide",rowsF.length<=shown);
}
$("q").oninput=()=>{shown=100;if(last)render()};
$("more").onclick=()=>{shown+=200;render()};

function safeCell(v){v=String(v);return /^[=+\-@\t\r]/.test(v)?"'"+v:v}
$("exp").onclick=()=>{
  if(!last)return;
  const L=T[lang],lines=[[L.sheet,L.cell,L.type,L.msg]].concat(last.out.map(o=>[o.sheet,o.cell,L.t[o.type],msg(o)]));
  const csv="\ufeff"+lines.map(r=>r.map(c=>'"'+safeCell(c).replace(/"/g,'""')+'"').join(",")).join("\r\n");
  const u=URL.createObjectURL(new Blob([csv],{type:"text/csv"})),a=document.createElement("a");
  a.href=u;a.download="data-quality-report.csv";document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(u),1000);
};

function hist(){try{const h=JSON.parse(sget("dg_hist","[]"));return Array.isArray(h)?h.slice(-50):[]}catch(e){return[]}}
function renderHist(){
  const L=T[lang],box=$("hl");box.textContent="";const h=hist();
  if(!h.length){box.textContent=L.noHist;return}
  h.slice().reverse().forEach(x=>{
    const d=document.createElement("div");d.className="hi";
    const a=document.createElement("span");a.textContent=String(x.n).slice(0,80);
    const b=document.createElement("span");b.className="mut";
    b.textContent=new Date(x.t).toLocaleString(lang)+" · "+x.score+"/100 · "+x.i+" "+L.issues;
    d.append(a,b);box.append(d)});
}
$("hc").onclick=()=>{sset("dg_hist","[]");renderHist()};

let busy=false;
async function run(file){
  if(!file||busy)return;
  busy=true;
  try{
    if(!/\.(xlsx|xls|csv)$/i.test(file.name))throw new Error("type");
    if(typeof XLSX==="undefined"&&!/\.csv$/i.test(file.name))throw new Error("lib");
    prog(2,T[lang].work);filt="all";shown=100;
    const R=parseRules($("rules").value),f=Math.min(1000,Math.max(2,+$("factor").value||10));
    if(/\.csv$/i.test(file.name)){if(file.size>MAXCSV*1048576)throw new Error("big:"+MAXCSV);last=await analyzeCsv(file,R,f);await smartCsv(file,R,last)}
    else{const wb=await readFile(file);last=await analyze(wb,R,f,false);smartXlsx(wb,R,last)}
    sortOut(last.out);
    prog(100,T[lang].done);render();
    $("res").scrollIntoView({behavior:matchMedia("(prefers-reduced-motion: reduce)").matches?"auto":"smooth",block:"start"});
    const h=hist();h.push({t:Date.now(),n:file.name,score:last.score,i:last.out.length});
    sset("dg_hist",JSON.stringify(h.slice(-50)));renderHist();
  }catch(e){const m=e&&e.message||"";prog(0,/^big:/.test(m)?fmt(T[lang].big,[m.slice(4)]):m==="lib"?T[lang].libErr:m==="type"?T[lang].badType:T[lang].err)}
  finally{busy=false;$("file").value=""}
}
$("file").onchange=e=>run(e.target.files[0]);
const dz=$("drop");
["dragover","dragenter"].forEach(ev=>dz.addEventListener(ev,e=>{e.preventDefault();dz.classList.add("on")}));
["dragleave","drop"].forEach(ev=>dz.addEventListener(ev,e=>{e.preventDefault();dz.classList.remove("on")}));
dz.addEventListener("drop",e=>run(e.dataTransfer.files[0]));
["dragover","drop"].forEach(ev=>window.addEventListener(ev,e=>e.preventDefault()));

$("cr").onclick=async()=>{
  const fa=$("fa").files[0],fb=$("fb").files[0],ul=$("co");ul.textContent="";if(!fa||!fb)return;
  const C=T[lang].c,li=t=>{const e=document.createElement("li");e.textContent=t;ul.append(e)};
  try{
    const g=async f=>{const wb=await readFile(f),ws=wb.Sheets[wb.SheetNames[0]];if(!ws||!ws["!ref"])return [];const rg=XLSX.utils.decode_range(ws["!ref"]);if((rg.e.r-rg.s.r+1)*(rg.e.c-rg.s.c+1)>25e6)throw new Error("big");return XLSX.utils.sheet_to_json(ws,{header:1,raw:true,defval:null,blankrows:true})};
    const A=await g(fa),B=await g(fb),notes=[],H1=A[0]||[],H2=B[0]||[];
    if(A.length!==B.length)notes.push(fmt(C.rows,[A.length,B.length]));
    const wid=M=>M.reduce((m,r)=>Math.max(m,r.length),0),wa=wid(A),wb2=wid(B);
    if(wa!==wb2)notes.push(fmt(C.cols,[wa,wb2]));
    const rn=Math.min(A.length,B.length),cn=Math.min(wa,wb2);
    for(let j=0;j<cn;j++){
      if(String(H1[j])!==String(H2[j]))notes.push(fmt(C.head,[colL(j),H1[j],H2[j]]));
      let sa=0,sb=0;A.slice(1).forEach(r=>{if(isNum(r[j]))sa+=r[j]});B.slice(1).forEach(r=>{if(isNum(r[j]))sb+=r[j]});
      if(Math.abs(sa-sb)>1e-9)notes.push(fmt(C.sum,[H1[j],sa,sb]));
    }
    let cd=0;
    for(let i=1;i<rn&&cd<100;i++)for(let j=0;j<cn&&cd<100;j++){const x=A[i][j],y=B[i][j];if(String(x)!==String(y)){cd++;notes.push(fmt(C.cell,[colL(j)+(i+1),x,y]))}}
    if(!notes.length)notes.push(C.ok);
    notes.forEach(li);
  }catch(e){li(T[lang].err)}
};
applyLang();
$("pl").onclick=openPolicy;
function showBar(){$("pb").classList.remove("hide");document.body.classList.add("pbon")}
$("pd").onclick=()=>{renderPolicy();$("pbd").classList.toggle("hide")};
$("ok").onclick=()=>{$("pb").classList.add("hide");document.body.classList.remove("pbon");sset("dg_ok","1")};
if(sget("dg_ok","")!=="1")showBar();
