{
const $=s=>document.querySelector(s),$$=s=>[...document.querySelectorAll(s)],KEY='sched-intake-v1';
const esc=v=>String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const SH=['D','E','N'],SN={D:'白班',E:'小夜',N:'大夜',A:'行政班',K:'上課／公務',OFF:'休'},WD='日一二三四五六';
const CODES={'1':'OFF','休':'OFF','O':'OFF','OFF':'OFF','8-4':'D','4-12':'E','0-8':'N','D':'D','E':'E','N':'N','A':'A','K':'K','D+':'D+','E+':'E+','N+':'N+',AB:'D',AC:'E',AD:'N',AZ1:'OFF',AZ2:'OFF',AZ3:'OFF',AZ7:'OFF',AZ9:'OFF',C11:'OFF'};
const blankR=()=>({h:{D:'',E:'',N:''},l:{D:3,E:3,N:3},adm:'',sub:'',nc:[],off:'',run:5,soft:4,pre:5,tr:3,col:{},code:{},dec:{},nd:{},dv:{},line:'',hw:{D:'',E:'',N:''},gm:{},sh:{},lead:[],mean:{},end:{},prev:null,ac:'',ward:'',sc:{D:'D',E:'E',N:'N'},ab:{h:'',w:''},aa:{h:'',w:''},lm:null,rows:[],ex:[],con:[],c0:'2026-11-30',cn:8,cw:1,tl:{},tk:{},sp:null,ad:{},ag:{},ar:true,hr:{}});
let B=null,X=null,R=blankR(),flt='D';          // B workbook, X parsed month, R answers
const save=()=>{try{localStorage.setItem(KEY,JSON.stringify({B,R}))}catch(e){}};

/* ---------- read xlsx (values, font colour, fill colour) ---------- */
const hex=(r,g,b)=>[r,g,b].map(x=>Math.round(Math.max(0,Math.min(255,x))).toString(16).padStart(2,'0')).join('').toUpperCase();
async function readBook(file){
  const z=await JSZip.loadAsync(await file.arrayBuffer()),get=async p=>z.file(p)?new DOMParser().parseFromString(await z.file(p).async('string'),'application/xml'):null;
  const T=(n,t)=>n?[...n.getElementsByTagNameNS('*',t)]:[],kid=(n,t)=>n&&[...n.children].find(c=>c.localName===t);
  const wb=await get('xl/workbook.xml'),rel=await get('xl/_rels/workbook.xml.rels'),st=await get('xl/styles.xml'),th=await get('xl/theme/theme1.xml'),ss=await get('xl/sharedStrings.xml');
  if(!wb)throw Error('not xlsx');
  const str=T(ss,'si').map(s=>T(s,'t').filter(t=>t.parentNode.localName!=='rPh').map(t=>t.textContent).join(''));
  const sch=T(th,'clrScheme')[0],pal=sch?[...sch.children].map(c=>{const e=c.children[0];return e?.getAttribute('lastClr')||e?.getAttribute('val')||'000000'}):[];
  const theme=[1,0,3,2,4,5,6,7,8,9].map(i=>pal[i]||'000000');
  const clr=c=>{if(!c)return null;let h=c.getAttribute('rgb')?.slice(-6);const t=c.getAttribute('theme');if(!h&&t!=null)h=theme[+t];if(!h)return null;
    const k=+(c.getAttribute('tint')||0);if(!k)return h.toUpperCase();return hex(...[0,2,4].map(i=>parseInt(h.substr(i,2),16)).map(x=>k<0?x*(1+k):x+(255-x)*k))};
  const fonts=T(kid(st?.documentElement,'fonts'),'font').map(f=>clr(kid(f,'color'))),fills=T(kid(st?.documentElement,'fills'),'fill').map(f=>{const p=kid(f,'patternFill');return p&&p.getAttribute('patternType')==='solid'?clr(kid(p,'fgColor')):null});
  const xf=T(kid(st?.documentElement,'cellXfs'),'xf').map(x=>[fonts[+x.getAttribute('fontId')]||null,fills[+x.getAttribute('fillId')]||null]);
  const rels={};T(rel,'Relationship').forEach(r=>rels[r.getAttribute('Id')]=r.getAttribute('Target'));
  const out=[];
  for(const s of T(wb,'sheet')){
    if(s.getAttribute('state')&&s.getAttribute('state')!=='visible')continue;
    const id=s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','id'),p=rels[id];if(!p)continue;
    const d=await get(p.startsWith('/')?p.slice(1):'xl/'+p);if(!d)continue;
    const nt={},dir=p.replace(/^\/?(xl\/)?/,'').split('/').slice(0,-1).join('/'),sr=await get(`xl/${dir}/_rels/${p.split('/').pop()}.rels`);
    for(const r of T(sr,'Relationship'))if(/\/comments$/.test(r.getAttribute('Type')||'')){const q=r.getAttribute('Target'),cx=await get(q.startsWith('/')?q.slice(1):'xl/'+q.replace(/^\.\.\//,''));
      for(const c of T(cx,'comment')){let t=T(c,'t').map(x=>x.textContent).join('');if(/go\.microsoft\.com/.test(t))t=t.split(/(?:Comment|註解|留言)\s*[:：]/).slice(1).join(' ');t=t.replace(/^\s*[A-Za-z][\w.\- ]{1,24}[:：]\s*/,'').replace(/\s+/g,' ').trim();if(t)nt[c.getAttribute('ref')]=t.slice(0,80)}}
    const g=[];
    for(const row of T(d,'row')){const r=+row.getAttribute('r');if(r>260)break;const o={};
      for(const c of row.children){const m=/^([A-Z]+)/.exec(c.getAttribute('r')||'');if(!m||m[1].length>2)continue;let k=0;for(const q of m[1])k=k*26+q.charCodeAt(0)-64;if(k>60)continue;
        const t=c.getAttribute('t'),vv=kid(c,'v');let v=t==='inlineStr'?T(c,'t').map(x=>x.textContent).join(''):vv?vv.textContent:'';if(t==='s')v=str[+v]??'';
        const [f,b]=xf[+(c.getAttribute('s')||0)]||[];v=String(v).trim();const nn=nt[c.getAttribute('r')];if(v||b||nn)o[k]=nn?[v,f,b,nn]:[v,f,b]}
      g[r]=o}
    const sh=blocks(g);if(sh)out.push({name:s.getAttribute('name'),...sh});
  }
  return out;
}
const STOP=/姓名|日期|星期|合計|小計|人數|人力|行事曆|病房|leader|排班|新人|支援|彈放|來班|公休/i,isName=n=>/^[一-龥·．]{2,5}$/.test(n)&&!STOP.test(n);
function blocks(g){
  const H=[];
  g.forEach((row,r)=>{for(const k in row)if(row[k][0]==='1'){let n=1;while(row[+k+n]&&+row[+k+n][0]===n+1)n++;if(n>=28){H.push([r,+k,n]);break}}});
  if(!H.length)return null;
  let ym=null;const bl=H.map(([r,c,n])=>{let lab='';for(let i=Math.max(1,r-4);i<r;i++){const o=g[i]||{},ks=Object.keys(o).map(Number).sort((a,b)=>a-b);for(const k of ks){const m=/^(白班|小夜|大夜)班?$/.exec(o[k][0]);if(m&&!lab)lab={白班:'D',小夜:'E',大夜:'N'}[m[1]];const y=/^(\d{2,3})年$/.exec(o[k][0]);if(y&&!ym){const nx=ks.find(q=>q>k&&/^\d{1,2}$/.test(o[q][0]));if(nx)ym=[+y[1],+o[nx][0]]}}}return{r,c,n,lab}});
  let gi=0,gap=false,wd1='';const ppl=[];
  bl.forEach((b,i)=>{const end=bl[i+1]?.r??g.length;for(let r=b.r+1;r<end;r++){const o=g[r]||{},n=(o[b.c-1]?.[0]||'').replace(/\s/g,'');if(r===b.r+1&&!wd1)wd1=[o[b.c]?.[0],o[b.c+1]?.[0]].map(x=>(x||'').replace(/星期|週/,'')).join('');if(!n)gap=true;if(!isName(n)||ppl.some(p=>p.n===n))continue;if(gap&&ppl.length)gi++;gap=false;
    const d=[];for(let k=0;k<b.n;k++){const c=o[b.c+k];d.push(c?c.slice(0,4):0)}
    ppl.push({n,g:gi,s:b.lab,left:!!o[b.c-2]?.[0],bg:o[b.c-1][2],d})}});
  return{ym,wd1,days:bl[0].n,grp:bl.filter(b=>b.lab).length,ppl};
}

/* ---------- build month ---------- */
const white=c=>!c||/^F[D-F]F[D-F]F[D-F]$/.test(c),rgb=c=>[0,2,4].map(i=>parseInt(c.substr(i,2),16));
const dark=c=>!c||rgb(c).every(x=>x<110);
function guess(o){const t=new Date(),W=WD;for(let i=0;i<14;i++){const d=new Date(t.getFullYear(),t.getMonth()+i,1),n=new Date(d.getFullYear(),d.getMonth()+1,0).getDate();if(o&&n===o.days&&(!o.wd1||o.wd1[0]===W[d.getDay()]))return[d.getFullYear()-1911,d.getMonth()+1]}const d=new Date(t.getFullYear(),t.getMonth()+1,1);return[d.getFullYear()-1911,d.getMonth()+1]}
function pick(){
  const m=B.sheets.filter(s=>s.grp>1&&s.ym),v=s=>s.ym[0]*12+s.ym[1];
  const M=m.slice().sort((a,b)=>v(b)-v(a))[0],L=M&&m.find(s=>v(s)===v(M)-1),q=B.sheets.filter(s=>!s.grp);
  const Q=M&&q.map(s=>[s,s.ppl.filter(p=>M.ppl.some(x=>x.n===p.n)).length]).sort((a,b)=>b[1]-a[1])[0];
  if(!M){const o=q.slice().sort((a,b)=>b.ppl.length-a.ppl.length)[0];B.pick={M:o?.name||'',L:'',Q:''};B.single=true;B.ym=B.ym||o?.ym||guess(o);return}
  B.single=false;B.pick={M:M?.name||'',L:L?.name||'',Q:Q&&Q[1]>3?Q[0].name:''};
}
function build(){
  X=null;if(!B)return;sync();Object.assign(SN,isAB()?{D:'白班 AB／AA',E:'小夜 AC',N:'大夜 AD'}:{D:'白班',E:'小夜',N:'大夜'});const f=n=>B.sheets.find(s=>s.name===n),M=f(B.pick.M),L=f(B.pick.L),Q=f(B.pick.Q);const ym=B.single?B.ym:M?.ym;if(!M||!ym)return;
  const y=ym[0]+1911,mo=ym[1],days=new Date(y,mo,0).getDate(),qn=Q&&new Map(Q.ppl.map(p=>[p.n,p])),ln=L&&new Map(L.ppl.map(p=>[p.n,p]));
  const ppl=M.ppl.filter(p=>B.single||(qn?qn.has(p.n):p.left));
  const free=[];for(let k=1;k<=days;k++){const w=new Date(y,mo-1,k).getDay();if(w===0||w===6||(B.hol||[]).includes(k))free.push(k)}
  const mark={};for(let k=0;k<days;k++){const c={};ppl.forEach(p=>{const b=p.d[k]?.[2];if(!white(b))c[b]=(c[b]||0)+1});for(const b in c)if(c[b]>12&&c[b]>ppl.length*.15)mark[k]=b}
  const unk={},unk0={};
  const cv=t=>{if(!t)return'';const u=t.toUpperCase().replace(/[－–~～]/g,'-');if(CODES[u])return CODES[u];unk0[t]=1;const m=R.code[t];if(m)return m==='-'?'':m==='='?'='+t:m;unk[t]=(unk[t]||0)+1;return''};
  X={y,mo,days,free,mark,unk,unk0,pre:0,
    ppl:ppl.map(p=>{const q=qn?.get(p.n),l=ln?.get(p.n);
      const P=[],W=[],C=[],T=[];for(let k=0;k<days;k++){const a=B.single?['',null,null]:p.d[k]||['',null,null],b=(B.single?p:q)?.d[k]||['',null,null];T.push(b[3]||a[3]||'');P.push(cv(a[0]));W.push(!cv(b[0])?'':cv(b[0]));C.push(dark(b[1])?0:1);
        if(!a[0]&&!white(a[2])&&mark[k]!==a[2]&&!b[0]&&!(k>=10))P[k]='*'}
      let H=[];if(l){H=l.d.map(c=>{const t=cv(c?c[0]:'');return t==='OFF'?'OFF':t?({A:'D',K:'D'}[t]||t[0]):(l.s||'D')});const z=H[H.length-1];let c=0;while(H[H.length-1-c]===z)c++;H=Array(c).fill(z)}
      const e=R.end[p.n];if(e)H=Array(e[1]).fill(e[0]);
      return{n:p.n,g:p.g,fresh:ln?!l:!!R.prev&&!R.prev.includes(p.n),s:R.sh[p.n]??(B.single?R.gm[p.g]||'':p.s||'D'),bg:white(p.bg)?'':p.bg,P,W,C,T,H,hs:l?.s||e?.[2]||(e&&e[0]!=='OFF'?e[0]:'')}})};
  X.hasL=!!ln||!!R.prev;X.gone=!L&&R.prev?R.prev.filter(n=>!ppl.some(q=>q.n===n)):L?L.ppl.filter(p=>p.left&&!ppl.some(q=>q.n===p.n)).map(p=>p.n):[];
  X.by=Object.fromEntries(X.ppl.map(p=>[p.n,p]));
  if(R.adm&&!X.by[R.adm])R.adm='';R.lead=R.lead.filter(n=>X.by[n]);R.con=R.con.filter(n=>X.by[n]);X.L=ln?Object.fromEntries(X.ppl.map(p=>[p.n,(ln.get(p.n)?.d||[]).map(c=>cv(c?c[0]:'')==='OFF'?'O':'')])):{};X.todo=X.ppl.filter(p=>!p.s).length;
  const cols={};X.ppl.forEach(p=>p.bg&&(cols[p.bg]=cols[p.bg]||[]).push(p.n));X.cols=cols;
  for(const c in cols)if(!(c in R.col)){const [r,g,b]=rgb(c);R.col[c]=r>240&&g>240&&b<230?'L':''}
  if(!R.off)R.off=free.length;if(!R.sp)R.sp=isAB()?[{a:'D',b:'E',n:4}]:[];
}
const names=t=>String(t||'').split(/[、,，\s]+/).filter(n=>X.by[n]);
const FIX={1:[1],2:[28],4:[4,5],5:[1],9:[28],10:[10,25],12:[25]};
const isL=p=>R.col[p.bg]==='L'||R.lead.includes(p.n),D=k=>`${X.mo}/${k}`;
const pd=t=>{const m=/^(?:\d+\/)?(\d+)$/.exec(String(t||'').trim());return m?+m[1]:0};
function ncOn(n,k){return R.nc.some(r=>r.n===n&&(!pd(r.a)&&!pd(r.b)||k>=(pd(r.a)||1)&&k<=(pd(r.b)||X.days)))}
const whole=n=>R.nc.some(r=>r.n===n&&!pd(r.a)&&!pd(r.b))||R.col[X.by[n].bg]==='S';
/* wards that schedule in AA+/AA/AB/AC/AD: day = AB + AA, no '+' codes except AA+ */
const isAB=()=>R.sc.D==='AB';
/* headcount rows: c code, g which shift it counts toward (X = not counted), n [weekday, Sat, Sun, holiday], l leaders among them */
const row=(c,g,n,l)=>({c,g,n:n||['','','',''],l:l??''}),rv=(r,i)=>{for(;i>=0;i--)if(r.n[i]!==''&&r.n[i]!=null)return+r.n[i];return''},DT=['平日','週六','週日','國定假日'];
function mkRows(){const o=isAB()?[row('AA','D'),row('AB','D','',1),row('AC','E','',1),row('AD','N','',1)]:SH.map(q=>row(R.sc[q],q,'',R.l[q]));
  if(R.h.D!==''&&!isAB())o.forEach(r=>r.n=[R.h[r.g],R.hw?.[r.g]??'','','']);return o}
const sync=()=>{if(!R.rows.length)R.rows=mkRows();for(const q of SH){const l=R.rows.filter(r=>r.g===q),v=l.map(r=>rv(r,0));R.h[q]=v.every(x=>x==='')?'':v.reduce((a,b)=>a+(+b||0),0);R.l[q]=l.reduce((a,r)=>a+(+r.l||0),0)}},aaIn=()=>!R.rows.some(r=>r.c==='AA+'&&rv(r,0)!=='');
const base=c=>!c?c:c[0]==='='?'D':c.replace('+',''),raw=c=>{if(!c)return c;if(c[0]==='=')return c.slice(1);const m=/^([DEN])([+~]?)$/.exec(c);return m?(R.sc[m[1]]||m[1])+m[2]:c};

/* who takes the daily admin shift: R.ad[name]={w: weekday order, h: holiday order, o: 'y' when they never work anything else} */
const adL=(k,all)=>{const f=X.free.includes(k)?'h':'w';return X.ppl.filter(p=>p.s==='A'&&+R.ad[p.n]?.[f]>0&&(all||!['OFF','K'].includes(want(p,k).c))).sort((a,b)=>R.ad[a.n][f]-R.ad[b.n][f])};
const ordOn=()=>isAB()&&X.ppl.some(p=>p.s==='A'&&(+R.ad[p.n]?.w>0||+R.ad[p.n]?.h>0)),adGap=()=>ordOn()?Array.from({length:X.days},(_,i)=>i+1).filter(k=>!adL(k).length&&!X.ppl.some(p=>want(p,k).c==='AA+')):[];
const spL=()=>(R.sp||[]).filter(r=>r.a&&r.b&&r.a!==r.b&&+r.n>0);
/* total days off this month minus the target: + means more people than the headcount can use */
function spare(){if(!R.h.D||X.todo)return 0;let a=0,b=0;const w=X.ppl.filter(p=>!whole(p.n)),aa=ordOn()&&aaIn();for(let k=1;k<=X.days;k++){w.forEach(p=>{if(want(p,k).c!=='K'&&!ncOn(p.n,k))a++});dayN(k).forEach(v=>b+=v);if(aa||R.adm)b++}return a-b-(+R.off||0)*w.length}

/* ---------- conflicts ---------- */
function conflicts(){
  if(B.single)return[];
  const adm=[R.adm,...names(R.sub)],o=[];
  X.ppl.forEach(p=>{for(let k=1;k<=X.days;k++){const P=p.P[k-1],W=p.W[k-1];let t='';
    if(W==='OFF'&&P!=='OFF')t=P?'a':'b';
    else if(W&&W!=='OFF'&&P!==W&&P!=='*'&&!(base(W)===base(P)))t='c';
    else if(!W&&k>R.pre&&!adm.includes(p.n)&&!whole(p.n)){if(P==='OFF')t='d';else if(P==='K')t='e'}
    if(!t)continue;const last=o[o.length-1];
    if(last&&last.n===p.n&&last.t===t&&last.P===P&&last.m===p.C[k-1]&&last.W===W)last.k.push(k);else o.push({n:p.n,t,P,W,m:p.C[k-1],k:[k]})}});
  return o;
}
const ck=(c,k)=>`${c.n}|${k}`,decOf=c=>R.dec[ck(c,c.k[0])]||'';
/* notes on cells that may change the schedule; shown here only, never exported unless asked */
function notes(){
  const cnt={},o=[];X.ppl.forEach(p=>new Set(p.T.filter(Boolean)).forEach(t=>cnt[t]=(cnt[t]||0)+1));
  X.ppl.forEach(p=>p.T.forEach((t,i)=>{if(!t||cnt[t]>Math.max(3,X.ppl.length*.3))return;const k=i+1,W=p.W[i],P=p.P[i],empty=!W&&!P;let y='';
    const mo=[...t.matchAll(/(\d{1,2})\/\d{1,2}/g)].map(m=>+m[1]).filter(m=>m<13);
    if(/無法|不能|不要|最多|連[上續]?[四五六4-6]|連上|轉班/.test(t)&&!/必休/.test(t))y='limit';
    else if((W==='OFF'||P==='OFF')&&mo.length&&!mo.includes(X.mo))y='old';
    else if(W==='OFF'&&/沒.{0,6}(就|不用)|不一定|看情況|如果|可不休/.test(t))y='cond';
    else if(W==='OFF'&&!p.C[i]&&/必休|一定要|務必/.test(t))y='must';
    else if(empty&&k>0&&!whole(p.n))y='blank';
    if(!y)return;const l=o[o.length-1];if(l&&l.n===p.n&&l.t===t&&l.y===y&&l.k[l.k.length-1]===k-1)l.k.push(k);else o.push({n:p.n,t,y,k:[k]})}));
  return o;
}
const NT={limit:['像是個別限制',[['tell','寫進給 AI 的訊息'],['ok','不用管']]],old:['寫的是別的月份，可能是舊備註',[['ok','照樣休'],['no','不用休']]],cond:['有條件的休假',[['ok','照樣休'],['no','不用休']]],must:['黑字，但備註寫一定要休',[['must','一定要休'],['ok','維持希望休']]],blank:['有備註，但格子沒寫休假',[['wish','希望休'],['must','一定要休'],['ok','不用管']]]};
function rNt(){const l=notes(),u=l.filter(c=>!R.nd[ck(c,c.k[0])]).length;$('#nts').hidden=!l.length;$('#nth').textContent=`${l.length} 則備註請看一下${u?`，還有 ${u} 則`:'，都看完了'}`;
  $('#ntl').innerHTML=l.map((c,i)=>`<div class="cf"><div><p><b>${esc(c.n)}</b>（${SN[X.by[c.n].s]||'還沒選班別'}）${dl(c.k)}</p><p class="t">「${esc(c.t)}」　${NT[c.y][0]}</p></div><div class="row">${NT[c.y][1].map(([v,t])=>`<button data-nt="${i}" data-v="${v}" aria-pressed="${R.nd[ck(c,c.k[0])]===v}">${t}</button>`).join('')}</div></div>`).join('')}
/* final demand for a person/day: {c:code|'' , lv: 2 must,1 wish,3 preset} */
function want(p,k){
  const x=R.nd[`${p.n}|${k}`];if(x==='must')return{c:'OFF',lv:2};if(x==='wish')return{c:'OFF',lv:1};if(x==='no')return{c:'',lv:0};
  const P=p.P[k-1],W=p.W[k-1],d=R.dec[`${p.n}|${k}`]||'';
  const pre=P==='*'?{c:p.s,lv:3}:P?{c:P,lv:3}:{c:'',lv:0};
  if(B.single)return W?W==='OFF'?{c:'OFF',lv:p.C[k-1]?2:1}:{c:W,lv:2}:{c:'',lv:0};
  if(W==='OFF'){if(P==='OFF')return{c:'OFF',lv:p.C[k-1]?2:k<=R.pre?3:1};return d==='work'?(P?pre:{c:'',lv:0}):{c:'OFF',lv:p.C[k-1]||d==='off'?2:1}}
  if(W)return d==='off'?{c:P==='OFF'?'OFF':W,lv:3}:d==='work'&&P?pre:{c:W,lv:2};
  if(P==='*')return pre;
  if(k<=R.pre)return pre;
  if(P==='OFF'||P==='K'){const adm=[R.adm,...names(R.sub)];if(adm.includes(p.n)||whole(p.n))return{c:'',lv:0};return d==='work'?{c:'',lv:0}:{c:P,lv:P==='K'?3:2}}
  return{c:'',lv:0};
}
const dt=k=>{const w=new Date(X.y,X.mo-1,k).getDay();return(B.hol||[]).includes(k)?3:w===6?1:w===0?2:0};
const rn=(r,k)=>{const e=R.ex.find(e=>e.c===r.c&&pd(e.d)===k&&e.v!==''&&e.v!=null);return e?+e.v:+rv(r,dt(k))||0},dflt=(k,s)=>R.rows.filter(r=>r.g===s).reduce((a,r)=>a+rn(r,k),0),need=(k,s)=>+(R.dv[k+s]??dflt(k,s))||0;
/* per-code numbers for one day; a changed shift total lands on that shift's largest row */
const dayN=k=>{const o=R.rows.map(r=>rn(r,k));SH.forEach(q=>{const df=need(k,q)-dflt(k,q);if(!df)return;let b=-1;R.rows.forEach((r,i)=>{if(r.g===q&&(b<0||o[i]>o[b]))b=i});if(b>=0)o[b]=Math.max(0,o[b]+df)});return o};
function margins(){
  const o=[];for(let k=1;k<=X.days;k++){const r={k,D:0,E:0,N:0,lD:0,lE:0,lN:0,off:{D:[],E:[],N:[]}};
    const mainOff=R.adm&&(X.free.includes(k)||want(X.by[R.adm]||X.ppl[0],k).c==='OFF');
    X.ppl.forEach(p=>{if(p.n===R.adm||whole(p.n)||!p.s)return;if(p.s==='A'){const c=want(p,k).c;if(ordOn()){const q0=X.ppl.find(q=>q.s==='A'&&want(q,k).c==='AA+')||adL(k)[0];if(p===(q0||X.by[R.ag[k]]))r.lD++;if(!aaIn()&&p===(X.ppl.find(q=>q.s==='A'&&want(q,k).c==='AA+')||adL(k)[0]))r.D++;return}if(base(c)==='D'){r.D++;if(isL(p)||c.endsWith('+'))r.lD++}else if(R.ac==='y'&&!X.free.includes(k)&&want(p,k).c!=='OFF'&&want(p,k).c!=='K')r.D++;return}const w=want(p,k),c=base(w.c);if(c==='OFF'){r.off[p.s].push(p.n);return}if(c==='K'||c==='A'||ncOn(p.n,k))return;const s=c||p.s;r[s]++;if(isL(p)||(w.c||'').endsWith('+'))r['l'+s]++});
    if(mainOff&&names(R.sub).length)r.D--;
    r.more={};SH.forEach(s=>r.more[s]=k<=R.tr?X.ppl.filter(p=>p.s!==s&&p.hs===s&&!want(p,k).c&&!ncOn(p.n,k)).length:0);o.push(r)}
  return o;
}

/* ---------- render ---------- */
function rSheets(){
  $('#sheets').hidden=$('#rest').hidden=!B;if(!B){$('#kpi').innerHTML='';return}
  $('#sheets').hidden=B.single;
  for(const [id,k] of [['#sM','M'],['#sL','L'],['#sQ','Q']]){const l=B.sheets.filter(s=>k==='Q'?!s.grp:s.grp);$(id).innerHTML='<option value="">（沒有）</option>'+l.map(s=>`<option${s.name===B.pick[k]?' selected':''}>${esc(s.name)}</option>`).join('')}
  $('#fname').textContent=B.file;$('#rest').hidden=!X;
}
const reR=()=>setTimeout(()=>{const a=document.activeElement,k=a&&a.closest('#hc')&&[...a.attributes].find(x=>x.name.startsWith('data-'));rRules();if(k){const e=$(`[${k.name}="${k.value}"]`);e?.focus();e?.select?.()}});
function rRules(){
  $('#line').value=R.line;
  sync();
  const gs=(v,i)=>`<select data-rg="${i}" aria-label="算哪一班">${[['D','白班'],['E','小夜'],['N','大夜'],['X','不計入三班']].map(([a,b])=>`<option value="${a}"${a===v?' selected':''}>${b}</option>`).join('')}</select>`;
  $('#hc').innerHTML=`<table><tr><th>班別</th><th>算哪一班</th>${DT.map(t=>`<th>${t}</th>`).join('')}<th>其中 leader</th><th></th></tr>${R.rows.map((r,i)=>`<tr><td><input data-rc="${i}" value="${esc(r.c)}" placeholder="代碼" aria-label="班別代碼"></td><td>${gs(r.g,i)}</td>${DT.map((t,q)=>`<td><input inputmode="numeric" data-rn="${i}.${q}" value="${esc(r.n[q])}" placeholder="${q?esc(rv(r,q)):''}" aria-label="${esc(r.c)} ${t}人數"></td>`).join('')}<td>${/\+$/.test(r.c)?'<span class="mut">本身就是</span>':`<input inputmode="numeric" data-rl="${i}" value="${esc(r.l)}" aria-label="${esc(r.c)} leader 人數">`}</td><td><button data-rx="${i}" aria-label="刪除 ${esc(r.c)}">✕</button></td></tr>`).join('')}</table>`;
  const seen=[...new Set([...(isAB()?['AA+']:[]),...Object.keys(X.unk0),...Object.keys(R.lm||{})])].filter(c=>!R.rows.some(r=>r.c===c)&&(!CODES[c]||R.lm?.[c]));
  $('#rq').innerHTML='<button data-radd="">＋ 新增班別</button>'+seen.map(c=>`<button data-radd="${esc(c)}">＋ ${esc(c)}</button>`).join('');
  $('#ex').innerHTML=R.ex.map((e,i)=>`<div class="nc"><select data-ec="${i}" aria-label="班別"><option value="">選班別</option>${R.rows.map(r=>`<option${r.c===e.c?' selected':''}>${esc(r.c)}</option>`).join('')}</select><input data-ed="${i}" placeholder="日期 ${X.mo}/13" aria-label="日期" value="${esc(e.d)}"><input data-ev="${i}" inputmode="numeric" placeholder="幾人" aria-label="人數" value="${esc(e.v)}"><button data-exx="${i}" aria-label="刪除">✕</button></div>`).join('');
  $('#lmb').hidden=!R.lm;$('#aan').hidden=!(isAB()&&aaIn());
  const opt=(v)=>'<option value="">選擇</option>'+X.ppl.map(p=>`<option${p.n===v?' selected':''}>${esc(p.n)}</option>`).join('');
  $('#adm').innerHTML=opt(R.adm);$('#sub').value=R.sub;
  $('#nc').innerHTML=R.nc.map((r,i)=>`<div class="nc" data-i="${i}"><select data-f="n" aria-label="姓名">${opt(r.n)}</select><input data-f="a" placeholder="從 ${X.mo}/3" aria-label="開始" value="${esc(r.a)}"><input data-f="b" placeholder="到 ${X.mo}/5" aria-label="結束" value="${esc(r.b)}"><button data-x aria-label="刪除">✕</button></div>`).join('');
  $('#set').innerHTML=[['off','每人目標休幾天'],['run','最多連上幾天'],['soft','盡量不超過幾天'],['pre','月初預排到幾號'],['tr','可延續上月班別到幾號']].map(([k,t])=>`<label><span>${t}</span><input inputmode="numeric" data-r="${k}" value="${esc(R[k])}"></label>`).join('')+`<label><span>國定假日（幾號，用頓號隔開）</span><input id="hol" value="${esc((B.hol||[]).join('、'))}"></label>`;
  $('#ymw').hidden=!B.single;$('#gw').hidden=!B.single;$('#preh')&&0;
  if(B.single){$('#yy').value=B.ym[0];$('#mm').value=B.ym[1];const g={};X.ppl.forEach(p=>(g[p.g]=g[p.g]||[]).push(p.n));const G=Object.entries(g);
    $('#gl').innerHTML=G.map(([i,l])=>`<div class="gr"><div><b>第 ${+i+1} 組，${l.length} 人</b><div class="mut">${esc(l.join('、'))}${(q=>q?`<br>上個月：${q}`:'')(SH.map(s=>{const c=l.filter(n=>X.by[n].hs===s).length;return c?`${SN[s]} ${c}`:''}).filter(Boolean).join('、'))}</div></div><select data-g="${i}" aria-label="第 ${+i+1} 組的班別">${[['','選擇班別'],['A','行政班'],['D','白班'],['E','小夜'],['N','大夜']].map(([v,t])=>`<option value="${v}"${(R.gm[i]||'')===v?' selected':''}>${t}</option>`).join('')}</select></div>`).join('');$('#gq').hidden=G.length!==4&&G.length!==3;$('#gq').textContent=G.length===4?'照順序：行政班、白班、小夜、大夜':'照順序：白班、小夜、大夜'}
  rCon();
  const hasA=X.ppl.some(p=>p.s==='A');$('#acw').hidden=!hasA;$('#ac').value=R.ac;$('#aco').hidden=ordOn();$('#adw').hidden=!isAB();$('#aat').hidden=!isAB();$('#ar').checked=R.ar;rAd();rSp();$('#admw').hidden=hasA;
  const col0=!Object.keys(X.cols).length;$('#ldw').hidden=!col0;$('#ld').innerHTML=col0?X.ppl.map(p=>`<button data-ld="${esc(p.n)}" aria-pressed="${R.lead.includes(p.n)}">${esc(p.n)}</button>`).join(''):'';
  $('#wd').value=R.ward;SH.forEach(q=>$('#sc'+q).value=R.sc[q]);
  const he=X.ppl.filter(p=>p.H.length).length;$('#ends').textContent=he?`已有 ${he} 人的月底班${he<X.ppl.length?`，還缺 ${X.ppl.filter(p=>!p.H.length).map(p=>p.n).slice(0,8).join('、')}${X.ppl.length-he>8?' 等':''}`:''}。${X.hasL&&X.gone.length?`這個月不在名單上的：${X.gone.join('、')}。`:''}`:'還沒有月底班，AI 會不知道月初該怎麼接。';
  const c=Object.entries(X.cols);$('#clw').hidden=!c.length;
  $('#cl').innerHTML=c.map(([h,l])=>`<div class="cl"><span class="sw" style="background:#${esc(h)}"></span><span>${esc(l.slice(0,3).join('、'))}${l.length>3?` 等 ${l.length} 人`:''}</span><select data-col="${esc(h)}" aria-label="這個底色的意思">${[['','沒有特別意思'],['L','leader'],['S','整個月不算人力']].map(([v,t])=>`<option value="${v}"${R.col[h]===v?' selected':''}>${t}</option>`).join('')}</select></div>`).join('');
  const u=Object.keys(X.unk0).filter(t=>!(isAB()&&/^AA\+?$/.test(t)));$('#cdw').hidden=!u.length;
  $('#cd').innerHTML=u.map(t=>`<div class="cl"><b>${esc(t)}</b><span class="mut">${X.unk[t]?`出現 ${X.unk[t]} 次`:'已設定'}</span><select data-code="${esc(t)}" aria-label="代碼意思">${[['','還沒決定（先略過）'],['OFF','休假'],['D','白班'],['E','小夜'],['N','大夜'],['A','行政班'],['K','上課／公務'],['=','其他白班時段（算白班人數）'],['-','不用管']].map(([v,n])=>`<option value="${v}"${(R.code[t]||'')===v?' selected':''}>${n}</option>`).join('')}</select>${R.code[t]==='='?`<span></span><input data-mean="${esc(t)}" placeholder="這個班幾點到幾點，例如 8-12、1-5" aria-label="${esc(t)} 的時間" value="${esc(R.mean[t]||'')}">`:''}</div>`).join('');
}
const dl=k=>k.map(D).join('、'),pn=c=>c&&c[0]==='='?c.slice(1):c==='*'?'色塊（上班）':SN[base(c)]||c;
function cfText(c){const m=c.m?'一定要休':'希望休';return{a:`要班表${m}，預排表已排${pn(c.P)}`,b:`要班表${m}，預排表是空白`,c:`要班表寫${pn(c.W)}，預排表${c.P?'寫'+pn(c.P):'是空白'}`,d:'預排表是休假，要班表沒有寫',e:`預排表寫${pn(c.P)}，要班表沒有寫`}[c.t]}
function cfOpt(c){return{a:[['off','給假'],['work','照預排上班']],b:[['off','給假'],['work','可以排班']],c:[['off','照要班表'],['work','照預排表']],d:[['off','給假'],['work','可以排班']],e:[['off','照預排表'],['work','不用管']]}[c.t]}
function rCf(){
  const l=conflicts(),u=l.filter(c=>!decOf(c)).length;
  $('#cfs').hidden=B.single;$('#cfh').textContent=l.length?`${l.length} 件事要你決定${u?`，還有 ${u} 件`:'，都選好了'}`:'兩張表沒有衝突';
  $('#cfp').textContent=l.length?'還沒選的，會先以「給假」處理。':'';$('#cfb').hidden=!l.length;
  $('#cf').innerHTML=l.map((c,i)=>{const d=decOf(c);return `<div class="cf"><div><p><b>${esc(c.n)}</b>（${SN[X.by[c.n].s]}）${dl(c.k)}</p><p class="t">${c.m&&c.W==='OFF'?'<span class="must">紅字</span>　':''}${esc(cfText(c))}${(t=>t.length?`　備註「${esc(t.join('、'))}」`:'')([...new Set(c.k.map(k=>X.by[c.n].T[k-1]).filter(Boolean))])}</p></div><div class="row">${cfOpt(c).map(([v,t])=>`<button data-c="${i}" data-v="${v}" aria-pressed="${d===v}">${t}</button>`).join('')}</div></div>`}).join('');
  return u;
}
const lk=()=>X.ppl.some(isL),ln_=s=>lk()?+R.l[s]:0;
function rHm(){
  const m=margins(),f=new Set(X.free);
  $('#hm').innerHTML=`<tr><th></th>${m.map(r=>`<th class="${f.has(r.k)?'h':''}">${r.k}<br>${WD[new Date(X.y,X.mo-1,r.k).getDay()]}</th>`).join('')}</tr>`+SH.map(s=>`<tr><th>${SN[s]}</th>${m.map(r=>{const d=r[s]-need(r.k,s),ld=r['l'+s]-ln_(s);return `<td class="${d<0||ld<0?'n':d<2?'z':''}" title="${D(r.k)} ${SN[s]}：可上班 ${r[s]} 人，需要 ${need(r.k,s)}；leader ${r['l'+s]} 位">${d>0?'+'+d:d}</td>`}).join('')}</tr>`).join('');
  const bad=[];m.forEach(r=>SH.forEach(s=>{const d=r[s]-need(r.k,s),ld=r['l'+s]-ln_(s);if(d<0||ld<0||R.dv[r.k+s]!=null)bad.push([r,s,d,ld])}));
  const real=bad.filter(b=>b[2]<0||b[3]<0);
  $('#shh').textContent=X.todo?`還有 ${X.todo} 人沒選班別，選完才能檢查人力`:!R.h.D?'每天人力夠不夠（先填每天人數）':real.length?`${real.length} 個班排不滿`:'每天人力都夠';
  $('#sh').innerHTML=!R.h.D||X.todo?'':(lk()?'':'<p class="must">還沒選 leader，所以沒有檢查 leader 人數。</p>')+bad.map(([r,s,d,ld])=>`<div class="sh"><div><b>${D(r.k)} ${SN[s]}</b>　${d<0?`少 ${-d} 人（可上班 ${r[s]} 人）`:ld<0?`leader 少 ${-ld} 位`:'人數已調整'}<div class="mut">${r.off[s].length} 人休假：${esc(r.off[s].join('、'))||'無'}${d<0&&r.more[s]?`。可請 ${r.more[s]} 位上月同班的人延續`:''}${d<0&&spL().some(q=>q.b===s)?`。可由${spL().filter(q=>q.b===s).map(q=>SN[q.a]).join('、')}支援`:''}</div></div><label>這天改成幾人<input inputmode="numeric" data-dv="${r.k}${s}" value="${need(r.k,s)}"></label></div>`).join('');
  return real;
}
function line1(p){const g={2:[],1:[],c:{}};for(let k=1;k<=X.days;k++){const w=want(p,k);if(!w.c)continue;if(w.c==='OFF')(w.lv===1?g[1]:g[2]).push(k);else (g.c[w.c]=g.c[w.c]||[]).push(k)}return g}
let ntOn=false;
function rPpl(){
  const FL=[...SH,...(X.ppl.some(p=>p.s==='A')?['A']:[]),...(X.todo?['']:[])];if(!FL.includes(flt)||!X.ppl.some(p=>p.s===flt))flt=FL.find(s=>X.ppl.some(p=>p.s===s))??'D';
  $('#flt').innerHTML=FL.map(s=>`<button data-s="${s}" aria-pressed="${flt===s}">${SN[s]||'還沒選'} ${X.ppl.filter(p=>p.s===s).length} 人</button>`).join('');
  $('#pt').innerHTML='<tr><th>姓名</th><th>本月班別</th><th>一定要休</th><th>希望休</th><th>指定班</th><th>月底班</th>'+(ntOn?'<th>備註</th>':'')+'</tr>'+X.ppl.filter(p=>p.s===flt).map(p=>{const g=line1(p),t=(isL(p)?'<span class="tag">leader</span>':'')+(R.con.includes(p.n)?'<span class="tag">契約</span>':'')+(whole(p.n)?'<span class="tag">不算人力</span>':'')+(p.n===R.adm?'<span class="tag">行政班</span>':'');return `<tr><td class="name">${esc(p.n)}${t}</td><td><select data-sh="${esc(p.n)}" aria-label="${esc(p.n)}的班別">${[['','選擇'],['D','白班'],['E','小夜'],['N','大夜'],['A','行政班']].map(([v,x])=>`<option value="${v}"${p.s===v?' selected':''}>${x}</option>`).join('')}</select></td><td>${g[2].join('、')||'－'}</td><td>${g[1].join('、')||'－'}</td><td>${Object.entries(g.c).map(([c,k])=>`${esc(pn(c))}${c.includes('+')&&c[0]!=='='?'(leader)':''} ${k.join('、')}`).join('；')||'－'}</td><td>${p.H.length?`${p.H[0]==='OFF'?'休':SN[p.H[0]]} ${p.H.length} 天`:'－'}</td>${ntOn?`<td>${esc(Object.entries(p.T.reduce((a,t,i)=>(t&&(a[t]=a[t]||[]).push(i+1),a),{})).map(([t,k])=>`${k.join('、')}：${t}`).join('；'))||'－'}</td>`:''}</tr>`}).join('');
}
let last={u:0,bad:[]};
function rOut(){
  rCt();if(isAB())rGap();{const v=spare(),n=X.ppl.length;$('#spr').textContent=v>n*.3?`照現在的人數，全部人合計會多出約 ${v} 天假，沒辦法每人剛好休 ${R.off} 天。`:v<-n*.3?`照現在的人數，全部人合計會少約 ${-v} 天假，沒辦法每人都休到 ${R.off} 天。`:''}last.u=rCf();rNt();last.bad=rHm();rPpl();
  const q=X.ppl.reduce((a,p)=>{const g=line1(p);return[a[0]+g[2].length,a[1]+g[1].length]},[0,0]);
  $('#kpi').innerHTML=`<div><b>${X.y-1911}.${X.mo}</b>${X.days} 天，假日 ${X.free.length} 天</div><div><b>${X.ppl.length}</b>位護理人員</div><div><b>${q[0]}</b>天一定要休</div><div><b>${q[1]}</b>天希望休</div><div class="${last.u||X.todo?'hot':''}"><b>${B.single?X.todo:last.u}</b>${B.single?'人還沒選班別':'件要你決定'}</div>`;
  $('#ost').textContent=X.todo?`還有 ${X.todo} 人沒選本月班別。`:!R.h.D?'先填每天人數，才能產生內容。':[B.single?'':last.u?`還有 ${last.u} 件沒決定，先以給假處理。`:'衝突都決定好了。',last.bad.length?`${last.bad.length} 個班人力不足，排班時會從其他班別借人。`:'每天人力都夠。'].join('');
  const no=!R.h.D||!!X.todo;remember();$('#dl').disabled=no||isAB()||R.rows.length!==3||X.ppl.some(p=>p.s==='A');$('#ai').disabled=$('#aitxt').disabled=$('#full').disabled=no;$('#code').checked=codeOn;$$('input[name=carry]').forEach(e=>e.checked=e.value===mode);$('#cyh').hidden=mode!=='1';$('#st').hidden=$('#c4').hidden=mode!=='2';rHr();$('#xl').hidden=mode==='2';$('#ai').textContent=mode==='2'?'2. 複製改條件的訊息':'2. 複製訊息';$('#go').textContent=mode==='2'?'3. 開啟 AI 助理，貼上 ↗':'3. 開啟 AI 助理，附檔並貼上 ↗';$('#gone').textContent=X.gone&&X.gone.length?`系統不會自動刪人，要手動刪掉 ${X.gone.join('、')}，不然後面的檔案傳不上去。`:'系統不會自動刪人，離職的人要手動刪掉，不然後面的檔案傳不上去。';$('#dr').textContent=`${X.y}/${X.mo}/1 到 ${X.y}/${X.mo}/${X.days}`;$('#c4').disabled=!!X.todo;$('#map').hidden=!codeOn;$('#xl').disabled=no;$('#pre').textContent=no?'':aiText(1);save();
}
function all(){build();rSheets();if(X){rRules();rOut()}save()}

/* ---------- LINE message ---------- */
function parseLine(){
  const t=R.line=$('#line').value,got=[],near=(n,a,b)=>{if(X.by[n])return n;let l=X.ppl.filter(p=>p.n.length===n.length&&[...n].filter((c,i)=>c!==p.n[i]).length===1);if(l.length>1){const w=l.filter(p=>p.P.slice(a-1,b).every(c=>c&&c!=='OFF'));if(w.length)l=w}return l.length===1?l[0].n:''},lost=[];
  sync();for(const [s,re] of [['D',/白班\D{0,3}(\d+)/],['E',/小夜班?\D{0,3}(\d+)/],['N',/大夜班?\D{0,3}(\d+)/]]){const m=re.exec(t);if(m){const r=R.rows.filter(r=>r.g===s).sort((a,b)=>(b.c===R.sc[s])-(a.c===R.sc[s]))[0];if(r)r.n=[+m[1],'','',''];sync();if(s==='D')got.push('每天人數')}}
  const L=t.split(/\n(?=\s*\d+[.、．])|\n{2,}/).map(x=>x.replace(/\n/g,''));const fix=[];
  L.forEach(x=>{
    if(/行政班/.test(x)&&!/不算人力/.test(x)){const f=X.ppl.map(p=>[x.indexOf(p.n),p.n]).filter(a=>a[0]>=0).sort((a,b)=>a[0]-b[0]).map(a=>a[1]);if(f.length){R.adm=f[0];R.sub=f.slice(1).join('、');got.push('行政班')}}
    if(/不算人力/.test(x)){R.nc=[];let y=x.replace(/([一-龥]{2,5})\s*[(（]\s*(\d+)\/(\d+)\s*[~～\-至]+\s*(\d+)\/(\d+)\s*[)）]/g,(_,n,a,b,c,d)=>{n=n.replace(/^(和|及|與)/,'');const q=near(n,+b,+d);if(!q)lost.push(n);else{if(q!==n)fix.push(`${n}→${q}`);R.nc.push({n:q,a:`${a}/${b}`,b:`${c}/${d}`})}return''});
      X.ppl.forEach(p=>{if(y.includes(p.n))R.nc.push({n:p.n,a:'',b:''})});if(R.nc.length)got.push(`不算人力 ${R.nc.length} 位`)}});
  rRules();rOut();$('#pmsg').textContent=(lost.length?`班表裡找不到：${lost.join('、')}，請在「不算人力」自己選。`:'')+(got.length?`已填好：${got.join('、')}${fix.length?`。名字已對照班表更正：${fix.join('、')}`:''}`:'沒有讀到可以填的內容，請直接在下面填');
}

/* ---------- schedule file ---------- */
/* contract staff: 28-day cycles counted from R.c0 (a Monday), 4 例 + 4 休 in each, at least one day off per Mon-Sun week */
const DAY=864e5,md=t=>{const d=new Date(t);return`${d.getUTCMonth()+1}/${d.getUTCDate()}`};
function spans(len){const a=Date.parse(R.c0+'T00:00:00Z'),f=Date.UTC(X.y,X.mo-1,1),l=Date.UTC(X.y,X.mo-1,X.days),o=[];if(isNaN(a))return o;
  for(let s=a+Math.floor((f-a)/DAY/len)*len*DAY;s<=l;s+=len*DAY){const e=s+(len-1)*DAY;o.push({s,e,a:Math.max(1,(s-f)/DAY+1),b:Math.min(X.days,(e-f)/DAY+1),pre:Math.max(0,(f-s)/DAY),done:e<=l})}return o}
/* days off already used between the start of a span and the end of last month; null when there is no roster to read */
function used(n,pre,only){if(!pre)return 0;const c=R.tl[n]||X.L[n],pd0=new Date(X.y,X.mo-1,0).getDate();if(!c?.length)return null;return c.slice(0,pd0).slice(-pre).filter(x=>x==='O'||(only?x==='AZ2':x==='AZ1'||x==='AZ2')).length}
const took=(n,c)=>c.pre?R.tk[n]!==''&&R.tk[n]!=null?+R.tk[n]:used(n,c.pre)??0:0;
function contract(){
  const cy=spans(28),wk=spans(7),c1=cy.find(c=>c.pre),bad=[];
  const left=(n,c)=>Math.max(0,+R.cn-took(n,c)),okW=(n,w)=>!w.pre||(used(n,w.pre,1)||0)<+R.cw;
  R.con.forEach(n=>{const p=X.by[n],can=(a,b)=>{let c=0;for(let k=a;k<=b;k++){const w=want(p,k).c;if(!w||w==='OFF')c++}return c};
    cy.filter(c=>c.done).forEach(c=>{const m=can(c.a,c.b);if(m<left(n,c))bad.push(`${n}：${D(c.a)} 到 ${D(c.b)} 要休 ${left(n,c)} 天，扣掉指定班只剩 ${m} 天能休`)});
    wk.filter(w=>w.done&&okW(n,w)).forEach(w=>{if(can(w.a,w.b)<+R.cw)bad.push(`${n}：${D(w.a)} 到 ${D(w.b)} 這週都有指定班，沒有例假`)})});
  return{cy,wk,c1,left,okW,bad}}
function conText(nm){
  if(!R.con.length)return[];const {cy,wk,left,okW,bad}=contract(),ns=l=>l.map(nm).join('、'),o=['','【契約人員】',`${ns(R.con)}。這 ${R.con.length} 人要符合四週 4 例 4 休：每四週至少休 ${R.cn} 天，而且週一到週日每週至少休 ${R.cw} 天。`,'這一條的優先順序最高，排在指定班和要假前面。排不出來時，告訴我是誰、哪一段不夠，不要自己放寬。'];
  cy.forEach(c=>{if(c.done){const g={};R.con.forEach(n=>(g[left(n,c)]=g[left(n,c)]||[]).push(n));const e=Object.entries(g).sort((a,b)=>b[1].length-a[1].length);
      o.push(`${D(c.a)} 到 ${D(c.b)}（四週是 ${md(c.s)} 到 ${md(c.e)}${c.pre?'，已扣掉上個月休過的':''}）：`+(e.length===1?`每人至少休 ${e[0][0]} 天。`:e.map(([v,l],i)=>i?`${ns(l)} 至少休 ${v} 天`:`一般至少休 ${v} 天`).join('；')+'。'))}
    else o.push(`${D(c.a)} 到 ${D(c.b)} 屬於下一個四週（${md(c.s)} 到 ${md(c.e)}），這個月只看每週的規定，剩下的下個月再補。`)});
  const w=wk.filter(w=>w.done),f=w[0]?.pre?R.con.filter(n=>!okW(n,w[0])):[];
  o.push(`每週：${w.map(w=>`${D(w.a)} 到 ${D(w.b)}`).join('、')}，每段每人至少休 ${R.cw} 天。`+(f.length?`${ns(f)} 第一段上個月底已經休過例假，可以不休。`:''));
  o.push(mode==='0'?'請照上面這幾段建立契約用的日期群組。':'系統裡如果已經有契約用的日期群組（例如 week1、28day），把日期改成上面這幾段。');
  if(bad.length)o.push('已知排不出來，請先問我：'+bad.map(t=>codeOn?t.replace(/^[^：]+/,nm):t).join('；')+'。');
  return o}
function rAd(){
  if(!isAB())return;const l=X.ppl.filter(p=>p.s==='A'),o=(n,f)=>`<select data-ad="${esc(n)}" data-k="${f}" aria-label="${esc(n)}${f==='w'?'平日':'假日'}順序">${['不上',...l.map((_,i)=>`第 ${i+1} 順位`)].map((t,i)=>`<option value="${i||''}"${(+R.ad[n]?.[f]||0)===i?' selected':''}>${t}</option>`).join('')}</select>`;
  $('#ado').innerHTML=`<table><tr><th>行政班人員</th><th>平日</th><th>假日</th><th>沒輪到行政班時</th></tr>${l.map(p=>`<tr><td>${esc(p.n)}</td><td>${o(p.n,'w')}</td><td>${o(p.n,'h')}</td><td><select data-ad="${esc(p.n)}" data-k="o" aria-label="${esc(p.n)}沒輪到時"><option value="">上白班</option><option value="y"${R.ad[p.n]?.o==='y'?' selected':''}>休假，只上行政班</option></select></td></tr>`).join('')}</table>`;rGap()}
function rGap(){$('#adg').innerHTML=adGap().map(k=>`<div class="sh"><div><b class="must">${D(k)} 沒有人上行政班</b><div class="mut">${esc(adL(k,1).map(p=>p.n).join('、'))||'排順位的人'}都要休或上課</div></div><label>這天改由誰上<select data-ag="${k}"><option value="">還沒決定</option>${X.ppl.filter(p=>!['OFF','K'].includes(want(p,k).c)&&(p.s==='A'||p.s==='D')).map(p=>`<option${R.ag[k]===p.n?' selected':''}>${esc(p.n)}</option>`).join('')}</select></label></div>`).join('')}
function rSp(){const q=(v,i,f)=>`<select data-sp="${i}" data-k="${f}" aria-label="${f==='a'?'誰支援':'支援哪一班'}">${SH.map(x=>`<option value="${x}"${x===v?' selected':''}>${{D:'白班',E:'小夜',N:'大夜'}[x]}${f==='a'?'的人':''}</option>`).join('')}</select>`;
  $('#sp').innerHTML=R.sp.map((r,i)=>`<div class="nc">${q(r.a,i,'a')}${q(r.b,i,'b')}<input data-sp="${i}" data-k="n" inputmode="numeric" value="${esc(r.n)}" placeholder="最多幾天" aria-label="每人每月最多幾天"><button data-spx="${i}" aria-label="刪除">✕</button></div>`).join('')||'<p class="mut">目前不開放跨班支援。</p>'}
function rCon(){
  $('#ctl').innerHTML=X.ppl.map(p=>`<button data-ct="${esc(p.n)}" aria-pressed="${R.con.includes(p.n)}">${esc(p.n)}</button>`).join('');
  $('#cts').innerHTML=`<label><span>四週起算日（星期一）</span><input type="date" data-cr="c0" value="${esc(R.c0)}"></label><label><span>四週至少休幾天</span><input inputmode="numeric" data-cr="cn" value="${esc(R.cn)}"></label><label><span>每週至少休幾天</span><input inputmode="numeric" data-cr="cw" value="${esc(R.cw)}"></label>`;
  rCt()}
function rCt(){
  const on=R.con.length>0;$('#ctn').textContent=on?`${R.con.length} 位契約，其他 ${X.ppl.length-R.con.length} 位當公職。`:'還沒選。放上個月的班表 PDF 會自動選（有「休息日 AZ1」的人），也可以自己點。';
  $('#ctw').hidden=!on;if(!on)return;
  const {cy,c1,left,bad}=contract();if(!cy.length){$('#ctp').textContent='起算日要填日期。';$('#ctt').innerHTML='';return}
  $('#ctp').innerHTML=cy.map(c=>`<b>${md(c.s)} 到 ${md(c.e)}</b>：${c.done?`${D(c.b)} 前要休滿 ${esc(R.cn)} 天`:`這個月只看每週至少 ${esc(R.cw)} 天，剩下的下個月補`}`).join('<br>')+(new Date(R.c0+'T00:00:00Z').getUTCDay()!==1?'<br><span class="must">起算日不是星期一，請確認。</span>':'')+bad.map(t=>`<br><span class="must">${esc(t)}</span>`).join('');
  const c=c1&&c1.done?c1:null;
  $('#ctt').innerHTML=c?`<table><tr><th>契約人員</th><th>${md(c.s)} 到上月底已休</th><th>${D(c.b)} 前還要休</th></tr>${R.con.map(n=>`<tr><td>${esc(n)}</td><td><input inputmode="numeric" data-tk="${esc(n)}" value="${esc(R.tk[n]??used(n,c.pre)??'')}" placeholder="沒資料，當 0" aria-label="${esc(n)} 已休天數"></td><td>${left(n,c)} 天</td></tr>`).join('')}</table>`:''}
function spec(){
  const P=X.ppl,d2=k=>String(k).padStart(2,'0'),all=Array.from({length:X.days},(_,i)=>i+1),F=X.free,Wk=all.filter(k=>!F.includes(k)),stu=P.filter(p=>whole(p.n)).map(p=>p.n),nur=P.map(p=>p.n).filter(n=>!stu.includes(n)),adm=[...new Set([R.adm,...names(R.sub)])].filter(Boolean),lead=P.filter(p=>isL(p)&&p.n!==R.adm).map(p=>p.n);
  const GN={D:'Day People',E:'Evening People',N:'Night People'},SG={D:'Day',E:'Evening',N:'Night'},pr=[],rq=(person,date,shift,w)=>date.length&&person.forEach(n=>shift.forEach(t=>pr.push({type:'shift request',person:[n],date,shiftType:[t],weight:w}))),INF=-Infinity;
  const dates=l=>l.map(d2);
  pr.push({type:'at most one shift per day'});
  for(const s of SH){const by={};all.forEach(k=>{const n=Math.max(0,need(k,s)-R.l[s]);(by[n]=by[n]||[]).push(k)});
    if(R.l[s]>0)pr.push({type:'shift type requirement',shiftType:[s+'+'],requiredNumPeople:+R.l[s],qualifiedPeople:['Senior Nurses'],date:['ALL'],weight:-1});
    for(const n in by)pr.push({type:'shift type requirement',shiftType:[s],requiredNumPeople:+n,qualifiedPeople:['All Nurses'],date:dates(by[n]),weight:-1})}
  if(adm.length)pr.push({type:'shift type requirement',shiftType:['A'],requiredNumPeople:1,qualifiedPeople:['Admin People'],date:['ALL'],weight:-1});
  P.forEach(p=>{const g={};for(const k of all){const w=want(p,k);let c=w.c;if(!c)continue;const learn=ncOn(p.n,k)||stu.includes(p.n);if(c!=='OFF'&&c!=='K'&&c!=='A'&&learn)c=base(c)+'~';if(c!=='OFF'&&/^[DEN]$/.test(c)&&lead.includes(p.n))c=SG[c];
      const key=c+'|'+(c==='OFF'?{1:1e7,2:1e10,3:2e9}[w.lv]:3e10);(g[key]=g[key]||[]).push(k)}
    for(const key in g){const [c,w]=key.split('|');rq([p.n],dates(g[key]),[c],+w)}
    if(!stu.includes(p.n)){const l=all.filter(k=>ncOn(p.n,k)&&!['OFF','K'].includes(want(p,k).c)),r=all.filter(k=>!l.includes(k));
      if(l.length){rq([p.n],dates(l.filter(k=>!want(p,k).c)),[p.s+'~'],3e10);rq([p.n],dates(l),['D','D+','E','E+','N','N+'],INF);rq([p.n],dates(r),['Student Shifts'],INF)}}});
  const lr=new Set(R.nc.map(r=>r.n));rq(nur.filter(n=>!lr.has(n)),['ALL'],['Student Shifts'],INF);
  if(R.adm){rq([R.adm],['ALL'],['D','D+','Evening','Night'],INF);rq([R.adm],dates(Wk),['A'],1e6);rq([R.adm],dates(F),['A'],-1e6)}
  names(R.sub).forEach((n,i)=>rq([n],['ALL'],['A'],Math.max(1,1000/10**i)));
  rq(P.map(p=>p.n).filter(n=>!adm.includes(n)),['ALL'],['A'],INF);
  const aft=all.filter(k=>k>R.tr),bef=all.filter(k=>k<=R.tr);
  for(const s of SH)for(const o of SH)if(o!==s){rq([GN[s]],dates(aft),[SG[o]],spL().some(q=>q.a===s&&q.b===o)?-1e6:-2e10);const prev=P.filter(p=>p.s===s&&p.hs===o).map(p=>p.n),non=P.filter(p=>p.s===s&&p.hs!==o).map(p=>p.n);rq(prev,dates(bef),[SG[o]],-1e8);rq(non,dates(bef),[SG[o]],-2e10)}
  if(stu.length){rq(stu,dates(F),['OFF'],1e5);rq(stu,dates(Wk),['Student Shifts'],1e5);rq(stu,['ALL'],['D','D+','E','E+','N','N+'],INF)}
  rq(['ALL'],['ALL'],['K'],-1e9);
  const suc=(pattern,weight,description)=>pr.push({type:'shift type successions',description,person:['ALL'],pattern,date:['ALL'],weight});
  suc(['Day','Night'],INF,'白班不接大夜');suc(['Evening','Night'],INF,'小夜不接大夜');suc(['Evening','Day'],INF,'小夜不接白班');suc(['Night','Day'],INF,'大夜不接白班');suc(['Night','Evening'],-1e9,'大夜盡量不接小夜');suc(['Day','Evening'],-1e8,'換班前盡量先休假');
  suc(Array(+R.run+1).fill('ALL'),INF,`最多連上 ${R.run} 天`);if(+R.soft<+R.run)suc(Array(+R.soft+1).fill('ALL'),-1e5,`盡量不連上超過 ${R.soft} 天`);
  suc(['OFF','OFF','OFF','OFF'],-1e6,'沒有要假時避免四天以上連假');suc(['OFF','ALL','OFF'],-1000,'盡量不要休一天上一天');for(const s of ['Day','Evening','Night','OFF'])suc([s,s],1,'同班盡量連續');
  const cnt=(person,countDates,target,description)=>person.length&&pr.push({type:'shift count',description,person,countDates,countShiftTypes:['OFF'],expression:'|x - T|^2',target,weight:-1000});
  const all1=P.map(p=>p.n).filter(n=>n!==R.adm);cnt(['ALL'],['ALL'],+R.off,'休假天數盡量平均');const ft=Math.round(F.length*R.off/X.days),grp=s=>P.filter(p=>p.s===s&&p.n!==R.adm&&!stu.includes(p.n)).map(p=>p.n);
  cnt([...grp('D'),...grp('E')],dates(F),ft,'假日休假盡量平均');cnt(grp('N'),dates(F.map(k=>k+1).filter(k=>k<=X.days)),ft,'大夜的假日晚一天算');
  spL().forEach(r=>{const l=P.filter(p=>p.s===r.a&&!stu.includes(p.n)).map(p=>p.n);l.length&&pr.push({type:'shift count',description:'跨班支援每人每月上限',person:l,countDates:dates(aft),countShiftTypes:[SG[r.b]],expression:'x <= T',target:+r.n,weight:1e11})});
  if(R.con.length){const {cy,wk,left,okW}=contract(),mn=(person,a,b,target,description)=>person.length&&target>0&&pr.push({type:'shift count',description,person,countDates:dates(all.filter(k=>k>=a&&k<=b)),countShiftTypes:['OFF'],expression:'x >= T',target,weight:1e11});
    cy.filter(c=>c.done).forEach(c=>{const g={};R.con.forEach(n=>(g[left(n,c)]=g[left(n,c)]||[]).push(n));for(const v in g)mn(g[v],c.a,c.b,+v,`契約四週至少休 ${R.cn} 天`)});
    wk.filter(w=>w.done).forEach(w=>mn(R.con.filter(n=>okW(n,w)),w.a,w.b,+R.cw,'契約每週至少一天例假'))}
  const it=(id,d)=>({id,description:d}),G=(id,members,d)=>({id,members,description:d||''});
  return{apiVersion:'alpha',description:`${X.y-1911}年${X.mo}月`,
    dates:{range:{startDate:`${X.y}-${d2(X.mo)}-01`,endDate:`${X.y}-${d2(X.mo)}-${d2(X.days)}`},groups:[G('WORKDAY',dates(Wk),'平日'),G('FREEDAY',dates(F),'假日')]},
    people:{items:P.map(p=>({id:p.n,description:'',...(p.H.length?{history:p.H}:{})})),groups:[...SH.map(s=>G(GN[s],P.filter(p=>p.s===s).map(p=>p.n),SN[s])),G('All Nurses',nur,'計入人力'),G('Senior Nurses',lead,'leader'),...(adm.length?[G('Admin People',adm,'可上行政班')]:[]),...(stu.length?[G('Students',stu,'整月不算人力')]:[])]},
    shiftTypes:{items:[it('D','白班'),it('D+','白班 leader'),it('E','小夜'),it('E+','小夜 leader'),it('N','大夜'),it('N+','大夜 leader'),it('A','行政班'),it('D~','白班，不算人力'),it('E~','小夜，不算人力'),it('N~','大夜，不算人力'),it('K','上課／公務')],groups:[G('Day',['D','D+','A','D~','K']),G('Evening',['E','E+','E~']),G('Night',['N','N+','N~']),G('Student Shifts',['D~','E~','N~'])]},
    preferences:pr};
}
const ys=v=>v===-Infinity?'-.inf':v===Infinity?'.inf':typeof v==='number'?String(v):"'"+String(v).replace(/'/g,"''")+"'",yl=v=>Array.isArray(v)?`[${v.map(ys).join(', ')}]`:ys(v);
function yaml(o,ind=''){return Object.entries(o).map(([k,v])=>Array.isArray(v)&&typeof v[0]==='object'?`${ind}${k}:\n`+v.map(x=>yaml(x,ind+'    ').replace(ind+'    ',ind+'  - ')).join(''):v&&typeof v==='object'&&!Array.isArray(v)?`${ind}${k}:\n${yaml(v,ind+'  ')}`:`${ind}${k}: ${yl(v)}\n`).join('')}
const endCsv=nm=>X.ppl.filter(p=>p.H.length).map(p=>`${nm(p.n)},${raw(p.H[0])},${p.H.length}`).join('\n');
let codeOn=false;try{codeOn=localStorage.getItem(KEY+':code')==='1'}catch(e){}
const nmOf=()=>{const m=new Map(X.ppl.map((p,i)=>[p.n,'P'+String(i+1).padStart(2,'0')]));return n=>codeOn?m.get(n)||n:n};
let mode='2',carry=true;try{mode=localStorage.getItem(KEY+':mode')||'2'}catch(e){}carry=mode!=='0';
function how(xl){
  const ok=(conflicts().some(c=>!decOf(c))?'除了最後「還在確認」的幾格，':'')+'資料都已經跟護理長確認過，照著做，不用再逐項問。'+(xl?'人員、每天人數和要班都在附件 Excel，請先讀完每一張工作表。':''),
  chk='開始最佳化之前，先檢查整個月每天每班夠不夠人。排不出來時，一次列出全部問題，寫清楚哪一天、哪一班、缺幾個人，不要只說無可行解。',
  ord=(R.con.length?'契約 4 例 4 休 ＞ ':'')+'月初預排＝指定班 ＞ 一定要休 ＞ 不跨班別 ＞ 希望休 ＞ 避免長連假 ＞ 休假平均、少連班',
  end=['不可以自己降低人數或 leader 人數。','用臺灣護理長看得懂的話回答，不要用群組、權重、軟性偏好這類詞。'];
  if(mode==='2')return['以瀏覽器裡目前的設定為底，沿用原本的規則、班別和權重，只改這個月不同的條件。如果目前沒有設定，先告訴我。',
  '人員名單、上個月月底班、每個人的休假和指定班，我已經自己上傳好了，不要新增、刪除或修改，權重也不要動。'+`如果 CSV 是附在這裡要你匯入的：Request_high 全部是一定要給的，用原本高的那一級權重；Request_all 是希望休，用原本低的那一級，兩份都有的格子以 Request_high 為準。月底班第三欄是連續天數，要照天數填，不是只有前一天。`,'下面的條件都已經跟護理長確認過，照著改，不用再逐項問。',
  `先檢查日期是不是 ${X.y}-${String(X.mo).padStart(2,'0')}-01 到 ${X.y}-${String(X.mo).padStart(2,'0')}-${X.days}。所有日期群組都要改成這個月的：WORKDAY、FREEDAY，以及自己取名的平日、假日、大夜假日、月初幾天和之後的群組。`,
  '更新各班人員、leader、'+(R.con.length?'契約人員、':'')+'可上行政班、不計人力。如果有「上個月各班人員」這種名單，更新前先把目前的三班名單抄過去。上個月沒有的人要補進去，離開的人要拿掉。',
  '清掉只限上個月某幾天的人數例外，換成這個月的。','對整個班別的人都適用的規則要保留。如果舊規則和這裡寫的不一樣，以這裡為準，並列出改了哪幾條。',chk,...end];
  if(!carry)return['這是第一次使用，系統裡還沒有日期、人員、班別和規則。請從空白開始，照下面的內容全部建好，不要沿用瀏覽器裡原本的設定。'+ok+(codes0().some(x=>!x.h)?'只有時間寫「待確認」的班別要先問我。':''),'匯入臺灣國定假日，建立 WORKDAY 和 FREEDAY，再跟下面的假日核對。分平日和假日的規則一律用這兩個群組，不要用 WEEKDAY、WEEKEND。週六、週日、國定假日人數不同時，另外建日期群組。',chk,`人的要求（休假、指定班）用高權重，不要設成絕對不能違反，避免整份排不出來。優先順序：${ord}。前一級的權重要比後一級大很多，希望休不可以跟平均用一樣的權重。`,...end];
  return['以瀏覽器裡目前的設定（上個月的）為底，沿用原本的規則、班別和權重，只改這個月不同的地方。如果目前沒有設定，先告訴我，不要自己從零建立。',ok,
  '下面這些是上個月的資料，要先整批清掉，再換成這個月的，不可以跟舊的疊在一起：\n   - 日期範圍，還有所有日期群組（WORKDAY、FREEDAY，以及自己取名的平日、假日、大夜假日、月初幾天和之後的群組）\n   - 人員名單、三班人員、leader、可上行政班、不計人力的名單，以及上個月各班人員的名單\n   - 每個人的上個月月底班\n   - 每個人自己的休假和指定班\n   - 只限某幾天的人數例外',
  '對整個班別的人都適用的規則要保留，只更新裡面的名單和日期。如果舊規則和這裡寫的不一樣，以這裡為準，並列出改了哪幾條。',
  '一定要休和希望休，沿用原本兩級的權重。原本沒有分級的話，照這個順序，前一級比後一級大很多：'+ord+'。人的要求不要設成絕對不能違反，避免整份排不出來。',
  `如果舊設定禁止一般人上 ${SH.map(q=>raw(q+'~')).join('、')}，要讓「不計人力」的人在那幾天可以上。`,chk,...end];
}
/* first use only: the system has no shift types yet, so every code needs its hours and what it counts as */
const HR0={D:'08:00-16:00',E:'16:00-24:00',N:'00:00-08:00',AB:'08:00-16:00',AC:'16:00-24:00',AD:'00:00-08:00',AA:'08:00-12:00、13:00-17:00','AA+':'08:00-12:00、13:00-17:00','12-08':'12:00-20:00'};
function codes0(){
  const o=[],add=(c,g,w)=>{if(c&&!o.some(x=>x.c===c))o.push({c,g,w})},nm3={D:'白班',E:'小夜',N:'大夜',X:'不計入三班人數'},w=new Set();
  X.ppl.forEach(p=>{for(let k=1;k<=X.days;k++){const c=want(p,k).c;if(c&&c!=='OFF')w.add(c)}});
  R.rows.forEach(r=>{if(r.c&&rv(r,0)!=='')add(r.c,r.g,r.g==='X'?nm3.X:`${nm3[r.g]}${r.c==='AA'?'的二頭班':r.c==='12-08'?'的晚時段':''}，算${nm3[r.g]}人數`)});
  if(isAB()&&(ordOn()||w.has('AA+')||X.ppl.some(p=>p.s==='A')))add('AA+','D',ordOn()?'行政班，也當白班看':'二頭班，而且當天是 leader');
  if(!isAB()&&R.rows.some(r=>+r.l>0))SH.forEach(q=>add(raw(q+'+'),q,`${nm3[q]}，而且當天是 leader，算在${nm3[q]}人數裡`));
  if(R.adm||w.has('A'))add('A','D','行政班，也當白班看，不算白班人數');
  if(w.has('K'))add('K','D','上課或公務，算上班、當白班看，不計人力');
  if(!isAB()&&(R.nc.length||X.ppl.some(p=>whole(p.n))))SH.forEach(q=>add(raw(q+'~'),q,`${nm3[q]}，給不計人力的人用，不算人數`));
  [...w].filter(c=>!/^[DENA]$|^AA\+?$|^K$/.test(c)).forEach(c=>{const b=base(c),r=raw(c);if(o.some(x=>x.c===r))return;if(/^[DEN]\+$/.test(c))return;add(r,SH.includes(b)?b:'D',`${nm3[b]||'白班'}${R.mean[c]?`（${R.mean[c]}）`:''}`)});
  return o.map(x=>({...x,h:R.hr[x.c]??HR0[x.c]??(/[~+]$/.test(x.c)?R.hr[x.c.slice(0,-1)]??HR0[x.c.slice(0,-1)]:'')??''}))}
function rHr(){$('#hrw').hidden=mode!=='0';$('#st0').hidden=mode!=='0';if(mode!=='0'||X.todo)return;const l=codes0(),a=document.activeElement?.dataset?.hr;
  $('#hrt').innerHTML=l.map(x=>`<label class="hr"><b>${esc(x.c)}</b><input data-hr="${esc(x.c)}" value="${esc(x.h)}" placeholder="還沒填" aria-label="${esc(x.c)} 上下班時間"><span>${esc(x.w)}</span></label>`).join('');const n=l.filter(x=>!x.h).map(x=>x.c);$('#hrm').textContent=n.length?`${n.join('、')} 還沒填時間，會請 AI 先問你。`:'';if(a)$(`[data-hr="${CSS.escape(a)}"]`)?.focus()}
const people=nm=>{const n=X.ppl.filter(p=>p.fresh).map(p=>nm(p.n)),g=(X.gone||[]).length,m=X.ppl.filter(p=>p.hs&&p.s!=='A'&&p.hs!==p.s).length;return X.hasL?[`跟上個月比：${n.length?`新增 ${n.join('、')}；`:'沒有新增人員；'}${g?`${codeOn?`${g} 位`:X.gone.join('、')} 這個月不在名單上，要移除；`:'沒有人離開；'}${m} 人換了班別，以這個月的為準。`]:[]};
function adText(nm){
  const l=f=>X.ppl.filter(p=>p.s==='A'&&+R.ad[p.n]?.[f]>0).sort((a,b)=>R.ad[a.n][f]-R.ad[b.n][f]).map(p=>p.n),w=l('w'),h=l('h'),j=q=>q.map(nm).join('，再來 '),P=X.ppl.filter(p=>p.s==='A').map(p=>p.n),only=P.filter(n=>R.ad[n]?.o==='y'),oth=P.filter(n=>!only.includes(n)),nw=h.filter(n=>!w.includes(n)),nh=w.filter(n=>!h.includes(n)),g=adGap(),o=['','【行政班】'];
  o.push(aaIn()?'AA+ 就是行政班，每天一定要有 1 人，另外算，不在 AA 和白班的人數裡，也算當天的 leader。':'AA+ 就是行政班，每天的人數寫在上面，也算當天的 leader。');
  o.push(`由誰上照順序，是盡量：平日 ${j(w)||'沒有指定'}；假日 ${j(h)||'沒有指定'}。要班指定 AA+ 的日子照要班。`);
  if(nw.length)o.push(`${nw.map(nm).join('、')} 平日不上 AA+。`);if(nh.length)o.push(`${nh.map(nm).join('、')} 假日不上 AA+。`);
  if(only.length)o.push(`${only.map(nm).join('、')} 只上 AA+，不上其他班。`);if(oth.length)o.push(`${oth.map(nm).join('、')} 沒上 AA+ 的日子上 AB 或 AA，算在白班人數裡。`);
  const d=g.filter(k=>R.ag[k]),u=g.filter(k=>!R.ag[k]);if(d.length)o.push(`例外：${d.map(k=>`${D(k)} 由 ${nm(R.ag[k])} 上 AA+`).join('、')}，因為排順位的人那天都不在。`);if(u.length)o.push(`${dl(u)} 排順位的人都要休或上課，還沒決定誰上，請先問我。`);
  return o}
function aiText(xl){
  const own=mode==='2';if(own)xl=0;
  const nm=nmOf(),ns=l=>l.map(nm).join('、'),P=X.ppl,stu=P.filter(p=>whole(p.n)),lr=R.nc.filter(r=>r.n&&(pd(r.a)||pd(r.b))),sub=names(R.sub),all=Array.from({length:X.days},(_,i)=>i+1),d2=k=>String(k).padStart(2,'0'),L=[];
  L.push(`請${carry?own?'把目前的設定改成':'把上個月的設定改成':'建立'} ${X.y} 年 ${X.mo} 月（${X.y}-${d2(X.mo)}-01 到 ${X.y}-${d2(X.mo)}-${d2(X.days)}）的護理排班，然後直接執行最佳化。`,'',
  '【怎麼做】',...how(xl).map((t,i)=>`${i+1}. ${t}`),
  '',...(mode==='0'?['【班別】','請新增這些班別，代碼照寫，不要改名：',...codes0().map(x=>`${x.c}：${x.h||'時間待確認'}，${x.w}`),'休假用系統原本就有的 OFF。']:['【代碼】',isAB()?`AB 白班、AA 二頭班（8-12、1-5，也是白班）、AA+ 二頭班而且當天是 leader、AC 小夜、AD 大夜、K 上課或公務（算上班，不計人力）。只用系統裡原本就有的班別代碼，不要自己新增或改名。`:`${raw('D')} 白班、${raw('E')} 小夜、${raw('N')} 大夜、A 行政班、K 上課或公務（算上班，不計人力）。${SH.map(q=>raw(q+'+')).join('、')} 是當天的 leader。${R.nc.length||X.ppl.some(p=>whole(p.n))?`不計人力的人用 ${mode==='2'?'K':SH.map(q=>raw(q+'~')).join('、')}。`:''}`,...Object.keys(R.code).filter(t=>!(isAB()&&/^AA\+?$/.test(t))&&R.code[t]==='='&&X.unk0[t]).map(t=>`${t}：白班的另一種時段${R.mean[t]?`（${R.mean[t]}）`:''}，算在白班人數裡${t.endsWith('+')?'，而且當天是 leader，也算在 leader 人數裡':''}。系統裡沒有這個班別的話請新增。`)]),
  '','【日期】',`假日：${X.free.map(D).join('、')}。其他都是平日。`,
  '','【每天人數】',...(xl?['看「每天人數」表。']:[]));

  if(!xl)R.rows.filter(r=>r.c&&rv(r,0)!=='').forEach(r=>{const v=[0,1,2,3].map(q=>rv(r,q)),same=v.every(x=>x===v[0]);L.push(`${r.c}（${{D:'白班',E:'小夜',N:'大夜',X:'不計入三班人數'}[r.g]}）：${same?`每天 ${v[0]} 人`:DT.map((t,q)=>`${t} ${v[q]} 人`).join('、')}${+r.l?`，其中 ${r.l} 位 leader`:''}`)});
  if(isAB()&&R.rows.some(r=>r.c==='AA')&&R.ar)L.push('AA 由白班的人輪流，盡量每天換人。');
  if(isAB()&&aaIn()&&!ordOn())L.push('AA+ 只有要班指定的日子才排，算在 AA 的人數裡，也算當天的 leader。');
  const xs=R.ex.filter(e=>e.c&&pd(e.d)&&e.v!==''&&e.v!=null);if(xs.length&&!xl)L.push('只有這幾天不同：'+xs.map(e=>`${D(pd(e.d))} ${e.c} ${e.v} 人`).join('、'));
  const dv=Object.keys(R.dv);if(!xl&&dv.length)L.push('例外：'+dv.map(x=>`${D(x.slice(0,-1))} ${SN[x.slice(-1)]} ${R.dv[x]} 人`).join('、'));
  L.push('人數是剛好，不多也不少，leader 含在裡面。');
  if(mode==='0'){const e=R.rows.find(r=>+r.l>0&&+rv(r,0)>+r.l);if(e)L.push(`leader 要分開設名額，但總人數不變。例如 ${e.c} 平日 ${rv(e,0)} 人、其中 leader ${e.l} 位，就是一般 ${rv(e,0)-e.l} 人加 leader ${e.l} 人，不是 ${+rv(e,0)+ +e.l} 人。${isAB()?`需要的話可以新增 ${e.c}+ 這種 leader 專用的班別。`:''}`);
    if(e||lk())L.push('誰可以當 leader，只看人員資料裡的 leader 欄。護理長、副護理長沒有標的話就不算。'+(isAB()?'上 AA+ 的人例外，當天算 leader。':''))}
  if(R.adm)L.push('','【行政班】',`每天 1 人，不算在白班人數裡。${nm(R.adm)} 平日上行政班，假日休假，不上其他班，也不當 leader。`+(sub.length?`不在時由 ${ns(sub)} 依序代理，代理的人平常上白班。`:''));
  const tl=notes().filter(c=>R.nd[ck(c,c.k[0])]==='tell');if(tl.length)L.push('','【個別限制】',...tl.map(c=>`${nm(c.n)}（${dl(c.k)}）：${c.t}`));
  const ag=P.filter(p=>p.s==='A').map(p=>p.n);if(ag.length&&ordOn())L.push(...adText(nm));else if(ag.length)L.push('','【行政班】',`${ns(ag)}。${isAB()?'平日上 AA+、AA 或 AB':'平日上班'}，${R.ac==='y'?'算在白班人數裡':'不算在白班人數裡'}。`);
  if(xl)L.push('','【附件 Excel】','「人員」：本月班別、leader、不計人力的期間，還有上個月月底最後一個班別和連續天數（連上天數和接班要接著算）。不計人力的人照常上班，只是不算人數。整個月不計人力的人，平日上班，假日盡量休。','「要班」：每人每天的要求。「必休」一定要休，「希望休」盡量給，「預排休」是月初排好的，不要調動；班別代碼、A、K 是指定班，一定要排；空白是沒有要求。'+(isAB()?'':'「'+raw('N')+'/'+raw('N+')+'」這種寫法，是 leader 當天一定要上那個班，要不要當 leader 都可以，算 leader 人數時請把他算進去。'),'「每天人數」：每天三班各要幾人、幾位 leader。');
  else{L.push('','【本月班別】');SH.forEach(s=>{const g=P.filter(p=>p.s===s);L.push(`${SN[s]}（${g.length} 人）：${ns(g.map(p=>p.n))}`)});
  L.push('','【leader】',ns(P.filter(p=>isL(p)&&p.n!==R.adm).map(p=>p.n))||'無',...(isAB()?['leader 照系統原本的設定處理，除了 AA+ 沒有另外的 leader 代碼。']:[]));
  if(stu.length||lr.length){L.push('','【不計人力】');if(stu.length)L.push(`整個月：${ns(stu.map(p=>p.n))}。平日上班，假日盡量休。`);if(lr.length)L.push(...lr.map(r=>`${nm(r.n)}：${r.a||D(1)} 到 ${r.b||D(X.days)}，照常上班，只是不計入人數`))}
  if(!own)L.push('','【上個月月底班】格式是「姓名,最後班別,連續幾天」，連上天數和接班要接著算。',endCsv(nm)||'沒有資料')}
  L.push(...conText(nm));
  L.push('','【接班和連班】','小夜不能接白班或大夜，白班不能接大夜，大夜不能接白班，大夜盡量不接小夜。'+(isAB()?'AB、AA、AA+、K 都當白班看。':'A 和 K 當白班看。'),`最多連上 ${R.run} 天，盡量不超過 ${R.soft} 天，從上個月月底接著算。`,`${D(R.tr)} 以前可以延續上個月的班別，但盡量少用；之後${spL().length?'除了下面的跨班支援，':''}都上本月班別。換班別前盡量先休假。`,'同一種班盡量連續，盡量不要休一天、上一天、又休一天。');
  if(spL().length)L.push('','【跨班支援】',...spL().map(r=>`${SN[r.a]} 的人可以支援 ${SN[r.b]}，每人每月最多 ${r.n} 天，人不夠時才用。`),'沒寫到的跨班支援一律不可以。'+(+R.tr?`${D(1)} 到 ${D(R.tr)} 延續上個月班別的不算在內。`:''));
  L.push('','【休假】',`每人目標 ${R.off} 天，盡量平均。假日休假也盡量平均，大夜的假日晚一天算。`,'沒有要假的人，避免連休 4 天以上，用重罰，不要直接禁止。',...(v=>v>P.length*.3?[`照上面的人數，全部人合計會多出約 ${v} 天假。人數還是維持剛好，每人至少休 ${R.off} 天，多的平均分給大家。`]:v<-P.length*.3?[`照上面的人數，全部人合計會少約 ${-v} 天假。人數還是維持剛好，少的平均分攤，並列出誰休不到 ${R.off} 天。`]:[])(spare()));
  if(carry)L.push('','【人員異動】',...(X.hasL?people(nm):['沒有上個月班表，請用這個月的名單比對']));
  const F={2:[],3:[],1:[],c:[]};P.forEach(p=>{const o={1:[],2:[],3:[]},c={};all.forEach(k=>{const w=want(p,k);if(!w.c)return;if(w.c==='OFF')o[w.lv].push(k);else(c[raw(w.c)]=c[raw(w.c)]||[]).push(k)});for(const q of [1,2,3])if(o[q].length)F[q].push(`${nm(p.n)}：${o[q].join('、')}`);const e=Object.entries(c);if(e.length)F.c.push(`${nm(p.n)}：${e.map(([x,k])=>`${isL(p)&&!isAB()&&Object.values(R.sc).includes(x)?`${x}/${x}+（可當 leader）`:x} ${k.join('、')}`).join('；')}`)});
  if(!xl&&!own)L.push('',`【指定班】一定要排（數字是幾號）`,...(F.c.length?F.c:['無']),'',`【月初預排休假】不要調動`,...(F[3].length?F[3]:['無']),'','【一定要休】',...(F[2].length?F[2]:['無']),'','【希望休】盡量給',...(F[1].length?F[1]:['無']));
  const u=conflicts().filter(c=>!decOf(c));if(u.length)L.push('','【還在確認】先照'+(own?'已上傳的要班':xl?' Excel ':'上面的寫法')+'排，結果請特別標出這幾格',...u.map(c=>`${nm(c.n)} ${dl(c.k)}：${cfText(c)}`));
  const lo={};last.bad.forEach(([r,q,d])=>{if(d>=0)lo[q]=(lo[q]||0)+1});const mny=q=>lo[q]>X.days/2,sh=last.bad.filter(([r,q,d])=>d<0||!mny(q));if(sh.length||SH.some(mny))L.push('','【已知人力緊的班】',...SH.filter(mny).map(q=>`${SN[q]}：有 ${lo[q]} 天 leader 不夠，每天需要 ${R.l[q]} 位`),...sh.map(([r,s,d,ld])=>d>=0?`${D(r.k)} ${SN[s]}：leader 只有 ${r['l'+s]} 位，需要 ${R.l[s]} 位`:`${D(r.k)} ${SN[s]}：扣掉休假後，本月該班只有 ${r[s]} 人，需要 ${need(r.k,s)} 人${r.k<=R.tr?'，可以用上個月同班的人延續':''}${spL().some(q=>q.b===s)?'，可以跨班支援':''}`));
  L.push('','【排完請回報】','1. 每天三班人數和 leader 數，只列不符的','2. 沒給的休假和沒排到的指定班：姓名、日期、原因',`3. 休假不是 ${R.off} 天的人`,'4. 沒要假卻連休 4 天以上的人，以及連上超過 '+R.soft+' 天的人','5. 你自己做的假設');
  return L.join('\n');
}
/* the four files people upload by hand: roster, month end, all requests, must requests */
function csvs(){
  const nm=nmOf(),all=Array.from({length:X.days},(_,i)=>i+1),plus={};
  // a leader fixed to a shift is written as X+ only as often as the leader count needs it
  all.forEach(k=>SH.forEach(s=>{const fix=[],by=[];let free=0;X.ppl.forEach(p=>{const c=want(p,k).c;if(ncOn(p.n,k)&&!whole(p.n)&&(c||p.s)===s)by.push(p.n);if(!isL(p)||p.n===R.adm)return;if(c===s)fix.push(p);else if(!c&&p.s===s)free++});
    fix.sort((a,b)=>(b.s===s)-(a.s===s)).slice(0,Math.min(+R.l[s],Math.max(by.length?Math.min(by.length,fix.length):0,+R.l[s]-free))).forEach(p=>plus[p.n+k]=1)}));
  const cell=(p,k,hi)=>{const q=want(p,k);if(!q.c||hi&&q.c==='OFF'&&(q.lv===1||q.lv===3&&p.W[k-1]==='OFF'&&!p.C[k-1]))return'';if(q.c==='OFF')return'OFF';if(ncOn(p.n,k)&&!whole(p.n)&&/^[DEN]/.test(q.c))return'K';return raw(plus[p.n+k]&&!isAB()?q.c+'+':q.c)};
  const kk=(p,k,hi)=>cell(p,k,hi)||(!want(p,k).c&&!whole(p.n)&&ncOn(p.n,k)?'K':''),grid=hi=>X.ppl.map(p=>[nm(p.n),...all.map(k=>kk(p,k,hi))].join(',')).join('\n')+'\n',w=R.ward||'病房',t=`${X.y-1911}${String(X.mo).padStart(2,'0')}`;
  return{[`${w}_名單_${t}.csv`]:X.ppl.map(p=>nm(p.n)).join('\n')+'\n',[`${w}_月底班_${t}.csv`]:X.ppl.map(p=>`${nm(p.n)},${raw(p.H[0]||'OFF')},${p.H.length||1}`).join('\n')+'\n',[`${w}_Request_all_${t}.csv`]:grid(0),[`${w}_Request_high_${t}.csv`]:grid(1)};
}
window.__csv=csvs;
/* workbook for the assistant */
function tables(){
  const nm=nmOf(),adm=[R.adm,...names(R.sub)],all=Array.from({length:X.days},(_,i)=>i+1),w=k=>WD[new Date(X.y,X.mo-1,k).getDay()],T={D:'D',E:'E',N:'N'};
  const span=n=>whole(n)?'整個月':R.nc.filter(r=>r.n===n).map(r=>`${r.a||D(1)}～${r.b||D(X.days)}`).join('、');
  return [
    ['人員',[8,10,8,8,14,14,10,12],[['姓名','本月班別','契約','leader','行政班','不計人力','月底班','月底連續天數'],...X.ppl.map(p=>[nm(p.n),SN[p.s]||'',R.con.includes(p.n)?'是':'',isL(p)&&p.n!==R.adm?'是':'',p.n===R.adm?'主要':adm.includes(p.n)?`代理 ${adm.indexOf(p.n)}`:'',span(p.n),raw(p.H[0])||'',p.H.length||''])]],
    ['要班',[10,...all.map(()=>7)],[['姓名',...all.map(D)],['星期',...all.map(k=>w(k)+(X.free.includes(k)?' 假日':''))],...X.ppl.map(p=>[nm(p.n),...all.map(k=>{const q=want(p,k);return q.c==='OFF'?{1:'希望休',2:'必休',3:'預排休'}[q.lv]:isL(p)&&!isAB()&&/^[DEN]$/.test(q.c)?`${raw(q.c)}/${raw(q.c)}+`:raw(q.c)})])]],
    ['每天人數',[8,8,10,...R.rows.map(()=>8),12,12,12],[['日期','星期','假日',...R.rows.map(r=>r.c),'白班 leader','小夜 leader','大夜 leader'],...all.map(k=>[D(k),w(k),['','週六','週日','國定假日'][dt(k)],...dayN(k),...SH.map(s=>+R.l[s])])]]
  ];
}
async function xlsx(){
  const z=new JSZip(),ns='xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"',H='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n',t=tables(),rn='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const col=i=>{let o='';for(i++;i;i=(i-1)/26|0)o=String.fromCharCode(65+(i-1)%26)+o;return o},st=(v,r)=>r===0?1:v==='必休'||v==='預排休'?2:v==='希望休'?3:/^[DENAK][+~]?(\/[DEN]\+)?$/.test(v)?4:0;
  z.file('[Content_Types].xml',H+`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${t.map((_,i)=>`<Override PartName="/xl/worksheets/sheet${i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}</Types>`);
  z.file('_rels/.rels',H+`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="${rn}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  z.file('xl/workbook.xml',H+`<workbook ${ns} xmlns:r="${rn}"><sheets>${t.map((s,i)=>`<sheet name="${s[0]}" sheetId="${i+1}" r:id="r${i+1}"/>`).join('')}</sheets></workbook>`);
  z.file('xl/_rels/workbook.xml.rels',H+`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${t.map((_,i)=>`<Relationship Id="r${i+1}" Type="${rn}/worksheet" Target="worksheets/sheet${i+1}.xml"/>`).join('')}<Relationship Id="rs" Type="${rn}/styles" Target="styles.xml"/></Relationships>`);
  const fl=c=>`<fill><patternFill patternType="solid"><fgColor rgb="FF${c}"/></patternFill></fill>`,xf=(f,l)=>`<xf numFmtId="0" fontId="${f}" fillId="${l}" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center"/></xf>`;
  z.file('xl/styles.xml',H+`<styleSheet ${ns}><fonts count="2"><font><sz val="11"/><name val="Microsoft JhengHei"/></font><font><b/><sz val="11"/><name val="Microsoft JhengHei"/></font></fonts><fills count="6"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>${fl('D5E9DF')}${fl('FFD6E0')}${fl('FFF3C4')}${fl('DCEBFA')}</fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="5">${xf(0,0)}${xf(1,2)}${xf(0,3)}${xf(0,4)}${xf(0,5)}</cellXfs></styleSheet>`);
  t.forEach(([n,wd,rows],i)=>{const f=n==='要班'?2:1,x=n==='每天人數'?0:1,tl=(x?'B':'A')+(f+1);
    z.file(`xl/worksheets/sheet${i+1}.xml`,H+`<worksheet ${ns}><sheetViews><sheetView workbookViewId="0"><pane ${x?'xSplit="1" ':''}ySplit="${f}" topLeftCell="${tl}" activePane="${x?'bottomRight':'bottomLeft'}" state="frozen"/></sheetView></sheetViews><cols>${wd.map((c,k)=>`<col min="${k+1}" max="${k+1}" width="${c+2}" customWidth="1"/>`).join('')}</cols><sheetData>${rows.map((r,a)=>`<row r="${a+1}">${r.map((v,b)=>v===''||v==null?'':typeof v==='number'?`<c r="${col(b)}${a+1}" s="0"><v>${v}</v></c>`:`<c r="${col(b)}${a+1}" s="${st(v,a)}" t="inlineStr"><is><t>${esc(v)}</t></is></c>`).join('')}</row>`).join('')}</sheetData></worksheet>`)});
  return z.generateAsync({type:'blob',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
}
function summary(){
  const L=[`${X.y-1911}年${X.mo}月排班需求`,'',`每天人數：${SH.map(s=>`${SN[s]} ${R.h[s]||'？'}（leader ${R.l[s]}）`).join('、')}`];
  const dv=Object.keys(R.dv);if(dv.length)L.push('人數不同的日子：'+dv.map(x=>`${D(x.slice(0,-1))} ${SN[x.slice(-1)]} ${R.dv[x]} 人`).join('、'));
  L.push(`假日：${X.free.map(D).join('、')}`,`行政班：${R.adm||'？'}，代理 ${R.sub||'無'}`);
  if(R.nc.length)L.push('不算人力：'+R.nc.filter(r=>r.n).map(r=>r.n+(r.a||r.b?`（${r.a}～${r.b}）`:'（整月）')).join('、'));
  L.push(`休假目標 ${R.off} 天，最多連上 ${R.run} 天，盡量不超過 ${R.soft} 天`);
  for(const s of SH){L.push('',`【${SN[s]}】`);X.ppl.filter(p=>p.s===s).forEach(p=>{const g=line1(p),a=[];if(g[2].length)a.push(`一定要休 ${g[2].join('、')}`);if(g[1].length)a.push(`希望休 ${g[1].join('、')}`);for(const c in g.c)a.push(`${pn(c)} ${g.c[c].join('、')}`);L.push(`${p.n}${isL(p)?'（leader）':''}：${a.join('；')||'沒有要求'}`)})}
  return L.join('\n');
}
function askText(){
  const c=conflicts().filter(c=>!decOf(c)),L=[`您好，${X.mo} 月排班有幾個地方想跟您確認：`];let i=1;
  c.forEach(c=>L.push(`${i++}. ${c.n} ${dl(c.k)}：${cfText(c)}。要${cfOpt(c).map(o=>o[1]).join('，還是')}？`));
  last.bad.forEach(([r,s,d,ld])=>L.push(`${i++}. ${D(r.k)} ${SN[s]}：${d<0?`扣掉休假後只有 ${r[s]} 人，需要 ${need(r.k,s)} 人`:`leader 只有 ${r['l'+s]} 位，需要 ${R.l[s]} 位`}。人數要調整，還是有人可以支援？`));
  return i>1?L.concat('謝謝！').join('\n'):'';
}

/* ---------- events ---------- */
function endText(t){let n=0;R.end={};R.prev=null;t.split(/\r?\n/).forEach(l=>{const m=l.split(/[,，\t]/).map(x=>x.trim()),c={OFF:'OFF','休':'OFF',D:'D',E:'E',N:'N',A:'D',K:'D','白班':'D','小夜':'E','大夜':'N'}[(m[1]||'').toUpperCase().replace('+','')];if(X.by[m[0]]&&c&&+m[2]>0){R.end[m[0]]=[c,Math.min(31,+m[2])];n++}});build();rRules();rOut();return n}
/* NHRS roster printed to PDF: each row is ward, name, one code per day */
const lib=u=>new Promise((ok,no)=>{const e=document.createElement('script');e.src='https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/'+u;e.onload=ok;e.onerror=no;document.head.appendChild(e)});
async function pdf(f){
  const err=t=>$('#err').textContent=t;if(!X)return err('請先放這個月的要班 Excel，再放上個月班表。');err('');$('#ends').textContent='讀取 PDF 中…';
  try{
    if(!window.pdfjsLib){await lib('pdf.min.js');await lib('pdf.worker.min.js');pdfjsLib.GlobalWorkerOptions.workerSrc='https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js'}
    const d=await pdfjsLib.getDocument({data:new Uint8Array(await f.arrayBuffer())}).promise,rows=[];let ym=null;
    for(let i=1;i<=d.numPages;i++){const pg=await d.getPage(i),tc=await pg.getTextContent(),L=[];
      for(const it of tc.items){it.str=it.str.normalize('NFKC');if(!it.str.trim())continue;const y=it.transform[5],x=it.transform[4],w=it.width/Math.max(1,it.str.length);let l=L.find(l=>Math.abs(l.y-y)<3);if(!l)L.push(l={y,t:[]});for(const m of it.str.matchAll(/\S+/g))l.t.push([x+m.index*w,m[0]])}
      let hd=null;L.sort((a,b)=>b.y-a.y);
      for(const l of L){l.t.sort((a,b)=>a[0]-b[0]);const str=l.t.map(t=>t[1]).join(''),m=/(20\d\d|1\d\d)年(\d{1,2})月/.exec(str);if(m&&!ym)ym=[+m[1]>1911?+m[1]-1911:+m[1],+m[2]];
        const nums=l.t.filter(t=>/^\d{2}$/.test(t[1]));if(nums.length>=28&&nums[0][1]==='01'){hd=nums.map(t=>t[0]);continue}
        if(!hd)continue;const gap=hd[1]-hd[0],nm=l.t.filter(t=>t[0]<hd[0]-gap*.6);let n=nm.map(t=>t[1]).join(''),wd=(/^.*?(病房|室)/.exec(n)||[''])[0];if(!wd)continue;n=n.slice(wd.length);
        const c=hd.map(x=>l.t.find(t=>Math.abs(t[0]-x)<gap*.6&&/^[A-Z0-9]{1,4}$/.test(t[1]))?.[1]||'');if(isName(n))rows.push({n,wd,c})}}
    if(!rows.length)throw Error('none');
    const mine=rows.filter(r=>X.by[r.n]),wards=new Set(mine.map(r=>r.wd)),odd={};if(!mine.length)throw Error('who');
    const M={AA:'D',AB:'D',AC:'E',AD:'N'},t=c=>!c||/^AZ\d$|^C11$/.test(c)?'OFF':M[c]||(odd[c]=1,'D');
    R.end={};R.tl={};R.tk={};mine.forEach(r=>{R.tl[r.n]=r.c;if(r.c.includes('AZ1')&&!R.con.includes(r.n))R.con.push(r.n);const h=r.c.map(c=>[c,t(c)]),z=h[h.length-1][1];let c=0;while(h[h.length-1-c]?.[1]===z)c++;const q={};h.forEach(a=>{if(a[1]!=='OFF')q[a[1]]=(q[a[1]]||0)+1});R.end[r.n]=[z,c,Object.entries(q).sort((a,b)=>b[1]-a[1])[0]?.[0]||'']});
    if(!R.ward)R.ward=[...wards][0].replace('病房','');{const W=rows.filter(r=>wards.has(r.wd)),n=W[0].c.length,y=ym?ym[0]+1911:X.y,mo=ym?ym[1]:X.mo,q={},cs=new Set(W.flatMap(r=>r.c).filter(c=>c&&!/^AZ\d$|^C11$/.test(c))),fh=FIX[mo]||[];
      for(const c of cs){const v=[[],[],[],[]];for(let i=0;i<n;i++){const w=new Date(y,mo-1,i+1).getDay();v[fh.includes(i+1)?3:w===6?1:w===0?2:0].push(W.filter(r=>r.c[i]===c).length)}q[c]=v.map(a=>a.length?a.sort((x,y)=>x-y)[a.length>>1]:'')}R.lm=q}
    R.prev=rows.filter(r=>wards.has(r.wd)).map(r=>r.n);build();rRules();rOut();
    const pm=X.mo===1?[X.y-1912,12]:[X.y-1911,X.mo-1];if(ym&&(ym[0]!==pm[0]||ym[1]!==pm[1]))err(`這份 PDF 是 ${ym[0]} 年 ${ym[1]} 月，不是上個月（${pm[0]} 年 ${pm[1]} 月），請確認。`);
  }catch(e){rRules();err(e.message==='who'?'PDF 裡的姓名和這個月的名單對不起來。':e.message==='none'?'這份 PDF 裡找不到班表。需要是 NHRS 列印的班表，不能是掃描檔。':'這份 PDF 讀不到，請再試一次。')}
}
async function csv(f){const b=await f.arrayBuffer();let t;try{t=new TextDecoder('utf-8',{fatal:true}).decode(b)}catch(e){t=new TextDecoder('big5').decode(b)}const n=X?endText(t.replace(/^\ufeff/,'')):0;$('#err').textContent=n?'':X?'這個 CSV 裡沒有對得上的月底班。格式是「姓名,班別,天數」。':'請先放排班 Excel，再放月底班 CSV。'}
const WK=KEY+':wards',CARRY=['ward','sc','rows','h','hw','l','adm','sub','run','soft','pre','tr','col','code','mean','gm','lead','ac','con','c0','cn','cw','sp','ad','ar','hr'];
function remember(){if(!X)return;try{const l=JSON.parse(localStorage.getItem(WK)||'[]').filter(w=>w.n.filter(n=>X.by[n]).length<w.n.length*.5),r={};CARRY.forEach(k=>r[k]=R[k]);l.push({n:X.ppl.map(p=>p.n),r});localStorage.setItem(WK,JSON.stringify(l.slice(-8)))}catch(e){}}
function recall(ns){try{return JSON.parse(localStorage.getItem(WK)||'[]').find(w=>ns.filter(n=>w.n.includes(n)).length>=ns.length*.5)?.r}catch(e){}}
async function load(f){
  if(/\.csv$/i.test(f.name))return csv(f);if(/\.pdf$/i.test(f.name))return pdf(f);
  $('#err').textContent='';$('#fname').textContent='讀取中…';
  try{const s=await readBook(f);if(!s.length)throw Error('none');const o=B&&X?{k:`${X.y}-${X.mo}`,n:X.ppl.map(p=>p.n)}:null;remember();B={file:f.name,sheets:s,hol:[]};pick();const m=B.sheets.find(x=>x.name===B.pick.M),ym=B.single?B.ym:m?.ym;if(!m||!ym)throw Error('month');
    B.hol=[...(FIX[ym[1]]||[])];const ns=m.ppl.map(p=>p.n),same=o&&o.k===`${ym[0]+1911}-${ym[1]}`&&o.n.filter(n=>ns.includes(n)).length>=o.n.length*.5;
    if(same){R.dec={};R.nd={}}else{const q=recall(ns);R=blankR();for(const t of ['AA','AA+']){R.code[t]='=';R.mean[t]='二頭班 8-12、1-5'}if(ns.length<50)R.l={D:1,E:1,N:1};R.lm=null;if(B.single)R.sc={D:'AB',E:'AC',N:'AD'};R.ward=(/[A-Z]\d{2,3}(?!\d)|ICU/i.exec(f.name.replace(/^[0-9a-f]{8}-/,''))||[''])[0].toUpperCase();if(q)for(const k of CARRY)if(q[k]!=null)R[k]=q[k];if(B.single&&!Object.values(R.gm).some(Boolean)){const g=[...new Set(m.ppl.map(p=>p.g))];if(g.length===4)g.forEach((k,i)=>R.gm[k]=['A','D','E','N'][i])}if(ns.length<50&&!q)R.pre=0}
    const keep=new Set([B.pick.M,B.pick.L,B.pick.Q]);B.sheets=B.sheets.filter(x=>keep.has(x.name)||B.sheets.length<8);all();
    if(!B.pick.Q&&!B.single)$('#err').textContent='沒有找到要班表，請在下面選，或確認檔案裡有這張。'}
  catch(e){B=X=null;rSheets();$('#fname').textContent='這個月的要班用 .xlsx、.xlsm';$('#err').textContent=e.message==='month'?'找不到本月班表。需要有「116年、1、白班」這類標題，以及 1 到 31 號的欄位。':e.message==='none'?'這個檔案裡沒有 1 到 31 號的班表。':'這個檔案打不開，請確認是 .xlsx 或 .xlsm。'}
}
$('#file2').onchange=e=>{if(e.target.files[0])load(e.target.files[0]);e.target.value=''};
$('#file').onchange=e=>{if(e.target.files[0])load(e.target.files[0]);e.target.value=''};
for(const t of ['dragover','dragleave','drop'])$('#drop').addEventListener(t,e=>{e.preventDefault();$('#drop').classList.toggle('on',t==='dragover');if(t==='drop'&&e.dataTransfer.files[0])load(e.dataTransfer.files[0])});
for(const [id,k] of [['#sM','M'],['#sL','L'],['#sQ','Q']])$(id).onchange=e=>{B.pick[k]=e.target.value;R.dec={};R.nd={};all()};
$('#line').oninput=e=>{R.line=e.target.value;save()};$('#parse').onclick=parseLine;
$('#ncadd').onclick=()=>{R.nc.push({n:'',a:'',b:''});rRules();save()};
document.addEventListener('change',e=>{const t=e.target,d=t.dataset,num=v=>v.trim()===''?'':Math.max(0,parseInt(v,10)||0);
  if(d.rn){const [a,b]=d.rn.split('.');R.rows[a].n[b]=num(t.value);sync();reR()}else if(d.rl)R.rows[d.rl].l=num(t.value),sync();else if(d.rc){R.rows[d.rc].c=t.value.trim().toUpperCase();sync();reR()}else if(d.rg){R.rows[d.rg].g=t.value;sync()}
  else if(d.hr){R.hr[d.hr]=t.value.trim();setTimeout(rOut);return}
  else if(d.cr){R[d.cr]=d.cr==='c0'?t.value:num(t.value)===''?blankR()[d.cr]:num(t.value);if(d.cr==='c0')R.tk={}}else if(d.tk){const v=num(t.value);if(v==='')delete R.tk[d.tk];else R.tk[d.tk]=v;setTimeout(()=>{const a=document.activeElement?.dataset?.tk||'';rOut();if(a)$(`[data-tk="${a}"]`)?.focus()});return}
  else if(d.ad){(R.ad[d.ad]=R.ad[d.ad]||{})[d.k]=t.value;$('#aco').hidden=ordOn()}else if(d.ag){if(t.value)R.ag[d.ag]=t.value;else delete R.ag[d.ag]}else if(d.sp)R.sp[d.sp][d.k]=d.k==='n'?num(t.value):t.value;else if(t.id==='ar')R.ar=t.checked
  else if(d.ec)R.ex[d.ec].c=t.value;else if(d.ed)R.ex[d.ed].d=t.value.trim();else if(d.ev)R.ex[d.ev].v=num(t.value);
  else if(d.g!=null){R.gm[d.g]=t.value;X.ppl.forEach(p=>{if(String(p.g)===d.g)delete R.sh[p.n]});build();rRules()}
  else if(d.sh){const n=d.sh;R.sh[n]=t.value;build();rRules()}else if(d.mean!=null)R.mean[d.mean]=t.value.trim();else if(t.id==='ac')R.ac=t.value;else if(t.id==='wd')R.ward=t.value.trim();else if(/^sc[DEN]$/.test(t.id)){const o=R.sc[t.id[2]],n=t.value.trim().toUpperCase()||t.id[2];R.sc[t.id[2]]=n;R.rows.forEach(r=>{if(r.c===o)r.c=n});build();rRules()}
  else if(t.id==='yy'||t.id==='mm'){const a=+$('#yy').value,b=+$('#mm').value;if(a>99&&a<200&&b>0&&b<13){B.ym=[a,b];B.hol=[...(FIX[b]||[])];R.off='';R.nd={};R.ag={};R.tl={};R.tk={};build();rRules()}}
 else if(d.r)R[d.r]=num(t.value)===''?blankR()[d.r]:num(t.value);
  else if(t.id==='adm')R.adm=t.value;else if(t.id==='sub')R.sub=names(t.value).join('、');
  else if(t.id==='hol'){B.hol=t.value.split(/\D+/).map(Number).filter(x=>x>0&&x<32);build()}
  else if(d.f)R.nc[+t.closest('.nc').dataset.i][d.f]=t.value.trim();
  else if(d.col!=null)R.col[d.col]=t.value;else if(d.code!=null){R.code[d.code]=t.value;build();rRules()}
  else if(d.dv){const v=num(t.value);if(v===''||v===+dflt(+d.dv.slice(0,-1),d.dv.slice(-1)))delete R.dv[d.dv];else R.dv[d.dv]=v}
  else return;rOut()});
document.addEventListener('click',e=>{const t=e.target.closest('button');if(!t)return;const d=t.dataset;
  if(d.c!=null){const c=conflicts()[+d.c],v=decOf(c)===d.v?'':d.v;c.k.forEach(k=>v?R.dec[ck(c,k)]=v:delete R.dec[ck(c,k)]);const i=d.c;rOut();$(`[data-c="${i}"][data-v="${d.v}"]`)?.focus()}
  else if(d.nt!=null){const c=notes()[+d.nt],v=R.nd[ck(c,c.k[0])]===d.v?'':d.v;c.k.forEach(k=>v?R.nd[ck(c,k)]=v:delete R.nd[ck(c,k)]);rOut();$(`[data-nt="${d.nt}"][data-v="${d.v}"]`)?.focus()}
  else if(d.all!=null){R.dec={};if(d.all)conflicts().forEach(c=>c.k.forEach(k=>R.dec[ck(c,k)]=d.all));rOut()}
  else if(d.s!=null){flt=d.s;rPpl()}
  else if(d.ld){const i=R.lead.indexOf(d.ld);i<0?R.lead.push(d.ld):R.lead.splice(i,1);t.setAttribute('aria-pressed',i<0);rOut()}
  else if(d.ct){const i=R.con.indexOf(d.ct);i<0?R.con.push(d.ct):R.con.splice(i,1);t.setAttribute('aria-pressed',i<0);rOut()}
  else if(t.id==='lmb'){const G={AA:'D',AB:'D',AC:'E',AD:'N'},ks=['AA','AB','AC','AD'].filter(c=>R.lm[c]),old=R.rows;R.rows=[...ks.map(c=>row(c,G[c],[...R.lm[c]],old.find(r=>r.c===c)?.l??'')),...old.filter(r=>!ks.includes(r.c)&&r.c!==R.sc.D&&r.c!==R.sc.E&&r.c!==R.sc.N)];R.ac='y';sync();build();rRules();rOut()}
  else if(d.radd!=null){R.rows.push(row(d.radd,{AC:'E',AD:'N'}[d.radd]||'D',d.radd&&R.lm?.[d.radd]?[...R.lm[d.radd]]:''));rRules();rOut();if(!d.radd)$(`[data-rc="${R.rows.length-1}"]`)?.focus()}
  else if(d.rx){R.rows.splice(+d.rx,1);if(!R.rows.length)R.rows=[row('','D')];rRules();rOut()}
  else if(t.id==='spadd'){R.sp.push({a:'D',b:'E',n:4});rSp();rOut()}
  else if(d.spx){R.sp.splice(+d.spx,1);rSp();rOut()}
  else if(t.id==='exadd'){R.ex.push({c:'',d:'',v:''});rRules()}
  else if(d.exx){R.ex.splice(+d.exx,1);rRules();rOut()}
  else if(t.id==='gq'){const g=[...new Set(X.ppl.map(p=>p.g))],o=g.length===4?['A','D','E','N']:['D','E','N'];g.forEach((k,i)=>R.gm[k]=o[i]);R.sh={};build();rRules();rOut()}
  else if(t.id==='endb'){const n=endText($('#end0').value);$('#ends').textContent=n?`已讀取 ${n} 人的月底班。`:'沒有讀到，格式是「姓名,班別,天數」，一行一位。'}
  else if('x' in d){R.nc.splice(+t.closest('.nc').dataset.i,1);rRules();rOut()}});
const say=t=>$('#omsg').textContent=t;
async function copy(t,ok){if(!t)return say('沒有需要確認的事');try{await navigator.clipboard.writeText(t);say(ok)}catch(e){say('複製被瀏覽器擋住了，請再按一次')}}
$('#ai').onclick=()=>copy(aiText(1),mode==='2'?'已複製。4 個檔案都上傳好之後，到 AI 助理貼上送出。':'已複製。到 AI 助理開新對話，附上剛才的 Excel，再貼上送出。');
$('#c4').onclick=async()=>{const c=csvs();if(!dlc)return say('這裡不能下載，請在 claude.ai 開啟這個網頁');const z=new JSZip();for(const n in c)z.file(n,'\ufeff'+c[n]);try{await dlc.save({filename:`${R.ward||'病房'}_上傳檔_${X.y-1911}${String(X.mo).padStart(2,'0')}.zip`,data:await z.generateAsync({type:'blob'})});say('已下載，解壓縮後有 4 個 CSV')}catch(e){say(e?.code==='declined'?'沒有下載，可以再按一次':'沒辦法下載，請再試一次')}};
$('#full').onclick=()=>copy(aiText(),'已複製完整文字，不用附 Excel');
$('#xl').onclick=async()=>{if(!dlc)return say('這裡不能下載，請用「其他格式」裡的完整文字');try{const b=await xlsx();await dlc.save({filename:`${X.y-1911}年${X.mo}月排班需求.xlsx`,data:b});say('Excel 已下載')}catch(e){say(e?.code==='declined'?'沒有下載，可以再按一次':'沒辦法下載，請用「其他格式」裡的完整文字')}};
window.__xl=async()=>Array.from(new Uint8Array(await (await xlsx()).arrayBuffer()));
$('#map').onclick=()=>{const f=nmOf();copy(X.ppl.map(p=>`${f(p.n)}\t${p.n}`).join('\n'),'已複製代號對照，可以貼到 Excel。這份不要給 AI。')};
$$('input[name=carry]').forEach(e=>e.onchange=()=>{if(!e.checked)return;mode=e.value;carry=mode!=='0';try{localStorage.setItem(KEY+':mode',mode)}catch(x){}rOut()});
$('#ntc').onchange=e=>{ntOn=e.target.checked;rPpl()};
$('#code').onchange=e=>{codeOn=e.target.checked;try{localStorage.setItem(KEY+':code',codeOn?'1':'0')}catch(x){}rOut()};
const saveT=async(filename,t)=>{if(!dlc)return copy(t,'這裡不能直接下載，內容已複製');try{await dlc.save({filename,data:t});say('已下載')}catch(e){e?.code==='declined'?say('沒有下載，可以再按一次'):copy(t,'沒辦法下載，內容已複製')}};
$('#aitxt').onclick=()=>saveT(`${X.y-1911}年${X.mo}月排班需求.txt`,aiText());
$('#end').onclick=()=>saveT(`月底班_${X.y-1911}${String(X.mo).padStart(2,'0')}.csv`,'\ufeff'+endCsv(nmOf())+'\n');
$('#ask').onclick=()=>copy(askText(),'已複製，可以貼到 LINE');$('#sum').onclick=()=>copy(summary(),'已複製需求摘要');
let dlc=window.claude?null:{save:async({filename,data})=>{const a=document.createElement('a');a.href=URL.createObjectURL(data instanceof Blob?data:new Blob([data]));a.download=filename;a.click();setTimeout(()=>URL.revokeObjectURL(a.href),9e3)}};try{window.claude?.use('downloads').then(d=>dlc=d).catch(()=>{})}catch(e){}
$('#dl').onclick=async()=>{const t=yaml(spec()),name=`schedule-${X.y}-${String(X.mo).padStart(2,'0')}`;window.__yaml=t;
  if(!dlc)return copy(t,`這裡不能直接下載，內容已複製。貼到記事本，存成 ${name}.yaml`);
  const z=new JSZip();z.file(name+'.yaml',t);
  try{await dlc.save({filename:name+'.zip',data:await z.generateAsync({type:'blob'})});say('已下載壓縮檔。解壓縮後，把裡面的 .yaml 上傳到「儲存與載入」。')}
  catch(e){e?.code==='declined'?say('沒有下載，可以再按一次'):copy(t,`沒辦法下載，內容已複製。貼到記事本，存成 ${name}.yaml`)}};
let arm=0;$('#clr').onclick=e=>{try{if(arm)localStorage.removeItem(WK)}catch(x){}if(!arm){arm=setTimeout(()=>{arm=0;e.target.textContent='清除這台電腦上的資料'},3000);e.target.textContent='確定清除？再按一次';return}clearTimeout(arm);arm=0;e.target.textContent='清除這台電腦上的資料';B=X=null;R=blankR();try{localStorage.removeItem(KEY)}catch(e){}rSheets();$('#fname').textContent='這個月的要班用 .xlsx、.xlsm';scrollTo(0,0)};
const start=d=>{let s=d?.B!==undefined?d:null;if(!s)try{s=JSON.parse(localStorage.getItem(KEY)||'null')}catch(e){}if(s?.B){B=s.B;R=Object.assign(blankR(),s.R)}all()};
try{window.claude?.hot?.snapshot(()=>({B,R}))}catch(e){}
if(window.claude?.hot?.ready)window.claude.hot.ready(start);else start();
}
