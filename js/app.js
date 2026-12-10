/* আল মাক্বাম ফার্মেসী — অ্যাপ লজিক
   ডেটা তিনভাবে থাকতে পারে: Supabase (config.js পূরণ করলে), Claude আর্টিফ্যাক্ট db, অথবা ব্রাউজারের localStorage। */
'use strict';
{
/* ================= ছোট সহায়ক ================= */
const $=(s,r=document)=>r.querySelector(s);
const BN='০১২৩৪৫৬৭৮৯';
const bn=x=>String(x).replace(/\d/g,d=>BN[d]);
const r2=n=>Math.round((+n||0)*100)/100;
const tk=n=>'৳'+bn(r2(n).toLocaleString('en-IN',{maximumFractionDigits:2}));
const num=v=>{const s=String(v??'').replace(/[০-৯]/g,d=>BN.indexOf(d)).replace(/,/g,'');const n=parseFloat(s);return isFinite(n)?n:0};
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const pad=n=>String(n).padStart(2,'0');
const ymd=d=>d.getFullYear()+'-'+pad(d.getMonth()+1)+'-'+pad(d.getDate());
const today=()=>ymd(new Date());
const nowT=()=>{const d=new Date();return pad(d.getHours())+':'+pad(d.getMinutes())};
const curYM=()=>today().slice(0,7);
const addM=(ym,k)=>{let[y,m]=ym.split('-').map(Number);m+=k;y+=Math.floor((m-1)/12);m=((m-1)%12+12)%12+1;return y+'-'+pad(m)};
const prevDay=d=>{const[y,m,x]=d.split('-').map(Number);return ymd(new Date(y,m-1,x-1))};
const MON=['জানুয়ারি','ফেব্রুয়ারি','মার্চ','এপ্রিল','মে','জুন','জুলাই','আগস্ট','সেপ্টেম্বর','অক্টোবর','নভেম্বর','ডিসেম্বর'];
const fYM=ym=>ym?MON[+ym.slice(5,7)-1]+' '+bn(ym.slice(0,4)):'—';
const fD=d=>d?bn(d.slice(8,10)+'/'+d.slice(5,7)+'/'+d.slice(0,4)):'';
const uid=()=>Date.now().toString(36)+Math.random().toString(36).slice(2,7);
const sum=(a,f)=>a.reduce((s,x)=>s+(+f(x)||0),0);
const sortD=(a,k='date')=>[...a].sort((x,y)=>((y[k]||'')+(y.time||'')+y.id).localeCompare((x[k]||'')+(x.time||'')+x.id));
const loadScript=src=>new Promise((ok,no)=>{const s=document.createElement('script');s.src=src;s.onload=ok;s.onerror=()=>no(new Error('load'));document.head.appendChild(s)});
function toast(t){const e=$('#toast');e.textContent=t;e.classList.add('on');clearTimeout(toast.t);toast.t=setTimeout(()=>e.classList.remove('on'),2800)}
function twice(b,fn){if(b.dataset.sure){fn()}else{b.dataset.sure=1;const o=b.textContent;b.textContent='নিশ্চিত? আবার চাপুন';setTimeout(()=>{if(b.isConnected){delete b.dataset.sure;b.textContent=o}},4000)}}

/* ================= ডেটা স্টোর ================= */
const COLS=['meds','suppliers','purchases','payments','sales','returns','customers','custpays','expenses','cashdays','staff','meta'];
const MGR_COLS=['suppliers','purchases','payments','expenses','staff','meta'];
const S={};COLS.forEach(c=>S[c]=[]);
let mode='wait',db=null,sb=null,role='manager',email='';const ready=new Set();
const LK='almaqam-pharmacy-v1';
const isMgr=()=>role==='manager';
const loadLocal=()=>{try{const o=JSON.parse(localStorage.getItem(LK)||'{}');COLS.forEach(c=>S[c]=o[c]||[])}catch(e){}};
const saveLocal=()=>{try{localStorage.setItem(LK,JSON.stringify(S))}catch(e){toast('ব্রাউজারে জায়গা নেই — ব্যাকআপ নিন')}};
const loaded=()=>mode==='local'||mode==='sb'||(mode==='db'&&ready.size===COLS.length);
function upsert(c,o){const a=S[c],i=a.findIndex(x=>x.id===o.id);i<0?a.push(o):a[i]=o}
async function put(c,o){
  o=JSON.parse(JSON.stringify(o));upsert(c,o);
  if(mode==='sb'){const{error}=await sb.from('records').upsert({collection:c,id:o.id,data:o});if(error)throw error}
  else if(mode==='db')await db.collection(c).doc(o.id).set(o);
  else saveLocal();
}
async function del(c,id){
  S[c]=S[c].filter(x=>x.id!==id);
  if(mode==='sb'){const{error}=await sb.from('records').delete().eq('collection',c).eq('id',id);if(error)throw error}
  else if(mode==='db')await db.collection(c).doc(id).delete();
  else saveLocal();
}
function setStatus(t,k){const e=$('#stat');e.textContent=t;e.className='hb'+(k?' '+k:'')}
function guard(mgr){if(!loaded()){toast('ডেটা এখনো লোড হচ্ছে, একটু অপেক্ষা করুন');return false}if(mgr&&!isMgr()){toast('এই কাজ শুধু ম্যানেজার করতে পারবেন');return false}return true}
const fail=e=>toast('সংরক্ষণ ব্যর্থ: '+(e&&e.message||'আবার চেষ্টা করুন'));
const shop=()=>S.meta.find(x=>x.id==='shop')||{};

/* ================= ফাইল ডাউনলোড ও Excel ================= */
let dlCap=null;
async function saveFile(name,blob){
  if(dlCap){try{await dlCap.save({filename:name,data:blob});return}catch(e){toast('ডাউনলোড হয়নি');return}}
  const u=URL.createObjectURL(blob),a=document.createElement('a');a.href=u;a.download=name;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(u),5000);
}
let xlP=null;
const XL=()=>xlP||(xlP=loadScript('https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js').then(()=>window.XLSX).catch(e=>{xlP=null;throw e}));
async function saveXlsx(name,sheets){
  try{const X=await XL(),wb=X.utils.book_new();sheets.forEach(([n,rows])=>X.utils.book_append_sheet(wb,X.utils.json_to_sheet(rows.length?rows:[{'তথ্য':'কিছু নেই'}]),n.slice(0,31)));
    const out=X.write(wb,{bookType:'xlsx',type:'array'});await saveFile(name,new Blob([out],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}))}
  catch(e){toast('Excel লাইব্রেরি লোড হয়নি — ইন্টারনেট সংযোগ দেখুন')}
}

/* ================= ওষুধ ও একক ================= */
const isExp=b=>b.exp&&b.exp<curYM();
const stockOf=m=>r2(sum((m.batches||[]).filter(b=>!isExp(b)),b=>b.qty));
const expQty=m=>r2(sum((m.batches||[]).filter(isExp),b=>b.qty));
const nearExp=m=>(m.batches||[]).filter(b=>num(b.qty)>0&&!isExp(b)).map(b=>b.exp).filter(Boolean).sort()[0]||'';
const soon=m=>{const n=nearExp(m);return!!n&&n<=addM(curYM(),3)};
const low=m=>stockOf(m)<=num(m.min);
const alertM=m=>soon(m)||expQty(m)>0;
function stat(m){if(expQty(m)>0)return['মেয়াদোত্তীর্ণ ব্যাচ','bad'];if(stockOf(m)<=0)return['স্টক নেই','bad'];if(soon(m))return['মেয়াদ শেষের পথে','warn'];if(low(m))return['কম স্টক','warn'];return['ঠিক আছে','']}
const medName=m=>m.name+(m.strength?' '+m.strength:'');
const byName=(a,b)=>(a.name||'').localeCompare(b.name||'');
const uName=(m,u)=>u==='strip'?'পাতা':u==='box'?'বক্স':(m.unit||'পিস');
const fac=(m,u)=>u==='strip'?(num(m.pps)||1):u==='box'?(num(m.ppb)||1):1;
const units=m=>['piece',...(num(m.pps)>1?['strip']:[]),...(num(m.ppb)>1?['box']:[])];
const bigU=m=>num(m.ppb)>1?'box':num(m.pps)>1?'strip':'piece';
function qtyTxt(m,q){q=r2(q);let t=bn(q)+' '+uName(m,'piece');const p=num(m.pps);if(p>1&&q>=p){const s=Math.floor(q/p),r=r2(q-s*p);t+=` (${bn(s)} পাতা${r?' + '+bn(r):''})`}return t}
const medById=id=>S.meds.find(x=>x.id===id);
const medLabel=m=>medName(m)+(m.company?' — '+m.company:'');
const sameBatch=(a,b)=>(a.b||'')===(b.b||'')&&(a.exp||'')===(b.exp||'')&&r2(a.cost)===r2(b.cost);
function addBatch(bs,x){const e=bs.find(b=>sameBatch(b,x));if(e)e.qty=r2(num(e.qty)+num(x.qty));else bs.push({b:x.b||'',exp:x.exp||'',qty:r2(x.qty),cost:r2(x.cost)})}
function takeStock(m,qty){
  const bs=(m.batches||[]).map(b=>({...b}));
  const order=bs.map((b,i)=>i).filter(i=>!isExp(bs[i])&&num(bs[i].qty)>0).sort((a,b)=>(bs[a].exp||'9999').localeCompare(bs[b].exp||'9999'));
  let need=qty,cost=0;const used=[];
  for(const i of order){if(need<=0)break;const t=Math.min(need,num(bs[i].qty));bs[i].qty=r2(num(bs[i].qty)-t);cost+=t*num(bs[i].cost);need=r2(need-t);used.push({b:bs[i].b||'',exp:bs[i].exp||'',qty:t,cost:num(bs[i].cost),r:0})}
  return{batches:bs.filter(b=>num(b.qty)>0),cost,used,short:need>0};
}

/* ================= হিসাব ================= */
const sRecv=s=>s.recv!=null?num(s.recv):Math.min(num(s.paid)||num(s.total),num(s.total));
const sDue=s=>s.due!=null?num(s.due):0;
const itF=it=>num(it.f)||1;
const saleCost=s=>sum(s.items,it=>num(it.cost)*num(it.qty)*itF(it));
const retOf=s=>S.returns.filter(r=>r.saleId===s.id);
const retCost=r=>sum(r.items,it=>num(it.cost)*num(it.qty));
const custDue=id=>r2(sum(S.sales.filter(s=>s.custId===id),sDue)-sum(S.custpays.filter(p=>p.custId===id),p=>p.amount)-sum(S.returns.filter(r=>r.custId===id&&r.mode==='due'),r=>r.amount));
const supDue=s=>r2(sum(S.purchases.filter(p=>p.supId===s.id),p=>num(p.total)-num(p.paid))-sum(S.payments.filter(p=>p.supId===s.id),p=>p.amount));
const custById=id=>S.customers.find(c=>c.id===id);
const supName=id=>(S.suppliers.find(s=>s.id===id)||{}).name;

/* ================= মডাল ================= */
function openM(html,wide){const b=$('#mbox');b.className='box'+(wide?' wide':'');b.innerHTML=html;$('#modal').classList.add('on');const f=b.querySelector('input:not([type=radio]):not([type=checkbox]),select');if(f)f.focus()}
function closeM(){$('#modal').classList.remove('on')}
$('#modal').addEventListener('click',e=>{if(e.target.id==='modal'||e.target.closest('[data-x]'))closeM()});
document.addEventListener('keydown',e=>{if(e.key==='Escape')closeM()});
const mHead=t=>`<div class="row" style="margin-bottom:14px"><h2 class="grow">${t}</h2><button class="btn s" data-x>বন্ধ</button></div>`;

/* ================= ট্যাব ================= */
const TABS=[['sale','বিক্রয়'],['memos','মেমো ও ফেরত'],['stock','স্টক'],['customers','ক্রেতা'],['purchase','ক্রয়',1],['suppliers','সাপ্লায়ার',1],['order','অর্ডার',1],['cash','ক্যাশ'],['reports','রিপোর্ট',1],['data','ডেটা ও সেটিংস',1]];
function curTab(){const h=location.hash.slice(1),t=TABS.find(x=>x[0]===h&&(!x[2]||isMgr()));return t?h:'sale'}
function renderNav(){const t=curTab();$('#tabs').innerHTML=TABS.filter(x=>!x[2]||isMgr()).map(([k,l])=>`<button role="tab" data-t="${k}" aria-selected="${k===t}">${l}</button>`).join('');TABS.forEach(([k])=>{$('#t-'+k).hidden=k!==t});document.querySelectorAll('[data-mgr]').forEach(e=>e.hidden=!isMgr())}
$('#tabs').addEventListener('click',e=>{const b=e.target.closest('button');if(b)location.hash=b.dataset.t});
window.addEventListener('hashchange',renderNav);

/* ================= KPI ================= */
function renderKPI(){
  const d=today(),ds=S.sales.filter(s=>s.date===d),dr=S.returns.filter(r=>r.date===d);
  const lo=S.meds.filter(low).length,al=S.meds.filter(alertM).length,cd=sum(S.customers,c=>custDue(c.id));
  const k=[['আজকের নিট বিক্রয়',tk(sum(ds,s=>s.total)-sum(dr,r=>r.amount))],['আজকের মেমো',bn(ds.length)+'টি'],['কম স্টক / নেই',bn(lo)+'টি',lo],['মেয়াদ সতর্কতা',bn(al)+'টি',al],['ক্রেতার বাকি',tk(cd)]];
  if(isMgr())k.push(['সাপ্লায়ার বকেয়া',tk(sum(S.suppliers,supDue))]);
  $('#kpis').innerHTML=k.map(([l,v,a])=>`<div class="kpi${a?' alert':''}"><span>${l}</span><b>${v}</b></div>`).join('');
}

/* ================= বিক্রয় ================= */
let cart=[],selCust='';
function renderRes(){
  const q=$('#q').value.trim().toLowerCase();
  if(!q){$('#res').innerHTML=S.meds.length?'':'<div class="empty">এখনো কোনো ওষুধ নেই — "স্টক" ট্যাবে ওষুধ যোগ করুন।</div>';return}
  const r=S.meds.filter(m=>(m.barcode&&String(m.barcode).toLowerCase()===q)||(m.name+' '+(m.generic||'')+' '+(m.company||'')).toLowerCase().includes(q)).sort(byName).slice(0,8);
  $('#res').innerHTML=r.length?r.map(m=>{const st=stockOf(m);return`<button data-id="${esc(m.id)}" ${st>0?'':'disabled'}><span class="grow"><b>${esc(medName(m))}</b> <span class="mute">${esc(m.form||'')} · ${esc(m.generic||'')} · ${esc(m.company||'')}</span></span><span class="mute">স্টক ${qtyTxt(m,st)}</span><b class="num">${tk(m.sell)}/${esc(uName(m,'piece'))}</b></button>`}).join(''):'<div class="empty">মিল পাওয়া যায়নি</div>';
}
function addCart(id,u){const m=medById(id);if(!m)return;u=u||(num(m.pps)>1?'strip':'piece');const c=cart.find(x=>x.medId===id&&x.u===u);if(c)c.qty++;else cart.push({medId:id,name:medName(m),u,f:fac(m,u),qty:1,price:r2(num(m.sell)*fac(m,u))});$('#q').value='';renderRes();renderCart();$('#q').focus()}
function totals(){const sub=r2(sum(cart,c=>c.qty*c.price)),disc=Math.min(num($('#disc').value),sub);return{sub,disc,total:r2(sub-disc)}}
function cartNeed(){const n={};cart.forEach(c=>{n[c.medId]=(n[c.medId]||0)+c.qty*c.f});return n}
function renderCart(){
  const need=cartNeed();
  $('#cart').innerHTML=cart.length?cart.map((c,i)=>{const m=medById(c.medId),st=m?stockOf(m):0,over=need[c.medId]>st;return`<tr><td><b>${esc(c.name)}</b>${over?` <span class="chip bad">স্টক ${m?qtyTxt(m,st):'নেই'}</span>`:''}</td><td><select data-i="${i}" data-k="u">${m?units(m).map(u=>`<option value="${u}" ${u===c.u?'selected':''}>${esc(uName(m,u))}</option>`).join(''):''}</select></td><td class="num"><input data-i="${i}" data-k="qty" value="${c.qty}" inputmode="decimal"></td><td class="num"><input data-i="${i}" data-k="price" value="${c.price}" inputmode="decimal"></td><td class="num" id="ln${i}">${tk(c.qty*c.price)}</td><td><button class="btn s d" data-rm="${i}" aria-label="বাদ">বাদ</button></td></tr>`}).join(''):'<tr><td colspan="6" class="empty">কার্ট খালি — ওপরে ওষুধ খুঁজে বা বারকোড স্ক্যান করে যোগ করুন</td></tr>';
  renderBill();
}
function renderBill(){
  const t=totals(),pv=$('#paid').value.trim(),p=pv===''?t.total:num(pv);
  $('#bSub').textContent=tk(t.sub);$('#bTot').textContent=tk(t.total);
  if(p<t.total){$('#bChgL').textContent='বাকি থাকবে';$('#bChg').textContent=tk(t.total-p);$('#bChg').className='num red'}
  else{$('#bChgL').textContent='ফেরত';$('#bChg').textContent=tk(p-t.total);$('#bChg').className='num'}
}
function renderCuBox(){
  const c=custById(selCust);
  $('#cuBox').innerHTML=c?`<div class="sel"><span class="grow"><b>${esc(c.name)}</b> <span class="mute">${esc(c.phone||'')}</span><br><span class="mute">আগের বাকি: <b class="${custDue(c.id)>0?'red':''}">${tk(custDue(c.id))}</b></span></span><button class="btn s" id="cuX">বদলান</button></div>`:`<div class="mute">ক্রেতা (বাকিতে বিক্রির জন্য আবশ্যক)</div><div class="sel"><input id="cuQ" placeholder="নাম বা মোবাইল খুঁজুন" autocomplete="off"><button class="btn s" id="cuNew">+ নতুন</button></div><div class="cures" id="cuRes"></div>`;
}
function renderCuRes(){const q=($('#cuQ')||{}).value?.trim().toLowerCase();const r=q?S.customers.filter(c=>(c.name+' '+(c.phone||'')).toLowerCase().includes(q)).slice(0,6):[];$('#cuRes').innerHTML=r.map(c=>`<button data-cu="${esc(c.id)}"><b>${esc(c.name)}</b> <span class="mute">${esc(c.phone||'')} · বাকি ${tk(custDue(c.id))}</span></button>`).join('')}
$('#cuBox').addEventListener('input',e=>{if(e.target.id==='cuQ')renderCuRes()});
$('#cuBox').addEventListener('click',e=>{const b=e.target.closest('[data-cu]');if(b){selCust=b.dataset.cu;renderCuBox()}if(e.target.id==='cuX'){selCust='';renderCuBox()}if(e.target.id==='cuNew')custForm(null,id=>{selCust=id;renderCuBox()})});
$('#q').addEventListener('input',renderRes);
$('#q').addEventListener('keydown',e=>{if(e.key!=='Enter')return;e.preventDefault();const q=$('#q').value.trim().toLowerCase();const bc=q&&S.meds.find(m=>m.barcode&&String(m.barcode).toLowerCase()===q);if(bc){if(stockOf(bc)>0)addCart(bc.id);else{toast(medName(bc)+' — স্টক নেই');$('#q').value=''}return}const b=$('#res button:not([disabled])');if(b)addCart(b.dataset.id)});
$('#res').addEventListener('click',e=>{const b=e.target.closest('button[data-id]');if(b)addCart(b.dataset.id)});
$('#cart').addEventListener('input',e=>{const i=e.target.dataset.i,k=e.target.dataset.k;if(i==null||k==='u')return;const c=cart[i];c[k]=Math.max(0,num(e.target.value));$('#ln'+i).textContent=tk(c.qty*c.price);renderBill()});
$('#cart').addEventListener('change',e=>{const i=e.target.dataset.i;if(i!=null&&e.target.dataset.k==='u'){const c=cart[i],m=medById(c.medId);c.u=e.target.value;c.f=fac(m,c.u);c.price=r2(num(m.sell)*c.f)}setTimeout(renderCart,0)});
$('#cart').addEventListener('click',e=>{const b=e.target.closest('[data-rm]');if(b){cart.splice(+b.dataset.rm,1);renderCart()}});
$('#disc').addEventListener('input',renderBill);$('#paid').addEventListener('input',renderBill);
function clearSale(){cart=[];selCust='';$('#disc').value=0;$('#paid').value='';renderCart();renderCuBox()}
$('#clr').addEventListener('click',clearSale);
$('#sell').addEventListener('click',async()=>{
  if(!guard())return;
  const items=cart.filter(c=>c.qty>0);if(!items.length){toast('কার্টে কোনো ওষুধ নেই');return}
  const work={},out=[];
  for(const c of items){const m=work[c.medId]||medById(c.medId);if(!m){toast(c.name+' তালিকায় নেই');return}
    const base=r2(c.qty*c.f),r=takeStock(m,base);if(r.short){toast(c.name+' — পর্যাপ্ত স্টক নেই');return}
    work[c.medId]={...m,batches:r.batches};out.push({medId:c.medId,name:c.name,u:c.u,ul:uName(m,c.u),f:c.f,qty:c.qty,price:c.price,cost:r2(r.cost/base*10000)/10000,used:r.used,ret:0})}
  const t=totals(),pv=$('#paid').value.trim(),paid=pv===''?t.total:num(pv),recv=Math.min(paid,t.total),due=r2(t.total-recv);
  if(due>0&&!selCust){toast('বাকিতে বিক্রির জন্য ক্রেতা বাছুন');($('#cuQ')||{}).focus?.();return}
  const c=custById(selCust),d=today(),n=S.sales.filter(s=>s.date===d).length+1;
  const sale={id:uid(),no:'AM-'+d.slice(2).replace(/-/g,'')+'-'+pad(n),date:d,time:nowT(),custId:selCust||'',customer:c?c.name:'',phone:c?c.phone||'':'',items:out,sub:t.sub,disc:t.disc,total:t.total,paid,recv,due,by:role};
  $('#sell').disabled=true;
  try{for(const m of Object.values(work))await put('meds',m);await put('sales',sale);clearSale();renderAll();showMemo(sale)}catch(e){fail(e)}
  $('#sell').disabled=false;
});

/* ================= মেমো ================= */
function memoBody(s){
  const sh=shop(),rt=sum(retOf(s),r=>r.amount);
  return`<h3>আল মাক্বাম ফার্মেসী</h3><div class="c" style="font-size:13px">আল মাক্বাম ফাউন্ডেশন পরিচালিত${sh.address?'<br>'+esc(sh.address):''}${sh.phone?'<br>মোবাইল: '+esc(sh.phone):''}${sh.license?'<br>ড্রাগ লাইসেন্স: '+esc(sh.license):''}</div><hr><div style="display:flex;justify-content:space-between;font-size:14px;gap:8px;flex-wrap:wrap"><span>মেমো: ${esc(s.no)}</span><span>${fD(s.date)} · ${bn(s.time||'')}</span></div>${s.customer||s.phone?`<div style="font-size:14px">ক্রেতা: ${esc(s.customer)} ${esc(s.phone)}</div>`:''}<table style="width:100%;border-collapse:collapse;margin-top:6px"><tr><th style="text-align:left">ওষুধ</th><th style="text-align:right">পরিমাণ</th><th style="text-align:right">দর</th><th style="text-align:right">মোট</th></tr>${s.items.map(i=>`<tr><td>${esc(i.name)}</td><td style="text-align:right">${bn(i.qty)} ${esc(i.ul||'')}</td><td style="text-align:right">${bn(i.price)}</td><td style="text-align:right">${bn(r2(i.qty*i.price))}</td></tr>`).join('')}</table><hr><div style="text-align:right">উপমোট ${tk(s.sub)}${s.disc?'<br>ছাড় '+tk(s.disc):''}<br><b style="font-size:18px">মোট ${tk(s.total)}</b><br>গ্রহণ ${tk(s.paid)}${sDue(s)>0?' · <b>বাকি '+tk(sDue(s))+'</b>':' · ফেরত '+tk(Math.max(0,num(s.paid)-num(s.total)))}${rt?'<br>পরে ফেরত দেওয়া হয়েছে '+tk(rt):''}</div><hr><div class="c" style="font-size:13px">${esc(sh.footer||'ধন্যবাদ, আবার আসবেন। বিক্রিত ওষুধ ফেরতযোগ্য নয়।')}</div>`;
}
const memoDoc=s=>`<!DOCTYPE html><html lang="bn"><head><meta charset="utf-8"><title>${esc(s.no)}</title><link href="https://fonts.googleapis.com/css2?family=Hind+Siliguri:wght@400;600;700&display=swap" rel="stylesheet"><style>body{font:14px/1.45 "Hind Siliguri",sans-serif;max-width:80mm;margin:0 auto;padding:6px;color:#000}h3{text-align:center;margin:0;font-size:18px}.c{text-align:center}td,th{padding:3px 1px;font-size:13px}hr{border:0;border-top:1px dashed #000}@page{margin:4mm}</style></head><body>${memoBody(s)}<script>setTimeout(function(){print()},700)<\/script></body></html>`;
const inArtifact=()=>mode==='db';
function showMemo(s){
  openM(mHead('ক্যাশ মেমো')+`<div class="memo">${memoBody(s)}</div><div class="row" style="margin-top:14px">${inArtifact()?'':'<button class="btn p" id="mPr">প্রিন্ট</button>'}<button class="btn${inArtifact()?' p':''}" id="mDl">প্রিন্টের জন্য ডাউনলোড</button><button class="btn" id="mCp">লেখা কপি</button><button class="btn" data-x>ঠিক আছে</button></div>`);
  const pr=$('#mPr');if(pr)pr.onclick=()=>{const f=document.createElement('iframe');f.style.cssText='position:fixed;width:0;height:0;border:0';document.body.appendChild(f);f.srcdoc=memoDoc(s);setTimeout(()=>f.remove(),60000)};
  $('#mDl').onclick=()=>saveFile(s.no+'.html',new Blob([memoDoc(s)],{type:'text/html'}));
  $('#mCp').onclick=async()=>{const t=`আল মাক্বাম ফার্মেসী\nমেমো ${s.no} · ${fD(s.date)}\n`+s.items.map(i=>`${i.name} × ${bn(i.qty)} ${i.ul||''} = ${tk(i.qty*i.price)}`).join('\n')+`\nমোট ${tk(s.total)}`+(sDue(s)>0?`\nবাকি ${tk(sDue(s))}`:'');try{await navigator.clipboard.writeText(t);toast('কপি হয়েছে')}catch(e){toast('কপি করা যায়নি')}};
}

/* ================= মেমো ও ফেরত ট্যাব ================= */
function renderMemos(){
  const q=$('#mq').value.trim().toLowerCase();
  const r=sortD(S.sales).filter(s=>!q||(s.no+' '+(s.customer||'')+' '+(s.phone||'')).toLowerCase().includes(q)).slice(0,100);
  $('#memoT').innerHTML=r.length?r.map(s=>{const rt=sum(retOf(s),x=>x.amount);return`<tr><td><b>${esc(s.no)}</b></td><td>${fD(s.date)} ${bn(s.time||'')}</td><td>${esc(s.customer||'—')}</td><td class="num">${tk(s.total)}</td><td class="num">${rt?tk(rt):'—'}</td><td class="num ${sDue(s)>0?'red':''}">${sDue(s)>0?tk(sDue(s)):'—'}</td><td><div class="acts"><button class="btn s" data-memo="${esc(s.id)}">মেমো</button><button class="btn s" data-ret="${esc(s.id)}">ফেরত</button></div></td></tr>`}).join(''):'<tr><td colspan="7" class="empty">কোনো মেমো পাওয়া যায়নি</td></tr>';
  const rs=sortD(S.returns).slice(0,40);
  $('#retT').innerHTML=rs.length?rs.map(x=>`<tr><td>${fD(x.date)} ${bn(x.time||'')}</td><td>${esc(x.saleNo)}</td><td>${x.items.map(i=>esc(i.name)+' × '+bn(i.qty)).join(', ')}</td><td>${x.mode==='due'?'বাকি থেকে বাদ':'নগদ ফেরত'}</td><td class="num">${tk(x.amount)}</td></tr>`).join(''):'<tr><td colspan="5" class="empty">এখনো কোনো ফেরত নেই</td></tr>';
}
$('#mq').addEventListener('input',renderMemos);
$('#memoT').addEventListener('click',e=>{const m=e.target.closest('[data-memo]'),r=e.target.closest('[data-ret]');if(m)showMemo(S.sales.find(s=>s.id===m.dataset.memo));if(r)retForm(S.sales.find(s=>s.id===r.dataset.ret))});
const netPerBase=(s,it)=>num(it.price)/itF(it)*(num(s.sub)?num(s.total)/num(s.sub):1);
function retForm(s){
  const left=it=>r2((num(it.qty)*itF(it)-num(it.ret))/itF(it));
  if(!s.items.some(it=>left(it)>0)){toast('এই মেমোর সব ওষুধ আগেই ফেরত নেওয়া হয়েছে');return}
  openM(mHead('ফেরত — '+esc(s.no))+`<p class="mute" style="margin-top:-6px">${fD(s.date)} · ${esc(s.customer||'সাধারণ ক্রেতা')} · মোট ${tk(s.total)}</p>
  <table class="rt stack"><thead><tr><th>ওষুধ</th><th class="num">বিক্রি</th><th class="num">ফেরতযোগ্য</th><th class="num">ফেরত</th></tr></thead><tbody>${s.items.map((it,i)=>`<tr><td>${esc(it.name)}</td><td class="num">${bn(it.qty)} ${esc(it.ul||'')}</td><td class="num">${bn(left(it))} ${esc(it.ul||'')}</td><td class="num"><input data-r="${i}" inputmode="decimal" value="0" ${left(it)>0?'':'disabled'}></td></tr>`).join('')}</tbody></table>
  <div class="row" style="margin-top:10px"><button class="btn s" id="rAll">সব ফেরত</button><span class="grow"></span><span>ফেরতের টাকা: <b id="rAmt" class="num">৳০</b></span></div>
  ${s.custId?`<div style="margin-top:10px"><label class="pill"><input type="radio" name="rm" value="cash" checked> নগদ ফেরত</label><label class="pill"><input type="radio" name="rm" value="due"> ক্রেতার বাকি থেকে বাদ</label></div>`:''}
  <div class="row" style="margin-top:16px"><span class="grow"></span><button class="btn" data-x>বাতিল</button><button class="btn p" id="rSave">ফেরত সংরক্ষণ</button></div>`);
  const qs=()=>s.items.map((it,i)=>{const el=$(`[data-r="${i}"]`);return Math.min(Math.max(0,num(el.value)),left(it))});
  const amt=()=>{const q=qs();return r2(s.items.reduce((a,it,i)=>a+q[i]*itF(it)*netPerBase(s,it),0))};
  const upd=()=>{$('#rAmt').textContent=tk(amt())};
  $('#mbox').querySelector('tbody').oninput=upd;
  $('#rAll').onclick=()=>{s.items.forEach((it,i)=>{const el=$(`[data-r="${i}"]`);if(!el.disabled)el.value=left(it)});upd()};
  $('#rSave').onclick=async()=>{
    if(!guard())return;const q=qs();if(!q.some(x=>x>0)){toast('ফেরতের পরিমাণ দিন');return}
    const md=(document.querySelector('input[name=rm]:checked')||{}).value||'cash';
    const ns={...s,items:s.items.map(it=>({...it,used:(it.used||[]).map(u=>({...u}))}))},meds={},ritems=[];
    ns.items.forEach((it,i)=>{if(!(q[i]>0))return;let base=r2(q[i]*itF(it));const m=meds[it.medId]||(medById(it.medId)?{...medById(it.medId),batches:(medById(it.medId).batches||[]).map(b=>({...b}))}:null);
      ritems.push({medId:it.medId,name:it.name,qty:base,amount:r2(base*netPerBase(s,it)),cost:num(it.cost)});it.ret=r2(num(it.ret)+base);
      if(!m)return;meds[it.medId]=m;
      for(let j=it.used.length-1;j>=0&&base>0;j--){const u=it.used[j],can=r2(num(u.qty)-num(u.r));if(can<=0)continue;const t=Math.min(can,base);u.r=r2(num(u.r)+t);base=r2(base-t);addBatch(m.batches,{b:u.b,exp:u.exp,qty:t,cost:u.cost})}
      if(base>0)addBatch(m.batches,{b:'ফেরত',exp:nearExp(m)||'',qty:base,cost:num(it.cost)});
    });
    const ret={id:uid(),date:today(),time:nowT(),saleId:s.id,saleNo:s.no,custId:s.custId||'',items:ritems,amount:r2(sum(ritems,x=>x.amount)),mode:s.custId?md:'cash',by:role};
    $('#rSave').disabled=true;
    try{for(const m of Object.values(meds))await put('meds',m);await put('sales',ns);await put('returns',ret);closeM();renderAll();toast('ফেরত সংরক্ষিত, স্টকে যোগ হয়েছে — '+(ret.mode==='due'?'বাকি থেকে বাদ ':'ক্রেতাকে দিন ')+tk(ret.amount))}catch(e){fail(e);$('#rSave').disabled=false}
  };
}

/* ================= স্টক ================= */
function renderStock(){
  const q=$('#sq').value.trim().toLowerCase(),f=$('#sf').value;
  let r=S.meds.filter(m=>(m.name+' '+(m.generic||'')+' '+(m.company||'')+' '+(m.barcode||'')).toLowerCase().includes(q));
  if(f==='low')r=r.filter(low);if(f==='soon')r=r.filter(soon);if(f==='exp')r=r.filter(m=>expQty(m)>0);
  r.sort(byName);
  $('#stockT').innerHTML=r.length?r.slice(0,300).map(m=>{const[t,k]=stat(m),ne=nearExp(m),ex=expQty(m);return`<tr><td><b>${esc(medName(m))}</b><br><span class="mute">${esc(m.form||'')}${m.generic?' · '+esc(m.generic):''}${m.barcode?' · '+esc(m.barcode):''}</span></td><td>${esc(m.company||'')}</td><td class="num"><b>${qtyTxt(m,stockOf(m))}</b>${ex?`<br><span class="mute red">মেয়াদোত্তীর্ণ ${bn(ex)}</span>`:''}</td><td>${fYM(ne)}</td><td class="num">${tk(m.sell)}/${esc(uName(m,'piece'))}${num(m.pps)>1?`<br><span class="mute">${tk(num(m.sell)*num(m.pps))}/পাতা</span>`:''}</td><td><span class="chip ${k}">${t}</span></td><td>${isMgr()?`<button class="btn s" data-ed="${esc(m.id)}">সম্পাদনা</button>`:''}</td></tr>`}).join('')+(r.length>300?`<tr><td colspan="7" class="mute">আরও ${bn(r.length-300)}টি — খুঁজে নির্দিষ্ট করুন</td></tr>`:''):`<tr><td colspan="7" class="empty">${S.meds.length?'এই ফিল্টারে কোনো ওষুধ নেই':'এখনো কোনো ওষুধ যোগ করা হয়নি'}</td></tr>`;
  const ns=S.meds.filter(m=>m.sample).length;
  $('#sampleBar').innerHTML=ns&&isMgr()?`<div class="card row" style="margin-bottom:12px;background:var(--warnbg);border-color:transparent"><span class="grow">তালিকায় ${bn(ns)}টি নমুনা ওষুধ আছে, দেখার সুবিধার জন্য। নিজের ওষুধ যোগ করার পর এগুলো মুছে দিন।</span><button class="btn s d" id="delSample">নমুনা মুছুন</button></div>`:'';
  $('#stockV').textContent=isMgr()?'মোট মজুদের ক্রয়মূল্য: '+tk(sum(S.meds,m=>sum((m.batches||[]).filter(b=>!isExp(b)),b=>num(b.qty)*num(b.cost))))+' · বিক্রয়মূল্য: '+tk(sum(S.meds,m=>stockOf(m)*num(m.sell))):'';
}
$('#sq').addEventListener('input',renderStock);$('#sf').addEventListener('change',renderStock);
$('#sampleBar').addEventListener('click',async e=>{if(e.target.id!=='delSample'||!guard(1))return;try{for(const m of S.meds.filter(x=>x.sample))await del('meds',m.id);renderAll();toast('নমুনা ওষুধ মুছে ফেলা হয়েছে')}catch(er){fail(er)}});
const FORMS=['ট্যাবলেট','ক্যাপসুল','সিরাপ','সাসপেনশন','ইনজেকশন','ড্রপ','ক্রিম/মলম','ইনহেলার','স্যালাইন','অন্যান্য'];
const UNITS=['পিস','ট্যাবলেট','ক্যাপসুল','বোতল','টিউব','ভায়াল','অ্যাম্পুল','প্যাকেট','স্যাশে'];
let mb=[];
function medForm(m){
  m=m||{batches:[],min:10,unit:'পিস'};mb=(m.batches||[]).map(b=>({...b}));
  openM(mHead(m.id?'ওষুধ সম্পাদনা':'নতুন ওষুধ')+`<div class="grid2">
  <label class="f">ব্র্যান্ড নাম *<input id="fN" value="${esc(m.name)}"></label><label class="f">শক্তি (যেমন 500mg)<input id="fS" value="${esc(m.strength)}"></label>
  <label class="f">জেনেরিক<input id="fG" value="${esc(m.generic)}"></label><label class="f">কোম্পানি<input id="fC" value="${esc(m.company)}"></label>
  <label class="f">ধরন<select id="fF">${FORMS.map(x=>`<option ${m.form===x?'selected':''}>${x}</option>`).join('')}</select></label>
  <label class="f">বারকোড (স্ক্যান করুন)<input id="fB0" value="${esc(m.barcode)}"></label></div>
  <h3 style="font-size:16px;margin:16px 0 6px">একক ও দাম</h3>
  <div class="grid3"><label class="f">মূল একক<select id="fU">${UNITS.map(x=>`<option ${(m.unit||'পিস')===x?'selected':''}>${x}</option>`).join('')}</select></label><label class="f">এক পাতায় কয়টি<input id="fPP" inputmode="numeric" value="${esc(m.pps||'')}" placeholder="পাতা না থাকলে খালি"></label><label class="f">এক বক্সে মোট কয়টি<input id="fPB" inputmode="numeric" value="${esc(m.ppb||'')}" placeholder="যেমন 100"></label>
  <label class="f">বিক্রয় দর / মূল একক (৳) *<input id="fP" inputmode="decimal" value="${esc(m.sell??'')}"></label><label class="f">ন্যূনতম স্টক (মূল এককে)<input id="fM" inputmode="numeric" value="${esc(m.min??10)}"></label><div class="mute" id="fHint" style="align-self:end"></div></div>
  <h3 style="font-size:16px;margin:16px 0 4px">ব্যাচ ও মজুদ (মূল এককে)</h3><p class="mute" style="margin:0 0 6px">প্রারম্ভিক মজুদ বা গণনার পর সমন্বয় এখানে; নিয়মিত ক্রয় "ক্রয়" ট্যাবে দিন। মেয়াদোত্তীর্ণ ব্যাচ নষ্ট করলে লাইন মুছে দিন।</p>
  <table class="bt stack"><thead><tr><th>ব্যাচ</th><th>মেয়াদ</th><th>পরিমাণ</th><th>ক্রয় দর/একক</th><th></th></tr></thead><tbody id="fB"></tbody></table>
  <button class="btn s" id="fBA" style="margin-top:6px">+ ব্যাচ</button>
  <div class="row" style="margin-top:16px">${m.id?'<button class="btn d" id="fDel">মুছুন</button>':''}<span class="grow"></span><button class="btn" data-x>বাতিল</button><button class="btn p" id="fSave">সংরক্ষণ</button></div>`,true);
  const hint=()=>{const s=num($('#fP').value),pp=num($('#fPP').value),pb=num($('#fPB').value);$('#fHint').textContent=[pp>1?'পাতা '+tk(s*pp):'',pb>1?'বক্স '+tk(s*pb):''].filter(Boolean).join(' · ')};hint();
  ['#fP','#fPP','#fPB'].forEach(x=>$(x).addEventListener('input',hint));
  const rb=()=>{$('#fB').innerHTML=mb.map((b,i)=>`<tr><td><input data-b="${i}" data-k="b" value="${esc(b.b)}"></td><td><input type="month" data-b="${i}" data-k="exp" value="${esc(b.exp)}"></td><td><input data-b="${i}" data-k="qty" inputmode="decimal" value="${esc(b.qty)}"></td><td><input data-b="${i}" data-k="cost" inputmode="decimal" value="${esc(b.cost)}"></td><td><button class="btn s d" data-bx="${i}">×</button></td></tr>`).join('')||'<tr><td colspan="5" class="mute">কোনো ব্যাচ নেই</td></tr>'};rb();
  $('#fB').oninput=e=>{const i=e.target.dataset.b;if(i!=null)mb[i][e.target.dataset.k]=e.target.value};
  $('#fB').onclick=e=>{const x=e.target.dataset.bx;if(x!=null){mb.splice(+x,1);rb()}};
  $('#fBA').onclick=()=>{mb.push({b:'',exp:'',qty:'',cost:''});rb()};
  $('#fSave').onclick=async()=>{if(!guard(1))return;const n=$('#fN').value.trim();if(!n){toast('ওষুধের নাম দিন');return}
    const bc=$('#fB0').value.trim();if(bc&&S.meds.some(x=>x.id!==m.id&&String(x.barcode||'')===bc)){toast('এই বারকোড অন্য ওষুধে আছে');return}
    const o={...m,id:m.id||uid(),name:n,strength:$('#fS').value.trim(),generic:$('#fG').value.trim(),company:$('#fC').value.trim(),form:$('#fF').value,barcode:bc,unit:$('#fU').value,pps:num($('#fPP').value)||0,ppb:num($('#fPB').value)||0,sell:num($('#fP').value),min:num($('#fM').value),batches:mb.filter(b=>num(b.qty)>0).map(b=>({b:String(b.b||'').trim(),exp:b.exp||'',qty:num(b.qty),cost:num(b.cost)}))};
    delete o.sample;try{await put('meds',o);closeM();renderAll();toast('সংরক্ষিত')}catch(e){fail(e)}};
  const d=$('#fDel');if(d)d.onclick=()=>twice(d,async()=>{try{await del('meds',m.id);closeM();renderAll();toast('মুছে ফেলা হয়েছে')}catch(e){fail(e)}});
}
$('#addMed').addEventListener('click',()=>medForm());
$('#stockT').addEventListener('click',e=>{const b=e.target.closest('[data-ed]');if(b)medForm(medById(b.dataset.ed))});

/* ================= ক্রেতা ================= */
function custForm(c,after){
  c=c||{};
  openM(mHead(c.id?'ক্রেতা সম্পাদনা':'নতুন ক্রেতা')+`<div class="grid2"><label class="f">নাম *<input id="kN" value="${esc(c.name)}"></label><label class="f">মোবাইল<input id="kP" value="${esc(c.phone)}" inputmode="tel"></label></div><label class="f" style="margin-top:10px">ঠিকানা<input id="kA" value="${esc(c.address)}"></label><div class="row" style="margin-top:16px"><span class="grow"></span><button class="btn" data-x>বাতিল</button><button class="btn p" id="kSave">সংরক্ষণ</button></div>`);
  $('#kSave').onclick=async()=>{if(!guard())return;const n=$('#kN').value.trim(),p=$('#kP').value.trim();if(!n){toast('নাম দিন');return}
    if(p&&S.customers.some(x=>x.id!==c.id&&x.phone===p)){toast('এই মোবাইল নম্বরে ক্রেতা আগেই আছে');return}
    const o={...c,id:c.id||uid(),name:n,phone:p,address:$('#kA').value.trim(),since:c.since||today()};
    try{await put('customers',o);closeM();renderAll();toast('সংরক্ষিত');if(after)after(o.id)}catch(e){fail(e)}};
}
function renderCust(){
  const q=$('#kq').value.trim().toLowerCase();
  const r=S.customers.filter(c=>!q||(c.name+' '+(c.phone||'')).toLowerCase().includes(q)).map(c=>({c,d:custDue(c.id),t:sum(S.sales.filter(s=>s.custId===c.id),s=>s.total)})).sort((a,b)=>b.d-a.d||byName(a.c,b.c));
  $('#cuT').innerHTML=r.length?r.map(({c,d,t})=>`<tr><td><b>${esc(c.name)}</b>${c.address?'<br><span class="mute">'+esc(c.address)+'</span>':''}</td><td>${esc(c.phone||'')}</td><td class="num">${tk(t)}</td><td class="num"><b class="${d>0?'red':''}">${tk(d)}</b></td><td><div class="acts"><button class="btn s" data-cp="${esc(c.id)}" ${d>0?'':'disabled'}>আদায়</button><button class="btn s" data-cl="${esc(c.id)}">খাতা</button><button class="btn s" data-ce="${esc(c.id)}">সম্পাদনা</button></div></td></tr>`).join(''):`<tr><td colspan="5" class="empty">${S.customers.length?'মিল পাওয়া যায়নি':'কোনো ক্রেতা যোগ করা হয়নি'}</td></tr>`;
}
function custPay(c){
  openM(mHead(esc(c.name)+' — বাকি আদায়')+`<p>বর্তমান বাকি: <b class="red">${tk(custDue(c.id))}</b></p><div class="grid2"><label class="f">তারিখ<input type="date" id="cpD" value="${today()}"></label><label class="f">টাকা *<input id="cpA" inputmode="decimal" value="${custDue(c.id)}"></label></div><label class="f" style="margin-top:10px">নোট<input id="cpN" placeholder="যেমন: নগদ / বিকাশ"></label><div class="row" style="margin-top:16px"><span class="grow"></span><button class="btn" data-x>বাতিল</button><button class="btn p" id="cpS">সংরক্ষণ</button></div>`);
  $('#cpS').onclick=async()=>{if(!guard())return;const a=num($('#cpA').value);if(a<=0){toast('টাকার পরিমাণ দিন');return}try{await put('custpays',{id:uid(),custId:c.id,date:$('#cpD').value||today(),time:nowT(),amount:a,note:$('#cpN').value.trim(),by:role});closeM();renderAll();toast('আদায় সংরক্ষিত')}catch(e){fail(e)}};
}
function custLedger(c){
  const ev=[...S.sales.filter(s=>s.custId===c.id).map(s=>({d:s.date,t:s.time||'',txt:'মেমো '+s.no+' (মোট '+tk(s.total)+', গ্রহণ '+tk(sRecv(s))+')',plus:sDue(s)})),
    ...S.custpays.filter(p=>p.custId===c.id).map(p=>({d:p.date,t:p.time||'',txt:'আদায়'+(p.note?' — '+p.note:''),minus:num(p.amount),pid:p.id})),
    ...S.returns.filter(r=>r.custId===c.id&&r.mode==='due').map(r=>({d:r.date,t:r.time||'',txt:'ফেরত — মেমো '+r.saleNo,minus:num(r.amount)}))].sort((a,b)=>(a.d+a.t).localeCompare(b.d+b.t));
  let bal=0;const rows=ev.map(e=>{bal=r2(bal+(e.plus||0)-(e.minus||0));return`<tr><td>${fD(e.d)}</td><td>${esc(e.txt)}</td><td class="num">${e.plus?tk(e.plus):''}</td><td class="num">${e.minus?tk(e.minus):''}</td><td class="num"><b>${tk(bal)}</b></td><td>${e.pid&&isMgr()?`<button class="btn s d" data-pdel="${esc(e.pid)}">মুছুন</button>`:''}</td></tr>`});
  openM(mHead(esc(c.name)+' — খাতা')+`<p class="mute" style="margin-top:-6px">${esc(c.phone||'')} ${esc(c.address||'')}</p><table class="stack"><thead><tr><th>তারিখ</th><th>বিবরণ</th><th class="num">বাকি যোগ</th><th class="num">জমা</th><th class="num">ব্যালান্স</th><th></th></tr></thead><tbody id="lgT">${rows.reverse().join('')||'<tr><td colspan="6" class="empty">কোনো লেনদেন নেই</td></tr>'}</tbody></table>`,true);
  $('#lgT').onclick=e=>{const b=e.target.closest('[data-pdel]');if(b)twice(b,async()=>{try{await del('custpays',b.dataset.pdel);renderAll();custLedger(c)}catch(er){fail(er)}})};
}
$('#kq').addEventListener('input',renderCust);
$('#addCu').addEventListener('click',()=>custForm());
$('#cuT').addEventListener('click',e=>{const p=e.target.closest('[data-cp]'),l=e.target.closest('[data-cl]'),ed=e.target.closest('[data-ce]');if(p)custPay(custById(p.dataset.cp));if(l)custLedger(custById(l.dataset.cl));if(ed)custForm(custById(ed.dataset.ce))});

/* ================= ক্রয় ================= */
const blankRow=()=>({medId:'',u:'piece',b:'',exp:'',qty:'',cost:''});
let pr=[blankRow()];
function supOpts(sel){return'<option value="">— নগদ ক্রয় / সাপ্লায়ার ছাড়া —</option>'+[...S.suppliers].sort(byName).map(s=>`<option value="${esc(s.id)}" ${s.id===sel?'selected':''}>${esc(s.name)}</option>`).join('')}
function renderPRows(){
  $('#medList').innerHTML=[...S.meds].sort(byName).map(m=>`<option value="${esc(medLabel(m))}">`).join('');
  $('#pRows').innerHTML=pr.map((r,i)=>{const m=medById(r.medId);return`<tr class="prow"><td><input list="medList" data-p="${i}" data-k="med" value="${m?esc(medLabel(m)):''}" placeholder="নাম লিখুন বা স্ক্যান"></td><td><select data-p="${i}" data-k="u">${m?units(m).map(u=>`<option value="${u}" ${u===r.u?'selected':''}>${esc(uName(m,u))}</option>`).join(''):'<option>—</option>'}</select></td><td><input data-p="${i}" data-k="b" value="${esc(r.b)}"></td><td><input type="month" data-p="${i}" data-k="exp" value="${esc(r.exp)}"></td><td><input data-p="${i}" data-k="qty" inputmode="decimal" value="${esc(r.qty)}" style="text-align:right"></td><td><input data-p="${i}" data-k="cost" inputmode="decimal" value="${esc(r.cost)}" style="text-align:right"></td><td class="num" id="pl${i}">${tk(num(r.qty)*num(r.cost))}</td><td><button class="btn s d" data-px="${i}">×</button></td></tr>`}).join('');
  pTot();
}
const pTot=()=>{$('#pTot').textContent=tk(sum(pr,r=>num(r.qty)*num(r.cost)))};
function resolveMed(v){v=v.trim();const l=v.toLowerCase();return S.meds.find(m=>medLabel(m)===v)||S.meds.find(m=>m.barcode&&String(m.barcode).toLowerCase()===l)||S.meds.find(m=>medName(m).toLowerCase()===l)}
function lastCost(m){const b=(m.batches||[]).slice(-1)[0];if(b)return num(b.cost);for(const p of sortD(S.purchases)){const it=p.items.find(x=>x.medId===m.id);if(it)return num(it.cost)}return 0}
$('#pRows').addEventListener('input',e=>{const i=e.target.dataset.p,k=e.target.dataset.k;if(i==null||k==='med'||k==='u')return;pr[i][k]=e.target.value;$('#pl'+i).textContent=tk(num(pr[i].qty)*num(pr[i].cost));pTot()});
$('#pRows').addEventListener('change',e=>setTimeout(()=>pChange(e),0));
function pChange(e){const i=e.target.dataset.p,k=e.target.dataset.k;if(i==null)return;const r=pr[i];
  if(k==='med'){const m=resolveMed(e.target.value);if(!m){if(e.target.value.trim())toast('তালিকায় এই ওষুধ নেই');r.medId='';renderPRows();return}r.medId=m.id;r.u=bigU(m);r.cost=r2(lastCost(m)*fac(m,r.u))||'';renderPRows();const n=$(`[data-p="${i}"][data-k="b"]`);if(n)n.focus()}
  if(k==='u'){const m=medById(r.medId);if(!m)return;const old=fac(m,r.u);r.u=e.target.value;if(num(r.cost))r.cost=r2(num(r.cost)/old*fac(m,r.u));renderPRows()}}
$('#pRows').addEventListener('click',e=>{const x=e.target.dataset.px;if(x!=null){pr.splice(+x,1);if(!pr.length)pr.push(blankRow());renderPRows()}});
$('#pAdd').addEventListener('click',()=>{pr.push(blankRow());renderPRows()});
$('#pSave').addEventListener('click',async()=>{
  if(!guard(1))return;
  const rows=pr.filter(r=>r.medId&&num(r.qty)>0);if(!rows.length){toast('অন্তত একটি ওষুধ ও পরিমাণ দিন');return}
  if(rows.some(r=>!r.exp)){toast('প্রতিটি লাইনে মেয়াদের মাস দিন');return}
  const items=rows.map(r=>{const m=medById(r.medId),f=fac(m,r.u);return{medId:r.medId,name:medName(m),u:r.u,ul:uName(m,r.u),uQty:num(r.qty),uCost:num(r.cost),b:String(r.b).trim(),exp:r.exp,qty:r2(num(r.qty)*f),cost:r2(num(r.cost)/f*10000)/10000}});
  const total=r2(sum(items,i=>i.uQty*i.uCost));
  const p={id:uid(),date:$('#pDate').value||today(),supId:$('#pSup').value,note:$('#pNote').value.trim(),items,total,paid:Math.min(num($('#pPaid').value),total)};
  $('#pSave').disabled=true;
  try{
    for(const id of new Set(items.map(i=>i.medId))){const m=medById(id),bs=(m.batches||[]).map(b=>({...b}));items.filter(i=>i.medId===id).forEach(it=>addBatch(bs,it));await put('meds',{...m,batches:bs})}
    await put('purchases',p);pr=[blankRow()];$('#pNote').value='';$('#pPaid').value=0;renderAll();toast('ক্রয় সংরক্ষিত, স্টক বেড়েছে');
  }catch(e){fail(e)}
  $('#pSave').disabled=false;
});
async function delPurchase(p){
  const meds={};
  for(const it of p.items){const m=meds[it.medId]||(medById(it.medId)&&{...medById(it.medId),batches:medById(it.medId).batches.map(b=>({...b}))});if(!m)continue;meds[it.medId]=m;
    const b=m.batches.find(x=>sameBatch(x,it));if(!b||num(b.qty)<num(it.qty)){toast(it.name+' — এই ক্রয়ের কিছু অংশ বিক্রি হয়ে গেছে, মোছা যাবে না। স্টক সম্পাদনা করে সমন্বয় করুন।');return}
    b.qty=r2(num(b.qty)-num(it.qty));}
  try{for(const m of Object.values(meds)){m.batches=m.batches.filter(b=>num(b.qty)>0);await put('meds',m)}await del('purchases',p.id);renderAll();toast('ক্রয় মুছে ফেলা হয়েছে, স্টক কমেছে')}catch(e){fail(e)}
}
function renderPurch(){
  const v=$('#pSup').value;$('#pSup').innerHTML=supOpts(v);
  if(!$('#pRows').contains(document.activeElement))renderPRows();
  const r=sortD(S.purchases).slice(0,40);
  $('#pList').innerHTML=r.length?r.map(p=>`<tr><td>${fD(p.date)}</td><td>${esc(supName(p.supId)||'নগদ ক্রয়')}${p.note?'<br><span class="mute">'+esc(p.note)+'</span>':''}</td><td>${p.items.map(i=>esc(i.name)+' × '+bn(i.uQty??i.qty)+' '+esc(i.ul||'')).join(', ')}</td><td class="num">${tk(p.total)}</td><td class="num">${tk(p.paid)}</td><td><button class="btn s d" data-pdx="${esc(p.id)}">মুছুন</button></td></tr>`).join(''):'<tr><td colspan="6" class="empty">এখনো কোনো ক্রয় নেই</td></tr>';
}
$('#pList').addEventListener('click',e=>{const b=e.target.closest('[data-pdx]');if(b&&guard(1))twice(b,()=>delPurchase(S.purchases.find(p=>p.id===b.dataset.pdx)))});

/* ================= সাপ্লায়ার ================= */
function renderSup(){
  const r=[...S.suppliers].sort(byName);
  $('#supT').innerHTML=r.length?r.map(s=>{const tp=sum(S.purchases.filter(p=>p.supId===s.id),p=>p.total),d=supDue(s);return`<tr><td><b>${esc(s.name)}</b>${s.address?'<br><span class="mute">'+esc(s.address)+'</span>':''}</td><td>${esc(s.phone||'')}</td><td class="num">${tk(tp)}</td><td class="num">${tk(tp-d)}</td><td class="num"><b class="${d>0?'red':''}">${tk(d)}</b></td><td><div class="acts"><button class="btn s" data-pay="${esc(s.id)}">পরিশোধ</button><button class="btn s" data-se="${esc(s.id)}">সম্পাদনা</button></div></td></tr>`}).join(''):'<tr><td colspan="6" class="empty">কোনো সাপ্লায়ার যোগ করা হয়নি</td></tr>';
  const pays=sortD(S.payments).slice(0,40);
  $('#payT').innerHTML=pays.length?pays.map(p=>`<tr><td>${fD(p.date)}</td><td>${esc(supName(p.supId)||'—')}</td><td>${esc(p.note||'')}</td><td class="num">${tk(p.amount)}</td><td><button class="btn s d" data-pd="${esc(p.id)}">মুছুন</button></td></tr>`).join(''):'<tr><td colspan="5" class="empty">কোনো পরিশোধ নেই</td></tr>';
}
function supForm(s){s=s||{};const used=s.id&&S.purchases.some(p=>p.supId===s.id);
  openM(mHead(s.id?'সাপ্লায়ার সম্পাদনা':'নতুন সাপ্লায়ার')+`<div class="grid2"><label class="f">নাম / কোম্পানি *<input id="sN" value="${esc(s.name)}"></label><label class="f">মোবাইল<input id="sP" value="${esc(s.phone)}" inputmode="tel"></label></div><label class="f" style="margin-top:10px">ঠিকানা / প্রতিনিধি<input id="sA" value="${esc(s.address)}"></label><div class="row" style="margin-top:16px">${s.id&&!used?'<button class="btn d" id="sDel">মুছুন</button>':''}<span class="grow"></span><button class="btn" data-x>বাতিল</button><button class="btn p" id="sSave">সংরক্ষণ</button></div>`);
  $('#sSave').onclick=async()=>{if(!guard(1))return;const n=$('#sN').value.trim();if(!n){toast('নাম দিন');return}try{await put('suppliers',{...s,id:s.id||uid(),name:n,phone:$('#sP').value.trim(),address:$('#sA').value.trim()});closeM();renderAll();toast('সংরক্ষিত')}catch(e){fail(e)}};
  const d=$('#sDel');if(d)d.onclick=()=>twice(d,async()=>{try{await del('suppliers',s.id);closeM();renderAll()}catch(e){fail(e)}});
}
function payForm(s){openM(mHead(esc(s.name)+' — পরিশোধ')+`<p>বর্তমান বকেয়া: <b>${tk(supDue(s))}</b></p><div class="grid2"><label class="f">তারিখ<input type="date" id="yD" value="${today()}"></label><label class="f">টাকা *<input id="yA" inputmode="decimal"></label></div><label class="f" style="margin-top:10px">নোট<input id="yN" placeholder="যেমন: বিকাশ / নগদ / চেক নং"></label><div class="row" style="margin-top:16px"><span class="grow"></span><button class="btn" data-x>বাতিল</button><button class="btn p" id="ySave">সংরক্ষণ</button></div>`);
  $('#ySave').onclick=async()=>{if(!guard(1))return;const a=num($('#yA').value);if(a<=0){toast('টাকার পরিমাণ দিন');return}try{await put('payments',{id:uid(),supId:s.id,date:$('#yD').value||today(),amount:a,note:$('#yN').value.trim()});closeM();renderAll();toast('পরিশোধ সংরক্ষিত')}catch(e){fail(e)}}}
$('#addSup').addEventListener('click',()=>supForm());
$('#supT').addEventListener('click',e=>{const p=e.target.closest('[data-pay]'),ed=e.target.closest('[data-se]');if(p)payForm(S.suppliers.find(s=>s.id===p.dataset.pay));if(ed)supForm(S.suppliers.find(s=>s.id===ed.dataset.se))});
$('#payT').addEventListener('click',e=>{const b=e.target.closest('[data-pd]');if(b&&guard(1))twice(b,async()=>{try{await del('payments',b.dataset.pd);renderAll()}catch(er){fail(er)}})});

/* ================= অর্ডার তালিকা ================= */
const oQ={};
function lastSup(id){for(const p of sortD(S.purchases))if(p.supId&&p.items.some(i=>i.medId===id))return p.supId;return''}
function orderGroups(){
  const g={};
  S.meds.filter(low).sort(byName).forEach(m=>{const u=bigU(m),f=fac(m,u),need=Math.max(num(m.min)*2-stockOf(m),num(m.min),1);const o=oQ[m.id]||{q:Math.max(1,Math.ceil(need/f)),u};const sid=lastSup(m.id),k=sid||('c:'+(m.company||'অন্যান্য'));(g[k]||(g[k]={name:sid?supName(sid):(m.company||'অন্যান্য')+' (কোম্পানি)',items:[]})).items.push({m,o})});
  return Object.entries(g);
}
function renderOrder(){
  if($('#oBox').contains(document.activeElement))return;
  const gs=orderGroups();
  $('#oBox').innerHTML=gs.length?gs.map(([k,g])=>`<div class="card t" style="margin-bottom:14px;padding:12px"><div class="row"><h3 class="grow">${esc(g.name)}</h3><button class="btn s" data-ocp="${esc(k)}">লেখা কপি</button></div><table class="stack"><thead><tr><th>ওষুধ</th><th class="num">এখন আছে</th><th class="num">ন্যূনতম</th><th class="num">অর্ডার</th><th>একক</th></tr></thead><tbody>${g.items.map(({m,o})=>`<tr><td><b>${esc(medName(m))}</b><br><span class="mute">${esc(m.company||'')}</span></td><td class="num">${qtyTxt(m,stockOf(m))}</td><td class="num">${bn(num(m.min))}</td><td class="num"><input data-oq="${esc(m.id)}" value="${o.q}" inputmode="numeric" style="width:6em;text-align:right;min-height:38px"></td><td><select data-ou="${esc(m.id)}" style="width:auto;min-height:38px">${units(m).map(u=>`<option value="${u}" ${u===o.u?'selected':''}>${esc(uName(m,u))}</option>`).join('')}</select></td></tr>`).join('')}</tbody></table></div>`).join(''):'<div class="card empty">সব ওষুধের স্টক ন্যূনতম সীমার ওপরে আছে — এখন অর্ডারের দরকার নেই।</div>';
}
const oCur=m=>oQ[m.id]||(()=>{const u=bigU(m),f=fac(m,u),need=Math.max(num(m.min)*2-stockOf(m),num(m.min),1);return{q:Math.max(1,Math.ceil(need/f)),u}})();
$('#oBox').addEventListener('input',e=>{const id=e.target.dataset.oq;if(id){const m=medById(id);oQ[id]={...oCur(m),q:num(e.target.value)}}});
$('#oBox').addEventListener('change',e=>{const id=e.target.dataset.ou;if(id){const m=medById(id);oQ[id]={...oCur(m),u:e.target.value}}});
$('#oBox').addEventListener('click',async e=>{const b=e.target.closest('[data-ocp]');if(!b)return;const g=orderGroups().find(x=>x[0]===b.dataset.ocp);if(!g)return;
  const lines=g[1].items.map(({m})=>({m,o:oCur(m)})).filter(x=>x.o.q>0).map((x,i)=>`${bn(i+1)}. ${medName(x.m)} (${x.m.company||''}) — ${bn(x.o.q)} ${uName(x.m,x.o.u)}`);
  const t=`আল মাক্বাম ফার্মেসী — অর্ডার\nতারিখ: ${fD(today())}\n${g[1].name}\n\n${lines.join('\n')}`;try{await navigator.clipboard.writeText(t);toast('অর্ডার কপি হয়েছে — WhatsApp/SMS-এ পেস্ট করুন')}catch(er){toast('কপি করা যায়নি')}});
$('#oXl').addEventListener('click',()=>{const rows=[];orderGroups().forEach(([,g])=>g.items.forEach(({m})=>{const o=oCur(m);if(o.q>0)rows.push({'সাপ্লায়ার':g.name,'ওষুধ':medName(m),'কোম্পানি':m.company||'','এখন আছে':stockOf(m),'ন্যূনতম':num(m.min),'অর্ডার':o.q,'একক':uName(m,o.u)})}));saveXlsx('order-'+today()+'.xlsx',[['অর্ডার',rows]])});

/* ================= দিন শেষের ক্যাশ ================= */
const NOTES=[1000,500,200,100,50,20,10,5,2,1];
const cashDay=d=>S.cashdays.find(x=>x.id===d||x.date===d);
function cashCalc(d){
  const prev=cashDay(prevDay(d)),cd=cashDay(d);
  const open=cd?num(cd.opening):(prev?num(prev.counted):0);
  const L={sales:sum(S.sales.filter(s=>s.date===d),sRecv),coll:sum(S.custpays.filter(p=>p.date===d),p=>p.amount),refund:sum(S.returns.filter(r=>r.date===d&&r.mode!=='due'),r=>r.amount),exp:sum(S.expenses.filter(e=>e.date===d),e=>e.amount),sup:sum(S.payments.filter(p=>p.date===d),p=>p.amount)+sum(S.purchases.filter(p=>p.date===d),p=>p.paid)};
  return{open,...L,expected:r2(open+L.sales+L.coll-L.refund-L.exp-L.sup),cd};
}
function renderCash(){
  if($('#cBox').contains(document.activeElement))return;
  const d=$('#cDate').value||today(),c=cashCalc(d),cd=c.cd;
  $('#cBox').innerHTML=`<h3 style="margin-bottom:6px">${fD(d)}${cd?' <span class="chip">বন্ধ করা হয়েছে '+bn(cd.time||'')+'</span>':''}</h3>
  <div class="cl"><span>শুরুর ক্যাশ</span><input id="cOpen" inputmode="decimal" value="${c.open}"></div>
  <div class="cl"><span>+ নগদ বিক্রয়</span><b class="num">${tk(c.sales)}</b></div>
  <div class="cl"><span>+ ক্রেতার বাকি আদায়</span><b class="num">${tk(c.coll)}</b></div>
  <div class="cl"><span>− নগদ ফেরত</span><b class="num">${tk(c.refund)}</b></div>
  <div class="cl"><span>− খরচ</span><b class="num">${tk(c.exp)}</b></div>
  <div class="cl"><span>− সাপ্লায়ারকে পরিশোধ</span><b class="num">${tk(c.sup)}</b></div>
  <div class="cl big"><span>প্রত্যাশিত ক্যাশ</span><span class="num" id="cExp">${tk(c.expected)}</span></div>
  <div class="cl"><span>গুনে পাওয়া ক্যাশ</span><input id="cCnt" inputmode="decimal" value="${cd?cd.counted:''}" placeholder="টাকা"></div>
  <div class="cl big"><span>পার্থক্য</span><span class="num" id="cDiff">—</span></div>
  <label class="f" style="margin-top:10px">নোট<input id="cNote" value="${esc(cd?cd.note:'')}" placeholder="গরমিলের কারণ, ব্যাংকে জমা ইত্যাদি"></label>
  <button class="btn p" id="cSave" style="margin-top:12px;width:100%">${cd?'হালনাগাদ করুন':'দিন বন্ধ করুন'}</button>`;
  cashDiff();
  const h=sortD(S.cashdays).slice(0,30);
  $('#cHist').innerHTML=h.length?h.map(x=>{const df=r2(num(x.counted)-num(x.expected));return`<tr><td>${fD(x.date)}</td><td class="num">${tk(x.expected)}</td><td class="num">${tk(x.counted)}</td><td class="num ${df<0?'red':''}">${df>0?'+':df<0?'−':''}${tk(Math.abs(df))}</td><td>${esc(x.note||'')}</td></tr>`}).join(''):'<tr><td colspan="5" class="empty">এখনো কোনো দিন বন্ধ করা হয়নি</td></tr>';
}
function cashDiff(){const d=$('#cDate').value||today(),c=cashCalc(d),open=num($('#cOpen').value),exp=r2(c.expected-c.open+open);$('#cExp').textContent=tk(exp);const v=$('#cCnt').value.trim();if(v===''){$('#cDiff').textContent='—';$('#cDiff').className='num';return exp}const df=r2(num(v)-exp);$('#cDiff').textContent=(df>0?'+':df<0?'−':'')+tk(Math.abs(df))+(df<0?' কম':df>0?' বেশি':' মিলেছে');$('#cDiff').className='num'+(df<0?' red':'');return exp}
$('#cNotes').innerHTML=NOTES.map(n=>`<label><span>৳${bn(n)}</span>×<input data-n="${n}" inputmode="numeric" placeholder="০"></label>`).join('');
$('#cNotes').addEventListener('input',()=>{let t=0;document.querySelectorAll('#cNotes input').forEach(i=>t+=num(i.dataset.n)*num(i.value));$('#cNoteTot').textContent=tk(t);const c=$('#cCnt');if(c){c.value=t||'';cashDiff()}});
$('#cDate').addEventListener('change',renderCash);
$('#cBox').addEventListener('input',e=>{if(e.target.id==='cOpen'||e.target.id==='cCnt')cashDiff()});
$('#cBox').addEventListener('click',async e=>{if(e.target.id!=='cSave'||!guard())return;const d=$('#cDate').value||today(),cd=cashDay(d);if(cd&&!isMgr()){toast('বন্ধ করা দিন শুধু ম্যানেজার বদলাতে পারবেন');return}
  if($('#cCnt').value.trim()===''){toast('গুনে পাওয়া ক্যাশ লিখুন');return}
  const exp=cashDiff();try{await put('cashdays',{id:d,date:d,time:nowT(),opening:num($('#cOpen').value),expected:exp,counted:num($('#cCnt').value),note:$('#cNote').value.trim(),by:role});document.querySelectorAll('#cNotes input').forEach(i=>i.value='');$('#cNoteTot').textContent='৳০';document.activeElement.blur();renderAll();toast('দিনের হিসাব সংরক্ষিত')}catch(er){fail(er)}});

/* ================= রিপোর্ট ================= */
const sProfit=s=>num(s.total)-saleCost(s);
const rProfit=r=>num(r.amount)-retCost(r);
function renderRep(){
  const d=$('#rDay').value||today(),mo=$('#rMon').value||curYM();
  const ds=S.sales.filter(s=>s.date===d),dr=S.returns.filter(r=>r.date===d),de=S.expenses.filter(e=>e.date===d);
  const ms=S.sales.filter(s=>s.date.startsWith(mo)),mr=S.returns.filter(r=>r.date.startsWith(mo)),me=S.expenses.filter(e=>e.date.startsWith(mo)),mp=S.purchases.filter(p=>p.date.startsWith(mo));
  $('#rDayH').textContent='দৈনিক — '+fD(d);$('#rMonH').textContent='মাসিক — '+fYM(mo);
  const dP=sum(ds,sProfit)-sum(dr,rProfit),dE=sum(de,e=>e.amount);
  $('#rDayC').innerHTML=`<div class="card hi"><span>নিট বিক্রয়</span><b>${tk(sum(ds,s=>s.total)-sum(dr,r=>r.amount))}</b></div><div class="card"><span class="mute">মেমো</span><b>${bn(ds.length)}টি</b></div><div class="card"><span class="mute">বাকিতে বিক্রি</span><b>${tk(sum(ds,sDue))}</b></div><div class="card"><span class="mute">ফেরত</span><b>${tk(sum(dr,r=>r.amount))}</b></div><div class="card"><span class="mute">খরচ</span><b>${tk(dE)}</b></div><div class="card"><span class="mute">নিট লাভ</span><b>${tk(dP-dE)}</b></div>`;
  const mP=sum(ms,sProfit)-sum(mr,rProfit),mE=sum(me,e=>e.amount);
  $('#rMonC').innerHTML=`<div class="card hi"><span>নিট বিক্রয়</span><b>${tk(sum(ms,s=>s.total)-sum(mr,r=>r.amount))}</b></div><div class="card"><span class="mute">ক্রয়</span><b>${tk(sum(mp,p=>p.total))}</b></div><div class="card"><span class="mute">মোট লাভ</span><b>${tk(mP)}</b></div><div class="card"><span class="mute">খরচ</span><b>${tk(mE)}</b></div><div class="card"><span class="mute">নিট লাভ</span><b>${tk(mP-mE)}</b></div>`;
  const[y,m]=mo.split('-').map(Number),nd=new Date(y,m,0).getDate(),vals=[];
  for(let i=1;i<=nd;i++){const k=mo+'-'+pad(i);vals.push([i,sum(ms.filter(s=>s.date===k),s=>s.total)-sum(mr.filter(r=>r.date===k),r=>r.amount),k])}
  const mx=Math.max(1,...vals.map(v=>v[1]));
  $('#rChart').innerHTML=vals.map(([i,v,k])=>`<div class="${k===d?'on':''}" title="${fD(k)}: ${tk(v)}"><i style="height:${Math.max(0,v)/mx*88}%"></i><span>${i%5===1||i===nd?bn(i):''}</span></div>`).join('');
  $('#rSales').innerHTML=ds.length?sortD(ds).map(s=>`<tr><td>${esc(s.no)}</td><td>${bn(s.time||'')}</td><td>${esc(s.customer||'—')}</td><td class="num">${tk(s.total)}</td><td><button class="btn s" data-memo="${esc(s.id)}">মেমো</button></td></tr>`).join(''):'<tr><td colspan="5" class="empty">এই দিনে কোনো বিক্রয় নেই</td></tr>';
  const agg={};ms.forEach(s=>s.items.forEach(i=>{const a=agg[i.medId]||(agg[i.medId]={id:i.medId,name:i.name,q:0,v:0});a.q+=num(i.qty)*itF(i);a.v+=num(i.qty)*num(i.price)}));
  const top=Object.values(agg).sort((a,b)=>b.v-a.v).slice(0,8);
  $('#rTop').innerHTML=top.length?top.map(a=>{const m=medById(a.id);return`<tr><td>${esc(a.name)}</td><td class="num">${m?qtyTxt(m,a.q):bn(a.q)}</td><td class="num">${tk(a.v)}</td></tr>`}).join(''):'<tr><td colspan="3" class="empty">এই মাসে বিক্রয় নেই</td></tr>';
  $('#eList').innerHTML=me.length?sortD(me).map(e=>`<tr><td>${fD(e.date)}</td><td>${esc(e.head)}</td><td class="num">${tk(e.amount)}</td><td><button class="btn s d" data-ed2="${esc(e.id)}">মুছুন</button></td></tr>`).join(''):'<tr><td colspan="4" class="empty">এই মাসে কোনো খরচ নেই</td></tr>';
}
$('#rDay').addEventListener('change',()=>{const v=$('#rDay').value;if(v)$('#rMon').value=v.slice(0,7);renderRep()});
$('#rMon').addEventListener('change',renderRep);
$('#rSales').addEventListener('click',e=>{const b=e.target.closest('[data-memo]');if(b)showMemo(S.sales.find(s=>s.id===b.dataset.memo))});
$('#eAdd').addEventListener('click',async()=>{if(!guard(1))return;const a=num($('#eAmt').value),h=$('#eHead').value.trim();if(!h||a<=0){toast('খাত ও টাকা দিন');return}try{await put('expenses',{id:uid(),date:$('#eDate').value||today(),head:h,amount:a});$('#eHead').value='';$('#eAmt').value='';renderAll();toast('খরচ যোগ হয়েছে')}catch(e){fail(e)}});
$('#eList').addEventListener('click',e=>{const b=e.target.closest('[data-ed2]');if(b&&guard(1))twice(b,async()=>{try{await del('expenses',b.dataset.ed2);renderAll()}catch(er){fail(er)}})});

/* ================= ডেটা ও সেটিংস ================= */
function renderData(){
  const s=shop();
  if(!$('#t-data').contains(document.activeElement)){$('#hA').value=s.address||'';$('#hP').value=s.phone||'';$('#hL').value=s.license||'';$('#hF').value=s.footer||'ধন্যবাদ, আবার আসবেন। বিক্রিত ওষুধ ফেরতযোগ্য নয়।'}
  if(mode==='sb'){
    if($('#staffBox').contains(document.activeElement))return;
    $('#staffBox').innerHTML=`<p class="mute" style="margin:0 0 8px">ম্যানেজার সব করতে পারেন; বিক্রয়কর্মী বিক্রি, ফেরত, ক্রেতা ও ক্যাশ হিসাব করতে পারেন — ক্রয়মূল্য, লাভ, সাপ্লায়ার দেখতে পারেন না। প্রথমে Supabase-এ ইমেইল দিয়ে ব্যবহারকারী বানান, তারপর এখানে ভূমিকা দিন।</p><table><tbody>${S.staff.map(x=>`<tr><td>${esc(x.id)}</td><td>${x.role==='manager'?'ম্যানেজার':'বিক্রয়কর্মী'}</td><td><button class="btn s d" data-sx="${esc(x.id)}">বাদ</button></td></tr>`).join('')||'<tr><td class="mute">কোনো ভূমিকা দেওয়া হয়নি — এখন যে-ই লগইন করবেন তিনিই ম্যানেজার। শুরুতেই নিজেকে ম্যানেজার হিসেবে যোগ করুন।</td></tr>'}</tbody></table><div class="row" style="margin-top:10px"><input id="stE" type="email" placeholder="ইমেইল" style="flex:2 1 180px"><select id="stR" style="flex:1 1 140px"><option value="seller">বিক্রয়কর্মী</option><option value="manager">ম্যানেজার</option></select><button class="btn p" id="stAdd">যোগ</button></div>`;
  }else if(mode==='db'){$('#staffBox').innerHTML='<p class="mute" style="margin:0">Claude-এ এই টুল শেয়ার করার সময় যাঁকে <b>Editor</b> দেবেন তিনি ম্যানেজার, আর <b>Contributor</b> দিলে বিক্রয়কর্মী। বিক্রয়কর্মী ক্রয়, সাপ্লায়ার, খরচ ও সেটিংস বদলাতে পারবেন না।</p>'}
  else $('#staffBox').innerHTML='<p class="mute" style="margin:0">এখন ডেটা শুধু এই ব্রাউজারে আছে, তাই সবাই ম্যানেজার। Supabase যুক্ত করলে ইমেইল দিয়ে লগইন ও ভূমিকা চালু হবে।</p>';
}
$('#hS').addEventListener('click',async()=>{if(!guard(1))return;try{await put('meta',{id:'shop',address:$('#hA').value.trim(),phone:$('#hP').value.trim(),license:$('#hL').value.trim(),footer:$('#hF').value.trim()});toast('সংরক্ষিত')}catch(e){fail(e)}});
$('#staffBox').addEventListener('click',async e=>{
  if(e.target.id==='stAdd'){if(!guard(1))return;const em=$('#stE').value.trim().toLowerCase();if(!/^\S+@\S+\.\S+$/.test(em)){toast('সঠিক ইমেইল দিন');return}
    if(!S.staff.length&&$('#stR').value!=='manager'&&em!==email){toast('প্রথমে অন্তত একজন ম্যানেজার যোগ করুন (নিজেকে)');return}
    try{await put('staff',{id:em,role:$('#stR').value});renderAll()}catch(er){fail(er)}}
  const b=e.target.closest('[data-sx]');if(b&&guard(1)){if(b.dataset.sx===email){toast('নিজেকে বাদ দেওয়া যাবে না');return}twice(b,async()=>{try{await del('staff',b.dataset.sx);renderAll()}catch(er){fail(er)}})}
});

/* --- ইমপোর্ট --- */
const IH=['name','strength','generic','company','form','unit','pcs_per_strip','pcs_per_box','sell_price','min_stock','barcode','batch','expiry','qty','cost_per_unit'];
$('#iTpl').addEventListener('click',()=>saveXlsx('medicine-import-template.xlsx',[['medicines',[{name:'Napa',strength:'500mg',generic:'Paracetamol',company:'Beximco',form:'ট্যাবলেট',unit:'ট্যাবলেট',pcs_per_strip:10,pcs_per_box:200,sell_price:1.2,min_stock:100,barcode:'',batch:'N2411',expiry:'2027-09',qty:400,cost_per_unit:0.95}]],['নির্দেশনা',[{'কলাম':'name','অর্থ':'ব্র্যান্ড নাম (আবশ্যক)'},{'কলাম':'sell_price','অর্থ':'মূল একক প্রতি বিক্রয় দর (আবশ্যক)'},{'কলাম':'unit','অর্থ':'মূল একক: পিস/ট্যাবলেট/ক্যাপসুল/বোতল…'},{'কলাম':'pcs_per_strip / pcs_per_box','অর্থ':'এক পাতায় / এক বক্সে কয়টি (না থাকলে খালি)'},{'কলাম':'expiry','অর্থ':'মেয়াদ, যেমন 2027-09 বা 09/2027'},{'কলাম':'qty, cost_per_unit','অর্থ':'মজুদ (মূল এককে) ও মূল একক প্রতি ক্রয় দর'}]]]));
let iRows=null;
function parseExp(v){if(v===''||v==null)return'';if(typeof v==='number'&&window.XLSX){const d=XLSX.SSF.parse_date_code(v);return d?d.y+'-'+pad(d.m):''}const s=String(v).trim();let m;if((m=s.match(/^(\d{4})[-\/.](\d{1,2})/)))return m[1]+'-'+pad(m[2]);if((m=s.match(/^(\d{1,2})[-\/.](\d{4})$/)))return m[2]+'-'+pad(m[1]);if((m=s.match(/^\d{1,2}[-\/.](\d{1,2})[-\/.](\d{4})$/)))return m[2]+'-'+pad(m[1]);return''}
const keyOf=m=>[m.name,m.strength,m.company].map(x=>String(x||'').trim().toLowerCase()).join('|');
$('#iFile').addEventListener('change',async e=>{
  const f=e.target.files[0];if(!f)return;$('#iPrev').innerHTML='<p class="mute">পড়া হচ্ছে…</p>';
  try{const X=await XL(),wb=X.read(await f.arrayBuffer(),{type:'array'}),ws=wb.Sheets[wb.SheetNames[0]];
    const raw=X.utils.sheet_to_json(ws,{defval:''}).map(r=>{const o={};Object.keys(r).forEach(k=>o[String(k).trim().toLowerCase()]=r[k]);return o});
    const ok=[],bad=[];raw.forEach((r,i)=>{if(!String(r.name).trim()||!(num(r.sell_price)>0)){bad.push(i+2);return}ok.push(r)});
    const ex=new Set(S.meds.map(keyOf));const upd=ok.filter(r=>ex.has(keyOf(r))).length;iRows=ok;
    $('#iPrev').innerHTML=`<p>${bn(ok.length)}টি সারি পাওয়া গেছে — নতুন ${bn(ok.length-upd)}টি, হালনাগাদ ${bn(upd)}টি।${bad.length?` <span class="red">বাদ পড়বে (নাম বা দাম নেই): সারি ${bn(bad.slice(0,15).join(', '))}${bad.length>15?'…':''}</span>`:''}</p><button class="btn p" id="iGo" ${ok.length?'':'disabled'}>ইমপোর্ট করুন</button> <span class="mute" id="iProg"></span>`;
  }catch(er){$('#iPrev').innerHTML='<p class="red">ফাইল পড়া যায়নি। টেমপ্লেট অনুযায়ী Excel বা CSV দিন।</p>'}
});
$('#iPrev').addEventListener('click',async e=>{if(e.target.id!=='iGo'||!iRows||!guard(1))return;e.target.disabled=true;let n=0;
  try{for(const r of iRows){const k=keyOf(r),m=S.meds.find(x=>keyOf(x)===k),o=m?{...m,batches:(m.batches||[]).map(b=>({...b}))}:{id:uid(),batches:[]};
      const set=(f,v)=>{if(v!==''&&v!=null)o[f]=v};
      set('name',String(r.name).trim());set('strength',String(r.strength??'').trim());set('generic',String(r.generic??'').trim());set('company',String(r.company??'').trim());set('form',String(r.form??'').trim()||o.form||'ট্যাবলেট');set('unit',String(r.unit??'').trim()||o.unit||'পিস');
      if(r.pcs_per_strip!=='')o.pps=num(r.pcs_per_strip);if(r.pcs_per_box!=='')o.ppb=num(r.pcs_per_box);o.sell=num(r.sell_price);if(r.min_stock!=='')o.min=num(r.min_stock);else if(o.min==null)o.min=10;if(String(r.barcode).trim())o.barcode=String(r.barcode).trim();
      if(num(r.qty)>0)addBatch(o.batches,{b:String(r.batch??'').trim(),exp:parseExp(r.expiry),qty:num(r.qty),cost:num(r.cost_per_unit)});
      delete o.sample;await put('meds',o);n++;if(n%10===0)$('#iProg').textContent=bn(n)+'/'+bn(iRows.length)}
    toast(bn(n)+'টি ওষুধ ইমপোর্ট হয়েছে');$('#iPrev').innerHTML='';$('#iFile').value='';iRows=null;renderAll()}
  catch(er){fail(er);$('#iProg').textContent=bn(n)+'টি সম্পন্ন — বাকিগুলোর জন্য আবার চেষ্টা করুন'}});

/* --- ব্যাকআপ --- */
$('#bJson').addEventListener('click',()=>{if(!guard(1))return;const o={app:'almaqam-pharmacy',v:2,at:new Date().toISOString(),data:S};saveFile('almaqam-pharmacy-backup-'+today()+'.json',new Blob([JSON.stringify(o)],{type:'application/json'}))});
$('#bXl').addEventListener('click',()=>{if(!guard(1))return;
  saveXlsx('almaqam-pharmacy-'+today()+'.xlsx',[
    ['ওষুধ ও স্টক',[...S.meds].sort(byName).map(m=>({'ওষুধ':medName(m),'জেনেরিক':m.generic||'','কোম্পানি':m.company||'','ধরন':m.form||'','একক':uName(m,'piece'),'স্টক':stockOf(m),'মেয়াদোত্তীর্ণ':expQty(m),'নিকট মেয়াদ':nearExp(m),'বিক্রয় দর':num(m.sell),'ন্যূনতম':num(m.min),'বারকোড':m.barcode||''}))],
    ['ব্যাচ',S.meds.flatMap(m=>(m.batches||[]).map(b=>({'ওষুধ':medName(m),'ব্যাচ':b.b,'মেয়াদ':b.exp,'পরিমাণ':num(b.qty),'ক্রয় দর':num(b.cost)})))],
    ['বিক্রয়',sortD(S.sales).map(s=>({'মেমো':s.no,'তারিখ':s.date,'সময়':s.time,'ক্রেতা':s.customer||'','উপমোট':s.sub,'ছাড়':s.disc,'মোট':s.total,'গ্রহণ':sRecv(s),'বাকি':sDue(s),'লাভ':r2(sProfit(s))}))],
    ['বিক্রয়ের আইটেম',sortD(S.sales).flatMap(s=>s.items.map(i=>({'মেমো':s.no,'তারিখ':s.date,'ওষুধ':i.name,'পরিমাণ':i.qty,'একক':i.ul||'','দর':i.price,'মোট':r2(i.qty*i.price)})))],
    ['ফেরত',sortD(S.returns).map(r=>({'তারিখ':r.date,'মেমো':r.saleNo,'ওষুধ':r.items.map(i=>i.name+' × '+i.qty).join(', '),'ধরন':r.mode==='due'?'বাকি থেকে বাদ':'নগদ','টাকা':r.amount}))],
    ['ক্রয়',sortD(S.purchases).flatMap(p=>p.items.map(i=>({'তারিখ':p.date,'সাপ্লায়ার':supName(p.supId)||'নগদ','ওষুধ':i.name,'ব্যাচ':i.b,'মেয়াদ':i.exp,'পরিমাণ':i.uQty??i.qty,'একক':i.ul||'','দর':i.uCost??i.cost})))],
    ['ক্রেতা',S.customers.map(c=>({'নাম':c.name,'মোবাইল':c.phone||'','ঠিকানা':c.address||'','বাকি':custDue(c.id)}))],
    ['সাপ্লায়ার',S.suppliers.map(s=>({'নাম':s.name,'মোবাইল':s.phone||'','বকেয়া':supDue(s)}))],
    ['খরচ',sortD(S.expenses).map(e=>({'তারিখ':e.date,'খাত':e.head,'টাকা':e.amount}))],
    ['ক্যাশ',sortD(S.cashdays).map(c=>({'তারিখ':c.date,'শুরু':c.opening,'প্রত্যাশিত':c.expected,'গুনে পাওয়া':c.counted,'পার্থক্য':r2(num(c.counted)-num(c.expected)),'নোট':c.note||''}))]
  ])});
$('#bRestore').addEventListener('click',e=>{const b=e.target;if(!guard(1))return;const f=$('#bFile').files[0];if(!f){toast('আগে ব্যাকআপ ফাইল বাছুন');return}
  twice(b,async()=>{try{const o=JSON.parse(await f.text());if(o.app!=='almaqam-pharmacy'||!o.data)throw new Error('এটি এই অ্যাপের ব্যাকআপ নয়');let n=0;
    for(const c of COLS)for(const d of (o.data[c]||[])){if(c==='staff'&&mode!=='sb')continue;await put(c,d);n++}
    toast(bn(n)+'টি রেকর্ড ফেরত আনা হয়েছে');$('#bFile').value='';renderAll()}catch(er){fail(er)}})});

/* ================= সব রেন্ডার ================= */
function renderAll(){
  renderNav();renderKPI();renderRes();
  if($('#cart').contains(document.activeElement))renderBill();else renderCart();
  if(selCust)renderCuBox();
  renderMemos();renderStock();renderCust();renderCash();renderData();
  if(isMgr()){renderPurch();renderSup();renderOrder();renderRep()}
}

/* ================= লগইন ও চালু ================= */
async function startSb(){
  mode='sb';setStatus('ডেটা লোড হচ্ছে…');$('#outBtn').hidden=false;
  const{data:u}=await sb.auth.getUser();email=(u&&u.user&&u.user.email||'').toLowerCase();
  const{data,error}=await sb.from('records').select('collection,id,data');
  if(error){setStatus('ডেটা লোড ব্যর্থ','err');toast(error.message);return}
  COLS.forEach(c=>S[c]=[]);data.forEach(r=>{if(S[r.collection])S[r.collection].push({...r.data,id:r.id})});
  setRoleSb();setStatus('অনলাইনে সংরক্ষিত');renderAll();
  sb.channel('records').on('postgres_changes',{event:'*',schema:'public',table:'records'},p=>{
    if(p.eventType==='DELETE'){const o=p.old;if(o&&S[o.collection])S[o.collection]=S[o.collection].filter(x=>x.id!==o.id)}
    else{const n=p.new;if(n&&S[n.collection])upsert(n.collection,{...n.data,id:n.id})}
    setRoleSb();renderAll()}).subscribe();
}
function setRoleSb(){const st=S.staff.find(x=>x.id===email);role=!S.staff.length?'manager':(st&&st.role==='manager')?'manager':'seller';showWho(email)}
function showWho(name){const w=$('#who');w.hidden=false;w.textContent=(name?name+' · ':'')+(isMgr()?'ম্যানেজার':'বিক্রয়কর্মী')}
$('#lf').addEventListener('submit',async e=>{e.preventDefault();$('#lM').textContent='';const{error}=await sb.auth.signInWithPassword({email:$('#lE').value.trim(),password:$('#lP').value});if(error){$('#lM').textContent='লগইন হয়নি: ইমেইল বা পাসওয়ার্ড ভুল';return}$('#login').classList.remove('on');startSb()});
$('#outBtn').addEventListener('click',async()=>{await sb.auth.signOut();location.reload()});

$('#pDate').value=today();$('#rDay').value=today();$('#rMon').value=curYM();$('#eDate').value=today();$('#cDate').value=today();
renderCuBox();renderAll();
(async()=>{
  const cfg=window.PHARMACY_CONFIG||{};
  if(cfg.supabaseUrl&&cfg.supabaseAnonKey){
    try{await loadScript('https://cdn.jsdelivr.net/npm/@supabase/supabase-js@2.45.4/dist/umd/supabase.min.js')}catch(e){setStatus('Supabase লোড হয়নি — ইন্টারনেট দেখুন','err');return}
    sb=window.supabase.createClient(cfg.supabaseUrl,cfg.supabaseAnonKey);
    const{data}=await sb.auth.getSession();
    if(data.session)startSb();else{setStatus('লগইন প্রয়োজন','warn');$('#login').classList.add('on')}
    return;
  }
  const C=window.claude;
  if(C&&C.use){C.use('downloads').then(d=>{dlCap=d}).catch(()=>{})}
  let d=null;const slow=setTimeout(()=>setStatus('সংযোগ ধীর — অপেক্ষা করুন…','warn'),10000);
  try{d=C&&C.use?await C.use('db'):null}catch(e){d=null}
  clearTimeout(slow);
  if(!d){mode='local';role='manager';loadLocal();setStatus('শুধু এই ব্রাউজারে সংরক্ষিত','warn');renderAll();return}
  db=d;mode='db';setStatus('ডেটা লোড হচ্ছে…');
  try{const u=await C.use('user');role=u&&((await u.isOwner())||(await u.canEdit()))?'manager':(u?'seller':'manager')}catch(e){role='manager'}
  showWho('');renderAll();
  const tmo=setTimeout(()=>{if(ready.size<COLS.length)setStatus('লোড হতে দেরি হচ্ছে…','warn')},10000);
  COLS.forEach(c=>db.collection(c).onSnapshot(snap=>{S[c]=snap.docs.map(x=>({...x.data(),id:x.id}));ready.add(c);if(ready.size===COLS.length){clearTimeout(tmo);setStatus('অনলাইনে সংরক্ষিত')}renderAll()},()=>{clearTimeout(tmo);setStatus('ডেটা লোড ব্যর্থ','err')}));
})();
}
