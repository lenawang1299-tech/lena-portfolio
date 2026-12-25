/* ================================================================
   Investor portal — one program for the NWC and the Kestrel site  (v2)
   Runs in two modes:
   • DEMO  — no config.js present → in-memory example data
   • LIVE  — config.js sets window.NWC_CONFIG = { supabaseUrl, supabaseAnonKey }
   v2: invite-only sign-in, no 1,000-row cap, entity per position,
       edit/delete for positions, distributions, documents, updates and offerings,
       penny-exact pro-rata splits, searchable investor pickers.
   ================================================================ */
/* ================================================================
   Investor portal  (v3, phase-1 insider demo)
   Runs in two modes:
   • DEMO  — no config.js present → in-memory example data
   • LIVE  — config.js sets window.NWC_CONFIG = { supabaseUrl, supabaseAnonKey }
   v3 (DESIGN_NOTES §5): positions/contributions/distributions come from the
   transactions ledger (position_balances view); entities and share classes are
   tables; welcome message + IR contact from settings; NOI from asset_metrics;
   admin "View as investor"; bulk document upload with a review table; no DPI.
   ================================================================ */
const CFG = window.NWC_CONFIG || {};
const LIVE = !!(CFG.supabaseUrl && CFG.supabaseAnonKey);
/* The site's own facts (firm name, contact, logo, photos, tagline) come from site.js, which the build writes from
   sites/<site>/site.json. This one program serves both sites, so no firm's name or picture is written in it.
   Without site.js the page stops here: it must never fall back to the other firm's name. */
const SITE = window.NWC_SITE;
if(!SITE||!SITE.firmName){ document.getElementById('root').innerHTML='<p style="max-width:420px;margin:15vh auto;padding:0 16px;font:16px/1.5 system-ui,sans-serif;text-align:center">This page did not load completely. Please reload it.</p>'; throw new Error('site.js did not load'); }
const FIRM = SITE.firmName;
const IR_EMAIL = SITE.irEmail;
/* One database, two companies. This site serves one of them: SIDE. (The rest of the sides code is further down, after the state.) */
const SIDE = SITE.site, SIDES = ['NWC','Kestrel'], OTHER_SIDE = SIDES.find(x=>x!==SIDE)||null;

/* ---------- formatting ---------- */
const fmt = {
  usd: n => (n==null||n===''?'—': (Number(n)<0?'-':'')+'$'+Math.abs(Math.round(Number(n))).toLocaleString('en-US')),
  usd2: n => (n==null||n===''?'—': (Number(n)<0?'-':'')+'$'+Math.abs(Number(n)).toLocaleString('en-US',{minimumFractionDigits:2,maximumFractionDigits:2})),
  usdk: n => n==null?'—': Math.abs(n)>=1e6 ? '$'+(n/1e6).toFixed(2)+'M' : '$'+Math.round(n/1e3)+'k',
  pct: (n,d=1) => n==null||n===''||isNaN(Number(n))?'—': Number(n).toFixed(d)+'%',
  units: n => n==null?'—': Number(n).toLocaleString('en-US',{maximumFractionDigits:4}),
  date: s => s? new Date(String(s).slice(0,10)+'T00:00:00').toLocaleDateString('en-US',{month:'short',day:'numeric',year:'numeric'}) : '—',
  month: s => s? new Date(s+'T00:00:00').toLocaleDateString('en-US',{month:'short',year:'numeric'}) : '—',
};
const esc = s => String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
/* the site's logo: dark = the version for the dark rail; w = width in pixels, the height follows the picture's own shape */
function logoImg(dark,w){ const src=dark?SITE.logoDark:SITE.logoLight, sz=dark?SITE.logoDarkSize:SITE.logoLightSize; const h=sz&&sz[0]?Math.round(w*sz[1]/sz[0]):0;
  return `<img src="${esc(src)}" alt="${esc(FIRM)}" width="${w}"${h?` height="${h}"`:''}>`; }
const signinPhotos=()=>(SITE.signinPhotos||[]).map(f=>`<div style="background-image:url(${esc(f)})"></div>`).join('');
const todayISO = () => { const d=new Date(); return new Date(d.getTime()-d.getTimezoneOffset()*60000).toISOString().slice(0,10); };
const uid = () => (crypto.randomUUID ? crypto.randomUUID() : String(Math.random()).slice(2));
const sum = (arr,f) => arr.reduce((a,x)=>a+Number(f(x)||0),0);
const chunks = (a,n) => { const o=[]; for(let i=0;i<a.length;i+=n) o.push(a.slice(i,i+n)); return o; };
const by = (arr,key) => Object.fromEntries(arr.map(x=>[x[key],x]));
/* download a table as CSV (opens in Excel). rows = arrays; headers = strings */
function downloadCSV(name, headers, rows){
  const cell=x=>`"${String(x??'').replace(/"/g,'""')}"`;
  const csv='\ufeff'+[headers.map(cell).join(','),...rows.map(r=>r.map(cell).join(','))].join('\r\n');
  const a=document.createElement('a'); a.href=URL.createObjectURL(new Blob([csv],{type:'text/csv;charset=utf-8'})); a.download=`${name}-${todayISO()}.csv`; document.body.appendChild(a); a.click(); setTimeout(()=>{URL.revokeObjectURL(a.href); a.remove();},500);
}
const n2 = x => x==null||x===''?'':Number(x).toFixed(2);
const norm = s => String(s||'').toLowerCase().replace(/&/g,' and ').replace(/[^a-z0-9]+/g,' ').trim();

/* Ledgerly activity → label shown to LPs (DESIGN_NOTES §2.2). Capital calls are Investment rows whose note or class says so. */
function actLabel(t){
  if(t.disc3) return DISC_LABEL;
  if(t.activity==='Dividend') return t.classification==='General'?'Distribution':(t.classification||'Distribution');   /* §9: never show the word "Dividend" */
  if(t.activity==='Investment' && /cap(ital)?\s*call/i.test((t.note||'')+' '+(t.class_name||''))) return 'Capital Call';
  return actName(t.activity);
}
const actPill = t => { const l=actLabel(t); const c=l==='Preferred Return'||l==='Distribution'?'good':l==='Investment'||l==='Capital Call'?'acc':l==='Adjustment'||l===DISC_LABEL?'brass':''; return `<span class="pill ${c}">${esc(l)}</span>`; };
const isDist = t => t.activity==='Dividend';
const actName = a => a==='Dividend'?'Distribution':a==='Capital Balance Adjustment'?'Adjustment':a;   /* §9: the ledger stores Ledgerly's name; the portal shows "Distribution" */
/* Class D discount (item 3, Lena 2026-12-12; PLAN_MONDAY.md): Ledgerly books a Class D holding's 3% discount as a credit
   (Capital Balance Adjustment) of 3/97 of the money wired: $485,000 wired + $15,000 credit = $500,000. Such a credit is
   shown as "Class D discount (3%)" instead of "Adjustment": the holding's class is a Class D, and its credits together are
   3/97 of its Investment rows (within $1, or 1% on a small holding), or the credit is 3/97 of one of them (to the cent). Other credits, and holdings
   with none, stay as they are until Alex's list (D3.2). Nothing is written: the label follows the rows, so an import or a
   correction keeps it right. The math is unchanged (D3.1: Contributed stays the money wired). The Full ledger report keeps
   Ledgerly's own name.
   Ledgerly's own label first (2026-12-14, Lena: "New column"; Alex: the list comes from Ledgerly): a Class D credit whose
   external_label names 3% ("3% Bonus", "Class D 3% Discount" ...) is the discount, whatever its amount (discTag). The 3/97
   rule stays as the fallback for a credit with no such label; the team's investor page marks that one "unconfirmed" once the
   database has the column. Before the column exists nothing changes.
   The team's own word (2026-12-14, Lena: "All three fix"): discount_mark 'yes' / 'no' on a credit wins over both. The
   team's investor page has a "Class D discount" panel (discountPanel / discountDialog below): mark a credit, give the
   discount (a new credit of 3/97 of the money wired), remove it (the opposite entry; the first one stays). Give and
   remove write new ledger rows, so they wait for the cutover date (the database refuses them before it). */
const DISC_LABEL='Class D discount (3%)';
const isClassD=name=>/\bclass d\b/i.test(String(name||''));
function markDiscounts(rows,clsOf=t=>t.class_name){   /* rows: whole holdings' entries; sets disc3 on the credits that are the discount */
  const H=new Map(); for(const t of rows){ if(!H.has(t.position_id)) H.set(t.position_id,[]); H.get(t.position_id).push(t); }
  for(const ts of H.values()){ if(!isClassD(clsOf(ts[0]))) continue;
    const pays=ts.filter(t=>t.activity==='Investment').map(t=>Number(t.amount)||0), credits=ts.filter(t=>t.activity==='Capital Balance Adjustment'&&Number(t.amount)>0);
    if(!credits.length) continue;
    for(const t of credits){ if(t.discount_mark==='no'){ t.discNo=true; continue; }   /* the team's word first (2026-12-14, "All three fix") */
      if(t.discount_mark==='yes'){ t.disc3=true; t.discTag=true; t.discTeam=true; continue; }
      if(/(^|[^\d.])3(\.0+)?\s*%/.test(String(t.external_label||''))){ t.disc3=true; t.discTag=true; } }   /* then Ledgerly's label */
    const open=credits.filter(t=>!t.discNo), due=sum(pays,x=>x)*3/97, whole=due>0&&Math.abs(sum(open,t=>t.amount)-due)<=Math.min(1,due/100);
    for(const t of open) if(!t.disc3&&(whole||pays.some(x=>x>0&&Math.abs(Number(t.amount)-Math.round(x*300/97)/100)<0.011))) t.disc3=true; }
  return rows; }

/* Split a total into cents across weights; leftover pennies go to the largest remainders so rows add up exactly. */
function splitCents(total, weights){
  const T=weights.reduce((a,b)=>a+b,0); if(!(T>0)) return null;
  const cents=Math.round(total*100); const raw=weights.map(w=>cents*w/T); const fl=raw.map(Math.floor);
  let rem=cents-fl.reduce((a,b)=>a+b,0);
  const order=raw.map((r,i)=>[r-fl[i],i]).sort((a,b)=>b[0]-a[0]);
  for(let k=0;k<rem;k++) fl[order[k%order.length][1]]++;
  return fl.map(c=>c/100);
}

/* rows of a ledger array grouped by position, built once per array (rebuilt if the array grew) */
const TXMAP=new WeakMap();
function txByPos(txns){ let e=TXMAP.get(txns); if(!e||e.len!==txns.length){ const m=new Map(); for(const t of txns){ let a=m.get(t.position_id); if(!a){ a=[]; m.set(t.position_id,a); } a.push(t); } e={len:txns.length,m}; TXMAP.set(txns,e); } return e.m; }

/* Same arithmetic as the position_balances view in supabase/schema.sql, used by demo mode. */
function balancesFrom(positions, txns, entities, classes, totals){   /* totals: class id -> units of every holder of the class (the live class total). Without it the row keeps the ownership % it came with */
  const E=by(entities,'id'), C=by(classes,'id'); const cutoff=new Date(); cutoff.setDate(cutoff.getDate()-365); const c12=cutoff.toISOString().slice(0,10); const M=txByPos(txns);
  return positions.map(p=>{
    const ts=M.get(p.id)||[]; const cap=ts.filter(t=>t.activity!=='Dividend');
    const amt=f=>sum(ts.filter(f),t=>t.amount), unitsOf=f=>sum(ts.filter(f),t=>t.units);
    const contributed=amt(t=>['Investment','Transfer In','Conversion To'].includes(t.activity))-amt(t=>['Transfer Out','Conversion From'].includes(t.activity));   /* conversion entries carry dollars since wave C (2026-12-10) */
    const distributed=amt(isDist), distributed_t12m=amt(t=>isDist(t)&&t.date_of_record>c12);
    const capital_balance=contributed+amt(t=>t.activity==='Capital Balance Adjustment')-amt(t=>isDist(t)&&t.classification==='Return of Capital');
    const units=unitsOf(t=>['Investment','Transfer In','Conversion To'].includes(t.activity))-unitsOf(t=>['Transfer Out','Conversion From'].includes(t.activity));
    const cls=C[p.share_class_id], ent=E[p.entity_id]; const ledger=cap.length>0;
    const u=ledger?units:p.units;
    const inv=ts.filter(t=>t.activity==='Investment').map(t=>t.date_of_record).sort()[0];
    const last=ts.filter(isDist).map(t=>t.date_of_record).sort().pop();
    return {position_id:p.id,investor_id:p.investor_id,investment_id:p.investment_id,entity_id:p.entity_id,share_class_id:p.share_class_id,
      entity_name:ent?.name||p.entity_name||null,class_name:cls?.name||p.share_class||null,is_1031:!!cls?.is_1031,n_txns:ts.length,committed:p.committed,
      contributed:ledger?contributed:Number(p.contributed||0),distributed,distributed_t12m,capital_balance:ledger?capital_balance:Number(p.contributed||0),units:u,
      ownership_pct:(totals&&totals[p.share_class_id]>0&&ledger)?Math.round(u/totals[p.share_class_id]*1e6)/1e4:p.ownership_pct,invested_on:inv||p.invested_on||null,last_distribution_on:last||null};
  });
}

/* ---------- demo data (example figures, nobody's actuals) ----------
   The demo is this site's company: its people, its deals, its posts. One deal (i1) is shared with the other company and holds one
   investor of that company (u5), so the wall between the two can be seen and tested. */
function demoSeed(){
  const B=SIDE==='NWC', SN=SITE.shortName||FIRM, FUND=`${SN} Multifamily Fund`, FUND_ABBR=FUND.split(' ').map(w=>w[0]).join(''), DOM=IR_EMAIL.split('@')[1]||'example.com';
  const inv = [
    {id:'i1',name:'Willow Creek',kind:'property',market:'Tucson, AZ',units:318,status:'Active',acquired_on:'2024-03-15',description:'Value-add renovation program in progress; 55% of interiors complete.',sort_order:1},
    {id:'i2',name:'Maple Court',kind:'property',market:'Raleigh, NC',units:244,status:'Active',acquired_on:'2023-08-01',description:'Lease-up and expense normalization following renovation.',sort_order:2},
    {id:'i3',name:'Courts of Oak Hollow',kind:'property',market:'Plano, TX',units:296,status:'Active',acquired_on:'2022-11-10',description:'Stabilized Class B asset in a growing suburban corridor.',sort_order:3},
    {id:'f1',name:FUND,kind:'fund',market:'Sunbelt',units:null,status:'Active',acquired_on:'2023-01-20',description:'Diversified fund across three Sunbelt assets.',sort_order:4,fund_entity_id:'e6'},
  ];
  for(const i of inv){ i.host=SIDE; i.shared=i.id==='i1'; }
  const me = {id:'u1',auth_user_id:'demo-u1',email:'jonathan@reyes-family.example',full_name:'Jonathan Reyes',entity_name:'Reyes Family Trust',role:'investor',sponsor:SIDE,phone:'(310) 555-0142',address_line1:'1200 Ocean Ave',address_line2:'Suite 4',city:'Santa Monica',state:'CA',postal_code:'90401',country:'US',external_contact_id:'100001'};
  const admin = {id:'u0',auth_user_id:'demo-u0',email:B?'morgan@northwind-capital.example':'owner@'+DOM,full_name:B?'Morgan Hale':'Alex Morgan',entity_name:FIRM,role:'owner',sponsor:SIDE,is_top_owner:false,password_set_at:'2026-11-01T09:00:00Z'};   /* an owner of this site's company; a top owner (both companies) has is_top_owner and no company */
  const others = [
    {id:'u2',auth_user_id:'demo-u2',email:'m.okafor@example.com',full_name:'Maya Okafor',entity_name:'Okafor Holdings LLC',role:'investor',sponsor:SIDE,external_contact_id:'100002'},
    {id:'u3',email:'dcohen@example.com',full_name:'David Cohen',entity_name:'Cohen Family IRA',role:'investor',sponsor:SIDE,external_contact_id:'100003'},
    {id:'u4',email:null,full_name:'Priya Natarajan',entity_name:'Natarajan Living Trust',role:'investor',sponsor:SIDE,external_contact_id:'100004'},
    {id:'u5',email:'hana.suzuki@example.com',full_name:'Hana Suzuki',entity_name:'Suzuki Family Trust',role:'investor',sponsor:OTHER_SIDE,alias_no:7,external_contact_id:'100005'},   /* the other company's investor in the shared deal */
  ];
  const entities = [
    {id:'e1',investor_id:'u1',name:'Reyes Family Trust',legal_type:'Trust',external_account_id:'5001',city:'Santa Monica',state:'CA'},
    {id:'e2',investor_id:'u1',name:'Jonathan Reyes IRA',legal_type:'IRA',external_account_id:'5002'},
    {id:'e7',investor_id:'u1',name:'Reyes Capital LLC',legal_type:'LLC',external_account_id:'5007'},
    {id:'e3',investor_id:'u2',name:'Okafor Holdings LLC',legal_type:'LLC',external_account_id:'5003'},
    {id:'e4',investor_id:'u3',name:'Cohen Family IRA',legal_type:'IRA',external_account_id:'5004'},
    {id:'e5',investor_id:'u4',name:'Natarajan Living Trust',legal_type:'Trust',external_account_id:'5005'},
    {id:'e6',investor_id:'u0',name:FUND+' LLC',legal_type:'Fund',external_account_id:'5006'},
    {id:'e8',investor_id:'u5',name:'Suzuki Family Trust',legal_type:'Trust',external_account_id:'5008'},
  ];
  const classes = [
    {id:'c1',investment_id:'i1',name:'Class B',is_1031:false,pref_rate:8,unit_price:5000,units_outstanding:2800},
    {id:'c2',investment_id:'i1',name:'Class D',is_1031:false,pref_rate:9,unit_price:5000,units_outstanding:1400},
    {id:'c3',investment_id:'i2',name:'Maple Court - Class B - 1031',is_1031:true,pref_rate:8,unit_price:1,units_outstanding:9200000},
    {id:'c4',investment_id:'i3',name:'Class B',is_1031:false,pref_rate:7,unit_price:5000,units_outstanding:3600},
    {id:'c5',investment_id:'f1',name:'Class A',is_1031:false,pref_rate:8,unit_price:1000,units_outstanding:9800},
  ];
  const positions = [
    {id:'p1',investor_id:'u1',investment_id:'i1',entity_id:'e1',share_class_id:'c1',committed:250000,contributed:0,external_account_number:'1001'},
    {id:'p7',investor_id:'u1',investment_id:'i1',entity_id:'e2',share_class_id:'c1',committed:50000,contributed:0,external_account_number:'1002'},
    {id:'p11',investor_id:'u1',investment_id:'i3',entity_id:'e7',share_class_id:'c4',committed:60000,contributed:0,external_account_number:'1004'},
    {id:'p2',investor_id:'u1',investment_id:'i2',entity_id:'e1',share_class_id:'c3',committed:150000,contributed:0,external_account_number:'1007'},
    {id:'p3',investor_id:'u1',investment_id:'i3',entity_id:'e1',share_class_id:'c4',committed:200000,contributed:0,external_account_number:'1003'},
    {id:'p4',investor_id:'u1',investment_id:'f1',entity_id:'e1',share_class_id:'c5',committed:330000,contributed:0,external_account_number:'1001'},
    {id:'p5',investor_id:'u2',investment_id:'i3',entity_id:'e3',share_class_id:'c4',committed:500000,contributed:0,external_account_number:'1011'},
    {id:'p6',investor_id:'u3',investment_id:'i1',entity_id:'e4',share_class_id:'c2',committed:100000,contributed:0,external_account_number:'1020'},
    {id:'p8',investor_id:'u4',investment_id:'i2',entity_id:'e5',share_class_id:'c3',committed:75000,contributed:0,external_account_number:'1031'},
    {id:'p9',investor_id:'u0',investment_id:'i1',entity_id:'e6',share_class_id:'c2',committed:200000,contributed:0,external_account_number:'1050'},
    {id:'p10',investor_id:'u0',investment_id:'i3',entity_id:'e6',share_class_id:'c4',committed:88000,contributed:0,external_account_number:'1051'},
    {id:'p12',investor_id:'u5',investment_id:'i1',entity_id:'e8',share_class_id:'c1',committed:150000,contributed:0,external_account_number:'1060'},
  ];
  const txns=[]; let k=0;
  const T=(pid,activity,date,amount,units=0,extra={})=>txns.push({id:'t'+(++k),position_id:pid,activity,classification:activity==='Dividend'?(extra.classification||'Preferred Return'):null,date_of_record:date,date_sent:extra.date_sent||date,units,amount,cost_basis:null,note:extra.note||null,counterparty:null,external_txn_id:'D'+k,source:'ledgerly'});
  const q=(pid,from,amt,n,cls='Preferred Return')=>{let [y,m]=from.split('-').map(Number);for(let i=0;i<n;i++){const d=`${y}-${String(m).padStart(2,'0')}-15`;T(pid,'Dividend',d,amt,0,{classification:cls,date_sent:`${y}-${String(m).padStart(2,'0')}-18`});m+=3;if(m>12){m-=12;y++}}};
  T('p1','Investment','2024-03-15',250000,50); T('p1','Capital Balance Adjustment','2024-03-15',7500,0,{note:'Class B 3% adjustment'});
  T('p7','Investment','2024-03-15',50000,10); T('p11','Investment','2024-06-01',60000,12);
  T('p2','Investment','2023-08-01',150000,150000,{note:'1031 exchange'});
  T('p3','Investment','2022-11-10',200000,40);
  T('p4','Investment','2023-01-20',225000,225); T('p4','Investment','2025-02-01',75000,75,{note:'Capital call 2025'});
  T('p5','Investment','2022-11-10',500000,100); T('p6','Investment','2024-03-15',100000,20); T('p8','Investment','2023-08-01',75000,75000);
  T('p9','Investment','2024-03-15',200000,40); T('p10','Investment','2023-01-25',88000,18); q('p9','2025-04',2000,6); q('p10','2023-04',880,14);
  q('p3','2023-04',3250,14); q('p2','2024-07',1875,9); q('p4','2023-07',4200,13); q('p1','2025-04',2600,6); q('p7','2025-04',520,6); q('p5','2023-04',8125,14); q('p6','2025-04',1040,6); q('p8','2024-07',900,9);
  T('p3','Dividend','2025-06-30',38000,0,{classification:'Refinance',note:'Supplemental loan proceeds'}); T('p5','Dividend','2025-06-30',95000,0,{classification:'Refinance'});
  T('p3','Dividend','2026-09-30',1200,0,{classification:'General',note:'Additional distribution'});
  T('p12','Investment','2024-03-15',150000,30); q('p12','2025-04',1560,6);   /* added last, so the ids of the entries above stay as they were */
  const metrics=[
    {id:'m1',investment_id:'i1',period:'Q2 2026',period_end:'2026-06-30',noi:1840000,occupancy_pct:92.1},{id:'m2',investment_id:'i1',period:'Q3 2026',period_end:'2026-09-30',noi:1915000,occupancy_pct:93.4},
    {id:'m3',investment_id:'i2',period:'Q3 2026',period_end:'2026-09-30',noi:1210000,occupancy_pct:94.0},{id:'m4',investment_id:'i3',period:'Q3 2026',period_end:'2026-09-30',noi:2460000,occupancy_pct:95.2},
  ];
  const docs=[]; let dk=0;
  const D=(o)=>docs.push({id:'doc'+(++dk),storage_path:'demo/'+(dk)+'.pdf',published_on:/^\d{4}-\d{2}$/.test(o.period||'')?o.period+'-20':todayISO(),...o});
  for(const i of ['i1','i2','i3','f1']) for(const p of ['2026-07','2026-08','2026-09']) D({title:`${inv.find(x=>x.id===i).name} — Monthly Report ${fmt.month(p+'-01')}`,category:'Other',period:p,investment_id:i});
  for(const i of ['i1','i2','i3']){ D({title:`${inv.find(x=>x.id===i).name} — Rent Roll Q3 2026`,category:'Other',period:'Q3 2026',investment_id:i}); D({title:`${inv.find(x=>x.id===i).name} — T-12 Q3 2026`,category:'Other',period:'Q3 2026',investment_id:i}); }
  for(const [i,n] of [['i1','Willow Creek'],['i2','Maple Court'],['i3','Courts of Oak Hollow'],['f1',FUND_ABBR]]) D({title:`2025 Schedule K-1 — ${n} — Reyes Family Trust`,category:'Tax Document',period:'2025',investment_id:i,entity_id:'e1',published_on:'2026-03-28'});
  D({title:'2025 Schedule K-1 — Willow Creek — Jonathan Reyes IRA',category:'Tax Document',period:'2025',investment_id:'i1',entity_id:'e2',published_on:'2026-03-28'});
  D({title:'Courts of Oak Hollow — Executed PPM — Reyes Capital LLC',category:'Subscription',period:'2024',investment_id:'i3',entity_id:'e7',published_on:'2024-06-01'});
  D({title:'Courts of Oak Hollow — 2024 K-1 — needs owner (REYES JONATHAN)',category:'Tax Document',period:'2024',investment_id:'i3',investor_id:'u1',hidden:true,review_note:'Needs account: Reyes Family Trust · Reyes Capital LLC · Jonathan Reyes',source_file:'Investors - Courts of Oak Hollow/Tax Documents/2024/NWV Oak Hollow Investor LLC - 2024 K-1 Pr 12 REYES, JONATHAN.PDF  [Pr 12]',published_on:'2026-11-13'});
  D({title:'Reyes Family Trust — Subscription Agreement (Willow Creek)',category:'Subscription',period:'2024',investment_id:'i1',investor_id:'u1',published_on:'2024-03-12'});
  D({title:'Reyes Family Trust — Q3 2026 Account Statement',category:'Other',period:'Q3 2026',investor_id:'u1',published_on:'2026-10-10'});
  D({title:'Maple Court — Executed PPM — needs owner (P_Natarajan_Family_PPM)',category:'Subscription',investment_id:'i2',sponsor:SIDE,hidden:true,review_note:'Best guesses: Priya Natarajan (60) | Natarajan Living Trust (40)',source_file:'Maple Court/P_Natarajan_Family_PPM.pdf',published_on:'2026-11-06'});
  D({title:'Willow Creek — PPM correction — needs owner (correction hp)',category:'Subscription',investment_id:'i1',sponsor:SIDE,hidden:true,review_note:'No holder of this deal matches the filename',source_file:'Willow Creek/PPM Correction.zip/correction hp.pdf',published_on:'2026-11-06'});
  D({title:FUND+' — Capital Call Notice Feb 2025',category:'Capital Call',period:'2025-02',investment_id:'f1',published_on:'2025-01-15'});
  D({title:FIRM+' — Annual Investor Letter 2025',category:'Other',period:'2025',sponsor:SIDE,published_on:'2026-01-30'});
  D({title:'2025 Schedule K-1 — Willow Creek — Suzuki Family Trust',category:'Tax Document',period:'2025',investment_id:'i1',entity_id:'e8',published_on:'2026-03-28'});   /* the other company's: added last, ids above unchanged */
  const updates=[
    {id:'up1',investment_id:'i1',posted_on:'2026-10-06',title:'Renovation update: 55% of interiors complete',body:'Renovated units are leasing at a $175 premium over classic units, ahead of the $150 underwritten. Occupancy held at 93.4% through the turn schedule. Clubhouse and pool deck scope completes in November.'},
    {id:'up2',investment_id:'i2',posted_on:'2026-09-18',title:'Operating distribution resumed',body:'With occupancy stabilized at 94% and payroll normalized, the asset resumed quarterly operating distributions with the September payment.'},
    {id:'up3',investment_id:null,posted_on:'2026-09-02',document_ids:docs.filter(d=>/Annual Investor Letter/.test(d.title)&&!d.investment_id).map(d=>d.id),title:'Q3 reporting package posted',body:'Monthly reports for September plus Q3 rent rolls and T-12s are now in Documents for every asset. 2025 K-1s were delivered in March.'},
  ];
  const offerings=[
    {id:'o1',name:SN+' Fund I',market:'Sunbelt growth markets',summary:'Diversified value-add multifamily fund targeting markets with strong job and population growth.',target_raise:50000000,min_investment:250000,target_irr:17,target_coc:6.5,hold_years:5,status:'Coming Soon',closes_on:null,pref_return:8,equity_multiple:2.0,strategy:'Value-add'},
    {id:'o2',name:'Riverbend Apartments',market:'Greenville, SC',summary:'Single-asset co-investment alongside the fund; a garden-style community with a light value-add plan.',target_raise:9000000,min_investment:100000,target_irr:15,target_coc:7,hold_years:5,status:'Open',closes_on:'2026-12-15',pref_return:7,equity_multiple:1.8,strategy:'Light value-add',deck_path:'demo/om.pdf'},
  ];
  const settings={welcome_title:`Welcome to the ${FIRM} investor portal`,welcome_message:'Here you can see your contributions and distributions for each investment, and download your statements and tax documents. If you have any questions, our investor relations team is happy to help.',welcome_signoff:B?'Morgan Hale, CEO':`The ${FIRM} team`,ir_name:B?'Jordan Lee':(SITE.irName||'Investor Relations'),ir_title:'Investor Relations',ir_email:IR_EMAIL,ir_phone:'(555) 010-0100',registration_open:'true',mfa_required_roles:'',mfa_offer_roles:'',registration_blurb:FIRM+' offerings are available to accredited investors. Tell us a little about yourself and investor relations will be in touch.'};
  const ccDoc=docs.find(d=>d.category==='Capital Call')?.id||null, ccTxn=txns.find(t=>t.note==='Capital call 2025');
  const calls=[{id:'cc1',investment_id:'f1',title:'Capital call 2 — February 2025',call_date:'2025-01-15',due_date:'2025-02-01',note:'Second acquisition closing.',document_id:ccDoc,created_at:'2025-01-15T00:00:00Z'},
    {id:'cc2',investment_id:'f1',title:'Capital call 3 — Q4 2026',call_date:(()=>{const d=new Date(); d.setDate(d.getDate()-14); return new Date(d.getTime()-d.getTimezoneOffset()*60000).toISOString().slice(0,10);})(),due_date:(()=>{const d=new Date(); d.setDate(d.getDate()+26); return new Date(d.getTime()-d.getTimezoneOffset()*60000).toISOString().slice(0,10);})(),note:'Final call for the fund\'s third acquisition. Wire instructions are in the notice.',document_id:ccDoc,created_at:'2026-10-20T00:00:00Z'}];
  const callItems=[{id:'ci1',call_id:'cc1',position_id:'p4',amount_due:75000,paid_on:'2025-02-01',paid_txn_id:ccTxn?ccTxn.id:null,status:'received',responded_at:'2025-01-20T15:00:00Z',received_on:'2025-02-01',received_amount:75000,note:null},{id:'ci2',call_id:'cc2',position_id:'p4',amount_due:30000,paid_on:null,paid_txn_id:null,status:'awaiting',responded_at:null,received_on:null,received_amount:0,note:null}];
  const receipts=ccTxn?[{id:'rc1',item_id:'ci1',txn_id:ccTxn.id,position_id:'p4',amount:75000,units:Number(ccTxn.units)||0,received_on:'2025-02-01',received_by:'u0',note:null,created_at:'2025-02-01T00:00:00Z'}]:[];
  const registrations=[{id:'r1',full_name:'Sam Whitfield',email:'sam.whitfield@example.com',phone:'(214) 555-0188',entity_name:'',accredited:'yes',amount:100000,heard_from:'Podcast',message:'Interested in the next multifamily offering.',status:'New',admin_note:null,created_at:'2026-11-05T16:20:00Z'},{id:'r2',full_name:'Dana Liu',email:'dana.liu@example.com',phone:'',entity_name:'Liu Family Trust',accredited:'unsure',amount:null,heard_from:'Referral — J. Reyes',message:'',status:'Contacted',admin_note:'Call booked 11/10',created_at:'2026-11-01T13:05:00Z'}];
  const opens=[{id:'o1',document_id:docs[0]?.id,profile_id:'u1',viewed_as:null,opened_at:'2026-11-02T15:12:00Z'},{id:'o2',document_id:docs[0]?.id,profile_id:'u1',viewed_as:null,opened_at:'2026-11-04T09:40:00Z'},{id:'o3',document_id:docs[1]?.id,profile_id:'u2',viewed_as:null,opened_at:'2026-11-05T18:03:00Z'},{id:'o4',document_id:docs[0]?.id,profile_id:'u0',viewed_as:'u3',opened_at:'2026-11-05T19:30:00Z'}].filter(o=>o.document_id);
  for(const x of [...updates,...offerings,...registrations]) x.sponsor=SIDE;   /* posts, offerings and sign-up requests belong to one company */
  updates.push({id:'up4',investment_id:'i1',posted_on:'2026-10-01',title:`A note from ${OTHER_SIDE} to its own investors`,body:'Posted by the other company for its own investors in the shared deal. This site never shows it.',sponsor:OTHER_SIDE});
  me.password_set_at='2026-11-01T09:00:00Z';   /* demo: the investor and the owner finished "Set up your account"; password demo-pass-1234, answers 'demo' */
  const creds={u1:{password:'Demo-pass-1234',q:[1,2,3],a:['demo','demo','demo']},u0:{password:'Demo-pass-1234',q:[1,4,7],a:['demo','demo','demo']}};   /* = DEMO_PASSWORD (declared later in the file) */
  const views={NWC:'masked',Kestrel:'masked'};   /* what each team sees of the other company's holders: one row per company (wave B; Lena 2026-12-10: numbered rows for both) */
  return {inv,me,admin,others,entities,classes,positions,txns,metrics,docs,updates,offerings,settings,views,calls,callItems,receipts,opens,registrations,creds,recoveryFails:{},interest:[],access:[{entity_id:'e3',profile_id:'u3'}],notes:[{id:'n1',investor_id:'u1',body:'Side letter: 4% discount on Class B (Willow Creek), signed 2024-03-12.',created_at:'2024-03-12T10:00:00Z',created_by:'u0'}]};
}

/* which documents an investor may see — mirrors the "visible docs" RLS policy. A bank form (wave D) only for the investor
   it is addressed to, or for their own account: never through an account that is only shared with them (ownIds = the
   investor's own accounts) */
function visibleDocs(docs, uid, heldInv, entityIds, ownIds){
  return docs.filter(d=>!d.hidden).filter(d=>d.category!=='Bank Form'||d.investor_id===uid||(!!d.entity_id&&!!ownIds&&ownIds.has(d.entity_id)))
    .filter(d=>d.investor_id===uid||(d.entity_id&&entityIds.has(d.entity_id))||(!d.investor_id&&!d.entity_id&&(!d.investment_id||heldInv.has(d.investment_id))));
}
/* Wave D (2026-12-10): forms to sign, bank forms and investors' requests. Words shared by the demo and the live data layer */
const FORM_KINDS=[['ppm_subscription','PPM / Subscription'],['bank_form','Bank form'],['other','Other']];
const FORM_KIND=Object.fromEntries(FORM_KINDS);
const SLOT_LABEL={not_yet:'Not yet',opened:'Opened',returned:'Returned',marked_returned:'Marked returned'};
const PDF_MAX=10485760;   /* 10 MB, as the database and the bank-forms bucket allow */
/* a PDF of 10 MB at most, checked before any upload: the database checks the stored file once more */
function pdfCheck(file){ if(!file||!file.name) throw new Error('Choose a PDF file.'); const t=file.type||(/\.pdf$/i.test(file.name)?'application/pdf':'');
  if(t!=='application/pdf') throw new Error('Only PDF files are accepted.'); if(Number(file.size)>PDF_MAX) throw new Error('The file is larger than 10 MB.'); return t; }
const safeName=n=>String(n||'file.pdf').replace(/[^\w.\-]+/g,'_').slice(-120);

/* Change a holding (wave C): small helpers shared by the demo's copy of the database functions */
const hcMoney=x=>(Number(x)<0?'-':'')+'$'+Math.abs(Number(x)||0).toLocaleString('en-US',{minimumFractionDigits:2,maximumFractionDigits:2});   /* as hc_money(): $1,234.50 */
const hcKey=o=>JSON.stringify(Object.keys(o).filter(k=>o[k]!=null).sort().map(k=>[k,o[k]]));   /* a row as text, so two readings compare equal (an empty field = no field) */
/* the rows a change left must still be as it left them; rows it removed still gone; nothing new on a holding it made (hc_changed_since) */
function hcChangedSince(rb,ra,now){ const n={}, newpos=new Set((ra.positions||[]).filter(r=>!(rb.positions||[]).some(q=>q.id===r.id)).map(r=>r.id));
  for(const [k,w] of [['positions','holding'],['transactions','entry'],['capital_call_items','capital-call line'],['capital_call_receipts','receipt']]){
    const RA=ra[k]||[], RB=rb[k]||[], NW=now[k]||[], nwKeys=new Set(NW.map(hcKey)), nwIds=new Set(NW.map(r=>r.id)), raIds=new Set(RA.map(r=>r.id));
    const c=RA.filter(r=>!nwKeys.has(hcKey(r))).length+RB.filter(r=>!raIds.has(r.id)&&nwIds.has(r.id)).length+(k==='positions'?0:NW.filter(r=>newpos.has(r.position_id)&&!raIds.has(r.id)).length);
    if(c) n[w]=c; }
  const out=Object.keys(n).sort().map(w=>`${n[w]} ${n[w]===1?w:w==='entry'?'entries':w+'s'}`); return out.length?out.join(', '):null; }

/* ---------- data layer ---------- */
class DemoAPI {
  constructor(){ this.s=demoSeed(); this.asAdmin=false;
    /* A class total is the live sum of its holders' units, as in the database (class_units()). The demo's classes also stand for
       holders that are not in the demo data: that part is fixed here once, and nothing writes a stored total any more. */
    const b0=balancesFrom(this.s.positions,this.s.txns,this.s.entities,this.s.classes);
    for(const c of this.s.classes){ c.units_other=Math.max(0,Math.round(((Number(c.units_outstanding)||0)-sum(b0.filter(b=>b.share_class_id===c.id),b=>b.units))*1e4)/1e4); delete c.units_outstanding; }
    this.s.changes=[]; this.s.cutover='2026-12-01';   /* Change a holding (wave C): its history, and the cutover date that opens saving (the demo has one) */
    /* Wave D (2026-12-10): forms, their slots (one per recipient), investors' requests, and the emails (counted, never sent) */
    const ago=n=>new Date(Date.now()-n*86400e3).toISOString(), due=(()=>{ const d=new Date(); d.setDate(d.getDate()+21); return new Date(d.getTime()-d.getTimezoneOffset()*60000).toISOString().slice(0,10); })();
    const slot=(id,inv,o)=>({id,request_id:'fq1',investor_id:inv,status:'not_yet',opened_at:null,returned_at:null,marked_by:null,marked_at:null,mark_note:null,emailed_at:null,reminders:0,last_reminded_at:null,document_id:null,...o});
    this.s.forms=[{id:'fq1',sponsor:SIDE,title:`${this.s.inv.find(i=>i.id==='i1').name} — updated subscription agreement`,kind:'ppm_subscription',message:'Please sign page 4 and upload the whole document.',due_on:due,docusign_url:null,blank_path:'forms/fq1/demo.pdf',audience:'deal',investment_id:'i1',share_class_id:null,created_by:'u0',created_at:ago(5),closed_at:null,closed_by:null}];
    this.s.slots=[slot('fs1','u1',{status:'opened',opened_at:ago(3),emailed_at:ago(5)}),slot('fs2','u3',{})];   /* the deal's holders of this company: Jonathan Reyes (login) and David Cohen (no login) */
    this.s.creqs=[{id:'cr1',investor_id:'u1',sponsor:SIDE,body:'Please update my mailing address to 1200 Ocean Ave, Suite 5, Santa Monica, CA 90401.',created_at:ago(1),emailed_at:ago(1),status:'open',done_by:null,done_at:null}];
    this.s.mail={n:0,log:[]}; }
  _totals(){ const T={}; for(const b of balancesFrom(this.s.positions,this.s.txns,this.s.entities,this.s.classes)) if(b.share_class_id) T[b.share_class_id]=(T[b.share_class_id]||0)+(Number(b.units)||0);
    for(const c of this.s.classes) T[c.id]=Math.round(((T[c.id]||0)+(Number(c.units_other)||0))*1e4)/1e4; return T; }
  people(){ return [this.s.me,...this.s.others]; }
  async session(){ return {user:this.asAdmin?this.s.admin:this.s.me}; }
  async checkSession(){ return true; }   /* demo: no server that could end a session */
  /* email + password (2026-11-29). Demo: the investor and the owner sign in with DEMO_PASSWORD; other demo people have no login. */
  /* one email, both portals (2026-12-14): an investor record of each company may hold the same email; each site means its own */
  _person(email){ const e=String(email||'').trim().toLowerCase(); const hits=[this.s.admin,...this.people()].filter(u=>(u.email||'').toLowerCase()===e); return hits.find(u=>u.sponsor===SIDE)||hits[0]||null; }
  _mayPair(a,b){ const inv=x=>!!x&&x.role==='investor'&&!x.is_top_owner&&!x.is_contact&&['NWC','Kestrel'].includes(x.sponsor); return inv(a)&&inv(b)&&a.sponsor!==b.sponsor; }
  async signIn(email,password){ const u=this._person(email); const c=u&&this.s.creds[u.id];
    if(!u||!c||c.password!==password) throw new Error('That email and password do not match. Forgot your password? Use the link below.');
    this.asAdmin=isStaff(u.role); return {ok:true}; }
  async signOut(){}
  async profile(){ return this.asAdmin?this.s.admin:this.s.me; }
  async updateProfile(id,p){ const me=S.user, u=[this.s.admin,...this.people()].find(x=>x.id===id); if(!u) throw new Error('Record not found.');
    if(me&&isStaff(me.role)&&me.id!==id&&!isTop(me)){   /* the team changes someone else's record: the database's rules (profiles_role_guard) */
      if(me.role==='viewer') throw new Error('View-only accounts cannot make changes.');
      if(isTop(u)) throw new Error('Only a top owner can make or change a top owner.');
      if(isStaff(u.role)&&me.role!=='owner') throw new Error("Only an owner can change a team member's record."); }
    Object.assign(u,p); return u; }
  async setupLink(email){ return {ok:true}; }   /* demo: nothing is emailed */
  async sendLink(profile_id){ const u=[this.s.admin,...this.people()].find(x=>x.id===profile_id); if(!u) throw new Error('Record not found.'); if(!u.email) throw new Error('That record has no email.'); u.password_set_at=null; delete this.s.creds[u.id]; return {ok:true,sent:true}; }
  _normAnswer(a){ return String(a||'').toLowerCase().replace(/[^a-z0-9 ]+/g,' ').replace(/\s+/g,' ').trim(); }
  async setCredentials({password,questions,answers,current}){ const u=this.asAdmin?this.s.admin:this.s.me; const c=this.s.creds[u.id];
    if(c&&u.password_set_at){ if(!current||current!==c.password) throw new Error('Your current password is not right.'); }
    if(!PASSWORD_RULE.test(password||'')) throw new Error(PASSWORD_RULE.text);
    const q=(questions||[]).map(Number), a=(answers||[]).map(x=>this._normAnswer(x)); if(q.length!==3||new Set(q).size!==3||a.some(x=>x.length<2)) throw new Error('Choose three different questions and answer each one.');
    this.s.creds[u.id]={password,q,a}; u.password_set_at=new Date().toISOString(); return {ok:true}; }
  _lock(email){ const k=String(email||'').toLowerCase(); return this.s.recoveryFails[k]||(this.s.recoveryFails[k]={n:0,until:0}); }
  async recoveryQuestions(email){ const u=this._person(email); const c=u&&this.s.creds[u.id]; if(c) return {questions:c.q}; /* unknown or not set up: three steady numbers from the address, so nothing is revealed */ let h=0; for(const ch of String(email||'').toLowerCase()) h=(h*31+ch.charCodeAt(0))>>>0; const n=SECURITY_QUESTIONS.length; const a=h%n, b=(a+1+(h>>3)%(n-1))%n; let d=(b+1+(h>>7)%(n-2))%n; if(d===a) d=(d+1)%n; return {questions:[a+1,b+1,d+1]}; }
  async recover({email,answers,password}){ const L=this._lock(email); if(L.until>Date.now()) throw new Error('Too many attempts. Password recovery for this address is locked for an hour. You can also ask investor relations for a new setup link.');
    const u=this._person(email); const c=u&&this.s.creds[u.id]; const ok=!!c&&(answers||[]).length===3&&c.a.every((x,i)=>x===this._normAnswer(answers[i]));
    if(!ok){ L.n++; if(L.n>=5){ L.until=Date.now()+3600e3; L.n=0; } throw new Error('Those answers do not match what we have on file.'+(L.until>Date.now()?' Recovery is now locked for an hour.':'')); }
    if(!PASSWORD_RULE.test(password||'')) throw new Error(PASSWORD_RULE.text); c.password=password; L.n=0; L.until=0; return {ok:true}; }
  async recentSignins(){ const now=Date.now(); return [{signed_in_at:new Date(now-5*60e3).toISOString(),user_agent:'Mozilla/5.0 (Windows NT 10.0) Chrome/130',ip:'203.0.113.5'},{signed_in_at:new Date(now-2*86400e3).toISOString(),user_agent:'Mozilla/5.0 (iPhone; CPU iPhone OS 17_0) Safari/604.1',ip:'198.51.100.7'}]; }
  async investments(){ return this.s.inv.slice().sort((a,b)=>a.sort_order-b.sort_order||a.name.localeCompare(b.name)); }
  async classes(){ return this.s.classes; }
  sharedIds(uid){ return new Set(this.s.access.filter(a=>a.profile_id===uid).map(a=>a.entity_id)); }
  mine(uid){ const sh=this.sharedIds(uid); return this.s.positions.filter(p=>!uid||p.investor_id===uid||sh.has(p.entity_id)); }
  async entities(uid){ const sh=this.sharedIds(uid); return this.s.entities.filter(e=>!uid||e.investor_id===uid||sh.has(e.id)); }
  async balances(uid){ return balancesFrom(this.mine(uid),this.s.txns,this.s.entities,this.s.classes,this._totals()); }
  async transactions(uid){ const ids=new Set(this.mine(uid).map(p=>p.id)); return this.s.txns.filter(t=>ids.has(t.position_id)).sort((a,b)=>b.date_of_record.localeCompare(a.date_of_record)); }
  async fundHoldings(fund,uid){ const f=this.s.inv.find(i=>i.id===fund); if(!f||f.kind!=='fund'||!f.fund_entity_id) return []; const all=balancesFrom(this.s.positions,this.s.txns,this.s.entities,this.s.classes,this._totals());
    const total=sum(all.filter(b=>b.investment_id===fund),b=>b.capital_balance); const mine=sum(all.filter(b=>b.investment_id===fund&&(b.investor_id===uid||this.sharedIds(uid).has(b.entity_id))),b=>b.capital_balance);
    const m=new Map(); for(const b of all.filter(b=>b.entity_id===f.fund_entity_id)){ const i=this.s.inv.find(x=>x.id===b.investment_id); const h=m.get(i.id)||{investment_id:i.id,name:i.name,status:i.status,kind:i.kind,market:i.market,fund_contributed:0,fund_distributed:0,fund_capital:0,fund_units:0,fund_ownership_pct:null,fund_total_capital:total,my_fund_capital:mine}; h.fund_contributed+=b.contributed; h.fund_distributed+=b.distributed; h.fund_capital+=b.capital_balance; h.fund_units+=b.units||0; h.fund_ownership_pct=(h.fund_ownership_pct||0)+(b.ownership_pct||0); m.set(i.id,h); } return [...m.values()].sort((a,b)=>a.name.localeCompare(b.name)); }
  async transactionsAll(){ return this.s.txns.slice().sort((a,b)=>a.date_of_record.localeCompare(b.date_of_record)); }
  async transactionsForPositions(ids){ const s=new Set(ids); return this.s.txns.filter(t=>s.has(t.position_id)); }
  async registrationOpen(){ return this.s.settings.registration_open==='true'; }
  async registrationInfo(){ return {open:this.s.settings.registration_open==='true',blurb:this.s.settings.registration_blurb||''}; }
  async register(r){ if(this.s.settings.registration_open!=='true') throw new Error('Registration is closed.'); this.s.registrations.unshift({id:uid(),status:'New',admin_note:null,created_at:new Date().toISOString(),sponsor:SIDE,...r}); }
  async registrations(){ return this.s.registrations.slice(); }
  async updateRegistration(id,f){ Object.assign(this.s.registrations.find(r=>r.id===id),f); }
  async logOpen(document_id){ this.s.opens.push({id:uid(),document_id,profile_id:S.user.id,viewed_as:S.viewAs?S.viewAs.id:null,opened_at:new Date().toISOString()}); }
  async documentOpens(){ return this.s.opens.slice().sort((a,b)=>b.opened_at.localeCompare(a.opened_at)); }
  async capitalCalls(uid){ const mine=uid?new Set(this.mine(uid).map(p=>p.id)):null; return this.s.calls.map(c=>({...c,items:this.s.callItems.filter(i=>i.call_id===c.id&&(!mine||mine.has(i.position_id)))})).filter(c=>!mine||c.items.length).sort((a,b)=>b.due_date.localeCompare(a.due_date)); }
  /* ---- postings for a whole deal: the same rules and answers as the database functions post_deal_distribution, delete_distribution_batch
     and issue_capital_call. The host company's owner or admin posts; the split runs over every holder of the deal, both companies;
     the caller gets its own company's lines one by one and the other company's part as a count and a total. ---- */
  _hostAdmin(i,msg){ const u=S.user; if(!i) throw new Error('Deal not found.'); if(!(isTop(u)||(u&&canEditRole(u.role)&&u.sponsor===i.host))) throw new Error(msg); }
  _ownPos(){ const u=S.user; if(isTop(u)) return null; const P=new Set([this.s.admin,...this.people()].filter(x=>x.sponsor===u.sponsor).map(x=>x.id)); return new Set(this.s.positions.filter(x=>P.has(x.investor_id)).map(x=>x.id)); }
  _holders(deal,cid){ return balancesFrom(this.s.positions,this.s.txns,this.s.entities,this.s.classes,this._totals()).filter(b=>b.investment_id===deal&&(!cid||b.share_class_id===cid)).sort((a,b)=>String(a.position_id).localeCompare(String(b.position_id))); }
  _answer(rows){ const o=rows.filter(r=>r.own&&r.amount>0), t=rows.filter(r=>!r.own&&r.amount>0); return {lines:o.map(r=>({position_id:r.id,amount:r.amount})),own:{positions:o.length,amount:Math.round(sum(o,r=>r.amount)*100)/100},other:{positions:t.length,amount:Math.round(sum(t,r=>r.amount)*100)/100}}; }
  async _distribution(a,dry){ const i=this.s.inv.find(x=>x.id===a.deal); this._hostAdmin(i,'Only an owner or admin of the company that hosts this deal can post a distribution for the whole deal.');
    const total=Math.round(Number(a.total)*100)/100; if(!(total>0)) throw new Error('The total must be more than zero.');
    if(!KINDS.includes(a.kind)) throw new Error('Choose the type of distribution.'); if(!a.date_of_record) throw new Error('Give the date of record.');
    const cid=a.cls||null; if(cid&&!this.s.classes.some(c=>c.id===cid&&c.investment_id===i.id)) throw new Error('This share class is not part of the deal.');
    const hs=this._holders(i.id,cid); if(!hs.length) throw new Error('No positions there.');
    const amts=splitCents(total,hs.map(b=>Math.max(Number(cid?b.units:b.contributed)||0,0))); if(!amts) throw new Error(cid?'No units on these positions.':'No contributed capital on these positions.');
    const own=this._ownPos(); const rows=hs.map((b,k)=>({id:b.position_id,amount:amts[k],own:!own||own.has(b.position_id)})); let batch=null;
    if(!dry){ batch=uid(); const now=new Date().toISOString(); for(const r of rows) if(r.amount>0) this.s.txns.push({id:uid(),source:'portal',created_by:S.user?.id||null,created_at:now,batch_id:batch,position_id:r.id,activity:'Dividend',classification:a.kind,date_of_record:a.date_of_record,date_sent:a.date_sent||a.date_of_record,units:0,amount:r.amount,note:String(a.note||'').trim()||null}); }
    return {dry_run:!!dry,deal:i.id,class:cid,basis:cid?'units':'contributed',total,batch_id:batch,positions:rows.filter(r=>r.amount>0).length,zero:rows.filter(r=>!(r.amount>0)).length,...this._answer(rows)}; }
  async previewDistribution(a){ return this._distribution(a,true); }
  async postDistribution(a){ return this._distribution(a,false); }
  async deleteDistributionBatch(batch){ const rows=this.s.txns.filter(t=>batch&&t.batch_id===batch); if(!rows.length) throw new Error('Distribution not found.');
    const deal=(this.s.positions.find(x=>x.id===rows[0].position_id)||{}).investment_id; this._hostAdmin(this.s.inv.find(i=>i.id===deal),'Only an owner or admin of the company that hosts this deal can remove this distribution.');
    this.s.txns=this.s.txns.filter(t=>t.batch_id!==batch); return {deal,rows:rows.length,amount:Math.round(sum(rows,t=>t.amount)*100)/100}; }
  async _call(a,dry){ const i=this.s.inv.find(x=>x.id===a.investment_id); this._hostAdmin(i,'Only an owner or admin of the company that hosts this deal can issue a capital call.');
    if(!String(a.title||'').trim()) throw new Error('Give the capital call a title.'); if(!a.due_date) throw new Error('Give the due date.');
    if(!['pct_commit','pct_unfunded','per_position','total_units','total_capital'].includes(a.basis)) throw new Error('Choose how the amount per position is worked out.');
    const val=Number(a.value); if(!(val>0)) throw new Error('The value must be more than zero.');
    const cid=a.cls&&a.cls!=='all'?a.cls:null; if(cid&&!this.s.classes.some(c=>c.id===cid&&c.investment_id===i.id)) throw new Error('This share class is not part of the deal.');
    if(a.document_id&&!this.s.docs.some(x=>x.id===a.document_id&&x.investment_id===i.id)) throw new Error('The notice document is not a document of this deal.');
    let nc=null; if(a.new_class){ const name=String(a.class_name||'').trim(), price=Number(a.unit_price); if(!name) throw new Error('Give the new class a name.'); if(!(price>0)) throw new Error('The new class needs a unit price, so units can be worked out from each wire.');
      if(this.s.classes.some(c=>c.investment_id===i.id&&c.name.toLowerCase()===name.toLowerCase())) throw new Error('This deal already has a class with that name.'); nc={name,unit_price:price,pref_rate:a.pref_rate===''||a.pref_rate==null?null:Number(a.pref_rate)}; }
    const hs=this._holders(i.id,cid); if(!hs.length) throw new Error('No positions there.'); let amts;
    if(a.basis==='pct_commit') amts=hs.map(b=>Math.round((Number(b.committed)||0)*val)/100);
    else if(a.basis==='pct_unfunded') amts=hs.map(b=>Math.round(Math.max((Number(b.committed)||0)-(Number(b.contributed)||0),0)*val)/100);
    else if(a.basis==='per_position') amts=hs.map(()=>Math.round(val*100)/100);
    else amts=splitCents(Math.round(val*100)/100,hs.map(b=>Math.max(Number(a.basis==='total_units'?b.units:b.contributed)||0,0)))||hs.map(()=>0);
    const own=this._ownPos(); const rows=hs.map((b,k)=>({id:b.position_id,amount:amts[k],own:!own||own.has(b.position_id)})).filter(r=>r.amount>0);
    if(!rows.length) throw new Error('No position gets an amount with this basis. Check commitments first.'); let call_id=null, share_class_id=null;
    if(!dry){ if(nc){ share_class_id=uid(); this.s.classes.push({id:share_class_id,investment_id:i.id,is_1031:false,sort_order:this.s.classes.filter(c=>c.investment_id===i.id).length,...nc}); }
      call_id=uid(); this.s.calls.push({id:call_id,created_at:new Date().toISOString(),created_by:S.user?.id||null,investment_id:i.id,title:String(a.title).trim(),call_date:a.call_date||todayISO(),due_date:a.due_date,note:String(a.note||'').trim()||null,document_id:a.document_id||null,share_class_id});
      for(const r of rows) this.s.callItems.push({id:uid(),call_id,position_id:r.id,amount_due:r.amount,paid_on:null,paid_txn_id:null,status:'awaiting',responded_at:null,received_on:null,received_amount:0,note:null}); }
    return {dry_run:!!dry,deal:i.id,class:cid,basis:a.basis,value:val,call_id,share_class_id,new_class:nc?nc.name:null,positions:rows.length,total:Math.round(sum(rows,r=>r.amount)*100)/100,...this._answer(rows)}; }
  async previewCapitalCall(a){ return this._call(a,true); }
  async issueCapitalCall(a){ return this._call(a,false); }
  async callReceipts(){ return this.s.receipts; }
  async respondCall(item_id,status){ const it=this.s.callItems.find(i=>i.id===item_id); if(!it) throw new Error('Capital call item not found.'); if(['partial','received'].includes(it.status)) throw new Error('Funds have already been received for this call.'); const c=this.s.calls.find(x=>x.id===it.call_id); if(!this.asAdmin&&c.due_date<todayISO()) throw new Error('The due date has passed. Please contact investor relations.'); it.status=status; it.responded_at=new Date().toISOString(); it.responded_by=S.user?.id||null; return {status}; }
  async recordReceipt(item_id,{received_on,amount,note}){ const s=this.s; const it=s.callItems.find(i=>i.id===item_id); if(!it) throw new Error('Capital call item not found.'); if(it.status==='declined') throw new Error('This investor declined the call. Record their opt-in first.'); if(!(amount>0)) throw new Error('The amount must be more than zero.');
    const c=s.calls.find(x=>x.id===it.call_id); const p=s.positions.find(x=>x.id===it.position_id); let target=p;
    if(c.share_class_id&&c.share_class_id!==p.share_class_id){ target=s.positions.find(x=>x.investor_id===p.investor_id&&x.investment_id===p.investment_id&&x.share_class_id===c.share_class_id&&(x.entity_id||null)===(p.entity_id||null)); if(!target){ target={id:uid(),investor_id:p.investor_id,investment_id:p.investment_id,entity_id:p.entity_id,entity_name:p.entity_name,share_class_id:c.share_class_id,committed:0,contributed:0,invested_on:received_on}; s.positions.push(target); } }
    const cls=s.classes.find(x=>x.id===(c.share_class_id||p.share_class_id)); const u=cls&&Number(cls.unit_price)>0?Math.round(amount/Number(cls.unit_price)*10000)/10000:0;
    const t={id:uid(),source:'portal',created_by:S.user?.id||null,created_at:new Date().toISOString(),position_id:target.id,activity:'Investment',classification:null,date_of_record:received_on,date_sent:received_on,units:u,amount,note:'Capital call: '+c.title+(note?' — '+note:'')}; s.txns.push(t);
    s.receipts.push({id:uid(),item_id,txn_id:t.id,position_id:target.id,amount,units:u,received_on,received_by:S.user?.id||null,note:note||null,created_at:t.created_at});
    const total=Number(it.received_amount||0)+amount; const st=total>=Number(it.amount_due)-0.005?'received':'partial';
    Object.assign(it,{status:st,received_amount:total,received_on,received_by:S.user?.id||null,note:note||it.note||null,paid_on:st==='received'?received_on:it.paid_on,paid_txn_id:t.id});
    return {txn_id:t.id,position_id:target.id,units:u,status:st,received_amount:total,outstanding:Math.max(Number(it.amount_due)-total,0)}; }
  async undoReceipt(txn_id){ const s=this.s; const r=s.receipts.find(x=>x.txn_id===txn_id); if(!r) throw new Error('No capital-call receipt is tied to this entry.'); const it=s.callItems.find(i=>i.id===r.item_id); const pos=s.positions.find(x=>x.id===r.position_id); const cls=pos&&s.classes.find(x=>x.id===pos.share_class_id);
    s.receipts=s.receipts.filter(x=>x.id!==r.id); s.txns=s.txns.filter(t=>t.id!==txn_id);
    if(pos&&r.position_id!==it.position_id&&!s.txns.some(t=>t.position_id===pos.id)&&!Number(pos.contributed)) s.positions=s.positions.filter(x=>x.id!==pos.id);
    const left=s.receipts.filter(x=>x.item_id===it.id); const total=sum(left,x=>x.amount); const st=total<=0?'opted_in':total>=Number(it.amount_due)-0.005?'received':'partial'; const last=left[left.length-1];
    Object.assign(it,{status:st,received_amount:total,received_on:last?last.received_on:null,paid_on:st==='received'?last?.received_on:null,paid_txn_id:last?last.txn_id:null}); return {status:st,received_amount:total}; }
  async deleteCapitalCall(id){ this.s.calls=this.s.calls.filter(c=>c.id!==id); this.s.callItems=this.s.callItems.filter(i=>i.call_id!==id); }
  async setCommittedFromContributed(){ const bals=await this.balances(); let n=0; for(const b of bals){ const p=this.s.positions.find(x=>x.id===b.position_id); if(p&&!(Number(p.committed)>0)&&Number(b.contributed)>0){ p.committed=b.contributed; n++; } } return n; }
  async entityAccess(){ return this.s.access.map(a=>({...a,profile:this.people().find(u=>u.id===a.profile_id)})); }
  async grantAccess(entity_id,profile_id,label){ const a=this.s.access.find(x=>x.entity_id===entity_id&&x.profile_id===profile_id); if(a){ if(label!==undefined) a.label=label||null; } else this.s.access.push({entity_id,profile_id,label:label||null,created_at:new Date().toISOString()}); }
  async revokeAccess(entity_id,profile_id){ this.s.access=this.s.access.filter(a=>!(a.entity_id===entity_id&&a.profile_id===profile_id)); }
  /* ---- Contacts (item 4, 2026-12-14): a person the team lets read an investor's account. The investor may ask for one; an owner or admin
     of the investor's company approves. The same rules and texts as the database's contacts step (contact_request_add, _withdraw, _decide,
     my_account_contacts, contact_remove, shared_with_me). ---- */
  async contactsOn(){ return true; }
  /* ---- Feedback (2026-12-14): set answers only, no free text. Kept in the portal; the team labels a report Needs fix before it can go to GitHub. ---- */
  _fb(){ return this.s.fbk||(this.s.fbk=[]); }
  async feedbackOn(){ S.feedbackText=true; return true; }
  /* ---- Tax ID (2026-12-17, option B; 2026-12-18 every kind: EIN, SSN, ITIN). Made-up numbers only. The same rules as the database's
     tax ID step: the kind and the last 4 digits for the investor's own accounts (a contact: none) and for the team; the whole number only
     for the investor who owns the account or a top owner, logged, at most 20 an hour. A joint account may hold a second number (2026-12-18,
     the second owner's SSN or ITIN, in nums2): both are shown together and one Show reveals both, with one log line. ---- */
  _ein(){ return this.s.ein||(this.s.ein={nums:{e7:'129876543',e2:'123456782',e3:'274561230',e5:'365550101',e6:'451234567',e8:'534567890'},kinds:{e2:'ssn'},nums2:{},log:[]}); }
  async einOnFile(){ const u=S.user; if(!u) return []; const E=this._ein(), ents=this.s.entities||[];
    return Object.keys(E.nums).filter(id=>{ const e=ents.find(x=>x.id===id); return e&&(isStaff(u.role)||(!u.is_contact&&e.investor_id===u.id)); }).map(id=>{ const n2=(E.nums2||{})[id]; return {entity_id:id,kind:E.kinds[id]||'ein',last4:E.nums[id].slice(-4),kind2:n2?(n2[0]==='9'?'itin':'ssn'):null,last4_2:n2?n2.slice(-4):null}; }); }
  async revealEin(id){ const u=S.user, E=this._ein(), e=(this.s.entities||[]).find(x=>x.id===id);
    const ok=!!u&&!!e&&!!E.nums[id]&&((u.role==='investor'&&!u.is_contact&&e.investor_id===u.id)||isTop(u)); if(!ok) throw new Error('Tax ID not found.');
    if(E.log.filter(l=>l.by===u.id&&!l.set&&Date.now()-l.at<3600000).length>=20) throw new Error('Too many views in one hour. Try again later.');
    E.log.push({by:u.id,entity_id:id,at:Date.now()}); const n=E.nums[id], n2=(E.nums2||{})[id], ssn=x=>x.slice(0,3)+'-'+x.slice(3,5)+'-'+x.slice(5);
    return ((E.kinds[id]||'ein')==='ein'?n.slice(0,2)+'-'+n.slice(2):ssn(n))+(n2?' / '+ssn(n2):''); }
  /* the investor adds or changes the tax ID of an account they own (2026-12-18); the same rules and limit as the database's set_my_tax_id */
  async taxSelfOn(){ return true; }
  async setMyTaxId(id,n1,kind,n2){ const u=S.user, E=this._ein(), e=(this.s.entities||[]).find(x=>x.id===id);
    if(!u||u.role!=='investor'||u.is_contact||!e||e.investor_id!==u.id) throw new Error('Only the investor who owns the account can add or change its tax ID.');
    if((E.nums2||{})[id]&&!String(n2||'').trim()) throw new Error('This joint account has two tax IDs on file. To keep both, type both numbers.');
    if(E.log.filter(l=>l.by===u.id&&l.set&&Date.now()-l.at<3600000).length>=10) throw new Error('Too many changes in one hour. Try again later.');
    const a=taxIdCheck(n1,kind,e.legal_type); if(a.err) throw new Error(a.err);
    let b=null; if(String(n2||'').trim()){ b=taxIdCheck2(n2,a,e.legal_type); if(b.err) throw new Error(b.err); }
    E.nums2=E.nums2||{}; const out={ok:true,kind:a.kind,last4:a.d.slice(-4),kind2:b?b.kind:null,last4_2:b?b.d.slice(-4):null};
    if(E.nums[id]===a.d&&(E.kinds[id]||'ein')===a.kind&&(E.nums2[id]||null)===(b?b.d:null)) return {...out,changed:false};
    const replaced=!!E.nums[id]; E.nums[id]=a.d; E.kinds[id]=a.kind; if(b) E.nums2[id]=b.d; else delete E.nums2[id];
    E.log.push({by:u.id,entity_id:id,at:Date.now(),set:true}); return {...out,changed:true,replaced}; }
  /* ---- Activity log (2026-12-17). Made-up lines only, in the shape of the database's activity_log: who, when, which company, what changed.
     The same reading rules: a team its own company's lines, a top owner every line, view-only no admin notes or bank forms (walled()).
     The demo's own clicks are not added here. ---- */
  async activityOn(){ return true; }
  _act(){ if(this.s.act) return this.s.act; const O=OTHER_SIDE, ago=m=>new Date(Date.now()-m*60000).toISOString(), D=k=>(this.s.inv.find(i=>i.id===k)||{}).name||'';
    const top={id:'t9',n:'Riley Chen'}, adm={id:'t8',n:'Jordan Lee'}, own={id:this.s.admin.id,n:this.s.admin.full_name}, inv={id:'u1',n:'Jonathan Reyes'}; let k=0;
    const L=(m,a,kind,sides,tbl,action,subject,changes,o={})=>({id:++k,at:ago(m),actor_id:a?a.id:null,actor_name:a?a.n:null,actor_kind:kind,sides,admin_only:false,tbl,action,row_id:'demo'+k,subject,changes,...o});
    const tx=(m,a,kind,deal,act,who,amt)=>L(m,a,kind,[SIDE],'transactions','insert',`${deal} · ${act} · ${who}`,{activity:act,amount:amt,date_of_record:'2026-12-15',source:a?'manual':'import'});
    this.s.act=[L(12,top,'team',[SIDE,O],'profiles','update','Taylor Brooks',{sponsor:[O,SIDE]}),
      L(48,adm,'team',[SIDE],'profiles','update','Maya Okafor',{phone:['(404) 555-0101','(404) 555-0199'],city:['Atlanta','Decatur']}),
      tx(95,own,'team',D('i1'),'Distribution','Jonathan Reyes',1250),tx(95,own,'team',D('i1'),'Distribution','Maya Okafor',2500),tx(95,own,'team',D('i1'),'Distribution','David Cohen',625),
      L(180,{id:adm.id,n:adm.n+' (via sign-in service)'},'team',[SIDE],'profiles','update','David Cohen',{portal_status:[null,'Blocked']}),
      L(181,null,'database',[SIDE],'profiles','update','David Cohen',{login:[true,false]}),
      L(300,inv,'investor',[SIDE],'profiles','update','Jonathan Reyes',{address_line2:['Suite 4','Suite 5']}),
      L(1500,own,'team',[SIDE],'documents','insert','Q3 2026 Investor Letter',{title:'Q3 2026 Investor Letter',category:'Investor Letter',period:'Q3 2026'}),
      L(1560,adm,'team',[SIDE],'admin_notes','insert','Priya Natarajan',{body:'(hidden)',investor_id:'u4'},{admin_only:true}),
      tx(2900,null,'service',D('i2'),'Investment','Jonathan Reyes',50000),tx(2900,null,'service',D('i2'),'Investment','Maya Okafor',75000),
      L(4400,own,'team',[SIDE],'settings','update','welcome_title',{value:['Welcome','Welcome back']}),
      L(5800,top,'team',[SIDE],'profiles','update','Jordan Lee',{role:['viewer','admin']}),
      L(7000,{id:'t7',n:'Sam Patel'},'team',[O],'profiles','update','Hana Suzuki',{phone:[null,'(212) 555-0144']}),
      L(8000,null,'database',[],'settings','insert','ledgerly_cutover',{key:'ledgerly_cutover',value:'2026-12-01'})];
    return this.s.act; }
  async activity(since,until){ const u=S.user; if(!u||!isStaff(u.role)) return [];   /* investors and contacts read no line (the database's rule) */
    return this._act().filter(l=>(!since||l.at>=since)&&(!until||l.at<until)).sort((x,y)=>y.at.localeCompare(x.at)||y.id-x.id); }
  async feedback(uid){ const u=S.user; if(!u) return []; return this._fb().filter(r=>uid?r.profile_id===uid:isStaff(u.role)).sort((a,b)=>b.no-a.no); }
  async feedbackSend(f){ const u=S.user; if(!u) throw new Error('Please sign in.'); const c=cleanFeedback(f), Q=this._fb();
    if(Q.filter(x=>x.profile_id===u.id&&Date.parse(x.created_at)>Date.now()-86400e3).length>=10) throw new Error('You have sent 10 reports today. Please try again tomorrow, or contact investor relations.');
    const r={id:uid(),no:Q.reduce((m,x)=>Math.max(m,x.no),0)+1,created_at:new Date().toISOString(),profile_id:u.id,sponsor:SIDES.includes(u.sponsor)?u.sponsor:(viewSide()||SIDE),from_team:isStaff(u.role),...c,status:'new',team_note:null,labeled_by:null,labeled_at:null,github_issue:null,github_url:null,github_at:null}; Q.unshift(r); return {ok:true,id:r.id,no:r.no}; }
  async feedbackLabel(id,status,note){ const u=S.user, r=this._fb().find(x=>x.id===id); if(!u||!canEditRole(u.role)) throw new Error('Only an owner or admin labels feedback.'); if(!r) throw new Error('Feedback not found.');
    if(!FB_STATUS[status]) throw new Error('Choose one of the listed answers.'); if(r.github_issue&&(status==='new'||status==='no_action')) throw new Error('This report is already a GitHub issue. Mark it Done when it is fixed.');
    r.status=status; if(note!=null) r.team_note=String(note).trim().slice(0,1000)||null; r.labeled_by=u.id; r.labeled_at=new Date().toISOString(); return {ok:true}; }
  async feedbackIssue(id){ const u=S.user, r=this._fb().find(x=>x.id===id); if(!u||!canEditRole(u.role)) throw new Error('Only an owner or admin sends a report to GitHub.'); if(!r) throw new Error('Feedback not found.');
    if(r.github_issue) throw new Error('This report is already a GitHub issue.'); if(r.status!=='needs_fix') throw new Error('Label this report Needs fix first.');
    return {ok:false,not_set_up:true,error:'GitHub is not set up yet. The report stays labeled Needs fix in the portal.'}; }   /* the demo has no GitHub */
  _cq(){ return this.s.creqC||(this.s.creqC=[]); }
  _contactIn(o,e,c){ let q=this._fAll().find(p=>String(p.email||'').toLowerCase()===c.email), isNew=false;
    if(q){ if(q.role!=='investor'||q.sponsor!==o.sponsor||q.id===o.id) throw new Error(CONTACT_TAKEN); }
    else{ q={id:uid(),role:'investor',sponsor:o.sponsor,is_contact:true,full_name:c.full_name,email:c.email,phone:c.phone}; this.s.others.push(q); isNew=true; }
    const a=this.s.access.find(x=>x.entity_id===e.id&&x.profile_id===q.id); if(a) a.label=c.label; else this.s.access.push({entity_id:e.id,profile_id:q.id,label:c.label,created_at:new Date().toISOString()});
    return {profile_id:q.id,new_person:isNew,is_contact:!!q.is_contact}; }
  async addContact(f){ const u=S.user; if(!u||!canEditRole(u.role)) throw new Error('Only the team marks a person as a contact.');
    const e=this.s.entities.find(x=>x.id===f.entity_id), o=e&&this._fAll().find(p=>p.id===e.investor_id); if(!o||o.role!=='investor'||o.is_contact) throw new Error('Account not found.');
    return this._contactIn(o,e,cleanContact(f)); }
  async contactRequests(uid){ return this._cq().filter(c=>!uid||c.investor_id===uid).sort((a,b)=>String(b.created_at).localeCompare(String(a.created_at))); }
  async myContacts(uid){ const E=new Set(this.s.entities.filter(e=>e.investor_id===uid).map(e=>e.id));
    return this.s.access.filter(a=>E.has(a.entity_id)).map(a=>{ const q=this._fAll().find(p=>p.id===a.profile_id)||{}; return {entity_id:a.entity_id,profile_id:a.profile_id,full_name:q.full_name||'',email:q.email||'',label:a.label||null,since:a.created_at||null}; }); }
  async sharedWithMe(uid){ return this.s.access.filter(a=>a.profile_id===uid).map(a=>{ const e=this.s.entities.find(x=>x.id===a.entity_id)||{}, o=this._fAll().find(p=>p.id===e.investor_id)||{}; return {entity_id:a.entity_id,label:a.label||null,shared_by:o.full_name||null}; }); }
  async contactRequestAdd(f){ const u=S.user; if(!u||u.role!=='investor'||u.is_contact||!SIDES.includes(u.sponsor)) throw new Error('Only an investor asks for a contact on their own account.');
    const e=this.s.entities.find(x=>x.id===f.entity_id&&x.investor_id===u.id); if(!e) throw new Error('Account not found.'); const c=cleanContact(f), Q=this._cq();
    if(c.email===String(u.email||'').trim().toLowerCase()) throw new Error("That is your own email address. Give the contact's.");
    if(Q.filter(x=>x.investor_id===u.id&&Date.parse(x.created_at)>Date.now()-86400e3).length>=5) throw new Error('You asked for 5 contacts today. Please try again tomorrow, or email investor relations.');
    if(Q.some(x=>x.entity_id===e.id&&x.email===c.email&&x.status==='open')) throw new Error('You already asked for this contact on this account. The team will answer.');
    if(this.s.access.some(a=>a.entity_id===e.id&&String((this._fAll().find(p=>p.id===a.profile_id)||{}).email||'').toLowerCase()===c.email)) throw new Error('This person already has access to this account.');
    const r={id:uid(),investor_id:u.id,entity_id:e.id,sponsor:u.sponsor,...c,status:'open',created_at:new Date().toISOString(),decided_by:null,decided_at:null,note:null,profile_id:null}; Q.unshift(r); return r.id; }
  /* the two emails (the sign-in function on live): here only noted, once each */
  async contactRequestEmail(id){ const u=S.user, c=this._cq().find(x=>x.id===id); if(!u||u.role!=='investor') throw new Error('Only investors send requests.'); if(!c||c.investor_id!==u.id||c.status!=='open') throw new Error('Request not found.');
    if(c.emailed_at) return {ok:true,emailed:false,already:true}; c.emailed_at=new Date().toISOString(); return {ok:true,emailed:true}; }
  async contactAddedEmail(entity_id,profile_id){ const u=S.user; if(!u||!canEditRole(u.role)) throw new Error('Team members only.');
    const a=this.s.access.find(x=>x.entity_id===entity_id&&x.profile_id===profile_id), e=a&&this.s.entities.find(x=>x.id===entity_id), o=e&&this._fAll().find(p=>p.id===e.investor_id);
    if(!a||!o||o.role!=='investor'||(!isTop(u)&&o.sponsor!==u.sponsor)) throw new Error('Contact not found.'); if(a.owner_told_at) return {ok:true,emailed:false,already:true};
    if(!o.email) return {ok:true,emailed:false}; a.owner_told_at=new Date().toISOString(); return {ok:true,emailed:true}; }
  async contactRequestWithdraw(id){ const u=S.user, c=this._cq().find(x=>x.id===id); if(!c||!u||isStaff(u.role)||c.investor_id!==u.id) throw new Error('Request not found.');
    if(c.status!=='open') throw new Error('This request is answered already.'); c.status='withdrawn'; c.decided_at=new Date().toISOString(); return {request_id:c.id,status:'withdrawn'}; }
  async contactRequestDecide(id,approve,note){ const u=S.user, c=this._cq().find(x=>x.id===id), o=c&&this._fAll().find(p=>p.id===c.investor_id);
    if(!c||!u||!canEditRole(u.role)||!o||(!isTop(u)&&o.sponsor!==u.sponsor)) throw new Error('Request not found.'); if(c.status!=='open') throw new Error('This request is answered already.');
    const t=String(note||'').trim(); if(t.length>500) throw new Error('Please keep the note under 500 characters.'); const stamp=()=>{ c.decided_by=u.id; c.decided_at=new Date().toISOString(); c.note=t||null; };
    if(!approve){ c.status='declined'; stamp(); return {request_id:c.id,status:'declined'}; }
    const e=this.s.entities.find(x=>x.id===c.entity_id&&x.investor_id===o.id); if(!e||o.role!=='investor'||o.is_contact||o.sponsor!==c.sponsor) throw new Error("The account is no longer this investor's, or the investor changed company. Decline this request.");
    const r=this._contactIn(o,e,c); c.status='approved'; stamp(); c.profile_id=r.profile_id; return {request_id:c.id,status:'approved',...r}; }
  async contactRemove(entity_id,profile_id){ const u=S.user; if(!u||isStaff(u.role)||!this.s.entities.some(e=>e.id===entity_id&&e.investor_id===u.id)) throw new Error('Account not found.');
    const n=this.s.access.length; this.s.access=this.s.access.filter(a=>!(a.entity_id===entity_id&&a.profile_id===profile_id)); if(this.s.access.length===n) throw new Error('This person has no access to this account.');
    return {entity_id,profile_id,removed:true}; }
  async notes(investor_id){ return this.s.notes.filter(n=>n.investor_id===investor_id).sort((a,b)=>b.created_at.localeCompare(a.created_at)); }
  async addNote(investor_id,body){ this.s.notes.push({id:uid(),investor_id,body,created_at:new Date().toISOString(),created_by:this.s.admin.id}); }
  async deleteNote(id){ this.s.notes=this.s.notes.filter(n=>n.id!==id); }
  async metrics(){ return this.s.metrics.slice().sort((a,b)=>b.period_end.localeCompare(a.period_end)); }
  async documents(){ return this.s.docs.slice().sort((a,b)=>b.published_on.localeCompare(a.published_on)); }
  async docUrl(){ return null; }
  async settings(){ return [...Object.entries(this.s.settings).map(([key,value])=>({key,value,sponsor:SYSTEM_SETTINGS.includes(key)?'All':SIDE})),...SIDES.map(k=>({key:'other_side_view',value:this.s.views[k],sponsor:k}))]; }   /* rows, as the database gives them; settingsFor() turns them into one object */
  async updates(){ return this.s.updates.slice().sort((a,b)=>b.posted_on.localeCompare(a.posted_on)); }
  async offerings(){ return this.s.offerings; }
  async expressInterest(investorId,r){ const w=this._fAll().find(p=>p.id===investorId); if(w&&w.is_contact) throw new Error('Only the investor can send interest in an offering.'); this.s.interest.push({id:uid(),investor_id:investorId,created_at:new Date().toISOString(),...r}); }
  /* admin */
  async investors(){ return [this.s.admin,...this.people()]; }
  async rawPositions(){ return this.s.positions; }
  async addPosition(p){ const row={id:uid(),...p}; this.s.positions.push(row); return row; }
  async updatePosition(id,p){ Object.assign(this.s.positions.find(x=>x.id===id),p); }
  async deletePosition(id){ this.s.positions=this.s.positions.filter(x=>x.id!==id); this.s.txns=this.s.txns.filter(d=>d.position_id!==id); }
  async addTransactions(rows){ const now=new Date().toISOString();
    if(rows.some(r=>r.discount_mark)&&!String(this.s.cutover||'').trim()) throw new Error(DISC_GATE);   /* as the database's gate */
    for(const r of rows) this.s.txns.push({id:uid(),source:'portal',created_by:S.user?.id||null,created_at:now,...r}); }
  async setDiscountMark(id,mark){ const t=this.s.txns.find(x=>x.id===id); if(!t||t.activity!=='Capital Balance Adjustment') throw new Error('This entry could not be marked.'); t.discount_mark=mark||null; }
  async cutoverSet(){ return !!String(this.s.cutover||'').trim(); }
  async portalTransactions(){ return this.s.txns.filter(t=>t.source==='portal').sort((a,b)=>String(b.created_at||b.date_of_record).localeCompare(String(a.created_at||a.date_of_record))); }
  async transactionsFor(investment_id){ const ids=new Set(this.s.positions.filter(p=>p.investment_id===investment_id).map(p=>p.id)); return this.s.txns.filter(t=>ids.has(t.position_id)).sort((a,b)=>b.date_of_record.localeCompare(a.date_of_record)); }
  async deleteTransactions(ids){ const s=new Set(ids); if(this.s.txns.some(d=>s.has(d.id)&&d.change_id)) throw new Error('This entry was written by a change to a holding. Correct it with Change on the holding, or undo that change.'); if(this.s.txns.some(d=>s.has(d.id)&&d.batch_id)) throw new Error('This row is part of a whole-deal distribution. It can only be removed whole, by the company that hosts the deal.'); this.s.txns=this.s.txns.filter(d=>!s.has(d.id)); }
  async uploadDocument(meta,file){ if(meta.category==='Bank Form'){ if(!meta.investor_id&&!meta.entity_id) throw new Error('A bank form must be sent to one investor or account.'); if(file) pdfCheck(file); }   /* wave D: as the database check and the bank-forms bucket */
    const d={id:uid(),storage_path:'demo/'+uid()+'.pdf',published_on:todayISO(),...meta,sponsor:meta.sponsor!==undefined?meta.sponsor:await docSideFor(meta)}; this.s.docs.unshift(d); return d; }
  async deleteDocument(d){ if(d&&d.category==='Bank Form'){ const u=S.user; if(u&&u.role==='viewer') throw new Error('View-only accounts cannot make changes.'); if(!u||u.role!=='owner') throw new Error('Only owners can delete a bank form.'); if(!this._bankReader(this.s.docs.find(x=>x.id===d.id))) throw new Error('Document not found.'); }   /* as delete_bank_form */
    this.s.docs=this.s.docs.filter(x=>x.id!==d.id); for(const x of this.s.slots) if(x.document_id===d.id) x.document_id=null; }   /* a filed signed copy: its slot keeps "returned" (on delete set null) */
  async updateDocument(id,f){ const d=this.s.docs.find(x=>x.id===id); Object.assign(d,f); if(d.investor_id||d.entity_id) d.sponsor=null; }   /* as the database does: a document with an owner carries no company label */
  async addUpdate(u){ this.s.updates.unshift({id:uid(),posted_on:todayISO(),sponsor:SIDE,...u}); }
  async deleteUpdate(id){ this.s.updates=this.s.updates.filter(x=>x.id!==id); }
  async saveOffering(o){ if(o.id){Object.assign(this.s.offerings.find(x=>x.id===o.id),o)} else this.s.offerings.push({sponsor:SIDE,...o,id:uid()}); }
  async deleteOffering(id){ this.s.offerings=this.s.offerings.filter(x=>x.id!==id); this.s.interest=this.s.interest.filter(i=>i.offering_id!==id); }   /* mirrors the live cascade (Pass A 91) */
  async interestRequests(){ return this.s.interest.map(r=>({...r,investor:this.people().find(u=>u.id===r.investor_id),offering:this.s.offerings.find(o=>o.id===r.offering_id)})); }
  async saveInvestment(id,f){ Object.assign(this.s.inv.find(i=>i.id===id),f); }
  /* shared deals: as the database functions answer. Only an owner of the host company (or a top owner) shares or stops sharing; sharing cannot stop while the other company holds positions */
  _hostOwner(i,what){ if(!i) throw new Error('Deal not found.'); const u=S.user; if(!(isTop(u)||(u&&u.role==='owner'&&u.sponsor===i.host))) throw new Error(`Only an owner of the host company can ${what} a deal.`); }
  async shareDeal(id){ const i=this.s.inv.find(x=>x.id===id); this._hostOwner(i,'share'); i.shared=true; }
  async unshareDeal(id){ const i=this.s.inv.find(x=>x.id===id); this._hostOwner(i,'stop sharing'); const all=[this.s.admin,...this.people()]; if(this.s.positions.some(x=>{ const sp=(all.find(u=>u.id===x.investor_id)||{}).sponsor; return x.investment_id===id&&!!sp&&sp!==i.host; })) throw new Error('The other company still has holders in this deal.'); i.shared=false; }   /* a holder with no company (a top owner) does not count, as in the database */
  /* "Investors see" per deal: as the database answers. The switch is the host owner's (or a top owner's); every change is logged */
  async limitedHoldings(u){ return limitedFrom(await this.balances(u),by(this.s.inv,'id')); }
  async setDealView(id,level){ const i=this.s.inv.find(x=>x.id===id); this._hostOwner(i,'change what investors see of'); if(!VIEW_LABEL[level]) throw new Error('Choose one of: full, amount, hidden.'); const from=viewOf(i); if(from===level) return; i.investor_view=level; (this.s.viewLog=this.s.viewLog||[]).push({id:uid(),investment_id:id,from_view:from,to_view:level,by_profile:S.user.id,at:new Date().toISOString()}); }
  async dealViewLog(id){ return (this.s.viewLog||[]).filter(l=>l.investment_id===id).sort((a,b)=>b.at.localeCompare(a.at)); }
  async otherSideRows(){ return []; }   /* the demo holds both companies' rows; otherSide() works the masked rows or the one line out from them */
  async otherSideCalls(){ return []; }
  async wholeDealTotals(){ return []; }   /* the demo holds both companies' rows; wholeDeals() works the figures out from them */
  async addInvestment(f){ if(this.s.inv.some(i=>i.name.toLowerCase()===f.name.toLowerCase())) throw new Error('An investment with that name already exists.'); const i={id:uid(),kind:'property',status:'Active',sort_order:0,host:SIDE,shared:false,...f}; this.s.inv.push(i); return i; }
  _dropChanges(gone){ const s=this.s, out=new Set((s.changes||[]).filter(gone).map(c=>c.id)); s.changes=(s.changes||[]).filter(c=>!out.has(c.id)); for(const t of s.txns) if(out.has(t.change_id)) t.change_id=null; }   /* the history lines of a deleted deal or investor (either side of a move) go too, as in the database (on delete cascade; an undo names the same investors and deal); entries that stay are no longer marked (on delete set null) */
  async deleteInvestment(id){ const s=this.s; const pos=new Set(s.positions.filter(p=>p.investment_id===id).map(p=>p.id)); const docs=s.docs.filter(d=>d.investment_id===id); const calls=new Set(s.calls.filter(c=>c.investment_id===id).map(c=>c.id));
    const out={positions:pos.size,documents:docs.length,transactions:s.txns.filter(t=>pos.has(t.position_id)).length};
    s.txns=s.txns.filter(t=>!pos.has(t.position_id)); s.positions=s.positions.filter(p=>!pos.has(p.id)); s.classes=s.classes.filter(c=>c.investment_id!==id); s.metrics=s.metrics.filter(m=>m.investment_id!==id);
    s.docs=s.docs.filter(d=>d.investment_id!==id); s.updates=s.updates.filter(u=>u.investment_id!==id); s.callItems=s.callItems.filter(i=>!calls.has(i.call_id)&&!pos.has(i.position_id)); s.calls=s.calls.filter(c=>!calls.has(c.id)); s.inv=s.inv.filter(i=>i.id!==id);
    const fq=new Set(s.forms.filter(f=>f.investment_id===id).map(f=>f.id)); s.forms=s.forms.filter(f=>!fq.has(f.id)); s.slots=s.slots.filter(x=>!fq.has(x.request_id)); this._dropChanges(c=>c.investment_id===id); return out; }   /* the deal's forms go with it (wave D, on delete cascade) */
  async deleteInvestor(id){ const s=this.s; if(id===s.me.id) throw new Error('This is the investor the demo signs in as; delete another one.'); const u=s.others.find(x=>x.id===id); if(!u) throw new Error('Record not found.'); if(isStaff(u.role)) throw new Error('Team members are changed under Team.');
    const ents=new Set(s.entities.filter(e=>e.investor_id===id).map(e=>e.id)); const pos=new Set(s.positions.filter(p=>p.investor_id===id).map(p=>p.id)); const docs=s.docs.filter(d=>d.investor_id===id||ents.has(d.entity_id));
    const out={positions:pos.size,documents:docs.length,login:!!u.auth_user_id};
    s.txns=s.txns.filter(t=>!pos.has(t.position_id)); s.positions=s.positions.filter(p=>!pos.has(p.id)); s.callItems=s.callItems.filter(i=>!pos.has(i.position_id)); s.docs=s.docs.filter(d=>!(d.investor_id===id||ents.has(d.entity_id)));
    s.entities=s.entities.filter(e=>!ents.has(e.id)); s.access=s.access.filter(a=>a.profile_id!==id&&!ents.has(a.entity_id)); s.notes=s.notes.filter(n=>n.investor_id!==id); s.opens=s.opens.filter(o=>o.profile_id!==id); s.interest=s.interest.filter(r=>r.investor_id!==id); s.others=s.others.filter(x=>x.id!==id);
    s.slots=s.slots.filter(x=>x.investor_id!==id); s.creqs=s.creqs.filter(c=>c.investor_id!==id); this._dropChanges(c=>c.investor_id===id||c.to_investor_id===id); return out; }   /* their form slots and requests go with them (wave D, on delete cascade) */
  async addClass(f){ if(this.s.classes.some(c=>c.investment_id===f.investment_id&&c.name.toLowerCase()===f.name.toLowerCase())) throw new Error('That class name already exists on this investment.'); const c={id:uid(),is_1031:false,sort_order:0,...f}; this.s.classes.push(c); return c; }
  async deleteClass(id){ if(this.s.positions.some(p=>p.share_class_id===id)) throw new Error('Positions use this class.'); this.s.classes=this.s.classes.filter(c=>c.id!==id);
    const fq=new Set(this.s.forms.filter(f=>f.share_class_id===id).map(f=>f.id)); this.s.forms=this.s.forms.filter(f=>!fq.has(f.id)); this.s.slots=this.s.slots.filter(x=>!fq.has(x.request_id)); }   /* a form sent to the class goes with it (wave D) */
  async updateClass(id,f){ Object.assign(this.s.classes.find(c=>c.id===id),f); }
  async addEntity(f){ const e={id:uid(),...f}; this.s.entities.push(e); return e; }
  async deleteEntity(id){ this.s.entities=this.s.entities.filter(e=>e.id!==id); }
  async saveMetric(m){ const cur=this.s.metrics.find(x=>x.investment_id===m.investment_id&&x.period===m.period); if(cur) Object.assign(cur,m); else this.s.metrics.push({id:uid(),...m}); }
  async deleteMetric(id){ this.s.metrics=this.s.metrics.filter(m=>m.id!==id); }
  async saveSettings(o){ Object.assign(this.s.settings,o); }
  async setSideView(side,view){ if(!isTop(S.user)) throw new Error('Only a top owner can change what a team sees of the other company.'); if(!SIDES.includes(side)||!['masked','combined'].includes(view)) throw new Error('Choose a company and one of: masked, combined.'); this.s.views[side]=view; }
  /* logins (demo: pretend) */
  async addInvestor(f){ const u={id:uid(),role:'investor',sponsor:(S.user&&S.user.sponsor)||SIDE,...f}; this.s.others.push(u); return u; }
  /* email (2026-12-10): the same rules as the sign-in function's set_email. With a login the sign-in email changes too; every change is logged */
  async setEmail(id,email){ const me=S.user, all=[this.s.admin,...this.people()], u=all.find(x=>x.id===id); if(!u) throw new Error('Record not found.');
    if(!me||!canEditRole(me.role)) throw new Error(me&&me.role==='viewer'?'View-only accounts cannot make changes.':'Team members only.');
    if(isTop(u)&&!isTop(me)) throw new Error("Only a top owner can change a top owner's login.");
    if(isStaff(u.role)&&me.role!=='owner') throw new Error("Only owners can change a team member's email.");
    email=String(email||'').trim().toLowerCase(); if(!/^[^@\s%]+@[^@\s%]+\.[^@\s%]+$/.test(email)) throw new Error('That is not a valid email address.');
    if((u.email||'').toLowerCase()===email) return {ok:true,unchanged:true};
    const clash=all.find(x=>x.id!==id&&(x.email||'').toLowerCase()===email&&!this._mayPair(u,x)); if(clash) throw new Error(isTop(me)||isTop(clash)||clash.sponsor===me.sponsor?'Another record already uses that email.':'That email address is already in use.');
    (this.s.emailLog=this.s.emailLog||[]).push({id:uid(),profile_id:id,sponsor:SIDES.includes(u.sponsor)?u.sponsor:null,old_email:u.email||null,new_email:email,had_login:!!u.auth_user_id,by_profile:me.id,at:new Date().toISOString()});
    u.email=email; return {ok:true,login:!!u.auth_user_id}; }
  async setBlocked(id,blocked){ const u=this.people().find(x=>x.id===id); if(u){ u.portal_status=blocked?'Blocked':null; if(blocked) u.auth_user_id=null; } }
  async createLogin(r){ const side=r.side||(S.user&&S.user.sponsor)||SIDE, staff=['viewer','admin','owner'].includes(r.role), same=this.people().filter(x=>(x.email||'').toLowerCase()===r.email.toLowerCase());
    let u=r.investor_id?this.people().find(x=>x.id===r.investor_id):same.find(x=>staff||!this._mayPair({role:'investor',sponsor:side},x));   /* the other company's investor record with this email is not this person: a record of each company may hold it */
    if(u&&u.auth_user_id) throw new Error('That investor already has a login.'); if(!u){ u={id:uid(),email:r.email,full_name:r.full_name||'',role:'investor',sponsor:r.side||(S.user&&S.user.sponsor)||SIDE}; this.s.others.push(u); } u.email=r.email.toLowerCase(); u.auth_user_id='demo-'+uid(); if(['viewer','admin','owner'].includes(r.role)) u.role=r.role; if(r.full_name) u.full_name=r.full_name; return {ok:true,sent:!!r.send_link}; }
  async removeLogin(id){ const u=this.people().find(x=>x.id===id); if(u) u.auth_user_id=null; }
  async setRole(id,role){ const u=this.people().find(x=>x.id===id); if(u) u.role=role; }
  /* delete a team member (2026-12-14): the same rules as the database function delete_team_member */
  async deleteTeamMember(id){ const me=S.user, all=[this.s.admin,...this.people()], u=all.find(x=>x.id===id); if(me.role!=='owner') throw new Error('Only owners can delete a team member.'); if(!u) throw new Error('Record not found.');
    if(isTop(u)){ if(!isTop(me)) throw new Error('Only a top owner can delete a top owner.'); } else if(!isTop(me)&&u.sponsor!==me.sponsor) throw new Error('Record not found.');
    if(!isStaff(u.role)) throw new Error('This is an investor. Delete them under Investors.'); if(u.id===me.id) throw new Error('You cannot delete your own record. Another owner can.');
    if(isTop(u)&&!all.some(x=>x.id!==id&&isTop(x))) throw new Error('This is the last top owner. Make someone else a top owner first.');
    const st=this.s; if((st.positions||[]).some(x=>x.investor_id===id)||(st.entities||[]).some(x=>x.investor_id===id)||(st.docs||[]).some(x=>x.investor_id===id)) throw new Error('This team member also holds investments, accounts or documents. Use "Make investor" instead: it takes them off the team and keeps their holdings.');
    if(u===st.me||u===st.admin) throw new Error('The demo signs in as this person; delete another one.'); st.others=st.others.filter(x=>x.id!==id); (st.teamDeleteLog=st.teamDeleteLog||[]).unshift({full_name:u.full_name,email:u.email,role:u.role,was_top:isTop(u),sponsor:u.sponsor||null,by_name:me.full_name,at:new Date().toISOString()}); return {ok:true,deleted:true,login:!!u.auth_user_id}; }
  /* top owners (2026-12-09): the same rules as the database function set_top_owner */
  async setTopOwner(id,on,side){ const me=S.user; if(!isTop(me)) throw new Error('Only a top owner can make or remove a top owner.'); const all=[this.s.admin,...this.people()]; const u=all.find(x=>x.id===id);
    if(!u) throw new Error('Record not found.'); if(!isStaff(u.role)) throw new Error('Only a team member can be made a top owner. Add them to the team first.');
    const before={role:u.role,side:u.sponsor||null,was:u.is_top_owner===true};
    if(on){ u.role='owner'; u.sponsor=null; u.is_top_owner=true; }
    else { if(!SIDES.includes(side)) throw new Error('Choose the company this person stays owner of: NWC or Kestrel.'); if(!before.was) return; if(!all.some(x=>x.id!==id&&isTop(x))) throw new Error('This is the last top owner. Make someone else a top owner first.'); u.is_top_owner=false; u.sponsor=side; u.role='owner'; }
    if(before.was!==on) (this.s.topLog=this.s.topLog||[]).push({id:uid(),profile_id:id,made_top:on,role_before:before.role,side_before:before.side,side_after:on?null:side,by_profile:me.id,at:new Date().toISOString()}); }
  async topOwnerLog(){ if(!isTop(S.user)) return []; return [...(this.s.topLog||[])].sort((a,b)=>b.at.localeCompare(a.at)); }
  /* ---- Change a holding (wave C, 2026-12-10): the same rules, refusals and answers as the database functions move_holding_class,
     move_holding_account, add_holding_investment, correct_holding_entry and undo_holding_change (and, option 2 of 2026-12-11,
     move_holding_investor: to another investor of the same company). The change is made on a copy of the rows: a preview throws the
     copy away, saving keeps it and writes a line in the history (this.s.changes). Saving waits for the cutover date (this.s.cutover;
     the demo has one). Undo works at any time. ---- */
  _hcMay(inv,deal){ const u=S.user, p=[this.s.admin,...this.people()].find(x=>x.id===inv), i=this.s.inv.find(x=>x.id===deal);
    return !!(u&&canEditRole(u.role)&&p&&i&&(isTop(u)||((i.host===u.sponsor||i.shared)&&p.sponsor===u.sponsor))); }
  _hcHolding(id){ const p=this.s.positions.find(x=>x.id===id); if(!p||!this._hcMay(p.investor_id,p.investment_id)) throw new Error('Holding not found.'); return p; }
  _hcBal(){ return balancesFrom(this.s.positions,this.s.txns,this.s.entities,this.s.classes,this._totals()); }
  _hcClasses(inv,deal,extra){ return [...new Set([...this.s.positions.filter(p=>p.investor_id===inv&&p.investment_id===deal).map(p=>p.share_class_id),extra].filter(Boolean))]; }
  _hcFig(inv,deal){ const r2=x=>Math.round((Number(x)||0)*100)/100, r4=x=>Math.round((Number(x)||0)*1e4)/1e4;
    return this._hcBal().filter(b=>b.investor_id===inv&&b.investment_id===deal).map(b=>({position_id:b.position_id,account:b.entity_name,class:b.class_name,is_1031:!!b.is_1031,committed:r2(b.committed),contributed:r2(b.contributed),distributed:r2(b.distributed),capital_balance:r2(b.capital_balance),units:r4(b.units),ownership_pct:b.ownership_pct,entries:b.n_txns}))
      .sort((a,b)=>String(a.class||'').localeCompare(String(b.class||''))||String(a.account||'').localeCompare(String(b.account||''))||String(a.position_id).localeCompare(String(b.position_id))); }
  _hcRows(inv,deal){ const s=this.s, pos=s.positions.filter(p=>p.investor_id===inv&&p.investment_id===deal), ids=new Set(pos.map(p=>p.id));
    return JSON.parse(JSON.stringify({positions:pos,transactions:s.txns.filter(t=>ids.has(t.position_id)),entities:s.entities.filter(e=>e.investor_id===inv),capital_call_items:s.callItems.filter(i=>ids.has(i.position_id)),capital_call_receipts:s.receipts.filter(r=>ids.has(r.position_id))})); }
  _hcRows2(a,b,deal){ const x=this._hcRows(a,deal), y=this._hcRows(b,deal), o={}; for(const k of Object.keys(x)) o[k]=[...x[k],...y[k]].sort((r,q)=>String(r.id).localeCompare(String(q.id))); return o; }   /* hc_rows_two: both investors' rows, one reading */
  _hcDiff(b,a){ const out={before:{},after:{},ids:[]}, ids=new Set();
    for(const t of ['positions','transactions','entities','capital_call_items','capital_call_receipts']){ const A=new Set((a[t]||[]).map(hcKey)), B=new Set((b[t]||[]).map(hcKey));
      out.before[t]=(b[t]||[]).filter(r=>!A.has(hcKey(r))); out.after[t]=(a[t]||[]).filter(r=>!B.has(hcKey(r))); for(const r of [...out.before[t],...out.after[t]]) ids.add(r.id); }
    out.ids=[...ids]; return out; }
  _hcEntries(B0,A0,diff){ const C=by(this.s.classes,'id'), E=new Map([...(A0.entities||[]),...(B0.entities||[])].map(e=>[e.id,e.name])), n=x=>x==null?null:Number(x);
    const lab=ps=>new Map((ps||[]).map(p=>[p.id,`${(C[p.share_class_id]||{}).name||p.share_class||''} · ${E.get(p.entity_id)||p.entity_name||''}`])); const LB=lab(B0.positions), LA=lab(A0.positions);
    const B=new Map(diff.before.transactions.map(r=>[r.id,r])), A=new Map(diff.after.transactions.map(r=>[r.id,r]));
    return [...new Set([...A.keys(),...B.keys()])].map(id=>{ const ar=A.get(id), br=B.get(id), r=ar||br, now=ar?LA.get(ar.position_id):undefined, was=br?LB.get(br.position_id):undefined;
      return {id,what:!br?'new':!ar?'removed':now!==was?'moved':'changed',activity:r.activity,classification:r.classification||null,date:r.date_of_record,date_sent:r.date_sent||null,amount:n(r.amount),units:n(r.units),note:r.note||null,holding:(now??was)||null,
        was:ar&&br?{holding:was||null,date:br.date_of_record,date_sent:br.date_sent||null,amount:n(br.amount),units:n(br.units)}:null}; })
      .sort((x,y)=>String(x.date).localeCompare(String(y.date))||String(x.activity).localeCompare(String(y.activity))||String(x.id).localeCompare(String(y.id))); }
  /* every holder's units in these classes, labelled as the database labels them for this caller (hc_class_lines) */
  _hcLines(deal,inv,classes){ const u=S.user, top=isTop(u), side=top?null:u.sponsor, i=this.s.inv.find(x=>x.id===deal)||{}, P=by([this.s.admin,...this.people()],'id'), masked=!!side&&this.s.views[side]==='masked';
    const all=this._hcBal().filter(b=>b.investment_id===deal), cs=new Set(classes);
    const theirs=[...new Set(all.filter(b=>side&&P[b.investor_id]&&P[b.investor_id].sponsor&&P[b.investor_id].sponsor!==side).map(b=>b.investor_id))].map(id=>P[id]).sort((a,b)=>(a.alias_no??Infinity)-(b.alias_no??Infinity)||(a.id<b.id?-1:a.id>b.id?1:0));
    const seq={}, no=new Map(); for(const x of theirs) no.set(x.id,seq[x.sponsor]=(seq[x.sponsor]||0)+1);
    const L=new Map(), add=(cid,key,label,me,units)=>{ const k=cid+'|'+key; const x=L.get(k)||{class_id:cid,key,label,this:false,units:0}; x.units+=units; x.this=x.this||me; if(label<x.label) x.label=label; L.set(k,x); };
    for(const b of all.filter(b=>cs.has(b.share_class_id))){ const pr=P[b.investor_id]||{}, person=String(pr.full_name||'').trim()||'Investor', acct=b.entity_name?': '+b.entity_name:'', units=Number(b.units)||0;
      if(b.investor_id===inv) add(b.share_class_id,b.position_id,'This investor'+acct,true,units);
      else if(top||pr.sponsor===side) add(b.share_class_id,b.position_id,person+acct+(top?' ('+(pr.sponsor||'no company')+')':''),false,units);
      else if(i.shared&&pr.sponsor){ const lb=masked?`${SIDE_NAME[pr.sponsor]||pr.sponsor} Investor ${no.get(pr.id)}`:`${SIDE_NAME[pr.sponsor]||pr.sponsor} investors`; add(b.share_class_id,masked?lb:'company '+pr.sponsor,lb,false,units); }
      else add(b.share_class_id,'other','Other holders',false,units); }
    for(const cid of classes){ const o=Number((this.s.classes.find(c=>c.id===cid)||{}).units_other)||0; if(o>0) add(cid,'other','Other holders',false,o); }   /* the demo's holders that are not in the demo data */
    return [...L.values()].map(x=>({...x,units:Math.round(x.units*1e4)/1e4})); }
  _hcView(before,after){ const J=new Map(), r4=x=>Math.round(x*1e4)/1e4, C=by(this.s.classes,'id');
    for(const [arr,f] of [[before,'ub'],[after,'ua']]) for(const x of arr){ const k=x.class_id+'|'+x.key; const j=J.get(k)||{cid:x.class_id,label:x.label,this:x.this,ub:0,ua:0}; if(f==='ua'){ j.label=x.label; j.this=x.this; } j[f]=Number(x.units)||0; J.set(k,j); }
    const G=new Map(); for(const j of J.values()){ if(!G.has(j.cid)) G.set(j.cid,[]); G.get(j.cid).push(j); }
    const base=l=>l.replace(/[0-9]+$/,'');
    return [...G.entries()].map(([cid,js])=>{ const tb=sum(js,j=>j.ub), ta=sum(js,j=>j.ua), c=C[cid]||{};
      return {sort:Number(c.sort_order)||0,class:c.name,is_1031:!!c.is_1031,units_before:r4(tb),units_after:r4(ta),
        holders:js.sort((a,b)=>(b.this-a.this)||base(a.label).localeCompare(base(b.label))||a.label.length-b.label.length||a.label.localeCompare(b.label))
          .map(j=>({label:j.label,this:j.this,units_before:r4(j.ub),units_after:r4(j.ua),pct_before:tb>0?r4(j.ub/tb*100):null,pct_after:ta>0?r4(j.ua/ta*100):null}))}; })
      .sort((a,b)=>a.sort-b.sort||String(a.class).localeCompare(String(b.class))).map(({sort,...x})=>x); }
  _hcOpenCall(ids){ const S2=new Set(ids.filter(Boolean)); const c=this.s.callItems.filter(i=>S2.has(i.position_id)&&['awaiting','opted_in','partial'].includes(i.status)).map(i=>this.s.calls.find(k=>k.id===i.call_id)).filter(Boolean)
      .sort((a,b)=>String(a.call_date||'').localeCompare(String(b.call_date||''))||String(a.title).localeCompare(String(b.title)))[0]; return c?c.title:null; }
  _hcNewPos(inv,deal,cid,eid,on){ const c=this.s.classes.find(x=>x.id===cid), e=this.s.entities.find(x=>x.id===eid); const p={id:uid(),investor_id:inv,investment_id:deal,entity_id:e.id,entity_name:e.name,share_class_id:c.id,share_class:c.name,committed:0,contributed:0,invested_on:on||null}; this.s.positions.push(p); return p; }
  _hcCheckAcct(inv,na){ const name=String(na&&na.name||'').trim(), type=String(na&&na.legal_type||'').trim(); if(!name) throw new Error('Give the new account a name.');
    if(type&&!['Individual','Joint','Trust','IRA','LLC','Partnership','Corporation','Fund','Other'].includes(type)) throw new Error('Choose the account type from the list.');
    if(this.s.entities.some(e=>e.investor_id===inv&&String(e.name).toLowerCase()===name.toLowerCase())) throw new Error('This investor already has an account with that name. Choose it from the list instead.'); return {name,type:type||null}; }
  _hcAddAcct(inv,na){ const x=this._hcCheckAcct(inv,na); const e={id:uid(),investor_id:inv,name:x.name,legal_type:x.type}; this.s.entities.push(e); return e; }
  /* a part of a holding moves to another one: the commitment in proportion, and a pair of capital-balance entries when the balance differs from the contributions */
  _hcShare(from,to,A,C,K,commit,on,id,me,at){ const r2=x=>Math.round(x*100)/100; const cm=A>=C?commit:r2(commit*A/C);
    if(cm!==0){ from.committed=r2((Number(from.committed)||0)-cm); to.committed=r2((Number(to.committed)||0)+cm); }
    const adj=r2((C-K)*A/C); if(adj!==0){ const row=(pid,amt)=>({id:uid(),position_id:pid,activity:'Capital Balance Adjustment',classification:null,date_of_record:on,date_sent:on,units:0,amount:amt,note:'Capital balance kept in proportion (change to the holding)',source:'portal',created_by:me,created_at:at,change_id:id});
      this.s.txns.push(row(from.id,adj),row(to.id,-adj)); } }
  _hcGate(dry,tick,ok,msg){ if(dry) return; if(!String(this.s.cutover||'').trim()) throw new Error('Saving opens when the last Ledgerly import is done (the cutover date is set). The preview works now. Nothing was saved.'); if(tick&&!ok) throw new Error(msg); }
  _hcRun(o,write){ const s=this.s, keep={positions:s.positions,txns:s.txns,entities:s.entities,callItems:s.callItems,receipts:s.receipts};
    const two=!!o.to, read=()=>two?this._hcRows2(o.inv,o.to,o.deal):this._hcRows(o.inv,o.deal);   /* a change of two investors (option 2) reads and keeps both */
    const rows=read(), lines=this._hcLines(o.deal,o.inv,o.classes), before=this._hcFig(o.inv,o.deal), toBefore=two?this._hcFig(o.to,o.deal):null;
    Object.assign(s,JSON.parse(JSON.stringify(keep))); const id=uid(), me=S.user?.id||null, at=new Date().toISOString();
    try{ write(id,me,at); }catch(e){ Object.assign(s,keep); throw e; }
    const now=read(), diff=this._hcDiff(rows,now), after=this._hcFig(o.inv,o.deal), toAfter=two?this._hcFig(o.to,o.deal):null;
    const out={change_id:id,kind:o.kind,summary:o.summary,reason:String(o.reason).trim(),before,after,entries:this._hcEntries(rows,now,diff),classes:this._hcView(lines,this._hcLines(o.deal,o.inv,o.classes)),warnings:o.warn||[]};
    const P=[s.admin,...this.people()], nm=x=>String((P.find(q=>q.id===x)||{}).full_name||'').trim()||'Investor';
    if(two) Object.assign(out,{investor:nm(o.inv),to_investor:nm(o.to),to_before:toBefore,to_after:toAfter});
    const tail=o.undoes?{undoes:o.undoes}:{};
    if(o.dry){ Object.assign(s,keep); return {...out,saved:false,...tail,change_id:null}; }
    const n=(s.changes||[]).reduce((m,c)=>Math.max(m,c.n),0)+1, pr=P.find(x=>x.id===o.inv)||{};
    (s.changes=s.changes||[]).push({id,n,kind:o.kind,investor_id:o.inv,to_investor_id:o.to||null,investment_id:o.deal,sponsor:pr.sponsor||null,reason:out.reason,summary:o.summary,before,after,to_before:toBefore,to_after:toAfter,entries:out.entries,rows_before:diff.before,rows_after:diff.after,touched:diff.ids,undoes:o.undoes||null,by_profile:me,at});
    return {...out,saved:true,...tail,change_id:id}; }
  _hcNewest(){ const ca=t=>t.created_at||'￿'; return (x,y)=>String(y.date_of_record).localeCompare(String(x.date_of_record))||ca(y).localeCompare(ca(x))||String(y.id).localeCompare(String(x.id)); }
  _hcClass(a,dry){ const s=this.s, r2=x=>Math.round(x*100)/100, r4=x=>Math.round(x*1e4)/1e4; const p=this._hcHolding(a.position);
    if(!['correction','conversion'].includes(a.mode)) throw new Error('Choose a correction (it was always that class) or a conversion (on a date).');
    if(!String(a.reason||'').trim()) throw new Error('Give a reason for the change.');
    if(!p.share_class_id||!p.entity_id) throw new Error('This holding has no class or no account yet. Set them on the holding first.');
    const d=s.inv.find(x=>x.id===p.investment_id), src=s.classes.find(x=>x.id===p.share_class_id)||{}, c=s.classes.find(x=>x.id===a.cls);
    if(!c||c.investment_id!==p.investment_id) throw new Error('That class is not in this deal. The company that hosts the deal adds the class first.');
    if(c.id===src.id) throw new Error('The holding is in that class already.');
    const price=Number(c.unit_price)||0; if(!(price>0)) throw new Error(`The class ${c.name} has no unit price, so its units cannot be worked out. The company that hosts the deal sets the price first.`);
    const acct=(s.entities.find(e=>e.id===p.entity_id)||{}).name||p.entity_name||'';
    const b=this._hcBal().find(x=>x.position_id===p.id)||{}; const C=r2(Number(b.contributed)||0), K=r2(Number(b.capital_balance)||0), U=Number(b.units)||0, CM=Number(p.committed)||0;
    const tg=s.positions.filter(x=>x.investor_id===p.investor_id&&x.investment_id===p.investment_id&&x.share_class_id===c.id&&x.entity_id===p.entity_id).sort((x,y)=>String(x.id).localeCompare(String(y.id)))[0]||null;
    const call=this._hcOpenCall([p.id,tg&&tg.id]); if(call) throw new Error(`The capital call "${call}" is still open on this holding. Change the holding once the call is settled.`);
    const invs=s.txns.filter(t=>t.position_id===p.id&&t.activity==='Investment'&&Number(t.amount)>0&&(!a.entries||a.entries.includes(t.id))).sort(this._hcNewest()).map(t=>t.id);
    let kind, summary, whole=false, A=0, date=todayISO(); const warn=[];
    if(a.mode==='correction'){
      if(s.txns.some(t=>t.position_id===p.id&&['Transfer In','Transfer Out','Conversion From','Conversion To'].includes(t.activity))) throw new Error('This holding has transfers or conversions, so it cannot be corrected to another class. Use a conversion instead.');
      whole=!a.entries&&(a.amount==null||r2(a.amount)===C);
      if(!whole){
        if(a.entries&&a.entries.some(id=>!s.txns.some(t=>t.id===id&&t.position_id===p.id&&t.activity==='Investment'&&Number(t.amount)>0))) throw new Error('Tick investments of this holding only.');
        A=r2(a.amount!=null?Number(a.amount):sum(s.txns.filter(t=>a.entries.includes(t.id)),t=>t.amount));
        if(!(A>0)) throw new Error('The amount must be more than zero.');
        if(A>C) throw new Error(`The amount is more than this holding's contributions (${hcMoney(C)}).`);
        let run=0; for(const id of invs){ const t=s.txns.find(x=>x.id===id); if(run<A&&s.receipts.some(x=>x.txn_id===id)) throw new Error('One of the investments to move is a capital-call receipt. Undo the receipt instead, or tick other investments.'); run+=Number(t.amount); }
        if(run<A) throw new Error('The investments ticked add up to less than the amount.'); }
      kind='class_correction'; summary=`${src.name} → ${c.name} (correction, ${whole?'whole holding':hcMoney(A)}), ${acct}`;
      warn.push({code:'statements',text:'This changes statements already sent: past entries move to the other class. The history keeps the figures from before.'});
    } else {
      if(!(C>0)) throw new Error('This holding has no contributions to convert.');
      A=r2(a.amount!=null?Number(a.amount):C); if(!(A>0)) throw new Error('The amount must be more than zero.');
      if(A>C) throw new Error(`The amount is more than this holding's contributions (${hcMoney(C)}).`);
      date=a.date||todayISO(); if(date>todayISO()) throw new Error('The date cannot be in the future.');
      const first=s.txns.filter(t=>t.position_id===p.id&&['Investment','Transfer In','Conversion To'].includes(t.activity)).map(t=>t.date_of_record).sort()[0];
      if(first&&date<first) throw new Error(`The date is before this holding's first contribution (${first}).`);
      kind='class_conversion'; summary=`${src.name} → ${c.name} (conversion on ${date}, ${hcMoney(A)}), ${acct}`; }
    const tick=!!src.is_1031!==!!c.is_1031;
    if(tick) warn.push({code:'1031',tick:true,text:(c.is_1031?`The holding becomes a 1031 holding (${c.name} is a 1031 class).`:`The holding stops being a 1031 holding (${src.name} is a 1031 class, ${c.name} is not).`)+' Tick the box to confirm.'});
    if(d&&d.shared) warn.push({code:'shared',text:"This deal is shared: the ownership % of the other company's holders in these classes moves too. Their dollars stay."});
    this._hcGate(dry,tick,a.confirm1031,'This change alters 1031 status. Tick the 1031 box to confirm. Nothing was saved.');
    return this._hcRun({kind,inv:p.investor_id,deal:p.investment_id,classes:this._hcClasses(p.investor_id,p.investment_id,c.id),reason:a.reason,summary,warn,dry},(id,me,at)=>{
      const pp=s.positions.find(x=>x.id===p.id); let t2=tg?s.positions.find(x=>x.id===tg.id):null; const mine=s.txns.filter(t=>t.position_id===pp.id);
      if(kind==='class_correction'&&whole&&!t2){   /* in place: the holding becomes the other class */
        pp.share_class_id=c.id; pp.share_class=c.name;
        for(const t of mine) if(!t.batch_id){ if(t.activity==='Investment'&&t.amount!=null) t.units=r4(Number(t.amount)/price); t.change_id=id; }
        for(const x of s.receipts.filter(x=>x.position_id===pp.id)) x.units=r4(Number(x.amount)/price);
      } else if(kind==='class_correction'&&whole){   /* the account holds the other class already: the two holdings become one */
        const ci=new Set(s.callItems.filter(i=>i.position_id===pp.id).map(i=>i.call_id)); if(s.callItems.some(i=>i.position_id===t2.id&&ci.has(i.call_id))) throw new Error('Both holdings have a line in the same capital call, so they cannot become one.');
        for(const t of mine){ t.position_id=t2.id; if(t.activity==='Investment'&&t.amount!=null) t.units=r4(Number(t.amount)/price); if(!t.batch_id) t.change_id=id; }
        for(const i of s.callItems.filter(i=>i.position_id===pp.id)) i.position_id=t2.id;
        for(const x of s.receipts.filter(x=>x.position_id===pp.id)){ x.position_id=t2.id; x.units=r4(Number(x.amount)/price); }
        t2.committed=r2((Number(t2.committed)||0)+(Number(pp.committed)||0)); s.positions=s.positions.filter(x=>x.id!==pp.id);
      } else if(kind==='class_correction'){   /* part: the newest investments first (or the ones ticked); the last one is split */
        if(!t2) t2=this._hcNewPos(pp.investor_id,pp.investment_id,c.id,pp.entity_id,null);
        let left=A; for(const tid of invs){ if(left<=0) break; const t=s.txns.find(x=>x.id===tid), amt=Number(t.amount);
          if(amt<=left){ t.position_id=t2.id; t.units=r4(amt/price); t.change_id=id; left=r2(left-amt); }
          else { const keepA=r2(amt-left), u0=Number(t.units)||0, cb=t.cost_basis==null?null:Number(t.cost_basis);
            t.amount=keepA; t.units=r4(u0*keepA/amt); if(cb!=null) t.cost_basis=r2(cb*keepA/amt); t.change_id=id;
            s.txns.push({id:uid(),position_id:t2.id,activity:'Investment',classification:t.classification||null,date_of_record:t.date_of_record,date_sent:t.date_sent||null,units:r4(left/price),amount:left,cost_basis:cb==null?null:r2(cb-r2(cb*keepA/amt)),
              note:(String(t.note||'').trim()||'Investment')+` (part moved from ${src.name})`,counterparty:t.counterparty||null,source:'portal',created_by:me,created_at:at,change_id:id}); left=0; } }
        this._hcShare(pp,t2,A,C,K,CM,todayISO(),id,me,at);
      } else {   /* conversion: a pair of entries carrying the dollars */
        if(!t2) t2=this._hcNewPos(pp.investor_id,pp.investment_id,c.id,pp.entity_id,date);
        const row=(pid,act,units,note)=>({id:uid(),position_id:pid,activity:act,classification:null,date_of_record:date,date_sent:date,units,amount:A,note,source:'portal',created_by:me,created_at:at,change_id:id});
        s.txns.push(row(pp.id,'Conversion From',A>=C?r4(U):r4(U*A/C),'Converted to '+c.name),row(t2.id,'Conversion To',r4(A/price),'Converted from '+src.name));
        this._hcShare(pp,t2,A,C,K,CM,date,id,me,at); } }); }
  _hcAccount(a,dry){ const s=this.s, r2=x=>Math.round(x*100)/100, r4=x=>Math.round(x*1e4)/1e4; const p=this._hcHolding(a.position), isNew=!!a.newAccount;
    if(!String(a.reason||'').trim()) throw new Error('Give a reason for the change.');
    if((!a.entity)===(!isNew)) throw new Error("Choose one of this investor's accounts, or give a new account.");
    if(!p.share_class_id||!p.entity_id) throw new Error('This holding has no class or no account yet. Set them on the holding first.');
    const src=s.classes.find(x=>x.id===p.share_class_id)||{}, f=s.entities.find(x=>x.id===p.entity_id)||null, fromName=(f&&f.name)||p.entity_name||'';
    let toName, toType=null, toId=null, tg=null;
    if(isNew){ const x=this._hcCheckAcct(p.investor_id,a.newAccount); toName=x.name; toType=x.type; }
    else { const e=s.entities.find(x=>x.id===a.entity&&x.investor_id===p.investor_id); if(!e) throw new Error("Choose one of this investor's accounts."); if(f&&e.id===f.id) throw new Error('The holding is in that account already.');
      toId=e.id; toName=e.name; toType=e.legal_type||null; tg=s.positions.filter(x=>x.investor_id===p.investor_id&&x.investment_id===p.investment_id&&x.share_class_id===p.share_class_id&&x.entity_id===e.id).sort((x,y)=>String(x.id).localeCompare(String(y.id)))[0]||null; }
    const call=this._hcOpenCall([p.id,tg&&tg.id]); if(call) throw new Error(`The capital call "${call}" is still open on this holding. Change the holding once the call is settled.`);
    const b=this._hcBal().find(x=>x.position_id===p.id)||{}; const C=r2(Number(b.contributed)||0), K=r2(Number(b.capital_balance)||0), U=Number(b.units)||0, CM=Number(p.committed)||0;
    if(!(C>0)) throw new Error('This holding has no contributions to move.');
    const A=r2(a.amount!=null?Number(a.amount):C); if(!(A>0)) throw new Error('The amount must be more than zero.');
    if(A>C) throw new Error(`The amount is more than this holding's contributions (${hcMoney(C)}).`);
    const date=a.date||todayISO(); if(date>todayISO()) throw new Error('The date cannot be in the future.');
    const first=s.txns.filter(t=>t.position_id===p.id&&['Investment','Transfer In','Conversion To'].includes(t.activity)).map(t=>t.date_of_record).sort()[0];
    if(first&&date<first) throw new Error(`The date is before this holding's first contribution (${first}).`);
    const warn=[], tick=!!src.is_1031;
    if(tick) warn.push({code:'1031',tick:true,text:`This is a 1031 holding (${src.name}). Moving it to another account can change its 1031 status. Tick the box to confirm.`});
    if((f&&f.legal_type)==='IRA'||toType==='IRA') warn.push({code:'ira',text:'An IRA account is involved. Check with the custodian before moving money into or out of an IRA.'});
    this._hcGate(dry,tick,a.confirm1031,'This moves a 1031 holding. Tick the 1031 box to confirm. Nothing was saved.');
    const summary=`${fromName} → ${toName} (${src.name}, ${hcMoney(A)} on ${date})`;
    return this._hcRun({kind:'account_move',inv:p.investor_id,deal:p.investment_id,classes:this._hcClasses(p.investor_id,p.investment_id,src.id),reason:a.reason,summary,warn,dry},(id,me,at)=>{
      const pp=s.positions.find(x=>x.id===p.id); if(isNew) toId=this._hcAddAcct(pp.investor_id,a.newAccount).id;
      let t2=tg?s.positions.find(x=>x.id===tg.id):null; if(!t2) t2=this._hcNewPos(pp.investor_id,pp.investment_id,src.id,toId,date);
      const um=A>=C?r4(U):r4(U*A/C), row=(pid,act,note)=>({id:uid(),position_id:pid,activity:act,classification:null,date_of_record:date,date_sent:date,units:um,amount:A,note,source:'portal',created_by:me,created_at:at,change_id:id});
      s.txns.push(row(pp.id,'Transfer Out','Moved to '+toName),row(t2.id,'Transfer In','Moved from '+fromName));
      this._hcShare(pp,t2,A,C,K,CM,date,id,me,at); }); }
  /* option 2 (2026-12-11): to another investor of the same company, into one of their accounts or a new one. Transfer Out / Transfer In,
     same class and units; neither investor's entries name the other. The order of the checks is the database's. */
  _hcInvestor(a,dry){ const s=this.s, r2=x=>Math.round(x*100)/100, r4=x=>Math.round(x*1e4)/1e4; const p=this._hcHolding(a.position), isNew=!!a.newAccount, P=[s.admin,...this.people()];
    if(!String(a.reason||'').trim()) throw new Error('Give a reason for the change.');
    const r=P.find(x=>x.id===a.investor); if(!r||r.role!=='investor'||!this._hcMay(r.id,p.investment_id)) throw new Error('Choose another investor of this company.');
    if(r.id===p.investor_id) throw new Error("This is the same investor. Use Other account to move a holding between the investor's own accounts.");
    const g=P.find(x=>x.id===p.investor_id)||{}; if(!g.sponsor||r.sponsor!==g.sponsor) throw new Error('A holding moves only between investors of the same company.');
    if((!a.entity)===(!isNew)) throw new Error("Choose one of that investor's accounts, or give a new account.");
    if(!p.share_class_id||!p.entity_id) throw new Error('This holding has no class or no account yet. Set them on the holding first.');
    const src=s.classes.find(x=>x.id===p.share_class_id)||{}, f=s.entities.find(x=>x.id===p.entity_id)||null, fromName=(f&&f.name)||p.entity_name||'';
    let toName, toType=null, toId=null, tg=null;
    if(isNew){ const nm=String(a.newAccount.name||'').trim().toLowerCase(); if(s.entities.some(e=>e.investor_id===r.id&&String(e.name).toLowerCase()===nm)) throw new Error('That investor already has an account with that name. Choose it from the list instead.');
      const x=this._hcCheckAcct(r.id,a.newAccount); toName=x.name; toType=x.type; }
    else { const e=s.entities.find(x=>x.id===a.entity&&x.investor_id===r.id); if(!e) throw new Error("Choose one of that investor's accounts.");
      toId=e.id; toName=e.name; toType=e.legal_type||null; tg=s.positions.filter(x=>x.investor_id===r.id&&x.investment_id===p.investment_id&&x.share_class_id===p.share_class_id&&x.entity_id===e.id).sort((x,y)=>String(x.id).localeCompare(String(y.id)))[0]||null; }
    let call=this._hcOpenCall([p.id]); if(call) throw new Error(`The capital call "${call}" is still open on this holding. Change the holding once the call is settled.`);
    call=this._hcOpenCall([tg&&tg.id]); if(call) throw new Error(`The capital call "${call}" is still open on that investor's holding in this account. Change the holding once the call is settled.`);
    const b=this._hcBal().find(x=>x.position_id===p.id)||{}; const C=r2(Number(b.contributed)||0), K=r2(Number(b.capital_balance)||0), U=Number(b.units)||0, CM=Number(p.committed)||0;
    if(!(C>0)) throw new Error('This holding has no contributions to move.');
    const A=r2(a.amount!=null?Number(a.amount):C); if(!(A>0)) throw new Error('The amount must be more than zero.');
    if(A>C) throw new Error(`The amount is more than this holding's contributions (${hcMoney(C)}).`);
    const date=a.date||todayISO(); if(date>todayISO()) throw new Error('The date cannot be in the future.');
    const first=s.txns.filter(t=>t.position_id===p.id&&['Investment','Transfer In','Conversion To'].includes(t.activity)).map(t=>t.date_of_record).sort()[0];
    if(first&&date<first) throw new Error(`The date is before this holding's first contribution (${first}).`);
    const giver=String(g.full_name||'').trim()||'Investor', taker=String(r.full_name||'').trim()||'Investor', tick=!!src.is_1031;
    const warn=[{code:'investor',text:`The holding moves to another investor: ${taker}. The change shows on both investors' pages. Past distributions, documents and capital-call lines stay with ${giver}. Neither investor's entries name the other.`}];
    if(tick) warn.push({code:'1031',tick:true,text:`This is a 1031 holding (${src.name}). Moving it to another investor can change its 1031 status. Tick the box to confirm.`});
    if((f&&f.legal_type)==='IRA'||toType==='IRA') warn.push({code:'ira',text:'An IRA account is involved. Check with the custodian before moving money into or out of an IRA.'});
    this._hcGate(dry,tick,a.confirm1031,'This moves a 1031 holding. Tick the 1031 box to confirm. Nothing was saved.');
    const summary=`${giver}: ${fromName} → ${taker}: ${toName} (${src.name}, ${hcMoney(A)} on ${date})`;
    return this._hcRun({kind:'investor_move',inv:p.investor_id,to:r.id,deal:p.investment_id,classes:this._hcClasses(p.investor_id,p.investment_id,src.id),reason:a.reason,summary,warn,dry},(id,me,at)=>{
      const pp=s.positions.find(x=>x.id===p.id); if(isNew) toId=this._hcAddAcct(r.id,a.newAccount).id;
      let t2=tg?s.positions.find(x=>x.id===tg.id):null; if(!t2) t2=this._hcNewPos(r.id,pp.investment_id,src.id,toId,date);
      const um=A>=C?r4(U):r4(U*A/C), row=(pid,act,note)=>({id:uid(),position_id:pid,activity:act,classification:null,date_of_record:date,date_sent:date,units:um,amount:A,note,source:'portal',created_by:me,created_at:at,change_id:id});
      s.txns.push(row(pp.id,'Transfer Out','Transferred to another investor'),row(t2.id,'Transfer In','Transferred from another investor'));
      this._hcShare(pp,t2,A,C,K,CM,date,id,me,at); }); }
  _hcAdd(a,dry){ const s=this.s, r2=x=>Math.round(x*100)/100, r4=x=>Math.round(x*1e4)/1e4, isNew=!!a.newAccount, blank=x=>x==null||x==='';
    if(!a.investor||!a.deal||!this._hcMay(a.investor,a.deal)) throw new Error('Holding not found.');
    if(!String(a.reason||'').trim()) throw new Error('Give a reason for the change.');
    const d=s.inv.find(x=>x.id===a.deal), c=s.classes.find(x=>x.id===a.cls);
    if(!c||c.investment_id!==a.deal) throw new Error('That class is not in this deal. The company that hosts the deal adds the class first.');
    if((!a.entity)===(!isNew)) throw new Error("Choose one of this investor's accounts, or give a new account.");
    const A=blank(a.amount)?null:r2(Number(a.amount)); if(A==null||!(A>0)) throw new Error('The amount must be more than zero.');
    if(!blank(a.units)&&Number(a.units)<0) throw new Error('The units cannot be below zero.');
    const price=Number(c.unit_price)||0; if(blank(a.units)&&!(price>0)) throw new Error(`The class ${c.name} has no unit price. Give the units.`);
    const units=blank(a.units)?r4(A/price):r4(Number(a.units)), date=a.date||todayISO(), sent=a.dateSent||date;
    if(date>todayISO()||sent>todayISO()) throw new Error('The date cannot be in the future.');
    const commit=r2(blank(a.commitment)?A:Number(a.commitment)); if(commit<0) throw new Error('The commitment cannot grow by less than zero.');
    let toName, toId=null, tg=null;
    if(isNew) toName=this._hcCheckAcct(a.investor,a.newAccount).name;
    else { const e=s.entities.find(x=>x.id===a.entity&&x.investor_id===a.investor); if(!e) throw new Error("Choose one of this investor's accounts."); toId=e.id; toName=e.name;
      tg=s.positions.filter(x=>x.investor_id===a.investor&&x.investment_id===a.deal&&x.share_class_id===c.id&&x.entity_id===e.id).sort((x,y)=>String(x.id).localeCompare(String(y.id)))[0]||null; }
    const call=this._hcOpenCall([tg&&tg.id]); if(call) throw new Error(`The capital call "${call}" is still open on this holding. Record the money as a receipt of that call instead.`);
    const warn=d&&d.shared?[{code:'shared',text:"This deal is shared: the ownership % of the other company's holders in this class moves too. Their dollars stay."}]:[];
    this._hcGate(dry,false,true,'');
    const summary=`New investment: ${hcMoney(A)} in ${c.name}, ${toName} on ${date}`;
    return this._hcRun({kind:'add_investment',inv:a.investor,deal:a.deal,classes:this._hcClasses(a.investor,a.deal,c.id),reason:a.reason,summary,warn,dry},(id,me,at)=>{
      if(isNew) toId=this._hcAddAcct(a.investor,a.newAccount).id; let t2=tg?s.positions.find(x=>x.id===tg.id):null; if(!t2) t2=this._hcNewPos(a.investor,a.deal,c.id,toId,date);
      s.txns.push({id:uid(),position_id:t2.id,activity:'Investment',classification:null,date_of_record:date,date_sent:sent,units,amount:A,note:String(a.note||'').trim()||'Additional investment',source:'portal',created_by:me,created_at:at,change_id:id});
      if(commit!==0) t2.committed=r2((Number(t2.committed)||0)+commit); }); }
  _hcEntry(a,dry){ const s=this.s, r2=x=>Math.round(x*100)/100, r4=x=>Math.round(x*1e4)/1e4; const t=s.txns.find(x=>x.id===a.entry); if(!t) throw new Error('Holding not found.'); const p=this._hcHolding(t.position_id);
    if(!String(a.reason||'').trim()) throw new Error('Give a reason for the change.');
    const d=s.inv.find(x=>x.id===p.investment_id)||{};
    if(!['Investment','Dividend'].includes(t.activity)) throw new Error('Only an investment or a distribution can be corrected here.');
    if(t.batch_id) throw new Error('This entry is part of a distribution posted for the whole deal. The company that hosts the deal removes it and posts it again.');
    if(s.receipts.some(x=>x.txn_id===t.id)) throw new Error('This entry is a capital-call receipt. Undo the receipt instead.');
    if(t.activity==='Dividend'&&d.shared&&!isTop(S.user)) throw new Error('This deal is shared with the other company. Only a top owner corrects its distributions.');
    const call=this._hcOpenCall([p.id]); if(call) throw new Error(`The capital call "${call}" is still open on this holding. Change the holding once the call is settled.`);
    const A=r2(a.amount!=null&&a.amount!==''?Number(a.amount):Number(t.amount)), date=a.date||t.date_of_record, sent=a.dateSent||t.date_sent||null;
    if(!(A>0)) throw new Error('The amount must be more than zero.');
    if(date>todayISO()||(sent&&sent>todayISO())) throw new Error('The date cannot be in the future.');
    if(t.activity==='Dividend'){ const first=s.txns.filter(x=>x.position_id===p.id&&['Investment','Transfer In','Conversion To'].includes(x.activity)).map(x=>x.date_of_record).sort()[0];
      if(first&&date<first) throw new Error(`The date is before this holding's first contribution (${first}).`); }
    if(A===r2(Number(t.amount))&&date===t.date_of_record&&sent===(t.date_sent||null)) throw new Error('Nothing to change: the amount and the dates are the same.');
    const units=t.activity==='Investment'&&Number(t.amount)>0?r4(Number(t.units)*A/Number(t.amount)):Number(t.units)||0;
    const parts=[A!==r2(Number(t.amount))?`${hcMoney(t.amount)} → ${hcMoney(A)}`:null,date!==t.date_of_record?`date ${t.date_of_record} → ${date}`:null,sent!==(t.date_sent||null)?`date sent ${t.date_sent||'none'} → ${sent||'none'}`:null].filter(Boolean);
    const summary=`${t.activity==='Dividend'?'Distribution':'Investment'} of ${t.date_of_record} corrected: ${parts.join(', ')}`;
    const warn=[{code:'statements',text:'This changes statements already sent. The history keeps the figures from before.'}];
    if(d.shared&&t.activity==='Investment'&&units!==(Number(t.units)||0)) warn.push({code:'shared',text:"This deal is shared: the ownership % of the other company's holders in this class moves too. Their dollars stay."});
    this._hcGate(dry,false,true,'');
    return this._hcRun({kind:'entry_correction',inv:p.investor_id,deal:p.investment_id,classes:this._hcClasses(p.investor_id,p.investment_id,null),reason:a.reason,summary,warn,dry},id=>{
      Object.assign(s.txns.find(y=>y.id===t.id),{amount:A,units,date_of_record:date,date_sent:sent,change_id:id});
      const b=this._hcBal().find(y=>y.position_id===p.id); if(b&&(Number(b.contributed)<0||Number(b.units)<0)) throw new Error('This would take the holding below zero (contributions or units). Nothing was saved.'); }); }
  _hcRestore(rb,ra){ const s=this.s, ids=a=>new Set((a||[]).map(r=>r.id)), cl=x=>JSON.parse(JSON.stringify(x));
    const rbT=ids(rb.transactions), raT=ids(ra.transactions), rbP=ids(rb.positions), raP=ids(ra.positions), rbE=ids(rb.entities), raE=ids(ra.entities);
    s.txns=s.txns.filter(t=>!(raT.has(t.id)&&!rbT.has(t.id)));
    for(const e of rb.entities||[]) if(!raE.has(e.id)&&!s.entities.some(x=>x.id===e.id)) s.entities.push(cl(e));
    for(const p of rb.positions||[]) if(!raP.has(p.id)&&!s.positions.some(x=>x.id===p.id)) s.positions.push(cl(p));
    const put=(arr,rows)=>{ for(const r of rows||[]){ const i=arr.findIndex(x=>x.id===r.id); if(i>=0) arr[i]=cl(r); } };
    put(s.positions,rb.positions); put(s.txns,rb.transactions); put(s.callItems,rb.capital_call_items); put(s.receipts,rb.capital_call_receipts);
    for(const t of rb.transactions||[]) if(!s.txns.some(x=>x.id===t.id)) s.txns.push(cl(t));
    s.positions=s.positions.filter(p=>!(raP.has(p.id)&&!rbP.has(p.id)));
    const used=id=>s.positions.some(p=>p.entity_id===id)||s.docs.some(d=>d.entity_id===id)||s.access.some(a=>a.entity_id===id)||s.inv.some(i=>i.fund_entity_id===id);
    s.entities=s.entities.filter(e=>!(raE.has(e.id)&&!rbE.has(e.id)&&!used(e.id))); }
  _hcUndo(cid,reason,dry){ const H=this.s.changes||[], c=H.find(x=>x.id===cid), two=!!(c&&c.to_investor_id);
    if(!c||!this._hcMay(c.investor_id,c.investment_id)||(two&&!this._hcMay(c.to_investor_id,c.investment_id))) throw new Error('Change not found.');
    if(!String(reason||'').trim()) throw new Error('Give a reason for the undo.');
    if(c.kind==='undo') throw new Error('An undo cannot be undone. Make a new change instead.');
    if(H.some(u=>u.undoes===c.id)) throw new Error('This change was undone already.');
    const T=new Set(c.touched), later=H.filter(x=>x.n>c.n&&x.kind!=='undo'&&x.touched.some(i=>T.has(i))&&!H.some(u=>u.undoes===x.id)).sort((a,b)=>b.n-a.n)[0];
    if(later) throw new Error(`Undo the later change first: "${later.summary}" of ${String(later.at).slice(0,10)}.`);
    const now=two?this._hcRows2(c.investor_id,c.to_investor_id,c.investment_id):this._hcRows(c.investor_id,c.investment_id), bad=hcChangedSince(c.rows_before,c.rows_after,now);
    if(bad) throw new Error(`Since this change, the holding was changed in another way (${bad}). Nothing was undone. Make a new change instead.`);
    const classes=[...new Set([...(c.rows_before.positions||[]),...(c.rows_after.positions||[]),...(now.positions||[])].map(p=>p.share_class_id).filter(Boolean))];
    return this._hcRun({kind:'undo',inv:c.investor_id,to:c.to_investor_id||null,deal:c.investment_id,classes,reason,summary:'Undo: '+c.summary,warn:[],dry,undoes:c.id},()=>this._hcRestore(c.rows_before,c.rows_after)); }
  _hcDo(kind,a,dry){ if(kind==='class') return this._hcClass(a,dry); if(kind==='account') return this._hcAccount(a,dry); if(kind==='add') return this._hcAdd(a,dry); if(kind==='entry') return this._hcEntry(a,dry); if(kind==='investor') return this._hcInvestor(a,dry); throw new Error('Unknown change.'); }
  async previewHoldingChange(kind,a){ return this._hcDo(kind,a,true); }
  async saveHoldingChange(kind,a){ return this._hcDo(kind,a,false); }
  async previewUndoChange(id,reason){ return this._hcUndo(id,reason,true); }
  async undoHoldingChange(id,reason){ return this._hcUndo(id,reason,false); }
  async holdingChanges(investor){ if(!S.user||!isStaff(S.user.role)) return []; return (this.s.changes||[]).filter(c=>!investor||c.investor_id===investor||c.to_investor_id===investor).map(({rows_before,rows_after,...c})=>c).sort((a,b)=>b.n-a.n); }   /* read by the investor's company team and top owners; never by investors. A move between two investors shows on both pages */
  async investorMove(){ return true; }   /* option 2: Change → Other investor (the demo has it; live, once its database step is applied) */
  /* ---- Wave D (2026-12-10): forms to sign, bank forms and investors' requests. The same rules, refusals and answers as the database
     functions (form_recipients_preview, create_form_request, form_set_blank, form_open, form_file_signed, form_mark_returned, form_close,
     change_request_done; form_mailing and doc_mailing for who gets an email; change_request_add) and as the sign-in function's actions
     (send_form, form_reminder, new_document_email, request_change, open_bank_form, delete_bank_form). Emails are counted in this.s.mail,
     never sent. The helpers are plain functions, so the wrapper does not take them for writes. ---- */
  async waveD(){ return true; }
  async formRequests(){ return this.s.forms.slice().sort((a,b)=>String(b.created_at).localeCompare(String(a.created_at))||String(a.id).localeCompare(String(b.id))); }
  async formSlots(uid){ return this.s.slots.filter(x=>!uid||x.investor_id===uid).sort((a,b)=>String(a.id).localeCompare(String(b.id))); }
  async changeRequests(uid){ return this.s.creqs.filter(c=>!uid||c.investor_id===uid).sort((a,b)=>String(b.created_at).localeCompare(String(a.created_at))); }
  _fAll(){ return [this.s.admin,...this.people()]; }
  _fSide(sp){ const u=S.user; if(isTop(u)) return SIDES.includes(sp)?sp:null; return u&&canEditRole(u.role)&&u.sponsor&&(sp==null||sp===u.sponsor)?u.sponsor:null; }   /* form_side */
  _fDeals(){ const u=S.user; return new Set(this.s.inv.filter(i=>u&&isStaff(u.role)&&(isTop(u)||(!!u.sponsor&&(i.shared||i.host===u.sponsor)))).map(i=>i.id)); }   /* staff_deal_ids */
  _fAudience(side,a){ const s=this.s, kind=a&&a.kind; let deal=null, cls=null, ids=null;   /* form_audience: one company's investors, never blocked */
    if(!['all','deal','class','chosen'].includes(kind)) throw new Error('Choose who gets the form: all investors, the holders of a deal or a class, or chosen investors.');
    if(kind==='class'){ const c=s.classes.find(x=>x.id===a.share_class_id); deal=c?c.investment_id:null; cls=c?c.id:null; if(!deal||!this._fDeals().has(deal)) throw new Error('Class not found.'); }
    if(kind==='deal'){ deal=a.investment_id||null; if(!deal||!this._fDeals().has(deal)) throw new Error('Deal not found.'); }
    if(kind==='chosen'){ if(!Array.isArray(a.investors)||!a.investors.length) throw new Error('Choose at least one investor.'); ids=new Set(a.investors);
      for(const id of ids){ const p=this._fAll().find(x=>x.id===id); if(!p||p.role!=='investor'||p.sponsor!==side) throw new Error('Investor not found.'); } }
    const own=id=>new Set(s.entities.filter(e=>e.investor_id===id).map(e=>e.id));
    return this._fAll().filter(p=>p.role==='investor'&&p.sponsor===side&&p.portal_status!=='Blocked'&&(kind==='all'||(kind==='chosen'&&ids.has(p.id))
      ||((kind==='deal'||kind==='class')&&s.positions.some(x=>x.investment_id===deal&&(kind==='deal'||x.share_class_id===cls)&&(x.investor_id===p.id||own(p.id).has(x.entity_id))))))
      .sort((x,y)=>String(x.id).localeCompare(String(y.id))); }
  _fLogin(p){ return !!p&&!!p.auth_user_id&&!!p.email; }
  async formPreview(aud,sp){ const side=this._fSide(sp); if(!side) throw new Error('Only owners and admins send forms.'); const r=this._fAudience(side,aud), w=r.filter(p=>this._fLogin(p)).length;
    return {company:side,recipients:r.length,with_login:w,without_login:r.length-w}; }
  async _form(a,dry){ const s=this.s, side=this._fSide(a.sponsor), aud=a.audience||{}; if(!side) throw new Error('Only owners and admins send forms.');
    const title=String(a.title||'').trim(); if(!title) throw new Error('Give the form a title.');
    if(!FORM_KIND[a.kind]) throw new Error('Choose the kind of form.');
    const url=String(a.docusign||'').trim()||null; if(url&&!/^https:\/\/[^\s<>"]+$/.test(url)) throw new Error('The DocuSign link must start with https://.');
    if(a.kind==='bank_form'&&url) throw new Error('A bank form comes back as a file, not through DocuSign.');
    if(a.due&&a.due<todayISO()) throw new Error('The due date is in the past.');
    const who=this._fAudience(side,aud); if(!who.length) throw new Error('Nobody would get this form.');
    let deal=null, cls=null; if(aud.kind==='class'){ cls=aud.share_class_id; deal=(s.classes.find(c=>c.id===cls)||{}).investment_id||null; }
    else if(aud.investment_id){ deal=aud.investment_id; if(!this._fDeals().has(deal)) throw new Error('Deal not found.'); }
    const w=who.filter(p=>this._fLogin(p)).length; if(dry) return {request_id:null,company:side,recipients:who.length,with_login:w,saved:false};
    const id=uid(); s.forms.unshift({id,sponsor:side,title,kind:a.kind,message:String(a.message||'').trim()||null,due_on:a.due||null,docusign_url:url,blank_path:null,audience:aud.kind,investment_id:deal,share_class_id:cls,created_by:S.user.id,created_at:new Date().toISOString(),closed_at:null,closed_by:null});
    for(const p of who) s.slots.push({id:uid(),request_id:id,investor_id:p.id,status:'not_yet',opened_at:null,returned_at:null,marked_by:null,marked_at:null,mark_note:null,emailed_at:null,reminders:0,last_reminded_at:null,document_id:null});
    return {request_id:id,company:side,recipients:who.length,with_login:w,saved:true}; }
  async previewForm(a){ return this._form(a,true); }
  async createForm(a){ return this._form(a,false); }
  _fAdmin(id){ const q=this.s.forms.find(x=>x.id===id), u=S.user; if(!q||!(u&&canEditRole(u.role)&&(isTop(u)||q.sponsor===u.sponsor))) throw new Error('Form not found.'); return q; }   /* form_request_for_admin */
  async setFormBlank(id,file){ if(file) pdfCheck(file); const q=this._fAdmin(id); if(q.closed_at) throw new Error('This form is closed.');
    q.blank_path=`forms/${q.id}/${Date.now()}-${safeName(file?file.name:'form.pdf')}`; return {request_id:q.id,blank_path:q.blank_path}; }
  async formBlankUrl(){ return null; }
  async formOpen(slot){ const x=this.s.slots.find(y=>y.id===slot), u=S.user; if(!x||!u||isStaff(u.role)||x.investor_id!==u.id) throw new Error('Form not found.');
    const was=x.status; if(was==='not_yet') Object.assign(x,{status:'opened',opened_at:new Date().toISOString()}); return {recipient_id:x.id,status:was==='not_yet'?'opened':was}; }
  async formFileSigned(slot,file){ const s=this.s, u=S.user, x=s.slots.find(y=>y.id===slot), q=x&&s.forms.find(f=>f.id===x.request_id); if(file) pdfCheck(file);
    const adm=!!q&&!!u&&canEditRole(u.role)&&(isTop(u)||q.sponsor===u.sponsor);
    if(!x||!(adm||(!!u&&!isStaff(u.role)&&x.investor_id===u.id))) throw new Error('Form not found.');
    if(['returned','marked_returned'].includes(x.status)) throw new Error('This form was returned already.');
    if(q.closed_at&&!adm) throw new Error('This form is closed.');
    const d={id:uid(),title:(q.title+' (signed)').slice(0,200),category:q.kind==='ppm_subscription'?'Subscription':q.kind==='bank_form'?'Bank Form':'Other',period:null,investment_id:q.investment_id,investor_id:x.investor_id,entity_id:null,sponsor:null,
      storage_path:(q.kind==='bank_form'?x.investor_id+'/':'returns/'+x.id+'/')+Date.now()+'-'+safeName(file?file.name:'signed.pdf'),published_on:todayISO()};
    s.docs.unshift(d); Object.assign(x,{status:'returned',returned_at:new Date().toISOString(),document_id:d.id}); return {recipient_id:x.id,status:'returned',document_id:d.id}; }
  async formMarkReturned(slot,note){ const x=this.s.slots.find(y=>y.id===slot); if(!x) throw new Error('Form not found.'); this._fAdmin(x.request_id);
    if(['returned','marked_returned'].includes(x.status)) throw new Error('This form was returned already.');
    Object.assign(x,{status:'marked_returned',marked_by:S.user.id,marked_at:new Date().toISOString(),mark_note:String(note||'').slice(0,500).trim()||null}); return {recipient_id:x.id,status:'marked_returned'}; }
  async formClose(id){ const q=this._fAdmin(id); if(q.closed_at) throw new Error('This form is closed already.'); Object.assign(q,{closed_at:new Date().toISOString(),closed_by:S.user.id}); return {request_id:q.id,closed:true}; }
  async changeRequestDone(id){ const c=this.s.creqs.find(x=>x.id===id), u=S.user, p=c&&this._fAll().find(x=>x.id===c.investor_id);
    if(!c||!(u&&canEditRole(u.role)&&p&&(isTop(u)||p.sponsor===u.sponsor))) throw new Error('Request not found.');
    if(c.status==='done') throw new Error('This request is done already.'); Object.assign(c,{status:'done',done_by:u.id,done_at:new Date().toISOString()}); return {request_id:c.id,status:'done'}; }
  /* the sign-in function's side: who is emailed (form_mailing, doc_mailing), counted here instead of sent */
  _mailOk(p){ return this._fLogin(p)&&p.portal_status!=='Blocked'; }
  _mail(kind,to,o){ this.s.mail.n++; this.s.mail.log.push({kind,to,at:new Date().toISOString(),...o}); }
  _teamOnly(){ const u=S.user; if(!u||!canEditRole(u.role)) throw new Error(u&&u.role==='viewer'?'View-only accounts cannot make changes.':'Team members only.'); return u; }
  _fMail(id,slot,reminder,onStep){ const s=this.s, u=this._teamOnly(), q=s.forms.find(f=>f.id===id);
    if(!q||!SIDES.includes(q.sponsor)||!(isTop(u)||q.sponsor===u.sponsor)) throw new Error('Form not found.');
    if(q.closed_at) throw new Error('This form is closed.');
    if(!q.blank_path&&!q.docusign_url) throw new Error('Upload the blank form or add a DocuSign link first. Nothing was sent.');
    const P=by(this._fAll(),'id'), day=Date.now()-86400e3, now=new Date().toISOString();
    const rows=s.slots.filter(x=>x.request_id===q.id&&(!reminder||!slot||x.id===slot)&&this._mailOk(P[x.investor_id])&&P[x.investor_id].sponsor===q.sponsor
      &&(reminder?['not_yet','opened'].includes(x.status)&&(!x.last_reminded_at||Date.parse(x.last_reminded_at)<day):!x.emailed_at)).sort((a,b)=>String(a.id).localeCompare(String(b.id)));
    for(const x of rows){ this._mail(reminder?'form_reminder':'form_request',x.investor_id,{request_id:q.id}); if(reminder) Object.assign(x,{reminders:(x.reminders||0)+1,last_reminded_at:now}); else x.emailed_at=now; }
    if(onStep) onStep(rows.length,0); return {sent:rows.length,failed:0,reason:null}; }
  async sendForm(id,onStep){ return this._fMail(id,null,false,onStep); }
  async formReminder(id,slot,onStep){ return this._fMail(id,slot||null,true,onStep); }
  /* may the caller change this document? (the documents update rule, as doc_may_write asks it) */
  _docMayWrite(d){ const u=S.user; if(!d||!u||!canEditRole(u.role)) return false; const top=isTop(u), P=by(this._fAll(),'id');
    if(d.investment_id&&!this._fDeals().has(d.investment_id)) return false;
    if(d.investor_id||d.entity_id){ const inv=d.entity_id?(this.s.entities.find(e=>e.id===d.entity_id)||{}).investor_id:d.investor_id; return top||(!!P[inv]&&P[inv].sponsor===u.sponsor); }
    const i=this.s.inv.find(x=>x.id===d.investment_id); return top||d.sponsor===u.sponsor||(!d.sponsor&&!d.hidden&&!!i&&i.host===u.sponsor); }
  _docMailing(d,side){ const s=this.s; if(!d||d.hidden||d.category==='Bank Form') return []; const i=d.investment_id?s.inv.find(x=>x.id===d.investment_id):null;
    if((i&&viewOf(i)!=='full')||(d.sponsor&&d.sponsor!==side)) return [];
    return this._fAll().filter(p=>p.role==='investor'&&p.sponsor===side&&this._mailOk(p)).filter(p=>{ const acc=new Set([...s.entities.filter(e=>e.investor_id===p.id).map(e=>e.id),...s.access.filter(a=>a.profile_id===p.id).map(a=>a.entity_id)]);
      return d.investor_id===p.id||(!!d.entity_id&&acc.has(d.entity_id))||(!d.investor_id&&!d.entity_id&&!d.investment_id&&d.sponsor===p.sponsor)
        ||(!d.investor_id&&!d.entity_id&&!!d.investment_id&&s.positions.some(x=>x.investment_id===d.investment_id&&(x.investor_id===p.id||(!!x.entity_id&&acc.has(x.entity_id))))); })
      .sort((a,b)=>String(a.id).localeCompare(String(b.id))); }
  async newDocumentEmail(docId,sp,onStep){ const u=this._teamOnly(), d=this.s.docs.find(x=>x.id===docId);
    if(!d||!this._docMayWrite(d)) throw new Error('Document not found.');
    if(d.category==='Bank Form') throw new Error('Bank forms are not announced by email.');
    if(d.hidden) throw new Error('This document is hidden from investors, so nobody is told.');
    const side=isTop(u)?(SIDES.includes(sp)?sp:null):(SIDES.includes(u.sponsor)?u.sponsor:null); if(!side) throw new Error("Say which company's investors to tell: NWC or Kestrel.");
    const rows=this._docMailing(d,side); for(const p of rows) this._mail('new_document',p.id,{document_id:d.id}); if(onStep) onStep(rows.length,0); return {sent:rows.length,failed:0,reason:null}; }
  async requestChange(text){ const s=this.s, u=S.user; if(!u||u.role!=='investor') throw new Error('Only investors send requests.');
    const t=typeof text==='string'?text:'', body=t.replace(/^[ \t\r\n]+|[ \t\r\n]+$/g,''); if(!body) throw new Error('Write what should change.');
    if(t.length>4000) throw new Error('Please keep it under 4,000 characters.');
    if(s.creqs.filter(c=>c.investor_id===u.id&&Date.parse(c.created_at)>Date.now()-86400e3).length>=5) throw new Error('You sent 5 requests today. Please try again tomorrow, or email investor relations.');
    const c={id:uid(),investor_id:u.id,sponsor:u.sponsor||null,body,created_at:new Date().toISOString(),emailed_at:null,status:'open',done_by:null,done_at:null}; s.creqs.unshift(c);
    if(!SIDES.includes(u.sponsor)) return {ok:true,emailed:false};
    this._mail('change_request',null,{request_id:c.id,side:u.sponsor}); c.emailed_at=c.created_at; return {ok:true,emailed:true}; }
  /* a bank form: read by the investor (their own, or their own account's), owners and admins of the investor's company, top owners */
  _bankReader(d){ const u=S.user; if(!u||!d) return false; if(isTop(u)) return true; const inv=d.entity_id?(this.s.entities.find(e=>e.id===d.entity_id)||{}).investor_id:d.investor_id;
    if(canEditRole(u.role)){ const p=this._fAll().find(x=>x.id===inv); return !!p&&p.sponsor===u.sponsor; } return !isStaff(u.role)&&inv===u.id; }
  async openBankForm(docId){ const d=this.s.docs.find(x=>x.id===docId); if(!d||d.category!=='Bank Form'||!d.storage_path||!this._bankReader(d)) throw new Error('Document not found.');
    this.s.opens.push({id:uid(),document_id:d.id,profile_id:S.user.id,viewed_as:S.viewAs?S.viewAs.id:null,opened_at:new Date().toISOString()}); return {url:null}; }
}

class SupabaseAPI {
  constructor(){ this.sb=supabase.createClient(CFG.supabaseUrl,CFG.supabaseAnonKey); }
  q(r){ if(r.error) throw r.error; return r.data; }
  /* Supabase returns at most 1,000 rows per request — page through everything. build() must return a fresh, ordered query. */
  async all(build){ const first=await build().range(0,999); if(first.error) throw first.error; const out=[...first.data]; if(out.length<1000) return out;
    for(let from=1000;;from+=8000){ const pages=await Promise.all(Array.from({length:8},(_,i)=>build().range(from+i*1000,from+i*1000+999))); for(const r of pages){ if(r.error) throw r.error; out.push(...r.data); if(r.data.length<1000) return out; } } }  /* 8 pages at a time: the 15k-row ledger arrives in 3 round trips instead of 16 */
  async session(){ const {data}=await this.sb.auth.getSession(); return data.session; }
  /* does the server still know this browser's session? getSession() only reads what the browser kept (2026-12-09).
     False only when the server says no (gone, unknown login, bad token); Supabase Auth then clears it here as well.
     A network error, a busy server (429) or a server error counts as "still fine": nobody is signed out for a hiccup. */
  async checkSession(){ try{ const {error}=await this.sb.auth.getUser(); if(!error) return true; const st=Number(error.status)||0; return !(error.name==='AuthSessionMissingError'||(st>=400&&st<500&&st!==429)); }catch(_){ return true; } }
  /* email + password (2026-11-29). The invitation / setup link is still an email link (sent by the team or, for a login
     that has not finished setup, from the sign-in page); after setup only the password signs anyone in. */
  async signIn(email,password){
    email=email.trim().toLowerCase();
    /* one email, both portals (2026-12-14): a person with an investor record at each company has a login for each. The NWC
       login has the plain address; the Kestrel login a stand-in, name+kestrel@domain (the sign-in function sets it). The person
       types the plain email on both sites: the Kestrel site tries the stand-in first. Each login has its own password. */
    let error=null; const at=email.lastIndexOf('@'), busy=e=>!!e&&(e.status===429||e.status>=500||/rate limit|too many/i.test(e.message||''));
    if(SIDE==='Kestrel'&&at>0&&!email.slice(0,at).endsWith('+kestrel')){
      ({error}=await this.sb.auth.signInWithPassword({email:email.slice(0,at)+'+kestrel'+email.slice(at),password}));
      if(error&&!busy(error)) ({error}=await this.sb.auth.signInWithPassword({email,password})); }
    else ({error}=await this.sb.auth.signInWithPassword({email,password}));
    if(error){ if(error.status===429||/rate limit|too many/i.test(error.message)) throw new Error('Too many attempts. Please wait a few minutes and try again.');
      if(error.status>=500) throw new Error('Sign-in is temporarily unavailable. Please try again in a few minutes, or email '+IR_EMAIL+'.');
      throw new Error('That email and password do not match. Forgot your password? Use the link below.'); }   /* same words for an unknown address and a wrong password */
    return {ok:true};
  }
  async signOut(){ await this.sb.auth.signOut({scope:'local'}); }   /* this browser only (2026-12-09): the default 'global' also ended the person's sessions on their other devices and on the other company's site. Block and Send setup link still end every session on the server */
  async setupLink(email){ return this.adminUsers({action:'setup_link_public',side:SIDE,email:String(email||'').trim().toLowerCase()}); }
  async sendLink(profile_id){ return this.adminUsers({action:'send_setup_link',profile_id}); }
  async setCredentials(p){ return this.adminUsers({action:'set_credentials',...p}); }
  async recoveryQuestions(email){ return this.adminUsers({action:'recovery_questions',side:SIDE,email:String(email||'').trim().toLowerCase()}); }
  async recover(p){ return this.adminUsers({action:'recover',...p,side:SIDE,email:String(p.email||'').trim().toLowerCase()}); }
  async recentSignins(){ const {data,error}=await this.sb.rpc('my_recent_signins'); if(error) throw error; return data||[]; }
  /* v3: the profile is linked to the login by auth_user_id (profiles exist before any login does) */
  async profile(){ const s=await this.session(); const r=await this.sb.from('profiles').select('*').eq('auth_user_id',s.user.id).maybeSingle(); if(r.error) throw r.error; if(!r.data) throw new Error('Your login is not linked to an investor record yet. Please contact '+IR_EMAIL+'.'); return r.data; }
  async updateProfile(id,p){ return this.q(await this.sb.from('profiles').update(p).eq('id',id).select().single()); }
  async investments(){ return this.q(await this.sb.from('investments').select('*').order('sort_order').order('name')); }
  async classes(){ return this.all(()=>this.sb.from('share_classes').select('*').order('id')); }
  /* own rows plus any entity shared with this person (entity_access). RLS enforces the same rule server-side. */
  async sharedIds(uid){ const {data,error}=await this.sb.from('entity_access').select('entity_id').eq('profile_id',uid); if(error) throw error; return (data||[]).map(r=>r.entity_id); }
  mineFilter(uid,ids,col){ return ids.length?`${col}investor_id.eq.${uid},${col}entity_id.in.(${ids.join(',')})`:`${col}investor_id.eq.${uid}`; }
  async entities(uid){ if(!uid) return this.all(()=>this.sb.from('entities').select('*').order('name').order('id')); const ids=await this.sharedIds(uid); return this.all(()=>this.sb.from('entities').select('*').or(ids.length?`investor_id.eq.${uid},id.in.(${ids.join(',')})`:`investor_id.eq.${uid}`).order('name').order('id')); }
  async balances(uid){ if(!uid) return this.all(()=>this.sb.from('position_balances').select('*').order('position_id')); const ids=await this.sharedIds(uid); return this.all(()=>this.sb.from('position_balances').select('*').or(this.mineFilter(uid,ids,'')).order('position_id')); }
  async transactions(uid){ const ids=await this.sharedIds(uid); return this.all(()=>this.sb.from('transactions').select('*,position:positions!inner(investor_id,entity_id)').or(this.mineFilter(uid,ids,''),{referencedTable:'position'}).order('date_of_record',{ascending:false}).order('id')); }
  async fundHoldings(fund){ const {data,error}=await this.sb.rpc('fund_holdings',{fund}); if(error) throw error; return data||[]; }
  async transactionsAll(){ return this.all(()=>this.sb.from('transactions').select('*').order('date_of_record').order('id')); }
  async transactionsForPositions(ids){ if(!ids.length) return []; return this.all(()=>this.sb.from('transactions').select('*').in('position_id',ids).order('date_of_record').order('id')); }
  async registrationOpen(){ const {data,error}=await this.sb.rpc('registration_open',{site:SIDE}); return !error&&data===true; }
  async registrationInfo(){ const {data,error}=await this.sb.rpc('registration_info',{site:SIDE}); return error||!data?{open:false,blurb:''}:data; }
  async register(r){ this.q(await this.sb.from('registrations').insert({...r,sponsor:SIDE})); }   /* a request made on this site goes to this site's company */
  async registrations(){ return this.all(()=>this.sb.from('registrations').select('*').order('created_at',{ascending:false}).order('id')); }
  async updateRegistration(id,f){ this.q(await this.sb.from('registrations').update(f).eq('id',id)); }
  async logOpen(document_id){ const r=await this.sb.from('document_opens').insert({document_id,profile_id:S.user.id,viewed_as:S.viewAs?S.viewAs.id:null,user_agent:(navigator.userAgent||'').slice(0,200)}); if(r.error) console.warn('open not logged',r.error.message); }
  async documentOpens(){ return this.all(()=>this.sb.from('document_opens').select('*').order('opened_at',{ascending:false}).order('id')); }
  async capitalCalls(uid){ const [calls,items]=await Promise.all([this.all(()=>this.sb.from('capital_calls').select('*').order('due_date',{ascending:false}).order('id')),this.all(()=>this.sb.from('capital_call_items').select('*').order('id'))]); return calls.map(c=>({...c,items:items.filter(i=>i.call_id===c.id)})).filter(c=>c.items.length||!uid); }
  /* ---- postings for a whole deal: one database function each. p_dry_run true = the preview: the split for every holder of the deal, nothing written.
     The answer carries this company's lines, and the other company's part as a count and a total. ---- */
  async _distribution(a,dry){ return this.q(await this.sb.rpc('post_deal_distribution',{p_deal:a.deal,p_class:a.cls||null,p_total:Number(a.total),p_kind:a.kind,p_date_of_record:a.date_of_record,p_date_sent:a.date_sent||null,p_note:a.note||null,p_dry_run:!!dry})); }
  async previewDistribution(a){ return this._distribution(a,true); }
  async postDistribution(a){ return this._distribution(a,false); }
  async deleteDistributionBatch(batch){ return this.q(await this.sb.rpc('delete_distribution_batch',{p_batch:batch})); }
  async _call(a,dry){ return this.q(await this.sb.rpc('issue_capital_call',{p_deal:a.investment_id,p_class:a.cls&&a.cls!=='all'?a.cls:null,p_title:a.title,p_call_date:a.call_date||null,p_due_date:a.due_date||null,p_basis:a.basis,p_value:Number(a.value),p_note:a.note||null,p_document:a.document_id||null,
    p_new_class:a.new_class?{name:a.class_name,unit_price:a.unit_price===''||a.unit_price==null?null:Number(a.unit_price),pref_rate:a.pref_rate===''||a.pref_rate==null?null:Number(a.pref_rate)}:null,p_dry_run:!!dry})); }
  async previewCapitalCall(a){ return this._call(a,true); }
  async issueCapitalCall(a){ return this._call(a,false); }
  async callReceipts(){ return this.all(()=>this.sb.from('capital_call_receipts').select('*').order('created_at')); }
  async respondCall(item_id,status){ const {data,error}=await this.sb.rpc('respond_capital_call',{p_item:item_id,p_status:status}); if(error) throw error; return data; }
  async recordReceipt(item_id,{received_on,amount,note}){ const {data,error}=await this.sb.rpc('record_call_receipt',{p_item:item_id,p_received_on:received_on,p_amount:amount,p_note:note||null}); if(error) throw error; return data; }
  async undoReceipt(txn_id){ const {data,error}=await this.sb.rpc('undo_call_receipt',{p_txn:txn_id}); if(error) throw error; return data; }
  async deleteCapitalCall(id){ this.q(await this.sb.from('capital_calls').delete().eq('id',id)); }
  async setCommittedFromContributed(){ const {data,error}=await this.sb.rpc('set_committed_from_contributed'); if(error) throw error; return data; }
  async entityAccess(){ return this.all(()=>this.sb.from('entity_access').select('*,profile:profiles(id,full_name,email)').order('entity_id')); }
  async grantAccess(entity_id,profile_id,label){ const row={entity_id,profile_id}; if(label!==undefined) row.label=label||null;   /* the label only once the contacts step is applied (the screen sends none before) */
    this.q(await this.sb.from('entity_access').upsert(row)); }
  /* ---- Contacts (item 4, 2026-12-14). contactsOn() answers false until the database has the contacts step; the screens then leave contacts out. ---- */
  async contactsOn(){ const r=await this.sb.from('contact_requests').select('id').limit(1); if(!r.error) return true; if(this._noD(r.error)) return false; throw r.error; }
  /* ---- Feedback (2026-12-14). feedbackOn() answers false until the database has the feedback step; the screens then leave feedback out.
     The database decides who reads (own reports; the company's team its company's) and who labels (owners and admins). The GitHub key lives only in the sign-in function. ---- */
  async feedbackOn(){ let r=await this.sb.from('feedback').select('id,message').limit(1); if(!r.error){ S.feedbackText=true; return true; }
    if(r.error.code==='42703'){ S.feedbackText=false; r=await this.sb.from('feedback').select('id').limit(1); if(!r.error) return true; }   /* the typed message (2026-12-17) waits for its database step */
    if(this._noD(r.error)) return false; throw r.error; }
  /* ---- Tax ID (2026-12-17, option B; 2026-12-18 every kind: EIN, SSN, ITIN). einOnFile() answers null until the database has the tax ID
     step; the screens then leave the column out. The number is scrambled in the database; ein_on_file() gives the kind and the last 4 digits
     only, reveal_ein() the whole number to the investor who owns the account or a top owner, and writes the log line first. The whole
     number is never cached, stored or reported. ---- */
  async einOnFile(){ const r=await this.sb.rpc('ein_on_file'); if(!r.error) return r.data||[]; if(this._noD(r.error)||r.error.code==='PGRST202') return null; throw r.error; }
  async revealEin(id){ return this.q(await this.sb.rpc('reveal_ein',{p_entity:id})); }
  /* Self-service (2026-12-18, Lena): the investor who owns an account adds or changes its tax ID. taxSelfOn() answers false until the database
     has the step; the Add and Change buttons then stay away. The database checks who and the number again; the number is never kept here. */
  async taxSelfOn(){ const r=await this.sb.rpc('ein_self_on'); if(!r.error) return r.data===true; if(this._noD(r.error)||r.error.code==='PGRST202') return false; throw r.error; }
  async setMyTaxId(id,n1,kind,n2){ return this.q(await this.sb.rpc('set_my_tax_id',{p_entity:id,p_ein:n1,p_kind:kind||null,p_ein2:n2||null})); }
  /* ---- Activity log (2026-12-17). activityOn() answers false until the database has the activity log step; the page is then left out.
     The database writes every line (a trigger on each logged table) and decides who reads it; the portal only reads, newest first. ---- */
  async activityOn(){ const r=await this.sb.from('activity_log').select('id').limit(1); if(!r.error) return true; if(this._noD(r.error)) return false; throw r.error; }
  async activity(since,until){ let q=this.sb.from('activity_log').select('*'); if(since) q=q.gte('at',since); if(until) q=q.lt('at',until);
    return this.q(await q.order('at',{ascending:false}).order('id',{ascending:false}).limit(ACT_MAX)); }
  async feedback(uid){ return this._dRead(()=>{ let q=this.sb.from('feedback').select('*'); if(uid) q=q.eq('profile_id',uid); return q.order('no',{ascending:false}); }); }
  async feedbackSend(f){ const c=cleanFeedback(f); return this.q(await this.sb.rpc('send_feedback',{p_kind:c.kind,p_area:c.area,p_detail:c.detail,p_impact:c.impact,p_page:c.page,p_browser:c.browser,p_screen:c.screen,p_error:c.last_error,p_trail:c.trail,p_context:c.context,...(c.message?{p_message:c.message}:{})})); }   /* no message: the same call as before the 2026-12-17 step */
  async feedbackLabel(id,status,note){ return this.q(await this.sb.rpc('label_feedback',{p_id:id,p_status:status,p_note:note==null?null:String(note)})); }
  async feedbackIssue(id){ try{ return await this.adminUsers({action:'feedback_issue',id}); }catch(e){ if(/not set up/i.test(e.message||'')) return {ok:false,not_set_up:true,error:e.message}; throw e; } }
  /* the team adds a contact: the person is found in the investor's company, or added with the mark; then the account is shared with the label.
     The database decides who may (owners and admins of the investor's company) and keeps a contact inside one company. */
  async addContact(f){ const c=cleanContact(f);
    const e=this.q(await this.sb.from('entities').select('id,investor_id').eq('id',f.entity_id).maybeSingle()); if(!e) throw new Error('Account not found.');
    const o=this.q(await this.sb.from('profiles').select('id,role,sponsor,is_contact').eq('id',e.investor_id).maybeSingle()); if(!o||o.role!=='investor'||o.is_contact) throw new Error('Account not found.');
    let q=this.q(await this.sb.from('profiles').select('id,role,sponsor,is_contact').ilike('email',c.email.replace(/[\\%_]/g,'\\$&')).order('sponsor',{ascending:o.sponsor==='NWC'}).limit(1).maybeSingle()), isNew=false;   /* one email may sit on a record of each company: this company's first */
    if(q){ if(q.role!=='investor'||q.sponsor!==o.sponsor||q.id===o.id) throw new Error(CONTACT_TAKEN); }
    else{ const r=await this.sb.from('profiles').insert({role:'investor',is_contact:true,sponsor:o.sponsor,full_name:c.full_name,email:c.email,phone:c.phone}).select('id,is_contact').single();
      if(r.error){ if(r.error.code==='23505') throw new Error(CONTACT_TAKEN); throw r.error; } q=r.data; isNew=true; }   /* 23505: the email belongs to a person this team cannot see (the other company) */
    this.q(await this.sb.from('entity_access').upsert({entity_id:e.id,profile_id:q.id,label:c.label}));
    return {profile_id:q.id,new_person:isNew,is_contact:!!q.is_contact}; }
  async contactRequests(uid){ return this._dRead(()=>{ let q=this.sb.from('contact_requests').select('*'); if(uid) q=q.eq('investor_id',uid); return q.order('created_at',{ascending:false}).order('id'); }); }   /* the investor's own; the company's team all of its investors' (database rule) */
  /* who else reads this investor's accounts. The investor's own login asks the database function; a team login (the investor's page, View as) reads the shares it may read */
  async myContacts(uid){ if(!(S.user&&isStaff(S.user.role))) return this.q(await this.sb.rpc('my_account_contacts'))||[];
    const es=this.q(await this.sb.from('entities').select('id').eq('investor_id',uid))||[]; if(!es.length) return [];
    const rows=this.q(await this.sb.from('entity_access').select('entity_id,profile_id,label,created_at,profile:profiles(full_name,email)').in('entity_id',es.map(e=>e.id)).order('created_at'))||[];
    return rows.map(a=>({entity_id:a.entity_id,profile_id:a.profile_id,full_name:(a.profile||{}).full_name||'',email:(a.profile||{}).email||'',label:a.label||null,since:a.created_at})); }
  async sharedWithMe(uid){ if(!(S.user&&isStaff(S.user.role))) return this.q(await this.sb.rpc('shared_with_me'))||[];
    const rows=this.q(await this.sb.from('entity_access').select('entity_id,label,created_at').eq('profile_id',uid).order('created_at'))||[]; if(!rows.length) return [];
    const es=this.q(await this.sb.from('entities').select('id,investor_id').in('id',rows.map(a=>a.entity_id)))||[], ps=es.length?(this.q(await this.sb.from('profiles').select('id,full_name').in('id',es.map(e=>e.investor_id)))||[]):[];
    return rows.map(a=>{ const e=es.find(x=>x.id===a.entity_id)||{}; return {entity_id:a.entity_id,label:a.label||null,shared_by:(ps.find(x=>x.id===e.investor_id)||{}).full_name||null}; }); }
  async contactRequestAdd(f){ const c=cleanContact(f); return this.q(await this.sb.rpc('contact_request_add',{p_entity:f.entity_id,p_full_name:c.full_name,p_email:c.email,p_phone:c.phone,p_label:c.label})); }
  async contactRequestEmail(id){ return this.adminUsers({action:'contact_request_email',request_id:id}); }
  async contactAddedEmail(entity_id,profile_id){ return this.adminUsers({action:'contact_added_email',entity_id,profile_id}); }
  async contactRequestWithdraw(id){ return this.q(await this.sb.rpc('contact_request_withdraw',{p_request:id})); }
  async contactRequestDecide(id,approve,note){ return this.q(await this.sb.rpc('contact_request_decide',{p_request:id,p_approve:!!approve,p_note:note||null})); }
  async contactRemove(entity_id,profile_id){ return this.q(await this.sb.rpc('contact_remove',{p_entity:entity_id,p_profile:profile_id})); }
  async revokeAccess(entity_id,profile_id){ this.q(await this.sb.from('entity_access').delete().eq('entity_id',entity_id).eq('profile_id',profile_id)); }
  async notes(investor_id){ return this.all(()=>this.sb.from('admin_notes').select('*').eq('investor_id',investor_id).order('created_at',{ascending:false}).order('id')); }
  async addNote(investor_id,body){ this.q(await this.sb.from('admin_notes').insert({investor_id,body,created_by:S.user.id})); }
  async deleteNote(id){ this.q(await this.sb.from('admin_notes').delete().eq('id',id)); }
  async metrics(){ return this.all(()=>this.sb.from('asset_metrics').select('*').order('period_end',{ascending:false}).order('id')); }
  async documents(){ const rows=await this.all(()=>this.sb.from('documents').select('*').order('published_on',{ascending:false}).order('id')); for(const d of rows) if(d.category==='K-1') d.category='Tax Document'; return rows; }   /* one tax type since 2026-11-20 */
  async docUrl(path){ const {data,error}=await this.sb.storage.from('documents').createSignedUrl(path,120); if(error) throw error; return data.signedUrl; }
  async settings(){ return this.q(await this.sb.from('settings').select('key,value,sponsor'))||[]; }   /* rows; settingsFor() picks this company's and turns them into one object */
  async updates(){ return this.all(()=>this.sb.from('updates').select('*').order('posted_on',{ascending:false}).order('id')); }
  async offerings(){ return this.q(await this.sb.from('offerings').select('*').order('status').order('name')); }
  async expressInterest(uid,r){ this.q(await this.sb.from('interest_requests').insert({investor_id:uid,...r})); }
  /* admin */
  async investors(){ return this.all(()=>this.sb.from('profiles').select('*').order('full_name').order('id')); }
  async rawPositions(){ return this.all(()=>this.sb.from('positions').select('*').order('id')); }
  async addPosition(p){ return this.q(await this.sb.from('positions').insert(p).select('id').single()); }
  async updatePosition(id,p){ this.q(await this.sb.from('positions').update(p).eq('id',id)); }
  async deletePosition(id){ this.q(await this.sb.from('positions').delete().eq('id',id)); }
  async setDiscountMark(id,mark){ const r=this.q(await this.sb.from('transactions').update({discount_mark:mark||null}).eq('id',id).select('id')); if(!r||!r.length) throw new Error('This entry could not be marked. Only an owner or admin of the investor\'s company can.'); }
  async cutoverSet(){ const r=await this.sb.from('settings').select('value').eq('key','ledgerly_cutover').eq('sponsor','All'); if(r.error) return null; return (r.data||[]).some(x=>String(x.value||'').trim())?true:(r.data||[]).length?false:null; }   /* null = not known here: the database decides */
  async addTransactions(rows){ try{ for(const c of chunks(rows,500)) this.q(await this.sb.from('transactions').insert(c.map(r=>({source:'portal',created_by:S.user?.id||null,...r})))); }
    catch(e){ if(/^This deal is shared with the other company\./.test((e&&e.message)||'')) throw new Error('This deal is shared with the other company. For now a single distribution on it is entered by a top owner. A distribution for the whole deal is posted under Pro-rata distribution by the company that hosts the deal.'); throw e; } }   /* the database's interim rule for shared deals, in words that fit this screen */
  async portalTransactions(){ return this.all(()=>this.sb.from('transactions').select('*').eq('source','portal').order('created_at',{ascending:false}).order('id')); }
  async transactionsFor(investment_id){ return this.all(()=>this.sb.from('transactions').select('*,position:positions!inner(investment_id)').eq('position.investment_id',investment_id).order('date_of_record',{ascending:false}).order('id')); }
  async deleteTransactions(ids){ for(const c of chunks(ids,150)) this.q(await this.sb.from('transactions').delete().in('id',c)); }
  async uploadDocument(meta,file){ if(meta.category==='Bank Form') return this._uploadBank(meta,file);   /* wave D: its own private bucket */
    const row={...meta}; if(!meta.investor_id&&!meta.entity_id&&meta.sponsor===undefined) row.sponsor=await docSideFor(meta);   /* a document for no single investor says whose it is */
    const path=`${meta.investment_id||'firm'}/${meta.investor_id||meta.entity_id||'all'}/${Date.now()}-${file.name.replace(/[^\w.\-]+/g,'_')}`; const up=await this.sb.storage.from('documents').upload(path,file); if(up.error) throw up.error; return this.q(await this.sb.from('documents').insert({...row,storage_path:path}).select('id').single()); }
  async deleteDocument(d){ if(d.category==='Bank Form') return this.adminUsers({action:'delete_bank_form',document_id:d.id});   /* wave D: the row as the caller (owners only), the file by the sign-in function */
    const r=await this.sb.storage.from('documents').remove([d.storage_path]); if(r.error) throw r.error; this.q(await this.sb.from('documents').delete().eq('id',d.id)); }
  async updateDocument(id,f){ this.q(await this.sb.from('documents').update(f).eq('id',id)); }
  async addUpdate(u){ this.q(await this.sb.from('updates').insert({sponsor:SIDE,...u})); }
  async deleteUpdate(id){ this.q(await this.sb.from('updates').delete().eq('id',id)); }
  async saveOffering(o){ if(o.id){ const {id,...rest}=o; this.q(await this.sb.from('offerings').update(rest).eq('id',id)); } else this.q(await this.sb.from('offerings').insert({sponsor:SIDE,...o})); }
  async deleteOffering(id){ this.q(await this.sb.from('offerings').delete().eq('id',id)); }
  async interestRequests(){ return this.all(()=>this.sb.from('interest_requests').select('*,investor:profiles(*),offering:offerings(*)').order('created_at',{ascending:false}).order('id')); }
  async saveInvestment(id,f){ this.q(await this.sb.from('investments').update(f).eq('id',id)); }
  /* shared deals: the database decides who may share, and hands a company's team the other company's holders only as masked rows or as one line per class */
  async shareDeal(id){ this.q(await this.sb.rpc('share_deal',{p_deal:id})); }
  async unshareDeal(id){ this.q(await this.sb.rpc('unshare_deal',{p_deal:id})); }
  /* "Investors see" per deal. An investor's login reads nothing of a deal that is not Full, except these rows: deal name and money paid in */
  async limitedHoldings(){ const {data,error}=await this.sb.rpc('my_limited_holdings'); if(error) throw error; return data||[]; }
  async setDealView(id,level){ this.q(await this.sb.rpc('set_deal_investor_view',{p_deal:id,p_view:level})); }
  async dealViewLog(id){ return this.q(await this.sb.from('deal_view_log').select('*').eq('investment_id',id).order('at',{ascending:false}).limit(20)); }
  async otherSideRows(deal,view){ return this.q(await this.sb.rpc(view==='masked'?'other_side_holders':'other_side_total',{p_deal:deal}))||[]; }
  async otherSideCalls(deal){ return this.q(await this.sb.rpc('other_side_calls',{p_deal:deal}))||[]; }
  /* the whole deal per deal and per company (wave B). null = not there yet (before the database step of wave B): the screens then show what they showed before */
  async wholeDealTotals(){ const {data,error}=await this.sb.rpc('whole_deal_totals'); if(error){ console.warn('whole deal not available',error.message); return null; } return data||[]; }
  /* Change a holding (wave C, 2026-12-10): one database function per choice of the Change dialog; each is a preview unless asked to save */
  async _holdingChange(kind,a,dry){ let r;
    if(kind==='class') r=await this.sb.rpc('move_holding_class',{p_position:a.position,p_class:a.cls,p_mode:a.mode,p_amount:a.amount??null,p_entries:a.entries||null,p_date:a.date||null,p_reason:a.reason||null,p_confirm_1031:!!a.confirm1031,p_dry_run:!!dry});
    else if(kind==='account') r=await this.sb.rpc('move_holding_account',{p_position:a.position,p_entity:a.entity||null,p_new_account:a.newAccount||null,p_amount:a.amount??null,p_date:a.date||null,p_reason:a.reason||null,p_confirm_1031:!!a.confirm1031,p_dry_run:!!dry});
    else if(kind==='add') r=await this.sb.rpc('add_holding_investment',{p_investor:a.investor,p_deal:a.deal,p_class:a.cls,p_entity:a.entity||null,p_new_account:a.newAccount||null,p_amount:a.amount??null,p_units:a.units??null,p_date:a.date||null,p_date_sent:a.dateSent||null,p_commitment:a.commitment??null,p_note:a.note||null,p_reason:a.reason||null,p_dry_run:!!dry});
    else if(kind==='entry') r=await this.sb.rpc('correct_holding_entry',{p_entry:a.entry,p_amount:a.amount??null,p_date:a.date||null,p_date_sent:a.dateSent||null,p_reason:a.reason||null,p_dry_run:!!dry});
    else if(kind==='investor') r=await this.sb.rpc('move_holding_investor',{p_position:a.position,p_investor:a.investor||null,p_entity:a.entity||null,p_new_account:a.newAccount||null,p_amount:a.amount??null,p_date:a.date||null,p_reason:a.reason||null,p_confirm_1031:!!a.confirm1031,p_dry_run:!!dry});   /* option 2 */
    else throw new Error('Unknown change.');
    return this.q(r); }
  async previewHoldingChange(kind,a){ return this._holdingChange(kind,a,true); }
  async saveHoldingChange(kind,a){ return this._holdingChange(kind,a,false); }
  async _undoChange(id,reason,dry){ return this.q(await this.sb.rpc('undo_holding_change',{p_change:id,p_reason:reason||null,p_dry_run:!!dry})); }
  async previewUndoChange(id,reason){ return this._undoChange(id,reason,true); }
  async undoHoldingChange(id,reason){ return this._undoChange(id,reason,false); }
  async holdingChanges(investor){ const two=!!S.invMove;   /* option 2: a move between two investors shows on both pages (once its database step is applied) */
    return this.all(()=>{ let q=this.sb.from('holding_changes').select('id,n,kind,investor_id,investment_id,sponsor,reason,summary,before,after,entries,touched,undoes,by_profile,at'+(two?',to_investor_id,to_before,to_after':''));
      if(investor) q=two?q.or(`investor_id.eq.${investor},to_investor_id.eq.${investor}`):q.eq('investor_id',investor); return q.order('n',{ascending:false}); }); }   /* the history of changes: the investor's company team and top owners read it (database rule) */
  /* option 2 (2026-12-11): true once the database has Change → Other investor (the history's to_investor_id column); before its step, false */
  async investorMove(){ const r=await this.sb.from('holding_changes').select('to_investor_id').limit(1); if(!r.error) return true; if(this._noD(r.error)||r.error.code==='42703') return false; throw r.error; }
  async addInvestment(f){ return this.q(await this.sb.from('investments').insert({host:SIDE,...f}).select().single()); }   /* a new deal is hosted by this site's company */
  /* files first (storage policy lets admins delete), then the rows through delete_investment() in the database */
  async deleteInvestment(id){ const docs=this.q(await this.sb.from('documents').select('id,storage_path,category').eq('investment_id',id)); await this._dropBankForms(docs); await this.removeFiles(docs.filter(d=>d.category!=='Bank Form').map(d=>d.storage_path)); return this.q(await this.sb.rpc('delete_investment',{p_id:id})); }
  /* wave D: a bank form's file is removed only by the sign-in function (delete_bank_form, owners; the bucket has no rules for the web).
     Deleting a deal or an investor (owners only) removes their bank forms that way first; if one cannot be removed, nothing else is deleted */
  async _dropBankForms(docs){ for(const d of docs.filter(x=>x.category==='Bank Form')) await this.adminUsers({action:'delete_bank_form',document_id:d.id}); }
  /* login first (admin-users function, service key), then files, then the rows through delete_investor() */
  async deleteInvestor(id){ const p=this.q(await this.sb.from('profiles').select('role,auth_user_id').eq('id',id).single()); if(isStaff(p.role)) throw new Error('This is a team member. Make them an investor under Team first.');
    const ents=this.q(await this.sb.from('entities').select('id').eq('investor_id',id)).map(e=>e.id); let dq=this.sb.from('documents').select('id,storage_path,category'); dq=ents.length?dq.or(`investor_id.eq.${id},entity_id.in.(${ents.join(',')})`):dq.eq('investor_id',id);
    const docs=this.q(await dq); await this._dropBankForms(docs); if(p.auth_user_id) await this.adminUsers({action:'remove_login',profile_id:id}); await this.removeFiles(docs.filter(d=>d.category!=='Bank Form').map(d=>d.storage_path));
    const r=this.q(await this.sb.rpc('delete_investor',{p_id:id})); return {...r,login:!!p.auth_user_id}; }
  async removeFiles(paths){ paths=paths.filter(Boolean); if(!paths.length) return; const {error}=await this.sb.storage.from('documents').remove(paths); if(error) console.warn('storage remove',error.message); }
  async addClass(f){ return this.q(await this.sb.from('share_classes').insert(f).select().single()); }
  async updateClass(id,f){ this.q(await this.sb.from('share_classes').update(f).eq('id',id)); }
  async addEntity(f){ return this.q(await this.sb.from('entities').insert(f).select().single()); }
  async deleteEntity(id){ this.q(await this.sb.from('entities').delete().eq('id',id)); }
  async deleteClass(id){ this.q(await this.sb.from('share_classes').delete().eq('id',id)); }
  async saveMetric(m){ this.q(await this.sb.from('asset_metrics').upsert(m,{onConflict:'investment_id,period'})); }
  async deleteMetric(id){ this.q(await this.sb.from('asset_metrics').delete().eq('id',id)); }
  /* one setting = one row per company. Change the company's own row; add it when it is not there yet. This does not lean on the shape of
     the table's key, so it works before and after the key becomes company + name (PLAN_SHARED_DB.md, D12). */
  async saveSettings(o){ for(const [key,value] of Object.entries(o)){ const sponsor=SYSTEM_SETTINGS.includes(key)?'All':SIDE;
      const done=this.q(await this.sb.from('settings').update({value}).eq('key',key).eq('sponsor',sponsor).select('key')); if(done&&done.length) continue;
      const r=await this.sb.from('settings').insert({key,value,sponsor}); if(r.error){ if(r.error.code==='23505') throw new Error('The settings of this site cannot be saved yet: the database is prepared for them in the last step of the move to one database. Until then the site shows its standard texts.'); throw r.error; } } }
  /* what one company's team sees of the other company's holders in a shared deal: 'masked' (numbered rows) or 'combined' (one line per
     class). Only a top owner may change it; the database refuses everyone else (rules on public.settings) */
  async setSideView(side,view){ const done=this.q(await this.sb.from('settings').update({value:view}).eq('key','other_side_view').eq('sponsor',side).select('key')); if(done&&done.length) return;
    const r=await this.sb.from('settings').insert({key:'other_side_view',value:view,sponsor:side}); if(r.error){ if(r.error.code==='23505') throw new Error(`This choice can be saved for ${side} once the database step of wave B is live.`); throw r.error; } }
  /* logins go through the admin-users Edge Function (service key stays on the server; it re-checks that the caller is an admin) */
  async adminUsers(body){ const {data,error}=await this.sb.functions.invoke('admin-users',{body}); if(error){ let msg=error.message; const status=error.context?.status; let j=null; try{ j=await error.context?.json(); }catch{}
      if(j?.error) msg=j.error;                                                                 // the function's own message (any status)
      else if(status===404) msg='The admin-users function is not deployed (see supabase/functions/admin-users/index.ts).';
      else if(/Failed to send a request/i.test(msg)) msg='The admin-users function did not answer (network error, or the function crashed before it could reply). Try again; if it repeats, redeploy the function and check its logs.';
      else if(status) msg=`The admin-users function answered with an error (HTTP ${status}).`;
      if(status===401&&msg==='Not signed in.'&&S.user&&!(await this.checkSession())){ await sessionEnded(); throw new Error(SESSION_ENDED); }   /* the server ended this session (a new password, a setup link, Block): the sign-in page, not an error toast (2026-12-09) */
      const err=new Error(msg); if(j&&typeof j==='object') err.reply=j; throw err; } if(data?.error) throw new Error(data.error); return data; }   /* err.reply: the function's whole answer (wave D: how many emails a stopped batch had sent) */
  async addInvestor(f){ return this.q(await this.sb.from('profiles').insert({role:'investor',...f}).select().single()); }
  async setEmail(id,email){ return this.adminUsers({action:'set_email',profile_id:id,email}); }   /* with a login the sign-in email changes too; logged (2026-12-10) */
  async setBlocked(id,blocked){ return this.adminUsers({action:blocked?'block':'unblock',profile_id:id}); }
  async createLogin(r){ return this.adminUsers({action:'create_login',...r}); }
  async removeLogin(profile_id){ return this.adminUsers({action:'remove_login',profile_id}); }
  async setRole(profile_id,role){ return this.adminUsers({action:'set_role',profile_id,role}); }
  async setTopOwner(id,on,side){ this.q(await this.sb.rpc('set_top_owner',{p_profile:id,p_on:on,p_side:on?null:side})); }
  /* the database checks first (nothing changes), then the login goes (sign-in function), then the record (2026-12-14) */
  async deleteTeamMember(id){ const c=this.q(await this.sb.rpc('delete_team_member',{p_id:id,p_check:true})); if(c.login) await this.adminUsers({action:'remove_login',profile_id:id});
    return {...this.q(await this.sb.rpc('delete_team_member',{p_id:id,p_check:false})),login:!!c.login}; }
  async topOwnerLog(){ return this.q(await this.sb.from('top_owner_log').select('*').order('at',{ascending:false}).limit(50)); }
  /* ---- Wave D (2026-12-10): forms to sign, bank forms and investors' requests. Every rule is the database's (the functions and the read
     rules) or the sign-in function's (emails, opening and deleting a bank form). Before database step D the tables are not there:
     waveD() answers false, the reads answer empty, and the screens leave wave D out. ---- */
  _noD(e){ return !!e&&(e.code==='PGRST205'||e.code==='42P01'||/schema cache|does not exist/i.test(e.message||'')); }
  async waveD(){ const r=await this.sb.from('form_requests').select('id').limit(1); if(!r.error) return true; if(this._noD(r.error)) return false; throw r.error; }
  async _dRead(build){ try{ return await this.all(build); }catch(e){ if(this._noD(e)) return []; throw e; } }
  async formRequests(){ return this._dRead(()=>this.sb.from('form_requests').select('*').order('created_at',{ascending:false}).order('id')); }   /* the company's team; an investor only the requests they are a recipient of (database rule) */
  async formSlots(uid){ return this._dRead(()=>{ let q=this.sb.from('form_recipients').select('*'); if(uid) q=q.eq('investor_id',uid); return q.order('id'); }); }
  async changeRequests(uid){ return this._dRead(()=>{ let q=this.sb.from('change_requests').select('*'); if(uid) q=q.eq('investor_id',uid); return q.order('created_at',{ascending:false}).order('id'); }); }
  async formPreview(aud,sp){ return this.q(await this.sb.rpc('form_recipients_preview',{p_audience:aud,p_sponsor:sp||null})); }
  async _form(a,dry){ return this.q(await this.sb.rpc('create_form_request',{p_title:a.title,p_kind:a.kind,p_message:a.message||null,p_due:a.due||null,p_docusign:a.docusign||null,p_audience:a.audience||null,p_sponsor:a.sponsor||null,p_dry_run:!!dry})); }
  async previewForm(a){ return this._form(a,true); }
  async createForm(a){ return this._form(a,false); }
  /* the blank form: into the request's own folder first (its id is in the path), then the database checks the stored file and keeps the path */
  async setFormBlank(id,file){ const ct=pdfCheck(file), path=`forms/${id}/${Date.now()}-${safeName(file.name)}`;
    const up=await this.sb.storage.from('documents').upload(path,file,{contentType:ct}); if(up.error) throw up.error;
    const r=await this.sb.rpc('form_set_blank',{p_request:id,p_path:path}); if(r.error){ await this.sb.storage.from('documents').remove([path]); throw r.error; } return r.data; }
  async formBlankUrl(path){ const {data,error}=await this.sb.storage.from('documents').createSignedUrl(path,120); if(error) throw error; return data.signedUrl; }   /* the request's company's team and its recipients may read it */
  async formOpen(slot){ return this.q(await this.sb.rpc('form_open',{p_recipient:slot})); }
  /* the signed copy: a bank form into the investor's own folder of the bank-forms bucket; anything else into the slot's folder */
  async formFileSigned(slot,file,o){ const ct=pdfCheck(file), name=Date.now()+'-'+safeName(file.name), bank=o&&o.kind==='bank_form', path=bank?`${o.investor_id}/${name}`:`returns/${slot}/${name}`;
    const up=await this.sb.storage.from(bank?'bank-forms':'documents').upload(path,file,{contentType:ct}); if(up.error) throw up.error;
    return this.q(await this.sb.rpc('form_file_signed',{p_recipient:slot,p_path:path})); }
  async formMarkReturned(slot,note){ return this.q(await this.sb.rpc('form_mark_returned',{p_recipient:slot,p_note:note||null})); }
  async formClose(id){ return this.q(await this.sb.rpc('form_close',{p_request:id})); }
  async changeRequestDone(id){ return this.q(await this.sb.rpc('change_request_done',{p_request:id})); }
  /* the sign-in function sends 25 emails a call and says where to go on (next); this calls it again until the list is done */
  async _batches(body,onStep){ let after=null, sent=0, failed=0, reason=null;
    for(let k=0;k<2000;k++){ let r; try{ r=await this.adminUsers(after?{...body,after}:body); }catch(e){ sent+=Number(e&&e.reply&&e.reply.sent)||0; if(sent) throw new Error(`${e.message||e} Before it stopped, ${sent} email${sent===1?' was':'s were'} sent.`); throw e; }   /* the stopped batch's own count too */
      sent+=Number(r.sent)||0; failed+=Number(r.failed)||0; if(r.reason) reason=r.reason; if(onStep) onStep(sent,failed); if(!r.next) break; after=r.next; }
    return {sent,failed,reason}; }
  async sendForm(id,onStep){ return this._batches({action:'send_form',request_id:id},onStep); }
  async formReminder(id,slot,onStep){ return this._batches(slot?{action:'form_reminder',request_id:id,recipient_id:slot}:{action:'form_reminder',request_id:id},onStep); }
  async newDocumentEmail(docId,sp,onStep){ return this._batches(sp?{action:'new_document_email',document_id:docId,sponsor:sp}:{action:'new_document_email',document_id:docId},onStep); }
  async requestChange(text){ return this.adminUsers({action:'request_change',text}); }
  async openBankForm(docId){ return this.adminUsers({action:'open_bank_form',document_id:docId,viewed_as:S.viewAs?S.viewAs.id:null}); }   /* it checks the reader and logs the opening itself */
  async _uploadBank(meta,file){ if(!meta.investor_id&&!meta.entity_id) throw new Error('A bank form must be sent to one investor or account.'); const ct=pdfCheck(file);
    const inv=meta.investor_id||this.q(await this.sb.from('entities').select('investor_id').eq('id',meta.entity_id).single()).investor_id;
    const path=`${inv}/${Date.now()}-${safeName(file.name)}`; const up=await this.sb.storage.from('bank-forms').upload(path,file,{contentType:ct}); if(up.error) throw up.error;
    return this.q(await this.sb.from('documents').insert({...meta,storage_path:path}).select('id').single()); }   /* no read rule on that bucket: if the row is refused, the file waits there unseen */
}

/* ---------- data store: one fetch per dataset per session; every write invalidates everything ----------
   Reads are cached by method + arguments (arrays come back as fresh shallow copies so callers may sort them).
   Entries older than 5 minutes are refetched, and "Refresh data" in the rail clears the store, so a change made by
   a second admin shows up without signing out. Writes run one at a time: a second click while one is saving is
   refused instead of posting twice. */
const DATA={v:0,fetches:0,busy:false,map:new Map(),MAX_AGE:300000,
  get(key,fetch){ const e=this.map.get(key); if(e&&e.v===this.v&&Date.now()-e.t<this.MAX_AGE) return e.p.then(x=>Array.isArray(x)?x.slice():x);
    this.fetches++; const p=Promise.resolve().then(fetch); p.catch(()=>{ if(this.map.get(key)?.p===p) this.map.delete(key); }); this.map.set(key,{p,v:this.v,t:Date.now()}); return p.then(x=>Array.isArray(x)?x.slice():x); },
  bump(){ this.v++; }, clear(){ this.map.clear(); this.v++; }};
const READS={investors:()=>'investors',investments:()=>'investments',classes:()=>'classes',entities:u=>'entities:'+(u||''),balances:u=>'bals:'+(u||''),
  transactions:u=>'tx:'+(u||''),transactionsAll:()=>'txAll',transactionsFor:i=>'txFor:'+i,transactionsForPositions:ids=>'txPos:'+[...ids].sort().join(','),portalTransactions:()=>'portal',
  rawPositions:()=>'raw',documents:()=>'docs',documentOpens:()=>'opens',metrics:()=>'metrics',updates:()=>'updates',offerings:()=>'offerings',settings:()=>'settings',
  interestRequests:()=>'interest',registrations:()=>'registrations',entityAccess:()=>'access',capitalCalls:u=>'calls:'+(u||''),callReceipts:()=>'receipts',notes:u=>'notes:'+(u||''),
  fundHoldings:(id,u)=>'fh:'+id+':'+(u||''),limitedHoldings:u=>'lim:'+(u||''),dealViewLog:d=>'vlog:'+d,topOwnerLog:()=>'toplog',otherSideRows:(d,w)=>'osr:'+d+':'+w,otherSideCalls:d=>'osc:'+d,wholeDealTotals:()=>'wdt',holdingChanges:u=>'hc:'+(u||''),sharedIds:u=>'shared:'+(u||''),recentSignins:()=>'signins:'+(S.user?S.user.id:''),
  waveD:()=>'waveD',investorMove:()=>'invMove',formRequests:()=>'forms',formSlots:u=>'slots:'+(u||''),changeRequests:u=>'creq:'+(u||''),
  contactsOn:()=>'contactsOn',feedbackOn:()=>'fbOn',einOnFile:()=>'ein:'+(S.user?S.user.id:''),taxSelfOn:()=>'taxSelfOn',feedback:u=>'fb:'+(u||''),contactRequests:u=>'ctreq:'+(u||''),myContacts:u=>'myct:'+(u||''),sharedWithMe:u=>'swm:'+(u||''),
  activityOn:()=>'actOn',activity:(f,t)=>'act:'+(f||'')+'|'+(t||'')};
const NO_WRAP=new Set(['revealEin','cutoverSet','_cq','_fb','_contactIn','_hostOwner','_distribution','_call','previewDistribution','previewCapitalCall','_holdingChange','previewHoldingChange','_undoChange','previewUndoChange','all','session','checkSession','signIn','signOut','profile','docUrl','registrationOpen','logOpen','mine','people','q','call','adminUsers','removeFiles','constructor','mfaStatus','mfaEnroll','mfaVerify','mfaUnenroll','_mfa','_form','previewForm','formPreview','formBlankUrl','openBankForm','_dRead','_batches','_uploadBank','_dropBankForms']);   /* the mfa* calls talk to Supabase Auth about the caller's own session, not to the data tables */   /* the preview* calls (and _holdingChange and _undoChange, which the save and undo calls wrap) are dry runs or helpers: a preview writes nothing, so it takes no lock and works in a role preview */   /* wave D: formPreview and previewForm are dry runs; formBlankUrl and openBankForm open a file (openBankForm logs the opening itself, as logOpen does); _dRead, _batches, _uploadBank and _dropBankForms are helpers inside other calls */   /* adminUsers and removeFiles are helpers called from inside other writes, so they must not take the lock themselves */
for(const C of [DemoAPI,SupabaseAPI]){ C.prototype._raw={};   /* the reads as written above, for the wall's own look-ups */
  for(const n of Object.getOwnPropertyNames(C.prototype)){
    const f=C.prototype[n]; if(typeof f!=='function'||NO_WRAP.has(n)||f.constructor.name!=='AsyncFunction') continue;
    if(READS[n]){ C.prototype._raw[n]=f; C.prototype[n]=function(...a){ return DATA.get(READS[n](...a),()=>f.apply(this,a)).then(rows=>walled(this,n,rows,a)); }; }
    else C.prototype[n]=async function(...a){ if(S.viewAs) throw new Error('Admin preview: nothing can be changed while viewing as an investor.'); if(S.roleAs) throw new Error('Role preview: nothing can be changed while previewing a team role. Exit the preview first.'); if(!LIVE) sideGuard(this,n,a); if(DATA.busy) throw new Error('Another change is still saving. Wait a moment and try again.'); DATA.busy=true; try{ return await f.apply(this,a); } finally{ DATA.busy=false; DATA.bump(); } };
  }
}
const api = LIVE ? new SupabaseAPI() : new DemoAPI();

/* ---------- state & routing ---------- */
const S = { user:null, viewAs:null, view:'dashboard', param:null, cache:{}, _shell:null, _seq:0, both:false };
/* §4 team roles: owner (everything), admin (everything except team, roles and adding / deleting an investment), viewer (read only) */
const STAFF_ROLES=['viewer','admin','owner']; const isStaff=r=>STAFF_ROLES.includes(r); const canEditRole=r=>r==='admin'||r==='owner';
/* an investor's access (2026-12-18): "Activated" = finished "Set up your account" (password and three questions). A login is made
   when the first setup link goes out, so a login alone means "Link sent, not set up". A new link from the team clears the date again. */
const isActivated=u=>!!(u&&u.auth_user_id&&u.password_set_at), linkSent=u=>!!(u&&u.auth_user_id&&!u.password_set_at), isBlocked_=u=>!!u&&u.portal_status==='Blocked';
const accessPill=u=>isActivated(u)?'<span class="pill good">Activated</span>':linkSent(u)?'<span class="pill warn" title="A setup link was sent; the account is not set up yet">Link sent, not set up</span>':u.email?'<span class="pill acc">Can sign in</span>':'<span class="pill">No email</span>';
const ROLE_LABEL={owner:'Owner',admin:'Admin',viewer:'View only',investor:'Investor'};
/* ---------- sides: one database, two companies (PLAN_SHARED_DB.md, part 2) ----------
   Every person, deal and company-wide item carries its company (NWC or Kestrel). The database shows a company's team only that
   company's rows. A top owner (role owner, marked is_top_owner, no company) reads both in the database; on a site they work as
   that site's company unless they switch "Both sides" on. */
const SIDE_CLASS={NWC:'brass',Kestrel:'acc'};
const SIDE_NAME={NWC:'Northwind',Kestrel:'Kestrel'};   /* the short name in the other company's numbered rows ("Northwind Investor 3") and on the whole-deal tiles; the same words as the database (other_side_numbers) */
const SYSTEM_SETTINGS=['mfa_required_roles','mfa_offer_roles'];   /* one row for both companies (company 'All'); only a top owner writes them */
const isTop=u=>!!u&&u.role==='owner'&&u.is_top_owner===true;
const topNow=()=>isTop(S.user)&&!S.roleAs&&!S.viewAs;      /* acting as a top owner right now (not inside a role preview or an investor preview) */
const bothNow=()=>topNow()&&!!S.both;                     /* a top owner looking at both companies */
const viewSide=()=>bothNow()?null:(isTop(S.user)?SIDE:((S.user&&S.user.sponsor)||SIDE));   /* the company whose rows are on screen; null = both */
const sidePill=x=>x?`<span class="pill ${SIDE_CLASS[x]||''}" data-side-pill>${esc(x)}</span>`:'<span class="pill warn" data-side-pill>No company</span>';
const sideOpts=cur=>(cur?'':'<option value="" selected disabled>No company</option>')+SIDES.map(k=>`<option value="${k}" ${k===cur?'selected':''}>${k}</option>`).join('');
const SIDE_RO='This record belongs to the other company. Its own team looks after it.';
/* Wrong-site guard. A login belongs to one company and is used on that company's site (a top owner on either). The database already
   shows such a login nothing of the other company; this says so plainly instead of opening an empty portal. */
class WrongSite extends Error{}
async function loadUser(){ const u=await api.profile();
  if(u&&!isTop(u)&&u.sponsor!==SIDE) throw new WrongSite(u.sponsor===OTHER_SIDE&&SITE.otherSite?`This login belongs to ${SITE.otherSite.name}. Please sign in at ${SITE.otherSite.url}`:`This login is not set up for this site yet. Please contact ${IR_EMAIL}.`);
  let both=false; if(isTop(u)){ try{ both=localStorage.getItem('nwc.both')==='1'; }catch(_){} } S.both=both; return u; }
/* Settings are rows (name, value, company). A site reads its own company's rows and the system ones; what the company has not saved
   yet comes from the site file, so a new site shows sensible texts before anyone has opened Settings. */
const WELCOME_DEFAULT='Here you can see your contributions and distributions for each investment, and download your statements and tax documents. If you have any questions, our investor relations team is happy to help.';
const irPerson=st=>{ const n=String(st&&st.ir_name||'').trim(); return /^investor relations$/i.test(n)?'':n; };   /* a real name, or nothing when the setting only says "Investor Relations" */
function settingsFor(rows,side){ const o=side===SIDE?{ir_email:IR_EMAIL,ir_name:SITE.irName||'Investor Relations',welcome_title:`Welcome to the ${FIRM} investor portal`,welcome_message:WELCOME_DEFAULT,welcome_signoff:`The ${FIRM} team`}:{};
  for(const r of rows||[]) if(r.sponsor==='All'||r.sponsor===side) o[r.key]=r.value; return o; }
/* The company label of a document that belongs to no single investor or account (database rule E3). Firm-wide: this company.
   Deal-wide: empty = every holder of the deal, both companies; only the deal's host may file it so, and only when it is visible.
   Anything else is for this company's holders only. */
async function docSideFor(o,side){ side=side||SIDE; if(o.investor_id||o.entity_id) return null; if(!o.investment_id||o.hidden) return side;
  const inv=(await api.investments()).find(i=>i.id===o.investment_id); return inv&&inv.host===side?null:side; }
/* The wall on the reader's side. For a company's own team the live database has done this already, so there it is skipped.
   It is laid over the rows (a) for a top owner working as one company, (b) in demo mode, where the data layer holds both companies,
   and (c) in an investor preview, for the company-wide items (posts, offerings, firm-wide and labelled documents).
   The cache keeps the rows as read and the wall is applied on the way out, so "Both sides" switches without a new read. */
const RAW=(o,n,...a)=>DATA.get(READS[n](...a),()=>o._raw[n].apply(o,a));
const ownerless=d=>!d.investor_id&&!d.entity_id;
const WALL={
  mode(){ const u=S.user; if(!u) return null;
    if(S.viewAs) return S.viewAs.sponsor?{side:S.viewAs.sponsor,staff:false}:null;
    if(!isStaff(u.role)) return u.sponsor?{side:u.sponsor,staff:false}:null;
    if(isTop(u)) return S.both&&!S.roleAs?null:{side:SIDE,staff:true,top:!S.roleAs};
    return LIVE?null:{side:u.sponsor,staff:true,top:false}; },
  key(){ const m=this.mode(); return m?m.side+(m.staff?(m.top?':top':':team'):':investor'):'both'; },
  async ctx(o,side){ const [people,ents,pos,invs]=await Promise.all([RAW(o,'investors'),RAW(o,'entities'),RAW(o,'rawPositions'),RAW(o,'investments')]);
    const P=new Set(people.filter(u=>u.sponsor===side).map(u=>u.id));
    return {P,E:new Set(ents.filter(e=>P.has(e.investor_id)).map(e=>e.id)),POS:new Set(pos.filter(x=>P.has(x.investor_id)).map(x=>x.id)),DEALS:new Set(invs.filter(i=>i.host===side||i.shared).map(i=>i.id))}; } };
const WALL_TEAM=new Set(['investors','investments','classes','metrics','entities','balances','rawPositions','transactionsAll','transactionsFor','transactionsForPositions','portalTransactions','callReceipts','documents','documentOpens','interestRequests','entityAccess','capitalCalls','notes','holdingChanges','formRequests','formSlots','changeRequests','contactRequests','feedback','einOnFile','activity']);
async function walled(o,n,rows,a){
  if(n==='settings') return settingsFor(rows,(S.viewAs&&S.viewAs.sponsor)||(S.user&&!isStaff(S.user.role)&&S.user.sponsor)||SIDE);
  if(n==='documents'&&Array.isArray(rows)&&S.user&&isStaff(S.user.role)&&effRole()==='viewer') rows=rows.filter(d=>d.category!=='Bank Form');   /* wave D: view-only never reads a bank form (the database's rule; here also for a role preview) */
  if(Array.isArray(rows)&&me()&&me().is_contact&&(n==='offerings'||n==='updates'||n==='documents')){ let sh=[]; try{ sh=await o.sharedWithMe(me().id); }catch(e){ sh=[]; }
    if(!(sh&&sh.length)) rows=n==='offerings'?[]:n==='updates'?rows.filter(r=>r.investment_id):rows.filter(d=>d.investor_id||d.entity_id||d.investment_id); }   /* a contact reads what the investor reads (Lena, 2026-12-14) while an account is shared with them; with none shared: no offerings, no company-wide posts or documents (the database's rules; here for the demo and View as) */
  const m=WALL.mode(); if(!m||!Array.isArray(rows)) return rows; const side=m.side;
  if(n==='updates'||n==='offerings'||n==='registrations') return rows.filter(r=>r.sponsor===side);       /* company-wide items: one company's, for its team and its investors alike */
  if(!m.staff) return n==='documents'?rows.filter(d=>!ownerless(d)||!d.sponsor||d.sponsor===side):rows;   /* an investor's own rows were asked for by name; only labelled documents need the look */
  if(!WALL_TEAM.has(n)||((n==='entities'||n==='balances'||n==='capitalCalls')&&a[0])) return rows;         /* asked for one investor: that person's own rows */
  const c=await WALL.ctx(o,side);
  switch(n){
    case 'investors': return rows.filter(u=>c.P.has(u.id)||(m.top&&isTop(u)));
    case 'investments': return rows.filter(i=>c.DEALS.has(i.id));
    case 'classes': case 'metrics': return rows.filter(r=>c.DEALS.has(r.investment_id));
    case 'entities': case 'balances': case 'rawPositions': return rows.filter(r=>c.P.has(r.investor_id));
    case 'transactionsAll': case 'transactionsFor': case 'transactionsForPositions': case 'portalTransactions': case 'callReceipts': return rows.filter(r=>c.POS.has(r.position_id));
    case 'documents': return rows.filter(d=>c.P.has(d.investor_id)||c.E.has(d.entity_id)||(ownerless(d)&&((d.sponsor===side&&(!d.investment_id||c.DEALS.has(d.investment_id)))||(!d.sponsor&&!d.hidden&&c.DEALS.has(d.investment_id)))));
    case 'documentOpens': return rows.filter(r=>c.P.has(r.profile_id)||c.P.has(r.viewed_as));
    case 'interestRequests': return rows.filter(r=>c.P.has(r.investor_id));
    case 'entityAccess': return rows.filter(r=>c.E.has(r.entity_id));
    case 'capitalCalls': return rows.filter(k=>c.DEALS.has(k.investment_id)).map(k=>({...k,items:(k.items||[]).filter(i=>c.POS.has(i.position_id))}));
    case 'notes': return c.P.has(a[0])?rows:[];
    case 'holdingChanges': return rows.filter(r=>c.P.has(r.investor_id)&&(!r.to_investor_id||c.P.has(r.to_investor_id)));
    case 'formRequests': case 'feedback': return rows.filter(r=>r.sponsor===side);
    case 'einOnFile': return rows.filter(r=>c.E.has(r.entity_id));
    case 'activity': return rows.filter(r=>((r.sides||[]).includes(side)||(m.top&&!(r.sides||[]).length))&&(!r.admin_only||effRole()!=='viewer'));   /* as the database's rule; a top owner with "Both sides" off: this company's lines */
    case 'formSlots': { const ok=new Set((await RAW(o,'formRequests')).filter(r=>r.sponsor===side).map(r=>r.id)); return rows.filter(x=>ok.has(x.request_id)); }   /* by the request's company, as the database's rule */
    case 'changeRequests': case 'contactRequests': return rows.filter(r=>c.P.has(r.investor_id));
  }
  return rows; }
/* ---------- shared deals ----------
   A deal has a host company. Shared = the other company's investors hold positions in it too. The host keeps the deal's facts
   (status, classes, NOI) and posts for the whole deal; each company keeps its own investors. */
const hostHere=x=>!!x&&(bothNow()||x.host===viewSide());          /* may this screen change the deal's facts? (the database has the last word) */
const otherOf=x=>SIDES.find(k=>k!==(viewSide()||x.host))||'';     /* the company on the other side of the wall for this deal */
const dealPills=x=>(x.shared?`<span class="pill acc" data-shared-pill title="Both companies have holders in this deal">Shared</span>`:'')+((bothNow()||x.host!==viewSide())&&x.host?`<span class="pill" data-host-pill title="The company that keeps this deal's facts and posts for the whole deal">Host: ${esc(x.host)}</span>`:'')+viewPill(x);
/* The other company's holders in a shared deal, in the form this company may see them: 'masked' = one row per position with a label
   ("Kestrel Investor 2": numbered 1, 2, 3 within the deal, per company, in the order of the hidden company-wide number; one person keeps
   one number on every row and call line of the deal) and numbers, or 'combined' = one line per class. No name, email, account or document either way.
   A company's live team asks the database, which hands out nothing more. A top owner working as one company, a role preview and the
   demo hold the real rows, so the same shape is worked out here by the same rule (database functions other_side_holders,
   other_side_total, other_side_calls). null = nothing to show (not shared, or both companies are already on screen). */
async function otherSide(x){ if(!x||!x.shared||!S.user||!isStaff(S.user.role)||S.viewAs) return null;
  const m=WALL.mode(); const live=LIVE&&!isTop(S.user); if(!m&&!live) return null;
  const view=(await api.settings()).other_side_view==='masked'?'masked':'combined';
  if(live){ try{ const [rows,calls]=await Promise.all([api.otherSideRows(x.id,view),api.otherSideCalls(x.id)]); return {view,rows,calls}; }catch(e){ console.warn('other side not available',e&&e.message); return null; } }
  const side=m.side; const [people,bals,calls]=await Promise.all([RAW(api,'investors'),RAW(api,'balances'),RAW(api,'capitalCalls')]); const P=by(people,'id');
  const inDeal=bals.filter(b=>b.investment_id===x.id);
  const dealCalls=calls.filter(c=>c.investment_id===x.id); const items=dealCalls.flatMap(c=>(c.items||[]).map(i=>({...i,call:c})));
  const theirs=inDeal.filter(b=>P[b.investor_id]&&P[b.investor_id].sponsor&&P[b.investor_id].sponsor!==side);
  const seq={}, no=new Map(); [...new Set(theirs.map(b=>b.investor_id))].map(id=>P[id]).sort((a,b)=>(a.alias_no??Infinity)-(b.alias_no??Infinity)||(a.id<b.id?-1:a.id>b.id?1:0)).forEach(u=>no.set(u.id,seq[u.sponsor]=(seq[u.sponsor]||0)+1));
  const label=u=>`${SIDE_NAME[u.sponsor]||u.sponsor} Investor ${no.get(u.id)}`; const own=b=>b.ownership_pct==null?null:Number(b.ownership_pct);   /* the balance row's own figure: the position's units over the whole class, both companies */
  const num=b=>{ const mine=items.filter(i=>i.position_id===b.position_id); return {units:Number(b.units)||0,contributed:Number(b.contributed)||0,distributed:Number(b.distributed)||0,capital_balance:Number(b.capital_balance)||0,call_due:sum(mine,i=>i.amount_due),call_received:sum(mine,i=>i.received_amount)}; };
  const theirPos=new Set(theirs.map(b=>b.position_id)); const theirItems=items.filter(i=>theirPos.has(i.position_id)); const posOf=by(theirs,'position_id');
  if(view==='masked') return {view,
    rows:theirs.map(b=>({label:label(P[b.investor_id]),no:no.get(b.investor_id),class_name:b.class_name||'',...num(b),ownership_pct:own(b)})).sort((a,b)=>a.no-b.no||String(a.class_name).localeCompare(String(b.class_name))).map(({no,...r})=>r),
    calls:theirItems.map(i=>({call_id:i.call_id,label:label(P[posOf[i.position_id].investor_id]),no:no.get(posOf[i.position_id].investor_id),at:String(i.call.call_date||''),class_name:posOf[i.position_id].class_name||'',amount_due:Number(i.amount_due)||0,received_amount:Number(i.received_amount)||0,status:i.status,lines:1}))
      .sort((a,b)=>a.at.localeCompare(b.at)||String(a.call_id).localeCompare(String(b.call_id))||a.no-b.no||a.class_name.localeCompare(b.class_name)||a.amount_due-b.amount_due).map(({no,at,...r})=>r)};
  const g=new Map(); for(const b of theirs){ const k=b.share_class_id||''; const r=g.get(k)||{class_name:b.class_name||'',who:new Set(),units:0,contributed:0,distributed:0,capital_balance:0,call_due:0,call_received:0,pct:null}; const n=num(b); r.who.add(b.investor_id); if(own(b)!=null) r.pct=(r.pct||0)+own(b); for(const f of ['units','contributed','distributed','capital_balance','call_due','call_received']) r[f]+=n[f]; g.set(k,r); }
  const all=new Set(theirs.map(b=>b.investor_id)).size; const cg=new Map(); for(const i of theirItems){ const r=cg.get(i.call_id)||{call_id:i.call_id,label:null,class_name:null,amount_due:0,received_amount:0,status:null,lines:0}; r.amount_due+=Number(i.amount_due)||0; r.received_amount+=Number(i.received_amount)||0; r.lines++; cg.set(i.call_id,r); }
  return {view,rows:[...g.values()].map(r=>({class_name:r.class_name,holders:r.who.size,holders_in_deal:all,units:r.units,contributed:r.contributed,distributed:r.distributed,capital_balance:r.capital_balance,ownership_pct:r.pct==null?null:Math.round(r.pct*1e4)/1e4,call_due:r.call_due,call_received:r.call_received})).sort((a,b)=>String(a.class_name).localeCompare(String(b.class_name))),calls:[...cg.values()]}; }
const otherTotals=os=>({n:os?os.rows.length:0,investors:os?(os.view==='masked'?new Set(os.rows.map(r=>r.label)).size:(os.rows[0]?Number(os.rows[0].holders_in_deal):0)):0,contributed:os?sum(os.rows,r=>r.contributed):0,distributed:os?sum(os.rows,r=>r.distributed):0,capital:os?sum(os.rows,r=>r.capital_balance):0});
/* The whole deal, per deal and per company (wave B): investors, contributed, distributed. A company's live team asks the database
   (whole_deal_totals: its own company's holders in its deals and, in a shared deal, the other company's; numbers only). A top owner,
   a role preview and the demo hold the rows, so the same figures are worked out here by the same rule. Answers a Map deal id ->
   {sides:{NWC:{investors,contributed,distributed},Kestrel:{…}}, investors, contributed, distributed}, or null when there is nothing to
   add (both companies already on screen, or the database step of wave B is not live yet: the screens then stay as before). */
async function wholeDeals(){ if(!S.user||!isStaff(S.user.role)||S.viewAs||bothNow()) return null;
  const live=LIVE&&!isTop(S.user); let rows;
  if(live){ rows=await api.wholeDealTotals(); if(!rows) return null; }
  else { const m=WALL.mode(); if(!m) return null; const side=m.side; const [people,bals,invs]=await Promise.all([RAW(api,'investors'),RAW(api,'balances'),RAW(api,'investments')]); const P=by(people,'id'), I=by(invs,'id'), g=new Map();
    for(const b of bals){ const i=I[b.investment_id], u=P[b.investor_id]; if(!i||!u||!u.sponsor||!(i.host===side||i.shared)||!(u.sponsor===side||i.shared)) continue;
      const k=b.investment_id+'|'+u.sponsor; const r=g.get(k)||{investment_id:b.investment_id,sponsor:u.sponsor,who:new Set(),contributed:0,distributed:0}; r.who.add(b.investor_id); r.contributed+=Number(b.contributed)||0; r.distributed+=Number(b.distributed)||0; g.set(k,r); }
    rows=[...g.values()].map(r=>({investment_id:r.investment_id,sponsor:r.sponsor,investors:r.who.size,contributed:r.contributed,distributed:r.distributed})); }
  const out=new Map(); for(const r of rows){ const d=out.get(r.investment_id)||{sides:{},investors:0,contributed:0,distributed:0}; const n={investors:Number(r.investors)||0,contributed:Number(r.contributed)||0,distributed:Number(r.distributed)||0};
    d.sides[r.sponsor]=n; d.investors+=n.investors; d.contributed+=n.contributed; d.distributed+=n.distributed; out.set(r.investment_id,d); }
  return out; }
/* "Northwind investors $… · Kestrel investors $…" under a whole-deal tile */
const bySide=(w,f,fmtf)=>SIDES.map(k=>`${SIDE_NAME[k]} ${fmtf((w.sides[k]||{})[f]||0)}`).join(' · ');
/* A posting answer, split by what this screen shows. A company's team gets its own lines and the other company's count and total.
   A top owner gets every line back; working as one company, the lines of positions not on screen are counted to the other company here. */
const splitAnswer=(r,known)=>{ const mine=(r.lines||[]).filter(l=>known(l.position_id)), rest=(r.lines||[]).filter(l=>!known(l.position_id));
  return {lines:mine,own:{positions:mine.length,amount:sum(mine,l=>l.amount)},other:{positions:Number(r.other.positions)+rest.length,amount:Number(r.other.amount)+sum(rest,l=>l.amount)}}; };
/* the panel on the deal page */
function otherSidePanel(x,os,own){ if(!os||!os.rows.length) return ''; const o=otherOf(x), t=otherTotals(os), calls=os.rows.some(r=>Number(r.call_due)||Number(r.call_received));
  const cells=r=>`<td class="r num">${fmt.units(r.units)}</td><td class="r num">${fmt.usd(r.contributed)}</td><td class="r num">${fmt.usd(r.distributed)}</td><td class="r num">${fmt.usd(r.capital_balance)}</td><td class="r num">${r.ownership_pct==null?'—':fmt.pct(r.ownership_pct,2)}</td>${calls?`<td class="r num">${fmt.usd(r.call_due)}</td><td class="r num">${fmt.usd(r.call_received)}</td>`:''}`;
  const heads=`<th class="r">Units</th><th class="r">Contributed</th><th class="r">Distributed</th><th class="r">Capital balance</th><th class="r">Ownership</th>${calls?'<th class="r">Calls due</th><th class="r">Calls received</th>':''}`;
  return `<div class="panel" id="otherSidePanel"><header><h2>${esc(o)} holders (${t.investors} investor${t.investors===1?'':'s'})</h2><span class="small muted">${os.view==='masked'?'Numbers only':'One line per class'}. Names, contact details and documents of ${esc(o)}'s investors stay with the ${esc(o)} team.</span></header>
    <div class="tablewrap"><table id="otherTbl"><thead><tr>${os.view==='masked'?'<th>Investor</th><th>Class</th>':'<th>Class</th><th class="r">Investors</th>'}${heads}</tr></thead><tbody>
    ${os.rows.map(r=>`<tr>${os.view==='masked'?`<td>${esc(r.label)}</td><td class="small">${esc(r.class_name||'')}</td>`:`<td>${esc(r.class_name||'')}</td><td class="r num">${r.holders}</td>`}${cells(r)}</tr>`).join('')}
    <tr class="total" id="wholeDealRow"><td colspan="2"><b>Whole deal</b> <span class="small muted">${esc(viewSide()||x.host)} and ${esc(o)} together</span></td><td class="r num"></td><td class="r num">${fmt.usd(own.contributed+t.contributed)}</td><td class="r num">${fmt.usd(own.distributed+t.distributed)}</td><td class="r num">${fmt.usd(own.capital+t.capital)}</td><td></td>${calls?'<td></td><td></td>':''}</tr>
    </tbody></table></div></div>`; }
/* a deal another company hosts: its facts are read here, changed there */
function lockHosted(v,x){ if(!x||!x.id||hostHere(x)) return;
  v.querySelectorAll('#invF,#noiF,#clsF').forEach(f=>{ f.querySelectorAll('input,select,textarea').forEach(i=>{ i.disabled=true; }); f.querySelectorAll('button').forEach(b=>{ b.hidden=true; }); (f.closest('.panel')||f).querySelectorAll('.pencil').forEach(b=>{ b.hidden=true; }); });   /* no pencil: nothing here can be opened for editing */
  v.querySelectorAll('#noiF,#clsF').forEach(f=>{ (f.closest('.body')||f).hidden=true; });   /* the two empty "add" forms have nothing to show */
  v.querySelectorAll('[data-mdel],[data-cdel],#dzPanel').forEach(e=>{ e.hidden=true; });
  const f=v.querySelector('#invF'); if(f) f.insertAdjacentHTML('beforebegin',`<div class="note" id="hostNote" style="margin:0 0 12px">${esc(x.name)} is hosted by <b>${esc(x.host)}</b>. Its status, description, classes and NOI are kept by the ${esc(x.host)} team; you see them here and cannot change them.</div>`); }
/* demo mode: the same refusal the live database gives a company's team, worked out from the person a call targets */
function writeTargets(api,n,a){ const st=api.s||{}; const E=st.entities||[], POS=st.positions||[], D=st.docs||[], N=st.notes||[]; const ofEnt=id=>(E.find(e=>e.id===id)||{}).investor_id; const ofPos=id=>(POS.find(x=>x.id===id)||{}).investor_id; const ofDoc=d=>d?(d.entity_id?ofEnt(d.entity_id):d.investor_id):null;
  switch(n){ case 'updateProfile': case 'setEmail': case 'setBlocked': case 'sendLink': case 'deleteInvestor': case 'removeLogin': case 'setRole': case 'deleteTeamMember': case 'addNote': return [a[0]];
    case 'deleteNote': return [(N.find(x=>x.id===a[0])||{}).investor_id]; case 'grantAccess': case 'revokeAccess': return [ofEnt(a[0]),a[1]]; case 'addContact': return [ofEnt(a[0]&&a[0].entity_id)];
    case 'addPosition': return [a[0]&&a[0].investor_id]; case 'updatePosition': case 'deletePosition': return [ofPos(a[0])];
    case 'addTransactions': return (a[0]||[]).map(r=>ofPos(r.position_id)); case 'setDiscountMark': return [ofPos(((st.txns||[]).find(x=>x.id===a[0])||{}).position_id)]; case 'uploadDocument': return [a[0]&&(a[0].entity_id?ofEnt(a[0].entity_id):a[0].investor_id)];
    case 'updateDocument': return [ofDoc(D.find(d=>d.id===a[0])),a[1]&&(a[1].entity_id?ofEnt(a[1].entity_id):a[1].investor_id)]; case 'deleteDocument': return [ofDoc(a[0])];
    default: return []; } }
function sideGuard(api,n,a){ const u=S.user; if(!u||!isStaff(u.role)||isTop(u)) return;   /* a top owner writes for both companies, as in the database */
  if(n==='updateProfile'&&a[1]&&'sponsor' in a[1]) throw new Error('Only a top owner can move an investor to the other company.');
  const ids=writeTargets(api,n,a).filter(Boolean); if(!ids.length) return; const all=[api.s.admin,...api.people()];
  if(ids.some(id=>{ const x=all.find(y=>y.id===id); return x&&x.sponsor!==u.sponsor; })) throw new Error(SIDE_RO); }
/* Email button (2026-12-10): always through the sign-in function's set_email, so every change is logged. For a person with a login the sign-in
   email changes with it (the database refuses any other way), and the question says so */
async function changeEmail(u,done){ const login=!!u.auth_user_id, name=u.full_name||'this person';
  const e=prompt(`Sign-in email for ${name}:`+(login?`\n\n${name} has a login: the sign-in email changes too. From now on they sign in with the new address. Nothing is emailed.`:''),u.email||''); if(e==null) return;
  const email=e.trim().toLowerCase(); if(!/^[^@\s%]+@[^@\s%]+\.[^@\s%]+$/.test(email)){ toast('That is not a valid email.'); return; }
  try{ const r=await api.setEmail(u.id,email); toast(r&&r.unchanged?`The email is already ${email}.`:login?`Email saved. ${name} now signs in with ${email}.`:'Email saved.'); done(); }catch(err){ toast('Could not save: '+(err.message||err)); } }
/* Edit details (item 1, Lena 2026-12-11): the team changes a person's name, phone and mailing address: the fields the
   investor changes under Profile. The email keeps its own button (it can change the sign-in email). Who may is the
   database's rule (profiles_role_guard): owners and admins of the person's company; owners only for a team member;
   top owners for anyone. Only the fields that changed are written; Save asks once. Each save adds an admin note (Kestrel
   plan of 2026-12-12, request 2): who, and each changed field, old → new. The note rule is the same as the save's
   (owners and admins of the person's company), so a refused save writes no note */
const DETAIL_KEYS=['full_name','phone','address_line1','address_line2','city','state','postal_code','country'];
const DETAIL_LABELS={full_name:'Full name',phone:'Phone',address_line1:'Address',address_line2:'Address line 2',city:'City',state:'State',postal_code:'ZIP / postal code',country:'Country'};
function editDetails(u,done){ const name=u.full_name||u.email||'this person';
  const shown=k=>k==='phone'?fmtPhone(u.phone||''):k==='country'?String(u.country||'US'):String(u[k]||'');
  const inp=(k,label,extra='')=>`<label>${label}<input name="${k}" value="${esc(shown(k))}"${extra}></label>`;
  const ov=document.createElement('div'); ov.className='overlay';
  ov.innerHTML=`<div class="modal" role="dialog" aria-modal="true" aria-labelledby="edT" style="width:min(640px,100%)"><h3 id="edT" style="color:var(--ink)">Contact details: ${esc(name)}</h3>
    <p class="small muted" style="margin:0">Name, phone and mailing address. The email has its own button.${isStaff(u.role)?'':' The investor can change the same details under Profile.'}</p>
    <form class="stack" id="edF">
      <div class="row">${inp('full_name','Full name',' required autocomplete="off"')}${inp('phone','Phone',' data-phone autocomplete="off"')}</div>
      <div class="eyebrow" style="margin-top:6px">Mailing address</div>
      ${inp('address_line1','Address',' placeholder="Street address" autocomplete="off"')}
      ${inp('address_line2','Address line 2',' placeholder="Apt, suite, floor (optional)" autocomplete="off"')}
      <div class="addr">${inp('city','City',' autocomplete="off"')}${inp('state','State',' autocomplete="off"')}</div>
      <div class="addr">${inp('postal_code','ZIP / postal code',' autocomplete="off"')}${inp('country','Country',' autocomplete="off"')}</div>
      <div class="toolbar" style="justify-content:flex-end"><button class="btn" type="button" id="edCancel">Cancel</button><button class="btn primary" type="submit">Save</button></div>
    </form></div>`;
  document.body.appendChild(ov); wirePhone(ov);
  const f=ov.querySelector('#edF'), close=()=>{ document.removeEventListener('keydown',keys); ov.remove(); };
  const keys=e=>{ if(e.key==='Escape'){ e.preventDefault(); close(); } };
  ov.querySelector('#edCancel').onclick=close; ov.onclick=e=>{ if(e.target===ov) close(); }; document.addEventListener('keydown',keys);
  setTimeout(()=>f.querySelector('input')?.focus(),0);
  f.onsubmit=async e=>{ e.preventDefault(); const fd=new FormData(f), p={};
    for(const k of DETAIL_KEYS){ let x=String(fd.get(k)||'').trim(); if(k==='phone'&&x) x=fmtPhone(x); if(x!==shown(k).trim()) p[k]=x||null; }
    if(!String(fd.get('full_name')||'').trim()){ toast('Type the full name.'); return; }
    if(!Object.keys(p).length){ close(); toast('Nothing changed.'); return; }
    if(!confirm(`Save the contact details of ${name}?`)) return;
    const note=`Details changed by ${S.user.full_name||S.user.email||'the team'}:\n`+Object.keys(p).map(k=>`${DETAIL_LABELS[k]}: ${shown(k).trim()||'(blank)'} → ${p[k]||'(blank)'}`).join('\n');   /* worked out before the save: the record may change under it */
    const b=f.querySelector('button[type=submit]'); b.disabled=true;
    try{ await api.updateProfile(u.id,p); }catch(err){ b.disabled=false; toast('Could not save: '+(err.message||err)); return; }
    close(); let warn='';
    try{ await api.addNote(u.id,note); }catch(err){ warn=' The admin note could not be saved: '+(err.message||err); }
    toast('Contact details saved.'+warn); done(); };
}
const me = () => S.viewAs || S.user;
/* Contacts (item 4): the labels the portal offers (the database keeps any text up to 40 characters), and one check of a contact's fields
   with the database's own texts */
const CONTACT_LABELS=['Adviser','Accountant','Spouse or partner','Family'];
/* what the contact is to the investor: one of the list, the person's own words, or nothing (Lena, 2026-12-14) */
const labelPick=whose=>`<label>They are ${whose}<select name="label">${CONTACT_LABELS.map(l=>`<option>${esc(l)}</option>`).join('')}<option value="__own">Other (write your own)</option><option value="">No label</option></select></label><label data-labelown hidden>Your own words<input name="label_own" maxlength="40" autocomplete="off" placeholder="e.g. Trustee"></label>`;
function wireLabelPick(root){ root.querySelectorAll('select[name=label]').forEach(sel=>{ const own=sel.form&&sel.form.querySelector('[data-labelown]'); if(!own) return; const show=()=>{ own.hidden=sel.value!=='__own'; }; sel.addEventListener('change',()=>{ show(); if(!own.hidden) own.querySelector('input').focus(); }); show(); }); }
function labelFrom(fd){ if(fd.get('label')!=='__own') return fd.get('label')||''; const t=String(fd.get('label_own')||'').trim(); if(!t) throw new Error('Write the label in your own words, or choose "No label".'); return t; }
const CONTACT_TAKEN='This email address cannot be a contact here: it already belongs to another login. Ask the investor for another address, or decline.';
function cleanContact(f){ const ctl=/[\u0000-\u001f\u007f]/, t=x=>String(x==null?'':x).trim(); const c={full_name:t(f.full_name),email:t(f.email).toLowerCase(),phone:t(f.phone)||null,label:t(f.label)||null};
  if(!c.full_name||c.full_name.length>120||ctl.test(c.full_name)) throw new Error("Give the contact's name (up to 120 characters).");
  if(c.email.length>254||!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(c.email)) throw new Error("Give the contact's email address.");
  if(c.label&&(c.label.length>40||ctl.test(c.label))) throw new Error('Please keep the label under 40 characters.');
  if(c.phone&&(c.phone.length>40||ctl.test(c.phone))) throw new Error('Please keep the phone number under 40 characters.');
  return c; }
const effRole = () => S.roleAs || (S.user && S.user.role);
/* password sign-in (2026-11-29): rules shared by the screens, the demo and the Edge Function */
const DEMO_PASSWORD='Demo-pass-1234';
const PASSWORD_RULE={min:8,test:p=>{ p=String(p||''); return p.length>=8&&/[a-z]/.test(p)&&/[A-Z]/.test(p)&&/\d/.test(p)&&/[^A-Za-z0-9]/.test(p); },text:'Use at least 8 characters with a lowercase letter, an uppercase letter, a number and a symbol.'};   /* matches the Supabase setting Lena chose on 2026-11-29 */
const SECURITY_QUESTIONS=['In what city were you born?','What was the name of your first pet?','What was the make of your first car?','What is your mother\'s maiden name?','What was the name of your elementary school?','What is the name of the street you grew up on?','What was your first job?','What is the last name of your favorite teacher?','In what city did you meet your spouse or partner?','What is the first name of your childhood best friend?'];
const IDLE_MS=15*60*1000;   /* signed out after 15 minutes without a click, key or scroll */
const SESSION_ENDED='Your session ended. Please sign in again.';   /* the server ended this browser's session (a new password, a setup link, Block, a sign-out elsewhere): said on the sign-in page, never as an error (2026-12-09) */
const root = document.getElementById('root');
/* a destructive action: list what goes, and make the admin type the name before Delete is enabled */
function confirmDanger({title,summary=[],word,button='Delete',note='',warning='This cannot be undone.',choose=null}){   /* choose: {label, options:[{v,l}], value}; then it answers with the chosen value instead of true */
  return new Promise(resolve=>{
    const ov=document.createElement('div'); ov.className='overlay';
    ov.innerHTML=`<div class="modal" role="dialog" aria-modal="true" aria-labelledby="mdlT"><h3 id="mdlT">${esc(title)}</h3>
      ${summary.length?`<ul class="small">${summary.map(x=>`<li>${esc(x)}</li>`).join('')}</ul>`:''}${note?`<div class="note small">${esc(note)}</div>`:''}
      ${choose?`<label class="small">${esc(choose.label)}<select id="mdlSel">${choose.options.map(o=>`<option value="${esc(o.v)}" ${o.v===choose.value?'selected':''}>${esc(o.l)}</option>`).join('')}</select></label>`:''}
      <p class="small muted" style="margin:0">${esc(warning)}${word?` Type <b>${esc(word)}</b> to confirm.`:''}</p>
      ${word?`<input id="mdlIn" autocomplete="off" spellcheck="false" aria-label="Type the name to confirm" placeholder="${esc(word)}">`:''}
      <div class="toolbar" style="justify-content:flex-end"><button class="btn" id="mdlCancel" type="button">Cancel</button><button class="btn danger solid" id="mdlOk" type="button" ${word?'disabled':''}>${esc(button)}</button></div></div>`;
    document.body.appendChild(ov);
    const inp=ov.querySelector('#mdlIn'), ok=ov.querySelector('#mdlOk'), cancel=ov.querySelector('#mdlCancel'); const prev=document.activeElement;
    const done=v=>{ document.removeEventListener('keydown',keys); ov.remove(); if(prev&&prev.focus) prev.focus(); resolve(v); };
    const keys=e=>{ if(e.key==='Escape'){ e.preventDefault(); done(false); } if(e.key==='Tab'){ const f=[inp,cancel,ok].filter(x=>x&&!x.disabled); const i=f.indexOf(document.activeElement); e.preventDefault(); f[(i+(e.shiftKey?-1:1)+f.length)%f.length].focus(); } };
    if(inp){ inp.oninput=()=>{ ok.disabled=inp.value.trim()!==word; }; inp.onkeydown=e=>{ if(e.key==='Enter'&&!ok.disabled) ok.onclick(); }; }
    cancel.onclick=()=>done(false); ok.onclick=()=>done(choose?ov.querySelector('#mdlSel').value:true); ov.onclick=e=>{ if(e.target===ov) done(false); };
    document.addEventListener('keydown',keys); setTimeout(()=>(inp||ov.querySelector('#mdlSel')||ok).focus(),0);
  });
}
/* §10: US phone numbers display and save as (555) 123-4567; numbers with a +country code are left alone */
function fmtPhone(v){ v=String(v||'').trim(); if(!v||v.startsWith('+')) return v; const d=v.replace(/\D/g,''); const n=d.length===11&&d[0]==='1'?d.slice(1):d; if(n.length!==10) return v; return `(${n.slice(0,3)}) ${n.slice(3,6)}-${n.slice(6)}`; }
function wirePhone(root){ root.querySelectorAll('input[data-phone]').forEach(inp=>{ inp.addEventListener('input',()=>{ const v=inp.value; if(v.trim().startsWith('+')) return; const d=v.replace(/\D/g,'').slice(0,10); inp.value=d.length>6?`(${d.slice(0,3)}) ${d.slice(3,6)}-${d.slice(6)}`:d.length>3?`(${d.slice(0,3)}) ${d.slice(3)}`:d.length?`(${d}`:''; }); }); }
/* §11: saved-details forms are read-only until the pencil is clicked; Save asks once, Cancel puts the values back.
   The form's own submit handler does the saving, so nothing else changes. Viewers never see the pencil (applyRole). */
function lockForm(f,{confirm:msg='Save these changes?'}={}){
  if(!f||f.dataset.locked) return; f.dataset.locked='1'; f.classList.add('locked');
  const fields=[...f.querySelectorAll('input,select,textarea')]; const already=new Set(fields.filter(x=>x.disabled));
  const submits=[...f.querySelectorAll('button[type=submit],button:not([type])')];
  const header=f.closest('.panel')?.querySelector(':scope > header');
  const pencil=document.createElement('button'); pencil.type='button'; pencil.className='btn sm pencil'; pencil.setAttribute('aria-label','Edit'); pencil.innerHTML='&#9998; Edit';
  const bar=document.createElement('div'); bar.className='editbar'; bar.hidden=true; bar.innerHTML='<button class="btn primary" type="button" data-save>Save</button><button class="btn" type="button" data-cancel>Cancel</button>';
  const lock=()=>{ fields.forEach(x=>{ x.disabled=true; }); submits.forEach(b=>{ b.hidden=true; }); bar.hidden=true; pencil.hidden=false; f.classList.add('locked'); };
  const unlock=()=>{ fields.forEach(x=>{ if(!already.has(x)) x.disabled=false; }); bar.hidden=false; pencil.hidden=true; f.classList.remove('locked'); const first=fields.find(x=>!x.disabled); if(first) first.focus(); };
  pencil.onclick=unlock;
  bar.querySelector('[data-cancel]').onclick=()=>{ f.reset(); lock(); };
  bar.querySelector('[data-save]').onclick=()=>{ if(!confirm(msg)) return; f.requestSubmit(); };   /* fields stay enabled so FormData carries them; the page re-renders locked after a save */
  (header||f).appendChild(pencil); if(!header) pencil.style.marginBottom='8px';
  f.appendChild(bar); lock();
}
/* a small modal with a few fields and a live preview of what will change; resolves with FormData or null */
function formDialog({title,intro='',fields=[],button='Save',preview=null}){
  return new Promise(resolve=>{
    const ov=document.createElement('div'); ov.className='overlay';
    ov.innerHTML=`<div class="modal" role="dialog" aria-modal="true" aria-labelledby="fdT"><h3 id="fdT" style="color:var(--ink)">${esc(title)}</h3>${intro?`<p class="small muted" style="margin:0">${intro}</p>`:''}<form class="stack" id="fdF">${fields.map(([n,l,t,val])=>`<label>${esc(l)}<input name="${n}" type="${t}" ${t==='number'?'step="0.01" min="0.01" required':''} ${t==='date'?'required':''} value="${esc(val==null?'':val)}"></label>`).join('')}<div class="note small" id="fdPrev" hidden></div><div class="toolbar" style="justify-content:flex-end"><button class="btn" type="button" id="fdCancel">Cancel</button><button class="btn primary" type="submit">${esc(button)}</button></div></form></div>`;
    document.body.appendChild(ov); const f=ov.querySelector('#fdF'), pv=ov.querySelector('#fdPrev');
    const upd=()=>{ if(preview){ pv.innerHTML=preview(new FormData(f)); pv.hidden=false; } }; upd(); f.oninput=upd;
    const done=v=>{ document.removeEventListener('keydown',keys); ov.remove(); resolve(v); };
    const keys=e=>{ if(e.key==='Escape'){ e.preventDefault(); done(null); } };
    ov.querySelector('#fdCancel').onclick=()=>done(null); f.onsubmit=e=>{ e.preventDefault(); done(new FormData(f)); }; ov.onclick=e=>{ if(e.target===ov) done(null); };
    document.addEventListener('keydown',keys); setTimeout(()=>f.querySelector('input')?.focus(),0);
  });
}
function toast(msg){ if(String(msg).includes(SESSION_ENDED)) return; if(/^Error/.test(String(msg))) S.lastErr=String(msg).slice(0,300); sentryShown(msg);   /* the sign-in page says it already */
  document.querySelectorAll('.toast').forEach(x=>x.remove()); const t=document.createElement('div'); t.className='toast'; t.setAttribute('role','status'); t.setAttribute('aria-live','polite'); t.textContent=msg; document.body.appendChild(t); setTimeout(()=>t.remove(),3200); }
function routeHash(view,param){ let h='#/'+view; if(param!=null){ try{ const j=JSON.stringify(param); if(j.length<1500) h+='?'+encodeURIComponent(j); }catch(e){} } return h; }
function parseRoute(hash){ const m=/^#\/([a-z]+)(?:\?(.*))?$/.exec(hash||''); if(!m) return null; let param=null; if(m[2]){ try{ param=JSON.parse(decodeURIComponent(m[2])); }catch(e){} }
  /* the hash is attacker-controlled (a pasted link): keep plain values only; the ledger's draft is the one object the pages expect, and its values are kept plain too */
  if(param&&typeof param==='object'&&!Array.isArray(param)){ const plain=o=>Object.fromEntries(Object.entries(o).filter(([,v])=>v==null||['string','number','boolean'].includes(typeof v))); const d=param.draft&&typeof param.draft==='object'&&!Array.isArray(param.draft)?plain(param.draft):null; param=plain(param); if(d) param.draft=d; } else if(param!==null&&typeof param==='object') param=null;
  return {view:m[1],param}; }
function go(view,param=null,{replace=false}={}){ if(view==='admin'&&param&&param.tab==='bulk') param={...param,tab:'documents',report:'uploads'};   /* the old Bulk upload tab lives under Documents */
  if(view==='admin'&&param&&(param.tab==='calls'||param.tab==='payments')) param={...param,tab:'transactions',focus:param.tab==='calls'?'calls':'history'};   /* old Ledger tabs → Capital activity → Transactions & capital calls */
  S.view=view; S.param=param; fbTrail(view,param); const h=routeHash(view,param); if(location.hash!==h){ try{ history[replace?'replaceState':'pushState']({v:view},'',h); }catch(e){} } render(); window.scrollTo(0,0); }
window.addEventListener('popstate',()=>{ const r=parseRoute(location.hash); if(r&&S.user){ S.view=r.view; S.param=r.param; render(); } });

/* feedback: the last pages opened (names only), sent with a report so the team sees the way to the problem */
const fbPageName=(view,param)=>String(view||'')+(param&&param.tab?':'+param.tab:'');
function fbTrail(view,param){ const n=fbPageName(view,param), T=S.trail||(S.trail=[]); if(n&&T[T.length-1]!==n){ T.push(n); if(T.length>6) T.shift(); } }
/* which deal, folder or tab was open: short plain values only (ids and names of pages, never typed text) */
function fbContext(param){ if(!param||typeof param!=='object') return null; const o={}; for(const k of ['id','tab','inv','folder','report','focus']){ const x=param[k]; if((typeof x==='string'||typeof x==='number')&&String(x).length<=60) o[k]=x; }
  const j=JSON.stringify(o); return j.length>2&&j.length<=200?j:null; }

/* ---------------------------------------------------------------- error tracking (Sentry, free plan; Task AZ)
   On only when sites/<site>/site.json has a sentryDsn (the build then loads vendor/sentry-*.js) and the page runs live.
   Errors only: no session replay, no tracing, no breadcrumbs, no page address, no user, no IP kept (Sentry setting).
   Nothing personal leaves the page: a program error (TypeError and the like) is sent with its text, emails, ids,
   long numbers, keys and the query part of addresses masked; any other error (a refusal from the database can quote a
   value) is sent without its text. With each report: the site, the page and tab, who (investor or team), the browser
   and the last pages opened (page names only). At most 10 reports a page load; network drops are not reported. */
const SENTRY_ENGINE=/^(TypeError|ReferenceError|RangeError|SyntaxError|URIError|EvalError)$/;
const SENTRY_NOISE=/^(Failed to fetch|Load failed|NetworkError when attempting to fetch resource|ResizeObserver loop)/;
/* the text the browser gives a program error when a toast shows it (the page caught it, so no stack is left) */
const SENTRY_BUG=/is not a function|Cannot read propert|Cannot set propert|is not defined|is not iterable|undefined is not an object|null is not an object|is not a constructor|Maximum call stack|can't access property|has no properties|Assignment to constant/;
function sentryMask(s){ return String(s==null?'':s)
  .replace(/\b(https?:\/\/[^\s'"<>?#]*)[?#][^\s'"<>]*/g,'$1')
  .replace(/[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/g,'[email]')
  .replace(/\b[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}\b/gi,'[id]')
  .replace(/\beyJ[\w-]+\.[\w-]+(\.[\w-]*)?/g,'[token]').replace(/\bsb_[a-z]+_[\w-]+/g,'[key]')
  .replace(/\d[\d,. ]{2,}\d/g,'[number]').slice(0,300); }
function sentryBrowser(){ const u=navigator.userAgent||'', v=re=>{ const m=re.exec(u); return m?' '+m[1]:''; };
  const b=/Edg\//.test(u)?'Edge'+v(/Edg\/(\d+)/):/Firefox\/|FxiOS\//.test(u)?'Firefox'+v(/(?:Firefox|FxiOS)\/(\d+)/):/Chrome\/|CriOS\//.test(u)?'Chrome'+v(/(?:Chrome|CriOS)\/(\d+)/):/Safari\//.test(u)?'Safari'+v(/Version\/(\d+)/):'other';
  return b+(/Mobi|iPhone|iPad|Android/.test(u)?' (phone or tablet)':''); }
function sentryClean(ev){
  for(const x of (ev.exception&&ev.exception.values)||[]){
    const frames=(x.stacktrace&&x.stacktrace.frames)||[], raw=String(x.value||'');
    if(frames.some(f=>/^[a-z-]*extension:/.test(f.filename||f.abs_path||''))) return null;   /* a browser add-on, not the portal */
    if(raw.includes(SESSION_ENDED)||x.type==='AbortError') return null;
    if(SENTRY_ENGINE.test(x.type||'')){ if(SENTRY_NOISE.test(raw)) return null; x.value=sentryMask(raw); }
    else if(!x.type&&(ev.message!=null||ev.logentry)) x.value=sentryMask(raw);   /* the stack Sentry adds to our own toast report: its text is already masked */
    else x.value='(text not sent: it can quote a value)';
    for(const f of frames){ for(const k of ['filename','abs_path']) if(f[k]) f[k]=String(f[k]).replace(/[?#].*$/,'').slice(0,200); delete f.vars; delete f.pre_context; delete f.context_line; delete f.post_context; }
    if(x.mechanism) delete x.mechanism.data;
  }
  if(ev.message!=null) ev.message=sentryMask(typeof ev.message==='string'?ev.message:ev.message.formatted||ev.message.message);
  if(ev.logentry) ev.logentry={message:sentryMask(ev.logentry.message||ev.logentry.formatted)};
  for(const k of ['user','request','breadcrumbs','extra','contexts','server_name','modules','fingerprint_extra']) delete ev[k];
  let page='', who='signed out', trail='';
  try{ page=fbPageName(S.view,S.param); trail=(S.trail||[]).join(' > ');
    if(S.user) who=S.viewAs?'team, View as':isStaff(S.user.role)?'team':'investor'; }catch(e){}
  ev.tags={site:SIDE, page:sentryMask(page).slice(0,60)||'none', who, browser:sentryBrowser()};
  if(trail) ev.contexts={portal:{last_pages:sentryMask(trail)}};
  return ev; }
function sentryStart(){ const Sn=window.Sentry; if(!LIVE||!SITE.sentryDsn||!Sn) return null;
  let left=10; const h=location.hostname, env=/--/.test(h)?'preview':/^(localhost|127\.)/.test(h)?'local':'live';
  try{ const client=new Sn.BrowserClient({ dsn:SITE.sentryDsn, environment:env, transport:Sn.makeFetchTransport, stackParser:Sn.defaultStackParser,
      integrations:[Sn.functionToStringIntegration(),Sn.globalHandlersIntegration(),Sn.linkedErrorsIntegration(),Sn.dedupeIntegration()],
      sendDefaultPii:false, sendClientReports:false, maxBreadcrumbs:0, beforeBreadcrumb:()=>null,
      beforeSend:ev=>{ const out=sentryClean(ev); if(!out||left<=0) return null; left--; return out; } });
    const scope=Sn.getCurrentScope(); scope.setClient(client); client.init(); return scope;
  }catch(e){ console.warn('error tracking not started',e&&e.message); return null; } }
function sentryShown(msg){ try{ if(SENTRY&&SENTRY_BUG.test(String(msg))) SENTRY.captureMessage('Shown as an error: '+sentryMask(msg),'error'); }catch(e){} }   /* try: a toast before the start line is not an error */
const SENTRY=sentryStart();
/* ---------- searchable pickers (hundreds of investors don't fit a plain dropdown) ---------- */
const PICK={};
function pick(id,name,items,{sel='',blank=null,required=true}={}){
  PICK[id]={items,blank,sel,side:(bothNow()&&PICK[id]&&PICK[id].side)||''};   /* the company choice stays while a form redraws itself */
  /* a top owner gets more help: a search that lists the matches under the box, and (both companies shown) a company switch.
     Each team's own view is as before. (Lena, 2026-12-14) */
  const top=topNow(), two=bothNow()&&SIDES.every(x=>items.some(i=>sideOf(i)===x));
  const chips=two?`<div class="pick-sides" role="group" aria-label="Company">${['',...SIDES].map(x=>`<button type="button" class="pick-s${x===PICK[id].side?' on':''}" data-pick="${id}" data-side="${x}">${x?esc(x)+' only':'Both companies'}</button>`).join('')}</div>`:'';
  return `<div class="pick">${chips}<input type="search" class="pick-f" data-pick="${id}" ${top?'data-list="1" ':''}placeholder="${top?`Search ${items.length}: type a name or email, then click the right line (or press Enter)`:`Type to filter ${items.length} …`}" aria-label="Filter" autocomplete="off"><select id="${id}" name="${name}" ${required?'required':''}>${pickOpts(id,'')}</select></div>`;
}
const sideOf = i => (/ · (NWC|Kestrel)(?: no\. \d+)?$/.exec(i.l)||[])[1]||'';   /* the company at the end of a line (sideTag) */
function pickOpts(id,q){
  const P=PICK[id]; q=(q||'').trim().toLowerCase(); let its=P.items.filter(i=>(!q||i.l.toLowerCase().includes(q))&&(!P.side||sideOf(i)===P.side));
  /* best matches first: a line that starts with what was typed, then a word that starts with it, then the rest */
  if(q){ const rank=i=>{ const l=i.l.toLowerCase(); return l.startsWith(q)?0:(' '+l).includes(' '+q)?1:2; }; its=its.map((i,n)=>[rank(i),n,i]).sort((a,b)=>a[0]-b[0]||a[1]-b[1]).map(x=>x[2]); }
  const opt=i=>`<option value="${esc(i.v)}" ${i.v===P.sel?'selected':''}>${esc(i.l)}</option>`, shown=its.slice(0,400);
  const grouped=bothNow()&&!P.side&&SIDES.every(x=>shown.some(i=>sideOf(i)===x));
  const body=grouped?[...SIDES,''].map(x=>{ const g=shown.filter(i=>sideOf(i)===x); return g.length?`<optgroup label="${x?esc(x)+' ('+g.length+')':'Other'}">${g.map(opt).join('')}</optgroup>`:''; }).join(''):shown.map(opt).join('');
  return (P.blank!=null?`<option value="">${esc(P.blank)}</option>`:'')+body
    +(its.length>400?`<option disabled>… ${its.length-400} more — keep typing to narrow</option>`:'')+(!its.length?'<option disabled value="">No match</option>':'');
}
/* For a top owner, typing in the search box opens the matches as a list right under it: click one, or press Enter for the
   first. An empty box is the plain drop-down again. Wired once for the whole page, so every screen that draws a picker
   has it (the deal page's "Add an investor" had none: Lena, 2026-12-14). */
const pickEl = id => ({ s:document.getElementById(id), inp:document.querySelector(`.pick-f[data-pick="${id}"]`) });
function pickShut(s){ s.removeAttribute('size'); s.classList.remove('open'); }
function pickFill(id){ const {s,inp}=pickEl(id); if(!s||!inp||!PICK[id]) return; PICK[id].sel=s.value; s.innerHTML=pickOpts(id,inp.value);
  const n=s.querySelectorAll('option,optgroup').length; if(inp.dataset.list&&inp.value.trim()&&n){ s.size=Math.min(9,Math.max(2,n)); s.classList.add('open'); } else pickShut(s); }
function wirePicks(){ if(wirePicks.on) return; wirePicks.on=true;
  document.addEventListener('input',e=>{ const inp=e.target.closest?.('.pick-f'); if(inp) pickFill(inp.dataset.pick); });
  document.addEventListener('keydown',e=>{ const inp=e.target.closest?.('.pick-f'); if(!inp||e.key!=='Enter') return; e.preventDefault(); if(!inp.dataset.list) return;
    const {s}=pickEl(inp.dataset.pick), o=s&&[...s.options].find(x=>x.value&&!x.disabled); if(o&&inp.value.trim()){ s.value=o.value; pickShut(s); s.dispatchEvent(new Event('change',{bubbles:true})); } });
  document.addEventListener('click',e=>{ const b=e.target.closest?.('.pick-s');
    if(b){ e.preventDefault(); const id=b.dataset.pick; if(!PICK[id]) return; PICK[id].side=b.dataset.side; document.querySelectorAll(`.pick-s[data-pick="${id}"]`).forEach(x=>x.classList.toggle('on',x===b)); pickFill(id); return; }
    const s=e.target.closest?.('.pick select.open'); if(s&&s.value) pickShut(s); });
  document.addEventListener('change',e=>{ const s=e.target.closest?.('.pick select.open'); if(s) pickShut(s); });
}
wirePicks();
/* which company: shown only to a top owner looking at both companies, where two people (or one person's two records) can look alike */
const sideTag = u => bothNow()&&u&&u.sponsor?` · ${u.sponsor}${u.alias_no?' no. '+u.alias_no:''}`:'';
const investorLabel = u => `${u.full_name||u.email||'?'}${u.entity_name?' — '+u.entity_name:''}${u.email?' ('+u.email+')':''}${sideTag(u)}`;
/* Investor → Account: who a document belongs to. Account-level docs (entity_id) resolve their investor through the account;
   investor-level docs (investor_id only) are "all accounts"; neither = everyone who holds the deal / the firm. */
const docOwner=(d,ENT,P)=>{ if(d.entity_id){ const e=ENT[d.entity_id]; return {investor:(e&&P[e.investor_id])||null,entity:e||null}; } if(d.investor_id) return {investor:P[d.investor_id]||null,entity:null}; return {investor:null,entity:null}; };
const ownerLines=(d,ENT,P,INV)=>{ const o=docOwner(d,ENT,P); if(d.hidden) return o.investor?`<b>${esc(o.investor.full_name||o.investor.email||'')}</b><div class="small muted">needs an account</div>`:'<span class="pill warn">No owner</span>'; if(o.entity) return `<b>${esc(o.investor?.full_name||o.investor?.email||'?')}</b><div class="small muted">› ${esc(o.entity.name)}</div>`; if(o.investor) return `<b>${esc(o.investor.full_name||o.investor.email||'')}</b><div class="small muted">› all accounts</div>`; return `<span class="muted">${d.investment_id?'Everyone holding '+esc(INV?.[d.investment_id]?.name||'the deal'):'All investors'}</span>`; };
const accountsOf=(invId,entities,rows,dealId)=>entities.filter(e=>e.investor_id===invId&&(!dealId||!rows||rows.some(b=>b.entity_id===e.id&&b.investment_id===dealId))).sort((a,b)=>a.name.localeCompare(b.name));
/* the two-step owner picker: Investor (holders of the deal, or everyone) then Account (that investor's accounts; default = all accounts).
   Values: investor_id + entity_id; a chosen account wins (entity_id set, investor_id null). */
function ownerPicker(prefix,{deal=null,investor='',entity='',lps,entities,rows,blank='Everyone who holds it',labels=['Investor','Account']}){
  const holders=deal?new Set(rows.filter(b=>b.investment_id===deal).map(b=>b.investor_id)):null;
  const items=lps.filter(u=>!holders||holders.has(u.id)).map(u=>({v:u.id,l:(u.full_name||u.email||'')+sideTag(u)})).sort((a,b)=>a.l.localeCompare(b.l));
  return `<div class="row owner-pick" data-pick="${prefix}" data-deal="${deal||''}"><label>${labels[0]}${pick(prefix+'Inv','investor_id',items,{sel:investor,blank,required:false})}</label><label>${labels[1]}<select id="${prefix}Ent" name="entity_id">${accountOpts(investor,entities,rows,deal,entity)}</select></label></div>`;
}
const accountOpts=(invId,entities,rows,deal,sel)=>{ if(!invId) return '<option value="">— choose the investor first —</option>'; let acc=accountsOf(invId,entities,rows,deal); if(!acc.length) acc=accountsOf(invId,entities); return `<option value="">Investor — all accounts</option>${acc.map(e=>`<option value="${e.id}" ${e.id===sel?'selected':''}>${esc(e.name)}</option>`).join('')}`; };
function wireOwnerPickers(v,{entities,rows}){ v.querySelectorAll('.owner-pick').forEach(w=>{ const prefix=w.dataset.pick; const si=w.querySelector('#'+prefix+'Inv'), se=w.querySelector('#'+prefix+'Ent'); si.onchange=()=>{ se.innerHTML=accountOpts(si.value,entities,rows,w.dataset.deal||null,''); }; }); }
const ownerFrom=fd=>{ const e=fd.get('entity_id')||null, i=fd.get('investor_id')||null; return e?{entity_id:e,investor_id:null}:{entity_id:null,investor_id:i}; };
const cleanTitle=t=>String(t||'').replace(/ — needs owner.*$/,'');
/* Investor Communication attachments (2026-11-20): a post carries document ids; only the ones the reader may see are linked */
const attachLinks=(x,docs)=>{ const ds=(x.document_ids||[]).map(id=>(docs||[]).find(d=>d.id===id)).filter(Boolean); return ds.length?`<div class="small att">Attached: ${ds.map(d=>`<a href="#" data-doc="${d.id}">${esc(cleanTitle(d.title))}</a>`).join(' · ')}</div>`:''; };
const fileTitle=n=>String(n||'').replace(/\.[A-Za-z0-9]{2,5}$/,'').replace(/[_]+/g,' ').replace(/\s+/g,' ').trim();
const distinctGuesses=note=>{ const m=String(note||'').match(/^(?:Best guesses|Needs account):\s*(.*)$/); if(!m) return note||''; const seen=[]; for(const x of m[1].split('|')){ const n=x.replace(/\s*\(\d+\)\s*$/,'').trim(); if(n&&!seen.includes(n)) seen.push(n); } return seen.join(' · '); };
const positionLabel = b => `${b.investor?.full_name||b.investor?.email||''} · ${b.entity_name||'—'} · ${b.investment?.name||''} · ${b.class_name||''}${sideTag(b.investor)}`;

/* ---------- derived numbers ---------- */
function totals(bals){
  const contributed=sum(bals,b=>b.contributed), distributed=sum(bals,b=>b.distributed), capital=sum(bals,b=>b.capital_balance), t12=sum(bals,b=>b.distributed_t12m), committed=sum(bals,b=>b.committed);
  return {committed,contributed,distributed,capital,t12,yield:contributed>0?t12/contributed*100:null};
}
/* ---------- "Investors see", one setting per deal (2026-12-08): full / amount / hidden ----------
   The database enforces it for an investor's login (the read rules and my_limited_holdings()). The demo half and
   "View as" (a team login reads everything) apply the same rule here, in loadMine() and limitFundLines(). */
const VIEW_LEVELS=[['full','Full (everything)'],['amount','Amount invested only'],['hidden','Hidden']];
const VIEW_LABEL={full:'Full',amount:'Amount only',hidden:'Hidden'};
const viewOf = i => (i&&i.investor_view)||'full';
const viewPill = i => viewOf(i)==='full'?'':`<span class="pill warn" data-view-pill title="${viewOf(i)==='amount'?'Investors see only the deal name and the amount they invested':'Investors do not see this deal at all'}. The team sees everything.">Investors see: ${VIEW_LABEL[viewOf(i)]}</span>`;
/* positions in "amount" deals, cut down to what an investor may read: deal name, account, money paid in */
const limitedFrom = (bals,INV) => bals.filter(b=>viewOf(INV[b.investment_id])==='amount').map(b=>({position_id:b.position_id,investment_id:b.investment_id,name:(INV[b.investment_id]||{}).name||'',investor_id:b.investor_id,entity_id:b.entity_id,entity_name:b.entity_name,contributed:b.contributed}));
/* totals of the full positions plus the paid-in amount of the limited ones (nothing else of those is known to the investor) */
function totalsWith(ps,lim){ const t=totals(ps); const extra=sum(lim||[],l=>l.contributed); return {...t,contributed:t.contributed+extra,limited:extra}; }
/* what a fund owns, as an investor may see it: a hidden deal is left out, an "amount" deal keeps its name and the fund's paid-in amount */
function limitFundLines(fh,INV){ return fh.filter(h=>viewOf(INV[h.investment_id])!=='hidden').map(h=>viewOf(INV[h.investment_id])==='amount'?{investment_id:h.investment_id,name:h.name,fund_contributed:h.fund_contributed,fund_total_capital:h.fund_total_capital,my_fund_capital:h.my_fund_capital,status:null,kind:null,market:null,fund_distributed:null,fund_capital:null,fund_units:null,fund_ownership_pct:null}:h); }
function byYear(txns,f){ const m={}; for(const t of txns){ if(!f(t)) continue; const y=(t.date_sent||t.date_of_record).slice(0,4); m[y]=(m[y]||0)+Number(t.amount||0);} return m; }
const paidOn = t => t.date_sent||t.date_of_record;

/* ---------- SVG bar chart by year ---------- */
function yearChart(m,label){
  const ys=Object.keys(m).sort(); if(!ys.length) return `<div class="empty">No ${label} yet.</div>`;
  const W=560,H=170,pl=56,pb=28,pt=12; const max=Math.max(...ys.map(y=>m[y]))||1; const bw=(W-pl-12)/ys.length;
  const ticks=[0,.5,1].map(f=>f*max);
  let s=`<svg class="chart" viewBox="0 0 ${W} ${H}" role="img" aria-label="${esc(label)} by year">`;
  for(const t of ticks){ const y=pt+(H-pt-pb)*(1-t/max); s+=`<line x1="${pl}" x2="${W-8}" y1="${y}" y2="${y}" stroke="var(--line)"/><text x="${pl-6}" y="${y+4}" text-anchor="end">${fmt.usdk(t)}</text>`; }
  ys.forEach((y,i)=>{ const h=(H-pt-pb)*(m[y]/max); const x=pl+i*bw+bw*.2; s+=`<rect x="${x}" y="${H-pb-h}" width="${bw*.6}" height="${h}" rx="3" fill="var(--accent-2)"/><text x="${x+bw*.3}" y="${H-pb+16}" text-anchor="middle" fill="var(--ink)">${y}</text><text x="${x+bw*.3}" y="${H-pb-h-5}" text-anchor="middle">${fmt.usdk(m[y])}</text>`; });
  return s+'</svg>';
}

/* ---------- icons ---------- */
const I={
  clock:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/></svg>',
  home:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M3 11l9-8 9 8v10a1 1 0 0 1-1 1h-5v-7H9v7H4a1 1 0 0 1-1-1z"/></svg>',
  bld:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="4" y="3" width="16" height="18" rx="1"/><path d="M8 7h2M14 7h2M8 11h2M14 11h2M8 15h2M14 15h2M10 21v-3h4v3"/></svg>',
  cash:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="2" y="6" width="20" height="12" rx="2"/><circle cx="12" cy="12" r="3"/><path d="M6 12h.01M18 12h.01"/></svg>',
  doc:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M14 3H6a1 1 0 0 0-1 1v16a1 1 0 0 0 1 1h12a1 1 0 0 0 1-1V8z"/><path d="M14 3v5h5M9 13h6M9 17h6"/></svg>',
  star:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M12 3l2.8 5.7 6.2.9-4.5 4.4 1.1 6.2L12 17.3 6.4 20.2l1.1-6.2L3 9.6l6.2-.9z"/></svg>',
  user:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="8" r="4"/><path d="M4 21a8 8 0 0 1 16 0"/></svg>',
  mail:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="5" width="18" height="14" rx="2"/><path d="M3 7l9 6 9-6"/></svg>',
  help:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="9"/><path d="M9.5 9.5a2.5 2.5 0 1 1 3.6 2.2c-.7.4-1.1 1-1.1 1.8M12 17h.01"/></svg>',
  cog:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.7 1.7 0 0 0 .3 1.8l.1.1a2 2 0 1 1-2.8 2.8l-.1-.1a1.7 1.7 0 0 0-1.8-.3 1.7 1.7 0 0 0-1 1.5V21a2 2 0 1 1-4 0v-.1a1.7 1.7 0 0 0-1.1-1.5 1.7 1.7 0 0 0-1.8.3l-.1.1a2 2 0 1 1-2.8-2.8l.1-.1a1.7 1.7 0 0 0 .3-1.8 1.7 1.7 0 0 0-1.5-1H3a2 2 0 1 1 0-4h.1a1.7 1.7 0 0 0 1.5-1.1 1.7 1.7 0 0 0-.3-1.8l-.1-.1a2 2 0 1 1 2.8-2.8l.1.1a1.7 1.7 0 0 0 1.8.3H9a1.7 1.7 0 0 0 1-1.5V3a2 2 0 1 1 4 0v.1a1.7 1.7 0 0 0 1 1.5 1.7 1.7 0 0 0 1.8-.3l.1-.1a2 2 0 1 1 2.8 2.8l-.1.1a1.7 1.7 0 0 0-.3 1.8V9a1.7 1.7 0 0 0 1.5 1H21a2 2 0 1 1 0 4h-.1a1.7 1.7 0 0 0-1.5 1z"/></svg>',
};
const statusPill = s => `<span class="pill ${s==='Active'?'good':''}">${esc(String(s||'').toUpperCase())}</span>`;   /* §1 (2026-11-13): Active / Inactive only */
const offPill = s => `<span class="pill ${({Open:'good','Closing Soon':'warn','Coming Soon':'acc',Closed:''})[s]||''}">${esc(s)}</span>`;

/* ---------- capital calls (phase 2 item 3) ---------- */
/* items for the investor being shown, joined to their positions; `open` = not yet paid */
async function myCalls(positions){
  const calls=await api.capitalCalls(me().id); const POS=by(positions,'position_id');
  const items=calls.flatMap(c=>c.items.map(i=>({...i,call:c,pos:POS[i.position_id],outstanding:Math.max(Number(i.amount_due)-Number(i.received_amount||0),0)}))).filter(i=>i.pos);
  const open=items.filter(i=>['awaiting','opted_in','partial'].includes(i.status)).sort((a,b)=>a.call.due_date.localeCompare(b.call.due_date));
  return {items,open,awaiting:open.filter(i=>i.status==='awaiting'),due:sum(open,i=>i.outstanding)};   /* declined and received calls stop counting toward "Currently due" */
}
const callStatus = i => { const past=i.call.due_date<todayISO(); switch(i.status){
  case 'opted_in': return `<span class="pill warn">Opted in — please wire funds per the notice</span>`;
  case 'partial':  return `<span class="pill warn">Partially received — ${fmt.usd2(i.outstanding)} outstanding</span>`;
  case 'received': return `<span class="pill good">Funds received${i.received_on?' '+fmt.date(i.received_on):''}</span>`;
  case 'declined': return `<span class="pill">Declined</span>`;
  default:         return past?`<span class="pill warn">Due date passed — contact investor relations</span>`:`<span class="pill acc">Awaiting your response · due ${fmt.date(i.call.due_date)}</span>`; } };
const canAnswerCall = i => ['awaiting','opted_in','declined'].includes(i.status)&&i.call.due_date>=todayISO()&&!(me()&&me().is_contact);   /* a contact reads a call; only the investor answers (database rule) */
function callsTable(items,docs,{showInvestment=true}={}){
  return `<div class="tablewrap"><table class="sortable"><thead><tr>${showInvestment?'<th>Investment</th>':''}<th>Call</th><th>Entity · class</th><th class="r">Amount</th><th>Due date</th><th>Status</th></tr></thead><tbody>
    ${items.map(i=>{const d=i.call.document_id?(docs||[]).find(x=>x.id===i.call.document_id):null; return `<tr>${showInvestment?`<td><b>${esc(i.pos.investment?.name||'')}</b></td>`:''}<td style="white-space:normal;min-width:160px">${esc(i.call.title)}${i.call.note?`<div class="small muted">${esc(i.call.note)}</div>`:''}<div class="acts" style="justify-content:flex-start;flex-wrap:wrap;align-items:center;margin-top:6px">${canAnswerCall(i)&&i.status!=='opted_in'?`<button class="btn sm primary" data-respond="${i.id}|opted_in">Opt in</button>`:''}${canAnswerCall(i)&&i.status!=='declined'?`<button class="btn sm" data-respond="${i.id}|declined">Decline</button>`:''}${d?`<a href="#" data-doc="${d.id}" class="small">Open notice</a>`:''}</div></td><td style="white-space:normal">${esc(i.pos.entity_name||'')}${i.pos.class_name?' · '+esc(i.pos.class_name):''}</td><td class="r num"><b>${fmt.usd2(i.amount_due)}</b></td><td>${fmt.date(i.call.due_date)}</td><td style="white-space:normal">${callStatus(i)}</td></tr>`}).join('')}
  </tbody></table></div>`;
}
/* the investor's answer: opting in only marks the call; nothing about money changes until the team records the wire */
async function respondTo(spec){ const [id,st]=spec.split('|'); if(S.viewAs){ toast('Admin preview: only the investor can answer.'); return false; }
  if(!confirm(st==='opted_in'?'Opt in to this capital call? Nothing changes until your wire is received; you can change your answer until the due date.':'Decline this capital call? You can change your answer until the due date.')) return false;
  try{ await api.respondCall(id,st); toast(st==='opted_in'?'Thank you. Please wire funds per the notice.':'Noted. You can change your answer until the due date.'); render(); return true; }catch(err){ toast('Error: '+(err.message||err)); return false; } }
/* the first time an investor opens the portal with a call waiting for them: a notice before the dashboard */
function maybeCallModal(cc,docs){
  const waiting=cc.items.filter(i=>i.status==='awaiting'&&i.call.due_date>=todayISO());
  if(!waiting.length||S.callModalShown||(me()&&me().is_contact)) return; S.callModalShown=true;
  const ov=document.createElement('div'); ov.className='overlay';
  ov.innerHTML=`<div class="modal" role="dialog" aria-modal="true" aria-labelledby="ccmT" style="width:min(660px,100%)"><h3 id="ccmT" style="color:var(--ink)">Capital call${waiting.length>1?'s':''} awaiting your response</h3>
    ${S.viewAs?'<div class="note small">Admin preview — only the investor can answer.</div>':''}
    ${waiting.map(i=>{ const d=i.call.document_id?(docs||[]).find(x=>x.id===i.call.document_id):null; return `<div class="update"><b>${esc(i.pos.investment?.name||'')} — ${esc(i.call.title)}</b><div class="small">${fmt.usd2(i.amount_due)} · due ${fmt.date(i.call.due_date)}${i.pos.entity_name?' · '+esc(i.pos.entity_name):''}${i.pos.class_name?' · '+esc(i.pos.class_name):''}</div>${i.call.note?`<p class="small muted" style="margin:4px 0">${esc(i.call.note)}</p>`:''}${d?`<a href="#" data-doc="${d.id}">Open the notice</a>`:''}<div class="toolbar" style="margin-top:8px"><button class="btn primary sm" data-respond="${i.id}|opted_in" ${S.viewAs?'disabled':''}>Opt in</button><button class="btn sm" data-respond="${i.id}|declined" ${S.viewAs?'disabled':''}>Decline</button></div></div>`; }).join('')}
    <div class="toolbar" style="justify-content:flex-end"><button class="btn" id="ccLater" type="button">Decide later</button></div></div>`;
  document.body.appendChild(ov); const prev=document.activeElement;
  const keys=e=>{ if(e.key==='Escape'){ e.preventDefault(); close(); } if(e.key==='Tab'){ const f=[...ov.querySelectorAll('button:not([disabled]),a[href]')]; if(!f.length) return; const i=f.indexOf(document.activeElement); if(e.shiftKey&&i<=0){ e.preventDefault(); f[f.length-1].focus(); } else if(!e.shiftKey&&i===f.length-1){ e.preventDefault(); f[0].focus(); } } };
  const close=()=>{ document.removeEventListener('keydown',keys); ov.remove(); if(prev&&prev.focus) prev.focus(); };   /* accessibility (Pass A 78): Esc closes, focus stays inside and returns on close */
  document.addEventListener('keydown',keys); setTimeout(()=>(ov.querySelector('.modal button:not([disabled]),#ccLater')||ov).focus(),0);
  ov.querySelector('#ccLater').onclick=close; ov.onclick=e=>{ if(e.target===ov) close(); };
  wire(ov,{docs});
}

/* ---------- account statements (phase 2 item 2) ----------
   One statement per investor per period, computed from the ledger with the same rules as position_balances:
   closing = opening + contributions (Investment + Transfer In + Conversion To − Transfer Out − Conversion From) + adjustments − return of capital. */
const isoDate = d => new Date(d.getTime()-d.getTimezoneOffset()*60000).toISOString().slice(0,10);
function periodChoices(){
  const d=new Date(); const y=d.getFullYear(), q=Math.floor(d.getMonth()/3); const out=[];
  const quarter=(yy,qq,toDate)=>({label:`Q${qq+1} ${yy}${toDate?' to date':''}`,start:`${yy}-${String(qq*3+1).padStart(2,'0')}-01`,end:toDate?todayISO():isoDate(new Date(yy,qq*3+3,0))});
  out.push(quarter(y,q,true));
  for(let i=1;i<=8;i++){ let qq=q-i, yy=y; while(qq<0){qq+=4;yy--;} out.push(quarter(yy,qq,false)); }
  for(let i=0;i<4;i++){ const yy=y-i; out.push({label:`${yy}${i===0?' year to date':' full year'}`,start:`${yy}-01-01`,end:i===0?todayISO():`${yy}-12-31`}); }
  return out;
}
function statementRows(positions, txns, start, end){
  const contrib=t=>['Investment','Transfer In','Conversion To'].includes(t.activity), out=t=>['Transfer Out','Conversion From'].includes(t.activity), adj=t=>t.activity==='Capital Balance Adjustment', roc=t=>isDist(t)&&t.classification==='Return of Capital';
  const amt=a=>sum(a,t=>t.amount), cap=a=>amt(a.filter(contrib))-amt(a.filter(out))+amt(a.filter(adj))-amt(a.filter(roc));
  const unitsOf=a=>sum(a.filter(t=>['Investment','Transfer In','Conversion To'].includes(t.activity)),t=>t.units)-sum(a.filter(t=>['Transfer Out','Conversion From'].includes(t.activity)),t=>t.units);
  const M=txByPos(txns);
  return positions.map(p=>{
    const all=M.get(p.position_id)||[]; const ts=all.filter(t=>t.date_of_record<=end); const before=ts.filter(t=>t.date_of_record<start), inP=ts.filter(t=>t.date_of_record>=start);
    if(all.length&&!ts.length) return null;   /* opened after the period: not on this statement */
    if(!ts.length){ /* manual position without a ledger: carried at its typed-in balance */
      const manual=Number(p.capital_balance||0); return {p,opening:manual,contributions:0,adjustments:0,distributions:0,roc:0,closing:manual,units:Number(p.units||0),activity:[],manual:true,n:0}; }
    return {p,opening:cap(before),contributions:amt(inP.filter(contrib))-amt(inP.filter(out)),adjustments:amt(inP.filter(adj)),distributions:amt(inP.filter(isDist)),roc:amt(inP.filter(roc)),closing:cap(ts),units:unitsOf(ts),activity:inP,manual:false,n:ts.length};
  }).filter(r=>r&&(r.n>0||r.manual)).sort((a,b)=>(a.p.investment?.sort_order||0)-(b.p.investment?.sort_order||0)||String(a.p.investment?.name||'').localeCompare(String(b.p.investment?.name||''))||String(a.p.entity_name||'').localeCompare(String(b.p.entity_name||'')));
}
function statementHTML({investor:u, rows, limited=[], period, st}){
  const tot=k=>sum(rows,r=>r[k]);
  const act=rows.flatMap(r=>r.activity.map(t=>({...t,row:r}))).sort((a,b)=>a.date_of_record.localeCompare(b.date_of_record)||String(a.id).localeCompare(String(b.id)));
  const byKind={}; for(const t of act.filter(isDist)){ const k=t.classification||'General'; byKind[k]=(byKind[k]||0)+Number(t.amount||0); }
  const addr=[u.address_line1,u.address_line2,[u.city,u.state].filter(Boolean).join(', ')+(u.postal_code?' '+u.postal_code:'')].map(x=>(x||'').trim()).filter(Boolean);
  const ents=[...new Set([...rows.map(r=>r.p.entity_name),...limited.map(l=>l.entity_name)].filter(Boolean))];
  return `<article class="stmt">
    <header class="stmt-head"><div><img src="${esc(SITE.logoLight)}" alt="${esc(FIRM)}" height="24" style="height:24px;width:auto"><div class="small muted" style="margin-top:4px">Investor account statement</div></div>
      <div class="r"><h2>${esc(period.label)}</h2><div class="small muted">${fmt.date(period.start)} – ${fmt.date(period.end)}</div></div></header>
    <div class="stmt-meta"><div><b>${esc(u.full_name||u.email||'')}</b>${ents.length?`<br>${ents.map(esc).join('<br>')}`:''}${addr.length?'<br><span class="muted">'+addr.map(esc).join('<br>')+'</span>':''}</div>
      <div class="small muted" style="text-align:right">Prepared ${fmt.date(todayISO())}${u.external_contact_id?'<br>Investor ID '+esc(u.external_contact_id):''}<br>${esc(st.ir_name||'Investor Relations')} · ${esc(st.ir_email||IR_EMAIL)}${st.ir_phone?'<br>'+esc(st.ir_phone):''}</div></div>
    <div><h3>Capital account summary</h3><div class="tablewrap"><table><thead><tr><th>Investment</th><th>Entity · class</th><th class="r">Units</th><th class="r">Opening balance</th><th class="r">Contributions</th><th class="r">Distributions</th><th class="r">Return of capital</th><th class="r">Adjustments</th><th class="r">Closing balance</th></tr></thead><tbody>
      ${rows.map(r=>`<tr><td><b>${esc(r.p.investment?.name||'')}</b></td><td>${esc(r.p.entity_name||'')}${r.p.class_name?' · '+esc(r.p.class_name):''}${r.manual?' <span class="small muted">(no ledger)</span>':''}</td><td class="r num">${fmt.units(r.units)}</td><td class="r num">${fmt.usd2(r.opening)}</td><td class="r num">${fmt.usd2(r.contributions)}</td><td class="r num">${fmt.usd2(r.distributions)}</td><td class="r num">${fmt.usd2(r.roc)}</td><td class="r num">${fmt.usd2(r.adjustments)}</td><td class="r num"><b>${fmt.usd2(r.closing)}</b></td></tr>`).join('')}
      ${limited.map(l=>`<tr data-lim="${l.investment_id}"><td><b>${esc(l.name)}</b></td><td>${esc(l.entity_name||'')}</td><td colspan="7" class="r"><span class="num"><b>${fmt.usd2(l.contributed)}</b></span></td></tr>`).join('')}
      ${rows.length?`<tr class="total"><td colspan="2">Total</td><td></td><td class="r num">${fmt.usd2(tot('opening'))}</td><td class="r num">${fmt.usd2(tot('contributions'))}</td><td class="r num">${fmt.usd2(tot('distributions'))}</td><td class="r num">${fmt.usd2(tot('roc'))}</td><td class="r num">${fmt.usd2(tot('adjustments'))}</td><td class="r num">${fmt.usd2(tot('closing'))}</td></tr>`:''}
    </tbody></table></div>${rows.length?`<p class="small muted" style="margin:6px 0 0">Closing balance includes adjustments, such as a class discount, so it can differ from Contributed on other pages.</p>`:''}</div>
    <div class="stmt-grid">
      <div><h3>Distributions in period</h3>${Object.keys(byKind).length?`<table><tbody>${Object.entries(byKind).sort((a,b)=>b[1]-a[1]).map(([k,v])=>`<tr><td>${esc(k)}</td><td class="r num">${fmt.usd2(v)}</td></tr>`).join('')}<tr class="total"><td>Total distributions</td><td class="r num">${fmt.usd2(tot('distributions'))}</td></tr></tbody></table>`:'<p class="small muted">No distributions in this period.</p>'}</div>
    </div>
    <div><h3>Activity in period</h3>${act.length?`<div class="tablewrap"><table><thead><tr><th>Date</th><th>Investment</th><th>Entity · class</th><th>Activity</th><th>Note</th><th class="r">Units</th><th class="r">Amount</th></tr></thead><tbody>
      ${act.map(t=>`<tr><td>${fmt.date(t.date_of_record)}</td><td>${esc(t.row.p.investment?.name||'')}</td><td>${esc(t.row.p.entity_name||'')}${t.row.p.class_name?' · '+esc(t.row.p.class_name):''}</td><td>${esc(actLabel(t))}</td><td class="small muted">${esc(t.note||'')}</td><td class="r num">${t.units?fmt.units(t.units):''}</td><td class="r num">${fmt.usd2(t.amount)}</td></tr>`).join('')}
    </tbody></table></div>`:'<p class="small muted">No activity in this period.</p>'}</div>
    <footer class="small muted"><b>Important information.</b> This statement has not been audited and is provided for informational purposes only. It does not constitute a tax document, an offer to sell or a solicitation of an offer to buy any security, and it should not be relied upon for tax, legal, regulatory or other governmental purposes. For tax reporting, please refer to your Schedule K-1. Information presented is believed to be accurate as of the date prepared but is subject to change without notice. Past performance is not indicative of future results. Questions: ${esc(st.ir_email||IR_EMAIL)}.</footer>
  </article>`;
}
/* period picker shared by the investor page and the admin tab */
function periodToolbar(sel,custom){
  const ch=periodChoices();
  return `<select id="stP">${ch.map(c=>`<option value="${c.start}|${c.end}|${esc(c.label)}" ${!custom&&c.start===sel.start&&c.end===sel.end?'selected':''}>${esc(c.label)}</option>`).join('')}<option value="custom" ${custom?'selected':''}>Custom dates…</option></select>
    <span id="stCustom" style="display:${custom?'inline-flex':'none'};gap:6px;align-items:center;flex-wrap:wrap"><input type="date" id="stFrom" value="${sel.start}" style="width:auto"><span class="muted">to</span><input type="date" id="stTo" value="${sel.end}" style="width:auto"><button class="btn sm" id="stApply" type="button">Apply</button></span>`;
}
function wirePeriod(v,onPick){
  const p=v.querySelector('#stP'); if(!p) return;
  p.onchange=()=>{ if(p.value==='custom'){ v.querySelector('#stCustom').style.display='inline-flex'; return; } const [start,end,label]=p.value.split('|'); onPick({start,end,label}); };
  const ap=v.querySelector('#stApply'); if(ap) ap.onclick=()=>{ const start=v.querySelector('#stFrom').value, end=v.querySelector('#stTo').value; if(!start||!end||start>end){ toast('Choose a start date on or before the end date.'); return; } onPick({start,end,label:'Custom period',custom:true}); };
}
function resolvePeriod(P){ const ch=periodChoices(); return P&&P.start&&P.end?{start:P.start,end:P.end,label:P.label||'Custom period',custom:!!P.custom||!ch.some(c=>c.start===P.start&&c.end===P.end)}:ch[1]; }

async function vStatement(v){
  const {positions,limited,txns}=await loadMine(); const st=await api.settings(); const u=me();
  const sel=resolvePeriod(S.param); const rows=statementRows(positions,txns,sel.start,sel.end);
  const from=(S.param&&S.param.from)||'dashboard';
  v.innerHTML=`${demoBanner()}<div class="pagehead noprint"><div><button class="btn sm" data-go="${esc(from)}">← ${from==='documents'?'Documents':'Dashboard'}</button><h1 style="margin-top:8px">Account statement</h1><p>Choose a period. Download PDF opens your browser's print dialog: choose "Save as PDF".</p></div>
    <div class="toolbar">${periodToolbar(sel,sel.custom)}<button class="btn primary" id="stPdf" type="button">Download PDF</button></div></div>
    ${rows.length||limited.length?statementHTML({investor:u,rows,limited,period:sel,st}):'<div class="panel"><div class="empty">No positions to report.</div></div>'}`;
  wirePeriod(v,per=>go('statement',{...per,from})); v.querySelector('#stPdf').onclick=()=>window.print(); wire(v,{});
}

/* the ledger screens live under one rail entry with sub-tabs (Distribution · Transaction · Capital calls · History) */
/* Documents sub-tabs: one per document type, then (wave D, once the database has it) Bank forms and Forms, then Document uploads.
   View-only never reads a bank form, so has no Bank forms tab */
const DOC_SUBS=()=>[['tax','Tax documents','Tax Document'],['capital','Capital calls','Capital Call'],['subscription','Subscription documents','Subscription'],['other','Other','Other'],
  ...(S.waveD&&effRole()!=='viewer'?[['bank','Bank forms','Bank Form']]:[]),...(S.waveD?[['forms','Forms',null]]:[]),['uploads','Document uploads',null]];
const LEDGER_TABS=['distribute','transactions'];   /* Capital activity (2026-11-20): Post distribution · Transactions & capital calls; History lives in Reports → Full ledger */
const LEDGER_SUBTABS=[['distribute','Post distribution'],['transactions','Transactions & capital calls']];
const OFFER_TABS=['offerings','interest']; const OFFER_SUBTABS=[['offerings','Offerings'],['interest','Interest']];
const SETTINGS_TABS=['settings','team']; const SETTINGS_SUBTABS=[['settings','Settings'],['team','Team']];   /* 2026-11-20: Team lives under Settings */

/* ---------- render ---------- */
async function render(){
  if(!S.user){ return renderAuth(); }
  if(!S.user.password_set_at){ S.route=S.route||{view:S.view,param:S.param}; return renderSetup(); }   /* a deep link cannot skip "Set up your account" */
  idleWatch();
  S.register=false;
  /* which parts the database has (forms and requests, contacts, feedback, Change → Other investor): asked once, all at the same time.
     They were asked one after the other, each waiting for the last: up to four round trips before the first page (2026-12-15). */
  if(S.waveD===undefined){ const warm=S.viewAs||!isStaff(S.user.role)?loadMine():adminData(); warm.catch(()=>{}); }   /* first page after sign-in: the page's own data is asked for now, not after the checks below. It lands in the cache the page reads from */
  { const ask=async(key,fn,what)=>{ if(S[key]!==undefined) return; try{ S[key]=!!(await fn()); }catch(e){ console.warn(what+' not checked',e.message||e); S[key]=false; } };
    await Promise.all([ask('waveD',()=>api.waveD(),'wave D'),ask('contacts',()=>api.contactsOn(),'contacts'),ask('feedback',()=>api.feedbackOn(),'feedback'),
      isStaff(S.user.role)?ask('invMove',()=>api.investorMove(),'option 2'):null,isStaff(S.user.role)?ask('activity',()=>api.activityOn(),'activity log'):null]); }
  const isAdmin=isStaff(S.user.role); const myRole=effRole();
  const adminMode=isAdmin&&!S.viewAs;
  /* investor order per DESIGN_NOTES §5.1 — Documents is deliberately last (Jordan) */
  const navItems=[['dashboard','Dashboard',I.home],['investments','Investments',I.bld],['accounts','Accounts',I.user],['distributions','Distributions',I.cash],['offerings','Offerings',I.star],['profile','Profile',I.user],['contact','Contact',I.mail],['help','Help',I.help],['documents','Documents',I.doc]];   /* a contact sees the same pages as the investor (Lena, 2026-12-14) */
  /* admin navigation: firm overview, deals, then the admin tools (each an Admin tab) */
  /* §6: a tab with sub-tabs is an expandable group; the sub-tabs stay hidden until it is opened (or one of them is the page). Positions sits under Reports. */
  const adminNav=[['adminhome','Overview',I.home,null],['deals','Deals',I.bld,null],['admin','Investors',I.user,'investors'],
    {label:'Capital activity',icon:I.cash,children:[['Post distribution','distribute'],['Transactions & capital calls','transactions']]},
    {label:'Documents',icon:I.doc,children:DOC_SUBS().map(([k,l])=>[l,'documents',k])},
    ['admin','Statements',I.doc,'statements'],
    {label:'Reports',icon:I.doc,children:[['Positions by deal','reports','positions'],['Distributions by period','reports','distributions'],['Investor summary','reports','investors'],['Annual tax report','reports','tax'],['Full ledger','reports','ledger'],['Positions','positions']]},
    ['admin','Investor Communication',I.mail,'update'],{label:'Offerings',icon:I.star,children:[['Offerings','offerings'],['Interest','interest']]},['admin','Investments & NOI',I.cog,'assets'],{label:'Settings',icon:I.cog,children:[['Settings','settings'],['Team','team'],...(S.feedback?[['Feedback','feedback']]:[])]},
    ...(S.activity?[['admin','Activity log',I.clock,'activity']]:[])];   /* who changed what, and when (2026-12-17) */
  const who=me();
  const curTab=S.view==='admin'?(S.param?.tab||'investors'):(S.view==='investor'?'investors':null); const curRep=S.param?.report||(curTab==='documents'?'tax':'positions');
  const leafActive=(k,tab)=>tab?curTab===tab:(S.view===k||(k==='deals'&&S.view==='deal'));
  const childActive=c=>curTab===c[1]&&(!c[2]||curRep===c[2]);
  S.navOpen=S.navOpen||{};
  const navHtml=adminMode
    ? adminNav.map(it=>{ if(Array.isArray(it)){ const [k,l,ic,tab]=it; const act=leafActive(k,tab); return `<button class="${act?'active':''}" ${act?'aria-current="page"':''} data-go="${k}" ${tab?`data-tab-go="${tab}"`:''} title="${esc(l)}">${ic}<span class="lbl">${l}</span></button>`; }
        const anyAct=it.children.some(childActive); const open=anyAct||!!S.navOpen[it.label];
        return `<button class="group ${anyAct?'has-active':''}" data-group="${esc(it.label)}" aria-expanded="${open}" title="${esc(it.label)}">${it.icon}<span class="lbl">${it.label}</span><span class="chev" aria-hidden="true">${open?'▾':'▸'}</span></button>`
          +it.children.map(c=>{ const act=childActive(c); const pill=c[2]==='uploads'&&S.pendingDocs?`<span class="navpill" title="files waiting for an owner">${S.pendingDocs}</span>`:''; return `<button class="child ${act?'active':''}" ${act?'aria-current="page"':''} data-go="admin" data-tab-go="${c[1]}" ${c[2]?`data-report="${c[2]}"`:''} data-parent="${esc(it.label)}" ${open?'':'hidden'}>${c[0]}${pill}</button>`; }).join(''); }).join('')
    : navItems.map(([k,l,ic])=>{ const act=S.view===k||(k==='investments'&&S.view==='investment')||(k==='accounts'&&S.view==='account')||(k==='dashboard'&&S.view==='statement'); return `<button class="${act?'active':''}" ${act?'aria-current="page"':''} data-go="${k}" ${k==='accounts'?`data-nav-accounts ${S.multiAcct?'':'hidden'}`:''} title="${esc(l)}">${ic}<span class="lbl">${l}</span></button>`; }).join('');   /* Accounts shows only for investors with more than one account (loadMine sets S.multiAcct) */
  /* small phones get a dropdown of the same sections instead of a strip that has to be scrolled */
  const navSel=`<select class="navsel" id="navSel" aria-label="Section">${adminMode
    ? adminNav.map(it=>Array.isArray(it)?`<option value="${it[0]}|${it[3]||''}|" ${leafActive(it[0],it[3])?'selected':''}>${it[1]}</option>`:`<optgroup label="${esc(it.label)}">${it.children.map(c=>`<option value="admin|${c[1]}|${c[2]||''}" ${childActive(c)?'selected':''}>${c[0]}</option>`).join('')}</optgroup>`).join('')
    : navItems.filter(([k])=>k!=='accounts'||S.multiAcct).map(([k,l])=>`<option value="${k}||" ${(S.view===k||(k==='investments'&&S.view==='investment')||(k==='accounts'&&S.view==='account'))?'selected':''}>${l}</option>`).join('')}</select>`;
  const sig=[adminMode?'a':'i',who.id,S.viewAs?.id||'',S.roleAs||'',LIVE?'L':'D',S.both?'B':''].join('|');
  if(root.querySelector('.app')&&S._shell===sig){ root.querySelector('nav').innerHTML=navHtml; root.querySelector('#navSel').outerHTML=navSel; }   /* same shell: just refresh the active item, keep #view until the new page is ready */
  else { S._shell=sig; root.innerHTML=`
  <div class="app ${adminMode?'admin':'investor'} role-${esc(myRole)} ${railMin()?'rail-min':''}">
    <aside class="rail">
      <button class="railtoggle" id="railToggle" type="button" aria-label="${railMin()?'Expand sidebar':'Collapse sidebar'}" title="${railMin()?'Expand sidebar':'Collapse sidebar'}">${railMin()?'»':'«'}</button>
      <div class="brand">${logoImg(true,190)}<div class="sub">${adminMode?'Admin Portal':'Investor Portal'}</div></div>
      <nav>${navHtml}</nav>${navSel}
      <div class="foot">
        <div class="who small"><b>${esc(who.full_name||who.email||'')}</b><span class="muted">${esc(who.entity_name||'')}</span>${adminMode?`<span class="pill rolepill">${topNow()?'Top owner':ROLE_LABEL[myRole]||esc(myRole)}${S.roleAs?' · preview':''}</span>`:''}</div>
        ${adminMode&&topNow()?`<label class="small bothsw" title="Off: you work as the ${esc(SIDE)} team does on this site. On: both companies' investors and team are listed."><input type="checkbox" id="bothSides" ${S.both?'checked':''}> Both sides</label>`:''}
        ${LIVE?'':`<button class="btn sm" id="swapRole">Demo: switch to ${isAdmin?'investor':'admin'}</button>`}
        ${adminMode?'<button class="btn sm" id="refreshData" title="Reload everything from the database">Refresh data</button>':''}
        ${S.feedback&&!S.viewAs?'<button class="btn sm" id="fbOpen" title="Tell us about a problem, a question or a suggestion on this page">Feedback</button>':''}
        <button class="btn sm" id="signout">Sign out</button>
      </div>
    </aside>
    <main class="main"><div class="wrap">
      ${S.notice?`<div class="viewas" id="personNote" role="status" style="position:static"><span class="pill warn">Signed in</span><span>${esc(S.notice)}</span><button class="btn sm" id="noteOk" style="margin-left:auto">OK</button></div>`:''}
      ${S.viewAs?`<div class="viewas" role="status"><span class="pill warn">Admin preview</span><span>Viewing as <b>${esc(S.viewAs.full_name||S.viewAs.email||'')}</b>${S.viewAs.email?' · '+esc(S.viewAs.email):''}. Nothing can be changed here.</span><button class="btn sm" id="exitView" style="margin-left:auto">Exit preview</button></div>`:S.roleAs?`<div class="viewas" role="status"><span class="pill warn">Role preview</span><span>You are seeing the admin side as <b>${ROLE_LABEL[S.roleAs]}</b>${S.roleAsName?' ('+esc(S.roleAsName)+')':''} would. Nothing can be changed while previewing.</span><button class="btn sm" id="exitRole" style="margin-left:auto">Exit preview</button></div>`:''}
      <div id="view"><div class="empty">Loading…</div></div>
    </div></main>
  </div>`;
    const fbo=root.querySelector('#fbOpen'); if(fbo) fbo.onclick=feedbackDialog;
    root.querySelector('#signout').onclick=async()=>{ S.signingOut=true; await api.signOut(); S.user=null; S.viewAs=null; DATA.clear(); S._shell=null; render(); };
    const sw=root.querySelector('#swapRole'); if(sw) sw.onclick=async()=>{ api.asAdmin=!api.asAdmin; S.user=await loadUser(); S.viewAs=null; S._shell=null; landing(); };
    const bs=root.querySelector('#bothSides'); if(bs) bs.onchange=()=>{ S.both=bs.checked; try{ localStorage.setItem('nwc.both',S.both?'1':'0'); }catch(_){} S._shell=null; S.cache={}; render(); };
    const rf=root.querySelector('#refreshData'); if(rf) rf.onclick=()=>{ DATA.clear(); toast('Reloading from the database…'); render(); };
    const ex=root.querySelector('#exitView'); if(ex) ex.onclick=()=>{ S.viewAs=null; go('admin',{tab:'investors'}); };
    const nk=root.querySelector('#noteOk'); if(nk) nk.onclick=()=>{ S.notice=null; root.querySelector('#personNote')?.remove(); };
    const xr=root.querySelector('#exitRole'); if(xr) xr.onclick=()=>{ S.roleAs=null; S.roleAsName=null; S._shell=null; go('admin',{tab:'team'}); };
    const rt=root.querySelector('#railToggle'); if(rt) rt.onclick=()=>{ const app=root.querySelector('.app'); const min=!app.classList.contains('rail-min'); app.classList.toggle('rail-min',min); try{ localStorage.setItem('nwc.rail',min?'min':'full'); }catch(_){} rt.textContent=min?'»':'«'; rt.title=rt.ariaLabel=min?'Expand sidebar':'Collapse sidebar'; };
  }
  root.querySelectorAll('nav [data-go]').forEach(b=>b.onclick=()=>b.dataset.tabGo?go('admin',{tab:b.dataset.tabGo,...(b.dataset.report?{report:b.dataset.report}:{})}):go(b.dataset.go));
  root.querySelectorAll('nav [data-group]').forEach(b=>b.onclick=()=>{ const g=b.dataset.group; const open=b.getAttribute('aria-expanded')!=='true'; S.navOpen[g]=open; b.setAttribute('aria-expanded',String(open)); b.querySelector('.chev').textContent=open?'▾':'▸'; root.querySelectorAll('nav [data-parent]').forEach(c=>{ if(c.dataset.parent===g) c.hidden=!open; }); });
  const ns=root.querySelector('#navSel'); if(ns) ns.onchange=()=>{ const [k,tab,rep]=ns.value.split('|'); tab?go('admin',{tab,...(rep?{report:rep}:{})}):go(k); };
  const actBtn=root.querySelector('nav button.active'); if(actBtn&&window.innerWidth<=860) actBtn.scrollIntoView({block:'nearest',inline:'center'});
  const v=document.getElementById('view'); v.style.display='grid'; v.style.gap='22px';
  const seq=++S._seq; const slow=setTimeout(()=>{ if(S._seq===seq) v.innerHTML='<div class="empty">Loading…</div>'; },400); v.setAttribute('aria-busy','true');
  try{
    const fn={dashboard:vDashboard,investments:vInvestments,investment:vInvestment,accounts:vAccounts,account:vAccount,statement:vStatement,distributions:vDistributions,documents:vDocuments,offerings:vOfferings,profile:vProfile,contact:vContact,help:vHelp,admin:vAdmin,adminhome:vAdminHome,deals:vAdminDeals,deal:vAdminDeal,investor:vAdminInvestor}[S.view]||vDashboard;
    if(['admin','adminhome','deals','deal','investor'].includes(S.view)&&!isAdmin) return go('dashboard');
    if(adminMode&&['dashboard','investments','investment','accounts','account','statement','distributions','documents','offerings','profile','contact','help'].includes(S.view)) return go('adminhome');  /* admins land on the firm overview; View as shows an investor */
    await fn(v);
    /* a page asked for earlier can finish after the page asked for last (slow reads): it must not stay on screen.
       If the newer page is still loading it will replace this one; if it already finished, draw it again. */
    if(S._seq!==seq){ clearTimeout(slow); if(S._doneSeq===S._seq) render(); return; }
    applyRole(v); a11yNames(v); S._doneSeq=seq;
    if(S.view==='dashboard'&&!adminMode&&!S.viewAs) setTimeout(()=>{ if(S._doneSeq===seq&&S.view==='dashboard') welcomeTour(); },300);   /* the welcome tour, once (2026-12-19) */
    clearTimeout(slow); v.removeAttribute('aria-busy');
  }catch(e){ clearTimeout(slow); if(S._seq!==seq){ console.warn('an earlier page failed after a newer one was asked for',e&&e.message||e); if(S._doneSeq===S._seq) render(); return; } S._doneSeq=seq; v.removeAttribute('aria-busy'); console.error(e); v.innerHTML=`<div class="panel"><div class="body"><h3>Something went wrong loading this page</h3><p class="muted">Please try again. If it keeps happening, email ${esc(IR_EMAIL)}.</p><div class="toolbar"><button class="btn primary" id="retryView">Try again</button></div><details class="small muted" style="margin-top:10px"><summary>Details for support</summary>${esc(e.message||String(e))}</details></div></div>`; const rb=v.querySelector('#retryView'); if(rb) rb.onclick=()=>{ DATA.clear(); render(); }; }
}

/* §4: what a role may do is hidden, not left as buttons that fail. Viewers: every form read-only, every action control gone.
   Owner-only controls carry data-owner and are hidden for admins by CSS. The server enforces the same rules (RLS + admin-users). */
function applyRole(v){
  if(!isStaff(S.user.role)||S.viewAs||effRole()!=='viewer') return;
  v.querySelectorAll('form').forEach(f=>{ f.querySelectorAll('input,select,textarea').forEach(i=>{ i.disabled=true; }); f.querySelectorAll('button').forEach(b=>{ b.hidden=true; }); });
  const act='[data-del],[data-mdel],[data-udel],[data-cdel],[data-ddel],[data-gdel],[data-odel],[data-oedit],[data-assign],[data-block],[data-unblock],[data-setemail],[data-editdetails],[data-sendlink],[data-sponsor],[data-share],[data-revoke],[data-demote],[data-delteam],[data-addinv],[data-setrole],[data-edit],[data-undo],[data-paid],[data-unpaid],[data-delcall],[data-delnote],[data-rstat],[data-rnote],[data-rconv],[data-newinv],[data-om],[data-respondfor],[data-receipt],[data-undoreceipt],[data-hcchange],[data-hcundo],[data-respond],[data-confirm],[data-confirmall],[data-unfile],[data-fileunder],[data-dealdoc],[data-move],[data-upload-for],#delInv,#delInvestor,#addInv,#bulkSend,#selAll,.sel,#ccIssue,#bulkGo,#txPost,#txPreview,#newCancel,#cancelEdit';
  v.querySelectorAll(act).forEach(e=>{ e.hidden=true; }); v.querySelectorAll('.pencil').forEach(e=>{ e.hidden=true; });
  v.querySelectorAll('.btn.primary,.btn.danger').forEach(b=>{ if(!b.matches('[data-go],[data-tab-go],[data-viewas],[data-stmt],[data-doc],[data-investor],[data-deal],[data-inv],#stPdf,#stPrint,#mfaSetup,#mfaReplace')) b.hidden=true; });
}
/* accessibility: a control that has no <label>, aria-label or placeholder gets a name from its first option or its id */
function a11yNames(v){ v.querySelectorAll('input,select,textarea').forEach(i=>{ if(i.type==='hidden'||i.closest('label')||i.getAttribute('aria-label')||i.getAttribute('aria-labelledby')||i.placeholder||(i.id&&v.querySelector(`label[for="${i.id}"]`))) return; const first=i.tagName==='SELECT'&&i.options.length?i.options[0].textContent.trim():''; const name=first||(i.id?i.id.replace(/^[a-z]+(?=[A-Z])/,'').replace(/([A-Z])/g,' $1').trim():'Field'); i.setAttribute('aria-label',name); }); }
function railMin(){ try{ return localStorage.getItem('nwc.rail')==='min'; }catch(_){ return false; } }
function demoBanner(){ return LIVE?'':`<div class="demo-banner"><span class="pill brass">Demo</span><span>Example investor and figures, not real ${esc(SIDE)} numbers. Connect Supabase (see the README) to run with live data.</span></div>`; }

/* everything the LP screens need for the investor being shown, loaded once per page */
async function loadMine(){
  const u=me();
  const r=await DATA.get('mine:'+u.id, async()=>{
  const mirror=!LIVE||!!S.viewAs;   /* demo, or a team login looking as an investor: the rule is applied here. An investor's own login is already cut down by the database */
  const [balsAll,invs,classes,entities,txns,metrics,docsRaw,updatesRaw,limSrv]=await Promise.all([api.balances(u.id),api.investments(),api.classes(),api.entities(u.id),api.transactions(u.id),api.metrics(),api.documents(),api.updates(),mirror?[]:api.limitedHoldings(u.id)]);
  const INV=by(invs,'id'), CLS=by(classes,'id'), ENT=by(entities,'id');
  const full=id=>viewOf(INV[id])==='full';
  const bals=balsAll.filter(b=>full(b.investment_id));
  const limited=(mirror?limitedFrom(balsAll,INV):limSrv).map(l=>({...l,entity_name:(ENT[l.entity_id]||{}).name||l.entity_name||'',contributed:Number(l.contributed)||0})).sort((a,b)=>a.name.localeCompare(b.name)||a.entity_name.localeCompare(b.entity_name));
  const docsAll=docsRaw.filter(d=>!d.investment_id||full(d.investment_id)), updates=updatesRaw.filter(x=>!x.investment_id||full(x.investment_id));
  const positions=bals.map(b=>({...b,investment:INV[b.investment_id]||{name:'?'},entity:ENT[b.entity_id]||null,cls:CLS[b.share_class_id]||null})).filter(b=>b.investment);
  const held=new Set(positions.map(p=>p.investment_id));
  const POS=by(positions,'position_id');
  const tx=markDiscounts(txns.map(t=>({...t,pos:POS[t.position_id]})).filter(t=>t.pos).map(t=>({...t,class_name:t.pos.class_name,entity_name:t.pos.entity_name,investment:t.pos.investment})));
  const docs=visibleDocs(docsAll,u.id,held,new Set(entities.map(e=>e.id)),new Set(entities.filter(e=>e.investor_id===u.id).map(e=>e.id)));
  const myUpdates=updates.filter(x=>!x.investment_id||held.has(x.investment_id));
  /* Investor → Accounts: every entity the investor holds through (plus accounts shared with them), with what sits under each */
  const accounts=entities.map(e=>{ const ps=positions.filter(b=>b.entity_id===e.id); const lim=limited.filter(l=>l.entity_id===e.id); const ds=docs.filter(d=>d.entity_id===e.id); return {...e,shared:e.investor_id!==u.id,positions:ps,limited:lim,deals:[...new Set([...ps.map(b=>b.investment?.name),...lim.map(l=>l.name)].filter(Boolean))],t:totalsWith(ps,lim),docs:ds}; })
    .sort((a,b)=>(a.shared?1:0)-(b.shared?1:0)||a.name.localeCompare(b.name));
  const docsAllAccounts=docs.filter(d=>d.investor_id===u.id), docsEveryone=docs.filter(d=>!d.investor_id&&!d.entity_id);
  return {positions,limited,INV,entities,accounts,docsAllAccounts,docsEveryone,txns:tx,dists:tx.filter(isDist),metrics:metrics.filter(m=>full(m.investment_id)),docs,updates:myUpdates,held,invs:[...held].map(i=>INV[i]).filter(Boolean)};
  });
  S.multiAcct=r.accounts.length>1||r.accounts.some(a=>a.shared);   /* set on every call, cached or not: View as switches investors without a refetch */
  return r;
}
/* group positions by investment, in portfolio order */
function byInvestment(positions){ const m=new Map(); for(const p of positions){ if(!m.has(p.investment_id)) m.set(p.investment_id,{investment:p.investment,positions:[]}); m.get(p.investment_id).positions.push(p); } return [...m.values()].sort((a,b)=>(a.investment.sort_order||0)-(b.investment.sort_order||0)||a.investment.name.localeCompare(b.investment.name)); }
const latestMetric = (metrics,inv) => metrics.filter(m=>m.investment_id===inv).sort((a,b)=>b.period_end.localeCompare(a.period_end))[0];

/* --- Dashboard (tiles per Ledgerly: Capital Balance, Total Contributions, Total Distributions, Ownership %) --- */
async function vDashboard(v){
  const stP=api.settings(); stP.catch(()=>{});   /* asked together with the data below, not after it */
  const quiet=p=>{ p.catch(()=>{}); return p; }; quiet(api.capitalCalls(me().id)); const fiP=quiet(myForms()), shP=quiet(sharedNote());   /* the same: calls, forms and the shared-account note do not wait for each other */
  const {positions,limited,txns,dists,docs,updates,invs,accounts,INV}=await loadMine(); const ACCT=by(accounts,'id'); syncAccountsNav();
  const st=await stP; const u=me(); const t=totalsWith(positions,limited); const nLim=new Set(limited.map(l=>l.investment_id)).size, nInv=invs.length+nLim;
  const groups=byInvestment(positions);
  const own=groups.length===1?sum(positions,p=>p.ownership_pct):null;
  const multiEntity=new Set(positions.map(p=>p.entity_name||'')).size>1;
  /* a holding shown with its amount only carries no dated activity and no wording (Lena, 2026-12-12): an empty chart beside its total would read as "nothing paid", so that chart is left out */
  const yearPanel=(title,m,label)=>limited.length&&!Object.keys(m).length?'':`<div class="panel"><header><h3>${title}</h3></header><div class="body">${yearChart(m,label)}</div></div>`;
  const cc=await myCalls(positions); const showCommit=t.committed>0||cc.items.length>0;  /* commitments / calls appear only when NWC uses them */
  const fi=await fiP, fOpen=fi.filter(x=>x.status==='not_yet'||x.status==='opened').length;   /* wave D: forms to sign and return */
  const shn=await shP;   /* item 4 */
  v.innerHTML=`${demoBanner()}${shn}${fOpen?`<div class="note warn" role="status" data-forms-note><b>${fOpen} form${fOpen>1?'s':''} to sign and return.</b> <a href="#" data-scroll="#formsPanel">See them below</a></div>`:''}${cc.awaiting.length?`<div class="note warn" role="status" data-cc-note><b>${cc.awaiting.length} capital call${cc.awaiting.length>1?'s':''} awaiting your response.</b> ${fmt.usd2(sum(cc.awaiting,i=>i.amount_due))} due by ${fmt.date(cc.awaiting[0].call.due_date)}. <a href="#" data-scroll="#ccPanel">Respond below</a></div>`:''}
  <div class="pagehead"><div><div class="eyebrow">${esc(u.entity_name||'')}</div><h1>Welcome back, ${esc((u.full_name||'').split(' ')[0]||'Investor')}</h1><p>Your positions across ${nInv} ${esc(FIRM)} investment${nInv===1?'':'s'}, as of ${fmt.date(todayISO())}.</p></div><div class="toolbar"><button class="btn" data-go="statement">Account statement (PDF)</button></div></div>
  <div class="welcome"><b>${esc(st.welcome_title||'')}</b><p>${esc(st.welcome_message||'')}</p><p class="small muted">${esc(st.welcome_signoff||'')}${st.ir_name?` · Investor relations: ${irPerson(st)?esc(irPerson(st))+', ':''}<a href="mailto:${esc(st.ir_email||IR_EMAIL)}">${esc(st.ir_email||IR_EMAIL)}</a>${st.ir_phone?' · '+esc(st.ir_phone):''}`:''}</p></div>
  <div class="tiles">
        <div class="tile"><div class="eyebrow">Total contributions</div><div class="v">${fmt.usd(t.contributed)}</div><div class="d">Capital invested to date</div></div>
    <div class="tile"><div class="eyebrow">Total distributions</div><div class="v">${fmt.usd(t.distributed)}</div><div class="d">${dists.length} payment${dists.length===1?'':'s'} to date</div></div>
    ${groups.length?`<div class="tile"><div class="eyebrow">${own!=null?'Class ownership':'Investments'}</div><div class="v">${own!=null?fmt.pct(own,2):groups.length}</div><div class="d">${own!=null?esc(positions[0].class_name||''):'Ownership % is shown on each investment'}</div></div>`:''}
    ${showCommit?`<div class="tile"><div class="eyebrow">Total committed</div><div class="v">${fmt.usd(t.committed)}</div><div class="d">${t.committed>t.contributed?fmt.usd(t.committed-t.contributed)+' unfunded':'Fully funded'}</div></div>
    <div class="tile ${cc.due>0?'due':''}"><div class="eyebrow">Currently due</div><div class="v">${fmt.usd(cc.due)}</div><div class="d">${cc.open.length?cc.open.length+' capital call'+(cc.open.length>1?'s':'')+' · due '+fmt.date(cc.open[0].call.due_date):'No open capital calls'}</div></div>`:''}
  </div>
  ${formsPanel(fi,docs,INV)}
  ${cc.items.length?`<div class="panel" id="ccPanel"><header><h2>Capital calls</h2><span class="small muted">Opt in or decline until the due date. Opting in changes nothing until ${esc(irPerson(st)||'investor relations')} records your wire; the amount then shows in your activity.</span></header>${callsTable(cc.items.slice().sort((a,b)=>b.call.due_date.localeCompare(a.call.due_date)),docs)}</div>`:''}
  <div class="split">
    <div class="panel"><header><h2>Positions</h2><button class="btn sm" data-go="investments">All investments</button></header>
      <div class="tablewrap"><table class="sortable"><thead><tr><th>Investment</th><th>Status</th><th class="r">Contributed</th><th class="r">Distributed</th></tr></thead><tbody>
      ${positions.map(p=>`<tr class="click" data-inv="${p.investment_id}"><td><b>${esc(p.investment.name)}</b><div class="small muted">${multiEntity?esc(p.entity_name||''):esc(p.investment.market||'')}${p.class_name?' · '+esc(p.class_name):''}</div></td><td>${statusPill(p.investment.status)}</td><td class="r num">${fmt.usd(p.contributed)}</td><td class="r num">${fmt.usd(p.distributed)}</td></tr>`).join('')+limited.map(l=>`<tr data-lim="${l.investment_id}"><td><b>${esc(l.name)}</b>${l.entity_name?`<div class="small muted">${esc(l.entity_name)}</div>`:''}</td><td><span class="muted">—</span></td><td class="r num">${fmt.usd(l.contributed)}</td><td class="r"><span class="muted">—</span></td></tr>`).join('')||'<tr><td colspan="4" class="empty">No positions yet.</td></tr>'}
      </tbody></table></div></div>
    <div style="display:grid;gap:16px;align-content:start">
      ${yearPanel('Contributions by year',byYear(txns,x=>x.activity==='Investment'),'contributions')}
      ${yearPanel('Distributions by year',byYear(dists,()=>true),'distributions')}
    </div>
  </div>
  <div class="split">
    <div class="panel"><header><h3>Recent documents</h3><button class="btn sm" data-go="documents">All documents</button></header>
      <div class="tablewrap"><table><tbody>${docs.slice(0,5).map(d=>`<tr><td style="white-space:normal"><a href="#" data-doc="${d.id}">${esc(d.title)}</a><div class="small muted">${esc(d.folder||d.category)}${S.multiAcct?' · '+esc(d.entity_id?(ACCT[d.entity_id]?.name||'Account'):d.investor_id?'All accounts':'Everyone'):''} · ${fmt.date(d.published_on)}</div></td></tr>`).join('')||'<tr><td class="empty">No documents yet.</td></tr>'}</tbody></table></div></div>
    <div class="panel"><header><h3>Investor Communication</h3></header><div class="body updates">
      ${updates.slice(0,3).map(x=>`<div class="update"><div class="small muted">${fmt.date(x.posted_on)}${x.investment_id?' · '+esc(invs.find(i=>i.id===x.investment_id)?.name||''):''}</div><b>${esc(x.title)}</b><p>${esc(x.body)}</p>${attachLinks(x,docs)}</div>`).join('')||'<div class="empty">No investor communications yet.</div>'}
    </div></div>
  </div>`;
  wire(v,{docs}); wireForms(v,fi); maybeCallModal(cc,docs);
}

/* --- Investments --- */
async function vInvestments(v){
  const {positions,limited,metrics}=await loadMine();
  const groups=byInvestment(positions);
  const lim=new Map(); for(const l of limited){ const g=lim.get(l.investment_id)||{name:l.name,rows:[]}; g.rows.push(l); lim.set(l.investment_id,g); }
  v.innerHTML=`${demoBanner()}<div class="pagehead"><div><h1>Investments</h1><p>Everything you hold with ${esc(FIRM)}. Select one for its activity history, documents and updates.</p></div></div>
  <div class="cards">${groups.map(({investment:i,positions:ps})=>{const t=totals(ps); const own=sum(ps,p=>p.ownership_pct); const m=latestMetric(metrics,i.id); return `
    <div class="card click" data-inv="${i.id}">
      <div class="top"><div><h3>${esc(i.name)}</h3><div class="small muted">${esc(i.market||'')}${i.units?' · '+i.units+' units':''}${i.kind==='fund'?' · Fund':''}</div></div>${statusPill(i.status)}</div>
      <dl class="kv"><dt>Contributed</dt><dd class="num">${fmt.usd(t.contributed)}</dd><dt>Distributed</dt><dd class="num">${fmt.usd(t.distributed)}</dd><dt>Cash yield (T12M)</dt><dd class="num">${fmt.pct(t.yield)}</dd><dt>Ownership</dt><dd class="num">${ps.some(p=>p.ownership_pct!=null)?fmt.pct(own,2):'—'}</dd>${m?`<dt>NOI (${esc(m.period)})</dt><dd class="num">${fmt.usd(m.noi)}</dd>`:''}<dt>${ps.length>1?'Holdings':'Entity'}</dt><dd>${ps.length>1?ps.length+' (by entity / class)':esc(ps[0].entity_name||'—')}</dd>${i.kind==='fund'?'<dt>Fund</dt><dd>see what it owns →</dd>':''}</dl>
    </div>`}).join('')+[...lim.entries()].map(([id,g])=>`
    <div class="card" data-lim="${id}">
      <div class="top"><div><h3>${esc(g.name)}</h3></div></div>
      <dl class="kv"><dt>Contributed</dt><dd class="num">${fmt.usd(sum(g.rows,l=>l.contributed))}</dd><dt>${g.rows.length>1?'Holdings':'Entity'}</dt><dd>${g.rows.length>1?g.rows.length+' (by entity)':esc(g.rows[0].entity_name||'—')}</dd></dl>
    </div>`).join('')||'<div class="empty">No positions yet.</div>'}</div>`;
  wire(v,{});
}

/* --- Accounts: the entities the investor holds through. Documents sit under the investor (all accounts) or under one account. --- */
const acctLabel=a=>`${esc(a.name)}${a.shared?' <span class="pill">shared with you</span>':''}`;
function syncAccountsNav(){ const b=document.querySelector('[data-nav-accounts]'); if(b) b.hidden=!S.multiAcct; }
async function vAccounts(v){
  const {accounts,docsAllAccounts,docsEveryone}=await loadMine(); syncAccountsNav(); const crp=await changeRequestPanel();   /* wave D */
  const ctp=await contactsPanel(), shn=await sharedNote();   /* item 4 */
  v.innerHTML=`${demoBanner()}${shn}<div class="pagehead"><div><h1>Accounts</h1><p>The entities you invest through. Select one for its positions, activity and documents.</p></div></div>
  <div class="cards">${accounts.map(a=>`
    <div class="card click" data-acct="${a.id}">
      <div class="top"><div><h3>${acctLabel(a)}</h3><div class="small muted">${esc(a.legal_type||'')}${a.deals.length?' · '+a.deals.map(esc).join(', '):''}</div></div><span class="pill">${a.positions.length+a.limited.length} position${a.positions.length+a.limited.length===1?'':'s'}</span></div>
      <dl class="kv"><dt>Contributed</dt><dd class="num">${fmt.usd(a.t.contributed)}</dd><dt>Distributed</dt><dd class="num">${fmt.usd(a.t.distributed)}</dd><dt>Documents</dt><dd class="num">${a.docs.length}</dd></dl>
    </div>`).join('')||'<div class="empty">No accounts yet.</div>'}</div>
  <div class="panel" style="margin-top:16px"><header><h3>Documents for all your accounts (${docsAllAccounts.length})</h3><button class="btn sm" data-go="documents">All documents</button></header>
    <div class="body small muted">These are addressed to you rather than to one account, plus ${docsEveryone.length} investment-wide document${docsEveryone.length===1?'':'s'} every holder receives.</div></div>
  ${ctp?`<div style="margin-top:16px">${ctp}</div>`:''}
  ${crp?`<div style="margin-top:16px">${crp}</div>`:''}`;
  wireContacts(v);
  v.querySelectorAll('[data-acct]').forEach(c=>c.onclick=()=>go('account',c.dataset.acct));
  wire(v,{}); wireChangeRequest(v);
}
async function vAccount(v){
  const {accounts,txns,docs,docsAllAccounts,invs}=await loadMine(); syncAccountsNav();
  const a=accounts.find(x=>x.id===S.param); if(!a) return go('accounts');
  const ids=new Set(a.positions.map(p=>p.position_id)); const tx=txns.filter(x=>ids.has(x.position_id)).sort((x,y)=>y.date_of_record.localeCompare(x.date_of_record));
  const docRow=d=>`<tr><td style="white-space:normal"><b>${esc(d.title)}</b></td><td><span class="pill">${esc(d.category)}</span></td><td>${esc(invs.find(i=>i.id===d.investment_id)?.name||'Firm-wide')}</td><td class="hide-sm">${esc(d.period||'')}</td><td>${fmt.date(d.published_on)}</td><td class="r"><button class="btn sm" data-doc="${d.id}">Open</button></td></tr>`;
  const docHead='<thead><tr><th>Document</th><th>Type</th><th>Investment</th><th class="hide-sm">Period</th><th>Posted</th><th></th></tr></thead>';
  v.innerHTML=`<button class="back" data-go="accounts">← Accounts</button>
  <div class="pagehead"><div><div class="eyebrow">Account</div><h1>${acctLabel(a)}</h1><p>${esc(a.legal_type||'')}${a.external_account_id?' · account '+esc(a.external_account_id):''}</p></div></div>
  <div class="tiles">
    <div class="tile"><div class="eyebrow">Contributed</div><div class="v">${fmt.usd(a.t.contributed)}</div><div class="d">${a.positions.length+a.limited.length} position${a.positions.length+a.limited.length===1?'':'s'} in ${a.deals.length} investment${a.deals.length===1?'':'s'}</div></div>
    <div class="tile"><div class="eyebrow">Distributed</div><div class="v">${fmt.usd(a.t.distributed)}</div><div class="d">${tx.filter(isDist).length} payment${tx.filter(isDist).length===1?'':'s'}</div></div>
    <div class="tile"><div class="eyebrow">Documents</div><div class="v">${a.docs.length}</div><div class="d">for this account</div></div>
  </div>
  <div class="panel"><header><h2>Positions</h2></header><div class="tablewrap"><table class="sortable"><thead><tr><th>Investment</th><th>Class</th><th class="r">Units</th><th class="r">Contributed</th><th class="r">Distributed</th><th class="r">Ownership</th><th>Since</th></tr></thead><tbody>
    ${a.positions.map(p=>`<tr class="click" data-inv="${p.investment_id}"><td><b>${esc(p.investment.name)}</b></td><td>${esc(p.class_name||'')}${p.is_1031?' <span class="pill brass">1031</span>':''}</td><td class="r num">${fmt.units(p.units)}</td><td class="r num">${fmt.usd(p.contributed)}</td><td class="r num">${fmt.usd(p.distributed)}</td><td class="r num">${fmt.pct(p.ownership_pct,2)}</td><td>${fmt.date(p.invested_on)}</td></tr>`).join('')+a.limited.map(l=>`<tr data-lim="${l.investment_id}"><td><b>${esc(l.name)}</b></td><td><span class="muted">—</span></td><td class="r"><span class="muted">—</span></td><td class="r num">${fmt.usd(l.contributed)}</td><td class="r"><span class="muted">—</span></td><td class="r"><span class="muted">—</span></td><td><span class="muted">—</span></td></tr>`).join('')||'<tr><td colspan="7" class="empty">No positions.</td></tr>'}
  </tbody></table></div></div>
  <div class="panel"><header><h2>Documents for this account (${a.docs.length})</h2></header><div class="tablewrap"><table class="sortable">${docHead}<tbody>${a.docs.map(docRow).join('')||'<tr><td colspan="6" class="empty">No documents for this account yet.</td></tr>'}</tbody></table></div></div>
  ${docsAllAccounts.length?`<div class="panel"><header><h3>Documents for all your accounts (${docsAllAccounts.length})</h3><span class="small muted">Addressed to you, not to one account</span></header><div class="tablewrap"><table class="sortable">${docHead}<tbody>${docsAllAccounts.map(docRow).join('')}</tbody></table></div></div>`:''}
  <div class="panel"><header><h2>Activity</h2><div class="toolbar"><span class="small muted">${tx.length} transactions</span><button class="btn sm" id="csvAcct">Download CSV</button></div></header><div class="tablewrap tall"><table class="sortable"><thead><tr><th>Date of record</th><th class="hide-sm">Date sent</th><th>Investment</th><th>Class</th><th>Activity</th><th>Note</th><th class="r">Units</th><th class="r">Amount</th></tr></thead><tbody>
    ${tx.slice(0,500).map(x=>`<tr><td>${fmt.date(x.date_of_record)}</td><td class="hide-sm">${fmt.date(x.date_sent)}</td><td>${esc(x.investment?.name||'')}</td><td class="small">${esc(x.class_name||'')}</td><td>${actPill(x)}</td><td class="muted small" style="white-space:normal">${esc(x.note||'')}</td><td class="r num">${Number(x.units)?fmt.units(x.units):''}</td><td class="r num">${x.amount==null?'—':fmt.usd2(x.amount)}</td></tr>`).join('')||'<tr><td colspan="8" class="empty">No activity.</td></tr>'}
  </tbody></table></div></div>`;
  wire(v,{docs});
  v.querySelector('#csvAcct').onclick=()=>downloadCSV(`${a.name.replace(/\W+/g,'_')}-activity`,['Date of record','Date sent','Investment','Class','Activity','Note','Units','Amount'],tx.map(x=>[x.date_of_record,x.date_sent||'',x.investment?.name||'',x.class_name||'',actLabel(x),x.note||'',x.units,x.amount==null?'':n2(x.amount)]));
}

async function vInvestment(v){
  const {positions,txns,docs,updates,metrics,invs,INV}=await loadMine();
  const ps=positions.filter(x=>x.investment_id===S.param); if(!ps.length) return go('investments');   /* a deal that is not Full for investors has no page */
  const i=ps[0].investment; const ids=new Set(ps.map(p=>p.position_id));
  const tx=txns.filter(x=>ids.has(x.position_id)); const dd=docs.filter(x=>x.investment_id===i.id); let uu=updates.filter(x=>x.investment_id===i.id);
  const t=totals(ps); const own=ps.some(p=>p.ownership_pct!=null)?sum(ps,p=>p.ownership_pct):null; const m=latestMetric(metrics,i.id);
  const multi=ps.length>1;
  const cc=await myCalls(ps);
  const fh=i.kind==='fund'?limitFundLines(await api.fundHoldings(i.id,me().id),INV):[];
  const fundTotal=fh[0]?Number(fh[0].fund_total_capital):0, myFund=fh[0]?Number(fh[0].my_fund_capital):0, myShare=fundTotal>0?myFund/fundTotal:0, deployed=fh.reduce((a,h)=>a+Number(h.fund_capital),0);
  if(fh.length){ const ids2=new Set(fh.filter(h=>h.status!=null).map(h=>h.investment_id)); const allUp=await api.updates(); uu=[...uu,...allUp.filter(x=>ids2.has(x.investment_id)).map(x=>({...x,title:`${invs.find(z=>z.id===x.investment_id)?.name||fh.find(h=>h.investment_id===x.investment_id)?.name||''}: ${x.title}`}))].sort((a,b)=>b.posted_on.localeCompare(a.posted_on)); }
  const af=S.act_f||{type:'all',ent:'all',year:'all'};
  const actType=x=>isDist(x)?'dist':x.activity==='Investment'?'inv':'other';
  const years=[...new Set(tx.map(x=>x.date_of_record.slice(0,4)))].sort().reverse();
  const txShown=tx.filter(x=>(af.type==='all'||actType(x)===af.type)&&(af.ent==='all'||x.pos.entity_id===af.ent)&&(af.year==='all'||x.date_of_record.startsWith(af.year)));
  v.innerHTML=`<button class="back" data-go="investments">← Investments</button>
  <div class="pagehead"><div><div class="eyebrow">${esc(i.market||'')}${i.units?' · '+i.units+' units':''}${i.acquired_on?' · Acquired '+fmt.date(i.acquired_on):''}${i.kind==='fund'?' · Fund':''}</div><h1>${esc(i.name)}</h1><p>${esc(i.description||'')}</p></div>${statusPill(i.status)}</div>
  <div class="tiles">
    <div class="tile"><div class="eyebrow">Ownership</div><div class="v">${own!=null?fmt.pct(own,2):'—'}</div><div class="d">${own!=null?'of class':''}${multi?(own!=null?' · ':'')+ps.length+' holdings':''}</div></div>
    <div class="tile"><div class="eyebrow">Contributed</div><div class="v">${fmt.usd(t.contributed)}</div><div class="d">${t.committed>t.contributed?fmt.usd(t.committed-t.contributed)+' uncalled':'Capital invested'}</div></div>
    <div class="tile"><div class="eyebrow">Distributed</div><div class="v">${fmt.usd(t.distributed)}</div><div class="d">${tx.filter(isDist).length} payment${tx.filter(isDist).length===1?'':'s'}</div></div>
    <div class="tile"><div class="eyebrow">Cash yield</div><div class="v">${fmt.pct(t.yield)}</div><div class="d">Trailing 12 months ÷ contributed</div></div>
    <div class="tile"><div class="eyebrow">NOI${m?' · '+esc(m.period):''}</div><div class="v">${m?fmt.usd(m.noi):'—'}</div><div class="d">${m?(m.occupancy_pct!=null?'Occupancy '+fmt.pct(m.occupancy_pct):'Net operating income, whole asset'):'Not reported yet'}</div></div>
  </div>
  ${cc.items.length?`<div class="panel"><header><h2>Capital calls</h2><span class="small muted">${cc.open.length?fmt.usd(cc.due)+' currently due':'Nothing currently due'} · committed ${fmt.usd(t.committed)}, unfunded ${fmt.usd(Math.max(t.committed-t.contributed,0))}</span></header>${callsTable(cc.items.slice().sort((a,b)=>b.call.due_date.localeCompare(a.call.due_date)),dd,{showInvestment:false})}</div>`:''}
  ${i.kind==='fund'?`<div class="panel"><header><h2>What the fund owns</h2><span class="small muted">${fh.length?`Your share is ${fmt.pct(myShare*100,2)} of the fund's capital (${fmt.usd(myFund)} of ${fmt.usd(fundTotal)}), applied pro-rata. Informational only; your own position is the fund position above.`:'The fund\'s holdings are not linked yet.'}</span></header>
  ${fh.length?`<div class="tablewrap"><table class="sortable"><thead><tr><th>Asset</th><th>Status</th><th class="r">% of deployed</th><th class="r">Your share</th><th class="r">Distributed to fund</th><th>Latest NOI</th></tr></thead><tbody>
    ${fh.map(h=>{const m=latestMetric(metrics,h.investment_id); if(h.status==null) return `<tr data-lim="${h.investment_id}"><td><b>${esc(h.name)}</b><div class="small muted num">${fmt.usd(h.fund_contributed)}</div></td><td><span class="muted">—</span></td><td class="r"><span class="muted">—</span></td><td class="r"><span class="muted">—</span></td><td class="r"><span class="muted">—</span></td><td><span class="muted">—</span></td></tr>`; return `<tr><td><b>${esc(h.name)}</b><div class="small muted">${esc(h.market||'')}${h.fund_ownership_pct!=null?' · fund owns '+fmt.pct(h.fund_ownership_pct,2)+' of its class':''}</div></td><td>${statusPill(h.status)}</td><td class="r num">${deployed>0?fmt.pct(Number(h.fund_capital)/deployed*100):'—'}</td><td class="r num">${fmt.usd(Number(h.fund_capital)*myShare)}</td><td class="r num">${fmt.usd(h.fund_distributed)}</td><td class="num">${m?fmt.usd(m.noi)+' <span class="small muted">'+esc(m.period)+'</span>':'<span class="muted">—</span>'}</td></tr>`}).join('')}
  </tbody></table></div>`:''}</div>`:''}
  <div class="panel"><header><h2>Your holdings</h2></header><div class="tablewrap"><table class="sortable"><thead><tr><th>Entity</th><th>Class</th><th class="r">Units</th><th class="r">Contributed</th><th class="r">Distributed</th><th class="r">Ownership</th><th>Since</th></tr></thead><tbody>
    ${ps.map(p=>`<tr><td>${esc(p.entity_name||'—')}</td><td>${esc(p.class_name||'')}${p.is_1031?' <span class="pill brass">1031</span>':''}</td><td class="r num">${fmt.units(p.units)}</td><td class="r num">${fmt.usd(p.contributed)}</td><td class="r num">${fmt.usd(p.distributed)}</td><td class="r num">${fmt.pct(p.ownership_pct,2)}</td><td>${fmt.date(p.invested_on)}</td></tr>`).join('')}
  </tbody></table></div></div>
  <div class="panel"><header><h2>Activity</h2><div class="toolbar"><select id="afType"><option value="all" ${af.type==='all'?'selected':''}>All activity</option><option value="dist" ${af.type==='dist'?'selected':''}>Distributions</option><option value="inv" ${af.type==='inv'?'selected':''}>Contributions</option><option value="other" ${af.type==='other'?'selected':''}>Adjustments &amp; transfers</option></select>${multi?`<select id="afEnt"><option value="all">All entities</option>${[...new Map(ps.map(p=>[p.entity_id,p.entity_name])).entries()].map(([id,n])=>`<option value="${id}" ${af.ent===id?'selected':''}>${esc(n||'')}</option>`).join('')}</select>`:''}<select id="afYear"><option value="all">All years</option>${years.map(y=>`<option ${af.year===y?'selected':''}>${y}</option>`).join('')}</select><span class="small muted">${txShown.length} of ${tx.length}</span><button class="btn sm" id="csvAct">Download CSV</button></div></header><div class="tablewrap tall"><table class="sortable"><thead><tr><th>Date of record</th><th class="hide-sm">Date sent</th>${multi?'<th>Entity</th>':''}<th>Class</th><th>Activity</th><th>Note</th><th class="r">Units</th><th class="r">Amount</th></tr></thead><tbody>
    ${txShown.slice(0,500).map(x=>`<tr><td>${fmt.date(x.date_of_record)}</td><td class="hide-sm">${fmt.date(x.date_sent)}</td>${multi?`<td>${esc(x.entity_name||'')}</td>`:''}<td class="small">${esc(x.class_name||'')}</td><td>${actPill(x)}</td><td class="muted small" style="white-space:normal">${esc(x.note||'')}${x.counterparty?' · '+esc(x.counterparty):''}</td><td class="r num">${Number(x.units)?fmt.units(x.units):''}</td><td class="r num">${x.amount==null?'—':fmt.usd2(x.amount)}</td></tr>`).join('')||'<tr><td colspan="8" class="empty">No activity yet.</td></tr>'}
  </tbody></table></div></div>
  <div class="split">
    <div class="panel"><header><h3>Documents</h3><button class="btn sm" data-go="documents">All</button></header><div class="tablewrap"><table><tbody>${dd.map(x=>`<tr><td style="white-space:normal"><a href="#" data-doc="${x.id}">${esc(x.title)}</a><div class="small muted">${esc(x.folder||x.category)}${multi?' · '+esc(x.entity_id?(ps.find(p=>p.entity_id===x.entity_id)?.entity_name||'Account'):x.investor_id?'All accounts':'Everyone'):''} · ${fmt.date(x.published_on)}</div></td></tr>`).join('')||'<tr><td class="empty">No documents yet.</td></tr>'}</tbody></table></div></div>
    <div class="panel"><header><h3>Investor Communication</h3></header><div class="body updates">${uu.map(x=>`<div class="update"><div class="small muted">${fmt.date(x.posted_on)}</div><b>${esc(x.title)}</b><p>${esc(x.body)}</p>${attachLinks(x,docs)}</div>`).join('')||'<div class="empty">No investor communications yet.</div>'}</div></div>
  </div>`;
  wire(v,{docs});
  const setAf=(k,val)=>{ S.act_f={...af,[k]:val}; render(); };
  v.querySelector('#afType').onchange=e=>setAf('type',e.target.value); v.querySelector('#afYear').onchange=e=>setAf('year',e.target.value); const ae=v.querySelector('#afEnt'); if(ae) ae.onchange=e=>setAf('ent',e.target.value);
  v.querySelector('#csvAct').onclick=()=>downloadCSV(`${i.name.replace(/\W+/g,'_')}-activity`,['Date of record','Date sent','Entity','Class','Activity','Note','Units','Amount'],txShown.map(x=>[x.date_of_record,x.date_sent||'',x.entity_name||'',x.class_name||'',actLabel(x),x.note||'',x.units,x.amount==null?'':n2(x.amount)]));
}

/* --- Distributions --- */
async function vDistributions(v){
  const {positions,dists,entities,invs}=await loadMine();
  const years=[...new Set(dists.map(d=>paidOn(d).slice(0,4)))].sort().reverse();
  const yr=S.param?.year||'all', inv=S.param?.inv||'all', ent=S.param?.ent||'all';
  const rows=dists.filter(d=>(yr==='all'||paidOn(d).startsWith(yr))&&(inv==='all'||d.pos.investment_id===inv)&&(ent==='all'||d.pos.entity_id===ent));
  const total=sum(rows,d=>d.amount);
  const multiEntity=entities.length>1;
  v.innerHTML=`${demoBanner()}<div class="pagehead"><div><h1>Distributions</h1><p>${rows.length} payment${rows.length===1?'':'s'} totaling <span class="num">${fmt.usd2(total)}</span>.</p></div>
    <div class="toolbar"><select id="fYear"><option value="all">All years</option>${years.map(y=>`<option ${y===yr?'selected':''}>${y}</option>`).join('')}</select>
    <select id="fInv"><option value="all">All investments</option>${invs.map(i=>`<option value="${i.id}" ${i.id===inv?'selected':''}>${esc(i.name)}</option>`).join('')}</select>
    ${multiEntity?`<select id="fEnt"><option value="all">All entities</option>${entities.map(e=>`<option value="${e.id}" ${e.id===ent?'selected':''}>${esc(e.name)}</option>`).join('')}</select>`:''}
    <button class="btn" id="csv">Download CSV</button></div></div>
  <div class="panel"><div class="tablewrap"><table class="sortable"><thead><tr><th>Date sent</th><th>Date of record</th><th>Investment</th>${multiEntity?'<th>Entity</th>':''}<th>Class</th><th>Type</th><th>Note</th><th class="r">Amount</th></tr></thead><tbody>
    ${rows.slice(0,500).map(d=>`<tr><td>${fmt.date(d.date_sent)}</td><td>${fmt.date(d.date_of_record)}</td><td><b>${esc(d.investment?.name||'')}</b></td>${multiEntity?`<td>${esc(d.entity_name||'')}</td>`:''}<td class="small">${esc(d.class_name||'')}</td><td>${actPill(d)}</td><td class="muted small" style="white-space:normal">${esc(d.note||'')}</td><td class="r num">${fmt.usd2(d.amount)}</td></tr>`).join('')||'<tr><td colspan="8" class="empty">No distributions match.</td></tr>'}
  </tbody></table></div></div>`;
  const re=()=>go('distributions',{year:v.querySelector('#fYear').value,inv:v.querySelector('#fInv').value,ent:v.querySelector('#fEnt')?.value||'all'});
  v.querySelector('#fYear').onchange=re; v.querySelector('#fInv').onchange=re; const fe=v.querySelector('#fEnt'); if(fe) fe.onchange=re;
  v.querySelector('#csv').onclick=()=>{ const cell=x=>`"${String(x??'').replace(/"/g,'""')}"`; const csv=['Date sent,Date of record,Investment,Entity,Class,Type,Note,Amount',...rows.map(d=>[d.date_sent||'',d.date_of_record,d.investment?.name,d.entity_name,d.class_name,actLabel(d),d.note,Number(d.amount).toFixed(2)].map(cell).join(','))].join('\n'); const a=document.createElement('a'); a.href='data:text/csv;charset=utf-8,'+encodeURIComponent(csv); a.download='distributions.csv'; document.body.appendChild(a); a.click(); a.remove(); if(!LIVE) toast('In the demo preview downloads may be blocked; this works on your deployed site.'); };
}

/* --- Documents (last tab): Ledgerly folders General / Statements / Tax, plus Capital Calls and Subscription --- */
const FOLDERS=['General','Tax','Capital Calls','Subscription'];
const folderOf = d => d.folder||({'Tax Document':'Tax','Capital Call':'Capital Calls','Subscription':'Subscription'})[d.category]||'General';
async function vDocuments(v){
  const {docs,invs,accounts,docsAllAccounts,docsEveryone}=await loadMine(); syncAccountsNav();
  const folder=S.param?.folder||'all', inv=S.param?.inv||'all', yr=S.param?.year||'all', q=(S.param?.q||'').toLowerCase(), acct=S.param?.acct||'all';
  const yearOf=d=>(String(d.period||'').match(/20\d\d/)||[d.published_on.slice(0,4)])[0];
  const years=[...new Set(docs.map(yearOf))].sort().reverse();
  const ACC=by(accounts,'id');
  const acctOf=d=>d.entity_id?(ACC[d.entity_id]?.name||'Account'):d.investor_id?'All accounts':'Everyone';
  const rows=docs.filter(d=>(folder==='all'||folderOf(d)===folder)&&(inv==='all'||d.investment_id===inv)&&(yr==='all'||yearOf(d)===yr)&&(!q||d.title.toLowerCase().includes(q))
    &&(acct==='all'||(acct==='mine'?!!d.investor_id:acct==='everyone'?(!d.investor_id&&!d.entity_id):d.entity_id===acct)));
  const counts=Object.fromEntries(FOLDERS.map(f=>[f,docs.filter(d=>folderOf(d)===f).length]));
  const multi=S.multiAcct;
  const row=d=>`<tr><td style="white-space:normal"><b>${esc(d.title)}</b></td><td><span class="pill">${esc(d.category)}</span></td>${multi&&acct==='all'?'':`<td>${esc(acctOf(d))}</td>`}<td>${esc(invs.find(i=>i.id===d.investment_id)?.name||'Firm-wide')}</td><td class="hide-sm">${esc(d.period||'')}</td><td>${fmt.date(d.published_on)}</td><td class="r"><button class="btn sm" data-doc="${d.id}">Open</button></td></tr>`;
  const head=`<thead><tr><th>Document</th><th>Type</th>${multi&&acct==='all'?'':'<th>Account</th>'}<th>Investment</th><th class="hide-sm">Period</th><th>Posted</th><th></th></tr></thead>`;
  const ncol=multi&&acct==='all'?6:7;
  /* several accounts and no account filter: one section per account, so it is always clear which files belong to which account */
  const groups=multi&&acct==='all'?[
      ['All accounts','Addressed to you, shown on every account',rows.filter(d=>d.investor_id)],
      ...accounts.map(a=>[a.name+(a.shared?' (shared with you)':''),[a.legal_type,a.deals.join(', ')].filter(Boolean).join(' · '),rows.filter(d=>d.entity_id===a.id)]),
      ['Investment documents','Sent to everyone who holds the investment',rows.filter(d=>!d.investor_id&&!d.entity_id)]]:null;
  v.innerHTML=`${demoBanner()}<div class="pagehead"><div><h1>Documents</h1></div>
    <div class="toolbar"><input id="fQ" type="search" placeholder="Type to filter" value="${esc(S.param?.q||'')}"><select id="fInv"><option value="all">All investments</option>${invs.map(i=>`<option value="${i.id}" ${i.id===inv?'selected':''}>${esc(i.name)}</option>`).join('')}</select><select id="fYear"><option value="all">All years</option>${years.map(y=>`<option ${y===yr?'selected':''}>${y}</option>`).join('')}</select><button class="btn" data-go="statement" data-from="documents">Account statement (PDF)</button></div></div>
  <div class="folders"><button class="${folder==='all'?'active':''}" data-folder="all">All (${docs.length})</button>${FOLDERS.map(f=>`<button class="${folder===f?'active':''}" data-folder="${f}">${f} (${counts[f]})</button>`).join('')}</div>
  ${multi?`<div class="folders" style="margin-top:8px"><span class="small muted" style="align-self:center">Account:</span><button class="${acct==='all'?'active':''}" data-acct="all">All</button><button class="${acct==='mine'?'active':''}" data-acct="mine">All-accounts documents (${docsAllAccounts.length})</button>${accounts.map(a=>`<button class="${acct===a.id?'active':''}" data-acct="${a.id}">${esc(a.name)} (${a.docs.length})</button>`).join('')}<button class="${acct==='everyone'?'active':''}" data-acct="everyone">Investment documents (${docsEveryone.length})</button></div>`:''}
  ${groups?groups.map(([title,sub,ds])=>`<div class="panel"><header><h3>${esc(title)}</h3><span class="small muted">${esc(sub)} · ${ds.length}</span></header>${ds.length?`<div class="tablewrap"><table class="sortable">${head}<tbody>${ds.map(row).join('')}</tbody></table></div>`:'<div class="body small muted">None.</div>'}</div>`).join('')
    :`<div class="panel"><div class="tablewrap"><table class="sortable" id="lpDocTbl">${head}<tbody>${rows.map(row).join('')||`<tr><td colspan="${ncol}" class="empty">No documents match.</td></tr>`}</tbody></table></div></div>`}`;
  const re=(f=folder,a=acct)=>go('documents',{folder:f,acct:a,inv:v.querySelector('#fInv').value,year:v.querySelector('#fYear').value,q:v.querySelector('#fQ').value});
  v.querySelector('#fInv').onchange=()=>re(); v.querySelector('#fYear').onchange=()=>re(); let qt; v.querySelector('#fQ').oninput=()=>{ clearTimeout(qt); qt=setTimeout(()=>re(),250); };
  v.querySelectorAll('[data-folder]').forEach(b=>b.onclick=()=>re(b.dataset.folder));
  v.querySelectorAll('[data-acct]').forEach(b=>b.onclick=()=>re(folder,b.dataset.acct));
  wire(v,{docs});
}

/* --- Offerings (existing LPs only; deal-room style card) --- */
async function vOfferings(v){
  const offs=await api.offerings(); const u=me();
  v.innerHTML=`${demoBanner()}<div class="pagehead"><div><h1>Offerings</h1><p>Current and upcoming opportunities for existing ${esc(FIRM)} investors. Expressing interest is non-binding and reserves a conversation, not an allocation.</p></div></div>
  <div class="cards">${offs.map(o=>`<div class="card"><div class="top"><div><h3>${esc(o.name)}</h3><div class="small muted">${esc(o.market||'')}${o.strategy?' · '+esc(o.strategy):''}</div></div>${offPill(o.status)}</div>
    <p class="small" style="margin:0;max-width:60ch">${esc(o.summary||'')}</p>
    <dl class="kv"><dt>Preferred return</dt><dd class="num">${fmt.pct(o.pref_return)}</dd><dt>Equity multiple</dt><dd class="num">${o.equity_multiple==null?'—':Number(o.equity_multiple).toFixed(2)+'x'}</dd><dt>Target IRR</dt><dd class="num">${fmt.pct(o.target_irr)}</dd><dt>Cash-on-cash</dt><dd class="num">${fmt.pct(o.target_coc)}</dd><dt>Minimum</dt><dd class="num">${fmt.usd(o.min_investment)}</dd><dt>Target raise</dt><dd class="num">${fmt.usd(o.target_raise)}</dd><dt>Hold</dt><dd>${o.hold_years?o.hold_years+' yrs':'—'}</dd><dt>Closes</dt><dd>${fmt.date(o.closes_on)}</dd></dl>
    ${o.deck_path?`<div><a href="#" data-om="${esc(o.deck_path)}">Download offering memorandum</a></div>`:''}
    ${u.is_contact?'<p class="small muted" data-noint>Only the investor can send interest in an offering.</p>':['Open','Closing Soon','Coming Soon'].includes(o.status)?`<form class="stack" data-int="${o.id}"><div class="row"><label>Amount I'd consider<input name="amount" type="number" min="0" step="1" placeholder="250000"></label><label>Note<input name="note" placeholder="Optional"></label></div><button class="btn primary" type="submit">I'm interested</button></form>`:''}
  </div>`).join('')||'<div class="empty">No offerings right now.</div>'}</div>
  <div class="note">Targets are projections, not guarantees. Offerings are made only through the applicable PPM and subscription documents to eligible investors.</div>`;
  v.querySelectorAll('form[data-int]').forEach(f=>f.onsubmit=async e=>{e.preventDefault(); if(S.viewAs){ toast('Viewing as an investor — interest is not sent on their behalf.'); return; } const fd=new FormData(f); try{ await api.expressInterest(u.id,{offering_id:f.dataset.int,amount:fd.get('amount')?Number(fd.get('amount')):null,note:fd.get('note')||null}); f.innerHTML='<span class="pill good">Interest sent — we will be in touch</span>'; toast('Thanks, we received your interest.'); }catch(err){ toast('Could not send: '+(err.message||err)); } });
  v.querySelectorAll('[data-om]').forEach(a=>a.onclick=async e=>{ e.preventDefault(); if(!LIVE){ toast('Demo: in live mode this opens the OM from secure storage.'); return; } const w=window.open('','_blank'); try{ const url=await api.docUrl(a.dataset.om); if(w) w.location=url; else location.href=url; }catch(err){ if(w) w.close(); toast('Could not open: '+err.message); } });
}

/* --- Profile: name, entities, phone, address; email locked --- */
/* Tax ID (2026-12-17, option B; 2026-12-18, Lena and Jordan: every kind): an account's tax number, an EIN (a company, trust or partnership:
   12-3456789) or an SSN or ITIN (a person: 123-45-6789). On screen: the kind and the last 4 digits. The whole number only after Show:
   asked from the database each time (it writes a log line first), never kept, hidden again after 30 seconds, when the tab is put away or
   when the page changes. einMap() answers null until the database has the tax ID step; the column shows only once an account on the page
   has a number. A joint account may hold two numbers (2026-12-18, Lena: "show two tax id together"), the two owners' SSNs or ITINs: both
   masks in one cell, and one Show reveals both (one log line). */
async function einMap(){ try{ const r=await api.einOnFile(); return r?Object.fromEntries(r.map(x=>[x.entity_id,{kind:x.kind||'ein',last4:x.last4,kind2:x.kind2||null,last4_2:x.last4_2||null}])):null; }catch(e){ console.warn('Tax ID not read',e.message||e); return null; } }
const TAX_KIND={ein:'EIN',ssn:'SSN',itin:'ITIN'};
const einMask=x=>(x&&x.kind&&x.kind!=='ein'?'•••-••-':'••-•••')+String(x&&x.last4||'')+(x&&x.last4_2?' / •••-••-'+x.last4_2:'');
const einAny=(map,ids)=>!!map&&ids.some(id=>map[id]);
function einCell(id,map,mayShow,mayEdit){ const x=map&&map[id], ed=mayEdit?`<button class="btn sm" type="button" data-ein-edit="${esc(id)}" aria-label="${x?'Change the tax ID':'Add the tax ID'}">${x?'Change':'Add'}</button>`:'';
  if(!x) return '<span class="muted">—</span>'+(ed?' '+ed:''); const two=!!x.last4_2, k=(TAX_KIND[x.kind]||'EIN')+(two?' / '+(TAX_KIND[x.kind2]||'SSN'):'');
  const val=`<span class="num" data-ein-val="${esc(id)}" data-mask="${esc(einMask(x))}"${two?' style="display:inline-block;white-space:normal;max-width:10em;vertical-align:middle"':''}>${esc(einMask(x))}</span> <span class="small muted" data-ein-kind="${esc(id)}">${k}</span>`;
  const sh=mayShow?`<button class="btn sm" type="button" data-ein-show="${esc(id)}" aria-label="${two?'Show both tax IDs':'Show the whole '+k}">Show</button>`:'';
  return mayEdit?`${val} <div style="margin-top:6px;display:flex;gap:6px">${sh}${ed}</div>`:`${val}${sh?' '+sh:''}`; }   /* the investor's own Profile: the buttons on a line of their own, so a narrow panel keeps them in view */
function wireEin(v){ v.querySelectorAll('[data-ein-show]').forEach(b=>{ const cell=v.querySelector(`[data-ein-val="${b.dataset.einShow}"]`); if(!cell) return; let t=null; const lbl=b.getAttribute('aria-label');
  const hide=()=>{ clearTimeout(t); cell.textContent=cell.dataset.mask; b.textContent='Show'; b.setAttribute('aria-label',lbl); delete b.dataset.on; };
  b._einHide=hide;
  b.onclick=async()=>{ if(b.dataset.on){ hide(); return; } b.disabled=true;
    try{ const n=await api.revealEin(b.dataset.einShow); cell.textContent=String(n||''); b.textContent='Hide'; b.setAttribute('aria-label',lbl.replace(/^Show the whole/,'Hide the').replace(/^Show both/,'Hide both')); b.dataset.on='1'; t=setTimeout(hide,30000); }
    catch(e){ toast(/too many/i.test(e&&e.message||'')?'Too many views in one hour. Try again later.':'Could not show the tax ID. Please try again, or contact us.'); }
    finally{ b.disabled=false; } }; }); }
document.addEventListener('visibilitychange',()=>{ if(document.hidden) document.querySelectorAll('[data-ein-show][data-on]').forEach(b=>b._einHide&&b._einHide()); });
const EIN_NOTE='Tax ID: an EIN for an LLC, trust, partnership or company account; an SSN or ITIN for an account in a person\'s name (a joint account: both owners\'). Shown as the last 4 digits; Show displays the whole number for 30 seconds.';
const EIN_TH='<th title="EIN for a company account; SSN or ITIN for a person. Last 4 digits shown">Tax ID</th>';
/* Self-service (2026-12-18, Lena: "investor can go into their own portal and change or add their tax id"; no team login, a top owner
   included, writes one). The same rules as the database's, to answer at once; the database checks again and decides. */
const TAX_PERSONAL=['Individual','Joint','IRA'], EIN_BAD=new Set(['00','07','08','09','17','18','19','28','29','49','69','70','78','79','89','96','97']);
function taxIdCheck(raw,kind,legal){ const s=String(raw||'').trim(), d=s.replace(/[\s-]/g,''); let k=String(kind||'').toLowerCase()||null;
  if(!/^\d{9}$/.test(d)) return {err:'Not a tax ID: 9 digits, like 12-3456789 or 123-45-6789.'};
  if(k&&!['ein','ssn','itin'].includes(k)) return {err:'Unknown kind of tax ID: ein, ssn or itin.'};
  const einD=/^\d{2}-\d{7}$/.test(s), ssnD=/^\d{3}-\d{2}-\d{4}$/.test(s);
  if((einD&&(k==='ssn'||k==='itin'))||(ssnD&&k==='ein')) return {err:'The dashes and the kind do not match: an EIN is written 12-3456789, an SSN or ITIN 123-45-6789.'};
  k=k||(einD?'ein':ssnD?'ssn':TAX_PERSONAL.includes(legal||'')?'ssn':'ein'); if(k==='ssn'&&d[0]==='9') k='itin';
  const mid=+d.slice(3,5);
  if(k==='ein'&&EIN_BAD.has(d.slice(0,2))) return {err:'Not an EIN: 9 digits, like 12-3456789, with a prefix the IRS gives.'};
  if(k==='ssn'&&(['000','666'].includes(d.slice(0,3))||mid===0||d.slice(5)==='0000')) return {err:'Not a Social Security number: 9 digits, like 123-45-6789, never 000 or 666 first, 00 in the middle or 0000 last.'};
  if(k==='itin'&&(d[0]!=='9'||!((mid>=50&&mid<=65)||(mid>=70&&mid<=88)||(mid>=90&&mid<=92)||(mid>=94&&mid<=99)))) return {err:'Not an ITIN: 9 digits, like 9XX-70-XXXX, starting with 9.'};
  return {d,kind:k}; }
function taxIdCheck2(raw,first,legal){ const s=String(raw||'').trim(), d=s.replace(/[\s-]/g,'');
  if(legal!=='Joint') return {err:'A second tax ID only on a Joint account.'};
  if(first.kind==='ein') return {err:'Two tax IDs only for the two owners of a joint account (SSNs or ITINs), not with an EIN.'};
  if(!/^\d{9}$/.test(d)) return {err:'Not a tax ID: 9 digits, like 12-3456789 or 123-45-6789.'};
  if(/^\d{2}-\d{7}$/.test(s)) return {err:'The second tax ID of a joint account is an SSN or ITIN, written 123-45-6789.'};
  const r=taxIdCheck(d,d[0]==='9'?'itin':'ssn',legal); if(r.err) return r;
  return r.d===first.d?{err:'The two tax IDs are the same.'}:r; }
async function taxSelfOn(){ try{ return await api.taxSelfOn(); }catch(e){ console.warn('Tax ID self-service not read',e.message||e); return false; } }
/* the Add / Change dialog: the number is typed, checked, sent once and never kept; the dialog and its fields go when it closes */
function taxDialog(e,x){ const joint=e.legal_type==='Joint', k0=x?x.kind:(TAX_PERSONAL.includes(e.legal_type||'')?'ssn':'ein');
  return new Promise(resolve=>{
    const ov=document.createElement('div'); ov.className='overlay';
    ov.innerHTML=`<div class="modal" role="dialog" aria-modal="true" aria-labelledby="tdT"><h3 id="tdT" style="color:var(--ink)">${x?'Change':'Add'} the tax ID</h3>
      <p class="small muted" style="margin:0">${esc(e.name)}${e.legal_type?` (${esc(e.legal_type)})`:''}. Type the whole number. Only you can add or change it here; we keep it scrambled and show the last 4 digits. Each change is recorded.</p>
      <form class="stack" id="tdF" autocomplete="off">
        <label>Kind<select name="kind"><option value="ein"${k0==='ein'?' selected':''}>EIN (a company, trust or partnership)</option><option value="ssn"${k0==='ssn'?' selected':''}>SSN (a person)</option><option value="itin"${k0==='itin'?' selected':''}>ITIN (a person without an SSN)</option></select></label>
        <label>${joint?'First owner\'s tax ID':'Tax ID'}<input name="n1" required inputmode="numeric" autocomplete="off" spellcheck="false" maxlength="11" placeholder="${k0==='ein'?'12-3456789':'123-45-6789'}"></label>
        ${joint?`<label>Second owner's SSN or ITIN (optional)<input name="n2" inputmode="numeric" autocomplete="off" spellcheck="false" maxlength="11" placeholder="123-45-6789"></label><p class="small muted" style="margin:0">${x&&x.last4_2?'To keep both numbers, type both. ':''}Leave it empty for one number.</p>`:''}
        <div class="note small" id="tdErr" role="alert" hidden></div>
        <div class="toolbar" style="justify-content:flex-end"><button class="btn" type="button" id="tdCancel">Cancel</button><button class="btn primary" type="submit">Save</button></div>
      </form></div>`;
    document.body.appendChild(ov); const f=ov.querySelector('#tdF'), err=ov.querySelector('#tdErr');
    const say=m=>{ err.textContent=m; err.hidden=false; };
    f.kind.onchange=()=>{ f.n1.placeholder=f.kind.value==='ein'?'12-3456789':'123-45-6789'; };
    const done=v=>{ document.removeEventListener('keydown',keys); f.reset(); ov.remove(); resolve(v); };
    const keys=ev=>{ if(ev.key==='Escape'){ ev.preventDefault(); done(null); } };
    ov.querySelector('#tdCancel').onclick=()=>done(null); ov.onclick=ev=>{ if(ev.target===ov) done(null); };
    f.onsubmit=async ev=>{ ev.preventDefault(); err.hidden=true; const sp=v=>String(v||'').replace(/[\s\u00a0]+/g,''), kind=f.kind.value, n1=sp(f.n1.value), n2=f.n2?sp(f.n2.value):'';
      if(x&&x.last4_2&&!n2){ say('This joint account has two tax IDs on file. To keep both, type both numbers.'); return; }   /* one number alone would remove the co-owner's (the database refuses it too) */
      const a=taxIdCheck(n1,kind,e.legal_type); if(a.err){ say(a.err); return; }
      if(String(n2).trim()){ const b=taxIdCheck2(n2,a,e.legal_type); if(b.err){ say(b.err); return; } }
      if(!confirm(`Save ${n2?'these tax IDs':'this tax ID'} for ${e.name}? ${x?`It replaces the ${x.last4_2?'two numbers':'number'} on file.`:'No number is on file yet.'}`)) return;
      const btn=f.querySelector('button[type=submit]'); btn.disabled=true;
      try{ const r=await api.setMyTaxId(e.id,n1,kind,String(n2).trim()||null); done(r||{}); }
      catch(e2){ say(/too many/i.test(e2&&e2.message||'')?'Too many changes in one hour. Try again later.':(e2&&e2.message)||'Could not save. Please try again, or contact us.'); btn.disabled=false; } };
    document.addEventListener('keydown',keys); setTimeout(()=>f.n1.focus(),0);
  });
}
function wireTaxEdit(v,entities,ein){ v.querySelectorAll('[data-ein-edit]').forEach(b=>{ const e=entities.find(x=>x.id===b.dataset.einEdit); if(!e) return;
  b.onclick=async()=>{ const r=await taxDialog(e,ein&&ein[e.id]); if(!r) return; toast(r.changed===false?'That number is already on file. Nothing changed.':'Tax ID saved.'); DATA.clear(); render(); }; }); }

async function vProfile(v){
  const u=me(); const {entities}=await loadMine(); const st=await api.settings(); const irTo=st.ir_email||IR_EMAIL; const irLink=`<a href="mailto:${esc(irTo)}">${esc(irTo)}</a>`;
  const own=!S.viewAs&&!S.roleAs&&u.id===S.user.id; const mfaPanel=own?(await recentSigninsHtml()):'';   /* passwords and security questions change only through a new setup link (Lena, 2026-11-29) */
  const crp=await changeRequestPanel();   /* wave D: here as well as on Accounts, which an investor with one account does not see */
  const ctp=await contactsPanel();   /* item 4: here too, for the same reason */
  const ein=await einMap(); const einShow=!S.viewAs&&!S.roleAs&&u.id===S.user.id;   /* in View as: the last 4 only; the whole number is the investor's (a top owner: the investor's page) */
  const selfOn=einShow&&u.role==='investor'&&!u.is_contact&&!!ein&&await taxSelfOn(), mayEdit=e=>selfOn&&e.investor_id===u.id;   /* Add / Change: the investor's own accounts only, never in View as or a role preview */
  const einOn=einAny(ein,entities.map(e=>e.id))||entities.some(mayEdit);
  v.innerHTML=`<div class="pagehead"><div><h1>Profile</h1><p>Contact details we use for reporting and distributions.</p></div></div>
  <div class="split">
  <div class="panel"><header><h3>Contact details</h3></header><div class="body"><form class="stack" id="pf">
    <div class="row"><label>Full name<input name="full_name" value="${esc(u.full_name||'')}" required maxlength="120"></label><label>Phone<input name="phone" value="${esc(fmtPhone(u.phone||''))}" data-phone autocomplete="tel"></label></div>
    <label>Email (sign-in address)<input value="${esc(u.email||'')}" disabled></label>
    <div class="eyebrow" style="margin-top:6px">Mailing address</div>
    <label>Address<input name="address_line1" value="${esc(u.address_line1||'')}" placeholder="Street address"></label>
    <label>Address line 2<input name="address_line2" value="${esc(u.address_line2||'')}" placeholder="Apt, suite, floor (optional)"></label>
    <div class="addr"><label>City<input name="city" value="${esc(u.city||'')}"></label><label>State<input name="state" value="${esc(u.state||'')}"></label></div>
    <div class="addr"><label>ZIP / postal code<input name="postal_code" value="${esc(u.postal_code||'')}"></label><label>Country<input name="country" value="${esc(u.country||'US')}"></label></div>
    <div><button class="btn primary" type="submit">Save changes</button></div>
  </form>
  <p class="small muted" style="margin:16px 0 0;max-width:65ch">To change your email, bank instructions${selfOn?'':' or tax information'}, ${crp?`use <a href="#" data-scroll="#crPanel">Request a change</a> below, or email us at ${irLink}`:`please email us directly at ${irLink}`}.${selfOn?' To add or change a tax ID, use <b>Add</b> or <b>Change</b> under Investing entities.':''}</p></div></div>
  <div class="panel"><header><h3>Investing entities</h3></header><div class="tablewrap"><table><thead><tr><th>Entity</th><th>Type</th>${einOn?EIN_TH:''}</tr></thead><tbody>${entities.map(e=>`<tr><td><b>${esc(e.name)}</b>${e.city?`<div class="small muted">${esc([e.city,e.state].filter(Boolean).join(', '))}</div>`:''}</td><td>${esc(e.legal_type||'')}</td>${einOn?`<td style="white-space:nowrap">${einCell(e.id,ein,einShow,mayEdit(e))}</td>`:''}</tr>`).join('')||'<tr><td colspan="2" class="empty">No entities on file.</td></tr>'}</tbody></table>${einOn&&(Object.keys(ein).length||selfOn)?`<div class="body small muted" style="padding-bottom:0">${EIN_NOTE}${selfOn?' Use <b>Add</b> or <b>Change</b> to enter the tax ID of your own account; each change is recorded.':''}</div>`:''}<div class="body small muted">Entities are the accounts your investments are held in (trusts, IRAs, LLCs). To add or rename one, ${crp?`use <a href="#" data-scroll="#crPanel">Request a change</a> below, or email us at ${irLink}`:`please email us directly at ${irLink}`}.</div></div></div>
  ${mfaPanel}
  </div>${ctp?`<div style="margin-top:16px">${ctp}</div>`:''}${crp?`<div style="margin-top:16px">${crp}</div>`:''}`;
  wireContacts(v); wireEin(v); wireTaxEdit(v,entities,ein);
  wirePhone(v); lockForm(v.querySelector('#pf'),{confirm:'Save your contact details?'}); wireChangeRequest(v);
  v.querySelectorAll('[data-scroll]').forEach(a=>a.onclick=e=>{ e.preventDefault(); document.querySelector(a.dataset.scroll)?.scrollIntoView({behavior:'smooth',block:'start'}); });
  v.querySelector('#pf').onsubmit=async e=>{e.preventDefault(); if(S.viewAs){ toast('Viewing as an investor — profile is read-only here.'); return; } const fd=new FormData(e.target); const f={}; for(const k of ['full_name','phone','address_line1','address_line2','city','state','postal_code','country']) f[k]=(fd.get(k)||'').trim()||null; if(!f.full_name){ toast('Please enter your full name.'); return; } if(f.phone&&(f.phone.match(/\d/g)||[]).length<7){ toast('Please enter the phone number in digits, with the area code.'); return; } if(f.phone) f.phone=fmtPhone(f.phone); try{ S.user=await api.updateProfile(u.id,f); toast('Profile saved.'); render(); }catch(err){ toast('Could not save: '+(err.message||err)); } };
}

/* --- Contact (DESIGN_NOTES §4 item 10) --- */
async function vContact(v){
  const st=await api.settings(); const u=me();
  const to=st.ir_email||IR_EMAIL;
  v.innerHTML=`<div class="pagehead"><div><h1>Contact us</h1><p>Questions about a distribution, a document or your account?</p></div></div>
  <div class="split">
    <div class="panel"><header><h3>Email investor relations</h3></header><div class="body"><form class="stack" id="cf">
      <div class="row"><label>Your name<input value="${esc(u.full_name||'')}" disabled></label><label>Your email<input value="${esc(u.email||'')}" disabled></label></div>
      <label>Subject<select name="subject"><option>Question about a distribution</option><option>Question about a tax document</option><option>Update my contact details</option><option>Interested in a new offering</option><option>Something else</option></select></label>
      <label>Message<textarea name="body" rows="6" required placeholder="How can we help?"></textarea></label>
      <div><button class="btn primary" type="submit">Email investor relations</button></div>
    </form></div></div>
    <div class="panel"><header><h3>Investor relations</h3></header><div class="body" style="display:grid;gap:10px">
      <div><b>${esc(st.ir_name||'Investor Relations')}</b><div class="muted small">${esc(irPerson(st)?(st.ir_title||FIRM):FIRM)}</div></div>
      <dl class="kv" style="grid-template-columns:auto 1fr"><dt>Email</dt><dd style="text-align:left"><a href="mailto:${esc(to)}">${esc(to)}</a></dd>${st.ir_phone?`<dt>Phone</dt><dd style="text-align:left"><a href="tel:${esc(st.ir_phone.replace(/[^0-9+]/g,''))}">${esc(st.ir_phone)}</a></dd>`:''}</dl>
    </div></div>
  </div>`;
  v.querySelector('#cf').onsubmit=e=>{ e.preventDefault(); const fd=new FormData(e.target);
    const subj=`[Investor portal] ${fd.get('subject')} — ${u.full_name||u.email}`;
    const body=`${fd.get('body')}\n\n—\n${u.full_name||''}${u.entity_name?' · '+u.entity_name:''}\n${u.email||''}`;
    location.href=`mailto:${encodeURIComponent(to)}?subject=${encodeURIComponent(subj)}&body=${encodeURIComponent(body)}`; toast('Opening your email app…'); };
}

/* --- Help (2026-12-14, Lena): common questions with short answers, for investors (and the team's "View as"). The text lives
   here: no database row, no firm's name written out (FIRM and the settings fill it in). Each answer is written from what the
   investor pages above really show; change an answer when its page changes. `signin` marks the ones the sign-in page shows
   too, for a person who cannot get in. A link is [label, page, Documents folder]. --- */
function helpItems(c){ const ir=c.irLink, firm=esc(FIRM);
  return [
   ['Signing in',[
    {id:'first',signin:true,q:'How do I sign in for the first time?',a:[`${firm} sends you a welcome email with a setup link. Open it and choose your password and three security questions. From then on you sign in with your email address and that password.`,`No email, or the link is too old? On the sign-in page choose <b>First time here? Get your setup link</b> and enter the email address ${firm} has on file for you.`]},
    {id:'link',signin:true,q:'My setup link does not work.',a:[`A setup link works once and only for 24 hours. Ask for a new one: on the sign-in page choose <b>First time here? Get your setup link</b>.`,`Nothing after 5 minutes? Check your spam folder, or write to ${ir}.`]},
    {id:'forgot',signin:true,q:'I forgot my password.',a:[`On the sign-in page choose <b>Forgot your password?</b>. Enter your email address, answer your three security questions and choose a new password.`,`All three answers must match. After five wrong tries the reset is locked for one hour. If you no longer know your answers, ask ${ir} for a new setup link.`]},
    {id:'change',signin:true,q:'How do I change my password or my security questions?',a:[`To change your password, sign out and use <b>Forgot your password?</b> on the sign-in page. To change your security questions as well, ask ${ir} for a new setup link: with it you choose a new password and new questions.`]},
    {id:'two',signin:true,q:'I also invest through another company that has its own portal. Do I need a second email address?',a:[`No. You can use the same email address. Each portal has its own setup link and its own password, and shows only your investments with that company. This portal is the ${firm} portal.`]}]],
   ['Your investments',[
    {id:'own',q:'Where do I see what I own?',a:[`<b>Dashboard</b> shows your totals and your positions. <b>Investments</b> has one card for each investment; select a card for its activity, documents and updates.${c.multi?' <b>Accounts</b> shows the same by the entity you invest through (you, your trust, your LLC, your IRA).':''}`],links:[['Open Investments','investments']]},
    {id:'contributed',q:'What does "Contributed" mean?',a:[`It is the money you paid into the investment: your wires, plus anything transferred in from another holding. It does not go down when you receive a distribution.`]},
    {id:'classd',q:'I am in Class D. Where is my 3% discount?',a:[`<b>Contributed</b> shows the money you wired. The discount is not money you wired, so it is not part of that number. It shows as its own line, <b>Class D discount (3%)</b>, in the <b>Activity</b> list of the investment.`,`Together they make up your full position. Example: $485,000 wired plus a $15,000 discount is a $500,000 position.`,`To see it: <b>Investments</b>, select the investment, then look under <b>Activity</b>. If the line is missing or looks wrong, write to ${ir}.`],links:[['Open Investments','investments']]},
    {id:'amount',q:'Why do I see only an amount for one of my investments?',a:[`For some investments the portal shows the name and your contributed amount only. Those have no detail page, no activity list and no distributions in the portal yet.`,`For the details of such an investment, write to ${ir}.`]},
    {id:'dist',q:'Where are my distributions?',a:[`<b>Distributions</b> lists every payment with its date and amount. You can filter by year and by investment, and download the list with <b>Download CSV</b>.`],links:[['Open Distributions','distributions']]},
    {id:'stmt',q:'Can I get a statement of my account?',a:[`Yes. On the <b>Dashboard</b> (or on <b>Documents</b>) choose <b>Account statement (PDF)</b>.`],links:[['Open my statement','statement']]}]],
   ['Documents',[
    {id:'k1',q:'Where are my K-1s and other tax documents?',a:[`<b>Documents</b>, folder <b>Tax</b>. Pick the year at the top, or type part of the name in the filter box. <b>Open</b> opens the file.`],links:[['Open my tax documents','documents','Tax']]},
    {id:'docs',q:'Where are my subscription papers and other files?',a:[`<b>Documents</b> has four folders: <b>General</b>, <b>Tax</b>, <b>Capital Calls</b> and <b>Subscription</b>. Your signed subscription papers are under <b>Subscription</b>.`],links:[['Open my documents','documents']]},
    {id:'missing',q:'A document is missing or looks wrong.',a:[`Tell investor relations which investment, which year and which account it is for. Use the <b>Contact</b> page or write to ${ir}.`],links:[['Open Contact','contact']]},
    ...(c.forms?[{id:'form',q:'I was asked to sign a form. Where is it?',a:[`It is on your <b>Dashboard</b> under <b>Action needed</b>. Either choose <b>1. Download the form</b>, sign it, then <b>2. Upload the signed copy (PDF)</b>; or, where offered, choose <b>Sign with DocuSign</b>.`,`Your signed copy is then filed under <b>Documents</b>.`],links:[['Open my Dashboard','dashboard']]}]:[])]],
   ['Capital calls',[
    {id:'call',q:'What is a capital call, and how do I answer one?',a:[`A capital call asks the holders of an investment to pay in more money. When ${firm} issues one that includes you, a notice opens when you sign in, and a <b>Capital calls</b> panel shows on your <b>Dashboard</b> with your amount, the due date and the notice.`,`Choose <b>Opt in</b> or <b>Decline</b>. You can change your answer until the due date. Opting in changes nothing until your wire is received and recorded.`,`Were you expecting a capital call and do not see one? Write to ${ir}.`],links:[['Open my Dashboard','dashboard']]}]],
   ['Your account and other people',[
    ...(c.contacts?[{id:'contact',q:'Can my accountant or my spouse see my account?',a:[`Yes. On <b>Profile</b>, under <b>Contacts on your accounts</b>, fill in <b>Ask to add a contact</b> and choose <b>Send to investor relations</b>. Investor relations confirms each new contact before any access is given, and you get an email when the contact is added.`,`A contact signs in with their own email address and reads that account's holdings, activity and documents, tax documents included. They cannot change anything, sign for you, answer a capital call or see bank forms. You can end their access at any time with <b>Remove access</b>.`],links:[['Open my Profile','profile']]}]:[]),
    {id:'details',q:'How do I change my name, address, phone, email or bank details?',a:[`Name, phone and mailing address: on <b>Profile</b> choose <b>Edit</b>, change them, then choose <b>Save</b>.${c.taxSelf?' The tax ID of an account: on <b>Profile</b> choose <b>Add</b> or <b>Change</b> next to it.':''}`,c.requests?`Email address, bank instructions, ${c.taxSelf?'other tax details':'tax details'}, a new account or a new name on an account: on <b>Profile</b> use <b>Request a change</b>. Please do not write bank account numbers there; for new bank instructions investor relations sends you a bank form.`:`Email address, bank instructions, ${c.taxSelf?'other tax details':'tax details'}, a new account or a new name on an account: write to ${ir}. Please do not put bank account numbers in an email.`],links:[['Open my Profile','profile']]},
    ...(c.taxSelf?[{id:'taxid',q:'How do I add or change the tax ID of my account?',a:[`On <b>Profile</b>, under <b>Investing entities</b>, choose <b>Add</b> (no number on file yet) or <b>Change</b>. Choose the kind: EIN for a company, trust or partnership; SSN or ITIN for a person. Type the whole number, then choose <b>Save</b>. A joint account can have both owners' numbers.`,`Only you can add or change the tax ID of your accounts; the ${firm} team cannot. Each change is recorded. The portal shows the last 4 digits; <b>Show</b> displays the whole number for 30 seconds.`],links:[['Open my Profile','profile']]}]:[]),
    {id:'who',q:'Who do I contact for help?',a:[`${c.irName?esc(c.irName)+', ':''}investor relations at ${firm}: ${ir}${c.irPhone?', '+esc(c.irPhone):''}. You can also use the <b>Contact</b> page.`],links:[['Open Contact','contact']]}]]]; }
const helpList=(items,withLinks)=>items.map(x=>`<details class="helpq" data-helpq="${x.id}"><summary>${esc(x.q)}</summary><div class="ans">${x.a.map(p=>`<p>${p}</p>`).join('')}${withLinks&&x.links?`<div class="toolbar">${x.links.map(([l,k,f])=>`<button class="btn sm" type="button" data-go="${k}"${f?` data-folder-go="${f}"`:''}>${esc(l)}</button>`).join('')}</div>`:''}</div></details>`).join('');
async function vHelp(v){
  const st=await api.settings(); await loadMine(); syncAccountsNav(); const u=me(); const to=st.ir_email||IR_EMAIL;
  const own=!!u&&!isStaff(u.role)&&!u.is_contact;   /* a contact asks for nothing: no contacts panel, no change request */
  const taxSelf=own&&u.role==='investor'&&!!(await einMap())&&await taxSelfOn();   /* the investor adds or changes their own tax ID (2026-12-18) */
  const secs=helpItems({irLink:`<a href="mailto:${esc(to)}">${esc(to)}</a>`,irName:irPerson(st),irPhone:st.ir_phone,multi:!!S.multiAcct,forms:!!S.waveD,contacts:own&&!!S.contacts,requests:own&&!!S.waveD,taxSelf});
  v.innerHTML=`${demoBanner()}<div class="pagehead"><div><h1>Help</h1><p>Common questions about the ${esc(FIRM)} investor portal. Select a question to read its answer.</p></div></div>
  ${secs.map(([t,items])=>`<div class="panel" data-helpsec><header><h3>${esc(t)}</h3></header>${helpList(items,true)}</div>`).join('')}
  <div class="note">Did not find your answer? Write to <a href="mailto:${esc(to)}">${esc(to)}</a> or use the <a href="#" data-go="contact">Contact</a> page.</div>
  ${u&&!isStaff(u.role)&&!S.viewAs?'<div class="toolbar"><button class="btn sm" type="button" id="tourAgain">Show the welcome tour again</button></div>':''}
  ${await feedbackPanel()}`;
  wire(v,{}); wireFeedback(v,()=>go('help'));
  const ta=v.querySelector('#tourAgain'); if(ta) ta.onclick=()=>welcomeTour({force:true});
}

/* ---- Feedback (2026-12-14). A short form of set answers. Since 2026-12-17 (Lena) also an optional message of up to 1000 characters, once
   the database has that step (S.feedbackText): long numbers (7 digits or more: SSN, EIN, account, card, phone) are taken out, here and again
   in the database. The message never goes to GitHub.
   A report is kept in the portal. The team reads its own company's reports under Settings › Feedback and labels each one:
   Needs fix (only these can be sent to GitHub as an issue), No action, Done. Shown only once the database has the step. ---- */
const FB_KIND=[['problem','Something is not working'],['question','I have a question'],['idea','I have a suggestion']];
const FB_AREA=[['sign_in','Signing in'],['dashboard','Dashboard'],['investments','Investments'],['distributions','Distributions'],['documents','Documents'],['capital_calls','Capital calls'],['forms','Forms'],['profile','Profile and contacts'],['other','Something else']];
const FB_DETAIL={problem:[['cannot_open','It does not open or load'],['wrong_number','A number looks wrong'],['missing','Something is missing'],['error_message','I see an error message'],['slow','It is slow'],['looks_wrong','It looks wrong on my screen'],['other','Something else']],
  question:[['how_to','How do I do something'],['where_find','Where do I find something'],['what_means','What does something mean'],['other','Something else']],
  idea:[['new_feature','Add something new'],['easier','Make something easier'],['more_info','Show more information'],['other','Something else']]};
const FB_IMPACT=[['blocked','It blocks me'],['workaround','I can work around it'],['minor','It is small']];
const FB_STATUS={new:'New',needs_fix:'Needs fix',no_action:'No action',done:'Done'};
const FB_SENDER={new:'Received',needs_fix:'Being looked at',no_action:'Read',done:'Done'};   /* what the sender sees */
const fbLabel=(list,k)=>(list.find(x=>x[0]===k)||[,k||''])[1];
const fbWhat=r=>fbLabel(FB_DETAIL[r.kind]||[],r.detail);
const fbMessage=x=>String(x||'').replace(/[\u0000-\u0009\u000b-\u001f\u007f]/g,' ').replace(/[0-9](?:[ -]?[0-9]){6,}/g,'[number removed]').replace(/^[ \n]+|[ \n]+$/g,'').slice(0,1000)||null;   /* the database's feedback_clean_message */
function cleanFeedback(f){ const kind=String(f.kind||''), area=String(f.area||''), detail=String(f.detail||''); let impact=f.impact?String(f.impact):null;
  if(!FB_DETAIL[kind]||!FB_AREA.some(x=>x[0]===area)||!FB_DETAIL[kind].some(x=>x[0]===detail)) throw new Error('Choose one of the listed answers.');
  if(kind==='problem'){ if(!FB_IMPACT.some(x=>x[0]===impact)) throw new Error('Choose one of the listed answers.'); } else impact=null;
  const cut=(x,n)=>x?String(x).replace(/[\u0000-\u001f\u007f]/g,' ').trim().slice(0,n)||null:null;
  const message=f.message?fbMessage(f.message):null;
  return {message,kind,area,detail,impact,page:cut(f.page,40),browser:cut(f.browser,200),screen:cut(f.screen,20),last_error:kind==='problem'?cut(f.last_error,300):null,trail:cut(f.trail,300),context:cut(f.context,200)}; }
function feedbackForm(){ const opts=l=>l.map(([k,t])=>`<option value="${k}">${esc(t)}</option>`).join('');
  return `<form class="stack" id="fbF"><div class="grid2">
    <label>What is it about<select name="kind" id="fbKind" required><option value="">Choose…</option>${opts(FB_KIND)}</select></label>
    <label>Which part of the portal<select name="area" required><option value="">Choose…</option>${opts(FB_AREA)}</select></label>
    <label>What best describes it<select name="detail" id="fbDetail" required disabled><option value="">Choose the first answer</option></select></label>
    <label id="fbImpactL" hidden>How much does it get in your way<select name="impact" id="fbImpact"><option value="">Choose…</option>${opts(FB_IMPACT)}</select></label></div>
    ${S.feedbackText?`<label>Anything to add? (optional)<textarea name="message" id="fbMsg" rows="3" maxlength="1000" placeholder="Tell us in your own words."></textarea></label>
    <p class="small muted" style="margin:-6px 0 0">Please do not type account numbers, Social Security numbers, EINs or passwords: long numbers are removed. <span id="fbMsgN"></span></p>`:''}
    <div class="toolbar"><button class="btn primary" type="submit" ${S.viewAs?'disabled title="Only the person signed in can send feedback"':''}>Send feedback</button></div></form>`; }
/* the Feedback button in the menu, on every page: the form in a dialog, so the report keeps the page the person is on.
   On a page that already shows the form (Help, the team's Feedback list) it goes to that form instead. */
function feedbackDialog(){ const on=document.querySelector('#fbF'); if(on){ on.scrollIntoView({block:'center'}); const k=on.querySelector('#fbKind'); if(k) k.focus(); return; }
  const ov=document.createElement('div'); ov.className='overlay'; ov.id='fbDlg';
  ov.innerHTML=`<div class="modal" role="dialog" aria-modal="true" aria-labelledby="fbT" style="width:min(640px,100%)"><h3 id="fbT" style="color:var(--ink)">Send feedback</h3>
    <p class="small muted" style="margin:0">About the page you are on. Choose an answer in each box${S.feedbackText?', and add a few words if you like':': there is nothing to type'}. The page name is sent with it, never your figures.</p>
    ${feedbackForm()}<div class="toolbar" style="justify-content:flex-end"><button class="btn" type="button" id="fbCancel">Cancel</button></div></div>`;
  document.body.appendChild(ov); const close=()=>{ ov.remove(); document.removeEventListener('keydown',esc_); }, esc_=e=>{ if(e.key==='Escape') close(); };
  document.addEventListener('keydown',esc_); ov.querySelector('#fbCancel').onclick=close; ov.onclick=e=>{ if(e.target===ov) close(); };
  wireFeedback(ov,close); const k=ov.querySelector('#fbKind'); if(k) k.focus(); }
/* ---- Welcome tour (2026-12-19, Jordan; PLAN_WELCOME_TOUR.md). Four short cards on the Dashboard, once per person in each browser.
   Investors and contacts only: never the team, never View as (the page must stay exactly as the investor sees it). "Seen" is kept in
   this browser's storage (nwc.tour.v1.<person>), like the sidebar setting: no database, no email. Help has "Show the welcome tour again". ---- */
const TOUR_KEY=id=>'nwc.tour.v1.'+id;
function tourSeen(id){ try{ return localStorage.getItem(TOUR_KEY(id))==='1'; }catch(_){ return true; } }   /* storage blocked: never shown, rather than shown on every visit */
function tourMark(id){ try{ localStorage.setItem(TOUR_KEY(id),'1'); }catch(_){} }
function tourSteps(){ const contact=!!(S.user&&S.user.is_contact);
  return [
    {t:`Welcome to the ${FIRM} investor portal`,p:'Your investments, distributions and documents, in one place. This short tour takes 30 seconds.',go:['dashboard']},
    {t:'Your investments',p:`<b>Investments</b> lists each deal ${contact?'you can see':'you hold'}${S.multiAcct?'; <b>Accounts</b> lists each investing account':''}. The <b>Dashboard</b> shows the totals, with the account statement one click away.`,go:['investments','accounts','dashboard']},
    {t:'Money and documents',p:'<b>Distributions</b> shows each payment. <b>Documents</b> holds the K-1s, statements and subscription papers.',go:['distributions','documents']},
    {t:'Help is one click away',p:`<b>Help</b> answers common questions. <b>Contact</b> reaches the team.${S.feedback?' The <b>Feedback</b> button at the bottom of the menu tells us what to improve.':''}`,go:['help','contact'],fb:true}]; }
function welcomeTour({force=false}={}){
  const u=S.user; if(!u||isStaff(u.role)||S.viewAs) return;
  if(!force&&(tourSeen(u.id)||document.querySelector('.overlay'))) return;   /* another dialog is open (a capital call due): the tour waits for the next visit */
  const steps=tourSteps(); let i=0; const prev=document.activeElement;
  const ov=document.createElement('div'); ov.className='overlay tour'; ov.id='tourDlg';
  const phone=()=>{ const n=document.getElementById('navSel'); return !!n&&getComputedStyle(n).display!=='none'; };   /* small phones: the menu is a dropdown at the top */
  const clearHl=()=>document.querySelectorAll('.tour-hl').forEach(e=>e.classList.remove('tour-hl'));
  const keys=e=>{ if(e.key==='Escape'){ e.preventDefault(); close(); } if(e.key==='Tab'){ const f=[...ov.querySelectorAll('button')]; const k=f.indexOf(document.activeElement); e.preventDefault(); f[(k+(e.shiftKey?-1:1)+f.length)%f.length].focus(); } };
  const close=()=>{ tourMark(u.id); clearHl(); document.removeEventListener('keydown',keys); ov.remove(); if(prev&&prev.focus&&document.contains(prev)) prev.focus(); };
  const draw=()=>{ const st=steps[i], last=i===steps.length-1; clearHl();
    if(phone()) document.getElementById('navSel').classList.add('tour-hl'); else st.go.forEach(k=>{ const b=document.querySelector(`nav [data-go="${k}"]`); if(b&&!b.hidden) b.classList.add('tour-hl'); });
    if(st.fb){ const f=document.getElementById('fbOpen'); if(f) f.classList.add('tour-hl'); }
    ov.innerHTML=`<div class="modal" role="dialog" aria-modal="true" aria-labelledby="tourT" aria-describedby="tourP" style="width:min(460px,100%)">
      <div class="eyebrow" id="tourN">Step ${i+1} of ${steps.length}</div><h3 id="tourT" style="color:var(--ink);margin:0">${esc(st.t)}</h3>
      <p id="tourP" style="margin:0">${st.p}</p>${phone()&&i>0?'<p class="small muted" style="margin:0" id="tourPhone">On a phone, these pages are in the menu at the top of the screen.</p>':''}
      <div class="toolbar" style="justify-content:space-between"><button class="btn" type="button" id="tourSkip">Skip tour</button><span style="display:flex;gap:8px">${i>0?'<button class="btn" type="button" id="tourBack">Back</button>':''}<button class="btn primary" type="button" id="tourNext">${last?'Done':'Next'}</button></span></div></div>`;
    ov.querySelector('#tourSkip').onclick=close;
    const b=ov.querySelector('#tourBack'); if(b) b.onclick=()=>{ i--; draw(); };
    ov.querySelector('#tourNext').onclick=()=>{ if(last) close(); else { i++; draw(); } };
    ov.querySelector('#tourNext').focus(); };
  document.body.appendChild(ov); document.addEventListener('keydown',keys); draw(); }
/* the team opens the page a report came from, as that investor (View as): what the person saw, live */
const FB_INV_VIEWS=['dashboard','investments','investment','accounts','account','statement','distributions','documents','offerings','profile','contact','help'];
function feedbackOpenAs(r,person){ if(!person||isStaff(person.role)) return; let view=String(r.page||'').split(':')[0], param=null; if(!FB_INV_VIEWS.includes(view)) view='dashboard';
  try{ const o=r.context?JSON.parse(r.context):null; if(o&&typeof o==='object'&&!Array.isArray(o)){ param={}; for(const [k,x] of Object.entries(o)) if(typeof x==='string'||typeof x==='number') param[k]=x; } }catch(e){ param=null; }
  S.viewAs=person; go(view,param&&Object.keys(param).length?param:null); }
async function feedbackPanel(){ const u=me(); if(!S.feedback||!u||isStaff(u.role)) return ''; const mine=(await api.feedback(u.id)).filter(r=>r.profile_id===u.id).slice(0,5);
  return `<div class="panel" id="fbPanel"><header><h3>Send feedback</h3></header><div class="body"><p class="small muted" style="margin:0 0 8px;max-width:70ch">Tell us about a problem, a question or a suggestion on the portal itself. Choose an answer in each box${S.feedbackText?', and add a few words if you like':': there is nothing to type'}. For anything about your own investment or account, please write to investor relations instead.</p>
    ${feedbackForm()}
    ${mine.length?`<div style="margin-top:12px"><div class="eyebrow">Your recent feedback</div><div class="tablewrap"><table><tbody>${mine.map(r=>`<tr data-fb="${r.id}"><td class="small" style="white-space:nowrap">${fmtWhen(r.created_at)}</td><td class="small">${esc(fbLabel(FB_AREA,r.area))} · ${esc(fbWhat(r))}</td><td><span class="pill ${r.status==='done'?'good':''}">${FB_SENDER[r.status]||'Received'}</span></td></tr>`).join('')}</tbody></table></div></div>`:''}
  </div></div>`; }
function wireFeedback(v,done){ const f=v.querySelector('#fbF'); if(!f) return; const k=f.querySelector('#fbKind'), d=f.querySelector('#fbDetail'), il=f.querySelector('#fbImpactL'), im=f.querySelector('#fbImpact');
  const msg=f.querySelector('#fbMsg'), msgN=f.querySelector('#fbMsgN'); if(msg&&msgN) msg.oninput=()=>{ msgN.textContent=msg.value.length>800?(1000-msg.value.length)+' characters left.':''; };
  k.onchange=()=>{ const l=FB_DETAIL[k.value]; d.disabled=!l; d.innerHTML=l?'<option value="">Choose…</option>'+l.map(([x,t])=>`<option value="${x}">${esc(t)}</option>`).join(''):'<option value="">Choose the first answer</option>'; const p=k.value==='problem'; il.hidden=!p; im.required=p; if(!p) im.value=''; };
  f.onsubmit=async e=>{ e.preventDefault(); const b=f.querySelector('button[type=submit]'); if(b.disabled) return; b.disabled=true;
    try{ const fd=new FormData(f); const r=await api.feedbackSend({message:S.feedbackText?fd.get('message'):null,kind:fd.get('kind'),area:fd.get('area'),detail:fd.get('detail'),impact:fd.get('impact')||null,page:fbPageName(S.view,S.param),trail:(S.trail||[]).join(' > '),context:fbContext(S.param),browser:navigator.userAgent,screen:window.innerWidth+'x'+window.innerHeight,last_error:S.lastErr||null});
      S.lastErr=null; toast('Thank you. Your feedback was sent'+(r&&r.no?' (number '+r.no+')':'')+'.'); done&&done(); }
    catch(err){ console.error(err); toast('Error: '+(err.message||err)); b.disabled=false; } }; }

/* --- Admin overview, deals and deal page (the firm-wide view Ledgerly's admin dashboard gives) --- */
async function adminData(){
  return DATA.get('adm:'+WALL.key(), async()=>{
  const [investors,invs,entities,classes,bals,metrics,docs,updates,interest]=await Promise.all([api.investors(),api.investments(),api.entities(),api.classes(),api.balances(),api.metrics(),api.documents(),api.updates(),api.interestRequests()]);
  const INV=by(invs,'id'), P=by(investors,'id'), E=by(entities,'id'), C=by(classes,'id');
  const rows=bals.map(b=>({...b,investor:P[b.investor_id],investment:INV[b.investment_id],entity:E[b.entity_id],cls:C[b.share_class_id]}));
  const deals=invs.map(i=>{ const ps=rows.filter(b=>b.investment_id===i.id); const t=totals(ps); const m=latestMetric(metrics,i.id);
    return {...i,positions:ps,n_investors:new Set(ps.map(b=>b.investor_id)).size,n_entities:new Set(ps.map(b=>b.entity_id||b.investor_id)).size,t,metric:m,last_dist:ps.map(b=>b.last_distribution_on).filter(Boolean).sort().pop()||null}; })
    .sort((a,b)=>(a.sort_order||0)-(b.sort_order||0)||a.name.localeCompare(b.name));
  const lps=investors.filter(u=>!isStaff(u.role)&&!u.is_contact), contacts=investors.filter(u=>!isStaff(u.role)&&u.is_contact);   /* item 4: a contact is not an investor: out of the lists, counts and pickers */
  const holders=new Set(rows.map(b=>b.investor_id));
  S.pendingDocs=docs.filter(z=>z.hidden).length;   /* shown as a badge on Documents › Document uploads */
  return {investors,lps,contacts,invs,entities,classes,rows,deals,metrics,docs,updates,interest,INV,P,E,C,
    firm:{...totals(rows),deals:invs.filter(i=>i.kind!=='fund').length,funds:invs.filter(i=>i.kind==='fund').length,investors:[...holders].filter(id=>P[id]&&!isStaff(P[id].role)).length,signedIn:lps.filter(u=>!isBlocked_(u)&&isActivated(u)).length,sponsors:Object.fromEntries(SIDES.map(k=>[k,lps.filter(u=>u.sponsor===k).length])),noEmail:lps.filter(u=>!u.email).length,entities:entities.length}};
  });
}

async function vAdminHome(v){
  for(const p of [wholeDeals(),api.capitalCalls(),...(S.waveD?[api.changeRequests(),api.formRequests(),api.formSlots()]:[]),...(S.contacts?[api.contactRequests()]:[])]) p.catch(()=>{});   /* the reads further down start now, together; each is then answered from the cache */
  const d=await adminData(); const f=d.firm;
  const W=await wholeDeals(); const whole=x=>{ const w=W&&W.get(x.id); return w?w.contributed:x.t.contributed; };   /* wave B: what the whole deal raised, both companies together (null before the database step: no column) */
  const todo=[];
  if(f.noEmail) todo.push([`${f.noEmail} investors have no email yet`,'admin',{tab:'investors',f:'noemail'}]);
  const noNoi=d.deals.filter(x=>!x.metric&&x.kind==='property'&&!/TEST|DEMO/.test(x.name)); if(noNoi.length) todo.push([`${noNoi.length} properties have no NOI entered`,'admin',{tab:'assets'}]);
  if(d.interest.length) todo.push([`${d.interest.length} interest request${d.interest.length===1?'':'s'} on offerings`,'admin',{tab:'interest'}]);
  const needAcctN=d.docs.filter(z=>z.hidden&&z.investor_id).length; if(needAcctN) todo.push([`${needAcctN} document${needAcctN===1?'':'s'} wait for an account to be chosen`,'admin',{tab:'documents',report:'uploads'}]);
  const noOwnerN=d.docs.filter(z=>z.hidden&&!z.investor_id).length; if(noOwnerN) todo.push([`${noOwnerN} bulk-loaded document${noOwnerN===1?'':'s'} ha${noOwnerN===1?'s':'ve'} no owner`,'admin',{tab:'documents',report:'uploads'}]);
  const ccAll=await api.capitalCalls(); const optIn=ccAll.flatMap(c=>c.items).filter(i=>i.status==='opted_in'||i.status==='partial');
  if(optIn.length){ const R=by(d.rows,'position_id'); const n=new Set(optIn.map(i=>R[i.position_id]?.investor_id).filter(Boolean)).size; const owed=sum(optIn,i=>Math.max(Number(i.amount_due)-Number(i.received_amount||0),0)); todo.push([`${n} investor${n===1?'':'s'} opted in to capital calls — ${fmt.usd(owed)} awaiting funds`,'admin',{tab:'transactions',focus:'calls',status:'opted_in'}]); }
  /* wave D: requests from investors, and forms waiting to come back */
  const [creqs,formsD,slotsD]=S.waveD?await Promise.all([api.changeRequests(),api.formRequests(),api.formSlots()]):[[],[],[]];
  const crOpen=creqs.filter(c=>c.status==='open'), crDone=creqs.filter(c=>c.status==='done').slice(0,5), mayCr=canEditRole(effRole())&&!S.viewAs;
  if(crOpen.length) todo.push([`${crOpen.length} request${crOpen.length===1?'':'s'} from investors to change their details`,'#creqPanel',null]);
  const openF=new Set(formsD.filter(q=>!q.closed_at).map(q=>q.id)), waiting=slotsD.filter(x=>openF.has(x.request_id)&&(x.status==='not_yet'||x.status==='opened')).length;
  if(waiting) todo.push([`${waiting} form${waiting===1?'':'s'} waiting to be signed and returned`,'admin',{tab:'documents',report:'forms'}]);
  const ctOpen=S.contacts?(await api.contactRequests()).filter(r=>r.status==='open'):[];   /* item 4: investors asking for a contact */
  if(ctOpen.length) todo.push([`${ctOpen.length} request${ctOpen.length===1?'':'s'} from investors to add a contact`,'#ctReqPanel',null]);
  const ctReqPanel=ctOpen.length?`<div class="panel" id="ctReqPanel"><header><h3>Contacts to confirm</h3><span class="small muted">${ctOpen.length} open</span></header><div class="tablewrap"><table><tbody>${ctOpen.map(r=>contactReqRow(r,d,mayCr,true)).join('')}</tbody></table></div><div class="body small muted">An investor asked to let this person read one of their accounts. Nothing is shared until you approve.</div></div>`:'';
  const crPanel=S.waveD?`<div class="panel" id="creqPanel"><header><h3>Requests from investors</h3><span class="small muted">${crOpen.length} open</span></header><div class="tablewrap"><table><tbody>${[...crOpen,...crDone].map(c=>{ const p=d.P[c.investor_id];
      return `<tr data-creq="${c.id}"><td class="small" style="white-space:nowrap">${fmtWhen(c.created_at)}</td><td style="white-space:normal">${p?`<a href="#" data-investor="${p.id}">${esc(p.full_name||p.email||'?')}${p.entity_name?' — '+esc(p.entity_name):''}</a>`:'—'}${bothNow()&&c.sponsor?' '+sidePill(c.sponsor):''}<div class="small" style="white-space:pre-wrap">${esc(c.body)}</div></td><td>${c.status==='done'?`<span class="pill good">Done</span><div class="small muted">${fmtWhen(c.done_at)}</div>`:mayCr?`<button class="btn sm" type="button" data-crdone="${c.id}" title="Mark this request as done">Done</button>`:'<span class="pill">Open</span>'}</td></tr>`; }).join('')||'<tr><td class="empty">No requests from investors yet.</td></tr>'}</tbody></table></div></div>`:'';
  const recentDocs=d.docs.slice(0,6);
  v.innerHTML=`${demoBanner()}<div class="pagehead"><div><div class="eyebrow">Admin Portal</div><h1>Portfolio overview</h1><p>Everything in the portal, across all investors, as of ${fmt.date(todayISO())}.</p></div><div class="toolbar"><button class="btn" data-go="deals">All deals</button>${S.waveD&&canEditRole(effRole())&&!S.viewAs?'<button class="btn" data-tab-go="documents" data-report="forms" data-focus="send" data-send-form>Send a form</button>':''}<button class="btn primary" data-tab-go="investors">Investors</button></div></div>
  <div class="tiles">
        <div class="tile"><div class="eyebrow">Total contributions</div><div class="v">${fmt.usd(f.contributed)}</div><div class="d">Invested to date</div></div>
    <div class="tile"><div class="eyebrow">Distributions paid</div><div class="v">${fmt.usd(f.distributed)}</div><div class="d">All deals, since inception</div></div>
    <div class="tile"><div class="eyebrow">Active investors</div><div class="v">${f.investors}</div><div class="d">${f.entities} entities · ${f.signedIn} activated</div>${bothNow()?`<div class="d">${SIDES.map(k=>`${k} ${f.sponsors[k]}`).join(' · ')}</div>`:''}</div>
    <div class="tile"><div class="eyebrow">Deals</div><div class="v">${f.deals}</div><div class="d">${d.deals.filter(x=>x.kind!=='fund'&&x.status==='Active').length} active</div></div>
    <div class="tile"><div class="eyebrow">Funds</div><div class="v">${f.funds}</div><div class="d">${d.deals.filter(x=>x.kind==='fund'&&x.status==='Active').length} active</div></div>
  </div>
  <div class="panel"><header><h2>Deals</h2><div class="toolbar"><span class="small muted">Click a deal for its classes and holders</span><button class="btn sm" id="csvDeals">Download CSV</button></div></header>
    <div class="tablewrap"><table class="sortable"><thead><tr><th>Deal</th><th>Status</th><th class="r">Investors</th><th class="r">Contributed</th>${W?`<th class="r" data-whole-col title="Both companies together, in a deal shared with ${esc(OTHER_SIDE?SIDE_NAME[OTHER_SIDE]:'the other company')}">Whole deal raised</th>`:''}<th class="r">Distributed</th><th>Last distribution</th></tr></thead><tbody>
    ${d.deals.map(x=>`<tr class="click" data-deal="${x.id}"><td><b>${esc(x.name)}</b><div class="small muted">${esc(x.market||'')}${x.units?' · '+x.units+' units':''}${x.kind==='fund'?' · Fund':''}</div></td><td>${statusPill(x.status)}</td><td class="r num">${x.n_investors}</td><td class="r num">${fmt.usd(x.t.contributed)}</td>${W?`<td class="r num" data-whole-raised>${fmt.usd(whole(x))}</td>`:''}<td class="r num">${fmt.usd(x.t.distributed)}</td><td>${fmt.date(x.last_dist)}</td></tr>`).join('')||`<tr><td colspan="${W?7:6}" class="empty">No deals loaded yet.</td></tr>`}
    ${d.deals.length?`<tr class="total"><td colspan="2">Total</td><td class="r num">${f.investors}</td><td class="r num">${fmt.usd(f.contributed)}</td>${W?`<td class="r num">${fmt.usd(sum(d.deals,whole))}</td>`:''}<td class="r num">${fmt.usd(f.distributed)}</td><td></td></tr>`:''}
    </tbody></table></div></div>
  <div class="split">
    <div style="display:grid;gap:16px;align-content:start">
      <div class="panel"><header><h3>Action items</h3></header><div class="body">${todo.length?`<ul style="margin:0;padding-left:18px;display:grid;gap:6px">${todo.map(([t,view,param],k)=>`<li><a href="#" data-todo="${k}">${esc(t)}</a></li>`).join('')}</ul>`:'<div class="muted">Nothing outstanding.</div>'}</div></div>
      ${ctReqPanel}
      ${crPanel}
      <div class="panel"><header><h3>Recent documents</h3><button class="btn sm" data-tab-go="documents">All</button></header><div class="tablewrap"><table><tbody>${recentDocs.map(x=>`<tr><td style="white-space:normal"><a href="#" data-doc="${x.id}">${esc(x.title)}</a><div class="small muted">${esc(x.category)} · ${esc(d.INV[x.investment_id]?.name||'Firm-wide')} · ${fmt.date(x.published_on)}</div></td></tr>`).join('')||'<tr><td class="empty">No documents yet.</td></tr>'}</tbody></table></div></div>
    </div>
    <div class="panel"><header><h3>Investor Communication</h3><button class="btn sm" data-tab-go="update">Post</button></header><div class="body updates">${d.updates.slice(0,4).map(x=>`<div class="update"><div class="small muted">${fmt.date(x.posted_on)} · ${esc(d.INV[x.investment_id]?.name||'Firm-wide')}</div><b>${esc(x.title)}</b><p>${esc(x.body)}</p>${attachLinks(x,d.docs)}</div>`).join('')||'<div class="empty">No investor communications yet.</div>'}</div></div>
  </div>`;
  wireAdmin(v,d,todo);
  wireContactReqs(v,ctOpen,d,()=>render());
  v.querySelectorAll('[data-crdone]').forEach(b=>b.onclick=async()=>{ b.disabled=true; try{ await api.changeRequestDone(b.dataset.crdone); toast('Marked done.'); render(); }catch(err){ toast(err.message||String(err)); b.disabled=false; } });
  v.querySelector('#csvDeals').onclick=()=>downloadCSV('deals',['Deal','Kind','Status','Investors','Contributed',...(W?['Whole deal raised']:[]),'Distributed','Last distribution'],d.deals.map(x=>[x.name,x.kind==='fund'?'Fund':'Deal',x.status,x.n_investors,n2(x.t.contributed),...(W?[n2(whole(x))]:[]),n2(x.t.distributed),x.last_dist||'']));
}

/* ---------- Change a holding (wave C, 2026-12-10) ----------
   One dialog for the five changes the database makes in one step: another class (a correction: it was always that class; or a
   conversion on a date), another account (or a new one, made in the same step), an added investment, and a corrected entry.
   Every change is previewed first: the preview is the real change, rolled back (database functions move_holding_class,
   move_holding_account, add_holding_investment, correct_holding_entry). Save writes it and a history line; Undo puts a change
   back, newest first (undo_holding_change). Owners and admins of the investor's company, and top owners, see the buttons; the
   database has the last word. Saving opens when the cutover date is set; the preview works before that.
   Option 2 (2026-12-11): a sixth choice, Other investor (move_holding_investor): to another investor of the same company. It shows
   once the database has it (S.invMove). Its history line shows on both investors' pages; one Undo puts both sides back. */
const HC_KIND={class_correction:'Class correction',class_conversion:'Class conversion',account_move:'Other account',investor_move:'Other investor',add_investment:'Added investment',entry_correction:'Corrected entry',undo:'Undo'};
const hcWho=(c,P)=>{ const n=id=>(P[id]&&(P[id].full_name||P[id].email))||''; return c.to_investor_id?`${n(c.investor_id)} → ${n(c.to_investor_id)}`:n(c.investor_id); };   /* a move between two investors names both */
const HC_TIP=()=>S.invMove?'Another class, another account, another investor, an added investment or a corrected entry':'Another class, another account, an added investment or a corrected entry';
const HC_LEGAL=['Individual','Joint','Trust','IRA','LLC','Partnership','Corporation','Fund','Other'];
const hcMayEdit=inv=>!!inv&&!S.viewAs&&canEditRole(effRole())&&(topNow()||inv.sponsor===viewSide());   /* the database: an owner or admin of the investor's company, or a top owner */
/* a dialog of its own: Esc closes, Tab stays inside, focus goes back where it was (Pass A 78) */
function hcShell(title,inner){ const ov=document.createElement('div'); ov.className='overlay';
  ov.innerHTML=`<div class="modal" role="dialog" aria-modal="true" aria-labelledby="hcT" style="width:min(920px,100%);max-height:92vh;overflow:auto" data-hc-dialog><h3 id="hcT" style="color:var(--ink)">${esc(title)}</h3>${inner}</div>`;
  document.body.appendChild(ov); const prev=document.activeElement;
  const items=()=>[...ov.querySelectorAll('button,input,select,textarea,a[href]')].filter(x=>!x.disabled&&x.type!=='hidden'&&!x.closest('[hidden]'));
  const keys=e=>{ if(e.key==='Escape'){ e.preventDefault(); close(); } if(e.key==='Tab'){ const f=items(); if(!f.length) return; const i=f.indexOf(document.activeElement); if(e.shiftKey&&i<=0){ e.preventDefault(); f[f.length-1].focus(); } else if(!e.shiftKey&&(i<0||i===f.length-1)){ e.preventDefault(); f[0].focus(); } } };
  const close=()=>{ document.removeEventListener('keydown',keys); ov.remove(); if(prev&&prev.isConnected&&prev.focus) prev.focus(); };
  document.addEventListener('keydown',keys); ov.onclick=e=>{ if(e.target===ov) close(); }; setTimeout(()=>(items()[0]||ov).focus(),0);
  return {ov,close}; }
/* the preview (or the saved result): what the database answered, in plain tables */
function hcResultHtml(r){ const u2=x=>x==null?'—':fmt.usd2(x), un=x=>x==null?'—':fmt.units(x), pc=x=>x==null?'—':fmt.pct(x,2), ch=(a,b,f)=>a===b?f(b):`${f(a)} → <b>${f(b)}</b>`;
  const W={new:'New',removed:'Removed',moved:'Moved',changed:'Changed'};
  const ent=(r.entries||[]).map(e=>{ const w=e.was||{}; return `<tr><td>${W[e.what]||esc(e.what)}</td><td>${esc(actName(e.activity))}${e.classification?' · '+esc(e.classification):''}</td><td>${e.was?ch(w.date,e.date,fmt.date):fmt.date(e.date)}</td><td class="small" style="white-space:normal">${e.was&&w.holding?ch(w.holding,e.holding,esc):esc(e.holding||'')}</td><td class="r num">${e.was?ch(w.units,e.units,un):un(e.units)}</td><td class="r num">${e.was?ch(w.amount,e.amount,u2):u2(e.amount)}</td></tr>`; }).join('');
  const ch2=(a,b,f)=>a===b?f(b):`${f(a)} →<br><b>${f(b)}</b>`;   /* two lines, so the table fits the dialog */
  const figOf=(bef,aft)=>{ const B=new Map((bef||[]).map(x=>[x.position_id,x])), A=new Map((aft||[]).map(x=>[x.position_id,x]));
    return [...new Set([...B.keys(),...A.keys()])].map(id=>{ const b=B.get(id)||{}, a=A.get(id)||{}, c=(k,f)=>ch2(b[k]??null,a[k]??null,f);
    return `<tr><td>${esc(a.class||b.class||'')} · ${esc(a.account||b.account||'')}${B.has(id)?'':' <span class="pill acc">new</span>'}</td><td class="r num">${c('committed',u2)}</td><td class="r num">${c('contributed',u2)}</td><td class="r num">${c('distributed',u2)}</td><td class="r num">${c('capital_balance',u2)}</td><td class="r num">${c('units',un)}</td><td class="r num">${c('ownership_pct',pc)}</td></tr>`; }).join(''); };
  const figT=(title,rows,attr)=>`<div class="eyebrow">${title}</div><div class="tablewrap"><table class="small" ${attr}><thead><tr><th>Holding</th><th class="r">Commitment</th><th class="r">Contributed</th><th class="r">Distributed</th><th class="r">Capital balance</th><th class="r">Units</th><th class="r">Own %</th></tr></thead><tbody>${rows||'<tr><td colspan="7" class="empty">None.</td></tr>'}</tbody></table></div>`;
  const two='to_investor' in r;   /* option 2: a move between two investors carries both investors' figures */
  const figs=two?figT(`${esc(r.investor||'')}: holdings in the deal`,figOf(r.before,r.after),'data-hc-figures')+figT(`${esc(r.to_investor||'')}: holdings in the deal`,figOf(r.to_before,r.to_after),'data-hc-figures-to')
               :figT("This investor's holdings in the deal",figOf(r.before,r.after),'data-hc-figures');
  const cls=(r.classes||[]).map(c=>`<div class="small" style="margin-top:6px"><b>${esc(c.class||'')}</b>${c.is_1031?' <span class="pill warn">1031</span>':''} · ${ch(c.units_before,c.units_after,un)} units in all</div>
    <div class="tablewrap"><table class="small" data-hc-class><thead><tr><th>Holder</th><th class="r">Units</th><th class="r">% before</th><th class="r">% after</th></tr></thead><tbody>${(c.holders||[]).map(h=>`<tr${h.this?' style="font-weight:600"':''}><td>${esc(h.label)}</td><td class="r num">${ch(h.units_before,h.units_after,un)}</td><td class="r num">${pc(h.pct_before)}</td><td class="r num">${pc(h.pct_after)}</td></tr>`).join('')}
    <tr class="muted"><td>All holders</td><td></td><td class="r num">${pc(Math.round(sum(c.holders||[],h=>h.pct_before)*100)/100)}</td><td class="r num">${pc(Math.round(sum(c.holders||[],h=>h.pct_after)*100)/100)}</td></tr></tbody></table></div>`).join('');
  return `<div class="note small" data-hc-summary><b>${esc(r.summary||'')}</b>${r.saved?'':' · <span class="muted">preview: nothing is saved yet</span>'}</div>
    ${(r.warnings||[]).map(w=>`<div class="note warn small" data-hc-warn="${esc(w.code||'')}">${esc(w.text||'')}</div>`).join('')}
    <div class="eyebrow">Entries (${(r.entries||[]).length})</div><div class="tablewrap"><table class="small" data-hc-entries><thead><tr><th>What</th><th>Activity</th><th>Date</th><th>Holding</th><th class="r">Units</th><th class="r">Amount</th></tr></thead><tbody>${ent||'<tr><td colspan="6" class="empty">No entry changes.</td></tr>'}</tbody></table></div>
    ${figs}
    ${cls?`<div class="eyebrow">Ownership of each class</div>${cls}`:''}`; }
/* the Change dialog for one holding row (a position_balances row: position_id, investor_id, investment_id, entity_id, share_class_id ...) */
async function changeHolding(h,d,done){ const today=todayISO(), inv=d.P[h.investor_id]||h.investor||{}, deal=d.INV[h.investment_id]||h.investment||{};
  const cls=d.classes.filter(c=>c.investment_id===h.investment_id).sort((a,b)=>String(a.name).localeCompare(String(b.name))), others=cls.filter(c=>c.id!==h.share_class_id);
  const ents=d.entities.filter(e=>e.investor_id===h.investor_id), otherEnts=ents.filter(e=>e.id!==h.entity_id);
  let tx=[]; try{ tx=(await api.transactions(h.investor_id)).filter(t=>t.position_id===h.position_id); }catch(e){ toast('Could not read the entries: '+(e.message||e)); return; }
  const newest=(a,b)=>String(b.date_of_record).localeCompare(String(a.date_of_record))||String(b.created_at||'').localeCompare(String(a.created_at||''));
  const invs=tx.filter(t=>t.activity==='Investment'&&Number(t.amount)>0).sort(newest), fixable=tx.filter(t=>t.activity==='Investment'||t.activity==='Dividend').sort(newest);
  const clsOpt=(list,sel)=>list.map(c=>`<option value="${c.id}" ${c.id===sel?'selected':''}>${esc(c.name)}${Number(c.unit_price)>0?' · '+fmt.usd2(c.unit_price)+'/unit':' · no unit price'}${c.is_1031?' · 1031':''}</option>`).join('');
  const entOpt=(list,sel)=>list.map(e=>`<option value="${e.id}" ${e.id===sel?'selected':''}>${esc(e.name)}${e.legal_type?' · '+esc(e.legal_type):''}</option>`).join('')+`<option value="__new" ${list.length?'':'selected'}>+ New account…</option>`;
  const newAcct=p=>`<div class="row" data-newacct="${p}" hidden><label>New account name<input name="${p}_name" maxlength="200" autocomplete="off"></label><label>Type<select name="${p}_type">${HC_LEGAL.map(t=>`<option>${t}</option>`).join('')}</select></label></div>`;
  const whole=`blank = the whole holding (${fmt.usd2(h.contributed)})`;
  /* option 2: the other investors of this investor's company (the database checks again) */
  const peers=S.invMove?d.investors.filter(x=>x&&x.role==='investor'&&x.id!==h.investor_id&&!!inv.sponsor&&x.sponsor===inv.sponsor).sort((a,b)=>String(a.full_name||'').localeCompare(String(b.full_name||''))||String(a.id).localeCompare(String(b.id))):[];
  const peerName=x=>{ const n=String(x.full_name||'').trim()||x.email||'Investor'; return peers.filter(y=>(String(y.full_name||'').trim()||y.email||'Investor')===n).length>1?`${n} · ${x.email||x.entity_name||String(x.id).slice(0,8)}`:n; };
  const peerEnts=id=>d.entities.filter(e=>e.investor_id===id).sort((a,b)=>String(a.name).localeCompare(String(b.name)));
  const KINDS=[['class_correction','Other class: correction','It was always that class. Its entries move there and the units are recounted at that class\'s price.',others.length>0],
    ['class_conversion','Other class: conversion','From a date on: a pair of conversion entries. The history stays on this line.',others.length>0],
    ['account_move','Other account','A pair of transfer entries to another account of this investor, or to a new one.',true],
    ...(S.invMove?[['investor_move','Other investor',"A pair of transfer entries to another investor of this company: one of their accounts, or a new one. Both investors' pages show the change; neither investor's entries name the other.",peers.length>0]]:[]),
    ['add_investment','Add an investment','One investment entry in this deal; a new holding if needed.',cls.length>0],
    ['entry_correction','Correct an entry','The amount or the dates of one investment or distribution of this holding.',fixable.length>0]];
  const first=KINDS.find(k=>k[3])[0];
  const {ov,close}=hcShell('Change a holding',`<p class="small muted" style="margin:0">${esc(inv.full_name||'')} · <b>${esc(deal.name||'')}</b> · ${esc(h.class_name||'')} · ${esc(h.entity_name||'')} · contributed ${fmt.usd2(h.contributed)} · ${fmt.units(h.units)} units</p>
    <form class="stack" id="hcF" novalidate>
      <fieldset style="border:0;padding:0;margin:0;display:grid;gap:4px"><legend class="small" style="margin-bottom:4px"><b>What changes?</b></legend>
        ${KINDS.map(([k,l,help,ok])=>`<label class="small" style="display:flex;flex-direction:row;gap:8px;align-items:flex-start;font-weight:400"><input type="radio" name="kind" value="${k}" ${k===first?'checked':''} ${ok?'':'disabled'} style="width:auto;margin-top:3px"><span><b>${l}</b> <span class="muted">${help}${ok?'':' (not possible for this holding)'}</span></span></label>`).join('')}</fieldset>
      <div class="stack" data-k="class_correction" hidden>
        <label>Correct to class<select name="cc_cls">${clsOpt(others,'')}</select></label>
        <label>Amount ($, ${whole})<input name="cc_amount" type="number" step="0.01" min="0.01"></label>
        ${invs.length>1?`<fieldset style="border:0;padding:0;margin:0"><legend class="small">Investments to move (none ticked = the newest first, and the last one is split)</legend>${invs.map(t=>`<label class="small" style="display:flex;flex-direction:row;gap:8px;align-items:center;font-weight:400"><input type="checkbox" name="cc_entries" value="${t.id}" style="width:auto"> ${fmt.date(t.date_of_record)} · ${fmt.usd2(t.amount)}${t.note?' · '+esc(t.note):''}</label>`).join('')}</fieldset>`:''}
      </div>
      <div class="stack" data-k="class_conversion" hidden>
        <label>Convert to class<select name="cv_cls">${clsOpt(others,'')}</select></label>
        <div class="row"><label>Amount ($, ${whole})<input name="cv_amount" type="number" step="0.01" min="0.01"></label><label>Date of the conversion<input name="cv_date" type="date" value="${today}" max="${today}"></label></div>
      </div>
      <div class="stack" data-k="account_move" hidden>
        <label>Move to account<select name="am_ent">${entOpt(otherEnts,'')}</select></label>${newAcct('am')}
        <div class="row"><label>Amount ($, ${whole})<input name="am_amount" type="number" step="0.01" min="0.01"></label><label>Date of the move<input name="am_date" type="date" value="${today}" max="${today}"></label></div>
      </div>
      ${S.invMove?`<div class="stack" data-k="investor_move" hidden>
        <div class="row"><label>Move to investor<select name="im_inv"><option value="">Choose an investor…</option>${peers.map(x=>`<option value="${x.id}">${esc(peerName(x))}</option>`).join('')}</select></label><label>Their account<select name="im_ent"><option value="">Choose the investor first</option></select></label></div>${newAcct('im')}
        <div class="row"><label>Amount ($, ${whole})<input name="im_amount" type="number" step="0.01" min="0.01"></label><label>Date of the move<input name="im_date" type="date" value="${today}" max="${today}"></label></div>
      </div>`:''}
      <div class="stack" data-k="add_investment" hidden>
        <div class="row"><label>Class<select name="ai_cls">${clsOpt(cls,h.share_class_id)}</select></label><label>Account<select name="ai_ent">${entOpt(ents,h.entity_id)}</select></label></div>${newAcct('ai')}
        <div class="row"><label>Amount ($)<input name="ai_amount" type="number" step="0.01" min="0.01"></label><label>Units (blank = amount ÷ unit price)<input name="ai_units" type="number" step="0.0001" min="0"></label></div>
        <div class="row"><label>Date of record<input name="ai_date" type="date" value="${today}" max="${today}"></label><label>Date sent<input name="ai_sent" type="date" value="${today}" max="${today}"></label></div>
        <div class="row"><label>Commitment grows by ($, blank = the amount)<input name="ai_commit" type="number" step="0.01" min="0"></label><label>Note (investors see it)<input name="ai_note" maxlength="300" placeholder="Additional investment"></label></div>
      </div>
      <div class="stack" data-k="entry_correction" hidden>
        <label>Entry<select name="ec_entry">${fixable.map(t=>`<option value="${t.id}">${fmt.date(t.date_of_record)} · ${esc(actLabel(t))} · ${fmt.usd2(t.amount)}${t.note?' · '+esc(t.note):''}</option>`).join('')}</select></label>
        <div class="row" style="grid-template-columns:1fr 1fr 1fr"><label>Amount ($)<input name="ec_amount" type="number" step="0.01" min="0.01"></label><label>Date of record<input name="ec_date" type="date" max="${today}"></label><label>Date sent<input name="ec_sent" type="date" max="${today}"></label></div>
      </div>
      <label>Reason (required; kept in the history of changes)<input name="reason" maxlength="500" autocomplete="off" placeholder="e.g. The subscription documents say Class A"></label>
      <div class="note warn small" id="hcErr" role="alert" hidden></div>
      <div id="hcOut" class="stack" aria-live="polite"></div>
      <label class="small" id="hcTickL" style="display:flex;flex-direction:row;gap:8px;align-items:center" hidden><input type="checkbox" id="hcTick" style="width:auto"> I have checked the 1031 status: make this change.</label>
      <div class="toolbar" style="justify-content:flex-end"><button class="btn" type="button" id="hcCancel">Cancel</button><button class="btn" type="button" id="hcPrev">Preview</button><button class="btn primary" type="submit" id="hcSave" disabled title="Preview first">Save</button></div>
    </form>`);
  const f=ov.querySelector('#hcF'), out=ov.querySelector('#hcOut'), err=ov.querySelector('#hcErr'), save=ov.querySelector('#hcSave'), prevB=ov.querySelector('#hcPrev'), tickL=ov.querySelector('#hcTickL'), tick=ov.querySelector('#hcTick');
  let shown=null;   /* the arguments of the preview on screen: Save sends exactly these */
  const kind=()=>(f.querySelector('input[name=kind]:checked')||{}).value;
  const fillEntry=()=>{ const t=fixable.find(x=>x.id===f.ec_entry.value); if(!t) return; f.ec_amount.value=t.amount??''; f.ec_date.value=t.date_of_record||''; f.ec_sent.value=t.date_sent||''; };
  const sync=()=>{ const k=kind(); f.querySelectorAll('[data-k]').forEach(s=>{ s.hidden=s.dataset.k!==k; });
    for(const p of ['am','ai','im']){ const box=f.querySelector(`[data-newacct="${p}"]`); if(!box) continue; box.hidden=!(f.querySelector(`[data-k] [name=${p}_ent]`).value==='__new'&&box.closest('[data-k]').dataset.k===k); } };
  const fillPeer=()=>{ if(!f.im_inv) return; const id=f.im_inv.value; f.im_ent.innerHTML=id?entOpt(peerEnts(id),''):'<option value="">Choose the investor first</option>'; };
  const stale=()=>{ shown=null; save.disabled=true; save.title='Preview first'; out.innerHTML=''; err.hidden=true; tickL.hidden=true; tick.checked=false; };
  const args=()=>{ const F=new FormData(f), g=n=>String(F.get(n)??'').trim(), num=n=>g(n)===''?null:Number(g(n)), dt=n=>g(n)||null, reason=g('reason'), k=kind();
    const acct=p=>{ const e=g(p+'_ent'); return e==='__new'?{entity:null,newAccount:{name:g(p+'_name'),legal_type:g(p+'_type')}}:{entity:e||null,newAccount:null}; };
    if(k==='class_correction'){ const ticked=F.getAll('cc_entries'); return ['class',{position:h.position_id,cls:g('cc_cls'),mode:'correction',amount:num('cc_amount'),entries:ticked.length?ticked:null,date:null,reason}]; }
    if(k==='class_conversion') return ['class',{position:h.position_id,cls:g('cv_cls'),mode:'conversion',amount:num('cv_amount'),entries:null,date:dt('cv_date'),reason}];
    if(k==='account_move') return ['account',{position:h.position_id,...acct('am'),amount:num('am_amount'),date:dt('am_date'),reason}];
    if(k==='investor_move') return ['investor',{position:h.position_id,investor:g('im_inv')||null,...acct('im'),amount:num('im_amount'),date:dt('im_date'),reason}];
    if(k==='add_investment') return ['add',{investor:h.investor_id,deal:h.investment_id,cls:g('ai_cls'),...acct('ai'),amount:num('ai_amount'),units:num('ai_units'),date:dt('ai_date'),dateSent:dt('ai_sent'),commitment:num('ai_commit'),note:g('ai_note')||null,reason}];
    return ['entry',{entry:g('ec_entry'),amount:num('ec_amount'),date:dt('ec_date'),dateSent:dt('ec_sent'),reason}]; };
  const fail=e=>{ err.textContent=(e&&e.message)||String(e); err.hidden=false; };
  f.addEventListener('change',e=>{ if(e.target===tick) return; if(e.target.name==='ec_entry') fillEntry(); if(e.target.name==='im_inv') fillPeer(); sync(); stale(); });
  f.addEventListener('input',e=>{ if(e.target!==tick) stale(); });
  prevB.onclick=async()=>{ stale(); const [k,a]=args(); if(!a.reason){ fail('Give a reason for the change.'); f.reason.focus(); return; }
    prevB.disabled=true; prevB.textContent='Working…';
    try{ const r=await api.previewHoldingChange(k,a); out.innerHTML=hcResultHtml(r); shown=[k,a]; const t=(r.warnings||[]).some(w=>w.tick); tickL.hidden=!t; save.disabled=false; save.title=''; }
    catch(e){ fail(e); } finally{ prevB.disabled=false; prevB.textContent='Preview'; } };
  f.onsubmit=async e=>{ e.preventDefault(); if(!shown){ prevB.click(); return; } const [k,a]=shown; save.disabled=true; save.textContent='Saving…';
    try{ const r=await api.saveHoldingChange(k,{...a,confirm1031:tick.checked}); close(); toast('Saved: '+(r.summary||'the change')+'. Undo it under Changes to holdings.'); done&&done(r); }
    catch(e2){ fail(e2); save.disabled=false; } finally{ if(save.isConnected) save.textContent='Save'; } };
  ov.querySelector('#hcCancel').onclick=close;
  fillEntry(); sync(); }
/* Undo one change: a reason, the preview (the real undo, rolled back), then Undo */
function undoChangeDialog(c,d,done){ const deal=d.INV[c.investment_id]||{};
  const {ov,close}=hcShell('Undo a change',`<p class="small muted" style="margin:0">${esc(hcWho(c,d.P))} · <b>${esc(deal.name||'')}</b> · ${esc(HC_KIND[c.kind]||c.kind)} of ${fmt.date(String(c.at).slice(0,10))}</p>
    <div class="note small"><b>${esc(c.summary||'')}</b>${c.reason?`<div class="muted">Reason: ${esc(c.reason)}</div>`:''}</div>
    <form class="stack" id="hcUF" novalidate><label>Reason for the undo (required; kept in the history)<input name="reason" maxlength="500" autocomplete="off"></label>
      <div class="note warn small" id="hcErr" role="alert" hidden></div><div id="hcOut" class="stack" aria-live="polite"></div>
      <div class="toolbar" style="justify-content:flex-end"><button class="btn" type="button" id="hcCancel">Cancel</button><button class="btn" type="button" id="hcPrev">Preview</button><button class="btn danger solid" type="submit" id="hcSave" disabled title="Preview first">Undo</button></div></form>`);
  const f=ov.querySelector('#hcUF'), out=ov.querySelector('#hcOut'), err=ov.querySelector('#hcErr'), save=ov.querySelector('#hcSave'), prevB=ov.querySelector('#hcPrev'); let shown=null;
  const fail=e=>{ err.textContent=(e&&e.message)||String(e); err.hidden=false; };
  f.addEventListener('input',()=>{ shown=null; save.disabled=true; out.innerHTML=''; err.hidden=true; });
  prevB.onclick=async()=>{ const reason=String(f.reason.value||'').trim(); shown=null; save.disabled=true; out.innerHTML=''; err.hidden=true; if(!reason){ fail('Give a reason for the undo.'); f.reason.focus(); return; }
    prevB.disabled=true; try{ const r=await api.previewUndoChange(c.id,reason); out.innerHTML=hcResultHtml(r); shown=reason; save.disabled=false; save.title=''; }catch(e){ fail(e); } finally{ prevB.disabled=false; } };
  f.onsubmit=async e=>{ e.preventDefault(); if(!shown){ prevB.click(); return; } save.disabled=true;
    try{ const r=await api.undoHoldingChange(c.id,shown); close(); toast('Undone: '+(c.summary||'the change')+'.'); done&&done(r); }catch(e2){ fail(e2); save.disabled=false; } };
  ov.querySelector('#hcCancel').onclick=close; }
/* the history of changes to one investor's holdings (or all of them), newest first, with Undo where it is still possible */
function hcHistoryHtml(list,d,{investorCol=false}={}){ const undone=new Map(list.filter(c=>c.undoes).map(c=>[c.undoes,c]));
  return `<div class="tablewrap"><table data-hc-history><thead><tr><th>When</th><th>Who</th>${investorCol?'<th>Investor</th>':''}<th>Deal</th><th>Change</th><th>Reason</th><th class="r">Entries</th><th></th></tr></thead><tbody>
    ${list.map(c=>{ const u=undone.get(c.id), inv=d.P[c.investor_id]; return `<tr data-hc-row="${c.id}"><td>${fmt.date(String(c.at).slice(0,10))}</td><td class="small">${esc(d.P[c.by_profile]?.full_name||'')}</td>${investorCol?`<td class="small">${esc(hcWho(c,d.P))}</td>`:''}<td>${esc(d.INV[c.investment_id]?.name||'')}</td><td style="white-space:normal"><b>${esc(HC_KIND[c.kind]||c.kind)}</b><div class="small muted">${esc(c.summary||'')}</div></td><td class="small muted" style="white-space:normal;max-width:240px">${esc(c.reason||'')}</td><td class="r num">${(c.entries||[]).length}</td>
      <td class="r">${c.kind==='undo'?'<span class="small muted">Undo line</span>':u?`<span class="small muted" data-hc-undone>Undone ${fmt.date(String(u.at).slice(0,10))}</span>`:hcMayEdit(inv)?`<button class="btn sm danger" data-hcundo="${c.id}" type="button">Undo</button>`:''}</td></tr>`; }).join('')}
  </tbody></table></div>`; }
async function vAdminDeals(v){
  const d=await adminData(); const W=await wholeDeals();   /* wave B: a shared deal's card also shows what the whole deal raised */
  v.innerHTML=`${demoBanner()}<div class="pagehead"><div><h1>Deals</h1><p>${d.deals.length} investments in the portal. Status and NOI are set under Investments &amp; NOI.</p></div><div class="toolbar"><button class="btn" data-tab-go="assets">Investments &amp; NOI</button></div></div>
  <div class="cards">${d.deals.map(x=>`<div class="card click" data-deal="${x.id}"><div class="top"><div><h3>${esc(x.name)}</h3><div class="small muted">${esc(x.market||'')}${x.units?' · '+x.units+' units':''}${x.kind==='fund'?' · Fund':''}</div></div><div style="display:flex;gap:6px;flex-wrap:wrap;justify-content:flex-end">${dealPills(x)}${statusPill(x.status)}</div></div>
    <dl class="kv"><dt>Contributed</dt><dd class="num">${fmt.usd(x.t.contributed)}</dd>${x.shared&&W&&W.get(x.id)?`<dt>Whole deal raised</dt><dd class="num" data-whole-raised>${fmt.usd(W.get(x.id).contributed)}</dd>`:''}<dt>Distributed</dt><dd class="num">${fmt.usd(x.t.distributed)}</dd><dt>Investors</dt><dd class="num">${x.n_investors}</dd><dt>Classes</dt><dd class="num">${d.classes.filter(c=>c.investment_id===x.id).length}</dd>${x.metric?`<dt>NOI (${esc(x.metric.period)})</dt><dd class="num">${fmt.usd(x.metric.noi)}</dd>`:''}<dt>Last distribution</dt><dd>${fmt.date(x.last_dist)}</dd></dl></div>`).join('')||'<div class="empty">No deals loaded yet.</div>'}</div>`;
  wireAdmin(v,d,[]);
}

async function vAdminDeal(v){
  const d=await adminData(); const x=d.deals.find(z=>z.id===S.param); if(!x) return go('deals');
  const ps=x.positions; const q=norm(S.param_q||'');
  const classes=d.classes.filter(c=>c.investment_id===x.id).map(c=>{ const cp=ps.filter(b=>b.share_class_id===c.id); const t=totals(cp); return {...c,n:new Set(cp.map(b=>b.entity_id||b.investor_id)).size,units:sum(cp,b=>b.units),t}; }).sort((a,b)=>a.name.localeCompare(b.name));
  const manual=ps.filter(b=>!b.share_class_id);
  const txns=(await api.transactionsFor(x.id)).filter(isDist);
  const batches=new Map(); for(const t of txns){ const k=[paidOn(t),t.classification,t.note||''].join('|'); if(!batches.has(k)) batches.set(k,{paid_on:paidOn(t),kind:t.classification,note:t.note,n:0,total:0}); const g=batches.get(k); g.n++; g.total+=Number(t.amount); }
  const recent=[...batches.values()].sort((a,b)=>b.paid_on.localeCompare(a.paid_on)).slice(0,12);
  const byYear={}; for(const t of txns){ const y=paidOn(t).slice(0,4); byYear[y]=(byYear[y]||0)+Number(t.amount); }
  const docs=d.docs.filter(z=>z.investment_id===x.id).slice(0,8); const ups=d.updates.filter(z=>z.investment_id===x.id).slice(0,3);
  const fh=x.kind==='fund'?await api.fundHoldings(x.id,S.user.id):[];
  const os=await otherSide(x); const ot=otherTotals(os); const o=otherOf(x);   /* the other company's part of a shared deal, as this company may see it */
  const own=viewSide()||x.host;   /* the whole deal on the tiles (wave B): this company's own figures plus the other company's, as this company may see them */
  const wd=ot.n?{sides:{[own]:{investors:x.n_investors,contributed:x.t.contributed,distributed:x.t.distributed},[o]:{investors:ot.investors,contributed:ot.contributed,distributed:ot.distributed}},
    investors:x.n_investors+ot.investors,contributed:x.t.contributed+ot.contributed,distributed:x.t.distributed+ot.distributed}:null;
  const canShare=effRole()==='owner'&&!S.roleAs&&(isTop(S.user)||x.host===viewSide());
  const clsF=S.param_cls||'all';
  const holders=ps.filter(b=>(clsF==='all'||b.share_class_id===clsF)&&(!q||norm((b.investor?.full_name||'')+' '+(b.entity_name||'')+' '+(b.class_name||'')+' '+(b.investor?.email||'')).includes(q))).sort((a,b)=>Number(b.capital_balance)-Number(a.capital_balance));
  /* Add an investor right here (same result as Log a transaction → Contribution → New investor in a deal). The draft lives in S.param_add while the form is open. */
  const A=S.param_add&&S.param_add.deal===x.id?S.param_add:null; let addHtml='', AI=null;
  if(A){ const LEGAL=['Individual','Joint','Trust','IRA','LLC','Partnership','Corporation','Fund','Other'];
    const dCls=d.classes.filter(c=>c.investment_id===x.id); const cls=dCls.find(c=>c.id===A.share_class_id)||(dCls.length===1?dCls[0]:null);
    const nwc=d.lps; const lp=nwc.find(u=>u.id===A.investor_id)||null; const ents=lp?d.entities.filter(e=>e.investor_id===lp.id):[];
    const entSel=lp?(A.entity_id&&(A.entity_id==='__new'||ents.some(e=>e.id===A.entity_id))?A.entity_id:(ents.length?(ents.length===1?ents[0].id:''):'__new')):'';
    const ent=ents.find(e=>e.id===entSel)||null; const ex=cls&&ent?ps.find(b=>b.share_class_id===cls.id&&b.entity_id===ent.id&&b.investor_id===lp.id):null; const up=Number(cls?.unit_price)||0;
    AI={LEGAL,dCls,cls,lp,ents,entSel,ent,ex,up};
    addHtml=`<div class="panel" id="addInvPanel"><header><h2>Add an investor to this deal</h2><button class="btn sm" id="aiCancel" type="button">Cancel</button></header><div class="body">
      <p class="small muted" style="margin:0 0 12px">Records a contribution to ${esc(x.name)}. The investor shows under Holders straight away. Add a brand-new investor under Investors first.</p>
      ${dCls.length?`<form class="stack" id="aiF" style="max-width:640px">
        <label>Investor${pick('aiInv','investor_id',nwc.map(u=>({v:u.id,l:investorLabel(u)})),{sel:lp?.id||'',blank:'Choose an investor…',required:true})}</label>
        <div class="row"><label>Share class<select name="share_class_id" id="aiCls" required>${dCls.length===1?'':'<option value="">Choose a class…</option>'}${dCls.map(c=>`<option value="${c.id}" ${c.id===cls?.id?'selected':''}>${esc(c.name)}${Number(c.pref_rate)?' · '+esc(c.pref_rate)+'% pref':''}${Number(c.unit_price)>0?' · '+fmt.usd(c.unit_price)+'/unit':''}</option>`).join('')}</select></label>
        ${lp?`<label>Investing entity<select name="entity_id" id="aiEnt" required>${ents.length>1?'<option value="">Choose an entity…</option>':''}${ents.map(e=>`<option value="${e.id}" ${e.id===entSel?'selected':''}>${esc(e.name)}${e.legal_type?' · '+esc(e.legal_type):''}</option>`).join('')}<option value="__new" ${entSel==='__new'?'selected':''}>+ New entity…</option></select></label>`:''}</div>
        ${entSel==='__new'?`<div class="row"><label>New entity name<input name="new_entity_name" required value="${esc(A.new_entity_name??lp.full_name??'')}"></label><label>Type<select name="new_entity_type">${LEGAL.map(t=>`<option ${t===(A.new_entity_type||'Individual')?'selected':''}>${t}</option>`).join('')}</select></label></div>`:''}
        ${ex?`<p class="small muted" style="margin:0">${esc(lp.full_name||'')} already holds ${esc(cls.name)} through ${esc(ent.name)} (contributed ${fmt.usd2(ex.contributed)}). This contribution is added to that position.</p>`:''}
        <div class="row"><label>Amount ($)<input name="amount" type="number" step="0.01" min="0.01" required value="${esc(A.amount??'')}"></label><label>Units (blank = amount ÷ unit price)<input name="units" type="number" step="0.0001" min="0" value="${esc(A.units??'')}" placeholder="${up?'÷ '+fmt.usd(up):'0'}"></label></div>
        ${ex?'':`<label>Commitment ($, blank = same as the amount)<input name="committed" type="number" step="0.01" min="0" value="${esc(A.committed??'')}"></label>`}
        <div class="row"><label>Date of record<input name="date_of_record" type="date" required value="${esc(A.date_of_record||todayISO())}"></label><label>Date sent / effective<input name="date_sent" type="date" value="${esc(A.date_sent||todayISO())}"></label></div>
        <label>Note (required; investors see it in their activity)<input name="note" required value="${esc(A.note||'')}" placeholder="e.g. Initial investment, wire received"></label>
        <div class="toolbar"><button class="btn primary" type="submit">Add investor</button></div>
      </form>`:`<div class="note">This deal has no share class yet. <a href="#" data-tab-go="assets" data-inv-sel="${x.id}">Add one under Investments &amp; NOI</a>, then come back.</div>`}
    </div></div>`; }
  v.innerHTML=`<button class="back" data-go="deals">← Deals</button>
  <div class="pagehead"><div><div class="eyebrow">${esc(x.market||'')}${x.units?' · '+x.units+' units':''}${x.acquired_on?' · Acquired '+fmt.date(x.acquired_on):''}${x.kind==='fund'?' · Fund':''}${x.external_name&&x.external_name!==x.name?' · Ledgerly: '+esc(x.external_name):''}</div><h1>${esc(x.name)}</h1><p>${esc(x.description||'')}</p></div><div class="toolbar">${dealPills(x)}${statusPill(x.status)}${canShare?`<button class="btn sm" id="shareDeal" type="button" data-owner>${x.shared?'Stop sharing':`Share with ${esc(o)}…`}</button>`:''}<button class="btn sm" id="viewGo" data-tab-go="assets" data-inv-sel="${x.id}" data-focus="view" title="What investors see of this deal. Click to open the setting.">Investors see: ${VIEW_LABEL[viewOf(x)]}</button><button class="btn sm" data-tab-go="assets" data-inv-sel="${x.id}">${hostHere(x)?'Edit status / NOI':'Status / NOI'}</button><button class="btn sm" data-tab-go="distribute" data-inv-sel="${x.id}">Log distribution</button><button class="btn sm" data-addinv type="button">Add investor</button></div></div>
  <div class="tiles">
    ${wd?`<div class="tile" data-whole-tile><div class="eyebrow">Investors (${SIDES.map(k=>SIDE_NAME[k]).join(' + ')})</div><div class="v">${wd.investors}</div><div class="d" data-whole>${bySide(wd,'investors',n=>n)}</div><div class="d">${ps.length} ${esc(own)} position${ps.length===1?'':'s'} · ${x.n_entities} entities</div></div>
    <div class="tile" data-whole-tile><div class="eyebrow">Total raised (${SIDES.map(k=>SIDE_NAME[k]).join(' + ')})</div><div class="v">${fmt.usd(wd.contributed)}</div><div class="d" data-whole>${bySide(wd,'contributed',fmt.usd)}</div></div>
    <div class="tile" data-whole-tile><div class="eyebrow">Total distributed</div><div class="v">${fmt.usd(wd.distributed)}</div><div class="d" data-whole>${bySide(wd,'distributed',fmt.usd)}</div><div class="d">${txns.length} ${esc(own)} payments · last ${fmt.date(x.last_dist)}</div></div>`
    :`<div class="tile"><div class="eyebrow">Positions</div><div class="v">${ps.length}</div><div class="d">${x.n_investors} investors · ${x.n_entities} entities</div></div>
    <div class="tile"><div class="eyebrow">Contributed</div><div class="v">${fmt.usd(x.t.contributed)}</div><div class="d">${x.n_investors} investors · ${x.n_entities} entities</div></div>
    <div class="tile"><div class="eyebrow">Distributed</div><div class="v">${fmt.usd(x.t.distributed)}</div><div class="d">${txns.length} payments · last ${fmt.date(x.last_dist)}</div></div>`}
    <div class="tile"><div class="eyebrow">Trailing 12 months</div><div class="v">${fmt.usd(x.t.t12)}</div><div class="d">${fmt.pct(x.t.yield)} of contributed</div></div>
    <div class="tile"><div class="eyebrow">NOI${x.metric?' · '+esc(x.metric.period):''}</div><div class="v">${x.metric?fmt.usd(x.metric.noi):'—'}</div><div class="d">${x.metric?(x.metric.occupancy_pct!=null?'Occupancy '+fmt.pct(x.metric.occupancy_pct):'Admin-entered'):'Not entered yet'}</div></div>
  </div>
  <div class="split">
    <div class="panel"><header><h2>Share classes</h2>${ot.n?`<span class="small muted" data-own-only>${esc(viewSide()||'')} holders only</span>`:''}</header><div class="tablewrap"><table class="sortable"><thead><tr><th>Class</th><th class="r">Holders</th><th class="r">Units</th><th class="r">Contributed</th><th class="r">Distributed</th><th class="r">% of deal</th></tr></thead><tbody>
      ${classes.map(c=>`<tr><td>${esc(c.name)}${c.is_1031?' <span class="pill brass">1031</span>':''}${c.pref_rate!=null?` <span class="small muted">${fmt.pct(c.pref_rate)} pref</span>`:''}</td><td class="r num">${c.n}</td><td class="r num">${fmt.units(c.units)}</td><td class="r num">${fmt.usd(c.t.contributed)}</td><td class="r num">${fmt.usd(c.t.distributed)}</td><td class="r num">${x.t.contributed?fmt.pct(c.t.contributed/x.t.contributed*100):'—'}</td></tr>`).join('')}
      ${manual.length?`<tr><td>Manual positions</td><td class="r num">${manual.length}</td><td class="r num">—</td><td class="r num">${fmt.usd(sum(manual,b=>b.contributed))}</td><td class="r num">${fmt.usd(sum(manual,b=>b.distributed))}</td><td class="r num"></td></tr>`:''}
      ${!classes.length&&!manual.length?'<tr><td colspan="6" class="empty">No positions.</td></tr>':''}
    </tbody></table></div></div>
    <div class="panel"><header><h3>Distributions by year</h3></header><div class="body">${yearChart(byYear,'distributions')}</div></div>
  </div>
  ${x.kind==='fund'?`<div class="panel"><header><h2>What the fund owns</h2><span class="small muted">${x.fund_entity_id?'Through '+esc(d.E[x.fund_entity_id]?.name||'')+(fh.length?' · deployed '+fmt.usd(fh.reduce((a,h)=>a+Number(h.fund_capital),0))+' of '+fmt.usd(Number(fh[0].fund_total_capital))+' LP capital':'')+'. Change under Investments & NOI.':'Not linked: choose the fund\'s entity under Investments & NOI'}</span></header>${fh.length?`<div class="tablewrap"><table class="sortable"><thead><tr><th>Asset</th><th>Status</th><th class="r">Contributed</th><th class="r">Distributed to fund</th><th class="r">% of deployed</th><th class="r">Fund's class ownership</th></tr></thead><tbody>${(()=>{const dep=fh.reduce((a,h)=>a+Number(h.fund_capital),0);return fh.map(h=>`<tr class="click" data-deal="${h.investment_id}"><td><b>${esc(h.name)}</b></td><td>${statusPill(h.status)}</td><td class="r num">${fmt.usd(h.fund_contributed)}</td><td class="r num">${fmt.usd(h.fund_distributed)}</td><td class="r num">${dep>0?fmt.pct(Number(h.fund_capital)/dep*100):'—'}</td><td class="r num">${fmt.pct(h.fund_ownership_pct,2)}</td></tr>`).join('')})()}</tbody></table></div>`:'<div class="empty">No holdings found for this entity.</div>'}</div>`:''}
  ${(()=>{ const subs=d.docs.filter(z=>z.investment_id===x.id&&z.category==='Subscription'&&!z.hidden); const pend=d.docs.filter(z=>z.investment_id===x.id&&z.hidden).length; const ents=new Set(ps.map(b=>b.entity_id||'p'+b.investor_id)); const invOf={}; ps.forEach(b=>{ invOf[b.entity_id||'p'+b.investor_id]=b.investor_id; }); const withDoc=[...ents].filter(k=>subs.some(z=>(z.entity_id&&z.entity_id===k)||(!z.entity_id&&z.investor_id===invOf[k]))).length; x._subs=subs;
    return subs.length||pend?`<div class="small muted" style="margin:-8px 0 0">${subs.length?`Subscription documents on file for ${withDoc} of ${ents.size} holders`:''}${pend?`${subs.length?' · ':''}<a href="#" data-tab-go="documents" data-report="uploads">${pend} file${pend===1?'':'s'} awaiting an owner</a>`:''}.</div>`:''; })()}
  ${addHtml}
  ${otherSidePanel(x,os,{contributed:x.t.contributed,distributed:x.t.distributed,capital:sum(ps,b=>b.capital_balance)})}
  <div class="panel"><header><h2>${os&&os.rows.length?esc(viewSide()||'')+' holders':'Holders'} (${ps.length})</h2><div class="toolbar"><select id="hcls"><option value="all">All classes</option>${classes.map(c=>`<option value="${c.id}" ${c.id===clsF?'selected':''}>${esc(c.name)} (${c.n})</option>`).join('')}</select><input type="search" id="hq" data-filter="#holdTbl" placeholder="Type to filter" value="${esc(S.param_q||'')}" style="width:220px"><button class="btn sm" id="csvHold">Download CSV</button><button class="btn sm" data-addinv type="button">Add investor</button></div></header>
    <div class="tablewrap tall"><table class="sortable" id="holdTbl"><thead><tr><th>Investor</th><th>Entity</th><th>Class</th><th class="r">Units</th><th class="r">Contributed</th><th class="r">Distributed</th><th class="r">Own %</th><th>Docs</th><th></th></tr></thead><tbody>
    ${holders.slice(0,500).map(b=>{const sd=(x._subs||[]).find(z=>(z.entity_id&&z.entity_id===b.entity_id)||(!z.entity_id&&z.investor_id===b.investor_id)); return `<tr><td><a href="#" data-investor="${b.investor_id}"><b>${esc(b.investor?.full_name||'')}</b></a><div class="small muted">${esc(b.investor?.email||'no email')}</div></td><td>${esc(b.entity_name||'')}</td><td class="small">${esc(b.class_name||'')}</td><td class="r num">${fmt.units(b.units)}</td><td class="r num">${fmt.usd(b.contributed)}</td><td class="r num">${fmt.usd(b.distributed)}</td><td class="r num">${fmt.pct(b.ownership_pct,2)}</td><td style="white-space:nowrap">${sd?`<a href="#" data-doc="${sd.id}" title="${esc(sd.title)}">PPM</a>`:''}${!sd?'<span class="muted">—</span>':''}</td><td><div class="acts"><button class="btn sm" data-viewas="${b.investor_id}">View as</button>${hcMayEdit(b.investor||d.P[b.investor_id])?`<button class="btn sm" data-hcchange="${b.position_id}" type="button" title="${HC_TIP()}">Change</button>`:''}${`<button class="btn sm danger" data-rmholder="${b.position_id}" title="Delete this holder and all of its activity in this deal">Remove</button>`}</div></td></tr>`}).join('')||'<tr><td colspan="10" class="empty">No match.</td></tr>'}
    </tbody></table></div></div>
  <div class="split">
    <div class="panel"><header><h3>Recent distributions${os&&os.rows.length?' ('+esc(viewSide()||'')+' holders)':''}</h3><button class="btn sm" data-tab-go="transactions" data-focus="history">Recent portal entries</button></header><div class="tablewrap"><table><thead><tr><th>Paid</th><th>Type</th><th>Note</th><th class="r">Positions</th><th class="r">Total</th></tr></thead><tbody>${recent.map(g=>`<tr><td>${fmt.date(g.paid_on)}</td><td>${esc(g.kind)}</td><td class="muted small" style="white-space:normal">${esc(g.note||'')}</td><td class="r num">${g.n}</td><td class="r num">${fmt.usd2(g.total)}</td></tr>`).join('')||'<tr><td colspan="5" class="empty">No distributions yet.</td></tr>'}</tbody></table></div></div>
    <div style="display:grid;gap:16px;align-content:start">
      <div class="panel"><header><h3>Documents</h3><button class="btn sm" data-tab-go="documents" data-report="other" data-inv-sel="${x.id}">All</button></header><div class="tablewrap"><table><tbody>${docs.map(z=>`<tr><td style="white-space:normal"><a href="#" data-doc="${z.id}">${esc(z.title)}</a><div class="small muted">${esc(z.category)} · ${fmt.date(z.published_on)}</div></td></tr>`).join('')||'<tr><td class="empty">No documents for this deal.</td></tr>'}</tbody></table></div></div>
      <div class="panel"><header><h3>Investor Communication</h3></header><div class="body updates">${ups.map(z=>`<div class="update"><div class="small muted">${fmt.date(z.posted_on)}</div><b>${esc(z.title)}</b><p>${esc(z.body)}</p>${attachLinks(z,d.docs)}</div>`).join('')||'<div class="empty">No updates for this deal.</div>'}</div></div>
    </div>
  </div>`;
  wireAdmin(v,d,[]);
  v.querySelector('#hcls').onchange=e=>{ S.param_q=v.querySelector('#hq').value; S.param_cls=e.target.value; render(); };
  /* Remove a holder: deletes the position and every ledger row on it (contributions, distributions, capital-call lines), and takes its units off the class total. For wrong entries; a normal exit is a Redemption. */
  v.querySelectorAll('[data-hcchange]').forEach(b=>b.onclick=e=>{ e.stopPropagation(); const h=ps.find(z=>z.position_id===b.dataset.hcchange); if(h) changeHolding(h,d,()=>{ S.cache={}; render(); }); });
  v.querySelectorAll('[data-rmholder]').forEach(b=>b.onclick=async()=>{ const h=ps.find(z=>z.position_id===b.dataset.rmholder); if(!h||b.disabled) return;
    const who=`${h.investor?.full_name||h.investor?.email||''} · ${h.entity_name||''} · ${h.class_name||''}`;
    const typed=prompt(`Remove this holder from ${x.name}?\n\n${who}\nContributed ${fmt.usd2(h.contributed)} · distributed ${fmt.usd2(h.distributed)} · ${fmt.units(h.units)} units · ${Number(h.n_txns)||0} ledger row${Number(h.n_txns)===1?'':'s'}\n\nThis deletes the position and ALL of its activity. The investor no longer sees this deal. It cannot be undone.${Number(h.distributed)>0?'\n\nNote: distributions already paid to this holder are deleted from the record too.':''}${h.external_account_number?'\n\nNote: this position came from Ledgerly. Loading the Ledgerly export again will bring it back.':''}\n\nUse this for wrong entries. If the investor really invested and is now leaving, use Redemption / exit instead, so the history is kept.\n\nType DELETE to confirm.`);
    if(typed==null) return; if(typed.trim()!=='DELETE') return toast('Nothing was deleted. Type DELETE in capital letters to confirm.');
    b.disabled=true;
    try{ await api.deletePosition(h.position_id); S.cache={}; toast('Holder removed.'); render();   /* the class total is the live sum of its holders' units: nothing to adjust */
    }catch(err){ console.error(err); toast('Error: '+(err.message||err)); if(b.isConnected) b.disabled=false; } });
  v.querySelectorAll('[data-addinv]').forEach(b=>b.onclick=()=>{ S.param_add={deal:x.id,focus:1}; render(); });
  const sh=v.querySelector('#shareDeal'); if(sh) sh.onclick=async()=>{
    const ok=x.shared?confirm(`Stop sharing ${x.name} with ${o}?\n\nThe ${o} team no longer sees this deal. This works only while ${o} has no holders in it.`)
                     :await confirmDanger({title:`Share ${x.name} with ${o}?`,word:x.name,button:'Share the deal',warning:`Only an owner of ${x.host} can share or stop sharing.`,summary:[`The ${o} team sees the deal, its classes, NOI and deal-wide documents, and can add ${o} investors to it.`,`Each team keeps seeing only its own investors by name; the other company's holders show as numbers.`,`${x.host} stays the host: it keeps the deal's facts and posts distributions and capital calls for the whole deal.`]});
    if(!ok) return; try{ await (x.shared?api.unshareDeal(x.id):api.shareDeal(x.id)); S.cache={}; toast(x.shared?'No longer shared.':`Shared with ${o}.`); render(); }catch(err){ toast('Could not change: '+(err.message||err)); } };
  if(A){ const panel=v.querySelector('#addInvPanel'); if(A.focus){ delete A.focus; requestAnimationFrame(()=>panel.scrollIntoView({block:'start',behavior:'smooth'})); }
    v.querySelector('#aiCancel').onclick=()=>{ S.param_add=null; render(); };
    const f=v.querySelector('#aiF'); const collect=()=>{ const o={}; if(f) for(const [k,val] of new FormData(f).entries()) o[k]=val; return o; };
    const re=o=>{ const y=window.scrollY; S.param_add={...A,...collect(),...o}; render().then?.(()=>window.scrollTo(0,y)); };
    const on=(sel,o)=>{ const el=v.querySelector(sel); if(el) el.onchange=()=>re(o); };
    on('#aiInv',{entity_id:'',new_entity_name:undefined}); on('#aiCls',{}); on('#aiEnt',{});
    if(f) f.onsubmit=async e=>{ e.preventDefault(); const btn=f.querySelector('button[type=submit]'); if(btn.disabled) return; btn.disabled=true;
      try{ const D=collect(); const {cls,lp,entSel,ent,ents,ex,LEGAL}=AI; const r2=n=>Math.round(Number(n)*100)/100, r4=n=>Math.round(Number(n)*10000)/10000;
        if(!lp) throw new Error('Choose the investor.'); if(!cls) throw new Error('Choose the share class.'); if(!entSel) throw new Error('Choose the investing entity.');
        if(ex&&!ex.n_txns&&(Number(ex.contributed)>0||Number(ex.units)>0)) throw new Error('That position has typed-in balances and no ledger rows. Edit it under Positions, or load its ledger first.');
        const amt=r2(D.amount); if(!(amt>0)) throw new Error('Amount must be above zero.');
        const note=(D.note||'').trim(); if(!note) throw new Error('A note is required: investors see it in their activity.'); if(!D.date_of_record) throw new Error('Date of record is required.');
        const units=D.units===''||D.units==null?(Number(cls.unit_price)>0?r4(amt/Number(cls.unit_price)):0):r4(D.units);
        let newEntity=null; if(!ent){ const nm=(D.new_entity_name||'').trim(); if(!nm) throw new Error('Type the new entity\'s name.');
          if(ents.some(z=>z.name.trim().toLowerCase()===nm.toLowerCase())) throw new Error(`${lp.full_name||'This investor'} already has an entity called "${nm}". Choose it from the list instead.`);
          newEntity={investor_id:lp.id,name:nm,legal_type:LEGAL.includes(D.new_entity_type)?D.new_entity_type:'Individual'}; }
        const committed=D.committed===''||D.committed==null?amt:r2(D.committed); if(!(committed>=0)) throw new Error('Commitment must be zero or more.');
        const entName=ent?ent.name:newEntity.name;
        if(!confirm(`Add this investor to ${x.name}?\n\n${lp.full_name||lp.email||''} · ${entName}${newEntity?' (new entity, '+newEntity.legal_type+')':''}\n${cls.name}: ${fmt.usd2(amt)} · ${fmt.units(units)} units${ex?'\nAdded to the existing position.':'\nCommitment '+fmt.usd2(committed)}\nDated ${fmt.date(D.date_of_record)} · "${note}"\n\nThe investor sees it immediately. You can undo it under Capital activity → Transactions → Recent portal entries.`)) return;
        let newEnt=null, created=null, pid=ex?.position_id;
        try{ if(newEntity) newEnt=await api.addEntity(newEntity);
          if(!ex){ created=await api.addPosition({investor_id:lp.id,entity_id:newEnt?newEnt.id:ent.id,investment_id:x.id,share_class_id:cls.id,committed,contributed:0,units:0}); pid=created.id; }
          await api.addTransactions([{position_id:pid,activity:'Investment',amount:amt,units,date_of_record:D.date_of_record,date_sent:D.date_sent||D.date_of_record,note,external_txn_id:'portal-u'+uid(),classification:null,counterparty:null}]);
        }catch(err){ if(created) await api.deletePosition(created.id).catch(()=>{}); if(newEnt) await api.deleteEntity(newEnt.id).catch(()=>{}); throw err; }
        S.param_add=null; S.cache={}; toast(`${lp.full_name||'Investor'} added to ${x.name}.`); render();
      }catch(err){ console.error(err); toast('Error: '+(err.message||err)); } finally{ if(btn.isConnected) btn.disabled=false; } }; }
  v.querySelector('#csvHold').onclick=()=>downloadCSV(`holders-${x.name.replace(/\W+/g,'_')}`,['Investor','Email','Entity','Class','Units','Contributed','Distributed','Ownership %'],holders.map(b=>[b.investor?.full_name,b.investor?.email||'',b.entity_name,b.class_name,b.units,n2(b.contributed),n2(b.distributed),b.ownership_pct]));
}

/* Class D discount on the team's investor page (2026-12-14). One row per Class D holding: the money wired, each credit and how
   the portal names it, and the three fixes. Shown once the database has the mark column (the demo always has it). */
const DISC_GATE='Giving or removing the Class D discount opens when the last Ledgerly import is done (the cutover date is set). Marking a credit that is already there works now. Nothing was written.';
const discCanEdit=u=>{ const m=S.user; return !!(m&&canEditRole(m.role)&&!S.roleAs&&!S.viewAs&&(isTop(m)||m.sponsor===u.sponsor)); };
function discountHoldings(ps,txns){   /* txns: already through markDiscounts */
  return ps.filter(b=>isClassD(b.class_name)).map(b=>{ const ts=txns.filter(t=>t.position_id===b.position_id).sort((x,y)=>String(x.date_of_record).localeCompare(String(y.date_of_record))||String(x.id).localeCompare(String(y.id)));
    const pays=ts.filter(t=>t.activity==='Investment'), adj=ts.filter(t=>t.activity==='Capital Balance Adjustment'), credits=adj.filter(t=>Number(t.amount)>0);
    const back=adj.filter(t=>Number(t.amount)<0&&t.discount_mark==='no').map(t=>Math.round(-Number(t.amount)*100)); const gone=new Set();   /* a removed credit: marked 'no', with its opposite entry */
    for(const t of credits){ if(t.discount_mark!=='no') continue; const i=back.indexOf(Math.round(Number(t.amount)*100)); if(i>=0){ back.splice(i,1); gone.add(t.id); } }
    const wired=sum(pays,t=>t.amount); return {b,pays,credits,gone,wired,due:Math.round(wired*300/97)/100,has:credits.some(t=>t.disc3)}; }); }
function discountPanel(u,ps,txns,cut){ const H=discountHoldings(ps,txns); if(!H.length) return '';
  const edit=discCanEdit(u), shut=cut===false, off=shut?' disabled title="Opens when the last Ledgerly import is done (the cutover date)."':'';
  const why=t=>t.discTeam?'marked by the team':t.discTag?"Ledgerly's label"+(t.external_label?': '+t.external_label:''):t.disc3?'3% of the money wired'+('external_label' in t?', unconfirmed':''):t.discount_mark==='no'?'marked by the team':'';
  const line=(h,t)=>`<div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin:2px 0"><span>${fmt.date(t.date_of_record)} · <b class="num">${fmt.usd2(t.amount)}</b> · ${h.gone.has(t.id)?'<span class="pill">Removed</span>':actPill({...t,class_name:h.b.class_name})}${why(t)&&!h.gone.has(t.id)?` <span class="muted small">${esc(why(t))}</span>`:''}</span>${edit&&!h.gone.has(t.id)?(t.disc3?`<button class="btn sm" data-dmark="no" data-dtx="${t.id}">Not the discount</button><button class="btn sm danger" data-dremove="${t.id}"${off}>Remove the discount</button>`:`<button class="btn sm" data-dmark="yes" data-dtx="${t.id}">This is the discount</button>`):''}</div>`;
  return `<div class="panel" id="discPanel"><header><h3>Class D discount</h3><span class="small muted">The 3% discount is a credit of 3/97 of the money wired. Each change here adds an admin note.</span></header><div class="tablewrap"><table><thead><tr><th>Holding</th><th class="r">Money wired</th><th>Credits</th><th></th></tr></thead><tbody>
    ${H.map(h=>`<tr><td style="white-space:normal"><b>${esc(h.b.investment?.name||'')}</b><div class="small muted">${esc(h.b.class_name||'')} · ${esc(h.b.entity_name||'')}</div></td><td class="r num">${fmt.usd2(h.wired)}</td><td style="white-space:normal">${h.credits.map(t=>line(h,t)).join('')||'<span class="muted small">No credit.</span>'}</td><td>${edit&&!h.has&&h.wired>0?`<button class="btn sm primary" data-dgive="${h.b.position_id}"${off}>Give the 3% discount (${fmt.usd2(h.due)})</button>`:''}</td></tr>`).join('')}
  </tbody></table></div>${edit&&shut?`<div class="body small muted" id="discShut">Give and Remove change the balance. They open when the last Ledgerly import is done (the cutover date). Marking a credit works now.</div>`:''}</div>`; }
function discountDialog(u,kind,h,t,done){ const who=u.full_name||u.email||'this investor', hold=`${h.b.investment?.name||''} · ${h.b.class_name||''} · ${h.b.entity_name||''}`;
  const amount=kind==='give'?h.due:Number(t.amount), day=kind==='give'?(h.pays[0]?.date_of_record||new Date().toISOString().slice(0,10)):t.date_of_record;
  const T={yes:['Mark as the Class D discount','The credit keeps its amount. It will read "Class D discount (3%)" for the team and the investor.'],no:['Mark as not the discount','The credit keeps its amount. It will read "Adjustment" for the team and the investor.'],
    give:['Give the 3% discount',`A credit of ${fmt.usd2(amount)} (3/97 of ${fmt.usd2(h.wired)} wired) is added. The capital balance goes up by that amount. Contributed does not change.`],
    remove:['Remove the discount',`An entry of ${fmt.usd2(-amount)} is added and the credit is marked as not the discount. The capital balance goes down by that amount. The first entry stays in the history.`]}[kind];
  const ov=document.createElement('div'); ov.className='overlay';
  ov.innerHTML=`<div class="modal" role="dialog" aria-modal="true" aria-labelledby="dcT" style="width:min(560px,100%)"><h3 id="dcT" style="color:var(--ink)">${T[0]}: ${esc(who)}</h3>
    <p class="small muted" style="margin:0">${esc(hold)}${t?' · credit of '+fmt.date(t.date_of_record)+', '+fmt.usd2(t.amount):''}</p><p style="margin:8px 0">${esc(T[1])}</p>
    <form class="stack" id="dcF">${kind==='give'||kind==='remove'?`<label>Date of the entry<input type="date" name="day" required value="${esc(day||'')}"></label>`:''}
      <label>Reason (kept in an admin note; the investor does not see it)<textarea name="reason" rows="3" required placeholder="e.g. Checked against Ledgerly, 2026-12-15"></textarea></label>
      <div class="toolbar" style="justify-content:flex-end"><button class="btn" type="button" id="dcCancel">Cancel</button><button class="btn primary" type="submit">${T[0]}</button></div></form></div>`;
  document.body.appendChild(ov);
  const f=ov.querySelector('#dcF'), close=()=>{ document.removeEventListener('keydown',keys); ov.remove(); };
  const keys=e=>{ if(e.key==='Escape'){ e.preventDefault(); close(); } };
  ov.querySelector('#dcCancel').onclick=close; ov.onclick=e=>{ if(e.target===ov) close(); }; document.addEventListener('keydown',keys);
  setTimeout(()=>f.querySelector('textarea')?.focus(),0);
  f.onsubmit=async e=>{ e.preventDefault(); const fd=new FormData(f), reason=String(fd.get('reason')||'').trim(), on=String(fd.get('day')||'');
    if(!reason){ toast('Type the reason.'); return; }
    if(!confirm(`${T[0]} for ${who}?`)) return;
    const row=(amt,note,mark)=>({position_id:h.b.position_id,activity:'Capital Balance Adjustment',classification:null,date_of_record:on,date_sent:on,units:0,amount:amt,note,discount_mark:mark});
    const what={yes:`Credit of ${fmt.date(t?.date_of_record)}, ${fmt.usd2(amount)}: marked as the Class D discount`,no:`Credit of ${fmt.date(t?.date_of_record)}, ${fmt.usd2(amount)}: marked as not the discount`,
      give:`Discount given: credit of ${fmt.usd2(amount)}, dated ${fmt.date(on)}`,remove:`Discount removed: entry of ${fmt.usd2(-amount)}, dated ${fmt.date(on)}, against the credit of ${fmt.date(t?.date_of_record)}`}[kind];
    const note=`Class D discount changed by ${S.user.full_name||S.user.email||'the team'}:\n${hold}\n${what}\nReason: ${reason}`;
    const b=f.querySelector('button[type=submit]'); b.disabled=true; let warn='';
    try{ if(kind==='give') await api.addTransactions([row(amount,'Class D discount (3%)','yes')]);
      else if(kind==='remove'){ await api.addTransactions([row(-amount,'Class D discount reversed','no')]);
        try{ await api.setDiscountMark(t.id,'no'); }catch(err){ warn=' The first credit could not be marked: '+(err.message||err); } }
      else await api.setDiscountMark(t.id,kind);
    }catch(err){ b.disabled=false; toast('Could not save: '+(err.message||err)); return; }
    close();
    try{ await api.addNote(u.id,note); }catch(err){ warn+=' The admin note could not be saved: '+(err.message||err); }
    toast('Saved.'+warn); done(); };
}

async function vAdminInvestor(v){
  const d=await adminData(); const u=d.P[S.param]; if(!u) return go('admin',{tab:'investors'});
  const [txnsRaw,notes,accessAll,opensAll,ccAllInv,hcList,ein]=await Promise.all([api.transactions(u.id),api.notes(u.id),api.entityAccess(),api.documentOpens(),api.capitalCalls(),api.holdingChanges(u.id),isStaff(u.role)?null:einMap()]);
  const einOn=einAny(ein,d.entities.filter(e=>e.investor_id===u.id).map(e=>e.id)), einShow=topNow();   /* the team sees the kind and the last 4 digits; a top owner may Show the whole number (logged) */
  const discReady=!LIVE||txnsRaw.some(x=>'discount_mark' in x), discCut=discReady&&discCanEdit(u)?await api.cutoverSet().catch(()=>null):null;   /* the panel waits for the database step of 2026-12-14 */
  const opens=opensAll.filter(o=>o.profile_id===u.id||o.viewed_as===u.id); const DOC=by(d.docs,'id');
  const ents=d.entities.filter(e=>e.investor_id===u.id); const shared=accessAll.filter(a=>a.profile_id===u.id).map(a=>({...a,entity:d.E[a.entity_id]})).filter(a=>a.entity);
  const ps=d.rows.filter(b=>b.investor_id===u.id||shared.some(a=>a.entity_id===b.entity_id)); const t=totals(ps);
  const POS=by(ps,'position_id'); const txns=markDiscounts(txnsRaw.map(x=>({...x,pos:POS[x.position_id]})).filter(x=>x.pos),x=>x.pos.class_name);
  const docs=visibleDocs(d.docs,u.id,new Set(ps.map(b=>b.investment_id)),new Set([...ents.map(e=>e.id),...shared.map(a=>a.entity_id)]),new Set(ents.map(e=>e.id)));
  const isBlocked=u.portal_status==='Blocked';
  const access=isBlocked?'<span class="pill warn">Blocked</span>':accessPill(u);
  const otherLps=[...d.lps,...(d.contacts||[])].filter(x=>x.id!==u.id&&x.email&&x.sponsor===u.sponsor);   /* an account is shared only inside one company (database rule) */
  /* item 4: this investor's open requests for a contact, and the team's own "Add a contact" */
  const ctOn=!!S.contacts&&!isStaff(u.role)&&!u.is_contact, mayCt=canEditRole(effRole())&&!S.viewAs, ctReqs=ctOn?(await api.contactRequests(u.id)).filter(r=>r.status==='open'&&r.investor_id===u.id):[];
  const ctPanel=ctOn&&ents.length?`<div class="panel" id="ctAdmin"><header><h2>Contacts${ctReqs.length?` <span class="pill warn">${ctReqs.length} to answer</span>`:''}</h2><span class="small muted">A contact reads one of this investor's accounts (an accountant, an adviser, a family member) and changes nothing. The accounts table above shows who has access; × ends it.</span></header>
    ${ctReqs.length?`<div class="tablewrap"><table><thead><tr><th>Asked by the investor</th><th>Contact</th><th>For account</th><th></th></tr></thead><tbody>${ctReqs.map(r=>contactReqRow(r,d,mayCt,false)).join('')}</tbody></table></div>`:''}
    ${mayCt?`<div class="body"><form class="stack" id="ctAddF"><div class="eyebrow">Add a contact</div>
      <div class="row"><label>Full name<input name="full_name" maxlength="120" required autocomplete="off"></label>${labelPick("the investor's")}</div>
      <div class="row"><label>Email (they sign in with it)<input name="email" type="email" maxlength="254" required autocomplete="off"></label><label>Phone (optional)<input name="phone" maxlength="40" autocomplete="off"></label></div>
      <label>Account they may read<select name="entity_id" required>${ents.map(e=>`<option value="${e.id}">${esc(e.name)}</option>`).join('')}</select></label>
      <div class="toolbar"><button class="btn primary" type="submit">Add contact</button></div>
      <p class="small muted" style="margin:0">The person gets their own login for this account only: holdings, activity and documents, tax documents included. No offerings, no bank forms, no forms to sign. They are not counted as an investor.</p></form></div>`:(ctReqs.length?'':'<div class="body small muted">No open requests.</div>')}</div>`:'';
  v.innerHTML=`<button class="back" data-tab-go="investors">← Investors</button>
  <div class="pagehead"><div><div class="eyebrow">${u.is_contact?'Contact (not an investor)':'Investor'}${isStaff(u.role)?' · team: '+(ROLE_LABEL[u.role]||u.role).toLowerCase():''}${isStaff(u.role)||viewSide()?'':' '+sidePill(u.sponsor)}</div><h1>${esc(u.full_name||u.email||'')}</h1><p>${esc(u.email||'no email on file')}${u.phone?' · '+esc(u.phone):''}${[u.address_line1,u.city,u.state].some(Boolean)?' · '+esc([u.address_line1,u.address_line2,u.city,[u.state,u.postal_code].filter(Boolean).join(' ')].filter(Boolean).join(', ')):''}</p></div>
    <div class="toolbar">${access}${isStaff(u.role)||!topNow()?'':`<label class="small muted" style="display:flex;gap:6px;align-items:center;flex-direction:row;margin:0">Company <select data-sponsor="${u.id}" aria-label="Company" title="The company this investor belongs to. Only a top owner can change it.">${sideOpts(u.sponsor)}</select></label>`}<button class="btn primary sm" data-viewas="${u.id}">View as</button><button class="btn sm" data-stmt="${u.id}">Statement</button><button class="btn sm" data-setemail="${u.id}">${u.email?'Change email':'Set email'}</button>${isTop(u)&&!isTop(S.user)?'':`<button class="btn sm" data-editdetails="${u.id}"${isStaff(u.role)?' data-owner':''} title="Name, phone and mailing address">Edit details</button>`}${u.email&&!isBlocked?`<button class="btn sm" data-sendlink="${u.id}">Send setup link</button>`:''}${isBlocked?`<button class="btn sm" data-unblock="${u.id}">Unblock</button>`:`<button class="btn sm danger" data-block="${u.id}">Block</button>`}${isStaff(u.role)?'':`<button class="btn sm danger" id="delInvestor" type="button" data-owner title="Remove this investor and everything under them">Delete investor…</button>`}</div></div>
  <div class="tiles">
    <div class="tile"><div class="eyebrow">Positions</div><div class="v">${ps.length}</div><div class="d">${ents.length} entit${ents.length===1?'y':'ies'}</div></div>
    <div class="tile"><div class="eyebrow">Contributed</div><div class="v">${fmt.usd(t.contributed)}</div><div class="d">${new Set(ps.map(b=>b.investment_id)).size} deals</div></div>
    <div class="tile"><div class="eyebrow">Distributed</div><div class="v">${fmt.usd(t.distributed)}</div><div class="d">${txns.filter(isDist).length} payments</div></div>
    <div class="tile"><div class="eyebrow">Trailing 12 months</div><div class="v">${fmt.usd(t.t12)}</div><div class="d">${fmt.pct(t.yield)} cash yield</div></div>
  </div>
  <div class="split">
    <div class="panel"><header><h2>Accounts</h2><span class="small muted">The entities this investor holds through. Documents sit under the investor (all accounts) or under one account.</span></header><div class="tablewrap"><table class="sortable"><thead><tr><th>Account</th><th>Type</th>${einOn?EIN_TH:''}<th class="r">Positions</th><th class="r">Documents</th><th>Also visible to</th><th></th></tr></thead><tbody>
      ${ents.map(e=>{const who=accessAll.filter(a=>a.entity_id===e.id).map(a=>({...(d.P[a.profile_id]||a.profile||{}),_label:a.label})).filter(w=>w.id); return `<tr><td><b>${esc(e.name)}</b></td><td>${esc(e.legal_type||'')}</td>${einOn?`<td style="white-space:nowrap">${einCell(e.id,ein,einShow)}</td>`:''}<td class="r num">${ps.filter(b=>b.entity_id===e.id).length}</td><td class="r num">${d.docs.filter(z=>!z.hidden&&z.entity_id===e.id).length}</td><td class="small" style="white-space:normal">${who.map(w=>`<a href="#" data-investor="${w.id}">${esc(w.full_name||w.email||'')}</a>${w._label?' <span class="muted">('+esc(w._label)+')</span>':''} <button class="btn sm danger" data-revoke="${e.id}|${w.id}" title="Remove access">×</button>`).join('<br>')||'<span class="muted">—</span>'}</td><td><div class="acts"><button class="btn sm" data-share="${e.id}">Share…</button></div></td></tr>`}).join('')||'<tr><td colspan="5" class="empty">No entities.</td></tr>'}
      ${shared.map(a=>`<tr><td><b>${esc(a.entity.name)}</b><div class="small muted">shared by ${esc(d.P[a.entity.investor_id]?.full_name||'')}</div></td><td>${esc(a.entity.legal_type||'')}</td>${einOn?'<td></td>':''}<td class="r num">${ps.filter(b=>b.entity_id===a.entity_id).length}</td><td class="r num">${d.docs.filter(z=>!z.hidden&&z.entity_id===a.entity_id).length}</td><td class="small">shared with this investor</td><td><div class="acts"><button class="btn sm danger" data-revoke="${a.entity_id}|${u.id}">Remove</button></div></td></tr>`).join('')}
    </tbody></table></div>
    <div class="body" id="sharePanel" hidden><form class="stack" id="shareF"><p class="small muted" style="margin:0" id="shareWho"></p><label>Give access to${pick('shareTo','profile_id',otherLps.map(x=>({v:x.id,l:investorLabel(x)+(x.is_contact?' (contact)':'')})))}</label>${S.contacts?labelPick("the investor's"):''}<div class="toolbar"><button class="btn primary" type="submit">Share entity</button><button class="btn" type="button" id="shareCancel">Cancel</button></div><p class="small muted" style="margin:0">That person then sees this entity's positions, activity and documents on their own login. They cannot see this investor's other entities.</p></form></div></div>
    <div class="panel"><header><h3>Admin notes</h3><span class="small muted">Side letters, special terms. Never shown to investors.</span></header><div class="body" style="display:grid;gap:10px">
      ${notes.map(n=>`<div class="update"><div class="small muted">${fmt.date(n.created_at)}${n.created_by&&d.P[n.created_by]?' · '+esc(d.P[n.created_by].full_name||''):''} <button class="btn sm danger" data-delnote="${n.id}" style="float:right">Delete</button></div><p style="white-space:pre-wrap">${esc(n.body)}</p></div>`).join('')||'<div class="muted small">No notes yet.</div>'}
      <form class="stack" id="noteF"><label>Add a note<textarea name="body" rows="3" required placeholder="e.g. Side letter 2024-03-12: 4% discount on Class B"></textarea></label><div><button class="btn primary sm" type="submit">Save note</button></div></form></div></div>
  </div>
  ${ctPanel}
  ${(()=>{ const its=ccAllInv.flatMap(c=>c.items.filter(i=>ps.some(b=>b.position_id===i.position_id)).map(i=>({...i,c}))); if(!its.length) return ''; const L={awaiting:'Awaiting response',opted_in:'Opted in — awaiting funds',partial:'Partially received',received:'Funds received',declined:'Declined'};
    return `<div class="panel"><header><h2>Capital calls</h2><button class="btn sm" data-tab-go="transactions" data-focus="calls">Tracker</button></header><div class="tablewrap"><table><thead><tr><th>Call</th><th>Deal</th><th class="r">Amount</th><th>Status</th><th>Responded</th><th>Received</th></tr></thead><tbody>${its.map(i=>`<tr><td>${esc(i.c.title)}</td><td>${esc(d.INV[i.c.investment_id]?.name||'')}</td><td class="r num">${fmt.usd2(i.amount_due)}</td><td><span class="pill ${i.status==='received'?'good':i.status==='opted_in'||i.status==='partial'?'warn':''}">${L[i.status]||esc(i.status)}</span>${(i.status==='opted_in'||i.status==='partial')&&i.c.due_date<todayISO()?' <span class="pill bad">Overdue</span>':''}</td><td>${i.responded_at?fmt.date(String(i.responded_at).slice(0,10)):'—'}</td><td>${i.received_on?fmt.date(i.received_on)+' · '+fmt.usd2(i.received_amount):'—'}</td></tr>`).join('')}</tbody></table></div></div>`; })()}
  <div class="panel"><header><h2>Positions</h2><button class="btn sm" id="csvPos">Download CSV</button></header><div class="tablewrap"><table class="sortable"><thead><tr><th>Deal</th><th>Entity</th><th>Class</th><th class="r">Units</th><th class="r">Contributed</th><th class="r">Distributed</th><th class="r">Own %</th><th></th></tr></thead><tbody>
    ${ps.map(b=>`<tr class="click" data-deal="${b.investment_id}"><td><b>${esc(b.investment?.name||'')}</b></td><td>${esc(b.entity_name||'')}${b.investor_id===u.id?'':' <span class="small muted">(shared)</span>'}</td><td class="small">${esc(b.class_name||'')}</td><td class="r num">${fmt.units(b.units)}</td><td class="r num">${fmt.usd(b.contributed)}</td><td class="r num">${fmt.usd(b.distributed)}</td><td class="r num">${fmt.pct(b.ownership_pct,2)}</td><td class="r">${b.investor_id===u.id&&hcMayEdit(u)?`<button class="btn sm" data-hcchange="${b.position_id}" type="button" title="${HC_TIP()}">Change</button>`:''}</td></tr>`).join('')||'<tr><td colspan="8" class="empty">No positions.</td></tr>'}
  </tbody></table></div></div>
  ${hcList.length||ps.some(b=>b.investor_id===u.id)?`<div class="panel" id="hcPanel"><header><h2>Changes to holdings (${hcList.length})</h2><span class="small muted">Made with <b>Change</b> on a holding, newest first. Undo puts a change back; a later change to the same entries is undone first.</span></header>${hcList.length?hcHistoryHtml(hcList,d):'<div class="empty">No changes yet.</div>'}</div>`:''}
  <div class="panel"><header><h2>Activity</h2><div class="toolbar"><span class="small muted">${txns.length} transactions</span><button class="btn sm" id="csvTx">Download CSV</button></div></header><div class="tablewrap tall"><table class="sortable"><thead><tr><th>Date of record</th><th class="hide-sm">Date sent</th><th>Deal</th><th>Entity</th><th>Class</th><th>Activity</th><th>Note</th><th class="r">Units</th><th class="r">Amount</th></tr></thead><tbody>
    ${txns.slice(0,500).map(x=>`<tr><td>${fmt.date(x.date_of_record)}</td><td class="hide-sm">${fmt.date(x.date_sent)}</td><td>${esc(x.pos.investment?.name||'')}</td><td>${esc(x.pos.entity_name||'')}</td><td class="small">${esc(x.pos.class_name||'')}</td><td>${actPill({...x,class_name:x.pos.class_name})}${x.disc3&&!x.discTag&&'external_label' in x?' <span class="muted small" title="Ledgerly has no 3% label on this credit. The amount is 3/97 of the money wired.">unconfirmed</span>':''}</td><td class="muted small" style="white-space:normal">${esc(x.note||'')}</td><td class="r num">${Number(x.units)?fmt.units(x.units):''}</td><td class="r num">${x.amount==null?'—':fmt.usd2(x.amount)}</td></tr>`).join('')||'<tr><td colspan="9" class="empty">No activity.</td></tr>'}
  </tbody></table></div></div>
  ${discReady?discountPanel(u,ps.filter(b=>b.investor_id===u.id),txns,discCut):''}
  <div class="split"><div class="panel"><header><h3>Documents (${docs.length})</h3><div class="toolbar">${(()=>{ const n=d.docs.filter(z=>z.hidden&&z.investor_id===u.id).length; return n?`<button class="btn sm" data-tab-go="documents" data-report="uploads" data-investor-sel="${u.id}"><span class="pill warn">${n}</span>&nbsp;need an account</button>`:''; })()}<button class="btn sm primary" data-upload-for="${u.id}">Upload for this investor</button></div></header>
    ${(()=>{ const openedN=z=>opens.filter(o=>o.document_id===z.id&&!o.viewed_as).length; const row=z=>`<tr><td style="white-space:normal"><a href="#" data-doc="${z.id}">${esc(z.title)}</a><div class="small muted">${esc(z.category)} · ${esc(d.INV[z.investment_id]?.name||'Firm-wide')} · ${fmt.date(z.published_on)} · ${openedN(z)?'opened '+openedN(z)+'×':'not opened'}</div></td></tr>`;
      const sec=(title,ds)=>`<div class="body" style="padding-top:8px"><div class="small" style="display:flex;justify-content:space-between"><b>${title}</b><span class="muted">${ds.length}</span></div>${ds.length?`<table><tbody>${ds.slice(0,20).map(row).join('')}</tbody></table>${ds.length>20?`<div class="small muted">Showing 20 of ${ds.length}; the rest under Admin → Documents.</div>`:''}`:'<div class="small muted">None.</div>'}</div>`;
      const allAcc=docs.filter(z=>z.investor_id===u.id); const dealWide=docs.filter(z=>!z.investor_id&&!z.entity_id);
      return sec('All accounts',allAcc)+ents.map(e=>sec(esc(e.name),docs.filter(z=>z.entity_id===e.id))).join('')+shared.map(a=>sec(esc(a.entity.name)+' <span class="muted">(shared)</span>',docs.filter(z=>z.entity_id===a.entity_id))).join('')+sec('Deal and firm documents (everyone)',dealWide); })()}</div>
  <div class="panel"><header><h3>Documents opened (${opens.filter(o=>!o.viewed_as).length})</h3><span class="small muted">${opens.filter(o=>o.viewed_as).length?opens.filter(o=>o.viewed_as).length+' by the team via View as, not counted':''}</span></header><div class="tablewrap tall"><table><tbody>${opens.filter(o=>!o.viewed_as).slice(0,50).map(o=>`<tr><td style="white-space:normal"><b>${esc(DOC[o.document_id]?.title||'(deleted document)')}</b><div class="small muted">${fmt.date(o.opened_at.slice(0,10))} ${new Date(o.opened_at).toLocaleTimeString('en-US',{hour:'numeric',minute:'2-digit'})}</div></td></tr>`).join('')||'<tr><td class="empty">This investor has not opened a document yet.</td></tr>'}</tbody></table></div></div></div>`;
  wireAdmin(v,d,[]); wirePicks(v);
  const reload=()=>go('investor',u.id);
  const F=(id,fn)=>{const f=v.querySelector(id); if(f) f.onsubmit=async e=>{e.preventDefault(); const b=f.querySelector('button[type=submit],button:not([type])'); if(b) b.disabled=true; try{ await fn(new FormData(f)); }catch(err){ toast('Error: '+(err.message||err)); } if(b&&b.isConnected) b.disabled=false; };};
  v.querySelectorAll('[data-setemail]').forEach(b=>b.onclick=()=>changeEmail(u,reload));
  v.querySelectorAll('[data-editdetails]').forEach(b=>b.onclick=()=>editDetails(u,reload));
  { const H=discountHoldings(ps.filter(b=>b.investor_id===u.id),txns), ofTx=id=>{ for(const h of H){ const t=h.credits.find(x=>x.id===id); if(t) return [h,t]; } return []; };
    v.querySelectorAll('#discPanel [data-dmark]').forEach(b=>b.onclick=()=>{ const [h,t]=ofTx(b.dataset.dtx); if(t) discountDialog(u,b.dataset.dmark,h,t,reload); });
    v.querySelectorAll('#discPanel [data-dremove]').forEach(b=>b.onclick=()=>{ const [h,t]=ofTx(b.dataset.dremove); if(t) discountDialog(u,'remove',h,t,reload); });
    v.querySelectorAll('#discPanel [data-dgive]').forEach(b=>b.onclick=()=>{ const h=H.find(x=>x.b.position_id===b.dataset.dgive); if(h) discountDialog(u,'give',h,null,reload); }); }
  v.querySelectorAll('[data-hcchange]').forEach(b=>b.onclick=e=>{ e.stopPropagation(); const h=ps.find(x=>x.position_id===b.dataset.hcchange); if(h) changeHolding(h,d,()=>{ S.cache={}; reload(); }); });
  v.querySelectorAll('[data-hcundo]').forEach(b=>b.onclick=()=>{ const c=hcList.find(x=>x.id===b.dataset.hcundo); if(c) undoChangeDialog(c,d,()=>{ S.cache={}; reload(); }); });
  v.querySelectorAll('[data-upload-for]').forEach(b=>b.onclick=()=>go('admin',{tab:'documents',report:'uploads',investor:b.dataset.uploadFor,focus:'upload'}));
  v.querySelectorAll('[data-sendlink]').forEach(b=>b.onclick=()=>{ if(confirm(`Email a setup link to ${u.email}? They choose a password and security questions when they open it; any password they had stops working.`)) api.sendLink(u.id).then(()=>toast('Setup link sent.')).catch(err=>toast('Error: '+err.message)); });
  v.querySelectorAll('[data-sponsor]').forEach(s=>s.onchange=async()=>{ const sp=s.value; const word=(u.full_name||u.email||'').trim();
    const ok=await confirmDanger({title:`Move ${word} to ${sp}?`,summary:[`New company: ${sp}`,`From then on only the ${sp} team sees and serves this investor, and the investor signs in on the ${sp} site.`],word,button:'Change company',warning:'Only a top owner can do this.'});
    if(!ok){ s.value=u.sponsor||''; return; } try{ await api.updateProfile(u.id,{sponsor:sp}); toast(`Company set to ${sp}.`); reload(); }catch(err){ s.value=u.sponsor||''; toast('Could not save: '+(err.message||err)); } });
  v.querySelectorAll('[data-block]').forEach(b=>b.onclick=()=>{ if(confirm(`Block ${u.full_name||u.email} from the portal?`)) api.setBlocked(u.id,true).then(()=>{toast('Blocked.'); reload();}).catch(err=>toast('Error: '+err.message)); });
  v.querySelectorAll('[data-unblock]').forEach(b=>b.onclick=()=>api.setBlocked(u.id,false).then(()=>{toast('Unblocked.'); reload();}));
  lockForm(v.querySelector('#noteF'),{confirm:'Save this admin note?'});
  const dl=v.querySelector('#delInvestor'); if(dl) dl.onclick=async()=>{ const word=(u.full_name||u.email||'').trim(); const own=ps.filter(b=>b.investor_id===u.id);
    const ok=await confirmDanger({title:`Delete ${word}?`,word,button:'Delete investor',note:u.auth_user_id?'Their login is deleted too; they can no longer sign in.':'',
      summary:[`${ents.length} entit${ents.length===1?'y':'ies'}`,`${own.length} position${own.length===1?'':'s'} in ${new Set(own.map(b=>b.investment_id)).size} deal${new Set(own.map(b=>b.investment_id)).size===1?'':'s'} (${fmt.usd(sum(own,b=>b.contributed))} contributed)`,`${sum(own,b=>b.n_txns)} ledger rows`,`${docs.filter(z=>z.investor_id===u.id||ents.some(e=>e.id===z.entity_id)).length} document${docs.filter(z=>z.investor_id===u.id||ents.some(e=>e.id===z.entity_id)).length===1?'':'s'} with their files`,`${notes.length} admin note${notes.length===1?'':'s'}, ${shared.length} shared-entity link${shared.length===1?'':'s'}`,u.auth_user_id?'Portal login: yes':'Portal login: none']});
    if(!ok) return; dl.disabled=true; try{ const r=await api.deleteInvestor(u.id); toast(`${word} deleted${r&&r.positions!=null?` (${r.positions} position${r.positions===1?'':'s'}, ${r.documents} file${r.documents===1?'':'s'}${r.login?', login removed':''})`:''}.`); go('admin',{tab:'investors'}); }catch(err){ dl.disabled=false; toast('Error: '+(err.message||err)); } };
  const sp=v.querySelector('#sharePanel'); let shareEntity=null;
  wireEin(v);
  v.querySelectorAll('[data-share]').forEach(b=>b.onclick=()=>{ shareEntity=d.E[b.dataset.share]; sp.hidden=false; v.querySelector('#shareWho').textContent=`Share "${shareEntity.name}" with another investor login:`; sp.scrollIntoView({behavior:'smooth'}); });
  v.querySelector('#shareCancel').onclick=()=>{ sp.hidden=true; };
  F('#shareF',async fd=>{ if(!fd.get('profile_id')) throw new Error('Choose someone'); const lab=S.contacts?(cleanContact({full_name:'x',email:'x@x.xx',label:labelFrom(fd)}).label):undefined; await api.grantAccess(shareEntity.id,fd.get('profile_id'),lab); toast('Shared.'); if(S.contacts) await tellOwner(shareEntity.id,fd.get('profile_id')); reload(); });
  wireContactReqs(v,ctReqs,d,reload);
  wireLabelPick(v);
  F('#ctAddF',async fd=>{ const a={entity_id:fd.get('entity_id'),full_name:fd.get('full_name'),email:fd.get('email'),phone:fd.get('phone'),label:labelFrom(fd)}, c=cleanContact(a);
    if(!confirm(`Add ${c.full_name} (${c.email}) as a contact of ${u.full_name||u.email}?\n\nThey will be able to sign in and read the account "${(d.E[a.entity_id]||{}).name||''}": holdings, activity and documents, tax documents included.`)) return;
    const r=await api.addContact(a); toast(r.new_person?'Contact added.':'Access given: this person was on the portal already.'); await tellOwner(a.entity_id,r.profile_id); await offerSetupLink(r,c.email); reload(); });
  v.querySelectorAll('[data-revoke]').forEach(b=>b.onclick=()=>{ const [eid,pid]=b.dataset.revoke.split('|'); if(confirm('Remove this person\'s access to the entity?')) api.revokeAccess(eid,pid).then(()=>{toast('Access removed.'); reload();}); });
  F('#noteF',async fd=>{ await api.addNote(u.id,fd.get('body').trim()); toast('Note saved.'); reload(); });
  v.querySelectorAll('[data-delnote]').forEach(b=>b.onclick=()=>{ if(confirm('Delete this note?')) api.deleteNote(b.dataset.delnote).then(reload); });
  v.querySelector('#csvPos').onclick=()=>downloadCSV(`positions-${(u.full_name||'investor').replace(/\W+/g,'_')}`,['Deal','Entity','Class','Units','Contributed','Distributed','Ownership %'],ps.map(b=>[b.investment?.name,b.entity_name,b.class_name,b.units,n2(b.contributed),n2(b.distributed),b.ownership_pct]));
  v.querySelector('#csvTx').onclick=()=>downloadCSV(`activity-${(u.full_name||'investor').replace(/\W+/g,'_')}`,['Date of record','Date sent','Deal','Entity','Class','Activity','Classification','Note','Units','Amount'],txns.map(x=>[x.date_of_record,x.date_sent||'',x.pos.investment?.name,x.pos.entity_name,x.pos.class_name,actName(x.activity),x.classification||'',x.note||'',x.units,n2(x.amount)]));
}

function wireAdmin(v,d,todo){
  v.querySelectorAll('[data-investor]').forEach(b=>b.onclick=e=>{ e.preventDefault(); go('investor',b.dataset.investor); });
  v.querySelectorAll('[data-go]').forEach(b=>b.onclick=()=>go(b.dataset.go));
  v.querySelectorAll('[data-deal]').forEach(b=>b.onclick=()=>{ S.param_q=''; S.param_cls='all'; S.param_add=null; go('deal',b.dataset.deal); });
  v.querySelectorAll('[data-tab-go]').forEach(b=>b.onclick=e=>{ e.preventDefault(); go('admin',{tab:b.dataset.tabGo,report:b.dataset.report||undefined,inv:b.dataset.invSel||undefined,investor:b.dataset.investorSel||undefined,rcat:b.dataset.rcat||undefined,focus:b.dataset.focus||undefined}); });
  v.querySelectorAll('[data-viewas]').forEach(b=>b.onclick=()=>{ S.viewAs=d.P[b.dataset.viewas]; go('dashboard'); });
  v.querySelectorAll('[data-stmt]').forEach(b=>b.onclick=()=>go('admin',{tab:'statements',who:b.dataset.stmt}));
  v.querySelectorAll('[data-todo]').forEach(a=>a.onclick=e=>{ e.preventDefault(); const [,view,param]=todo[+a.dataset.todo]; if(view[0]==='#'){ document.querySelector(view)?.scrollIntoView({behavior:'smooth',block:'start'}); return; } go(view,param); });   /* '#…': a panel on this page */
  wire(v,{docs:d.docs});
}

/* ---------- Forms to sign (wave D, 2026-12-10): Documents › Forms ----------
   Send a form to one company's investors (all of them, the holders of a deal or of a class, or chosen ones), then follow each
   recipient: remind, mark returned, file a signed copy, close. The database makes the request and its recipients and keeps every
   rule (create_form_request and the rest); the sign-in function sends the emails, 25 a call. In the demo the emails are counted. */
function formTally(xs){ const c={n:xs.length,not_yet:0,opened:0,returned:0,marked_returned:0,emailed:0}; for(const x of xs){ c[x.status]=(c[x.status]||0)+1; if(x.emailed_at) c.emailed++; } return c; }
const formWho=(q,INV,CLS)=>q.audience==='all'?'All investors':q.audience==='deal'?'Holders of '+(INV[q.investment_id]?.name||'a deal'):q.audience==='class'?`Holders of ${INV[q.investment_id]?.name||'a deal'} · ${CLS[q.share_class_id]?.name||'a class'}`:'Chosen investors'+(INV[q.investment_id]?' · '+INV[q.investment_id].name:'');
const slotPill=x=>`<span class="pill ${x.status==='returned'||x.status==='marked_returned'?'good':x.status==='opened'?'acc':''}" data-slot-pill>${esc(SLOT_LABEL[x.status]||x.status)}</span>`;
const fmtWhen=t=>t?fmt.date(String(t).slice(0,10)):'—';
const mailNote=r=>`${r.sent} email${r.sent===1?'':'s'} sent${r.failed?`, ${r.failed} could not be delivered${r.reason?' ('+r.reason+')':''}`:''}${LIVE?'':' (demo: counted, not sent)'}`;
const mailable=p=>!!p&&!!p.auth_user_id&&!!p.email&&p.portal_status!=='Blocked';   /* the sign-in function emails only these (form_mailing, doc_mailing) */
async function openBlankForm(q,slot){   /* the blank form of a request; the investor's first opening counts as "opened" */
  if(!LIVE){ toast('Demo: in live mode this opens the blank form (PDF).'); }
  else { const w=window.open('','_blank'); if(w){ try{ w.opener=null; }catch(_){} } try{ const url=await api.formBlankUrl(q.blank_path); if(w) w.location.replace(url); else location.href=url; }catch(err){ if(w) w.close(); toast('The form could not be opened right now. Please try again, or email '+IR_EMAIL+'.'); return false; } }
  if(slot&&!S.viewAs&&slot.status==='not_yet'){ try{ await api.formOpen(slot.id); return true; }catch(err){ console.warn('opening not recorded',err.message||err); } }
  return false; }
async function adminForms(v,c){ const {P,byId,INV,classes,lpsW,F,confirmDo,invOpts,both}=c; const CLS=by(classes,'id');
  const [forms,slots,docs]=await Promise.all([api.formRequests(),api.formSlots(),api.documents()]); const DOC=by(docs,'id');
  const may=canEditRole(effRole())&&!S.viewAs;   /* owners and admins send and follow forms; view-only reads them. The database has the last word */
  const per=new Map(); for(const x of slots){ if(!per.has(x.request_id)) per.set(x.request_id,[]); per.get(x.request_id).push(x); }
  const goF=o=>go('admin',{tab:'documents',report:'forms',...o});
  const fail=(err,what)=>{ console.error(err); toast((what?what+': ':'')+(err.message||err)); };
  const q=P.form?forms.find(f=>f.id===P.form):null;
  if(q){   /* ---- one form: its recipients ---- */
    const xs=(per.get(q.id)||[]).map(x=>({...x,p:byId[x.investor_id]||null})).sort((a,b)=>String(a.p?.full_name||'').localeCompare(String(b.p?.full_name||''))||String(a.id).localeCompare(String(b.id)));
    const t=formTally(xs), open=!q.closed_at, done=x=>x.status==='returned'||x.status==='marked_returned', recent=x=>!!x.last_reminded_at&&Date.parse(x.last_reminded_at)>Date.now()-86400e3;
    const notMailed=xs.filter(x=>!x.emailed_at&&mailable(x.p)).length, due=xs.filter(x=>!done(x)&&mailable(x.p)&&!recent(x)).length, canMail=!!(q.blank_path||q.docusign_url);
    const body=`<button class="back" data-tab-go="documents" data-report="forms">← Forms</button>
    <div class="panel" id="formHead" data-form-id="${q.id}"><header><h2>${esc(q.title)}</h2><div class="toolbar">${q.closed_at?`<span class="pill" data-form-state>Closed ${fmtWhen(q.closed_at)}</span>`:'<span class="pill good" data-form-state>Open</span>'}${both?sidePill(q.sponsor):''}</div></header>
      <div class="body"><dl class="kv" style="grid-template-columns:auto 1fr">
        <dt>Kind</dt><dd style="text-align:left">${esc(FORM_KIND[q.kind]||q.kind)}</dd>
        <dt>Sent to</dt><dd style="text-align:left">${esc(formWho(q,INV,CLS))}</dd>
        <dt>Due</dt><dd style="text-align:left">${q.due_on?fmt.date(q.due_on):'No set date'}</dd>
        <dt>Made</dt><dd style="text-align:left">${fmtWhen(q.created_at)}${byId[q.created_by]?' by '+esc(byId[q.created_by].full_name||byId[q.created_by].email||''):''}</dd>
        <dt>How they sign</dt><dd style="text-align:left">${[q.blank_path?`<a href="#" data-fblank="${q.id}">Blank form (PDF)</a>`:'',q.docusign_url?`<a href="${esc(q.docusign_url)}" target="_blank" rel="noopener noreferrer">DocuSign link</a>`:''].filter(Boolean).join(' · ')||'<span class="pill warn" data-no-blank>No blank form or DocuSign link yet: nothing can be emailed</span>'}</dd>
      </dl>${q.message?`<p class="small" style="white-space:pre-wrap;margin:10px 0 0">${esc(q.message)}</p>`:''}</div>
      ${may&&open?`<div class="body" style="border-top:1px solid var(--line)"><div class="toolbar">
        <button class="btn sm primary" type="button" data-fsend="${q.id}" ${notMailed&&canMail?'':'disabled'}>Email the form${notMailed?` (${notMailed} not emailed yet)`:''}</button>
        <button class="btn sm" type="button" data-fremind="${q.id}" ${due&&canMail?'':'disabled'}>Remind everyone who has not returned it (${due})</button>
        ${q.blank_path?'':`<label class="btn sm" style="cursor:pointer">Upload the blank form (PDF)<input type="file" accept="application/pdf,.pdf" data-fblankup="${q.id}" hidden></label>`}
        <button class="btn sm danger" type="button" data-fclose="${q.id}">Close the form</button>
        <span class="small muted" id="fMsg" role="status"></span></div>
        <p class="small muted" style="margin:8px 0 0">Emails go only to investors with a login. Each person gets at most one reminder a day. Closing stops uploads and emails; nothing is deleted.</p></div>`:''}
    </div>
    <div class="panel"><header><h2>Recipients (${t.n})</h2><div class="toolbar"><span class="small muted">${t.returned+t.marked_returned} returned · ${t.opened} opened · ${t.not_yet} not yet</span><button class="btn sm" id="csvForm" type="button">Download CSV</button></div></header>
      <div class="tablewrap tall"><table class="sortable" id="fTbl"><thead><tr><th>Investor</th><th>Status</th><th>Emailed</th><th>Reminders</th><th>Returned</th><th></th></tr></thead><tbody>
      ${xs.map(x=>{ const p=x.p||{}, d=x.document_id?DOC[x.document_id]:null;
        return `<tr data-slot="${x.id}"><td><a href="#" data-investor="${x.investor_id}"><b>${esc(p.full_name||p.email||'Investor')}</b></a><div class="small muted">${mailable(p)?esc(p.email):p.portal_status==='Blocked'?'blocked':'no login'}</div></td>
          <td>${slotPill(x)}${x.status==='opened'?`<div class="small muted">${fmtWhen(x.opened_at)}</div>`:''}</td>
          <td>${x.emailed_at?fmtWhen(x.emailed_at):'<span class="muted">—</span>'}</td>
          <td>${x.reminders?`${x.reminders} · last ${fmtWhen(x.last_reminded_at)}`:'<span class="muted">0</span>'}</td>
          <td>${x.status==='returned'?fmtWhen(x.returned_at)+(d?` · <a href="#" data-doc="${d.id}">signed copy</a>`:''):x.status==='marked_returned'?fmtWhen(x.marked_at)+(x.mark_note?`<div class="small muted">${esc(x.mark_note)}</div>`:''):'<span class="muted">—</span>'}</td>
          <td><div class="acts">${may&&!done(x)?`${open&&mailable(p)&&canMail?`<button class="btn sm" type="button" data-fremind1="${x.id}" ${recent(x)?'disabled title="Reminded in the last day"':''}>Remind</button>`:''}<button class="btn sm" type="button" data-fmark="${x.id}">Mark returned</button><label class="btn sm" style="cursor:pointer">Upload signed copy<input type="file" accept="application/pdf,.pdf" data-fsigned="${x.id}" hidden></label>`:''}</div></td></tr>`; }).join('')||'<tr><td colspan="6" class="empty">No recipients.</td></tr>'}
      </tbody></table></div></div>`;
    const after=()=>{
      wire(v,{docs});
      v.querySelectorAll('[data-investor]').forEach(b=>b.onclick=e=>{ e.preventDefault(); go('investor',b.dataset.investor); });
      const msg=v.querySelector('#fMsg'), say=t=>{ if(msg) msg.textContent=t; };
      v.querySelectorAll('[data-fblank]').forEach(a=>a.onclick=e=>{ e.preventDefault(); openBlankForm(q,null); });
      const run=async(b,fn)=>{ if(b.disabled) return; b.disabled=true; try{ await fn(); }catch(err){ fail(err); b.disabled=false; } };
      v.querySelectorAll('[data-fsend]').forEach(b=>b.onclick=()=>run(b,async()=>{ if(!confirm(`Email "${q.title}" to the ${notMailed} recipient${notMailed===1?'':'s'} with a login who have not had it yet?`)){ b.disabled=false; return; }
        say('Sending…'); const r=await api.sendForm(q.id,(n,f)=>say(`Sending… ${n} sent${f?', '+f+' not delivered':''}`)); toast('Form emailed: '+mailNote(r)+'.'); goF({form:q.id}); }));
      v.querySelectorAll('[data-fremind]').forEach(b=>b.onclick=()=>run(b,async()=>{ if(!confirm(`Send a reminder about "${q.title}" to the ${due} recipient${due===1?'':'s'} who have not returned it?`)){ b.disabled=false; return; }
        say('Sending reminders…'); const r=await api.formReminder(q.id,null,(n,f)=>say(`Sending… ${n} sent${f?', '+f+' not delivered':''}`)); toast('Reminders: '+mailNote(r)+'.'); goF({form:q.id}); }));
      v.querySelectorAll('[data-fremind1]').forEach(b=>b.onclick=()=>run(b,async()=>{ const x=xs.find(y=>y.id===b.dataset.fremind1); const r=await api.formReminder(q.id,x.id);
        toast(r.sent?`Reminder sent to ${x.p?.full_name||'the investor'}${LIVE?'':' (demo: counted, not sent)'}.`:'No reminder was sent: one went out in the last day, or the form was returned.'); goF({form:q.id}); }));
      v.querySelectorAll('[data-fmark]').forEach(b=>b.onclick=()=>{ const x=xs.find(y=>y.id===b.dataset.fmark); const note=prompt(`Mark "${q.title}" as returned by ${x.p?.full_name||'this investor'} (for example by post or through DocuSign)?\n\nA note, if you want one (500 characters at most):`,''); if(note==null) return;
        run(b,async()=>{ await api.formMarkReturned(x.id,note.trim()||null); toast('Marked returned.'); goF({form:q.id}); }); });
      v.querySelectorAll('[data-fsigned]').forEach(inp=>inp.onchange=async()=>{ const x=xs.find(y=>y.id===inp.dataset.fsigned), file=inp.files[0]; inp.value=''; if(!file) return;
        try{ pdfCheck(file); if(!confirm(`File "${file.name}" as the signed copy from ${x.p?.full_name||'this investor'}? It becomes their document (${q.kind==='ppm_subscription'?'Subscription':q.kind==='bank_form'?'Bank Form':'Other'}).`)) return;
          await api.formFileSigned(x.id,file,{kind:q.kind,investor_id:x.investor_id}); toast('Signed copy filed.'); goF({form:q.id}); }catch(err){ fail(err,'Not filed'); } });
      v.querySelectorAll('[data-fblankup]').forEach(inp=>inp.onchange=async()=>{ const file=inp.files[0]; inp.value=''; if(!file) return; try{ pdfCheck(file); await api.setFormBlank(q.id,file); toast('Blank form uploaded. You can email the form now.'); goF({form:q.id}); }catch(err){ fail(err,'Not uploaded'); } });
      v.querySelectorAll('[data-fclose]').forEach(b=>b.onclick=()=>confirmDo(`Close "${q.title}"?\n\nInvestors can no longer upload a signed copy and no more emails go out. Nothing is deleted.`,async()=>{ await api.formClose(q.id); toast('Form closed.'); goF({form:q.id}); },b));
      v.querySelector('#csvForm').onclick=()=>downloadCSV(`form-${q.title.replace(/[^\w]+/g,'-').slice(0,40)}`,['Investor','Email','Status','Opened','Emailed','Reminders','Returned','Marked returned','Note'],xs.map(x=>[x.p?.full_name||'',x.p?.email||'',SLOT_LABEL[x.status]||x.status,x.opened_at||'',x.emailed_at||'',x.reminders||0,x.returned_at||'',x.marked_at||'',x.mark_note||'']));
    };
    return {body,after}; }
  /* ---- the list of forms, and Send a form ---- */
  const rows=forms.map(f=>({f,t:formTally(per.get(f.id)||[])}));
  const send=may?`<div class="panel" id="fSendPanel" ${P.focus==='send'||!forms.length?'':'hidden'}><header><h2>Send a form</h2><span class="small muted">Investors sign it and upload the signed copy, or sign with DocuSign</span></header><div class="body"><form class="stack" id="formF">
    <div class="row"><label>Title<input name="title" required maxlength="200" placeholder="Willow Creek — subscription agreement"></label><label>Kind<select name="kind" id="fKind">${FORM_KINDS.map(([k,l])=>`<option value="${k}">${esc(l)}</option>`).join('')}</select></label></div>
    <label>Message to investors (optional)<textarea name="message" rows="3" maxlength="4000" placeholder="What to sign, and anything they should know"></textarea></label>
    <div class="row"><label>Due date (optional; shown, not enforced)<input type="date" name="due" min="${todayISO()}"></label>${both?`<label>Company<select name="sponsor" id="fSide">${SIDES.map(k=>`<option value="${k}" ${k===SIDE?'selected':''}>${k}</option>`).join('')}</select></label>`:''}</div>
    <div class="row"><label>Blank form (PDF, 10 MB at most)<input type="file" name="blank" accept="application/pdf,.pdf"></label><label>Or a DocuSign link<input name="docusign" id="fDocu" placeholder="https://…" autocomplete="off"></label></div>
    <div class="note" id="fBankNote" hidden>A bank form comes back as a file, never through DocuSign: each investor uploads the signed copy, and it is kept in the private bank-forms storage, read only by that investor and your company's owners and admins.</div>
    <div class="row"><label>Who gets it<select name="aud" id="fAud"><option value="all">All investors</option><option value="deal">The holders of a deal</option><option value="class">The holders of a class</option><option value="chosen">Chosen investors</option></select></label>
      <label><span id="fDealLbl">Deal it is about (optional)</span><select name="deal" id="fDeal"><option value="">— none —</option>${invOpts('')}</select></label>
      <label id="fClsW" hidden>Class<select name="cls" id="fCls"><option value="">— choose the deal first —</option></select></label></div>
    <div id="fChosenW" hidden><input type="search" id="fChosenQ" placeholder="Type to filter the investors" aria-label="Filter the investors"><div class="small muted" style="margin:4px 0"><span id="fChosenN">0</span> chosen</div><div class="tablewrap" style="max-height:260px"><table><tbody id="fChosen"></tbody></table></div></div>
    <div class="toolbar"><button class="btn" type="button" id="fPrev">Preview</button><button class="btn primary" type="submit">Send</button><button class="btn" type="button" id="fSendX">Cancel</button><span class="small muted" id="fSendMsg" role="status"></span></div>
  </form></div></div>`:'';
  const body=`${send}<div class="panel"><header><h2>Forms (${forms.length})</h2><div class="toolbar">${may?'<button class="btn sm primary" id="fSendOpen" type="button">Send a form</button>':''}</div></header>
    <div class="tablewrap tall"><table class="sortable" id="formsTbl"><thead><tr><th>Form</th>${both?'<th>Company</th>':''}<th>Due</th><th class="r">Recipients</th><th class="r">Not yet</th><th class="r">Opened</th><th class="r">Returned</th><th>Status</th><th></th></tr></thead><tbody>
    ${rows.map(({f,t})=>`<tr class="click" data-form="${f.id}"><td><b>${esc(f.title)}</b><div class="small muted">${esc(FORM_KIND[f.kind]||f.kind)} · ${esc(formWho(f,INV,CLS))} · ${fmtWhen(f.created_at)}</div></td>${both?`<td>${sidePill(f.sponsor)}</td>`:''}<td>${f.due_on?fmt.date(f.due_on):'<span class="muted">—</span>'}</td><td class="r num">${t.n}</td><td class="r num">${t.not_yet}</td><td class="r num">${t.opened}</td><td class="r num">${t.returned+t.marked_returned}</td><td>${f.closed_at?'<span class="pill">Closed</span>':'<span class="pill good">Open</span>'}</td><td><button class="btn sm" type="button">Open</button></td></tr>`).join('')||`<tr><td colspan="${both?9:8}" class="empty">No forms sent yet.</td></tr>`}
    </tbody></table></div></div>`;
  const after=()=>{
    wire(v,{docs});
    v.querySelectorAll('tr[data-form]').forEach(r=>r.onclick=()=>goF({form:r.dataset.form}));
    if(!may) return;
    const fm=v.querySelector('#formF'), panel=v.querySelector('#fSendPanel'), msg=v.querySelector('#fSendMsg'), say=t=>{ msg.textContent=t; };
    v.querySelector('#fSendOpen').onclick=()=>{ panel.hidden=false; panel.scrollIntoView({block:'start',behavior:'smooth'}); fm.querySelector('[name=title]').focus(); };
    v.querySelector('#fSendX').onclick=()=>{ fm.reset(); sync(); say(''); panel.hidden=true; };
    if(P.focus==='send') setTimeout(()=>panel.scrollIntoView({block:'start',behavior:'smooth'}),50);
    const aud=fm.querySelector('#fAud'), deal=fm.querySelector('#fDeal'), cls=fm.querySelector('#fCls'), kind=fm.querySelector('#fKind'), docu=fm.querySelector('#fDocu'), side=fm.querySelector('#fSide');
    const chosen=new Set(); const company=()=>both?side.value:viewSide();
    const drawChosen=()=>{ const qq=norm(fm.querySelector('#fChosenQ').value); const list=lpsW.filter(u=>u.role==='investor'&&u.sponsor===company()&&u.portal_status!=='Blocked').sort((a,b)=>String(a.full_name||'').localeCompare(String(b.full_name||'')));
      for(const id of [...chosen]) if(!list.some(u=>u.id===id)) chosen.delete(id);
      fm.querySelector('#fChosen').innerHTML=list.filter(u=>!qq||norm(investorLabel(u)).includes(qq)).slice(0,400).map(u=>`<tr><td><label style="display:flex;gap:8px;align-items:center;flex-direction:row;margin:0"><input type="checkbox" data-fpick="${u.id}" style="width:auto" ${chosen.has(u.id)?'checked':''}> ${esc(u.full_name||u.email||'')}</label></td><td class="small muted">${mailable(u)?esc(u.email):'no login'}</td></tr>`).join('')||'<tr><td class="empty">No investor matches.</td></tr>';
      fm.querySelector('#fChosenN').textContent=chosen.size;
      fm.querySelectorAll('[data-fpick]').forEach(cb=>cb.onchange=()=>{ if(cb.checked) chosen.add(cb.dataset.fpick); else chosen.delete(cb.dataset.fpick); fm.querySelector('#fChosenN').textContent=chosen.size; }); };
    const sync=()=>{ const a=aud.value; fm.querySelector('#fClsW').hidden=a!=='class'; fm.querySelector('#fChosenW').hidden=a!=='chosen';
      fm.querySelector('#fDealLbl').textContent=a==='deal'||a==='class'?'Deal':'Deal it is about (optional)';
      cls.innerHTML=deal.value?classes.filter(k=>k.investment_id===deal.value).map(k=>`<option value="${k.id}">${esc(k.name)}</option>`).join('')||'<option value="">This deal has no classes</option>':'<option value="">— choose the deal first —</option>';
      const bank=kind.value==='bank_form'; docu.disabled=bank; if(bank) docu.value=''; fm.querySelector('#fBankNote').hidden=!bank;
      if(a==='chosen') drawChosen(); };
    aud.onchange=sync; deal.onchange=sync; kind.onchange=sync; if(side) side.onchange=()=>{ chosen.clear(); sync(); }; fm.querySelector('#fChosenQ').oninput=drawChosen; sync();
    const read=()=>{ const fd=new FormData(fm), a=aud.value, title=String(fd.get('title')||'').trim(), message=String(fd.get('message')||'');
      if(title.length>200) throw new Error('Please keep the title to 200 characters.'); if(message.length>4000) throw new Error('Please keep the message under 4,000 characters.');
      const audience={kind:a}; if(a==='deal'||a==='class'){ if(!deal.value) throw new Error('Choose the deal.'); audience.investment_id=deal.value; } else if(deal.value) audience.investment_id=deal.value;
      if(a==='class'){ if(!cls.value) throw new Error('Choose the class.'); audience.share_class_id=cls.value; delete audience.investment_id; }
      if(a==='chosen') audience.investors=[...chosen];
      return {title,kind:kind.value,message:message.trim()||null,due:fd.get('due')||null,docusign:String(fd.get('docusign')||'').trim()||null,audience,sponsor:topNow()?company():null}; };
    const words=r=>`${r.recipients} investor${r.recipients===1?'':'s'} of ${r.company}: ${r.with_login} with a login get an email${r.recipients-r.with_login?`; ${r.recipients-r.with_login} without a login are listed as "no login"`:''}`;
    v.querySelector('#fPrev').onclick=async()=>{ try{ const a=read(); say('Counting…'); const r=await api.formPreview(a.audience,a.sponsor); say('Goes to '+words({...r,with_login:r.with_login})+'.'); }catch(err){ say(''); fail(err); } };
    F('#formF',async fd=>{ const a=read(), file=fd.get('blank'), hasFile=!!(file&&file.size);
      if(!hasFile&&!a.docusign) throw new Error('Add the blank form (PDF) or a DocuSign link.'); if(hasFile) pdfCheck(file);
      const pre=await api.previewForm(a);   /* the database's own dry run: every refusal now, nothing kept */
      if(!confirm(`Send "${a.title}" to ${words(pre)}?\n\nThe form is made now; the emails go out right after.`)) return;
      say('Making the form…'); const r=await api.createForm(a);
      if(hasFile){ try{ say('Uploading the blank form…'); await api.setFormBlank(r.request_id,file); }catch(err){ toast('The form was made, but the blank form was not uploaded: '+(err.message||err)+' Open the form to upload it again. Nothing was emailed.'); goF({form:r.request_id}); return; } }
      try{ say('Sending…'); const m=await api.sendForm(r.request_id,(n,f)=>say(`Sending… ${n} sent${f?', '+f+' not delivered':''}`)); toast('Form sent: '+mailNote(m)+'.'); }
      catch(err){ toast('The form was made, but the emails were not all sent: '+(err.message||err)+' Open the form to send them again.'); }
      goF({form:r.request_id}); });
  };
  return {body,after}; }

/* ---------- Wave D for investors (2026-12-10): forms to sign, and "Request a change" ---------- */
/* the investor's slots of the forms still open, with their form; returned ones last */
async function myForms(){ if(!S.waveD) return []; const u=me(); const [slots,forms]=await Promise.all([api.formSlots(u.id),api.formRequests()]); const F=by(forms,'id');
  const done=x=>x.status==='returned'||x.status==='marked_returned';
  return slots.filter(x=>x.investor_id===u.id&&F[x.request_id]&&!F[x.request_id].closed_at).map(x=>({...x,form:F[x.request_id]}))
    .sort((a,b)=>(done(a)?1:0)-(done(b)?1:0)||String(a.form.due_on||'9999').localeCompare(String(b.form.due_on||'9999'))||String(b.form.created_at).localeCompare(String(a.form.created_at))); }
function formsPanel(items,docs,INV){ if(!items.length) return ''; const open=items.filter(x=>x.status==='not_yet'||x.status==='opened');
  return `<div class="panel" id="formsPanel"><header><h2>${open.length?'Action needed':'Forms'}</h2><span class="small muted">${open.length?`${open.length} form${open.length===1?'':'s'} to sign and return`:'Every form is returned. Thank you.'}</span></header><div class="body flist">
  ${items.map(x=>{ const q=x.form, d=x.document_id?(docs||[]).find(z=>z.id===x.document_id):null;
    const how=open.includes(x)?`<div class="toolbar" style="margin-top:8px">${q.blank_path?`<button class="btn sm" type="button" data-fdl="${x.id}">1. Download the form</button><label class="btn sm primary" style="cursor:pointer" ${S.viewAs?'title="Only the investor can upload"':''}>2. Upload the signed copy (PDF)<input type="file" accept="application/pdf,.pdf" data-fup="${x.id}" hidden ${S.viewAs?'disabled':''}></label>`:''}${q.docusign_url?`<a class="btn sm primary" href="${esc(q.docusign_url)}" target="_blank" rel="noopener noreferrer" data-fdocu="${x.id}">Sign with DocuSign</a>`:''}${!q.blank_path&&!q.docusign_url?'<span class="small muted">Investor relations will add the form shortly.</span>':''}<span class="small muted" data-fstate="${x.id}">${x.status==='opened'?'Opened':'Not opened yet'}</span></div>`
      :`<div class="small" style="margin-top:6px"><span class="pill good">${x.status==='returned'?'Returned':'Received'}</span> ${fmtWhen(x.status==='returned'?x.returned_at:x.marked_at)}${d?` · <a href="#" data-doc="${d.id}">Your signed copy</a>`:''}</div>`;
    return `<div class="fitem" data-fslot="${x.id}"><div class="small muted">${esc(FORM_KIND[q.kind]||'')}${INV&&INV[q.investment_id]?' · '+esc(INV[q.investment_id].name):''} · ${q.due_on?'due '+fmt.date(q.due_on):'no set due date'}</div><b>${esc(q.title)}</b>${q.message?`<p class="small" style="white-space:pre-wrap;margin:4px 0">${esc(q.message)}</p>`:''}${how}</div>`; }).join('')}
  </div></div>`; }
function wireForms(v,items){
  const opened=x=>{ x.status='opened'; const s=v.querySelector(`[data-fstate="${x.id}"]`); if(s) s.textContent='Opened'; };
  v.querySelectorAll('[data-fdl]').forEach(b=>b.onclick=async()=>{ const x=items.find(y=>y.id===b.dataset.fdl); if(await openBlankForm(x.form,x)) opened(x); });
  v.querySelectorAll('[data-fdocu]').forEach(a=>a.onclick=()=>{ const x=items.find(y=>y.id===a.dataset.fdocu); if(!S.viewAs&&x.status==='not_yet') api.formOpen(x.id).then(()=>opened(x)).catch(e=>console.warn('opening not recorded',e.message||e)); });   /* the link itself opens DocuSign */
  v.querySelectorAll('[data-fup]').forEach(inp=>inp.onchange=async()=>{ const x=items.find(y=>y.id===inp.dataset.fup), file=inp.files[0]; inp.value=''; if(!file) return;
    try{ pdfCheck(file); if(!confirm(`Upload "${file.name}" as your signed copy of "${x.form.title}"?`)) return; await api.formFileSigned(x.id,file,{kind:x.form.kind,investor_id:x.investor_id}); toast('Thank you. Your signed copy is filed under Documents.'); render(); }
    catch(err){ toast('Not uploaded: '+(err.message||err)); } }); }
/* "Request a change": kept in the portal, then emailed to the investor's company's investor relations (the sign-in function) */
async function changeRequestPanel(){ const u=me(); if(!S.waveD||!u||isStaff(u.role)||u.is_contact) return ''; const mine=(await api.changeRequests(u.id)).filter(c=>c.investor_id===u.id).slice(0,5);
  return `<div class="panel" id="crPanel"><header><h3>Request a change</h3></header><div class="body"><p class="small muted" style="margin:0 0 8px;max-width:70ch">A new account or a new name on one, new bank instructions, tax details: write what should change. It goes to investor relations, who will follow up. Please do not write bank account numbers here: for new bank instructions investor relations sends you a bank form.</p>
    <form class="stack" id="crF"><label>What should change<textarea name="text" rows="4" maxlength="4000" required></textarea></label><div class="toolbar"><button class="btn primary" type="submit" ${S.viewAs?'disabled title="Only the investor can send a request"':''}>Send to investor relations</button></div></form>
    ${mine.length?`<div style="margin-top:12px"><div class="eyebrow">Your recent requests</div><div class="tablewrap"><table><tbody>${mine.map(c=>`<tr data-creq="${c.id}"><td class="small" style="white-space:nowrap">${fmtWhen(c.created_at)}</td><td class="small" style="white-space:pre-wrap">${esc(c.body.length>300?c.body.slice(0,300)+'…':c.body)}</td><td>${c.status==='done'?'<span class="pill good">Done</span>':'<span class="pill">Open</span>'}</td></tr>`).join('')}</tbody></table></div></div>`:''}
  </div></div>`; }
/* ---- Contacts, the investor's side (item 4, 2026-12-14): who else reads my accounts; ask for a new contact (the team approves);
   end a contact's access (at once: taking access away needs no approval). Not for a contact, not for the team. ---- */
async function contactsPanel(){ const u=me(); if(!S.contacts||!u||isStaff(u.role)||u.is_contact) return '';
  const own=(await api.entities(u.id)).filter(e=>e.investor_id===u.id); if(!own.length) return '';
  const [people,reqs]=await Promise.all([api.myContacts(u.id),api.contactRequests(u.id)]); const EN=by(own,'id'), mine=reqs.filter(r=>r.investor_id===u.id);
  const open=mine.filter(r=>r.status==='open'), declined=mine.filter(r=>r.status==='declined').slice(0,3), has=people.filter(a=>EN[a.entity_id]), off=S.viewAs?' disabled title="Only the investor can do this"':'';
  const row=(who,label,acct,state,act)=>`<tr><td style="white-space:normal"><b>${esc(who.full_name||'')}</b><div class="small muted">${esc(who.email||'')}</div></td><td>${esc(label||'')}</td><td style="white-space:normal">${esc(acct||'')}</td><td style="white-space:normal">${state}</td><td class="r">${act}</td></tr>`;
  return `<div class="panel" id="ctPanel"><header><h3>Contacts on your accounts</h3></header><div class="body"><p class="small muted" style="margin:0 0 8px;max-width:75ch">A contact is a person you let read one of your accounts: an accountant, an adviser, a family member. They sign in with their own email and read that account's holdings, activity and documents, tax documents included. They cannot change anything, sign for you, answer a capital call or see bank forms. Investor relations confirms each new contact before any access is given.</p>
    ${has.length||open.length||declined.length?`<div class="tablewrap"><table><thead><tr><th>Contact</th><th>They are</th><th>Account</th><th>Status</th><th></th></tr></thead><tbody>
      ${has.map(a=>row(a,a.label,EN[a.entity_id].name,`<span class="pill good">Has access</span>${a.since?` <span class="small muted">since ${fmt.date(String(a.since).slice(0,10))}</span>`:''}`,`<button class="btn sm danger" type="button" data-ctremove="${a.entity_id}|${a.profile_id}"${off}>Remove access</button>`)).join('')}
      ${open.map(r=>row(r,r.label,(EN[r.entity_id]||{}).name,'<span class="pill warn">Waiting for investor relations</span>',`<button class="btn sm" type="button" data-ctwithdraw="${r.id}"${off}>Withdraw</button>`)).join('')}
      ${declined.map(r=>row(r,r.label,(EN[r.entity_id]||{}).name,`<span class="pill">Not added</span>${r.note?`<div class="small muted">${esc(r.note)}</div>`:''}`,'')).join('')}
    </tbody></table></div>`:'<p class="small muted" style="margin:0 0 8px">No one else reads your accounts.</p>'}
    <form class="stack" id="ctF" style="margin-top:12px"><div class="eyebrow">Ask to add a contact</div>
      ${own.length>1?`<label>Account they may read<select name="entity_id" required>${own.map(e=>`<option value="${e.id}">${esc(e.name)}</option>`).join('')}</select></label>`:`<input type="hidden" name="entity_id" value="${own[0].id}"><p class="small muted" style="margin:0">Account: <b>${esc(own[0].name)}</b></p>`}
      <div class="row"><label>Their full name<input name="full_name" maxlength="120" required autocomplete="off"></label>${labelPick('your')}</div>
      <div class="row"><label>Their email (they sign in with it)<input name="email" type="email" maxlength="254" required autocomplete="off"></label><label>Their phone (optional)<input name="phone" maxlength="40" autocomplete="off"></label></div>
      <div class="toolbar"><button class="btn primary" type="submit"${off}>Send to investor relations</button></div></form>
  </div></div>`; }
function wireContacts(v){ const f=v.querySelector('#ctF'); if(!f) return; wireLabelPick(v); const busy=(b,fn)=>async()=>{ if(S.viewAs){ toast('Admin preview: only the investor can do this.'); return; } b.disabled=true; try{ await fn(); }catch(err){ toast(err.message||String(err)); if(b.isConnected) b.disabled=false; } };
  f.onsubmit=async e=>{ e.preventDefault(); const fd=new FormData(f), b=f.querySelector('button[type=submit]');
    await busy(b,async()=>{ const a={entity_id:fd.get('entity_id'),full_name:fd.get('full_name'),email:fd.get('email'),phone:fd.get('phone'),label:labelFrom(fd)}, c=cleanContact(a); if(!confirm(`Ask investor relations to add ${c.full_name} (${c.email}) as a contact?\n\nOnce confirmed, they can read this account: holdings, activity and documents, tax documents included. Please check the email address.`)){ b.disabled=false; return; }
      const id=await api.contactRequestAdd(a); try{ await api.contactRequestEmail(id); }catch(err){ /* the request is kept and shows on the team's Overview; only the email to the team failed */ }
      toast('Sent. Investor relations will confirm this contact.'); render(); })(); };
  v.querySelectorAll('[data-ctwithdraw]').forEach(b=>b.onclick=busy(b,async()=>{ await api.contactRequestWithdraw(b.dataset.ctwithdraw); toast('Request withdrawn.'); render(); }));
  v.querySelectorAll('[data-ctremove]').forEach(b=>b.onclick=busy(b,async()=>{ const [eid,pid]=b.dataset.ctremove.split('|'); if(!confirm('Remove this person\'s access to the account? They will no longer see it. This takes effect at once.')){ b.disabled=false; return; }
    await api.contactRemove(eid,pid); toast('Access removed.'); render(); })); }
/* for a person an account is shared with: which account, by whom, as what ("Shared with you by ...") */
async function sharedNote(){ const u=me(); if(!S.contacts||!u||isStaff(u.role)) return ''; const sh=await api.sharedWithMe(u.id); if(!sh.length) return ''; const EN=by(await api.entities(u.id),'id');
  return `<div class="note" role="status" id="sharedNote"><b>${u.is_contact?'You are signed in as a contact.':'Shared with you.'}</b> ${sh.map(a=>`${esc((EN[a.entity_id]||{}).name||'An account')}: shared with you by ${esc(a.shared_by||'the investor')}${a.label?' ('+esc(a.label)+')':''}`).join(' · ')}.${u.is_contact?' You see what the investor sees: holdings, activity, documents, updates and offerings. You cannot change anything, sign, or answer for the investor.':''}</div>`; }
/* ---- Contacts, the team's side: a request row with Approve / Decline (owners and admins of the investor's company), and their wiring ---- */
function contactReqRow(r,d,may,withInvestor){ const p=d.P[r.investor_id], e=d.E[r.entity_id];
  return `<tr data-ctreq="${r.id}"><td class="small" style="white-space:nowrap">${fmtWhen(r.created_at)}</td>${withInvestor?`<td style="white-space:normal">${p?`<a href="#" data-investor="${p.id}">${esc(p.full_name||p.email||'?')}</a>`:'—'}${bothNow()&&r.sponsor?' '+sidePill(r.sponsor):''}</td>`:''}<td style="white-space:normal"><b>${esc(r.full_name)}</b> · ${esc(r.label)}<div class="small muted">${esc(r.email)}${r.phone?' · '+esc(r.phone):''}</div></td><td style="white-space:normal">${esc(e?e.name:'')}</td><td><div class="acts">${may?`<button class="btn sm primary" type="button" data-ctok="${r.id}">Approve</button><button class="btn sm" type="button" data-ctno="${r.id}">Decline</button>`:'<span class="pill">Open</span>'}</div></td></tr>`; }
/* the safety note: the account's investor is told by email that someone now reads the account (once per person and account) */
async function tellOwner(entity_id,profile_id){ try{ const m=await api.contactAddedEmail(entity_id,profile_id); if(m&&m.emailed) toast('The investor was told by email.'); else if(!(m&&m.already)) toast('The investor was NOT told by email (no address on file, or the email is not set up). Please tell them yourself.'); }catch(err){ toast('The investor was NOT told by email: '+(err.message||err)+' Please tell them yourself.'); } }
async function offerSetupLink(r,email){ if(r&&r.new_person&&confirm(`${email} is new to the portal. Email them a setup link now? They choose a password when they open it.`)){ try{ await api.sendLink(r.profile_id); toast('Setup link sent.'); }catch(err){ toast('The contact was added, but the link was not sent: '+(err.message||err)); } } }
function wireContactReqs(v,reqs,d,done){ const R=by(reqs,'id');
  v.querySelectorAll('[data-ctok]').forEach(b=>b.onclick=async()=>{ const r=R[b.dataset.ctok]; if(!r) return; const e=d.E[r.entity_id], p=d.P[r.investor_id];
    if(!confirm(`Approve ${r.full_name} (${r.email}) as a contact of ${p?(p.full_name||p.email):'this investor'}?\n\nThey will be able to sign in and read the account "${e?e.name:''}": holdings, activity and documents, tax documents included. If you are not sure of the email address, check it with the investor first.`)) return;
    b.disabled=true; try{ const a=await api.contactRequestDecide(r.id,true,null); toast('Approved. The contact has access.'); await tellOwner(r.entity_id,a.profile_id); await offerSetupLink(a,r.email); done(); }catch(err){ toast(err.message||String(err)); if(b.isConnected) b.disabled=false; } });
  v.querySelectorAll('[data-ctno]').forEach(b=>b.onclick=async()=>{ const r=R[b.dataset.ctno]; if(!r) return; const note=prompt(`Decline ${r.full_name} as a contact? No access is given.\n\nA short note for the investor (optional):`,''); if(note==null) return;
    b.disabled=true; try{ await api.contactRequestDecide(r.id,false,note); toast('Declined.'); done(); }catch(err){ toast(err.message||String(err)); if(b.isConnected) b.disabled=false; } }); }
function wireChangeRequest(v){ const f=v.querySelector('#crF'); if(!f) return;
  f.onsubmit=async e=>{ e.preventDefault(); if(S.viewAs){ toast('Admin preview: only the investor can send a request.'); return; } const b=f.querySelector('button[type=submit]'), t=f.querySelector('textarea').value;
    if(!t.trim()){ toast('Write what should change.'); return; } b.disabled=true;
    try{ const r=await api.requestChange(t); toast(r&&r.emailed?'Sent to investor relations. They will be in touch.':'Saved. Investor relations will see your request in the portal.'); render(); }
    catch(err){ toast(err.message||String(err)); b.disabled=false; } }; }

/* --- Admin --- */
const CATS=['Tax Document','Capital Call','Subscription','Other'];   /* §14 (2026-11-13) five types; 2026-11-20: K-1 merged into Tax Document */
const KINDS=['Preferred Return','General','Return of Capital','Sale','Refinance'];
const STATUSES=['Active','Inactive'];
const opts=(arr,sel)=>arr.map(x=>`<option ${x===sel?'selected':''}>${esc(x)}</option>`).join('');
/* filename → category / period guesses for the bulk uploader (same rules as nwc_admin.py manifest) */
function guessCategory(t){ t=t.toLowerCase();
  for(const [re,c] of [[/\bk[\s\-_]?1\b|schedule k/,'Tax Document'],[/\b1099\b|\btax\b/,'Tax Document'],[/capital[\s_\-]*call/,'Capital Call'],[/subscription|\bppm\b|private placement|operating agreement|\blpa\b|joinder/,'Subscription']]) if(re.test(t)) return c; return 'Other'; }
function guessPeriod(t){ const s=t.toLowerCase(); let m;
  if((m=s.match(/(20\d\d)[\-_. ](0[1-9]|1[0-2])\b/))) return `${m[1]}-${m[2]}`;
  const MO={jan:1,feb:2,mar:3,apr:4,may:5,jun:6,jul:7,aug:8,sep:9,oct:10,nov:11,dec:12};
  if((m=s.match(/\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*[\s\-_.,]*(20\d\d)/))) return `${m[2]}-${String(MO[m[1]]).padStart(2,'0')}`;
  if((m=s.match(/\bq([1-4])[\s\-_]*(20\d\d)|(20\d\d)[\s\-_]*q([1-4])\b/))) return m[1]?`Q${m[1]} ${m[2]}`:`Q${m[4]} ${m[3]}`;
  if((m=s.match(/\b(20\d\d)\b/))) return m[1]; return ''; }
const needsOwner = c => ['Tax Document','Subscription','Bank Form'].includes(c);
/* "Tell investors by email" after an upload (wave D): the sign-in function emails the investors who can open the document, of the
   caller's own company. A top owner names the company: the investor's own, the document's label, or (both companies on) each company */
async function tellInvestors(docId,meta,P,ENT,count){ const inv=meta.entity_id?(ENT[meta.entity_id]||{}).investor_id:meta.investor_id;
  const sides=!topNow()?[null]:inv?[(P[inv]&&P[inv].sponsor)||viewSide()||SIDE]:meta.sponsor?[meta.sponsor]:bothNow()?SIDES:[viewSide()||SIDE];
  let sent=0, failed=0; for(const sp of sides){ const r=await api.newDocumentEmail(docId,sp); sent+=Number(r.sent)||0; failed+=Number(r.failed)||0; }
  if(count) return sent; return `${sent} investor${sent===1?'':'s'} told by email${failed?`, ${failed} could not be reached`:''}${LIVE?'':' (demo: counted, not sent)'}.`; }
/* the single upload's types: Bank Form too (wave D), for owners and admins once the database has it. Never in the bulk upload */
const UP_CATS=()=>[...CATS,...(S.waveD&&canEditRole(effRole())?['Bank Form']:[])];
/* Bulk upload: guess the owner from the WORDS of a file name (Lena, 2026-12-07). A CPA names K-1 files "… K-1 Pr 12 LAST, FIRST" or
   "… TRUST, THE JOHN DOE LIVING", so the name is never there as one phrase. An account matches when every word of its name, or of its
   investor's full name, is in the file name; it needs two real name words, or one real name word in a name of three words or more (LLC, Trust, The … are not name words). Most words
   wins and an account name beats a person's name. accounts: [{id,name,investor_id,investor_name}], already limited to the deal's holders.
   Returns {investor_id,entity_id} for one clear account, {investor_id} when only the person is clear, {ambiguous:true} when different
   investors tie, or null. It only suggests: nothing is published until the admin has checked the row. */
const NAME_FILLER=new Set(['llc','lp','llp','ltd','inc','corp','co','pc','trust','the','and','of','family','living','revocable','irrevocable','ira','roth','fbo','jr','sr','ii','iii','holdings','investments','capital','partners','fund','group','properties','ventures']);
function guessOwnerByWords(text, accounts){
  const F=new Set(norm(text).split(' ').filter(Boolean)); const words=s=>[...new Set(norm(s).split(' ').filter(Boolean))];
  const fits=w=>{ const real=w.filter(x=>!NAME_FILLER.has(x)&&!/^\d+$/.test(x)).length; return (real>=2||(real>=1&&w.length>=3))&&w.every(x=>F.has(x)); };   /* "Reyes Family Trust": one name word, three words in all */
  let best=0, hits=[];
  for(const a of accounts){ const ew=words(a.name), pw=words(a.investor_name);
    for(const [n,h] of [[fits(ew)?ew.length+0.5:0,{investor_id:a.investor_id,entity_id:a.id}],[fits(pw)?pw.length:0,{investor_id:a.investor_id}]]){ if(!n) continue; if(n>best){ best=n; hits=[h]; } else if(n===best) hits.push(h); } }
  if(!hits.length) return null;
  if(new Set(hits.map(h=>h.investor_id)).size>1) return {ambiguous:true};
  const investor_id=hits[0].investor_id; const ents=[...new Set(hits.map(h=>h.entity_id).filter(Boolean))];
  if(ents.length===1) return {investor_id,entity_id:ents[0]};                       /* the account's own name matched */
  if(ents.length>1) return {investor_id};                                           /* two accounts of one investor with the same words */
  const mine=accounts.filter(a=>a.investor_id===investor_id);                       /* the person's name matched */
  return mine.length===1?{investor_id,entity_id:mine[0].id}:{investor_id};
}

/* ---------- Activity log (2026-12-17, Lena: "who changed what, at what time, and who did it") ----------
   The database writes one line per row added, changed or removed (activity_log). The page groups the lines of one action (a
   distribution's ledger entries share one time and one person) and turns each into a plain sentence. Ids show as the names the
   team can see; an id it cannot see shows as "another record". The text of a note is never in a line ("(hidden)"). */
const ACT_MAX=1000;
const ACT_T={profiles:['person','people'],entities:['account','accounts'],entity_access:['shared account','shared accounts'],positions:['holding','holdings'],transactions:['ledger entry','ledger entries'],
  documents:['document','documents'],investments:['deal','deals'],share_classes:['share class','share classes'],capital_calls:['capital call','capital calls'],capital_call_items:['capital call line','capital call lines'],
  capital_call_receipts:['capital call receipt','capital call receipts'],admin_notes:['admin note','admin notes'],settings:['setting','settings'],offerings:['offering','offerings'],updates:['post','posts'],
  asset_metrics:['NOI figure','NOI figures'],form_requests:['form request','form requests'],form_recipients:['form recipient','form recipients'],change_requests:['change request','change requests'],
  contact_requests:['contact request','contact requests'],registrations:['access request','access requests'],holding_changes:['holding change','holding changes'],interest_requests:['interest request','interest requests']};
const ACT_AREAS={people:['People & accounts',['profiles','entities','entity_access','contact_requests','registrations','change_requests','admin_notes']],
  money:['Holdings, ledger & capital calls',['positions','transactions','holding_changes','capital_calls','capital_call_items','capital_call_receipts','interest_requests']],
  docs:['Documents & forms',['documents','form_requests','form_recipients']],deals:['Deals, posts & offerings',['investments','share_classes','asset_metrics','offerings','updates']],settings:['Settings',['settings']]};
const ACT_FIELD={...DETAIL_LABELS,sponsor:'Company',role:'Role',portal_status:'Access',login:'Login',email:'Email',is_top_owner:'Top owner',password_set_at:'Account set up',is_contact:'Contact',entity_name:'Entity name',
  name:'Name',legal_type:'Type',external_account_id:'Account number',amount:'Amount',units:'Units',activity:'Activity',classification:'Classification',date_of_record:'Date',committed:'Committed',contributed:'Contributed',
  title:'Title',category:'Category',period:'Period',hidden:'Hidden',body:'Text',status:'Status',value:'Value',key:'Setting',host:'Host company',shared:'Shared',investor_view:'Investors see',description:'Description',
  investor_id:'Investor',entity_id:'Account',profile_id:'Person',investment_id:'Deal',position_id:'Holding',share_class_id:'Class',created_by:'Made by',label:'Label',note:'Note',summary:'Summary',reason:'Reason'};
const actArea=t=>Object.keys(ACT_AREAS).find(k=>ACT_AREAS[k][1].includes(t))||'settings';
const actWhoKey=l=>l.actor_id||('kind:'+l.actor_kind);
const actWhoName=l=>l.actor_kind==='service'?'Portal service':l.actor_kind==='database'?'Database':String(l.actor_name||'Name not on file').replace(/ \(via sign-in service\)$/,'');
const fmtAt=t=>t?new Date(t).toLocaleString('en-US',{month:'short',day:'numeric',year:'numeric',hour:'numeric',minute:'2-digit'}):'—';
/* the lines of one action: same time, same person, same kind of record, same action (the list comes newest first) */
function actGroups(lines){ const m=new Map(); for(const l of lines){ const k=[l.at,actWhoKey(l),l.tbl,l.action].join('|'); if(!m.has(k)) m.set(k,[]); m.get(k).push(l); }
  return [...m.values()].map(rows=>{ const parts=rows.map(r=>String(r.subject||'').split(' · ')); let n=0; while(parts.every(p=>p[n]!==undefined&&p[n]===parts[0][n])) n++;
    return {l:rows[0],rows,subject:parts[0].slice(0,n).join(' · ').trim(),tail:r=>String(r.subject||'').split(' · ').slice(n).join(' · ')}; }); }
/* one value as the team reads it: names for ids, Yes / No, dates as dates */
function actVal(v,k,nm){ if(v===null||v===undefined||v==='') return '—'; if(v===true) return 'Yes'; if(v===false) return 'No';
  if(typeof v==='string'&&/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(v)) return nm(v)||'another record';
  if(k==='role') return ROLE_LABEL[v]||String(v); if(k==='amount'||k==='committed'||k==='contributed') return fmt.usd2(v);
  if(typeof v==='string'&&/^\d{4}-\d{2}-\d{2}T/.test(v)) return fmtAt(v); return typeof v==='object'?JSON.stringify(v):String(v); }
const actField=k=>ACT_FIELD[k]||(k.charAt(0).toUpperCase()+k.slice(1).replace(/_/g,' '));
/* the sentence for one action (HTML; every value escaped) */
function actSentence(g,nm){ const l=g.l, n=g.rows.length, T=ACT_T[l.tbl]||[l.tbl,l.tbl], ch=l.changes||{}, b=x=>x?` <b>${esc(x)}</b>`:'', s=g.subject;
  if(l.tbl==='profiles'&&l.action==='update'&&n===1){
    if(ch.sponsor) return `Moved${b(s)} from ${esc(ch.sponsor[0]||'no company')} to ${esc(ch.sponsor[1]||'no company')}`;
    if(ch.is_top_owner) return ch.is_top_owner[1]?`Made${b(s)} a top owner`:`Removed${b(s)} as a top owner`;
    if(ch.role) return `Changed the role of${b(s)} from ${esc(ROLE_LABEL[ch.role[0]]||ch.role[0]||'—')} to ${esc(ROLE_LABEL[ch.role[1]]||ch.role[1]||'—')}`;
    if(ch.portal_status) return ch.portal_status[1]==='Blocked'?`Blocked${b(s)}`:`Unblocked${b(s)}`;
    if(ch.login) return ch.login[1]?`Login made for${b(s)}`:`Login removed for${b(s)}`;
    if(ch.email) return `Changed the email of${b(s)}`;
    if(ch.password_set_at&&Object.keys(ch).length===1) return ch.password_set_at[1]?`Account set up:${b(s)}`:`Account setup to be done again:${b(s)}`; }
  if(l.tbl==='profiles'&&l.action==='insert'&&n===1) return `Added${b(s)}${ch.role?' ('+esc(ROLE_LABEL[ch.role]||ch.role)+')':''}`;
  if(l.tbl==='entity_access'&&n===1){ const who=nm(ch.profile_id)||'a person'; return l.action==='insert'?`Shared account${b(s)} with <b>${esc(who)}</b>`:l.action==='delete'?`Ended the access of <b>${esc(who)}</b> to account${b(s)}`:`Changed the shared account${b(s)}`; }
  if(l.tbl==='admin_notes') return `${l.action==='insert'?'Added':l.action==='delete'?'Deleted':'Edited'} ${n>1?n+' admin notes':'an admin note'}${s?' on'+b(s):''}`;
  if(l.tbl==='settings'&&l.action==='update'&&n===1) return `Changed the setting${b(s)}`;
  if(l.action==='update'&&n===1){ const f=Object.keys(ch).filter(k=>k!=='id').map(actField); return `Edited the ${esc(T[0])}${b(s)}${f.length?': '+esc(f.slice(0,4).join(', '))+(f.length>4?' and '+(f.length-4)+' more':''):''}`; }
  const verb=l.action==='insert'?(l.tbl==='documents'?'Uploaded':l.tbl==='updates'?'Posted':'Added'):l.action==='delete'?'Deleted':'Edited';
  return n===1?`${verb} ${/^[aeiou]/i.test(T[0])?'an':'a'} ${esc(T[0])}${b(s)}`:`${verb} ${n} ${esc(T[1])}${s?':'+b(s):''}`; }
/* what changed, line by line (open "Details") */
function actDetails(g,nm){ const many=g.rows.length>1, show=g.rows.slice(0,60);
  const one=r=>{ const ch=r.changes||{}; const ks=Object.keys(ch).filter(k=>k!=='id'&&!(r.action!=='update'&&many&&['position_id','investor_id','entity_id','investment_id','share_class_id'].includes(k)));
    const items=ks.map(k=>r.action==='update'&&Array.isArray(ch[k])?`${esc(actField(k))}: ${esc(actVal(ch[k][0],k,nm))} → ${esc(actVal(ch[k][1],k,nm))}`:`${esc(actField(k))}: ${esc(actVal(ch[k],k,nm))}`);
    return many?[(g.tail(r)?`<b>${esc(g.tail(r))}</b>${items.length?' · ':''}`:'')+items.join(' · ')]:items; };   /* one line: each change on its own row */
  const html=show.flatMap(one).filter(Boolean).map(x=>`<li>${x}</li>`).join('');
  return html?`<details><summary class="small">${many?g.rows.length+' lines':'What changed'}</summary><ul class="small" style="margin:6px 0 0;padding-left:18px;white-space:normal">${html}${g.rows.length>show.length?`<li class="muted">and ${g.rows.length-show.length} more</li>`:''}</ul></details>`:''; }

async function vAdmin(v){
  const P=S.param||{}; const tab=P.tab==='bulk'?'documents':(P.tab||'investors'); if(P.tab==='bulk') P.report='uploads';   /* the old Bulk upload tab lives under Documents › Document uploads */
  const [investors,invs,entities,classes]=await Promise.all([api.investors(),api.investments(),api.entities(),api.classes()]);
  const lps=investors.filter(u=>!isStaff(u.role)&&!u.is_contact), contactsAll=investors.filter(u=>!isStaff(u.role)&&u.is_contact); const byId=by(investors,'id'); const INV=by(invs,'id'); const ENT=by(entities,'id'); const CLS=by(classes,'id');
  const lpsW=lps; const both=bothNow();   /* the reads hold this company's people only (database rules; the wall for a top owner and the demo), so every picker does too */
  const lpItems=lpsW.map(u=>({v:u.id,l:investorLabel(u)}));
  const invOpts=(sel)=>invs.map(i=>`<option value="${i.id}" ${i.id===sel?'selected':''}>${esc(i.name)}</option>`).join('');
  const tabs=[['investors','Investors'],['team','Team'],['assets','Investments & NOI'],['positions','Positions'],['distribute','Post distribution'],['transactions','Transactions & capital calls'],['documents','Documents'],['statements','Statements'],['reports','Reports'],['update','Investor Communication'],['offerings','Offerings'],['interest','Interest'],['settings','Settings'],['feedback','Feedback'],['activity','Activity log']];
  let body='', after=()=>{};
  const F=(id,fn)=>{const f=v.querySelector(id); if(f) f.onsubmit=async e=>{e.preventDefault(); const b=f.querySelector('button[type=submit],button:not([type])'); if(b) b.disabled=true; try{ await fn(new FormData(f),f); }catch(err){ console.error(err); toast('Error: '+(err.message||err)); } if(b) b.disabled=false; };};
  const num=x=>x===''||x==null?null:Number(x);
  const confirmDo=async(msg,fn,btn)=>{ btn=btn||(window.event&&window.event.target&&window.event.target.closest?window.event.target.closest('button'):null); if(btn&&btn.disabled) return; if(btn) btn.disabled=true;
    try{ if(!confirm(msg)) return; await fn(); }catch(err){ console.error(err); toast('Error: '+(err.message||err)); } finally{ if(btn&&btn.isConnected) btn.disabled=false; } };
  const joinBal=b=>({...b,investor:byId[b.investor_id],investment:INV[b.investment_id],entity:ENT[b.entity_id]});

  /* Investors: search, entities, View as investor */
  if(tab==='investors'){
    const bals=(await api.balances()).map(joinBal);
    const q=norm(P.q||''); const entOf=u=>entities.filter(e=>e.investor_id===u.id);
    const isBlocked=u=>u.portal_status==='Blocked', canSend=u=>!!u.email&&!isBlocked(u);
    const FILTERS=[['all','All'],['email','With email'],['noemail','No email'],['never','Not activated'],['sent','Link sent, not set up'],['signedin','Activated'],['blocked','Blocked']];
    const passes={all:()=>true,email:u=>!!u.email,noemail:u=>!u.email,never:u=>canSend(u)&&!isActivated(u),sent:u=>!isBlocked(u)&&linkSent(u),signedin:u=>!isBlocked(u)&&isActivated(u),blocked:isBlocked};   /* Activated = finished "Set up your account" (2026-12-18): a login alone only means a setup link went out */
    const f=passes[P.f]?P.f:'all'; const dealF=P.deal||'all'; const inDeal=u=>dealF==='all'||bals.some(b=>b.investor_id===u.id&&b.investment_id===dealF);
    const spF=both&&SIDES.includes(P.sp)?P.sp:'all'; const inSp=u=>spF==='all'||u.sponsor===spF; const spCount=k=>lps.filter(u=>u.sponsor===k).length;   /* the company filter exists only for a top owner with "Both sides" on */
    const SP_OPTS=[['all','Both companies',lps.length],...SIDES.map(k=>[k,k,spCount(k)])];
    const rows=lps.filter(u=>passes[f](u)&&inDeal(u)&&inSp(u)&&(!q||norm(investorLabel(u)+' '+entOf(u).map(e=>e.name).join(' ')+' '+(u.external_contact_id||'')).includes(q)));
    const counts=Object.fromEntries(FILTERS.map(([k])=>[k,lps.filter(passes[k]).length]));
    const access=u=>isBlocked(u)?'<span class="pill warn">Blocked</span>':accessPill(u);
    const sendable=rows.filter(canSend);
    /* item 4: contacts are listed apart: they are not investors (no holdings, no number, not in the counts above) */
    const ctAcc=contactsAll.length?await api.entityAccess():[], ctShown=contactsAll.filter(inSp);
    const ctList=S.contacts&&ctShown.length?`<div class="panel" id="ctListPanel"><header><h2>Contacts (${ctShown.length})</h2><span class="small muted">People who read an investor's account: accountants, advisers, family. Not investors, and not counted above.</span></header><div class="tablewrap"><table class="sortable"><thead><tr><th>Contact</th>${both?'<th>Company</th>':''}<th>Reads</th><th>Access</th><th></th></tr></thead><tbody>${ctShown.map(u=>{ const sh=ctAcc.filter(a=>a.profile_id===u.id);
      return `<tr><td><a href="#" data-investor="${u.id}"><b>${esc(u.full_name||'')}</b></a><div class="small muted">${esc(u.email||'no email on file')}</div></td>${both?`<td>${sidePill(u.sponsor)}</td>`:''}<td class="small" style="white-space:normal">${sh.map(a=>{ const e=ENT[a.entity_id], o=e&&byId[e.investor_id]; return `${esc(e?e.name:'?')}${o?` of <a href="#" data-investor="${o.id}">${esc(o.full_name||o.email||'')}</a>`:''}${a.label?' <span class="muted">('+esc(a.label)+')</span>':''}`; }).join('<br>')||'<span class="muted">No account now</span>'}</td><td>${access(u)}</td><td><div class="acts">${u.email&&!isBlocked(u)?`<button class="btn sm" data-sendlink="${u.id}">Send setup link</button>`:''}</div></td></tr>`; }).join('')}</tbody></table></div></div>`:'';
    body=`<div class="panel"><header><h2>Investors (${rows.length}${rows.length!==lps.length?' of '+lps.length:''})</h2><div class="toolbar">${both?`<select id="iSponsor" aria-label="Company">${SP_OPTS.map(([k,l,n])=>`<option value="${k}" ${k===spF?'selected':''}>${l} (${n})</option>`).join('')}</select>`:''}<select id="iDeal"><option value="all">All deals</option>${invOpts(dealF)}</select><select id="iFilter">${FILTERS.map(([k,l])=>`<option value="${k}" ${k===f?'selected':''}>${l} (${counts[k]})</option>`).join('')}</select><input type="search" id="iq" data-filter="#invTbl" placeholder="Type to filter: name, entity, email" value="${esc(P.q||'')}" style="width:300px"><button class="btn sm" id="csvInv">Download CSV</button><button class="btn primary sm" id="addInv">Add a new investor</button></div></header>
    <div class="body small muted" style="border-bottom:1px solid var(--line)">${both?`Both companies' investors are listed: ${SIDES.map(k=>`${spCount(k)} ${k}`).join(', ')}. `:`Every ${esc(viewSide())} investor is listed. `}Investors sign in with email and password after a setup link. ${counts.signedin} have set up their account so far${counts.sent?`, ${counts.sent} have a setup link but have not set up yet`:''}, ${counts.noemail} have no email yet${counts.blocked?`, ${counts.blocked} blocked`:''}. <b>View as</b> shows the portal exactly as that investor sees it. Positions come from the ledger import or Admin → Positions.</div>
    <div class="body" style="border-bottom:1px solid var(--line);display:flex;gap:10px;align-items:center;flex-wrap:wrap"><button class="btn sm" id="bulkSend" disabled>Send setup link to selected (0)</button><span class="small muted" id="bulkMsg">Tick investors below, or use the box in the header to select everyone in this list who can receive a link (${sendable.length}). Links go one at a time; the email service's hourly limit applies.</span></div>
    <div class="tablewrap tall"><table class="sortable" id="invTbl"><thead><tr><th><input type="checkbox" id="selAll" aria-label="Select all" ${sendable.length?'':'disabled'}></th><th>Investor</th>${both?'<th>Company</th>':''}<th>Entities</th><th class="r">Contributed</th><th class="r">Distributed</th><th>Access</th><th></th></tr></thead><tbody>${rows.slice(0,500).map(u=>{const b=bals.filter(x=>x.investor_id===u.id); const t=totals(b); return `<tr><td><input type="checkbox" class="sel" data-id="${u.id}" ${canSend(u)?'':'disabled'}></td><td><a href="#" data-investor="${u.id}"><b>${esc(u.full_name||'')}</b></a><div class="small muted">${esc(u.email||'no email on file')}</div></td>${both?`<td>${sidePill(u.sponsor)}</td>`:''}<td class="small" style="white-space:normal;max-width:320px">${entOf(u).map(e=>esc(e.name)).join('<br>')||'<span class="muted">—</span>'}</td><td class="r num">${fmt.usd(t.contributed)}</td><td class="r num">${fmt.usd(t.distributed)}</td><td>${access(u)}</td><td><div class="acts"><button class="btn sm" data-viewas="${u.id}">View as</button><button class="btn sm" data-investor="${u.id}">Open</button></div></td></tr>`}).join('')||'<tr><td colspan="9" class="empty">No match.</td></tr>'}</tbody></table></div>${rows.length>500?'<div class="body small muted">Showing 500 — filter or search to narrow; select-all covers only the rows shown.</div>':''}</div>
    ${ctList}
    <div class="panel" id="newInvPanel" hidden><header><h3>Add a new investor</h3><button class="btn sm" id="newCancel">Cancel</button></header><div class="body"><form class="stack" id="newF">
      <div class="row"><label>Full name<input name="full_name" required placeholder="Jane Doe"></label><label>Email (their sign-in address)<input name="email" type="email" required placeholder="jane@example.com"></label></div>
      <div class="row"><label>Primary investing entity<input name="entity_name" placeholder="Doe Family Trust (optional)"></label><label>Phone<input name="phone" placeholder="(optional)"></label></div>
      ${both?`<label style="max-width:240px">Company<select name="sponsor">${SIDES.map(k=>`<option value="${k}" ${k===SIDE?'selected':''}>${k}</option>`).join('')}</select></label>`:''}
      <label style="display:flex;gap:8px;align-items:center;flex-direction:row"><input type="checkbox" name="send_link" style="width:auto"> Email them a setup link now (otherwise they ask for one on the sign-in page)</label>
      <div><button class="btn primary" type="submit">Add investor</button></div>
      <p class="small muted" style="margin:0">Next, give them a position under Admin → Positions, or load it with the ledger import. Documents and offerings follow from the positions.</p></form></div></div>`;
    after=()=>{ v.querySelector('#iFilter').onchange=e=>go('admin',{tab,q:v.querySelector('#iq').value,f:e.target.value,deal:dealF,sp:spF}); v.querySelector('#iDeal').onchange=e=>go('admin',{tab,q:v.querySelector('#iq').value,f,deal:e.target.value,sp:spF}); const isp=v.querySelector('#iSponsor'); if(isp) isp.onchange=e=>go('admin',{tab,q:v.querySelector('#iq').value,f,deal:dealF,sp:e.target.value});
      v.querySelectorAll('[data-investor]').forEach(b=>b.onclick=e=>{ e.preventDefault(); go('investor',b.dataset.investor); });
      v.querySelector('#csvInv').onclick=()=>downloadCSV('investors',['Investor','Email','Company','Access','Entities','Contributed','Distributed'],rows.map(u=>{const t=totals(bals.filter(x=>x.investor_id===u.id)); return [u.full_name,u.email||'',u.sponsor||'',isBlocked(u)?'Blocked':u.auth_user_id?'Activated':u.email?'Can sign in':'No email',entOf(u).map(e=>e.name).join('; '),n2(t.contributed),n2(t.distributed)];}));
      v.querySelectorAll('[data-viewas]').forEach(b=>b.onclick=()=>{ S.viewAs=byId[b.dataset.viewas]; go('dashboard'); });
      /* bulk send */
      const boxes=[...v.querySelectorAll('.sel:not([disabled])')], bulk=v.querySelector('#bulkSend'), msg=v.querySelector('#bulkMsg'), all=v.querySelector('#selAll');
      const visible=()=>boxes.filter(b=>!b.closest('tr').hidden);
      const selected=()=>boxes.filter(b=>b.checked&&!b.closest('tr').hidden).map(b=>byId[b.dataset.id]);
      const refresh=()=>{ const n=selected().length, vis=visible().length; bulk.disabled=!n; bulk.textContent=`Send setup link to selected (${n})`; all.checked=!!vis&&n===vis; all.indeterminate=n>0&&n<vis; };
      boxes.forEach(b=>b.onchange=refresh); all.onchange=()=>{ visible().forEach(b=>b.checked=all.checked); refresh(); }; v.querySelector('#iq').addEventListener('input',refresh);
      bulk.onclick=async()=>{ const list=selected(); if(!list.length) return;
        if(!confirm(`Email a setup link to ${list.length} investor${list.length===1?'':'s'}?\n\nEach link works once and expires after 24 hours. Anyone who already has a password must choose a new one, with new security questions. Send only after the announcement email has gone out.`)) return;
        bulk.disabled=true; let sent=0, failed=[];
        for(const u of list){ try{ await api.sendLink(u.id); sent++; msg.textContent=`Sending… ${sent} of ${list.length}`; }
          catch(err){ const m=String(err.message||err); failed.push(u.email); if(/rate limit|429|too many/i.test(m)){ msg.textContent=`Stopped after ${sent} of ${list.length}: Supabase's email rate limit was reached. Raise it under Authentication → Rate Limits, or continue in an hour with the rest (they stay ticked).`; boxes.forEach(b=>{ if(list.slice(0,sent).some(x=>x.id===b.dataset.id)) b.checked=false; }); refresh(); return; } } }
        msg.textContent=`Sent ${sent} of ${list.length}.`+(failed.length?` Failed: ${failed.join(', ')}`:''); boxes.forEach(b=>b.checked=false); refresh(); toast(`Setup links sent to ${sent} investor${sent===1?'':'s'}.`); };
      const panel=v.querySelector('#newInvPanel'); v.querySelector('#addInv').onclick=()=>{ panel.hidden=false; panel.scrollIntoView({behavior:'smooth'}); v.querySelector('#newF input[name=full_name]').focus(); }; v.querySelector('#newCancel').onclick=()=>panel.hidden=true;
      F('#newF',async fd=>{ const email=String(fd.get('email')||'').trim().toLowerCase(); const sp=(both&&SIDES.includes(fd.get('sponsor'))?fd.get('sponsor'):null)||viewSide()||SIDE;
        if(investors.some(u=>(u.email||'').toLowerCase()===email&&(u.sponsor||sp)===sp)) throw new Error('An investor with that email already exists — search for them above.');   /* the same email on the other company's investor record is allowed (one email, both portals, 2026-12-14) */
        const u=await api.addInvestor({full_name:fd.get('full_name'),email,entity_name:fd.get('entity_name')||null,phone:fd.get('phone')||null,sponsor:sp});   /* a new investor belongs to the company that adds them */
        if(fd.get('send_link')){ await api.createLogin({investor_id:u.id,email,send_link:true}); toast(`Investor added and a setup link emailed to ${email}.`); } else toast(`Investor added. They can sign in with ${email} whenever you tell them about the portal.`);
        go('admin',{tab,q:fd.get('full_name'),f:'all'}); });
      v.querySelectorAll('[data-setemail]').forEach(b=>b.onclick=()=>changeEmail(byId[b.dataset.setemail],()=>go('admin',{tab,q:P.q,f})));
      v.querySelectorAll('[data-sendlink]').forEach(b=>b.onclick=()=>{ const u=byId[b.dataset.sendlink]; confirmDo(`Email a setup link to ${u.email}?`,async()=>{ await api.sendLink(u.id); toast('Setup link sent.'); }); });
      v.querySelectorAll('[data-block]').forEach(b=>b.onclick=()=>{ const u=byId[b.dataset.block]; confirmDo(`Block ${u.full_name||u.email} from the portal?\n\nThey can no longer sign in until you unblock them. Their record, positions and documents stay.`,async()=>{ await api.setBlocked(u.id,true); toast('Blocked.'); go('admin',{tab,q:P.q,f}); }); });
      v.querySelectorAll('[data-unblock]').forEach(b=>b.onclick=()=>confirmDo('Allow this investor to sign in again?',async()=>{ await api.setBlocked(byId[b.dataset.unblock].id,false); toast('Unblocked.'); go('admin',{tab,q:P.q,f}); }));
    };
  }

  /* Team (§4): owner / admin / viewer. Only owners change the list or a role; the server enforces the same. */
  if(tab==='team'){
    const ORDER={owner:0,admin:1,viewer:2}; const isOwner=effRole()==='owner';
    const team=investors.filter(u=>isStaff(u.role)).sort((a,b)=>(ORDER[a.role]-ORDER[b.role])||String(a.full_name||a.email||'').localeCompare(String(b.full_name||b.email||'')));
    const roleOpts=sel=>['owner','admin','viewer'].map(r=>`<option value="${r}" ${r===sel?'selected':''}>${ROLE_LABEL[r]}</option>`).join('');
    const setupCell=u=>!u.auth_user_id?'<span class="pill" title="No login yet">—</span>':u.password_set_at?'<span class="pill good">Done</span>':'<span class="pill warn" title="Has not chosen a password yet">Not yet</span>';
    const ownMfa=S.roleAs?'':(await recentSigninsHtml());   /* not during a role preview */
    const tops=team.filter(isTop), canTop=topNow();   /* only a top owner acting as themselves makes or removes a top owner (2026-12-09: in the Role menu, as one more role) */
    const roleCell=u=>{ const self=u.id===S.user.id;
      if(canTop&&(!isTop(u)||tops.length>1)) return `<select data-setrole="${u.id}" aria-label="Role">${(self?['owner']:['owner','admin','viewer']).map(r=>`<option value="${r}" ${!isTop(u)&&r===u.role?'selected':''}>${ROLE_LABEL[r]}</option>`).join('')}<option value="top" ${isTop(u)?'selected':''}>Top owner</option></select>`;
      if(isOwner&&!self&&!isTop(u)) return `<select data-setrole="${u.id}" aria-label="Role">${roleOpts(u.role)}</select>`;
      return `<span class="pill ${u.role==='owner'?'brass':''}">${isTop(u)?'Top owner':ROLE_LABEL[u.role]}</span>`; };
    body=`${ownMfa}${isOwner?`<div class="panel" data-owner><header><h3>Preview the admin side as a role</h3><span class="small muted">See exactly what an Admin or a View-only member sees. Nothing can be changed while previewing; investors are previewed with View as under Investors.</span></header><div class="body"><div class="toolbar"><button class="btn" data-roleas="admin">Preview as Admin</button><button class="btn" data-roleas="viewer">Preview as View only</button></div></div></div>`:''}
    <div class="panel"><header><h2>${both?'Team, both companies':esc(viewSide())+' team'} (${team.length})</h2></header>
      <div class="body small muted" style="border-bottom:1px solid var(--line)"><b>Owner</b>: everything, including team members and roles, and adding or deleting an investment. <b>Admin</b>: everything an owner can do except those. <b>View only</b>: sees every page and every figure, changes nothing. A team member who is also an investor keeps their own positions.${isOwner?` <b>Delete</b> removes a team member's record and login for good${canTop?'; as a top owner you can delete anyone on the team, other top owners included, never yourself, so one top owner always stays':''}. <b>Make investor</b> only takes them off the team.`:' <b>Only owners can add or remove team members.</b>'} Everyone signs in with their email and a password; <b>Send setup link</b> emails a one-time link so a member can choose their password and security questions; it is also the only way to replace them later.</div>
      <div class="tablewrap"><table><thead><tr><th>Name</th>${both?'<th>Company</th>':''}<th>Email</th><th>Role</th><th>Activated</th><th>Password set</th><th></th></tr></thead><tbody>${team.map(u=>`<tr><td><b>${esc(u.full_name||'')}</b>${u.id===S.user.id?' <span class="small muted">(you)</span>':''}</td>${both?`<td>${isTop(u)?'<span class="pill" data-side-pill>Both</span>':sidePill(u.sponsor)}</td>`:''}<td>${esc(u.email||'')}</td><td>${roleCell(u)}</td><td>${u.auth_user_id?'<span class="pill good">Yes</span>':'<span class="pill">Not yet</span>'}</td><td>${setupCell(u)}</td><td><div class="acts">${isOwner&&u.email&&u.id!==S.user.id?`<button class="btn sm" data-sendlink="${u.id}">Send setup link</button>`:''}${isOwner&&u.role!=='owner'?`<button class="btn sm" data-roleas="${u.role}" data-roleas-name="${esc(u.full_name||u.email||'')}">Preview as ${ROLE_LABEL[u.role]}</button>`:''}${isOwner&&u.id!==S.user.id&&!isTop(u)?`<button class="btn sm" data-demote="${u.id}">Make investor</button>`:''}${isOwner&&u.id!==S.user.id&&(!isTop(u)||(canTop&&tops.length>1))?`<button class="btn sm danger" data-delteam="${u.id}">Delete</button>`:''}</div></td></tr>`).join('')}</tbody></table></div></div>
    <div class="panel" data-owner><header><h3>Add a team member</h3></header><div class="body"><form class="stack" id="admF">
      <div class="row"><label>Full name<input name="full_name" required placeholder="Jordan Lee"></label><label>Work email<input name="email" type="email" required placeholder="name@${esc(IR_EMAIL.split('@')[1]||'example.com')}"></label></div>
      <div class="row"><label>Role<select name="role">${roleOpts('admin')}</select></label>${topNow()?`<label>Company<select name="side">${SIDES.map(k=>`<option value="${k}" ${k===SIDE?'selected':''}>${k}</option>`).join('')}</select></label>`:''}<label style="display:flex;gap:8px;align-items:center;flex-direction:row;margin-top:22px"><input type="checkbox" name="send_link" style="width:auto" checked> Email them a setup link now</label></div>
      <div><button class="btn primary" type="submit">Add team member</button></div></form></div></div>
    <div class="panel" data-owner><header><h3>Make an existing login a team member</h3></header><div class="body"><form class="stack" id="proF">
      <div class="row"><label>Investor${pick('promote','profile_id',investors.filter(u=>!isStaff(u.role)&&u.email).map(u=>({v:u.id,l:investorLabel(u)})))}</label><label>Role<select name="role">${roleOpts('viewer')}</select></label></div>
      <div><button class="btn" type="submit">Add to the team</button></div></form>
      <p class="small muted" style="margin:12px 0 0">They keep their own positions and also see every investor. To shut someone out completely, block them under Investors.</p></div></div>`;
    after=()=>{ v.querySelectorAll('[data-sendlink]').forEach(b=>b.onclick=()=>{ const u=byId[b.dataset.sendlink]; confirmDo(`Email a setup link to ${u.email}? Their current password stops working and they choose a new one, with new security questions, when they open the link.`,async()=>{ await api.sendLink(u.id); toast('Setup link sent.'); }); });
      v.querySelectorAll('[data-roleas]').forEach(b=>b.onclick=()=>{ S.roleAs=b.dataset.roleas; S.roleAsName=b.dataset.roleasName||null; S._shell=null; go('adminhome'); });
      F('#proF',async fd=>{ if(!fd.get('profile_id')) throw new Error('Choose someone'); const u=byId[fd.get('profile_id')]; const role=fd.get('role'); if(!confirm(`Make ${u.full_name||u.email} a team member (${ROLE_LABEL[role]})? They will see every investor.`)) return; await api.setRole(u.id,role); toast(`${ROLE_LABEL[role]} access granted.`); go('admin',{tab}); });
      F('#admF',async fd=>{ const email=String(fd.get('email')||'').trim().toLowerCase(); const role=fd.get('role'); const r=await api.createLogin({email,full_name:fd.get('full_name'),role,send_link:!!fd.get('send_link'),...(topNow()?{side:SIDES.includes(fd.get('side'))?fd.get('side'):SIDE}:{})});   /* only a top owner names the company; anyone else adds to their own */ toast(r.sent?`${ROLE_LABEL[role]} added and a setup link emailed to ${email}.`:`${ROLE_LABEL[role]} added: ${email}.`); go('admin',{tab}); });
      v.querySelectorAll('[data-setrole]').forEach(sel=>sel.onchange=async()=>{ const u=byId[sel.dataset.setrole]; const n=u.full_name||u.email; const role=sel.value; const back=()=>setTimeout(()=>{ if(sel.isConnected) sel.value=isTop(u)?'top':u.role; },0);
        if(role==='top'){ back(); confirmDo(`Make ${n} a top owner?\n\nA top owner is an owner of both companies, NWC and Kestrel: they see and change every investor of both, and can make or remove top owners. The change is logged with your name.`,async()=>{ await api.setTopOwner(u.id,true); DATA.clear(); toast(`${n} is now a top owner.`); go('admin',{tab}); }); return; }
        if(isTop(u)){ back(); const self=u.id===S.user.id;
          const side=await confirmDanger({title:`${n}: ${ROLE_LABEL[role]} instead of top owner?`,button:'Change role',word:null,warning:'The change is logged with your name.',choose:{label:'Company',options:SIDES.map(k=>({v:k,l:k})),value:SIDE},
            summary:[`They become ${ROLE_LABEL[role]} of the one company you choose below.`,'They no longer see the other company\'s investors, and can no longer make or remove top owners.',...(self?['This is you: the top-owner choices close for you at once.'+(SIDES.length>1?' If you choose the other company, you sign in on its site from then on.':'')]:[])]});
          if(!side) return;
          try{ await api.setTopOwner(u.id,false,side); if(role!=='owner') await api.setRole(u.id,role); }catch(e){ toast('Error: '+(e.message||e)); DATA.clear(); go('admin',{tab}); return; }
          DATA.clear(); toast(`${n} is now ${ROLE_LABEL[role]} of ${side}.`);
          if(self){ try{ S.user=await loadUser(); S._shell=null; }catch(e){ location.reload(); return; } go('adminhome'); return; } go('admin',{tab}); return; }
        confirmDo(`Change ${n} to ${ROLE_LABEL[role]}?`,async()=>{ await api.setRole(u.id,role); toast('Role changed.'); go('admin',{tab}); }); back(); });
      v.querySelectorAll('[data-delteam]').forEach(b=>b.onclick=async()=>{ const u=byId[b.dataset.delteam]; const word=(u.full_name||u.email||'').trim(); const what=isTop(u)?'Top owner':ROLE_LABEL[u.role];
        const ok=await confirmDanger({title:`Delete ${word} from the team?`,word,button:'Delete team member',warning:'This cannot be undone. The delete is logged with your name.',
          summary:[`Role: ${what}${isTop(u)?' (both companies)':u.sponsor?' of '+u.sponsor:''}`,u.auth_user_id?'Their login is deleted too: they can no longer sign in.':'They have no login yet.','Their record is removed. To let them back in, add them again under Add a team member.',...(isTop(u)?[`Top owners left after this: ${tops.length-1}`]:[])]});
        if(!ok) return; b.disabled=true; try{ await api.deleteTeamMember(u.id); DATA.clear(); toast(`${word} deleted from the team.`); go('admin',{tab}); }catch(e){ b.disabled=false; toast('Error: '+(e.message||e)); } });
      v.querySelectorAll('[data-demote]').forEach(b=>b.onclick=()=>{ const u=byId[b.dataset.demote]; confirmDo(`Remove ${u.full_name||u.email} from the team? They become an ordinary investor login.`,async()=>{ await api.setRole(u.id,'investor'); toast('Now an investor.'); go('admin',{tab}); }); }); };

  }

  /* Investments: status, description, NOI per period */
  if(tab==='assets'){
    const metrics=await api.metrics(); const d=await adminData(); const sel=P.newInv?null:(P.inv||invs[0]?.id); const i=INV[sel]||{};
    const ms=metrics.filter(m=>m.investment_id===sel); const selCls=classes.filter(c=>c.investment_id===sel).sort((a,b)=>(a.sort_order||0)-(b.sort_order||0)||a.name.localeCompare(b.name));
    const holdersOf=cid=>d.rows.filter(b=>b.share_class_id===cid).length;
    const selRows=d.rows.filter(b=>b.investment_id===sel);
    const canView=effRole()==='owner'&&!S.roleAs&&(isTop(S.user)||i.host===viewSide());   /* as sharing: an owner of the host company, or a top owner */
    const vlog=sel?await api.dealViewLog(sel):[];
    body=`${P.newInv?`<div class="panel" data-owner><header><h3>Add an investment</h3><button class="btn sm" data-sel="${esc(invs[0]?.id||'')}">Cancel</button></header><div class="body"><form class="stack" id="newInvF">
      <div class="row"><label>Name<input name="name" required placeholder="e.g. Harbor Point"></label><label>Kind<select name="kind">${opts(['property','fund'])}</select></label></div>
      <div class="row"><label>Status<select name="status">${opts(STATUSES)}</select></label><label>Location<input name="market" placeholder="City, ST"></label></div>
      <div class="row"><label>Units (property)<input name="units" type="number" min="0"></label><label>Acquired on<input name="acquired_on" type="date"></label></div>
      <label>Description (shown to investors)<textarea name="description" rows="2"></textarea></label>
      <div class="row"><label>Sort order<input name="sort_order" type="number" value="${invs.length+1}"></label><div></div></div>
      <p class="small muted" style="margin:0">After saving, add its share classes below; positions and documents can then be attached to it.</p>
      <div><button class="btn primary" type="submit">Create investment</button></div></form></div></div>`:''}
    <div class="panel"><header><h2>Investments (${invs.length})</h2>${P.newInv?'':'<button class="btn sm primary" data-newinv="1" data-owner>Add an investment</button>'}</header><div class="tablewrap"><table><thead><tr><th>Investment</th><th>Status</th><th>Location</th><th class="r">Units</th><th>Latest NOI</th><th></th></tr></thead><tbody>
      ${invs.map(x=>{const m=latestMetric(metrics,x.id);return `<tr class="${x.id===sel?'total':''}"><td><b>${esc(x.name)}</b>${x.external_name&&x.external_name!==x.name?`<div class="small muted">${esc(x.external_name)}</div>`:''}</td><td>${statusPill(x.status)} ${dealPills(x)}</td><td>${esc(x.market||'')}</td><td class="r num">${x.units??''}</td><td class="num">${m?fmt.usd(m.noi)+' <span class="small muted">'+esc(m.period)+'</span>':'<span class="muted">—</span>'}</td><td><div class="acts"><button class="btn sm" data-sel="${x.id}">Edit</button></div></td></tr>`}).join('')}
    </tbody></table></div></div>
    ${sel?`<div class="grid2">
    <div class="panel"><header><h3>${esc(i.name)}</h3></header><div class="body"><form class="stack" id="invF">
      <div class="row"><label>Status (set by hand)<select name="status">${opts(STATUSES,i.status)}</select></label><label>Kind<select name="kind">${opts(['property','fund'],i.kind)}</select></label></div>
      <div class="row"><label>Location<input name="market" value="${esc(i.market||'')}"></label><label>Units (property)<input name="units" type="number" value="${i.units??''}"></label></div>
      <div class="row"><label>Acquired on<input name="acquired_on" type="date" value="${i.acquired_on||''}"></label><label>Sort order<input name="sort_order" type="number" value="${i.sort_order??0}"></label></div>
      <label>Description (shown to investors)<textarea name="description" rows="3">${esc(i.description||'')}</textarea></label>
      ${i.kind==='fund'?`<label>Fund invests in the other deals as this entity (look-through)${pick('fundEnt','fund_entity_id',entities.filter(e=>/fund|llc|lp/i.test(e.name)).map(e=>({v:e.id,l:e.name+' — '+(byId[e.investor_id]?.full_name||'')})),{sel:i.fund_entity_id||'',blank:'Not linked (LPs see the fund only)',required:false})}</label>`:''}
      <div><button class="btn primary" type="submit">Save</button></div></form></div></div>
    <div class="panel" id="viewPanel"><header><h3>What investors see</h3>${viewPill(i)||'<span class="pill good" data-view-pill>Investors see: Full</span>'}</header><div class="body">
      <ul class="small" style="margin:0 0 10px;padding-left:18px"><li><b>Full</b>: everything, as usual.</li><li><b>Amount invested only</b>: the deal's name and the money they paid in. No distributions, returns, documents, posts or capital calls.</li><li><b>Hidden</b>: nothing of this deal.</li></ul>
      <p class="small muted" style="margin:0 0 10px">One setting for the whole deal, for both companies' investors. The team always sees everything. Nothing is deleted: back to Full shows everything again at once.</p>
      ${canView?`<form id="viewF" class="toolbar" data-owner><select name="view" aria-label="Investors see">${VIEW_LEVELS.map(([k,l])=>`<option value="${k}" ${k===viewOf(i)?'selected':''}>${l}</option>`).join('')}</select><button class="btn" type="submit">Change…</button></form>`:`<p class="small" data-view-ro style="margin:0">Only an owner of ${esc(i.host||'the host company')} can change this.</p>`}
      ${vlog.length?`<div class="tablewrap" style="margin-top:12px"><table id="viewLog"><thead><tr><th>When</th><th>From</th><th>To</th><th>By</th></tr></thead><tbody>${vlog.map(l=>`<tr><td>${fmt.date(String(l.at).slice(0,10))}</td><td>${VIEW_LABEL[l.from_view]||esc(l.from_view)}</td><td><b>${VIEW_LABEL[l.to_view]||esc(l.to_view)}</b></td><td>${esc(l.by_profile?(byId[l.by_profile]?.full_name||'A team member'):'Database administrator')}</td></tr>`).join('')}</tbody></table></div>`:''}
    </div></div>
    <div class="panel"><header><h3>NOI by period</h3><span class="small muted">Shown on the investment page (latest period)</span></header>
      <div class="tablewrap"><table><thead><tr><th>Period</th><th>Period end</th><th class="r">NOI</th><th class="r">Occupancy</th><th></th></tr></thead><tbody>${ms.map(m=>`<tr><td>${esc(m.period)}</td><td>${fmt.date(m.period_end)}</td><td class="r num">${fmt.usd(m.noi)}</td><td class="r num">${fmt.pct(m.occupancy_pct)}</td><td><div class="acts"><button class="btn sm danger" data-mdel="${m.id}">Delete</button></div></td></tr>`).join('')||'<tr><td colspan="5" class="empty">No NOI entered yet.</td></tr>'}</tbody></table></div>
      <div class="body"><form class="stack" id="noiF"><div class="row"><label>Period label<input name="period" required placeholder="Q3 2026"></label><label>Period end<input name="period_end" type="date" required></label></div>
      <div class="row"><label>NOI ($)<input name="noi" type="number" step="0.01" required></label><label>Occupancy %<input name="occupancy_pct" type="number" step="0.1"></label></div>
      <label>Note<input name="note" placeholder="Optional, e.g. source report"></label><div><button class="btn primary" type="submit">Add / update period</button></div></form></div></div>
    </div>
    <div class="grid2">
    <div class="panel" id="clsPanel"><header><h3>Share classes (${selCls.length})</h3><span class="small muted">A position belongs to a class; classes with positions cannot be deleted</span></header>
      <div class="tablewrap"><table><thead><tr><th>Class</th><th class="r">Pref %</th><th class="r">Unit price</th><th>1031</th><th class="r">Holders</th><th></th></tr></thead><tbody>${selCls.map(c=>`<tr><td><b>${esc(c.name)}</b></td><td class="r num">${c.pref_rate!=null?fmt.pct(c.pref_rate):'—'}</td><td class="r num">${c.unit_price!=null?fmt.usd(c.unit_price):'—'}</td><td>${c.is_1031?'<span class="pill brass">1031</span>':''}</td><td class="r num">${holdersOf(c.id)}</td><td><div class="acts"><button class="btn sm danger" data-cdel="${c.id}" ${holdersOf(c.id)?'disabled title="Positions use this class"':''}>Delete</button></div></td></tr>`).join('')||'<tr><td colspan="6" class="empty">No classes yet. Add one below before adding positions.</td></tr>'}</tbody></table></div>
      <div class="body"><form class="stack" id="clsF"><div class="row"><label>Class name<input name="name" required placeholder="Class A"></label><label>Preferred return %<input name="pref_rate" type="number" step="0.01" min="0"></label></div>
      <div class="row"><label>Unit price ($)<input name="unit_price" type="number" step="0.01" min="0"></label><label style="display:flex;gap:8px;align-items:center;margin-top:22px"><input type="checkbox" name="is_1031" style="width:auto"> 1031 exchange class</label></div>
      <div><button class="btn" type="submit">Add class</button></div></form></div></div>
    <div class="panel" id="dzPanel" data-owner><header><h3>Danger zone</h3></header><div class="body">
      <p class="small muted" style="margin:0 0 10px">Deleting <b>${esc(i.name)}</b> removes its ${selRows.length} position${selRows.length===1?'':'s'} (${new Set(selRows.map(b=>b.investor_id)).size} investors), ${sum(selRows,b=>b.n_txns)} ledger rows, ${selCls.length} class${selCls.length===1?'':'es'}, ${d.docs.filter(z=>z.investment_id===sel).length} document${d.docs.filter(z=>z.investment_id===sel).length===1?'':'s'} and their files, NOI entries, updates and capital calls. Investors stop seeing it immediately. There is no undo.</p>
      <button class="btn danger" id="delInv" type="button">Delete this investment…</button></div></div>
    </div>`:''}`;
    after=()=>{ v.querySelectorAll('[data-sel]').forEach(b=>b.onclick=()=>go('admin',{tab,inv:b.dataset.sel}));
      const ni=v.querySelector('[data-newinv]'); if(ni) ni.onclick=()=>go('admin',{tab,newInv:1});
      F('#newInvF',async fd=>{ const name=fd.get('name').trim(); if(!name) throw new Error('Name is required.'); if(invs.some(x=>x.name.toLowerCase()===name.toLowerCase())) throw new Error('An investment with that name already exists.');
        const created=await api.addInvestment({name,kind:fd.get('kind'),status:fd.get('status'),market:fd.get('market')||null,units:num(fd.get('units')),acquired_on:fd.get('acquired_on')||null,description:fd.get('description')||null,sort_order:num(fd.get('sort_order'))||0}); toast(`${name} created. Add its share classes.`); go('admin',{tab,inv:created.id}); });
      F('#clsF',async fd=>{ const name=fd.get('name').trim(); if(!name) throw new Error('Class name is required.'); await api.addClass({investment_id:sel,name,pref_rate:num(fd.get('pref_rate')),unit_price:num(fd.get('unit_price')),is_1031:!!fd.get('is_1031'),sort_order:selCls.length}); toast('Class added.'); go('admin',{tab,inv:sel}); });
      v.querySelectorAll('[data-cdel]').forEach(b=>b.onclick=()=>confirmDo(`Delete class "${CLS[b.dataset.cdel]?.name||''}"?`,async()=>{ await api.deleteClass(b.dataset.cdel); toast('Class deleted.'); go('admin',{tab,inv:sel}); }));
      const di=v.querySelector('#delInv'); if(di) di.onclick=async()=>{ const calls=(await api.capitalCalls()).filter(c=>c.investment_id===sel).length;
        const ok=await confirmDanger({title:`Delete ${i.name}?`,word:i.name,button:'Delete investment',note:i.kind==='fund'?'This is a fund: its LPs lose their fund position and the look-through.':'',
          summary:[`${selRows.length} position${selRows.length===1?'':'s'} held by ${new Set(selRows.map(b=>b.investor_id)).size} investor${new Set(selRows.map(b=>b.investor_id)).size===1?'':'s'}`,`${sum(selRows,b=>b.n_txns)} ledger rows (contributions, distributions, adjustments)`,`${selCls.length} share class${selCls.length===1?'':'es'}`,`${d.docs.filter(z=>z.investment_id===sel).length} document${d.docs.filter(z=>z.investment_id===sel).length===1?'':'s'}, with their files`,`${ms.length} NOI entr${ms.length===1?'y':'ies'}, ${d.updates.filter(u=>u.investment_id===sel).length} update${d.updates.filter(u=>u.investment_id===sel).length===1?'':'s'}, ${calls} capital call${calls===1?'':'s'}`]});
        if(!ok) return; di.disabled=true; try{ const r=await api.deleteInvestment(sel); toast(`${i.name} deleted${r&&r.positions!=null?` (${r.positions} position${r.positions===1?'':'s'}, ${r.documents} file${r.documents===1?'':'s'})`:''}.`); go('admin',{tab}); }catch(err){ di.disabled=false; toast('Error: '+(err.message||err)); } };
      F('#invF',async fd=>{ const f={status:fd.get('status'),kind:fd.get('kind'),market:fd.get('market')||null,units:num(fd.get('units')),acquired_on:fd.get('acquired_on')||null,sort_order:num(fd.get('sort_order'))||0,description:fd.get('description')||null}; if(fd.has('fund_entity_id')) f.fund_entity_id=fd.get('fund_entity_id')||null; await api.saveInvestment(sel,f); toast('Investment saved.'); go('admin',{tab,inv:sel}); });
      F('#viewF',async fd=>{ const to=fd.get('view'); if(to===viewOf(i)){ toast('That is already the setting.'); return; } const nd=d.docs.filter(z=>z.investment_id===sel).length, np=selRows.length;
        const ok=to==='full'?confirm(`Show ${i.name} in full to its investors again?\n\nThey see everything of this deal again at once: positions, distributions, documents, posts and capital calls.`)
          :await confirmDanger({title:`${to==='hidden'?'Hide':'Limit'} ${i.name} for investors?`,word:i.name,button:to==='hidden'?'Hide the deal':'Show the amount only',warning:'Nothing is deleted. You can switch back to Full at any time.',
            summary:[to==='hidden'?'Investors no longer see this deal at all.':'Investors see only the deal name and the money they paid in.',`It applies to every investor of the deal, in both companies. Here: ${np} position${np===1?'':'s'} and ${nd} document${nd===1?'':'s'}.`,'No distributions, returns, documents (K-1s included), posts or capital calls of this deal, on screen, in statements or by download.','The team keeps seeing everything. The change is logged with your name.']});
        if(!ok) return; await api.setDealView(sel,to); toast(`Investors now see: ${VIEW_LABEL[to]}.`); go('admin',{tab,inv:sel}); });
      F('#noiF',async fd=>{ await api.saveMetric({investment_id:sel,period:fd.get('period').trim(),period_end:fd.get('period_end'),noi:num(fd.get('noi')),occupancy_pct:num(fd.get('occupancy_pct')),note:fd.get('note')||null}); toast('NOI saved.'); go('admin',{tab,inv:sel}); });
      v.querySelectorAll('[data-mdel]').forEach(b=>b.onclick=()=>confirmDo('Delete this NOI period?',async()=>{ await api.deleteMetric(b.dataset.mdel); go('admin',{tab,inv:sel}); })); };
  }

  if(tab==='assets'){ const ready=after; after=()=>{ ready(); lockHosted(v,INV[P.newInv?'':(P.inv||invs[0]?.id)]); if(P.focus==='view') requestAnimationFrame(()=>v.querySelector('#viewPanel')?.scrollIntoView({block:'start'})); }; }   /* a deal another company hosts is read-only here */

  /* Positions: ledger-backed (read-only here) and manual (add, edit, delete) */
  if(tab==='positions'){
    const bals=(await api.balances()).map(joinBal); const raw=by(await api.rawPositions(),'id');
    const inv=P.inv||'all', q=norm(P.q||'');
    const rows=bals.filter(b=>(inv==='all'||b.investment_id===inv)&&(!q||norm(positionLabel(b)+' '+(b.investor?.email||'')).includes(q)));
    const ed=P.edit?raw[P.edit]:null; const edb=ed?bals.find(b=>b.position_id===ed.id):null;
    body=`<div class="panel"><header><h2>Positions (${rows.length}${rows.length!==bals.length?' of '+bals.length:''})</h2>
      <div class="toolbar"><select id="pInv"><option value="all">All investments</option>${invOpts(inv)}</select><input type="search" id="pQ" data-filter="#posTbl" placeholder="Type to filter" value="${esc(P.q||'')}"><button class="btn sm" id="csvP">Download CSV</button></div></header>
      <div class="body small muted" style="border-bottom:1px solid var(--line)">Figures come from the ledger. Positions loaded from Ledgerly are corrected by re-running <span class="num">nwc_admin.py activity</span> with a fresh export; only manual positions (test data, deals without a ledger) are edited here.</div>
      <div class="tablewrap tall"><table class="sortable" id="posTbl"><thead><tr><th>Investor</th><th>Entity</th><th>Investment</th><th>Class</th><th class="r">Units</th><th class="r">Contributed</th><th class="r">Distributed</th><th class="r">Own %</th><th></th></tr></thead><tbody>
      ${rows.slice(0,500).map(b=>`<tr><td><b>${esc(b.investor?.full_name||'')}</b><div class="small muted">${esc(b.investor?.email||'')}</div></td><td>${esc(b.entity_name||'')}</td><td>${esc(b.investment?.name||'')}</td><td class="small">${esc(b.class_name||'')}</td><td class="r num">${fmt.units(b.units)}</td><td class="r num">${fmt.usd2(b.contributed)}</td><td class="r num">${fmt.usd2(b.distributed)}</td><td class="r num">${b.ownership_pct==null?'—':Number(b.ownership_pct).toFixed(4)}</td><td>${b.n_txns>0&&b.share_class_id?'<span class="pill small">ledger</span>':`<div class="acts"><button class="btn sm" data-edit="${b.position_id}">Edit</button><button class="btn sm danger" data-del="${b.position_id}">Delete</button></div>`}</td></tr>`).join('')||'<tr><td colspan="10" class="empty">No positions.</td></tr>'}
      ${rows.length?`<tr class="total"><td colspan="5">Total (tie to Ledgerly → Project → Overview)</td><td class="r num">${fmt.usd2(sum(rows,b=>b.contributed))}</td><td class="r num">${fmt.usd2(sum(rows,b=>b.distributed))}</td><td colspan="2"></td></tr>`:''}
      </tbody></table></div>${rows.length>500?'<div class="body small muted">Showing 500 — filter to narrow.</div>':''}</div>
    <div class="panel" id="posPanel"><header><h3>${ed?'Edit manual position':'Add a manual position'}</h3>${ed?'<button class="btn sm" id="cancelEdit">Cancel</button>':''}</header><div class="body"><form class="stack" id="posF">
      ${ed?`<p class="small muted" style="margin:0">${esc(positionLabel(edb||{}))}</p>`:`<div class="row"><label>Investor${pick('posInvestor','investor_id',lpItems)}</label><label>Investment<select name="investment_id">${invOpts()}</select></label></div>`}
      <div class="row"><label>Investing entity (text)<input name="entity_name" value="${esc(ed?.entity_name||'')}" placeholder="e.g. Reyes Family Trust"></label><label>Share class (text)<input name="share_class" value="${esc(ed?ed.share_class||'':'Class A')}"></label></div>
      <div class="row"><label>Committed ($)<input name="committed" type="number" step="0.01" required value="${ed?ed.committed:''}"></label><label>Contributed ($)<input name="contributed" type="number" step="0.01" required value="${ed?ed.contributed:''}"></label></div>
      <div class="row"><label>Units<input name="units" type="number" step="0.0001" value="${ed?.units??''}"></label><label>Ownership %<input name="ownership_pct" type="number" step="0.0001" value="${ed?.ownership_pct??''}"></label></div>
      <label>Invested on<input name="invested_on" type="date" value="${ed?ed.invested_on||'':todayISO()}"></label>
      <div><button class="btn primary" type="submit">${ed?'Save changes':'Add position'}</button></div></form></div></div>`;
    after=()=>{
      v.querySelector('#pInv').onchange=e=>go('admin',{tab,inv:e.target.value,q:v.querySelector('#pQ').value});
      v.querySelector('#csvP').onclick=()=>downloadCSV('positions',['Investor','Email','Entity','Deal','Class','Units','Contributed','Distributed','Ownership %'],rows.map(b=>[b.investor?.full_name,b.investor?.email||'',b.entity_name,b.investment?.name,b.class_name,b.units,n2(b.contributed),n2(b.distributed),b.ownership_pct]));
      v.querySelectorAll('[data-edit]').forEach(b=>b.onclick=()=>{ go('admin',{tab,inv,q:P.q,edit:b.dataset.edit}); setTimeout(()=>document.getElementById('posPanel')?.scrollIntoView(),50); });
      v.querySelectorAll('[data-del]').forEach(b=>b.onclick=()=>{ const p=bals.find(x=>x.position_id===b.dataset.del); confirmDo(`Delete this position and ALL of its activity?\n\n${positionLabel(p)}\n\nThis cannot be undone.`,async()=>{ await api.deletePosition(p.position_id); toast('Position deleted.'); go('admin',{tab,inv,q:P.q}); }); });
      const c=v.querySelector('#cancelEdit'); if(c) c.onclick=()=>go('admin',{tab,inv,q:P.q});
      F('#posF',async fd=>{ const rec={entity_name:fd.get('entity_name')||null,share_class:fd.get('share_class')||null,committed:num(fd.get('committed')),contributed:num(fd.get('contributed')),units:num(fd.get('units')),ownership_pct:num(fd.get('ownership_pct')),invested_on:fd.get('invested_on')||null};
        if(ed){ await api.updatePosition(ed.id,rec); toast('Position updated.'); }
        else { if(!fd.get('investor_id')) throw new Error('Choose an investor'); await api.addPosition({...rec,investor_id:fd.get('investor_id'),investment_id:fd.get('investment_id')}); toast('Position added.'); }
        go('admin',{tab,inv,q:P.q}); });
    };
  }

  /* Log distribution → Dividend rows in the ledger. Pro-rata by units within a class (pref), or by contributed. */
  /* Capital calls: issue a call per deal (amount per position from a basis), track who has paid, record receipts in the ledger */
  let callsBody='', callsAfter=()=>{};
  if(tab==='transactions'){
    const d=await adminData(); const calls=await api.capitalCalls(); const R=by(d.rows,'position_id');
    /* the other company's lines of a call on a shared deal, as this company may see them: masked rows or one total per call */
    const osBy={}; for(const id of new Set(calls.map(c=>c.investment_id))){ const x=INV[id]; if(x&&x.shared) osBy[id]=await otherSide(x); }
    const otherLines=c=>((osBy[c.investment_id]||{}).calls||[]).filter(k=>k.call_id===c.id);
    const noCommit=d.rows.filter(b=>!(Number(b.committed)>0)&&Number(b.contributed)>0).length;
    const dr=P.cdraft||null; const BASES=[['pct_commit','% of commitment'],['pct_unfunded','% of unfunded commitment'],['per_position','Same $ for every position'],['total_units','Total $ split by units'],['total_capital','Total $ split by contributed capital']];
    /* the preview is a dry run on the server: the amount for every holder of the deal, both companies, nothing written.
       This company's lines come back one by one, the other company's part as a count and a total. */
    let preview=null, pvErr='';
    if(dr&&!P.nopreview){ try{ const r=await api.previewCapitalCall(dr); const part=splitAnswer(r,id=>!!R[id]); preview={r,part,other:part.other.positions?otherOf(INV[dr.investment_id]):'',items:part.lines.map(l=>({position_id:l.position_id,amount_due:Number(l.amount),b:R[l.position_id]}))}; }catch(err){ pvErr=err.message||String(err); } }
    const docsFor=inv=>d.docs.filter(x=>x.investment_id===inv);
    const formInv=dr?.investment_id||invs[0]?.id;
    const nextClassName=inv=>{ const n=classes.filter(c=>c.investment_id===inv).length; const letter=String.fromCharCode(65+Math.min(n,25)); const now=new Date(); return `Class ${letter}1- ${INV[inv]?.name||''} Capital Call ${now.toLocaleString('en-US',{month:'short'})} ${now.getFullYear()}`; };
    const STATUS={awaiting:['Awaiting response',''],opted_in:['Opted in — awaiting funds','warn'],partial:['Partially received','warn'],received:['Funds received','good'],declined:['Declined','']};
    const outOf=i=>Math.max(Number(i.amount_due)-Number(i.received_amount||0),0);
    const statusPillCC=(i,c)=>{ const [l,cls]=STATUS[i.status]||[i.status,'']; const over=(i.status==='opted_in'||i.status==='partial')&&c.due_date<todayISO(); const extra=i.status==='partial'?` — ${fmt.usd2(outOf(i))} outstanding`:i.status==='received'&&i.received_on?' '+fmt.date(i.received_on):''; return `<span class="pill ${cls}">${l}${esc(extra)}</span>${over?' <span class="pill bad">Overdue</span>':''}`; };
    const stF=P.status||'all';
    callsBody=`<h2 class="sect" id="ccPanel">Capital calls</h2><div class="grid2">
      <div class="panel"><header><h3>Issue a capital call</h3></header><div class="body"><form class="stack" id="ccF">
        <div class="row"><label>Investment<select name="investment_id" id="ccInv">${invOpts(formInv)}</select></label><label>Share class billed<select name="cls" id="ccCls"><option value="all">All classes</option>${classes.filter(c=>c.investment_id===formInv).map(c=>`<option value="${c.id}" ${dr?.cls===c.id?'selected':''}>${esc(c.name)}</option>`).join('')}</select></label></div>
        <label>Title<input name="title" required value="${esc(dr?.title||'')}" placeholder="e.g. Capital call 3 — Q4 2026"></label>
        <div class="row"><label>Call date<input name="call_date" type="date" required value="${esc(dr?.call_date||todayISO())}"></label><label>Due date<input name="due_date" type="date" required value="${esc(dr?.due_date||'')}"></label></div>
        <div class="row"><label>Amount per position<select name="basis">${BASES.map(([k,l])=>`<option value="${k}" ${(dr?.basis||'pct_unfunded')===k?'selected':''}>${l}</option>`).join('')}</select></label><label>Value (% or $)<input name="value" type="number" step="0.01" min="0" required value="${esc(dr?.value||'')}"></label></div>
        <label style="display:flex;gap:8px;align-items:center;flex-direction:row"><input type="checkbox" name="new_class" id="ccNewCls" style="width:auto" ${dr?.new_class?'checked':''}> Create a new share class for this call</label>
        <div id="ccClsFields" class="stack" ${dr?.new_class?'':'hidden'}><div class="row"><label>Class name<input name="class_name" value="${esc(dr?.class_name||nextClassName(formInv))}"></label><label>Unit price ($)<input name="unit_price" type="number" step="0.01" min="0" value="${esc(dr?.unit_price||'')}"></label></div><label style="max-width:220px">Preferred return %<input name="pref_rate" type="number" step="0.01" min="0" value="${esc(dr?.pref_rate||'')}"></label><p class="small muted" style="margin:0">Money received for this call is booked into the new class (units = amount ÷ unit price); the investor's existing position is unchanged.</p></div>
        <label>Notice document (optional; upload it under Documents first)<select name="document_id"><option value="">None</option>${docsFor(formInv).map(x=>`<option value="${x.id}" ${dr?.document_id===x.id?'selected':''}>${esc(x.title)}</option>`).join('')}</select></label>
        <label>Note shown to investors<textarea name="note" rows="2">${esc(dr?.note||'')}</textarea></label>
        <div class="toolbar"><button class="btn primary" type="submit">Preview</button>${noCommit?`<button class="btn" type="button" id="ccCommit">Set committed = contributed for ${noCommit} positions</button>`:''}</div>
        <p class="small muted" style="margin:0">Investors are asked to opt in or decline the moment the call is issued. Opting in changes no figures; recording a receipt below posts the money, units and ownership in one step.</p>
      </form></div></div>
      <div class="panel"><header><h3>${preview?`Preview: ${preview.r.positions} positions, ${fmt.usd2(preview.r.total)} total${dr.new_class?` · new class "${esc(dr.class_name)}"`:''}`:'Preview'}</h3>${preview?`<button class="btn primary sm" id="ccIssue">Issue call to ${preview.r.positions} positions</button>`:''}</header>
        ${preview&&preview.other?`<div class="body" style="padding-bottom:0"><div class="note small" id="ccWhole">This call is for the <b>whole deal, both companies</b>: ${preview.part.own.positions} ${esc(viewSide()||'')} position${preview.part.own.positions===1?'':'s'} for ${fmt.usd2(preview.part.own.amount)} and ${preview.part.other.positions} ${esc(preview.other)} position${preview.part.other.positions===1?'':'s'} for ${fmt.usd2(preview.part.other.amount)}.</div></div>`:''}
        ${preview?`<div class="tablewrap tall"><table class="sortable"><thead><tr><th>Investor</th><th>Entity · class</th><th class="r">Committed</th><th class="r">Unfunded</th><th class="r">Amount due</th></tr></thead><tbody>
          ${preview.items.map(({b,amount_due})=>`<tr><td><b>${esc(b.investor?.full_name||'')}</b></td><td>${esc(b.entity_name||'')}${b.class_name?' · '+esc(b.class_name):''}</td><td class="r num">${fmt.usd(b.committed)}</td><td class="r num">${fmt.usd(Math.max(Number(b.committed)-Number(b.contributed),0))}</td><td class="r num"><b>${fmt.usd2(amount_due)}</b></td></tr>`).join('')}${preview.other?`<tr class="total" id="ccOtherRow"><td colspan="4"><b>${esc(preview.other)} holders</b> <span class="small muted">${preview.part.other.positions} position${preview.part.other.positions===1?'':'s'}; names stay with the ${esc(preview.other)} team</span></td><td class="r num"><b>${fmt.usd2(preview.part.other.amount)}</b></td></tr>`:''}
        </tbody></table></div>`:pvErr?`<div class="body"><div class="note" id="ccErr">${esc(pvErr)}</div></div>`:'<div class="empty">Fill in the form and choose Preview. Nothing is sent to investors until you issue the call.</div>'}</div>
    </div>
    <div class="panel"><header><h2>Capital call tracker (${calls.length} call${calls.length===1?'':'s'})</h2><div class="toolbar"><select id="ccStatus" aria-label="Filter by status">${[['all','All statuses'],['awaiting','Awaiting response'],['opted_in','Opted in — awaiting funds'],['partial','Partially received'],['received','Funds received'],['declined','Declined']].map(([k,l])=>`<option value="${k}" ${k===stF?'selected':''}>${l}</option>`).join('')}</select></div></header>
      ${calls.length?calls.map(c=>{ const its=c.items.map(i=>({...i,b:R[i.position_id]})).filter(i=>i.b); const of=k=>its.filter(i=>i.status===k);
        const ol=otherLines(c); const oName=ol.length?otherOf(INV[c.investment_id]):''; const olN=sum(ol,k=>k.lines); const olBusy=ol.some(k=>k.status?k.status!=='awaiting':Number(k.received_amount)>0);   /* the other company's lines: answered or paid ones keep the call from being deleted */
        const olRows=ol.filter(k=>!k.status||stF==='all'||k.status===stF).map(k=>`<tr data-otherline><td>${k.label?esc(k.label):`<b>${esc(oName)} holders</b>`}<div class="small muted">${k.label?'':`${k.lines} line${k.lines===1?'':'s'}, one total`}</div></td><td>${esc(k.class_name||'')}</td><td class="r num">${fmt.usd2(k.amount_due)}</td><td>${k.status?`<span class="pill ${(STATUS[k.status]||[])[1]||''}">${esc((STATUS[k.status]||[k.status])[0])}</span>`:'—'}</td><td>—</td><td>—</td><td class="r num">${Number(k.received_amount)?fmt.usd2(k.received_amount):'—'}</td><td class="small muted">Kept by the ${esc(oName)} team</td></tr>`).join('');
        const summary=`${of('opted_in').length} opted in · ${fmt.usd(sum(of('opted_in'),outOf)+sum(of('partial'),outOf))} awaiting funds · ${of('received').length} received · ${of('declined').length} declined · ${of('awaiting').length} no response${ol.length?` · ${oName}: ${olN} line${olN===1?'':'s'}, ${fmt.usd(sum(ol,k=>k.amount_due))} due, ${fmt.usd(sum(ol,k=>k.received_amount))} received`:''}`;
        const shown=its.filter(i=>stF==='all'||i.status===stF);
        return `<div class="body" style="border-top:1px solid var(--line)"><div class="pagehead"><div><h3>${esc(c.title)}</h3><p class="small">${esc(d.INV[c.investment_id]?.name||'')}${c.share_class_id?' · receipts booked into '+esc(CLS[c.share_class_id]?.name||'a new class'):''} · called ${fmt.date(c.call_date)} · due ${fmt.date(c.due_date)}${c.note?' · '+esc(c.note):''}</p><p class="small muted" style="margin-top:4px">${summary}</p></div><div class="toolbar"><button class="btn sm" data-callcsv="${c.id}">Download CSV</button>${its.some(i=>i.status!=='awaiting')||olBusy||!hostHere(INV[c.investment_id])?'':`<button class="btn sm" data-delcall="${c.id}" data-other="${esc(oName)}">Delete call</button>`}</div></div>
        <div class="tablewrap" style="margin-top:10px"><table class="sortable"><thead><tr><th>Investor</th><th>Entity · class</th><th class="r">Amount</th><th>Status</th><th>Responded on</th><th>Received on</th><th class="r">Received amount</th><th>Action</th></tr></thead><tbody>
        ${shown.map(i=>`<tr><td><b>${esc(i.b.investor?.full_name||'')}</b><div class="small muted">${esc(i.b.investor?.email||'')}</div></td><td>${esc(i.b.entity_name||'')}${i.b.class_name?' · '+esc(i.b.class_name):''}</td><td class="r num">${fmt.usd2(i.amount_due)}</td><td>${statusPillCC(i,c)}</td><td>${i.responded_at?fmt.date(String(i.responded_at).slice(0,10)):'—'}</td><td>${i.received_on?fmt.date(i.received_on):'—'}</td><td class="r num">${Number(i.received_amount)?fmt.usd2(i.received_amount):'—'}</td><td><div class="acts">${(i.status==='awaiting'||i.status==='declined')?`<button class="btn sm" data-respondfor="${i.id}|opted_in">Opted in</button>`:''}${(i.status==='awaiting'||i.status==='opted_in')?`<button class="btn sm" data-respondfor="${i.id}|declined">Declined</button>`:''}${i.status!=='declined'&&i.status!=='received'?`<button class="btn sm primary" data-receipt="${i.id}">Record receipt</button>`:''}${(i.status==='received'||i.status==='partial')&&i.paid_txn_id?`<button class="btn sm" data-undoreceipt="${i.paid_txn_id}">Undo last receipt</button>`:''}</div></td></tr>`).join('')+olRows||`<tr><td colspan="8" class="empty">No positions with this status.</td></tr>`}
        </tbody></table></div></div>`; }).join(''):'<div class="empty">No capital calls yet.</div>'}</div>`;
    callsAfter=()=>{
      const re=o=>go('admin',{tab:'transactions',focus:'calls',status:stF,...o});
      const draftOf=()=>{ const fd=new FormData(v.querySelector('#ccF')); return {investment_id:fd.get('investment_id'),cls:fd.get('cls'),title:fd.get('title'),call_date:fd.get('call_date'),due_date:fd.get('due_date'),basis:fd.get('basis'),value:fd.get('value'),note:fd.get('note'),document_id:fd.get('document_id'),new_class:!!fd.get('new_class'),class_name:fd.get('class_name'),unit_price:fd.get('unit_price'),pref_rate:fd.get('pref_rate')}; };
      v.querySelector('#ccInv').onchange=()=>re({cdraft:{...draftOf(),cls:'all',document_id:'',class_name:''},nopreview:true});
      const nc=v.querySelector('#ccNewCls'); if(nc) nc.onchange=()=>{ v.querySelector('#ccClsFields').hidden=!nc.checked; };
      F('#ccF',async fd=>{ const dft=draftOf(); if(dft.new_class){ if(!dft.class_name) throw new Error('Give the new class a name.'); if(!(Number(dft.unit_price)>0)) throw new Error('The new class needs a unit price, so units can be worked out from each wire.'); } re({cdraft:dft}); });
      /* one call on the server makes the new class (if any), the call and every holder's line together, or nothing */
      const iss=v.querySelector('#ccIssue'); if(iss) iss.onclick=()=>confirmDo(`Issue "${dr.title}" to ${preview.r.positions} positions for ${fmt.usd2(preview.r.total)}?${preview.other?` This is for the whole deal, both companies: ${preview.part.own.positions} ${viewSide()||''} and ${preview.part.other.positions} ${preview.other} positions.`:''}${dr.new_class?` A new share class "${dr.class_name}" is created first.`:''} Investors see it immediately and are asked to opt in or decline.`,async()=>{ await api.issueCapitalCall(dr); toast('Capital call issued.'); re({}); });
      const cm=v.querySelector('#ccCommit'); if(cm) cm.onclick=()=>confirmDo(`Set committed = contributed for ${noCommit} positions that have no commitment? Positions that already have one are not changed.`,async()=>{ const n=await api.setCommittedFromContributed(); toast(n+' positions updated.'); re({}); });
      v.querySelector('#ccStatus').onchange=e=>re({status:e.target.value});
      const findItem=id=>{ for(const c of calls){ const i=c.items.find(x=>x.id===id); if(i) return {i,c}; } };
      v.querySelectorAll('[data-respondfor]').forEach(b=>b.onclick=()=>{ const [id,st]=b.dataset.respondfor.split('|'); const {i,c}=findItem(id); const bal=R[i.position_id]; confirmDo(`Record that ${bal?.investor?.full_name||'this investor'} ${st==='opted_in'?'opted in to':'declined'} "${c.title}"? This changes no money figures.`,async()=>{ await api.respondCall(id,st); toast('Recorded.'); re({}); }); });
      v.querySelectorAll('[data-callcsv]').forEach(b=>b.onclick=()=>{ const c=calls.find(x=>x.id===b.dataset.callcsv); const its=c.items.map(i=>({...i,b:R[i.position_id]})).filter(i=>i.b); downloadCSV(`capital-call-${c.title.replace(/\W+/g,'_')}`,['Investor','Email','Entity','Class','Amount due','Status','Responded on','Received on','Received amount','Outstanding'],its.map(i=>[i.b.investor?.full_name||'',i.b.investor?.email||'',i.b.entity_name||'',i.b.class_name||'',n2(i.amount_due),STATUS[i.status]?.[0]||i.status,i.responded_at?String(i.responded_at).slice(0,10):'',i.received_on||'',n2(i.received_amount||0),n2(outOf(i))])); });
      v.querySelectorAll('[data-receipt]').forEach(b=>b.onclick=async()=>{ const {i,c}=findItem(b.dataset.receipt); const bal=R[i.position_id]; const cls=c.share_class_id?CLS[c.share_class_id]:d.C[bal.share_class_id]; const outstanding=outOf(i);
        const who=`${bal.investor?.full_name||''} · ${d.INV[c.investment_id]?.name||''} · ${cls?.name||bal.class_name||'no class'}`;
        const r=await formDialog({title:'Record receipt',intro:`${esc(c.title)} — ${fmt.usd2(i.amount_due)} due${Number(i.received_amount)?`, ${fmt.usd2(i.received_amount)} already received`:''}.`,fields:[['received_on','Date received','date',todayISO()],['amount','Amount received ($)','number',outstanding.toFixed(2)],['note','Note (optional)','text','']],button:'Confirm',
          preview:fd=>{ const amt=Number(fd.get('amount'))||0; const up=Number(cls?.unit_price)||0; const units=up>0?Math.round(amt/up*10000)/10000:0; const partial=amt<outstanding-0.005; const newPos=!!(c.share_class_id&&c.share_class_id!==bal.share_class_id);
            return `<b>What will change:</b> ${esc(who)}: contributed +${fmt.usd2(amt)}${up>0?`; units +${fmt.units(units)} (= ${fmt.usd2(amt)} ÷ ${fmt.usd2(up)} unit price)`:'; units unchanged (this class has no unit price)'}; ownership % recalculated for everyone in ${esc(cls?.name||'the class')}.${newPos?` A position in ${esc(cls?.name||'the new class')} is created for this investor.`:''}${partial?` <span class="pill warn">Partial — ${fmt.usd2(outstanding-amt)} stays outstanding</span>`:''} The entry appears in Ledger → History and can be undone there.`; }});
        if(!r) return; try{ const res=await api.recordReceipt(i.id,{received_on:r.get('received_on'),amount:Number(r.get('amount')),note:r.get('note')||null}); toast(res.status==='received'?'Funds received — ledger, position, units and ownership updated.':`Partial receipt recorded — ${fmt.usd2(res.outstanding)} outstanding.`); re({}); }catch(err){ toast('Error: '+(err.message||err)); } });
      v.querySelectorAll('[data-undoreceipt]').forEach(b=>b.onclick=()=>confirmDo('Undo this receipt? The ledger entry is removed, units and ownership % go back, and the status returns to "Opted in — awaiting funds" (or partial).',async()=>{ await api.undoReceipt(b.dataset.undoreceipt); toast('Receipt undone.'); re({}); }));
      v.querySelectorAll('[data-delcall]').forEach(b=>b.onclick=()=>confirmDo('Delete this capital call? Investors stop seeing it.'+(b.dataset.other?` The ${b.dataset.other} lines of this call go with it.`:''),async()=>{ await api.deleteCapitalCall(b.dataset.delcall); re({}); }));
      if(P.nopreview){ /* investment changed: keep the form, drop the preview */ }
    };
    if(P.nopreview) preview=null;
  }
  if(tab==='distribute'){
    const bals=(await api.balances()).map(joinBal); const inv=P.inv||invs[0]?.id;
    const cls=classes.filter(c=>c.investment_id===inv);
    const dealX=INV[inv]; const canPost=!dealX||hostHere(dealX); const oSide=dealX?otherOf(dealX):''; const BALS=by(bals,'position_id');   /* a distribution for a whole deal is the host company's to post */
    body=`<div class="note">Use <b>pro-rata</b> for a straight preferred-return payment within one class (split by units) or across the whole deal (split by contributed capital). For waterfalls or classes paid differently, import the per-investor amounts from your workbook with <span class="num">nwc_admin.py distributions</span>.</div>
    <div class="grid2">
    <div class="panel"><header><h3>Pro-rata distribution</h3></header><div class="body">${canPost?'':`<div class="note" id="distHost" style="margin-bottom:12px">${esc(dealX.name)} is hosted by <b>${esc(dealX.host)}</b>. A distribution for the whole deal is posted by the ${esc(dealX.host)} team; your investors' lines appear in the portal as soon as it is posted.</div>`}<form class="stack" id="bulkF"><p class="small muted" style="margin:0">Enter the total paid out. It is split to the penny and you confirm before anything is posted.</p>${canPost&&dealX&&dealX.shared?`<div class="note small" id="distShared">This deal is shared with ${esc(oSide)}. The total you enter is for the <b>whole deal, both companies</b>: ${esc(oSide)}'s investors get their part of it, and you see that part as one total before you post.</div>`:''}
      <label>Investment<select name="investment_id" id="dInv">${invOpts(inv)}</select></label>
      <label>Class<select name="class_id"><option value="">Whole investment — split by contributed capital</option>${cls.map(c=>`<option value="${c.id}">${esc(c.name)} — split by units</option>`).join('')}</select></label>
      <div class="row"><label>Total amount ($)<input name="total" type="number" step="0.01" min="0.01" required></label><label>Type<select name="kind">${opts(KINDS)}</select></label></div>
      <div class="row"><label>Date of record<input name="date_of_record" type="date" value="${todayISO()}" required></label><label>Date sent<input name="date_sent" type="date" value="${todayISO()}" required></label></div>
      <label>Note<input name="note" placeholder="e.g. Q3 2026 preferred return"></label>
      <div><button class="btn primary" type="submit">Review &amp; post</button></div></form></div></div>
    <div class="panel"><header><h3>Single position</h3></header><div class="body"><form class="stack" id="oneF">
      <label>Position${pick('onePos','position_id',bals.map(b=>({v:b.position_id,l:positionLabel(b)})))}</label>
      <div class="row"><label>Amount ($)<input name="amount" type="number" step="0.01" required></label><label>Type<select name="kind">${opts(KINDS)}</select></label></div>
      <div class="row"><label>Date of record<input name="date_of_record" type="date" value="${todayISO()}" required></label><label>Date sent<input name="date_sent" type="date" value="${todayISO()}" required></label></div>
      <label>Note<input name="note"></label>
      <div><button class="btn primary" type="submit">Post distribution</button></div></form></div></div></div>`;
    after=()=>{
      v.querySelector('#dInv').onchange=e=>go('admin',{tab,inv:e.target.value});
      if(!canPost) v.querySelectorAll('#bulkF input,#bulkF select:not(#dInv),#bulkF button').forEach(e=>{ if(e.tagName==='BUTTON') e.hidden=true; else e.disabled=true; });
      /* one call on the server works the split out over every holder of the deal, both companies. First as a dry run (nothing written), then for real */
      F('#bulkF',async fd=>{ const a={deal:fd.get('investment_id'),cls:fd.get('class_id')||null,total:num(fd.get('total')),kind:fd.get('kind'),date_of_record:fd.get('date_of_record'),date_sent:fd.get('date_sent'),note:fd.get('note')||null};
        const r=await api.previewDistribution(a); const part=splitAnswer(r,id=>!!BALS[id]); const x=INV[a.deal]; const o=x?otherOf(x):'';
        const name=(x?.name||'')+(a.cls?' · '+(CLS[a.cls]?.name||''):''); const n=k=>`${k} position${k===1?'':'s'}`;
        const whole=part.other.positions?`\n\nThe total is for the whole deal, both companies:\n${viewSide()||x.host}: ${n(part.own.positions)}, ${fmt.usd2(part.own.amount)}\n${o}: ${n(part.other.positions)}, ${fmt.usd2(part.other.amount)}`:(x&&x.shared&&!bothNow()?'\n\nThis deal is shared: the total is for the whole deal, both companies.':'');
        if(!confirm(`Post ${fmt.usd2(r.total)} as ${a.kind} to ${n(r.positions)} in ${name}, split by ${a.cls?'units':'contributed capital'}, date of record ${a.date_of_record}?${whole}${r.zero?`\n\n${r.zero} position(s) have no ${a.cls?'units':'contributed capital'} and will get $0.`:''}\n\nIf this is wrong you can delete the whole batch under Distribution history.`)) return;
        const done=await api.postDistribution(a); toast(`Distribution posted to ${n(done.positions)}.`); go('admin',{tab:'transactions',focus:'history'}); });
      F('#oneF',async fd=>{ if(!fd.get('position_id')) throw new Error('Choose a position'); await api.addTransactions([{position_id:fd.get('position_id'),activity:'Dividend',classification:fd.get('kind'),amount:num(fd.get('amount')),units:0,external_txn_id:'portal-'+uid(),date_of_record:fd.get('date_of_record'),date_sent:fd.get('date_sent'),note:fd.get('note')||null}]); toast('Distribution posted.'); go('admin',{tab,inv}); });
    };
  }


  /* Log transaction: any single ledger event, previewed before → after with the position_balances rules (phase 2) */
  if(tab==='transactions'){
    const bals=(await api.balances()).map(joinBal); const BAL=by(bals,'position_id'); const raw=by(await api.rawPositions(),'id');
    const EVENTS=[['contribution','Contribution'],['adjustment','Adjustment'],['redemption','Redemption / exit']];   /* "Transfer" and "Class conversion" left on 2026-12-10 (wave C): Change on a holding does them completely, in one step, with Undo */
    const ev=EVENTS.some(([k])=>k===P.ev)?P.ev:'contribution'; const D=P.draft||(P.inv&&INV[P.inv]?{holder:'new',investment_id:P.inv}:{});   /* the deal page's "Add investor" button opens here with the deal chosen */
    const r2=x=>Math.round(Number(x)*100)/100, r4=x=>Math.round(Number(x)*10000)/10000;
    const unitPrice=b=>Number(CLS[b.share_class_id]?.unit_price)||0;
    /* Contribution · "New investor in a deal": choose deal → class → investor → entity (or a new entity). Reuses the position if one already exists. */
    const NEWH=ev==='contribution'&&D.holder==='new';
    const nhDeal=NEWH?INV[D.investment_id]:null; const nhClasses=nhDeal?classes.filter(c=>c.investment_id===nhDeal.id):[];
    const nhCls=CLS[D.share_class_id]&&CLS[D.share_class_id].investment_id===nhDeal?.id?CLS[D.share_class_id]:(nhClasses.length===1?nhClasses[0]:null);
    const nhLp=NEWH&&byId[D.investor_id]?byId[D.investor_id]:null; const nhEnts=nhLp?entities.filter(e=>e.investor_id===nhLp.id):[];
    const nhEntSel=nhLp?(D.entity_id&&(D.entity_id==='__new'||nhEnts.some(e=>e.id===D.entity_id))?D.entity_id:(nhEnts.length?(nhEnts.length===1?nhEnts[0].id:''):'__new')):'';
    const nhEnt=nhEntSel&&nhEntSel!=='__new'?ENT[nhEntSel]:null;
    const nhExisting=nhCls&&nhEnt?bals.find(b=>b.investment_id===nhDeal.id&&b.share_class_id===nhCls.id&&b.entity_id===nhEnt.id&&b.investor_id===nhLp.id):null;
    const LEGAL=['Individual','Joint','Trust','IRA','LLC','Partnership','Corporation','Fund','Other'];
    const newHolder=(D)=>{
      if(!nhDeal) throw new Error('Choose the deal.'); if(!nhCls) throw new Error(nhClasses.length?'Choose the share class.':'This deal has no share class yet. Add one under Investments & NOI first.');
      if(!nhLp) throw new Error('Choose the investor.'); if(!nhEntSel) throw new Error('Choose the investing entity.');
      if(nhExisting) return nhExisting;
      let newEntity=null, entity_name=nhEnt?.name;
      if(!nhEnt){ entity_name=(D.new_entity_name||'').trim(); if(!entity_name) throw new Error('Type the new entity\'s name.');
        if(nhEnts.some(e=>e.name.trim().toLowerCase()===entity_name.toLowerCase())) throw new Error(`${nhLp.full_name||'This investor'} already has an entity called "${entity_name}". Choose it from the list instead.`);
        newEntity={investor_id:nhLp.id,name:entity_name,legal_type:LEGAL.includes(D.new_entity_type)?D.new_entity_type:'Individual'}; }
      const amt=Number(D.amount)||0; const committed=D.committed===''||D.committed==null?r2(amt):r2(D.committed); if(!(committed>=0)) throw new Error('Commitment must be zero or more.');
      return {position_id:'new',isNew:true,investor_id:nhLp.id,entity_id:nhEnt?.id||null,investment_id:nhDeal.id,share_class_id:nhCls.id,entity_name,class_name:nhCls.name,investor:nhLp,investment:nhDeal,committed,newEntity};
    };
    const src=NEWH?nhExisting:(D.position_id?BAL[D.position_id]:null); const upHint=NEWH?(Number(nhCls?.unit_price)||0):(src?unitPrice(src):0);
    const posItems=bals.map(b=>({v:b.position_id,l:positionLabel(b)}));
    const HELP={contribution:'Money received outside a capital call. Writes one Investment row and adds its units to the class total. Units default to amount ÷ the class unit price. For a new deal, or an investor new to a deal, choose "New investor in a deal".',
      adjustment:'Side letter, fee discount or correction. Writes one adjustment row; a negative amount lowers the balance. Contributed and distributed do not change.',
      redemption:'Investor exits: returns the remaining balance (Return of Capital) and retires all units, so the position goes to zero.'};
    let extra='';
    if(ev==='contribution') extra=`<div class="row"><label>Amount ($)<input name="amount" type="number" step="0.01" min="0.01" required value="${esc(D.amount||'')}"></label><label>Units (blank = amount ÷ unit price)<input name="units" type="number" step="0.0001" min="0" value="${esc(D.units??'')}" placeholder="${upHint?'÷ '+fmt.usd(upHint):'0'}"></label></div>`
      /* Class D (Lena, 2026-12-14): the 3% discount in the same save, the same credit as "Give the 3% discount" on the investor page */
      +(isClassD(NEWH?nhCls?.name:src?.class_name)?`<label id="txDiscL" style="display:flex;gap:8px;align-items:flex-start"><input type="checkbox" name="disc" value="1" style="width:auto;margin-top:3px" ${D.disc?'checked':''}><span><b>Give the Class D discount (3%)</b><span class="small muted" style="display:block">Adds a credit of 3/97 of the amount, shown as "${DISC_LABEL}". The capital balance goes up by it. Contributed does not change. An admin note is added.</span></span></label>`:'');
    if(ev==='adjustment') extra=`<label>Amount ($ — negative lowers the balance)<input name="amount" type="number" step="0.01" required value="${esc(D.amount||'')}"></label>`;
    if(ev==='redemption') extra=`<div class="row"><label>Return of capital ($)<input name="amount" type="number" step="0.01" min="0" required value="${esc((D.amount===''||D.amount==null)?(src?r2(src.capital_balance):''):D.amount)}"></label><label>Units retired<input name="units_shown" type="number" value="${src?r4(src.units):''}" readonly></label></div>`;
    const buildRows=(D)=>{
      const b=NEWH?newHolder(D):BAL[D.position_id]; if(!b) throw new Error('Choose a position.');
      if(!b.n_txns&&(Number(b.contributed)>0||Number(b.units)>0)) throw new Error('This position has typed-in balances and no ledger rows. Edit it under Positions, or load its ledger first.');
      const note=(D.note||'').trim(); if(!note) throw new Error('A note is required: investors see it in their activity.');
      const dor=D.date_of_record; if(!dor) throw new Error('Date of record is required.'); const ds=D.date_sent||dor;
      const ext=(ev==='contribution'?'portal-u':'portal-')+uid(); const base={date_of_record:dor,date_sent:ds,note,external_txn_id:ext,classification:null,counterparty:null};
      const amt=D.amount===''||D.amount==null?null:r2(D.amount); const un=D.units===''||D.units==null?null:r4(D.units);
      const rows=[], affected=[{b,isNew:!!b.isNew}];
      if(ev==='contribution'){ if(!(amt>0)) throw new Error('Amount must be above zero.'); const u=un!=null?un:(unitPrice(b)?r4(amt/unitPrice(b)):0); rows.push({...base,position_id:b.position_id,activity:'Investment',amount:amt,units:u});
        if(D.disc&&isClassD(b.class_name)) rows.push({...base,position_id:b.position_id,activity:'Capital Balance Adjustment',amount:Math.round(amt*300/97)/100,units:0,note:DISC_LABEL,discount_mark:'yes'}); }
      if(ev==='adjustment'){ if(!amt) throw new Error('Amount must not be zero.'); rows.push({...base,position_id:b.position_id,activity:'Capital Balance Adjustment',amount:amt,units:0}); }
      if(ev==='redemption'){ if(!(Number(b.capital_balance)>0)&&!(Number(b.units)>0)) throw new Error('This position already has no balance and no units.'); if(amt==null||amt<0) throw new Error('Return of capital must be zero or more.');
        if(amt>0) rows.push({...base,position_id:b.position_id,activity:'Dividend',classification:'Return of Capital',amount:amt,units:0});
        if(Number(b.units)>0) rows.push({...base,position_id:b.position_id,activity:'Conversion From',amount:null,units:r4(b.units)}); }
      return {rows,affected};
    };
    let preview=null, previewHtml='';
    if(P.preview&&(D.position_id||NEWH)){ try{ preview=buildRows(D);
      const ids=new Set(preview.affected.map(a=>a.b.position_id)); const txns=await api.transactionsForPositions([...ids].filter(x=>x!=='new'));  /* only the affected positions' rows */
      const rawPos=preview.affected.map(a=>a.isNew?{id:'new',investor_id:a.b.investor_id,investment_id:a.b.investment_id,entity_id:a.b.entity_id,share_class_id:a.b.share_class_id,committed:a.b.committed||0,contributed:0,units:0}:raw[a.b.position_id]);
      const after=by(balancesFrom(rawPos,txns.filter(t=>ids.has(t.position_id)).concat(preview.rows),entities,classes),'position_id');
      const z={contributed:0,distributed:0,capital_balance:0,units:0};
      const cell=(bf,af,f,cls='')=>`<td class="r num ${cls}">${f(bf)} <span class="muted">→</span> <b>${f(af)}</b></td>`;
      preview.warn=preview.affected.filter(a=>Number(after[a.b.position_id]?.capital_balance)<-0.004);
      previewHtml=`<div class="tablewrap"><table><thead><tr><th>Position</th><th class="r">Contributed</th><th class="r">Distributed</th><th class="r">Units</th></tr></thead><tbody>
        ${preview.affected.map(a=>{const bf=a.isNew?z:a.b, af=after[a.b.position_id]||z; return `<tr><td><b>${esc(a.b.investor?.full_name||'')}</b><div class="small muted">${esc(a.b.entity_name||'')} · ${esc(a.b.class_name||'')}${a.isNew?' · <span class="pill acc">new position</span>':''}${a.b.newEntity?' · <span class="pill acc">new entity</span>':''}${a.isNew&&a.b.committed?' · committed '+fmt.usd2(a.b.committed):''}</div></td>${cell(bf.contributed,af.contributed,fmt.usd2)}${cell(bf.distributed,af.distributed,fmt.usd2)}${cell(bf.units,af.units,fmt.units)}</tr>`}).join('')}
        </tbody></table></div>
        ${preview.warn.length?`<div class="body" style="padding-bottom:0"><div class="note">The balance would go <b>negative</b> for ${preview.warn.map(a=>esc(a.b.entity_name||a.b.investor?.full_name||'')).join(', ')}. Check the amount before posting.</div></div>`:''}
        <div class="body"><div class="eyebrow" style="margin-bottom:6px">Rows to be written</div><table id="txRows"><tbody>${preview.rows.map(r=>`<tr><td>${esc(r.discount_mark==='yes'?DISC_LABEL:actName(r.activity))}${r.classification?' · '+esc(r.classification):''}</td><td class="small muted">${esc((preview.affected.find(a=>a.b.position_id===r.position_id)||{b:{}}).b.entity_name||'')}</td><td class="r num">${r.amount==null?'—':fmt.usd2(r.amount)}</td><td class="r num">${r.units?fmt.units(r.units)+' units':''}</td></tr>`).join('')}</tbody></table>
        <p class="small muted" style="margin:8px 0 0">${fmt.date(D.date_of_record)} · "${esc(D.note||'')}" · logged by ${esc(S.user.full_name||S.user.email||'')} · one event id shared by all rows</p></div>`;
    }catch(e){ previewHtml=`<div class="body"><div class="note">${esc(e.message||String(e))}</div></div>`; preview=null; } }
    body=`<h2 class="sect" style="margin-top:0">Transactions</h2><div style="display:grid;gap:16px">
      <div class="panel"><header><h3>Log a transaction</h3></header><div class="body">
        <div class="folders" style="margin-bottom:12px">${EVENTS.map(([k,l])=>`<button class="${k===ev?'active':''}" data-ev="${k}" type="button">${l}</button>`).join('')}</div>
        <p class="small muted" style="margin:0 0 12px">${HELP[ev]}</p><p class="small muted" style="margin:0 0 12px" data-hc-hint>To move a holding to another class or account, or to correct an entry, use <b>Change</b> on the holding (investor page or deal page): it writes every entry in one step and can be undone.</p>
        <form class="stack" id="txF">
          ${ev==='contribution'?`<input type="hidden" name="holder" value="${NEWH?'new':'pos'}"><div class="folders"><button type="button" class="${NEWH?'':'active'}" data-holder="pos">Existing position</button><button type="button" class="${NEWH?'active':''}" data-holder="new">New investor in a deal</button></div>`:''}
          ${NEWH?`<div class="row"><label>Deal<select name="investment_id" id="txDeal" required><option value="">Choose a deal…</option>${invOpts(D.investment_id)}</select></label>
            <label>Share class${nhDeal&&!nhClasses.length?`<div class="note">No share class yet. <a href="#" data-tab-go="assets" data-inv-sel="${nhDeal.id}">Add one under Investments &amp; NOI</a>, then come back.</div>`:`<select name="share_class_id" id="txCls" required>${nhClasses.length===1?'':'<option value="">Choose a class…</option>'}${nhClasses.map(c=>`<option value="${c.id}" ${c.id===nhCls?.id?'selected':''}>${esc(c.name)}${Number(c.pref_rate)?' · '+esc(c.pref_rate)+'% pref':''}${Number(c.unit_price)>0?' · '+fmt.usd(c.unit_price)+'/unit':''}</option>`).join('')}</select>`}</label></div>
            <label>Investor${pick('txInv','investor_id',lpItems,{sel:nhLp?.id||'',blank:'Choose an investor…',required:true})}</label><p class="small muted" style="margin:0">A brand-new investor is added first under Investors.</p>
            ${nhLp?`<label>Investing entity (the account the money comes from)<select name="entity_id" id="txEntSel" required>${nhEnts.length>1?'<option value="">Choose an entity…</option>':''}${nhEnts.map(e=>`<option value="${e.id}" ${e.id===nhEntSel?'selected':''}>${esc(e.name)}${e.legal_type?' · '+esc(e.legal_type):''}</option>`).join('')}<option value="__new" ${nhEntSel==='__new'?'selected':''}>+ New entity…</option></select></label>`:''}
            ${nhEntSel==='__new'?`<div class="row"><label>New entity name<input name="new_entity_name" required value="${esc(D.new_entity_name??nhLp.full_name??'')}"></label><label>Type<select name="new_entity_type">${LEGAL.map(t=>`<option ${t===(D.new_entity_type||'Individual')?'selected':''}>${t}</option>`).join('')}</select></label></div>`:''}
            ${nhExisting?`<p class="small muted" style="margin:0">${esc(nhLp.full_name||'')} already holds ${esc(nhCls.name)} through ${esc(nhEnt.name)}. This contribution is added to that position.</p>`:(nhLp&&nhEntSel?`<label>Commitment ($, blank = same as the amount)<input name="committed" type="number" step="0.01" min="0" value="${esc(D.committed??'')}"></label>`:'')}`
          :`<label>Position${pick('txPos','position_id',posItems,{sel:D.position_id||'',blank:'Choose a position…',required:true})}</label>`}
          ${src?`<p class="small muted" style="margin:0">Now: contributed ${fmt.usd2(src.contributed)} · distributed ${fmt.usd2(src.distributed)} · balance ${fmt.usd2(src.capital_balance)} · ${fmt.units(src.units)} units${unitPrice(src)?' · unit price '+fmt.usd(unitPrice(src)):''}</p>`:''}
          ${extra}
          <div class="row"><label>Date of record<input name="date_of_record" type="date" required value="${esc(D.date_of_record||todayISO())}"></label><label>Date sent / effective<input name="date_sent" type="date" value="${esc(D.date_sent||todayISO())}"></label></div>
          <label>Note (required; investors see it in their activity)<input name="note" required value="${esc(D.note||'')}" placeholder="${esc({contribution:'e.g. Additional investment, wire received',adjustment:'e.g. Side letter: 3% fee discount',redemption:'e.g. Full redemption at investor request'}[ev])}"></label>
          <div class="toolbar"><button class="btn primary" type="submit">Review</button><button class="btn" type="button" id="txReset">Clear</button></div>
        </form></div></div>
      <div class="panel" id="txPreview"><header><h3>Preview</h3>${preview?`<button class="btn primary sm" id="txPost">Post ${preview.rows.length} row${preview.rows.length===1?'':'s'}</button>`:''}</header>${previewHtml||'<div class="empty">Pick the event and the position, fill in the form and click Review. Nothing is written until you confirm.</div>'}</div>
    </div>`;
    after=()=>{
      const collect=()=>{ const f=v.querySelector('#txF'); const o={}; if(!f) return o; for(const [k,val] of new FormData(f).entries()) o[k]=val; const dc=f.querySelector('[name=disc]'); o.disc=dc&&dc.checked?'1':''; return o; };
      const re=o=>go('admin',{tab:'transactions',ev,draft:{...D,...collect(),...(o.draft||{})},preview:o.preview?1:0});
      v.querySelectorAll('[data-ev]').forEach(b=>b.onclick=()=>go('admin',{tab:'transactions',ev:b.dataset.ev,draft:{position_id:collect().position_id||'',note:''}}));
      v.querySelectorAll('[data-holder]').forEach(b=>b.onclick=()=>re({draft:{holder:b.dataset.holder}}));
      const on=(sel,o)=>{ const el=v.querySelector(sel); if(el) el.onchange=()=>re({draft:o}); };
      on('#txDeal',{share_class_id:''}); on('#txCls',{}); on('#txInv',{entity_id:'',new_entity_name:undefined,committed:''}); on('#txEntSel',{});
      const ps=v.querySelector('#txPos'); if(ps) ps.onchange=()=>re({draft:{amount:'',units:'',entity_id:''}});
      const tcSel=v.querySelector('[name=to_class]'); if(tcSel) tcSel.onchange=()=>re({});
      F('#txF',async()=>{ re({preview:1}); });
      v.querySelector('#txReset').onclick=()=>go('admin',{tab:'transactions',ev});
      const post=v.querySelector('#txPost'); if(post) post.onclick=()=>confirmDo(`Post ${preview.rows.length} row${preview.rows.length===1?'':'s'} dated ${fmt.date(D.date_of_record)}?\n\nInvestors see the result immediately. You can undo it under Recent portal entries, further down this page.`,async()=>{
        let rows=preview.rows; const nw=preview.affected.find(a=>a.isNew);
        let created=null, newEnt=null;
        try{
          if(nw&&nw.b.newEntity) newEnt=await api.addEntity(nw.b.newEntity);
          if(nw){ created=await api.addPosition({investor_id:nw.b.investor_id,entity_id:newEnt?newEnt.id:nw.b.entity_id,investment_id:nw.b.investment_id,share_class_id:nw.b.share_class_id,committed:nw.b.committed||0,contributed:0,units:0}); rows=rows.map(r=>r.position_id==='new'?{...r,position_id:created.id}:r); }
          await api.addTransactions(rows);
        }catch(err){ if(created) await api.deletePosition(created.id).catch(()=>{}); if(newEnt) await api.deleteEntity(newEnt.id).catch(()=>{}); throw err; }
        let warn=''; const dr=rows.find(r=>r.discount_mark==='yes'), pb=preview.affected[0].b;   /* the Class D discount given with the contribution: the same admin note as the investor page's button */
        if(dr){ try{ await api.addNote(pb.investor_id,`Class D discount changed by ${S.user.full_name||S.user.email||'the team'}:\n${pb.investment?.name||''} · ${pb.class_name||''} · ${pb.entity_name||''}\nDiscount given: credit of ${fmt.usd2(dr.amount)}, dated ${fmt.date(dr.date_of_record)}\nReason: given with the contribution of ${fmt.usd2(rows[0].amount)} (Log a transaction)`); }catch(err){ warn=' The admin note could not be saved: '+(err.message||err); } }
        S.cache={}; toast('Posted. It is listed under Recent portal entries.'+warn);   /* a contribution's new units are in the class total at once: it is the live sum */ go('admin',{tab:'transactions',focus:'history'}); });
    };
    body+=callsBody; const txAfter=after; after=()=>{ txAfter(); callsAfter(); };
  }

  /* Recent portal entries: every event posted from the portal, with Undo. Read-only history is Reports → Full ledger. */
  if(tab==='transactions'){
    const bals=(await api.balances()).map(joinBal); const BAL=by(bals,'position_id');
    /* every event posted from the portal (any activity), grouped by its event id, newest first, with Undo */
    const [portal,rawAll,hcAll]=await Promise.all([api.portalTransactions(),api.rawPositions(),api.holdingChanges()]); const RAW=by(rawAll,'id');
    const hcUndone=new Map(hcAll.filter(c=>c.undoes).map(c=>[c.undoes,c])), hcD={INV,P:byId};   /* changes to holdings (wave C): one line each, from the history */
    const RCPT=by(await api.callReceipts(),'txn_id');   /* a portal entry that is a capital-call receipt is undone through the call, so units and status step back together */
    const evs=new Map(); for(const c of hcAll) evs.set('c:'+c.id,{key:'c:'+c.id,hc:c,when:c.at,who:byId[c.by_profile]?.full_name||'',note:c.reason||'',rows:[],call:false});
    for(const t of portal){ if(t.change_id) continue;   /* an entry a change to a holding wrote: its change is one line of its own */ const k=t.batch_id?'b:'+t.batch_id:(t.external_txn_id||['batch',t.created_at||'',t.date_of_record,actName(t.activity),t.classification||'',t.note||''].join('|')); if(!evs.has(k)) evs.set(k,{key:k,batch:t.batch_id||null,when:t.created_at||t.date_of_record,who:byId[t.created_by]?.full_name||'',note:t.note||'',rows:[],call:false}); const g=evs.get(k); g.rows.push({...t,b:BAL[t.position_id]||{}}); if(RCPT[t.id]) g.call=true; }
    const evLabel=g=>{ const acts=new Set(g.rows.map(r=>r.activity)); if(acts.has('Transfer Out')||acts.has('Transfer In')) return 'Transfer'; if(acts.has('Conversion To')) return 'Class conversion'; if(acts.has('Conversion From')) return 'Redemption'; if(acts.size===1&&acts.has('Dividend')) return 'Distribution · '+(g.rows[0].classification||''); if(g.call) return 'Capital call receipt'; return acts.size===1?actLabel(g.rows[0]):'Mixed'; };
    const evList=[...evs.values()].sort((a,b)=>String(b.when).localeCompare(String(a.when))); const evShown=evList.slice(0,100);
    const evDeal=g=>INV[g.rows[0].b.investment_id||RAW[g.rows[0].position_id]?.investment_id];   /* a batch is a distribution for a whole deal: only its host company removes it, whole */
    body+=`<h2 class="sect" id="evPanel">Recent portal entries (${evList.length})</h2><div class="panel"><header><span class="small muted">Everything posted from the portal, newest first. Undo removes the event's rows; Ledgerly rows are never touched here. A change to a holding is one line; its Undo puts the holding back as it was.</span></header>
      ${evShown.length?`<div class="tablewrap tall"><table id="evTbl"><thead><tr><th>When</th><th>Who</th><th>Event</th><th>Deal</th><th>Investor · entity</th><th class="r">Rows</th><th class="r">Amount</th><th>Note</th><th></th></tr></thead><tbody>
      ${evShown.map((g,k)=>{ if(g.hc){ const c=g.hc, u=hcUndone.get(c.id), inv=byId[c.investor_id]; return `<tr data-hc-row="${c.id}"><td>${fmt.date(String(g.when).slice(0,10))}</td><td class="small">${esc(g.who)}</td><td style="white-space:normal;max-width:300px"><b>${esc(HC_KIND[c.kind]||c.kind)}</b> <span class="pill" data-hc-pill title="Made with Change on a holding">Change</span><div class="small muted">${esc(c.summary||'')}</div></td><td>${esc(INV[c.investment_id]?.name||'')}</td><td class="small" style="white-space:normal;max-width:260px">${esc(hcWho(c,byId))}</td><td class="r num">${(c.entries||[]).length}</td><td class="r num"></td><td class="small muted" style="white-space:normal;max-width:220px">${esc(g.note)}</td><td class="r">${c.kind==='undo'?'<span class="small muted">Undo line</span>':u?`<span class="small muted" data-hc-undone>Undone ${fmt.date(String(u.at).slice(0,10))}</span>`:hcMayEdit(inv)?`<button class="btn sm danger" data-hcundo="${c.id}" type="button">Undo</button>`:''}</td></tr>`; }
        const first=g.rows[0]; const who=[...new Set(g.rows.map(r=>(r.b.investor?.full_name||'')+(r.b.entity_name?' · '+r.b.entity_name:'')))]; return `<tr><td>${fmt.date(String(g.when).slice(0,10))}</td><td class="small">${esc(g.who)}</td><td><b>${esc(evLabel(g))}</b>${g.batch&&evDeal(g)?.shared?' <span class="pill acc" data-wholedeal title="Posted for the whole deal, both companies">Whole deal</span>':''}</td><td>${esc(first.b.investment?.name||INV[first.b.investment_id]?.name||'')}</td><td class="small" style="white-space:normal;max-width:260px">${who.length>2?who.length+' positions':who.map(esc).join('<br>')}</td><td class="r num">${g.rows.length}</td><td class="r num">${fmt.usd2(sum(g.rows.filter(r=>r.activity!=='Transfer In'&&r.activity!=='Conversion To'),r=>r.amount))}</td><td class="small muted" style="white-space:normal;max-width:220px">${esc(g.note)}</td><td class="r">${g.call?`<button class="btn sm danger" data-undoreceipt="${g.rows[0].id}">Undo</button>`:g.batch&&!hostHere(evDeal(g))?`<span class="small muted" data-hostposted>Posted by ${esc(evDeal(g)?.host||'the host company')}</span>`:`<button class="btn sm danger" data-undo="${k}">Undo</button>`}</td></tr>`}).join('')}
      </tbody></table></div>${evList.length>100?'<div class="body small muted">Showing the latest 100.</div>':''}`:'<div class="empty">Nothing posted from the portal yet.</div>'}</div>`;
    const prevAfter=after; after=()=>{ prevAfter();
      v.querySelectorAll('[data-undoreceipt]').forEach(b=>b.onclick=()=>confirmDo('Undo this capital-call receipt? The ledger entry is removed, units and ownership % go back, and the call returns to "Opted in — awaiting funds" (or partial).',async()=>{ await api.undoReceipt(b.dataset.undoreceipt); toast('Receipt undone.'); go('admin',{tab:'transactions',focus:'history'}); }));
      v.querySelectorAll('[data-hcundo]').forEach(b=>b.onclick=()=>{ const c=hcAll.find(x=>x.id===b.dataset.hcundo); if(c) undoChangeDialog(c,hcD,()=>{ S.cache={}; go('admin',{tab:'transactions',focus:'history'}); }); });
      v.querySelectorAll('[data-undo]').forEach(b=>b.onclick=()=>{ const g=evShown[+b.dataset.undo]; confirmDo(`Undo this ${evLabel(g)} (${g.rows.length} row${g.rows.length===1?'':'s'}, ${fmt.date(String(g.when).slice(0,10))})?\n\n${g.batch&&evDeal(g)?.shared&&!bothNow()?'It was posted for the whole deal: every row of it is deleted, for both companies.':'The rows are deleted and investors no longer see them.'}`,async()=>{
        if(g.batch){ const r=await api.deleteDistributionBatch(g.batch); S.cache={}; toast(`Undone: ${r.rows} row${Number(r.rows)===1?'':'s'}, ${fmt.usd2(r.amount)}.`); go('admin',{tab:'transactions',focus:'history'}); return; }   /* one call removes the whole distribution */
        await api.deleteTransactions(g.rows.map(r=>r.id));
        for(const pid of new Set(g.rows.map(r=>r.position_id))){ const rp=RAW[pid]; const left=(Number(BAL[pid]?.n_txns)||0)-g.rows.filter(r=>r.position_id===pid).length; if(rp&&!rp.external_account_number&&left<=0&&!Number(rp.contributed)) await api.deletePosition(pid); }  /* a position the event created, now empty */
        S.cache={}; toast('Undone.'); go('admin',{tab:'transactions',focus:'history'}); }); });
      if(P.focus){ const el=v.querySelector(P.focus==='calls'?'#ccPanel':'#evPanel'); if(el) requestAnimationFrame(()=>el.scrollIntoView({block:'start'})); }
    };
  }

  /* Documents: list with delete, plus single upload */
  if(tab==='documents'){
    /* Documents is a group of sub-tabs: one per document type, plus Document uploads (queue · single upload · bulk).
       Everything comes from caches already loaded for the admin screens ('docs', 'opens', 'adm'); a sub-tab renders only its own rows. */
    const SUBS=DOC_SUBS();
    const sub=SUBS.some(x=>x[0]===P.report)?P.report:'tax'; const subCat=(SUBS.find(x=>x[0]===sub)||[])[2];
    const [docs,opens]=await Promise.all([api.documents(),api.documentOpens()]);
    const bal=(await adminData()).rows; const PK={entities,rows:bal};
    const opensBy={}; for(const o of opens){ (opensBy[o.document_id]=opensBy[o.document_id]||[]).push(o); }
    const who=o=>{ const u=byId[o.profile_id]; const va=o.viewed_as?byId[o.viewed_as]:null; return (u?.full_name||u?.email||'?')+(va?' (viewing as '+(va.full_name||va.email||'')+')':''); };
    const hiddenDocs=docs.filter(d=>d.hidden); const needAcct=hiddenDocs.filter(d=>d.investor_id), noOwner=hiddenDocs.filter(d=>!d.investor_id);
    const yearOf=d=>(String(d.period||'').match(/20\d\d/)||[String(d.published_on||'').slice(0,4)])[0];
    const opensCell=d=>(opensBy[d.id]||[]).length?`<a href="#" data-log="${d.id}">${opensBy[d.id].length}</a><div class="small muted">${fmt.date(opensBy[d.id][0].opened_at.slice(0,10))}</div>`:'<span class="muted">0</span>';
    const acts=d=>`<div class="acts"><button class="btn sm" data-doc="${d.id}">Open</button>${d.investor_id||d.entity_id?`<button class="btn sm" data-move="${d.id}">Move…</button>`:''}<button class="btn sm danger" data-xdoc="${d.id}" ${d.category==='Bank Form'?'data-owner title="Only owners delete a bank form"':''}>Delete</button></div>`;
    const fileLine=d=>`<b>${esc(d.title)}</b><div class="small muted wrap-any">${esc(d.period||'')}${d.source_file?` · <span title="${esc(d.source_file)}">${esc((d.source_file||'').replace(/\s*\[Pr \w+\]$/,'').split('/').pop())}</span>`:''}</div>`;
    const logDoc=P.log?docs.find(x=>x.id===P.log):null; const logRows=logDoc?(opensBy[logDoc.id]||[]):[];
    const logPanel=logDoc?`<div class="panel" id="openLog"><header><h3>Who opened "${esc(logDoc.title)}" (${logRows.length})</h3><div class="toolbar"><button class="btn sm" id="csvOpens">Download CSV</button><button class="btn sm" data-tab-go="documents" data-report="${sub}">Close</button></div></header><div class="tablewrap tall"><table class="sortable" id="openTbl"><thead><tr><th>When</th><th>Who</th><th>Email</th></tr></thead><tbody>
      ${logRows.map(o=>`<tr><td>${fmt.date(o.opened_at.slice(0,10))} ${new Date(o.opened_at).toLocaleTimeString('en-US',{hour:'numeric',minute:'2-digit'})}</td><td>${esc(who(o))}</td><td class="small muted">${esc(byId[o.profile_id]?.email||'')}</td></tr>`).join('')||'<tr><td colspan="3" class="empty">Not opened yet.</td></tr>'}
    </tbody></table></div></div>`:'';
    const lpSel=lpsW.map(u=>({v:u.id,l:(u.full_name||u.email||'')+sideTag(u)})).sort((a,b)=>a.l.localeCompare(b.l));
    const selInv=P.investor&&byId[P.investor]?byId[P.investor]:null;
    const goSub=o=>go('admin',{tab,report:sub,investor:P.investor,inv:P.inv,year:P.year,q:P.q,rcat:P.rcat,...o});

    if(sub==='forms'){ ({body,after}=await adminForms(v,{P,byId,INV,classes,lpsW,F,confirmDo,invOpts,both})); }   /* wave D: forms to sign */
    else if(subCat){
      /* ---- one document type ---- */
      const all=docs.filter(d=>d.category===subCat&&!d.hidden); const pending=hiddenDocs.filter(d=>d.category===subCat).length;
      const inv=P.inv||'all', yr=P.year||'all', q=norm(P.q||'');
      const years=[...new Set(all.map(yearOf))].sort().reverse();
      const ownerText=d=>{ const o=docOwner(d,ENT,byId); return [o.investor?.full_name,o.entity?.name].filter(Boolean).join(' '); };
      const rows=all.filter(d=>(inv==='all'||(inv==='firm'?!d.investment_id:d.investment_id===inv))&&(yr==='all'||yearOf(d)===yr)&&(!q||norm(d.title+' '+ownerText(d)).includes(q))&&(!selInv||docOwner(d,ENT,byId).investor?.id===selInv.id))
        .sort((a,b)=>String(b.published_on).localeCompare(String(a.published_on))||String(b.period||'').localeCompare(String(a.period||'')));
      const CAP=300;
      const tableHead='<thead><tr><th>Document</th><th>Investor › Account</th><th>Investment</th><th>Posted</th><th class="r">Opens</th><th></th></tr></thead>';
      const tableRow=d=>`<tr><td class="wrap-any" style="min-width:260px">${fileLine(d)}</td><td>${ownerLines(d,ENT,byId,INV)}</td><td>${esc(INV[d.investment_id]?.name||'Firm-wide')}</td><td>${fmt.date(d.published_on)}</td><td class="r num">${opensCell(d)}</td><td>${acts(d)}</td></tr>`;
      let main;
      if(selInv){   /* investor focus: this type's files for that investor, by account */
        const accts=accountsOf(selInv.id,entities); const mineAll=rows.filter(d=>d.investor_id===selInv.id);
        const sec=(title,subt,ds,id)=>`<div class="body" style="border-top:1px solid var(--line)" id="${id}"><div class="pagehead"><div><h3>${title}</h3>${subt?`<p class="small">${subt}</p>`:''}</div><span class="pill">${ds.length}</span></div>${ds.length?`<div class="tablewrap" style="margin-top:8px"><table class="sortable"><thead><tr><th>Document</th><th>Investment</th><th>Posted</th><th class="r">Opens</th><th></th></tr></thead><tbody>${ds.map(d=>`<tr><td class="wrap-any" style="min-width:260px">${fileLine(d)}</td><td>${esc(INV[d.investment_id]?.name||'Firm-wide')}</td><td>${fmt.date(d.published_on)}</td><td class="r num">${opensCell(d)}</td><td>${acts(d)}</td></tr>`).join('')}</tbody></table></div>`:'<div class="small muted" style="padding:6px 0">None.</div>'}</div>`;
        const pend=needAcct.filter(d=>d.investor_id===selInv.id&&d.category===subCat).length;
        main=`<div class="body"><div class="toolbar"><button class="btn sm" data-investor="${selInv.id}">Investor record</button><button class="btn sm" data-viewas="${selInv.id}">View as</button><button class="btn sm primary" data-tab-go="documents" data-report="uploads" data-investor-sel="${selInv.id}">Upload for this investor</button>${pend?`<button class="btn sm" data-tab-go="documents" data-report="uploads" data-investor-sel="${selInv.id}"><span class="pill warn">${pend}</span>&nbsp;waiting for an account</button>`:''}</div></div>
          ${sec('All accounts','Shown to this investor whichever account they look at.',mineAll,'secAll')}
          ${accts.map(e=>{ const ds=rows.filter(d=>d.entity_id===e.id); const deals=[...new Set(bal.filter(b=>b.entity_id===e.id).map(b=>INV[b.investment_id]?.name).filter(Boolean))]; return sec(esc(e.name),[e.legal_type,deals.join(', ')].filter(Boolean).map(esc).join(' · '),ds,'sec'+e.id); }).join('')}`;
      } else {
        main=`<div class="tablewrap tall"><table class="sortable" id="docTbl">${tableHead}<tbody>${rows.slice(0,CAP).map(tableRow).join('')||'<tr><td colspan="6" class="empty">No documents match.</td></tr>'}</tbody></table></div>${rows.length>CAP?`<div class="body small muted">Showing ${CAP} of ${rows.length}. Choose an investor, investment or year to narrow.</div>`:''}`;
      }
      body=`<div class="panel"><header><h2>${esc((SUBS.find(x=>x[0]===sub)||[])[1])} (${rows.length}${rows.length!==all.length?' of '+all.length:''})</h2>
          <div class="toolbar">${pending?`<button class="btn sm" data-tab-go="documents" data-report="uploads" data-rcat="${subCat}"><span class="pill warn">${pending}</span>&nbsp;waiting for an owner</button>`:''}<button class="btn sm" id="csvDocs">Download CSV</button></div></header>
        <div class="body"><div class="row" style="align-items:end"><label>Investor${pick('docsInv','investor',lpSel,{sel:selInv?.id||'',blank:'All investors',required:false})}</label>
          <div class="toolbar"><select id="dInv"><option value="all">All investments</option><option value="firm" ${inv==='firm'?'selected':''}>Firm-wide</option>${invOpts(inv)}</select><select id="dYear"><option value="all">All years</option>${years.map(y=>`<option ${y===yr?'selected':''}>${y}</option>`).join('')}</select><input type="search" id="dQ" placeholder="Title or name" value="${esc(P.q||'')}"></div></div></div>
        ${main}</div>${logPanel}`;
      after=()=>{
        wire(v,{docs});
        const ds=v.querySelector('#docsInv'); ds.onchange=()=>goSub({investor:ds.value||undefined});
        v.querySelector('#dInv').onchange=e=>goSub({inv:e.target.value}); v.querySelector('#dYear').onchange=e=>goSub({year:e.target.value});
        let qt; v.querySelector('#dQ').oninput=e=>{ clearTimeout(qt); qt=setTimeout(()=>goSub({q:e.target.value}),300); };
        v.querySelector('#csvDocs').onclick=()=>downloadCSV(`documents-${sub}`,['Title','Type','Period','Investor','Account','Investment','Posted','Opens'],rows.map(d=>{ const o=docOwner(d,ENT,byId); return [d.title,d.category,d.period||'',o.investor?.full_name||'',o.entity?.name||(o.investor?'all accounts':''),INV[d.investment_id]?.name||'Firm-wide',d.published_on,(opensBy[d.id]||[]).length]; }));
        v.querySelectorAll('[data-investor]').forEach(b=>b.onclick=e=>{ e.preventDefault(); go('investor',b.dataset.investor); });
        v.querySelectorAll('[data-viewas]').forEach(b=>b.onclick=()=>{ S.viewAs=byId[b.dataset.viewas]; go('dashboard'); });
        v.querySelectorAll('[data-log]').forEach(b=>b.onclick=e=>{ e.preventDefault(); goSub({log:b.dataset.log}); setTimeout(()=>document.getElementById('openLog')?.scrollIntoView({block:'center'}),50); });
        const co=v.querySelector('#csvOpens'); if(co) co.onclick=()=>downloadCSV(`opens-${(logDoc.title||'document').replace(/[^\w]+/g,'-').slice(0,40)}`,['Opened at','Investor','Email','Viewed as'],logRows.map(o=>[o.opened_at,byId[o.profile_id]?.full_name||'',byId[o.profile_id]?.email||'',o.viewed_as?(byId[o.viewed_as]?.full_name||''):'']));
        v.querySelectorAll('[data-move]').forEach(b=>b.onclick=()=>{ const d=docs.find(x=>x.id===b.dataset.move); const o=docOwner(d,ENT,byId); if(!o.investor){ toast('This document has no investor.'); return; } const acc=accountsOf(o.investor.id,entities); const cell=b.closest('td');
          cell.innerHTML=`<div class="acts" style="flex-wrap:nowrap"><select class="movesel"><option value="" ${!d.entity_id?'selected':''}>All accounts</option>${acc.map(e=>`<option value="${e.id}" ${e.id===d.entity_id?'selected':''}>${esc(e.name)}</option>`).join('')}</select><button class="btn sm primary movesave">Save</button><button class="btn sm movecancel">Cancel</button></div>`;
          cell.querySelector('.movecancel').onclick=()=>goSub({}); cell.querySelector('.movesave').onclick=()=>{ const e=cell.querySelector('.movesel').value; const f=e?{entity_id:e,investor_id:null}:{entity_id:null,investor_id:o.investor.id}; confirmDo(`Move "${d.title}" to ${e?(ENT[e]?.name||''):'all accounts'} of ${o.investor.full_name||''}?`,async()=>{ await api.updateDocument(d.id,f); toast('Moved.'); goSub({}); }); }; });
        v.querySelectorAll('[data-xdoc]').forEach(b=>b.onclick=()=>{ const d=docs.find(x=>x.id===b.dataset.xdoc); confirmDo(`Delete "${d.title}"?\n\nThe file is removed from storage and investors can no longer open it.`,async()=>{ await api.deleteDocument(d); toast('Document deleted.'); goSub({}); }); });
      };
    } else {
      /* ---- Document uploads: the review queue, one upload, bulk upload ---- */
      const rcat=P.rcat||'all'; const inCat=d=>rcat==='all'||d.category===rcat;
      const qa=needAcct.filter(inCat), qn=noOwner.filter(inCat);
      const groups=new Map(); for(const d of qa){ if(!groups.has(d.investor_id)) groups.set(d.investor_id,[]); groups.get(d.investor_id).push(d); }
      const grp=[...groups.entries()].map(([k,ds])=>({u:byId[k],ds})).filter(g=>g.u).sort((a,b)=>(a.u.full_name||'').localeCompare(b.u.full_name||''));
      const focusInv=selInv?grp.filter(g=>g.u.id===selInv.id).concat(grp.filter(g=>g.u.id!==selInv.id)):grp;
      const fileCell=d=>`<td class="wrap-any"><b>${esc(cleanTitle(d.title))}</b><div class="small muted wrap-any" title="${esc(d.source_file||'')}">${esc((d.source_file||'').replace(/\s*\[Pr \w+\]$/,'').split('/').pop())}</div><div class="small">${esc(INV[d.investment_id]?.name||'Firm-wide')} · ${esc(d.category)}${d.period?' · '+esc(d.period):''}</div></td>`;
      const acctSel=(d,invId)=>{ let acc=accountsOf(invId,entities,bal,d.investment_id); if(!acc.length) acc=accountsOf(invId,entities); return `<select id="own${d.id}" data-ownsel="${d.id}" style="width:100%"><option value="">Investor — all accounts</option>${acc.map(e=>`<option value="${e.id}">${esc(e.name)}</option>`).join('')}</select>`; };
      const chips=`<div class="folders">${[['all','All'],...CATS.map(c=>[c,c])].map(([k,l])=>{ const n=hiddenDocs.filter(d=>k==='all'||d.category===k).length; return `<button class="${rcat===k?'active':''}" data-rcat-go="${k}">${l} (${n})</button>`; }).join('')}</div>`;
      const queue=hiddenDocs.length?`<div class="panel" id="queuePanel"><header><h2>Needs owner (${hiddenDocs.length})</h2><span class="small muted">Hidden from every investor until confirmed</span></header>
        <div class="body" style="border-bottom:1px solid var(--line)">${chips}</div>
        <div class="body" style="border-bottom:1px solid var(--line)"><h3>1 · Investor known — choose the account (${qa.length})</h3><p class="small muted" style="margin:4px 0 0">The loader is sure who the investor is but not which of their accounts. Pick the account, or leave "all accounts", then Confirm; the file becomes visible to that investor.</p></div>
        ${focusInv.map(g=>`<div class="body" style="border-bottom:1px solid var(--line)"><div class="pagehead"><div><h3><a href="#" data-investor="${g.u.id}">${esc(g.u.full_name||g.u.email||'')}</a></h3><p class="small">${esc(g.u.email||'')} · ${accountsOf(g.u.id,entities).length} account${accountsOf(g.u.id,entities).length===1?'':'s'}</p></div><div class="toolbar"><span class="pill warn">${g.ds.length} file${g.ds.length===1?'':'s'}</span><button class="btn sm" data-confirmall="${g.u.id}">Confirm all as “all accounts”</button></div></div>
          <div class="tablewrap" style="margin-top:8px"><table class="fixed"><colgroup><col style="width:30%"><col style="width:20%"><col style="width:22%"><col style="width:28%"></colgroup><thead><tr><th>File</th><th>Loader's guesses</th><th>Account</th><th></th></tr></thead><tbody>
          ${g.ds.map(d=>`<tr>${fileCell(d)}<td class="small wrap-any">${esc(distinctGuesses(d.review_note))}</td><td>${acctSel(d,g.u.id)}</td><td><div class="acts"><button class="btn sm" data-doc="${d.id}">Open</button><button class="btn sm primary" data-confirm="${d.id}">Confirm</button><button class="btn sm" data-unfile="${d.id}" title="Not this investor">Not theirs</button><button class="btn sm danger" data-xdoc="${d.id}">Delete</button></div></td></tr>`).join('')}
          </tbody></table></div></div>`).join('')||'<div class="empty">No files waiting for an account.</div>'}
        <div class="body" style="border-bottom:1px solid var(--line);border-top:1px solid var(--line)"><h3>2 · Owner unknown (${qn.length})</h3><p class="small muted" style="margin:4px 0 0">Nobody in the deal's ledger matched the name. Choose the investor; stop there to file it under them for later, or also choose the account and make it visible. A deal-level paper (PPM supplement, notice) can be shown to everyone who holds the deal.</p></div>
        ${qn.length?`<div class="tablewrap tall"><table class="fixed" id="revTbl"><colgroup><col style="width:26%"><col style="width:16%"><col style="width:30%"><col style="width:28%"></colgroup><thead><tr><th>File</th><th>Loader's guesses</th><th>Owner</th><th></th></tr></thead><tbody>
        ${qn.map(d=>`<tr>${fileCell(d)}<td class="small wrap-any">${esc(distinctGuesses(d.review_note))||'<span class="muted">none</span>'}</td><td>${ownerPicker('unk'+d.id,{deal:d.investment_id,lps:lpsW,entities,rows:bal,blank:'Choose the investor…',labels:['Investor','Account']})}</td><td><div class="acts"><button class="btn sm" data-doc="${d.id}">Open</button><button class="btn sm" data-fileunder="${d.id}" title="Keep hidden; decide the account later">File under investor</button><button class="btn sm primary" data-confirm="${d.id}">Make visible</button>${d.investment_id?`<button class="btn sm" data-dealdoc="${d.id}" title="Visible to everyone who holds the deal">Deal document</button>`:''}<button class="btn sm danger" data-xdoc="${d.id}">Delete</button></div></td></tr>`).join('')}
        </tbody></table></div>`:'<div class="empty">Nothing without an owner.</div>'}</div>`
        :`<div class="panel"><div class="body"><span class="pill good">Nothing waiting</span> <span class="small muted">Every uploaded file has an owner.</span></div></div>`;
      const single=`<div class="panel" id="docF-panel"><header><h2>Upload one document</h2><span class="small muted">Choose the investor; stop there for all their accounts, or pick one account</span></header><div class="body"><form class="stack" id="docF">
        <label>Title<input name="title" required placeholder="Willow Creek — Q3 2026 investor letter"></label>
        <div class="row"><label>Type<select name="category" id="docFCat">${opts(UP_CATS(),P.cat||'Other')}</select></label><label>Period<input name="period" placeholder="2026-09 or Q3 2026"></label></div>
        <label>Investment<select name="investment_id" id="docFDeal"><option value="">Firm-wide</option>${invOpts(P.deal||'')}</select></label>
        ${ownerPicker('docF',{deal:P.deal||null,investor:P.investor||'',entity:P.entity||'',lps:lpsW,entities,rows:bal,blank:'Everyone who holds it'})}
        <label>File<input name="file" type="file" accept=".pdf,.xlsx,.xls,.docx,.csv" ${LIVE?'required':''}></label>
        ${S.waveD?`<label style="display:flex;gap:8px;align-items:center;flex-direction:row;margin:0"><input type="checkbox" name="tell" value="1" id="docFTell" style="width:auto"> <span>Tell investors by email<span class="small muted" id="docFTellNote">: the investors with a login who can open it get a short email with a link (never for a bank form)</span></span></label>`:''}
        <div class="note" id="docFBank" hidden>A bank form is sent to one investor or account. It is kept in the private bank-forms storage (PDF only, 10 MB at most), read only by that investor and your company's owners and admins, and opened through the sign-in function, which records every opening. Only owners delete one.</div>
        <div><button class="btn primary" type="submit">Publish document</button></div></form></div></div>`;
      body=`${invs.some(z=>viewOf(z)!=='full')?`<div class="note warn" data-view-note>Investors do not see documents of a deal set to Amount only or Hidden (${invs.filter(z=>viewOf(z)!=='full').map(z=>esc(z.name)).join(', ')}). You can still upload them; they appear when the deal is Full again.</div>`:''}${queue}${single}<div class="panel" id="bulkPanel"><header><h2>Bulk upload</h2><span class="small muted">Many files at once; owner guessed from each file name, nothing published until you have checked every row</span></header><div class="body"><div class="note">Semi-automatic on purpose: the portal <b>suggests</b> the investment, type and owner from each filename, and nothing is published until you have checked every row. Tax documents and subscription documents must have an owner; a row in red cannot be published.</div>
    <div class="body" style="padding-top:0"><h3 style="margin:8px 0">1. Choose files</h3><form class="stack"><div class="row"><label>Files<input type="file" id="bulkFiles" multiple accept=".pdf,.xlsx,.xls,.docx,.csv"></label><label>Default investment<select id="bulkInv"><option value="">Guess from filename</option>${invOpts()}</select></label></div>
      <div class="row"><label>Default type<select id="bulkCat"><option value="">Guess from filename</option>${opts(CATS)}</select></label><label>Published on<input type="date" id="bulkDate" value="${todayISO()}"></label></div>
      ${S.waveD?'<label style="display:flex;gap:8px;align-items:center;flex-direction:row;margin:0"><input type="checkbox" id="bulkTell" style="width:auto"> <span>Tell investors by email<span class="small muted">: after the upload, each file\'s investors with a login get a short email with a link</span></span></label>':''}</form></div></div>
    <div id="bulkReview"></div></div>`;
      after=async()=>{
        wire(v,{docs}); wireOwnerPickers(v,PK);
        v.querySelectorAll('[data-investor]').forEach(b=>b.onclick=e=>{ e.preventDefault(); go('investor',b.dataset.investor); });
        v.querySelectorAll('[data-rcat-go]').forEach(b=>b.onclick=()=>goSub({rcat:b.dataset.rcatGo==='all'?undefined:b.dataset.rcatGo}));
        if(P.focus==='upload') setTimeout(()=>document.getElementById('docF-panel')?.scrollIntoView({block:'start',behavior:'smooth'}),50);
        const fi=v.querySelector('#docFDeal'); if(fi) fi.onchange=()=>{ const deal=fi.value||null; const holders=deal?new Set(bal.filter(b=>b.investment_id===deal).map(b=>b.investor_id)):null; const items=lpsW.filter(u=>!holders||holders.has(u.id)).map(u=>({v:u.id,l:(u.full_name||u.email||'')+sideTag(u)})).sort((a,b)=>a.l.localeCompare(b.l)); PICK.docFInv.items=items; PICK.docFInv.sel=''; v.querySelector('#docFInv').innerHTML=pickOpts('docFInv',''); v.querySelector('.owner-pick[data-pick="docF"]').dataset.deal=deal||''; v.querySelector('#docFEnt').innerHTML=accountOpts('',entities,bal,deal,''); };
        const ownerLabel=(f)=>f.entity_id?(ENT[f.entity_id]?.name||''):(byId[f.investor_id]?.full_name||byId[f.investor_id]?.email||'');
        const makeVisible=async(d,f,label)=>{ await api.updateDocument(d.id,{...f,hidden:false,review_note:null,title:cleanTitle(d.title)+(label?' — '+label:'')}); };
        v.querySelectorAll('[data-confirm]').forEach(b=>b.onclick=()=>{ const d=docs.find(x=>x.id===b.dataset.confirm); let f;
          if(d.investor_id){ const sel=v.querySelector('#own'+d.id); const e=sel&&sel.value; f=e?{entity_id:e,investor_id:null}:{entity_id:null,investor_id:d.investor_id}; }
          else { const si=v.querySelector('#unk'+d.id+'Inv'), se=v.querySelector('#unk'+d.id+'Ent'); if(!si.value){ toast('Choose the investor first.'); return; } f=se.value?{entity_id:se.value,investor_id:null}:{entity_id:null,investor_id:si.value}; }
          const label=ownerLabel(f); const whoTxt=f.entity_id?`${byId[ENT[f.entity_id]?.investor_id]?.full_name||''} › ${label}`:`${label} (all accounts)`;
          confirmDo(`Show "${cleanTitle(d.title)}" to ${whoTxt}?`,async()=>{ await makeVisible(d,f,label); toast('Confirmed. The investor can now see it.'); goSub({}); }); });
        v.querySelectorAll('[data-confirmall]').forEach(b=>b.onclick=()=>{ const u=byId[b.dataset.confirmall]; const ds=qa.filter(d=>d.investor_id===u.id); confirmDo(`Show all ${ds.length} files to ${u.full_name||u.email} on all their accounts?`,async()=>{ for(const d of ds) await makeVisible(d,{entity_id:null,investor_id:u.id},u.full_name||u.email||''); toast(ds.length+' files confirmed.'); goSub({}); }); });
        v.querySelectorAll('[data-unfile]').forEach(b=>b.onclick=()=>{ const d=docs.find(x=>x.id===b.dataset.unfile); confirmDo(`Take "${cleanTitle(d.title)}" away from this investor? It moves to "Owner unknown" and stays hidden.`,async()=>{ await api.updateDocument(d.id,{investor_id:null,entity_id:null,sponsor:byId[d.investor_id||ENT[d.entity_id]?.investor_id]?.sponsor||viewSide()||SIDE}); goSub({}); }); });   /* with no owner left, the file says which company it waits with */
        v.querySelectorAll('[data-fileunder]').forEach(b=>b.onclick=()=>{ const d=docs.find(x=>x.id===b.dataset.fileunder); const si=v.querySelector('#unk'+d.id+'Inv'); if(!si.value){ toast('Choose the investor first.'); return; } const u=byId[si.value];
          confirmDo(`File "${cleanTitle(d.title)}" under ${u.full_name||u.email}? It stays hidden until you choose the account.`,async()=>{ await api.updateDocument(d.id,{investor_id:u.id,entity_id:null,review_note:'Needs account: '+(distinctGuesses(d.review_note)||'filed by hand')}); toast('Filed under the investor.'); goSub({}); }); });
        v.querySelectorAll('[data-dealdoc]').forEach(b=>b.onclick=()=>{ const d=docs.find(x=>x.id===b.dataset.dealdoc); confirmDo(`Show "${cleanTitle(d.title)}" to everyone who holds ${INV[d.investment_id]?.name||'this deal'}? It is filed as type Other.`,async()=>{ await api.updateDocument(d.id,{investor_id:null,entity_id:null,hidden:false,review_note:null,category:'Other',title:cleanTitle(d.title),sponsor:await docSideFor({investment_id:d.investment_id})}); toast('Now a deal document.'); goSub({}); }); });
        v.querySelectorAll('[data-xdoc]').forEach(b=>b.onclick=()=>{ const d=docs.find(x=>x.id===b.dataset.xdoc); confirmDo(`Delete "${d.title}"?\n\nThe file is removed from storage and investors can no longer open it.`,async()=>{ await api.deleteDocument(d); toast('Document deleted.'); goSub({}); }); });
        const dc=v.querySelector('#docFCat'), dt=v.querySelector('#docFTell'); if(dc){ const syncBank=()=>{ const bank=dc.value==='Bank Form'; if(dt){ dt.disabled=bank; if(bank) dt.checked=false; } const n=v.querySelector('#docFBank'); if(n) n.hidden=!bank; }; dc.addEventListener('change',syncBank); syncBank(); }
        F('#docF',async fd=>{ const own=ownerFrom(fd); const meta={title:fd.get('title'),category:fd.get('category'),period:fd.get('period')||null,investment_id:fd.get('investment_id')||null,...own}; if(needsOwner(meta.category)&&!meta.investor_id&&!meta.entity_id) throw new Error(meta.category+' documents must be sent to one investor or account.'); const file=fd.get('file'); if(LIVE&&!(file&&file.size)) throw new Error('Choose a file');
          if(meta.category==='Bank Form'&&file&&file.size) pdfCheck(file);   /* wave D: the bank-forms storage takes PDFs of 10 MB at most */
          const tell=fd.get('tell')==='1'&&meta.category!=='Bank Form'; const d=await api.uploadDocument(meta,file); let note='Document published.';
          if(tell&&d&&d.id){ try{ note+=' '+await tellInvestors(d.id,meta,byId,ENT); }catch(err){ note+=' The email was not sent: '+(err.message||err); } }
          toast(note); const toSub=(SUBS.find(x=>x[2]===meta.category)||[])[0]||'other'; go('admin',{tab,report:toSub,investor:own.investor_id||(own.entity_id?ENT[own.entity_id]?.investor_id:undefined)}); });

      const inp=v.querySelector('#bulkFiles'); const out=v.querySelector('#bulkReview');
      const invKeys=invs.flatMap(i=>[norm(i.name),norm(i.external_name||'')].filter(k=>k.length>=3).map(k=>[k,i.id])).sort((a,b)=>b[0].length-a[0].length);
      const owners=[...lpsW.filter(u=>u.full_name).map(u=>[norm(u.full_name),{investor_id:u.id}]),...entities.map(e=>[norm(e.name),{investor_id:e.investor_id,entity_id:e.id}])].filter(([k])=>k.length>=5).sort((a,b)=>b[0].length-a[0].length);
      const bulkRows=(await adminData()).rows;
      /* word match (2026-12-07): this company's accounts, limited to the holders of the row's deal when a deal is set */
      const nwcAccts=entities.map(e=>({id:e.id,name:e.name,investor_id:e.investor_id,investor_name:byId[e.investor_id]?.full_name||''}));
      const acctsIn=inv=>{ if(!inv) return nwcAccts; const held=new Set(bulkRows.filter(b=>b.investment_id===inv).map(b=>b.entity_id)); return nwcAccts.filter(a=>held.has(a.id)); };
      /* K-1 rows get the loader's title, "Deal — 2025 K-1 — Account", once the deal, year and account are known; other files keep the file name */
      const autoTitle=r=>{ const e=ENT[r.entity_id], i=INV[r.investment_id]; return r.k1&&r.category==='Tax Document'&&/^20\d\d$/.test(r.period||'')&&e&&i?`${i.name} — ${r.period} K-1 — ${e.name}`:r.stemTitle; };
      const manyAccts=r=>r.category==='Tax Document'&&r.investor_id&&!r.entity_id&&accountsOf(r.investor_id,entities,bulkRows,r.investment_id).length>1;
      let rows=[];
      const build=()=>{ const files=[...inp.files]; const dInv=v.querySelector('#bulkInv').value, dCat=v.querySelector('#bulkCat').value;
        rows=files.map(f=>{ const stem=f.name.replace(/\.[^.]+$/,''); const hay=' '+norm(stem)+' ';
          const inv=dInv||(invKeys.find(([k])=>hay.includes(' '+k+' '))||[])[1]||'';
          const cat=dCat||guessCategory(stem);
          let rest=hay; for(const [k,id] of invKeys) if(id===inv) rest=rest.replace(' '+k+' ',' ');   /* the deal's own name is not the owner's name: "Atlas Fund I LLC - 2025 K-1 - …" must not match the fund's own account (2026-12-07) */
          const hits=owners.filter(([k])=>rest.includes(' '+k+' ')); let own=hits.length?hits[0][1]:{}; let ambiguous=new Set(hits.map(h=>JSON.stringify(h[1]))).size>1, byWords=false;
          if(hits.length>1){ const iv=new Set(hits.map(h=>h[1].investor_id)), en=[...new Set(hits.map(h=>h[1].entity_id).filter(Boolean))]; if(iv.size===1&&en.length===1){ own={investor_id:hits[0][1].investor_id,entity_id:en[0]}; ambiguous=false; } }   /* a person and their own account both matched: the account is the owner */
          if(!hits.length){ const g=guessOwnerByWords(rest,acctsIn(inv)); if(g&&g.ambiguous) ambiguous=true; else if(g){ own=g; byWords=true; } }
          const r={file:f,stemTitle:stem.replace(/[_]+/g,' ').trim(),k1:/\bk[\s\-_]?1\b|schedule k/i.test(stem),titleEdited:false,category:cat,period:guessPeriod(stem),investment_id:inv,investor_id:own.investor_id||'',entity_id:own.entity_id||'',ambiguous,byWords};
          r.title=autoTitle(r); return r; });
        draw(); };
      const bad=r=>needsOwner(r.category)&&!r.investor_id&&!r.entity_id;
      const draw=()=>{ if(!rows.length){ out.innerHTML=''; return; }
        const nBad=rows.filter(bad).length;
        out.innerHTML=`<div class="panel"><header><h3>2. Review ${rows.length} file${rows.length===1?'':'s'}</h3><span class="small muted">${nBad?`<span class="pill warn">${nBad} need an owner</span>`:'<span class="pill good">All rows complete</span>'}</span></header>
        <div class="tablewrap review"><table><thead><tr><th>File</th><th>Title</th><th>Type</th><th>Period</th><th>Investment</th><th>Investor</th><th>Account</th></tr></thead><tbody>
        ${rows.map((r,k)=>`<tr class="${bad(r)?'bad':''}" data-k="${k}"><td class="small wrap-any" style="max-width:220px">${esc(r.file.name)}${r.ambiguous?'<div class="pill warn">several names matched — pick one</div>':''}${r.byWords?'<div class="pill acc">matched by name — check</div>':''}</td><td><input data-f="title" value="${esc(r.title)}" style="min-width:220px"></td><td><select data-f="category">${opts(CATS,r.category)}</select></td><td><input data-f="period" value="${esc(r.period)}" style="width:90px"></td><td><select data-f="investment_id"><option value="">Firm-wide</option>${invOpts(r.investment_id)}</select></td><td><select data-f="investor_id"><option value="">Everyone who holds it</option>${lpsW.filter(u=>!r.investment_id||!bulkRows||bulkRows.some(b=>b.investment_id===r.investment_id&&b.investor_id===u.id)).sort((a,b)=>(a.full_name||'').localeCompare(b.full_name||'')).map(u=>`<option value="${u.id}" ${u.id===r.investor_id?'selected':''}>${esc(u.full_name||u.email||'')}</option>`).join('')}</select></td><td><select data-f="entity_id" ${r.investor_id?'':'disabled'}><option value="">All accounts</option>${accountsOf(r.investor_id,entities).map(e=>`<option value="${e.id}" ${e.id===r.entity_id?'selected':''}>${esc(e.name)}</option>`).join('')}</select>${manyAccts(r)?'<div style="margin-top:4px"><span class="pill warn">choose the account</span></div>':''}</td></tr>`).join('')}
        </tbody></table></div>
        <div class="body"><div class="toolbar"><button class="btn primary" id="bulkGo" ${nBad?'disabled':''}>3. Publish ${rows.length} document${rows.length===1?'':'s'}</button><span class="small muted" id="bulkMsg">${nBad?'Fix the red rows first.':'Files upload one by one; you can keep this page open.'}</span></div></div></div>`;
        out.querySelectorAll('[data-f]').forEach(el=>el.onchange=()=>{ const r=rows[+el.closest('tr').dataset.k]; const f=el.dataset.f; if(f==='investor_id'){ r.investor_id=el.value; r.entity_id=''; r.ambiguous=false; r.byWords=false; } else if(f==='entity_id'){ r.entity_id=el.value; r.ambiguous=false; r.byWords=false; } else r[f]=el.value; if(f==='title') r.titleEdited=true; else if(!r.titleEdited) r.title=autoTitle(r); draw(); });
        const go2=out.querySelector('#bulkGo'); go2.onclick=async()=>{ go2.disabled=true; const msg=out.querySelector('#bulkMsg'); let n=0; const date=v.querySelector('#bulkDate').value||todayISO();
          const tell=!!v.querySelector('#bulkTell')?.checked, made=[];
          for(const r of rows){ try{ const meta={title:r.title,category:r.category,period:r.period||null,investment_id:r.investment_id||null,investor_id:r.entity_id?null:(r.investor_id||null),entity_id:r.entity_id||null,published_on:date}; const d=await api.uploadDocument(meta,r.file); if(d&&d.id) made.push({id:d.id,meta}); n++; msg.textContent=`Uploaded ${n} of ${rows.length}…`; }catch(err){ console.error(err); msg.textContent=`Stopped at "${r.file.name}": ${err.message||err}. ${n} uploaded; the rest were not.${tell?' Nobody was emailed.':''}`; go2.disabled=false; return; } }
          let note=`${n} document${n===1?'':'s'} published.`;
          if(tell&&made.length){ let k=0, told=0, bad=null; for(const m of made){ k++; msg.textContent=`Telling investors… file ${k} of ${made.length}`; try{ const t=await tellInvestors(m.id,m.meta,byId,ENT,true); told+=t; }catch(err){ bad=err.message||String(err); break; } }
            note+=bad?` The emails stopped: ${bad}`:` ${told} email${told===1?'':'s'} sent${LIVE?'':' (demo: counted, not sent)'}.`; }
          toast(note); go('admin',{tab:'documents',report:'uploads'}); };
      };
      inp.onchange=build; v.querySelector('#bulkInv').onchange=build; v.querySelector('#bulkCat').onchange=build;
      };
    }
  }
  if(tab==='update'){
    const [ups,docsAll]=await Promise.all([api.updates(),api.documents()]); const DOC=by(docsAll,'id');
    /* attachments: only documents everyone in the post's scope can open (no owner, not hidden; firm-wide, or the deal's own) */
    const cand=docsAll.filter(z=>!z.hidden&&!z.investor_id&&!z.entity_id); const scope=P.scope||'';
    const optsFor=sc=>cand.filter(z=>!z.investment_id||(sc&&z.investment_id===sc)).map(z=>`<option value="${z.id}">${esc(cleanTitle(z.title))} · ${esc(z.category)}${z.period?' · '+esc(z.period):''}${z.investment_id?'':' · firm-wide'}</option>`).join('');
    body=`<div class="panel"><header><h3>Post a communication</h3></header><div class="body"><form class="stack" id="updF">
      <label>Scope<select name="investment_id" id="updScope"><option value="">Firm-wide</option>${invOpts(scope)}</select></label>
      <label>Title<input name="title" required></label><label>Body<textarea name="body" rows="5" required></textarea></label>
      <label>Attach documents already in the portal<select name="document_ids" id="updDocs" multiple size="6">${optsFor(scope)}</select><span class="small muted">Hold Ctrl (⌘ on Mac) to pick several. Only documents everyone in this scope can open are listed.</span></label>
      <label>Upload new files<input name="files" type="file" id="updFiles" multiple accept=".pdf,.xlsx,.xls,.docx,.csv"><span class="small muted">Each file is filed under Documents → Other for this scope, then linked here.</span></label>
      <div><button class="btn primary" type="submit">Publish communication</button></div></form></div></div>
    <div class="panel"><header><h3>Posted communications</h3></header><div class="tablewrap"><table><thead><tr><th>Posted</th><th>Scope</th><th>Title</th><th class="r">Attachments</th><th></th></tr></thead><tbody>
      ${ups.map(u=>{ const ds=(u.document_ids||[]).map(id=>DOC[id]).filter(Boolean); return `<tr><td>${fmt.date(u.posted_on)}</td><td>${esc(INV[u.investment_id]?.name||'Firm-wide')}</td><td style="white-space:normal">${esc(u.title)}</td><td class="r num" title="${esc(ds.map(z=>cleanTitle(z.title)).join('\n'))}">${ds.length||''}</td><td><div class="acts"><button class="btn sm danger" data-udel="${u.id}">Delete</button></div></td></tr>`; }).join('')||'<tr><td colspan="5" class="empty">No investor communications yet.</td></tr>'}
    </tbody></table></div></div>`;
    after=()=>{ const sc=v.querySelector('#updScope'), dsel=v.querySelector('#updDocs'); sc.onchange=()=>{ dsel.innerHTML=optsFor(sc.value); };
      F('#updF',async fd=>{ const inv=fd.get('investment_id')||null; const ids=fd.getAll('document_ids').filter(Boolean); const files=fd.getAll('files').filter(f=>f&&f.size);
        for(const f of files){ const d=await api.uploadDocument({title:fileTitle(f.name),category:'Other',period:null,investment_id:inv,sponsor:SIDE},f);   /* a post is one company's, so its attachments are too */ if(d?.id) ids.push(d.id); }
        await api.addUpdate({investment_id:inv,title:fd.get('title'),body:fd.get('body'),document_ids:ids}); toast(ids.length?`Communication published with ${ids.length} attachment${ids.length===1?'':'s'}.`:'Communication published.'); go('admin',{tab}); });
      v.querySelectorAll('[data-udel]').forEach(b=>b.onclick=()=>confirmDo('Delete this update? Attached documents stay under Documents.',async()=>{ await api.deleteUpdate(b.dataset.udel); toast('Update deleted.'); go('admin',{tab}); })); };
  }

  /* Offerings */
  if(tab==='offerings'){
    const offs=await api.offerings(); const ed=P.edit?offs.find(o=>o.id===P.edit):null; const o=ed||{};
    body=`<div class="panel"><header><h2>Offerings</h2></header><div class="tablewrap"><table><thead><tr><th>Offering</th><th>Status</th><th class="r">Target raise</th><th class="r">Min</th><th>Closes</th><th></th></tr></thead><tbody>${offs.map(o=>`<tr><td><b>${esc(o.name)}</b><div class="small muted">${esc(o.market||'')}</div></td><td>${offPill(o.status)}</td><td class="r num">${fmt.usd(o.target_raise)}</td><td class="r num">${fmt.usd(o.min_investment)}</td><td>${fmt.date(o.closes_on)}</td><td><div class="acts"><button class="btn sm" data-oedit="${o.id}">Edit</button><button class="btn sm danger" data-odel="${o.id}">Delete</button></div></td></tr>`).join('')||'<tr><td colspan="6" class="empty">No offerings.</td></tr>'}</tbody></table></div></div>
    <div class="panel"><header><h3>${ed?'Edit offering':'New offering'}</h3>${ed?'<button class="btn sm" id="cancelEdit">Cancel</button>':''}</header><div class="body"><form class="stack" id="offF">
      <div class="row"><label>Name<input name="name" required value="${esc(o.name||'')}"></label><label>Location<input name="market" value="${esc(o.market||'')}"></label></div>
      <div class="row"><label>Strategy<input name="strategy" value="${esc(o.strategy||'')}" placeholder="Value-add, core-plus …"></label><label>Status<select name="status">${opts(['Coming Soon','Open','Closing Soon','Closed'],o.status)}</select></label></div>
      <label>Summary<textarea name="summary" rows="3">${esc(o.summary||'')}</textarea></label>
      <div class="row"><label>Preferred return %<input name="pref_return" type="number" step="0.1" value="${o.pref_return??''}"></label><label>Equity multiple (x)<input name="equity_multiple" type="number" step="0.01" value="${o.equity_multiple??''}"></label></div>
      <div class="row"><label>Target IRR %<input name="target_irr" type="number" step="0.1" value="${o.target_irr??''}"></label><label>Target CoC %<input name="target_coc" type="number" step="0.1" value="${o.target_coc??''}"></label></div>
      <div class="row"><label>Target raise ($)<input name="target_raise" type="number" value="${o.target_raise??''}"></label><label>Minimum ($)<input name="min_investment" type="number" value="${o.min_investment??''}"></label></div>
      <div class="row"><label>Hold (years)<input name="hold_years" type="number" value="${o.hold_years??''}"></label><label>Closes on<input name="closes_on" type="date" value="${o.closes_on||''}"></label></div>
      <label>Offering memorandum (storage path in the documents bucket)<input name="deck_path" value="${esc(o.deck_path||'')}" placeholder="offerings/riverbend-om.pdf"></label>
      <div><button class="btn primary" type="submit">Save offering</button></div></form></div></div>`;
    after=()=>{
      v.querySelectorAll('[data-oedit]').forEach(b=>b.onclick=()=>go('admin',{tab,edit:b.dataset.oedit}));
      v.querySelectorAll('[data-odel]').forEach(b=>b.onclick=()=>confirmDo('Delete this offering and its interest requests?',async()=>{ await api.deleteOffering(b.dataset.odel); toast('Offering deleted.'); go('admin',{tab}); }));
      const c=v.querySelector('#cancelEdit'); if(c) c.onclick=()=>go('admin',{tab});
      F('#offF',async fd=>{ await api.saveOffering({...(ed?{id:ed.id}:{}),name:fd.get('name'),market:fd.get('market')||null,strategy:fd.get('strategy')||null,summary:fd.get('summary')||null,pref_return:num(fd.get('pref_return')),equity_multiple:num(fd.get('equity_multiple')),target_raise:num(fd.get('target_raise')),min_investment:num(fd.get('min_investment')),target_irr:num(fd.get('target_irr')),target_coc:num(fd.get('target_coc')),hold_years:num(fd.get('hold_years')),status:fd.get('status'),closes_on:fd.get('closes_on')||null,deck_path:fd.get('deck_path')||null}); toast('Offering saved.'); go('admin',{tab}); });
    };
  }

  /* Interest */
  if(tab==='interest'){
    const [interest,regs,stReg]=await Promise.all([api.interestRequests(),api.registrations(),api.settings()]);
    const RSTAT=['New','Contacted','Converted','Declined']; const rf=P.rstatus||'open';
    const regRows=regs.filter(r=>rf==='all'||(rf==='open'?(r.status==='New'||r.status==='Contacted'):r.status===rf));
    const acc={yes:'<span class="pill good">Accredited</span>',no:'<span class="pill warn">Not accredited</span>',unsure:'<span class="pill">Not sure</span>'};
    body=`<div class="panel"><header><h2>Registrations (${regRows.length}${regRows.length!==regs.length?' of '+regs.length:''})</h2><div class="toolbar"><span class="small muted">Public form is ${stReg.registration_open==='true'?'<b>on</b>':'<b>off</b>'} (Settings)</span><select id="rStatus">${[['open','New + Contacted'],['all','All'],...RSTAT.map(x=>[x,x])].map(([k,l])=>`<option value="${k}" ${k===rf?'selected':''}>${l}</option>`).join('')}</select><button class="btn sm" id="csvReg">Download CSV</button></div></header>
      <div class="tablewrap"><table class="sortable"><thead><tr><th>When</th><th>Name</th><th>Contact</th><th>Accredited</th><th class="r">Amount</th><th>Heard from · message</th><th>Status</th><th>Note</th><th></th></tr></thead><tbody>
      ${regRows.map(r=>`<tr><td>${fmt.date(r.created_at)}</td><td><b>${esc(r.full_name)}</b>${r.entity_name?`<div class="small muted">${esc(r.entity_name)}</div>`:''}</td><td class="small">${esc(r.email)}${r.phone?'<br>'+esc(r.phone):''}</td><td>${acc[r.accredited]||'<span class="muted">—</span>'}</td><td class="r num">${r.amount!=null?fmt.usd(r.amount):'—'}</td><td class="small" style="white-space:normal;max-width:260px">${esc(r.heard_from||'')}${r.message?`<div class="muted">${esc(r.message)}</div>`:''}</td><td><select data-rstat="${r.id}" style="min-width:120px">${RSTAT.map(x=>`<option ${x===r.status?'selected':''}>${x}</option>`).join('')}</select></td><td><input data-rnote="${r.id}" value="${esc(r.admin_note||'')}" placeholder="Note" style="min-width:140px"></td><td class="r">${r.status!=='Converted'?`<button class="btn sm" data-rconv="${r.id}">Add as investor</button>`:''}</td></tr>`).join('')||'<tr><td colspan="9" class="empty">No registrations.</td></tr>'}
      </tbody></table></div></div>
    `+`<div class="panel"><header><h2>Interest requests (${interest.length})</h2></header><div class="tablewrap"><table><thead><tr><th>When</th><th>Investor</th><th>Offering</th><th class="r">Amount</th><th>Note</th></tr></thead><tbody>${interest.map(r=>`<tr><td>${fmt.date(r.created_at)}</td><td><b>${esc(r.investor?.full_name||'')}</b><div class="small muted">${esc(r.investor?.email||'')}</div></td><td>${esc(r.offering?.name||'')}</td><td class="r num">${fmt.usd(r.amount)}</td><td class="muted" style="white-space:normal">${esc(r.note||'')}</td></tr>`).join('')||'<tr><td colspan="5" class="empty">No interest requests yet.</td></tr>'}</tbody></table></div></div>`;
    after=()=>{ const re=o=>go('admin',{tab:'interest',rstatus:rf,...o});
      v.querySelector('#rStatus').onchange=e=>re({rstatus:e.target.value});
      v.querySelector('#csvReg').onclick=()=>downloadCSV('registrations',['Received','Name','Email','Phone','Entity','Accredited','Amount','Heard from','Message','Status','Note'],regRows.map(r=>[r.created_at,r.full_name,r.email,r.phone||'',r.entity_name||'',r.accredited||'',r.amount==null?'':Number(r.amount),r.heard_from||'',r.message||'',r.status,r.admin_note||'']));
      v.querySelectorAll('[data-rstat]').forEach(x=>x.onchange=async()=>{ try{ await api.updateRegistration(x.dataset.rstat,{status:x.value}); toast('Status saved.'); }catch(err){ toast('Error: '+(err.message||err)); } });
      v.querySelectorAll('[data-rnote]').forEach(x=>x.onchange=async()=>{ try{ await api.updateRegistration(x.dataset.rnote,{admin_note:x.value||null}); toast('Note saved.'); }catch(err){ toast('Error: '+(err.message||err)); } });
      v.querySelectorAll('[data-rconv]').forEach(b=>b.onclick=()=>{ const r=regs.find(x=>x.id===b.dataset.rconv); if(lps.some(u=>(u.email||'').toLowerCase()===r.email.toLowerCase())){ toast('An investor with this email already exists.'); return; }
        confirmDo(`Add ${r.full_name} (${r.email}) as an investor? They can then sign in with that email; positions are added separately.`,async()=>{ await api.addInvestor({full_name:r.full_name,email:r.email,phone:r.phone||null,entity_name:r.entity_name||null,sponsor:r.sponsor||viewSide()||SIDE}); await api.updateRegistration(r.id,{status:'Converted'}); S.cache={}; toast('Investor added.'); re({}); }); });
    };
  }

  /* Settings: welcome message and IR contact */
  /* Reports (phase 2 item 5): four Finance exports with filters; the screen shows the first 500 rows, the CSV has all */
  if(tab==='reports'){
    const d=await adminData(); const txns=await api.transactionsAll();
    const REPORTS=[['positions','Positions by deal'],['distributions','Distributions by period'],['investors','Investor summary'],['tax','Annual tax report'],['ledger','Full ledger']];
    let taxYear='', taxYears=[];   /* Annual tax report: the chosen tax year and the years the ledger covers */
    const k1F=['missing','onfile'].includes(P.k1)?P.k1:'all';   /* Annual tax report: K-1 filter */
    const r=REPORTS.some(([k])=>k===P.report)?P.report:'positions'; const inv=P.inv||'all', cls=P.cls||'all', group=P.group||'deal', type=P.type||'all', asof=P.asof||'', qf=norm(P.q||'');
    const sel=resolvePeriod(P); const usePeriod=r==='distributions'||r==='ledger';
    const POS=by(d.rows,'position_id');
    const inDeal=b=>(inv==='all'||b.investment_id===inv)&&(cls==='all'||b.share_class_id===cls);
    const T=txns.map(t=>({...t,b:POS[t.position_id]})).filter(t=>t.b&&inDeal(t.b)&&(!usePeriod||(t.date_of_record>=sel.start&&t.date_of_record<=sel.end)));
    const money=n=>Math.round(Number(n||0)*100)/100;
    let headers=[], rows=[], tot=null, note='';
    if(r==='positions'){
      /* current balances from the view, or recomputed from the ledger as of a date */
      let bs=d.rows.filter(inDeal);
      if(asof){ bs=statementRows(bs,txns,'1900-01-01',asof).map(x=>({...x.p,contributed:x.opening+x.contributions,distributed:sum((txByPos(txns).get(x.p.position_id)||[]).filter(t=>isDist(t)&&t.date_of_record<=asof),t=>t.amount),capital_balance:x.closing,units:x.units,ownership_pct:null})); note=`Balances as of ${fmt.date(asof)}, recomputed from the ledger (ownership % not available for a past date).`; }
      bs=bs.filter(b=>!qf||norm((b.investor?.full_name||'')+' '+(b.investor?.email||'')+' '+(b.entity_name||'')).includes(qf)).sort((a,b)=>(a.investment?.sort_order||0)-(b.investment?.sort_order||0)||String(a.investment?.name).localeCompare(String(b.investment?.name))||String(a.investor?.full_name||'').localeCompare(String(b.investor?.full_name||'')));
      headers=['Deal','Class','Investor','Email','Entity','Units','Committed','Contributed','Distributed','Ownership %','Invested on','Last distribution'];
      rows=bs.map(b=>[b.investment?.name||'',b.class_name||'',b.investor?.full_name||'',b.investor?.email||'',b.entity_name||'',Number(b.units||0),money(b.committed),money(b.contributed),money(b.distributed),b.ownership_pct==null?'':Number(b.ownership_pct),b.invested_on||'',b.last_distribution_on||'']);
      tot={label:`${bs.length} positions · ${new Set(bs.map(b=>b.investor_id)).size} investors`,cells:{6:sum(bs,b=>b.committed),7:sum(bs,b=>b.contributed),8:sum(bs,b=>b.distributed)}};
    }
    if(r==='distributions'){
      const D=T.filter(isDist); const g={};
      const keyOf=t=>group==='deal'?[t.b.investment?.name||'',t.b.class_name||'']:group==='investor'?[t.b.investor?.full_name||'',t.b.investor?.email||'']:group==='type'?[t.classification||'General','']:group==='month'?[paidOn(t).slice(0,7),'']:group==='year'?[paidOn(t).slice(0,4),'']:[t.b.entity_name||'',t.b.investor?.full_name||''];
      for(const t of D){ const k=keyOf(t); const id=k.join('|'); const x=g[id]||(g[id]={k,n:0,amt:0,roc:0,inc:0,positions:new Set()}); x.n++; x.amt+=Number(t.amount||0); if(t.classification==='Return of Capital') x.roc+=Number(t.amount||0); else x.inc+=Number(t.amount||0); x.positions.add(t.position_id); }
      const lbl={deal:['Deal','Class'],investor:['Investor','Email'],type:['Classification',''],month:['Month',''],year:['Year',''],entity:['Entity','Investor']}[group];
      headers=[lbl[0],lbl[1],'Payments','Positions','Income distributions','Return of capital','Total'].filter(Boolean);
      const list=Object.values(g).sort((a,b)=>b.amt-a.amt);
      rows=list.map(x=>[x.k[0],...(lbl[1]?[x.k[1]]:[]),x.n,x.positions.size,money(x.inc),money(x.roc),money(x.amt)]);
      tot={label:`${D.length} payments · ${fmt.date(sel.start)} – ${fmt.date(sel.end)}`,cells:{[headers.length-3]:sum(list,x=>x.inc),[headers.length-2]:sum(list,x=>x.roc),[headers.length-1]:sum(list,x=>x.amt)}};
      note='Grouped by date sent (date of record when no date sent). Income = preferred return, general, sale, refinance.';
    }
    if(r==='investors'){
      const people=d.lps.filter(u=>!qf||norm((u.full_name||'')+' '+(u.email||'')).includes(qf)).map(u=>{ const bs=d.rows.filter(b=>b.investor_id===u.id&&inDeal(b)); return {u,bs,t:totals(bs)}; }).filter(x=>x.bs.length||inv==='all'&&cls==='all');
      headers=['Investor','Email','Company','Phone','Access','Entities','Deals','Positions','Committed','Contributed','Distributed','First investment','Last distribution'];
      rows=people.map(({u,bs,t})=>[u.full_name||'',u.email||'',u.sponsor||'',u.phone||'',u.portal_status==='Blocked'?'Blocked':isActivated(u)?'Activated':linkSent(u)?'Link sent, not set up':u.email?'Can sign in':'No email',new Set(bs.map(b=>b.entity_id||'')).size,new Set(bs.map(b=>b.investment_id)).size,bs.length,money(t.committed),money(t.contributed),money(t.distributed),bs.map(b=>b.invested_on).filter(Boolean).sort()[0]||'',bs.map(b=>b.last_distribution_on).filter(Boolean).sort().pop()||'']);
      tot={label:`${people.length} investors`,cells:{8:sum(people,x=>x.t.committed),9:sum(people,x=>x.t.contributed),10:sum(people,x=>x.t.distributed)}};
    }
    if(r==='tax'){
      /* Annual tax report (Lena, 2026-12-04): for K-1 / tax-return preparation. One row per ACCOUNT (the LLC, trust, IRA or person that
         actually invested) per deal and share class, this company's investors, figures from the ledger as of 31 Dec of the tax year. The account
         name leads so nobody files a K-1 under the contact's own name when the investment was made through an entity. */
      taxYears=[...new Set(txns.map(t=>String(t.date_of_record||'').slice(0,4)).filter(y=>/^\d{4}$/.test(y)))].sort().reverse();
      const lastFull=String(new Date().getFullYear()-1); taxYear=P.year&&taxYears.includes(String(P.year))?String(P.year):(taxYears.includes(lastFull)?lastFull:(taxYears[0]||lastFull));
      const ys=`${taxYear}-01-01`, ye=`${taxYear}-12-31`;
      const inDealOnly=b=>inv==='all'||b.investment_id===inv;
      const life=statementRows(d.rows.filter(inDealOnly),txns,'1900-01-01',ye);                 /* every position with ledger rows up to year end, all investors (class totals) */
      const inYear=new Map(statementRows(d.rows.filter(inDealOnly),txns,ys,ye).map(x=>[x.p.position_id,x]));
      const clsUnits={}; for(const x of life){ const k=x.p.share_class_id||x.p.position_id; clsUnits[k]=(clsUnits[k]||0)+Number(x.units||0); }
      /* K-1 on file (Lena, 2026-12-07): does the portal hold a tax document for this account, deal and tax year? Counted per account + deal
         (a K-1 is issued per account per deal, so every class row of the account shows the same answer). A document filed under the investor
         with no account counts for that investor's rows in the deal. Hidden files (Document uploads → needs owner) do not count as on file. */
      const k1Yr=z=>(String(z.period||'').match(/20\d\d/)||[''])[0]; const K1={}, K1H={};
      for(const z of d.docs){ if(z.category!=='Tax Document'||!z.investment_id||k1Yr(z)!==taxYear) continue;
        if(z.hidden){ if(z.investor_id){ const k=z.investor_id+'|'+z.investment_id; K1H[k]=(K1H[k]||0)+1; } continue; }
        const o=z.entity_id?'e:'+z.entity_id:z.investor_id?'u:'+z.investor_id:''; if(!o) continue; const k=o+'|'+z.investment_id; K1[k]=(K1[k]||0)+1; }
      const k1N=b=>(b.entity_id?K1['e:'+b.entity_id+'|'+b.investment_id]||0:0)+(K1['u:'+b.investor_id+'|'+b.investment_id]||0);
      const k1Of=b=>{ const n=k1N(b); return n>1?`On file (${n})`:n?'On file':K1H[b.investor_id+'|'+b.investment_id]?'Needs owner':'Missing'; };
      const bs=life.filter(x=>(Number(x.units)>0||Math.abs(x.closing)>0.004||x.n>0))
        .filter(x=>!qf||norm((x.p.entity_name||'')+' '+(x.p.investor?.full_name||'')+' '+(x.p.investor?.email||'')).includes(qf))
        .filter(x=>k1F==='all'||(k1F==='missing')===(k1N(x.p)===0))
        .sort((a,b)=>(a.p.investment?.sort_order||0)-(b.p.investment?.sort_order||0)||String(a.p.investment?.name||'').localeCompare(String(b.p.investment?.name||''))||String(a.p.entity_name||a.p.investor?.full_name||'').localeCompare(String(b.p.entity_name||b.p.investor?.full_name||''))||String(a.p.class_name||'').localeCompare(String(b.p.class_name||'')));
      headers=['Deal','Issuing entity','Account (name on the K-1)','K-1 on file','Account type','Contact','Contact email','Class','Units at year end','Ownership % at year end','Contributions in year','Distributions in year','of which return of capital','Capital balance at year end','Contributed to date','First investment'];
      rows=bs.map(x=>{ const p=x.p, y=inYear.get(p.position_id), e=p.entity; const acct=e?e.name:(p.entity_name||((p.investor?.full_name||'')+' (no account on file)')); const cu=clsUnits[p.share_class_id||p.position_id]||0;
        return [p.investment?.name||'',p.investment?.external_name||'',acct,k1Of(p),e?.legal_type||'',p.investor?.full_name||'',p.investor?.email||'',p.class_name||'',Number(x.units||0),cu>0?Number(x.units||0)/cu*100:'',money(y?y.contributions:0),money(y?y.distributions:0),money(y?y.roc:0),money(x.closing),money(x.contributions),p.invested_on||'']; });
      const k1Acc=new Map(); for(const x of bs) k1Acc.set((x.p.entity_id||'u:'+x.p.investor_id)+'|'+x.p.investment_id,k1N(x.p)>0);   /* one answer per account + deal */
      const k1Have=[...k1Acc.values()].filter(Boolean).length, k1Miss=k1Acc.size-k1Have;
      tot={label:`${bs.length} account${bs.length===1?'':'s'} × class${bs.length===1?'':'es'} · ${new Set(bs.map(x=>x.p.investor_id)).size} investors · tax year ${taxYear} · K-1 ${taxYear} on file for ${k1Have} of ${k1Acc.size} account${k1Acc.size===1?'':'s'}${k1Miss?` · ${k1Miss} missing`:''}`,cells:{10:sum(bs,x=>(inYear.get(x.p.position_id)||{}).contributions||0),11:sum(bs,x=>(inYear.get(x.p.position_id)||{}).distributions||0),12:sum(bs,x=>(inYear.get(x.p.position_id)||{}).roc||0),13:sum(bs,x=>x.closing)}};
      note=`${viewSide()?esc(viewSide())+' investors only':'Investors of both companies'}; one row per account and share class; figures from the ledger as of 31 Dec ${taxYear}. The Account column is the name the K-1 is issued to. K-1 on file: the portal holds a tax document for that account, deal and tax year (a number = several files; "Needs owner" = a file waits under Documents → Document uploads). Ownership % is within the share class, every investor counted.`;
    }
    if(r==='ledger'){
      const L=T.filter(t=>type==='all'||(type==='dist'?isDist(t):type==='contrib'?(t.activity==='Investment'||t.activity==='Transfer In'):t.activity===type)).filter(t=>!qf||norm((t.b.investor?.full_name||'')+' '+(t.b.entity_name||'')+' '+(t.note||'')).includes(qf)).sort((a,b)=>b.date_of_record.localeCompare(a.date_of_record)||String(a.id).localeCompare(String(b.id)));
      headers=['Date of record','Date sent','Deal','Class','Investor','Email','Entity','Activity','Classification','Units','Amount','Note','Source','Ledgerly txn ID'];
      rows=L.map(t=>[t.date_of_record,t.date_sent||'',t.b.investment?.name||'',t.b.class_name||'',t.b.investor?.full_name||'',t.b.investor?.email||'',t.b.entity_name||'',actName(t.activity),t.classification||'',Number(t.units||0),t.amount==null?'':money(t.amount),t.note||'',t.source||'',t.external_txn_id||'']);
      tot={label:`${L.length} rows · ${fmt.date(sel.start)} – ${fmt.date(sel.end)}`,cells:{10:sum(L,t=>t.amount)}};
    }
    const isMoney=(h)=>/Committed|Contribut|Distributed|Distributions|distributions|return of capital|Return of capital|balance|^Total$|^Amount$/.test(h);
    const cell=(v,h)=>typeof v==='number'?`<td class="r num">${isMoney(h)?fmt.usd2(v):/Ownership/.test(h)?fmt.pct(v,4):fmt.units(v)}</td>`:h==='K-1 on file'?`<td><span class="pill ${/^On file/.test(v)?'good':v==='Missing'?'bad':'warn'}">${esc(String(v))}</span></td>`:`<td>${esc(String(v))}</td>`;
    body=`<div class="panel"><div class="body">
      <div class="folders" style="margin-bottom:10px">${REPORTS.map(([k,l])=>`<button class="${k===r?'active':''}" data-rep="${k}">${l}</button>`).join('')}<button data-rep="positions-tab">Positions</button></div>
      <div class="toolbar">
        <select id="rInv"><option value="all">All deals</option>${invOpts(inv)}</select>
        ${r==='tax'?`<select id="rYear" aria-label="Tax year">${(taxYears.length?taxYears:[taxYear]).map(y=>`<option value="${y}" ${y===taxYear?'selected':''}>Tax year ${y}</option>`).join('')}</select><select id="rK1" aria-label="K-1 filter">${[['all','All accounts'],['missing','K-1 missing'],['onfile','K-1 on file']].map(([k,l])=>`<option value="${k}" ${k===k1F?'selected':''}>${l}</option>`).join('')}</select>`:`<select id="rCls"><option value="all">All classes</option>${classes.filter(c=>inv==='all'||c.investment_id===inv).map(c=>`<option value="${c.id}" ${c.id===cls?'selected':''}>${esc((inv==='all'?(INV[c.investment_id]?.name||'')+' · ':'')+c.name)}</option>`).join('')}</select>`}
        ${usePeriod?periodToolbar(sel,sel.custom):''}
        ${r==='distributions'?`<select id="rGroup">${[['deal','By deal and class'],['investor','By investor'],['entity','By entity'],['type','By classification'],['month','By month'],['year','By year']].map(([k,l])=>`<option value="${k}" ${k===group?'selected':''}>${l}</option>`).join('')}</select>`:''}
        ${r==='ledger'?`<select id="rType">${[['all','All activity'],['contrib','Contributions'],['dist','Distributions'],['Capital Balance Adjustment','Adjustments'],['Transfer In','Transfers in'],['Transfer Out','Transfers out'],['Conversion To','Conversions to'],['Conversion From','Conversions from']].map(([k,l])=>`<option value="${k}" ${k===type?'selected':''}>${l}</option>`).join('')}</select>`:''}
        ${r==='positions'?`<label style="display:inline-flex;align-items:center;gap:6px;font-size:13px">As of<input type="date" id="rAsof" value="${esc(asof)}" style="width:auto"></label>`:''}
        ${r!=='distributions'?`<input type="search" id="rQ" placeholder="Filter by name, email, entity" value="${esc(P.q||'')}" style="width:220px">`:''}
        <button class="btn primary" id="rCsv">Download CSV (${rows.length} rows)</button>
      </div>
      <p class="small muted" style="margin:10px 0 0">${esc(tot?.label||'')}${note?' · '+esc(note):''}${rows.length>500?' · showing the first 500 rows on screen; the CSV has all '+rows.length+'.':''}</p></div>
      <div class="tablewrap tall"><table class="sortable" id="repTbl"><thead><tr>${headers.map(h=>`<th class="${isMoney(h)||/Units|Ownership|Payments|Positions|Entities|Deals/.test(h)?'r':''}">${esc(h)}</th>`).join('')}</tr></thead><tbody>
        ${rows.slice(0,500).map(row=>`<tr>${row.map((v,i)=>cell(v,headers[i])).join('')}</tr>`).join('')||`<tr><td colspan="${headers.length}" class="empty">No rows match.</td></tr>`}
        ${tot&&rows.length?`<tr class="total"><td colspan="${Math.min(...Object.keys(tot.cells).map(Number))}">Total</td>${headers.map((h,i)=>i<Math.min(...Object.keys(tot.cells).map(Number))?'':(tot.cells[i]!=null?`<td class="r num">${fmt.usd2(tot.cells[i])}</td>`:'<td></td>')).join('')}</tr>`:''}
      </tbody></table></div></div>`;
    after=()=>{
      const st={report:r,inv,cls,group,type,asof,year:taxYear,k1:k1F,q:P.q||'',start:sel.start,end:sel.end,label:sel.label,custom:sel.custom};
      const re=o=>go('admin',{tab:'reports',...st,...o});
      v.querySelectorAll('[data-rep]').forEach(b=>b.onclick=()=>b.dataset.rep==='positions-tab'?go('admin',{tab:'positions'}):re({report:b.dataset.rep}));
      v.querySelector('#rInv').onchange=e=>re({inv:e.target.value,cls:'all'}); const rc=v.querySelector('#rCls'); if(rc) rc.onchange=e=>re({cls:e.target.value}); const ry=v.querySelector('#rYear'); if(ry) ry.onchange=e=>re({year:e.target.value}); const rk=v.querySelector('#rK1'); if(rk) rk.onchange=e=>re({k1:e.target.value});
      const g=v.querySelector('#rGroup'); if(g) g.onchange=e=>re({group:e.target.value}); const ty=v.querySelector('#rType'); if(ty) ty.onchange=e=>re({type:e.target.value});
      const ao=v.querySelector('#rAsof'); if(ao) ao.onchange=e=>re({asof:e.target.value}); const q=v.querySelector('#rQ'); if(q) q.onchange=e=>re({q:e.target.value});
      wirePeriod(v,per=>re(per));
      v.querySelector('#rCsv').onclick=()=>downloadCSV(r==='tax'?`annual-tax-${inv!=='all'?(INV[inv]?.name||'').replace(/\W+/g,'_'):'all-deals'}-${taxYear}${k1F==='all'?'':'-k1-'+k1F}`:`${r}${inv!=='all'?'-'+(INV[inv]?.name||'').replace(/\W+/g,'_'):''}${usePeriod?'-'+sel.start+'_'+sel.end:''}${r==='positions'&&asof?'-asof-'+asof:''}`,headers,rows);
    };
  }
  /* Statements: every investor's account statement for a period, printable to one PDF (page per investor) */
  if(tab==='statements'){
    const d=await adminData(); const [txAll,st]=await Promise.all([api.transactionsAll(),api.settings()]);
    const CLS_OF=new Map(d.rows.map(b=>[b.position_id,b.class_name])), txns=markDiscounts(txAll.map(t=>({...t})),t=>CLS_OF.get(t.position_id));   /* the Class D discount's label, as on the investor's own statement */
    const sel=resolvePeriod(P); const inv=P.inv||'all', who=P.who||'';
    let people=d.lps.filter(u=>d.rows.some(b=>b.investor_id===u.id&&(inv==='all'||b.investment_id===inv))); if(who) people=people.filter(u=>u.id===who);
    people.sort((a,b)=>String(a.full_name||a.email||'').localeCompare(String(b.full_name||b.email||'')));
    const DV=by(d.deals,'id');   /* statements go to investors, so they follow "Investors see": full deals in full, an "amount" deal as one line, a hidden deal not at all */
    const stmts=people.map(u=>{ const mine=d.rows.filter(b=>b.investor_id===u.id&&(inv==='all'||b.investment_id===inv)); return {u,rows:statementRows(mine.filter(b=>viewOf(DV[b.investment_id])==='full'),txns,sel.start,sel.end),limited:limitedFrom(mine,DV).map(l=>({...l,contributed:Number(l.contributed)||0}))}; }).filter(x=>x.rows.length||x.limited.length);
    const n=stmts.length, pages=stmts.filter(x=>x.rows.some(r=>r.activity.length)).length;
    const shown=who?stmts:[]; const printSet=who?stmts:stmts;   /* on screen: a list; the full statements render only for print (or the one investor chosen) */
    body=`<div class="panel noprint"><div class="body"><div class="toolbar">${periodToolbar(sel,sel.custom)}<select id="stInv"><option value="all">All deals</option>${invOpts(inv)}</select>
        <div style="width:min(360px,100%)">${pick('stWho','who',lpItems,{sel:who,blank:'All investors',required:false})}</div><button class="btn primary" id="stPrint" type="button">${who?'Download PDF':`Print all (${n})`}</button>${who?'<button class="btn" id="stClear" type="button">Back to all</button>':''}</div>
      <p class="small muted" style="margin:10px 0 0">${n} statement${n===1?'':'s'} for ${esc(sel.label)} · ${pages} with activity in the period. ${who?'"Download PDF" prints this one statement.':'"Print all" opens the browser\'s print dialog with every statement, one page per investor; choose "Save as PDF" for a single file. Choose Preview to see one on screen.'} ${inv!=='all'?'Only positions in the selected deal are included. ':''}Investors see the same statement under Dashboard → Account statement.${d.deals.some(z=>viewOf(z)!=='full')?' <span data-view-note>A deal set to Amount only shows as one line (amount invested); a Hidden deal is left out.</span>':''}</p></div></div>
      ${who?'':`<div class="panel screenonly"><div class="tablewrap tall"><table class="sortable" id="stTbl"><thead><tr><th>Investor</th><th>Entities</th><th class="r">Positions</th><th class="r">Opening</th><th class="r">Contributions</th><th class="r">Distributions</th><th class="r">Closing balance</th><th class="r">Activity rows</th><th></th></tr></thead><tbody>
        ${stmts.map(x=>`<tr><td><b>${esc(x.u.full_name||x.u.email||'')}</b><div class="small muted">${esc(x.u.email||'no email')}</div></td><td class="small">${esc([...new Set([...x.rows.map(r=>r.p.entity_name),...x.limited.map(l=>l.entity_name)].filter(Boolean))].join(', '))}</td><td class="r num">${x.rows.length+x.limited.length}</td><td class="r num">${fmt.usd(sum(x.rows,r=>r.opening))}</td><td class="r num">${fmt.usd(sum(x.rows,r=>r.contributions))}</td><td class="r num">${fmt.usd(sum(x.rows,r=>r.distributions))}</td><td class="r num"><b>${fmt.usd(sum(x.rows,r=>r.closing))}</b></td><td class="r num">${sum(x.rows,r=>r.activity.length)}</td><td class="r"><button class="btn sm" data-stprev="${x.u.id}">Preview</button></td></tr>`).join('')||'<tr><td colspan="9" class="empty">No statements for this selection.</td></tr>'}
      </tbody></table></div></div>`}
      ${shown.length?`<div id="stList" style="display:grid;gap:18px">${shown.map(x=>statementHTML({investor:x.u,rows:x.rows,limited:x.limited,period:sel,st})).join('')}</div>`:''}
      ${who?'':`<div class="printonly" id="stPrintArea"></div>`}`;   /* filled when Print all is clicked: 370 statements are not built on every render */
    after=()=>{ const re=o=>go('admin',{tab:'statements',start:sel.start,end:sel.end,label:sel.label,custom:sel.custom,inv,who,...o});
      wirePeriod(v,per=>re(per)); v.querySelector('#stInv').onchange=e=>re({inv:e.target.value}); v.querySelector('#stWho').onchange=e=>re({who:e.target.value});
      v.querySelector('#stPrint').onclick=()=>{ const a=v.querySelector('#stPrintArea'); if(a&&!a.childElementCount) a.innerHTML=printSet.map(x=>statementHTML({investor:x.u,rows:x.rows,limited:x.limited,period:sel,st})).join(''); window.print(); }; const c=v.querySelector('#stClear'); if(c) c.onclick=()=>re({who:''});
      v.querySelectorAll('[data-stprev]').forEach(b=>b.onclick=()=>re({who:b.dataset.stprev})); };
  }
  if(tab==='feedback'){
    const rows=S.feedback?await api.feedback():[]; const may=canEditRole(effRole())&&!S.viewAs; const ff=P.fstatus||'open';
    const shown=rows.filter(r=>ff==='all'||(ff==='open'?(r.status==='new'||r.status==='needs_fix'):r.status===ff));
    const pillOf=r=>`<span class="pill ${r.status==='done'?'good':r.status==='needs_fix'?'warn':''}">${FB_STATUS[r.status]||esc(r.status)}</span>`;
    const acts=r=>!may?'':[r.status!=='needs_fix'?['needs_fix','Needs fix']:null,(r.status==='new'||r.status==='needs_fix')&&!r.github_issue?['no_action','No action']:null,r.status==='needs_fix'?['done','Done']:null].filter(Boolean).map(([k,l])=>`<button class="btn sm" data-fbset="${r.id}" data-to="${k}">${l}</button>`).join(' ')+(r.status==='needs_fix'&&!r.github_issue?` <button class="btn sm primary" data-fbgh="${r.id}">Send to GitHub</button>`:'');
    body=!S.feedback?'<div class="empty">Feedback is not set up yet.</div>':`<div class="panel" id="fbTeam"><header><h2>Feedback (${shown.length}${shown.length!==rows.length?' of '+rows.length:''})</h2><div class="toolbar"><select id="fbStatus">${[['open','New + Needs fix'],['all','All'],...Object.entries(FB_STATUS)].map(([k,l])=>`<option value="${k}" ${k===ff?'selected':''}>${l}</option>`).join('')}</select></div></header>
      <div class="body" style="padding-bottom:0"><p class="small muted" style="margin:0;max-width:80ch">Reports sent from the portal. Label each one: <b>Needs fix</b> for a real problem (only these can be sent to GitHub), <b>No action</b> for the rest. A GitHub issue never holds the sender's name, email or typed message.</p></div>
      <div class="tablewrap"><table><thead><tr><th>No.</th><th>When</th><th>From</th><th>About</th><th>Details</th><th>Status</th><th>Team note and label</th></tr></thead><tbody>
      ${shown.map(r=>{ const who=byId[r.profile_id]; return `<tr data-fbrow="${r.id}"><td class="num">${r.no}</td><td class="small" style="white-space:nowrap">${fmtWhen(r.created_at)}</td><td><b>${esc(who?who.full_name||'':'')}</b><div class="small muted">${r.from_team?'Team member':'Investor'}${both?' · '+esc(r.sponsor):''}</div>${!r.from_team&&who&&!isStaff(who.role)?`<button class="btn sm" style="margin-top:6px" data-fbas="${r.id}" title="Opens the page this report came from, as this investor (View as)">Open as this investor</button>`:''}</td><td>${esc(fbLabel(FB_KIND,r.kind))}<div class="small muted">${esc(fbLabel(FB_AREA,r.area))}</div></td><td class="small" style="white-space:normal;min-width:180px;max-width:280px">${esc(fbWhat(r))}${r.impact?' · '+esc(fbLabel(FB_IMPACT,r.impact)):''}${r.message?`<div data-fbmsg style="white-space:pre-wrap;margin:4px 0;color:var(--ink)">“${esc(r.message)}”</div>`:''}<div class="muted">${[r.page?'Page: '+esc(r.page):'',r.screen?'Screen: '+esc(r.screen):''].filter(Boolean).join(' · ')}</div>${r.trail?`<div class="muted">Last pages: ${esc(r.trail)}</div>`:''}${r.last_error?`<div class="muted">Last error: ${esc(r.last_error)}</div>`:''}</td><td>${pillOf(r)}${r.github_issue?`<div class="small"><a href="${esc(/^https:\/\/github\.com\//.test(r.github_url||'')?r.github_url:'#')}" target="_blank" rel="noopener">Issue ${r.github_issue}</a></div>`:''}</td><td style="white-space:normal;min-width:200px;max-width:250px">${may?`<input data-fbnote="${r.id}" value="${esc(r.team_note||'')}" maxlength="1000" placeholder="Note" style="width:100%">`:`<span class="small">${esc(r.team_note||'')}</span>`}${may?`<div class="toolbar" style="margin-top:6px;flex-wrap:wrap">${acts(r)}</div>`:''}</td></tr>`; }).join('')||'<tr><td colspan="7" class="empty">No feedback here.</td></tr>'}
      </tbody></table></div></div>
      <div class="panel" id="fbOwn"><header><h3>Send feedback yourself</h3></header><div class="body">${feedbackForm()}</div></div>`;
    after=()=>{ const re=o=>go('admin',{tab:'feedback',fstatus:ff,...o}); const sel=v.querySelector('#fbStatus'); if(sel) sel.onchange=e=>re({fstatus:e.target.value});
      const noteOf=id=>{ const x=v.querySelector(`[data-fbnote="${id}"]`); return x?x.value:null; };
      v.querySelectorAll('[data-fbset]').forEach(b=>b.onclick=async()=>{ b.disabled=true; try{ await api.feedbackLabel(b.dataset.fbset,b.dataset.to,noteOf(b.dataset.fbset)); toast('Saved: '+FB_STATUS[b.dataset.to]+'.'); re({}); }catch(err){ toast('Error: '+(err.message||err)); b.disabled=false; } });
      v.querySelectorAll('[data-fbnote]').forEach(x=>x.onchange=async()=>{ const r=rows.find(z=>z.id===x.dataset.fbnote); try{ await api.feedbackLabel(r.id,r.status,x.value); toast('Note saved.'); }catch(err){ toast('Error: '+(err.message||err)); } });
      v.querySelectorAll('[data-fbgh]').forEach(b=>b.onclick=()=>confirmDo('Send this report to GitHub as an issue? The issue holds the answers and the page, never the sender\'s name, email or typed message.',async()=>{ const r=await api.feedbackIssue(b.dataset.fbgh); if(r&&r.ok){ toast('GitHub issue '+r.issue+' was made.'); re({}); } else toast((r&&r.error)||'GitHub did not accept the issue.'); },b));
      v.querySelectorAll('[data-fbas]').forEach(b=>b.onclick=()=>{ const r=rows.find(z=>z.id===b.dataset.fbas); if(r) feedbackOpenAs(r,byId[r.profile_id]); });
      wireFeedback(v,()=>re({})); };
  }
  if(tab==='activity'){
    const DAYS=[['1','Today'],['7','Last 7 days'],['30','Last 30 days'],['90','Last 90 days'],['custom','Choose dates']];
    const d=DAYS.some(([k])=>k===P.days)?P.days:'7'; const isDay=x=>/^\d{4}-\d{2}-\d{2}$/.test(x||'');
    const dayOf=n=>{ const x=new Date(); x.setHours(0,0,0,0); x.setDate(x.getDate()-n); return new Date(x.getTime()-x.getTimezoneOffset()*60000).toISOString().slice(0,10); };
    let from=d==='custom'&&isDay(P.from)?P.from:dayOf(d==='custom'?6:Number(d)-1), to=d==='custom'&&isDay(P.to)?P.to:dayOf(0); if(to<from) [from,to]=[to,from];
    const since=new Date(from+'T00:00:00').toISOString(), until=(()=>{ const x=new Date(to+'T00:00:00'); x.setDate(x.getDate()+1); return x.toISOString(); })();   /* the browser's own days */
    const lines=S.activity?await api.activity(since,until):[]; const groups=actGroups(lines);
    const nm=id=>{ const u=byId[id]; if(u) return u.full_name||u.email; const e=ENT[id]; if(e) return e.name; const i=INV[id]; if(i) return i.name; const c=CLS[id]; if(c) return c.name; return null; };
    const people=[...new Map(groups.map(g=>[actWhoKey(g.l),actWhoName(g.l)])).entries()].sort((a,b)=>a[1].localeCompare(b[1]));
    const who=people.some(([k])=>k===P.who)?P.who:'all', area=ACT_AREAS[P.area]?P.area:'all';
    const shown=groups.filter(g=>(who==='all'||actWhoKey(g.l)===who)&&(area==='all'||actArea(g.l.tbl)===area));
    const whoCell=l=>`<b>${esc(actWhoName(l))}</b><div class="small muted">${l.actor_kind==='team'?(/\(via sign-in service\)$/.test(l.actor_name||'')?'Team · via the sign-in service':'Team'):l.actor_kind==='investor'?'Investor':l.actor_kind==='service'?'Sign-in service or loader':'A database step'}</div>`;
    body=!S.activity?'<div class="empty">The activity log is not set up yet.</div>':`<div class="panel" id="actPanel"><header><h2>Activity log (${shown.length}${shown.length!==groups.length?' of '+groups.length:''})</h2><div class="toolbar">
      <select id="actDays" aria-label="Dates">${DAYS.map(([k,l])=>`<option value="${k}" ${k===d?'selected':''}>${l}</option>`).join('')}</select>
      ${d==='custom'?`<input type="date" id="actFrom" value="${from}" aria-label="From"><input type="date" id="actTo" value="${to}" aria-label="To">`:''}
      <select id="actWho" aria-label="Person"><option value="all">Everyone</option>${people.map(([k,l])=>`<option value="${esc(k)}" ${k===who?'selected':''}>${esc(l)}</option>`).join('')}</select>
      <select id="actArea" aria-label="Area"><option value="all">Every area</option>${Object.entries(ACT_AREAS).map(([k,[l]])=>`<option value="${k}" ${k===area?'selected':''}>${esc(l)}</option>`).join('')}</select>
      <input type="search" id="actQ" data-filter="#actTbl" placeholder="Type to filter" style="width:200px"><button class="btn sm" id="actRefresh" title="Read the newest lines">Refresh</button></div></header>
      <div class="body small muted" style="border-bottom:1px solid var(--line)">Who changed what, and when: people, accounts, holdings, the ledger, documents, deals, capital calls, notes, settings, posts, forms and requests. ${topNow()?(both?'Both companies are listed.':`${esc(viewSide())}'s changes are listed; turn on <b>Both sides</b> for both companies.`):`Your company's changes are listed.`} The database writes each line; nobody can change or remove one. Times are in your computer's time zone. The text of a note is never shown.</div>
      <div class="tablewrap tall"><table id="actTbl"><thead><tr><th>When</th><th>Who</th><th>What</th>${both?'<th>Company</th>':''}<th>Details</th></tr></thead><tbody>
      ${shown.map(g=>`<tr data-actrow><td class="small" style="white-space:nowrap">${fmtAt(g.l.at)}</td><td>${whoCell(g.l)}</td><td style="white-space:normal;min-width:240px">${actSentence(g,nm)}</td>${both?`<td>${(g.l.sides||[]).map(sidePill).join(' ')||'<span class="small muted">Top owners</span>'}</td>`:''}<td style="white-space:normal;min-width:220px;max-width:420px">${actDetails(g,nm)}</td></tr>`).join('')||`<tr><td colspan="${both?5:4}" class="empty">No changes in these dates.</td></tr>`}
      </tbody></table></div>${lines.length>=ACT_MAX?`<div class="body small muted">Only the newest ${ACT_MAX.toLocaleString('en-US')} changes in these dates are listed. Choose fewer days to see older ones.</div>`:''}</div>`;
    after=()=>{ const re=o=>go('admin',{tab:'activity',days:d,from,to,who,area,...o}); const on=(id,fn)=>{ const x=v.querySelector(id); if(x) x.onchange=fn; };
      on('#actDays',e=>re({days:e.target.value})); on('#actFrom',e=>re({from:e.target.value})); on('#actTo',e=>re({to:e.target.value}));
      on('#actWho',e=>re({who:e.target.value})); on('#actArea',e=>re({area:e.target.value}));
      const rf=v.querySelector('#actRefresh'); if(rf) rf.onclick=()=>{ for(const k of [...DATA.map.keys()]) if(k.startsWith('act:')) DATA.map.delete(k); re({}); }; };
  }
  if(tab==='settings'){
    const st=await api.settings();
    /* wave B: what each company's team sees of the other company's holders in a shared deal. A top owner's choice, one per company */
    const sRows=topNow()?await RAW(api,'settings'):null; const views=sRows?Object.fromEntries(SIDES.map(k=>[k,(sRows.find(r=>r.key==='other_side_view'&&r.sponsor===k)||{}).value==='masked'?'masked':'combined'])):null;   /* no row = one line per class, as in the database */
    const svPanel=views?`<div class="panel" id="sideViewPanel"><header><h3>What each team sees of the other company's holders</h3><span class="small muted">Top owners only · shared deals</span></header><div class="body"><form class="stack" id="svF">
      <p class="small muted" style="margin:0">In a shared deal each team sees its own investors in full. Of the other company's holders it sees either <b>numbered rows</b> (one row per holder and class: "${esc(SIDE_NAME.Kestrel)} Investor 1", "${esc(SIDE_NAME.Kestrel)} Investor 2" …, numbered within each deal; no names, emails or documents) or <b>one line per class</b> (totals only). The team sees a change at once.</p>
      ${SIDES.map(k=>{ const o=SIDES.find(z=>z!==k); return `<label>The ${esc(SIDE_NAME[k])} team sees ${esc(SIDE_NAME[o])}'s holders as<select name="${k}" data-side-view="${k}"><option value="masked" ${views[k]==='masked'?'selected':''}>Numbered rows</option><option value="combined" ${views[k]==='masked'?'':'selected'}>One line per class</option></select></label>`; }).join('')}
      <div><button class="btn primary" type="submit">Save</button></div></form></div></div>`:'';
    body=`<div class="grid2">${svPanel}<div class="panel"><header><h3>Dashboard welcome message</h3></header><div class="body"><form class="stack" id="welF">
      <label>Title<input name="welcome_title" value="${esc(st.welcome_title||'')}"></label>
      <label>Message<textarea name="welcome_message" rows="6">${esc(st.welcome_message||'')}</textarea></label>
      <label>Signed<input name="welcome_signoff" value="${esc(st.welcome_signoff||'')}" placeholder="Name, title"></label>
      <div><button class="btn primary" type="submit">Save</button></div></form></div></div>
    <div class="panel"><header><h3>Investor relations contact</h3><span class="small muted">Dashboard + Contact page</span></header><div class="body"><form class="stack" id="irF">
      <div class="row"><label>Name<input name="ir_name" value="${esc(st.ir_name||'')}"></label><label>Title<input name="ir_title" value="${esc(st.ir_title||'')}"></label></div>
      <div class="row"><label>Email<input name="ir_email" type="email" value="${esc(st.ir_email||'')}"></label><label>Phone<input name="ir_phone" value="${esc(st.ir_phone||'')}"></label></div>
      <div><button class="btn primary" type="submit">Save</button></div></form></div></div>
    <div class="panel"><header><h3>Self-registration</h3><span class="small muted">Public "Request access" form on the sign-in page</span></header><div class="body"><form class="stack" id="regSF">
      <label style="display:flex;gap:8px;align-items:center"><input type="checkbox" name="registration_open" style="width:auto" ${st.registration_open==='true'?'checked':''}> Accept registrations (shows the link on the sign-in page; the website can link to <code>#register</code>)</label>
      <label>Text shown above the form<textarea name="registration_blurb" rows="3">${esc(st.registration_blurb||'')}</textarea></label>
      <p class="small muted" style="margin:0">Requests land under Admin → Interest. Nobody gets a login from the form; you add them as an investor there. The accredited-investor question wording is for counsel to confirm.</p>
      <div><button class="btn primary" type="submit">Save</button></div></form></div></div></div>`;
    after=()=>{ F('#regSF',async fd=>{ await api.saveSettings({registration_open:fd.get('registration_open')?'true':'false',registration_blurb:fd.get('registration_blurb')}); toast('Registration settings saved.'); go('admin',{tab}); });
      F('#welF',async fd=>{ await api.saveSettings({welcome_title:fd.get('welcome_title'),welcome_message:fd.get('welcome_message'),welcome_signoff:fd.get('welcome_signoff')}); toast('Welcome message saved.'); go('admin',{tab}); });
      F('#irF',async fd=>{ await api.saveSettings({ir_name:fd.get('ir_name'),ir_title:fd.get('ir_title'),ir_email:fd.get('ir_email'),ir_phone:fd.get('ir_phone')}); toast('Contact saved.'); go('admin',{tab}); });
      F('#svF',async fd=>{ for(const k of SIDES) if(fd.get(k)!==views[k]) await api.setSideView(k,fd.get(k)); toast('Saved. Each team sees the change at once.'); go('admin',{tab}); }); };
  }

  const isLedger=LEDGER_TABS.includes(tab); const isOffer=OFFER_TABS.includes(tab); const isSettings=SETTINGS_TABS.includes(tab); const isPosReport=tab==='positions'; const isDocs=tab==='documents';
  if(isDocs){ const cur=P.report||'tax'; const DS=DOC_SUBS(); body=`<div class="folders">${DS.map(([k,l])=>`<button class="${k===cur?'active':''}" data-tab-go="documents" data-report="${k}" ${P.investor?`data-investor-sel="${P.investor}"`:''}>${l}${k==='uploads'&&S.pendingDocs?` <span class="pill warn">${S.pendingDocs}</span>`:''}</button>`).join('')}</div>`+body; }
  if(isLedger) body=`<div class="folders">${LEDGER_SUBTABS.map(([k,l])=>`<button class="${k===tab?'active':''}" data-tab="${k}">${l}</button>`).join('')}</div>`+body;
  if(isOffer) body=`<div class="folders">${OFFER_SUBTABS.map(([k,l])=>`<button class="${k===tab?'active':''}" data-tab="${k}">${l}</button>`).join('')}</div>`+body;
  if(isSettings) body=`<div class="folders">${SETTINGS_SUBTABS.map(([k,l])=>`<button class="${k===tab?'active':''}" data-tab="${k}">${l}</button>`).join('')}</div>`+body;
  if(isPosReport) body=`<div class="folders">${[['positions','Positions by deal'],['distributions','Distributions by period'],['investors','Investor summary'],['tax','Annual tax report'],['ledger','Full ledger']].map(([k,l])=>`<button data-rep-go="${k}">${l}</button>`).join('')}<button class="active">Positions</button></div>`+body;
  const groupName=isLedger?'Capital activity':isOffer?'Offerings':isSettings?'Settings':isPosReport?'Reports':isDocs?'Documents':'';
  v.innerHTML=`${demoBanner()}<div class="pagehead"><div><div class="eyebrow">Admin${groupName?' · '+groupName:''}</div><h1>${esc(groupName||((tabs.find(([k])=>k===tab)||[])[1]||'Admin'))}</h1><p>${isDocs?esc((DOC_SUBS().find(x=>x[0]===(P.report||'tax'))||[])[1]||'Tax documents')+' · ':groupName?esc((tabs.find(([k])=>k===tab)||[])[1]||'')+' · ':''}${lps.length} investors · ${entities.length} entities · ${invs.length} investments</p></div></div>${body}`;
  v.querySelectorAll('[data-rep-go]').forEach(b=>b.onclick=()=>go('admin',{tab:'reports',report:b.dataset.repGo}));
  /* §11 pencil edit mode on every form that changes saved details */
  for(const [sel,msg] of [['#invF','Save the changes to this investment? Status and details are shown to investors.'],['#noiF','Save this NOI figure? It is shown to investors.'],['#clsF','Add this share class?'],['#welF','Save the welcome message?'],['#irF','Save the investor relations contact?'],['#regSF','Save the registration settings?'],['#svF',"Change what each team sees of the other company's holders? Each team sees the change at once."]]){ const f=v.querySelector(sel); if(f) lockForm(f,{confirm:msg}); }
  if(v.querySelector('#cancelEdit')){ for(const [sel,msg] of [['#posF','Save the changes to this position? Money figures change what the investor sees.'],['#offF','Save the changes to this offering?']]){ const f=v.querySelector(sel); if(f) lockForm(f,{confirm:msg}); } }
  v.querySelectorAll('[data-tab]').forEach(b=>b.onclick=()=>go('admin',{tab:b.dataset.tab}));
  v.querySelectorAll('[data-tab-go]').forEach(b=>b.onclick=e=>{ e.preventDefault(); go('admin',{tab:b.dataset.tabGo,report:b.dataset.report||undefined,inv:b.dataset.invSel||undefined,investor:b.dataset.investorSel||undefined,rcat:b.dataset.rcat||undefined,focus:b.dataset.focus||undefined}); });
  wirePicks(v); wireSort(v); wireLive(v);
  after();
}

/* ---------- shared wiring ---------- */
/* click a column header to sort (numbers, dates and text; total rows stay at the bottom) */
/* rows, cards and sortable headers that react to a click also take the keyboard: Tab to them, Enter or Space */
function keyable(v){
  v.querySelectorAll('tr.click,.card.click,table.sortable thead th').forEach(el=>{
    if(!el.textContent.trim()) return; if(!el.hasAttribute('tabindex')) el.setAttribute('tabindex','0'); if(!el.hasAttribute('role')) el.setAttribute('role',el.tagName==='TH'?'button':'link');
    el.onkeydown=e=>{ if(e.key==='Enter'||e.key===' '){ e.preventDefault(); el.click(); } }; });
  v.querySelectorAll('input[type=search]:not([aria-label])').forEach(i=>i.setAttribute('aria-label',i.placeholder||'Filter'));
  const LBL={fInv:'Investment',fYear:'Year',fEnt:'Entity',afType:'Activity type',afEnt:'Entity',afYear:'Year',stP:'Period',hInv:'Deal',dInv:'Investment',dCat:'Document type',rInv:'Deal',rCls:'Share class',rGroup:'Group by',rType:'Activity type',iDeal:'Deal',hcls:'Share class',stInv:'Deal',pInv:'Investment',rStatus:'Status',ccInv:'Investment',ccCls:'Share class'};
  v.querySelectorAll('select:not([aria-label])').forEach(sl=>{ if(LBL[sl.id]) sl.setAttribute('aria-label',LBL[sl.id]); });
}
function wireSort(v){
  keyable(v);
  v.querySelectorAll('table.sortable').forEach(tbl=>{
    const ths=[...tbl.querySelectorAll('thead th')];
    ths.forEach((th,i)=>{ if(!th.textContent.trim()) return; th.onclick=()=>{
      const dir=th.classList.contains('asc')?'desc':'asc'; ths.forEach(t=>{ t.classList.remove('asc','desc'); t.removeAttribute('aria-sort'); }); th.classList.add(dir); th.setAttribute('aria-sort',dir==='asc'?'ascending':'descending');
      const tb=tbl.tBodies[0]; const rows=[...tb.rows]; const totals=rows.filter(r=>r.classList.contains('total')); const body=rows.filter(r=>!r.classList.contains('total')&&!r.querySelector('td.empty'));
      const val=r=>{ const c=r.cells[i]; if(!c) return ''; const t=(c.dataset.sort??c.textContent).replace(/\s+/g,' ').trim(); const n=Number(t.replace(/[$,%]/g,'')); if(t&&!isNaN(n)&&/^[-$\d.,%]+$/.test(t)) return n; const d=Date.parse(t); if(!isNaN(d)&&/\d{4}/.test(t)) return d; return t.toLowerCase(); };
      body.sort((a,b)=>{ const x=val(a),y=val(b); const r=typeof x==='number'&&typeof y==='number'?x-y:String(x).localeCompare(String(y)); return dir==='asc'?r:-r; });
      body.forEach(r=>tb.appendChild(r)); totals.forEach(r=>tb.appendChild(r)); }; });
  });
}
/* type-to-filter: input[data-filter="#table"] hides rows that do not contain the text */
function wireLive(v){
  v.querySelectorAll('input[data-filter]').forEach(inp=>{ const tbl=v.querySelector(inp.dataset.filter); if(!tbl) return;
    inp.oninput=()=>{ const q=norm(inp.value); [...tbl.tBodies[0].rows].forEach(r=>{ if(r.classList.contains('total')||r.querySelector('td.empty')) return; r.hidden=!(!q||norm(r.textContent).includes(q)); }); }; });
}
function wire(v,{docs}){
  wireSort(v); wireLive(v);
  v.querySelectorAll('[data-respond]').forEach(b=>b.onclick=async e=>{ e.preventDefault(); const ok=await respondTo(b.dataset.respond); if(ok){ const ov=b.closest('.overlay'); if(ov) ov.remove(); } });
  v.querySelectorAll('[data-scroll]').forEach(a=>a.onclick=e=>{ e.preventDefault(); document.querySelector(a.dataset.scroll)?.scrollIntoView({behavior:'smooth',block:'start'}); });
  v.querySelectorAll('[data-go]').forEach(b=>b.onclick=e=>{ e.preventDefault(); if(b.dataset.folderGo) return go('documents',{folder:b.dataset.folderGo,inv:'all',year:b.dataset.yearGo||'all',q:''}); go(b.dataset.go,b.dataset.from?{from:b.dataset.from}:null); });
  v.querySelectorAll('[data-inv]').forEach(b=>b.onclick=()=>{ S.act_f=null; go('investment',b.dataset.inv); });
  v.querySelectorAll('[data-doc]').forEach(b=>b.onclick=async e=>{ e.preventDefault(); const d=(docs||[]).find(x=>x.id===b.dataset.doc); if(!d) return; const bank=d.category==='Bank Form';   /* wave D: a bank form opens only through the sign-in function, which checks the reader and records the opening */
    if(!LIVE){ if(bank){ try{ await api.openBankForm(d.id); toast('Demo: in live mode this opens the bank form through the sign-in function, which records the opening. (Open logged.)'); }catch(err){ toast(err.message||String(err)); } return; } api.logOpen(d.id); toast('Demo: in live mode this opens the PDF from secure storage. (Open logged.)'); return; }
    if(b.dataset.opening) return; b.dataset.opening='1'; const label=b.textContent; if(b.tagName==='BUTTON'){ b.disabled=true; b.textContent='Opening…'; }
    /* open the tab first, inside the click, so pop-up blockers allow it; "noopener" as a feature would return no handle, so cut the link by hand */
    const w=window.open('','_blank'); if(w){ try{ w.opener=null; }catch(_){} }
    try{ const url=bank?(await api.openBankForm(d.id)).url:await api.docUrl(d.storage_path); if(!url) throw new Error('No link came back.'); if(w) w.location.replace(url); else { const w2=window.open(url,'_blank'); if(w2) w2.opener=null; else location.href=url; } if(!bank) api.logOpen(d.id); /* audit log; never blocks the open */ }
    catch(err){ if(w) w.close(); console.error(err); toast(bank?'This bank form could not be opened: '+(err.message||err):'This document could not be opened right now. Please try again, or email '+IR_EMAIL+'.'); }
    finally{ setTimeout(()=>{ delete b.dataset.opening; if(b.tagName==='BUTTON'&&b.isConnected){ b.disabled=false; b.textContent=label; } },3000); } });
}

/* ---------- auth ---------- */
function authShell(inner,{signedIn=false}={}){
  root.innerHTML=`<div class="auth"><div class="photos" aria-hidden="true">${signinPhotos()}</div><div class="box">
    <div class="brand">${logoImg(false,230)}<div class="sub">Investor portal</div></div>${signedIn&&S.notice?`<div class="note" id="personNote" role="status">${esc(S.notice)} <a href="#" id="noteOk">OK</a></div>`:''}${inner}
    ${signedIn?`<p class="small" style="margin:0">Signed in as <b>${esc(S.user.email||S.user.full_name||'')}</b> · <a href="#" id="authOut">Sign out</a></p>`:''}
  </div><div class="tag">${esc(SITE.tagline)}</div></div>`;
  const o=root.querySelector('#authOut'); if(o) o.onclick=async e=>{ e.preventDefault(); S.signingOut=true; await api.signOut(); S.user=null; S.viewAs=null; DATA.clear(); S._shell=null; render(); };
  const nk=root.querySelector('#noteOk'); if(nk) nk.onclick=e=>{ e.preventDefault(); S.notice=null; root.querySelector('#personNote')?.remove(); }; }
function renderAuth(){
  S.notice=null;   /* "now signed in as …" means nothing once nobody is signed in */
  if(S.register) return renderRegister();
  authShell(`<div><h2>Sign in</h2><p>${LIVE?'Enter the email address we have on file for you and your portal password.':'This is a demo. Pick a view to explore with example data, or try the password sign-in with the demo investor (jonathan@reyes-family.example) or the demo owner ('+esc(api.s.admin.email)+') and the password <b>Demo-pass-1234</b>.'}</p></div>
    ${S.authMsg?`<div class="note" id="authMsg">${esc(S.authMsg)}</div>`:''}
    <form class="stack" id="loginF"><label>Email<input name="email" type="email" required autocomplete="username" placeholder="you@example.com"></label><label>Password<input name="password" type="password" required autocomplete="current-password" minlength="1"></label><button class="btn primary" type="submit">Sign in</button></form><div id="loginMsg" class="note" hidden></div>
    <p class="small" style="margin:0"><a href="#" id="forgotLink">Forgot your password?</a> · <a href="#" id="setupLink">First time here? Get your setup link</a> · <a href="#" id="helpLink">Need help signing in?</a></p>
    ${LIVE?'':`<div style="display:grid;gap:8px"><button class="btn primary" id="demoInv">Enter as an investor</button><button class="btn" id="demoAdm">Enter as admin (${esc(SIDE)} team)</button></div>`}
    <p class="small">Questions? Investor relations: <b>${esc(IR_EMAIL)}</b></p>
    <p class="small" id="regLink" hidden>New to ${esc(FIRM)}? <a href="#register">Request access</a></p>`);
  api.registrationOpen().then(open=>{ const l=root.querySelector('#regLink'); if(l&&open){ l.hidden=false; l.querySelector('a').onclick=e=>{ e.preventDefault(); S.register=true; render(); }; } });
  root.querySelector('#loginF').onsubmit=async e=>{ e.preventDefault(); const b=e.target.querySelector('button'); if(b.disabled) return; b.disabled=true; b.textContent='Signing in…'; const m=root.querySelector('#loginMsg'); m.hidden=true; const am=root.querySelector('#authMsg'); if(am) am.remove(); S.authMsg=null;
    const fd=new FormData(e.target);
    try{ await api.signIn(fd.get('email'),fd.get('password')); if(!LIVE){ S.user=await loadUser(); S.register=false; landing(); } }   /* live: onAuthStateChange SIGNED_IN takes it from here */
    catch(err){ m.hidden=false; m.textContent=err.message||String(err); b.disabled=false; b.textContent='Sign in'; } };
  root.querySelector('#forgotLink').onclick=e=>{ e.preventDefault(); renderRecover(); };
  root.querySelector('#setupLink').onclick=e=>{ e.preventDefault(); renderSetupLink(); };
  root.querySelector('#helpLink').onclick=e=>{ e.preventDefault(); renderAuthHelp(); };
  if(!LIVE){ const demoIn=async asAdmin=>{ api.asAdmin=asAdmin; try{ S.user=await loadUser(); S.register=false; landing(); }catch(e){ await unlinkedLogin(e); } }; root.querySelector('#demoInv').onclick=()=>demoIn(false); root.querySelector('#demoAdm').onclick=()=>demoIn(true); }
}
/* the Help page's sign-in questions, for a person who cannot get in (2026-12-14). No settings are read here: nobody is signed in. */
function renderAuthHelp(){
  const items=helpItems({irLink:`<a href="mailto:${esc(IR_EMAIL)}">${esc(IR_EMAIL)}</a>`})[0][1].filter(x=>x.signin);
  authShell(`<div><h2>Help with signing in</h2><p>Select a question to read its answer.</p></div>
    <div id="authHelp" style="border:1px solid var(--line);border-radius:8px">${helpList(items,false)}</div>
    <div class="toolbar"><button class="btn" type="button" id="ahBack">Back to sign in</button></div>`);
  root.querySelector('#ahBack').onclick=()=>render();
}
/* first-time (or re-invited) logins: a one-time email link; after setup the same request gets the same neutral answer and no mail */
function renderSetupLink(){
  authShell(`<div><h2>Get your setup link</h2><p>If you have been invited to the portal and have not chosen a password yet, enter the email address ${esc(FIRM)} has on file and we will send you a one-time link. Already set up? Go back and sign in with your password, or use <i>Forgot your password</i>.</p></div>
    <form class="stack" id="slF"><label>Email<input name="email" type="email" required autocomplete="username"></label><div class="toolbar"><button class="btn primary" type="submit">Email me the link</button><button class="btn" type="button" id="slBack">Back</button></div></form><div id="slMsg" class="note" hidden></div>`);
  root.querySelector('#slBack').onclick=()=>render();
  root.querySelector('#slF').onsubmit=async e=>{ e.preventDefault(); const b=e.target.querySelector('button[type=submit]'); b.disabled=true; const m=root.querySelector('#slMsg');
    try{ await api.setupLink(new FormData(e.target).get('email')); m.hidden=false; m.innerHTML='If that address is invited and still needs a password, a setup link is on its way. It works once and expires after 24 hours.<br><br>Nothing after 5 minutes? Check your spam folder, or email '+esc(IR_EMAIL)+'.'; }
    catch(err){ m.hidden=false; m.textContent=err.message||String(err); b.disabled=false; } };
}
const qOptions=sel=>SECURITY_QUESTIONS.map((q,i)=>`<option value="${i+1}" ${i+1===Number(sel)?'selected':''}>${esc(q)}</option>`).join('');
const questionFields=(prefix,qs)=>[0,1,2].map(k=>`<div class="row"><label>Question ${k+1}<select name="${prefix}q${k}" required>${qOptions(qs?qs[k]:k+1)}</select></label><label>Answer<input name="${prefix}a${k}" required autocomplete="off" minlength="2"></label></div>`).join('');
const readQA=(fd,prefix)=>({questions:[0,1,2].map(k=>Number(fd.get(prefix+'q'+k))),answers:[0,1,2].map(k=>String(fd.get(prefix+'a'+k)||''))});
function checkPasswords(p1,p2){ if(!PASSWORD_RULE.test(p1)) throw new Error(PASSWORD_RULE.text); if(p1!==p2) throw new Error('The two passwords do not match.'); }
/* after the invitation link: choose a password and three security questions (also after a re-invite) */
function renderSetup(){
  authShell(`<div><h2>Set up your account</h2><p>Welcome${S.user.full_name?', '+esc(S.user.full_name.split(' ')[0]):''}. Choose the password you will sign in with from now on, and three security questions that let you reset it yourself if you forget it.</p></div>
    <form class="stack" id="setupF"><label>Email (your sign-in name)<input value="${esc(S.user.email||'')}" disabled></label>
      <div class="row"><label>New password<input name="p1" type="password" required autocomplete="new-password" minlength="${PASSWORD_RULE.min}"></label><label>Repeat it<input name="p2" type="password" required autocomplete="new-password" minlength="${PASSWORD_RULE.min}"></label></div>
      <p class="small muted" style="margin:0">${esc(PASSWORD_RULE.text)}</p>
      <div class="eyebrow" style="margin-top:6px">Security questions</div>
      ${questionFields('s')}
      <p class="small muted" style="margin:0">Pick three different questions. Answers are not case-sensitive. We never show them to anyone; they are only compared when you reset your password.</p>
      <div id="setupMsg" class="note" hidden></div><button class="btn primary" type="submit">Save and open the portal</button></form>`,{signedIn:true});
  root.querySelector('#setupF').onsubmit=async e=>{ e.preventDefault(); const b=e.target.querySelector('button[type=submit]'); b.disabled=true; const m=root.querySelector('#setupMsg'); m.hidden=true; const fd=new FormData(e.target);
    try{ checkPasswords(fd.get('p1'),fd.get('p2')); const qa=readQA(fd,'s'); if(new Set(qa.questions).size!==3) throw new Error('Choose three different questions.'); await api.setCredentials({password:fd.get('p1'),...qa});
      /* a new password ends every session of this login on the server, this browser's too (Supabase Auth): sign in again
         with it, or the next team action is refused with "Not signed in." (2026-12-09) */
      try{ await api.signIn(S.user.email,fd.get('p1')); }catch(_){ return sessionEnded('Your password is set. Please sign in with it.'); }
      S.user.password_set_at=new Date().toISOString(); S._shell=null; toast('Your password is set.'); landing(); }
    catch(err){ m.hidden=false; m.textContent=err.message||String(err); b.disabled=false; } };
}
/* forgotten password: email → the three questions → new password */
function renderRecover(stage={}){
  if(!stage.questions){
    authShell(`<div><h2>Reset your password</h2><p>Enter the email address you sign in with. You will be asked your three security questions.</p></div>
      <form class="stack" id="rcF"><label>Email<input name="email" type="email" required autocomplete="username" value="${esc(stage.email||'')}"></label><div class="toolbar"><button class="btn primary" type="submit">Continue</button><button class="btn" type="button" id="rcBack">Back</button></div></form><div id="rcMsg" class="note" hidden></div>`);
    root.querySelector('#rcBack').onclick=()=>render();
    root.querySelector('#rcF').onsubmit=async e=>{ e.preventDefault(); const b=e.target.querySelector('button[type=submit]'); b.disabled=true; const email=String(new FormData(e.target).get('email')||'').trim().toLowerCase(); const m=root.querySelector('#rcMsg');
      try{ const r=await api.recoveryQuestions(email); renderRecover({email,questions:r.questions}); }catch(err){ m.hidden=false; m.textContent=err.message||String(err); b.disabled=false; } };
    return;
  }
  authShell(`<div><h2>Answer your security questions</h2><p>For <b>${esc(stage.email)}</b>. All three answers must match; after five wrong tries recovery is locked for an hour.</p></div>
    <form class="stack" id="rcF2">${stage.questions.map((q,k)=>`<label>${esc(SECURITY_QUESTIONS[q-1]||'Question '+(k+1))}<input name="a${k}" required autocomplete="off"></label>`).join('')}
      <div class="row"><label>New password<input name="p1" type="password" required autocomplete="new-password" minlength="${PASSWORD_RULE.min}"></label><label>Repeat it<input name="p2" type="password" required autocomplete="new-password" minlength="${PASSWORD_RULE.min}"></label></div>
      <p class="small muted" style="margin:0">${esc(PASSWORD_RULE.text)}</p>
      <div id="rcMsg" class="note" hidden></div><div class="toolbar"><button class="btn primary" type="submit">Set new password</button><button class="btn" type="button" id="rcBack">Back</button></div></form>
    <p class="small">Can't remember the answers? Email <b>${esc(IR_EMAIL)}</b> and investor relations will send you a new setup link.</p>`);
  root.querySelector('#rcBack').onclick=()=>renderRecover({email:stage.email});
  root.querySelector('#rcF2').onsubmit=async e=>{ e.preventDefault(); const b=e.target.querySelector('button[type=submit]'); b.disabled=true; const m=root.querySelector('#rcMsg'); m.hidden=true; const fd=new FormData(e.target);
    try{ checkPasswords(fd.get('p1'),fd.get('p2')); await api.recover({email:stage.email,answers:[0,1,2].map(k=>String(fd.get('a'+k)||'')),password:fd.get('p1')}); S.authMsg='Your password has been changed. Sign in with it below.'; render(); }
    catch(err){ m.hidden=false; m.textContent=err.message||String(err); b.disabled=false; } };
}
/* idle sign-out: any click, key, scroll or touch restarts the clock; at IDLE_MS the session ends with a plain message */
let idleTimer=null, idleBound=false;
function idleWatch(){ if(!S.user) return; const arm=()=>{ clearTimeout(idleTimer); idleTimer=setTimeout(idleSignOut,window.IDLE_MS||IDLE_MS); }; if(!idleBound){ idleBound=true; for(const ev of ['pointerdown','keydown','scroll','touchstart','visibilitychange']) window.addEventListener(ev,()=>{ if(S.user) arm(); },{passive:true}); } arm(); }
async function idleSignOut(){ if(!S.user) return; clearTimeout(idleTimer); S.signingOut=true;
  S.authMsg='You were signed out after 15 minutes without activity. Please sign in again.';   /* set first: live, the sign-out listener has already shown the sign-in page when signOut() returns (2026-12-09) */
  try{ await api.signOut(); }catch(_){} if(S.user){ S.signingOut=false; S.user=null; S.viewAs=null; S.roleAs=null; DATA.clear(); S._shell=null; render(); } }
/* the server has ended this browser's session (a new password, a setup link, Block, a sign-out on another device): clear it
   here too and show the sign-in page with a plain message, never a signed-in page that cannot work (2026-12-09) */
async function sessionEnded(msg=SESSION_ENDED){ clearTimeout(idleTimer); document.querySelectorAll('.overlay').forEach(x=>x.remove()); S.signingOut=true; try{ await api.signOut(); }catch(_){}
  S.signingOut=false; S.user=null; S.viewAs=null; S.roleAs=null; S.notice=null; DATA.clear(); S._shell=null; S.authMsg=msg; render(); }

/* public request-access form (phase 2 item 7); shown only while Settings → "Accept registrations" is on */
async function renderRegister(){
  const info=await api.registrationInfo(); const open=!!info.open; const blurb=info.blurb||'';
  root.innerHTML=`<div class="auth"><div class="photos" aria-hidden="true">${signinPhotos()}</div><div class="box">
    <div class="brand">${logoImg(false,230)}<div class="sub">Investor portal</div></div>
    ${open?`<div><h2>Request access</h2><p>${esc(blurb||'Tell us a little about yourself and investor relations will be in touch.')}</p></div>
    <form class="stack" id="regF">
      <div class="row"><label>Full name<input name="full_name" required autocomplete="name"></label><label>Email<input name="email" type="email" required autocomplete="email"></label></div>
      <div class="row"><label>Phone<input name="phone" autocomplete="tel"></label><label>Investing entity (optional)<input name="entity_name" placeholder="Trust, LLC, IRA…"></label></div>
      <label>Are you an accredited investor?<select name="accredited" required><option value="">Choose…</option><option value="yes">Yes</option><option value="no">No</option><option value="unsure">Not sure</option></select></label>
      <div class="row"><label>Amount you are considering (optional)<input name="amount" type="number" min="0" step="1000" placeholder="$"></label><label>How did you hear about us?<input name="heard_from"></label></div>
      <label>Anything else<textarea name="message" rows="3"></textarea></label>
      <div class="toolbar"><button class="btn primary" type="submit">Send request</button><button class="btn" type="button" id="regBack">Back to sign in</button></div>
      <p class="small muted" style="margin:0">This form does not create a login. Investor relations reviews each request and will contact you. Already an investor? Go back and sign in with the email we have on file.</p>
    </form><div id="regMsg" class="small muted" hidden></div>`
    :`<div><h2>Request access</h2><p>Registration is not open at the moment. Please email <b>${esc(IR_EMAIL)}</b>.</p></div><div><button class="btn" id="regBack">Back to sign in</button></div>`}
  </div><div class="tag">${esc(SITE.tagline)}</div></div>`;
  root.querySelector('#regBack').onclick=()=>{ S.register=false; if(location.hash==='#register') history.replaceState(null,'',location.pathname); render(); };
  const f=root.querySelector('#regF'); if(f) f.onsubmit=async e=>{ e.preventDefault(); const b=f.querySelector('button[type=submit]'); b.disabled=true; const fd=new FormData(f);
    const amt=fd.get('amount'); const rec={full_name:fd.get('full_name').trim(),email:fd.get('email').trim().toLowerCase(),phone:fd.get('phone')||null,entity_name:fd.get('entity_name')||null,accredited:fd.get('accredited')||null,amount:amt?Number(amt):null,heard_from:fd.get('heard_from')||null,message:fd.get('message')||null};
    try{ await api.register(rec); f.hidden=true; const m=root.querySelector('#regMsg'); m.hidden=false; m.innerHTML=`<b>Thank you, ${esc(rec.full_name.split(' ')[0])}.</b> Your request has been sent to investor relations. We will be in touch at ${esc(rec.email)}.<br><br><a href="#" id="regDone">Back to sign in</a>`; root.querySelector('#regDone').onclick=ev=>{ ev.preventDefault(); S.register=false; render(); }; }
    catch(err){ toast('Could not send: '+(err.message||err)); b.disabled=false; } };
}

/* a login that is not linked to an investor record: say so, sign out, and do not loop */
async function unlinkedLogin(e){ if(!(e instanceof WrongSite)) console.error(e); S.authMsg=(e&&e.message)||'Your login is not linked to an investor record yet.'; S.user=null; S.viewAs=null; try{ await api.signOut(); }catch(_){} render(); }
function friendlyAuthError(hash){ const q=new URLSearchParams(hash.replace(/^#/,'')); const code=q.get('error_code')||'', desc=q.get('error_description')||q.get('error')||'';
  if(/expired|invalid|otp/i.test(code+desc)) return 'That setup link has expired or was already used. If you have already chosen a password, sign in with it. If not, choose "First time here? Get your setup link" below.';
  if(/access_denied/i.test(code+desc)) return 'That setup link could not be used. If you have already chosen a password, sign in with it. If not, choose "First time here? Get your setup link" below.';
  return 'Sign-in did not complete ('+desc.replace(/\+/g,' ')+'). Request a new link below.'; }
(async function boot(){
  const h=location.hash||'';
  if(h==='#register') S.register=true;   /* the website can link straight to the form */
  else if(/^#(error|error_code|error_description)=/.test(h)){ S.authMsg=friendlyAuthError(h); try{ history.replaceState(null,'',location.pathname+location.search); }catch(e){} }
  else { const r=parseRoute(h); if(r) S.route=r; }     /* restored after sign-in: refresh keeps the page */
  if(LIVE){
    try{ const s=await api.session(); if(s){ const uP=loadUser(); uP.catch(()=>{});   /* the profile is read while the session is checked, not after it */
        if(await api.checkSession()) S.user=await uP; else await sessionEnded(); } }catch(e){ await unlinkedLogin(e); }   /* no return: the sign-in listener below must still be set up */
    /* checkSession: a kept session the server has ended (a new password, a setup link) opens the sign-in page, not a page that only half works (2026-12-09) */
    /* SIGNED_IN also fires when a link for ANOTHER login is opened in this browser (an admin testing an investor's invite):
       the stored session is then that person's, so become them here too instead of showing the old screen with refused reads */
    api.sb.auth.onAuthStateChange(async (ev,session)=>{ if(ev==='SIGNED_IN'){ const uid=session?.user?.id; if(!S.user||(uid&&S.user.auth_user_id!==uid)){ const was=S.user; try{ S.viewAs=null; S.roleAs=null; DATA.clear(); S._shell=null; S.user=await loadUser(); S.register=false; S.authMsg=null;
      S.notice=was?'This browser is now signed in as '+(S.user.email||session.user.email||'another login')+'. A sign-in or a setup link in another tab of this site changed it.':null;   /* say so when the person changes (2026-12-09) */
      landing(); }catch(e){ await unlinkedLogin(e); } } }
    if(ev==='SIGNED_OUT'){ if(S.user&&!S.signingOut) S.authMsg=SESSION_ENDED;   /* ended elsewhere: another tab, a new password, a setup link, Block, or the server's own time limits (2026-12-09: was "after a period of inactivity", wrong for most of these) */
      S.signingOut=false; clearTimeout(idleTimer); document.querySelectorAll('.overlay').forEach(x=>x.remove()); S.user=null; S.viewAs=null; S.notice=null; DATA.clear(); S._shell=null; render(); } });
  }
  if(S.user) landing(); else render();
})();
/* first page after sign-in: the saved route if there is one, else the role's home */
async function landing(){ if(!S.user) return render(); if(!S.user.password_set_at){ return renderSetup(); } const r=S.route; S.route=null; if(r&&r.view) return go(r.view,r.param,{replace:true}); go(isStaff(S.user.role)?'adminhome':'dashboard',null,{replace:true}); }

/* ---------- recent sign-ins ---------- */
function deviceLabel(ua){ ua=String(ua||''); const os=/iPhone|iPad/.test(ua)?'iPhone / iPad':/Android/.test(ua)?'Android':/Windows/.test(ua)?'Windows':/Mac OS|Macintosh/.test(ua)?'Mac':/Linux/.test(ua)?'Linux':'Unknown device'; const br=/Edg\//.test(ua)?'Edge':/OPR\//.test(ua)?'Opera':/Chrome\//.test(ua)?'Chrome':/Firefox\//.test(ua)?'Firefox':/Safari\//.test(ua)?'Safari':''; return br?os+' · '+br:os; }
async function recentSigninsHtml(){
  if(!S.user||S.viewAs||S.roleAs) return '';
  let rows=[]; try{ rows=await api.recentSignins(); }catch(e){ console.warn('sign-ins',e); return ''; }
  return `<div class="panel" id="signinsPanel"><header><h3>Recent sign-ins</h3><span class="small muted">Your last ${rows.length} sign-in${rows.length===1?'':'s'}</span></header>
    ${rows.length?`<div class="tablewrap"><table><thead><tr><th>When</th><th>Device</th><th>Network address</th></tr></thead><tbody>${rows.map(r=>`<tr><td>${esc(fmt.datetime?fmt.datetime(r.signed_in_at):new Date(r.signed_in_at).toLocaleString())}</td><td>${esc(deviceLabel(r.user_agent))}</td><td class="num">${esc(r.ip||'')}</td></tr>`).join('')}</tbody></table></div>`:'<div class="empty">No sign-ins recorded yet.</div>'}
    <div class="body small muted">If you see a sign-in that was not you, email ${esc(IR_EMAIL)} right away.</div></div>`;
}
