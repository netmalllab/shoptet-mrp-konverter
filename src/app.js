// Mobilná tabuľka: doplní popisky buniek z hlavičky
new MutationObserver(()=>{for(const c of document.querySelectorAll('.stack td:not([data-l])')){let i=0,p=c;while(p=p.previousElementSibling)i+=p.colSpan;c.dataset.l=c.closest('table').rows[0].cells[i]?.textContent||''}}).observe(document,{childList:true,subtree:true});

{
const $ = id => document.getElementById(id);
const KEYS = ['numbering','prefix','costCentre','taxCode','taxCodeEU','taxCodeOSS','rounding','recalc','skipZeroLines','codeInDescription','payMap','shipMap','countryIds'];
let loaded = [], lastXml = '';
const fmt = n => n.toLocaleString('sk-SK',{minimumFractionDigits:2,maximumFractionDigits:2}) + ' €';
const escH = s => String(s).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));

function loadOpt(){ let s={}; try{ s=JSON.parse(localStorage.getItem('mrpConv')||'{}'); }catch(e){} if (s.taxCode==='41') s.taxCode='10'; return Object.assign({}, MRPCore.DEFAULTS, s); }
function fillForm(o){ KEYS.forEach(k=>{ const el=$(k); if(el.type==='checkbox') el.checked=!!o[k]; else el.value=o[k]; }); }
function readForm(){ const o=Object.assign({}, MRPCore.DEFAULTS); KEYS.forEach(k=>{ const el=$(k); o[k]=el.type==='checkbox'?el.checked:el.value.trim(); }); return o; }
function saveOpt(o){ try{ localStorage.setItem('mrpConv', JSON.stringify(o)); }catch(e){} }

let xlsxLib = null;
function loadXlsx(){
  if (window.XLSX) return Promise.resolve(window.XLSX);
  if (xlsxLib) return xlsxLib;
  xlsxLib = new Promise((res,rej)=>{ const s=document.createElement('script'); s.src='src/vendor/xlsx.full.min.js'; s.onload=()=>res(window.XLSX); s.onerror=()=>rej(new Error('Nepodarilo sa načítať knižnicu pre XLSX – použite CSV export.')); document.head.appendChild(s); });
  return xlsxLib;
}

async function readFile(file){
  const name = file.name;
  if (/\.xlsx?$/i.test(name)) {
    const X = await loadXlsx();
    const wb = X.read(await file.arrayBuffer(), {type:'array'});
    const rows = X.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], {raw:false, defval:''});
    return {name, kind:'xlsx', rows};
  }
  const buf = await file.arrayBuffer();
  let text = new TextDecoder('utf-8').decode(buf);
  if (text.includes(String.fromCharCode(0xFFFD))) text = new TextDecoder('windows-1250').decode(buf);
  const kind = MRPCore.detect(name, text);
  if (kind === 'csv') return {name, kind, rows: MRPCore.parseCSV(text)};
  if (kind === 'pohoda') {
    const doc = new DOMParser().parseFromString(text, 'text/xml');
    if (doc.getElementsByTagName('parsererror').length) throw new Error(name + ': XML sa nedá prečítať.');
    return {name, kind, doc};
  }
  if (kind === 'mrp') throw new Error(name + ': toto je už hotový súbor pre MRP.');
  throw new Error(name + ': neznámy formát. Použite export faktúr zo Shoptetu (CSV, XLSX alebo XML pre Pohodu).');
}

async function addFiles(list){
  $('err').innerHTML = '';
  const errs = [];
  for (const f of list) { try { loaded.push(await readFile(f)); } catch(e) { errs.push(e.message); } }
  if (errs.length) $('err').innerHTML = errs.map(m=>'<div class="msg err">'+escH(m)+'</div>').join('');
  run();
}

function run(){
  const opt = readForm(); saveOpt(opt);
  $('clear').disabled = !loaded.length;
  $('files').textContent = loaded.length ? 'Nahrané: ' + loaded.map(f=>f.name).join(', ') : 'Zatiaľ nie je nahraný žiadny súbor.';
  if (!loaded.length) { $('result').hidden = true; return; }
  let invoices = [], dup = 0;
  try {
    const seen = {};
    loaded.forEach(f=>{
      const inv = f.kind==='pohoda' ? MRPCore.fromPohoda(f.doc, opt) : MRPCore.fromShoptetRows(f.rows, opt);
      inv.forEach(i=>{ if (seen[i.number]) dup++; else { seen[i.number]=1; invoices.push(i); } });
    });
  } catch(e) { $('err').innerHTML = '<div class="msg err">'+escH(e.message)+'</div>'; $('result').hidden = true; return; }
  invoices.sort((a,b)=> (a.date+a.number).localeCompare(b.date+b.number));
  const out = MRPCore.build(invoices, opt);
  lastXml = out.xml;
  let tb=0, tv=0, tt=0, nw=0;
  $('rows').innerHTML = out.prepared.map(p=>{
    const base = p.rates.reduce((s,x)=>s+x.base,0), vat = p.rates.reduce((s,x)=>s+x.vat,0);
    tb+=base; tv+=vat; tt+=p.rounded; if (p.warnings.length) nw++;
    const b = p.inv.buyer;
    const who = escH(b.company || b.person || '—') + (b.company && b.person ? '<br><span class="small">'+escH(b.person)+'</span>' : '') + '<br><span class="small">'+escH(b.country)+(b.ico?' · IČO '+escH(b.ico):'')+'</span>';
    const chk = p.warnings.length ? '<td class="w">'+p.warnings.map(escH).join('<br>')+'</td>' : '<td class="ok">V poriadku</td>';
    return '<tr><td>'+escH(p.inv.number)+(p.credit?'<br><span class="small">dobropis</span>':'')+'</td><td style="white-space:nowrap">'+escH(p.inv.date.split('-').reverse().join('. '))+'</td><td>'+who+'</td><td class="r">'+fmt(base)+'</td><td class="r">'+fmt(vat)+'</td><td class="r">'+fmt(p.rounding)+'</td><td class="r"><b>'+fmt(p.rounded)+'</b></td>'+chk+'</tr>';
  }).join('');
  $('kCount').textContent = out.prepared.length;
  $('kBase').textContent = fmt(MRPCore.r2(tb)); $('kVat').textContent = fmt(MRPCore.r2(tv)); $('kTotal').textContent = fmt(MRPCore.r2(tt));
  const notes = [];
  if (nw) notes.push(nw + ' ' + (nw===1?'faktúra má':'faktúry majú') + ' upozornenie – skontrolujte ich pred importom.');
  if (dup) notes.push(dup + ' duplicitných faktúr (rovnaké číslo vo viacerých súboroch) bolo vynechaných.');
  $('warnAll').innerHTML = notes.map(n=>'<div class="msg">'+escH(n)+'</div>').join('');
  if (!$('xml').hidden) $('xml').textContent = lastXml;
  $('result').hidden = false; $('status').textContent = '';
}

function fileName(){ const d=new Date(); return 'mrp_faktury_'+d.getFullYear()+String(d.getMonth()+1).padStart(2,'0')+String(d.getDate()).padStart(2,'0')+'.xml'; }
$('dl').addEventListener('click', ()=>{
  if (!lastXml) return;
  const name = fileName();
  const url = URL.createObjectURL(new Blob([lastXml], {type:'application/xml;charset=utf-8'}));
  const a = document.createElement('a'); a.href=url; a.download=name; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(()=>URL.revokeObjectURL(url), 4000);
  $('status').textContent = 'Súbor ' + name + ' sa sťahuje.';
});
$('copy').addEventListener('click', async ()=>{
  try { await navigator.clipboard.writeText(lastXml); $('status').textContent='XML je skopírované do schránky.'; }
  catch(e) { $('xml').hidden=false; $('xml').textContent=lastXml; $('status').textContent='Schránka nie je dostupná – XML je zobrazené nižšie.'; }
});
$('show').addEventListener('click', ()=>{ const x=$('xml'); x.hidden=!x.hidden; $('show').textContent = x.hidden ? 'Zobraziť XML' : 'Skryť XML'; if(!x.hidden) x.textContent=lastXml; });
$('pick').addEventListener('click', ()=>$('file').click());
$('file').addEventListener('change', e=>{ addFiles([...e.target.files]); e.target.value=''; });
$('clear').addEventListener('click', ()=>{ loaded=[]; lastXml=''; $('err').innerHTML=''; run(); });
$('reset').addEventListener('click', ()=>{ fillForm(MRPCore.DEFAULTS); run(); });
const drop = $('drop');
['dragenter','dragover'].forEach(t=>drop.addEventListener(t, e=>{ e.preventDefault(); drop.classList.add('over'); }));
['dragleave','drop'].forEach(t=>drop.addEventListener(t, e=>{ e.preventDefault(); drop.classList.remove('over'); }));
drop.addEventListener('drop', e=>{ if (e.dataTransfer.files.length) addFiles([...e.dataTransfer.files]); });
KEYS.forEach(k=>$(k).addEventListener('change', run));
fillForm(loadOpt());
}
