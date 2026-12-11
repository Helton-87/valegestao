'use strict';
const $ = id => document.getElementById(id);
const cash = cents => new Intl.NumberFormat('pt-BR',{style:'currency',currency:'BRL'}).format(cents/100);
const localDate = date => new Intl.DateTimeFormat('fr-CA',{timeZone:'America/Sao_Paulo'}).format(date);
const displayDay = iso => iso.split('-').reverse().join('/');
const displayMonth = iso => new Intl.DateTimeFormat('pt-BR',{month:'short',year:'numeric',timeZone:'UTC'}).format(new Date(iso+'-01T00:00:00Z'));
const clean = value => String(value ?? '').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().replace(/[^a-z0-9]+/g,' ').trim();
const columns = {date:['vencimento','data de vencimento'],title:['numero do titulo','numero titulo','titulo'],category:['categoria'],description:['descricao'],amount:['valor r','valor'],status:['status','situacao']};
let records=[], month=null, day=null, category=null, categoryFilter=null, statusFilter=null, filters={}, importRun=0, activeScreen='importacao', hasImport=false;
function dateKey(value) {
  let iso;
  if (value instanceof Date && !isNaN(value)) iso=[value.getFullYear(),String(value.getMonth()+1).padStart(2,'0'),String(value.getDate()).padStart(2,'0')].join('-');
  else {
    const s=String(value??'').trim();
    const br=s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:\s|$)/);
    if(br) iso=br[3]+'-'+br[2].padStart(2,'0')+'-'+br[1].padStart(2,'0');
    else if(/^\d{4}-\d{2}-\d{2}(?:$|[ T])/.test(s)) iso=s.slice(0,10);
    else if(/^\d{5}(?:\.\d+)?$/.test(s)) {
      const d=XLSX.SSF.parse_date_code(Number(s));
      if(d) iso=[d.y,String(d.m).padStart(2,'0'),String(d.d).padStart(2,'0')].join('-');
    }
  }
  const parsed=new Date(iso+'T00:00:00Z');
  return !isNaN(parsed)&&parsed.toISOString().slice(0,10)===iso ? iso : null;
}
function cents(value) {
  if(typeof value==='number') return Number.isSafeInteger(Math.round(value*100)) ? Math.round(value*100) : null;
  let s=String(value??'').trim().replace(/R\$|\s/g,'').replace(/^\((.*)\)$/,'-$1');
  if(s.includes(',')||/^-?\d{1,3}(\.\d{3})+$/.test(s)) s=s.replace(/\./g,'').replace(',','.');
  return /^-?\d+(\.\d+)?$/.test(s) && Number.isSafeInteger(Math.round(Number(s)*100)) ? Math.round(Number(s)*100) : null;
}
function parse(rows) {
  let positions;
  const header=rows.findIndex(row=>{
    const keys=row.map(clean);
    positions=Object.fromEntries(Object.entries(columns).map(([key,names])=>[key,keys.findIndex(h=>names.includes(h))]));
    return Object.values(positions).every(i=>i>=0);
  });
  if(header<0) return null;
  let skipped=0;
  const data=[];
  const supplierColumn=rows[header].findIndex(value=>['fornecedor','nome do fornecedor','razao social do fornecedor'].includes(clean(value)));
  const collectionColumn=rows[header].findIndex(value=>['colecao','nome da colecao'].includes(clean(value)));
  const paymentColumn=rows[header].findIndex(value=>
    ['codigo de pagamento barras ou pix','codigo para pagamento','codigo de pagamento','linha digitavel','codigo de barras','pix copia e cola'].includes(clean(value))
  );
  for(const row of rows.slice(header+1)){
    const field=k=>row[positions[k]];
    const get=k=>String(field(k)??'').trim();
    if(!Object.keys(columns).some(k=>get(k))) continue;
    const date=dateKey(field('date')), amount=cents(field('amount')), status=clean(get('status'));
    if(!date||amount===null){skipped++;continue;}
    const description=get('description');
    const category=get('category');
    const supplier=String(row[supplierColumn]??'').trim()
      || (['fornecedor','fornecedores'].includes(clean(category))?description:'');
    data.push({date,amount,status,supplier,collection:String(row[collectionColumn]??'').trim(),title:get('title'),payment:String(row[paymentColumn]??'').trim(),description:description||'Sem descrição',category:category||'Sem categoria'});
  }
  return {data,skipped};
}
function message(text,error=false){
  $('notice').textContent=text;
  $('notice').classList.toggle('error',error);
  $('notice').hidden=!text;
}
function expensesSheet(workbook){
  const sheets=workbook.SheetNames.flatMap(name=>{
    const sheet=workbook.Sheets[name];
    const result=parse(XLSX.utils.sheet_to_json(sheet,{header:1,raw:true,blankrows:false,defval:''}));
    return result?[{name,...result}]:[];
  });
  if(!sheets.length) throw Error('Nenhuma aba contém as colunas Vencimento, Número do título, Categoria, Descrição, Valor e Status.');
  return sheets.find(sheet=>clean(sheet.name)==='contas a pagar')
    ?? sheets.find(sheet=>sheet.data.length)
    ?? sheets[0];
}
async function loadFile(file) {
  if(!file) return;
  const run=++importRun;
  message('Lendo planilha…');
  try {
    const ext=file.name.split('.').pop().toLowerCase();
    if(!['xlsx','csv','xls'].includes(ext)) throw Error('Selecione um arquivo XLSX, CSV ou XLS.');
    const workbook=XLSX.read(ext==='csv'?await file.text():await file.arrayBuffer(),{raw:true,cellDates:true,type:ext==='csv'?'string':'array'});
    if(run!==importRun) return;
    const sheet=expensesSheet(workbook);
    message('');
    start(sheet.data);
    $('dashboard').focus({preventScroll:true});
  } catch(error){if(run===importRun) message(error.message||'Não foi possível ler o arquivo.',true);}
}
function updateEntryFilterButton(){
  $('open-entry-filters').hidden=activeScreen!=='entries';
}
const narrowHeader=window.matchMedia?.('(max-width:767px)');
function placeEntryFilterButton(){
  const button=$('open-entry-filters');
  $('header-actions').prepend(button);
}
narrowHeader?.addEventListener('change',placeEntryFilterButton);
placeEntryFilterButton();

function screen(name){
  activeScreen=name;
  document.querySelector('.bottom-nav').hidden=name==='importacao';
  for(const id of ['importacao','dashboard','entries']) $(id).hidden=id!==name;
  $('open-filters').hidden=name!=='dashboard';
  $('clear-filters').hidden=name!=='dashboard';
  updateEntryFilterButton();
  $('clear-entry-filters').hidden=name!=='entries';
  for(const button of document.querySelectorAll('.bottom-nav button')){
    if(button.dataset.screen===name) button.setAttribute('aria-current','page');
    else button.removeAttribute('aria-current');
  }
  $('dashboard-title').textContent=name==='entries'?'Lançamentos':name==='importacao'?'Importar planilha':'Dashboard Financeiro';
  window.scrollTo(0,0);
}
function start(data){
  records=data;
  $('collection-choice').replaceChildren();
  hasImport=true;
  filters={};
  statusFilter=null;
  month=day=category=categoryFilter=null;
  screen('dashboard');
  render();
}
function group(data,key) {
  const totals=new Map();
  for(const row of data) totals.set(key(row),(totals.get(key(row))??0)+row.amount);
  return [...totals];
}
const sum = rows => rows.reduce((total,r)=>total+r.amount,0);
const chronological = (a,b) => a[0].localeCompare(b[0]);
const ranked = (a,b) => b[1]-a[1]||chronological(a,b);
function empty(id){
  const p=document.createElement('p');
  p.textContent='Nenhum lançamento para esta seleção.';
  $(id).replaceChildren(p);
}
function svgEl(tag,attrs={},value){
  const node=document.createElementNS('http://www.w3.org/2000/svg',tag);
  for(const [k,v] of Object.entries(attrs)) node.setAttribute(k,v);
  if(value!==undefined) node.textContent=value;
  return node;
}
function plot(id,values,format,pick,selected,line,overdueDates) {
  if(!values.length) return empty(id);
  const width=line?Math.max(630,values.length*88+108,window.innerWidth>=768?$(id).clientWidth:0):values.length*56+108, height=248, left=84, top=22, bottom=207;
  const low=Math.min(0,...values.map(v=>v[1])), high=Math.max(1,...values.map(v=>v[1]));
  const y=v=>bottom-(v-low)/(high-low)*(bottom-top);
  const step=(width-left-20)/values.length;
  const x=i=>left+step*(i+.5);
  const wrapper=document.createElement('div');
  wrapper.className='plot';
  const svg=svgEl('svg',{width,height,role:'group','aria-label':line?'Totais por mês':'Totais por dia'});
  for(let i=0;i<=4;i++){
    const value=low+(high-low)*i/4, pos=y(value);
    svg.append(svgEl('line',{x1:left,y1:pos,x2:line?width-16:'98%',y2:pos,stroke:'#e2eae5'}),svgEl('text',{x:left-9,y:pos+4,'text-anchor':'end'},new Intl.NumberFormat('pt-BR',{notation:'compact',maximumFractionDigits:1}).format(value/100)));
  }
  if(line){
    let curve='M '+x(0)+' '+y(values[0][1]);
    for(let i=1;i<values.length;i++){
      const middle=(x(i-1)+x(i))/2;
      curve+=' C '+middle+' '+y(values[i-1][1])+', '+middle+' '+y(values[i][1])+', '+x(i)+' '+y(values[i][1]);
    }
    const area=curve+' L '+x(values.length-1)+' '+y(0)+' L '+x(0)+' '+y(0)+' Z';
    svg.append(svgEl('path',{d:area,fill:'#e7f0eb'}),svgEl('path',{d:curve,fill:'none',stroke:'#0e4538','stroke-width':3}));
  }
  values.forEach(([key,value],i)=>{
    const label=format(key), pos=y(value), axis=y(0), barWidth=Math.min(38,step*.58);
    const overdue=!line&&overdueDates.has(key);
    const detail=label+' · '+cash(value)+(overdue?' · Vencido':'');
    const item=svgEl('g',{role:'button',tabindex:0,'aria-label':detail,'aria-pressed':String(selected===key)});
    item.append(svgEl('title',{},detail),svgEl('rect',{x:x(i)-step/2,y:top-10,width:step,height:height-top,fill:'transparent'}));
    item.append(line?svgEl('circle',{class:'mark',cx:x(i),cy:pos,r:6,fill:'#0e4538',stroke:'white','stroke-width':2}):svgEl('rect',{class:overdue?'mark overdue-bar':'mark',x:x(i)-barWidth/2,y:Math.min(pos,axis),width:barWidth,height:Math.max(2,Math.abs(axis-pos)),rx:4,fill:'#afc9bb'}));
    item.append(svgEl('text',{x:x(i),y:bottom+23,'text-anchor':'middle'},label));
    item.addEventListener('click',()=>pick(key));
    item.addEventListener('keydown',event=>{if(['Enter',' '].includes(event.key)){event.preventDefault();pick(key);}});
    svg.append(item);
  });
  wrapper.append(svg);
  $(id).replaceChildren(wrapper);
}
function bars(id,values,pick,selected) {
  if(!values.length) return empty(id);
  const list=document.createElement('div');
  list.className='bars';
  const max=Math.max(1,...values.map(([,v])=>Math.abs(v)));
  for(const [key,value] of values){
    const item=document.createElement(pick?'button':'div');
    item.className='bar-item';
    const label=document.createElement('span'),track=document.createElement('span'),fill=document.createElement('i'),total=document.createElement('strong');
    label.textContent=key;
    track.className='track';
    track.setAttribute('aria-hidden','true');
    fill.style.width=100*Math.abs(value)/max+'%';
    track.append(fill);
    total.className='bar-value';
    total.textContent=cash(value);
    item.append(label,track,total);
    if(pick){
      item.setAttribute('aria-pressed',String(selected===key));
      item.addEventListener('click',()=>pick(key));
    }
    list.append(item);
  }
  $(id).replaceChildren(list);
}
function reveal(id) {
  const section=$(id);
  section.setAttribute('tabindex','-1');
  section.focus({preventScroll:true});
  section.scrollIntoView({block:'nearest'});
}
const isOpen=row=>['em aberto','aberto','vencido','a vencer','pendente','em atraso','atrasado','parcial','parcialmente pago'].includes(row.status);

function renderAlerts(){
  const today=localDate(new Date());
  const overdue=records.filter(row=>isOpen(row)&&row.date<today)
    .sort((a,b)=>a.date.localeCompare(b.date)||b.amount-a.amount);
  const badge=$('alerts-count');
  badge.textContent=overdue.length>99?'99+':String(overdue.length);
  badge.hidden=overdue.length===0;
  $('alerts-button').setAttribute('aria-label',overdue.length
    ? overdue.length+' conta(s) vencida(s). Abrir alertas'
    : 'Alertas de vencimento. Nenhuma conta vencida');
  $('alerts-summary').textContent=overdue.length
    ? overdue.length+' título(s) em atraso · Total '+cash(sum(overdue))
    : hasImport?'Nenhuma conta vencida no momento.':'Importe uma planilha para verificar os vencimentos.';
  const list=$('alerts-list');
  list.replaceChildren();
  $('alerts-view-overdue').disabled=overdue.length===0;
  if(!overdue.length){
    const empty=document.createElement('p');
    empty.className='alerts-empty';
    empty.textContent=hasImport?'Tudo em dia por aqui.':'Os alertas aparecerão após importar uma planilha.';
    list.append(empty);
    return;
  }
  for(const row of overdue){
    const item=document.createElement('article');
    item.className='alert-item';
    const details=document.createElement('div');
    const title=document.createElement('strong');
    title.textContent=row.description;
    const meta=document.createElement('small');
    meta.textContent='Venceu em '+displayDay(row.date)+(row.supplier?' · '+row.supplier:' · '+row.category);
    const amount=document.createElement('span');
    amount.className='alert-amount';
    amount.textContent=cash(row.amount);
    details.append(title,meta);
    item.append(details,amount);
    list.append(item);
  }
}
$('alerts-button').onclick=()=>{
  renderAlerts();
  $('alerts-dialog').showModal();
};
$('close-alerts').onclick=()=>$('alerts-dialog').close();
$('alerts-view-overdue').onclick=()=>{
  if(!records.length) return;
  $('alerts-dialog').close();
  filters={};
  statusFilter='late';
  month=day=category=categoryFilter=null;
  summarySelection=null;
  screen('dashboard');
  render();
};
function filterRecords(selection){
  return records.filter(r=>
    (!selection.from||r.date>=selection.from) && (!selection.to||r.date<=selection.to) &&
    ['category','description','supplier'].every(key=>!selection[key]||r[key]===selection[key])
  );
}
function filterStatus(rows,status,today){
  if(status==='all') return rows;
  if(status==='open') return rows.filter(isOpen);
  if(status==='late') return rows.filter(r=>isOpen(r)&&r.date<today);
  return rows.filter(r=>r.status===status.slice(4));
}
let summarySelection=null;
function hasChartSelection(){
  return Boolean(month||day||category||categoryFilter||summarySelection);
}
function entryRows(){
  if(summarySelection) return summarySelection;
  return filterStatus(filterRecords(filters),statusFilter??'open',localDate(new Date())).filter(row=>
    (!month||row.date.slice(0,7)===month) &&
    (!day||row.date===day) &&
    (!(category||categoryFilter)||row.category===(category||categoryFilter))
  );
}
function renderEntries(){
  const filtered=hasChartSelection()||Boolean(statusFilter&&statusFilter!=='all')||Object.values(filters).some(Boolean);
  const rows=filtered?entryRows():[];
  renderExpenseTable('entry-rows',rows,showExpense);
  $('entries-prompt').hidden=filtered;
  updateEntryFilterButton();
  $('entries-table').hidden=!rows.length;
  $('share-entries').hidden=!rows.length;
  $('share-feedback').hidden=true;
  $('entries-total').hidden=!rows.length;
  $('entries-total').textContent=rows.length?'Total: '+cash(sum(rows)):'';
  $('entries-empty').hidden=!filtered||rows.length>0;
}
function render(){
  summarySelection=null;
  const today=localDate(new Date());
  renderAlerts();
  const periodRows=filterRecords(filters).filter(r=>!month||r.date.slice(0,7)===month);
  const open=periodRows.filter(isOpen);
  const dueToday=records.filter(r=>isOpen(r)&&r.date===today);
  const todayMode=filters.period==='today'&&filters.from===today&&filters.to===today&&(statusFilter??'open')==='open';
  $('today-total').textContent=cash(sum(dueToday));
  $('today-count').textContent=dueToday.length+' título(s)';
  $('show-today').setAttribute('aria-pressed',String(todayMode));
  const late=open.filter(r=>r.date<today);
  const statusRows=filterStatus(periodRows,statusFilter??'open',today);
  if(categoryFilter&&!statusRows.some(r=>r.category===categoryFilter)) categoryFilter=null;
  const rows=categoryFilter?statusRows.filter(r=>r.category===categoryFilter):statusRows;
  for(const [id,totals] of [['open',open],['late',late]]){
    const subset=day?totals.filter(row=>row.date===day):totals;
    $('show-'+id).setAttribute('aria-pressed',String((statusFilter??'open')===id));
    $(id).textContent=cash(sum(subset));
    $(id+'-count').textContent=subset.length+' título(s)';
  }
  $('monthly-section').hidden=Boolean(month);
  if(!month) plot('monthly',group(rows,r=>r.date.slice(0,7)).sort(chronological),displayMonth,key=>{month=key;day=category=categoryFilter=null;render();reveal('daily-section');},month,true);
  $('daily-section').hidden=!month;
  $('titles-section').hidden=!category&&!todayMode;
  if(todayMode) renderExpenseTable('titles',rows.filter(r=>!category||r.category===category),showExpense);
  if(month){
    plot('daily',group(rows,r=>r.date).filter(([,total])=>total!==0).sort(chronological),key=>key.slice(-2),key=>{day=day===key?null:key;category=categoryFilter=null;render();reveal(day?'categories-section':'daily-section');},day,false,new Set(rows.filter(r=>late.includes(r)).map(r=>r.date)));
  }
  const categoryRows=day?rows.filter(r=>r.date===day):statusRows;
  if(day&&category){
    renderExpenseTable('titles',categoryRows.filter(r=>r.category===category),todayMode?showExpense:undefined);
  }
  const categories=group(categoryRows,r=>r.category).sort(ranked);
  bars('categories',categories,key=>{
    if(day){
      category=category===key?null:key;
      render();
      if(category) reveal('titles-section');
      else $('categories').querySelectorAll('button')[categories.findIndex(([value])=>value===key)].focus({preventScroll:true});
      return;
    }
    categoryFilter=categoryFilter===key?null:key;
    day=category=null;
    render();
    $('categories').querySelectorAll('button')[categories.findIndex(([value])=>value===key)].focus({preventScroll:true});
  },day?category:categoryFilter);
  $('descriptions-section').hidden=!categoryFilter;
  if(categoryFilter) bars('descriptions',group(rows,r=>r.description).sort(ranked));
  const summaryRows=day?categoryRows.filter(r=>!category||r.category===category):rows;
  const collectionChoice=$('collection-choice');
  const totals=group(summaryRows.filter(r=>r.collection),r=>r.collection);
  const previous=collectionChoice.value;
  collectionChoice.replaceChildren(new Option(totals.length?'Todas as coleções':'Sem coleção informada',''),
    ...totals.sort(chronological).map(([name])=>new Option(name,name)));
  if(totals.some(([name])=>name===previous)) collectionChoice.value=previous;
  collectionChoice.disabled=!totals.length;
  collectionChoice.onchange=()=>{
    const amount=collectionChoice.value
      ? totals.find(([name])=>name===collectionChoice.value)[1]
      : totals.reduce((total,[,value])=>total+value,0);
    $('collection-total').textContent=totals.length?cash(amount):'—';
  };
  collectionChoice.onchange();
  const upcomingRows=summaryRows.filter(r=>isOpen(r)&&r.date>=today);
  const upcoming=group(upcomingRows,r=>r.date)
    .sort(chronological).slice(0,5).map(([date,amount])=>[displayDay(date),amount]);
  const showBreakdown=expenses=>{
    summarySelection=expenses;
    renderExpenseTable('titles',expenses);
    $('titles-section').hidden=false;
    reveal('titles-section');
  };
  bars('upcoming-expenses',upcoming,date=>
    showBreakdown(upcomingRows.filter(row=>displayDay(row.date)===date)));
  bars('top-expenses',group(summaryRows,r=>r.description).sort(ranked).slice(0,5),description=>
    showBreakdown(summaryRows.filter(row=>row.description===description)));
}
$('file').onchange=event=>{loadFile(event.target.files[0]);event.target.value='';};
$('drop').ondragover=event=>{event.preventDefault();$('drop').classList.add('drag');};
$('drop').ondragleave=()=>$('drop').classList.remove('drag');
$('drop').ondrop=event=>{event.preventDefault();$('drop').classList.remove('drag');loadFile(event.dataTransfer.files[0]);};
$('back-monthly').onclick=()=>{
  month=day=category=categoryFilter=null;
  render();
  reveal('monthly-section');
};
document.querySelector('.brand').onclick=event=>{event.preventDefault();screen('importacao');};
for(const status of ['open','late']){
  $('show-'+status).onclick=()=>{
    if(statusFilter===status) return;
    statusFilter=status;
    day=category=categoryFilter=null;
    render();
  };
}

$('show-today').onclick=()=>{
  const today=localDate(new Date());
  filters={from:today,to:today,period:'today'};
  statusFilter='open';
  month=day=category=categoryFilter=null;
  render();
  renderEntries();
};

const filterForm=$('filter-form');
const filterDialog=$('filters');
const fields=filterForm.elements;
const calendar=$('range-calendar');
const periodOptions=filterForm.querySelectorAll('[data-period]');
const calendarMonthFormat=new Intl.DateTimeFormat('pt-BR',{month:'long',year:'numeric',timeZone:'UTC'});
const utcDate=key=>new Date(key+'T00:00:00Z');
let visibleMonth;
function renderPeriod(){
  const {from,to,period}=fields;
  for(const button of periodOptions) button.setAttribute('aria-pressed',String(button.dataset.period===period.value));
  calendar.hidden=period.value!=='custom';
  filterForm.querySelector('[data-period=custom]').setAttribute('aria-expanded',String(!calendar.hidden));
  $('period-summary').textContent=from.value&&to.value
    ? displayDay(from.value)+(from.value===to.value?'':' a '+displayDay(to.value))
    : calendar.hidden?'':from.value?'Selecione a data final.':'Selecione as datas inicial e final.';
  if(calendar.hidden) return;
  $('calendar-month').textContent=calendarMonthFormat.format(visibleMonth);
  const days=$('calendar-days');
  days.replaceChildren();
  for(let i=0;i<visibleMonth.getUTCDay();i++) days.append(document.createElement('span'));
  const date=new Date(visibleMonth);
  while(date.getUTCMonth()===visibleMonth.getUTCMonth()){
    const key=date.toISOString().slice(0,10);
    const button=document.createElement('button');
    button.type='button';
    button.dataset.date=key;
    button.textContent=date.getUTCDate();
    button.setAttribute('aria-label',displayDay(key));
    button.setAttribute('aria-pressed',String(key>=from.value&&key<=(to.value||from.value)));
    days.append(button);
    date.setUTCDate(date.getUTCDate()+1);
  }
}
for(const button of periodOptions){
  button.onclick=()=>{
    const mode=button.dataset.period;
    if(mode===fields.period.value) return;
    const today=localDate(new Date());
    const end=utcDate(today);
    if(mode==='week') end.setUTCDate(end.getUTCDate()+6);
    fields.period.value=mode;
    fields.from.value=mode==='today'||mode==='week'?today:'';
    fields.to.value=fields.from.value?end.toISOString().slice(0,10):'';
    visibleMonth=utcDate(today.slice(0,7)+'-01');
    renderPeriod();
  };
}
function moveCalendarMonth(delta){
  visibleMonth.setUTCMonth(visibleMonth.getUTCMonth()+delta);
  renderPeriod();
}
$('previous-month').onclick=()=>moveCalendarMonth(-1);
$('next-month').onclick=()=>moveCalendarMonth(1);

let swipeStart=null;
calendar.addEventListener('touchstart',event=>{
  swipeStart=event.touches.length===1?event.touches[0]:null;
},{passive:true});
calendar.addEventListener('touchcancel',()=>{swipeStart=null;},{passive:true});
calendar.addEventListener('touchend',event=>{
  const start=swipeStart;
  swipeStart=null;
  if(!start||event.touches.length) return;
  const end=[...event.changedTouches].find(touch=>touch.identifier===start.identifier);
  if(!end) return;
  const dx=end.clientX-start.clientX;
  const dy=end.clientY-start.clientY;
  if(Math.abs(dx)<45||Math.abs(dx)<Math.abs(dy)*1.5) return;
  event.preventDefault();
  moveCalendarMonth(dx<0?1:-1);
},{passive:false});
$('calendar-days').onclick=event=>{
  const key=event.target.dataset.date;
  if(!key) return;
  if(!fields.from.value||fields.to.value){
    fields.from.value=key;
    fields.to.value='';
  }else{
    [fields.from.value,fields.to.value]=[fields.from.value,key].sort();
  }
  renderPeriod();
  $('calendar-days').querySelector('[data-date="'+key+'"]').focus();
};

$('open-filters').onclick=$('open-entry-filters').onclick=()=>{
  const selection={...filters,status:statusFilter??'open'};
  for(const key of ['category','description','supplier','status']){
    const values=[...new Set(records.map(row=>row[key]).filter(Boolean))]
      .sort((a,b)=>a.localeCompare(b,'pt-BR'));
    const options=key==='status'
      ? [new Option('Todos','all'),new Option('Em Aberto','open'),new Option('Vencido','late'),
        ...values.filter(value=>!['em aberto','vencido'].includes(value))
          .map(value=>new Option(value.charAt(0).toUpperCase()+value.slice(1),'raw:'+value))]
      : [new Option('Todas as opções',''),...values.map(value=>new Option(value,value))];
    fields.namedItem(key).replaceChildren(...options);
    fields.namedItem(key).value=selection[key]||'';
  }
  fields.from.value=selection.from||'';
  fields.to.value=selection.to||'';
  fields.period.value=selection.period||(selection.from?'custom':'all');
  visibleMonth=utcDate((selection.from||localDate(new Date())).slice(0,7)+'-01');
  renderPeriod();
  filterDialog.showModal();
};
$('cancel-filters').onclick=()=>filterDialog.close();
filterForm.onsubmit=event=>{
  event.preventDefault();
  const {status,...next}=Object.fromEntries(new FormData(filterForm));
  if(next.period==='custom'&&(!next.from||!next.to)){
    $('period-summary').textContent='Selecione as duas datas para aplicar o período.';
    return;
  }
  if(next.period==='all') delete next.period;
  filterDialog.close();
  filters=next;
  statusFilter=status;
  month=day=category=categoryFilter=null;
  render();
  renderEntries();
  if(activeScreen==='entries'){
    $('open-entry-filters').focus();
  }
};
$('clear-filters').onclick=$('clear-entry-filters').onclick=()=>{
  filters={};
  statusFilter=null;
  month=day=category=categoryFilter=null;
  render();
  renderEntries();
  if(activeScreen==='entries') $('open-entry-filters').focus();
};

function renderExpenseTable(id,expenses,choose){
  const sorted=expenses.slice().sort((a,b)=>a.date.localeCompare(b.date)||b.amount-a.amount);
  $(id).replaceChildren(...sorted.map(expense=>{
    const row=document.createElement('tr');
    for(const value of [displayDay(expense.date),expense.description,cash(expense.amount)]){
      row.insertCell().textContent=value;
    }
    if(choose){
      const description=row.cells[1];
      const button=document.createElement('button');
      button.type='button';
      button.className='entry-link';
      button.textContent=expense.description;
      button.setAttribute('aria-haspopup','dialog');
      description.replaceChildren(button);
      row.onclick=()=>choose(expense,button);
    }
    return row;
  }));
}
for(const button of document.querySelectorAll('.bottom-nav button')){
  button.onclick=()=>{
    const name=button.dataset.screen;
    if(name===activeScreen) return;
    if(name==='importacao'){
      $('confirm-import').showModal();
      return;
    }
    if(name!=='importacao'&&!hasImport){
      message('Importe uma planilha para acessar esta tela.');
      $('file').focus();
      return;
    }
    if(name==='entries') renderEntries();
    screen(name);
    $(name).focus({preventScroll:true});
  };
}
const swipeArea=document.querySelector('main');
let tabSwipe=null;
swipeArea.addEventListener('touchstart',event=>{
  tabSwipe=null;
  if(!narrowHeader?.matches||activeScreen==='importacao'||event.touches.length!==1) return;
  const scrollable=event.target.closest('.plot,.table-scroll');
  if(scrollable&&scrollable.scrollWidth>scrollable.clientWidth) return;
  const touch=event.touches[0];
  if(touch.clientX<24||touch.clientX>window.innerWidth-24) return;
  tabSwipe={touch,screen:activeScreen};
},{passive:true});
swipeArea.addEventListener('touchcancel',()=>{tabSwipe=null;},{passive:true});
swipeArea.addEventListener('touchend',event=>{
  const start=tabSwipe;
  tabSwipe=null;
  if(!start||start.screen!==activeScreen||event.touches.length) return;
  const end=[...event.changedTouches].find(touch=>touch.identifier===start.touch.identifier);
  if(!end) return;
  const dx=end.clientX-start.touch.clientX;
  const dy=end.clientY-start.touch.clientY;
  if(Math.abs(dx)<58||Math.abs(dx)<Math.abs(dy)*1.5) return;
  if((dx<0&&activeScreen!=='dashboard')||(dx>0&&activeScreen!=='entries')) return;
  event.preventDefault();
  const destination=dx<0?'entries':'dashboard';
  document.querySelector('.bottom-nav [data-screen="'+destination+'"]').click();
},{passive:false});

$('cancel-import').onclick=()=>$('confirm-import').close();
$('return-import').onclick=()=>{
  $('confirm-import').close();
  screen('importacao');
  $('file').focus({preventScroll:true});
};
const details=$('entry-details');
const paymentCode=$('payment-code');
let entryTrigger;
function showExpense(expense,trigger){
  entryTrigger=trigger;
  $('entry-date').textContent=displayDay(expense.date);
  $('entry-category').textContent=expense.category;
  $('entry-description').textContent=expense.description;
  $('entry-title').textContent=expense.title||'Não informado';
  $('entry-amount').textContent=cash(expense.amount);
  paymentCode.value=expense.payment;
  paymentCode.hidden=$('copy-payment').hidden=!expense.payment;
  $('payment-empty').hidden=Boolean(expense.payment);
  $('copy-feedback').textContent='';
  details.showModal();
}
$('close-details').onclick=()=>details.close();
details.addEventListener('close',()=>entryTrigger?.focus({preventScroll:true}));
function closeOnBackdrop(dialog){
  dialog.addEventListener('click',event=>{
    if(event.target!==dialog) return;
    const {left,right,top,bottom}=dialog.getBoundingClientRect();
    if(event.clientX<left||event.clientX>right||event.clientY<top||event.clientY>bottom) dialog.close();
  });
}
closeOnBackdrop(details);
closeOnBackdrop(filterDialog);
closeOnBackdrop($('alerts-dialog'));
$('copy-payment').onclick=async()=>{
  try{
    await navigator.clipboard.writeText(paymentCode.value);
    $('copy-feedback').textContent='Código copiado.';
  }catch{
    paymentCode.focus();
    paymentCode.select();
    $('copy-feedback').textContent='Código selecionado. Use a opção Copiar do dispositivo.';
  }
};

function wrapShareText(context,text,width){
  const lines=[];
  let line='';
  for(const word of text.split(/\s+/)){
    const next=line?line+' '+word:word;
    if(context.measureText(next).width<=width){
      line=next;
      continue;
    }
    if(line) lines.push(line);
    line='';
    for(const letter of word){
      if(context.measureText(line+letter).width>width){
        lines.push(line);
        line='';
      }
      line+=letter;
    }
  }
  return [...lines,line];
}

function makeEntriesImage(){
  const canvas=document.createElement('canvas');
  const ctx=canvas.getContext('2d');
  const expenses=entryRows().slice()
    .sort((a,b)=>a.date.localeCompare(b.date)||b.amount-a.amount);
  if(!expenses.length) throw new Error('Nenhum lançamento para compartilhar.');
  const days=new Map();
  ctx.font='25px system-ui';
  for(const expense of expenses){
    if(!days.has(expense.date)) days.set(expense.date,[]);
    days.get(expense.date).push({amount:expense.amount,lines:wrapShareText(ctx,expense.description,548)});
  }
  const first=(!hasChartSelection()&&filters.from)||expenses[0].date;
  const last=(!hasChartSelection()&&filters.to)||expenses.at(-1).date;
  const interval=displayDay(first)+(first===last?'':' a '+displayDay(last));
  const countDays=(utcDate(last)-utcDate(first))/86400000+1;
  if(countDays<=31){
    const date=utcDate(first);
    for(let i=0;i<countDays;i++){
      const key=date.toISOString().slice(0,10);
      if(!days.has(key)) days.set(key,[]);
      date.setUTCDate(date.getUTCDate()+1);
    }
  }
  const sections=[...days].sort(([a],[b])=>a.localeCompare(b)).map(([date,rows])=>({
    date,rows,height:80+Math.max(54,rows.reduce((height,row)=>height+16+row.lines.length*30,0))
  }));
  const height=645+sections.reduce((total,section)=>total+section.height+16,0);
  const scale=Math.min(1,8192/height);
  canvas.width=Math.floor(1200*scale);
  canvas.height=Math.floor(height*scale);
  ctx.scale(scale,scale);
  const ink='#0e4538', teal='#0e4538';
  function panel(x,y,w,h,r,fill){
    ctx.fillStyle=fill;
    ctx.beginPath();
    ctx.roundRect(x,y,w,h,r);
    ctx.fill();
  }
  function write(value,x,y,size,color=ink,weight=400,align='left',maxWidth=1100){
    ctx.fillStyle=color;
    ctx.font=weight+' '+size+'px system-ui';
    ctx.textAlign=align;
    ctx.fillText(value,x,y,maxWidth);
  }
  const amountFormat=new Intl.NumberFormat('pt-BR',{minimumFractionDigits:2,maximumFractionDigits:2});
  function writeAmount(amount,y){
    write('R$',916,y,25,ink,750);
    write(amountFormat.format(amount/100),1112,y,27,ink,750,'right',148);
  }
  const background=ctx.createLinearGradient(0,0,0,height);
  background.addColorStop(0,'#f7f8f6');
  background.addColorStop(1,'#e7f0eb');
  ctx.fillStyle=background;
  ctx.fillRect(0,0,1200,height);
  panel(-120,-170,830,435,210,'#e7f0eb');
  panel(640,-235,740,430,210,'#f7f8f6');
  panel(66,72,108,108,22,'#0e4538');
  panel(78,97,84,71,9,'#f7f8f6');
  panel(78,97,84,21,0,'#afc9bb');
  panel(94,63,9,29,0,teal);
  panel(138,63,9,29,0,teal);
  for(let i=0;i<6;i++) panel(94+(i%3)*24,127+Math.floor(i/3)*18,10,10,2,teal);
  write('RELATÓRIO',214,122,62,ink,800);
  write('FINANCEIRO',214,185,62,teal,800);
  write('CONTAS A PAGAR  •  BellaNoa',214,229,28,'#0e4538',500);
  panel(748,190,392,59,30,teal);
  write(interval.toUpperCase(),944,227,23,'#f7f8f6',750,'center',364);

  const weekday=new Intl.DateTimeFormat('pt-BR',{weekday:'long',timeZone:'UTC'});
  let y=260;
  for(const {date,rows,height:cardHeight} of sections){
    ctx.shadowColor='#0e453826';
    ctx.shadowBlur=14;
    ctx.shadowOffsetY=6;
    panel(60,y,1080,cardHeight,23,'#f7f8f6');
    ctx.shadowBlur=ctx.shadowOffsetY=0;
    panel(76,y+16,245,cardHeight-32,20,'#e7f0eb');
    write(displayDay(date),198,y+68,36,ink,800,'center',226);
    write(weekday.format(utcDate(date)).toUpperCase(),198,y+105,22,teal,750,'center',224);
    let rowY=y+17;
    if(!rows.length) write('Sem lançamentos no filtro',344,rowY+34,27,'#68756f',650);
    for(const [index,row] of rows.entries()){
      row.lines.forEach((line,i)=>write(line,344,rowY+30+i*30,25,ink,400,'left',548));
      writeAmount(row.amount,rowY+30);
      rowY+=16+row.lines.length*30;
      if(index<rows.length-1){
        ctx.fillStyle='#e2eae5';
        ctx.fillRect(344,rowY,768,1);
      }
    }
    const subtotalY=y+cardHeight-64;
    panel(336,subtotalY,788,52,16,'#e7f0eb');
    write('Subtotal do dia '+displayDay(date).slice(0,5),352,subtotalY+34,24,ink,750);
    writeAmount(sum(rows),subtotalY+35);
    y+=cardHeight+16;
  }
  panel(60,y+4,1080,226,30,teal);
  write('TOTAL A PAGAR NO PERÍODO',600,y+50,24,'#e7f0eb',750,'center');
  write(cash(sum(expenses)),600,y+133,79,'#f7f8f6',800,'center',1000);
  const count=expenses.length===1?'1 LANÇAMENTO':expenses.length+' LANÇAMENTOS';
  write(interval.toUpperCase()+'  •  '+count,600,y+190,23,'#e7f0eb',750,'center');
  ctx.fillStyle=teal;
  ctx.fillRect(130,y+309,270,2);
  ctx.fillRect(800,y+309,270,2);
  ctx.font='50px Georgia, serif';
  ctx.textAlign='center';
  ctx.fillStyle=ink;
  ctx.fillText('BellaNoa',600,y+309);
  write('MODA INFANTIL E TEEN',600,y+348,22,'#0e4538',750,'center');

  const data=canvas.toDataURL('image/png').split(',')[1];
  if(!data) throw new Error('Não foi possível gerar a imagem.');
  const bytes=Uint8Array.from(atob(data),character=>character.charCodeAt(0));
  return new File([bytes],'relatorio-financeiro.png',{type:'image/png'});
}

$('share-entries').onclick=async()=>{
  const button=$('share-entries');
  const feedback=$('share-feedback');
  feedback.hidden=true;
  button.disabled=true;
  try{
    const file=makeEntriesImage();
    const share={files:[file]};
    if(navigator.share&&navigator.canShare?.(share)){
      try{
        await navigator.share(share);
        return;
      }catch(error){
        if(error.name==='AbortError') return;
      }
    }
    const url=URL.createObjectURL(file);
    const link=document.createElement('a');
    link.href=url;
    link.download=file.name;
    document.body.append(link);
    link.click();
    link.remove();
    setTimeout(()=>URL.revokeObjectURL(url),30000);
    feedback.textContent='PNG baixado. Você pode anexá-lo no WhatsApp.';
    feedback.hidden=false;
  }catch{
    feedback.textContent='Não foi possível gerar o PNG. Tente selecionar menos lançamentos.';
    feedback.hidden=false;
  }finally{
    button.disabled=false;
  }
};

if('serviceWorker' in navigator){
  navigator.serviceWorker.register('./sw.js').catch(error=>{
    console.warn('Modo offline indisponível:',error);
  });
}
