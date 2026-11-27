'use strict';

const revenueKey='vale-revenue-v1';
function storedRevenue(){
  try { return JSON.parse(localStorage.getItem(revenueKey))||{}; }
  catch { return {}; }
}
const revenueData=storedRevenue();
const revenueNotes=new Map(revenueData.notes||[]);
const cancellations=new Set(revenueData.cancellations||[]);
const importedDriveFiles=new Map(revenueData.files||[]);
let revenueMonth=null, revenueFilters={}, driveAccess=null, driveInterval, driveBusy=false;
let driveConfig=revenueData.drive||{};
const fiscalChild=(node,name)=>Array.from(node?.children||[]).find(child=>child.localName===name);
const fiscalText=(node,name)=>fiscalChild(node,name)?.textContent.trim()||'';
const fiscalNodes=(xml,name)=>Array.from(xml.getElementsByTagNameNS('*',name));

function readFiscalXML(source){
  const xml=new DOMParser().parseFromString(source,'application/xml');
  if(fiscalNodes(xml,'parsererror').length) throw Error('XML inválido');
  const notes=[], cancelled=[];
  for(const event of fiscalNodes(xml,'retEvento')){
    const info=fiscalChild(event,'infEvento');
    const key=fiscalText(info,'chNFe');
    if(fiscalText(info,'tpEvento')==='110111'&&['135','155'].includes(fiscalText(info,'cStat'))&&/^\d{44}$/.test(key)) cancelled.push(key);
  }
  const protocols=new Map(fiscalNodes(xml,'infProt').map(info=>[fiscalText(info,'chNFe'),fiscalText(info,'cStat')]));
  for(const info of fiscalNodes(xml,'infNFe')){
    const key=info.getAttribute('Id')?.replace(/^NFe/,'');
    if(!/^\d{44}$/.test(key||'')) continue;
    const status=protocols.get(key);
    if(['101','151','155'].includes(status)){cancelled.push(key);continue;}
    if(!['100','150'].includes(status)) continue;
    const ide=fiscalChild(info,'ide');
    const model=fiscalText(ide,'mod');
    if(!['55','65'].includes(model)||fiscalText(ide,'tpNF')!=='1'||fiscalText(ide,'finNFe')!=='1') continue;
    const date=(fiscalText(ide,'dhEmi')||fiscalText(ide,'dEmi')).slice(0,10);
    const amount=cents(fiscalText(fiscalChild(fiscalChild(info,'total'),'ICMSTot'),'vNF'));
    if(!dateKey(date)||amount===null) continue;
    const buyer=fiscalChild(info,'dest');
    const customer=fiscalText(buyer,'xNome');
    const customerId=fiscalText(buyer,'CNPJ')||fiscalText(buyer,'CPF')||customer;
    const items=Array.from(info.children).filter(node=>node.localName==='det').flatMap(detail=>{
      const product=fiscalChild(detail,'prod');
      const name=fiscalText(product,'xProd');
      const code=fiscalText(product,'cProd')||name;
      const quantity=Number(fiscalText(product,'qCom'));
      const value=cents(fiscalText(product,'vProd'));
      return name&&Number.isFinite(quantity)&&quantity>0&&value!==null?[{code,name,quantity,value}]:[];
    });
    notes.push({key,date,model,number:fiscalText(ide,'nNF'),customer,customerId,amount,items});
  }
  return {notes,cancelled};
}
function persistRevenue(){
  localStorage.setItem(revenueKey,JSON.stringify({notes:[...revenueNotes],cancellations:[...cancellations],files:[...importedDriveFiles],drive:driveConfig}));
}
function mergeFiscalXML(source){
  const {notes,cancelled}=readFiscalXML(source);
  let added=0;
  for(const note of notes){
    if(!revenueNotes.has(note.key)) added++;
    revenueNotes.set(note.key,note);
  }
  cancelled.forEach(key=>cancellations.add(key));
  return {added,supported:notes.length+cancelled.length};
}
function revenueMessage(value){
  $('revenue-status').textContent=value;
  $('revenue-status').hidden=!value;
}
function validRevenue(){
  return [...revenueNotes.values()].filter(note=>!cancellations.has(note.key));
}
function showRevenueNotes(notes,title){
  $('revenue-details-title').textContent=title;
  $('revenue-notes').replaceChildren(...notes.slice().sort((a,b)=>a.date.localeCompare(b.date)||b.amount-a.amount).map(note=>{
    const row=document.createElement('tr');
    for(const value of [displayDay(note.date),note.model==='55'?'NF-e':'NFC-e',note.number,note.customer||'Não identificado',cash(note.amount)]) row.insertCell().textContent=value;
    return row;
  }));
  $('revenue-details-card').hidden=false;
  reveal('revenue-details-card');
}
function renderRevenue(){
  const base=validRevenue().filter(note=>
    (!revenueFilters.from||note.date>=revenueFilters.from)&&(!revenueFilters.to||note.date<=revenueFilters.to)&&
    (!revenueFilters.model||note.model===revenueFilters.model)&&(!revenueFilters.customer||note.customerId===revenueFilters.customer)&&
    (!revenueFilters.product||note.items.some(item=>item.code===revenueFilters.product))
  );
  // When filtering a product, use its line values rather than the whole invoice.
  const value=note=>revenueFilters.product?note.items.filter(item=>item.code===revenueFilters.product).reduce((n,item)=>n+item.value,0):note.amount;
  const rows=base.map(note=>({...note,amount:value(note)}));
  const months=group(rows,note=>note.date.slice(0,7)).sort(chronological);
  const best=months.slice().sort(ranked)[0];
  if(revenueMonth&&!months.some(([key])=>key===revenueMonth)) revenueMonth=null;
  const selected=revenueMonth?rows.filter(note=>note.date.startsWith(revenueMonth)):rows;
  $('revenue-total').textContent=cash(sum(selected));
  $('revenue-best').textContent=best?cash(best[1]):'—';
  $('revenue-best-month').textContent=best?displayMonth(best[0]):'';
  $('revenue-details-card').hidden=true;
  plot('revenue-monthly',months,displayMonth,key=>{
    revenueMonth=key===revenueMonth?null:key;
    renderRevenue();
    if(revenueMonth) reveal('revenue-daily-card');
  },revenueMonth,false,new Set(),'Faturamento por mês');
  $('revenue-daily-card').hidden=!revenueMonth;
  if(revenueMonth){
    $('revenue-daily-title').textContent='Faturamento por dia · '+displayMonth(revenueMonth);
    plot('revenue-daily',group(selected,note=>note.date).sort(chronological),date=>date.slice(-2),date=>
      showRevenueNotes(selected.filter(note=>note.date===date),'Notas de '+displayDay(date)),null,true,new Set(),'Faturamento por dia');
  }
  const products=new Map(), customers=new Map();
  for(const note of selected){
    for(const item of note.items){
      if(revenueFilters.product&&item.code!==revenueFilters.product) continue;
      if(!products.has(item.code)) products.set(item.code,{name:item.name,quantity:0,notes:new Map()});
      const product=products.get(item.code);
      product.quantity+=item.quantity;
      product.notes.set(note.key,{...note,amount:(product.notes.get(note.key)?.amount||0)+item.value});
    }
    if(note.customerId){
      if(!customers.has(note.customerId)) customers.set(note.customerId,{name:note.customer||'Cliente identificado',amount:0,notes:[]});
      const customer=customers.get(note.customerId);
      customer.amount+=note.amount;
      customer.notes.push(note);
    }
  }
  const productRank=[...products.values()].sort((a,b)=>b.quantity-a.quantity).slice(0,10);
  const customerRank=[...customers.values()].sort((a,b)=>b.amount-a.amount).slice(0,10);
  // Use the displayed index as identity so equal product or customer names stay distinct.
  renderRevenueRank('revenue-products',productRank,'quantity',row=>[...row.notes.values()],value=>new Intl.NumberFormat('pt-BR',{maximumFractionDigits:4}).format(value)+' un.');
  renderRevenueRank('revenue-customers',customerRank,'amount',row=>row.notes,cash);
}
function renderRevenueRank(id,list,metric,notes,format){
  const keys=list.map((row,index)=>[index,row[metric]]);
  bars(id,keys,index=>showRevenueNotes(notes(list[index]),list[index].name),null,format,index=>list[index].name);
}
$('open-revenue').onclick=()=>{
  screen('revenue');
  renderRevenue();
  $('revenue').focus({preventScroll:true});
};
$('revenue-back').onclick=()=>{revenueMonth=null;renderRevenue();reveal('revenue-monthly');};
$('revenue-files').onchange=async event=>{
  const files=[...event.target.files];
  event.target.value='';
  let added=0, ignored=0;
  for(const file of files){
    try{
      const result=mergeFiscalXML(await file.text());
      added+=result.added;
      if(!result.supported) ignored++;
    }catch{ignored++;}
  }
  try{
    persistRevenue();
    revenueMessage(added+' nota(s) nova(s).'+(ignored?' '+ignored+' XML(s) sem nota ou evento compatível.':''));
  }catch{
    revenueMessage('As notas foram lidas, mas o navegador não conseguiu salvar o histórico.');
  }
  renderRevenue();
};
const revenueFilterForm=$('revenue-filter-form');
const revenueFilterDialog=$('revenue-filter-dialog');
$('revenue-open-filter').onclick=()=>{
  const notes=validRevenue();
  const products=new Map(notes.flatMap(note=>note.items.map(item=>[item.code,item.name])));
  const clients=new Map(notes.filter(note=>note.customerId).map(note=>[note.customerId,note.customer||'Cliente identificado']));
  for(const [key,items] of [['product',products],['customer',clients]]){
    revenueFilterForm.elements[key].replaceChildren(new Option('Todos',''),...[...items].sort((a,b)=>a[1].localeCompare(b[1],'pt-BR')).map(([id,name])=>new Option(name,id)));
  }
  for(const field of revenueFilterForm.elements) if(field.name) field.value=revenueFilters[field.name]||'';
  $('revenue-filter-error').hidden=true;
  revenueFilterDialog.showModal();
};
$('revenue-cancel-filter').onclick=()=>revenueFilterDialog.close();
revenueFilterForm.onsubmit=event=>{
  event.preventDefault();
  const next=Object.fromEntries(new FormData(revenueFilterForm));
  if(next.from&&next.to&&next.from>next.to){
    $('revenue-filter-error').textContent='A data final deve ser igual ou posterior à inicial.';
    $('revenue-filter-error').hidden=false;
    return;
  }
  revenueFilters=next;
  revenueMonth=null;
  revenueFilterDialog.close();
  renderRevenue();
};
$('revenue-clear-filter').onclick=()=>{revenueFilters={};revenueMonth=null;renderRevenue();};
closeOnBackdrop(revenueFilterDialog);

const revenueDriveDialog=$('revenue-drive-dialog');
const revenueDriveForm=$('revenue-drive-form');
let googleIdentityScript;

function loadGoogleIdentity(){
  if(window.google?.accounts?.oauth2) return Promise.resolve();
  if(!googleIdentityScript){
    googleIdentityScript=new Promise((resolve,reject)=>{
      const script=document.createElement('script');
      script.src='https://accounts.google.com/gsi/client';
      script.onload=resolve;
      script.onerror=()=>{
        googleIdentityScript=null;
        script.remove();
        reject(Error('Não foi possível abrir a conexão com o Google.'));
      };
      document.head.append(script);
    });
  }
  return googleIdentityScript;
}

$('revenue-drive').onclick=()=>{
  revenueDriveForm.elements.folder.value=driveConfig.folder||'';
  revenueDriveForm.elements.client.value=driveConfig.client||'';
  revenueDriveDialog.showModal();
  loadGoogleIdentity().catch(()=>{});
};
$('revenue-cancel-drive').onclick=()=>revenueDriveDialog.close();
closeOnBackdrop(revenueDriveDialog);

revenueDriveForm.onsubmit=async event=>{
  event.preventDefault();
  const fields=revenueDriveForm.elements;
  const folder=new URL(fields.folder.value);
  const folderId=folder.hostname==='drive.google.com'&&folder.protocol==='https:'&&folder.pathname.match(/\/folders\/([\w-]+)/)?.[1];
  const client=fields.client.value.trim();
  if(!folderId||!/^[-.\w]+\.apps\.googleusercontent\.com$/.test(client)){
    fields.client.setCustomValidity('Informe um link de pasta do Google Drive e um ID de cliente OAuth válidos.');
    fields.client.reportValidity();
    fields.client.setCustomValidity('');
    return;
  }
  revenueDriveDialog.close();
  try{
    await loadGoogleIdentity();
    const oauth=window.google.accounts.oauth2.initTokenClient({
      client_id:client,
      scope:'https://www.googleapis.com/auth/drive.readonly',
      callback:response=>{
        if(response.error||!response.access_token){revenueMessage('A autorização do Google Drive não foi concluída.');return;}
        driveAccess={token:response.access_token,expires:Date.now()+Number(response.expires_in)*1000};
        driveConfig={folder:folder.href,folderId,client};
        clearInterval(driveInterval);
        syncRevenueDrive();
        driveInterval=setInterval(syncRevenueDrive,5*60*1000);
      },
      error_callback:()=>revenueMessage('A janela de autorização do Google foi fechada ou bloqueada.')
    });
    oauth.requestAccessToken({prompt:''});
  }catch(error){revenueMessage(error.message);}
};
async function syncRevenueDrive(){
  if(driveBusy||!driveAccess) return;
  if(Date.now()>=driveAccess.expires){
    clearInterval(driveInterval);
    driveAccess=null;
    revenueMessage('A autorização do Google expirou. Toque em Google Drive para reconectar.');
    return;
  }
  driveBusy=true;
  const access=driveAccess;
  const {folderId}=driveConfig;
  let added=0, ignored=0, found=0;
  const googleFetch=async url=>{
    const response=await fetch(url,{headers:{Authorization:'Bearer '+access.token},cache:'no-store'});
    if(!response.ok) throw Error(response.status===401?'Reconecte sua conta Google para sincronizar.':'Não foi possível ler a pasta ou os arquivos do Drive.');
    return response;
  };
  revenueMessage('Sincronizando XMLs do Google Drive…');
  try{
    const url=new URL('https://www.googleapis.com/drive/v3/files');
    url.searchParams.set('q',"'"+folderId+"' in parents and trashed = false");
    url.searchParams.set('fields','nextPageToken,files(id,name,modifiedTime)');
    url.searchParams.set('pageSize','100');
    let page;
    do{
      if(page) url.searchParams.set('pageToken',page);
      const listing=await (await googleFetch(url)).json();
      for(const file of listing.files||[]){
        if(!/\.xml$/i.test(file.name)) continue;
        found++;
        if(importedDriveFiles.get(file.id)===file.modifiedTime) continue;
        const response=await googleFetch('https://www.googleapis.com/drive/v3/files/'+encodeURIComponent(file.id)+'?alt=media');
        try{
          const result=mergeFiscalXML(await response.text());
          added+=result.added;
          if(!result.supported) ignored++;
          importedDriveFiles.set(file.id,file.modifiedTime);
        }catch{ignored++;}
      }
      page=listing.nextPageToken;
    }while(page);
    persistRevenue();
    revenueMessage(found
      ? 'Drive sincronizado. '+added+' nota(s) nova(s).'+(ignored?' '+ignored+' XML(s) sem nota ou evento compatível.':'')
      : 'Nenhum XML avulso na pasta. Extraia os arquivos RAR e coloque os XMLs nessa pasta.');
  }catch(error){
    revenueMessage(error.message);
  }finally{
    driveBusy=false;
    if(activeScreen==='revenue') renderRevenue();
  }
}
