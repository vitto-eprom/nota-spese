'use strict';
const $ = id => document.getElementById(id);
const base = 'https://graph.microsoft.com/v1.0';
const scopes = ['User.Read','Files.ReadWrite'];
const months = ['Gennaio','Febbraio','Marzo','Aprile','Maggio','Giugno','Luglio','Agosto','Settembre','Ottobre','Novembre','Dicembre'];
const euro = cents => new Intl.NumberFormat('it-IT',{style:'currency',currency:'EUR'}).format(cents/100);
const pad = x => String(x).padStart(2,'0');
const localToday = () => { const d=new Date();return `${d.getFullYear()}-${pad(d.getMonth()+1)}-${pad(d.getDate())}`; };
const accountHint = () => window.NOTA_SPESE_CONFIG?.clientId || '';
let auth, activeAccount=null, photo=null, photoUrl=null, busy=false, currentWorkbook=null, savedAttempt=null;
const monthKey = date => date.slice(0,7);
const monthFolder = month => `${month.slice(0,4)}/${month.slice(5)}-${months[Number(month.slice(5))-1]}`;
const monthlyName = month => `Rimborso Spese ${month}.xlsx`;
const dir = month => `Nota Spese/${monthFolder(month)}`;
const pathEncode = str => str.split('/').map(encodeURIComponent).join('/');
function notify(msg) { const n=$('toast');n.textContent=msg;n.classList.add('visible');clearTimeout(notify.timer);notify.timer=setTimeout(()=>n.classList.remove('visible'),5000); }
function status(id,msg,kind='') { const n=$(id);n.textContent=msg;n.className=`status ${kind}`; }
function uiBusy(on){busy=on; $('scanButton').disabled=on||!photo;$('saveButton').disabled=on;$('galleryButton').disabled=on;$('refreshButton').disabled=on;}
function messageOf(err) { return err instanceof Error?err.message:String(err); }
function isMissing(e){return e && e.status===404;}
async function token(){
  if(!activeAccount)throw new Error('Effettua prima l’accesso Microsoft 365.');
  try { const result=await auth.acquireTokenSilent({scopes,account:activeAccount});return result.accessToken; }
  catch(error){
    if(error instanceof msal.InteractionRequiredAuthError){await auth.acquireTokenRedirect({scopes,account:activeAccount});throw new Error('Completa l’accesso e riprova.');}
    throw error;
  }
}
async function graph(uri,{method='GET',data,contentType='application/json',headers={}}={}){
  const accessToken=await token();
  const h={Authorization:`Bearer ${accessToken}`,...headers};
  let body;
  if(data!==undefined){body=(contentType==='application/json'?JSON.stringify(data):data);h['Content-Type']=contentType;}
  const res=await fetch(uri.startsWith('https://')?uri:`${base}${uri}`,{method,headers:h,body,cache:'no-store'});
  if(res.status===204)return null;
  if(!res.ok){let raw={};try{raw=await res.json();}catch{}const e=new Error(raw.error?.message||`Microsoft Graph: HTTP ${res.status}`);e.status=res.status;e.code=raw.error?.code;throw e;}
  if(res.status===202)return {pending:true,monitor:res.headers.get('Location')};
  if(res.headers.get('Content-Type')?.includes('application/json'))return res.json();
  return res.arrayBuffer();
}
async function existingPath(path){
  try{return await graph(`/me/drive/root:/${pathEncode(path)}`);}catch(e){if(isMissing(e))return null;throw e;}
}
async function ensureFolder(path){
  let previous='';
  for(const part of path.split('/')){
    const next=previous?`${previous}/${part}`:part;
    if(!await existingPath(next)){
      const parent=previous?`/me/drive/root:/${pathEncode(previous)}:/children`:'/me/drive/root/children';
      try{await graph(parent,{method:'POST',data:{name:part,folder:{},'@microsoft.graph.conflictBehavior':'fail'}});}
      catch(e){if(e.status!==409)throw e;}
    }
    previous=next;
  }
  return existingPath(path);
}
async function putFile(path,blob,contentType){
  // Microsoft Graph upload content supports files up to 250 MB; this app limits receipts to 10 MB.
  return graph(`/me/drive/root:/${pathEncode(path)}:/content`,{method:'PUT',data:blob,contentType});
}
async function ensureWorkbook(month){
  const folder=dir(month);
  await ensureFolder(folder);
  const full=`${folder}/${monthlyName(month)}`;
  let workbook=await existingPath(full);
  if(!workbook){
    const template=await fetch('./Modello_Rimborso_Spese.xlsx',{cache:'no-store'});
    if(!template.ok)throw new Error('Modello Excel locale non disponibile.');
    const blob=await template.blob();
    // Create a completely NEW monthly file; never fetch, patch or overwrite the original workbook.
    // Two phone sessions can race here: on 409 re-read the winner rather than overwrite.
    const parent=await existingPath(folder);
    try {
      const draft=await graph(`/me/drive/items/${parent.id}:/${encodeURIComponent(monthlyName(month))}:/content`,{method:'PUT',data:blob,contentType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',headers:{'If-None-Match':'*'}});
      workbook=draft;
    } catch(e) {if(e.status!==409&&e.status!==412)throw e; workbook=await existingPath(full);}
  }
  if(!workbook?.id)throw new Error('Impossibile preparare il file Excel mensile.');
  // Workbook is a fresh copy of the corporate layout; overwrite only blank header cells.
  { // Idempotent initialization, also repairs an interrupted first setup.
    await graph(`/me/drive/items/${workbook.id}/workbook/worksheets('Rimborso')/range(address='F7')`,{method:'PATCH',data:{values:[[months[Number(month.slice(5))-1]]]}});
    await graph(`/me/drive/items/${workbook.id}/workbook/worksheets('Rimborso')/range(address='G7')`,{method:'PATCH',data:{values:[[ `ANNO : ${month.slice(0,4)}` ]]}});
    // Explicit 32 dates (1–31 plus row42) in appropriate year; leave impossible dates empty.
    // Note: limit to rows 11–41; row 42 is kept blank per original form footer.
    const year=Number(month.slice(0,4)),m=Number(month.slice(5));
    const dateCells=Array.from({length:31},(_,i)=>{
      const d=i+1;
      return d<=new Date(Date.UTC(year,m,0)).getUTCDate()?`${year}-${pad(m)}-${pad(d)}`:'';
    });
    // Excel table date comparisons expect serial date numbers, not ISO strings.
    const excelDates=dateCells.map(iso=>iso?Math.round((Date.parse(iso+'T00:00:00Z')-Date.UTC(1899,11,30))/86400000):'');
    await graph(`/me/drive/items/${workbook.id}/workbook/worksheets('Rimborso')/range(address='A11:A41')`,{method:'PATCH',data:{values:excelDates.map(v=>[v]),numberFormat:excelDates.map(()=>['dd/mm/yyyy'])}});
  }
  currentWorkbook=workbook;return workbook;
}
async function getRows(workbook){
  const id=encodeURIComponent(workbook.id);
  // Read values of the source table in Excel Online; retrieve pages if Graph pages them.
  let next=`/me/drive/items/${id}/workbook/tables('tblNoteSpese')/rows?$top=250`,rows=[];
  while(next){const result=await graph(next);rows.push(...(result.value||[]));next=result['@odata.nextLink']||null;}
  return rows.flatMap(row=>row.values||[]).filter(values=>values.length>=16&&values[10]);
}
function fromExcelDate(value){
  if(typeof value==='number')return new Date(Date.UTC(1899,11,30)+Math.round(value)*86400000).toISOString().slice(0,10);
  if(typeof value==='string')return value.slice(0,10);
  return '';
}
function parsedExpense(values){
  const num=v=>Number(v)||0;
  return {expense_date:fromExcelDate(values[0]),client:String(values[1]||''),amount_cents:Math.round((num(values[3])+num(values[4])+num(values[5])+num(values[16]))*100),category:String(values[11]||'Altro'),id:String(values[10]),filename:String(values[14]||'')};
}
function amountValue(){const raw=$('amount').value.trim().replace(',','.');if(!/^\d+(\.\d{1,2})?$/.test(raw)||Number(raw)<=0)throw new Error('Inserisci un totale valido.');return Math.round(Number(raw)*100);}
function safeExcelText(value){ const text=String(value||''); return /^[=+@-]/.test(text)?`'${text}`:text; }
function expenseValues({id,date,client,cents,category,notes,filename}){
  const columns={Carburante:3,Parcheggi:4,Vitto:5,Altro:16};
  const row=Array(17).fill('');
  row[0]=Math.round((Date.parse(date+'T00:00:00Z')-Date.UTC(1899,11,30))/86400000);
  row[1]=safeExcelText(client);row[2]=0;row[3]=0;row[4]=0;row[5]=0;row[16]=0;
  row[columns[category]]=cents/100;row[6]=cents/100;
  row[7]=safeExcelText(notes);row[8]=Number(date.slice(5,7));row[9]=Number(date.slice(0,4));row[10]=id;
  row[11]=category;row[13]=new Date().toISOString();row[14]=filename;row[15]=id;
  return row;
}
function selectedImage(file){
  if(!file)return;if(!file.type.startsWith('image/'))return notify('Seleziona una fotografia.');
  if(file.size>10*1024*1024)return notify('La foto supera 10 MB.');
  photo=file;savedAttempt=null;
  if(photoUrl)URL.revokeObjectURL(photoUrl);photoUrl=URL.createObjectURL(file);
  $('photoPreview').src=photoUrl;$('photoPreview').hidden=false;$('photoTarget').classList.add('has-image');
  $('details').hidden=false;$('expenseDate').value=localToday();$('amount').value='';$('client').value='';
  status('ocrStatus','Foto pronta. Premi «Leggi scontrino» o compila i dati manualmente.');$('scanButton').disabled=false;
}
async function scan(){
  if(!photo||busy)return;uiBusy(true);status('ocrStatus','Lettura locale della fotografia in corso…');
  try{
    if(typeof Tesseract==='undefined')throw new Error('Libreria OCR non disponibile. Inserisci i dati manualmente.');
    const worker=await Tesseract.createWorker('ita+eng');
    try{
      const result=await worker.recognize(photo);const found=parseReceiptText(result.data.text);
      if(found.date)$('expenseDate').value=found.date;
      if(found.total)$('amount').value=found.total.replace('.',',');
      status('ocrStatus',found.date&&found.total?'Data e totale proposti. Controllali prima di salvare.':'Lettura incompleta. Inserisci o correggi data e totale.','success');
    }finally{await worker.terminate();}
  }catch(e){status('ocrStatus',`${messageOf(e)} Puoi sempre compilare i campi manualmente.`,'error');}
  finally{uiBusy(false);}
}
async function save(e){
  e.preventDefault();if(!activeAccount||!photo||busy)return;
  const date=$('expenseDate').value,client=$('client').value.trim(),category=$('category').value,notes=$('notes').value.trim();
  if(!/^\d{4}-\d{2}-\d{2}$/.test(date)||new Date(date+'T00:00:00Z').toISOString().slice(0,10)!==date){notify('Data non valida.');return;}
  if(client.length<2){notify('Indica il nome cliente.');return;}
  let cents;try{cents=amountValue();}catch(err){notify(messageOf(err));return;}
  const month=monthKey(date);
  const fileExtension=photo.type==='image/png'?'png':photo.type==='image/webp'?'webp':'jpg';
  // Stable ID across retry prevents duplicate expenses after a partial network failure.
  const fingerprint=`${date}|${client}|${cents}|${category}|${notes}|${photo.name}|${photo.size}`;
  if(savedAttempt?.fingerprint!==fingerprint)savedAttempt={fingerprint,id:crypto.randomUUID()};
  const id=savedAttempt.id;
  uiBusy(true);
  try {
    status('cloudStatus','Preparazione Excel mensile…');
    const book=await ensureWorkbook(month);
    const already=(await getRows(book)).some(row=>String(row[10])===id);
    if(!already){
      status('cloudStatus','Caricamento fotografia su OneDrive…');
      await ensureFolder(`${dir(month)}/Scontrini`);
      const filename=`Scontrini/${id}.${fileExtension}`;
      await putFile(`${dir(month)}/${filename}`,photo,photo.type||'image/jpeg');
      status('cloudStatus','Registrazione della spesa nell’Excel mensile…');
      const values=expenseValues({id,date,client,cents,category,notes,filename});
      await graph(`/me/drive/items/${book.id}/workbook/tables('tblNoteSpese')/rows/add`,{method:'POST',data:{values:[values]}});
    }
    $('monthPicker').value=month;
    $('expenseForm').reset();$('photoInput').value='';$('galleryInput').value='';$('photoPreview').hidden=true;
    $('photoPreview').removeAttribute('src');$('photoTarget').classList.remove('has-image');$('details').hidden=true;
    if(photoUrl)URL.revokeObjectURL(photoUrl);photo=null;photoUrl=null;savedAttempt=null;
    status('cloudStatus','Spesa e foto salvate su OneDrive.','success');status('ocrStatus','');notify('Spesa salvata su OneDrive!');
    await reload();
  }catch(err){status('cloudStatus',`${messageOf(err)}. Verifica la connessione e riprova senza cambiare i dati.`,'error');}
  finally{uiBusy(false);}
}
async function photoLink(item){
  if(!item.filename)throw new Error('Foto non associata alla riga.');
  const file=await existingPath(`${dir(monthKey(item.expense_date))}/${item.filename}`);
  if(!file)throw new Error('Fotografia non trovata.');
  window.open(file.webUrl,'_blank','noopener,noreferrer');
}
function expenseNode(item){
  const root=document.createElement('article');root.className='expense-item';
  const icon=document.createElement('div');icon.className='expense-icon';icon.textContent=({Vitto:'☕',Carburante:'⛽',Parcheggi:'🅿',Altro:'🧾'})[item.category]||'🧾';
  const text=document.createElement('div');text.className='expense-text';const title=document.createElement('strong');title.textContent=item.client;
  const meta=document.createElement('small');meta.textContent=`${item.expense_date} · ${item.category}`;text.append(title,meta);
  const right=document.createElement('div');right.className='expense-right';const cost=document.createElement('strong');cost.textContent=euro(item.amount_cents);
  const links=document.createElement('div');links.className='expense-links';const button=document.createElement('button');button.className='delete-button';button.type='button';button.textContent='Foto ↗';
  button.addEventListener('click',()=>photoLink(item).catch(e=>notify(messageOf(e))));links.append(button);right.append(cost,links);root.append(icon,text,right);return root;
}
async function reload(){
  if(!activeAccount)return;
  const month=$('monthPicker').value;if(!/^\d{4}-(0[1-9]|1[0-2])$/.test(month))return;
  $('monthName').textContent=`${months[Number(month.slice(5))-1]} ${month.slice(0,4)}`;
  const list=$('expensesList');list.replaceChildren();
  try {
    const book=await existingPath(`${dir(month)}/${monthlyName(month)}`);
    currentWorkbook=book;
    if(!book){$('monthTotal').textContent=euro(0);$('itemCount').textContent='0';list.textContent='Ancora nessuna spesa per questo mese.';return;}
    const rows=await getRows(book);const items=rows.map(parsedExpense).filter(x=>monthKey(x.expense_date)===month).sort((a,b)=>a.expense_date.localeCompare(b.expense_date));
    $('monthTotal').textContent=euro(items.reduce((sum,item)=>sum+item.amount_cents,0));$('itemCount').textContent=items.length;
    if(!items.length)list.textContent='Nessuna spesa registrata nel mese.';
    for(const item of items)list.append(expenseNode(item));
  }catch(err){$('monthTotal').textContent='—';$('itemCount').textContent='—';list.textContent=messageOf(err);}
}
async function openExcel(){
  const month=$('monthPicker').value;
  try{const book=await existingPath(`${dir(month)}/${monthlyName(month)}`);if(!book)throw new Error('Il file del mese sarà creato al primo salvataggio.');window.open(book.webUrl,'_blank','noopener,noreferrer');}
  catch(err){notify(messageOf(err));}
}
function displayAccount(){
  $('privateArea').hidden=!activeAccount;$('loginButton').hidden=!!activeAccount;$('logoutButton').hidden=!activeAccount;
  $('accountStatus').textContent=activeAccount?`Collegato come ${activeAccount.username}`:'Accedi per collegare il tuo OneDrive aziendale.';
}
async function boot(){
  $('monthPicker').value=localToday().slice(0,7);
  $('photoInput').addEventListener('change',e=>selectedImage(e.target.files[0]));
  $('galleryInput').addEventListener('change',e=>selectedImage(e.target.files[0]));
  $('galleryButton').addEventListener('click',()=>$('galleryInput').click());
  $('scanButton').addEventListener('click',scan);$('expenseForm').addEventListener('submit',save);
  $('monthPicker').addEventListener('change',reload);$('refreshButton').addEventListener('click',reload);$('openExcel').addEventListener('click',openExcel);
  if(!window.NOTA_SPESE_CONFIG||!accountHint()||accountHint().startsWith('INSERISCI_')){
    status('cloudStatus','Configurazione necessaria: inserire Client ID dell’app Entra in config.js.','error');$('loginButton').disabled=true;return;
  }
  if(typeof msal==='undefined'){
    status('cloudStatus','Impossibile caricare la libreria di accesso Microsoft. Serve una connessione Internet.','error');return;
  }
  auth=new msal.PublicClientApplication({auth:{clientId:accountHint(),authority:window.NOTA_SPESE_CONFIG.authority||'https://login.microsoftonline.com/organizations',redirectUri:location.origin+location.pathname},cache:{cacheLocation:'sessionStorage'}});
  // Browser MSAL 2.x handles redirect on PWA mobile browsers without a backend.
  try {
    const result=await auth.handleRedirectPromise();activeAccount=result?.account||auth.getAllAccounts()[0]||null;
    displayAccount();if(activeAccount)await reload();
  }catch(e){status('cloudStatus',`Accesso: ${messageOf(e)}`,'error');}
  $('loginButton').addEventListener('click',async()=>{try{await auth.loginRedirect({scopes});}catch(e){notify(messageOf(e));}});
  $('logoutButton').addEventListener('click',async()=>{try{await auth.logoutRedirect({account:activeAccount});}catch(e){notify(messageOf(e));}});
}
boot();
if('serviceWorker' in navigator&&window.isSecureContext)navigator.serviceWorker.register('./sw.js').catch(()=>{});
