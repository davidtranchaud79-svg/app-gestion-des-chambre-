const test=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');
const crypto=require('node:crypto');
const path=require('node:path');
const SRC=process.env.RESERVATION_SOURCE_DIR||path.join(__dirname,'..','src');
const HEADERS=['ID','Segment','Chambre','Occupant','Organisme','Téléphone','Arrivée prévue','Départ prévu','Unité','Qté','Tarif unitaire','Montant prévu','Encaissé','Solde','Statut dossier','Check-in réel','Check-out réel','Canal','Notes','Début occupation','Fin occupation','Actif aujourd’hui','Mouvement du jour','Statut exploitation','Chevauchement'];

class Range {
  constructor(sheet,r,c,n=1,m=1){Object.assign(this,{sheet,r,c,n,m});}
  getValues(){return Array.from({length:this.n},(_,i)=>Array.from({length:this.m},(_,j)=>this.sheet.rows[this.r+i-1]?.[this.c+j-1]??''));}
  getFormulas(){return this.getValues().map(row=>row.map(v=>typeof v==='string'&&v.startsWith('=')?v:''));}
  getValue(){return this.getValues()[0][0];}
  setValues(rows){assert.equal(rows.length,this.n);for(let i=0;i<this.n;i++){assert.equal(rows[i].length,this.m);this.sheet.rows[this.r+i-1]??=[];for(let j=0;j<this.m;j++)this.sheet.rows[this.r+i-1][this.c+j-1]=rows[i][j];}this.sheet.writes.push({r:this.r,c:this.c,n:this.n,m:this.m});return this;}
  setValue(value){return this.setValues(Array.from({length:this.n},()=>Array(this.m).fill(value)));}
  setFormula(value){return this.setValue(value);}
  setNumberFormat(){return this;}merge(){return this;}setNote(){return this;}setBackground(){return this;}setFontColor(){return this;}setFontWeight(){return this;}setFontSize(){return this;}setHorizontalAlignment(){return this;}setVerticalAlignment(){return this;}setWrap(){return this;}setBorder(){return this;}setBackgrounds(){return this;}setNotes(){return this;}
}
class Sheet {
  constructor(name,rows=[],maxRows=100){Object.assign(this,{name,rows,maxRows,maxColumns:40,writes:[]});}
  getName(){return this.name;}getSheetId(){return this.name.length;}getParent(){return this.parent;}
  getLastRow(){let n=this.rows.length;while(n&&(!this.rows[n-1]||this.rows[n-1].every(v=>v===''||v===null||v===undefined)))n--;return n;}
  getLastColumn(){return Math.max(1,...this.rows.map(r=>r?.length||0));}
  getMaxRows(){return this.maxRows;}getMaxColumns(){return this.maxColumns;}
  insertRowsAfter(_,n){this.maxRows+=n;}insertColumnsAfter(_,n){this.maxColumns+=n;}
  getRange(r,c,n,m){if(typeof r==='string'){const p=r.match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/);const num=t=>[...t].reduce((a,c)=>a*26+c.charCodeAt(0)-64,0);return new Range(this,+p[2],num(p[1]),p[4]?+p[4]-+p[2]+1:1,p[3]?num(p[3])-num(p[1])+1:1);}return new Range(this,r,c,n,m);}
  appendRow(row){return this.getRange(this.getLastRow()+1,1,1,row.length).setValues([row]);}
  clear(){this.rows=[];return this;}setHiddenGridlines(){return this;}setFrozenRows(){return this;}setFrozenColumns(){return this;}setColumnWidths(){return this;}setColumnWidth(){return this;}setRowHeights(){return this;}autoResizeColumns(){return this;}setConditionalFormatRules(){return this;}
}
function pad(rows){return [[],[],[],[],HEADERS,...rows];}
function record(id='R1',name='Résident test',arrival=new Date(2026,11,5),departure=new Date(2026,11,10)){
  const row=Array(25).fill('');Object.assign(row,{0:id,1:'Résident',2:'A',3:name,6:arrival,7:departure,8:'Mois',9:1,10:490,11:490,12:10,13:480,14:'Prévu',17:'Direct'});return row;
}
function context(){
  const sheets=new Map();const ss={getName:()=>'Classeur de test',getId:()=>vm.runInContext('CONFIG.spreadsheetId',ctx),getSheetByName:n=>sheets.get(n),insertSheet:n=>add(n,[]),toast(){},setActiveSheet(){}};
  function add(name,rows){const sheet=new Sheet(name,rows);sheet.parent=ss;sheets.set(name,sheet);return sheet;}
  const cache=new Map(),props=new Map([['ADMIN_PIN','test-only-pin']]);let uuid=0;
  const ctx=vm.createContext({console:{log(){}},Date,Math,JSON,Number,String,Object,Array,RegExp,Set,Map,
    Utilities:{getUuid:()=>`00000000-0000-4000-8000-${String(++uuid).padStart(12,'0')}`,computeDigest:(_,s)=>crypto.createHash('sha256').update(s).digest(),base64EncodeWebSafe:b=>Buffer.from(b).toString('base64url'),DigestAlgorithm:{SHA_256:'sha256'},formatDate:(d,tz,fmt)=>fmt==='yyyy-MM-dd'?`${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`:fmt==='dd/MM/yyyy'?`${d.getDate()}/${d.getMonth()+1}/${d.getFullYear()}`:'TEST',formatString:(fmt,n)=>Number(n).toFixed(2)+' €'},
    Session:{getScriptTimeZone:()=>'Europe/Paris'},
    CacheService:{getScriptCache:()=>({get:k=>cache.get(k)||null,put:(k,v)=>cache.set(k,v),remove:k=>cache.delete(k)})},
    PropertiesService:{getScriptProperties:()=>({getProperty:k=>props.get(k)||null,setProperty:(k,v)=>props.set(k,v)})},
    LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},
    ScriptApp:{AuthMode:{FULL:{native:true}},getProjectTriggers:()=>[]},
    SpreadsheetApp:{openById:()=>ss,getActiveSpreadsheet:()=>ss,flush(){},BorderStyle:{SOLID:'solid',SOLID_THICK:'thick'}},
    MailApp:{sendEmail(){throw new Error('Tests must not send email');}},
  });
  const source=fs.readdirSync(SRC).filter(f=>f.endsWith('.gs')).sort().map(f=>fs.readFileSync(path.join(SRC,f),'utf8')).join('\n');
  vm.runInContext(source,ctx);
  add('Registre',pad([]));add('Chambres',[[],[],[],[],[],['A','2','Single',1,'Court séjour',25,490,'Ouverte']]);add('Reservations_Public',[Array(20).fill('En-tête')]);add('Saisie résidents',[[],[],[],[],Array(11).fill('En-tête')]);
  return {ctx,ss,sheets,cache,props,add,run:s=>vm.runInContext(s,ctx)};
}

test('all client scripts compile after Apps Script template expansion',()=>{
  for(const name of fs.readdirSync(SRC).filter(f=>f.endsWith('.html'))){
    const source=fs.readFileSync(path.join(SRC,name),'utf8');
    for(const match of source.matchAll(/<script>([\s\S]*?)<\/script>/g))new Function(match[1].replace(/<\?[!=]*[\s\S]*?\?>/g,'{}'));
  }
});
test('l’accès public aux chambres ne demande aucun compte Google et l’administrateur reste protégé',()=>{
  const manifest=JSON.parse(fs.readFileSync(path.join(SRC,'appsscript.json'),'utf8'));
  assert.deepEqual(manifest.webapp,{access:'ANYONE_ANONYMOUS',executeAs:'USER_DEPLOYING'});
  const c=context();
  assert.throws(()=>c.ctx.assertAdminToken_(''),/Session admin expirée/);
  assert.throws(()=>c.ctx.createManualResidentEntry({occupant:'Tentative'},''),/Session admin expirée/);
  assert.throws(()=>c.ctx.adminApproveReservation('','inconnu',''),/Session admin expirée/);
  assert.throws(()=>c.ctx.adminRejectReservation('','inconnu',''),/Session admin expirée/);
  const admin=c.ctx.getAdminDashboard('');
  assert.equal(admin.ok,false);
  const publicCode=fs.readFileSync(path.join(SRC,'Code.gs'),'utf8');
  assert.match(publicCode,/const isAdmin = view === 'admin'/);
  assert.match(publicCode,/isAdmin \? 'Admin' : 'Index'/);
});

test('calendar dates reject silent overflow and count the DST boundary correctly',()=>{
  const c=context();assert.throws(()=>c.ctx.parseDate_('2026-02-30','test'));assert.throws(()=>c.ctx.parseDate_('2026-13-01','test'));assert.equal(c.ctx.parseDate_('2028-02-29','test').getDate(),29);assert.equal(c.ctx.normalizeStay_({arrival:'2026-03-28',departure:'2026-03-30'}).nights,2);
});
test('registry insertion follows the actual twenty-five-column schema and escapes formulas',()=>{
  const c=context(),a=new Date(2026,11,5),d=new Date(2026,11,10);const row=c.ctx.buildRegistryRow_({id:'X',segment:'Résident',room:'A',occupant:'=IMPORTXML("x","y")',arrival:a,departure:d,amount:50,paid:10,status:'Prévu'});
  assert.equal(row.length,25);assert.equal(row[19],a);assert.equal(row[20],d);assert.match(row[3],/^'/);assert.equal(row[24],'');assert.equal(row[13],40);
});
test('refresh preserves business input columns and archives old timestamps before repairing derived data',()=>{
  const c=context(),row=record();row[24]=new Date(2026,0,1);const sheet=c.add('Registre',pad([row]));const before=JSON.stringify(row.slice(0,19));c.ctx.refreshRegistryOperationalFlags_(c.ss);assert.equal(JSON.stringify(sheet.rows[5].slice(0,19)),before);assert.ok(sheet.rows[5][19] instanceof Date);assert.ok(sheet.rows[5][20] instanceof Date);assert.equal(sheet.rows[5][24],'');assert.equal(sheet.rows[4][25],'Horodatage récupéré (ancien code)');assert.equal(+sheet.rows[5][25],+new Date(2026,0,1));c.ctx.refreshRegistryOperationalFlags_(c.ss);assert.equal(sheet.getLastColumn(),26);
});
test('occupancy overlapping the same room is marked in column Y for both stays',()=>{
  const c=context(),sheet=c.add('Registre',pad([record(),record('R2')]));c.ctx.refreshRegistryOperationalFlags_(c.ss);assert.equal(sheet.rows[5][24],'Chevauchement');assert.equal(sheet.rows[6][24],'Chevauchement');
});
test('a partially filled row without an ID is never overwritten',()=>{
  const c=context(),row=Array(25).fill('');row[3]='À conserver';const sheet=c.add('Registre',pad([row,record()]));assert.equal(c.ctx.firstEmptyRow_(sheet,6,1),8);assert.equal(sheet.rows[5][3],'À conserver');
});
test('a later stay by the same person does not replace the historical stay',()=>{
  const c=context(),row=record('OLD','Nom identique',new Date(2026,0,1),new Date(2026,1,1));assert.equal(c.ctx.findResidentRegistryMatch_([row],{room:'A',occupant:'Nom identique',arrival:new Date(2026,2,1),departure:new Date(2026,3,1),phone:''}),-1);
});
test('resident integration starts on row 6 and preserves check-in, checkout, and existing payments',()=>{
  const c=context(),r=record();r[15]=new Date(2026,11,5);r[16]=new Date(2026,11,9);const registry=c.add('Registre',pad([r]));c.add('Saisie résidents',[[],[],[],[],Array(11).fill('En-tête'),['A','Résident test','','',new Date(2026,11,5),new Date(2026,11,10),490,'','Direct','Prévu','note']]);c.run('repairRoomStatusFormulas_=()=>{};refreshVisualPlanning_=()=>{};');const result=c.ctx.syncResidentInputRows_(c.ss);assert.equal(result.updated,1);assert.equal(result.added,0);assert.equal(+registry.rows[5][15],+r[15]);assert.equal(+registry.rows[5][16],+r[16]);assert.equal(registry.rows[5][12],10);
});
test('invalid administrator sessions cannot read or write data; logout revokes the token',()=>{
  const c=context();assert.equal(c.ctx.getAdminDashboard('invalid').code,'AUTH_REQUIRED');assert.throws(()=>c.ctx.createManualResidentEntry({},''));const login=c.ctx.adminLogin('test-only-pin','test-browser');assert.equal(login.ok,true);c.ctx.assertAdminToken_(login.token);c.ctx.adminLogout(login.token);assert.throws(()=>c.ctx.assertAdminToken_(login.token));assert.equal(c.sheets.get('Registre').writes.length,0);
});
test('administrator sessions have an absolute expiry and wrong PIN attempts are limited',()=>{
  const c=context(),login=c.ctx.adminLogin('test-only-pin','test-browser'),key=c.ctx.adminTokenKey_(login.token),entry=JSON.parse(c.cache.get(key));entry.expiresAt=Date.now()-1;c.cache.set(key,JSON.stringify(entry));assert.throws(()=>c.ctx.assertAdminToken_(login.token));for(let i=0;i<5;i++)assert.throws(()=>c.ctx.adminLogin('wrong','another-browser'));assert.throws(()=>c.ctx.adminLogin('test-only-pin','another-browser'),/Trop de tentatives/);
});
test('public reservation retries return the same reference and do not write twice',()=>{
  const c=context();c.run('sendReservationReceiptEmail_=()=>({ok:true});notifyAdminNewReservation_=()=>({ok:true});');const p={arrival:'2027-01-05',departure:'2027-01-07',occupant:'Visiteur test',email:'visitor@example.test',phone:'',genderPreference:'Homme',rulesAccepted:true,requestKey:'synthetic-request-1'};const a=c.ctx.createReservation(p),b=c.ctx.createReservation(p);assert.equal(a.ok,true);assert.equal(a.id,b.id);assert.equal(c.sheets.get('Reservations_Public').getLastRow(),2);assert.equal(c.sheets.get('Registre').getLastRow(),5);assert.equal(c.ctx.createReservation({...p,occupant:'autre'}).ok,false);
});
test('a post-save notification failure does not turn a saved reservation into a failed request',()=>{
  const c=context();c.run('sendReservationReceiptEmail_=()=>({ok:false,error:"test"});notifyAdminNewReservation_=()=>{throw new Error("test")};logAdminNotification_=()=>{};');const p={arrival:'2027-02-05',departure:'2027-02-07',occupant:'Visiteur',email:'visitor@example.test',genderPreference:'Femme',rulesAccepted:true};const r=c.ctx.createReservation(p);assert.equal(r.ok,true);assert.equal(r.emailSent,false);assert.equal(c.sheets.get('Reservations_Public').getLastRow(),2);assert.ok(r.emailWarning);
});
test('approving an approved request and rejecting a rejected request are idempotent',()=>{
  const c=context(),token=c.ctx.issueAdminSession_().token;c.run('ensureAdminSheets_=()=>{};findAdminRequestById_=()=>({record:{id:"R",status:"Validée"}});');assert.equal(c.ctx.adminApproveReservation(token,'R','').alreadyProcessed,true);assert.equal(c.ctx.adminRejectReservation(token,'R','').ok,false);c.run('findAdminRequestById_=()=>({record:{id:"R",status:"Refusée"}});');assert.equal(c.ctx.adminRejectReservation(token,'R','').alreadyProcessed,true);
});
test('timer handlers reject forged requests and missing OneSignal setup does not grow the log',()=>{
  const c=context();assert.throws(()=>c.ctx.autoRefreshSheet({triggerUid:'forged',authMode:'FULL'}));assert.throws(()=>c.ctx.mobileScanAndNotify());c.ctx.ScriptApp.getProjectTriggers=()=>[{getUniqueId:()=>123,getHandlerFunction:()=> 'mobileScanAndNotify'}];const message=c.ctx.mobileScanAndNotify({triggerUid:123,authMode:c.ctx.ScriptApp.AuthMode.FULL});assert.match(message,/non configurées/);assert.equal(c.sheets.has('Admin_Notifications'),false);
});
test('calendar rotation is not a conflict, while equal occupied labels still flag a real overlap',()=>{
  const c=context();c.run('planningGetRooms_=()=>[{room:"A",type:"Single"}];');c.ctx.fixture=[{room:'A',arrival:new Date(2026,11,1),departure:new Date(2026,11,5),status:'Prévu',segment:'Court séjour'},{room:'A',arrival:new Date(2026,11,5),departure:new Date(2026,11,10),status:'Prévu',segment:'Court séjour'}];c.run('planningGetRegistryRecords_=()=>fixture;');c.ctx.buildCalendarVisual_(c.ss,new Date(2026,11,1));assert.equal(c.sheets.get('Calendrier').rows[3][6],'A/D');c.ctx.fixture[1].arrival=new Date(2026,11,2);c.ctx.buildCalendarVisual_(c.ss,new Date(2026,11,1));assert.equal(c.sheets.get('Calendrier').rows[3][5],'!');
});

function bureauExemple(){
  const c=context(),ticket='a'.repeat(64),hash=c.ctx.reservationEmpreinte_,profil=hash('membre de test');
  const ligne=[profil,'exemple@example.test',JSON.stringify({reservations:true}),new Date().toISOString()];
  const passage=[hash(ticket),'reservations',profil,Date.now()+85000,hash(JSON.stringify(ligne))];
  const droits=c.add('ACCES_APPLICATIONS',[['Identifiant membre (empreinte)','Compte Google','Autorisations des applications','Enregistré le (UTC)'],ligne]);
  const journal=c.add('PASSAGES_BUREAU',[['Empreinte du passage','Application','Profil','Expiration (ms)','Version des droits'],passage]);
  droits.getSheetId=()=>724318922;journal.getSheetId=()=>1648287352;
  c.ctx.reservationRegistreBureau_=()=>c.ss;
  return {...c,ticket,ligne,passage,droits,journal};
}
test('Bureau · un seul passage puis relecture du profil à chaque action',()=>{
  const c=bureauExemple(),auth=c.ctx.adminLoginBureau(c.ticket);
  assert.equal(auth.ok,true);
  assert.equal(c.ctx.adminLoginBureau(c.ticket).ok,false);
  assert.doesNotThrow(()=>c.ctx.assertAdminToken_(auth.token));
  c.ligne[2]=JSON.stringify({reservations:false});
  assert.throws(()=>c.ctx.assertAdminToken_(auth.token),/expirée/);
  assert.equal(c.cache.has(c.ctx.adminTokenKey_(auth.token)),false);
  assert.doesNotThrow(()=>c.ctx.assertAdminToken_(c.ctx.adminLogin('test-only-pin','test-browser').token));
});
test('Bureau · profil inconnu, mauvais module, accès retiré, expiration et doublon refusés',()=>{
  for(const changer of [c=>c.passage[1]='autre',c=>c.passage[2]='inconnu',c=>c.passage[3]=Date.now()-1,c=>c.journal.rows.push(c.passage),c=>c.droits.rows.push(c.ligne),c=>{c.ligne[2]='{"reservations":false}';c.passage[4]=c.ctx.reservationEmpreinte_(JSON.stringify(c.ligne));}]){
    const c=bureauExemple();changer(c);assert.equal(c.ctx.adminLoginBureau(c.ticket).ok,false);
  }
  const c=context();assert.equal(c.ctx.adminLoginBureau('b'.repeat(64)).ok,false);
});
