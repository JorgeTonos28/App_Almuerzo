const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const crypto = require('node:crypto');
process.env.TZ = 'America/Santo_Domingo';
function fixture() {
  let now = new Date('2026-12-15T16:00:00-04:00').getTime(), locked = false, id = 0, failExcel = '', failMail = '';
  class Clock extends Date { constructor(...args) { super(...(args.length ? args : [now])); } static now() { return now; } }
  const props = new Map([['AUTOMATION_OWNER_EMAIL', 'owner@example.com'], ['OPS_START', String(now - 86400000)]]);
  const config = { ADMIN_EMAILS: 'general@example.com', DAILY_REPORT_MODEL_ID: 'model', HORA_ENVIO: '15:00', HORA_ENVIO_VIERNES: '14:00', HORA_RECORDATORIO: '13:00' };
  const files = [], emails = [], triggers = [];
  const rows = [['clave','instante','ejecucion','origen','actor','reporte','estado','detalle_json']];
  const sheet = { getSheetId: () => 42, getLastRow: () => rows.length, getRange(r,c,h,w) { return {
    getValues: () => Array.from({length:h}, (_,i) => (rows[r+i-1] || []).slice(c-1,c-1+w)),
    setValues(values) { values.forEach((v,i) => { rows[r+i-1] ||= []; v.forEach((cell,j) => rows[r+i-1][c+j-1] = cell); }); },
    createTextFinder(key) { return { matchEntireCell() { return this; }, findAll: () => rows.map((row,i) => row[0] === key ? {getRow:()=>i+1}:null).filter(Boolean) }; }
  }; } };
  const user = { email: 'owner@example.com', rol:'ADMIN_GEN', estado:'ACTIVO' };
  const blob = () => ({ setName() { return this; }, setContentType() { return this; } });
  const ctx = vm.createContext({ Date:Clock, console, Set, Map });
  for (const name of ['Code.js','Operations.js','Reports.js']) vm.runInContext(fs.readFileSync(name,'utf8'),ctx);
  const properties = {getProperty:k=>props.get(k)||null, setProperty:(k,v)=>props.set(k,v), deleteProperty:k=>props.delete(k), setProperties:o=>Object.entries(o).forEach(([k,v])=>props.set(k,v))};
  const orders = [{nombre:'Ana',departamentoId:'A',departamento:'Depto A',resumen:'Arroz',detail:{}},
    {nombre:'Luis',departamentoId:'B',departamento:'Depto B',resumen:'Pollo',detail:{}}];
  Object.assign(ctx,{
    PropertiesService:{getScriptProperties:()=>properties},
    LockService:{getScriptLock:()=>({tryLock:()=>{if(locked)return false;locked=true;return true;},releaseLock:()=>locked=false})},
    Session:{getActiveUser:()=>({getEmail:()=>user.email}),getEffectiveUser:()=>({getEmail:()=>'owner@example.com'}),getScriptTimeZone:()=>'America/Santo_Domingo'},
    Utilities:{formatDate:d=>d.toISOString().slice(0,10),getUuid:()=>String(++id),computeDigest:(_,text)=>crypto.createHash('sha256').update(text).digest(),base64EncodeWebSafe:b=>Buffer.from(b).toString('base64url'),DigestAlgorithm:{SHA_256:1},Charset:{UTF_8:1}},
    SpreadsheetApp:{getActive:()=>({getSheetByName:()=>sheet}),flush(){}},
    Drive:{Files:{list:()=>({files}),get:fileId=>files.find(f=>f.id===fileId)||{trashed:true},create:(resource)=>{
      const f={...resource,id:'file'+(++id),md5Checksum:'sum'+id,size:'100'};files.push(f);return f;
    }}},
    DriveApp:{getFileById:()=>({getBlob:blob})},
    MailApp:{getRemainingDailyQuota:()=>1000,sendEmail:opt=>{if(failMail && opt.to===failMail) throw Error('MailApp interrumpido');emails.push(opt);}},
    getUserInfo_:()=>user,
    getConfigValue_:key=>key==='ALL'?config:config[key]||'',
    getMenuCategories_:()=>[{id:'Carnes',nombre:'Carnes'}],
    formatDate_:d=>[d.getFullYear(),String(d.getMonth()+1).padStart(2,'0'),String(d.getDate()).padStart(2,'0')].join('-'),
    getTodayYmd_:()=>ctx.formatDate_(new Clock()),
    getHolidayState_:()=>({calendarAvailable:true,effectiveHolidays:[]}),
    getHolidaysSet_:()=>new Set(),
    getDailyBackupFolder_:()=>({getId:()=>'folder'}),
    readCloseOrders_:()=>{const byDept=ctx.groupOrdersByDepartment_(orders);return {orders,byDept,summary:ctx.getDepartmentOrderSummary_(byDept,{A:'Depto A',B:'Depto B'}),admins:{A:['a@example.com'],B:['b@example.com']}};},
    getDailySummaryCopyRecipients_:()=>'',
    getEmailTemplate_:o=>o.body,
    getAppUrl_:()=>'https://example.com',
    createReportFromTemplate_:(name)=>({name,getSheets:()=>[{}]}),
    createAllDepartmentsReportFromTemplate_:()=>({name:'GENERAL',getSheets:()=>[{}]}),
    exportSheetToPdfBlob_:blob,
    exportSheetToExcelBlob_:temp=>{if(temp.name===failExcel)throw Error('Fallo Excel');return blob();},
    trashTempSpreadsheet_:()=>{},
    alertOperations_:()=>{},
    ScriptApp:{getProjectTriggers:()=>triggers.slice(),deleteTrigger:t=>triggers.splice(triggers.indexOf(t),1),WeekDay:{MONDAY:1,TUESDAY:2,WEDNESDAY:3,THURSDAY:4,FRIDAY:5},newTrigger:handler=>{
      const builder={forSpreadsheet(){return this;},onEdit(){return this;},timeBased(){return this;},everyMinutes(){return this;},everyDays(){return this;},onWeekDay(){return this;},atHour(){return this;},nearMinute(){return this;},create(){const t={getHandlerFunction:()=>handler,getUniqueId:()=>String(++id)};const tid=String(++id);t.getUniqueId=()=>tid;triggers.push(t);return t;}};return builder;
    }}
  });
  return {ctx,props,config,files,emails,rows,user,orders,triggers,advance:ms=>now+=ms,failExcel:name=>failExcel=name,failMail:email=>failMail=email,
    run:()=>ctx.runDailyCloseReportEmails_('2026-12-16',{testRun:false,actor:user.email,source:'test'})};
}
test('cierre repetido conserva los seis archivos y los tres envíos',()=>{
  const b=fixture(); assert.equal(b.run().state,'COMPLETO');assert.equal(b.files.length,6);assert.equal(b.emails.length,3);
  b.run();assert.equal(b.files.length,6);assert.equal(b.emails.length,3);
});
test('PDF guardado y Excel fallido recupera solo ese departamento',()=>{
  const b=fixture();b.failExcel('Depto A');assert.equal(b.run().state,'PARCIAL');assert.equal(b.files.length,5);assert.equal(b.emails.length,2);
  b.failExcel('');assert.equal(b.run().state,'COMPLETO');assert.equal(b.files.length,6);assert.equal(b.emails.length,3);
});
test('MailApp falla y queda incierto hasta conciliación explícita',()=>{
  const b=fixture();b.failMail('a@example.com');assert.equal(b.run().state,'INCIERTO');assert.equal(b.emails.length,2);
  b.failMail('');b.run();assert.equal(b.emails.length,2);
  const s=b.ctx.apiGetCloseStatus('2026-12-16');
  assert.equal(s.view.reports[0].reconcile,true);
  b.ctx.apiReconcileDelivery('2026-12-16',s.view.token,'DEP/A',false,'Verificado con destinatario y consola');
  assert.equal(b.run().state,'COMPLETO');assert.equal(b.emails.length,3);
});
test('crash después de ENVIANDO nunca reenvía a ciegas',()=>{
  const b=fixture();b.run();const row=b.rows.findLast(r=>r[5]==='DEP/A');const r=JSON.parse(row[7]);r.state='ENVIANDO';row[7]=JSON.stringify(r);
  b.run();assert.equal(b.emails.length,3);assert.equal(b.ctx.apiGetCloseStatus('2026-12-16').view.reports[0].state,'INCIERTO');
});
test('doble clic y concurrencia entre fechas se bloquean',()=>{
  const b=fixture();b.props.set('OPS_CLAIM',JSON.stringify({id:'otro',date:'2026-12-16',until:Date.now()+86400000*30}));
  assert.throws(()=>b.run(),/en curso/);assert.equal(b.emails.length,0);
});
test('pausa preserva datos y bloquea correos, recuperación y pruebas',()=>{
  const b=fixture();const state=b.ctx.apiSaveServiceState({...b.ctx.serviceState_(),paused:true});
  assert.equal(state.paused,true);assert.equal(b.ctx.sendEmail_('a@example.com','x','x'),false);
  assert.throws(()=>b.run(),/pausa/);assert.equal(b.ctx.apiSendDailyCloseEmailsTest().ok,false);assert.equal(b.orders.length,2);
  const menu=b.ctx.getMenuDayEndpointPayload_('2026-12-16');assert.equal(menu.servicioPausado,true);assert.equal(menu.items.length,0);
  assert.throws(()=>b.ctx.apiSaveServiceState({...state,revision:0}),/cambió/);
});
test('solo administrador general activo controla pausa y recuperación',()=>{
  const b=fixture();
  for(const [rol,estado] of [['ADMIN_DEP','ACTIVO'],['USER','ACTIVO'],['ADMIN_GEN','INACTIVO']]){
    Object.assign(b.user,{rol,estado});assert.throws(()=>b.ctx.apiSaveServiceState({paused:true}),/administrador/);assert.throws(()=>b.ctx.apiGetCloseStatus('2026-12-16'),/administrador/);
  }
});
test('cuenta institucional instala y reconcilia inventario sin duplicar',()=>{
  const b=fixture();b.ctx.installTriggers();assert.equal(b.triggers.length,8);
  b.ctx.installTriggers();assert.equal(b.triggers.length,8);
  b.config.HORA_ENVIO_VIERNES='15:00';b.ctx.queueSchedule_('admin@example.com');b.ctx.reconcileAutomation_(true);assert.equal(b.triggers.length,4);assert.equal(b.props.has('OPS_PENDING'),false);
  b.user.email='editor@example.com';assert.throws(()=>b.ctx.installTriggers(),/institucional/);assert.equal(b.triggers.length,4);
});
test('activador ajeno y dueño desconocido fallan antes de enviar',()=>{
  const b=fixture();b.ctx.installTriggers();
  assert.throws(()=>b.ctx.scheduledDailyClose({triggerUid:'ajeno'}),/ajeno/);
  b.props.delete('AUTOMATION_OWNER_EMAIL');assert.throws(()=>b.ctx.scheduledDailyClose(),/no autorizada/);assert.equal(b.emails.length,0);
});
test('viernes, feriado trasladado y fecha inválida',()=>{
  const b=fixture();assert.equal(new Date(b.ctx.closeDue_('2026-12-21').time).getHours(),14);
  assert.equal(b.ctx.closeDue_('2026-12-21',new Set(['2026-12-18'])).day,'2026-12-17');
  assert.throws(()=>b.ctx.apiGetCloseStatus('2026-02-30').view.reports);assert.equal(b.ctx.apiGetCloseStatus('2026-12-19').canRecover,undefined);
});
test('cierre sin pedidos válido y repetición inocua',()=>{
  const b=fixture();b.orders.length=0;assert.equal(b.run().state,'SIN PEDIDOS');b.run();assert.equal(b.files.length,0);assert.equal(b.emails.length,0);
});
test('historial antiguo exige verificar envío antes de recuperar',()=>{
  const b=fixture();b.props.set('OPS_START',String(Date.now()+86400000*30));
  const s=b.ctx.apiGetCloseStatus('2026-12-16');assert.equal(s.view.reports[0].state,'HISTÓRICO');assert.equal(s.canRecover,false);
  b.run();assert.equal(b.emails.length,0);
});
test('pruebas tienen historial aislado y solo usan destino de prueba',()=>{
  const b=fixture();b.config.TEST_EMAIL_MODE='TRUE';b.config.TEST_EMAIL_DEST='test@example.com';
  b.ctx.runDailyCloseReportEmails_('2026-12-16',{testRun:true,actor:b.user.email,source:'test'});
  assert.equal(b.files.length,0);assert.equal(b.emails.length,3);assert.ok(b.emails.every(e=>e.to==='test@example.com'));
  b.config.TEST_EMAIL_MODE='FALSE';b.run();assert.equal(b.emails.length,6);assert.equal(b.files.length,6);
});
test('respaldo alterado impide reutilización y reenvío',()=>{
  const b=fixture();b.run();b.files[0].md5Checksum='alterado';
  const s=b.ctx.apiGetCloseStatus('2026-12-16');assert.match(s.view.reports[0].error,/cambió/);b.run();assert.equal(b.emails.length,3);
});
test('recordatorios se reclaman una sola vez por fecha y modo',()=>{
  const b=fixture();const batch=b.ctx.claimReminderBatch_('2026-12-16');assert.ok(batch);assert.equal(b.ctx.claimReminderBatch_('2026-12-16'),null);
  b.config.TEST_EMAIL_MODE='TRUE';assert.ok(b.ctx.claimReminderBatch_('2026-12-16'));
});
test('calendario inaccesible y hoja incompleta producen un fallo visible',()=>{
  const b=fixture();b.ctx.getHolidayState_=()=>({calendarAvailable:false});
  assert.match(b.ctx.apiGetCloseStatus('2026-12-16').error,/calendario/);
  assert.throws(()=>b.run(),/calendario/);
  b.ctx.getHolidayState_=()=>({calendarAvailable:true,effectiveHolidays:[]});
  b.ctx.readCloseOrders_=()=>{throw Error('Hoja Pedidos incompleta');};
  assert.throws(()=>b.run(),/incompleta/);assert.equal(b.emails.length,0);
});

test('una pausa en la hora prevista impide un cierre tardío después de reanudar',()=>{
  const b=fixture();
  const due=b.ctx.closeDue_('2026-12-16').time;
  b.props.set('OPS_PAUSES',JSON.stringify([[due-60000,due+60000]]));
  assert.throws(()=>b.run(),/suspendido/);
  b.ctx.isTodayBusinessDay_=()=>true;b.ctx.getDailyCloseTargetDate_=()=>'2026-12-16';
  assert.equal(b.ctx.scheduledDailyClose(),undefined);assert.equal(b.emails.length,0);
});
test('resultado de un cierre completo repetido indica cero correos nuevos',()=>{
  const b=fixture();b.run();assert.equal(b.run().sentNow,0);
});

test('monitor detecta una omisión con tolerancia y omite cierres pausados',()=>{
  const b=fixture(), alerts=[];b.ctx.alertOperations_=(date,state)=>alerts.push([date,state]);
  b.ctx.scheduledOperationsMonitor();assert.ok(alerts.some(([date,state])=>date==='2026-12-16'&&state==='OMITIDO'));
  alerts.length=0;const time=b.ctx.closeDue_('2026-12-16').time;
  b.props.set('OPS_PAUSES',JSON.stringify([[time-60000,time+60000]]));
  b.ctx.scheduledOperationsMonitor();assert.equal(alerts.length,0);
  assert.ok(JSON.parse(b.props.get('OPS_MONITOR')).at);
});
test('una vista previa vieja no permite recuperar ni cambiar destinatarios',()=>{
  const b=fixture();const status=b.ctx.apiGetCloseStatus('2026-12-16');assert.equal(status.canRecover,true);
  b.config.ADMIN_EMAILS='otro@example.com';
  assert.throws(()=>b.ctx.apiRecoverClose('2026-12-16',status.view.token),/cambió/);
  assert.equal(b.emails.length,0);
});



