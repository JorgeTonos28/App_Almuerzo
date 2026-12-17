// Registro de eventos. Una fila por intento, cambio de artefactos, entrega o conciliación.
// La clave separa definitivamente una simulación de una entrega real.
const REPORT_FORMAT = '1';
const CLOSE_LEASE_MS = 10 * 60 * 1000;

function closeLogHeaders_() {
  return ['clave', 'instante', 'ejecucion', 'origen', 'actor', 'reporte', 'estado', 'detalle_json'];
}

function ensureCloseLog_() {
  const ss = SpreadsheetApp.getActive();
  const headers = closeLogHeaders_();
  let sheet = ss.getSheetByName('RegistroCierres');
  if (!sheet) {
    if (opsProps_().getProperty('OPS_LOG_ID')) throw new Error('Falta RegistroCierres. Restaura el historial antes de continuar.');
    sheet = ss.insertSheet('RegistroCierres');
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
  }
  const actual = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
  if (headers.some((name, i) => name !== actual[i])) throw new Error('Encabezados de RegistroCierres inválidos.');
  const id = String(sheet.getSheetId());
  const saved = opsProps_().getProperty('OPS_LOG_ID');
  if (saved && (id !== saved || (sheet.getLastRow() < 2 && opsProps_().getProperty('OPS_LAST_CLOSE')))) {
    throw new Error('Verifica la integridad de RegistroCierres.');
  }
  if (!saved) opsProps_().setProperty('OPS_LOG_ID', id);
  return sheet;
}

function closeKey_(date, test) {
  return (test ? 'TEST/' : 'REAL/') + date;
}

function readCloseLog_(date, test) {
  const sheet = ensureCloseLog_();
  const key = closeKey_(date, test);
  const log = { sheet, key, reports: {}, last: null, started: null };
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return log;
  const matches = sheet.getRange(2, 1, lastRow - 1, 1).createTextFinder(key).matchEntireCell(true).findAll();
  if (!matches.length) return log;
  const first = matches[0].getRow();
  const rows = sheet.getRange(first, 1, matches[matches.length - 1].getRow() - first + 1, closeLogHeaders_().length).getValues();
  for (const row of rows) {
    if (row[0] !== key) continue;
    const record = JSON.parse(row[7]);
    if (row[5] === 'CIERRE') {
      if (record.state === 'EN CURSO') log.started = record;
      log.last = record;
    } else log.reports[row[5]] = record;
  }
  return log;
}

function writeCloseEvents_(ctx, records) {
  if (!records.length) return;
  const now = Date.now();
  const rows = records.map(record => {
    record.at = now;
    return [ctx.key, new Date(now), ctx.id, ctx.source, ctx.actor, record.key || 'CIERRE',
      record.state, JSON.stringify(record)];
  });
  // La reserva global de cierre es exclusiva incluso entre fechas distintas.
  ctx.sheet.getRange(ctx.sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  SpreadsheetApp.flush();
}

function activeClose_() {
  const claim = JSON.parse(opsProps_().getProperty('OPS_CLAIM') || 'null');
  return claim && claim.until > Date.now() ? claim : null;
}

function withCloseClaim_(date, opts, fn) {
  const claim = withOpsLock_(() => {
    requireRunning_();
    if (activeClose_()) throw new Error('Hay un cierre o una conciliación en curso. Actualiza en unos minutos.');
    const job = { id: Utilities.getUuid(), date, test: !!opts.testRun, until: Date.now() + CLOSE_LEASE_MS };
    opsProps_().setProperty('OPS_CLAIM', JSON.stringify(job));
    return job;
  });
  try {
    const log = readCloseLog_(date, claim.test);
    return fn(Object.assign(log, claim, { source: opts.source, actor: opts.actor || requireAutomationOwner_() }));
  } finally {
    withOpsLock_(() => {
      if (activeClose_()?.id === claim.id) opsProps_().deleteProperty('OPS_CLAIM');
    });
  }
}

function reportHash_(data) {
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,
    JSON.stringify(data), Utilities.Charset.UTF_8)).replace(/=+$/, '');
}

function readCloseOrders_(date) {
  const ss = SpreadsheetApp.getActive();
  const ordersData = readSheetValues_(ss.getSheetByName('Pedidos'), 11);
  const usersData = readSheetValues_(ss.getSheetByName('Usuarios'), 7);
  if (!ordersData.length || ordersData[0][2] !== 'fecha_consumo' || ordersData[0][8] !== 'estado' ||
      !usersData.length || usersData[0][0] !== 'email' || usersData[0][3] !== 'rol') {
    throw new Error('Revisa las hojas Pedidos y Usuarios y sus encabezados.');
  }
  const deptMap = getDepartmentMap_();
  const orders = sortOrdersForGeneralReport_(getOrdersByDateDetailed_(date, {
    ordersData, deptMap, codeMap: getUserCodeMap_(usersData)
  }));
  const byDept = groupOrdersByDepartment_(orders);
  const summary = getDepartmentOrderSummary_(byDept, deptMap);
  return { orders, byDept, summary, admins: getDepartmentAdminsMap_(usersData) };
}

// Inventario paginado, sin descargar los adjuntos durante la vista previa.
function closeFiles_(date, folder) {
  const files = {};
  if (!folder) return files;
  const stamp = date.split('-').reverse().join('-');
  let pageToken;
  do {
    const page = Drive.Files.list({
      q: "'" + folder.getId() + "' in parents and trashed = false",
      fields: 'nextPageToken,files(id,name,mimeType,size,md5Checksum,appProperties)',
      pageSize: 500, supportsAllDrives: true, includeItemsFromAllDrives: true, pageToken
    });
    for (const file of page.files || []) {
      if (file.name.includes(stamp)) {
        if (!files[file.name]) files[file.name] = [];
        files[file.name].push(file);
      }
    }
    pageToken = page.nextPageToken;
  } while (pageToken);
  return files;
}

function matchCloseFile_(files, name, ext, hash, saved) {
  const candidates = files[name + '.' + ext] || [];
  if (!candidates.length) {
    if (saved) {
      const existing = Drive.Files.get(saved.id, { fields: 'trashed', supportsAllDrives: true });
      if (!existing.trashed) throw new Error('El archivo registrado se movió o cambió de nombre. Revisa Drive.');
    }
    return null;
  }
  if (candidates.length > 1) throw new Error('Hay varios archivos ' + name + '.' + ext + '. Revisa Drive.');
  const file = candidates[0];
  const mime = ext === 'pdf' ? 'application/pdf' : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  if (file.mimeType !== mime || !(Number(file.size) > 0) || !file.md5Checksum) throw new Error('Archivo inválido en Drive · ' + file.name);
  const tag = file.appProperties?.lunchHash;
  if ((tag && tag !== hash) || (saved && (file.id !== saved.id || file.md5Checksum !== saved.md5))) {
    throw new Error('El archivo cambió o corresponde a otra versión · ' + file.name);
  }
  return { id: file.id, md5: file.md5Checksum, legacy: !tag && !saved };
}

function planClose_(ctx) {
  const date = ctx.date;
  const data = readCloseOrders_(date);
  const { orders, byDept, summary, admins } = data;
  const specs = summary.map(d => ({
    key: 'DEP/' + d.id, name: d.name, orders: byDept[d.id],
    ...getDepartmentReportRecipients_(d.id, admins)
  }));
  if (orders.length) specs.push({
    key: 'GENERAL', name: 'Resumen general', orders,
    to: joinEmailList_(getConfigValue_('ADMIN_EMAILS')), cc: getDailySummaryCopyRecipients_()
  });
  const folder = !ctx.test && orders.length ? getDailyBackupFolder_(date, true) : null;
  const files = closeFiles_(date, folder);
  const names = new Set();
  reportCategorySnapshot_ = orders.length ? getMenuCategories_(true) : [];
  const format = [REPORT_FORMAT, getConfigValue_('DAILY_REPORT_MODEL_ID'),
    reportCategorySnapshot_.map(c => [c.id, c.nombre])];
  const installation = Number(opsProps_().getProperty('OPS_START'));
  const legacy = !ctx.test && (!installation || (ctx.due || closeDue_(date)).time < installation);
  const reports = specs.map(spec => {
    const name = '[' + spec.name + ' - ' + date.split('-').reverse().join('-') + ']';
    const hash = reportHash_([date, format, spec.key, spec.name, spec.orders]);
    const previous = ctx.reports[spec.key];
    const dest = ctx.test ? String(getConfigValue_('TEST_EMAIL_DEST')) : spec.to;
    const cc = ctx.test ? '' : spec.cc;
    const record = { key: spec.key, name: spec.name, hash, version: REPORT_FORMAT, to: dest, cc,
      state: 'PENDIENTE', attempts: 0, ...previous };
    const item = { spec, name, record };
    if (names.has(name)) throw new Error('Hay departamentos con el mismo nombre de reporte.');
    names.add(name);
    if (ctx.test && previous?.hash !== hash) Object.assign(record, { hash, to: dest, state: 'PENDIENTE', attempts: 0 });
    if (ctx.test && record.to !== dest) Object.assign(record, { to: dest, state: 'PENDIENTE' });
    try {
      if (record.hash !== hash) throw new Error('Los pedidos o el formato cambiaron. Revisa el historial.');
      if (record.state !== 'ENVIADO' && record.to && (record.to !== dest || record.cc !== cc)) {
        throw new Error('Los destinatarios cambiaron. Revisa la configuración original.');
      }
      if (!record.to) Object.assign(record, { to: dest, cc });
      for (const ext of ['pdf', 'xlsx']) {
        record[ext] = matchCloseFile_(files, name, ext, hash, record[ext]);
      }
      if (record.state === 'ENVIANDO') record.state = 'INCIERTO';
      if (!previous && (legacy || record.pdf?.legacy || record.xlsx?.legacy)) record.state = 'HISTÓRICO';
      if (previous && (record.pdf?.legacy || record.xlsx?.legacy)) record.state = 'HISTÓRICO';
      if (record.state !== 'ENVIADO' && (!dest || !uniqueEmailList_([dest, cc]).every(isValidEmailAddress_))) {
        item.blocked = 'Revisa los destinatarios configurados.';
      }
    } catch (err) { item.blocked = err.message; }
    return item;
  });
  const removed = Object.keys(ctx.reports).filter(key => !specs.some(spec => spec.key === key));
  if (removed.length || (!ctx.test && ctx.started && ctx.started.dataset !== reportHash_(reports.map(r => r.record.hash)))) {
    throw new Error('Los reportes difieren del cierre registrado. Revisa los pedidos antes de continuar.');
  }
  return { ...data, folder, reports };
}

function pendingActions_(item, test) {
  const r = item.record;
  if (item.blocked || ['INCIERTO', 'HISTÓRICO', 'ENVIANDO'].includes(r.state)) return [];
  const actions = [];
  if (!test && !r.pdf) actions.push('guardar PDF');
  if (r.state !== 'ENVIADO') {
    actions.push(r.xlsx ? 'reutilizar Excel' : 'generar Excel', 'enviar correo');
  }
  return actions;
}

function closeView_(ctx, plan) {
  const reports = plan.reports.map(item => {
    const r = item.record;
    return {
      key: r.key, name: r.name, state: r.state, pdf: r.pdf?.id || '', xlsx: r.xlsx?.id || '',
      recipients: [r.to, r.cc].filter(Boolean).join(', '), attempts: r.attempts, error: item.blocked || r.error || '',
      reconcile: !item.blocked && ['HISTÓRICO', 'INCIERTO'].includes(r.state),
      actions: pendingActions_(item, ctx.test)
    };
  });
  const token = reportHash_([ctx.date, ctx.test, reports, plan.reports.map(item => item.record.hash)]);
  return { date: ctx.date, count: plan.orders.length, reports, token,
    sent: reports.filter(r => r.state === 'ENVIADO').length,
    generated: reports.filter(r => r.pdf).length,
    pending: reports.filter(r => r.actions.length || r.error || r.state !== 'ENVIADO').length,
    uncertain: reports.filter(r => r.reconcile).length };
}

function saveArtifact_(folder, item, blob, ext) {
  const mimeType = ext === 'pdf' ? 'application/pdf' : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  const name = item.name + '.' + ext;
  const file = Drive.Files.create({
    name, mimeType, parents: [folder.getId()],
    appProperties: { lunchHash: item.record.hash, lunchVersion: REPORT_FORMAT }
  }, blob.setName(name).setContentType(mimeType), { fields: 'id,md5Checksum,size', supportsAllDrives: true });
  if (!file.id || !file.md5Checksum || !(Number(file.size) > 0)) throw new Error('No se verificó el respaldo de ' + name);
  return { id: file.id, md5: file.md5Checksum };
}

function prepareAttachments_(ctx, plan, item, totals) {
  const r = item.record;
  const needsPdf = !ctx.test && !r.pdf;
  const needsExcel = r.state !== 'ENVIADO' && !r.xlsx;
  if (!needsPdf && r.pdf) totals.reused++;
  if (!needsExcel && r.xlsx && r.state !== 'ENVIADO') totals.reused++;
  if (!needsPdf && !needsExcel && r.state === 'ENVIADO') return null;
  let excel = null;
  if (needsPdf || needsExcel) {
    let temp;
    try {
      const general = r.key === 'GENERAL';
      temp = runSpreadsheetTransientRetry_('reporte ' + r.key, () => general
        ? createAllDepartmentsReportFromTemplate_(ctx.date, plan.orders, plan.byDept, plan.summary)
        : createReportFromTemplate_(r.name, ctx.date, item.spec.orders));
      requireRunning_();
      if (needsPdf) {
        const pdf = runSpreadsheetTransientRetry_('PDF', () => exportSheetToPdfBlob_(temp, general ? temp.getSheets()[0] : null));
        r.pdf = saveArtifact_(plan.folder, item, pdf, 'pdf');
        totals.created++;
        writeCloseEvents_(ctx, [r]);
      }
      if (needsExcel) {
        excel = runSpreadsheetTransientRetry_('Excel', () => exportSheetToExcelBlob_(temp));
        excel.setName(item.name + '.xlsx');
        if (!ctx.test) r.xlsx = saveArtifact_(plan.folder, item, excel, 'xlsx');
        totals.created++;
      }
    } finally { trashTempSpreadsheet_(temp); }
  }
  if (r.state === 'ENVIADO') return null;
  if (!excel) excel = DriveApp.getFileById(r.xlsx.id).getBlob().setName(item.name + '.xlsx');
  return excel;
}

function sendCloseMessage_(ctx, plan, item, excel) {
  const spec = item.spec;
  if (spec.key === 'GENERAL') {
    return sendDailyAdminSummary_(ctx.date, {
      orders: plan.orders, deptSummary: plan.summary, attachments: [excel], copyRecipients: spec.cc, testRun: ctx.test
    });
  }
  const html = getEmailTemplate_({
    title: 'Reporte ' + escapeHtml_(spec.name),
    subtitle: 'Pedidos para el ' + ctx.date.split('-').reverse().join('/'),
    body: '<p>Buenas tardes,</p><p>Hay <strong>' + spec.orders.length + '</strong> pedidos de <strong>' +
      escapeHtml_(spec.name) + '</strong>. El Excel adjunto contiene el detalle de los platos solicitados.</p>',
    footerNote: ctx.test ? 'Correo de prueba. No se generó un cierre real.' : 'Reporte automático del cierre de pedidos.'
  });
  return sendEmail_(spec.to, 'Almuerzo Pre-empacado | Reporte Almuerzo ' + spec.name + ' - ' + ctx.date,
    html, spec.cc, [excel]);
}

function executeDelivery_(ctx, plan, item, totals) {
  const r = item.record;
  r.error = '';
  r.attempts++;
  let submitting = false;
  try {
    const excel = prepareAttachments_(ctx, plan, item, totals);
    if (r.state !== 'ENVIADO') {
      requireRunning_();
      if (!excel) throw new Error('Falta el Excel.');
      if (MailApp.getRemainingDailyQuota() < uniqueEmailList_([r.to, r.cc]).length) {
        throw new Error('Cuota diaria de correo insuficiente.');
      }
      r.state = 'ENVIANDO';
      writeCloseEvents_(ctx, [r]); // Persistir ANTES de entrar en la ventana no transaccional.
      submitting = true;
      const accepted = sendCloseMessage_(ctx, plan, item, excel);
      submitting = false;
      if (accepted !== true) throw new Error('Correo detenido antes del envío.');
      r.state = 'ENVIADO';
      r.acceptedAt = Date.now();
      totals.sentNow++;
    }
  } catch (error) {
    if (r.state !== 'ENVIADO') r.state = submitting ? 'INCIERTO' : 'PENDIENTE';
    r.error = error.message.slice(0, 500);
  }
  // Si esta escritura falla, abortar. La siguiente lectura verá ENVIANDO y pedirá conciliación.
  writeCloseEvents_(ctx, [r]);
}

function summarizeClose_(ctx, plan, totals) {
  const view = closeView_(ctx, plan);
  const state = !view.count ? 'SIN PEDIDOS' : view.uncertain ? 'INCIERTO' :
    !view.pending ? 'COMPLETO' : view.sent || view.generated ? 'PARCIAL' : 'FALLIDO';
  const errors = view.reports.filter(r => r.error).map(r => r.name + ' · ' + r.error);
  return {
    ...totals, date: ctx.date, state, count: view.count, sent: view.sent, generated: view.generated,
    pending: view.pending, uncertain: view.uncertain, error: errors.join(' / ').slice(0, 700),
    source: ctx.source, actor: ctx.actor, at: Date.now()
  };
}

function finishClose_(ctx, summary) {
  writeCloseEvents_(ctx, [summary]);
  if (ctx.test) return;
  opsProps_().setProperty('OPS_LAST_CLOSE', JSON.stringify(summary));
  if (summary.pending) alertOperations_(ctx.date, summary.state, summary.error || 'Revisa los reportes pendientes.');
}

function runDailyCloseReportEmails_(date, opts) {
  date = normalizeEndpointDate_(date);
  if (!!opts.testRun !== isTestEmailMode_()) throw new Error('El modo de correo cambió.');
  if (!opts.testRun && wasPaused_(closeDue_(date).time, pauseWindows_())) {
    throw new Error('El cierre previsto estaba suspendido.');
  }
  if (opts.testRun) validateTestEmailConfig_();
  const result = withCloseClaim_(date, opts, ctx => {
    const totals = { created: 0, reused: 0, sentNow: 0 };
    let plan;
    try {
      plan = planClose_(ctx);
    } catch (error) {
      finishClose_(ctx, { date, state: 'FALLIDO', pending: 1, source: ctx.source, actor: ctx.actor, error: error.message.slice(0, 500) });
      throw error;
    }
    const before = closeView_(ctx, plan);
    if (opts.token && before.token !== opts.token) throw new Error('El cierre cambió. Consulta de nuevo antes de recuperar.');
    if (opts.token && !canRecover_(ctx, before)) throw new Error('No hay acciones recuperables para esta fecha.');
    const work = plan.reports.filter(item => pendingActions_(item, ctx.test).length);
    if (!work.length && ['COMPLETO', 'SIN PEDIDOS'].includes(ctx.last?.state) && !before.pending) {
      return { ...ctx.last, created: 0, reused: 0, sentNow: 0 };
    }
    const start = { state: 'EN CURSO', date, dataset: reportHash_(plan.reports.map(r => r.record.hash)) };
    writeCloseEvents_(ctx, [start, ...plan.reports.map(item => item.record)]);
    try {
      if (work.length && !ctx.test && !plan.folder) plan.folder = getDailyBackupFolder_(date);
      for (const item of work) {
        if (Date.now() - Number(ctx.until - CLOSE_LEASE_MS) > 4 * 60000) break;
        if (serviceState_().paused || activeClose_()?.id !== ctx.id) break;
        executeDelivery_(ctx, plan, item, totals);
      }
    } catch (error) {
      const failed = summarizeClose_(ctx, plan, totals);
      failed.error = error.message.slice(0, 500);
      failed.pending = Math.max(1, failed.pending);
      failed.state = failed.sent ? 'PARCIAL' : 'FALLIDO';
      finishClose_(ctx, failed);
      throw error;
    }
    const summary = summarizeClose_(ctx, plan, totals);
    finishClose_(ctx, summary);
    if (opts.includeMaintenance && !ctx.test && !ctx.started && !serviceState_().paused) checkMenuIntegrity_();
    return summary;
  });
  return { ...result, ok: !result.pending, msg: date + ' · ' + result.state +
    ' · Correos aceptados en este intento ' + (result.sentNow || 0) + '. ' + (result.error || '') };
}
