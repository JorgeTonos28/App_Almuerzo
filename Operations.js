// Acceso, pausa y automatizaciones de la cuenta institucional.
function opsProps_() {
  return PropertiesService.getScriptProperties();
}

function withOpsLock_(action) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(12000)) throw new Error('Operación en curso. Intenta de nuevo en unos segundos.');
  try { return action(); }
  finally { lock.releaseLock(); }
}

function isGeneralAdmin_(user) {
  return !!user && user.estado === 'ACTIVO' && user.rol === 'ADMIN_GEN';
}

function requireGeneralAdmin_() {
  const admin = getUserInfo_();
  if (!isGeneralAdmin_(admin) || !admin.email) throw new Error('Se requiere un administrador general activo.');
  return admin;
}

function serviceState_() {
  const saved = opsProps_().getProperty('LUNCH_SERVICE');
  if (!saved) return {
    paused: false, revision: 0,
    title: 'Servicio de almuerzo en pausa',
    subtitle: 'Por el momento no ofrecemos almuerzo preempacado.',
    text: 'Podrás hacer tu selección cuando se reanude el servicio. Gracias por tu comprensión.'
  };
  const state = JSON.parse(saved);
  if (typeof state.paused !== 'boolean') throw new Error('Revisa la configuración del servicio.');
  return state;
}

function requireRunning_() {
  if (serviceState_().paused) throw new Error('El servicio de almuerzo está en pausa.');
}

function apiSaveServiceState(input) {
  const actor = requireGeneralAdmin_().email;
  if (!input || typeof input.paused !== 'boolean') throw new Error('Estado de servicio inválido.');
  const state = { paused: input.paused };
  for (const [key, max] of [['title', 100], ['subtitle', 180], ['text', 1200]]) {
    if (typeof input[key] !== 'string' || input[key].length > max) throw new Error('Revisa la longitud del aviso.');
    state[key] = input[key].trim();
  }
  if (!state.title) throw new Error('Escribe un título para la pausa.');
  return withOpsLock_(() => {
    const current = serviceState_();
    if (current.revision !== input.revision) throw new Error('El servicio cambió. Actualiza la página antes de guardar.');
    state.revision = current.revision + 1;
    const props = opsProps_();
    const windows = pauseWindows_();
    if (state.paused !== current.paused) {
      if (state.paused) windows.push([Date.now(), null]);
      else if (windows.length) windows[windows.length - 1][1] = Date.now();
    }
    props.setProperties({
      LUNCH_SERVICE: JSON.stringify(state),
      OPS_PAUSES: JSON.stringify(windows.slice(-160)),
      OPS_SERVICE_CHANGE: JSON.stringify({ actor, at: Date.now(), paused: state.paused })
    });
    return state;
  });
}

function pauseWindows_() {
  return JSON.parse(opsProps_().getProperty('OPS_PAUSES') || '[]');
}

function wasPaused_(time, windows) {
  return windows.some(([start, end]) => start <= time && (!end || time < end));
}

function requireAutomationOwner_(event) {
  const owner = String(opsProps_().getProperty('AUTOMATION_OWNER_EMAIL') || '').trim().toLowerCase();
  const effective = String(Session.getEffectiveUser().getEmail() || '').trim().toLowerCase();
  if (!isValidEmailAddress_(owner) || owner !== effective) throw new Error('Cuenta de automatización ausente o no autorizada.');
  // En la web app la identidad efectiva puede ser la del despliegue.
  if (!event && String(Session.getActiveUser().getEmail() || '').toLowerCase() !== owner) {
    throw new Error('Solo la cuenta institucional puede ejecutar esta función manualmente.');
  }
  return owner;
}

function inventory_() {
  return JSON.parse(opsProps_().getProperty('OPS_TRIGGERS') || '{}');
}

function authorizeJob_(name, event) {
  const actor = requireAutomationOwner_(event);
  if (!event) return { source: 'manual', actor };
  const registry = inventory_();
  const slot = (registry.slots || []).find(s => s.handler === name && s.id === String(event.triggerUid));
  if (!event.triggerUid || registry.owner !== actor || !slot) throw new Error('Activador ajeno o sustituido.');
  if (slot.day && slot.day !== new Date().getDay()) throw new Error('Activador fuera de día.');
  return { source: 'automático', actor, id: slot.id };
}

function validateSchedule_(config) {
  for (const key of ['HORA_RECORDATORIO', 'HORA_ENVIO', 'HORA_ENVIO_VIERNES']) {
    const v = config[key];
    if (v === undefined || (key === 'HORA_ENVIO_VIERNES' && !v)) continue;
    if (v instanceof Date && !isNaN(v.getTime())) continue;
    if (!/^([01]?\d|2[0-3]):[0-5]\d$/.test(String(v))) throw new Error('Hora inválida en ' + key + '.');
  }
}

function queueSchedule_(actor) {
  withOpsLock_(() => opsProps_().setProperty('OPS_PENDING', JSON.stringify({ at: Date.now(), actor })));
}

function onSpreadsheetEdit(e) {
  if (!e || !e.range || e.range.getSheet().getName() !== 'Config') return;
  authorizeJob_('onSpreadsheetEdit', e);
  if (e.range.getColumn() > 2) return;
  const keys = e.range.getSheet().getRange(e.range.getRow(), 1, e.range.getNumRows(), 1).getValues();
  if (keys.some(([key]) => /^HORA_(RECORDATORIO|ENVIO(_VIERNES)?)$/.test(key))) {
    queueSchedule_(e.user && e.user.getEmail() || 'edición en Config');
  }
}

function desiredTriggers_() {
  const config = getConfigValue_('ALL');
  validateSchedule_(config);
  const regular = getReportSendTimeForDay_(1);
  const friday = getReportSendTimeForDay_(5);
  const slots = [
    { handler: 'scheduledOperationsMonitor' },
    { handler: 'onSpreadsheetEdit' },
    { handler: 'scheduledSendReminders', time: parseTime_(config.HORA_RECORDATORIO, 13, 0) }
  ];
  if (regular.h === friday.h && regular.m === friday.m) {
    slots.push({ handler: 'scheduledDailyClose', time: regular });
  } else {
    for (let day = 1; day <= 5; day++) {
      slots.push({ handler: 'scheduledDailyClose', day, time: day === 5 ? friday : regular });
    }
  }
  return slots;
}

function createOpsTrigger_(slot) {
  const builder = ScriptApp.newTrigger(slot.handler);
  if (slot.handler === 'onSpreadsheetEdit') return builder.forSpreadsheet(SpreadsheetApp.getActive()).onEdit().create();
  const clock = builder.timeBased();
  if (!slot.time) return clock.everyMinutes(15).create();
  const days = ['', 'MONDAY', 'TUESDAY', 'WEDNESDAY', 'THURSDAY', 'FRIDAY'];
  if (slot.day) clock.onWeekDay(ScriptApp.WeekDay[days[slot.day]]);
  else clock.everyDays(1);
  return clock.atHour(slot.time.h).nearMinute(slot.time.m).create();
}

function installTriggers(e) {
  if (e) throw new Error('Ejecuta installTriggers manualmente.');
  requireAutomationOwner_();
  return reconcileAutomation_(false);
}

function reconcileAutomation_(automatic) {
  const owner = requireAutomationOwner_(automatic);
  return withOpsLock_(() => {
    const props = opsProps_();
    ensureCloseLog_();
    _configCache = null;
    const desired = desiredTriggers_();
    const registry = inventory_();
    const visible = ScriptApp.getProjectTriggers();
    const matches = (slot, list) => list.some(t =>
      t.getHandlerFunction() === slot.handler && String(t.getUniqueId()) === slot.id);
    const created = [];
    let slots;
    try {
      slots = desired.map(spec => {
        const key = JSON.stringify(spec);
        const old = (registry.slots || []).find(s => s.key === key && registry.owner === owner && matches(s, visible));
        if (old) return old;
        const trigger = createOpsTrigger_(spec);
        created.push(trigger);
        return { key, handler: spec.handler, id: String(trigger.getUniqueId()), day: spec.day || 0 };
      });
      const verified = created.length ? ScriptApp.getProjectTriggers() : visible;
      if (slots.some(slot => !matches(slot, verified))) throw new Error('No se pudo verificar la instalación.');
    } catch (error) {
      created.forEach(t => ScriptApp.deleteTrigger(t));
      throw error;
    }
    // Publicar el único inventario válido antes de retirar los obsoletos visibles.
    const change = props.getProperty('OPS_PENDING');
    const next = { owner, slots, verifiedAt: Date.now(), appliedAt: change || created.length ? Date.now() : registry.appliedAt,
      request: change ? JSON.parse(change) : registry.request };
    props.setProperty('OPS_TRIGGERS', JSON.stringify(next));
    if (!props.getProperty('OPS_START')) props.setProperty('OPS_START', String(Date.now()));
    props.deleteProperty('OPS_PENDING');
    const handlers = new Set(desired.map(s => s.handler));
    visible.filter(t => handlers.has(t.getHandlerFunction()) && !slots.some(s => s.id === String(t.getUniqueId())))
      .forEach(t => ScriptApp.deleteTrigger(t));
    return slots.length;
  });
}

function scheduledSendReminders(e) {
  authorizeJob_('scheduledSendReminders', e);
  if (serviceState_().paused) return;
  if (isTestEmailMode_()) validateTestEmailConfig_();
  return sendRemindersForToday_();
}

// Una sola campaña por fecha y modo. Nunca repetir en bloque una campaña interrumpida.
function claimReminderBatch_(date) {
  return withOpsLock_(() => {
    const key = isTestEmailMode_() ? 'OPS_REMINDER_TEST' : 'OPS_REMINDER';
    const props = opsProps_();
    const previous = JSON.parse(props.getProperty(key) || '{}');
    if (previous.date && previous.date >= date) return null;
    const batch = { key, date, started: Date.now(), state: 'EN CURSO' };
    props.setProperty(key, JSON.stringify(batch));
    return batch;
  });
}

function finishReminderBatch_(batch, sent, errors) {
  Object.assign(batch, { sent, ended: Date.now(), state: errors.length ? 'PARCIAL' : 'FINALIZADO',
    failures: errors.length, error: (errors[0] || '').slice(0, 300) });
  opsProps_().setProperty(batch.key, JSON.stringify(batch));
  if (errors.length) throw new Error('Fallaron ' + errors.length + ' recordatorios. Revisa el registro de ejecución.');
}

function scheduledDailyClose(e) {
  const job = authorizeJob_('scheduledDailyClose', e);
  if (serviceState_().paused || !isTodayBusinessDay_()) return;
  const testRun = isTestEmailMode_();
  if (testRun) validateTestEmailConfig_();
  const date = getDailyCloseTargetDate_();
  if (!date) throw new Error('Falta la fecha de consumo.');
  if (!testRun && wasPaused_(closeDue_(date).time, pauseWindows_())) return;
  if (!testRun && isDateOpenForOrdering_(date)) throw new Error('Todavía se admiten pedidos para esa fecha.');
  return runDailyCloseReportEmails_(date, { ...job, testRun, includeMaintenance: !testRun });
}

function businessCalendar_(since) {
  const state = getHolidayState_(since);
  if (!state.calendarAvailable) throw new Error('No se pudo verificar el calendario laboral de Google.');
  return new Set(state.effectiveHolidays);
}

function offsetDay_(date, delta) {
  const d = new Date(date + 'T12:00:00');
  d.setDate(d.getDate() + delta);
  return formatDate_(d);
}

function closeDue_(date, calendar) {
  const holidays = calendar || businessCalendar_(offsetDay_(date, -45));
  const consumption = new Date(date + 'T12:00:00');
  const d = getPreviousBusinessDay_(consumption, holidays);
  const schedule = getReportSendTimeForDay_(d.getDay());
  d.setHours(schedule.h, schedule.m, 0, 0);
  return { date, day: formatDate_(d), time: d.getTime(),
    business: ![0, 6].includes(consumption.getDay()) && !holidays.has(date) };
}

function recentClosings_() {
  const today = getTodayYmd_();
  const holidays = businessCalendar_(offsetDay_(today, -45));
  const windows = pauseWindows_();
  const start = Number(opsProps_().getProperty('OPS_START'));
  const recent = [];
  let next = today;
  for (let i = 0; i < 45; i++) {
    next = offsetDay_(next, 1);
    if (![0, 6].includes(new Date(next + 'T12:00:00').getDay()) && !holidays.has(next)) break;
  }
  for (let n = 0; n < 10; n++) {
    const due = closeDue_(next, holidays);
    if (due.day < offsetDay_(today, -7)) break;
    due.paused = wasPaused_(due.time, windows);
    due.expected = !!start && due.business && due.time >= start && !due.paused;
    recent.push(due);
    next = due.day;
  }
  return recent;
}

function alertOperations_(date, state, detail) {
  if (serviceState_().paused || isTestEmailMode_()) return;
  const props = opsProps_();
  const key = date + '/' + state;
  const claimed = withOpsLock_(() => {
    const alerts = JSON.parse(props.getProperty('OPS_ALERTS') || '[]');
    if (alerts.includes(key)) return false;
    props.setProperty('OPS_ALERTS', JSON.stringify([...alerts.slice(-75), key]));
    return true;
  });
  if (!claimed) return;
  try {
    const to = joinEmailList_(getConfigValue_('ADMIN_EMAILS')) || props.getProperty('AUTOMATION_OWNER_EMAIL');
    const html = getEmailTemplate_({
      title: 'Revisión del cierre · ' + state,
      body: '<p>Fecha de consumo o control <strong>' + escapeHtml_(date) + '</strong></p><p>' +
        escapeHtml_(detail) + '</p><p>Consulta Configuración para revisar el historial antes de recuperar.</p>',
      cta: { text: 'Abrir la aplicación', url: getAppUrl_() }
    });
    if (!sendEmail_(to, 'Almuerzo | ' + state + ' · ' + date, html)) throw new Error('Alerta suspendida.');
    props.setProperty('OPS_LAST_ALERT', JSON.stringify({ key, at: Date.now(), sent: true }));
  } catch (error) {
    props.setProperty('OPS_LAST_ALERT', JSON.stringify({ key, at: Date.now(), sent: false, error: error.message.slice(0, 300) }));
    console.error('No se confirmó la alerta', key, error.message);
  }
}

function observedClose_(due, log) {
  if (activeClose_()?.date === due.date) return 'EN CURSO';
  if (log.last?.state === 'EN CURSO') {
    return Object.values(log.reports).some(r => ['ENVIANDO', 'INCIERTO'].includes(r.state)) ? 'INCIERTO' : 'INTERRUMPIDO';
  }
  if (log.last) return log.last.state;
  if (due.paused) return 'PAUSADO';
  if (!due.expected) return 'SIN HISTORIAL';
  if (Date.now() < due.time + 30 * 60000) return 'PROGRAMADO';
  return 'OMITIDO';
}

function scheduledOperationsMonitor(e) {
  authorizeJob_('scheduledOperationsMonitor', e);
  const props = opsProps_();
  try {
    reconcileAutomation_(true);
    if (!serviceState_().paused && !isTestEmailMode_()) {
      const reminder = JSON.parse(props.getProperty('OPS_REMINDER') || 'null');
      if (reminder && (reminder.state === 'PARCIAL' ||
          (reminder.state === 'EN CURSO' && Date.now() - reminder.started > 15 * 60000))) {
        alertOperations_(reminder.date, 'RECORDATORIOS INCOMPLETOS', reminder.error || 'La campaña de recordatorios se interrumpió.');
      }
      for (const due of recentClosings_()) {
        if (!due.expected || Date.now() < due.time + 30 * 60000) continue;
        const log = readCloseLog_(due.date, false);
        const state = observedClose_(due, log);
        if (!['COMPLETO', 'SIN PEDIDOS', 'EN CURSO'].includes(state)) {
          alertOperations_(due.date, state, log.last?.error || 'Cierre previsto el ' + due.day + '. Revisa los envíos.');
        }
      }
    }
    props.setProperty('OPS_MONITOR', JSON.stringify({ at: Date.now() }));
  } catch (error) {
    props.setProperty('OPS_MONITOR', JSON.stringify({ at: Date.now(), error: error.message.slice(0, 400) }));
    alertOperations_(getTodayYmd_(), 'ERROR DEL MONITOR', error.message);
    throw error;
  }
}

function opsStatus_() {
  const props = opsProps_();
  const monitor = JSON.parse(props.getProperty('OPS_MONITOR') || '{}');
  const inventory = inventory_();
  return {
    service: serviceState_(), installed: !!props.getProperty('OPS_START') && !!inventory.slots?.length,
    schedulePending: !!props.getProperty('OPS_PENDING'), appliedAt: inventory.appliedAt || 0,
    monitor, stale: !monitor.at || Date.now() - monitor.at > 45 * 60000,
    last: JSON.parse(props.getProperty('OPS_LAST_CLOSE') || 'null'),
    alert: JSON.parse(props.getProperty('OPS_LAST_ALERT') || 'null'),
    reminders: JSON.parse(props.getProperty('OPS_REMINDER') || 'null'),
    test: isTestEmailMode_()
  };
}

function canRecover_(ctx, view) {
  const due = ctx.due || closeDue_(ctx.date);
  return !ctx.test && !isTestEmailMode_() && !serviceState_().paused && due.business &&
    due.time <= Date.now() && !wasPaused_(due.time, pauseWindows_()) &&
    !isDateOpenForOrdering_(ctx.date) &&
    (view.reports.some(r => r.actions.length) || (!view.count && ctx.last?.state !== 'SIN PEDIDOS'));
}

function apiGetCloseStatus(selected) {
  requireGeneralAdmin_();
  const status = opsStatus_();
  try {
    const recent = recentClosings_();
    const due = selected ? closeDue_(normalizeEndpointDate_(selected)) :
      recent.find(d => d.time <= Date.now() && d.expected) || recent[0];
    if (!due) throw new Error('No se pudo determinar la fecha de cierre.');
    due.paused = wasPaused_(due.time, pauseWindows_());
    due.expected = status.installed && due.business && !due.paused && due.time >= Number(opsProps_().getProperty('OPS_START'));
    status.next = recent[0];
    status.due = due;
    if (!due.business) throw new Error('La fecha de consumo no es laborable.');
    const ctx = Object.assign(readCloseLog_(due.date, false), { date: due.date, due, test: false });
    status.state = observedClose_(due, ctx);
    if (activeClose_()) throw new Error('Hay una operación en curso. Actualiza dentro de unos minutos.');
    const view = closeView_(ctx, planClose_(ctx));
    status.view = view;
    status.canRecover = canRecover_(ctx, view);
    status.canReconcile = !status.test && !status.service.paused && !due.paused && due.time <= Date.now();
  } catch (err) { status.error = err.message; }
  return status;
}

function apiRecoverClose(date, token) {
  const admin = requireGeneralAdmin_();
  requireRunning_();
  if (!token || typeof token !== 'string' || isTestEmailMode_()) throw new Error('Consulta primero el cierre real.');
  return runDailyCloseReportEmails_(normalizeEndpointDate_(date), {
    source: 'recuperación', actor: admin.email, token, testRun: false
  });
}

function apiReconcileDelivery(date, token, key, sent, evidence) {
  const admin = requireGeneralAdmin_();
  date = normalizeEndpointDate_(date);
  if (typeof sent !== 'boolean' || typeof evidence !== 'string' || evidence.trim().length < 8 || evidence.length > 400) {
    throw new Error('Describe cómo verificaste el envío y los archivos.');
  }
  if (isTestEmailMode_()) throw new Error('Desactiva el modo prueba para conciliar.');
  return withCloseClaim_(date, { source: 'conciliación', actor: admin.email }, ctx => {
    const due = closeDue_(date);
    if (!due.business || due.time > Date.now() || wasPaused_(due.time, pauseWindows_())) throw new Error('Cierre no disponible.');
    const plan = planClose_(ctx);
    const view = closeView_(ctx, plan);
    const item = plan.reports.find(r => r.record.key === key);
    if (view.token !== token || !item || !view.reports.some(r => r.key === key && r.reconcile)) {
      throw new Error('El reporte cambió o no requiere conciliación.');
    }
    const record = item.record;
    record.state = sent ? 'ENVIADO' : 'PENDIENTE';
    record.verification = { sent, evidence: evidence.trim(), actor: admin.email, at: Date.now() };
    record.error = '';
    writeCloseEvents_(ctx, [record]);
    const summary = summarizeClose_(ctx, plan, { created: 0, reused: 0, sentNow: 0 });
    finishClose_(ctx, summary);
    return { msg: 'Verificación guardada. No se envió ningún reporte.' };
  });
}
