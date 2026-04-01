function createTimeBasedTrigger(handler, config) {
  try {
    const triggers = ScriptApp.getProjectTriggers();
    for (const t of triggers) {
      if (t.getHandlerFunction() === handler) {
        ScriptApp.deleteTrigger(t);
      }
    }
    let tb = ScriptApp.newTrigger(handler).timeBased();
    if (config.weekDay) tb = tb.onWeekDay(config.weekDay);
    if (config.everyDays) tb = tb.everyDays(config.everyDays);
    if (typeof config.atHour === 'number') tb = tb.atHour(config.atHour);
    if (typeof config.nearMinute === 'number') tb = tb.nearMinute(config.nearMinute);
    const trig = tb.create();
    return { status: 'success', handler: handler, triggerId: trig.getUniqueId() };
  } catch (e) {
    return { status: 'error', message: e.message };
  }
}

function deleteTriggersByHandler(handler) {
  try {
    const triggers = ScriptApp.getProjectTriggers();
    let deleted = 0;
    for (const t of triggers) {
      if (t.getHandlerFunction() === handler) {
        ScriptApp.deleteTrigger(t);
        deleted++;
      }
    }
    return { status: 'success', handler: handler, deletedCount: deleted };
  } catch (e) {
    return { status: 'error', message: e.message };
  }
}

function getTriggersByHandler(handler) {
  try {
    const triggers = ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === handler);
    return {
      status: 'success',
      handler: handler,
      triggerCount: triggers.length,
      triggers: triggers.map(t => ({ id: t.getUniqueId(), type: t.getEventType() }))
    };
  } catch (e) {
    return { status: 'error', message: e.message };
  }
}

function setupColorUpdateSchedule() {
  return createTimeBasedTrigger('updateAllRowColors', { everyDays: 1, atHour: 23, nearMinute: 30 });
}

function setupBirthdayWeeklySchedule() {
  return createTimeBasedTrigger('generateBirthdayThisWeek', { weekDay: ScriptApp.WeekDay.MONDAY, atHour: 7 });
}

function setupBirthdayDaily2230Schedule() {
  return createTimeBasedTrigger('generateBirthdayThisWeek', { everyDays: 1, atHour: 22, nearMinute: 30 });
}

function setupPendingPackageSchedules() {
  const r1 = createTimeBasedTrigger('autoActivatePendingPackages', { everyDays: 1, atHour: 1 });
  const r2 = createTimeBasedTrigger('checkAndActivatePendingPackages', { everyDays: 1, atHour: 2 });
  if (r1.status === 'error') return { status: 'error', message: r1.message };
  if (r2.status === 'error') return { status: 'error', message: r2.message };
  return { status: 'success', created: [r1, r2] };
}

function setupAllDefaultSchedules() {
  const a = setupColorUpdateSchedule();
  const b = setupBirthdayWeeklySchedule();
  const c = setupPendingPackageSchedules();
  const hasError = [a, b, c].some(x => x.status === 'error');
  if (hasError) {
    const firstErr = [a, b, c].find(x => x.status === 'error');
    return { status: 'error', message: firstErr.message };
  }
  return { status: 'success', results: { color: a, birthday: b, pending: c } };
}
