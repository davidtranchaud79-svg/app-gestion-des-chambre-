// Actualisation automatique du Sheet.
// À lancer une fois : setupAutoRefresh_

function setupAutoRefresh_() {
  installAutoRefreshTrigger_();
  autoRefreshSheet_();
  return 'Actualisation automatique installée : toutes les vues sont remises à jour toutes les 5 minutes.';
}

function installAutoRefreshTrigger_() {
  ScriptApp.getProjectTriggers().forEach((trigger) => {
    if (trigger.getHandlerFunction() === 'autoRefreshSheet') {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  ScriptApp.newTrigger('autoRefreshSheet')
    .timeBased()
    .everyMinutes(5)
    .create();

  return 'Déclencheur installé : autoRefreshSheet toutes les 5 minutes.';
}

function removeAutoRefreshTrigger_() {
  let removed = 0;
  ScriptApp.getProjectTriggers().forEach((trigger) => {
    if (trigger.getHandlerFunction() === 'autoRefreshSheet') {
      ScriptApp.deleteTrigger(trigger);
      removed++;
    }
  });
  return removed + ' déclencheur(s) autoRefreshSheet supprimé(s).';
}

function autoRefreshSheet(e) {
  assertTrustedTimer_(e,'autoRefreshSheet');
  return autoRefreshSheet_();
}

function dailyMaintenance(e) {
  assertTrustedTimer_(e,'dailyMaintenance');
  return autoRefreshSheet_();
}

function autoRefreshSheet_() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    return 'Actualisation déjà en cours.';
  }

  try {
    const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);

    if (typeof planningSetTodayReference_ === 'function') {
      planningSetTodayReference_(ss);
    }

    if (typeof refreshRegistryOperationalFlags_ === 'function') {
      refreshRegistryOperationalFlags_(ss);
    }

    if (typeof repairRoomStatusFormulas_ === 'function') {
      repairRoomStatusFormulas_(ss);
    }

    if (typeof refreshVisualPlanning_ === 'function') {
      refreshVisualPlanning_(ss);
    }

    SpreadsheetApp.flush();
    return 'Sheet actualisé à la date du jour : ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss');
  } catch (err) {
    if (typeof logAdminNotification_ === 'function') {
      logAdminNotification_('AUTO_REFRESH', 'warning', '', err && err.message ? err.message : String(err));
    }
    throw err;
  } finally {
    lock.releaseLock();
  }
}
