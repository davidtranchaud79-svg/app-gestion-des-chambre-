const CONFIG = {
  spreadsheetId: '1mB_4WNuqw1sysQIa4LUPqktFOngqOTS61pj6v3PPtnE',
  sheets: {
    params: 'Parametres',
    rooms: 'Chambres',
    registry: 'Registre',
    requests: 'Reservations_Public',
    adminNotifications: 'Admin_Notifications',
    adminAnomalies: 'Anomalies_Reservation',
  },
  roomStartRow: 6,
  registryStartRow: 6,
  requestStartRow: 2,
  requestCols: 20,
  registryCols: 25,
};

const ACCESS_DEFAULTS = {
  mailboxCode: '',
  keyBoxCode: '',
  badgeNotice: 'La clef (badge électronique) de la porte d’entrée est dans la boîte aux lettres à l’entrée de la Cayenne. Placer le badge sur la porte, tirer fort puis pousser immédiatement la porte.',
  receiptMessage: 'Votre réservation est confirmée. Voici les informations utiles pour votre arrivée. En cas de changement ou de retard, merci de prévenir la réception le plus tôt possible.',
};

const RULES_VERSION = 'reglement-lit-passant-2026-08-27';

function doGet(e) {
  const params = (e && e.parameter) || {};
  const view = norm_(params.view || params.page || '');
  const isAdmin = view === 'admin';
  const template = HtmlService.createTemplateFromFile(isAdmin ? 'Admin' : 'Index');
  template.bootstrap = JSON.stringify({
    title: isAdmin ? 'Administration réservations' : 'Gestion chambre',
    today: toIso_(new Date()),
    view: isAdmin ? 'admin' : 'public',
  });

  return template.evaluate()
    .setTitle(isAdmin ? 'Administration réservations' : 'Gestion chambre')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function checkAvailability(payload) {
  try {
    const stay = normalizeStay_(payload || {});
    const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
    const rooms = getRooms_(ss);
    const registry = getRegistry_(ss);

    const availability = rooms.map((room) => {
      const closed = norm_(room.status) !== norm_('Ouverte');
      const conflicts = registry.filter((entry) => (
        norm_(entry.room) === norm_(room.room) &&
        entry.arrival < stay.departure &&
        entry.departure > stay.arrival
      ));

      return {
        ...room,
        available: !closed && conflicts.length === 0,
        reason: closed ? 'Chambre fermée' : conflicts.length ? 'Déjà occupée' : 'Libre',
      };
    });

    const publicRooms = availability
      .filter((room) => room.available)
      .map((room) => ({
        room: room.room,
        type: room.type,
        capacity: room.capacity,
        nightRate: room.nightRate,
        reason: room.reason,
      }));

    return {
      ok: true,
      arrival: formatFr_(stay.arrival),
      departure: formatFr_(stay.departure),
      nights: stay.nights,
      rooms: publicRooms,
      availableCount: publicRooms.length,
      totalCount: rooms.length,
    };
  } catch (err) {
    return { ok: false, error: err.message || String(err) };
  }
}

function createReservation(payload) {
  const lock = LockService.getScriptLock();

  if (!lock.tryLock(10000)) {
    return {
      ok: false,
      error: 'Une autre demande est en cours. Réessaie dans quelques secondes.',
    };
  }

  try {
    payload = payload || {};

    const stay = normalizeStay_(payload);
    const name = boundedText_(payload.occupant, 150, 'nom');
    const phone = boundedText_(payload.phone, 40, 'téléphone');
    const email = boundedText_(payload.email, 254, 'email').toLowerCase();
    const comment = boundedText_(payload.comment, 2000, 'commentaire');
    const requestedRoom = clean_(payload.requestedRoom);
    const genderPreference = clean_(payload.genderPreference);
    const rulesAccepted = payload.rulesAccepted === true || clean_(payload.rulesAccepted) === 'true';
    const rulesVersion = RULES_VERSION;
    if (stay.arrival < today_()) throw new Error('Une nouvelle demande ne peut pas commencer dans le passé.');
    if (phone && !/^[+()\d .-]{6,40}$/.test(phone)) throw new Error('Téléphone invalide.');

    if (!name) throw new Error('Le nom est obligatoire.');
    if (!phone && !email) throw new Error('Ajoute au moins un téléphone ou un email.');
    if (email && !isValidEmail_(email)) throw new Error('Adresse email invalide.');
    if (['Homme', 'Femme'].indexOf(genderPreference) === -1) {
      throw new Error('Choisis obligatoirement Homme ou Femme pour la chambre.');
    }
    if (!rulesAccepted) {
      throw new Error('Le règlement doit être lu et accepté avant d’envoyer la demande.');
    }

    const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
    assertRegistrySchema_(ss);
    const fingerprint = reservationFingerprint_(payload);
    const requestKey = boundedText_(payload.requestKey, 100, 'identifiant de demande');
    if (requestKey && !/^[a-zA-Z0-9_-]+$/.test(requestKey)) throw new Error('Identifiant de demande invalide.');
    const cacheKey = requestKey ? 'reservation:v2:' + digestText_(requestKey) : '';
    const cached = cacheKey && CacheService.getScriptCache().get(cacheKey);
    if (cached) {
      const saved = JSON.parse(cached);
      if (saved.fingerprint !== fingerprint) throw new Error('Nouvelle demande nécessaire : les informations ont changé.');
      return saved.result;
    }
    const previous = getAdminRequests_(ss).find(request =>
      !isCancelled_(request.status) && norm_(request.occupant) === norm_(name) &&
      request.email === email && clean_(request.phone) === phone &&
      sameDate_(request.arrivalDate, stay.arrival) && sameDate_(request.departureDate, stay.departure));
    if (previous) return {ok:true, duplicate:true, id:previous.id, room:previous.room, nights:previous.nights, amount:previous.amount, status:previous.status, message:'Cette demande est déjà enregistrée. Aucun nouvel envoi effectué.'};
    const availability = checkAvailability(payload);
    if (!availability.ok) return availability;

    const selected = selectAvailableRoom_(availability.rooms, requestedRoom);
    if (!selected) {
      return { ok: false, error: 'Aucune chambre disponible sur cette période.' };
    }

    const registrySheet = ss.getSheetByName(CONFIG.sheets.registry);
    const requestSheet = ss.getSheetByName(CONFIG.sheets.requests);
    if (!registrySheet) throw new Error('Onglet Registre introuvable.');
    if (!requestSheet) throw new Error('Onglet Reservations_Public introuvable.');

    if (hasRegistryDuplicate_(registrySheet, selected.room, name, stay.arrival, stay.departure)) {
      return { ok: false, error: 'Cette demande existe déjà dans le Registre.' };
    }

    const registryId = createRegistryId_();
    const createdAt = new Date();
    const nightRate = Number(selected.nightRate || 0);
    const amount = stay.nights * nightRate;
    const publicStatus = 'À valider';
    const genderLabel = genderPreference;
    const rulesAcceptedText = 'Règlement accepté le ' + formatDateTimeFr_(createdAt) + ' (' + rulesVersion + ')';
    const adminComment = [
      'Chambre homme / femme : ' + genderLabel,
      rulesAcceptedText,
      comment,
    ].filter(Boolean).join(' | ');

    const requestRow = [
      registryId,
      createdAt,
      publicStatus,
      requestedRoom || '',
      selected.room,
      name,
      phone,
      email,
      stay.arrival,
      stay.departure,
      stay.nights,
      nightRate,
      amount,
      '',
      'Micro-app',
      adminComment,
      'En attente réception',
      'Non',
      registryId,
      selected.reason || '',
    ];

    const requestTargetRow = firstEmptyRow_(requestSheet, CONFIG.requestStartRow, 1);
    requestSheet.getRange(requestTargetRow, 1, 1, CONFIG.requestCols).setValues([safeSheetRow_(requestRow)]);
    SpreadsheetApp.flush();

    const receipt = {
      id: registryId,
      status: publicStatus,
      occupant: name,
      phone,
      email,
      genderPreference: genderLabel,
      rulesAcceptedAt: formatDateTimeFr_(createdAt),
      rulesVersion,
      room: selected.room,
      arrival: formatFr_(stay.arrival),
      departure: formatFr_(stay.departure),
      nights: stay.nights,
      nightRate,
      amount,
      createdAt: formatDateTimeFr_(createdAt),
      paymentNotice: 'Montant prévisionnel, validation par la réception.',
    };

    const mailResult = email ? sendReservationReceiptEmail_(email, receipt) : { ok: false, skipped: true };
    const emailWarning = email && !mailResult.ok ? 'Le reçu n’a pas pu être envoyé par email. Conserve la référence affichée.' : '';

    try {
      notifyAdminNewReservation_(receipt, adminComment, emailWarning);
    } catch (notifyErr) {
      logAdminNotification_('ERREUR_NOTIFICATION', 'warning', registryId, notifyErr.message || String(notifyErr));
    }

    const result = {
      ok: true,
      id: registryId,
      room: selected.room,
      nights: stay.nights,
      amount,
      status: publicStatus,
      emailSent: Boolean(email && mailResult.ok),
      emailWarning,
      message: emailWarning
        ? 'Demande enregistrée. Reçu affiché, mais email non envoyé : ' + emailWarning
        : email
          ? 'Demande enregistrée. Reçu envoyé par email.'
          : 'Demande enregistrée. Reçu disponible ci-dessous.',
      receipt,
    };
    if (cacheKey) CacheService.getScriptCache().put(cacheKey, JSON.stringify({fingerprint, result}), 3600);
    return result;
  } catch (err) {
    return { ok: false, error: err.message || String(err) };
  } finally {
    lock.releaseLock();
  }
}

function testMailAuthorization_() {
  const quota = MailApp.getRemainingDailyQuota();
  return 'MailApp autorisé. Quota restant aujourd’hui : ' + quota;
}

function repairReservationSystem_() {
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(10000)) throw new Error('Maintenance déjà en cours.');
  try {
    const ss=SpreadsheetApp.openById(CONFIG.spreadsheetId);
    assertRegistrySchema_(ss);
    const sheet=ss.getSheetByName(CONFIG.sheets.registry),last=sheet.getLastRow();
    const before=JSON.stringify(sheet.getRange(6,1,last-5,19).getValues());
    refreshRegistryOperationalFlags_(ss);
    repairRoomStatusFormulas_(ss);
    planningConnectSummaryViews_(ss);
    refreshVisualPlanning_(ss);
    SpreadsheetApp.flush();
    if(before!==JSON.stringify(sheet.getRange(6,1,last-5,19).getValues())) throw new Error('Contrôle de conservation du registre échoué.');
    return auditReservationSystem_();
  } finally {lock.releaseLock();}
}

function sendReservationReceiptEmail_(recipientEmail, receipt) {
  try {
    if (!recipientEmail) return { ok: false, skipped: true, error: 'Aucun email renseigné.' };
    if (!isValidEmail_(recipientEmail)) return { ok: false, error: 'Adresse email invalide.' };

    const subject = 'Reçu de demande de réservation - ' + receipt.id;
    const htmlBody = receiptEmailHtml_(receipt);
    const body = plainReceiptText_(receipt);

    MailApp.sendEmail({
      to: recipientEmail,
      subject,
      body,
      htmlBody,
      name: 'Gestion chambre',
    });

    return { ok: true };
  } catch (err) {
    return { ok: false, error: err && err.message ? err.message : String(err) };
  }
}

function receiptEmailHtml_(receipt) {
  return [
    '<div style="font-family:Arial,sans-serif;color:#222;max-width:680px;margin:auto;border:1px solid #ddd;border-radius:8px;padding:18px">',
    '<h2 style="margin:0 0 8px;color:#5a0d0d">Reçu de demande de réservation</h2>',
    '<p>Votre demande a bien été enregistrée. La réservation reste soumise à validation par la réception.</p>',
    '<table style="width:100%;border-collapse:collapse;margin-top:14px">',
    receiptEmailRow_('Référence', receipt.id),
    receiptEmailRow_('Statut', receipt.status),
    receiptEmailRow_('Date de demande', receipt.createdAt),
    receiptEmailRow_('Demandeur', receipt.occupant),
    receiptEmailRow_('Téléphone', receipt.phone || '-'),
    receiptEmailRow_('Email', receipt.email || '-'),
    receiptEmailRow_('Chambre homme / femme', receipt.genderPreference || '-'),
    receiptEmailRow_('Règlement accepté', receipt.rulesAcceptedAt || 'Oui'),
    receiptEmailRow_('Chambre', receipt.room),
    receiptEmailRow_('Arrivée', receipt.arrival),
    receiptEmailRow_('Départ', receipt.departure),
    receiptEmailRow_('Nombre de nuits', receipt.nights),
    receiptEmailRow_('Tarif nuit', moneyText_(receipt.nightRate)),
    receiptEmailRow_('Montant prévisionnel', moneyText_(receipt.amount)),
    '</table>',
    preReservationMessageHtml_(),
    shouldShowAccessInstructions_(receipt.status) ? accessInstructionsHtml_() : '',
    '<p style="margin-top:16px;color:#667085">' + escapeHtml_(receipt.paymentNotice || 'Validation par la réception.') + '</p>',
    '</div>',
  ].join('');
}

function receiptEmailRow_(label, value) {
  return '<tr>' +
    '<td style="padding:8px;border-bottom:1px solid #eee;color:#667085">' + escapeHtml_(label) + '</td>' +
    '<td style="padding:8px;border-bottom:1px solid #eee;font-weight:bold;text-align:right">' + escapeHtml_(value) + '</td>' +
    '</tr>';
}

function plainReceiptText_(receipt) {
  return [
    'Reçu de demande de réservation',
    '',
    'Référence : ' + receipt.id,
    'Statut : ' + receipt.status,
    'Date de demande : ' + receipt.createdAt,
    'Demandeur : ' + receipt.occupant,
    'Téléphone : ' + (receipt.phone || '-'),
    'Email : ' + (receipt.email || '-'),
    'Chambre homme / femme : ' + (receipt.genderPreference || '-'),
    'Règlement accepté : ' + (receipt.rulesAcceptedAt || 'Oui'),
    'Chambre : ' + receipt.room,
    'Arrivée : ' + receipt.arrival,
    'Départ : ' + receipt.departure,
    'Nombre de nuits : ' + receipt.nights,
    'Tarif nuit : ' + moneyText_(receipt.nightRate),
    'Montant prévisionnel : ' + moneyText_(receipt.amount),
    '',
    preReservationMessageText_(),
    '',
    shouldShowAccessInstructions_(receipt.status) ? accessInstructionsText_() : '',
    '',
    receipt.paymentNotice || 'Validation par la réception.',
  ].filter(function(line) { return line !== null && line !== undefined; }).join('\n');
}

function receiptMessageHtml_() {
  const message = getAccessInfo_().receiptMessage;
  if (!message) return '';
  return [
    '<div style="margin-top:16px;padding:12px;border-radius:8px;background:#f8fafc;border:1px solid #e2e8f0;color:#334155">',
    '<h3 style="margin:0 0 8px;color:#334155">Confirmation</h3>',
    '<p style="margin:0">' + escapeHtml_(message) + '</p>',
    '</div>',
  ].join('');
}

function receiptMessageText_() {
  return getAccessInfo_().receiptMessage;
}

function preReservationMessageHtml_() {
  return [
    '<div style="margin-top:16px;padding:14px;border-radius:8px;background:#fff4cc;border:1px solid #d4af37;color:#5f4300">',
    '<h3 style="margin:0 0 8px;color:#7a5600">Pré-réservation</h3>',
    '<p style="margin:0">' + escapeHtml_(preReservationMessageText_()) + '</p>',
    '</div>',
  ].join('');
}

function preReservationMessageText_() {
  return 'Votre demande est enregistrée comme pré-réservation. Vous recevrez un mail de confirmation après validation par la réception, avec les instructions pour ouvrir la porte.';
}

function accessInstructionsHtml_() {
  const info = getAccessInfo_();
  const parts = [];

  if (info.mailboxCode) {
    parts.push('<p style="margin:6px 0"><strong>Code boîte aux lettres :</strong> ' + escapeHtml_(info.mailboxCode) + '</p>');
  }
  if (info.keyBoxCode) {
    parts.push('<p style="margin:6px 0"><strong>Code boîte à clé :</strong> ' + escapeHtml_(info.keyBoxCode) + '</p>');
  }
  if (info.badgeNotice) {
    parts.push('<p style="margin:8px 0 0">' + escapeHtml_(info.badgeNotice) + '</p>');
  }

  if (!parts.length) return '';

  return [
    '<div style="margin-top:16px;padding:12px;border-radius:8px;background:#fff7ed;border:1px solid #fed7aa;color:#7c2d12">',
    '<h3 style="margin:0 0 8px;color:#7c2d12">Informations d’arrivée</h3>',
    parts.join(''),
    '</div>',
  ].join('');
}

function accessInstructionsText_() {
  const info = getAccessInfo_();
  const lines = [];

  if (info.mailboxCode || info.keyBoxCode || info.badgeNotice) {
    lines.push('Informations d’arrivée');
  }
  if (info.mailboxCode) lines.push('Code boîte aux lettres : ' + info.mailboxCode);
  if (info.keyBoxCode) lines.push('Code boîte à clé : ' + info.keyBoxCode);
  if (info.badgeNotice) lines.push(info.badgeNotice);

  return lines.join('\n');
}

function shouldShowAccessInstructions_(status) {
  const normalized = norm_(status);
  return ['prevu', 'validee', 'en cours'].includes(normalized);
}

function getAccessInfo_() {
  const props = PropertiesService.getScriptProperties();
  return {
    mailboxCode: clean_(props.getProperty('MAILBOX_CODE')) || ACCESS_DEFAULTS.mailboxCode,
    keyBoxCode: clean_(props.getProperty('KEYBOX_CODE')) || ACCESS_DEFAULTS.keyBoxCode,
    badgeNotice: normalizeBadgeNotice_(clean_(props.getProperty('BADGE_NOTICE')) || ACCESS_DEFAULTS.badgeNotice),
    receiptMessage: clean_(props.getProperty('RECEIPT_MESSAGE')) || ACCESS_DEFAULTS.receiptMessage,
  };
}

function normalizeBadgeNotice_(notice) {
  const oldNotice = 'Le badge permet d’ouvrir la porte. Merci de le remettre aussitôt dans la boîte à clé pour les prochains.';
  if (!notice || notice === oldNotice) return ACCESS_DEFAULTS.badgeNotice;
  return notice;
}

function selectAvailableRoom_(rooms, requestedRoom) {
  if (!rooms || !rooms.length) return null;
  if (!requestedRoom) return rooms[0];
  return rooms.find((room) => room.room === requestedRoom) || null;
}

function buildRegistryRow_(data) {
  const today = today_();
  const active = !isCancelled_(data.status) && today >= data.arrival && today < data.departure;
  return safeSheetRow_([
    data.id, data.segment, data.room, data.occupant, data.organisme || '', data.phone || '',
    data.arrival, data.departure, data.unit, data.quantity, data.unitRate, data.amount, data.paid,
    Number(data.amount || 0) - Number(data.paid || 0), data.status, '', '', data.channel, data.notes || '',
    data.arrival, data.departure, active ? 'Oui' : 'Non',
    isCancelled_(data.status) ? '' : movementOfDay_(today, data.arrival, data.departure),
    exploitationStatus_(today, data.arrival, data.departure, data.status, '', ''), '',
  ]);
}

function refreshRegistryOperationalFlags_(ss) {
  assertRegistrySchema_(ss);
  const sheet = ss.getSheetByName(CONFIG.sheets.registry);
  const last = sheet.getLastRow();
  if (last < CONFIG.registryStartRow) return;
  const count = last - CONFIG.registryStartRow + 1;
  const data = sheet.getRange(CONFIG.registryStartRow, 1, count, CONFIG.registryCols).getValues();
  preserveLegacyCreationDates_(sheet, data);
  const today = today_(), roomItems = Object.create(null);
  const output = data.map((row,index) => {
    const room=clean_(row[2]), arrival=toDate_(row[6]), departure=toDate_(row[7]), status=clean_(row[14]);
    if (!room || !arrival || !departure) return ['', '', '', '', '', ''];
    const start=toDate_(row[15]) || arrival, end=toDate_(row[16]) || departure;
    const cancelled=isCancelled_(status);
    if (!cancelled) {
      const key=norm_(room);
      if (!roomItems[key]) roomItems[key]=[];
      roomItems[key].push({index,arrival:start,departure:end});
    }
    return [start,end,!cancelled && today>=start && today<end ? 'Oui':'Non',
      cancelled ? '' : movementOfDay_(today,start,end),
      exploitationStatus_(today,arrival,departure,status,row[15],row[16]),''];
  });
  Object.keys(roomItems).forEach(room => {
    const items=roomItems[room].sort((a,b)=>a.arrival-b.arrival);
    for(let i=0;i<items.length;i++) for(let j=i+1;j<items.length;j++) {
      if(items[j].arrival>=items[i].departure) break;
      if(items[j].departure>items[i].arrival) {output[items[i].index][5]='Chevauchement';output[items[j].index][5]='Chevauchement';}
    }
  });
  sheet.getRange(CONFIG.registryStartRow,20,count,6).setValues(output);
  sheet.getRange(CONFIG.registryStartRow,20,count,2).setNumberFormat('dd/MM/yyyy');
}

function repairRoomStatusFormulas_(ss) {
  const sheet = ss.getSheetByName(CONFIG.sheets.rooms);
  if (!sheet) return;

  const last = sheet.getLastRow();
  if (last < CONFIG.roomStartRow) return;

  for (let row = CONFIG.roomStartRow; row <= last; row++) {
    const roomCell = '$A' + row;
    const manualCell = '$H' + row;
    sheet.getRange(row, 9).setFormula(
      '=IF(' + roomCell + '="";"";IF(COUNTIFS(Registre!$C:$C;' + roomCell + ';Registre!$B:$B;"Résident";Registre!$G:$G;"<="&TODAY();Registre!$H:$H;">"&TODAY();Registre!$O:$O;"<>Annulé";Registre!$O:$O;"<>No-show";Registre!$O:$O;"<>Annulée";Registre!$O:$O;"<>Refusé";Registre!$O:$O;"<>Refusée")>0;"Résident";IF(COUNTIFS(Registre!$C:$C;' + roomCell + ';Registre!$B:$B;"Court séjour";Registre!$G:$G;"<="&TODAY();Registre!$H:$H;">"&TODAY();Registre!$O:$O;"<>Annulé";Registre!$O:$O;"<>No-show";Registre!$O:$O;"<>Annulée";Registre!$O:$O;"<>Refusé";Registre!$O:$O;"<>Refusée")>0;"Court séjour";"")))'
    );
    sheet.getRange(row, 10).setFormula(
      '=IF(' + roomCell + '="";"";IF(' + manualCell + '="Hors service";"Hors service";IF(AND(COUNTIFS(Registre!$C:$C;' + roomCell + ';Registre!$G:$G;TODAY();Registre!$O:$O;"<>Annulé";Registre!$O:$O;"<>No-show";Registre!$O:$O;"<>Annulée";Registre!$O:$O;"<>Refusé";Registre!$O:$O;"<>Refusée")>0;COUNTIFS(Registre!$C:$C;' + roomCell + ';Registre!$H:$H;TODAY();Registre!$O:$O;"<>Annulé";Registre!$O:$O;"<>No-show";Registre!$O:$O;"<>Annulée";Registre!$O:$O;"<>Refusé";Registre!$O:$O;"<>Refusée")>0);"Rotation du jour";IF(COUNTIFS(Registre!$C:$C;' + roomCell + ';Registre!$G:$G;TODAY();Registre!$O:$O;"<>Annulé";Registre!$O:$O;"<>No-show";Registre!$O:$O;"<>Annulée";Registre!$O:$O;"<>Refusé";Registre!$O:$O;"<>Refusée")>0;"Arrivée du jour";IF(COUNTIFS(Registre!$C:$C;' + roomCell + ';Registre!$H:$H;TODAY();Registre!$O:$O;"<>Annulé";Registre!$O:$O;"<>No-show";Registre!$O:$O;"<>Annulée";Registre!$O:$O;"<>Refusé";Registre!$O:$O;"<>Refusée")>0;"Départ du jour";IF(COUNTIFS(Registre!$C:$C;' + roomCell + ';Registre!$G:$G;"<="&TODAY();Registre!$H:$H;">"&TODAY();Registre!$O:$O;"<>Annulé";Registre!$O:$O;"<>No-show";Registre!$O:$O;"<>Annulée";Registre!$O:$O;"<>Refusé";Registre!$O:$O;"<>Refusée")>0;"Occupée";"Libre"))))))'
    );
    sheet.getRange(row, 11).setFormula(
      '=IF(' + roomCell + '="";"";IF(J' + row + '="Libre";"Attribuer";IF(J' + row + '="Arrivée du jour";"Préparer accueil";IF(J' + row + '="Départ du jour";"Contrôler départ";IF(J' + row + '="Rotation du jour";"Nettoyage + accueil";IF(J' + row + '="Hors service";"Maintenance";"Suivi"))))))'
    );
  }
}

function hasRegistryDuplicate_(sheet, room, occupant, arrival, departure) {
  const last = sheet.getLastRow();
  if (last < CONFIG.registryStartRow) return false;

  const data = sheet.getRange(CONFIG.registryStartRow, 1, last - CONFIG.registryStartRow + 1, CONFIG.registryCols).getValues();
  const key = [norm_(room), norm_(occupant), arrival.getTime(), departure.getTime()].join('|');

  return data.some((row) => {
    const rowArrival = toDate_(row[6]);
    const rowDeparture = toDate_(row[7]);
    if (!rowArrival || !rowDeparture || isCancelled_(row[14])) return false;
    const rowKey = [norm_(row[2]), norm_(row[3]), rowArrival.getTime(), rowDeparture.getTime()].join('|');
    return rowKey === key;
  });
}

function getRooms_(ss) {
  const sheet = ss.getSheetByName(CONFIG.sheets.rooms);
  if (!sheet) throw new Error('Onglet Chambres introuvable.');

  const last = sheet.getLastRow();
  if (last < CONFIG.roomStartRow) return [];

  return sheet.getRange(CONFIG.roomStartRow, 1, last - CONFIG.roomStartRow + 1, 8)
    .getValues()
    .map((row) => ({
      room: clean_(row[0]),
      floor: clean_(row[1]),
      type: clean_(row[2]),
      capacity: Number(row[3] || 1),
      mode: clean_(row[4]),
      nightRate: Number(row[5] || 0),
      monthRate: Number(row[6] || 0),
      status: clean_(row[7]) || 'Ouverte',
    }))
    .filter((room) => room.room);
}

function getRegistry_(ss) {
  const sheet = ss.getSheetByName(CONFIG.sheets.registry);
  if (!sheet) throw new Error('Onglet Registre introuvable.');

  const last = sheet.getLastRow();
  if (last < CONFIG.registryStartRow) return [];

  return sheet.getRange(CONFIG.registryStartRow, 1, last - CONFIG.registryStartRow + 1, CONFIG.registryCols)
    .getValues()
    .map((row) => ({
      room: clean_(row[2]),
      arrival: toDate_(row[15]) || toDate_(row[6]),
      departure: toDate_(row[16]) || toDate_(row[7]),
      status: clean_(row[14]),
    }))
    .filter((entry) => entry.room && entry.arrival && entry.departure && !isCancelled_(entry.status));
}

function normalizeStay_(payload) {
  const arrival = parseDate_(payload.arrival, 'arrivée');
  const departure = parseDate_(payload.departure, 'départ');

  if (departure <= arrival) {
    throw new Error('La date de départ doit être après la date d’arrivée.');
  }

  const nights = Math.round((departure - arrival) / 86400000);
  if (nights > 90) {
    throw new Error('Séjour trop long. Passe par la réception.');
  }

  return { arrival, departure, nights };
}

function parseDate_(value,label) {
  if (value instanceof Date && !isNaN(value.getTime())) return new Date(value.getFullYear(),value.getMonth(),value.getDate());
  const text=clean_(value), iso=text.match(/^(\d{4})-(\d{2})-(\d{2})$/), fr=text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (!iso && !fr) throw new Error('Date '+label+' invalide.');
  const y=Number(iso?iso[1]:fr[3]),m=Number(iso?iso[2]:fr[2]),d=Number(iso?iso[3]:fr[1]);
  const date=new Date(y,m-1,d);
  if(y<1900 || y>2199 || date.getFullYear()!==y || date.getMonth()!==m-1 || date.getDate()!==d) throw new Error('Date '+label+' invalide.');
  return date;
}

function toDate_(value) {
  if (!value) return null;

  if (value instanceof Date && !isNaN(value.getTime())) {
    return new Date(value.getFullYear(), value.getMonth(), value.getDate());
  }

  if (typeof value === 'number') {
    const base = new Date(Date.UTC(1899, 11, 30));
    const date = new Date(base.getTime() + value * 86400000);
    return new Date(date.getUTCFullYear(), date.getUTCMonth(), date.getUTCDate());
  }

  try {
    return parseDate_(value, 'registre');
  } catch (e) {
    return null;
  }
}

function firstEmptyRow_(sheet,startRow,col) {
  // An absent ID is not proof that the rest of a row is empty.
  const last=sheet.getLastRow(), width=Math.max(col,sheet.getLastColumn());
  if(last>=startRow) {
    const values=sheet.getRange(startRow,1,last-startRow+1,width).getValues();
    const formulas=sheet.getRange(startRow,1,last-startRow+1,width).getFormulas();
    for(let i=0;i<values.length;i++) if(values[i].every(v=>v==='' || v===null) && formulas[i].every(v=>!v)) return startRow+i;
  }
  const next=Math.max(startRow,last+1);
  if(next>sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(),Math.max(50,next-sheet.getMaxRows()));
  return next;
}

function createRegistryId_() {
  return 'FJT-'+Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyyMMdd-HHmmss')+'-'+Utilities.getUuid().slice(0,8);
}

function exploitationStatus_(today, arrival, departure, status, checkIn, checkOut) {
  const normalized = norm_(status);
  if (normalized === 'prevu' && arrival < today && !checkIn) return 'Arrivée dépassée';
  if (normalized === 'en cours' && departure < today && !checkOut) return 'Départ dépassé';
  if (normalized === 'parti' && !checkOut) return 'Sortie à régulariser';
  if (normalized === 'en cours') return 'Occupé';
  if (normalized === 'prevu') return 'À venir';
  return status || '';
}

function movementOfDay_(today, arrival, departure) {
  const isArrival = sameDate_(today, arrival);
  const isDeparture = sameDate_(today, departure);
  if (isArrival && isDeparture) return 'Rotation du jour';
  if (isArrival) return 'Arrivée du jour';
  if (isDeparture) return 'Départ du jour';
  return '';
}

function financialStatus_(paid, amount) {
  const paidNumber = Number(paid || 0);
  const amountNumber = Number(amount || 0);
  if (amountNumber <= 0) return '';
  if (paidNumber >= amountNumber) return 'Soldé';
  if (paidNumber > 0) return 'Partiel';
  return 'Impayé';
}

function isValidEmail_(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(clean_(email));
}

function moneyText_(value) {
  return Utilities.formatString('%.2f €', Number(value || 0)).replace('.', ',');
}

function escapeHtml_(value) {
  return clean_(value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#039;');
}

function isCancelled_(status) {
  return ['annule', 'annulee', 'no-show', 'refuse', 'refusee', 'annulé', 'annulée'].includes(norm_(status));
}

function sameDate_(a, b) {
  return a && b && a.getFullYear() === b.getFullYear() && a.getMonth() === b.getMonth() && a.getDate() === b.getDate();
}

function today_() {
  const now = new Date();
  return new Date(now.getFullYear(), now.getMonth(), now.getDate());
}

function clean_(value) {
  return value === null || value === undefined ? '' : String(value).trim();
}

function norm_(value) {
  return clean_(value)
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '');
}

function formatFr_(date) {
  return Utilities.formatDate(date, Session.getScriptTimeZone(), 'dd/MM/yyyy');
}

function formatDateTimeFr_(date) {
  return Utilities.formatDate(date, Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm');
}

function toIso_(date) {
  return Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function healthCheck_() {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  return {
    spreadsheet: ss.getName(),
    rooms: getRooms_(ss).length,
    registryEntries: getRegistry_(ss).length,
    requestsSheet: Boolean(ss.getSheetByName(CONFIG.sheets.requests)),
  };
}

// Small, private helpers shared by the existing modules.
function boundedText_(value,max,label) {
  const text=clean_(value);
  if(text.length>max || /[\u0000-\u0008\u000b\u000c\u000e-\u001f]/.test(text)) throw new Error('Champ '+label+' invalide ou trop long.');
  return text;
}
function safeSheetRow_(row) {return row.map(value=>typeof value==='string' && /^\s*[=+@-]/.test(value) ? "'"+value : value);}
function finiteAmount_(value,label) {
  const n=Number(value);
  if(!Number.isFinite(n) || n<0 || n>10000000) throw new Error(label+' invalide.');
  return Math.round(n*100)/100;
}
function digestText_(value) {return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,String(value)));}
function reservationFingerprint_(p) {return digestText_(JSON.stringify([p.arrival,p.departure,clean_(p.occupant),clean_(p.phone),norm_(p.email),clean_(p.comment),p.genderPreference,clean_(p.requestedRoom)]));}
function assertRegistrySchema_(ss) {
  const sheet=ss.getSheetByName(CONFIG.sheets.registry);
  if(!sheet) throw new Error('Onglet Registre introuvable.');
  const h=sheet.getRange(5,1,1,25).getValues()[0].map(norm_);
  if(h[0]!=='id' || h[2]!=='chambre' || h[19]!=='debut occupation' || h[20]!=='fin occupation' || h[21]!=='actif aujourd’hui' && h[21]!=="actif aujourd'hui" || h[24]!=='chevauchement') throw new Error('Les colonnes du Registre ont changé. Intervention de la réception nécessaire.');
}
function preserveLegacyCreationDates_(sheet,rows) {
  if(!rows.some(row=>row[24] instanceof Date)) return;
  const title='Horodatage récupéré (ancien code)';
  const headers=sheet.getRange(5,1,1,sheet.getLastColumn()).getValues()[0];
  let col=headers.indexOf(title)+1;
  if(!col) {col=sheet.getLastColumn()+1;if(col>sheet.getMaxColumns())sheet.insertColumnsAfter(sheet.getMaxColumns(),1);sheet.getRange(5,col).setValue(title);}
  const previous=sheet.getRange(6,col,rows.length,1).getValues();
  rows.forEach((row,i)=>{if(row[24] instanceof Date && !previous[i][0])previous[i][0]=row[24];});
  sheet.getRange(6,col,rows.length,1).setValues(previous).setNumberFormat('dd/MM/yyyy HH:mm');
}
function assertTrustedTimer_(event,handler) {
  if(!event || event.authMode!==ScriptApp.AuthMode.FULL || !event.triggerUid || !ScriptApp.getProjectTriggers().some(t=>String(t.getUniqueId())===String(event.triggerUid) && t.getHandlerFunction()===handler)) throw new Error('Action réservée au déclencheur installé.');
}
function auditReservationSystem_() {
  const ss=SpreadsheetApp.openById(CONFIG.spreadsheetId);assertRegistrySchema_(ss);
  const props=PropertiesService.getScriptProperties(),registry=getAdminRegistryRows_(ss),requests=getAdminRequests_(ss);
  const result={ok:true,spreadsheet:ss.getName(),rooms:getRooms_(ss).length,registryEntries:registry.length,requests:requests.length,
    pending:requests.filter(adminIsPendingRequest_).length,validatedMissing:requests.filter(r=>adminIsValidatedRequest_(r)&&!registry.some(e=>norm_(e.id)===norm_(r.registryId))).length,
    adminPinConfigured:Boolean(props.getProperty('ADMIN_PIN')),adminEmailConfigured:Boolean(getAdminEmail_()),oneSignalConfigured:mobileGetOneSignalSettings_().ok,
    registryBusinessDataPreserved:true,version:'repair-2026-12-03'};
  console.log(JSON.stringify(result));return result;
}
