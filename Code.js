// ============================================================
// Grains de Sable & Porcelaine — Mini CRM + Google Agenda
// ============================================================

// ⚙️ CONFIGURATION
const CONFIG = {
  SPREADSHEET_ID: '1Jy54w5Aie_DAPjmZBPwM0g5xWnbBeJ2iF96gJFreT4w',
  SHEET_CONTACTS: 'Contacts',
  SHEET_INTERACTIONS: 'Interactions'
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('CRM — Grains de Sable & Porcelaine')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// =============================================
// CONTACTS
// =============================================

function getOrCreateContactsSheet() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  let sheet = ss.getSheetByName(CONFIG.SHEET_CONTACTS);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.SHEET_CONTACTS);
    sheet.appendRow([
      'ID', 'Date création', 'Nom', 'Prénom', 'Téléphone', 'Email',
      'Adresse', 'Code postal', 'Ville', 'Type événement',
      'Date événement', 'Source', 'Statut', 'Notes', 'ID Agenda', 'Raison sociale', 'Pays', 'Adresse événement'
    ]);
    sheet.getRange(1, 1, 1, 18).setFontWeight('bold');
  } else {
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    let nextCol = sheet.getLastColumn() + 1;
    if (headers.indexOf('ID Agenda') === -1) {
      sheet.getRange(1, nextCol).setValue('ID Agenda').setFontWeight('bold');
      nextCol++;
    }
    if (headers.indexOf('Raison sociale') === -1) {
      sheet.getRange(1, nextCol).setValue('Raison sociale').setFontWeight('bold');
      nextCol++;
    }
    if (headers.indexOf('Pays') === -1) {
      sheet.getRange(1, nextCol).setValue('Pays').setFontWeight('bold');
      nextCol++;
    }
    if (headers.indexOf('Adresse événement') === -1) {
      sheet.getRange(1, nextCol).setValue('Adresse événement').setFontWeight('bold');
      nextCol++;
    }
  }
  return sheet;
}

function generateContactId() {
  return 'C-' + new Date().getTime().toString(36).toUpperCase();
}

function addContact(data) {
  try {
    const sheet = getOrCreateContactsSheet();
    const id = generateContactId();
    let eventId = '';

    if (data.dateEvenement && data.statut === 'Confirmé') {
      eventId = createCalendarEvent(data.nom + ' ' + data.prenom, data.typeEvenement, 'Nouveau client confirmé\nLieu : ' + (data.adresseEvenement || 'Non précisé'), data.dateEvenement, data.typeEvenement);
    }

    sheet.appendRow([
      id, new Date(), data.nom, data.prenom,
      data.telephone || '', data.email || '',
      data.adresse || '', data.codePostal || '', data.ville || '',
      data.typeEvenement || '',
      data.dateEvenement ? new Date(data.dateEvenement) : '',
      data.source || '', data.statut || 'Prospect', data.notes || '',
      eventId, data.raisonSociale || '', data.pays || 'France', data.adresseEvenement || ''
    ]);
    return { success: true, contactId: id, message: 'Contact créé !' };
  } catch (e) {
    return { success: false, message: 'Erreur : ' + e.message };
  }
}

function updateContact(data) {
  try {
    const sheet = getOrCreateContactsSheet();
    const rows = sheet.getDataRange().getValues();
    
    for (let i = 1; i < rows.length; i++) {
      if (rows[i][0] === data.id) {
        const rowIdx = i + 1;
        const oldEventId = rows[i][14];
        let newEventId = oldEventId;

        if (data.dateEvenement && data.statut === 'Confirmé') {
          if (oldEventId) {
            deleteCalendarEvent(oldEventId);
          }
          newEventId = createCalendarEvent(data.nom + ' ' + data.prenom, data.typeEvenement, 'Mis à jour via CRM (ID: ' + data.id + ')\nLieu : ' + (data.adresseEvenement || 'Non précisé'), data.dateEvenement, data.typeEvenement);
        } else if (oldEventId) {
          deleteCalendarEvent(oldEventId);
          newEventId = '';
        }

        const values = [
          [
            data.nom, data.prenom, data.telephone, data.email,
            data.adresse, data.codePostal, data.ville, data.typeEvenement,
            data.dateEvenement ? new Date(data.dateEvenement) : '',
            data.source, data.statut, data.notes, newEventId, data.raisonSociale || '',
            data.pays || '', data.adresseEvenement || ''
          ]
        ];
        sheet.getRange(rowIdx, 3, 1, 16).setValues(values);
        
        return { success: true, message: 'Contact mis à jour !' };
      }
    }
    return { success: false, message: 'Contact non trouvé' };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

function searchContacts(query) {
  try {
    const sheet = getOrCreateContactsSheet();
    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) return [];
    const q = query.toLowerCase().trim();
    const results = [];
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const nom = (row[2] || '').toString().toLowerCase();
      const prenom = (row[3] || '').toString().toLowerCase();
      const tel = (row[4] || '').toString();
      const email = (row[5] || '').toString().toLowerCase();
      const rs = (row[15] || '').toString().toLowerCase();
      if (nom.includes(q) || prenom.includes(q) || tel.includes(q) || email.includes(q) || rs.includes(q) || (nom + ' ' + prenom).includes(q) || (prenom + ' ' + nom).includes(q)) {
        results.push({
          id: row[0], nom: row[2], prenom: row[3],
          telephone: row[4], email: row[5], adresse: row[6], codePostal: row[7], ville: row[8],
          typeEvenement: row[9], dateEvenement: row[10] ? new Date(row[10]).toLocaleDateString('fr-FR') : '',
          source: row[11], statut: row[12], notes: row[13], raisonSociale: row[15] || '',
          pays: row[16] || '', adresseEvenement: row[17] || ''
        });
      }
    }
    return results;
  } catch (e) { return []; }
}

// NOUVEAU : Récupérer un contact par son ID (pour navigation depuis les rappels)
function getContactById(contactId) {
  try {
    const sheet = getOrCreateContactsSheet();
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === contactId) {
        const row = data[i];
        return {
          id: row[0], nom: row[2], prenom: row[3],
          telephone: row[4], email: row[5], adresse: row[6],
          codePostal: row[7], ville: row[8], typeEvenement: row[9],
          dateEvenement: row[10] ? new Date(row[10]).toLocaleDateString('fr-FR') : '',
          source: row[11], statut: row[12], notes: row[13],
          raisonSociale: row[15] || '', pays: row[16] || '',
          adresseEvenement: row[17] || ''
        };
      }
    }
    return null;
  } catch (e) { return null; }
}

function updateContactStatus(contactId, newStatus) {
  try {
    const sheet = getOrCreateContactsSheet();
    const rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (rows[i][0] === contactId) {
        const rowIdx = i + 1;
        
        sheet.getRange(rowIdx, 13).setValue(newStatus);
        
        const nom = rows[i][2];
        const prenom = rows[i][3];
        const typeEvenement = rows[i][9];
        const dateEvenement = rows[i][10];
        const oldEventId = rows[i][14];
        const adresseEvenement = rows[i][17];
        let newEventId = oldEventId;

        if (newStatus === 'Confirmé' && dateEvenement) {
          if (!oldEventId) {
            newEventId = createCalendarEvent(nom + ' ' + prenom, typeEvenement, 'Client confirmé via changement rapide\nLieu : ' + (adresseEvenement || 'Non précisé'), dateEvenement, typeEvenement);
            sheet.getRange(rowIdx, 15).setValue(newEventId);
          }
        } else if (oldEventId && newStatus !== 'Confirmé') {
          deleteCalendarEvent(oldEventId);
          sheet.getRange(rowIdx, 15).setValue('');
        }

        return { success: true };
      }
    }
    return { success: false, message: 'Contact introuvable' };
  } catch (e) { return { success: false, message: e.message }; }
}

function getAllContacts(filterStatut) {
  try {
    const sheet = getOrCreateContactsSheet();
    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) return [];
    const contacts = [];
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const statut = row[12] || 'Prospect';
      if (filterStatut && filterStatut !== 'Tous' && statut !== filterStatut) continue;
      contacts.push({
        id: row[0],
        dateCreation: row[1] ? new Date(row[1]).toLocaleDateString('fr-FR') : '',
        nom: row[2], prenom: row[3], telephone: row[4], email: row[5],
        adresse: row[6], codePostal: row[7], ville: row[8], typeEvenement: row[9],
        dateEvenement: row[10] ? new Date(row[10]).toLocaleDateString('fr-FR') : '',
        source: row[11], statut: statut, notes: row[13], raisonSociale: row[15] || '',
        pays: row[16] || '', adresseEvenement: row[17] || ''
      });
    }
    contacts.reverse();
    return contacts;
  } catch (e) { return []; }
}

// =============================================
// INTERACTIONS + GOOGLE AGENDA
// =============================================

function getOrCreateInteractionsSheet() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  let sheet = ss.getSheetByName(CONFIG.SHEET_INTERACTIONS);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.SHEET_INTERACTIONS);
    sheet.appendRow([
      'Date', 'ID Contact', 'Nom complet', 'Type',
      'Résumé', 'Action suivante', 'Date de rappel', 'Rappel fait', 'ID Agenda'
    ]);
    sheet.getRange(1, 1, 1, 9).setFontWeight('bold');
  } else {
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    if (headers.indexOf('ID Agenda') === -1) {
      const nextCol = sheet.getLastColumn() + 1;
      sheet.getRange(1, nextCol).setValue('ID Agenda').setFontWeight('bold');
    }
  }
  return sheet;
}

// ---- GOOGLE AGENDA HELPERS ----

function createCalendarEvent(nomComplet, actionSuivante, resume, dateRappel, typeEvenement) {
  try {
    let emoji = '📞'; 
    if (typeEvenement) {
      const emojis = {
        'Mariage': '💍',
        'Baptême': '🕊️',
        'Anniversaire': '🎂',
        'Communion': '⛪',
        'Entreprise': '🏢'
      };
      emoji = emojis[typeEvenement] || '🎉';
    }

    const d = new Date(dateRappel);
    const startDate = Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const nextDay = new Date(d);
    nextDay.setDate(nextDay.getDate() + 1);
    const endDate = Utilities.formatDate(nextDay, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    
    const event = Calendar.Events.insert({
      summary: emoji + ' GDSEP — ' + nomComplet,
      description: (actionSuivante ? '→ ' + actionSuivante + '\n\n' : '') + (resume || ''),
      start: { date: startDate },
      end: { date: endDate },
      transparency: 'transparent'  
    }, 'primary');
    return event.id;
  } catch (e) {
    Logger.log('Erreur création événement agenda : ' + e.message);
    return '';
  }
}

function updateCalendarEvent(eventId, nomComplet, actionSuivante, resume, dateRappel) {
  try {
    if (eventId) deleteCalendarEvent(eventId);
    if (dateRappel) {
      return createCalendarEvent(nomComplet, actionSuivante, resume, dateRappel);
    }
    return '';
  } catch (e) {
    Logger.log('Erreur mise à jour événement agenda : ' + e.message);
    return '';
  }
}

function deleteCalendarEvent(eventId) {
  try {
    if (!eventId) return;
    Calendar.Events.remove('primary', eventId);
  } catch (e) {
    Logger.log('Erreur suppression événement agenda : ' + e.message);
  }
}

// ---- INTERACTIONS CRUD ----

function addInteraction(data) {
  try {
    const sheet = getOrCreateInteractionsSheet();
    let eventId = '';
    if (data.dateRappel) {
      eventId = createCalendarEvent(data.nomComplet, data.actionSuivante, data.resume, data.dateRappel);
    }

    sheet.appendRow([
      new Date(),
      data.contactId,
      data.nomComplet,
      data.type || 'Appel entrant',
      data.resume || '',
      data.actionSuivante || '',
      data.dateRappel ? new Date(data.dateRappel) : '',
      'NON',
      eventId
    ]);
    return { success: true, message: 'Interaction enregistrée !' + (eventId ? ' 📅 Ajouté à l\'agenda.' : '') };
  } catch (e) {
    return { success: false, message: 'Erreur : ' + e.message };
  }
}

function getContactHistory(contactId) {
  try {
    const sheet = getOrCreateInteractionsSheet();
    const data = sheet.getDataRange().getValues();
    const history = [];
    for (let i = 1; i < data.length; i++) {
      if (data[i][1] === contactId) {
        history.push({
          row: i + 1,
          date: data[i][0] ? new Date(data[i][0]).toLocaleDateString('fr-FR') : '',
          type: data[i][3],
          resume: data[i][4],
          actionSuivante: data[i][5],
          dateRappel: data[i][6] ? new Date(data[i][6]).toLocaleDateString('fr-FR') : '',
          rappelFait: data[i][7]
        });
      }
    }
    return history.reverse();
  } catch (e) { return []; }
}

function deleteInteraction(rowNumber) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const sheet = ss.getSheetByName(CONFIG.SHEET_INTERACTIONS);
    const eventId = sheet.getRange(rowNumber, 9).getValue();
    if (eventId) deleteCalendarEvent(eventId);
    sheet.deleteRow(rowNumber);
    return { success: true, message: 'Interaction supprimée' };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

function updateInteraction(rowNumber, data) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const sheet = ss.getSheetByName(CONFIG.SHEET_INTERACTIONS);
    const nomComplet = sheet.getRange(rowNumber, 3).getValue();
    const oldEventId = sheet.getRange(rowNumber, 9).getValue();
    let newEventId = '';

    // Si le rappel est marqué comme fait → supprimer l'événement agenda
    if (data.rappelFait === 'OUI') {
      if (oldEventId) deleteCalendarEvent(oldEventId);
      newEventId = '';
    } else if (data.dateRappel) {
      // Rappel pas fait + date de rappel → créer/mettre à jour l'événement
      if (oldEventId) {
        newEventId = updateCalendarEvent(oldEventId, nomComplet, data.actionSuivante, data.resume, data.dateRappel);
      } else {
        newEventId = createCalendarEvent(nomComplet, data.actionSuivante, data.resume, data.dateRappel);
      }
    } else if (oldEventId) {
      // Plus de date de rappel → supprimer l'événement
      deleteCalendarEvent(oldEventId);
    }

    sheet.getRange(rowNumber, 4).setValue(data.type);
    sheet.getRange(rowNumber, 5).setValue(data.resume);
    sheet.getRange(rowNumber, 6).setValue(data.actionSuivante);
    sheet.getRange(rowNumber, 7).setValue(data.dateRappel ? new Date(data.dateRappel) : '');
    sheet.getRange(rowNumber, 8).setValue(data.rappelFait || 'NON');
    sheet.getRange(rowNumber, 9).setValue(newEventId);

    return { success: true, message: 'Interaction modifiée' };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

// ---- RAPPELS ----

function getPendingReminders() {
  try {
    const sheet = getOrCreateInteractionsSheet();
    const data = sheet.getDataRange().getValues();
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    const nextWeek = new Date(today);
    nextWeek.setDate(nextWeek.getDate() + 7);
    const urgent = [];
    const upcoming = [];

    for (let i = 1; i < data.length; i++) {
      const dateRappel = data[i][6];
      const fait = data[i][7];
      if (dateRappel && fait === 'NON') {
        const d = new Date(dateRappel);
        d.setHours(0, 0, 0, 0);
        const item = {
          row: i + 1,
          contactId: data[i][1],
          nomComplet: data[i][2],
          type: data[i][3],
          resume: data[i][4],
          actionSuivante: data[i][5],
          dateRappel: d.toLocaleDateString('fr-FR'),
          enRetard: d < today,
          isToday: d.getTime() === today.getTime()
        };
        if (d <= today) {
          urgent.push(item);
        } else if (d <= nextWeek) {
          upcoming.push(item);
        }
      }
    }
    return { urgent: urgent, upcoming: upcoming };
  } catch (e) {
    return { urgent: [], upcoming: [] };
  }
}

function markReminderDone(rowNumber) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const sheet = ss.getSheetByName(CONFIG.SHEET_INTERACTIONS);
    const eventId = sheet.getRange(rowNumber, 9).getValue();
    if (eventId) deleteCalendarEvent(eventId);
    sheet.getRange(rowNumber, 8).setValue('OUI');
    sheet.getRange(rowNumber, 9).setValue('');
    return { success: true };
  } catch (e) {
    return { success: false, message: e.message };
  }
}