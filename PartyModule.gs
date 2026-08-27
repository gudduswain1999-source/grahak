/**
 * PARTY MODULE
 * Customers & Suppliers are both "Parties" (Type: Customer / Supplier / Both).
 * Each party carries a running Balance:
 *   - Customer: positive Balance = amount the customer owes the store
 *   - Supplier: positive Balance = amount the store owes the supplier
 */

function addParty(partyData) {
  try {
    if (!partyData.name || !partyData.phone) {
      return { success: false, message: 'Name and Phone are required' };
    }
    var sheet = SS.getSheetByName(SHEETS.PARTIES);
    var partyId = generateUniqueId('PARTY');
    var opening = parseFloat(partyData.openingBalance) || 0;

    sheet.appendRow([
      partyId, partyData.name, partyData.type || 'Customer', partyData.phone,
      partyData.email || '', partyData.address || '', partyData.city || '',
      partyData.state || '', partyData.pincode || '', partyData.gstNumber || '',
      opening, opening, parseFloat(partyData.creditLimit) || 0,
      parseInt(partyData.creditDays) || 0, 'Active', new Date().toLocaleDateString()
    ]);

    logActivity('PARTY_ADDED', 'Party ' + partyData.name + ' added');
    return { success: true, partyId: partyId, name: partyData.name };
  } catch (e) { return { success: false, message: e.toString() }; }
}

function getParties() {
  try {
    var data = SS.getSheetByName(SHEETS.PARTIES).getDataRange().getValues();
    var out = [];
    for (var i = 1; i < data.length; i++) {
      out.push({
        partyId: data[i][0], name: data[i][1], type: data[i][2], phone: data[i][3],
        email: data[i][4], address: data[i][5], city: data[i][6], state: data[i][7],
        pincode: data[i][8], gstNumber: data[i][9], openingBalance: data[i][10],
        balance: data[i][11], creditLimit: data[i][12], creditDays: data[i][13],
        status: data[i][14], createdDate: data[i][15]
      });
    }
    return { success: true, data: out };
  } catch (e) { return { success: false, message: e.toString() }; }
}

function getPartyById(partyId) {
  try {
    var data = SS.getSheetByName(SHEETS.PARTIES).getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === partyId) {
        return { success: true, data: {
          partyId: data[i][0], name: data[i][1], type: data[i][2], phone: data[i][3],
          email: data[i][4], address: data[i][5], city: data[i][6], state: data[i][7],
          pincode: data[i][8], gstNumber: data[i][9], openingBalance: data[i][10],
          balance: data[i][11], creditLimit: data[i][12], creditDays: data[i][13],
          status: data[i][14]
        }};
      }
    }
    return { success: false, message: 'Party not found' };
  } catch (e) { return { success: false, message: e.toString() }; }
}

function updateParty(partyId, partyData) {
  try {
    var sheet = SS.getSheetByName(SHEETS.PARTIES);
    var row = findRowById_(sheet, partyId);
    if (row === -1) return { success: false, message: 'Party not found' };

    sheet.getRange(row, 2, 1, 10).setValues([[
      partyData.name, partyData.type, partyData.phone, partyData.email || '',
      partyData.address || '', partyData.city || '', partyData.state || '',
      partyData.pincode || '', partyData.gstNumber || '',
      parseFloat(partyData.openingBalance) || 0
    ]]);
    sheet.getRange(row, 13, 1, 2).setValues([[
      parseFloat(partyData.creditLimit) || 0, parseInt(partyData.creditDays) || 0
    ]]);
    if (partyData.status) sheet.getRange(row, 15).setValue(partyData.status);

    logActivity('PARTY_UPDATED', 'Party ' + partyId + ' updated');
    return { success: true };
  } catch (e) { return { success: false, message: e.toString() }; }
}

function deleteParty(partyId) {
  try {
    var sheet = SS.getSheetByName(SHEETS.PARTIES);
    var row = findRowById_(sheet, partyId);
    if (row === -1) return { success: false, message: 'Party not found' };
    sheet.deleteRow(row);
    logActivity('PARTY_DELETED', 'Party ' + partyId + ' deleted');
    return { success: true };
  } catch (e) { return { success: false, message: e.toString() }; }
}

/**
 * Adjusts a party's running Balance by delta (can be negative).
 * Also writes a Ledger entry for the party statement view.
 */
function adjustPartyBalance_(partyId, delta, description, reference) {
  var sheet = SS.getSheetByName(SHEETS.PARTIES);
  var row = findRowById_(sheet, partyId);
  if (row !== -1) {
    var current = parseFloat(sheet.getRange(row, 12).getValue()) || 0;
    sheet.getRange(row, 12).setValue(current + delta);
  }
  var ledgerSheet = SS.getSheetByName(SHEETS.LEDGER);
  ledgerSheet.appendRow([
    generateUniqueId('LDG'), partyId,
    delta > 0 ? delta : 0, delta < 0 ? -delta : 0,
    new Date().toLocaleDateString(), description || '', reference || '',
    new Date().toLocaleString()
  ]);
}

function getPartyLedger(partyId) {
  try {
    var data = SS.getSheetByName(SHEETS.LEDGER).getDataRange().getValues();
    var out = [];
    var balance = 0;
    for (var i = 1; i < data.length; i++) {
      if (data[i][1] === partyId) {
        balance += (parseFloat(data[i][2]) || 0) - (parseFloat(data[i][3]) || 0);
        out.push({
          date: data[i][4], description: data[i][5], debit: data[i][2],
          credit: data[i][3], reference: data[i][6], balance: balance
        });
      }
    }
    return { success: true, data: out };
  } catch (e) { return { success: false, message: e.toString() }; }
}

// ── Bulk import / export ──────────────────────────────────

/**
 * csvText columns expected (header row, case-insensitive):
 * Name, Type, Phone, Email, Address, City, State, Pincode, GSTNumber, OpeningBalance, CreditLimit, CreditDays
 */
function bulkImportParties(csvText) {
  try {
    var rows = Utilities.parseCsv(csvText);
    if (!rows || rows.length < 2) return { success: false, message: 'No data rows found in file' };

    var headers = rows[0].map(function (h) { return h.trim().toLowerCase(); });
    var idx = function (name) { return headers.indexOf(name); };

    var iName = idx('name'), iType = idx('type'), iPhone = idx('phone'), iEmail = idx('email'),
        iAddr = idx('address'), iCity = idx('city'), iState = idx('state'), iPin = idx('pincode'),
        iGst = idx('gstnumber'), iOpen = idx('openingbalance'), iLimit = idx('creditlimit'), iDays = idx('creditdays');

    if (iName === -1 || iPhone === -1) {
      return { success: false, message: 'CSV must include at least Name and Phone columns' };
    }

    var sheet = SS.getSheetByName(SHEETS.PARTIES);
    var newRows = [];
    var added = 0, skipped = 0;

    for (var r = 1; r < rows.length; r++) {
      var row = rows[r];
      var name = (row[iName] || '').toString().trim();
      var phone = (row[iPhone] || '').toString().trim();
      if (!name || !phone) { skipped++; continue; }

      var opening = parseFloat(row[iOpen]) || 0;
      newRows.push([
        generateUniqueId('PARTY'), name, (iType !== -1 && row[iType]) || 'Customer', phone,
        (iEmail !== -1 && row[iEmail]) || '', (iAddr !== -1 && row[iAddr]) || '',
        (iCity !== -1 && row[iCity]) || '', (iState !== -1 && row[iState]) || '',
        (iPin !== -1 && row[iPin]) || '', (iGst !== -1 && row[iGst]) || '',
        opening, opening, parseFloat(row[iLimit]) || 0, parseInt(row[iDays]) || 0,
        'Active', new Date().toLocaleDateString()
      ]);
      added++;
    }

    if (newRows.length) {
      sheet.getRange(sheet.getLastRow() + 1, 1, newRows.length, newRows[0].length).setValues(newRows);
    }

    logActivity('PARTIES_BULK_IMPORT', added + ' parties imported, ' + skipped + ' skipped');
    return { success: true, added: added, skipped: skipped };
  } catch (e) { return { success: false, message: e.toString() }; }
}

function exportPartiesCSV() {
  try {
    var data = SS.getSheetByName(SHEETS.PARTIES).getDataRange().getValues();
    var csv = data.map(function (row) {
      return row.map(function (cell) {
        var v = (cell === null || cell === undefined) ? '' : cell.toString();
        if (v.indexOf(',') !== -1 || v.indexOf('"') !== -1 || v.indexOf('\n') !== -1) {
          v = '"' + v.replace(/"/g, '""') + '"';
        }
        return v;
      }).join(',');
    }).join('\n');
    return { success: true, csv: csv, filename: 'parties_export_' + Date.now() + '.csv' };
  } catch (e) { return { success: false, message: e.toString() }; }
}
