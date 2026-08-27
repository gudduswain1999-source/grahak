/**
 * ITEM MODULE
 * FMCG items with multi-unit support: every item has a BaseUnit (the unit
 * stock is tracked in, e.g. "Pcs" or "Kg") and an optional SecondaryUnit
 * (e.g. "Box", "Carton") with a ConversionFactor — how many BaseUnits make
 * one SecondaryUnit. Billing screens let the operator pick either unit.
 */

function addItem(itemData) {
  try {
    if (!itemData.name) return { success: false, message: 'Item name is required' };
    var sheet = SS.getSheetByName(SHEETS.ITEMS);
    var itemId = generateUniqueId('ITEM');
    var opening = parseFloat(itemData.openingStock) || 0;

    sheet.appendRow([
      itemId, itemData.name, itemData.category || '', itemData.barcode || '',
      itemData.hsn || '', itemData.baseUnit || 'Pcs', itemData.secondaryUnit || '',
      parseFloat(itemData.conversionFactor) || 1,
      parseFloat(itemData.purchasePrice) || 0, parseFloat(itemData.sellingPrice) || 0,
      parseFloat(itemData.mrp) || 0, parseFloat(itemData.gstRate) || 0,
      opening, opening, parseFloat(itemData.reorderLevel) || 0,
      'Active', new Date().toLocaleDateString()
    ]);

    logActivity('ITEM_ADDED', 'Item ' + itemData.name + ' added');
    return { success: true, itemId: itemId };
  } catch (e) { return { success: false, message: e.toString() }; }
}

function getItems() {
  try {
    var data = SS.getSheetByName(SHEETS.ITEMS).getDataRange().getValues();
    var out = [];
    for (var i = 1; i < data.length; i++) {
      out.push({
        itemId: data[i][0], name: data[i][1], category: data[i][2], barcode: data[i][3],
        hsn: data[i][4], baseUnit: data[i][5], secondaryUnit: data[i][6],
        conversionFactor: data[i][7], purchasePrice: data[i][8], sellingPrice: data[i][9],
        mrp: data[i][10], gstRate: data[i][11], openingStock: data[i][12],
        currentStock: data[i][13], reorderLevel: data[i][14], status: data[i][15]
      });
    }
    return { success: true, data: out };
  } catch (e) { return { success: false, message: e.toString() }; }
}

function getItemById(itemId) {
  try {
    var data = SS.getSheetByName(SHEETS.ITEMS).getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === itemId) {
        return { success: true, data: {
          itemId: data[i][0], name: data[i][1], category: data[i][2], barcode: data[i][3],
          hsn: data[i][4], baseUnit: data[i][5], secondaryUnit: data[i][6],
          conversionFactor: data[i][7], purchasePrice: data[i][8], sellingPrice: data[i][9],
          mrp: data[i][10], gstRate: data[i][11], currentStock: data[i][13],
          reorderLevel: data[i][14], status: data[i][15]
        }};
      }
    }
    return { success: false, message: 'Item not found' };
  } catch (e) { return { success: false, message: e.toString() }; }
}

function updateItem(itemId, itemData) {
  try {
    var sheet = SS.getSheetByName(SHEETS.ITEMS);
    var row = findRowById_(sheet, itemId);
    if (row === -1) return { success: false, message: 'Item not found' };

    sheet.getRange(row, 2, 1, 12).setValues([[
      itemData.name, itemData.category || '', itemData.barcode || '', itemData.hsn || '',
      itemData.baseUnit || 'Pcs', itemData.secondaryUnit || '',
      parseFloat(itemData.conversionFactor) || 1, parseFloat(itemData.purchasePrice) || 0,
      parseFloat(itemData.sellingPrice) || 0, parseFloat(itemData.mrp) || 0,
      parseFloat(itemData.gstRate) || 0, sheet.getRange(row, 13).getValue()
    ]]);
    if (itemData.reorderLevel !== undefined) sheet.getRange(row, 15).setValue(parseFloat(itemData.reorderLevel) || 0);
    if (itemData.status) sheet.getRange(row, 16).setValue(itemData.status);

    logActivity('ITEM_UPDATED', 'Item ' + itemId + ' updated');
    return { success: true };
  } catch (e) { return { success: false, message: e.toString() }; }
}

function deleteItem(itemId) {
  try {
    var sheet = SS.getSheetByName(SHEETS.ITEMS);
    var row = findRowById_(sheet, itemId);
    if (row === -1) return { success: false, message: 'Item not found' };
    sheet.deleteRow(row);
    logActivity('ITEM_DELETED', 'Item ' + itemId + ' deleted');
    return { success: true };
  } catch (e) { return { success: false, message: e.toString() }; }
}

/**
 * Adjusts CurrentStock (col 14) by deltaBaseQty (positive = add, negative = subtract).
 * Always operates in the item's BaseUnit.
 */
function adjustStock_(itemId, deltaBaseQty) {
  var sheet = SS.getSheetByName(SHEETS.ITEMS);
  var row = findRowById_(sheet, itemId);
  if (row === -1) return;
  var current = parseFloat(sheet.getRange(row, 14).getValue()) || 0;
  sheet.getRange(row, 14).setValue(current + deltaBaseQty);
}

function getLowStockItems() {
  try {
    var data = SS.getSheetByName(SHEETS.ITEMS).getDataRange().getValues();
    var out = [];
    for (var i = 1; i < data.length; i++) {
      var stock = parseFloat(data[i][13]) || 0;
      var reorder = parseFloat(data[i][14]) || 0;
      if (reorder > 0 && stock <= reorder) {
        out.push({ itemId: data[i][0], name: data[i][1], currentStock: stock,
                    reorderLevel: reorder, baseUnit: data[i][5] });
      }
    }
    return { success: true, data: out };
  } catch (e) { return { success: false, message: e.toString() }; }
}

// ── Bulk import / export ──────────────────────────────────

/**
 * csvText columns expected (header row, case-insensitive):
 * Name, Category, Barcode, HSN, BaseUnit, SecondaryUnit, ConversionFactor,
 * PurchasePrice, SellingPrice, MRP, GSTRate, OpeningStock, ReorderLevel
 */
function bulkImportItems(csvText) {
  try {
    var rows = Utilities.parseCsv(csvText);
    if (!rows || rows.length < 2) return { success: false, message: 'No data rows found in file' };

    var headers = rows[0].map(function (h) { return h.trim().toLowerCase(); });
    var idx = function (name) { return headers.indexOf(name); };

    var iName = idx('name'), iCat = idx('category'), iBar = idx('barcode'), iHsn = idx('hsn'),
        iBase = idx('baseunit'), iSec = idx('secondaryunit'), iConv = idx('conversionfactor'),
        iBuy = idx('purchaseprice'), iSell = idx('sellingprice'), iMrp = idx('mrp'),
        iGst = idx('gstrate'), iOpen = idx('openingstock'), iReorder = idx('reorderlevel');

    if (iName === -1) return { success: false, message: 'CSV must include a Name column' };

    var sheet = SS.getSheetByName(SHEETS.ITEMS);
    var newRows = [];
    var added = 0, skipped = 0;

    for (var r = 1; r < rows.length; r++) {
      var row = rows[r];
      var name = (row[iName] || '').toString().trim();
      if (!name) { skipped++; continue; }

      var opening = parseFloat(row[iOpen]) || 0;
      newRows.push([
        generateUniqueId('ITEM'), name, (iCat !== -1 && row[iCat]) || '',
        (iBar !== -1 && row[iBar]) || '', (iHsn !== -1 && row[iHsn]) || '',
        (iBase !== -1 && row[iBase]) || 'Pcs', (iSec !== -1 && row[iSec]) || '',
        (iConv !== -1 && parseFloat(row[iConv])) || 1,
        (iBuy !== -1 && parseFloat(row[iBuy])) || 0, (iSell !== -1 && parseFloat(row[iSell])) || 0,
        (iMrp !== -1 && parseFloat(row[iMrp])) || 0, (iGst !== -1 && parseFloat(row[iGst])) || 0,
        opening, opening, (iReorder !== -1 && parseFloat(row[iReorder])) || 0,
        'Active', new Date().toLocaleDateString()
      ]);
      added++;
    }

    if (newRows.length) {
      sheet.getRange(sheet.getLastRow() + 1, 1, newRows.length, newRows[0].length).setValues(newRows);
    }

    logActivity('ITEMS_BULK_IMPORT', added + ' items imported, ' + skipped + ' skipped');
    return { success: true, added: added, skipped: skipped };
  } catch (e) { return { success: false, message: e.toString() }; }
}

function exportItemsCSV() {
  try {
    var data = SS.getSheetByName(SHEETS.ITEMS).getDataRange().getValues();
    var csv = data.map(function (row) {
      return row.map(function (cell) {
        var v = (cell === null || cell === undefined) ? '' : cell.toString();
        if (v.indexOf(',') !== -1 || v.indexOf('"') !== -1 || v.indexOf('\n') !== -1) {
          v = '"' + v.replace(/"/g, '""') + '"';
        }
        return v;
      }).join(',');
    }).join('\n');
    return { success: true, csv: csv, filename: 'items_export_' + Date.now() + '.csv' };
  } catch (e) { return { success: false, message: e.toString() }; }
}
