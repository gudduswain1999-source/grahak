/**
 * SALES MODULE
 * Sale bills (POS billing). billData shape:
 * {
 *   partyId, partyName, date, paymentMode, paidAmount, discountAmount,
 *   items: [{ itemId, itemName, qty, unit, rate, discountPct, gstRate }]
 * }
 * "unit" is either the item's BaseUnit or SecondaryUnit — line amounts are
 * always converted back to BaseUnit for stock deduction.
 */

function createSaleBill(billData) {
  try {
    if (!billData.items || !billData.items.length) {
      return { success: false, message: 'Add at least one item to the bill' };
    }

    var saleId = generateUniqueId('SALE');
    var billNumber = generateBillNumber('SALE');
    var gstMode = getSetting_('GST_SPLIT_MODE', 'CGST_SGST');

    var subTotal = 0, totalCGST = 0, totalSGST = 0, totalIGST = 0;
    var lineRows = [];
    var stockUpdates = [];

    billData.items.forEach(function (line) {
      var itemRes = getItemById(line.itemId);
      if (!itemRes.success) throw new Error('Item not found: ' + line.itemId);
      var item = itemRes.data;

      var qty = parseFloat(line.qty) || 0;
      var unit = line.unit || item.baseUnit;
      var isSecondary = unit === item.secondaryUnit && item.secondaryUnit;
      var conv = isSecondary ? (parseFloat(item.conversionFactor) || 1) : 1;
      var baseQty = qty * conv;

      var rate = line.rate !== undefined && line.rate !== '' ? parseFloat(line.rate)
                 : (isSecondary ? item.sellingPrice * conv : item.sellingPrice);
      var discPct = parseFloat(line.discountPct) || 0;
      var gstRate = line.gstRate !== undefined ? parseFloat(line.gstRate) : (parseFloat(item.gstRate) || 0);

      var gross = qty * rate;
      var afterDisc = gross - (gross * discPct / 100);
      var gstAmt = afterDisc * gstRate / 100;
      var lineTotal = afterDisc + gstAmt;

      subTotal += afterDisc;
      if (gstMode === 'IGST') { totalIGST += gstAmt; }
      else { totalCGST += gstAmt / 2; totalSGST += gstAmt / 2; }

      lineRows.push([
        generateUniqueId('SLI'), saleId, item.itemId, item.name, qty, unit, baseQty,
        rate, discPct, gstRate, lineTotal
      ]);
      stockUpdates.push({ itemId: item.itemId, deltaBaseQty: -baseQty });
    });

    var discountAmount = parseFloat(billData.discountAmount) || 0;
    var totalAmount = subTotal - discountAmount + totalCGST + totalSGST + totalIGST;
    var paidAmount = parseFloat(billData.paidAmount) || 0;
    var balanceAmount = totalAmount - paidAmount;

    var billsSheet = SS.getSheetByName(SHEETS.SALE_BILLS);
    billsSheet.appendRow([
      saleId, billNumber, billData.partyId || '', billData.partyName || 'Walk-in Customer',
      billData.date || new Date().toLocaleDateString(), subTotal, discountAmount,
      totalCGST, totalSGST, totalIGST, totalAmount, paidAmount, balanceAmount,
      billData.paymentMode || 'Cash', 'Posted', new Date().toLocaleString()
    ]);

    var itemsSheet = SS.getSheetByName(SHEETS.SALE_ITEMS);
    itemsSheet.getRange(itemsSheet.getLastRow() + 1, 1, lineRows.length, lineRows[0].length).setValues(lineRows);

    stockUpdates.forEach(function (u) { adjustStock_(u.itemId, u.deltaBaseQty); });

    if (billData.partyId) {
      adjustPartyBalance_(billData.partyId, totalAmount, 'Sale Bill ' + billNumber, saleId);
      if (paidAmount > 0) {
        adjustPartyBalance_(billData.partyId, -paidAmount, 'Payment against ' + billNumber, saleId);
      }
    }

    logActivity('SALE_CREATED', 'Sale bill ' + billNumber + ' created, total ' + totalAmount);
    return { success: true, saleId: saleId, billNumber: billNumber, totalAmount: totalAmount };
  } catch (e) { return { success: false, message: e.toString() }; }
}

function getSaleBills() {
  try {
    var data = SS.getSheetByName(SHEETS.SALE_BILLS).getDataRange().getValues();
    var out = [];
    for (var i = 1; i < data.length; i++) {
      out.push({
        saleId: data[i][0], billNumber: data[i][1], partyId: data[i][2], partyName: data[i][3],
        date: data[i][4], subTotal: data[i][5], discountAmount: data[i][6],
        cgst: data[i][7], sgst: data[i][8], igst: data[i][9], totalAmount: data[i][10],
        paidAmount: data[i][11], balanceAmount: data[i][12], paymentMode: data[i][13],
        status: data[i][14]
      });
    }
    return { success: true, data: out };
  } catch (e) { return { success: false, message: e.toString() }; }
}

function getSaleBillDetails(saleId) {
  try {
    var billData = SS.getSheetByName(SHEETS.SALE_BILLS).getDataRange().getValues();
    var header = null;
    for (var i = 1; i < billData.length; i++) {
      if (billData[i][0] === saleId) {
        header = {
          saleId: billData[i][0], billNumber: billData[i][1], partyId: billData[i][2],
          partyName: billData[i][3], date: billData[i][4], subTotal: billData[i][5],
          discountAmount: billData[i][6], cgst: billData[i][7], sgst: billData[i][8],
          igst: billData[i][9], totalAmount: billData[i][10], paidAmount: billData[i][11],
          balanceAmount: billData[i][12], paymentMode: billData[i][13], status: billData[i][14]
        };
        break;
      }
    }
    if (!header) return { success: false, message: 'Sale bill not found' };

    var itemsData = SS.getSheetByName(SHEETS.SALE_ITEMS).getDataRange().getValues();
    var lines = [];
    for (var j = 1; j < itemsData.length; j++) {
      if (itemsData[j][1] === saleId) {
        lines.push({
          itemId: itemsData[j][2], itemName: itemsData[j][3], qty: itemsData[j][4],
          unit: itemsData[j][5], baseQty: itemsData[j][6], rate: itemsData[j][7],
          discountPct: itemsData[j][8], gstRate: itemsData[j][9], amount: itemsData[j][10]
        });
      }
    }
    header.items = lines;
    return { success: true, data: header };
  } catch (e) { return { success: false, message: e.toString() }; }
}

/**
 * Voids a sale bill: restocks items and reverses the party balance impact.
 * BUG FIX: Changed balance adjustment to -bill.totalAmount (was -(bill.totalAmount - bill.paidAmount))
 */
function voidSaleBill(saleId) {
  try {
    var details = getSaleBillDetails(saleId);
    if (!details.success) return details;
    var bill = details.data;

    bill.items.forEach(function (line) { adjustStock_(line.itemId, line.baseQty); });

    if (bill.partyId) {
      adjustPartyBalance_(bill.partyId, -bill.totalAmount, 'Voided Sale ' + bill.billNumber, saleId);
    }

    var sheet = SS.getSheetByName(SHEETS.SALE_BILLS);
    var row = findRowById_(sheet, saleId);
    if (row !== -1) sheet.getRange(row, 15).setValue('Voided');

    logActivity('SALE_VOIDED', 'Sale bill ' + bill.billNumber + ' voided');
    return { success: true };
  } catch (e) { return { success: false, message: e.toString() }; }
}
