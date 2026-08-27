/**
 * PAYMENTS MODULE
 * Records incoming payments (Payments_In) from customers and
 * outgoing payments (Payments_Out) to suppliers.
 */

function recordPaymentIn(paymentData) {
  try {
    if (!paymentData.partyId || !paymentData.amount) {
      return { success: false, message: 'Party ID and Amount are required' };
    }

    var sheet = SS.getSheetByName(SHEETS.PAYMENTS_IN);
    var paymentId = generateUniqueId('PAYIN');
    var amount = parseFloat(paymentData.amount) || 0;

    sheet.appendRow([
      paymentId, paymentData.partyId, paymentData.partyName || '',
      amount, paymentData.mode || 'Cash', paymentData.reference || '',
      paymentData.date || new Date().toLocaleDateString(),
      paymentData.linkedBillId || '', paymentData.notes || '',
      new Date().toLocaleString()
    ]);

    adjustPartyBalance_(paymentData.partyId, -amount, 'Payment Received', paymentId);

    logActivity('PAYMENT_IN_RECORDED', 'Payment In ' + paymentId + ' recorded for ' + (paymentData.partyName || 'Party'));
    return { success: true, paymentId: paymentId, amount: amount };
  } catch (e) { return { success: false, message: e.toString() }; }
}

function recordPaymentOut(paymentData) {
  try {
    if (!paymentData.partyId || !paymentData.amount) {
      return { success: false, message: 'Party ID and Amount are required' };
    }

    var sheet = SS.getSheetByName(SHEETS.PAYMENTS_OUT);
    var paymentId = generateUniqueId('PAYOUT');
    var amount = parseFloat(paymentData.amount) || 0;

    sheet.appendRow([
      paymentId, paymentData.partyId, paymentData.partyName || '',
      amount, paymentData.mode || 'Cash', paymentData.reference || '',
      paymentData.date || new Date().toLocaleDateString(),
      paymentData.linkedBillId || '', paymentData.notes || '',
      new Date().toLocaleString()
    ]);

    adjustPartyBalance_(paymentData.partyId, -amount, 'Payment Made', paymentId);

    logActivity('PAYMENT_OUT_RECORDED', 'Payment Out ' + paymentId + ' recorded to ' + (paymentData.partyName || 'Party'));
    return { success: true, paymentId: paymentId, amount: amount };
  } catch (e) { return { success: false, message: e.toString() }; }
}

function getPaymentsIn() {
  try {
    var data = SS.getSheetByName(SHEETS.PAYMENTS_IN).getDataRange().getValues();
    var out = [];
    for (var i = 1; i < data.length; i++) {
      out.push({
        paymentId: data[i][0], partyId: data[i][1], partyName: data[i][2],
        amount: data[i][3], mode: data[i][4], reference: data[i][5],
        date: data[i][6], linkedBillId: data[i][7], notes: data[i][8]
      });
    }
    return { success: true, data: out };
  } catch (e) { return { success: false, message: e.toString() }; }
}

function getPaymentsOut() {
  try {
    var data = SS.getSheetByName(SHEETS.PAYMENTS_OUT).getDataRange().getValues();
    var out = [];
    for (var i = 1; i < data.length; i++) {
      out.push({
        paymentId: data[i][0], partyId: data[i][1], partyName: data[i][2],
        amount: data[i][3], mode: data[i][4], reference: data[i][5],
        date: data[i][6], linkedBillId: data[i][7], notes: data[i][8]
      });
    }
    return { success: true, data: out };
  } catch (e) { return { success: false, message: e.toString() }; }
}

function deletePaymentIn(paymentId) {
  try {
    var sheet = SS.getSheetByName(SHEETS.PAYMENTS_IN);
    var row = findRowById_(sheet, paymentId);
    if (row === -1) return { success: false, message: 'Payment not found' };

    var data = sheet.getRange(row, 1, 1, 10).getValues()[0];
    adjustPartyBalance_(data[1], parseFloat(data[3]) || 0, 'Voided Payment In', paymentId);

    sheet.deleteRow(row);
    logActivity('PAYMENT_IN_DELETED', 'Payment In ' + paymentId + ' deleted');
    return { success: true };
  } catch (e) { return { success: false, message: e.toString() }; }
}

function deletePaymentOut(paymentId) {
  try {
    var sheet = SS.getSheetByName(SHEETS.PAYMENTS_OUT);
    var row = findRowById_(sheet, paymentId);
    if (row === -1) return { success: false, message: 'Payment not found' };

    var data = sheet.getRange(row, 1, 1, 10).getValues()[0];
    adjustPartyBalance_(data[1], parseFloat(data[3]) || 0, 'Voided Payment Out', paymentId);

    sheet.deleteRow(row);
    logActivity('PAYMENT_OUT_DELETED', 'Payment Out ' + paymentId + ' deleted');
    return { success: true };
  } catch (e) { return { success: false, message: e.toString() }; }
}
