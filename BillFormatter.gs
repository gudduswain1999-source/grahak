/**
 * BILL FORMATTER MODULE
 * Generates professional PDF/print-ready bill formats with store branding
 */

function generateSaleBillPDF(saleId) {
  try {
    var billDetails = getSaleBillDetails(saleId);
    if (!billDetails.success) return billDetails;
    var bill = billDetails.data;
    
    var settings = getSettings().data || {};
    var storeName = settings.STORE_NAME || 'My Super Mart';
    var storeAddress = settings.STORE_ADDRESS || '';
    var storeGST = settings.STORE_GSTIN || '';
    var storePhone = settings.STORE_PHONE || '';
    var ownerName = settings.OWNER_NAME || '';
    var footerText = settings.BILL_FOOTER_TEXT || 'Thank you for your business!';

    var html = '<html><head><meta charset="UTF-8"><style>';
    html += 'body{font-family:Arial,sans-serif;margin:10px;padding:10px;max-width:800px}';
    html += '.header{text-align:center;border-bottom:2px solid #000;padding-bottom:10px;margin-bottom:15px}';
    html += '.header h1{margin:0;font-size:24px;color:#0d2b1f}';
    html += '.header p{margin:3px 0;font-size:12px;color:#666}';
    html += '.bill-info{display:flex;justify-content:space-between;margin-bottom:15px;font-size:12px}';
    html += '.bill-info div{width:48%}';
    html += 'table{width:100%;border-collapse:collapse;margin-bottom:15px}';
    html += 'th{background:#0d2b1f;color:#fff;padding:8px;text-align:left;font-size:12px}';
    html += 'td{padding:8px;border-bottom:1px solid #ddd;font-size:12px}';
    html += 'tr:last-child td{border-bottom:2px solid #000}';
    html += '.summary{width:50%;margin-left:auto;font-size:12px;margin-bottom:15px}';
    html += '.summary-row{display:flex;justify-content:space-between;padding:5px 0}';
    html += '.summary-total{display:flex;justify-content:space-between;padding:8px 0;border-top:2px solid #000;font-weight:bold;font-size:14px}';
    html += '.footer{text-align:center;margin-top:20px;padding-top:10px;border-top:1px solid #999;font-size:11px;color:#666}';
    html += '.footer-text{font-weight:bold;margin-bottom:5px}';
    html += '@media print{body{margin:0;padding:0}}';
    html += '</style></head><body>';

    // Header
    html += '<div class="header"><h1>' + storeName + '</h1>';
    if (storeAddress) html += '<p>' + storeAddress + '</p>';
    if (storeGST) html += '<p>GSTIN: ' + storeGST + '</p>';
    if (storePhone) html += '<p>Ph: ' + storePhone + '</p>';
    html += '</div>';

    // Bill Info
    html += '<div class="bill-info"><div>';
    html += '<strong>Bill No.:</strong> ' + bill.billNumber + '<br>';
    html += '<strong>Date:</strong> ' + bill.date + '<br>';
    html += '<strong>Customer:</strong> ' + bill.partyName + '';
    html += '</div><div style="text-align:right">';
    html += '<strong>Payment Mode:</strong> ' + bill.paymentMode + '';
    html += '</div></div>';

    // Items Table
    html += '<table><thead><tr>';
    html += '<th style="width:40%">Item</th><th style="width:10%;text-align:center">Qty</th>';
    html += '<th style="width:10%;text-align:right">Rate</th><th style="width:10%;text-align:center">GST%</th>';
    html += '<th style="width:20%;text-align:right">Amount</th></tr></thead><tbody>';
    
    bill.items.forEach(function(item) {
      html += '<tr><td>' + item.itemName + '</td>';
      html += '<td style="text-align:center">' + item.qty + ' ' + item.unit + '</td>';
      html += '<td style="text-align:right">₹' + parseFloat(item.rate).toFixed(2) + '</td>';
      html += '<td style="text-align:center">' + item.gstRate + '%</td>';
      html += '<td style="text-align:right">₹' + parseFloat(item.amount).toFixed(2) + '</td></tr>';
    });
    html += '</tbody></table>';

    // Summary
    html += '<div class="summary">';
    html += '<div class="summary-row"><span>Sub Total</span><span>₹' + parseFloat(bill.subTotal).toFixed(2) + '</span></div>';
    if (bill.discountAmount > 0) {
      html += '<div class="summary-row"><span>Discount</span><span>-₹' + parseFloat(bill.discountAmount).toFixed(2) + '</span></div>';
    }
    html += '<div class="summary-row"><span>CGST</span><span>₹' + parseFloat(bill.cgst || 0).toFixed(2) + '</span></div>';
    html += '<div class="summary-row"><span>SGST</span><span>₹' + parseFloat(bill.sgst || 0).toFixed(2) + '</span></div>';
    html += '<div class="summary-row"><span>IGST</span><span>₹' + parseFloat(bill.igst || 0).toFixed(2) + '</span></div>';
    html += '<div class="summary-total"><span>TOTAL</span><span>₹' + parseFloat(bill.totalAmount).toFixed(2) + '</span></div>';
    html += '<div class="summary-row"><span>Paid</span><span>₹' + parseFloat(bill.paidAmount).toFixed(2) + '</span></div>';
    if (bill.balanceAmount > 0) {
      html += '<div class="summary-row" style="color:#d9534f"><span>Balance Due</span><span>₹' + parseFloat(bill.balanceAmount).toFixed(2) + '</span></div>';
    }
    html += '</div>';

    // Footer
    html += '<div class="footer">';
    html += '<div class="footer-text">' + footerText + '</div>';
    if (ownerName) html += '<p>Authorized by: ' + ownerName + '</p>';
    html += '<p style="font-size:10px;margin-top:10px">Generated on ' + new Date().toLocaleString() + '</p>';
    html += '</div>';

    html += '</body></html>';

    return { success: true, html: html, filename: 'SALE-' + bill.billNumber + '.html' };
  } catch (e) { return { success: false, message: e.toString() }; }
}

function generatePurchaseBillPDF(purchaseId) {
  try {
    var billDetails = getPurchaseBillDetails(purchaseId);
    if (!billDetails.success) return billDetails;
    var bill = billDetails.data;
    
    var settings = getSettings().data || {};
    var storeName = settings.STORE_NAME || 'My Super Mart';
    var storeAddress = settings.STORE_ADDRESS || '';
    var storeGST = settings.STORE_GSTIN || '';
    var storePhone = settings.STORE_PHONE || '';
    var ownerName = settings.OWNER_NAME || '';
    var footerText = settings.BILL_FOOTER_TEXT || 'Thank you for your business!';

    var html = '<html><head><meta charset="UTF-8"><style>';
    html += 'body{font-family:Arial,sans-serif;margin:10px;padding:10px;max-width:800px}';
    html += '.header{text-align:center;border-bottom:2px solid #000;padding-bottom:10px;margin-bottom:15px}';
    html += '.header h1{margin:0;font-size:24px;color:#0d2b1f}';
    html += '.header p{margin:3px 0;font-size:12px;color:#666}';
    html += '.bill-info{display:flex;justify-content:space-between;margin-bottom:15px;font-size:12px}';
    html += '.bill-info div{width:48%}';
    html += 'table{width:100%;border-collapse:collapse;margin-bottom:15px}';
    html += 'th{background:#0d2b1f;color:#fff;padding:8px;text-align:left;font-size:12px}';
    html += 'td{padding:8px;border-bottom:1px solid #ddd;font-size:12px}';
    html += 'tr:last-child td{border-bottom:2px solid #000}';
    html += '.summary{width:50%;margin-left:auto;font-size:12px;margin-bottom:15px}';
    html += '.summary-row{display:flex;justify-content:space-between;padding:5px 0}';
    html += '.summary-total{display:flex;justify-content:space-between;padding:8px 0;border-top:2px solid #000;font-weight:bold;font-size:14px}';
    html += '.footer{text-align:center;margin-top:20px;padding-top:10px;border-top:1px solid #999;font-size:11px;color:#666}';
    html += '.footer-text{font-weight:bold;margin-bottom:5px}';
    html += '@media print{body{margin:0;padding:0}}';
    html += '</style></head><body>';

    // Header
    html += '<div class="header"><h1>PURCHASE ORDER - ' + storeName + '</h1>';
    if (storeAddress) html += '<p>' + storeAddress + '</p>';
    if (storeGST) html += '<p>GSTIN: ' + storeGST + '</p>';
    if (storePhone) html += '<p>Ph: ' + storePhone + '</p>';
    html += '</div>';

    // Bill Info
    html += '<div class="bill-info"><div>';
    html += '<strong>PO No.:</strong> ' + bill.billNumber + '<br>';
    html += '<strong>Date:</strong> ' + bill.date + '<br>';
    html += '<strong>Supplier:</strong> ' + bill.partyName + '';
    html += '</div><div style="text-align:right">';
    html += '<strong>Payment Mode:</strong> ' + bill.paymentMode + '';
    html += '</div></div>';

    // Items Table
    html += '<table><thead><tr>';
    html += '<th style="width:40%">Item</th><th style="width:10%;text-align:center">Qty</th>';
    html += '<th style="width:10%;text-align:right">Rate</th><th style="width:10%;text-align:center">GST%</th>';
    html += '<th style="width:20%;text-align:right">Amount</th></tr></thead><tbody>';
    
    bill.items.forEach(function(item) {
      html += '<tr><td>' + item.itemName + '</td>';
      html += '<td style="text-align:center">' + item.qty + ' ' + item.unit + '</td>';
      html += '<td style="text-align:right">₹' + parseFloat(item.rate).toFixed(2) + '</td>';
      html += '<td style="text-align:center">' + item.gstRate + '%</td>';
      html += '<td style="text-align:right">₹' + parseFloat(item.amount).toFixed(2) + '</td></tr>';
    });
    html += '</tbody></table>';

    // Summary
    html += '<div class="summary">';
    html += '<div class="summary-row"><span>Sub Total</span><span>₹' + parseFloat(bill.subTotal).toFixed(2) + '</span></div>';
    if (bill.discountAmount > 0) {
      html += '<div class="summary-row"><span>Discount</span><span>-₹' + parseFloat(bill.discountAmount).toFixed(2) + '</span></div>';
    }
    html += '<div class="summary-row"><span>CGST</span><span>₹' + parseFloat(bill.cgst || 0).toFixed(2) + '</span></div>';
    html += '<div class="summary-row"><span>SGST</span><span>₹' + parseFloat(bill.sgst || 0).toFixed(2) + '</span></div>';
    html += '<div class="summary-row"><span>IGST</span><span>₹' + parseFloat(bill.igst || 0).toFixed(2) + '</span></div>';
    html += '<div class="summary-total"><span>TOTAL</span><span>₹' + parseFloat(bill.totalAmount).toFixed(2) + '</span></div>';
    html += '<div class="summary-row"><span>Paid</span><span>₹' + parseFloat(bill.paidAmount).toFixed(2) + '</span></div>';
    if (bill.balanceAmount > 0) {
      html += '<div class="summary-row" style="color:#d9534f"><span>Balance Due</span><span>₹' + parseFloat(bill.balanceAmount).toFixed(2) + '</span></div>';
    }
    html += '</div>';

    // Footer
    html += '<div class="footer">';
    html += '<div class="footer-text">' + footerText + '</div>';
    if (ownerName) html += '<p>Authorized by: ' + ownerName + '</p>';
    html += '<p style="font-size:10px;margin-top:10px">Generated on ' + new Date().toLocaleString() + '</p>';
    html += '</div>';

    html += '</body></html>';

    return { success: true, html: html, filename: 'PURCH-' + bill.billNumber + '.html' };
  } catch (e) { return { success: false, message: e.toString() }; }
}

function generatePaymentReceiptPDF(paymentId, direction) {
  try {
    var sheet = SS.getSheetByName(direction === 'in' ? SHEETS.PAYMENTS_IN : SHEETS.PAYMENTS_OUT);
    var data = sheet.getDataRange().getValues();
    var payment = null;
    
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === paymentId) {
        payment = {
          paymentId: data[i][0], partyName: data[i][2], amount: data[i][3],
          mode: data[i][4], reference: data[i][5], date: data[i][6], notes: data[i][8]
        };
        break;
      }
    }
    
    if (!payment) return { success: false, message: 'Payment not found' };

    var settings = getSettings().data || {};
    var storeName = settings.STORE_NAME || 'My Super Mart';
    var storeAddress = settings.STORE_ADDRESS || '';
    var storeGST = settings.STORE_GSTIN || '';
    var storePhone = settings.STORE_PHONE || '';
    var ownerName = settings.OWNER_NAME || '';

    var html = '<html><head><meta charset="UTF-8"><style>';
    html += 'body{font-family:Arial,sans-serif;margin:10px;padding:10px;max-width:600px}';
    html += '.header{text-align:center;border-bottom:2px solid #000;padding-bottom:10px;margin-bottom:15px}';
    html += '.header h1{margin:0;font-size:20px;color:#0d2b1f}';
    html += '.header p{margin:3px 0;font-size:11px;color:#666}';
    html += '.receipt-type{text-align:center;font-size:16px;font-weight:bold;margin:10px 0;color:#0d2b1f}';
    html += '.info{margin-bottom:15px;font-size:12px;line-height:1.8}';
    html += '.info-row{display:flex;justify-content:space-between}';
    html += '.amount-section{background:#f0f0f0;padding:15px;border-radius:5px;margin-bottom:15px;font-size:13px}';
    html += '.amount-row{display:flex;justify-content:space-between;padding:5px 0}';
    html += '.amount-total{font-size:18px;font-weight:bold;color:#0d2b1f;border-top:2px solid #000;padding-top:10px;margin-top:10px}';
    html += '.footer{text-align:center;margin-top:20px;padding-top:10px;border-top:1px solid #999;font-size:10px;color:#666}';
    html += '@media print{body{margin:0;padding:0}}';
    html += '</style></head><body>';

    // Header
    html += '<div class="header"><h1>' + storeName + '</h1>';
    if (storeAddress) html += '<p>' + storeAddress + '</p>';
    if (storeGST) html += '<p>GSTIN: ' + storeGST + '</p>';
    if (storePhone) html += '<p>Ph: ' + storePhone + '</p>';
    html += '</div>';

    // Receipt Type
    var receiptType = direction === 'in' ? 'PAYMENT RECEIPT' : 'PAYMENT VOUCHER';
    html += '<div class="receipt-type">' + receiptType + '</div>';

    // Info
    html += '<div class="info">';
    html += '<div class="info-row"><span><strong>Receipt No.:</strong></span><span>' + payment.paymentId + '</span></div>';
    html += '<div class="info-row"><span><strong>Date:</strong></span><span>' + payment.date + '</span></div>';
    html += '<div class="info-row"><span><strong>' + (direction === 'in' ? 'From:' : 'To:') + '</strong></span><span>' + payment.partyName + '</span></div>';
    html += '<div class="info-row"><span><strong>Mode:</strong></span><span>' + payment.mode + '</span></div>';
    if (payment.reference) {
      html += '<div class="info-row"><span><strong>Reference:</strong></span><span>' + payment.reference + '</span></div>';
    }
    if (payment.notes) {
      html += '<div class="info-row"><span><strong>Notes:</strong></span><span>' + payment.notes + '</span></div>';
    }
    html += '</div>';

    // Amount
    html += '<div class="amount-section">';
    html += '<div class="amount-row"><span>Amount Received:</span><span style="font-size:14px;font-weight:bold">₹' + parseFloat(payment.amount).toFixed(2) + '</span></div>';
    html += '<div class="amount-total">Total: ₹' + parseFloat(payment.amount).toFixed(2) + '</div>';
    html += '</div>';

    // Footer
    html += '<div class="footer">';
    if (ownerName) html += '<p><strong>Authorized by:</strong> ' + ownerName + '</p>';
    html += '<p style="font-size:9px;margin-top:10px">Generated on ' + new Date().toLocaleString() + '</p>';
    html += '<p style="font-size:9px">This is a computer-generated receipt and does not require a signature</p>';
    html += '</div>';

    html += '</body></html>';

    return { success: true, html: html, filename: receiptType + '-' + payment.paymentId + '.html' };
  } catch (e) { return { success: false, message: e.toString() }; }
}
