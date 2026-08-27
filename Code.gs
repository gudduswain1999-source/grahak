/**
 * CODE.GS — Web app entry point + single dispatcher.
 * Grahak App has no login/subscription layer: opening the web app URL
 * goes straight to the dashboard. Anyone with the URL (and Sheet access)
 * can use it — share the deployment link only with your own staff.
 */

function doGet(e) {
  ensureSheets_();
  return HtmlService
    .createHtmlOutputFromFile('index')
    .setTitle(APP_NAME)
    .setSandboxMode(HtmlService.SandboxMode.IFRAME);
}

/**
 * Single dispatcher called from the HTML via google.script.run
 */
function handleRequest(action, data) {
  try {
    ensureSheets_();
    data = data || {};

    switch (action) {
      // Dashboard
      case 'getDashboard':            return getDashboardSummary();

      // Settings / Profile
      case 'getSettings':             return getSettings();
      case 'updateSettings':          return updateSettings(data);

      // Parties
      case 'getParties':              return getParties();
      case 'addParty':                return addParty(data);
      case 'getPartyById':            return getPartyById(data.partyId);
      case 'updateParty':             return updateParty(data.partyId, data);
      case 'deleteParty':             return deleteParty(data.partyId);
      case 'getPartyLedger':          return getPartyLedger(data.partyId);
      case 'bulkImportParties':       return bulkImportParties(data.csvText);
      case 'exportPartiesCSV':        return exportPartiesCSV();

      // Items
      case 'getItems':                return getItems();
      case 'addItem':                 return addItem(data);
      case 'getItemById':             return getItemById(data.itemId);
      case 'updateItem':              return updateItem(data.itemId, data);
      case 'deleteItem':              return deleteItem(data.itemId);
      case 'getLowStockItems':        return getLowStockItems();
      case 'bulkImportItems':         return bulkImportItems(data.csvText);
      case 'exportItemsCSV':          return exportItemsCSV();

      // Sales
      case 'createSaleBill':          return createSaleBill(data);
      case 'getSaleBills':            return getSaleBills();
      case 'getSaleBillDetails':      return getSaleBillDetails(data.saleId);
      case 'voidSaleBill':            return voidSaleBill(data.saleId);

      // Purchase
      case 'createPurchaseBill':      return createPurchaseBill(data);
      case 'getPurchaseBills':        return getPurchaseBills();
      case 'getPurchaseBillDetails':  return getPurchaseBillDetails(data.purchaseId);
      case 'voidPurchaseBill':        return voidPurchaseBill(data.purchaseId);

      // Payments
      case 'recordPaymentIn':         return recordPaymentIn(data);
      case 'recordPaymentOut':        return recordPaymentOut(data);
      case 'getPaymentsIn':           return getPaymentsIn();
      case 'getPaymentsOut':          return getPaymentsOut();

      // Reports
      case 'getSalesReport':          return getSalesReport(data.fromDate, data.toDate);
      case 'getPurchaseReport':       return getPurchaseReport(data.fromDate, data.toDate);
      case 'getStockReport':          return getStockReport();
      case 'getProfitAndLoss':        return getProfitAndLoss(data.fromDate, data.toDate);
      case 'getGSTSummary':           return getGSTSummary(data.fromDate, data.toDate);
      case 'getTopSellingItems':      return getTopSellingItems(data.fromDate, data.toDate);
      case 'getActivityLogs':         return getActivityLogs(100);

      // Bill PDF/Print
      case 'generateSaleBillPDF':     return generateSaleBillPDF(data.saleId);
      case 'generatePurchaseBillPDF': return generatePurchaseBillPDF(data.purchaseId);

      default:
        return { success: false, message: 'Unknown action: ' + action };
    }
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}
