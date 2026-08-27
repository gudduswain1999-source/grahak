/**
 * REPORTS MODULE
 * Dashboard summary + business reports for the store owner.
 */

function getDashboardSummary() {
  try {
    var salesData = SS.getSheetByName(SHEETS.SALE_BILLS).getDataRange().getValues();
    var purchaseData = SS.getSheetByName(SHEETS.PURCHASE_BILLS).getDataRange().getValues();
    var itemsData = SS.getSheetByName(SHEETS.ITEMS).getDataRange().getValues();
    var partiesData = SS.getSheetByName(SHEETS.PARTIES).getDataRange().getValues();

    var todayStr = new Date().toLocaleDateString();
    var todaySales = 0, todaySalesCount = 0, todayPurchase = 0;
    var monthSales = 0;
    var now = new Date();
    var monthStart = new Date(now.getFullYear(), now.getMonth(), 1);

    for (var i = 1; i < salesData.length; i++) {
      if (salesData[i][14] === 'Voided') continue;
      var amt = parseFloat(salesData[i][10]) || 0;
      if (salesData[i][4] === todayStr) { todaySales += amt; todaySalesCount++; }
      var d = new Date(salesData[i][4]);
      if (!isNaN(d) && d >= monthStart) monthSales += amt;
    }
    for (var p = 1; p < purchaseData.length; p++) {
      if (purchaseData[p][14] === 'Voided') continue;
      if (purchaseData[p][4] === todayStr) todayPurchase += parseFloat(purchaseData[p][10]) || 0;
    }

    var totalItems = itemsData.length - 1;
    var lowStockCount = 0, totalStockValue = 0;
    for (var j = 1; j < itemsData.length; j++) {
      var stock = parseFloat(itemsData[j][13]) || 0;
      var reorder = parseFloat(itemsData[j][14]) || 0;
      totalStockValue += stock * (parseFloat(itemsData[j][8]) || 0);
      if (reorder > 0 && stock <= reorder) lowStockCount++;
    }

    var receivable = 0, payable = 0;
    for (var k = 1; k < partiesData.length; k++) {
      var bal = parseFloat(partiesData[k][11]) || 0;
      var type = partiesData[k][2];
      if (type === 'Supplier' || type === 'Both') { if (bal > 0) payable += bal; }
      else if (type === 'Customer' || type === 'Both') { if (bal > 0) receivable += bal; }
    }

    return { success: true, data: {
      todaySales: todaySales, todaySalesCount: todaySalesCount, todayPurchase: todayPurchase,
      monthSales: monthSales, totalItems: totalItems, lowStockCount: lowStockCount,
      totalStockValue: totalStockValue, totalReceivable: receivable, totalPayable: payable
    }};
  } catch (e) { return { success: false, message: e.toString() }; }
}

function getSalesReport(fromDate, toDate) {
  try {
    var data = SS.getSheetByName(SHEETS.SALE_BILLS).getDataRange().getValues();
    var from = new Date(fromDate), to = new Date(toDate);
    to.setDate(to.getDate() + 1); // Include end date
    
    var totalSales = 0, totalGST = 0, billCount = 0, totalDiscount = 0;
    for (var i = 1; i < data.length; i++) {
      if (data[i][14] === 'Voided') continue;
      var d = new Date(data[i][4]);
      if (d >= from && d < to) {
        totalSales += parseFloat(data[i][10]) || 0;
        totalGST += (parseFloat(data[i][7]) || 0) + (parseFloat(data[i][8]) || 0) + (parseFloat(data[i][9]) || 0);
        totalDiscount += parseFloat(data[i][6]) || 0;
        billCount++;
      }
    }
    return { success: true, data: {
      period: fromDate + ' to ' + toDate, totalSales: totalSales, totalGST: totalGST,
      totalDiscount: totalDiscount, billCount: billCount,
      averageBill: billCount > 0 ? totalSales / billCount : 0
    }};
  } catch (e) { return { success: false, message: e.toString() }; }
}

function getPurchaseReport(fromDate, toDate) {
  try {
    var data = SS.getSheetByName(SHEETS.PURCHASE_BILLS).getDataRange().getValues();
    var from = new Date(fromDate), to = new Date(toDate);
    to.setDate(to.getDate() + 1); // Include end date
    
    var totalPurchase = 0, totalGST = 0, billCount = 0;
    for (var i = 1; i < data.length; i++) {
      if (data[i][14] === 'Voided') continue;
      var d = new Date(data[i][4]);
      if (d >= from && d < to) {
        totalPurchase += parseFloat(data[i][10]) || 0;
        totalGST += (parseFloat(data[i][7]) || 0) + (parseFloat(data[i][8]) || 0) + (parseFloat(data[i][9]) || 0);
        billCount++;
      }
    }
    return { success: true, data: {
      period: fromDate + ' to ' + toDate, totalPurchase: totalPurchase, totalGST: totalGST,
      billCount: billCount, averageBill: billCount > 0 ? totalPurchase / billCount : 0
    }};
  } catch (e) { return { success: false, message: e.toString() }; }
}

function getStockReport() {
  try {
    var data = SS.getSheetByName(SHEETS.ITEMS).getDataRange().getValues();
    var items = [];
    var totalValue = 0, totalQty = 0;
    for (var i = 1; i < data.length; i++) {
      var stock = parseFloat(data[i][13]) || 0;
      var cost = parseFloat(data[i][8]) || 0;
      var value = stock * cost;
      totalValue += value; totalQty += stock;
      items.push({
        itemId: data[i][0], name: data[i][1], category: data[i][2], baseUnit: data[i][5],
        currentStock: stock, reorderLevel: data[i][14], purchasePrice: cost, stockValue: value,
        lowStock: (parseFloat(data[i][14]) || 0) > 0 && stock <= (parseFloat(data[i][14]) || 0)
      });
    }
    return { success: true, data: { items: items, totalValue: totalValue, totalQty: totalQty } };
  } catch (e) { return { success: false, message: e.toString() }; }
}

function getProfitAndLoss(fromDate, toDate) {
  try {
    var sales = getSalesReport(fromDate, toDate).data;
    var purchase = getPurchaseReport(fromDate, toDate).data;
    var grossProfit = sales.totalSales - purchase.totalPurchase;
    var netProfit = grossProfit; // no separate expense sheet in this build
    var profitMargin = sales.totalSales > 0 ? (netProfit / sales.totalSales * 100).toFixed(2) : 0;
    return { success: true, data: {
      totalSales: sales.totalSales, totalPurchase: purchase.totalPurchase,
      grossProfit: grossProfit, netProfit: netProfit, profitMargin: profitMargin
    }};
  } catch (e) { return { success: false, message: e.toString() }; }
}

function getGSTSummary(fromDate, toDate) {
  try {
    var salesData = SS.getSheetByName(SHEETS.SALE_BILLS).getDataRange().getValues();
    var purchData = SS.getSheetByName(SHEETS.PURCHASE_BILLS).getDataRange().getValues();
    var from = new Date(fromDate), to = new Date(toDate);
    to.setDate(to.getDate() + 1); // Include end date
    
    var out = { salesCGST: 0, salesSGST: 0, salesIGST: 0, purchCGST: 0, purchSGST: 0, purchIGST: 0 };

    for (var i = 1; i < salesData.length; i++) {
      if (salesData[i][14] === 'Voided') continue;
      var d1 = new Date(salesData[i][4]);
      if (d1 >= from && d1 < to) {
        out.salesCGST += parseFloat(salesData[i][7]) || 0;
        out.salesSGST += parseFloat(salesData[i][8]) || 0;
        out.salesIGST += parseFloat(salesData[i][9]) || 0;
      }
    }
    for (var j = 1; j < purchData.length; j++) {
      if (purchData[j][14] === 'Voided') continue;
      var d2 = new Date(purchData[j][4]);
      if (d2 >= from && d2 < to) {
        out.purchCGST += parseFloat(purchData[j][7]) || 0;
        out.purchSGST += parseFloat(purchData[j][8]) || 0;
        out.purchIGST += parseFloat(purchData[j][9]) || 0;
      }
    }
    out.outputTax = out.salesCGST + out.salesSGST + out.salesIGST;
    out.inputTax = out.purchCGST + out.purchSGST + out.purchIGST;
    out.netPayable = out.outputTax - out.inputTax;
    return { success: true, data: out };
  } catch (e) { return { success: false, message: e.toString() }; }
}

function getTopSellingItems(fromDate, toDate) {
  try {
    var salesData = SS.getSheetByName(SHEETS.SALE_BILLS).getDataRange().getValues();
    var validSaleIds = {};
    var from = new Date(fromDate), to = new Date(toDate);
    to.setDate(to.getDate() + 1); // Include end date
    
    for (var i = 1; i < salesData.length; i++) {
      if (salesData[i][14] === 'Voided') continue;
      var d = new Date(salesData[i][4]);
      if (d >= from && d < to) validSaleIds[salesData[i][0]] = true;
    }

    var lineData = SS.getSheetByName(SHEETS.SALE_ITEMS).getDataRange().getValues();
    var map = {};
    for (var j = 1; j < lineData.length; j++) {
      if (!validSaleIds[lineData[j][1]]) continue;
      var name = lineData[j][3];
      if (!map[name]) map[name] = { name: name, qty: 0, amount: 0 };
      map[name].qty += parseFloat(lineData[j][4]) || 0;
      map[name].amount += parseFloat(lineData[j][10]) || 0;
    }

    var list = Object.keys(map).map(function (k) { return map[k]; });
    list.sort(function (a, b) { return b.amount - a.amount; });
    return { success: true, data: list.slice(0, 15) };
  } catch (e) { return { success: false, message: e.toString() }; }
}

function getActivityLogs(limit) {
  try {
    limit = limit || 100;
    var data = SS.getSheetByName(SHEETS.ACTIVITY_LOGS).getDataRange().getValues();
    var logs = [];
    for (var i = Math.max(1, data.length - limit); i < data.length; i++) {
      logs.push({ logId: data[i][0], action: data[i][1], details: data[i][2], timestamp: data[i][3] });
    }
    return { success: true, data: logs.reverse() };
  } catch (e) { return { success: false, message: e.toString() }; }
}
