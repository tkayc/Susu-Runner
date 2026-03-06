// ============================================================
// SUSU THE RUNNER — Google Apps Script Backend
// Paste this entire file into your Google Apps Script editor
// Then Deploy as Web App (Anyone can access)
// ============================================================

const SHEET_NAME_PRODUCTS = 'Products';
const SHEET_NAME_ORDERS = 'Orders';

function doGet(e) {
  const action = e.parameter.action;
  if (action === 'getProducts') return jsonResponse(getProducts());
  if (action === 'getOrders') return jsonResponse(getOrders());
  return jsonResponse({ error: 'Unknown action' });
}

function doPost(e) {
  const data = JSON.parse(e.postData.contents);
  const action = data.action;
  if (action === 'addProduct') return jsonResponse(addProduct(data));
  if (action === 'updateProduct') return jsonResponse(updateProduct(data));
  if (action === 'deleteProduct') return jsonResponse(deleteProduct(data));
  if (action === 'addOrder') return jsonResponse(addOrder(data));
  if (action === 'updateOrderStatus') return jsonResponse(updateOrderStatus(data));
  if (action === 'updateQuantity') return jsonResponse(updateQuantity(data));
  return jsonResponse({ error: 'Unknown action' });
}

function getSheet(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    if (name === SHEET_NAME_PRODUCTS) {
      sheet.appendRow(['ID','Name','Category','Price','RunnerPrice','Quantity','Sizes','Description','ImageURL','DateAdded']);
    }
    if (name === SHEET_NAME_ORDERS) {
      sheet.appendRow(['ID','Date','CustomerName','Phone','Email','Address','Province','PostalCode','Notes','Items','Subtotal','Courier','Total','Status','IsRunner']);
    }
  }
  return sheet;
}

function getProducts() {
  const sheet = getSheet(SHEET_NAME_PRODUCTS);
  const rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) return [];
  return rows.slice(1).map(r => ({
    id: r[0], name: r[1], category: r[2], price: r[3],
    runnerPrice: r[4], quantity: r[5], sizes: r[6] ? r[6].split(',') : [],
    description: r[7], imageURL: r[8], dateAdded: r[9]
  }));
}

function getOrders() {
  const sheet = getSheet(SHEET_NAME_ORDERS);
  const rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) return [];
  return rows.slice(1).map(r => ({
    id: r[0], date: r[1], customerName: r[2], phone: r[3], email: r[4],
    address: r[5], province: r[6], postalCode: r[7], notes: r[8],
    items: JSON.parse(r[9] || '[]'), subtotal: r[10], courier: r[11],
    total: r[12], status: r[13], isRunner: r[14]
  }));
}

function addProduct(data) {
  const sheet = getSheet(SHEET_NAME_PRODUCTS);
  const id = 'P-' + new Date().getTime();
  sheet.appendRow([
    id, data.name, data.category, data.price, data.runnerPrice || '',
    data.quantity, (data.sizes || []).join(','), data.description || '',
    data.imageURL || '', new Date().toLocaleDateString()
  ]);
  return { success: true, id };
}

function updateProduct(data) {
  const sheet = getSheet(SHEET_NAME_PRODUCTS);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] == data.id) {
      sheet.getRange(i+1, 1, 1, 10).setValues([[
        data.id, data.name, data.category, data.price, data.runnerPrice || '',
        data.quantity, (data.sizes || []).join(','), data.description || '',
        data.imageURL || '', rows[i][9]
      ]]);
      return { success: true };
    }
  }
  return { error: 'Product not found' };
}

function deleteProduct(data) {
  const sheet = getSheet(SHEET_NAME_PRODUCTS);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] == data.id) { sheet.deleteRow(i+1); return { success: true }; }
  }
  return { error: 'Not found' };
}

function updateQuantity(data) {
  const sheet = getSheet(SHEET_NAME_PRODUCTS);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] == data.id) {
      sheet.getRange(i+1, 6).setValue(data.quantity);
      return { success: true };
    }
  }
  return { error: 'Not found' };
}

function addOrder(data) {
  const sheet = getSheet(SHEET_NAME_ORDERS);
  const id = 'ORD-' + new Date().getTime().toString().slice(-6);
  sheet.appendRow([
    id, new Date().toLocaleDateString(), data.customerName, data.phone,
    data.email || '', data.address, data.province || '', data.postalCode || '',
    data.notes || '', JSON.stringify(data.items), data.subtotal, data.courier,
    data.total, 'pending', data.isRunner ? 'YES' : 'NO'
  ]);
  // Reduce stock for each ordered item
  const productSheet = getSheet(SHEET_NAME_PRODUCTS);
  const pRows = productSheet.getDataRange().getValues();
  data.items.forEach(item => {
    for (let i = 1; i < pRows.length; i++) {
      if (pRows[i][0] == item.id) {
        const newQty = Math.max(0, pRows[i][5] - item.qty);
        productSheet.getRange(i+1, 6).setValue(newQty);
        pRows[i][5] = newQty;
        break;
      }
    }
  });
  return { success: true, id };
}

function updateOrderStatus(data) {
  const sheet = getSheet(SHEET_NAME_ORDERS);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] == data.id) {
      sheet.getRange(i+1, 14).setValue(data.status);
      return { success: true };
    }
  }
  return { error: 'Not found' };
}

function jsonResponse(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
