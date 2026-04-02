// Paste this in Google Apps Script (script.google.com)
// Deploy as Web App: execute as "Me", access "Anyone"

const SHEET_ID = "YOUR_GOOGLE_SHEET_ID_HERE";
const PRODUCTS_TAB = "Products";
const REVIEWS_TAB = "Reviews";

function doGet(e) {
  const action = e.parameter.action;
  if (action === "getProducts") return getProducts();
  if (action === "getReviews") return getReviews();
  return ContentService.createTextOutput("Bahola Lab API");
}

function doPost(e) {
  const data = JSON.parse(e.postData.contents);
  if (data.action === "addProduct") return addProduct(data);
  if (data.action === "addReview") return addReview(data);
  if (data.action === "updateProduct") return updateProduct(data);
  if (data.action === "deleteProduct") return deleteProduct(data);
}

function getProducts() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName(PRODUCTS_TAB);
  const rows = sheet.getDataRange().getValues();
  const headers = rows[0];
  const products = rows.slice(1).map(r => {
    const obj = {};
    headers.forEach((h, i) => obj[h] = r[i]);
    return obj;
  });
  return ContentService.createTextOutput(JSON.stringify(products))
    .setMimeType(ContentService.MimeType.JSON);
}

function getReviews() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName(REVIEWS_TAB);
  const rows = sheet.getDataRange().getValues();
  const headers = rows[0];
  const reviews = rows.slice(1).map(r => {
    const obj = {};
    headers.forEach((h, i) => obj[h] = r[i]);
    return obj;
  });
  return ContentService.createTextOutput(JSON.stringify(reviews))
    .setMimeType(ContentService.MimeType.JSON);
}

function addProduct(data) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName(PRODUCTS_TAB);
  const id = Date.now().toString();
  sheet.appendRow([
    id, data.name, data.type, data.diseases,
    data.indication, data.dosage, data.composition,
    data.feedback, data.img, data.status,
    new Date().toLocaleDateString()
  ]);
  return ContentService.createTextOutput(JSON.stringify({success:true,id}))
    .setMimeType(ContentService.MimeType.JSON);
}

function addReview(data) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName(REVIEWS_TAB);
  sheet.appendRow([
    data.productId, data.doctorName, data.hospital,
    data.rating, data.review,
    new Date().toLocaleDateString()
  ]);
  return ContentService.createTextOutput(JSON.stringify({success:true}))
    .setMimeType(ContentService.MimeType.JSON);
}

function updateProduct(data) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName(PRODUCTS_TAB);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(data.id)) {
      sheet.getRange(i+1, 1, 1, 11).setValues([[
        data.id, data.name, data.type, data.diseases,
        data.indication, data.dosage, data.composition,
        data.feedback, data.img, data.status,
        rows[i][10]
      ]]);
      break;
    }
  }
  return ContentService.createTextOutput(JSON.stringify({success:true}))
    .setMimeType(ContentService.MimeType.JSON);
}

function deleteProduct(data) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName(PRODUCTS_TAB);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(data.id)) {
      sheet.deleteRow(i+1);
      break;
    }
  }
  return ContentService.createTextOutput(JSON.stringify({success:true}))
    .setMimeType(ContentService.MimeType.JSON);
}
