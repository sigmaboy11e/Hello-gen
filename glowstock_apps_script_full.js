/*******************************************************
 * GLOWSTOCK BD - Google Apps Script (Full Version)
 * এই কোডটা Apps Script-এ পেস্ট করো
 *******************************************************/

function doPost(e) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    const data = JSON.parse(e.postData.contents);
    
    // নতুন অর্ডার যোগ করো
    sheet.appendRow([
      new Date(),
      data.email || "",
      data.method || "",
      data.trx || data.phone || "",
      data.amount || 100,
      "pending",           // Status
      "",                  // Notes
      ""                   // Drive Link (পরে পূরণ করা যাবে)
    ]);
    
    return ContentService
      .createTextOutput(JSON.stringify({ success: true, message: "Order created" }))
      .setMimeType(ContentService.MimeType.JSON);
      
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ success: false, error: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * ইমেইল দিয়ে অর্ডার খুঁজে বের করে (User My Purchases এর জন্য)
 */
function getOrdersByEmail(email) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const data = sheet.getDataRange().getValues();
  
  const orders = [];
  
  for (let i = 1; i < data.length; i++) { // i=1 because row 0 is header
    if (data[i][1] && data[i][1].toString().toLowerCase() === email.toLowerCase()) {
      orders.push({
        timestamp: data[i][0],
        email: data[i][1],
        method: data[i][2],
        trx: data[i][3],
        amount: data[i][4],
        status: data[i][5],
        notes: data[i][6],
        driveLink: data[i][7] || ""
      });
    }
  }
  
  return orders;
}

/**
 * Admin অর্ডার Approve করলে Status + Drive Link আপডেট করে + Email পাঠায়
 */
function approveOrder(email, trxId, driveLink) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const data = sheet.getDataRange().getValues();
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][1] && data[i][1].toString().toLowerCase() === email.toLowerCase() &&
        data[i][3] && data[i][3].toString() === trxId) {
      
      // Status আপডেট
      sheet.getRange(i + 1, 6).setValue("paid");           // Column F = Status
      sheet.getRange(i + 1, 8).setValue(driveLink);        // Column H = Drive Link
      
      // Buyer কে Email পাঠাও
      const subject = "✅ GlowStock BD - তোমার ভিডিও অ্যাক্সেস লিংক রেডি!";
      const body = `ধন্যবাদ! তোমার পেমেন্ট approve হয়েছে।
      
তোমার Google Drive লিংক:
${driveLink}

লিংক শেয়ার করবেন না। শুধু তোমার জন্য।

GlowStock BD Team`;
      
      GmailApp.sendEmail(email, subject, body);
      
      return { success: true, message: "Order approved and email sent" };
    }
  }
  
  return { success: false, message: "Order not found" };
}

/**
 * Web App থেকে কল করার জন্য (doGet)
 */
function doGet(e) {
  const action = e.parameter.action;
  const email = e.parameter.email;
  
  if (action === "getOrders" && email) {
    const orders = getOrdersByEmail(email);
    return ContentService
      .createTextOutput(JSON.stringify(orders))
      .setMimeType(ContentService.MimeType.JSON);
  }
  
  return ContentService
    .createTextOutput(JSON.stringify({ error: "Invalid request" }))
    .setMimeType(ContentService.MimeType.JSON);
}