// ✅ ON OPEN: Add Custom Menu
function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('Fetch Leads')
    .addItem('Fetch Leads And Categorise', 'fetchLeadsFromApi')
    .addToUi();
}

// ✅ CREATE LEADS SHEET
function createLeadsSheet(sheetName) {
  var headers = [
    "Unique ID","Type","Time","Client Name","Client Contact",
    "Client Email","Client Subject","Client Company","Client Address",
    "Client City","Client State","Client Pincode","Client Country",
    "Client Name Contact Alt","Client Phone","Client Phone Alt",
    "Client Email Alt","Product","Client Message","Product Mcat Name",
    "Client Call Duration","Receiver Mobile"
  ];

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);

  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.appendRow(headers);
  }
}

// ✅ ADD STATUS COLUMN (BLANK)
function ensureStatusColumn(sheet) {
  var headers = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0];

  // If already exists → do nothing
  if (headers.includes("Status")) return;

  // Insert after Client Contact (column 5)
  sheet.insertColumnAfter(5);

  // Set header only (NO default values → stays blank)
  sheet.getRange(1,6).setValue("Status");
}

// ✅ MAIN FUNCTION: FETCH 7 DAYS DATA
function fetchLeadsFromApi() {

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Leads");
  var settings = ss.getSheetByName("Sheet1");

  if (!sheet) {
    createLeadsSheet("Leads");
    sheet = ss.getSheetByName("Leads");
  }

  // ✅ Ensure Status column exists (blank)
  ensureStatusColumn(sheet);

  try {
    var values = settings.getDataRange().getValues();
    var last = values.filter(r => r[0] && r[1]).pop();

    var apiKey = last[0];
    var startDate = parseAnyDate(last[1]);
    var endDate = last[2] ? parseAnyDate(last[2]) : new Date();

    if ((endDate - startDate) / (1000*60*60*24) > 6) {
      endDate = new Date(startDate.getTime() + 6*86400000);
    }

    var url = "https://mapi.indiamart.com/wservce/crm/crmListing/v2/?glusr_crm_key="
      + apiKey +
      "&start_time=" + formatDate(startDate) +
      "&end_time=" + formatDate(endDate);

    var response = UrlFetchApp.fetch(url);
    var json = JSON.parse(response.getContentText());

    if (json.STATUS !== "SUCCESS") {
      throw new Error(json.MESSAGE);
    }

    var leads = json.RESPONSE;
    if (!Array.isArray(leads) || leads.length === 0) {
      SpreadsheetApp.getUi().alert("No leads found for this period");
      return;
    }

    sheet.getRange(2,1,sheet.getLastRow(),sheet.getLastColumn()).clearContent();
    var data = leads.map(l => Object.values(l));
    sheet.getRange(2,1,data.length,data[0].length).setValues(data);

    categorizeLeads();

    SpreadsheetApp.getUi().alert("Leads fetched ✅ from " + formatDate(startDate) + " to " + formatDate(endDate));

  } catch (err) {
    SpreadsheetApp.getUi().alert("ERROR:\n" + err.message);
  }
}

// ✅ DATE PARSER
function parseAnyDate(value) {
  return (value instanceof Date) ? value : new Date(value);
}

// ✅ FORMAT DATE
function formatDate(date) {
  var day = ("0" + date.getDate()).slice(-2);
  var months = ["JAN","FEB","MAR","APR","MAY","JUN","JUL","AUG","SEP","OCT","NOV","DEC"];
  return day + "-" + months[date.getMonth()] + "-" + date.getFullYear();
}

// ✅ CATEGORIZE LEADS
function categorizeLeads() {

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Leads");

  var categories = [
    { name: "Category 1", products: ["milk powder","smp","lactose","whey","ghee","paneer","yogurt"] },
    { name: "Category 2", products: ["mto","thinner","xylene","acid slurry","sles","aos","solvent","sls"] },
    { name: "Category 3", products: ["humic","amino","fulvic","seaweed","potassium","bentonite","silicate"] }
  ];

  var data = sheet.getRange(2,1,sheet.getLastRow()-1,sheet.getLastColumn()).getValues();

  categories.forEach(cat => {
    var newSheet = ss.getSheetByName(cat.name);
    if (!newSheet) {
      newSheet = ss.insertSheet(cat.name);
      newSheet.appendRow(sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0]);
    }

    var existingIds = new Set(newSheet.getDataRange().getValues().slice(1).map(r => r[0]));

    var filtered = data.filter(row => {
      var text = ((row[17]||"")+" "+(row[19]||"")+" "+(row[18]||"")).toLowerCase();
      return cat.products.some(p => text.includes(p)) && !existingIds.has(row[0]);
    });

    if (filtered.length > 0) {
      newSheet.getRange(newSheet.getLastRow()+1,1,filtered.length,filtered[0].length).setValues(filtered);
    }
  });
}









// ===============================
// ✅ PAGE ROUTING
// ===============================
function doGet(e) {
  var page = (e && e.parameter && e.parameter.page) ? e.parameter.page : "login";
  if (page === "dashboard") {
    return HtmlService.createHtmlOutputFromFile("dashboard")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  return HtmlService.createHtmlOutputFromFile("login")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ===============================
// ✅ COMMON CLEAN FUNCTION
// ===============================
function clean(value) {
  return value ? value.toString().trim().toLowerCase() : "";
}

// ===============================
// ✅ LOG FUNCTION
// ===============================
function writeLog(user, action, category, leadName, phone, oldStatus, newStatus) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var headers = ["Timestamp","User ID","Action","Category","Lead Name","Phone","Old Status","New Status"];

  var mainSheet = ss.getSheetByName("Logs");
  if (!mainSheet) {
    mainSheet = ss.insertSheet("Logs");
    mainSheet.appendRow(headers);
  }
  mainSheet.appendRow([new Date(), user, action, category, leadName || "", phone || "", oldStatus || "", newStatus || ""]);

  var catSheetName = "Logs_" + category;
  var catSheet = ss.getSheetByName(catSheetName);
  if (!catSheet) {
    catSheet = ss.insertSheet(catSheetName);
    catSheet.appendRow(headers);
  }
  catSheet.appendRow([new Date(), user, action, category, leadName || "", phone || "", oldStatus || "", newStatus || ""]);
}

// ===============================
// ✅ LOGIN
// ===============================
function loginUser(name, password) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var userSheet = ss.getSheetByName("Users");
  if (!userSheet) return { status: "fail" };

  var data = userSheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {

    var dbName = data[i][1];
    var dbPass = data[i][2];

    if (clean(dbName) === clean(name) &&
        clean(dbPass) === clean(password)) {

      var category = data[i][4].toString().trim();

      writeLog(name, "LOGIN", category, "", "", "", "");
      return { status: "success", name: name, category: category };
    }
  }
  return { status: "fail" };
}

// ===============================
// ✅ LOGOUT
// ===============================
function logoutUser(user, category) {
  writeLog(user, "LOGOUT", category, "", "", "", "");
  return true;
}

// ===============================
// ✅ ENSURE COLUMNS
// ===============================
function ensureLeadColumns(sheet) {
  var data = sheet.getDataRange().getValues();
  var headers = data[0];

  var mobileIndex = headers.indexOf("Client Contact");
  if (mobileIndex === -1) mobileIndex = headers.length - 1;

  if (headers.indexOf("Status") === -1) {
    sheet.insertColumnAfter(mobileIndex + 1);
    sheet.getRange(1, mobileIndex + 2).setValue("Status");
    headers.splice(mobileIndex + 1, 0, "Status");
  }

  if (headers.indexOf("Description") === -1) {
    sheet.insertColumnAfter(mobileIndex + 2);
    sheet.getRange(1, mobileIndex + 3).setValue("Description");
    headers.splice(mobileIndex + 2, 0, "Description");
  }

  if (headers.indexOf("Assigned To") === -1) {
    sheet.insertColumnAfter(headers.length);
    sheet.getRange(1, headers.length + 1).setValue("Assigned To");
    headers.push("Assigned To");
  }

  return headers;
}

// ===============================
// ✅ AUTO ASSIGN
// ===============================
function autoAssignLeads(category) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var sheet = ss.getSheets().find(s => clean(s.getName()) === clean(category));
  if (!sheet) return;

  var headers = ensureLeadColumns(sheet);
  var data = sheet.getDataRange().getValues();

  var assignCol = headers.indexOf("Assigned To");
  if (assignCol === -1) return;

  var userSheet = ss.getSheetByName("Users");
  var userData = userSheet.getDataRange().getValues();

  var users = [];

  for (var i = 1; i < userData.length; i++) {
    if (clean(userData[i][4]) === clean(category)) {
      users.push(clean(userData[i][1]));
    }
  }

  if (users.length === 0) return;

  var userLeadCount = {};
  users.forEach(u => userLeadCount[u] = 0);

  for (var i = 1; i < data.length; i++) {
    var assigned = clean(data[i][assignCol]);
    if (userLeadCount.hasOwnProperty(assigned)) {
      userLeadCount[assigned]++;
    }
  }

  for (var i = 1; i < data.length; i++) {
    var assigned = clean(data[i][assignCol]);

    if (!assigned) {
      var minUser = users[0];
      users.forEach(function(u) {
        if (userLeadCount[u] < userLeadCount[minUser]) {
          minUser = u;
        }
      });

      sheet.getRange(i + 1, assignCol + 1).setValue(minUser);
      userLeadCount[minUser]++;
    }
  }
}

// ===============================
// ✅ GET LEADS
// ===============================
function getLeads(category, userName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var sheet = ss.getSheets().find(s => clean(s.getName()) === clean(category));
  if (!sheet) return [];

  var headers = ensureLeadColumns(sheet);

  autoAssignLeads(category);

  var data = sheet.getDataRange().getValues();

  // ✅ FIXED mapping
  var map = {};
  headers.forEach(function(h, i) { map[clean(h)] = i; });

  var assignCol = map["assigned to"] !== undefined ? map["assigned to"] : -1;
  var currentUser = clean(userName);

  function get(row, key) {
    return map[clean(key)] !== undefined ? row[map[clean(key)]] : "";
  }

  var res = [];
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    var assignedUser = (assignCol !== -1) ? clean(row[assignCol]) : "";

    if (assignedUser === currentUser) {
      res.push({
        leadId: get(row, "unique id"),
        name: get(row, "client name"),
        phone: get(row, "client contact"),
        status: get(row, "status") || "",
        description: get(row, "description") || "",
        email: get(row, "client email"),
        subject: get(row, "client subject"),
        company: get(row, "client company"),
        address: get(row, "client address"),
        city: get(row, "client city"),
        state: get(row, "client state"),
        altPhone: get(row, "client phone alt"),
        product: get(row, "product"),
        message: get(row, "client message"),
        mcat: get(row, "product mcat name")
      });
    }
  }
  return res;
}

// ===============================
// ✅ UPDATE LEAD (🔥 FIXED)
// ===============================
function updateLead(id, status, desc, user, category) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var sheet = ss.getSheets().find(s => clean(s.getName()) === clean(category));
  if (!sheet) return;

  var headers = ensureLeadColumns(sheet);
  var data = sheet.getDataRange().getValues();

  // ✅ FIX: dynamic mapping
  var map = {};
  headers.forEach(function(h, i) { map[clean(h)] = i; });

  var idCol = map["unique id"];
  var statusCol = map["status"];
  var descCol = map["description"];

  for (var i = 1; i < data.length; i++) {

    // ✅ FIX: correct ID match
    if (data[i][idCol].toString() == id.toString()) {

      var leadName = data[i][map["client name"]];
      var phone = data[i][map["client contact"]];
      var oldStatus = data[i][statusCol] || "";
      var newStatus = status;

      if (desc) newStatus = status + " | " + desc;

      // ✅ SAVE correctly
      sheet.getRange(i + 1, statusCol + 1).setValue(status);
      sheet.getRange(i + 1, descCol + 1).setValue(desc || "");

      writeLog(user, "UPDATE", category, leadName, phone, oldStatus, newStatus);

      return "updated";
    }
  }

  return "not_found";
}