function doGet(e) {
  const page = (e && e.parameter && e.parameter.page) ? e.parameter.page.toLowerCase() : 'login';
  let templateName = 'Login';
  let title = 'Final Pay Monitoring - Sign In';

  if (page === 'monitoring') {
    templateName = 'Monitoring';
    title = 'Final Pay Monitoring';
  } else if (page === 'admin') {
    templateName = 'Admin';
    title = 'Final Pay Monitoring - Admin';
  } else if (page === 'profile') {
    templateName = 'Profile';
    title = 'Final Pay Monitoring - My Profile';
  } else {
    templateName = 'Login';
    title = 'Final Pay Monitoring - Sign In';
  }
  
  const template = HtmlService.createTemplateFromFile(templateName);
  let scriptUrl = "";
  try {
    scriptUrl = ScriptApp.getService().getUrl();
  } catch (err) {
    scriptUrl = "";
  }
  template.scriptUrl = scriptUrl;

  return template
    .evaluate()
    .setTitle(title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getScriptUrl() {
  try {
    return ScriptApp.getService().getUrl();
  } catch (e) {
    return "";
  }
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getSheet(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    if (name === "Data") {
      sheet.appendRow(["ID", "Name", "Date Hired", "Date Resigned", "Status", "Remarks", "TIN", "Date Received", "Person Incharge", "Date Received Site", "Project Area", "Date Released", "Date Received HO", "Final Pay Amount", "Voucher Number", "Check Number", "Computation", "Check Date", "Check Amount", "Attachments", "Birth Date", "Accounting Remarks", "Stage History", "HO Remarks", "HO Approve Remarks", "Payroll Disapprove Remarks", "Payroll Approve Remarks", "Reviewer Disapprove Remarks", "Reviewer Approve Remarks", "Accounting Disapprove Remarks"]);
    } else if (name === "Users") {
      sheet.appendRow(["Username", "Password", "Role", "FullName", "Email", "Status", "Site", "LastLogin", "DateCreated"]);
      sheet.appendRow(["admin", "admin123", "Admin", "System Administrator", "admin@pertserv.com", "Active", "Head Office", "", ""]);
    } else if (name === "Logs") {
      sheet.appendRow(["Timestamp", "Username", "Action"]);
    }
  }
  if (name === "Data") {
    const extraHeaders = [
      "Accounting Remarks",
      "Stage History",
      "HO Remarks",
      "HO Approve Remarks",
      "Payroll Disapprove Remarks",
      "Payroll Approve Remarks",
      "Reviewer Disapprove Remarks",
      "Reviewer Approve Remarks",
      "Accounting Disapprove Remarks"
    ];
    if (sheet.getMaxColumns() < 30) {
      sheet.insertColumnsAfter(sheet.getMaxColumns(), 30 - sheet.getMaxColumns());
    }
    const hdrRange = sheet.getRange(1, 22, 1, extraHeaders.length);
    const hdrVals = hdrRange.getValues()[0];
    let changed = false;
    for (let i = 0; i < extraHeaders.length; i++) {
      if (!hdrVals[i] || hdrVals[i] === "") {
        hdrVals[i] = extraHeaders[i];
        changed = true;
      }
    }
    if (changed) hdrRange.setValues([hdrVals]);
  }
  if (name === "Users") {
    const userHeaders = ["Username", "Password", "Role", "FullName", "Email", "Status", "Site", "LastLogin", "DateCreated"];
    if (sheet.getMaxColumns() < userHeaders.length) {
      sheet.insertColumnsAfter(sheet.getMaxColumns(), userHeaders.length - sheet.getMaxColumns());
    }
    const currentHeaders = sheet.getRange(1, 1, 1, userHeaders.length).getValues()[0];
    for (let i = 0; i < userHeaders.length; i++) {
      if (!currentHeaders[i] || currentHeaders[i] === "") {
        sheet.getRange(1, i + 1).setValue(userHeaders[i]);
      }
    }
  }
  return sheet;
}

// FAST ROW FINDER (Replaces slow loops)
function findRowById_(sheet, id) {
  const tf = sheet.getRange("A:A").createTextFinder(id).matchEntireCell(true).findNext();
  return tf ? tf.getRow() : null;
}

function saveFilesToDrive(files, empName) {
  if (!files || files.length === 0) return "";
  try {
    const folderName = "FinalPay_Attachments";
    let folder, folders = DriveApp.getFoldersByName(folderName);
    if (folders.hasNext()) { folder = folders.next(); } else { folder = DriveApp.createFolder(folderName); }
    let links = [];
    files.forEach(file => {
      const decoded = Utilities.base64Decode(file.data.split(",")[1]);
      const blob = Utilities.newBlob(decoded, file.type, file.name);
      const newFile = folder.createFile(blob);
      links.push(newFile.getUrl());
    });
    return links.join(", ");
  } catch (e) { return "Error"; }
}

function getSheetData() {
  const sheet = getSheet("Data");
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const values = sheet.getRange(2, 1, lastRow - 1, 30).getValues();
  return values.map(row => ({
    id: row[0], name: row[1], dateHired: formatDate(row[2]), dateResigned: formatDate(row[3]),
    status: row[4], remarks: row[5], tin: row[6], dateReceived: formatDate(row[7]),
    personIncharge: row[8], dateReceivedSite: formatDate(row[9]), projectArea: row[10],
    dateReleased: formatDate(row[11]), dateReceivedHO: formatDate(row[12]),
    finalPayAmount: row[13], voucherNo: row[14], checkNo: row[15],
    computation: row[16], checkDate: formatDate(row[17]), checkAmount: row[18],
    attachments: row[19] || "", birthDate: formatDate(row[20]),
    accRemarks: row[21] || "", stageHistory: row[22] || "", hoRemarks: row[23] || "",
    hoApproveRemarks: row[24] || "",
    payrollDisapproveRemarks: row[25] || "",
    payrollApproveRemarks: row[26] || "",
    reviewerDisapproveRemarks: row[27] || "",
    reviewerApproveRemarks: row[28] || "",
    accDisapproveRemarks: row[29] || ""
  })).reverse();
}

function normalizeNamePart_(str) {
  return String(str || "").trim().replace(/\s+/g, " ").toUpperCase();
}

function parseLastFirstName_(fullName) {
  const raw = String(fullName || "").trim();
  const commaIdx = raw.indexOf(",");
  if (commaIdx === -1) return { lastName: "", firstName: "" };
  const lastName = normalizeNamePart_(raw.slice(0, commaIdx));
  const rest = raw.slice(commaIdx + 1);
  const pipeIdx = rest.indexOf("|");
  const firstSegment = pipeIdx === -1 ? rest : rest.slice(0, pipeIdx);
  const firstName = normalizeNamePart_(firstSegment);
  return { lastName: lastName, firstName: firstName };
}

function findDuplicateEmployeeRow_(sheet, lastName, firstName) {
  const normLast = normalizeNamePart_(lastName);
  const normFirst = normalizeNamePart_(firstName);
  if (!normLast || !normFirst) return null;
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return null;
  // Read Col B (Name) through Col K (Project Area): Col B = idx 0, Col E = idx 3, Col K = idx 9
  const rows = sheet.getRange(2, 2, lastRow - 1, 10).getValues();
  for (let i = 0; i < rows.length; i++) {
    const existingName = rows[i][0];
    const parsed = parseLastFirstName_(existingName);
    if (parsed.lastName === normLast && parsed.firstName === normFirst) {
      return {
        name: String(existingName || ""),
        status: String(rows[i][3] || ""),
        projectArea: String(rows[i][9] || "")
      };
    }
  }
  return null;
}

function addEmployee(data, user) {
  let lock = null;
  let hasLock = false;
  try {
    if (typeof LockService !== "undefined" && LockService && LockService.getScriptLock) {
      lock = LockService.getScriptLock();
      hasLock = lock.tryLock(10000);
      if (!hasLock) return "Error: Server is busy saving another record. Please try again.";
    }
    const parsed = parseLastFirstName_(data && data.name);
    if (!parsed.lastName || !parsed.firstName) {
      return "Error: First Name and Last Name are required.";
    }
    const dataSheet = getSheet("Data");
    const dup = findDuplicateEmployeeRow_(dataSheet, parsed.lastName, parsed.firstName);
    if (dup) {
      const displayName = dup.name.replace(/\s*\|\s*/g, " ");
      return "Error: Duplicate employee record already exists for " + displayName +
        " (Status: " + (dup.status || "Unknown") + ", Project: " + (dup.projectArea || "-") + ").";
    }

    const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
    const links = saveFilesToDrive(data.files, data.name);
    let stageHist = {};
    if (data.status === "HR Site") stageHist.siteReceived = data.dateReceivedSite || today;
    else stageHist.hoReceived = data.dateReceivedHO || today;

    getSheet("Data").appendRow([
      "ID-" + new Date().getTime(), data.name, data.dateHired, data.dateResigned, data.status,
      data.remarks, data.tin, "", data.personIncharge, data.dateReceivedSite || "",
      data.projectArea, "", data.dateReceivedHO || "", "", "", "", "", "", "", links,
      data.birthDate, "", JSON.stringify(stageHist), "", "", "", "", "", "", ""
    ]);
    logActivity(user, "Created New Entry: " + data.name.replace('|', ''));
    return "Success";
  } catch (e) { return "Error: " + e.message; }
  finally {
    if (hasLock && lock) lock.releaseLock();
  }
}

function updateStatus(id, newValue, user, hoRemarks, remarkUpdate) {
  const s = getSheet("Data");
  const row = findRowById_(s, id);
  if (!row) return;

  const prevStatus = s.getRange(row, 5).getValue();
  const isReturningFromCompleted = (prevStatus === 'Released' && newValue !== 'Released');
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
  s.getRange(row, 5).setValue(newValue);
  if (newValue === 'Released') s.getRange(row, 12).setValue(today);
  if (isReturningFromCompleted) s.getRange(row, 12).setValue("");
  if (newValue === 'Accounting') s.getRange(row, 8).setValue(today);

  const histCell = s.getRange(row, 23);
  let stageHist = {};
  try { if (histCell.getValue()) stageHist = JSON.parse(histCell.getValue()); } catch (e) { }
  if (isReturningFromCompleted) { delete stageHist.releasedDate; }

  if (newValue === 'Payroll') { stageHist.hoForwarded = stageHist.hoForwarded || today; stageHist.payrollReceived = stageHist.payrollReceived || today; }
  else if (newValue === 'For Approval') { stageHist.payrollForwarded = stageHist.payrollForwarded || today; stageHist.reviewerReceived = stageHist.reviewerReceived || today; }
  else if (newValue === 'Accounting') { stageHist.reviewerForwarded = stageHist.reviewerForwarded || today; stageHist.accountingReceived = stageHist.accountingReceived || today; }
  else if (newValue === 'HO Ready') {
    if (prevStatus === 'Site Ready') {
      stageHist.siteReturnedToHO = stageHist.siteReturnedToHO || today;
    } else {
      stageHist.accountingForwarded = stageHist.accountingForwarded || today;
      stageHist.hoReadyReceived = stageHist.hoReadyReceived || today;
    }
  }
  else if (newValue === 'Site Ready') { stageHist.hoFinalForwarded = stageHist.hoFinalForwarded || today; stageHist.siteFinalReceived = stageHist.siteFinalReceived || today; }
  else if (newValue === 'Accounting Ready') { stageHist.accountingReadyDate = stageHist.accountingReadyDate || today; }
  else if (newValue === 'Released') { stageHist.releasedDate = stageHist.releasedDate || today; }

  histCell.setValue(JSON.stringify(stageHist));

  const logParts = [];
  if (typeof hoRemarks === "string") {
    const cleanHoRem = hoRemarks.trim();
    s.getRange(row, 24).setValue(cleanHoRem);
    if (cleanHoRem) logParts.push("HO Remarks: " + cleanHoRem);
  }

  const remarkColMap = {
    accRemarks: { col: 22, label: "Accounting Remarks" },
    hoRemarks: { col: 24, label: "HO Remarks" },
    hoApproveRemarks: { col: 25, label: "HO Approve Remarks" },
    payrollDisapproveRemarks: { col: 26, label: "Payroll Disapprove Remarks" },
    payrollApproveRemarks: { col: 27, label: "Payroll Approve Remarks" },
    reviewerDisapproveRemarks: { col: 28, label: "Reviewer Disapprove Remarks" },
    reviewerApproveRemarks: { col: 29, label: "Reviewer Approve Remarks" },
    accDisapproveRemarks: { col: 30, label: "Accounting Disapprove Remarks" }
  };
  if (remarkUpdate && typeof remarkUpdate === "object" && remarkColMap[remarkUpdate.field] && typeof remarkUpdate.value === "string") {
    const meta = remarkColMap[remarkUpdate.field];
    const cleanVal = remarkUpdate.value.trim();
    s.getRange(row, meta.col).setValue(cleanVal);
    if (cleanVal) logParts.push(meta.label + ": " + cleanVal);
  }

  const empName = s.getRange(row, 2).getValue();
  const actionPrefix = isReturningFromCompleted ? "Returned from Completed: Moved " : "Status Update: Moved ";
  logActivity(user, actionPrefix + empName.replace('|', '') + " to " + newValue + (logParts.length ? " | " + logParts.join(" | ") : ""));
  return "Updated";
}

function forwardToHO(id, user) {
  const s = getSheet("Data");
  const row = findRowById_(s, id);
  if (!row) return;

  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
  s.getRange(row, 5).setValue("Pending");
  s.getRange(row, 13).setValue(today);

  const histCell = s.getRange(row, 23);
  let stageHist = {};
  try { if (histCell.getValue()) stageHist = JSON.parse(histCell.getValue()); } catch (e) { }
  stageHist.siteForwarded = stageHist.siteForwarded || today;
  stageHist.hoReceived = today;
  histCell.setValue(JSON.stringify(stageHist));

  logActivity(user, "Action: Forwarded " + s.getRange(row, 2).getValue().replace('|', '') + " to HO");
  return "Forwarded";
}

function updateEmployeeHRO(id, data, user) {
  const s = getSheet("Data");
  const row = findRowById_(s, id);
  if (!row) return;

  const currentLinksRaw = s.getRange(row, 20).getValue() || "";
  const existingList = String(currentLinksRaw).split(",").map(u => u.trim()).filter(Boolean);

  let uploadedList = [];
  if (data.files && data.files.length > 0) {
    const newLinksStr = saveFilesToDrive(data.files, data.name);
    if (newLinksStr === "Error") {
      return "Error: Failed to upload new attachments.";
    }
    uploadedList = String(newLinksStr).split(",").map(u => u.trim()).filter(Boolean);
  }
  const finalLinks = existingList.concat(uploadedList).join(", ");

  const updates = [
    [data.name, data.dateHired, data.dateResigned, s.getRange(row, 5).getValue(), data.remarks, data.tin, s.getRange(row, 8).getValue(), data.personIncharge, data.dateReceivedSite, data.projectArea, s.getRange(row, 12).getValue(), data.dateReceivedHO]
  ];

  // Batch update columns B through M (2 to 13)
  s.getRange(row, 2, 1, 12).setValues(updates);
  s.getRange(row, 20).setValue(finalLinks);
  s.getRange(row, 21).setValue(data.birthDate);

  logActivity(user, "Edited Full Record Details for: " + data.name.replace('|', ''));
  return "Updated";
}

function updateRemarks(id, rem, user) { const s = getSheet("Data"); const row = findRowById_(s, id); if (row) { s.getRange(row, 6).setValue(rem); logActivity(user, "Updated Remarks."); return "Saved"; } }
function updateAccountingRemarks(id, rem, user) { const s = getSheet("Data"); const row = findRowById_(s, id); if (row) { s.getRange(row, 22).setValue(rem); logActivity(user, "Updated Acc Remarks."); return "Saved"; } }
function updateComputation(id, comp, net, user) {
  const s = getSheet("Data");
  const row = findRowById_(s, id);
  if (row) {
    s.getRange(row, 17).setValue(comp);
    s.getRange(row, 14).setValue(net);
    let revLabel = "";
    try {
      const parsed = typeof comp === "string" ? JSON.parse(comp) : comp;
      const count = parsed && Array.isArray(parsed.history) ? parsed.history.length : 1;
      revLabel = " (#" + count + ")";
    } catch (e) {}
    logActivity(user, "Saved Computation" + revLabel + ".");
    return "Saved";
  }
}
function updatePayrollAmount(id, amt, user) { const s = getSheet("Data"); const row = findRowById_(s, id); if (row) { s.getRange(row, 14).setValue(amt); logActivity(user, "Updated Final Pay Amt."); return "Saved"; } }
function updateAccountingDetails(id, vch, chk, dt, amt, user) { const s = getSheet("Data"); const row = findRowById_(s, id); if (row) { s.getRange(row, 15).setValue(vch); s.getRange(row, 16).setValue(chk); s.getRange(row, 18).setValue(dt); s.getRange(row, 19).setValue(amt); logActivity(user, "Saved Acc Details."); return "Saved"; } }
function disapproveEmployee(id, rsn, user) {
  const s = getSheet("Data");
  const row = findRowById_(s, id);
  if (row) {
    const cleanRsn = (rsn || "").toString().trim();
    s.getRange(row, 5).setValue("Payroll");
    s.getRange(row, 28).setValue(cleanRsn);
    const empName = s.getRange(row, 2).getValue();
    logActivity(user, "Disapproved Record (Back to Payroll): " + (empName ? empName.replace('|', '') : id) + (cleanRsn ? " | Reviewer Disapprove Remarks: " + cleanRsn : ""));
    return "Success";
  }
}
function deleteEmployee(id, user) { const s = getSheet("Data"); const row = findRowById_(s, id); if (row) { logActivity(user, "Deleted Record."); s.deleteRow(row); return "Deleted"; } }

function isAdminUser(username) {
  if (!username) return false;
  const sheet = getSheet("Users");
  const lr = sheet.getLastRow();
  if (lr <= 1) return false;
  const maxCols = Math.max(7, sheet.getLastColumn());
  const d = sheet.getRange(2, 1, lr - 1, maxCols).getValues();
  for (let i = 0; i < d.length; i++) {
    if (d[i][0] && d[i][0].toString().toLowerCase().trim() === username.toString().toLowerCase().trim()) {
      const role = d[i][2] ? d[i][2].toString().trim().toLowerCase() : "";
      const status = d[i][5] ? d[i][5].toString().trim().toLowerCase() : "active";
      return (role === "admin" && status !== "inactive");
    }
  }
  return false;
}

function logActivity(u, action) { try { getSheet("Logs").appendRow([Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss"), u || "System", action]); } catch (e) { } }
function getActivityLogs(adminUser) { 
  if (!isAdminUser(adminUser)) return [];
  const s = getSheet("Logs"); 
  const lr = s.getLastRow(); 
  if (lr <= 1) return []; 
  return s.getRange(2, 1, lr - 1, 3).getValues().map(r => ({ time: r[0] instanceof Date ? Utilities.formatDate(r[0], Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss") : r[0].toString(), user: r[1].toString(), action: r[2].toString() })).reverse().slice(0, 100); 
}
function loginUser(u, p) {
  const sheet = getSheet("Users");
  const lr = sheet.getLastRow();
  if (lr <= 1) return { success: false, message: "No registered accounts." };
  const maxCols = Math.max(10, sheet.getLastColumn());
  const d = sheet.getRange(1, 1, lr, maxCols).getValues();
  const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");

  for (let i = 1; i < d.length; i++) {
    if (d[i][0] && d[i][0].toString().toLowerCase() === u.toLowerCase().trim() && d[i][1] && d[i][1].toString() === p) {
      const status = d[i][5] ? d[i][5].toString().trim() : "Active";
      if (status.toLowerCase() === "inactive") {
        logActivity(d[i][0], "Failed Login: Account is Inactive");
        return { success: false, message: "This account has been deactivated. Please contact an Administrator." };
      }
      
      // Update Last Login in column 8 (LastLogin)
      sheet.getRange(i + 1, 8).setValue(now);
      logActivity(d[i][0], "Logged In");

      return { 
        success: true, 
        role: d[i][2] ? d[i][2].toString() : "", 
        username: d[i][0] ? d[i][0].toString() : "",
        fullName: d[i][3] ? d[i][3].toString() : "",
        email: d[i][4] ? d[i][4].toString() : "",
        site: d[i][6] ? d[i][6].toString() : "",
        photoUrl: (d[i].length >= 10 && d[i][9]) ? d[i][9].toString() : ""
      };
    }
  }
  logActivity(u, "Failed Login Attempt");
  return { success: false, message: "Invalid username or password" };
}

function logoutUser(user) { 
  logActivity(user, "Logged Out"); 
  return true; 
}

function maskEmail_(email) {
  const clean = (email || "").toString().trim();
  const atIdx = clean.indexOf("@");
  if (atIdx <= 0) return "***";

  const local = clean.slice(0, atIdx);
  const domain = clean.slice(atIdx + 1);

  let maskedLocal;
  if (local.length <= 1) {
    maskedLocal = "*";
  } else if (local.length <= 4) {
    maskedLocal = local.charAt(0) + "*".repeat(local.length - 1);
  } else {
    maskedLocal = local.slice(0, 2) + "*".repeat(local.length - 2);
  }

  const dotIdx = domain.lastIndexOf(".");
  let maskedDomain;
  if (dotIdx <= 0) {
    maskedDomain = domain.length <= 1 ? "*" : domain.charAt(0) + "*".repeat(domain.length - 1);
  } else {
    const host = domain.slice(0, dotIdx);
    const tld = domain.slice(dotIdx);
    const maskedHost = host.length <= 1 ? "*" : host.charAt(0) + "*".repeat(host.length - 1);
    maskedDomain = maskedHost + tld;
  }

  return maskedLocal + "@" + maskedDomain;
}

function findUserRowForReset_(username) {
  const cleanUser = (username || "").toString().trim();
  const sheet = getSheet("Users");
  const lr = sheet.getLastRow();
  if (lr <= 1) {
    return { error: "No account found with that username." };
  }
  const maxCols = Math.max(6, sheet.getLastColumn());
  const rows = sheet.getRange(2, 1, lr - 1, maxCols).getValues();
  for (let i = 0; i < rows.length; i++) {
    const cellUser = rows[i][0] ? rows[i][0].toString().trim() : "";
    if (cellUser && cellUser.toLowerCase() === cleanUser.toLowerCase()) {
      const status = (rows[i][5] ? rows[i][5].toString().trim() : "Active").toLowerCase();
      if (status === "inactive") {
        return { error: "This account is inactive. Please contact an Administrator." };
      }
      const email = rows[i][4] ? rows[i][4].toString().trim() : "";
      if (!email || email.indexOf("@") <= 0) {
        return { error: "No email address is registered for this account. Please contact an Administrator to reset your password." };
      }
      return {
        sheet: sheet,
        rowIndex: i + 2,
        actualUsername: cellUser,
        email: email
      };
    }
  }
  return { error: "No account found with that username." };
}

function lookupAccountForReset(username) {
  const cleanUser = (username || "").toString().trim();
  if (!cleanUser) {
    return { success: false, message: "Please enter your username." };
  }
  const found = findUserRowForReset_(cleanUser);
  if (found.error) {
    return { success: false, message: found.error };
  }
  return {
    success: true,
    username: found.actualUsername,
    maskedEmail: maskEmail_(found.email)
  };
}

function verifyResetEmail(username, emailInput) {
  const cleanUser = (username || "").toString().trim();
  const cleanEmail = (emailInput || "").toString().trim();
  if (!cleanUser || !cleanEmail) {
    return { success: false, message: "Username and email address are required." };
  }

  const found = findUserRowForReset_(cleanUser);
  if (found.error) {
    return { success: false, message: found.error };
  }

  const cache = CacheService.getScriptCache();
  const attemptKey = "fp_attempts_" + found.actualUsername.toLowerCase();
  const attempts = parseInt(cache.get(attemptKey) || "0", 10);
  if (attempts >= 5) {
    return { success: false, message: "Too many incorrect attempts. Please try again in 10 minutes or contact an Administrator." };
  }

  if (cleanEmail.toLowerCase() !== found.email.toLowerCase()) {
    const nextAttempts = attempts + 1;
    cache.put(attemptKey, String(nextAttempts), 600);
    const remaining = Math.max(0, 5 - nextAttempts);
    logActivity(found.actualUsername, "Forgot Password: Incorrect email verification attempt (" + nextAttempts + "/5)");
    return {
      success: false,
      message: remaining > 0
        ? ("The email address does not match our records. " + remaining + " attempt(s) remaining.")
        : "Too many incorrect attempts. Please try again in 10 minutes or contact an Administrator."
    };
  }

  cache.remove(attemptKey);
  const token = Utilities.getUuid();
  cache.put("fp_token_" + token, JSON.stringify({ username: found.actualUsername }), 600);
  return {
    success: true,
    resetToken: token
  };
}

function resetPasswordWithToken(username, resetToken, newPassword) {
  const cleanUser = (username || "").toString().trim();
  const cleanToken = (resetToken || "").toString().trim();
  const cleanPass = (newPassword || "").toString();

  if (!cleanUser || !cleanToken) {
    return { success: false, message: "Invalid verification session. Please start over." };
  }
  if (!cleanPass.trim() || cleanPass.length < 4) {
    return { success: false, message: "New password must be at least 4 characters long." };
  }

  const cache = CacheService.getScriptCache();
  const tokenKey = "fp_token_" + cleanToken;
  const cachedPayload = cache.get(tokenKey);
  if (!cachedPayload) {
    return { success: false, message: "Your verification session has expired. Please start over." };
  }

  let parsed = null;
  try {
    parsed = JSON.parse(cachedPayload);
  } catch (e) {
    parsed = null;
  }
  if (!parsed || !parsed.username || parsed.username.toLowerCase() !== cleanUser.toLowerCase()) {
    return { success: false, message: "Invalid verification token. Please start over." };
  }

  const found = findUserRowForReset_(cleanUser);
  if (found.error) {
    return { success: false, message: found.error };
  }

  found.sheet.getRange(found.rowIndex, 2).setValue(cleanPass);
  cache.remove(tokenKey);
  logActivity(found.actualUsername, "Reset password via Forgot Password (email verified)");
  return {
    success: true,
    message: "Password updated successfully! You can now sign in with your new password."
  };
}

function registerUser(data, adminUser) {
  const actor = (typeof data === "object" && adminUser) ? adminUser : (arguments[3] || adminUser);
  if (!isAdminUser(actor)) return "Error: Unauthorized. Administrator privileges required.";
  try {
    const sheet = getSheet("Users");
    const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
    
    let u, p, r, fullName = "", email = "", site = "", status = "Active";
    if (typeof data === "object") {
      u = data.user ? data.user.trim() : "";
      p = data.pass ? data.pass.trim() : "";
      r = data.role || "Viewer";
      fullName = data.fullName ? data.fullName.trim() : "";
      email = data.email ? data.email.trim() : "";
      site = data.site ? data.site.trim() : "";
      status = data.status || "Active";
    } else {
      u = arguments[0] ? arguments[0].trim() : "";
      p = arguments[1] ? arguments[1].trim() : "";
      r = arguments[2] || "Viewer";
      adminUser = arguments[3];
    }
    
    if (!u || !p) return "Error: Username and password are required.";
    
    const values = sheet.getRange(1, 1, sheet.getLastRow(), 1).getValues();
    for (let i = 1; i < values.length; i++) {
      if (values[i][0] && values[i][0].toString().toLowerCase() === u.toLowerCase()) {
        return "Error: Username '" + u + "' already exists.";
      }
    }
    
    sheet.appendRow([u, p, r, fullName, email, status, site, "", today]);
    logActivity(actor || "Admin", "Registered Staff: " + u + " (" + r + (fullName ? " - " + fullName : "") + ")");
    return "Account successfully created for " + u + "!";
  } catch (e) {
    return "Error: " + e.message;
  }
}

function getAllUsers(adminUser) {
  if (!isAdminUser(adminUser)) return [];
  const sheet = getSheet("Users");
  const lr = sheet.getLastRow();
  if (lr <= 1) return [];
  const maxCols = Math.max(10, sheet.getLastColumn());
  const values = sheet.getRange(2, 1, lr - 1, maxCols).getValues();
  return values.map(row => ({
    user: row[0] ? row[0].toString() : "",
    pass: row[1] ? row[1].toString() : "",
    role: row[2] ? row[2].toString() : "",
    fullName: row[3] ? row[3].toString() : "",
    email: row[4] ? row[4].toString() : "",
    status: (row[5] && row[5].toString().trim()) ? row[5].toString().trim() : "Active",
    site: row[6] ? row[6].toString() : "",
    lastLogin: row[7] ? (row[7] instanceof Date ? Utilities.formatDate(row[7], Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm") : row[7].toString()) : "-",
    dateCreated: row[8] ? (row[8] instanceof Date ? Utilities.formatDate(row[8], Session.getScriptTimeZone(), "yyyy-MM-dd") : row[8].toString()) : "-",
    photoUrl: row[9] ? row[9].toString() : ""
  }));
}

function toggleUserStatus(u, newStatus, adminUser) {
  if (!isAdminUser(adminUser)) return "Error: Unauthorized. Administrator privileges required.";
  const s = getSheet("Users");
  const d = s.getDataRange().getValues();
  for (let i = 1; i < d.length; i++) {
    if (d[i][0] && d[i][0].toString() === u) {
      if (u.toLowerCase() === "admin" && newStatus === "Inactive") {
        return "Error: Cannot deactivate primary administrator account.";
      }
      s.getRange(i + 1, 6).setValue(newStatus);
      logActivity(adminUser || "Admin", "Status Change: " + u + " set to " + newStatus);
      return "Status updated to " + newStatus;
    }
  }
  return "User not found";
}

function updateUserPassword(u, p, adminUser) {
  if (!isAdminUser(adminUser)) return "Error: Unauthorized. Administrator privileges required.";
  const s = getSheet("Users");
  const d = s.getDataRange().getValues();
  for (let i = 1; i < d.length; i++) {
    if (d[i][0] && d[i][0].toString() === u) {
      s.getRange(i + 1, 2).setValue(p);
      logActivity(adminUser || "Admin", "Updated Password for user: " + u);
      return "Updated";
    }
  }
  return "User not found";
}

function updateFullUserDetails(u, data, adminUser) {
  if (!isAdminUser(adminUser)) return "Error: Unauthorized. Administrator privileges required.";
  const s = getSheet("Users");
  const d = s.getDataRange().getValues();
  for (let i = 1; i < d.length; i++) {
    if (d[i][0] && d[i][0].toString() === u) {
      if (data.pass) s.getRange(i + 1, 2).setValue(data.pass);
      if (data.role && (u.toLowerCase() !== "admin" || data.role === "Admin")) s.getRange(i + 1, 3).setValue(data.role);
      if (data.fullName !== undefined) s.getRange(i + 1, 4).setValue(data.fullName);
      if (data.email !== undefined) s.getRange(i + 1, 5).setValue(data.email);
      if (data.status && (u.toLowerCase() !== "admin" || data.status === "Active")) s.getRange(i + 1, 6).setValue(data.status);
      if (data.site !== undefined) s.getRange(i + 1, 7).setValue(data.site);
      logActivity(adminUser || "Admin", "Edited Details for user: " + u);
      return "Success";
    }
  }
  return "User not found";
}

function removeUser(u, adminUser) {
  if (!isAdminUser(adminUser)) return "Error: Unauthorized. Administrator privileges required.";
  if (u.toLowerCase() === "admin") return "Error: Cannot delete primary administrator.";
  const s = getSheet("Users");
  const d = s.getDataRange().getValues();
  for (let i = 1; i < d.length; i++) {
    if (d[i][0] === u) {
      s.deleteRow(i + 1);
      logActivity(adminUser || "Admin", "Deleted User Account: " + u);
      return "Deleted";
    }
  }
  return "User not found";
}

function saveAvatarToDrive(file, username) {
  if (!file || !file.data) return "";
  try {
    const folderName = "FinalPay_Avatars";
    let folder, folders = DriveApp.getFoldersByName(folderName);
    if (folders.hasNext()) {
      folder = folders.next();
    } else {
      folder = DriveApp.createFolder(folderName);
    }
    const cleanUser = (username || "user").replace(/[^a-zA-Z0-9_-]/g, "_");
    const ext = (file.name && file.name.includes(".")) ? file.name.substring(file.name.lastIndexOf(".")) : ".jpg";
    const fileName = "avatar_" + cleanUser + "_" + new Date().getTime() + ext;
    const base64Data = file.data.includes(",") ? file.data.split(",")[1] : file.data;
    const decoded = Utilities.base64Decode(base64Data);
    const mimeType = file.type || "image/jpeg";
    const blob = Utilities.newBlob(decoded, mimeType, fileName);
    const newFile = folder.createFile(blob);
    try {
      newFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch(shareErr) {
      console.warn("Could not set public sharing on avatar:", shareErr);
    }
    return "https://lh3.googleusercontent.com/d/" + newFile.getId();
  } catch(e) {
    console.error("Error saving avatar to Drive: ", e);
    return "";
  }
}

function getUserProfile(username) {
  if (!username) return null;
  const sheet = getSheet("Users");
  const lr = sheet.getLastRow();
  if (lr <= 1) return null;
  const maxCols = Math.max(10, sheet.getLastColumn());
  const d = sheet.getRange(2, 1, lr - 1, maxCols).getValues();
  for (let i = 0; i < d.length; i++) {
    if (d[i][0] && d[i][0].toString().toLowerCase() === username.toLowerCase().trim()) {
      return {
        username: d[i][0].toString(),
        role: d[i][2] ? d[i][2].toString() : "",
        fullName: d[i][3] ? d[i][3].toString() : "",
        email: d[i][4] ? d[i][4].toString() : "",
        status: d[i][5] ? d[i][5].toString() : "Active",
        site: d[i][6] ? d[i][6].toString() : "",
        lastLogin: d[i][7] ? (d[i][7] instanceof Date ? Utilities.formatDate(d[i][7], Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm") : d[i][7].toString()) : "-",
        dateCreated: d[i][8] ? (d[i][8] instanceof Date ? Utilities.formatDate(d[i][8], Session.getScriptTimeZone(), "yyyy-MM-dd") : d[i][8].toString()) : "-",
        photoUrl: (d[i].length >= 10 && d[i][9]) ? d[i][9].toString() : ""
      };
    }
  }
  return null;
}

function updateOwnProfile(username, data) {
  if (!username) return { success: false, message: "User session required." };
  const s = getSheet("Users");
  const d = s.getDataRange().getValues();
  for (let i = 1; i < d.length; i++) {
    if (d[i][0] && d[i][0].toString().toLowerCase() === username.toLowerCase().trim()) {
      if (data.pass) {
        if (data.currentPass) {
          if (d[i][1] && d[i][1].toString() !== data.currentPass) {
            return { success: false, message: "Current password does not match." };
          }
        }
        s.getRange(i + 1, 2).setValue(data.pass);
      }
      if (data.fullName !== undefined) s.getRange(i + 1, 4).setValue(data.fullName);
      if (data.email !== undefined) s.getRange(i + 1, 5).setValue(data.email);
      if (data.site !== undefined) s.getRange(i + 1, 7).setValue(data.site);

      let photoUrl = (d[i].length >= 10 && d[i][9]) ? d[i][9].toString() : "";
      if (data.photo && data.photo.data) {
        if (s.getLastColumn() < 10 || !s.getRange(1, 10).getValue()) {
          s.getRange(1, 10).setValue("Profile Picture");
        }
        const uploadedUrl = saveAvatarToDrive(data.photo, username);
        if (uploadedUrl) {
          photoUrl = uploadedUrl;
          s.getRange(i + 1, 10).setValue(photoUrl);
        }
      } else if (data.removePhoto) {
        photoUrl = "";
        s.getRange(i + 1, 10).setValue("");
      }
      
      logActivity(username, "Updated own profile details" + (data.pass ? " (including password)" : "") + (data.photo ? " (updated profile photo)" : ""));
      return { 
        success: true, 
        message: "Profile updated successfully!",
        fullName: data.fullName !== undefined ? data.fullName : (d[i][3] ? d[i][3].toString() : ""),
        email: data.email !== undefined ? data.email : (d[i][4] ? d[i][4].toString() : ""),
        site: data.site !== undefined ? data.site : (d[i][6] ? d[i][6].toString() : ""),
        photoUrl: photoUrl
      };
    }
  }
  return { success: false, message: "User account not found." };
}

function getAdminDashboardSummary(adminUser) {
  if (!isAdminUser(adminUser)) return null;
  const users = getAllUsers(adminUser) || [];
  const logs = getActivityLogs(adminUser) || [];
  const data = getSheetData() || [];

  const totalUsers = users.length;
  const activeUsers = users.filter(u => (u.status || 'Active').toLowerCase() === 'active').length;
  const inactiveUsers = totalUsers - activeUsers;

  const roleCounts = {
    'HR': 0,
    'HR Site': 0,
    'Payroll': 0,
    'Approval': 0,
    'Accounting': 0,
    'Admin': 0,
    'Viewer': 0
  };
  users.forEach(u => {
    const r = u.role || 'Other';
    roleCounts[r] = (roleCounts[r] || 0) + 1;
  });

  const totalRecords = data.length;
  const activeRecords = data.filter(d => d.status !== 'Released').length;
  const completedRecords = data.filter(d => d.status === 'Released').length;

  let totalDisbursed = 0;
  data.forEach(d => {
    if (d.status === 'Released') {
      const amt = parseFloat(d.checkAmount || d.finalPayAmount || 0);
      if (!isNaN(amt)) totalDisbursed += amt;
    }
  });

  const statusPipeline = {
    hrSite: data.filter(d => d.status === 'HR Site' || d.status === 'Site Ready').length,
    hrOffice: data.filter(d => d.status === 'Pending' || d.status === 'HO Ready').length,
    payroll: data.filter(d => d.status === 'Payroll').length,
    approval: data.filter(d => d.status === 'For Approval').length,
    accounting: data.filter(d => d.status === 'Accounting' || d.status === 'Accounting Ready').length,
    completed: completedRecords
  };

  // Aging & SLA Bottleneck calculations for active cases
  const today = new Date();
  today.setHours(0, 0, 0, 0);

  function getDaysPending(item) {
    const dateStr = item.dateReceivedHO || item.dateReceivedSite || item.dateResigned || item.dateReceived;
    if (!dateStr || dateStr === '-') return null;
    const parts = String(dateStr).split('-');
    if (parts.length === 3) {
      const d = new Date(parseInt(parts[0], 10), parseInt(parts[1], 10) - 1, parseInt(parts[2], 10));
      if (!isNaN(d.getTime())) {
        d.setHours(0, 0, 0, 0);
        const diff = Math.floor((today.getTime() - d.getTime()) / (1000 * 60 * 60 * 24));
        return diff >= 0 ? diff : 0;
      }
    }
    return null;
  }

  let slaOnTrack = 0; // <= 15 days
  let slaWarning = 0; // 16 - 30 days
  let slaOverdue = 0; // > 30 days
  const pendingCasesWithDays = [];

  data.forEach(d => {
    if (d.status !== 'Released') {
      const days = getDaysPending(d);
      if (days !== null) {
        if (days <= 15) slaOnTrack++;
        else if (days <= 30) slaWarning++;
        else slaOverdue++;

        pendingCasesWithDays.push({
          id: d.id,
          name: d.name ? d.name.replace(' | ', ' ') : '-',
          status: d.status || '-',
          projectArea: d.projectArea || 'Head Office',
          days: days
        });
      }
    }
  });

  pendingCasesWithDays.sort((a, b) => b.days - a.days);
  const oldestCases = pendingCasesWithDays.slice(0, 5);
  const totalActiveWithDays = slaOnTrack + slaWarning + slaOverdue;
  const slaComplianceRate = totalActiveWithDays > 0 ? Math.round(((slaOnTrack + slaWarning) / totalActiveWithDays) * 100) : 100;

  const agingSummary = {
    onTrack: slaOnTrack,
    warning: slaWarning,
    overdue: slaOverdue,
    totalWithDays: totalActiveWithDays,
    complianceRate: slaComplianceRate,
    oldestCases: oldestCases
  };

  return {
    totalUsers: totalUsers,
    activeUsers: activeUsers,
    inactiveUsers: inactiveUsers,
    roleCounts: roleCounts,
    totalRecords: totalRecords,
    activeRecords: activeRecords,
    completedRecords: completedRecords,
    totalDisbursed: totalDisbursed,
    statusPipeline: statusPipeline,
    agingSummary: agingSummary,
    recentLogs: logs.slice(0, 8),
    recentUsers: users.slice(0, 6)
  };
}

function formatDate(v) { if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), "yyyy-MM-dd"); return v || ""; }