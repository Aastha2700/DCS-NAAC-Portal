// SHEET IDs 
var SYSTEM_DB_ID = "1ivSNY-zIfGLa953jUhCdChB-HMqVTMpC4tWJOI0jN5s";       
var AQAR_DB_ID = "1fTOlBqFlUoKTqW-URjwh_y04yxxlvGmdsLHT9xAs7qw";           
var EXT_PROFILE_DB_ID = "1GXOiK9eyYuQy7G5a_zaQ7vGQrA2A-T_4Y5sc3Shj_90"; 

// GOOGLE DOC IDs  
var WORD_DOCS = {
  "AAR - Part 1": "17OOrKm9Y6hAQ7ji4ZhVTDvpduqNwwthVjl09ege3FUU",
  "AAR - Part 2": "1EVZzA0Rw6bAlsqzbIJmhawB7MmUz8dZbesVnFYQCwsQ",
  "Annual Report (English)": "1pm6RM4ENbfo7v-VTIygCEG8d1op_tKtxZ6K4w1b5Cw8",
  "Annual Report (Punjabi)": "1Ol4RIx0w1LZTVHbSsRRnH_6aINaEINWkXVVKA2m95S8",
  "Annexure I - Part 1": "1D6Um17RUDjTeYJthTQtjoG24uuhapm7sNSsRlgAq4GQ",
  "Annexure II- Part 1": "1jNsGCxU4JbGvkhZgAKiE75-I7V78o1akyO-np8VoPGM"
};

//  SECURITY FUNCTION
function hashPassword(plainTextPassword) {
  var rawHash = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, plainTextPassword);
  var txtHash = '';
  for (var i = 0; i < rawHash.length; i++) {
    var hashVal = rawHash[i];
    if (hashVal < 0) {
      hashVal += 256;
    }
    if (hashVal.toString(16).length == 1) {
      txtHash += '0';
    }
    txtHash += hashVal.toString(16);
  }
  return txtHash; 
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
      .setTitle('PUP NAAC Portal')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function RUN_ONCE_TO_LOCK_EVERYTHING() {
  var adminEmail = Session.getEffectiveUser().getEmail();
  
  var aqarSS = SpreadsheetApp.openById(AQAR_DB_ID);
  var aqarSheets = aqarSS.getSheets();
  for (var i = 0; i < aqarSheets.length; i++) {
    var prot = aqarSheets[i].getProtections(SpreadsheetApp.ProtectionType.SHEET)[0];
    if (!prot) prot = aqarSheets[i].protect().setDescription('System Locked');
    prot.removeEditors(prot.getEditors());
    prot.addEditor(adminEmail);
  }
  
  var extSS = SpreadsheetApp.openById(EXT_PROFILE_DB_ID);
  var extSheets = extSS.getSheets();
  for (var j = 0; j < extSheets.length; j++) {
    var prot2 = extSheets[j].getProtections(SpreadsheetApp.ProtectionType.SHEET)[0];
    if (!prot2) prot2 = extSheets[j].protect().setDescription('System Locked');
    prot2.removeEditors(prot2.getEditors());
    prot2.addEditor(adminEmail);
  }
}

function getDownloadLinks() {
  return {
    aqar: "https://docs.google.com/spreadsheets/d/" + AQAR_DB_ID + "/export?format=xlsx",
    ext: "https://docs.google.com/spreadsheets/d/" + EXT_PROFILE_DB_ID + "/export?format=xlsx"
  };
}

function getWordDocLinks() {
  var links = {};
  for (var key in WORD_DOCS) {
    links[key] = {
      live: "https://docs.google.com/document/d/" + WORD_DOCS[key] + "/edit",
      download: "https://docs.google.com/document/d/" + WORD_DOCS[key] + "/export?format=doc"
    };
  }
  return links;
}

function getUsers() {
  var ss = SpreadsheetApp.openById(SYSTEM_DB_ID);
  var userSheet = ss.getSheetByName("Users");
  var users = [];
  if (userSheet) {
    var data = userSheet.getDataRange().getValues();
    for (var j = 1; j < data.length; j++) { 
      if(data[j][1] && data[j][1] !== "") users.push({ name: data[j][0], email: data[j][1], role: data[j][2] });
    }
  }
  return users;
}

function getModulesByFile(fileType) {
  if (fileType === "Word Documents") return Object.keys(WORD_DOCS);
  
  var targetId = (fileType === "AQAR") ? AQAR_DB_ID : EXT_PROFILE_DB_ID;
  var ss = SpreadsheetApp.openById(targetId);
  var sheets = ss.getSheets();
  var moduleNames = [];
  for (var i = 0; i < sheets.length; i++) {
    var name = sheets[i].getName();
    if (name !== "Permissions" && name !== "Users") moduleNames.push(name);
  }
  return moduleNames;
}

function createUser(name, email, role, initialPassword) {
  var ss = SpreadsheetApp.openById(SYSTEM_DB_ID);
  var userSheet = ss.getSheetByName("Users");
  if (!userSheet) {
    userSheet = ss.insertSheet("Users");
    userSheet.appendRow(["Name", "Email", "Role", "Date Added", "Password", "OTP"]);
  }
  
  // HASH THE INITIAL PASSWORD BEFORE SAVING
  var hashedPassword = hashPassword(initialPassword);
  userSheet.appendRow([name, email, role, new Date(), hashedPassword, ""]);
  
  return name + " added successfully!";
}

function assignModulesBulk(emails, modules, fileType) {
  var ss = SpreadsheetApp.openById(SYSTEM_DB_ID);
  var permissionSheet = ss.getSheetByName("Permissions");
  
  if (!permissionSheet) {
    permissionSheet = ss.insertSheet("Permissions");
    permissionSheet.appendRow(["Faculty Email", "File Type", "Assigned Module", "Status", "Date Assigned"]); 
  }
  
  for (var i = 0; i < emails.length; i++) {
    for (var j = 0; j < modules.length; j++) {
      permissionSheet.appendRow([emails[i], fileType, modules[j], "Assigned", new Date()]);
    }
  }

  if (fileType === "Word Documents") {
    for (var w = 0; w < modules.length; w++) {
      var docId = WORD_DOCS[modules[w]];
      if (docId) {
        var file = DriveApp.getFileById(docId);
        for (var e = 0; e < emails.length; e++) file.addEditor(emails[e]);
      }
    }
  } else {
    var targetId = (fileType === "AQAR") ? AQAR_DB_ID : EXT_PROFILE_DB_ID;
    var targetSS = SpreadsheetApp.openById(targetId);
    targetSS.addEditors(emails); 

    for (var m = 0; m < modules.length; m++) {
      var sheetToUnlock = targetSS.getSheetByName(modules[m]);
      if (sheetToUnlock) {
        var prot = sheetToUnlock.getProtections(SpreadsheetApp.ProtectionType.SHEET)[0];
        if (!prot) {
          prot = sheetToUnlock.protect().setDescription('System Locked');
          prot.removeEditors(prot.getEditors());
          prot.addEditor(Session.getEffectiveUser().getEmail());
        }
        prot.addEditors(emails); 
      }
    }
  }

  var portalUrl = ScriptApp.getService().getUrl(); 
  for (var e2 = 0; e2 < emails.length; e2++) {
    var subject = "NAAC Portal: New Data Entry Modules Assigned";
    var body = "Hello,\n\nYou have been securely assigned new NAAC modules to complete.\n\n" +
               "File: " + fileType + "\nModules Assigned: " + modules.join(", ") + "\n\n" +
               "Please log in to the NAAC Portal:\n" + portalUrl + "\n\nThank you,\nNAAC Admin";
    MailApp.sendEmail(emails[e2], subject, body);
  }
  return "Assigned successfully! Modules unlocked and notification emails sent.";
}

function authenticateFaculty(email, password) {
  var ss = SpreadsheetApp.openById(SYSTEM_DB_ID);
  var userSheet = ss.getSheetByName("Users");
  var userExists = false; var passwordMatches = false; var userName = "";

  if (userSheet) {
    var data = userSheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][1].toString().toLowerCase() === email.toLowerCase()) { 
        userExists = true; 
        
        //  HASH THE INPUT PASSWORD AND COMPARE WITH THE SAVED HASH
        var hashedInput = hashPassword(password);
        if (data[i][4].toString() === hashedInput) { 
          passwordMatches = true; 
          userName = data[i][0]; 
        }
        break; 
      }
    }
  }
  if (!userExists) throw new Error("Account not found. Please contact Admin.");
  if (!passwordMatches) throw new Error("Incorrect Password.");

  var permSheet = ss.getSheetByName("Permissions");
  var assignments = [];
  if (permSheet) {
    var pData = permSheet.getDataRange().getValues();
    for (var j = 1; j < pData.length; j++) {
      if (pData[j][0].toString().toLowerCase() === email.toLowerCase()) {
        assignments.push({ fileType: pData[j][1], module: pData[j][2] }); 
      }
    }
  }
  return { name: userName, email: email, assignments: assignments };
}

function sendPasswordResetOTP(email) {
  var ss = SpreadsheetApp.openById(SYSTEM_DB_ID);
  var userSheet = ss.getSheetByName("Users");
  var data = userSheet.getDataRange().getValues();
  var userRow = -1;

  for (var i = 1; i < data.length; i++) {
    if (data[i][1].toString().toLowerCase() === email.toLowerCase()) { userRow = i + 1; break; }
  }
  if (userRow === -1) throw new Error("Email not found in our system.");

  var otp = Math.floor(100000 + Math.random() * 900000).toString();
  userSheet.getRange(userRow, 6).setValue(otp);

  MailApp.sendEmail(email, "NAAC Portal: Password Reset Code", "Your 6-digit verification code is: " + otp);
  return "A 6-digit code has been sent to your email!";
}

function resetPasswordWithOTP(email, otp, newPassword) {
  var ss = SpreadsheetApp.openById(SYSTEM_DB_ID);
  var userSheet = ss.getSheetByName("Users");
  var data = userSheet.getDataRange().getValues();
  var userRow = -1;

  for (var i = 1; i < data.length; i++) {
    if (data[i][1].toString().toLowerCase() === email.toLowerCase()) { 
      userRow = i + 1; 
      if (data[i][5].toString() !== otp.toString()) throw new Error("Invalid or expired OTP code.");
      break; 
    }
  }
  if (userRow === -1) throw new Error("Email not found.");

  // HASH THE NEW PASSWORD BEFORE SAVING AND CLEAR THE OTP
  var hashedPassword = hashPassword(newPassword);
  userSheet.getRange(userRow, 5).setValue(hashedPassword);
  userSheet.getRange(userRow, 6).setValue(""); 
  
  return "Password successfully changed! You can now log in.";
}

function getModuleDirectUrl(fileType, moduleName) {
  if (fileType === "Word Documents") {
    var docId = WORD_DOCS[moduleName];
    if (!docId) throw new Error("Document ID not found.");
    return "https://docs.google.com/document/d/" + docId + "/edit";
  }
  var targetId = (fileType === "AQAR") ? AQAR_DB_ID : EXT_PROFILE_DB_ID;
  var ss = SpreadsheetApp.openById(targetId);
  var sheet = ss.getSheetByName(moduleName);
  if (!sheet) throw new Error("Could not find the sheet for Module " + moduleName);
  return "https://docs.google.com/spreadsheets/d/" + targetId + "/edit#gid=" + sheet.getSheetId();
}

function getMasterSheetUrl(fileType) {
  var targetId = (fileType === "AQAR") ? AQAR_DB_ID : EXT_PROFILE_DB_ID;
  return "https://docs.google.com/spreadsheets/d/" + targetId + "/edit?rm=minimal";
}

// DIGITAL ARCHIVE FUNCTIONS
function uploadToArchive(dataURI, filename, year) {
  // 1. Find or create master "NAAC_Archives" folder
  var folders = DriveApp.getFoldersByName("NAAC_Archives");
  var masterFolder = folders.hasNext() ? folders.next() : DriveApp.createFolder("NAAC_Archives");
  
  // 2. Find or create the Year subfolder
  var yearFolders = masterFolder.getFoldersByName(year);
  var yearFolder = yearFolders.hasNext() ? yearFolders.next() : masterFolder.createFolder(year);
  
  // 3. Decode base64 and create file
  var splitBase = dataURI.split(',');
  var type = splitBase[0].split(';')[0].replace('data:', '');
  var byteCharacters = Utilities.base64Decode(splitBase[1]);
  var blob = Utilities.newBlob(byteCharacters, type, filename);
  var newFile = yearFolder.createFile(blob);
  
  // 4. Log to Database
  var ss = SpreadsheetApp.openById(SYSTEM_DB_ID);
  var archiveSheet = ss.getSheetByName("Archives");
  if (!archiveSheet) {
    archiveSheet = ss.insertSheet("Archives");
    archiveSheet.appendRow(["Year", "Filename", "URL", "Date Uploaded"]);
  }
  archiveSheet.appendRow([year, filename, newFile.getUrl(), new Date()]);
  
  return "Successfully archived into " + year + " folder!";
}

function getArchivedFiles(year) {
  var ss = SpreadsheetApp.openById(SYSTEM_DB_ID);
  var archiveSheet = ss.getSheetByName("Archives");
  if (!archiveSheet) return [];
  
  var data = archiveSheet.getDataRange().getValues();
  var results = [];
  for (var i = 1; i < data.length; i++) {
    if (data[i][0].toString() === year.toString()) {
      results.push({ name: data[i][1], url: data[i][2] });
    }
  }
  return results;
}