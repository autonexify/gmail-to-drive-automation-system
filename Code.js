/*********************************************************
 ⚡ GMAIL → DRIVE AUTOMATION SYSTEM
*********************************************************/

/*********************************************************
 📌 GLOBAL CONFIG (IMPORTANT)
*********************************************************/

const SPREADSHEET_ID = "YOUR_SPREADSHEET_ID";
const DRIVE_FOLDER_ID = "YOUR_FOLDER_ID";


/*********************************************************
 📌 CONFIG LOADER
*********************************************************/

function getConfig() {

  const sheet = SpreadsheetApp
    .openById(SPREADSHEET_ID)
    .getSheetByName("Config");

  const data = sheet.getDataRange().getValues();
  const config = {};

  for (let i = 1; i < data.length; i++) {

    const key = data[i][0];
    let value = data[i][1];

    if (typeof value === "string") {
      value = value.toUpperCase() === "TRUE";
    }

    config[key] = value;
  }

  return config;
}


/*********************************************************
 📌 CUSTOM MENU
*********************************************************/

function onOpen() {

  SpreadsheetApp.getUi()
    .createMenu("⚡ Automation")
    .addItem("▶ Run Automation", "runAutomation")
    .addSeparator()
    .addItem("📊 Open Logs", "openLogs")
    .addItem("⚙ Open Config", "openConfig")
    .addToUi();
}


/*********************************************************
 📌 RUN WRAPPER
*********************************************************/

function runAutomation() {

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  ss.toast("Automation started...", "⚡ System", 5);

  const result = saveToDrive();

  ss.toast(
    `Done ✅ Saved: ${result.saved} | Skipped: ${result.skipped} | Failed: ${result.failed}`,
    "📊 Automation Report",
    10
  );
}


/*********************************************************
 📌 OPEN LOGS
*********************************************************/

function openLogs() {

  const sheet = SpreadsheetApp
    .openById(SPREADSHEET_ID)
    .getSheetByName("Logs");

  SpreadsheetApp.setActiveSheet(sheet);
}


/*********************************************************
 📌 OPEN CONFIG
*********************************************************/

function openConfig() {

  const sheet = SpreadsheetApp
    .openById(SPREADSHEET_ID)
    .getSheetByName("Config");

  SpreadsheetApp.setActiveSheet(sheet);
}


/*********************************************************
 📌 CHECK ALREADY PROCESSED
*********************************************************/

function isAlreadyProcessed(sheet, messageId) {

  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {

    if (data[i][6] === messageId) {
      return true;
    }
  }

  return false;
}


/*********************************************************
 📌 GENERATE FILE NAME
*********************************************************/

function generateFileName(message, file) {

  const date = Utilities.formatDate(
    new Date(),
    Session.getScriptTimeZone(),
    "yyyy-MM-dd"
  );

  const subject = message.getSubject()
    .replace(/[^a-zA-Z0-9]/g, "_");

  const sender = message.getFrom()
    .split("@")[0]
    .replace(/[^a-zA-Z0-9]/g, "_");

  const originalName = file.getName();

  return `${date}_${subject}_${sender}_${originalName}`;
}


/*********************************************************
 📌 DAILY FOLDER SYSTEM
*********************************************************/

function getTodayFolder(parentFolder) {

  const today = Utilities.formatDate(
    new Date(),
    Session.getScriptTimeZone(),
    "yyyy-MM-dd"
  );

  const folders = parentFolder.getFoldersByName(today);

  return folders.hasNext()
    ? folders.next()
    : parentFolder.createFolder(today);
}


/*********************************************************
 📌 LOG SYSTEM (SINGLE CLEAN VERSION)
*********************************************************/

function logToSheet(timestamp, subject, sender, fileName, status, message, messageId) {

  const sheet = SpreadsheetApp
    .openById(SPREADSHEET_ID)
    .getSheetByName("Logs");

  sheet.appendRow([
    timestamp,
    subject,
    sender,
    fileName,
    status,
    message,
    messageId
  ]);
}


/*********************************************************
 📌 MAIN AUTOMATION
*********************************************************/

function saveToDrive() {

  const config = getConfig();

  const RENAME_FILES = config["RENAME_FILES"];
  const FORCE_REPROCESS = config["FORCE_REPROCESS"];

  let savedCount = 0;
  let skippedCount = 0;
  let failedCount = 0;

  const threads = GmailApp.search("label:AutoSave");

  const parentFolder = DriveApp.getFolderById(DRIVE_FOLDER_ID);
  const folder = getTodayFolder(parentFolder);

  const sheet = SpreadsheetApp
    .openById(SPREADSHEET_ID)
    .getSheetByName("Logs");

  const autoSaveLabel = GmailApp.getUserLabelByName("AutoSave");
  const successLabel = GmailApp.getUserLabelByName("Successful");


  /*******************************************************
   PROCESS THREADS
  *******************************************************/

  threads.forEach(thread => {

    const messages = thread.getMessages();

    messages.forEach(message => {

      const messageId = message.getId();

      // 🚫 Skip if already processed
      if (!FORCE_REPROCESS && isAlreadyProcessed(sheet, messageId)) {

        skippedCount++;
        return;
      }

      const attachments = message.getAttachments();

      attachments.forEach(file => {

        let fileName = RENAME_FILES
          ? generateFileName(message, file)
          : file.getName();

        try {

          if (folder.getFilesByName(fileName).hasNext()) {

            skippedCount++;

            logToSheet(
              new Date(),
              message.getSubject(),
              message.getFrom(),
              fileName,
              "Skipped",
              "Duplicate file already exists",
              messageId
            );

          } else {

            const newFile = folder.createFile(file);
            newFile.setName(fileName);

            savedCount++;

            logToSheet(
              new Date(),
              message.getSubject(),
              message.getFrom(),
              fileName,
              "Saved",
              "File saved successfully",
              messageId
            );
          }

        } catch (error) {

          failedCount++;

          logToSheet(
            new Date(),
            message.getSubject(),
            message.getFrom(),
            fileName,
            "Failed",
            error.message,
            messageId
          );
        }
      });
    });

    // ✅ Label update
    thread.removeLabel(autoSaveLabel);
    thread.addLabel(successLabel);

  });

  return {
    saved: savedCount,
    skipped: skippedCount,
    failed: failedCount
  };
}