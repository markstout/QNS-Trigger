/**
 * Quick Notes Suite - Trigger Code
 * Copyright 2026 Mark A. Stout
 * Last Updated : 6-2-2026
 * see https://markstouttech.com/Capit.html
 * * @fileoverview Google App Script functions for the QuickNoteSuite Trigger Handler.
 * This script is intended to be a separate project from the main web app.
 * Its sole purpose is to run background tasks based on time-driven triggers.
 *
 * To use this script:
 * 1. Create a new, standalone Apps Script project or a script bound to a spreadsheet.
 * 2. Paste this entire code into the Code.gs file.
 * 3. After a user has completed the web app setup, run the `setupTriggers` 
 * function MANUALLY from the script editor ONCE for that user's account.
 */


// --- GLOBAL CONSTANTS ---
const DATABASE_URL = "postgresql://neondb_owner:npg_B7mS0rgpIXet@ep-empty-brook-apxs2s3a-pooler.c-7.us-east-1.aws.neon.tech/neondb?sslmode=require&channel_binding=require";
const PREFERENCE_FILE_NAME = 'QuickNoteSuitePreferences-Do-not-Delete-or-Edit';
const PREFERENCE_PARENT_FOLDER_NAME = 'Notes2';
const PREFERENCE_SUB_FOLDER_NAME = 'System Files - DO NOT DELETE OR EDIT';
const PREFERENCE_SPREADSHEET_NAME = 'CapIt-Configuration';
const PREFERENCE_SHEET_TAB_NAME = 'Config';
const DB_ENV_FILE_NAME = 'db.env';
const TASKS_CALENDAR_SPREADSHEET_NAME = 'CapIt-Tasks-And-Calendar';
const COMPLETED_ARCHIVE_SPREADSHEET_NAME = 'Completed Tasks and Events';
const TASKS_SHEET_TAB_NAME = 'Tasks';
const CALENDAR_EVENTS_SHEET_TAB_NAME = 'Calendar Events';
const CONTACTS_SHEET_TAB_NAME = 'Contacts';
const LOG_FILES_SHEET_TAB_NAME = 'Log Files';


/**
 * Parses a standard PostgreSQL or MySQL database connection URL.
 * Example: postgresql://user:pass@host:port/dbname?sslmode=require
 */
function parseDbUrl(url) {
  if (!url || typeof url !== 'string') return null;
  let cleanUrl = url.trim();
  // Strip enclosing quotes if present
  if ((cleanUrl.startsWith('"') && cleanUrl.endsWith('"')) || (cleanUrl.startsWith("'") && cleanUrl.endsWith("'"))) {
    cleanUrl = cleanUrl.substring(1, cleanUrl.length - 1).trim();
  }


  // Regex handles: protocol://user:password@host[:port]/database[?query]
  const match = cleanUrl.match(/^(?:([^:]+):\/\/)?(?:([^:]+)(?::([^@]*))?@)?([^:\/?#]+)(?::(\d+))?(?:\/([^?#]*))?(?:\?(.*))?$/);
  if (!match) return null;


  const protocol = match[1] || 'postgresql';
  const user = match[2] ? decodeURIComponent(match[2]) : '';
  const password = match[3] ? decodeURIComponent(match[3]) : '';
  const host = match[4] || '';
  const port = match[5] || (protocol.toLowerCase().includes('postgres') ? '5432' : '3306');
  const database = match[6] || '';
  const queryStr = match[7] || '';


  return {
    protocol: protocol,
    user: user,
    password: password,
    host: host,
    port: parseInt(port, 10),
    database: database,
    query: queryStr,
    fullUrl: cleanUrl
  };
}


/**
 * Extracts DATABASE_URL from file text content.
 */
function extractDatabaseUrlFromText(content) {
  if (!content) return null;
  const lines = content.split(/\r?\n/);
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i].trim();
    if (line.startsWith('#') || !line) continue;
    if (line.startsWith('DATABASE_URL=')) {
      let val = line.substring('DATABASE_URL='.length).trim();
      if ((val.startsWith('"') && val.endsWith('"')) || (val.startsWith("'") && val.endsWith("'"))) {
        val = val.substring(1, val.length - 1).trim();
      }
      if (val) return val;
    }
  }
  // Fallback: check if the entire content is a database URL
  const trimmed = content.trim();
  if (trimmed.startsWith('postgres://') || trimmed.startsWith('postgresql://') || trimmed.startsWith('mysql://')) {
    return trimmed;
  }
  return null;
}


/**
 * Retrieves the database configuration from:
 * 1. Script Properties (DATABASE_URL)
 * 2. db.env file in Google Drive (search globally, in System Files, Notes folder, or root)
 * 3. Configuration Spreadsheet (DATABASE_URL key)
 */
function getDbConfig() {
  let dbUrl = null;


  // 0. Hardcoded DATABASE_URL constant at top of script
  if (typeof DATABASE_URL !== 'undefined' && DATABASE_URL && DATABASE_URL.trim() !== '') {
    dbUrl = DATABASE_URL;
  }


  // 1. Script Properties
  if (!dbUrl) {
    try {
      const scriptProps = PropertiesService.getScriptProperties();
      dbUrl = scriptProps.getProperty('DATABASE_URL');
      if (dbUrl) {
        Logger.log("Found DATABASE_URL in Script Properties.");
      }
    } catch (e) {
      Logger.log("Could not check Script Properties for DATABASE_URL: " + e.toString());
    }
  }


  // 2. Search Google Drive for db.env (and variations like db.env.txt)
  if (!dbUrl) {
    try {
      const candidateNames = [DB_ENV_FILE_NAME, "db.env.txt", ".env"];
      for (let n = 0; n < candidateNames.length && !dbUrl; n++) {
        const files = DriveApp.getFilesByName(candidateNames[n]);
        while (files.hasNext()) {
          const file = files.next();
          try {
            const content = file.getBlob().getDataAsString();
            const extracted = extractDatabaseUrlFromText(content);
            if (extracted) {
              dbUrl = extracted;
              Logger.log(`Found DATABASE_URL in Drive file "${file.getName()}".`);
              break;
            }
          } catch (fileErr) {
            Logger.log(`Error reading file "${file.getName()}": ${fileErr.toString()}`);
          }
        }
      }


      // If still not found, check inside the System Files folder specifically
      if (!dbUrl) {
        const sysFolders = DriveApp.getFoldersByName(PREFERENCE_SUB_FOLDER_NAME);
        while (sysFolders.hasNext() && !dbUrl) {
          const folder = sysFolders.next();
          for (let n = 0; n < candidateNames.length && !dbUrl; n++) {
            const folderFiles = folder.getFilesByName(candidateNames[n]);
            while (folderFiles.hasNext()) {
              const file = folderFiles.next();
              const content = file.getBlob().getDataAsString();
              const extracted = extractDatabaseUrlFromText(content);
              if (extracted) {
                dbUrl = extracted;
                Logger.log(`Found DATABASE_URL in folder "${PREFERENCE_SUB_FOLDER_NAME}" -> "${file.getName()}".`);
                break;
              }
            }
          }
        }
      }


      // Also check if searchFiles finds any file titled db.env not trashed
      if (!dbUrl) {
        const searchIter = DriveApp.searchFiles("title = 'db.env' and trashed = false");
        while (searchIter.hasNext()) {
          const file = searchIter.next();
          const content = file.getBlob().getDataAsString();
          const extracted = extractDatabaseUrlFromText(content);
          if (extracted) {
            dbUrl = extracted;
            Logger.log(`Found DATABASE_URL via Drive searchFiles for "${file.getName()}".`);
            break;
          }
        }
      }
    } catch (e) {
      Logger.log("Error searching Drive for db.env: " + e.toString());
    }
  }


  // 3. Fallback to loaded preferences sheet
  if (!dbUrl) {
    try {
      const prefs = loadPreferences();
      if (prefs && (prefs.databaseUrl || prefs.DATABASE_URL || prefs.database_url)) {
        dbUrl = prefs.databaseUrl || prefs.DATABASE_URL || prefs.database_url;
        Logger.log("Found DATABASE_URL in Configuration sheet preferences.");
      }
    } catch (e) {
      Logger.log("Error checking preferences for DATABASE_URL: " + e.toString());
    }
  }


  if (!dbUrl) {
    return null;
  }


  return parseDbUrl(dbUrl);
}


/**
 * Obtains a JDBC Connection using Google Apps Script's native Jdbc service.
 */
function getDbConnection(dbConfig) {
  if (!dbConfig) throw new Error("No database configuration provided.");


  const isPostgres = dbConfig.protocol.toLowerCase().includes('postgres');
  let jdbcUrl = "";


  if (isPostgres) {
    // Google Apps Script Jdbc connects via standard JDBC URL without client SSL query params (sslmode, channel_binding)
    jdbcUrl = `jdbc:postgresql://${dbConfig.host}:${dbConfig.port}/${dbConfig.database}`;
  } else {
    jdbcUrl = `jdbc:mysql://${dbConfig.host}:${dbConfig.port}/${dbConfig.database}`;
  }


  return Jdbc.getConnection(jdbcUrl, dbConfig.user, dbConfig.password);
}


// --- MASTER SETUP FUNCTION ---


/**
 * Deletes all existing triggers for this project and creates new ones.
 * This function should be run manually once after the web app setup is complete.
 */
function setupTriggers() {
  const ui = SpreadsheetApp.getUi(); // Assumes this is run from a spreadsheet


  // Safety Check: Do not run if the user hasn't completed the web app setup.
  if (!checkPreferencesFileExists()) {
    ui.alert("Preferences file not found. Please complete the web app setup before creating triggers. Aborting.");
    return;
  }


  const removedCount = deleteAllTriggers();
  ui.alert(`${removedCount} existing trigger(s) have been deleted. Press OK to regenerate the triggers with updated versions.`);


  let createdCount = 0;


  const triggerFunctions = [
    'triggered_processEmailsToDoc',
    'triggered_convertTextNotesToDoc',
    'triggered_MoveKeepNotes'
  ];


  triggerFunctions.forEach(function(functionName) {
    try {
      ScriptApp.newTrigger(functionName)
        .timeBased()
        .everyMinutes(5)
        .withFailureNotificationFrequency(ScriptApp.FailureNotificationFrequency.HOURLY)
        .create();
      Logger.log(`Successfully created 5-minute trigger for ${functionName} with hourly error notifications.`);
      createdCount++;
    } catch (e) {
      Logger.log(`Warning: Could not set failure notification frequency for ${functionName}. Error: ${e.message}. Creating trigger without notification setting.`);
      ScriptApp.newTrigger(functionName)
        .timeBased()
        .everyMinutes(5)
        .create();
      Logger.log(`Successfully created 5-minute trigger for ${functionName} (without error notifications).`);
      createdCount++;
    }
  });


  const fifteenMinuteTriggers = [
    'triggered_syncCalendar',
    'triggered_synctasks'
  ];


  fifteenMinuteTriggers.forEach(function(functionName) {
    try {
      ScriptApp.newTrigger(functionName)
        .timeBased()
        .everyMinutes(15)
        .withFailureNotificationFrequency(ScriptApp.FailureNotificationFrequency.HOURLY)
        .create();
      Logger.log(`Successfully created 15-minute trigger for ${functionName} with hourly error notifications.`);
      createdCount++;
    } catch (e) {
      Logger.log(`Warning: Could not set failure notification frequency for ${functionName}. Error: ${e.message}. Creating trigger without notification setting.`);
      ScriptApp.newTrigger(functionName)
        .timeBased()
        .everyMinutes(15)
        .create();
      Logger.log(`Successfully created 15-minute trigger for ${functionName} (without error notifications).`);
      createdCount++;
    }
  });


  try {
    ScriptApp.newTrigger('triggered_makeTagIndex')
      .timeBased()
      .everyDays(1)
      .atHour(3)
      .nearMinute(0)
      .withFailureNotificationFrequency(ScriptApp.FailureNotificationFrequency.HOURLY)
      .create();
    Logger.log(`Successfully created daily 3 AM to 4 AM trigger for triggered_makeTagIndex with hourly error notifications.`);
    createdCount++;
  } catch (e) {
    Logger.log(`Warning: Could not set failure notification frequency for triggered_makeTagIndex. Error: ${e.message}. Creating trigger without notification setting.`);
    ScriptApp.newTrigger('triggered_makeTagIndex')
      .timeBased()
      .everyDays(1)
      .atHour(3)
      .nearMinute(0)
      .create();
    Logger.log(`Successfully created daily 3 AM to 4 AM trigger for triggered_makeTagIndex (without error notifications).`);
    createdCount++;
  }


  try {
    ScriptApp.newTrigger('triggered_dailyReport')
      .timeBased()
      .everyDays(1)
      .atHour(3)
      .nearMinute(0)
      .withFailureNotificationFrequency(ScriptApp.FailureNotificationFrequency.HOURLY)
      .create();
    Logger.log(`Successfully created daily 3 AM to 4 AM trigger for triggered_dailyReport with hourly error notifications.`);
    createdCount++;
  } catch (e) {
    Logger.log(`Warning: Could not set failure notification frequency for triggered_dailyReport. Error: ${e.message}. Creating trigger without notification setting.`);
    ScriptApp.newTrigger('triggered_dailyReport')
      .timeBased()
      .everyDays(1)
      .atHour(3)
      .nearMinute(0)
      .create();
    Logger.log(`Successfully created daily 3 AM to 4 AM trigger for triggered_dailyReport (without error notifications).`);
    createdCount++;
  }


  try {
    ScriptApp.newTrigger('triggered_backupSetupFiles')
      .timeBased()
      .everyDays(1)
      .atHour(3)
      .nearMinute(0)
      .withFailureNotificationFrequency(ScriptApp.FailureNotificationFrequency.HOURLY)
      .create();
    Logger.log(`Successfully created daily 3 AM to 4 AM trigger for triggered_backupSetupFiles with hourly error notifications.`);
    createdCount++;
  } catch (e) {
    Logger.log(`Warning: Could not set failure notification frequency for triggered_backupSetupFiles. Error: ${e.message}. Creating trigger without notification setting.`);
    ScriptApp.newTrigger('triggered_backupSetupFiles')
      .timeBased()
      .everyDays(1)
      .atHour(3)
      .nearMinute(0)
      .create();
    Logger.log(`Successfully created daily 3 AM to 4 AM trigger for triggered_backupSetupFiles (without error notifications).`);
    createdCount++;
  }


  try {
    ScriptApp.newTrigger('triggered_todays_plan')
      .timeBased()
      .everyDays(1)
      .atHour(5)
      .nearMinute(0)
      .withFailureNotificationFrequency(ScriptApp.FailureNotificationFrequency.HOURLY)
      .create();
    Logger.log(`Successfully created daily 5 AM trigger for triggered_todays_plan with hourly error notifications.`);
    createdCount++;
  } catch (e) {
    Logger.log(`Warning: Could not set failure notification frequency for triggered_todays_plan. Error: ${e.message}. Creating trigger without notification setting.`);
    ScriptApp.newTrigger('triggered_todays_plan')
      .timeBased()
      .everyDays(1)
      .atHour(5)
      .nearMinute(0)
      .create();
    Logger.log(`Successfully created daily 5 AM trigger for triggered_todays_plan (without error notifications).`);
    createdCount++;
  }
  
  // After setting triggers, rename and move this script file for organization.
  try {
    Logger.log("Starting post-setup file cleanup...");
    const preferences = loadPreferences();
    if (preferences && preferences.notesFolder) {
      const notesFolderName = preferences.notesFolder;
      const systemFolderName = PREFERENCE_SUB_FOLDER_NAME;


      const parentFolders = DriveApp.getFoldersByName(notesFolderName);
      if (parentFolders.hasNext()) {
        const parentFolder = parentFolders.next();
        const systemFolders = parentFolder.getFoldersByName(systemFolderName);


        if (systemFolders.hasNext()) {
          const targetFolder = systemFolders.next();
          const filesToMove = DriveApp.getFilesByName("Copy of Trigger Code");
          
          if (filesToMove.hasNext()) {
            const file = filesToMove.next();
            file.setName("Trigger Code");
            targetFolder.addFile(file);
            DriveApp.getRootFolder().removeFile(file); // Assumes the file copy is in the root folder
            Logger.log(`Successfully renamed and moved "Trigger Code" to the system folder.`);
          } else {
            Logger.log('Note: "Copy of Trigger Code" not found. Skipping file organization step.');
          }
        } else {
          Logger.log(`Warning: System folder "${systemFolderName}" not found. Cannot move trigger code file.`);
        }
      } else {
        Logger.log(`Warning: Notes folder "${notesFolderName}" not found. Cannot move trigger code file.`);
      }
    }
  } catch(e) {
      Logger.log(`An error occurred during file cleanup: ${e.toString()}`);
      ui.alert(`Warning: Triggers were created, but the script file could not be automatically organized. Error: ${e.message}`);
  }


  ui.alert(`All ${createdCount} triggers have been set up and completed successfully.\n\nYou may now close this spreadsheet.`);
}



// --- TRIGGER-BASED FUNCTIONS (These run in the background) ---


/**
 * Processes emails based on preferences, generating Google Docs for each.
 */
function triggered_processEmailsToDoc() {
  if (!checkPreferencesFileExists()) { return; } 
  Logger.log("Starting email processing for QNS-Triggered.");
  
  const preferences = loadPreferences();
  if (!preferences) {
    Logger.log("Failed to load or parse preferences. Aborting email processing.");
    return;
  }


  const requiredPrefs = ["notesEmail", "yourGmailAddress", "gmailPendingFolder", "notesFolder", "notesEmailArchiveFolder"];
  const missing = [];
  const empty = [];
  for (const key of requiredPrefs) {
    if (!(key in preferences)) {
      missing.push(key);
    } else if (!preferences[key]) {
      empty.push(`${key}=${JSON.stringify(preferences[key])}`);
    }
  }

  if (missing.length > 0 || empty.length > 0) {
    if (missing.length > 0) Logger.log(`Missing required preferences: ${missing.join(", ")}.`);
    if (empty.length > 0) Logger.log(`Empty or false required preferences: ${empty.join(", ")}.`);
    Logger.log("Aborting email processing.");
    Logger.log(`Available preference keys loaded: [${Object.keys(preferences).join(", ")}]`);
    return;
  }

  const notesEmailAddress = preferences.notesEmail;
  const yourGmailAddress = preferences.yourGmailAddress;
  const rawNotesEmailLabel = preferences.gmailPendingFolder;
  const noteDocFolder = preferences.notesFolder;
  const notesEmailArchiveFolder = preferences.notesEmailArchiveFolder;
  
  // Default to "Attachments" if preference is missing, and ensure folder creation.
  const attachmentFolderName = preferences.attachmentFolder || "Attachments"; 
  const targetDocFolder = getOrCreateFolder(DriveApp, noteDocFolder);
  const targetAttachmentFolder = getOrCreateFolder(targetDocFolder, attachmentFolderName);
  
  const notesEmailLabelForSearch = rawNotesEmailLabel.replace(/ /g, '-');
  const pendingLabel = getOrCreateLabel(rawNotesEmailLabel);
  const archiveLabel = getOrCreateLabel('Notes Processed');


  if (!targetDocFolder || !targetAttachmentFolder || !pendingLabel || !archiveLabel) {
    Logger.log("Could not find or create a required folder or label. Aborting.");
    return;
  }


  const searchQuery = `from:${yourGmailAddress} to:${notesEmailAddress} label:${notesEmailLabelForSearch}`;
  Logger.log(`Final Gmail search query: "${searchQuery}"`);


  try {
    const threads = GmailApp.search(searchQuery);
    if (threads.length === 0) {
      Logger.log("No matching email threads found.");
      return;
    }


    Logger.log(`Found ${threads.length} email threads.`);
    threads.forEach(thread => {
      const message = thread.getMessages()[thread.getMessageCount() - 1];
      const sender = message.getFrom();
      const date = message.getDate();
      const subject = message.getSubject();
      const attachments = message.getAttachments();
      const messageBodyPlain = message.getPlainBody();
      const threadUrl = thread.getPermalink();


      const docTitle = `Email - ${subject.substring(0, 50)} - ${Utilities.formatDate(date, Session.getScriptTimeZone(), "MM/dd/YYYY HH:mm")}`;
      const newDoc = DocumentApp.create(docTitle);
      const docBody = newDoc.getBody();


      addStandardDocHeader(newDoc, date, subject, threadUrl, sender);
      
      docBody.appendParagraph(messageBodyPlain);
      docBody.appendParagraph("");


      const MAX_IMAGE_WIDTH = 500;
      if (attachments.length > 0) {
        const attachmentsHeading = docBody.appendParagraph("--- Attachments ---");
        const headingStyle = {};
        headingStyle[DocumentApp.Attribute.FONT_SIZE] = 14;
        headingStyle[DocumentApp.Attribute.BOLD] = true;
        attachmentsHeading.setAttributes(headingStyle);


        attachments.forEach(attachment => {
          const attachmentName = attachment.getName();
          const attachmentType = attachment.getContentType();
          try {
            if (attachmentType.startsWith('image/')) {
              const blob = attachment.copyBlob();
              const inlineImage = docBody.appendImage(blob);
              if (inlineImage.getWidth() > MAX_IMAGE_WIDTH) {
                const newHeight = inlineImage.getHeight() * (MAX_IMAGE_WIDTH / inlineImage.getWidth());
                inlineImage.setWidth(MAX_IMAGE_WIDTH).setHeight(newHeight);
              }
              docBody.appendParagraph(`Embedded Image: ${attachmentName}`);
            } else {
              // Save to the ensured attachment folder
              const file = targetAttachmentFolder.createFile(attachment);
              const fileUrl = file.getUrl();
              const attachmentParagraph = docBody.appendParagraph(`Attachment: ${attachmentName} - ${fileUrl}`);
              
              const text = attachmentParagraph.editAsText();
              const textLen = text.getText().length;
              const urlLen = fileUrl.length;
              
              // Apply link only to the URL part at the end
              text.setLinkUrl(textLen - urlLen, textLen - 1, fileUrl);
            }
          } catch (attachError) {
            Logger.log(`ERROR: Failed to process attachment "${attachmentName}": ${attachError.toString()}`);
            docBody.appendParagraph(`Could not process attachment: ${attachmentName}. Error: ${attachError.message}`);
          }
        });
      } else {
        docBody.appendParagraph("No attachments found.");
      }


      addStandardDocFooter(newDoc);
      const file = DriveApp.getFileById(newDoc.getId());
      targetDocFolder.addFile(file);
      DriveApp.getRootFolder().removeFile(file);
      Logger.log(`Created Google Doc for email "${subject}" at: ${newDoc.getUrl()}`);


      thread.addLabel(archiveLabel);
      thread.removeLabel(pendingLabel);
    });
    Logger.log("Email processing completed.");
  } catch (e) {
    Logger.log(`An error occurred during email processing: ${e.toString()}`);
  }
}


function triggered_convertTextNotesToDoc() {
  if (!checkPreferencesFileExists()) { return; } 
  Logger.log("Starting file processing for QNS-Triggered notes folder.");
  
  const preferences = loadPreferences();
  if (!preferences || !preferences.notesFolder) {
    Logger.log("Notes folder preference (notesFolder) is missing or preferences failed to load. Aborting.");
    if (preferences) {
      Logger.log(`Available preference keys loaded: [${Object.keys(preferences).join(", ")}]`);
    }
    return;
  }

  const targetFolder = getOrCreateFolder(DriveApp, preferences.notesFolder);
  if (!targetFolder) {
    Logger.log(`Could not find or create target notes folder. Aborting.`);
    return;
  }

  try {
    const files = targetFolder.getFilesByType('text/plain');
    let filesProcessed = 0;
    while (files.hasNext()) {
      const file = files.next();
      try {
        const fileContent = file.getBlob().getDataAsString();
        const fileName = file.getName();
        const fileUrl = file.getUrl();
        const fileDate = file.getDateCreated();
        
        // Check if the note file contains ONLY a URL
        const urlOnly = extractSingleUrlIfOnlyUrl(fileContent);

        if (urlOnly) {
          Logger.log(`File "${fileName}" contains only a URL: ${urlOnly}. Fetching webpage metadata and recreating top portion...`);
          const pageMeta = recoverWebpageMetadata(urlOnly, fileDate);
          const displayTitle = pageMeta.title || fileName.replace(/\.txt$/i, '');
          const docTitle = `${displayTitle} - ${Utilities.formatDate(pageMeta.recoveredDate, Session.getScriptTimeZone(), "MM/dd/YYYY HH:mm")}`;
          
          const newDoc = DocumentApp.create(docTitle);
          const docBody = newDoc.getBody();

          // PAGE 1: Title, URL (clickable), and Date/time recovered for the webpage
          const titlePara = docBody.appendParagraph("Title: " + displayTitle);
          const titleStyle = {};
          titleStyle[DocumentApp.Attribute.FONT_SIZE] = 18;
          titleStyle[DocumentApp.Attribute.BOLD] = true;
          titleStyle[DocumentApp.Attribute.FONT_FAMILY] = 'Arial';
          titlePara.setAttributes(titleStyle);

          docBody.appendParagraph("");

          // Standard article body text style (same size type for metadata and article text)
          const articleTextStyle = {};
          articleTextStyle[DocumentApp.Attribute.FONT_SIZE] = 11;
          articleTextStyle[DocumentApp.Attribute.BOLD] = false;
          articleTextStyle[DocumentApp.Attribute.FONT_FAMILY] = 'Arial';

          const urlPara = docBody.appendParagraph("URL: ");
          urlPara.setAttributes(articleTextStyle);
          urlPara.setHeading(DocumentApp.ParagraphHeading.NORMAL);
          const urlTextElement = urlPara.appendText(urlOnly);
          urlTextElement.setAttributes(articleTextStyle);
          urlTextElement.setLinkUrl(urlOnly);
          urlTextElement.setUnderline(true);

          const formattedDate = Utilities.formatDate(pageMeta.recoveredDate, Session.getScriptTimeZone(), "MM/dd/yyyy HH:mm:ss");
          const datePara = docBody.appendParagraph(`Date/Time: ${formattedDate} (${pageMeta.dateSource})`);
          datePara.setAttributes(articleTextStyle);
          datePara.setHeading(DocumentApp.ParagraphHeading.NORMAL);

          const sourcePara = docBody.appendParagraph(`Source Note: ${fileName}`);
          sourcePara.setAttributes(articleTextStyle);
          sourcePara.setHeading(DocumentApp.ParagraphHeading.NORMAL);
          docBody.appendParagraph("").appendHorizontalRule();

          // Complete the first page
          docBody.appendPageBreak();

          // PAGE 2: Duplicate the first page (top portion) of the webpage
          const contentHeading = docBody.appendParagraph("--- Webpage Content ---");
          const headingStyle = {};
          headingStyle[DocumentApp.Attribute.FONT_SIZE] = 14;
          headingStyle[DocumentApp.Attribute.BOLD] = true;
          contentHeading.setAttributes(headingStyle);

          if (pageMeta.fetchSuccess) {
            const topPortion = extractWebpageTopPortion(pageMeta.htmlContent);
            if (topPortion.paragraphs.length > 0) {
              for (let pIdx = 0; pIdx < topPortion.paragraphs.length; pIdx++) {
                const p = topPortion.paragraphs[pIdx];
                if (p.startsWith('[[HEADING1]]') && p.includes('[[/HEADING1]]')) {
                  const hText = p.replace('[[HEADING1]]', '').replace('[[/HEADING1]]', '').trim();
                  if (hText) {
                    const hPara = docBody.appendParagraph(hText);
                    hPara.setHeading(DocumentApp.ParagraphHeading.HEADING1);
                  }
                } else if (p.startsWith('[[HEADING2]]') && p.includes('[[/HEADING2]]')) {
                  const hText = p.replace('[[HEADING2]]', '').replace('[[/HEADING2]]', '').trim();
                  if (hText) {
                    const hPara = docBody.appendParagraph(hText);
                    hPara.setHeading(DocumentApp.ParagraphHeading.HEADING2);
                  }
                } else {
                  const cleanP = p.replace(/\[\[\/?HEADING[12]\]\]/g, '').trim();
                  if (cleanP) {
                    const para = docBody.appendParagraph(cleanP);
                    para.setAttributes(articleTextStyle);
                    para.setHeading(DocumentApp.ParagraphHeading.NORMAL);
                    // Make embedded URLs clickable
                    const urlRegex = /https?:\/\/[^\s)\]>"']+/g;
                    let match;
                    const paraText = para.editAsText();
                    while ((match = urlRegex.exec(cleanP)) !== null) {
                      paraText.setLinkUrl(match.index, match.index + match[0].length - 1, match[0]);
                    }
                  }
                }
              }
              if (topPortion.isTruncated) {
                const truncPara = docBody.appendParagraph("\n[Note: Webpage content was truncated to recreate only the top portion]");
                truncPara.setAttributes(articleTextStyle);
                truncPara.setItalic(true);
              }
            } else {
              const emptyPara = docBody.appendParagraph("[No readable text content found on webpage]");
              emptyPara.setAttributes(articleTextStyle);
            }
          } else {
            const failPara = docBody.appendParagraph(`[Could not retrieve webpage content from ${urlOnly}]`);
            failPara.setAttributes(articleTextStyle);
          }

          addStandardDocFooter(newDoc);
          const newDocFile = DriveApp.getFileById(newDoc.getId());
          targetFolder.addFile(newDocFile);
          DriveApp.getRootFolder().removeFile(newDocFile);
          Logger.log(`Created Google Doc from URL note "${fileName}" at: ${newDoc.getUrl()}`);

          file.setTrashed(true);
          Logger.log(`Trashed original file: "${fileName}"`);
        } else {
          // Standard text note conversion
          const docTitle = `${fileName.replace(/\.txt$/i, '')} - ${Utilities.formatDate(fileDate, Session.getScriptTimeZone(), "MM/dd/YYYY HH:mm")}`;
          const newDoc = DocumentApp.create(docTitle);
          const docBody = newDoc.getBody();

          addStandardDocHeader(newDoc, fileDate, fileName, fileUrl, "File Conversion");
          const fullContentHeading = docBody.appendParagraph("--- Full File Content ---");
          
          const headingStyle = {};
          headingStyle[DocumentApp.Attribute.FONT_SIZE] = 14;
          headingStyle[DocumentApp.Attribute.BOLD] = true;
          fullContentHeading.setAttributes(headingStyle);

          const contentParagraph = docBody.appendParagraph(fileContent);

          const textElement = contentParagraph.editAsText();
          const urlRegex = /(https?:\/\/[^\s]+)/g;
          const match = urlRegex.exec(fileContent);

          if (match && match[0]) {
            const linkUrl = match[0];
            textElement.setLinkUrl(0, textElement.getText().length - 1, linkUrl);
          }

          addStandardDocFooter(newDoc);
          const newDocFile = DriveApp.getFileById(newDoc.getId());
          targetFolder.addFile(newDocFile);
          DriveApp.getRootFolder().removeFile(newDocFile);
          Logger.log(`Created Google Doc from "${fileName}" at: ${newDoc.getUrl()}`);
          
          file.setTrashed(true);
          Logger.log(`Trashed original file: "${fileName}"`);
        }

        filesProcessed++;
      } catch (fileProcessError) {
        Logger.log(`ERROR: Could not process file "${file.getName()}": ${fileProcessError.toString()}`);
      }
    }
    Logger.log(`File processing completed. ${filesProcessed} files converted.`);
  } catch (e) {
    Logger.log(`An error occurred during notes folder file processing: ${e.toString()}`);
  }
}

/**
 * Helper to decode HTML entities in text strings.
 */
function decodeHtmlEntities(str) {
  if (!str) return '';
  return str
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/&apos;/g, "'")
    .replace(/&nbsp;/g, ' ')
    .replace(/&#(\d+);/g, function(match, dec) {
      try {
        return String.fromCharCode(parseInt(dec, 10));
      } catch (e) {
        return match;
      }
    })
    .replace(/&#x([0-9a-fA-F]+);/g, function(match, hex) {
      try {
        return String.fromCharCode(parseInt(hex, 16));
      } catch (e) {
        return match;
      }
    });
}

/**
 * Checks if a string contains ONLY a URL (ignoring whitespace and enclosing quotes/brackets).
 * Returns the cleaned URL string if matched, or null otherwise.
 */
function extractSingleUrlIfOnlyUrl(text) {
  if (!text) return null;
  const trimmed = text.trim();
  const cleaned = trimmed.replace(/^["'<](https?:\/\/[^\s"'>]+)["'>]$/i, '$1').trim();
  const urlRegex = /^https?:\/\/[^\s]+$/i;
  if (urlRegex.test(cleaned)) {
    return cleaned;
  }
  return null;
}

/**
 * Recovers webpage metadata (Title, Date/Time, HTML content) from a URL.
 */
function recoverWebpageMetadata(url, fallbackDate) {
  let title = "";
  let recoveredDate = null;
  let dateSource = "";
  let htmlContent = "";
  let fetchSuccess = false;

  try {
    const response = UrlFetchApp.fetch(url, {
      muteHttpExceptions: true,
      followRedirects: true,
      headers: {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'
      }
    });

    const statusCode = response.getResponseCode();
    if (statusCode >= 200 && statusCode < 400) {
      fetchSuccess = true;
      htmlContent = response.getContentText();

      // 1. Recover Page Title
      const titleMatch = htmlContent.match(/<title[^>]*>([\s\S]*?)<\/title>/i);
      if (titleMatch && titleMatch[1]) {
        title = decodeHtmlEntities(titleMatch[1].replace(/\s+/g, ' ').trim());
      }
      if (!title) {
        const ogTitleMatch = htmlContent.match(/<meta[^>]*property=["']og:title["'][^>]*content=["']([^"']*)["']/i) ||
                             htmlContent.match(/<meta[^>]*content=["']([^"']*)["'][^>]*property=["']og:title["']/i);
        if (ogTitleMatch && ogTitleMatch[1]) {
          title = decodeHtmlEntities(ogTitleMatch[1].replace(/\s+/g, ' ').trim());
        }
      }

      // 2. Recover Date/Time
      const headers = response.getHeaders();
      const getHeaderVal = function(name) {
        const lower = name.toLowerCase();
        for (const k in headers) {
          if (k.toLowerCase() === lower) return headers[k];
        }
        return null;
      };

      // Check HTTP Last-Modified header
      const lastModified = getHeaderVal('Last-Modified');
      if (lastModified) {
        const d = new Date(lastModified);
        if (!isNaN(d.getTime())) {
          recoveredDate = d;
          dateSource = "Last-Modified header";
        }
      }

      // Check HTML meta / time tags
      if (!recoveredDate) {
        const metaDatePatterns = [
          { pattern: /<meta[^>]*property=["']article:published_time["'][^>]*content=["']([^"']+)["']/i, name: "article:published_time" },
          { pattern: /<meta[^>]*content=["']([^"']+)["'][^>]*property=["']article:published_time["']/i, name: "article:published_time" },
          { pattern: /<meta[^>]*property=["']article:modified_time["'][^>]*content=["']([^"']+)["']/i, name: "article:modified_time" },
          { pattern: /<meta[^>]*content=["']([^"']+)["'][^>]*property=["']article:modified_time["']/i, name: "article:modified_time" },
          { pattern: /<meta[^>]*name=["']pubdate["'][^>]*content=["']([^"']+)["']/i, name: "meta pubdate" },
          { pattern: /<meta[^>]*name=["']publishdate["'][^>]*content=["']([^"']+)["']/i, name: "meta publishdate" },
          { pattern: /<meta[^>]*name=["']date["'][^>]*content=["']([^"']+)["']/i, name: "meta date" },
          { pattern: /<meta[^>]*name=["']last-modified["'][^>]*content=["']([^"']+)["']/i, name: "meta last-modified" },
          { pattern: /<meta[^>]*property=["']og:updated_time["'][^>]*content=["']([^"']+)["']/i, name: "og:updated_time" },
          { pattern: /<time[^>]*datetime=["']([^"']+)["']/i, name: "time datetime" }
        ];

        for (let i = 0; i < metaDatePatterns.length; i++) {
          const item = metaDatePatterns[i];
          const m = htmlContent.match(item.pattern);
          if (m && m[1]) {
            const d = new Date(m[1].trim());
            if (!isNaN(d.getTime())) {
              recoveredDate = d;
              dateSource = item.name;
              break;
            }
          }
        }
      }

      // Fallback to HTTP Date header
      if (!recoveredDate) {
        const dateHeader = getHeaderVal('Date');
        if (dateHeader) {
          const d = new Date(dateHeader);
          if (!isNaN(d.getTime())) {
            recoveredDate = d;
            dateSource = "HTTP Date header";
          }
        }
      }
    } else {
      Logger.log(`UrlFetchApp returned status code ${statusCode} for ${url}`);
    }
  } catch (e) {
    Logger.log(`Error recovering webpage metadata from ${url}: ${e.toString()}`);
  }

  if (!recoveredDate) {
    recoveredDate = fallbackDate || new Date();
    dateSource = fallbackDate ? "Note file creation date" : "Current date/time";
  }

  return {
    title: title,
    recoveredDate: recoveredDate,
    dateSource: dateSource,
    htmlContent: htmlContent,
    fetchSuccess: fetchSuccess
  };
}

/**
 * Extracts and recreates the top portion of a webpage's content from HTML.
 * Truncates if the home page is very long.
 */
function extractWebpageTopPortion(htmlContent, maxChars, maxParagraphs) {
  maxChars = maxChars || 4000;
  maxParagraphs = maxParagraphs || 25;

  if (!htmlContent) return { paragraphs: [], isTruncated: false };

  let bodyHtml = htmlContent;
  const bodyMatch = htmlContent.match(/<body[^>]*>([\s\S]*?)<\/body>/i);
  if (bodyMatch && bodyMatch[1]) {
    bodyHtml = bodyMatch[1];
  }

  // Remove scripts, styles, noscript, svg, iframes, nav, and comments
  bodyHtml = bodyHtml.replace(/<script\b[^<]*(?:(?!<\/script>)<[^<]*)*<\/script>/gi, '');
  bodyHtml = bodyHtml.replace(/<style\b[^<]*(?:(?!<\/style>)<[^<]*)*<\/style>/gi, '');
  bodyHtml = bodyHtml.replace(/<noscript\b[^<]*(?:(?!<\/noscript>)<[^<]*)*<\/noscript>/gi, '');
  bodyHtml = bodyHtml.replace(/<svg\b[^<]*(?:(?!<\/svg>)<[^<]*)*<\/svg>/gi, '');
  bodyHtml = bodyHtml.replace(/<iframe\b[^<]*(?:(?!<\/iframe>)<[^<]*)*<\/iframe>/gi, '');
  bodyHtml = bodyHtml.replace(/<nav\b[^<]*(?:(?!<\/nav>)<[^<]*)*<\/nav>/gi, '');
  bodyHtml = bodyHtml.replace(/<!--[\s\S]*?-->/g, '');

  // Tag headings and list items for structure
  bodyHtml = bodyHtml.replace(/<(h[1-3])[^>]*>([\s\S]*?)<\/\1>/gi, '\n\n[[HEADING1]]$2[[/HEADING1]]\n\n');
  bodyHtml = bodyHtml.replace(/<(h[4-6])[^>]*>([\s\S]*?)<\/\1>/gi, '\n\n[[HEADING2]]$2[[/HEADING2]]\n\n');
  bodyHtml = bodyHtml.replace(/<li[^>]*>([\s\S]*?)<\/li>/gi, '\n• $1\n');
  bodyHtml = bodyHtml.replace(/<br\s*\/?>/gi, '\n');
  bodyHtml = bodyHtml.replace(/<\/(p|div|section|article|blockquote|tr|header|footer)>/gi, '\n\n');

  // Strip remaining HTML tags and decode entities
  let plain = bodyHtml.replace(/<[^>]+>/g, '');
  plain = decodeHtmlEntities(plain);

  const rawParagraphs = plain.split(/\n\s*\n/);
  const result = [];
  let totalChars = 0;
  let isTruncated = false;

  for (let i = 0; i < rawParagraphs.length; i++) {
    const trimmed = rawParagraphs[i].replace(/[ \t]+/g, ' ').trim();
    if (!trimmed) continue;

    if (totalChars >= maxChars || result.length >= maxParagraphs) {
      isTruncated = true;
      break;
    }

    let pText = trimmed;
    if (totalChars + pText.length > maxChars) {
      pText = pText.substring(0, maxChars - totalChars) + '...';
      isTruncated = true;
    }

    result.push(pText);
    totalChars += pText.length;

    if (isTruncated) break;
  }

  if (!isTruncated && rawParagraphs.length > result.length) {
    for (let j = result.length; j < rawParagraphs.length; j++) {
      if (rawParagraphs[j].replace(/[ \t]+/g, ' ').trim()) {
        isTruncated = true;
        break;
      }
    }
  }

  return { paragraphs: result, isTruncated: isTruncated };
}


function triggered_MoveKeepNotes() {
  if (!checkPreferencesFileExists()) { return; }
  Logger.log("Starting triggered_MoveKeepNotes function.");
  
  const preferences = loadPreferences();
  if (!preferences || !preferences.notesFolder) {
    Logger.log("Notes folder preference (notesFolder) is missing or preferences failed to load. Aborting.");
    if (preferences) {
      Logger.log(`Available preference keys loaded: [${Object.keys(preferences).join(", ")}]`);
    }
    return;
  }


  const targetFolder = getOrCreateFolder(DriveApp, preferences.notesFolder);
  if (!targetFolder) {
    Logger.log(`Could not find or create target notes folder. Aborting.`);
    return;
  }


  const keepDocTitle = "Google Keep Document";
  try {
    const files = DriveApp.searchFiles(`title = '${keepDocTitle}' and 'root' in parents`);
    let movedCount = 0;
    while (files.hasNext()) {
      const file = files.next();
      if (file.getMimeType() === 'application/vnd.google-apps.document') {
        try {
          targetFolder.addFile(file);
          DriveApp.getRootFolder().removeFile(file);
          Logger.log(`Moved "${file.getName()}" to folder "${preferences.notesFolder}".`);
          movedCount++;
        } catch (moveError) {
          Logger.log(`ERROR: Could not move file "${file.getName()}": ${moveError.toString()}`);
        }
      }
    }
    Logger.log(`triggered_MoveKeepNotes completed. ${movedCount} Google Keep Documents moved.`);
  } catch (e) {
    Logger.log(`An error occurred during triggered_MoveKeepNotes: ${e.toString()}`);
  }
}




// --- HELPER & DIAGNOSTIC FUNCTIONS ---


function deleteAllTriggers() {
  const allTriggers = ScriptApp.getProjectTriggers();
  const count = allTriggers.length;
  for (let i = 0; i < allTriggers.length; i++) {
    ScriptApp.deleteTrigger(allTriggers[i]);
  }
  Logger.log(count + ' triggers deleted.');
  return count;
}


function addStandardDocHeader(doc, date, title, url, source) {
  const docBody = doc.getBody();
  
  const titleParagraph = docBody.appendParagraph("Note Title : " + title);
  
  const style = {};
  style[DocumentApp.Attribute.FONT_SIZE] = 18;
  style[DocumentApp.Attribute.BOLD] = true;
  style[DocumentApp.Attribute.FONT_FAMILY] = 'Arial';
  titleParagraph.setAttributes(style);


  if (url) {
    const urlParagraph = docBody.appendParagraph("URL: ");
    urlParagraph.appendText(url).setLinkUrl(url);


    try {
      const response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
      if (response.getResponseCode() == 200) {
        const htmlContent = response.getContentText();
        const titleMatch = htmlContent.match(/<title>(.*?)<\/title>/i);
        if (titleMatch && titleMatch[1]) {
          const pageTitle = titleMatch[1].trim();
          docBody.appendParagraph("Page Title: " + pageTitle);
        }
      } else {
        Logger.log(`Could not fetch page title from ${url}. Response code: ${response.getResponseCode()}`);
      }
    } catch (e) {
      Logger.log(`Error fetching URL for page title: ${e.toString()}`);
    }
  }


  docBody.appendParagraph(`Date: ${date.toLocaleString()}`);
  docBody.appendParagraph(`Source: ${source}`);
  docBody.appendParagraph("").appendHorizontalRule();
  docBody.appendParagraph("");
}


function addStandardDocFooter(doc) {
  Logger.log("addStandardDocFooter: Adding footer to document.");
  const docBody = doc.getBody();
  docBody.appendParagraph("");
  docBody.appendHorizontalRule();
  const footerParagraph = docBody.appendParagraph("Created with ");
  footerParagraph.appendText("Capit").setLinkUrl("https://markstouttech.com/Capit.html");
  footerParagraph.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  footerParagraph.setBold(true);
  Logger.log("addStandardDocFooter: Footer added.");
}


function checkPreferencesFileExists() {
  // This improved function directly checks if the preferences can be loaded.
  return loadPreferences() !== null;
}


function loadPreferences() {
  try {
    let ss = null;


    // 1. Try checking the active spreadsheet first, in case the script is container-bound to CapIt-Configuration or the trigger sheet
    try {
      const activeSS = SpreadsheetApp.getActiveSpreadsheet();
      if (activeSS) {
        if (activeSS.getName() === PREFERENCE_SPREADSHEET_NAME || activeSS.getSheetByName(PREFERENCE_SHEET_TAB_NAME)) {
          ss = activeSS;
        }
      }
    } catch (e) {
      Logger.log("Could not access active spreadsheet or not container-bound: " + e.toString());
    }


    // 2. If not found or didn't have the Config tab, search Google Drive for the CapIt-Configuration spreadsheet
    if (!ss) {
      const files = DriveApp.getFilesByName(PREFERENCE_SPREADSHEET_NAME);
      while (files.hasNext()) {
        const file = files.next();
        if (file.getMimeType() === MimeType.GOOGLE_SHEETS) {
          try {
            const tempSS = SpreadsheetApp.open(file);
            if (tempSS.getSheetByName(PREFERENCE_SHEET_TAB_NAME)) {
              ss = tempSS;
              break;
            }
          } catch (openError) {
            Logger.log(`Failed to open file "${file.getName()}" as Spreadsheet: ${openError.toString()}`);
          }
        }
      }
    }


    if (!ss) {
      Logger.log(`Preferences Error: Spreadsheet "${PREFERENCE_SPREADSHEET_NAME}" with tab "${PREFERENCE_SHEET_TAB_NAME}" was not found.`);
      return null;
    }


    const configSheet = ss.getSheetByName(PREFERENCE_SHEET_TAB_NAME);
    if (!configSheet) {
      Logger.log(`Preferences Error: Tab "${PREFERENCE_SHEET_TAB_NAME}" was not found in "${PREFERENCE_SPREADSHEET_NAME}" spreadsheet.`);
      return null;
    }


    const range = configSheet.getDataRange();
    const values = range.getValues();
    const preferences = {};


    for (let i = 0; i < values.length; i++) {
      const key = values[i][0];
      const val = values[i][1];
      if (key !== null && key !== undefined) {
        const trimmedKey = String(key).trim();
        // Skip potential headers or empty keys
        const lowerKey = trimmedKey.toLowerCase();
        if (trimmedKey && lowerKey !== "parameter" && lowerKey !== "key" && lowerKey !== "property" && lowerKey !== "setting") {
          let processedVal = val;
          if (typeof val === 'string') {
            const trimmedVal = val.trim();
            if (trimmedVal.toLowerCase() === "true") {
              processedVal = true;
            } else if (trimmedVal.toLowerCase() === "false") {
              processedVal = false;
            } else {
              processedVal = trimmedVal;
            }
          }
          preferences[trimmedKey] = processedVal;


          // Normalize keys to camelCase (e.g. "Notes Email" -> "notesEmail") for maximum robustness
          const camelCaseKey = trimmedKey
            .replace(/[^a-zA-Z0-9\s-_]/g, '')
            .replace(/[\s-_]+(.)/g, (_, c) => c.toUpperCase())
            .replace(/^(.)/, c => c.toLowerCase());
          if (camelCaseKey && camelCaseKey !== trimmedKey) {
            preferences[camelCaseKey] = processedVal;
          }
        }
      }
    }


    if (Object.keys(preferences).length === 0) {
      Logger.log(`Preferences Error: No configuration entries found in tab "${PREFERENCE_SHEET_TAB_NAME}".`);
      return null;
    }


    Logger.log(`Loaded preferences from "${ss.getName()}" (${ss.getUrl()}) tab "${PREFERENCE_SHEET_TAB_NAME}".`);
    return preferences;
  } catch (e) {
    Logger.log(`A critical error occurred while loading preferences from sheet: ${e.toString()}`);
    return null;
  }
}


function getOrCreateFolder(parent, name) {
  const folders = parent.getFoldersByName(name);
  if (folders.hasNext()) {
    return folders.next();
  } else {
    return parent.createFolder(name);
  }
}


function getOrCreateLabel(name) {
  let label = GmailApp.getUserLabelByName(name);
  if (!label) {
    label = GmailApp.createLabel(name);
  }
  return label;
}


/**
 * A diagnostic function to list all plain text (.txt) files in the notes folder.
 * This is intended to be run manually from the script editor for debugging.
 */
function listTextFilesInNotesFolder() {
  Logger.log("--- Starting Diagnostic: Listing Text Files ---");


  const preferences = loadPreferences();
  if (!preferences || !preferences.notesFolder) {
    Logger.log("❌ ABORTING: 'notesFolder' setting is missing from your preferences file or preferences could not be loaded.");
    return;
  }
  const notesFolderName = preferences.notesFolder;
  Logger.log(`🔎 Preference loaded. Will search in folder named: "${notesFolderName}"`);


  const folders = DriveApp.getFoldersByName(notesFolderName);
  if (!folders.hasNext()) {
    Logger.log(`❌ ERROR: Could not find any folder with the name "${notesFolderName}".`);
    Logger.log("Please make sure the folder name in your preferences file matches the folder in Drive exactly.");
    return;
  }
  const targetFolder = folders.next();
  Logger.log(`✅ Successfully found folder: "${targetFolder.getName()}"`);


  const files = targetFolder.getFilesByType(MimeType.PLAIN_TEXT);


  if (!files.hasNext()) {
    Logger.log("📂 No text (.txt) files were found in this folder.");
    return;
  }


  let fileCount = 0;
  Logger.log("--- Found Files ---");
  while (files.hasNext()) {
    const file = files.next();
    Logger.log(`📄 Name: "${file.getName()}"`);
    fileCount++;
  }
  Logger.log("-------------------");
  Logger.log(`✅ Diagnostic complete. Found ${fileCount} text file(s).`);
}



/**
 * Recursively scans a folder and its subfolders for files containing the tag marker in their title.
 * Excludes folders listed in excludeFolderNames.
 */
function getFilesRecursive(folder, taggedFiles, excludeFolderNames, marker) {
  const folderName = folder.getName();
  if (excludeFolderNames.indexOf(folderName) !== -1) {
    return;
  }


  const escapedMarker = marker.replace(/[-\/\\^$*+?.()|[\]{}]/g, '\\$&');
  const tagRegex = new RegExp(escapedMarker + '(\\w+)', 'g');


  const files = folder.getFiles();
  while (files.hasNext()) {
    const file = files.next();
    const title = file.getName();
    if (title.includes(marker)) {
      const tags = title.match(tagRegex);
      if (tags) {
        Logger.log(`Found tagged file: "${title}" in folder "${folderName}" with tags: ${tags.join(', ')}`);
        tags.forEach(tag => {
          const tagName = tag.substring(marker.length).toUpperCase();
          if (!taggedFiles[tagName]) {
            taggedFiles[tagName] = [];
          }
          if (!taggedFiles[tagName].some(f => f.url === file.getUrl())) {
            taggedFiles[tagName].push({title: title, url: file.getUrl()});
          }
        });
      }
    }
  }


  const subfolders = folder.getFolders();
  while (subfolders.hasNext()) {
    getFilesRecursive(subfolders.next(), taggedFiles, excludeFolderNames, marker);
  }
}


function triggered_makeTagIndex() {
  const startTime = new Date();
  
  const preferences = loadPreferences();
  if (!preferences || !preferences.notesFolder) {
    Logger.log("Notes folder preference (notesFolder) is missing or preferences failed to load. Aborting triggered_makeTagIndex.");
    if (preferences) {
      Logger.log(`Available preference keys loaded: [${Object.keys(preferences).join(", ")}]`);
    }
    return;
  }
  const folderName = preferences.notesFolder;
  const folders = DriveApp.getFoldersByName(folderName);


  if (!folders.hasNext()) {
    Logger.log(`Folder '${folderName}' not found.`);
    return;
  }


  const notesFolder = folders.next();
  Logger.log(`Target notes folder: "${notesFolder.getName()}" (ID: ${notesFolder.getId()})`);
  
  const marker = preferences.indexTagMarker || '##';
  const taggedFiles = {};
  const excludeFolders = [
    preferences.dailyReports || "Daily Reports",
    preferences.logFolder || "Logs",
    "System Files - DO NOT DELETE OR EDIT"
  ];


  getFilesRecursive(notesFolder, taggedFiles, excludeFolders, marker);


  const sortedTags = Object.keys(taggedFiles).sort((a, b) => a.toLowerCase().localeCompare(b.toLowerCase()));


  if (sortedTags.length === 0) {
    Logger.log("No tagged files found.");
    return;
  }


  const docName = 'Tag Index';
  const existingFiles = notesFolder.getFilesByName(docName);
  let doc;


  if (existingFiles.hasNext()) {
    const file = existingFiles.next();
    doc = DocumentApp.openById(file.getId());
    // Trash other files with the same name in the same folder
    while(existingFiles.hasNext()){
      existingFiles.next().setTrashed(true);
    }
    Logger.log(`Opened existing file: "${docName}"`);
  } else {
    doc = DocumentApp.create(docName);
    const file = DriveApp.getFileById(doc.getId());
    notesFolder.addFile(file);
    DriveApp.getRootFolder().removeFile(file);
    Logger.log(`Created new file: "${docName}"`);
  }
  
  // --- FIX START ---
  const body = doc.getBody();
  
  // 1. Robust Clear: Append safe paragraph, delete old content.
  const originalBodyChildren = body.getNumChildren();
  body.appendParagraph("");
  for (let i = 0; i < originalBodyChildren; i++) {
    body.getChild(0).removeFromParent();
  }
  
  // 2. Reuse that existing empty paragraph for the Title.
  const titleParagraph = body.getParagraphs()[0];
  titleParagraph.setText('Tag Index');
  titleParagraph.setHeading(DocumentApp.ParagraphHeading.TITLE);
  
  body.appendHorizontalRule();


  // Footer Logic
  let footer = doc.getFooter();
  if (!footer) {
    footer = doc.addFooter();
  }
  
  // 1. Robust Clear: Append safe paragraph, delete old content.
  const originalFooterChildren = footer.getNumChildren();
  footer.appendParagraph("");
  for (let i = 0; i < originalFooterChildren; i++) {
    footer.getChild(0).removeFromParent();
  }
  
  // 2. Reuse that existing empty paragraph for the text.
  const footerTextPara = footer.getParagraphs()[0];
  footerTextPara.setText('Generated by Capit');
  footerTextPara.setLinkUrl("https://markstouttech.com/Capit.html");
  footerTextPara.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  
  // 3. Insert the Horizontal Rule BEFORE the text paragraph (at index 0).
  footer.insertHorizontalRule(0);
  
  // --- FIX END ---


  const startTimeText = 'Index Created at : ' + Utilities.formatDate(startTime, Session.getScriptTimeZone(), "MM/dd/yyyy, h:mm:ss a");
  body.appendParagraph(startTimeText);


  const endTime = new Date();
  const duration = (endTime.getTime() - startTime.getTime()) / 1000;
  const durationText = 'Duration of Run: ' + duration + ' seconds';
  body.appendParagraph(durationText);


  sortedTags.forEach(tag => {
    body.appendParagraph(tag).setHeading(DocumentApp.ParagraphHeading.HEADING2);
    taggedFiles[tag].forEach(fileInfo => {
      const listItem = body.appendListItem(fileInfo.title);
      listItem.setLinkUrl(fileInfo.url);
    });
  });


  doc.saveAndClose();
}


/**
 * Trigger wrapper for Daily Report.
 * Runs around 3 AM and always reports on the previous day (yesterday).
 */
function triggered_dailyReport() {
  const now = new Date();
  const targetDate = new Date(now);
  targetDate.setDate(now.getDate() - 1);

  // Set start to 00:00:00.000 of previous day
  targetDate.setHours(0, 0, 0, 0);
  const startDateTime = new Date(targetDate);

  // Set end to 23:59:59.999 of previous day
  targetDate.setHours(23, 59, 59, 999);
  const endDateTime = new Date(targetDate);

  Logger.log(`Running Daily Report for previous day: ${startDateTime.toLocaleDateString()} (Window: ${startDateTime.toLocaleString()} - ${endDateTime.toLocaleString()})`);
  
  createDailyReport(startDateTime, endDateTime);
  
  Logger.log("Creating/updating Tag Index...");
  triggered_makeTagIndex();
}


/**
 * Trigger wrapper for backing up setup files.
 * Copies all system files (except the "Trigger Code" spreadsheet)
 * into a folder in the "Capit System Backups" folder in root Drive.
 */
function triggered_backupSetupFiles() {
  if (!checkPreferencesFileExists()) {
    Logger.log("Preferences file not found. Skipping backup.");
    return;
  }
  
  Logger.log("Starting triggered_backupSetupFiles...");
  
  try {
    const subFolderName = PREFERENCE_SUB_FOLDER_NAME;
    const systemFolders = DriveApp.getFoldersByName(subFolderName);
    let systemFolderCount = 0;
    let systemFolder = null;
    while (systemFolders.hasNext()) {
      systemFolder = systemFolders.next();
      systemFolderCount++;
    }
    
    if (systemFolderCount === 0) {
      Logger.log(`Backup Error: The system folder "${subFolderName}" was not found.`);
      return;
    }
    if (systemFolderCount > 1) {
      Logger.log(`Backup Error: The system folder "${subFolderName}" exists more than once. Aborting backup.`);
      return;
    }
    
    const files = systemFolder.getFiles();
    const filesToBackup = [];
    while (files.hasNext()) {
      const file = files.next();
      if (file.getName().trim() === "Trigger Code") {
        Logger.log("Skipping backup of the 'Trigger Code' spreadsheet.");
        continue;
      }
      filesToBackup.push(file);
    }
    
    if (filesToBackup.length === 0) {
      Logger.log("No files found in the system folder to backup.");
      return;
    }
    
    const now = new Date();
    const formattedDate = Utilities.formatDate(now, Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
    const backupFolderName = "Capit System Backup-" + formattedDate;
    
    // Get or create "Capit System Backups" in the root of Google Drive
    const rootFolder = DriveApp.getRootFolder();
    const backupFolders = rootFolder.getFoldersByName("Capit System Backups");
    let backupFolder;
    if (backupFolders.hasNext()) {
      backupFolder = backupFolders.next();
    } else {
      backupFolder = rootFolder.createFolder("Capit System Backups");
      Logger.log("Created folder 'Capit System Backups' in root.");
    }
    
    const targetFolder = backupFolder.createFolder(backupFolderName);
    for (const file of filesToBackup) {
      file.makeCopy(targetFolder);
    }
    
    Logger.log(`Successfully backed up system files to folder "${backupFolderName}" in folder "Capit System Backups"`);
  } catch (e) {
    Logger.log(`An error occurred during triggered_backupSetupFiles: ${e.toString()}`);
  }
}


/**
 * Generates a Daily Report Doc listing files created and modified in the given range.
 * Time [HH:mm] is plain text and not part of the clickable link.
 */
function createDailyReport(startDateTime, endDateTime) {
  // Default to Previous Day (yesterday) if no arguments provided
  if (!startDateTime || !endDateTime) {
    const now = new Date();
    const targetDate = new Date(now);
    targetDate.setDate(now.getDate() - 1);
    startDateTime = new Date(targetDate);
    startDateTime.setHours(0, 0, 0, 0);
    endDateTime = new Date(targetDate);
    endDateTime.setHours(23, 59, 59, 999);
    Logger.log("Manual execution detected. Defaulting to Previous Day: " + startDateTime.toLocaleDateString());
  }

  const startTime = new Date();
  const tz = Session.getScriptTimeZone();
  
  const preferences = loadPreferences();
  if (!preferences || !preferences.notesFolder) {
    Logger.log("Notes folder preference (notesFolder) is missing or preferences failed to load. Aborting Daily Report.");
    if (preferences) {
      Logger.log(`Available preference keys loaded: [${Object.keys(preferences).join(", ")}]`);
    }
    return;
  }
  
  const notesFolderName = preferences.notesFolder;
  const folders = DriveApp.getFoldersByName(notesFolderName);
  if (!folders.hasNext()) {
    Logger.log(`Folder '${notesFolderName}' not found.`);
    return;
  }
  const notesFolder = folders.next();
  
  // Daily Reports sub-folder (supports either folder ID or folder name in preferences.dailyReports)
  let reportFolder = null;
  if (preferences.dailyReports) {
    try {
      const candidate = DriveApp.getFolderById(preferences.dailyReports);
      if (candidate && !candidate.isTrashed()) {
        reportFolder = candidate;
      }
    } catch (e) {
      // Not a folder ID; treat as folder name below
    }
  }
  if (!reportFolder) {
    const reportFolderName = preferences.dailyReports || "Daily Reports";
    reportFolder = getOrCreateFolder(notesFolder, reportFolderName);
  }
  
  const dateString = Utilities.formatDate(startDateTime, tz, "yyyy-MM-dd");
  const docTitle = `Daily Chronicle - ${dateString}`;
  
  const startStr = startDateTime.toISOString();
  const endStr = endDateTime.toISOString();
  
  // Dedicated collections for all 8 aligned report sections
  const tasksCompleted = [];
  const tasksCreated = [];
  const eventsCompleted = [];
  const eventsCreated = [];
  const logEvents = [];
  const filesCreated = [];
  const contactsCreatedOrUpdated = [];

  // Master chronological timeline
  const chronologicalEvents = [];
  const allTasks = [];
  
  // Resolve Log folder (supports folder ID or folder name, case-insensitive preference keys)
  let logFolderId = null;
  const rawLogFolderPref = preferences.logFolder || preferences.logfolder || preferences.logsFolder || preferences.logsfolder || "";
  if (rawLogFolderPref) {
    try {
      const candidateLogFolder = DriveApp.getFolderById(rawLogFolderPref);
      if (candidateLogFolder && !candidateLogFolder.isTrashed()) {
        logFolderId = candidateLogFolder.getId();
      }
    } catch (e) {
      // Not an ID; fallback to name lookup
    }
  }
  if (!logFolderId) {
    const logFolderName = rawLogFolderPref || "Logs";
    let logFolders = notesFolder.getFoldersByName(logFolderName);
    if (!logFolders.hasNext()) {
      logFolders = DriveApp.getFoldersByName(logFolderName);
    }
    if (!logFolders.hasNext() && logFolderName !== "Logs") {
      logFolders = notesFolder.getFoldersByName("Logs");
    }
    if (!logFolders.hasNext() && logFolderName !== "Logs") {
      logFolders = DriveApp.getFoldersByName("Logs");
    }
    if (logFolders.hasNext()) {
      logFolderId = logFolders.next().getId();
    }
  }
  
  // Keep CapIt-Configuration -> "Log Files" tab synced with all log spreadsheet IDs
  // so drive.file-scoped clients (Capit-Desktop, Grabit) can read every log sheet via Sheets API.
  if (logFolderId) {
    try {
      syncLogFilesIndex(logFolderId);
    } catch (syncLogErr) {
      Logger.log(`Notice: syncLogFilesIndex failed during Daily Report: ${syncLogErr.toString()}`);
    }
  }

  const systemNames = ["TasksAndLists", "TasksAndLists.json", "Calendar Events", "Calendar Events.json", "Preferences", "Preferences.json", "LogCategories", "LogCategories.json", TASKS_CALENDAR_SPREADSHEET_NAME, COMPLETED_ARCHIVE_SPREADSHEET_NAME];
  
  // --- STEP 3 & STEP 4: Tasks and Lists & Calendar Parsing from Google Sheets ---
  try {
    let tasksSpreadsheet = null;

    // 1. Check preferences for tasksCalendarFileId if configured
    if (preferences.tasksCalendarFileId) {
      try {
        tasksSpreadsheet = SpreadsheetApp.openById(preferences.tasksCalendarFileId);
      } catch (e) {
        Logger.log(`Failed opening tasks spreadsheet by ID (${preferences.tasksCalendarFileId}): ${e.toString()}`);
      }
    }

    // 2. Search inside System Files subfolder
    if (!tasksSpreadsheet) {
      const sysFolderIter = DriveApp.getFoldersByName(PREFERENCE_SUB_FOLDER_NAME);
      if (sysFolderIter.hasNext()) {
        const sysFolder = sysFolderIter.next();
        const files = sysFolder.getFilesByName(TASKS_CALENDAR_SPREADSHEET_NAME);
        if (files.hasNext()) {
          tasksSpreadsheet = SpreadsheetApp.open(files.next());
        }
      }
    }

    // 3. Fallback: Search anywhere in Drive
    if (!tasksSpreadsheet) {
      const files = DriveApp.getFilesByName(TASKS_CALENDAR_SPREADSHEET_NAME);
      if (files.hasNext()) {
        tasksSpreadsheet = SpreadsheetApp.open(files.next());
      }
    }

    if (tasksSpreadsheet) {
      Logger.log(`Loading tasks and calendar events from sheet "${tasksSpreadsheet.getName()}"...`);

      // Helper to locate column index by candidate names
      const findColIdx = (headerRow, names) => {
        for (let i = 0; i < names.length; i++) {
          const idx = headerRow.indexOf(names[i].toLowerCase());
          if (idx !== -1) return idx;
        }
        return -1;
      };

      // A. Load Tasks from "Tasks" tab
      let categoriesContext = null;
      const allSheets = tasksSpreadsheet.getSheets();
      const tasksSheet = tasksSpreadsheet.getSheetByName(TASKS_SHEET_TAB_NAME) ||
                         allSheets.find(s => s.getName().trim().toLowerCase() === TASKS_SHEET_TAB_NAME.toLowerCase());
      if (tasksSheet) {
        const taskData = tasksSheet.getDataRange().getValues();
        if (taskData && taskData.length > 1) {
          const headerRow = taskData[0].map(h => String(h || '').trim().toLowerCase());

          const idIdx = findColIdx(headerRow, ['id']);
          const textIdx = findColIdx(headerRow, ['text', 'title', 'task']);
          const categoryIdIdx = findColIdx(headerRow, ['category_id', 'category', 'list_id', 'list', 'list_name']);
          const compNoteIdx = findColIdx(headerRow, ['completion_note', 'comp_note']);
          const noteIdx = findColIdx(headerRow, ['note']);
          const dcIdx = findColIdx(headerRow, ['date_created', 'created_at']);
          const dcompIdx = findColIdx(headerRow, ['date_completed', 'completed_at']);
          const dpIdx = findColIdx(headerRow, ['date_pending']);

          categoriesContext = loadAppCategoriesContext(
            tasksSpreadsheet,
            allSheets,
            taskData,
            { categoryId: categoryIdIdx },
            null
          );

          for (let r = 1; r < taskData.length; r++) {
            const row = taskData[r];
            const tId = idIdx !== -1 ? String(row[idIdx] || '') : '';
            const tText = textIdx !== -1 ? String(row[textIdx] || '').trim() : '';
            const rawCatId = categoryIdIdx !== -1 ? String(row[categoryIdIdx] || '').trim() : '';
            const tListName = rawCatId
              ? ((categoriesContext && categoriesContext.appListsById[rawCatId] && categoriesContext.appListsById[rawCatId].name) || defaultCategoryDisplayName(rawCatId))
              : '';
            const listTaskText = tListName ? `${tListName}: ${tText}` : tText;
            const tNote = compNoteIdx !== -1 && row[compNoteIdx] ? String(row[compNoteIdx]) : (noteIdx !== -1 ? String(row[noteIdx] || '') : '');

            if (!tText && !tId) continue;

            // 1. Populate allTasks for Step 5 deep scan
            allTasks.push({
              id: tId,
              text: tText,
              listName: tListName
            });

            // 2. Check activity within date range
            const dc = dcIdx !== -1 ? parseSheetDate(row[dcIdx]) : null;
            const dcomp = dcompIdx !== -1 ? parseSheetDate(row[dcompIdx]) : null;
            const dp = dpIdx !== -1 ? parseSheetDate(row[dpIdx]) : null;

            if (dc && dc >= startDateTime && dc <= endDateTime) {
              tasksCreated.push({
                timestamp: dc,
                title: tText,
                listName: tListName,
                text: listTaskText
              });
              chronologicalEvents.push({
                timestamp: dc,
                text: `[Task Created] ${listTaskText}`
              });
            }
            if (dcomp && dcomp >= startDateTime && dcomp <= endDateTime) {
              const noteSuffix = tNote.trim() ? ` — Note: ${tNote.trim()}` : '';
              tasksCompleted.push({
                timestamp: dcomp,
                title: tText,
                listName: tListName,
                note: tNote.trim(),
                text: `${listTaskText}${noteSuffix}`
              });
              chronologicalEvents.push({
                timestamp: dcomp,
                text: `[Task Accomplished] ${listTaskText}${noteSuffix}`
              });
            }
            if (dp && dp >= startDateTime && dp <= endDateTime) {
              chronologicalEvents.push({
                timestamp: dp,
                text: `[Task Pending] ${listTaskText}`
              });
            }
          }
          Logger.log(`Loaded ${allTasks.length} tasks from "${tasksSheet.getName()}" tab.`);
        }
      } else {
        Logger.log(`Tab "${TASKS_SHEET_TAB_NAME}" not found in tasks spreadsheet.`);
      }

      // B. Load Calendar Events from "Calendar Events" tab
      const calSheet = tasksSpreadsheet.getSheetByName(CALENDAR_EVENTS_SHEET_TAB_NAME) ||
                       allSheets.find(s => s.getName().trim().toLowerCase() === CALENDAR_EVENTS_SHEET_TAB_NAME.toLowerCase());
      if (calSheet) {
        const calData = calSheet.getDataRange().getValues();
        if (calData && calData.length > 1) {
          const headerRow = calData[0].map(h => String(h || '').trim().toLowerCase());

          const titleIdx = findColIdx(headerRow, ['title', 'event_title', 'name']);
          const dateIdx = findColIdx(headerRow, ['date', 'event_date']);
          const timeIdx = findColIdx(headerRow, ['time', 'event_time']);
          const compNoteIdx = findColIdx(headerRow, ['completion_note', 'comp_note']);
          const noteIdx = findColIdx(headerRow, ['note']);
          const cCreIdx = findColIdx(headerRow, ['created_at', 'date_created']);
          const cCompIdx = findColIdx(headerRow, ['completed_at', 'date_completed']);
          const cCompletedFlagIdx = findColIdx(headerRow, ['completed']);
          const cStatusIdx = findColIdx(headerRow, ['status']);
          const cCancIdx = findColIdx(headerRow, ['cancelled_at', 'date_cancelled']);

          let calCount = 0;
          for (let r = 1; r < calData.length; r++) {
            const row = calData[r];
            const cTitle = titleIdx !== -1 ? String(row[titleIdx] || '').trim() : 'Unnamed Event';
            const cNote = compNoteIdx !== -1 && row[compNoteIdx] ? String(row[compNoteIdx]) : (noteIdx !== -1 ? String(row[noteIdx] || '') : '');
            let schedDate = '';
            if (dateIdx !== -1 && row[dateIdx]) {
              schedDate = row[dateIdx] instanceof Date
                ? Utilities.formatDate(row[dateIdx], tz, "yyyy-MM-dd")
                : String(row[dateIdx]).trim();
            }
            let schedTime = '';
            if (timeIdx !== -1 && row[timeIdx]) {
              schedTime = row[timeIdx] instanceof Date
                ? Utilities.formatDate(row[timeIdx], tz, "HH:mm")
                : String(row[timeIdx]).trim();
            }
            const schedStr = `${schedDate} ${schedTime}`.trim();
            const schedSuffix = schedStr ? ` (Scheduled: ${schedStr})` : '';

            const cCre = cCreIdx !== -1 ? parseSheetDate(row[cCreIdx]) : null;
            let cComp = cCompIdx !== -1 ? parseSheetDate(row[cCompIdx]) : null;
            const cCanc = cCancIdx !== -1 ? parseSheetDate(row[cCancIdx]) : null;

            // Fallback: if completed flag/status is set without completed_at, use scheduled date/time if it falls on the target day
            if (!cComp && schedDate === dateString) {
              const rawFlag = cCompletedFlagIdx !== -1 ? row[cCompletedFlagIdx] : false;
              const rawStatus = cStatusIdx !== -1 ? String(row[cStatusIdx] || '').trim().toLowerCase() : '';
              const isCompletedFlag = rawFlag === true || String(rawFlag).trim().toLowerCase() === 'true' || rawStatus === 'completed';
              if (isCompletedFlag) {
                cComp = parseSheetDate(schedTime ? `${schedDate} ${schedTime}` : schedDate) || new Date(startDateTime);
              }
            }

            if (cCre && cCre >= startDateTime && cCre <= endDateTime) {
              eventsCreated.push({
                timestamp: cCre,
                title: cTitle,
                scheduled: schedStr,
                text: `${cTitle}${schedSuffix}`
              });
              chronologicalEvents.push({
                timestamp: cCre,
                text: `[Event Created] ${cTitle}${schedSuffix}`
              });
              calCount++;
            }
            if (cComp && cComp >= startDateTime && cComp <= endDateTime) {
              const noteSuffix = cNote.trim() ? ` — Note: ${cNote.trim()}` : '';
              eventsCompleted.push({
                timestamp: cComp,
                title: cTitle,
                note: cNote.trim(),
                text: `${cTitle}${noteSuffix}`
              });
              chronologicalEvents.push({
                timestamp: cComp,
                text: `[Event Completed] ${cTitle}${noteSuffix}`
              });
              calCount++;
            }
            if (cCanc && cCanc >= startDateTime && cCanc <= endDateTime) {
              chronologicalEvents.push({
                timestamp: cCanc,
                text: `[Event Cancelled] ${cTitle}`
              });
              calCount++;
            }
          }
          Logger.log(`Loaded ${calCount} calendar events from "${calSheet.getName()}" tab.`);
        }
      }

      // C. Optional check: Completed Tasks and Events archive sheet
      try {
        let archiveSS = null;
        const sysFolderIter = DriveApp.getFoldersByName(PREFERENCE_SUB_FOLDER_NAME);
        if (sysFolderIter.hasNext()) {
          const sysFolder = sysFolderIter.next();
          const arcFiles = sysFolder.getFilesByName(COMPLETED_ARCHIVE_SPREADSHEET_NAME);
          if (arcFiles.hasNext()) {
            archiveSS = SpreadsheetApp.open(arcFiles.next());
          }
        }
        if (!archiveSS) {
          const arcFiles = DriveApp.getFilesByName(COMPLETED_ARCHIVE_SPREADSHEET_NAME);
          if (arcFiles.hasNext()) {
            archiveSS = SpreadsheetApp.open(arcFiles.next());
          }
        }

        if (archiveSS) {
          const arcSheet = archiveSS.getSheets()[0];
          if (arcSheet) {
            const arcData = arcSheet.getDataRange().getValues();
            if (arcData && arcData.length > 1) {
              const arcHeaderRow = arcData[0].map(h => String(h || '').trim().toLowerCase());
              const arcListIdx = findColIdx(arcHeaderRow, ['task list', 'list_name', 'list', 'list_id', 'category', 'category_id']);

              for (let r = 1; r < arcData.length; r++) {
                const row = arcData[r];
                const dt = parseSheetDate(row[0]);
                if (dt && dt >= startDateTime && dt <= endDateTime) {
                  const itemType = String(row[1] || '').trim().toLowerCase();
                  const itemTitle = String(row[3] || '').trim();
                  const itemNote = String(row[4] || '').trim();
                  const noteSuffix = itemNote ? ` — Note: ${itemNote}` : '';
                  const rawArcList = arcListIdx !== -1 ? String(row[arcListIdx] || '').trim() : '';
                  const arcListName = rawArcList
                    ? ((categoriesContext && categoriesContext.appListsById[rawArcList] && categoriesContext.appListsById[rawArcList].name) || defaultCategoryDisplayName(rawArcList))
                    : '';
                  const arcListTaskText = arcListName ? `${arcListName}: ${itemTitle}` : itemTitle;

                  if (itemType === 'calendar' || itemType === 'calendar event' || itemType === 'event') {
                    const alreadyRecorded = eventsCompleted.some(e => e.title.toLowerCase() === itemTitle.toLowerCase());
                    if (!alreadyRecorded) {
                      eventsCompleted.push({
                        timestamp: dt,
                        title: itemTitle,
                        note: itemNote,
                        text: `${itemTitle}${noteSuffix}`
                      });
                      chronologicalEvents.push({
                        timestamp: dt,
                        text: `[Event Completed] ${itemTitle}${noteSuffix}`
                      });
                    }
                  } else {
                    const alreadyRecorded = tasksCompleted.some(t => t.title.toLowerCase() === itemTitle.toLowerCase());
                    if (!alreadyRecorded) {
                      tasksCompleted.push({
                        timestamp: dt,
                        title: itemTitle,
                        listName: arcListName,
                        note: itemNote,
                        text: `${arcListTaskText}${noteSuffix}`
                      });
                      chronologicalEvents.push({
                        timestamp: dt,
                        text: `[Task Accomplished] ${arcListTaskText}${noteSuffix}`
                      });
                    }
                  }
                }
              }
            }
          }
        }
      } catch (arcEx) {
        Logger.log(`Notice: Archive spreadsheet check skipped or error: ${arcEx.toString()}`);
      }

    } else {
      Logger.log(`Tasks spreadsheet "${TASKS_CALENDAR_SPREADSHEET_NAME}" was not found.`);
    }
  } catch (sheetEx) {
    Logger.log(`Failed loading tasks from Google Sheets: ${sheetEx.toString()}`);
  }

  // --- Contacts Documents Scanning (Contacts / Contracts Folder) ---
  const contactFolderIds = new Set();
  const contactFolders = [];

  // 0. If preferences.contactsFolder or preferences.contractsFolder is a Drive folder ID, resolve directly
  [preferences.contactsFolder, preferences.contractsFolder].filter(Boolean).forEach(val => {
    try {
      const f = DriveApp.getFolderById(val);
      if (f && !f.isTrashed() && !contactFolderIds.has(f.getId())) {
        contactFolderIds.add(f.getId());
        contactFolders.push(f);
      }
    } catch (e) {
      // Not a folder ID; will be searched by name below
    }
  });

  const candidateContactFolderNames = [
    preferences.contractsFolder,
    preferences.contactsFolder,
    "Contracts",
    "contracts",
    "Contacts",
    "contacts"
  ].filter(Boolean);

  // 1. Search inside notesFolder
  candidateContactFolderNames.forEach(folderName => {
    try {
      const subFolders = notesFolder.getFoldersByName(folderName);
      while (subFolders.hasNext()) {
        const f = subFolders.next();
        if (!contactFolderIds.has(f.getId())) {
          contactFolderIds.add(f.getId());
          contactFolders.push(f);
        }
      }
    } catch (e) {
      Logger.log(`Error checking notesFolder subfolder "${folderName}": ${e.toString()}`);
    }
  });

  // 2. Search DriveApp hierarchy
  candidateContactFolderNames.forEach(folderName => {
    try {
      const driveFolders = DriveApp.getFoldersByName(folderName);
      while (driveFolders.hasNext()) {
        const f = driveFolders.next();
        if (!contactFolderIds.has(f.getId())) {
          contactFolderIds.add(f.getId());
          contactFolders.push(f);
        }
      }
    } catch (e) {
      Logger.log(`Error searching Drive for folder "${folderName}": ${e.toString()}`);
    }
  });

  // 3. Scan files inside the found contact folder(s)
  contactFolders.forEach(folder => {
    try {
      const files = folder.getFiles();
      while (files.hasNext()) {
        const file = files.next();
        const createdDate = file.getDateCreated();
        const updatedDate = file.getLastUpdated();

        const isCreatedInRange = (createdDate >= startDateTime && createdDate <= endDateTime);
        const isUpdatedInRange = (updatedDate >= startDateTime && updatedDate <= endDateTime);

        if (isCreatedInRange || isUpdatedInRange) {
          const docName = file.getName();
          const alreadyExists = contactsCreatedOrUpdated.some(c => c.id === file.getId());
          if (!alreadyExists) {
            const timestamp = isCreatedInRange ? createdDate : updatedDate;
            const actionLabel = isCreatedInRange ? "Created" : "Updated";

            contactsCreatedOrUpdated.push({
              id: file.getId(),
              timestamp: timestamp,
              name: docName,
              action: actionLabel,
              url: file.getUrl(),
              text: `[${actionLabel}] ${docName}`
            });

            chronologicalEvents.push({
              timestamp: timestamp,
              text: `[Contact ${actionLabel}] ${docName}`,
              url: file.getUrl()
            });
          }
        }
      }
    } catch (e) {
      Logger.log(`Error scanning contact folder "${folder.getName()}": ${e.toString()}`);
    }
  });

  Logger.log(`Loaded ${contactsCreatedOrUpdated.length} contact document(s) created or updated.`);
  
  // --- STEP 1: Document & File Creations ---
  const creationsQuery = `modifiedDate >= '${startStr}' and trashed = false`;
  const creationsIter = DriveApp.searchFiles(creationsQuery);
  while (creationsIter.hasNext()) {
    const file = creationsIter.next();
    const createdDate = file.getDateCreated();
    if (createdDate < startDateTime || createdDate > endDateTime) continue;
    
    const fileName = file.getName();
    const mime = file.getMimeType();
    if (mime === 'application/vnd.google-apps.folder') continue;
    
    // Exclusions
    if (systemNames.indexOf(fileName) !== -1 || fileName === PREFERENCE_FILE_NAME || fileName === PREFERENCE_SPREADSHEET_NAME) continue;
    
    // Exclude if in log folder or contact/contract folder
    const parents = file.getParents();
    let inLogFolder = false;
    let inContactFolder = false;
    while (parents.hasNext()) {
      const pId = parents.next().getId();
      if (pId === logFolderId) {
        inLogFolder = true;
        break;
      }
      if (contactFolderIds.has(pId)) {
        inContactFolder = true;
        break;
      }
    }
    if (inLogFolder || inContactFolder) continue;
    
    filesCreated.push({
      timestamp: createdDate,
      name: fileName,
      url: file.getUrl(),
      text: fileName
    });

    chronologicalEvents.push({
      timestamp: createdDate,
      text: `[File Created] ${fileName}`,
      url: file.getUrl()
    });
  }
  
  // --- STEP 2: Spreadsheet Updates (Log Events Created Today) ---
  // Files in the Logs folder updated during (or after) the target day; report rows whose date/time matches the target day.
  const seenLogKeys = new Set();
  if (logFolderId) {
    const logFolder = DriveApp.getFolderById(logFolderId);
    const sheetsIter = logFolder.getFilesByType(MimeType.GOOGLE_SHEETS);
    let checkedLogSheets = 0;
    while (sheetsIter.hasNext()) {
      const sheetFile = sheetsIter.next();
      const updated = sheetFile.getLastUpdated();
      // Include any log sheet updated on or after startDateTime (covers sheets updated on target day even if updated again after midnight)
      if (updated >= startDateTime) {
        checkedLogSheets++;
        const fileName = sheetFile.getName();
        try {
          const spreadsheet = SpreadsheetApp.openById(sheetFile.getId());
          const sheets = spreadsheet.getSheets();
          sheets.forEach(sh => {
            const tabName = sh.getName();
            const logName = (fileName.toLowerCase().startsWith("log - ") && tabName.toLowerCase() !== "sheet1")
              ? tabName
              : fileName;
            const range = sh.getDataRange();
            const values = range.getValues();
            values.forEach(row => {
              const parsed = parseDateTimeAndText(row);
              if (parsed) {
                const ts = parsed.timestamp;
                const tsDateStr = Utilities.formatDate(ts, tz, "yyyy-MM-dd");
                if ((ts >= startDateTime && ts <= endDateTime) || tsDateStr === dateString) {
                  const dtStr = parsed.hasTime
                    ? Utilities.formatDate(ts, tz, "yyyy-MM-dd HH:mm")
                    : dateString;
                  const logKey = `${dtStr}|${logName.toLowerCase()}|${parsed.text.toLowerCase()}`;
                  if (!seenLogKeys.has(logKey)) {
                    seenLogKeys.add(logKey);
                    logEvents.push({
                      timestamp: ts,
                      hideTimePrefix: true,
                      logName: logName,
                      note: parsed.text,
                      text: `${dtStr}: ${logName}: ${parsed.text}`
                    });
                    chronologicalEvents.push({
                      timestamp: ts,
                      text: `[Log Event] ${logName}: ${parsed.text}`
                    });
                  }
                }
              }
            });
          });
        } catch (e) {
          Logger.log(`Error parsing spreadsheet log ${fileName}: ${e.toString()}`);
        }
      }
    }
    Logger.log(`Checked ${checkedLogSheets} updated log spreadsheet(s) in Logs folder; captured ${logEvents.length} log event(s).`);
  } else {
    Logger.log("Warning: Logs folder could not be resolved; skipping Log Events.");
  }
  
  // --- STEP 5: Advanced Document Parsing (Deep Scan) ---
  const modifiedQuery = `mimeType = 'application/vnd.google-apps.document' and modifiedDate >= '${startStr}' and modifiedDate <= '${endStr}' and trashed = false`;
  const modifiedIter = DriveApp.searchFiles(modifiedQuery);
  while (modifiedIter.hasNext()) {
    const docFile = modifiedIter.next();
    const docName = docFile.getName();
    
    // Check if created in range (already handled in Step 1)
    const createdDate = docFile.getDateCreated();
    if (createdDate >= startDateTime && createdDate <= endDateTime) {
      continue;
    }
    
    // Skip system files
    if (systemNames.indexOf(docName) !== -1 || docName === PREFERENCE_FILE_NAME || docName === PREFERENCE_SPREADSHEET_NAME) {
      continue;
    }
    
    // Skip if in log folder or contact/contract folder
    const parents = docFile.getParents();
    let inLogFolder = false;
    let inContactFolder = false;
    while (parents.hasNext()) {
      const pId = parents.next().getId();
      if (pId === logFolderId) {
        inLogFolder = true;
        break;
      }
      if (contactFolderIds.has(pId)) {
        inContactFolder = true;
        break;
      }
    }
    if (inLogFolder || inContactFolder) continue;
    
    try {
      const doc = DocumentApp.openById(docFile.getId());
      const docText = doc.getBody().getText();
      
      // 1. Location Notes
      if (docName.startsWith("Location-")) {
        const lines = docText.split('\n').map(l => l.trim()).filter(l => l.length > 0);
        const addressInfo = lines.join(", ");
        chronologicalEvents.push({
          timestamp: docFile.getLastUpdated(),
          text: `[Location Update] (${docName}): ${addressInfo}`,
          url: docFile.getUrl()
        });
      }
      
      // 2. Linked Notes
      allTasks.forEach(task => {
        if (task.text && (docText.includes(task.id) || docText.includes(task.text))) {
          const listPrefix = task.listName ? `${task.listName}: ` : '';
          chronologicalEvents.push({
            timestamp: docFile.getLastUpdated(),
            text: `[Linked Note] Document "${docName}" is associated with Task "${listPrefix}${task.text}"`,
            url: docFile.getUrl()
          });
        }
      });
      
      // 3. Timestamped Entries
      const dateRegex = /Date:\s*(\d{4})[-/](\d{2})[-/](\d{2})\s+(\d{2}):(\d{2})([^\n]*)/g;
      let match;
      while ((match = dateRegex.exec(docText)) !== null) {
        const year = parseInt(match[1], 10);
        const month = parseInt(match[2], 10) - 1;
        const day = parseInt(match[3], 10);
        const hour = parseInt(match[4], 10);
        const minute = parseInt(match[5], 10);
        const entryTime = new Date(year, month, day, hour, minute);
        
        if (entryTime >= startDateTime && entryTime <= endDateTime) {
          const entryText = match[6].trim() || "Notes Entry";
          chronologicalEvents.push({
            timestamp: entryTime,
            text: `[Doc Entry] (${docName}): ${entryText}`,
            url: docFile.getUrl()
          });
        }
      }
    } catch (e) {
      Logger.log(`Error deep scanning doc ${docName}: ${e.toString()}`);
    }
  }
  
  // Sort all collections chronologically (24-hour normalized)
  const sortByTimestamp = (a, b) => a.timestamp.getTime() - b.timestamp.getTime();
  tasksCompleted.sort(sortByTimestamp);
  tasksCreated.sort(sortByTimestamp);
  eventsCompleted.sort(sortByTimestamp);
  eventsCreated.sort(sortByTimestamp);
  logEvents.sort(sortByTimestamp);
  filesCreated.sort(sortByTimestamp);
  contactsCreatedOrUpdated.sort(sortByTimestamp);
  chronologicalEvents.sort(sortByTimestamp);
  
  // --- Create Google Doc Report ---
  const doc = DocumentApp.create(docTitle);
  const file = DriveApp.getFileById(doc.getId());
  
  reportFolder.addFile(file);
  DriveApp.getRootFolder().removeFile(file);
  
  const body = doc.getBody();
  
  // Style page background (light theme: #FFFFFF)
  body.setBackgroundColor("#FFFFFF");
  
  // Title Setup
  const titleParagraph = body.getParagraphs()[0];
  titleParagraph.setText(`Daily Chronicle: ${dateString}`);
  titleParagraph.setHeading(DocumentApp.ParagraphHeading.TITLE);
  
  const titleText = titleParagraph.editAsText();
  titleText.setForegroundColor("#000000");
  titleText.setFontSize(24);
  titleText.setBold(true);
  
  // Horizontal Rule (styled as standard divider)
  body.appendHorizontalRule();
  
  // Time and duration stats
  const endTime = new Date();
  const duration = (endTime.getTime() - startTime.getTime()) / 1000;
  
  const statsPara = body.appendParagraph(`Report Generated: ${new Date().toLocaleString()} | Run Duration: ${duration}s`);
  const statsText = statsPara.editAsText();
  statsText.setForegroundColor("#666666");
  statsText.setFontSize(10);
  statsText.setItalic(true);
  
  body.appendParagraph(""); // Space

  // Helper to render each section consistently
  const appendChronicleSection = (headingText, items, emptyMessage) => {
    const headingPara = body.appendParagraph(headingText);
    headingPara.setHeading(DocumentApp.ParagraphHeading.HEADING2);
    const headingTextObj = headingPara.editAsText();
    headingTextObj.setForegroundColor("#1A237E");
    headingTextObj.setFontSize(13);
    headingTextObj.setBold(true);

    if (!items || items.length === 0) {
      const emptyPara = body.appendParagraph(emptyMessage || "None");
      const emptyText = emptyPara.editAsText();
      emptyText.setForegroundColor("#757575");
      emptyText.setFontSize(10);
      emptyText.setItalic(true);
    } else {
      items.forEach(item => {
        const p = body.appendParagraph("");
        if (item.timestamp && !item.hideTimePrefix) {
          const timeStr = Utilities.formatDate(item.timestamp, tz, "HH:mm");
          const timeRun = p.appendText(`[${timeStr}] `);
          timeRun.setForegroundColor("#2E7D32");
          timeRun.setBold(true);
          timeRun.setFontSize(11);
        }
        
        const textRun = p.appendText(item.text);
        textRun.setForegroundColor("#000000");
        textRun.setFontSize(11);
        
        if (item.url) {
          p.appendText(" ");
          const linkText = p.appendText("(Link)");
          linkText.setLinkUrl(item.url);
          linkText.setForegroundColor("#1976D2");
          linkText.setUnderline(true);
          linkText.setFontSize(11);
        }
      });
    }
    body.appendParagraph(""); // Space between sections
  };

  // 1. Tasks Accomplished Today (list:task)
  appendChronicleSection("Tasks Accomplished Today", tasksCompleted, "No tasks accomplished today.");

  // 2. Tasks Created Today (list:task)
  appendChronicleSection("Tasks Created Today", tasksCreated, "No tasks created today.");

  // 3. Calendar Events Completed Today (event)
  appendChronicleSection("Calendar Events Completed Today", eventsCompleted, "No calendar events completed today.");

  // 4. Calendar Events Created Today (event)
  appendChronicleSection("Calendar Events Created Today", eventsCreated, "No calendar events created today.");

  // 5. Log Events Created Today (datetime:Log Name:Note)
  appendChronicleSection("Log Events Created Today", logEvents, "No log events created today.");

  // 6. Files Created
  appendChronicleSection("Files Created", filesCreated, "No files created today.");

  // 7. Contacts Created or Updated
  appendChronicleSection("Contacts Created or Updated", contactsCreatedOrUpdated, "No contacts created or updated today.");

  // 8. Chronological View of all Tasks, Events, Files and Log Entries
  body.appendHorizontalRule();
  body.appendParagraph("");
  appendChronicleSection("Chronological View of all Tasks, Events, Files and Log Entries", chronologicalEvents, "No tasks, events, files, or log entries recorded today.");
  
  // Footer
  body.appendParagraph("").appendHorizontalRule();
  const footerPara = body.appendParagraph("Generated by Capit");
  footerPara.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  const footerText = footerPara.editAsText();
  footerText.setLinkUrl("https://markstouttech.com/Capit.html");
  footerText.setForegroundColor("#888888");
  footerText.setFontSize(10);
  footerText.setBold(true);
  
  doc.saveAndClose();
}


/**
 * Syncs all Google Spreadsheets inside the Logs folder into the "Log Files" tab
 * of CapIt-Configuration (columns: Log Name | Sheet ID | Last Updated).
 * This allows drive.file-scoped clients (Capit-Desktop, Grabit) to read all log sheets
 * via the Google Sheets API regardless of which app created each sheet.
 * Can also be run manually once from the Apps Script editor to backfill existing logs.
 */
function syncLogFilesIndex(optionalLogFolderId) {
  const preferences = loadPreferences();
  if (!preferences) {
    Logger.log("syncLogFilesIndex: Could not load preferences.");
    return 0;
  }

  let logFolder = null;
  if (optionalLogFolderId) {
    try {
      const f = DriveApp.getFolderById(optionalLogFolderId);
      if (f && !f.isTrashed()) logFolder = f;
    } catch (e) {}
  }

  if (!logFolder) {
    const rawLogPref = preferences.logFolder || preferences.logfolder || preferences.logsFolder || preferences.logsfolder || "";
    if (rawLogPref) {
      try {
        const f = DriveApp.getFolderById(rawLogPref);
        if (f && !f.isTrashed()) logFolder = f;
      } catch (e) {}
    }
    if (!logFolder && preferences.notesFolder) {
      const nfIter = DriveApp.getFoldersByName(preferences.notesFolder);
      if (nfIter.hasNext()) {
        const nf = nfIter.next();
        const subIter = nf.getFoldersByName(rawLogPref || "Logs");
        if (subIter.hasNext()) {
          logFolder = subIter.next();
        } else if (rawLogPref && rawLogPref !== "Logs") {
          const defIter = nf.getFoldersByName("Logs");
          if (defIter.hasNext()) logFolder = defIter.next();
        }
      }
    }
    if (!logFolder) {
      const globalIter = DriveApp.getFoldersByName("Logs");
      if (globalIter.hasNext()) logFolder = globalIter.next();
    }
  }

  if (!logFolder) {
    Logger.log("syncLogFilesIndex: Logs folder not found.");
    return 0;
  }

  // Locate CapIt-Configuration spreadsheet
  let configSS = null;
  try {
    const activeSS = SpreadsheetApp.getActiveSpreadsheet();
    if (activeSS && (activeSS.getName() === PREFERENCE_SPREADSHEET_NAME || activeSS.getSheetByName(PREFERENCE_SHEET_TAB_NAME))) {
      configSS = activeSS;
    }
  } catch (e) {}

  if (!configSS) {
    const files = DriveApp.getFilesByName(PREFERENCE_SPREADSHEET_NAME);
    while (files.hasNext()) {
      const file = files.next();
      if (file.getMimeType() === MimeType.GOOGLE_SHEETS) {
        try {
          const tempSS = SpreadsheetApp.open(file);
          if (tempSS.getSheetByName(PREFERENCE_SHEET_TAB_NAME)) {
            configSS = tempSS;
            break;
          }
        } catch (e) {}
      }
    }
  }

  if (!configSS) {
    Logger.log(`syncLogFilesIndex: Spreadsheet "${PREFERENCE_SPREADSHEET_NAME}" not found.`);
    return 0;
  }

  const tz = Session.getScriptTimeZone();
  const rows = [];
  const sheetsIter = logFolder.getFilesByType(MimeType.GOOGLE_SHEETS);
  while (sheetsIter.hasNext()) {
    const f = sheetsIter.next();
    if (f.isTrashed()) continue;
    rows.push([
      f.getName(),
      f.getId(),
      Utilities.formatDate(f.getLastUpdated(), tz, "yyyy-MM-dd'T'HH:mm:ss'Z'")
    ]);
  }
  rows.sort((a, b) => a[0].toLowerCase().localeCompare(b[0].toLowerCase()));

  let logFilesSheet = configSS.getSheetByName(LOG_FILES_SHEET_TAB_NAME);
  if (!logFilesSheet) {
    logFilesSheet = configSS.insertSheet(LOG_FILES_SHEET_TAB_NAME);
  }
  logFilesSheet.clearContents();
  const output = [["Log Name", "Sheet ID", "Last Updated"]].concat(rows);
  logFilesSheet.getRange(1, 1, output.length, 3).setValues(output);

  Logger.log(`syncLogFilesIndex: Indexed ${rows.length} log spreadsheet(s) into "${PREFERENCE_SPREADSHEET_NAME}" -> "${LOG_FILES_SHEET_TAB_NAME}".`);
  return rows.length;
}


/**
 * Daily Chronicle function (alias for createDailyReport).
 */
function dailyChronicle(startDateTime, endDateTime) {
  return createDailyReport(startDateTime, endDateTime);
}


/**
 * Parses a date or timestamp value from a Google Sheets cell.
 * Handles Date objects, ISO strings, YYYY-MM-DD HH:mm:ss, and YYYY-MM-DD.
 */
function parseSheetDate(val) {
  if (!val) return null;
  if (val instanceof Date) {
    return isNaN(val.getTime()) ? null : val;
  }
  if (typeof val === 'string') {
    const s = val.trim();
    if (!s) return null;
    const formatted = s.includes('T') || s.includes(' ') ? s.replace(' ', 'T') : (s.length === 10 ? s + 'T00:00:00' : s);
    const d = new Date(formatted);
    if (!isNaN(d.getTime())) return d;
    const d2 = new Date(s);
    if (!isNaN(d2.getTime())) return d2;
  }
  return null;
}


/**
 * Robust datetime parser that parses rows of log spreadsheets.
 * Supports Date objects, YYYY-MM-DD HH:mm(:ss) (with optional AM/PM),
 * MM-dd-yyyy / MM/dd/yyyy HH:mm(:ss) (with optional comma & AM/PM),
 * 2-digit years, date-only + adjacent time column, and ISO timestamps.
 */
function parseDateTimeAndText(row) {
  if (!row || row.length === 0) return null;
  const firstHeader = String(row[0] || '').trim().toLowerCase();
  if (firstHeader === 'timestamp' || firstHeader === 'date' || firstHeader === 'date/time' || firstHeader === 'datetime') {
    return null;
  }

  const applyAmPm = (hour, ampm) => {
    if (!ampm) return hour;
    const ap = ampm.toUpperCase();
    if (ap === 'PM' && hour !== 12) return hour + 12;
    if (ap === 'AM' && hour === 12) return 0;
    return hour;
  };

  const parseTimeOnly = (val) => {
    if (val instanceof Date && !isNaN(val.getTime())) {
      return { hour: val.getHours(), minute: val.getMinutes(), second: val.getSeconds() };
    }
    if (typeof val !== 'string') return null;
    const m = val.trim().match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?(?:\.\d+)?\s*(AM|PM)?$/i);
    if (!m) return null;
    const hour = applyAmPm(parseInt(m[1], 10), m[4]);
    const minute = parseInt(m[2], 10);
    const second = m[3] ? parseInt(m[3], 10) : 0;
    if (hour < 0 || hour > 23 || minute < 0 || minute > 59) return null;
    return { hour: hour, minute: minute, second: second };
  };

  let timestamp = null;
  let hasTime = false;
  let tsColIdx = -1;
  let timeColIdx = -1;

  for (let i = 0; i < row.length; i++) {
    let val = row[i];
    if (val instanceof Date) {
      if (!isNaN(val.getTime())) {
        timestamp = val;
        hasTime = (val.getHours() !== 0 || val.getMinutes() !== 0 || val.getSeconds() !== 0);
        tsColIdx = i;
        break;
      }
    } else if (typeof val === 'string' && val.trim() !== '') {
      const s = val.trim().replace(/,\s+/g, ' ').replace(/\s+/g, ' ');

      // 1. YYYY-MM-DD[T ]HH:mm(:ss)(.ms) [AM/PM]
      const isoMatch = s.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})[T\s]+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?(?:\.\d+)?\s*(AM|PM)?/i);
      if (isoMatch) {
        const year = parseInt(isoMatch[1], 10);
        const month = parseInt(isoMatch[2], 10) - 1;
        const day = parseInt(isoMatch[3], 10);
        const hour = applyAmPm(parseInt(isoMatch[4], 10), isoMatch[7]);
        const minute = parseInt(isoMatch[5], 10);
        const second = isoMatch[6] ? parseInt(isoMatch[6], 10) : 0;
        const d = new Date(year, month, day, hour, minute, second);
        if (!isNaN(d.getTime())) {
          timestamp = d;
          hasTime = true;
          tsColIdx = i;
          break;
        }
      }

      // 2. MM-dd-yyyy or MM/dd/yyyy (2- or 4-digit year) + HH:mm(:ss)(.ms) [AM/PM]
      const mdyMatch = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})\s+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?(?:\.\d+)?\s*(AM|PM)?/i);
      if (mdyMatch) {
        const month = parseInt(mdyMatch[1], 10) - 1;
        const day = parseInt(mdyMatch[2], 10);
        let year = parseInt(mdyMatch[3], 10);
        if (year < 100) year += 2000;
        const hour = applyAmPm(parseInt(mdyMatch[4], 10), mdyMatch[7]);
        const minute = parseInt(mdyMatch[5], 10);
        const second = mdyMatch[6] ? parseInt(mdyMatch[6], 10) : 0;
        const d = new Date(year, month, day, hour, minute, second);
        if (!isNaN(d.getTime())) {
          timestamp = d;
          hasTime = true;
          tsColIdx = i;
          break;
        }
      }

      // 3. Date-only YYYY-MM-DD
      const isoDateOnly = s.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/);
      if (isoDateOnly) {
        const d = new Date(parseInt(isoDateOnly[1], 10), parseInt(isoDateOnly[2], 10) - 1, parseInt(isoDateOnly[3], 10), 0, 0, 0);
        if (!isNaN(d.getTime())) {
          timestamp = d;
          hasTime = false;
          tsColIdx = i;
          break;
        }
      }

      // 4. Date-only MM-dd-yyyy or MM/dd/yy
      const mdyDateOnly = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})$/);
      if (mdyDateOnly) {
        let year = parseInt(mdyDateOnly[3], 10);
        if (year < 100) year += 2000;
        const d = new Date(year, parseInt(mdyDateOnly[1], 10) - 1, parseInt(mdyDateOnly[2], 10), 0, 0, 0);
        if (!isNaN(d.getTime())) {
          timestamp = d;
          hasTime = false;
          tsColIdx = i;
          break;
        }
      }
    }
  }

  if (timestamp) {
    // If date-only, check if the next column holds a standalone time
    if (!hasTime && tsColIdx + 1 < row.length) {
      const tOnly = parseTimeOnly(row[tsColIdx + 1]);
      if (tOnly) {
        timestamp = new Date(
          timestamp.getFullYear(),
          timestamp.getMonth(),
          timestamp.getDate(),
          tOnly.hour,
          tOnly.minute,
          tOnly.second
        );
        hasTime = true;
        timeColIdx = tsColIdx + 1;
      }
    }

    let bodyParts = [];
    for (let i = 0; i < row.length; i++) {
      if (i === tsColIdx || i === timeColIdx) continue;
      let val = row[i];
      if (val !== null && val !== undefined && String(val).trim() !== '') {
        bodyParts.push(String(val).trim());
      }
    }
    const text = bodyParts.join(" - ");
    return { timestamp: timestamp, hasTime: hasTime, text: text };
  }
  return null;
}


/**
 * Simple trigger that runs when the spreadsheet is opened.
 * Reads preferences and shows the Notes folder in cell A4 and the Date Format in cell A5.
 */
function onOpen() {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    
    // Set static preference metadata in A9 and A10
    sheet.getRange("A9").setValue(PREFERENCE_SPREADSHEET_NAME);
    sheet.getRange("A10").setValue(PREFERENCE_SHEET_TAB_NAME);


    const preferences = loadPreferences();
    if (preferences) {
      sheet.getRange("A4").setValue(preferences.notesFolder || "");
      sheet.getRange("A5").setValue(preferences.dateFormat || "");
    } else {
      sheet.getRange("A4").setValue("Error: Preferences file not found");
      sheet.getRange("A5").setValue("");
    }
  } catch (e) {
    try {
      const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
      sheet.getRange("A4").setValue("Error: " + e.message);
      sheet.getRange("A5").setValue("");
    } catch (sheetError) {
      Logger.log("Failed to write error to sheet: " + sheetError.toString());
    }
  }
}


// --- TWO-WAY CALENDAR SYNC (App <-> Google Calendar) ---

const CALENDAR_SYNC_MAP_PROPERTY = 'QNS_CALENDAR_SYNC_MAP';


/**
 * Triggered two-way sync between CapIt ("Calendar Events" sheet) and Google Calendar.
 * - App -> Google Calendar: creates, updates, and deletes (cancelled) events.
 * - Google Calendar -> App: adds future/upcoming events (never past events), updates
 *   modified events, and marks deleted Google Calendar events as cancelled in the sheet.
 */
function triggered_syncCalendar() {
  if (!checkPreferencesFileExists()) { return; }
  Logger.log("Starting triggered_syncCalendar (two-way: App <-> Google Calendar).");

  const preferences = loadPreferences();
  if (!preferences) {
    Logger.log("Failed to load preferences. Aborting calendar sync.");
    return;
  }

  const tasksSpreadsheet = findTasksCalendarSpreadsheet(preferences);
  if (!tasksSpreadsheet) {
    Logger.log(`Tasks/Calendar spreadsheet "${TASKS_CALENDAR_SPREADSHEET_NAME}" not found. Aborting calendar sync.`);
    return;
  }

  const allSheets = tasksSpreadsheet.getSheets();
  const calSheet = tasksSpreadsheet.getSheetByName(CALENDAR_EVENTS_SHEET_TAB_NAME) ||
                   allSheets.find(s => s.getName().trim().toLowerCase() === CALENDAR_EVENTS_SHEET_TAB_NAME.toLowerCase());
  if (!calSheet) {
    Logger.log(`Tab "${CALENDAR_EVENTS_SHEET_TAB_NAME}" not found in "${tasksSpreadsheet.getName()}". Aborting calendar sync.`);
    return;
  }

  let calendar = null;
  const preferredCalId = preferences.googleCalendarId || preferences.calendarId;
  if (preferredCalId) {
    try {
      calendar = CalendarApp.getCalendarById(String(preferredCalId).trim());
    } catch (e) {
      Logger.log(`Could not open calendar by ID "${preferredCalId}": ${e.toString()}`);
    }
  }
  if (!calendar) {
    calendar = CalendarApp.getDefaultCalendar();
  }
  if (!calendar) {
    Logger.log("Could not access user's Google Calendar. Aborting calendar sync.");
    return;
  }

  const calData = calSheet.getDataRange().getValues();
  if (!calData || calData.length === 0) {
    Logger.log("Calendar Events sheet is empty (no header row). Aborting.");
    return;
  }

  const headerRow = calData[0].map(h => String(h || '').trim().toLowerCase());
  const findColIdx = (names) => {
    for (let i = 0; i < names.length; i++) {
      const idx = headerRow.indexOf(names[i].toLowerCase());
      if (idx !== -1) return idx;
    }
    return -1;
  };

  const colIdx = {
    id: findColIdx(['id', 'event_id']),
    account: findColIdx(['account']),
    title: findColIdx(['title', 'event_title', 'name', 'summary']),
    status: findColIdx(['status']),
    eventDate: findColIdx(['event_date', 'start_date', 'date']),
    eventTime: findColIdx(['event_time', 'start_time', 'time']),
    endDate: findColIdx(['end_date']),
    endTime: findColIdx(['end_time']),
    location: findColIdx(['location', 'address']),
    note: findColIdx(['note', 'description', 'notes']),
    noteLink: findColIdx(['note_link', 'link', 'url']),
    tag: findColIdx(['tag', 'category']),
    alarm: findColIdx(['alarm_datetime']),
    assocNote: findColIdx(['associated_note_id']),
    createdAt: findColIdx(['created_at', 'date_created']),
    cancelledAt: findColIdx(['cancelled_at', 'date_cancelled']),
    repeat: findColIdx(['repeat_json', 'repeat'])
  };

  if (colIdx.title === -1 || colIdx.eventDate === -1) {
    Logger.log("Calendar Events sheet is missing required 'title' or 'event_date' column. Aborting.");
    return;
  }

  const tz = Session.getScriptTimeZone();
  const userAccount = preferences.yourGmailAddress ? String(preferences.yourGmailAddress).trim().toLowerCase() : '';
  const syncMap = loadCalendarSyncMap();
  let mapDirty = false;

  let createdInGcal = 0;
  let updatedInGcal = 0;
  let deletedInGcal = 0;
  let addedFromGcal = 0;
  let updatedFromGcal = 0;
  let cancelledFromGcal = 0;
  let skippedCount = 0;

  const appRowByAppId = {};
  const gcalIdToAppId = {};
  const pushedToGcalAppIds = new Set();

  // --- DIRECTION 1: App ("Calendar Events" sheet) -> Google Calendar ---
  for (let r = 1; r < calData.length; r++) {
    const row = calData[r];
    const rowTitle = String(row[colIdx.title] || '').trim();
    const rawEventDate = row[colIdx.eventDate];

    if (!rowTitle && !rawEventDate) continue;

    if (colIdx.account !== -1 && userAccount) {
      const rowAccount = String(row[colIdx.account] || '').trim().toLowerCase();
      if (rowAccount && rowAccount !== userAccount) continue;
    }

    const rawId = colIdx.id !== -1 ? String(row[colIdx.id] || '').trim() : '';
    const appEventId = rawId || `row_${r}_${rowTitle}_${String(rawEventDate)}`;
    const status = colIdx.status !== -1 ? String(row[colIdx.status] || 'open').trim().toLowerCase() : 'open';
    const existingSync = syncMap[appEventId] || null;

    appRowByAppId[appEventId] = { rowNumber: r + 1, row: row };

    if (status === 'cancelled') {
      if (existingSync && existingSync.gcalId) {
        try {
          const gcalEvent = calendar.getEventById(existingSync.gcalId);
          if (gcalEvent) {
            if (gcalEvent.isRecurringEvent()) {
              gcalEvent.getEventSeries().deleteEventSeries();
            } else {
              gcalEvent.deleteEvent();
            }
            deletedInGcal++;
          }
        } catch (delErr) {
          Logger.log(`Error deleting cancelled Google Calendar event "${rowTitle}": ${delErr.toString()}`);
        }
        delete syncMap[appEventId];
        mapDirty = true;
      } else {
        skippedCount++;
      }
      continue;
    }

    const rawEventTime = colIdx.eventTime !== -1 ? row[colIdx.eventTime] : null;
    const rawEndDate = colIdx.endDate !== -1 ? row[colIdx.endDate] : null;
    const rawEndTime = colIdx.endTime !== -1 ? row[colIdx.endTime] : null;

    const parsedTiming = buildCalendarEventTiming(rawEventDate, rawEventTime, rawEndDate, rawEndTime);
    if (!parsedTiming) {
      Logger.log(`Skipping event "${rowTitle}" (row ${r + 1}): invalid or missing event_date.`);
      skippedCount++;
      continue;
    }

    const location = colIdx.location !== -1 ? String(row[colIdx.location] || '').trim() : '';
    const note = colIdx.note !== -1 ? String(row[colIdx.note] || '').trim() : '';
    const noteLink = colIdx.noteLink !== -1 ? String(row[colIdx.noteLink] || '').trim() : '';
    const tag = colIdx.tag !== -1 ? String(row[colIdx.tag] || '').trim() : '';
    const assocNoteId = colIdx.assocNote !== -1 ? String(row[colIdx.assocNote] || '').trim() : '';
    const repeatJsonStr = colIdx.repeat !== -1 ? String(row[colIdx.repeat] || '').trim() : '';
    const alarmDate = colIdx.alarm !== -1 ? parseSheetDate(row[colIdx.alarm]) : null;

    const description = buildEventDescription(note, tag, noteLink, assocNoteId);
    const appHash = computeEventSyncHash({
      title: rowTitle,
      status: status,
      isAllDay: parsedTiming.isAllDay,
      startMs: parsedTiming.start.getTime(),
      endMs: parsedTiming.end.getTime(),
      location: location,
      description: description,
      repeatJson: repeatJsonStr,
      alarmMs: alarmDate ? alarmDate.getTime() : 0
    });
    const expectedGcalHash = computeGcalFieldsHash(
      rowTitle,
      parsedTiming.isAllDay,
      parsedTiming.start.getTime(),
      parsedTiming.end.getTime(),
      location,
      description
    );

    let gcalEvent = null;
    if (existingSync && existingSync.gcalId) {
      try {
        gcalEvent = calendar.getEventById(existingSync.gcalId);
      } catch (lookupErr) {
        gcalEvent = null;
      }
    }

    // If previously synced, unchanged in App, but missing in GCal -> deleted in Google Calendar
    if (existingSync && existingSync.gcalId && !gcalEvent && existingSync.hash === appHash) {
      if (colIdx.status !== -1) {
        calSheet.getRange(r + 1, colIdx.status + 1).setValue('cancelled');
      }
      if (colIdx.cancelledAt !== -1) {
        calSheet.getRange(r + 1, colIdx.cancelledAt + 1).setValue(Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss'));
      }
      delete syncMap[appEventId];
      mapDirty = true;
      cancelledFromGcal++;
      continue;
    }

    if (gcalEvent) {
      gcalIdToAppId[gcalEvent.getId()] = appEventId;
      if (existingSync && existingSync.hash === appHash) {
        continue; // Unchanged in App; Direction 2 will check if GCal changed
      }
    }

    // If completed and never synced, skip creating historical completed events
    if (!gcalEvent && status === 'completed') {
      skippedCount++;
      continue;
    }

    const eventOptions = {
      description: description,
      location: location
    };

    try {
      if (gcalEvent) {
        if (gcalEvent.isRecurringEvent()) {
          const series = gcalEvent.getEventSeries();
          series.setTitle(rowTitle);
          series.setDescription(description);
          series.setLocation(location);
          applyEventReminder(series, parsedTiming.start, alarmDate);
        } else {
          gcalEvent.setTitle(rowTitle);
          if (parsedTiming.isAllDay) {
            gcalEvent.setAllDayDates(parsedTiming.start, parsedTiming.end);
          } else {
            gcalEvent.setTime(parsedTiming.start, parsedTiming.end);
          }
          gcalEvent.setDescription(description);
          gcalEvent.setLocation(location);
          applyEventReminder(gcalEvent, parsedTiming.start, alarmDate);
        }
        syncMap[appEventId] = { gcalId: gcalEvent.getId(), hash: appHash, gcalHash: expectedGcalHash };
        gcalIdToAppId[gcalEvent.getId()] = appEventId;
        pushedToGcalAppIds.add(appEventId);
        mapDirty = true;
        updatedInGcal++;
      } else {
        const recurrence = buildCalendarRecurrence(repeatJsonStr);
        let createdObj = null;

        if (recurrence) {
          if (parsedTiming.isAllDay) {
            createdObj = calendar.createAllDayEventSeries(rowTitle, parsedTiming.start, recurrence, eventOptions);
          } else {
            createdObj = calendar.createEventSeries(rowTitle, parsedTiming.start, parsedTiming.end, recurrence, eventOptions);
          }
        } else {
          if (parsedTiming.isAllDay) {
            createdObj = calendar.createAllDayEvent(rowTitle, parsedTiming.start, parsedTiming.end, eventOptions);
          } else {
            createdObj = calendar.createEvent(rowTitle, parsedTiming.start, parsedTiming.end, eventOptions);
          }
        }

        if (createdObj) {
          try {
            createdObj.setTag('capitEventId', appEventId);
          } catch (tagErr) {
            Logger.log(`Warning: Could not set tag on Google Calendar event "${rowTitle}": ${tagErr.toString()}`);
          }
          applyEventReminder(createdObj, parsedTiming.start, alarmDate);
          const createdId = createdObj.getId();
          syncMap[appEventId] = { gcalId: createdId, hash: appHash, gcalHash: expectedGcalHash };
          gcalIdToAppId[createdId] = appEventId;
          pushedToGcalAppIds.add(appEventId);
          mapDirty = true;
          createdInGcal++;
        }
      }
    } catch (syncErr) {
      Logger.log(`ERROR syncing event "${rowTitle}" (ID: ${appEventId}) to Google Calendar: ${syncErr.toString()}`);
    }
  }

  // --- DIRECTION 2: Google Calendar -> App ("Calendar Events" sheet, upcoming events only) ---
  try {
    const now = new Date();
    const todayMidnight = new Date(now.getFullYear(), now.getMonth(), now.getDate());
    const windowEnd = new Date(now.getTime() + 365 * 24 * 60 * 60 * 1000);
    const gcalEvents = calendar.getEvents(todayMidnight, windowEnd);
    const processedSeriesIds = new Set();

    for (let i = 0; i < gcalEvents.length; i++) {
      const gcalEvent = gcalEvents[i];
      const gcalId = gcalEvent.getId();
      const isAllDay = gcalEvent.isAllDayEvent();
      const gcalTiming = extractGcalEventTiming(gcalEvent, isAllDay);

      const gcalTitle = String(gcalEvent.getTitle() || 'Untitled Event').trim();
      const gcalLocation = String(gcalEvent.getLocation() || '').trim();
      const gcalDescription = String(gcalEvent.getDescription() || '').trim();
      const currentGcalHash = computeGcalFieldsHash(
        gcalTitle,
        isAllDay,
        gcalTiming.start.getTime(),
        gcalTiming.end.getTime(),
        gcalLocation,
        gcalDescription
      );

      let mappedAppId = gcalIdToAppId[gcalId] || null;
      if (!mappedAppId) {
        try {
          const taggedId = gcalEvent.getTag('capitEventId');
          if (taggedId && appRowByAppId[taggedId]) {
            mappedAppId = taggedId;
          }
        } catch (tagReadErr) {
          // Ignore if tag cannot be read
        }
      }

      if (mappedAppId && appRowByAppId[mappedAppId]) {
        // Already linked to an App row: pull updates if GCal changed and App didn't just push
        if (pushedToGcalAppIds.has(mappedAppId)) continue;

        const existingSync = syncMap[mappedAppId];
        if (existingSync && existingSync.gcalHash === currentGcalHash) {
          continue;
        }

        const rowInfo = appRowByAppId[mappedAppId];
        const rowNum = rowInfo.rowNumber;
        const cleanNote = stripAutoDescriptionMetadata(gcalDescription);

        updateSheetRowFromGcal(calSheet, rowNum, colIdx, gcalTitle, gcalTiming, gcalLocation, cleanNote, tz);

        const row = rowInfo.row;
        const status = colIdx.status !== -1 ? String(row[colIdx.status] || 'open').trim().toLowerCase() : 'open';
        const noteLink = colIdx.noteLink !== -1 ? String(row[colIdx.noteLink] || '').trim() : '';
        const tag = colIdx.tag !== -1 ? String(row[colIdx.tag] || '').trim() : '';
        const assocNoteId = colIdx.assocNote !== -1 ? String(row[colIdx.assocNote] || '').trim() : '';
        const repeatJsonStr = colIdx.repeat !== -1 ? String(row[colIdx.repeat] || '').trim() : '';
        const alarmDate = colIdx.alarm !== -1 ? parseSheetDate(row[colIdx.alarm]) : null;
        const rebuiltDesc = buildEventDescription(cleanNote, tag, noteLink, assocNoteId);

        const updatedAppHash = computeEventSyncHash({
          title: gcalTitle,
          status: status,
          isAllDay: isAllDay,
          startMs: gcalTiming.start.getTime(),
          endMs: gcalTiming.end.getTime(),
          location: gcalLocation,
          description: rebuiltDesc,
          repeatJson: repeatJsonStr,
          alarmMs: alarmDate ? alarmDate.getTime() : 0
        });

        syncMap[mappedAppId] = { gcalId: gcalId, hash: updatedAppHash, gcalHash: currentGcalHash };
        mapDirty = true;
        updatedFromGcal++;
        continue;
      }

      // New event from Google Calendar: do NOT add any past events
      if (isAllDay) {
        if (gcalTiming.start.getTime() < todayMidnight.getTime()) continue;
      } else {
        if (gcalTiming.start.getTime() < now.getTime()) continue;
      }

      // Deduplicate recurring series so we don't insert every future occurrence as a separate row
      if (gcalEvent.isRecurringEvent()) {
        try {
          const seriesId = gcalEvent.getEventSeries().getId();
          if (processedSeriesIds.has(seriesId)) continue;
          processedSeriesIds.add(seriesId);
        } catch (seriesErr) {
          // Fallback to single occurrence if series ID unavailable
        }
      }

      const newAppId = 'gcal_' + Utilities.getUuid().replace(/-/g, '').substring(0, 16);
      const newRow = new Array(headerRow.length).fill('');

      if (colIdx.id !== -1) newRow[colIdx.id] = newAppId;
      if (colIdx.account !== -1) newRow[colIdx.account] = preferences.yourGmailAddress || '';
      if (colIdx.title !== -1) newRow[colIdx.title] = gcalTitle;
      if (colIdx.status !== -1) newRow[colIdx.status] = 'open';
      if (colIdx.eventDate !== -1) newRow[colIdx.eventDate] = Utilities.formatDate(gcalTiming.start, tz, 'yyyy-MM-dd');
      if (colIdx.eventTime !== -1) newRow[colIdx.eventTime] = isAllDay ? '' : Utilities.formatDate(gcalTiming.start, tz, 'HH:mm');

      const sheetEndDate = isAllDay
        ? new Date(gcalTiming.end.getFullYear(), gcalTiming.end.getMonth(), gcalTiming.end.getDate() - 1)
        : gcalTiming.end;
      if (colIdx.endDate !== -1) newRow[colIdx.endDate] = Utilities.formatDate(sheetEndDate, tz, 'yyyy-MM-dd');
      if (colIdx.endTime !== -1) newRow[colIdx.endTime] = isAllDay ? '' : Utilities.formatDate(gcalTiming.end, tz, 'HH:mm');
      if (colIdx.location !== -1) newRow[colIdx.location] = gcalLocation;
      if (colIdx.note !== -1) newRow[colIdx.note] = gcalDescription;
      if (colIdx.createdAt !== -1) newRow[colIdx.createdAt] = Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm:ss');

      calSheet.appendRow(newRow);

      try {
        gcalEvent.setTag('capitEventId', newAppId);
      } catch (tagSetErr) {
        // Read-only or shared calendar event; mapping in syncMap still prevents duplicates
      }

      const newAppHash = computeEventSyncHash({
        title: gcalTitle,
        status: 'open',
        isAllDay: isAllDay,
        startMs: gcalTiming.start.getTime(),
        endMs: gcalTiming.end.getTime(),
        location: gcalLocation,
        description: gcalDescription,
        repeatJson: '',
        alarmMs: 0
      });

      syncMap[newAppId] = { gcalId: gcalId, hash: newAppHash, gcalHash: currentGcalHash };
      gcalIdToAppId[gcalId] = newAppId;
      mapDirty = true;
      addedFromGcal++;
    }
  } catch (pullErr) {
    Logger.log(`ERROR pulling events from Google Calendar: ${pullErr.toString()}`);
  }

  if (mapDirty) {
    saveCalendarSyncMap(syncMap);
  }

  Logger.log(
    `triggered_syncCalendar completed. ` +
    `App->GCal [Created: ${createdInGcal}, Updated: ${updatedInGcal}, Deleted: ${deletedInGcal}], ` +
    `GCal->App [Added: ${addedFromGcal}, Updated: ${updatedFromGcal}, Cancelled: ${cancelledFromGcal}], ` +
    `Skipped: ${skippedCount}.`
  );
}


/**
 * Extracts normalized { isAllDay, start, end } timing from a Google Calendar event.
 */
function extractGcalEventTiming(gcalEvent, isAllDay) {
  if (isAllDay) {
    const startRaw = gcalEvent.getAllDayStartDate();
    const endRaw = gcalEvent.getAllDayEndDate();
    const start = new Date(startRaw.getFullYear(), startRaw.getMonth(), startRaw.getDate());
    const end = new Date(endRaw.getFullYear(), endRaw.getMonth(), endRaw.getDate());
    return { isAllDay: true, start: start, end: end };
  }
  return {
    isAllDay: false,
    start: gcalEvent.getStartTime(),
    end: gcalEvent.getEndTime()
  };
}


/**
 * Updates an existing row in the "Calendar Events" sheet from a modified Google Calendar event.
 */
function updateSheetRowFromGcal(calSheet, rowNum, colIdx, title, timing, location, note, tz) {
  if (colIdx.title !== -1) calSheet.getRange(rowNum, colIdx.title + 1).setValue(title);
  if (colIdx.eventDate !== -1) calSheet.getRange(rowNum, colIdx.eventDate + 1).setValue(Utilities.formatDate(timing.start, tz, 'yyyy-MM-dd'));
  if (colIdx.eventTime !== -1) calSheet.getRange(rowNum, colIdx.eventTime + 1).setValue(timing.isAllDay ? '' : Utilities.formatDate(timing.start, tz, 'HH:mm'));

  const sheetEndDate = timing.isAllDay
    ? new Date(timing.end.getFullYear(), timing.end.getMonth(), timing.end.getDate() - 1)
    : timing.end;
  if (colIdx.endDate !== -1) calSheet.getRange(rowNum, colIdx.endDate + 1).setValue(Utilities.formatDate(sheetEndDate, tz, 'yyyy-MM-dd'));
  if (colIdx.endTime !== -1) calSheet.getRange(rowNum, colIdx.endTime + 1).setValue(timing.isAllDay ? '' : Utilities.formatDate(timing.end, tz, 'HH:mm'));
  if (colIdx.location !== -1) calSheet.getRange(rowNum, colIdx.location + 1).setValue(location);
  if (colIdx.note !== -1) calSheet.getRange(rowNum, colIdx.note + 1).setValue(note);
}


/**
 * Strips auto-appended Tag/Link/Associated Note metadata lines from a Google Calendar description.
 */
function stripAutoDescriptionMetadata(description) {
  if (!description) return '';
  return description
    .split(/\n\n/)
    .filter(part => !/^(Tag|Link|Associated Note):\s/.test(part.trim()))
    .join('\n\n')
    .trim();
}


/**
 * Computes a hash of the core Google Calendar event fields for two-way change detection.
 */
function computeGcalFieldsHash(title, isAllDay, startMs, endMs, location, description) {
  return computeEventSyncHash({
    title: title,
    isAllDay: isAllDay,
    startMs: startMs,
    endMs: endMs,
    location: location,
    description: description
  });
}


/**
 * Locates the CapIt-Tasks-And-Calendar spreadsheet from preferences or Google Drive.
 */
function findTasksCalendarSpreadsheet(preferences) {
  if (preferences && preferences.tasksCalendarFileId) {
    try {
      return SpreadsheetApp.openById(preferences.tasksCalendarFileId);
    } catch (e) {
      Logger.log(`Failed opening tasks spreadsheet by ID (${preferences.tasksCalendarFileId}): ${e.toString()}`);
    }
  }

  const sysFolderIter = DriveApp.getFoldersByName(PREFERENCE_SUB_FOLDER_NAME);
  if (sysFolderIter.hasNext()) {
    const sysFolder = sysFolderIter.next();
    const files = sysFolder.getFilesByName(TASKS_CALENDAR_SPREADSHEET_NAME);
    if (files.hasNext()) {
      return SpreadsheetApp.open(files.next());
    }
  }

  const files = DriveApp.getFilesByName(TASKS_CALENDAR_SPREADSHEET_NAME);
  if (files.hasNext()) {
    return SpreadsheetApp.open(files.next());
  }

  return null;
}


/**
 * Parses a time value from a Google Sheets cell (Date object or HH:MM[:SS] / 12h string).
 * Returns { hours, minutes, seconds } or null if empty/invalid.
 */
function parseSheetTimeComponents(val) {
  if (val === null || val === undefined || val === '') return null;
  if (val instanceof Date) {
    if (isNaN(val.getTime())) return null;
    return { hours: val.getHours(), minutes: val.getMinutes(), seconds: val.getSeconds() };
  }
  const s = String(val).trim();
  if (!s) return null;

  const match = s.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?$/i);
  if (!match) return null;

  let hours = parseInt(match[1], 10);
  const minutes = parseInt(match[2], 10);
  const seconds = match[3] ? parseInt(match[3], 10) : 0;
  const meridiem = match[4] ? match[4].toUpperCase() : null;

  if (meridiem === 'PM' && hours < 12) hours += 12;
  if (meridiem === 'AM' && hours === 12) hours = 0;

  if (hours < 0 || hours > 23 || minutes < 0 || minutes > 59 || seconds < 0 || seconds > 59) {
    return null;
  }
  return { hours: hours, minutes: minutes, seconds: seconds };
}


/**
 * Combines sheet date and time cells into { isAllDay, start, end } Date objects.
 */
function buildCalendarEventTiming(rawEventDate, rawEventTime, rawEndDate, rawEndTime) {
  const startDateObj = parseSheetDate(rawEventDate);
  if (!startDateObj) return null;

  const startTimeParts = parseSheetTimeComponents(rawEventTime);
  const endDateObj = parseSheetDate(rawEndDate);
  const endTimeParts = parseSheetTimeComponents(rawEndTime);

  if (!startTimeParts) {
    const startAllDay = new Date(startDateObj.getFullYear(), startDateObj.getMonth(), startDateObj.getDate());
    const endBase = endDateObj || startAllDay;
    // CalendarApp all-day end date is exclusive
    const endAllDay = new Date(endBase.getFullYear(), endBase.getMonth(), endBase.getDate() + 1);
    return { isAllDay: true, start: startAllDay, end: endAllDay };
  }

  const start = new Date(
    startDateObj.getFullYear(),
    startDateObj.getMonth(),
    startDateObj.getDate(),
    startTimeParts.hours,
    startTimeParts.minutes,
    startTimeParts.seconds
  );

  let end = null;
  if (endDateObj && endTimeParts) {
    end = new Date(
      endDateObj.getFullYear(),
      endDateObj.getMonth(),
      endDateObj.getDate(),
      endTimeParts.hours,
      endTimeParts.minutes,
      endTimeParts.seconds
    );
  } else if (endTimeParts) {
    end = new Date(
      startDateObj.getFullYear(),
      startDateObj.getMonth(),
      startDateObj.getDate(),
      endTimeParts.hours,
      endTimeParts.minutes,
      endTimeParts.seconds
    );
    if (end.getTime() <= start.getTime()) {
      end.setDate(end.getDate() + 1);
    }
  } else if (endDateObj) {
    end = new Date(
      endDateObj.getFullYear(),
      endDateObj.getMonth(),
      endDateObj.getDate(),
      startTimeParts.hours,
      startTimeParts.minutes,
      startTimeParts.seconds
    );
  }

  if (!end || end.getTime() <= start.getTime()) {
    end = new Date(start.getTime() + 60 * 60 * 1000);
  }

  return { isAllDay: false, start: start, end: end };
}


/**
 * Formats event metadata into a Google Calendar description string.
 */
function buildEventDescription(note, tag, noteLink, assocNoteId) {
  const parts = [];
  if (note) parts.push(note);
  if (tag) parts.push(`Tag: ${tag}`);
  if (noteLink) parts.push(`Link: ${noteLink}`);
  if (assocNoteId) parts.push(`Associated Note: https://docs.google.com/document/d/${assocNoteId}`);
  return parts.join('\n\n');
}


/**
 * Converts a CapIt repeat_json string into a CalendarApp EventRecurrence, or null.
 */
function buildCalendarRecurrence(repeatJsonStr) {
  if (!repeatJsonStr) return null;
  try {
    const rule = JSON.parse(repeatJsonStr);
    if (!rule || !rule.frequency) return null;

    const recurrence = CalendarApp.newRecurrence();
    const freq = String(rule.frequency).trim().toLowerCase();
    let recRule = null;

    if (freq === 'daily') recRule = recurrence.addDailyRule();
    else if (freq === 'weekly') recRule = recurrence.addWeeklyRule();
    else if (freq === 'monthly') recRule = recurrence.addMonthlyRule();
    else if (freq === 'yearly') recRule = recurrence.addYearlyRule();
    else return null;

    const interval = parseInt(rule.interval, 10);
    if (!isNaN(interval) && interval > 1) {
      recRule.interval(interval);
    }

    const ends = rule.ends ? String(rule.ends).trim().toLowerCase() : 'never';
    if (ends === 'on date' && rule.end_date) {
      const untilDate = parseSheetDate(rule.end_date);
      if (untilDate) recRule.until(untilDate);
    } else if (ends === 'after' && rule.end_occurrences) {
      const count = parseInt(rule.end_occurrences, 10);
      if (!isNaN(count) && count > 0) recRule.times(count);
    }

    return recurrence;
  } catch (e) {
    Logger.log(`Invalid repeat_json "${repeatJsonStr}": ${e.toString()}`);
    return null;
  }
}


/**
 * Applies a popup reminder to a CalendarEvent or CalendarEventSeries if alarmDate is valid.
 */
function applyEventReminder(gcalObj, startDate, alarmDate) {
  if (!gcalObj || !alarmDate || !startDate) return;
  try {
    const diffMinutes = Math.round((startDate.getTime() - alarmDate.getTime()) / 60000);
    if (diffMinutes >= 0 && diffMinutes <= 40320) {
      gcalObj.removeAllReminders();
      gcalObj.addPopupReminder(diffMinutes);
    }
  } catch (e) {
    Logger.log(`Could not apply reminder: ${e.toString()}`);
  }
}


/**
 * Computes a deterministic hash string for change detection during one-way sync.
 */
function computeEventSyncHash(fields) {
  const payload = JSON.stringify(fields);
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, payload);
  return digest.map(b => ('0' + (b & 0xFF).toString(16)).slice(-2)).join('');
}


/**
 * Loads the appEventId -> { gcalId, hash } sync map from Script Properties.
 */
function loadCalendarSyncMap() {
  try {
    const raw = PropertiesService.getScriptProperties().getProperty(CALENDAR_SYNC_MAP_PROPERTY);
    return raw ? JSON.parse(raw) : {};
  } catch (e) {
    Logger.log(`Error loading calendar sync map: ${e.toString()}`);
    return {};
  }
}


/**
 * Persists the appEventId -> { gcalId, hash } sync map to Script Properties.
 */
function saveCalendarSyncMap(syncMap) {
  try {
    PropertiesService.getScriptProperties().setProperty(CALENDAR_SYNC_MAP_PROPERTY, JSON.stringify(syncMap));
  } catch (e) {
    Logger.log(`Error saving calendar sync map: ${e.toString()}`);
  }
}


// --- TWO-WAY TASKS SYNC (App <-> Google Tasks, per-list) ---

const TASKS_SYNC_MAP_PROPERTY = 'QNS_TASKS_SYNC_MAP';
const CATEGORIES_SHEET_TAB_NAMES = ['Categories', 'Lists', 'Task Lists'];


/**
 * Triggered two-way sync between CapIt ("Tasks" & "Categories" sheets) and Google Tasks.
 * - Creates a Google Tasks list for each list/category in the app.
 * - Syncs tasks two-way between each list in the app and its corresponding Google Tasks list.
 */
function triggered_synctasks() {
  if (!checkPreferencesFileExists()) { return; }
  Logger.log("Starting triggered_synctasks (two-way: App <-> Google Tasks).");

  if (typeof Tasks === 'undefined' || !Tasks.Tasklists || !Tasks.Tasks) {
    Logger.log("Google Tasks API Advanced Service is not enabled. Enable 'Tasks API' under Services in the Apps Script editor. Aborting.");
    return;
  }

  const preferences = loadPreferences();
  if (!preferences) {
    Logger.log("Failed to load preferences. Aborting tasks sync.");
    return;
  }

  const tasksSpreadsheet = findTasksCalendarSpreadsheet(preferences);
  if (!tasksSpreadsheet) {
    Logger.log(`Tasks/Calendar spreadsheet "${TASKS_CALENDAR_SPREADSHEET_NAME}" not found. Aborting tasks sync.`);
    return;
  }

  const allSheets = tasksSpreadsheet.getSheets();
  const tasksSheet = tasksSpreadsheet.getSheetByName(TASKS_SHEET_TAB_NAME) ||
                     allSheets.find(s => s.getName().trim().toLowerCase() === TASKS_SHEET_TAB_NAME.toLowerCase());
  if (!tasksSheet) {
    Logger.log(`Tab "${TASKS_SHEET_TAB_NAME}" not found in "${tasksSpreadsheet.getName()}". Aborting tasks sync.`);
    return;
  }

  const taskData = tasksSheet.getDataRange().getValues();
  if (!taskData || taskData.length === 0) {
    Logger.log("Tasks sheet is empty (no header row). Aborting.");
    return;
  }

  const headerRow = taskData[0].map(h => String(h || '').trim().toLowerCase());
  const findColIdx = (names) => {
    for (let i = 0; i < names.length; i++) {
      const idx = headerRow.indexOf(names[i].toLowerCase());
      if (idx !== -1) return idx;
    }
    return -1;
  };

  const colIdx = {
    id: findColIdx(['id', 'task_id']),
    account: findColIdx(['account']),
    categoryId: findColIdx(['category_id', 'category', 'list_id', 'list', 'list_name']),
    text: findColIdx(['text', 'title', 'task']),
    note: findColIdx(['note', 'description', 'notes']),
    url: findColIdx(['url', 'link']),
    status: findColIdx(['status']),
    isCancelled: findColIdx(['is_cancelled', 'cancelled']),
    dateCreated: findColIdx(['date_created', 'created_at']),
    dateCompleted: findColIdx(['date_completed', 'completed_at']),
    dateCancelled: findColIdx(['date_cancelled', 'cancelled_at']),
    compNote: findColIdx(['completion_note', 'comp_note']),
    alarm: findColIdx(['alarm_datetime']),
    assocNote: findColIdx(['associated_note_id'])
  };

  if (colIdx.text === -1) {
    Logger.log("Tasks sheet is missing required 'text' (or 'title'/'task') column. Aborting.");
    return;
  }

  const tz = Session.getScriptTimeZone();
  const userAccount = preferences.yourGmailAddress ? String(preferences.yourGmailAddress).trim().toLowerCase() : '';
  const syncState = loadTasksSyncMap();
  const listSyncMap = syncState.lists;
  const taskSyncMap = syncState.tasks;
  let mapDirty = false;

  // 1. Load app lists from Categories/Lists tab (if present) and distinct category_id values in Tasks
  const categoriesContext = loadAppCategoriesContext(tasksSpreadsheet, allSheets, taskData, colIdx, userAccount);

  // 2. Sync Lists two-way (create a Google Tasks list for each app list)
  const listResolution = syncGoogleTaskListsTwoWay(
    categoriesContext,
    listSyncMap,
    preferences,
    tz
  );
  if (listResolution.mapDirty) {
    mapDirty = true;
  }

  const eligibleGtaskLists = listResolution.eligibleGtaskLists;
  if (eligibleGtaskLists.length === 0) {
    Logger.log("No Google Tasks lists found. Aborting tasks sync.");
    return;
  }

  const defaultGtaskList = eligibleGtaskLists[0];
  const appListIdToGtaskListId = listResolution.appListIdToGtaskListId;
  const gtaskListIdToAppListId = listResolution.gtaskListIdToAppListId;

  // 3. Pre-fetch all tasks from each eligible Google Tasks list
  const gtasksByListId = {};
  const gtaskById = {};
  for (let i = 0; i < eligibleGtaskLists.length; i++) {
    const tl = eligibleGtaskLists[i];
    const items = fetchAllTasksInList(tl.id);
    gtasksByListId[tl.id] = items;
    for (let j = 0; j < items.length; j++) {
      gtaskById[items[j].id] = { task: items[j], taskListId: tl.id };
    }
  }

  let createdInGtasks = 0;
  let updatedInGtasks = 0;
  let deletedInGtasks = 0;
  let addedFromGtasks = 0;
  let updatedFromGtasks = 0;
  let cancelledFromGtasks = 0;
  let skippedCount = 0;

  const appRowByAppId = {};
  const gtaskIdToAppId = {};
  const pushedToGtasksAppIds = new Set();

  // --- DIRECTION 1: App ("Tasks" sheet) -> Google Tasks ---
  for (let r = 1; r < taskData.length; r++) {
    const row = taskData[r];
    const taskTitle = String(row[colIdx.text] || '').trim();
    if (!taskTitle) continue;

    if (colIdx.account !== -1 && userAccount) {
      const rowAccount = String(row[colIdx.account] || '').trim().toLowerCase();
      if (rowAccount && rowAccount !== userAccount) continue;
    }

    const rawId = colIdx.id !== -1 ? String(row[colIdx.id] || '').trim() : '';
    const appTaskId = rawId || `task_row_${r}_${taskTitle}`;
    const rawStatus = colIdx.status !== -1 ? String(row[colIdx.status] || 'open').trim().toLowerCase() : 'open';
    const isCancelledFlag = colIdx.isCancelled !== -1 && (
      row[colIdx.isCancelled] === true ||
      String(row[colIdx.isCancelled]).trim().toLowerCase() === 'true' ||
      row[colIdx.isCancelled] === 1
    );
    const isCancelled = rawStatus === 'cancelled' || isCancelledFlag;
    const completedDate = colIdx.dateCompleted !== -1 ? parseSheetDate(row[colIdx.dateCompleted]) : null;
    const isCompleted = rawStatus === 'completed' || Boolean(completedDate);

    const rawCategory = colIdx.categoryId !== -1 ? String(row[colIdx.categoryId] || '').trim() : '';
    const targetListId = (rawCategory && appListIdToGtaskListId[rawCategory])
      ? appListIdToGtaskListId[rawCategory]
      : defaultGtaskList.id;

    const existingSync = taskSyncMap[appTaskId] || null;
    appRowByAppId[appTaskId] = { rowNumber: r + 1, row: row };

    if (isCancelled) {
      if (existingSync && existingSync.gtaskId) {
        const listId = existingSync.taskListId || targetListId;
        if (gtaskById[existingSync.gtaskId]) {
          try {
            Tasks.Tasks.remove(listId, existingSync.gtaskId);
            delete gtaskById[existingSync.gtaskId];
            deletedInGtasks++;
          } catch (delErr) {
            Logger.log(`Note: Could not remove cancelled Google Task "${taskTitle}": ${delErr.toString()}`);
          }
        }
        delete taskSyncMap[appTaskId];
        mapDirty = true;
      } else {
        skippedCount++;
      }
      continue;
    }

    const note = colIdx.note !== -1 ? String(row[colIdx.note] || '').trim() : '';
    const url = colIdx.url !== -1 ? String(row[colIdx.url] || '').trim() : '';
    const assocNoteId = colIdx.assocNote !== -1 ? String(row[colIdx.assocNote] || '').trim() : '';
    const compNote = colIdx.compNote !== -1 ? String(row[colIdx.compNote] || '').trim() : '';
    const alarmDate = colIdx.alarm !== -1 ? parseSheetDate(row[colIdx.alarm]) : null;

    const gtaskNotes = buildGoogleTaskNotes(note, url, assocNoteId, compNote);
    const gtaskStatus = isCompleted ? 'completed' : 'needsAction';
    const dueIso = alarmDate ? alarmDate.toISOString() : '';

    const appHash = computeEventSyncHash({
      title: taskTitle,
      notes: gtaskNotes,
      status: gtaskStatus,
      due: dueIso,
      listId: targetListId
    });
    const expectedGtaskHash = computeGtaskFieldsHash(taskTitle, gtaskNotes, gtaskStatus, dueIso, targetListId);

    const gtaskEntry = (existingSync && existingSync.gtaskId) ? gtaskById[existingSync.gtaskId] : null;

    // If previously synced, unchanged in App, and deleted in Google Tasks -> cancel in App
    if (existingSync && existingSync.gtaskId && !gtaskEntry && existingSync.hash === appHash) {
      if (colIdx.status !== -1) {
        tasksSheet.getRange(r + 1, colIdx.status + 1).setValue('cancelled');
      }
      if (colIdx.isCancelled !== -1) {
        tasksSheet.getRange(r + 1, colIdx.isCancelled + 1).setValue(true);
      }
      if (colIdx.dateCancelled !== -1) {
        tasksSheet.getRange(r + 1, colIdx.dateCancelled + 1).setValue(Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss'));
      }
      delete taskSyncMap[appTaskId];
      mapDirty = true;
      cancelledFromGtasks++;
      continue;
    }

    if (gtaskEntry) {
      gtaskIdToAppId[gtaskEntry.task.id] = appTaskId;
      if (existingSync && existingSync.hash === appHash) {
        continue; // Unchanged in App; Direction 2 will check if Google Tasks changed
      }
    }

    // Skip historical completed tasks that were never synced
    if (!gtaskEntry && isCompleted) {
      skippedCount++;
      continue;
    }

    const taskResource = {
      title: taskTitle,
      notes: gtaskNotes,
      status: gtaskStatus
    };
    if (dueIso) {
      taskResource.due = dueIso;
    }
    if (isCompleted && completedDate) {
      taskResource.completed = completedDate.toISOString();
    }

    try {
      if (gtaskEntry) {
        const oldListId = gtaskEntry.taskListId;
        if (oldListId === targetListId) {
          Tasks.Tasks.patch(taskResource, targetListId, gtaskEntry.task.id);
          taskSyncMap[appTaskId] = {
            gtaskId: gtaskEntry.task.id,
            taskListId: targetListId,
            hash: appHash,
            gtaskHash: expectedGtaskHash
          };
          gtaskIdToAppId[gtaskEntry.task.id] = appTaskId;
          pushedToGtasksAppIds.add(appTaskId);
          mapDirty = true;
          updatedInGtasks++;
        } else {
          // Task moved to a different list in the App: remove from old list and insert into target list
          try {
            Tasks.Tasks.remove(oldListId, gtaskEntry.task.id);
          } catch (remErr) {
            Logger.log(`Note: Could not remove task "${taskTitle}" from previous list: ${remErr.toString()}`);
          }
          const moved = Tasks.Tasks.insert(taskResource, targetListId);
          if (moved && moved.id) {
            delete gtaskIdToAppId[gtaskEntry.task.id];
            taskSyncMap[appTaskId] = {
              gtaskId: moved.id,
              taskListId: targetListId,
              hash: appHash,
              gtaskHash: expectedGtaskHash
            };
            gtaskIdToAppId[moved.id] = appTaskId;
            pushedToGtasksAppIds.add(appTaskId);
            mapDirty = true;
            updatedInGtasks++;
          }
        }
      } else {
        const inserted = Tasks.Tasks.insert(taskResource, targetListId);
        if (inserted && inserted.id) {
          taskSyncMap[appTaskId] = {
            gtaskId: inserted.id,
            taskListId: targetListId,
            hash: appHash,
            gtaskHash: expectedGtaskHash
          };
          gtaskIdToAppId[inserted.id] = appTaskId;
          pushedToGtasksAppIds.add(appTaskId);
          mapDirty = true;
          createdInGtasks++;
        }
      }
    } catch (syncErr) {
      Logger.log(`ERROR syncing task "${taskTitle}" (ID: ${appTaskId}) to Google Tasks: ${syncErr.toString()}`);
    }
  }

  // --- DIRECTION 2: Google Tasks -> App ("Tasks" sheet) ---
  const now = new Date();
  for (let i = 0; i < eligibleGtaskLists.length; i++) {
    const tl = eligibleGtaskLists[i];
    const items = gtasksByListId[tl.id] || [];
    const appCategoryId = gtaskListIdToAppListId[tl.id] || tl.title;

    for (let j = 0; j < items.length; j++) {
      const gtask = items[j];
      if (!gtask || gtask.deleted) continue;

      const gtaskTitle = String(gtask.title || '').trim();
      if (!gtaskTitle) continue;

      const gtaskNotes = String(gtask.notes || '').trim();
      const gtaskStatus = String(gtask.status || 'needsAction').trim();
      const gtaskDue = gtask.due ? String(gtask.due).trim() : '';
      const currentGtaskHash = computeGtaskFieldsHash(gtaskTitle, gtaskNotes, gtaskStatus, gtaskDue, tl.id);

      const mappedAppId = gtaskIdToAppId[gtask.id] || null;
      if (mappedAppId && appRowByAppId[mappedAppId]) {
        if (pushedToGtasksAppIds.has(mappedAppId)) continue;

        const existingSync = taskSyncMap[mappedAppId];
        if (existingSync && existingSync.gtaskHash === currentGtaskHash) {
          continue;
        }

        const rowInfo = appRowByAppId[mappedAppId];
        const rowNum = rowInfo.rowNumber;
        const cleanNote = stripGoogleTaskNoteMetadata(gtaskNotes);
        const isDone = gtaskStatus === 'completed';
        const appStatus = isDone ? 'completed' : 'open';
        const completedTs = (isDone && gtask.completed) ? parseSheetDate(gtask.completed) : null;
        const dueDateObj = gtaskDue ? parseSheetDate(gtaskDue) : null;

        if (colIdx.text !== -1) tasksSheet.getRange(rowNum, colIdx.text + 1).setValue(gtaskTitle);
        if (colIdx.note !== -1) tasksSheet.getRange(rowNum, colIdx.note + 1).setValue(cleanNote);
        if (colIdx.status !== -1) tasksSheet.getRange(rowNum, colIdx.status + 1).setValue(appStatus);
        if (colIdx.categoryId !== -1 && appCategoryId) tasksSheet.getRange(rowNum, colIdx.categoryId + 1).setValue(appCategoryId);
        if (colIdx.dateCompleted !== -1) {
          tasksSheet.getRange(rowNum, colIdx.dateCompleted + 1).setValue(
            isDone ? Utilities.formatDate(completedTs || now, tz, 'yyyy-MM-dd HH:mm:ss') : ''
          );
        }
        if (colIdx.alarm !== -1 && dueDateObj) {
          tasksSheet.getRange(rowNum, colIdx.alarm + 1).setValue(Utilities.formatDate(dueDateObj, tz, 'yyyy-MM-dd HH:mm'));
        }

        const row = rowInfo.row;
        const url = colIdx.url !== -1 ? String(row[colIdx.url] || '').trim() : '';
        const assocNoteId = colIdx.assocNote !== -1 ? String(row[colIdx.assocNote] || '').trim() : '';
        const compNote = colIdx.compNote !== -1 ? String(row[colIdx.compNote] || '').trim() : '';
        const rebuiltNotes = buildGoogleTaskNotes(cleanNote, url, assocNoteId, compNote);
        const existingAlarm = colIdx.alarm !== -1 ? parseSheetDate(row[colIdx.alarm]) : null;
        const effectiveDueIso = dueDateObj ? dueDateObj.toISOString() : (existingAlarm ? existingAlarm.toISOString() : '');

        const updatedAppHash = computeEventSyncHash({
          title: gtaskTitle,
          notes: rebuiltNotes,
          status: gtaskStatus,
          due: effectiveDueIso,
          listId: tl.id
        });

        taskSyncMap[mappedAppId] = {
          gtaskId: gtask.id,
          taskListId: tl.id,
          hash: updatedAppHash,
          gtaskHash: currentGtaskHash
        };
        mapDirty = true;
        updatedFromGtasks++;
        continue;
      }

      // New task from Google Tasks: skip old completed tasks
      if (gtaskStatus === 'completed') continue;

      const newAppId = 'gtask_' + Utilities.getUuid().replace(/-/g, '').substring(0, 16);
      const newRow = new Array(headerRow.length).fill('');
      const dueDateObj = gtaskDue ? parseSheetDate(gtaskDue) : null;

      if (colIdx.id !== -1) newRow[colIdx.id] = newAppId;
      if (colIdx.account !== -1) newRow[colIdx.account] = preferences.yourGmailAddress || '';
      if (colIdx.categoryId !== -1) newRow[colIdx.categoryId] = appCategoryId;
      if (colIdx.text !== -1) newRow[colIdx.text] = gtaskTitle;
      if (colIdx.note !== -1) newRow[colIdx.note] = gtaskNotes;
      if (colIdx.status !== -1) newRow[colIdx.status] = 'open';
      if (colIdx.dateCreated !== -1) newRow[colIdx.dateCreated] = Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm:ss');
      if (colIdx.alarm !== -1 && dueDateObj) newRow[colIdx.alarm] = Utilities.formatDate(dueDateObj, tz, 'yyyy-MM-dd HH:mm');

      tasksSheet.appendRow(newRow);

      const newAppHash = computeEventSyncHash({
        title: gtaskTitle,
        notes: gtaskNotes,
        status: 'needsAction',
        due: dueDateObj ? dueDateObj.toISOString() : '',
        listId: tl.id
      });

      taskSyncMap[newAppId] = {
        gtaskId: gtask.id,
        taskListId: tl.id,
        hash: newAppHash,
        gtaskHash: currentGtaskHash
      };
      gtaskIdToAppId[gtask.id] = newAppId;
      mapDirty = true;
      addedFromGtasks++;
    }
  }

  if (mapDirty) {
    saveTasksSyncMap(syncState);
  }

  Logger.log(
    `triggered_synctasks completed. ` +
    `App->GTasks [Created: ${createdInGtasks}, Updated: ${updatedInGtasks}, Deleted: ${deletedInGtasks}], ` +
    `GTasks->App [Added: ${addedFromGtasks}, Updated: ${updatedFromGtasks}, Cancelled: ${cancelledFromGtasks}], ` +
    `Skipped: ${skippedCount}.`
  );

  // Also refresh the Log Files registry in CapIt-Configuration so drive.file-scoped apps see all log sheets
  try {
    syncLogFilesIndex();
  } catch (e) {
    Logger.log(`Notice: syncLogFilesIndex in triggered_synctasks skipped/failed: ${e.toString()}`);
  }
}


/**
 * Loads app task lists from the Categories/Lists tab (if present) and distinct category_id values in Tasks.
 */
function loadAppCategoriesContext(tasksSpreadsheet, allSheets, taskData, colIdx, userAccount) {
  let catSheet = null;
  for (let i = 0; i < CATEGORIES_SHEET_TAB_NAMES.length && !catSheet; i++) {
    const name = CATEGORIES_SHEET_TAB_NAMES[i];
    catSheet = tasksSpreadsheet.getSheetByName(name) ||
               allSheets.find(s => s.getName().trim().toLowerCase() === name.toLowerCase());
  }

  const appListsById = {};
  let catHeaderRow = [];
  let catColIdx = { id: -1, account: -1, name: -1, createdAt: -1 };

  if (catSheet) {
    const catData = catSheet.getDataRange().getValues();
    if (catData && catData.length > 0) {
      catHeaderRow = catData[0].map(h => String(h || '').trim().toLowerCase());
      const findCatCol = (names) => {
        for (let i = 0; i < names.length; i++) {
          const idx = catHeaderRow.indexOf(names[i].toLowerCase());
          if (idx !== -1) return idx;
        }
        return -1;
      };
      catColIdx = {
        id: findCatCol(['id', 'category_id', 'list_id']),
        account: findCatCol(['account']),
        name: findCatCol(['name', 'title', 'list_name', 'category']),
        createdAt: findCatCol(['created_at', 'date_created'])
      };

      for (let r = 1; r < catData.length; r++) {
        const row = catData[r];
        const listName = catColIdx.name !== -1 ? String(row[catColIdx.name] || '').trim() : '';
        const listId = catColIdx.id !== -1 ? String(row[catColIdx.id] || '').trim() : listName;
        if (!listId && !listName) continue;

        if (catColIdx.account !== -1 && userAccount) {
          const rowAcc = String(row[catColIdx.account] || '').trim().toLowerCase();
          if (rowAcc && rowAcc !== userAccount) continue;
        }

        const effectiveId = listId || listName;
        const effectiveName = listName || defaultCategoryDisplayName(effectiveId);

        appListsById[effectiveId] = { id: effectiveId, name: effectiveName };
      }
    }
  }

  // Also include any category_id values referenced by Tasks rows
  if (colIdx.categoryId !== -1) {
    for (let r = 1; r < taskData.length; r++) {
      const rawCat = String(taskData[r][colIdx.categoryId] || '').trim();
      if (!rawCat) continue;
      if (!appListsById[rawCat]) {
        const displayName = defaultCategoryDisplayName(rawCat);
        appListsById[rawCat] = { id: rawCat, name: displayName };
      }
    }
  }

  return {
    catSheet: catSheet,
    catHeaderRow: catHeaderRow,
    catColIdx: catColIdx,
    appListsById: appListsById
  };
}


/**
 * Maps built-in CapIt category IDs to display names.
 */
function defaultCategoryDisplayName(categoryId) {
  const lower = String(categoryId || '').trim().toLowerCase();
  if (lower === 'today') return "Today's Tasks";
  if (lower === 'pending') return "Pending";
  return String(categoryId || '').trim();
}


/**
 * Ensures every app list has a Google Tasks list and maps
 * any additional Google Tasks lists back into the app.
 */
function syncGoogleTaskListsTwoWay(categoriesContext, listSyncMap, preferences, tz) {
  let mapDirty = false;
  const appListIdToGtaskListId = {};
  const gtaskListIdToAppListId = {};

  let listsResponse = Tasks.Tasklists.list({ maxResults: 100 });
  let rawItems = (listsResponse && listsResponse.items) ? listsResponse.items : [];
  let eligibleGtaskLists = rawItems.slice();

  const gtaskListById = {};
  const gtaskListByLowerTitle = {};
  eligibleGtaskLists.forEach(tl => {
    gtaskListById[tl.id] = tl;
    gtaskListByLowerTitle[String(tl.title || '').trim().toLowerCase()] = tl;
  });

  // App lists -> Google Tasks lists
  const appListIds = Object.keys(categoriesContext.appListsById);
  for (let i = 0; i < appListIds.length; i++) {
    const appList = categoriesContext.appListsById[appListIds[i]];
    const lowerName = appList.name.trim().toLowerCase();
    if (!lowerName) continue;

    let matchedTl = null;
    const existingListSync = listSyncMap[appList.id];
    if (existingListSync && existingListSync.gtaskListId && gtaskListById[existingListSync.gtaskListId]) {
      matchedTl = gtaskListById[existingListSync.gtaskListId];
    } else if (gtaskListByLowerTitle[lowerName]) {
      matchedTl = gtaskListByLowerTitle[lowerName];
    }

    if (!matchedTl) {
      try {
        matchedTl = Tasks.Tasklists.insert({ title: appList.name });
        if (matchedTl && matchedTl.id) {
          eligibleGtaskLists.push(matchedTl);
          gtaskListById[matchedTl.id] = matchedTl;
          gtaskListByLowerTitle[lowerName] = matchedTl;
          Logger.log(`Created Google Tasks list "${appList.name}" for app list "${appList.id}".`);
        }
      } catch (createListErr) {
        Logger.log(`Error creating Google Tasks list "${appList.name}": ${createListErr.toString()}`);
      }
    }

    if (matchedTl && matchedTl.id) {
      appListIdToGtaskListId[appList.id] = matchedTl.id;
      gtaskListIdToAppListId[matchedTl.id] = appList.id;
      if (!existingListSync || existingListSync.gtaskListId !== matchedTl.id || existingListSync.name !== appList.name) {
        listSyncMap[appList.id] = { gtaskListId: matchedTl.id, name: appList.name };
        mapDirty = true;
      }
    }
  }

  // Google Tasks lists -> App lists (two-way)
  for (let i = 0; i < eligibleGtaskLists.length; i++) {
    const tl = eligibleGtaskLists[i];
    if (gtaskListIdToAppListId[tl.id]) continue;

    const tlTitle = String(tl.title || '').trim();
    if (!tlTitle) continue;

    const newAppListId = 'cat_' + tl.id;
    gtaskListIdToAppListId[tl.id] = newAppListId;
    appListIdToGtaskListId[newAppListId] = tl.id;
    listSyncMap[newAppListId] = { gtaskListId: tl.id, name: tlTitle };
    mapDirty = true;

    if (categoriesContext.catSheet && categoriesContext.catHeaderRow.length > 0) {
      const catRow = new Array(categoriesContext.catHeaderRow.length).fill('');
      const cIdx = categoriesContext.catColIdx;
      if (cIdx.id !== -1) catRow[cIdx.id] = newAppListId;
      if (cIdx.account !== -1) catRow[cIdx.account] = preferences.yourGmailAddress || '';
      if (cIdx.name !== -1) catRow[cIdx.name] = tlTitle;
      if (cIdx.createdAt !== -1) catRow[cIdx.createdAt] = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
      categoriesContext.catSheet.appendRow(catRow);
    }
  }

  return {
    eligibleGtaskLists: eligibleGtaskLists,
    appListIdToGtaskListId: appListIdToGtaskListId,
    gtaskListIdToAppListId: gtaskListIdToAppListId,
    mapDirty: mapDirty
  };
}


/**
 * Fetches all tasks in a Google Tasks list (paginated).
 */
function fetchAllTasksInList(taskListId) {
  const results = [];
  let pageToken = null;
  try {
    do {
      const params = { showCompleted: true, showHidden: true, maxResults: 100 };
      if (pageToken) params.pageToken = pageToken;
      const resp = Tasks.Tasks.list(taskListId, params);
      if (resp && resp.items) {
        for (let i = 0; i < resp.items.length; i++) {
          results.push(resp.items[i]);
        }
      }
      pageToken = resp ? resp.nextPageToken : null;
    } while (pageToken);
  } catch (e) {
    Logger.log(`Error fetching tasks for Google Tasks list "${taskListId}": ${e.toString()}`);
  }
  return results;
}


/**
 * Formats task metadata into a Google Tasks notes string.
 */
function buildGoogleTaskNotes(note, url, assocNoteId, compNote) {
  const parts = [];
  if (note) parts.push(note);
  if (url) parts.push(`URL: ${url}`);
  if (assocNoteId) parts.push(`Associated Note: https://docs.google.com/document/d/${assocNoteId}`);
  if (compNote) parts.push(`Completion Note: ${compNote}`);
  return parts.join('\n\n');
}


/**
 * Strips auto-appended URL/Associated Note/Completion Note lines from Google Tasks notes.
 */
function stripGoogleTaskNoteMetadata(notes) {
  if (!notes) return '';
  return notes
    .split(/\n\n/)
    .filter(part => !/^(URL|Associated Note|Completion Note):\s/.test(part.trim()))
    .join('\n\n')
    .trim();
}


/**
 * Computes a hash of the core Google Tasks fields for two-way change detection.
 */
function computeGtaskFieldsHash(title, notes, status, due, taskListId) {
  return computeEventSyncHash({
    title: title,
    notes: notes,
    status: status,
    due: due,
    listId: taskListId
  });
}


/**
 * Loads { lists: {}, tasks: {} } sync state from Script Properties.
 */
function loadTasksSyncMap() {
  try {
    const raw = PropertiesService.getScriptProperties().getProperty(TASKS_SYNC_MAP_PROPERTY);
    if (!raw) return { lists: {}, tasks: {} };
    const parsed = JSON.parse(raw);
    if (parsed && typeof parsed === 'object' && parsed.lists && parsed.tasks) {
      return parsed;
    }
    return { lists: {}, tasks: parsed || {} };
  } catch (e) {
    Logger.log(`Error loading tasks sync map: ${e.toString()}`);
    return { lists: {}, tasks: {} };
  }
}


/**
 * Persists { lists: {}, tasks: {} } sync state to Script Properties.
 */
function saveTasksSyncMap(syncState) {
  try {
    PropertiesService.getScriptProperties().setProperty(TASKS_SYNC_MAP_PROPERTY, JSON.stringify(syncState));
  } catch (e) {
    Logger.log(`Error saving tasks sync map: ${e.toString()}`);
  }
}


// --- TODAY'S PLAN EMAIL ---

/**
 * Triggered daily at 5 AM to email "Today's Plan" to the account email:
 * 1. Calendar Events for today
 * 2. Scheduled Tasks (tasks with alarm_datetime today)
 * 3. First 10 tasks from the "Today's Tasks" list
 */
function triggered_todays_plan() {
  if (!checkPreferencesFileExists()) { return; }
  Logger.log("Starting triggered_todays_plan...");

  const preferences = loadPreferences();
  if (!preferences) {
    Logger.log("Failed to load preferences. Aborting Today's Plan.");
    return;
  }

  const recipientEmail = String(
    preferences.accountEmail ||
    preferences.yourGmailAddress ||
    Session.getActiveUser().getEmail() ||
    ''
  ).trim();
  if (!recipientEmail) {
    Logger.log("No account email configured in CapIt-Configuration (accountEmail / yourGmailAddress). Aborting Today's Plan.");
    return;
  }

  const tasksSpreadsheet = findTasksCalendarSpreadsheet(preferences);
  if (!tasksSpreadsheet) {
    Logger.log(`Tasks/Calendar spreadsheet "${TASKS_CALENDAR_SPREADSHEET_NAME}" not found. Aborting Today's Plan.`);
    return;
  }

  const tz = Session.getScriptTimeZone();
  const now = new Date();
  const todayStart = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 0, 0, 0, 0);
  const todayEnd = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 23, 59, 59, 999);
  const userAccount = String(preferences.accountEmail || preferences.yourGmailAddress || '').trim().toLowerCase();
  const allSheets = tasksSpreadsheet.getSheets();

  const calendarEvents = loadTodaysCalendarEvents(tasksSpreadsheet, allSheets, todayStart, todayEnd, userAccount, tz);
  const taskSummary = loadTodaysTasksSummary(tasksSpreadsheet, allSheets, todayStart, todayEnd, userAccount, tz);

  const dateLabel = Utilities.formatDate(now, tz, 'EEEE, MMMM d, yyyy');
  const emailContent = formatTodaysPlanEmail(dateLabel, calendarEvents, taskSummary.scheduledTasks, taskSummary.todaysTasks);

  GmailApp.sendEmail(recipientEmail, "Today's Plan", emailContent.plainBody, {
    htmlBody: emailContent.htmlBody
  });

  Logger.log(
    `triggered_todays_plan sent to ${recipientEmail}. ` +
    `Events: ${calendarEvents.length}, Scheduled Tasks: ${taskSummary.scheduledTasks.length}, Today's Tasks: ${taskSummary.todaysTasks.length}.`
  );
}


/**
 * Loads non-cancelled Calendar Events occurring today from the "Calendar Events" sheet.
 */
function loadTodaysCalendarEvents(tasksSpreadsheet, allSheets, todayStart, todayEnd, userAccount, tz) {
  const calSheet = tasksSpreadsheet.getSheetByName(CALENDAR_EVENTS_SHEET_TAB_NAME) ||
                   allSheets.find(s => s.getName().trim().toLowerCase() === CALENDAR_EVENTS_SHEET_TAB_NAME.toLowerCase());
  if (!calSheet) return [];

  const calData = calSheet.getDataRange().getValues();
  if (!calData || calData.length < 2) return [];

  const headerRow = calData[0].map(h => String(h || '').trim().toLowerCase());
  const findCol = (names) => {
    for (let i = 0; i < names.length; i++) {
      const idx = headerRow.indexOf(names[i].toLowerCase());
      if (idx !== -1) return idx;
    }
    return -1;
  };

  const colIdx = {
    account: findCol(['account']),
    title: findCol(['title', 'event_title', 'name', 'summary']),
    status: findCol(['status']),
    isCancelled: findCol(['is_cancelled', 'cancelled']),
    eventDate: findCol(['event_date', 'start_date', 'date']),
    eventTime: findCol(['event_time', 'start_time', 'time']),
    endDate: findCol(['end_date']),
    endTime: findCol(['end_time']),
    location: findCol(['location', 'address'])
  };

  if (colIdx.title === -1 || colIdx.eventDate === -1) return [];

  const events = [];
  for (let r = 1; r < calData.length; r++) {
    const row = calData[r];
    const title = String(row[colIdx.title] || '').trim();
    if (!title) continue;

    if (colIdx.account !== -1 && userAccount) {
      const rowAcc = String(row[colIdx.account] || '').trim().toLowerCase();
      if (rowAcc && rowAcc !== userAccount) continue;
    }

    const status = colIdx.status !== -1 ? String(row[colIdx.status] || '').trim().toLowerCase() : '';
    const isCancelledFlag = colIdx.isCancelled !== -1 && (
      row[colIdx.isCancelled] === true ||
      String(row[colIdx.isCancelled]).trim().toLowerCase() === 'true' ||
      row[colIdx.isCancelled] === 1
    );
    if (status === 'cancelled' || isCancelledFlag) continue;

    const timing = buildCalendarEventTiming(
      row[colIdx.eventDate],
      colIdx.eventTime !== -1 ? row[colIdx.eventTime] : null,
      colIdx.endDate !== -1 ? row[colIdx.endDate] : null,
      colIdx.endTime !== -1 ? row[colIdx.endTime] : null
    );
    if (!timing) continue;

    const fallsToday = timing.isAllDay
      ? (timing.start <= todayEnd && timing.end > todayStart)
      : (timing.start <= todayEnd && timing.end >= todayStart);
    if (!fallsToday) continue;

    const timeLabel = timing.isAllDay
      ? 'All Day'
      : `${Utilities.formatDate(timing.start, tz, 'h:mm a')} - ${Utilities.formatDate(timing.end, tz, 'h:mm a')}`;
    const location = colIdx.location !== -1 ? String(row[colIdx.location] || '').trim() : '';

    events.push({
      sortMs: timing.start.getTime(),
      isAllDay: timing.isAllDay,
      timeLabel: timeLabel,
      title: title,
      location: location
    });
  }

  events.sort((a, b) => {
    if (a.isAllDay !== b.isAllDay) return a.isAllDay ? -1 : 1;
    return a.sortMs - b.sortMs;
  });
  return events;
}


/**
 * Loads open tasks with alarm_datetime today ("Scheduled Tasks")
 * and the first 10 open tasks from the "Today's Tasks" list.
 */
function loadTodaysTasksSummary(tasksSpreadsheet, allSheets, todayStart, todayEnd, userAccount, tz) {
  const tasksSheet = tasksSpreadsheet.getSheetByName(TASKS_SHEET_TAB_NAME) ||
                     allSheets.find(s => s.getName().trim().toLowerCase() === TASKS_SHEET_TAB_NAME.toLowerCase());
  if (!tasksSheet) return { scheduledTasks: [], todaysTasks: [] };

  const taskData = tasksSheet.getDataRange().getValues();
  if (!taskData || taskData.length < 2) return { scheduledTasks: [], todaysTasks: [] };

  const headerRow = taskData[0].map(h => String(h || '').trim().toLowerCase());
  const findCol = (names) => {
    for (let i = 0; i < names.length; i++) {
      const idx = headerRow.indexOf(names[i].toLowerCase());
      if (idx !== -1) return idx;
    }
    return -1;
  };

  const colIdx = {
    account: findCol(['account']),
    categoryId: findCol(['category_id', 'category', 'list_id', 'list', 'list_name']),
    text: findCol(['text', 'title', 'task']),
    status: findCol(['status']),
    isCancelled: findCol(['is_cancelled', 'cancelled']),
    dateCompleted: findCol(['date_completed', 'completed_at']),
    alarm: findCol(['alarm_datetime'])
  };

  if (colIdx.text === -1) return { scheduledTasks: [], todaysTasks: [] };

  const categoriesContext = loadAppCategoriesContext(tasksSpreadsheet, allSheets, taskData, colIdx, userAccount);
  const scheduledTasks = [];
  const todaysTasks = [];

  for (let r = 1; r < taskData.length; r++) {
    const row = taskData[r];
    const title = String(row[colIdx.text] || '').trim();
    if (!title) continue;

    if (colIdx.account !== -1 && userAccount) {
      const rowAcc = String(row[colIdx.account] || '').trim().toLowerCase();
      if (rowAcc && rowAcc !== userAccount) continue;
    }

    const status = colIdx.status !== -1 ? String(row[colIdx.status] || 'open').trim().toLowerCase() : 'open';
    const isCancelledFlag = colIdx.isCancelled !== -1 && (
      row[colIdx.isCancelled] === true ||
      String(row[colIdx.isCancelled]).trim().toLowerCase() === 'true' ||
      row[colIdx.isCancelled] === 1
    );
    const isCompleted = status === 'completed' || (colIdx.dateCompleted !== -1 && Boolean(parseSheetDate(row[colIdx.dateCompleted])));
    if (status === 'cancelled' || isCancelledFlag || isCompleted) continue;

    const rawCat = colIdx.categoryId !== -1 ? String(row[colIdx.categoryId] || '').trim() : '';
    const resolvedListName = rawCat
      ? ((categoriesContext.appListsById[rawCat] && categoriesContext.appListsById[rawCat].name) || defaultCategoryDisplayName(rawCat))
      : '';

    if (colIdx.alarm !== -1 && row[colIdx.alarm]) {
      const alarmDate = parseSheetDate(row[colIdx.alarm]);
      if (alarmDate && alarmDate >= todayStart && alarmDate <= todayEnd) {
        scheduledTasks.push({
          sortMs: alarmDate.getTime(),
          timeLabel: Utilities.formatDate(alarmDate, tz, 'h:mm a'),
          title: title,
          listName: resolvedListName
        });
      }
    }

    if (todaysTasks.length < 10 && (rawCat.toLowerCase() === 'today' || resolvedListName.trim().toLowerCase() === "today's tasks")) {
      todaysTasks.push({ title: title });
    }
  }

  scheduledTasks.sort((a, b) => a.sortMs - b.sortMs);
  return { scheduledTasks: scheduledTasks, todaysTasks: todaysTasks };
}


/**
 * Formats Today's Plan into plain text and HTML email bodies.
 */
function formatTodaysPlanEmail(dateLabel, calendarEvents, scheduledTasks, todaysTasks) {
  const esc = (s) => String(s || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');

  const plainLines = [`Today's Plan — ${dateLabel}`, ''];
  plainLines.push('Calendar Events:');
  if (calendarEvents.length === 0) {
    plainLines.push('  (None)');
  } else {
    calendarEvents.forEach(ev => {
      const loc = ev.location ? ` (${ev.location})` : '';
      plainLines.push(`  - [${ev.timeLabel}] ${ev.title}${loc}`);
    });
  }

  plainLines.push('', 'Scheduled Tasks:');
  if (scheduledTasks.length === 0) {
    plainLines.push('  (None)');
  } else {
    scheduledTasks.forEach(t => {
      const listSuffix = t.listName ? ` [${t.listName}]` : '';
      plainLines.push(`  - [${t.timeLabel}] ${t.title}${listSuffix}`);
    });
  }

  plainLines.push('', "Today's Tasks (First 10):");
  if (todaysTasks.length === 0) {
    plainLines.push('  (None)');
  } else {
    todaysTasks.forEach((t, idx) => {
      plainLines.push(`  ${idx + 1}. ${t.title}`);
    });
  }

  const eventsHtml = calendarEvents.length === 0
    ? '<p><em>None</em></p>'
    : '<ul>' + calendarEvents.map(ev => {
      const loc = ev.location ? ` <em>(${esc(ev.location)})</em>` : '';
      return `<li><strong>${esc(ev.timeLabel)}</strong> — ${esc(ev.title)}${loc}</li>`;
    }).join('') + '</ul>';

  const scheduledHtml = scheduledTasks.length === 0
    ? '<p><em>None</em></p>'
    : '<ul>' + scheduledTasks.map(t => {
      const listSuffix = t.listName ? ` <em>(${esc(t.listName)})</em>` : '';
      return `<li><strong>${esc(t.timeLabel)}</strong> — ${esc(t.title)}${listSuffix}</li>`;
    }).join('') + '</ul>';

  const todaysHtml = todaysTasks.length === 0
    ? '<p><em>None</em></p>'
    : '<ol>' + todaysTasks.map(t => `<li>${esc(t.title)}</li>`).join('') + '</ol>';

  const htmlBody =
    `<div style="font-family: Arial, sans-serif; line-height: 1.5; color: #222;">` +
    `<h2>Today's Plan — ${esc(dateLabel)}</h2>` +
    `<h3>Calendar Events</h3>${eventsHtml}` +
    `<h3>Scheduled Tasks</h3>${scheduledHtml}` +
    `<h3>Today's Tasks</h3>${todaysHtml}` +
    `</div>`;

  return { plainBody: plainLines.join('\n'), htmlBody: htmlBody };
}