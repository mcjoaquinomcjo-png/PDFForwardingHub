// Paste your Google Sheet ID from the browser URL bar here
const SPREADSHEET_ID = '1WMJhmHQhBlwdwU5kqQlpL--oJulQjcDE5Sll3sz-_Gg'; 
const ACCOUNTS_TAB_NAME = 'Sheet1'; 
const LOGS_TAB_NAME = 'Dispatch Logs';

/**
 * Serves the web app UI
 */
function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('PDF Forwarding Hub')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * DATABASE READ: Fetches active accounts from Google Sheet
 */
function getAccounts() {
  const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(ACCOUNTS_TAB_NAME);
  const data = sheet.getDataRange().getValues();
  
  const accounts = {};
  for (let i = 1; i < data.length; i++) {
    let [id, name, forwarder, status] = data[i];
    
    id = String(id).trim();
    name = String(name).trim();
    forwarder = String(forwarder).trim().replace(/\s+/g, ''); 
    status = String(status).trim();

    if (status.toLowerCase() === 'active' && id !== '' && forwarder !== '') {
      accounts[id] = {
        name: name,
        forwarder: forwarder
      };
    }
  }
  return accounts;
}

/**
 * DATABASE WRITE: Appends a new account using sequential numeric IDs
 */
function createAccount(accountName, forwarderEmail) {
  try {
    const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(ACCOUNTS_TAB_NAME);
    const data = sheet.getDataRange().getValues();
    
    let maxId = 0;
    for (let i = 1; i < data.length; i++) {
      const currentId = parseInt(data[i][0], 10);
      if (!isNaN(currentId) && currentId > maxId) {
        maxId = currentId;
      }
    }
    const newId = maxId + 1;
    const cleanedEmail = forwarderEmail.trim().replace(/\s+/g, '');
    
    sheet.appendRow([newId, accountName.trim(), cleanedEmail, 'Active']);
    return { success: true, message: `Account "${accountName}" added with ID ${newId}!` };
  } catch (error) {
    return { success: false, message: error.message };
  }
}

/**
 * HELPER: Gets or automatically creates the Dispatch Logs sheet tab
 */
function getLogsSheet() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(LOGS_TAB_NAME);
  
  if (!sheet) {
    sheet = ss.insertSheet(LOGS_TAB_NAME);
    sheet.appendRow(['Timestamp', 'Account Name', 'Recipient Email', 'Subject', 'Attached Files', 'Status']);
    sheet.getRange(1, 1, 1, 6).setFontWeight('bold').setBackground('#f1f5f9');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/**
 * DATABASE WRITE: Appends dispatch entry into the Google Sheet "Dispatch Logs" tab
 */
function saveLog(entry) {
  try {
    const sheet = getLogsSheet();
    sheet.appendRow([
      entry.timestamp,
      entry.accountName,
      entry.recipient,
      entry.subject,
      entry.fileNames,
      entry.status
    ]);
  } catch (e) {
    console.error("Error saving log to sheet: " + e.message);
  }
}

/**
 * DATABASE READ: Reads dispatch logs from the Google Sheet tab
 */
function getLogs() {
  try {
    const sheet = getLogsSheet();
    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) return [];

    const logs = [];
    for (let i = data.length - 1; i >= 1; i--) {
      const [timestamp, accountName, recipient, subject, fileNames, status] = data[i];
      
      const formattedDate = (timestamp instanceof Date) 
        ? timestamp.toLocaleString() 
        : String(timestamp);

      logs.push({
        timestamp: formattedDate,
        accountName: String(accountName),
        recipient: String(recipient),
        subject: String(subject),
        fileNames: String(fileNames),
        status: String(status)
      });
    }
    return logs;
  } catch (e) {
    console.error("Error fetching logs: " + e.message);
    return [];
  }
}

/**
 * PDF Dispatching Service via Gmail
 */
function sendPdfEmail(payload) {
  try {
    const accounts = getAccounts();
    const account = accounts[payload.accountId];
    
    if (!account) {
      throw new Error('Selected account is invalid or inactive.');
    }

    if (!payload.files || payload.files.length === 0) {
      throw new Error('No files selected for forwarding.');
    }

    const recipient = account.forwarder;
    const subject = payload.subject && payload.subject.trim() !== '' 
      ? payload.subject.trim() 
      : `[${account.name}] Attached PDF Statements`;

    const attachments = payload.files.map(file => {
      const base64Data = file.base64.split(',')[1] || file.base64;
      const decodedBytes = Utilities.base64Decode(base64Data);
      return Utilities.newBlob(decodedBytes, file.type || 'application/pdf', file.name);
    });

    const emailBody = `PDF Statement Forwarding Service\n` +
                      `====================================\n` +
                      `Account Name : ${account.name}\n` +
                      `Date/Time    : ${new Date().toLocaleString()}\n` +
                      `Files Sent   :\n` + payload.files.map(f => ` - ${f.name}`).join('\n') +
                      `\n\nThis message was automatically dispatched from PDF Forwarding Hub.`;

    GmailApp.sendEmail(recipient, subject, emailBody, {
      attachments: attachments
    });

    saveLog({
      timestamp: new Date().toLocaleString(),
      accountName: account.name,
      recipient: recipient,
      subject: subject,
      fileNames: payload.files.map(f => f.name).join(', '),
      status: 'SENT'
    });

    return { success: true, message: `Successfully sent ${payload.files.length} file(s) to ${recipient}` };

  } catch (error) {
    saveLog({
      timestamp: new Date().toLocaleString(),
      accountName: payload.accountId || 'N/A',
      recipient: 'N/A',
      subject: payload.subject || 'N/A',
      fileNames: 'N/A',
      status: 'FAILED: ' + error.message
    });

    return { success: false, message: error.message };
  }
}
