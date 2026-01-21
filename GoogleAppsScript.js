/**
 * Commercial Cleaning Quote Tool - Google Apps Script
 *
 * This script adds functionality to:
 * 1. Generate a PDF from the "PDF Template" sheet
 * 2. Email the PDF to the customer
 * 3. Save a copy to Google Drive
 *
 * SETUP INSTRUCTIONS:
 * 1. In Google Sheets, go to Extensions > Apps Script
 * 2. Delete any existing code
 * 3. Paste this entire script
 * 4. Click Save (floppy disk icon)
 * 5. Close the Apps Script editor
 * 6. Refresh your Google Sheet
 * 7. You'll see a new "Quote Tools" menu
 */

// ============================================================================
// CONFIGURATION - Edit these values for your business
// ============================================================================
const CONFIG = {
  // Your company info (for email signature)
  companyName: "Your Company Name",
  companyEmail: "info@yourcompany.com",
  companyPhone: "(555) 123-4567",

  // Email settings
  emailSubject: "Your Commercial Cleaning Quote",

  // PDF settings
  pdfFolderName: "Cleaning Quotes",  // Folder in Google Drive to save PDFs

  // Sheet names (don't change unless you renamed sheets)
  inputSheetName: "Quote Input",
  pdfSheetName: "PDF Template"
};

// ============================================================================
// MENU SETUP - Adds custom menu when spreadsheet opens
// ============================================================================
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Quote Tools')
    .addItem('Generate PDF', 'generatePDF')
    .addItem('Email Quote to Customer', 'emailQuote')
    .addItem('Generate PDF & Email', 'generateAndEmail')
    .addSeparator()
    .addItem('Settings', 'showSettings')
    .addToUi();
}

// ============================================================================
// GENERATE PDF
// ============================================================================
function generatePDF() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const inputSheet = ss.getSheetByName(CONFIG.inputSheetName);
  const pdfSheet = ss.getSheetByName(CONFIG.pdfSheetName);

  // Get quote info for filename
  const quoteNumber = inputSheet.getRange("G3").getValue();
  const clientName = inputSheet.getRange("B8").getValue();

  // Create filename
  const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
  const filename = `Quote_${quoteNumber}_${clientName}_${timestamp}.pdf`;

  // Generate PDF from the PDF Template sheet
  const pdfBlob = createPDFFromSheet(ss.getId(), pdfSheet.getSheetId(), filename);

  // Save to Google Drive
  const folder = getOrCreateFolder(CONFIG.pdfFolderName);
  const file = folder.createFile(pdfBlob);

  // Show confirmation
  SpreadsheetApp.getUi().alert(
    'PDF Generated!',
    `PDF saved to Google Drive:\n\nFolder: ${CONFIG.pdfFolderName}\nFile: ${filename}\n\nYou can also find it in your Drive.`,
    SpreadsheetApp.getUi().ButtonSet.OK
  );

  return file;
}

// ============================================================================
// EMAIL QUOTE
// ============================================================================
function emailQuote() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const inputSheet = ss.getSheetByName(CONFIG.inputSheetName);
  const pdfSheet = ss.getSheetByName(CONFIG.pdfSheetName);

  // Get customer info
  const clientName = inputSheet.getRange("B8").getValue();
  const contactName = inputSheet.getRange("B9").getValue();
  const customerEmail = inputSheet.getRange("B10").getValue();
  const quoteNumber = inputSheet.getRange("G3").getValue();
  const monthlyTotal = inputSheet.getRange("G33").getValue();

  // Validate email
  if (!customerEmail || !customerEmail.includes("@")) {
    SpreadsheetApp.getUi().alert(
      'Missing Email',
      'Please enter a valid customer email address in cell B10.',
      SpreadsheetApp.getUi().ButtonSet.OK
    );
    return;
  }

  // Generate PDF
  const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
  const filename = `Quote_${quoteNumber}_${clientName}_${timestamp}.pdf`;
  const pdfBlob = createPDFFromSheet(ss.getId(), pdfSheet.getSheetId(), filename);

  // Format monthly total as currency
  const formattedTotal = Utilities.formatString("$%,.2f", monthlyTotal);

  // Create email body
  const emailBody = `
Dear ${contactName || clientName},

Thank you for your interest in our commercial cleaning services!

Please find attached your customized quote (${quoteNumber}) for cleaning services at your facility.

Quote Summary:
- Monthly Recurring Total: ${formattedTotal}

This quote is valid for 30 days. If you have any questions or would like to discuss the details, please don't hesitate to reach out.

To accept this quote, simply reply to this email or give us a call.

Best regards,

${CONFIG.companyName}
${CONFIG.companyPhone}
${CONFIG.companyEmail}
`;

  // Send email
  try {
    GmailApp.sendEmail(
      customerEmail,
      `${CONFIG.emailSubject} - ${quoteNumber}`,
      emailBody,
      {
        attachments: [pdfBlob],
        name: CONFIG.companyName
      }
    );

    // Save PDF to Drive as well
    const folder = getOrCreateFolder(CONFIG.pdfFolderName);
    folder.createFile(pdfBlob);

    SpreadsheetApp.getUi().alert(
      'Email Sent!',
      `Quote successfully emailed to:\n${customerEmail}\n\nA copy has been saved to your Google Drive.`,
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  } catch (error) {
    SpreadsheetApp.getUi().alert(
      'Error Sending Email',
      `There was an error sending the email:\n${error.message}\n\nPlease check the email address and try again.`,
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  }
}

// ============================================================================
// GENERATE AND EMAIL (Combined function)
// ============================================================================
function generateAndEmail() {
  emailQuote();  // This function already generates PDF and emails
}

// ============================================================================
// HELPER: Create PDF from specific sheet
// ============================================================================
function createPDFFromSheet(spreadsheetId, sheetId, filename) {
  const url = `https://docs.google.com/spreadsheets/d/${spreadsheetId}/export?` +
    `format=pdf` +
    `&gid=${sheetId}` +
    `&size=letter` +
    `&portrait=true` +
    `&fitw=true` +           // Fit to width
    `&gridlines=false` +     // Hide gridlines
    `&printtitle=false` +    // Hide title
    `&sheetnames=false` +    // Hide sheet names
    `&pagenum=false` +       // Hide page numbers
    `&fzr=false` +           // Don't repeat frozen rows
    `&fzc=false` +           // Don't repeat frozen columns
    `&horizontal_alignment=CENTER` +
    `&vertical_alignment=TOP`;

  const token = ScriptApp.getOAuthToken();
  const response = UrlFetchApp.fetch(url, {
    headers: {
      'Authorization': 'Bearer ' + token
    }
  });

  return response.getBlob().setName(filename);
}

// ============================================================================
// HELPER: Get or create folder in Google Drive
// ============================================================================
function getOrCreateFolder(folderName) {
  const folders = DriveApp.getFoldersByName(folderName);

  if (folders.hasNext()) {
    return folders.next();
  } else {
    return DriveApp.createFolder(folderName);
  }
}

// ============================================================================
// SETTINGS DIALOG
// ============================================================================
function showSettings() {
  const html = HtmlService.createHtmlOutput(`
    <style>
      body { font-family: Arial, sans-serif; padding: 20px; }
      h2 { color: #2E75B6; }
      .setting { margin: 15px 0; }
      .label { font-weight: bold; display: block; margin-bottom: 5px; }
      .value { color: #666; }
      .note { font-size: 12px; color: #999; margin-top: 5px; }
    </style>
    <h2>Quote Tool Settings</h2>
    <p>To change these settings, edit the CONFIG section at the top of the Apps Script code.</p>

    <div class="setting">
      <span class="label">Company Name:</span>
      <span class="value">${CONFIG.companyName}</span>
    </div>

    <div class="setting">
      <span class="label">Company Email:</span>
      <span class="value">${CONFIG.companyEmail}</span>
    </div>

    <div class="setting">
      <span class="label">Company Phone:</span>
      <span class="value">${CONFIG.companyPhone}</span>
    </div>

    <div class="setting">
      <span class="label">PDF Folder:</span>
      <span class="value">${CONFIG.pdfFolderName}</span>
    </div>

    <div class="note">
      <strong>To edit:</strong> Go to Extensions > Apps Script, then modify the CONFIG values at the top of the code.
    </div>
  `)
    .setWidth(400)
    .setHeight(350);

  SpreadsheetApp.getUi().showModalDialog(html, 'Settings');
}

// ============================================================================
// UTILITY: Generate next quote number (optional enhancement)
// ============================================================================
function getNextQuoteNumber() {
  const props = PropertiesService.getDocumentProperties();
  let lastNumber = parseInt(props.getProperty('lastQuoteNumber') || '0');
  lastNumber++;
  props.setProperty('lastQuoteNumber', lastNumber.toString());

  const year = new Date().getFullYear();
  return `Q-${year}-${String(lastNumber).padStart(3, '0')}`;
}

// ============================================================================
// UTILITY: Set new quote number in sheet
// ============================================================================
function setNewQuoteNumber() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const inputSheet = ss.getSheetByName(CONFIG.inputSheetName);
  const newNumber = getNextQuoteNumber();
  inputSheet.getRange("G3").setValue(newNumber);

  // Also update date
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "MMMM dd, yyyy");
  inputSheet.getRange("G4").setValue(today);

  // Update valid until (30 days)
  const validUntil = new Date();
  validUntil.setDate(validUntil.getDate() + 30);
  const validUntilFormatted = Utilities.formatDate(validUntil, Session.getScriptTimeZone(), "MMMM dd, yyyy");
  inputSheet.getRange("G5").setValue(validUntilFormatted);
}
