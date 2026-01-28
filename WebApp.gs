/**
 * Ticket Booking & Email System
 * 
 * Setup Instructions:
 * 1. Create a Google Form or manually fill a Google Sheet with:
 *    Col A: Timestamp (optional)
 *    Col B: Name
 *    Col C: Email Address
 *    Col D: Registration Number
 *    Col E: Phone
 *    Col F: Bankslip
 *    Col G: Email2
 *    Col H: Status (Leave empty, script will write "SENT")
 * 
 * 2. Create a Google Slide for the Ticket Template:
 *    - Set page background to your image: "FIORENZA 2026 ticket.png"
 *    - Add a Text Box for Name -> Type "{{Name}}" inside.
 *    - Add a Text Box for Reg No -> Type "{{RegNo}}" inside.
 *    - Add a specialized placeholder image for the QR Code:
 *      - Insert -> Image -> Search the web -> "Placeholder" (any dummy image).
 *      - Position this dummy image EXACTLY over the white box in your design.
 *      - Right click the image -> Alt Text -> Title: "QR_PLACEHOLDER".
 * 
 * 3. Update the CONFIG object below with your actual IDs.
 */

const CONFIG = {
  
  // Copy the "ALL_THE_JIBBERISH" part here.
  TEMPLATE_ID: '1M65kHzc-ZoVTNdlQjRjw1PipC9EQ9q7fkSGtwW9_iTQ',
  
  // The name of the sheet tab (usually "Form Responses 1" or "Sheet1")
  SHEET_NAME: 'Form Responses 1',
  
  // Email subject line
  EMAIL_SUBJECT: 'Your FIORENZA 2026 Ticket is Here!'
};

function sendTickets() {
  Logger.log("Starting sendTickets function...");
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_NAME);
  
  if (!sheet) {
    Logger.log(`ERROR: Could not find sheet with name: '${CONFIG.SHEET_NAME}'`);
    Logger.log("Available sheets are:");
    SpreadsheetApp.getActiveSpreadsheet().getSheets().forEach(s => Logger.log(s.getName()));
    return;
  }
  
  const data = sheet.getDataRange().getValues();
  Logger.log(`Found ${data.length} rows of data.`);
  
  // Starting from row 2 (index 1) to skip headers
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    
    // New Layout:
    // [0]Timestamp, [1]Name, [2]Email(student), [3]RegNo, [4]Phone, [5]Bankslip, [6]Email2, [7]Status
    const name = row[1];
    const email = row[2]; // Using Column C
    const regNo = row[3];
    const status = row[7]; // Column H
    
    Logger.log(`Processing Row ${i+1}: Name=${name}, Email=${email}, Status=${status}`);
    
    // Check if status is NOT sent and email exists
    if (status !== "SENT" && email) {
      try {
        // 1. Generate QR Code Data
        const qrData = `Name: ${name}\nRegNo: ${regNo}`;
        const qrBlob = getQRCodeBlob(qrData);

        // 2. Create Ticket PDF
        const pdfBlob = createTicketPdf(name, regNo, qrBlob);
        
        // 3. Send Email
        MailApp.sendEmail({
          to: email,
          subject: CONFIG.EMAIL_SUBJECT,
          body: `Hi ${name},\n\nPlease find your attached ticket for FIORENZA 2026.\n\nBest,\nEvent Team`,
          attachments: [pdfBlob]
        });
        
        // 4. Update Status (Column H is index 8)
        sheet.getRange(i + 1, 8).setValue("SENT");
        Logger.log(`Sent ticket to ${name}`);
        
      } catch (e) {
        Logger.log(`Error processing ${name}: ${e.message}`);
        sheet.getRange(i + 1, 8).setValue("ERROR: " + e.message);
      }
    }
  }
}

/**
 * Creates a customized ticket PDF using the Google Slide template.
 */
function createTicketPdf(name, regNo, qrBlob) {
  // Make a temporary copy of the template
  const tempFile = DriveApp.getFileById(CONFIG.TEMPLATE_ID).makeCopy(`Ticket-${name}`);
  const tempId = tempFile.getId();
  const deck = SlidesApp.openById(tempId);
  const slide = deck.getSlides()[0];
  
  // Replace Text Placeholders
  slide.replaceAllText("{{Name}}", name);
  slide.replaceAllText("{{RegNo}}", regNo);
  
  // Replace QR Code Placeholder
  // We look for the image with Alt Title "QR_PLACEHOLDER"
  const images = slide.getImages();
  let qrReplaced = false;
  
  for (let i = 0; i < images.length; i++) {
    const img = images[i];
    // Check Alt Title
    if (img.getTitle() === "QR_PLACEHOLDER") {
      img.replace(qrBlob);
      qrReplaced = true;
      break;
    }
  }
  
  // Fallback: if no named image found, notify
  if (!qrReplaced) {
    Logger.log("Warning: Could not find image with Alt Text 'QR_PLACEHOLDER'.");
  }

  deck.saveAndClose();
  
  // Convert to PDF
  const pdfBlob = tempFile.getAs(MimeType.PDF);
  pdfBlob.setName(`Ticket_${name}.pdf`);
  
  // Delete the temp file to keep Drive clean
  tempFile.setTrashed(true);
  
  return pdfBlob;
}

/**
 * Generates a QR code image blob using QuickChart API.
 */
function getQRCodeBlob(text) {
  // Using QuickChart.io for easy QR generation
  const url = `https://quickchart.io/qr?text=${encodeURIComponent(text)}&size=300`;
  const response = UrlFetchApp.fetch(url);
  return response.getBlob();
}

/**
 * First time run helper to setup menu
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Ticket System')
    .addItem('Send Tickets', 'sendTickets')
    .addToUi();
}
