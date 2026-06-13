/**
 * Serves the HTML file when the Web App URL is visited.
 */
function doGet(e) {
  setupDatabase();
  
  return HtmlService.createHtmlOutputFromFile('index')
      .setTitle('SmileCare Premium Dental')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Creates the "Appointments" sheet and adds headers if needed.
 */
function setupDatabase() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Appointments");
  
  if (!sheet) {
    sheet = ss.insertSheet("Appointments");
    // Add Headers including the new Email field
    sheet.appendRow(["Timestamp", "Patient Name", "Email Address", "Phone", "Appointment Date", "Reason"]);
    // Style headers
    sheet.getRange("A1:F1").setFontWeight("bold").setBackground("#0ea5e9").setFontColor("white");
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, 6);
  } else {
    // If the sheet exists but is from the old version (5 columns), add the email header
    var headers = sheet.getRange("A1:F1").getValues()[0];
    if (headers[2] !== "Email Address") {
      // We will insert a column for email after Patient Name (Column B)
      sheet.insertColumnAfter(2);
      sheet.getRange("C1").setValue("Email Address").setFontWeight("bold").setBackground("#0ea5e9").setFontColor("white");
    }
  }
}

/**
 * Saves a new appointment to the Google Sheet and sends professional emails.
 * Called from the frontend via google.script.run
 */
function bookAppointment(data) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("Appointments");
    
    // Append the new row with a timestamp and the new email field
    sheet.appendRow([
      new Date(), 
      data.patientName, 
      data.patientEmail,
      data.phone, 
      data.appointmentDate, 
      data.reason
    ]);

    // Send Professional Emails
    sendConfirmationEmails(data);
    
    return { success: true, message: "Appointment booked & confirmation email sent!" };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

/**
 * Sends a beautiful HTML email to both the patient and the doctor.
 */
function sendConfirmationEmails(data) {
  var doctorEmail = Session.getActiveUser().getEmail(); // The clinic owner's email
  
  // 1. Send Email to the Patient
  var patientSubject = "Confirmed: Your Dental Appointment with SmileCare";
  var patientHtmlBody = `
    <div style="font-family: 'Helvetica Neue', Helvetica, Arial, sans-serif; max-width: 600px; margin: 0 auto; background-color: #f8fafc; border-radius: 12px; overflow: hidden; border: 1px solid #e2e8f0;">
      <div style="background: linear-gradient(135deg, #0ea5e9, #2563eb); padding: 30px; text-align: center;">
        <h1 style="color: white; margin: 0; font-size: 24px;">🦷 SmileCare Premium Dental</h1>
      </div>
      <div style="padding: 40px 30px; background-color: white;">
        <h2 style="color: #0f172a; margin-top: 0;">Appointment Confirmed!</h2>
        <p style="color: #475569; font-size: 16px; line-height: 1.6;">Hello <strong>${data.patientName}</strong>,</p>
        <p style="color: #475569; font-size: 16px; line-height: 1.6;">Your dental appointment has been successfully scheduled. We look forward to providing you with world-class, painless care.</p>
        
        <div style="background-color: #f0f9ff; border-left: 4px solid #0ea5e9; padding: 20px; margin: 30px 0; border-radius: 4px;">
          <h3 style="margin: 0 0 15px 0; color: #0369a1; font-size: 16px; text-transform: uppercase; letter-spacing: 1px;">Appointment Details</h3>
          <p style="margin: 5px 0; color: #334155;"><strong>📅 Date:</strong> ${data.appointmentDate}</p>
          <p style="margin: 5px 0; color: #334155;"><strong>📋 Reason:</strong> ${data.reason}</p>
          <p style="margin: 5px 0; color: #334155;"><strong>📞 Phone on file:</strong> ${data.phone}</p>
        </div>
        
        <p style="color: #475569; font-size: 14px;">If you need to reschedule, please contact our clinic at least 24 hours in advance.</p>
      </div>
      <div style="background-color: #1e293b; padding: 20px; text-align: center; color: #94a3b8; font-size: 12px;">
        &copy; ${new Date().getFullYear()} SmileCare Premium Dental. All rights reserved.
      </div>
    </div>
  `;
  
  MailApp.sendEmail({
    to: data.patientEmail,
    subject: patientSubject,
    htmlBody: patientHtmlBody
  });

  // 2. Send Alert Email to the Doctor / Admin
  var doctorSubject = "New Booking: " + data.patientName + " - " + data.appointmentDate;
  var doctorHtmlBody = `
    <div style="font-family: Arial, sans-serif; padding: 20px;">
      <h2>New Appointment Scheduled</h2>
      <p>A new patient has booked an appointment via the web portal.</p>
      <table style="border-collapse: collapse; width: 100%; max-width: 500px;">
        <tr><td style="padding: 10px; border: 1px solid #ddd; background: #f9f9f9; font-weight: bold;">Patient Name</td><td style="padding: 10px; border: 1px solid #ddd;">${data.patientName}</td></tr>
        <tr><td style="padding: 10px; border: 1px solid #ddd; background: #f9f9f9; font-weight: bold;">Email</td><td style="padding: 10px; border: 1px solid #ddd;">${data.patientEmail}</td></tr>
        <tr><td style="padding: 10px; border: 1px solid #ddd; background: #f9f9f9; font-weight: bold;">Phone</td><td style="padding: 10px; border: 1px solid #ddd;">${data.phone}</td></tr>
        <tr><td style="padding: 10px; border: 1px solid #ddd; background: #f9f9f9; font-weight: bold;">Date</td><td style="padding: 10px; border: 1px solid #ddd;">${data.appointmentDate}</td></tr>
        <tr><td style="padding: 10px; border: 1px solid #ddd; background: #f9f9f9; font-weight: bold;">Procedure</td><td style="padding: 10px; border: 1px solid #ddd;">${data.reason}</td></tr>
      </table>
      <br>
      <p><a href="${SpreadsheetApp.getActiveSpreadsheet().getUrl()}">View Google Sheet Database</a></p>
    </div>
  `;
  
  MailApp.sendEmail({
    to: doctorEmail,
    subject: doctorSubject,
    htmlBody: doctorHtmlBody
  });
}

/**
 * Retrieves all appointments from the Google Sheet.
 * Called from the frontend via google.script.run
 */
function getAppointments() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Appointments");
  
  if (!sheet) return [];
  
  var data = sheet.getDataRange().getValues();
  
  // Remove the header row
  data.shift();
  
  var appointments = [];
  
  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    if (row[1] == "") continue;
    
    var dateObj = row[4];
    var dateStr = dateObj;
    if (dateObj instanceof Date) {
      dateStr = dateObj.toLocaleDateString();
    }
    
    appointments.push({
      timestamp: row[0],
      patientName: row[1],
      patientEmail: row[2],
      phone: row[3],
      appointmentDate: dateStr,
      reason: row[5]
    });
  }
  
  return appointments.reverse();
}
