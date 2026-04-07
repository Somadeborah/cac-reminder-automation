/**
 * CAC Annual Return Reminder Automation
 * Author: Omafix
 * Description: Demo version - Automates CAC annual return email reminders
 * for Nigerian businesses using Google Apps Script + Gmail
 * 
 * NOTE: This is a demo version. Core logic is simplified for illustration.
 */

// ============================================================
// CONFIGURATION - Update these values before running
// ============================================================
const CONFIG = {
  SHEET_NAME: "Businesses",        // Name of your Google Sheet tab
  REMINDER_DAYS_BEFORE: 30,        // Days before deadline to send reminder
  SENDER_NAME: "CAC Reminder Bot", // Name that appears in email
};


// ============================================================
// MAIN FUNCTION - Run this to trigger reminders
// ============================================================
function sendCACReminders() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_NAME);
  
  if (!sheet) {
    Logger.log("❌ Sheet not found: " + CONFIG.SHEET_NAME);
    return;
  }

  const data = sheet.getDataRange().getValues();
  const today = new Date();
  let remindersSent = 0;

  // Skip header row (row 0), loop through business records
  for (let i = 1; i < data.length; i++) {
    const businessName  = data[i][0]; // Column A: Business Name
    const email         = data[i][1]; // Column B: Email Address
    const deadlineRaw   = data[i][2]; // Column C: Filing Deadline
    const status        = data[i][3]; // Column D: Status (Pending/Done)

    // Skip if already filed
    if (status === "Done") continue;

    // Skip if email is missing
    if (!email) continue;

    const deadline = new Date(deadlineRaw);
    const daysLeft = Math.ceil((deadline - today) / (1000 * 60 * 60 * 24));

    // Send reminder if within the configured reminder window
    if (daysLeft <= CONFIG.REMINDER_DAYS_BEFORE && daysLeft >= 0) {
      sendReminderEmail(businessName, email, deadline, daysLeft);
      remindersSent++;
    }

    // Send overdue notice if deadline has passed
    if (daysLeft < 0) {
      sendOverdueEmail(businessName, email, deadline);
      remindersSent++;
    }
  }

  Logger.log(`✅ Done! ${remindersSent} reminder(s) sent.`);
}


// ============================================================
// SEND UPCOMING DEADLINE REMINDER
// ============================================================
function sendReminderEmail(businessName, email, deadline, daysLeft) {
  const subject = `⚠️ CAC Annual Return Reminder - ${businessName}`;
  const body = `
Dear ${businessName},

This is a reminder that your CAC Annual Return is due in ${daysLeft} day(s).

📅 Deadline: ${deadline.toDateString()}

Please take the following steps before your deadline:
  1. Log in to the CAC portal: https://pre.cac.gov.ng
  2. Navigate to Annual Returns
  3. Complete and submit your filing
  4. Save your receipt for records

Failing to file on time may result in penalties or company strike-off.

Need help? Contact your accountant or compliance officer immediately.

Regards,
${CONFIG.SENDER_NAME}

--
This is an automated reminder. Do not reply to this email.
  `;

  GmailApp.sendEmail(email, subject, body);
  Logger.log(`📧 Reminder sent to ${businessName} (${email}) — ${daysLeft} days left`);
}


// ============================================================
// SEND OVERDUE NOTICE
// ============================================================
function sendOverdueEmail(businessName, email, deadline) {
  const subject = `🚨 OVERDUE: CAC Annual Return - ${businessName}`;
  const body = `
Dear ${businessName},

Your CAC Annual Return filing is OVERDUE.

📅 Deadline was: ${deadline.toDateString()}

Please act immediately to avoid penalties, fines, or company strike-off 
by the Corporate Affairs Commission (CAC).

Steps to take now:
  1. Visit: https://pre.cac.gov.ng
  2. File your annual return as soon as possible
  3. Pay any applicable late fees

Regards,
${CONFIG.SENDER_NAME}

--
This is an automated reminder. Do not reply to this email.
  `;

  GmailApp.sendEmail(email, subject, body);
  Logger.log(`🚨 Overdue notice sent to ${businessName} (${email})`);
}


// ============================================================
// AUTO TRIGGER SETUP - Run this ONCE to schedule daily checks
// ============================================================
function createDailyTrigger() {
  // Delete existing triggers first to avoid duplicates
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(trigger => ScriptApp.deleteTrigger(trigger));

  // Create a new daily trigger at 8:00 AM
  ScriptApp.newTrigger("sendCACReminders")
    .timeBased()
    .everyDays(1)
    .atHour(8)
    .create();

  Logger.log("✅ Daily trigger set for 8:00 AM");
}


// ============================================================
// HELPER - Convert sheet data to readable format (Demo utility)
// ============================================================
function previewBusinessData() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_NAME);
  const data = sheet.getDataRange().getValues();

  Logger.log("=== Business Data Preview ===");
  for (let i = 1; i < data.length; i++) {
    Logger.log(`${i}. ${data[i][0]} | ${data[i][1]} | Deadline: ${data[i][2]} | Status: ${data[i][3]}`);
  }
}
