// ═══════════════════════════════════════════════════════════════
//  MAINTENANCE TRACKER — Google Apps Script
//  Paste this entire file into your Google Sheet's Script Editor
//  (Extensions → Apps Script), then follow setup steps below.
// ═══════════════════════════════════════════════════════════════

// ── SETUP: Run this ONCE manually to schedule the daily check ──
function setupDailyTrigger() {
  // Remove any existing triggers first to avoid duplicates
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));

  // Read preferred send hour from Settings sheet (default 8 AM)
  const hour = parseInt(getSettings()["Send Time (24h)"] || "8");

  ScriptApp.newTrigger("checkAndSendReminders")
    .timeBased()
    .everyDays(1)
    .atHour(hour)
    .create();

  SpreadsheetApp.getUi().alert(
    `✅ Done! Reminders will be checked daily at ${hour}:00.\n\n` +
    `Make sure to also update your email in the Settings sheet.`
  );
}

// ── MAIN: Called daily by the trigger ─────────────────────────
function checkAndSendReminders() {
  const ss       = SpreadsheetApp.getActiveSpreadsheet();
  const taskSheet = ss.getSheetByName("Tasks");
  const logSheet  = ss.getSheetByName("Email Log");
  const settings  = getSettings();

  if (settings["Reminder Enabled"] !== "YES") {
    Logger.log("Reminders disabled in Settings sheet.");
    return;
  }

  const today     = new Date();
  today.setHours(0, 0, 0, 0);
  const data      = taskSheet.getDataRange().getValues();
  const headers   = data[0]; // row 1 is headers

  // Map column names → zero-based indices
  const col = {};
  headers.forEach((h, i) => col[h] = i);

  let remindersSent = 0;

  for (let r = 1; r < data.length; r++) {
    const row          = data[r];
    const taskName     = row[col["Task Name"]];
    const lastDone     = row[col["Last Completed"]];
    const freqDays     = parseInt(row[col["Frequency (days)"]]);
    const reminderDays = parseInt(row[col["Reminder Days Before"]]);
    const emails       = row[col["Assigned Email(s)"]];
    const notes        = row[col["Notes"]] || "";

    if (!taskName || !lastDone || isNaN(freqDays)) continue;

    const lastDate = new Date(lastDone);
    lastDate.setHours(0, 0, 0, 0);
    const nextDue  = new Date(lastDate);
    nextDue.setDate(nextDue.getDate() + freqDays);

    const daysUntilDue = Math.round((nextDue - today) / (1000 * 60 * 60 * 24));

    // Send if: overdue OR within the reminder window
    const shouldRemind = daysUntilDue <= reminderDays;
    if (!shouldRemind) continue;

    // Determine urgency label
    let urgency, emoji;
    if (daysUntilDue < 0) {
      urgency = `OVERDUE by ${Math.abs(daysUntilDue)} day(s)`;
      emoji   = "🔴";
    } else if (daysUntilDue === 0) {
      urgency = "DUE TODAY";
      emoji   = "🟡";
    } else {
      urgency = `due in ${daysUntilDue} day(s)`;
      emoji   = "🟡";
    }

    // Build and send email to each address
    const recipients = emails.toString().split(",").map(e => e.trim()).filter(Boolean);
    if (recipients.length === 0) continue;

    const subject = `✅ Maintenance Reminder: ${taskName} — ${urgency}`;
    const body    = buildEmailBody(taskName, nextDue, daysUntilDue, urgency, freqDays, notes, settings);

    recipients.forEach(email => {
      try {
        GmailApp.sendEmail(email, subject, "", { htmlBody: body, name: settings["Sender Name"] || "Maintenance Tracker" });
        logEmail(logSheet, taskName, email, nextDue, "✅ Sent");
        remindersSent++;
      } catch (err) {
        logEmail(logSheet, taskName, email, nextDue, `❌ Error: ${err.message}`);
        Logger.log(`Failed to send to ${email}: ${err.message}`);
      }
    });
  }

  Logger.log(`Done. ${remindersSent} reminder(s) sent.`);
}

// ── Mark a task complete from the menu ────────────────────────
function markTaskComplete() {
  const sheet = SpreadsheetApp.getActiveSheet();
  if (sheet.getName() !== "Tasks") {
    SpreadsheetApp.getUi().alert("Please select a row in the Tasks sheet first.");
    return;
  }

  const row        = sheet.getActiveCell().getRow();
  if (row < 2) return; // header row

  const taskName   = sheet.getRange(row, 1).getValue();
  if (!taskName) return;

  const today      = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
  sheet.getRange(row, 4).setValue(today); // Column D = Last Completed

  SpreadsheetApp.getUi().alert(`✅ "${taskName}" marked complete.\nNext due date has been recalculated.`);
}

// ── Send a test email to verify everything works ───────────────
function sendTestEmail() {
  const settings  = getSettings();
  const recipient = settings["Default Email"];
  if (!recipient || recipient === "you@example.com") {
    SpreadsheetApp.getUi().alert("⚠️ Please update your email in the Settings sheet first.");
    return;
  }

  const subject = "✅ Maintenance Tracker — Test Email";
  const body    = `
    <div style="font-family:Arial,sans-serif;max-width:600px;margin:auto;">
      <h2 style="color:#1F4E79;">Maintenance Tracker</h2>
      <p>This is a test email confirming your reminder system is working correctly.</p>
      <p style="color:#555;">Sent from: <strong>${settings["Sender Name"]}</strong></p>
      <hr style="border:none;border-top:1px solid #ddd;"/>
      <p style="font-size:12px;color:#999;">
        You can manage your tasks in the Google Sheet.<br>
        Reminders are checked daily at ${settings["Send Time (24h)"]}:00.
      </p>
    </div>`;

  GmailApp.sendEmail(recipient, subject, "", { htmlBody: body });
  SpreadsheetApp.getUi().alert(`✅ Test email sent to ${recipient}`);
}

// ── Add custom menu when sheet opens ──────────────────────────
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("🔧 Maintenance")
    .addItem("✅ Mark Selected Task Complete", "markTaskComplete")
    .addItem("📧 Send Test Email",             "sendTestEmail")
    .addSeparator()
    .addItem("⚙️ Setup Daily Reminder Trigger", "setupDailyTrigger")
    .addItem("▶️ Run Check Now (manual)",        "checkAndSendReminders")
    .addToUi();
}

// ── Helpers ───────────────────────────────────────────────────
function getSettings() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Settings");
  const data  = sheet.getDataRange().getValues();
  const map   = {};
  for (let r = 1; r < data.length; r++) {
    if (data[r][0]) map[data[r][0]] = data[r][1];
  }
  return map;
}

function logEmail(logSheet, taskName, email, nextDue, status) {
  const tz        = Session.getScriptTimeZone();
  const timestamp = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd HH:mm:ss");
  const dueFmt    = Utilities.formatDate(nextDue, tz, "yyyy-MM-dd");
  logSheet.appendRow([timestamp, taskName, email, dueFmt, status]);
}

function buildEmailBody(taskName, nextDue, daysUntilDue, urgency, freqDays, notes, settings) {
  const tz     = Session.getScriptTimeZone();
  const dueFmt = Utilities.formatDate(nextDue, tz, "MMMM d, yyyy");
  const color  = daysUntilDue < 0 ? "#C00000" : daysUntilDue <= 3 ? "#E07B00" : "#1F4E79";

  return `
<div style="font-family:Arial,sans-serif;max-width:600px;margin:auto;border:1px solid #ddd;border-radius:8px;overflow:hidden;">
  <div style="background:${color};padding:20px 24px;">
    <h2 style="color:#fff;margin:0;">Maintenance Reminder</h2>
    <p style="color:#fff;margin:6px 0 0;opacity:0.9;">${urgency.toUpperCase()}</p>
  </div>
  <div style="padding:24px;">
    <table style="width:100%;border-collapse:collapse;">
      <tr>
        <td style="padding:8px 0;color:#555;width:40%;">Task</td>
        <td style="padding:8px 0;font-weight:bold;color:#222;">${taskName}</td>
      </tr>
      <tr style="background:#f9f9f9;">
        <td style="padding:8px 6px;color:#555;">Due Date</td>
        <td style="padding:8px 6px;font-weight:bold;color:${color};">${dueFmt}</td>
      </tr>
      <tr>
        <td style="padding:8px 0;color:#555;">Frequency</td>
        <td style="padding:8px 0;color:#222;">Every ${freqDays} days</td>
      </tr>
      ${notes ? `
      <tr style="background:#f9f9f9;">
        <td style="padding:8px 6px;color:#555;">Notes</td>
        <td style="padding:8px 6px;color:#222;">${notes}</td>
      </tr>` : ""}
    </table>
    <div style="margin-top:20px;padding:14px;background:#f0f7ff;border-radius:6px;">
      <p style="margin:0;font-size:13px;color:#555;">
        Open your <strong>Google Sheet</strong> to mark this task complete
        and reset the reminder schedule.
      </p>
    </div>
  </div>
  <div style="padding:12px 24px;background:#f5f5f5;border-top:1px solid #eee;">
    <p style="margin:0;font-size:11px;color:#999;">
      Sent by ${settings["Sender Name"] || "Maintenance Tracker"} •
      To stop reminders, set "Reminder Enabled" to NO in the Settings sheet.
    </p>
  </div>
</div>`;
}
