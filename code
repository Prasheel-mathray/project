// Replies to everyone who submits the "Report a Concern" form and logs each case.
const FORM_ID = '1yymW4uxQPor8v0ROxIfc3W9NEZJ4Ufn3xP_s0jLtF4s';
const SHEET_ID = '1qQZ971P1_VJxBmpvsISZFmVF63Sb71zT9hd0VJm6xAQ';
const TEAM_NAME = 'MITR Team';

// Run this ONCE. It connects the form to onReportSubmit and clears old triggers.
function setupTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('onReportSubmit')
    .forForm(FORM_ID)
    .onFormSubmit()
    .create();
}

// Runs automatically on every form submission.
function onReportSubmit(e) {
  const email = e.response.getRespondentEmail();

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName('Cases');
    const caseId = 'MITR-' +
      Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyMMdd') + '-' +
      String(sheet.getLastRow()).padStart(3, '0');

    let status = 'New';
    if (!email) {
      status = 'New (no email found, not acknowledged)';
    } else {
      try {
        MailApp.sendEmail({
          to: email,
          subject: 'We received your report [' + caseId + ']',
          body: buildReply(caseId),
          name: TEAM_NAME
        });
      } catch (err) {
        status = 'New (acknowledgement failed)';
        console.error(err);
      }
    }

    sheet.appendRow([caseId, new Date(), email, 'Report a Concern', status, '']);
  } finally {
    lock.releaseLock();
  }
}

function buildReply(caseId) {
  return `Greetings,

Thank you for reaching out to MITR. We've received your report and a member of our core team will review it shortly and respond to it.

Your case ID: ${caseId}
Please quote this ID in any follow-up.

If you need to talk to someone sooner, you can book a slot through "Book a Coffee" on the MITR Wellness Portal:
https://mitrwellnessportal.vercel.app/directory.html

Warm regards,
Team MITR`;
}
