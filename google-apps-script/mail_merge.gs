/**
 * Google Sheets: columns A–E are Email, Name, Company, Debt, Status.
 * Update the message, subject and PDF_FOLDER_ID before use.
 * PDF attachments are matched by the exact name <Company>.pdf.
 */
const PDF_FOLDER_ID = 'PASTE_FOLDER_ID_HERE';
const SUBJECT = 'Уведомление о задолженности';
const STATUS_SENT = 'Отправлено';
const STATUS_DRAFT = 'Черновик создан';

/** Sends messages with matching PDF attachments. */
function sendEmailsWithHTMLTemplateAndPDF() {
  processRows_('sendWithPdf');
}

/** Creates Gmail drafts with matching PDF attachments; does not send them. */
function createDraftsWithHTMLAndPDF() {
  processRows_('draftWithPdf');
}

/** Sends messages without attachments. */
function sendEmailsWithHTMLOnly() {
  processRows_('sendWithoutPdf');
}

function processRows_(mode) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const rows = sheet.getDataRange().getDisplayValues();
  const needsPdf = mode !== 'sendWithoutPdf';
  if (needsPdf && PDF_FOLDER_ID === 'PASTE_FOLDER_ID_HERE') {
    throw new Error('Set PDF_FOLDER_ID to the ID of your Google Drive folder.');
  }
  const folder = needsPdf ? DriveApp.getFolderById(PDF_FOLDER_ID) : null;

  for (let i = 1; i < rows.length; i++) {
    const [email, name, company, debt, status] = rows[i];
    // Do not process rows already handled by either sending or drafting.
    if (status === STATUS_SENT || status === STATUS_DRAFT) continue;
    if (!email.trim()) {
      console.log(`Row ${i + 1}: no email; skipped.`);
      continue;
    }

    const html = buildMessage_(name, company, debt, needsPdf);
    const options = {htmlBody: html};
    if (needsPdf) {
      const files = folder.getFilesByName(company + '.pdf');
      if (!files.hasNext()) {
        console.log(`Row ${i + 1}: PDF not found for ${company}; skipped.`);
        continue;
      }
      const file = files.next();
      if (files.hasNext()) {
        console.log(`Row ${i + 1}: multiple PDFs named ${company}.pdf; skipped.`);
        continue;
      }
      options.attachments = [file.getBlob()];
    }

    if (mode === 'draftWithPdf') {
      GmailApp.createDraft(email, SUBJECT, 'См. HTML-версию письма.', options);
      sheet.getRange(i + 1, 5).setValue(STATUS_DRAFT);
    } else {
      GmailApp.sendEmail(email, SUBJECT, 'См. HTML-версию письма.', options);
      sheet.getRange(i + 1, 5).setValue(STATUS_SENT);
    }
    SpreadsheetApp.flush();
  }
}

function buildMessage_(name, company, debt, hasAttachment) {
  const closing = hasAttachment
    ? 'Пожалуйста, ознакомьтесь с приложенным документом.'
    : 'Пожалуйста, погасите задолженность в ближайшее время.';
  return `<p>Здравствуйте, <strong>${escapeHtml_(name)}</strong>!</p>
<p>Это напоминание о задолженности вашей компании <strong>${escapeHtml_(company)}</strong>.</p>
<p>Сумма задолженности составляет: <strong>${escapeHtml_(debt)} руб.</strong></p>
<p>${closing}</p><p>С уважением,<br>Юридический отдел</p>`;
}

function escapeHtml_(value) {
  return String(value).replace(/[&<>"']/g, function (char) {
    return {'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'}[char];
  });
}
