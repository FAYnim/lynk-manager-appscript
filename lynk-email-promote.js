function promote() {
  const now = new Date();

  // === Get Spreadsheet Data ===
  const SPREADSHEET_ID = 'SPREADSHEET_ID_KAMU'; // Ganti ID Spreadsheet Kamu

  const spreadsheet_email_cust = get_spreadsheet_data(SPREADSHEET_ID);

  // Set Promote Message
  const subject = 'Lorem Ipsum #999';

  const body = 'Hello World!';

  for(let j = 1; j < spreadsheet_email_cust.length; j++) {
    // Logger.log(spreadsheet_email_cust[j][2]); // For debugging only

    // 1. Get Email Customer
    let email_addr = spreadsheet_email_cust[j][2];
    
    // 2. Send Log
    Logger.log('Buat draft untuk ' + email_addr);

    // 3. Create Draft
    create_draft(email_addr, subject, body);
  }

  // Get Draft
  const drafts = GmailApp.getDrafts();
  const draft_ctr = drafts.length;


  // Send Draft
  for(let l = 0; l < draft_ctr; l++) {
    send_draft(0);
    Utilities.sleep(5000);
  }

  // check_draft(); // For debugging only
  // Logger.log(spreadsheet_email_cust.length - 2); // For debugging only
  // Logger.log(spreadsheet_email_cust[3][2]); // For debugging only
  // Logger.log(GmailApp.getDrafts()[0].getMessage().getRawContent()); // For debugging only

  // del_draft(0); // For debugging only
  // del_draft(1); // For debugging only
  // del_draft(2); // For debugging only
}

function get_spreadsheet_data(spreadsheet_id) {
  const spreadsheet = SpreadsheetApp.openById(spreadsheet_id);

  const sheet = spreadsheet.getSheets()[0];

  const range = sheet.getDataRange();

  const values = range.getValues();

  return values;
}

function send_draft (id_draft) {
  const draft = GmailApp.getDrafts()[id_draft];
  const send = draft.send();
  Logger.log('Draft berhasil terkirim pada ' + send.getDate());
}

function check_draft() {
  const draft = GmailApp.getDrafts();
  for(let i = 0; i < draft.length; i++) {
    const draft_message = draft[i].getMessage();
    Logger.log(draft_message.getSubject());
  }
}

function create_draft (email_addr, message_subject, message_body) {
  GmailApp.createDraft(email_addr, message_subject, message_body);
  Logger.log('Draft berhasil dibuat!');
}

function del_draft(id_draft) {
  const draft = GmailApp.getDrafts()[id_draft];
  draft.deleteDraft();
  Logger.log('Draft berhasil dihapus!');
}
