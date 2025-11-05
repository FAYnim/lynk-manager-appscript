function email_scraper() {
  const SENDER_TARGET = 'notification@lynk.id';

  const SPREADSHEET_ID = 'Spreadsheet ID'; // Ubah spreadsheet ID nya

  const SEARCH_QUERY = 'from:' + SENDER_TARGET;
  
  const EMAIL_REGEX = /([a-zA-Z0-9._-]+@[a-zA-Z0-9._-]+\.[a-zA-Z0-9._-]+)/g;

  const HEADER = ['Subjek', 'Sender', 'Email Customer', 'Tanggal'];

  const threads = GmailApp.search(SEARCH_QUERY);

  let dataEmail = [];
  for (let i = 0; i < threads.length; i++) {
    // Ambil pesan pertama dalam thread
    const thread = threads[i]; 
    const messages = thread.getMessages();
    
    for (let j = 0; j < messages.length; j++) {
      const message = messages[j];

      // Ambil data yang dibutuhkan
      const subject = message.getSubject();
      if(subject != "Sales notification"){
        continue;
      }
      const sender = message.getFrom();
      const body = message.getPlainBody();

      const extractedEmails = body.match(EMAIL_REGEX);

      // Jika ada alamat email yang ditemukan di body
      if (extractedEmails) {
        // Hapus duplikat dan gabungkan menjadi string untuk kemudahan penyimpanan
        const uniqueEmails = [...new Set(extractedEmails)].join(', ');
        
        dataEmail.push([
          subject, 
          sender, 
          uniqueEmails, 
          message.getDate() // Tambahkan tanggal agar lebih informatif
        ]);
        
      } else {
        // Jika tidak ada email yang ditemukan
        dataEmail.push([
          subject, 
          sender, 
          'Tidak Ada Email Ditemukan', 
          message.getDate()
        ]);
      }            
    }
  }

  Logger.log('Ditemukan ' + dataEmail.length + ' email dari ' + SENDER_TARGET);
  Logger.log(dataEmail);

  
  // Pastikan Anda telah membuat spreadsheet dan ganti ID di bawah
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID); 
  const sheet = ss.getSheetByName('data') || ss.getSheets()[0];
  
  if (dataEmail.length > 0) {

    // Hapus semua data lama di sheet, tetapi biarkan header jika sudah ada
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) { 
      // Hitung jumlah baris data yang ada (total baris - baris header)
      const numRowsToDelete = lastRow - 1;
      
      // Hapus data yang ada, mulai dari baris ke-2
      // Kita menggunakan .clearContent() pada rentang yang valid (numRowsToDelete >= 1)
      sheet.getRange(2, 1, numRowsToDelete, sheet.getLastColumn()).clearContent();
      Logger.log('Berhasil menghapus ' + numRowsToDelete + ' baris data lama.');
    }

    // Pastikan header ada di baris pertama
    sheet.getRange(1, 1, 1, HEADER.length).setValues([HEADER]);

    if (dataEmail.length > 0) {
      // Tulis semua data baru mulai dari baris kedua
      sheet.getRange(2, 1, dataEmail.length, HEADER.length).setValues(dataEmail);
      Logger.log('Berhasil menulis ' + dataEmail.length + ' baris data.');
      
      // Tampilkan notifikasi berhasil
      Logger.log('Sukses', 'Berhasil menemukan dan menulis ' + dataEmail.length + ' pesan ke Sheet.');
    } else {
      Logger.log('Tidak ditemukan email dari sender: ' + SENDER_TARGET);
      Logger.log('Informasi', 'Tidak ditemukan email dari ' + SENDER_TARGET + '.', Browser.Buttons.OK);
    }
  }
}
