const SHEET_NAME = 'LibraryManagement'; // スプレッドシートのシート名

// 書籍追加
function addBook(isbn, title, author, year, genre, location, status) {
  Logger.log('addBook - Adding book: ' + JSON.stringify({ isbn, title, author, year, genre, location, status }));
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const isbnColumnIndex = headers.indexOf('ISBN');
  const titleColumnIndex = headers.indexOf('タイトル');
  const authorColumnIndex = headers.indexOf('著者');

  if (isbnColumnIndex === -1 || titleColumnIndex === -1 || authorColumnIndex === -1) {
    return ContentService.createTextOutput(
      JSON.stringify({ success: false, message: 'スプレッドシートに必要な列（ISBN、タイトル、または著者）が見つかりません。' })
    ).setMimeType(ContentService.MimeType.JSON);
  }

  // 重複チェック
  Logger.log('重複チェック開始');
  Logger.log(`送信データ - ISBN: ${isbn}, タイトル: ${title}, 著者: ${author}`);
  const isDuplicate = data.slice(1).some(row => {
    const existingIsbn = String(row[isbnColumnIndex] || '').trim();
    const existingTitle = String(row[titleColumnIndex] || '').trim();
    const existingAuthor = String(row[authorColumnIndex] || '').trim();

    const isTitleMatch = isbn && existingIsbn === isbn && title && existingTitle === title;
    const isAuthorMatch = isbn && existingIsbn === isbn && author && existingAuthor === author;

    Logger.log(`検証 - ISBN: ${existingIsbn}, タイトル: ${existingTitle}, 著者: ${existingAuthor}`);
    Logger.log(`タイトル一致: ${isTitleMatch}, 著者一致: ${isAuthorMatch}`);

    return isTitleMatch || isAuthorMatch;
  });

  Logger.log(`重複あり: ${isDuplicate}`);
  if (isDuplicate) {
    return ContentService.createTextOutput(
      JSON.stringify({ success: false, message: 'このISBNコードとタイトル、またはISBNコードと著者の組み合わせは既に登録されています。' })
    ).setMimeType(ContentService.MimeType.JSON);
  }

  // 書籍登録
  try {
    sheet.appendRow([
      isbn ? isbn.trim() : '',
      title ? title.trim() : '',
      author ? author.trim() : '',
      year ? year.trim() : '',
      genre ? genre.trim() : '',
      location ? location.trim() : '',
      status ? status.trim() : ''
    ]);

    return ContentService.createTextOutput(
      JSON.stringify({ success: true })
    ).setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    Logger.log('addBook - Error: ' + error.message);
    return ContentService.createTextOutput(
      JSON.stringify({ success: false, message: 'スプレッドシートへの登録中にエラーが発生しました: ' + error.message })
    ).setMimeType(ContentService.MimeType.JSON);
  }
}

// doGet: GETリクエストを受け付ける
function doGet(e) {
  e = e || { parameter: {} };
  Logger.log('doGet - Received Data: ' + JSON.stringify(e.parameter));

  const action = e.parameter.action || 'default';
  if (action === 'getBooks') {
    return getBooks();
  } else if (action === 'addBook') {
    const isbn = e.parameter.isbn || '';
    const title = e.parameter.title || '';
    const author = e.parameter.author || '';
    const year = e.parameter.year || '';
    const genre = e.parameter.genre || '';
    const location = e.parameter.location || '';
    const status = e.parameter.status || '';
    return addBook(isbn, title, author, year, genre, location, status);
  } else {
    return ContentService.createTextOutput(
      JSON.stringify({ success: false, message: 'Invalid action' })
    ).setMimeType(ContentService.MimeType.JSON);
  }
}

// doPost: POSTリクエストを受け付けるため、doGetを呼び出す
function doPost(e) {
  return doGet(e);
}

function getBooks() {
  Logger.log('getBooks - Fetching all books');
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const rows = data.slice(1);
  const books = rows.map(row => {
    const book = {};
    headers.forEach((header, index) => {
      book[header] = row[index];
    });
    return book;
  });
  return ContentService.createTextOutput(JSON.stringify(books)).setMimeType(ContentService.MimeType.JSON);
}
