/**
 * 蔵書管理システム (LibraryManagementSystem) バックエンド (Google Apps Script)
 *
 * 【機能一覧】
 * - 簡易パスワード認証 (スクリプトプロパティ: APP_PASSWORD)
 * - 初期セットアップ & 既存データへのID自動採番 (setupDatabase)
 * - 蔵書の取得・追加（重複警告＋2冊目登録許可）・編集・削除・一括取り込み
 * - マスタ管理（書籍の種類=ジャンル / 所蔵場所 の追加・名称変更・削除）
 * - 複数公開書誌APIの相互参照 (openBD / NDLサーチ / CiNii Books[任意] / Google Books / Open Library)
 * - 既存データの欠損書誌情報一括補完
 */

const BOOK_SHEET_NAME = 'LibraryManagement';
const GENRE_SHEET_NAME = 'Genres';
const LOCATION_SHEET_NAME = 'Locations';

// 既存の A1〜G1 は変更せず、H〜J 列を後方拡張する
const BOOK_HEADERS = [
  'ISBN',
  'タイトル',
  '著者',
  '出版年',
  'ジャンル',
  '所蔵場所',
  '貸出状況',
  '出版社',
  'ID',
  '更新日時'
];

const DEFAULT_GENRES = ['概説書', '辞書・辞典', '論文集', '政治史'];
const DEFAULT_LOCATIONS = ['自宅', '研究室', '未設定'];
const DEFAULT_LOCATION_VALUE = '未設定';
const DEFAULT_STATUS_VALUE = '在庫';

// ============================================================
// 初期セットアップ・管理用関数（GASエディタから手動実行）
// ============================================================

/**
 * データベース（スプレッドシート）を新構造へ安全に移行・初期化する関数。
 * 何度実行しても既存データ（A〜G列）を壊さず、不足列・未採番ID・マスタシートのみ整備します。
 * GASエディタ上部の関数選択で「setupDatabase」を選び「実行」してください。
 */
function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const bookSheet = ss.getSheetByName(BOOK_SHEET_NAME);
  if (!bookSheet) {
    throw new Error(`シート「${BOOK_SHEET_NAME}」が見つかりません。`);
  }

  // 1. 不足しているヘッダー列（出版社・ID・更新日時）を右端に追加
  const lastCol = Math.max(bookSheet.getLastColumn(), 1);
  const currentHeaders = bookSheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || '').trim());
  while (currentHeaders.length > 0 && currentHeaders[currentHeaders.length - 1] === '') {
    currentHeaders.pop();
  }

  const missingHeaders = BOOK_HEADERS.filter(h => currentHeaders.indexOf(h) === -1);
  if (missingHeaders.length > 0) {
    bookSheet.getRange(1, currentHeaders.length + 1, 1, missingHeaders.length).setValues([missingHeaders]);
  }

  // 更新後のヘッダーマップを取得
  const updatedLastCol = bookSheet.getLastColumn();
  const headers = bookSheet.getRange(1, 1, 1, updatedLastCol).getValues()[0].map(h => String(h || '').trim());
  const colMap = buildHeaderMap_(headers);

  // 2. 既存行に未採番の ID と 更新日時 を自動付与
  const lastRow = bookSheet.getLastRow();
  let assignedIdCount = 0;
  const existingGenres = new Set();
  const existingLocations = new Set();

  if (lastRow >= 2) {
    const dataRange = bookSheet.getRange(2, 1, lastRow - 1, updatedLastCol);
    const values = dataRange.getValues();

    let maxIdNum = 0;
    values.forEach(row => {
      const idStr = String(row[colMap['ID']] || '').trim();
      const match = /^B(\d+)$/.exec(idStr);
      if (match) {
        maxIdNum = Math.max(maxIdNum, parseInt(match[1], 10));
      }
    });

    const nowStr = formatTimestamp_(new Date());
    let modified = false;

    values.forEach(row => {
      // 完全な空行はスキップ
      const hasContent = row.some(cell => String(cell || '').trim() !== '');
      if (!hasContent) return;

      const genreVal = String(row[colMap['ジャンル']] || '').trim();
      if (genreVal) existingGenres.add(genreVal);

      const locVal = String(row[colMap['所蔵場所']] || '').trim();
      if (locVal) existingLocations.add(locVal);

      if (!String(row[colMap['ID']] || '').trim()) {
        maxIdNum += 1;
        row[colMap['ID']] = formatBookId_(maxIdNum);
        assignedIdCount += 1;
        modified = true;
      }

      if (!String(row[colMap['更新日時']] || '').trim()) {
        row[colMap['更新日時']] = nowStr;
        modified = true;
      }
    });

    if (modified) {
      dataRange.setValues(values);
    }
  }

  // 3. Genres シートを作成・初期データ投入
  const genreCount = ensureMasterSheet_(
    ss,
    GENRE_SHEET_NAME,
    'ジャンル名',
    mergeUniqueLists_(Array.from(existingGenres), DEFAULT_GENRES)
  );

  // 4. Locations シートを作成・初期データ投入
  const locationCount = ensureMasterSheet_(
    ss,
    LOCATION_SHEET_NAME,
    '所蔵場所名',
    mergeUniqueLists_(DEFAULT_LOCATIONS, Array.from(existingLocations))
  );

  Logger.log('=== setupDatabase 完了 ===');
  Logger.log(`追加した列: ${missingHeaders.length > 0 ? missingHeaders.join(', ') : 'なし（設定済み）'}`);
  Logger.log(`新規採番したID件数: ${assignedIdCount}`);
  Logger.log(`Genres マスタ件数: ${genreCount}`);
  Logger.log(`Locations マスタ件数: ${locationCount}`);
}

/**
 * スクリプトプロパティとシート構成の設定状況を確認する診断用関数。
 * GASエディタから「checkSetupStatus」を実行してログを確認できます。
 */
function checkSetupStatus() {
  const props = PropertiesService.getScriptProperties();
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  Logger.log('=== スクリプトプロパティ確認 ===');
  Logger.log('APP_PASSWORD: ' + (props.getProperty('APP_PASSWORD') ? '設定済み' : '未設定（※必須）'));
  Logger.log('GOOGLE_BOOKS_API_KEY: ' + (props.getProperty('GOOGLE_BOOKS_API_KEY') ? '設定済み' : '未設定（※設定推奨）'));
  Logger.log('CINII_APP_ID: ' + (props.getProperty('CINII_APP_ID') ? '設定済み' : '未設定（任意）'));

  Logger.log('=== シート構成確認 ===');
  [BOOK_SHEET_NAME, GENRE_SHEET_NAME, LOCATION_SHEET_NAME].forEach(name => {
    const sheet = ss.getSheetByName(name);
    Logger.log(`${name}: ${sheet ? `あり (${Math.max(sheet.getLastRow() - 1, 0)}件)` : '未作成（setupDatabaseを実行してください）'}`);
  });
}

// ============================================================
// Webアプリ エントリポイント (doGet / doPost)
// ============================================================

function doGet(e) {
  return handleRequest_(e);
}

function doPost(e) {
  return handleRequest_(e);
}

function handleRequest_(e) {
  try {
    const params = extractParams_(e);
    const action = String(params.action || '').trim();

    // 簡易パスワード検証（全アクション共通）
    const authResult = verifyPassword_(params.password);
    if (!authResult.ok) {
      return jsonResponse_({
        success: false,
        code: authResult.code,
        message: authResult.message
      });
    }

    switch (action) {
      case 'verifyAuth':
        return jsonResponse_({ success: true, message: '認証に成功しました。' });

      case 'getInitialData':
        return jsonResponse_(getInitialData_());

      case 'getBooks':
        return jsonResponse_({ success: true, books: getAllBooks_() });

      case 'addBook':
        return jsonResponse_(addBook_(params));

      case 'bulkAddBooks':
        return jsonResponse_(bulkAddBooks_(params));

      case 'updateBook':
        return jsonResponse_(updateBook_(params));

      case 'deleteBook':
        return jsonResponse_(deleteBook_(params));

      case 'getMasters':
        return jsonResponse_({
          success: true,
          genres: getMasterList_(GENRE_SHEET_NAME),
          locations: getMasterList_(LOCATION_SHEET_NAME)
        });

      case 'addMaster':
        return jsonResponse_(addMaster_(params.type, params.name));

      case 'renameMaster':
        return jsonResponse_(renameMaster_(params.type, params.oldName, params.newName));

      case 'deleteMaster':
        return jsonResponse_(deleteMaster_(params.type, params.name, params.migrateTo, params.force));

      case 'lookupBook':
        return jsonResponse_(lookupBookByIsbn_(params.isbn, params.fetchAll === 'true'));

      case 'searchBooks':
        return jsonResponse_(searchBooksByQuery_(params.title, params.author, params.publisher));

      case 'importFromUrl':
        return jsonResponse_(importBookFromUrl_(params.url));

      case 'enrichBooks':
        return jsonResponse_(enrichMissingBooks_(params.limit, params.startIndex, params.allowTitleAuthor === 'true'));

      default:
        return jsonResponse_({
          success: false,
          code: 'INVALID_ACTION',
          message: `不正なアクションです: ${action}`
        });
    }
  } catch (error) {
    Logger.log('handleRequest_ Error: ' + error.stack);
    return jsonResponse_({
      success: false,
      code: 'INTERNAL_ERROR',
      message: 'サーバー処理中にエラーが発生しました: ' + error.message
    });
  }
}

// ============================================================
// 認証・リクエスト解析ヘルパー
// ============================================================

function extractParams_(e) {
  const params = Object.assign({}, (e && e.parameter) ? e.parameter : {});

  // JSON ボディで POST された場合にも対応
  if (e && e.postData && e.postData.contents) {
    const contentType = String(e.postData.type || '').toLowerCase();
    if (contentType.indexOf('application/json') !== -1) {
      try {
        const body = JSON.parse(e.postData.contents);
        if (body && typeof body === 'object') {
          Object.assign(params, body);
        }
      } catch (err) {
        Logger.log('JSON parse skipped: ' + err.message);
      }
    }
  }
  return params;
}

function verifyPassword_(inputPassword) {
  const expected = PropertiesService.getScriptProperties().getProperty('APP_PASSWORD');
  if (!expected) {
    return {
      ok: false,
      code: 'PASSWORD_NOT_SET',
      message: 'GASのスクリプトプロパティに APP_PASSWORD が設定されていません。'
    };
  }
  if (!inputPassword || String(inputPassword) !== String(expected)) {
    return {
      ok: false,
      code: 'UNAUTHORIZED',
      message: 'パスワードが正しくありません。'
    };
  }
  return { ok: true };
}

function jsonResponse_(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

// ============================================================
// 初期データ取得・蔵書 CRUD
// ============================================================

function getInitialData_() {
  const props = PropertiesService.getScriptProperties();
  return {
    success: true,
    books: getAllBooks_(),
    genres: getMasterList_(GENRE_SHEET_NAME),
    locations: getMasterList_(LOCATION_SHEET_NAME),
    sourcesEnabled: {
      openBD: true,
      ndl: true,
      googleBooks: true,
      openLibrary: true,
      cinii: Boolean(props.getProperty('CINII_APP_ID'))
    }
  };
}

function getAllBooks_() {
  const sheet = getBookSheet_();
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return [];

  const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = values[0].map(h => String(h || '').trim());
  const colMap = buildHeaderMap_(headers);

  const books = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const hasContent = row.some(cell => String(cell || '').trim() !== '');
    if (!hasContent) continue;

    books.push(rowToBookObject_(row, colMap));
  }
  return books;
}

function addBook_(params) {
  const isbn = normalizeIsbn_(params.isbn || '');
  const title = String(params.title || '').trim();
  const author = String(params.author || '').trim();
  const year = extractYear_(params.year || '');
  const genre = String(params.genre || '').trim();
  const location = String(params.location || '').trim() || DEFAULT_LOCATION_VALUE;
  const status = String(params.status || '').trim() || DEFAULT_STATUS_VALUE;
  const publisher = String(params.publisher || '').trim();
  const allowDuplicate = String(params.allowDuplicate || '').toLowerCase() === 'true';

  if (!title) {
    return { success: false, code: 'VALIDATION_ERROR', message: 'タイトルを入力してください。' };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sheet = getBookSheet_();
    const { headers, colMap } = getBookSheetHeaders_(sheet);
    const existingBooks = getAllBooks_();

    // 重複チェック（2冊目許可フラグがない場合は既存情報を添えて警告を返す）
    if (!allowDuplicate) {
      const duplicates = findDuplicateBooks_(existingBooks, isbn, title, author);
      if (duplicates.length > 0) {
        return {
          success: false,
          code: 'DUPLICATE_BOOK',
          duplicate: true,
          existingBooks: duplicates,
          message: '同じ書籍がすでに登録されています。2冊目として登録するか確認してください。'
        };
      }
    }

    const nextId = generateNextBookId_(existingBooks);
    const nowStr = formatTimestamp_(new Date());

    const bookObj = {
      id: nextId,
      isbn: isbn,
      title: title,
      author: author,
      year: year,
      genre: genre,
      location: location,
      status: status,
      publisher: publisher,
      updatedAt: nowStr
    };

    const newRow = buildRowFromBookObject_(bookObj, headers, colMap);
    sheet.appendRow(newRow);

    // マスタに未登録のジャンル・所蔵場所があれば自動でマスタに追加
    if (genre) ensureMasterValueExists_(GENRE_SHEET_NAME, genre);
    if (location) ensureMasterValueExists_(LOCATION_SHEET_NAME, location);

    return {
      success: true,
      book: bookObj,
      message: '登録が完了しました。'
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 複数書籍の一括追加（Phase 5 のブクログ CSV 取り込み等で使用）
 * params.books: JSON文字列または配列 [{ isbn, title, author, publisher, year, genre, location, status }, ...]
 * params.duplicatePolicy: 'skip'（デフォルト） | 'allow'
 */
function bulkAddBooks_(params) {
  let items = params.books;
  if (typeof items === 'string') {
    items = JSON.parse(items);
  }
  if (!Array.isArray(items) || items.length === 0) {
    return { success: false, code: 'VALIDATION_ERROR', message: '取り込む書籍データが空です。' };
  }

  const duplicatePolicy = String(params.duplicatePolicy || 'skip').toLowerCase();
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const sheet = getBookSheet_();
    const { headers, colMap } = getBookSheetHeaders_(sheet);
    const existingBooks = getAllBooks_();

    let maxIdNum = getMaxBookIdNum_(existingBooks);
    const nowStr = formatTimestamp_(new Date());

    const rowsToAppend = [];
    const addedBooks = [];
    const skippedBooks = [];
    const newGenres = new Set();
    const newLocations = new Set();

    items.forEach(raw => {
      const title = String(raw.title || '').trim();
      if (!title) return;

      const isbn = normalizeIsbn_(raw.isbn || '');
      const author = String(raw.author || '').trim();
      const publisher = String(raw.publisher || '').trim();
      const year = extractYear_(raw.year || '');
      const genre = String(raw.genre || '').trim();
      const location = String(raw.location || '').trim() || DEFAULT_LOCATION_VALUE;
      const status = String(raw.status || '').trim() || DEFAULT_STATUS_VALUE;

      if (duplicatePolicy === 'skip') {
        const duplicates = findDuplicateBooks_(existingBooks, isbn, title, author);
        if (duplicates.length > 0) {
          skippedBooks.push({ isbn: isbn, title: title, reason: '重複のためスキップ' });
          return;
        }
      }

      maxIdNum += 1;
      const bookObj = {
        id: formatBookId_(maxIdNum),
        isbn: isbn,
        title: title,
        author: author,
        year: year,
        genre: genre,
        location: location,
        status: status,
        publisher: publisher,
        updatedAt: nowStr
      };

      rowsToAppend.push(buildRowFromBookObject_(bookObj, headers, colMap));
      addedBooks.push(bookObj);
      existingBooks.push(bookObj);

      if (genre) newGenres.add(genre);
      if (location) newLocations.add(location);
    });

    if (rowsToAppend.length > 0) {
      const startRow = sheet.getLastRow() + 1;
      sheet.getRange(startRow, 1, rowsToAppend.length, headers.length).setValues(rowsToAppend);
    }

    newGenres.forEach(g => ensureMasterValueExists_(GENRE_SHEET_NAME, g));
    newLocations.forEach(l => ensureMasterValueExists_(LOCATION_SHEET_NAME, l));

    return {
      success: true,
      addedCount: addedBooks.length,
      skippedCount: skippedBooks.length,
      skippedBooks: skippedBooks,
      message: `${addedBooks.length}件を登録しました（スキップ: ${skippedBooks.length}件）。`
    };
  } finally {
    lock.releaseLock();
  }
}

function updateBook_(params) {
  const targetId = String(params.id || '').trim();
  if (!targetId) {
    return { success: false, code: 'VALIDATION_ERROR', message: '更新対象のIDが指定されていません。' };
  }

  const title = String(params.title || '').trim();
  if (!title) {
    return { success: false, code: 'VALIDATION_ERROR', message: 'タイトルを入力してください。' };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sheet = getBookSheet_();
    const { headers, colMap } = getBookSheetHeaders_(sheet);
    const rowIndex = findRowIndexById_(sheet, colMap['ID'], targetId);

    if (rowIndex === -1) {
      return { success: false, code: 'NOT_FOUND', message: `指定されたID（${targetId}）の書籍が見つかりません。` };
    }

    const currentRow = sheet.getRange(rowIndex, 1, 1, headers.length).getValues()[0];
    const currentBook = rowToBookObject_(currentRow, colMap);

    const updatedBook = {
      id: targetId,
      isbn: params.isbn !== undefined ? normalizeIsbn_(params.isbn) : currentBook.isbn,
      title: title,
      author: params.author !== undefined ? String(params.author).trim() : currentBook.author,
      year: params.year !== undefined ? extractYear_(params.year) : currentBook.year,
      genre: params.genre !== undefined ? String(params.genre).trim() : currentBook.genre,
      location: params.location !== undefined ? (String(params.location).trim() || DEFAULT_LOCATION_VALUE) : currentBook.location,
      status: params.status !== undefined ? (String(params.status).trim() || DEFAULT_STATUS_VALUE) : currentBook.status,
      publisher: params.publisher !== undefined ? String(params.publisher).trim() : currentBook.publisher,
      updatedAt: formatTimestamp_(new Date())
    };

    const updatedRow = buildRowFromBookObject_(updatedBook, headers, colMap, currentRow);
    sheet.getRange(rowIndex, 1, 1, headers.length).setValues([updatedRow]);

    if (updatedBook.genre) ensureMasterValueExists_(GENRE_SHEET_NAME, updatedBook.genre);
    if (updatedBook.location) ensureMasterValueExists_(LOCATION_SHEET_NAME, updatedBook.location);

    return {
      success: true,
      book: updatedBook,
      message: '書籍情報を更新しました。'
    };
  } finally {
    lock.releaseLock();
  }
}

function deleteBook_(params) {
  const targetId = String(params.id || '').trim();
  if (!targetId) {
    return { success: false, code: 'VALIDATION_ERROR', message: '削除対象のIDが指定されていません。' };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sheet = getBookSheet_();
    const { colMap } = getBookSheetHeaders_(sheet);
    const rowIndex = findRowIndexById_(sheet, colMap['ID'], targetId);

    if (rowIndex === -1) {
      return { success: false, code: 'NOT_FOUND', message: `指定されたID（${targetId}）の書籍が見つかりません。` };
    }

    sheet.deleteRow(rowIndex);
    return {
      success: true,
      deletedId: targetId,
      message: '書籍を削除しました。'
    };
  } finally {
    lock.releaseLock();
  }
}

// ============================================================
// マスタ管理（ジャンル＝書籍の種類 / 所蔵場所）
// ============================================================

function resolveMasterMeta_(type) {
  if (type === 'genre') {
    return { sheetName: GENRE_SHEET_NAME, headerName: 'ジャンル名', bookColumnName: 'ジャンル', label: '書籍の種類（ジャンル）' };
  }
  if (type === 'location') {
    return { sheetName: LOCATION_SHEET_NAME, headerName: '所蔵場所名', bookColumnName: '所蔵場所', label: '所蔵場所' };
  }
  throw new Error(`不正なマスタ種別です: ${type}`);
}

function getRawMasterList_(sheet) {
  if (!sheet || sheet.getLastRow() < 2) {
    return [];
  }
  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
  return values
    .map(row => String(row[0] || '').trim())
    .filter(v => v !== '');
}

function getMasterList_(sheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  const rawList = getRawMasterList_(sheet);
  if (rawList.length === 0) {
    return sheetName === GENRE_SHEET_NAME ? DEFAULT_GENRES.slice() : DEFAULT_LOCATIONS.slice();
  }
  return rawList;
}

function addMaster_(type, name) {
  const meta = resolveMasterMeta_(type);
  const cleanName = String(name || '').trim();
  if (!cleanName) {
    return { success: false, code: 'VALIDATION_ERROR', message: `${meta.label}の名前を入力してください。` };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureMasterSheet_(ss, meta.sheetName, meta.headerName, []);
    const sheet = ss.getSheetByName(meta.sheetName);
    const list = getRawMasterList_(sheet);

    if (list.indexOf(cleanName) !== -1) {
      return { success: false, code: 'DUPLICATE_MASTER', message: `「${cleanName}」はすでに登録されています。` };
    }

    sheet.appendRow([cleanName, list.length + 1]);
    return {
      success: true,
      items: getMasterList_(meta.sheetName),
      message: `「${cleanName}」を追加しました。`
    };
  } finally {
    lock.releaseLock();
  }
}

function renameMaster_(type, oldName, newName) {
  const meta = resolveMasterMeta_(type);
  const cleanOld = String(oldName || '').trim();
  const cleanNew = String(newName || '').trim();

  if (!cleanOld || !cleanNew) {
    return { success: false, code: 'VALIDATION_ERROR', message: '変更前と変更後の名前を指定してください。' };
  }
  if (cleanOld === cleanNew) {
    return { success: false, code: 'VALIDATION_ERROR', message: '同じ名前には変更できません。' };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(meta.sheetName);
    if (!sheet) {
      return { success: false, code: 'NOT_FOUND', message: `シート「${meta.sheetName}」が見つかりません。setupDatabaseを実行してください。` };
    }

    const list = getMasterList_(meta.sheetName);
    if (list.indexOf(cleanNew) !== -1) {
      return { success: false, code: 'DUPLICATE_MASTER', message: `「${cleanNew}」はすでに存在します。` };
    }

    const lastRow = sheet.getLastRow();
    let targetRow = -1;
    if (lastRow >= 2) {
      const names = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < names.length; i++) {
        if (String(names[i][0] || '').trim() === cleanOld) {
          targetRow = i + 2;
          break;
        }
      }
    }

    if (targetRow === -1) {
      return { success: false, code: 'NOT_FOUND', message: `「${cleanOld}」が見つかりません。` };
    }

    sheet.getRange(targetRow, 1).setValue(cleanNew);

    // 蔵書シート側の該当行も一括で新名称に更新
    const updatedBookCount = replaceBookColumnValue_(meta.bookColumnName, cleanOld, cleanNew);

    return {
      success: true,
      items: getMasterList_(meta.sheetName),
      updatedBookCount: updatedBookCount,
      message: `「${cleanOld}」を「${cleanNew}」に変更しました（書籍 ${updatedBookCount} 件も自動更新）。`
    };
  } finally {
    lock.releaseLock();
  }
}

function deleteMaster_(type, name, migrateTo, force) {
  const meta = resolveMasterMeta_(type);
  const cleanName = String(name || '').trim();
  const cleanMigrateTo = String(migrateTo || '').trim();
  const isForce = String(force || '').toLowerCase() === 'true';

  if (!cleanName) {
    return { success: false, code: 'VALIDATION_ERROR', message: '削除対象を指定してください。' };
  }
  if (type === 'location' && cleanName === DEFAULT_LOCATION_VALUE) {
    return { success: false, code: 'PROTECTED_VALUE', message: `「${DEFAULT_LOCATION_VALUE}」はシステム標準の選択肢のため削除できません。` };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(meta.sheetName);
    if (!sheet) {
      return { success: false, code: 'NOT_FOUND', message: `シート「${meta.sheetName}」が見つかりません。` };
    }

    const inUseCount = countBooksByColumnValue_(meta.bookColumnName, cleanName);
    if (inUseCount > 0 && !isForce) {
      return {
        success: false,
        code: 'MASTER_IN_USE',
        inUse: true,
        count: inUseCount,
        message: `「${cleanName}」は現在 ${inUseCount} 件の書籍に設定されています。移行先を指定して削除してください。`
      };
    }

    const lastRow = sheet.getLastRow();
    let targetRow = -1;
    if (lastRow >= 2) {
      const names = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < names.length; i++) {
        if (String(names[i][0] || '').trim() === cleanName) {
          targetRow = i + 2;
          break;
        }
      }
    }

    if (targetRow === -1) {
      return { success: false, code: 'NOT_FOUND', message: `「${cleanName}」が見つかりません。` };
    }

    // 使用中の書籍があれば移行先（所蔵場所のデフォルトは「未設定」、ジャンルは指定値または空欄）へ置換
    let migratedCount = 0;
    if (inUseCount > 0) {
      const replacement = cleanMigrateTo || (type === 'location' ? DEFAULT_LOCATION_VALUE : '');
      migratedCount = replaceBookColumnValue_(meta.bookColumnName, cleanName, replacement);
    }

    sheet.deleteRow(targetRow);

    return {
      success: true,
      items: getMasterList_(meta.sheetName),
      migratedCount: migratedCount,
      message: `「${cleanName}」を削除しました${migratedCount > 0 ? `（書籍 ${migratedCount} 件を更新）` : ''}。`
    };
  } finally {
    lock.releaseLock();
  }
}

// ============================================================
// 複数書誌APIの相互参照・欠損補完
// ============================================================

/**
 * ISBN から複数公開書誌APIを相互参照し、欠損項目を補完して返す。
 * 優先順: openBD -> NDLサーチ -> CiNii Books(任意) -> Google Books -> Open Library
 */
function lookupBookByIsbn_(rawIsbn, fetchAll) {
  const isbn = normalizeIsbn_(rawIsbn || '');
  if (!isbn) {
    return { success: false, code: 'VALIDATION_ERROR', message: 'ISBNコードを指定してください。' };
  }

  const merged = {
    isbn: isbn,
    title: '',
    author: '',
    publisher: '',
    year: ''
  };
  const usedSources = [];
  const fieldSources = {};
  const rawCandidates = {};

  const providers = [
    { name: 'openBD', fn: fetchFromOpenBD_ },
    { name: 'NDL', fn: fetchFromNDL_ },
    { name: 'CiNii', fn: fetchFromCiNii_ },
    { name: 'GoogleBooks', fn: fetchFromGoogleBooks_ },
    { name: 'OpenLibrary', fn: fetchFromOpenLibrary_ }
  ];

  for (let i = 0; i < providers.length; i++) {
    const provider = providers[i];
    // 全項目が埋まったら不要なAPIコールを省略（fetchAll=true時は全ソース照会）
    if (!fetchAll && isBookMetadataComplete_(merged)) {
      break;
    }

    const result = provider.fn(isbn);
    if (!result) continue;

    rawCandidates[provider.name] = result;
    let contributed = false;

    ['title', 'author', 'publisher', 'year'].forEach(field => {
      if (!merged[field] && result[field]) {
        merged[field] = result[field];
        fieldSources[field] = provider.name;
        contributed = true;
      }
    });

    if (contributed && usedSources.indexOf(provider.name) === -1) {
      usedSources.push(provider.name);
    }
  }

  const found = Boolean(merged.title || merged.author || merged.publisher || merged.year);
  return {
    success: true,
    found: found,
    book: merged,
    sources: usedSources,
    fieldSources: fieldSources,
    candidates: fetchAll ? rawCandidates : undefined,
    message: found
      ? `書誌情報を取得しました（参照元: ${usedSources.join(' + ')}）。`
      : '公開書誌データベースから該当する情報が見つかりませんでした。'
  };
}

function isBookMetadataComplete_(book) {
  return Boolean(book.title && book.author && book.publisher && book.year);
}

/** 1. openBD API (日本の新刊・近刊・出版社に強い / 無料・キー不要) */
function fetchFromOpenBD_(isbn) {
  try {
    const url = 'https://api.openbd.jp/v1/get?isbn=' + encodeURIComponent(isbn);
    const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return null;

    const data = JSON.parse(res.getContentText());
    if (!Array.isArray(data) || !data[0] || !data[0].summary) return null;

    const s = data[0].summary;
    return {
      title: String(s.title || '').trim(),
      author: cleanAuthorString_(s.author || ''),
      publisher: String(s.publisher || '').trim(),
      year: extractYear_(s.pubdate || '')
    };
  } catch (err) {
    Logger.log('openBD error: ' + err.message);
    return null;
  }
}

/** 2. 国立国会図書館サーチ OpenSearch API (日本の学術書・絶版書に強い / 無料・キー不要) */
function fetchFromNDL_(isbn) {
  try {
    const url = 'https://ndlsearch.ndl.go.jp/api/opensearch?isbn=' + encodeURIComponent(isbn);
    const options = {
      muteHttpExceptions: true,
      headers: { 'User-Agent': 'LibraryManagementSystem/2.0' }
    };
    let res = UrlFetchApp.fetch(url, options);
    // 一時的な 429 制限時は1回だけ短い待機後に再試行
    if (res.getResponseCode() === 429) {
      Utilities.sleep(600);
      res = UrlFetchApp.fetch(url, options);
    }
    if (res.getResponseCode() !== 200) {
      Logger.log(`NDL HTTP ${res.getResponseCode()} for ${isbn}`);
      return null;
    }

    const doc = XmlService.parse(res.getContentText());
    const root = doc.getRootElement();
    const channel = root.getChild('channel');
    if (!channel) return null;

    const items = channel.getChildren('item');
    if (!items || items.length === 0) return null;

    const item = items[0];
    const dcNs = XmlService.getNamespace('dc', 'http://purl.org/dc/elements/1.1/');
    const dctermsNs = XmlService.getNamespace('dcterms', 'http://purl.org/dc/terms/');

    const title = getXmlText_(item, 'title') || getXmlText_(item, 'title', dcNs);
    const creators = item.getChildren('creator', dcNs).map(el => el.getText().trim()).filter(Boolean);
    const author = creators.length > 0 ? creators.join(', ') : getXmlText_(item, 'author');
    const publisher = getXmlText_(item, 'publisher', dcNs);
    const issued = getXmlText_(item, 'issued', dctermsNs) || getXmlText_(item, 'date', dcNs) || getXmlText_(item, 'pubDate');

    return {
      title: title,
      author: cleanAuthorString_(author),
      publisher: publisher,
      year: extractYear_(issued)
    };
  } catch (err) {
    Logger.log('NDL error: ' + err.message);
    return null;
  }
}

/** 3. CiNii Books OpenSearch API (大学図書館の中国語・洋書学術書に強い / CINII_APP_ID 設定時のみ有効) */
function fetchFromCiNii_(isbn) {
  const appId = PropertiesService.getScriptProperties().getProperty('CINII_APP_ID');
  if (!appId) return null;

  try {
    const url = 'https://ci.nii.ac.jp/books/opensearch/search?isbn=' + encodeURIComponent(isbn)
      + '&format=json&count=1&appid=' + encodeURIComponent(appId);
    const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return null;

    const data = JSON.parse(res.getContentText());
    const graph = data['@graph'];
    if (!Array.isArray(graph) || !graph[0] || !Array.isArray(graph[0].items) || graph[0].items.length === 0) {
      return null;
    }

    const item = graph[0].items[0];
    const publisherRaw = item['dc:publisher'];
    const publisher = Array.isArray(publisherRaw) ? publisherRaw.join(', ') : String(publisherRaw || '').trim();
    const authorRaw = item['dc:creator'];
    const author = Array.isArray(authorRaw) ? authorRaw.join(', ') : String(authorRaw || '').trim();

    return {
      title: String(item.title || '').trim(),
      author: cleanAuthorString_(author),
      publisher: publisher,
      year: extractYear_(item['dc:date'] || item['prism:publicationDate'] || '')
    };
  } catch (err) {
    Logger.log('CiNii error: ' + err.message);
    return null;
  }
}

/** 4. Google Books API (中国語・英語を含む多言語書籍を広くカバー / isbn:付き＋なしフォールバック) */
function fetchFromGoogleBooks_(isbn) {
  try {
    const apiKey = PropertiesService.getScriptProperties().getProperty('GOOGLE_BOOKS_API_KEY');
    const queries = ['isbn:' + isbn, isbn];

    for (let i = 0; i < queries.length; i++) {
      let url = 'https://www.googleapis.com/books/v1/volumes?q=' + encodeURIComponent(queries[i]);
      if (apiKey) {
        url += '&key=' + encodeURIComponent(apiKey);
      }

      const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
      if (res.getResponseCode() !== 200) {
        Logger.log(`GoogleBooks HTTP ${res.getResponseCode()} for query=${queries[i]}`);
        continue;
      }

      const data = JSON.parse(res.getContentText());
      if (data.items && data.items.length > 0 && data.items[0].volumeInfo) {
        const info = data.items[0].volumeInfo;
        return {
          title: String(info.title || '').trim(),
          author: Array.isArray(info.authors) ? info.authors.join(', ') : '',
          publisher: String(info.publisher || '').trim(),
          year: extractYear_(info.publishedDate || '')
        };
      }
    }
    return null;
  } catch (err) {
    Logger.log('GoogleBooks error: ' + err.message);
    return null;
  }
}

/** 5. Open Library API (国際的なオープン書誌データベース / 無料・キー不要) */
function fetchFromOpenLibrary_(isbn) {
  try {
    const url = 'https://openlibrary.org/api/books?bibkeys=ISBN:' + encodeURIComponent(isbn) + '&format=json&jscmd=data';
    const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return null;

    const data = JSON.parse(res.getContentText());
    const info = data['ISBN:' + isbn];
    if (!info) return null;

    const authors = Array.isArray(info.authors) ? info.authors.map(a => a.name).filter(Boolean).join(', ') : '';
    const publishers = Array.isArray(info.publishers) ? info.publishers.map(p => p.name).filter(Boolean).join(', ') : '';

    return {
      title: String(info.title || '').trim(),
      author: cleanAuthorString_(authors),
      publisher: publishers,
      year: extractYear_(info.publish_date || '')
    };
  } catch (err) {
    Logger.log('OpenLibrary error: ' + err.message);
    return null;
  }
}

/**
 * タイトル・著者・出版社など（ISBNなし可）から複数公開書誌APIを横断検索し、
 * 異体字（新旧字体・簡体字⇔繁体字）変換＆段階的あいまい緩和検索により
 * 候補リスト（最大20件・重複統合＆関連度順）を返す。
 */
function searchBooksByQuery_(rawTitle, rawAuthor, rawPublisher) {
  const title = String(rawTitle || '').trim();
  const author = String(rawAuthor || '').trim();
  const publisher = String(rawPublisher || '').trim();

  if (!title && !author && !publisher) {
    return {
      success: false,
      code: 'VALIDATION_ERROR',
      message: '検索するにはタイトル・著者・出版社のいずれかを入力してください。'
    };
  }

  const allCandidates = [];
  const searchedSourcesSet = new Set();
  const searchedQueries = [];

  const titleVariants = buildTextVariants_(title);
  const authorVariants = buildTextVariants_(author);
  const shortTitle = stripSubtitle_(title);
  const shortTitleVariants = shortTitle && shortTitle !== title ? buildTextVariants_(shortTitle) : [];
  const compactAuthor = author.replace(/[\s\u3000]+/g, '');
  const primaryTitle = shortTitle || title;

  const runSearchPass = (qTitle, qAuthor, qPublisher, providers) => {
    const label = [qTitle, qAuthor, qPublisher].filter(Boolean).join(' / ');
    if (label && searchedQueries.indexOf(label) === -1) {
      searchedQueries.push(label);
    }
    providers.forEach(provider => {
      const items = provider.fn(qTitle, qAuthor, qPublisher);
      if (Array.isArray(items) && items.length > 0) {
        searchedSourcesSet.add(provider.name);
        items.forEach(item => {
          if (item && item.title) {
            allCandidates.push(Object.assign({}, item, { source: provider.name }));
          }
        });
      }
    });
  };

  const allProviders = [
    { name: 'CiNii', fn: searchCiNiiByQuery_ },
    { name: 'NDL', fn: searchNDLByQuery_ },
    { name: 'GoogleBooks', fn: searchGoogleBooksByQuery_ },
    { name: 'OpenLibrary', fn: searchOpenLibraryByQuery_ }
  ];
  const primaryProviders = [
    { name: 'CiNii', fn: searchCiNiiByQuery_ },
    { name: 'NDL', fn: searchNDLByQuery_ },
    { name: 'GoogleBooks', fn: searchGoogleBooksByQuery_ }
  ];

  // Pass 1: 括弧・出版年(例: "(1972年)")を除いた中核タイトルで優先検索（ブクログ由来タイトル対策）
  if (shortTitle && shortTitle !== title && shortTitle.length >= 2) {
    runSearchPass(shortTitle, compactAuthor || author, '', allProviders);
    if (author) {
      // 著者の表記ゆれ（旧字体・スペース・編著等）で弾かれないよう、中核タイトル単独でも必ず検索
      runSearchPass(shortTitle, '', '', primaryProviders);
    }
  } else {
    runSearchPass(title, compactAuthor || author, publisher, allProviders);
  }

  // Pass 2: 異体字（繁体/旧字体・日本新字体・簡体字）変換バリエーションで検索
  const altTitles = mergeUniqueLists_(
    shortTitleVariants.slice(1, 3),
    titleVariants.slice(1, 3)
  ).slice(0, 2);
  const altAuthor = authorVariants.length > 1 ? authorVariants[1] : '';

  altTitles.forEach(altTitle => {
    runSearchPass(altTitle, '', '', primaryProviders);
  });
  if (altAuthor && altAuthor !== author && primaryTitle) {
    runSearchPass(primaryTitle, altAuthor.replace(/[\s\u3000]+/g, ''), '', primaryProviders);
  }

  // Pass 3: 著者・出版社条件を外した緩和検索（タイトル一致候補がまだ見つかっていない場合も実行）
  let merged = mergeBookCandidates_(allCandidates, primaryTitle, author, publisher);
  const hasStrongTitleHit = merged.some(c => {
    const nt = normalizeForMatch_(primaryTitle);
    const ct = normalizeForMatch_(c.title);
    return nt && ct && (ct === nt || ct.indexOf(nt) !== -1 || nt.indexOf(ct) !== -1);
  });

  if ((!hasStrongTitleHit || merged.length < 5) && title) {
    if (author || publisher) {
      runSearchPass(title, '', '', primaryProviders);
    }
    if (shortTitle && shortTitle !== title && shortTitle.length >= 2) {
      runSearchPass(shortTitle, '', '', primaryProviders);
    }
    merged = mergeBookCandidates_(allCandidates, primaryTitle, author, publisher);
  }

  // Pass 4: それでも強い一致がない or 3件未満なら CiNii / Google Books で自由語(フリーワード)検索
  if (!hasStrongTitleHit || merged.length < 3) {
    const freeWordTargets = mergeUniqueLists_(
      [primaryTitle],
      altTitles.slice(0, 1)
    ).filter(Boolean);
    freeWordTargets.forEach(kw => {
      const ciniiFree = searchCiNiiFreeKeyword_(kw);
      if (ciniiFree.length > 0) {
        searchedSourcesSet.add('CiNii');
        ciniiFree.forEach(item => allCandidates.push(Object.assign({}, item, { source: 'CiNii' })));
      }
      const gbFree = searchGoogleBooksFreeKeyword_(kw);
      if (gbFree.length > 0) {
        searchedSourcesSet.add('GoogleBooks');
        gbFree.forEach(item => allCandidates.push(Object.assign({}, item, { source: 'GoogleBooks' })));
      }
    });
    merged = mergeBookCandidates_(allCandidates, primaryTitle, author, publisher);
  }

  const finalCandidates = merged.slice(0, 20);
  const searchedSources = Array.from(searchedSourcesSet);

  return {
    success: true,
    found: finalCandidates.length > 0,
    candidates: finalCandidates,
    sources: searchedSources,
    searchedVariants: mergeUniqueLists_(shortTitleVariants, titleVariants),
    message: finalCandidates.length > 0
      ? `${finalCandidates.length}件の候補が見つかりました（参照元: ${searchedSources.join(' + ')}）。`
      : '条件に一致する書誌候補が見つかりませんでした。検索語を短くするか、外部サイトで確認してください。'
  };
}

/**
 * 外部書籍ページの URL（豆瓣読書 / CiNii Books 等）から書誌情報を直接取得・解析する。
 * サイト側のアクセス制限(403/418等)でブロックされた場合は理由を返し、テキスト貼り付け解析へ案内する。
 */
function importBookFromUrl_(rawUrl) {
  const url = String(rawUrl || '').trim();
  if (!/^https?:\/\/\S+$/i.test(url)) {
    return { success: false, code: 'VALIDATION_ERROR', message: '有効な URL（http:// または https://）を入力してください。' };
  }

  // 1. CiNii Books 書籍ページ (https://ci.nii.ac.jp/ncid/XXXX) -> 公式 JSON から確実に取得
  const ciniiMatch = /ci\.nii\.ac\.jp\/ncid\/([A-Za-z0-9]+)/i.exec(url);
  if (ciniiMatch) {
    const ncid = ciniiMatch[1];
    try {
      const jsonUrl = `https://ci.nii.ac.jp/ncid/${encodeURIComponent(ncid)}.json`;
      const res = UrlFetchApp.fetch(jsonUrl, { muteHttpExceptions: true });
      if (res.getResponseCode() === 200) {
        const data = JSON.parse(res.getContentText());
        const graph = Array.isArray(data['@graph']) ? data['@graph'][0] : data;
        if (graph) {
          const titleVal = extractJsonLdText_(graph['dc:title'] || graph.title);
          const authorVal = extractJsonLdText_(graph['dc:creator']);
          const pubVal = extractJsonLdText_(graph['dc:publisher']);
          const dateVal = extractJsonLdText_(graph['dc:date'] || graph['prism:publicationDate']);
          const isbnVal = extractIsbnFromCiNiiItem_(graph);
          return {
            success: true,
            found: true,
            source: 'CiNii URL',
            book: {
              isbn: isbnVal,
              title: titleVal,
              author: cleanAuthorString_(authorVal),
              publisher: pubVal,
              year: extractYear_(dateVal)
            },
            message: 'CiNii Books の URL から書誌情報を取得しました。'
          };
        }
      }
    } catch (err) {
      Logger.log('CiNii URL fetch error: ' + err.message);
    }
  }

  // 2. 豆瓣読書 書籍ページ (https://book.douban.com/subject/XXXX/)
  if (/douban\.com\/subject\/\d+/i.test(url)) {
    try {
      const res = UrlFetchApp.fetch(url, {
        muteHttpExceptions: true,
        followRedirects: true,
        headers: {
          'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
          'Accept-Language': 'zh-CN,zh;q=0.9,ja;q=0.8'
        }
      });
      const code = res.getResponseCode();
      if (code !== 200) {
        return {
          success: false,
          blocked: true,
          code: 'REMOTE_BLOCKED',
          message: `豆瓣サーバーのアクセス制限（HTTP ${code}）により URL からの自動取得ができませんでした。豆瓣ページ上の「タイトル〜ISBN」をコピーして同じ欄に貼り付けると一瞬で自動取り込みできます。`
        };
      }

      const html = res.getContentText('UTF-8');
      const parsed = parseDoubanHtml_(html);
      if (parsed && (parsed.title || parsed.author || parsed.publisher || parsed.isbn)) {
        return {
          success: true,
          found: true,
          source: '豆瓣読書 URL',
          book: parsed,
          message: '豆瓣読書の URL から書誌情報を取得しました。'
        };
      }
      return {
        success: false,
        blocked: true,
        code: 'PARSE_EMPTY',
        message: '豆瓣ページから書誌情報を読み取れませんでした（ログイン要求・制限ページの可能性があります）。ページ上の書誌テキストをコピーして同じ欄に貼り付けてください。'
      };
    } catch (err) {
      Logger.log('Douban URL fetch error: ' + err.message);
      return {
        success: false,
        blocked: true,
        code: 'FETCH_ERROR',
        message: '豆瓣 URL への接続に失敗しました。ページ上の書誌テキストをコピーして同じ欄に貼り付けてください。'
      };
    }
  }

  return {
    success: false,
    code: 'UNSUPPORTED_URL',
    message: '現在 URL 直接取得に対応しているのは「豆瓣読書 (book.douban.com/subject/...)」と「CiNii Books (ci.nii.ac.jp/ncid/...)」です。他のサイトはページ上の書誌テキストをコピーして貼り付けてください。'
  };
}

function extractJsonLdText_(val) {
  if (!val) return '';
  if (typeof val === 'string') return val.trim();
  if (Array.isArray(val)) {
    return val.map(v => extractJsonLdText_(v)).filter(Boolean).join(', ');
  }
  if (typeof val === 'object') {
    return String(val['@value'] || val.name || '').trim();
  }
  return String(val).trim();
}

function parseDoubanHtml_(html) {
  const book = { isbn: '', title: '', author: '', publisher: '', year: '' };

  // JSON-LD から優先抽出
  const ldMatch = /<script[^>]*type=["']application\/ld\+json["'][^>]*>([\s\S]*?)<\/script>/i.exec(html);
  if (ldMatch && ldMatch[1]) {
    try {
      const ld = JSON.parse(ldMatch[1].trim());
      if (ld.name) book.title = String(ld.name).trim();
      if (ld.isbn) book.isbn = normalizeIsbn_(ld.isbn);
      if (Array.isArray(ld.author)) {
        book.author = ld.author.map(a => (a && a.name) ? String(a.name).trim() : '').filter(Boolean).join(', ');
      } else if (ld.author && ld.author.name) {
        book.author = String(ld.author.name).trim();
      }
    } catch (_) {
      // ignore JSON-LD parse error
    }
  }

  // HTML の v:itemreviewed タイトル
  if (!book.title) {
    const titleMatch = /<span[^>]*property=["']v:itemreviewed["'][^>]*>([\s\S]*?)<\/span>/i.exec(html);
    if (titleMatch) book.title = stripHtmlTags_(titleMatch[1]);
  }

  // #info ブロックをプレーンテキスト化して各ラベルを抽出
  const infoMatch = /<div[^>]*id=["']info["'][^>]*>([\s\S]*?)<\/div>/i.exec(html);
  if (infoMatch) {
    const plain = infoMatch[1]
      .replace(/<br\s*\/?>/gi, '\n')
      .replace(/<\/p>/gi, '\n')
      .replace(/<[^>]+>/g, ' ')
      .replace(/&nbsp;/gi, ' ')
      .replace(/&amp;/gi, '&')
      .replace(/[ \t]+/g, ' ');

    const getField = (label) => {
      const re = new RegExp(label + '\\s*[:：]\\s*([^\\n]+)', 'i');
      const m = re.exec(plain);
      return m ? m[1].trim() : '';
    };

    if (!book.author) book.author = getField('作者').replace(/\s*\/\s*/g, ', ').trim();
    if (!book.publisher) book.publisher = getField('出版社') || getField('出品方');
    if (!book.year) book.year = extractYear_(getField('出版年'));
    if (!book.isbn) book.isbn = normalizeIsbn_(getField('ISBN'));
  }

  return book;
}

function stripHtmlTags_(str) {
  return String(str || '').replace(/<[^>]+>/g, '').replace(/\s+/g, ' ').trim();
}

/** CiNii Books 自由語(q)あいまい検索 */
function searchCiNiiFreeKeyword_(keyword) {
  const appId = PropertiesService.getScriptProperties().getProperty('CINII_APP_ID');
  if (!appId || !keyword) return [];

  try {
    const url = 'https://ci.nii.ac.jp/books/opensearch/search?format=json&count=8&appid='
      + encodeURIComponent(appId) + '&q=' + encodeURIComponent(keyword);
    const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return [];

    const data = JSON.parse(res.getContentText());
    const graph = data['@graph'];
    if (!Array.isArray(graph) || !graph[0] || !Array.isArray(graph[0].items)) return [];

    return graph[0].items.map(item => {
      const publisherRaw = item['dc:publisher'];
      const pubStr = Array.isArray(publisherRaw) ? publisherRaw.join(', ') : String(publisherRaw || '').trim();
      const authorRaw = item['dc:creator'];
      const authStr = Array.isArray(authorRaw) ? authorRaw.join(', ') : String(authorRaw || '').trim();
      return {
        isbn: extractIsbnFromCiNiiItem_(item),
        title: String(item.title || '').trim(),
        author: cleanAuthorString_(authStr),
        publisher: pubStr,
        year: extractYear_(item['dc:date'] || item['prism:publicationDate'] || '')
      };
    });
  } catch (err) {
    Logger.log('CiNii free search error: ' + err.message);
    return [];
  }
}

/** Google Books 自由語(q)あいまい検索 */
function searchGoogleBooksFreeKeyword_(keyword) {
  if (!keyword) return [];
  try {
    const apiKey = PropertiesService.getScriptProperties().getProperty('GOOGLE_BOOKS_API_KEY');
    let url = 'https://www.googleapis.com/books/v1/volumes?maxResults=8&q=' + encodeURIComponent(keyword);
    if (apiKey) url += '&key=' + encodeURIComponent(apiKey);

    const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return [];

    const data = JSON.parse(res.getContentText());
    if (!Array.isArray(data.items)) return [];

    return data.items
      .filter(item => item && item.volumeInfo)
      .map(item => {
        const info = item.volumeInfo;
        let isbn = '';
        if (Array.isArray(info.industryIdentifiers)) {
          const isbn13 = info.industryIdentifiers.find(id => id.type === 'ISBN_13');
          const isbn10 = info.industryIdentifiers.find(id => id.type === 'ISBN_10');
          isbn = normalizeIsbn_((isbn13 && isbn13.identifier) || (isbn10 && isbn10.identifier) || '');
        }
        return {
          isbn: isbn,
          title: String(info.title || '').trim(),
          author: Array.isArray(info.authors) ? info.authors.join(', ') : '',
          publisher: String(info.publisher || '').trim(),
          year: extractYear_(info.publishedDate || '')
        };
      });
  } catch (err) {
    Logger.log('GoogleBooks free search error: ' + err.message);
    return [];
  }
}

/** CiNii Books タイトル・著者・出版社検索（日本語・中国語・洋書の学術書に強い） */
function searchCiNiiByQuery_(title, author, publisher) {
  const appId = PropertiesService.getScriptProperties().getProperty('CINII_APP_ID');
  if (!appId) return [];

  try {
    const queryParts = ['format=json', 'count=5', 'appid=' + encodeURIComponent(appId)];
    if (title) queryParts.push('title=' + encodeURIComponent(title));
    if (author) queryParts.push('author=' + encodeURIComponent(author));
    if (publisher) queryParts.push('publisher=' + encodeURIComponent(publisher));

    const url = 'https://ci.nii.ac.jp/books/opensearch/search?' + queryParts.join('&');
    const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return [];

    const data = JSON.parse(res.getContentText());
    const graph = data['@graph'];
    if (!Array.isArray(graph) || !graph[0] || !Array.isArray(graph[0].items)) return [];

    return graph[0].items.map(item => {
      const publisherRaw = item['dc:publisher'];
      const pubStr = Array.isArray(publisherRaw) ? publisherRaw.join(', ') : String(publisherRaw || '').trim();
      const authorRaw = item['dc:creator'];
      const authStr = Array.isArray(authorRaw) ? authorRaw.join(', ') : String(authorRaw || '').trim();
      const isbn = extractIsbnFromCiNiiItem_(item);

      return {
        isbn: isbn,
        title: String(item.title || '').trim(),
        author: cleanAuthorString_(authStr),
        publisher: pubStr,
        year: extractYear_(item['dc:date'] || item['prism:publicationDate'] || '')
      };
    });
  } catch (err) {
    Logger.log('CiNii query search error: ' + err.message);
    return [];
  }
}

function extractIsbnFromCiNiiItem_(item) {
  const candidates = [];
  const hasPart = item['dcterms:hasPart'];
  if (Array.isArray(hasPart)) {
    hasPart.forEach(part => {
      const id = part && (part['@id'] || part);
      if (id) candidates.push(String(id));
    });
  }
  const dcId = item['dc:identifier'];
  if (Array.isArray(dcId)) {
    dcId.forEach(v => candidates.push(String(v)));
  } else if (dcId) {
    candidates.push(String(dcId));
  }

  for (let i = 0; i < candidates.length; i++) {
    const match = /urn:isbn:([0-9Xx-]+)/i.exec(candidates[i]);
    if (match) return normalizeIsbn_(match[1]);
  }
  return '';
}

/** 国立国会図書館サーチ (NDL) タイトル・著者・出版社検索 */
function searchNDLByQuery_(title, author, publisher) {
  try {
    const queryParts = ['cnt=5'];
    if (title) queryParts.push('title=' + encodeURIComponent(title));
    if (author) queryParts.push('creator=' + encodeURIComponent(author));
    if (publisher) queryParts.push('publisher=' + encodeURIComponent(publisher));

    const url = 'https://ndlsearch.ndl.go.jp/api/opensearch?' + queryParts.join('&');
    const options = {
      muteHttpExceptions: true,
      headers: { 'User-Agent': 'LibraryManagementSystem/2.0' }
    };
    let res = UrlFetchApp.fetch(url, options);
    if (res.getResponseCode() === 429) {
      // OpenSearch が 429 制限時は SRU API へ自動フォールバック
      return searchNDLViaSru_(title, author, publisher);
    }
    if (res.getResponseCode() !== 200) return [];

    const doc = XmlService.parse(res.getContentText());
    const channel = doc.getRootElement().getChild('channel');
    if (!channel) return [];

    const items = channel.getChildren('item');
    if (!items || items.length === 0) return [];

    const dcNs = XmlService.getNamespace('dc', 'http://purl.org/dc/elements/1.1/');
    const dctermsNs = XmlService.getNamespace('dcterms', 'http://purl.org/dc/terms/');
    const xsiNs = XmlService.getNamespace('xsi', 'http://www.w3.org/2001/XMLSchema-instance');

    return items.map(item => {
      const t = getXmlText_(item, 'title') || getXmlText_(item, 'title', dcNs);
      const creators = item.getChildren('creator', dcNs).map(el => el.getText().trim()).filter(Boolean);
      const auth = creators.length > 0 ? creators.join(', ') : getXmlText_(item, 'author');
      const pub = getXmlText_(item, 'publisher', dcNs);
      const issued = getXmlText_(item, 'issued', dctermsNs) || getXmlText_(item, 'date', dcNs) || getXmlText_(item, 'pubDate');

      let isbn = '';
      const identifiers = item.getChildren('identifier', dcNs);
      for (let i = 0; i < identifiers.length; i++) {
        const typeAttr = identifiers[i].getAttribute('type', xsiNs);
        if (typeAttr && /ISBN/i.test(typeAttr.getValue())) {
          const norm = normalizeIsbn_(identifiers[i].getText());
          if (/^(97[89]\d{10}|\d{9}[\dX])$/.test(norm)) {
            isbn = norm;
            if (norm.length === 13) break;
          }
        }
      }

      return {
        isbn: isbn,
        title: t,
        author: cleanAuthorString_(auth),
        publisher: pub,
        year: extractYear_(issued)
      };
    });
  } catch (err) {
    Logger.log('NDL query search error: ' + err.message);
    return [];
  }
}

/** NDL SRU API フォールバック（OpenSearch が 429 制限時にも安定取得） */
function searchNDLViaSru_(title, author, publisher) {
  try {
    const clauses = [];
    if (title) clauses.push(`title="${String(title).replace(/"/g, '')}"`);
    if (author) clauses.push(`creator="${String(author).replace(/"/g, '')}"`);
    if (publisher) clauses.push(`publisher="${String(publisher).replace(/"/g, '')}"`);
    if (clauses.length === 0) return [];

    const url = 'https://ndlsearch.ndl.go.jp/api/sru?operation=searchRetrieve&version=1.2&maximumRecords=5&recordSchema=dc&recordPacking=xml&query='
      + encodeURIComponent(clauses.join(' AND '));
    const res = UrlFetchApp.fetch(url, {
      muteHttpExceptions: true,
      headers: { 'User-Agent': 'LibraryManagementSystem/2.0' }
    });
    if (res.getResponseCode() !== 200) return [];

    const doc = XmlService.parse(res.getContentText());
    const root = doc.getRootElement();
    const srwNs = root.getNamespace();
    const recordsEl = root.getChild('records', srwNs);
    if (!recordsEl) return [];

    const dcNs = XmlService.getNamespace('dc', 'http://purl.org/dc/elements/1.1/');
    const xsiNs = XmlService.getNamespace('xsi', 'http://www.w3.org/2001/XMLSchema-instance');
    const results = [];

    recordsEl.getChildren('record', srwNs).forEach(rec => {
      const dataEl = rec.getChild('recordData', srwNs);
      if (!dataEl) return;
      const children = dataEl.getChildren();
      if (!children || children.length === 0) return;
      const dcRoot = children[0];

      const t = getXmlText_(dcRoot, 'title', dcNs);
      if (!t) return;
      const creators = dcRoot.getChildren('creator', dcNs).map(el => el.getText().trim()).filter(Boolean);
      const pub = getXmlText_(dcRoot, 'publisher', dcNs);
      const dateStr = getXmlText_(dcRoot, 'date', dcNs);

      let isbn = '';
      dcRoot.getChildren('identifier', dcNs).forEach(el => {
        const typeAttr = el.getAttribute('type', xsiNs);
        if (typeAttr && /ISBN/i.test(typeAttr.getValue())) {
          const norm = normalizeIsbn_(el.getText());
          if (/^(97[89]\d{10}|\d{9}[\dX])$/.test(norm) && (!isbn || norm.length === 13)) {
            isbn = norm;
          }
        }
      });

      results.push({
        isbn: isbn,
        title: t,
        author: cleanAuthorString_(creators.join(', ')),
        publisher: pub,
        year: extractYear_(dateStr)
      });
    });

    return results;
  } catch (err) {
    Logger.log('NDL SRU fallback error: ' + err.message);
    return [];
  }
}

/** Google Books タイトル・著者・出版社検索（中国語・英語・日本語対応） */
function searchGoogleBooksByQuery_(title, author, publisher) {
  try {
    const apiKey = PropertiesService.getScriptProperties().getProperty('GOOGLE_BOOKS_API_KEY');
    const structuredParts = [];
    if (title) structuredParts.push('intitle:' + title);
    if (author) structuredParts.push('inauthor:' + author);
    if (publisher) structuredParts.push('inpublisher:' + publisher);

    const queries = [structuredParts.join(' ')];
    const plainQuery = [title, author, publisher].filter(Boolean).join(' ');
    if (plainQuery && plainQuery !== queries[0]) {
      queries.push(plainQuery);
    }

    for (let qIdx = 0; qIdx < queries.length; qIdx++) {
      let url = 'https://www.googleapis.com/books/v1/volumes?maxResults=5&q=' + encodeURIComponent(queries[qIdx]);
      if (apiKey) {
        url += '&key=' + encodeURIComponent(apiKey);
      }

      const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
      if (res.getResponseCode() !== 200) continue;

      const data = JSON.parse(res.getContentText());
      if (!data.items || data.items.length === 0) continue;

      return data.items
        .filter(item => item && item.volumeInfo)
        .map(item => {
          const info = item.volumeInfo;
          let isbn = '';
          if (Array.isArray(info.industryIdentifiers)) {
            const isbn13 = info.industryIdentifiers.find(id => id.type === 'ISBN_13');
            const isbn10 = info.industryIdentifiers.find(id => id.type === 'ISBN_10');
            isbn = normalizeIsbn_((isbn13 && isbn13.identifier) || (isbn10 && isbn10.identifier) || '');
          }
          return {
            isbn: isbn,
            title: String(info.title || '').trim(),
            author: Array.isArray(info.authors) ? info.authors.join(', ') : '',
            publisher: String(info.publisher || '').trim(),
            year: extractYear_(info.publishedDate || '')
          };
        });
    }
    return [];
  } catch (err) {
    Logger.log('GoogleBooks query search error: ' + err.message);
    return [];
  }
}

/** Open Library タイトル・著者検索（国際書籍補完） */
function searchOpenLibraryByQuery_(title, author, publisher) {
  try {
    const queryParts = ['limit=5'];
    if (title) queryParts.push('title=' + encodeURIComponent(title));
    if (author) queryParts.push('author=' + encodeURIComponent(author));
    if (!title && !author && publisher) queryParts.push('q=' + encodeURIComponent(publisher));

    const url = 'https://openlibrary.org/search.json?' + queryParts.join('&');
    const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return [];

    const data = JSON.parse(res.getContentText());
    if (!Array.isArray(data.docs) || data.docs.length === 0) return [];

    return data.docs.map(doc => {
      let isbn = '';
      if (Array.isArray(doc.isbn) && doc.isbn.length > 0) {
        const isbn13 = doc.isbn.find(c => /^\d{13}$/.test(normalizeIsbn_(c)));
        isbn = normalizeIsbn_(isbn13 || doc.isbn[0]);
      }
      return {
        isbn: isbn,
        title: String(doc.title || '').trim(),
        author: Array.isArray(doc.author_name) ? doc.author_name.slice(0, 3).join(', ') : '',
        publisher: Array.isArray(doc.publisher) ? String(doc.publisher[0] || '').trim() : '',
        year: extractYear_(doc.first_publish_year || '')
      };
    });
  } catch (err) {
    Logger.log('OpenLibrary query search error: ' + err.message);
    return [];
  }
}

/**
 * 複数ソースの検索候補を重複統合し、入力クエリとの一致度でスコア順に並べる
 */
function mergeBookCandidates_(candidates, queryTitle, queryAuthor, queryPublisher) {
  const byKey = {};
  const list = [];

  candidates.forEach(item => {
    const normIsbn = normalizeIsbn_(item.isbn || '');
    const normTitle = normalizeForMatch_(item.title);
    const normPub = normalizeForMatch_(item.publisher);
    const key = normIsbn ? ('isbn:' + normIsbn) : ('tp:' + normTitle + '|' + normPub);

    if (!byKey[key]) {
      const entry = {
        isbn: normIsbn,
        title: item.title || '',
        author: item.author || '',
        publisher: item.publisher || '',
        year: item.year || '',
        sources: item.source ? [item.source] : []
      };
      byKey[key] = entry;
      list.push(entry);
    } else {
      const target = byKey[key];
      if (!target.isbn && normIsbn) target.isbn = normIsbn;
      if (!target.title && item.title) target.title = item.title;
      if (!target.author && item.author) target.author = item.author;
      if (!target.publisher && item.publisher) target.publisher = item.publisher;
      if (!target.year && item.year) target.year = item.year;
      if (item.source && target.sources.indexOf(item.source) === -1) {
        target.sources.push(item.source);
      }
    }
  });

  const qTitle = normalizeForMatch_(queryTitle);
  const qAuthor = normalizeForMatch_(queryAuthor);
  const qPub = normalizeForMatch_(queryPublisher);

  list.forEach(c => {
    let score = 0;
    const cTitle = normalizeForMatch_(c.title);
    const cAuthor = normalizeForMatch_(c.author);
    const cPub = normalizeForMatch_(c.publisher);

    if (qTitle && cTitle) {
      if (cTitle === qTitle) {
        score += 60;
      } else if (cTitle.indexOf(qTitle) !== -1 || qTitle.indexOf(cTitle) !== -1) {
        score += 40;
      } else {
        // N-gram あいまい類似度（異体字・新旧字体・簡体字/繁体字吸収済み）
        score += Math.round(calcBigramSimilarity_(qTitle, cTitle) * 38);
      }
    }
    if (qAuthor && cAuthor) {
      const authorToken = qAuthor.split(/[\s,、・]+/)[0];
      if (cAuthor === qAuthor || cAuthor.indexOf(qAuthor) !== -1 || qAuthor.indexOf(cAuthor) !== -1) {
        score += 32;
      } else if (authorToken && authorToken.length >= 2 && cAuthor.indexOf(authorToken) !== -1) {
        score += 20;
      } else {
        score += Math.round(calcBigramSimilarity_(qAuthor, cAuthor) * 18);
      }
    }
    if (qPub && cPub && (cPub.indexOf(qPub) !== -1 || qPub.indexOf(cPub) !== -1)) {
      score += 15;
    }
    // 情報充実度・複数ソース一致のボーナス
    if (c.isbn) score += 6;
    if (c.publisher) score += 4;
    if (c.year) score += 2;
    score += c.sources.length * 4;
    c._score = score;
  });

  list.sort((a, b) => b._score - a._score);
  return list.map(c => ({
    isbn: c.isbn,
    title: c.title,
    author: c.author,
    publisher: c.publisher,
    year: c.year,
    sources: c.sources
  }));
}

// ============================================================
// 異体字（簡体字 ⇔ 繁体字 ⇔ 日本新旧字体）正規化 & あいまい一致
// 形式: [繁体/旧字体, 日本新字体, 簡体字]（2文字の場合は [繁体/日本, 簡体] または [旧, 新]）
// ============================================================

const KANJI_VARIANT_GROUPS_ = [
  // 書誌・出版・学術・歴史頻出
  '紀纪', '記记', '書书', '學学', '國国', '歷歴历', '經経经', '濟済济', '辭辞', '論论',
  '傳伝传', '匯汇', '彙汇', '廣広广', '東东', '漢汉', '華华', '發発发', '會会', '黨党',
  '戰戦战', '圖図图', '館馆', '錄録录', '編编', '輯辑', '譯訳译', '選选', '叢丛', '雜雑杂',
  '誌志', '報报', '閱閲阅', '讀読读', '寫写', '畫画', '繪絵绘', '詞词', '詩诗', '語语',
  '說説说', '話话', '問问', '講讲', '評评', '註注', '箋笺', '補补', '續続续', '訂订',
  '縮缩', '簡简', '總総总', '別别', '終终', '後后', '與与', '為為为', '無无', '從従从',
  '對対对', '於于', '開开', '閉闭', '進进', '來来', '見见', '聞闻', '還还', '歸帰归',
  '愛爱', '惡悪恶', '樂楽乐', '憂忧', '夢梦', '憶忆', '懷懐怀', '覺覚觉', '認认', '識识',
  '習习', '養养', '護护', '醫医', '療疗', '藥药', '傷伤', '運运', '氣気气', '勢势',
  '態态', '樣様样', '狀状', '況况', '徵征', '驗験验', '證証证', '據据', '實実实', '偽伪',
  '虛虚', '滿満满', '豐豊丰', '貧贫', '窮穷', '貴贵', '賤贱', '榮栄荣', '勝胜', '敗败',
  '興兴', '強强', '優优', '壞坏', '醜丑', '麗丽', '壯壮', '偉伟', '異异', '專専专',
  '獨独', '單単单', '雙双', '兩両两', '幾几', '衆众', '齊斉齐', '亂乱', '純纯', '淨浄净',
  '濁浊', '輝辉', '燦灿', '爛烂', '熱热', '涼凉', '凍冻', '霧雾', '雲云', '風风',
  '電电', '煙烟', '塵尘', '陽阳', '陰阴', '歲歳岁', '時时', '間间', '鐘钟', '鍾钟',
  // 政治・社会・制度・経済・地理
  '紳绅', '農农', '將将', '帥帅', '俠侠', '盜盗', '賊贼', '幫帮', '團团', '聯联',
  '統统', '順顺', '驅駆驱', '遷迁', '隱隠隐', '顯顕显', '現现', '漲涨', '減减', '計计',
  '測测', '稱称', '審审', '檢検检', '試试', '舉挙举', '薦荐', '賞赏', '罰罚', '獎奨奖',
  '懲惩', '貶贬', '贊賛赞', '罵骂', '責责', '訴诉', '訟讼', '獄狱', '殺杀', '斬斩',
  '誅诛', '滅灭', '毀毁', '燒焼烧', '搶抢', '奪夺', '佔占', '備备', '禦御', '鬥闘斗',
  '負负', '潰溃', '權権权', '稅税', '賦赋', '幣币', '價価价', '貿贸', '輸输', '賣売卖',
  '買买', '廠厂', '礦鉱矿', '鐵鉄铁', '鋼钢', '車车', '飛飞', '機机', '網网', '絡络',
  '訊讯', '體体', '結结', '構构', '組组', '織织', '階阶', '級级', '層层', '類类',
  '種种', '屬属', '號号', '譜谱', '親亲', '喪丧', '禮礼', '釋釈释', '廟庙', '觀観观',
  '樓楼', '閣阁', '齋斎斋', '園园', '橋桥', '門门', '縣県县', '鄉郷乡', '鎮镇', '廳庁厅',
  '衛卫', '軍军', '師师', '隊队', '長长', '員员', '義义', '調调', '數数', '資资',
  '檔档', '獻献', '遺遗', '產产', '舊旧', '當当', '亞亜亚', '歐欧', '陸陆', '島岛',
  '峽峡', '嶺岭', '澤沢泽', '灘滩', '灣湾', '動动', '變変变', '爭争', '條条', '約约',
  '協协', '議议', '憲宪', '歲岁', '節节', '慶庆', '戲戯戏', '劇剧', '視视', '聽聴听',
  '聲声', '響响', '顏颜', '紅红', '藍蓝', '綠緑绿', '黃黄', '黑黒', '銀银', '銅铜',
  '錫锡', '鉛铅', '寶宝', '磚砖', '紙纸', '筆笔', '硯砚', '點点', '斷断', '關関关',
  '區区', '臺台', '陝陕', '魯鲁', '閩闽', '遼辽', '寧宁', '蘇苏', '滬沪', '晉晋',
  '邊辺边', '萬万', '鐵鉄铁', '處処处', '據据', '參参', '與与', '條条', '傳传',
  // 頻出人名・姓氏
  '龔龚', '陳陈', '張张', '劉刘', '趙赵', '孫孙', '楊杨', '馬马', '羅罗', '鄭郑',
  '謝谢', '鄧邓', '葉叶', '蔣蒋', '嚴厳严', '顧顾', '賴赖', '錢钱', '湯汤', '馮冯',
  '許许', '韓韩', '蕭萧', '盧卢', '韋韦', '閻阎', '鄒邹', '譚谭', '鍾钟', '龐庞',
  '齊齐', '喬乔', '藍蓝', '華华', '費费', '賀贺', '龔龚', '顧顾', '顏颜', '饒饶',
  // 日本新旧字体で頻出
  '學学', '國国', '會会', '鐵鉄', '舊旧', '點点', '戰戦', '體体', '實実', '權権',
  '價価', '檢検', '驗験', '聲声', '寶宝', '變変', '關関', '邊辺', '讀読', '賣売',
  '廣広', '應応', '當当', '黨党', '獨独', '區区', '圖図', '團団', '圍囲', '圓円',
  '壓圧', '增増', '壞壊', '壘塁', '壯壮', '壽寿', '學学', '對対', '專専', '屆届',
  '屬属', '嶽岳', '峽峡', '巖岩', '巢巣', '帶帯', '歸帰', '廣広', '廳庁', '廢廃',
  '彌弥', '彈弾', '徑径', '從従', '德徳', '徵徴', '應応', '懷懐', '戰戦', '戲戯',
  '拂払', '拔抜', '拜拝', '據据', '擴拡', '攝摂', '數数', '斷断', '晝昼', '曉暁',
  '曆暦', '會会', '條条', '來来', '榮栄', '樂楽', '樣様', '權権', '歐欧', '殘残',
  '氣気', '澤沢', '淺浅', '滿満', '濟済', '濱浜', '瀧滝', '灣湾', '燒焼', '營営',
  '爭争', '爲為', '獨独', '獸獣', '獻献', '畫画', '當当', '疊畳', '發発', '盡尽',
  '眞真', '碎砕', '禮礼', '社社', '禪禅', '稱称', '稻稲', '穗穂', '穩穏', '粹粋',
  '絲糸', '經経', '繪絵', '繼継', '續続', '總総', '綠緑', '緒緒', '縣県', '縱縦',
  '纖繊', '罐缶', '聽聴', '肅粛', '腦脳', '臟臓', '臺台', '與与', '舉挙', '舊旧',
  '舍舎', '舖舗', '萬万', '藏蔵', '藝芸', '藥薬', '處処', '號号', '蟲虫', '螢蛍',
  '蠻蛮', '衛衛', '裝装', '覺覚', '覽覧', '觀観', '觸触', '譯訳', '證証', '讀読',
  '變変', '讓譲', '豐豊', '豫予', '貳弐', '賣売', '贊賛', '賴頼', '轉転', '輕軽',
  '辭辞', '辨弁', '瓣弁', '辯弁', '邊辺', '遲遅', '遙遥', '遞逓', '釀醸', '釋釈',
  '野野', '鐵鉄', '鑛鉱', '鑄鋳', '鑑鑑', '鎭鎮', '錢銭', '錄録', '關関', '險険',
  '隱隠', '雜雑', '雙双', '雛雛', '離離', '難難', '靈霊', '靜静', '響響', '顯顕',
  '類類', '飜翻', '餘余', '館館', '驛駅', '驅駆', '驗験', '騷騒', '體体', '髓髄',
  '髮髪', '鬪闘', '點点', '黨党', '齊斉', '齋斎', '齒歯', '齡齢', '龍竜', '龜亀'
];

let KANJI_MAPS_CACHE_ = null;

function getKanjiMaps_() {
  if (KANJI_MAPS_CACHE_) return KANJI_MAPS_CACHE_;
  const toCanonical = {};
  const toTraditional = {};
  const toSimplified = {};

  KANJI_VARIANT_GROUPS_.forEach(group => {
    const chars = Array.from(group);
    if (chars.length < 2) return;
    const trad = chars[0];
    const simp = chars[chars.length - 1];
    chars.forEach(ch => {
      if (!toCanonical[ch]) toCanonical[ch] = trad;
      if (!toTraditional[ch]) toTraditional[ch] = trad;
      if (!toSimplified[ch]) toSimplified[ch] = simp;
    });
  });

  KANJI_MAPS_CACHE_ = { toCanonical, toTraditional, toSimplified };
  return KANJI_MAPS_CACHE_;
}

function convertWithMap_(text, map) {
  return Array.from(String(text || '')).map(ch => map[ch] || ch).join('');
}

function toCanonicalKanji_(text) {
  return convertWithMap_(text, getKanjiMaps_().toCanonical);
}

/**
 * 入力語から [原文, 繁体/旧字体版, 簡体字版] の重複なしバリエーションを生成
 */
function buildTextVariants_(text) {
  const clean = String(text || '').trim();
  if (!clean) return [];
  const maps = getKanjiMaps_();
  const trad = convertWithMap_(clean, maps.toTraditional);
  const simp = convertWithMap_(clean, maps.toSimplified);
  return mergeUniqueLists_([clean], [trad, simp]);
}

function stripSubtitle_(title) {
  const clean = String(title || '').trim();
  if (!clean) return '';
  return clean.split(/[:：―—\-－(（\[［\/／]/)[0].trim();
}

function normalizeForMatch_(str) {
  const canonical = toCanonicalKanji_(String(str || ''));
  return canonical
    .toLowerCase()
    .replace(/[\s\u3000:：・\-―—.,、。()（）「」『』《》\[\]\/／]+/g, '')
    .trim();
}

function calcBigramSimilarity_(a, b) {
  if (!a || !b) return 0;
  if (a === b) return 1;
  if (a.length < 2 || b.length < 2) {
    return a.indexOf(b) !== -1 || b.indexOf(a) !== -1 ? 0.6 : 0;
  }
  const bigramsA = new Set();
  for (let i = 0; i < a.length - 1; i++) bigramsA.add(a.slice(i, i + 2));
  const bigramsB = new Set();
  for (let i = 0; i < b.length - 1; i++) bigramsB.add(b.slice(i, i + 2));

  let intersection = 0;
  bigramsA.forEach(bg => { if (bigramsB.has(bg)) intersection += 1; });
  return (2 * intersection) / (bigramsA.size + bigramsB.size);
}

function isHighConfidenceMatch_(rowTitle, rowAuthor, candidate) {
  if (!candidate || !candidate.title) return false;
  const rTitle = normalizeForMatch_(rowTitle);
  const rShortTitle = normalizeForMatch_(stripSubtitle_(rowTitle));
  const cTitle = normalizeForMatch_(candidate.title);
  const cShortTitle = normalizeForMatch_(stripSubtitle_(candidate.title));
  if (!rTitle || !cTitle) return false;

  const titleCandidates = [rTitle, rShortTitle].filter(Boolean);
  const targetCandidates = [cTitle, cShortTitle].filter(Boolean);
  let titleMatched = false;
  for (let i = 0; i < titleCandidates.length; i++) {
    for (let j = 0; j < targetCandidates.length; j++) {
      const a = titleCandidates[i];
      const b = targetCandidates[j];
      if (a === b || (a.length >= 4 && (b.indexOf(a) !== -1 || a.indexOf(b) !== -1)) || calcBigramSimilarity_(a, b) >= 0.72) {
        titleMatched = true;
        break;
      }
    }
    if (titleMatched) break;
  }
  if (!titleMatched) return false;

  const rAuthor = normalizeForMatch_(rowAuthor);
  const cAuthor = normalizeForMatch_(candidate.author);
  if (!rAuthor || !cAuthor) return false;

  // 著者の先頭2文字以上（漢字の姓・フルネーム等、異体字吸収済み）が一致していることを条件とする
  const authorPrefix = rAuthor.slice(0, Math.min(rAuthor.length, 2));
  return cAuthor.indexOf(rAuthor) !== -1 ||
    rAuthor.indexOf(cAuthor) !== -1 ||
    (authorPrefix.length >= 2 && cAuthor.indexOf(authorPrefix) !== -1);
}

/**
 * 既存データのうち、不足項目がある行を最大 limit 件ずつ複数書誌APIから安全に補完する（既入力の値は上書きしない）。
 * allowTitleAuthor=true の場合、ISBNが空欄でも「タイトル＋著者」の両方がある行も高精度一致時のみ補完する。
 */
function enrichMissingBooks_(rawLimit, rawStartIndex, allowTitleAuthor) {
  const limit = Math.min(Math.max(parseInt(rawLimit, 10) || 15, 1), 30);
  const startIndex = Math.max(parseInt(rawStartIndex, 10) || 0, 0);
  const useTitleAuthor = Boolean(allowTitleAuthor);

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sheet = getBookSheet_();
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    if (lastRow < 2) {
      return { success: true, processed: 0, updated: 0, remaining: 0, details: [], message: '対象データがありません。' };
    }

    const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
    const headers = values[0].map(h => String(h || '').trim());
    const colMap = buildHeaderMap_(headers);

    // 補完対象行のインデックス一覧を抽出
    const targetRowIndices = [];
    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      const isbn = normalizeIsbn_(row[colMap['ISBN']] || '');
      const titleVal = String(row[colMap['タイトル']] || '').trim();
      const authorVal = String(row[colMap['著者']] || '').trim();
      const publisherVal = String(row[colMap['出版社']] || '').trim();
      const yearVal = String(row[colMap['出版年']] || '').trim();

      const hasMissing = !isbn || !titleVal || !authorVal || !publisherVal || !yearVal;
      if (!hasMissing) continue;

      if (isbn) {
        // ISBN あり: タイトル・著者・出版社・出版年のいずれかが空欄なら対象
        if (!titleVal || !authorVal || !publisherVal || !yearVal) {
          targetRowIndices.push(i);
        }
      } else if (useTitleAuthor && titleVal && authorVal) {
        // ISBN なし: タイトル＋著者の両方があり、ISBN・出版社・出版年のいずれかが空欄なら対象
        targetRowIndices.push(i);
      }
    }

    const slice = targetRowIndices.slice(startIndex, startIndex + limit);
    const nowStr = formatTimestamp_(new Date());
    let updatedCount = 0;
    const details = [];

    slice.forEach(idx => {
      const row = values[idx];
      const isbn = normalizeIsbn_(row[colMap['ISBN']] || '');
      const rowTitle = String(row[colMap['タイトル']] || '').trim();
      const rowAuthor = String(row[colMap['著者']] || '').trim();
      const rowPublisher = String(row[colMap['出版社']] || '').trim();

      let matchedBook = null;
      let matchedSources = [];

      if (isbn) {
        const lookup = lookupBookByIsbn_(isbn, false);
        if (lookup.found && lookup.book) {
          matchedBook = lookup.book;
          matchedSources = lookup.sources || [];
        }
      } else if (useTitleAuthor && rowTitle && rowAuthor) {
        const searchRes = searchBooksByQuery_(rowTitle, rowAuthor, rowPublisher);
        if (searchRes.found && Array.isArray(searchRes.candidates) && searchRes.candidates.length > 0) {
          const top = searchRes.candidates[0];
          if (isHighConfidenceMatch_(rowTitle, rowAuthor, top)) {
            matchedBook = top;
            matchedSources = top.sources || [];
          }
        }
      }

      if (matchedBook) {
        const filledFields = [];
        const fieldMap = [
          ['ISBN', 'isbn'],
          ['タイトル', 'title'],
          ['著者', 'author'],
          ['出版社', 'publisher'],
          ['出版年', 'year']
        ];

        fieldMap.forEach(([colName, key]) => {
          const colIdx = colMap[colName];
          if (colIdx !== undefined && !String(row[colIdx] || '').trim() && matchedBook[key]) {
            row[colIdx] = matchedBook[key];
            filledFields.push(colName);
          }
        });

        if (filledFields.length > 0) {
          if (colMap['更新日時'] !== undefined) {
            row[colMap['更新日時']] = nowStr;
          }
          sheet.getRange(idx + 1, 1, 1, lastCol).setValues([row]);
          updatedCount += 1;
          details.push({
            id: String(row[colMap['ID']] || ''),
            isbn: String(row[colMap['ISBN']] || ''),
            title: String(row[colMap['タイトル']] || ''),
            filledFields: filledFields,
            sources: matchedSources
          });
        }
      }

      // 外部APIへの負荷軽減
      Utilities.sleep(250);
    });

    const nextIndex = startIndex + slice.length;
    const remaining = Math.max(targetRowIndices.length - nextIndex, 0);

    return {
      success: true,
      totalCandidates: targetRowIndices.length,
      processed: slice.length,
      updated: updatedCount,
      nextIndex: nextIndex,
      remaining: remaining,
      details: details,
      message: `${slice.length}件を確認し、${updatedCount}件の不足情報を補完しました（残り候補: ${remaining}件）。`
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * GASエディタから直接テスト実行するための既存データ補完ラッパー（最大15件ずつ）
 */
function runEnrichSample() {
  const result = enrichMissingBooks_(15, 0, false);
  Logger.log(JSON.stringify(result, null, 2));
}

// ============================================================
// 内部ユーティリティ関数
// ============================================================

function getBookSheet_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(BOOK_SHEET_NAME);
  if (!sheet) {
    throw new Error(`シート「${BOOK_SHEET_NAME}」が見つかりません。`);
  }
  return sheet;
}

function getBookSheetHeaders_(sheet) {
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || '').trim());
  const colMap = buildHeaderMap_(headers);
  if (colMap['ID'] === undefined || colMap['出版社'] === undefined) {
    throw new Error('シートの列構成が最新ではありません。GASエディタで setupDatabase() を一度実行してください。');
  }
  return { headers: headers, colMap: colMap };
}

function buildHeaderMap_(headers) {
  const map = {};
  headers.forEach((name, index) => {
    if (name) map[name] = index;
  });
  return map;
}

function rowToBookObject_(row, colMap) {
  const get = name => {
    const idx = colMap[name];
    if (idx === undefined) return '';
    const val = row[idx];
    if (val instanceof Date) return formatTimestamp_(val);
    return String(val !== undefined && val !== null ? val : '').trim();
  };

  return {
    id: get('ID'),
    isbn: normalizeIsbn_(get('ISBN')),
    title: get('タイトル'),
    author: get('著者'),
    year: get('出版年'),
    genre: get('ジャンル'),
    location: get('所蔵場所'),
    status: get('貸出状況'),
    publisher: get('出版社'),
    updatedAt: get('更新日時')
  };
}

function buildRowFromBookObject_(book, headers, colMap, baseRow) {
  const row = baseRow ? baseRow.slice() : new Array(headers.length).fill('');
  const set = (colName, value) => {
    if (colMap[colName] !== undefined) {
      row[colMap[colName]] = value;
    }
  };

  set('ISBN', book.isbn || '');
  set('タイトル', book.title || '');
  set('著者', book.author || '');
  set('出版年', book.year || '');
  set('ジャンル', book.genre || '');
  set('所蔵場所', book.location || '');
  set('貸出状況', book.status || '');
  set('出版社', book.publisher || '');
  set('ID', book.id || '');
  set('更新日時', book.updatedAt || '');
  return row;
}

function findRowIndexById_(sheet, idColIndex, targetId) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const ids = sheet.getRange(2, idColIndex + 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0] || '').trim() === targetId) {
      return i + 2;
    }
  }
  return -1;
}

function findDuplicateBooks_(books, isbn, title, author) {
  const normIsbn = normalizeIsbn_(isbn);
  const normTitle = String(title || '').trim().toLowerCase();
  const normAuthor = String(author || '').trim().toLowerCase();

  return books.filter(b => {
    const bIsbn = normalizeIsbn_(b.isbn);
    const bTitle = String(b.title || '').trim().toLowerCase();
    const bAuthor = String(b.author || '').trim().toLowerCase();

    // ISBN がある場合は ISBN 一致を重複候補とする
    if (normIsbn && bIsbn && normIsbn === bIsbn) {
      return true;
    }
    // ISBN がない場合はタイトル＋著者の一致を重複候補とする
    if (!normIsbn && normTitle && bTitle === normTitle && (!normAuthor || bAuthor === normAuthor)) {
      return true;
    }
    return false;
  }).map(b => ({
    id: b.id,
    isbn: b.isbn,
    title: b.title,
    author: b.author,
    genre: b.genre,
    location: b.location,
    status: b.status
  }));
}

function getMaxBookIdNum_(books) {
  let maxNum = 0;
  books.forEach(b => {
    const match = /^B(\d+)$/.exec(String(b.id || '').trim());
    if (match) {
      maxNum = Math.max(maxNum, parseInt(match[1], 10));
    }
  });
  return maxNum;
}

function generateNextBookId_(books) {
  return formatBookId_(getMaxBookIdNum_(books) + 1);
}

function formatBookId_(num) {
  return 'B' + String(num).padStart(5, '0');
}

function ensureMasterSheet_(ss, sheetName, headerName, initialItems) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.getRange(1, 1, 1, 2).setValues([[headerName, '表示順']]);
  } else if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, 2).setValues([[headerName, '表示順']]);
  }

  const existing = getRawMasterList_(sheet);
  const toAdd = initialItems.filter(item => item && existing.indexOf(item) === -1);
  if (toAdd.length > 0) {
    const startOrder = existing.length + 1;
    const rows = toAdd.map((item, idx) => [item, startOrder + idx]);
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, 2).setValues(rows);
  }
  return Math.max(sheet.getLastRow() - 1, 0);
}

function ensureMasterValueExists_(sheetName, value) {
  const clean = String(value || '').trim();
  if (!clean) return;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return;
  const list = getRawMasterList_(sheet);
  if (list.indexOf(clean) === -1) {
    sheet.appendRow([clean, list.length + 1]);
  }
}

function countBooksByColumnValue_(columnName, targetValue) {
  const sheet = getBookSheet_();
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2) return 0;

  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || '').trim());
  const colIdx = headers.indexOf(columnName);
  if (colIdx === -1) return 0;

  const values = sheet.getRange(2, colIdx + 1, lastRow - 1, 1).getValues();
  let count = 0;
  values.forEach(row => {
    if (String(row[0] || '').trim() === targetValue) count += 1;
  });
  return count;
}

function replaceBookColumnValue_(columnName, oldValue, newValue) {
  const sheet = getBookSheet_();
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2) return 0;

  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || '').trim());
  const colIdx = headers.indexOf(columnName);
  const updatedAtIdx = headers.indexOf('更新日時');
  if (colIdx === -1) return 0;

  const dataRange = sheet.getRange(2, 1, lastRow - 1, lastCol);
  const values = dataRange.getValues();
  const nowStr = formatTimestamp_(new Date());
  let count = 0;

  values.forEach(row => {
    if (String(row[colIdx] || '').trim() === oldValue) {
      row[colIdx] = newValue;
      if (updatedAtIdx !== -1) row[updatedAtIdx] = nowStr;
      count += 1;
    }
  });

  if (count > 0) {
    dataRange.setValues(values);
  }
  return count;
}

function mergeUniqueLists_(listA, listB) {
  const seen = new Set();
  const result = [];
  listA.concat(listB).forEach(item => {
    const clean = String(item || '').trim();
    if (clean && !seen.has(clean)) {
      seen.add(clean);
      result.push(clean);
    }
  });
  return result;
}

function normalizeIsbn_(raw) {
  return String(raw || '').replace(/[-\s]/g, '').toUpperCase().trim();
}

function extractYear_(raw) {
  const str = String(raw || '').trim();
  const match = /(?:^|[^\d])(1\d{3}|20\d{2})(?:[^\d]|$)/.exec(str);
  if (match) return match[1];
  const digits = /^(1\d{3}|20\d{2})/.exec(str);
  return digits ? digits[1] : str;
}

function cleanAuthorString_(raw) {
  return String(raw || '')
    .replace(/\s+/g, ' ')
    .replace(/,\s*$/, '')
    .trim();
}

function getXmlText_(element, tagName, namespace) {
  const child = namespace ? element.getChild(tagName, namespace) : element.getChild(tagName);
  return child ? String(child.getText() || '').trim() : '';
}

function formatTimestamp_(date) {
  return Utilities.formatDate(date, 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
}
