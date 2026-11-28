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

      case 'enrichBooks':
        return jsonResponse_(enrichMissingBooks_(params.limit, params.startIndex));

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
 * 既存データのうち、ISBN があり「タイトル・著者・出版社・出版年」のいずれかが空欄の行を
 * 最大 limit 件ずつ複数書誌APIから安全に補完する（既入力の値は上書きしない）。
 */
function enrichMissingBooks_(rawLimit, rawStartIndex) {
  const limit = Math.min(Math.max(parseInt(rawLimit, 10) || 15, 1), 30);
  const startIndex = Math.max(parseInt(rawStartIndex, 10) || 0, 0);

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
      if (!isbn) continue;

      const hasMissing =
        !String(row[colMap['タイトル']] || '').trim() ||
        !String(row[colMap['著者']] || '').trim() ||
        !String(row[colMap['出版社']] || '').trim() ||
        !String(row[colMap['出版年']] || '').trim();

      if (hasMissing) {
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
      const lookup = lookupBookByIsbn_(isbn, false);

      if (lookup.found) {
        const filledFields = [];
        const fieldMap = [
          ['タイトル', 'title'],
          ['著者', 'author'],
          ['出版社', 'publisher'],
          ['出版年', 'year']
        ];

        fieldMap.forEach(([colName, key]) => {
          const colIdx = colMap[colName];
          if (colIdx !== undefined && !String(row[colIdx] || '').trim() && lookup.book[key]) {
            row[colIdx] = lookup.book[key];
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
            isbn: isbn,
            title: String(row[colMap['タイトル']] || ''),
            filledFields: filledFields,
            sources: lookup.sources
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
  const result = enrichMissingBooks_(15, 0);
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
