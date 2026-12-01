/**
 * ブクログ (Booklog) 公式エクスポート CSV パーサー & 正規化モジュール
 *
 * ブクログ公式エクスポート CSV 仕様:
 * - 文字コード: Shift_JIS (CP932) ※UTF-8 にも自動対応
 * - ヘッダー行: なし（1行目からデータ）※ヘッダー付き CSV にも対応
 * - 列順 (0始まり):
 *   0: サービスID / 1: アイテムID (ASIN/ISBN10) / 2: 13桁ISBN / 3: カテゴリ
 *   4: 評価 / 5: 読書状況 / 6: レビュー / 7: タグ / 8: 読書メモ
 *   9: 登録日時 / 10: 読了日 / 11: タイトル / 12: 作者名
 *   13: 出版社名 / 14: 発行年 / 15: ジャンル / 16: ページ数
 */

/**
 * File (Blob) を UTF-8 または Shift_JIS で自動デコードして文字列を返す
 */
export async function decodeCsvFile(file) {
  const buffer = await file.arrayBuffer();
  const bytes = new Uint8Array(buffer);

  // UTF-8 BOM がある場合は UTF-8 確定
  if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    return {
      text: new TextDecoder('utf-8').decode(bytes.subarray(3)),
      encoding: 'UTF-8 (BOM)'
    };
  }

  // UTF-8 (strict) でデコード試行し、不正バイト列があれば Shift_JIS として読む
  try {
    const utf8Text = new TextDecoder('utf-8', { fatal: true }).decode(bytes);
    return { text: utf8Text, encoding: 'UTF-8' };
  } catch (_) {
    const sjisText = new TextDecoder('shift_jis').decode(bytes);
    return { text: sjisText, encoding: 'Shift_JIS' };
  }
}

/**
 * RFC 4180 準拠の CSV パーサー（ダブルクォート内の改行・カンマ・"" エスケープに対応）
 */
export function parseCsvText(text) {
  const rows = [];
  let row = [];
  let field = '';
  let inQuotes = false;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];

    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"';
          i += 1;
        } else {
          inQuotes = false;
        }
      } else {
        field += ch;
      }
      continue;
    }

    if (ch === '"') {
      inQuotes = true;
    } else if (ch === ',') {
      row.push(field);
      field = '';
    } else if (ch === '\r' || ch === '\n') {
      if (ch === '\r' && text[i + 1] === '\n') {
        i += 1;
      }
      row.push(field);
      if (row.some(cell => cell.trim() !== '')) {
        rows.push(row);
      }
      row = [];
      field = '';
    } else {
      field += ch;
    }
  }

  // 最終行の残り
  if (field !== '' || row.length > 0) {
    row.push(field);
    if (row.some(cell => cell.trim() !== '')) {
      rows.push(row);
    }
  }

  return rows;
}

/**
 * パース済み CSV 行配列からブクログ書籍レコード配列を生成する
 */
export function extractBooklogEntries(rows) {
  if (!Array.isArray(rows) || rows.length === 0) {
    return { entries: [], format: 'empty', hasHeader: false };
  }

  const firstRow = rows[0].map(c => String(c || '').trim());
  const headerMap = detectHeaderMap(firstRow);
  const hasHeader = headerMap !== null;
  const dataRows = hasHeader ? rows.slice(1) : rows;
  const format = hasHeader ? 'header-csv' : 'booklog-export';

  const entries = [];
  dataRows.forEach((cols, index) => {
    const get = (idx) => (idx >= 0 && idx < cols.length ? String(cols[idx] || '').trim() : '');

    let isbn13 = '';
    let itemId = '';
    let title = '';
    let author = '';
    let publisher = '';
    let year = '';
    let category = '';
    let readingStatus = '';

    if (hasHeader) {
      isbn13 = get(headerMap.isbn13);
      itemId = get(headerMap.itemId);
      title = get(headerMap.title);
      author = get(headerMap.author);
      publisher = get(headerMap.publisher);
      year = get(headerMap.year);
      category = get(headerMap.category);
      readingStatus = get(headerMap.readingStatus);
    } else {
      // ブクログ公式エクスポート（ヘッダーなし）
      itemId = get(1);
      isbn13 = get(2);
      category = get(3);
      readingStatus = get(5);
      title = get(11);
      author = get(12);
      publisher = get(13);
      year = get(14);
    }

    const isbn = resolveIsbn(isbn13, itemId);
    const cleanTitle = title.trim();
    if (!cleanTitle) {
      return; // タイトル欠落行（インポート用11列CSVなどタイトル列がない場合）は除外
    }

    const cleanCategory = normalizeCategory(category);
    const cleanYear = extractYear(year);

    entries.push({
      rowNumber: hasHeader ? index + 2 : index + 1,
      isbn,
      title: cleanTitle,
      author: author.trim(),
      publisher: publisher.trim(),
      year: cleanYear,
      category: cleanCategory,
      readingStatus: readingStatus.trim()
    });
  });

  return {
    entries,
    format,
    hasHeader,
    totalRawRows: dataRows.length
  };
}

/**
 * 既存蔵書リストと取り込みオプションに基づき、新規・重複・除外を仕分ける
 */
export function buildImportPlan(entries, existingBooks, options) {
  const {
    defaultLocation = '未設定',
    importCategoryAsGenre = true,
    excludeWantToRead = true,
    duplicatePolicy = 'skip'
  } = options || {};

  // 既存書籍の照合インデックス
  const existingIsbnSet = new Set();
  const existingTitleAuthorSet = new Set();
  existingBooks.forEach(b => {
    const normIsbn = normalizeIsbn(b.isbn);
    if (normIsbn) existingIsbnSet.add(normIsbn);
    const key = buildTitleAuthorKey(b.title, b.author);
    if (key) existingTitleAuthorSet.add(key);
  });

  // CSV 内での自己重複も検知する
  const seenInCsvIsbn = new Set();
  const seenInCsvTitleAuthor = new Set();

  const toImport = [];
  const duplicates = [];
  const excluded = [];

  entries.forEach(entry => {
    if (excludeWantToRead && isWantToReadStatus(entry.readingStatus)) {
      excluded.push(entry);
      return;
    }

    const normIsbn = normalizeIsbn(entry.isbn);
    const taKey = buildTitleAuthorKey(entry.title, entry.author);

    const isDupExisting =
      (normIsbn && existingIsbnSet.has(normIsbn)) ||
      (!normIsbn && taKey && existingTitleAuthorSet.has(taKey));
    const isDupInCsv =
      (normIsbn && seenInCsvIsbn.has(normIsbn)) ||
      (!normIsbn && taKey && seenInCsvTitleAuthor.has(taKey));

    const isDuplicate = Boolean(isDupExisting || isDupInCsv);
    if (isDuplicate) {
      duplicates.push(entry);
      if (duplicatePolicy === 'skip') {
        return;
      }
    }

    if (normIsbn) seenInCsvIsbn.add(normIsbn);
    if (taKey) seenInCsvTitleAuthor.add(taKey);

    toImport.push({
      isbn: normIsbn,
      title: entry.title,
      author: entry.author,
      publisher: entry.publisher,
      year: entry.year,
      genre: importCategoryAsGenre ? entry.category : '',
      location: defaultLocation || '未設定',
      status: '在庫',
      _isDuplicate: isDuplicate,
      _readingStatus: entry.readingStatus
    });
  });

  return { toImport, duplicates, excluded };
}

function detectHeaderMap(firstRow) {
  const joined = firstRow.join('|');
  const looksLikeHeader =
    firstRow.some(h => /^(サービスID|アイテムID|13桁ISBN|ISBN|タイトル|書名)$/i.test(h)) ||
    (joined.indexOf('タイトル') !== -1 && (joined.indexOf('著者') !== -1 || joined.indexOf('作者') !== -1));

  if (!looksLikeHeader) return null;

  const findIndex = (patterns) =>
    firstRow.findIndex(h => patterns.some(re => re.test(h)));

  return {
    itemId: findIndex([/^アイテムID$/i, /^ASIN$/i]),
    isbn13: findIndex([/^13桁ISBN$/i, /^ISBN-?13$/i, /^ISBN$/i]),
    category: findIndex([/^カテゴリ$/i, /^ジャンル$/i, /^書籍の種類$/i]),
    readingStatus: findIndex([/^読書状況$/i]),
    title: findIndex([/^タイトル$/i, /^書名$/i]),
    author: findIndex([/^作者名$/i, /^著者$/i, /^著者名$/i]),
    publisher: findIndex([/^出版社名$/i, /^出版社$/i]),
    year: findIndex([/^発行年$/i, /^出版年$/i])
  };
}

function resolveIsbn(isbn13, itemId) {
  const norm13 = normalizeIsbn(isbn13);
  if (/^\d{13}$/.test(norm13)) return norm13;

  const normItem = normalizeIsbn(itemId);
  if (/^\d{9}[\dX]$/.test(normItem) || /^\d{13}$/.test(normItem)) {
    return normItem;
  }
  return norm13 || '';
}

function normalizeIsbn(raw) {
  return String(raw || '').replace(/[-\s]/g, '').toUpperCase().trim();
}

function normalizeCategory(raw) {
  const val = String(raw || '').trim();
  if (!val || val === 'なし' || val === '-' || val === '未分類') return '';
  return val;
}

function extractYear(raw) {
  const str = String(raw || '').trim();
  const match = /(?:^|[^\d])(1\d{3}|20\d{2})(?:[^\d]|$)/.exec(str);
  if (match) return match[1];
  const digits = /^(1\d{3}|20\d{2})/.exec(str);
  return digits ? digits[1] : '';
}

function isWantToReadStatus(status) {
  return String(status || '').trim() === '読みたい';
}

function buildTitleAuthorKey(title, author) {
  const t = String(title || '').normalize('NFKC').toLowerCase().trim();
  const a = String(author || '').normalize('NFKC').toLowerCase().trim();
  return t ? `${t}::${a}` : '';
}
