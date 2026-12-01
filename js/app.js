import { ApiClient } from './api.js';
import { BarcodeScanner } from './scanner.js';
import { decodeCsvFile, parseCsvText, extractBooklogEntries, buildImportPlan } from './booklog.js';
import { normalizeKanji, buildKanjiVariants, stripSubtitle } from './kanji.js';
import {
  isHttpUrl,
  parseExternalBookText,
  fetchCiNiiFromUrlDirectly,
  searchCiNiiDirectly,
  buildBookExtractBookmarklet,
  convertIsbn10To13,
  fetchOpenBdBatchDirectly
} from './external-parser.js';

const PAGE_SIZE = 50;
const BOOKLOG_CHUNK_SIZE = 100;

const state = {
  books: [],
  genres: [],
  locations: [],
  sourcesEnabled: {},
  activeTab: 'list',
  viewMode: window.innerWidth >= 768 ? 'table' : 'card',
  visibleCount: PAGE_SIZE,
  filters: {
    query: '',
    location: '',
    genre: '',
    status: '',
    missingOnly: false,
    sort: 'updatedDesc'
  },
  pendingDuplicateBook: null,
  pendingDeleteMaster: null,
  enrichNextIndex: 0,
  enrichRunning: false,
  enrichStopRequested: false,
  enrichAttemptedIds: new Set(),
  booklogRawEntries: [],
  booklogFileInfo: null,
  booklogPlan: null,
  candidateModalMode: 'add',
  candidateResults: []
};

let scanner = null;

// ============================================================
// 初期化
// ============================================================

document.addEventListener('DOMContentLoaded', () => {
  bindEvents();

  ApiClient.onUnauthorized = (msg) => {
    showLoginScreen(msg || 'パスワードを再度入力してください。');
  };

  const savedPassword = ApiClient.getSavedPassword();
  if (savedPassword) {
    tryAutoLogin(savedPassword);
  } else {
    showLoginScreen();
  }
});

function bindEvents() {
  // ログイン
  document.getElementById('loginForm').addEventListener('submit', handleLoginSubmit);

  // ナビゲーション（PC・スマホ共通）
  document.querySelectorAll('[data-tab]').forEach(btn => {
    btn.addEventListener('click', () => switchTab(btn.dataset.tab));
  });

  // 再読み込み
  document.getElementById('refreshBtn').addEventListener('click', () => loadInitialData(true));

  // 一覧・検索フィルタ
  document.getElementById('searchInput').addEventListener('input', (e) => {
    state.filters.query = e.target.value;
    state.visibleCount = PAGE_SIZE;
    renderBookList();
  });
  document.getElementById('filterLocation').addEventListener('change', (e) => {
    state.filters.location = e.target.value;
    state.visibleCount = PAGE_SIZE;
    renderSummaryChips();
    renderBookList();
  });
  document.getElementById('filterGenre').addEventListener('change', (e) => {
    state.filters.genre = e.target.value;
    state.visibleCount = PAGE_SIZE;
    renderBookList();
  });
  document.getElementById('filterStatus').addEventListener('change', (e) => {
    state.filters.status = e.target.value;
    state.visibleCount = PAGE_SIZE;
    renderBookList();
  });
  document.getElementById('sortSelect').addEventListener('change', (e) => {
    state.filters.sort = e.target.value;
    renderBookList();
  });
  document.getElementById('filterMissingOnly').addEventListener('change', (e) => {
    state.filters.missingOnly = e.target.checked;
    state.visibleCount = PAGE_SIZE;
    renderBookList();
  });
  document.getElementById('resetFilterBtn').addEventListener('click', resetFilters);

  // 表示切替（カード / テーブル）
  document.getElementById('viewCardBtn').addEventListener('click', () => setViewMode('card'));
  document.getElementById('viewTableBtn').addEventListener('click', () => setViewMode('table'));

  // もっと見る / すべて表示
  document.getElementById('loadMoreBtn').addEventListener('click', () => {
    state.visibleCount += PAGE_SIZE;
    renderBookList();
  });
  document.getElementById('showAllBtn').addEventListener('click', () => {
    state.visibleCount = Math.max(state.books.length, PAGE_SIZE);
    renderBookList();
  });

  // 新規登録＆バーコードスキャン
  scanner = new BarcodeScanner(
    '#barcodeScanner',
    async (isbn) => {
      document.getElementById('addIsbn').value = isbn;
      showToast(`ISBN (${isbn}) を読み取りました。書誌情報を検索します...`);
      await lookupForAddForm(isbn);
    },
    (errMsg) => showToast(errMsg, 'error')
  );

  document.getElementById('startScanBtn').addEventListener('click', () => scanner.start());
  document.getElementById('stopScanBtn').addEventListener('click', () => scanner.stop());
  document.getElementById('lookupIsbnBtn').addEventListener('click', () => {
    const isbn = document.getElementById('addIsbn').value.trim();
    if (!isbn) {
      showToast('検索する ISBN を入力してください。', 'warning');
      return;
    }
    lookupForAddForm(isbn);
  });
  document.getElementById('addBookForm').addEventListener('submit', handleAddBookSubmit);
  document.getElementById('searchByQueryAddBtn').addEventListener('click', () => openCandidateSearch('add'));
  document.getElementById('searchByQueryEditBtn').addEventListener('click', () => openCandidateSearch('edit'));
  document.getElementById('applyExternalAddBtn').addEventListener('click', () => handleExternalImport('add'));
  document.getElementById('pasteExternalAddBtn').addEventListener('click', () => handlePasteAndExternalImport('add'));
  document.getElementById('applyExternalEditBtn').addEventListener('click', () => handleExternalImport('edit'));
  document.getElementById('pasteExternalEditBtn').addEventListener('click', () => handlePasteAndExternalImport('edit'));
  document.querySelectorAll('[data-ext-site]').forEach(btn => {
    btn.addEventListener('click', () => openExternalBookSearch(btn.dataset.extSite, btn.dataset.extMode));
  });

  // 書誌候補選択モーダル
  document.getElementById('candidateRetryForm').addEventListener('submit', handleCandidateRetrySubmit);
  document.getElementById('closeCandidateModalBtn').addEventListener('click', closeCandidateModal);
  document.getElementById('cancelCandidateBtn').addEventListener('click', closeCandidateModal);
  document.getElementById('candidateModalBackdrop').addEventListener('click', (e) => {
    if (e.target.id === 'candidateModalBackdrop') closeCandidateModal();
  });

  // 編集モーダル
  document.getElementById('closeEditModalBtn').addEventListener('click', closeEditModal);
  document.getElementById('cancelEditBtn').addEventListener('click', closeEditModal);
  document.getElementById('editBookForm').addEventListener('submit', handleUpdateBookSubmit);
  document.getElementById('deleteBookBtn').addEventListener('click', handleDeleteBook);
  document.getElementById('enrichSingleBtn').addEventListener('click', handleEnrichSingleBook);
  document.getElementById('editModalBackdrop').addEventListener('click', (e) => {
    if (e.target.id === 'editModalBackdrop') closeEditModal();
  });

  // 重複確認モーダル
  document.getElementById('cancelDuplicateBtn').addEventListener('click', closeDuplicateModal);
  document.getElementById('confirmDuplicateBtn').addEventListener('click', handleConfirmDuplicateAdd);

  // マスタ管理
  document.getElementById('addGenreForm').addEventListener('submit', (e) => handleAddMaster(e, 'genre'));
  document.getElementById('addLocationForm').addEventListener('submit', (e) => handleAddMaster(e, 'location'));
  document.getElementById('cancelDeleteMasterBtn').addEventListener('click', closeDeleteMasterModal);
  document.getElementById('confirmDeleteMasterBtn').addEventListener('click', handleConfirmDeleteMaster);

  // 設定・一括補完・ブクログCSV取り込み・ログアウト
  document.getElementById('enrichAllowTitleAuthor').addEventListener('change', () => {
    state.enrichNextIndex = 0;
    state.enrichAttemptedIds.clear();
    renderSettingsInfo();
  });
  document.getElementById('runEnrichAutoBtn').addEventListener('click', () => runEnrichProcess(true));
  document.getElementById('runEnrichBatchBtn').addEventListener('click', () => runEnrichProcess(false));
  document.getElementById('stopEnrichBtn').addEventListener('click', handleStopEnrich);
  document.getElementById('showMissingBooksBtn').addEventListener('click', () => {
    resetFilters();
    state.filters.missingOnly = true;
    document.getElementById('filterMissingOnly').checked = true;
    switchTab('list');
    renderBookList();
    showToast('不足情報のある書籍を表示しました。タップして「タイトル・著者から候補検索」で補完できます。');
  });
  document.getElementById('booklogCsvFile').addEventListener('change', handleBooklogFileSelect);
  document.getElementById('booklogDefaultLocation').addEventListener('change', refreshBooklogPreview);
  document.getElementById('booklogDuplicatePolicy').addEventListener('change', refreshBooklogPreview);
  document.getElementById('booklogImportCategory').addEventListener('change', refreshBooklogPreview);
  document.getElementById('booklogExcludeWantToRead').addEventListener('change', refreshBooklogPreview);
  document.getElementById('runBooklogImportBtn').addEventListener('click', handleRunBooklogImport);
  document.getElementById('clearBooklogBtn').addEventListener('click', clearBooklogImportState);
  document.getElementById('logoutBtn').addEventListener('click', handleLogout);

  // 豆瓣/CiNii 抽出ブックマークレット設定
  const bmHref = buildBookExtractBookmarklet();
  const bmLink = document.getElementById('bookmarkletLink');
  if (bmLink) {
    bmLink.setAttribute('href', bmHref);
    bmLink.addEventListener('click', (e) => {
      e.preventDefault();
      showToast('このボタンをブラウザのブックマークバーへドラッグして登録してください。');
    });
  }
  const copyBmBtn = document.getElementById('copyBookmarkletBtn');
  if (copyBmBtn) {
    copyBmBtn.addEventListener('click', async () => {
      try {
        await navigator.clipboard.writeText(bmHref);
        showToast('ブックマークレットのコードをコピーしました。新規ブックマークの URL 欄に貼り付けてください。', 'success');
      } catch (_) {
        prompt('以下をコピーしてブックマークの URL 欄に貼り付けてください:', bmHref);
      }
    });
  }
}

// ============================================================
// 認証フロー
// ============================================================

function showLoginScreen(errorMsg = '') {
  if (scanner) scanner.stop();
  document.getElementById('appShell').classList.add('hidden');
  document.getElementById('loginScreen').classList.remove('hidden');

  const errorBox = document.getElementById('loginError');
  if (errorMsg) {
    errorBox.textContent = errorMsg;
    errorBox.classList.remove('hidden');
  } else {
    errorBox.classList.add('hidden');
  }
}

function showAppShell() {
  document.getElementById('loginScreen').classList.add('hidden');
  document.getElementById('appShell').classList.remove('hidden');
  updateViewToggleUI();
}

async function tryAutoLogin(password) {
  setLoading(true, 'ログイン確認中...');
  try {
    const res = await ApiClient.verifyAuth(password);
    if (res.success) {
      showAppShell();
      await loadInitialData(false);
    } else {
      ApiClient.clearPassword();
      showLoginScreen(res.message || 'パスワードが正しくありません。');
    }
  } catch (err) {
    showLoginScreen(err.message);
  } finally {
    setLoading(false);
  }
}

async function handleLoginSubmit(e) {
  e.preventDefault();
  const password = document.getElementById('loginPassword').value;
  const remember = document.getElementById('rememberPassword').checked;
  const errorBox = document.getElementById('loginError');
  errorBox.classList.add('hidden');

  if (!password) {
    errorBox.textContent = 'パスワードを入力してください。';
    errorBox.classList.remove('hidden');
    return;
  }

  setLoading(true, '認証中...');
  try {
    const res = await ApiClient.verifyAuth(password);
    if (!res.success) {
      errorBox.textContent = res.message || 'パスワードが正しくありません。';
      errorBox.classList.remove('hidden');
      return;
    }

    ApiClient.setPassword(password, remember);
    document.getElementById('loginPassword').value = '';
    showAppShell();
    await loadInitialData(false);
    showToast('ログインしました。', 'success');
  } catch (err) {
    errorBox.textContent = err.message;
    errorBox.classList.remove('hidden');
  } finally {
    setLoading(false);
  }
}

function handleLogout() {
  if (!confirm('ログアウトして保存済みのパスワードを消去しますか？')) return;
  ApiClient.clearPassword();
  state.books = [];
  showLoginScreen();
  showToast('ログアウトしました。');
}

// ============================================================
// データ読み込み & 画面更新
// ============================================================

async function loadInitialData(showNotification = false) {
  setLoading(true, '蔵書データを読み込み中...');
  try {
    const res = await ApiClient.getInitialData();
    if (!res.success) {
      showToast(res.message || 'データの読み込みに失敗しました。', 'error');
      return;
    }

    state.books = Array.isArray(res.books) ? res.books : [];
    state.genres = Array.isArray(res.genres) ? res.genres : [];
    state.locations = Array.isArray(res.locations) ? res.locations : [];
    state.sourcesEnabled = res.sourcesEnabled || {};

    refreshAllViews();
    if (showNotification) {
      showToast(`最新データ（${state.books.length}件）を読み込みました。`, 'success');
    }
  } catch (err) {
    showToast(err.message, 'error');
  } finally {
    setLoading(false);
  }
}

function refreshAllViews() {
  populateMasterSelects();
  renderSummaryChips();
  renderBookList();
  renderMasterLists();
  renderSettingsInfo();
}

function switchTab(tabName) {
  state.activeTab = tabName;
  if (tabName !== 'add' && scanner) {
    scanner.stop();
  }

  document.querySelectorAll('.tab-section').forEach(sec => {
    sec.classList.toggle('hidden', sec.id !== `tab-${tabName}`);
  });
  document.querySelectorAll('[data-tab]').forEach(btn => {
    btn.classList.toggle('active', btn.dataset.tab === tabName);
  });

  if (tabName === 'settings') {
    renderSettingsInfo();
  }
}

function populateMasterSelects() {
  // フィルタ用ドロップダウン
  fillSelect('filterLocation', state.locations, 'すべての所蔵場所', state.filters.location);
  fillSelect('filterGenre', state.genres, 'すべての書籍の種類', state.filters.genre);

  // 新規登録用ドロップダウン
  const currentAddLoc = document.getElementById('addLocation').value || state.locations[0] || '未設定';
  const currentAddGenre = document.getElementById('addGenre').value || '';
  fillSelect('addLocation', state.locations, null, currentAddLoc);
  fillSelect('addGenre', state.genres, '（未選択）', currentAddGenre);

  // 編集モーダル用ドロップダウン
  fillSelect('editLocation', state.locations, null, document.getElementById('editLocation').value);
  fillSelect('editGenre', state.genres, '（未選択）', document.getElementById('editGenre').value);

  // ブクログ取り込み初期所蔵場所ドロップダウン（デフォルトは「未設定」）
  const booklogLocEl = document.getElementById('booklogDefaultLocation');
  if (booklogLocEl) {
    const currentBooklogLoc = booklogLocEl.value || (state.locations.includes('未設定') ? '未設定' : (state.locations[0] || '未設定'));
    fillSelect('booklogDefaultLocation', state.locations, null, currentBooklogLoc);
  }
}

function fillSelect(selectId, items, emptyLabel, selectedValue) {
  const el = document.getElementById(selectId);
  if (!el) return;

  const opts = [];
  if (emptyLabel !== null) {
    opts.push(`<option value="">${escapeHtml(emptyLabel)}</option>`);
  }
  items.forEach(item => {
    opts.push(`<option value="${escapeHtml(item)}">${escapeHtml(item)}</option>`);
  });

  // 選択中の値がマスタ外の場合も消えないよう一時的に含める
  if (selectedValue && items.indexOf(selectedValue) === -1) {
    opts.push(`<option value="${escapeHtml(selectedValue)}">${escapeHtml(selectedValue)}</option>`);
  }

  el.innerHTML = opts.join('');
  if (selectedValue !== undefined && selectedValue !== null) {
    el.value = selectedValue;
  }
}

// ============================================================
// 一覧・検索・絞り込み
// ============================================================

function renderSummaryChips() {
  const container = document.getElementById('summaryChips');
  const counts = {};
  state.locations.forEach(loc => { counts[loc] = 0; });
  state.books.forEach(b => {
    const loc = b.location || '未設定';
    counts[loc] = (counts[loc] || 0) + 1;
  });

  const chips = [
    `<button type="button" class="summary-chip ${state.filters.location === '' ? 'active' : ''}" data-loc-chip="">すべて <span class="chip-count">${state.books.length}</span></button>`
  ];

  Object.entries(counts).forEach(([loc, cnt]) => {
    const isActive = state.filters.location === loc;
    chips.push(
      `<button type="button" class="summary-chip ${isActive ? 'active' : ''}" data-loc-chip="${escapeHtml(loc)}">${escapeHtml(loc)} <span class="chip-count">${cnt}</span></button>`
    );
  });

  container.innerHTML = chips.join('');
  container.querySelectorAll('[data-loc-chip]').forEach(btn => {
    btn.addEventListener('click', () => {
      state.filters.location = btn.dataset.locChip;
      document.getElementById('filterLocation').value = state.filters.location;
      state.visibleCount = PAGE_SIZE;
      renderSummaryChips();
      renderBookList();
    });
  });
}

function getFilteredBooks() {
  const q = normalizeSearchText(state.filters.query);
  const tokens = q ? q.split(/\s+/).filter(Boolean) : [];

  const filtered = state.books.filter(book => {
    if (state.filters.location && (book.location || '未設定') !== state.filters.location) {
      return false;
    }
    if (state.filters.genre && (book.genre || '') !== state.filters.genre) {
      return false;
    }
    if (state.filters.status && (book.status || '') !== state.filters.status) {
      return false;
    }
    if (state.filters.missingOnly) {
      const hasMissing = !book.isbn || !book.title || !book.author || !book.publisher || !book.year;
      if (!hasMissing) return false;
    }
    if (tokens.length > 0) {
      const haystack = normalizeSearchText([
        book.title,
        book.author,
        book.publisher,
        book.isbn,
        book.genre,
        book.location,
        book.year,
        book.id
      ].join(' '));
      return tokens.every(t => haystack.indexOf(t) !== -1);
    }
    return true;
  });

  const sortKey = state.filters.sort;
  filtered.sort((a, b) => {
    if (sortKey === 'titleAsc') return (a.title || '').localeCompare(b.title || '', 'ja');
    if (sortKey === 'authorAsc') return (a.author || '').localeCompare(b.author || '', 'ja');
    if (sortKey === 'yearDesc') return String(b.year || '').localeCompare(String(a.year || ''));
    if (sortKey === 'idAsc') return String(a.id || '').localeCompare(String(b.id || ''));
    // updatedDesc（デフォルト）
    return String(b.updatedAt || '').localeCompare(String(a.updatedAt || '')) || String(b.id || '').localeCompare(String(a.id || ''));
  });

  return filtered;
}

function renderBookList() {
  const filtered = getFilteredBooks();
  const visible = filtered.slice(0, state.visibleCount);

  document.getElementById('resultCount').textContent =
    filtered.length === state.books.length
      ? `全 ${state.books.length} 冊`
      : `${filtered.length} 冊表示（全 ${state.books.length} 冊中）`;

  const cardWrap = document.getElementById('bookCardList');
  const tableWrap = document.getElementById('bookTableWrap');
  const emptyEl = document.getElementById('emptyBookState');
  const loadMoreWrap = document.getElementById('loadMoreWrap');

  if (filtered.length === 0) {
    cardWrap.classList.add('hidden');
    tableWrap.classList.add('hidden');
    emptyEl.classList.remove('hidden');
    loadMoreWrap.classList.add('hidden');
    return;
  }

  emptyEl.classList.add('hidden');

  if (state.viewMode === 'card') {
    tableWrap.classList.add('hidden');
    cardWrap.classList.remove('hidden');
    cardWrap.innerHTML = visible.map(renderBookCardHtml).join('');
    bindBookListInteractions(cardWrap);
  } else {
    cardWrap.classList.add('hidden');
    tableWrap.classList.remove('hidden');
    document.getElementById('bookTableBody').innerHTML = visible.map(renderBookRowHtml).join('');
    bindBookListInteractions(tableWrap);
  }

  if (filtered.length > state.visibleCount) {
    loadMoreWrap.classList.remove('hidden');
    document.getElementById('loadMoreBtn').textContent =
      `さらに表示（残り ${filtered.length - state.visibleCount} 冊）`;
  } else {
    loadMoreWrap.classList.add('hidden');
  }
}

function bindBookListInteractions(container) {
  container.querySelectorAll('[data-book-id]').forEach(el => {
    el.addEventListener('click', (e) => {
      if (e.target.closest('select, option, button, a, input')) return;
      openEditModal(el.dataset.bookId);
    });
  });

  container.querySelectorAll('.inline-select').forEach(sel => {
    sel.addEventListener('click', (e) => e.stopPropagation());
    sel.addEventListener('mousedown', (e) => e.stopPropagation());
    sel.addEventListener('change', handleInlineBookFieldChange);
  });
}

function getInlineSelectClass(field, value) {
  if (field === 'location') {
    return (!value || value === '未設定') ? 'inline-select-location-unset' : 'inline-select-location';
  }
  if (field === 'genre') {
    return value ? 'inline-select-genre' : 'inline-select-genre-empty';
  }
  return value === '貸出中' ? 'inline-select-status-out' : 'inline-select-status-in';
}

function buildInlineSelectHtml(book, field) {
  let items = [];
  let emptyLabel = null;
  let currentValue = '';
  let ariaLabel = '';

  if (field === 'location') {
    items = state.locations;
    currentValue = book.location || '未設定';
    ariaLabel = '所蔵場所を変更';
  } else if (field === 'genre') {
    items = state.genres;
    emptyLabel = '（未選択）';
    currentValue = book.genre || '';
    ariaLabel = '書籍の種類を変更';
  } else {
    items = ['在庫', '貸出中'];
    currentValue = book.status || '在庫';
    ariaLabel = '状態を変更';
  }

  const options = [];
  if (emptyLabel !== null) {
    options.push(`<option value=""${currentValue === '' ? ' selected' : ''}>${escapeHtml(emptyLabel)}</option>`);
  }
  items.forEach(item => {
    options.push(`<option value="${escapeHtml(item)}"${item === currentValue ? ' selected' : ''}>${escapeHtml(item)}</option>`);
  });
  if (currentValue && items.indexOf(currentValue) === -1) {
    options.push(`<option value="${escapeHtml(currentValue)}" selected>${escapeHtml(currentValue)}</option>`);
  }

  const colorClass = getInlineSelectClass(field, currentValue);
  return `<select class="inline-select ${colorClass}" data-inline-book-id="${escapeHtml(book.id)}" data-inline-field="${field}" aria-label="${ariaLabel}">${options.join('')}</select>`;
}

async function handleInlineBookFieldChange(e) {
  e.stopPropagation();
  const selectEl = e.target;
  const bookId = selectEl.dataset.inlineBookId;
  const field = selectEl.dataset.inlineField;
  const newValue = selectEl.value;

  if (!bookId) {
    showToast('IDが未設定の書籍は更新できません。GASエディタで setupDatabase を実行してください。', 'warning');
    return;
  }

  const book = state.books.find(b => b.id === bookId);
  if (!book) return;

  const prevValue = book[field] || (field === 'location' ? '未設定' : (field === 'status' ? '在庫' : ''));
  if (prevValue === newValue) return;

  // 楽観的更新（同じ本で所蔵場所と書籍の種類を連続変更しても互いに上書きしない）
  book[field] = newValue;
  selectEl.className = `inline-select ${getInlineSelectClass(field, newValue)} is-saving`;
  selectEl.disabled = true;

  const fieldLabel = field === 'location' ? '所蔵場所' : (field === 'genre' ? '書籍の種類' : '状態');
  const payload = {
    id: book.id,
    isbn: book.isbn || '',
    title: book.title || '',
    author: book.author || '',
    publisher: book.publisher || '',
    year: book.year || '',
    genre: book.genre || '',
    location: book.location || '未設定',
    status: book.status || '在庫'
  };

  try {
    const res = await ApiClient.updateBook(payload);
    if (!res || !res.success || !res.book) {
      throw new Error((res && res.message) || '更新に失敗しました。');
    }

    const idx = state.books.findIndex(b => b.id === bookId);
    if (idx !== -1) {
      // 別のドロップダウンで進行中の変更を壊さないよう updatedAt と今回変更項目を反映
      state.books[idx].updatedAt = res.book.updatedAt;
      state.books[idx][field] = res.book[field];
    }

    renderSummaryChips();
    renderMasterLists();
    showToast(`「${book.title}」の${fieldLabel}を「${newValue || '未選択'}」に更新しました。`, 'success');
  } catch (err) {
    // 失敗時は元の値にロールバック
    book[field] = prevValue;
    selectEl.value = prevValue;
    showToast(`${fieldLabel}の更新に失敗しました: ${err.message}`, 'error');
  } finally {
    selectEl.disabled = false;
    selectEl.className = `inline-select ${getInlineSelectClass(field, book[field] || '')}`;
  }
}

function renderBookCardHtml(book) {
  const metaParts = [];
  if (book.author) metaParts.push(`著者: ${escapeHtml(book.author)}`);
  if (book.publisher) metaParts.push(`出版社: ${escapeHtml(book.publisher)}`);
  if (book.year) metaParts.push(`${escapeHtml(book.year)}年`);
  if (book.isbn) metaParts.push(`ISBN: ${escapeHtml(book.isbn)}`);

  return `
    <article class="book-card" data-book-id="${escapeHtml(book.id)}">
      <div class="book-card-top">
        <h3 class="book-title">${escapeHtml(book.title || '（無題）')}</h3>
        <span class="book-id">${escapeHtml(book.id || '')}</span>
      </div>
      <div class="book-meta">${metaParts.map(p => `<span>${p}</span>`).join('')}</div>
      <div class="inline-controls">
        ${buildInlineSelectHtml(book, 'location')}
        ${buildInlineSelectHtml(book, 'genre')}
        ${buildInlineSelectHtml(book, 'status')}
      </div>
    </article>
  `;
}

function renderBookRowHtml(book) {
  return `
    <tr data-book-id="${escapeHtml(book.id)}">
      <td><strong>${escapeHtml(book.title || '（無題）')}</strong><br><span class="book-id">${escapeHtml(book.isbn || book.id || '')}</span></td>
      <td>${escapeHtml(book.author || '')}</td>
      <td>${escapeHtml(book.publisher || '')}${book.year ? `<br><span class="book-id">${escapeHtml(book.year)}年</span>` : ''}</td>
      <td>${buildInlineSelectHtml(book, 'location')}</td>
      <td>${buildInlineSelectHtml(book, 'genre')}</td>
      <td>${buildInlineSelectHtml(book, 'status')}</td>
    </tr>
  `;
}

function setViewMode(mode) {
  state.viewMode = mode;
  updateViewToggleUI();
  renderBookList();
}

function updateViewToggleUI() {
  document.getElementById('viewCardBtn').classList.toggle('active', state.viewMode === 'card');
  document.getElementById('viewTableBtn').classList.toggle('active', state.viewMode === 'table');
}

function resetFilters() {
  state.filters = { query: '', location: '', genre: '', status: '', missingOnly: false, sort: 'updatedDesc' };
  document.getElementById('searchInput').value = '';
  document.getElementById('filterLocation').value = '';
  document.getElementById('filterGenre').value = '';
  document.getElementById('filterStatus').value = '';
  document.getElementById('filterMissingOnly').checked = false;
  document.getElementById('sortSelect').value = 'updatedDesc';
  state.visibleCount = PAGE_SIZE;
  renderSummaryChips();
  renderBookList();
}

// ============================================================
// 新規登録 & 複数書誌API相互参照（ブラウザ直接openBD ＋ GAS相互補完）
// ============================================================

async function fetchOpenBdDirectly(isbn) {
  try {
    const res = await fetch(`https://api.openbd.jp/v1/get?isbn=${encodeURIComponent(isbn)}`);
    if (!res.ok) return null;
    const data = await res.json();
    if (!Array.isArray(data) || !data[0] || !data[0].summary) return null;

    const s = data[0].summary;
    const rawYear = String(s.pubdate || '').trim();
    const yearMatch = /^(1\d{3}|20\d{2})/.exec(rawYear);
    const title = String(s.title || '').trim();
    const author = String(s.author || '').replace(/\s+/g, ' ').trim();
    const publisher = String(s.publisher || '').trim();
    const year = yearMatch ? yearMatch[1] : rawYear;

    if (!title && !author && !publisher && !year) return null;
    return { isbn, title, author, publisher, year };
  } catch (_) {
    return null;
  }
}

async function lookupBookHybrid(rawIsbn) {
  const cleanIsbn = String(rawIsbn || '').replace(/[-\s]/g, '').toUpperCase().trim();
  const isbn = convertIsbn10To13(cleanIsbn) || cleanIsbn;
  const merged = { isbn, title: '', author: '', publisher: '', year: '' };
  const sources = [];

  // 1. まずブラウザから直接 openBD に問い合わせ（日本の書籍は0.2秒で確実に取得）
  const openBdBook = await fetchOpenBdDirectly(isbn);
  if (openBdBook) {
    ['title', 'author', 'publisher', 'year'].forEach(field => {
      if (openBdBook[field]) merged[field] = openBdBook[field];
    });
    sources.push('openBD');
  }

  // 1.5 不足があればブラウザから直接 CiNii Books (CORS許可・日本IP) に問い合わせ
  if (!(merged.title && merged.author && merged.publisher && merged.year)) {
    const ciniiItems = await searchCiNiiDirectly({ isbn, count: 1 });
    if (ciniiItems.length > 0) {
      const c = ciniiItems[0];
      let contributed = false;
      ['title', 'author', 'publisher', 'year'].forEach(field => {
        if (!merged[field] && c[field]) {
          merged[field] = c[field];
          contributed = true;
        }
      });
      if (contributed) sources.push('CiNii');
    }
  }

  // 2. 全項目が揃っていなければ GAS 側の複数書誌API（NDL / Google Books / Open Library）で相互補完
  const isComplete = Boolean(merged.title && merged.author && merged.publisher && merged.year);
  if (!isComplete) {
    try {
      const gasRes = await ApiClient.lookupBook(isbn);
      if (gasRes && gasRes.success && gasRes.found && gasRes.book) {
        let contributed = false;
        ['title', 'author', 'publisher', 'year'].forEach(field => {
          if (!merged[field] && gasRes.book[field]) {
            merged[field] = gasRes.book[field];
            contributed = true;
          }
        });
        if (contributed && Array.isArray(gasRes.sources)) {
          gasRes.sources.forEach(src => {
            if (sources.indexOf(src) === -1) sources.push(src);
          });
        }
      }
    } catch (_) {
      // openBD で既に取れている場合はそのまま返す
    }
  }

  const found = Boolean(merged.title || merged.author || merged.publisher || merged.year);
  return { found, book: merged, sources };
}

async function lookupForAddForm(isbn) {
  const banner = document.getElementById('lookupSourceBanner');
  banner.classList.add('hidden');

  setLoading(true, '複数の書誌データベースを相互参照中...');
  try {
    const res = await lookupBookHybrid(isbn);

    if (res.found && res.book) {
      document.getElementById('addIsbn').value = res.book.isbn || isbn;
      if (res.book.title) document.getElementById('addTitle').value = res.book.title;
      if (res.book.author) document.getElementById('addAuthor').value = res.book.author;
      if (res.book.publisher) document.getElementById('addPublisher').value = res.book.publisher;
      if (res.book.year) document.getElementById('addYear').value = res.book.year;

      banner.textContent = `参照元: ${res.sources.join(' + ')}（内容を確認して下の「この内容で登録する」を押してください）`;
      banner.classList.remove('hidden');
      showToast(`書誌情報を取得しました（${res.sources.join(' + ')}）。`, 'success');
    } else {
      banner.textContent = '公開書誌データベースに未登録の書籍です。タイトル等を手入力すれば、下の「この内容で登録する」からそのまま登録できます。';
      banner.classList.remove('hidden');
      showToast('書誌情報が見つかりませんでした。タイトルを手入力して登録できます。', 'warning');
      document.getElementById('addTitle').focus();
    }
  } catch (err) {
    showToast(err.message, 'error');
  } finally {
    setLoading(false);
  }
}

async function handleAddBookSubmit(e) {
  e.preventDefault();
  const bookData = {
    isbn: document.getElementById('addIsbn').value.trim(),
    title: document.getElementById('addTitle').value.trim(),
    author: document.getElementById('addAuthor').value.trim(),
    publisher: document.getElementById('addPublisher').value.trim(),
    year: document.getElementById('addYear').value.trim(),
    genre: document.getElementById('addGenre').value,
    location: document.getElementById('addLocation').value || '未設定',
    status: document.getElementById('addStatus').value || '在庫',
    allowDuplicate: 'false'
  };

  if (!bookData.title) {
    showToast('タイトルを入力してください。', 'warning');
    return;
  }

  await submitAddBook(bookData);
}

async function submitAddBook(bookData) {
  setLoading(true, 'スプレッドシートへ登録中...');
  try {
    const res = await ApiClient.addBook(bookData);
    if (res.success && res.book) {
      state.books.unshift(res.book);
      ensureLocalMasters(res.book.genre, res.book.location);
      refreshAllViews();
      resetAddFormAfterSuccess();
      showToast(`「${res.book.title}」を登録しました（ID: ${res.book.id}）。`, 'success');
      return;
    }

    if (res.duplicate && Array.isArray(res.existingBooks)) {
      openDuplicateModal(bookData, res.existingBooks);
      return;
    }

    showToast(res.message || '登録に失敗しました。', 'error');
  } catch (err) {
    showToast(err.message, 'error');
  } finally {
    setLoading(false);
  }
}

function resetAddFormAfterSuccess() {
  const keepContext = document.getElementById('keepLocationGenre').checked;
  const savedLocation = document.getElementById('addLocation').value;
  const savedGenre = document.getElementById('addGenre').value;

  document.getElementById('addBookForm').reset();
  document.getElementById('lookupSourceBanner').classList.add('hidden');

  if (keepContext) {
    document.getElementById('keepLocationGenre').checked = true;
    document.getElementById('addLocation').value = savedLocation;
    document.getElementById('addGenre').value = savedGenre;
  }
}

function openDuplicateModal(bookData, existingBooks) {
  state.pendingDuplicateBook = bookData;
  const listEl = document.getElementById('duplicateList');
  listEl.innerHTML = existingBooks.map(b => `
    <li>
      <strong>${escapeHtml(b.title)}</strong>（${escapeHtml(b.id || '')}）<br>
      所蔵場所: <strong>${escapeHtml(b.location || '未設定')}</strong> ／
      書籍の種類: <strong>${escapeHtml(b.genre || '未設定')}</strong> ／
      状態: ${escapeHtml(b.status || '在庫')}
    </li>
  `).join('');
  document.getElementById('duplicateModalBackdrop').classList.remove('hidden');
}

function closeDuplicateModal() {
  state.pendingDuplicateBook = null;
  document.getElementById('duplicateModalBackdrop').classList.add('hidden');
}

async function handleConfirmDuplicateAdd() {
  if (!state.pendingDuplicateBook) return;
  const payload = Object.assign({}, state.pendingDuplicateBook, { allowDuplicate: 'true' });
  closeDuplicateModal();
  await submitAddBook(payload);
}

// ============================================================
// 編集・削除・個別補完モーダル
// ============================================================

function openEditModal(bookId) {
  const book = state.books.find(b => b.id === bookId);
  if (!book) return;

  populateMasterSelects();
  document.getElementById('editId').value = book.id || '';
  document.getElementById('editIdDisplay').textContent = book.id || '';
  document.getElementById('editIsbn').value = book.isbn || '';
  document.getElementById('editTitle').value = book.title || '';
  document.getElementById('editAuthor').value = book.author || '';
  document.getElementById('editPublisher').value = book.publisher || '';
  document.getElementById('editYear').value = book.year || '';
  fillSelect('editLocation', state.locations, null, book.location || '未設定');
  fillSelect('editGenre', state.genres, '（未選択）', book.genre || '');
  document.getElementById('editStatus').value = book.status || '在庫';
  document.getElementById('editUpdatedAt').textContent = book.updatedAt ? `最終更新: ${book.updatedAt}` : '';
  document.getElementById('editSourceBanner').classList.add('hidden');

  document.getElementById('editModalBackdrop').classList.remove('hidden');
}

function closeEditModal() {
  document.getElementById('editModalBackdrop').classList.add('hidden');
}

async function handleUpdateBookSubmit(e) {
  e.preventDefault();
  const payload = {
    id: document.getElementById('editId').value,
    isbn: document.getElementById('editIsbn').value.trim(),
    title: document.getElementById('editTitle').value.trim(),
    author: document.getElementById('editAuthor').value.trim(),
    publisher: document.getElementById('editPublisher').value.trim(),
    year: document.getElementById('editYear').value.trim(),
    genre: document.getElementById('editGenre').value,
    location: document.getElementById('editLocation').value || '未設定',
    status: document.getElementById('editStatus').value || '在庫'
  };

  if (!payload.title) {
    showToast('タイトルを入力してください。', 'warning');
    return;
  }

  setLoading(true, '変更を保存中...');
  try {
    const res = await ApiClient.updateBook(payload);
    if (!res.success || !res.book) {
      showToast(res.message || '更新に失敗しました。', 'error');
      return;
    }

    const idx = state.books.findIndex(b => b.id === payload.id);
    if (idx !== -1) state.books[idx] = res.book;
    ensureLocalMasters(res.book.genre, res.book.location);
    refreshAllViews();
    closeEditModal();
    showToast('書籍情報を更新しました。', 'success');
  } catch (err) {
    showToast(err.message, 'error');
  } finally {
    setLoading(false);
  }
}

async function handleDeleteBook() {
  const id = document.getElementById('editId').value;
  const title = document.getElementById('editTitle').value;
  if (!id) return;

  if (!confirm(`「${title}」（ID: ${id}）を削除しますか？\nこの操作は取り消せません。`)) {
    return;
  }

  setLoading(true, '削除中...');
  try {
    const res = await ApiClient.deleteBook(id);
    if (!res.success) {
      showToast(res.message || '削除に失敗しました。', 'error');
      return;
    }

    state.books = state.books.filter(b => b.id !== id);
    refreshAllViews();
    closeEditModal();
    showToast('書籍を削除しました。', 'success');
  } catch (err) {
    showToast(err.message, 'error');
  } finally {
    setLoading(false);
  }
}

async function handleEnrichSingleBook() {
  const isbn = document.getElementById('editIsbn').value.trim();
  if (!isbn) {
    showToast('補完するには ISBN コードが必要です。', 'warning');
    return;
  }

  const banner = document.getElementById('editSourceBanner');
  banner.classList.add('hidden');
  setLoading(true, '複数の書誌データベースから不足情報を検索中...');
  try {
    const res = await lookupBookHybrid(isbn);
    if (!res.found || !res.book) {
      showToast('該当する書誌情報が見つかりませんでした。', 'warning');
      return;
    }

    const filled = [];
    const fields = [
      ['editTitle', 'title', 'タイトル'],
      ['editAuthor', 'author', '著者'],
      ['editPublisher', 'publisher', '出版社'],
      ['editYear', 'year', '出版年']
    ];

    fields.forEach(([elId, key, label]) => {
      const el = document.getElementById(elId);
      if (!el.value.trim() && res.book[key]) {
        el.value = res.book[key];
        filled.push(label);
      }
    });

    if (filled.length > 0) {
      banner.textContent = `補完した項目: ${filled.join('・')}（参照元: ${res.sources.join(' + ')}）。問題なければ「変更を保存」を押してください。`;
      banner.classList.remove('hidden');
      showToast(`${filled.join('・')} を補完しました。`, 'success');
    } else {
      showToast('空欄の項目はすでに埋まっているか、追加情報が見つかりませんでした。');
    }
  } catch (err) {
    showToast(err.message, 'error');
  } finally {
    setLoading(false);
  }
}

// ============================================================
// マスタ管理（書籍の種類＝ジャンル / 所蔵場所）
// ============================================================

function renderMasterLists() {
  renderMasterList('genre', state.genres, 'genreMasterList');
  renderMasterList('location', state.locations, 'locationMasterList');
}

function renderMasterList(type, items, ulId) {
  const ul = document.getElementById(ulId);
  const countMap = {};
  state.books.forEach(b => {
    const key = type === 'genre' ? (b.genre || '') : (b.location || '未設定');
    if (key) countMap[key] = (countMap[key] || 0) + 1;
  });

  if (items.length === 0) {
    ul.innerHTML = '<li class="master-item"><span class="book-id">まだ登録がありません</span></li>';
    return;
  }

  ul.innerHTML = items.map(name => {
    const count = countMap[name] || 0;
    const isProtected = type === 'location' && name === '未設定';
    return `
      <li class="master-item">
        <div class="master-item-name">
          <span>${escapeHtml(name)}</span>
          <span class="master-count">${count}冊</span>
        </div>
        <div class="master-actions">
          <button type="button" class="btn btn-secondary btn-sm" data-rename-type="${type}" data-master-name="${escapeHtml(name)}">名前変更</button>
          ${isProtected ? '' : `<button type="button" class="btn btn-ghost btn-sm" data-delete-type="${type}" data-master-name="${escapeHtml(name)}" data-master-count="${count}">削除</button>`}
        </div>
      </li>
    `;
  }).join('');

  ul.querySelectorAll('[data-rename-type]').forEach(btn => {
    btn.addEventListener('click', () => handleRenameMaster(btn.dataset.renameType, btn.dataset.masterName));
  });
  ul.querySelectorAll('[data-delete-type]').forEach(btn => {
    btn.addEventListener('click', () =>
      requestDeleteMaster(btn.dataset.deleteType, btn.dataset.masterName, Number(btn.dataset.masterCount || 0))
    );
  });
}

async function handleAddMaster(e, type) {
  e.preventDefault();
  const inputId = type === 'genre' ? 'newGenreInput' : 'newLocationInput';
  const input = document.getElementById(inputId);
  const name = input.value.trim();
  if (!name) return;

  setLoading(true, '追加中...');
  try {
    const res = await ApiClient.addMaster(type, name);
    if (!res.success) {
      showToast(res.message || '追加に失敗しました。', 'error');
      return;
    }

    if (type === 'genre') state.genres = res.items;
    else state.locations = res.items;

    input.value = '';
    refreshAllViews();
    showToast(res.message || '追加しました。', 'success');
  } catch (err) {
    showToast(err.message, 'error');
  } finally {
    setLoading(false);
  }
}

async function handleRenameMaster(type, oldName) {
  const label = type === 'genre' ? '書籍の種類（ジャンル）' : '所蔵場所';
  const newName = prompt(`${label}「${oldName}」の新しい名前を入力してください。\n（該当する登録済み書籍も自動で一括変更されます）`, oldName);
  if (newName === null) return;

  const trimmed = newName.trim();
  if (!trimmed || trimmed === oldName) return;

  setLoading(true, '名前を変更中（書籍データも一括更新）...');
  try {
    const res = await ApiClient.renameMaster(type, oldName, trimmed);
    if (!res.success) {
      showToast(res.message || '変更に失敗しました。', 'error');
      return;
    }

    if (type === 'genre') {
      state.genres = res.items;
      state.books.forEach(b => { if (b.genre === oldName) b.genre = trimmed; });
      if (state.filters.genre === oldName) state.filters.genre = trimmed;
    } else {
      state.locations = res.items;
      state.books.forEach(b => { if (b.location === oldName) b.location = trimmed; });
      if (state.filters.location === oldName) state.filters.location = trimmed;
    }

    refreshAllViews();
    showToast(res.message || '名前を変更しました。', 'success');
  } catch (err) {
    showToast(err.message, 'error');
  } finally {
    setLoading(false);
  }
}

async function requestDeleteMaster(type, name, count) {
  if (count === 0) {
    if (!confirm(`「${name}」を削除しますか？`)) return;
    await executeDeleteMaster(type, name, '', true);
    return;
  }

  state.pendingDeleteMaster = { type, name, count };
  const label = type === 'genre' ? '書籍の種類' : '所蔵場所';
  document.getElementById('deleteMasterMessage').textContent =
    `${label}「${name}」は現在 ${count} 冊の書籍に設定されています。削除後の移行先を選んでください。`;

  const candidates = (type === 'genre' ? state.genres : state.locations).filter(item => item !== name);
  const emptyOption = type === 'genre' ? '（空欄にする）' : null;
  const defaultMigrate = type === 'location' ? '未設定' : '';
  fillSelect('deleteMasterMigrateSelect', candidates, emptyOption, defaultMigrate);

  document.getElementById('deleteMasterModalBackdrop').classList.remove('hidden');
}

function closeDeleteMasterModal() {
  state.pendingDeleteMaster = null;
  document.getElementById('deleteMasterModalBackdrop').classList.add('hidden');
}

async function handleConfirmDeleteMaster() {
  if (!state.pendingDeleteMaster) return;
  const { type, name } = state.pendingDeleteMaster;
  const migrateTo = document.getElementById('deleteMasterMigrateSelect').value;
  closeDeleteMasterModal();
  await executeDeleteMaster(type, name, migrateTo, true);
}

async function executeDeleteMaster(type, name, migrateTo, force) {
  setLoading(true, '削除処理中...');
  try {
    const res = await ApiClient.deleteMaster(type, name, migrateTo, force);
    if (!res.success) {
      showToast(res.message || '削除に失敗しました。', 'error');
      return;
    }

    const replacement = migrateTo || (type === 'location' ? '未設定' : '');
    if (type === 'genre') {
      state.genres = res.items;
      state.books.forEach(b => { if (b.genre === name) b.genre = replacement; });
      if (state.filters.genre === name) state.filters.genre = '';
    } else {
      state.locations = res.items;
      state.books.forEach(b => { if (b.location === name) b.location = replacement; });
      if (state.filters.location === name) state.filters.location = '';
    }

    refreshAllViews();
    showToast(res.message || '削除しました。', 'success');
  } catch (err) {
    showToast(err.message, 'error');
  } finally {
    setLoading(false);
  }
}

// ============================================================
// 設定・既存データ一括補完
// ============================================================

function renderSettingsInfo() {
  // 有効な書誌ソース表示
  const sourceList = [
    ['openBD', state.sourcesEnabled.openBD !== false],
    ['国立国会図書館 (NDL)', state.sourcesEnabled.ndl !== false],
    ['CiNii Books', Boolean(state.sourcesEnabled.cinii)],
    ['Google Books', state.sourcesEnabled.googleBooks !== false],
    ['Open Library', state.sourcesEnabled.openLibrary !== false]
  ];
  document.getElementById('enabledSourcesBadges').innerHTML = sourceList
    .map(([name, active]) =>
      `<span class="badge ${active ? 'badge-status-in' : 'badge-source'}">${escapeHtml(name)}: ${active ? '有効' : '未設定'}</span>`
    )
    .join('');

  // 不足書誌情報の件数を算出
  const allowTitleAuthor = document.getElementById('enrichAllowTitleAuthor')?.checked || false;
  const missingWithIsbn = state.books.filter(b =>
    b.isbn && (!b.title || !b.author || !b.publisher || !b.year)
  ).length;
  const missingWithoutIsbn = state.books.filter(b =>
    !b.isbn && b.title && b.author && (!b.publisher || !b.year || !b.isbn)
  ).length;
  const totalTargets = allowTitleAuthor ? (missingWithIsbn + missingWithoutIsbn) : missingWithIsbn;

  document.getElementById('missingMetadataSummary').textContent = allowTitleAuthor
    ? `補完候補: ${totalTargets} 冊（ISBNあり不足: ${missingWithIsbn} 冊 ／ ISBNなし［タイトル＋著者あり］: ${missingWithoutIsbn} 冊）`
    : `補完候補: ${missingWithIsbn} 冊（ISBNがあり「タイトル・著者・出版社・出版年」のいずれかが空欄の書籍。他にISBNなし［タイトル＋著者あり］が ${missingWithoutIsbn} 冊あります）`;

  if (!state.enrichRunning) {
    document.getElementById('runEnrichAutoBtn').disabled = totalTargets === 0;
    document.getElementById('runEnrichBatchBtn').disabled = totalTargets === 0;
  }
}

function handleStopEnrich() {
  if (!state.enrichRunning) return;
  state.enrichStopRequested = true;
  const stopBtn = document.getElementById('stopEnrichBtn');
  stopBtn.disabled = true;
  stopBtn.textContent = '停止中...';
  showToast('現在処理中の1冊が完了次第、安全に停止します。');
}

function getEnrichTargetBooks(allowTitleAuthor) {
  return state.books.filter(b => {
    if (!b.id || state.enrichAttemptedIds.has(b.id)) return false;
    const hasIsbn = Boolean(b.isbn);
    if (hasIsbn) {
      return !b.title || !b.author || !b.publisher || !b.year;
    }
    if (allowTitleAuthor && b.title && b.author) {
      return !b.isbn || !b.publisher || !b.year;
    }
    return false;
  });
}

function isHighConfidenceFrontendMatch(book, candidate) {
  if (!candidate || !candidate.title) return false;
  const cleanMatch = (s) => normalizeSearchText(s).replace(/[\s:：・\-―—.,、。()（）「」『』《》\[\]\/／]+/g, '');
  const rFull = cleanMatch(book.title);
  const rShort = cleanMatch(stripSubtitle(book.title));
  const cFull = cleanMatch(candidate.title);
  const cShort = cleanMatch(stripSubtitle(candidate.title));

  const titleOk = [rFull, rShort].filter(Boolean).some(a =>
    [cFull, cShort].filter(Boolean).some(b =>
      a === b || (a.length >= 4 && (b.includes(a) || a.includes(b)))
    )
  );
  if (!titleOk) return false;

  const rAuth = cleanMatch(book.author);
  const cAuth = cleanMatch(candidate.author);
  if (!rAuth || !cAuth) return false;
  const prefix = rAuth.slice(0, Math.min(rAuth.length, 2));
  return cAuth.includes(rAuth) || rAuth.includes(cAuth) || (prefix.length >= 2 && cAuth.includes(prefix));
}

function sleepMs(ms) {
  return new Promise(resolve => setTimeout(resolve, ms));
}

/**
 * ブラウザ主導ハイブリッド一括補完（openBD 一括取得 + ブラウザ直接 CiNii + GAS フォールバック）
 * continuous=true の場合は 15 件ずつ自動で全候補を連続実行（「停止」ボタンでいつでも安全停止可）。
 */
async function runEnrichProcess(continuous) {
  if (state.enrichRunning) return;

  const allowTitleAuthor = document.getElementById('enrichAllowTitleAuthor')?.checked || false;
  let initialTargets = getEnrichTargetBooks(allowTitleAuthor);

  // 全件1周し終わっていたら確認済みセットをリセットして最初からやり直す
  if (initialTargets.length === 0 && state.enrichAttemptedIds.size > 0) {
    state.enrichAttemptedIds.clear();
    initialTargets = getEnrichTargetBooks(allowTitleAuthor);
  }

  if (initialTargets.length === 0) {
    showToast('補完対象の書籍はありません。');
    return;
  }

  state.enrichRunning = true;
  state.enrichStopRequested = false;

  const autoBtn = document.getElementById('runEnrichAutoBtn');
  const batchBtn = document.getElementById('runEnrichBatchBtn');
  const stopBtn = document.getElementById('stopEnrichBtn');
  const allowChk = document.getElementById('enrichAllowTitleAuthor');
  const progressWrap = document.getElementById('enrichProgressWrap');
  const progressBar = document.getElementById('enrichProgressBar');
  const progressText = document.getElementById('enrichProgressText');
  const logBox = document.getElementById('enrichLogBox');

  autoBtn.disabled = true;
  batchBtn.disabled = true;
  allowChk.disabled = true;
  stopBtn.classList.remove('hidden');
  stopBtn.disabled = false;
  stopBtn.textContent = '⏹ 停止';
  progressWrap.classList.remove('hidden');
  logBox.classList.remove('hidden');

  const totalAtStart = continuous ? initialTargets.length : Math.min(initialTargets.length, 15);
  let totalProcessed = 0;
  let totalUpdated = 0;
  let batchNumber = 0;

  const prependLog = (html) => {
    logBox.innerHTML = `<div class="enrich-log-item">${html}</div>` + logBox.innerHTML;
  };

  try {
    while (!state.enrichStopRequested) {
      const remainingTargets = getEnrichTargetBooks(allowTitleAuthor);
      if (remainingTargets.length === 0) break;

      batchNumber += 1;
      const batch = remainingTargets.slice(0, 15);
      progressText.textContent = `バッチ ${batchNumber}: openBD で最大 ${batch.length} 冊を一括照会中...`;

      // 1. openBD を1回のバッチリクエストで一括取得（超高速・日本の書籍に強い）
      const batchIsbns = batch.map(b => b.isbn).filter(Boolean);
      const openBdMap = await fetchOpenBdBatchDirectly(batchIsbns);

      for (let i = 0; i < batch.length; i++) {
        if (state.enrichStopRequested) break;

        const book = batch[i];
        totalProcessed += 1;
        const pct = Math.min(100, Math.round((totalProcessed / Math.max(totalAtStart, totalProcessed)) * 100));
        progressBar.style.width = `${pct}%`;
        progressText.textContent = `${continuous ? '自動連続補完中' : '15件補完中'}: ${totalProcessed} / ${totalAtStart} 冊処理中（補完成功: ${totalUpdated} 冊） — 「${book.title || book.isbn}」`;

        const isbn13 = convertIsbn10To13(book.isbn);
        const foundData = { isbn: '', title: '', author: '', publisher: '', year: '' };
        const usedSources = [];

        const mergeSource = (srcData, srcName) => {
          if (!srcData) return;
          let contributed = false;
          ['isbn', 'title', 'author', 'publisher', 'year'].forEach(key => {
            if (!book[key] && !foundData[key] && srcData[key]) {
              foundData[key] = srcData[key];
              contributed = true;
            }
          });
          if (contributed && usedSources.indexOf(srcName) === -1) {
            usedSources.push(srcName);
          }
        };

        const stillMissingNeeded = () =>
          (!book.title && !foundData.title) ||
          (!book.author && !foundData.author) ||
          (!book.publisher && !foundData.publisher) ||
          (!book.year && !foundData.year);

        if (isbn13) {
          // ① openBD バッチ結果
          if (openBdMap.has(isbn13)) {
            mergeSource(openBdMap.get(isbn13), 'openBD');
          }
          // ② ブラウザ直接 CiNii Books (ISBN)
          if (stillMissingNeeded()) {
            const ciniiByIsbn = await searchCiNiiDirectly({ isbn: isbn13, count: 1 });
            if (ciniiByIsbn.length > 0) {
              mergeSource(ciniiByIsbn[0], 'CiNii');
            }
          }
          // ③ GAS 側フォールバック（NDL SRU / Google Books / Open Library）
          if (stillMissingNeeded()) {
            try {
              const gasRes = await ApiClient.lookupBook(isbn13);
              if (gasRes && gasRes.success && gasRes.found && gasRes.book) {
                mergeSource(gasRes.book, (gasRes.sources || ['GAS']).join('+'));
              }
            } catch (_) {
              // ignore single book GAS error
            }
          }
        }

        // ④ ISBN なし（または非ISBN/ASINで空振り）かつタイトル＋著者あり → CiNii 直接検索
        if (allowTitleAuthor && book.title && book.author && (stillMissingNeeded() || !book.isbn)) {
          const cleanT = stripSubtitle(book.title) || book.title;
          const variants = buildKanjiVariants(cleanT).slice(0, 2);
          for (let vIdx = 0; vIdx < variants.length; vIdx++) {
            const ciniiList = await searchCiNiiDirectly({ title: variants[vIdx], count: 5 });
            const matched = ciniiList.find(c => isHighConfidenceFrontendMatch(book, c));
            if (matched) {
              mergeSource(matched, 'CiNii');
              break;
            }
          }
        }

        // 空欄項目が1つでも埋まればスプレッドシートへ保存
        const filledFields = [];
        const nextPayload = Object.assign({}, book);
        const fieldDefs = [
          ['isbn', 'ISBN'],
          ['title', 'タイトル'],
          ['author', '著者'],
          ['publisher', '出版社'],
          ['year', '出版年']
        ];
        fieldDefs.forEach(([key, label]) => {
          if (!String(book[key] || '').trim() && foundData[key]) {
            nextPayload[key] = foundData[key];
            filledFields.push(label);
          }
        });

        state.enrichAttemptedIds.add(book.id);

        if (filledFields.length > 0) {
          try {
            const saveRes = await ApiClient.updateBook(nextPayload);
            if (saveRes && saveRes.success && saveRes.book) {
              const idx = state.books.findIndex(b => b.id === book.id);
              if (idx !== -1) state.books[idx] = saveRes.book;
              totalUpdated += 1;
              prependLog(
                `<span style="color:#15803d;font-weight:700;">✓ 補完</span> 「${escapeHtml(saveRes.book.title)}」→ <strong>${escapeHtml(filledFields.join('・'))}</strong> [${escapeHtml(usedSources.join(' + '))}]`
              );
            } else {
              prependLog(`<span style="color:#b91c1c;">× 保存失敗</span> 「${escapeHtml(book.title)}」: ${escapeHtml(saveRes?.message || 'エラー')}`);
            }
          } catch (saveErr) {
            prependLog(`<span style="color:#b91c1c;">× 通信エラー</span> 「${escapeHtml(book.title)}」: ${escapeHtml(saveErr.message)}`);
          }
        } else {
          prependLog(`<span style="color:#64748b;">− 補完なし</span> 「${escapeHtml(book.title || book.isbn)}」`);
        }

        await sleepMs(150);
      }

      if (!continuous) break;
      // 15件ごとに短い休憩を挟んでAPI負荷を軽減
      if (!state.enrichStopRequested) {
        await sleepMs(400);
      }
    }

    const stopped = state.enrichStopRequested;
    const remainingAfter = getEnrichTargetBooks(allowTitleAuthor).length;
    progressBar.style.width = stopped ? progressBar.style.width : '100%';
    progressText.textContent = stopped
      ? `停止しました：${totalProcessed} 冊確認 ／ ${totalUpdated} 冊補完（未確認残り: ${remainingAfter} 冊）`
      : `完了しました：${totalProcessed} 冊確認 ／ ${totalUpdated} 冊補完（未確認残り: ${remainingAfter} 冊）`;

    prependLog(`<strong>${escapeHtml(progressText.textContent)}</strong>`);
    refreshAllViews();
    showToast(progressText.textContent, totalUpdated > 0 ? 'success' : 'info');
  } catch (err) {
    showToast(`補完中にエラーが発生しました: ${err.message}`, 'error');
  } finally {
    state.enrichRunning = false;
    state.enrichStopRequested = false;
    stopBtn.classList.add('hidden');
    allowChk.disabled = false;
    renderSettingsInfo();
  }
}

// ============================================================
// ブクログ (Booklog) CSV 一括取り込み
// ============================================================

async function handleBooklogFileSelect(e) {
  const file = e.target.files && e.target.files[0];
  if (!file) {
    clearBooklogImportState();
    return;
  }

  setLoading(true, 'CSV ファイルを解析中...');
  try {
    const { text, encoding } = await decodeCsvFile(file);
    const rows = parseCsvText(text);
    const parsed = extractBooklogEntries(rows);

    if (parsed.entries.length === 0) {
      clearBooklogImportState();
      showToast('取り込み可能な書籍データが見つかりませんでした。ブクログの「データのエクスポート」から取得した CSV かご確認ください。', 'warning');
      return;
    }

    state.booklogRawEntries = parsed.entries;
    state.booklogFileInfo = {
      name: file.name,
      encoding,
      format: parsed.format,
      totalRows: parsed.totalRawRows,
      validCount: parsed.entries.length
    };

    document.getElementById('booklogImportLog').classList.add('hidden');
    document.getElementById('booklogImportLog').innerHTML = '';
    refreshBooklogPreview();
    showToast(`${parsed.entries.length} 件の書籍データを読み込みました。プレビューを確認してください。`, 'success');
  } catch (err) {
    clearBooklogImportState();
    showToast(`CSV の読み込みに失敗しました: ${err.message}`, 'error');
  } finally {
    setLoading(false);
  }
}

function getBooklogOptions() {
  return {
    defaultLocation: document.getElementById('booklogDefaultLocation').value || '未設定',
    duplicatePolicy: document.getElementById('booklogDuplicatePolicy').value || 'skip',
    importCategoryAsGenre: document.getElementById('booklogImportCategory').checked,
    excludeWantToRead: document.getElementById('booklogExcludeWantToRead').checked
  };
}

function refreshBooklogPreview() {
  const previewArea = document.getElementById('booklogPreviewArea');
  if (!state.booklogRawEntries.length || !state.booklogFileInfo) {
    previewArea.classList.add('hidden');
    return;
  }

  const options = getBooklogOptions();
  const plan = buildImportPlan(state.booklogRawEntries, state.books, options);
  state.booklogPlan = plan;

  const info = state.booklogFileInfo;
  document.getElementById('booklogFileMeta').textContent =
    `ファイル: ${info.name}（文字コード: ${info.encoding} ／ 有効データ: ${info.validCount} 冊）`;

  const dupLabel = options.duplicatePolicy === 'skip' ? '重複スキップ' : '重複（2冊目登録）';
  document.getElementById('booklogSummaryBadges').innerHTML = [
    `<span class="badge badge-status-in">取り込み対象: ${plan.toImport.length} 冊</span>`,
    `<span class="badge badge-location-unset">${dupLabel}: ${plan.duplicates.length} 冊</span>`,
    `<span class="badge badge-source">除外（読みたい）: ${plan.excluded.length} 冊</span>`
  ].join('');

  const previewSlice = plan.toImport.slice(0, 20);
  const tbody = document.getElementById('booklogPreviewBody');
  if (previewSlice.length === 0) {
    tbody.innerHTML = '<tr><td colspan="5" style="text-align:center; color:#64748b;">取り込み対象の書籍がありません（すべて重複または除外済み）。</td></tr>';
  } else {
    tbody.innerHTML = previewSlice.map(b => `
      <tr>
        <td>
          <strong>${escapeHtml(b.title)}</strong>
          ${b._isDuplicate ? ' <span class="badge badge-location-unset">2冊目</span>' : ''}
          <br><span class="book-id">${escapeHtml(b.isbn || 'ISBNなし')}</span>
        </td>
        <td>${escapeHtml(b.author || '')}</td>
        <td>${escapeHtml(b.publisher || '')}${b.year ? `<br><span class="book-id">${escapeHtml(b.year)}年</span>` : ''}</td>
        <td>${b.genre ? `<span class="badge badge-genre">${escapeHtml(b.genre)}</span>` : '<span class="book-id">-</span>'}</td>
        <td><span class="badge ${b.location === '未設定' ? 'badge-location-unset' : 'badge-location'}">${escapeHtml(b.location)}</span></td>
      </tr>
    `).join('');
  }

  document.getElementById('booklogPreviewNote').textContent =
    plan.toImport.length > 20
      ? `取り込み対象 ${plan.toImport.length} 冊のうち先頭 20 冊を表示しています。`
      : '';

  const runBtn = document.getElementById('runBooklogImportBtn');
  runBtn.disabled = plan.toImport.length === 0;
  runBtn.textContent = plan.toImport.length > 0
    ? `${plan.toImport.length} 冊を取り込む`
    : '取り込み対象がありません';

  previewArea.classList.remove('hidden');
}

function clearBooklogImportState() {
  state.booklogRawEntries = [];
  state.booklogFileInfo = null;
  state.booklogPlan = null;
  const fileInput = document.getElementById('booklogCsvFile');
  if (fileInput) fileInput.value = '';
  document.getElementById('booklogPreviewArea').classList.add('hidden');
  document.getElementById('booklogProgressWrap').classList.add('hidden');
}

async function handleRunBooklogImport() {
  if (!state.booklogPlan || state.booklogPlan.toImport.length === 0) return;

  const options = getBooklogOptions();
  const items = state.booklogPlan.toImport.map(b => ({
    isbn: b.isbn,
    title: b.title,
    author: b.author,
    publisher: b.publisher,
    year: b.year,
    genre: b.genre,
    location: b.location,
    status: b.status
  }));

  if (!confirm(`ブクログから ${items.length} 冊をスプレッドシートへ取り込みます。よろしいですか？`)) {
    return;
  }

  const runBtn = document.getElementById('runBooklogImportBtn');
  const clearBtn = document.getElementById('clearBooklogBtn');
  const progressWrap = document.getElementById('booklogProgressWrap');
  const progressBar = document.getElementById('booklogProgressBar');
  const progressText = document.getElementById('booklogProgressText');
  const logBox = document.getElementById('booklogImportLog');

  runBtn.disabled = true;
  clearBtn.disabled = true;
  progressWrap.classList.remove('hidden');
  logBox.classList.remove('hidden');
  logBox.innerHTML = '';

  let totalAdded = 0;
  let totalSkipped = 0;
  const totalChunks = Math.ceil(items.length / BOOKLOG_CHUNK_SIZE);

  try {
    for (let i = 0; i < totalChunks; i++) {
      const start = i * BOOKLOG_CHUNK_SIZE;
      const chunk = items.slice(start, start + BOOKLOG_CHUNK_SIZE);
      const processedBefore = start;
      const percent = Math.round((processedBefore / items.length) * 100);
      progressBar.style.width = `${percent}%`;
      progressText.textContent = `取り込み中... (${i + 1} / ${totalChunks} 回目：${start + 1}〜${start + chunk.length} 件目 / 全 ${items.length} 件)`;

      const res = await ApiClient.bulkAddBooks(chunk, options.duplicatePolicy);
      if (!res.success) {
        logBox.innerHTML += `<div class="enrich-log-item" style="color:#b91c1c;"><strong>エラー（${i + 1}回目）:</strong> ${escapeHtml(res.message || '取り込みに失敗しました')}</div>`;
        showToast(res.message || '取り込み中にエラーが発生しました。', 'error');
        break;
      }

      totalAdded += Number(res.addedCount || 0);
      totalSkipped += Number(res.skippedCount || 0);
      logBox.innerHTML += `<div class="enrich-log-item">${i + 1} / ${totalChunks} 回目完了：登録 ${res.addedCount || 0} 冊（スキップ ${res.skippedCount || 0} 冊）</div>`;
    }

    progressBar.style.width = '100%';
    progressText.textContent = `取り込み完了！合計 ${totalAdded} 冊を登録しました（スキップ ${totalSkipped} 冊）。`;
    logBox.innerHTML = `<div class="enrich-log-item"><strong>取り込み完了：合計 ${totalAdded} 冊登録 ／ ${totalSkipped} 冊スキップ</strong></div>` + logBox.innerHTML;

    await loadInitialData(false);
    refreshBooklogPreview();
    showToast(`ブクログから ${totalAdded} 冊を取り込みました！`, 'success');
  } catch (err) {
    logBox.innerHTML += `<div class="enrich-log-item" style="color:#b91c1c;"><strong>通信エラー:</strong> ${escapeHtml(err.message)}</div>`;
    showToast(`取り込み中にエラーが発生しました: ${err.message}`, 'error');
  } finally {
    runBtn.disabled = false;
    clearBtn.disabled = false;
  }
}

// ============================================================
// タイトル・著者からの書誌候補検索 & 外部サイト確認
// ============================================================

async function openCandidateSearch(mode) {
  const prefix = mode === 'edit' ? 'edit' : 'add';
  const title = document.getElementById(`${prefix}Title`).value.trim();
  const author = document.getElementById(`${prefix}Author`).value.trim();
  const publisher = document.getElementById(`${prefix}Publisher`).value.trim();

  if (!title && !author && !publisher) {
    showToast('検索するにはタイトル・著者・出版社のいずれかを入力してください。', 'warning');
    return;
  }

  state.candidateModalMode = mode;
  document.getElementById('candidateRetryTitle').value = title;
  document.getElementById('candidateRetryAuthor').value = author;
  await executeCandidateSearch({ title, author, publisher });
}

async function handleCandidateRetrySubmit(e) {
  e.preventDefault();
  const title = document.getElementById('candidateRetryTitle').value.trim();
  const author = document.getElementById('candidateRetryAuthor').value.trim();
  if (!title && !author) {
    showToast('検索するタイトルまたは著者を入力してください。', 'warning');
    return;
  }
  await executeCandidateSearch({ title, author, publisher: '' });
}

async function executeCandidateSearch(query) {
  setLoading(true, 'CiNii（直接）・NDL・Google Books・Open Library を横断検索中...');
  try {
    const rawTitle = String(query.title || '').trim();
    const rawAuthor = String(query.author || '').trim();
    const cleanTitle = stripSubtitle(rawTitle) || rawTitle;
    const titleVariants = buildKanjiVariants(cleanTitle);

    // 1. ブラウザから直接 CiNii Books を並列検索（日本IPのため高速・安定）
    const directCiNiiPromises = [];
    if (cleanTitle) {
      directCiNiiPromises.push(searchCiNiiDirectly({ title: cleanTitle, count: 8 }));
      titleVariants.slice(1, 3).forEach(v => {
        directCiNiiPromises.push(searchCiNiiDirectly({ title: v, count: 6 }));
      });
    } else if (rawAuthor) {
      directCiNiiPromises.push(searchCiNiiDirectly({ author: rawAuthor, count: 8 }));
    }

    // 2. 同時に GAS 側の複数ソース検索（NDL / Google Books / Open Library / CiNii）も並列実行
    const [directLists, gasRes] = await Promise.all([
      Promise.all(directCiNiiPromises),
      ApiClient.searchBooks(query).catch(() => ({ success: false, candidates: [], sources: [] }))
    ]);

    const combined = [];
    const sourcesSet = new Set();

    directLists.forEach(list => {
      list.forEach(item => {
        combined.push(item);
        sourcesSet.add('CiNii');
      });
    });

    if (gasRes && gasRes.success && Array.isArray(gasRes.candidates)) {
      gasRes.candidates.forEach(item => combined.push(item));
      (gasRes.sources || []).forEach(s => sourcesSet.add(s));
    }

    const merged = mergeFrontendCandidates(combined, cleanTitle, rawAuthor);
    const variants = Array.from(new Set([...titleVariants, ...(gasRes?.searchedVariants || [])])).filter(Boolean);

    state.candidateResults = merged;
    renderCandidateModal(
      merged,
      query,
      Array.from(sourcesSet),
      variants
    );
    document.getElementById('candidateModalBackdrop').classList.remove('hidden');
  } catch (err) {
    showToast(err.message, 'error');
  } finally {
    setLoading(false);
  }
}

function mergeFrontendCandidates(items, cleanTitle, rawAuthor) {
  const byKey = new Map();
  const list = [];

  items.forEach(item => {
    if (!item || !item.title) return;
    const normIsbn = String(item.isbn || '').replace(/[-\s]/g, '').toUpperCase().trim();
    const normT = normalizeSearchText(item.title);
    const normP = normalizeSearchText(item.publisher);
    const key = normIsbn ? `isbn:${normIsbn}` : `tp:${normT}|${normP}`;

    if (!byKey.has(key)) {
      const entry = {
        isbn: normIsbn,
        title: item.title || '',
        author: item.author || '',
        publisher: item.publisher || '',
        year: item.year || '',
        sources: Array.isArray(item.sources) ? [...item.sources] : []
      };
      byKey.set(key, entry);
      list.push(entry);
    } else {
      const target = byKey.get(key);
      if (!target.isbn && normIsbn) target.isbn = normIsbn;
      if (!target.author && item.author) target.author = item.author;
      if (!target.publisher && item.publisher) target.publisher = item.publisher;
      if (!target.year && item.year) target.year = item.year;
      (item.sources || []).forEach(s => {
        if (target.sources.indexOf(s) === -1) target.sources.push(s);
      });
    }
  });

  const qT = normalizeSearchText(cleanTitle).replace(/[\s:：・\-―—.,、。()（）「」『』《》\[\]\/／]+/g, '');
  const qA = normalizeSearchText(rawAuthor).replace(/[\s,、・]+/g, '');

  list.forEach(c => {
    let score = 0;
    const cT = normalizeSearchText(c.title).replace(/[\s:：・\-―—.,、。()（）「」『』《》\[\]\/／]+/g, '');
    const cA = normalizeSearchText(c.author).replace(/[\s,、・]+/g, '');
    if (qT && cT) {
      if (cT === qT) score += 60;
      else if (cT.includes(qT) || qT.includes(cT)) score += 40;
    }
    if (qA && cA) {
      const prefix = qA.slice(0, 2);
      if (cA.includes(qA) || qA.includes(cA)) score += 30;
      else if (prefix.length >= 2 && cA.includes(prefix)) score += 18;
    }
    if (c.isbn) score += 6;
    if (c.publisher) score += 4;
    if (c.year) score += 2;
    score += c.sources.length * 4;
    c._score = score;
  });

  list.sort((a, b) => b._score - a._score);
  return list.slice(0, 20);
}

function renderCandidateModal(candidates, query, sources, searchedVariants) {
  const queryParts = [];
  if (query.title) queryParts.push(`タイトル:「${query.title}」`);
  if (query.author) queryParts.push(`著者:「${query.author}」`);
  if (query.publisher) queryParts.push(`出版社:「${query.publisher}」`);

  const variantNote = searchedVariants.length > 1
    ? ` ／ 異体字変換でも検索: ${searchedVariants.join('・')}`
    : '';

  document.getElementById('candidateSearchSummary').textContent = candidates.length > 0
    ? `${queryParts.join(' ／ ')} で ${candidates.length} 件の候補が見つかりました（参照元: ${sources.join(' + ')}${variantNote}）。該当する書籍を選択してください。`
    : `${queryParts.join(' ／ ')} で候補が見つかりませんでした${variantNote}。上の検索欄で語句を短くして再検索するか、下の外部サイトボタンでご確認ください。`;

  const modeBox = document.getElementById('candidateApplyModeBox');
  const isEdit = state.candidateModalMode === 'edit';
  modeBox.classList.toggle('hidden', !isEdit || candidates.length === 0);
  if (isEdit) {
    const defaultRadio = modeBox.querySelector('input[value="fillEmpty"]');
    if (defaultRadio) defaultRadio.checked = true;
  }

  const listEl = document.getElementById('candidateList');
  if (candidates.length === 0) {
    listEl.innerHTML = '<div class="empty-state">該当する書誌候補がありませんでした。副題を削ったり、著者を空欄にして「再検索」をお試しください。</div>';
    return;
  }

  listEl.innerHTML = candidates.map((c, idx) => `
    <div class="candidate-item">
      <div class="candidate-info">
        <div class="candidate-title">${escapeHtml(c.title || '（無題）')}</div>
        <div class="candidate-meta">
          ${c.author ? `<span>著者: ${escapeHtml(c.author)}</span>` : ''}
          ${c.publisher ? `<span>出版社: ${escapeHtml(c.publisher)}</span>` : ''}
          ${c.year ? `<span>${escapeHtml(c.year)}年</span>` : ''}
          ${c.isbn ? `<span>ISBN: ${escapeHtml(c.isbn)}</span>` : '<span>ISBNなし</span>'}
        </div>
        <div class="badges" style="margin-top:6px;">
          ${(c.sources || []).map(s => `<span class="badge badge-source">${escapeHtml(s)}</span>`).join('')}
        </div>
      </div>
      <button type="button" class="btn btn-primary btn-sm" data-candidate-idx="${idx}">この本を反映</button>
    </div>
  `).join('');

  listEl.querySelectorAll('[data-candidate-idx]').forEach(btn => {
    btn.addEventListener('click', () => applySelectedCandidate(Number(btn.dataset.candidateIdx)));
  });
}

function applySelectedCandidate(index) {
  const candidate = state.candidateResults[index];
  if (!candidate) return;

  const isEdit = state.candidateModalMode === 'edit';
  const prefix = isEdit ? 'edit' : 'add';
  const modeRadio = document.querySelector('input[name="candidateApplyMode"]:checked');
  const fillEmptyOnly = isEdit ? (!modeRadio || modeRadio.value === 'fillEmpty') : false;

  const fields = [
    [`${prefix}Isbn`, 'isbn', 'ISBN'],
    [`${prefix}Title`, 'title', 'タイトル'],
    [`${prefix}Author`, 'author', '著者'],
    [`${prefix}Publisher`, 'publisher', '出版社'],
    [`${prefix}Year`, 'year', '出版年']
  ];

  const updatedLabels = [];
  fields.forEach(([elId, key, label]) => {
    const el = document.getElementById(elId);
    const val = candidate[key] || '';
    if (!el || !val) return;
    if (fillEmptyOnly && el.value.trim()) return;
    el.value = val;
    updatedLabels.push(label);
  });

  const bannerId = isEdit ? 'editSourceBanner' : 'lookupSourceBanner';
  const banner = document.getElementById(bannerId);
  if (banner) {
    banner.textContent = updatedLabels.length > 0
      ? `反映した項目: ${updatedLabels.join('・')}（参照元: ${(candidate.sources || []).join(' + ')}）`
      : '空欄の項目はすでに埋まっていたため変更しませんでした。';
    banner.classList.remove('hidden');
  }

  closeCandidateModal();
  if (updatedLabels.length > 0) {
    showToast(`${updatedLabels.join('・')} を反映しました。`, 'success');
  } else {
    showToast('空欄の項目がなかったため変更しませんでした。');
  }
}

function closeCandidateModal() {
  document.getElementById('candidateModalBackdrop').classList.add('hidden');
}

function openExternalBookSearch(site, mode) {
  let isbn = '';
  let title = '';
  let author = '';

  if (mode === 'candidate') {
    title = document.getElementById('candidateRetryTitle').value.trim();
    author = document.getElementById('candidateRetryAuthor').value.trim();
  } else {
    const prefix = mode === 'edit' ? 'edit' : 'add';
    isbn = document.getElementById(`${prefix}Isbn`).value.trim();
    title = document.getElementById(`${prefix}Title`).value.trim();
    author = document.getElementById(`${prefix}Author`).value.trim();
  }

  const query = isbn || [title, author].filter(Boolean).join(' ');
  if (!query) {
    showToast('検索する ISBN またはタイトル・著者を入力してください。', 'warning');
    return;
  }

  const encoded = encodeURIComponent(query);
  let url = '';
  if (site === 'douban') {
    url = `https://search.douban.com/book/subject_search?search_text=${encoded}`;
  } else if (site === 'cinii') {
    url = `https://ci.nii.ac.jp/books/search?q=${encoded}`;
  } else if (site === 'worldcat') {
    url = `https://search.worldcat.org/search?q=${encoded}`;
  }

  if (url) {
    window.open(url, '_blank', 'noopener,noreferrer');
  }
}

// ============================================================
// 外部サイト（豆瓣・CiNii等）URL / テキスト貼り付け自動取り込み
// ============================================================

async function handlePasteAndExternalImport(mode) {
  const inputId = mode === 'edit' ? 'externalImportEditInput' : 'externalImportAddInput';
  if (!navigator.clipboard || typeof navigator.clipboard.readText !== 'function') {
    showToast('このブラウザではクリップボード自動読み取りが利用できません。入力欄へ直接貼り付けて「取り込む」を押してください。', 'warning');
    document.getElementById(inputId).focus();
    return;
  }

  try {
    const clipText = await navigator.clipboard.readText();
    if (!clipText || !clipText.trim()) {
      showToast('クリップボードが空です。豆瓣などの URL または書誌テキストをコピーしてから押してください。', 'warning');
      return;
    }
    document.getElementById(inputId).value = clipText;
    await handleExternalImport(mode, clipText);
  } catch (_) {
    showToast('クリップボードへのアクセスが拒否されました。入力欄へ手動で貼り付けて「取り込む」を押してください。', 'warning');
    document.getElementById(inputId).focus();
  }
}

async function handleExternalImport(mode, overrideText = null) {
  const isEdit = mode === 'edit';
  const inputId = isEdit ? 'externalImportEditInput' : 'externalImportAddInput';
  const bannerId = isEdit ? 'editSourceBanner' : 'lookupSourceBanner';
  const inputEl = document.getElementById(inputId);
  const rawText = (overrideText !== null ? overrideText : inputEl.value).trim();

  if (!rawText) {
    showToast('豆瓣・CiNii の URL、またはページ上の書誌テキストを貼り付けてください。', 'warning');
    return;
  }

  const fillEmptyOnly = isEdit
    ? Boolean(document.getElementById('externalEditFillEmptyOnly')?.checked)
    : false;

  let book = null;
  let sourceLabel = '';

  if (isHttpUrl(rawText)) {
    // 1. CiNii Books URL はブラウザから直接 JSON-LD を高速・確実に取得 (CORS許可)
    if (/ci\.nii\.ac\.jp\/ncid\/[A-Za-z0-9]+/i.test(rawText)) {
      setLoading(true, 'CiNii Books から書誌情報を取得中...');
      try {
        const directBook = await fetchCiNiiFromUrlDirectly(rawText);
        if (directBook) {
          book = directBook;
          sourceLabel = directBook.source || 'CiNii Books URL';
        }
      } catch (err) {
        showToast(err.message, 'error');
        return;
      } finally {
        setLoading(false);
      }
    } else if (/douban\.com\/subject\/\d+/i.test(rawText)) {
      // 豆瓣は外部サーバーからの直接アクセスを制限しているため、テキスト貼り付け/ブックマークレットへ明確に案内
      const msg = '豆瓣読書は外部サーバーからの URL 直接取得を制限しているため、豆瓣ページ上の「タイトル〜ISBN」をコピーしてこの欄に貼り付けるか、データ管理タブの「豆瓣ワンクリック抽出ブックマークレット」をお使いください（0.1秒で自動反映されます）。';
      const banner = document.getElementById(bannerId);
      if (banner) {
        banner.textContent = msg;
        banner.classList.remove('hidden');
      }
      showToast('豆瓣は URL ではなく、ページ上の「タイトル〜ISBN」をコピーして貼り付けてください。', 'warning');
      return;
    } else {
      setLoading(true, 'URL から書誌情報を取得中...');
      try {
        const res = await ApiClient.importFromUrl(rawText);
        if (res && res.success && res.found && res.book) {
          book = res.book;
          sourceLabel = res.source || '外部URL';
        } else {
          const msg = (res && res.message) || 'URL からの自動取得に失敗しました。ページ上の書誌テキストをコピーして貼り付けてください。';
          const banner = document.getElementById(bannerId);
          if (banner) {
            banner.textContent = msg;
            banner.classList.remove('hidden');
          }
          showToast(msg, 'warning');
          return;
        }
      } catch (err) {
        showToast(err.message, 'error');
        return;
      } finally {
        setLoading(false);
      }
    }
  } else {
    const parsed = parseExternalBookText(rawText);
    if (!parsed) {
      showToast('書誌情報を読み取れませんでした。「タイトル・作者・出版社・出版年・ISBN」を含む部分をコピーして貼り付けてください。', 'warning');
      return;
    }
    book = parsed;
    sourceLabel = parsed.source || '外部テキスト解析';
  }

  const prefix = isEdit ? 'edit' : 'add';
  const fields = [
    [`${prefix}Isbn`, 'isbn', 'ISBN'],
    [`${prefix}Title`, 'title', 'タイトル'],
    [`${prefix}Author`, 'author', '著者'],
    [`${prefix}Publisher`, 'publisher', '出版社'],
    [`${prefix}Year`, 'year', '出版年']
  ];

  const updatedLabels = [];
  fields.forEach(([elId, key, label]) => {
    const el = document.getElementById(elId);
    const val = book[key] || '';
    if (!el || !val) return;
    if (fillEmptyOnly && el.value.trim()) return;
    el.value = val;
    updatedLabels.push(label);
  });

  const banner = document.getElementById(bannerId);
  if (banner) {
    banner.textContent = updatedLabels.length > 0
      ? `取り込み成功（${sourceLabel}）: ${updatedLabels.join('・')} を反映しました。内容を確認して保存・登録してください。`
      : `解析成功（${sourceLabel}）しましたが、空欄の項目がなかったため変更しませんでした。`;
    banner.classList.remove('hidden');
  }

  if (updatedLabels.length > 0) {
    inputEl.value = '';
    showToast(`${sourceLabel}から ${updatedLabels.join('・')} を取り込みました！`, 'success');
  } else {
    showToast('空欄の項目がなかったため変更しませんでした（上書きしたい場合はチェックを外してください）。');
  }
}

// ============================================================
// ユーティリティ
// ============================================================

function ensureLocalMasters(genre, location) {
  if (genre && state.genres.indexOf(genre) === -1) state.genres.push(genre);
  if (location && state.locations.indexOf(location) === -1) state.locations.push(location);
}

function normalizeSearchText(str) {
  return normalizeKanji(String(str || '').normalize('NFKC')).toLowerCase().trim();
}

function escapeHtml(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function setLoading(isLoading, message = '処理中...') {
  const overlay = document.getElementById('loadingOverlay');
  document.getElementById('loadingText').textContent = message;
  overlay.classList.toggle('hidden', !isLoading);
}

function showToast(message, type = 'info') {
  const container = document.getElementById('toastContainer');
  const toast = document.createElement('div');
  toast.className = `toast ${type !== 'info' ? `toast-${type}` : ''}`;
  toast.textContent = message;
  container.appendChild(toast);
  setTimeout(() => {
    toast.remove();
  }, 3800);
}
