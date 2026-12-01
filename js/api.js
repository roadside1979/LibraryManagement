/**
 * Google Apps Script (GAS) バックエンド通信クライアント
 */
const GAS_API_URL = 'https://script.google.com/macros/s/AKfycbxaQiE4VNozzTjRsXPdoGXs8IvwfEvEGXXY9QUd1N1iLUOYwCpeuN0Bh-Awbv0ytAQBkw/exec';
const PASSWORD_STORAGE_KEY = 'library_mgmt_app_password';

export const ApiClient = {
  _memoryPassword: '',
  onUnauthorized: null,

  getSavedPassword() {
    if (this._memoryPassword) return this._memoryPassword;
    try {
      return localStorage.getItem(PASSWORD_STORAGE_KEY) || '';
    } catch (_) {
      return '';
    }
  },

  setPassword(password, remember = true) {
    this._memoryPassword = password || '';
    try {
      if (remember && password) {
        localStorage.setItem(PASSWORD_STORAGE_KEY, password);
      } else {
        localStorage.removeItem(PASSWORD_STORAGE_KEY);
      }
    } catch (_) {
      // プライベートブラウズ等で localStorage が使えない場合はメモリ保持のみ
    }
  },

  clearPassword() {
    this._memoryPassword = '';
    try {
      localStorage.removeItem(PASSWORD_STORAGE_KEY);
    } catch (_) {
      // ignore
    }
  },

  async request(action, payload = {}, passwordOverride = null) {
    const password = passwordOverride !== null ? passwordOverride : this.getSavedPassword();
    const params = new URLSearchParams();
    params.set('action', action);
    params.set('password', password);

    Object.entries(payload).forEach(([key, value]) => {
      if (value !== undefined && value !== null) {
        params.set(key, typeof value === 'object' ? JSON.stringify(value) : String(value));
      }
    });

    let response;
    try {
      response = await fetch(GAS_API_URL, {
        method: 'POST',
        headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
        body: params
      });
    } catch (networkErr) {
      throw new Error('サーバーへの接続に失敗しました。通信環境または GAS のデプロイ設定を確認してください。');
    }

    let data;
    try {
      data = await response.json();
    } catch (parseErr) {
      throw new Error('サーバーからの応答を読み取れませんでした。GAS が最新バージョンでデプロイされているか確認してください。');
    }

    if (data && data.code === 'UNAUTHORIZED' && passwordOverride === null) {
      this.clearPassword();
      if (typeof this.onUnauthorized === 'function') {
        this.onUnauthorized(data.message || 'パスワード認証が必要です。');
      }
    }

    return data;
  },

  verifyAuth(password) {
    return this.request('verifyAuth', {}, password);
  },

  getInitialData() {
    return this.request('getInitialData');
  },

  addBook(bookData) {
    return this.request('addBook', bookData);
  },

  bulkAddBooks(books, duplicatePolicy = 'skip') {
    return this.request('bulkAddBooks', {
      books: JSON.stringify(books),
      duplicatePolicy
    });
  },

  updateBook(bookData) {
    return this.request('updateBook', bookData);
  },

  deleteBook(id) {
    return this.request('deleteBook', { id });
  },

  addMaster(type, name) {
    return this.request('addMaster', { type, name });
  },

  renameMaster(type, oldName, newName) {
    return this.request('renameMaster', { type, oldName, newName });
  },

  deleteMaster(type, name, migrateTo = '', force = false) {
    return this.request('deleteMaster', {
      type,
      name,
      migrateTo,
      force: force ? 'true' : 'false'
    });
  },

  lookupBook(isbn, fetchAll = false) {
    return this.request('lookupBook', {
      isbn,
      fetchAll: fetchAll ? 'true' : 'false'
    });
  },

  searchBooks({ title = '', author = '', publisher = '' }) {
    return this.request('searchBooks', { title, author, publisher });
  },

  importFromUrl(url) {
    return this.request('importFromUrl', { url });
  },

  enrichBooks(limit = 15, startIndex = 0, allowTitleAuthor = false) {
    return this.request('enrichBooks', {
      limit,
      startIndex,
      allowTitleAuthor: allowTitleAuthor ? 'true' : 'false'
    });
  }
};
