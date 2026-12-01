/**
 * 外部サイト（豆瓣読書 / CiNii Books / NDL / Amazon / 当当網など）の
 * 書籍ページからコピーしたテキストを解析し、書誌5項目を自動抽出するモジュール。
 */

export function isHttpUrl(text) {
  return /^https?:\/\/\S+$/i.test(String(text || '').trim());
}

/**
 * 貼り付けられたテキストから { title, author, publisher, year, isbn, source } を抽出
 */
export function parseExternalBookText(rawText) {
  const text = String(rawText || '').replace(/\r\n/g, '\n').replace(/\r/g, '\n').trim();
  if (!text) return null;

  // 豆瓣読書フォーマット判定（作者 / 出版社 / 出版年 / ISBN のラベルを含む）
  const isDoubanLike = /(?:作者|出版社|出品方|出版年|定价|装帧|丛书|副标题)\s*[:：]/.test(text);

  const lines = text.split('\n').map(l => l.trim()).filter(Boolean);

  // ラベル直後に改行が入る豆瓣特有の形式を吸収するため、行結合ヘルパーを使う
  const extractLabeledValue = (labels) => {
    const labelGroup = labels.join('|');
    // 同一行パターン: "出版社: 江西人民出版社"
    const inlineRe = new RegExp(`^(?:${labelGroup})\\s*[:：]\\s*(.+)$`, 'i');
    // ラベル単独行パターン: "作者:" の次行に値があるケース
    const soloRe = new RegExp(`^(?:${labelGroup})\\s*[:：]\\s*$`, 'i');
    const anyLabelRe = /^(?:作者|著者|著|编者|編者|译者|訳者|出版社|出版者|出品方|出版年|出版日期|発行年|発売日|页数|頁数|ページ数|定价|定價|装帧|裝幀|丛书|叢書|副标题|副標題|原作名|统一书号|統一書號|ISBN|タイトル|書名|书名|シリーズ|Series|Author|Publisher|Published)\s*[:：]/i;

    for (let i = 0; i < lines.length; i++) {
      const m = inlineRe.exec(lines[i]);
      if (m && m[1].trim()) {
        return m[1].trim();
      }
      if (soloRe.test(lines[i])) {
        const collected = [];
        for (let j = i + 1; j < Math.min(lines.length, i + 4); j++) {
          if (anyLabelRe.test(lines[j])) break;
          // 豆瓣のナビゲーションや区切り文字を除外
          if (/^[/／、,]+$/.test(lines[j])) continue;
          collected.push(lines[j]);
          // 作者以外は1行で打ち切り
          if (!/作者|著者/.test(labelGroup)) break;
        }
        if (collected.length > 0) {
          return collected.join(' ').replace(/\s*\/\s*/g, ', ').trim();
        }
      }
    }
    return '';
  };

  let title = extractLabeledValue(['タイトル', '書名', '书名', 'Title']);
  const subtitle = extractLabeledValue(['副标题', '副標題']);
  let author = extractLabeledValue(['作者', '著者', '著者名', 'Author']);
  let publisher = extractLabeledValue(['出版社', '出版者', '出版社名', 'Publisher']);
  const producer = extractLabeledValue(['出品方']);
  const rawYear = extractLabeledValue(['出版年', '出版日期', '発行年', '出版年月', '発売日', 'Published']);
  const rawIsbn = extractLabeledValue(['ISBN', '13桁ISBN', 'ISBN-13', 'ISBN-10']);

  // タイトルラベルがない場合（豆瓣のページコピーなど）: 「作者:」より前の最初の意味ある行をタイトルとみなす
  if (!title) {
    const authorLineIdx = lines.findIndex(l => /^(?:作者|著者|出版社|ISBN)\s*[:：]/i.test(l));
    const searchLimit = authorLineIdx > 0 ? authorLineIdx : Math.min(lines.length, 10);
    const noiseRe = /^(?:豆瓣|登录|注册|下载豆瓣|读书|电影|音乐|同城|小组|阅读|FM|时间|豆品|搜索|购书单|电子图书|豆瓣读书|豆瓣评分|评价|想读|在读|读过|写笔记|写书评|分享到|推荐|更多|CiNii|ホーム|検索|詳細|メニュー|ログイン|\d+\.?\d*$|^\d+人评价$)/i;

    // 「作者:」の直前から上に向かって、ノイズではない行を優先的に探す
    for (let i = searchLimit - 1; i >= 0; i--) {
      const candidate = lines[i]
        .replace(/\s*\(豆瓣\)\s*$/, '')
        .replace(/^《(.+)》$/, '$1')
        .trim();
      if (!candidate || candidate.length > 140) continue;
      if (noiseRe.test(candidate)) continue;
      if (/^(?:https?:\/\/|\[.*\]$)/.test(candidate)) continue;
      title = candidate;
      break;
    }
  }

  if (title && subtitle && title.indexOf(subtitle) === -1) {
    title = `${title} : ${subtitle}`;
  }

  // ISBN がラベルで見つからない場合、テキスト中から 978/979 の13桁ISBNを自動検出
  let isbn = normalizeIsbn(rawIsbn);
  if (!isbn) {
    const isbnMatch = /(?:97[89][-\s]?\d[-\s]?\d{2,7}[-\s]?\d{1,7}[-\s]?\d)/.exec(text);
    if (isbnMatch) {
      isbn = normalizeIsbn(isbnMatch[0]);
    }
  }

  if (!publisher && producer) {
    publisher = producer;
  }

  const year = extractYear(rawYear);
  const cleanAuthor = author
    .replace(/\s+/g, ' ')
    .replace(/^[\[【（(][^\]】）)]+[\]】）)]\s*/, '') // 豆瓣の国籍プレフィックス [日] 等は残すか整理→先頭空白のみ整備
    .trim();

  // 国籍表記を残しつつ余計なスラッシュ・スペースを整える
  const formattedAuthor = author
    .replace(/\s*\/\s*/g, ', ')
    .replace(/\s+/g, ' ')
    .trim();

  const found = Boolean(title || formattedAuthor || publisher || year || isbn);
  if (!found) return null;

  return {
    title: title.trim(),
    author: formattedAuthor || cleanAuthor,
    publisher: publisher.trim(),
    year,
    isbn,
    source: isDoubanLike ? '豆瓣テキスト解析' : '外部テキスト解析'
  };
}

function normalizeIsbn(raw) {
  const cleaned = String(raw || '').replace(/[-\s]/g, '').toUpperCase().trim();
  const match = /(97[89]\d{10}|\d{9}[\dX])/.exec(cleaned);
  return match ? match[1] : '';
}

function extractYear(raw) {
  const str = String(raw || '').trim();
  const match = /(?:^|[^\d])(1\d{3}|20\d{2})(?:[^\d]|$)/.exec(str);
  if (match) return match[1];
  const digits = /^(1\d{3}|20\d{2})/.exec(str);
  return digits ? digits[1] : '';
}

/**
 * CiNii Books URL (https://ci.nii.ac.jp/ncid/XXXX) からブラウザ直接 JSON-LD を取得して書誌5項目を抽出
 */
export async function fetchCiNiiFromUrlDirectly(rawUrl) {
  const match = /ci\.nii\.ac\.jp\/ncid\/([A-Za-z0-9]+)/i.exec(String(rawUrl || '').trim());
  if (!match) return null;

  const ncid = match[1];
  const res = await fetch(`https://ci.nii.ac.jp/ncid/${encodeURIComponent(ncid)}.json`);
  if (!res.ok) {
    throw new Error(`CiNii から取得できませんでした（HTTP ${res.status}）。`);
  }

  const data = await res.json();
  const graph = Array.isArray(data['@graph']) ? data['@graph'][0] : data;
  if (!graph) return null;

  const title = extractCiNiiJsonLdText(graph['dc:title'] || graph.title, true);
  const author = extractCiNiiJsonLdText(graph['dc:creator'], false) ||
    (Array.isArray(graph['foaf:maker'])
      ? graph['foaf:maker'].map(m => extractCiNiiJsonLdText(m && m['foaf:name'], true)).filter(Boolean).join(', ')
      : '');
  const publisher = extractCiNiiJsonLdText(graph['dc:publisher'], true);
  const year = extractYear(
    extractCiNiiJsonLdText(graph['dc:date'], false) ||
    extractCiNiiJsonLdText(graph['prism:publicationDate'], false)
  );
  const isbn = extractIsbnFromCiNiiJson(graph);

  return {
    isbn,
    title,
    author: author.replace(/\s+/g, ' ').trim(),
    publisher,
    year,
    source: 'CiNii Books URL'
  };
}

/**
 * ブラウザから直接 CiNii Books OpenSearch API (CORS許可・キー不要) を検索
 */
export async function searchCiNiiDirectly({ isbn = '', title = '', author = '', publisher = '', q = '', count = 8 }) {
  try {
    const params = new URLSearchParams();
    params.set('format', 'json');
    params.set('count', String(count));
    if (isbn) params.set('isbn', isbn);
    if (title) params.set('title', title);
    if (author) params.set('author', author);
    if (publisher) params.set('publisher', publisher);
    if (q) params.set('q', q);

    const res = await fetch(`https://ci.nii.ac.jp/books/opensearch/search?${params.toString()}`);
    if (!res.ok) return [];

    const data = await res.json();
    const graph = data && data['@graph'];
    if (!Array.isArray(graph) || !graph[0] || !Array.isArray(graph[0].items)) return [];

    return graph[0].items.map(item => ({
      isbn: extractIsbnFromCiNiiJson(item),
      title: String(item.title || '').trim(),
      author: extractCiNiiJsonLdText(item['dc:creator'], false),
      publisher: extractCiNiiJsonLdText(item['dc:publisher'], false),
      year: extractYear(item['dc:date'] || item['prism:publicationDate'] || ''),
      sources: ['CiNii']
    })).filter(b => b.title);
  } catch (_) {
    return [];
  }
}

function extractCiNiiJsonLdText(val, excludeKanaReading) {
  if (!val) return '';
  if (typeof val === 'string') return val.trim();
  if (Array.isArray(val)) {
    const filtered = excludeKanaReading
      ? val.filter(v => !(v && typeof v === 'object' && v['@language'] === 'ja-hrkt'))
      : val;
    const target = filtered.length > 0 ? filtered : val;
    return target.map(v => extractCiNiiJsonLdText(v, excludeKanaReading)).filter(Boolean).join(', ');
  }
  if (typeof val === 'object') {
    if (excludeKanaReading && val['@language'] === 'ja-hrkt') return '';
    return String(val['@value'] || val.name || '').trim();
  }
  return String(val).trim();
}

function extractIsbnFromCiNiiJson(item) {
  const candidates = [];
  const hasPart = item['dcterms:hasPart'];
  if (Array.isArray(hasPart)) {
    hasPart.forEach(p => {
      const id = p && (p['@id'] || p);
      if (id) candidates.push(String(id));
    });
  }
  const dcId = item['dc:identifier'];
  if (Array.isArray(dcId)) dcId.forEach(v => candidates.push(String(v)));
  else if (dcId) candidates.push(String(dcId));

  for (let i = 0; i < candidates.length; i++) {
    const m = /urn:isbn:([0-9Xx-]+)/i.exec(candidates[i]);
    if (m) return normalizeIsbn(m[1]);
  }
  return '';
}

/**
 * 豆瓣読書 / CiNii Books 等のページ上で1クリックすると書誌5項目をクリップボードにコピーする
 * PCブラウザ向けブックマークレット文字列を生成する。
 */
export function buildBookExtractBookmarklet() {
  const code = `(function(){
    var t='',info='';
    var h1=document.querySelector('h1 span[property="v:itemreviewed"],h1');
    if(h1)t=(h1.innerText||h1.textContent||'').trim();
    var box=document.querySelector('#info,.bibliographic-info,main');
    info=box?(box.innerText||box.textContent||''):(document.body.innerText||'');
    var out=(t?('書名: '+t+'\\n'):'')+info.slice(0,1800);
    if(navigator.clipboard&&navigator.clipboard.writeText){
      navigator.clipboard.writeText(out).then(function(){
        alert('書誌情報をコピーしました！\\n蔵書管理アプリに戻り「📋 クリップボードから自動取り込み」を押してください。');
      }).catch(function(){prompt('以下をコピーして蔵書管理アプリへ貼り付けてください:',out);});
    }else{
      prompt('以下をコピーして蔵書管理アプリへ貼り付けてください:',out);
    }
  })();`;
  return 'javascript:' + code.replace(/\s+/g, ' ').trim();
}

/**
 * ISBN-10 (9桁+チェック文字) を ISBN-13 (978...) に変換する
 */
export function convertIsbn10To13(rawIsbn) {
  const clean = String(rawIsbn || '').replace(/[-\s]/g, '').toUpperCase().trim();
  if (/^97[89]\d{10}$/.test(clean)) return clean;
  if (!/^\d{9}[\dX]$/.test(clean)) return '';

  const core = '978' + clean.slice(0, 9);
  let sum = 0;
  for (let i = 0; i < 12; i++) {
    const digit = Number(core[i]);
    sum += i % 2 === 0 ? digit : digit * 3;
  }
  const check = (10 - (sum % 10)) % 10;
  return core + String(check);
}

/**
 * openBD API で複数 ISBN（最大100件程度）を1回のリクエストで一括取得する（CORS許可・超高速）
 * 戻り値: Map<isbn13, { title, author, publisher, year }>
 */
export async function fetchOpenBdBatchDirectly(isbnList) {
  const resultMap = new Map();
  const normalizedList = Array.from(
    new Set(isbnList.map(i => convertIsbn10To13(i)).filter(Boolean))
  );
  if (normalizedList.length === 0) return resultMap;

  try {
    const url = `https://api.openbd.jp/v1/get?isbn=${encodeURIComponent(normalizedList.join(','))}`;
    const res = await fetch(url);
    if (!res.ok) return resultMap;

    const data = await res.json();
    if (!Array.isArray(data)) return resultMap;

    data.forEach((entry, idx) => {
      if (!entry || !entry.summary) return;
      const s = entry.summary;
      const key = convertIsbn10To13(s.isbn || normalizedList[idx]) || normalizedList[idx];
      const title = String(s.title || '').trim();
      const author = String(s.author || '').replace(/\s+/g, ' ').trim();
      const publisher = String(s.publisher || '').trim();
      const year = extractYear(s.pubdate || '');
      if (title || author || publisher || year) {
        resultMap.set(key, { isbn: key, title, author, publisher, year });
      }
    });
  } catch (_) {
    // ignore
  }
  return resultMap;
}
