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
