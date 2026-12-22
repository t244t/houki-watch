/**
 * 法令ウォッチ — 法律・制度の変更情報を分類別に自動収集
 * GAS（コンテナバインド）＋スプレッドシート
 *
 * 初回：関数 setup を1回実行 → シート作成＋毎朝7時の自動収集トリガー設定
 */
const SPREADSHEET_ID = '';
const TZ = 'Asia/Tokyo';
const SH = { ITEMS: '記事', CATS: '分類', SRC: '情報源', SEEN: '取得済' };
const ITEM_HEAD = ['ID', '取得日時', '公開日', '情報源', 'タイトル', 'URL', '分類', '既読', '★', '種別'];
const KEEP_ITEMS = 3000;   // 記事シートに残す最大件数
const KEEP_SEEN = 8000;    // 取得済IDの最大保持数
const EGOV_BACK_DAYS = 14; // e-Gov 初回にさかのぼる日数

function ss_() {
  return SPREADSHEET_ID ? SpreadsheetApp.openById(SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
}
function sh_(name) { return ss_().getSheetByName(name); }
function fmt_(d, f) { return Utilities.formatDate(d, TZ, f || 'yyyy/MM/dd HH:mm'); }

/* ================= 初期設定 ================= */
function setup() {
  const ss = ss_();
  const make = (name, head, rows) => {
    let s = ss.getSheetByName(name);
    if (!s) {
      s = ss.insertSheet(name);
      s.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
      if (rows && rows.length) s.getRange(2, 1, rows.length, head.length).setValues(rows);
      s.setFrozenRows(1);
    }
    return s;
  };
  make(SH.ITEMS, ITEM_HEAD, []);
  make(SH.SEEN, ['ID', '日時'], []);
  make(SH.SRC, ['名前', '種別(RSS/HTML/EGOV)', 'URL', 'URLに含む(HTMLのみ)', '有効'], [
    ['e-Gov 法令の更新', 'EGOV', '', '', true],
    ['厚生労働省 新着情報', 'RSS', 'https://www.mhlw.go.jp/stf/news.rdf', '', true],
    ['国税庁 新着情報', 'HTML', 'https://www.nta.go.jp/information/news/index.htm', '', true],
    ['農林水産省 報道発表', 'HTML', 'https://www.maff.go.jp/j/press/index.html', '/j/press/', true],
  ]);
  make(SH.CATS, ['大分類', '中分類', '小分類', 'キーワード(読点・カンマ区切り)'], [
    ['税金', '', '', '税制,税法,国税'],
    ['税金', '所得税', '', '所得税,確定申告,源泉,年末調整,基礎控除'],
    ['税金', '消費税', '', '消費税,インボイス,適格請求書'],
    ['税金', '相続・贈与', '', '相続税,贈与税,路線価'],
    ['税金', '法人税', '', '法人税'],
    ['労務', '', '', '労働,雇用,賃金'],
    ['労務', '年金', '', '年金'],
    ['労務', '社会保険', '', '健康保険,社会保険,雇用保険,労災'],
    ['労務', '労働基準', '', '労働基準,最低賃金,労働時間,ハラスメント,育児休業,介護休業'],
    ['福祉', '', '', '福祉'],
    ['福祉', '障害福祉', '', '障害者,障害福祉,就労継続支援,就労支援,総合支援法,報酬改定'],
    ['福祉', '衛生', '', '食品衛生,衛生管理,HACCP,感染症,食中毒'],
    ['農業', '', '', '農業,農林,営農'],
    ['農業', '農地法', '', '農地法,農地'],
    ['農業', '農地法', '3条', '農地法第三条,3条許可,三条許可,権利移動,下限面積'],
    ['農業', '農地法', '5条', '農地法第五条,5条許可,五条許可,農地転用,転用'],
    ['農業', '農薬・肥料', '', '農薬,肥料'],
    ['農業', '米・需給', '', '米穀,主食用米,備蓄米,水田'],
    ['農業', '補助金・支援', '', '補助金,交付金,直接支払'],
  ]);
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'collectAll')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('collectAll').timeBased().everyDays(1).atHour(7).create();
}

/* ================= 分類 ================= */
function loadCats_() {
  const v = sh_(SH.CATS).getDataRange().getValues().slice(1);
  return v.map(r => ({
    path: [r[0], r[1], r[2]].map(x => String(x).trim()).filter(Boolean).join('>'),
    kws: String(r[3]).split(/[,、，\s]+/).map(s => s.trim()).filter(Boolean),
  })).filter(c => c.path);
}

/** タイトルからいちばん細かい分類を返す（複数可） */
function classify_(text, cats) {
  const t = String(text).replace(/厚生労働/g, '');   // 「厚生労働省」で労務に誤判定しないため
  const hit = cats.filter(c => c.kws.some(k => t.indexOf(k) >= 0)).map(c => c.path);
  const uniq = [...new Set(hit)];
  return uniq.filter(p => !uniq.some(q => q !== p && q.indexOf(p + '>') === 0));
}

/* ================= 収集 ================= */
function collectAll(opt) {
  const silent = opt === 'silent';
  const props = PropertiesService.getScriptProperties();
  const firstRun = props.getProperty('INIT_DONE') !== '1';
  const cats = loadCats_();
  const seenSh = sh_(SH.SEEN);
  const seen = new Set(seenSh.getRange(1, 1, Math.max(seenSh.getLastRow(), 1), 1).getValues().flat().map(String));
  const srcs = sh_(SH.SRC).getDataRange().getValues().slice(1)
    .filter(r => r[0] && (r[4] === true || String(r[4]).toUpperCase() === 'TRUE'));

  const now = new Date();
  const newItems = [], newSeen = [], log = [];
  srcs.forEach(r => {
    const [name, type, url, filter] = r;
    let got = [];
    try {
      const t = String(type).toUpperCase();
      if (t === 'RSS') got = fetchRss_(url);
      else if (t === 'HTML') got = fetchHtml_(url, filter);
      else if (t === 'EGOV') got = fetchEgov_();
      log.push(name + ': ' + got.length + '件');
    } catch (e) {
      log.push(name + ': エラー ' + e.message);
    }
    got.forEach(it => {
      const id = hash_(it.url + '|' + it.title);
      if (seen.has(id)) return;
      seen.add(id);
      newSeen.push([id, fmt_(now)]);
      const c = classify_(it.ctext || it.title, cats);
      if (!c.length) return;           // どの分類にも当たらないものは保存しない
      newItems.push([id, fmt_(now), it.date || fmt_(now, 'yyyy/MM/dd'), name, it.title, it.url, c.join('|'), false, false, it.kind || 'お知らせ']);
    });
  });

  if (newSeen.length) seenSh.getRange(seenSh.getLastRow() + 1, 1, newSeen.length, 2).setValues(newSeen);
  if (newItems.length) {
    const s = sh_(SH.ITEMS);
    s.insertRowsAfter(1, newItems.length);
    s.getRange(2, 1, newItems.length, ITEM_HEAD.length).setValues(newItems);
  }
  trim_(SH.ITEMS, KEEP_ITEMS, true);
  trim_(SH.SEEN, KEEP_SEEN, false);

  if (!firstRun && !silent && newItems.length) notifyLine_(newItems);
  props.setProperty('INIT_DONE', '1');
  props.setProperty('LAST_RUN', fmt_(now));
  console.log(log.join('\n'));
  return { added: newItems.length, log: log };
}

function trim_(name, max, newestOnTop) {
  const s = sh_(name), n = s.getLastRow() - 1;
  if (n <= max) return;
  if (newestOnTop) s.deleteRows(max + 2, n - max);
  else s.deleteRows(2, n - max);
}

function hash_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, s, Utilities.Charset.UTF_8)
    .map(b => ((b + 256) % 256).toString(16).padStart(2, '0')).join('').slice(0, 16);
}

/** 文字コードを判定して文字列化（Shift_JIS のページ対策） */
function getText_(url) {
  const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
  if (res.getResponseCode() !== 200) throw new Error('HTTP ' + res.getResponseCode());
  const blob = res.getBlob();
  const head = blob.getDataAsString('ISO-8859-1').slice(0, 3000);
  const m = head.match(/charset\s*=\s*["']?([\w-]+)/i) || head.match(/encoding\s*=\s*["']([\w-]+)/i);
  const cs = m ? m[1].toLowerCase() : 'utf-8';
  return blob.getDataAsString(/shift|sjis|ms932|cp932/.test(cs) ? 'Shift_JIS' : /euc/.test(cs) ? 'EUC-JP' : 'UTF-8');
}

function kid_(el, name) { return el.getChildren().find(c => c.getName() === name) || null; }

/** RSS1.0 / RSS2.0 / Atom 共通 */
function fetchRss_(url) {
  const root = XmlService.parse(getText_(url)).getRootElement();
  const out = [];
  const walk = el => el.getChildren().forEach(c => {
    const n = c.getName();
    if (n === 'item' || n === 'entry') {
      const title = (kid_(c, 'title') || { getText: () => '' }).getText().trim();
      const lk = kid_(c, 'link');
      let link = lk ? (lk.getText().trim() || (lk.getAttribute('href') ? lk.getAttribute('href').getValue() : '')) : '';
      if (!link && c.getAttribute('about', XmlService.getNamespace('rdf', 'http://www.w3.org/1999/02/22-rdf-syntax-ns#'))) {
        link = c.getAttribute('about', XmlService.getNamespace('rdf', 'http://www.w3.org/1999/02/22-rdf-syntax-ns#')).getValue();
      }
      const dEl = kid_(c, 'date') || kid_(c, 'pubDate') || kid_(c, 'updated') || kid_(c, 'published');
      const d = dEl ? new Date(dEl.getText()) : null;
      if (title && link) out.push({ title: title, url: link, date: d && !isNaN(d) ? fmt_(d, 'yyyy/MM/dd') : '' });
    } else walk(c);
  });
  walk(root);
  return out;
}

/** 新着一覧ページのリンクを拾う（日付つきのもの or URLフィルタに合うもの） */
function fetchHtml_(url, filter) {
  const html = getText_(url).replace(/<script[\s\S]*?<\/script>/gi, '').replace(/<style[\s\S]*?<\/style>/gi, '');
  const base = url.match(/^https?:\/\/[^/]+/)[0];
  const strip = s => s.replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/\s+/g, ' ').trim();
  const re = /<a\s[^>]*href=["']([^"'#]+)["'][^>]*>([\s\S]*?)<\/a>/gi;
  const out = [];
  let m;
  while ((m = re.exec(html))) {
    let href = m[1].trim();
    const title = strip(m[2]);
    if (title.length < 10) continue;
    if (/^(mailto|javascript):/i.test(href)) continue;
    if (href.indexOf('http') !== 0) {
      href = href.charAt(0) === '/' ? base + href : url.replace(/[^/]*$/, '') + href;
    }
    if (href.indexOf(base) !== 0) continue;
    if (/\/(index\.html?)?$/.test(href) || /\/arc\//.test(href)) continue;
    const before = strip(html.slice(Math.max(0, m.index - 200), m.index)).slice(-40);
    const date = parseJpDate_(before + ' ' + title);
    if (filter ? href.indexOf(filter) < 0 : !date) continue;
    out.push({ title: title, url: href, date: date });
  }
  return out;
}

function parseJpDate_(s) {
  let m = s.match(/令和\s*(\d+|元)\s*年\s*(\d+)\s*月\s*(\d+)\s*日/);
  if (m) return [(m[1] === '元' ? 1 : +m[1]) + 2018, m[2], m[3]].map((x, i) => i ? String(x).padStart(2, '0') : x).join('/');
  m = s.match(/(20\d{2})\s*[年\/.-]\s*(\d+)\s*[月\/.-]\s*(\d+)/);
  if (m) return [m[1], m[2].padStart(2, '0'), m[3].padStart(2, '0')].join('/');
  return '';
}

/** e-Gov 法令API v1：更新法令一覧（日ごと） */
function fetchEgov_() {
  const props = PropertiesService.getScriptProperties();
  const today = new Date();
  let from = props.getProperty('EGOV_LAST');
  let d = from ? new Date(from) : new Date(today.getTime() - EGOV_BACK_DAYS * 864e5);
  d.setDate(d.getDate() + (from ? 1 : 0));
  const out = [];
  const end = new Date(today.getTime() - 864e5); // 前日分まで（当日分は更新途中のため翌朝に取得）
  while (d <= end) {
    const ymd = fmt_(d, 'yyyyMMdd');
    const res = UrlFetchApp.fetch('https://laws.e-gov.go.jp/api/1/updatelawlists/' + ymd, { muteHttpExceptions: true });
    if (res.getResponseCode() === 200) {
      try {
        const root = XmlService.parse(res.getContentText('UTF-8')).getRootElement();
        const infos = [];
        const walk = el => el.getChildren().forEach(c => c.getName() === 'LawNameListInfo' ? infos.push(c) : walk(c));
        walk(root);
        // 同じ日・同じ法律はまとめて1件にする
        const byLaw = {};
        infos.forEach(i => {
          const g = n => { const e = kid_(i, n); return e ? e.getText().trim() : ''; };
          const law = g('LawName');
          if (!law) return;
          const o = byLaw[law] = byLaw[law] || { law: law, id: g('LawId'), url: g('LawUrl'), amends: new Set(), enfs: new Set() };
          if (g('AmendName')) o.amends.add(g('AmendName'));
          const enf = g('EnforcementDate');
          if (/^\d{8}$/.test(enf)) o.enfs.add(enf.slice(0, 4) + '/' + enf.slice(4, 6) + '/' + enf.slice(6, 8));
        });
        Object.values(byLaw).forEach(o => {
          const enfs = [...o.enfs].sort();
          const amends = [...o.amends];
          const enfTxt = enfs.length ? '施行 ' + enfs[0] + (enfs.length > 1 ? ' ほか' + (enfs.length - 1) + '件' : '') : '';
          const amTxt = amends.length === 1 ? amends[0] : amends.length > 1 ? '改正' + amends.length + '件' : '';
          out.push({
            title: '【法令改正】' + o.law + (amTxt || enfTxt ? '（' + [amTxt, enfTxt].filter(Boolean).join('・') + '）' : ''),
            url: o.url || ('https://laws.e-gov.go.jp/law/' + o.id),
            date: fmt_(d, 'yyyy/MM/dd'),
            ctext: o.law,          // 分類は法律名だけで判定
            kind: '法令改正',
          });
        });
      } catch (e) { /* その日のデータなし等 */ }
    }
    props.setProperty('EGOV_LAST', fmt_(d, 'yyyy-MM-dd'));
    d = new Date(d.getTime() + 864e5);
  }
  return out;
}

/* ================= LINE通知（任意） =================
 * スクリプトプロパティに LINE_TOKEN（チャネルアクセストークン）と
 * LINE_TO（送り先のユーザーID/グループID）を入れると、新着を毎朝プッシュ。
 */
function notifyLine_(items) {
  const p = PropertiesService.getScriptProperties();
  const token = p.getProperty('LINE_TOKEN'), to = p.getProperty('LINE_TO');
  if (!token || !to) return;
  const lines = items.slice(0, 10).map(r => '・[' + String(r[6]).split('|')[0] + '] ' + r[4]);
  const app = p.getProperty('APP_URL') || '';
  const text = '📚 法令ウォッチ 新着' + items.length + '件\n' + lines.join('\n') +
    (items.length > 10 ? '\n…ほか' + (items.length - 10) + '件' : '') + (app ? '\n' + app : '');
  UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + token },
    payload: JSON.stringify({ to: to, messages: [{ type: 'text', text: text.slice(0, 4900) }] }),
  });
}

/* ================= Web API（GETのみ） ================= */
function doGet(e) {
  const p = e.parameter || {};
  let out;
  try {
    switch (p.action) {
      case 'data': out = getData_(); break;
      case 'mark': out = mark_(p.id, p.col, p.v === '1'); break;
      case 'readAll': out = readAll_(p.ids); break;
      case 'run': out = collectAll(); break;
      default: out = { ok: true, msg: '法令ウォッチ API' };
    }
  } catch (err) {
    out = { error: err.message };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function getData_() {
  const v = sh_(SH.ITEMS).getDataRange().getValues().slice(1);
  const items = v.filter(r => r[0]).map(r => ({
    id: String(r[0]),
    fetched: r[1] instanceof Date ? fmt_(r[1]) : String(r[1]),
    date: r[2] instanceof Date ? fmt_(r[2], 'yyyy/MM/dd') : String(r[2]),
    src: r[3], title: r[4], url: r[5],
    cats: String(r[6]).split('|').filter(Boolean),
    read: r[7] === true, star: r[8] === true,
    kind: r[9] || (/^【法令/.test(String(r[4])) ? '法令改正' : 'お知らせ'),
  }));
  return {
    cats: loadCats_().map(c => c.path),
    items: items,
    lastRun: PropertiesService.getScriptProperties().getProperty('LAST_RUN') || '',
  };
}

function mark_(id, col, val) {
  const c = col === 'star' ? 9 : 8;
  const s = sh_(SH.ITEMS);
  const f = s.getRange('A:A').createTextFinder(String(id)).matchEntireCell(true).findNext();
  if (!f) return { error: 'not found' };
  s.getRange(f.getRow(), c).setValue(val);
  return { ok: true };
}

function readAll_(ids) {
  const set = new Set(String(ids || '').split(',').filter(Boolean));
  const s = sh_(SH.ITEMS), n = s.getLastRow() - 1;
  if (n < 1 || !set.size) return { ok: true };
  const idCol = s.getRange(2, 1, n, 1).getValues();
  const rd = s.getRange(2, 8, n, 1).getValues();
  idCol.forEach((r, i) => { if (set.has(String(r[0]))) rd[i][0] = true; });
  s.getRange(2, 8, n, 1).setValues(rd);
  return { ok: true };
}

/**
 * 改修後に1回だけ実行：これまでの e-Gov 記事を消し、まとめ表示で取り直す（LINE通知なし）
 */
function resetEgov() {
  const s = sh_(SH.ITEMS);
  if (s.getRange(1, 10).getValue() !== '種別') s.getRange(1, 10).setValue('種別').setFontWeight('bold');
  const n = s.getLastRow() - 1;
  if (n > 0) {
    const keep = s.getRange(2, 1, n, ITEM_HEAD.length).getValues().filter(r => !/^【法令/.test(String(r[4])));
    s.getRange(2, 1, n, ITEM_HEAD.length).clearContent();
    if (keep.length) s.getRange(2, 1, keep.length, ITEM_HEAD.length).setValues(keep);
  }
  PropertiesService.getScriptProperties().deleteProperty('EGOV_LAST');
  return collectAll('silent');
}
