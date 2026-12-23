/**
 * 法令ウォッチ — 法律・制度の変更情報を分類別に自動収集
 * GAS（コンテナバインド）＋スプレッドシート
 *
 * 初回：関数 setup を1回実行 → シート作成＋毎朝7時の自動収集トリガー設定
 *   （何度実行しても安全。足りないシート・分類だけ追加する）
 *
 * AI解説を使うには、スクリプトプロパティに GEMINI_API_KEY を設定。
 *   任意：GEMINI_MODEL（既定 gemini-2.5-flash）、USER_PROFILE（自分の事業の説明）
 */
const SPREADSHEET_ID = '';
const TZ = 'Asia/Tokyo';
const SH = { ITEMS: '記事', CATS: '分類', SRC: '情報源', SEEN: '取得済', EXP: '解説' };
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
const DEFAULT_SRCS = [
  ['e-Gov 法令の更新', 'EGOV', '', '', true],
  ['厚生労働省 新着情報', 'RSS', 'https://www.mhlw.go.jp/stf/news.rdf', '', true],
  ['国税庁 新着情報', 'HTML', 'https://www.nta.go.jp/information/news/index.htm', '', true],
  ['農林水産省 報道発表', 'HTML', 'https://www.maff.go.jp/j/press/index.html', '/j/press/', true],
  ['九州農政局 報道発表', 'HTML', 'https://www.maff.go.jp/kyusyu/press/index.html', '/kyusyu/press/', true],
  ['福岡県 新着情報', 'HTML', 'https://www.pref.fukuoka.lg.jp/soshiki/list1-1.html', '', true],
  ['糸島市 新着情報', 'RSS', 'https://www.city.itoshima.lg.jp/news.rss', '', true],
];
const FAIL_ALERT = 3;   // 何回続けて取れなかったら警告するか
const DEFAULT_CATS = [
  ['税金', '', '', '税制,税法,国税'],
  ['税金', '所得税', '', '所得税,確定申告,源泉,年末調整,基礎控除'],
  ['税金', '消費税', '', '消費税,インボイス,適格請求書'],
  ['税金', '相続・贈与', '', '相続税,贈与税,路線価'],
  ['税金', '法人税', '', '法人税'],
  ['税金', '地方税', '', '地方税,住民税,固定資産税,事業税'],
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
];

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
  const srcSh = make(SH.SRC, ['名前', '種別(RSS/HTML/EGOV)', 'URL', 'URLに含む(HTMLのみ)', '有効'], DEFAULT_SRCS);
  // 既存シートに無い既定の情報源だけ追記（URLで判定）
  const haveSrc = new Set(srcSh.getDataRange().getValues().slice(1).map(r => r[0] + '|' + r[2]));
  const addSrc = DEFAULT_SRCS.filter(r => !haveSrc.has(r[0] + '|' + r[2]));
  if (addSrc.length) srcSh.getRange(srcSh.getLastRow() + 1, 1, addSrc.length, 5).setValues(addSrc);
  const catSh = make(SH.CATS, ['大分類', '中分類', '小分類', 'キーワード(読点・カンマ区切り)'], DEFAULT_CATS);
  // 既存シートに無い既定分類だけ追記
  const have = new Set(catSh.getDataRange().getValues().slice(1).map(r => [r[0], r[1], r[2]].join('>')));
  const add = DEFAULT_CATS.filter(r => !have.has([r[0], r[1], r[2]].join('>')));
  if (add.length) catSh.getRange(catSh.getLastRow() + 1, 1, add.length, 4).setValues(add);
  make(SH.EXP, ['ID', '作成日時', 'JSON'], []);
  reclassify();
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'collectAll')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('collectAll').timeBased().everyDays(1).atHour(7).create();
  // 追加した情報源の既存記事を、LINE通知なしで取り込んでおく
  return collectAll('silent');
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

/** 分類シートを変えたあと、保存済みの記事を振り分け直す */
function reclassify() {
  const s = sh_(SH.ITEMS), n = s.getLastRow() - 1;
  if (n < 1) return;
  const cats = loadCats_();
  const v = s.getRange(2, 5, n, 3).getValues();       // タイトル, URL, 分類
  const out = v.map(r => {
    const t = String(r[0]);
    const law = t.match(/^【法令[^】]*】([^（]+)/);   // 法令改正は法律名だけで判定
    const c = classify_(law ? law[1] : t, cats);
    return [c.length ? c.join('|') : r[2]];
  });
  s.getRange(2, 7, n, 1).setValues(out);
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
  const newItems = [], newSeen = [], log = [], alerts = [];
  const status = JSON.parse(props.getProperty('SRC_STATUS') || '{}');
  srcs.forEach(r => {
    const [name, type, url, filter] = r;
    const t = String(type).toUpperCase();
    let got = [], err = '';
    try {
      if (t === 'RSS') got = fetchRss_(url);
      else if (t === 'HTML') got = fetchHtml_(url, filter);
      else if (t === 'EGOV') got = fetchEgov_();
      else throw new Error('種別が不明です（RSS/HTML/EGOV）');
      log.push(name + ': ' + got.length + '件');
    } catch (e) {
      err = e.message;
      log.push(name + ': エラー ' + err);
    }
    // 取得の健康チェック：エラー、または一覧が0件（e-Govは更新の無い日があるのでエラーのみ）
    const bad = !!err || (t !== 'EGOV' && got.length === 0);
    const st = status[name] || { fail: 0 };
    st.fail = bad ? (st.fail || 0) + 1 : 0;
    st.last = fmt_(now);
    st.got = got.length;
    st.err = err || (bad ? '0件（ページの形が変わった可能性）' : '');
    if (!bad) st.ok = fmt_(now);
    if (st.fail === FAIL_ALERT) alerts.push('・' + name + '：' + st.err + (st.ok ? '（最後に成功 ' + st.ok + '）' : ''));
    status[name] = st;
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

  // 削除・無効化された情報源の状態は消す
  Object.keys(status).forEach(k => { if (!srcs.some(r => r[0] === k)) delete status[k]; });
  props.setProperty('SRC_STATUS', JSON.stringify(status));
  if (!firstRun && !silent && newItems.length) notifyLine_(newItems);
  if (alerts.length) pushLine_('⚠️ 法令ウォッチ：情報が取れていない情報源があります（' + FAIL_ALERT + '回連続）\n' +
    alerts.join('\n') + '\n「情報源」シートのURLを確認してください');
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
      const d = dEl ? new Date(dEl.getText().trim().replace(/\s*JST$/, ' +0900')) : null;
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
  pushLine_(text);
}

function pushLine_(text) {
  const p = PropertiesService.getScriptProperties();
  const token = p.getProperty('LINE_TOKEN'), to = p.getProperty('LINE_TO');
  if (!token || !to) return;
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
      case 'explain': out = explain_(p.id, p.force === '1'); break;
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
    status: JSON.parse(PropertiesService.getScriptProperties().getProperty('SRC_STATUS') || '{}'),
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

/* ================= AI解説（Gemini） ================= */
const MAX_PDFS = 3;

/** 記事ページから資料PDFのリンクを拾う（資料・概要・案などを優先） */
function findPdfs_(html, pageUrl) {
  const base = pageUrl.match(/^https?:\/\/[^/]+/)[0];
  const re = /<a\s[^>]*href=["']([^"'#]+\.pdf)["'][^>]*>([\s\S]*?)<\/a>/gi;
  const out = [], seen = {};
  let m;
  while ((m = re.exec(html))) {
    let href = m[1].trim();
    if (href.indexOf('http') !== 0) href = href.charAt(0) === '/' ? base + href : pageUrl.replace(/[^/]*$/, '') + href;
    if (seen[href]) continue;
    seen[href] = 1;
    const name = m[2].replace(/<[^>]+>/g, '').replace(/\s+/g, ' ').trim() || href.split('/').pop();
    const score = (/概要|ポイント|方向性|資料|案|改正|あらまし/.test(name) ? 2 : 0) + (/参考|名簿|座席|議事次第/.test(name) ? -3 : 0);
    out.push({ url: href, name: name, score: score, i: out.length });
  }
  return out.sort((a, b) => b.score - a.score || a.i - b.i);
}

const DEFAULT_PROFILE = '福岡県糸島市で多品目の農業（7圃場・18品目）を営み、農産物直売所や商業施設で直売している。' +
  '従業員を雇用しており、就労継続支援B型事業所の開設も予定している。';

function explain_(id, force) {
  const ss = ss_();
  let ex = ss.getSheetByName(SH.EXP);
  if (!ex) { ex = ss.insertSheet(SH.EXP); ex.appendRow(['ID', '作成日時', 'JSON']); }
  const hit = ex.getRange('A:A').createTextFinder(String(id)).matchEntireCell(true).findNext();
  if (hit && !force) return { ok: true, cached: true, data: JSON.parse(ex.getRange(hit.getRow(), 3).getValue()) };

  const s = sh_(SH.ITEMS);
  const f = s.getRange('A:A').createTextFinder(String(id)).matchEntireCell(true).findNext();
  if (!f) return { error: '記事が見つかりません' };
  const r = s.getRange(f.getRow(), 1, 1, ITEM_HEAD.length).getValues()[0];
  const title = r[4], url = r[5], cats = String(r[6]).replace(/\|/g, ' / '), date = r[2], src = r[3];

  // 原文テキスト＋ページ内のPDF資料（取れなければタイトルのみで解説）
  let body = '';
  let pdfs = [];
  let lawDiff = null;
  // 例：https://elaws.e-gov.go.jp/document?lawid=322AC0000000049_20270401_508AC0000000060
  //     https://laws.e-gov.go.jp/law/322AC0000000049
  const lawM = String(url).match(/(?:lawid=|e-gov\.go\.jp\/law\/)([0-9A-Za-z]+)((?:_\d{8}_[0-9A-Za-z]+)?)/);
  if (lawM) {
    // 法令改正：e-Gov 法令API v2 で改正前後の条文を取り出す
    try { lawDiff = lawDiff_(lawM[1], date, lawM[2] ? lawM[1] + lawM[2] : ''); body = lawDiff.text; } catch (e) { body = ''; }
  } else if (/\.pdf(\?|$)/i.test(url)) {
    pdfs = [{ url: url, name: 'この記事のPDF' }];
  } else {
    try {
      const raw = getText_(url);
      pdfs = findPdfs_(raw, url);
      body = raw.replace(/<script[\s\S]*?<\/script>|<style[\s\S]*?<\/style>|<nav[\s\S]*?<\/nav>|<header[\s\S]*?<\/header>|<footer[\s\S]*?<\/footer>/gi, ' ')
        .replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/\s+/g, ' ').trim().slice(0, 14000);
    } catch (e) { body = ''; }
  }

  const props = PropertiesService.getScriptProperties();
  const key = props.getProperty('GEMINI_API_KEY');
  if (!key) return { error: 'スクリプトプロパティに GEMINI_API_KEY を設定してください' };
  const model = props.getProperty('GEMINI_MODEL') || 'gemini-2.5-flash';
  const profile = props.getProperty('USER_PROFILE') || DEFAULT_PROFILE;

  // PDFを取得（Gemini に直接読ませる）
  const pdfParts = [], read = [];
  let total = 0;
  pdfs.slice(0, MAX_PDFS).forEach(pd => {
    try {
      const r2 = UrlFetchApp.fetch(pd.url, { muteHttpExceptions: true, followRedirects: true });
      if (r2.getResponseCode() !== 200) return;
      const b = r2.getBlob().getBytes();
      if (b.length > 8e6 || total + b.length > 15e6) return;
      total += b.length;
      pdfParts.push({ inline_data: { mime_type: 'application/pdf', data: Utilities.base64Encode(b) } });
      read.push(pd.name);
      pd.read = true;
    } catch (e) { /* 読めないPDFは飛ばす */ }
  });

  const prompt = [
    'あなたは法律・行政情報を、専門家でない事業者にわかりやすく図解する解説者です。',
    '次の情報を読み、指定のJSONだけを出力してください。',
    '',
    '# ルール',
    '- 根拠は「原文テキスト」「添付PDF資料」「タイトル」だけ。書かれていないことを事実として書かない。',
    '- 添付PDFがあれば、それを最も重視して具体的な数字・日付・変更点を拾う。',
    '- 原文が少ない・取得できない場合は、タイトルから言える範囲にとどめ、推測した文には末尾に「（推測）」と付ける。',
    '- やさしい日本語。1項目は短く（40字以内目安）。専門用語は terms で説明。',
    '- 該当しない項目は空配列 [] または空文字にする。無理に埋めない。',
    '- excerpts は「原文のここが大事」。原文（条文・本文・PDF）から重要な箇所を3〜5個選び、quote と before は一字一句そのまま抜き出す（言い換え・要約は禁止）。読み手の事業に関係が深い順に並べる。',
    '- 条文の「〜を〜に改める」「〜の次に〜を加える」のような書き方は、plain で「何が・どう変わるか」に言い直す。',
    '- 日付は yyyy/MM/dd。和暦は 令和N年＝西暦(2018+N)年 で換算する（例：令和9年2月＝2027/02）。',
    '- 「令和N年度」は令和N年4月〜令和N+1年3月。年度と暦年を混同しない（例：令和9年度の改定準備で「2月」とあれば、文脈上は令和9年2月＝2027/02 のことが多い。原文の年を必ず確認）。',
    '- timeline と flow で同じ出来事の日付が食い違わないようにする。',
    '',
    '# 読み手の事業',
    profile,
    '',
    '# 出力JSONの形',
    JSON.stringify({
      icon: 'テーマを表す絵文字1つ',
      headline: '一言でいうと（30字以内）',
      summary: '概要（120字以内）',
      impact: { level: '高|中|低|なし のどれか（読み手の事業への影響）', reason: '理由（60字以内）' },
      who: ['影響を受ける人・事業者（各15字以内、最大4つ）'],
      points: ['大事なポイント（最大4つ）'],
      compare: [{ item: '比べる項目', before: '変更前', after: '変更後' }],
      timeline: [{ date: 'yyyy/MM/dd', event: '何が起きるか' }],
      flow: { title: '手続き・仕組みの流れの名前', steps: [{ label: 'ステップ名（10字以内）', detail: '説明（30字以内）' }] },
      todo: ['読み手がやること・確認すること（最大4つ）'],
      terms: [{ word: '用語', meaning: '意味（40字以内）' }],
      excerpts: [{
        ref: '出どころ（例：第五十七条第一項／資料1 p.3）',
        quote: '原文からそのまま抜き出した重要な一文（150字以内。途中を省くときは…）',
        before: '改正前の同じ箇所（法令改正で、改正前がある場合だけ。そのまま抜き出し）',
        plain: 'かみくだくと（中学生でも分かる言葉で80字以内）',
        why: '読み手にとってなぜ大事か（50字以内）',
      }],
      caution: '注意点・情報の不確かな点（60字以内）',
    }),
    '',
    '# 記事',
    'タイトル：' + title,
    '分類：' + cats,
    '情報源：' + src + '（' + date + '）',
    'URL：' + url,
    '',
    lawDiff ? '# 原文テキスト（e-Gov 法令API から取得した、改正前と改正後の条文。変わった条だけ）' : '# 原文テキスト',
    body || '（取得できませんでした）',
    '',
    '# 添付PDF資料',
    read.length ? read.join(' / ') : '（なし）',
  ].join('\n');

  const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent?key=' + key, {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    payload: JSON.stringify({
      contents: [{ role: 'user', parts: [{ text: prompt }].concat(pdfParts) }],
      generationConfig: { temperature: 0.3, responseMimeType: 'application/json' },
    }),
  });
  if (res.getResponseCode() !== 200) return { error: 'Gemini エラー ' + res.getResponseCode() + '：' + res.getContentText().slice(0, 200) };
  const j = JSON.parse(res.getContentText());
  const txt = (((j.candidates || [])[0] || {}).content || {}).parts ? j.candidates[0].content.parts.map(p => p.text || '').join('') : '';
  let data;
  try { data = JSON.parse(txt.replace(/^```(json)?|```$/g, '').trim()); }
  catch (e) { return { error: '解説の形式が読めませんでした。もう一度お試しください' }; }
  data.hasBody = body.length > 200 || read.length > 0;
  // 抜き出しが本当に原文どおりかを照合（PDFは照合できないので null）
  const norm = t => String(t || '').replace(/[\s　]/g, '');
  const srcNorm = norm(body);
  data.excerpts = (Array.isArray(data.excerpts) ? data.excerpts : []).filter(x => x && x.quote).map(x => {
    const parts = String(x.quote).split(/…|\.\.\./).map(norm).filter(p => p.length >= 4);
    x.verified = srcNorm.length > 200 && parts.length ? parts.every(p => srcNorm.indexOf(p) >= 0) : null;
    if (x.verified === false && read.length) x.verified = null;   // PDF由来の可能性
    // 「改正前」も原文どおりか照合。条文でない説明文などが入っていたら消す（説明は plain に任せる）
    if (x.before) {
      const bp = String(x.before).split(/…|\.\.\./).map(norm).filter(p => p.length >= 4);
      if (!bp.length || !bp.every(p => srcNorm.indexOf(p) >= 0)) x.before = '';
    }
    return x;
  });
  if (lawDiff) data.lawRevs = lawDiff.revs;
  // ページ内のPDF（最大10件）。AIが読んだものは read:true
  data.pdfs = pdfs.slice(0, 10).map(pd => ({ name: pd.name, url: pd.url, read: !!pd.read }));

  const json = JSON.stringify(data);
  if (hit) ex.getRange(hit.getRow(), 2, 1, 2).setValues([[fmt_(new Date()), json]]);
  else ex.appendRow([String(id), fmt_(new Date()), json]);
  return { ok: true, cached: false, data: data };
}

/* ================= 法令の改正前後の差分（e-Gov 法令API v2） ================= */
const LAW_API = 'https://laws.e-gov.go.jp/api/2/';

function lawJson_(path) {
  const res = UrlFetchApp.fetch(LAW_API + path, { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('法令API ' + res.getResponseCode());
  return JSON.parse(res.getContentText('UTF-8'));
}

/** 本則（MainProvision）の条ごとのテキスト { '第五十七条': '…' } */
function lawArticles_(revisionId) {
  const res = UrlFetchApp.fetch(LAW_API + 'law_data/' + encodeURIComponent(revisionId) + '?response_format=xml&law_full_text_format=xml', { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('法令本文 ' + res.getResponseCode());
  const xml = res.getContentText('UTF-8');
  const mp = (xml.match(/<MainProvision[\s\S]*?<\/MainProvision>/) || [''])[0];
  const out = {};
  (mp.match(/<Article\s[\s\S]*?<\/Article>/g) || []).forEach(a => {
    const t = (a.match(/<ArticleTitle>([\s\S]*?)<\/ArticleTitle>/) || [])[1];
    if (!t) return;
    out[t.replace(/<[^>]+>/g, '')] = a
      .replace(/<(ParagraphNum|ItemTitle|Subitem1Title)>/g, '\n$&')
      .replace(/<[^>]+>/g, '').replace(/[ \t]+/g, '').replace(/\n\s*\n+/g, '\n').trim();
  });
  return out;
}

/**
 * 記事の日付に更新された改正（最大2件）について、改正前→改正後で変わった条を抜き出す
 * @return {{text:string, revs:Array}}
 */
function lawDiff_(lawId, itemDate, revId) {
  const revs = (lawJson_('law_revisions/' + lawId + '?response_format=json').revisions || []);
  if (!revs.length) throw new Error('改正履歴なし');
  const day = String(itemDate).replace(/\//g, '-').slice(0, 10);
  // 記事が指している改正を先頭に、同じ日に更新された改正を続ける（最大2件）
  let idx = revs.map((r, i) => r.law_revision_id === revId ? i : -1).filter(i => i >= 0);
  revs.forEach((r, i) => { if (String(r.updated || '').slice(0, 10) === day && idx.indexOf(i) < 0) idx.push(i); });
  if (!idx.length) idx = [0];
  idx = idx.slice(0, 2);

  const blocks = [], revInfo = [];
  let budget = 24000;
  idx.forEach(i => {
    const cur = revs[i], prev = revs[i + 1];
    revInfo.push({
      title: cur.amendment_law_title || '', num: cur.amendment_law_num || '',
      enforce: (cur.amendment_enforcement_date || '').replace(/-/g, '/'),
      comment: cur.amendment_enforcement_comment || '', status: cur.current_revision_status || '',
    });
    if (!prev || budget <= 0) return;
    const A = lawArticles_(cur.law_revision_id), B = lawArticles_(prev.law_revision_id);
    const keys = [...new Set(Object.keys(A).concat(Object.keys(B)))];
    const changed = keys.filter(k => (A[k] || '') !== (B[k] || ''));
    let blk = '## 改正法：' + cur.amendment_law_title + '（' + cur.amendment_law_num + '）／施行 ' +
      (cur.amendment_enforcement_date || cur.amendment_enforcement_comment || '未定') + '\n変わった条：' + changed.length + '件\n';
    changed.slice(0, 12).forEach(k => {
      if (budget <= 0) return;
      const before = (B[k] || '（新設）').slice(0, 1800), after = (A[k] || '（削除）').slice(0, 1800);
      const piece = '\n### ' + k + '\n【改正前】\n' + before + '\n【改正後】\n' + after + '\n';
      budget -= piece.length;
      blk += piece;
    });
    if (changed.length > 12) blk += '\n（ほか ' + (changed.length - 12) + ' 条も変更あり）\n';
    blocks.push(blk);
  });
  return { text: blocks.join('\n'), revs: revInfo };
}
