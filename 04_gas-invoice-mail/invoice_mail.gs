/**
 * 請求書メール自動保存ツール（見本）
 *
 * Gmail に届いた請求書の PDF を、自動で Google ドライブに保存し、
 * スプレッドシートの「台帳」に記録します。
 *
 *  - 取引先ごと・月ごとのフォルダに、名前をそろえて保存
 *  - 同じ PDF が二重に届いたら（再送など）、保存せずに「重複」と記録
 *  - 新しく保存した請求書があれば、一覧をメールでお知らせ
 *  - 毎朝の自動実行に対応
 *
 * 使い方は README.md を見てください。
 * スプレッドシートの「拡張機能」→「Apps Script」に、このファイルの中身を貼り付けて使います。
 */

// ===========================================================================
// 定数（シート名など。ふだん変える必要はありません）
// ===========================================================================
const SHEET = { settings: '設定', vendors: '取引先', ledger: '台帳', log: '実行ログ' };
const MENU_NAME = '請求書の自動保存';
const MAX_THREADS_PER_RUN = 50; // 1回の実行で調べるメールのスレッド数（Googleの実行時間の上限対策）

const DEFAULT_SETTINGS = [
  ['検索条件', 'has:attachment filename:pdf (請求書 OR 請求 OR invoice) newer_than:60d',
    'Gmail の検索と同じ書き方です。対象にしたいメールが見つかる条件にしてください'],
  ['保存先フォルダ名', '請求書（自動保存）', 'マイドライブの直下に、この名前のフォルダを作ります'],
  ['フォルダの分け方', '月別', '「月別」「取引先別」「分けない」のどれか'],
  ['処理済みラベル', '請求書/保存済み', '保存が終わったメールに付ける Gmail のラベル'],
  ['お知らせメールの送り先', '', '空欄なら、このスプレッドシートの持ち主に送ります。「送らない」と書くと送りません'],
];

const VENDOR_HEADERS = ['取引先名（保存するファイル名に使う）', '差出人のメールアドレス・ドメイン（一部でOK）', '件名・差出人名に含まれる言葉'];
const DEFAULT_VENDORS = [
  ['サンプル食品', '@sample-foods.example', 'サンプル食品'],
  ['ミドリ商事', '@midori-shoji.example', 'ミドリ商事'],
  ['ハヤシ物流', '@hayashi-butsuryu.example', 'ハヤシ物流'],
];

const LEDGER_HEADERS = ['受信日時', '取引先', '差出人', '件名', '元のファイル名', '保存したファイル', 'サイズ(KB)', '状態', 'メールID', '照合用ID'];

// ===========================================================================
// メニュー
// ===========================================================================
function onOpen() {
  SpreadsheetApp.getUi().createMenu(MENU_NAME)
    .addItem('今すぐ実行', 'saveInvoiceAttachments')
    .addSeparator()
    .addItem('初期設定（最初に1回）', 'setup')
    .addItem('毎朝の自動実行をオンにする', 'enableDailyTrigger')
    .addItem('毎朝の自動実行をオフにする', 'disableDailyTrigger')
    .addSeparator()
    .addItem('テスト用の請求書メールを送る', 'sendTestEmails')
    .addToUi();
}

// ===========================================================================
// 初期設定：シート・フォルダ・ラベルを作る
// ===========================================================================
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const settings = getOrCreateSheet_(ss, SHEET.settings);
  if (settings.getLastRow() === 0) {
    settings.getRange(1, 1, 1, 3).setValues([['項目', '値', '説明']]);
    settings.getRange(2, 1, DEFAULT_SETTINGS.length, 3).setValues(DEFAULT_SETTINGS);
    styleHeader_(settings, 3);
    settings.setColumnWidth(1, 170).setColumnWidth(2, 460).setColumnWidth(3, 480);
  }

  const vendors = getOrCreateSheet_(ss, SHEET.vendors);
  if (vendors.getLastRow() === 0) {
    vendors.getRange(1, 1, 1, 3).setValues([VENDOR_HEADERS]);
    vendors.getRange(2, 1, DEFAULT_VENDORS.length, 3).setValues(DEFAULT_VENDORS);
    styleHeader_(vendors, 3);
    vendors.setColumnWidth(1, 240).setColumnWidth(2, 300).setColumnWidth(3, 260);
  }

  const ledger = getOrCreateSheet_(ss, SHEET.ledger);
  if (ledger.getLastRow() === 0) {
    ledger.getRange(1, 1, 1, LEDGER_HEADERS.length).setValues([LEDGER_HEADERS]);
    styleHeader_(ledger, LEDGER_HEADERS.length);
    [140, 120, 200, 260, 220, 300, 80, 70, 150, 120].forEach((w, i) => ledger.setColumnWidth(i + 1, w));
    ledger.hideColumns(9, 2); // メールID・照合用ID は内部用
  }

  const log = getOrCreateSheet_(ss, SHEET.log);
  if (log.getLastRow() === 0) {
    log.getRange(1, 1, 1, 4).setValues([['日時', '種類', '内容', '詳細']]);
    styleHeader_(log, 4);
    log.setColumnWidth(1, 140).setColumnWidth(2, 60).setColumnWidth(3, 360).setColumnWidth(4, 420);
  }

  const blank = ss.getSheetByName('シート1');
  if (blank && blank.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(blank);

  const conf = readSettings_();
  getOrCreateFolder_(DriveApp.getRootFolder(), conf.folderName);
  getOrCreateLabel_(conf.labelName);
  ss.setActiveSheet(ss.getSheetByName(SHEET.settings));
  toast_('初期設定が終わりました。「設定」と「取引先」シートを確認してください。');
}

// ===========================================================================
// 本体：請求書の PDF を保存して台帳に記録する
// ===========================================================================
function saveInvoiceAttachments() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10 * 1000)) {
    writeLog_('注意', 'ほかの実行が終わっていないため、今回は実行しませんでした', '');
    return;
  }
  try {
    run_();
  } catch (e) {
    writeLog_('エラー', '実行が途中で止まりました', String(e && e.stack || e));
    throw e;
  } finally {
    lock.releaseLock();
  }
}

function run_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet() || openBoundSpreadsheet_();
  const ledger = ss.getSheetByName(SHEET.ledger);
  if (!ledger) throw new Error('「台帳」シートがありません。先にメニューの「初期設定」を実行してください。');

  const conf = readSettings_();
  const vendors = readVendors_();
  const root = getOrCreateFolder_(DriveApp.getRootFolder(), conf.folderName);
  const label = getOrCreateLabel_(conf.labelName);

  // すでに台帳にあるもの（メールID＋ファイル名、照合用ID）
  const seenMessageFiles = new Set();
  const seenDigests = new Map();
  if (ledger.getLastRow() > 1) {
    ledger.getRange(2, 1, ledger.getLastRow() - 1, LEDGER_HEADERS.length).getValues().forEach(r => {
      seenMessageFiles.add(r[8] + '|' + r[4]);
      if (r[7] === '保存' && r[9]) seenDigests.set(r[9], r[5]);
    });
  }

  const threads = GmailApp.search(conf.query, 0, MAX_THREADS_PER_RUN);
  const newRows = [];
  const saved = [];
  let skipped = 0;

  // 古いメールから順に処理する（Gmail の検索結果は新しい順なので、並べ替える）。
  // こうすると、同じ請求書が2回届いたときに、最初に届いたほうを「保存」、あとのほうを「重複」にできる
  const items = [];
  threads.slice().reverse().forEach(thread => thread.getMessages().forEach(msg => items.push({ msg, order: items.length, time: msg.getDate().getTime() })));
  items.sort((x, y) => (x.time - y.time) || (x.order - y.order));
  const messages = items.map(it => it.msg);

  {
    messages.forEach(msg => {
      let attachments;
      try {
        attachments = msg.getAttachments({ includeInlineImages: false });
      } catch (e) {
        writeLog_('エラー', '添付ファイルを読めませんでした: ' + msg.getSubject(), String(e));
        return;
      }
      attachments.filter(isPdf_).forEach(att => {
        const key = msg.getId() + '|' + att.getName();
        if (seenMessageFiles.has(key)) { skipped++; return; } // 前回までに処理済み
        seenMessageFiles.add(key);

        const vendor = detectVendor_(msg, vendors);
        const received = msg.getDate();
        const digest = md5_(att.getBytes());
        const base = [received, vendor.name, msg.getFrom(), msg.getSubject(), att.getName()];
        const sizeKb = Math.round(att.getSize() / 1024);

        if (seenDigests.has(digest)) {
          newRows.push([...base, seenDigests.get(digest), sizeKb, '重複', msg.getId(), digest]);
          return;
        }
        try {
          const folder = targetFolder_(root, conf.split, vendor.name, received);
          const fileName = buildFileName_(vendor.name, received, att.getName());
          const file = folder.createFile(att.copyBlob().setName(fileName));
          const link = '=HYPERLINK("' + file.getUrl() + '","' + fileName.replace(/"/g, '""') + '")';
          newRows.push([...base, link, sizeKb, '保存', msg.getId(), digest]);
          seenDigests.set(digest, link);
          saved.push({ vendor: vendor.name, name: fileName, url: file.getUrl(), known: vendor.known });
        } catch (e) {
          newRows.push([...base, '', sizeKb, 'エラー', msg.getId(), digest]);
          writeLog_('エラー', '保存できませんでした: ' + att.getName(), String(e));
        }
      });
    });
  }
  if (label) threads.forEach(thread => thread.addLabel(label));

  if (newRows.length) {
    const start = ledger.getLastRow() + 1;
    ledger.getRange(start, 1, newRows.length, LEDGER_HEADERS.length).setValues(newRows);
    ledger.getRange(start, 1, newRows.length, 1).setNumberFormat('yyyy/mm/dd hh:mm');
    newRows.forEach((r, i) => {
      if (r[7] !== '保存') ledger.getRange(start + i, 1, 1, LEDGER_HEADERS.length).setBackground('#FFF2CC');
    });
  }

  const dup = newRows.filter(r => r[7] === '重複').length;
  const err = newRows.filter(r => r[7] === 'エラー').length;
  const unknown = saved.filter(s => !s.known).length;
  writeLog_('完了', `保存 ${saved.length}件、重複 ${dup}件、エラー ${err}件（調べたスレッド ${threads.length}件）`,
    unknown ? `取引先が分からなかったもの ${unknown}件は、差出人の名前で保存しました。「取引先」シートに追加してください` : '');

  if (saved.length || dup || err) notify_(conf.notifyTo, saved, dup, err, unknown);
  toast_(`保存 ${saved.length}件、重複 ${dup}件、エラー ${err}件`);
}

// ===========================================================================
// 毎朝の自動実行
// ===========================================================================
function enableDailyTrigger() {
  disableDailyTrigger(true);
  ScriptApp.newTrigger('saveInvoiceAttachments').timeBased().everyDays(1).atHour(7).inTimezone(timeZone_()).create();
  PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', SpreadsheetApp.getActiveSpreadsheet().getId());
  toast_('毎朝7時ごろに自動で実行するようにしました。');
}

function disableDailyTrigger(quiet) {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'saveInvoiceAttachments')
    .forEach(t => ScriptApp.deleteTrigger(t));
  if (quiet !== true) toast_('毎朝の自動実行をオフにしました。');
}

// ===========================================================================
// テスト用：架空の請求書メールを自分あてに送る
// ===========================================================================
function sendTestEmails() {
  const me = Session.getEffectiveUser().getEmail();
  const invoices = [
    { from: '株式会社サンプル食品', no: 'SF-202611-103', date: '2026年11月30日', subject: '【サンプル食品】11月分ご請求書の送付', items: [['牛乳 1L×12', 6, 2640], ['生クリーム 1L', 5, 1320], ['クリームチーズ 1kg', 4, 2350]] },
    { from: 'ミドリ商事株式会社', no: 'INV-4582', date: '2026/11/25', subject: 'ご請求書送付のご案内（ミドリ商事）', items: [['ペーパータオル×24', 3, 2400], ['業務用洗剤 4L', 2, 1680]] },
    { from: '有限会社ハヤシ物流', no: 'H-114', date: '令和8年11月25日', subject: '11月分 請求書（ハヤシ物流）', items: [['定期配送（午前便）', 2, 4500], ['資材回収', 2, 3000]] },
    { from: 'カネダ印刷', no: 'K-0098', date: '2026/12/01', subject: 'ご請求書（ショップカード印刷）', items: [['ショップカード 500枚', 1, 6800]] },
  ];
  const pdfs = invoices.map(inv => sendInvoiceMail_(me, inv, inv.subject));
  // 同じ請求書（同じPDF）を「再送」として、もう一度送る（重複の検出を確かめるため）
  sendInvoiceMail_(me, invoices[0], '【再送】' + invoices[0].subject, pdfs[0]);
  toast_(`${me} あてに、テスト用の請求書メールを5通送りました。1〜2分待ってから「今すぐ実行」を押してください。`);
}

function sendInvoiceMail_(to, inv, subject, samePdf) {
  const sub = inv.items.reduce((s, it) => s + it[1] * it[2], 0);
  const tax = Math.floor(sub * 0.1);
  const rows = inv.items.map(it => `<tr><td>${it[0]}</td><td class="n">${it[1]}</td><td class="n">${it[2].toLocaleString()}</td><td class="n">${(it[1] * it[2]).toLocaleString()}</td></tr>`).join('');
  const html = `<html><head><meta charset="utf-8"><style>
    body{font-family:sans-serif;font-size:12px;margin:40px}h1{text-align:center;letter-spacing:.5em}
    table{border-collapse:collapse;width:100%;margin-top:16px}td,th{border:1px solid #999;padding:4px 8px}.n{text-align:right}
    </style></head><body><h1>請求書</h1>
    <p style="text-align:right">請求書番号：${inv.no}<br>請求日：${inv.date}<br>${inv.from}<br>登録番号 T0000000000000</p>
    <p>カフェ・ソレイユ 御中（テスト用の架空の請求書です）</p>
    <table><tr><th>品名</th><th>数量</th><th>単価</th><th>金額</th></tr>${rows}</table>
    <p style="text-align:right">小計 ${sub.toLocaleString()}<br>消費税（10%） ${tax.toLocaleString()}<br><b>合計金額 ¥${(sub + tax).toLocaleString()}</b></p>
    </body></html>`;
  const pdf = samePdf || Utilities.newBlob(html, 'text/html', 'invoice.html').getAs('application/pdf').setName(`請求書_${inv.no}.pdf`);
  GmailApp.sendEmail(to, subject,
    `${inv.from}です。\n請求書をお送りします。添付のPDFをご確認ください。\n\n（これはテスト用の架空のメールです）`,
    { attachments: [pdf], name: inv.from });
  return pdf;
}

// ===========================================================================
// 下請けの関数
// ===========================================================================
function readSettings_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET.settings);
  const map = {};
  if (sheet && sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues().forEach(r => { map[String(r[0]).trim()] = String(r[1]).trim(); });
  }
  const get = (k) => map[k] || (DEFAULT_SETTINGS.find(d => d[0] === k) || [])[1] || '';
  return {
    query: get('検索条件'),
    folderName: get('保存先フォルダ名'),
    split: get('フォルダの分け方'),
    labelName: get('処理済みラベル'),
    notifyTo: map['お知らせメールの送り先'] || '',
  };
}

function readVendors_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET.vendors);
  if (!sheet || sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues()
    .filter(r => String(r[0]).trim())
    .map(r => ({ name: String(r[0]).trim(), address: String(r[1]).trim().toLowerCase(), words: String(r[2]).split(/[、,\s]+/).map(s => s.trim()).filter(Boolean) }));
}

/** 差出人のアドレス → 件名・差出人名の言葉 の順に取引先を探す。見つからなければ差出人名を使う */
function detectVendor_(msg, vendors) {
  const from = msg.getFrom();
  const address = (from.match(/<([^>]+)>/) || [null, from])[1].toLowerCase();
  const displayName = from.replace(/<[^>]+>/, '').replace(/"/g, '').trim();
  const subject = msg.getSubject() || '';
  for (const v of vendors) if (v.address && address.indexOf(v.address) >= 0) return { name: v.name, known: true };
  for (const v of vendors) if (v.words.some(w => subject.indexOf(w) >= 0 || displayName.indexOf(w) >= 0)) return { name: v.name, known: true };
  return { name: sanitize_(displayName || address.split('@')[0]) || '取引先不明', known: false };
}

function targetFolder_(root, split, vendorName, date) {
  const month = Utilities.formatDate(date, timeZone_(), 'yyyy-MM');
  if (split === '取引先別') return getOrCreateFolder_(root, vendorName);
  if (split === '分けない') return root;
  return getOrCreateFolder_(root, month);
}

function buildFileName_(vendorName, date, originalName) {
  const day = Utilities.formatDate(date, timeZone_(), 'yyyyMMdd');
  return sanitize_(`${day}_${vendorName}_${originalName}`);
}

/** スプレッドシートのタイムゾーン（日本なら Asia/Tokyo）で日付を扱う */
function timeZone_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet() || openBoundSpreadsheet_();
  return (ss && ss.getSpreadsheetTimeZone()) || 'Asia/Tokyo';
}

function sanitize_(s) {
  return String(s).replace(/[\\/:*?"<>|\r\n\t]/g, '_').replace(/\s+/g, ' ').trim().slice(0, 120);
}

function isPdf_(att) {
  return att.getContentType() === 'application/pdf' || /\.pdf$/i.test(att.getName());
}

function md5_(bytes) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, bytes)
    .map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
}

function getOrCreateSheet_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function getOrCreateFolder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function getOrCreateLabel_(name) {
  if (!name) return null;
  return GmailApp.getUserLabelByName(name) || GmailApp.createLabel(name);
}

function styleHeader_(sheet, cols) {
  sheet.getRange(1, 1, 1, cols).setBackground('#1F4E78').setFontColor('#FFFFFF').setFontWeight('bold').setHorizontalAlignment('center');
  sheet.setFrozenRows(1);
}

function notify_(to, saved, dup, err, unknown) {
  if (to === '送らない') return;
  const recipient = to || Session.getEffectiveUser().getEmail();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lines = saved.map(s => `・${s.name}${s.known ? '' : '（取引先が未登録）'}\n  ${s.url}`);
  const body = [
    `新しく保存した請求書：${saved.length}件`,
    dup ? `二重に届いていたため保存しなかったもの：${dup}件` : '',
    err ? `保存できなかったもの：${err}件（「実行ログ」シートを確認してください）` : '',
    unknown ? `取引先が分からなかったもの：${unknown}件（「取引先」シートに追加してください）` : '',
    '', ...lines, '', `台帳：${ss.getUrl()}`,
  ].filter((l, i) => l !== '' || i > 3).join('\n');
  GmailApp.sendEmail(recipient, `【請求書の自動保存】${saved.length}件を保存しました`, body);
}

function writeLog_(kind, message, detail) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet() || openBoundSpreadsheet_();
    const sheet = ss && ss.getSheetByName(SHEET.log);
    if (!sheet) { console.log(kind, message, detail); return; }
    sheet.appendRow([new Date(), kind, message, detail || '']);
    sheet.getRange(sheet.getLastRow(), 1).setNumberFormat('yyyy/mm/dd hh:mm');
  } catch (e) {
    console.log(kind, message, detail, e);
  }
}

function toast_(message) {
  try { SpreadsheetApp.getActiveSpreadsheet().toast(message, MENU_NAME, 8); } catch (e) { console.log(message); }
}

function openBoundSpreadsheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  return id ? SpreadsheetApp.openById(id) : null;
}
