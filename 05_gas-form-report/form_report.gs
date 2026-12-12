/**
 * アンケート自動集計ツール（Google フォーム × スプレッドシート・見本）
 *
 * Google フォームの回答を集計して、設問ごとの表とグラフを「レポート」シートに作ります。
 * 回答が届くたびの自動集計や、毎週のまとめメールもできます。
 *
 * 使い方：スプレッドシートの「拡張機能」→「Apps Script」に貼り付けて、関数「setup」を実行します。
 */

const SHEET = { SETTINGS: '設定', REPORT: 'レポート', TEXT: '自由回答', LOG: '実行ログ' };
const MENU_NAME = 'アンケート集計';
const COLOR = { HEAD: '#1F4E78', SUB: '#DCE7F2', MUTED: '#666666' };
const CHART_COLORS = ['#1F4E78', '#F29A00', '#4A90C2', '#7FB77E', '#C0504D', '#8064A2', '#9BBB59', '#F2C14E'];
const BLOCK_ROWS = 16;   // グラフ1つ分の高さ（行数）
const CHART_COLUMN = 5;  // グラフを置く列（E列）

const DEFAULT_SETTINGS = [
  ['集計するフォームのURL', '', '空欄なら、このスプレッドシートにつながっているフォームを集計します'],
  ['分けて比べる設問', '年代', '満足度などの平均を、この設問の答えごとに比べます（例：年代、店舗、利用回数）'],
  ['集計から外す設問', '', 'お名前・メールアドレスなど、集計しない設問を「、」で区切って書きます'],
  ['まとめメールの送り先', '', '空欄なら、このスクリプトを動かしている人に送ります'],
];

// ───────── メニュー・初期設定 ─────────

function onOpen() {
  SpreadsheetApp.getUi().createMenu(MENU_NAME)
    .addItem('いますぐ集計する', 'buildReport')
    .addSeparator()
    .addItem('回答が届くたびに自動で集計する', 'enableAutoUpdate')
    .addItem('自動の集計をやめる', 'disableAutoUpdate')
    .addSeparator()
    .addItem('まとめメールをいま送る', 'sendSummaryMail')
    .addItem('毎週月曜のまとめメールをオンにする', 'enableWeeklyMail')
    .addItem('毎週のまとめメールをオフにする', 'disableWeeklyMail')
    .addSeparator()
    .addItem('【見本用】テストのフォームと回答を作る', 'createDemoForm')
    .addToUi();
}

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const st = getOrCreateSheet_(ss, SHEET.SETTINGS);
  if (st.getLastRow() === 0) {
    st.getRange(1, 1, 1, 3).setValues([['項目', '値', '説明']]);
    st.getRange(2, 1, DEFAULT_SETTINGS.length, 3).setValues(DEFAULT_SETTINGS);
    styleHeader_(st.getRange(1, 1, 1, 3));
    st.setColumnWidth(1, 200).setColumnWidth(2, 320).setColumnWidth(3, 520);
    st.setFrozenRows(1);
  }
  getOrCreateSheet_(ss, SHEET.REPORT);
  getOrCreateSheet_(ss, SHEET.TEXT);
  const log = getOrCreateSheet_(ss, SHEET.LOG);
  if (log.getLastRow() === 0) {
    log.getRange(1, 1, 1, 3).setValues([['日時', '内容', '結果']]);
    styleHeader_(log.getRange(1, 1, 1, 3));
    log.setColumnWidth(1, 160).setColumnWidth(2, 220).setColumnWidth(3, 520);
  }
  try { onOpen(); } catch (e) { /* エディタから実行したときはメニューを作れないので無視 */ }
  toast_('準備ができました。スプレッドシートを再読み込みすると、メニューに「' + MENU_NAME + '」が出ます。');
}

// ───────── 集計 ─────────

function buildReport() {
  withLock_(() => {
    try {
      const r = buildReport_();
      writeLog_('集計', `回答 ${r.count} 件、設問 ${r.questions} 個を集計しました`);
      toast_(`回答 ${r.count} 件を集計しました。`);
    } catch (e) {
      writeLog_('集計（エラー）', e.message);
      throw e;
    }
  });
}

/** 回答が届いたときにトリガーから呼ばれます */
function onFormSubmitHandler() {
  withLock_(() => {
    try { buildReport_(); } catch (e) { writeLog_('自動集計（エラー）', e.message); }
  });
}

function buildReport_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settings = readSettings_(ss);
  const form = getForm_(ss, settings);
  const data = collect_(form, settings);
  const tz = timeZone_();

  const sh = getOrCreateSheet_(ss, SHEET.REPORT);
  sh.getCharts().forEach(c => sh.removeChart(c));
  sh.clear();
  sh.setColumnWidth(1, 220).setColumnWidth(2, 90).setColumnWidth(3, 110).setColumnWidth(4, 30);

  sh.getRange(1, 1).setValue('アンケート集計レポート').setFontSize(16).setFontWeight('bold').setFontColor(COLOR.HEAD);
  sh.getRange(2, 1).setValue(`フォーム：${form.getTitle()}　／　集計した日時：${Utilities.formatDate(new Date(), tz, 'yyyy/MM/dd HH:mm')}`)
    .setFontColor(COLOR.MUTED);

  // まとめ
  const scales = data.questions.filter(q => q.kind === 'scale');
  const last = data.rows.reduce((m, r) => (!m || r.time > m ? r.time : m), null);
  const summary = [['回答数', data.rows.length + ' 件'],
    ['最後の回答', last ? Utilities.formatDate(last, tz, 'yyyy/MM/dd HH:mm') : '－']]
    .concat(scales.map(q => [`${q.title}（平均）`, formatAvg_(average_(q, data.rows), q)]));
  let row = 4;
  writeTable_(sh, row, ['まとめ', ''], summary);
  sh.getRange(row + 1, 2, summary.length, 1).setHorizontalAlignment('right');
  row += summary.length + 3;

  // 設問ごと
  data.questions.forEach(q => {
    if (q.kind === 'choice' || q.kind === 'multi' || q.kind === 'scale') row = writeChoiceBlock_(sh, row, q, data.rows);
  });
  row = writeTrendBlock_(sh, row, data, tz);
  row = writeCrossBlock_(sh, row, data, settings);
  writeTextSheet_(ss, data, settings, tz);

  return { count: data.rows.length, questions: data.questions.length };
}

/** フォームの設問と回答を読み込みます */
function collect_(form, settings) {
  const exclude = new Set(splitList_(settings['集計から外す設問']));
  const questions = [];
  form.getItems().forEach(item => {
    if (exclude.has(item.getTitle())) return;
    const q = describeItem_(item);
    if (q) questions.push(q);
  });
  const byId = new Map(questions.map(q => [q.id, q]));
  const rows = form.getResponses().map(res => {
    const answers = new Map();
    res.getItemResponses().forEach(ir => {
      const id = ir.getItem().getId();
      if (byId.has(id)) answers.set(id, ir.getResponse());
    });
    return { time: res.getTimestamp(), answers };
  });
  return { questions, rows };
}

function describeItem_(item) {
  const T = FormApp.ItemType;
  const type = item.getType();
  const q = { id: item.getId(), title: item.getTitle() };
  const values = list => list.getChoices().map(c => String(c.getValue()));
  if (T.RATING && type === T.RATING) {
    return Object.assign(q, { kind: 'scale', min: 1, max: item.asRatingItem().getRatingScaleLevel(), left: '', right: '' });
  }
  switch (type) {
    case T.MULTIPLE_CHOICE: return Object.assign(q, { kind: 'choice', choices: values(item.asMultipleChoiceItem()) });
    case T.LIST: return Object.assign(q, { kind: 'choice', choices: values(item.asListItem()) });
    case T.CHECKBOX: return Object.assign(q, { kind: 'multi', choices: values(item.asCheckboxItem()) });
    case T.SCALE: {
      const s = item.asScaleItem();
      return Object.assign(q, { kind: 'scale', min: s.getLowerBound(), max: s.getUpperBound(), left: s.getLeftLabel(), right: s.getRightLabel() });
    }
    case T.DATE: return Object.assign(q, { kind: 'date' });
    case T.TEXT:
    case T.PARAGRAPH_TEXT: return Object.assign(q, { kind: 'text' });
    default: return null; // 見出し・画像・グリッドなどは集計しません
  }
}

/** 選択肢ごとの件数を数えます（選択肢にない答え＝「その他」の記入は「その他」にまとめます） */
function countChoices_(q, rows) {
  const keys = q.kind === 'scale' ? range_(q.min, q.max).map(String) : q.choices;
  const counts = new Map(keys.map(k => [k, 0]));
  let answered = 0;
  rows.forEach(r => {
    const a = r.answers.get(q.id);
    if (a === undefined || a === null || a === '' || (Array.isArray(a) && !a.length)) return;
    answered++;
    (Array.isArray(a) ? a : [a]).forEach(v => {
      const k = counts.has(String(v)) ? String(v) : 'その他';
      counts.set(k, (counts.get(k) || 0) + 1);
    });
  });
  return { counts, answered };
}

function scaleLabel_(q, v) {
  if (v === q.min && q.left) return `${v}点（${q.left}）`;
  if (v === q.max && q.right) return `${v}点（${q.right}）`;
  return `${v}点`;
}

function average_(q, rows) {
  let sum = 0, n = 0;
  rows.forEach(r => {
    const v = Number(r.answers.get(q.id));
    if (r.answers.has(q.id) && r.answers.get(q.id) !== '' && !isNaN(v)) { sum += v; n++; }
  });
  return n ? sum / n : null;
}

function formatAvg_(avg, q) {
  return avg === null ? '－' : `${avg.toFixed(2)} 点（${q.max}点満点）`;
}

// ───────── レポートの各ブロック ─────────

function writeChoiceBlock_(sh, row, q, rows) {
  const { counts, answered } = countChoices_(q, rows);
  const entries = [...counts.entries()];
  const label = k => (q.kind === 'scale' ? scaleLabel_(q, Number(k)) : k);
  const table = entries.map(([k, n]) => [label(k), n, answered ? n / answered : 0]);
  const rateHead = q.kind === 'multi' ? '回答者に占める割合' : '割合';
  sh.getRange(row, 1).setValue(q.title + (q.kind === 'multi' ? '（複数回答）' : '')).setFontWeight('bold').setFontColor(COLOR.HEAD);
  sh.getRange(row + 1, 1).setValue(`回答 ${answered} 件`).setFontColor(COLOR.MUTED);
  writeTable_(sh, row + 2, ['答え', '件数', rateHead], table);
  sh.getRange(row + 3, 3, table.length, 1).setNumberFormat('0.0%');

  const chartRange = sh.getRange(row + 2, 1, table.length + 1, 2);
  if (q.kind === 'choice' && table.length <= 6) {
    addChart_(sh, Charts.ChartType.PIE, [chartRange], row, q.title, { pieSliceText: 'percentage', 'legend.position': 'right' });
  } else if (q.kind === 'scale') {
    addChart_(sh, Charts.ChartType.COLUMN, [chartRange], row, q.title, { 'legend.position': 'none', 'vAxis.minValue': 0, 'vAxis.format': '0' });
  } else {
    addChart_(sh, Charts.ChartType.BAR, [chartRange], row, q.title, { 'legend.position': 'none', 'hAxis.minValue': 0, 'hAxis.format': '0' });
  }
  return row + Math.max(table.length + 4, BLOCK_ROWS);
}

/** 週ごとの回答数（日付の設問があればその日付、なければ回答した日時で数えます） */
function writeTrendBlock_(sh, row, data, tz) {
  const dateQ = data.questions.find(q => q.kind === 'date');
  const days = data.rows.map(r => {
    if (dateQ) {
      const a = String(r.answers.get(dateQ.id) || '');
      const m = a.match(/^(\d{4})-(\d{2})-(\d{2})/);
      return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : null;
    }
    const t = r.time;
    return new Date(Number(Utilities.formatDate(t, tz, 'yyyy')), Number(Utilities.formatDate(t, tz, 'M')) - 1, Number(Utilities.formatDate(t, tz, 'd')));
  }).filter(d => d);
  if (!days.length) return row;

  const monday = d => { const x = new Date(d.getFullYear(), d.getMonth(), d.getDate()); x.setDate(x.getDate() - ((x.getDay() + 6) % 7)); return x; };
  const counts = new Map();
  days.forEach(d => { const k = monday(d).getTime(); counts.set(k, (counts.get(k) || 0) + 1); });
  const keys = [...counts.keys()].sort((a, b) => a - b);
  const table = [];
  for (let t = keys[0]; t <= keys[keys.length - 1];) {
    const d = new Date(t);
    table.push([`${d.getMonth() + 1}/${d.getDate()}〜`, counts.get(t) || 0]);
    d.setDate(d.getDate() + 7);
    t = d.getTime();
  }
  const title = `週ごとの回答数（${dateQ ? dateQ.title : '回答した日'}で集計）`;
  sh.getRange(row, 1).setValue(title).setFontWeight('bold').setFontColor(COLOR.HEAD);
  writeTable_(sh, row + 2, ['週（月曜から）', '件数'], table);
  addChart_(sh, Charts.ChartType.COLUMN, [sh.getRange(row + 2, 1, table.length + 1, 2)], row, title,
    { 'legend.position': 'none', 'vAxis.minValue': 0, 'vAxis.format': '0' });
  return row + Math.max(table.length + 4, BLOCK_ROWS);
}

/** 「分けて比べる設問」の答えごとに、点数の設問の平均を比べます */
function writeCrossBlock_(sh, row, data, settings) {
  const axisTitle = String(settings['分けて比べる設問'] || '').trim();
  const axis = data.questions.find(q => q.title === axisTitle && q.kind === 'choice');
  const scales = data.questions.filter(q => q.kind === 'scale');
  if (!axis || !scales.length) return row;

  const groups = new Map(axis.choices.map(c => [c, []]));
  data.rows.forEach(r => {
    const a = r.answers.get(axis.id);
    if (a === undefined || a === '') return;
    const k = groups.has(String(a)) ? String(a) : 'その他';
    if (!groups.has(k)) groups.set(k, []);
    groups.get(k).push(r);
  });
  const table = [...groups.entries()].map(([k, rs]) =>
    [k].concat(scales.map(q => { const v = average_(q, rs); return v === null ? '' : Math.round(v * 100) / 100; }), [rs.length]));
  const head = [axis.title].concat(scales.map(q => q.title + '（平均）'), ['件数']);
  const title = `${axis.title}ごとの平均点`;
  sh.getRange(row, 1).setValue(title).setFontWeight('bold').setFontColor(COLOR.HEAD);
  sh.getRange(row + 1, 1).setValue('点数の設問の平均を、答えごとに比べています').setFontColor(COLOR.MUTED);
  writeTable_(sh, row + 2, head, table);
  sh.getRange(row + 3, 2, table.length, scales.length).setNumberFormat('0.00');
  const max = Math.max.apply(null, scales.map(q => q.max));
  addChart_(sh, Charts.ChartType.COLUMN, [sh.getRange(row + 2, 1, table.length + 1, 1 + scales.length)], row, title,
    { 'legend.position': 'top', 'vAxis.viewWindow.min': 0, 'vAxis.viewWindow.max': max });
  return row + Math.max(table.length + 4, BLOCK_ROWS);
}

/** 記述式の回答を、新しい順に一覧にします */
function writeTextSheet_(ss, data, settings, tz) {
  const sh = getOrCreateSheet_(ss, SHEET.TEXT);
  sh.clear();
  const axis = data.questions.find(q => q.title === String(settings['分けて比べる設問'] || '').trim() && q.kind === 'choice');
  const texts = data.questions.filter(q => q.kind === 'text');
  const head = ['回答日時'].concat(axis ? [axis.title] : [], ['設問', '回答']);
  const rows = [];
  data.rows.slice().sort((a, b) => b.time - a.time).forEach(r => texts.forEach(q => {
    const a = String(r.answers.get(q.id) || '').trim();
    if (!a) return;
    rows.push([Utilities.formatDate(r.time, tz, 'yyyy/MM/dd HH:mm')].concat(axis ? [r.answers.get(axis.id) || ''] : [], [q.title, a]));
  }));
  writeTable_(sh, 1, head, rows.length ? rows : [head.map((h, i) => (i === head.length - 1 ? '（記述式の回答はまだありません）' : ''))]);
  sh.setFrozenRows(1);
  sh.setColumnWidth(1, 140);
  if (axis) sh.setColumnWidth(2, 100);
  sh.setColumnWidth(head.length - 1, 160).setColumnWidth(head.length, 520);
  sh.getRange(2, head.length, Math.max(rows.length, 1), 1).setWrap(true);
}

// ───────── まとめメール ─────────

function sendSummaryMail() {
  withLock_(() => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    try {
      buildReport_();
      const settings = readSettings_(ss);
      const form = getForm_(ss, settings);
      const data = collect_(form, settings);
      const tz = timeZone_();
      const since = Date.now() - 7 * 24 * 60 * 60 * 1000;
      const recent = data.rows.filter(r => r.time.getTime() >= since);
      const lines = [`「${form.getTitle()}」の集計です（${Utilities.formatDate(new Date(), tz, 'M月d日')}時点）`, '',
        `■ 回答数：${data.rows.length} 件（この7日間：${recent.length} 件）`];
      data.questions.filter(q => q.kind === 'scale').forEach(q => {
        const all = average_(q, data.rows), week = average_(q, recent);
        lines.push(`■ ${q.title}の平均：${all === null ? '－' : all.toFixed(2)} 点（この7日間：${week === null ? '－' : week.toFixed(2)} 点）`);
      });
      const texts = data.questions.filter(q => q.kind === 'text');
      const comments = [];
      recent.slice().sort((a, b) => b.time - a.time).forEach(r => texts.forEach(q => {
        const a = String(r.answers.get(q.id) || '').trim();
        if (a) comments.push('・' + (a.length > 80 ? a.slice(0, 80) + '…' : a));
      }));
      if (comments.length) lines.push('', '■ この7日間の自由回答（新しい順・5件まで）', ...comments.slice(0, 5));
      lines.push('', '集計表とグラフ：', ss.getUrl(), '', '※ このメールは「アンケート集計」のツールから自動で送っています。');
      const to = String(settings['まとめメールの送り先'] || '').trim() || Session.getEffectiveUser().getEmail();
      GmailApp.sendEmail(to, `【アンケート集計】${form.getTitle()}（${Utilities.formatDate(new Date(), tz, 'M/d')}）`, lines.join('\n'));
      writeLog_('まとめメール', `${to} に送りました`);
      toast_('まとめメールを送りました。');
    } catch (e) {
      writeLog_('まとめメール（エラー）', e.message);
      throw e;
    }
  });
}

// ───────── トリガー ─────────

function enableAutoUpdate() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const form = getForm_(ss, readSettings_(ss));
  deleteTriggers_('onFormSubmitHandler');
  ScriptApp.newTrigger('onFormSubmitHandler').forForm(form).onFormSubmit().create();
  writeLog_('設定', '回答が届くたびに自動で集計するようにしました');
  toast_('回答が届くたびに、自動で集計するようにしました。');
}

function disableAutoUpdate() {
  deleteTriggers_('onFormSubmitHandler');
  writeLog_('設定', '自動の集計をやめました');
  toast_('自動の集計をやめました。');
}

function enableWeeklyMail() {
  deleteTriggers_('sendSummaryMail');
  ScriptApp.newTrigger('sendSummaryMail').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(8).inTimezone(timeZone_()).create();
  writeLog_('設定', '毎週月曜の朝8時ごろに、まとめメールを送るようにしました');
  toast_('毎週月曜の朝8時ごろに、まとめメールを送ります。');
}

function disableWeeklyMail() {
  deleteTriggers_('sendSummaryMail');
  writeLog_('設定', '毎週のまとめメールをやめました');
  toast_('毎週のまとめメールをやめました。');
}

function deleteTriggers_(handler) {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === handler).forEach(t => ScriptApp.deleteTrigger(t));
}

// ───────── 見本用：テストのフォームと回答 ─────────

const DEMO = {
  title: '【見本】カフェ ご来店アンケート',
  count: 48,
  ages: ['10代', '20代', '30代', '40代', '50代', '60代以上'],
  ageWeights: [1, 6, 7, 5, 3, 2],
  ways: ['通りがかり', 'SNS', '知人の紹介', '口コミサイト', 'チラシ'],
  goods: ['味', '価格', '接客', '店内の雰囲気', '提供の速さ'],
  agains: ['ぜひ来たい', '機会があれば', 'わからない', '来ないと思う'],
  comments: {
    good: ['ケーキがとてもおいしかったです。', '店員さんの対応が丁寧でした。', '静かで落ち着いて過ごせました。', '季節のメニューが楽しみです。', '友人にも紹介したいです。'],
    mid: ['もう少しメニューが多いとうれしいです。', '週末は少し混んでいました。', '席の間隔がもう少し広いと良いです。'],
    bad: ['料理が出てくるまで時間がかかりました。', '価格が少し高いと感じました。', 'お水のおかわりを頼みにくかったです。'],
  },
};

function createDemoForm() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const form = FormApp.create(DEMO.title);
  form.setDescription('動作確認のための架空のアンケートです。回答はすべてテスト用に自動で作ったものです。');
  const qDate = form.addDateItem().setTitle('ご来店日').setRequired(true);
  const qAge = form.addMultipleChoiceItem().setTitle('年代').setChoiceValues(DEMO.ages).setRequired(true);
  const qWay = form.addMultipleChoiceItem().setTitle('ご来店のきっかけ').setChoiceValues(DEMO.ways).setRequired(true);
  const qAll = form.addScaleItem().setTitle('総合的な満足度').setBounds(1, 5).setLabels('不満', '満足').setRequired(true);
  const qFood = form.addScaleItem().setTitle('料理の満足度').setBounds(1, 5).setLabels('不満', '満足').setRequired(true);
  const qGood = form.addCheckboxItem().setTitle('良かった点').setChoiceValues(DEMO.goods);
  const qAgain = form.addMultipleChoiceItem().setTitle('また来たいと思いますか').setChoiceValues(DEMO.agains).setRequired(true);
  const qMemo = form.addParagraphTextItem().setTitle('ご意見・ご感想');
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());

  const rnd = random_(20261211);
  const pick = (list, weights) => {
    let x = rnd() * weights.reduce((a, b) => a + b, 0);
    for (let i = 0; i < list.length; i++) { x -= weights[i]; if (x < 0) return list[i]; }
    return list[list.length - 1];
  };
  const clamp = v => Math.max(1, Math.min(5, Math.round(v)));
  for (let i = 0; i < DEMO.count; i++) {
    const age = pick(DEMO.ages, DEMO.ageWeights);
    const ai = DEMO.ages.indexOf(age);
    const way = pick(DEMO.ways, ai <= 1 ? [3, 9, 3, 4, 0] : ai >= 4 ? [5, 1, 4, 2, 4] : [4, 4, 3, 4, 1]);
    const all = clamp(3.6 + ai * 0.12 + (rnd() + rnd() + rnd() - 1.5) * 2.1);
    const food = clamp(all + (rnd() < 0.55 ? 0 : rnd() < 0.5 ? -1 : 1));
    const goods = DEMO.goods.filter((g, j) => rnd() < [0.55, 0.25, 0.4, 0.5, 0.2][j] + (all >= 4 ? 0.15 : -0.1));
    const again = pick(DEMO.agains, all >= 5 ? [8, 2, 0, 0] : all === 4 ? [4, 5, 1, 0] : all === 3 ? [1, 5, 3, 1] : [0, 1, 4, 5]);
    const day = new Date(2026, 10, 1 + Math.floor(rnd() * 30));

    const res = form.createResponse()
      .withItemResponse(qDate.createResponse(day))
      .withItemResponse(qAge.createResponse(age))
      .withItemResponse(qWay.createResponse(way))
      .withItemResponse(qAll.createResponse(all))
      .withItemResponse(qFood.createResponse(food))
      .withItemResponse(qAgain.createResponse(again));
    if (goods.length) res.withItemResponse(qGood.createResponse(goods));
    if (rnd() < 0.45) {
      const list = all >= 4 ? DEMO.comments.good : all === 3 ? DEMO.comments.mid : DEMO.comments.bad;
      res.withItemResponse(qMemo.createResponse(list[Math.floor(rnd() * list.length)]));
    }
    res.submit();
  }

  setSetting_(ss, '集計するフォームのURL', form.getEditUrl());
  writeLog_('見本の準備', `テストのフォームを作り、架空の回答を ${DEMO.count} 件入れました：${form.getEditUrl()}`);
  buildReport();
  ss.setActiveSheet(ss.getSheetByName(SHEET.REPORT));
}

/** 同じ数字から、毎回同じ並びの乱数を作ります（テストの回答を毎回同じにするため） */
function random_(seed) {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6D2B79F5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

// ───────── 共通の部品 ─────────

function getForm_(ss, settings) {
  const url = String(settings['集計するフォームのURL'] || '').trim() || ss.getFormUrl();
  if (!url) throw new Error('集計するフォームが見つかりません。「設定」シートにフォームのURLを書くか、フォームの回答先をこのスプレッドシートにしてください。');
  return FormApp.openByUrl(url);
}

function readSettings_(ss) {
  const sh = ss.getSheetByName(SHEET.SETTINGS);
  if (!sh) throw new Error('「設定」シートがありません。先に「setup」を実行してください。');
  const out = {};
  sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 2).getValues().forEach(([k, v]) => { if (k) out[String(k).trim()] = v; });
  return out;
}

function setSetting_(ss, key, value) {
  const sh = ss.getSheetByName(SHEET.SETTINGS);
  const keys = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(r => r[0]);
  const i = keys.indexOf(key);
  if (i >= 0) sh.getRange(i + 1, 2).setValue(value);
}

function writeTable_(sh, row, head, rows) {
  sh.getRange(row, 1, 1, head.length).setValues([head]);
  styleHeader_(sh.getRange(row, 1, 1, head.length));
  if (rows.length) sh.getRange(row + 1, 1, rows.length, head.length).setValues(rows);
}

function addChart_(sh, type, ranges, row, title, options) {
  let b = sh.newChart().setChartType(type);
  ranges.forEach(r => { b = b.addRange(r); });
  b = b.setPosition(row, CHART_COLUMN, 0, 0)
    .setOption('title', title)
    .setOption('width', 560)
    .setOption('height', 300)
    .setOption('colors', CHART_COLORS);
  Object.keys(options || {}).forEach(k => { b = b.setOption(k, options[k]); });
  sh.insertChart(b.build());
}

function splitList_(text) {
  return String(text || '').split(/[、,，\n]/).map(s => s.trim()).filter(s => s);
}

function range_(a, b) {
  const out = [];
  for (let i = a; i <= b; i++) out.push(i);
  return out;
}

function getOrCreateSheet_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function styleHeader_(range) {
  range.setBackground(COLOR.HEAD).setFontColor('#FFFFFF').setFontWeight('bold');
}

function timeZone_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || 'Asia/Tokyo';
}

function writeLog_(what, result) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET.LOG);
  if (!sh) return;
  sh.appendRow([Utilities.formatDate(new Date(), timeZone_(), 'yyyy/MM/dd HH:mm:ss'), what, result]);
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30 * 1000)) { writeLog_('集計', 'ほかの処理が動いていたので、今回は見送りました'); return; }
  try { fn(); } finally { lock.releaseLock(); }
}

function toast_(msg) {
  try { SpreadsheetApp.getActiveSpreadsheet().toast(msg, MENU_NAME, 8); } catch (e) { /* 画面がないときは無視 */ }
}
