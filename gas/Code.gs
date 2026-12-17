/**
 * 席替え希望調査 — Google Apps Script（スプレッドシートに貼り付けて使います）
 *
 * メニュー「席替え」から
 *   ① 初期設定（シートを作る）
 *   ② 理由を評価する        … 「評価」シートを作る／更新する（手動で直した欄は残ります）
 *   ③ 座席を決める          … 「結果」「競合ログ」シートを作る
 *
 * フォーム（GitHub Pages）からの提出は doPost で「回答」シートに追記されます。
 */

// ============================================================
// 設定（フォーム側の config.js と同じ内容にそろえてください）
// ============================================================
const CONFIG = {
  // 1行目が黒板側。'1' = 座席あり、'0' = 座席なし
  LAYOUT: [
    '111111',
    '111111',
    '111111',
    '111111',
    '111111',
    '111111',
    '011110',
  ],
  DISABLED_SEATS: [],

  CHOICE_GROUPS: [
    { ranks: [1, 2, 3],     type: 'seat', name: '座席' },
    { ranks: [4, 5, 6],     type: 'area', name: '小さいエリア', min: 4, max: 6 },
    { ranks: [7, 8, 9, 10], type: 'area', name: '広いエリア',   min: 7, max: 20 },
  ],

  // 窓がある側（生徒が黒板を向いたときの左右）。'left' か 'right'
  WINDOW_SIDE: 'left',

  REASON_MAX: 300,

  // 理由の評価
  CATEGORY_POINTS: { '身体': 300, '学習': 200, '環境': 100, 'その他': 0 },
  QUALITY_POINT: 10,      // 具体性・論理性（0〜5）の1段階あたりの点
  ENV_MIN_QUALITY: 3,     // 「環境」と認める具体性・論理性の下限
};

const SHEET = {
  SETTINGS: '設定',
  RESPONSES: '回答',
  EVAL: '評価',
  RESULT: '結果',
  LOG: '競合ログ',
};

const CATEGORIES = ['身体', '学習', '環境', 'その他'];

const COLORS = {
  '身体': '#f8d7d3',
  '学習': '#d5e0f6',
  '環境': '#cfe8e0',
  'その他': '#ffffff',
  seat: '#d5e0f6',
  small: '#cfe8e0',
  large: '#f4e3bc',
  near: '#eceff1',
  random: '#ffffff',
  empty: '#f5f5f5',
  board: '#2e4a3c',
  header: '#e9eef1',
  manual: '#fff6d6',
};

// ============================================================
// メニュー
// ============================================================
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('席替え')
    .addItem('① 初期設定（シートを作る）', 'setupSheets')
    .addItem('② 理由を評価する', 'evaluateReasons')
    .addItem('③ 座席を決める', 'allocateSeats')
    .addSeparator()
    .addItem('動作確認用のダミー回答を入れる', 'addDummyResponses')
    .addToUi();
}

// ============================================================
// フォームとの通信
// ============================================================
function doGet(e) {
  const s = getSettings_();
  return json_({
    ok: true,
    open: s.open,
    passcodeRequired: !!s.passcode,
    studentCount: s.studentCount,
  });
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const s = getSettings_();
    if (!s.open) throw userError_('受付は終了しています。');
    if (s.passcode && String(body.passcode || '').trim() !== s.passcode) {
      throw userError_('合言葉が違います。先生に確認してください。');
    }
    const n = Number(body.number);
    if (!Number.isInteger(n) || n < 1 || n > s.studentCount || s.excluded.has(n)) {
      throw userError_('出席番号を確認してください（1〜' + s.studentCount + '）。');
    }

    const L = layoutInfo_();
    const defs = choiceDefs_();
    const given = {};
    (body.choices || []).forEach(function (c) { given[Number(c.rank)] = c; });

    const now = new Date();
    const row = [now, n];
    const seenSeat = {};
    defs.forEach(function (def) {
      const c = given[def.rank] || {};
      const value = String(c.value || '').trim();
      let reason = '';
      if (value) {
        const sel = parseSelection_(value, def, L);
        if (!sel) throw userError_('第' + def.rank + '希望の場所が正しくありません。選び直してください。');
        if (def.type === 'seat') {
          if (seenSeat[value]) throw userError_('第' + seenSeat[value] + '希望と第' + def.rank + '希望が同じ席です。');
          seenSeat[value] = def.rank;
        }
        reason = cleanText_(c.reason);
      }
      row.push(value, safeCell_(reason));
    });
    row.push('');

    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const sh = sheet_(SHEET.RESPONSES);
      if (sh.getLastRow() === 0) writeResponseHeader_(sh);
      sh.getRange(sh.getLastRow() + 1, 1, 1, row.length).setValues([row]);
    } finally {
      lock.releaseLock();
    }

    return json_({
      ok: true,
      number: n,
      receivedAt: Utilities.formatDate(now, Session.getScriptTimeZone(), 'M/d HH:mm'),
    });
  } catch (err) {
    const msg = err && err.isUser ? err.message : '受付でエラーが起きました。時間をおいてもう一度提出してください。';
    if (!(err && err.isUser)) console.error(err);
    return json_({ ok: false, error: msg });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function userError_(msg) {
  const e = new Error(msg);
  e.isUser = true;
  return e;
}

function cleanText_(v) {
  return String(v || '')
    .replace(/[\u0000-\u0009\u000b-\u001f\u007f]/g, '')
    .trim()
    .slice(0, CONFIG.REASON_MAX);
}

// 「=」などで始まる文字が数式として扱われないようにする
function safeCell_(text) {
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}

// ============================================================
// ① 初期設定
// ============================================================
function setupSheets() {
  const ss = SpreadsheetApp.getActive();

  const st = sheet_(SHEET.SETTINGS);
  if (st.getLastRow() === 0) {
    st.getRange(1, 1, 6, 3).setValues([
      ['項目', '値', '説明'],
      ['受付中', true, 'チェックを外すと、フォームからの提出を受け付けません'],
      ['合言葉', '', '入れると、提出のときに合言葉が必要になります（空欄なら不要）'],
      ['生徒数', 40, '出席番号の上限'],
      ['欠番', '', '座席を決める対象から外す番号（例: 7, 23）'],
      ['抽選シード', '', '同点のときの抽選を再現したいときに数字を入れる（空欄なら毎回ちがう抽選）'],
    ]);
    st.getRange('B2').insertCheckboxes();
    st.getRange('A1:C1').setFontWeight('bold').setBackground(COLORS.header);
    st.setColumnWidth(1, 110);
    st.setColumnWidth(2, 160);
    st.setColumnWidth(3, 520);
    st.setFrozenRows(1);
  }

  const rs = sheet_(SHEET.RESPONSES);
  if (rs.getLastRow() === 0) writeResponseHeader_(rs);

  sheet_(SHEET.EVAL);
  sheet_(SHEET.RESULT);
  sheet_(SHEET.LOG);

  [SHEET.SETTINGS, SHEET.RESPONSES, SHEET.EVAL, SHEET.RESULT, SHEET.LOG].forEach(function (name, i) {
    ss.setActiveSheet(ss.getSheetByName(name));
    ss.moveActiveSheet(i + 1);
  });
  ss.setActiveSheet(st);
  toast_('シートを用意しました。「設定」を確認してから、Apps Script をウェブアプリとして公開してください。');
}

function writeResponseHeader_(sh) {
  const head = ['受付日時', '出席番号'];
  choiceDefs_().forEach(function (d) { head.push('第' + d.rank + '希望', '第' + d.rank + '理由'); });
  head.push('備考');
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground(COLORS.header);
  sh.setFrozenRows(1);
  sh.setFrozenColumns(2);
}

function sheet_(name) {
  const ss = SpreadsheetApp.getActive();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function toast_(msg) {
  SpreadsheetApp.getActive().toast(msg, '席替え', 8);
}

function getSettings_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET.SETTINGS);
  const map = {};
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
      map[String(r[0]).trim()] = r[1];
    });
  }
  const openRaw = map['受付中'];
  const count = Number(map['生徒数']);
  const seed = Number(map['抽選シード']);
  return {
    open: !(openRaw === false || /^(false|いいえ|no|0|×)$/i.test(String(openRaw).trim())),
    passcode: String(map['合言葉'] == null ? '' : map['合言葉']).trim(),
    studentCount: Number.isInteger(count) && count > 0 ? count : 40,
    excluded: new Set(String(map['欠番'] == null ? '' : map['欠番'])
      .split(/[,、，\s]+/).map(Number).filter(function (x) { return Number.isInteger(x) && x > 0; })),
    seed: Number.isFinite(seed) && String(map['抽選シード']).trim() !== '' ? Math.floor(seed) : null,
  };
}

// ============================================================
// 回答の読み込み（同じ番号は最後の提出だけを使う）
// ============================================================
function latestResponses_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET.RESPONSES);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  const defs = choiceDefs_();
  const width = 2 + defs.length * 2;
  const values = sh.getRange(2, 1, sh.getLastRow() - 1, width).getValues();
  values.forEach(function (r) {
    const n = Number(r[1]);
    if (!Number.isInteger(n) || n < 1) return;
    const t = r[0] instanceof Date ? r[0].getTime() : 0;
    if (out[n] && out[n].time > t) return;
    const choices = {};
    defs.forEach(function (d, i) {
      choices[d.rank] = { value: String(r[2 + i * 2] || '').trim(), reason: String(r[3 + i * 2] || '').trim() };
    });
    out[n] = { time: t, choices: choices };
  });
  return out;
}

// ============================================================
// ② 理由を評価する
// ============================================================
function evaluateReasons() {
  const rows = buildEvaluation_();
  toast_('評価シートを更新しました（' + rows.length + '件）。「手動カテゴリ」「手動点」で直せます。');
  SpreadsheetApp.getActive().setActiveSheet(sheet_(SHEET.EVAL));
}

const EVAL_HEAD = ['出席番号', '希望', '種類', '場所', '席数', '理由', '自動判定', '具体性・論理性(0-5)',
  '自動点', '判定の根拠', '手動カテゴリ', '手動点', '最終カテゴリ', '最終点', '重なっている人数'];

function buildEvaluation_() {
  const L = layoutInfo_();
  const defs = choiceDefs_();
  const defByRank = {};
  defs.forEach(function (d) { defByRank[d.rank] = d; });
  const latest = latestResponses_();
  const sh = sheet_(SHEET.EVAL);

  // 先生が手で直した値を引き継ぐ（番号・希望・場所・理由が同じものだけ）
  const manual = {};
  if (sh.getLastRow() > 1 && sh.getLastColumn() >= 12) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 12).getValues().forEach(function (r) {
      if (r[10] === '' && r[11] === '') return;
      manual[[r[0], r[1], r[3], r[5]].join('|')] = { cat: String(r[10]).trim(), pts: r[11] };
    });
  }

  const rows = [];
  Object.keys(latest).map(Number).sort(function (a, b) { return a - b; }).forEach(function (n) {
    defs.forEach(function (def) {
      const c = latest[n].choices[def.rank];
      if (!c || !c.value) return;
      const sel = parseSelection_(c.value, def, L);
      if (!sel) return;
      const ev = evaluateReason_(c.reason, sel, L);
      const m = manual[[n, def.rank, sel.label, c.reason].join('|')] || { cat: '', pts: '' };
      const mCat = CATEGORIES.indexOf(m.cat) >= 0 ? m.cat : '';
      const mPts = m.pts === '' || m.pts === null || isNaN(Number(m.pts)) ? '' : Number(m.pts);
      const finalCat = mCat || ev.category;
      const finalPts = mPts !== '' ? mPts
        : (mCat ? CONFIG.CATEGORY_POINTS[mCat] + ev.quality * CONFIG.QUALITY_POINT : ev.points);
      rows.push({
        number: n, rank: def.rank, def: def, value: c.value, sel: sel, reason: c.reason,
        ev: ev, manualCat: mCat, manualPts: mPts, category: finalCat, points: finalPts, overlap: 0,
      });
    });
  });

  // 同じ席を含む希望を出している、ほかの生徒の人数
  const seatOwners = {};
  rows.forEach(function (r) {
    r.sel.seats.forEach(function (s) { (seatOwners[s] = seatOwners[s] || new Set()).add(r.number); });
  });
  rows.forEach(function (r) {
    const others = new Set();
    r.sel.seats.forEach(function (s) { seatOwners[s].forEach(function (n) { if (n !== r.number) others.add(n); }); });
    r.overlap = others.size;
  });

  // 書き込み
  sh.clear();
  sh.getRange(1, 1, 1, EVAL_HEAD.length).setValues([EVAL_HEAD])
    .setFontWeight('bold').setBackground(COLORS.header).setWrap(true);
  sh.getRange(1, 11, 1, 2).setBackground(COLORS.manual);
  sh.setFrozenRows(1);
  if (rows.length) {
    const data = rows.map(function (r) {
      return [r.number, r.rank, r.def.name, r.sel.label, r.sel.seats.length, safeCell_(r.reason),
        r.ev.category, r.ev.quality, r.ev.points, r.ev.notes.join(' / '),
        r.manualCat, r.manualPts, r.category, r.points, r.overlap];
    });
    const range = sh.getRange(2, 1, data.length, EVAL_HEAD.length);
    range.clearDataValidations();
    range.setValues(data).setVerticalAlignment('top');
    sh.getRange(2, 6, data.length, 1).setWrap(true);
    sh.getRange(2, 10, data.length, 1).setWrap(true).setFontColor('#5b6b77');
    sh.getRange(2, 11, data.length, 2).setBackground(COLORS.manual);
    sh.getRange(2, 11, data.length, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(CATEGORIES, true).setAllowInvalid(false).build());
    sh.getRange(2, 13, data.length, 1).setBackgrounds(rows.map(function (r) { return [COLORS[r.category]]; }));
    sh.getRange(2, 14, data.length, 1).setFontWeight('bold');
    rows.forEach(function (r, i) {
      if (r.ev.flag) sh.getRange(i + 2, 10).setFontColor('#b3261e');
    });
  }
  sh.setColumnWidth(4, 150);
  sh.setColumnWidth(6, 320);
  sh.setColumnWidth(10, 300);
  return rows;
}

// ------------------------------------------------------------
// 理由の自動評価
//   カテゴリ：身体 ＞ 学習 ＞ 環境（具体性・論理性が十分なもの）＞ その他
//   具体性・論理性：0〜5（長さ・因果の言葉・具体的な物や時間・困りごと・場所との一致）
// ------------------------------------------------------------
const KW = {
  physical: /視力|目が(悪|わる|弱|よわ|疲れ|つかれ)|眼が悪|近視|遠視|乱視|弱視|斜視|眼鏡|めがね|メガネ|コンタクト|色覚|ドライアイ|聴力|耳が(悪|わる|遠|弱|聞こえ)|難聴|補聴器|中耳炎|片耳|身長|背が(高|低|たか|ひく)|座高|体調|持病|病気|病院|通院|治療|服薬|薬を飲|主治医|医師|医者|診断|障害|障がい|発達|ADHD|ＡＤＨＤ|自閉|てんかん|起立性|貧血|頭痛|腹痛|過敏性腸|喘息|ぜんそく|アレルギー|花粉症|アトピー|皮膚|光過敏|聴覚過敏|感覚過敏|過呼吸|怪我|ケガ|けが|骨折|ねんざ|捻挫|松葉杖|車いす|車椅子|腰痛|腰が痛|膝が|ひざが|足が(痛|悪|不自由)|足を(怪我|ケガ|けが|痛)|手術|リハビリ|体が弱|からだが弱|体質|トイレが近|頻尿/g,
  learning: /集中|勉強|学習|授業|板書|黒板|ホワイトボード|電子黒板|スクリーン|モニター|プロジェクター|ノート|質問|理解|わから|分から|成績|テスト|試験|受験|予習|復習|宿題|発表|先生の(話|声|説明)|説明が|聞き取|気が散|気がち|眠く|眠気/g,
  env: /窓|日差し|日光|直射|西日|まぶし|眩し|反射|暑|寒|冷え|エアコン|冷房|暖房|ストーブ|ヒーター|扇風機|風(?!邪)|換気|空気|温度|室温|湿気|うるさ|騒が|騒音|音が|物音|静か|廊下|ドア|扉|出入り?口|ロッカー|カーテン|明る|暗い|照明|蛍光灯|におい|匂い|臭い|日当たり|人通り|通り道/g,
  improper: /寝たい|寝られる|寝れる|眠りたい|サボ|さぼり|バレ|ばれ(ない|にく)|スマホ|ゲーム|内職|遊び|遊べ|先生から見えな|先生に見られ(ない|にく)|楽(できる|だから)/g,
  vague: /なんとなく|何となく|適当|特になし|特に(ない|無い)|別に|なんでも|何でも|どこでも|気分|かっこいい|楽しそう|好きだから|好きな席|友達|ともだち|友だち|仲(が|の)(いい|良い)|仲良|隣になりたい|となりになりたい|近くになりたい|一緒|いっしょ/g,
  causal: /ので|ため|から|なぜなら|理由は|そのため|だと|すると|ことで|によって|せいで|おかげで/,
  effect: /見えにく|見えづら|見えな|読めな|読みにく|読みづら|聞こえにく|聞こえづら|聞こえな|聞き取りにく|聞き取りづら|集中でき|集中しにく|集中しやす|気が散|まぶし|眩し|寒く|暑く|寒い|暑い|眠く|疲れ|痛く|痛み|つら|辛く|しんど|困る|困って|しにく|しづら|しやす|やすい|にくい|づらい/,
  concrete: [
    /[0-9０-９]/,
    /午前|午後|朝|昼|夕方|放課後|夏|冬|春|秋|時間目|限目|休み時間|給食|掃除|授業中/,
    /窓|カーテン|エアコン|冷房|暖房|ストーブ|扇風機|黒板|ホワイトボード|電子黒板|スクリーン|プロジェクター|モニター|教卓|ドア|扉|廊下|ロッカー|時計|蛍光灯|照明|テレビ/,
  ],
};

// 位置を表す言葉（場所と理由が合っているかの確認に使う）
const DIRECTIONS = [
  { key: '前', re: /一番前|最前|(?<![以名午直手事寸]|目の)前の(方|ほう|席|列)|前方|(?<![以名午直手事寸]|目の)前(列|側|寄り|が|に)/g },
  { key: '後ろ', re: /一番後|最後列|後ろの(方|ほう|席|列)|後方|後ろ(側|寄り|が|に|だと|は)/g },
  { key: '窓側', re: /窓側|窓際|窓ぎわ|窓の(近く|そば|横)|窓に近|窓から/g },
  { key: '廊下側', re: /廊下側|廊下の(近く|そば)|廊下から|ドア(側|の近く|のそば)|出入り?口の(近く|そば)/g },
  { key: '中央', re: /真ん中|中央/g },
];
const AVOID_CUE = /見えにく|見えづら|見えな|読めな|読みにく|読みづら|聞こえにく|聞こえづら|聞こえな|分からな|わからな|寒|暑|まぶし|眩し|うるさ|集中できな|集中しにく|気が散|離れ|避け|嫌|いや|苦手|反射|でき(ない|なく)|しにく|しづら/;
const WANT_CUE = /じゃないと|でないと|でなければ|じゃなきゃ/;
const WANT_END = /がいい|が良い|がよい|を希望|希望|にしたい|に座りたい|になりたい|に行きたい|やすい|やすく/;
// 方向を書いていなくても、理由から自然に決まる場所（視力→前、背が高い→後ろ）
const IMPLIED = [
  { key: '前', re: /視力|目が(悪|わる|弱|よわ)|眼が悪|近視|乱視|弱視|眼鏡|めがね|メガネ|黒板(の字)?が見え|字が見え/ },
  { key: '後ろ', re: /背が(高|たか)|座高が高|身長が高/ },
];

function uniqueMatches_(text, re) {
  const out = [];
  const m = text.match(re) || [];
  m.forEach(function (x) { if (out.indexOf(x) < 0) out.push(x); });
  return out;
}

function evaluateReason_(reason, sel, L) {
  const text = String(reason || '').replace(/\s+/g, '');
  const notes = [];
  if (!text) {
    return { category: 'その他', quality: 0, points: 0, notes: ['理由なし'], flag: false };
  }

  const phys = uniqueMatches_(text, KW.physical);
  const learn = uniqueMatches_(text, KW.learning);
  const env = uniqueMatches_(text, KW.env);
  const improper = uniqueMatches_(text, KW.improper);
  const vague = uniqueMatches_(text, KW.vague);

  // 具体性・論理性
  let q = 0;
  const qd = [];
  const len = text.length;
  const lenPt = (len >= 15 ? 1 : 0) + (len >= 40 ? 1 : 0);
  if (lenPt) { q += lenPt; qd.push('長さ+' + lenPt); }
  if (KW.causal.test(text)) { q += 1; qd.push('因果+1'); }
  const concreteHits = KW.concrete.filter(function (re) { return re.test(text); }).length;
  if (concreteHits) { const p = Math.min(2, concreteHits); q += p; qd.push('具体+' + p); }
  if (KW.effect.test(text)) { q += 1; qd.push('困りごと+1'); }
  if (vague.length) { const p = Math.min(2, vague.length); q -= p; qd.push('あいまい-' + p + '（' + vague.join('・') + '）'); }

  const pos = checkPosition_(text, sel, L);
  if (pos.consistent.length && !pos.inconsistent.length) { q += 1; qd.push('場所と一致+1'); }
  if (pos.inconsistent.length) { q -= 2; qd.push('場所と不一致-2'); }
  q = Math.max(0, Math.min(5, q));

  // カテゴリ
  // 学習と環境の両方の言葉があるときは、多く触れている方を主な理由とみなす
  //（例：「窓際は寒くて集中できない」は、原因が環境なので「環境」）
  const learnMain = learn.length > 0 && learn.length >= env.length;
  const mismatch = pos.inconsistent.length > 0;

  let category;
  let flag = false;
  if (improper.length) {
    category = 'その他';
    q = 0;
    notes.push('⚠ 不適切な理由の可能性（' + improper.join('・') + '）');
    flag = true;
  } else if (mismatch) {
    // 理由が選んだ場所を支えていない → 優先しない（先生が手動で戻せる）
    category = 'その他';
    const would = phys.length ? '身体' : (learnMain ? '学習' : (env.length ? '環境' : ''));
    notes.push('⚠ 選んだ場所と理由が合っていない可能性（' + pos.inconsistent.join('・') + '）' +
      (would ? '。本来は「' + would + '」の理由なので、問題なければ手動カテゴリを「' + would + '」に' : ''));
    flag = true;
  } else if (phys.length) {
    category = '身体';
    notes.push('身体：' + phys.join('・') + '（要確認：本人の事情）');
  } else if (learnMain) {
    category = '学習';
    notes.push('学習：' + learn.join('・') + (env.length ? '（環境：' + env.join('・') + '）' : ''));
  } else if (env.length && q >= CONFIG.ENV_MIN_QUALITY) {
    category = '環境';
    notes.push('環境：' + env.join('・') + (learn.length ? '（学習：' + learn.join('・') + '）' : ''));
  } else {
    category = 'その他';
    if (env.length) notes.push('環境の言葉あり（' + env.join('・') + '）だが具体性・論理性が不足');
  }
  if (qd.length) notes.push('具体性 ' + qd.join(' '));

  const points = CONFIG.CATEGORY_POINTS[category] + q * CONFIG.QUALITY_POINT;
  return { category: category, quality: q, points: points, notes: notes, flag: flag };
}

function checkPosition_(text, sel, L) {
  const res = { consistent: [], inconsistent: [] };
  if (!sel || !sel.seats.length) return res;
  let sc = 0;
  let sr = 0;
  sel.seats.forEach(function (id) { const p = parseSeatId_(id); sc += p.c; sr += p.r; });
  const cc = sc / sel.seats.length;
  const cr = sr / sel.seats.length;
  const midR = (1 + L.rows) / 2;
  const midC = (1 + L.cols) / 2;
  const winLeft = CONFIG.WINDOW_SIDE !== 'right';

  // 各方向について、選んだ場所がそこに「当てはまる(1)／当てはまらない(-1)／どちらとも言えない(0)」
  function where(key) {
    if (key === '前') return cr < midR - 0.4 ? 1 : (cr > midR + 0.4 ? -1 : 0);
    if (key === '後ろ') return cr > midR + 0.4 ? 1 : (cr < midR - 0.4 ? -1 : 0);
    const left = cc < midC - 0.4 ? 1 : (cc > midC + 0.4 ? -1 : 0);
    if (key === '窓側') return winLeft ? left : -left;
    if (key === '廊下側') return winLeft ? -left : left;
    if (key === '中央') return Math.abs(cc - midC) <= 1.01 ? 1 : (Math.abs(cc - midC) >= 2 ? -1 : 0);
    return 0;
  }

  let explicit = false;
  DIRECTIONS.forEach(function (d) {
    d.re.lastIndex = 0;
    let m;
    while ((m = d.re.exec(text)) !== null) {
      explicit = true;
      // 方向の言葉の後ろを読む。最初の区切りで「〜がいい」等と決まらなければ、次の区切りまで読む
      const parts = text.slice(m.index + m[0].length).split(/[、。,.！!？?]/);
      let after = parts[0].slice(0, 20);
      if (!AVOID_CUE.test(after) && !WANT_END.test(after) && parts.length > 1) {
        after = (parts[0] + parts[1]).slice(0, 26);
      }
      const avoid = AVOID_CUE.test(after) && !WANT_CUE.test(after);
      const w = where(d.key);
      if (w === 0) continue;
      const ok = avoid ? w < 0 : w > 0;
      const label = (avoid ? d.key + 'を避けたい' : d.key + 'を希望');
      if (ok) { if (res.consistent.indexOf(label) < 0) res.consistent.push(label); }
      else if (res.inconsistent.indexOf(label) < 0) res.inconsistent.push(label);
    }
  });
  if (!explicit) {
    IMPLIED.forEach(function (d) {
      if (!d.re.test(text)) return;
      const w = where(d.key);
      if (w > 0) res.consistent.push(d.key + 'が合う理由');
      if (w < 0) res.inconsistent.push(d.key + 'が合う理由なのに' + (d.key === '前' ? '後方' : '前方') + 'の場所');
    });
  }
  return res;
}

// ============================================================
// ③ 座席を決める
// ============================================================
function allocateSeats() {
  const ui = SpreadsheetApp.getUi();
  const ok = ui.alert('座席を決める',
    '最新の回答で理由を評価し直してから、座席を決めます。\n「結果」と「競合ログ」シートは上書きされます。よろしいですか？',
    ui.ButtonSet.OK_CANCEL);
  if (ok !== ui.Button.OK) return;

  const s = getSettings_();
  const L = layoutInfo_();
  const rows = buildEvaluation_();
  const latest = latestResponses_();

  const students = [];
  for (let n = 1; n <= s.studentCount; n++) {
    if (s.excluded.has(n)) continue;
    students.push({
      number: n,
      submitted: !!latest[n],
      choices: rows.filter(function (r) { return r.number === n; }).map(function (r) {
        return { rank: r.rank, seats: r.sel.seats, points: Number(r.points) || 0, category: r.category, label: r.sel.label, reason: r.reason };
      }),
    });
  }
  if (students.length > L.seats.length) {
    ui.alert('生徒数（' + students.length + '人）が座席数（' + L.seats.length + '席）より多いため、決められません。「設定」を確認してください。');
    return;
  }

  const seed = s.seed !== null ? s.seed : Math.floor(Math.random() * 1e9);
  const result = runAllocation_(students, L.seats, mulberry32_(seed));
  writeResult_(result, students, L, seed);
  writeLog_(result, students);
  SpreadsheetApp.getActive().setActiveSheet(sheet_(SHEET.RESULT));
  toast_('座席を決めました（抽選シード ' + seed + '）。');
}

/**
 * 割り当ての本体（シートに依存しない）
 * 受け入れ保留方式：生徒は希望順に席へ申し込み、席は「より優先度の高い生徒」を残す。
 * 優先度 = 理由の最終点 → 希望順位 → 抽選
 */
function runAllocation_(students, seatList, rng) {
  const seatSet = new Set(seatList);

  // 抽選順
  const order = shuffle_(students.map(function (s) { return s.number; }), rng);
  const lot = {};
  order.forEach(function (n, i) { lot[n] = i; });

  // 人気度（エリア希望の人は、人気の低い席から申し込む）
  const demand = {};
  seatList.forEach(function (s) { demand[s] = 0; });
  students.forEach(function (st) {
    st.choices.forEach(function (ch) {
      const w = 1 / ch.seats.length;
      ch.seats.forEach(function (s) { if (s in demand) demand[s] += w; });
    });
  });

  const prefs = {};
  const prio = {};
  students.forEach(function (st) {
    const list = [];
    const seen = new Set();
    prio[st.number] = {};
    st.choices.slice().sort(function (a, b) { return a.rank - b.rank; }).forEach(function (ch) {
      let seats = ch.seats.filter(function (s) { return seatSet.has(s); });
      if (seats.length > 1) {
        const key = {};
        seats.forEach(function (s) { key[s] = rng(); });
        seats = seats.slice().sort(function (a, b) { return (demand[a] - demand[b]) || (key[a] - key[b]); });
      }
      seats.forEach(function (s) {
        const cand = { points: ch.points, rank: ch.rank, category: ch.category };
        const cur = prio[st.number][s];
        if (!cur || cand.points > cur.points || (cand.points === cur.points && cand.rank < cur.rank)) {
          prio[st.number][s] = cand;
        }
        if (!seen.has(s)) { seen.add(s); list.push(s); }
      });
    });
    prefs[st.number] = list;
  });

  function beats(a, b, s) {
    const pa = prio[a][s];
    const pb = prio[b][s];
    if (pa.points !== pb.points) return pa.points > pb.points;
    if (pa.rank !== pb.rank) return pa.rank < pb.rank;
    return lot[a] < lot[b];
  }

  const holder = {};
  const assigned = {};
  const next = {};
  const proposers = {};
  const queue = order.filter(function (n) { return prefs[n].length > 0; });
  queue.forEach(function (n) { next[n] = 0; });

  while (queue.length) {
    const n = queue.shift();
    const list = prefs[n];
    while (next[n] < list.length) {
      const s = list[next[n]++];
      (proposers[s] = proposers[s] || []).push(n);
      const h = holder[s];
      if (h === undefined) {
        holder[s] = n;
        assigned[n] = s;
        break;
      }
      if (beats(n, h, s)) {
        holder[s] = n;
        assigned[n] = s;
        delete assigned[h];
        queue.push(h);
        break;
      }
    }
  }

  // 結果の整理
  const byNumber = {};
  students.forEach(function (st) {
    const s = assigned[st.number];
    if (s === undefined) return;
    let best = null;
    st.choices.forEach(function (ch) {
      if (ch.seats.indexOf(s) >= 0 && (!best || ch.rank < best.rank)) best = ch;
    });
    byNumber[st.number] = {
      number: st.number, seat: s, how: 'choice', rank: best.rank,
      category: prio[st.number][s].category, points: prio[st.number][s].points,
    };
  });

  // 希望がかなわなかった人：第1希望に近い空席へ
  const free = seatList.filter(function (s) { return holder[s] === undefined; });
  const rest = order.filter(function (n) { return !byNumber[n]; });
  const stByNum = {};
  students.forEach(function (st) { stByNum[st.number] = st; });
  rest.filter(function (n) { return stByNum[n].choices.length > 0; }).forEach(function (n) {
    const first = stByNum[n].choices.slice().sort(function (a, b) { return a.rank - b.rank; })[0];
    let tc = 0;
    let tr = 0;
    first.seats.forEach(function (id) { const p = parseSeatId_(id); tc += p.c; tr += p.r; });
    tc /= first.seats.length;
    tr /= first.seats.length;
    let bestIdx = -1;
    let bestD = Infinity;
    free.forEach(function (s, i) {
      const p = parseSeatId_(s);
      const d = Math.pow(p.c - tc, 2) + Math.pow(p.r - tr, 2) + rng() * 1e-6;
      if (d < bestD) { bestD = d; bestIdx = i; }
    });
    const seat = free.splice(bestIdx, 1)[0];
    byNumber[n] = { number: n, seat: seat, how: 'near', rank: null, category: '', points: '' };
  });
  rest.filter(function (n) { return stByNum[n].choices.length === 0; }).forEach(function (n) {
    const i = Math.floor(rng() * free.length);
    const seat = free.splice(i, 1)[0];
    byNumber[n] = { number: n, seat: seat, how: 'random', rank: null, category: '', points: '' };
  });

  // 競合（2人以上が申し込んだ席）
  const conflicts = [];
  Object.keys(proposers).forEach(function (s) {
    const ps = proposers[s];
    if (ps.length < 2) return;
    const winner = holder[s];
    const others = ps.filter(function (n) { return n !== winner; })
      .sort(function (a, b) { return beats(a, b, s) ? -1 : 1; });
    const w = prio[winner][s];
    const l = prio[others[0]][s];
    let decider;
    if (w.points !== l.points && w.category !== l.category) {
      decider = 'カテゴリ（' + w.category + ' ＞ ' + l.category + '）';
    } else if (w.points !== l.points) {
      decider = '理由の評価点（' + w.points + ' ＞ ' + l.points + '）';
    } else if (w.rank !== l.rank) {
      decider = '希望の順位（第' + w.rank + ' ＞ 第' + l.rank + '）';
    } else {
      decider = '抽選';
    }
    conflicts.push({
      seat: s, winner: winner, win: w, decider: decider,
      others: others.map(function (n) { return { number: n, p: prio[n][s] }; }),
    });
  });
  conflicts.sort(function (a, b) { return seatOrder_(a.seat) - seatOrder_(b.seat); });

  return { byNumber: byNumber, conflicts: conflicts, order: order };
}

function seatOrder_(id) {
  const p = parseSeatId_(id);
  return p.r * 100 + p.c;
}

// ------------------------------------------------------------
// 結果の書き出し
// ------------------------------------------------------------
function writeResult_(result, students, L, seed) {
  // 未提出の人は「抽選」と区別する
  students.forEach(function (st) {
    const a = result.byNumber[st.number];
    if (a && a.how === 'random' && !st.submitted) a.unsubmitted = true;
  });

  const sh = sheet_(SHEET.RESULT);
  sh.clear();
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();

  const tz = Session.getScriptTimeZone();
  sh.getRange('A1').setValue('座席決定結果').setFontSize(16).setFontWeight('bold');
  sh.getRange('A2').setValue('実行：' + Utilities.formatDate(new Date(), tz, 'yyyy/MM/dd HH:mm') + '　抽選シード：' + seed)
    .setFontColor('#5b6b77');

  const top = 4;
  const bodyTop = top + 2;
  const lastCol = 1 + L.cols;

  sh.getRange(top, 2).setValue('黒板・教卓');
  sh.getRange(top, 2, 1, L.cols).merge()
    .setBackground(COLORS.board).setFontColor('#eef2e6').setFontWeight('bold')
    .setHorizontalAlignment('center');
  for (let c = 1; c <= L.cols; c++) {
    sh.getRange(top + 1, c + 1).setValue(c + '列');
  }
  sh.getRange(top + 1, 2, 1, L.cols).setHorizontalAlignment('center').setFontColor('#5b6b77');

  const seatTo = {};
  Object.keys(result.byNumber).forEach(function (n) { seatTo[result.byNumber[n].seat] = result.byNumber[n]; });
  const defs = choiceDefs_();
  const kindOf = {};
  defs.forEach(function (d) { kindOf[d.rank] = d.kind; });

  const values = [];
  const bgs = [];
  for (let r = 1; r <= L.rows; r++) {
    const vr = [r + '行'];
    const br = ['#ffffff'];
    for (let c = 1; c <= L.cols; c++) {
      const id = seatId_(c, r);
      if (!L.seatSet.has(id)) { vr.push(''); br.push('#ffffff'); continue; }
      const a = seatTo[id];
      if (!a) { vr.push('（空席）'); br.push(COLORS.empty); continue; }
      vr.push(a.number + '\n' + howText_(a));
      br.push(a.how === 'choice' ? COLORS[kindOf[a.rank]] : COLORS[a.how]);
    }
    values.push(vr);
    bgs.push(br);
  }
  const grid = sh.getRange(bodyTop, 1, L.rows, lastCol);
  grid.setValues(values).setBackgrounds(bgs).setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
  sh.getRange(bodyTop, 1, L.rows, 1).setFontColor('#5b6b77');
  for (let r = 1; r <= L.rows; r++) {
    for (let c = 1; c <= L.cols; c++) {
      if (L.seatSet.has(seatId_(c, r))) {
        sh.getRange(bodyTop + r - 1, c + 1).setBorder(true, true, true, true, false, false, '#9aa7b0', SpreadsheetApp.BorderStyle.SOLID);
      }
    }
  }
  sh.setColumnWidth(1, 44);
  for (let c = 2; c <= lastCol; c++) sh.setColumnWidth(c, 84);
  for (let r = bodyTop; r < bodyTop + L.rows; r++) sh.setRowHeight(r, 50);
  sh.getRange(bodyTop + L.rows, 2).setValue('窓側').setFontColor('#5b6b77');
  sh.getRange(bodyTop + L.rows, lastCol).setValue('廊下側').setFontColor('#5b6b77').setHorizontalAlignment('right');
  if (CONFIG.WINDOW_SIDE === 'right') {
    sh.getRange(bodyTop + L.rows, 2).setValue('廊下側');
    sh.getRange(bodyTop + L.rows, lastCol).setValue('窓側');
  }

  // 凡例と集計
  const legendTop = bodyTop + L.rows + 2;
  const counts = {};
  Object.keys(result.byNumber).forEach(function (n) {
    const a = result.byNumber[n];
    const k = howText_(a);
    counts[k] = (counts[k] || 0) + 1;
  });
  const legend = [
    ['色の意味', ''],
    ['座席の希望（第1〜3）', ''],
    ['小さいエリアの希望', ''],
    ['広いエリアの希望', ''],
    ['希望外（第1希望の近く）', ''],
    ['希望なし・未提出（抽選）', ''],
  ];
  sh.getRange(legendTop, 2, legend.length, 2).setValues(legend);
  sh.getRange(legendTop, 2).setFontWeight('bold');
  [COLORS.seat, COLORS.small, COLORS.large, COLORS.near, COLORS.random].forEach(function (col, i) {
    sh.getRange(legendTop + 1 + i, 1).setBackground(col).setBorder(true, true, true, true, false, false);
  });

  const statTop = legendTop;
  const statCol = 5;
  const statRows = [['かなった希望', '人数']];
  defs.forEach(function (d) {
    const k = '第' + d.rank + '希望';
    if (counts[k]) statRows.push([k, counts[k]]);
  });
  ['希望外', '抽選', '未提出'].forEach(function (k) { if (counts[k]) statRows.push([k, counts[k]]); });
  sh.getRange(statTop, statCol, statRows.length, 2).setValues(statRows);
  sh.getRange(statTop, statCol, 1, 2).setFontWeight('bold');

  // 一覧（右側）
  const listCol = lastCol + 2;
  const stByNum = {};
  students.forEach(function (st) { stByNum[st.number] = st; });
  const list = [['出席番号', '座席', '結果', 'カテゴリ', '点']];
  Object.keys(result.byNumber).map(Number).sort(function (a, b) { return a - b; }).forEach(function (n) {
    const a = result.byNumber[n];
    const p = parseSeatId_(a.seat);
    list.push([n, p.c + '列' + p.r + '行', howText_(a), a.category, a.points]);
  });
  sh.getRange(top, listCol, list.length, 5).setValues(list);
  sh.getRange(top, listCol, 1, 5).setFontWeight('bold').setBackground(COLORS.header);
  sh.setColumnWidth(listCol, 70);
  sh.setColumnWidth(listCol + 1, 80);
  sh.setColumnWidth(listCol + 2, 90);

}

function howText_(a) {
  if (a.how === 'choice') return '第' + a.rank + '希望';
  if (a.how === 'near') return '希望外';
  return a.unsubmitted ? '未提出' : '抽選';
}

function writeLog_(result, students) {
  const sh = sheet_(SHEET.LOG);
  sh.clear();
  const head = ['座席', '決まった人', '優先に使った希望', 'カテゴリ', '点', '決め手', 'ほかに申し込んだ人（番号:希望:カテゴリ:点）', '決まった人の理由'];
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground(COLORS.header);
  sh.setFrozenRows(1);
  const reasonOf = {};
  students.forEach(function (st) {
    st.choices.forEach(function (ch) { reasonOf[st.number + '|' + ch.rank] = ch.reason; });
  });
  if (!result.conflicts.length) {
    sh.getRange(2, 1).setValue('希望が重なった席はありませんでした。');
    return;
  }
  const rows = result.conflicts.map(function (c) {
    const p = parseSeatId_(c.seat);
    return [
      p.c + '列' + p.r + '行',
      c.winner,
      '第' + c.win.rank + '希望',
      c.win.category,
      c.win.points,
      c.decider,
      c.others.map(function (o) { return o.number + ':第' + o.p.rank + ':' + o.p.category + ':' + o.p.points; }).join('　'),
      safeCell_(reasonOf[c.winner + '|' + c.win.rank] || ''),
    ];
  });
  sh.getRange(2, 1, rows.length, head.length).setValues(rows).setVerticalAlignment('top');
  sh.getRange(2, 4, rows.length, 1).setBackgrounds(result.conflicts.map(function (c) { return [COLORS[c.win.category]]; }));
  sh.getRange(2, 7, rows.length, 2).setWrap(true);
  sh.setColumnWidth(6, 200);
  sh.setColumnWidth(7, 320);
  sh.setColumnWidth(8, 320);
}

// ============================================================
// 座席・希望の形
// ============================================================
function seatId_(c, r) { return 'C' + c + 'R' + r; }

function parseSeatId_(id) {
  const m = /^C(\d+)R(\d+)$/.exec(String(id));
  return m ? { c: Number(m[1]), r: Number(m[2]) } : null;
}

function layoutInfo_() {
  const rows = CONFIG.LAYOUT.length;
  const cols = Math.max.apply(null, CONFIG.LAYOUT.map(function (r) { return r.length; }));
  const disabled = new Set(CONFIG.DISABLED_SEATS);
  const seats = [];
  for (let r = 1; r <= rows; r++) {
    for (let c = 1; c <= cols; c++) {
      if (CONFIG.LAYOUT[r - 1][c - 1] === '1' && !disabled.has(seatId_(c, r))) seats.push(seatId_(c, r));
    }
  }
  return { rows: rows, cols: cols, seats: seats, seatSet: new Set(seats) };
}

function choiceDefs_() {
  const defs = [];
  let areaIdx = 0;
  CONFIG.CHOICE_GROUPS.forEach(function (g) {
    const kind = g.type === 'seat' ? 'seat' : (areaIdx++ === 0 ? 'small' : 'large');
    g.ranks.forEach(function (rank) {
      defs.push({ rank: rank, type: g.type, kind: kind, name: g.name, min: g.min, max: g.max });
    });
  });
  return defs.sort(function (a, b) { return a.rank - b.rank; });
}

/** 'C3R2' または 'C1R1:C3R2' を読み取り、席の一覧にする。形が合わなければ null */
function parseSelection_(value, def, L) {
  const v = String(value || '').trim();
  if (def.type === 'seat') {
    const p = parseSeatId_(v);
    if (!p || !L.seatSet.has(v)) return null;
    return { seats: [v], label: p.c + '列' + p.r + '行' };
  }
  const m = /^(C\d+R\d+):(C\d+R\d+)$/.exec(v);
  if (!m) return null;
  const a = parseSeatId_(m[1]);
  const b = parseSeatId_(m[2]);
  const c1 = Math.min(a.c, b.c);
  const c2 = Math.max(a.c, b.c);
  const r1 = Math.min(a.r, b.r);
  const r2 = Math.max(a.r, b.r);
  const seats = [];
  for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) if (L.seatSet.has(seatId_(c, r))) seats.push(seatId_(c, r));
  if (seats.length < def.min || seats.length > def.max) return null;
  const cols = c1 === c2 ? c1 + '列' : c1 + '〜' + c2 + '列';
  const rows = r1 === r2 ? r1 + '行' : r1 + '〜' + r2 + '行';
  return { seats: seats, label: cols + '×' + rows };
}

// ============================================================
// 乱数
// ============================================================
function mulberry32_(seed) {
  let a = seed >>> 0;
  return function () {
    a = (a + 0x6D2B79F5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

function shuffle_(arr, rng) {
  const a = arr.slice();
  for (let i = a.length - 1; i > 0; i--) {
    const j = Math.floor(rng() * (i + 1));
    const t = a[i]; a[i] = a[j]; a[j] = t;
  }
  return a;
}

// ============================================================
// 動作確認用のダミー回答
// ============================================================
function addDummyResponses() {
  const ui = SpreadsheetApp.getUi();
  const ok = ui.alert('ダミー回答',
    '動作確認用の回答を「回答」シートに追加します（備考欄に「ダミー」と入ります）。\n本番の前に、それらの行は必ず削除してください。続けますか？',
    ui.ButtonSet.OK_CANCEL);
  if (ok !== ui.Button.OK) return;

  const s = getSettings_();
  const L = layoutInfo_();
  const defs = choiceDefs_();
  const rng = mulberry32_(Date.now() % 1e9);
  const reasons = [
    '視力が0.3で、後ろの席からだと黒板の小さい字が読めないため',
    '左耳が聞こえにくいので、先生の声が右側から届く位置がいい',
    '前の方だと先生の説明が聞き取りやすく、分からないところをすぐ質問できるため',
    '後ろだと周りが気になって集中できないので、前の方で授業を受けたい',
    '窓際は冬にすきま風が入って寒く、授業に集中しにくいので、廊下側を希望します',
    '午後になると窓から西日が入ってまぶしいため、窓から離れた席がいい',
    'エアコンの風が直接当たると寒いので',
    'なんとなく',
    '友達の近くがいいから',
    '',
  ];
  const now = Date.now();
  const rows = [];
  for (let n = 1; n <= s.studentCount; n++) {
    if (s.excluded.has(n)) continue;
    const row = [new Date(now - (s.studentCount - n + 1) * 1000), n];
    const used = {};
    defs.forEach(function (d) {
      let value = '';
      if (d.type === 'seat') {
        for (let t = 0; t < 10 && !value; t++) {
          const id = L.seats[Math.floor(Math.pow(rng(), 1.6) * L.seats.length)];
          if (!used[id]) { used[id] = true; value = id; }
        }
      } else {
        for (let t = 0; t < 40 && !value; t++) {
          const w = 1 + Math.floor(rng() * (d.max > 6 ? 4 : 3));
          const h = 1 + Math.floor(rng() * (d.max > 6 ? 5 : 3));
          const c1 = 1 + Math.floor(rng() * (L.cols - w + 1));
          const r1 = 1 + Math.floor(rng() * (L.rows - h + 1));
          const v = seatId_(c1, r1) + ':' + seatId_(c1 + w - 1, r1 + h - 1);
          if (parseSelection_(v, d, L)) value = v;
        }
      }
      row.push(value, value ? reasons[Math.floor(rng() * reasons.length)] : '');
    });
    row.push('ダミー');
    rows.push(row);
  }
  const sh = sheet_(SHEET.RESPONSES);
  if (sh.getLastRow() === 0) writeResponseHeader_(sh);
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  toast_('ダミー回答を' + rows.length + '件追加しました。');
}
