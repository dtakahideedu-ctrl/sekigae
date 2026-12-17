/**
 * 席替え希望調査 — Office Scripts 版（Excel の「自動化」タブで実行）
 *
 * Microsoft Forms の回答が同期されている Excel ブックで実行すると、次のシートを作ります。
 *   設定     … 生徒数・欠番・抽選シード・テストモード（初回だけ作成。以後は先生が編集）
 *   名簿     … 出席番号・メールアドレス・個人コード（どれも任意。個人コードを使うときは自動で作られます）
 *   提出一覧 … 番号ごとの提出状況と注意点
 *   評価     … 希望ごとの理由の自動判定（黄色の「手動カテゴリ」「手動点」で直せます）
 *   結果     … 決まった座席表
 *   競合ログ … 希望が重なった席と、決め手
 *
 * 何度実行しても大丈夫です。「評価」で直した値は残り、最後に実行した結果が最新です。
 * 座席の形や希望の種類を変えたときは、フォーム側の config.js と同じ内容にそろえてください。
 */

// ============================================================
// 設定（フォーム側の config.js とそろえる）
// ============================================================
const LAYOUT: string[] = [
  '111111',
  '111111',
  '111111',
  '111111',
  '111111',
  '111111',
  '011110',
];
const DISABLED_SEATS: string[] = [];

const CHOICE_GROUPS: ChoiceGroup[] = [
  { ranks: [1, 2, 3], type: 'seat', name: '座席', min: 1, max: 1 },
  { ranks: [4, 5, 6], type: 'area', name: '小さいエリア', min: 4, max: 6 },
  { ranks: [7, 8, 9, 10], type: 'area', name: '広いエリア', min: 7, max: 20 },
];

// 窓がある側（生徒が黒板を向いたときの左右）。'left' か 'right'
const WINDOW_SIDE: string = 'left';

// 理由の評価
const CATEGORY_POINTS: { [category: string]: number } = { '身体': 300, '学習': 200, '環境': 100, 'その他': 0 };
const QUALITY_POINT: number = 10;     // 具体性・論理性（0〜5）の1段階あたりの点
const ENV_MIN_QUALITY: number = 3;    // 「環境」と認める具体性・論理性の下限
const REASON_MAX: number = 300;

const CATEGORIES: string[] = ['身体', '学習', '環境', 'その他'];
const SHEET = {
  SETTINGS: '設定',
  ROSTER: '名簿',
  SUBMISSIONS: '提出一覧',
  EVAL: '評価',
  RESULT: '結果',
  LOG: '競合ログ',
};
const COLORS: { [key: string]: string } = {
  '身体': '#F8D7D3',
  '学習': '#D5E0F6',
  '環境': '#CFE8E0',
  'その他': '#FFFFFF',
  seat: '#D5E0F6',
  small: '#CFE8E0',
  large: '#F4E3BC',
  near: '#ECEFF1',
  random: '#FFFFFF',
  empty: '#F5F5F5',
  board: '#2E4A3C',
  chalk: '#EEF2E6',
  header: '#E9EEF1',
  manual: '#FFF6D6',
  warn: '#B3261E',
  sub: '#5B6B77',
};

// ============================================================
// 型
// ============================================================
interface ChoiceGroup { ranks: number[]; type: string; name: string; min: number; max: number; }
interface ChoiceDef { rank: number; type: string; kind: string; name: string; min: number; max: number; }
interface Layout { rows: number; cols: number; seats: string[]; seatSet: { [id: string]: boolean }; }
interface Selection { seats: string[]; label: string; }
interface Evaluation { category: string; quality: number; points: number; notes: string[]; flag: boolean; }
interface PosCheck { consistent: string[]; inconsistent: string[]; }
interface Settings {
  studentCount: number;
  excluded: { [n: string]: boolean };
  seed: number | null;
  seedRow: number;
  testMode: boolean;
  tableName: string;
  codeCheck: boolean;
}
interface Roster { byEmail: { [email: string]: number }; codeOf: { [n: string]: string }; }
interface RawResponse { row: number; time: number; timeText: string; email: string; name: string; text: string; }
interface ParsedItem { rank: number; value: string; reason: string; sel: Selection; }
interface Submission {
  number: number;
  time: number;
  row: number;
  timeText: string;
  email: string;
  name: string;
  items: ParsedItem[];
  problems: string[];
}
interface ManualValue { cat: string; pts: number | null; }
interface EvalRow {
  number: number; rank: number; def: ChoiceDef; value: string; sel: Selection; reason: string;
  ev: Evaluation; manualCat: string; manualPts: number | null; category: string; points: number; overlap: number;
}
interface StudentChoice { rank: number; seats: string[]; points: number; category: string; reason: string; }
interface Student { number: number; submitted: boolean; choices: StudentChoice[]; }
interface Prio { points: number; rank: number; category: string; }
interface Assignment {
  number: number; seat: string; how: string; rank: number; category: string; points: number | null; unsubmitted: boolean;
}
interface Contender { number: number; p: Prio; }
interface Conflict { seat: string; winner: number; win: Prio; decider: string; others: Contender[]; }
interface AllocResult { byNumber: { [n: string]: Assignment }; conflicts: Conflict[]; }
type Cell = string | number | boolean;

// ============================================================
// 実行
// ============================================================
function main(workbook: ExcelScript.Workbook) {
  const L = layoutInfo();
  const defs = choiceDefs();
  const settings = readSettings(workbook);
  const roster = readRoster(workbook, settings);

  // 1. 回答を読む
  let raws: RawResponse[];
  if (settings.testMode) {
    raws = dummyResponses(settings, L, defs, roster);
  } else {
    const found = readResponses(workbook, settings.tableName);
    if (!found) {
      console.log('「提出内容」という列のある回答の表が見つかりませんでした。Forms の回答を「Excel で開く」で作ったブックで実行しているか確認してください。' +
        '（表の名前を「設定」の「回答の表」に入れることもできます）');
      return;
    }
    raws = found;
  }

  // 2. 番号ごとに、最後の提出を使う
  const subs = collectSubmissions(raws, roster, settings, L, defs);
  writeSubmissions(workbook, subs, settings);

  // 3. 理由を評価（「評価」で手動で直した値は引き継ぐ）
  const manual = readManual(workbook);
  const rows = buildEvaluation(subs.latest, defs, L, manual);
  writeEvaluation(workbook, rows);

  // 4. 座席を決める
  const students: Student[] = [];
  for (let n = 1; n <= settings.studentCount; n++) {
    if (settings.excluded[String(n)]) continue;
    students.push({
      number: n,
      submitted: !!subs.latest[String(n)],
      choices: rows.filter((r) => r.number === n).map((r) => ({
        rank: r.rank, seats: r.sel.seats, points: r.points, category: r.category, reason: r.reason,
      })),
    });
  }
  if (students.length > L.seats.length) {
    console.log('生徒数（' + students.length + '人）が座席数（' + L.seats.length + '席）より多いため、座席を決められません。「設定」を確認してください。');
    return;
  }
  let seed = settings.seed;
  if (seed === null) {
    seed = Math.floor(Math.random() * 1000000000);
    // 次に実行したときも同じ抽選になるように、設定に書いておく
    workbook.getWorksheet(SHEET.SETTINGS)!.getRangeByIndexes(settings.seedRow, 1, 1, 1).setValue(seed);
  }
  const result = runAllocation(students, L.seats, mulberry32(seed));
  writeResult(workbook, result, students, L, defs, seed, settings.testMode);
  writeLog(workbook, result, students);

  workbook.getWorksheet(SHEET.RESULT)!.activate();
  const submitted = students.filter((s) => s.submitted).length;
  console.log((settings.testMode ? '【テストモード】' : '') + '座席を決めました。提出 ' + submitted + '人／' + students.length +
    '人、重なった席 ' + result.conflicts.length + 'か所、抽選シード ' + seed + '。');
}

// ============================================================
// 設定・名簿
// ============================================================
const SETTING_ROWS: Cell[][] = [
  ['項目', '値', '説明'],
  ['生徒数', 40, '出席番号の上限'],
  ['欠番', '', '座席を決める対象から外す番号（例: 7, 23）'],
  ['抽選シード', '', '同点のときの抽選。空欄なら実行時に自動で入ります。消すと次の実行で抽選し直します'],
  ['テストモード', false, 'TRUE にすると、フォームの回答の代わりにダミー回答で試します（回答の表は変わりません）'],
  ['回答の表', '', '空欄なら「提出内容」という列のある表を自動で探します'],
  ['個人コードで確認', false, 'TRUE にすると、名簿の個人コードと合わない提出は使いません（コードは名簿に自動で作られます）。フォーム側 config.js の ASK_CODE とそろえてください'],
];

function readSettings(wb: ExcelScript.Workbook): Settings {
  let ws = wb.getWorksheet(SHEET.SETTINGS);
  if (!ws) {
    ws = wb.addWorksheet(SHEET.SETTINGS);
    ws.getRangeByIndexes(0, 0, SETTING_ROWS.length, 3).setValues(SETTING_ROWS);
    styleHeader(ws.getRangeByIndexes(0, 0, 1, 3));
    ws.getRangeByIndexes(0, 0, 1, 1).getFormat().setColumnWidth(90);
    ws.getRangeByIndexes(0, 1, 1, 1).getFormat().setColumnWidth(110);
    ws.getRangeByIndexes(0, 2, 1, 1).getFormat().setColumnWidth(480);
  }
  let values = ws.getRangeByIndexes(0, 0, 30, 3).getValues();
  // 新しい版で増えた項目があれば、設定シートの下に足す
  let lastRow = 0;
  values.forEach((r, i) => { if (String(r[0]).trim()) lastRow = i; });
  const keys = values.map((r) => String(r[0]).trim());
  const missing = SETTING_ROWS.slice(1).filter((r) => keys.indexOf(String(r[0])) < 0);
  if (missing.length) {
    ws.getRangeByIndexes(lastRow + 1, 0, missing.length, 3).setValues(missing);
    values = ws.getRangeByIndexes(0, 0, 30, 3).getValues();
  }
  const map: { [key: string]: Cell } = {};
  const rowOf: { [key: string]: number } = {};
  values.forEach((r, i) => {
    const k = String(r[0]).trim();
    if (k) { map[k] = r[1]; rowOf[k] = i; }
  });
  const count = Number(map['生徒数']);
  const seedText = String(map['抽選シード'] === undefined ? '' : map['抽選シード']).trim();
  const excluded: { [n: string]: boolean } = {};
  String(map['欠番'] === undefined ? '' : map['欠番']).split(/[,、，\s]+/).forEach((x) => {
    const n = Number(toHalfWidth(x));
    if (Number.isInteger(n) && n > 0) excluded[String(n)] = true;
  });
  return {
    studentCount: Number.isInteger(count) && count > 0 ? count : 40,
    excluded: excluded,
    seed: seedText !== '' && Number.isFinite(Number(seedText)) ? Math.floor(Number(seedText)) : null,
    seedRow: rowOf['抽選シード'] === undefined ? 3 : rowOf['抽選シード'],
    testMode: isTrue(map['テストモード']),
    tableName: String(map['回答の表'] === undefined ? '' : map['回答の表']).trim(),
    codeCheck: isTrue(map['個人コードで確認']),
  };
}

function isTrue(v: Cell | undefined): boolean {
  if (v === true) return true;
  return /^(true|はい|yes|1|○|〇)$/i.test(String(v === undefined ? '' : v).trim());
}

function toHalfWidth(s: string): string {
  return s.replace(/[０-９]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xFEE0));
}

const ROSTER_HEAD: Cell[] = ['出席番号', 'メールアドレス', '個人コード'];
// 見間違えやすい文字（0 O 1 I L）を除いた英数字
const CODE_CHARS: string = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789';

/**
 * 名簿：A列 出席番号、B列 メールアドレス（任意）、C列 個人コード
 * 「個人コードで確認」が TRUE なら、コードが空の番号に自動でコードを作って書き込む
 */
function readRoster(wb: ExcelScript.Workbook, s: Settings): Roster {
  let ws = wb.getWorksheet(SHEET.ROSTER);
  if (!ws) {
    ws = wb.addWorksheet(SHEET.ROSTER);
    styleHeader(ws.getRangeByIndexes(0, 0, 1, 3));
    ws.getRangeByIndexes(0, 1, 1, 1).getFormat().setColumnWidth(200);
    ws.getRangeByIndexes(0, 2, 1, 1).getFormat().setColumnWidth(80);
  }
  ws.getRangeByIndexes(0, 0, 1, 3).setValues([ROSTER_HEAD]);
  ws.getRangeByIndexes(0, 4, 1, 1).setValue('メールアドレスは、Forms を組織内のユーザーに限ったときだけ使います。個人コードは印刷して切り分け、生徒に配ってください。');

  const used = ws.getUsedRange(true);
  const last = used ? used.getRowIndex() + used.getRowCount() : 0;
  const rows: Cell[][] = last >= 2 ? ws.getRangeByIndexes(1, 0, last - 1, 3).getValues() : [];

  // 番号ごとの行（同じ番号の2行目以降はそのまま残す）
  const byNum: { [n: string]: Cell[] } = {};
  const others: Cell[][] = [];
  rows.forEach((r) => {
    const n = Number(toHalfWidth(String(r[0]).trim()));
    if (Number.isInteger(n) && n > 0 && !byNum[String(n)]) byNum[String(n)] = r.slice(0, 3);
    else if (String(r[0]).trim() || String(r[1]).trim() || String(r[2]).trim()) others.push(r.slice(0, 3));
  });

  let changed = false;
  if (s.codeCheck) {
    const usedCodes: { [c: string]: boolean } = {};
    Object.keys(byNum).forEach((k) => { const c = normCode(String(byNum[k][2])); if (c) usedCodes[c] = true; });
    for (let n = 1; n <= s.studentCount; n++) {
      if (s.excluded[String(n)]) continue;
      const row = byNum[String(n)] || [n, '', ''];
      if (!normCode(String(row[2]))) {
        let code = '';
        while (!code || usedCodes[code]) {
          code = '';
          for (let i = 0; i < 4; i++) code += CODE_CHARS.charAt(Math.floor(Math.random() * CODE_CHARS.length));
        }
        usedCodes[code] = true;
        row[0] = n;
        row[2] = code;
        changed = true;
      }
      byNum[String(n)] = row;
    }
  }
  if (changed) {
    const out: Cell[][] = Object.keys(byNum).map((k) => Number(k)).sort((a, b) => a - b)
      .map((n) => byNum[String(n)]).concat(others);
    ws.getRangeByIndexes(1, 0, out.length, 3).setValues(out);
  }

  const roster: Roster = { byEmail: {}, codeOf: {} };
  Object.keys(byNum).forEach((k) => {
    const r = byNum[k];
    const email = String(r[1]).trim().toLowerCase();
    if (email) roster.byEmail[email] = Number(k);
    const code = normCode(String(r[2]));
    if (code) roster.codeOf[k] = code;
  });
  return roster;
}

/** 個人コード：全角→半角、小文字→大文字、空白なし */
function normCode(v: string): string {
  return String(v === undefined || v === null ? '' : v)
    .replace(/[Ａ-Ｚａ-ｚ０-９]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xFEE0))
    .replace(/\s+/g, '')
    .toUpperCase();
}

// ============================================================
// 回答の読み込み
// ============================================================
function readResponses(wb: ExcelScript.Workbook, tableName: string): RawResponse[] | null {
  const tables = wb.getTables();
  for (let t = 0; t < tables.length; t++) {
    const table = tables[t];
    if (tableName && table.getName() !== tableName && table.getWorksheet().getName() !== tableName) continue;
    const header = table.getHeaderRowRange().getValues()[0].map((h) => String(h).trim());
    const textCol = header.findIndex((h) => h.indexOf('提出内容') >= 0);
    if (textCol < 0) continue;
    const timeCol = header.findIndex((h) => /完了時刻|Completion time/i.test(h));
    const emailCol = header.findIndex((h) => /メール|E-?mail/i.test(h));
    const nameCol = header.findIndex((h) => /^(名前|Name)$/i.test(h));
    const out: RawResponse[] = [];
    if (table.getRowCount() === 0) return out;
    table.getRangeBetweenHeaderAndTotal().getValues().forEach((r, i) => {
      const text = String(r[textCol]).trim();
      if (!text) return;
      const t0 = timeCol >= 0 ? r[timeCol] : '';
      out.push({
        row: i,
        time: typeof t0 === 'number' ? t0 : (Date.parse(String(t0)) || 0),
        timeText: typeof t0 === 'number' ? serialToText(t0) : String(t0),
        email: emailCol >= 0 ? String(r[emailCol]).trim() : '',
        name: nameCol >= 0 ? String(r[nameCol]).trim() : '',
        text: text,
      });
    });
    return out;
  }
  return null;
}

function serialToText(serial: number): string {
  const d = new Date(Math.round((serial - 25569) * 86400000));
  const p = (x: number) => (x < 10 ? '0' : '') + x;
  return (d.getUTCMonth() + 1) + '/' + d.getUTCDate() + ' ' + p(d.getUTCHours()) + ':' + p(d.getUTCMinutes());
}

// ------------------------------------------------------------
// 提出内容の読み取り（フォーム側 app.js の buildFormsText と対応）
// ------------------------------------------------------------
function fnv1a(str: string): string {
  let h = 0x811c9dc5;
  for (let i = 0; i < str.length; i++) {
    h ^= str.charCodeAt(i);
    h = Math.imul(h, 0x01000193) >>> 0;
  }
  return ('0000000' + h.toString(16).toUpperCase()).slice(-8);
}

interface ParsedText {
  number: number | null; personal: string; items: { rank: number; value: string; reason: string }[]; codeOk: boolean; hasCode: boolean;
}

function parseFormsText(text: string): ParsedText {
  const t = String(text).replace(/\r\n?/g, '\n');
  const numM = /出席番号\s*([0-9０-９]+)/.exec(t);
  const personalM = /個人コード\s*[:：]\s*([0-9A-Za-zＡ-Ｚａ-ｚ０-９]+)/.exec(t);
  const items: { rank: number; value: string; reason: string }[] = [];
  const re = /【第\s*([0-9０-９]+)\s*希望】[^〔【]*〔([^〕]*)〕([\s\S]*?)(?=【第\s*[0-9０-９]+\s*希望】|確認コード|$)/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(t)) !== null) {
    items.push({
      rank: Number(toHalfWidth(m[1])),
      value: m[2].replace(/\s/g, '').toUpperCase(),
      reason: m[3].replace(/\s+/g, '　').replace(/^　+|　+$/g, '').slice(0, REASON_MAX),
    });
  }
  const codeM = /確認コード\s*[:：]\s*([0-9A-Fa-f]{8})/.exec(t);
  const number = numM ? Number(toHalfWidth(numM[1])) : null;
  let codeOk = false;
  if (codeM && number !== null) {
    const canonical = number + '|' + items.map((i) => i.rank + ':' + i.value + ':' + i.reason.replace(/\s/g, '')).join('|');
    codeOk = fnv1a(canonical) === codeM[1].toUpperCase();
  }
  return { number: number, personal: personalM ? normCode(personalM[1]) : '', items: items, codeOk: codeOk, hasCode: !!codeM };
}

interface Collected {
  latest: { [n: string]: Submission };
  counts: { [n: string]: number };
  orphans: { raw: RawResponse; problem: string }[];
  rejected: { raw: RawResponse; number: number; problem: string; items: number }[];
}

function collectSubmissions(raws: RawResponse[], roster: Roster, s: Settings, L: Layout, defs: ChoiceDef[]): Collected {
  const useRoster = Object.keys(roster.byEmail).length > 0;
  const latest: { [n: string]: Submission } = {};
  const counts: { [n: string]: number } = {};
  const emailsOf: { [n: string]: { [email: string]: boolean } } = {};
  const orphans: { raw: RawResponse; problem: string }[] = [];
  const rejected: { raw: RawResponse; number: number; problem: string; items: number }[] = [];
  const defByRank: { [rank: string]: ChoiceDef } = {};
  defs.forEach((d) => { defByRank[String(d.rank)] = d; });

  raws.forEach((raw) => {
    const parsed = parseFormsText(raw.text);
    const problems: string[] = [];
    const emailKey = raw.email.toLowerCase();
    let n: number | null = parsed.number;
    if (useRoster && emailKey && roster.byEmail[emailKey] !== undefined) {
      if (n !== null && n !== roster.byEmail[emailKey]) problems.push('提出内容の番号は' + n + '番（名簿の番号を使用）');
      n = roster.byEmail[emailKey];
    } else if (useRoster && emailKey && emailKey !== 'anonymous') {
      problems.push('名簿にないアカウント');
    }
    if (n === null || !Number.isInteger(n) || n < 1 || n > s.studentCount) {
      orphans.push({ raw: raw, problem: '出席番号が読み取れない、または範囲外' });
      return;
    }
    if (s.excluded[String(n)]) {
      orphans.push({ raw: raw, problem: n + '番は欠番に指定されています' });
      return;
    }
    // 個人コードが合わない提出は使わない（ほかの人の番号での提出を防ぐ）
    if (s.codeCheck) {
      const expected = roster.codeOf[String(n)] || '';
      let bad = '';
      if (!parsed.personal) bad = '個人コードがない';
      else if (!expected) bad = '名簿にこの番号の個人コードがない';
      else if (parsed.personal !== expected) bad = '個人コードが違う（' + parsed.personal + '）';
      if (bad) {
        rejected.push({ raw: raw, number: n, problem: bad + '。この提出は使っていません', items: parsed.items.length });
        return;
      }
    }
    if (!parsed.hasCode) problems.push('確認コードがない（貼り付けが途中で切れた可能性）');
    else if (!parsed.codeOk) problems.push('確認コードが合わない（フォームで書き換えた可能性）');

    const items: ParsedItem[] = [];
    const usedSeat: { [v: string]: number } = {};
    const usedRank: { [r: string]: boolean } = {};
    parsed.items.forEach((it) => {
      const def = defByRank[String(it.rank)];
      if (!def || usedRank[String(it.rank)]) { problems.push('第' + it.rank + '希望を読み取れない'); return; }
      const sel = parseSelection(it.value, def, L);
      if (!sel) { problems.push('第' + it.rank + '希望の場所が正しくない（' + it.value + '）'); return; }
      if (def.type === 'seat') {
        if (usedSeat[it.value]) { problems.push('第' + it.rank + '希望が第' + usedSeat[it.value] + '希望と同じ席'); return; }
        usedSeat[it.value] = it.rank;
      }
      usedRank[String(it.rank)] = true;
      items.push({ rank: it.rank, value: it.value, reason: it.reason, sel: sel });
    });
    items.sort((a, b) => a.rank - b.rank);

    const key = String(n);
    counts[key] = (counts[key] || 0) + 1;
    if (emailKey) {
      emailsOf[key] = emailsOf[key] || {};
      emailsOf[key][emailKey] = true;
    }
    const sub: Submission = {
      number: n, time: raw.time, row: raw.row, timeText: raw.timeText, email: raw.email, name: raw.name,
      items: items, problems: problems,
    };
    const prev = latest[key];
    if (!prev || sub.time > prev.time || (sub.time === prev.time && sub.row > prev.row)) latest[key] = sub;
  });

  Object.keys(latest).forEach((k) => {
    const emails = Object.keys(emailsOf[k] || {}).filter((e) => e !== 'anonymous');
    if (emails.length > 1) latest[k].problems.push('別のアカウントからも同じ番号で提出あり（' + emails.join('、') + '）');
  });
  return { latest: latest, counts: counts, orphans: orphans, rejected: rejected };
}

// ============================================================
// 理由の自動評価
//   カテゴリ：身体 ＞ 学習 ＞ 環境（具体性・論理性が十分なもの）＞ その他
//   具体性・論理性：0〜5（長さ・因果の言葉・具体的な物や時間・困りごと・場所との一致）
// ============================================================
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
interface Direction { key: string; re: RegExp; }
const DIRECTIONS: Direction[] = [
  { key: '前', re: /一番前|最前|前の(方|ほう|席|列)|前方|前(列|側|寄り|が|に)/g },
  { key: '後ろ', re: /一番後|最後列|後ろの(方|ほう|席|列)|後方|後ろ(側|寄り|が|に|だと|は)/g },
  { key: '窓側', re: /窓側|窓際|窓ぎわ|窓の(近く|そば|横)|窓に近|窓から/g },
  { key: '廊下側', re: /廊下側|廊下の(近く|そば)|廊下から|ドア(側|の近く|のそば)|出入り?口の(近く|そば)/g },
  { key: '中央', re: /真ん中|中央/g },
];
const AVOID_CUE = /見えにく|見えづら|見えな|読めな|読みにく|読みづら|聞こえにく|聞こえづら|聞こえな|分からな|わからな|寒|暑|まぶし|眩し|うるさ|集中できな|集中しにく|気が散|離れ|避け|嫌|いや|苦手|反射|でき(ない|なく)|しにく|しづら/;
const WANT_CUE = /じゃないと|でないと|でなければ|じゃなきゃ/;
const WANT_END = /がいい|が良い|がよい|を希望|希望|にしたい|に座りたい|になりたい|に行きたい|やすい|やすく/;
// 方向を書いていなくても、理由から自然に決まる場所（視力→前、背が高い→後ろ）
const IMPLIED: Direction[] = [
  { key: '前', re: /視力|目が(悪|わる|弱|よわ)|眼が悪|近視|乱視|弱視|眼鏡|めがね|メガネ|黒板(の字)?が見え|字が見え/ },
  { key: '後ろ', re: /背が(高|たか)|座高が高|身長が高/ },
];

function uniqueMatches(text: string, re: RegExp): string[] {
  const out: string[] = [];
  (text.match(re) || []).forEach((x) => { if (out.indexOf(x) < 0) out.push(x); });
  return out;
}

function evaluateReason(reason: string, sel: Selection, L: Layout): Evaluation {
  const text = String(reason || '').replace(/\s+/g, '');
  const notes: string[] = [];
  if (!text) return { category: 'その他', quality: 0, points: 0, notes: ['理由なし'], flag: false };

  const phys = uniqueMatches(text, KW.physical);
  const learn = uniqueMatches(text, KW.learning);
  const env = uniqueMatches(text, KW.env);
  const improper = uniqueMatches(text, KW.improper);
  const vague = uniqueMatches(text, KW.vague);

  let q = 0;
  const qd: string[] = [];
  const lenPt = (text.length >= 15 ? 1 : 0) + (text.length >= 40 ? 1 : 0);
  if (lenPt) { q += lenPt; qd.push('長さ+' + lenPt); }
  if (KW.causal.test(text)) { q += 1; qd.push('因果+1'); }
  const concreteHits = KW.concrete.filter((re) => re.test(text)).length;
  if (concreteHits) { const p = Math.min(2, concreteHits); q += p; qd.push('具体+' + p); }
  if (KW.effect.test(text)) { q += 1; qd.push('困りごと+1'); }
  if (vague.length) { const p = Math.min(2, vague.length); q -= p; qd.push('あいまい-' + p + '（' + vague.join('・') + '）'); }

  const pos = checkPosition(text, sel, L);
  if (pos.consistent.length && !pos.inconsistent.length) { q += 1; qd.push('場所と一致+1'); }
  if (pos.inconsistent.length) { q -= 2; qd.push('場所と不一致-2'); }
  q = Math.max(0, Math.min(5, q));

  // 学習と環境の両方に触れているときは、多く触れている方を主な理由とみなす
  const learnMain = learn.length > 0 && learn.length >= env.length;
  const mismatch = pos.inconsistent.length > 0;

  let category: string;
  let flag = false;
  if (improper.length) {
    category = 'その他';
    q = 0;
    notes.push('⚠ 不適切な理由の可能性（' + improper.join('・') + '）');
    flag = true;
  } else if (mismatch) {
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
  } else if (env.length && q >= ENV_MIN_QUALITY) {
    category = '環境';
    notes.push('環境：' + env.join('・') + (learn.length ? '（学習：' + learn.join('・') + '）' : ''));
  } else {
    category = 'その他';
    if (env.length) notes.push('環境の言葉あり（' + env.join('・') + '）だが具体性・論理性が不足');
  }
  if (qd.length) notes.push('具体性 ' + qd.join(' '));
  return { category: category, quality: q, points: CATEGORY_POINTS[category] + q * QUALITY_POINT, notes: notes, flag: flag };
}

function checkPosition(text: string, sel: Selection, L: Layout): PosCheck {
  const res: PosCheck = { consistent: [], inconsistent: [] };
  if (!sel || !sel.seats.length) return res;
  let sc = 0;
  let sr = 0;
  sel.seats.forEach((id) => { const p = parseSeatId(id)!; sc += p.c; sr += p.r; });
  const cc = sc / sel.seats.length;
  const cr = sr / sel.seats.length;
  const midR = (1 + L.rows) / 2;
  const midC = (1 + L.cols) / 2;
  const winLeft = WINDOW_SIDE !== 'right';

  // 選んだ場所がその方向に「当てはまる(1)／当てはまらない(-1)／どちらとも言えない(0)」
  const where = (key: string): number => {
    if (key === '前') return cr < midR - 0.4 ? 1 : (cr > midR + 0.4 ? -1 : 0);
    if (key === '後ろ') return cr > midR + 0.4 ? 1 : (cr < midR - 0.4 ? -1 : 0);
    const left = cc < midC - 0.4 ? 1 : (cc > midC + 0.4 ? -1 : 0);
    if (key === '窓側') return winLeft ? left : -left;
    if (key === '廊下側') return winLeft ? -left : left;
    if (key === '中央') return Math.abs(cc - midC) <= 1.01 ? 1 : (Math.abs(cc - midC) >= 2 ? -1 : 0);
    return 0;
  };
  const add = (list: string[], label: string) => { if (list.indexOf(label) < 0) list.push(label); };

  let explicit = false;
  DIRECTIONS.forEach((d) => {
    d.re.lastIndex = 0;
    let m: RegExpExecArray | null;
    while ((m = d.re.exec(text)) !== null) {
      // 「以前」「名前」「午前」「目の前」などの「前」は方向ではない
      if (d.key === '前' && m[0].charAt(0) === '前') {
        const prev1 = text.charAt(m.index - 1);
        const prev2 = text.slice(Math.max(0, m.index - 2), m.index);
        if ('以名午直手事寸'.indexOf(prev1) >= 0 && prev1 !== '' || prev2 === '目の') continue;
      }
      explicit = true;
      const parts = text.slice(m.index + m[0].length).split(/[、。,.！!？?]/);
      let after = parts[0].slice(0, 20);
      if (!AVOID_CUE.test(after) && !WANT_END.test(after) && parts.length > 1) after = (parts[0] + parts[1]).slice(0, 26);
      const avoid = AVOID_CUE.test(after) && !WANT_CUE.test(after);
      const w = where(d.key);
      if (w === 0) continue;
      const ok = avoid ? w < 0 : w > 0;
      const label = avoid ? d.key + 'を避けたい' : d.key + 'を希望';
      add(ok ? res.consistent : res.inconsistent, label);
    }
  });
  if (!explicit) {
    IMPLIED.forEach((d) => {
      if (!d.re.test(text)) return;
      const w = where(d.key);
      if (w > 0) add(res.consistent, d.key + 'が合う理由');
      if (w < 0) add(res.inconsistent, d.key + 'が合う理由なのに' + (d.key === '前' ? '後方' : '前方') + 'の場所');
    });
  }
  return res;
}

// ============================================================
// 評価シート
// ============================================================
const EVAL_HEAD: string[] = ['出席番号', '希望', '種類', '場所', '席数', '理由', '自動判定', '具体性・論理性(0-5)',
  '自動点', '判定の根拠', '手動カテゴリ', '手動点', '最終カテゴリ', '最終点', '重なっている人数'];

function manualKey(n: Cell, rank: Cell, label: Cell, reason: Cell): string {
  return [String(n), String(rank), String(label), String(reason)].join('|');
}

function readManual(wb: ExcelScript.Workbook): { [key: string]: ManualValue } {
  const out: { [key: string]: ManualValue } = {};
  const ws = wb.getWorksheet(SHEET.EVAL);
  if (!ws) return out;
  const used = ws.getUsedRange(true);
  if (!used) return out;
  const last = used.getRowIndex() + used.getRowCount();
  if (last < 2) return out;
  ws.getRangeByIndexes(1, 0, last - 1, 12).getValues().forEach((r) => {
    const cat = String(r[10]).trim();
    const ptsText = String(r[11]).trim();
    if (!cat && !ptsText) return;
    out[manualKey(r[0], r[1], r[3], r[5])] = {
      cat: CATEGORIES.indexOf(cat) >= 0 ? cat : '',
      pts: ptsText !== '' && Number.isFinite(Number(ptsText)) ? Number(ptsText) : null,
    };
  });
  return out;
}

function buildEvaluation(latest: { [n: string]: Submission }, defs: ChoiceDef[], L: Layout,
  manual: { [key: string]: ManualValue }): EvalRow[] {
  const defByRank: { [rank: string]: ChoiceDef } = {};
  defs.forEach((d) => { defByRank[String(d.rank)] = d; });
  const rows: EvalRow[] = [];
  Object.keys(latest).map((k) => Number(k)).sort((a, b) => a - b).forEach((n) => {
    latest[String(n)].items.forEach((it) => {
      const def = defByRank[String(it.rank)];
      const ev = evaluateReason(it.reason, it.sel, L);
      const m = manual[manualKey(n, it.rank, it.sel.label, it.reason)];
      const mCat = m ? m.cat : '';
      const mPts = m ? m.pts : null;
      const points = mPts !== null ? mPts : (mCat ? CATEGORY_POINTS[mCat] + ev.quality * QUALITY_POINT : ev.points);
      rows.push({
        number: n, rank: it.rank, def: def, value: it.value, sel: it.sel, reason: it.reason, ev: ev,
        manualCat: mCat, manualPts: mPts, category: mCat || ev.category, points: points, overlap: 0,
      });
    });
  });
  // 同じ席を含む希望を出している、ほかの生徒の人数
  const owners: { [seat: string]: { [n: string]: boolean } } = {};
  rows.forEach((r) => r.sel.seats.forEach((s) => { owners[s] = owners[s] || {}; owners[s][String(r.number)] = true; }));
  rows.forEach((r) => {
    const others: { [n: string]: boolean } = {};
    r.sel.seats.forEach((s) => Object.keys(owners[s]).forEach((k) => { if (k !== String(r.number)) others[k] = true; }));
    r.overlap = Object.keys(others).length;
  });
  return rows;
}

function writeEvaluation(wb: ExcelScript.Workbook, rows: EvalRow[]) {
  const ws = resetSheet(wb, SHEET.EVAL);
  ws.getRangeByIndexes(0, 0, 1, EVAL_HEAD.length).setValues([EVAL_HEAD]);
  styleHeader(ws.getRangeByIndexes(0, 0, 1, EVAL_HEAD.length));
  ws.getRangeByIndexes(0, 10, 1, 2).getFormat().getFill().setColor(COLORS.manual);
  ws.getFreezePanes().freezeRows(1);
  const widths = [56, 40, 80, 110, 40, 300, 64, 70, 50, 300, 80, 56, 70, 56, 70];
  widths.forEach((w, i) => ws.getRangeByIndexes(0, i, 1, 1).getFormat().setColumnWidth(w));
  if (!rows.length) return;

  const data: Cell[][] = rows.map((r) => [
    r.number, r.rank, r.def.name, r.sel.label, r.sel.seats.length, safeCell(r.reason),
    r.ev.category, r.ev.quality, r.ev.points, r.ev.notes.join(' / '),
    r.manualCat, r.manualPts === null ? '' : r.manualPts, r.category, r.points, r.overlap,
  ]);
  const body = ws.getRangeByIndexes(1, 0, data.length, EVAL_HEAD.length);
  body.setValues(data);
  body.getFormat().setVerticalAlignment(ExcelScript.VerticalAlignment.top);
  ws.getRangeByIndexes(1, 5, data.length, 1).getFormat().setWrapText(true);
  ws.getRangeByIndexes(1, 9, data.length, 1).getFormat().setWrapText(true);
  ws.getRangeByIndexes(1, 9, data.length, 1).getFormat().getFont().setColor(COLORS.sub);
  ws.getRangeByIndexes(1, 10, data.length, 2).getFormat().getFill().setColor(COLORS.manual);
  ws.getRangeByIndexes(1, 10, data.length, 1).getDataValidation().setRule({
    list: { inCellDropDown: true, source: CATEGORIES.join(',') },
  });
  ws.getRangeByIndexes(1, 13, data.length, 1).getFormat().getFont().setBold(true);
  // カテゴリの色（同じ色が続くところはまとめて塗る）
  paintRuns(ws, 12, rows.map((r) => COLORS[r.category]));
  rows.forEach((r, i) => {
    if (r.ev.flag) ws.getRangeByIndexes(i + 1, 9, 1, 1).getFormat().getFont().setColor(COLORS.warn);
  });
}

function paintRuns(ws: ExcelScript.Worksheet, col: number, colors: string[]) {
  let start = 0;
  for (let i = 1; i <= colors.length; i++) {
    if (i === colors.length || colors[i] !== colors[start]) {
      if (colors[start] !== COLORS['その他']) {
        ws.getRangeByIndexes(start + 1, col, i - start, 1).getFormat().getFill().setColor(colors[start]);
      }
      start = i;
    }
  }
}

// ============================================================
// 提出一覧
// ============================================================
function writeSubmissions(wb: ExcelScript.Workbook, c: Collected, s: Settings) {
  const ws = resetSheet(wb, SHEET.SUBMISSIONS);
  const head = ['出席番号', '状態', '最終提出', '名前', 'メール', '提出回数', '希望の数', '注意'];
  ws.getRangeByIndexes(0, 0, 1, head.length).setValues([head]);
  styleHeader(ws.getRangeByIndexes(0, 0, 1, head.length));
  ws.getFreezePanes().freezeRows(1);
  const data: Cell[][] = [];
  for (let n = 1; n <= s.studentCount; n++) {
    if (s.excluded[String(n)]) continue;
    const sub = c.latest[String(n)];
    if (!sub) { data.push([n, '未提出', '', '', '', 0, 0, '']); continue; }
    data.push([n, sub.problems.length ? '要確認' : '提出済', sub.timeText, sub.name, sub.email,
      c.counts[String(n)] || 1, sub.items.length, safeCell(sub.problems.join(' / '))]);
  }
  c.rejected.forEach((o) => data.push([o.number, '無効', o.raw.timeText, o.raw.name, o.raw.email, '', o.items, o.problem]));
  c.orphans.forEach((o) => data.push(['?', '要確認', o.raw.timeText, o.raw.name, o.raw.email, 1, 0, o.problem]));
  if (data.length) {
    ws.getRangeByIndexes(1, 0, data.length, head.length).setValues(data);
    data.forEach((r, i) => {
      if (r[1] === '未提出') ws.getRangeByIndexes(i + 1, 1, 1, 1).getFormat().getFont().setColor(COLORS.sub);
      if (r[1] === '要確認' || r[1] === '無効') ws.getRangeByIndexes(i + 1, 1, 1, 1).getFormat().getFont().setColor(COLORS.warn);
    });
  }
  const widths = [56, 56, 90, 100, 200, 56, 56, 420];
  widths.forEach((w, i) => ws.getRangeByIndexes(0, i, 1, 1).getFormat().setColumnWidth(w));
  ws.getRangeByIndexes(1, 7, Math.max(1, data.length), 1).getFormat().setWrapText(true);
}

// ============================================================
// 座席の割り当て（受け入れ保留方式）
//   生徒は希望の順に席へ申し込み、席は「より優先度の高い生徒」を残す。
//   優先度 = 理由の最終点 → 希望の順位 → 抽選
// ============================================================
function runAllocation(students: Student[], seatList: string[], rng: () => number): AllocResult {
  const seatSet: { [s: string]: boolean } = {};
  seatList.forEach((s) => { seatSet[s] = true; });

  const order = shuffle(students.map((s) => s.number), rng);
  const lot: { [n: string]: number } = {};
  order.forEach((n, i) => { lot[String(n)] = i; });

  // 人気度（エリア希望の人は、人気の低い席から申し込む）
  const demand: { [s: string]: number } = {};
  seatList.forEach((s) => { demand[s] = 0; });
  students.forEach((st) => st.choices.forEach((ch) => {
    const w = 1 / ch.seats.length;
    ch.seats.forEach((s) => { if (seatSet[s]) demand[s] += w; });
  }));

  const prefs: { [n: string]: string[] } = {};
  const prio: { [n: string]: { [s: string]: Prio } } = {};
  students.forEach((st) => {
    const key = String(st.number);
    const list: string[] = [];
    const seen: { [s: string]: boolean } = {};
    prio[key] = {};
    st.choices.slice().sort((a, b) => a.rank - b.rank).forEach((ch) => {
      let seats = ch.seats.filter((s) => seatSet[s]);
      if (seats.length > 1) {
        const tie: { [s: string]: number } = {};
        seats.forEach((s) => { tie[s] = rng(); });
        seats = seats.slice().sort((a, b) => (demand[a] - demand[b]) || (tie[a] - tie[b]));
      }
      seats.forEach((s) => {
        const cand: Prio = { points: ch.points, rank: ch.rank, category: ch.category };
        const cur = prio[key][s];
        if (!cur || cand.points > cur.points || (cand.points === cur.points && cand.rank < cur.rank)) prio[key][s] = cand;
        if (!seen[s]) { seen[s] = true; list.push(s); }
      });
    });
    prefs[key] = list;
  });

  const beats = (a: number, b: number, s: string): boolean => {
    const pa = prio[String(a)][s];
    const pb = prio[String(b)][s];
    if (pa.points !== pb.points) return pa.points > pb.points;
    if (pa.rank !== pb.rank) return pa.rank < pb.rank;
    return lot[String(a)] < lot[String(b)];
  };

  const holder: { [s: string]: number } = {};
  const assigned: { [n: string]: string } = {};
  const next: { [n: string]: number } = {};
  const proposers: { [s: string]: number[] } = {};
  const queue: number[] = order.filter((n) => prefs[String(n)].length > 0);
  queue.forEach((n) => { next[String(n)] = 0; });

  while (queue.length) {
    const n = queue.shift()!;
    const key = String(n);
    const list = prefs[key];
    while (next[key] < list.length) {
      const s = list[next[key]++];
      (proposers[s] = proposers[s] || []).push(n);
      const h = holder[s];
      if (h === undefined) {
        holder[s] = n;
        assigned[key] = s;
        break;
      }
      if (beats(n, h, s)) {
        holder[s] = n;
        assigned[key] = s;
        delete assigned[String(h)];
        queue.push(h);
        break;
      }
    }
  }

  const byNumber: { [n: string]: Assignment } = {};
  students.forEach((st) => {
    const key = String(st.number);
    const s = assigned[key];
    if (s === undefined) return;
    let bestRank = 0;
    for (let i = 0; i < st.choices.length; i++) {
      const ch = st.choices[i];
      if (ch.seats.indexOf(s) >= 0 && (bestRank === 0 || ch.rank < bestRank)) bestRank = ch.rank;
    }
    byNumber[key] = {
      number: st.number, seat: s, how: 'choice', rank: bestRank,
      category: prio[key][s].category, points: prio[key][s].points, unsubmitted: false,
    };
  });

  // 希望がかなわなかった人：第1希望に近い空席へ。希望なし・未提出：残りから抽選
  const free = seatList.filter((s) => holder[s] === undefined);
  const stByNum: { [n: string]: Student } = {};
  students.forEach((st) => { stByNum[String(st.number)] = st; });
  const rest = order.filter((n) => !byNumber[String(n)]);
  rest.filter((n) => stByNum[String(n)].choices.length > 0).forEach((n) => {
    const first = stByNum[String(n)].choices.slice().sort((a, b) => a.rank - b.rank)[0];
    let tc = 0;
    let tr = 0;
    first.seats.forEach((id) => { const p = parseSeatId(id)!; tc += p.c; tr += p.r; });
    tc /= first.seats.length;
    tr /= first.seats.length;
    let bestIdx = 0;
    let bestD = Infinity;
    free.forEach((s, i) => {
      const p = parseSeatId(s)!;
      const d = Math.pow(p.c - tc, 2) + Math.pow(p.r - tr, 2) + rng() * 1e-6;
      if (d < bestD) { bestD = d; bestIdx = i; }
    });
    const seat = free.splice(bestIdx, 1)[0];
    byNumber[String(n)] = { number: n, seat: seat, how: 'near', rank: 0, category: '', points: null, unsubmitted: false };
  });
  rest.filter((n) => stByNum[String(n)].choices.length === 0).forEach((n) => {
    const seat = free.splice(Math.floor(rng() * free.length), 1)[0];
    byNumber[String(n)] = {
      number: n, seat: seat, how: 'random', rank: 0, category: '', points: null, unsubmitted: !stByNum[String(n)].submitted,
    };
  });

  // 競合（2人以上が申し込んだ席）
  const conflicts: Conflict[] = [];
  Object.keys(proposers).forEach((s) => {
    const ps = proposers[s];
    if (ps.length < 2) return;
    const winner = holder[s];
    const others = ps.filter((n) => n !== winner).sort((a, b) => (beats(a, b, s) ? -1 : 1));
    const w = prio[String(winner)][s];
    const l = prio[String(others[0])][s];
    let decider: string;
    if (w.points !== l.points && w.category !== l.category) decider = 'カテゴリ（' + w.category + ' ＞ ' + l.category + '）';
    else if (w.points !== l.points) decider = '理由の評価点（' + w.points + ' ＞ ' + l.points + '）';
    else if (w.rank !== l.rank) decider = '希望の順位（第' + w.rank + ' ＞ 第' + l.rank + '）';
    else decider = '抽選';
    conflicts.push({
      seat: s, winner: winner, win: w, decider: decider,
      others: others.map((n) => ({ number: n, p: prio[String(n)][s] })),
    });
  });
  conflicts.sort((a, b) => seatOrder(a.seat) - seatOrder(b.seat));
  return { byNumber: byNumber, conflicts: conflicts };
}

function seatOrder(id: string): number {
  const p = parseSeatId(id)!;
  return p.r * 100 + p.c;
}

// ============================================================
// 結果・競合ログ
// ============================================================
function howText(a: Assignment): string {
  if (a.how === 'choice') return '第' + a.rank + '希望';
  if (a.how === 'near') return '希望外';
  return a.unsubmitted ? '未提出' : '抽選';
}

function writeResult(wb: ExcelScript.Workbook, result: AllocResult, students: Student[], L: Layout,
  defs: ChoiceDef[], seed: number, testMode: boolean) {
  const ws = resetSheet(wb, SHEET.RESULT);
  const kindOf: { [rank: string]: string } = {};
  defs.forEach((d) => { kindOf[String(d.rank)] = d.kind; });

  ws.getRangeByIndexes(0, 0, 2, 1).setValues([
    [(testMode ? '【テストモード】' : '') + '座席決定結果'],
    ['実行：' + nowText() + '　抽選シード：' + seed],
  ]);
  ws.getRangeByIndexes(0, 0, 1, 1).getFormat().getFont().setSize(16);
  ws.getRangeByIndexes(0, 0, 1, 1).getFormat().getFont().setBold(true);
  ws.getRangeByIndexes(1, 0, 1, 1).getFormat().getFont().setColor(COLORS.sub);

  const top = 3;               // 黒板の行（0始まり）
  const bodyTop = top + 2;     // 座席の1行目
  const board = ws.getRangeByIndexes(top, 1, 1, L.cols);
  ws.getRangeByIndexes(top, 1, 1, 1).setValue('黒板・教卓');
  board.merge(false);
  board.getFormat().getFill().setColor(COLORS.board);
  board.getFormat().getFont().setColor(COLORS.chalk);
  board.getFormat().getFont().setBold(true);
  board.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);

  const colHead: Cell[] = [];
  for (let c = 1; c <= L.cols; c++) colHead.push(c + '列');
  const ch = ws.getRangeByIndexes(top + 1, 1, 1, L.cols);
  ch.setValues([colHead]);
  ch.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);
  ch.getFormat().getFont().setColor(COLORS.sub);

  const seatTo: { [s: string]: Assignment } = {};
  Object.keys(result.byNumber).forEach((k) => { seatTo[result.byNumber[k].seat] = result.byNumber[k]; });

  const values: Cell[][] = [];
  const fills: string[][] = [];
  for (let r = 1; r <= L.rows; r++) {
    const vr: Cell[] = [r + '行'];
    const fr: string[] = [''];
    for (let c = 1; c <= L.cols; c++) {
      const id = seatId(c, r);
      if (!L.seatSet[id]) { vr.push(''); fr.push(''); continue; }
      const a = seatTo[id];
      if (!a) { vr.push('（空席）'); fr.push(COLORS.empty); continue; }
      vr.push(a.number + '\n' + howText(a));
      fr.push(a.how === 'choice' ? COLORS[kindOf[String(a.rank)]] : COLORS[a.how]);
    }
    values.push(vr);
    fills.push(fr);
  }
  const grid = ws.getRangeByIndexes(bodyTop, 0, L.rows, L.cols + 1);
  grid.setValues(values);
  grid.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);
  grid.getFormat().setVerticalAlignment(ExcelScript.VerticalAlignment.center);
  grid.getFormat().setWrapText(true);
  grid.getFormat().setRowHeight(40);
  ws.getRangeByIndexes(bodyTop, 0, L.rows, 1).getFormat().getFont().setColor(COLORS.sub);
  fills.forEach((fr, ri) => fr.forEach((color, ci) => {
    if (color && color !== '#FFFFFF') ws.getRangeByIndexes(bodyTop + ri, ci, 1, 1).getFormat().getFill().setColor(color);
  }));
  // 座席のある所だけ罫線（横に続く席をまとめて引く）
  for (let r = 1; r <= L.rows; r++) {
    let c = 1;
    while (c <= L.cols) {
      if (!L.seatSet[seatId(c, r)]) { c++; continue; }
      let e = c;
      while (e + 1 <= L.cols && L.seatSet[seatId(e + 1, r)]) e++;
      const run = ws.getRangeByIndexes(bodyTop + r - 1, c, 1, e - c + 1);
      [ExcelScript.BorderIndex.edgeTop, ExcelScript.BorderIndex.edgeBottom, ExcelScript.BorderIndex.edgeLeft,
        ExcelScript.BorderIndex.edgeRight].forEach((b) => run.getFormat().getRangeBorder(b).setStyle(ExcelScript.BorderLineStyle.continuous));
      if (e > c) run.getFormat().getRangeBorder(ExcelScript.BorderIndex.insideVertical).setStyle(ExcelScript.BorderLineStyle.continuous);
      c = e + 1;
    }
  }
  ws.getRangeByIndexes(0, 0, 1, 1).getFormat().setColumnWidth(36);
  ws.getRangeByIndexes(0, 1, 1, L.cols).getFormat().setColumnWidth(64);
  const sideRow = ws.getRangeByIndexes(bodyTop + L.rows, 1, 1, L.cols);
  const sides: Cell[] = [];
  for (let c = 1; c <= L.cols; c++) sides.push('');
  sides[0] = WINDOW_SIDE === 'right' ? '廊下側' : '窓側';
  sides[L.cols - 1] = WINDOW_SIDE === 'right' ? '窓側' : '廊下側';
  sideRow.setValues([sides]);
  sideRow.getFormat().getFont().setColor(COLORS.sub);

  // 凡例と集計
  const legendTop = bodyTop + L.rows + 2;
  const legend: Cell[][] = [
    ['', '色の意味'], ['', '座席の希望（第1〜3）'], ['', '小さいエリアの希望'], ['', '広いエリアの希望'],
    ['', '希望外（第1希望の近く）'], ['', '希望なし・未提出（抽選）'],
  ];
  ws.getRangeByIndexes(legendTop, 0, legend.length, 2).setValues(legend);
  ws.getRangeByIndexes(legendTop, 1, 1, 1).getFormat().getFont().setBold(true);
  [COLORS.seat, COLORS.small, COLORS.large, COLORS.near, COLORS.random].forEach((col, i) => {
    const cell = ws.getRangeByIndexes(legendTop + 1 + i, 0, 1, 1);
    cell.getFormat().getFill().setColor(col);
    cell.getFormat().getRangeBorder(ExcelScript.BorderIndex.edgeBottom).setStyle(ExcelScript.BorderLineStyle.continuous);
  });

  const counts: { [k: string]: number } = {};
  Object.keys(result.byNumber).forEach((k) => {
    const t = howText(result.byNumber[k]);
    counts[t] = (counts[t] || 0) + 1;
  });
  const stat: Cell[][] = [['かなった希望', '人数']];
  defs.forEach((d) => { const k = '第' + d.rank + '希望'; if (counts[k]) stat.push([k, counts[k]]); });
  ['希望外', '抽選', '未提出'].forEach((k) => { if (counts[k]) stat.push([k, counts[k]]); });
  ws.getRangeByIndexes(legendTop, 4, stat.length, 2).setValues(stat);
  ws.getRangeByIndexes(legendTop, 4, 1, 2).getFormat().getFont().setBold(true);

  // 一覧（右側）
  const listCol = L.cols + 2;
  const list: Cell[][] = [['出席番号', '座席', '結果', 'カテゴリ', '点']];
  students.map((s) => s.number).sort((a, b) => a - b).forEach((n) => {
    const a = result.byNumber[String(n)];
    if (!a) return;
    const p = parseSeatId(a.seat)!;
    list.push([n, p.c + '列' + p.r + '行', howText(a), a.category, a.points === null ? '' : a.points]);
  });
  ws.getRangeByIndexes(top, listCol, list.length, 5).setValues(list);
  styleHeader(ws.getRangeByIndexes(top, listCol, 1, 5));
  ws.getRangeByIndexes(0, listCol, 1, 5).getFormat().setColumnWidth(60);
}

function writeLog(wb: ExcelScript.Workbook, result: AllocResult, students: Student[]) {
  const ws = resetSheet(wb, SHEET.LOG);
  const head = ['座席', '決まった人', '優先に使った希望', 'カテゴリ', '点', '決め手', 'ほかに申し込んだ人（番号:希望:カテゴリ:点）', '決まった人の理由'];
  ws.getRangeByIndexes(0, 0, 1, head.length).setValues([head]);
  styleHeader(ws.getRangeByIndexes(0, 0, 1, head.length));
  ws.getFreezePanes().freezeRows(1);
  const widths = [64, 64, 90, 56, 40, 190, 320, 320];
  widths.forEach((w, i) => ws.getRangeByIndexes(0, i, 1, 1).getFormat().setColumnWidth(w));
  if (!result.conflicts.length) {
    ws.getRangeByIndexes(1, 0, 1, 1).setValue('希望が重なった席はありませんでした。');
    return;
  }
  const reasonOf: { [k: string]: string } = {};
  students.forEach((st) => st.choices.forEach((ch) => { reasonOf[st.number + '|' + ch.rank] = ch.reason; }));
  const rows: Cell[][] = result.conflicts.map((c) => {
    const p = parseSeatId(c.seat)!;
    return [
      p.c + '列' + p.r + '行', c.winner, '第' + c.win.rank + '希望', c.win.category, c.win.points, c.decider,
      c.others.map((o) => o.number + ':第' + o.p.rank + ':' + o.p.category + ':' + o.p.points).join('　'),
      safeCell(reasonOf[c.winner + '|' + c.win.rank] || ''),
    ];
  });
  const body = ws.getRangeByIndexes(1, 0, rows.length, head.length);
  body.setValues(rows);
  body.getFormat().setVerticalAlignment(ExcelScript.VerticalAlignment.top);
  ws.getRangeByIndexes(1, 6, rows.length, 2).getFormat().setWrapText(true);
  paintRuns(ws, 3, result.conflicts.map((c) => COLORS[c.win.category]));
}

// ============================================================
// 座席・希望の形
// ============================================================
function seatId(c: number, r: number): string { return 'C' + c + 'R' + r; }

function parseSeatId(id: string): { c: number; r: number } | null {
  const m = /^C(\d+)R(\d+)$/.exec(String(id));
  return m ? { c: Number(m[1]), r: Number(m[2]) } : null;
}

function layoutInfo(): Layout {
  const rows = LAYOUT.length;
  const cols = Math.max(...LAYOUT.map((r) => r.length));
  const seats: string[] = [];
  const seatSet: { [id: string]: boolean } = {};
  for (let r = 1; r <= rows; r++) {
    for (let c = 1; c <= cols; c++) {
      const id = seatId(c, r);
      if (LAYOUT[r - 1].charAt(c - 1) === '1' && DISABLED_SEATS.indexOf(id) < 0) { seats.push(id); seatSet[id] = true; }
    }
  }
  return { rows: rows, cols: cols, seats: seats, seatSet: seatSet };
}

function choiceDefs(): ChoiceDef[] {
  const defs: ChoiceDef[] = [];
  let areaIdx = 0;
  CHOICE_GROUPS.forEach((g) => {
    const kind = g.type === 'seat' ? 'seat' : (areaIdx++ === 0 ? 'small' : 'large');
    g.ranks.forEach((rank) => defs.push({ rank: rank, type: g.type, kind: kind, name: g.name, min: g.min, max: g.max }));
  });
  return defs.sort((a, b) => a.rank - b.rank);
}

/** 'C3R2' または 'C1R1:C3R2' を読み取って席の一覧にする。形が合わなければ null */
function parseSelection(value: string, def: ChoiceDef, L: Layout): Selection | null {
  const v = String(value || '').trim();
  if (def.type === 'seat') {
    const p = parseSeatId(v);
    if (!p || !L.seatSet[v]) return null;
    return { seats: [v], label: p.c + '列' + p.r + '行' };
  }
  const m = /^(C\d+R\d+):(C\d+R\d+)$/.exec(v);
  if (!m) return null;
  const a = parseSeatId(m[1])!;
  const b = parseSeatId(m[2])!;
  const c1 = Math.min(a.c, b.c);
  const c2 = Math.max(a.c, b.c);
  const r1 = Math.min(a.r, b.r);
  const r2 = Math.max(a.r, b.r);
  const seats: string[] = [];
  for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) if (L.seatSet[seatId(c, r)]) seats.push(seatId(c, r));
  if (seats.length < def.min || seats.length > def.max) return null;
  const cols = c1 === c2 ? c1 + '列' : c1 + '〜' + c2 + '列';
  const rows = r1 === r2 ? r1 + '行' : r1 + '〜' + r2 + '行';
  return { seats: seats, label: cols + '×' + rows };
}

// ============================================================
// テストモード用のダミー回答（フォームと同じ形の文面を作る）
// ============================================================
function dummyResponses(s: Settings, L: Layout, defs: ChoiceDef[], roster: Roster): RawResponse[] {
  const rng = mulberry32(20261217);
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
  const out: RawResponse[] = [];
  for (let n = 1; n <= s.studentCount; n++) {
    if (s.excluded[String(n)] || rng() < 0.08) continue;
    const items: { rank: number; value: string; label: string; reason: string }[] = [];
    const used: { [v: string]: boolean } = {};
    defs.forEach((d) => {
      let value = '';
      for (let t = 0; t < 40 && !value; t++) {
        if (d.type === 'seat') {
          const id = L.seats[Math.floor(Math.pow(rng(), 1.6) * L.seats.length)];
          if (!used[id]) { used[id] = true; value = id; }
        } else {
          const w = 1 + Math.floor(rng() * (d.max > 6 ? 4 : 3));
          const h = 1 + Math.floor(rng() * (d.max > 6 ? 5 : 3));
          const c1 = 1 + Math.floor(rng() * (L.cols - w + 1));
          const r1 = 1 + Math.floor(rng() * (L.rows - h + 1));
          const v = seatId(c1, r1) + ':' + seatId(c1 + w - 1, r1 + h - 1);
          if (parseSelection(v, d, L)) value = v;
        }
      }
      if (!value || rng() < 0.15) return;
      items.push({ rank: d.rank, value: value, label: parseSelection(value, d, L)!.label, reason: reasons[Math.floor(rng() * reasons.length)] });
    });
    const canonical = n + '|' + items.map((i) => i.rank + ':' + i.value + ':' + i.reason.replace(/\s/g, '')).join('|');
    const lines = ['席替え希望｜出席番号' + n];
    if (s.codeCheck) lines.push('個人コード：' + (roster.codeOf[String(n)] || ''));
    items.forEach((i) => lines.push('【第' + i.rank + '希望】' + i.label + '〔' + i.value + '〕' + i.reason));
    lines.push('確認コード：' + fnv1a(canonical));
    out.push({ row: n, time: n, timeText: '（ダミー）', email: '', name: 'ダミー' + n, text: lines.join('\n') });
  }
  return out;
}

// ============================================================
// 小物
// ============================================================
function resetSheet(wb: ExcelScript.Workbook, name: string): ExcelScript.Worksheet {
  const old = wb.getWorksheet(name);
  if (old) old.delete();
  return wb.addWorksheet(name);
}

function styleHeader(range: ExcelScript.Range) {
  range.getFormat().getFont().setBold(true);
  range.getFormat().getFill().setColor(COLORS.header);
}

// 「=」などで始まる文字が数式として扱われないようにする
function safeCell(text: string): string {
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}

function nowText(): string {
  const d = new Date();
  const p = (x: number) => (x < 10 ? '0' : '') + x;
  return d.getFullYear() + '/' + p(d.getMonth() + 1) + '/' + p(d.getDate()) + ' ' + p(d.getHours()) + ':' + p(d.getMinutes());
}

function mulberry32(seed: number): () => number {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6D2B79F5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

function shuffle(arr: number[], rng: () => number): number[] {
  const a = arr.slice();
  for (let i = a.length - 1; i > 0; i--) {
    const j = Math.floor(rng() * (i + 1));
    const t = a[i];
    a[i] = a[j];
    a[j] = t;
  }
  return a;
}
