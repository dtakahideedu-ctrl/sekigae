/*
 * 席替え希望調査 — 設定ファイル
 * ここだけ書き換えれば、多くの調整ができます。
 * ※ 座席の形（LAYOUT / DISABLED_SEATS）と希望の種類（CHOICE_GROUPS）を変えたときは、
 *   Apps Script（gas/Code.gs）の CONFIG も同じ内容にそろえてください。
 */
window.SEKIGAE_CONFIG = {
  // ── 提出先（どちらか一方を入れます。両方空欄だとデモ表示になり、保存されません）──

  // Microsoft 365 で使うとき：Microsoft Forms の「事前入力済みリンク」
  //（「提出内容」の欄に X と入れて取得したもの）を貼ります。
  FORMS_URL: 'https://forms.cloud.microsoft/Pages/ResponsePage.aspx?id=3mVTtRa5_UCS25Lye5qk4ksx4v_qeGhMu0973fdvuABUMkRXRDdPMU1WNDBaVUpTQzBTUzBOWjZaNy4u&re5706bcc737349949c83013e7ac9b434=x',
  // これより長くなるときは、事前入力せずに「コピー → 貼り付け」で提出してもらいます
  FORMS_MAX_URL: 1800,
  // 個人コード欄を出すか（使わないときは false。番号だけで提出できます）
  // true にするときは、Excel の「設定」シートの「個人コードで確認」も TRUE にしてください。
  ASK_CODE: false,

  // Google で使うとき：Apps Script を「ウェブアプリ」として公開した URL（…/exec で終わるもの）
  GAS_URL: '',

  TITLE: '席替え 希望調査',

  // 座席の配置。1行目が黒板側（前）。'1' = 座席あり、'0' = 座席なし。
  // 6列×6行 ＋ 7行目は2〜5列だけ。
  LAYOUT: [
    '111111',
    '111111',
    '111111',
    '111111',
    '111111',
    '111111',
    '011110',
  ],

  // 使わない座席があれば 'C列R行' で指定（例: ['C1R6', 'C6R6']）
  DISABLED_SEATS: [],

  FRONT_LABEL: '黒板・教卓',
  LEFT_LABEL: '窓側',
  RIGHT_LABEL: '廊下側',

  // 希望の種類。min / max はエリアに含める座席数の範囲。
  CHOICE_GROUPS: [
    { ranks: [1, 2, 3],     type: 'seat', name: '座席' },
    { ranks: [4, 5, 6],     type: 'area', name: '小さいエリア', min: 4, max: 6 },
    { ranks: [7, 8, 9, 10], type: 'area', name: '広いエリア',   min: 7, max: 20 },
  ],

  REASON_MAX: 200,       // 理由の最大文字数
  STUDENT_COUNT: 40,     // 出席番号の上限（スプレッドシートの「設定」が優先されます）
  SHOW_RULES: true,      // 「重なったときの決め方」を生徒に表示するか
};
