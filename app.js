/* 席替え希望調査 — 画面の動き */
(function () {
  'use strict';

  const CFG = window.SEKIGAE_CONFIG || {};
  const LAYOUT = CFG.LAYOUT;
  const ROWS = LAYOUT.length;
  const COLS = Math.max.apply(null, LAYOUT.map(function (r) { return r.length; }));
  const DISABLED = new Set(CFG.DISABLED_SEATS || []);
  const REASON_MAX = CFG.REASON_MAX || 200;
  const STORAGE_KEY = 'sekigae-draft-v1';
  // 提出先：Microsoft Forms ／ Google Apps Script ／ デモ
  const MODE = CFG.FORMS_URL ? 'forms' : (CFG.GAS_URL ? 'gas' : 'demo');
  const FORMS_TEXT_MAX = 3900;   // Forms の回答欄は4000字まで
  const ASK_CODE = MODE === 'forms' && CFG.ASK_CODE !== false;

  // ---------- 座席 ----------
  const seatId = (c, r) => 'C' + c + 'R' + r;
  const inLayout = (c, r) => r >= 1 && r <= ROWS && c >= 1 && c <= COLS && LAYOUT[r - 1][c - 1] === '1';
  const exists = (c, r) => inLayout(c, r) && !DISABLED.has(seatId(c, r));
  const samePos = (a, b) => !!a && !!b && a.c === b.c && a.r === b.r;
  const sameRect = (a, b) => !!a && !!b && a.c1 === b.c1 && a.r1 === b.r1 && a.c2 === b.c2 && a.r2 === b.r2;
  const normRect = (a, b) => ({
    c1: Math.min(a.c, b.c), r1: Math.min(a.r, b.r),
    c2: Math.max(a.c, b.c), r2: Math.max(a.r, b.r),
  });
  const inRect = (rc, c, r) => !!rc && c >= rc.c1 && c <= rc.c2 && r >= rc.r1 && r <= rc.r2;
  function rectCount(rc) {
    let n = 0;
    for (let r = rc.r1; r <= rc.r2; r++) for (let c = rc.c1; c <= rc.c2; c++) if (exists(c, r)) n++;
    return n;
  }

  // ---------- 希望の種類 ----------
  const CHOICES = [];
  let areaGroupIndex = 0;
  (CFG.CHOICE_GROUPS || []).forEach(function (g) {
    const kind = g.type === 'seat' ? 'seat' : (areaGroupIndex++ === 0 ? 'small' : 'large');
    g.kind = kind;
    g.ranks.forEach(function (rank) {
      CHOICES.push({ rank: rank, type: g.type, kind: kind, name: g.name, min: g.min, max: g.max });
    });
  });
  CHOICES.sort((a, b) => a.rank - b.rank);
  const byRank = {};
  CHOICES.forEach((ch) => { byRank[ch.rank] = ch; });

  // ---------- 状態 ----------
  const state = { active: CHOICES[0].rank, picks: {}, reasons: {}, number: '' };
  let studentCount = CFG.STUDENT_COUNT || 40;
  let passcodeRequired = false;
  let acceptOpen = true;
  let pendingAnchor = null;   // 角を1つタップした状態
  let drag = null;            // ドラッグ中
  let badPreview = null;      // 条件に合わなかった範囲（赤で表示）
  let hintMsg = null;         // { text, error }

  // ---------- 要素 ----------
  const $ = (id) => document.getElementById(id);
  const mapEl = $('map');
  const stepsEl = $('steps');
  const panelEl = $('panel');
  const reasonEl = $('reason');
  const numberEl = $('number');
  const passEl = $('passcode');
  const codeEl = $('code');
  const seatEls = [];

  // ---------- 下書きの保存 ----------
  function saveDraft() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify({
        number: state.number, picks: state.picks, reasons: state.reasons, active: state.active,
      }));
    } catch (e) { /* 保存できない環境では何もしない */ }
  }
  function loadDraft() {
    try {
      const d = JSON.parse(localStorage.getItem(STORAGE_KEY) || 'null');
      if (!d) return;
      state.number = d.number || '';
      Object.keys(d.picks || {}).forEach(function (k) {
        const ch = byRank[k];
        const p = d.picks[k];
        if (!ch || !p) return;
        if (ch.type === 'seat' && exists(p.c, p.r)) state.picks[k] = { c: p.c, r: p.r };
        if (ch.type === 'area' && p.c1) {
          const n = rectCount(p);
          if (n >= ch.min && n <= ch.max) state.picks[k] = { c1: p.c1, r1: p.r1, c2: p.c2, r2: p.r2 };
        }
      });
      Object.keys(d.reasons || {}).forEach(function (k) {
        if (byRank[k]) state.reasons[k] = String(d.reasons[k]).slice(0, REASON_MAX);
      });
      if (byRank[d.active]) state.active = d.active;
    } catch (e) { /* 壊れた下書きは無視 */ }
  }

  // 個人コード：全角→半角、小文字→大文字、空白なし
  function normCode(v) {
    return String(v || '')
      .replace(/[Ａ-Ｚａ-ｚ０-９]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); })
      .replace(/\s+/g, '')
      .toUpperCase();
  }

  // ---------- 表示用の文字 ----------
  function describe(ch, p) {
    if (!p) return '';
    if (ch.type === 'seat') return p.c + '列 ' + p.r + '行';
    const cols = p.c1 === p.c2 ? p.c1 + '列' : p.c1 + '〜' + p.c2 + '列';
    const rows = p.r1 === p.r2 ? p.r1 + '行' : p.r1 + '〜' + p.r2 + '行';
    return cols + ' × ' + rows + '（' + rectCount(p) + '席）';
  }
  function toValue(ch, p) {
    if (ch.type === 'seat') return seatId(p.c, p.r);
    return seatId(p.c1, p.r1) + ':' + seatId(p.c2, p.r2);
  }
  function kindText(ch) {
    if (ch.type === 'seat') return '座る席を1つ選びます';
    return ch.name + '（' + ch.min + '〜' + ch.max + '席）を四角く囲んで選びます';
  }
  function placeholder(ch) {
    if (ch.type === 'seat') return '例）前の方だと先生の説明が聞き取りやすく、分からないところをすぐ質問できるため';
    return '例）窓際は冬にすきま風が入って寒く、授業に集中しにくいので、教室の中央あたりを希望します';
  }

  // ---------- 座席表をつくる ----------
  function buildMap() {
    mapEl.style.gridTemplateColumns = '1.4rem repeat(' + COLS + ', minmax(0, 1fr))';
    for (let c = 1; c <= COLS; c++) {
      const a = document.createElement('div');
      a.className = 'axis col';
      a.style.gridRow = '1';
      a.style.gridColumn = String(c + 1);
      a.textContent = c + '列';
      mapEl.appendChild(a);
    }
    for (let r = 1; r <= ROWS; r++) {
      const a = document.createElement('div');
      a.className = 'axis row';
      a.style.gridRow = String(r + 1);
      a.style.gridColumn = '1';
      a.textContent = r + '行';
      mapEl.appendChild(a);
      for (let c = 1; c <= COLS; c++) {
        if (!inLayout(c, r)) continue;
        const el = document.createElement(exists(c, r) ? 'button' : 'div');
        el.className = 'seat';
        el.style.gridRow = String(r + 1);
        el.style.gridColumn = String(c + 1);
        el.dataset.c = c;
        el.dataset.r = r;
        el.innerHTML = '<span class="desk"></span><span class="chair"></span>';
        if (exists(c, r)) {
          el.type = 'button';
          el.setAttribute('aria-label', c + '列 ' + r + '行');
          seatEls.push(el);
        } else {
          el.classList.add('is-disabled');
          el.setAttribute('aria-hidden', 'true');
        }
        mapEl.appendChild(el);
      }
    }
  }

  function buildSteps() {
    (CFG.CHOICE_GROUPS || []).forEach(function (g) {
      const wrap = document.createElement('div');
      wrap.className = 'step-group';
      const name = document.createElement('span');
      name.className = 'step-group-name';
      name.innerHTML = g.name + (g.type === 'area' ? ' <small>' + g.min + '〜' + g.max + '席</small>' : '');
      wrap.appendChild(name);
      g.ranks.forEach(function (rank) {
        const b = document.createElement('button');
        b.type = 'button';
        b.className = 'step';
        b.dataset.rank = rank;
        b.dataset.type = g.kind;
        b.textContent = rank;
        b.setAttribute('aria-label', '第' + rank + '希望');
        b.addEventListener('click', function () { setActive(rank); });
        wrap.appendChild(b);
      });
      stepsEl.appendChild(wrap);
    });
  }

  // ---------- 描画 ----------
  function previewRect() {
    if (drag) {
      if (!drag.fromPending && !drag.moved) return null;
      return normRect(drag.start, drag.cur);
    }
    return null;
  }

  function render() {
    const ch = byRank[state.active];
    mapEl.classList.toggle('is-area-mode', ch.type === 'area');
    mapEl.dataset.kind = ch.kind;

    const pv = previewRect();
    const pvBad = pv ? (rectCount(pv) < ch.min || rectCount(pv) > ch.max) : false;

    seatEls.forEach(function (el) {
      const c = +el.dataset.c;
      const r = +el.dataset.r;
      el.classList.remove('is-picked', 'is-preview', 'is-preview-bad', 'is-anchor', 'is-in-area');
      const old = el.querySelector('.badge');
      if (old) old.remove();

      const ranks = CHOICES.filter((o) => o.type === 'seat' && samePos(state.picks[o.rank], { c: c, r: r })).map((o) => o.rank);
      if (ranks.length) {
        const b = document.createElement('span');
        b.className = 'badge';
        b.textContent = ranks.join('・');
        el.appendChild(b);
      }
      const pressed = ch.type === 'seat' && samePos(state.picks[ch.rank], { c: c, r: r });
      if (pressed) el.classList.add('is-picked');
      el.setAttribute('aria-pressed', pressed ? 'true' : 'false');

      if (ch.type === 'area') {
        if (!pv && !badPreview && inRect(state.picks[ch.rank], c, r)) el.classList.add('is-in-area');
        if (pv && inRect(pv, c, r)) el.classList.add(pvBad ? 'is-preview-bad' : 'is-preview');
        else if (!pv && badPreview && inRect(badPreview, c, r)) el.classList.add('is-preview-bad');
        const anchor = drag ? (!drag.fromPending && !drag.moved ? drag.start : null) : pendingAnchor;
        if (samePos(anchor, { c: c, r: r })) el.classList.add('is-anchor');
      }
    });

    // エリアの枠
    mapEl.querySelectorAll('.area-box').forEach((n) => n.remove());
    const cornerUse = {};
    CHOICES.forEach(function (o) {
      const p = state.picks[o.rank];
      if (o.type !== 'area' || !p) return;
      const box = document.createElement('div');
      box.className = 'area-box';
      box.dataset.type = o.kind;
      box.style.gridColumn = (p.c1 + 1) + ' / ' + (p.c2 + 2);
      box.style.gridRow = (p.r1 + 1) + ' / ' + (p.r2 + 2);
      if (o.rank === ch.rank && !pv) box.classList.add('is-active');
      const key = p.c1 + '-' + p.r1;
      const idx = cornerUse[key] = (cornerUse[key] === undefined ? 0 : cornerUse[key] + 1);
      const tag = document.createElement('span');
      tag.className = 'area-tag';
      tag.textContent = o.rank;
      tag.style.left = (4 + idx * 24) + 'px';
      box.appendChild(tag);
      mapEl.appendChild(box);
    });

    renderHint(ch, pv, pvBad);
    renderSteps();
    renderPanel();
    renderSummary();
    saveDraft();
  }

  function renderHint(ch, pv, pvBad) {
    const el = $('hint');
    let text;
    let error = false;
    if (pv) {
      const n = rectCount(pv);
      text = (pv.c2 - pv.c1 + 1) + '列 × ' + (pv.r2 - pv.r1 + 1) + '行 ＝ ' + n + '席';
      if (pvBad) { text += '（' + ch.min + '〜' + ch.max + '席にしてください）'; error = true; }
    } else if (hintMsg) {
      text = hintMsg.text;
      error = hintMsg.error;
    } else if (ch.type === 'seat') {
      text = '席をタップすると、第' + ch.rank + '希望になります。';
    } else if (pendingAnchor) {
      text = 'もう一方の角になる席をタップしてください。';
    } else {
      text = '範囲をドラッグして囲むか、角になる席を2つ順にタップしてください。';
    }
    el.textContent = text;
    el.classList.toggle('is-error', error);
  }

  function renderSteps() {
    stepsEl.querySelectorAll('.step').forEach(function (b) {
      const rank = +b.dataset.rank;
      b.classList.toggle('is-active', rank === state.active);
      b.classList.toggle('is-filled', !!state.picks[rank]);
      b.setAttribute('aria-current', rank === state.active ? 'step' : 'false');
    });
  }

  function renderPanel() {
    const ch = byRank[state.active];
    panelEl.dataset.type = ch.kind;
    $('panel-title').textContent = '第' + ch.rank + '希望';
    $('panel-kind').textContent = kindText(ch);
    const p = state.picks[ch.rank];
    const pt = $('picked-text');
    pt.textContent = p ? describe(ch, p) : 'まだ選んでいません';
    pt.classList.toggle('is-empty', !p);
    $('clear-btn').hidden = !p;
    const val = state.reasons[ch.rank] || '';
    if (reasonEl.value !== val) reasonEl.value = val;
    reasonEl.placeholder = placeholder(ch);
    reasonEl.setAttribute('aria-label', '第' + ch.rank + '希望の理由');
    $('counter').textContent = val.length + ' / ' + REASON_MAX;
    const i = CHOICES.indexOf(ch);
    $('prev-btn').disabled = i === 0;
    $('next-btn').textContent = i === CHOICES.length - 1 ? '提出内容を確認' : '次の希望';
  }

  function renderSummary() {
    const list = $('summary-list');
    list.innerHTML = '';
    CHOICES.forEach(function (ch) {
      const p = state.picks[ch.rank];
      const reason = (state.reasons[ch.rank] || '').trim();
      const li = document.createElement('li');
      li.className = 'summary-item';
      li.tabIndex = 0;
      li.setAttribute('role', 'button');
      li.setAttribute('aria-label', '第' + ch.rank + '希望を編集');

      const rk = document.createElement('span');
      rk.className = 'summary-rank';
      rk.dataset.type = ch.kind;
      rk.textContent = '第' + ch.rank + '希望';

      const what = document.createElement('span');
      what.className = 'summary-what';
      if (p) {
        what.textContent = describe(ch, p);
      } else {
        what.innerHTML = '<span class="muted">未選択</span>';
      }
      if (reason) {
        const rs = document.createElement('span');
        rs.className = 'summary-reason';
        rs.textContent = reason;
        what.appendChild(rs);
      }

      const st = document.createElement('span');
      st.className = 'summary-state';
      if (p && !reason) { st.textContent = '理由が空です'; st.classList.add('is-warn'); }
      else if (!p && reason) { st.textContent = '場所が未選択'; st.classList.add('is-warn'); }
      else st.textContent = '';

      li.appendChild(rk);
      li.appendChild(what);
      li.appendChild(st);
      const go = function () {
        setActive(ch.rank);
        document.querySelector('.room').scrollIntoView({ behavior: 'smooth', block: 'start' });
      };
      li.addEventListener('click', go);
      li.addEventListener('keydown', function (e) { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); go(); } });
      list.appendChild(li);
    });
  }

  // ---------- 操作 ----------
  function setHint(text, error) { hintMsg = { text: text, error: !!error }; }

  function setActive(rank) {
    state.active = rank;
    pendingAnchor = null;
    drag = null;
    badPreview = null;
    hintMsg = null;
    render();
  }

  function pickSeat(pos) {
    const ch = byRank[state.active];
    badPreview = null;
    if (samePos(state.picks[ch.rank], pos)) {
      delete state.picks[ch.rank];
      setHint('選択を消しました。');
      render();
      return;
    }
    const dup = CHOICES.find((o) => o.type === 'seat' && o.rank !== ch.rank && samePos(state.picks[o.rank], pos));
    if (dup) {
      setHint('この席は第' + dup.rank + '希望で選んでいます。別の席を選んでください。', true);
      render();
      return;
    }
    state.picks[ch.rank] = { c: pos.c, r: pos.r };
    setHint(describe(ch, pos) + ' を第' + ch.rank + '希望にしました。理由を書きましょう。');
    render();
  }

  function commitArea(a, b) {
    const ch = byRank[state.active];
    const rc = normRect(a, b);
    const n = rectCount(rc);
    if (n < ch.min || n > ch.max) {
      badPreview = rc;
      setHint('この範囲は' + n + '席です。' + ch.min + '〜' + ch.max + '席になるように選び直してください。', true);
      render();
      return;
    }
    const dup = CHOICES.find((o) => o.type === 'area' && o.rank !== ch.rank && sameRect(state.picks[o.rank], rc));
    if (dup) {
      badPreview = rc;
      setHint('第' + dup.rank + '希望と同じ範囲です。別の範囲を選んでください。', true);
      render();
      return;
    }
    badPreview = null;
    state.picks[ch.rank] = rc;
    setHint(describe(ch, rc) + ' を第' + ch.rank + '希望にしました。理由を書きましょう。');
    render();
  }

  function posFromPoint(x, y) {
    const el = document.elementFromPoint(x, y);
    const seat = el && el.closest ? el.closest('button.seat') : null;
    if (!seat || !mapEl.contains(seat)) return null;
    return { c: +seat.dataset.c, r: +seat.dataset.r };
  }

  // エリア：タップ（キーボードの Enter も同じ扱い）
  function tapArea(pos) {
    if (pendingAnchor) {
      if (samePos(pendingAnchor, pos)) {
        pendingAnchor = null;
        hintMsg = null;
        render();
        return;
      }
      const a = pendingAnchor;
      pendingAnchor = null;
      commitArea(a, pos);
    } else {
      pendingAnchor = pos;
      badPreview = null;
      hintMsg = null;
      render();
    }
  }

  mapEl.addEventListener('pointerdown', function (e) {
    const ch = byRank[state.active];
    if (ch.type !== 'area') return;
    if (e.button !== undefined && e.button > 0) return;
    const pos = posFromPoint(e.clientX, e.clientY);
    if (!pos) return;
    e.preventDefault();
    if (e.target.releasePointerCapture) {
      try { e.target.releasePointerCapture(e.pointerId); } catch (err) { /* noop */ }
    }
    badPreview = null;
    hintMsg = null;
    drag = {
      id: e.pointerId,
      start: pendingAnchor || pos,
      down: pos,
      cur: pos,
      moved: false,
      fromPending: !!pendingAnchor,
    };
    render();
  });

  window.addEventListener('pointermove', function (e) {
    if (!drag || e.pointerId !== drag.id) return;
    const pos = posFromPoint(e.clientX, e.clientY);
    if (!pos || samePos(pos, drag.cur)) return;
    drag.cur = pos;
    if (!samePos(pos, drag.down)) drag.moved = true;
    render();
  });

  window.addEventListener('pointerup', function (e) {
    if (!drag || e.pointerId !== drag.id) return;
    const d = drag;
    drag = null;
    if (d.fromPending) {
      if (!d.moved && samePos(d.cur, pendingAnchor)) {
        pendingAnchor = null;
        render();
        return;
      }
      pendingAnchor = null;
      commitArea(d.start, d.cur);
    } else if (d.moved) {
      commitArea(d.start, d.cur);
    } else {
      pendingAnchor = d.start;
      render();
    }
  });

  window.addEventListener('pointercancel', function (e) {
    if (!drag || e.pointerId !== drag.id) return;
    drag = null;
    render();
  });

  mapEl.addEventListener('click', function (e) {
    const seat = e.target.closest('button.seat');
    if (!seat) return;
    const pos = { c: +seat.dataset.c, r: +seat.dataset.r };
    const ch = byRank[state.active];
    if (ch.type === 'seat') {
      pickSeat(pos);
    } else if (e.detail === 0) {
      // キーボード操作（Enter / Space）
      tapArea(pos);
    }
  });

  // 矢印キーで席を移動
  mapEl.addEventListener('keydown', function (e) {
    const seat = e.target.closest('button.seat');
    if (!seat) return;
    const d = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] }[e.key];
    if (!d) {
      if (e.key === 'Escape' && pendingAnchor) { pendingAnchor = null; render(); }
      return;
    }
    e.preventDefault();
    let c = +seat.dataset.c;
    let r = +seat.dataset.r;
    for (let i = 0; i < Math.max(ROWS, COLS); i++) {
      c += d[0];
      r += d[1];
      if (c < 1 || r < 1 || c > COLS || r > ROWS) return;
      const next = seatEls.find((el) => +el.dataset.c === c && +el.dataset.r === r);
      if (next) { next.focus(); return; }
    }
  });

  $('clear-btn').addEventListener('click', function () {
    delete state.picks[state.active];
    badPreview = null;
    pendingAnchor = null;
    setHint('選択を消しました。');
    render();
  });

  reasonEl.maxLength = REASON_MAX;
  reasonEl.addEventListener('input', function () {
    const v = reasonEl.value.slice(0, REASON_MAX);
    state.reasons[state.active] = v;
    $('counter').textContent = v.length + ' / ' + REASON_MAX;
    renderSteps();
    renderSummary();
    saveDraft();
  });

  $('prev-btn').addEventListener('click', function () {
    const i = CHOICES.indexOf(byRank[state.active]);
    if (i > 0) setActive(CHOICES[i - 1].rank);
  });
  $('next-btn').addEventListener('click', function () {
    const i = CHOICES.indexOf(byRank[state.active]);
    if (i < CHOICES.length - 1) {
      setActive(CHOICES[i + 1].rank);
    } else {
      document.querySelector('.summary').scrollIntoView({ behavior: 'smooth', block: 'start' });
    }
  });

  codeEl.addEventListener('input', function () {
    codeEl.classList.remove('is-invalid');
    $('number-error').hidden = true;
  });

  numberEl.addEventListener('input', function () {
    state.number = numberEl.value.trim();
    numberEl.classList.remove('is-invalid');
    $('number-error').hidden = true;
    saveDraft();
  });

  // ---------- Microsoft Forms に渡す文面 ----------
  // 例）
  //   席替え希望｜出席番号12
  //   【第1希望】3列2行〔C3R2〕前の方だと…
  //   確認コード：1A2B3C4D
  // Excel 側（office/sekigae.ts）がこの形を読み取ります。形を変えるときは両方を直してください。
  function cleanForForms(text) {
    return String(text || '')
      .replace(/【/g, '「').replace(/】/g, '」')
      .replace(/〔/g, '(').replace(/〕/g, ')')
      .replace(/\s+/g, '　')
      .trim();
  }
  function fnv1a(str) {
    let h = 0x811c9dc5;
    for (let i = 0; i < str.length; i++) {
      h ^= str.charCodeAt(i);
      h = Math.imul(h, 0x01000193) >>> 0;
    }
    return ('0000000' + h.toString(16).toUpperCase()).slice(-8);
  }
  function buildFormsText(payload) {
    const items = [];
    payload.choices.forEach(function (c) {
      if (!c.value) return;
      const ch = byRank[c.rank];
      items.push({ rank: c.rank, value: c.value, label: describe(ch, state.picks[c.rank]).replace(/\s+/g, ''), reason: cleanForForms(c.reason) });
    });
    const canonical = payload.number + '|' + items.map(function (i) {
      return i.rank + ':' + i.value + ':' + i.reason.replace(/\s/g, '');
    }).join('|');
    const lines = ['席替え希望｜出席番号' + payload.number];
    if (ASK_CODE) lines.push('個人コード：' + normCode(codeEl.value));
    items.forEach(function (i) { lines.push('【第' + i.rank + '希望】' + i.label + '〔' + i.value + '〕' + i.reason); });
    lines.push('確認コード：' + fnv1a(canonical));
    return lines.join('\n');
  }
  function formsTarget() {
    let u;
    try { u = new URL(CFG.FORMS_URL); } catch (e) { return { base: CFG.FORMS_URL, key: null }; }
    let key = null;
    Array.from(u.searchParams.keys()).forEach(function (k) {
      if (!key && /^r[0-9a-f]{6,}$/i.test(k)) key = k;
    });
    if (key) u.searchParams.delete(key);
    return { base: u.toString(), key: key };
  }
  function copyText(text, container) {
    function fallback() {
      const ta = document.createElement('textarea');
      ta.value = text;
      ta.setAttribute('readonly', '');
      ta.style.position = 'fixed';
      ta.style.top = '0';
      ta.style.opacity = '0';
      container.appendChild(ta);
      ta.select();
      let ok = false;
      try { ok = document.execCommand('copy'); } catch (e) { ok = false; }
      ta.remove();
      return ok;
    }
    if (navigator.clipboard && window.isSecureContext) {
      return navigator.clipboard.writeText(text).then(function () { return true; }, function () { return fallback(); });
    }
    return Promise.resolve(fallback());
  }

  function submitViaForms(payload) {
    const text = buildFormsText(payload);
    if (text.length > FORMS_TEXT_MAX) {
      $('confirm-error').textContent = '理由が長すぎて送れません。いくつかの理由を短くしてください。';
      $('confirm-error').hidden = false;
      return;
    }
    const t = formsTarget();
    let url = t.base;
    let prefilled = false;
    if (t.key) {
      const u = t.base + (t.base.indexOf('?') >= 0 ? '&' : '?') + t.key + '=' + encodeURIComponent(text);
      if (u.length <= (CFG.FORMS_MAX_URL || 1800)) { url = u; prefilled = true; }
    }
    // クリック直後に「コピー」と「フォームを開く」を行う（ブラウザに止められないように）
    const copied = copyText(text, $('confirm'));
    window.open(url, '_blank', 'noopener');
    $('confirm').close();

    $('done-title').textContent = prefilled ? 'フォームで「送信」を押してください' : 'フォームに貼り付けて送信してください';
    $('done-text').textContent = '新しいタブでフォームが開きました。まだ提出は終わっていません。';
    const steps = $('forms-steps');
    steps.innerHTML = '';
    (prefilled
      ? ['開いたフォームの「提出内容」に、下と同じ文が入っていることを確かめます。',
        '空っぽのときは、欄に貼り付けます（コピーしてあります）。',
        '「送信」を押したら完了です。']
      : ['開いたフォームの「提出内容」の欄に貼り付けます（Ctrl＋V、またはタップして長押し →「ペースト」）。',
        '下と同じ文が入ったことを確かめます。',
        '「送信」を押したら完了です。']
    ).forEach(function (t2) { const li = document.createElement('li'); li.textContent = t2; steps.appendChild(li); });
    $('forms-text').value = text;
    $('forms-open').href = url;
    $('forms-copy-state').textContent = '';
    $('forms-box').hidden = false;
    $('done-demo').hidden = true;
    $('done').showModal();
    $('done-close').focus();
    $('forms-text').scrollTop = 0;
    copied.then(function (ok) {
      $('forms-copy-state').textContent = ok
        ? '提出内容をコピーしました。'
        : 'コピーできませんでした。上の欄を長押し（または全選択）してコピーしてください。';
    });
  }

  $('forms-copy').addEventListener('click', function () {
    copyText($('forms-text').value, $('done')).then(function (ok) {
      $('forms-copy-state').textContent = ok ? 'もう一度コピーしました。' : 'コピーできませんでした。上の欄を長押し（または全選択）してコピーしてください。';
    });
  });

  // ---------- 提出 ----------
  function showFieldError(msg, input) {
    const el = $('number-error');
    el.textContent = msg;
    el.hidden = false;
    if (input) {
      input.classList.add('is-invalid');
      input.focus();
      input.scrollIntoView({ behavior: 'smooth', block: 'center' });
    }
  }

  function buildPayload() {
    return {
      number: Number(state.number),
      passcode: passEl.value.trim(),
      choices: CHOICES.map(function (ch) {
        const p = state.picks[ch.rank];
        return {
          rank: ch.rank,
          value: p ? toValue(ch, p) : '',
          reason: p ? (state.reasons[ch.rank] || '').trim() : '',
        };
      }),
    };
  }

  $('submit-btn').addEventListener('click', function () {
    const n = Number(state.number);
    if (!state.number || !Number.isInteger(n) || n < 1 || n > studentCount) {
      showFieldError('出席番号を1〜' + studentCount + 'の数字で入力してください。', numberEl);
      return;
    }
    if (passcodeRequired && !passEl.value.trim()) {
      showFieldError('合言葉を入力してください。', passEl);
      return;
    }
    if (ASK_CODE && !/^[A-Z0-9]{4,8}$/.test(normCode(codeEl.value))) {
      showFieldError('個人コードを入力してください（先生から配られた4文字の英数字）。', codeEl);
      return;
    }
    if (!acceptOpen) {
      showBanner('受付は終了しています。先生に確認してください。', true);
      return;
    }
    const list = $('confirm-list');
    list.innerHTML = '';
    let count = 0;
    CHOICES.forEach(function (ch) {
      const p = state.picks[ch.rank];
      if (!p) return;
      count++;
      const li = document.createElement('li');
      const r = document.createElement('span');
      r.className = 'r';
      r.textContent = '第' + ch.rank + '希望';
      li.appendChild(r);
      li.appendChild(document.createTextNode(describe(ch, p) + ((state.reasons[ch.rank] || '').trim() ? '' : '（理由なし）')));
      list.appendChild(li);
    });
    if (!count) {
      const li = document.createElement('li');
      li.textContent = '希望はありません（空いている席から決まります）';
      list.appendChild(li);
    }
    $('confirm-who').textContent = '出席番号 ' + n + '番';
    $('confirm-error').hidden = true;
    $('confirm-send').disabled = false;
    $('confirm-send').textContent = MODE === 'forms' ? 'フォームを開いて提出' : '提出する';
    $('confirm').showModal();
  });

  $('confirm-back').addEventListener('click', function () { $('confirm').close(); });

  $('confirm-send').addEventListener('click', async function () {
    const btn = $('confirm-send');
    const payload = buildPayload();
    if (MODE === 'forms') {
      submitViaForms(payload);
      return;
    }
    if (MODE === 'demo') {
      $('confirm').close();
      $('done-title').textContent = '（デモ）提出内容';
      $('done-text').textContent = '送信先が設定されていないため、保存はされていません。実際には次の内容が送られます。';
      const shown = Object.assign({}, payload, { passcode: payload.passcode ? '***' : '' });
      $('done-demo').textContent = JSON.stringify(shown, null, 2);
      $('done-demo').hidden = false;
      $('forms-box').hidden = true;
      $('done').showModal();
      return;
    }
    btn.disabled = true;
    btn.textContent = '送信中…';
    try {
      const res = await fetch(CFG.GAS_URL, { method: 'POST', body: JSON.stringify(payload) });
      const data = await res.json();
      if (!data.ok) throw new Error(data.error || '受け付けられませんでした。');
      $('confirm').close();
      $('done-title').textContent = '提出しました';
      $('done-text').textContent = '出席番号 ' + payload.number + '番の希望を受け付けました（' + data.receivedAt + '）。内容を変えたいときは、もう一度提出すると新しい内容が使われます。';
      $('done-demo').hidden = true;
      $('forms-box').hidden = true;
      $('done').showModal();
    } catch (err) {
      const msg = err && err.message && !/Failed to fetch|NetworkError|Load failed/i.test(err.message)
        ? err.message
        : '送信できませんでした。通信状態を確かめて、もう一度「提出する」を押してください。';
      $('confirm-error').textContent = msg;
      $('confirm-error').hidden = false;
      btn.disabled = false;
      btn.textContent = 'もう一度提出する';
    }
  });

  $('done-close').addEventListener('click', function () { $('done').close(); });

  // ---------- 受付状況 ----------
  function showBanner(text, error) {
    const b = $('banner');
    b.textContent = text;
    b.classList.toggle('is-error', !!error);
    b.hidden = false;
  }

  function applyStatus(s) {
    if (typeof s.studentCount === 'number' && s.studentCount > 0) studentCount = s.studentCount;
    numberEl.max = studentCount;
    passcodeRequired = !!s.passcodeRequired;
    $('passcode-field').hidden = !passcodeRequired;
    acceptOpen = s.open !== false;
    if (!acceptOpen) {
      showBanner('受付は終了しています。', true);
      $('submit-btn').disabled = true;
    }
  }

  function loadStatus() {
    if (MODE === 'forms') return;
    if (MODE === 'demo') {
      showBanner('デモ表示です。送信先（Apps Script の URL）が設定されていないため、提出しても保存されません。');
      return;
    }
    const url = CFG.GAS_URL + (CFG.GAS_URL.indexOf('?') >= 0 ? '&' : '?') + 'action=status';
    fetch(url)
      .then((r) => r.json())
      .then(applyStatus)
      .catch(function () {
        // 状況が取れなくても提出はできるようにする
        $('passcode-field').hidden = false;
      });
  }

  // ---------- はじめに ----------
  function init() {
    document.title = CFG.TITLE || document.title;
    $('title').textContent = CFG.TITLE || '席替え 希望調査';
    $('board').textContent = CFG.FRONT_LABEL || '黒板・教卓';
    $('left-label').textContent = CFG.LEFT_LABEL || '';
    $('right-label').textContent = CFG.RIGHT_LABEL || '';
    if (CFG.SHOW_RULES === false) $('rules').hidden = true;
    $('code-field').hidden = !ASK_CODE;
    const nSeat = CHOICES.filter((c) => c.type === 'seat').length;
    const nArea = CHOICES.length - nSeat;
    document.querySelector('.lead').textContent =
      '座席は' + nSeat + 'つ、エリアは' + nArea + 'つまで希望を出せます。重なった席は、書いた理由をもとに決めます。';
    numberEl.max = studentCount;

    buildMap();
    buildSteps();
    loadDraft();
    numberEl.value = state.number;
    render();
    loadStatus();
  }

  init();
})();
