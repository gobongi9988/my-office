(function () {
  'use strict';
  const D = window.OFFICE;
  const NS = 'gobongi-office.v1.';

  const $ = (s, r) => (r || document).querySelector(s);
  const $$ = (s, r) => Array.prototype.slice.call((r || document).querySelectorAll(s));
  const esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const uid = () => Math.random().toString(36).slice(2, 9);
  const clone = (o) => JSON.parse(JSON.stringify(o));

  /* ── 저장 ── */
  function read(key, fallback) {
    try {
      const raw = localStorage.getItem(NS + key);
      if (raw == null) return fallback;
      const v = JSON.parse(raw);
      return Array.isArray(v) ? v : fallback;
    } catch (e) { return fallback; }
  }
  function write(key, value) {
    try { localStorage.setItem(NS + key, JSON.stringify(value)); } catch (e) {}
  }
  function readRaw(key, fallback) {
    try {
      const raw = localStorage.getItem(NS + key);
      return raw == null ? fallback : JSON.parse(raw);
    } catch (e) { return fallback; }
  }

  const LISTS = {};   // 목록 정의
  const STATUS = {};  // 상태 목록 정의
  D.rooms.forEach((room) => room.parts.forEach((part) => {
    if (part.list) LISTS[part.list.id] = part.list;
    if (part.statusList) STATUS[part.statusList.id] = part.statusList;
  }));

  function loadList(id) {
    const def = LISTS[id];
    const seed = () => (def.seed || []).map((it) => ({ id: uid(), text: it.text, done: !!it.done }));
    let items = read('list.' + id, null);
    if (!items) { items = seed(); write('list.' + id, items); }
    return items;
  }
  function saveList(id, items) { write('list.' + id, items); }

  function loadStatus(id) {
    const def = STATUS[id];
    let items = read('status.' + id, null);
    if (!items) {
      items = (def.seed || []).map((it) => ({ id: uid(), text: it.text, status: it.status || 0 }));
      write('status.' + id, items);
    }
    return items;
  }
  function saveStatus(id, items) { write('status.' + id, items); }

  function loadSchedule(which) {
    const key = which === 'routine' ? 'routine' : 'schedule';
    let items = read(key, null);
    if (!items) {
      items = (which === 'routine' ? D.routines : D.schedule).map((it) => Object.assign({ id: it.id || uid(), done: false }, clone(it)));
      write(key, items);
    }
    return items;
  }

  /* ── 날짜 ── */
  const TONES = ['red', 'amber', 'green', 'blue', 'purple', 'pink'];
  function dayDiff(dateStr) {
    if (!dateStr) return null;
    const p = dateStr.split('-').map(Number);
    const now = new Date();
    const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
    const target = new Date(p[0], p[1] - 1, p[2]);
    return Math.round((target - today) / 86400000);
  }
  function ddLabel(dateStr) {
    const d = dayDiff(dateStr);
    if (d === null) return '';
    if (d === 0) return '오늘';
    if (d === 1) return '내일';
    if (d > 1) return 'D-' + d;
    return '지남';
  }
  function niceDate(dateStr) {
    if (!dateStr) return '';
    const p = dateStr.split('-').map(Number);
    const w = ['일', '월', '화', '수', '목', '금', '토'][new Date(p[0], p[1] - 1, p[2]).getDay()];
    return p[1] + '월 ' + p[2] + '일(' + w + ')';
  }
  function mdText(dateStr) {
    if (!dateStr) return '';
    const p = dateStr.split('-').map(Number);
    return p[1] + '/' + p[2];
  }
  function d2t(s) { const p = String(s).split('-').map(Number); return new Date(p[0], p[1] - 1, p[2]).getTime(); }
  function t2d(t) {
    const d = new Date(t);
    return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
  }
  function addDays(s, n) { return t2d(d2t(s) + n * 86400000); }
  function diffDays(a, b) { return Math.round((d2t(b) - d2t(a)) / 86400000); }
  function todayStr() { return t2d(Date.now()); }
  function ddayText(dateStr) {
    const d = diffDays(todayStr(), dateStr);
    if (d === 0) return '오늘';
    if (d === 1) return '내일';
    if (d > 1) return 'D-' + d;
    if (d === -1) return '어제';
    return 'D+' + (-d) + ' 지남';
  }

  /* ── 생리·컨디션 케어 ── */
  const CYCLE_TAGS = ['피로', '붓기', '생리통', '두통', '식욕 증가', '복부 팽만', '가슴 통증', '짜증·예민', '컨디션 좋음'];
  const PHASE_TIPS = {
    '생리기': '체온과 기운이 가장 낮은 구간이에요. 철분(소고기·시금치·두부)과 따뜻한 물, 7시간 수면을 챙기고 운동은 산책·가벼운 스트레칭 정도로.',
    '난포기': '기운이 올라오는 구간이에요. 근력·유산소 강도를 올려도 좋고, 단백질은 끼니마다 한 손바닥씩.',
    '배란기': '배란 점액이나 아랫배 묵직함이 나타날 수 있어요. 운동 강도는 올려도 되지만 수분을 자주 챙기세요.',
    '황체기': '체온이 0.3~0.5도 오르고 붓기·식욕이 늘어나는 구간이에요. 나트륨과 단 음료를 줄이고 저녁 산책 20분, 마그네슘(견과·바나나)을 챙기세요.'
  };
  const SYMPTOM_TIPS = {
    '피로': '피로가 크면 철분·비타민B군과 수면 시간을 먼저 챙기세요.',
    '붓기': '붓기는 나트륨과 정제 탄수화물을 줄이고 물을 충분히 마시면 가라앉아요.',
    '생리통': '아랫배 온찜질 15분과 마그네슘·오메가3가 도움이 돼요. 진통제는 성분을 확인하고 드세요.',
    '두통': '수분과 카페인 양을 조절하고 목·어깨 스트레칭을 5분 해보세요.',
    '식욕 증가': '단백질·채소를 먼저 먹고 단당은 뒤로 미루면 하루 총량이 줄어요.',
    '복부 팽만': '탄산·유제품을 잠시 줄이고 따뜻한 차 한 잔이 도움이 돼요.',
    '가슴 통증': '카페인을 줄이고 부드러운 브라로 바꿔보세요.',
    '짜증·예민': '카페인을 반으로 줄이고 10분 햇빛 산책을 해보세요.',
    '컨디션 좋음': '컨디션이 좋은 날엔 운동 강도를 올려도 돼요. 무리한 건 다음 날로 넘기고요.'
  };

  function loadCycle() {
    let saved = null;
    try {
      const raw = localStorage.getItem(NS + 'cycle');
      saved = raw ? JSON.parse(raw) : null;
    } catch (e) { saved = null; }
    const base = {
      periods: [], cycleLength: 28, manualCycle: false, symptoms: {}, showInSchedule: true
    };
    const c = Object.assign(base, clone(D.cycle || {}), (saved && typeof saved === 'object') ? saved : {});
    if (!Array.isArray(c.periods)) c.periods = [];
    if (!c.symptoms || typeof c.symptoms !== 'object' || Array.isArray(c.symptoms)) c.symptoms = {};
    c.cycleLength = Number(c.cycleLength) || 28;
    return c;
  }
  function saveCycle(c) {
    try { localStorage.setItem(NS + 'cycle', JSON.stringify(c)); } catch (e) {}
  }

  function cycleState() {
    const c = loadCycle();
    const today = todayStr();
    const all = c.periods.filter((p) => p && p.start).map((p) => p.start).sort();
    const starts = all.filter((s) => diffDays(s, today) >= 0);
    const st = { c: c, today: today, empty: !all.length, futureOnly: !starts.length && !!all.length };
    if (!all.length) return st;
    if (!starts.length) return st;

    const gaps = [];
    for (let i = 1; i < starts.length; i++) {
      const g = diffDays(starts[i - 1], starts[i]);
      if (g >= 15 && g <= 60) gaps.push(g);
    }
    const autoCycle = gaps.length ? Math.round(gaps.reduce((a, b) => a + b, 0) / gaps.length) : null;
    const len = c.manualCycle ? c.cycleLength : (autoCycle || c.cycleLength || 28);

    const plens = c.periods
      .filter((p) => p && p.start && p.end && diffDays(p.start, p.end) >= 0)
      .map((p) => diffDays(p.start, p.end) + 1)
      .filter((n) => n >= 1 && n <= 12);
    const autoPeriod = plens.length ? Math.round(plens.reduce((a, b) => a + b, 0) / plens.length) : null;
    const plen = autoPeriod || 5;

    const lastStart = starts[starts.length - 1];
    const nextStart = addDays(lastStart, len);
    const ovulation = addDays(nextStart, -14);
    const fertileStart = addDays(ovulation, -5);
    const fertileEnd = addDays(ovulation, 1);
    const cycleDay = diffDays(lastStart, today) + 1;
    const ovuDay = len - 14 + 1;

    let phase;
    if (cycleDay <= plen) phase = '생리기';
    else if (cycleDay < ovuDay - 1) phase = '난포기';
    else if (cycleDay <= ovuDay + 1) phase = '배란기';
    else phase = '황체기';

    const spread = gaps.length >= 2 ? Math.max.apply(null, gaps) - Math.min.apply(null, gaps) : null;
    const regular = spread === null ? null : spread <= 7;

    return Object.assign(st, {
      starts: starts, gaps: gaps, autoCycle: autoCycle, len: len,
      autoPeriod: autoPeriod, plen: plen, lastStart: lastStart,
      nextStart: nextStart, ovulation: ovulation, fertileStart: fertileStart, fertileEnd: fertileEnd,
      cycleDay: cycleDay, phase: phase, spread: spread, regular: regular,
      late: cycleDay > len ? cycleDay - len : 0,
      todayTags: (c.symptoms[today] || []).slice()
    });
  }

  function roomsHost() {
    D.rooms.forEach((room) => {
      if ($('#tab-' + room.id)) return;
      const sec = document.createElement('section');
      sec.className = 'tab roomtab';
      sec.id = 'tab-' + room.id;
      sec.setAttribute('aria-label', room.name);
      sec.innerHTML = roomHTML(room);
      $('main').appendChild(sec);
    });
  }

  /* ── 홈 대시보드 ── */
  function homeStats() {
    const evs = loadSchedule('schedule').filter((x) => !x.done && x.date);
    const today = evs.filter((x) => dayDiff(x.date) <= 0).length;
    const up = evs.filter((x) => dayDiff(x.date) >= 0).length;
    const todo = loadTodo(todoMonth).filter((t) => !t.done).length;
    const cs = cycleState();
    const cycle = (cs && cs.nextStart) ? ddayText(cs.nextStart) : '기록 전';
    return { today: today, up: up, todo: todo, cycle: cycle };
  }

  const CARD_INFO = {
    study: { badge: '234장', lines: ['IP 수첩 · 영어 노트', '월·수·금 08:30 모닝 패키지'] },
    sns: { badge: '2편', lines: ['블로그 · 유튜브 쇼츠', '쇼츠 2편 대본 완료'] },
    health: { badge: '', lines: ['생리 케어 · 몸풀기 · 관리', '오늘 {{day}}요일 컨디션 체크'] },
    faith: { badge: '21권', lines: ['감사·기도 · 관심도서 21권', '요즘은 철학·에세이'] },
    routine: { badge: '', lines: ['오늘 루틴 · 이번 달 달력', '자동화 알림 10개 현황'] }
  };

  function heroBubbleHTML() {
    const s = homeStats();
    return '<span class="hwho"><span class="hava" aria-hidden="true">' + FACE_SVG + '</span>고봉이</span>' +
      '<p>오늘 일정 <b class="hl-green">' + s.today + '건</b>, TO-DO <b class="hl-orange">' + s.todo + '건</b> 남았어요!</p>';
  }

  function stripHTML() {
    const s = homeStats();
    const items = [
      { n: s.up + '건', l: '남은 일정', cls: 't-blue' },
      { n: s.todo + '건', l: 'TO-DO', cls: 't-orange' },
      { n: s.cycle, l: '생리 예정', cls: 't-pink' }
    ];
    return items.map((i) =>
      '<div class="sitem"><b class="' + i.cls + '">' + esc(String(i.n)) + '</b><span>' + esc(i.l) + '</span></div>'
    ).join('');
  }

  /* ── 방 카드 순서 (아이폰 위젯처럼 직접 바꾸기) ── */
  const ORDER_KEY = 'roomOrder';
  /* 기본 순서 — 루틴이 젤 위(1번) */
  const DEFAULT_ROOM_ORDER = ['routine', 'study', 'sns', 'health', 'faith'];
  /* 예전 기본값(루틴이 맨 아래) — 저장된 순서가 이 값이면 새 기본값으로 바꿔 준다 */
  const LEGACY_ROOM_ORDER = ['study', 'sns', 'health', 'faith', 'routine'];
  const ORDER_VER = 'roomOrderVer';
  let roomEditing = false;
  let wiggleTimer = null;

  /* 저장된 순서 → 지금 있는 방만 남기고, 새로 생긴 방은 뒤에 붙인다 */
  function loadRoomOrder() {
    const ids = D.rooms.map((r) => r.id);
    const base = DEFAULT_ROOM_ORDER.filter((id) => ids.indexOf(id) !== -1)
      .concat(ids.filter((id) => DEFAULT_ROOM_ORDER.indexOf(id) === -1));
    let saved = read(ORDER_KEY, null);
    if (!Array.isArray(saved) || !saved.length) { write(ORDER_VER, 2); return base; }
    if (saved.length === LEGACY_ROOM_ORDER.length && saved.every((id, i) => id === LEGACY_ROOM_ORDER[i])) {
      write(ORDER_VER, 2);
      return base;
    }
    const out = saved.filter((id, i) => ids.indexOf(id) !== -1 && saved.indexOf(id) === i);
    base.forEach((id) => { if (out.indexOf(id) === -1) out.push(id); });
    /* 한 번만 — 예전 버전에서 루틴이 맨 위로 안 올라가던 순서는 루틴을 1번으로 올려 준다 */
    if (readRaw(ORDER_VER, 0) !== 2) {
      const ri = out.indexOf('routine');
      if (ri > 0) { out.splice(ri, 1); out.unshift('routine'); saveRoomOrder(out); }
      write(ORDER_VER, 2);
    }
    return out;
  }

  function orderedRooms() {
    const byId = {};
    D.rooms.forEach((r) => { byId[r.id] = r; });
    return loadRoomOrder().map((id) => byId[id]).filter(Boolean);
  }

  function saveRoomOrder(order) { write(ORDER_KEY, order); }

  /* ↑/↓ 버튼 — 모바일에서도 확실히 동작하는 이동 */
  function reorderRoom(id, delta) {
    const order = loadRoomOrder();
    const from = order.indexOf(id);
    const to = from + delta;
    if (from < 0 || to < 0 || to >= order.length) return;
    order.splice(to, 0, order.splice(from, 1)[0]);
    saveRoomOrder(order);
    const hadFocus = !!(document.activeElement && document.activeElement.closest && document.activeElement.closest('#roomGrid'));
    renderHome();
    if (hadFocus) {
      const btn = $('#roomGrid [data-rk="' + delta + '"][data-rid="' + id + '"]') ||
        $('#roomGrid [data-rk="' + (-delta) + '"][data-rid="' + id + '"]');
      if (btn) { try { btn.focus({ preventScroll: true }); } catch (e) { btn.focus(); } }
    }
  }

  /* 드래그는 아래 Pointer Events 엔진(roomDrag)으로 처리한다 — iOS Safari에서 HTML5 draggable이 동작하지 않기 때문 */
  function roomCardsHTML() {
    const s = homeStats();
    const list = orderedRooms();
    const total = list.length;
    return list.map((r, i) => {
      const info = CARD_INFO[r.id] || { badge: '', lines: [r.sub] };
      const badge = r.id === 'health' ? s.cycle : (r.id === 'routine' ? routineBadge() : info.badge);
      let texts = info.lines.slice();
      if (r.id === 'routine') {
        const rt = routineTodayList();
        const done = rt.filter((x) => routineDone(x.id)).length;
        texts = [
          rt.length ? '오늘 루틴 ' + rt.length + '개 · ' + done + '개 완료' : '오늘 도는 루틴은 없어요',
          '이번 주 흐름 · 자동화 알림'
        ];
      }
      const lines = texts.map((t, idx) =>
        '<span class="rline' + (idx ? ' dim' : '') + '">' + esc(String(t).replace(/\{\{day\}\}/g, todayName())) + '</span>'
      ).join('');
      /* 1번 카드는 CSS(:first-child)에서 전체 너비 — 드래그로 순서를 바꾸면 그 자리가 그대로 강조된다 */
      const head = '<span class="rhead">' +
          '<span class="rchip" aria-hidden="true">' + r.emoji + '</span>' +
          '<span class="rname">' + esc(r.name) + '</span>' +
          (badge ? '<span class="rbadge">' + esc(badge) + '</span>' : '') +
        '</span>';
      if (roomEditing) {
        return (
          '<div class="rcard tone-' + r.tone + '" data-drag="' + esc(r.id) + '" data-pos="' + (i + 1) + '" role="group" aria-label="' + esc((i + 1) + '번째 · ' + r.name + ' 방 — 끌어서 순서를 바꿀 수 있어요') + '">' +
            head +
            '<span class="rlines">' + lines + '</span>' +
            '<span class="rmove">' +
              '<button type="button" class="rarrow" data-rk="-1" data-rid="' + esc(r.id) + '" aria-label="' + esc(r.name) + ' 방 위로 이동"' + (i === 0 ? ' disabled' : '') + '>↑</button>' +
              '<button type="button" class="rarrow" data-rk="1" data-rid="' + esc(r.id) + '" aria-label="' + esc(r.name) + ' 방 아래로 이동"' + (i === total - 1 ? ' disabled' : '') + '>↓</button>' +
            '</span>' +
          '</div>'
        );
      }
      return (
        '<button type="button" class="rcard tone-' + r.tone + '" data-goto="' + esc(r.id) + '" aria-label="' + esc(r.name) + ' 방 상세 보기">' +
          head +
          '<span class="rlines">' + lines + '</span>' +
          '<span class="rbtn">상세 보기 <i aria-hidden="true">→</i></span>' +
        '</button>'
      );
    }).join('');
  }

  /* 편집에 들어갈 때 한 번만 흔들림 */
  function pulseWiggle() {
    const rg = $('#roomGrid');
    if (!rg) return;
    rg.classList.remove('is-wiggle');
    void rg.offsetWidth;  /* 다시 눌러도 처음부터 흔들리도록 리플로우 */
    rg.classList.add('is-wiggle');
    clearTimeout(wiggleTimer);
    wiggleTimer = setTimeout(() => {
      const g = $('#roomGrid');
      if (g) g.classList.remove('is-wiggle');
    }, 1000);
  }

  function renderRoomHead() {
    const btn = $('#roomOrderBtn');
    const hint = $('#roomHint');
    if (btn) {
      btn.textContent = roomEditing ? '완료' : '순서 편집';
      btn.classList.toggle('is-on', roomEditing);
      btn.setAttribute('aria-pressed', String(roomEditing));
      btn.setAttribute('aria-label', roomEditing ? '방 순서 편집 완료' : '방 카드 순서 편집');
    }
    if (hint) hint.textContent = roomEditing ? '끌어서 이동 · ↑↓' : D.rooms.length + '개 · 끌어서 순서 바꾸기';
  }

  /* 히어로 배너 왼쪽 아래 — 이번 달 TO-DO 고정 메모지 */
  function homeMemoContent() {
    const m = Number(todoMonth.split('-')[1]);
    const items = loadTodo(todoMonth);
    const open = items.filter((it) => !it.done);
    let body;
    if (!items.length) {
      body = '<span class="bml is-none">비어 있음</span>';
    } else if (!open.length) {
      body = '<span class="bml is-all">모두 완료!</span>';
    } else {
      const shown = open.length > 3 ? open.slice(0, 2) : open.slice(0, 3);
      body = shown.map((it) => '<span class="bml">' + esc(it.text) + '</span>').join('') +
        (open.length > shown.length ? '<span class="bmmore">+ ' + (open.length - shown.length) + '건 더</span>' : '');
    }
    const label = m + '월 TO-DO 메모 — ' +
      (items.length ? (open.length ? '미완료 ' + open.length + '건' : '모두 완료') : '비어 있음') +
      ' · TO-DO 목록으로 이동';
    return {
      html: '<span class="bmhead"><span class="bmdot" aria-hidden="true"></span><span class="bmk">' + m + '월 TO-DO</span></span>' +
        '<span class="bmbody">' + body + '</span>',
      label: label
    };
  }
  function renderHomeMemo() {
    const btn = $('#heroMemo');
    if (!btn) return;
    const c = homeMemoContent();
    btn.innerHTML = c.html;
    btn.setAttribute('aria-label', c.label);
  }

  function renderHome() {
    const hb = $('#heroBubble');
    if (hb) hb.innerHTML = heroBubbleHTML();
    const rbh = $('#rtBarHome');
    if (rbh) rbh.innerHTML = homeRoutineBarHTML();
    renderHomeMemo();
    const st = $('#strip');
    if (st) st.innerHTML = stripHTML();
    const rg = $('#roomGrid');
    if (rg) { rg.innerHTML = roomCardsHTML(); rg.classList.toggle('is-editing', roomEditing); }
    renderRoomHead();
  }

  /* ── 목표 (연간 · 월간 · 주간) ── */
  const GOAL_PERIODS = [
    { id: 'year', label: '연간' },
    { id: 'month', label: '월간' },
    { id: 'week', label: '주간' }
  ];
  function loadGoals() {
    let items = read('goals', null);
    if (!items) { items = []; write('goals', items); }
    return items;
  }
  function saveGoals(items) { write('goals', items); }

  /* 홈 카드 — 결과값만 콤팩트하게 (입력창 없이, 항목을 누르면 체크 토글) */
  function goalChipHTML(g) {
    return '<button type="button" class="gochip' + (g.done ? ' is-done' : '') + '"' +
      ' data-ck data-key="goals" data-id="' + esc(g.id) + '"' +
      ' aria-pressed="' + (!!g.done) + '" aria-label="' + esc(g.text) + (g.done ? ' — 완료 취소' : ' — 완료 표시') + '">' +
      '<i class="gock" aria-hidden="true">' + (g.done ? '✓' : '') + '</i>' +
      '<span>' + esc(g.text) + '</span></button>';
  }

  function homeGoalsHTML() {
    const all = loadGoals();
    const sum = $('#goalSum');
    if (sum) {
      const done = all.filter((g) => g.done).length;
      sum.textContent = all.length ? all.length + '개 · ' + done + '개 완료' : '연간 · 월간 · 주간';
    }
    if (!all.length) return '<p class="gohint">등록된 목표가 없어요. <b>편집</b>에서 추가해 보세요.</p>';
    return GOAL_PERIODS.map((p) => {
      const items = all.filter((g) => g.period === p.id);
      const shown = items.slice(0, 3);
      const body = shown.length
        ? shown.map(goalChipHTML).join('') +
          (items.length > shown.length ? '<span class="gomore">+' + (items.length - shown.length) + '</span>' : '')
        : '<span class="gonone">없음</span>';
      return '<div class="gorow"><em class="goperiod">' + p.label + '</em><div class="gochips">' + body + '</div></div>';
    }).join('');
  }
  function renderHomeGoals() {
    const host = $('#goalsBody');
    if (host) host.innerHTML = homeGoalsHTML();
  }

  /* 목표 관리 화면 — 추가 · 인라인 수정 · 삭제 · 체크 */
  function manageGoalRows(p) {
    const items = loadGoals().filter((g) => g.period === p);
    if (!items.length) return '<div class="empty gempty">아직 없어요. 아래에 한 줄 적어 추가해 보세요.</div>';
    return items.map((g) =>
      '<div class="row goalrow' + (g.done ? ' is-done' : '') + '">' +
        '<button type="button" class="ck' + (g.done ? ' on' : '') + '" data-ck data-key="goals" data-id="' + esc(g.id) + '" aria-pressed="' + (!!g.done) + '" aria-label="완료 표시">' + checkSVG() + '</button>' +
        '<span class="row-text' + (g.done ? ' done' : '') + '">' + esc(g.text) + '</span>' +
        '<button type="button" class="gedit" data-goaledit="' + esc(g.id) + '" aria-label="목표 수정">✎</button>' +
        '<button type="button" class="del" data-del data-key="goals" data-id="' + esc(g.id) + '" aria-label="삭제">✕</button>' +
      '</div>'
    ).join('');
  }
  function manageGroupHTML(p) {
    return '<div class="goalgroup" data-period="' + p.id + '">' +
      '<div class="gghead"><span class="ggdot" aria-hidden="true"></span>' + p.label + ' 목표</div>' +
      '<div class="gglist" id="mglist-' + p.id + '">' + manageGoalRows(p.id) + '</div>' +
      '<form class="add gadd" data-addgoal="' + p.id + '">' +
        '<input name="text" placeholder="' + p.label + ' 목표 한 줄" maxlength="90" autocomplete="off" aria-label="' + p.label + ' 목표">' +
        '<button type="submit">추가</button>' +
      '</form>' +
    '</div>';
  }
  function renderManageGoals() {
    const host = $('#goalsManageBody');
    if (host) host.innerHTML = GOAL_PERIODS.map(manageGroupHTML).join('');
  }
  function refreshGoalPeriod(period) {
    if (period) {
      const el = document.getElementById('mglist-' + period);
      if (el) el.innerHTML = manageGoalRows(period);
    }
    renderHomeGoals();
  }

  /* 목표 관리 시트 열기 / 닫기 */
  let goalSheetOpen = false;
  function openGoalSheet() {
    const sheet = $('#goalSheet');
    if (!sheet) return;
    renderManageGoals();
    sheet.hidden = false;
    goalSheetOpen = true;
    document.body.classList.add('sheet-open');
    const c = $('#goalsCloseBtn');
    if (c) c.focus();
  }
  function closeGoalSheet() {
    const sheet = $('#goalSheet');
    if (!sheet) return;
    sheet.hidden = true;
    goalSheetOpen = false;
    document.body.classList.remove('sheet-open');
    renderHomeGoals();
    const b = $('#goalsEditBtn');
    if (b) b.focus();
  }

  const FACE_SVG =
    '<svg viewBox="0 0 40 40" width="26" height="26" aria-hidden="true">' +
      '<path d="M9 12.5h16.2A5.3 5.3 0 0 1 30.5 17.8v10.4A5.3 5.3 0 0 1 25.2 33.5H14.3A5.3 5.3 0 0 1 9 28.2V12.5Z" fill="#F6C641"/>' +
      '<circle cx="16.4" cy="21.6" r="2.1" fill="#20201C"/>' +
      '<circle cx="23.2" cy="21.6" r="2.1" fill="#20201C"/>' +
      '<path d="M16.8 26.6c1.1 1.2 2.6 1.8 4.1 1.8s3-.6 4.1-1.8" stroke="#20201C" stroke-width="1.6" stroke-linecap="round" fill="none"/>' +
      '<circle cx="13.4" cy="24.3" r="1.5" fill="#F3A7A0" opacity=".75"/>' +
      '<circle cx="26.2" cy="24.3" r="1.5" fill="#F3A7A0" opacity=".75"/>' +
    '</svg>';

  function faceHTML() { return '<span class="bface" aria-hidden="true">' + FACE_SVG + '</span>'; }

  function todayName() {
    return ['일', '월', '화', '수', '목', '금', '토'][new Date().getDay()];
  }

  /* 오피스 지도 위 — 남은 일정 중 가장 급한 1~2개 */
  function bubbleHTML() {
    const up = loadSchedule('schedule')
      .filter((x) => !x.done && x.date)
      .map((x) => ({ x: x, d: dayDiff(x.date) }))
      .filter((o) => o.d !== null && o.d >= 0)
      .sort((a, b) => a.d - b.d)
      .slice(0, 2);
    if (!up.length) {
      const left = loadSchedule('schedule').filter((x) => !x.done).length;
      const msg = left ? '날짜 없는 일정만 남았어요. 날짜를 붙여두면 여기서 바로 알려드릴게요.' : '오늘 챙길 일정은 다 끝났어요.';
      return faceHTML() + '<div class="btext"><p class="bline bmain">' + esc(msg) + '</p></div>';
    }
    const lines = up.map((o, i) =>
      '<p class="bline' + (i === 0 ? ' bmain' : '') + '">' +
        '<em class="btag tone-' + esc(o.x.tone || 'red') + '">' + esc(ddLabel(o.x.date)) + '</em>' +
        '<span>' + esc(o.x.short || o.x.text) + '</span>' +
      '</p>'
    ).join('');
    return faceHTML() + '<div class="btext">' + lines + '</div>';
  }

  function renderBubble() {
    const b = $('#officeBubble');
    if (b) b.innerHTML = bubbleHTML();
  }

  /* 오피스 지도 위 — 4개 방 말풍선 핀 (풍선처럼 둥실둥실: 핀마다 다른 주기·위상) */
  const FLOAT = [
    { dur: '3.6s', del: '-0.3s' },
    { dur: '4.1s', del: '-1.4s' },
    { dur: '3.4s', del: '-2.1s' },
    { dur: '4.4s', del: '-0.9s' },
    { dur: '3.9s', del: '-1.8s' }
  ];
  function pinsHTML() {
    return D.rooms.map((r, i) => {
      const at = (r.map && r.map.at) || [50, 50];
      const note = String((r.map && r.map.note) || '').replace(/\{\{day\}\}/g, todayName());
      const f = FLOAT[i % FLOAT.length];
      return (
        '<button type="button" class="pin tone-' + esc(r.tone) + '" style="--x:' + at[0] + '%;--y:' + at[1] + '%;--fdur:' + f.dur + ';--fdel:' + f.del + '" data-goto="' + esc(r.id) + '" aria-label="' + esc(r.name) + ' 방 열기">' +
          '<span class="phead"><span class="pemoji" aria-hidden="true">' + r.emoji + '</span>' +
            '<span class="pname">' + esc(r.name) + '</span></span>' +
          (note ? '<span class="pnote">' + esc(note) + '</span>' : '') +
        '</button>'
      );
    }).join('') + todoPinHTML();
  }

  /* 지도 왼쪽 아래 — 이번 달 TO-DO 메모지 (할 일 내역 그대로, 고정) */
  function todoPinContent() {
    const m = Number(todoMonth.split('-')[1]);
    const items = loadTodo(todoMonth);
    const open = items.filter((it) => !it.done);
    let body;
    if (!items.length) {
      body = '<span class="ptline is-none">아직 비어 있어요</span>';
    } else if (!open.length) {
      body = '<span class="ptline is-all">모두 완료!</span>';
    } else {
      body = open.slice(0, 3).map((it) =>
        '<span class="ptline">' + esc(it.text) + '</span>'
      ).join('') + (open.length > 3 ? '<span class="ptmore">+ ' + (open.length - 3) + '건 더</span>' : '');
    }
    const label = 'TO-DO · ' + m + '월 — ' + (items.length ? '미완료 ' + open.length + '건' + (open.length > 3 ? ' 중 3건 표시' : '') : '아직 비어 있어요') + ' · TO-DO LIST로 이동';
    return {
      m: m,
      html: '<span class="phead"><span class="pdot" aria-hidden="true"></span><span class="pname">TO-DO · ' + m + '월</span></span>' +
        '<span class="ptext">' + body + '</span>',
      label: label
    };
  }
  function todoPinHTML() {
    const c = todoPinContent();
    return (
      '<button type="button" class="pin pin-todo" style="--x:3.2%;--y:93%" data-goto="office" data-part="todoCard" aria-label="' + esc(c.label) + '">' +
        c.html +
      '</button>'
    );
  }
  /* 투두가 바뀔 때마다 지도 메모지도 그 자리에서 다시 그린다 */
  function renderTodoPin() {
    const btn = $('.pin-todo');
    if (!btn) return;
    const c = todoPinContent();
    btn.setAttribute('aria-label', c.label);
    btn.innerHTML = c.html;
  }

  function renderPins() {
    const map = $('#map');
    if (!map) return;
    $$('.pin', map).forEach((p) => p.parentNode.removeChild(p));
    map.insertAdjacentHTML('beforeend', pinsHTML());
  }

  /* 방마다 — 그 방의 지금 상태 한두 줄 */
  function roomBubbleHTML(room) {
    let lines = (room.bubble || []).map((t) => String(t).replace(/\{\{day\}\}/g, todayName()));
    if (room.id === 'routine') {
      const list = routineTodayList();
      const done = list.filter((rt) => routineDone(rt.id)).length;
      lines = [
        list.length
          ? (done >= list.length ? '오늘 루틴 ' + list.length + '개를 다 했어요!' : '오늘 루틴 ' + list.length + '개 중 ' + done + '개 했어요.')
          : '오늘 도는 루틴은 없어요. 아래에서 새 루틴을 추가할 수 있어요.',
        '일정 탭의 반복 루틴과 같은 목록이에요. 체크는 그날 하루짜리로 남아요.'
      ];
    }
    if (!lines.length) return '';
    return faceHTML() + '<div class="btext">' + lines.map((t, i) =>
      '<p class="bline' + (i === 0 ? ' bmain' : '') + '">' + esc(t) + '</p>'
    ).join('') + '</div>';
  }

  /* ── 월별 투두리스트 ── */
  function monthKeyOf(d) {
    return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0');
  }
  let todoMonth = monthKeyOf(new Date());
  function monthLabel(mk) {
    const p = String(mk).split('-');
    return Number(p[0]) + '년 ' + Number(p[1]) + '월';
  }
  function loadTodo(mk) {
    let items = null;
    try {
      const raw = localStorage.getItem(NS + 'todo.' + mk);
      items = raw ? JSON.parse(raw) : null;
    } catch (e) { items = null; }
    return Array.isArray(items) ? items : [];
  }
  function saveTodo(mk, items) {
    try { localStorage.setItem(NS + 'todo.' + mk, JSON.stringify(items)); } catch (e) {}
  }
  function shiftMonth(mk, n) {
    const p = String(mk).split('-').map(Number);
    return monthKeyOf(new Date(p[0], p[1] - 1 + n, 1));
  }
  function todoRows(mk) {
    const items = loadTodo(mk);
    if (!items.length) return '<div class="empty">' + esc(monthLabel(mk)) + '에 적어둔 일이 없어요. 아래에 적으면 여기에 쌓여요.</div>';
    return items.map((it) =>
      '<div class="row">' +
        '<button type="button" class="ck' + (it.done ? ' on' : '') + '" data-todock="' + esc(it.id) + '" aria-pressed="' + (!!it.done) + '" aria-label="완료 표시">' + checkSVG() + '</button>' +
        '<span class="row-text' + (it.done ? ' done' : '') + '">' + esc(it.text) + '</span>' +
        '<button type="button" class="del" data-tododel="' + esc(it.id) + '" aria-label="삭제">✕</button>' +
      '</div>'
    ).join('');
  }
  function todoHTML() {
    return (
      '<div class="todomonth">' +
        '<button type="button" class="monbtn" data-todomove="-1" aria-label="이전 달">‹</button>' +
        '<span class="monlabel">' + esc(monthLabel(todoMonth)) + '</span>' +
        '<button type="button" class="monbtn" data-todomove="1" aria-label="다음 달">›</button>' +
      '</div>' +
      '<div class="list">' + todoRows(todoMonth) + '</div>' +
      '<form class="add" data-addtodo>' +
        '<input name="text" placeholder="' + esc(Number(todoMonth.split('-')[1]) + '월에 할 일') + '" maxlength="140" autocomplete="off" aria-label="할 일 추가">' +
        '<button type="submit">추가</button>' +
      '</form>'
    );
  }
  function renderTodo() {
    const host = $('#todoBody');
    if (host) host.innerHTML = todoHTML();
    renderTodoPin();
    renderHome();
  }

  /* ── 생리·컨디션 케어 ── */
  function cycleFormHTML(s) {
    return (
      '<form class="add cycadd" data-addperiod>' +
        '<div class="srow">' +
          '<label class="cyc-f">시작<input type="date" name="start" max="' + esc(s.today) + '" value="' + esc(s.today) + '" aria-label="생리 시작일"></label>' +
          '<label class="cyc-f">종료<input type="date" name="end" aria-label="생리 종료일 (선택)"></label>' +
        '</div>' +
        '<button type="submit">기록 추가</button>' +
      '</form>'
    );
  }

  function cycleHTML() {
    const s = cycleState();
    const c = s.c;
    const checked = c.showInSchedule !== false;

    const tagsHTML = CYCLE_TAGS.map((t) => {
      const on = s.todayTags.indexOf(t) >= 0;
      return '<button type="button" class="cyctag' + (on ? ' on' : '') + '" data-cyctag="' + esc(t) + '" aria-pressed="' + on + '">' + esc(t) + '</button>';
    }).join('');

    const tagBlock =
      '<div class="cyc-block">' +
        '<div class="cyc-block-head">오늘 컨디션<span>눌러서 체크</span></div>' +
        '<div class="cyctags">' + tagsHTML + '</div>' +
      '</div>';

    const recs = c.periods.slice().sort((a, b) => (a.start < b.start ? 1 : a.start > b.start ? -1 : 0)).map((p) => {
      const days = p.end ? diffDays(p.start, p.end) + 1 : null;
      const endText = p.end ? (p.end.slice(0, 7) === p.start.slice(0, 7) ? Number(p.end.split('-')[2]) + '일' : mdText(p.end)) : '';
      return '<div class="cycrec">' +
        '<span class="cycrec-d">' + esc(niceDate(p.start)) + (p.end ? ' ~ ' + esc(endText) : ' ~ 진행 중') + '</span>' +
        (days ? '<span class="cycrec-n">' + days + '일</span>' : '') +
        '<button type="button" class="del" data-cycdel="' + esc(p.id) + '" aria-label="기록 삭제">✕</button>' +
      '</div>';
    }).join('');

    const recBlock =
      '<div class="cyc-block">' +
        '<div class="cyc-block-head">생리 기록<span>' + (c.periods.length ? c.periods.length + '건' : '아직 없음') + '</span></div>' +
        (recs || '<div class="empty">기록을 넣으면 다음 예정일부터 계산해요.</div>') +
        cycleFormHTML(s) +
      '</div>';

    const lenBlock =
      '<div class="cyc-block">' +
        '<div class="cyc-block-head">주기 설정<span>' +
          (c.manualCycle ? '직접 설정' : (s.autoCycle ? '최근 ' + s.gaps.length + '회 평균 ' + s.autoCycle + '일' : '기본 28일')) +
        '</span></div>' +
        '<form class="cyc-len" data-setcycle>' +
          '<input type="number" name="len" min="18" max="45" inputmode="numeric" value="' + s.len + '" aria-label="주기 일수">' +
          '<span class="cyc-unit">일</span>' +
          '<button type="submit">주기 저장</button>' +
          (c.manualCycle ? '<button type="button" class="cyc-auto" data-autocycle>자동 평균</button>' : '') +
        '</form>' +
      '</div>';

    const toggleBlock =
      '<label class="cyc-toggle"><input type="checkbox" data-cycsched' + (checked ? ' checked' : '') + '>' +
        '<span>오피스 일정·루틴에 예정일·배란일 함께 보기</span></label>';

    if (s.empty) {
      return (
        '<div class="cyc-guide">최근 생리 시작일을 넣으면 배란일·예정일·주기별 건강 분석이 바로 나와요.</div>' +
        recBlock + tagBlock + lenBlock + toggleBlock
      );
    }

    if (s.futureOnly) {
      return (
        '<div class="cyc-guide">오늘 기준으로 지난 생리 시작일을 하나 넣어주시면 예정일·배란일과 주기 분석이 나와요. (지금은 미래 날짜만 기록되어 있어요)</div>' +
        recBlock + tagBlock + lenBlock + toggleBlock
      );
    }

    const lenFact = (s.len >= 21 && s.len <= 35) ? '정상 범위(21~35일)' : (s.len < 21 ? '21일보다 짧아요' : '35일보다 길어요');
    const regFact = s.regular === null
      ? '기록이 2회 이상 쌓이면 규칙성도 계산해요'
      : (s.regular ? '최근 ' + s.gaps.length + '회 편차 ' + s.spread + '일 · 규칙적' : '최근 ' + s.gaps.length + '회 편차 ' + s.spread + '일 · 기복이 있어요');
    const plenFact = (s.plen >= 3 && s.plen <= 7) ? '정상 범위(3~7일)' : '3~7일 범위를 벗어나요';

    const tips = ['<li><b>' + esc(s.phase) + ' · 주기 ' + s.cycleDay + '일째</b><span>' + esc(PHASE_TIPS[s.phase]) + '</span></li>'];
    s.todayTags.slice(0, 3).forEach((t) => {
      if (SYMPTOM_TIPS[t]) tips.push('<li><b>' + esc(t) + '</b><span>' + esc(SYMPTOM_TIPS[t]) + '</span></li>');
    });

    const summary =
      '<div class="cyc-hero">' +
        '<div class="cyc-next">' +
          '<span class="cyc-k">다음 생리 예정일</span>' +
          '<strong>' + esc(niceDate(s.nextStart)) + '</strong>' +
          '<span class="badge tone-pink">' + esc(ddayText(s.nextStart)) + '</span>' +
        '</div>' +
        '<div class="cyc-grid">' +
          '<div><span>배란 예정일</span><b>' + esc(niceDate(s.ovulation)) + ' <i>' + esc(ddayText(s.ovulation)) + '</i></b></div>' +
          '<div><span>가임기</span><b>' + esc(mdText(s.fertileStart)) + ' ~ ' + esc(mdText(s.fertileEnd)) + '</b></div>' +
          '<div><span>현재 단계</span><b><em class="cyc-phase">' + esc(s.phase) + '</em> 주기 ' + s.cycleDay + '일째</b></div>' +
          '<div><span>주기</span><b>' + s.len + '일 · ' + (c.manualCycle ? '직접 설정' : '자동') + '</b></div>' +
        '</div>' +
      '</div>' +
      '<div class="cyc-analysis">' +
        '<h4>오늘의 컨디션 분석</h4>' +
        '<ul class="cyc-tips">' + tips.join('') + '</ul>' +
        '<p class="cyc-facts">주기 ' + s.len + '일 · ' + esc(lenFact) + '<br>' +
          '생리 기간 ' + s.plen + '일 · ' + esc(plenFact) + '<br>' +
          (s.regular === null ? '규칙성 — 주기 간격이 2번 이상 쌓이면 계산해요' : '규칙성 — ' + esc(regFact)) + '</p>' +
        (s.late > 0 ? '<p class="cyc-late">예정일이 ' + s.late + '일 지났어요. 기록이 빠졌는지 확인해 보세요.</p>' : '') +
      '</div>';

    return summary + recBlock + tagBlock + lenBlock + toggleBlock;
  }

  function renderCycleCard() {
    const host = $('#cycleBody');
    if (host) host.innerHTML = cycleHTML();
    renderHome();
  }

  /* 오피스 일정·루틴에 함께 보이는 생리·배란 예정 */
  function cycleSchedRows() {
    const s = cycleState();
    if (s.empty || s.futureOnly || s.c.showInSchedule === false) return '';
    const rows = [
      { label: '다음 생리 예정일', date: s.nextStart },
      { label: '배란 예정일', date: s.ovulation }
    ];
    return rows.map((r) =>
      '<div class="row sched-auto">' +
        '<span class="autoicon" aria-hidden="true">🩸</span>' +
        '<div class="grow">' +
          '<div class="row-top"><span class="row-title">' + esc(r.label) + '</span>' +
            '<span class="badge tone-pink">' + esc(ddayText(r.date)) + '</span></div>' +
          '<div class="row-meta">' + esc(niceDate(r.date)) + ' 예상 · 자동</div>' +
        '</div>' +
      '</div>'
    ).join('');
  }

  function schedRow(it, kind) {
    const storeKey = kind === 'routine' ? 'routine' : 'schedule';
    const isRt = kind === 'routine';
    const done = isRt ? routineDone(it.id) : !!it.done;
    const d = dayDiff(it.date);
    const badge = isRt
      ? '<span class="badge tone-blue">' + esc(it.when || '매번') + '</span>'
      : (it.date ? '<span class="badge tone-' + (it.tone || 'purple') + (d !== null && d < 0 ? ' faded' : '') + '">' + esc(ddLabel(it.date)) + '</span>' : '');
    const meta = isRt
      ? (it.note ? '<div class="row-meta">' + esc(it.note) + '</div>' : '')
      : '<div class="row-meta">' + esc(it.when || niceDate(it.date)) + '</div>';
    const note = (!isRt && it.note) ? '<div class="row-note">' + esc(it.note) + '</div>' : '';
    const ckAttrs = isRt
      ? ' data-rtck="' + esc(it.id) + '" data-rtdate="' + todayStr() + '"'
      : ' data-ck data-key="' + storeKey + '" data-id="' + esc(it.id) + '"';
    return (
      '<div class="row' + (done ? ' is-done' : '') + '">' +
        '<button type="button" class="ck' + (done ? ' on' : '') + '"' + ckAttrs + ' aria-pressed="' + (!!done) + '" aria-label="완료 표시">' + checkSVG() + '</button>' +
        '<div class="grow">' +
          '<div class="row-top"><span class="row-title">' + esc(it.text) + '</span>' + badge + '</div>' +
          meta + note +
        '</div>' +
        '<button type="button" class="del" data-del data-key="' + storeKey + '" data-id="' + esc(it.id) + '" aria-label="삭제">✕</button>' +
      '</div>'
    );
  }

  function schedHTML() {
    const evs = loadSchedule('schedule').slice().sort((a, b) => {
      if (!a.date && !b.date) return 0;
      if (!a.date) return 1;
      if (!b.date) return -1;
      return a.date < b.date ? -1 : a.date > b.date ? 1 : 0;
    });
    const rts = loadSchedule('routine');
    const autoRows = cycleSchedRows();
    return (
      '<div class="group">' +
        '<div class="group-head"><span>다가오는 일정</span><span class="gnum">' + (evs.length + (autoRows ? 2 : 0)) + '</span></div>' +
        autoRows +
        (evs.length ? evs.map((it) => schedRow(it, 'schedule')).join('') : (autoRows ? '' : '<div class="empty">아직 적어둔 일정이 없어요.</div>')) +
      '</div>' +
      '<div class="group">' +
        '<div class="group-head"><span>반복 루틴</span><span class="gnum">' + rts.length + '</span></div>' +
        (rts.length ? rts.map((it) => schedRow(it, 'routine')).join('') : '<div class="empty">아직 적어둔 루틴이 없어요.</div>') +
      '</div>' +
      '<form class="add schedadd" data-addsched>' +
        '<input name="text" placeholder="새 일정이나 루틴" maxlength="120" autocomplete="off" aria-label="일정 내용">' +
        '<div class="srow">' +
          '<select name="kind" aria-label="일정 또는 루틴"><option value="event">일정</option><option value="routine">루틴</option></select>' +
          '<input name="date" type="date" aria-label="날짜">' +
          '<button type="submit">추가</button>' +
        '</div>' +
      '</form>'
    );
  }

  function renderSched() {
    renderHome();
    const host = $('#schedBody');
    if (host) host.innerHTML = schedHTML();
  }

  /* ── 루틴 (매일 · 요일 반복 — 일정 탭의 반복 루틴과 같은 목록) ── */
  const DAY_LABEL = ['일', '월', '화', '수', '목', '금', '토'];
  const RT_SLOTS = [
    { id: 'morning', label: '아침' },
    { id: 'day', label: '낮' },
    { id: 'evening', label: '저녁' }
  ];
  const ALL_DAYS = [0, 1, 2, 3, 4, 5, 6];
  let routineDate = todayStr();

  function parseRoutineDays(when) {
    const s = String(when || '');
    if (!s || /매일/.test(s)) return ALL_DAYS.slice();
    const clean = s.replace(/요일/g, '');
    const found = [];
    DAY_LABEL.forEach((ch, dow) => { if (clean.indexOf(ch) >= 0 && found.indexOf(dow) < 0) found.push(dow); });
    return found.length ? found : ALL_DAYS.slice();
  }
  function routineDays(rt) {
    if (Array.isArray(rt.days) && rt.days.length) return rt.days.slice();
    return parseRoutineDays(rt.when);
  }
  function routineSlot(rt) {
    if (rt.slot) return rt.slot;
    const m = String(rt.when || '').match(/(\d{1,2}):(\d{2})/);
    if (m) {
      const h = Number(m[1]);
      if (h < 11) return 'morning';
      if (h < 17) return 'day';
      return 'evening';
    }
    return 'day';
  }
  function routineLabel(days, time) {
    const d = (days && days.length ? days : ALL_DAYS).slice();
    let label;
    if (d.length === 7) label = '매일';
    else if (d.length === 5 && [1, 2, 3, 4, 5].every((x) => d.indexOf(x) >= 0)) label = '평일';
    else if (d.length === 2 && d.indexOf(0) >= 0 && d.indexOf(6) >= 0) label = '주말';
    else label = [1, 2, 3, 4, 5, 6, 0].filter((x) => d.indexOf(x) >= 0).map((x) => DAY_LABEL[x]).join('·');
    return label + (time ? ' ' + time : '');
  }
  /* 예전에 저장된 루틴 항목에도 이모지·소요시간을 한 번 채워 준다 */
  function syncRoutineMeta() {
    const all = loadSchedule('routine');
    let changed = false;
    const out = all.map((it) => {
      const seed = (D.routines || []).filter((d) => d.id === it.id)[0];
      if (!seed) return it;
      const patch = {};
      if (!it.emoji && seed.emoji) patch.emoji = seed.emoji;
      if (!it.mins && seed.mins) patch.mins = seed.mins;
      if (!Object.keys(patch).length) return it;
      changed = true;
      return Object.assign({}, it, patch);
    });
    if (changed) write('routine', out);
  }

  function routineLog() { return read('routineLog', []) || []; }
  function routineDone(id, date) {
    const d = date || todayStr();
    return routineLog().some((x) => x && x.id === id && x.d === d);
  }
  function toggleRoutineDone(id, date) {
    const d = date || todayStr();
    const all = routineLog();
    const has = all.some((x) => x && x.id === id && x.d === d);
    const kept = all.filter((x) => x && !(x.id === id && x.d === d));
    if (!has) kept.push({ id: id, d: d });
    write('routineLog', kept.slice(-800));
  }
  function routineTodayList(date) {
    const d = date || todayStr();
    const dow = new Date(d2t(d)).getDay();
    return loadSchedule('routine').filter((rt) => routineDays(rt).indexOf(dow) >= 0);
  }
  function routineBadge() {
    const list = routineTodayList();
    if (!list.length) return '오늘 없음';
    return list.filter((rt) => routineDone(rt.id)).length + '/' + list.length;
  }

  function routineRowHTML(rt, date) {
    const done = routineDone(rt.id, date);
    return (
      '<div class="row' + (done ? ' is-done' : '') + '">' +
        '<button type="button" class="ck' + (done ? ' on' : '') + '" data-rtck="' + esc(rt.id) + '" data-rtdate="' + esc(date) + '" aria-pressed="' + done + '" aria-label="오늘 루틴 완료 표시">' + checkSVG() + '</button>' +
        '<div class="grow">' +
          '<div class="row-top"><span class="row-title">' + esc(rt.text) + '</span>' +
            '<span class="badge tone-' + esc(rt.tone || 'blue') + '">' + esc(rt.when || '매일') + '</span></div>' +
          (rt.note ? '<div class="row-meta">' + esc(rt.note) + '</div>' : '') +
        '</div>' +
        '<button type="button" class="del" data-rtdel="' + esc(rt.id) + '" aria-label="루틴 삭제">✕</button>' +
      '</div>'
    );
  }

  /* ── 오늘 루틴 — 루티너리처럼 (번호·이모지·체크·끌어서 순서) ── */
  const SLOT_EMOJI = { morning: '🌅', day: '☀️', evening: '🌙' };
  function rtTime(rt) {
    const m = String(rt.when || '').match(/(\d{1,2}:\d{2})/);
    return m ? m[1] : '';
  }
  function rtEmoji(rt) {
    if (rt.emoji) return rt.emoji;
    return SLOT_EMOJI[routineSlot(rt)] || '⏰';
  }
  function routineSkipped(id, date) {
    const d = date || todayStr();
    return (read('routineSkip', []) || []).some((x) => x && x.id === id && x.d === d);
  }
  function toggleRoutineSkip(id, date) {
    const d = date || todayStr();
    const all = read('routineSkip', []) || [];
    const has = all.some((x) => x && x.id === id && x.d === d);
    const kept = all.filter((x) => x && !(x.id === id && x.d === d));
    if (!has) kept.push({ id: id, d: d });
    write('routineSkip', kept.slice(-800));
  }
  function routineLeft(date) {
    const d = date || todayStr();
    return routineTodayList(d).filter((rt) => !routineDone(rt.id, d) && !routineSkipped(rt.id, d));
  }

  function rtItemHTML(rt, idx, date) {
    const done = routineDone(rt.id, date);
    const skipped = !done && routineSkipped(rt.id, date);
    const bits = [];
    if (rtTime(rt)) bits.push(rtTime(rt));
    if (Number(rt.mins)) bits.push(rt.mins + '분');
    const meta = bits.length ? bits.join(' · ') : (rt.when || '매일');
    return (
      '<div class="rtitem' + (done ? ' is-done' : '') + (skipped ? ' is-skip' : '') + '" data-rtid="' + esc(rt.id) + '">' +
        '<button type="button" class="rtgrip" data-rtgrip="' + esc(rt.id) + '" aria-label="' + esc(rt.text) + ' 순서 옮기기 — 끌어서 이동">⠿</button>' +
        '<span class="rtnum" aria-hidden="true">' + (idx + 1) + '</span>' +
        '<span class="rtemo" aria-hidden="true">' + rtEmoji(rt) + '</span>' +
        '<span class="rtbody">' +
          '<b class="rtttl">' + esc(rt.text) + '</b>' +
          '<span class="rtmeta">' + esc(meta) + (skipped ? ' · 건너뜀' : '') + '</span>' +
        '</span>' +
        '<button type="button" class="rtck' + (done ? ' on' : '') + '" data-rtck="' + esc(rt.id) + '" data-rtdate="' + esc(date) + '" aria-pressed="' + done + '" aria-label="' + esc(rt.text) + ' 완료 표시">' + checkSVG() + '</button>' +
        '<span class="rtacts">' +
          '<button type="button" data-rtitemskip="' + esc(rt.id) + '" aria-label="' + esc(rt.text) + (skipped ? ' 건너뛰기 취소' : ' 오늘 건너뛰기') + '">' + (skipped ? '되돌리기' : '건너뛰기') + '</button>' +
          '<button type="button" data-rtdel="' + esc(rt.id) + '" aria-label="' + esc(rt.text) + ' 삭제">삭제</button>' +
        '</span>' +
      '</div>'
    );
  }

  function routineTodayHTML() {
    const date = todayStr();
    const list = routineTodayList(date);
    if (!list.length) {
      return '<div class="empty">오늘 도는 루틴이 없어요. + 로 추가하면 매일·요일 반복으로 여기에 나와요.</div>' +
        '<div class="rtfoot"><button type="button" class="rtplus" data-rtaddopen aria-label="루틴 추가">+</button></div>' +
        '<div class="rtaddwrap" id="rtAddWrap" hidden>' + routineFormHTML() + '</div>';
    }
    const doneN = list.filter((rt) => routineDone(rt.id, date)).length;
    const skipN = list.filter((rt) => !routineDone(rt.id, date) && routineSkipped(rt.id, date)).length;
    return (
      '<div class="rtlhead">' +
        '<span class="rtlsum"><b>' + doneN + '</b> / ' + list.length + ' 완료' + (skipN ? ' · ' + skipN + '개 건너뜀' : '') + '</span>' +
        '<span class="rtlhint">⠿ 끌어서 순서</span>' +
      '</div>' +
      '<div class="rtlist">' + list.map((rt, i) => rtItemHTML(rt, i, date)).join('') + '</div>' +
      '<div class="rtfoot">' +
        '<button type="button" class="rtstart" data-rtplayer>▶ 지금 루틴 시작</button>' +
        '<button type="button" class="rtplus" data-rtaddopen aria-label="루틴 추가">+</button>' +
      '</div>' +
      '<div class="rtaddwrap" id="rtAddWrap" hidden>' + routineFormHTML() + '</div>'
    );
  }

  /* 이번 달 — 루틴을 하나라도 마친 날에 노란 동그라미 */
  function routineMonthHTML() {
    const today = todayStr();
    const t = d2t(today);
    const y = new Date(t).getFullYear();
    const m = new Date(t).getMonth();
    const firstDow = new Date(y, m, 1).getDay();
    const daysIn = new Date(y, m + 1, 0).getDate();
    const log = routineLog();
    const doneBy = {};
    log.forEach((x) => { if (x && x.d) doneBy[x.d] = (doneBy[x.d] || 0) + 1; });
    const all = loadSchedule('routine');
    let filled = 0;
    let cells = '';
    for (let i = 0; i < firstDow; i++) cells += '<span class="rcal-d is-blank"></span>';
    for (let day = 1; day <= daysIn; day++) {
      const ds = y + '-' + String(m + 1).padStart(2, '0') + '-' + String(day).padStart(2, '0');
      const dow = new Date(y, m, day).getDay();
      const due = all.filter((rt) => routineDays(rt).indexOf(dow) >= 0).length;
      const got = Math.min(doneBy[ds] || 0, due || 0);
      const isToday = ds === today;
      const cls = 'rcal-d' + (got > 0 ? ' is-on' : '') + (due > 0 && got >= due ? ' is-full' : '') +
        (isToday ? ' is-today' : '') + (ds > today ? ' is-future' : '');
      if (got > 0) filled += 1;
      cells += '<span class="' + cls + '"' + (got ? ' title="' + esc(niceDate(ds)) + ' 루틴 ' + got + '개 완료"' : '') + '>' + day + '</span>';
    }
    const head = ['일', '월', '화', '수', '목', '금', '토']
      .map((d, i) => '<span class="rcal-w' + (i === 0 ? ' sun' : (i === 6 ? ' sat' : '')) + '">' + d + '</span>').join('');
    return (
      '<div class="rcal">' +
        '<div class="rcal-top"><b>' + (m + 1) + '월</b><span>루틴 ' + filled + '일 완료</span></div>' +
        '<div class="rcal-grid">' + head + cells + '</div>' +
      '</div>'
    );
  }

  /* ── 루틴 플레이어 (▶ 지금 루틴 시작) ── */
  let rtPlayerIndex = 0;
  let rtPlayerPlaying = false;
  let rtPlayerOpen = false;

  function rtPlayerList() { return routineTodayList(todayStr()); }

  function rtPlayerHTML() {
    const today = todayStr();
    const list = rtPlayerList();
    const total = list.length;
    if (!total) {
      return '<div class="rtp-empty"><b>오늘 도는 루틴이 없어요</b><p>루틴 방에서 + 로 추가해 보세요.</p></div>' +
        '<div class="rtp-foot"><button type="button" class="rtp-wide" data-rtplclose>닫기</button></div>';
    }
    if (rtPlayerIndex >= total) {
      const doneN = list.filter((rt) => routineDone(rt.id, today)).length;
      return (
        '<div class="rtp-doneemo" aria-hidden="true">🌼</div>' +
        '<div class="rtp-done"><b>오늘 루틴 완료!</b><p>' + total + '개 중 ' + doneN + '개 마쳤어요. 이 흐름 그대로 내일도.</p></div>' +
        '<div class="rtp-foot"><button type="button" class="rtp-wide" data-rtplclose>닫기</button></div>'
      );
    }
    const cur = list[rtPlayerIndex];
    const next = list[rtPlayerIndex + 1];
    const steps = list.map((rt, i) => {
      const done = routineDone(rt.id, today);
      const cls = 'rtp-step' + (i === rtPlayerIndex ? ' is-cur' : '') + (done ? ' is-done' : '') + (i < rtPlayerIndex && !done ? ' is-past' : '');
      return '<button type="button" class="' + cls + '" data-rtplstep="' + i + '" aria-label="' + esc((i + 1) + '번째 ' + rt.text + ' — 이 단계로 이동') + '">' +
        '<span class="rtp-dot">' + (done ? '✓' : (i + 1)) + '</span>' +
        '<span class="rtp-stt">' + rtEmoji(rt) + ' ' + esc(rt.text) + '</span>' +
        '<span class="rtp-stm">' + esc(rtTime(rt) || '') + '</span>' +
      '</button>';
    }).join('');
    return (
      '<div class="rtp-steps">' + steps + '</div>' +
      '<div class="rtp-now">' +
        '<span class="rtp-k">' + (rtPlayerIndex + 1) + ' / ' + total + '</span>' +
        '<h3>' + rtEmoji(cur) + ' ' + esc(cur.text) + '</h3>' +
        (next ? '<p class="rtp-next">다음 · ' + rtEmoji(next) + ' ' + esc(next.text) + '</p>' : '<p class="rtp-next">마지막 단계예요</p>') +
      '</div>' +
      '<div class="rtp-foot">' +
        '<button type="button" class="rtp-small" data-rtplskip>건너뛰기</button>' +
        '<button type="button" class="rtp-big' + (rtPlayerPlaying ? ' is-going' : '') + '" data-rtplnext aria-label="' + (rtPlayerPlaying ? '이 단계 완료하고 다음으로' : '루틴 시작') + '">' + (rtPlayerPlaying ? '✓' : '▶') + '</button>' +
        '<button type="button" class="rtp-small" data-rtplclose>취소</button>' +
      '</div>'
    );
  }

  function renderRtPlayer() {
    const body = $('#rtPlayerBody');
    if (body) body.innerHTML = rtPlayerHTML();
    const sub = $('#rtPlayerSub');
    if (sub) {
      const total = rtPlayerList().length;
      const left = routineLeft().length;
      sub.textContent = total ? total + '개 · ' + left + '개 남음' : '오늘 루틴';
    }
  }
  function openRoutinePlayer() {
    const sheet = $('#rtPlayer');
    if (!sheet) return;
    const list = rtPlayerList();
    const firstLeft = list.findIndex((rt) => !routineDone(rt.id) && !routineSkipped(rt.id));
    rtPlayerIndex = firstLeft >= 0 ? firstLeft : (list.length ? list.length : 0);
    rtPlayerPlaying = false;
    rtPlayerOpen = true;
    sheet.hidden = false;
    document.body.classList.add('sheet-open');
    renderRtPlayer();
  }
  function closeRoutinePlayer() {
    const sheet = $('#rtPlayer');
    rtPlayerOpen = false;
    rtPlayerPlaying = false;
    if (sheet) sheet.hidden = true;
    document.body.classList.remove('sheet-open');
  }
  function rtPlayerAdvance() {
    const list = rtPlayerList();
    const cur = list[rtPlayerIndex];
    if (!cur) return;
    if (!rtPlayerPlaying) { rtPlayerPlaying = true; renderRtPlayer(); return; }
    if (!routineDone(cur.id)) toggleRoutineDone(cur.id);
    rtPlayerPlaying = false;
    rtPlayerIndex += 1;
    renderRtPlayer();
    renderRoutine();
  }
  function rtPlayerSkip() {
    const list = rtPlayerList();
    const cur = list[rtPlayerIndex];
    if (!cur) return;
    if (!routineSkipped(cur.id)) toggleRoutineSkip(cur.id);
    rtPlayerPlaying = false;
    rtPlayerIndex += 1;
    renderRtPlayer();
    renderRoutine();
  }

  function homeRoutineBarHTML() {
    const today = todayStr();
    const list = routineTodayList(today);
    const left = routineLeft(today);
    if (!list.length) {
      return '<span class="rtbh-ic" aria-hidden="true">▶</span>' +
        '<span class="rtbh-tx"><b>오늘 루틴</b><em>아직 오늘 도는 루틴이 없어요</em></span>';
    }
    if (!left.length) {
      const doneN = list.filter((rt) => routineDone(rt.id, today)).length;
      return '<span class="rtbh-ic is-done" aria-hidden="true">✓</span>' +
        '<span class="rtbh-tx"><b>오늘 루틴</b><em>' + (doneN === list.length ? '다 마쳤어요! ' : '') + list.length + '개 중 ' + doneN + '개 완료</em></span>' +
        '<span class="rtbh-go is-done">완료</span>';
    }
    const next = left[0];
    return '<span class="rtbh-ic" aria-hidden="true">▶</span>' +
      '<span class="rtbh-tx"><b>오늘 루틴</b><em>' + left.length + '개 남음 · 다음 ' + esc(next.text) + '</em></span>' +
      '<span class="rtbh-go">시작</span>';
  }

  function automationHTML() {
    const list = D.automations || [];
    if (!list.length) return '<div class="empty">등록된 자동화 알림이 없어요.</div>';
    const row = (a) =>
      '<div class="autorow' + (a.on ? '' : ' is-off') + '">' +
        '<span class="autoic" aria-hidden="true">' + a.icon + '</span>' +
        '<span class="autotext">' + esc(a.text) + '</span>' +
        '<span class="autowhen">' + esc(a.when) + '</span>' +
        '<span class="autostate' + (a.on ? ' on' : '') + '">' + (a.on ? '켜짐' : '일시정지') + '</span>' +
      '</div>';
    const on = list.filter((a) => a.on);
    const off = list.filter((a) => !a.on);
    return '<div class="autolist">' +
      '<div class="autogroup">켜져 있는 알림<span>' + on.length + '개</span></div>' + on.map(row).join('') +
      (off.length ? '<div class="autogroup">일시정지<span>' + off.length + '개</span></div>' + off.map(row).join('') : '') +
      '</div>' +
      '<p class="autonote">2026-12-01 기준이에요. 끄거나 켜려면 고봉이에게 말해 주세요.</p>';
  }

  function routineFormHTML() {
    const dayOpts = [
      { v: 'daily', l: '매일' }, { v: 'weekday', l: '평일 (월~금)' }, { v: 'weekend', l: '주말 (토·일)' },
      { v: '1', l: '매주 월' }, { v: '2', l: '매주 화' }, { v: '3', l: '매주 수' },
      { v: '4', l: '매주 목' }, { v: '5', l: '매주 금' }, { v: '6', l: '매주 토' }, { v: '0', l: '매주 일' }
    ];
    return '<form class="add rtfadd" data-addroutine>' +
      '<input name="text" placeholder="루틴 이름 (예: 저녁 영양제 챙기기)" maxlength="90" autocomplete="off" aria-label="루틴 이름">' +
      '<div class="srow">' +
        '<select name="slot" aria-label="시간대">' + RT_SLOTS.map((s) => '<option value="' + s.id + '"' + (s.id === 'day' ? ' selected' : '') + '>' + s.label + '</option>').join('') + '</select>' +
        '<select name="days" aria-label="반복">' + dayOpts.map((o) => '<option value="' + o.v + '"' + (o.v === 'daily' ? ' selected' : '') + '>' + o.l + '</option>').join('') + '</select>' +
        '<input type="time" name="time" aria-label="시간 (선택)">' +
        '<button type="submit">추가</button>' +
      '</div>' +
    '</form>';
  }

  function renderRoutine() {
    const t = $('#routineTodayBody');
    if (t) t.innerHTML = routineTodayHTML();
    const m = $('#routineMonthBody');
    if (m) m.innerHTML = routineMonthHTML();
    const bub = $('.roombubble[data-bubble="routine"]');
    if (bub) {
      const room = D.rooms.filter((r) => r.id === 'routine')[0];
      if (room) bub.innerHTML = roomBubbleHTML(room);
    }
    renderHome();
  }

  /* ── 방 ── */
  function checkSVG() {
    return '<svg viewBox="0 0 16 16" width="12" height="12" aria-hidden="true"><path d="M3 8.6 6.3 12 13 4.6" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"/></svg>';
  }

  function listRows(id) {
    const items = loadList(id);
    if (!items.length) return '<div class="empty">아직 비어 있어요. 아래에 적으면 여기에 쌓여요.</div>';
    return items.map((it) =>
      '<div class="row">' +
        '<button type="button" class="ck' + (it.done ? ' on' : '') + '" data-ck data-key="list.' + id + '" data-id="' + esc(it.id) + '" aria-pressed="' + (!!it.done) + '" aria-label="완료 표시">' + checkSVG() + '</button>' +
        '<span class="row-text' + (it.done ? ' done' : '') + '">' + esc(it.text) + '</span>' +
        '<button type="button" class="del" data-del data-key="list.' + id + '" data-id="' + esc(it.id) + '" aria-label="삭제">✕</button>' +
      '</div>'
    ).join('');
  }

  function statusRows(def) {
    const items = loadStatus(def.id);
    if (!items.length) return '<div class="empty">아직 비어 있어요. 아래에 적으면 여기에 쌓여요.</div>';
    return items.map((it) => {
      const s = Math.min(it.status || 0, def.statuses.length - 1);
      return (
        '<div class="row">' +
          '<button type="button" class="statusbtn s' + s + '" data-status data-id="' + esc(it.id) + '" title="눌러서 상태 바꾸기">' + esc(def.statuses[s]) + '</button>' +
          '<span class="row-text">' + esc(it.text) + '</span>' +
          '<button type="button" class="del" data-del data-key="status.' + def.id + '" data-id="' + esc(it.id) + '" aria-label="삭제">✕</button>' +
        '</div>'
      );
    }).join('');
  }

  function shortcutsHTML(part) {
    if (!(part.shortcuts || []).length) return '';
    return '<div class="linkrow scrow">' + part.shortcuts.map((s) =>
      '<a class="linkbtn' + (s.strong ? ' strong' : '') + '" href="' + esc(s.href) + '" target="_blank" rel="noopener">' + esc(s.label) + ' ↗</a>'
    ).join('') + '</div>';
  }

  function partHTML(room, part) {
    const key = room.id + '-' + part.id;
    const meta = (part.meta || []).length
      ? '<div class="meta">' + part.meta.map((m) => '<span class="mchip">' + esc(m) + '</span>').join('') + '</div>'
      : '';
    const link = part.link
      ? '<a class="linkbtn" href="' + esc(part.link.href) + '" target="_blank" rel="noopener">' + esc(part.link.label) + ' ↗</a>'
      : '';
    const goTo = part.goto
      ? '<button type="button" class="linkbtn" data-goto="' + esc(part.goto.tab) + '" data-part="' + esc(part.goto.part) + '">' + esc(part.goto.label) + ' →</button>'
      : '';
    const chips = (part.chips || []).length
      ? '<div class="chips small">' + part.chips.map((c) => '<span class="chip plain">' + esc(c) + '</span>').join('') + '</div>'
      : '';
    let table = '';
    if (part.table) {
      table = '<div class="tablewrap"><table class="diet">' +
        '<thead><tr><th>요일</th><th>아침</th><th>저녁</th></tr></thead><tbody>' +
        part.table.map((r) => '<tr><th scope="row">' + esc(r[0]) + '</th><td>' + esc(r[1]) + '</td><td>' + esc(r[2]) + '</td></tr>').join('') +
        '</tbody></table></div>';
    }
    let books = '';
    if (part.books) {
      const extra = (part.booksTotal || part.books.length) - part.books.length;
      books = '<div class="booklist"><ul>' + part.books.map((b) => '<li>' + esc(b) + '</li>').join('') + '</ul>' +
        '<p class="books-note">내 책장 ' + (part.booksTotal || part.books.length) + '권' + (extra > 0 ? ' 중 자주 보는 ' + part.books.length + '권' : '') + ' · 빌릴 때 상호대차로</p></div>';
    }
    const body = part.cycle
      ? '<div id="cycleBody">' + cycleHTML() + '</div>'
      : (part.routineToday
        ? '<div id="routineTodayBody">' + routineTodayHTML() + '</div>' + routineFormHTML()
        : (part.routineMonth
          ? '<div id="routineMonthBody">' + routineMonthHTML() + '</div>'
          : (part.automation
            ? '<div id="routineAutoBody">' + automationHTML() + '</div>'
            : (part.list
              ? '<div class="list">' + listRows(part.list.id) + '</div>' +
                '<form class="add" data-addlist="' + part.list.id + '">' +
                  '<input name="text" placeholder="' + esc(part.list.placeholder || '새 항목') + '" maxlength="140" autocomplete="off" aria-label="' + esc(part.title) + ' 항목 추가">' +
                  '<button type="submit">추가</button>' +
                '</form>'
              : (part.statusList
                ? '<div class="list">' + statusRows(part.statusList) + '</div>' +
                  '<form class="add" data-addstatus="' + part.statusList.id + '">' +
                    '<input name="text" placeholder="' + esc(part.statusList.placeholder || '새 항목') + '" maxlength="140" autocomplete="off" aria-label="' + esc(part.title) + ' 추가">' +
                    '<button type="submit">추가</button>' +
                  '</form>'
                : '')))));

    return (
      '<article class="card part' + ((part.table || part.cycle || part.routineToday || part.routineMonth || part.automation) ? ' wide' : '') + '" data-part-id="' + key + '" id="' + key + '">' +
        '<header class="part-head">' +
          '<span class="icon tone-' + (part.tone || room.tone) + '">' + (part.icon || room.emoji) + '</span>' +
          '<div class="part-title"><h3>' + esc(part.title) + '</h3>' + meta + '</div>' +
        '</header>' +
        (part.desc ? '<p class="desc">' + esc(part.desc) + '</p>' : '') +
        (link || goTo ? '<div class="linkrow">' + link + goTo + '</div>' : '') +
        shortcutsHTML(part) +
        chips + table + books + body +
      '</article>'
    );
  }

  function roomHTML(room) {
    return (
      '<div class="backrow"><button type="button" class="backbtn" data-goto="office">← 홈</button><span class="backtitle">' + esc(room.name) + '</span></div>' +
      '<div class="bubble roombubble" data-bubble="' + room.id + '">' + roomBubbleHTML(room) + '</div>' +
      '<div class="roomhead">' +
        '<span class="ricon tone-' + room.tone + '">' + room.emoji + '</span>' +
        '<div class="rtext"><h2>' + esc(room.name) + '</h2><p>' + esc(room.sub) + '</p></div>' +
        '<span class="head-hint">' + room.parts.length + '개 파트</span>' +
      '</div>' +
      room.parts.map((p) => partHTML(room, p)).join('')
    );
  }

  /* ── 검색 ── */
  function buildIndex() {
    const idx = [];
    D.rooms.forEach((room) => {
      room.parts.forEach((part) => {
        idx.push({ tab: room.id, part: room.id + '-' + part.id, where: room.name + ' · ' + part.title, text: part.title + ' ' + (part.desc || ''), kind: '카드' });
        if (part.list) loadList(part.list.id).forEach((it) => idx.push({ tab: room.id, part: room.id + '-' + part.id, where: room.name + ' · ' + part.title, text: it.text, kind: '메모' }));
        if (part.statusList) loadStatus(part.statusList.id).forEach((it) => idx.push({ tab: room.id, part: room.id + '-' + part.id, where: room.name + ' · ' + part.title, text: it.text, kind: '블로그' }));
        if (part.books) part.books.forEach((b) => idx.push({ tab: room.id, part: room.id + '-' + part.id, where: room.name + ' · 관심도서', text: b, kind: '도서' }));
        (part.meta || []).forEach((m) => idx.push({ tab: room.id, part: room.id + '-' + part.id, where: room.name + ' · ' + part.title, text: m, kind: '정보' }));
      });
    });
    loadSchedule('schedule').forEach((it) => idx.push({ tab: 'schedule', part: 'schedCard', where: '일정 · 루틴', text: it.text + ' ' + (it.note || '') + ' ' + (it.when || ''), kind: '일정' }));
    loadSchedule('routine').forEach((it) => idx.push({ tab: 'schedule', part: 'schedCard', where: '일정 · 루틴', text: it.text + ' ' + (it.note || '') + ' ' + (it.when || ''), kind: '루틴' }));

    // 월별 투두
    try {
      for (let i = 0; i < localStorage.length; i++) {
        const k = localStorage.key(i);
        if (!k || k.indexOf(NS + 'todo.') !== 0) continue;
        const mk = k.slice((NS + 'todo.').length);
        loadTodo(mk).forEach((it) => idx.push({
          tab: 'todo', part: 'todoCard',
          where: '[' + Number(mk.split('-')[1]) + '월 투두]',
          text: it.text, kind: '할 일'
        }));
      }
    } catch (e) {}

    // 생리·컨디션
    const cs = cycleState();
    if (!cs.empty && !cs.futureOnly) {
      idx.push({ tab: 'health', part: 'health-cycle', where: '건강·미용 · 생리·컨디션', text: '다음 생리 예정일 ' + niceDate(cs.nextStart) + ' ' + ddayText(cs.nextStart), kind: '주기' });
      idx.push({ tab: 'health', part: 'health-cycle', where: '건강·미용 · 생리·컨디션', text: '배란 예정일 ' + niceDate(cs.ovulation) + ' · 가임기 ' + mdText(cs.fertileStart) + '~' + mdText(cs.fertileEnd), kind: '주기' });
      (cs.todayTags || []).forEach((t) => idx.push({ tab: 'health', part: 'health-cycle', where: '건강·미용 · 생리·컨디션', text: '오늘 컨디션 ' + t, kind: '컨디션' }));
    }
    return idx;
  }

  function runSearch(q) {
    const panel = $('#searchPanel');
    const query = q.trim().toLowerCase();
    const qclear = $('#qclear');
    if (qclear) qclear.hidden = !query;
    if (!panel) return;
    if (!query) { panel.hidden = true; panel.innerHTML = ''; return; }
    const hits = buildIndex().filter((e) => (e.text || '').toLowerCase().indexOf(query) >= 0).slice(0, 24);
    panel.hidden = false;
    panel.innerHTML = hits.length
      ? '<p class="res-head">' + hits.length + '건 찾았어요</p>' + hits.map((h) =>
          '<button type="button" class="sres" data-goto="' + h.tab + '" data-part="' + h.part + '">' +
            '<span class="swhere">' + esc(h.where) + '</span>' +
            '<span class="stext">' + esc(h.text) + '</span>' +
            '<span class="skind">' + esc(h.kind) + '</span>' +
          '</button>'
        ).join('')
      : '<div class="empty big">‘' + esc(q) + '’에 해당하는 게 없어요.<br>일정이나 메모에 있는 말로 다시 찾아보세요.</div>';
  }

  /* ── 이동 ── */
  function navigate(tabId, partKey) {
    roomsHost();
    if (roomEditing) { roomEditing = false; renderHome(); }
    $$('.tab').forEach((sec) => sec.classList.toggle('is-on', sec.id === 'tab-' + tabId));
    $$('.bnav').forEach((b) => {
      const on = b.dataset.goto === tabId || (b.dataset.goto === 'office' && D.rooms.some((r) => r.id === tabId));
      b.classList.toggle('is-on', on);
    });
    const panel = $('#searchPanel');
    if (panel && tabId !== 'schedule') { panel.hidden = true; panel.innerHTML = ''; }
    const q = $('#q');
    if (q && tabId !== 'schedule') q.value = '';
    const qc = $('#qclear');
    if (qc) qc.hidden = true;
    if (history.replaceState) history.replaceState(null, '', '#' + tabId);
    if (partKey) {
      const el = document.getElementById(partKey);
      if (el) {
        setTimeout(() => {
          el.scrollIntoView({ block: 'center', behavior: 'smooth' });
          el.classList.add('flash');
          setTimeout(() => el.classList.remove('flash'), 1500);
        }, 40);
        return;
      }
    }
    window.scrollTo(0, 0);
  }

  /* ── 이벤트 ── */
  document.addEventListener('click', (e) => {
    /* 방 카드 순서 편집 */
    if (e.target.closest('#roomOrderBtn')) {
      roomEditing = !roomEditing;
      renderHome();
      if (roomEditing) pulseWiggle();
      return;
    }
    const rk = e.target.closest('[data-rk]');
    if (rk && rk.closest('#roomGrid')) {
      if (Date.now() < roomDragBlockUntil) return;
      reorderRoom(rk.dataset.rid, Number(rk.dataset.rk));
      return;
    }

    const move = e.target.closest('[data-todomove]');
    if (move) {
      todoMonth = shiftMonth(todoMonth, Number(move.dataset.todomove) || 0);
      renderTodo();
      return;
    }

    const tck = e.target.closest('[data-todock]');
    if (tck) {
      const items = loadTodo(todoMonth).map((it) => it.id === tck.dataset.todock ? Object.assign({}, it, { done: !it.done }) : it);
      saveTodo(todoMonth, items);
      tck.classList.toggle('on');
      tck.setAttribute('aria-pressed', tck.classList.contains('on'));
      const row = tck.closest('.row');
      const txt = row && row.querySelector('.row-text');
      if (txt) txt.classList.toggle('done');
      if (row) row.classList.toggle('is-done');
      renderTodoPin();
      renderHome();
      return;
    }

    const tdel = e.target.closest('[data-tododel]');
    if (tdel) {
      saveTodo(todoMonth, loadTodo(todoMonth).filter((it) => it.id !== tdel.dataset.tododel));
      const host = tdel.closest('.list');
      if (host) host.innerHTML = todoRows(todoMonth);
      renderTodoPin();
      renderHome();
      return;
    }

    const tag = e.target.closest('[data-cyctag]');
    if (tag) {
      const c = loadCycle();
      const t = tag.dataset.cyctag;
      const day = todayStr();
      const list = (c.symptoms[day] || []).slice();
      const i = list.indexOf(t);
      if (i >= 0) list.splice(i, 1); else list.push(t);
      if (list.length) c.symptoms[day] = list; else delete c.symptoms[day];
      saveCycle(c);
      renderCycleCard();
      return;
    }

    const cdel = e.target.closest('[data-cycdel]');
    if (cdel) {
      const c = loadCycle();
      c.periods = c.periods.filter((p) => p.id !== cdel.dataset.cycdel);
      saveCycle(c);
      renderCycleCard();
      renderSched();
      return;
    }

    const auto = e.target.closest('[data-autocycle]');
    if (auto) {
      const c = loadCycle();
      c.manualCycle = false;
      saveCycle(c);
      renderCycleCard();
      renderSched();
      return;
    }
  });

  /* ── 루틴 방 · 목표 수정 ── */
  document.addEventListener('click', (e) => {
    if (e.target.closest('[data-rtplayer]')) { openRoutinePlayer(); return; }
    if (e.target.closest('[data-rtplclose]')) { closeRoutinePlayer(); return; }
    if (e.target.id === 'rtPlayer') { closeRoutinePlayer(); return; }
    if (e.target.closest('[data-rtplnext]')) { rtPlayerAdvance(); return; }
    if (e.target.closest('[data-rtplskip]')) { rtPlayerSkip(); return; }
    const rtStep = e.target.closest('[data-rtplstep]');
    if (rtStep) {
      rtPlayerIndex = Number(rtStep.dataset.rtplstep) || 0;
      rtPlayerPlaying = false;
      renderRtPlayer();
      return;
    }
    const rtIs = e.target.closest('[data-rtitemskip]');
    if (rtIs) {
      toggleRoutineSkip(rtIs.dataset.rtitemskip);
      renderRoutine();
      return;
    }
    const rtAddBtn = e.target.closest('[data-rtaddopen]');
    if (rtAddBtn) {
      const w = $('#rtAddWrap');
      if (w) {
        w.hidden = !w.hidden;
        const inp = w.querySelector('input[name="text"]');
        if (inp && !w.hidden) inp.focus();
      }
      return;
    }
    const nav = e.target.closest('[data-rtrprev],[data-rtrnext],[data-rttoday]');
    if (nav) {
      const today = todayStr();
      if (nav.hasAttribute('data-rttoday')) routineDate = today;
      else if (nav.hasAttribute('data-rtrprev')) routineDate = addDays(routineDate > today ? today : routineDate, -1);
      else {
        const next = addDays(routineDate, 1);
        if (next > today) return;
        routineDate = next;
      }
      const host = $('#routineTodayBody');
      if (host) host.innerHTML = routineTodayHTML();
      return;
    }

    const rtck = e.target.closest('[data-rtck]');
    if (rtck) {
      toggleRoutineDone(rtck.dataset.rtck, rtck.dataset.rtdate);
      renderRoutine();
      renderSched();
      return;
    }

    const rtdel = e.target.closest('[data-rtdel]');
    if (rtdel) {
      write('routine', loadSchedule('routine').filter((it) => it.id !== rtdel.dataset.rtdel));
      renderRoutine();
      renderSched();
      return;
    }

    const ge = e.target.closest('[data-goaledit]');
    if (ge) {
      const id = ge.dataset.goaledit;
      const row = ge.closest('.row');
      const span = row && row.querySelector('.row-text');
      const cur = loadGoals().filter((g) => g.id === id)[0];
      if (!row || !span || !cur) return;
      const input = document.createElement('input');
      input.type = 'text';
      input.className = 'goaledit';
      input.maxLength = 90;
      input.value = cur.text;
      input.setAttribute('aria-label', '목표 수정');
      span.parentNode.replaceChild(input, span);
      input.focus();
      input.select();
      let closed = false;
      const finish = (save) => {
        if (closed) return;
        closed = true;
        const v = input.value.trim();
        if (save && v && v !== cur.text) {
          saveGoals(loadGoals().map((g) => g.id === id ? Object.assign({}, g, { text: v }) : g));
        }
        refreshGoalPeriod(cur.period);
      };
      input.addEventListener('keydown', (ev) => {
        if (ev.key === 'Enter') { ev.preventDefault(); finish(true); }
        else if (ev.key === 'Escape') { ev.preventDefault(); finish(false); }
      });
      input.addEventListener('blur', () => finish(true));
      return;
    }
  });

  /* ── 방 카드 직접 끌기 (Pointer Events — iOS Safari 손가락 터치 포함) ── */
  let roomDrag = null;
  let roomDragBlockUntil = 0;
  let dragScrollTimer = null;

  function ghostFollow(d) {
    if (!d || !d.ghost) return;
    d.ghost.style.transform = 'translate3d(' + (d.x - d.offX - d.gx) + 'px,' + (d.y - d.offY - d.gy) + 'px,0) scale(1.04)';
  }

  /* 손가락 위치를 보고 '놓일 자리'를 실시간으로 비벼 넣는다 (대상 카드가 밀리며 빈 자리가 보인다) */
  function placeDragCard(d) {
    const grid = $('#roomGrid');
    if (!grid || !d || !d.el) return;
    const ph = d.el;
    const others = $$('#roomGrid .rcard').filter((c) => c !== ph);
    let ref = null;
    for (let i = 0; i < others.length; i++) {
      const r = others[i].getBoundingClientRect();
      const before = (d.y < r.top) || (d.y <= r.bottom && d.x < r.left + r.width / 2);
      if (before) { ref = others[i]; break; }
    }
    if (ref) {
      if (ph.nextElementSibling !== ref) grid.insertBefore(ph, ref);
    } else if (grid.lastElementChild !== ph) {
      grid.appendChild(ph);
    }
    /* 끌고 있는 동안에는 1번 자리 전체 너비가 지금 첫 카드 따라 움직이도록 포지션 표시도 갱신 */
    const cards = $$('#roomGrid .rcard');
    cards.forEach((c, idx) => { if (c.hasAttribute('data-pos')) c.setAttribute('data-pos', String(idx + 1)); });
  }

  function startRoomDrag(d) {
    if (!d || d.active || !d.el || !d.el.isConnected) return;
    const rect = d.el.getBoundingClientRect();
    d.active = true;
    clearTimeout(d.hold);
    d.offX = d.x - rect.left;
    d.offY = d.y - rect.top;
    d.gx = rect.left;
    d.gy = rect.top;
    const g = d.el.cloneNode(true);
    g.removeAttribute('data-drag');
    g.removeAttribute('id');
    g.setAttribute('aria-hidden', 'true');
    g.classList.add('rcard-ghost');
    g.style.width = rect.width + 'px';
    g.style.height = rect.height + 'px';
    g.style.left = rect.left + 'px';
    g.style.top = rect.top + 'px';
    document.body.appendChild(g);
    d.ghost = g;
    d.el.classList.add('is-hold');
    document.body.classList.add('is-room-dragging');
    if (d.el.setPointerCapture) { try { d.el.setPointerCapture(d.pid); } catch (err) {} }
    ghostFollow(d);
    placeDragCard(d);
    if (navigator.vibrate) { try { navigator.vibrate(8); } catch (err) {} }
    startDragScroll();
  }

  function endRoomDrag(save) {
    const d = roomDrag;
    roomDrag = null;
    stopDragScroll();
    if (!d) return;
    clearTimeout(d.hold);
    if (d.ghost && d.ghost.parentNode) d.ghost.parentNode.removeChild(d.ghost);
    if (d.el && d.el.classList) d.el.classList.remove('is-hold');
    document.body.classList.remove('is-room-dragging');
    if (!d.active) return;
    roomDragBlockUntil = Date.now() + 400;
    if (save) {
      const grid = $('#roomGrid');
      const order = grid ? $$('#roomGrid .rcard').map((c) => c.dataset.drag).filter(Boolean) : [];
      if (order.length) saveRoomOrder(order);
    }
    renderHome();
  }

  /* 화면 가장자리로 끌면 자동 스크롤 — 맨 아래 카드를 1번까지 올릴 수 있게 */
  function dragScrollTick() {
    const d = roomDrag;
    if (!d || !d.active) { dragScrollTimer = null; return; }
    const edge = 78;
    const h = window.innerHeight || 640;
    let dy = 0;
    if (d.y < edge) dy = -Math.min(18, Math.ceil((edge - d.y) / 4));
    else if (d.y > h - edge) dy = Math.min(18, Math.ceil((d.y - (h - edge)) / 4));
    if (dy) {
      const before = window.pageYOffset;
      window.scrollBy(0, dy);
      if (window.pageYOffset !== before) placeDragCard(d);
    }
    dragScrollTimer = requestAnimationFrame(dragScrollTick);
  }
  function startDragScroll() {
    if (!dragScrollTimer) dragScrollTimer = requestAnimationFrame(dragScrollTick);
  }
  function stopDragScroll() {
    if (dragScrollTimer) { cancelAnimationFrame(dragScrollTimer); dragScrollTimer = null; }
  }

  document.addEventListener('pointerdown', (e) => {
    if (!roomEditing) return;
    if (e.pointerType === 'mouse' && e.button !== 0) return;
    if (!e.target.closest) return;
    if (e.target.closest('.rmove')) return;          /* ↑ ↓ 버튼은 그대로 누르게 */
    const card = e.target.closest('#roomGrid .rcard[data-drag]');
    if (!card) return;
    roomDrag = {
      id: card.dataset.drag, el: card, pid: e.pointerId,
      sx: e.clientX, sy: e.clientY, x: e.clientX, y: e.clientY,
      active: false, ghost: null, hold: null
    };
    /* 꾹 누르기(240ms)만으로도 집히고, 움직이면 바로 끌린다 */
    roomDrag.hold = setTimeout(() => { const d = roomDrag; if (d && !d.active) startRoomDrag(d); }, 240);
  }, { passive: true });

  document.addEventListener('pointermove', (e) => {
    const d = roomDrag;
    if (!d || e.pointerId !== d.pid) return;
    d.x = e.clientX;
    d.y = e.clientY;
    if (!d.active) {
      if (Math.abs(d.x - d.sx) + Math.abs(d.y - d.sy) < 9) return;
      startRoomDrag(d);
    }
    ghostFollow(d);
    placeDragCard(d);
    if (e.cancelable) e.preventDefault();
  }, { passive: false });

  document.addEventListener('pointerup', (e) => {
    const d = roomDrag;
    if (!d || e.pointerId !== d.pid) return;
    endRoomDrag(true);
  });

  document.addEventListener('pointercancel', (e) => {
    const d = roomDrag;
    if (!d || e.pointerId !== d.pid) return;
    endRoomDrag(true);
  });

  /* ── 루틴 항목 끌어서 순서 바꾸기 (⠿ 손잡이) ── */
  let rtDrag = null;
  let rtScrollRaf = null;

  function saveRoutineOrder(visibleIds, newOrder) {
    const all = loadSchedule('routine');
    const byId = {};
    all.forEach((it) => { byId[it.id] = it; });
    const out = [];
    let k = 0;
    all.forEach((it) => {
      if (visibleIds.indexOf(it.id) >= 0) {
        const id = newOrder[k];
        k += 1;
        out.push(byId[id] || it);
      } else out.push(it);
    });
    write('routine', out);
  }

  function rtReorderTo(y) {
    if (!rtDrag) return;
    const host0 = rtDrag.el.parentNode;
    if (!host0) return;
    const rows = $$('#routineTodayBody .rtitem').filter((x) => x !== rtDrag.el);
    let ref = null;
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i].getBoundingClientRect();
      if (y < r.top + r.height / 2) { ref = rows[i]; break; }
    }
    if (ref) {
      if (rtDrag.el.nextElementSibling !== ref) host0.insertBefore(rtDrag.el, ref);
    } else if (host0.lastElementChild !== rtDrag.el) {
      host0.appendChild(rtDrag.el);
    }
    $$('#routineTodayBody .rtitem').forEach((row, i) => {
      const n = row.querySelector('.rtnum');
      if (n) n.textContent = String(i + 1);
    });
  }

  function rtScrollTick() {
    if (!rtDrag) { rtScrollRaf = null; return; }
    const edge = 84;
    const h = window.innerHeight || 640;
    let dy = 0;
    if (rtDrag.y < edge) dy = -Math.min(16, Math.ceil((edge - rtDrag.y) / 4));
    else if (rtDrag.y > h - edge) dy = Math.min(16, Math.ceil((rtDrag.y - (h - edge)) / 4));
    if (dy) {
      const before = window.pageYOffset;
      window.scrollBy(0, dy);
      if (window.pageYOffset !== before) rtReorderTo(rtDrag.y);
    }
    rtScrollRaf = requestAnimationFrame(rtScrollTick);
  }

  function endRtDrag(save) {
    const d = rtDrag;
    rtDrag = null;
    if (rtScrollRaf) { cancelAnimationFrame(rtScrollRaf); rtScrollRaf = null; }
    if (!d) return;
    if (d.ghost && d.ghost.parentNode) d.ghost.parentNode.removeChild(d.ghost);
    if (d.el && d.el.classList) d.el.classList.remove('is-hold');
    document.body.classList.remove('is-rt-dragging');
    if (save) {
      const ids = $$('#routineTodayBody .rtitem').map((x) => x.dataset.rtid);
      if (ids.length && d.visible) saveRoutineOrder(d.visible, ids);
    }
    renderRoutine();
  }

  document.addEventListener('pointerdown', (e) => {
    if (!e.target.closest) return;
    const grip = e.target.closest('[data-rtgrip]');
    if (!grip) return;
    const row = grip.closest('.rtitem');
    if (!row) return;
    const r = row.getBoundingClientRect();
    const g = row.cloneNode(true);
    g.classList.add('rtitem-ghost');
    g.removeAttribute('data-rtid');
    g.style.width = r.width + 'px';
    g.style.left = r.left + 'px';
    g.style.top = r.top + 'px';
    document.body.appendChild(g);
    row.classList.add('is-hold');
    document.body.classList.add('is-rt-dragging');
    rtDrag = {
      el: row, ghost: g, pid: e.pointerId,
      offY: e.clientY - r.top, gy: r.top, y: e.clientY,
      visible: $$('#routineTodayBody .rtitem').map((x) => x.dataset.rtid)
    };
    try { grip.setPointerCapture(e.pointerId); } catch (err) {}
    if (e.cancelable) e.preventDefault();
    if (!rtScrollRaf) rtScrollRaf = requestAnimationFrame(rtScrollTick);
  });

  document.addEventListener('pointermove', (e) => {
    if (!rtDrag || e.pointerId !== rtDrag.pid) return;
    rtDrag.y = e.clientY;
    if (rtDrag.ghost) {
      rtDrag.ghost.style.transform = 'translate3d(0,' + (e.clientY - rtDrag.offY - rtDrag.gy) + 'px,0) scale(1.02)';
    }
    rtReorderTo(e.clientY);
    if (e.cancelable) e.preventDefault();
  }, { passive: false });

  document.addEventListener('pointerup', (e) => {
    if (!rtDrag || e.pointerId !== rtDrag.pid) return;
    endRtDrag(true);
  });
  document.addEventListener('pointercancel', (e) => {
    if (!rtDrag || e.pointerId !== rtDrag.pid) return;
    endRtDrag(true);
  });

  document.addEventListener('keydown', (e) => {
    if (e.key !== 'Escape') return;
    if (rtDrag) { endRtDrag(true); return; }
    if (rtPlayerOpen) { closeRoutinePlayer(); return; }
    if (roomDrag) { endRoomDrag(false); return; }
    if (roomEditing) { roomEditing = false; renderHome(); }
  });

  document.addEventListener('change', (e) => {
    if (e.target.matches('[data-cycsched]')) {
      const c = loadCycle();
      c.showInSchedule = !!e.target.checked;
      saveCycle(c);
      renderSched();
    }
  });

  document.addEventListener('click', (e) => {
    if (e.target.closest('[data-goalsopen]')) { openGoalSheet(); return; }
    if (e.target.closest('[data-goalsclose]')) { closeGoalSheet(); return; }
    if (e.target.id === 'goalSheet') { closeGoalSheet(); return; }

    const gotoBtn = e.target.closest('[data-goto]');
    if (gotoBtn) {
      navigate(gotoBtn.dataset.goto, gotoBtn.dataset.part || '');
      return;
    }

    const ck = e.target.closest('[data-ck]');
    if (ck) {
      const key = ck.dataset.key;
      const id = ck.dataset.id;
      if (key.indexOf('list.') === 0) {
        const listId = key.slice(5);
        const items = loadList(listId).map((it) => it.id === id ? Object.assign({}, it, { done: !it.done }) : it);
        saveList(listId, items);
        ck.classList.toggle('on'); ck.setAttribute('aria-pressed', ck.classList.contains('on'));
        const row = ck.closest('.row');
        const txt = row && row.querySelector('.row-text');
        if (txt) txt.classList.toggle('done');
        row && row.classList.toggle('is-done');
        renderHome();
        return;
      }
      if (key === 'goals') {
        const cur = loadGoals().filter((it) => it.id === id)[0];
        saveGoals(loadGoals().map((it) => it.id === id ? Object.assign({}, it, { done: !it.done }) : it));
        refreshGoalPeriod(cur && cur.period);
        return;
      }
      const kind = key; // 'schedule'
      const items = loadSchedule(kind).map((it) => it.id === id ? Object.assign({}, it, { done: !it.done }) : it);
      write(kind, items);
      renderSched();
      return;
    }

    const del = e.target.closest('[data-del]');
    if (del) {
      const key = del.dataset.key, id = del.dataset.id;
      if (key === 'goals') {
        const cur = loadGoals().filter((it) => it.id === id)[0];
        saveGoals(loadGoals().filter((it) => it.id !== id));
        refreshGoalPeriod(cur && cur.period);
        return;
      }
      if (key.indexOf('list.') === 0) {
        const listId = key.slice(5);
        saveList(listId, loadList(listId).filter((it) => it.id !== id));
        const host = del.closest('.list');
        if (host) host.innerHTML = listRows(listId);
        renderHome();
      } else if (key.indexOf('status.') === 0) {
        const sid = key.slice(7);
        saveStatus(sid, loadStatus(sid).filter((it) => it.id !== id));
        const host = del.closest('.list');
        if (host) host.innerHTML = statusRows(STATUS[sid]);
        renderHome();
      } else {
        write(key, loadSchedule(key).filter((it) => it.id !== id));
        renderSched();
      }
      return;
    }

    const st = e.target.closest('[data-status]');
    if (st) {
      const row = st.closest('.row');
      const card = st.closest('.part');
      const sid = card ? card.querySelector('[data-addstatus]').dataset.addstatus : null;
      if (!sid) return;
      const items = loadStatus(sid).map((it) => {
        if (it.id !== st.dataset.id) return it;
        const next = ((it.status || 0) + 1) % STATUS[sid].statuses.length;
        return Object.assign({}, it, { status: next });
      });
      saveStatus(sid, items);
      const host = st.closest('.list');
      if (host) host.innerHTML = statusRows(STATUS[sid]);
      renderHome();
      return;
    }
  });

  document.addEventListener('submit', (e) => {
    const form = e.target;
    if (form.matches('[data-addgoal]')) {
      e.preventDefault();
      const period = form.dataset.addgoal;
      const input = form.querySelector('input[name="text"]');
      const text = input.value.trim();
      if (!text) { input.focus(); return; }
      saveGoals(loadGoals().concat([{ id: uid(), period: period, text: text, done: false }]));
      input.value = '';
      refreshGoalPeriod(period);
      input.focus();
      return;
    }
    if (form.matches('[data-addroutine]')) {
      e.preventDefault();
      const input = form.querySelector('[name="text"]');
      const text = input.value.trim();
      if (!text) { input.focus(); return; }
      const slot = form.querySelector('[name="slot"]').value;
      const dv = form.querySelector('[name="days"]').value;
      const time = form.querySelector('[name="time"]').value || '';
      let days = ALL_DAYS.slice();
      if (dv === 'weekday') days = [1, 2, 3, 4, 5];
      else if (dv === 'weekend') days = [0, 6];
      else if (dv !== 'daily') days = [Number(dv)];
      const arr = loadSchedule('routine');
      arr.push({ id: uid(), text: text, when: routineLabel(days, time), slot: slot, days: days, note: '', done: false });
      write('routine', arr);
      input.value = '';
      form.querySelector('[name="time"]').value = '';
      routineDate = todayStr();
      renderRoutine();
      renderSched();
      input.focus();
      return;
    }
    if (form.matches('[data-addtodo]')) {
      e.preventDefault();
      const input = form.querySelector('input[name="text"]');
      const text = input.value.trim();
      if (!text) { input.focus(); return; }
      saveTodo(todoMonth, loadTodo(todoMonth).concat([{ id: uid(), text: text, done: false }]));
      input.value = '';
      const host = form.parentElement.querySelector('.list');
      if (host) host.innerHTML = todoRows(todoMonth);
      renderTodoPin();
      renderHome();
      input.focus();
      return;
    }
    if (form.matches('[data-addperiod]')) {
      e.preventDefault();
      const c = loadCycle();
      const sInput = form.querySelector('[name="start"]');
      const eInput = form.querySelector('[name="end"]');
      const start = sInput.value;
      let end = eInput.value;
      if (!start) { sInput.focus(); return; }
      if (end && diffDays(start, end) < 0) end = '';
      if (c.periods.some((p) => p.start === start)) { sInput.value = ''; eInput.value = ''; return; }
      c.periods.push({ id: uid(), start: start, end: end || '' });
      saveCycle(c);
      renderCycleCard();
      renderSched();
      return;
    }
    if (form.matches('[data-setcycle]')) {
      e.preventDefault();
      const c = loadCycle();
      const n = Math.max(18, Math.min(45, Number(form.querySelector('[name="len"]').value) || 28));
      c.cycleLength = n;
      c.manualCycle = true;
      saveCycle(c);
      renderCycleCard();
      renderSched();
      return;
    }
    if (form.matches('[data-addlist]')) {
      e.preventDefault();
      const listId = form.dataset.addlist;
      const input = form.querySelector('input[name="text"]');
      const text = input.value.trim();
      if (!text) { input.focus(); return; }
      saveList(listId, loadList(listId).concat([{ id: uid(), text: text, done: false }]));
      input.value = '';
      const host = form.parentElement.querySelector('.list');
      if (host) host.innerHTML = listRows(listId);
      renderHome();
      input.focus();
      return;
    }
    if (form.matches('[data-addstatus]')) {
      e.preventDefault();
      const sid = form.dataset.addstatus;
      const input = form.querySelector('input[name="text"]');
      const text = input.value.trim();
      if (!text) { input.focus(); return; }
      saveStatus(sid, loadStatus(sid).concat([{ id: uid(), text: text, status: 0 }]));
      input.value = '';
      const host = form.parentElement.querySelector('.list');
      if (host) host.innerHTML = statusRows(STATUS[sid]);
      renderHome();
      input.focus();
      return;
    }
    if (form.matches('[data-addsched]')) {
      e.preventDefault();
      const kind = form.querySelector('[name="kind"]').value;
      const input = form.querySelector('[name="text"]');
      const dateInput = form.querySelector('[name="date"]');
      const text = input.value.trim();
      if (!text) { input.focus(); return; }
      const arr = loadSchedule(kind);
      if (kind === 'event') {
        arr.push({ id: uid(), text: text, date: dateInput.value || '', when: niceDate(dateInput.value) || '날짜 미정', note: '', tone: 'blue', done: false });
        dateInput.value = '';
      } else {
        arr.push({ id: uid(), text: text, when: '직접 추가', note: '', done: false });
      }
      write(kind === 'routine' ? 'routine' : 'schedule', arr);
      input.value = '';
      renderSched();
      return;
    }
  });

  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape' && goalSheetOpen && !e.target.closest('.goaledit')) {
      e.preventDefault();
      closeGoalSheet();
    }
  });

  document.addEventListener('input', (e) => {
    if (e.target.id === 'q') runSearch(e.target.value);
    if (e.target.name === 'kind') {
      const form = e.target.closest('form');
      const d = form.querySelector('[name="date"]');
      if (d) d.hidden = e.target.value !== 'event';
    }
  });

  document.addEventListener('click', (e) => {
    if (e.target.id === 'qclear') {
      $('#q').value = '';
      runSearch('');
      $('#q').focus();
    }
  });

  /* 시드 루틴의 시간·설명은 데이터가 바뀌면 저장된 목록에도 맞춰 준다 (직접 추가한 루틴은 그대로) */
  function syncSeedRoutines() {
    const stored = read('routine', null);
    if (!Array.isArray(stored)) return;
    let changed = false;
    const next = stored.map((it) => {
      const seed = (D.routines || []).filter((s) => s.id === it.id)[0];
      if (!seed) return it;
      const merged = Object.assign({}, it, { text: seed.text, when: seed.when, slot: seed.slot, days: seed.days, note: seed.note, tone: seed.tone });
      if (JSON.stringify(merged) !== JSON.stringify(it)) changed = true;
      return merged;
    });
    if (changed) write('routine', next);
    /* 블로그 체험단 체크리스트의 옛 시간 표기(아침 브리핑(07:45))를 시간 없는 문구로 맞춘다 */
    const bl = read('list.sns-blogexp', null);
    if (Array.isArray(bl)) {
      let ch = false;
      const nb = bl.map((it) => {
        if (!it || typeof it.text !== 'string') return it;
        if (it.text.indexOf('아침 브리핑(') !== 0) return it;
        ch = true;
        return Object.assign({}, it, { text: it.text.replace(/^아침 브리핑\([^)]*\)에서 /, '아침 브리핑에서 ') });
      });
      if (ch) write('list.sns-blogexp', nb);
    }
  }

  /* ── 1회성 데이터 정리 ── */
  const MIG_KEY = 'mig.20261201c';
  function migrate() {
    let done = null;
    try { done = localStorage.getItem(NS + MIG_KEY); } catch (e) { done = null; }
    if (done) return;
    let raw = null;
    try { raw = localStorage.getItem(NS + 'schedule'); } catch (e) { raw = null; }
    if (raw) {
      let items = null;
      try { items = JSON.parse(raw); } catch (e) { items = null; }
      if (Array.isArray(items)) {
        const kept = items.filter((it) => !(it && (it.id === 'sch-parenting' || String(it.text || '').indexOf('긍정양육') !== -1)));
        if (kept.length !== items.length) write('schedule', kept);
      }
    }
    /* 블로그 체험단 루틴(2026-12-01) — 이미 저장된 루틴 목록에도 한 번 넣어 준다 */
    let rr = null;
    try { rr = JSON.parse(localStorage.getItem(NS + 'routine') || 'null'); } catch (e) { rr = null; }
    if (Array.isArray(rr) && !rr.some((it) => it && it.id === 'rt-blogexp')) {
      const seed = (D.routines || []).filter((it) => it.id === 'rt-blogexp');
      if (seed.length) write('routine', rr.concat(seed.map((it) => Object.assign({ id: it.id || uid(), done: false }, clone(it)))));
    }
    write(MIG_KEY, true);
  }

  /* ── 시작 ── */
  function init() {
    migrate();
    syncSeedRoutines();
    syncRoutineMeta();
    const d = new Date();
    const live = $('#liveDate');
    if (live) live.textContent = String(d.getMonth() + 1).padStart(2, '0') + '.' + String(d.getDate()).padStart(2, '0');
    roomsHost();
    renderHome();
    const sb = $('#schedBody');
    if (sb) sb.innerHTML = schedHTML();
    renderTodo();
    $('#footLinks').innerHTML = D.links.map((l) =>
      '<a href="' + esc(l.href) + '" target="_blank" rel="noopener">' + esc(l.label) + ' ↗</a>'
    ).join('');
    const hash = (location.hash || '').replace('#', '');
    if (hash && (hash === 'office' || hash === 'schedule' || hash === 'todo' || D.rooms.some((r) => r.id === hash))) navigate(hash, '');
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
})();
