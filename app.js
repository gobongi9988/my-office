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
  /* n개월 뒤 같은 날 — 그 달에 없는 날짜면 그 달 마지막 날로 */
  function addMonthsStr(s, n) {
    const p = String(s).split('-').map(Number);
    const y = p[0], m = p[1] - 1 + n;
    const last = new Date(y, m + 1, 0).getDate();
    return t2d(new Date(y, m, Math.min(p[2], last)).getTime());
  }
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
    const t0 = todayStr();
    const end = addMonthsStr(t0, 1);
    const span = diffDays(t0, end);
    const evs = loadSchedule('schedule').filter((x) => !x.done && x.date);
    const today = evs.filter((x) => dayDiff(x.date) <= 0).length;
    /* 주요일정 — 오늘부터 1달 뒤까지 예정된 미완료 일정만 */
    const main = evs.filter((x) => {
      const d = diffDays(t0, x.date);
      return d >= 0 && d <= span;
    }).length;
    /* 할일 — 지금 달의 미완료 TO-DO */
    const thisMonth = monthKeyOf(new Date());
    const todo = loadTodo(thisMonth).filter((x) => !x.done).length;
    const todoLabel = Number(thisMonth.split('-')[1]) + '월 할일';
    const cs = cycleState();
    const cycle = (cs && cs.nextStart) ? ddayText(cs.nextStart) : '기록 전';
    return { today: today, main: main, todo: todo, todoLabel: todoLabel, cycle: cycle };
  }

  const CARD_INFO = {
    study: { badge: '234장', lines: ['IP 수첩 · 영어 노트', '월·수·금 08:30 모닝 패키지'] },
    sns: { badge: '3건', lines: ['블로그 · 릴스 · 체험단', '바라클라바 릴스 대본 · 블로그 체험단'] },
    biz: { badge: '4년차', lines: ['애리의발견 · 오너클랜 소싱', '부클 바라클라바 상품 등록'] },
    self: { badge: '21권', lines: ['독서 · 관심도서 21권', '자기계발 목표·기록'] },
    health: { badge: '', lines: ['생리 케어 · 몸풀기 · 관리', '오늘 {{day}}요일 컨디션 체크'] },
    faith: { badge: '', lines: ['감사·기도 · 마음 기록', '오늘의 한 줄'] }
  };

  /* ── 오늘의 한 줄 · 채근담 · 세네카 · 성경을 날짜 순서대로 돌아가며 ── */
  const DAILY_WORDS = [
    { t: '한 걸음 물러서면 넓은 바다와 드넓은 하늘이 열립니다.', s: '채근담' },
    { t: '인생이 짧은 게 아니라, 우리가 인생을 짧게 씁니다.', s: '세네카' },
    { t: '사람이 마음으로 길을 계획할지라도 그 걸음을 인도하시는 이는 여호와시니라', s: '잠언 16:9' },
    { t: '물이 지나치게 맑으면 물고기가 살지 못합니다.', s: '채근담' },
    { t: '미루는 동안에 인생은 지나갑니다.', s: '세네카' },
    { t: '너의 길을 여호와께 맡기라 그를 의지하면 그가 이루시고', s: '시편 37:5' },
    { t: '지나친 것은 미치지 못함과 같습니다.', s: '채근담' },
    { t: '우리는 상상 속에서 실재보다 더 많이 고통받습니다.', s: '세네카' },
    { t: '두려워하지 말라 내가 너와 함께 함이라 놀라지 말라', s: '이사야 41:10' },
    { t: '꽃은 반쯤 피었을 때가 가장 아름답습니다.', s: '채근담' },
    { t: '어려움은 노동이 몸을 단련하듯 마음을 단련합니다.', s: '세네카' },
    { t: '이 날은 여호와께서 정하신 날이라 우리가 기뻐하고 즐거워하자', s: '시편 118:24' },
    { t: '베푼 은혜는 잊고, 받은 은혜는 오래 기억하십시오.', s: '채근담' },
    { t: '항구를 정하지 않으면 어떤 바람도 순풍이 아닙니다.', s: '세네카' },
    { t: '범사에 기한이 있고 천하 만사가 다 때가 있나니', s: '전도서 3:1' },
    { t: '담담함 속에 참맛이 있고, 평범함 속에 기이함이 있습니다.', s: '채근담' },
    { t: '우연히 현명해지는 사람은 없습니다.', s: '세네카' },
    { t: '너는 마음을 다하여 여호와를 신뢰하고 네 명철을 의지하지 말라', s: '잠언 3:5' },
    { t: '바빠도 마음 둘 자리를 남겨 두어야 합니다.', s: '채근담' },
    { t: '하루하루를 하나의 삶으로 여기십시오.', s: '세네카' },
    { t: '아무것도 염려하지 말고 다만 모든 일에 기도와 간구로 아뢰라', s: '빌립보서 4:6' },
    { t: '부귀한 곳에서도 의를 잊지 말고, 빈천한 곳에서도 뜻을 굽히지 마십시오.', s: '채근담' },
    { t: '운명은 준비된 사람을 이끌고, 준비되지 않은 사람은 끌고 갑니다.', s: '세네카' },
    { t: '우리가 선을 행하되 낙심하지 말지니 포기하지 아니하면 때가 이르매 거두리라', s: '갈라디아서 6:9' }
  ];
  function dailyWord() {
    const days = Math.floor((d2t(todayStr()) - d2t('2026-01-01')) / 86400000);
    const n = DAILY_WORDS.length;
    return DAILY_WORDS[((days % n) + n) % n];
  }

  function heroBubbleHTML() {
    const w = dailyWord();
    return '<p class="hquote">' + esc(w.t) + '</p>' +
      '<span class="hsrc">— ' + esc(w.s) + '</span>';
  }

  /* ── 오늘 할 일 — 내가 직접 넣는 항목 (날짜마다 따로, 날짜가 바뀌면 새로 시작) ── */
  function myTodayKey(d) { return 'mytoday.' + (d || todayStr()); }  function loadMyToday(d) {
    const key = myTodayKey(d);
    try {
      const raw = localStorage.getItem(NS + key);
      const v = raw ? JSON.parse(raw) : null;
      return Array.isArray(v) ? v : [];
    } catch (e) { return []; }
  }
  function saveMyToday(d, items) {
    try { localStorage.setItem(NS + myTodayKey(d), JSON.stringify(items)); } catch (e) {}
  }
  /* ── 오늘 할 일 한 줄기 ──
     내가 넣은 항목과 '오늘 날짜 일정'을 한 목록으로 합쳐서, TO-DO 탭에서 정한
     우선순위(순서) 그대로 오늘 할 일 시트 · 홈 왼쪽 메모지까지 같은 순서로 보여 준다.
     일정 자체(달력·일정 탭)는 그대로 두고 완료 상태만 같이 쓴다. */
  function todayOrderKey(d) { return 'todayorder.' + (d || todayStr()); }
  function loadTodayOrder(d) {
    const v = read(todayOrderKey(d), []);
    return Array.isArray(v) ? v : [];
  }
  function saveTodayOrder(d, keys) { write(todayOrderKey(d), keys); }
  /* [{ key:'m:내항목id' | 's:일정id', kind:'mine'|'sched', id, text, done, tone }] — 우선순위 순 */
  function todayEntries(d) {
    const date = d || todayStr();
    const mine = loadMyToday(date).map((it) => ({
      key: 'm:' + it.id, kind: 'mine', id: it.id, text: it.text, done: !!it.done, tone: it.tone || 'blue'
    }));
    const sched = loadSchedule('schedule').filter((it) => it.date === date).map((it) => ({
      key: 's:' + it.id, kind: 'sched', id: it.id, text: it.text, done: !!it.done, tone: it.tone || 'blue'
    }));
    const order = loadTodayOrder(date);
    const pos = {};
    order.forEach((k, i) => { if (pos[k] == null) pos[k] = i; });
    const all = mine.concat(sched);
    all.forEach((e, i) => { if (pos[e.key] == null) pos[e.key] = order.length + i; });
    return all.sort((a, b) => pos[a.key] - pos[b.key]);
  }
  /* ↑/↓ — 합쳐진 목록 전체의 순서를 그대로 저장한다 */
  function moveTodayEntry(key, delta) {
    const d = todayStr();
    const keys = todayEntries(d).map((e) => e.key);
    const from = keys.indexOf(key);
    const to = from + delta;
    if (from < 0 || to < 0 || to >= keys.length) return;
    keys.splice(to, 0, keys.splice(from, 1)[0]);
    saveTodayOrder(d, keys);
    refreshTodayAll();
  }
  function todayEntryToggle(key) {
    if (key.indexOf('s:') === 0) { todayScheduleToggle(key.slice(2)); return; }
    todayToggle(key.slice(2));
  }
  /* SNS 건이 오늘 할 일에 이미 담겼는지 (건 id 또는 같은 제목) */
  function todayItemFor(partId, title) {
    return loadMyToday(todayStr()).filter((it) =>
      (it.src && it.src === partId) || (!it.src && it.text === title)
    )[0] || null;
  }
  /* SNS 건 → 오늘 할 일 담기/빼기 (중복 방지) */
  function toggleTodayFromPart(partId) {
    const room = snsRoom();
    const part = room ? room.parts.filter((p) => p.id === partId)[0] : null;
    if (!part) return;
    const d = todayStr();
    const items = loadMyToday(d);
    const hit = todayItemFor(partId, part.title);
    if (hit) {
      saveMyToday(d, items.filter((it) => it.id !== hit.id));
    } else {
      saveMyToday(d, [{ id: uid(), text: part.title, done: false, src: part.id }].concat(items));
    }
    refreshTodayAll();
    const btn = $('#partSheetBody [data-snsadd]');
    if (btn && partSheetId) {
      const now = !!todayItemFor(part.id, part.title);
      btn.textContent = now ? '✓ 오늘 할 일 담김' : '＋ 오늘 할 일에 추가';
      btn.classList.toggle('is-in', now);
      btn.setAttribute('aria-pressed', String(now));
    }
    const note = $('#partSheetMsg');
    if (note) {
      note.textContent = hit ? '오늘 할 일에서 뺐어요' : '오늘 할 일에 담았어요 — 홈 왼쪽 메모지에 바로 보여요';
      note.hidden = false;
      clearTimeout(toggleTodayFromPart.tm);
      toggleTodayFromPart.tm = setTimeout(() => { note.hidden = true; }, 2400);
    }
  }

  /* ── 어제(지난 7일) 못한 일 모아 보기 — 골라서 오늘 할 일로 옮기기 ──
     오늘 할 일은 날짜마다 따로 쌓이므로, 못 끝낸 일은 다음 날 직접 불러와야 보인다.
     지난 7일 중 완료하지 않은 '오늘 할 일'·그날 일정을 모아 어제를 맨 위에 보여 주고,
     고른 것만 오늘로 옮긴다. 옮긴 원본은 carried 로 표시해 다시 목록에 올리지 않는다. */
  const CARRY_DAYS = 7;
  let carryOpen = false;      /* 불러오기 목록 펼침 */
  let carryScope = '';        /* 'sheet' | 'todo' — 어느 화면에서 펼쳤는지 */
  let carrySel = {};          /* 후보 key → true */
  let todoPickOpen = false;   /* 이번 달 TO-DO에서 담기 펼침 */

  function carryNorm(s) { return String(s == null ? '' : s).replace(/\s+/g, ' ').trim(); }
  function scrollNearest(sel) {
    const el = document.querySelector(sel);
    if (!el) return;
    try { el.scrollIntoView({ block: 'nearest' }); } catch (e) {}
  }
  function todayHasText(text) {
    const tx = carryNorm(text);
    return todayEntries(todayStr()).some((e) => carryNorm(e.text) === tx);
  }
  /* 어제부터 7일 전까지 — 같은 내용은 가장 최근 날짜 것만 */
  function carryCandidates() {
    const t = todayStr();
    const out = [];
    const seen = {};
    for (let n = 1; n <= CARRY_DAYS; n++) {
      const d = addDays(t, -n);
      const push = (kind, id, text) => {
        const tx = carryNorm(text);
        if (!tx || seen[tx]) return;
        seen[tx] = true;
        out.push({ key: kind + ':' + d + ':' + id, kind: kind, date: d, id: id, text: text, days: n });
      };
      loadMyToday(d).forEach((it) => { if (!it.done && !it.carried) push('mine', it.id, it.text); });
      loadSchedule('schedule').forEach((it) => { if (it.date === d && !it.done && !it.carried) push('sched', it.id, it.text); });
    }
    return out.filter((c) => !todayHasText(c.text));
  }
  function carryMarkSource(c) {
    const t = todayStr();
    if (c.kind === 'sched') {
      write('schedule', loadSchedule('schedule').map((it) => it.id === c.id ? Object.assign({}, it, { carried: t }) : it));
    } else {
      saveMyToday(c.date, loadMyToday(c.date).map((it) => it.id === c.id ? Object.assign({}, it, { carried: t }) : it));
    }
  }
  function carryDayLabel(d, n) {
    if (n === 1) return '어제 · ' + mdText(d);
    if (n === 2) return '그저께 · ' + mdText(d);
    return mdText(d) + ' · ' + n + '일 전';
  }
  function carryPickerHTML() {
    const cands = carryCandidates();
    if (!cands.length) return '<div class="carrypick"><p class="carrynone">지난 7일 동안 못 끝낸 일이 없어요.</p></div>';
    const on = cands.filter((c) => carrySel[c.key]).length;
    const allOn = on === cands.length;
    let body = '';
    cands.forEach((c, i) => {
      const prev = cands[i - 1];
      if (!prev || prev.date !== c.date) {
        body += '<div class="carrydate">' + esc(carryDayLabel(c.date, c.days)) +
          '<span>' + cands.filter((x) => x.date === c.date).length + '건</span></div>';
      }
      const sel = !!carrySel[c.key];
      body += '<button type="button" class="candrow' + (sel ? ' is-on' : '') + '" data-carrysel="' + esc(c.key) + '" role="checkbox" aria-checked="' + sel + '">' +
          '<span class="candck" aria-hidden="true">' + (sel ? '✓' : '') + '</span>' +
          '<span class="candtx">' + esc(c.text) + '</span>' +
          (c.kind === 'sched' ? '<span class="candtag">일정</span>' : '') +
        '</button>';
    });
    return '<div class="carrypick">' +
      '<div class="carrypickhead"><span>못한 일 <b>' + cands.length + '</b>건 · 담을 것만 골라요</span>' +
        '<button type="button" class="carryall" data-carryall aria-pressed="' + allOn + '">' + (allOn ? '전체 해제' : '전체 선택') + '</button>' +
      '</div>' +
      body +
      '<div class="carryfoot">' +
        '<button type="button" class="carryaddbtn" data-carryadd' + (on ? '' : ' disabled') + '>' + (on ? '오늘로 추가 (' + on + ')' : '오늘로 추가') + '</button>' +
        '<button type="button" class="carrycancel" data-carryclose>닫기</button>' +
      '</div>' +
    '</div>';
  }
  /* 오늘 할 일 시트·TO-DO 탭 오늘 카드 위에 붙는 한 줄 — 못한 일이 없으면 아예 보이지 않는다 */
  function carryBarHTML(scope) {
    const n = carryCandidates().length;
    const open = carryOpen && carryScope === scope;
    if (!n && !open) return '';
    return '<div class="carrywrap">' +
      '<button type="button" class="carrybtn' + (n ? '' : ' is-none') + (open ? ' is-open' : '') + '" data-carryopen="' + esc(scope) + '" aria-expanded="' + open + '">' +
        '<span class="carryic" aria-hidden="true">📥</span>' +
        '<span class="carrytx">' + (n ? '어제 못한 일 ' + n + '건 불러오기' : '어제 못한 일 다 가져왔어요') + '</span>' +
        (n ? '<span class="carryn">' + n + '</span>' : '<span class="carryck2" aria-hidden="true">✓</span>') +
      '</button>' +
      (open ? carryPickerHTML() : '') +
    '</div>';
  }
  function carryImport() {
    const pick = carryCandidates().filter((c) => carrySel[c.key]);
    if (!pick.length) { todayNoteShow('담을 일을 먼저 골라 주세요.', true); return; }
    const d = todayStr();
    const items = loadMyToday(d);
    let added = 0;
    pick.forEach((c) => {
      const tx = carryNorm(c.text);
      if (items.some((it) => carryNorm(it.text) === tx)) return;
      items.push({ id: uid(), text: c.text, done: false, from: c.date });
      carryMarkSource(c);
      added++;
    });
    saveMyToday(d, items);
    carrySel = {};
    carryOpen = false;
    carryScope = '';
    refreshTodayAll();
    if (todaySheetOpen) todayNoteFlash(added ? '못한 일 ' + added + '건을 오늘로 옮겼어요 — 왼쪽 메모지에 바로 보여요' : '이미 오늘 할 일에 다 있어요');
  }

  /* ── 이번 달 TO-DO에서 골라 오늘 할 일로 담기 ── */
  function todoLinkedToday(it) {
    return loadMyToday(todayStr()).some((x) => x.src === 'todo:' + it.id) || todayHasText(it.text);
  }
  function todoPickItems() {
    return loadTodo(todoMonth).filter((it) => !it.done && !todoLinkedToday(it));
  }
  function addTodoToToday(id) {
    const it = loadTodo(todoMonth).filter((x) => x.id === id)[0];
    if (!it) return false;
    const d = todayStr();
    const items = loadMyToday(d);
    if (items.some((x) => x.src === 'todo:' + id || carryNorm(x.text) === carryNorm(it.text))) return false;
    items.push({ id: uid(), text: it.text, done: false, src: 'todo:' + id });
    saveMyToday(d, items);
    return true;
  }
  function todoPickBarHTML() {
    const m = Number(todoMonth.split('-')[1]);
    if (!todoPickOpen) {
      const n = todoPickItems().length;
      if (!n) return '';
      return '<div class="carrywrap todopickwrap">' +
        '<button type="button" class="carrybtn is-green" data-todopickopen aria-expanded="false">' +
          '<span class="carryic" aria-hidden="true">＋</span>' +
          '<span class="carrytx">' + m + '월 할 일에서 담기</span>' +
          '<span class="carryn">' + n + '</span>' +
        '</button>' +
      '</div>';
    }
    const items = todoPickItems();
    let body = '<p class="carrynone">' + (items.length ? '＋를 누르면 오늘 할 일에 담겨요.' : '담을 게 없어요 — 다 오늘 할 일에 있거나 끝냈어요.') + '</p>';
    items.forEach((it) => {
      body += '<div class="candrow is-static">' +
        '<span class="candtx">' + esc(it.text) + '</span>' +
        '<button type="button" class="candadd" data-todotoday="' + esc(it.id) + '" aria-label="' + esc(it.text) + ' 오늘 할 일에 추가">＋ 오늘</button>' +
      '</div>';
    });
    return '<div class="carrywrap todopickwrap"><div class="carrypick is-green">' +
      '<div class="carrypickhead"><span>' + m + '월 TO-DO <b>' + items.length + '</b>건</span>' +
        '<button type="button" class="carryall" data-todopickclose>닫기</button>' +
      '</div>' + body +
    '</div></div>';
  }

  /* ── 오늘 메모지 — 내가 넣은 오늘 할 일 + 오늘 날짜 일정 ──
     일일 루틴은 홈 배너 바로 아래 '일일 루틴' 카드가 따로 보여 주므로 메모지에는 넣지 않는다 */
  function todayMemoContent() {
    const entries = todayEntries(todayStr());
    const total = entries.length;
    const open = entries.filter((it) => !it.done).length;
    /* 점선으로 나누지 않고 하나의 목록 — TO-DO 탭에서 정한 우선순위 순서 그대로 */
    const body = total
      ? entries.map((it) => '<span class="bml' + (it.done ? ' is-done' : '') + '">' + esc(it.text) + '</span>').join('')
      : '<span class="bml is-none">눌러서 오늘 할 일 추가</span>';
    return {
      html: '<span class="bmhead"><span class="bmdot" aria-hidden="true"></span><span class="bmk">오늘 할 일' +
          (total ? '<span class="bmn">' + total + '</span>' : '') + '</span></span>' +
        '<span class="bmbody">' + body + '</span>',
      label: '오늘 할 일 메모 — ' + (total ? (open ? '남은 ' + open + '건' : '모두 완료') : '없음') + ' · 눌러서 직접 추가·수정'
    };
  }

  /* 3칸 요약 — 각 칸을 누르면 그 탭·카드로 바로 간다 */
  function stripHTML() {
    const s = homeStats();
    const items = [
      { n: s.main + '건', l: '주요일정', cls: 't-blue', goto: 'schedule', part: 'schedCard', tip: '다가오는 한 달 주요일정 목록 펼쳐 보기' },
      { n: s.todo + '건', l: s.todoLabel, cls: 't-orange', goto: 'todo', part: '', tip: s.todoLabel + ' — TO-DO 탭 열기' },
      { n: s.cycle, l: '그날 예정', cls: 't-pink', goto: 'health', part: 'health-cycle', tip: '건강·미용 생리·컨디션 케어 열기' }
    ];
    return items.map((i) =>
      '<button type="button" class="sitem" data-goto="' + esc(i.goto) + '"' +
        (i.part ? ' data-part="' + esc(i.part) + '"' : '') +
        ' aria-label="' + esc(i.l + ' ' + i.n + ' — ' + i.tip) + '">' +
        '<b class="' + i.cls + '">' + esc(String(i.n)) + '</b><span>' + esc(i.l) + '</span>' +
      '</button>'
    ).join('');
  }

  /* ── 방 카드 순서 (아이폰 위젯처럼 직접 바꾸기) ── */
  const ORDER_KEY = 'roomOrder';
  /* 홈 방 그리드에 보이는 방 — 루틴은 홈 상단 '일일 루틴' 카드가 맡고 방 카드에서는 뺀다 */
  const HOME_ROOM_IDS = ['study', 'sns', 'biz', 'self', 'health', 'faith'];
  const DEFAULT_ROOM_ORDER = ['study', 'sns', 'biz', 'self', 'health', 'faith'];
  const ORDER_VER = 'roomOrderVer';
  let roomEditing = false;
  let wiggleTimer = null;

  function gridRooms() { return D.rooms.filter((r) => HOME_ROOM_IDS.indexOf(r.id) >= 0); }

  /* 저장된 순서 → 지금 보이는 방만 남기고, 새로 생긴 방은 뒤에 붙인다 */
  function loadRoomOrder() {
    const ids = gridRooms().map((r) => r.id);
    const base = DEFAULT_ROOM_ORDER.filter((id) => ids.indexOf(id) !== -1)
      .concat(ids.filter((id) => DEFAULT_ROOM_ORDER.indexOf(id) === -1));
    const saved = read(ORDER_KEY, null);
    if (!Array.isArray(saved) || !saved.length) { write(ORDER_VER, 2); return base; }
    const out = saved.filter((id, i) => ids.indexOf(id) !== -1 && saved.indexOf(id) === i);
    base.forEach((id) => { if (out.indexOf(id) === -1) out.push(id); });
    write(ORDER_VER, 2);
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

  /* 방 카드 순서는 '순서 변경' 모드에서 위·아래 버튼으로 바꾼다 (길게 눌러 끌기는 쓰지 않는다) */
  function roomCardsHTML() {
    const s = homeStats();
    const list = orderedRooms();
    const total = list.length;
    return list.map((r, i) => {
      const info = r.id === 'faith' ? faithCardInfo() : (CARD_INFO[r.id] || { badge: '', lines: [r.sub] });
      const badge = r.id === 'health' ? s.cycle : info.badge;
      const lines = info.lines.map((t, idx) =>
        '<span class="rline' + (idx ? ' dim' : '') + '">' + esc(String(t).replace(/\{\{day\}\}/g, todayName())) + '</span>'
      ).join('');
      const head = '<span class="rhead">' +
          '<span class="rchip" aria-hidden="true">' + r.emoji + '</span>' +
          '<span class="rname">' + esc(r.name) + '</span>' +
          (badge ? '<span class="rbadge">' + esc(badge) + '</span>' : '') +
        '</span>';
      if (roomEditing) {
        return (
          '<div class="rcard tone-' + r.tone + '" data-drag="' + esc(r.id) + '" data-pos="' + (i + 1) + '" role="group" aria-label="' + esc((i + 1) + '번째 · ' + r.name + ' 방 — 위아래 버튼으로 순서를 바꿀 수 있어요') + '">' +
            head +
            '<span class="rlines">' + lines + '</span>' +
            '<span class="rmove">' +
              '<button type="button" class="rarrow" data-rk="-1" data-rid="' + esc(r.id) + '" aria-label="' + esc(r.name) + ' 방 위로 이동"' + (i === 0 ? ' disabled' : '') + '><span aria-hidden="true">↑</span><span class="rmv-t">위</span></button>' +
              '<button type="button" class="rarrow" data-rk="1" data-rid="' + esc(r.id) + '" aria-label="' + esc(r.name) + ' 방 아래로 이동"' + (i === total - 1 ? ' disabled' : '') + '><span aria-hidden="true">↓</span><span class="rmv-t">아래</span></button>' +
            '</span>' +
          '</div>'
        );
      }
      return (
        '<button type="button" class="rcard tone-' + r.tone + '" data-drag="' + esc(r.id) + '" data-pos="' + (i + 1) + '" data-goto="' + esc(r.id) + '" aria-label="' + esc(r.name) + ' 방 상세 보기">' +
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
      btn.textContent = roomEditing ? '완료' : '순서 변경';
      btn.classList.toggle('is-on', roomEditing);
      btn.setAttribute('aria-pressed', String(roomEditing));
      btn.setAttribute('aria-label', roomEditing ? '방 순서 변경 완료' : '방 카드 순서 변경');
    }
    if (hint) hint.textContent = roomEditing ? '위·아래 버튼으로 이동' : gridRooms().length + '개 · 순서 변경으로 이동';
  }

  /* 히어로 배너 오른쪽 아래 — 이번 달 할 일 고정 메모지 (전체 항목) */
  function homeMemoContent() {
    const m = Number(todoMonth.split('-')[1]);
    const items = loadTodo(todoMonth);
    const open = items.filter((it) => !it.done);
    let body;
    if (!items.length) {
      body = '<span class="bml is-none">비어 있음</span>';
    } else {
      body = items.map((it) =>
        '<span class="bml' + (it.done ? ' is-done' : '') + '">' + esc(it.text) + '</span>'
      ).join('');
    }
    const label = m + '월 할 일 메모 — ' +
      (items.length ? (open.length ? '미완료 ' + open.length + '건' : '모두 완료') : '비어 있음') +
      ' · TO-DO 목록으로 이동';
    return {
      html: '<span class="bmhead"><span class="bmdot" aria-hidden="true"></span><span class="bmk">' + m + '월 할 일' +
          (items.length ? '<span class="bmn">' + items.length + '</span>' : '') + '</span></span>' +
        '<span class="bmbody">' + body + '</span>',
      label: label
    };
  }
  function renderHomeMemo() {
    const btn = $('#heroMemo');
    if (btn) {
      const c = homeMemoContent();
      btn.innerHTML = c.html;
      btn.setAttribute('aria-label', c.label);
    }
    const todayBtn = $('#heroToday');
    if (todayBtn) {
      const t = todayMemoContent();
      todayBtn.innerHTML = t.html;
      todayBtn.setAttribute('aria-label', t.label);
    }
  }

  /* ── 오늘 할 일 시트 — 배너 왼쪽 메모지를 누르면 바로 열린다 ──
     내가 넣은 오늘 할 일을 추가 · 이름 바꾸기 · 체크 · 삭제하고, 오늘 일정도 같이 본다
     (일일 루틴은 홈 '일일 루틴' 카드에서 관리하므로 여기서도 빼 둔다) */
  let todaySheetOpen = false;
  let todayEditingId = '';
  let todayFlashId = '';
  let todayDraft = '';
  let todayNoteTimer = null;
  let todayOrdering = false;   /* 순서(우선순위) 편집 중 */

  function todayNoteHide() {
    const p = $('#todayNote');
    if (p) { p.textContent = ''; p.hidden = true; }
  }
  function todayNoteShow(text, warn) {
    const p = $('#todayNote');
    if (!p) return;
    p.textContent = text;
    p.classList.toggle('is-warn', !!warn);
    p.hidden = false;
  }
  function todayNoteFlash(text, warn) {
    todayNoteShow(text, warn);
    clearTimeout(todayNoteTimer);
    todayNoteTimer = setTimeout(() => { todayNoteHide(); todayFlashId = ''; }, 2400);
  }
  function todayQuickHTML() {
    return '<div class="caldayquickwrap todayquickwrap">' +
        '<div class="add caldayquick">' +
          '<input class="todaytitle" type="text" maxlength="90" autocomplete="off" placeholder="예: 병원 예약 전화" value="' + esc(todayDraft) + '" aria-label="오늘 할 일 추가">' +
          '<button type="button" class="caldayaddbtn" data-todayadd>추가</button>' +
        '</div>' +
        '<p class="caldaynote" id="todayNote" role="status" hidden></p>' +
      '</div>';
  }
  function todayRowHTML(it, i, total) {
    const isSched = it.kind === 'sched';
    const key = it.key || ('m:' + it.id);
    if (!isSched && todayEditingId === it.id) {
      return '<div class="row today-editrow">' +
          '<input class="todayeditinput" type="text" maxlength="90" autocomplete="off" value="' + esc(it.text) + '" aria-label="오늘 할 일 이름 바꾸기">' +
          '<button type="button" class="today-save" data-todaysaveedit="' + esc(it.id) + '">저장</button>' +
          '<button type="button" class="today-cancel" data-todaycanceledit>취소</button>' +
        '</div>';
    }
    const done = !!it.done;
    const tail = todayOrdering
      ? '<span class="today-move">' +
          '<button type="button" class="sarrow" data-todaymove="-1" data-todaykey="' + esc(key) + '"' + (i === 0 ? ' disabled' : '') + ' aria-label="' + esc(it.text) + ' 우선순위 위로">↑</button>' +
          '<button type="button" class="sarrow" data-todaymove="1" data-todaykey="' + esc(key) + '"' + (i === total - 1 ? ' disabled' : '') + ' aria-label="' + esc(it.text) + ' 우선순위 아래로">↓</button>' +
        '</span>'
      : (isSched
          ? '<span class="badge tone-' + esc(it.tone) + '">일정</span>'
          : '<button type="button" class="edt" data-todayedit="' + esc(it.id) + '" aria-label="오늘 할 일 이름 바꾸기">편집</button>' +
            '<button type="button" class="del" data-todaydel="' + esc(it.id) + '" aria-label="삭제">✕</button>');
    return '<div class="row' + (done ? ' is-done' : '') + (todayFlashId === it.id ? ' is-flash' : '') + '">' +
        '<button type="button" class="ck' + (done ? ' on' : '') + '" ' +
          (isSched ? 'data-todayschedck="' + esc(it.id) + '"' : 'data-todayck="' + esc(it.id) + '"') +
          ' aria-pressed="' + done + '" aria-label="완료 표시">' + checkSVG() + '</button>' +
        (todayOrdering && i < 3 ? '<span class="today-rank r' + (i + 1) + '">' + (i + 1) + '순위</span>' : '') +
        '<div class="grow"><div class="row-top"><span class="row-title">' + esc(it.text) + '</span></div></div>' +
        tail +
      '</div>';
  }
  function todaySheetBodyHTML() {
    const list0 = todayEntries(todayStr());
    const open = list0.filter((it) => !it.done).length;
    let list = '<div class="gghead"><span class="ggdot is-blue"></span>오늘 할 일 ' +
      '<span class="ggnum">' + (list0.length ? (open ? open + ' / ' + list0.length : '모두 완료') : '없음') + '</span>' +
      (list0.length > 1 ? '<button type="button" class="ordersm' + (todayOrdering ? ' is-on' : '') + '" data-todayorder aria-pressed="' + todayOrdering + '">' + (todayOrdering ? '완료' : '순서') + '</button>' : '') +
      '</div>';
    list += list0.length
      ? list0.map((it, i) => todayRowHTML(it, i, list0.length)).join('')
      : '<div class="empty todayempty">아직 없어요 — 위에 적고 <b>추가</b>를 누르면 왼쪽 메모지에 바로 보여요.</div>';
    return todayQuickHTML() +
      '<div class="carryhost">' + carryBarHTML('sheet') + '</div>' +
      '<div class="caldaylist">' + list + '</div>' +
      todoPickBarHTML();
  }
  function openTodaySheet() {
    const el = $('#todaySheet');
    if (!el) return;
    todaySheetOpen = true;
    todayEditingId = '';
    todayOrdering = false;
    todayFlashId = '';
    todayDraft = '';
    const sub = $('#todaySheetSub');
    if (sub) sub.textContent = niceDate(todayStr()) + ' · 추가 · 이름 바꾸기 · 체크';
    const body = $('#todaySheetBody');
    if (body) { body.innerHTML = todaySheetBodyHTML(); body.scrollTop = 0; }
    el.hidden = false;
    document.body.classList.add('sheet-open');
  }
  function closeTodaySheet() {
    const el = $('#todaySheet');
    todaySheetOpen = false;
    todayEditingId = '';
    todayOrdering = false;
    todayFlashId = '';
    todayDraft = '';
    clearTimeout(todayNoteTimer);
    if (el) el.hidden = true;
    if (!document.querySelector('.gsheet:not([hidden])')) document.body.classList.remove('sheet-open');
  }
  function renderTodaySheet() {
    if (!todaySheetOpen) return;
    const body = $('#todaySheetBody');
    if (!body) return;
    const st = body.scrollTop;
    body.innerHTML = todaySheetBodyHTML();
    body.scrollTop = st;
  }
  /* 오늘 할 일이 바뀌면 홈 메모지 · 오늘 할 일 시트 · TO-DO 탭 '오늘 할 일' 카드가 같은 값을 즉시 본다 */
  function refreshTodayAll() {
    renderTodaySheet();
    renderTodoToday();
    renderHome();
    renderSnsRoom();
  }
  /* 추가 — 저장하고 왼쪽 메모지에 그 자리에서 반영 */
  function submitTodayAdd() {
    if (!todaySheetOpen) return;
    const inp = $('#todaySheetBody .todaytitle');
    const text = String((inp && inp.value) || '').trim();
    if (!text) {
      if (inp) inp.focus();
      todayNoteShow('할 일을 먼저 적어 주세요.', true);
      return;
    }
    const d = todayStr();
    const id = uid();
    saveMyToday(d, loadMyToday(d).concat([{ id: id, text: text, done: false }]));
    todayDraft = '';
    todayFlashId = id;
    refreshTodayAll();
    todayNoteFlash('‘' + text + '’ 추가했어요 — 왼쪽 메모지에 바로 보여요');
    const ni = $('#todaySheetBody .todaytitle');
    if (ni) ni.focus();
  }
  function todayToggle(id) {
    const d = todayStr();
    saveMyToday(d, loadMyToday(d).map((it) => it.id === id ? Object.assign({}, it, { done: !it.done }) : it));
    refreshTodayAll();
  }
  function todayDelete(id) {
    const d = todayStr();
    saveMyToday(d, loadMyToday(d).filter((it) => it.id !== id));
    if (todayEditingId === id) todayEditingId = '';
    refreshTodayAll();
    todayNoteFlash('삭제했어요');
  }
  /* 고친 칸을 연 화면(시트 또는 TO-DO 카드) 안에서 바로 입력칸에 초점을 준다 */
  function todayStartEdit(id, scopeEl) {
    todayEditingId = id;
    refreshTodayAll();
    const scope = (scopeEl && scopeEl.querySelector) ? scopeEl : document;
    const inp = scope.querySelector('.todayeditinput') || document.querySelector('.todayeditinput');
    if (inp) { inp.focus(); try { inp.select(); } catch (e) {} }
  }
  function todayCancelEdit() {
    todayEditingId = '';
    refreshTodayAll();
  }
  function submitTodayEdit(id, el) {
    const inp = el || document.querySelector('.todayeditinput');
    const text = String((inp && inp.value) || '').trim();
    if (!text) {
      if (inp) inp.focus();
      todayNoteShow('이름을 비워 둘 수 없어요.', true);
      return;
    }
    const d = todayStr();
    saveMyToday(d, loadMyToday(d).map((it) => it.id === id ? Object.assign({}, it, { text: text }) : it));
    todayEditingId = '';
    refreshTodayAll();
    todayNoteFlash('이름을 바꿨어요');
  }
  /* 오늘 일정 체크 — 앱 어느 화면에서든 같은 값 (오늘 할 일 목록·메모지·달력이 함께 바뀐다) */
  function todayScheduleToggle(id) {
    write('schedule', loadSchedule('schedule').map((it) => it.id === id ? Object.assign({}, it, { done: !it.done }) : it));
    refreshTodayAll();
    renderSched();
  }
  function todayRoutineToggle(id) {
    toggleRoutineDone(id, todayStr());
    renderTodaySheet();
    renderRoutine();
    renderSched();
  }

  function renderHome() {
    const hb = $('#heroBubble');
    if (hb) hb.innerHTML = heroBubbleHTML();
    const rth = $('#rtHomeCard');
    if (rth) rth.innerHTML = homeRoutineHTML();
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
    return items.map((it) => {
      const inToday = !it.done && todoLinkedToday(it);
      return '<div class="row">' +
        '<button type="button" class="ck' + (it.done ? ' on' : '') + '" data-todock="' + esc(it.id) + '" aria-pressed="' + (!!it.done) + '" aria-label="완료 표시">' + checkSVG() + '</button>' +
        '<span class="row-text' + (it.done ? ' done' : '') + '">' + esc(it.text) + '</span>' +
        (it.done ? '' : (inToday
          ? '<span class="todotoday is-in" aria-label="오늘 할 일에 담김">오늘 담김</span>'
          : '<button type="button" class="todotoday" data-todotoday="' + esc(it.id) + '" aria-label="' + esc(it.text) + ' 오늘 할 일에 추가">＋ 오늘</button>')) +
        '<button type="button" class="del" data-tododel="' + esc(it.id) + '" aria-label="삭제">✕</button>' +
      '</div>';
    }).join('');
  }
  /* ── TO-DO 탭 상단 '오늘 할 일' — 홈 메모지 · 오늘 할 일 시트와 같은 목록을 그대로 쓴다 ── */
  function todoTodayHTML() {
    const items = todayEntries(todayStr());
    const rows = items.length
      ? items.map((it, i) => todayRowHTML(it, i, items.length)).join('')
      : '<div class="empty todayempty">아직 없어요 — 위에 적고 <b>추가</b>를 누르면 홈 왼쪽 메모지에도 바로 보여요.</div>';
    return '<form class="add" data-addtodaynow>' +
        '<input name="text" type="text" maxlength="90" autocomplete="off" placeholder="오늘 할 일 추가 (예: 병원 예약 전화)" aria-label="오늘 할 일 추가">' +
        '<button type="submit">추가</button>' +
      '</form>' +
      '<div class="todotodaycarry">' + carryBarHTML('todo') + '</div>' +
      '<div class="list">' + rows + '</div>';
  }
  function renderTodoToday() {
    const host = $('#todoTodayBody');
    if (!host) return;
    host.innerHTML = todoTodayHTML();
    const items = todayEntries(todayStr());
    const open = items.filter((it) => !it.done).length;
    const sub = $('#todoTodaySub');
    if (sub) {
      sub.textContent = niceDate(todayStr()) + ' · ' +
        (items.length ? (open ? '남은 ' + open + ' / ' + items.length : '모두 완료') : '아직 없음');
    }
    const ob = $('#todoTodayOrderBtn');
    if (ob) {
      ob.hidden = items.length < 2;
      ob.textContent = todayOrdering ? '완료' : '순서';
      ob.setAttribute('aria-pressed', String(todayOrdering));
      ob.setAttribute('aria-label', todayOrdering ? '오늘 할 일 순서 편집 완료' : '오늘 할 일 순서 편집');
    }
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
    renderTodoToday();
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
        '<span>일정 달력과 날짜 상세에 그날·배란일 표시</span></label>';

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

  /* 일정 달력 칽과 날짜 상세에만 보이는 그날(핑크)·배란일(노랑) 예정 — 다가오는 일정 목록에는 넣지 않는다 */
  function cycleAutoItems(s) {
    /* 지난 배란일은 건너뛰고 다가오는 배란일을 보여준다 */
    let ovu = s.ovulation;
    if (diffDays(todayStr(), ovu) < 0) ovu = addDays(ovu, s.len);
    return [
      { label: '그날 예정', date: s.nextStart, tone: 'pink', icon: '🌸' },
      { label: '배란일', date: ovu, tone: 'yellow', icon: '' }
    ];
  }

  /* 자동 행 한 줄 — 그날은 핑크, 배란일은 노랑 */
  function cycleRowHTML(it, date, metaText) {
    const tone = it.tone === 'yellow' ? 'yellow' : 'pink';
    const icon = it.icon
      ? '<span class="autoicon" aria-hidden="true">' + it.icon + '</span>'
      : '<span class="autoicon" aria-hidden="true"><i class="cycdot ' + tone + '"></i></span>';
    return '<div class="row sched-auto">' +
      icon +
      '<div class="grow">' +
        '<div class="row-top"><span class="row-title' + (tone === 'yellow' ? ' row-ovu' : '') + '">' + esc(it.label || it.full) + '</span>' +
          '<span class="badge tone-' + tone + '">' + esc(ddayText(date)) + '</span></div>' +
        '<div class="row-meta">' + esc(niceDate(date)) + ' ' + esc(metaText) + '</div>' +
      '</div>' +
    '</div>';
  }

  /* 일정 색깔 — 루틴과 같은 8색 팔레트. 달력 칩 배경·글자, 목록 앞 점에 쓴다 */
  const SCHED_TONE = {
    '#F6C641': { bg: '#FDF4D6', ink: '#8A6A12', name: '노랑' },
    '#4F7CF7': { bg: '#EAF1FE', ink: '#2F6FD0', name: '파랑' },
    '#22A861': { bg: '#E6F6EC', ink: '#1E7E4C', name: '초록' },
    '#9B6BFF': { bg: '#F1ECFE', ink: '#6B4BC9', name: '보라' },
    '#F06292': { bg: '#FDECF2', ink: '#BF4E78', name: '핑크' },
    '#FF8A4C': { bg: '#FFF0E6', ink: '#C25E22', name: '주황' },
    '#2BB3C0': { bg: '#E4F6F7', ink: '#1B7C86', name: '청록' },
    '#B0895B': { bg: '#F6EEE3', ink: '#7C5A31', name: '갈색' }
  };
  function schedTone(it) { return (it && it.color && SCHED_TONE[it.color]) ? SCHED_TONE[it.color] : null; }
  function schedChipStyle(it) {
    const t = it.done ? null : schedTone(it);
    return t ? ' style="background:' + t.bg + ';color:' + t.ink + '"' : '';
  }

  function schedRow(it, kind) {
    const storeKey = kind === 'routine' ? 'routine' : 'schedule';
    const isRt = kind === 'routine';
    const done = isRt ? routineDone(it.id) : !!it.done;
    const d = dayDiff(it.date);
    /* 한 줄 행 — 날짜·시간은 배지 하나에, 긴 제목·설명은 말줄임(전체는 title 로) */
    const time = isRt ? '' : schedWhenOf(it);
    /* 배지는 짧게 — D-day와 '14:00' 같은 시간만, 긴 메모는 title(툴팁)로 */
    const shortTime = /^\d{1,2}:\d{2}$/.test(time) ? time : '';
    const badgeTxt = isRt
      ? (it.when || '매번')
      : (it.date ? (ddLabel(it.date) + (shortTime ? ' ' + shortTime : '')) : (shortTime || ''));
    const tone = isRt ? 'blue' : (it.tone || 'purple');
    const badge = badgeTxt
      ? '<span class="badge tone-' + tone + (d !== null && d < 0 ? ' faded' : '') + '">' + esc(badgeTxt) + '</span>' : '';
    const tip = [it.text, isRt ? '' : (it.when || niceDate(it.date)), it.note].filter(Boolean).join(' · ');
    const ckAttrs = isRt
      ? ' data-rtck="' + esc(it.id) + '" data-rtdate="' + todayStr() + '"'
      : ' data-ck data-key="' + storeKey + '" data-id="' + esc(it.id) + '"';
    const dot = (!isRt && it.color && SCHED_TONE[it.color])
      ? '<span class="schedcdot" style="--c:' + esc(it.color) + '" aria-hidden="true"></span>'
      : '';
    const editBtn = isRt ? ''
      : '<button type="button" class="edt" data-schededit="' + esc(it.id) + '" aria-label="일정 편집">편집</button>';
    return (
      '<div class="row is-1line' + (done ? ' is-done' : '') + '" title="' + esc(tip) + '">' +
        '<button type="button" class="ck' + (done ? ' on' : '') + '"' + ckAttrs + ' aria-pressed="' + (!!done) + '" aria-label="완료 표시">' + checkSVG() + '</button>' +
        '<div class="grow">' +
          '<div class="row-top">' + dot + '<span class="row-title">' + esc(it.text) + '</span>' + badge + '</div>' +
        '</div>' +
        editBtn +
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
    /* 다가오는 일정 목록에는 직접 등록한 일정만 — 그날·배란일 자동 행은 달력과 날짜 상세에만, 반복 루틴은 홈 '일일 루틴' 카드가 맡는다 */
    return (
      '<div class="group">' +
        '<div class="group-head"><span>다가오는 일정</span><span class="gnum">' + evs.length + '</span></div>' +
        (evs.length ? evs.map((it) => schedRow(it, 'schedule')).join('') : '<div class="empty">아직 적어둔 일정이 없어요.</div>') +
      '</div>' +
      '<form class="add schedadd" data-addsched>' +
        '<input name="text" placeholder="새 일정" maxlength="120" autocomplete="off" aria-label="일정 내용">' +
        '<div class="srow">' +
          '<input name="date" type="date" value="' + esc(schedCalSel || '') + '" aria-label="날짜">' +
          '<button type="submit">추가</button>' +
        '</div>' +
      '</form>'
    );
  }

  let schedAllOpen = true;
  function renderSched() {
    renderHome();
    /* 오늘 날짜 일정이 바뀌면 TO-DO 탭 '오늘 할 일' 목록도 같은 값을 본다 */
    renderTodoToday();
    const host = $('#schedBody');
    if (host) host.innerHTML = schedHTML();
    const card = $('#schedCard');
    if (card) card.classList.toggle('is-collapsed', !schedAllOpen);
    const btn = $('#schedAllBtn');
    if (btn) {
      btn.textContent = schedAllOpen ? '접기' : '전체 보기';
      btn.setAttribute('aria-expanded', String(schedAllOpen));
    }
    renderSchedCal();
    renderCalDaySheet();
  }

  /* ── 일정 탭 — 월간 달력 ── */
  let schedCalMonth = monthKeyOf(new Date());
  let schedCalSel = todayStr();

  /* 그날 기록 · 그날 예정 · 배란일 — 날짜 칸에는 🌸 / 배란일만 올린다 */
  function cycleCalMap() {
    const out = {};
    const put = (date, key, label, tone, icon, auto) => {
      if (!date) return;
      (out[date] = out[date] || []).push({
        id: 'cyc-' + date + '-' + key, kind: 'cycle',
        text: icon || label, full: label, tone: tone, icon: icon, done: false, auto: !!auto
      });
    };
    const s = cycleState();
    if (s.empty) return out;
    (s.c.periods || []).forEach((p) => {
      if (!p || !p.start) return;
      const end = (p.end && diffDays(p.start, p.end) >= 0) ? p.end : p.start;
      let d = p.start;
      let guard = 0;
      while (guard++ < 15 && diffDays(d, end) >= 0) { put(d, 'geunal-' + guard, '그날', 'pink', '🌸', false); d = addDays(d, 1); }
    });
    if (s.futureOnly || s.c.showInSchedule === false) return out;
    let start = s.nextStart;
    for (let i = 0; i < 12; i++) {
      put(start, 'next-' + i, '그날 예정', 'pink', '🌸', true);
      put(addDays(start, -14), 'ovu-' + i, '배란일', 'yellow', '', true);
      start = addDays(start, s.len);
    }
    return out;
  }

  /* 날짜별 일정 — 날짜가 있는 일정 + 그날·배란일 예정 */
  function schedCalEvents() {
    const map = {};
    const add = (date, item) => {
      if (!date) return;
      (map[date] = map[date] || []).push(item);
    };
    loadSchedule('schedule').forEach((it) => {
      if (!it.date) return;
      add(it.date, {
        id: it.id, kind: 'event',
        text: it.short || it.text, full: it.text,
        tone: it.tone || 'blue', color: it.color || '', done: !!it.done
      });
    });
    const cm = cycleCalMap();
    Object.keys(cm).forEach((d) => cm[d].forEach((it) => add(d, it)));
    Object.keys(map).forEach((d) => {
      map[d].sort((a, b) => ((a.done ? 1 : 0) - (b.done ? 1 : 0)) || ((a.kind === 'cycle' ? 1 : 0) - (b.kind === 'cycle' ? 1 : 0)));
    });
    return map;
  }

  function schedCalGrid(map) {
    const p = schedCalMonth.split('-').map(Number);
    const y = p[0], m = p[1];
    const firstDow = new Date(y, m - 1, 1).getDay();
    const daysIn = new Date(y, m, 0).getDate();
    const today = todayStr();
    const WD = ['일', '월', '화', '수', '목', '금', '토'];
    /* 그날 완료한 일일 루틴 — 칸 아래쪽에 루틴 색 동그라미로 */
    const doneBy = routineDoneByDate();
    const rtById = {};
    loadSchedule('routine').forEach((rt) => { rtById[rt.id] = rt; });
    let cells = '';
    for (let i = 0; i < firstDow; i++) cells += '<span class="cald is-blank" aria-hidden="true"></span>';
    for (let day = 1; day <= daysIn; day++) {
      const ds = schedCalMonth + '-' + String(day).padStart(2, '0');
      const items = map[ds] || [];
      const rts = (doneBy[ds] || []).map((id) => rtById[id]).filter(Boolean);
      /* 루틴 점이 있으면 일정 칩은 한 개만 — 390px 칸 높이를 넘지 않게 */
      const shown = items.slice(0, rts.length ? 1 : 2);
      const more = items.length - shown.length;
      const cls = 'cald' + (ds === today ? ' is-today' : '') + (ds === schedCalSel ? ' is-sel' : '') + (items.length ? ' has' : '') + (rts.length ? ' has-rt' : '');
      const lbtxt = items.map((it) => it.full + (it.done ? ' (완료)' : '')).join(', ');
      const rttxt = rts.length ? '루틴 완료 ' + rts.map((rt) => rt.text).join(', ') : '';
      const aria = m + '월 ' + day + '일 ' + WD[new Date(y, m - 1, day).getDay()] + '요일 — ' + ([lbtxt, rttxt].filter(Boolean).join(' · ') || '일정 없음');
      const rtDots = rts.length
        ? '<span class="calrts" aria-hidden="true">' +
            rts.slice(0, 4).map((rt) => '<i class="calrtdot" style="--c:' + esc(rtColor(rt)) + '"></i>').join('') +
            (rts.length > 4 ? '<i class="calrtmore">+' + (rts.length - 4) + '</i>' : '') +
          '</span>'
        : '';
      cells += '<button type="button" class="' + cls + '" data-caldate="' + ds + '" aria-pressed="' + (ds === schedCalSel) + '" aria-label="' + esc(aria) + '">' +
        '<b>' + day + '</b>' +
        shown.map((it) => '<span class="calb tone-' + esc(it.tone) + (it.done ? ' is-done' : '') + (it.kind === 'cycle' && it.icon ? ' is-emoji' : '') + '"' + schedChipStyle(it) + '>' + esc(it.text) + '</span>').join('') +
        (more > 0 ? '<span class="calmore">+' + more + '</span>' : '') +
        rtDots +
      '</button>';
    }
    const head = WD.map((d, i) => '<span class="calw' + (i === 0 ? ' sun' : i === 6 ? ' sat' : '') + '">' + d + '</span>').join('');
    return '<div class="calgrid">' + head + cells + '</div>';
  }

  /* ── 달력 날짜 시트 — 날짜 칸을 누르면 스크롤 없이 바로 열린다 (추가·확인·편집) ── */
  let calDayOpen = false;
  let calDayDate = '';
  let calDayDraft = { text: '', when: '', color: '' };
  let calDayFlashId = '';
  let calDayBackTo = '';   /* 시트 안 '편집' 으로 일정 시트를 열었을 때 돌아올 날짜 */

  function calDaySheetEl() { return $('#calDaySheet'); }
  function calDayNoteHide() {
    const p = $('#calDayNote');
    if (p) { p.textContent = ''; p.hidden = true; }
  }
  function calDayNoteShow(text, warn) {
    const p = $('#calDayNote');
    if (!p) return;
    p.textContent = text;
    p.classList.toggle('is-warn', !!warn);
    p.hidden = false;
  }
  /* 바로 추가 — 제목 · 시간(선택) · 8색 팔레트 + 기본 · 추가 */
  function calDayQuickHTML() {
    const colBtns = RT_COLORS.map((c, i) =>
      '<button type="button" class="rtcol' + (c === calDayDraft.color ? ' is-on' : '') + '" data-caldaycol="' + c + '" style="--c:' + c + '" aria-pressed="' + (c === calDayDraft.color) + '" aria-label="' + esc(RT_COLOR_NAMES[i]) + '"></button>'
    ).join('');
    return '<div class="caldayquickwrap">' +
        '<div class="add caldayquick">' +
          '<input class="caldaytitle" type="text" maxlength="90" autocomplete="off" placeholder="예: 치과 예약" value="' + esc(calDayDraft.text) + '" aria-label="일정 제목">' +
          '<button type="button" class="caldayaddbtn" data-caldayadd>추가</button>' +
          '<input class="caldaywhen" type="text" maxlength="40" autocomplete="off" placeholder="시간 (선택) · 14:00" value="' + esc(calDayDraft.when) + '" aria-label="일정 시간 또는 라벨">' +
        '</div>' +
        '<div class="rtcolrow is-sheet caldaycolrow" role="group" aria-label="일정 색깔">' + colBtns +
          '<button type="button" class="schedcolnone' + (calDayDraft.color ? '' : ' is-on') + '" data-caldaycol="" aria-pressed="' + (!calDayDraft.color) + '">기본</button>' +
        '</div>' +
        '<p class="caldaynote" id="calDayNote" role="status" hidden></p>' +
      '</div>';
  }
  function calDayEventRowHTML(it) {
    const done = !!it.done;
    const when = schedWhenOf(it);
    const dot = (it.color && SCHED_TONE[it.color])
      ? '<span class="schedcdot" style="--c:' + esc(it.color) + '" aria-hidden="true"></span>' : '';
    return '<div class="row' + (done ? ' is-done' : '') + (calDayFlashId === it.id ? ' is-flash' : '') + '">' +
        '<button type="button" class="ck' + (done ? ' on' : '') + '" data-ck data-key="schedule" data-id="' + esc(it.id) + '" aria-pressed="' + done + '" aria-label="완료 표시">' + checkSVG() + '</button>' +
        '<div class="grow">' +
          '<div class="row-top">' + dot + '<span class="row-title">' + esc(it.text) + '</span>' +
            (when ? '<span class="badge tone-' + esc(it.tone || 'blue') + '">' + esc(when) + '</span>' : '') +
          '</div>' +
          (it.note ? '<div class="row-note">' + esc(it.note) + '</div>' : '') +
        '</div>' +
        '<button type="button" class="edt" data-schededit="' + esc(it.id) + '" aria-label="일정 편집">편집</button>' +
        '<button type="button" class="del" data-del data-key="schedule" data-id="' + esc(it.id) + '" aria-label="삭제">✕</button>' +
      '</div>';
  }
  function calDayRoutineRowHTML(rt, d, extra) {
    const done = routineDone(rt.id, d);
    const badge = extra ? '완료' : (rt.when || '매일');
    const tone = extra ? 'green' : (rt.tone || 'blue');
    return '<div class="row' + (done ? ' is-done' : '') + '">' +
        '<button type="button" class="ck' + (done ? ' on' : '') + '" data-rtck="' + esc(rt.id) + '" data-rtdate="' + esc(d) + '" aria-pressed="' + done + '" aria-label="루틴 완료 표시">' + checkSVG() + '</button>' +
        '<div class="grow">' +
          '<div class="row-top">' + rtDotHTML(rtColor(rt), 'calrt') +
            '<span class="row-title">' + esc(rt.text) + '</span>' +
            '<span class="badge tone-' + esc(tone) + '">' + esc(badge) + '</span></div>' +
        '</div>' +
      '</div>';
  }
  function calDayBodyHTML(d) {
    const evs = loadSchedule('schedule').filter((it) => it.date === d);
    const rts = routineTodayList(d);
    const cyc = (schedCalEvents()[d] || []).filter((it) => it.kind === 'cycle');
    /* 그날 완료한 루틴 — 그 요일 루틴 밖에서 마친 것도 따로 묶어 보여 준다 */
    const doneIds = routineDoneByDate()[d] || [];
    const dayIds = rts.map((rt) => rt.id);
    const doneExtra = doneIds.filter((id) => dayIds.indexOf(id) < 0)
      .map((id) => loadSchedule('routine').filter((rt) => rt.id === id)[0]).filter(Boolean);
    const doneCnt = rts.filter((rt) => routineDone(rt.id, d)).length;
    let list = '';
    const evRows = evs.map((it, i) => ({ it: it, i: i }))
      .sort((a, b) => ((a.it.done ? 1 : 0) - (b.it.done ? 1 : 0)) || (a.i - b.i))
      .map((x) => calDayEventRowHTML(x.it)).join('');
    if (evRows) list += '<div class="gghead"><span class="ggdot"></span>일정 <span class="ggnum">' + evs.length + '</span></div>' + evRows;
    if (cyc.length) list += '<div class="gghead"><span class="ggdot is-pink"></span>그날 표시</div>' +
      cyc.map((it) => cycleRowHTML(it, d, it.auto ? '예상 · 자동' : '기록')).join('');
    if (rts.length) list += '<div class="gghead"><span class="ggdot is-blue"></span>' + DAY_LABEL[new Date(d2t(d)).getDay()] + '요일 루틴 <span class="ggnum">' + doneCnt + '/' + rts.length + '</span></div>' +
      rts.map((rt) => calDayRoutineRowHTML(rt, d)).join('');
    if (doneExtra.length) list += '<div class="gghead"><span class="ggdot is-green"></span>완료한 루틴 <span class="ggnum">' + doneExtra.length + '</span></div>' +
      doneExtra.map((rt) => calDayRoutineRowHTML(rt, d, true)).join('');
    if (!list) list = '<div class="empty big">이 날은 비어 있어요.<br>위에 일정을 적고 <b>추가</b>를 누르면 바로 달력에 표시돼요.</div>';
    return calDayQuickHTML() + '<div class="caldaylist">' + list + '</div>';
  }
  function openCalDaySheet(d) {
    const el = calDaySheetEl();
    if (!el || !d) return;
    calDayOpen = true;
    calDayDate = d;
    calDayDraft = { text: '', when: '', color: '' };
    calDayFlashId = '';
    const h = $('#calDaySheetTitle');
    if (h) h.textContent = niceDate(d);
    const sub = $('#calDaySheetSub');
    if (sub) sub.textContent = ddayText(d) + ' · 위에서 바로 추가, 아래에서 그날 일정·루틴';
    const body = $('#calDaySheetBody');
    if (body) { body.innerHTML = calDayBodyHTML(d); body.scrollTop = 0; }
    el.hidden = false;
    document.body.classList.add('sheet-open');
  }
  function closeCalDaySheet() {
    const el = calDaySheetEl();
    calDayOpen = false;
    calDayDate = '';
    calDayDraft = { text: '', when: '', color: '' };
    calDayFlashId = '';
    if (el) el.hidden = true;
    if (!document.querySelector('.gsheet:not([hidden])')) document.body.classList.remove('sheet-open');
  }
  function renderCalDaySheet() {
    if (!calDayOpen) return;
    const body = $('#calDaySheetBody');
    if (!body) return;
    const st = body.scrollTop;
    body.innerHTML = calDayBodyHTML(calDayDate);
    body.scrollTop = st;
  }
  /* 시트에서 '추가' — 바로 저장하고 달력 칸·시트 목록에 그 자리에서 반영 */
  function submitCalDayAdd() {
    if (!calDayOpen) return;
    const d = calDayDate;
    const t = $('#calDaySheetBody .caldaytitle');
    const w = $('#calDaySheetBody .caldaywhen');
    const text = String((t && t.value) || '').trim();
    if (!text) {
      if (t) t.focus();
      calDayNoteShow('일정 제목을 먼저 적어 주세요.', true);
      return;
    }
    const when = String((w && w.value) || '').trim();
    const id = uid();
    const arr = loadSchedule('schedule');
    arr.push({
      id: id, text: text, short: text.length > 18 ? text.slice(0, 17) + '…' : text,
      date: d, when: schedWhenLabel(d, when), note: '', tone: 'blue',
      color: calDayDraft.color || '', done: false
    });
    write('schedule', arr);
    const label = text + (when ? ' · ' + when : '');
    calDayDraft = { text: '', when: '', color: '' };
    calDayFlashId = id;
    renderSched();
    calDayNoteShow('‘' + label + '’ 추가했어요 — 달력에도 표시돼요');
    const ni = $('#calDaySheetBody .caldaytitle');
    if (ni) ni.focus();
    setTimeout(() => {
      $$('#calDaySheetBody .row.is-flash').forEach((r) => r.classList.remove('is-flash'));
      if (calDayFlashId === id) calDayFlashId = '';
      calDayNoteHide();
    }, 2600);
  }

  function schedCalHTML() {
    const map = schedCalEvents();
    const p = schedCalMonth.split('-').map(Number);
    return '<div class="calnav">' +
        '<button type="button" class="calstep" data-calstep="-1" aria-label="이전 달">‹</button>' +
        '<b class="calmonth">' + p[0] + '년 ' + p[1] + '월</b>' +
        '<button type="button" class="calstep" data-calstep="1" aria-label="다음 달">›</button>' +
      '</div>' +
      schedCalGrid(map) +
      '<div class="calhint">날짜를 누르면 그날 일정 팝업이 열려요 · 좌우로 밀면 달 이동</div>';
  }

  function renderSchedCal() {
    const host = $('#schedCalBody');
    if (host) host.innerHTML = schedCalHTML();
    fitCalLabels();
  }

  /* 날짜 칸 글자는 두 줄까지만 — 넘치면 잘라서 … 로 */
  function fitCalLabels() {
    $$('#schedCalBody .calb').forEach((el) => {
      if (el.scrollHeight <= el.clientHeight + 1) return;
      let t = el.textContent;
      while (t.length > 1 && el.scrollHeight > el.clientHeight + 1) {
        t = t.slice(0, -1);
        el.textContent = t.replace(/\s+$/, '') + '…';
      }
    });
  }

  function calStepMonth(n) {
    schedCalMonth = shiftMonth(schedCalMonth, n);
    schedCalSel = todayStr().slice(0, 7) === schedCalMonth ? todayStr() : schedCalMonth + '-01';
    renderSchedCal();
  }

  /* 달력 손가락 스와이프 — 왼쪽으로 밀면 다음 달, 오른쪽으로 밀면 이전 달 */
  const CAL_SWIPE_MIN = 45;
  let calSwipe = null;
  let calSwipeBlockAt = 0;
  function calSwipeDown(e) {
    if (e.pointerType === 'mouse' && e.button !== 0) return;
    if (!e.target || !e.target.closest) return;
    if (!e.target.closest('#schedCalBody .calgrid')) return;
    calSwipe = { id: e.pointerId, x: e.clientX, y: e.clientY, dx: 0, dy: 0, horiz: false };
  }
  function calSwipeMove(e) {
    if (!calSwipe || e.pointerId !== calSwipe.id) return;
    calSwipe.dx = e.clientX - calSwipe.x;
    calSwipe.dy = e.clientY - calSwipe.y;
    if (!calSwipe.horiz && Math.abs(calSwipe.dx) > 10 && Math.abs(calSwipe.dx) > Math.abs(calSwipe.dy) * 1.2) {
      calSwipe.horiz = true;
    }
    if (calSwipe.horiz && e.cancelable) e.preventDefault();
  }
  function calSwipeUp(e) {
    if (!calSwipe || e.pointerId !== calSwipe.id) return;
    const s = calSwipe;
    calSwipe = null;
    if (!s.horiz || Math.abs(s.dx) < CAL_SWIPE_MIN) return;
    calSwipeBlockAt = Date.now();
    calStepMonth(s.dx < 0 ? 1 : -1);
  }

  /* ── 일정 편집 시트 — 제목 · 날짜 · 시간 · 색깔 · 완료 ── */
  let schedDraft = null;

  /* 저장된 when 문구에서 날짜 앞부분을 빼고 시간·라벨만 남긴다 */
  function schedWhenOf(it) {
    const w = String((it && it.when) || '').trim();
    if (!w || w === '날짜 미정') return '';
    const nd = it.date ? niceDate(it.date) : '';
    if (nd && w.indexOf(nd) === 0) return w.slice(nd.length).trim();
    return w;
  }
  function schedHeadText(d) {
    return (d.date ? niceDate(d.date) : '날짜 미정') + (d.when ? ' · ' + d.when : '');
  }
  function schedSheetHTML(d) {
    const isEdit = !!d.id;
    const colBtns = RT_COLORS.map((c) =>
      '<button type="button" class="rtcol' + (c === d.color ? ' is-on' : '') + '" data-schedcol="' + c + '" style="--c:' + c + '" aria-pressed="' + (c === d.color) + '" aria-label="' + esc(SCHED_TONE[c].name) + '"></button>'
    ).join('');
    return '<div class="autoedithead sched-edithead">' +
        rtDotHTML(d.color || '#C9C1AE', 'rtdot is-prev') +
        '<div class="autoeditname"><b>' + esc(d.text || (isEdit ? '일정 편집' : '새 일정')) + '</b>' +
          '<span>' + esc(schedHeadText(d)) + '</span></div>' +
      '</div>' +
      '<div class="autofield"><span class="autolabel">제목</span>' +
        '<input class="schedtitleinput" type="text" maxlength="90" autocomplete="off" value="' + esc(d.text) + '" placeholder="예: 치과 예약" aria-label="일정 제목">' +
      '</div>' +
      '<div class="autofield"><span class="autolabel">날짜 · 시간</span>' +
        '<div class="scheddaterow">' +
          '<input class="scheddateinput" type="date" value="' + esc(d.date) + '" aria-label="일정 날짜">' +
          '<input class="schedwheninput" type="text" maxlength="40" autocomplete="off" value="' + esc(d.when) + '" placeholder="14:00 · 오후 2시 (선택)" aria-label="일정 시간 또는 라벨">' +
        '</div>' +
      '</div>' +
      '<div class="autofield"><span class="autolabel">색깔</span>' +
        '<div class="rtcolrow is-sheet schedcolrow" role="group" aria-label="일정 색깔">' + colBtns +
          '<button type="button" class="schedcolnone' + (d.color ? '' : ' is-on') + '" data-schedcol="" aria-pressed="' + (!d.color) + '">기본</button>' +
        '</div>' +
      '</div>' +
      '<div class="autofield"><span class="autolabel">완료</span>' +
        '<div class="autochips"><button type="button" class="autochip is-preset' + (d.done ? ' is-on' : '') + '" data-scheddone aria-pressed="' + (!!d.done) + '">' + (d.done ? '완료했어요' : '아직 안 했어요 — 눌러서 완료') + '</button></div>' +
      '</div>' +
      '<p class="autoerr" id="schedSheetErr" role="alert" hidden></p>' +
      '<div class="autosheetfoot schedsheetfoot">' +
        '<button type="button" class="autosave" data-schedsave>저장</button>' +
        '<button type="button" class="autocancel" data-schedsheetclose>취소</button>' +
        (isEdit ? '<button type="button" class="scheddel" data-scheddel>삭제</button>' : '') +
      '</div>';
  }
  function schedSheetEl() { return $('#schedSheet'); }
  function schedSheetErr(msg) {
    const p = $('#schedSheetErr');
    if (!p) return;
    p.textContent = msg || '';
    p.hidden = !msg;
  }
  function updateSchedHead() {
    if (!schedDraft) return;
    const b = document.querySelector('#schedSheetBody .autoeditname b');
    if (b) b.textContent = schedDraft.text || (schedDraft.id ? '일정 편집' : '새 일정');
    const span = document.querySelector('#schedSheetBody .autoeditname span');
    if (span) span.textContent = schedHeadText(schedDraft);
    const dot = document.querySelector('#schedSheetBody .rtdot.is-prev');
    if (dot) dot.style.setProperty('--c', schedDraft.color || '#C9C1AE');
  }
  function redrawSchedSheet() {
    if (!schedDraft) return;
    const body = $('#schedSheetBody');
    if (!body) return;
    const st = body.scrollTop;
    body.innerHTML = schedSheetHTML(schedDraft);
    body.scrollTop = st;
  }
  function openSchedSheet(id, date) {
    const el = schedSheetEl();
    if (!el) return;
    if (id) {
      const it = loadSchedule('schedule').filter((x) => x.id === id)[0];
      if (!it) return;
      schedDraft = {
        id: it.id, text: it.text || '', date: it.date || '',
        when: schedWhenOf(it), color: it.color || '', done: !!it.done
      };
    } else {
      schedDraft = { id: '', text: '', date: date || schedCalSel || todayStr(), when: '', color: '', done: false };
    }
    const title = $('#schedSheetTitle');
    if (title) title.textContent = schedDraft.id ? '일정 편집' : '일정 추가';
    const sub = $('#schedSheetSub');
    if (sub) sub.textContent = '제목 · 날짜 · 시간 · 색깔을 바꿔 저장해요';
    const body = $('#schedSheetBody');
    if (body) { body.innerHTML = schedSheetHTML(schedDraft); body.scrollTop = 0; }
    el.hidden = false;
    document.body.classList.add('sheet-open');
    const inp = document.querySelector('#schedSheetBody .schedtitleinput');
    if (inp) { inp.focus(); inp.setSelectionRange(inp.value.length, inp.value.length); }
  }
  function closeSchedSheet() {
    const s = schedSheetEl();
    if (s) s.hidden = true;
    document.body.classList.remove('sheet-open');
    schedDraft = null;
    /* 달력 날짜 시트에서 '편집' 으로 열었다면 그 날짜 시트로 돌아온다 */
    const back = calDayBackTo;
    calDayBackTo = '';
    if (back) openCalDaySheet(back);
  }
  /* 시간처럼 보이는 값이면 날짜 라벨을 앞에 붙인다 (14:00 · 오후 2시) */
  function schedWhenLabel(date, when) {
    const t = String(when || '').trim();
    if (!t) return date ? niceDate(date) : '날짜 미정';
    if (!date) return t;
    if (/^\d{1,2}(:\d{2})?$/.test(t) || /^(오전|오후)\s?\d{1,2}시?(\s?\d{1,2}분)?$/.test(t)) return niceDate(date) + ' ' + t;
    return t;
  }
  function schedFlash(id) {
    const row = document.querySelector('[data-schededit="' + id + '"]');
    const host = row && row.closest('.row');
    if (!host) return;
    host.classList.add('is-flash');
    setTimeout(() => host.classList.remove('is-flash'), 1000);
  }
  function saveSchedDraft() {
    if (!schedDraft) return;
    const title = String(schedDraft.text || '').trim();
    if (!title) { schedSheetErr('일정 제목을 넣어 주세요.'); return; }
    const date = schedDraft.date || '';
    const when = schedWhenLabel(date, schedDraft.when);
    const short = title.length > 18 ? title.slice(0, 17) + '…' : title;
    const id = schedDraft.id;
    const arr = loadSchedule('schedule');
    if (id) {
      /* id·순서·완료 기록은 그대로 두고 제목·날짜·시간·색깔만 바꾼다 */
      const out = arr.map((it) => it.id !== id ? it : Object.assign({}, it, {
        text: title, short: short, date: date, when: when,
        color: schedDraft.color || '', done: !!schedDraft.done, edited: true
      }));
      write('schedule', out);
      closeSchedSheet();
      renderSched();
      schedFlash(id);
    } else {
      const nid = uid();
      arr.push({
        id: nid, text: title, short: short, date: date, when: when,
        note: '', tone: 'blue', color: schedDraft.color || '', done: !!schedDraft.done
      });
      write('schedule', arr);
      closeSchedSheet();
      renderSched();
      schedFlash(nid);
    }
  }
  function deleteSchedDraft() {
    if (!schedDraft || !schedDraft.id) return;
    const id = schedDraft.id;
    write('schedule', loadSchedule('schedule').filter((it) => it.id !== id));
    closeSchedSheet();
    renderSched();
  }

  /* ── 루틴 (매일 · 요일 반복 — 홈 '일일 루틴' 카드와 같은 목록) ── */
  const DAY_LABEL = ['일', '월', '화', '수', '목', '금', '토'];
  const RT_SLOTS = [
    { id: 'morning', label: '아침' },
    { id: 'day', label: '낮' },
    { id: 'evening', label: '저녁' }
  ];
  const ALL_DAYS = [0, 1, 2, 3, 4, 5, 6];
  let routineDate = todayStr();

  /* 루틴 색깔 — 이모지 대신 색 동그라미 */
  const RT_COLORS = ['#F6C641', '#4F7CF7', '#22A861', '#9B6BFF', '#F06292', '#FF8A4C', '#2BB3C0', '#B0895B'];
  const RT_COLOR_NAMES = ['노랑', '파랑', '초록', '보라', '핑크', '주황', '청록', '갈색'];
  function rtColor(rt) {
    if (rt && rt.color && RT_COLORS.indexOf(rt.color) >= 0) return rt.color;
    const all = loadSchedule('routine');
    const i = all.findIndex((x) => x.id === (rt && rt.id));
    return RT_COLORS[(i < 0 ? 0 : i) % RT_COLORS.length];
  }
  function rtColorMap() {
    const map = {};
    loadSchedule('routine').forEach((rt, i) => { map[rt.id] = rtColor(rt) || RT_COLORS[i % RT_COLORS.length]; });
    return map;
  }
  function rtNextColor() {
    const used = loadSchedule('routine').map(rtColor);
    const free = RT_COLORS.filter((c) => used.indexOf(c) < 0);
    return free[0] || RT_COLORS[used.length % RT_COLORS.length];
  }
  function rtDotHTML(color, cls) {
    return '<span class="' + (cls || 'rtdot') + '" style="--c:' + esc(color) + '" aria-hidden="true"></span>';
  }
  /* 색이 없는 예전 루틴에도 서로 다른 색을 한 번 지정해 준다 */
  function syncRoutineColors() {
    const all = loadSchedule('routine');
    const used = [];
    let changed = false;
    const out = all.map((it, i) => {
      if (it.color && RT_COLORS.indexOf(it.color) >= 0) { used.push(it.color); return it; }
      const seed = (D.routines || []).filter((d) => d.id === it.id)[0];
      let c = '';
      if (seed && seed.color && RT_COLORS.indexOf(seed.color) >= 0 && used.indexOf(seed.color) < 0) c = seed.color;
      if (!c) c = RT_COLORS.filter((x) => used.indexOf(x) < 0)[0] || RT_COLORS[i % RT_COLORS.length];
      used.push(c);
      changed = true;
      return Object.assign({}, it, { color: c });
    });
    if (changed) write('routine', out);
  }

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
  /* 날짜별 완료 루틴 — 지금 남아 있는 루틴만, 루틴 순서대로 (일정 달력 색 점·날짜 팝업) */
  function routineDoneByDate() {
    const all = loadSchedule('routine');
    const byId = {};
    const order = {};
    all.forEach((rt, i) => { byId[rt.id] = rt; order[rt.id] = i; });
    const out = {};
    routineLog().forEach((x) => {
      if (!x || !x.d || !byId[x.id]) return;
      const arr = (out[x.d] = out[x.d] || []);
      if (arr.indexOf(x.id) < 0) arr.push(x.id);
    });
    Object.keys(out).forEach((d) => out[d].sort((a, b) => order[a] - order[b]));
    return out;
  }
  function routineRowHTML(rt, date) {
    const done = routineDone(rt.id, date);
    return (
      '<div class="row' + (done ? ' is-done' : '') + '">' +
        '<button type="button" class="ck' + (done ? ' on' : '') + '" data-rtck="' + esc(rt.id) + '" data-rtdate="' + esc(date) + '" aria-pressed="' + done + '" aria-label="일일 루틴 완료 표시">' + checkSVG() + '</button>' +
        '<div class="grow">' +
          '<div class="row-top"><span class="row-title">' + esc(rt.text) + '</span>' +
            '<span class="badge tone-' + esc(rt.tone || 'blue') + '">' + esc(rt.when || '매일') + '</span></div>' +
          (rt.note ? '<div class="row-meta">' + esc(rt.note) + '</div>' : '') +
        '</div>' +
        '<button type="button" class="del" data-rtdel="' + esc(rt.id) + '" aria-label="루틴 삭제">✕</button>' +
      '</div>'
    );
  }

  /* ── 일일 루틴 — 색 동그라미·체크·끌어서 순서 ── */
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
  function rtItemHTML(rt, idx, date, opts) {
    const done = routineDone(rt.id, date);
    const skipped = !done && routineSkipped(rt.id, date);
    const o = opts || {};
    const meta = routineLabel(routineDays(rt), '');
    if (o.otherDay) meta = meta + ' · 오늘 아님';
    return (
      '<div class="rtitem' + (done ? ' is-done' : '') + (skipped ? ' is-skip' : '') + (o.otherDay ? ' is-otherday' : '') + '" data-rtid="' + esc(rt.id) + '">' +
        '<button type="button" class="rtgrip" data-rtgrip="' + esc(rt.id) + '" aria-label="' + esc(rt.text) + ' 순서 옮기기 — 끌어서 이동">⠿</button>' +
        '<span class="rtnum" aria-hidden="true">' + (idx + 1) + '</span>' +
        rtDotHTML(rtColor(rt)) +
        '<span class="rtbody">' +
          '<b class="rtttl">' + esc(rt.text) + '</b>' +
          '<span class="rtmeta">' + esc(meta) + (skipped ? ' · 건너뜀' : '') + '</span>' +
        '</span>' +
        '<button type="button" class="rtck' + (done ? ' on' : '') + '" data-rtck="' + esc(rt.id) + '" data-rtdate="' + esc(date) + '" aria-pressed="' + done + '" aria-label="' + esc(rt.text) + ' 완료 표시">' + checkSVG() + '</button>' +
        '<span class="rtacts">' +
          '<button type="button" class="rta-edit" data-rtedit="' + esc(rt.id) + '" aria-label="' + esc(rt.text) + ' 이름·요일·색깔 편집">편집</button>' +
          '<button type="button" data-rtitemskip="' + esc(rt.id) + '" aria-label="' + esc(rt.text) + (skipped ? ' 건너뛰기 취소' : ' 오늘 건너뛰기') + '">' + (skipped ? '되돌리기' : '건너뛰기') + '</button>' +
          '<button type="button" data-rtdel="' + esc(rt.id) + '" aria-label="' + esc(rt.text) + ' 삭제">삭제</button>' +
        '</span>' +
      '</div>'
    );
  }

  function routineAddWrapHTML() {
    return '<div class="rtaddwrap" id="rtAddWrap" hidden>' + routineFormHTML() + '</div>';
  }

  /* 루틴 관리 (홈 루틴 카드의 + 로 들어옴) — 추가 · 삭제 · 순서 · 체크 */
  function routineTodayHTML() {
    const date = todayStr();
    const all = loadSchedule('routine');
    const foot = '<div class="rtfoot">' +
        '<button type="button" class="rtplus" data-rtaddopen aria-label="루틴 추가">+</button>' +
      '</div>';
    if (!all.length) {
      return '<div class="empty">아직 루틴이 없어요. + 로 추가해요.</div>' + foot + routineAddWrapHTML();
    }
    const body = '<div class="rtlist">' + all.map((rt, i) => rtItemHTML(rt, i, date, { otherDay: false })).join('') + '</div>';
    return body + foot + routineAddWrapHTML();
  }

  /* 이번 달 — 루틴을 마친 날에 그 루틴 색깔 동그라미 */
  function routineMonthHTML() {
    const today = todayStr();
    const t = d2t(today);
    const y = new Date(t).getFullYear();
    const m = new Date(t).getMonth();
    const firstDow = new Date(y, m, 1).getDay();
    const daysIn = new Date(y, m + 1, 0).getDate();
    const log = routineLog();
    const all = loadSchedule('routine');
    const colorById = {};
    const nameById = {};
    all.forEach((rt) => { colorById[rt.id] = rtColor(rt); nameById[rt.id] = rt.text; });
    const doneBy = {};
    log.forEach((x) => {
      if (!x || !x.d || !colorById[x.id]) return;
      doneBy[x.d] = doneBy[x.d] || [];
      if (doneBy[x.d].indexOf(x.id) < 0) doneBy[x.d].push(x.id);
    });
    let filled = 0;
    let cells = '';
    for (let i = 0; i < firstDow; i++) cells += '<span class="rcal-d is-blank"></span>';
    for (let day = 1; day <= daysIn; day++) {
      const ds = y + '-' + String(m + 1).padStart(2, '0') + '-' + String(day).padStart(2, '0');
      const dow = new Date(y, m, day).getDay();
      const due = all.filter((rt) => routineDays(rt).indexOf(dow) >= 0).length;
      const ids = doneBy[ds] || [];
      const isToday = ds === today;
      const cls = 'rcal-d' + (ids.length ? ' is-on' : '') +
        (isToday ? ' is-today' : '') + (ds > today ? ' is-future' : '');
      if (ids.length) filled += 1;
      const dots = ids.slice(0, 4).map((id) => '<i class="rcal-dot" style="--c:' + esc(colorById[id]) + '"></i>').join('') +
        (ids.length > 4 ? '<i class="rcal-more">+' + (ids.length - 4) + '</i>' : '');
      const title = ids.length
        ? ' title="' + esc(niceDate(ds) + ' · ' + ids.map((id) => nameById[id]).join(', ')) + '"'
        : (due ? ' title="' + esc(niceDate(ds) + ' · 루틴 ' + due + '개 예정') + '"' : '');
      cells += '<span class="' + cls + '"' + title + '><b>' + day + '</b>' +
        (dots ? '<span class="rcal-dots">' + dots + '</span>' : '') + '</span>';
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

  /* ── 홈 상단 '일일 루틴' 카드 — 등록된 루틴을 한눈에, 그 자리에서 체크 · + 로 관리 ── */
  function homeRoutineHTML() {
    const today = todayStr();
    const dow = new Date(d2t(today)).getDay();
    const all = loadSchedule('routine');
    const head = '<div class="rth-head">' +
        '<h3>일일 루틴</h3>' +
        '<button type="button" class="rth-mng" data-rtmanage aria-label="루틴 관리 — 추가·삭제·순서·달력·알림">관리</button>' +
      '</div>';
    if (!all.length) return head;
    const rows = all.map((rt) => {
      const done = routineDone(rt.id, today);
      const other = routineDays(rt).indexOf(dow) < 0;
      return '<button type="button" class="rth-row' + (done ? ' is-done' : '') + (other ? ' is-otherday' : '') + '"' +
          ' data-rtck="' + esc(rt.id) + '" data-rtdate="' + esc(today) + '" aria-pressed="' + done + '"' +
          ' aria-label="' + esc(rt.text) + ' — ' + (done ? '완료 취소' : '완료 표시') + '">' +
          rtDotHTML(rtColor(rt), 'rth-dot') +
          '<span class="rth-t">' + esc(rt.text) + '</span>' +
          (other ? '<span class="rth-day">' + esc(routineLabel(routineDays(rt), '')) + '</span>' : '') +
          '<span class="rth-ck" aria-hidden="true">' + checkSVG() + '</span>' +
        '</button>';
    }).join('');
    return head + '<div class="rth-list">' + rows + '</div>';
  }

  /* ── 자동화 알림 (켜짐/일시정지 토글 · 요일·시간 편집) ── */
  const AUTO_KEY = 'automations';
  const AUTO_DISMISS_KEY = 'auto.bannerDismissed';
  const DAY_NAMES = ['일', '월', '화', '수', '목', '금', '토'];
  const DAY_ORDER = [1, 2, 3, 4, 5, 6, 0];
  const AUTO_ALL_DAYS = [0, 1, 2, 3, 4, 5, 6];
  let autoDraft = null;
  let autoCopyState = { copied: false, fallback: false };

  function uniqueDays(days) {
    const src = Array.isArray(days) ? days.map(Number) : AUTO_ALL_DAYS;
    return AUTO_ALL_DAYS.filter((d) => src.indexOf(d) >= 0);
  }
  function autoWhen(a) {
    const t = a.time || '';
    if (a.repeat === 'once') {
      const ds = (a.dates || []).map(mdText).filter(Boolean).join(' · ');
      return (ds ? ds + ' ' : '') + t;
    }
    const days = uniqueDays(a.days);
    if (!days.length) return t;
    if (days.length === 7) return '매일 ' + t;
    if (days.length === 1) return '매주 ' + DAY_NAMES[days[0]] + ' ' + t;
    if (days.join(',') === '1,2,3,4,5') return '평일 ' + t;
    if (days.join(',') === '0,6') return '주말 ' + t;
    return DAY_ORDER.filter((d) => days.indexOf(d) >= 0).map((d) => DAY_NAMES[d]).join('·') + ' ' + t;
  }
  function autoNorm(a) {
    const o = clone(a);
    o.on = !!a.on;
    o.deleted = !!a.deleted;
    if (o.repeat === 'once') {
      o.dates = (Array.isArray(a.dates) ? a.dates : []).slice();
      o.days = [];
      o.time = a.time || '09:00';
    } else {
      o.days = uniqueDays(a.days);
      if (!o.days.length) o.days = AUTO_ALL_DAYS.slice();
      o.time = a.time || '09:00';
      o.repeat = o.days.length === 7 ? 'daily' : 'weekly';
      delete o.dates;
    }
    o.when = autoWhen(o);
    return o;
  }
  function autoSeed() { return (D.automations || []).map(autoNorm); }
  function loadAutomations() {
    const seed = autoSeed();
    let saved = null;
    try { saved = JSON.parse(localStorage.getItem(NS + AUTO_KEY) || 'null'); } catch (e) { saved = null; }
    if (!Array.isArray(saved)) { write(AUTO_KEY, seed); return seed; }
    const byId = {};
    saved.forEach((s) => { if (s && s.id) byId[s.id] = s; });
    return seed.map((a) => {
      const s = byId[a.id];
      if (!s) return a;
      const patch = { on: s.on, deleted: !!s.deleted };
      if (s.time) patch.time = s.time;
      if (Array.isArray(s.days)) patch.days = s.days;
      if (s.repeat) patch.repeat = s.repeat;
      if (Array.isArray(s.dates)) patch.dates = s.dates;
      return autoNorm(Object.assign({}, a, patch));
    });
  }
  function saveAutomations(list) { write(AUTO_KEY, list.map(autoNorm)); }
  function autoStateText(a) { return a.deleted ? '아예 삭제' : (a.on ? '켜짐' : '일시정지') + ' · ' + autoWhen(a); }
  function autoDiff() {
    const byId = {};
    autoSeed().forEach((a) => { byId[a.id] = a; });
    const out = [];
    loadAutomations().forEach((a) => {
      const s = byId[a.id];
      if (!s) return;
      const before = autoStateText(s);
      const after = autoStateText(a);
      if (before !== after) out.push({ id: a.id, text: a.text, before: before, after: after });
    });
    return out;
  }
  function autoBannerSig(diffs) { return diffs.map((d) => d.id + ':' + d.after).join('|'); }
  function autoCopyText(diffs) {
    return '고봉아 집무실 자동화 알림 바꿔줘.\n' +
      diffs.map((d) => '- ' + d.text + ': ' + d.before + ' → ' + d.after).join('\n');
  }
  function autoBannerHTML(diffs) {
    if (!diffs.length) return '';
    let dismissed = '';
    try { dismissed = readRaw(AUTO_DISMISS_KEY, ''); } catch (e) { dismissed = ''; }
    if (dismissed === autoBannerSig(diffs)) return '';
    const fb = autoCopyState.fallback
      ? '<textarea class="autocopybox" readonly rows="4" aria-label="복사할 내용">' + esc(autoCopyText(diffs)) + '</textarea>' +
        '<p class="autobanner-hint">자동 복사가 막혔어요. 위 글을 길게 눌러 전체 선택한 뒤 복사해 주세요.</p>'
      : '';
    return '<div class="autobanner">' +
      '<p class="autobanner-t"><b>바꾼 알림 ' + diffs.length + '개</b>' +
        '<span>' + (autoCopyState.copied ? '복사했어요. 채팅에 붙여넣기만 하면 돼요.' : '복사해서 채팅에 붙여넣으면 고봉이가 실제 알림에 반영해요.') + '</span></p>' +
      '<div class="autobanner-btns">' +
        '<button type="button" class="autobtn is-primary" data-autocopy>' + (autoCopyState.copied ? '한 번 더 복사' : '변경된 알림 설정 복사') + '</button>' +
        '<button type="button" class="autobtn" data-autorevert>되돌리기</button>' +
        '<button type="button" class="autobtn is-quiet" data-autobannerclose>닫기</button>' +
      '</div>' + fb +
    '</div>';
  }
  function automationHTML() {
    const list = loadAutomations().filter((a) => !a.deleted);
    const diffs = autoDiff();
    if (!list.length) return '<div class="autolist">' + autoBannerHTML(diffs) + '<div class="empty">등록된 자동화 알림이 없어요.</div></div>';
    const row = (a) =>
      '<div class="autorow' + (a.on ? '' : ' is-off') + '" data-autorow="' + esc(a.id) + '">' +
        '<span class="autoic" aria-hidden="true">' + a.icon + '</span>' +
        '<span class="automain">' +
          '<span class="autotext">' + esc(a.text) + '</span>' +
          '<span class="autowhen">' + esc(autoWhen(a)) + '</span>' +
        '</span>' +
        '<button type="button" class="autoedit" data-autoedit="' + esc(a.id) + '" aria-label="' + esc(a.text) + ' 요일·시간 편집">편집</button>' +
        '<button type="button" class="autodel" data-autodel="' + esc(a.id) + '" aria-label="' + esc(a.text) + ' 아예 삭제">삭제</button>' +
        '<button type="button" class="autotog" role="switch" data-autotoggle="' + esc(a.id) + '" aria-checked="' + (a.on ? 'true' : 'false') + '" aria-label="' + esc(a.text) + (a.on ? ' 일시정지' : ' 알림 켜기') + '"><i aria-hidden="true"></i></button>' +
      '</div>';
    const on = list.filter((a) => a.on);
    const off = list.filter((a) => !a.on);
    return '<div class="autolist">' +
      autoBannerHTML(diffs) +
      '<div class="autogroup">켜져 있는 알림<span>' + on.length + '개</span></div>' + on.map(row).join('') +
      (off.length ? '<div class="autogroup">일시정지<span>' + off.length + '개</span></div>' + off.map(row).join('') : '') +
      '</div>' +
      '<p class="autonote">2026-12-01 기준이에요. 토글·편집은 이 기기 브라우저에만 저장되고, 바꾼 설정은 복사해서 고봉이에게 보내면 실제 알림에 반영돼요.</p>';
  }

  function renderAutoCard(flashId) {
    const host = $('#routineAutoBody');
    if (host) host.innerHTML = automationHTML();
    if (flashId) {
      const row = document.querySelector('[data-autorow="' + flashId + '"]');
      if (row) {
        row.classList.add('is-flash');
        setTimeout(() => { row.classList.remove('is-flash'); }, 1000);
      }
    }
  }

  function autoDayHint(d) {
    const days = uniqueDays(d.days);
    if (!days.length) return '요일을 하나 이상 골라 주세요.';
    if (days.length === 7) return '매일 알려드려요.';
    return '매주 ' + days.length + '번 — ' + DAY_ORDER.filter((x) => days.indexOf(x) >= 0).map((x) => DAY_NAMES[x]).join('·') + '요일마다 알려드려요.';
  }
  function autoSheetHTML(a, d) {
    const once = a.repeat === 'once';
    const dayChips = DAY_ORDER.map((dn) => {
      const on = d.days.indexOf(dn) >= 0;
      return '<button type="button" class="autochip is-day' + (on ? ' is-on' : '') + '" data-autoday="' + dn + '" aria-pressed="' + (on ? 'true' : 'false') + '">' + DAY_NAMES[dn] + '</button>';
    }).join('');
    const onceChips = '<div class="autochips">' + (a.dates || []).map((dt) =>
      '<span class="autochip is-fixed">' + esc(niceDate(dt)) + '</span>').join('') + '</div>';
    return '<div class="autoedithead">' +
        '<span class="autoic" aria-hidden="true">' + a.icon + '</span>' +
        '<div class="autoeditname"><b>' + esc(a.text) + '</b><span>지금은 ' + esc(autoStateText(a)) + '</span></div>' +
      '</div>' +
      '<div class="autofield">' +
        '<span class="autolabel">상태</span>' +
        '<div class="autoseg" role="group" aria-label="알림 상태">' +
          '<button type="button" class="autosegbtn' + (!d.deleted && d.on ? ' is-on' : '') + '" data-autostate="on" aria-pressed="' + (!d.deleted && d.on ? 'true' : 'false') + '">켜짐</button>' +
          '<button type="button" class="autosegbtn' + (!d.deleted && !d.on ? ' is-on' : '') + '" data-autostate="off" aria-pressed="' + (!d.deleted && !d.on ? 'true' : 'false') + '">일시정지</button>' +
          '<button type="button" class="autosegbtn is-del' + (d.deleted ? ' is-on' : '') + '" data-autostate="del" aria-pressed="' + (d.deleted ? 'true' : 'false') + '">아예 삭제</button>' +
        '</div>' +
      '</div>' +
      (once
        ? '<div class="autofield"><span class="autolabel">날짜</span>' + onceChips +
          '<p class="autohint">1회성 알림이라 날짜는 그대로 둬요. 날짜를 바꾸려면 채팅에서 고봉이에게 말해 주세요.</p></div>'
        : '<div class="autofield"><span class="autolabel">반복 요일</span>' +
          '<div class="autochips is-presets">' +
            '<button type="button" class="autochip is-preset' + (d.days.length === 7 ? ' is-on' : '') + '" data-autopreset="all" aria-pressed="' + (d.days.length === 7 ? 'true' : 'false') + '">매일</button>' +
            '<button type="button" class="autochip is-preset' + (d.days.join(',') === '1,2,3,4,5' ? ' is-on' : '') + '" data-autopreset="weekday" aria-pressed="' + (d.days.join(',') === '1,2,3,4,5' ? 'true' : 'false') + '">평일</button>' +
            '<button type="button" class="autochip is-preset' + (d.days.join(',') === '0,6' ? ' is-on' : '') + '" data-autopreset="weekend" aria-pressed="' + (d.days.join(',') === '0,6' ? 'true' : 'false') + '">주말</button>' +
          '</div>' +
          '<div class="autochips is-days">' + dayChips + '</div>' +
          '<p class="autohint">' + esc(autoDayHint(d)) + '</p>' +
        '</div>') +
      '<div class="autofield"><span class="autolabel">시간</span>' +
        '<input class="autotime" type="time" value="' + esc(d.time) + '" aria-label="알림 시간">' +
        '<p class="autohint">예: 08:30 · 24시간 표기로 골라 주세요.</p>' +
      '</div>' +
      '<p class="autoerr" id="autoSheetErr" role="alert" hidden></p>' +
      '<div class="autosheetfoot">' +
        '<button type="button" class="autosave" data-autosave="' + esc(a.id) + '">저장</button>' +
        '<button type="button" class="autocancel" data-autosheetclose>취소</button>' +
      '</div>';
  }
  function autoSheetEl() { return $('#autoSheet'); }
  function openAutoSheet(id) {
    const a = loadAutomations().filter((x) => x.id === id)[0];
    if (!a || !autoSheetEl()) return;
    autoDraft = { id: id, on: a.on, deleted: !!a.deleted, days: (a.days || []).slice(), time: a.time, repeat: a.repeat, dates: (a.dates || []).slice() };
    const body = $('#autoSheetBody');
    if (body) { body.innerHTML = autoSheetHTML(a, autoDraft); body.scrollTop = 0; }
    const sub = $('#autoSheetSub');
    if (sub) sub.textContent = '상태 · 요일 · 시간을 바꿔 저장해요';
    autoSheetEl().hidden = false;
    document.body.classList.add('sheet-open');
  }
  function closeAutoSheet() {
    const s = autoSheetEl();
    if (s) s.hidden = true;
    document.body.classList.remove('sheet-open');
    autoDraft = null;
  }
  function autoSheetErr(msg) {
    const p = $('#autoSheetErr');
    if (!p) return;
    p.textContent = msg || '';
    p.hidden = !msg;
  }
  function redrawAutoSheet() {    if (!autoDraft) return;
    const a = loadAutomations().filter((x) => x.id === autoDraft.id)[0];
    const body = $('#autoSheetBody');
    if (!a || !body) return;
    const st = body.scrollTop;
    body.innerHTML = autoSheetHTML(a, autoDraft);
    body.scrollTop = st;
  }
  function saveAutoDraft() {
    if (!autoDraft) return;
    const list = loadAutomations();
    const a = list.filter((x) => x.id === autoDraft.id)[0];
    if (!a) { closeAutoSheet(); return; }
    if (a.repeat !== 'once' && !uniqueDays(autoDraft.days).length) {
      autoSheetErr('요일을 하나 이상 골라 주세요. 매일이면 ‘매일’을 눌러 주세요.');
      return;
    }
    if (!/^\d{2}:\d{2}$/.test(autoDraft.time || '')) {
      autoSheetErr('시간을 넣어 주세요.');
      return;
    }
    a.on = !!autoDraft.on;
    a.deleted = !!autoDraft.deleted;
    a.time = autoDraft.time;
    if (a.repeat !== 'once') {
      a.days = uniqueDays(autoDraft.days);
      a.repeat = a.days.length === 7 ? 'daily' : 'weekly';
    }
    saveAutomations(list);
    write(AUTO_DISMISS_KEY, '');
    autoCopyState = { copied: false, fallback: false };
    closeAutoSheet();
    renderAutoCard(a.id);
  }
  function legacyCopy(text) {
    try {
      const ta = document.createElement('textarea');
      ta.value = text;
      ta.setAttribute('readonly', '');
      ta.style.position = 'fixed';
      ta.style.top = '-9999px';
      ta.style.opacity = '0';
      document.body.appendChild(ta);
      ta.select();
      ta.setSelectionRange(0, text.length);
      const ok = document.execCommand('copy');
      document.body.removeChild(ta);
      return !!ok;
    } catch (e) { return false; }
  }
  function autoCopy(diffs) {
    if (!diffs.length) return;
    const text = autoCopyText(diffs);
    const done = (ok) => {
      autoCopyState = { copied: !!ok, fallback: !ok };
      renderAutoCard();
    };
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(text).then(() => done(true)).catch(() => done(legacyCopy(text)));
      return;
    }
    done(legacyCopy(text));
  }
  function autoRevert() {
    if (!window.confirm('바꾼 알림 설정을 처음(2026-12-01) 상태로 되돌릴까요?')) return;
    saveAutomations(autoSeed());
    write(AUTO_DISMISS_KEY, '');
    autoCopyState = { copied: false, fallback: false };
    renderAutoCard();
  }

  let rtDraftColor = '';
  function routineColorChipsHTML(sel) {
    return '<div class="rtcolrow" role="group" aria-label="루틴 색깔">' +
      '<span class="rtcollabel">색</span>' +
      RT_COLORS.map((c, i) =>
        '<button type="button" class="rtcol' + (c === sel ? ' is-on' : '') + '" data-rtcol="' + c + '" style="--c:' + c + '" aria-pressed="' + (c === sel) + '" aria-label="' + RT_COLOR_NAMES[i] + '"></button>'
      ).join('') +
    '</div>';
  }
  function routineFormHTML() {
    const dayOpts = [
      { v: 'daily', l: '매일' }, { v: 'weekday', l: '평일 (월~금)' }, { v: 'weekend', l: '주말 (토·일)' },
      { v: '1', l: '매주 월' }, { v: '2', l: '매주 화' }, { v: '3', l: '매주 수' },
      { v: '4', l: '매주 목' }, { v: '5', l: '매주 금' }, { v: '6', l: '매주 토' }, { v: '0', l: '매주 일' }
    ];
    if (!rtDraftColor) rtDraftColor = rtNextColor();
    return '<form class="add rtfadd" data-addroutine>' +
      '<input name="text" placeholder="루틴 이름 (예: 저녁 영양제 챙기기)" maxlength="90" autocomplete="off" aria-label="루틴 이름">' +
      routineColorChipsHTML(rtDraftColor) +
      '<div class="srow">' +
        '<select name="slot" aria-label="시간대">' + RT_SLOTS.map((s) => '<option value="' + s.id + '"' + (s.id === 'day' ? ' selected' : '') + '>' + s.label + '</option>').join('') + '</select>' +
        '<select name="days" aria-label="반복">' + dayOpts.map((o) => '<option value="' + o.v + '"' + (o.v === 'daily' ? ' selected' : '') + '>' + o.l + '</option>').join('') + '</select>' +
        '<input type="time" name="time" aria-label="시간 (선택)">' +
        '<button type="submit">추가</button>' +
      '</div>' +
    '</form>';
  }

  /* ── 루틴 편집 시트 — 저장된 루틴의 이름 · 요일 · 색깔 ── */
  function rtTimeOf(rt) {
    const m = String((rt && rt.when) || '').match(/(\d{1,2}):(\d{2})/);
    if (!m) return '';
    return String(Number(m[1])).padStart(2, '0') + ':' + m[2];
  }
  let rtEditDraft = null;
  function rtDayHint(days) {
    const d = uniqueDays(days);
    if (!d.length) return '요일을 하나 이상 골라 주세요.';
    if (d.length === 7) return '매일 돌아오는 루틴이에요.';
    return '매주 ' + d.length + '번 — ' + DAY_ORDER.filter((x) => d.indexOf(x) >= 0).map((x) => DAY_NAMES[x]).join('·') + '요일마다 돌아와요.';
  }
  function rtSheetHTML(rt, d) {
    const days = uniqueDays(d.days);
    const presetOn = (v) =>
      (v === 'all' && days.length === 7) ||
      (v === 'weekday' && days.join(',') === '1,2,3,4,5') ||
      (v === 'weekend' && days.join(',') === '0,6');
    const colorBtns = RT_COLORS.map((c, i) =>
      '<button type="button" class="rtcol' + (c === d.color ? ' is-on' : '') + '" data-rtcolpick="' + c + '" style="--c:' + c + '" aria-pressed="' + (c === d.color ? 'true' : 'false') + '" aria-label="' + RT_COLOR_NAMES[i] + '"></button>'
    ).join('');
    const dayChips = DAY_ORDER.map((dn) => {
      const on = days.indexOf(dn) >= 0;
      return '<button type="button" class="autochip is-day' + (on ? ' is-on' : '') + '" data-rtday="' + dn + '" aria-pressed="' + (on ? 'true' : 'false') + '">' + DAY_NAMES[dn] + '</button>';
    }).join('');
    return '<div class="autoedithead rt-edithead">' +
        rtDotHTML(d.color, 'rtdot is-prev') +
        '<div class="autoeditname"><b>' + esc(d.text || rt.text) + '</b>' +
          '<span>지금은 ' + esc(routineLabel(routineDays(rt), rtTimeOf(rt))) + '</span></div>' +
      '</div>' +
      '<div class="autofield"><span class="autolabel">이름</span>' +
        '<input class="rtnameinput" type="text" maxlength="90" autocomplete="off" value="' + esc(d.text) + '" aria-label="루틴 이름">' +
      '</div>' +
      '<div class="autofield"><span class="autolabel">색깔</span>' +
        '<div class="rtcolrow is-sheet" role="group" aria-label="루틴 색깔">' + colorBtns + '</div>' +
      '</div>' +
      '<div class="autofield"><span class="autolabel">반복 요일</span>' +
        '<div class="autochips is-presets">' +
          '<button type="button" class="autochip is-preset' + (presetOn('all') ? ' is-on' : '') + '" data-rtpreset="all" aria-pressed="' + (presetOn('all') ? 'true' : 'false') + '">매일</button>' +
          '<button type="button" class="autochip is-preset' + (presetOn('weekday') ? ' is-on' : '') + '" data-rtpreset="weekday" aria-pressed="' + (presetOn('weekday') ? 'true' : 'false') + '">평일</button>' +
          '<button type="button" class="autochip is-preset' + (presetOn('weekend') ? ' is-on' : '') + '" data-rtpreset="weekend" aria-pressed="' + (presetOn('weekend') ? 'true' : 'false') + '">주말</button>' +
        '</div>' +
        '<div class="autochips is-days">' + dayChips + '</div>' +
        '<p class="autohint">' + esc(rtDayHint(days)) + '</p>' +
      '</div>' +
      '<p class="autoerr" id="rtSheetErr" role="alert" hidden></p>' +
      '<div class="autosheetfoot">' +
        '<button type="button" class="autosave" data-rtsave="' + esc(rt.id) + '">저장</button>' +
        '<button type="button" class="autocancel" data-rtsheetclose>취소</button>' +
      '</div>';
  }
  function rtSheetEl() { return $('#rtSheet'); }
  function rtSheetErr(msg) {
    const p = $('#rtSheetErr');
    if (!p) return;
    p.textContent = msg || '';
    p.hidden = !msg;
  }
  function redrawRtSheet() {
    if (!rtEditDraft) return;
    const rt = loadSchedule('routine').filter((x) => x.id === rtEditDraft.id)[0];
    const body = $('#rtSheetBody');
    if (!rt || !body) return;
    const st = body.scrollTop;
    body.innerHTML = rtSheetHTML(rt, rtEditDraft);
    body.scrollTop = st;
  }
  function openRtSheet(id) {
    const rt = loadSchedule('routine').filter((x) => x.id === id)[0];
    if (!rt || !rtSheetEl()) return;
    rtEditDraft = { id: id, text: rt.text || '', color: rtColor(rt), days: routineDays(rt).slice() };
    const body = $('#rtSheetBody');
    if (body) { body.innerHTML = rtSheetHTML(rt, rtEditDraft); body.scrollTop = 0; }
    rtSheetEl().hidden = false;
    document.body.classList.add('sheet-open');
    const inp = document.querySelector('#rtSheetBody .rtnameinput');
    if (inp) { inp.focus(); inp.setSelectionRange(inp.value.length, inp.value.length); }
  }
  function closeRtSheet() {
    const s = rtSheetEl();
    if (s) s.hidden = true;
    document.body.classList.remove('sheet-open');
    rtEditDraft = null;
  }
  function saveRtDraft() {
    if (!rtEditDraft) return;
    const name = String(rtEditDraft.text || '').trim();
    if (!name) { rtSheetErr('루틴 이름을 넣어 주세요.'); return; }
    const days = uniqueDays(rtEditDraft.days);
    if (!days.length) { rtSheetErr('요일을 하나 이상 골라 주세요. 매일이면 ‘매일’을 눌러 주세요.'); return; }
    const id = rtEditDraft.id;
    const color = rtEditDraft.color;
    const out = loadSchedule('routine').map((it) => {
      if (!it || it.id !== id) return it;
      /* id·순서·완료 기록은 그대로 두고 이름·요일·색깔만 바꾼다 */
      return Object.assign({}, it, {
        text: name,
        days: days,
        color: color,
        when: routineLabel(days, rtTimeOf(it)),
        edited: true
      });
    });
    write('routine', out);
    closeRtSheet();
    renderRoutine();
    renderSched();
    const flash = document.querySelector('#routineTodayBody .rtitem[data-rtid="' + id + '"]') ||
      document.querySelector('.rth-row[data-rtck="' + id + '"]');
    if (flash) {
      flash.classList.add('is-flash');
      setTimeout(() => flash.classList.remove('is-flash'), 1000);
    }
    const home = document.querySelector('#rtHomeCard .rth-row[data-rtck="' + id + '"]');
    if (home && home !== flash) {
      home.classList.add('is-flash');
      setTimeout(() => home.classList.remove('is-flash'), 1000);
    }
  }

  function renderRoutine() {
    const t = $('#routineTodayBody');
    if (t) t.innerHTML = routineTodayHTML();
    const m = $('#routineMonthBody');
    if (m) m.innerHTML = routineMonthHTML();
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
      ? '<p class="meta-line">' + esc(part.meta.join(' · ')) + '</p>'
      : '';
    return (
      '<article class="card part' + ((part.table || part.scenes || part.facts || part.cycle || part.routineToday || part.routineMonth || part.automation) ? ' wide' : '') + '" data-part-id="' + key + '" id="' + key + '">' +
        '<header class="part-head">' +
          '<span class="icon tone-' + (part.tone || room.tone) + '">' + (part.icon || room.emoji) + '</span>' +
          '<div class="part-title"><h3>' + esc(part.title) + '</h3>' + meta + '</div>' +
        '</header>' +
        partInnerHTML(room, part) +
      '</article>'
    );
  }

  /* 카드·시트에 공통으로 들어가는 내용 — 링크 · 표 · 대본 · 정보 · 목록 */
  function partInnerHTML(room, part) {
    const link = part.link
      ? '<a class="linkbtn" href="' + esc(part.link.href) + '" target="_blank" rel="noopener">' + esc(part.link.label) + ' ↗</a>'
      : '';
    const goTo = part.goto
      ? '<button type="button" class="linkbtn" data-goto="' + esc(part.goto.tab) + '" data-part="' + esc(part.goto.part) + '">' + esc(part.goto.label) + ' →</button>'
      : '';
    let table = '';
    if (part.table) {
      table = '<div class="tablewrap"><table class="diet">' +
        '<thead><tr><th>요일</th><th>아침</th><th>저녁</th></tr></thead><tbody>' +
        part.table.map((r) => '<tr><th scope="row">' + esc(r[0]) + '</th><td>' + esc(r[1]) + '</td><td>' + esc(r[2]) + '</td></tr>').join('') +
        '</tbody></table></div>';
    }
    let scenes = '';
    if (part.scenes) {
      scenes = '<ol class="scenes">' + part.scenes.map((s) =>
        '<li class="scene">' +
          '<p class="sc-t">' + esc(s.t) + '</p>' +
          '<p class="sc-act">' + esc(s.act) + '</p>' +
          (s.cap ? '<p class="sc-cap"><span class="sc-k">자막</span>' + esc(s.cap) + '</p>' : '') +
          (s.note ? '<p class="sc-note">' + esc(s.note) + '</p>' : '') +
        '</li>'
      ).join('') + '</ol>';
    }
    let facts = '';
    if (part.facts) {
      facts = '<div class="facts">' + part.facts.map((g) =>
        (g.group ? '<h4 class="facts-h">' + esc(g.group) + '</h4>' : '') +
        '<dl>' + g.rows.map((r) =>
          '<div class="frow"><dt>' + esc(r[0]) + '</dt><dd>' + esc(r[1]) + '</dd></div>'
        ).join('') + '</dl>'
      ).join('') + '</div>';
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
        ? '<div id="routineTodayBody">' + routineTodayHTML() + '</div>'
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

    return (link || goTo ? '<div class="linkrow">' + link + goTo + '</div>' : '') +
      shortcutsHTML(part) + table + books + scenes + facts + body;
  }

  /* ── 방 화면 ── */
  const SNS_ROOM_ID = 'sns';
  const SNS_ORDER_KEY = 'snsOrder';
  let snsEditing = false;
  function snsRoom() { return D.rooms.filter((r) => r.id === SNS_ROOM_ID)[0]; }

  /* 저장된 우선순위(배열 순서) → 지금 있는 건만 남기고 새 건은 뒤에 붙인다 */
  function orderedSnsParts(parts) {
    const ids = parts.map((p) => p.id);
    const saved = read(SNS_ORDER_KEY, null);
    const order = (Array.isArray(saved) ? saved : []).filter((id, i) => ids.indexOf(id) >= 0 && (Array.isArray(saved) ? saved : []).indexOf(id) === i);
    ids.forEach((id) => { if (order.indexOf(id) === -1) order.push(id); });
    const byId = {};
    parts.forEach((p) => { byId[p.id] = p; });
    return order.map((id) => byId[id]).filter(Boolean);
  }
  /* 한 줄 요약 — 아이콘 타일 아래에 들어가는 상태 */
  function partSummary(part) {
    if (part.statusList) {
      const items = loadStatus(part.statusList.id);
      if (!items.length) return '아직 없음';
      const last = part.statusList.statuses.length - 1;
      const doing = items.filter((it) => (it.status || 0) < last).length;
      return doing ? '진행 ' + doing + ' · 완료 ' + (items.length - doing) : '완료 ' + items.length;
    }
    if (part.list) {
      const items = loadList(part.list.id);
      if (!items.length) return '할 일 없음';
      const open = items.filter((it) => !it.done).length;
      return open ? '할 일 ' + open + '개 남음' : '모두 완료';
    }
    if (part.scenes) return '장면 ' + part.scenes.length + '컷 대본';
    if ((part.meta || []).length) return part.meta[0];
    return '자세히 보기';
  }
  function snsTileHTML(room, part, i, total) {
    const rank = i + 1;
    const tag = rank <= 3 ? '<span class="strank r' + rank + '">' + rank + '순위</span>' : '';
    const inToday = !!todayItemFor(part.id, part.title);
    const addBtn = snsEditing ? ''
      : '<button type="button" class="stadd' + (inToday ? ' is-in' : '') + '" data-snsadd="' + esc(part.id) + '" aria-pressed="' + inToday + '" aria-label="' + esc(part.title + (inToday ? ' — 오늘 할 일에서 빼기' : ' — 오늘 할 일에 추가')) + '">' +
          (inToday ? '✓ 담김' : '＋ 오늘 할 일') + '</button>';
    const move = snsEditing
      ? '<span class="stmove">' +
          '<button type="button" class="sarrow" data-snsmove="-1" data-snsid="' + esc(part.id) + '"' + (i === 0 ? ' disabled' : '') + ' aria-label="' + esc(part.title) + ' 우선순위 위로">↑</button>' +
          '<button type="button" class="sarrow" data-snsmove="1" data-snsid="' + esc(part.id) + '"' + (i === total - 1 ? ' disabled' : '') + ' aria-label="' + esc(part.title) + ' 우선순위 아래로">↓</button>' +
        '</span>'
      : '<span class="stgo" aria-hidden="true">→</span>';
    return '<div class="snstile' + (snsEditing ? ' is-editing' : '') + '" id="' + esc(room.id + '-' + part.id) + '" role="button" tabindex="0"' +
        ' data-snsopen="' + esc(part.id) + '" data-snsid="' + esc(part.id) + '" aria-label="' + esc(rank + '순위 · ' + part.title + ' — ' + partSummary(part) + ' · 눌러서 자세히') + '">' +
        tag +
        '<span class="icon tone-' + esc(part.tone || room.tone) + '">' + (part.icon || room.emoji) + '</span>' +
        '<b class="sttitle">' + esc(part.title) + '</b>' +
        '<span class="stsum">' + esc(partSummary(part)) + '</span>' +
        addBtn +
        move +
      '</div>';
  }
  function snsGridHTML(room) {
    const parts = orderedSnsParts(room.parts);
    return blogBoardHTML() +
      '<div class="snsbar">' +
        '<span class="snshint">' + parts.length + '건 · 위에서부터 우선순위 · 누르면 자세히</span>' +
        '<button type="button" class="orderedit" data-snsedit aria-pressed="' + snsEditing + '" aria-label="SNS 우선순위 순서 편집">' + (snsEditing ? '완료' : '순서 편집') + '</button>' +
      '</div>' +
      '<div class="tilegrid' + (snsEditing ? ' is-editing' : '') + '" id="snsGrid">' +
        parts.map((p, i) => snsTileHTML(room, p, i, parts.length)).join('') +
      '</div>' +
      (snsEditing ? '<p class="snshint ends">↑↓ 로 순서를 바꾸면 그 순서가 우선순위로 저장돼요</p>' : '');
  }
  /* 순서를 바꾸면 즉시 저장하고 그 순서대로 다시 그린다 */
  function moveSnsPart(id, delta) {
    const room = snsRoom();
    if (!room) return;
    const order = orderedSnsParts(room.parts).map((p) => p.id);
    const from = order.indexOf(id);
    const to = from + delta;
    if (from < 0 || to < 0 || to >= order.length) return;
    order.splice(to, 0, order.splice(from, 1)[0]);
    write(SNS_ORDER_KEY, order);
    renderSnsRoom();
  }
  function renderSnsRoom() {
    const room = snsRoom();
    const sec = $('#tab-' + SNS_ROOM_ID);
    if (room && sec) sec.innerHTML = roomHTML(room);
  }

  /* ── 건 상세 시트 — 타일을 누르면 열린다 ── */
  let partSheetId = '';
  function partSheetHTML(room, part) {
    const inToday = !!todayItemFor(part.id, part.title);
    return '<div class="part" data-partsheet="' + esc(part.id) + '">' +
      '<div class="partact">' +
        '<button type="button" class="todayaddbig' + (inToday ? ' is-in' : '') + '" data-snsadd="' + esc(part.id) + '" aria-pressed="' + inToday + '">' +
          (inToday ? '✓ 오늘 할 일 담김' : '＋ 오늘 할 일에 추가') + '</button>' +
        '<p class="partactmsg" id="partSheetMsg" role="status" hidden></p>' +
      '</div>' +
      ((part.meta || []).length ? '<p class="meta-line pmeta">' + esc(part.meta.join(' · ')) + '</p>' : '') +
      (part.desc ? '<p class="pdesc">' + esc(part.desc) + '</p>' : '') +
      partInnerHTML(room, part) +
      '</div>';
  }
  function openPartSheet(partId) {
    const room = snsRoom();
    const part = room ? room.parts.filter((p) => p.id === partId)[0] : null;
    if (!part) return;
    partSheetId = partId;
    const t = $('#partSheetTitle');
    if (t) t.textContent = part.title;
    const sub = $('#partSheetSub');
    if (sub) sub.textContent = 'SNS · ' + partSummary(part);
    const body = $('#partSheetBody');
    if (body) { body.innerHTML = partSheetHTML(room, part); body.scrollTop = 0; }
    const el = $('#partSheet');
    if (el) el.hidden = false;
    document.body.classList.add('sheet-open');
  }
  function closePartSheet() {
    const el = $('#partSheet');
    partSheetId = '';
    if (el) el.hidden = true;
    if (!document.querySelector('.gsheet:not([hidden])')) document.body.classList.remove('sheet-open');
    renderSnsRoom();
  }


  /* ══ SNS 방 — 블로그 글 주제 & SEO·AEO 원고함 ══ */
  const BLOGS = (D.blogs && Array.isArray(D.blogs.topics)) ? D.blogs : { topics: [], aeree: {}, info: {} };
  const BLOG_PRIMARY = ['aeree', 'info'];
  const BLOG_CUSTOM_KEY = 'blogTopics';
  const BLOG_DRAFT_KEY = 'blogDrafts';
  const BLOG_TAB_KEY = 'blogTab';
  let blogTab = readRaw(BLOG_TAB_KEY, '') === 'info' ? 'info' : 'aeree';
  let blogOpenId = '';
  let blogMsgTimer = null;

  function blogInfo(id) {
    if (id === 'info') return Object.assign({ name: '정보글 블로그', tag: 'SEO · AEO', desc: '검색으로 찾아오는 정보 글' }, BLOGS.info || {});
    return Object.assign({ name: '애리블로그', tag: '체험단 · 리뷰', desc: '직접 가보고 써본 것만 · 사진 넉넉히' }, BLOGS.aeree || {});
  }
  function blogDefaultLayout() {
    return [
      { k: '도입', d: '누가, 왜 이 글을 찾는지 한 문단으로 시작' },
      { k: '사진·자료 배치', d: '첫 사진 → 핵심 장면 → 표·이미지 순서' },
      { k: '본문 소제목', d: '질문에 답하는 소제목 3~4개' },
      { k: '스펙·비교표', d: '숫자와 조건을 표로 한 번에' },
      { k: 'Q&A', d: '실제로 검색할 질문 3개에 짧게 답하기' },
      { k: '마무리', d: '한 줄 요약 + 다음에 확인할 것' }
    ];
  }
  function loadCustomTopics() {
    const v = read(BLOG_CUSTOM_KEY, null);
    return Array.isArray(v) ? v.filter((t) => t && t.id && t.title) : [];
  }
  function saveCustomTopics(list) { write(BLOG_CUSTOM_KEY, list); }

  function blogTopics(blog) {
    const base = BLOGS.topics.filter((t) => t.blog === blog);
    const custom = loadCustomTopics().filter((t) => t.blog === blog).map((t) => ({
      id: t.id, blog: t.blog, emoji: '✍️', title: t.title,
      seoTitle: t.title, keywords: [], questions: [], layout: blogDefaultLayout(),
      draft: '[도입]\\n' + t.title + ' — 제가 직접 겪은 일부터 적어 볼게요.\\n\\n[본문]\\n1) 먼저 확인한 것\\n2) 실제로 해보니\\n3) 아쉬웠던 점\\n\\n[Q&A]\\nQ. ' + t.title + '에서 제일 먼저 확인할 것은요?\\nA.\\n\\n[마무리]\\n한 줄로 정리해 볼게요.',
      custom: true
    }));
    return base.concat(custom);
  }
  function allBlogTopics() {
    return BLOGS.topics.concat(loadCustomTopics().map((t) => ({ id: t.id, blog: t.blog, title: t.title, custom: true })));
  }
  function findBlogTopic(id) {
    return blogTopics('aeree').concat(blogTopics('info')).filter((t) => t.id === id)[0] || null;
  }

  function loadBlogDrafts() {
    const v = readRaw(BLOG_DRAFT_KEY, null);
    return (v && typeof v === 'object' && !Array.isArray(v)) ? v : {};
  }
  function saveBlogDraft(id, text) {
    const d = loadBlogDrafts();
    d[id] = text;
    write(BLOG_DRAFT_KEY, d);
  }
  function blogDraftFor(t) {
    const d = loadBlogDrafts();
    return Object.prototype.hasOwnProperty.call(d, t.id) ? String(d[t.id]) : (t.draft || '');
  }

  function blogBoardHTML() {
    const info = blogInfo(blogTab);
    const list = blogTopics(blogTab);
    const rows = list.map((t, i) =>
      '<div class="btopic" role="button" tabindex="0" data-btopen="' + esc(t.id) + '" aria-label="' + esc(t.title + ' — SEO·AEO 원고함 열기') + '">' +
        '<span class="btnum" aria-hidden="true">' + (i + 1) + '</span>' +
        '<span class="bttitle">' + esc(t.title) + '</span>' +
        '<span class="btgo" aria-hidden="true">→</span>' +
        (t.custom ? '<button type="button" class="btx" data-btdel="' + esc(t.id) + '" aria-label="주제 삭제">✕</button>' : '') +
      '</div>'
    ).join('');
    return '<section class="card blogboard" aria-label="블로그 글 주제">' +
        '<div class="card-head">' +
          '<span class="icon tone-purple" aria-hidden="true">📝</span>' +
          '<div class="card-title"><h3>블로그 글 주제</h3><p>주제를 누르면 SEO·AEO 원고함이 열려요</p></div>' +
          '<span class="head-hint">' + list.length + '개</span>' +
        '</div>' +
        '<div class="blogtabs" role="tablist" aria-label="블로그 고르기">' +
          BLOG_PRIMARY.map((id) => {
            const b = blogInfo(id);
            return '<button type="button" class="btab' + (id === blogTab ? ' is-on' : '') + '" data-blogtab="' + id + '" role="tab" aria-selected="' + (id === blogTab) + '">' +
                '<b>' + esc(b.name) + '</b><span>' + esc(b.tag) + '</span></button>';
          }).join('') +
        '</div>' +
        '<p class="blogdesc">' + esc(info.desc || '') + '</p>' +
        '<div class="btopics">' + rows + '</div>' +
        '<form class="btadd" data-btadd>' +
          '<input name="title" maxlength="70" placeholder="새 글 주제 한 줄" autocomplete="off" aria-label="새 블로그 글 주제">' +
          '<button type="submit">주제 추가</button>' +
        '</form>' +
      '</section>';
  }

  function blogChips(list, cls) {
    if (!list.length) return '<p class="bgempty">아직 비어 있어요</p>';
    return '<div class="bgchips' + (cls ? ' ' + cls : '') + '">' +
      list.map((x) => '<span>' + esc(x) + '</span>').join('') + '</div>';
  }

  function blogSheetBody(t) {
    const b = blogInfo(t.blog);
    const draft = blogDraftFor(t);
    const inToday = loadMyToday(todayStr()).some((it) => it.src === 'blogtopic:' + t.id);
    return '<div class="bgwrap">' +
        '<p class="bgblog">' + esc(b.name + ' · ' + b.tag) + '</p>' +
        '<h3 class="bgtitle">' + esc(t.title) + '</h3>' +
        '<section class="bgsec">' +
          '<h4>추천 제목 <span>SEO · AEO</span></h4>' +
          '<p class="bgseo">' + esc(t.seoTitle || t.title) + '</p>' +
        '</section>' +
        '<section class="bgsec">' +
          '<h4>핵심 키워드</h4>' + blogChips(t.keywords || []) +
          '<h4 class="bgsub">AEO 질문형</h4>' + blogChips(t.questions || [], 'is-q') +
        '</section>' +
        '<section class="bgsec">' +
          '<h4>블로그 레이아웃 가이드</h4>' +
          '<ol class="bglayout">' + (t.layout || []).map((s) =>
            '<li><b>' + esc(s.k) + '</b><span>' + esc(s.d) + '</span></li>').join('') + '</ol>' +
        '</section>' +
        '<section class="bgsec">' +
          '<h4>초안 원고 <span class="bgedit">고쳐 쓸 수 있어요</span></h4>' +
          '<textarea class="bgdraft" id="blogDraft" maxlength="20000" aria-label="초안 원고">' + esc(draft) + '</textarea>' +
          '<div class="bgactions">' +
            '<button type="button" class="bgcopy" data-bgcopy>원고 복사</button>' +
            '<button type="button" class="bgtoday' + (inToday ? ' is-in' : '') + '" data-bgtoday="' + esc(t.id) + '" aria-pressed="' + inToday + '">' + (inToday ? '✓ 오늘 할 일 담김' : '＋ 오늘 할 일') + '</button>' +
          '</div>' +
          '<p class="bgmsg" id="bgMsg" role="status" hidden></p>' +
        '</section>' +
      '</div>';
  }

  function openBlogSheet(id) {
    const t = findBlogTopic(id);
    if (!t) return;
    blogOpenId = id;
    const sheet = $('#blogSheet');
    const body = $('#blogSheetBody');
    const title = $('#blogSheetTitle');
    const sub = $('#blogSheetSub');
    if (title) title.textContent = '원고함';
    if (sub) sub.textContent = blogInfo(t.blog).name + ' · ' + blogInfo(t.blog).tag;
    if (body) { body.innerHTML = blogSheetBody(t); body.scrollTop = 0; }
    if (sheet) sheet.hidden = false;
    document.body.classList.add('sheet-open');
  }
  function closeBlogSheet() {
    const sheet = $('#blogSheet');
    const draftEl = $('#blogDraft');
    if (draftEl && blogOpenId) saveBlogDraft(blogOpenId, draftEl.value);
    blogOpenId = '';
    if (sheet) sheet.hidden = true;
    if (!document.querySelector('.gsheet:not([hidden])')) document.body.classList.remove('sheet-open');
  }
  function renderBlogSheet() {
    if (!blogOpenId) return;
    const t = findBlogTopic(blogOpenId);
    const body = $('#blogSheetBody');
    if (t && body) { body.innerHTML = blogSheetBody(t); body.scrollTop = 0; }
  }
  function renderBlogBoard() {
    const host = $('#tab-sns');
    if (!host) return;
    const board = host.querySelector('.blogboard');
    if (board) board.outerHTML = blogBoardHTML();
  }
  function blogToast(text, warn) {
    const p = $('#bgMsg');
    if (!p) return;
    p.textContent = text;
    p.classList.toggle('is-warn', !!warn);
    p.hidden = false;
    clearTimeout(blogMsgTimer);
    blogMsgTimer = setTimeout(() => { if (p) p.hidden = true; }, 2600);
  }
  function copyBlogDraft() {
    const el = $('#blogDraft');
    if (!el) return;
    const text = el.value;
    const finish = (ok) => {
      if (ok) blogToast('원고를 복사했어요 — 네이버 블로그에 붙여 넣으세요');
      else blogToast('복사가 안 됐어요. 원고를 길게 눌러 직접 복사해 주세요.', true);
    };
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(text).then(() => finish(true)).catch(() => finish(copyFallback(text)));
    } else {
      finish(copyFallback(text));
    }
  }
  function copyFallback(text) {
    try {
      const ta = document.createElement('textarea');
      ta.value = text;
      ta.style.position = 'fixed';
      ta.style.opacity = '0';
      document.body.appendChild(ta);
      ta.select();
      const ok = document.execCommand('copy');
      document.body.removeChild(ta);
      return ok;
    } catch (e) { return false; }
  }
  function toggleBlogToday(id) {
    const t = findBlogTopic(id);
    if (!t) return;
    const d = todayStr();
    const src = 'blogtopic:' + id;
    const items = loadMyToday(d);
    const hit = items.filter((it) => it.src === src)[0];
    if (hit) saveMyToday(d, items.filter((it) => it.id !== hit.id));
    else saveMyToday(d, [{ id: uid(), text: '블로그 원고: ' + t.title, done: false, src: src }].concat(items));
    refreshTodayAll();
    const btn = $('[data-bgtoday="' + id + '"]');
    if (btn) {
      btn.textContent = hit ? '＋ 오늘 할 일' : '✓ 오늘 할 일 담김';
      btn.classList.toggle('is-in', !hit);
      btn.setAttribute('aria-pressed', String(!hit));
    }
    blogToast(hit ? '오늘 할 일에서 뺐어요' : '오늘 할 일에 담았어요 — 홈 왼쪽 메모지에 보여요');
  }

  /* 블로그 보드 · 원고함 조작 */
  document.addEventListener('click', (e) => {
    const bt = e.target.closest('[data-blogtab]');
    if (bt) {
      blogTab = bt.dataset.blogtab === 'info' ? 'info' : 'aeree';
      write(BLOG_TAB_KEY, blogTab);
      renderBlogBoard();
      return;
    }
    const del = e.target.closest('[data-btdel]');
    if (del) {
      e.stopPropagation();
      const id = del.dataset.btdel;
      const t = loadCustomTopics().filter((x) => x.id === id)[0];
      if (!t) return;
      if (!window.confirm('이 주제를 지울까요?')) return;
      saveCustomTopics(loadCustomTopics().filter((x) => x.id !== id));
      renderBlogBoard();
      return;
    }
    const open = e.target.closest('[data-btopen]');
    if (open) { openBlogSheet(open.dataset.btopen); return; }
    if (e.target.closest('[data-blogsheetclose]')) { closeBlogSheet(); return; }
    if (e.target.id === 'blogSheet') { closeBlogSheet(); return; }
    if (e.target.closest('[data-bgcopy]')) { copyBlogDraft(); return; }
    const todayBtn = e.target.closest('[data-bgtoday]');
    if (todayBtn) { toggleBlogToday(todayBtn.dataset.bgtoday); return; }
  });

  document.addEventListener('submit', (e) => {
    if (!e.target.matches('[data-btadd]')) return;
    e.preventDefault();
    const input = e.target.querySelector('[name="title"]');
    const text = input ? input.value.trim() : '';
    if (!text) { if (input) input.focus(); return; }
    const list = loadCustomTopics();
    list.push({ id: 'bt-c' + uid(), blog: blogTab, title: text });
    saveCustomTopics(list);
    if (input) input.value = '';
    renderBlogBoard();
  });

  document.addEventListener('input', (e) => {
    if (e.target.classList && e.target.classList.contains('bgdraft') && blogOpenId) {
      saveBlogDraft(blogOpenId, e.target.value);
    }
  });

  function roomHTML(room) {
    const head =
      '<div class="backrow"><button type="button" class="backbtn" data-goto="office">← 홈</button><span class="backtitle">' + esc(room.name) + '</span></div>' +
      '<div class="roomhead">' +
        '<span class="ricon tone-' + room.tone + '">' + room.emoji + '</span>' +
        '<div class="rtext"><h2>' + esc(room.name) + '</h2></div>' +
      '</div>';
    if (room.tiles) return head + snsGridHTML(room);
    if (room.id === 'faith') return head + faithRoomHTML();
    return head + room.parts.map((p) => partHTML(room, p)).join('');
  }


  /* ══ 신앙·마인드 방 — 오늘의 성경 · 묵상노트 · 감사기록 ══ */
  const FAITH = (D.faith && Array.isArray(D.faith.days)) ? D.faith : { days: [], plan: {} };
  const FAITH_STATE_KEY = 'faith';
  const FAITH_RECS_KEY = 'faithRecords';
  const FAITH_MIG_KEY = 'mig.faith.prayer';
  let faithTab = 'today';
  let faithEditId = '';
  let faithFlash = '';
  let faithFlashWarn = false;

  function faithDays() { return FAITH.days || []; }

  function loadFaithState() {
    const raw = readRaw(FAITH_STATE_KEY, null);
    const st = (raw && typeof raw === 'object' && !Array.isArray(raw)) ? raw : {};
    const days = faithDays();
    let n = Number(st.day) || 1;
    if (n < 1) n = 1;
    if (days.length && n > days.length) n = days.length;
    const done = (st.done && typeof st.done === 'object' && !Array.isArray(st.done)) ? st.done : {};
    return { day: n, done: done, lastOpen: st.lastOpen || '' };
  }
  function saveFaithState(st) { write(FAITH_STATE_KEY, st); }

  /* 지금 볼 편 — 날짜가 바뀌었고 그 편을 다 읽었으면 다음 장으로 넘어간다 */
  function faithToday() {
    const days = faithDays();
    if (!days.length) return null;
    const st = loadFaithState();
    const today = todayStr();
    let n = st.day;
    if (st.lastOpen && st.lastOpen !== today && st.done[n] && st.done[n] !== today && n < days.length) n += 1;
    if (st.lastOpen !== today || st.day !== n) {
      st.day = n;
      st.lastOpen = today;
      saveFaithState(st);
    }
    const readCount = days.filter((d) => !!st.done[d.day]).length;
    return { n: n, day: days[n - 1], st: st, total: days.length, readCount: readCount, readToday: st.done[n] === today };
  }

  /* 홈 방 카드에 보이는 한 줄 요약 */
  function faithCardInfo() {
    const t = faithToday();
    if (!t) return { badge: '', lines: ['성경 묵상 · 감사 기록'] };
    return {
      badge: 'Day ' + t.n,
      lines: [t.day.book + ' ' + t.day.chapter + '장 · ' + t.day.title, t.readCount ? '묵상 · 감사 · ' + t.readCount + '일 읽음' : '묵상 · 감사 기록']
    };
  }

  function loadFaithRecords() {
    let recs = read(FAITH_RECS_KEY, null);
    if (!Array.isArray(recs)) recs = [];
    /* 예전 '감사 · 기도 메모' 목록에 적어 둔 내용은 감사기록으로 옮겨 둔다 (한 번만) */
    if (!readRaw(FAITH_MIG_KEY, false)) {
      const old = readRaw('list.faith-prayer', null);
      if (Array.isArray(old) && old.length) {
        old.forEach((it) => {
          const text = it && typeof it.text === 'string' ? it.text.trim() : '';
          if (!text) return;
          recs.push({ id: uid(), ts: Date.now(), date: todayStr(), day: 0, label: '감사·기도 메모', med: '', gra: text });
        });
        write(FAITH_RECS_KEY, recs);
      }
      write(FAITH_MIG_KEY, true);
    }
    return recs;
  }
  function saveFaithRecords(recs) { write(FAITH_RECS_KEY, recs); }

  function faithDayLabel(t) {
    return 'Day ' + t.n + ' · ' + t.day.book + ' ' + t.day.chapter + '장';
  }

  function faithTodayHTML(t) {
    const d = t.day;
    const prevOff = t.n <= 1;
    const nextOff = t.n >= t.total;
    return '<article class="card faithcard" aria-label="오늘의 성경">' +
        '<div class="fmeta">' +
          '<span class="fdaychip">DAY ' + t.n + '</span>' +
          '<span class="fref">' + esc(d.book + ' ' + d.chapter + '장') + '</span>' +
          '<span class="fpos">' + t.n + ' / ' + t.total + '</span>' +
        '</div>' +
        '<h3 class="ftitle">' + esc(d.title) + '</h3>' +
        '<div class="fsummary">' + (d.summary || []).map((x) => '<p>' + esc(x) + '</p>').join('') + '</div>' +
        '<blockquote class="fverse">' +
          '<p>' + esc(d.verse.text) + '</p>' +
          '<cite>' + esc(d.verse.ref) + '</cite>' +
        '</blockquote>' +
        '<div class="fprayer">' +
          '<span class="fprayer-k"><i aria-hidden="true"></i>기도제목</span>' +
          '<p>' + esc(d.prayer) + '</p>' +
        '</div>' +
        '<div class="fnav">' +
          '<button type="button" class="fnavbtn" data-faithnav="-1"' + (prevOff ? ' disabled' : '') + ' aria-label="이전 편 보기">← 이전</button>' +
          '<button type="button" class="fdone' + (t.readToday ? ' is-on' : '') + '" data-faithdone aria-pressed="' + t.readToday + '" aria-label="' + (t.readToday ? '오늘 읽음 취소' : '오늘 읽음으로 표시') + '">' + (t.readToday ? '✓ 읽음' : '오늘 읽음') + '</button>' +
          '<button type="button" class="fnavbtn" data-faithnav="1"' + (nextOff ? ' disabled' : '') + ' aria-label="다음 편 보기">다음 →</button>' +
        '</div>' +
        (nextOff ? '<p class="fend">창세기 31장까지예요. 다음 편은 이어서 올려 둘게요.</p>' : '') +
      '</article>';
  }

  function faithFormHTML(t) {
    if (!t) return '';
    const msg = faithFlash
      ? '<p class="fmsg' + (faithFlashWarn ? ' is-warn' : '') + '" id="faithMsg" role="status">' + esc(faithFlash) + '</p>'
      : '';
    return '<article class="card fformcard" aria-label="묵상노트와 감사기록">' +
        '<form class="fform" data-faithform novalidate>' +
          '<label class="fflabel" for="faithMed"><span class="fdot fdot-med" aria-hidden="true"></span>내 묵상노트</label>' +
          '<textarea id="faithMed" name="med" rows="3" maxlength="2000" placeholder="오늘 말씀에서 마음에 남은 것"></textarea>' +
          '<label class="fflabel" for="faithGra"><span class="fdot fdot-gra" aria-hidden="true"></span>오늘의 감사</label>' +
          '<textarea id="faithGra" name="gra" rows="3" maxlength="2000" placeholder="오늘 감사한 것 한두 가지"></textarea>' +
          '<div class="fformfoot">' +
            '<span class="fhint">' + esc(faithDayLabel(t) + ' · ' + niceDate(todayStr()) + '로 저장돼요') + '</span>' +
            '<button type="submit">저장</button>' +
          '</div>' +
          msg +
        '</form>' +
      '</article>';
  }

  function faithRecHTML(r) {
    const editing = faithEditId === r.id;
    const when = r.date ? niceDate(r.date) : '';
    let body;
    if (editing) {
      body = '<div class="frec-edit">' +
          '<textarea rows="3" maxlength="2000" data-faithfield="med" aria-label="묵상노트 수정" placeholder="묵상노트">' + esc(r.med || '') + '</textarea>' +
          '<textarea rows="3" maxlength="2000" data-faithfield="gra" aria-label="감사기록 수정" placeholder="감사기록">' + esc(r.gra || '') + '</textarea>' +
          '<div class="frec-actions">' +
            '<button type="button" class="fcancel" data-faithcanceledit>취소</button>' +
            '<button type="button" class="fsave" data-faithsaveedit="' + esc(r.id) + '">저장</button>' +
          '</div>' +
        '</div>';
    } else {
      body = '<div class="frec-body">' +
          (r.med ? '<p class="frec-line frec-med"><b>묵상</b>' + esc(r.med).replace(/\n/g, '<br>') + '</p>' : '') +
          (r.gra ? '<p class="frec-line frec-gra"><b>감사</b>' + esc(r.gra).replace(/\n/g, '<br>') + '</p>' : '') +
        '</div>' +
        '<div class="frec-foot">' +
          '<button type="button" data-faithedit="' + esc(r.id) + '" aria-label="이 기록 수정">수정</button>' +
          '<button type="button" class="frec-del" data-faithdel="' + esc(r.id) + '" aria-label="이 기록 삭제">삭제</button>' +
        '</div>';
    }
    return '<article class="card frec" data-recid="' + esc(r.id) + '">' +
        '<header class="frec-head">' +
          '<span class="frec-day">' + esc(r.label || '기록') + '</span>' +
          (when ? '<time>' + esc(when) + '</time>' : '') +
        '</header>' +
        body +
      '</article>';
  }

  function faithRecordsHTML(recs) {
    if (!recs.length) {
      return '<article class="card femptycard">' +
          '<p class="fempty">아직 쌓인 기록이 없어요.<br>오늘 말씀을 읽고 묵상과 감사를 적으면<br>여기에 차곡차곡 쌓여요.</p>' +
          '<button type="button" class="flink" data-faithtab="today">오늘 말씀으로 가기 →</button>' +
        '</article>';
    }
    const sorted = recs.slice().sort((a, b) => (Number(b.ts) || 0) - (Number(a.ts) || 0));
    return '<div class="frecs">' + sorted.map(faithRecHTML).join('') + '</div>';
  }

  function faithRoomHTML() {
    const t = faithToday();
    const recs = loadFaithRecords();
    const body = t
      ? faithTodayHTML(t) + faithFormHTML(t)
      : '<article class="card femptycard"><p class="fempty">성경 묵상 데이터를 불러오지 못했어요.</p></article>';
    return '<div class="faithtabs" role="tablist" aria-label="신앙·마인드 보기">' +
        '<button type="button" class="ftab' + (faithTab === 'today' ? ' is-on' : '') + '" data-faithtab="today" role="tab" aria-selected="' + (faithTab === 'today') + '">오늘 말씀</button>' +
        '<button type="button" class="ftab' + (faithTab === 'records' ? ' is-on' : '') + '" data-faithtab="records" role="tab" aria-selected="' + (faithTab === 'records') + '">쌓인 기록' +
          (recs.length ? '<span class="ftab-n">' + recs.length + '</span>' : '') +
        '</button>' +
      '</div>' +
      '<div class="faithpanel" id="faithTodayPanel"' + (faithTab === 'today' ? '' : ' hidden') + '>' + body + '</div>' +
      '<div class="faithpanel" id="faithRecPanel"' + (faithTab === 'records' ? '' : ' hidden') + '>' + faithRecordsHTML(recs) + '</div>';
  }

  function renderFaithRoom() {
    const sec = $('#tab-faith');
    if (!sec) return;
    const room = D.rooms.filter((r) => r.id === 'faith')[0];
    if (room) sec.innerHTML = roomHTML(room);
  }

  function faithSaveForm(form) {
    const medEl = form.querySelector('[name="med"]');
    const graEl = form.querySelector('[name="gra"]');
    const med = medEl ? medEl.value.trim() : '';
    const gra = graEl ? graEl.value.trim() : '';
    if (!med && !gra) {
      faithFlash = '묵상이나 감사 중 하나는 적어 주세요.';
      faithFlashWarn = true;
      const box = $('#faithMsg');
      if (box) { box.textContent = faithFlash; box.classList.add('is-warn'); box.hidden = false; }
      if (medEl) medEl.focus();
      return;
    }
    const t = faithToday();
    if (!t) return;
    const recs = loadFaithRecords();
    recs.push({
      id: uid(), ts: Date.now(), date: todayStr(), day: t.n,
      label: faithDayLabel(t), med: med, gra: gra
    });
    saveFaithRecords(recs);
    /* 적었다면 오늘 편은 읽은 것으로 표시 — 다음 날 다음 장으로 넘어갈 수 있게 */
    const st = loadFaithState();
    st.done[t.n] = todayStr();
    saveFaithState(st);
    faithFlash = '저장했어요 · 쌓인 기록 ' + recs.length;
    faithFlashWarn = false;
    renderFaithRoom();
    renderHome();
  }

  function faithSaveEdit(id, card) {
    const medEl = card && card.querySelector('[data-faithfield="med"]');
    const graEl = card && card.querySelector('[data-faithfield="gra"]');
    const med = medEl ? medEl.value.trim() : '';
    const gra = graEl ? graEl.value.trim() : '';
    if (!med && !gra) { if (medEl) medEl.focus(); return; }
    saveFaithRecords(loadFaithRecords().map((r) => r.id === id ? Object.assign({}, r, { med: med, gra: gra }) : r));
    faithEditId = '';
    faithFlash = '';
    renderFaithRoom();
  }


  /* 신앙·마인드 방 조작 */
  document.addEventListener('click', (e) => {
    const tabBtn = e.target.closest('[data-faithtab]');
    if (tabBtn) {
      faithTab = tabBtn.dataset.faithtab === 'records' ? 'records' : 'today';
      faithEditId = '';
      faithFlash = '';
      renderFaithRoom();
      return;
    }
    const nav = e.target.closest('[data-faithnav]');
    if (nav) {
      const days = faithDays();
      if (!days.length) return;
      const st = loadFaithState();
      const n = Math.min(Math.max(st.day + (Number(nav.dataset.faithnav) || 0), 1), days.length);
      if (n === st.day) return;
      st.day = n;
      st.lastOpen = todayStr();
      saveFaithState(st);
      faithFlash = '';
      renderFaithRoom();
      renderHome();
      return;
    }
    if (e.target.closest('[data-faithdone]')) {
      const st = loadFaithState();
      const today = todayStr();
      if (st.done[st.day] === today) delete st.done[st.day];
      else st.done[st.day] = today;
      saveFaithState(st);
      faithFlash = '';
      renderFaithRoom();
      renderHome();
      return;
    }
    const ed = e.target.closest('[data-faithedit]');
    if (ed) {
      faithEditId = ed.dataset.faithedit;
      faithFlash = '';
      renderFaithRoom();
      const box = $('.frec[data-recid="' + faithEditId + '"] [data-faithfield="med"]');
      if (box) box.focus();
      return;
    }
    if (e.target.closest('[data-faithcanceledit]')) {
      faithEditId = '';
      renderFaithRoom();
      return;
    }
    const sv = e.target.closest('[data-faithsaveedit]');
    if (sv) {
      faithSaveEdit(sv.dataset.faithsaveedit, sv.closest('.frec'));
      return;
    }
    const del = e.target.closest('[data-faithdel]');
    if (del) {
      if (!window.confirm('이 기록을 지울까요? 되돌릴 수 없어요.')) return;
      saveFaithRecords(loadFaithRecords().filter((r) => r.id !== del.dataset.faithdel));
      faithEditId = '';
      faithFlash = '';
      renderFaithRoom();
      return;
    }
  });

  document.addEventListener('submit', (e) => {
    if (e.target.matches('[data-faithform]')) {
      e.preventDefault();
      faithSaveForm(e.target);
    }
  });

  /* ── 검색 ── */
  function buildIndex() {
    const idx = [];
    D.rooms.forEach((room) => {
      room.parts.forEach((part) => {
        idx.push({ tab: room.id, part: room.id + '-' + part.id, where: room.name + ' · ' + part.title, text: part.title + ' ' + (part.desc || ''), kind: '카드' });
        if (part.list) loadList(part.list.id).forEach((it) => idx.push({ tab: room.id, part: room.id + '-' + part.id, where: room.name + ' · ' + part.title, text: it.text, kind: '메모' }));
        if (part.statusList) loadStatus(part.statusList.id).forEach((it) => idx.push({ tab: room.id, part: room.id + '-' + part.id, where: room.name + ' · ' + part.title, text: it.text, kind: '블로그' }));
        if (part.books) part.books.forEach((b) => idx.push({ tab: room.id, part: room.id + '-' + part.id, where: room.name + ' · 관심도서', text: b, kind: '도서' }));
        if (part.scenes) part.scenes.forEach((s) => idx.push({ tab: room.id, part: room.id + '-' + part.id, where: room.name + ' · ' + part.title, text: s.t + ' ' + s.act + ' ' + (s.cap || '') + ' ' + (s.note || ''), kind: '대본' }));
        if (part.facts) part.facts.forEach((g) => (g.rows || []).forEach((r) => idx.push({ tab: room.id, part: room.id + '-' + part.id, where: room.name + ' · ' + part.title, text: r[0] + ' ' + r[1], kind: '정보' })));
        (part.meta || []).forEach((m) => idx.push({ tab: room.id, part: room.id + '-' + part.id, where: room.name + ' · ' + part.title, text: m, kind: '정보' }));
      });
    });
    allBlogTopics().forEach((t) => {
      const full = findBlogTopic(t.id);
      idx.push({ tab: 'sns', part: '', where: 'SNS · 블로그 글 주제', text: t.title + ' ' + (full ? (full.seoTitle || '') + ' ' + (full.keywords || []).join(' ') : ''), kind: '블로그' });
    });
    faithDays().forEach((d) => idx.push({
      tab: 'faith', part: '', where: '신앙·마인드 · 오늘 말씀',
      text: 'Day ' + d.day + ' ' + d.book + ' ' + d.chapter + '장 ' + d.title + ' ' + (d.summary || []).join(' ') + ' ' + d.verse.text,
      kind: '성경'
    }));
    loadFaithRecords().forEach((r) => idx.push({
      tab: 'faith', part: '', where: '신앙·마인드 · 쌓인 기록',
      text: (r.label || '') + ' ' + (r.med || '') + ' ' + (r.gra || ''),
      kind: '묵상'
    }));
    loadSchedule('schedule').forEach((it) => idx.push({ tab: 'schedule', part: 'schedCard', where: '다가오는 일정', text: it.text + ' ' + (it.note || '') + ' ' + (it.when || ''), kind: '일정' }));
    loadSchedule('routine').forEach((it) => idx.push({ tab: 'office', part: 'rtHomeCard', where: '홈 · 일일 루틴', text: it.text + ' ' + (it.note || '') + ' ' + (it.when || ''), kind: '루틴' }));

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
    if (tabId === 'schedule') fitCalLabels();
    /* 검색 결과로 일정 카드에 바로 올 때는 전체 목록을 펼쳐 둔다 */
    if (tabId === 'schedule' && partKey === 'schedCard' && !schedAllOpen) {
      schedAllOpen = true;
      renderSched();
    }
    if (partKey) {
      /* SNS 건은 카드 대신 상세 시트로 바로 */
      if (tabId === SNS_ROOM_ID && partKey.indexOf(SNS_ROOM_ID + '-') === 0) {
        openPartSheet(partKey.slice(SNS_ROOM_ID.length + 1));
        return;
      }
      const el = document.getElementById(partKey);
      if (el) {
        setTimeout(() => {
          /* 카드가 화면보다 길면 위쪽부터 보여준다(카드 제목이 잘리지 않게) */
          const tall = el.getBoundingClientRect().height > window.innerHeight * 0.7;
          el.scrollIntoView({ block: tall ? 'start' : 'center', behavior: 'smooth' });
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
    /* SNS 건 타일 — 누르면 상세 시트, 순서 편집 중에는 화살표만 */
    const snsMove = e.target.closest('[data-snsmove]');
    if (snsMove) {
      moveSnsPart(snsMove.dataset.snsid, Number(snsMove.dataset.snsmove) || 0);
      return;
    }
    if (e.target.closest('[data-snsedit]')) {
      snsEditing = !snsEditing;
      renderSnsRoom();
      return;
    }
    const snsAdd = e.target.closest('[data-snsadd]');
    if (snsAdd) { toggleTodayFromPart(snsAdd.dataset.snsadd); return; }
    const snsTile = e.target.closest('[data-snsopen]');
    if (snsTile) {
      if (snsEditing) return;
      openPartSheet(snsTile.dataset.snsopen);
      return;
    }
    if (e.target.closest('[data-partsheetclose]')) { closePartSheet(); return; }
    if (e.target.id === 'partSheet') { closePartSheet(); return; }

    /* 배너 왼쪽 블루 메모지 — 누르면 오늘 할 일 시트가 바로 열린다 */
    if (e.target.closest('#heroToday')) { openTodaySheet(); return; }
    /* 오늘 할 일 시트 */
    if (e.target.closest('[data-todaysheetclose]')) { closeTodaySheet(); return; }
    if (e.target.id === 'todaySheet') { closeTodaySheet(); return; }
    if (e.target.closest('[data-todayadd]')) { submitTodayAdd(); return; }
    /* 어제 못한 일 불러오기 — 펼치기 · 고르기 · 전체 · 오늘로 추가 · 닫기 */
    const carryOpenBtn = e.target.closest('[data-carryopen]');
    if (carryOpenBtn) {
      const sc = carryOpenBtn.dataset.carryopen;
      if (carryOpen && carryScope === sc) { carryOpen = false; carryScope = ''; }
      else { carryOpen = true; carryScope = sc; carrySel = {}; }
      refreshTodayAll();
      if (carryOpen) scrollNearest(sc === 'sheet' ? '#todaySheetBody .carrypick' : '#todoTodayBody .carrypick');
      return;
    }
    const carryPick = e.target.closest('[data-carrysel]');
    if (carryPick) {
      const k = carryPick.dataset.carrysel;
      if (carrySel[k]) delete carrySel[k]; else carrySel[k] = true;
      refreshTodayAll();
      return;
    }
    if (e.target.closest('[data-carryall]')) {
      const cands = carryCandidates();
      const allOn = cands.every((c) => carrySel[c.key]);
      carrySel = {};
      if (!allOn) cands.forEach((c) => { carrySel[c.key] = true; });
      refreshTodayAll();
      return;
    }
    if (e.target.closest('[data-carryadd]')) { carryImport(); return; }
    if (e.target.closest('[data-carryclose]')) { carryOpen = false; carryScope = ''; carrySel = {}; refreshTodayAll(); return; }
    /* 이번 달 TO-DO에서 골라 담기 */
    if (e.target.closest('[data-todopickopen]')) { todoPickOpen = true; renderTodaySheet(); scrollNearest('#todaySheetBody .todopickwrap'); return; }
    if (e.target.closest('[data-todopickclose]')) { todoPickOpen = false; renderTodaySheet(); return; }
    const todotodayBtn = e.target.closest('[data-todotoday]');
    if (todotodayBtn) {
      const added = addTodoToToday(todotodayBtn.dataset.todotoday);
      renderTodo();
      renderTodaySheet();
      if (added && todaySheetOpen) todayNoteFlash('오늘 할 일에 담았어요 — 왼쪽 메모지에 바로 보여요');
      return;
    }
    if (e.target.closest('[data-todayorder]')) { todayOrdering = !todayOrdering; todayEditingId = ''; refreshTodayAll(); return; }
    const myMov = e.target.closest('[data-todaymove]');
    if (myMov) {
      const k = myMov.dataset.todaykey || ('m:' + myMov.dataset.todayid);
      moveTodayEntry(k, Number(myMov.dataset.todaymove) || 0);
      return;
    }
    const myCk = e.target.closest('[data-todayck]');
    if (myCk) { todayToggle(myCk.dataset.todayck); return; }    const myDel = e.target.closest('[data-todaydel]');
    if (myDel) { todayDelete(myDel.dataset.todaydel); return; }
    const myEd = e.target.closest('[data-todayedit]');
    if (myEd) { todayStartEdit(myEd.dataset.todayedit, myEd.closest('[data-todaywrap]')); return; }
    const mySave = e.target.closest('[data-todaysaveedit]');
    if (mySave) {
      const row = mySave.closest('.row');
      submitTodayEdit(mySave.dataset.todaysaveedit, row && row.querySelector('.todayeditinput'));
      return;
    }
    if (e.target.closest('[data-todaycanceledit]')) { todayCancelEdit(); return; }
    const mySchedCk = e.target.closest('[data-todayschedck]');
    if (mySchedCk) { todayScheduleToggle(mySchedCk.dataset.todayschedck); return; }
    const myRtCk = e.target.closest('[data-todayrtck]');
    if (myRtCk) { todayRoutineToggle(myRtCk.dataset.todayrtck); return; }
    /* 상단 헤더(고봉이 아이콘 · 고봉이 집무실) — 어느 탭에서든 홈 첫 화면으로 */
    if (e.target.closest('#brandHome')) {
      e.preventDefault();
      navigate('office');
      window.scrollTo({ top: 0, behavior: 'smooth' });
      return;
    }
    /* 방 카드 순서 편집 */
    if (e.target.closest('#roomOrderBtn')) {
      roomEditing = !roomEditing;
      renderHome();
      if (roomEditing) pulseWiggle();
      return;
    }
    const rk = e.target.closest('[data-rk]');
    if (rk && rk.closest('#roomGrid')) {
      reorderRoom(rk.dataset.rid, Number(rk.dataset.rk));
      return;
    }

    if (e.target.closest('[data-schedall]')) {
      schedAllOpen = !schedAllOpen;
      renderSched();
      return;
    }

    const calStep = e.target.closest('[data-calstep]');
    if (calStep) {
      calStepMonth(Number(calStep.dataset.calstep) || 1);
      return;
    }
    const calDate = e.target.closest('[data-caldate]');
    if (calDate) {
      /* 방금 달력을 스와이프했다면 날짜 탭으로 치지 않는다 */
      if (Date.now() - calSwipeBlockAt < 400) return;
      schedCalSel = calDate.dataset.caldate;
      renderSchedCal();
      openCalDaySheet(schedCalSel);
      return;
    }

    /* 달력 날짜 시트 */
    if (e.target.closest('[data-caldayclose]')) { closeCalDaySheet(); return; }
    if (e.target.id === 'calDaySheet') { closeCalDaySheet(); return; }
    if (e.target.closest('[data-caldayadd]')) { submitCalDayAdd(); return; }
    const calDayCol = e.target.closest('[data-caldaycol]');
    if (calDayCol && calDayOpen) {
      calDayDraft.color = calDayCol.dataset.caldaycol || '';
      const row = calDayCol.closest('.caldaycolrow');
      if (row) $$('.rtcol', row).forEach((b) => {
        const on = b.dataset.caldaycol === calDayDraft.color;
        b.classList.toggle('is-on', on);
        b.setAttribute('aria-pressed', String(on));
      });
      const none = row && row.querySelector('.schedcolnone');
      if (none) {
        none.classList.toggle('is-on', !calDayDraft.color);
        none.setAttribute('aria-pressed', String(!calDayDraft.color));
      }
      return;
    }

    /* 일정 편집·추가 시트 */
    const schedEditBtn = e.target.closest('[data-schededit]');
    if (schedEditBtn) {
      if (calDayOpen) { calDayBackTo = calDayDate; closeCalDaySheet(); }
      openSchedSheet(schedEditBtn.dataset.schededit);
      return;
    }
    const schedAddBtn = e.target.closest('[data-schedaddopen]');
    if (schedAddBtn) { openSchedSheet('', schedAddBtn.dataset.schedaddopen || schedCalSel); return; }
    if (e.target.closest('[data-schedsheetclose]')) { closeSchedSheet(); return; }
    if (e.target.id === 'schedSheet') { closeSchedSheet(); return; }
    const schedCol = e.target.closest('[data-schedcol]');
    if (schedCol && schedDraft) {
      schedDraft.color = schedCol.dataset.schedcol || '';
      schedSheetErr('');
      redrawSchedSheet();
      return;
    }
    if (e.target.closest('[data-scheddone]') && schedDraft) {
      schedDraft.done = !schedDraft.done;
      redrawSchedSheet();
      return;
    }
    if (e.target.closest('[data-schedsave]')) { saveSchedDraft(); return; }
    if (e.target.closest('[data-scheddel]')) { deleteSchedDraft(); return; }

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
      const host = tck.closest('.list');
      if (host) host.innerHTML = todoRows(todoMonth);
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
    /* 자동화 알림 — 토글 · 편집 · 복사 */
    const autoTog = e.target.closest('[data-autotoggle]');
    if (autoTog) {
      const id = autoTog.dataset.autotoggle;
      const list = loadAutomations();
      const it = list.filter((x) => x.id === id)[0];
      if (!it) return;
      it.on = !it.on;
      saveAutomations(list);
      autoCopyState = { copied: false, fallback: false };
      renderAutoCard(id);
      return;
    }
    const autoDel = e.target.closest('[data-autodel]');
    if (autoDel) {
      const id = autoDel.dataset.autodel;
      const list = loadAutomations();
      const it = list.filter((x) => x.id === id)[0];
      if (!it) return;
      it.deleted = true;
      saveAutomations(list);
      write(AUTO_DISMISS_KEY, '');
      autoCopyState = { copied: false, fallback: false };
      renderAutoCard();
      return;
    }
    const autoEd = e.target.closest('[data-autoedit]');
    if (autoEd) { openAutoSheet(autoEd.dataset.autoedit); return; }
    if (e.target.closest('[data-autosheetclose]')) { closeAutoSheet(); return; }
    if (e.target.id === 'autoSheet') { closeAutoSheet(); return; }
    const autoSeg = e.target.closest('[data-autostate]');
    if (autoSeg && autoDraft) {
      const st = autoSeg.dataset.autostate;
      if (st === 'del') {
        autoDraft.deleted = true;
      } else {
        autoDraft.deleted = false;
        autoDraft.on = st === 'on';
      }
      redrawAutoSheet();
      return;
    }
    const autoPre = e.target.closest('[data-autopreset]');
    if (autoPre && autoDraft) {
      const kind = autoPre.dataset.autopreset;
      autoDraft.days = kind === 'all' ? AUTO_ALL_DAYS.slice() : (kind === 'weekend' ? [0, 6] : [1, 2, 3, 4, 5]);
      redrawAutoSheet();
      return;
    }
    const autoDay = e.target.closest('[data-autoday]');
    if (autoDay && autoDraft) {
      const dn = Number(autoDay.dataset.autoday);
      const i = autoDraft.days.indexOf(dn);
      if (i >= 0) autoDraft.days.splice(i, 1); else autoDraft.days.push(dn);
      autoDraft.days = uniqueDays(autoDraft.days);
      redrawAutoSheet();
      return;
    }
    if (e.target.closest('[data-autosave]')) { saveAutoDraft(); return; }
    const autoCopyBtn = e.target.closest('[data-autocopy]');
    if (autoCopyBtn) { autoCopy(autoDiff()); return; }
    if (e.target.closest('[data-autorevert]')) { autoRevert(); return; }
    if (e.target.closest('[data-autobannerclose]')) {
      write(AUTO_DISMISS_KEY, autoBannerSig(autoDiff()));
      autoCopyState = { copied: false, fallback: false };
      renderAutoCard();
      return;
    }

    /* 홈 '일일 루틴' 카드의 + → 루틴 관리 화면 */
    if (e.target.closest('[data-rtmanage]')) { navigate('routine'); return; }

    /* 저장된 루틴 편집 시트 — 이름 · 요일 · 색깔 */
    const rtEditBtn = e.target.closest('[data-rtedit]');
    if (rtEditBtn) { openRtSheet(rtEditBtn.dataset.rtedit); return; }
    if (e.target.closest('[data-rtsheetclose]')) { closeRtSheet(); return; }
    if (e.target.id === 'rtSheet') { closeRtSheet(); return; }
    const rtColPick = e.target.closest('[data-rtcolpick]');
    if (rtColPick) {
      if (!rtEditDraft) return;
      rtEditDraft.color = rtColPick.dataset.rtcolpick;
      redrawRtSheet();
      return;
    }
    const rtPreset = e.target.closest('[data-rtpreset]');
    if (rtPreset) {
      if (!rtEditDraft) return;
      const v = rtPreset.dataset.rtpreset;
      rtEditDraft.days = v === 'all' ? ALL_DAYS.slice() : (v === 'weekday' ? [1, 2, 3, 4, 5] : [0, 6]);
      rtSheetErr('');
      redrawRtSheet();
      return;
    }
    const rtDay = e.target.closest('[data-rtday]');
    if (rtDay) {
      if (!rtEditDraft) return;
      const dn = Number(rtDay.dataset.rtday);
      const at = rtEditDraft.days.indexOf(dn);
      if (at >= 0) rtEditDraft.days.splice(at, 1); else rtEditDraft.days.push(dn);
      rtEditDraft.days = uniqueDays(rtEditDraft.days);
      rtSheetErr('');
      redrawRtSheet();
      return;
    }
    if (e.target.closest('[data-rtsave]')) { saveRtDraft(); return; }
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
    const rtCol = e.target.closest('[data-rtcol]');
    if (rtCol) {
      rtDraftColor = rtCol.dataset.rtcol;
      $$('#rtAddWrap .rtcol').forEach((b) => {
        const on = b.dataset.rtcol === rtDraftColor;
        b.classList.toggle('is-on', on);
        b.setAttribute('aria-pressed', String(on));
      });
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

  /* ── 방 카드 순서는 '순서 변경' 모드의 위·아래 버튼으로만 바꾼다 ──
     (아이폰 실기기에서 꾹 눌러 끌기가 동작하지 않아 길게 누르기 드래그는 뺐다) */
  document.addEventListener('contextmenu', (e) => {
    if (e.target.closest && e.target.closest('#roomGrid .rcard')) e.preventDefault();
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

  document.addEventListener('pointerdown', (e) => { calSwipeDown(e); }, { passive: true });
  document.addEventListener('pointermove', (e) => { calSwipeMove(e); }, { passive: false });
  document.addEventListener('pointerup', (e) => { calSwipeUp(e); });
  document.addEventListener('pointercancel', () => { calSwipe = null; });

  document.addEventListener('keydown', (e) => {
    if (e.key !== 'Escape') return;
    if (rtDrag) { endRtDrag(true); return; }
    if (roomEditing) { roomEditing = false; renderHome(); }
  });

  document.addEventListener('change', (e) => {
    if (e.target.matches('[data-cycsched]')) {
      const c = loadCycle();
      c.showInSchedule = !!e.target.checked;
      saveCycle(c);
      renderSched();
    }
    if (e.target.classList && e.target.classList.contains('scheddateinput') && schedDraft) {
      schedDraft.date = e.target.value || '';
      schedSheetErr('');
      updateSchedHead();
    }
    if (e.target.classList && e.target.classList.contains('autotime') && autoDraft) {
      autoDraft.time = e.target.value;
      autoSheetErr('');
    }
  });

  document.addEventListener('keydown', (e) => {
    if (e.key !== 'Enter' && e.key !== ' ') return;
    if (e.target && e.target.closest && e.target.closest('[data-snsopen]')) {
      const tile = e.target.closest('[data-snsopen]');
      e.preventDefault();
      if (!snsEditing) openPartSheet(tile.dataset.snsopen);
      return;
    }
    if (e.target && e.target.closest && e.target.closest('[data-btopen]')) {
      e.preventDefault();
      openBlogSheet(e.target.closest('[data-btopen]').dataset.btopen);
      return;
    }
    if (e.target && e.target.closest && e.target.closest('#heroToday')) {
      e.preventDefault();
      openTodaySheet();
      return;
    }
    const el = e.target && e.target.closest ? e.target.closest('[data-goto][role="button"]') : null;
    if (!el) return;
    e.preventDefault();
    navigate(el.dataset.goto, el.dataset.part || '');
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
      arr.push({ id: uid(), text: text, when: routineLabel(days, time), slot: slot, days: days, color: rtDraftColor || rtNextColor(), note: '', done: false });
      write('routine', arr);
      input.value = '';
      form.querySelector('[name="time"]').value = '';
      rtDraftColor = '';
      routineDate = todayStr();
      renderRoutine();
      renderSched();
      /* 추가 폼은 계속 열어 둔다 — 몇 개든 이어서 넣을 수 있게 */
      const wrap = $('#rtAddWrap');
      if (wrap) {
        wrap.hidden = false;
        const ni = wrap.querySelector('input[name="text"]');
        if (ni) ni.focus();
      }
      const flash = document.querySelector('#routineTodayBody .rtitem:last-child');
      if (flash) {
        flash.classList.add('is-flash');
        setTimeout(() => flash.classList.remove('is-flash'), 900);
      }
      return;
    }
    if (form.matches('[data-addtodaynow]')) {
      e.preventDefault();
      const input = form.querySelector('input[name="text"]');
      const text = input.value.trim();
      if (!text) { input.focus(); return; }
      const d = todayStr();
      const id = uid();
      saveMyToday(d, loadMyToday(d).concat([{ id: id, text: text, done: false }]));
      todayFlashId = id;
      input.value = '';
      refreshTodayAll();
      setTimeout(() => {
        if (todayFlashId === id) { todayFlashId = ''; renderTodoToday(); renderTodaySheet(); }
      }, 1200);
      const ni = $('#todoTodayBody input[name="text"]');
      if (ni) ni.focus();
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
      const input = form.querySelector('[name="text"]');
      const dateInput = form.querySelector('[name="date"]');
      const text = input.value.trim();
      if (!text) { input.focus(); return; }
      const arr = loadSchedule('schedule');
      arr.push({ id: uid(), text: text, date: dateInput.value || '', when: niceDate(dateInput.value) || '날짜 미정', note: '', tone: 'blue', done: false });
      dateInput.value = '';
      write('schedule', arr);
      input.value = '';
      renderSched();
      return;
    }
  });

  document.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' && todaySheetOpen && e.target.classList && e.target.classList.contains('todaytitle')) {
      e.preventDefault();
      submitTodayAdd();
      return;
    }
    if (e.target.classList && e.target.classList.contains('todayeditinput')) {
      if (e.key === 'Enter') {
        e.preventDefault();
        submitTodayEdit(todayEditingId, e.target);
        return;
      }
      if (e.key === 'Escape') {
        e.preventDefault();
        todayCancelEdit();
        return;
      }
    }
    if (e.key === 'Enter' && calDayOpen && e.target.classList &&
        (e.target.classList.contains('caldaytitle') || e.target.classList.contains('caldaywhen'))) {
      e.preventDefault();
      submitCalDayAdd();
      return;
    }
    if (e.key === 'Escape' && goalSheetOpen && !e.target.closest('.goaledit')) {
      e.preventDefault();
      closeGoalSheet();
    }
    if (e.key === 'Escape' && autoDraft) {
      e.preventDefault();
      closeAutoSheet();
    }
    if (e.key === 'Escape' && rtEditDraft) {
      e.preventDefault();
      closeRtSheet();
    }
    if (e.key === 'Escape' && schedDraft) {
      e.preventDefault();
      closeSchedSheet();
      return;
    }
    if (e.key === 'Escape' && calDayOpen) {
      e.preventDefault();
      closeCalDaySheet();
      return;
    }
    if (e.key === 'Escape' && todaySheetOpen) {
      e.preventDefault();
      closeTodaySheet();
      return;
    }
    if (e.key === 'Escape' && partSheetId) {
      e.preventDefault();
      closePartSheet();
      return;
    }
    if (e.key === 'Escape' && blogOpenId) {
      e.preventDefault();
      closeBlogSheet();
      return;
    }
    if (e.key === 'Escape' && snsEditing) {
      e.preventDefault();
      snsEditing = false;
      renderSnsRoom();
    }
  });

  document.addEventListener('input', (e) => {
    if (e.target.id === 'q') runSearch(e.target.value);
    if (calDayOpen && e.target.classList) {
      if (e.target.classList.contains('caldaytitle')) calDayDraft.text = e.target.value;
      if (e.target.classList.contains('caldaywhen')) calDayDraft.when = e.target.value;
    }
    if (todaySheetOpen && e.target.classList && e.target.classList.contains('todaytitle')) {
      todayDraft = e.target.value;
    }
    if (e.target.classList && e.target.classList.contains('autotime') && autoDraft) {
      autoDraft.time = e.target.value;
      autoSheetErr('');
    }
    if (e.target.classList && e.target.classList.contains('rtnameinput') && rtEditDraft) {
      rtEditDraft.text = e.target.value;
      rtSheetErr('');
      const head = document.querySelector('#rtSheetBody .autoeditname b');
      if (head) head.textContent = e.target.value || '';
    }
    if (e.target.classList && e.target.classList.contains('schedtitleinput') && schedDraft) {
      schedDraft.text = e.target.value;
      schedSheetErr('');      updateSchedHead();
    }
    if (e.target.classList && e.target.classList.contains('schedwheninput') && schedDraft) {
      schedDraft.when = e.target.value;
      schedSheetErr('');
      updateSchedHead();
    }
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
      if (!seed || it.edited) return it;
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

  /* 2026-12-01 사용자 요청 — '새소년 공연·티켓·굿즈 소식' 알림과 '새소년 새 소식 확인' 루틴을 아예 삭제.
     저장된 목록에 남아 있으면 이 두 항목만 지우고, 다른 알림·루틴 편집분은 그대로 둔다 */
  const MIG_BAND_KEY = 'mig.20261201q.bandremove';
  function migrateBandRemove() {
    let done = false;
    try { done = !!localStorage.getItem(NS + MIG_BAND_KEY); } catch (e) { done = false; }
    if (done) return;
    const dropFrom = (key, ids) => {
      let arr = null;
      try { arr = JSON.parse(localStorage.getItem(NS + key) || 'null'); } catch (e) { arr = null; }
      if (!Array.isArray(arr)) return;
      const kept = arr.filter((it) => !(it && ids.indexOf(it.id) >= 0));
      if (kept.length !== arr.length) write(key, kept);
    };
    dropFrom('automations', ['auto-band']);
    dropFrom('routine', ['rt-saesonyeon']);
    dropFrom('routineLog', ['rt-saesonyeon']);
    dropFrom('routineSkip', ['rt-saesonyeon']);
    write(MIG_BAND_KEY, true);
  }

  /* 날짜가 바뀌면 오늘 체크는 저절로 비워진다 — 화면도 새 날짜로 다시 그린다 */
  let renderedDay = todayStr();
  function checkDayChange() {
    const d = todayStr();
    if (d === renderedDay) return;
    renderedDay = d;
    renderHome();
    renderSched();
    renderRoutine();
    renderFaithRoom();
  }
  document.addEventListener('visibilitychange', () => { if (!document.hidden) checkDayChange(); });
  window.addEventListener('focus', checkDayChange);

  /* ── 시작 ── */
  function init() {
    migrate();
    migrateBandRemove();
    syncSeedRoutines();
    syncRoutineColors();
    const d = new Date();
    const live = $('#liveDate');
    if (live) live.textContent = String(d.getMonth() + 1).padStart(2, '0') + '.' + String(d.getDate()).padStart(2, '0');
    roomsHost();
    renderHome();
    renderSched();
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
