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

  /* ── 탭 ── */
  const TABS = [{ id: 'office', emoji: '▦', name: '오피스' }].concat(
    D.rooms.map((r) => ({ id: r.id, emoji: r.emoji, name: r.name }))
  );

  function renderTabs() {
    $('#tabs').innerHTML = TABS.map((t, i) =>
      '<button type="button" class="tabbtn' + (i === 0 ? ' is-on' : '') + '" data-goto="' + t.id + '">' +
        '<span class="temoji" aria-hidden="true">' + t.emoji + '</span>' + esc(t.name) +
      '</button>'
    ).join('');
  }

  function roomsHost() {
    D.rooms.forEach((room) => {
      if ($('#tab-' + room.id)) return;
      const sec = document.createElement('section');
      sec.className = 'tab';
      sec.id = 'tab-' + room.id;
      sec.setAttribute('aria-label', room.name);
      sec.innerHTML = roomHTML(room);
      $('main').appendChild(sec);
    });
  }

  /* ── 오피스 ── */
  function heroHTML() {
    const evs = loadSchedule('schedule').filter((x) => !x.done)
      .map((x) => ({ x: x, d: dayDiff(x.date) }))
      .filter((o) => o.d !== null && o.d >= 0)
      .sort((a, b) => a.d - b.d)
      .slice(0, 3);
    const chips = evs.map((o) =>
      '<span class="chip"><i class="dot tone-' + (o.x.tone || 'red') + '"></i>' +
      esc(ddLabel(o.x.date)) + ' ' + esc(o.x.short || o.x.text) + '</span>'
    ).join('');
    const tiles = D.rooms.map((r) =>
      '<button type="button" class="tile tone-' + r.tone + '" data-goto="' + r.id + '">' +
        '<span class="ticon">' + r.emoji + '</span>' +
        '<span class="tname">' + esc(r.name) + '</span>' +
        '<span class="tnum">' + r.parts.length + '</span>' +
      '</button>'
    ).join('');
    return (
      '<p class="eyebrow">WORKSPACE</p>' +
      '<h2>혜리 님, 오늘도<br><mark>제가 챙겨둘게요</mark></h2>' +
      '<p class="hero-sub">일정과 루틴은 여기 모아두고, 방은 지도에서 눌러 열어요.</p>' +
      (chips ? '<div class="chips">' + chips + '</div>' : '') +
      '<div class="tiles">' + tiles + '</div>'
    );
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

  /* 오피스 지도 위 — 4개 방 말풍선 핀 */
  function pinsHTML() {
    return D.rooms.map((r) => {
      const at = (r.map && r.map.at) || [50, 50];
      const note = String((r.map && r.map.note) || '').replace(/\{\{day\}\}/g, todayName());
      return (
        '<button type="button" class="pin tone-' + esc(r.tone) + '" style="--x:' + at[0] + '%;--y:' + at[1] + '%" data-goto="' + esc(r.id) + '" aria-label="' + esc(r.name) + ' 방 열기">' +
          '<span class="phead"><span class="pemoji" aria-hidden="true">' + r.emoji + '</span>' +
            '<span class="pname">' + esc(r.name) + '</span></span>' +
          (note ? '<span class="pnote">' + esc(note) + '</span>' : '') +
        '</button>'
      );
    }).join('');
  }

  function renderPins() {
    const map = $('#map');
    if (!map) return;
    $$('.pin', map).forEach((p) => p.parentNode.removeChild(p));
    map.insertAdjacentHTML('beforeend', pinsHTML());
  }

  /* 방마다 — 그 방의 지금 상태 한두 줄 */
  function roomBubbleHTML(room) {
    const lines = (room.bubble || []).map((t) => String(t).replace(/\{\{day\}\}/g, todayName()));
    if (!lines.length) return '';
    return faceHTML() + '<div class="btext">' + lines.map((t, i) =>
      '<p class="bline' + (i === 0 ? ' bmain' : '') + '">' + esc(t) + '</p>'
    ).join('') + '</div>';
  }

  function schedRow(it, kind) {
    const storeKey = kind === 'routine' ? 'routine' : 'schedule';
    const d = dayDiff(it.date);
    const badge = kind === 'routine'
      ? '<span class="badge tone-blue">' + esc(it.when || '매번') + '</span>'
      : (it.date ? '<span class="badge tone-' + (it.tone || 'purple') + (d !== null && d < 0 ? ' faded' : '') + '">' + esc(ddLabel(it.date)) + '</span>' : '');
    const meta = kind === 'routine'
      ? (it.note ? '<div class="row-meta">' + esc(it.note) + '</div>' : '')
      : '<div class="row-meta">' + esc(it.when || niceDate(it.date)) + '</div>';
    const note = (kind !== 'routine' && it.note) ? '<div class="row-note">' + esc(it.note) + '</div>' : '';
    return (
      '<div class="row' + (it.done ? ' is-done' : '') + '">' +
        '<button type="button" class="ck' + (it.done ? ' on' : '') + '" data-ck data-key="' + storeKey + '" data-id="' + esc(it.id) + '" aria-pressed="' + (!!it.done) + '" aria-label="완료 표시">' + checkSVG() + '</button>' +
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
    return (
      '<div class="group">' +
        '<div class="group-head"><span>다가오는 일정</span><span class="gnum">' + evs.length + '</span></div>' +
        (evs.length ? evs.map((it) => schedRow(it, 'schedule')).join('') : '<div class="empty">아직 적어둔 일정이 없어요.</div>') +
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
    const hero = $('.hero');
    if (hero) hero.innerHTML = heroHTML();
    renderBubble();
    const host = $('#schedBody');
    if (host) host.innerHTML = schedHTML();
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

  function partHTML(room, part) {
    const key = room.id + '-' + part.id;
    const meta = (part.meta || []).length
      ? '<div class="meta">' + part.meta.map((m) => '<span class="mchip">' + esc(m) + '</span>').join('') + '</div>'
      : '';
    const link = part.link
      ? '<a class="linkbtn" href="' + esc(part.link.href) + '" target="_blank" rel="noopener">' + esc(part.link.label) + ' ↗</a>'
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
    const body = part.list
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
        : '');

    return (
      '<article class="card part' + (part.table ? ' wide' : '') + '" data-part-id="' + key + '" id="' + key + '">' +
        '<header class="part-head">' +
          '<span class="icon tone-' + (part.tone || room.tone) + '">' + (part.icon || room.emoji) + '</span>' +
          '<div class="part-title"><h3>' + esc(part.title) + '</h3>' + meta + '</div>' +
        '</header>' +
        (part.desc ? '<p class="desc">' + esc(part.desc) + '</p>' : '') +
        (link ? '<div class="linkrow">' + link + '</div>' : '') +
        chips + table + books + body +
      '</article>'
    );
  }

  function roomHTML(room) {
    return (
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
    loadSchedule('schedule').forEach((it) => idx.push({ tab: 'office', part: 'schedCard', where: '일정 · 루틴', text: it.text + ' ' + (it.note || '') + ' ' + (it.when || ''), kind: '일정' }));
    loadSchedule('routine').forEach((it) => idx.push({ tab: 'office', part: 'schedCard', where: '일정 · 루틴', text: it.text + ' ' + (it.note || '') + ' ' + (it.when || ''), kind: '루틴' }));
    return idx;
  }

  function runSearch(q) {
    const panel = $('#searchPanel');
    const body = $('#officeBody');
    const query = q.trim().toLowerCase();
    $('#qclear').hidden = !query;
    if (!query) { panel.hidden = true; body.hidden = false; panel.innerHTML = ''; return; }
    const hits = buildIndex().filter((e) => (e.text || '').toLowerCase().indexOf(query) >= 0).slice(0, 24);
    body.hidden = true;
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
  function go(tabId, partKey) {
    roomsHost();
    $$('.tabbtn').forEach((b) => b.classList.toggle('is-on', b.dataset.goto === tabId));
    $$('.tab').forEach((s) => s.classList.toggle('is-on', s.id === 'tab-' + tabId));
    if (tabId !== 'office') { $('#searchPanel').hidden = true; $('#officeBody').hidden = false; $('#q').value = ''; $('#qclear').hidden = true; }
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
    const gotoBtn = e.target.closest('[data-goto]');
    if (gotoBtn) {
      const part = gotoBtn.dataset.part;
      if (part === 'schedCard') {
        $$('.tabbtn').forEach((b) => b.classList.toggle('is-on', b.dataset.goto === 'office'));
        $$('.tab').forEach((s) => s.classList.toggle('is-on', s.id === 'tab-office'));
        $('#searchPanel').hidden = true; $('#officeBody').hidden = false; $('#q').value = ''; $('#qclear').hidden = true;
        const el = $('#schedCard');
        el.scrollIntoView({ block: 'center', behavior: 'smooth' });
        el.classList.add('flash'); setTimeout(() => el.classList.remove('flash'), 1500);
        return;
      }
      go(gotoBtn.dataset.goto, part || '');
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
        return;
      }
      const kind = key; // 'schedule' | 'routine'
      const items = loadSchedule(kind).map((it) => it.id === id ? Object.assign({}, it, { done: !it.done }) : it);
      write(kind, items);
      renderSched();
      return;
    }

    const del = e.target.closest('[data-del]');
    if (del) {
      const key = del.dataset.key, id = del.dataset.id;
      if (key.indexOf('list.') === 0) {
        const listId = key.slice(5);
        saveList(listId, loadList(listId).filter((it) => it.id !== id));
        const host = del.closest('.list');
        if (host) host.innerHTML = listRows(listId);
      } else if (key.indexOf('status.') === 0) {
        const sid = key.slice(7);
        saveStatus(sid, loadStatus(sid).filter((it) => it.id !== id));
        const host = del.closest('.list');
        if (host) host.innerHTML = statusRows(STATUS[sid]);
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
      return;
    }
  });

  document.addEventListener('submit', (e) => {
    const form = e.target;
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
      write(kind, arr);
      input.value = '';
      renderSched();
      return;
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

  /* ── 1회성 데이터 정리 ── */
  const MIG_KEY = 'mig.20261130c';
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
    write(MIG_KEY, true);
  }

  /* ── 시작 ── */
  function init() {
    migrate();
    const d = new Date();
    $('#snap').textContent = 'SNAPSHOT · ' + String(d.getMonth() + 1).padStart(2, '0') + '.' + String(d.getDate()).padStart(2, '0');
    renderTabs();
    roomsHost();
    $('.hero').innerHTML = heroHTML();
    renderBubble();
    renderPins();
    $('#schedBody').innerHTML = schedHTML();
    $('#footLinks').innerHTML = D.links.map((l) =>
      '<a href="' + esc(l.href) + '" target="_blank" rel="noopener">' + esc(l.label) + ' ↗</a>'
    ).join('');
    const hash = (location.hash || '').replace('#', '');
    if (hash && (hash === 'office' || D.rooms.some((r) => r.id === hash))) go(hash, '');
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
})();
