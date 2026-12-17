/* Парсер колледжного расписания (сетка: дни по строкам, группы по столбцам).
   Работает и в Node, и в браузере (нужен SheetJS как XLSX). */
(function (root) {
  'use strict';

  const DAYS = ['понедельник', 'вторник', 'среда', 'четверг', 'пятница', 'суббота', 'воскресенье'];
  const DAY_TITLES = ['Понедельник', 'Вторник', 'Среда', 'Четверг', 'Пятница', 'Суббота', 'Воскресенье'];
  const TIME_RE = /(\d{1,2})\s*[-.:]+\s*(\d{2})\s*[–—-]\s*(\d{1,2})\s*[-.:]+\s*(\d{2})/;
  const TEACHER_RE = /([А-ЯЁ][а-яё]+(?:-[А-ЯЁ][а-яё]+)?)\s+([А-ЯЁ])\s*\.\s*([А-ЯЁ])\s*\./g;

  const norm = (s) => String(s).replace(/\u00a0/g, ' ').replace(/\s+/g, ' ').trim();
  const fold = (s) => norm(s).toLowerCase().replace(/ё/g, 'е');
  const pad = (n) => String(n).padStart(2, '0');

  function parseMe(me) {
    const m = norm(me).match(/^([А-Яа-яЁё\-]+)\s*([А-Яа-яЁё])?\s*\.?\s*([А-Яа-яЁё])?\s*\.?$/);
    if (!m) throw new Error('Не понял фамилию и инициалы: ' + me);
    return { surname: fold(m[1]), i1: m[2] ? fold(m[2]) : '', i2: m[3] ? fold(m[3]) : '' };
  }

  function parseLesson(raw) {
    const text = norm(raw);
    const teachers = [];
    let first = -1, m;
    TEACHER_RE.lastIndex = 0;
    while ((m = TEACHER_RE.exec(text))) {
      if (first < 0) first = m.index;
      teachers.push({ surname: m[1], i1: m[2], i2: m[3], label: `${m[1]} ${m[2]}.${m[3]}.` });
    }
    let building = '';
    const notes = [];
    text.replace(/\(([^)]*)\)/g, (_, inner) => {
      const t = norm(inner);
      if (!t) return '';
      if (/корпус|общежити/i.test(t)) building = t; else notes.push(t);
      return '';
    });
    let subject = first >= 0 ? text.slice(0, first) : text;
    subject = norm(subject.replace(/\([^)]*\)/g, ' ')).replace(/[,;]+$/, '').trim();
    return { subject, teachers, building, notes };
  }

  function parseWeek(XLSX, wb, meStr) {
    const me = parseMe(meStr);
    const warnings = [];

    // лист, где есть ячейка «Группа»
    let ws = null;
    for (const name of wb.SheetNames) {
      const s = wb.Sheets[name];
      if (!s['!ref']) continue;
      for (const k of Object.keys(s)) {
        if (k[0] !== '!' && s[k].v != null && fold(s[k].v) === 'группа') { ws = s; break; }
      }
      if (ws) break;
    }
    if (!ws) throw new Error('Не нашёл на листах таблицу расписания (ячейку «Группа»).');

    const ref = XLSX.utils.decode_range(ws['!ref']);
    const hiddenRow = (r) => !!(ws['!rows'] && ws['!rows'][r] && ws['!rows'][r].hidden);
    const hiddenCol = (c) => !!(ws['!cols'] && ws['!cols'][c] && ws['!cols'][c].hidden);
    const cellAt = (r, c) => ws[XLSX.utils.encode_cell({ r, c })];
    // Excel показывает в объединённой ячейке только верхнюю левую; остальные могут хранить «призраков»
    const shadow = new Set();
    for (const m of ws['!merges'] || []) {
      for (let r = m.s.r; r <= m.e.r; r++) for (let c = m.s.c; c <= m.e.c; c++) if (r !== m.s.r || c !== m.s.c) shadow.add(r + ':' + c);
    }
    const val = (r, c) => {
      if (shadow.has(r + ':' + c)) return '';
      const cell = cellAt(r, c);
      if (!cell || cell.v == null || cell.t === 'e') return '';
      return cell.v;
    };
    const str = (r, c) => norm(val(r, c));
    const addr = (r, c) => XLSX.utils.encode_cell({ r, c });

    // даты недели из заголовка
    let weekStart = null, weekEnd = null;
    outer: for (let r = ref.s.r; r <= Math.min(ref.e.r, 30); r++) {
      for (let c = ref.s.c; c <= ref.e.c; c++) {
        const t = str(r, c);
        const m = t.match(/(\d{2})\.(\d{2})\.(\d{4})\s*[-–—]\s*(\d{2})\.(\d{2})\.(\d{4})/);
        if (m) {
          weekStart = new Date(Date.UTC(+m[3], +m[2] - 1, +m[1]));
          weekEnd = new Date(Date.UTC(+m[6], +m[5] - 1, +m[4]));
          break outer;
        }
      }
    }
    if (!weekStart) warnings.push('Не нашёл даты недели в заголовке — даты в календаре будут не заполнены.');

    // строки с заголовками групп
    const headerRows = [];
    for (let r = ref.s.r; r <= ref.e.r; r++) {
      for (let c = ref.s.c; c <= ref.e.c; c++) {
        if (!hiddenCol(c) && fold(str(r, c)) === 'группа') { headerRows.push(r); break; }
      }
    }

    // дни (подписи в столбце A)
    const dayStarts = [];
    for (let r = ref.s.r; r <= ref.e.r; r++) {
      const i = DAYS.indexOf(fold(str(r, ref.s.c)));
      if (i >= 0) dayStarts.push({ r, idx: i });
    }
    if (!dayStarts.length) throw new Error('Не нашёл названия дней недели в первом столбце.');
    dayStarts.forEach((d, k) => { d.end = k + 1 < dayStarts.length ? dayStarts[k + 1].r - 1 : ref.e.r; });

    // группы
    const groups = [];
    headerRows.forEach((hr, k) => {
      const lastRow = k + 1 < headerRows.length ? headerRows[k + 1] - 1 : ref.e.r;
      const labelCols = [];
      for (let c = ref.s.c; c <= ref.e.c; c++) if (!hiddenCol(c) && fold(str(hr, c)) === 'группа') labelCols.push(c);
      for (let c = ref.s.c; c <= ref.e.c; c++) {
        if (hiddenCol(c)) continue;
        const t = str(hr, c);
        if (!t || fold(t) === 'группа') continue;
        if (DAYS.includes(fold(t))) continue;
        const tc = Math.max(...labelCols.filter((x) => x <= c), labelCols[0]);
        groups.push({ name: t.replace(/^группа\s+/i, ''), col: c, roomCol: c + 1, timeCol: tc, hr, lastRow });
      }
    });
    if (!groups.length) throw new Error('Не нашёл названия групп под строкой «Группа».');

    // пары по каждому блоку (столбцу со временем)
    const pairsCache = new Map();
    function pairsFor(timeCol, d0, d1, hr) {
      const key = [timeCol, d0, d1].join(':');
      if (pairsCache.has(key)) return pairsCache.get(key);
      const starts = [];
      for (let r = Math.max(d0, hr + 1); r <= d1; r++) {
        const t = str(r, timeCol);
        if (!t) continue;
        const tm = t.match(TIME_RE);
        if (!tm) continue;
        const nm = t.match(/(\d+)\s*пара/i);
        starts.push({
          r, num: nm ? +nm[1] : 0,
          start: `${pad(+tm[1])}:${tm[2]}`, end: `${pad(+tm[3])}:${tm[4]}`,
        });
      }
      starts.forEach((p, k) => { p.rows = []; const e = k + 1 < starts.length ? starts[k + 1].r - 1 : d1; for (let r = p.r; r <= e; r++) p.rows.push(r); });
      pairsCache.set(key, starts);
      return starts;
    }

    const lessons = [];
    let hiddenSeen = 0;
    for (const g of groups) {
      for (const d of dayStarts) {
        if (d.r < g.hr || d.r > g.lastRow) continue;
        for (const p of pairsFor(g.timeCol, d.r, Math.min(d.end, g.lastRow), g.hr)) {
          for (const r of p.rows) {
            const raw = str(r, g.col);
            if (!raw) continue;
            if (hiddenRow(r)) { hiddenSeen++; continue; }
            const info = parseLesson(raw);
            const roomRaw = str(r, g.roomCol);
            const remote = /дистант/i.test(roomRaw);
            const rooms = remote ? [] : roomRaw.split('/').map(norm).filter(Boolean);
            const date = weekStart ? new Date(weekStart.getTime() + d.idx * 86400000) : null;
            lessons.push({
              dayIdx: d.idx, day: DAY_TITLES[d.idx], date,
              pair: p.num, start: p.start, end: p.end,
              group: g.name, raw, roomRaw, remote, rooms,
              subject: info.subject, teachers: info.teachers, notes: info.notes, building: info.building,
              cell: addr(r, g.col),
            });
          }
        }
      }
    }

    const isMe = (t) => fold(t.surname) === me.surname && (!me.i1 || fold(t.i1) === me.i1) && (!me.i2 || fold(t.i2) === me.i2);
    // та же фамилия, но инициалы другие — скорее всего опечатка в таблице колледжа
    const isMaybe = (t) => fold(t.surname) === me.surname && !isMe(t);
    const isMineish = (t) => isMe(t) || isMaybe(t);
    const locKeys = (l) => l.rooms.map((rm) => `${fold(l.building)}|${fold(rm)}`);
    const toMin = (s) => +s.slice(0, 2) * 60 + +s.slice(3);
    const overlap = (a, b) => a.dayIdx === b.dayIdx && toMin(a.start) < toMin(b.end) && toMin(b.start) < toMin(a.end);

    const mine = lessons.filter((l) => l.teachers.some(isMineish));
    for (const l of mine) {
      if (!l.teachers.some(isMe)) {
        const t = l.teachers.find(isMaybe);
        l.uncertain = t.label;
        warnings.push(`Ячейка ${l.cell} (${l.group}): в таблице «${t.label}», а у вас «${meStr}» — считаю парой вашей (похоже на опечатку), проверьте.`);
      }
      l.shared = [];
      l.alsoMine = [];
      const keys = new Set(locKeys(l));
      for (const o of lessons) {
        if (o === l || (o.group === l.group && o.cell === l.cell)) continue;
        if (!overlap(l, o)) continue;
        if (!locKeys(o).some((k) => keys.has(k))) continue;
        if (o.teachers.some(isMineish)) l.alsoMine.push(o); else l.shared.push(o);
      }
    }

    // подозрительные упоминания фамилии, которые не распознались как преподаватель
    for (const l of lessons) {
      if (fold(l.raw).includes(me.surname) && !l.teachers.some(isMineish)) warnings.push(`Фамилия есть в ячейке ${l.cell} («${l.raw}»), но не распознана как преподаватель — проверьте.`);
    }
    if (hiddenSeen) warnings.push(`Пропущено ячеек в скрытых строках: ${hiddenSeen} (в печатной версии их не видно).`);

    const byDay = DAY_TITLES.map((title, idx) => ({
      idx, title,
      date: weekStart ? new Date(weekStart.getTime() + idx * 86400000) : null,
      lessons: mine.filter((l) => l.dayIdx === idx).sort((a, b) => toMin(a.start) - toMin(b.start) || a.group.localeCompare(b.group)),
    })).filter((d) => d.lessons.length);

    return { weekStart, weekEnd, groups: groups.map((g) => g.name), totalLessons: lessons.length, days: byDay, warnings };
  }

  const fmtDate = (d) => (d ? `${pad(d.getUTCDate())}.${pad(d.getUTCMonth() + 1)}` : '');
  function place(l) {
    if (l.remote) return 'дистант';
    const rm = l.rooms.length ? 'каб. ' + l.rooms.join('/') : '';
    return [l.building, rm].filter(Boolean).join(', ');
  }
  function toText(res) {
    const out = [];
    out.push(`Расписание ${fmtDate(res.weekStart)}–${fmtDate(res.weekEnd)}`);
    if (!res.days.length) out.push('На этой неделе пар нет.');
    for (const d of res.days) {
      out.push('', `${d.title} ${fmtDate(d.date)}`);
      for (const l of d.lessons) {
        const note = l.notes.length ? ` (${l.notes.join(', ')})` : '';
        out.push(`${l.pair ? l.pair + ' пара' : 'до пар'} ${l.start}–${l.end} · ${l.subject}${note} · ${l.group} · ${place(l)}`);
        if (l.uncertain) out.push(`   ❓ в таблице указан «${l.uncertain}» — проверьте, ваша ли пара`);
        for (const o of l.shared) {
          const who = o.teachers.map((t) => t.label).join(', ') || 'без преподавателя';
          out.push(`   ⚠ совмещёнка: ${who} — ${o.subject}, ${o.group}`);
        }
        for (const o of l.alsoMine) out.push(`   + вместе с группой ${o.group} (${o.subject})`);
      }
    }
    return out.join('\n');
  }

  const api = { parseWeek, parseLesson, toText, place, fmtDate };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.Schedule = api;
})(typeof window !== 'undefined' ? window : globalThis);
