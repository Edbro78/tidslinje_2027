/* Planleggingstidslinje – all logikk. Component arver fra DCLogic (dc-runtime.js), en vanlig React-komponent. */
const MN = ['januar','februar','mars','april','mai','juni','juli','august','september','oktober','november','desember'];
const MS = ['jan','feb','mar','apr','mai','jun','jul','aug','sep','okt','nov','des'];
const STORE = 'sp-planleggingstidslinje-v1';
const CATS = [
  { id: 'moter', name: 'Møter', color: 'var(--blue-main)', soft: 'var(--blue-100)', hex: '0A5EDC' },
  { id: 'okonomi', name: 'Økonomi', color: 'var(--sp-navy)', soft: 'var(--secondary-100)', hex: '002359' },
  { id: 'risiko', name: 'Risiko og sikkerhet', color: 'var(--warning-700)', soft: 'var(--warning-bg)', hex: 'B54708' },
  { id: 'arr', name: 'Arrangementer', color: 'var(--success-700)', soft: 'var(--success-bg)', hex: '067647' }
];
const BASE = [
  { id: 't-oppstart', title: 'Oppstartsmøte', cat: 'moter', icon: 'flag' },
  { id: 't-oppfolging', title: 'Oppfølgingsmøte', cat: 'moter', icon: 'conversation' },
  { id: 't-arsgj', title: 'Årsgjennomgang', cat: 'moter', icon: 'calendar-check' },
  { id: 't-advokat', title: 'Møte med advokat', cat: 'moter', icon: 'briefcase-alt-2' },
  { id: 't-arbeid', title: 'Arbeidsmøte', cat: 'moter', icon: 'group' },
  { id: 't-signering', title: 'Signeringsmøte', cat: 'moter', icon: 'pen' },
  { id: 't-pensjon', title: 'Møte med pensjon', cat: 'moter', icon: 'time-five' },
  { id: 't-innskudd', title: 'Innskudd', cat: 'okonomi', icon: 'sp-mark' },
  { id: 't-regnskap', title: 'Regnskap', cat: 'okonomi', icon: 'receipt' },
  { id: 't-invest', title: 'Investeringsavdelingen', cat: 'okonomi', icon: 'line-chart' },
  { id: 't-portal', title: 'Klientportal', cat: 'okonomi', icon: 'laptop' },
  { id: 't-dokumenter', title: 'Dokumenter', cat: 'okonomi', icon: 'file' },
  { id: 't-skatt', title: 'Skattemelding', cat: 'okonomi', icon: 'calculator' },
  { id: 't-arsregnskap', title: 'Årsregnskap', cat: 'okonomi', icon: 'book-open' },
  { id: 't-statsbudsjett', title: 'Statsbudsjett', cat: 'okonomi', icon: 'buildings' },
  { id: 't-uttak', title: 'Uttak', cat: 'okonomi', icon: 'sp-mark' },
  { id: 't-rebalansering', title: 'Rebalansering', cat: 'okonomi', icon: 'sp-mark' },
  { id: 't-gradvis', title: 'Gradvis implementering', cat: 'okonomi', icon: 'sp-mark' },
  { id: 't-kalibrering', title: 'Kalibrering av porteføljen', cat: 'okonomi', icon: 'slider-alt' },
  { id: 't-utbytte', title: 'Utbytte', cat: 'okonomi', icon: 'coin-stack' },
  { id: 't-sikkerhet', title: 'Sikkerhetsledelse', cat: 'risiko', icon: 'shield-quarter' },
  { id: 't-jul', title: 'Julekonsert', cat: 'arr', icon: 'music' },
  { id: 't-sommerfest', title: 'Sommerfest', cat: 'arr', icon: 'sun' },
  { id: 't-julelunsj', title: 'Julelunsj', cat: 'arr', icon: 'restaurant' },
  { id: 't-webinar', title: 'Webinar', cat: 'arr', icon: 'video' },
  { id: 't-frokost', title: 'Frokostmøter', cat: 'arr', icon: 'coffee' },
  { id: 't-podcast', title: 'Podcast', cat: 'arr', icon: 'microphone' }
];
const ICONS = [
  ['calendar','Kalender'],['flag','Flagg'],['conversation','Samtale'],['calendar-check','Avtale'],['briefcase-alt-2','Koffert'],
  ['wallet','Lommebok'],['receipt','Kvittering'],['shield-quarter','Skjold'],['music','Musikk'],['bank','Bank'],
  ['line-chart','Graf'],['pie-chart-alt-2','Fordeling'],['home-alt-2','Bolig'],['building-house','Eiendom'],['file','Dokument'],
  ['group','Gruppe'],['user','Person'],['gift','Gave'],['globe','Reise'],['star','Stjerne']
];
const OWNERS = [['radgiver','Rådgiver'],['klient','Klient'],['tredjepart','Tredjepart']];
const OWNER_LABEL = { radgiver: 'Rådgiver', klient: 'Klient', tredjepart: 'Tredjepart' };
const MARK_TYPES = { 't-innskudd': 1, 't-uttak': 1, 't-rebalansering': 1, 't-gradvis': 1 };
const MARK_TITLES = { 'Innskudd': 1, 'Uttak': 1, 'Rebalansering': 1, 'Gradvis implementering': 1 };
function useMark(icon, typeId, title) { return icon === 'sp-mark' || !!MARK_TYPES[typeId] || !!MARK_TITLES[title]; }
function pad2(n) { return String(n).padStart(2, '0'); }
function iso(d) { return d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate()); }
function parseIso(s) { const p = String(s || '').split('-').map(Number); return new Date(p[0], (p[1] || 1) - 1, p[2] || 1); }
function validIso(s) { return /^\d{4}-\d{2}-\d{2}$/.test(String(s || '')) && !isNaN(parseIso(s).getTime()); }
function cap(s) { return s.charAt(0).toUpperCase() + s.slice(1); }
// PowerPoint bredformat 16:9: 33,87 × 19,05 cm
const SLIDE_RATIO = 19.05 / 33.87;
const SEASONS = [
  { id: 'vinter', name: 'Vinter', tint: 'rgba(10, 94, 220, 0.045)', dot: 'var(--blue-300)', hex: 'F4F8FE', dotHex: 'B5CFF5' },
  { id: 'var', name: 'Vår', tint: 'rgba(6, 118, 71, 0.04)', dot: 'var(--success-700)', hex: 'F2F9F5', dotHex: '067647' },
  { id: 'sommer', name: 'Sommer', tint: 'rgba(220, 150, 3, 0.06)', dot: 'var(--warning-700)', hex: 'FEFAEF', dotHex: 'B54708' },
  { id: 'host', name: 'Høst', tint: 'rgba(181, 71, 8, 0.045)', dot: '#C4714A', hex: 'FCF5F1', dotHex: 'C4714A' }
];
function seasonOf(m) { return m === 11 || m <= 1 ? 0 : m <= 4 ? 1 : m <= 7 ? 2 : 3; }
function seasonSegs(P) {
  const out = [];
  for (let i = 0; i < P.n; i++) {
    const m = new Date(P.y, P.m + i, 1).getMonth(), si = seasonOf(m);
    const last = out[out.length - 1];
    if (last && last.si === si) last.n++; else out.push({ si: si, start: i, n: 1 });
  }
  return out;
}
function dim(y, m) { return new Date(y, m + 1, 0).getDate(); }
function fmtLong(d) { return d.getDate() + '. ' + MN[d.getMonth()] + ' ' + d.getFullYear(); }
function fmtShort(d) { return d.getDate() + '. ' + MS[d.getMonth()]; }
function fmtNum(v) { return Number(v).toLocaleString('nb-NO').replace(/ | /g, ' '); }
function fmtKr(v) { if (v === '' || v == null || isNaN(Number(v))) return ''; return fmtNum(v) + ' kr'; }
function digits(s) { return String(s || '').replace(/[^\d]/g, ''); }
function uid(p) { return (p || 'e') + Date.now().toString(36) + Math.random().toString(36).slice(2, 7); }
function ym(y, m) { const d = new Date(y, m, 1); return d.getFullYear() + '-' + pad2(d.getMonth() + 1); }

class Component extends DCLogic {
  constructor(props) {
    super(props);
    const now = new Date();
    let data = { client: '', period: { y: now.getFullYear(), m: now.getMonth(), n: 12, custom: false }, events: [], customTypes: [] };
    try { const raw = window.localStorage.getItem(STORE); if (raw) data = this.sanitize(JSON.parse(raw), data); } catch (e) {}
    this.past = []; this.future = []; this.drag = null; this.raf = 0; this.suppress = false;
    this.state = Object.assign({}, data, { tlW: 1000, rem: 16, tlFit: 0, drag: null, libCat: 'moter', cardSize: (() => { try { const v = window.localStorage.getItem('sp-tidslinje-kort'); return ['liten', 'medium', 'stor'].includes(v) ? v : 'liten'; } catch (e) { return 'liten'; } })(), tlSize: (() => { try { const v = window.localStorage.getItem('sp-tidslinje-hoyde'); return ['ppt', 'middels', 'hoy', 'ekstra'].includes(v) ? v : 'ppt'; } catch (e) { return 'middels'; } })(), chromeOpen: (() => { try { return window.localStorage.getItem('sp-panel') !== 'skjult'; } catch (e) { return true; } })(), statsOpen: (() => { try { return window.localStorage.getItem('sp-nokkeltall') !== 'skjult'; } catch (e) { return true; } })(), capturing: false, present: false, edit: null, nt: null, menu: false, customOpen: false, cf: '', ct: '', toast: '', savedAt: '', justPlaced: '', hist: 0 });
    const b = (n) => { this[n] = this[n].bind(this); };
    ['onMove','onUp','onCancel','onFs','measure','onKey','undo','redo','save','toggleMenu','printPlan','exportJson','pickImport','onFile','enterPresent','exitPresent','toggleCustom','applyCustom','closePops','prevMonth','nextMonth','toToday','toggleChrome','openNew','closeNew','saveNew','closeEdit','saveEdit','deleteEdit','resetLift','exportPptx','exportIcs'].forEach(b);
    this.setRoot = (el) => { this.rootEl = el; };
    this.setFile = (el) => { this.fileEl = el; };
    this.setLib = (el) => { this.libEl = el; };
    this.setArea = (el) => { this.areaEl = el; };
    this.setScroll = (el) => { this.scrollEl = el; if (el && this.ro) { this.ro.disconnect(); this.ro.observe(el); } if (el) setTimeout(this.measure, 0); };
    this.ro = (typeof ResizeObserver !== 'undefined') ? new ResizeObserver(() => this.measure()) : null;
    this.stop = (e) => { e.stopPropagation(); };
    this.onClient = (e) => this.setState({ client: e.target.value });
    this.onCf = (e) => this.setState({ cf: e.target.value });
    this.onCt = (e) => this.setState({ ct: e.target.value });
    const ed = (k, f) => (e) => { const v = f ? f(e.target.value) : e.target.value; this.setState({ edit: Object.assign({}, this.state.edit, { [k]: v }) }); };
    this.onEditTitle = ed('title');
    this.onEditDate = ed('date');
    this.onEditNote = ed('note');
    this.onEditAmount = ed('amount', (v) => { const d = digits(v).slice(0, 13); return d ? fmtNum(Number(d)) : ''; });
    this.onNtTitle = (e) => this.setState({ nt: Object.assign({}, this.state.nt, { title: e.target.value }) });
  }

  sanitize(p, fb) {
    const out = Object.assign({}, fb);
    if (!p || typeof p !== 'object') return out;
    if (typeof p.client === 'string') out.client = p.client.slice(0, 120);
    const pr = p.period;
    if (pr && Number.isInteger(pr.y) && Number.isInteger(pr.m) && Number.isInteger(pr.n) && pr.n >= 1 && pr.n <= 60) out.period = { y: pr.y, m: Math.max(0, Math.min(11, pr.m)), n: pr.n, custom: !!pr.custom };
    const cats = CATS.map((c) => c.id);
    const icons = ICONS.map((i) => i[0]);
    if (Array.isArray(p.customTypes)) out.customTypes = p.customTypes.filter((t) => t && typeof t.title === 'string' && cats.includes(t.cat)).map((t) => ({ id: String(t.id || uid('c')), title: t.title.slice(0, 60), cat: t.cat, icon: icons.includes(t.icon) ? t.icon : 'calendar', custom: true }));
    if (Array.isArray(p.events)) out.events = p.events.filter((e) => e && typeof e.title === 'string' && validIso(e.date) && cats.includes(e.cat)).map((e) => ({ id: String(e.id || uid()), typeId: String(e.typeId || ''), title: e.title.slice(0, 80), cat: e.cat, icon: icons.includes(e.icon) || BASE.some((t) => t.icon === e.icon) ? e.icon : 'calendar', date: e.date, amount: digits(e.amount) ? Number(digits(e.amount)) : '', owner: OWNER_LABEL[e.owner] ? e.owner : '', note: typeof e.note === 'string' ? e.note.slice(0, 400) : '', lift: (typeof e.lift === 'number' && isFinite(e.lift) && e.lift >= 0 && e.lift <= 40) ? e.lift : null }));
    return out;
  }

  componentDidMount() {
    window.addEventListener('pointermove', this.onMove);
    window.addEventListener('pointerup', this.onUp);
    window.addEventListener('pointercancel', this.onCancel);
    window.addEventListener('resize', this.measure);
    document.addEventListener('fullscreenchange', this.onFs);
    this._snap = this.snap();
    this.measure();
    setTimeout(this.measure, 120);
    try { if (this.rootEl) this.rootEl.focus({ preventScroll: true }); } catch (e) {}
  }
  componentWillUnmount() {
    window.removeEventListener('pointermove', this.onMove);
    window.removeEventListener('pointerup', this.onUp);
    window.removeEventListener('pointercancel', this.onCancel);
    window.removeEventListener('resize', this.measure);
    document.removeEventListener('fullscreenchange', this.onFs);
    if (this.ro) this.ro.disconnect();
    clearTimeout(this.tt); clearTimeout(this.jt);
  }
  snap() { const s = this.state; return { client: s.client, period: s.period, events: s.events, customTypes: s.customTypes }; }
  componentDidUpdate() {
    const s = this.state, k = this._snap;
    if (!k) { this._snap = this.snap(); return; }
    if (k.client !== s.client || k.period !== s.period || k.events !== s.events || k.customTypes !== s.customTypes) { this._snap = this.snap(); this.persist(false); }
    this.measure();
  }
  persist(manual) {
    const s = this.state;
    let ok = true;
    try { window.localStorage.setItem(STORE, JSON.stringify({ v: 1, client: s.client, period: s.period, events: s.events, customTypes: s.customTypes })); } catch (e) { ok = false; }
    const d = new Date();
    const txt = ok ? (manual ? 'Lagret kl. ' : 'Lagret automatisk kl. ') + pad2(d.getHours()) + ':' + pad2(d.getMinutes()) : 'Lagring i nettleseren er ikke tilgjengelig her';
    if (txt !== s.savedAt) this.setState({ savedAt: txt });
    return ok;
  }
  measure() {
    const el = this.scrollEl; if (!el) return;
    const w = el.clientWidth;
    const rem = parseFloat(getComputedStyle(document.documentElement).fontSize) || 16;
    const section = el.closest('section');
    const page = (section && section.parentElement) || el;
    const cs = getComputedStyle(page);
    const padY = (parseFloat(cs.paddingTop) || 0) + (parseFloat(cs.paddingBottom) || 0);
    const gap = parseFloat(cs.rowGap || cs.gap) || 0;
    const aside = page.querySelector('aside');
    const libH = aside ? aside.offsetHeight : 0;
    const box = section && section.querySelector('[data-tl-box]');
    const chrome = (section && box) ? Math.max(0, section.offsetHeight - box.offsetHeight) : 0;
    // Plass under toppfeltet, etter biblioteket, så lysbilde zoomer med siden og alt er synlig.
    const fit = Math.max(Math.round(9 * rem), Math.floor(page.clientHeight - padY - gap - libH - chrome));
    if (w > 0 && (Math.abs(w - this.state.tlW) > 0.5 || Math.abs(rem - this.state.rem) > 0.05 || Math.abs(fit - (this.state.tlFit || 0)) > 2)) this.setState({ tlW: w, rem: rem, tlFit: fit });
  }
  toastMsg(msg) { clearTimeout(this.tt); this.setState({ toast: msg }); this.tt = setTimeout(() => this.setState({ toast: '' }), 2800); }

  commit(events, customTypes, extra) {
    const s = this.state;
    this.past.push({ events: s.events, customTypes: s.customTypes });
    if (this.past.length > 150) this.past.shift();
    this.future = [];
    this.setState(Object.assign({ events: events, customTypes: customTypes || s.customTypes, hist: s.hist + 1 }, extra || {}));
  }
  undo() {
    const p = this.past.pop(); if (!p) return;
    const s = this.state; this.future.push({ events: s.events, customTypes: s.customTypes });
    this.setState({ events: p.events, customTypes: p.customTypes, hist: s.hist + 1, edit: null });
  }
  redo() {
    const f = this.future.pop(); if (!f) return;
    const s = this.state; this.past.push({ events: s.events, customTypes: s.customTypes });
    this.setState({ events: f.events, customTypes: f.customTypes, hist: s.hist + 1, edit: null });
  }
  markPlaced(id) { clearTimeout(this.jt); this.setState({ justPlaced: id }); this.jt = setTimeout(() => this.setState({ justPlaced: '' }), 500); }

  onKey(e) {
    const s = this.state;
    const tag = (e.target && e.target.tagName) || '';
    const typing = /INPUT|TEXTAREA|SELECT/.test(tag);
    const k = (e.key || '').toLowerCase();
    const mod = e.ctrlKey || e.metaKey;
    if (e.key === 'Escape') {
      if (s.edit) return this.setState({ edit: null });
      if (s.nt) return this.setState({ nt: null });
      if (s.menu || s.customOpen) return this.closePops();
      if (s.present) return this.exitPresent();
      return;
    }
    if (typing) return;
    if (mod && k === 'z') { e.preventDefault(); if (e.shiftKey) this.redo(); else this.undo(); }
    else if (mod && k === 'y') { e.preventDefault(); this.redo(); }
  }

  slotAt(rx) {
    const P = this.state.period, W = this.state.tlW, colW = W / P.n;
    rx = Math.max(0, Math.min(W - 1, rx));
    const mi = Math.max(0, Math.min(P.n - 1, Math.floor(rx / colW)));
    const wk = Math.max(0, Math.min(3, Math.floor((rx - mi * colW) / (colW / 4))));
    return { mi: mi, wk: wk, date: iso(new Date(P.y, P.m + mi, 1 + wk * 7)) };
  }
  hit(d) {
    const inside = (r) => r && d.x >= r.left && d.x <= r.right && d.y >= r.top && d.y <= r.bottom;
    const lr = this.libEl && this.libEl.getBoundingClientRect();
    const box = this.scrollEl && this.scrollEl.closest('[data-tl-box]');
    const sr = this.scrollEl && this.scrollEl.getBoundingClientRect();
    const tr = (box && box.getBoundingClientRect()) || sr;
    if (d.kind === 'move' && inside(lr)) return { over: 'library', slot: null };
    if (inside(tr)) {
      const slot = this.slotAt(d.x - d.offX - (sr ? sr.left : tr.left));
      if (this.areaEl) {
        const ar = this.areaEl.getBoundingClientRect(), rem = this.state.rem || 16, cardH = 3.25 * rem * this.cardScale(), padB = 0.75 * rem;
        let px = ar.bottom - padB - (d.y - d.offY + cardH);
        // Magnetisk mot jevne rader, slik at stablede bokser står pent over hverandre
        const step = cardH + 0.375 * rem, L = Math.max(0, Math.round(px / step));
        if (px < 0.5 * rem) px = 0;
        else if (Math.abs(px - L * step) < 0.3 * cardH) px = L * step;
        slot.lift = Math.min(40, Math.round(px / cardH * 1000) / 1000);
        // Nye hendelser sluppet helt nederst legger seg automatisk ved siden av / over de andre
        if (d.kind === 'new' && px === 0) slot.lift = null;
      }
      return { over: 'timeline', slot: slot };
    }
    return { over: null, slot: null };
  }
  startNew(type, e) {
    if (this.state.present || (e.button != null && e.button > 0)) return;
    const rem = this.state.rem || 16;
    this.drag = { kind: 'new', type: type, sx: e.clientX, sy: e.clientY, x: e.clientX, y: e.clientY, offX: rem * 1.5, offY: rem * 1.6, active: false };
  }
  startMove(ev, e) {
    if (this.state.present || (e.button != null && e.button > 0)) return;
    const r = e.currentTarget.getBoundingClientRect();
    this.drag = { kind: 'move', id: ev.id, sx: e.clientX, sy: e.clientY, x: e.clientX, y: e.clientY, offX: e.clientX - r.left, offY: e.clientY - r.top, active: false };
  }
  onMove(e) {
    const d = this.drag; if (!d) return;
    d.x = e.clientX; d.y = e.clientY;
    if (!d.active) {
      if (Math.hypot(d.x - d.sx, d.y - d.sy) < 6) return;
      d.active = true; this.suppress = true;
    }
    if (e.cancelable) e.preventDefault();
    if (!this.raf) this.raf = requestAnimationFrame(() => {
      this.raf = 0;
      const dd = this.drag; if (!dd || !dd.active) return;
      const h = this.hit(dd);
      this.setState({ drag: { kind: dd.kind, id: dd.id, type: dd.type, x: dd.x - dd.offX, y: dd.y - dd.offY, over: h.over, slot: h.slot } });
    });
  }
  onCancel() { this.drag = null; if (this.raf) { cancelAnimationFrame(this.raf); this.raf = 0; } if (this.state.drag) this.setState({ drag: null }); }
  onUp(e) {
    const d = this.drag; this.drag = null;
    if (this.raf) { cancelAnimationFrame(this.raf); this.raf = 0; }
    if (!d) return;
    if (!d.active) return;
    setTimeout(() => { this.suppress = false; }, 0);
    d.x = e.clientX; d.y = e.clientY;
    const h = this.hit(d);
    const s = this.state;
    if (h.over === 'timeline' && h.slot) {
      if (d.kind === 'new') {
        const t = d.type;
        const ev = { id: uid(), typeId: t.id, title: t.title, cat: t.cat, icon: t.icon, date: h.slot.date, amount: '', owner: '', note: '', lift: typeof h.slot.lift === 'number' ? h.slot.lift : null };
        this.commit(s.events.concat([ev]), null, { drag: null });
        this.markPlaced(ev.id);
      } else {
        const cur = s.events.find((x) => x.id === d.id);
        const lift = typeof h.slot.lift === 'number' ? h.slot.lift : null;
        if (cur && (cur.date !== h.slot.date || cur.lift !== lift)) {
          this.commit(s.events.map((x) => x.id === d.id ? Object.assign({}, x, { date: h.slot.date, lift: lift }) : x), null, { drag: null });
          this.markPlaced(d.id);
        } else this.setState({ drag: null });
      }
      return;
    }
    if (h.over === 'library' && d.kind === 'move') {
      this.commit(s.events.filter((x) => x.id !== d.id), null, { drag: null });
      this.toastMsg('Hendelsen er fjernet · Ctrl+Z angrer');
      return;
    }
    this.setState({ drag: null });
  }

  openEdit(id) {
    if (this.state.present) return;
    const ev = this.state.events.find((x) => x.id === id); if (!ev) return;
    this.setState({ edit: { id: ev.id, title: ev.title, date: ev.date, amount: ev.amount === '' ? '' : fmtNum(ev.amount), owner: ev.owner || '', note: ev.note || '' }, menu: false, customOpen: false });
  }
  closeEdit() { this.setState({ edit: null }); this.refocus(); }
  saveEdit() {
    const s = this.state, ed = s.edit; if (!ed) return;
    if (!validIso(ed.date)) { this.toastMsg('Velg en gyldig dato'); return; }
    const title = (ed.title || '').trim() || 'Hendelse';
    const amt = digits(ed.amount);
    this.commit(s.events.map((x) => x.id === ed.id ? Object.assign({}, x, { title: title.slice(0, 80), date: ed.date, amount: amt ? Number(amt) : '', owner: ed.owner, note: (ed.note || '').slice(0, 400) }) : x), null, { edit: null });
    this.markPlaced(ed.id);
    const d = parseIso(ed.date), P = s.period;
    if (d < new Date(P.y, P.m, 1) || d >= new Date(P.y, P.m + P.n, 1)) this.toastMsg('Datoen ligger utenfor perioden som vises');
    this.refocus();
  }
  resetLift() {
    const s = this.state; if (!s.edit) return;
    this.commit(s.events.map((x) => x.id === s.edit.id ? Object.assign({}, x, { lift: null }) : x));
    this.toastMsg('Hendelsen legger seg nederst igjen');
  }
  deleteEdit() { const s = this.state; if (!s.edit) return; this.deleteEvent(s.edit.id); }
  deleteEvent(id) {
    this.commit(this.state.events.filter((x) => x.id !== id), null, { edit: null });
    this.toastMsg('Hendelsen er slettet · Ctrl+Z angrer');
    this.refocus();
  }
  refocus() { setTimeout(() => { try { if (this.rootEl) this.rootEl.focus({ preventScroll: true }); } catch (e) {} }, 0); }

  openNew() { this.setState({ nt: { title: '', cat: 'moter', icon: 'calendar' }, menu: false, customOpen: false }); }
  closeNew() { this.setState({ nt: null }); this.refocus(); }
  saveNew() {
    const s = this.state, nt = s.nt; if (!nt) return;
    const title = (nt.title || '').trim();
    if (!title) { this.toastMsg('Gi hendelsen et navn'); return; }
    this.commit(s.events, s.customTypes.concat([{ id: uid('c'), title: title.slice(0, 60), cat: nt.cat, icon: nt.icon, custom: true }]), { nt: null, libCat: nt.cat });
    this.toastMsg('«' + title.slice(0, 40) + '» er lagt til i biblioteket');
    this.refocus();
  }
  removeType(id) { const s = this.state; this.commit(s.events, s.customTypes.filter((t) => t.id !== id)); }

  setQuick(n) { const P = this.state.period; this.setState({ period: { y: P.y, m: P.m, n: n, custom: false }, customOpen: false }); }
  shift(delta) { const P = this.state.period; const d = new Date(P.y, P.m + delta, 1); this.setState({ period: { y: d.getFullYear(), m: d.getMonth(), n: P.n, custom: P.custom } }); }
  prevMonth() { this.shift(-1); }
  nextMonth() { this.shift(1); }
  toToday() { const P = this.state.period, now = new Date(); this.setState({ period: { y: now.getFullYear(), m: now.getMonth(), n: P.n, custom: P.custom } }); }
  toggleCustom() {
    const s = this.state, P = s.period;
    if (s.customOpen) return this.setState({ customOpen: false });
    this.setState({ customOpen: true, menu: false, cf: ym(P.y, P.m), ct: ym(P.y, P.m + P.n - 1) });
  }
  applyCustom() {
    const s = this.state;
    const pf = /^(\d{4})-(\d{1,2})$/.exec((s.cf || '').trim()), pt = /^(\d{4})-(\d{1,2})$/.exec((s.ct || '').trim());
    if (!pf || !pt) { this.toastMsg('Skriv månedene som ÅÅÅÅ-MM'); return; }
    const fy = +pf[1], fm = +pf[2] - 1, ty = +pt[1], tm = +pt[2] - 1;
    if (fm < 0 || fm > 11 || tm < 0 || tm > 11) { this.toastMsg('Ugyldig måned'); return; }
    const n = (ty - fy) * 12 + (tm - fm) + 1;
    if (n < 1) { this.toastMsg('Til-måned må være etter fra-måned'); return; }
    if (n > 60) { this.toastMsg('Velg maksimalt 60 måneder'); return; }
    this.setState({ period: { y: fy, m: fm, n: n, custom: true }, customOpen: false });
  }
  toggleMenu() { this.setState({ menu: !this.state.menu, customOpen: false }); }
  closePops() { this.setState({ menu: false, customOpen: false }); }
  toggleChrome() { const v = !this.state.chromeOpen; this.setState({ chromeOpen: v, menu: false, customOpen: false }); try { window.localStorage.setItem('sp-panel', v ? 'vist' : 'skjult'); } catch (e) {} setTimeout(this.measure, 60); }
  toggleStats() { const v = !this.state.statsOpen; this.setState({ statsOpen: v }); try { window.localStorage.setItem('sp-nokkeltall', v ? 'vist' : 'skjult'); } catch (e) {} setTimeout(this.measure, 60); }
  setSize(k) { this.setState({ tlSize: k }); try { window.localStorage.setItem('sp-tidslinje-hoyde', k); } catch (e) {} setTimeout(this.measure, 260); }
  cardScale() { return this.state.cardSize === 'stor' ? 1.44 : this.state.cardSize === 'medium' ? 1.2 : 1; }
  setCardSize(k) { if (!['liten', 'medium', 'stor'].includes(k)) return; this.setState({ cardSize: k }); try { window.localStorage.setItem('sp-tidslinje-kort', k); } catch (e) {} }
  save() { const ok = this.persist(true); this.toastMsg(ok ? 'Planen er lagret i nettleseren' : 'Lagring i nettleseren er ikke tilgjengelig her. Bruk Eksporter.'); }
  printPlan() {
    this.setState({ menu: false });
    setTimeout(() => { try { window.print(); } catch (e) { this.toastMsg('Utskrift er ikke tilgjengelig i denne visningen'); } }, 120);
  }
  fileName(ext) {
    const slug = (this.state.client || 'plan').toLowerCase().replace(/æ/g, 'ae').replace(/ø/g, 'o').replace(/å/g, 'a').replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '') || 'plan';
    return 'tidslinje-' + slug + '-' + iso(new Date()) + '.' + ext;
  }
  exportIcs() {
    const s = this.state;
    const meet = s.events.filter((ev) => ev.cat === 'moter').slice().sort((a, b) => (a.date < b.date ? -1 : 1));
    if (!meet.length) { this.setState({ menu: false }); this.toastMsg('Det er ingen møter i planen ennå'); return; }
    const esc = (v) => String(v || '').replace(/\\/g, '\\\\').replace(/;/g, '\;').replace(/,/g, '\\,').replace(/\r?\n/g, '\\n');
    const fold = (line) => { const out = []; let rest = line; while (rest.length > 72) { out.push(rest.slice(0, 72)); rest = ' ' + rest.slice(72); } out.push(rest); return out.join('\r\n'); };
    const d8 = (d) => d.getFullYear() + String(d.getMonth() + 1).padStart(2, '0') + String(d.getDate()).padStart(2, '0');
    const now = new Date(), stamp = now.toISOString().replace(/[-:]/g, '').replace(/\.\d+/, '');
    const client = (s.client || '').trim();
    const L = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//Soderberg og Partners//Planleggingstidslinje//NO', 'CALSCALE:GREGORIAN', 'METHOD:PUBLISH', 'X-WR-CALNAME:' + esc(client ? 'Møter – ' + client : 'Møter – planleggingstidslinje')];
    meet.forEach((ev) => {
      const d = parseIso(ev.date), e = new Date(d.getFullYear(), d.getMonth(), d.getDate() + 1);
      const desc = [client ? 'Klient: ' + client : '', OWNER_LABEL[ev.owner] ? 'Ansvarlig: ' + OWNER_LABEL[ev.owner] : '', ev.amount !== '' && ev.amount != null ? 'Beløp: ' + fmtKr(ev.amount) : '', ev.note || ''].filter(Boolean).join('\n');
      L.push('BEGIN:VEVENT', 'UID:' + esc(ev.id) + '@sp-tidslinje', 'DTSTAMP:' + stamp, 'DTSTART;VALUE=DATE:' + d8(d), 'DTEND;VALUE=DATE:' + d8(e), 'SUMMARY:' + esc(client ? ev.title + ' – ' + client : ev.title), 'CATEGORIES:Møter', 'TRANSP:TRANSPARENT');
      if (desc) L.push('DESCRIPTION:' + esc(desc));
      L.push('END:VEVENT');
    });
    L.push('END:VCALENDAR');
    try {
      const blob = new Blob([L.map(fold).join('\r\n') + '\r\n'], { type: 'text/calendar;charset=utf-8' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a'); a.href = url; a.download = this.fileName('ics'); a.style.display = 'none';
      document.body.appendChild(a); a.click(); a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 4000);
      this.setState({ menu: false }); this.toastMsg(meet.length + (meet.length === 1 ? ' møte' : ' møter') + ' eksportert som kalenderfil');
    } catch (e) { this.setState({ menu: false }); this.toastMsg('Eksport er ikke tilgjengelig i denne visningen'); }
  }
  exportJson() {
    const s = this.state;
    const data = { format: 'sp-planleggingstidslinje', versjon: 1, eksportert: new Date().toISOString(), client: s.client, period: s.period, events: s.events, customTypes: s.customTypes };
    try {
      const blob = new Blob([JSON.stringify(data, null, 2)], { type: 'application/json' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a'); a.href = url; a.download = this.fileName('json'); a.style.display = 'none';
      document.body.appendChild(a); a.click(); a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 4000);
      this.setState({ menu: false }); this.toastMsg('Planen er eksportert som JSON-fil');
    } catch (e) { this.setState({ menu: false }); this.toastMsg('Eksport er ikke tilgjengelig i denne visningen'); }
  }
  exportPptx() {
    if (typeof PptxGenJS === 'undefined') { this.setState({ menu: false }); this.toastMsg('PowerPoint-eksport er ikke tilgjengelig i denne visningen'); return; }
    const chrome = this.state.chromeOpen;
    this.setState({ menu: false, customOpen: false, edit: null, nt: null, chromeOpen: false, capturing: true, toast: '' });
    setTimeout(() => {
      this.capturePage().then((shot) => this.finishPptx(chrome, shot)).catch(() => this.finishPptx(chrome, null));
    }, 280);
  }
  finishPptx(chrome, shot) {
    this.setState({ chromeOpen: chrome, capturing: false });
    this.toastMsg('Lager PowerPoint …');
    this.pptxAssets().catch(() => ({})).then((A) => { try { this.buildPptx(A || {}, shot); } catch (e) { this.toastMsg('PowerPoint-eksporten feilet. Prøv igjen.'); } });
  }
  loadShotLib() {
    if (window.html2canvas) return Promise.resolve(window.html2canvas);
    return new Promise((resolve, reject) => {
      const s = document.createElement('script');
      s.src = 'https://unpkg.com/html2canvas@1.4.1/dist/html2canvas.min.js';
      s.onload = () => (window.html2canvas ? resolve(window.html2canvas) : reject(new Error('lib')));
      s.onerror = () => reject(new Error('lib'));
      document.head.appendChild(s);
    });
  }
  async capturePage() {
    const html2canvas = await this.loadShotLib();
    const el = this.rootEl;
    if (!el) return null;
    for (let i = 0; i < 10 && el.offsetWidth < 1400; i++) await new Promise((r) => setTimeout(r, 40));
    await new Promise((r) => setTimeout(r, 160));
    const w = el.offsetWidth, h = el.offsetHeight;
    if (w < 40 || h < 40) return null;
    const canvas = await html2canvas(el, { backgroundColor: '#F9FAFB', scale: 2, useCORS: true, windowWidth: w, windowHeight: h, width: w, height: h });
    return { data: canvas.toDataURL('image/png'), x: 0, y: 0, w: 13.333, h: 7.5 };
  }
  async rasterIcon(name) {
    const i = document.createElement('i'); i.className = 'bx bx-' + name;
    i.style.cssText = 'position: absolute; left: -9999px; top: 0; font-size: 96px';
    document.body.appendChild(i);
    const cs = getComputedStyle(i, '::before'); let ch = cs.content || ''; const ff = getComputedStyle(i).fontFamily;
    i.remove();
    ch = ch.replace(/^["']|["']$/g, '');
    if (!ch || ch === 'none' || ch === 'normal') return null;
    try { await document.fonts.load('96px ' + ff, ch); } catch (e) {}
    const c = document.createElement('canvas'); c.width = 128; c.height = 128;
    const x = c.getContext('2d'); x.font = '96px ' + ff; x.fillStyle = '#FFFFFF'; x.textAlign = 'center'; x.textBaseline = 'alphabetic';
    const m = x.measureText(ch), asc = m.actualBoundingBoxAscent || 72, desc = m.actualBoundingBoxDescent || 0;
    x.fillText(ch, 64, 64 + (asc - desc) / 2);
    return c.toDataURL('image/png');
  }
  async rasterSvg(src, hpx) {
    let url = src;
    try { const res = await fetch(src); if (res.ok) url = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(await res.text()); } catch (e) {}
    const img = new Image(); img.src = url; await img.decode();
    const r = (img.naturalWidth && img.naturalHeight) ? img.naturalWidth / img.naturalHeight : 210 / 34;
    const c = document.createElement('canvas'); c.height = hpx; c.width = Math.round(hpx * r);
    c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
    return { data: c.toDataURL('image/png'), r: r };
  }
  async pptxAssets() {
    const A = { icons: {} };
    const names = Array.from(new Set(this.state.events.map((e) => e.icon).filter(Boolean)));
    for (const nm of names) { try { const d = await this.rasterIcon(nm); if (d) A.icons[nm] = d; } catch (e) {} }
    try { A.logoW = await this.rasterSvg('ds/spwm/assets/logos/spwm-logo-white.svg', 136); } catch (e) {}
    try { A.logo = await this.rasterSvg('ds/spwm/assets/logos/spwm-logo.svg', 136); } catch (e) {}
    return A;
  }
  buildPptx(A, shot) {
    const s = this.state, P = s.period, n = P.n;
    const catMap = {}; CATS.forEach((c) => { catMap[c.id] = c; });
    const NAVY = '002359', BLUE = '0A5EDC', B300 = 'B5CFF5', G200 = 'EAECF0', G300 = 'D0D5DD', G400 = '98A2B3', G500 = '667085', G600 = '475467', FONT = 'Hanken Grotesk';
    const client = (s.client || '').trim();
    const pe = new Date(P.y, P.m + n - 1, 1);
    const periodLabel = cap(MN[P.m]) + ' ' + P.y + ' – ' + MN[pe.getMonth()] + ' ' + pe.getFullYear();
    const today = new Date(), todayLong = fmtLong(today);
    const X0 = 0.6, W = 12.133;
    const pptx = new PptxGenJS();
    pptx.layout = 'LAYOUT_WIDE';
    pptx.author = 'Söderberg & Partners';
    pptx.company = 'Söderberg og Partners';
    pptx.title = client ? 'Plan for ' + client : 'Planleggingstidslinje';
    const base = { fontFace: FONT, margin: 0 };
    const t = (sl, text, o) => sl.addText(text, Object.assign({}, base, o));
    let page = 1;
    const footer = (sl) => {
      page++;
      sl.addShape('line', { x: X0, y: 6.98, w: W, h: 0, line: { color: G200, width: 0.75 } });
      if (A.logo) {
        const lw = 0.22 * A.logo.r;
        sl.addImage({ data: A.logo.data, x: X0, y: 7.06, w: lw, h: 0.22 });
        if (client) t(sl, 'Plan for ' + client, { x: X0 + lw + 0.25, y: 7.04, w: 6, h: 0.26, fontSize: 9, color: G500 });
      } else t(sl, 'Söderberg & Partners' + (client ? '  ·  Plan for ' + client : ''), { x: X0, y: 7.04, w: 8, h: 0.26, fontSize: 9, color: G500 });
      t(sl, String(page), { x: X0 + W - 1, y: 7.04, w: 1, h: 0.26, fontSize: 9, color: G500, align: 'right' });
    };
    const head = (sl, eyebrow, title, sub) => {
      t(sl, eyebrow.toUpperCase(), { x: X0, y: 0.42, w: 7, h: 0.26, fontSize: 10, bold: true, color: BLUE, charSpacing: 2 });
      t(sl, title, { x: X0, y: 0.7, w: 8.2, h: 0.56, fontSize: 26, color: NAVY });
      if (sub) t(sl, sub, { x: X0, y: 1.26, w: 8.2, h: 0.28, fontSize: 11, color: G500 });
    };

    // Hendelser i perioden
    const ps = new Date(P.y, P.m, 1), pEnd = new Date(P.y, P.m + n, 1);
    let before = 0, after = 0; const inP = [];
    s.events.forEach((ev) => { const d = parseIso(ev.date); if (d < ps) before++; else if (d >= pEnd) after++; else inP.push(ev); });
    const outside = [before ? before + ' før' : '', after ? after + ' etter' : ''].filter(Boolean).join(' og ');
    const outsideTxt = outside ? 'I tillegg ' + (before + after === 1 ? 'ligger 1 hendelse' : 'ligger ' + (before + after) + ' hendelser') + ' utenfor perioden (' + outside + ').' : '';

    // 1 · Forside
    const c1 = pptx.addSlide(); c1.background = { color: NAVY };
    if (A.logoW) c1.addImage({ data: A.logoW.data, x: 0.9, y: 1.62, w: 0.4 * A.logoW.r, h: 0.4 });
    else t(c1, 'SÖDERBERG & PARTNERS', { x: 0.9, y: 1.7, w: 8, h: 0.3, fontSize: 12, bold: true, color: B300, charSpacing: 3 });
    c1.addShape('rect', { x: 0.9, y: 2.2, w: 0.7, h: 0.05, fill: { color: BLUE }, line: { type: 'none' } });
    t(c1, client ? 'Plan for ' + client : 'Planleggingstidslinje', { x: 0.9, y: 2.45, w: 11.5, h: 1.2, fontSize: 44, color: 'FFFFFF', valign: 'top', fit: 'shrink' });
    t(c1, periodLabel + '  ·  ' + n + (n === 1 ? ' måned' : ' måneder'), { x: 0.9, y: 3.65, w: 11, h: 0.45, fontSize: 20, color: B300 });
    t(c1, 'Utarbeidet ' + todayLong + '  ·  ' + inP.length + (inP.length === 1 ? ' hendelse' : ' hendelser') + ' i perioden', { x: 0.9, y: 4.25, w: 11, h: 0.32, fontSize: 12, color: G400 });
    // Diskret tidslinje-motiv nederst på forsiden
    const cy = 6.2, cx0 = 0.9, cw = 11.533;
    c1.addShape('line', { x: cx0, y: cy, w: cw, h: 0, line: { color: '3B5A86', width: 1 } });
    for (let i = 0; i <= n; i++) {
      const xx = cx0 + cw * i / n;
      c1.addShape('line', { x: xx, y: cy - 0.06, w: 0, h: 0.12, line: { color: '3B5A86', width: 1 } });
      if (i < n && (n <= 12 || i % 2 === 0)) t(c1, cap(MS[new Date(P.y, P.m + i, 1).getMonth()]), { x: xx, y: cy + 0.12, w: cw / n * (n <= 12 ? 1 : 2), h: 0.24, fontSize: 9, color: '7F93B3' });
    }
    inP.forEach((ev) => {
      const d = parseIso(ev.date), mi = (d.getFullYear() - P.y) * 12 + d.getMonth() - P.m;
      const xx = cx0 + cw * (mi + (d.getDate() - 1) / dim(d.getFullYear(), d.getMonth())) / n;
      const cat = catMap[ev.cat] || CATS[0];
      c1.addShape('ellipse', { x: xx - 0.08, y: cy - 0.08, w: 0.16, h: 0.16, fill: { color: cat.id === 'okonomi' ? 'FFFFFF' : cat.hex }, line: { color: NAVY, width: 1.5 } });
    });

    const layRem = s.rem || 16, layTW = Math.max(240, s.tlW || 1000), layCol = layTW / n;
    const layCardW = Math.min(layTW - 4, Math.min(15 * layRem, Math.max(11.5 * layRem, layCol * 0.96)));
    const L = this.layout(s.events, P, layTW, layCardW, 3.25 * layRem, 0.375 * layRem, 0.375 * layRem);

    // 2 · Hele siden, slik den ser ut når detaljene er skjult
    if (shot && shot.data) {
      const sl = pptx.addSlide(); sl.background = { color: 'F9FAFB' };
      sl.addImage({ data: shot.data, x: shot.x, y: shot.y, w: shot.w, h: shot.h });
      page++;
    } else {
    const sl = pptx.addSlide(); sl.background = { color: 'FFFFFF' };
    // «Pptx format»: tidslinjen fyller hele 16:9-lysbildet (33,87 × 19,05 cm), akkurat som på skjermen
    const full = s.tlSize === 'ppt', SX = full ? 0 : X0, SW = full ? 13.333 : W;
    if (!full) head(sl, 'Tidslinje', periodLabel, outsideTxt);
    let lx = X0 + W;
    if (!full) CATS.slice().reverse().forEach((c) => {
      const tw = 0.2 + c.name.length * 0.068;
      lx -= tw;
      sl.addShape('ellipse', { x: lx, y: 0.86, w: 0.13, h: 0.13, fill: { color: c.hex }, line: { type: 'none' } });
      t(sl, c.name, { x: lx + 0.2, y: 0.8, w: tw, h: 0.25, fontSize: 9.5, color: G600 });
      lx -= 0.32;
    });
    // Skjermens mål (piksler) omregnet til tommer, slik at stabling og manuell plassering blir identisk
    const rem = s.rem || 16, TW = Math.max(240, s.tlW || 1000), sc = SW / TW, colWp = TW / n;
    const pt = (px) => Math.round(px * sc * 72 * 10) / 10;
    const cardHp = 3.25 * rem, gapVp = 0.375 * rem, padBp = 0.75 * rem, gapHp = 0.375 * rem;
    const cardWp = Math.min(TW - 4, Math.min(15 * rem, Math.max(11.5 * rem, colWp * 0.96)));
    const axisP = 4.5 * rem, boxP = s.tlSize === 'ppt' ? TW * SLIDE_RATIO : ({ middels: 20.5, hoy: 31.5, ekstra: 44 }[s.tlSize] || 20.5) * rem;
    const lanesP = Math.max(boxP - axisP, L.h + padBp * 2 + 2.25 * rem);
    const yTop = full ? 0 : 1.72, avail = full ? 7.5 : 6.84 - yTop, axisH = axisP * sc;
    let kv = 1, lanesH = lanesP * sc;
    if (lanesH + axisH > avail) { lanesH = avail - axisH; kv = lanesH / (lanesP * sc); }
    else lanesH = Math.max(lanesH, Math.min(avail, 3.7) - axisH);
    const fk = Math.max(0.7, Math.min(1, kv * 1.1));
    const rH = lanesH + axisH, rY = yTop + (avail - rH) / 2, aY = rY + lanesH;
    const colW = SW / n, wide = colWp >= 6 * rem, narrow = colWp < 3.5 * rem;
    // Én flate i hele feltet, samme hvite som på skjermen
    sl.addShape('rect', { x: SX, y: rY, w: SW, h: lanesH, fill: { color: 'FCFCFD' }, line: { type: 'none' } });
    seasonSegs(P).forEach((g) => {
      const S = SEASONS[g.si], sx = SX + g.start * colW;
      if (g.n * colWp >= 4.5 * rem) {
        const ph = 1.2 * rem * sc, pw = (2.1 + S.name.length * 0.6875 * 0.82) * rem * sc, px = sx + 0.5 * rem * sc, py = rY + 0.5 * rem * sc;
        sl.addShape('roundRect', { x: px, y: py, w: pw, h: ph, rectRadius: ph / 2, fill: { color: 'FFFFFF', transparency: 12 }, line: { type: 'none' } });
        const dd = 0.375 * rem * sc;
        sl.addShape('ellipse', { x: px + 0.5 * rem * sc, y: py + (ph - dd) / 2, w: dd, h: dd, fill: { color: S.dotHex }, line: { type: 'none' } });
        t(sl, S.name.toUpperCase(), { x: px + 1.25 * rem * sc, y: py, w: pw - 1.25 * rem * sc, h: ph, fontSize: pt(0.6875 * rem), bold: true, color: G500, charSpacing: 1, valign: 'middle' });
      }
    });
    // Månedslinjer, akse og kvartaler
    for (let i = 0; i < n; i++) {
      const d = new Date(P.y, P.m + i, 1), m = d.getMonth(), xx = SX + i * colW;
      const yb = i > 0 && m === 0, qs = m % 3 === 0;
      if (i > 0) sl.addShape('line', { x: xx, y: rY, w: 0, h: rH, line: { color: yb ? B300 : 'F2F4F7', width: 0.75 } });
      const pad = (narrow ? 0.25 : 0.75) * rem * sc;
      const fsz = (narrow ? 0.8125 : (wide ? 1 : 0.9375)) * rem;
      t(sl, cap(wide ? MN[m] : MS[m]), { x: xx + pad, y: aY + axisH * 0.2, w: colW - pad, h: axisH * 0.32, fontSize: pt(fsz), bold: true, color: NAVY, valign: 'middle', wrap: false });
      const sub = (i === 0 || m === 0) ? (colWp < 5.5 * rem || !qs ? String(d.getFullYear()) : d.getFullYear() + ' · Q' + (m / 3 + 1)) : (qs ? 'Q' + (m / 3 + 1) : '');
      if (sub) t(sl, sub, { x: xx + pad, y: aY + axisH * 0.52, w: Math.max(colW - pad, 0.6), h: axisH * 0.28, fontSize: pt(0.75 * rem), bold: yb, color: yb ? BLUE : G500, valign: 'middle', wrap: false });
    }
    sl.addShape('line', { x: SX, y: aY, w: SW, h: 0, line: { color: G200, width: 0.75 } });
    if (!full) sl.addShape('rect', { x: SX, y: rY, w: SW, h: rH, fill: { type: 'none' }, line: { color: G200, width: 0.75 } });
    // I dag
    if (today >= ps && today < pEnd) {
      const mi = (today.getFullYear() - P.y) * 12 + today.getMonth() - P.m;
      const txp = colWp * (mi + (today.getDate() - 1) / dim(today.getFullYear(), today.getMonth()));
      sl.addShape('line', { x: SX + txp * sc, y: rY, w: 0, h: rH, line: { color: BLUE, width: 1 } });
      const lxp = Math.max(2, Math.min(txp - 1.1 * rem, TW - 3 * rem)), ph = 1.2 * rem * sc;
      sl.addShape('roundRect', { x: SX + lxp * sc, y: aY - ph / 2, w: 2.3 * rem * sc, h: ph, rectRadius: ph / 2, fill: { color: BLUE }, line: { type: 'none' } });
      t(sl, 'I dag', { x: SX + lxp * sc, y: aY - ph / 2, w: 2.3 * rem * sc, h: ph, fontSize: pt(0.6875 * rem), bold: true, color: 'FFFFFF', align: 'center', valign: 'middle' });
    }
    // Bokser
    if (!L.vis.length) t(sl, 'Ingen hendelser i perioden', { x: SX, y: rY + lanesH / 2 - 0.2, w: SW, h: 0.4, fontSize: 14, color: G400, align: 'center' });
    const clip = (str, wIn, fpt) => { const max = Math.max(4, Math.floor(wIn * 72 / (fpt * 0.56))); return str.length > max ? str.slice(0, max - 1).trimEnd() + '…' : str; };
    L.vis.forEach((v) => {
      const ev = v.ev, cat = catMap[ev.cat] || CATS[0];
      const cw = cardWp * sc, ch = cardHp * sc * kv;
      const x = SX + v.x * sc, y = aY - (padBp + v.b) * sc * kv - ch;
      sl.addShape('roundRect', { x: x, y: y, w: cw, h: ch, rectRadius: Math.min(0.625 * rem * sc, ch / 3), fill: { color: 'FFFFFF' }, line: { color: G200, width: 0.75 }, shadow: { type: 'outer', color: '101828', opacity: 0.1, blur: 3, offset: 1, angle: 90 } });
      const dot = 2 * rem * sc * Math.min(1, kv * 1.15), dx = x + 0.5 * rem * sc, dy = y + (ch - dot) / 2;
      sl.addShape('ellipse', { x: dx, y: dy, w: dot, h: dot, fill: { color: cat.hex }, line: { type: 'none' } });
      const ic = A.icons && A.icons[ev.icon];
      if (ic) sl.addImage({ data: ic, x: dx + dot * 0.25, y: dy + dot * 0.25, w: dot * 0.5, h: dot * 0.5 });
      const meta = [fmtShort(v.d), ev.amount !== '' ? fmtKr(ev.amount) : '', OWNER_LABEL[ev.owner] || ''].filter(Boolean).join(' · ');
      const tx = dx + dot + 0.5 * rem * sc, tw = x + cw - 0.6 * rem * sc - tx;
      const f1 = pt(0.9375 * rem) * fk, f2 = pt(0.75 * rem) * fk;
      t(sl, [{ text: clip(ev.title, tw, f1), options: { fontSize: f1, bold: true, color: NAVY, breakLine: true } }, { text: clip(meta, tw, f2), options: { fontSize: f2, color: G600 } }], { x: tx, y: y, w: tw, h: ch, valign: 'middle', paraSpaceAfter: 0, lineSpacingMultiple: 1.05, wrap: false });
    });
    if (full) page++; else footer(sl);
    }

    // 3+ · Oversikt
    const rows = L.vis.slice().sort((a, b) => a.d - b.d);
    const per = 10, cw2 = [1.75, 3.1, 2.15, 1.35, 1.6, W - 9.95];
    const bNone = { type: 'none' }, bLine = { pt: 0.75, color: G200 };
    for (let p0 = 0; p0 < rows.length; p0 += per) {
      const ts = pptx.addSlide(); ts.background = { color: 'FFFFFF' };
      const pages = Math.ceil(rows.length / per);
      head(ts, 'Hendelser', 'Oversikt over hendelser', periodLabel + (pages > 1 ? '  ·  side ' + (p0 / per + 1) + ' av ' + pages : ''));
      const hc = (txt, al) => ({ text: txt.toUpperCase(), options: Object.assign({}, base, { fontSize: 9, bold: true, color: G500, charSpacing: 1, fill: { color: 'F9FAFB' }, border: [bNone, bNone, { pt: 1, color: G300 }, bNone], align: al || 'left', valign: 'middle', margin: [0, 0.1, 0, 0.1] }) });
      const tbl = [[hc('Dato'), hc('Hendelse'), hc('Kategori'), hc('Ansvarlig'), hc('Beløp', 'right'), hc('Notat')]];
      rows.slice(p0, p0 + per).forEach((v) => {
        const ev = v.ev, cat = catMap[ev.cat] || CATS[0];
        const o = (extra) => Object.assign({}, base, { fontSize: 11, color: NAVY, border: [bNone, bNone, bLine, bNone], valign: 'middle', margin: [0, 0.1, 0, 0.1] }, extra || {});
        tbl.push([
          { text: fmtLong(v.d), options: o({ color: G600 }) },
          { text: ev.title, options: o({ bold: true }) },
          { text: [{ text: '●  ', options: { color: cat.hex, fontSize: 11 } }, { text: cat.name, options: { color: NAVY } }], options: o() },
          { text: OWNER_LABEL[ev.owner] || '–', options: o({ color: G600 }) },
          { text: ev.amount !== '' ? fmtKr(ev.amount) : '–', options: o({ align: 'right' }) },
          { text: ev.note || '', options: o({ fontSize: 9.5, color: G600 }) }
        ]);
      });
      ts.addTable(tbl, { x: X0, y: 1.8, w: W, colW: cw2, rowH: [0.38].concat(rows.slice(p0, p0 + per).map(() => 0.46)), autoPage: false });
      footer(ts);
    }

    const name = this.fileName('pptx');
    pptx.write({ outputType: 'blob' }).then((blob) => {
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a'); a.href = url; a.download = name; a.style.display = 'none';
      document.body.appendChild(a); a.click(); a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 4000);
      this._pptxOk = name;
      this.toastMsg('PowerPoint-filen er lastet ned');
    }).catch(() => this.toastMsg('PowerPoint-eksporten feilet. Prøv igjen.'));
  }
  pickImport() { this.setState({ menu: false }); if (this.fileEl) this.fileEl.click(); }
  onFile(e) {
    const f = e.target.files && e.target.files[0]; const input = e.target;
    if (!f) return;
    const rd = new FileReader();
    rd.onload = () => {
      try {
        const p = JSON.parse(String(rd.result));
        if (!p || !Array.isArray(p.events)) throw new Error('format');
        const s = this.state;
        const d = this.sanitize(p, { client: s.client, period: s.period, events: [], customTypes: [] });
        this.commit(d.events, d.customTypes, { client: d.client, period: d.period });
        this.toastMsg('Planen er importert · ' + d.events.length + (d.events.length === 1 ? ' hendelse' : ' hendelser'));
      } catch (err) { this.toastMsg('Filen kunne ikke leses som en plan'); }
      input.value = '';
    };
    rd.readAsText(f);
  }
  enterPresent() {
    this.setState({ present: true, menu: false, customOpen: false, edit: null, nt: null });
    try { const el = document.documentElement; if (el.requestFullscreen) { const p = el.requestFullscreen(); if (p && p.then) p.then(() => { this.fs = true; }).catch(() => {}); } } catch (e) {}
    this.refocus();
  }
  exitPresent() {
    this.setState({ present: false }); this.fs = false;
    try { if (document.fullscreenElement && document.exitFullscreen) document.exitFullscreen(); } catch (e) {}
    this.refocus();
  }
  onFs() { if (!document.fullscreenElement && this.fs) { this.fs = false; if (this.state.present) this.setState({ present: false }); } }

  layout(events, P, W, cardW, cardH, gapH, gapV) {
    const n = P.n, colW = W / n;
    const ps = new Date(P.y, P.m, 1), pe = new Date(P.y, P.m + n, 1);
    const vis = []; let before = 0, after = 0;
    events.forEach((ev, idx) => {
      const d = parseIso(ev.date);
      if (d < ps) { before++; return; }
      if (d >= pe) { after++; return; }
      const mi = (d.getFullYear() - P.y) * 12 + (d.getMonth() - P.m);
      let x = mi * colW + ((d.getDate() - 1) / dim(d.getFullYear(), d.getMonth())) * colW;
      x = Math.max(0, Math.min(x, W - cardW - 0.001));
      vis.push({ ev: ev, idx: idx, x: x, d: d });
    });
    // Manuelt plasserte bokser står der de er satt; de andre legger seg nederst og stables ved overlapp
    const placed = [], e = 0.001;
    vis.forEach((v) => {
      if (typeof v.ev.lift === 'number') { v.manual = true; v.b = v.ev.lift * cardH; placed.push({ x1: v.x, x2: v.x + cardW, y1: v.b, y2: v.b + cardH }); }
    });
    vis.filter((v) => !v.manual).sort((a, b) => a.x - b.x || a.idx - b.idx).forEach((v) => {
      let L = 0;
      for (; L < 300; L++) {
        const y1 = L * (cardH + gapV), y2 = y1 + cardH;
        if (!placed.some((r) => r.x1 < v.x + cardW + gapH - e && v.x < r.x2 + gapH - e && r.y1 < y2 + gapV - e && y1 < r.y2 + gapV - e)) break;
      }
      v.b = L * (cardH + gapV);
      placed.push({ x1: v.x, x2: v.x + cardW, y1: v.b, y2: v.b + cardH });
    });
    const h = vis.reduce((m, v) => Math.max(m, v.b + cardH), 0);
    return { vis: vis, before: before, after: after, h: h };
  }

  stats(L, catMap) {
    const vis = L.vis, cnt = vis.length, other = L.before + L.after;
    const today = parseIso(iso(new Date()));
    const up = this.state.events.map((e) => ({ e: e, d: parseIso(e.date) })).filter((x) => x.d >= today).sort((a, b) => a.d - b.d)[0];
    const withAmt = vis.filter((v) => v.ev.amount !== '' && !isNaN(Number(v.ev.amount)));
    const sum = withAmt.reduce((a, v) => a + Number(v.ev.amount), 0);
    const counts = {}; vis.forEach((v) => { counts[v.ev.cat] = (counts[v.ev.cat] || 0) + 1; });
    let days = 0; if (up) days = Math.round((up.d - today) / 86400000);
    return {
      count: String(cnt),
      countSub: other ? '+ ' + other + ' utenfor perioden' : '',
      catsShow: CATS.filter((c) => c.id !== 'risiko' || counts[c.id]).map((c, i) => ({ name: c.id === 'okonomi' ? 'Økonomiske hendelser' : c.name, color: c.color, count: String(counts[c.id] || 0), sep: i ? '1px solid var(--gray-200)' : 'none' })),
      next: up ? up.e.title : 'Ingen planlagt',
      nextSub: up ? fmtLong(up.d) + (days === 0 ? ' · i dag' : days === 1 ? ' · i morgen' : ' · om ' + days + ' dager') : 'Legg inn neste møte i planen',
      sum: withAmt.length ? fmtKr(sum) : '–',
      sumSub: withAmt.length ? 'Fordelt på ' + withAmt.length + (withAmt.length === 1 ? ' hendelse' : ' hendelser') : 'Legg til beløp ved å klikke på en hendelse',
      cats: CATS.map((c) => ({ name: c.name, color: c.color, count: String(counts[c.id] || 0), fg: counts[c.id] ? 'var(--gray-700)' : 'var(--gray-400)', op: counts[c.id] ? '1' : '0.35' }))
    };
  }
  renderVals() {
    const s = this.state, rem = s.rem || 16, P = s.period, n = P.n;
    const W = Math.max(240, s.tlW || 1000), colW = W / n;
    const editable = !s.present;
    const catMap = {}; CATS.forEach((c) => { catMap[c.id] = c; });
    const types = BASE.concat(s.customTypes);
    const now = new Date();
    const pe = new Date(P.y, P.m + n - 1, 1);
    const periodLabel = cap(MN[P.m]) + ' ' + P.y + ' – ' + MN[pe.getMonth()] + ' ' + pe.getFullYear();

    const wide = colW >= 6 * rem, narrow = colW < 3.5 * rem;
    const months = [];
    for (let i = 0; i < n; i++) {
      const d = new Date(P.y, P.m + i, 1), m = d.getMonth();
      const yb = i > 0 && m === 0;
      const qs = m % 3 === 0;
      months.push({
        name: wide ? cap(MN[m]) : cap(MS[m]),
        year: (i === 0 || m === 0) ? (colW < 5.5 * rem || !qs ? String(d.getFullYear()) : d.getFullYear() + ' · Q' + (m / 3 + 1)) : (qs ? 'Q' + (m / 3 + 1) : ''),
        yc: yb ? 'var(--blue-main)' : 'var(--gray-500)',
        yw: yb ? '600' : '500',
        fs: narrow ? '0.8125rem' : (wide ? '1rem' : '0.9375rem'),
        pad: narrow ? '0.25rem' : '0.75rem',
        border: i === 0 ? 'none' : (yb ? '1px solid var(--blue-300)' : '1px solid var(--gray-100)'),
        bg: 'transparent'
      });
    }

    const cardScale = this.cardScale();
    const cardH = 3.25 * rem * cardScale, gapV = 0.375 * rem, padB = 0.75 * rem, gapH = 0.375 * rem;
    const cardW = Math.min(W - 4, Math.min(15 * rem, Math.max(11.5 * rem, colW * 0.96)) * cardScale);
    const L = this.layout(s.events, P, W, cardW, cardH, gapH, gapV);
    const dv = s.drag;
    const cards = L.vis.map((v) => {
      const ev = v.ev, cat = catMap[ev.cat] || CATS[0];
      const meta = [fmtShort(v.d), ev.amount !== '' ? fmtKr(ev.amount) : '', OWNER_LABEL[ev.owner] || ''].filter(Boolean).join(' · ');
      const moving = dv && dv.kind === 'move' && dv.id === ev.id;
      const mark = useMark(ev.icon, ev.typeId, ev.title);
      return {
        left: v.x.toFixed(1), bottom: (padB + v.b).toFixed(1), w: cardW.toFixed(1), h: cardH.toFixed(1), z: s.justPlaced === ev.id ? '3' : '1',
        title: ev.title, meta: meta, icon: mark ? 'sp-mark' : ev.icon, mark: mark, glyph: !mark, color: cat.color,
        aria: ev.title + ', ' + fmtLong(v.d) + (editable ? '. Trykk for å redigere' : ''),
        op: moving ? '0.35' : '1',
        anim: s.justPlaced === ev.id ? 'spSettle 260ms ease-out' : 'none',
        border: s.edit && s.edit.id === ev.id ? 'var(--blue-main)' : 'var(--gray-200)',
        cursor: editable ? 'grab' : 'default',
        padR: '0.75rem',
        canDelete: editable,
        down: (e) => this.startMove(ev, e),
        click: () => { if (this.suppress) { this.suppress = false; return; } this.openEdit(ev.id); },
        del: () => this.deleteEvent(ev.id)
      };
    });

    let ghost = { show: false, mark: false, glyph: true, icon: 'calendar' }, preview = { show: false };
    if (dv) {
      const t = dv.kind === 'new' ? dv.type : s.events.find((x) => x.id === dv.id);
      if (t) {
        const cat = catMap[t.cat] || CATS[0];
        const over = dv.over;
        const mark = useMark(t.icon, t.typeId || t.id, t.title);
        ghost = {
          show: true, left: dv.x.toFixed(1), top: dv.y.toFixed(1), w: cardW.toFixed(1), h: cardH.toFixed(1),
          title: t.title, icon: mark ? 'sp-mark' : t.icon, mark: mark, glyph: !mark, color: cat.color,
          meta: dv.slot ? fmtLong(parseIso(dv.slot.date)) : (over === 'library' ? 'Slipp for å fjerne' : 'Slipp på tidslinjen'),
          metaColor: dv.slot ? 'var(--blue-main)' : (over === 'library' ? 'var(--error-700)' : 'var(--gray-600)')
        };
        if (over === 'timeline' && dv.slot) {
          const sd = parseIso(dv.slot.date);
          const left = dv.slot.mi * colW + dv.slot.wk * colW / 4;
          let bx = dv.slot.mi * colW + ((sd.getDate() - 1) / dim(sd.getFullYear(), sd.getMonth())) * colW;
          bx = Math.max(0, Math.min(bx, W - cardW - 0.001));
          let b = 0;
          if (dv.kind === 'move' || typeof dv.slot.lift === 'number') b = (dv.slot.lift || 0) * cardH;
          else {
            const TL = this.layout(s.events.concat([{ id: '__ny', title: t.title, cat: t.cat, icon: t.icon, date: dv.slot.date, lift: null }]), P, W, cardW, cardH, gapH, gapV);
            const tv = TL.vis.find((v) => v.ev.id === '__ny'); b = tv ? tv.b : 0;
          }
          preview = {
            show: true, band: dv.kind === 'new', left: left.toFixed(1), width: Math.max(3, colW / 4).toFixed(1),
            boxLeft: bx.toFixed(1), bottom: (padB + b).toFixed(1), w: cardW.toFixed(1), h: cardH.toFixed(1),
            labelBottom: (padB + b + cardH + 0.375 * rem).toFixed(1), labelLeft: Math.max(4, Math.min(bx, W - 12 * rem)).toFixed(1),
            label: fmtLong(sd)
          };
        }
      }
    }
    const libHint = !!(dv && dv.kind === 'move');
    const libOver = !!(dv && dv.over === 'library');

    const ps0 = new Date(P.y, P.m, 1), pe0 = new Date(P.y, P.m + n, 1);
    const todayIn = now >= ps0 && now < pe0;
    let todayX = 0;
    if (todayIn) { const mi = (now.getFullYear() - P.y) * 12 + (now.getMonth() - P.m); todayX = mi * colW + ((now.getDate() - 1) / dim(now.getFullYear(), now.getMonth())) * colW; }

    const segOn = { bg: 'var(--white)', fg: 'var(--sp-navy)', sh: 'var(--shadow-sm)' };
    const segOff = { bg: 'transparent', fg: 'var(--gray-600)', sh: 'none' };
    const quick = [3, 6, 12].map((q) => Object.assign({ label: q + ' mnd', active: !P.custom && P.n === q, pick: () => this.setQuick(q) }, (!P.custom && P.n === q) ? segOn : segOff));

    const libTabs = CATS.map((c) => { const on = s.libCat === c.id; const n = types.filter((t) => t.cat === c.id).length; return { name: c.name, color: c.color, count: String(n), pick: () => this.setState({ libCat: c.id }), sel: on ? 'true' : 'false', bg: on ? 'var(--white)' : 'transparent', fg: on ? 'var(--sp-navy)' : 'var(--gray-600)', sh: on ? 'var(--shadow-xs)' : 'none', fw: on ? '600' : '500' }; });
    const groups = CATS.filter((c) => c.id === s.libCat).map((c) => ({
      name: c.name, color: c.color,
      items: types.filter((t) => t.cat === c.id).map((t) => ({
        title: t.title, icon: useMark(t.icon, t.id, t.title) ? 'sp-mark' : t.icon, mark: useMark(t.icon, t.id, t.title), glyph: !useMark(t.icon, t.id, t.title), color: c.color, soft: c.soft, custom: !!t.custom, padR: t.custom ? '2.375rem' : '0.875rem',
        down: (e) => this.startNew(t, e),
        click: (e) => {
          if (e && e.detail === 0 && !s.present) {
            const ev = { id: uid(), typeId: t.id, title: t.title, cat: t.cat, icon: t.icon, date: iso(new Date(P.y, P.m, 1)), amount: '', owner: '', note: '', lift: null };
            this.commit(this.state.events.concat([ev])); this.markPlaced(ev.id); this.toastMsg('«' + t.title + '» er lagt til i første måned');
          } else if (!this.suppress) this.toastMsg('Dra boksen inn på tidslinjen');
        },
        remove: () => this.removeType(t.id)
      }))
    }));

    const edit = s.edit ? (() => {
      const ev = s.events.find((x) => x.id === s.edit.id) || {}; const cat = catMap[ev.cat] || CATS[0];
      const mark = useMark(ev.icon, ev.typeId, ev.title);
      return Object.assign({}, s.edit, { catName: cat.name, color: cat.color, soft: cat.soft, icon: mark ? 'sp-mark' : (ev.icon || 'calendar'), mark: mark, glyph: !mark, manual: typeof ev.lift === 'number', auto: typeof ev.lift !== 'number' });
    })() : { title: '', date: '', amount: '', note: '', catName: '', color: '', soft: '', icon: 'calendar', mark: false, glyph: true, manual: false, auto: true };
    const owners = OWNERS.map((o) => Object.assign({ label: o[1], active: !!(s.edit && s.edit.owner === o[0]), pick: () => this.setState({ edit: Object.assign({}, this.state.edit, { owner: this.state.edit.owner === o[0] ? '' : o[0] }) }) }, (s.edit && s.edit.owner === o[0]) ? segOn : segOff));

    const nt = s.nt || { title: '', cat: 'moter', icon: 'calendar' };
    const catOpts = CATS.map((c) => ({ name: c.name, color: c.color, active: nt.cat === c.id, border: nt.cat === c.id ? 'var(--blue-main)' : 'var(--gray-300)', bg: nt.cat === c.id ? 'var(--blue-50)' : 'var(--white)', pick: () => this.setState({ nt: Object.assign({}, this.state.nt, { cat: c.id }) }) }));
    const ntColor = (catMap[nt.cat] || CATS[0]).color;
    const iconOpts = ICONS.map((ic) => ({ name: ic[0], label: ic[1], active: nt.icon === ic[0], border: nt.icon === ic[0] ? ntColor : 'var(--gray-200)', bg: nt.icon === ic[0] ? ntColor : 'var(--white)', fg: nt.icon === ic[0] ? 'var(--white)' : 'var(--gray-600)', pick: () => this.setState({ nt: Object.assign({}, this.state.nt, { icon: ic[0] }) }) }));

    // Utskrift (fast bredde 1000 px)
    const PW = 1000, pColW = PW / n, pCardW = Math.min(170, Math.max(112, pColW * 0.95));
    const PL = this.layout(s.events, P, PW, pCardW, 40, 6, 6);
    const pMonths = months.map((mo, i) => ({ name: pColW >= 70 ? cap(MN[new Date(P.y, P.m + i, 1).getMonth()]) : mo.name, year: mo.year, yc: mo.yc, border: mo.border }));
    const pCards = PL.vis.map((v) => { const mark = useMark(v.ev.icon, v.ev.typeId, v.ev.title); return { left: v.x.toFixed(1), bottom: (8 + v.b).toFixed(1), w: pCardW.toFixed(1), title: v.ev.title, icon: mark ? 'sp-mark' : v.ev.icon, mark: mark, glyph: !mark, color: (catMap[v.ev.cat] || CATS[0]).color, meta: [fmtShort(v.d), v.ev.amount !== '' ? fmtKr(v.ev.amount) : ''].filter(Boolean).join(' · ') }; });
    const pRows = PL.vis.slice().sort((a, b) => a.d - b.d).map((v) => ({ date: fmtLong(v.d), title: v.ev.title, cat: (catMap[v.ev.cat] || CATS[0]).name, owner: OWNER_LABEL[v.ev.owner] || '–', amount: v.ev.amount !== '' ? fmtKr(v.ev.amount) : '–', note: v.ev.note || '' }));
    const hiddenCount = PL.before + PL.after;

    const hasEvents = L.vis.length > 0;
    return {
      yes: true, zoom: (rem / 16).toFixed(4),
      setRoot: this.setRoot, setFile: this.setFile, setLib: this.setLib, setScroll: this.setScroll, stop: this.stop,
      onKey: this.onKey, onClient: this.onClient, onCf: this.onCf, onCt: this.onCt, onFile: this.onFile,
      editable: editable, present: s.present, capClass: s.capturing ? ' sp-capture' : '', screenW: s.capturing ? '1600px' : '100%', screenH: s.capturing ? '900px' : '100vh',
      client: s.client, clientShown: s.client.trim() || 'Plan',
      quick: quick, customActive: P.custom, customOpen: s.customOpen, custom: P.custom ? segOn : segOff,
      cf: s.cf, ct: s.ct, toggleCustom: this.toggleCustom, applyCustom: this.applyCustom,
      anyPop: s.menu || s.customOpen, closePops: this.closePops,
      undo: this.undo, redo: this.redo, noUndo: this.past.length === 0, noRedo: this.future.length === 0,
      undoOp: this.past.length ? '1' : '0.4', redoOp: this.future.length ? '1' : '0.4',
      save: this.save, toggleMenu: this.toggleMenu, menu: s.menu, printPlan: this.printPlan, exportJson: this.exportJson, pickImport: this.pickImport,
      enterPresent: this.enterPresent, exitPresent: this.exitPresent,
      periodLabel: periodLabel, periodLen: n + (n === 1 ? ' måned' : ' måneder'),
      prevMonth: this.prevMonth, nextMonth: this.nextMonth, toToday: this.toToday, showToday: editable && !todayIn,
      showBefore: L.before > 0, beforeText: L.before + (L.before === 1 ? ' hendelse før perioden' : ' hendelser før perioden'),
      showAfter: L.after > 0, afterText: L.after + (L.after === 1 ? ' hendelse etter perioden' : ' hendelser etter perioden'),
      savedText: s.savedAt,
      months: months, showWeeks: colW >= 4 * rem,
      todayShow: todayIn, todayX: todayX.toFixed(1), todayLabelX: Math.max(2, Math.min(todayX - 1.1 * rem, W - 3 * rem)).toFixed(1),
      stats: this.stats(L, catMap),
      tlBoxH: s.tlSize === 'ppt' ? (Math.min(W * SLIDE_RATIO, s.tlFit > 0 ? s.tlFit : W * SLIDE_RATIO) / rem).toFixed(4) + 'rem' : ({ middels: '20.5rem', hoy: '31.5rem', ekstra: '44rem' }[s.tlSize] || '20.5rem'),
      chromeOpen: !!s.chromeOpen, toggleChrome: this.toggleChrome, chromeTip: s.chromeOpen ? 'Skjul periode, eksport og bibliotek' : 'Vis periode, eksport og bibliotek', chromeIcon: s.chromeOpen ? 'hide' : 'show',
      statsOpen: !!s.statsOpen, toggleStats: () => this.toggleStats(), statsLabel: s.statsOpen ? 'Skjul nøkkeltall' : 'Vis nøkkeltall', statsIcon: s.statsOpen ? 'chevron-up' : 'chevron-down', statsBg: s.statsOpen ? 'var(--white)' : 'var(--gray-100)',
      sizes: [['ppt', 'Pptx format'], ['middels', 'Liten'], ['hoy', 'Høy'], ['ekstra', 'Ekstra høy']].map((z) => { const on = s.tlSize === z[0]; return { label: z[1], on: on ? 'true' : 'false', pick: () => this.setSize(z[0]), bg: on ? 'var(--white)' : 'transparent', fg: on ? 'var(--sp-navy)' : 'var(--gray-600)', fw: on ? '600' : '500', sh: on ? 'var(--shadow-xs)' : 'none' }; }),
      cardSizes: [['liten', 'Liten'], ['medium', 'Medium'], ['stor', 'Stor']].map((z) => { const on = (s.cardSize || 'liten') === z[0]; return { label: z[1], on: on ? 'true' : 'false', pick: () => this.setCardSize(z[0]), bg: on ? 'var(--white)' : 'transparent', fg: on ? 'var(--sp-navy)' : 'var(--gray-600)', fw: on ? '600' : '500', sh: on ? 'var(--shadow-xs)' : 'none' }; }),
      cardIcon: (2 * cardScale).toFixed(4) + 'rem', cardIconFs: cardScale.toFixed(4) + 'rem', cardTitleFs: (0.9375 * cardScale).toFixed(4) + 'rem', cardMetaFs: (0.75 * cardScale).toFixed(4) + 'rem',
      seasons: seasonSegs(P).map((g) => { const S = SEASONS[g.si]; return { left: (g.start / n * 100).toFixed(4), w: (g.n / n * 100).toFixed(4), bg: 'var(--gray-25)', dot: S.dot, name: g.n / n * W >= 4.5 * rem ? S.name : '' }; }),
      lanesH: Math.round(padB * 2 + L.h), cards: cards, setArea: this.setArea, resetLift: this.resetLift, exportPptx: this.exportPptx, exportIcs: this.exportIcs,
      preview: preview, ghost: ghost,
      empty: !hasEvents && !dv,
      emptyTitle: s.events.length ? 'Ingen hendelser i denne perioden' : 'Tidslinjen er tom', emptyHint: s.events.length > 0,
      emptyText: editable ? (s.events.length ? 'Endre perioden for å se de andre hendelsene, eller dra inn en ny fra biblioteket.' : 'Dra en hendelse fra biblioteket nedenfor opp på tidslinjen. Den legger seg i riktig uke.') : 'Avslutt fullskjerm for å legge inn hendelser.',
      libFull: editable && s.chromeOpen,
      groups: groups, libTabs: libTabs, openNew: this.openNew,
      libHint: libHint, libDropBorder: libOver ? 'var(--error-700)' : 'var(--error-border)', libDropBg: libOver ? 'var(--error-bg)' : 'rgba(255, 251, 250, 0.94)',
      libDropText: libOver ? 'Slipp for å fjerne' : 'Dra hit for å fjerne fra tidslinjen',
      editing: !!s.edit, edit: edit, owners: owners,
      onEditTitle: this.onEditTitle, onEditDate: this.onEditDate, onEditAmount: this.onEditAmount, onEditNote: this.onEditNote,
      closeEdit: this.closeEdit, saveEdit: this.saveEdit, deleteEdit: this.deleteEdit,
      newing: !!s.nt, nt: nt, onNtTitle: this.onNtTitle, catOpts: catOpts, iconOpts: iconOpts, closeNew: this.closeNew, saveNew: this.saveNew,
      toastShow: !!s.toast, toast: s.toast,
      printTitle: s.client.trim() ? 'Plan for ' + s.client.trim() : 'Plan',
      todayStr: pad2(now.getDate()) + '.' + pad2(now.getMonth() + 1) + '.' + now.getFullYear(),
      pMonths: pMonths, pCards: pCards, pLanesH: Math.max(170, Math.round(PL.h + 44)), pTodayX: (todayX / W * PW).toFixed(1), pTodayLabelX: Math.max(2, Math.min(todayX / W * PW - 18, PW - 48)).toFixed(1), pRows: pRows, pNoRows: pRows.length === 0,
      pHiddenShow: hiddenCount > 0, pHiddenText: hiddenCount + (hiddenCount === 1 ? ' hendelse ligger' : ' hendelser ligger') + ' utenfor perioden og er ikke vist.'
    };
  }
}

DCMount(Component, document.getElementById('root'));
