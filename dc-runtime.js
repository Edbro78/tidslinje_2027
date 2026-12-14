/*
 * dc-runtime.js
 * En liten, frittstående motor som tegner malen (template.js) med React.
 * Den forstår det malen bruker:
 *   {{navn}} og {{a.b}}            – verdier fra Component.renderVals()
 *   <sc-if value="{{x}}">          – vis innholdet bare når x er sann
 *   <sc-for list="{{xs}}" as="x">  – gjenta innholdet for hvert element
 *   <x-import component-from-global-scope="Navnerom.Komponent" ...>
 *                                  – komponent fra designsystemets bundle.js
 *   ref="{{fn}}", onClick="{{fn}}" – funksjoner fra renderVals()
 * Komponenten (app.js) arver fra DCLogic, som er en vanlig React.Component.
 */
(function () {
  'use strict';
  const h = React.createElement;

  // ---------- 1. En tolerant HTML-parser (uten nettleserens tabell-regler) ----------
  const VOID = new Set(['area', 'base', 'br', 'col', 'embed', 'hr', 'img', 'input', 'link', 'meta', 'source', 'track', 'wbr']);
  const decoder = document.createElement('textarea');
  const decode = (s) => (s.indexOf('&') < 0 ? s : ((decoder.innerHTML = s), decoder.value));

  function parse(src) {
    const root = { tag: '#root', attrs: {}, children: [] };
    const stack = [root];
    const re = /<!--[\s\S]*?-->|<\/([a-zA-Z][\w-]*)\s*>|<([a-zA-Z][\w-]*)((?:\s+[^\s=>\/]+(?:\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+))?)*)\s*(\/?)>/g;
    let last = 0, m;
    const text = (t) => { if (t) stack[stack.length - 1].children.push({ text: t }); };
    while ((m = re.exec(src))) {
      text(src.slice(last, m.index));
      last = re.lastIndex;
      if (m[0].startsWith('<!--')) continue;
      if (m[1]) { // sluttag
        const tag = m[1].toLowerCase();
        for (let i = stack.length - 1; i > 0; i--) if (stack[i].tag === tag) { stack.length = i; break; }
        continue;
      }
      const tag = m[2].toLowerCase(), attrs = {};
      const ar = /([^\s=>\/]+)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]+)))?/g;
      let a;
      while ((a = ar.exec(m[3] || ''))) attrs[a[1]] = decode(a[2] ?? a[3] ?? a[4] ?? '');
      const node = { tag, attrs, children: [] };
      stack[stack.length - 1].children.push(node);
      if (!VOID.has(tag) && !m[4]) stack.push(node);
    }
    text(src.slice(last));
    return root;
  }

  // ---------- 2. Verdier: {{sti}} ----------
  const HOLE = /\{\{\s*([^}]*?)\s*\}\}/g;
  const ONLY = /^\{\{\s*([^}]*?)\s*\}\}$/;
  function lookup(path, scope) {
    if (path === 'true') return true;
    if (path === 'false') return false;
    let v = scope;
    for (const k of path.split('.')) { if (v == null) return undefined; v = v[k]; }
    return v;
  }
  function value(raw, scope) {
    const one = ONLY.exec(raw);
    if (one) return lookup(one[1], scope);
    return raw.replace(HOLE, (_, p) => { const v = lookup(p, scope); return v == null ? '' : String(v); });
  }

  // ---------- 3. style="..." → React-stilobjekt ----------
  function styleObj(str) {
    const out = {};
    let depth = 0, cur = '';
    const parts = [];
    for (const ch of str) {
      if (ch === '(') depth++;
      if (ch === ')') depth--;
      if (ch === ';' && depth === 0) { parts.push(cur); cur = ''; } else cur += ch;
    }
    parts.push(cur);
    for (const p of parts) {
      const i = p.indexOf(':');
      if (i < 0) continue;
      const k = p.slice(0, i).trim(), v = p.slice(i + 1).trim();
      if (!k) continue;
      out[k.startsWith('--') ? k : k.replace(/-([a-z])/g, (_, c) => c.toUpperCase())] = v;
    }
    return out;
  }

  const camel = (s) => s.replace(/-([a-z])/g, (_, c) => c.toUpperCase());
  const SKIP = new Set(['hint-placeholder-count', 'hint-placeholder-val']);

  function props(node, scope, isComponent) {
    const p = {};
    for (const [k, raw] of Object.entries(node.attrs)) {
      if (SKIP.has(k) || k === 'component-from-global-scope') continue;
      let v = value(raw, scope);
      if (k === 'style') { p.style = typeof v === 'string' ? styleObj(v) : v; continue; }
      if (k === 'class') { p.className = v; continue; }
      if (k === 'ref') { if (typeof v === 'function') p.ref = v; continue; }
      if (isComponent) { p[camel(k)] = v; continue; }
      if (k.startsWith('aria-') || k.startsWith('data-')) { p[k] = v == null ? undefined : String(v); continue; }
      p[k] = v;
    }
    // Kontrollerte felt uten onChange: gjør dem skrivebeskyttede for React
    if (!isComponent && 'value' in p && !p.onChange && (node.tag === 'input' || node.tag === 'textarea')) p.readOnly = true;
    return p;
  }

  // ---------- 4. Tre → React-elementer ----------
  function renderChildren(children, scope, keyBase) {
    const out = [];
    children.forEach((c, i) => {
      const r = renderNode(c, scope, keyBase + '.' + i);
      if (r == null || r === false) return;
      if (Array.isArray(r)) out.push(...r); else out.push(r);
    });
    return out;
  }

  function renderNode(node, scope, key) {
    if (node.text != null) {
      if (/^\s*$/.test(node.text) && node.text.indexOf('\n') >= 0) return null; // formateringsluft
      return value(decode(node.text), scope);
    }
    const t = node.tag;
    if (t === 'sc-if') {
      return value(node.attrs.value || '', scope) ? h(React.Fragment, { key }, ...renderChildren(node.children, scope, key)) : null;
    }
    if (t === 'sc-for') {
      const list = value(node.attrs.list || '', scope) || [];
      const as = node.attrs.as || 'item';
      return list.map((item, i) => h(React.Fragment, { key: key + ':' + i }, ...renderChildren(node.children, Object.assign(Object.create(scope), { [as]: item }), key + ':' + i)));
    }
    if (t === 'x-import') {
      const ref = node.attrs['component-from-global-scope'] || '';
      const [ns, name] = ref.split('.');
      const Comp = window[ns] && window[ns][name];
      if (!Comp) { console.warn('Fant ikke komponent', ref); return null; }
      const p = props(node, scope, true); p.key = key;
      const kids = renderChildren(node.children, scope, key);
      return h(Comp, p, ...(kids.length ? kids : []));
    }
    if (t === 'helmet') return null;
    const p = props(node, scope, false); p.key = key;
    if (VOID.has(t)) return h(t, p);
    return h(t, p, ...renderChildren(node.children, scope, key));
  }

  // ---------- 5. DCLogic og oppstart ----------
  let TREE = null;
  class DCLogic extends React.Component {
    render() {
      if (!TREE) TREE = parse(window.DC_TEMPLATE);
      const vals = this.renderVals();
      return h(React.Fragment, null, ...renderChildren(TREE.children, vals, 'r'));
    }
  }
  window.DCLogic = DCLogic;
  window.DCMount = function (Component, el) {
    ReactDOM.createRoot(el).render(h(Component, {}));
  };
})();
