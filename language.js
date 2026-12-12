(() => {
  const dictionary = window.gamesTagalog;
  const key = 'games.language';
  let language = 'en';
  try { if (localStorage.getItem(key) === 'tl') language = 'tl'; } catch {}
  const bar = document.createElement('div');
  bar.className = 'language-bar';
  bar.translate = false;
  bar.innerHTML = '<label>Wika / Language <select aria-label="Wika / Language"><option value="en" lang="en">English</option><option value="tl" lang="tl">Tagalog</option></select></label> <span role="status"></span><button type="button" hidden>Subukan muli</button>';
  document.body.prepend(bar);
  const select = bar.querySelector('select'), status = bar.querySelector('[role=status]'), retry = bar.querySelector('button');
  const skip = 'script,style,textarea,input,pre,code,[contenteditable=true],[translate=no]';
  const attributes = ['title', 'placeholder', 'aria-label', 'alt'];
  const records = new WeakMap(), translations = new Map(), pending = new Map();
  let worker, batch, unavailable = false, timer;
  const formats = [
    [/^Grade (\d+)$/i, 'Baitang $1'], [/^Week (\d+)$/, 'Linggo $1'],
    [/^Question (\d+) of (\d+)$/, 'Tanong $1 sa $2'], [/^(\d+) of (\d+)$/, '$1 sa $2'],
    [/^Grade (\d+) player$/, 'Manlalaro sa Baitang $1'], [/^Grade (\d+) points$/, 'Puntos ng Baitang $1'],
    [/^Grade (\d+) · ([\d,]+) points$/, 'Baitang $1 · $2 puntos'],
    [/^Grade (\d+) · ([\d,]+) shared points$/, 'Baitang $1 · $2 pinagsamang puntos'],
    [/^Grade (\d+) math:$/, 'Matematika sa Baitang $1:'], [/^Controls and grade (\d+) skills$/, 'Mga kontrol at kasanayan sa Baitang $1'],
    [/^GRADE (\d+) CARD$/, 'KARD NG BAITANG $1'], [/^Start wave (\d+)$/, 'Simulan ang pag-atake $1'],
    [/^Pocket (\d+) · Grade (\d+) card$/, 'Bulsa $1 · Kard ng Baitang $2']
  ];

  function lookup(text) {
    const clean = text.trim().replace(/\s+/g, ' ');
    if (Object.hasOwn(dictionary, clean)) return dictionary[clean];
    const parts = clean.match(/^([^A-Za-zÀ-ž0-9]*)(.*?)([^A-Za-zÀ-ž0-9]*)$/u);
    if (parts && Object.hasOwn(dictionary, parts[2])) return parts[1] + dictionary[parts[2]] + parts[3];
    for (const [pattern, replacement] of formats) if (pattern.test(clean)) return clean.replace(pattern, replacement);
    if (clean.startsWith('Start ') && Object.hasOwn(dictionary, clean.slice(6))) return 'Simulan: ' + dictionary[clean.slice(6)];
    return translations.get(clean);
  }

  function fail() {
    unavailable = true;
    worker?.terminate(); worker = null; batch = null; pending.clear();
    status.textContent = 'Hindi ma-load ang salin. Ingles muna ang ilang teksto.';
    retry.hidden = false;
  }
  function pump() {
    if (language !== 'tl' || batch || !pending.size || unavailable) return;
    if (!worker) {
      try { worker = new Worker('language-worker.js', {type:'module'}); } catch { fail(); return; }
      status.textContent = 'Inihahanda ang salin sa device…';
      worker.onerror = fail;
      worker.onmessage = ({data}) => {
        if (typeof data.download === 'number') {
          status.textContent = 'Dina-download ang bahagi ng salin: ' + data.download + '%';
          return;
        }
        if (data.error || !Array.isArray(data.translations)) { fail(); return; }
        const completed = batch;
        batch = null;
        completed.forEach((source, i) => {
          const candidate = data.translations[i]?.trim();
          // Keep mathematical quantities intact when a model paraphrases a question.
          const mathTokens = s => (s.match(/\d+(?:[.,]\d+)*|[×÷=<>≤≥²³√%±₱]/g) || []).join('|');
          translations.set(source, candidate && mathTokens(candidate) === mathTokens(source) ? candidate : source);
          const callbacks = pending.get(source);
          pending.delete(source);
          callbacks?.forEach(fn => fn());
        });
        status.textContent = pending.size ? 'Isinasalin…' : '';
        pump();
      };
    }
    batch = Array.from(pending.keys()).slice(0, 4);
    worker.postMessage({texts:batch});
  }
  function request(source, update) {
    if (unavailable || !/[a-z]{2}/i.test(source) || /https?:\/\/|[\w.+-]+@[\w.-]+\.[a-z]+/i.test(source)) return;
    if (!pending.has(source)) pending.set(source, new Set());
    if (update) pending.get(source).add(update);
    if (!timer) timer = setTimeout(() => {timer = null; pump();}, 0);
  }
  function translateField(node, field) {
    const value = field ? node.getAttribute(field) : node.data;
    if (!value?.trim()) return;
    let fields = records.get(node);
    if (!fields) { fields = new Map(); records.set(node, fields); }
    let state = fields.get(field);
    if (!state || (value !== state.last && value !== state.source)) {
      state = {source:value, last:value};
      fields.set(field, state);
    }
    const original = state.source;
    let next = original;
    if (language === 'tl') {
      const rendered = lookup(original);
      if (rendered === undefined) {
        if (!state.update) state.update = () => {
          if (language === 'tl' && node.isConnected && fields.get(field) === state) translateField(node, field);
        };
        request(original.trim().replace(/\s+/g,' '), state.update);
      } else {
        next = original.replace(/\S[\s\S]*\S|\S/, () => rendered);
      }
    }
    state.last = next;
    if (value !== next) {
      if (field) node.setAttribute(field, next); else node.data = next;
    }
  }
  function scan(node) {
    if (node.nodeType === Node.TEXT_NODE) {
      const parent = node.parentElement;
      if (!parent || parent.closest(skip)) return;
      if (parent.tagName === 'OPTION' && !parent.hasAttribute('value')) parent.value = parent.textContent;
      translateField(node, '');
    } else if (node.nodeType === Node.ELEMENT_NODE) {
      if (node.closest('[translate=no],script,style,pre,code,[contenteditable=true]')) return;
      for (const field of attributes) if (node.hasAttribute(field)) translateField(node, field);
      if (!node.matches(skip)) node.childNodes.forEach(scan);
    }
  }
  const observer = new MutationObserver(changes => {
    if (language !== 'tl') return;
    for (const change of changes) {
      if (change.type === 'childList') change.addedNodes.forEach(scan);
      else if (change.type === 'characterData') scan(change.target);
      else if (!change.target.closest('[translate=no]')) translateField(change.target, change.attributeName);
    }
  });
  function apply(next) {
    language = next === 'tl' ? 'tl' : 'en';
    document.documentElement.lang = language; select.value = language;
    if (language === 'en') {
      worker?.terminate(); worker = null; batch = null; pending.clear(); unavailable = false;
      status.textContent = ''; retry.hidden = true;
    }
    scan(document.body); scan(document.querySelector('title'));
    window.dispatchEvent(new Event('resize'));
  }
  select.onchange = () => { try {localStorage.setItem(key, select.value);} catch {} apply(select.value); };
  retry.onclick = () => { unavailable = false; retry.hidden = true; apply('tl'); };
  window.addEventListener('storage', e => {if (e.key === key) apply(e.newValue);});
  observer.observe(document.body,{subtree:true,childList:true,characterData:true,attributes:true,attributeFilter:attributes});
  // Canvas-rendered labels use the same translations as menus and instructions.
  const drawText = CanvasRenderingContext2D.prototype.fillText;
  CanvasRenderingContext2D.prototype.fillText = function(text, ...args) {
    if (language === 'tl' && typeof text === 'string') {
      const translated = lookup(text);
      if (translated !== undefined) text = translated;
      else if (!/[0-9]/.test(text)) request(text.trim().replace(/\s+/g,' '));
    }
    return drawText.call(this, text, ...args);
  };
  if (language === 'tl') apply(language);
})();
