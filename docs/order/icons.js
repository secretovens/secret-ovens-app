/* Secret Ovens — one icon set for the customer and rider apps.
   Emojis look different on every phone (Samsung, Xiaomi, iPhone). This swaps the UI emojis
   for clean line icons drawn here, so both apps look the same everywhere. Food pictures are untouched. */
(function () {
  var P = {
    pin: '<path d="M12 21s-7-6.2-7-11.5A7 7 0 0 1 19 9.5C19 14.8 12 21 12 21z"/><circle cx="12" cy="9.5" r="2.6"/>',
    scooter: '<circle cx="6" cy="17" r="2.6"/><circle cx="18" cy="17" r="2.6"/><path d="M8.6 17h6.8M15 7h2.5l2.2 7.4M6 14.5l2-5h5l2 7.5M10 9.5V7"/>',
    phone: '<path d="M5 3.5h3.2l1.6 4-2 1.3a11 11 0 0 0 5.4 5.4l1.3-2 4 1.6v3.2A2 2 0 0 1 16.4 19 14.5 14.5 0 0 1 3 5.6 2 2 0 0 1 5 3.5z"/>',
    star: '<path d="M12 3.5l2.6 5.3 5.9.9-4.3 4.1 1 5.8L12 16.9l-5.2 2.7 1-5.8-4.3-4.1 5.9-.9z" fill="#F2A93B" stroke="#E0941F"/>',
    card: '<rect x="3" y="5.5" width="18" height="13" rx="2.5"/><path d="M3 10h18M7 15h3"/>',
    clock: '<circle cx="12" cy="12" r="8.5"/><path d="M12 7.5V12l3 2"/>',
    gift: '<rect x="3.5" y="8.5" width="17" height="4" rx="1"/><path d="M5 12.5v7.5h14v-7.5M12 8.5V20M12 8.5S9.5 4 7.5 5.2 9 8.5 12 8.5zm0 0s2.5-4.5 4.5-3.3S15 8.5 12 8.5z"/>',
    lock: '<rect x="5" y="10.5" width="14" height="10" rx="2.5"/><path d="M8 10.5V7.8a4 4 0 0 1 8 0v2.7"/>',
    bag: '<path d="M5 8h14l-1.2 12H6.2z"/><path d="M9 8V6.5a3 3 0 0 1 6 0V8"/>',
    pan: '<circle cx="10" cy="13" r="6.5"/><path d="M16 11.5l5-2.5"/><path d="M8 12.5c.8-1 2.2-1 3 0" />',
    signal: '<path d="M5 18.5v-2M9.5 18.5v-5M14 18.5v-8M18.5 18.5v-11"/>',
    repeat: '<path d="M4 11V9.5A3.5 3.5 0 0 1 7.5 6H19l-3-3M20 13v1.5a3.5 3.5 0 0 1-3.5 3.5H5l3 3"/>',
    receipt: '<path d="M6 3h12v18l-2-1.4-2 1.4-2-1.4-2 1.4-2-1.4L6 21z"/><path d="M9 8h6M9 12h6M9 16h3"/>',
    hand: '<path d="M8 13V6.5a1.5 1.5 0 0 1 3 0V12M11 11V5a1.5 1.5 0 0 1 3 0v6M14 11V6.5a1.5 1.5 0 0 1 3 0V14a6 6 0 0 1-6 6h-.5a6 6 0 0 1-4.8-2.4L3.8 15a1.5 1.5 0 0 1 2.4-1.8L8 15"/>',
    sparkle: '<path d="M12 3.5l1.8 5 5 1.8-5 1.8-1.8 5-1.8-5-5-1.8 5-1.8zM18.5 15.5l.8 2 2 .8-2 .8-.8 2-.8-2-2-.8 2-.8z"/>',
    home: '<path d="M4 11l8-6.5 8 6.5v8.5a1 1 0 0 1-1 1h-4.5v-6h-5v6H5a1 1 0 0 1-1-1z"/>',
    bell: '<path d="M6 16.5V11a6 6 0 0 1 12 0v5.5l1.5 2h-15zM10 20.5a2 2 0 0 0 4 0"/>',
    download: '<rect x="6.5" y="2.5" width="11" height="19" rx="2.5"/><path d="M12 7.5v6.5M9.3 11.5L12 14l2.7-2.5M10.5 18.5h3"/>',
    save: '<path d="M5 3.5h11l3 3V20a.5.5 0 0 1-.5.5h-13A.5.5 0 0 1 5 20z"/><path d="M8 3.5V8h7V3.5M8 20.5v-6h8v6"/>',
    bolt: '<path d="M13.5 2.5L5 13.5h6l-1 8 8.5-11h-6z"/>',
    cash: '<rect x="2.5" y="6" width="19" height="12" rx="2"/><circle cx="12" cy="12" r="2.8"/><path d="M6 9.5v5M18 9.5v5"/>',
    chat: '<path d="M4.5 5.5h15v10h-9l-4.5 4v-4h-1.5z"/>',
    fire: '<path d="M12 21a6.5 6.5 0 0 0 6.5-6.5c0-4-3.5-6.5-4-10-2.5 1.5-4 4-3.5 6.5-1-.5-2-1.6-2.2-3C7 10 5.5 12.2 5.5 14.5A6.5 6.5 0 0 0 12 21z"/>',
    note: '<path d="M5.5 3.5h9l4 4v13h-13z"/><path d="M14.5 3.5v4h4M8.5 12h7M8.5 16h5"/>',
    pencil: '<path d="M4 20l1-4.5L15.5 5a2.1 2.1 0 0 1 3 3L8 18.5z"/><path d="M13.5 7l3 3"/>',
    brief: '<rect x="3.5" y="7.5" width="17" height="12" rx="2"/><path d="M9 7.5V5.5h6v2M3.5 12.5h17"/>',
    doc: '<path d="M6 3h8.5L19 7.5V21H6z"/><path d="M14 3v5h5"/>',
    door: '<path d="M5.5 21V4.5a1 1 0 0 1 1-1h11a1 1 0 0 1 1 1V21M3 21h18"/><circle cx="15" cy="12.5" r="1" fill="currentColor"/>',
    ok: '<circle cx="12" cy="12" r="9" fill="#12804A" stroke="#12804A"/><path d="M8 12.3l2.8 2.8L16.3 9.5" stroke="#fff"/>',
    tap: '<path d="M10 13V5.5a1.5 1.5 0 0 1 3 0V11l4.6 1.2a2 2 0 0 1 1.4 2.4l-1.3 4.8a2 2 0 0 1-1.9 1.6H11a2 2 0 0 1-1.6-.8L6 15.5a1.5 1.5 0 0 1 2.1-2.1z"/>',
    dot: '<circle cx="12" cy="12" r="6" fill="#D93A2B" stroke="none"/>',
    globe: '<circle cx="12" cy="12" r="8.5"/><path d="M3.5 12h17M12 3.5c2.5 2.6 2.5 14.4 0 17M12 3.5c-2.5 2.6-2.5 14.4 0 17"/>',
    user: '<circle cx="12" cy="8.5" r="3.8"/><path d="M4.5 20.5a7.5 7.5 0 0 1 15 0"/>',
    road: '<path d="M8 3.5L4.5 20.5M16 3.5l3.5 17M12 5v2.5M12 10.5v3M12 16.5V19"/>',
    exit: '<path d="M14 4.5H6.5a1 1 0 0 0-1 1v13a1 1 0 0 0 1 1H14M10 12h10M17 8.5l3.5 3.5-3.5 3.5"/>',
    tag: '<path d="M3.5 12.5V4.5a1 1 0 0 1 1-1h8l8 8-9 9z"/><circle cx="8" cy="8" r="1.4" fill="currentColor"/>',
    leaf: '<path d="M5 19c0-8 5-13.5 14.5-14.5C19 14 13.5 19 5 19z"/><path d="M5 19c3.5-4 6.5-6.5 10-8.5"/>',
    party: '<path d="M4 20.5l4.5-12 7.5 7.5z"/><path d="M13 3.5c0 2-1.5 2.5-1.5 4.5M17 6l-2 2M20.5 11c-2 0-2.5 1.5-4.5 1.5"/>',
    map: '<path d="M9 4.5L3.5 6.5v13L9 17.5l6 2 5.5-2v-13L15 6.5z"/><path d="M9 4.5v13M15 6.5v13"/>',
    x: '<path d="M6.5 6.5l11 11M17.5 6.5l-11 11" stroke-width="2.4"/>',
    thumb: '<path d="M7.5 10.5v9h-3v-9zM7.5 10.5l4-7a2 2 0 0 1 2.6 2.4l-1 3.6h5.2a2 2 0 0 1 2 2.4l-1.4 6.6a2 2 0 0 1-2 1.5H7.5"/>',
    cloud: '<path d="M7 18.5a4.5 4.5 0 0 1-.6-9A6 6 0 0 1 18 10a4.3 4.3 0 0 1-.5 8.5z"/>'
  };
  var M = { '📍': 'pin', '📌': 'pin', '🛵': 'scooter', '🏍': 'scooter', '📞': 'phone', '⭐': 'star', '★': 'star', '💳': 'card',
    '⏱': 'clock', '⏰': 'clock', '🕐': 'clock', '🕰': 'clock', '⏳': 'clock', '🎁': 'gift', '🔒': 'lock', '🔐': 'lock', '🛍': 'bag', '🍳': 'pan',
    '📡': 'signal', '📶': 'signal', '🔁': 'repeat', '↻': 'repeat', '🧾': 'receipt', '👋': 'hand', '🎉': 'party', '✨': 'sparkle', '🏠': 'home', '🔔': 'bell',
    '📲': 'download', '💾': 'save', '⚡': 'bolt', '💵': 'cash', '💬': 'chat', '🔥': 'fire', '📝': 'note', '✎': 'pencil', '💼': 'brief',
    '📄': 'doc', '🚪': 'door', '✅': 'ok', '👆': 'tap', '🔴': 'dot', '🌐': 'globe', '👤': 'user', '🛣': 'road', '⎋': 'exit', '🏷': 'tag', '🌿': 'leaf',
    '💸': 'cash', '📋': 'receipt', '⏻': 'exit', '📜': 'doc', '↩': 'repeat', '☁': 'cloud', '🗺': 'map', '✖': 'x', '👌': 'thumb' };
  var keys = Object.keys(M).sort(function (a, b) { return b.length - a.length; }).map(function (k) { return k.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); });
  var RE = new RegExp('(' + keys.join('|') + ')\\uFE0F?', 'g'), TEST = new RegExp('(' + keys.join('|') + ')');
  var SKIP = { SCRIPT: 1, STYLE: 1, TEXTAREA: 1, INPUT: 1, OPTION: 1, SELECT: 1, TITLE: 1, SVG: 1, svg: 1, CODE: 1, NOSCRIPT: 1 };
  function svg(n) { return '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" focusable="false">' + P[n] + '</svg>'; }
  function fix(t) {
    var p = t.parentNode; if (!p || SKIP[p.nodeName] || (p.closest && p.closest('[data-noicon],svg'))) return;
    var s = t.nodeValue; if (!TEST.test(s)) return;
    var f = document.createDocumentFragment(), last = 0; RE.lastIndex = 0; var m;
    while ((m = RE.exec(s))) {
      if (m.index > last) f.appendChild(document.createTextNode(s.slice(last, m.index)));
      var n = M[m[1]], sp = document.createElement('span'); sp.className = 'ico ico-' + n; sp.setAttribute('aria-hidden', 'true'); sp.innerHTML = svg(n);
      f.appendChild(sp); last = m.index + m[0].length;
    }
    if (last < s.length) f.appendChild(document.createTextNode(s.slice(last)));
    p.replaceChild(f, t);
  }
  function walk(root) {
    if (!root) return; if (root.nodeType === 3) return fix(root); if (root.nodeType !== 1 || SKIP[root.nodeName]) return;
    var w = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, null), a = [], t; while ((t = w.nextNode())) if (TEST.test(t.nodeValue)) a.push(t);
    a.forEach(fix);
  }
  var css = document.createElement('style');
  css.textContent = '.ico{display:inline-flex!important;width:1.12em!important;height:1.12em!important;min-width:0!important;vertical-align:-.2em;flex:none;padding:0!important;margin:0!important;background:none!important;border:0!important;box-shadow:none!important;border-radius:0!important;position:static!important}.ico svg{width:100%;height:100%;display:block}' +
    '.ico-gift,.ico-party,.ico-sparkle{color:#E07B0F}.ico-pin{color:#D0402F}.ico-fire{color:#E2592A}.ico-leaf{color:#2E8B3A}';
  (document.head || document.documentElement).appendChild(css);
  var q = [], busy = false;
  function flush() { busy = false; var list = q; q = []; list.forEach(walk); }
  function start() {
    walk(document.body);
    new MutationObserver(function (ms) {
      ms.forEach(function (m) { if (m.type === 'characterData') q.push(m.target); else m.addedNodes.forEach(function (n) { q.push(n); }); });
      if (!busy) { busy = true; (window.requestAnimationFrame || setTimeout)(flush); }
    }).observe(document.body, { childList: true, subtree: true, characterData: true });
  }
  if (document.body) start(); else document.addEventListener('DOMContentLoaded', start);
  window.SO_ICON = svg;
})();
