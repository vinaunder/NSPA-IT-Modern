/*
 * NSPA navigation for CLASSIC pages (NspaMinimal.master).
 *
 * Reads the same "Global Navigation" list as the SPFx Application Customizer
 * (model: src/models/navigation/NavigationLink.ts) and fills:
 *   <nav id="nspaGlobalNav" data-nav-web="/" data-nav-list="Lists/GlobalNavigation">
 *     <ul id="nspaNavList">…</ul>          ← area "Global navigation"
 *   <ul id="nspaFooterLinks">…</ul>        ← area "Footer"
 * The links already in the master page stay as the fallback (list missing / no access).
 *
 * ES5 only (IE11). Text is set with textContent and URLs are filtered: list content is never
 * injected as HTML.
 */
(function () {
  'use strict';

  var CACHE_MINUTES = 10; // same as NavigationService.ts
  var nav = document.getElementById('nspaGlobalNav');
  if (!nav) { return; }

  var web = (nav.getAttribute('data-nav-web') || '/').replace(/\/$/, '');
  var listUrl = web + '/' + (nav.getAttribute('data-nav-list') || 'Lists/GlobalNavigation');
  var cacheKey = 'nspa-nav:' + listUrl;

  function safeUrl(url) {
    return /^(https?:\/\/|\/|#)/i.test(url || '') ? url : '#';
  }

  function el(tag, className, text) {
    var e = document.createElement(tag);
    if (className) { e.className = className; }
    if (text) { e.textContent = text; }
    return e;
  }

  function link(item) {
    var a = el('a', null, item.title);
    a.setAttribute('href', safeUrl(item.url));
    return a;
  }

  /** Same rules as toNavLinks(): top level items + children by parent title. */
  function tree(items, area) {
    var inArea = items.filter(function (i) { return i.area === area; });
    return inArea.filter(function (i) { return !i.parent; }).map(function (top) {
      return {
        title: top.title, url: top.url,
        children: inArea.filter(function (c) { return c.parent === top.title; })
      };
    });
  }

  function renderGlobal(links) {
    var ul = document.getElementById('nspaNavList');
    if (!ul || !links.length) { return; }
    while (ul.firstChild) { ul.removeChild(ul.firstChild); }
    links.forEach(function (l, index) {
      var li = el('li');
      if (l.children.length) {
        var id = 'nspaSub' + index;
        li.className = 'nspa-hassub';
        var button = el('button', 'nspa-subtoggle', l.title + ' ');
        button.setAttribute('type', 'button');
        button.setAttribute('aria-expanded', 'false');
        button.setAttribute('aria-controls', id);
        var caret = el('span', null, '▼');
        caret.setAttribute('aria-hidden', 'true');
        button.appendChild(caret);
        var sub = el('ul', 'nspa-submenu');
        sub.id = id;
        l.children.forEach(function (c) { var cli = el('li'); cli.appendChild(link(c)); sub.appendChild(cli); });
        li.appendChild(button);
        li.appendChild(sub);
      } else {
        li.appendChild(link(l));
      }
      ul.appendChild(li);
    });
    wireDropdowns();
  }

  function renderFooter(links) {
    var ul = document.getElementById('nspaFooterLinks');
    if (!ul || !links.length) { return; }
    while (ul.firstChild) { ul.removeChild(ul.firstChild); }
    links.forEach(function (l) { var li = el('li'); li.appendChild(link(l)); ul.appendChild(li); });
  }

  function render(items) {
    renderGlobal(tree(items, 'Global navigation'));
    renderFooter(tree(items, 'Footer'));
  }

  /** Dropdowns: button toggles, Esc closes and returns focus, click outside closes. */
  function wireDropdowns() {
    var buttons = nav.querySelectorAll('.nspa-subtoggle');
    function setOpen(button, open) {
      button.setAttribute('aria-expanded', open ? 'true' : 'false');
      button.parentNode.className = open ? 'nspa-hassub nspa-open' : 'nspa-hassub';
    }
    Array.prototype.forEach.call(buttons, function (button) {
      var item = button.parentNode;
      button.onclick = function () {
        var open = button.getAttribute('aria-expanded') !== 'true';
        Array.prototype.forEach.call(buttons, function (b) { setOpen(b, false); });
        setOpen(button, open);
      };
      item.onkeydown = function (e) {
        if ((e || window.event).keyCode === 27) { setOpen(button, false); button.focus(); }
      };
    });
    if (!nav.getAttribute('data-wired')) {
      nav.setAttribute('data-wired', 'true');
      document.addEventListener('click', function (e) {
        Array.prototype.forEach.call(nav.querySelectorAll('.nspa-subtoggle'), function (b) {
          if (!b.parentNode.contains(e.target)) { setOpen(b, false); }
        });
      });
    }
  }

  function fromRow(row) {
    var url = row.NspaUrl;
    return {
      title: row.Title,
      url: url && typeof url === 'object' ? url.Url : (url || '#'),
      area: row.NspaArea,
      parent: row.NspaParent || '',
      order: row.NspaSortOrder || 0
    };
  }

  function readCache() {
    try {
      var entry = JSON.parse(window.sessionStorage.getItem(cacheKey) || 'null');
      return entry && (new Date().getTime() - entry.time) < CACHE_MINUTES * 60000 ? entry.items : null;
    } catch (e) { return null; }
  }

  function load() {
    var xhr = new XMLHttpRequest();
    var url = web + '/_api/web/GetList(@u)/items?$select=Id,Title,NspaUrl,NspaArea,NspaParent,NspaSortOrder'
      + '&$orderby=NspaSortOrder asc&$top=500&@u=\'' + encodeURIComponent(listUrl) + '\'';
    xhr.open('GET', url, true);
    xhr.setRequestHeader('Accept', 'application/json;odata=nometadata');
    xhr.onreadystatechange = function () {
      if (xhr.readyState !== 4 || xhr.status !== 200) { return; }
      try {
        var items = JSON.parse(xhr.responseText).value.map(fromRow);
        try { window.sessionStorage.setItem(cacheKey, JSON.stringify({ time: new Date().getTime(), items: items })); } catch (e) { }
        render(items);
      } catch (e) { /* keep the fallback links */ }
    };
    xhr.send();
  }

  wireDropdowns(); // fallback links in the master page
  var cached = readCache();
  if (cached) { render(cached); } else { load(); }
})();
