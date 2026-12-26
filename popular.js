(() => {
  'use strict';
  const root = new URL('./', document.currentScript.src);
  const endpoint = 'https://script.google.com/macros/s/AKfycbxswchiI1QufkW3VcDxINtWr5YNWUujXGjMbO3UchjZxQ3ph9uKSlPnmo-Jg8ilq7_C/exec?popular=1';
  const cacheKey = 'excel-lab-popular-1';
  const home = document.getElementById('popular-articles');
  const editor = document.getElementById('editor-picks');
  const json = async url => {
    const r = await fetch(url, { credentials: 'omit', referrerPolicy: 'no-referrer' });
    if (!r.ok) throw Error('Missing article data');
    return r.json();
  };
  const links = new Map();
  for (const a of document.querySelectorAll('a.article-link, a.ai-theme-card')) {
    if (!a.href.startsWith(root.href)) continue;
    const url = a.href.slice(root.href.length).split(/[?#]/)[0];
    if (!links.has(url)) links.set(url, []);
    links.get(url).push(a);
  }
  function badge(url, text, kind) {
    for (const link of links.get(url) || []) {
      const span = document.createElement('span');
      span.className = 'reader-badge ' + kind;
      span.textContent = text;
      (link.querySelector('h3') || link).append(span);
    }
  }
  function row(article, note) {
    const li = document.createElement('li');
    const a = document.createElement('a');
    a.href = new URL(article.url, root);
    a.textContent = article.title;
    li.append(a);
    if (note) {
      const p = document.createElement('p');
      p.textContent = note;
      li.append(p);
    }
    return li;
  }
  async function init() {
    const {articles, recommended, popular} = await window.ExcelLab.loadCatalog();
    const catalog = new Map(articles.filter(a => a.url.endsWith('.html') && !a.url.endsWith('/index.html')).map(a => [a.url,a]));
    const local = location.protocol === 'file:';
    (local ? Promise.resolve(recommended) : json(new URL('recommended.json',root))).then(picks => {
      for (const {url,note} of picks) {
        if (!catalog.has(url)) continue;
        badge(url,'イチオシ','editor-choice');
        if (editor) {
          editor.querySelector('ul').append(row(catalog.get(url),note));
          editor.hidden = false;
        }
      }
    }).catch(() => {});
    let latest = 0;
    let expiry;
    function expire(label) {
      document.querySelectorAll('.reader-badge.popular-choice').forEach(el => el.remove());
      if (home) home.querySelector('p').textContent = '過去の集計 · ' + label;
    }
    function render(data) {
      if (!data || !Array.isArray(data.urls) || !/^\d{4}-\d\d-\d\d$/.test(data.endDate)) return;
      const time = Date.parse(data.at);
      const end = Date.parse(data.endDate + 'T00:00:00+09:00');
      if (!(time > latest) || time > Date.now()+300000 || !Number.isFinite(end) || end > time ||
          new Date(end + 32400000).toISOString().slice(0,10) !== data.endDate) return;
      const items = [...new Set(data.urls)].map(url => catalog.get(url)).filter(Boolean);
      if (items.length < 5) return;
      latest = time;
      const label = data.endDate.replaceAll('-','/')+' までの30日間 · GA4の閲覧数順';
      const remaining = Math.min(time + 3*86400000, end + 4*86400000) - Date.now();
      clearTimeout(expiry);
      document.querySelectorAll('.reader-badge.popular-choice').forEach(el => el.remove());
      if (home) {
        home.querySelector('p').textContent = label;
        home.querySelector('ol').replaceChildren(...items.slice(0,5).map(article => row(article)));
        home.hidden = false;
      }
      if (remaining > 0) {
        expiry = setTimeout(() => expire(label), remaining);
        const seen = new Map();
        for (const {url,category} of items) {
          const rank = (seen.get(category) || 0)+1;
          seen.set(category,rank);
          if (rank <= 5) badge(url,'分野別人気 '+rank+'位','popular-choice');
        }
      } else expire(label);
      try { localStorage.setItem(cacheKey,JSON.stringify(data)); } catch {}
    }
    try { render(JSON.parse(localStorage.getItem(cacheKey))); } catch {}
    if (local) { render(popular); return; }
    let lastAttempt = 0;
    function refresh() {
      const now = Date.now();
      if (document.hidden || now - latest < 21600000 || now - lastAttempt < 3600000) return;
      lastAttempt = now;
      json(new URL('popular.json',root)).then(render).catch(() => {});
      json(endpoint).then(render).catch(() => {});
    }
    refresh();
    setInterval(refresh, 3600000);
    document.addEventListener('visibilitychange', refresh);
  }
  // DOM構築が完了し、後続の共通スクリプトが読み込まれてから開始する。
  document.addEventListener('DOMContentLoaded', () => init().catch(() => {}), { once: true });
})();
