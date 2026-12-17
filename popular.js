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
    const {articles} = await json(new URL('articles.json',root));
    const catalog = new Map(articles.filter(a => a.url.endsWith('.html') && !a.url.endsWith('/index.html')).map(a => [a.url,a]));
    json(new URL('recommended.json',root)).then(picks => {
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
    function render(data) {
      if (!data || !Array.isArray(data.urls) || !/^\d{4}-\d\d-\d\d$/.test(data.endDate)) return;
      const time = Date.parse(data.at);
      if (!(time > latest) || time > Date.now()+300000) return;
      const items = [...new Set(data.urls)].map(url => catalog.get(url)).filter(Boolean);
      if (items.length < 5) return;
      latest = time;
      document.querySelectorAll('.reader-badge.popular-choice').forEach(el => el.remove());
      if (home) {
        home.querySelector('p').textContent = data.endDate.replaceAll('-','/')+' までの30日間 · GA4の閲覧数順';
        home.querySelector('ol').replaceChildren(...items.slice(0,5).map(article => row(article)));
        home.hidden = false;
      }
      if (Date.now()-latest < 3*86400000) {
        const seen = new Map();
        for (const {url,category} of items) {
          const rank = (seen.get(category) || 0)+1;
          seen.set(category,rank);
          if (rank <= 5) badge(url,'分野別人気 '+rank+'位','popular-choice');
        }
      }
      try { localStorage.setItem(cacheKey,JSON.stringify(data)); } catch {}
    }
    try { render(JSON.parse(localStorage.getItem(cacheKey))); } catch {}
    if (!latest) json(new URL('popular.json',root)).then(render).catch(() => {});
    if (Date.now()-latest >= 21600000) json(endpoint).then(render).catch(() => {});
  }
  init().catch(() => {});
})();
