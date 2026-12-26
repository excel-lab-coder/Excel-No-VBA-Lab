(() => {
  const meter = document.querySelector('.visitor-meter');
  const snapshot = {"at":"2026-12-17T21:32:41.908Z","total":9455,"month":1386,"today":1,"days":[90,83,77,16,37,29,235,91,102,84,32,31,80,84,91,87,99,34,25,106,96,90,93,107,38,26,106,115,118,112]};
  const jst = ms => new Date(ms + 32400000).toISOString();
  const fmt = n => n.toLocaleString('ja-JP');
  function dateLabels(ms) {
    const date = jst(ms);
    const current = jst(Date.now());
    const sameDay = current.slice(0,10) === date.slice(0,10);
    meter.querySelectorAll('.visitor-stats .visitor-mlabel').forEach((el,i) => {
      const month = current.slice(0,7) === date.slice(0,7) ? '今月' : +date.slice(5,7)+'月';
      el.textContent = (i ? month : sameDay ? '今日' : date.slice(5,10).replace('-','/')) + 'の訪問者';
    });
    meter.querySelector('.visitor-time').textContent = (sameDay ? '' : '過去の集計 ｜ ') +
      'GA4 アクティブユーザー数 ｜ '+date.slice(0,16).replaceAll('-','/').replace('T',' ')+' 集計（日本時間）';
    const graph = meter.querySelector('.visitor-graph svg');
    graph.setAttribute('aria-label', date.slice(0,10).replaceAll('-','/')+'の前日までの30日間の訪問者数。左右キーで日別の値を表示');
  }
  function render({at,total,month,today,days}) {
    const ms = Date.parse(at);
    if (!Number.isFinite(ms) || ms < Date.parse(snapshot.at) || !Array.isArray(days) ||
        days.length !== 30 || ![total,month,today,...days].every(v => Number.isSafeInteger(v) && v >= 0)) return;
    dateLabels(ms);
    const digits = meter.querySelector('.visitor-digits');
    digits.replaceChildren();
    digits.setAttribute('aria-label', fmt(total) + '人');
    for (const ch of fmt(total)+'人') {
      const part = document.createElement(ch === ',' ? 'em' : ch === '人' ? 'span' : 'b');
      part.textContent = ch;
      part.setAttribute('aria-hidden','true');
      digits.append(part);
    }
    meter.querySelectorAll('strong').forEach((el,i) => el.textContent = fmt(i ? month : today));
    const svg = meter.querySelector('.visitor-graph svg');
    const dot = svg.querySelector('circle');
    const label = meter.querySelector('output');
    const max = Math.max(1,...days);
    const y = i => 84 - 76 * days[i] / max;
    const points = days.map((_,i) => i*10+','+y(i)).join(' ');
    svg.querySelector('polyline').setAttribute('points',points);
    svg.querySelector('polygon').setAttribute('points','0,90 '+points+' 290,90');
    let index = 29;
    function show(n) {
      index = Math.min(29,Math.max(0,n));
      dot.setAttribute('cx',index*10);
      dot.setAttribute('cy',y(index));
      label.textContent = jst(ms-(30-index)*86400000).slice(5,10).replace('-','/')+'　'+fmt(days[index])+'人';
    }
    svg.onpointermove = e => show(Math.round((e.clientX-svg.getBoundingClientRect().left)/svg.clientWidth*29));
    svg.onpointerdown = svg.onpointermove;
    svg.onpointerleave = svg.onblur = () => { show(29); label.textContent = '集計日前の30日間'; };
    svg.onfocus = () => show(index);
    svg.onkeydown = e => {
      if (['ArrowRight','ArrowLeft'].includes(e.key)) {
        e.preventDefault();
        show(index+(e.key==='ArrowRight'?1:-1));
      }
    };
    svg.onblur();
    meter.hidden = false;
    return true;
  }
  const endpoint = 'https://script.google.com/macros/s/AKfycbxswchiI1QufkW3VcDxINtWr5YNWUujXGjMbO3UchjZxQ3ph9uKSlPnmo-Jg8ilq7_C/exec';
  const key = 'excel-lab-ga4-v1';
  let latest = Date.parse(snapshot.at);
  // Re-label an open page at midnight, even when the endpoint is offline.
  function scheduleMidnight() {
    setTimeout(() => {
      dateLabels(latest);
      scheduleMidnight();
    }, 86400000 - (Date.now() + 32400000) % 86400000 + 50);
  }
  function update(data) {
    if (!data || !(Date.parse(data.at) >= latest) || Date.parse(data.at) > Date.now() + 300000) return;
    if (render(data)) {
      latest = Date.parse(data.at);
      try { localStorage.setItem(key,JSON.stringify(data)); } catch {}
    }
  }
  async function refresh() {
    if (document.hidden) return;
    try {
      const response = await fetch(endpoint, {credentials:'omit', referrerPolicy:'no-referrer', cache:'no-store'});
      if (response.ok) update(await response.json());
    } catch { /* Keep the dated counts on network failure. */ }
  }
  if (!meter) return;
  render(snapshot);
  scheduleMidnight();
  document.addEventListener('visibilitychange', () => {
    if (!document.hidden) dateLabels(latest);
  });
  if (location.protocol === 'file:') return;
  try { update(JSON.parse(localStorage.getItem(key))); } catch {}
  refresh();
  setInterval(refresh,3600000);
  document.addEventListener('visibilitychange', () => {
    if (!document.hidden && Date.now()-latest >= 3600000) refresh();
  });
})();
