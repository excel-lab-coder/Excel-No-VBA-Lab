(() => {
  const meter = document.querySelector('.visitor-meter');
  const snapshot = {
    at: '2026-12-17T22:12:00+09:00', total: 9448, month: 1379, today: 106,
    days: [93,90,83,77,16,37,29,235,91,102,84,32,31,80,84,91,87,99,34,25,106,96,90,93,107,38,26,106,115,118]
  };
  const jst = ms => new Date(ms + 32400000).toISOString();
  const fmt = n => n.toLocaleString('ja-JP');
  function render({at,total,month,today,days}) {
    const ms = Date.parse(at);
    if (!Number.isFinite(ms) || ms < Date.parse(snapshot.at) || !Array.isArray(days) ||
        days.length !== 30 || ![total,month,today,...days].every(v => Number.isSafeInteger(v) && v >= 0)) return;
    const date = jst(ms);
    const digits = meter.querySelector('.visitor-digits');
    digits.replaceChildren();
    digits.setAttribute('aria-label', fmt(total) + '人');
    for (const ch of fmt(total)+'人') {
      const part = document.createElement(ch === ',' ? 'em' : ch === '人' ? 'span' : 'b');
      part.textContent = ch;
      part.setAttribute('aria-hidden','true');
      digits.append(part);
    }
    const current = jst(Date.now());
    meter.querySelectorAll('.visitor-stats .visitor-mlabel').forEach((el,i) => {
      el.textContent = (i ? (current.slice(0,7) === date.slice(0,7) ? '今月' : +date.slice(5,7)+'月') :
        (current.slice(0,10) === date.slice(0,10) ? '今日' : date.slice(5,10).replace('-','/'))) + 'の訪問者';
    });
    meter.querySelectorAll('strong').forEach((el,i) => el.textContent = fmt(i ? month : today));
    meter.querySelector('.visitor-time').textContent = 'GA4 アクティブユーザー数 ｜ '+date.slice(0,16).replaceAll('-','/').replace('T',' ')+' 集計（日本時間）';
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
  }
  render(snapshot);
})();
