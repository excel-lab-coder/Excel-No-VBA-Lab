const fs = require('node:fs');
const layout = require('./site-layout.cjs');
const path = require('node:path');
const dir = path.resolve(__dirname,'..');
const read = name => fs.readFileSync(path.join(dir,name),'utf8');
const base = 'https://excel-lab-coder.github.io/Excel-No-VBA-Lab/';
const list = read('sitemap.txt').trim().split(/\r?\n/).map(url=>url.slice(base.length));
const catalog = JSON.parse(read('articles.json')).articles.filter(a=>!a.is_prep);
const escape = text => text.replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;').replaceAll('"','&quot;');
const groups = {functions:'Excel関数',powerquery:'Power Query',others:'現場実務・Word差し込み印刷',qr:'QR入力',cobol:'COBOL帳票',thinking:'技術の流れ',unlocked:'VBA・AI',resources:'サンプル資料'};
const anchor = (href,label) => '<a href="'+escape(href)+'">'+escape(label)+'</a>';
const remaining = new Set(list.filter(url=>url!=='sitemap.html'));
const sections = Object.entries(groups).map(([id,name])=>{
  const entries = catalog.filter(a=>a.category===id);
  const items=entries.map(a=>{
    const url=a.url.replace(/\/index\.html$/,'/');
    if(!remaining.delete(url)) throw Error('Check public catalog URL '+url);
    return '      <li>'+anchor(url,a.title)+'</li>';
  });
  return '  <section id="'+id+'">\n    <h2>'+name+' <small>'+entries.length+'件</small></h2>\n    <ul>\n'+items.join('\n')+'\n    </ul>\n    <a href="#top">分野を選び直す ↑</a>\n  </section>';
});
const more=[...remaining].map(url=>{
  const html=read(url+(url===''||url.endsWith('/')?'index.html':''));
  const name=html.match(/<title>(.*?)<\/title>/i)[1].split(/｜| \| /)[0].replaceAll('&horbar;','—').replaceAll('&times;','×').replaceAll('&amp;','&');
  return '      <li>'+anchor(url||'./',url?name:'トップページ')+'</li>';
});
const ga = read('index.html').match(/<!-- Google Analytics -->[\s\S]*?<\/script>\s*<script>[\s\S]*?<\/script>/)[0];
const page=layout.sync('sitemap.html', `<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>サイトマップ・全記事一覧｜Excel × No VBA Lab</title>
${ga}
<meta name="description" content="Excel関数、Power Query、QR入力、COBOL帳票、Word差し込み印刷などの記事とサンプル資料を分野ごとに探せる一覧です。">
<link rel="canonical" href="${base}sitemap.html">
<meta property="og:type" content="website">
<meta property="og:locale" content="ja_JP">
<meta property="og:site_name" content="Excel × No VBA Lab">
<meta property="og:title" content="サイトマップ・全記事一覧｜Excel × No VBA Lab">
<meta property="og:description" content="Excel関数、Power Query、QR入力、COBOL帳票、Word差し込み印刷などの記事とサンプル資料を分野ごとに探せる一覧です。">
<meta property="og:url" content="${base}sitemap.html">
<meta property="og:image" content="${base}image/hero_ogp-1200.jpg">
<meta property="og:image:alt" content="Excel × No VBA Lab">
<meta name="twitter:card" content="summary_large_image">
<link rel="icon" href="favicon.ico">
<link rel="apple-touch-icon" href="apple-touch-icon.png">
<link rel="stylesheet" href="common.css">
<script type="application/ld+json">{"@context":"https://schema.org","@type":"BreadcrumbList","itemListElement":[{"@type":"ListItem","position":1,"name":"ホーム","item":"${base}"},{"@type":"ListItem","position":2,"name":"サイトマップ・全記事一覧","item":"${base}sitemap.html"}]}</script>
<style>
main{max-width:1100px;margin:auto;padding:24px 5% 60px;color:#163753}
h1{font-size:clamp(1.4rem,4vw,2rem);margin:20px 0 6px}
.map-index{display:flex;flex-wrap:wrap;gap:8px;margin:18px 0}
.map-index a{padding:9px 14px;background:#17435e;color:white;border-radius:7px}
.map-index a:hover{color:white;background:#136553}
section{padding:20px 0;border-top:1px solid #cadae4;scroll-margin:1rem}
h2{font-size:1.2rem}small{color:#126958}
ul{columns:22rem;column-gap:32px;padding:0;margin:10px 0 16px;list-style:none}
li{break-inside:avoid;border-bottom:1px solid #d9e3eb}
li a{display:block;padding:10px 0;line-height:1.55;overflow-wrap:anywhere}
</style>
</head>
<body>
<a class="skip-link" href="#top">本文へ移動</a>
<header class="site-header"><div class="header-inner"><div class="site-title"><a href="./">Excel × No VBA Lab</a></div></div></header>
${layout.quicknav('sitemap.html')}
<main id="top">
  <nav class="breadcrumb" aria-label="パンくずリスト"><a href="./">ホーム</a><span aria-hidden="true">&gt;</span><strong>サイトマップ・全記事一覧</strong></nav>
  <h1>サイトマップ・全記事一覧</h1>
  <p>分野を選ぶか、<a href="./#article-finder">困りごとやキーワードで検索</a>できます。</p>
  <nav class="map-index" aria-label="分野別の目次">${Object.entries(groups).map(([id,name])=>anchor('#'+id,name)).join('')}${anchor('#other','索引・ツール・運営情報')}</nav>
${sections.join('\n')}
  <section id="other">
    <h2>索引・ツール・運営情報</h2>
    <ul>
${more.join('\n')}
    </ul>
    <a href="#top">分野を選び直す ↑</a> · <a href="sitemap.xml">XMLサイトマップ</a>
  </section>
</main>
<footer class="site-footer">
  ${layout.contact}
  <p>&copy; Excel × No VBA Lab</p>
  ${layout.legal('sitemap.html')}
</footer>
<script src="script.js"></script>
</body>
</html>
`.replace(/\r\n/g,'\n'));
// A separate Search Console report for the Power Query section. Always use
// the same canonical list as the main sitemap, without a second set of dates.
const pqUrls = list.filter(url => url.startsWith('powerquery/'));
if (!pqUrls.length || new Set(pqUrls).size !== pqUrls.length) throw Error('Check Power Query sitemap URLs');
const pqXml = [
  '<?xml version="1.0" encoding="UTF-8"?>',
  '<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">',
  ...pqUrls.map(url => '  <url><loc>' + escape(base + url) + '</loc></url>'),
  '</urlset>', ''
].join('\n');
for (const [name, output] of [['sitemap.html', page], ['powerquery/sitemap.xml', pqXml]]) {
  if (process.argv.includes('--check')) {
    if (read(name).replace(/\r\n/g,'\n') !== output) throw Error(name + ': run node scripts/build-html-sitemap.cjs');
  } else fs.writeFileSync(path.join(dir,name),output);
}
