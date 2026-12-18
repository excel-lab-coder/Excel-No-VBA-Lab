const fs = require('node:fs');
const path = require('node:path');
const root = path.resolve(__dirname, '..');
const read = file => fs.readFileSync(path.join(root,file),'utf8');
const catalog = JSON.parse(read('articles.json')).articles.filter(a => !a.is_prep);
const sections = {};
// Only index visible headings and the symptom descriptions from the troubleshooting guide.
function text(html) {
  return html.replace(/<[^>]+>/g,' ').replace(/&amp;/g,'&').replace(/&[a-z]+;|&#\d+;/gi,' ')
    .replace(/\s+/g,' ').trim();
}
for (const {url} of catalog) {
  const html = read(url).replace(/<!--[\s\S]*?-->|<(script|style|nav|footer)\b[^>]*>[\s\S]*?<\/\1>/gi,'');
  const titles = [...html.matchAll(/<h[123]\b[^>]*>([\s\S]*?)<\/h[123]>/gi)].map(m => text(m[1]))
    .filter(t => t && !/関連記事|シリーズ記事|この記事の目次|フィードバック|この記事は役に立ち|この記事を評価/.test(t));
  sections[url] = [...new Set(titles)];
}
for (const [,prompt,url] of read('troubleshoot/index.html').matchAll(/<p class="article-link">([^<]+)<\/p>\s*<p class="article-summary"><a class="article-link" href="\.\.\/([^"#]+)/g)) {
  if (sections[url]) sections[url].push(text(prompt));
}
const file = 'search-headings.json';
const result = JSON.stringify(sections,null,2)+'\n';
if (process.argv.includes('--check')) {
  if (read(file).replace(/\r\n/g,'\n') !== result) throw Error('Run node scripts/build-search.cjs to refresh article headings');
} else fs.writeFileSync(path.join(root,file),result);
