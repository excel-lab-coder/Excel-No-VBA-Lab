// Static HTML for the shared navigation. Run after editing templates, CSS or JS.
// Use --check in validation to find pages with outdated links or asset URLs.
const fs = require('node:fs');
const path = require('node:path');
const {createHash} = require('node:crypto');
const dir = path.resolve(__dirname, '..');
const read = file => fs.readFileSync(path.join(dir, file), 'utf8');
const base = 'https://excel-lab-coder.github.io/Excel-No-VBA-Lab/';
const catalog = [
  ['functions/', '関数'], ['powerquery/', 'Power Query'], ['cobol/', 'COBOL帳票'], ['qr/', 'QR入力'],
  ['others/word/', 'Word差し込み'], ['others/', '現場実務'], ['thinking/', '技術の流れ'],
  ['unlocked/', 'VBA・AI'], ['troubleshoot/', '困りごと索引']
];
const footerLinks = [
  ['sitemap.html', 'サイトマップ・全記事一覧'], ['voice/', '読者の声・質問箱'],
  ['about.html', '運営者情報'], ['disclaimer.html', '免責事項'], ['privacy.html', 'プライバシーポリシー']
];
const contact = '<div class="footer-contact-wrap"><a class="footer-contact-btn" href="https://forms.gle/6SnCHNWK6EcRy1XG8" rel="noopener" target="_blank">✉ お問い合わせ（Google Forms）</a></div>';
const rootPath = file => '../'.repeat(file.split('/').length - 1);
function quicknav(file) {
  const root = rootPath(file);
  const category = file.startsWith('vba/') ? 'unlocked/' : file.startsWith('tools/fixed-width-') ? 'cobol/' :
    catalog.find(([url]) => file.startsWith(url))?.[0];
  const links = catalog.map(([url, label]) => {
    const current = url === category ? ' aria-current="' + (file === url + 'index.html' ? 'page' : 'true') + '"' : '';
    return '<a href="' + root + url + '"' + current + '>' + label + '</a>';
  });
  return '<nav class="site-quicknav" aria-label="サイト内の主なページ"><a class="site-quicknav-search" href="' +
    (root || './') + '#article-finder">🔍 記事を探す</a>' + links.join('') + '</nav>';
}
function legal(file) {
  return '<p class="site-footer-legal-links">' + footerLinks.map(([url, label]) => {
    const current = file === url || file === url + 'index.html' ? ' aria-current="page"' : '';
    return '<a href="' + rootPath(file) + url + '"' + current + '>' + label + '</a>';
  }).join('<span aria-hidden="true">|</span>') + '</p>';
}
const versions = new Map();
function versioned(file, href) {
  const target = path.posix.join(path.posix.dirname(file), href.split('?')[0]);
  if (target.startsWith('../')) throw Error('Invalid asset URL in ' + file + ': ' + href);
  if (!versions.has(target)) {
    const bytes = read(target).replace(/\r\n/g, '\n');
    versions.set(target, createHash('sha256').update(bytes).digest('hex').slice(0, 10));
  }
  return href.split('?')[0] + '?v=' + versions.get(target);
}
function sync(file, html) {
  // Preserve the category-specific reference section and the footer credit.
  if (file !== 'index.html') {
    if (!html.includes('<nav class="site-quicknav"')) throw Error('Missing quick navigation in ' + file);
    html = html.replace(/<nav class="site-quicknav"[^>]*>[\s\S]*?<\/nav>/, quicknav(file));
  }
  if (!html.includes('<footer class="site-footer">')) throw Error('Missing footer in ' + file);
  html = html.replace(/<footer class="site-footer">[\s\S]*?<\/footer>/, footer => {
    const nl = html.includes('\r\n') ? '\r\n' : '\n';
    if (footer.includes('class="footer-contact-wrap"')) {
      footer = footer.replace(/<div class="footer-contact-wrap">[\s\S]*?<\/div>/, contact);
    } else {
      footer = footer.replace('</footer>', '  ' + contact + nl + '</footer>');
    }
    if (footer.includes('class="site-footer-legal-links"')) {
      return footer.replace(/<p class="site-footer-legal-links">[\s\S]*?<\/p>/, legal(file));
    }
    return footer.replace('</footer>', '  ' + legal(file) + nl + '</footer>');
  });
  // Keep local files cacheable until their contents actually change.
  return html.replace(/(<(?:script|link)\b[^>]*?\b(?:href|src)=")((?:\.{1,2}\/)*[\w./-]+\.(?:css|js)(?:\?v=[\w.-]+)?)(")/gi,
    (_, prefix, href, end) => prefix + versioned(file, href) + end);
}
if (require.main === module) {
  const check = process.argv.includes('--check');
  const files = read('sitemap.txt').trim().split(/\r?\n/).map(url => {
    if (!url.startsWith(base)) throw Error('Unknown sitemap URL: ' + url);
    return url.slice(base.length) + (url.endsWith('/') ? 'index.html' : '');
  }).concat('404.html');
  const updates = [];
  for (const file of files) {
    const source = read(file);
    const result = sync(file, source);
    if (source !== result) updates.push([file, result]);
  }
  if (check && updates.length) throw Error('Run node scripts/site-layout.cjs: ' + updates.map(([name]) => name).join(', '));
  for (const [name, html] of updates) fs.writeFileSync(path.join(dir, name), html);
  console.log('Shared layout: ' + files.length + ' pages, ' + updates.length + ' updates.');
}
module.exports = {quicknav, legal, contact, sync};
