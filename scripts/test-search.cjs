const assert = require('node:assert/strict');
const search = require('../article-search.js');
const headings = require('../search-headings.json');
const catalog = require('../articles.json').articles.filter(a => !a.is_prep);
const entries = catalog.map(a => search.index(a,a.title,a.summary,[a.category,a.version,...a.tags||[]].join(' '),headings[a.url]||[]));
const find = (query,category='',version=0,partial=false) => search.find(entries,search.parse(query),category,version,partial);
for (const entry of entries) {
  const {title,url} = entry.article;
  assert.equal(find(title)[0]?.entry.article.url,url,title);
}
const examples = {
  'FILTER関数 使えない':'article_small_row_index_extract',
  'Excel2016でＦＩＬＴＥＲ関数が使えない場合':'article_small_row_index_extract',
  'フィルター関数の代わり':'article_small_row_index_extract',
  'ラベル 全部同じ':'article_mailmerge_label_next_record',
  'Wordのラベルが全部同じになる':'article_mailmerge_label_next_record',
  '差し込み印刷 同じ宛名':'article_mailmerge_label_next_record',
  'パワークエリ デメリット':'article_powerquery_intro',
  'Ｐｏｗｅｒ　Ｑｕｅｒｙの欠点':'article_powerquery_intro',
  'FILTER':'article_filter',
  'FILTER関数 代用':'article_small_row_index_extract',
  '送り状':'article_print_area',
  '住所から郵便番号':'article_zip_reverse',
  '郵便番号 逆引き':'article_zip_reverse',
  'パラメータクエリ':'article_pq_address_search',
  'パラメータークエリー':'article_pq_address_search',
  'セルの内容を変えたら':'article_pq_address_search',
  'CSV 先頭行削除':'article_pq_csv_skip_header',
  'パワークエリ 売上CSV':'article_pq_csv_basic',
  '売上CSV 先頭1行':'article_pq_csv_skip_header',
  'パワークエリで毎月のCSVをまとめたい':'article_pq_csv_basic',
  '列が違う表をまとめたい':'article_pq_payroll_append',
  '接続の作成のみ':'article_pq_payroll_append',
  '月ごとに手当が違う':'article_pq_payroll_columns',
  'Power Queryで列数が違うCSVを結合したい':'article_pq_payroll_columns',
  '13人目':'article_pq_payroll_staff',
  '社員が横並びの給与表':'article_pq_payroll_staff',
  '更新しても行が増えない':'article_pq_csv_check',
  '住所録を閉じたまま検索':'article_pq_external_address',
  '閉じた別ブックから抽出':'article_pq_external_address',
  'Excel 練習問題':'article_excel_practice_25',
  'CSVから年月を取り出す':'article_pq_csv_month_cell',
  'ソース{0}[Column5]':'article_pq_csv_month_cell',
  'Power Query 行列入れ替え':'article_pq_csv_transpose',
  '給与CSV 144行':'article_pq_csv_transpose',
  'QR 文字欠け':'03_qr_character_delay',
  'INDEX MATCH':'article_index_match',
  'COBOL 固定長':'01_article_cobol_fixed',
  'パワークエリで複数シートをまとめたい':'article_pq_sheets_combine',
  'CSV 先頭の0が消える':'article_csv_leading_zero',
  '印刷範囲を自動で変更したい':'article_print_area',
  'ラベル印刷 途中から':'article_label_scrap',
  'XLOOKUP 複数列':'article_xlookup_advanced',
  'QRコード 読み取り機 おすすめ':'17_qr_reader_recommendation_opticon_zebra_honeywell'
};
for (const [q,file] of Object.entries(examples)) {
  const first=find(q)[0]?.entry.article.url;
  assert(first?.endsWith('/'+file+'.html'), q+' → '+first);
}
assert.equal(find('送り状')[0].anchor.id,'sec-shipping');
assert.equal(find('パワークエリ デメリット')[0].anchor.id,'pq-limits');
assert.equal(find('FILTER関数 使えない')[1].entry.article.url,'functions/old/article_countif_extract.html');
assert.equal(find('ラベル 全部同じ','qr').length,0);
assert.equal(find('絶対に一致しない架空語XYZ').length,0);
assert.equal(find('FILTER 架空語').length,0);
assert(find('FILTER 架空語','functions',2016,true).length>0);
assert.equal(find('パワークエリ 売上CSV')[1].entry.article.url,'powerquery/advanced/article_pq_csv_skip_header.html');
const practice = ['csv_basic','csv_skip_header','csv_month_cell','csv_transpose','payroll_columns','payroll_staff','csv_check'].map(slug => 'powerquery/advanced/article_pq_'+slug+'.html').sort();
for (const category of ['', 'powerquery']) {
  assert.deepEqual(find('月別CSV', category, 2016).map(row => row.entry.article.url).sort(), practice);
}
assert.equal(find('月別CSV', 'functions').length, 0);
for(const v of [2016,2019,2021,2024]) {
  const rows=find('Excel '+v,'functions');
  assert(rows.length>0);
  assert(rows.every(x=>x.entry.article.min_excel<=v && x.entry.article.category==='functions'));
  assert.equal(rows.some(x=>x.entry.article.url.endsWith('/article_filter.html')),v>=2021);
}
console.log('Verified '+entries.length+' titles, '+Object.keys(examples).length+' queries, anchors, partial matches and version filters.');
