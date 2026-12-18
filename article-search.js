// Shared by the home page, 404 search and the regression checks.
(function () {
  'use strict';
  function normalize(value) {
    return String(value || '').normalize('NFKC').toLowerCase()
      .replace(/パワー?\s*クエリー?|power\s*query/g,'powerquery')
      .replace(/パラメーター?\s*クエリー?/g,'パラメータクエリ')
      .replace(/フィルター?関数|filter\s*関数/g,'filter')
      .replace(/([a-z]+)\s*関数/g,'$1')
      .replace(/エクセル/g,'excel').replace(/コボル/g,'cobol').replace(/ワード/g,'word')
      .replace(/キューアール/g,'qr').replace(/バーコードリーダー?/g,'バーコードリーダ')
      .replace(/差し?込(?:み)?/g,'差込').replace(/全て|すべて/g,'全部')
      .replace(/全部(?:が|の)?同じ|みんな同じ|全ラベルが同じ/g,'全部同じ')
      .replace(/同じ(?:になる|になってしまう|になった|になる原因)/g,'同じ')
      .replace(/代替|代用|代わり|替わり|かわり/g,'代替')
      .replace(/使えません|使えなくなった|使用できない|利用できない/g,'使えない')
      .replace(/ふりがな|振り仮名|振りがな/g,'フリガナ').replace(/先頭の?0/g,'先頭ゼロ')
      .replace(/([a-z])(?=[ぁ-んァ-ヶ一-龯])/g,'$1 ')
      .replace(/([ぁ-んァ-ヶ一-龯])(?=[a-z])/g,'$1 ');
  }
  function parse(raw) {
    let version = 0;
    let text = normalize(raw).replace(/\b(?:excel\s*)?(2016|2019|2021|2024)\b/g,(_,y) => {
      version = version ? Math.min(version,+y) : +y;
      return ' ';
    });
    text = text.replace(/(?:になる|になってしまう|になった)?(?:のはなぜ|の原因|原因は|の直し方|を教えて|でしょうか|ですか|になる)$/g,'')
      .replace(/(住所|郵便番号)から/g,'$1 ')
      .replace(/(変えたら|変わると|変わったら|変えたい|変更したら)/g,' 変更 ')
      .replace(/使わずに|使わないで/g,' 代替 ')
      .replace(/複数シートを?まとめたい/g,'複数シート まとめ')
      .replace(/(?:一|1)ページに?複数/g,'1枚 複数')
      .replace(/(?:読み取り機|読取機|リーダー?)/g,'リーダー')
      .replace(/文字が欠ける/g,'文字欠け')
      .replace(/(自動)で/g,'$1 ')
      .replace(/(で使える|に対応した)関数/g,' 関数 ')
      .replace(/(内容|値)で絞り込み/g,'$1 絞り込み')
      .replace(/(内容|値)(?:を|が|で)\s*(変更|検索|切り替え)/g,'$1 $2')
      .replace(/(ラベル|差込印刷|郵便番号|印刷範囲|住所録|セル|宛名|文字(?!欠け)|名前|空白|空欄|名簿|データ型|複数条件|複数列|先頭|ゼロ|条件|csv)(?:が|を|で|の|に|は)?(?=[ぁ-んァ-ヶ一-龯])/g,'$1 ')
      .replace(/(全部|同じ)(?=同じ|宛名|人|名前|住所|内容)/g,'$1 ')
      .replace(/(使えない|代替|できない|消える)(?:場合|とき|時|ので|なら|です)/g,'$1 ')
      .replace(/(送り状|連続印刷|差込印刷|逆引き|複数抽出|デメリット|パラメータクエリ|検索条件|印刷範囲|郵便番号)/g,' $1 ');
    const terms = text.split(/[\s+×,、・\/。?「」()]+/).filter(Boolean)
      .map(t => t.replace(/^[がはのでをに](?=.{2})/,'').replace(/(?:したいです|したい|する方法|について|です|方法|になる)$/,'') || t)
      .filter(t => !/^(の|で|は|が|を|に|から|と|したい|する|方法|たい|なぜ|どうやって)$/.test(t))
      .map(t => t === 'pq' ? 'powerquery' : t);
    if (terms.length > 1) {
      for (const word of ['excel','関数']) {
        const i = terms.indexOf(word);
        if (i >= 0 && terms.length > 1) terms.splice(i,1);
      }
    }
    const intent = normalize(raw).replace(/\s/g,'');
    return { terms: [...new Set(terms)], version, intent };
  }
  function index(article,title,summary,extra,headings) {
    const fields = [title,article.search_terms,summary,extra,...headings].map(normalize);
    return {article,title,summary,fields,headings};
  }
  function match(text,term) {
    if (!text.includes(term)) return false;
    if (!/^[a-z]+$/.test(term)) return true;
    // MATCH and XLOOKUP are different from XMATCH and VLOOKUP.
    return text.split(/[^a-z]+/).includes(term);
  }
  function find(entries,query,category,version,partial=false) {
    const limit = Math.min(version || Infinity,query.version || Infinity);
    const results = [];
    entries.forEach((entry,order) => {
      const a = entry.article;
      if (category && a.category !== category) return;
      if (limit !== Infinity && (!a.min_excel || a.min_excel > limit)) return;
      if (query.intent && entry.fields[0].replace(/\s/g,'') === query.intent) {
        results.push({entry,score:10000,order,hits:query.terms.length});
        return;
      }
      let hits=0, score=0, hint='', best=0;
      for (const term of query.terms) {
        let weight=0;
        const [title,keywords,summary,extra]=entry.fields;
        if (match(title,term)) weight = title === term ? 28 : title.startsWith(term) ? 16 : 12;
        if (match(keywords,term)) weight = Math.max(weight,10)+3;
        if (match(summary,term)) weight = Math.max(weight,6)+1;
        if (match(extra,term)) weight = Math.max(weight,3);
        if (weight < 10) {
          const pos=entry.fields.findIndex((field,i)=>i>=4 && match(field,term));
          if (pos>=4) {
            if (!hint || weight < best) { hint=entry.headings[pos-4]; best=weight; }
            weight = Math.max(weight,5);
          }
        }
        if (!weight && !partial) return;
        if (weight) hits++;
        score+=weight;
      }
      if (partial && (hits===0 || hits < query.terms.length/2 || score<10)) return;
      if (query.terms.length) {
        const keywords = entry.fields[1];
        const direct = query.terms.every(term => match(keywords,term));
        if (direct && query.terms.length > 1) score += 18;
        // A lesson that merely mentions a function may not answer a compatibility question.
        if (query.terms.some(t=>t==='filter' || t==='xlookup') && query.terms.some(t=>['代替','使えない','ない'].includes(t))) {
          if (!direct && !partial && !entry.fields[0].includes('代替')) return;
          if (direct && entry.fields[0].includes('代替')) score+=8;
          if (direct && a.search_priority) score += a.search_priority;
        }
        if (query.intent && entry.fields[0].replace(/\s/g,'').startsWith(query.intent)) score+=12;
        if (a.is_highlight) score++;
        if (a.kind==='hub') score+=2;
        if (a.category==='thinking') score-=2;
        if (a.category==='unlocked') score--;
      }
      const anchor = (a.search_sections || []).find(section=>section.terms.some(t=>query.terms.includes(t)));
      results.push({entry,score,order,hits,hint,anchor});
    });
    return results.sort((a,b)=>b.hits-a.hits || b.score-a.score || a.order-b.order);
  }
  const api={parse,index,find};
  if (typeof module==='object' && module.exports) module.exports=api;
  else window.ExcelArticleSearch=api;
})();
