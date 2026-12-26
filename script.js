/**
 * Excel × No VBA Lab のサイト共通スクリプト
 */
(function () {
  'use strict';

  var INDEX_STATE_KEY = 'excel_no_vba_lab_index_state_v1';
  // script.js is served from the site root, so its URL gives the root on every page.
  var SITE_ROOT = (function () {
    var current = document.currentScript;
    return current && current.src ? new URL('./', current.src).href : new URL('./', document.baseURI).href;
  })();
  // 人気記事、検索、記事間のリンクで同じ読み込みを共有する。
  var lab = window.ExcelLab = window.ExcelLab || {};
  var preview = location.protocol === 'file:';
  function previewCatalog() {
    return new Promise(function (resolve, reject) {
      var data = document.createElement('script');
      data.src = SITE_ROOT + 'search-local.js';
      data.onload = function () {
        if (lab.previewData) resolve(lab.previewData);
        else reject(new Error('プレビュー用の記事一覧がありません'));
      };
      data.onerror = function () { reject(new Error('プレビュー用の記事一覧を読み込めません')); };
      document.head.appendChild(data);
    });
  }
  function previewLinks() {
    // A folder URL opens a directory listing instead of index.html in file: mode.
    document.querySelectorAll('a[href]').forEach(function (link) {
      if (link.protocol !== 'file:' || !link.href.startsWith(SITE_ROOT) || !link.pathname.endsWith('/')) return;
      var url = new URL(link.href);
      url.pathname += 'index.html';
      link.href = url.href;
    });
  }
  function loadCatalog() {
    if (!lab.catalogPromise) {
      var catalog = preview ? previewCatalog() : fetch(SITE_ROOT + 'articles.json', { cache: 'no-cache', credentials: 'omit' })
        .then(function (response) {
          if (!response.ok) throw new Error('記事一覧を取得できません');
          return response.json();
        });
      lab.catalogPromise = catalog.catch(function (error) { lab.catalogPromise = null; throw error; });
    }
    return lab.catalogPromise;
  }
  lab.loadCatalog = loadCatalog;

  function syncLayoutVars() {
    var root = document.documentElement;
    var header = document.querySelector('.site-header');
    var tabNav = document.querySelector('.tab-nav');

    if (header) {
      // The header height itself uses --header-height on desktop.
      // Reset the inline value before measuring to avoid feeding a stale
      // measured height back into the next responsive resize.
      root.style.removeProperty('--header-height');
      root.style.setProperty(
        '--header-height',
        window.matchMedia('(max-width: 768px)').matches ? '0px' : header.offsetHeight + 'px'
      );
    }
    if (tabNav) {
      root.style.setProperty('--tab-nav-height', tabNav.offsetHeight + 'px');
    } else {
      root.style.setProperty('--tab-nav-height', '0px');
    }
  }

  function initLayoutVars() {
    syncLayoutVars();
    window.addEventListener('resize', syncLayoutVars);
    window.addEventListener('orientationchange', syncLayoutVars);
  }

  function initResponsiveTables() {
    var wrappers = '.table-wrapper, .table-responsive, .excel-demo-wrap';
    var observer = 'ResizeObserver' in window ? new ResizeObserver(function (entries) {
      entries.forEach(function (entry) { setScrollState(entry.target); });
    }) : null;
    function setScrollState(wrapper) {
      var scrollable = wrapper.scrollWidth > wrapper.clientWidth + 1;
      wrapper.toggleAttribute('data-scrollable', scrollable);
      if (scrollable) wrapper.tabIndex = 0;
      else wrapper.removeAttribute('tabindex');
    }
    document.querySelectorAll('.article-body table').forEach(function (table) {
      if (table.closest('.formula-copy-list, .helper-display-table, .a4-paper, .a4-grid')) return;
      var wrapper = table.closest(wrappers);
      if (!wrapper) {
        wrapper = document.createElement('div');
        wrapper.className = 'table-wrapper';
        table.parentNode.insertBefore(wrapper, table);
        wrapper.appendChild(table);
      }
      if (observer) observer.observe(wrapper);
      else setScrollState(wrapper);
      if (!wrapper.hasAttribute('role')) wrapper.setAttribute('role', 'group');
      if (!wrapper.hasAttribute('aria-label') && !wrapper.hasAttribute('aria-labelledby')) {
        var title = table.caption && table.caption.textContent.trim();
        wrapper.setAttribute('aria-label', (title || '表') + '（幅が広い場合は横にスクロールできます）');
      }
    });
  }

  function initSheetTabs() {
    document.querySelectorAll('button[data-spin-step]').forEach(function (button) {
      button.addEventListener('click', function () {
        var value = document.getElementById(button.getAttribute('aria-controls'));
        var first = Math.max(1, Math.min(91, Number(value.textContent) + Number(button.dataset.spinStep)));
        value.textContent = first;
        var range = document.getElementById('spinRange');
        if (range) range.textContent = first + '件目 〜 ' + (first + 9) + '件目';
      });
    });
    document.querySelectorAll('.excel-wrap').forEach(function (book) {
      var buttons = book.querySelectorAll('button.sheet-tab[aria-controls]');
      buttons.forEach(function (button) {
        button.addEventListener('click', function () {
          buttons.forEach(function (tab) {
            var panel = document.getElementById(tab.getAttribute('aria-controls'));
            if (!panel || !book.contains(panel)) return;
            var selected = tab === button;
            tab.classList.toggle('active', selected);
            tab.setAttribute('aria-pressed', String(selected));
            panel.classList.toggle('active', selected);
          });
        });
      });
    });
  }

  function getHeaderOffset() {
    var header = document.querySelector('.site-header');
    var tabs = document.querySelector('.tab-nav');
    var sticky = header && getComputedStyle(header).position === 'sticky';
    return (sticky ? header.offsetHeight : 0) + (tabs ? tabs.offsetHeight : 0) + 12;
  }

  function scrollToMainContentTop() {
    var main = document.getElementById('main-content');
    if (!main) return;
    var targetY = main.getBoundingClientRect().top + window.pageYOffset - getHeaderOffset();
    window.scrollTo({ top: Math.max(targetY, 0), behavior: 'auto' });
  }

  function getActiveTabId() {
    var activePanel = document.querySelector('.tab-panel.active');
    return activePanel ? activePanel.id : 'home';
  }

  function saveIndexState() {
    try {
      var state = {
        tabId: getActiveTabId(),
        scrollY: window.pageYOffset || document.documentElement.scrollTop || 0,
        savedAt: Date.now()
      };
      sessionStorage.setItem(INDEX_STATE_KEY, JSON.stringify(state));
    } catch (e) {
      // ストレージ例外は無視する。
    }
  }

  function readIndexState() {
    try {
      var raw = sessionStorage.getItem(INDEX_STATE_KEY);
      if (!raw) return null;
      var state = JSON.parse(raw);
      if (!state || typeof state !== 'object') return null;
      return state;
    } catch (e) {
      return null;
    }
  }

  function shouldRestoreFromState() {
    var navEntry = (performance.getEntriesByType && performance.getEntriesByType('navigation')[0]) || null;
    var isBackForward = !!(navEntry && navEntry.type === 'back_forward');
    var sameOriginReferrer = document.referrer && document.referrer.indexOf(location.origin) === 0;
    return isBackForward || sameOriginReferrer;
  }

  function loadDeferredPanelMedia(panel) {
    if (!panel) return;
    panel.querySelectorAll('source[data-srcset]').forEach(function (source) {
      if (!source.getAttribute('srcset')) {
        source.setAttribute('srcset', source.getAttribute('data-srcset'));
      }
    });
    panel.querySelectorAll('img[data-src]').forEach(function (img) {
      if (!img.getAttribute('data-loaded-src')) {
        img.setAttribute('src', img.getAttribute('data-src'));
        img.setAttribute('data-loaded-src', 'true');
      }
    });
    panel.querySelectorAll('video[data-poster]').forEach(function (video) {
      if (!video.getAttribute('poster')) {
        video.setAttribute('poster', video.getAttribute('data-poster'));
      }
    });
  }

  function activateTab(targetId, options) {
    options = options || {};
    var shouldScroll = options.scroll !== false;
    var updateHash = options.updateHash === true;
    var focusPanel = options.focusPanel === true;

    var tabButtons = document.querySelectorAll('.tab-btn');
    var tabPanels = document.querySelectorAll('.tab-panel');
    var targetPanel = document.getElementById(targetId);
    var targetButton = document.querySelector('.tab-btn[data-tab="' + targetId + '"]');

    if (!targetPanel || !targetButton) return;

    tabButtons.forEach(function (btn) {
      btn.classList.remove('active');
      btn.setAttribute('aria-selected', 'false');
      btn.setAttribute('tabindex', '-1');
    });

    tabPanels.forEach(function (panel) {
      panel.classList.remove('active');
    });

    targetButton.classList.add('active');
    targetButton.setAttribute('aria-selected', 'true');
    targetButton.setAttribute('tabindex', '0');
    targetPanel.classList.add('active');
    loadDeferredPanelMedia(targetPanel);

    var tabScroller = targetButton.closest('.tab-nav');
    if (tabScroller && window.matchMedia('(max-width: 768px)').matches) {
      requestAnimationFrame(function () {
        var targetLeft = targetButton.offsetLeft - ((tabScroller.clientWidth - targetButton.offsetWidth) / 2);
        tabScroller.scrollLeft = Math.max(targetLeft, 0);
      });
    }

    if (updateHash && history.pushState) {
      history.pushState(null, '', '#' + targetId);
    }

    if (shouldScroll) {
      requestAnimationFrame(function () {
        scrollToMainContentTop();
        if (focusPanel) targetPanel.focus({ preventScroll: true });
      });
    } else if (focusPanel) {
      targetPanel.focus();
    }
  }

  window.activateTab = activateTab;

  function showSectionInTab(section) {
    var hostPanel = section.closest('.tab-panel');
    if (!hostPanel) return false;
    activateTab(hostPanel.id, { scroll: false, updateHash: false });
    var collapsed = section.querySelector('details.philosophy-details');
    if (collapsed) collapsed.open = true;
    requestAnimationFrame(function () { section.scrollIntoView(); });
    return true;
  }

  function initTabs() {
    var tabNav = document.querySelector('.tab-nav-inner[role="tablist"]');
    var tabButtons = document.querySelectorAll('.tab-btn');
    if (!tabButtons.length) return;

    tabButtons.forEach(function (btn) {
      btn.addEventListener('click', function () {
        activateTab(btn.getAttribute('data-tab'), {
          scroll: true,
          updateHash: true,
          focusPanel: false
        });
        saveIndexState();
      });
    });

    if (tabNav) {
      tabNav.addEventListener('keydown', function (e) {
        var buttons = Array.prototype.slice.call(tabButtons);
        var currentIndex = buttons.indexOf(document.activeElement);
        if (currentIndex < 0) return;

        var target = null;
        if (e.key === 'ArrowRight' || e.key === 'ArrowDown') {
          target = buttons[currentIndex + 1] || buttons[0];
        } else if (e.key === 'ArrowLeft' || e.key === 'ArrowUp') {
          target = buttons[currentIndex - 1] || buttons[buttons.length - 1];
        } else if (e.key === 'Home') {
          target = buttons[0];
        } else if (e.key === 'End') {
          target = buttons[buttons.length - 1];
        }

        if (target) {
          e.preventDefault();
          target.focus();
          activateTab(target.getAttribute('data-tab'), {
            scroll: false,
            updateHash: true,
            focusPanel: false
          });
          saveIndexState();
        }
      });
    }

    document.addEventListener('click', function (e) {
      var rankingTrigger = e.target.closest('[data-ranking-trigger]');
      if (rankingTrigger) {
        if (e.defaultPrevented || e.button !== 0) return;
        if (e.metaKey || e.ctrlKey || e.shiftKey || e.altKey) return;
        e.preventDefault();
        window.switchRankingTab(rankingTrigger, rankingTrigger.dataset.rankingTrigger);
        saveIndexState();
        return;
      }

      var trigger = e.target.closest('[data-tab-trigger]');
      if (trigger) {
        if (e.defaultPrevented || e.button !== 0) return;
        if (e.metaKey || e.ctrlKey || e.shiftKey || e.altKey) return;
        e.preventDefault();
        activateTab(trigger.dataset.tabTrigger, {
          scroll: trigger.dataset.tabScroll === 'true',
          focusPanel: trigger.dataset.tabFocus === 'true',
          updateHash: trigger.dataset.tabUpdateHash === 'true'
        });
        saveIndexState();
        return;
      }

      var link = e.target.closest('a[href]');
      if (!link) return;
      if (e.defaultPrevented || e.button !== 0 || e.metaKey || e.ctrlKey || e.shiftKey || e.altKey) return;
      if (link.target === '_blank') return;

      var href = link.getAttribute('href') || '';
      if (!href || href.charAt(0) === '#') return;
      if (/^javascript:/i.test(href)) return;
      if (/\.html([?#].*)?$/i.test(href)) saveIndexState();
    });

    window.addEventListener('pagehide', saveIndexState);
    window.addEventListener('beforeunload', saveIndexState);
    window.addEventListener('popstate', function () {
      var hash = window.location.hash ? window.location.hash.substring(1) : 'home';
      var panel = document.getElementById(hash);
      if (panel && panel.classList.contains('tab-panel')) {
        activateTab(hash, { scroll: false, updateHash: false, focusPanel: false });
      } else if (!hash || hash === 'home') {
        activateTab('home', { scroll: false, updateHash: false, focusPanel: false });
      } else if (panel) {
        showSectionInTab(panel);
      }
    });

    var initialHash = window.location.hash ? window.location.hash.substring(1) : '';
    var validPanel = initialHash && document.getElementById(initialHash);

    if (validPanel && validPanel.classList.contains('tab-panel')) {
      activateTab(initialHash, { scroll: false, updateHash: false });
      return;
    }

    // A section anchor such as #article-finder or #philosophy lives inside a tab:
    // show that tab and go to the section instead of restoring the previous state.
    if (validPanel && showSectionInTab(validPanel)) return;
    var params = new URLSearchParams(window.location.search);
    if (['q', 'cat', 'ver'].some(function (key) { return params.get(key); })) return;

    if (shouldRestoreFromState()) {
      var state = readIndexState();
      if (state && state.tabId && document.getElementById(state.tabId)) {
        activateTab(state.tabId, { scroll: false, updateHash: false });
        requestAnimationFrame(function () {
          window.scrollTo(0, Math.max(state.scrollY || 0, 0));
        });
      }
    }
  }

  window.switchRankingTab = function (btn, tabId) {
    var btns = btn.parentElement.querySelectorAll('.ranking-tab-btn');
    btns.forEach(function (b) {
      b.classList.toggle('active', b === btn);
      b.setAttribute('aria-pressed', b === btn ? 'true' : 'false');
    });

    var card = btn.closest('.ranking-card');
    if (!card) return;

    var panels = card.querySelectorAll('.ranking-panel');
    panels.forEach(function (p) { p.classList.remove('active'); });

    var target = card.querySelector('#ranking-' + tabId);
    if (target) target.classList.add('active');
  };

  function copyText(text) {
    if (navigator.clipboard && window.isSecureContext) {
      return navigator.clipboard.writeText(text);
    }

    return new Promise(function (resolve, reject) {
      try {
        var focused = document.activeElement;
        var ta = document.createElement('textarea');
        ta.value = text;
        ta.setAttribute('readonly', '');
        ta.style.cssText = 'position:fixed;top:-9999px;opacity:0;';
        document.body.appendChild(ta);
        ta.select();
        ta.setSelectionRange(0, text.length);
        var ok = document.execCommand('copy');
        ok ? resolve() : reject(new Error('execCommand failed'));
      } catch (err) {
        reject(err);
      } finally {
        if (ta) ta.remove();
        if (focused && focused.focus) focused.focus({ preventScroll: true });
      }
    });
  }

  function ensureCopyAnnouncer() {
    var announcer = document.getElementById('copy-announcer');
    if (announcer) return announcer;

    announcer = document.createElement('div');
    announcer.id = 'copy-announcer';
    announcer.className = 'sr-only';
    announcer.setAttribute('role', 'status');
    announcer.setAttribute('aria-live', 'polite');
    document.body.appendChild(announcer);
    return announcer;
  }

  function announceCopy(message) {
    var announcer = ensureCopyAnnouncer();
    announcer.textContent = '';
    window.setTimeout(function () {
      announcer.textContent = message;
    }, 0);
  }

  // 原文はボタンの表示状態から切り離す。Word・Mなどの改行は維持する。
  function codeText(block) {
    if (!block) return '';
    var clone = block.cloneNode(true);
    clone.querySelectorAll('.copy-btn, .formula-copy-btn, [data-copy-ignore]').forEach(function (item) { item.remove(); });
    clone.querySelectorAll('br').forEach(function (br) { br.replaceWith('\n'); });
    var lines = Array.from(clone.querySelectorAll(':scope > .code-line'));
    var text = lines.length ? lines.map(function (line) { return line.textContent; }).join('\n') : clone.textContent;
    text = text.trim();
    if (block.dataset.lang === 'excel' && /^\{=[\s\S]*\}$/.test(text)) text = text.slice(1, -1);
    return text;
  }

  function copyWithFeedback(btn, text) {
    if (!btn || btn.dataset.copyBusy) return;
    if (!btn.dataset.copyLabel) btn.dataset.copyLabel = btn.textContent;
    window.clearTimeout(btn.copyTimer);
    btn.dataset.copyBusy = 'true';
    function finish(ok) {
      delete btn.dataset.copyBusy;
      btn.textContent = ok ? 'コピー済み' : '失敗';
      btn.classList.toggle('copied', ok);
      announceCopy(ok ? 'コピーしました' : 'コピーに失敗しました。原文を選択してコピーしてください。');
      btn.copyTimer = window.setTimeout(function () {
        btn.textContent = btn.dataset.copyLabel;
        btn.classList.remove('copied');
      }, 1600);
      if (ok) {
        var buttons = Array.from(document.querySelectorAll('.copy-btn, .formula-copy-btn'));
        sendSiteEvent('code_copy', { code_index: buttons.indexOf(btn) + 1 });
      }
    }
    if (!text) return finish(false);
    copyText(text).then(function () { finish(true); }, function () { finish(false); });
  }

  function initCopyButtons() {
    document.querySelectorAll('.code-block, .code-readonly').forEach(function (block) {
      if (block.querySelector('.copy-btn') || block.hasAttribute('data-no-copy')) return;
      var btn = document.createElement('button');
      btn.className = 'copy-btn';
      btn.type = 'button';
      btn.textContent = 'コピー';
      var label = block.dataset.label || (block.dataset.lang === 'excel' ? '数式' : 'コード');
      btn.setAttribute('aria-label', label + 'をコピーする');
      btn.addEventListener('click', function () { copyWithFeedback(btn, codeText(block)); });
      block.appendChild(btn);
    });
    document.querySelectorAll('.formula-copy-btn').forEach(function (btn) {
      btn.setAttribute('aria-label', '数式をコピーする');
      btn.addEventListener('click', function () {
        var row = btn.closest('.formula-copy-row');
        copyWithFeedback(btn, codeText(row && row.querySelector('.formula-copy-code')));
      });
    });
  }

  window.copyFormula = function (btn) {
    var parent = btn && btn.parentElement;
    if (parent) copyWithFeedback(btn, codeText(parent.querySelector('code') || parent));
  };

  // 進捗バーと読了イベントは、同じ記事範囲を1フレームに1回だけ測定する。
  function initReadingProgress() {
    var body = document.querySelector('.article-body');
    var bar = document.querySelector('.reading-progress');
    var meta = getArticleMeta();
    if (!body || (!bar && !meta)) return;
    var sent75 = false, sent90 = false, pending = false;
    function update() {
      pending = false;
      var viewport = window.innerHeight || document.documentElement.clientHeight || 1;
      var ratio = -body.getBoundingClientRect().top / Math.max(body.scrollHeight - viewport * 0.65, 1);
      if (bar) bar.style.width = (Math.max(0, Math.min(ratio, 1)) * 100).toFixed(2) + '%';
      if (meta && ratio >= 0.75 && !sent75) {
        sent75 = true;
        sendArticleEvent('article_read_75', {
          event_category: 'article_engagement', event_label: meta.path,
          article_title: meta.title, article_path: meta.path, article_section: meta.section, read_depth: 75
        });
      }
      if (meta && ratio >= 0.9 && !sent90) {
        sent90 = true;
        sendSiteEvent('scroll_90', { read_depth: 90 });
      }
    }
    function schedule() {
      if (!pending) { pending = true; window.requestAnimationFrame(update); }
    }
    window.addEventListener('scroll', schedule, { passive: true });
    window.addEventListener('resize', schedule);
    if ('ResizeObserver' in window) new ResizeObserver(schedule).observe(body);
    schedule();
  }

  function getArticleMeta() {
    var articleBody = document.querySelector('.article-body');
    var titleNode = document.querySelector('.article-header .article-title, .article-title');
    if (!articleBody || !titleNode || !document.querySelector('meta[property="og:type"][content="article"]')) return null;

    var path = location.pathname || '';
    var fileName = path.split('/').pop() || '';
    if (!fileName || fileName === 'index.html') return null;

    var normalizedPath = path.replace(/^\/Excel-No-VBA-Lab\//, '').replace(/^\//, '');
    var section = normalizedPath.split('/')[0] || 'article';

    return {
      body: articleBody,
      title: titleNode.textContent.trim(),
      path: normalizedPath,
      section: section
    };
  }

  function sendArticleEvent(eventName, params) {
    if (location.protocol === 'file:') return;
    if (typeof window.gtag !== 'function') return;

    window.gtag('event', eventName, params);
  }

  function safeStorageGet(key) {
    try {
      return localStorage.getItem(key);
    } catch (e) {
      return null;
    }
  }

  function safeStorageSet(key, value) {
    try {
      localStorage.setItem(key, value);
    } catch (e) {
      // ストレージが使えない環境では、ボタン表示だけ継続する。
    }
  }

  var ARTICLE_FEEDBACK_FORM = {
    viewUrl: 'https://docs.google.com/forms/d/e/1FAIpQLSdvSi9yzHNaPpu1HCSbSeP4qJwEfY-g633dnh_SD5Xs9kMmdw/viewform',
    nameEntry: 'entry.1002031830',
    emailEntry: 'entry.356247462',
    categoryEntry: 'entry.1026400745',
    messageEntry: 'entry.113328341'
  };

  // 記事末尾の5択（P4-2：2026-11 変更）。category は既存Googleフォームの選択肢名に合わせる
  var ARTICLE_FEEDBACK_REACTIONS = {
    solved: {
      label: '解決した',
      category: '情報交換・感想',
      placeholder: '例：Excel 2021で手順どおりにできました。'
    },
    stuck_step: {
      label: '手順◯で止まった',
      category: '記事への質問・誤り報告',
      placeholder: '例：手順3で止まりました。ボタンが見つかりません。'
    },
    error: {
      label: 'エラーが出た',
      category: '記事への質問・誤り報告',
      placeholder: '例：#VALUE! が出ます。（業務データは書かないでください）'
    },
    env_diff: {
      label: '環境が違う',
      category: '記事に関するご質問',
      placeholder: '例：Excel 2016／Mac版／Web版を使っています。'
    },
    more: {
      label: 'もっと詳しく',
      category: '記事に関するご質問',
      placeholder: '例：複数条件の場合の例がほしいです。'
    }
  };

  function buildArticleCommentUrl(meta, reactionId, comment, allowPublish) {
    var reaction = ARTICLE_FEEDBACK_REACTIONS[reactionId] || ARTICLE_FEEDBACK_REACTIONS.more;

    var message = [
      '【記事末尾の匿名質問・コメント】',
      '記事名: ' + meta.title,
      '記事URL: ' + location.href.split('#')[0],
      '反応: ' + reaction.label,
      '匿名での掲載許可: ' + (allowPublish ? 'はい' : 'いいえ'),
      '',
      comment
    ].join('\n');

    var url = new URL(ARTICLE_FEEDBACK_FORM.viewUrl);
    url.searchParams.set('usp', 'pp_url');
    url.searchParams.set(ARTICLE_FEEDBACK_FORM.nameEntry, '匿名フィードバック');
    url.searchParams.set(ARTICLE_FEEDBACK_FORM.emailEntry, 'anonymous-feedback@example.invalid');
    url.searchParams.set(ARTICLE_FEEDBACK_FORM.categoryEntry, reaction.category);
    url.searchParams.set(ARTICLE_FEEDBACK_FORM.messageEntry, message);
    return url.href;
  }

  function initArticleFeedback() {
    var meta = getArticleMeta();
    if (!meta) return;
    if (meta.body.querySelector('.article-feedback')) return;

    var reactionStorageKey = 'excel_no_vba_lab_feedback_reaction_' + meta.path;
    var legacyStorageKey = 'excel_no_vba_lab_helpful_' + meta.path;
    var selectedReaction = safeStorageGet(reactionStorageKey);

    if (!ARTICLE_FEEDBACK_REACTIONS[selectedReaction]) {
      selectedReaction = safeStorageGet(legacyStorageKey) === '1' ? 'solved' : '';
    }

    var feedback = document.createElement('aside');
    feedback.className = 'article-feedback';
    feedback.setAttribute('aria-label', '記事へのフィードバック');

    var textWrap = document.createElement('div');
    textWrap.className = 'article-feedback-text';

    var heading = document.createElement('h2');
    heading.textContent = 'この記事はどうでしたか？';

    var note = document.createElement('p');
    note.textContent = '当てはまるものを1つ押してください。押した方にだけ1行の入力欄が出ます。名前・メールアドレスは不要です。業務データ・個人情報は書かないでください。';

    textWrap.appendChild(heading);
    textWrap.appendChild(note);

    var optionWrap = document.createElement('div');
    optionWrap.className = 'article-feedback-options';

    var status = document.createElement('p');
    status.className = 'article-feedback-status';
    status.setAttribute('role', 'status');
    status.setAttribute('aria-live', 'polite');
    status.textContent = selectedReaction ? '種類を選択済みです。下の入力欄から送れます。' : '';

    var commentPanel = document.createElement('div');
    commentPanel.className = 'article-feedback-comment';
    commentPanel.hidden = !selectedReaction;

    var commentLabel = document.createElement('label');
    commentLabel.className = 'article-feedback-comment-label';
    commentLabel.textContent = 'ひとこと（任意・200文字以内）';

    var textarea = document.createElement('input');
    textarea.type = 'text';
    textarea.className = 'article-feedback-textarea article-feedback-input';
    textarea.maxLength = 200;
    textarea.placeholder = selectedReaction && ARTICLE_FEEDBACK_REACTIONS[selectedReaction] ? ARTICLE_FEEDBACK_REACTIONS[selectedReaction].placeholder : '';
    commentLabel.appendChild(textarea);

    var counter = document.createElement('span');
    counter.className = 'article-feedback-counter';
    counter.textContent = '0 / 200';

    textarea.addEventListener('input', function () {
      counter.textContent = textarea.value.length + ' / 200';
    });

    var publishLabel = document.createElement('label');
    publishLabel.className = 'article-feedback-publish';
    var publishCheckbox = document.createElement('input');
    publishCheckbox.type = 'checkbox';
    publishLabel.appendChild(publishCheckbox);
    publishLabel.appendChild(document.createTextNode(' 内容を匿名の「読者の声」として掲載してよい'));

    var honeyLabel = document.createElement('label');
    honeyLabel.className = 'article-feedback-honeypot';
    honeyLabel.setAttribute('aria-hidden', 'true');
    honeyLabel.textContent = '会社名';
    var honeyInput = document.createElement('input');
    honeyInput.type = 'text';
    honeyInput.tabIndex = -1;
    honeyInput.autocomplete = 'off';
    honeyLabel.appendChild(honeyInput);

    var commentActions = document.createElement('div');
    commentActions.className = 'article-feedback-comment-actions';

    var submitButton = document.createElement('button');
    submitButton.type = 'button';
    submitButton.className = 'article-feedback-submit';
    submitButton.textContent = '確認画面へ進む（Googleフォーム）';

    var confirmationLink = document.createElement('a');
    confirmationLink.className = 'article-feedback-detail-link';
    confirmationLink.target = '_blank';
    confirmationLink.rel = 'noopener';
    confirmationLink.textContent = '確認フォームを開き直す';
    confirmationLink.hidden = true;

    function invalidateConfirmation() {
      if (confirmationLink.hidden) return;
      confirmationLink.hidden = true;
      confirmationLink.removeAttribute('href');
      status.textContent = '内容が変わりました。改めて確認画面へ進んでください。';
    }
    textarea.addEventListener('input', invalidateConfirmation);
    publishCheckbox.addEventListener('change', invalidateConfirmation);

    var detailLink = document.createElement('a');
    detailLink.className = 'article-feedback-detail-link';
    detailLink.href = 'https://forms.gle/6SnCHNWK6EcRy1XG8';
    detailLink.target = '_blank';
    detailLink.rel = 'noopener';
    detailLink.textContent = '個別の返信が必要な方 → お問い合わせフォーム';

    submitButton.addEventListener('click', function () {
      var comment = textarea.value.trim() || '（ひとことなし）';

      if (honeyInput.value) {
        status.textContent = '入力内容を確認してください。';
        return;
      }

      if (!navigator.onLine && location.protocol !== 'file:') {
        status.textContent = '通信できませんでした。接続を確認してもう一度お試しください。';
        return;
      }

      if (location.protocol === 'file:' || location.hostname === 'localhost' || location.hostname === '127.0.0.1') {
        status.textContent = 'ローカル確認中のためフォームを開いていません。公開ページでは確認画面へ進みます。';
        return;
      }

      var confirmationUrl = buildArticleCommentUrl(meta, selectedReaction || 'more', comment, publishCheckbox.checked);
      confirmationLink.href = confirmationUrl;
      confirmationLink.hidden = false;
      window.open(confirmationUrl, '_blank', 'noopener');
      status.textContent = '確認画面へ進みます。Googleフォーム内の［送信］を押して完了してください。画面が開かない場合は「確認フォームを開き直す」を使えます。入力内容はこのページに残しています。';

      sendArticleEvent('article_comment_form_open', {
        event_category: 'article_feedback',
        event_label: meta.path,
        article_title: meta.title,
        article_path: meta.path,
        article_section: meta.section,
        feedback_reaction: selectedReaction || 'more',
        publish_allowed: publishCheckbox.checked ? 'yes' : 'no'
      });
    });

    commentActions.appendChild(submitButton);
    commentActions.appendChild(confirmationLink);
    commentActions.appendChild(detailLink);
    commentPanel.appendChild(commentLabel);
    commentPanel.appendChild(counter);
    commentPanel.appendChild(publishLabel);
    commentPanel.appendChild(honeyLabel);
    commentPanel.appendChild(commentActions);

    Object.keys(ARTICLE_FEEDBACK_REACTIONS).forEach(function (reactionId) {
      var reaction = ARTICLE_FEEDBACK_REACTIONS[reactionId];
      var button = document.createElement('button');
      button.type = 'button';
      button.className = 'article-feedback-option';
      button.textContent = reaction.label;
      button.setAttribute('data-reaction', reactionId);
      button.setAttribute('aria-pressed', selectedReaction === reactionId ? 'true' : 'false');
      if (selectedReaction === reactionId) button.classList.add('selected');

      button.addEventListener('click', function () {
        var previousReaction = selectedReaction;
        if (selectedReaction !== reactionId) invalidateConfirmation();
        selectedReaction = reactionId;
        safeStorageSet(reactionStorageKey, reactionId);
        if (reactionId === 'solved') safeStorageSet(legacyStorageKey, '1');

        optionWrap.querySelectorAll('.article-feedback-option').forEach(function (option) {
          var selected = option.getAttribute('data-reaction') === reactionId;
          option.classList.toggle('selected', selected);
          option.setAttribute('aria-pressed', selected ? 'true' : 'false');
        });

        status.textContent = '「' + ARTICLE_FEEDBACK_REACTIONS[reactionId].label + '」を選びました。よければひとこと添えて送信してください。';
        commentPanel.hidden = false;
        textarea.placeholder = ARTICLE_FEEDBACK_REACTIONS[reactionId].placeholder;

        if (previousReaction !== reactionId) {
          sendArticleEvent('article_feedback_reaction', {
            event_category: 'article_feedback',
            event_label: meta.path,
            article_title: meta.title,
            article_path: meta.path,
            article_section: meta.section,
            feedback_reaction: reactionId
          });

          if (reactionId === 'solved') {
            sendArticleEvent('article_helpful_click', {
              event_category: 'article_feedback',
              event_label: meta.path,
              article_title: meta.title,
              article_path: meta.path,
              article_section: meta.section
            });
          }
        }
      });

      optionWrap.appendChild(button);
    });

    feedback.appendChild(textWrap);
    feedback.appendChild(optionWrap);
    feedback.appendChild(status);
    feedback.appendChild(commentPanel);

    var nav = meta.body.querySelector('.stage-nav');
    if (nav && nav.parentNode === meta.body) {
      meta.body.insertBefore(feedback, nav);
    } else {
      meta.body.appendChild(feedback);
    }
  }

  if ('scrollRestoration' in history) {
    history.scrollRestoration = 'auto';
  }

  // ===== GA4 読者行動イベント（P4-1：2026-11 追加） =====
  function getArticleSlug() {
    var p = (location.pathname || '').replace(/^\/Excel-No-VBA-Lab\//, '').replace(/^\//, '');
    p = p.replace(/index\.html$/, '').replace(/\.html$/, '').replace(/\/$/, '');
    return p || 'home';
  }

  function sendSiteEvent(eventName, params) {
    if (location.protocol === 'file:') return;
    if (typeof window.gtag !== 'function') return;
    var payload = { article_slug: getArticleSlug() };
    Object.keys(params || {}).forEach(function (k) { payload[k] = params[k]; });
    window.gtag('event', eventName, payload);
  }

  function initAnalyticsEvents() {
    document.addEventListener('click', function (event) {
      var target = event.target;
      if (!target || !target.closest) return;
      var link = target.closest('a[href]');
      // 公開サンプルのファイル名だけを記録する。入力値・生成したURLは含めない。
      if (link && link.href.startsWith(SITE_ROOT + 'samples/')) {
        var file = new URL(link.href).pathname.split('/').pop();
        if (/\.(csv|txt|xlsx|zip)$/i.test(file)) {
          sendSiteEvent('sample_download', { file_name: file });
          return;
        }
      }

      // next_article_click：シリーズ・関連記事・次の記事へのリンク
      if (link && link.closest('.stage-nav, .series-nav, .related-articles, .related-articles-section, .related, .next-article, .article-neighbors, [data-ga-next]')) {
        sendSiteEvent('next_article_click', {
          link_url: link.getAttribute('href') || '',
          link_text: (link.textContent || '').trim().slice(0, 80)
        });
      }
    }, true);

  }

  function initArticleSearch() {
    var form = document.getElementById('article-search-form');
    if (!form) return;
    var input = document.getElementById('article-search-input');
    var status = document.getElementById('article-search-status');
    var list = document.getElementById('article-search-results');
    var categorySelect = document.getElementById('article-search-category');
    var versionSelect = document.getElementById('article-search-version');
    var finder = document.getElementById('article-finder');
    var syncsUrl = !!document.getElementById('home');
    var requestId = 0;
    var indexed;
    var debounce;
    var PAGE_SIZE = 20;
    function plainText(html) { var box = document.createElement('div'); box.innerHTML = html || ''; return box.textContent || ''; }
    const search = window.ExcelArticleSearch;
    let headingRequest;
    async function getIndex() {
      if (!indexed) {
        if (!preview && !headingRequest) {
          headingRequest = fetch(SITE_ROOT + 'search-headings.json', {cache:'no-cache'}).then(r => r.ok ? r.json() : {}).catch(() => ({}));
        }
        const [data,remoteHeadings] = await Promise.all([loadCatalog(),headingRequest]);
        const headings = preview ? data.headings : remoteHeadings;
        indexed = data.articles.filter(a => !a.is_prep).map(article => {
          const extra = [SEARCH_CATEGORIES[article.category], article.category, SEARCH_SUBCATEGORIES[article.subcategory], article.version].concat(article.tags || []).join(' ');
          return search.index(article,plainText(article.title),plainText(article.summary),extra,headings[article.url] || []);
        });
      }
      return indexed;
    }
    function renderItem({entry,hint,anchor}) {
      var article = entry.article;
      var item = document.createElement('li'); item.className = 'article-item search-result';
      var link = document.createElement('a'); link.className = 'article-link'; link.href = article.url + (anchor ? '#' + anchor.id : '');
      link.textContent = anchor ? anchor.title : entry.title;
      var summary = document.createElement('p'); summary.className = 'article-summary'; summary.textContent = entry.summary;
      var meta = document.createElement('p'); meta.className = 'search-result-meta';
      function addTag(text, className) {
        if (!text) return;
        var tag = document.createElement('span'); tag.textContent = text;
        if (className) tag.className = className;
        meta.appendChild(tag);
      }
      addTag(SEARCH_CATEGORIES[article.category]);
      addTag(article.version);
      if (article.level) addTag(({7:'仕組みを解説',8:'数式例・解説あり'})[article.level] || 'Lv.' + article.level);
      if (article.subcategory === 'vba') addTag('VBA利用環境向け', 'search-tag-env');
      if (article.subcategory === 'ai') addTag('AI利用環境向け', 'search-tag-env');
      item.append(link, meta, summary);
      if (!anchor && hint && !hint.includes(entry.title)) {
        const section = document.createElement('p');
        section.className = 'search-match';
        section.textContent = '関連する見出し・悩み　' + hint;
        item.appendChild(section);
      }
      return item;
    }
    function renderResults(matches, shown) {
      list.replaceChildren();
      matches.slice(0, shown).forEach(function (match) { list.appendChild(renderItem(match)); });
      if (matches.length > shown) {
        var row = document.createElement('li'); row.className = 'search-more';
        var more = document.createElement('button'); more.type = 'button';
        more.textContent = 'さらに表示（残り' + (matches.length - shown) + '件）';
        more.addEventListener('click', function () {
          renderResults(matches, shown + PAGE_SIZE);
          var next = list.children[shown];
          var nextLink = next && next.querySelector('a, button');
          if (nextLink) nextLink.focus();
        });
        row.appendChild(more); list.appendChild(row);
      }
    }
    function describeFilter(query, category, version) {
      var parts = [];
      if (category && SEARCH_CATEGORIES[category]) parts.push(SEARCH_CATEGORIES[category]);
      var excel = version && query.version ? Math.min(version,query.version) : version || query.version;
      if (excel) parts.push('Excel ' + excel + 'で使える記事（各記事の対応表示による）');
      return parts.length ? '［' + parts.join('・') + '］' : '';
    }
    function offerWithoutVersion(count) {
      var row = document.createElement('li'); row.className = 'search-more';
      var clear = document.createElement('button'); clear.type = 'button';
      clear.textContent = '対応Excelの指定を外して表示（' + count + '件）';
      clear.addEventListener('click', function () {
        if (versionSelect) versionSelect.value = '';
        input.value = input.value.normalize('NFKC').replace(/((?:excel|エクセル)\s*)?(2016|2019|2021|2024)/ig, ' ').replace(/\s+/g, ' ').trim();
        run(true);
      });
      row.appendChild(clear); list.appendChild(row);
    }
    function syncUrl(query, category, version) {
      if (!syncsUrl || !history.replaceState) return;
      var params = new URLSearchParams(window.location.search);
      ['q', 'cat', 'ver'].forEach(function (key) { params.delete(key); });
      if (query) params.set('q', query);
      if (category) params.set('cat', category);
      if (version) params.set('ver', version);
      var encoded = params.toString();
      history.replaceState(null, '', window.location.pathname + (encoded ? '?' + encoded : '') + window.location.hash);
    }
    async function run(updateUrl) {
      var currentRequest = ++requestId;
      var raw = input.value.trim();
      var query = search.parse(raw);
      var category = categorySelect ? categorySelect.value : '';
      var version = versionSelect ? +versionSelect.value || 0 : 0;
      if (updateUrl) syncUrl(raw, category, version);
      if (!query.terms.length && !query.version && !category && !version) {
        list.replaceChildren();
        status.textContent = 'キーワードを入力してください。';
        return;
      }
      status.textContent = '記事を検索しています…';
      try {
        var entries = await getIndex();
        if (currentRequest !== requestId) return;

        var matches = search.find(entries, query, category, version);
        renderResults(matches, PAGE_SIZE);
        status.textContent = matches.length
          ? matches.length + '件の記事が見つかりました。' + describeFilter(query, category, version)
          : '一致する記事がありません。短い言葉に変えるか、目的別の入口から探してください。' + describeFilter(query, category, version);
        if (!matches.length) {
          const near = search.find(entries,query,category,version,true).slice(0,3);
          if (near.length) {
            status.textContent = 'すべての語に一致する記事はありません。一部の語に一致する候補を表示します。' + describeFilter(query,category,version);
            renderResults(near,3);
          }
          if (category && search.find(entries,query,'',version).length) {
            const row = document.createElement('li');
            row.className = 'search-more';
            const clear = document.createElement('button');
            clear.type = 'button';
            clear.textContent = 'カテゴリの指定を外して検索';
            clear.addEventListener('click', () => { categorySelect.value=''; run(true); });
            row.appendChild(clear);
            list.appendChild(row);
          }
        }
        if (!matches.length && (version || query.version)) {
          var relaxed = search.find(entries, { ...query, version: 0 }, category, 0);
          if (relaxed.length) offerWithoutVersion(relaxed.length);
        }
      } catch (error) { if (currentRequest === requestId) status.textContent = '記事一覧を読み込めませんでした。再検索するか、目的別の入口から探してください。'; }
    }
    form.addEventListener('submit', function (event) {
      event.preventDefault();
      window.clearTimeout(debounce);
      run(true);
    });
    function onSearchInput(event) {
      if (event.isComposing) return;
      window.clearTimeout(debounce);
      if (!input.value.trim()) { run(true); return; }
      if (input.value.trim().length < 2) {
        requestId++;
        syncUrl('', categorySelect && categorySelect.value, versionSelect && versionSelect.value);
        list.replaceChildren();
        status.textContent = '1文字の検索は検索ボタンを押してください。';
        return;
      }
      debounce = window.setTimeout(function () { run(true); }, 300);
    }
    input.addEventListener('input', onSearchInput);
    input.addEventListener('compositionend', onSearchInput);
    [categorySelect, versionSelect].forEach(function (select) {
      if (select) select.addEventListener('change', function () { run(true); });
    });
    if (finder) {
      finder.querySelectorAll('[data-search-example]').forEach(function (button) {
        button.addEventListener('click', function () {
          input.value = button.getAttribute('data-search-example');
          run(true);
          input.focus();
        });
      });
    }
    if (syncsUrl) {
      var params = new URLSearchParams(window.location.search);
      if (params.get('q') || params.get('cat') || params.get('ver')) {
        input.value = params.get('q') || '';
        if (categorySelect) categorySelect.value = params.get('cat') || '';
        if (versionSelect) versionSelect.value = params.get('ver') || '';
        run(false).then(function () {
          var navEntry = performance.getEntriesByType && performance.getEntriesByType('navigation')[0];
          var state = readIndexState();
          if (navEntry && navEntry.type === 'back_forward' && state) window.scrollTo(0, Math.max(state.scrollY || 0, 0));
        });
      }
    }
  }

  // 記事を探すときの表記ゆれ（全角半角・カタカナ表記・送り仮名）をそろえる。
  var SEARCH_CATEGORIES = { functions: '関数', powerquery: 'Power Query', cobol: 'COBOL帳票', qr: 'QR入力', others: '現場実務', thinking: '技術の流れ', unlocked: 'VBA・AI', resources: '資料' };
  var SEARCH_SUBCATEGORIES = { word: 'Word', print: '印刷', speed: '速度 高速化', pdf: 'PDF', ai: 'AI', vba: 'VBA', data: 'データ整理', office: '録画 手順共有', ui: '操作', migration: '移行 マクロ' };
  var SEARCH_HUBS = { functions: 'functions/', powerquery: 'powerquery/', cobol: 'cobol/', qr: 'qr/', others: 'others/', thinking: 'thinking/', unlocked: 'unlocked/' };
  // 公開済みの長い記事は _dev/add_static_toc.py で静的な目次を持つ。これは未処理の新規記事向けの補完。
  function initAutoToc() {
    var body = document.querySelector('.article-body');
    if (!body) return;
    var existing = body.querySelector('details.auto-toc');
    if (existing && window.matchMedia('(max-width: 768px)').matches) existing.open = false;
    if (existing || body.querySelector('.toc-box, .toc, nav[aria-label*="目次"], [data-toc]')) return;
    if (Array.from(body.querySelectorAll('h2, h3, h4, summary')).some(function (h) { return h.textContent.includes('目次'); })) return;
    var headings = Array.prototype.filter.call(body.querySelectorAll('h2'), function (heading) {
      return !heading.closest('.related-articles-section, .related-articles') && heading.textContent.indexOf('関連記事') < 0;
    });
    if (headings.length < 4) return;
    var details = document.createElement('details');
    details.className = 'auto-toc';
    details.open = !window.matchMedia('(max-width: 768px)').matches;
    var summary = document.createElement('summary');
    summary.textContent = '目次（' + headings.length + '項目）';
    var nav = document.createElement('nav');
    nav.setAttribute('aria-label', '記事内の目次');
    var list = document.createElement('ol');
    headings.forEach(function (heading, index) {
      var anchor = heading.id || (heading.parentElement.matches('section[id]') && heading.parentElement.querySelector('h2') === heading && heading.parentElement.id);
      if (!anchor) {
        var n = index + 1;
        while (document.getElementById('sec-' + n)) n++;
        heading.id = anchor = 'sec-' + n;
      }
      var item = document.createElement('li');
      var link = document.createElement('a');
      link.href = '#' + anchor;
      link.textContent = heading.textContent.replace(/\s+/g, ' ').trim();
      item.appendChild(link); list.appendChild(item);
    });
    nav.appendChild(list);
    details.append(summary, nav);
    var header = body.querySelector('.article-header');
    if (header && header.parentNode === body) body.insertBefore(details, header.nextSibling);
    else body.insertBefore(details, body.firstChild);
  }

  // シリーズ案内がない記事に、同じ分類の前後の記事とカテゴリ一覧への導線を付ける。
  function initArticleNeighbors() {
    var body = document.querySelector('.article-body');
    if (!body || !document.querySelector('meta[property="og:type"][content="article"]')) return;
    if (body.querySelector('.series-nav, .stage-nav, .nav-series, .next-link, .next-page-link, .prev-page-link, .nav-link-box')) return;
    var current = decodeURI(window.location.pathname).slice(decodeURI(new URL(SITE_ROOT).pathname).length);
    function build() {
      loadCatalog().then(function (data) {
        var list = data.articles.filter(function (article) { return !article.is_prep && !article.kind && article.url.indexOf('?') < 0; });
        var self = list.filter(function (article) { return article.url === current; })[0];
        if (!self || !SEARCH_HUBS[self.category]) return;
        var siblings = list.filter(function (article) { return article.category === self.category && article.subcategory === self.subcategory; });
        var position = siblings.indexOf(self);
        var nav = document.createElement('nav');
        nav.className = 'article-neighbors';
        nav.setAttribute('aria-label', '同じ分類の前後の記事');
        function addLink(article, label, className) {
          if (!article) return;
          var link = document.createElement('a');
          link.className = className;
          link.href = SITE_ROOT + article.url;
          var caption = document.createElement('span'); caption.textContent = label;
          var title = document.createElement('strong');
          var box = document.createElement('div'); box.innerHTML = article.title; title.textContent = box.textContent;
          link.append(caption, title); nav.appendChild(link);
        }
        addLink(siblings[position - 1], '← 前の記事', 'article-neighbor-prev');
        addLink(siblings[position + 1], '次の記事 →', 'article-neighbor-next');
        var hub = document.createElement('a');
        hub.className = 'article-neighbor-hub';
        var isWordGuide = self.subcategory === 'word';
        hub.href = SITE_ROOT + (isWordGuide ? 'others/word/' : SEARCH_HUBS[self.category]) + (preview ? 'index.html' : '');
        hub.textContent = isWordGuide ? 'Word差し込み印刷ガイドへ' : SEARCH_CATEGORIES[self.category] + 'の記事一覧へ';
        nav.appendChild(hub);
        var feedback = body.querySelector('.article-feedback');
        body.insertBefore(nav, feedback && feedback.parentNode === body ? feedback : null);
      }).catch(function () { /* 導線の補助なので、読み込めなければ何も足さない。 */ });
    }
    var footer = document.querySelector('.site-footer');
    if (!('IntersectionObserver' in window) || !footer) { build(); return; }
    var observer = new IntersectionObserver(function (entries) {
      if (!entries.some(function (entry) { return entry.isIntersecting; })) return;
      observer.disconnect();
      build();
    }, { rootMargin: '1200px 0px' });
    observer.observe(footer);
  }

  function initCuratedCounts() {
    document.querySelectorAll('.curated-tabs [data-ranking-trigger]').forEach(function (button) {
      var panel = document.getElementById('ranking-' + button.getAttribute('data-ranking-trigger'));
      var count = button.querySelector('.curated-tab-count');
      if (panel && count) count.textContent = panel.querySelectorAll('.curated-card').length;
    });
  }

  document.addEventListener('DOMContentLoaded', function () {
    if (preview) previewLinks();
    initArticleSearch();
    initCuratedCounts();
    initLayoutVars();
    initResponsiveTables();
    initSheetTabs();
    initAutoToc();
    initArticleNeighbors();
    initTabs();
    initCopyButtons();
    initReadingProgress();
    initArticleFeedback();
    initAnalyticsEvents();
    document.addEventListener('formula-generated', function (event) {
      if (event.target.id === 'fw-gen') sendSiteEvent('tool_generate', { tool_name: 'fixed_width_formula_maker' });
    });
  });
})();
