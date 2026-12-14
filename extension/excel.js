/* Discord → Excel 偽裝外觀
 *
 * 產生假的 Excel 外框（標題列、功能區、資料編輯列、欄標題、工作表索引標籤、狀態列），
 * 並把 Discord 的資訊對應上去：
 *   頻道       → 底部的工作表索引標籤
 *   最前面的「私訊」索引標籤 → 在私訊和上次所在的伺服器頻道之間來回切換
 *   點一則訊息 → 名稱方塊顯示 C{列號}，資料編輯列顯示訊息內容
 *   圖片／影片／貼圖／附件 → 只顯示網址
 *   左側頻道列表、右側成員列表 → 藏起來
 *   「檔案」索引標籤 → 開啟使用者設定
 *   分頁標題   → 「xxx.xlsx - Excel」，favicon 換成綠色試算表圖示
 *
 * 快捷鍵
 *   Alt+Shift+X  開／關 Excel 外觀
 *   Esc 連按兩下 老闆鍵：蓋上一張真的財務報表，再連按兩下回來
 *   Ctrl+F1      收合／展開功能區（跟 Excel 一樣）
 */
(() => {
  'use strict';
  if (window.__xlDisguise) return;
  window.__xlDisguise = true;

  const html = document.documentElement;
  const store = {
    get(k, d) { try { const v = localStorage.getItem('xl:' + k); return v === null ? d : JSON.parse(v); } catch { return d; } },
    set(k, v) { try { localStorage.setItem('xl:' + k, JSON.stringify(v)); } catch { /* 無痕模式等 */ } },
  };

  const FILE_NAME = store.get('fileName', '2026_Q4_營運預算_v3.xlsx');
  const USER_INITIALS = store.get('initials', 'WC');

  // Discord 載入後會整個重設 <html> 的 class（寫入 theme-dark 等），把我們的 class 洗掉。
  // 所以我們自己記住要哪些 class，<html> 的 class 一變動就補回去。
  const OWN = ['xl-on', 'xl-ribbon-collapsed', 'xl-boss'];
  const want = new Set();
  function keepClasses() {
    for (const c of OWN) {
      const w = want.has(c);
      if (html.classList.contains(c) !== w) html.classList.toggle(c, w);
    }
  }
  function setCls(c, on) {
    if (on) want.add(c); else want.delete(c);
    keepClasses();
  }
  new MutationObserver(keepClasses).observe(html, { attributes: true, attributeFilter: ['class'] });

  // 盡早套上 class，避免先閃一下原本的 Discord
  setCls('xl-on', store.get('on', true));
  setCls('xl-ribbon-collapsed', store.get('ribbonCollapsed', false));

  // ------------------------------------------------------------------
  // 小工具
  // ------------------------------------------------------------------
  const h = (tag, attrs = {}, ...kids) => {
    const el = document.createElement(tag);
    for (const [k, v] of Object.entries(attrs)) {
      if (k === 'class') el.className = v;
      else if (k === 'html') el.innerHTML = v;
      else if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
      else el.setAttribute(k, v);
    }
    for (const kid of kids.flat()) if (kid != null) el.append(kid);
    return el;
  };
  const colName = (i) => {           // 0 → A, 25 → Z, 26 → AA
    let s = '';
    for (i += 1; i > 0; i = Math.floor((i - 1) / 26)) s = String.fromCharCode(65 + ((i - 1) % 26)) + s;
    return s;
  };
  const cssPx = (name) => parseFloat(getComputedStyle(html).getPropertyValue(name)) || 0;
  // 訊息內容所在的欄：A 名字、B 時間，再往右空 --xl-skip 欄
  const msgCol = () => colName(2 + (parseInt(getComputedStyle(html).getPropertyValue('--xl-skip'), 10) || 0));
  const debounce = (fn, ms) => { let t; return (...a) => { clearTimeout(t); t = setTimeout(() => fn(...a), ms); }; };

  // 簡單的線條圖示（不是 Office 的圖示，只是長得像功能區按鈕）
  const ICON = {
    save: '<svg viewBox="0 0 16 16"><path d="M2.5 2.5h9l2 2v9h-11z"/><path d="M5 2.5v4h6v-4M4.5 13.5v-4h7v4"/></svg>',
    undo: '<svg viewBox="0 0 16 16"><path d="M5 4L2 7l3 3"/><path d="M2 7h8a4 4 0 010 8H8"/></svg>',
    redo: '<svg viewBox="0 0 16 16"><path d="M11 4l3 3-3 3"/><path d="M14 7H6a4 4 0 000 8h2"/></svg>',
    search: '<svg viewBox="0 0 16 16"><circle cx="6.5" cy="6.5" r="4.5"/><path d="M10 10l4.5 4.5"/></svg>',
    paste: '<svg viewBox="0 0 28 28"><rect x="5" y="5" width="15" height="19" rx="1.5"/><path d="M9 5V3.5h7V5"/><rect x="12" y="11" width="11" height="14" fill="#fff"/><path d="M14.5 15h6M14.5 18h6M14.5 21h4"/></svg>',
    cut: '<svg viewBox="0 0 16 16"><circle cx="4.5" cy="12" r="2"/><circle cx="11.5" cy="12" r="2"/><path d="M5.8 10.5L11 2M10.2 10.5L5 2"/></svg>',
    copy: '<svg viewBox="0 0 16 16"><rect x="5" y="5" width="8.5" height="9.5"/><path d="M3 11V2.5h7.5"/></svg>',
    brush: '<svg viewBox="0 0 16 16"><path d="M3 2.5h9v3H3zM12 4h1.5v3.5H8V10"/><path d="M7 10h2v4.5H7z"/></svg>',
    alignL: '<svg viewBox="0 0 16 16"><path d="M2 3.5h12M2 6.5h8M2 9.5h12M2 12.5h8"/></svg>',
    alignC: '<svg viewBox="0 0 16 16"><path d="M2 3.5h12M4 6.5h8M2 9.5h12M4 12.5h8"/></svg>',
    alignR: '<svg viewBox="0 0 16 16"><path d="M2 3.5h12M6 6.5h8M2 9.5h12M6 12.5h8"/></svg>',
    alignT: '<svg viewBox="0 0 16 16"><path d="M2 2.5h12M8 5v9M5.5 7.5L8 5l2.5 2.5"/></svg>',
    alignM: '<svg viewBox="0 0 16 16"><path d="M2 8h12M8 2v4M8 10v4"/></svg>',
    alignB: '<svg viewBox="0 0 16 16"><path d="M2 13.5h12M8 2v9M5.5 8.5L8 11l2.5-2.5"/></svg>',
    wrap: '<svg viewBox="0 0 16 16"><path d="M2 3.5h12M2 7.5h10a2 2 0 010 4H8M9.5 9.5L7.5 11.5l2 2M2 11.5h3"/></svg>',
    merge: '<svg viewBox="0 0 16 16"><rect x="1.5" y="3.5" width="13" height="9"/><path d="M4 8h8M5.5 6.5L4 8l1.5 1.5M10.5 6.5L12 8l-1.5 1.5"/></svg>',
    border: '<svg viewBox="0 0 16 16"><rect x="2.5" y="2.5" width="11" height="11" stroke-dasharray="1.5 1.5"/><path d="M2.5 13.5h11"/></svg>',
    cond: '<svg viewBox="0 0 28 28"><rect x="4" y="4" width="20" height="20"/><path d="M4 10.5h20M4 17h20M12 4v20"/><rect x="13" y="11.5" width="10" height="4.5" fill="#f4b183" stroke="none"/><rect x="13" y="18" width="7" height="5" fill="#a9d08e" stroke="none"/></svg>',
    table: '<svg viewBox="0 0 28 28"><rect x="4" y="5" width="20" height="18"/><path d="M4 10h20M4 14.5h20M4 19h20M11 5v18M17.5 5v18"/><rect x="4.5" y="5.5" width="19" height="4" fill="#5b9bd5" stroke="none"/></svg>',
    styles: '<svg viewBox="0 0 28 28"><rect x="4" y="6" width="20" height="16"/><path d="M4 11.5h20M4 17h20M14 6v16"/><rect x="4.5" y="6.5" width="9" height="4.5" fill="#ffc7ce" stroke="none"/><rect x="14.5" y="12" width="9" height="4.5" fill="#c6efce" stroke="none"/></svg>',
    insert: '<svg viewBox="0 0 28 28"><rect x="4" y="5" width="16" height="18"/><path d="M4 11h16M4 17h16M12 5v18"/><path d="M22 10v8M18 14h8" stroke="#107c41" stroke-width="2"/></svg>',
    del: '<svg viewBox="0 0 28 28"><rect x="4" y="5" width="16" height="18"/><path d="M4 11h16M4 17h16M12 5v18"/><path d="M19 11l6 6M25 11l-6 6" stroke="#c42b1c" stroke-width="2"/></svg>',
    format: '<svg viewBox="0 0 28 28"><rect x="4" y="5" width="16" height="18"/><path d="M4 11h16M4 17h16M12 5v18"/><path d="M19 22l5-9 2 1-5 9z" fill="#ffd966"/></svg>',
    sort: '<svg viewBox="0 0 16 16"><path d="M4 2v12M2 12l2 2 2-2"/><text x="8" y="7" font-size="6" stroke="none" fill="#252423">A</text><text x="8" y="14" font-size="6" stroke="none" fill="#252423">Z</text></svg>',
    find: '<svg viewBox="0 0 16 16"><circle cx="6.5" cy="6.5" r="4"/><path d="M9.5 9.5l4.5 4.5"/></svg>',
    fill: '<svg viewBox="0 0 16 16"><path d="M8 2v10M4 8l4 4 4-4"/><path d="M3 14.5h10"/></svg>',
    clear: '<svg viewBox="0 0 16 16"><path d="M6 13.5L2.5 10l6-6 5 5-4.5 4.5zM8.5 13.5H14"/></svg>',
    comment: '<svg viewBox="0 0 16 16"><path d="M2.5 3h11v8H7l-3 3v-3H2.5z"/></svg>',
    share: '<svg viewBox="0 0 16 16"><path d="M8 10V2M5 5l3-3 3 3M3 8v6h10V8"/></svg>',
    appicon: '<svg class="xl-appicon" viewBox="0 0 18 18"><rect x="1" y="1" width="16" height="16" rx="2" fill="#fff"/><rect x="3" y="4" width="12" height="10" fill="none" stroke="#107c41" stroke-width="1.2"/><path d="M3 7.3h12M3 10.6h12M7 4v10M11 4v10" stroke="#107c41" stroke-width="1"/></svg>',
  };
  const FAVICON = 'data:image/svg+xml,' + encodeURIComponent(
    '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 32 32"><rect x="2" y="2" width="28" height="28" rx="4" fill="#107c41"/>' +
    '<rect x="7" y="8" width="18" height="16" fill="#fff"/><path d="M7 13.3h18M7 18.6h18M13 8v16M19 8v16" stroke="#107c41" stroke-width="1.4"/></svg>');

  const btn = (icon, label, opts = {}) =>
    h('div', { class: 'xl-btn' + (opts.big ? ' big' : ''), title: opts.title || label || '', html: (ICON[icon] || icon || '') + (label ? `<span>${label}</span>` : '') + (opts.caret ? '<span class="xl-caret">▾</span>' : '') });
  const group = (label, ...body) => h('div', { class: 'xl-group' }, h('div', { class: 'xl-group-body' }, body), h('div', { class: 'xl-group-label' }, label));
  const col = (...k) => h('div', { class: 'xl-col' }, k);
  const row = (...k) => h('div', { class: 'xl-row' }, k);
  const dd = (text, w) => h('div', { class: 'xl-dd', style: `width:${w}px` }, text);

  // ------------------------------------------------------------------
  // 建立外框
  // ------------------------------------------------------------------
  let els = {};

  function buildChrome() {
    const nameBox = h('div', { class: 'xl-namebox' }, 'A1');
    const formula = h('div', { class: 'xl-formula-input' });
    const docTitle = h('div', { class: 'xl-doctitle' });
    const sheetList = h('div', { class: 'xl-sheetlist' });
    // 滑鼠滾輪直接左右捲動工作表索引標籤
    sheetList.addEventListener('wheel', (e) => {
      const d = Math.abs(e.deltaX) > Math.abs(e.deltaY) ? e.deltaX : e.deltaY;
      if (!d) return;
      e.preventDefault();
      sheetList.style.scrollBehavior = 'auto';
      sheetList.scrollLeft += d;
      sheetList.style.scrollBehavior = '';
    }, { passive: false });
    const sheetMenu = h('div', { class: 'xl-sheetmenu' });
    const dmBtn = h('div', { class: 'xl-sheet xl-dm', title: '切換到私訊', onclick: toggleDM }, '私訊');
    const statusCount = h('span');
    const statusSel = h('span');

    const tabNames = ['常用', '插入', '繪圖', '頁面配置', '公式', '資料', '校閱', '檢視', '自動化', '說明'];
    const tabs = h('div', { class: 'xl-tabs' },
      h('div', { class: 'xl-tab xl-file', title: '使用者設定', onclick: openSettings }, '檔案'),
      tabNames.map((t, i) => h('div', {
        class: 'xl-tab' + (i === 0 ? ' active' : ''),
        ondblclick: toggleRibbon,
      }, t)),
      h('div', { class: 'xl-spacer' }),
      h('div', { class: 'xl-pill', html: ICON.comment.replace('<svg', '<svg width="14" height="14" fill="none" stroke="#252423"') + '註解' }),
      h('div', { class: 'xl-pill green', html: ICON.share.replace('<svg', '<svg width="14" height="14" fill="none" stroke="#fff"') + '共用' }),
    );

    const ribbon = h('div', { class: 'xl-ribbon' },
      group('剪貼簿',
        btn('paste', '貼上', { big: true, caret: true }),
        col(btn('cut'), btn('copy'), btn('brush'))),
      group('字型',
        col(
          row(dd('Aptos Narrow', 118), dd('11', 40), btn('<b style="font-size:13px">A</b><sup style="font-size:8px">▲</sup>'), btn('<b style="font-size:11px">A</b><sup style="font-size:8px">▼</sup>')),
          row(btn('<span class="xl-b">B</span>'), btn('<span class="xl-i">I</span>'), btn('<span class="xl-u">U</span>', '', { caret: true }),
            btn('border', '', { caret: true }),
            btn('<span class="xl-colorbar">◢<i style="background:#ffff00"></i></span>', '', { caret: true, title: '填滿色彩' }),
            btn('<span class="xl-colorbar"><b>A</b><i style="background:#c00000"></i></span>', '', { caret: true, title: '字型色彩' })))),
      group('對齊方式',
        col(
          row(btn('alignT'), btn('alignM'), btn('alignB'), btn('<span style="font-size:11px">ab↗</span>', '', { caret: true }), btn('wrap', '自動換列')),
          row(btn('alignL'), btn('alignC'), btn('alignR'), btn('<span>⇤</span>'), btn('<span>⇥</span>'), btn('merge', '跨欄置中', { caret: true })))),
      group('數值',
        col(
          row(dd('通用格式', 120)),
          row(btn('<span style="font-size:13px">$</span>', '', { caret: true }), btn('<span style="font-size:13px">%</span>'), btn('<span style="font-size:13px;font-weight:700">,</span>'),
            btn('<span style="font-size:10px">←.0<br>.00</span>'), btn('<span style="font-size:10px">.00<br>→.0</span>')))),
      group('樣式',
        btn('cond', '條件式格式設定', { big: true, caret: true }),
        btn('table', '格式化為表格', { big: true, caret: true }),
        btn('styles', '儲存格樣式', { big: true, caret: true })),
      group('儲存格',
        btn('insert', '插入', { big: true, caret: true }),
        btn('del', '刪除', { big: true, caret: true }),
        btn('format', '格式', { big: true, caret: true })),
      group('編輯',
        col(
          row(btn('<span style="font-size:15px">Σ</span>', '自動加總', { caret: true }), btn('sort', '排序與篩選', { caret: true })),
          row(btn('fill', '填滿', { caret: true }), btn('find', '尋找與選取', { caret: true })),
          row(btn('clear', '清除', { caret: true })))),
    );

    const top = h('div', { id: 'xl-top' },
      h('div', { class: 'xl-titlebar' },
        h('span', { html: ICON.appicon }),
        h('div', { class: 'xl-autosave' }, '自動儲存', h('div', { class: 'xl-toggle on' })),
        h('div', { class: 'xl-qat' },
          h('button', { html: ICON.save, title: '儲存' }),
          h('button', { html: ICON.undo, title: '復原' }),
          h('button', { html: ICON.redo, title: '取消復原' }),
          h('button', { html: '<span style="font-size:10px">▾</span>' })),
        docTitle,
        h('div', { class: 'xl-search', html: ICON.search + '<span>搜尋</span>' }),
        h('div', { class: 'xl-avatar' }, USER_INITIALS),
        h('div', { class: 'xl-winctl' },
          h('button', { title: '最小化' }, '—'),
          h('button', { title: '還原' }, '❐'),
          h('button', { class: 'xl-close', title: '關閉 Excel 外觀 (Alt+Shift+X)', onclick: toggleDisguise }, '✕'))),
      tabs,
      ribbon,
      h('div', { class: 'xl-formula' },
        nameBox,
        h('div', { class: 'xl-fx-btns' }, h('span', {}, '⋮'), h('span', {}, '✕'), h('span', {}, '✓'), h('span', { class: 'xl-fx' }, 'fx')),
        formula),
    );

    const bottom = h('div', { id: 'xl-bottom' },
      sheetMenu,
      h('div', { class: 'xl-sheets' },
        h('div', { class: 'xl-sheetnav', oncontextmenu: (e) => { e.preventDefault(); toggleSheetMenu(); } },
          h('span', { onclick: () => (sheetList.scrollLeft -= 150) }, '◀'),
          h('span', { onclick: () => (sheetList.scrollLeft += 150) }, '▶'),
          h('span', { class: 'xl-allsheets', title: '所有工作表', onclick: toggleSheetMenu }, '⋯')),
        dmBtn,
        sheetList,
        h('div', { class: 'xl-addsheet', title: '新增工作表' }, '⊕'),
        h('div', { class: 'xl-hscroll' }, h('i'))),
      h('div', { class: 'xl-status' },
        h('span', {}, '就緒'),
        h('span', {}, '🛈 協助工具: 一切正常'),
        h('div', { class: 'xl-spacer' }),
        statusSel,
        statusCount,
        h('div', { class: 'xl-views', html: '<b class="on">▦</b><b>▤</b><b>▥</b>' }),
        h('div', { class: 'xl-zoom' }, h('span', {}, '−'), h('i'), h('span', {}, '+'), h('span', {}, '100%'))),
    );

    const colhdr = h('div', { id: 'xl-colhdr' });
    const boss = h('div', { id: 'xl-boss' });

    const peek = h('div', { id: 'xl-peek' });

    document.body.append(top, colhdr, bottom, boss, peek);
    els = { nameBox, formula, docTitle, sheetList, sheetMenu, dmBtn, statusCount, statusSel, colhdr, boss, peek };
  }

  // ------------------------------------------------------------------
  // 分頁標題 + favicon
  // ------------------------------------------------------------------
  let realTitle = document.title;
  const fakeTitle = () => `${FILE_NAME} - Excel`;

  function applyTitle() {
    if (!want.has('xl-on')) {
      if (document.title !== realTitle) document.title = realTitle;
      return;
    }
    if (document.title !== fakeTitle()) {
      realTitle = document.title;
      document.title = fakeTitle();
    }
  }
  function applyFavicon() {
    const on = want.has('xl-on');
    document.querySelectorAll('link[rel~="icon"]').forEach((l) => {
      if (on && l.href !== FAVICON) {
        if (!l.dataset.xlOrig) l.dataset.xlOrig = l.href;
        l.href = FAVICON;
      } else if (!on && l.dataset.xlOrig) {
        l.href = l.dataset.xlOrig;
      }
    });
    if (on && !document.querySelector('link[rel~="icon"]')) {
      document.head.append(h('link', { rel: 'icon', href: FAVICON }));
    }
  }

  // ------------------------------------------------------------------
  // 頻道 → 工作表索引標籤
  // ------------------------------------------------------------------
  // 頻道列表裡的項目：一般頻道是 <a href>，討論串有時不是連結，
  // 只有 data-list-item-id="channels___<id>"，所以兩種都收。
  const THREAD_RE = /thread/i;
  function channelLinks() {
    const scope = document.getElementById('channels') || document.querySelector('[class^="sidebar_"]');
    if (!scope) return [];
    const firstLink = scope.querySelector('a[href^="/channels/"]');
    const guild = (/^\/channels\/([^/]+)/.exec(location.pathname) || [])[1] ||
      (/^\/channels\/([^/]+)/.exec(firstLink ? firstLink.getAttribute('href') : '') || [])[1] || '';
    const seen = new Set();
    const out = [];
    for (const el of scope.querySelectorAll('a[href^="/channels/"], [data-list-item-id^="channels___"]')) {
      const a = el.matches('a[href]') ? el : el.querySelector('a[href^="/channels/"]') || el;
      let href = a.getAttribute('href');
      if (!href) {
        const id = (el.dataset.listItemId || '').split('___')[1];
        if (!/^\d+$/.test(id) || !guild) continue;
        href = `/channels/${guild}/${id}`;
      }
      if (seen.has(href)) continue;
      seen.add(href);
      const nameEl = a.querySelector('[class^="name_"], [class*="channelName"]');
      const name = (nameEl ? nameEl.textContent : a.textContent).trim();
      if (!name) continue;
      // 語音／舞台頻道點了會直接加入語音，不放進工作表
      if (VOICE_RE.test(a.getAttribute('aria-label') || '')) continue;
      const item = a.closest('li') || a.parentElement;
      const unread = !!(item && item.querySelector('[class*="unread_"], [class*="modeUnread"]')) ||
        !!a.closest('[class*="modeUnread"]');
      const selected = !!a.closest('[class*="modeSelected"]') || a.getAttribute('aria-current') === 'page';
      // 討論串：自己或外層的 class 帶 thread，或 aria-label 寫著討論串
      let thread = /討論串|讨论串|thread|スレッド|스레드/i.test(a.getAttribute('aria-label') || '');
      // 只往上找到自己那一個 <li>，免得母頻道因為外層容器帶 thread 字樣被誤判
      const stop = a.closest('li');
      for (let x = a; !thread && x && x !== scope; x = x.parentElement) {
        if (THREAD_RE.test(x.getAttribute('class') || '')) thread = true;
        if (x === stop) break;
      }
      out.push({ a, href, name, unread, selected, thread });
    }
    return out;
  }

  const VOICE_RE = /voice|stage|語音|语音|舞台|ボイス|ステージ|음성|스테이지/i;

  // ------------------------------------------------------------------
  // 私訊 ⇄ 伺服器
  // ------------------------------------------------------------------
  const DM_PREFIX = '/channels/@me';
  const GUILD_RE = /^\/channels\/(\d+)\/\d+/;
  let inDM = false;
  let lastGuildPath = store.get('lastGuild', '');

  function navigate(path) {
    history.pushState(null, '', path);
    window.dispatchEvent(new PopStateEvent('popstate', { state: null }));
  }
  function toggleDM() {
    if (inDM) {
      // 點伺服器圖示，Discord 會回到該伺服器上次看的頻道；找不到圖示才直接改網址
      const m = GUILD_RE.exec(lastGuildPath);
      const icon = m && document.querySelector(`[data-list-item-id="guildsnav___${m[1]}"]`);
      if (icon) icon.click();
      else if (lastGuildPath) navigate(lastGuildPath);
    } else {
      // 「首頁」按鈕會回到上次開的私訊
      const home = document.querySelector('[data-list-item-id="guildsnav___home"]');
      if (home) home.click();
      else navigate(DM_PREFIX);
    }
  }
  // 在伺服器時有沒有未讀私訊：
  //  1. 伺服器列最上面（首頁按鈕和第一條分隔線之間）會冒出未讀私訊的頭像
  //  2. 首頁按鈕上的紅色數字徽章
  //  3. 備援：伺服器列裡指向 /channels/@me/ 的連結
  function unreadDMCount() {
    const home = document.querySelector('[data-list-item-id="guildsnav___home"]');
    const nav = (home && home.closest('nav')) || document.querySelector('nav[class^="guilds_"]');
    if (!nav) return 0;
    const ids = new Set();
    nav.querySelectorAll('a[href^="/channels/@me/"]').forEach((a) => ids.add(a.getAttribute('href')));
    const sep = nav.querySelector('[class*="guildSeparator"]');
    if (home && sep) {
      for (const el of nav.querySelectorAll('[data-list-item-id^="guildsnav___"]')) {
        if (el === home || home.contains(el)) continue;
        const afterHome = home.compareDocumentPosition(el) & Node.DOCUMENT_POSITION_FOLLOWING;
        const beforeSep = el.compareDocumentPosition(sep) & Node.DOCUMENT_POSITION_FOLLOWING;
        if (afterHome && beforeSep) ids.add(el.dataset.listItemId);
      }
    }
    let badge = 0;
    if (home) {
      const b = (home.closest('[class*="listItem"]') || home).querySelector('[class*="numberBadge"]');
      if (b) badge = parseInt(b.textContent, 10) || 1;
    }
    return Math.max(ids.size, badge);
  }

  function updateDMState(list, path) {
    const sel = list.find((c) => c.selected);
    inDM = path.startsWith(DM_PREFIX) || !!(sel && sel.href.startsWith(DM_PREFIX));
    const m = GUILD_RE.exec(path) || (sel && GUILD_RE.exec(sel.href));
    if (!inDM && m && m[0] !== lastGuildPath) {
      lastGuildPath = m[0];
      store.set('lastGuild', lastGuildPath);
    }
    const unread = inDM ? 0 : unreadDMCount();
    els.dmBtn.classList.toggle('active', inDM);
    els.dmBtn.classList.toggle('unread', unread > 0);
    els.dmBtn.title = inDM ? '回到伺服器' : unread ? `切換到私訊（${unread} 則未讀）` : '切換到私訊';
  }

  let lastSheetsKey = '';
  function renderSheets() {
    const list = channelLinks();
    const path = location.pathname;
    updateDMState(list, path);
    const key = path + '|' + list.map((c) => c.href + c.name + c.unread + c.selected + c.thread).join(',');
    if (key === lastSheetsKey) return;
    lastSheetsKey = key;

    const { sheetList } = els;
    sheetList.textContent = '';
    if (!list.length) {
      sheetList.append(h('div', { class: 'xl-sheet active' }, '工作表1'));
      return;
    }
    for (const c of list) {
      // 「好友」連結就是 /channels/@me，不能讓每個私訊網址都算它被選取
      const active = c.selected || path === c.href || (c.href !== DM_PREFIX && path.startsWith(c.href + '/'));
      const tab = h('div', {
        class: 'xl-sheet' + (active ? ' active' : '') + (c.unread && !active ? ' unread' : ''),
        title: c.name,
        onclick: () => {
          // 重新抓一次連結，React 可能已經換掉 DOM 節點
          const fresh = channelLinks().find((x) => x.href === c.href);
          (fresh ? fresh.a : c.a).click();
        },
      }, c.thread ? '↳ ' + c.name : c.name);
      if (c.thread) tab.classList.add('xl-thread');
      sheetList.append(tab);
      if (active) requestAnimationFrame(() => tab.scrollIntoView({ block: 'nearest', inline: 'nearest' }));
    }
  }

  // ------------------------------------------------------------------
  // 「所有工作表」清單（跟 Excel 在箭頭上按右鍵的「啟用」視窗一樣）
  // 頻道太多、索引標籤擠不下時，從這裡搜尋／跳轉
  // ------------------------------------------------------------------
  function toggleSheetMenu() {
    const { sheetMenu } = els;
    if (sheetMenu.classList.contains('open')) { closeSheetMenu(); return; }
    const list = channelLinks();
    const path = location.pathname;
    const input = h('input', { type: 'text', placeholder: '搜尋工作表…', spellcheck: 'false' });
    const ul = h('div', { class: 'xl-sheetmenu-list' });
    const go = (c) => {
      closeSheetMenu();
      const fresh = channelLinks().find((x) => x.href === c.href);
      (fresh ? fresh.a : c.a).click();
    };
    const draw = () => {
      const q = input.value.trim().toLowerCase();
      ul.textContent = '';
      const shown = list.filter((c) => !q || c.name.toLowerCase().includes(q));
      for (const c of shown) {
        const active = c.selected || path === c.href || path.startsWith(c.href + '/');
        ul.append(h('div', {
          class: 'xl-sheetmenu-item' + (active ? ' active' : '') + (c.unread && !active ? ' unread' : '') + (c.thread ? ' xl-thread' : ''),
          title: c.name,
          onclick: () => go(c),
        }, c.thread ? '↳ ' + c.name : c.name));
      }
      if (!shown.length) ul.append(h('div', { class: 'xl-sheetmenu-empty' }, '找不到工作表'));
    };
    input.addEventListener('input', draw);
    input.addEventListener('keydown', (e) => {
      e.stopPropagation();
      if (e.key === 'Escape') closeSheetMenu();
      if (e.key === 'Enter') {
        const q = input.value.trim().toLowerCase();
        const hit = list.find((c) => !q || c.name.toLowerCase().includes(q));
        if (hit) go(hit);
      }
    });
    draw();
    sheetMenu.textContent = '';
    sheetMenu.append(h('div', { class: 'xl-sheetmenu-title' }, `啟用工作表（${list.length}）`), input, ul);
    sheetMenu.classList.add('open');
    input.focus();
    const cur = ul.querySelector('.active');
    if (cur) cur.scrollIntoView({ block: 'center' });
  }
  function closeSheetMenu() {
    els.sheetMenu.classList.remove('open');
    els.sheetMenu.textContent = '';
  }

  // ------------------------------------------------------------------
  // 欄標題（A B C…）貼齊聊天區
  // ------------------------------------------------------------------
  let colKey = '';
  function layoutColumnHeader() {
    const { colhdr } = els;
    const chat = document.querySelector('main[class^="chatContent_"]');
    const on = want.has('xl-on');
    if (!chat || !on) { colhdr.classList.remove('xl-show'); return; }
    const r = chat.getBoundingClientRect();
    if (r.width < 50) { colhdr.classList.remove('xl-show'); return; }
    colhdr.classList.add('xl-show');
    Object.assign(colhdr.style, { left: r.left + 'px', top: r.top + 'px', width: r.width + 'px' });

    const g = cssPx('--xl-g'), a = cssPx('--xl-a'), b = cssPx('--xl-b'), c = cssPx('--xl-c');
    const n = Math.max(1, Math.ceil((r.width - g - a - b) / c));
    const sel = document.querySelector('li.xl-sel[id^="chat-messages-"]') ? msgCol() : '';
    const key = [g, a, b, c, n, sel].join(',');
    if (key === colKey) return;
    colKey = key;

    colhdr.textContent = '';
    colhdr.append(h('div', { class: 'xl-corner', style: `width:${g}px` }));
    const widths = [a, b, ...Array(n).fill(c)];
    widths.forEach((w, i) => {
      const name = colName(i);
      colhdr.append(h('div', { style: `width:${w}px`, class: name === sel ? 'xl-hl' : '' }, name));
    });
  }

  // ------------------------------------------------------------------
  // 點訊息 = 選取儲存格
  // ------------------------------------------------------------------
  function rowNumberOf(li) {
    const ol = li.closest('ol');
    if (!ol) return 1;
    let i = 0;
    for (const x of ol.querySelectorAll(':scope > li[id^="chat-messages-"]')) {
      i++;
      if (x === li) return i;
    }
    return i;
  }

  function messageText(li) {
    const content = li.querySelector('[id^="message-content-"]');
    const text = content ? content.innerText.trim() : '';
    const urls = [...li.querySelectorAll('.xl-urls a, .xl-urls span')].map((a) => a.textContent);
    return [text, ...urls].filter(Boolean).join(' ').replace(/\s+/g, ' ');
  }

  function authorOf(li) {
    // 群組內的後續訊息沒有名字，往上找最近一個有名字的
    for (let x = li; x; x = x.previousElementSibling) {
      const u = x.querySelector && x.querySelector('[id^="message-username-"], h3 [class^="username_"]');
      if (u) return u.textContent.trim();
    }
    return '';
  }

  function selectRow(li) {
    document.querySelectorAll('li.xl-sel[id^="chat-messages-"]').forEach((x) => x !== li && x.classList.remove('xl-sel'));
    if (!li) {
      els.nameBox.firstChild.textContent = 'A1';
      els.formula.textContent = '';
      els.statusSel.textContent = '';
      return;
    }
    li.classList.add('xl-sel');
    const n = rowNumberOf(li);
    els.nameBox.firstChild.textContent = msgCol() + n;
    els.formula.textContent = messageText(li);
    const who = authorOf(li);
    els.statusSel.textContent = who ? `A${n}: ${who}` : '';
    colKey = '';
    layoutColumnHeader();
  }

  function onClick(e) {
    if (!want.has('xl-on')) return;
    if (els.sheetMenu && els.sheetMenu.classList.contains('open') && !e.target.closest('.xl-sheetmenu, .xl-allsheets')) closeSheetMenu();
    if (e.target.closest('#xl-top, #xl-bottom, #xl-colhdr')) return;
    const li = e.target.closest('li[id^="chat-messages-"]');
    if (li) selectRow(li);
  }

  // ------------------------------------------------------------------
  // 圖片／影片／貼圖／附件 → 網址
  // 原本的元素用 CSS 藏起來，這裡在 accessories 最後面補一個 .xl-urls
  // ------------------------------------------------------------------
  const MEDIA_SKIP = '[class^="reactions_"], .xl-urls, [class*="embedAuthor"], [class*="embedFooter"], [class*="embedProvider"]';
  const CDN_RE = /^https:\/\/(cdn|media)\.discordapp\.(com|net)\//;

  function cleanUrl(u) {
    // Discord CDN 的 ?ex=&is=&hm= 是簽章，點下去要保留，但顯示時拿掉
    return CDN_RE.test(u) ? u.split('?')[0] : u;
  }

  function mediaUrl(el) {
    const box = el.closest('[class*="mosaicItem"], [class*="imageWrapper"], [class*="visualMediaItem"], [class*="embedMedia"], [class*="embedImage"], [class*="embedVideo"], [class*="embedThumbnail"]');
    const link = el.closest('a[href^="http"]') || (box && box.querySelector('a[href^="http"]'));
    if (link) return link.href;
    if (el.tagName === 'VIDEO') {
      const src = el.currentSrc || el.getAttribute('src') || (el.querySelector('source[src]') || {}).src;
      if (src) return src;
    }
    const src = el.getAttribute('src') || '';
    return /^https?:/.test(src) ? src : '';
  }

  const IMG_RE = /\.(png|jpe?g|gif|webp|avif|bmp)$/i;
  const VID_RE = /\.(mp4|webm|mov|m4v)$/i;

  // Discord 代理網址上的 width / height 是縮圖尺寸，拿掉就是原尺寸
  function fullSize(u) {
    try {
      const url = new URL(u);
      if (/discordapp\.(net|com)$/.test(url.hostname)) ['width', 'height', 'quality'].forEach((k) => url.searchParams.delete(k));
      return url.href;
    } catch { return u; }
  }

  // 預覽要用的網址，依序嘗試，載不到就換下一個。
  // 原本的圖片被藏起來，Discord 不會載入它，<img> 上常常只是模糊的佔位圖，
  // 所以先用原檔網址，data:/blob: 放最後。
  function previewSources(el, href) {
    const out = [];
    const push = (u) => { if (u && !out.includes(u)) out.push(u); };
    const clean = href ? cleanUrl(href) : '';
    if (clean && (IMG_RE.test(clean) || VID_RE.test(clean))) push(href);
    const src = el.tagName === 'VIDEO'
      ? el.currentSrc || el.getAttribute('src') || (el.querySelector('source[src]') || {}).src || ''
      : el.currentSrc || el.getAttribute('src') || '';
    if (/^https?:/.test(src)) push(fullSize(src));
    if (el.tagName === 'VIDEO' && el.poster) push(fullSize(el.poster));
    if (/^(data|blob):/.test(src)) push(src);
    return out;
  }
  function previewKind(el, href) {
    if (href && VID_RE.test(cleanUrl(href))) return 'video';
    return el.tagName === 'VIDEO' && !el.poster ? 'video' : 'img';
  }

  function collectMedia(acc) {
    const items = [];
    const seen = new Set();
    const add = (href, text, sticker, thumbs = [], kind = 'img') => {
      const k = href || text;
      if (!k || seen.has(k)) return;
      seen.add(k);
      // 一般檔案附件：網址本身是圖片檔就拿來預覽
      if (!thumbs.length && href && IMG_RE.test(cleanUrl(href))) thumbs = [href];
      items.push({ href, text: text || cleanUrl(href), sticker, thumbs, kind });
    };
    for (const el of acc.querySelectorAll('img, video')) {
      if (el.closest(MEDIA_SKIP) || el.classList.contains('emoji')) continue;
      const sticker = !!el.closest('[class*="sticker"]');
      const href = mediaUrl(el);
      add(href, '', sticker, previewSources(el, href), previewKind(el, href));
    }
    // 動態貼圖（canvas / svg），拿不到網址就顯示名字
    for (const el of acc.querySelectorAll('[class*="sticker"] canvas, [class*="sticker"] svg')) {
      if (el.closest(MEDIA_SKIP)) continue;
      const label = el.getAttribute('aria-label') || el.closest('[aria-label]')?.getAttribute('aria-label') || '';
      add('', '[貼圖] ' + (label || '動態貼圖'), true);
    }
    // 一般檔案附件（zip、pdf…）
    for (const a of acc.querySelectorAll('a[href*="/attachments/"]')) {
      if (a.closest(MEDIA_SKIP)) continue;
      add(a.href, '', false);
    }
    return items.filter((x) => x.href || x.text);
  }

  function convertMedia() {
    for (const acc of document.querySelectorAll('[id^="message-accessories-"]')) {
      const items = collectMedia(acc);
      const key = items.map((x) => x.href + '|' + x.text + '|' + x.thumbs.join(' ')).join('\n');
      let box = acc.querySelector(':scope > .xl-urls');
      if (!items.length) { if (box) box.remove(); continue; }
      if (box && box.dataset.key === key) continue;
      if (!box) { box = h('div', { class: 'xl-urls' }); acc.append(box); }
      box.dataset.key = key;
      box.textContent = '';
      for (const it of items) {
        const has = it.thumbs.length > 0;
        const attrs = has ? { 'data-xl-thumbs': JSON.stringify(it.thumbs), 'data-xl-kind': it.kind } : {};
        box.append(it.href
          ? h('a', { href: it.href, target: '_blank', rel: 'noreferrer noopener', ...(has ? attrs : { title: it.href }) }, it.text)
          : h('span', { class: 'xl-sticker', ...attrs }, it.text));
      }
    }
  }

  // 滑鼠指到圖片網址 → 旁邊浮出預覽
  let peekFor = null;
  let mouseX = 0, mouseY = 0;
  function showPeek(a) {
    const { peek } = els;
    if (peekFor !== a) {
      peekFor = a;
      let srcs = [];
      try { srcs = JSON.parse(a.dataset.xlThumbs || '[]'); } catch { /* 壞掉就不預覽 */ }
      const video = a.dataset.xlKind === 'video';
      let i = 0;
      const tryNext = () => {
        if (peekFor !== a) return;
        if (i >= srcs.length) { hidePeek(); return; }
        const src = srcs[i++];
        const media = video
          ? h('video', { src, autoplay: '', loop: '', playsinline: '' })
          : h('img', { src, alt: '' });
        if (video) media.muted = true;
        media.addEventListener('error', tryNext, { once: true });
        media.addEventListener(video ? 'loadeddata' : 'load', () => {
          if (peekFor !== a) return;
          peek.classList.remove('xl-loading');
          movePeek();
        }, { once: true });
        peek.textContent = '';
        peek.append(media);
      };
      peek.classList.add('xl-loading');
      tryNext();
    }
    peek.classList.add('xl-show');
    movePeek();
  }
  function movePeek() {
    const { peek } = els;
    const w = peek.offsetWidth, hgt = peek.offsetHeight;
    let left = mouseX + 16, top = mouseY + 16;
    if (left + w > innerWidth - 4) left = mouseX - w - 16;
    if (top + hgt > innerHeight - 4) top = innerHeight - hgt - 4;
    peek.style.left = Math.max(4, left) + 'px';
    peek.style.top = Math.max(4, top) + 'px';
  }
  function hidePeek() {
    peekFor = null;
    if (els.peek) { els.peek.classList.remove('xl-show', 'xl-loading'); els.peek.textContent = ''; }
  }
  function onPeekOver(e) {
    mouseX = e.clientX; mouseY = e.clientY;
    const a = want.has('xl-on') && e.target.closest && e.target.closest('.xl-urls [data-xl-thumbs]');
    if (a) showPeek(a);
    else if (peekFor) hidePeek();
  }
  function onPeekMove(e) {
    mouseX = e.clientX; mouseY = e.clientY;
    if (peekFor) movePeek();
  }

  // 使用者面板藏起來了，「檔案」改成開設定（面板最後一顆按鈕是齒輪）
  function openSettings() {
    const btns = document.querySelectorAll('section[class^="panels_"] button, section[class^="panels_"] [role="button"]');
    const gear = [...btns].find((b) => /settings|設定|设置/i.test(b.getAttribute('aria-label') || '')) || btns[btns.length - 1];
    if (gear) gear.click();
  }

  // ------------------------------------------------------------------
  // 狀態列計數
  // ------------------------------------------------------------------
  function updateStatus() {
    const n = document.querySelectorAll('li[id^="chat-messages-"]').length;
    els.statusCount.textContent = n ? `計數: ${n}` : '';
  }

  // ------------------------------------------------------------------
  // 老闆鍵：一張看起來很認真的報表
  // ------------------------------------------------------------------
  function buildBossSheet() {
    const months = ['10月', '11月', '12月'];
    const rows = [
      ['營業收入', 4825300, 5102750, 5689420],
      ['銷貨成本', -2896100, -3011800, -3297540],
      ['營業毛利', null, null, null, 'gross'],
      ['推銷費用', -412500, -438900, -502300],
      ['管理費用', -356200, -361450, -372800],
      ['研發費用', -298700, -305100, -318650],
      ['營業費用合計', null, null, null, 'opex'],
      ['營業利益', null, null, null, 'op'],
      ['營業外收入', 18450, 22310, 19870],
      ['營業外支出', -9200, -11350, -8640],
      ['稅前淨利', null, null, null, 'pbt'],
    ];
    const v = (r, i) => r[i];
    const get = (name, i) => rows.find((r) => r[0] === name)[i];
    for (let i = 1; i <= 3; i++) {
      rows[2][i] = get('營業收入', i) + get('銷貨成本', i);
      rows[6][i] = get('推銷費用', i) + get('管理費用', i) + get('研發費用', i);
      rows[7][i] = rows[2][i] + rows[6][i];
      rows[10][i] = rows[7][i] + get('營業外收入', i) + get('營業外支出', i);
    }
    const fmt = (n) => (n < 0 ? `(${Math.abs(n).toLocaleString('en-US')})` : n.toLocaleString('en-US'));
    const g = cssPx('--xl-g') || 46;
    const widths = [g, 150, 110, 110, 110, 120, 90, 84, 84, 84, 84, 84, 84, 84, 84, 84];
    const cols = widths.map((w) => `<col style="width:${w}px">`).join('');
    let body = `<tr><th></th>${widths.slice(1).map((_, i) => `<th>${colName(i)}</th>`).join('')}</tr>`;
    const emptyCells = (k) => Array(k).fill('<td></td>').join('');
    const span = (cells) => (cells.match(/<td/g) || []).length +
      [...cells.matchAll(/colspan="(\d+)"/g)].reduce((s, m) => s + Number(m[1]) - 1, 0);
    const line = (rn, cells) => `<tr><th>${rn}</th>${cells}${emptyCells(widths.length - 1 - span(cells))}</tr>`;
    let rn = 1;
    body += line(rn++, '<td class="title" colspan="3">2026 年第四季 營運預算</td>');
    body += line(rn++, '<td style="color:#605e5c">單位：新台幣元</td>');
    body += line(rn++, '');
    body += `<tr class="h"><th>${rn++}</th><td>項目</td>${months.map((m) => `<td class="n">${m}</td>`).join('')}<td class="n">Q4 合計</td><td class="n">佔營收%</td>${emptyCells(widths.length - 7)}</tr>`;
    rows.forEach((r) => {
      const sum = v(r, 1) + v(r, 2) + v(r, 3);
      const revenue = get('營業收入', 1) + get('營業收入', 2) + get('營業收入', 3);
      const pct = ((sum / revenue) * 100).toFixed(1) + '%';
      const total = !!r[4];
      const cells = `<td>${r[0]}</td>${[1, 2, 3].map((i) => `<td class="n${v(r, i) < 0 ? ' neg' : ''}">${fmt(v(r, i))}</td>`).join('')}` +
        `<td class="n${sum < 0 ? ' neg' : ''}">${fmt(sum)}</td><td class="n">${pct}</td>`;
      body += total
        ? `<tr class="t"><th>${rn++}</th>${cells}${emptyCells(widths.length - 7)}</tr>`
        : line(rn++, cells);
    });
    for (let i = 0; i < 40; i++) body += line(rn++, '');
    els.boss.innerHTML = `<table><colgroup>${cols}</colgroup>${body}</table>`;
    const firstNum = els.boss.querySelector('tr:nth-child(6) td:nth-child(3)');
    if (firstNum) firstNum.classList.add('sel');
  }

  function setBoss(on) {
    setCls('xl-boss', on);
    if (on) {
      buildBossSheet();
      els.nameBox.firstChild.textContent = 'B5';
      els.formula.textContent = '=SUM(營收!C4:C38)';
      document.title = fakeTitle();
    } else {
      selectRow(document.querySelector('li.xl-sel[id^="chat-messages-"]'));
      applyTitle();
    }
  }

  // ------------------------------------------------------------------
  // 開關
  // ------------------------------------------------------------------
  function toggleDisguise() {
    const on = !want.has('xl-on');
    setCls('xl-on', on);
    store.set('on', on);
    applyTitle();
    applyFavicon();
    tick();
  }
  function toggleRibbon() {
    const c = !want.has('xl-ribbon-collapsed');
    setCls('xl-ribbon-collapsed', c);
    store.set('ribbonCollapsed', c);
    requestAnimationFrame(layoutColumnHeader);
  }

  let lastEsc = 0;
  function onKey(e) {
    if (e.altKey && e.shiftKey && (e.key === 'X' || e.key === 'x' || e.code === 'KeyX')) {
      e.preventDefault();
      e.stopPropagation();
      toggleDisguise();
      return;
    }
    if (e.ctrlKey && e.key === 'F1') {
      e.preventDefault();
      toggleRibbon();
      return;
    }
    if (e.key === 'Escape' && !e.repeat) {
      const now = Date.now();
      if (now - lastEsc < 400) {
        setBoss(!want.has('xl-boss'));
        lastEsc = 0;
      } else {
        lastEsc = now;
      }
    }
  }

  // ------------------------------------------------------------------
  // 主迴圈：Discord 是 SPA，DOM 一直在變，用 MutationObserver + 低頻輪詢
  // ------------------------------------------------------------------
  function tick() {
    applyTitle();
    renderSheets();
    convertMedia();
    layoutColumnHeader();
    updateStatus();
    // 選取的那一列被 React 換掉了就清掉
    const sel = document.querySelector('li.xl-sel[id^="chat-messages-"]');
    if (!sel && els.formula.textContent && !want.has('xl-boss')) selectRow(null);
  }

  function start() {
    buildChrome();
    applyFavicon();
    tick();

    const titleEl = document.querySelector('title');
    if (titleEl) new MutationObserver(applyTitle).observe(titleEl, { childList: true, characterData: true, subtree: true });
    new MutationObserver(applyFavicon).observe(document.head, { childList: true });

    const appMount = document.getElementById('app-mount') || document.body;
    new MutationObserver(debounce(tick, 200)).observe(appMount, { childList: true, subtree: true });

    window.addEventListener('resize', layoutColumnHeader);
    setInterval(layoutColumnHeader, 500);   // 側欄展開收合、成員列表開關等
    document.addEventListener('click', onClick, true);
    document.addEventListener('mouseover', onPeekOver, true);
    document.addEventListener('mousemove', onPeekMove, { capture: true, passive: true });
    window.addEventListener('scroll', hidePeek, true);
    window.addEventListener('keydown', onKey, true);
  }

  if (document.body) start();
  else document.addEventListener('DOMContentLoaded', start, { once: true });
})();
