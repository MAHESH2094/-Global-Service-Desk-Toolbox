// ==UserScript==
// @name         L1 Toolbox v2 - ServiceNow (Slide-out 2)
// @namespace    mahesh.l1.toolbox.v2
// @version      2.2.0
// @description  Teams / Entra / Outlook / Copy Email / Copy Username / Copy Name for the "Affected user" on any ServiceNow form. Hidden by default - tap the edge tab (or press Alt+T) to open.
// @match        https://*.service-now.com/*
// @grant        GM_setClipboard
// @grant        GM_addStyle
// @grant        unsafeWindow
// @run-at       document-idle
// ==/UserScript==

(function () {
  'use strict';

  const W = unsafeWindow;
  console.log('[L1 Toolbox] script loaded in', location.href, W === W.top ? '(top frame)' : '(iframe)');

  // ---------- CONFIG ----------
  // Labels to look for on the form, in priority order (case-insensitive).
  const LABELS = ['affected user', 'caller', 'requested for', 'opened by'];
  // 'chat'   = msteams:/l/chat/0/0?users=EMAIL (direct chat; may be blocked by your company)
  // 'launch' = msteams:/ (just opens Teams; email already copied, press Ctrl+V)
  const TEAMS_MODE = 'chat';
  const ENTRA_URL = 'https://entra.microsoft.com/#view/Microsoft_AAD_UsersAndTenants/UserManagementMenuBlade/~/AllUsers';
  // Close the drawer automatically after you press an action button
  const AUTO_CLOSE_AFTER_ACTION = true;
  // Keyboard shortcut to open/close (Alt + this key)
  const HOTKEY = 't';

  const norm = (s) => (s || '').replace(/\s+/g, ' ').trim().toLowerCase();

  // ---------- Find the user field on the page ----------
  function collectLabels(deep) {
    const out = [];
    const walk = (root) => {
      root.querySelectorAll('label, [id^="label."]').forEach((l) => out.push(l));
      if (deep) root.querySelectorAll('*').forEach((n) => { if (n.shadowRoot) walk(n.shadowRoot); });
    };
    walk(document);
    return out;
  }

  function fieldIdFromLabel(l) {
    let id = l.getAttribute('for') || '';
    id = id.replace(/^sys_display\./, '');
    if (!id && l.id) id = l.id.replace(/^label\./, '');
    if (!id) {
      const wrap = l.closest('[id^="element."]');
      if (wrap) id = wrap.id.replace(/^element\./, '');
    }
    return id;
  }

  function readRef(l) {
    const fid = fieldIdFromLabel(l);
    if (!fid) return null;
    const root = l.getRootNode();
    const q = (id) => root.querySelector('[id="' + id + '"]') || document.querySelector('[id="' + id + '"]');
    const hidden = q(fid);
    const disp = q('sys_display.' + fid);
    const sysId = hidden && /^[0-9a-f]{32}$/i.test(hidden.value || '') ? hidden.value : null;
    const name = (disp && disp.value) || (hidden && !sysId && hidden.value) || '';
    if (!sysId && !name) return null;
    return { sysId, name: name.trim(), field: fid };
  }

  function findRef() {
    for (const deep of [false, true]) {
      const labels = collectLabels(deep);
      for (const wanted of LABELS) {
        for (const l of labels) {
          const t = norm(l.textContent);
          if (t === wanted || t.startsWith(wanted + ' ') || t.startsWith(wanted + '*')) {
            const ref = readRef(l);
            if (ref) return ref;
          }
        }
      }
    }
    return null;
  }

  // ---------- ServiceNow API ----------
  function token() {
    try { return W.g_ck || (W.top && W.top.g_ck) || ''; } catch (e) { return W.g_ck || ''; }
  }
  async function snGet(path) {
    const r = await fetch(path, {
      headers: { Accept: 'application/json', 'X-UserToken': token() },
      credentials: 'same-origin',
    });
    if (!r.ok) throw new Error('API error ' + r.status);
    return (await r.json()).result;
  }

  const cache = {};
  async function getUser() {
    const ref = findRef();
    if (!ref) throw new Error('Affected user not found on this page');
    const key = ref.sysId || ref.name;
    if (cache[key]) return cache[key];
    const fields = 'name,first_name,last_name,email,user_name';
    let u;
    if (ref.sysId) {
      u = await snGet('/api/now/table/sys_user/' + ref.sysId + '?sysparm_fields=' + fields);
    } else {
      const q = encodeURIComponent('name=' + ref.name);
      const rows = await snGet('/api/now/table/sys_user?sysparm_query=' + q + '&sysparm_fields=' + fields + '&sysparm_limit=1');
      u = rows && rows[0];
    }
    if (!u) throw new Error('User not found in sys_user');
    cache[key] = u;
    return u;
  }

  // Email-based actions need an email; Copy Name / Copy Username do not.
  function needEmail(u) {
    if (!u.email) throw new Error('User has no email');
    return u.email;
  }

  // ---------- UI helpers ----------
  function toast(msg, ms) {
    const t = document.createElement('div');
    t.className = 'l1v2-toast';
    t.textContent = msg;
    document.body.appendChild(t);
    setTimeout(() => t.remove(), ms || 2200);
  }
  function openUrl(url) {
    const a = document.createElement('a');
    a.href = url; a.target = '_blank'; a.rel = 'noopener';
    document.body.appendChild(a); a.click(); a.remove();
  }

  const actions = {
    teams(u) {
      const email = needEmail(u);
      GM_setClipboard(email, 'text');
      if (TEAMS_MODE === 'chat') {
        openUrl('msteams:/l/chat/0/0?users=' + encodeURIComponent(email));
        toast('Opening Teams chat (email copied as backup)');
      } else {
        openUrl('msteams:/');
        toast('Teams opened - press Ctrl+V');
      }
    },
    entra(u) {
      const email = needEmail(u);
      GM_setClipboard(email, 'text');
      openUrl(ENTRA_URL);
      toast('Email copied - paste in Entra search');
    },
    outlook(u) {
      const email = needEmail(u);
      GM_setClipboard(email, 'text');
      openUrl('https://outlook.office.com/mail/deeplink/compose?to=' + encodeURIComponent(email));
      toast('Opening Outlook (email copied too)');
    },
    email(u) { const email = needEmail(u); GM_setClipboard(email, 'text'); toast('Email copied: ' + email); },
    username(u) { GM_setClipboard(u.user_name || '', 'text'); toast('Username copied: ' + u.user_name); },
    name(u) {
      // "First Last"; falls back to the display name if first/last are empty
      const full = [u.first_name, u.last_name].map((s) => (s || '').trim()).filter(Boolean).join(' ') || u.name || '';
      if (!full) throw new Error('User has no name');
      GM_setClipboard(full, 'text');
      toast('Name copied: ' + full);
    },
  };

  GM_addStyle(
    /* Edge tab (always visible, tiny) */
    '#l1v2-tab{position:fixed;top:110px;right:0;z-index:2147483000;width:30px;height:56px;' +
    'background:#1f2430;color:#fff;border:0;border-radius:10px 0 0 10px;cursor:pointer;' +
    'box-shadow:-2px 2px 10px rgba(0,0,0,.35);font:16px Segoe UI,Arial,sans-serif;opacity:.55;' +
    'display:flex;align-items:center;justify-content:center;padding:0;' +
    'transition:opacity .2s ease,transform .25s ease;-webkit-tap-highlight-color:transparent}' +
    '#l1v2-tab:hover,#l1v2-tab.open{opacity:1}' +
    '#l1v2-tab.open{transform:translateX(-198px)}' +
    /* Slide-out drawer */
    '#l1v2{position:fixed;top:110px;right:0;z-index:2147482999;background:#1f2430;color:#fff;' +
    'font:13px Segoe UI,Arial,sans-serif;border-radius:10px 0 0 10px;box-shadow:-6px 6px 24px rgba(0,0,0,.35);' +
    'padding:8px;width:190px;max-width:80vw;transform:translateX(110%);visibility:hidden;' +
    'transition:transform .25s ease,visibility 0s linear .25s}' +
    '#l1v2.open{transform:translateX(0);visibility:visible;transition:transform .25s ease,visibility 0s}' +
    '#l1v2 .t{font-weight:700;font-size:11px;letter-spacing:.5px;color:#9fb0d6;margin:0 0 2px 2px}' +
    '#l1v2 .w{font-size:12px;color:#cfd8f3;margin:0 0 6px 2px;word-break:break-word}' +
    '#l1v2 button{display:block;width:100%;text-align:left;margin:3px 0;padding:8px 8px;border:0;border-radius:6px;' +
    'background:#39425f;color:#fff;cursor:pointer;font:inherit;-webkit-tap-highlight-color:transparent}' +
    '#l1v2 button:hover{background:#4d5a85}' +
    '.l1v2-toast{position:fixed;bottom:30px;right:30px;background:#222;color:#fff;padding:9px 14px;border-radius:8px;' +
    'z-index:2147483647;font:13px Segoe UI,Arial,sans-serif;box-shadow:0 4px 14px rgba(0,0,0,.4)}'
  );

  function buildPanel() {
    if (document.getElementById('l1v2')) return;

    // Drawer
    const box = document.createElement('div');
    box.id = 'l1v2';
    box.innerHTML =
      '<div class="t">L1 TOOLBOX</div>' +
      '<div class="w" id="l1v2-who">Affected user: …</div>' +
      '<button data-a="teams">\uD83D\uDCAC Teams</button>' +
      '<button data-a="entra">\uD83D\uDC64 Entra</button>' +
      '<button data-a="outlook">\uD83D\uDCE7 Outlook</button>' +
      '<button data-a="email">\uD83D\uDCCB Copy Email</button>' +
      '<button data-a="username">\uD83D\uDCCB Copy Username</button>' +
      '<button data-a="name">\uD83D\uDCCB Copy Name</button>';
    document.body.appendChild(box);

    // Edge tab (the only thing visible while hidden)
    const tab = document.createElement('button');
    tab.id = 'l1v2-tab';
    tab.type = 'button';
    tab.title = 'L1 Toolbox (Alt+' + HOTKEY.toUpperCase() + ')';
    tab.textContent = '\u2039'; // ‹
    document.body.appendChild(tab);

    const setOpen = (open) => {
      box.classList.toggle('open', open);
      tab.classList.toggle('open', open);
      tab.textContent = open ? '\u203A' : '\u2039'; // › / ‹
      if (open) refresh();
    };
    const isOpen = () => box.classList.contains('open');

    tab.addEventListener('click', (e) => { e.stopPropagation(); setOpen(!isOpen()); });

    // Tap anywhere outside to close
    document.addEventListener('click', (e) => {
      if (isOpen() && !box.contains(e.target) && e.target !== tab) setOpen(false);
    }, true);

    // Esc closes, Alt+T toggles
    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape' && isOpen()) setOpen(false);
      if (e.altKey && !e.ctrlKey && !e.metaKey && e.key.toLowerCase() === HOTKEY) {
        e.preventDefault();
        setOpen(!isOpen());
      }
    });

    const who = box.querySelector('#l1v2-who');
    function refresh() {
      const r = findRef();
      who.textContent = r ? 'Affected user: ' + (r.name || r.sysId) : 'Affected user: not found';
    }
    refresh();
    setInterval(() => { if (isOpen()) refresh(); }, 3000);

    box.addEventListener('click', async (e) => {
      const b = e.target.closest('button');
      const key = b && b.dataset.a;
      if (!key) return;
      try {
        actions[key](await getUser());
        if (AUTO_CLOSE_AFTER_ACTION) setOpen(false);
      } catch (err) {
        toast('\u26A0 ' + err.message, 3500);
        console.warn('[L1 Toolbox]', err);
      }
    });
  }

  // ---------- Start: wait for the form, then show the tab ----------
  let tries = 0;
  const poll = setInterval(() => {
    tries++;
    if (findRef()) {
      clearInterval(poll);
      console.log('[L1 Toolbox] form detected, building panel');
      buildPanel();
      return;
    }
    if (tries >= 40) {
      clearInterval(poll);
      // Only the top window reports, and only if there is no ticket iframe that may hold the form
      if (W === W.top && !document.querySelector('iframe#gsft_main')) {
        toast('L1 Toolbox loaded, but no ticket form found on this page', 5000);
      }
    }
  }, 500);
})();