/* Global Service Desk Toolbox
 * Browser-native implementation for centrally loaded ServiceNow pages.
 */
(function () {
  'use strict';

  const INSTANCE_FLAG = '__globalServiceDeskToolboxLoaded';
  if (window[INSTANCE_FLAG]) return;
  window[INSTANCE_FLAG] = true;

  const LABELS = ['affected user', 'caller', 'requested for', 'opened by'];
  const TEAMS_MODE = 'chat';
  const ENTRA_URL = 'https://entra.microsoft.com/#view/Microsoft_AAD_UsersAndTenants/UserManagementMenuBlade/~/AllUsers';
  const AUTO_CLOSE_AFTER_ACTION = true;
  const HOTKEY = 't';
  const PANEL_ID = 'l1v2';
  const TAB_ID = 'l1v2-tab';
  const cache = new Map();
  const CACHE_TTL_MS = 5 * 60 * 1000;
  const CACHE_MAX_ENTRIES = 50;

  const norm = (value) => (value || '').replace(/\s+/g, ' ').trim().toLowerCase();

  function collectDocuments() {
    let firstWindow = window;
    while (firstWindow.parent && firstWindow.parent !== firstWindow) {
      try {
        void firstWindow.parent.document;
        firstWindow = firstWindow.parent;
      } catch (error) {
        break;
      }
    }

    const docs = [];
    const seen = new Set();
    function visit(win) {
      let doc;
      try {
        doc = win.document;
      } catch (error) {
        return;
      }
      if (!doc || seen.has(doc)) return;
      seen.add(doc);
      docs.push(doc);
      doc.querySelectorAll('iframe').forEach((frame) => {
        try {
          if (frame.contentWindow) visit(frame.contentWindow);
        } catch (error) {
          // Cross-origin frames cannot be inspected.
        }
      });
    }
    visit(firstWindow);
    return docs;
  }

  function collectLabels(doc, deep) {
    const labels = [];
    const roots = new Set();
    function walk(root) {
      if (roots.has(root)) return;
      roots.add(root);
      root.querySelectorAll('label, [id^="label."]').forEach((label) => labels.push(label));
      if (deep) {
        root.querySelectorAll('*').forEach((node) => {
          if (node.shadowRoot) walk(node.shadowRoot);
        });
      }
    }
    walk(doc);
    return labels;
  }

  function fieldIdFromLabel(label) {
    let id = (label.getAttribute('for') || '').replace(/^sys_display\./, '');
    if (!id && label.id) id = label.id.replace(/^label\./, '');
    if (!id) {
      const wrapper = label.closest('[id^="element."]');
      if (wrapper) id = wrapper.id.replace(/^element\./, '');
    }
    return id;
  }

  function queryId(root, id) {
    if (root.getElementById) {
      const element = root.getElementById(id);
      if (element) return element;
    }
    const escaped = id.replace(/\\/g, '\\\\').replace(/"/g, '\\"');
    return root.querySelector('[id="' + escaped + '"]');
  }

  function readRef(label) {
    const field = fieldIdFromLabel(label);
    if (!field) return null;
    const doc = label.ownerDocument;
    const root = label.getRootNode();
    const query = (id) => queryId(root, id) || queryId(doc, id);
    const hidden = query(field);
    const display = query('sys_display.' + field);
    const sysId = hidden && /^[0-9a-f]{32}$/i.test(hidden.value || '') ? hidden.value : null;
    const name = (display && display.value) || (hidden && !sysId && hidden.value) || '';
    if (!sysId && !name) return null;
    return { sysId, name: name.trim(), field, window: doc.defaultView || window };
  }

  function labelName(wanted) {
    if (wanted === 'affected user') return 'Affected user';
    if (wanted === 'caller') return 'Caller';
    if (wanted === 'requested for') return 'Requested for';
    return 'Opened by';
  }

  function findRef() {
    const docs = collectDocuments();
    for (const deep of [false, true]) {
      const labelsByDocument = docs.map((doc) => collectLabels(doc, deep));
      for (const wanted of LABELS) {
        for (const labels of labelsByDocument) {
          for (const label of labels) {
            const text = norm(label.textContent);
            if (text === wanted || text.startsWith(wanted + ' ') || text.startsWith(wanted + '*')) {
              const ref = readRef(label);
              if (ref) {
                ref.label = labelName(wanted);
                return ref;
              }
            }
          }
        }
      }
    }
    return null;
  }

  function token(win) {
    let current = win;
    while (current) {
      try {
        if (current.g_ck) return current.g_ck;
        if (current.parent === current) break;
        current = current.parent;
      } catch (error) {
        break;
      }
    }
    return '';
  }

  async function snGet(win, path) {
    let response;
    try {
      response = await win.fetch(path, {
        headers: { Accept: 'application/json', 'X-UserToken': token(win) },
        credentials: 'same-origin',
      });
    } catch (error) {
      throw new Error('Unable to reach the ServiceNow API');
    }
    if (!response.ok) throw new Error('ServiceNow API error ' + response.status);

    let payload;
    try {
      payload = await response.json();
    } catch (error) {
      throw new Error('ServiceNow API returned invalid JSON');
    }
    if (!payload || typeof payload !== 'object' || Array.isArray(payload)) {
      throw new Error('ServiceNow API returned an invalid response');
    }
    if (!Object.prototype.hasOwnProperty.call(payload, 'result')) {
      throw new Error('ServiceNow API response did not include a result');
    }
    return payload.result;
  }

  function validateString(value, field, maxLength) {
    if (value === undefined || value === null || value === '') return '';
    if (typeof value !== 'string') {
      throw new Error('Invalid ' + field + ' returned by ServiceNow');
    }
    if (/[\x00-\x1f\x7f]/.test(value)) {
      throw new Error('Invalid ' + field + ' returned by ServiceNow');
    }
    if (value.length > maxLength) {
      throw new Error('Invalid ' + field + ' returned by ServiceNow');
    }
    return value;
  }

  function purgeCache(now) {
    for (const [key, entry] of cache) {
      if (!entry || now - entry.ts >= CACHE_TTL_MS) cache.delete(key);
    }
  }

  function getCachedUser(ref) {
    if (!ref || !ref.sysId) return null;
    purgeCache(Date.now());
    const entry = cache.get(ref.sysId);
    return entry ? entry.user : null;
  }

  function setCachedUser(key, user) {
    const now = Date.now();
    purgeCache(now);
    cache.delete(key);
    cache.set(key, { user, ts: now });
    if (cache.size > CACHE_MAX_ENTRIES) {
      const oldestKey = cache.keys().next().value;
      if (oldestKey !== undefined) cache.delete(oldestKey);
    }
  }

  function normalizeUser(value) {
    if (!value || typeof value !== 'object' || Array.isArray(value)) {
      throw new Error('Invalid user record returned by ServiceNow');
    }

    const sysId = validateString(value.sys_id, 'sys_id', 32);
    if (!sysId || !/^[0-9a-f]{32}$/i.test(sysId)) {
      throw new Error('Invalid sys_id returned by ServiceNow');
    }

    const user = {
      sys_id: sysId,
      name: validateString(value.name, 'name', 250),
      first_name: validateString(value.first_name, 'first_name', 100),
      last_name: validateString(value.last_name, 'last_name', 100),
      email: validateString(value.email, 'email', 254),
      user_name: validateString(value.user_name, 'user_name', 250),
    };
    if (user.email && (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(user.email))) {
      throw new Error('Invalid email returned by ServiceNow');
    }
    return user;
  }

  async function getUser() {
    const ref = findRef();
    if (!ref) throw new Error('No valid user reference (sys_id) on this form');
    if (!ref.sysId) throw new Error('No valid user reference (sys_id) on this form');
    const key = ref.sysId;
    purgeCache(Date.now());
    const cached = cache.get(key);
    if (cached) return cached.user;

    const fields = 'sys_id,name,first_name,last_name,email,user_name';
    const result = await snGet(ref.window, '/api/now/table/sys_user/' + ref.sysId + '?sysparm_fields=' + fields);
    const user = normalizeUser(result);
    if (user.sys_id.toLowerCase() !== ref.sysId.toLowerCase()) {
      throw new Error('ServiceNow returned a user record for a different sys_id');
    }
    if (!user) throw new Error('User not found in sys_user');
    setCachedUser(key, user);
    return user;
  }

  function needEmail(user) {
    if (!user.email) throw new Error('User has no email');
    return user.email;
  }

  async function copyText(text, doc) {
    const clipboard = doc.defaultView && doc.defaultView.navigator.clipboard;
    if (clipboard && doc.defaultView.isSecureContext) {
      try {
        await clipboard.writeText(text);
        return;
      } catch (error) {
        throw new Error('Clipboard access was denied by the browser');
      }
    }
    throw new Error('Clipboard access was denied by the browser');
  }

  function toast(doc, message, duration) {
    doc.querySelectorAll('.l1v2-toast').forEach((element) => element.remove());
    const element = doc.createElement('div');
    element.className = 'l1v2-toast';
    element.textContent = message;
    doc.body.appendChild(element);
    setTimeout(() => element.remove(), duration || 2200);
  }

  function openUrl(doc, url) {
    const link = doc.createElement('a');
    link.href = url;
    link.target = '_blank';
    link.rel = 'noopener noreferrer';
    doc.body.appendChild(link);
    link.click();
    link.remove();
  }

  function addStyles(doc) {
    if (doc.getElementById('l1v2-style')) return;
    const style = doc.createElement('style');
    style.id = 'l1v2-style';
    const nonceElement = doc.querySelector('style[nonce], script[nonce]');
    const nonce = nonceElement ? nonceElement.nonce : '';
    if (nonce) {
      style.nonce = nonce;
    } else if (document.currentScript && document.currentScript.nonce) {
      style.nonce = document.currentScript.nonce;
    }
    style.textContent =
      '#l1v2-tab{position:fixed;top:110px;right:0;z-index:2147483000;width:30px;height:56px;' +
      'background:#1f2430;color:#fff;border:0;border-radius:10px 0 0 10px;cursor:pointer;' +
      'box-shadow:-2px 2px 10px rgba(0,0,0,.35);font:16px Segoe UI,Arial,sans-serif;opacity:.55;' +
      'display:flex;align-items:center;justify-content:center;padding:0;' +
      'transition:opacity .2s ease,transform .25s ease;-webkit-tap-highlight-color:transparent}' +
      '#l1v2-tab:hover,#l1v2-tab.open{opacity:1}' +
      '#l1v2-tab.open{transform:translateX(-198px)}' +
      '#l1v2{position:fixed;top:110px;right:0;z-index:2147482999;background:#1f2430;color:#fff;' +
      'font:13px Segoe UI,Arial,sans-serif;border-radius:10px 0 0 10px;box-shadow:-6px 6px 24px rgba(0,0,0,.35);' +
      'padding:8px;width:190px;max-width:80vw;transform:translateX(110%);visibility:hidden;' +
      'transition:transform .25s ease,visibility 0s linear .25s}' +
      '#l1v2.open{transform:translateX(0);visibility:visible;transition:transform .25s ease,visibility 0s}' +
      '#l1v2 .t{font-weight:700;font-size:11px;letter-spacing:.5px;color:#9fb0d6;margin:0 0 2px 2px}' +
      '#l1v2 .w{font-size:12px;color:#cfd8f3;margin:0 0 6px 2px;word-break:break-word}' +
      '#l1v2 button{display:block;width:100%;text-align:left;margin:3px 0;padding:8px;border:0;border-radius:6px;' +
      'background:#39425f;color:#fff;cursor:pointer;font:inherit;-webkit-tap-highlight-color:transparent}' +
      '#l1v2 button:hover{background:#4d5a85}' +
      '.l1v2-toast{position:fixed;bottom:30px;right:30px;background:#222;color:#fff;padding:9px 14px;border-radius:8px;' +
      'z-index:2147483647;font:13px Segoe UI,Arial,sans-serif;box-shadow:0 4px 14px rgba(0,0,0,.4)}';
    (doc.head || doc.documentElement).appendChild(style);
  }

  function buildPanel(doc) {
    if (doc.getElementById(PANEL_ID)) return;
    addStyles(doc);

    const box = doc.createElement('div');
    box.id = PANEL_ID;
    const title = doc.createElement('div');
    title.className = 't';
    title.textContent = 'L1 TOOLBOX';
    const who = doc.createElement('div');
    who.className = 'w';
    who.id = 'l1v2-who';
    who.textContent = 'Affected user: …';
    box.append(title, who);

    const buttons = [
      ['teams', '\uD83D\uDCAC Teams'],
      ['entra', '\uD83D\uDC64 Entra'],
      ['outlook', '\uD83D\uDCE7 Outlook'],
      ['email', '\uD83D\uDCCB Copy Email'],
      ['username', '\uD83D\uDCCB Copy Username'],
      ['name', '\uD83D\uDCCB Copy Name'],
    ];
    for (const [action, text] of buttons) {
      const button = doc.createElement('button');
      button.type = 'button';
      button.dataset.a = action;
      button.textContent = text;
      box.appendChild(button);
    }
    doc.body.appendChild(box);

    const tab = doc.createElement('button');
    tab.id = TAB_ID;
    tab.type = 'button';
    tab.title = 'L1 Toolbox (Alt+' + HOTKEY.toUpperCase() + ')';
    tab.textContent = '\u2039';
    doc.body.appendChild(tab);

    let refreshInterval = null;
    function clearRefreshInterval() {
      if (refreshInterval !== null) {
        clearInterval(refreshInterval);
        refreshInterval = null;
      }
    }
    function setOpen(open) {
      box.classList.toggle('open', open);
      tab.classList.toggle('open', open);
      tab.textContent = open ? '\u203A' : '\u2039';
      if (open) {
        refresh();
        clearRefreshInterval();
        refreshInterval = setInterval(() => {
          if (!box.isConnected) {
            clearRefreshInterval();
            return;
          }
          if (isOpen()) refresh();
        }, 3000);
      } else {
        clearRefreshInterval();
      }
    }
    const isOpen = () => box.classList.contains('open');

    tab.addEventListener('click', (event) => {
      event.stopPropagation();
      setOpen(!isOpen());
    });
    doc.addEventListener('click', (event) => {
      if (isOpen() && !box.contains(event.target) && event.target !== tab) setOpen(false);
    }, true);
    doc.addEventListener('keydown', (event) => {
      if (event.key === 'Escape' && isOpen()) setOpen(false);
      if (event.altKey && !event.ctrlKey && !event.metaKey && event.code === 'KeyT') {
        event.preventDefault();
        setOpen(!isOpen());
      }
    });

    function refresh() {
      const ref = findRef();
      if (ref) {
        const label = ref.label || 'Affected user';
        who.textContent = label + ': ' + (ref.name || ref.sysId);
        if (!getCachedUser(ref)) {
          getUser().catch(() => {});
        }
      } else {
        who.textContent = 'Affected user: not found';
      }
    }
    refresh();

    const actions = {
      async teams(user) {
        needEmail(user);
        if (TEAMS_MODE === 'chat') {
          openUrl(doc, 'msteams:/l/chat/0/0?users=' + encodeURIComponent(user.email));
          toast(doc, 'Opening Teams chat');
        } else {
          openUrl(doc, 'msteams:/');
          toast(doc, 'Teams opened');
        }
      },
      async entra(user) {
        const email = needEmail(user);
        await copyText(email, doc);
        openUrl(doc, ENTRA_URL);
        toast(doc, 'Email copied - paste in Entra search');
      },
      async outlook(user) {
        needEmail(user);
        openUrl(doc, 'https://outlook.office.com/mail/deeplink/compose?to=' + encodeURIComponent(user.email));
        toast(doc, 'Opening Outlook');
      },
      async email(user) {
        const email = needEmail(user);
        await copyText(email, doc);
        toast(doc, 'Email copied');
      },
      async username(user) {
        if (!user.user_name) throw new Error('User has no username');
        await copyText(user.user_name, doc);
        toast(doc, 'Username copied');
      },
      async name(user) {
        const fullName = [user.first_name, user.last_name]
          .map((part) => (part || '').trim())
          .filter(Boolean)
          .join(' ') || user.name || '';
        if (!fullName) throw new Error('User has no name');
        await copyText(fullName, doc);
        toast(doc, 'Name copied');
      },
    };

    box.addEventListener('click', async (event) => {
      const button = event.target.closest && event.target.closest('button');
      const action = button && button.dataset.a;
      if (!action || !actions[action]) return;
      try {
        if (action === 'teams' || action === 'entra' || action === 'outlook') {
          const ref = findRef();
          const user = getCachedUser(ref);
          if (user) {
            if (action === 'teams') {
              needEmail(user);
              if (TEAMS_MODE === 'chat') {
                openUrl(doc, 'msteams:/l/chat/0/0?users=' + encodeURIComponent(user.email));
                toast(doc, 'Opening Teams chat');
              } else {
                openUrl(doc, 'msteams:/');
                toast(doc, 'Teams opened');
              }
            } else if (action === 'outlook') {
              needEmail(user);
              openUrl(doc, 'https://outlook.office.com/mail/deeplink/compose?to=' + encodeURIComponent(user.email));
              toast(doc, 'Opening Outlook');
            } else {
              const email = needEmail(user);
              openUrl(doc, ENTRA_URL);
              const copyPromise = copyText(email, doc);
              toast(doc, 'Email copied - paste in Entra search');
              await copyPromise;
            }
          } else {
            toast(doc, 'Loading user...', 3500);
            await actions[action](await getUser());
          }
        } else {
          await actions[action](await getUser());
        }
        if (AUTO_CLOSE_AFTER_ACTION) setOpen(false);
      } catch (error) {
        toast(doc, '\u26A0 ' + error.message, 3500);
        console.warn('[Global Service Desk Toolbox]', error.message);
      }
    });
  }

  let tries = 0;
  const poll = setInterval(() => {
    tries += 1;
    const ref = findRef();
    if (ref) {
      clearInterval(poll);
      console.log('[Global Service Desk Toolbox] ServiceNow user field detected');
      buildPanel(ref.window.document);
      return;
    }
    if (tries >= 40) {
      clearInterval(poll);
      try {
        if (window === window.top && !document.querySelector('iframe#gsft_main')) {
          toast(document, 'Toolbox loaded, but no ticket form found on this page', 5000);
        }
      } catch (error) {
        // A cross-origin parent is not relevant to the local page.
      }
    }
  }, 500);
})();
