# Original and centrally deployed toolbox comparison

| Area | Original Tampermonkey script | New browser-native implementation |
|---|---|---|
| Distribution | Installed individually through Tampermonkey | Centrally stored as a ServiceNow Global UI Script and loaded by the instance's supported page mechanism |
| Privileged APIs | `GM_setClipboard`, `GM_addStyle`, and `unsafeWindow` | Browser clipboard API with `execCommand` fallback, an injected `<style>` element, and standard `window`/DOM APIs |
| User lookup | Reads the reference field and calls the ServiceNow `sys_user` Table API with the signed-in session | Preserves that lookup and uses the form document's same-origin `window.fetch`, session credentials, and available `g_ck` token |
| Interface discovery | Current document and its open shadow roots | Current page plus accessible same-origin frames and open shadow roots; closed shadow roots/cross-origin frames remain inaccessible |
| Actions and appearance | Six actions, hidden edge tab, drawer, Alt+T, Escape, outside-click close, and auto-close | Preserved six actions and interaction/design behavior |
| Deployment caveat | Users install and update the userscript | Administrator owns central updates, but must explicitly attach the UI Script to the supported page loader and verify each target interface |

The original file remains the unchanged backup. The new implementation has a different filename and does not include Tampermonkey metadata or require an individual browser extension.
