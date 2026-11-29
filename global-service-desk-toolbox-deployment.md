# Global Service Desk Toolbox: deployment

## What this is

`global-service-desk-toolbox.js` is the browser-native replacement for the existing Tampermonkey script. It uses the signed-in ServiceNow session to read the selected user from `sys_user`; it introduces no employee API keys, authentication service, Azure Function, or external script host.

Creating a Global UI Script record does **not necessarily load it on every ServiceNow page by itself**. The administrator must also connect it to the instance's supported page-loading mechanism for the UI experiences and forms used by the Global Service Desk team.

## Administrator deployment

1. Test in a non-production ServiceNow instance using representative forms and accounts first.
2. In **System UI > UI Scripts** (module names can vary by release and access), create a new active UI Script named **Global Service Desk Toolbox**. Set it to **Global** and select the UI type(s) used by the team.
3. Paste the complete contents of `global-service-desk-toolbox.js` into the UI Script's Script field. Save it.
4. Configure the instance's approved shared loader to include that UI Script on the intended ServiceNow pages. Apply the loader to the form document as well as the top-level page when the form is hosted in an iframe. Follow the instance's release-specific UI Script loading guidance; do not assume the Global flag alone auto-runs the script.
5. Restrict page inclusion to authorized employee groups through the existing ServiceNow role/group or page-access controls. The Table API remains subject to each employee's normal `sys_user` ACLs.
6. Validate behavior in every supported interface, then promote the UI Script and loader configuration through the organization's normal change process. Future updates are made in the central UI Script and redeployed through that process.

## Compatibility and operational notes

- The script searches standard labels (`Affected user`, `Caller`, `Requested for`, `Opened by`) and the associated reference controls. It searches the current document, accessible same-origin frames (including the usual `gsft_main` form frame), and open shadow roots.
- Closed shadow roots and cross-origin frames cannot be inspected by browser JavaScript. An interface with a different/custom reference-field structure may need a separately tested field adapter before rollout.
- When a form is in a same-origin frame, the panel is placed in that form's document. Ensure the UI Script loader runs in a context that can reach that document and test that the panel is visible in the team's actual layout.
- User lookup calls `/api/now/table/sys_user` with the signed-in session and available `g_ck` token. Employees need the relevant read access; the script does not elevate permissions.
- Clipboard writes use the browser Clipboard API and fall back to `document.execCommand('copy')` for older or restricted contexts. Browser policy, focus, or enterprise clipboard settings can still deny clipboard access.
- The injected stylesheet inherits the loading script's nonce when available. Confirm the instance Content Security Policy permits this stylesheet; if not, use the instance's approved nonce or stylesheet mechanism and retest.
- The Teams action retains the `msteams:` deep link, which requires an installed/registered Teams handler and may be restricted by enterprise policy.
- No external hosting is required. If organizational policy later requires static hosting, have the ServiceNow/security administrators approve the Azure Storage origin and CSP/CORS/loading design before using it.

## Verification checklist

- Open and close the drawer using its edge tab, outside click, Escape, and Alt+T.
- Confirm each of the six buttons uses the intended user from an authorized test ticket.
- Confirm Teams, Entra, and Outlook launch as expected and copy the email; verify Copy Email, Copy Username, and Copy Name clipboard contents.
- Test missing user, missing email, restricted Table API access, clipboard denial, and a form inside `gsft_main`.
- Check the browser console for script/API errors and verify unsupported interfaces fail visibly rather than returning incorrect user data.
