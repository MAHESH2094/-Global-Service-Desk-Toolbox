# Global Service Desk Toolbox

A six-action toolbox designed to appear on supported ServiceNow forms. The project includes the original Tampermonkey userscript and a separate browser-native JavaScript implementation intended for centrally managed deployment through ServiceNow.

> [!IMPORTANT]
> The JavaScript implementation is **not deployed to ServiceNow by this repository**. An administrator must create/configure the UI Script and connect it to the instance's page-loading mechanism. Availability, authorization, and compatibility must be verified in the target instance.

## Contents

- [Purpose and status](#purpose-and-status)
- [Features](#features)
- [Architecture](#architecture)
- [Implementation details](#implementation-details)
- [Administrator deployment](#administrator-deployment)
- [Employee usage](#employee-usage)
- [Security and privacy](#security-and-privacy)
- [Project structure](#project-structure)
- [Troubleshooting](#troubleshooting)
- [Maintenance and verification](#maintenance-and-verification)

## Purpose and status

The toolbox helps Global Service Desk employees work with the user associated with a ServiceNow form. Its buttons open Teams, Entra, or Outlook with the user's email, or copy the user's email, username, or name.

The original implementation, [extenstion.js](./extenstion.js), is a Tampermonkey userscript and remains as a reference/backup. [global-service-desk-toolbox.js](./global-service-desk-toolbox.js) is a new, standalone browser-native implementation. It removes the Tampermonkey API dependency, but it does not configure or install itself in ServiceNow.

The intended goal is a single administrator-managed deployment rather than individual employee Tampermonkey installations. That centralized deployment is an architecture goal, not a feature configured by the source files alone.

## Features

The panel is hidden by default. The script looks for a ServiceNow reference field whose label is one of `Affected user`, `Caller`, `Requested for`, or `Opened by`, in that priority order. Once it finds a usable field, it displays the identified name and makes six buttons available.

| Button | Behavior | Information used |
|---|---|---|
| **Teams** | Copies the email address, then opens a Teams direct-chat URI (`msteams:/l/chat/0/0?users=...`). | `email` from the matched `sys_user` record. The email is included in the URI. |
| **Entra** | Copies the email address, opens the Entra users page, and shows a prompt to paste the email into search. It does not fill the Entra search field automatically. | `email` from `sys_user`; the email is placed on the clipboard, not in the Entra page URL. |
| **Outlook** | Copies the email address, then opens an Outlook compose deeplink addressed to that user. | `email` from `sys_user`. The email is included in the Outlook URL's `to` parameter. |
| **Copy Email** | Copies the email address and shows it in a confirmation message. | `email` from `sys_user`. |
| **Copy Username** | Copies `user_name` and shows a confirmation message. If the API response has no username, the script requests a copy of an empty string. | `user_name` from `sys_user`. |
| **Copy Name** | Copies `first_name` and `last_name` joined with a space; if those are empty, it falls back to `name`. | `first_name`, `last_name`, and `name` from `sys_user`. |

Teams, Entra, Outlook, and Copy Email require an email address. Copy Name reports an error if no usable name is available. Errors are shown in a temporary message and logged to the browser console.

### Drawer controls

- Click the narrow edge tab to open or close the drawer.
- Press **Alt+T** to toggle it.
- Press **Escape** or click outside the drawer to close it.
- The drawer closes after an action completes.
- While open, its displayed user label refreshes every three seconds.

The panel is added after a matching reference field is found. The script checks periodically for up to about 20 seconds. There are no screenshots in the project.

## Architecture

```mermaid
flowchart TD
    E[Global Service Desk employee] -->|existing company login| SN[ServiceNow]
    SN --> L[Instance-configured page loader]
    L --> UI[Global UI Script record]
    UI --> JS[Shared browser-native JavaScript]
    JS --> P[Six-button toolbox]
    JS -->|same-origin session request| API[ServiceNow sys_user Table API]
    P -->|email deeplinks| EXT[Teams or Outlook]
    P -->|manual search after copy| ENTRA[Entra users page]
```

### Implemented versus intended

| Part | Status |
|---|---|
| User-field discovery, `sys_user` lookup, panel, six actions | Implemented in `global-service-desk-toolbox.js`. |
| Global UI Script record and page loader | Intended deployment. No ServiceNow record or loader configuration is included here. |
| Existing ServiceNow login | The code uses the current page's same-origin session; it does not implement a separate login flow. |
| Central updates | Possible after an administrator deploys the implementation through the instance's supported mechanism. No release/promotion process is configured in this project. |
| External hosting | Not implemented or required by the JavaScript. The intended approach is to store the script contents in a ServiceNow UI Script record. An external host would require a separately approved and tested design. |

Creating a Global UI Script record alone may not cause it to execute on every page. The instance must load it on the target forms using a supported mechanism for its ServiceNow version and user interface.

## Implementation details

| Concern | New implementation |
|---|---|
| Script environment | Standard browser JavaScript in an IIFE; uses `window`, `document`, and `doc.defaultView`. No userscript metadata is included. |
| Tampermonkey clipboard | Replaced with `navigator.clipboard.writeText()` in a secure context, with a temporary textarea and `document.execCommand('copy')` fallback. Browser policy can still deny either method. |
| Tampermonkey styling | Replaced with a dynamically inserted `<style>` element. The element inherits `document.currentScript.nonce` when available. Page Content Security Policy (CSP) may still block the stylesheet. |
| `unsafeWindow` | Not used. The script uses standard page/frame `window` and DOM APIs and reads `g_ck` from an accessible same-origin window when available. |
| User lookup | Uses `window.fetch()` with `credentials: 'same-origin'` to call `/api/now/table/sys_user`. It requests `name`, `first_name`, `last_name`, `email`, and `user_name`; lookup uses the reference field's sys_id when available, otherwise a name query. |
| Form discovery | Searches the current page and accessible same-origin frames, including open shadow roots. It cannot inspect cross-origin frames or closed shadow roots. |
| External actions | Uses anchor navigation for the Teams URI, Entra users page, and Outlook compose deeplink. These destinations and their policies are outside this repository. |

The lookup depends on the signed-in user's existing access to the Table API and its `sys_user` records. The implementation does not elevate privileges or define ServiceNow ACLs.

## Administrator deployment

These are deployment steps for the intended architecture, not a claim that the project has been installed in a particular ServiceNow instance. Exact screens, fields, and loading mechanisms vary by release, interface, and administrator permissions.

1. **Review the source.** Use the contents of [global-service-desk-toolbox.js](./global-service-desk-toolbox.js), not the Tampermonkey metadata or APIs in [extenstion.js](./extenstion.js).
2. **Prepare a non-production instance.** Confirm which ServiceNow form interfaces and browser versions the team uses, and identify the instance-supported way to create and load UI Scripts.
3. **Create a Global UI Script.** Use the UI Script administration interface and instructions for your instance. Create a record that is global and active where those options apply. Do not assume the names or availability of fields are identical across versions.
4. **Add the implementation.** Paste the complete contents of `global-service-desk-toolbox.js` into the UI Script record and save it.
5. **Configure page loading.** Connect the record to the instance's supported shared loader for the intended ServiceNow pages. Ensure the script can access the form document; same-origin frames can be searched by the implementation, but cross-origin frames cannot. Do not assume that marking a record Global automatically loads it on all pages.
6. **Apply the organization's access controls.** If the deployment should be limited to a group, configure that restriction in the supported page-loading/access-control mechanism. This project contains no group or role check in JavaScript.
7. **Test before promotion.** Follow [Maintenance and verification](#maintenance-and-verification), including the exact forms and user roles used by the team. Confirm CSP, Table API access, clipboard behavior, and application deeplinks.
8. **Promote centrally.** Use the organization's approved ServiceNow change and release process. Future updates are made to the centrally deployed record and loader configuration, then tested and promoted in the same way.

The JavaScript does not fetch another copy of itself. If administrators choose approved external static hosting instead of storing the contents in ServiceNow, hosting, CSP, and loading changes are outside the current implementation and need separate validation.

For additional deployment and compatibility notes, see [global-service-desk-toolbox-deployment.md](./global-service-desk-toolbox-deployment.md).

## Employee usage

1. Sign in to the organization's ServiceNow instance using the usual company account.
2. Open a supported form containing an `Affected user`, `Caller`, `Requested for`, or `Opened by` reference field.
3. Once the centrally configured script finds the field, select the small tab at the right edge of the page, or press **Alt+T**.
4. Confirm the displayed user is the intended person, then select one of the six actions.
5. For Entra, paste the copied email into the users search. For Teams and Outlook, the implementation copies the email and attempts to open the corresponding deeplink.
6. Close the drawer with the edge tab, **Alt+T**, **Escape**, or an outside click. It also closes after an action completes.

Whether Teams opens successfully depends on the browser/operating system's registered `msteams:` handler and company policy. Clipboard access is subject to browser and enterprise restrictions.

## Security and privacy

- **Authentication:** No separate employee login or API key is implemented. Requests use the existing ServiceNow page session and an available `g_ck` token.
- **Information read:** The script reads the matched reference field, then requests `name`, `first_name`, `last_name`, `email`, and `user_name` from `sys_user`.
- **ServiceNow access:** The API request is made to the same-origin ServiceNow instance. The employee's existing permissions and ServiceNow ACLs determine whether the request succeeds.
- **External destinations:** The source contains no external data API or telemetry call. The Teams deeplink includes the email in its `users` query parameter; the Outlook compose URL includes the email in its `to` parameter. The Entra page is opened without the email in its URL, and the employee is asked to paste the copied value there.
- **Clipboard:** User data is written to the browser clipboard when an action requires it. Secure-context rules, clipboard permissions, focus, or enterprise policies may prevent copying.
- **Page access:** The JavaScript has no built-in employee-group authorization check. Restricting which pages load it must be handled through the organization's approved ServiceNow configuration, if supported.
- **CSP and browser behavior:** The page's Content Security Policy may affect injected styles or script loading. Browser behavior and the target ServiceNow interface must be tested.

This documentation is not a security certification. ServiceNow and security administrators should review the code, API access, loading scope, data handling, CSP, and linked applications before broad deployment.

## Project structure

```text
SIDE bar/
├── .vscode/
│   └── settings.json
├── extenstion.js
├── global-service-desk-toolbox.js
├── global-service-desk-toolbox-comparison.md
├── global-service-desk-toolbox-deployment.md
└── README.md
```

| File | Purpose |
|---|---|
| `extenstion.js` | Original Tampermonkey implementation; retained as the reference/backup. The filename is spelled as it exists in the project. |
| `global-service-desk-toolbox.js` | New browser-native implementation intended to be copied into a centrally loaded ServiceNow UI Script. |
| `global-service-desk-toolbox-deployment.md` | Deployment outline, interface limitations, and administrator verification checklist. |
| `global-service-desk-toolbox-comparison.md` | Summary of changes between the original userscript and new implementation. |
| `.vscode/settings.json` | Workspace editor setting (`git.ignoreLimitWarning`). It is not part of toolbox runtime behavior. |
| `README.md` | Project overview, implemented behavior, deployment caveats, and usage/maintenance guidance. |

There is no package manifest, build configuration, or checked-in automated test suite in the current project.

## Troubleshooting

| Symptom | Checks and next steps |
|---|---|
| Toolbox does not appear | Confirm the instance loader actually runs the script on the page. The panel appears only after a supported reference field is found; the script polls for about 20 seconds. Check whether the form is inside a same-origin frame or uses a custom field structure. |
| Script loads but no user is detected | Check the field label and reference control. Supported labels are `Affected user`, `Caller`, `Requested for`, and `Opened by`. The script recognizes associated `for`, `label.<field>`, and `element.<field>` identifiers, but custom interfaces may differ. Cross-origin frames and closed shadow roots cannot be inspected. |
| A button shows an API or user error | Check the browser console, the same-origin `/api/now/table/sys_user` request, response status, available `g_ck`, and the employee's `sys_user` read access. An absent email prevents the email-dependent actions. |
| Clipboard reports an error or copies nothing | Confirm the page is in a secure context and that browser/enterprise clipboard policy permits access. The implementation tries `execCommand('copy')` as a fallback, but browsers may block that as well. |
| Teams or Outlook does not open | Confirm the browser allows the link action. Teams requires a working `msteams:` handler; Outlook uses an Office web compose deeplink. Company policy or browser popup/link handling may prevent either from opening. |
| Drawer does not open, close, or style correctly | Test the edge tab, **Alt+T**, **Escape**, and outside click. Check for ID/style conflicts and CSP violations in the console. The injected stylesheet may be blocked by the instance CSP. |
| Script is not loaded after deployment | Verify the UI Script record, its active/global settings where applicable, the instance-specific loader configuration, target UI type/page, and any access restrictions. A Global record is not a guarantee of automatic page loading. |
| Works in one ServiceNow interface but not another | Compare frame and shadow-root structure, labels, field IDs, script load context, and CSP. Test each supported interface independently; the code does not claim compatibility with every ServiceNow experience. |

## Maintenance and verification

### Updating the toolbox

- Change the relevant action or styling in `global-service-desk-toolbox.js`.
- Keep button behavior aligned with the actual `sys_user` fields and supported form structures.
- Test the changed source in a non-production instance before updating the central UI Script.
- Promote the record and any loader changes through the organization's approved change process.
- Re-test after ServiceNow upgrades or changes to form layouts, browser policy, CSP, or linked application deeplinks.

The local JavaScript file is the source artifact; this project does not automate synchronization to a ServiceNow record.

### Verification status and limits

The implementation passed a JavaScript syntax check and was exercised with a mocked ServiceNow DOM for reference extraction, the six action paths, drawer toggling, application URLs, clipboard writes, and clipboard fallback. Those checks do **not** substitute for validation in the organization's authenticated ServiceNow instance.

No live-instance test, production deployment, browser matrix, ServiceNow-version certification, or access-control review is included in this repository. Complete those checks with the instance administrators before rollout.

For behavior-level differences from the original, see [global-service-desk-toolbox-comparison.md](./global-service-desk-toolbox-comparison.md).
