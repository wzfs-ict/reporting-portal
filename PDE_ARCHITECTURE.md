# Purpose-Driven Education (PDE) — System Architecture & AI Context

## 1. Overview & SharePoint Architecture
The WZFS Reporting Portal (`index.html`, `app.js`, `pde.js`, `config.js`) is a client-side Vanilla JS single-page application using MSAL (`msal-browser-3.27.0.min.js`) and Microsoft SharePoint REST APIs as its database.

Two separate SharePoint sites are used:
1. **Main Reporting Site (`/sites/WZFSReporting`)**: Stores student rosters (`WZFSRoster`), subjects, teachers, HoDs (`departmentHeads`), admins (`admins`), marks, awards, and certificates.
2. **PDE Site (`/sites/WZFSPDE`)**: Isolated site for Purpose-Driven Education (`window.APP_CONFIG.pde.sitePath`). Contains 3 lists:
   - `PDE Students`: Roster of eligible G6–G12 and ZSA students (`Title` = Student ID, `Email`, `FullName`, `CalledName`, `Grade`, `PermsFor`).
   - `PDE Settings`: Stores semester configuration and core subjects per grade (`G1`–`G12`, `ZSA`).
   - `PDE Goals`: Stores student target scores, one-sentence goals, action plans, and teacher feedback.

---

## 2. Authentication & Role Routing Flow

### Staff / HoD / Admin Login
1. User signs in via MSAL (`S.me` = lowercase user email).
2. `loadAll()` in `app.js` fetches `/sites/WZFSReporting`.
3. Roles are resolved dynamically:
   - **Admin**: `isAdmin()` / `realAdmin()` checks `P().admins.map(lc).includes(S.me)`. Admins see the `"View as"` impersonation dropdown in the top header and the `Setup` tab.
   - **HoD (Department Head)**: `deptCfg()` checks `(P().departmentHeads || {})[S.me]`. HoDs receive a dedicated `<Department> department` tab in `tabsFor()` and see the `"Preview as Student"` toggle button in the header (`isHodOnly()`).
   - **Subject Teacher / Advisor**: Checked via `P().staff` or `advisorGrades().length > 0`.

### Student Login (`tryStudentMode`)
1. Students do **not** have access to `/sites/WZFSReporting`. When a student signs in, `loadAll()` fails with HTTP `401`/`403`/`404` (`app.js`).
2. `app.js` catches this failure and calls `tryStudentMode()` (`pde.js`).
3. `tryStudentMode()` calls `loadPde()` on `/sites/WZFSPDE` and checks if `lc(s.f.Email) === S.me` in `S.pde.students`.
4. **If matched**: Sets `S.studentMode = true`, `S.tab = "mygoals"`, and renders the student dashboard (**My goals**).
5. **If unmatched or missing SharePoint item permissions**: Renders `"Can't open the reporting data"`.

---

## 3. Provisioning & SharePoint Permissions (`pdeSyncAndPermissions`)
Located in `pde.js` and triggered via **Setup → 7c) Bobaes and permissions → `Sync bobaes and apply permissions`** (requires `Sites.FullControl.All`):
- Filters G6–G12 and ZSA students with valid school emails from the main roster (`133` bobaes) and upserts them into `PDE Students`.
- Adds students to the **`PDE Students`** SharePoint group (`stuG.Id`).
- Configures list-level permissions on `/sites/WZFSPDE`:
  - **`PDE Goals`**: `PDE Students` get **Contribute** with item-level security (`ReadSecurity: 2, WriteSecurity: 2` — students only read/edit their own rows); Staff get **Design** (read all, write feedback).
  - **`PDE Settings`**: `PDE Students` get **Read**.
  - **`PDE Students`**: Breaks inheritance per row and grants item-level **Read** (`role(2)`) to the specific student's M365 account (`PermsFor`).
- **Important**: Every student's `Email` in the roster must match their exact Microsoft 365 `User principal name` (including middle names or `zsav`/`zsab` suffixes), or SharePoint throws `HTTP 400: user could not be found` during permission assignment.

---

## 4. "Preview as Student" Toggle (HoD Feature)
- Implemented in `app.js` / `pde.js` (`PreviewAsStudentToggle` / `usePreviewMode()`).
- Visible to HoDs (`isHodOnly()`) — including when an Admin impersonates an HoD via `"View as"` — and hidden when an Admin is viewing as `"myself"`.
- Persists state in `localStorage.getItem('pde_preview_as_student')` (`'true'` / `'false'`) and dispatches `window.CustomEvent('previewModeChange', { detail: { isPreview } })` to switch the active view to `"A bobae (My goals)"`.