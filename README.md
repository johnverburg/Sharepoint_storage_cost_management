# Johnny Bravo SharePoint Cost Management

A desktop app for macOS (Apple Silicon) and Windows (x64 and ARM64) that shows where your
Microsoft 365 storage goes and helps you keep its cost down. It covers all storage that lives in
SharePoint Online: Microsoft 365 Groups, Teams (including private and shared channel sites),
OneDrive and SharePoint sites.

Interface in Dutch, English and German.

## Features

- **Connect by URL**: enter any SharePoint Online URL of your tenant
  (`https://contoso.sharepoint.com`, the admin centre URL, a OneDrive or a site URL) and click
  **Connect**. You sign in in your browser with your own account (Microsoft Entra ID, with MFA and
  Conditional Access as usual).
- **Overview**: tenant storage pool (used, total, free), extra storage cost per month, storage per
  type (Groups, Teams, OneDrive, SharePoint), the largest sites, exceeded thresholds and a trend
  chart of the pool over time.
- **Storage**: every site, team, group and OneDrive with type, owner, used storage, quota,
  percentage of quota, indicative cost per month and last change. Filter, sort, select, export to
  CSV, and send a selection to Cleanup.
- **Storage threshold warnings**: thresholds for the tenant pool (%), per type (percentage of the
  site quota and/or a fixed size in GB) and per site. Alerts as a notification on the device, by
  e-mail (sent from your own mailbox through Microsoft Graph) and/or to a webhook, for example a
  Teams channel through a Workflow. The app can check automatically every 1, 4, 12 or 24 hours,
  keep running in the background (tray / menu bar) and start at sign-in. An alert is sent when it
  is new, when it gets worse, or again after a set number of hours.
- **Storage cleaning**: scan sites for old file versions, see per file how many versions there are,
  how much space they take and what can go, and remove them to the recycle bin (restorable) or
  permanently. Choose the **number of versions to keep** (current version included) and optionally
  only remove versions older than a number of days. Changing these numbers recalculates the result
  right away, without scanning again.
- **Sites and version settings**: every site, team, group and OneDrive in one table with its number
  of libraries, whether versioning is on, the maximum number of versions (and drafts), the space
  taken by old versions and the recycle bin. Load the settings for a selection or for all sites,
  unfold a site to see its libraries, and set a new maximum for the selected sites (all their
  document libraries) or single libraries in one go. Selected sites can be scanned right away.
- **Recycle bins**: size of the first- and second-stage recycle bin per site, and a button to empty
  it (versions moved to the recycle bin only stop counting once it is emptied).
- **Updates**: a few seconds after start the app checks this repository for a newer release. If
  there is one, a yellow **Update available** chip appears in the title bar (also in the menu under
  **Check for Updates…** and in Settings). Install downloads the new version, checks its SHA-256
  against the checksum GitHub publishes, installs it and restarts the app.
  - macOS: verifies the code signature and replaces the app in place (no old copy is left behind),
    then restarts it. If the app's folder is not writable for you, macOS asks once for an
    administrator password. Copies left by earlier updates or by the earlier stack42 name are
    removed.
  - Windows installer: runs the new installer silently.
  - Windows portable: replaces the .exe.
- **Demo**: type `demo` as the URL to try everything with a made-up tenant (Contoso).
- **Light and dark mode**: follows the system setting.

### Where the data comes from

| Data | Source | Needs |
| --- | --- | --- |
| Tenant storage pool | SharePoint admin API (`StorageQuotas`) | SharePoint Administrator |
| All sites incl. OneDrive, with storage, quota, template, group | SharePoint admin API (`GetSitePropertiesFromSharePointByFilters`), fallback: the admin centre's site list | SharePoint Administrator |
| Fallback without admin role | Microsoft 365 usage reports (Graph `getSharePointSiteUsageDetail`, `getOneDriveUsageAccountDetail`) | Reports Reader or Global Reader |
| Teams vs. Groups | Microsoft Graph groups (`resourceProvisioningOptions`) | Group.Read.All |
| Libraries, files, versions, recycle bin | SharePoint REST of each site | Site collection admin (SharePoint Administrators can add themselves; for other people's OneDrives this is needed explicitly) |

Usage reports can be up to 48 hours old and show hashed names if “Display concealed user, group,
and site names in all reports” is on (Microsoft 365 admin centre > Settings > Org settings >
Reports).

### No data or codes instead of names

The Overview shows a **Data sources** card with, per source, how many items it returned or the
error it gave; **Copy details** puts that on the clipboard.

- *Sign-in token for the admin centre* shows what your token holds (permissions, admin role) and
  the verdict. A bare `403 FORBIDDEN` from SharePoint while Microsoft Graph works means SharePoint
  blocks the app itself: access control for unmanaged devices or network locations (SharePoint
  admin centre > Policies > Access control) or a Conditional Access policy with app-enforced
  restrictions / compliant device. The Entra sign-in log for the app shows which policy applied.
- *All sites (admin API)* or *Admin centre site list* fails with 401/403: the signed-in account is
  not a SharePoint Administrator, or the app has no consent for SharePoint `AllSites.FullControl`.
  The app then uses the usage reports.
- Sites called *Unknown site 1A2B3C4D*: the usage report gave no name or URL (it often leaves the URL empty, or names are concealed) and the account could not open the site to look it up. Turn off
  “Display concealed user, group, and site names in all reports” in the Microsoft 365 admin centre
  (Settings > Org settings > Reports), or sign in with a SharePoint Administrator. The totals and
  cost are correct either way; names the account can find through search are filled in.

### How cost is calculated

SharePoint storage is a pool for the whole tenant: **1 TB + 10 GB per licence**, plus any
Office 365 Extra File Storage you bought. OneDrive storage does **not** count towards this pool.

- With the number of licences set (Settings > Cost), the app computes the included storage and
  shows what you use above it, multiplied by your price per GB per month (default € 0.20, roughly
  the price of Extra File Storage).
- Without it, the app uses the pool size Microsoft reports, so cost only shows when the pool is
  full.
- The cost per site in the Storage table is the site's size × the price per GB: useful for
  charge-back, not an invoice.
- The cleanup savings are the size of the versions that can go × the price per GB.

## One-time setup: app registration

The app signs in with delegated permissions only: it can never do more than the signed-in user.

**With the script** (recommended), in PowerShell 7 with the Microsoft Graph module
(`Install-Module Microsoft.Graph -Scope CurrentUser`), as Global Administrator:

```powershell
./scripts/New-AppRegistration.ps1 -TenantId contoso.onmicrosoft.com -AssignTo admin1@contoso.com, admin2@contoso.com
```

It creates a single-tenant public client app with redirect URI `http://localhost`, adds the
permissions below, grants admin consent, turns on “Assignment required” and assigns the app to the
given users only. It prints the client ID and tenant ID.

**By hand**: Entra admin centre > App registrations > New registration.

1. Supported account types: this organisation only.
2. Authentication > Add a platform > **Mobile and desktop applications** > redirect URI
   `http://localhost`. Turn on **Allow public client flows**.
3. API permissions > Add > delegated:
   - Microsoft Graph: `User.Read`, `Sites.Read.All`, `Reports.Read.All`, `Group.Read.All`,
     `Mail.Send` (only for e-mail alerts)
   - SharePoint: `AllSites.FullControl` (reading libraries, removing versions, changing version
     limits, emptying recycle bins)
4. **Grant admin consent**.
5. Recommended: Enterprise applications > the app > Properties > **Assignment required** = Yes,
   and assign only the admins who use it.

Then in the app: **Settings** > paste the **Application (client) ID** (and optionally the tenant
ID or domain), enter the SharePoint URL at the top and click **Connect**.

## App-only sign-in (certificate)

Instead of your own account, the app can sign in as itself with a certificate (Settings >
**Sign in as: App-only (certificate)**). There is no user session, so policies or problems that
make SharePoint refuse a desktop app's user token don't apply, and automatic checks run without
anyone signed in.

1. In the app, **Create certificate** (RSA 2048, self-signed, valid for 2 years; the private key
   stays on this device, encrypted with the system keychain) or **Import .pfx**, then
   **Save certificate (.cer)**.
2. Run in PowerShell 7:
   ```powershell
   ./scripts/New-AppOnlyRegistration.ps1 -TenantId contoso.onmicrosoft.com -CertificatePath ./Johnny-Bravo-SharePoint-Cost-Management.cer [-ClientId <existing app>] [-IncludeMail]
   ```
   It creates (or adds to) an app registration, uploads the certificate, adds the **application**
   permissions SharePoint `Sites.FullControl.All` and Graph `Sites.Read.All`, `Reports.Read.All`,
   `Group.Read.All` (and `Mail.Send` with `-IncludeMail`) and grants admin consent.
3. Paste the client ID under Settings, enter the SharePoint URL and click **Connect**.

These are tenant-wide rights: keep the certificate on managed devices. With `Mail.Send`, set the
sending mailbox under Settings and limit the app to that mailbox with Exchange Online RBAC for
Applications.

## Download and install

Download from the [latest release](../../releases/latest):

| System | File |
| --- | --- |
| macOS 12 or later, Apple Silicon | `Johnny-Bravo-SharePoint-Cost-Management-<version>-arm64.dmg` |
| Windows 10/11, Server 2016/2019/2022/2025, x64 | `Johnny-Bravo-SharePoint-Cost-Management-Setup-<version>-x64.exe` (installer) or `…-Portable-<version>-x64.exe` (no installation) |
| Windows 11 on ARM (and Server 2025 on ARM) | `Johnny-Bravo-SharePoint-Cost-Management-Setup-<version>-arm64.exe` or `…-Portable-<version>-arm64.exe` |

- **macOS**: open the DMG and drag the app to Applications. The build is ad-hoc signed, not
  notarized: on first launch go to **System Settings > Privacy & Security** and click
  **Open Anyway**, or build it on your own Mac (below) to avoid the prompt.
- **Windows installer**: per user (no admin rights needed) or for all users. The builds are not
  code-signed, so SmartScreen may ask: **More info > Run anyway**.
- **Windows portable**: one .exe, nothing is installed; settings are kept in
  `%APPDATA%\Johnny Bravo SharePoint Cost Management`.

Windows Server 2016 needs the latest cumulative update. Windows Server Core is not supported
(the app needs the desktop experience).

### Build on your own Mac

```bash
./install-on-mac.command
```

Installs dependencies, runs the tests, builds the app and DMG, verifies the signature and installs
the app in /Applications. An app you build yourself opens without a Gatekeeper prompt. With a
Developer ID certificate in your keychain the app is signed with it.

### Build on Windows

Install Node.js 22 or later and run `build-on-windows.cmd`. The installer and the portable .exe
land in `release\`.

### Deploying

- **Jamf Pro (Mac)**: package the app from `release/mac-arm64` with Jamf Composer (target
  /Applications) and deploy it through a policy; software installed by Jamf gets no quarantine flag.
- **Intune (Windows)**: wrap the Setup .exe as a Win32 app (silent install: `/S`; add `/allusers`
  for a per-machine install; uninstall: `"%LOCALAPPDATA%\Programs\johnny-bravo-sharepoint-cost-management\Uninstall Johnny Bravo SharePoint Cost Management.exe" /S`).

## Publishing a release (for the update function)

Releases are built by GitHub Actions (`.github/workflows/release.yml`):

1. Raise `version` in `package.json` (for example `npm version 1.1.0 --no-git-tag-version`),
   commit and push to `main`.
2. The workflow runs the tests and, because there is no release for that version yet, builds the
   macOS DMG (on an Apple Silicon runner) and the Windows x64 and ARM64 installers and portable
   executables, writes `SHA256SUMS.txt` and publishes release `v<version>`.

Pushes that don't change the version build nothing. To rebuild an existing version, run the
workflow by hand (Actions > Release > Run workflow) or push the tag `v<version>`.

The app reads the version from the file names, so keep them as the build produces them.

## Version 1.1.0 (stack42)

Version 1.1.0 was published as stack42 SharePoint Cost Management, with its own app ID, so it
installs next to this app. From 1.1.1 the app is Johnny Bravo SharePoint Cost Management again:
remove the stack42 app (macOS: drag it to the Trash; Windows: uninstall it in Settings > Apps).
Settings, thresholds and history from the stack42 app are taken over on first start when they are
newer; you may need to sign in once more.

## Development

```bash
npm ci
npm start          # run the app
npm run demo       # run the app connected to the demo tenant
npm test           # unit tests (rules, parsing, HTTP client, updater, alerts, engine on the demo tenant)
npm run dist:mac   # macOS DMG (on a Mac)
npm run dist:win:x64 / dist:win:arm64   # Windows installer + portable (on Windows)
```

| Path | Contents |
| --- | --- |
| `main.js`, `preload.js` | Electron main process (window, tray, menu, monitoring, updates) and the bridge to the interface |
| `lib/auth.js` | Sign-in with MSAL (authorization code + PKCE in the system browser), encrypted token cache |
| `lib/http.js` | HTTP client with throttling (429/503, Retry-After), token refresh and cancel |
| `lib/sharepoint.js` | Graph and SharePoint REST calls |
| `lib/engine.js` | Inventory, libraries, version scan and cleanup |
| `lib/rules.js` | Classification, totals, cost, thresholds, alert timing and the version cleanup plan |
| `lib/alerts.js` | Desktop, e-mail and webhook alerts |
| `lib/updater.js` | Update check and install from GitHub releases |
| `lib/demo.js` | The demo tenant |
| `renderer/` | Interface, styling and translations (`i18n.js`) |
| `scripts/New-AppRegistration.ps1` | Creates the Entra ID app registration |

Settings, history and the encrypted token cache are stored in the app's user-data folder
(`~/Library/Application Support/Johnny Bravo SharePoint Cost Management` on macOS,
`%APPDATA%\Johnny Bravo SharePoint Cost Management` on Windows). Nothing is sent anywhere except to
Microsoft 365, your webhook (if set) and GitHub (update check).

Built with Electron 44, MSAL Node and electron-builder.
