# SharePoint Smart Storage Analyzer — Storage Usage & Archival Report Web Part

[![Website](https://img.shields.io/badge/Website-sharepointsmartsolutions.com-blue)](https://sharepointsmartsolutions.com/smart-storage-analyzer) [![User Guide](https://img.shields.io/badge/User%20Guide-USER--GUIDE.md-informational)](USER-GUIDE.md) [![Download](https://img.shields.io/badge/Download-Latest%20Release-CA5010?logo=github&logoColor=white)](../../releases/latest) [![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)

A free, open-source SPFx web part that helps SharePoint site owners find storage that's safe to archive — browsing libraries and folders, and scanning a site for stale files — entirely from the browser, with no PowerShell or third-party tools required.

![SPFx](https://img.shields.io/badge/SPFx-1.21.1-0078D4?logo=microsoft&logoColor=white) ![React](https://img.shields.io/badge/React-17.0.1-61DAFB?logo=react&logoColor=black) ![TypeScript](https://img.shields.io/badge/TypeScript-5.3-3178C6?logo=typescript&logoColor=white) ![Fluent UI](https://img.shields.io/badge/Fluent%20UI-v9-0078D4?logo=microsoft&logoColor=white) ![ExcelJS](https://img.shields.io/badge/ExcelJS-4.4-107C10)

---

## Features

> **Requires Site Owner access.** Storage totals rely on the same right as classic Site Settings → Storage Metrics. Anyone without Site Owner access will see the web part with a clear warning banner instead of data.

### Home

The web part opens on a landing screen with three cards — **Tree View**, **List View**, and **Storage Report** — each with a short description of what it does. A site administrator can instead configure the web part to open directly on any one of the three; see [Configuration](#configuration). The web part follows the page's light or dark theme, and a rendering error in one screen shows a recovery message with a "Back to Home" button instead of breaking the whole web part.

![Home screen with Tree View, List View, and Storage Report cards](docs/screenshots/00_home.png)

### Tree View & List View

Two entry points into the same screen — a WizTree-style treemap of every document library on the site, sized by storage, or the same libraries and folders as a sortable table — then drills down through folders to individual files. A tab switches between the two without losing your place.

![Explorer treemap view showing folders and files sized by storage weight, color-coded by archival status](docs/screenshots/01_explorer_treemap.png)

| Feature | Description |
|---|---|
| **Site-wide library treemap** | Opening view sizes every library on the site by its storage rollup, answering "which library is the storage in?" before any drill-down. Libraries SharePoint hasn't yet reported a size for render as "Unknown" and are measured exactly on open — deliberately, so the root view costs one probe per library rather than a full site walk |
| **Treemap drill-down** | Click any library or folder square to zoom into it; square size reflects storage weight at a glance. A folder measured only partially (the measurement was canceled, by you or by navigating away mid-scan) shows as "≥ &lt;size&gt;" — a floor, not an estimate — distinct from "Unknown" (nothing could be measured) |
| **"Other" folding** | Folders/libraries beyond the largest ~40 fold into a single "Other (N items)" cell instead of drawing slivers too small to see or click; a note above the treemap offers one click through to the List view, which shows every item individually |
| **Library switcher** | A button row switches between every document library on the site without leaving the view; a **Recycle Bin** entry shows the site's first-stage recycle bin (not the site collection recycle bin) |
| **Refresh** | Clears cached folder/library sizes for the current site and re-measures what's on screen, for when content has changed since the last load |
| **Breadcrumb navigation** | Jump back to any ancestor folder in one click |
| **List View** | Toggle to a sortable table of the same folder's contents — folders and files together, largest first by default, 200 rows per page |
| **Version History Size & count** | Always shown — it costs nothing extra here, since it rides the same bulk read used to load the folder either way. Adds each file's retained-version storage (and how many old versions are retained) on top of its Current File Size — sized into the Treemap's file squares, and shown in the List View as **Total Storage Size**, **Version History Size**, and **Version Count** columns. Folder totals never include it (SharePoint has no recursive rollup for it) |
| **Excel / CSV export** | Export the current List View (name, Total Storage Size, Current File Size, item count, Version History Size and count, modified date, archival status) to `.xlsx` or `.csv`, in the same column order as the table; filenames are prefixed with the site name |
| **Archival status** | Files are tagged Active / Stale / Very stale based on configurable last-modified thresholds, shown in both the treemap and the list |

Both view modes share the same drill-down state — switching from Treemap to List (or vice versa) keeps you in the same folder.

![Explorer list view showing a sortable table of folders and files with size, item count, modified date, and archival status](docs/screenshots/02_explorer_list.png)

### Storage Report

Scan a site — and optionally its subsites — and export a report of archival candidates.

![Storage Report results showing summary tiles for Total Storage Size, Current File Size, and Version History Size, then files scanned and stale/very-stale counts, plus a sortable file-level results table](docs/screenshots/05_report_results.png)

| Feature | Description |
|---|---|
| **Configurable scope** | Include subsites and hidden/system libraries in the scan |
| **Concurrent, throttling-aware scan** | Adjustable request concurrency with a stage-by-stage progress display (what's being read, a per-stage count, an ETA once there's enough data to estimate from) and an explicit "paused, waiting on SharePoint" state instead of an apparent freeze |
| **Cancelable scans** | Stop a running scan and still see the partial results collected so far (not saved to history) |
| **Version History Size & count** | Checked (included) by default, remembered across sessions. Adds per-file Version History Size and count columns, plus summary tiles for **Total Storage Size** (shown first), Current File Size, and Version History Size with the total retained-version count — Version History Size is additive to Current File Size, not included in it, and a total marked "≥" means some files couldn't be measured. Free on most libraries (it rides the same bulk read); on a list that won't report it in bulk, only files that can actually have retained versions are measured individually — uncheck it for a faster scan when you don't need the number |
| **Partial-scan reporting** | Folders/subsites that fail to read (permissions, throttling), and files whose version history specifically couldn't be read, are called out with a warning, expandable per-item error details, and a copy-to-clipboard action, instead of silently under-reporting |
| **Archival tiering** | Every file is classified Active, Stale, or Very stale based on configurable last-modified thresholds |
| **In-browser results table** | Sortable results with a toggle to show only archival candidates |
| **Excel export** | Color-coded `.xlsx` workbook with a Summary sheet and a full file-level Details sheet; filename prefixed with the site name |
| **CSV export** | Plain-text alternative for scripted processing; filename prefixed with the site name |
| **Scan history** | Past scans persist in IndexedDB (10 most recent, listings stored in chunks so even a very large report doesn't have to be written or read as one piece), with a cross-site visibility toggle. Every saved report keeps its complete file listing — there's no row cap; if browser storage genuinely runs out of room, the *oldest* report's listing (never its summary) is evicted to make room, flagged with a "No file list" badge. Deleting a saved scan asks for confirmation first |
| **Filters & saved filters** | Search by library, name, path or author; filter by status, library and minimum size; save filters by name and share them as a link |
| **Insights** | Version-trimming estimate, possible duplicates, and largest folders |
| **Storage trend** | Chart of total/current/version/stale storage across saved scans, with a table alternative |
| **Save to SharePoint** | Upload the Excel report into a document library on the site |
| **Report compare** | Diff two saved scans to see size change, new archival candidates, and resolved items over time — with a warning if the two scans are from different sites |

---

## Prerequisites (for Development Only)

| Requirement | Detail |
|---|---|
| **Node.js** | 18.x (`>=18.17.1 <19.0.0`) |
| **gulp-cli** | Install globally: `npm install -g gulp-cli` |
| **SharePoint** | Online (Microsoft 365) |
| **SPFx** | 1.21.1 |
| **Permissions to deploy** | Site Owner or above |

---

## Development Setup

```bash
# Install dependencies
npm install

# Edit config/serve.json and set initialPage to your hosted workbench URL:
# "initialPage": "https://<your-tenant>.sharepoint.com/sites/<your-site>/_layouts/workbench.aspx"

# Start the local dev server (opens hosted workbench)
gulp serve
```

The local workbench at `https://localhost:4321/temp/workbench.html` does not have SharePoint REST API access. Use the **hosted workbench** URL above for full functionality.

---

## Build & Deploy

```bash
# Production bundle (minified, ship mode)
gulp bundle --ship

# Create the .sppkg deployment package
gulp package-solution --ship

# Or run both in one step:
npm run ship
```

The package is written to `sharepoint/solution/smart-storage-analyzer.sppkg`.

Pushing a `vX.Y.Z` tag also triggers a GitHub Actions workflow (`.github/workflows/release.yml`) that builds this same package and publishes it to the repo's [Releases](../../releases) page automatically.

**Deploy to SharePoint:**

1. Upload `smart-storage-analyzer.sppkg` to the **tenant** App Catalog (site app catalogs are not supported for packages that provision a page).
2. Click **Deploy** when prompted. Do not tick "Make this solution available to all sites" — it isn't available for this package.
3. On each site where you want the analyzer, choose **Add an app** and add **Smart Storage Analyzer**. A **Storage Analyzer** page is created automatically in Site Pages with the web part already on it — open it from **Site contents > Site Pages**.

The web part can also be added manually to any other page: click **Edit** and pick **Smart Storage Analyzer** from the web part picker.

> The package is installed per site (it is not available as a tenant-wide deployment), because the page is created by a site-scoped feature that activates when the app is added.

**Adding the app to many sites at once**

Because installation is per site, [scripts/Install-StorageAnalyzer.ps1](scripts/Install-StorageAnalyzer.ps1) runs `Install-PnPApp` across your sites for you. It needs the [PnP.PowerShell](https://pnp.github.io/powershell/) module, SharePoint administrator rights, and the client ID of an Entra ID app registration for PnP interactive sign-in.

```powershell
# 1. Preview — shows what would happen on every eligible site (-AllSites), changes nothing
.\scripts\Install-StorageAnalyzer.ps1 -AdminUrl https://contoso-admin.sharepoint.com -ClientId <guid> -AllSites -WhatIf

# 2. Install on specific sites
.\scripts\Install-StorageAnalyzer.ps1 -AdminUrl https://contoso-admin.sharepoint.com -ClientId <guid> `
    -SiteUrls https://contoso.sharepoint.com/sites/finance, https://contoso.sharepoint.com/sites/legal

# 3. Install on all sites (-AllSites: team, communication and classic team sites) and upgrade older installs
.\scripts\Install-StorageAnalyzer.ps1 -AdminUrl https://contoso-admin.sharepoint.com -ClientId <guid> -AllSites -Update
```

| Parameter | Purpose |
|---|---|
| `-AdminUrl` | Tenant admin URL (required) |
| `-ClientId` | Entra ID app registration client ID for PnP sign-in (required) |
| `-SiteUrls` | Process only these sites. Required unless `-AllSites` is used |
| `-AllSites` | Process every eligible site in the tenant. Required unless `-SiteUrls` is used. Nothing runs without one of the two |
| `-ExcludeUrls` | Sites to skip (useful with `-AllSites`) |
| `-Update` | Also upgrade sites that have an older version installed |
| `-WhatIf` | Preview only |

OneDrive, search, app catalog and redirect sites are skipped automatically. Sites that already have the app are skipped unless `-Update` is given and a newer version is available. A CSV with the per-site result is written to the current folder. Run it again later to cover newly created sites. Try it on a few sites with `-SiteUrls` before running it tenant-wide.

---

## Configuration

To change web part settings, put the page in **Edit** mode, click the web part pencil icon, and use the property pane. Everything else — scope, archival thresholds, and scan concurrency — is configured from the in-app **Settings** screen.

**General (property pane)**

| Setting | Default | Description |
|---|---|---|
| **Default view on open** | Home | The screen shown when the web part first loads. Options: Home, Tree View, List View, Storage Report |

**Scope (in-app Settings)**

| Setting | Default | Description |
|---|---|---|
| **Include subsites in Storage Report scans** | Off | Also walks every subsite beneath the current site. Does not affect Tree View / List View |
| **Include system and hidden libraries** | Off | Includes Style Library, Form Templates, and other libraries normally hidden from default views. Applies to all tools |

**Archival thresholds (in-app Settings)**

| Setting | Default | Description |
|---|---|---|
| **Stale after (days)** | 180 | Files not modified in this many days are flagged "Stale" — a candidate for review |
| **Very stale after (days)** | 365 | Files not modified in this many days are flagged "Very stale" — a strong archival candidate |

**Performance (in-app Settings)**

| Setting | Default | Description |
|---|---|---|
| **Concurrent API requests** | 6 | How many SharePoint API requests run in parallel during scans and folder loads (1–15). SharePoint's throttling limit is dynamic, not fixed — the app retries automatically on throttling (HTTP 429/503/406), but very high values can still net out slower |

---

## Project Structure

```
src/webparts/smartStorageAnalyzer/
├── components/
│   ├── App.tsx                        # Root component — routing, header nav, permission check, theme wiring
│   ├── HomeView.tsx                    # Landing screen — Tree View / List View / Storage Report cards
│   ├── ExplorerView.tsx               # Tree View & List View — library switcher, treemap + list drill-down, export
│   ├── StorageReportView.tsx          # Scan configuration, results, history, compare
│   ├── SettingsView.tsx               # Full-page settings screen
│   └── shared/                        # Shared UI: StorageTable, SizeBar, Treemap, tier badges
├── services/
│   ├── StorageAnalyzerService.ts      # Facade over the sp/ modules (stable public API)
│   ├── sp/                            # API client, site discovery, storage metrics, library stats, scan
│   ├── ExcelExportService.ts          # ExcelJS workbook generation (lazy-loaded chunk)
│   └── ReportHistoryService.ts        # IndexedDB-backed scan history
├── utils/
│   ├── archivalClassification.ts      # Age calculation and Active/Stale/VeryStale tiering
│   ├── reportDiff.ts                  # Pure diff between two stored reports
│   └── treemapLayout.ts               # Squarified treemap layout algorithm
├── models/
│   └── models.ts                      # Shared TypeScript interfaces
└── SmartStorageAnalyzerWebPart.ts       # SPFx entry point, property pane, theme wiring

config/
├── package-solution.json              # Solution ID, version
└── serve.json                         # Local dev server config — set initialPage here
```

---

## Key Dependencies

| Package | Purpose |
|---|---|
| `@microsoft/sp-webpart-base` | SPFx web part base class and framework integration |
| `@fluentui/react-components` | Fluent UI v9 — components and theme tokens |
| `react` / `react-dom` | UI rendering (v17) |
| `exceljs` | In-browser Excel workbook generation for report exports (lazy-loaded) |

---

## Troubleshooting

**"I see a yellow warning banner and no data"** — The signed-in account does not have Site Owner access. Storage totals rely on the same right as classic Site Settings → Storage Metrics. Ask a site owner to grant Owner access or run the tool on your behalf.

**"gulp serve opens but the web part shows no data"** — The local workbench (`localhost:4321`) cannot authenticate to SharePoint REST. Switch to the hosted workbench: edit `config/serve.json` and set `initialPage` to `https://<tenant>.sharepoint.com/_layouts/15/workbench.aspx`.

**"npm install fails" or build errors about Node version** — This project requires Node 18.x exactly (`>=18.17.1 <19.0.0`). Run `node --version` to confirm. Use `nvm` or `nvm-windows` to switch versions.

**"The Storage Report scan takes a very long time"** — Scan time scales with file count and, if enabled, the number of subsites. Version History Size is normally free (it rides along in the same bulk read), but a list that won't report it in bulk has to be measured one file at a time; the progress display names the stage that's running and gives a per-stage estimate. Narrow the scope in Settings (disable subsites, hidden libraries, or Version History Size) or lower scan concurrency if you're seeing throttling (HTTP 429) errors.

**"An error mentions HTTP 406"** — this is SharePoint throttling, not a bad request: a 406 occurs when SharePoint redirects an over-limit request to an HTML throttle page instead of the JSON response that was asked for. `spCore.ts` treats 406 identically to 429/503 — it's absorbed by the shared throttle gate and retried with backoff, not surfaced as a per-item error. If it persists, lower **Concurrent API requests** in Settings.

---

## Language Support

The web part's interface is available in **29 languages** — English plus Arabic, Chinese (Simplified & Traditional), Czech, Danish, Dutch, Finnish, French, German, Greek, Hebrew, Hindi, Hungarian, Indonesian, Italian, Japanese, Korean, Norwegian, Polish, Portuguese (Brazil & Portugal), Romanian, Russian, Spanish, Swedish, Thai, Turkish, Ukrainian, and Vietnamese — matching each user's own SharePoint UI language automatically, with no configuration required. Unsupported languages fall back to English.

---

## Limitations

- All tools require **Site Owner** access. Members, Visitors, Limited Access users, and guests cannot use any feature.
- Archival tiering is based on **last modified date only** — SharePoint does not expose a reliable last-accessed signal at scale.
- This tool reports and browses storage; it does not move, archive, or delete anything.
- Runs entirely as the signed-in user — results reflect that user's view and access.
- Scan history persists in **IndexedDB** in the browser, capped at the 10 most recent scans. Clearing browser data removes all saved scan results.

---

## About

Originally created in July 2026 by Sean Regan.

Copyright (c) 2026 Vivity, Inc.

Part of SharePoint Smart Solutions, a software product brand of Vivity, Inc.

## Disclaimer

This software is provided "as is", without warranty of any kind, under the terms of the MIT License. To the extent
permitted by law, Vivity, Inc. and the authors are not liable for any loss or damage arising from its use. Review
results and any changes before you rely on them. This project is not affiliated with or endorsed by Microsoft.
SharePoint and Microsoft 365 are trademarks of Microsoft Corporation.

## License

[MIT](LICENSE) © 2026 Vivity, Inc.
