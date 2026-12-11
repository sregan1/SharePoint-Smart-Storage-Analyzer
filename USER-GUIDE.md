# SharePoint Smart Storage Analyzer — User Guide

**Version 1.5.0**
**Applies to:** SharePoint Online

---

## Table of Contents

1. [Overview](#overview)
2. [Who Is This For?](#who-is-this-for)
3. [Getting Started](#getting-started)
4. [Home](#home)
5. [Tree View & List View](#tree-view--list-view)
6. [Storage Report](#storage-report)
7. [Understanding Archival Status](#understanding-archival-status)
8. [Settings](#settings)
9. [Web Part Configuration](#web-part-configuration)
10. [Language Support](#language-support)
11. [Security & Privacy](#security--privacy)
12. [Frequently Asked Questions](#frequently-asked-questions)
13. [Troubleshooting](#troubleshooting)

---

## Overview

**SharePoint Smart Storage Analyzer** is a browser-based storage-auditing tool built directly into SharePoint Online as a web part. It helps site owners find storage that's safe to archive or clean up — browsing libraries and folders visually, and scanning a whole site for stale files — entirely from the browser, with no PowerShell, no third-party tools, and no IT assistance required.

SharePoint's default interface makes it hard to see *where* storage is actually going. Libraries show a single total, folders don't show their own size, and there's no built-in way to ask "what's old and safe to remove?" Smart Storage Analyzer answers both questions from a single interface: an interactive treemap and sortable list for visual exploration, and a full-site scan for a complete, exportable report.

### What You Can Do

The web part opens on a **Home** screen with three cards to choose from:

| Tool | Purpose |
|------|---------|
| **Tree View** | Visually browse a document library as a size-weighted treemap, drilling into any folder to see what's using space |
| **List View** | Browse the same libraries and folders as a sortable table — size, item count, modified date — for a more precise, spreadsheet-like look |
| **Storage Report** | Scan an entire site (optionally including subsites) and produce a full report of every file, tagged by how stale it is |

Tree View and List View are two doors into the same screen — once inside, a tab lets you switch between them without losing your place. See [Tree View & List View](#tree-view--list-view).

---

## Who Is This For?

- **Site Owners** who need to understand where a site's storage is going and what's safe to archive
- **IT Administrators** doing periodic storage cleanup or preparing for a storage-quota conversation
- **Anyone asked "why is this site so big?"** who needs a fast, visual answer without exporting anything first

> **Note:** The web part runs as the currently signed-in user and only shows content, and total sizes for, sites that user can access. See [Getting Started](#getting-started) for the permission level required.

---

## Getting Started

### Prerequisites

You must be a **Site Owner** on the site (or otherwise hold the Manage Web / Manage Permissions right). Reading a folder or library's rolled-up storage size relies on the same underlying right as classic **Site Settings → Storage Metrics**. Anyone without it — Members, Visitors, and guests — will see the web part, but a warning banner instead of data.

### Accessing the Web Part

A site owner or administrator adds the **Smart Storage Analyzer** app to the site (**Settings → Add an app**). This automatically creates a **Storage Analyzer** page in **Site contents → Site Pages** with the web part already on it — just open that page. The web part automatically connects to that site; no setup or configuration is required to get started.

The app is installed one site at a time, so repeat this on each site you want to analyze. The web part can also be added manually to any other page by editing the page and choosing **Smart Storage Analyzer** from the web part picker.

By default, it opens on the **Home** screen, where you pick Tree View, List View, or Storage Report. (A site administrator can change this so the web part opens directly on one of the three instead — see [Web Part Configuration](#web-part-configuration).)

![The Home screen with Tree View, List View, and Storage Report cards](docs/screenshots/00_home.png)

### If You Don't Have Access

If your account lacks the required permission, a banner appears below the header:

> **Site Owner access required —** Storage totals rely on the same right as classic Site Settings → Storage Metrics. Contact a site owner if you have questions.

Contact a site owner to request access, or have them run the tool on your behalf.

---

## Home

Home is the landing screen the web part opens on by default — three cards, one per tool:

- **Tree View** — opens the treemap, sized by storage.
- **List View** — opens the same libraries and folders as a sortable table.
- **Storage Report** — opens the full-site scan and export tool.

Click a card (or its button) to open that tool. Every tool has a **Home** button near the top to bring you back to this screen. The gear icon in the top-right corner opens [Settings](#settings) from Home just as it does from any other screen.

If your account lacks Site Owner access, Home shows the same warning banner described in [If You Don't Have Access](#if-you-dont-have-access), and the three cards are grayed out (hover one for a reminder of what's required) since none of them can show real data without it.

---

## Tree View & List View

### What It Does

Tree View and List View are two entry points into the same screen — a **treemap or table of every document library on the site**, each library sized by how much storage it uses, so the first thing you see answers "which library is the storage actually in?" Click a library to drill into it, then keep clicking folders to go deeper. Each rectangle (or row) is a library, folder, or file, sized proportionally to its storage in the treemap, so the biggest space users are visually obvious at a glance.

Whichever card you clicked from Home decides which of the two tabs — Treemap or List — you land on; a tab lets you switch between them at any time without losing your place. A **Home** button near the top returns you to the [Home](#home) screen.

The breadcrumb always starts at **All libraries**; click it to return to the site-wide view. The button row along the top also switches libraries directly, if you'd rather skip a step.

> **Note on library sizes:** these come from SharePoint's own rolled-up storage figures, which are recalculated by a periodic background job and can lag recent activity. A library SharePoint hasn't reported a size for yet appears as **"Unknown"** (a striped square) rather than as 0 bytes. Open it and the tool measures it exactly. This is deliberate — measuring every library exactly up front would mean walking the entire site just to draw the opening screen.

### The Treemap View

- **Square size = storage weight.** Bigger rectangles use more space. Libraries and folders are shown in blue; files are colored by their [archival status](#understanding-archival-status). A striped square means the size couldn't be determined — see the note above (at library level) or the throttling note below (at folder level).
- **Click a library or folder** to drill into it — the treemap updates to show that item's own contents.
- **Folder cells show their size and file count** (e.g. "24.6 MB · 138 files") when the cell is large enough to fit the text; smaller cells still show at least the name, and hovering any cell shows full detail in a tooltip.
- **A size starting with "≥"** (e.g. "≥ 340 MB") means the measurement was stopped before this folder's subtree was fully counted — either you clicked **Cancel**, or you navigated away mid-measurement — so it's a floor, not an estimate. Open the folder again (or click **Refresh**) to measure it in full. This is distinct from **"Unknown"**, which means nothing could be measured at all.
- The smallest items are floored to a minimum on-screen size so they stay easy to click even on a site with many small files — treemap proportions favor clickability slightly over strict mathematical precision for the tiniest items.
- **"Other (N items)"** appears when a folder has more items than the treemap can usefully draw as separate squares — the smallest ones are folded into a single gray cell instead of being drawn as slivers too small to see or click. Hovering it explains what's inside, including how much of that combined total is version history when applicable; a note above the treemap offers a one-click **Switch to List view** button, since the List view has no such folding and shows every item individually.
- While a library's contents are loading, a progress bar (with a live count of items read so far, and elapsed time) is shown instead of the treemap; the treemap appears once the whole library has been read. There's no time limit — click **Cancel** to stop and keep whatever was measured so far.

### The List View

Click the **List** tab to switch to a sortable table of the same folder's contents — folders and files together, largest first by default. Click any column header to sort by it; click again to reverse. This view is often more convenient than the treemap when you want to scan names and exact sizes rather than compare visually.

![The List view showing the same folder as a sortable table, with Export Excel and Export CSV buttons above it](docs/screenshots/02_explorer_list.png)

Switching between Treemap and List keeps you in the same folder — you don't lose your place.

### Version History Size

Tree View and List View always show how much extra storage a file's retained older versions use — there's no checkbox for it here, because it costs nothing extra to include: version history arrives in the same bulk read used to load the folder either way. Version history is real storage: SharePoint keeps prior versions of a file, and that older content sits on top of the file's current size, not inside it. A **folder's** own size never includes version history — SharePoint has no recursive version-history total for a folder, so folder rows always show "—" in the Version History Size column, and their Total Storage Size equals their Current File Size.

In the **Treemap**, file squares are sized by file size *plus* version-history size combined, so files with a lot of retained version history appear visibly larger. Hovering a file (or, for a large enough square, the text shown directly on it) breaks the total back down, e.g. "24.6 MB (18.2 MB current + 6.4 MB version history)". Folder squares are unaffected — they keep showing file-content size only, for the reason above. File squares also show their archival status as text (e.g. "Stale · 18 MB"), not only as a color, and every square can be reached with the Tab key to read its details.

The **List View** always includes three columns: **Total Storage Size** (shown first — current content plus version history for files; for a folder it equals its Current File Size), **Version History Size** (the retained-version storage, in human-readable form; "—" for folders), and **Version Count (est., files only)** (how many older versions are being kept — the current version is not counted). Large folders are shown 200 rows at a time, with Previous/Next buttons below the table. The count is usually derived from the file's version number, so it can run slightly high on a library with a configured version-retention limit; it never runs low.

### Refreshing

Folder and library sizes are kept in memory after loading so repeat visits are fast (for the most recently opened libraries, up to about 500,000 items in total, until the page is reloaded). If you've just added, deleted, or moved files and want the view to reflect that immediately, click **Refresh** — it clears the cached sizes for the current site and re-measures everything you're currently viewing.

### Library Switcher and Breadcrumbs

- The button row at the top switches between every document library on the current site without leaving Tree View / List View.
- A **Recycle Bin** entry is also included in the switcher, showing what's currently in the site's first-stage recycle bin. It does not include the site collection recycle bin (the second-stage bin admins use to recover items after they're removed from the first stage) — hover its icon for a reminder of this distinction.
- The breadcrumb trail below it shows your current path from the library root; click any earlier segment to jump back to it.

### Exporting

From the **List** view, use **Export Excel** or **Export CSV** to download the current folder's listing — name, Total Storage Size, Current File Size, item count, Version History Size and count, modified date, and archival status, in the same column order as the table — for the folder you're currently viewing (not the whole site; use [Storage Report](#storage-report) for that). The exported filename includes the site's name, so files from different sites don't collide when saved to the same folder.

---

## Storage Report

### What It Does

The Storage Report scans an entire site — and optionally every subsite beneath it — and classifies every file it finds as Active, Stale, or Very stale based on how long it's been since it was last modified. Where Tree View and List View are for visual browsing, the Storage Report is for producing a complete, exportable, and comparable record.

### Running a Scan

1. From [Home](#home), click **Storage Report** (or click **Home** from another screen, then choose it).
2. Optionally check **Include subsites** to also walk every subsite beneath the current site.
3. Optionally check **Include hidden/system libraries** to also scan Style Library, Form Templates, and other libraries normally hidden from default views.
4. **Include Version History Size** is **checked by default** — it's what makes Total Storage Size the true total-storage number, so leave it on unless you specifically want a faster scan of current content only. Your choice here is remembered for next time. See [below](#version-history-in-the-storage-report).
5. Click **Run scan**.

![Storage Report before a scan has been run, showing the scope checkboxes and Run scan button](docs/screenshots/03_report_config.png)

While the scan runs, the progress display names exactly what's happening: which library is being read, what stage it's in (reading items, checking how version history can be measured, measuring it), and a page or file count for that stage where one is available. Below that, a running line shows how many libraries are done, how many files have been found so far, elapsed time, and — once there's enough data to estimate from — how much longer it'll likely take. If SharePoint asks the tool to slow down, that line says so explicitly rather than appearing to freeze. Hover the info icon for more detail, including how many requests the scan has made so far. If a scan is taking too long or you started it by mistake, click **Cancel** — the scan stops and shows whatever results it had already collected, clearly labeled as partial. A canceled scan is not saved to Scan History. Leaving the Storage Report screen while a scan is running also cancels it.

![A scan in progress, showing the current stage and library, a per-stage detail line, and a running line with libraries done, files found, elapsed time, and an estimate of time remaining](docs/screenshots/04_report_running.png)

### Version History in the Storage Report

Checking **Include Version History Size** adds two per-file columns to the results table — **Version History Size** (shown in human-readable form) and **Version Count** (how many older versions are retained) — and, once the scan completes, an extra summary tile, **Version History Size**, showing the total across every file scanned. An info icon next to that tile explains that this figure is *additional* storage on top of Current File Size, not a subset of it: version history is real space consumed by older, retained copies of a file's content.

On most libraries this costs no extra scan time at all — version-history size comes back in the same bulk read as everything else. Some lists don't report it in bulk, and those are measured one file at a time; the analyzer skips every file whose version number proves it has no older versions (usually the large majority), so even that path is typically a small fraction of the library. The progress display names whichever stage is running.

Whatever happens, a file whose version history couldn't be measured is reported as *unmeasured* rather than counted as zero. When that happens, the Version History Size and Total Storage Size tiles (and the matching rows in the Excel Summary sheet) start with "≥", meaning the real figure is at least that much.

### If Some Folders or Subsites Can't Be Read

If part of the site couldn't be scanned — a folder that errors out, or (with **Include subsites** on) a subsite the current user can't access — the results are still shown, but a warning banner notes that the results are partial and how many folders/subsites were skipped. If **Include Version History Size** was on and some files' version history specifically couldn't be read (this happens independently of the folder/subsite skips above, most often due to throttling), the same banner also states how many files' version history was skipped, so a low or zero version-history total isn't mistaken for "this site has no old versions." Click **Show details** to see the specific folder URLs and the error each one hit, with a **Copy to clipboard** button so you can pass the list along (e.g. to request access, or to investigate separately).

### Browsing the Results

Once the scan completes, summary tiles show the result in two groups. The first group is storage size: when **Include Version History Size** was on, it's **Total Storage Size** (highlighted, shown first), then **Current File Size** and **Version History Size** — Total Storage Size is exactly those two added together, current content plus retained older versions, and nothing else. When that option was off, only **Current File Size** is shown, since there's nothing else to add. An info icon on each tile explains what it counts (you can also reach it with the Tab key). The results table follows what the scan actually measured: changing the checkbox afterward doesn't add or remove its version columns until you run another scan. The second group, below the size tiles, shows **Files scanned** and the count and size of **Stale** and **Very-stale** files. Below both groups, the full results table lists every file — library, name, Current File Size, Version History Size and count (if enabled), modified date, author, and archival status — sortable by any column.

![Completed scan results, showing the summary tiles and the sortable file-level results table](docs/screenshots/05_report_results.png)

Use the filter bar above the table to narrow the results (and the exports) by text (library, name, path or author), **Status** (all, stale and very stale, or very stale only), **Library**, and **Minimum size**.  **Clear filters** resets them.

- **Save filter** stores the current filter under a name in this browser.  Click a saved filter to apply it again, or its delete icon to remove it.
- **Copy link** copies a link that carries the filter.  Anyone opening it (on the same site, in a browser that has a saved scan) lands on the Storage Report with the newest saved scan loaded and the filter applied.  The link contains no report data.

### Insights

Click **Show insights** for three panels that follow the active filter:

- **Version trimming estimate** — choose how many newest versions to keep and see roughly how much space would be freed.  It is an estimate: it assumes a file's versions are about the same size.  Needs a scan that included version history.
- **Possible duplicates** — files sharing a name and size, with the space one-copy-each would free.  Matched by name and size, not content, so review before deleting.
- **Largest folders** — folders ranked by the files stored directly in them, including retained versions when measured.

### Exporting

- **Export Excel** — a color-coded `.xlsx` workbook with a Summary sheet and a full file-level Details sheet.
- **Export CSV** — a plain-text alternative for scripted processing or import into another tool.
- **Save to SharePoint** — pick a document library on this site and upload the Excel report there (replacing a file of the same name).  You need permission to add files to that library.

Both exported filenames include the site's name, so reports from different sites don't collide when saved to the same folder. Reopening a saved scan from a different site (via **Show reports from other sites**, below) and exporting it uses that scan's own site name, not the site the web part is currently on.

### Scan History

Every completed scan is saved automatically to a history log in your browser (the 10 most recent scans are kept; older ones are dropped automatically). Saved reports keep every file, not just Stale and Very-stale ones — there's no row limit. The only thing that can be trimmed is the file listing itself, and only if your browser's storage genuinely runs out of room: in that case, the *oldest* report's file listing (not its summary) is removed to make space, and a **"No file list"** badge appears on that entry. Its totals, badges, and comparisons are unaffected — only clicking **View** on that specific report won't show a row-by-row listing.

Scroll down to **Scan history** to see past scans by date, with badges for their total storage, current files, and version history (the first and last only if that scan included version history), and their stale-file count. By default, only scans of the current site are shown; check **Show reports from other sites** to reveal scans saved while using the web part on other sites (scan history is stored per-browser, shared across every site you've used the tool on, not per-site).

Click **View** on any entry to reload those results without re-scanning — the reloaded report shows its *own* saved settings (the stale/very-stale thresholds and version-history option in effect at the time it was scanned), not your current Settings, so an old report always reflects exactly what was true when it ran. **View** is unavailable while a scan is running. Use the delete icon to remove a saved scan — you'll be asked to confirm, since it can't be undone.

### Storage Trend

Below the history list, the **Storage trend** chart plots one metric (total storage, current files, version history, or stale and very-stale files) across this site's saved scans.  Hover or Tab to a point to see its value, or open **Show as table**.  At least two saved scans are needed.

### Comparing Reports

Check the boxes next to any **two** saved scans to see a **Comparison** panel showing what changed between them: size change, new archival candidates, resolved (no-longer-stale) items, and the file-count delta. If the two selected scans were run against different sites, a warning notes this before you draw conclusions from the comparison. This is the easiest way to track whether a cleanup effort is actually working over time — run a scan on a schedule (e.g. monthly) and compare each new one against the last.

![Scan history with two scans selected and the resulting comparison panel showing size change and new archival candidates](docs/screenshots/06_report_history.png)

---

## Understanding Archival Status

Every file is classified into one of three tiers based on its **last modified date only** — SharePoint does not expose a reliable last-*accessed* signal at scale via REST, so modification date is the most reliable proxy available.

| Status | Meaning |
|--------|---------|
| **Active** | Modified within the "stale" threshold — business as usual |
| **Stale** | Not modified in at least the "stale" threshold (default: 180 days) — worth a look |
| **Very stale** | Not modified in at least the "very stale" threshold (default: 365 days) — a strong archival candidate |

Both thresholds are configurable in [Settings](#settings), and the legend shown on every screen always reflects your current configured values — not the defaults — so what you see on screen is always accurate to your setup.

> **The tool never deletes, moves, or archives anything.** It only reports and helps you browse — what you do with a Stale or Very-stale file (archive it, delete it, or leave it) is entirely up to you.

---

## Settings

Open **Settings** from the gear icon in the top-right corner of the header on any screen.

![The full-page Settings screen showing Scope, Archival thresholds, Performance, and Default view sections](docs/screenshots/07_settings.png)

### Scope

| Setting | Default | Description |
|---------|---------|-------------|
| **Include subsites in Storage Report scans** | Off | Also walks every subsite beneath the current site. Only affects the Storage Report — Tree View and List View are always scoped to the current site. |
| **Include system and hidden libraries** | Off | Includes Style Library, Form Templates, and other libraries normally hidden from default views. Applies to both tools. |

### Archival Thresholds

| Setting | Default | Description |
|---------|---------|-------------|
| **Stale after (days)** | 180 | Files not modified in this many days are flagged "Stale." |
| **Very stale after (days)** | 365 | Files not modified in this many days are flagged "Very stale." |

### Performance

| Setting | Default | Description |
|---------|---------|-------------|
| **Concurrent API requests** | 6 | How many SharePoint API requests run in parallel during scans and folder loads (1–15). SharePoint's throttling threshold is dynamic, not a fixed number Microsoft publishes — the app retries automatically on throttling (HTTP 429/503/406) with an escalating backoff, but very high values can still net out slower than a moderate one. |

If you see scans getting *slower* rather than faster as you raise this, that's throttling — turn it back down rather than waiting it out.

### Default View on Load

The Settings page also shows step-by-step instructions for changing which screen the web part opens on by default — see [Web Part Configuration](#web-part-configuration) below for the full walkthrough.

---

## Web Part Configuration

Site administrators can configure the web part's default behavior through the SharePoint property pane.

### Setting a Default View

By default, the web part opens on **Home**, letting the user choose. You can change this so it opens directly on **Tree View**, **List View**, or **Storage Report** instead — useful if the web part is placed on a page dedicated to one specific tool, such as periodic reporting.

**To change the default view:**

1. Navigate to the SharePoint page where the web part is installed.
2. Put the page into **Edit** mode.
3. Click the web part, then click its **pencil (edit)** icon.
4. In the property pane, under **General**, use the **Default view on open** dropdown to choose **Home**, **Tree View**, **List View**, or **Storage Report**.
5. **Republish** the page to save the change.

---

## Language Support

The web part's interface — buttons, column headers, tooltips, warning messages, and the Excel/CSV export column headers — is available in **29 languages**: English plus Arabic, Chinese (Simplified and Traditional), Czech, Danish, Dutch, Finnish, French, German, Greek, Hebrew, Hindi, Hungarian, Indonesian, Italian, Japanese, Korean, Norwegian, Polish, Portuguese (Brazil and Portugal), Romanian, Russian, Spanish, Swedish, Thai, Turkish, Ukrainian, and Vietnamese.

The language shown is picked up automatically from each user's own SharePoint UI language setting — there's nothing to configure, and different users on the same page can each see the tool in their own language. If a user's language isn't one of the 29 supported, the tool falls back to English.

---

## Security & Privacy

### How It Works

Smart Storage Analyzer runs entirely inside your browser as a SharePoint web part. It makes direct calls to the **SharePoint REST API** using your signed-in credentials — the same API SharePoint itself uses.

### Key Security Properties

| Property | Detail |
|----------|--------|
| **No elevated permissions** | The tool uses only your existing access rights. It cannot see anything you couldn't already see. |
| **Read-only** | The tool never creates, modifies, moves, archives, or deletes any SharePoint content. It only reads and reports. |
| **No external services** | All data stays within your Microsoft 365 tenant. Nothing is sent to any external server or third-party service. |
| **Local-only history** | Saved Storage Report scans are stored in your browser's IndexedDB, not on any server. Clearing browser data removes them. |
| **Standard authentication** | Authentication is handled entirely by SharePoint and Microsoft 365. The web part never handles passwords or tokens directly. |

### What the Tool Can See

The tool can only access sites, libraries, folders, and files that **your account** already has permission to view.

---

## Frequently Asked Questions

**Q: Do I need any special permissions to use this tool?**
A: Yes — you must be a **Site Owner** (or hold the Manage Web / Manage Permissions right). Storage totals rely on the same right as classic Site Settings → Storage Metrics.

---

**Q: Will using this tool change, move, or delete anything?**
A: No. The tool is entirely read-only. It reports and helps you browse storage; it never modifies SharePoint content or settings.

---

**Q: What does "Version History Size" mean, and is it counted separately from Current File Size?**
A: Yes, it's separate. SharePoint keeps older versions of a file every time it's edited, and those older versions take up real storage on top of the file's current content. Version History Size is that extra amount — it's additive to Current File Size, not included in it. (Current File Size plus Version History Size together is the Total Storage Size.) Tree View and List View always show it — it costs nothing extra there, so there's no checkbox for it. The Storage Report has its own **Include Version History Size** checkbox, checked by default; on most libraries it's free, but on lists that don't report it in bulk the scan measures it per file, and says so while it works, so you can uncheck it there for a faster scan if you don't need the number.

---

**Q: Why does loading a folder with many subfolders take a moment?**
A: The first time you open a library, it's read in full so every folder's exact size can be computed at once. After that, every folder inside it opens instantly from memory — but that memory is per browser tab, so reloading the page (or reopening the web part later) starts over. Lowering **Concurrent API requests** in Settings can help if you're seeing throttling; raising it can speed up first-time loads on fast tenants.

---

**Q: What's the difference between Tree View / List View and the Storage Report?**
A: Tree View and List View are for visual, interactive browsing of one library at a time — great for spotting what's big at a glance. The Storage Report is for a complete, exportable, and comparable record of every file across a whole site (and optionally its subsites), classified by staleness.

---

**Q: How is "stale" determined?**
A: By last-modified date only, compared against the two thresholds you can configure in Settings (default: 180 days for Stale, 365 for Very stale). SharePoint doesn't expose a reliable last-*accessed* signal at scale, so last-modified is the most practical proxy.

---

**Q: Can I compare two scans to see what changed?**
A: Yes. In the Storage Report, check the boxes next to any two saved scans in **Scan history** to see a comparison: size change, new archival candidates, resolved items, and file-count change. If the two scans were run against different sites, the panel warns you before you compare.

---

**Q: A saved scan shows a "No file list" badge — what does that mean?**
A: Your browser's storage ran out of room for saved scans, so the tool freed space by removing that report's row-by-row file listing — always the *oldest* report affected, never the one you just ran. The scan's summary totals, badges, and its part in any comparison are all unaffected; only clicking **View** on that specific report won't show a file-by-file list. Delete an older report you no longer need to free up more room.

---

**Q: Can I stop a scan partway through?**
A: Yes — click **Cancel** while a Storage Report scan is running. You'll see whatever results were collected before you canceled, clearly marked as partial. A canceled scan isn't saved to Scan History.

---

**Q: Is my data secure when I use this tool?**
A: Yes. The tool talks only to your own SharePoint environment via the standard Microsoft 365 REST API. No data is sent anywhere else. See [Security & Privacy](#security--privacy).

---

## Troubleshooting

### "Site Owner access required" banner instead of data

- Confirm you have Site Owner access (or the Manage Web / Manage Permissions right) on the site.
- Ask a site owner to grant access, or have them run the scan/export on your behalf.

### The Storage Report scan takes a long time

- Scan time scales with file count and, if enabled, the number of subsites. Try disabling **Include subsites**, **Include hidden/system libraries**, or **Include Version History Size** to narrow the scope, or lower **Concurrent API requests** if you're seeing throttling (HTTP 429) errors in the browser console.

### A scan or folder load pauses for a long stretch, then continues

- This is the tool deliberately waiting out SharePoint throttling. On large sites, SharePoint will ask clients to slow down (HTTP 429) and can request waits of a minute or more. When that happens, the tool pauses *all* of its requests for as long as SharePoint asks, automatically reduces how many requests it makes at once, and then speeds back up as things recover — so a long pause is it working correctly rather than hanging. Waiting is deliberately preferred over giving up, because the alternative is a report with gaps in it.
- If it happens constantly on your tenant, lower **Concurrent API requests** in Settings. Counter-intuitively, a lower value often finishes *faster* on a busy tenant, because it avoids triggering throttling in the first place.
- Browser console messages beginning `[SmartStorageAnalyzer] Throttled by SharePoint` confirm this is what's happening, and show the reduced concurrency being used.

### Tree View / List View says a folder "has no subfolders or files," but its size looked non-zero

- This means the folder's own file listing failed to load (a transient error or throttling) — an error banner should appear explaining what happened. If you don't see one, try reloading the folder; a genuinely empty folder never shows a non-zero size in its parent view in the first place.

### An error mentions "HTTP 406"

- This is SharePoint throttling, not a problem with a specific file or folder name — a 406 happens when SharePoint redirects an over-limit request to an HTML "please slow down" page instead of the JSON response the tool asked for. The tool treats it exactly like the more familiar HTTP 429: it pauses and automatically retries with backoff, the same as described [above](#a-scan-or-folder-load-pauses-for-a-long-stretch-then-continues). If it persists, lower **Concurrent API requests** in Settings rather than looking for anything wrong with the item itself.

### A scan finished with a warning that some folders or subsites were skipped

- This means part of the site couldn't be read — usually a permissions issue on a specific folder, or a subsite the signed-in user can't access. Click **Show details** on the warning banner to see exactly which URLs failed and why; **Copy to clipboard** to share that list with whoever needs to grant access.

### Export to Excel doesn't seem to do anything

- Try again — a transient network issue loading the export component can occasionally cause a single failed attempt. If it keeps failing, check the browser console for an error message, or try **Export CSV** instead, which has no external dependency.

### The web part shows no data at all in local development

- The local workbench (`localhost:4321`) does not have SharePoint REST API access. Use the **hosted workbench** (your actual SharePoint site's `/_layouts/15/workbench.aspx`) during development instead.

---

*Smart Storage Analyzer is a browser-based utility that runs within your Microsoft 365 environment. It does not store, transmit, or log any data outside of your browser session.*
