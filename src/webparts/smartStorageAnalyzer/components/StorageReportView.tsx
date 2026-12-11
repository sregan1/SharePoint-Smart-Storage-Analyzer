import * as React from 'react';
import {
  Button,
  Checkbox,
  Dropdown,
  Input,
  Option,
  Title3,
  Body1,
  Text,
  Badge,
  ProgressBar,
  MessageBar,
  MessageBarBody,
  Divider,
  Spinner,
  makeStyles,
  tokens,
} from '@fluentui/react-components';
import {
  ArrowLeft24Regular,
  DocumentArrowDown24Regular,
  History24Regular,
  Delete24Regular,
  Document24Regular,
  ArrowUpload24Regular,
  Link24Regular,
  Bookmark24Regular,
} from '@fluentui/react-icons';

import { StorageAnalyzerService } from '../services/StorageAnalyzerService';
import { ExcelExportService } from '../services/ExcelExportService';
import { ReportHistoryService } from '../services/ReportHistoryService';
import {
  FileEntry, LibraryInfo, ReportDiff, ScanProgress, StorageReportSummary, StoredReport,
  StoredReportMeta,
} from '../models/models';
import { StorageTable, StorageTableColumn } from './shared/StorageTable';
import { TierLegend } from './shared/Treemap';
import { formatBytes, formatAge, formatDuration, formatElapsed } from './shared/formatBytes';
import { tierColor, tierLabel } from './shared/tierBadge';
import { useIncludeVersionHistory } from './shared/useIncludeVersionHistory';
import { InfoTip } from './shared/InfoTip';
import { diffReports } from '../utils/reportDiff';
import {
  EMPTY_FILTER, FilterPreset, ReportFilter, applyFilter, buildShareLink, isFilterActive, loadPresets, savePresets,
} from '../utils/reportFilters';
import { ReportInsights } from './shared/ReportInsights';
import { TrendChart, TrendPoint } from './shared/TrendChart';
import { isVersionHistoryIncomplete, usedVersionStrategy } from '../utils/versionCompleteness';
import * as strings from 'SmartStorageAnalyzerWebPartStrings';
import { formatString } from './localeUtils';

const useStyles = makeStyles({
  root: {
    padding: tokens.spacingVerticalL,
    maxWidth: '1100px',
    margin: '0 auto',
    minHeight: '500px',
  },
  header: {
    display: 'flex',
    alignItems: 'center',
    gap: tokens.spacingHorizontalM,
    marginBottom: tokens.spacingVerticalL,
  },
  row: {
    display: 'flex',
    alignItems: 'center',
    gap: tokens.spacingHorizontalM,
    flexWrap: 'wrap',
    marginBottom: tokens.spacingVerticalM,
  },
  summaryGrid: {
    display: 'grid',
    gridTemplateColumns: 'repeat(auto-fit, minmax(140px, 1fr))',
    gap: tokens.spacingHorizontalM,
    marginBottom: tokens.spacingVerticalL,
  },
  sizeGroup: {
    display: 'flex',
    alignItems: 'stretch',
    gap: tokens.spacingHorizontalS,
    flexWrap: 'wrap',
    marginBottom: tokens.spacingVerticalL,
  },
  statTile: {
    padding: tokens.spacingVerticalM,
    background: tokens.colorNeutralBackground2,
    borderRadius: tokens.borderRadiusMedium,
  },
  // The aggregate figure — bolder background/border than its two addends so
  // it visually reads as "the sum of those", not just another tile in the row.
  totalTile: {
    padding: tokens.spacingVerticalM,
    background: tokens.colorBrandBackground2,
    border: `1px solid ${tokens.colorBrandStroke2}`,
    borderRadius: tokens.borderRadiusMedium,
    flex: '1 1 140px',
  },
  sizeTile: {
    flex: '1 1 140px',
  },
  historyRow: {
    display: 'flex',
    alignItems: 'center',
    gap: tokens.spacingHorizontalS,
    padding: `${tokens.spacingVerticalXS} 0`,
  },
});

const reportHistory = new ReportHistoryService();

// What a stage is actually doing, for the status block's info hover. Detail that
// is diagnostic rather than at-a-glance belongs here, not on screen — this
// display has twice grown into a wall of text by explaining itself inline.
//
// Block-level JSX rather than a string, because Fluent renders tooltip content as
// HTML: "\n\n" collapses to a single space and the whole thing arrives as one
// dense paragraph.
const STAGE_NOTES: Record<ScanProgress['stage'], string> = {
  'discovering': strings.Report_Stage_Discovering,
  'items': strings.Report_Stage_Items,
  'version-probe': strings.Report_Stage_VersionProbe,
  'version-bulk': strings.Report_Stage_VersionBulk,
  'version-validate': strings.Report_Stage_VersionValidate,
  'version-per-file': strings.Report_Stage_VersionPerFile,
};

const ScanStatusTooltip: React.FC<{
  progress: ScanProgress;
  requestCount: number;
}> = ({ progress, requestCount }) => (
  <div style={{ maxWidth: '340px', display: 'grid', gap: tokens.spacingVerticalS }}>
    <div>{STAGE_NOTES[progress.stage]}</div>
    <div>
      {/* The liveness number. It is the only counter that moves during a stage
          with no denominator, so it is what proves the scan isn't hung. */}
      {formatString(strings.Report_Tooltip_RequestsSoFar, { count: requestCount.toLocaleString() })}
      {progress.itemsFetched != null && (
        <>
          <br />
          {formatString(strings.Report_Tooltip_ItemsRead, { count: progress.itemsFetched.toLocaleString() })}
          {progress.totalItemsHint ? formatString(strings.Report_Tooltip_ItemsReadOfExpected, { total: progress.totalItemsHint.toLocaleString() }) : ''}
        </>
      )}
      <br />
      {formatString(strings.Report_Tooltip_FilesAdded, { scanned: progress.scanned.toLocaleString(), total: progress.filesSeen.toLocaleString() })}
    </div>
    {(progress.skippedVersions > 0 || progress.unmeasuredVersions > 0) && (
      <div>
        {progress.skippedVersions > 0 && (
          <>{formatString(strings.Report_Tooltip_VersionLookupsFailed, { count: progress.skippedVersions.toLocaleString() })}<br /></>
        )}
        {progress.unmeasuredVersions > 0 && (
          <>{formatString(strings.Report_Tooltip_FilesLeftUnmeasured, { count: progress.unmeasuredVersions.toLocaleString() })}</>
        )}
      </div>
    )}
  </div>
);

// There was a MAX_STORED_ENTRIES row cap here, which filtered Active-tier rows
// out of any report over 50,000 files. It was solving the wrong problem: the
// pressure came from ReportHistoryService.getAll() loading every saved report's
// entire listing just to render the history list, not from disk. Now that
// listings are stored separately and loaded on demand, saved reports are
// complete — and the cap being a tier FILTER rather than a slice meant it
// dropped 12% of a real 184,860-row report while saving almost nothing.

// Site-relative path, used to tell scans from different (sub)sites apart in
// the shared IndexedDB history — falls back to the raw string if it isn't a
// parseable absolute URL.
function siteLabel(url: string): string {
  try {
    const path = new URL(url).pathname.replace(/\/+$/, '');
    return path || '/';
  } catch {
    return url;
  }
}

export interface StorageReportViewProps {
  sp: StorageAnalyzerService;
  excel: ExcelExportService;
  siteUrl: string;
  includeSubsites: boolean;
  includeHidden: boolean;
  staleDays: number;
  veryStaleDays: number;
  onBack: () => void;
  // Lets the app shell know a scan is running, so it can warn before the user
  // navigates away (which cancels it) and show an indicator.
  onScanActiveChange?: (active: boolean) => void;
  // From a shared link: the filter to apply, and permission to open the
  // newest saved scan of this site automatically.
  initialFilter?: ReportFilter;
  autoLoadLatest?: boolean;
}

export const StorageReportView: React.FC<StorageReportViewProps> = ({
  sp, excel, siteUrl, includeSubsites, includeHidden, staleDays, veryStaleDays, onBack,
  onScanActiveChange, initialFilter, autoLoadLatest,
}) => {
  const styles = useStyles();

  const [subsites, setSubsites] = React.useState(includeSubsites);
  const [hidden, setHidden] = React.useState(includeHidden);
  // On by default — see useIncludeVersionHistory. Unlike Tree View/List
  // View (which always shows version history at no extra cost), this
  // checkbox gates real extra measurement work on some libraries, so it's
  // adjustable here; on by default because Version History Size is what
  // makes Total Storage Size the true storage number.
  const [includeVersions, setIncludeVersions] = useIncludeVersionHistory();
  // Pulled off the client on the scan ticker rather than pushed through
  // ScanProgress: both are properties of the API client, not of the scan, and
  // ExplorerView already surfaces throttling this way.
  const [throttleWait, setThrottleWait] = React.useState(0);
  const [requestCount, setRequestCount] = React.useState(0);
  const [scanning, setScanning] = React.useState(false);
  const [cancelRequested, setCancelRequested] = React.useState(false);
  const [canceledNotice, setCanceledNotice] = React.useState(false);
  const [progress, setProgress] = React.useState<ScanProgress | null>(null);
  const [elapsed, setElapsed] = React.useState(0);
  const [entries, setEntries] = React.useState<FileEntry[]>([]);
  const [summary, setSummary] = React.useState<StorageReportSummary | null>(null);
  const [error, setError] = React.useState('');
  const [warning, setWarning] = React.useState('');
  const [filter, setFilter] = React.useState<ReportFilter>(initialFilter ?? EMPTY_FILTER);
  const [presets, setPresets] = React.useState<FilterPreset[]>(() => loadPresets());
  const [presetName, setPresetName] = React.useState<string | null>(null);
  const [filterNotice, setFilterNotice] = React.useState('');
  const [showInsights, setShowInsights] = React.useState(false);
  const [trendMetric, setTrendMetric] = React.useState<'total' | 'current' | 'versions' | 'stale'>('total');
  // Save to SharePoint
  const [saveOpen, setSaveOpen] = React.useState(false);
  const [saveLibraries, setSaveLibraries] = React.useState<LibraryInfo[]>([]);
  const [saveLibraryUrl, setSaveLibraryUrl] = React.useState('');
  const [saveBusy, setSaveBusy] = React.useState(false);
  const [saveNotice, setSaveNotice] = React.useState<{ intent: 'success' | 'error'; text: string } | null>(null);
  const [showSkippedDetails, setShowSkippedDetails] = React.useState(false);

  // The report currently on screen, when it was loaded from history rather
  // than just produced by a live scan — null means "the results below are
  // from the scan just run with the current Settings thresholds". Needed so
  // the legend/labels reflect the thresholds THAT report was classified
  // with (StoredReport.options), not whatever Settings currently holds.
  const [viewedReport, setViewedReport] = React.useState<StoredReportMeta | null>(null);

  // Summaries only. The file listings live in a separate store and are fetched
  // on demand — loading all of them here is what previously forced saved reports
  // to be trimmed.
  const [history, setHistory] = React.useState<StoredReportMeta[]>([]);
  const [compareIds, setCompareIds] = React.useState<string[]>([]);
  const [showAllSites, setShowAllSites] = React.useState(false);
  // Deleting a saved scan can't be undone, so it takes a second click.
  const [confirmDeleteId, setConfirmDeleteId] = React.useState<string | null>(null);

  // Which history entry's View was just clicked, and which export is running —
  // purely so the button can show a spinner immediately. Both View (setting
  // entries into a many-thousand-row table) and Export (building a workbook or
  // CSV in memory) are synchronous, CPU-bound work on the main thread once
  // started; without a state flip BEFORE that work begins, the click has no
  // visible effect until it's all done, which is what reads as unresponsive on
  // a large report. See handleView/handleExportExcel/handleExportCsv for how
  // the flag is given a chance to paint before the heavy work starts.
  const [pendingViewId, setPendingViewId] = React.useState<string | null>(null);
  const [excelExporting, setExcelExporting] = React.useState(false);
  const [csvExporting, setCsvExporting] = React.useState(false);

  const abortControllerRef = React.useRef<AbortController | null>(null);
  // Scrolled to by the header's "View Scan History" button.
  const historyRef = React.useRef<HTMLParagraphElement>(null);
  // Per-file counter fed by onEntry (fires potentially thousands of times
  // per scan) — flushed into `progress` state on the existing elapsed-timer
  // tick rather than on every file, so a single-library scan shows live
  // movement without re-rendering per file.
  const scannedRef = React.useRef(0);

  // Leaving the screen mid-scan (Back, or the Settings gear) used to leave the
  // whole-site walk running unseen — still spending the tenant's request
  // budget and writing state into an unmounted component. Unmount cancels it.
  const mountedRef = React.useRef(true);
  const scanActiveCbRef = React.useRef(onScanActiveChange);
  scanActiveCbRef.current = onScanActiveChange;
  React.useEffect(() => () => {
    mountedRef.current = false;
    abortControllerRef.current?.abort();
    scanActiveCbRef.current?.(false);
  }, []);
  React.useEffect(() => { scanActiveCbRef.current?.(scanning); }, [scanning]);

  const handleBack = (): void => {
    if (scanning && !window.confirm(strings.App_ConfirmLeaveScan)) return;
    onBack();
  };

  const loadHistory = React.useCallback((): void => {
    reportHistory.getAll().then(setHistory).catch(() => setHistory([]));
  }, []);

  React.useEffect(() => { loadHistory(); }, [loadHistory]);

  const handleScan = async (): Promise<void> => {
    setScanning(true);
    setCancelRequested(false);
    setCanceledNotice(false);
    setError('');
    setWarning('');
    setViewedReport(null);
    setEntries([]);
    setSummary(null);
    setShowSkippedDetails(false);
    setElapsed(0);
    scannedRef.current = 0;
    setProgress({
      stage: 'discovering',
      stageLabel: strings.Report_InitialStageLabel,
      stageKey: 'start',
      libsDone: 0,
      libsTotal: 0,
      filesSeen: 0,
      scanned: 0,
      skippedVersions: 0,
      unmeasuredVersions: 0,
      skippedLibraries: 0,
    });
    const start = Date.now();
    // Also what keeps the display alive during a tenant-imposed pause: nothing
    // completes then, so no data-layer callback can fire, and it is this tick
    // plus sp.throttleRemainingSeconds that turns "frozen" into "waiting 44s".
    const timer = setInterval(() => {
      setElapsed((Date.now() - start) / 1000);
      setProgress((p) => (p ? { ...p, scanned: scannedRef.current } : p));
      setThrottleWait(sp.isThrottled ? sp.throttleRemainingSeconds : 0);
      setRequestCount(sp.requestCount);
    }, 500);

    const abortController = new AbortController();
    abortControllerRef.current = abortController;

    try {
      const result = await sp.scanSite(
        {
          siteUrl, includeSubsites: subsites, includeHidden: hidden, staleDays, veryStaleDays,
          scanConcurrency: sp.scanConcurrency, signal: abortController.signal,
          includeVersionHistory: includeVersions,
        },
        (p) => { scannedRef.current = p.scanned; if (mountedRef.current) setProgress(p); },
        () => { scannedRef.current++; },
      );
      if (!mountedRef.current) return;
      // A saved report opened mid-scan must not keep labeling these fresh
      // results as that saved report (its thresholds, site and version column).
      setViewedReport(null);
      setEntries(result.entries);
      setSummary(result.summary);

      if (result.canceled) {
        // Cooperative cancellation only stops the walk between queued
        // folders/libraries/sites, so entries collected up to that point are
        // real (if partial) — worth keeping on screen, just not worth
        // saving to history as if it were a complete scan.
        setCanceledNotice(true);
      } else {
        const stored: StoredReport = {
          id: `${Date.now()}`,
          timestamp: Date.now(),
          siteUrl,
          options: {
            includeSubsites: subsites, staleDays, veryStaleDays,
            includeVersionHistory: includeVersions,
          },
          summary: result.summary,
          // Every row. No filtering — see the note where MAX_STORED_ENTRIES used
          // to be.
          entries: result.entries,
          entryCount: result.entries.length,
        };
        try {
          const { listingSaved, quotaExceeded } = await reportHistory.add(stored);
          if (!mountedRef.current) return;
          if (!listingSaved) {
            // The numbers were saved; only the per-file listing didn't fit. Say
            // exactly that, because "could not be saved" would imply the whole
            // report was lost when the summary and every comparison still work.
            setWarning(quotaExceeded
              ? strings.Report_Warning_ListingNotSaved_Quota
              : strings.Report_Warning_ListingNotSaved_TooLarge);
          }
          loadHistory();
        } catch (err: any) {
          // The scan itself succeeded and its results are already on
          // screen — only the save to history failed. Reporting this as
          // "Scan failed" would be actively misleading.
          if (mountedRef.current) setWarning(formatString(strings.Report_Warning_ScanSavedFailed, { message: err?.message ?? String(err) }));
        }
      }
    } catch (err: any) {
      if (mountedRef.current) setError(formatString(strings.Report_Error_ScanFailed, { message: err?.message ?? String(err) }));
    } finally {
      clearInterval(timer);
      abortControllerRef.current = null;
      if (mountedRef.current) {
        setScanning(false);
        setCancelRequested(false);
        setProgress(null);
      }
    }
  };

  const handleDelete = (id: string): void => {
    setConfirmDeleteId(null);
    reportHistory.delete(id)
      .then(() => {
        setCompareIds((prev) => prev.filter((x) => x !== id));
        loadHistory();
      })
      .catch((err: any) => setError(formatString(strings.Report_Error_DeleteFailed, { message: err?.message ?? String(err) })));
  };

  const handleCancel = (): void => {
    setCancelRequested(true);
    abortControllerRef.current?.abort();
  };

  // Double rAF: the first fires after the browser has accepted the current
  // frame's updates, the second after it has actually painted them — so the
  // spinner set just before calling this is guaranteed on screen before the
  // synchronous, CPU-bound work in `fn` starts blocking the main thread.
  // (A single rAF, or setTimeout, is not reliably late enough in every
  // browser to guarantee the intervening paint happened first.)
  const afterPaint = (fn: () => void): void => {
    requestAnimationFrame(() => requestAnimationFrame(fn));
  };

  const filteredEntries = React.useMemo(() => applyFilter(entries, filter), [entries, filter]);
  const libraryNames = React.useMemo(
    () => Array.from(new Set(entries.map((e) => e.libraryTitle))).sort(),
    [entries],
  );
  const patchFilter = (patch: Partial<ReportFilter>): void => setFilter((f) => ({ ...f, ...patch }));

  const handleSavePreset = (): void => {
    const name = (presetName ?? '').trim();
    if (!name) return;
    const next = [...presets.filter((p) => p.name !== name), { name, filter }];
    setPresets(next);
    savePresets(next);
    setPresetName(null);
  };
  const handleDeletePreset = (name: string): void => {
    const next = presets.filter((p) => p.name !== name);
    setPresets(next);
    savePresets(next);
  };
  const handleCopyLink = (): void => {
    const link = buildShareLink(filter);
    (navigator.clipboard?.writeText(link) ?? Promise.reject(new Error('no clipboard')))
      .then(() => setFilterNotice(strings.Report_Filter_LinkCopied))
      .catch(() => setFilterNotice(strings.Report_Filter_LinkFailed));
  };

  const openSavePanel = (): void => {
    setSaveNotice(null);
    setSaveOpen(true);
    if (saveLibraries.length > 0) return;
    sp.getLibraries(siteUrl, false)
      .then((libs) => {
        const usable = libs.filter((l) => !l.isRecycleBin && l.baseTemplate === 101);
        setSaveLibraries(usable);
        setSaveLibraryUrl((cur) => cur || usable[0]?.serverRelativeUrl || '');
      })
      .catch((err: any) => setSaveNotice({
        intent: 'error',
        text: formatString(strings.Report_SaveLibrariesFailed, { message: err?.message ?? String(err) }),
      }));
  };
  const handleSaveToSharePoint = async (): Promise<void> => {
    const library = saveLibraries.find((l) => l.serverRelativeUrl === saveLibraryUrl);
    if (!summary || !library || saveBusy) return;
    setSaveBusy(true);
    setSaveNotice(null);
    try {
      const { blob, fileName } = await excel.buildWorkbook(filteredEntries, summary, effectiveSiteUrl);
      await sp.uploadFile(siteUrl, library.serverRelativeUrl, fileName, blob);
      if (!mountedRef.current) return;
      setSaveNotice({ intent: 'success', text: formatString(strings.Report_SaveSuccess, { fileName, library: library.title }) });
      setSaveOpen(false);
    } catch (err: any) {
      if (mountedRef.current) {
        setSaveNotice({ intent: 'error', text: formatString(strings.Report_SaveFailed, { message: err?.message ?? String(err) }) });
      }
    } finally {
      if (mountedRef.current) setSaveBusy(false);
    }
  };

  // Excel export lazy-loads a lib chunk (exceljs) and writes a workbook, so
  // unlike CSV it has real ways to fail (chunk fetch, out-of-memory on a
  // huge report). Left un-caught, a failure here was an invisible unhandled
  // promise rejection — the button just did nothing with no way to tell why.
  const handleExportExcel = (): void => {
    if (!summary || excelExporting) return;
    setError('');
    setExcelExporting(true);
    afterPaint(() => {
      excel.export(filteredEntries, summary, effectiveSiteUrl)
        .catch((err: any) => setError(formatString(strings.Report_Error_ExcelExportFailed, { message: err?.message ?? String(err) })))
        .finally(() => setExcelExporting(false));
    });
  };

  const handleExportCsv = (): void => {
    if (csvExporting) return;
    setError('');
    setCsvExporting(true);
    afterPaint(() => {
      try {
        excel.exportCsv(filteredEntries, !!summary?.versionHistoryIncluded, effectiveSiteUrl);
      } catch (err: any) {
        setError(formatString(strings.Report_Error_CsvExportFailed, { message: err?.message ?? String(err) }));
      } finally {
        setCsvExporting(false);
      }
    });
  };

  // A report loaded from history shows/hides the version column based on how
  // THAT scan was run, independent of the current (possibly different)
  // checkbox state — mirrors effectiveStaleDays/effectiveVeryStaleDays below.
  // A live scan's results follow what that scan measured, not the checkbox —
  // toggling it after a scan finishes must not add a column of "—" (or hide
  // real data) while the tiles and exports still reflect the scan.
  const effectiveVersionHistoryIncluded = viewedReport
    ? !!viewedReport.options.includeVersionHistory
    : (summary ? !!summary.versionHistoryIncluded : includeVersions);

  const columns: StorageTableColumn<FileEntry>[] = [
    { key: 'library', header: strings.Report_Col_Library, sortValue: (e) => e.libraryTitle, render: (e) => <span>{e.libraryTitle}</span> },
    {
      key: 'name',
      header: strings.Report_Col_Name,
      sortValue: (e) => e.name,
      render: (e) => (
        <span style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
          <Document24Regular style={{ fontSize: '14px', flexShrink: 0 }} />
          <span title={e.serverRelativeUrl}>{e.name}</span>
        </span>
      ),
    },
    { key: 'size', header: strings.Report_Col_CurrentFileSize, align: 'right', sortValue: (e) => e.sizeBytes, render: (e) => <span>{formatBytes(e.sizeBytes)}</span> },
    ...(effectiveVersionHistoryIncluded ? [{
      key: 'versionSize',
      header: strings.Report_Col_VersionHistorySize,
      align: 'right' as const,
      sortValue: (e: FileEntry) => e.versionSizeBytes ?? -1,
      render: (e: FileEntry) => <span>{e.versionSizeBytes !== undefined ? formatBytes(e.versionSizeBytes) : '—'}</span>,
    }, {
      key: 'versionCount',
      header: strings.Report_Col_VersionCount,
      align: 'right' as const,
      sortValue: (e: FileEntry) => e.versionCount ?? -1,
      render: (e: FileEntry) => <span>{e.versionCount !== undefined ? e.versionCount : '—'}</span>,
    }] : []),
    {
      key: 'modified',
      header: strings.Report_Col_Modified,
      sortValue: (e) => e.timeLastModified,
      render: (e) => <span>{new Date(e.timeLastModified).toLocaleDateString()}{formatString(strings.Report_ModifiedAgo, { age: formatAge(e.ageDays) })}</span>,
    },
    { key: 'author', header: strings.Report_Col_Author, sortValue: (e) => e.authorDisplayName ?? '', render: (e) => <span>{e.authorDisplayName ?? '—'}</span> },
    {
      key: 'tier',
      header: strings.Report_Col_Status,
      sortValue: (e) => e.ageDays,
      render: (e) => (
        <span style={{ display: 'flex', alignItems: 'center', gap: '4px' }}>
          <span style={{ width: '8px', height: '8px', borderRadius: '50%', background: tierColor(e.tier), flexShrink: 0 }} />
          <span>{tierLabel(e.tier)}</span>
        </span>
      ),
    },
  ];

  const toggleCompare = (id: string): void => {
    setCompareIds((prev) => {
      if (prev.indexOf(id) !== -1) return prev.filter((x) => x !== id);
      if (prev.length >= 2) return [prev[1], id];
      return [...prev, id];
    });
  };

  // Was a useMemo, but the stale-path half of a diff needs both reports' file
  // listings, which are now fetched. An effect rather than a memo, keyed on the
  // two ids only — the previous memo depended on `history`, whose identity
  // changes on every reload, so it recomputed far more often than the selection
  // actually changed.
  const [comparison, setComparison] = React.useState<
    { diff: ReportDiff; crossSite: boolean; listingMissing: boolean } | null
  >(null);
  const [comparing, setComparing] = React.useState(false);
  const compareKey = compareIds.join('|');

  // History is read through a ref so a reload of the list (after a scan or a
  // delete) doesn't re-fetch both full listings; only a change of selection does.
  const historyRef2 = React.useRef(history);
  historyRef2.current = history;
  React.useEffect(() => {
    if (compareIds.length !== 2) { setComparison(null); return; }
    const a = historyRef2.current.find((h) => h.id === compareIds[0]);
    const b = historyRef2.current.find((h) => h.id === compareIds[1]);
    if (!a || !b) { setComparison(null); return; }
    const [older, newer] = a.timestamp <= b.timestamp ? [a, b] : [b, a];

    // Guards against a slow load landing after the selection has moved on.
    let canceled = false;
    setComparing(true);
    Promise.all([reportHistory.getEntries(older.id), reportHistory.getEntries(newer.id)])
      .then(([olderEntries, newerEntries]) => {
        if (canceled) return;
        setComparison({
          diff: diffReports(older, newer, olderEntries, newerEntries),
          crossSite: a.siteUrl !== b.siteUrl,
          listingMissing: !olderEntries || !newerEntries,
        });
      })
      .catch(() => {
        if (!canceled) setComparison(null);
      })
      .finally(() => {
        if (!canceled) setComparing(false);
      });
    return () => { canceled = true; };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [compareKey]);

  // IndexedDB is per-origin, so every site's/subsite's reports land in the
  // same store — filtered to the current site by default so a diff or the
  // history list doesn't casually mix unrelated sites, with an explicit
  // opt-in to see the rest.
  const currentSiteHistory = React.useMemo(
    () => history.filter((h) => h.siteUrl === siteUrl),
    [history, siteUrl],
  );
  const visibleHistory = showAllSites ? history : currentSiteHistory;
  const otherSiteCount = history.length - currentSiteHistory.length;

  const effectiveStaleDays = viewedReport?.options.staleDays ?? staleDays;
  const effectiveVeryStaleDays = viewedReport?.options.veryStaleDays ?? veryStaleDays;
  // A viewed report can be from a DIFFERENT site (the cross-site history
  // toggle) — exports must reflect that report's own site, not whatever site
  // the page happens to be on right now, same reasoning as the thresholds
  // above. Used for both the export filename and the Summary sheet's own
  // "Site URL" row (see excel.export's siteUrl param).
  const effectiveSiteUrl = viewedReport?.siteUrl ?? siteUrl;

  // ── Stage-scoped progress + ETA ─────────────────────────────────────────
  // Every stage measures a DIFFERENT unit (items, pages, files) and must never
  // share a rate window with another. The rule for both the bar and the ETA is
  // the same: use a denominator the producer still stands behind, or show
  // nothing at all.
  //
  // The start time is compared DURING RENDER, not in an effect. An effect
  // commits after the render that already read the ref, so the first frame of a
  // new stage projected the new stage's counter against the old stage's start —
  // and with the previous initial value of 0 that meant dividing by ~1.75e9
  // seconds, which could render an ETA in five figures of hours. Writing a ref
  // during render is safe here: it isn't state, nothing else reads it this pass,
  // and re-running the comparison for the same key is idempotent.
  const stageStartRef = React.useRef(Date.now());
  const stageKeyRef = React.useRef('');
  if (progress && progress.stageKey !== stageKeyRef.current) {
    stageKeyRef.current = progress.stageKey;
    stageStartRef.current = Date.now();
  }

  const throttled = throttleWait > 0;

  // Determinate fraction for the bar, in whatever unit the current stage
  // measures. Undefined leaves it indeterminate, which is the honest rendering
  // when there is no denominator worth trusting.
  //
  // No Math.min clamp, and no libsDone/libsTotal fallback: the clamp is what
  // pegged the bar at 100% while work continued, and the fallback jumped
  // BACKWARDS whenever a library moved from its items sweep into version work
  // (libsDone hasn't moved, but the new stage restarts from zero).
  const progressValue = React.useMemo(() => {
    if (!progress) return undefined;
    const { stageDone, stageTotal } = progress;
    if (stageTotal == null || stageTotal <= 0) return undefined;
    if (stageDone == null || stageDone > stageTotal) return undefined;
    return stageDone / stageTotal;
  }, [progress]);

  const etaSeconds = React.useMemo(() => {
    if (!progress) return null;
    const { stageDone, stageTotal } = progress;
    if (stageTotal == null || stageDone == null) return null;
    // While the tenant holds the gate, the rate measures a PAUSE, not
    // throughput. The status line already says "paused"; a decaying estimate
    // beside it would be two lies for the price of one.
    if (throttled) return null;
    const remaining = stageTotal - stageDone;
    // NOT Math.max(0, …). That clamp is exactly why the line read
    // "~0s remaining" for eleven minutes: a stale estimate gets reached and then
    // exceeded, the subtraction goes negative, the clamp turns it into a
    // confident zero, and the render guard happily prints it. A spent
    // denominator means NO estimate.
    if (remaining <= 0) return null;
    const stageElapsed = (Date.now() - stageStartRef.current) / 1000;
    // 5s rather than 3: on a throttled tenant 3 seconds is often less than a
    // single round trip, so the first sample is pure fixed overhead.
    if (stageElapsed < 5 || stageDone <= 0) return null;
    return remaining / (stageDone / stageElapsed);
    // `elapsed` ticks every 500ms and is what makes this re-run.
  }, [progress, elapsed, throttled]);

  const versionIncomplete = summary ? isVersionHistoryIncomplete(summary) : false;

  const partialWarnings: string[] = [];
  if (summary) {
    const skippedFolders = summary.skippedFolders ?? 0;
    const skippedSites = summary.skippedSites ?? 0;
    if (skippedFolders > 0) {
      partialWarnings.push(formatString(skippedFolders === 1 ? strings.Report_PartialWarning_SkippedFolders_Singular : strings.Report_PartialWarning_SkippedFolders_Plural, { count: skippedFolders }));
    }
    if (skippedSites > 0) {
      partialWarnings.push(formatString(skippedSites === 1 ? strings.Report_PartialWarning_SkippedSites_Singular : strings.Report_PartialWarning_SkippedSites_Plural, { count: skippedSites }));
    }
    // Version-history gaps, reported as TWO separate conditions because they
    // have two different remedies. Without this, a run that hit either one
    // would silently show 0 B / "—" for the affected files with no indication
    // anything went wrong — indistinguishable from "these files genuinely have
    // no version history".
    const skippedVersions = summary.skippedVersions ?? 0;
    const unmeasuredVersions = summary.unmeasuredVersions ?? 0;
    if (summary.versionHistoryIncluded && skippedVersions > 0) {
      // Attempted and failed — retrying, or lowering concurrency, may fix it.
      partialWarnings.push(
        formatString(skippedVersions === 1 ? strings.Report_PartialWarning_SkippedVersions_Singular : strings.Report_PartialWarning_SkippedVersions_Plural, { count: skippedVersions.toLocaleString() }),
      );
    }
    if (summary.versionHistoryIncluded && unmeasuredVersions > 0) {
      // Never attempted. Retrying changes nothing, so the message must not
      // suggest it — except for a report saved by a build that HAD a Quick mode,
      // where re-running genuinely is the fix. That is the one thing the legacy
      // versionScanMode field is still read for.
      partialWarnings.push(
        formatString(unmeasuredVersions === 1 ? strings.Report_PartialWarning_UnmeasuredVersions_Singular : strings.Report_PartialWarning_UnmeasuredVersions_Plural, { count: unmeasuredVersions.toLocaleString() })
        + (summary.versionScanMode === 'quick'
          ? strings.Report_PartialWarning_UnmeasuredVersions_QuickModeSuffix
          : strings.Report_PartialWarning_UnmeasuredVersions_DefaultSuffix),
      );
    }
  }

  // Trend over this site's saved scans, oldest first. One metric at a time on
  // one axis. A scan only counts for a metric it actually measured: version
  // history is absent from scans run without it.
  const trendMetricLabel = trendMetric === 'current' ? strings.Report_Trend_Metric_Current
    : trendMetric === 'versions' ? strings.Report_Trend_Metric_Versions
      : trendMetric === 'stale' ? strings.Report_Trend_Metric_Stale
        : strings.Report_Trend_Metric_Total;
  const trendPoints: TrendPoint[] = React.useMemo(() => {
    const out: TrendPoint[] = [];
    for (const h of currentSiteHistory.slice().reverse()) {
      const s = h.summary;
      if ((trendMetric === 'versions') && !s.versionHistoryIncluded) continue;
      const value = trendMetric === 'current' ? s.totalSizeBytes
        : trendMetric === 'versions' ? (s.totalVersionSizeBytes ?? 0)
          : trendMetric === 'stale' ? s.staleSizeBytes + s.veryStaleSizeBytes
            : s.totalSizeBytes + (s.versionHistoryIncluded ? (s.totalVersionSizeBytes ?? 0) : 0);
      out.push({ t: h.timestamp, value });
    }
    return out;
  }, [currentSiteHistory, trendMetric]);

  const viewReport = async (h: StoredReportMeta): Promise<void> => {
    if (pendingViewId) return;
    setPendingViewId(h.id);
    setError('');
    setWarning('');
    setCanceledNotice(false);
    setShowSkippedDetails(false);

    // The listing is no longer carried with the metadata, so it has to be read
    // now. The spinner is already showing because pendingViewId was set above.
    let loaded: FileEntry[] | null = null;
    try {
      loaded = await reportHistory.getEntries(h.id);
    } catch (err: any) {
      setError(formatString(strings.Report_Error_LoadListingFailed, { message: err?.message ?? String(err) }));
      setPendingViewId(null);
      return;
    }

    // setEntries below hands a many-thousand-row array to StorageTable, which
    // renders one real <tr> per row (no virtualization) and sorts the full
    // array up front — on a large report that's real, synchronous work on
    // the main thread. Deferred past a paint so the spinner is actually visible
    // first, rather than the click looking dead until the re-render finishes.
    afterPaint(() => {
      setViewedReport(h);
      setEntries(loaded ?? []);
      setSummary(h.summary);
      if (!loaded) {
        // Summary and comparisons are intact; only the per-file rows are gone.
        // Said plainly, because an empty table with no explanation reads as a bug.
        setWarning(strings.Report_Warning_ListingEvicted);
      }
      setPendingViewId(null);
    });
  };

  // From a shared link: open the newest saved scan of this site once, if any.
  const autoLoadedRef = React.useRef(false);
  React.useEffect(() => {
    if (!autoLoadLatest || autoLoadedRef.current || scanning) return;
    const newest = currentSiteHistory.find((h) => !h.listingEvicted);
    if (!newest) return;
    autoLoadedRef.current = true;
    void viewReport(newest);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [currentSiteHistory]);

  return (
    <div className={styles.root}>
      <div className={styles.header}>
        <Button appearance="subtle" icon={<ArrowLeft24Regular />} onClick={handleBack} aria-label={strings.Report_BackAria} />
        <Title3>{strings.Report_Title}</Title3>
        {/* Scan history can sit well below a large results table (up to 200
            rows, plus the size tiles and progress area above them) — this
            jumps straight to it instead of making the user scroll past all
            of that first. */}
        <Button
          appearance="subtle"
          size="small"
          icon={<History24Regular />}
          onClick={() => historyRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' })}
          style={{ marginLeft: 'auto' }}
        >
          {strings.Report_ViewHistoryButton}
        </Button>
      </div>

      {error && (
        <MessageBar intent="error" style={{ marginBottom: tokens.spacingVerticalM }}>
          <MessageBarBody>{error}</MessageBarBody>
        </MessageBar>
      )}
      {warning && (
        <MessageBar intent="warning" style={{ marginBottom: tokens.spacingVerticalM }}>
          <MessageBarBody>{warning}</MessageBarBody>
        </MessageBar>
      )}
      {saveNotice && (
        <MessageBar intent={saveNotice.intent} style={{ marginBottom: tokens.spacingVerticalM }}>
          <MessageBarBody>{saveNotice.text}</MessageBarBody>
        </MessageBar>
      )}
      {(canceledNotice || partialWarnings.length > 0) && (
        <MessageBar intent="warning" style={{ marginBottom: tokens.spacingVerticalM }}>
          <MessageBarBody>
            {canceledNotice && strings.Report_CanceledPrefix}
            {partialWarnings.length > 0 && formatString(strings.Report_PartialResultsPrefix, { details: partialWarnings.join('; ') })}
            {!!summary?.skippedFolderDetails?.length && (
              <>
                {' '}
                <Button
                  appearance="transparent"
                  size="small"
                  onClick={() => setShowSkippedDetails((v) => !v)}
                  style={{ padding: 0, minWidth: 'unset', height: 'auto', verticalAlign: 'baseline' }}
                >
                  {showSkippedDetails ? strings.Report_HideDetailsButton : strings.Report_ShowDetailsButton}
                </Button>
              </>
            )}
          </MessageBarBody>
        </MessageBar>
      )}

      {showSkippedDetails && !!summary?.skippedFolderDetails?.length && (
        <div className={styles.statTile} style={{ marginBottom: tokens.spacingVerticalM }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: tokens.spacingVerticalXS }}>
            <Text weight="semibold">
              {strings.Report_SkippedFoldersHeading}{(summary.skippedFolders ?? 0) > summary.skippedFolderDetails.length
                ? formatString(strings.Report_SkippedFoldersShowingFirst, { shown: summary.skippedFolderDetails.length, total: summary.skippedFolders })
                : ''}
            </Text>
            <Button
              size="small"
              appearance="secondary"
              onClick={() => {
                const text = summary.skippedFolderDetails!.map((d) => `${d.url}\t${d.error}`).join('\n');
                navigator.clipboard?.writeText(text).catch(() => { /* clipboard unavailable — ignore */ });
              }}
            >
              {strings.Report_CopyToClipboardButton}
            </Button>
          </div>
          <div style={{ maxHeight: '240px', overflowY: 'auto', fontSize: tokens.fontSizeBase200 }}>
            {summary.skippedFolderDetails.map((d, i) => (
              <div key={`${d.url}-${i}`} style={{ padding: `${tokens.spacingVerticalXS} 0`, borderBottom: `1px solid ${tokens.colorNeutralStroke2}` }}>
                <Text style={{ display: 'block', fontFamily: 'monospace' }} title={d.url}>{d.url}</Text>
                <Text style={{ display: 'block', color: tokens.colorNeutralForeground3 }}>{d.error}</Text>
              </div>
            ))}
          </div>
        </div>
      )}

      <div className={styles.row}>
        <Checkbox label={strings.Report_IncludeSubsitesLabel} checked={subsites} onChange={(_, d) => setSubsites(!!d.checked)} disabled={scanning} />
        <Checkbox label={strings.Report_IncludeHiddenLabel} checked={hidden} onChange={(_, d) => setHidden(!!d.checked)} disabled={scanning} />
        <Checkbox
          label={strings.Report_IncludeVersionsLabel}
          checked={includeVersions}
          onChange={(_, d) => setIncludeVersions(!!d.checked)}
          disabled={scanning}
        />
        <Button appearance="primary" onClick={handleScan} disabled={scanning}>
          {scanning ? strings.Report_ScanningButton : strings.Report_RunScanButton}
        </Button>
        {scanning && (
          <Button appearance="secondary" onClick={handleCancel} disabled={cancelRequested}>
            {cancelRequested ? strings.Report_CancelingButton : strings.Report_CancelButton}
          </Button>
        )}
      </div>
      {scanning && progress && (
        // Three fixed lines, deliberately. Line 1 is what/where, line 2 is the
        // stage's own progress, line 3 is scan-wide and always ticking. Anything
        // diagnostic lives behind the single info hover — this display has grown
        // into a wall of text twice by explaining itself inline instead.
        <div style={{ marginBottom: tokens.spacingVerticalL }}>
          <ProgressBar value={progressValue} />

          <Text style={{ display: 'block', marginTop: tokens.spacingVerticalXS }}>
            {progress.siteLabel ? `${siteLabel(progress.siteLabel)} · ` : ''}
            {progress.stageLabel}
            {/* Em dash reserved for the stage/target relation, so the hierarchy
                reads without being read. */}
            {progress.libraryTitle ? formatString(strings.Report_LibraryPrefix, { title: progress.libraryTitle }) : ''}
          </Text>

          {/* Line 2 is REPLACED, not appended to, while paused. During a
              tenant-imposed wait the stage detail is stale by definition, and
              showing both invites averaging two contradictory signals. */}
          <Text
            style={{
              display: 'block',
              fontSize: tokens.fontSizeBase200,
              color: cancelRequested || throttled
                ? tokens.colorPaletteMarigoldForeground1
                : tokens.colorNeutralForeground3,
            }}
          >
            {cancelRequested
              ? strings.Report_StoppingMessage
              : throttled
                ? formatString(strings.Report_ThrottledMessage, { seconds: throttleWait })
                : (progress.detail ?? ' ')}
          </Text>

          <Text style={{ display: 'block', fontSize: tokens.fontSizeBase200, color: tokens.colorNeutralForeground3 }}>
            {progress.libsTotal > 0 && formatString(strings.Report_LibrariesProgress, { done: progress.libsDone, total: progress.libsTotal })}
            {/* filesSeen, not `scanned` — files are identified the moment each
                page lands, whereas entries can only be published once their
                version sizes are final, so `scanned` sits at 0 for a whole
                library and reads as a stalled scan. The committed count is in
                the hover. */}
            {formatString(strings.Report_FilesFound, { count: progress.filesSeen.toLocaleString() })}
            {' · '}{formatElapsed(elapsed)}
            {etaSeconds != null && formatString(strings.Report_EtaSuffix, { duration: formatDuration(etaSeconds) })}
            {' '}
            <InfoTip
              label={strings.Report_ScanDetailsLabel}
              content={{ children: <ScanStatusTooltip progress={progress} requestCount={requestCount} /> }}
            />
          </Text>
        </div>
      )}

      {summary && (
        <>
          {viewedReport && (
            <Text style={{ display: 'block', color: tokens.colorNeutralForeground3, marginBottom: tokens.spacingVerticalS }}>
              {formatString(strings.Report_ViewingSavedScan, { timestamp: new Date(viewedReport.timestamp).toLocaleString(), site: siteLabel(viewedReport.siteUrl) })}
              {viewedReport.listingEvicted ? strings.Report_ListingEvictedNote : ''}
            </Text>
          )}

          <div className={styles.sizeGroup}>
            {summary.versionHistoryIncluded && (
              <div className={styles.totalTile}>
                <Text style={{ fontSize: tokens.fontSizeBase200, color: tokens.colorNeutralForeground3 }}>
                  {strings.Report_TotalStorageSizeLabel}{' '}
                  <InfoTip
                    label={strings.Report_TotalStorageSizeInfoLabel}
                    content={versionIncomplete
                      ? strings.Report_TotalStorageSizeInfo_Incomplete
                      : strings.Report_TotalStorageSizeInfo_Complete}
                  />
                </Text>
                <Text weight="bold" style={{ display: 'block', fontSize: tokens.fontSizeBase600, color: tokens.colorBrandForeground1 }}>
                  {versionIncomplete ? '≥ ' : ''}{formatBytes(summary.totalSizeBytes + (summary.totalVersionSizeBytes ?? 0))}
                </Text>
              </div>
            )}
            <div className={`${styles.statTile} ${styles.sizeTile}`}>
              <Text style={{ fontSize: tokens.fontSizeBase200, color: tokens.colorNeutralForeground3 }}>
                {strings.Report_CurrentFileSizeLabel}{' '}
                <InfoTip
                  label={strings.Report_CurrentFileSizeInfoLabel}
                  content={strings.Report_CurrentFileSizeInfo}
                />
              </Text>
              <Text weight="semibold" style={{ display: 'block', fontSize: tokens.fontSizeBase500 }}>{formatBytes(summary.totalSizeBytes)}</Text>
            </div>
            {summary.versionHistoryIncluded && (
              <>
                <div className={`${styles.statTile} ${styles.sizeTile}`}>
                  <Text style={{ fontSize: tokens.fontSizeBase200, color: tokens.colorNeutralForeground3 }}>
                    {strings.Report_VersionHistorySizeLabel}{' '}
                    <InfoTip
                      label={strings.Report_VersionHistorySizeInfoLabel}
                      content={strings.Report_VersionHistorySizeInfo}
                    />
                  </Text>
                  <Text weight="semibold" style={{ display: 'block', fontSize: tokens.fontSizeBase500, color: tokens.colorBrandForeground1 }}>{versionIncomplete ? '≥ ' : ''}{formatBytes(summary.totalVersionSizeBytes ?? 0)}</Text>
                  {/* Count is the same per-file number Excel's Details sheet
                      already had; this is just its sum, same treatment as the
                      size total above. */}
                  <Text style={{ display: 'block', fontSize: tokens.fontSizeBase200, color: tokens.colorNeutralForeground3 }}>
                    {formatString(summary.totalVersionCount === 1 ? strings.Report_RetainedVersions_Singular : strings.Report_RetainedVersions_Plural, { count: (summary.totalVersionCount ?? 0).toLocaleString() })}
                  </Text>
                  {/* How this number was obtained, when it wasn't the free bulk
                      field. Worth surfacing because the difference between the
                      bulk side channel and the per-file pass is the difference
                      between a complete figure and a capped sample — and nothing
                      else on screen would tell the user which one they got.

                      Keyed on unmeasuredVersions, not on how the scan was
                      configured: every file that can have retained versions is
                      measured now, so anything left over means the pass was
                      interrupted or a list had no usable source — either way the
                      total is a floor and must say so. */}
                  {usedVersionStrategy(summary, 'per-file') && (
                    <Text style={{ display: 'block', fontSize: tokens.fontSizeBase200, color: tokens.colorNeutralForeground3 }}>
                      {(summary.unmeasuredVersions ?? 0) > 0
                        ? strings.Report_MeasuredPerFile_Incomplete
                        : strings.Report_MeasuredPerFile_Complete}
                    </Text>
                  )}
                  {usedVersionStrategy(summary, 'none') && (
                    <Text style={{ display: 'block', fontSize: tokens.fontSizeBase200, color: tokens.colorPaletteMarigoldForeground1 }}>
                      {strings.Report_MeasuredPerFile_None}
                    </Text>
                  )}
                </div>
              </>
            )}
          </div>

          <div className={styles.summaryGrid}>
            <div className={styles.statTile}>
              <Text style={{ fontSize: tokens.fontSizeBase200, color: tokens.colorNeutralForeground3 }}>{strings.Report_FilesScannedLabel}</Text>
              <Text weight="semibold" style={{ display: 'block', fontSize: tokens.fontSizeBase500 }}>{summary.totalFiles}</Text>
            </div>
            <div className={styles.statTile}>
              <Text style={{ fontSize: tokens.fontSizeBase200, color: tokens.colorNeutralForeground3 }}>{formatString(strings.Report_StaleLabel, { bytes: formatBytes(summary.staleSizeBytes) })}</Text>
              <Text weight="semibold" style={{ display: 'block', fontSize: tokens.fontSizeBase500 }}>{summary.staleCount}</Text>
            </div>
            <div className={styles.statTile}>
              <Text style={{ fontSize: tokens.fontSizeBase200, color: tokens.colorNeutralForeground3 }}>{formatString(strings.Report_VeryStaleLabel, { bytes: formatBytes(summary.veryStaleSizeBytes) })}</Text>
              <Text weight="semibold" style={{ display: 'block', fontSize: tokens.fontSizeBase500 }}>{summary.veryStaleCount}</Text>
            </div>
          </div>

          <div className={styles.row}>
            <Input
              style={{ minWidth: '260px', flex: '1 1 260px' }}
              placeholder={strings.Report_Filter_SearchPlaceholder}
              aria-label={strings.Report_Filter_SearchAria}
              value={filter.query}
              onChange={(_, d) => patchFilter({ query: d.value })}
            />
            <Dropdown
              aria-label={strings.Report_Filter_Tier_Label}
              style={{ minWidth: '170px' }}
              value={filter.tier === 'stale' ? strings.Report_Filter_Tier_Stale : filter.tier === 'veryStale' ? strings.Report_Filter_Tier_VeryStale : strings.Report_Filter_Tier_All}
              selectedOptions={[filter.tier]}
              onOptionSelect={(_, d) => patchFilter({ tier: (d.optionValue as ReportFilter['tier']) ?? 'all' })}
            >
              <Option value="all">{strings.Report_Filter_Tier_All}</Option>
              <Option value="stale">{strings.Report_Filter_Tier_Stale}</Option>
              <Option value="veryStale">{strings.Report_Filter_Tier_VeryStale}</Option>
            </Dropdown>
            <Dropdown
              aria-label={strings.Report_Filter_Library_Label}
              style={{ minWidth: '170px' }}
              value={filter.library || strings.Report_Filter_Library_All}
              selectedOptions={[filter.library]}
              onOptionSelect={(_, d) => patchFilter({ library: d.optionValue ?? '' })}
            >
              <Option value="">{strings.Report_Filter_Library_All}</Option>
              {libraryNames.map((n) => <Option key={n} value={n}>{n}</Option>)}
            </Dropdown>
            <Dropdown
              aria-label={strings.Report_Filter_MinSize_Label}
              style={{ minWidth: '150px' }}
              value={filter.minSizeMB > 0 ? formatString(strings.Report_Filter_MinSize_Option, { size: formatBytes(filter.minSizeMB * 1024 * 1024) }) : strings.Report_Filter_MinSize_None}
              selectedOptions={[String(filter.minSizeMB)]}
              onOptionSelect={(_, d) => patchFilter({ minSizeMB: parseInt(d.optionValue ?? '0', 10) || 0 })}
            >
              <Option value="0">{strings.Report_Filter_MinSize_None}</Option>
              {[1, 10, 100, 1000].map((mb) => (
                <Option key={mb} value={String(mb)}>{formatString(strings.Report_Filter_MinSize_Option, { size: formatBytes(mb * 1024 * 1024) })}</Option>
              ))}
            </Dropdown>
            {isFilterActive(filter) && (
              <Button appearance="subtle" size="small" onClick={() => { setFilter(EMPTY_FILTER); setFilterNotice(''); }}>
                {strings.Report_Filter_Clear}
              </Button>
            )}
          </div>
          <div className={styles.row}>
            {presetName === null ? (
              <Button size="small" appearance="subtle" icon={<Bookmark24Regular />} disabled={!isFilterActive(filter)} onClick={() => setPresetName('')}>
                {strings.Report_Filter_SavePreset}
              </Button>
            ) : (
              <>
                <Input
                  size="small"
                  autoFocus
                  placeholder={strings.Report_Filter_PresetNameLabel}
                  aria-label={strings.Report_Filter_PresetNameLabel}
                  value={presetName}
                  maxLength={60}
                  onChange={(_, d) => setPresetName(d.value)}
                  onKeyDown={(e) => { if (e.key === 'Enter') handleSavePreset(); if (e.key === 'Escape') setPresetName(null); }}
                />
                <Button size="small" appearance="primary" disabled={!presetName.trim()} onClick={handleSavePreset}>{strings.Report_Filter_PresetSaveConfirm}</Button>
                <Button size="small" appearance="secondary" onClick={() => setPresetName(null)}>{strings.Report_Filter_PresetCancel}</Button>
              </>
            )}
            <Button size="small" appearance="subtle" icon={<Link24Regular />} onClick={handleCopyLink}>{strings.Report_Filter_CopyLink}</Button>
            {presets.length > 0 && (
              <>
                <Text size={200} style={{ color: tokens.colorNeutralForeground3 }}>{strings.Report_Filter_Presets_Label}</Text>
                {presets.map((p) => (
                  <span key={p.name} style={{ display: 'inline-flex', alignItems: 'center' }}>
                    <Button
                      size="small"
                      appearance="outline"
                      aria-label={formatString(strings.Report_Filter_PresetApplyAria, { name: p.name })}
                      onClick={() => { setFilter(p.filter); setFilterNotice(''); }}
                    >
                      {p.name}
                    </Button>
                    <Button
                      size="small"
                      appearance="subtle"
                      icon={<Delete24Regular />}
                      aria-label={formatString(strings.Report_Filter_PresetDeleteAria, { name: p.name })}
                      onClick={() => handleDeletePreset(p.name)}
                    />
                  </span>
                ))}
              </>
            )}
          </div>
          {filterNotice && (
            <Text style={{ display: 'block', color: tokens.colorNeutralForeground3, fontSize: tokens.fontSizeBase200, marginBottom: tokens.spacingVerticalS }} role="status">
              {filterNotice}
            </Text>
          )}

          <div className={styles.row}>
            {isFilterActive(filter) && (
              <Text size={200} style={{ color: tokens.colorNeutralForeground3 }} role="status">
                {formatString(strings.Report_Filter_ShowingCount, { shown: filteredEntries.length.toLocaleString(), total: entries.length.toLocaleString() })}
              </Text>
            )}
            <Button
              icon={excelExporting ? <Spinner size="tiny" /> : <DocumentArrowDown24Regular />}
              onClick={handleExportExcel}
              disabled={excelExporting}
            >
              {excelExporting ? strings.Report_ExportingButton : strings.Report_ExportExcelButton}
            </Button>
            <Button
              icon={csvExporting ? <Spinner size="tiny" /> : <DocumentArrowDown24Regular />}
              appearance="secondary"
              onClick={handleExportCsv}
              disabled={csvExporting}
            >
              {csvExporting ? strings.Report_ExportingButton : strings.Report_ExportCsvButton}
            </Button>
            <Button
              appearance="secondary"
              icon={saveBusy ? <Spinner size="tiny" /> : <ArrowUpload24Regular />}
              onClick={saveOpen ? () => setSaveOpen(false) : openSavePanel}
              disabled={saveBusy}
            >
              {strings.Report_SaveToSharePointButton}
            </Button>
            <Button appearance="subtle" onClick={() => setShowInsights((v) => !v)}>
              {showInsights ? strings.Report_Insights_Hide : strings.Report_Insights_Show}
            </Button>
          </div>

          {saveOpen && (
            <div className={styles.row}>
              {saveLibraries.length === 0 && !saveNotice ? (
                <Spinner size="tiny" />
              ) : saveLibraries.length === 0 ? (
                <Text>{strings.Report_SaveNoLibraries}</Text>
              ) : (
                <>
                  <Text size={200}>{strings.Report_SaveLibraryLabel}</Text>
                  <Dropdown
                    aria-label={strings.Report_SaveLibraryLabel}
                    style={{ minWidth: '220px' }}
                    value={saveLibraries.find((l) => l.serverRelativeUrl === saveLibraryUrl)?.title ?? ''}
                    selectedOptions={[saveLibraryUrl]}
                    onOptionSelect={(_, d) => setSaveLibraryUrl(d.optionValue ?? '')}
                  >
                    {saveLibraries.map((l) => <Option key={l.serverRelativeUrl} value={l.serverRelativeUrl}>{l.title}</Option>)}
                  </Dropdown>
                  <Button appearance="primary" size="small" disabled={saveBusy || !saveLibraryUrl} onClick={handleSaveToSharePoint}>
                    {saveBusy ? strings.Report_Saving : strings.Report_SaveConfirmButton}
                  </Button>
                  <Button appearance="secondary" size="small" disabled={saveBusy} onClick={() => setSaveOpen(false)}>
                    {strings.Report_SaveCancelButton}
                  </Button>
                </>
              )}
            </div>
          )}

          {showInsights && (
            <ReportInsights entries={filteredEntries} versionHistoryIncluded={effectiveVersionHistoryIncluded} />
          )}

          <TierLegend staleDays={effectiveStaleDays} veryStaleDays={effectiveVeryStaleDays} showFolder={false} />
          {isFilterActive(filter) && filteredEntries.length === 0 && (
            <Text style={{ display: 'block', margin: `${tokens.spacingVerticalS} 0`, color: tokens.colorNeutralForeground3 }}>
              {strings.Report_Filter_NoMatches}
            </Text>
          )}

          <StorageTable
            rows={filteredEntries}
            columns={columns}
            getRowKey={(e) => e.serverRelativeUrl}
            defaultSortKey="size"
            // A full-site scan can return hundreds of thousands of rows —
            // rendering all of them at once is what makes the results table
            // slow to paint and heavy to scroll. Export (Excel/CSV) is
            // unaffected — both already export the full filteredEntries
            // array regardless of what's paged into view here.
            pageSize={200}
          />
        </>
      )}

      <Divider style={{ margin: `${tokens.spacingVerticalXL} 0` }} />

      <Text
        ref={historyRef}
        weight="semibold"
        style={{ display: 'flex', alignItems: 'center', gap: '6px', marginBottom: tokens.spacingVerticalS, scrollMarginTop: tokens.spacingVerticalXL }}
      >
        <History24Regular style={{ fontSize: '16px' }} /> {strings.Report_ScanHistoryHeading}
      </Text>
      {history.length === 0 ? (
        <Body1 style={{ color: tokens.colorNeutralForeground3 }}>{strings.Report_NoSavedScans}</Body1>
      ) : (
        <>
          <Body1 style={{ color: tokens.colorNeutralForeground3, fontSize: tokens.fontSizeBase200, display: 'block' }}>
            {strings.Report_HistoryLocalNote}
          </Body1>
          <Body1 style={{ color: tokens.colorNeutralForeground3, fontSize: tokens.fontSizeBase200 }}>
            {strings.Report_SelectTwoToCompare}
          </Body1>
          {otherSiteCount > 0 && (
            <Button
              appearance="transparent"
              size="small"
              onClick={() => setShowAllSites((v) => !v)}
              style={{ padding: 0, minWidth: 'unset', height: 'auto', marginBottom: tokens.spacingVerticalXS }}
            >
              {showAllSites ? strings.Report_ShowOnlyThisSite : formatString(strings.Report_ShowOtherSites, { count: otherSiteCount })}
            </Button>
          )}
          {visibleHistory.length === 0 ? (
            <Body1 style={{ color: tokens.colorNeutralForeground3 }}>{strings.Report_NoSavedScansForSite}</Body1>
          ) : visibleHistory.map((h) => (
            <div key={h.id} className={styles.historyRow}>
              <Checkbox
                checked={compareIds.indexOf(h.id) !== -1}
                onChange={() => toggleCompare(h.id)}
                aria-label={formatString(strings.Report_CompareScanAria, { timestamp: new Date(h.timestamp).toLocaleString() })}
              />
              <Text style={{ minWidth: '160px' }}>{new Date(h.timestamp).toLocaleString()}</Text>
              <Badge appearance="tint" title={h.siteUrl}>{siteLabel(h.siteUrl)}</Badge>
              {/* Self-describing text rather than a hover title, which neither
                  keyboard nor screen-reader users get. */}
              {h.summary.versionHistoryIncluded && (
                <Badge appearance="tint">
                  {isVersionHistoryIncomplete(h.summary) ? '≥ ' : ''}
                  {formatBytes(h.summary.totalSizeBytes + (h.summary.totalVersionSizeBytes ?? 0))}{strings.Report_TotalBadgeSuffix}
                </Badge>
              )}
              <Badge appearance="tint">{formatBytes(h.summary.totalSizeBytes)}{strings.Report_CurrentFilesBadgeSuffix}</Badge>
              {h.summary.versionHistoryIncluded && (
                <Badge appearance="tint">{formatBytes(h.summary.totalVersionSizeBytes ?? 0)}{strings.Report_VersionHistoryBadgeSuffix}</Badge>
              )}
              <Badge appearance="tint" color="warning">{h.summary.staleCount + h.summary.veryStaleCount}{strings.Report_StaleBadgeSuffix}</Badge>
              {/* Only when the file listing genuinely isn't retrievable. This was
                  a "Partial" badge shown for any report over 50,000 rows, which
                  described a saved-listing detail in a word that reads as "your
                  numbers are incomplete" — they never were. */}
              {h.listingEvicted && (
                <Badge
                  appearance="tint"
                  color="informative"
                  title={strings.Report_NoFileListTooltip}
                >
                  {strings.Report_NoFileListBadge}
                </Badge>
              )}
              <Button
                appearance="subtle"
                size="small"
                icon={pendingViewId === h.id ? <Spinner size="tiny" /> : undefined}
                onClick={() => viewReport(h)}
                // Not during a scan: its results would land under this saved
                // report's label, thresholds and site.
                disabled={!!pendingViewId || scanning}
              >
                {strings.Report_ViewButton}
              </Button>
              {confirmDeleteId === h.id ? (
                <>
                  <Text style={{ fontSize: tokens.fontSizeBase200 }}>{strings.Report_DeleteConfirmText}</Text>
                  <Button size="small" appearance="primary" onClick={() => handleDelete(h.id)}>{strings.Report_DeleteButton}</Button>
                  <Button size="small" appearance="secondary" onClick={() => setConfirmDeleteId(null)}>{strings.Report_KeepButton}</Button>
                </>
              ) : (
                <Button
                  appearance="subtle"
                  size="small"
                  icon={<Delete24Regular />}
                  aria-label={formatString(strings.Report_DeleteScanAria, { timestamp: new Date(h.timestamp).toLocaleString() })}
                  onClick={() => setConfirmDeleteId(h.id)}
                />
              )}
            </div>
          ))}
        </>
      )}

      <div className={styles.statTile} style={{ marginTop: tokens.spacingVerticalM }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: tokens.spacingHorizontalM, flexWrap: 'wrap', marginBottom: tokens.spacingVerticalS }}>
          <Text weight="semibold">{strings.Report_Trend_Heading}</Text>
          <Dropdown
            size="small"
            aria-label={strings.Report_Trend_Metric_Label}
            style={{ minWidth: '200px' }}
            value={trendMetricLabel}
            selectedOptions={[trendMetric]}
            onOptionSelect={(_, d) => setTrendMetric((d.optionValue as typeof trendMetric) ?? 'total')}
          >
            <Option value="total">{strings.Report_Trend_Metric_Total}</Option>
            <Option value="current">{strings.Report_Trend_Metric_Current}</Option>
            <Option value="versions">{strings.Report_Trend_Metric_Versions}</Option>
            <Option value="stale">{strings.Report_Trend_Metric_Stale}</Option>
          </Dropdown>
        </div>
        {trendPoints.length >= 2
          ? <TrendChart points={trendPoints} metricLabel={trendMetricLabel} />
          : <Text style={{ color: tokens.colorNeutralForeground3 }}>{strings.Report_Trend_NeedTwo}</Text>}
      </div>

      {(comparison || comparing) && (
        <div className={styles.statTile} style={{ marginTop: tokens.spacingVerticalM }}>
          <Text weight="semibold" style={{ display: 'block', marginBottom: tokens.spacingVerticalXS }}>{strings.Report_ComparisonHeading}</Text>
          {comparing && !comparison && (
            <Text style={{ display: 'block', color: tokens.colorNeutralForeground3 }}>{strings.Report_ComparingText}</Text>
          )}
          {comparison && (
            <>
              {comparison.crossSite && (
                <Text style={{ display: 'block', color: tokens.colorPaletteYellowForeground1 }}>
                  {strings.Report_CrossSiteWarning}
                </Text>
              )}
              <Text style={{ display: 'block' }}>
                {formatString(strings.Report_SizeChangeLabel, { sign: comparison.diff.sizeDeltaBytes >= 0 ? '+' : '', bytes: formatBytes(Math.abs(comparison.diff.sizeDeltaBytes)) })}
              </Text>
              {/* Undefined, not 0, when either file listing is missing — showing
                  "0 new" for a report whose listing was evicted would be
                  indistinguishable from "nothing changed". */}
              {comparison.diff.newStaleCount != null && (
                <Text style={{ display: 'block' }}>{formatString(strings.Report_NewArchivalCandidates, { count: comparison.diff.newStaleCount.toLocaleString() })}</Text>
              )}
              {comparison.diff.resolvedStaleCount != null && (
                <Text style={{ display: 'block' }}>{formatString(strings.Report_ResolvedStale, { count: comparison.diff.resolvedStaleCount.toLocaleString() })}</Text>
              )}
              <Text style={{ display: 'block' }}>{formatString(strings.Report_FileCountChange, { sign: comparison.diff.totalFilesDelta >= 0 ? '+' : '', count: comparison.diff.totalFilesDelta.toLocaleString() })}</Text>
              {comparison.listingMissing && (
                <Text style={{ display: 'block', marginTop: tokens.spacingVerticalXS, color: tokens.colorNeutralForeground3, fontSize: tokens.fontSizeBase200 }}>
                  {strings.Report_ListingMissingNote}
                </Text>
              )}
            </>
          )}
        </div>
      )}
    </div>
  );
};
