// exceljs is the largest dependency in the bundle and is only needed when the
// user actually exports to .xlsx — load it on demand as a separate webpack
// chunk. Only types are imported statically (erased at compile time).
import type * as ExcelJS from 'exceljs';
import { CandidateTier, FileEntry, FolderListRow, StorageReportSummary } from '../models/models';
import { TIER_COLORS } from '../components/shared/tierBadge';
import { formatBytes } from '../components/shared/formatBytes';
import { isVersionHistoryIncomplete } from '../utils/versionCompleteness';
import * as strings from 'SmartStorageAnalyzerWebPartStrings';
import { formatString } from '../components/localeUtils';

let excelModulePromise: Promise<typeof ExcelJS> | undefined;
function loadExcelJS(): Promise<typeof ExcelJS> {
  if (!excelModulePromise) {
    excelModulePromise = import(/* webpackChunkName: 'exceljs' */ 'exceljs')
      .then((m: any) => (m.default ?? m) as typeof ExcelJS)
      .catch((err) => {
        // A failed dynamic import (e.g. a transient network blip fetching the
        // chunk) would otherwise be cached forever — every future export
        // attempt would immediately re-fail with no way to recover short of
        // reloading the page. Clear the cache so the next call retries.
        excelModulePromise = undefined;
        throw err;
      });
  }
  return excelModulePromise;
}

const COLOR = {
  headerFill: 'FF0078D4',
  headerFont: 'FFFFFFFF',
  titleFont: 'FF0078D4',
};

// Fixed status colors shared with the in-app tier badges (see tierBadge.ts) —
// converted from #rrggbb to Excel's ARGB (alpha-first) hex.
function toArgb(hex: string): string {
  return `FF${hex.replace('#', '').toUpperCase()}`;
}
const TIER_FILL: Record<CandidateTier, string> = {
  [CandidateTier.Active]: toArgb(TIER_COLORS[CandidateTier.Active].light),
  [CandidateTier.Stale]: toArgb(TIER_COLORS[CandidateTier.Stale].light),
  [CandidateTier.VeryStale]: toArgb(TIER_COLORS[CandidateTier.VeryStale].light),
};

function argbFill(hex: string): ExcelJS.Fill {
  return { type: 'pattern', pattern: 'solid', fgColor: { argb: hex } };
}

// Writes a real typed Date (with a date number format) rather than a
// locale-formatted string, so Excel can sort/filter these columns
// chronologically instead of alphabetically. Falls back to an empty cell for
// an unparseable timestamp — exceljs serializes Date values via
// toISOString() internally, which throws on an Invalid Date.
function setExcelDate(cell: ExcelJS.Cell, iso: string): void {
  const d = new Date(iso);
  if (isFinite(d.getTime())) {
    cell.value = d;
    cell.numFmt = 'yyyy-mm-dd';
  } else {
    cell.value = '';
  }
}

// ISO (yyyy-mm-dd) rather than toLocaleDateString() for CSV — sorts
// correctly as plain text and isn't ambiguous across locales (dd/mm vs
// mm/dd). Empty string for an unparseable timestamp.
function isoDate(iso: string): string {
  const d = new Date(iso);
  return isFinite(d.getTime()) ? d.toISOString().slice(0, 10) : '';
}

function timestampSuffix(): string {
  return new Date().toISOString().replace(/[-:T]/g, '').substring(0, 15).replace('.', '');
}

function sanitize(s: string): string {
  return s.replace(/[^a-z0-9]+/gi, '_').replace(/^_+|_+$/g, '').substring(0, 60);
}

// Short, filesystem-safe site identifier for export filenames — e.g.
// "https://tenant.sharepoint.com/sites/IR_BD" -> "IR_BD". Without this, every
// Storage Report export was named identically regardless of which site it
// came from, so telling two exports apart (or which site a downloaded file
// was even for) meant opening it. Falls back to the full URL, sanitized, if
// it isn't a parseable absolute URL — same fallback StorageReportView's own
// siteLabel() uses, for the same reason: a raw string beats nothing.
function siteNameForFilename(siteUrl: string): string {
  try {
    const path = new URL(siteUrl).pathname.replace(/\/+$/, '');
    const segments = path.split('/').filter(Boolean);
    return sanitize(segments[segments.length - 1] || 'Site') || 'Site';
  } catch {
    return sanitize(siteUrl) || 'Site';
  }
}

function downloadBlob(blob: Blob, filename: string): void {
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = filename;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  setTimeout(() => URL.revokeObjectURL(url), 2000);
}

export class ExcelExportService {
  async export(entries: FileEntry[], summary: StorageReportSummary, siteUrl: string): Promise<void> {
    const { blob, fileName } = await this.buildWorkbook(entries, summary, siteUrl);
    downloadBlob(blob, fileName);
  }

  /** The same workbook export() downloads, as a Blob — for uploading to SharePoint. */
  async buildWorkbook(
    entries: FileEntry[], summary: StorageReportSummary, siteUrl: string,
  ): Promise<{ blob: Blob; fileName: string }> {
    const Excel = await loadExcelJS();
    const wb = new Excel.Workbook();
    this.addSummarySheet(wb, summary, siteUrl, entries.length);
    this.addDetailsSheet(wb, entries, !!summary.versionHistoryIncluded);

    const buffer = await wb.xlsx.writeBuffer();
    const blob = new Blob([buffer as ArrayBuffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    return { blob, fileName: `SP_StorageReport_${siteNameForFilename(siteUrl)}_${timestampSuffix()}.xlsx` };
  }

  private addSummarySheet(
    wb: ExcelJS.Workbook,
    summary: StorageReportSummary,
    siteUrl: string,
    totalEntries: number,
  ): void {
    const ws = wb.addWorksheet('Summary');

    const title = ws.getCell('A1');
    title.value = strings.Export_ReportTitle;
    title.font = { bold: true, size: 16, color: { argb: COLOR.titleFont } };

    // Total Storage Size is only meaningful once version history has actually
    // been measured — with it off, showing "Total Storage Size" equal to
    // Current File Size would just be a confusing synonym for the row below it.
    // "≥" when some files' version history couldn't be measured — the same
    // floor marker the app shows, so an incomplete total never reads as exact.
    const floor = isVersionHistoryIncomplete(summary) ? '≥ ' : '';
    const sizeRows: [string, string | number][] = summary.versionHistoryIncluded
      ? [
        [strings.Export_TotalStorageSize, `${floor}${formatBytes(summary.totalSizeBytes + (summary.totalVersionSizeBytes ?? 0))}`],
        [strings.Export_CurrentFileSize, formatBytes(summary.totalSizeBytes)],
        [strings.Export_VersionHistorySize, `${floor}${formatBytes(summary.totalVersionSizeBytes ?? 0)}`],
      ]
      : [
        [strings.Export_CurrentFileSize, formatBytes(summary.totalSizeBytes)],
      ];

    const BLANK: [string, string | number] = ['', ''];

    const data: [string, string | number][] = [
      [strings.Export_SiteUrl, siteUrl],
      [strings.Export_Generated, new Date().toLocaleString()],
      [strings.Export_ScanDuration, summary.durationSeconds.toFixed(1)],
      [strings.Export_FilesScanned, totalEntries],
      // Only added when the scan actually measured version history;
      // totalVersionCount === 0 is otherwise ambiguous between "no old
      // versions exist" and "wasn't measured".
      ...(summary.versionHistoryIncluded
        ? ([[strings.Export_VersionHistoryCount, summary.totalVersionCount ?? 0]] as [string, string | number][])
        : []),
      BLANK,
      ...sizeRows,
      BLANK,
      [strings.Export_StaleFiles, summary.staleCount],
      [strings.Export_StaleSize, formatBytes(summary.staleSizeBytes)],
      BLANK,
      [strings.Export_VeryStaleFiles, summary.veryStaleCount],
      [strings.Export_VeryStaleSize, formatBytes(summary.veryStaleSizeBytes)],
    ];

    data.forEach(([label, value], i) => {
      const row = i + 3;
      if (label === '' && value === '') return; // separator row: leave unstyled
      const labelCell = ws.getCell(row, 1);
      labelCell.value = label;
      labelCell.font = { bold: true };
      const valueCell = ws.getCell(row, 2);
      valueCell.value = value;
      // Excel right-aligns numeric cells by default (the counts: Files
      // scanned, Stale files, Very stale files) while the size/date/duration
      // strings next to them sit left-aligned — the mismatched ragged edge is
      // what this overrides. Every value on this sheet reads as one column now.
      valueCell.alignment = { horizontal: 'left' };
    });

    ws.getColumn(1).width = 34;
    ws.getColumn(2).width = 50;
  }

  private addDetailsSheet(wb: ExcelJS.Workbook, entries: FileEntry[], includeVersionHistory: boolean): void {
    const ws = wb.addWorksheet('Files');

    // Version history column only added when the scan actually measured it —
    // otherwise every entry's versionSizeBytes is undefined and the column
    // would just be blank, misleadingly implying "confirmed zero".
    const headers = [strings.Export_Col_Library, strings.Export_Col_Path, strings.Export_Col_Name, strings.Export_CurrentFileSize, strings.Export_Col_CurrentFileSizeBytes];
    if (includeVersionHistory) headers.push(strings.Export_VersionHistorySize, strings.Export_Col_VersionHistorySizeBytes, strings.Export_Col_VersionCount);
    headers.push(strings.Export_Col_Created, strings.Export_Col_Modified, strings.Export_Col_AgeDays, strings.Export_Col_Author, strings.Export_Col_Tier);
    const headerRow = ws.getRow(1);
    headers.forEach((h, i) => {
      const cell = headerRow.getCell(i + 1);
      cell.value = h;
      cell.fill = argbFill(COLOR.headerFill);
      cell.font = { bold: true, color: { argb: COLOR.headerFont } };
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
    });
    headerRow.commit();
    ws.views = [{ state: 'frozen', xSplit: 0, ySplit: 1 }];

    entries.forEach((entry, idx) => {
      const row = ws.getRow(idx + 2);
      let col = 1;
      row.getCell(col++).value = entry.libraryTitle;
      row.getCell(col++).value = entry.serverRelativeUrl;
      row.getCell(col++).value = entry.name;
      row.getCell(col++).value = formatBytes(entry.sizeBytes);
      row.getCell(col++).value = entry.sizeBytes;
      if (includeVersionHistory) {
        row.getCell(col++).value = entry.versionSizeBytes != null ? formatBytes(entry.versionSizeBytes) : '';
        row.getCell(col++).value = entry.versionSizeBytes ?? '';
        row.getCell(col++).value = entry.versionCount ?? '';
      }
      setExcelDate(row.getCell(col++), entry.timeCreated);
      setExcelDate(row.getCell(col++), entry.timeLastModified);
      row.getCell(col++).value = entry.ageDays;
      row.getCell(col++).value = entry.authorDisplayName ?? '';

      const tierCell = row.getCell(col++);
      tierCell.value = entry.tier;
      tierCell.fill = argbFill(TIER_FILL[entry.tier]);
      tierCell.alignment = { horizontal: 'center', vertical: 'middle' };

      row.commit();
    });

    const widths = [24, 60, 30, 12, 14];
    if (includeVersionHistory) widths.push(14, 16, 12);
    widths.push(14, 14, 12, 24, 12);
    widths.forEach((w, i) => { ws.getColumn(i + 1).width = w; });
    const lastCol = String.fromCharCode('A'.charCodeAt(0) + headers.length - 1);
    ws.autoFilter = { from: 'A1', to: `${lastCol}1` };
  }

  // ── CSV export ────────────────────────────────────────────────────────────

  private csvEscape(v: string | number): string {
    let s = String(v);
    // CSV formula injection guard (OWASP-recommended mitigation): a leading
    // =, +, -, @, tab, or CR makes Excel/Sheets interpret the cell as a
    // formula when the file is opened — file/author names are
    // attacker-influenceable in a shared tenant. Prefixing with a single
    // quote forces text interpretation. In a CSV the quote stays visible in
    // the cell (only typed entries hide it), which is the accepted cost of
    // the guard. Applied unconditionally rather than only to "text" columns —
    // no current column emits a leading '-' from a legitimate value (sizes/
    // ages are always >= 0), so there's nothing to special-case.
    if (/^[=+\-@\t\r]/.test(s)) {
      s = `'${s}`;
    }
    return s.includes(',') || s.includes('"') || s.includes('\n') || s.includes('\r')
      ? `"${s.replace(/"/g, '""')}"`
      : s;
  }

  private downloadCsv(rows: string[][], filename: string): void {
    const content = rows.map((r) => r.map((c) => this.csvEscape(c)).join(',')).join('\r\n');
    const blob = new Blob(['﻿' + content], { type: 'text/csv;charset=utf-8;' });
    downloadBlob(blob, filename);
  }

  exportCsv(entries: FileEntry[], includeVersionHistory = false, siteUrl = ''): void {
    const header = [strings.Export_Col_Library, strings.Export_Col_Path, strings.Export_Col_Name, strings.Export_Col_CurrentFileSizeBytes];
    if (includeVersionHistory) header.push(strings.Export_Col_VersionHistorySizeBytes, strings.Export_Col_VersionCount);
    header.push(strings.Export_Col_Created, strings.Export_Col_Modified, strings.Export_Col_AgeDays, strings.Export_Col_Author, strings.Export_Col_Tier);
    const rows: string[][] = [header];
    for (const e of entries) {
      const row = [e.libraryTitle, e.serverRelativeUrl, e.name, String(e.sizeBytes)];
      if (includeVersionHistory) {
        row.push(e.versionSizeBytes != null ? String(e.versionSizeBytes) : '', e.versionCount != null ? String(e.versionCount) : '');
      }
      row.push(isoDate(e.timeCreated), isoDate(e.timeLastModified), String(e.ageDays), e.authorDisplayName ?? '', e.tier);
      rows.push(row);
    }
    this.downloadCsv(rows, `SP_StorageReport_${siteNameForFilename(siteUrl)}_${timestampSuffix()}.csv`);
  }

  // ── Explorer List View export ───────────────────────────────────────────────

  async exportFolderListing(rows: FolderListRow[], contextLabel: string, includeVersionHistory = false): Promise<void> {
    const Excel = await loadExcelJS();
    const wb = new Excel.Workbook();
    const ws = wb.addWorksheet('Listing');

    const title = ws.getCell('A1');
    title.value = formatString(strings.Export_FolderListingTitle, { label: contextLabel });
    title.font = { bold: true, size: 14, color: { argb: COLOR.titleFont } };

    // Folders never get a real value here (no recursive version-history
    // rollup exists — see FolderListRow.versionSizeBytes) and render blank,
    // same as the in-app List view's '—'.
    // Same column order as the in-app List View table.
    const headers = [strings.Export_Col_Type, strings.Export_Col_Name];
    // Total Storage Size only adds information once version history is in
    // the export — without it, it would just duplicate Current File Size.
    if (includeVersionHistory) headers.push(strings.Export_TotalStorageSize, strings.Export_Col_TotalStorageSizeBytes);
    headers.push(strings.Export_CurrentFileSize, strings.Export_Col_CurrentFileSizeBytes, strings.Export_Col_Items);
    if (includeVersionHistory) headers.push(strings.Export_VersionHistorySize, strings.Export_Col_VersionHistorySizeBytes, strings.Export_Col_VersionCount);
    headers.push(strings.Export_Col_Modified, strings.Export_Col_AgeDays, strings.Export_Col_Author, strings.Export_Col_Status);
    const headerRow = ws.getRow(3);
    headers.forEach((h, i) => {
      const cell = headerRow.getCell(i + 1);
      cell.value = h;
      cell.fill = argbFill(COLOR.headerFill);
      cell.font = { bold: true, color: { argb: COLOR.headerFont } };
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
    });
    headerRow.commit();
    ws.views = [{ state: 'frozen', xSplit: 0, ySplit: 3 }];

    rows.forEach((r, idx) => {
      const row = ws.getRow(idx + 4);
      let col = 1;
      row.getCell(col++).value = r.kind === 'folder' ? strings.Export_TypeFolder : strings.Export_TypeFile;
      row.getCell(col++).value = r.name;
      // Folders never carry a version-history value (see FolderListRow.
      // versionSizeBytes) — only files do, so hasVersion is false for every
      // folder row and folderFloor only fires on the size-approximate case.
      const hasVersion = r.versionSizeBytes != null;
      const folderFloor = r.kind === 'folder' && r.sizeApproximate ? '≥ ' : '';
      if (includeVersionHistory) {
        const totalBytes = r.sizeBytes + (hasVersion ? r.versionSizeBytes! : 0);
        // A file whose version history wasn't measured gets a floor (current
        // content only), not a silent understatement — the "≥" mirrors the
        // in-app List view's treatment of the same gap.
        const totalFloor = folderFloor || (r.kind === 'file' && !hasVersion ? '≥ ' : '');
        row.getCell(col++).value = r.sizeUnknown ? strings.Export_Unknown : `${totalFloor}${formatBytes(totalBytes)}`;
        row.getCell(col++).value = totalBytes;
      }
      // "Unknown", as in the app, rather than a misleading "0 B".
      row.getCell(col++).value = r.sizeUnknown ? strings.Export_Unknown : `${r.kind === 'folder' && r.sizeApproximate ? '≥ ' : ''}${formatBytes(r.sizeBytes)}`;
      row.getCell(col++).value = r.sizeBytes;
      row.getCell(col++).value = r.itemCount ?? '';
      if (includeVersionHistory) {
        row.getCell(col++).value = hasVersion ? `${folderFloor}${formatBytes(r.versionSizeBytes!)}` : '';
        row.getCell(col++).value = hasVersion ? r.versionSizeBytes! : '';
        row.getCell(col++).value = r.kind === 'file' && r.versionCount != null ? r.versionCount : '';
      }
      const modifiedCell = row.getCell(col++);
      if (r.lastModified) setExcelDate(modifiedCell, r.lastModified); else modifiedCell.value = '';
      row.getCell(col++).value = r.ageDays ?? '';
      row.getCell(col++).value = r.authorDisplayName ?? '';
      if (r.kind === 'file' && r.tier) {
        const tierCell = row.getCell(col++);
        tierCell.value = r.tier;
        tierCell.fill = argbFill(TIER_FILL[r.tier]);
        tierCell.alignment = { horizontal: 'center', vertical: 'middle' };
      }
      row.commit();
    });

    const widths = [10, 34];
    if (includeVersionHistory) widths.push(14, 16);
    widths.push(12, 14, 10);
    if (includeVersionHistory) widths.push(14, 16, 12);
    widths.push(14, 12, 24, 12);
    widths.forEach((w, i) => { ws.getColumn(i + 1).width = w; });
    const lastCol = String.fromCharCode('A'.charCodeAt(0) + headers.length - 1);
    ws.autoFilter = { from: 'A3', to: `${lastCol}3` };

    const buffer = await wb.xlsx.writeBuffer();
    const blob = new Blob([buffer as ArrayBuffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    downloadBlob(blob, `SP_FolderListing_${sanitize(contextLabel)}_${timestampSuffix()}.xlsx`);
  }

  exportFolderListingCsv(rows: FolderListRow[], contextLabel: string, includeVersionHistory = false): void {
    // Same column order as the in-app List View table and the Excel export.
    const header = [strings.Export_Col_Type, strings.Export_Col_Name];
    if (includeVersionHistory) header.push(strings.Export_Col_TotalStorageSizeBytes);
    header.push(strings.Export_Col_CurrentFileSizeBytes, strings.Export_Col_Items);
    if (includeVersionHistory) header.push(strings.Export_Col_VersionHistorySizeBytes, strings.Export_Col_VersionCount);
    header.push(strings.Export_Col_Modified, strings.Export_Col_AgeDays, strings.Export_Col_Author, strings.Export_Col_Status);
    const out: string[][] = [header];
    for (const r of rows) {
      // Folders never carry a version-history value — files only.
      const hasVersion = r.versionSizeBytes != null;
      const row = [r.kind === 'folder' ? strings.Export_TypeFolder : strings.Export_TypeFile, r.name];
      if (includeVersionHistory) {
        row.push(String(r.sizeBytes + (hasVersion ? r.versionSizeBytes! : 0)));
      }
      row.push(String(r.sizeBytes), r.itemCount != null ? String(r.itemCount) : '');
      if (includeVersionHistory) {
        row.push(
          hasVersion ? String(r.versionSizeBytes) : '',
          r.kind === 'file' && r.versionCount != null ? String(r.versionCount) : '',
        );
      }
      row.push(
        r.lastModified ? isoDate(r.lastModified) : '',
        r.ageDays != null ? String(r.ageDays) : '',
        r.authorDisplayName ?? '',
        r.tier ?? '',
      );
      out.push(row);
    }
    this.downloadCsv(out, `SP_FolderListing_${sanitize(contextLabel)}_${timestampSuffix()}.csv`);
  }
}
