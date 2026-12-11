import { CandidateTier, FileEntry } from '../models/models';
import { safeGet, safeSet } from './safeStorage';

// Everything the Storage Report's filter bar can narrow by. Kept as plain
// data so a preset can be saved, and a filter can travel in a link.
export interface ReportFilter {
  query: string;                       // matches library, name, path or author
  tier: 'all' | 'stale' | 'veryStale'; // stale = Stale and Very stale
  library: string;                     // '' = every library
  minSizeMB: number;                   // 0 = no minimum
}

export const EMPTY_FILTER: ReportFilter = { query: '', tier: 'all', library: '', minSizeMB: 0 };

export function isFilterActive(f: ReportFilter): boolean {
  return f.query.trim() !== '' || f.tier !== 'all' || f.library !== '' || f.minSizeMB > 0;
}

export function applyFilter(entries: FileEntry[], f: ReportFilter): FileEntry[] {
  if (!isFilterActive(f)) return entries;
  const q = f.query.trim().toLowerCase();
  const minBytes = f.minSizeMB * 1024 * 1024;
  return entries.filter((e) => {
    if (f.tier === 'stale' && e.tier === CandidateTier.Active) return false;
    if (f.tier === 'veryStale' && e.tier !== CandidateTier.VeryStale) return false;
    if (f.library && e.libraryTitle !== f.library) return false;
    if (minBytes > 0 && e.sizeBytes < minBytes) return false;
    if (q) {
      const hay = `${e.libraryTitle}\n${e.name}\n${e.serverRelativeUrl}\n${e.authorDisplayName ?? ''}`.toLowerCase();
      if (hay.indexOf(q) === -1) return false;
    }
    return true;
  });
}

// ── Saved presets (this browser only) ──────────────────────────────────────
export interface FilterPreset { name: string; filter: ReportFilter }
const LS_PRESETS = 'sp-smart-storage-analyzer-filterPresets';
const MAX_PRESETS = 20;

// Defensive against hand-edited or older values: anything malformed is dropped
// rather than trusted.
export function sanitizeFilter(raw: any): ReportFilter {
  const tier = raw?.tier === 'stale' || raw?.tier === 'veryStale' ? raw.tier : 'all';
  const min = Number(raw?.minSizeMB);
  return {
    query: typeof raw?.query === 'string' ? raw.query.substring(0, 200) : '',
    tier,
    library: typeof raw?.library === 'string' ? raw.library.substring(0, 200) : '',
    minSizeMB: isFinite(min) && min > 0 ? Math.min(min, 1e6) : 0,
  };
}

export function loadPresets(): FilterPreset[] {
  try {
    const arr = JSON.parse(safeGet(LS_PRESETS) ?? '[]');
    if (!Array.isArray(arr)) return [];
    return arr
      .filter((p) => p && typeof p.name === 'string' && p.name.trim() !== '')
      .map((p) => ({ name: p.name.substring(0, 60), filter: sanitizeFilter(p.filter) }))
      .slice(0, MAX_PRESETS);
  } catch {
    return [];
  }
}

export function savePresets(presets: FilterPreset[]): void {
  safeSet(LS_PRESETS, JSON.stringify(presets.slice(0, MAX_PRESETS)));
}

// ── Shareable link ─────────────────────────────────────────────────────────
// The report itself lives in the browser's own storage, so a link cannot carry
// results — it carries the VIEW: which screen and which filter. Opened by
// someone with a saved scan of the same site (or after running one), it lands
// on the same slice. The payload sits in the URL hash so it never reaches a
// server.
const HASH_KEY = 'ssa';

export function buildShareLink(filter: ReportFilter): string {
  const payload = encodeURIComponent(JSON.stringify({ v: 'report', f: filter }));
  const url = new URL(window.location.href);
  url.hash = `${HASH_KEY}=${payload}`;
  return url.toString();
}

export function readLinkState(): { view: 'report'; filter: ReportFilter } | undefined {
  try {
    const m = new RegExp(`[#&]${HASH_KEY}=([^&]+)`).exec(window.location.hash);
    if (!m) return undefined;
    const data = JSON.parse(decodeURIComponent(m[1]));
    if (data?.v !== 'report') return undefined;
    return { view: 'report', filter: sanitizeFilter(data.f) };
  } catch {
    return undefined;
  }
}
