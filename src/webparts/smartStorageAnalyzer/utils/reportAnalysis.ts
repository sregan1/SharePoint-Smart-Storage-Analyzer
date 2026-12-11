import { FileEntry } from '../models/models';

// ── Version trimming estimate ──────────────────────────────────────────────
// "If every file kept only its newest N versions, how much would be freed?"
//
// An ESTIMATE, and labeled as one in the UI: the scan stores each file's total
// version size and version count, not each version's own size. Assuming the
// retained versions are roughly equal in size, trimming a file with `count`
// versions down to `keep` frees versionSize * (count - keep) / count.
export interface VersionTrimEstimate {
  keep: number;
  reclaimBytes: number;
  filesAffected: number;
  versionsRemoved: number;
}

export function estimateVersionTrim(entries: FileEntry[], keep: number): VersionTrimEstimate {
  let reclaimBytes = 0;
  let filesAffected = 0;
  let versionsRemoved = 0;
  for (const e of entries) {
    const count = e.versionCount ?? 0;
    const size = e.versionSizeBytes ?? 0;
    if (count <= keep || size <= 0) continue;
    const removed = count - keep;
    reclaimBytes += size * (removed / count);
    versionsRemoved += removed;
    filesAffected++;
  }
  return { keep, reclaimBytes: Math.round(reclaimBytes), filesAffected, versionsRemoved };
}

// ── Duplicate candidates ───────────────────────────────────────────────────
// Same file name (case-insensitive) AND same byte size in more than one
// place. A heuristic, not a content hash — the UI says "possible duplicates".
export interface DuplicateGroup {
  name: string;
  sizeBytes: number;
  copies: FileEntry[];
  // Bytes that would be freed by keeping a single copy.
  wastedBytes: number;
}

export interface DuplicateSummary {
  groups: DuplicateGroup[];   // largest waste first, capped at `limit`
  totalGroups: number;
  totalWastedBytes: number;
  totalExtraCopies: number;
}

export function findDuplicates(entries: FileEntry[], limit = 50): DuplicateSummary {
  const byKey = new Map<string, FileEntry[]>();
  for (const e of entries) {
    // Empty files are "duplicates" of each other by definition and not useful.
    if (e.sizeBytes <= 0) continue;
    const key = `${e.sizeBytes}|${e.name.toLowerCase()}`;
    const bucket = byKey.get(key);
    if (bucket) bucket.push(e);
    else byKey.set(key, [e]);
  }
  const groups: DuplicateGroup[] = [];
  let totalWastedBytes = 0;
  let totalExtraCopies = 0;
  byKey.forEach((copies) => {
    if (copies.length < 2) return;
    const wastedBytes = copies[0].sizeBytes * (copies.length - 1);
    totalWastedBytes += wastedBytes;
    totalExtraCopies += copies.length - 1;
    groups.push({ name: copies[0].name, sizeBytes: copies[0].sizeBytes, copies, wastedBytes });
  });
  groups.sort((a, b) => b.wastedBytes - a.wastedBytes);
  return { groups: groups.slice(0, limit), totalGroups: groups.length, totalWastedBytes, totalExtraCopies };
}

// ── Top folders ────────────────────────────────────────────────────────────
// Folders ranked by the files that sit DIRECTLY in them. Rolling up to every
// ancestor would just rank the library root first; direct size points at the
// specific folders actually holding the bulk.
export interface FolderUsage {
  path: string;
  fileCount: number;
  sizeBytes: number;        // current versions
  versionSizeBytes: number; // retained older versions
  totalBytes: number;
}

export function topFolders(entries: FileEntry[], limit = 15): FolderUsage[] {
  const byFolder = new Map<string, FolderUsage>();
  for (const e of entries) {
    const slash = e.serverRelativeUrl.lastIndexOf('/');
    const path = slash > 0 ? e.serverRelativeUrl.substring(0, slash) : '/';
    let u = byFolder.get(path);
    if (!u) {
      u = { path, fileCount: 0, sizeBytes: 0, versionSizeBytes: 0, totalBytes: 0 };
      byFolder.set(path, u);
    }
    u.fileCount++;
    u.sizeBytes += e.sizeBytes;
    u.versionSizeBytes += e.versionSizeBytes ?? 0;
    u.totalBytes = u.sizeBytes + u.versionSizeBytes;
  }
  return Array.from(byFolder.values()).sort((a, b) => b.totalBytes - a.totalBytes).slice(0, limit);
}
