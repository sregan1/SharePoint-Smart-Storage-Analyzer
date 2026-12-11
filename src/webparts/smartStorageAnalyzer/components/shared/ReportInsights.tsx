import * as React from 'react';
import { Dropdown, Option, Text, makeStyles, tokens } from '@fluentui/react-components';
import * as strings from 'SmartStorageAnalyzerWebPartStrings';
import { FileEntry } from '../../models/models';
import { estimateVersionTrim, findDuplicates, topFolders } from '../../utils/reportAnalysis';
import { formatBytes } from './formatBytes';
import { formatString } from '../localeUtils';
import { SizeBar } from './SizeBar';

const useStyles = makeStyles({
  grid: {
    display: 'grid',
    gridTemplateColumns: 'repeat(auto-fit, minmax(300px, 1fr))',
    gap: tokens.spacingHorizontalM,
    marginBottom: tokens.spacingVerticalL,
  },
  panel: {
    padding: tokens.spacingVerticalM,
    background: tokens.colorNeutralBackground2,
    borderRadius: tokens.borderRadiusMedium,
    minWidth: 0,
  },
  wide: { gridColumn: '1 / -1' },
  note: { display: 'block', color: tokens.colorNeutralForeground3, fontSize: tokens.fontSizeBase200, marginTop: tokens.spacingVerticalXS },
  row: { padding: `${tokens.spacingVerticalXS} 0`, borderBottom: `1px solid ${tokens.colorNeutralStroke2}` },
  path: { display: 'block', fontFamily: 'monospace', fontSize: tokens.fontSizeBase200, overflowWrap: 'anywhere' },
});

const KEEP_OPTIONS = [1, 5, 10, 25, 50, 100];

export const ReportInsights: React.FC<{
  entries: FileEntry[];
  versionHistoryIncluded: boolean;
}> = ({ entries, versionHistoryIncluded }) => {
  const styles = useStyles();
  const [keep, setKeep] = React.useState(10);

  // Each of these walks every row; memoized so typing in the filter box or
  // toggling an unrelated control doesn't redo them.
  const trim = React.useMemo(() => estimateVersionTrim(entries, keep), [entries, keep]);
  const dupes = React.useMemo(() => findDuplicates(entries), [entries]);
  const folders = React.useMemo(() => topFolders(entries), [entries]);
  const maxFolder = folders.length > 0 ? folders[0].totalBytes : 0;

  return (
    <div className={styles.grid}>
      <div className={styles.panel}>
        <Text weight="semibold" style={{ display: 'block', marginBottom: tokens.spacingVerticalS }}>{strings.Report_Trim_Heading}</Text>
        {!versionHistoryIncluded ? (
          <Text className={styles.note}>{strings.Report_Trim_Unavailable}</Text>
        ) : (
          <>
            <div style={{ display: 'flex', alignItems: 'center', gap: tokens.spacingHorizontalS, flexWrap: 'wrap' }}>
              <Text size={200}>{strings.Report_Trim_KeepLabel}</Text>
              <Dropdown
                size="small"
                style={{ minWidth: '120px' }}
                aria-label={strings.Report_Trim_KeepLabel}
                value={formatString(strings.Report_Trim_KeepOption, { count: keep })}
                selectedOptions={[String(keep)]}
                onOptionSelect={(_, d) => { if (d.optionValue) setKeep(parseInt(d.optionValue, 10)); }}
              >
                {KEEP_OPTIONS.map((n) => (
                  <Option key={n} value={String(n)}>{formatString(strings.Report_Trim_KeepOption, { count: n })}</Option>
                ))}
              </Dropdown>
            </div>
            <Text weight="semibold" style={{ display: 'block', marginTop: tokens.spacingVerticalS, fontSize: tokens.fontSizeBase500, color: tokens.colorBrandForeground1 }}>
              {trim.filesAffected > 0 ? formatBytes(trim.reclaimBytes) : '—'}
            </Text>
            <Text style={{ display: 'block' }}>
              {trim.filesAffected > 0
                ? formatString(strings.Report_Trim_Result, {
                  bytes: formatBytes(trim.reclaimBytes),
                  versions: trim.versionsRemoved.toLocaleString(),
                  files: trim.filesAffected.toLocaleString(),
                })
                : formatString(strings.Report_Trim_None, { count: keep })}
            </Text>
            <Text className={styles.note}>{strings.Report_Trim_Note}</Text>
          </>
        )}
      </div>

      <div className={styles.panel}>
        <Text weight="semibold" style={{ display: 'block', marginBottom: tokens.spacingVerticalS }}>{strings.Report_Dupes_Heading}</Text>
        {dupes.totalGroups === 0 ? (
          <Text>{strings.Report_Dupes_None}</Text>
        ) : (
          <>
            <Text style={{ display: 'block' }}>
              {formatString(strings.Report_Dupes_Summary, {
                groups: dupes.totalGroups.toLocaleString(),
                bytes: formatBytes(dupes.totalWastedBytes),
              })}
            </Text>
            <div style={{ maxHeight: '220px', overflowY: 'auto', marginTop: tokens.spacingVerticalS }}>
              {dupes.groups.map((g) => (
                <details key={`${g.sizeBytes}|${g.name}`} className={styles.row}>
                  <summary style={{ cursor: 'pointer' }}>
                    <Text weight="semibold">{g.name}</Text>
                    <Text className={styles.note} style={{ marginTop: 0 }}>
                      {formatString(strings.Report_Dupes_Copies, {
                        count: g.copies.length, bytes: formatBytes(g.sizeBytes), wasted: formatBytes(g.wastedBytes),
                      })}
                    </Text>
                  </summary>
                  {g.copies.map((c) => (
                    <span key={c.serverRelativeUrl} className={styles.path} title={c.serverRelativeUrl}>{c.serverRelativeUrl}</span>
                  ))}
                </details>
              ))}
            </div>
            {dupes.totalGroups > dupes.groups.length && (
              <Text className={styles.note}>{formatString(strings.Report_Dupes_ShowingTop, { count: dupes.groups.length })}</Text>
            )}
            <Text className={styles.note}>{strings.Report_Dupes_Note}</Text>
          </>
        )}
      </div>

      <div className={`${styles.panel} ${styles.wide}`}>
        <Text weight="semibold" style={{ display: 'block', marginBottom: tokens.spacingVerticalS }}>{strings.Report_Folders_Heading}</Text>
        {folders.map((f) => (
          <div key={f.path} className={styles.row}>
            <div style={{ display: 'flex', justifyContent: 'space-between', gap: tokens.spacingHorizontalM }}>
              <span className={styles.path} title={f.path} style={{ flex: 1 }}>{f.path}</span>
              <Text size={200} style={{ whiteSpace: 'nowrap' }}>
                {formatBytes(f.totalBytes)} · {formatString(strings.Report_Folders_Files, { count: f.fileCount.toLocaleString() })}
              </Text>
            </div>
            <SizeBar value={f.totalBytes} max={maxFolder} />
          </div>
        ))}
        <Text className={styles.note}>{strings.Report_Folders_Note}</Text>
      </div>
    </div>
  );
};
