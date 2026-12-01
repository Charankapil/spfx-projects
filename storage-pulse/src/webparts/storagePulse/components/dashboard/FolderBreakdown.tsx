import * as React from 'react';
import { useMemo, useState } from 'react';
import { DefaultButton, Icon, Pivot, PivotItem, SearchBox, TooltipHost } from '@fluentui/react';
import * as strings from 'StoragePulseWebPartStrings';

import { IScanResult } from '../../models/IScanResult';
import { exportFoldersCsv } from '../../services/ExportService';
import { folderRows, inactiveFolders } from '../../services/folders';
import { formatBytes } from '../../services/formatBytes';
import { encodePath, safeHref } from '../../services/safeData';
import { describeAge, format, thresholdLabel } from '../text';
import styles from './Dashboard.module.scss';
import { formatCompact } from './format';

interface IFolderBreakdownProps {
  result: IScanResult;
  thresholdMonths: number;
  /** Lists the folders not listed yet; absent for people who may not scan. */
  onListAll?: () => void;
}

const COLLAPSED_ROWS = 12;
const PAGE_ROWS = 100;

/**
 * The biggest folders of large libraries, straight from SharePoint's storage
 * metrics: exact sizes, version history and the date of the last change in
 * each, so whole inactive folders stand out without reading their files.
 */
export const FolderBreakdown: React.FC<IFolderBreakdownProps> = ({ result, thresholdMonths, onListAll }) => {
  const [shown, setShown] = useState(COLLAPSED_ROWS);
  const [filter, setFilter] = useState('');
  const [order, setOrder] = useState<'size' | 'tree'>('size');
  const origin = useMemo(() => new URL(result.rootUrl).origin, [result]);
  const rows = useMemo(() => folderRows(result, thresholdMonths), [result, thresholdMonths]);
  const inactive = useMemo(() => inactiveFolders(rows), [rows]);
  const notes = useMemo(
    () =>
      result.libraries
        .filter((l) => l.foldersNote && l.folders && l.folders.length > 0)
        .map((l) => `${l.title}: ${l.foldersNote}`),
    [result]
  );

  // Libraries with more folders than listed, and read libraries whose folders were not listed (small ones).
  const partialLibraries = useMemo(
    () => result.libraries.filter((l) => l.foldersPartial || (!l.folders && l.itemCount > 0 && !l.unscanned)).length,
    [result]
  );
  const manyLibraries = useMemo(() => new Set(rows.map((r) => r.libraryKey)).size > 1, [rows]);
  const listed = useMemo(() => {
    const needle = filter.trim().toLowerCase();
    const matching = needle
      ? rows.filter((r) => r.path.toLowerCase().indexOf(needle) >= 0 || r.libraryTitle.toLowerCase().indexOf(needle) >= 0)
      : rows;
    if (order === 'size') {
      return matching;
    }
    // Tree order: each library, then its folders by path, so subfolders sit under their parent.
    return matching.slice().sort((a, b) => {
      const lib = `${a.webTitle}/${a.libraryTitle}/${a.libraryKey}`.localeCompare(`${b.webTitle}/${b.libraryTitle}/${b.libraryKey}`);
      return lib !== 0 ? lib : a.path.toLowerCase().split('/').join('\u0000').localeCompare(b.path.toLowerCase().split('/').join('\u0000'));
    });
  }, [rows, filter, order]);

  if (rows.length === 0) {
    return null;
  }
  const period = thresholdLabel(thresholdMonths);
  const visible = listed.slice(0, shown);

  return (
    <section className={styles.card} aria-label={strings.FoldersTitle}>
      <div className={styles.cardHeader}>
        <div>
          <h3 className={styles.cardTitle}>{strings.FoldersTitle}</h3>
          <div className={styles.cardSubtitle}>{strings.FoldersSubtitle}</div>
        </div>
        <DefaultButton
          text={strings.ExportList}
          iconProps={{ iconName: 'Download' }}
          onClick={() => exportFoldersCsv(result, thresholdMonths)}
        />
      </div>
      {inactive.folders.length > 0 && (
        <div className={styles.note} role="note">
          <Icon iconName="Archive" className={styles.insightIcon} />
          <span>
            {format(strings.FoldersInactive, {
              count: inactive.folders.length,
              period,
              size: formatBytes(inactive.bytes),
              total: formatBytes(inactive.totalSize),
              files: formatCompact(inactive.files)
            })}
          </span>
        </div>
      )}
      <div className={styles.cardHeader}>
        <SearchBox
          placeholder={strings.FoldersFilter}
          ariaLabel={strings.FoldersFilter}
          value={filter}
          onChange={(_, v) => {
            setFilter(v || '');
            setShown(COLLAPSED_ROWS);
          }}
          styles={{ root: { minWidth: 220, flex: '1 1 220px', maxWidth: 420 } }}
        />
        <Pivot selectedKey={order} onLinkClick={(item) => item && setOrder(item.props.itemKey === 'tree' ? 'tree' : 'size')} headersOnly>
          <PivotItem headerText={strings.FoldersSortSize} itemKey="size" />
          <PivotItem headerText={strings.FoldersSortTree} itemKey="tree" />
        </Pivot>
      </div>
      <div className={styles.tableWrap}>
        <table className={styles.table}>
          <thead>
            <tr>
              <th>{strings.ColFolder}</th>
              <th className={styles.num}>{strings.ColFiles}</th>
              <th className={styles.num}>{strings.ColSize}</th>
              <th className={styles.num}>{strings.ColVersions}</th>
              <th className={styles.num}>{strings.ColLastChange}</th>
            </tr>
          </thead>
          <tbody>
            {visible.map((row) => {
              const href = safeHref(`${row.libraryUrl}/${encodePath(row.path)}`, origin);
              return (
                <tr key={row.key}>
                  <td>
                    <div className={styles.nameCell} style={{ paddingLeft: (row.depth - 1) * 12 }}>
                      {href ? (
                        <a href={href} target="_blank" rel="noopener noreferrer" className={styles.nameLink}>
                          {row.path}
                        </a>
                      ) : (
                        <span className={styles.nameText}>{row.path}</span>
                      )}
                      {row.inactive && <span className={styles.badge}>{strings.Dormant}</span>}
                      {row.childrenUnavailable && (
                        <TooltipHost content={strings.FolderNotOpened}>
                          <span className={styles.warnIcon} tabIndex={0} role="img" aria-label={strings.FolderNotOpened}>
                            <Icon iconName="Info" />
                          </span>
                        </TooltipHost>
                      )}
                    </div>
                    {manyLibraries && (order === 'size' || row.depth === 1) && (
                      <div className={styles.subtle}>
                        {row.webTitle} › {row.libraryTitle}
                      </div>
                    )}
                  </td>
                  <td className={styles.num}>{formatCompact(row.files)}</td>
                  <td className={styles.num}>
                    <strong>{formatBytes(row.bytes)}</strong>
                  </td>
                  <td className={styles.num}>{formatBytes(row.versionBytes)}</td>
                  <td className={styles.num}>{row.ageMonths === undefined ? '–' : describeAge(row.ageMonths)}</td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
      <p className={styles.footnote}>
        {format(strings.FoldersCount, { shown: Math.min(shown, listed.length).toLocaleString(), total: listed.length.toLocaleString() })}
        {notes.length > 0 && ` · ${notes.join(' · ')}`}
      </p>
      {listed.length > shown && (
        <DefaultButton
          className={styles.showAll}
          text={format(strings.FoldersShowMore, { count: Math.min(PAGE_ROWS, listed.length - shown) })}
          onClick={() => setShown(shown + PAGE_ROWS)}
        />
      )}
      {onListAll && partialLibraries > 0 && (
        <DefaultButton
          className={styles.showAll}
          text={strings.FoldersListAll}
          title={format(strings.FoldersListAllHint, { count: partialLibraries })}
          iconProps={{ iconName: 'FolderList' }}
          onClick={onListAll}
        />
      )}
      {shown > COLLAPSED_ROWS && (
        <DefaultButton className={styles.showAll} text={strings.ShowFewer} onClick={() => setShown(COLLAPSED_ROWS)} />
      )}
    </section>
  );
};
