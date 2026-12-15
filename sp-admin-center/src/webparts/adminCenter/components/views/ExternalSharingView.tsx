import * as React from 'react';
import {
  Checkbox,
  ChoiceGroup,
  DefaultButton,
  Dropdown,
  DetailsList,
  DetailsListLayoutMode,
  IColumn,
  Link,
  MessageBar,
  MessageBarType,
  Pivot,
  PivotItem,
  PrimaryButton,
  ProgressIndicator,
  SearchBox,
  SelectionMode,
  TextField
} from '@fluentui/react';
import { CancelledError } from '../../core/SPClient';
import { keepAwake, sleep } from '../../core/timer';
import { downloadCsv } from '../../services/exportCsv';
import { hasScope } from '../../services/GraphApi';
import { fitForExcel, peopleText } from '../../services/siteGroupsExport';
import { ISiteOwners, loadOwnersCache, OWNER_HEADERS, ownerCells, ownersKey, OwnersCache, readSiteOwners, sitesToRead } from '../../services/siteOwners';
import {
  describeEntry,
  FILE_HEADERS,
  fileSharing,
  findSharedFiles,
  GUEST_HEADERS,
  guestCsvRows,
  IFileSharing,
  IGuestRow,
  ISharedFile,
  SHARING_LEVELS,
  siteGuests
} from '../../services/ExternalSharing';
import { formatDate, formatDateTime } from '../../services/format';
import { dropRecords, loadJobRecord, readRecord, saveJobRecord, storeRecord } from '../../services/jobStore';
import { AUDIT_SCOPE } from '../../services/PurviewAudit';
import { lostSession, SESSION_PAUSE } from '../../services/session';
import { csvSites, ICsvSites, ISourceSite } from '../../services/siteSource';
import styles from '../AdminCenter.module.scss';
import { AuditPanel } from '../shared/AuditPanel';
import { useAdmin } from '../shared/context';
import { GraphGate, useGraphScopes } from '../shared/graph';
import { useSiteSource } from '../shared/siteSource';
import { useAutoResume } from '../shared/useAutoResume';
import { Card, Empty, Pill, StatTile, ViewHeader } from '../shared/ui';

type Tab = 'files' | 'sites' | 'report' | 'activity';

/** External sharing: shared files, sharing settings and guests per site, and sharing activity. */
export const ExternalSharingView: React.FC = () => {
  const [tab, setTab] = React.useState<Tab>('files');
  return (
    <div className={styles.view}>
      <ViewHeader title="External sharing" hint="What people outside the organisation can open, which sites allow it and who has been added, and who shared what (audit log)." />
      <Pivot selectedKey={tab} onLinkClick={(i) => i && setTab(i.props.itemKey as Tab)} aria-label="External sharing">
        <PivotItem headerText="Shared files" itemKey="files" />
        <PivotItem headerText="Sites & guests" itemKey="sites" />
        <PivotItem headerText="Sites report (with owners)" itemKey="report" />
        <PivotItem headerText="Sharing activity" itemKey="activity" />
      </Pivot>
      <div style={{ marginTop: 12 }}>
        {tab === 'files' && <SharedFilesTab />}
        {tab === 'sites' && <SitesGuestsTab />}
        {tab === 'report' && <SitesReportTab />}
        {tab === 'activity' && (
          <GraphGate scopes={[AUDIT_SCOPE]} feature="Sharing activity">
            <AuditPanel panel="sharing" presets={['external', 'sharing']} defaultPreset="external" externalOnly />
          </GraphGate>
        )}
      </div>
    </div>
  );
};

// ---- shared files ---------------------------------------------------------------------

const FILES_KEY = 'spAdminCenter.sharedFiles.v1';
const MAX_WHO = 500;
const SHOW_FILES = 2000;

interface IFilesCache {
  at: number;
  files: ISharedFile[];
  truncated: boolean;
  site?: string;
  who: { [url: string]: IFileSharing | { error: string } };
}

const isError = (w: IFileSharing | { error: string } | undefined): w is { error: string } => !!w && 'error' in w;

function whoSummary(w: IFileSharing | { error: string } | undefined): string {
  if (!w) {
    return '';
  }
  if (isError(w)) {
    return `Could not read: ${w.error}`;
  }
  if (!w.unique) {
    return 'Inherits (folder, library or site)';
  }
  const external = w.entries.filter((e) => e.external);
  return (external.length ? external : w.entries).map(describeEntry).join(' | ') || 'No one outside the organisation (search may be behind)';
}

const SharedFilesTab: React.FC = () => {
  const ctx = useAdmin();
  const [cache, setCache] = React.useState<IFilesCache | undefined>();
  const [site, setSite] = React.useState('');
  const [busy, setBusy] = React.useState<string | undefined>();
  const [error, setError] = React.useState<string | undefined>();
  const [kind, setKind] = React.useState<'all' | 'files' | 'folders' | 'anyone'>('all');
  const [query, setQuery] = React.useState('');
  const [open, setOpen] = React.useState<string | undefined>();
  const [csv, setCsv] = React.useState<ICsvSites | undefined>();
  const [onlyCsv, setOnlyCsv] = React.useState(true);
  const stopRef = React.useRef({ stop: false });
  const mounted = React.useRef(true);

  React.useEffect(() => {
    csvSites(ctx.tenant, ctx.homeWebUrl)
      .then((c) => mounted.current && setCsv(c))
      .catch(() => undefined);
    readRecord<IFilesCache>(FILES_KEY)
      .then((c) => {
        if (c && mounted.current && Array.isArray(c.files)) {
          c.files.forEach((f) => (f.modified = f.modified ? new Date(f.modified as unknown as string) : undefined));
          setCache(c);
        }
      })
      .catch(() => undefined);
    return () => {
      mounted.current = false;
      stopRef.current.stop = true;
    };
  }, []);

  const save = (c: IFilesCache): void => {
    void storeRecord(FILES_KEY, c);
    if (mounted.current) {
      setCache({ ...c });
    }
  };

  const find = async (): Promise<void> => {
    setError(undefined);
    const s = site.trim().replace(/\/+$/, '');
    if (s && !/^https:\/\//i.test(s)) {
      setError('The site must be a full address starting with https://');
      return;
    }
    const token = { stop: false };
    stopRef.current = token;
    setBusy('Searching…');
    try {
      const r = await findSharedFiles(ctx.search, ctx.homeWebUrl, { siteUrl: s || undefined, shouldStop: () => token.stop, onProgress: (n) => mounted.current && setBusy(`Searching… ${n.toLocaleString()} found`) });
      save({ at: Date.now(), files: r.files, truncated: r.truncated, site: s || undefined, who: {} });
      ctx.log('External sharing', `${r.files.length} shared files and folders${s ? ` in ${s}` : ''}`, true);
    } catch (e) {
      if (!(e instanceof CancelledError)) {
        setError((e as Error).message || String(e));
      }
    } finally {
      if (mounted.current) {
        setBusy(undefined);
      }
    }
  };

  const loadWho = async (f: ISharedFile, c: IFilesCache): Promise<void> => {
    if (!f.listId || !f.itemId) {
      c.who[f.url] = { error: 'search did not return its list and item id' };
      return;
    }
    try {
      c.who[f.url] = await fileSharing(ctx.client, f.webUrl || f.siteUrl, f.listId, f.itemId);
    } catch (e) {
      if (e instanceof CancelledError) {
        throw e;
      }
      c.who[f.url] = { error: ((e as Error).message || String(e)).substring(0, 160) };
    }
  };

  const showWho = async (f: ISharedFile): Promise<void> => {
    if (!cache) {
      return;
    }
    setOpen(f.url);
    if (cache.who[f.url]) {
      return;
    }
    setBusy(`Reading who can open ${f.title}…`);
    await loadWho(f, cache);
    save(cache);
    setBusy(undefined);
  };

  // Sites of the imported site list (archived and deleted ones are not in it).
  const csvIndex = React.useMemo(() => {
    const m: { [url: string]: ISourceSite } = {};
    (csv ? csv.sites : []).forEach((x) => (m[x.url.replace(/\/+$/, '').toLowerCase()] = x));
    return m;
  }, [csv]);
  const inCsv = (f: ISharedFile): ISourceSite | undefined => csvIndex[f.siteUrl.replace(/\/+$/, '').toLowerCase()];
  const useCsv = !!csv && onlyCsv;
  const allRows = cache ? cache.files : [];
  const rows = useCsv ? allRows.filter((f) => !!inCsv(f)) : allRows;
  const outside = csv ? allRows.filter((f) => !inCsv(f)).length : 0;
  const q = query.trim().toLowerCase();
  const filtered = rows.filter((f) => {
    const w = cache && cache.who[f.url];
    if (kind === 'files' && f.folder) {
      return false;
    }
    if (kind === 'folders' && !f.folder) {
      return false;
    }
    if (kind === 'anyone' && !(w && !isError(w) && w.entries.some((e) => e.how === 'Anyone link'))) {
      return false;
    }
    return !q || [f.title, f.url, f.siteTitle, f.modifiedBy].some((v) => v.toLowerCase().indexOf(q) >= 0);
  });

  const loadAll = async (): Promise<void> => {
    if (!cache) {
      return;
    }
    const todo = filtered.filter((f) => !cache.who[f.url]).slice(0, MAX_WHO);
    if (!todo.length) {
      return;
    }
    const ok = await ctx.confirm({
      title: 'Read who can open them',
      message: `Read the permissions of ${todo.length.toLocaleString()} file${todo.length === 1 ? '' : 's'} and folder${todo.length === 1 ? '' : 's'}${filtered.length - todo.length > MAX_WHO ? ` (the first ${MAX_WHO}; run again for more)` : ''}: about 2 to 4 requests each, one at a time. You can stop at any time; what is read is kept.`,
      confirmText: 'Read them'
    });
    if (!ok) {
      return;
    }
    const token = { stop: false };
    stopRef.current = token;
    try {
      await keepAwake('sharedFiles', async () => {
        for (let i = 0; i < todo.length && !token.stop; i++) {
          setBusy(`Reading who can open them… ${i + 1} of ${todo.length}`);
          await loadWho(todo[i], cache);
          if (i % 10 === 9) {
            save(cache);
          }
          await sleep(200);
        }
      });
    } catch (e) {
      if (!(e instanceof CancelledError)) {
        setError((e as Error).message || String(e));
      }
    } finally {
      save(cache);
      if (mounted.current) {
        setBusy(undefined);
      }
    }
  };

  const exportCsv = async (): Promise<void> => {
    if (!cache) {
      return;
    }
    const owners = await loadOwnersCache().catch(() => ({} as OwnersCache));
    const fitted = fitForExcel(
      FILE_HEADERS.concat(['Site sharing setting (imported list)'], OWNER_HEADERS),
      filtered.map((f) => {
        const c = inCsv(f);
        return [f.title, f.folder ? 'Folder' : f.extension || 'File', f.url, f.siteUrl, (c && c.title) || f.siteTitle, f.modified ? f.modified.toISOString() : '', f.modifiedBy, whoSummary(cache.who[f.url]), c ? (c.sharing ? SHARING_LEVELS[c.sharing] : '') : csv ? 'Not in the imported site list' : ''].concat(ownerCells(owners[ownersKey(f.siteUrl)]));
      })
    );
    downloadCsv('externally-shared-files.csv', fitted.headers, fitted.rows);
  };

  const columns: IColumn[] = [
    {
      key: 'n',
      name: 'Name',
      minWidth: 220,
      isResizable: true,
      onRender: (f: ISharedFile) => (
        <Link href={f.url} target="_blank" rel="noreferrer" title={f.url}>
          {f.folder ? '📁 ' : ''}
          {f.title}
        </Link>
      )
    },
    { key: 's', name: 'Site', minWidth: 140, maxWidth: 220, isResizable: true, onRender: (f: ISharedFile) => <span title={f.siteUrl}>{f.siteTitle || f.siteUrl}</span> },
    { key: 'm', name: 'Modified', minWidth: 90, maxWidth: 100, onRender: (f: ISharedFile) => formatDate(f.modified) },
    { key: 'b', name: 'Modified by', minWidth: 120, maxWidth: 160, isResizable: true, onRender: (f: ISharedFile) => f.modifiedBy },
    {
      key: 'w',
      name: 'Who can open it',
      minWidth: 260,
      isResizable: true,
      onRender: (f: ISharedFile) => {
        const w = cache && cache.who[f.url];
        if (!w) {
          return (
            <Link onClick={() => void showWho(f)} disabled={!!busy}>
              Show
            </Link>
          );
        }
        const anyone = !isError(w) && w.entries.some((e) => e.how === 'Anyone link');
        return (
          <span title={whoSummary(w)}>
            {anyone && <Pill kind="critical">Anyone</Pill>} <Link onClick={() => setOpen(f.url)}>{whoSummary(w)}</Link>
          </span>
        );
      }
    }
  ];

  const opened = open && cache ? cache.files.filter((f) => f.url === open)[0] : undefined;
  const openedWho = opened && cache ? cache.who[opened.url] : undefined;
  const whoCount = cache ? Object.keys(cache.who).length : 0;
  const anyoneCount = cache ? Object.keys(cache.who).filter((u) => { const w = cache.who[u]; return !isError(w) && w.entries.some((e) => e.how === 'Anyone link'); }).length : 0;

  return (
    <>
      <Card title="Files and folders people outside the organisation can open">
        <p className={styles.muted} style={{ marginTop: 0 }}>
          Found through search (one request per 500 results), so it lists what you can open yourself and can be a little behind recent changes. Use “Show” to read exactly who can open an item and how (Anyone link, specific people, direct permission).
          {csv ? ` Matched against the site list imported in the Tenant dashboard (data as of ${formatDateTime(csv.at)}): its titles and sharing settings are used, and items on sites that are not in it (archived, deleted, OneDrive or newer sites) can be left out.` : ''}
        </p>
        <div className={styles.filters}>
          <TextField label="Only this site (optional)" placeholder="https://contoso.sharepoint.com/sites/finance" value={site} onChange={(_, v) => setSite(v || '')} disabled={!!busy} styles={{ root: { width: 420 } }} />
          {csv && <Checkbox label={`Only sites in the imported site list (${csv.sites.length.toLocaleString()} sites)`} checked={onlyCsv} onChange={(_, v) => setOnlyCsv(!!v)} />}
        </div>
        <div className={styles.actions} style={{ marginTop: 10 }}>
          <PrimaryButton iconProps={{ iconName: 'Search' }} onClick={find} disabled={!!busy}>
            Find shared files
          </PrimaryButton>
          {busy && (
            <DefaultButton iconProps={{ iconName: 'Pause' }} onClick={() => (stopRef.current.stop = true)}>
              Stop
            </DefaultButton>
          )}
        </div>
      </Card>
      {error && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline onDismiss={() => setError(undefined)}>
          {error}
        </MessageBar>
      )}
      {busy && <ProgressIndicator label={busy} />}
      {cache && (
        <Card
          title={`${rows.length.toLocaleString()} shared item${rows.length === 1 ? '' : 's'}${cache.site ? ` in ${cache.site}` : ''}${useCsv ? ' on sites of the imported list' : ''} · found ${formatDateTime(new Date(cache.at))}`}
          right={
            <div className={styles.actions}>
              <DefaultButton iconProps={{ iconName: 'People' }} onClick={loadAll} disabled={!!busy || !filtered.some((f) => !cache.who[f.url])}>
                Read who for all shown
              </DefaultButton>
              <PrimaryButton iconProps={{ iconName: 'ExcelDocument' }} onClick={exportCsv} disabled={!filtered.length}>
                Export CSV ({filtered.length.toLocaleString()})
              </PrimaryButton>
            </div>
          }
        >
          {useCsv && outside > 0 && (
            <MessageBar messageBarType={MessageBarType.info}>
              {outside.toLocaleString()} item{outside === 1 ? '' : 's'} on sites that are not in the imported site list {outside === 1 ? 'is' : 'are'} left out (untick “Only sites in the imported site list” to see {outside === 1 ? 'it' : 'them'}).
            </MessageBar>
          )}
          {cache.truncated && <MessageBar messageBarType={MessageBarType.warning}>Only the first {rows.length.toLocaleString()} were read; narrow it to one site for the rest.</MessageBar>}
          <div className={styles.statGrid}>
            <StatTile icon="Page" label="Files" value={rows.filter((f) => !f.folder).length.toLocaleString()} tone="brand" onClick={() => setKind('files')} />
            <StatTile icon="FabricFolder" label="Folders" value={rows.filter((f) => f.folder).length.toLocaleString()} onClick={() => setKind('folders')} />
            <StatTile icon="Globe" label="Sites" value={new Set(rows.map((f) => f.siteUrl.toLowerCase())).size.toLocaleString()} />
            <StatTile icon="Link" label="With an Anyone link" value={anyoneCount.toLocaleString()} sub={`of ${whoCount.toLocaleString()} read`} tone={anyoneCount ? 'critical' : 'good'} onClick={() => setKind('anyone')} />
          </div>
          <div className={styles.filters} style={{ marginTop: 10 }}>
            <ChoiceGroup
              selectedKey={kind}
              options={[
                { key: 'all', text: 'All' },
                { key: 'files', text: 'Files' },
                { key: 'folders', text: 'Folders' },
                { key: 'anyone', text: 'Anyone links (read ones)' }
              ]}
              onChange={(_, o) => o && setKind(o.key as typeof kind)}
              styles={{ flexContainer: { display: 'flex', gap: 16 } }}
            />
            <SearchBox placeholder="Find a file, site or person" value={query} onChange={(_, v) => setQuery(v || '')} styles={{ root: { width: 300 } }} />
          </div>
          {opened && openedWho && (
            <MessageBar messageBarType={isError(openedWho) ? MessageBarType.error : MessageBarType.info} isMultiline onDismiss={() => setOpen(undefined)}>
              <strong>{opened.title}</strong>
              {isError(openedWho) ? (
                <div>Could not read: {openedWho.error}</div>
              ) : (
                <>
                  {openedWho.entries.map((e, i) => (
                    <div key={i}>
                      {e.external ? '⚠ ' : ''}
                      {describeEntry(e)}
                    </div>
                  ))}
                  {openedWho.notes.map((n, i) => (
                    <div key={'n' + i} className={styles.muted}>
                      {n}
                    </div>
                  ))}
                </>
              )}
            </MessageBar>
          )}
          {filtered.length ? (
            <>
              <DetailsList items={filtered.slice(0, SHOW_FILES)} columns={columns} selectionMode={SelectionMode.none} layoutMode={DetailsListLayoutMode.justified} compact />
              {filtered.length > SHOW_FILES && <p className={styles.muted}>Showing {SHOW_FILES.toLocaleString()} of {filtered.length.toLocaleString()}; the export has all of them.</p>}
            </>
          ) : (
            <Empty text={rows.length ? 'Nothing matches these filters.' : 'Nothing is shared outside the organisation (in what search shows you).'} />
          )}
        </Card>
      )}
    </>
  );
};

// ---- sites & guests ----------------------------------------------------------------------

const JOB_KEY = 'spAdminCenter.guestScan.job.v1';
const SITES_KEY = 'spAdminCenter.guestScan.sites.v1';
const SAVE_EVERY_MS = 5000;
const GENTLE_PAUSE_MS = 300;
const MAX_FAILS_IN_A_ROW = 8;
const SHOW_GUESTS = 2000;
const LEVEL_TONE: Array<'good' | 'warning' | 'critical' | 'brand' | undefined> = [undefined, 'good', undefined, 'warning', 'critical'];

interface IGuestJob {
  v: 1;
  id: string;
  from: string;
  speed: 'gentle' | 'normal';
  next: number;
  pending: number[];
  rows: IGuestRow[];
  failed: Array<{ i: number; error: string }>;
  /** Sharing setting per site index (from the CSV), when known. */
  sharing?: number[];
  started: number;
  saved: number;
  finished: boolean;
  total: number;
  autoResume?: boolean;
}

type SiteRef = { url: string; title: string };

function remainingGuests(j: IGuestJob): number[] {
  const out = j.pending.slice();
  for (let i = j.next; i < j.total; i++) {
    out.push(i);
  }
  return out;
}

const SitesGuestsTab: React.FC = () => {
  const ctx = useAdmin();
  const source = useSiteSource();
  const [csv, setCsv] = React.useState<ICsvSites | undefined | null>(null);
  const [level, setLevel] = React.useState<number | undefined>();
  const [siteFilter, setSiteFilter] = React.useState('');
  const [skipOff, setSkipOff] = React.useState(true);
  const [speed, setSpeed] = React.useState<'gentle' | 'normal'>('gentle');
  const [job, setJob] = React.useState<IGuestJob | undefined>();
  const sitesRef = React.useRef<SiteRef[]>([]);
  const [loadingSaved, setLoadingSaved] = React.useState(true);
  const [waiting, setWaiting] = React.useState(false);
  const [running, setRunning] = React.useState(false);
  const [busy, setBusy] = React.useState<string | undefined>();
  const [message, setMessage] = React.useState<{ kind: MessageBarType; text: string } | undefined>();
  const [, setTick] = React.useState(0);
  const [query, setQuery] = React.useState('');
  const runRef = React.useRef<{ stop: boolean; user?: boolean }>({ stop: true });
  const jobRef = React.useRef<IGuestJob | undefined>();
  jobRef.current = job;
  const mounted = React.useRef(true);

  React.useEffect(() => {
    csvSites(ctx.tenant, ctx.homeWebUrl)
      .then((r) => mounted.current && setCsv(r))
      .catch(() => mounted.current && setCsv(undefined));
    loadJobRecord<IGuestJob>(JOB_KEY, SITES_KEY)
      .then((saved) => {
        if (saved && mounted.current && !jobRef.current) {
          sitesRef.current = saved.sites;
          setJob(saved.job);
          setWaiting(!!saved.job.autoResume && !saved.job.finished);
        }
      })
      .catch(() => undefined)
      .then(() => mounted.current && setLoadingSaved(false));
    const onUnload = (): void => {
      if (jobRef.current) {
        void saveJobRecord(JOB_KEY, SITES_KEY, jobRef.current);
      }
    };
    window.addEventListener('beforeunload', onUnload);
    return () => {
      mounted.current = false;
      runRef.current.stop = true;
      onUnload();
      window.removeEventListener('beforeunload', onUnload);
    };
  }, []);

  useAutoResume(ctx.client, ctx.homeWebUrl, waiting && !running && !!job && !job.finished, () => {
    if (jobRef.current && !jobRef.current.finished) {
      void run(jobRef.current);
    }
  });

  const run = async (j: IGuestJob): Promise<void> => {
    const sites = sitesRef.current;
    const token = { stop: false, reason: undefined as string | undefined, session: false, user: false };
    runRef.current = token;
    setWaiting(false);
    setRunning(true);
    setMessage(undefined);
    j.autoResume = true;
    const queue = remainingGuests(j);
    j.pending = [];
    let failsInARow = 0;
    let lastSave = 0;
    const persist = (force: boolean): void => {
      if (force || Date.now() - lastSave > SAVE_EVERY_MS) {
        lastSave = Date.now();
        void saveJobRecord(JOB_KEY, SITES_KEY, j);
      }
      if (mounted.current) {
        setTick((t) => t + 1);
      }
    };
    const worker = async (): Promise<void> => {
      while (!token.stop) {
        const i = queue.shift();
        if (i === undefined) {
          return;
        }
        j.pending.push(i);
        if (i >= j.next) {
          j.next = i + 1;
        }
        try {
          const rows = await siteGuests(ctx.client, { ...sites[i], sharing: j.sharing ? j.sharing[i] : undefined });
          rows.forEach((r) => j.rows.push(r));
          j.failed = j.failed.filter((f) => f.i !== i);
          failsInARow = 0;
        } catch (e) {
          if (e instanceof CancelledError) {
            token.stop = true;
            persist(true);
            return;
          }
          if (await lostSession(ctx.client, ctx.homeWebUrl, e)) {
            token.stop = true;
            token.session = true;
            persist(true);
            return;
          }
          const err = ((e as Error).message || String(e)).substring(0, 160);
          j.failed = j.failed.filter((f) => f.i !== i).concat({ i, error: err });
          failsInARow = /403|404|access denied|not found/i.test(err) ? 0 : failsInARow + 1;
          if (failsInARow >= MAX_FAILS_IN_A_ROW) {
            token.stop = true;
            token.reason = `Paused after ${MAX_FAILS_IN_A_ROW} errors in a row (last: ${err}). Check your connection or sign-in, then Resume.`;
          }
        }
        j.pending = j.pending.filter((x) => x !== i);
        persist(false);
        if (j.speed === 'gentle' && !token.stop) {
          await sleep(GENTLE_PAUSE_MS);
        }
      }
    };
    await keepAwake('guestScan', () => Promise.all(j.speed === 'gentle' ? [worker()] : [worker(), worker()]));
    j.finished = !queue.length && !j.pending.length;
    j.autoResume = !j.finished && !token.user && (token.session || !token.reason);
    persist(true);
    ctx.log('Guests per site', `${j.next - j.pending.length} of ${j.total} sites, ${j.rows.length} guest entries`, true);
    if (mounted.current) {
      setRunning(false);
      if (token.session) {
        setMessage({ kind: MessageBarType.warning, text: SESSION_PAUSE });
        setWaiting(true);
      } else if (token.reason) {
        setMessage({ kind: MessageBarType.warning, text: token.reason });
      } else if (j.finished) {
        setMessage({ kind: MessageBarType.success, text: `Finished: ${j.rows.length.toLocaleString()} guest entries in ${new Set(j.rows.map((r) => r.siteUrl)).size.toLocaleString()} of ${j.total.toLocaleString()} sites${j.failed.length ? `; ${j.failed.length} site${j.failed.length === 1 ? '' : 's'} could not be read (Retry failed)` : ''}.` });
      } else {
        setMessage({ kind: MessageBarType.info, text: 'Stopped. Progress is saved: Resume carries on from here, even after closing the page.' });
      }
    }
  };

  const start = async (): Promise<void> => {
    setMessage(undefined);
    setBusy('Preparing…');
    try {
      const src = await source.load(siteFilter.trim().toLowerCase(), setBusy);
      // Sites the imported list says allow no external sharing cannot have guests with access.
      const off = skipOff ? src.sites.filter((s) => s.sharing === 1).length : 0;
      if (off) {
        src.sites = src.sites.filter((s) => s.sharing !== 1);
        src.from += `; ${off.toLocaleString()} site${off === 1 ? '' : 's'} with external sharing off left out`;
      }
      if (!src.sites.length) {
        setMessage({ kind: MessageBarType.warning, text: 'No sites match.' });
        return;
      }
      const n = src.sites.length;
      const ok = await ctx.confirm({
        title: 'Find guests per site',
        message: `List the external people added to ${n.toLocaleString()} site collection${n === 1 ? '' : 's'} (${src.from}): one request per site, plus one where guests are found. ${speed === 'gentle' ? 'Gentle: one site at a time.' : 'Normal: two sites at a time.'} Progress is saved, so you can stop, close the page and resume later.`,
        confirmText: 'Start'
      });
      if (!ok) {
        return;
      }
      const sharing = src.sites.some((s) => s.sharing !== undefined) ? src.sites.map((s) => s.sharing || 0) : undefined;
      const j: IGuestJob = { v: 1, id: String(Date.now()), from: src.from, speed, next: 0, pending: [], rows: [], failed: [], sharing, started: Date.now(), saved: Date.now(), finished: false, total: n };
      sitesRef.current = src.sites.map((s) => ({ url: s.url, title: s.title }));
      await saveJobRecord(JOB_KEY, SITES_KEY, j, sitesRef.current);
      setJob(j);
      setBusy(undefined);
      await run(j);
    } catch (e) {
      setMessage({ kind: MessageBarType.error, text: (e as Error).message || String(e) });
    } finally {
      setBusy(undefined);
    }
  };

  const retryFailed = async (): Promise<void> => {
    if (job && job.failed.length) {
      job.pending = job.pending.concat(job.failed.map((f) => f.i));
      job.failed = [];
      job.finished = false;
      await run(job);
    }
  };

  const discard = async (): Promise<void> => {
    const ok = await ctx.confirm({ title: 'Discard the scan', message: 'Remove the saved progress and results of this scan from this browser? Export first if you need them.', confirmText: 'Discard', danger: true });
    if (ok) {
      await dropRecords([JOB_KEY, SITES_KEY]);
      setJob(undefined);
      setWaiting(false);
      sitesRef.current = [];
      setMessage(undefined);
    }
  };

  const exportGuests = async (name: string): Promise<void> => {
    const owners = await loadOwnersCache().catch(() => ({} as OwnersCache));
    const rowsOut = guestCsvRows(shownGuests).map((r, k) => r.concat(ownerCells(owners[ownersKey(shownGuests[k].siteUrl)])));
    const fitted = fitForExcel(GUEST_HEADERS.concat(OWNER_HEADERS), rowsOut);
    downloadCsv(name, fitted.headers, fitted.rows);
  };

  // Sharing settings from the CSV.
  const csvAll = csv ? csv.sites : [];
  const counts = [0, 1, 2, 3, 4].map((l) => csvAll.filter((s) => (s.sharing || 0) === l).length);
  const levelSites = level === undefined ? [] : csvAll.filter((s) => (s.sharing || 0) === level);

  const guests = job ? job.rows : [];
  const q = query.trim().toLowerCase();
  const shownGuests = guests.filter((r) => !q || [r.name, r.email, r.login, r.siteUrl, r.siteTitle, r.how].some((v) => v.toLowerCase().indexOf(q) >= 0));
  const processed = job ? job.next - job.pending.length : 0;
  const canEdit = !running && !busy && !loadingSaved;

  const guestColumns: IColumn[] = [
    { key: 'g', name: 'Guest', minWidth: 160, maxWidth: 220, isResizable: true, onRender: (r: IGuestRow) => <span title={r.login}>{r.name}</span> },
    { key: 'e', name: 'E-mail', minWidth: 180, maxWidth: 240, isResizable: true, onRender: (r: IGuestRow) => r.email },
    { key: 's', name: 'Site', minWidth: 160, maxWidth: 240, isResizable: true, onRender: (r: IGuestRow) => <span title={r.siteUrl}>{r.siteTitle || r.siteUrl}</span> },
    { key: 'l', name: 'Site sharing', minWidth: 110, maxWidth: 160, onRender: (r: IGuestRow) => (r.sharing ? SHARING_LEVELS[r.sharing] : '') },
    { key: 'h', name: 'How they have access', minWidth: 220, isResizable: true, onRender: (r: IGuestRow) => <span title={r.how}>{r.how}</span> }
  ];

  return (
    <>
      <Card title="External sharing setting per site">
        {csv === null ? (
          <p className={styles.muted}>Reading the imported CSV…</p>
        ) : !csv ? (
          <Empty text="No CSV imported yet. Import the SharePoint admin center “Active sites” export (or your flow’s CSV) in Tenant dashboard: its “External sharing” column gives every site’s setting without any request to the sites." />
        ) : !csv.sharingKnown ? (
          <MessageBar messageBarType={MessageBarType.info} isMultiline>
            The CSV imported on {formatDate(csv.at)} has no external sharing column. The SharePoint admin center “Active sites” export includes one (“External sharing”); a flow or PowerShell export can add <code>SharingCapability</code> from Get-SPOSite. Import it again in Tenant dashboard and choose that column. (This page cannot read the setting live: SharePoint keeps it in the admin center, which only PowerShell or the admin center itself can read.)
          </MessageBar>
        ) : (
          <>
            <p className={styles.muted} style={{ marginTop: 0 }}>
              From the CSV imported on {formatDate(csv.at)}{csv.file ? ` (${csv.file})` : ''}; {csvAll.length.toLocaleString()} active sites. Click a tile to list its sites.
            </p>
            <div className={styles.statGrid}>
              {[4, 3, 2, 1, 0].map((l) => (counts[l] || l > 0 ? <StatTile key={l} icon={l === 4 ? 'Globe' : l === 1 ? 'Lock' : 'People'} label={SHARING_LEVELS[l]} value={counts[l].toLocaleString()} tone={counts[l] ? LEVEL_TONE[l] : undefined} onClick={() => setLevel(level === l ? undefined : l)} /> : null))}
            </div>
            {level !== undefined && (
              <div style={{ marginTop: 10 }}>
                <div className={styles.actions}>
                  <strong>
                    {SHARING_LEVELS[level]}: {levelSites.length.toLocaleString()} site{levelSites.length === 1 ? '' : 's'}
                  </strong>
                  <DefaultButton iconProps={{ iconName: 'ExcelDocument' }} onClick={() => downloadCsv(`sites-sharing-${SHARING_LEVELS[level].replace(/\W+/g, '-').toLowerCase()}.csv`, ['Site URL', 'Site title', 'External sharing'], levelSites.map((s) => [s.url, s.title, SHARING_LEVELS[s.sharing || 0]]))} disabled={!levelSites.length}>
                    Export
                  </DefaultButton>
                  <DefaultButton iconProps={{ iconName: 'ExcelDocument' }} onClick={() => downloadCsv('sites-sharing-all.csv', ['Site URL', 'Site title', 'External sharing'], csvAll.map((s) => [s.url, s.title, SHARING_LEVELS[s.sharing || 0]]))}>
                    Export all sites
                  </DefaultButton>
                </div>
                <DetailsList
                  items={levelSites.slice(0, 500)}
                  columns={[
                    { key: 't', name: 'Site', minWidth: 200, isResizable: true, onRender: (s: SiteRef) => s.title },
                    { key: 'u', name: 'Address', minWidth: 300, isResizable: true, onRender: (s: SiteRef) => <Link href={s.url} target="_blank" rel="noreferrer">{s.url}</Link> }
                  ]}
                  selectionMode={SelectionMode.none}
                  compact
                />
                {levelSites.length > 500 && <p className={styles.muted}>Showing 500 of {levelSites.length.toLocaleString()}; the export has all of them.</p>}
              </div>
            )}
          </>
        )}
      </Card>

      <Card title="Guests per site">
        <p className={styles.muted} style={{ marginTop: 0 }}>
          Lists every external person added to each site collection and how: SharePoint group, direct permission, sharing links, or site admin. One request per site (plus one where guests are found). You need access to the sites; the ones you cannot open are listed as failed.
        </p>
        {source.render(!canEdit, '')}
        {csv && csv.sharingKnown && (
          <Checkbox
            label={`Skip sites whose external sharing is off in the imported list (“Only people in your organization”: ${counts[1].toLocaleString()} sites)`}
            checked={skipOff}
            onChange={(_, v) => setSkipOff(!!v)}
            disabled={!canEdit}
            styles={{ root: { marginTop: 8 } }}
          />
        )}
        <div className={styles.filters}>
          <TextField label="Only sites whose title or address contains (optional)" value={siteFilter} onChange={(_, v) => setSiteFilter(v || '')} disabled={!canEdit} styles={{ root: { width: 340 } }} />
          <ChoiceGroup
            label="Speed"
            selectedKey={speed}
            options={[
              { key: 'gentle', text: 'Gentle (recommended)' },
              { key: 'normal', text: 'Normal: two sites at a time' }
            ]}
            onChange={(_, o) => o && setSpeed(o.key as 'gentle' | 'normal')}
            disabled={!canEdit}
          />
        </div>
        <div className={styles.actions} style={{ marginTop: 10 }}>
          <PrimaryButton iconProps={{ iconName: 'Search' }} onClick={start} disabled={!canEdit}>
            Find guests
          </PrimaryButton>
        </div>
      </Card>

      {busy && <ProgressIndicator label={busy} />}
      {message && (
        <MessageBar messageBarType={message.kind} isMultiline onDismiss={() => setMessage(undefined)}>
          {message.text}
        </MessageBar>
      )}

      {job && (
        <Card
          title="Guests found"
          right={
            <div className={styles.actions}>
              {running ? (
                <DefaultButton
                  iconProps={{ iconName: 'Pause' }}
                  onClick={() => {
                    runRef.current.user = true;
                    runRef.current.stop = true;
                  }}
                >
                  Stop (resume later)
                </DefaultButton>
              ) : (
                <>
                  {!job.finished && (
                    <PrimaryButton iconProps={{ iconName: 'Play' }} onClick={() => run(job)} disabled={loadingSaved}>
                      Resume
                    </PrimaryButton>
                  )}
                  {job.failed.length > 0 && (
                    <DefaultButton iconProps={{ iconName: 'Refresh' }} onClick={retryFailed}>
                      Retry {job.failed.length} failed
                    </DefaultButton>
                  )}
                  <DefaultButton onClick={discard}>Discard</DefaultButton>
                </>
              )}
              <PrimaryButton iconProps={{ iconName: 'ExcelDocument' }} onClick={() => void exportGuests(`guests-per-site${job.finished ? '' : '-partial'}.csv`)} disabled={!shownGuests.length}>
                Export CSV ({shownGuests.length.toLocaleString()})
              </PrimaryButton>
            </div>
          }
        >
          <ProgressIndicator
            label={`${processed.toLocaleString()} of ${job.total.toLocaleString()} sites checked${running ? '' : job.finished ? ' (finished)' : ' (stopped)'}`}
            description={`Started ${formatDateTime(new Date(job.started))} · saved ${formatDateTime(new Date(job.saved))} · sites ${job.from}`}
            percentComplete={job.total ? processed / job.total : undefined}
          />
          <div className={styles.statGrid} style={{ marginTop: 10 }}>
            <StatTile icon="People" label="Guests (distinct)" value={new Set(guests.map((r) => r.login.toLowerCase())).size.toLocaleString()} tone="brand" />
            <StatTile icon="Globe" label="Sites with guests" value={new Set(guests.map((r) => r.siteUrl)).size.toLocaleString()} />
            <StatTile icon="Contact" label="Guest entries" value={guests.length.toLocaleString()} />
            <StatTile
              icon="Warning"
              label="Sites not read"
              value={job.failed.length.toLocaleString()}
              tone={job.failed.length ? 'warning' : undefined}
              onClick={job.failed.length ? () => downloadCsv('guests-failed-sites.csv', ['Site URL', 'Site title', 'Error'], job.failed.map((f) => [sitesRef.current[f.i] ? sitesRef.current[f.i].url : '', sitesRef.current[f.i] ? sitesRef.current[f.i].title : '', f.error])) : undefined}
            />
          </div>
          <div className={styles.filters} style={{ marginTop: 10 }}>
            <SearchBox placeholder="Find a guest, domain or site" value={query} onChange={(_, v) => setQuery(v || '')} styles={{ root: { width: 300 } }} />
          </div>
          {shownGuests.length ? (
            <>
              <DetailsList items={shownGuests.slice(0, SHOW_GUESTS)} columns={guestColumns} selectionMode={SelectionMode.none} layoutMode={DetailsListLayoutMode.justified} compact />
              {shownGuests.length > SHOW_GUESTS && <p className={styles.muted}>Showing {SHOW_GUESTS.toLocaleString()} of {shownGuests.length.toLocaleString()}; the export has all of them.</p>}
            </>
          ) : (
            <Empty text={guests.length ? 'Nothing matches.' : running ? 'No guests found yet.' : 'No guests found.'} />
          )}
        </Card>
      )}
    </>
  );
};

// ---- sites report (with owners) ----------------------------------------------------------

interface IReportSite {
  url: string;
  title: string;
  sharing: number;
  files: number;
  folders: number;
  anyone: number;
  externalPeople: string[];
  guests: string[];
  why: string[];
}

const SHOW_REPORT = 2000;

const REPORT_HEADERS = ['Site URL', 'Site title', 'External sharing setting', 'Why listed', 'Shared files', 'Shared folders', 'With an Anyone link (read)', 'Guests (count)', 'Guests', 'External people in shared files'];

/** Every site the other tabs found something on, with its owners. */
const SitesReportTab: React.FC = () => {
  const ctx = useAdmin();
  const access = useGraphScopes();
  const graphOk = !!access.scopes && hasScope(access.scopes, 'Group.Read.All');
  const [files, setFiles] = React.useState<IFilesCache | undefined>();
  const [guests, setGuests] = React.useState<{ job: IGuestJob; sites: SiteRef[] } | undefined>();
  const [csv, setCsv] = React.useState<ICsvSites | undefined>();
  const [owners, setOwners] = React.useState<OwnersCache>({});
  const [loading, setLoading] = React.useState(true);
  const [also, setAlso] = React.useState(0);
  const [onlyNoOwner, setOnlyNoOwner] = React.useState(false);
  const [query, setQuery] = React.useState('');
  const [busy, setBusy] = React.useState<string | undefined>();
  const [error, setError] = React.useState<string | undefined>();
  const stopRef = React.useRef({ stop: false });
  const mounted = React.useRef(true);

  React.useEffect(() => {
    Promise.all([
      readRecord<IFilesCache>(FILES_KEY).catch(() => undefined),
      loadJobRecord<IGuestJob>(JOB_KEY, SITES_KEY).catch(() => undefined),
      csvSites(ctx.tenant, ctx.homeWebUrl).catch(() => undefined),
      loadOwnersCache().catch(() => ({} as OwnersCache))
    ]).then(([f, g, c, o]) => {
      if (!mounted.current) {
        return;
      }
      setFiles(f && Array.isArray(f.files) ? f : undefined);
      setGuests(g);
      setCsv(c);
      setOwners(o);
      setLoading(false);
    });
    return () => {
      mounted.current = false;
      stopRef.current.stop = true;
    };
  }, []);

  const sites = React.useMemo((): IReportSite[] => {
    const map: { [k: string]: IReportSite } = {};
    const levelOf: { [k: string]: number } = {};
    const titleOf: { [k: string]: string } = {};
    (csv ? csv.sites : []).forEach((s) => {
      levelOf[ownersKey(s.url)] = s.sharing || 0;
      titleOf[ownersKey(s.url)] = s.title;
    });
    const site = (url: string, title: string): IReportSite => {
      const k = ownersKey(url);
      if (!map[k]) {
        map[k] = { url: url.replace(/\/+$/, ''), title: title || titleOf[k] || url, sharing: levelOf[k] || 0, files: 0, folders: 0, anyone: 0, externalPeople: [], guests: [], why: [] };
      }
      return map[k];
    };
    const addWhy = (r: IReportSite, w: string): void => {
      if (r.why.indexOf(w) < 0) {
        r.why.push(w);
      }
    };
    (files ? files.files : []).forEach((f) => {
      if (!f.siteUrl) {
        return;
      }
      const r = site(f.siteUrl, f.siteTitle);
      addWhy(r, 'Shared files');
      if (f.folder) {
        r.folders++;
      } else {
        r.files++;
      }
      const w = files && files.who[f.url];
      if (w && !isError(w)) {
        if (w.entries.some((e) => e.how === 'Anyone link')) {
          r.anyone++;
        }
        w.entries.forEach((e) => e.people.filter((p) => p.external).forEach((p) => {
          const label = p.name;
          if (r.externalPeople.indexOf(label) < 0) {
            r.externalPeople.push(label);
          }
        }));
      }
    });
    (guests ? guests.job.rows : []).forEach((g) => {
      const r = site(g.siteUrl, g.siteTitle);
      addWhy(r, 'Guests');
      const label = g.email ? `${g.name} <${g.email}>` : g.name;
      if (r.guests.indexOf(label) < 0) {
        r.guests.push(label);
      }
    });
    if (also && csv) {
      csv.sites.filter((s) => (s.sharing || 0) >= also).forEach((s) => addWhy(site(s.url, s.title), `Setting: ${SHARING_LEVELS[s.sharing || 0]}`));
    }
    return Object.keys(map).map((k) => map[k]).sort((a, b) => b.anyone - a.anyone || b.guests.length - a.guests.length || b.files + b.folders - (a.files + a.folders) || a.url.localeCompare(b.url));
  }, [files, guests, csv, also]);

  const q = query.trim().toLowerCase();
  const shown = sites.filter((r) => {
    const o = owners[ownersKey(r.url)];
    if (onlyNoOwner && !(o && o.from && !o.owners.length)) {
      return false;
    }
    return !q || [r.url, r.title, o ? peopleText(o.owners) : ''].some((v) => v.toLowerCase().indexOf(q) >= 0);
  });
  const missing = sitesToRead(shown.map((r) => r.url), owners);

  const readOwners = async (): Promise<void> => {
    if (!missing.length) {
      return;
    }
    const ok = await ctx.confirm({
      title: 'Read site owners',
      message: `Read the owners and site collection admins of ${missing.length.toLocaleString()} site${missing.length === 1 ? '' : 's'}: 2 to 3 requests each, one site at a time${graphOk ? ', plus one Microsoft Graph request per 20 Microsoft 365 groups' : ''}. You can stop at any time; what is read is kept for a week.`,
      confirmText: 'Read owners'
    });
    if (!ok) {
      return;
    }
    const token = { stop: false };
    stopRef.current = token;
    setError(undefined);
    const cache = { ...owners };
    try {
      await keepAwake('siteOwners', () =>
        readSiteOwners(ctx.client, ctx.api, graphOk ? ctx.graph : undefined, missing, cache, {
          shouldStop: () => token.stop,
          onProgress: (d, t) => {
            if (mounted.current) {
              setBusy(`Reading site owners… ${d.toLocaleString()} of ${t.toLocaleString()}`);
              if (d % 10 === 0) {
                setOwners({ ...cache });
              }
            }
          }
        })
      );
      ctx.log('External sharing: site owners', `${missing.length} sites`, true);
    } catch (e) {
      if (!(e instanceof CancelledError)) {
        setError((e as Error).message || String(e));
      }
    } finally {
      if (mounted.current) {
        setOwners({ ...cache });
        setBusy(undefined);
      }
    }
  };

  const exportCsv = (): void => {
    const rows = shown.map((r) =>
      [
        r.url,
        r.title,
        r.sharing ? SHARING_LEVELS[r.sharing] : '',
        r.why.join(', '),
        String(r.files),
        String(r.folders),
        String(r.anyone),
        String(r.guests.length),
        r.guests.join('; '),
        r.externalPeople.join('; ')
      ].concat(ownerCells(owners[ownersKey(r.url)]))
    );
    const fitted = fitForExcel(REPORT_HEADERS.concat(OWNER_HEADERS), rows);
    downloadCsv(`external-sharing-sites-with-owners-${new Date().toISOString().substring(0, 10)}.csv`, fitted.headers, fitted.rows);
  };

  const ownerText = (o: ISiteOwners | undefined, admins: boolean): React.ReactNode => {
    if (!o) {
      return <span className={styles.muted}>not read</span>;
    }
    const people = admins ? o.admins : o.owners;
    if (!admins && o.from && !people.length) {
      return <Pill kind="critical">No owners</Pill>;
    }
    const t = peopleText(people);
    return <span title={t + (o.error && !admins ? ` (${o.error})` : '')}>{people.map((p) => p.displayName).join(', ') || (o.error && !admins ? o.error : '')}</span>;
  };

  const columns: IColumn[] = [
    { key: 's', name: 'Site', minWidth: 180, maxWidth: 260, isResizable: true, onRender: (r: IReportSite) => <Link href={r.url} target="_blank" rel="noreferrer" title={r.url}>{r.title}</Link> },
    { key: 'l', name: 'Sharing setting', minWidth: 110, maxWidth: 150, isResizable: true, onRender: (r: IReportSite) => (r.sharing ? SHARING_LEVELS[r.sharing] : '') },
    { key: 'f', name: 'Shared items', minWidth: 80, maxWidth: 90, onRender: (r: IReportSite) => (r.files + r.folders ? (r.files + r.folders).toLocaleString() : '') },
    { key: 'a', name: 'Anyone links', minWidth: 80, maxWidth: 90, onRender: (r: IReportSite) => (r.anyone ? <Pill kind="critical">{r.anyone}</Pill> : '') },
    { key: 'g', name: 'Guests', minWidth: 60, maxWidth: 70, onRender: (r: IReportSite) => (r.guests.length ? <span title={r.guests.join('; ')}>{r.guests.length}</span> : '') },
    { key: 'o', name: 'Site owners', minWidth: 200, isResizable: true, onRender: (r: IReportSite) => ownerText(owners[ownersKey(r.url)], false) },
    { key: 'd', name: 'Site admins', minWidth: 160, isResizable: true, onRender: (r: IReportSite) => ownerText(owners[ownersKey(r.url)], true) }
  ];

  if (loading) {
    return <ProgressIndicator label="Reading the saved results…" />;
  }
  const noSource = !files && !guests;
  const readCount = shown.filter((r) => owners[ownersKey(r.url)]).length;
  const noOwner = sites.filter((r) => { const o = owners[ownersKey(r.url)]; return o && o.from && !o.owners.length; }).length;

  return (
    <>
      <Card title="Sites with external sharing, and who owns them">
        <p className={styles.muted} style={{ marginTop: 0 }}>
          Every site collection where <strong>Shared files</strong> found items shared outside the organisation or the <strong>Sites &amp; guests</strong> scan found guests
          {files ? ` (files found ${formatDateTime(new Date(files.at))}` : ''}
          {files && guests ? '; ' : files ? ')' : guests ? ' (' : ''}
          {guests ? `guests scan of ${formatDateTime(new Date(guests.job.started))})` : ''}, with its owners and site collection admins. Owners of Microsoft 365 group sites come from the group; others from the site’s Owners group.
        </p>
        {noSource && <MessageBar messageBarType={MessageBarType.info}>Run “Find shared files” or the guests scan first (or include sites by their sharing setting below).</MessageBar>}
        <div className={styles.filters}>
          <Dropdown
            className={styles.field}
            label="Also include sites whose sharing setting is"
            selectedKey={also}
            options={[
              { key: 0, text: 'Only sites found by the other tabs' },
              { key: 4, text: 'Anyone' },
              { key: 3, text: 'Anyone or New and existing guests' },
              { key: 2, text: 'Any external sharing' }
            ]}
            onChange={(_, o) => o && setAlso(Number(o.key))}
            disabled={!csv || !csv.sharingKnown}
            styles={{ root: { minWidth: 300 } }}
          />
        </div>
        {csv && !csv.sharingKnown && <p className={styles.muted} style={{ fontSize: 12 }}>The imported CSV has no external sharing column, so sites cannot be added by their setting.</p>}
        <div className={styles.actions} style={{ marginTop: 10 }}>
          <PrimaryButton iconProps={{ iconName: 'People' }} onClick={readOwners} disabled={!!busy || !missing.length}>
            {missing.length ? `Read owners of ${missing.length.toLocaleString()} site${missing.length === 1 ? '' : 's'}` : 'Owners read'}
          </PrimaryButton>
          {busy && (
            <DefaultButton iconProps={{ iconName: 'Pause' }} onClick={() => (stopRef.current.stop = true)}>
              Stop
            </DefaultButton>
          )}
          <PrimaryButton iconProps={{ iconName: 'ExcelDocument' }} onClick={exportCsv} disabled={!shown.length}>
            Export CSV ({shown.length.toLocaleString()})
          </PrimaryButton>
        </div>
        {!graphOk && access.scopes && <p className={styles.muted} style={{ fontSize: 12 }}>Microsoft 365 group owners need the Group.Read.All permission; without it the site’s Owners group is shown (it holds the group’s owners as one entry).</p>}
      </Card>
      {error && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline onDismiss={() => setError(undefined)}>
          {error}
        </MessageBar>
      )}
      {busy && <ProgressIndicator label={busy} />}
      {sites.length > 0 && (
        <Card title={`${sites.length.toLocaleString()} site${sites.length === 1 ? '' : 's'}`}>
          <div className={styles.statGrid}>
            <StatTile icon="Globe" label="Sites" value={sites.length.toLocaleString()} tone="brand" onClick={() => setOnlyNoOwner(false)} />
            <StatTile icon="Link" label="With Anyone links" value={sites.filter((r) => r.anyone).length.toLocaleString()} tone={sites.some((r) => r.anyone) ? 'critical' : undefined} />
            <StatTile icon="People" label="With guests" value={sites.filter((r) => r.guests.length).length.toLocaleString()} />
            <StatTile icon="Contact" label="Owners read" value={`${readCount.toLocaleString()} of ${shown.length.toLocaleString()}`} />
            <StatTile icon="Warning" label="No owners" value={noOwner.toLocaleString()} tone={noOwner ? 'critical' : undefined} onClick={() => setOnlyNoOwner(true)} />
          </div>
          <div className={styles.filters} style={{ marginTop: 10 }}>
            <Checkbox label="Only sites without owners" checked={onlyNoOwner} onChange={(_, v) => setOnlyNoOwner(!!v)} />
            <SearchBox placeholder="Find a site or owner" value={query} onChange={(_, v) => setQuery(v || '')} styles={{ root: { width: 300 } }} />
          </div>
          {shown.length ? (
            <>
              <DetailsList items={shown.slice(0, SHOW_REPORT)} columns={columns} selectionMode={SelectionMode.none} layoutMode={DetailsListLayoutMode.justified} compact />
              {shown.length > SHOW_REPORT && <p className={styles.muted}>Showing {SHOW_REPORT.toLocaleString()} of {shown.length.toLocaleString()}; the export has all of them.</p>}
            </>
          ) : (
            <Empty text="Nothing matches." />
          )}
        </Card>
      )}
    </>
  );
};
