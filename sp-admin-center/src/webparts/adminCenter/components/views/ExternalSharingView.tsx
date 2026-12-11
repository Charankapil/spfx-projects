import * as React from 'react';
import {
  ChoiceGroup,
  DefaultButton,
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
import { csvSites, ICsvSites } from '../../services/siteSource';
import styles from '../AdminCenter.module.scss';
import { AuditPanel } from '../shared/AuditPanel';
import { useAdmin } from '../shared/context';
import { GraphGate } from '../shared/graph';
import { useSiteSource } from '../shared/siteSource';
import { useAutoResume } from '../shared/useAutoResume';
import { Card, Empty, Pill, StatTile, ViewHeader } from '../shared/ui';

type Tab = 'files' | 'sites' | 'activity';

/** External sharing: shared files, sharing settings and guests per site, and sharing activity. */
export const ExternalSharingView: React.FC = () => {
  const [tab, setTab] = React.useState<Tab>('files');
  return (
    <div className={styles.view}>
      <ViewHeader title="External sharing" hint="What people outside the organisation can open, which sites allow it and who has been added, and who shared what (audit log)." />
      <Pivot selectedKey={tab} onLinkClick={(i) => i && setTab(i.props.itemKey as Tab)} aria-label="External sharing">
        <PivotItem headerText="Shared files" itemKey="files" />
        <PivotItem headerText="Sites & guests" itemKey="sites" />
        <PivotItem headerText="Sharing activity" itemKey="activity" />
      </Pivot>
      <div style={{ marginTop: 12 }}>
        {tab === 'files' && <SharedFilesTab />}
        {tab === 'sites' && <SitesGuestsTab />}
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
  const stopRef = React.useRef({ stop: false });
  const mounted = React.useRef(true);

  React.useEffect(() => {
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

  const rows = cache ? cache.files : [];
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

  const exportCsv = (): void => {
    if (!cache) {
      return;
    }
    downloadCsv(
      'externally-shared-files.csv',
      FILE_HEADERS,
      filtered.map((f) => [f.title, f.folder ? 'Folder' : f.extension || 'File', f.url, f.siteUrl, f.siteTitle, f.modified ? f.modified.toISOString() : '', f.modifiedBy, whoSummary(cache.who[f.url])])
    );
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
        </p>
        <div className={styles.filters}>
          <TextField label="Only this site (optional)" placeholder="https://contoso.sharepoint.com/sites/finance" value={site} onChange={(_, v) => setSite(v || '')} disabled={!!busy} styles={{ root: { width: 420 } }} />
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
          title={`${rows.length.toLocaleString()} shared item${rows.length === 1 ? '' : 's'}${cache.site ? ` in ${cache.site}` : ''} · found ${formatDateTime(new Date(cache.at))}`}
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
              <PrimaryButton iconProps={{ iconName: 'ExcelDocument' }} onClick={() => downloadCsv(`guests-per-site${job.finished ? '' : '-partial'}.csv`, GUEST_HEADERS, guestCsvRows(shownGuests))} disabled={!shownGuests.length}>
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
