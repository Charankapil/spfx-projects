import * as React from 'react';
import { Checkbox, ChoiceGroup, DefaultButton, Dropdown, MessageBar, MessageBarType, PrimaryButton, ProgressIndicator, TextField } from '@fluentui/react';
import { CancelledError } from '../../core/SPClient';
import { keepAwake, sleep } from '../../core/timer';
import { clearMembersCache, csvSiteRow, entryAccess, IMembersEntry, loadMembersCache, MembersCache, membersToRead, readGroupMembers, readSiteMembers, saveMembers } from '../../services/csvMembers';
import { downloadTable } from '../../services/exportTable';
import { useExportFormat } from '../shared/exportFormat';
import { formatDateTime } from '../../services/format';
import { IGroupSummary } from '../../services/GraphApi';
import { dropRecords, loadJobRecord, saveJobRecord } from '../../services/jobStore';
import { sessionOk } from '../../services/session';
import { ExportLayout, fitForExcel, PERSON_HEADERS, SITE_HEADERS, siteGroupRows } from '../../services/siteGroupsExport';
import { csvSites, ICsvSites, ISourceSite } from '../../services/siteSource';
import styles from '../AdminCenter.module.scss';
import { useAdmin } from '../shared/context';
import { graphErrorText } from '../shared/graph';
import { SESSION_PAUSE } from '../../services/session';
import { useAutoResume } from '../shared/useAutoResume';
import { StatTile } from '../shared/ui';

const JOB_KEY = 'spAdminCenter.csvMembers.job.v1';
const SITES_KEY = 'spAdminCenter.csvMembers.sites.v1';
const SAVE_EVERY = 20;
const GENTLE_PAUSE_MS = 200;
/** After this many errors in a row the sign-in is checked; when it is gone the run pauses. */
const CHECK_SESSION_AFTER = 3;
const DAY = 86400000;

interface IJob {
  v: number;
  total: number;
  saved: number;
  started: number;
  admins: boolean;
  /** Saved results older than this (ms epoch) were read again. */
  olderThan: number;
  /** Indexes into the site list still to read from SharePoint. */
  todo: number[];
  /** Microsoft 365 groups still to read. */
  graphDone: boolean;
  finished: boolean;
  autoResume?: boolean;
}

type Site = ISourceSite;

/**
 * Owners and members of the site collections in the CSV imported in the Tenant dashboard:
 * no search of the tenant, results kept in this browser, resumable, only new or old sites read again.
 */
export const CsvMembersCard: React.FC<{ graphOk: boolean }> = ({ graphOk }) => {
  const ctx = useAdmin();
  const [csv, setCsv] = React.useState<ICsvSites | undefined | null>(null);
  const [cache, setCache] = React.useState<MembersCache>({});
  const [job, setJob] = React.useState<IJob | undefined>();
  const [jobSites, setJobSites] = React.useState<Site[]>([]);
  const [filter, setFilter] = React.useState('');
  const [excludeArchived, setExcludeArchived] = React.useState(true);
  const [admins, setAdmins] = React.useState(false);
  const [maxAge, setMaxAge] = React.useState(7);
  const [layout, setLayout] = React.useState<ExportLayout>('site');
  const fmt = useExportFormat();
  const [exporting, setExporting] = React.useState(false);
  const [running, setRunning] = React.useState(false);
  const [waiting, setWaiting] = React.useState(false);
  const [now, setNow] = React.useState<string | undefined>();
  const [message, setMessage] = React.useState<{ kind: MessageBarType; text: string } | undefined>();
  const [, setVersion] = React.useState(0);
  const runRef = React.useRef({ stop: false, user: false });
  const jobRef = React.useRef<IJob | undefined>();
  const sitesRef = React.useRef<Site[]>([]);
  const cacheRef = React.useRef<MembersCache>({});
  const mounted = React.useRef(true);

  React.useEffect(() => {
    Promise.all([csvSites(ctx.tenant, ctx.homeWebUrl).catch(() => undefined), loadMembersCache().catch(() => ({} as MembersCache)), loadJobRecord<IJob>(JOB_KEY, SITES_KEY).catch(() => undefined)]).then(
      ([c, m, j]) => {
        if (!mounted.current) {
          return;
        }
        setCsv(c);
        cacheRef.current = m;
        setCache(m);
        if (j) {
          jobRef.current = j.job;
          sitesRef.current = j.sites;
          setJob(j.job);
          setJobSites(j.sites);
          if (!j.job.finished && j.job.autoResume) {
            setWaiting(true);
          }
        }
      }
    );
    return () => {
      mounted.current = false;
      runRef.current.stop = true;
    };
  }, []);

  useAutoResume(ctx.client, ctx.homeWebUrl, waiting && !running && !!job && !job.finished, () => {
    if (jobRef.current && !jobRef.current.finished) {
      void run(jobRef.current);
    }
  });

  const chosen = (): Site[] => {
    if (!csv) {
      return [];
    }
    const f = filter.trim().toLowerCase();
    const list = csv.sites.concat(excludeArchived ? [] : csv.archived);
    return f ? list.filter((s) => (s.title + ' ' + s.url).toLowerCase().indexOf(f) >= 0) : list;
  };

  const run = async (j: IJob): Promise<void> => {
    const sites = sitesRef.current;
    const token = { stop: false, user: false };
    runRef.current = token;
    setRunning(true);
    setWaiting(false);
    setMessage(undefined);
    j.autoResume = true;
    let session = false;
    let error: string | undefined;
    const pending: IMembersEntry[] = [];
    const flush = async (): Promise<void> => {
      const batch = pending.splice(0, pending.length);
      await saveMembers(batch);
      await saveJobRecord(JOB_KEY, SITES_KEY, j);
      if (mounted.current) {
        setCache({ ...cacheRef.current });
        setVersion((v) => v + 1);
      }
    };
    try {
      await keepAwake('csvMembers', async () => {
        // 1. SharePoint: each site's Owners / Members / Visitors groups (and admins).
        let errorsInARow: number[] = [];
        const worker = async (): Promise<void> => {
          while (!token.stop && j.todo.length) {
            const i = j.todo.shift() as number;
            const e = await readSiteMembers(ctx.api, sites[i], j.admins);
            if (session && e.access.error) {
              // Read while the connection was going: read it again on resume.
              j.todo.unshift(i);
              return;
            }
            if (e.access.error) {
              errorsInARow.push(i);
              if (errorsInARow.length >= CHECK_SESSION_AFTER) {
                const streak = errorsInARow;
                errorsInARow = [];
                if (!(await sessionOk(ctx.client, ctx.homeWebUrl).catch(() => false))) {
                  // Not these sites: the sign-in or the connection is gone. They are read again on resume.
                  streak.forEach((k) => delete cacheRef.current[sites[k].url.replace(/\/+$/, '').toLowerCase()]);
                  j.todo = streak.concat(j.todo);
                  token.stop = true;
                  session = true;
                  return;
                }
              }
            } else {
              errorsInARow = [];
            }
            const prev = cacheRef.current[e.url.toLowerCase()];
            // A group read earlier stays valid while the site is still connected to the same group.
            if (prev && prev.graphAt && prev.groupId && prev.groupId === e.groupId && prev.access.source === 'm365' && prev.graphAt > j.olderThan) {
              e.access = { ...prev.access, admins: e.access.admins || prev.access.admins, adminsError: e.access.adminsError };
              e.graphAt = prev.graphAt;
            }
            cacheRef.current[e.url.toLowerCase()] = e;
            pending.push(e);
            if (pending.length >= SAVE_EVERY) {
              await flush();
            }
            if (mounted.current) {
              setNow(`Reading SharePoint groups… ${(j.total - j.todo.length).toLocaleString()} of ${j.total.toLocaleString()} sites (${sites[i].url})`);
            }
            await sleep(GENTLE_PAUSE_MS);
          }
        };
        await Promise.all([worker(), worker()]);
        await flush();
        if (token.stop) {
          return;
        }
        // 2. Microsoft Graph: owners and members of the Microsoft 365 groups found (10 per request).
        if (!j.graphDone && graphOk) {
          const entries = sites.map((s) => cacheRef.current[s.url.replace(/\/+$/, '').toLowerCase()]).filter((e): e is IMembersEntry => !!e && !!e.groupId && !e.graphAt);
          if (entries.length) {
            try {
              await readGroupMembers(ctx.graph, entries, () => token.stop, (d, t) => mounted.current && setNow(`Reading Microsoft 365 groups… ${d.toLocaleString()} of ${t.toLocaleString()}`));
            } catch (e) {
              if (e instanceof CancelledError) {
                return;
              }
              error = 'Microsoft 365 group members could not be read: ' + graphErrorText(e) + '. Their sites show their SharePoint groups; Resume tries again.';
              return;
            }
          }
        }
        j.graphDone = true;
        j.finished = true;
      });
    } catch (e) {
      error = (e as Error).message || String(e);
    } finally {
      j.autoResume = !j.finished && !token.user && (session || !error);
      await flush().catch(() => undefined);
      if (mounted.current) {
        setRunning(false);
        setNow(undefined);
        setJob({ ...j });
        jobRef.current = j;
        if (session) {
          setMessage({ kind: MessageBarType.warning, text: SESSION_PAUSE });
          setWaiting(true);
        } else if (error) {
          setMessage({ kind: MessageBarType.error, text: error });
        } else if (j.finished) {
          const failed = sites.filter((s) => {
            const e = cacheRef.current[s.url.replace(/\/+$/, '').toLowerCase()];
            return e && e.access.error;
          }).length;
          setMessage({
            kind: failed ? MessageBarType.warning : MessageBarType.success,
            text: `Finished: ${j.total.toLocaleString()} sites.${failed ? ` ${failed.toLocaleString()} could not be read (see the Note column; Retry failed reads them again).` : ''} Export below.`
          });
          ctx.log('Owners & members (imported site list)', `${j.total} sites`, true);
        } else {
          setMessage({ kind: MessageBarType.info, text: 'Stopped. What was read is saved: Resume carries on from here, even after closing the page.' });
        }
      }
    }
  };

  const start = async (retryFailedOnly: boolean): Promise<void> => {
    let sites: Site[];
    let olderThan: number;
    if (retryFailedOnly && job) {
      sites = sitesRef.current;
      olderThan = job.olderThan;
    } else {
      sites = chosen();
      olderThan = maxAge < 0 ? Date.now() : Date.now() - maxAge * DAY;
    }
    if (!sites.length) {
      setMessage({ kind: MessageBarType.warning, text: 'No sites match.' });
      return;
    }
    const todo = retryFailedOnly
      ? sites.map((s, i) => ({ e: cacheRef.current[s.url.replace(/\/+$/, '').toLowerCase()], i })).filter((x) => x.e && x.e.access.error).map((x) => x.i)
      : membersToRead(sites, cacheRef.current, olderThan, admins);
    const reuse = sites.length - todo.length;
    const reqs = todo.length * (admins ? 2 : 1);
    const minutes = Math.max(1, Math.round((reqs * 0.45) / 2 / 60 + (todo.length * GENTLE_PAUSE_MS) / 2 / 60000));
    const ok = await ctx.confirm({
      title: 'Read owners and members',
      message:
        `${sites.length.toLocaleString()} site collections from the site list imported in the Tenant dashboard${csv ? ` (data as of ${formatDateTime(csv.at)})` : ''}; no search of the tenant.\n\n` +
        (reuse ? `${reuse.toLocaleString()} already read${retryFailedOnly ? '' : maxAge >= 0 ? ` in the last ${maxAge} day${maxAge === 1 ? '' : 's'}` : ''}: kept as they are.\n` : '') +
        `${todo.length.toLocaleString()} to read: ${reqs.toLocaleString()} SharePoint request${reqs === 1 ? '' : 's'} (Owners, Members and Visitors groups${admins ? ', plus site collection admins' : ''}), at most 2 at a time` +
        (graphOk ? ', then one Microsoft Graph request per 10 Microsoft 365 groups found.' : '. Microsoft 365 group sites show their SharePoint groups (Group.Read.All is not approved).') +
        `\nRoughly ${minutes} minute${minutes === 1 ? '' : 's'}. Saved as it goes: you can stop, close the page and resume later.`,
      confirmText: todo.length ? 'Start' : 'Nothing to read'
    });
    if (!ok || !todo.length) {
      return;
    }
    const j: IJob = { v: 1, total: sites.length, saved: 0, started: Date.now(), admins: retryFailedOnly && job ? job.admins : admins, olderThan, todo, graphDone: false, finished: false };
    sitesRef.current = sites;
    jobRef.current = j;
    setJobSites(sites);
    setJob(j);
    await saveJobRecord(JOB_KEY, SITES_KEY, j, sites);
    void run(j);
  };

  const stop = (): void => {
    runRef.current.stop = true;
    runRef.current.user = true;
  };

  const exportCsv = async (): Promise<void> => {
    setExporting(true);
    try {
      await exportNow();
    } catch (e) {
      setMessage({ kind: MessageBarType.error, text: (e as Error).message || String(e) });
    } finally {
      if (mounted.current) {
        setExporting(false);
      }
    }
  };

  const exportNow = async (): Promise<void> => {
    const sites = job ? jobSites : chosen();
    let names: { [id: string]: IGroupSummary } = {};
    if (graphOk) {
      try {
        names = await ctx.graph.groupDirectory();
      } catch {
        /* names stay empty */
      }
    }
    const rows = sites.map((s) => csvSiteRow(s, cacheRef.current[s.url.replace(/\/+$/, '').toLowerCase()]));
    const fitted = fitForExcel(
      layout === 'site' ? SITE_HEADERS : PERSON_HEADERS,
      siteGroupRows(rows, names, (r) => entryAccess(cacheRef.current[r.url.toLowerCase()], graphOk), layout, fmt.people)
    );
    const stamp = new Date().toISOString().substring(0, 10);
    await downloadTable(layout === 'site' ? `sites-owners-members-${stamp}` : `sites-owners-members-people-${stamp}`, fmt.file, fitted.headers, fitted.rows, 'Owners and members');
  };

  const discard = async (): Promise<void> => {
    const ok = await ctx.confirm({ title: 'Forget saved owners and members', message: 'Delete every saved result from this browser? The next run reads every site again.', confirmText: 'Delete', danger: true });
    if (!ok) {
      return;
    }
    await clearMembersCache();
    await dropRecords([JOB_KEY, SITES_KEY]);
    cacheRef.current = {};
    jobRef.current = undefined;
    sitesRef.current = [];
    setCache({});
    setJob(undefined);
    setJobSites([]);
    setWaiting(false);
    setMessage(undefined);
  };

  if (csv === null) {
    return <ProgressIndicator label="Reading the imported site list…" />;
  }

  const shown = job ? jobSites : chosen();
  const keyOf = (s: Site): string => s.url.replace(/\/+$/, '').toLowerCase();
  const read = shown.filter((s) => cache[keyOf(s)]);
  const failed = read.filter((s) => cache[keyOf(s)].access.error).length;
  const groupSites = read.filter((s) => cache[keyOf(s)].groupId).length;
  const savedAt = read.reduce((m, s) => Math.max(m, cache[keyOf(s)].at), 0);
  const busy = running;

  return (
    <>
      {!csv ? (
        <MessageBar messageBarType={MessageBarType.info} isMultiline>
          No site list has been imported in the Tenant dashboard yet. Import the admin center&rsquo;s Active sites CSV there (Storage &gt; Tenant dashboard &gt; Import) and the owners and members of those sites can be read here without searching the tenant. Until then, use &ldquo;Load all site collections&rdquo; below.
        </MessageBar>
      ) : (
        <>
          <p className={styles.muted} style={{ marginTop: 0 }}>
            Reads the {csv.sites.length.toLocaleString()} site collections of the site list imported in the Tenant dashboard
            {csv.file ? ` (${csv.file}, ` : ' ('}data as of {formatDateTime(csv.at)}) instead of searching the tenant. Results are saved in this browser, so the next export only reads sites that are new or older than you choose.
          </p>
          <div className={styles.actions} style={{ alignItems: 'flex-end', flexWrap: 'wrap', gap: 16 }}>
            <TextField label="Only sites whose title or address contains" value={filter} onChange={(_, v) => setFilter(v || '')} disabled={busy || !!(job && !job.finished)} styles={{ root: { width: 280 } }} />
            <Dropdown
              label="Read again when saved more than"
              selectedKey={maxAge}
              onChange={(_, o) => o && setMaxAge(Number(o.key))}
              options={[
                { key: 1, text: '1 day ago' },
                { key: 7, text: '7 days ago' },
                { key: 30, text: '30 days ago' },
                { key: 3650, text: 'Never (only new sites)' },
                { key: -1, text: 'Read every site again' }
              ]}
              disabled={busy}
              styles={{ root: { width: 220 } }}
            />
            <Checkbox label="Exclude archived sites" checked={excludeArchived && csv.archiveKnown} onChange={(_, v) => setExcludeArchived(!!v)} disabled={busy || !csv.archiveKnown} />
            <Checkbox label="Include site collection admins (1 more request per site)" checked={admins} onChange={(_, v) => setAdmins(!!v)} disabled={busy} />
          </div>
          <div className={styles.actions} style={{ marginTop: 12 }}>
            {!busy && (!job || job.finished) && (
              <PrimaryButton iconProps={{ iconName: 'People' }} onClick={() => void start(false)}>
                Read owners &amp; members ({chosen().length.toLocaleString()} sites)
              </PrimaryButton>
            )}
            {!busy && job && !job.finished && (
              <PrimaryButton iconProps={{ iconName: 'Play' }} onClick={() => void run(job)}>
                Resume ({job.todo.length.toLocaleString()} sites left)
              </PrimaryButton>
            )}
            {!busy && job && !job.finished && (
              <DefaultButton onClick={() => { setJob(undefined); jobRef.current = undefined; setWaiting(false); void dropRecords([JOB_KEY, SITES_KEY]); }}>
                Start over
              </DefaultButton>
            )}
            {busy && (
              <DefaultButton iconProps={{ iconName: 'Pause' }} onClick={stop}>
                Stop
              </DefaultButton>
            )}
            {!busy && job && job.finished && failed > 0 && (
              <DefaultButton iconProps={{ iconName: 'Refresh' }} onClick={() => void start(true)}>
                Retry failed ({failed.toLocaleString()})
              </DefaultButton>
            )}
            {!busy && Object.keys(cache).length > 0 && (
              <DefaultButton iconProps={{ iconName: 'Delete' }} onClick={() => void discard()}>
                Forget saved results
              </DefaultButton>
            )}
          </div>
          {busy && now && <ProgressIndicator label={now} percentComplete={job ? (job.total - job.todo.length) / Math.max(1, job.total) : undefined} />}
          {message && (
            <MessageBar messageBarType={message.kind} isMultiline onDismiss={() => setMessage(undefined)}>
              {message.text}
            </MessageBar>
          )}
          {read.length > 0 && (
            <>
              <div className={styles.statGrid} style={{ marginTop: 12 }}>
                <StatTile icon="Globe" label={job ? 'Sites in this run' : 'Sites chosen'} value={shown.length.toLocaleString()} tone="brand" />
                <StatTile icon="CheckMark" label="Read and saved" value={read.length.toLocaleString()} sub={savedAt ? `newest ${formatDateTime(new Date(savedAt))}` : undefined} />
                <StatTile icon="Group" label="Microsoft 365 group sites" value={groupSites.toLocaleString()} />
                <StatTile icon="Warning" label="Could not be read" value={failed.toLocaleString()} tone={failed ? 'critical' : undefined} />
              </div>
              <div className={styles.actions} style={{ alignItems: 'flex-end', marginTop: 8 }}>
                <ChoiceGroup
                  label="Layout"
                  selectedKey={layout}
                  onChange={(_, o) => o && setLayout(o.key as ExportLayout)}
                  options={[
                    { key: 'site', text: 'One row per site' },
                    { key: 'person', text: 'One row per person' }
                  ]}
                  styles={{ flexContainer: { display: 'flex', gap: 16, flexWrap: 'wrap' } }}
                />
                {fmt.render(exporting)}
                <PrimaryButton iconProps={{ iconName: 'ExcelDocument' }} onClick={() => void exportCsv()} disabled={exporting}>
                  {exporting ? 'Exporting…' : fmt.file === 'xlsx' ? 'Export Excel' : 'Export CSV'} ({shown.length.toLocaleString()} sites{read.length < shown.length ? `, ${read.length.toLocaleString()} read` : ''})
                </PrimaryButton>
              </div>
            </>
          )}
        </>
      )}
    </>
  );
};
