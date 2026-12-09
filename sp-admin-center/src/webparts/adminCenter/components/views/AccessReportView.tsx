import * as React from 'react';
import {
  Checkbox,
  ChoiceGroup,
  DefaultButton,
  DetailsList,
  DetailsListLayoutMode,
  Dropdown,
  IColumn,
  MessageBar,
  MessageBarType,
  PrimaryButton,
  ProgressIndicator,
  SearchBox,
  SelectionMode,
  TextField
} from '@fluentui/react';
import { CancelledError } from '../../core/SPClient';
import {
  ACCESS_HEADERS,
  AccessScanner,
  accessRows,
  clearJob,
  IAccessRow,
  IScanJob,
  IScanPrincipal,
  loadJob,
  remaining,
  saveJob,
  scanError,
  ScanSpeed
} from '../../services/AccessScan';
import { downloadCsv } from '../../services/exportCsv';
import { formatDateTime } from '../../services/format';
import { hasScope } from '../../services/GraphApi';
import styles from '../AdminCenter.module.scss';
import { useAdmin } from '../shared/context';
import { graphErrorText, useGraphScopes } from '../shared/graph';
import { useAutoResume } from '../shared/useAutoResume';
import { lostSession, SESSION_PAUSE } from '../../services/session';
import { keepAwake, sleep } from '../../core/timer';
import { useSiteSource } from '../shared/siteSource';
import { hasSubsites } from '../../services/siteSource';
import { Card, Empty, Pill, StatTile, ViewHeader } from '../shared/ui';

/** Pause between sites in gentle mode, on top of SPClient's own pacing. */
const GENTLE_PAUSE_MS = 500;
/** This many failures in a row (network down, signed out...) pauses the scan instead of failing every site. */
const MAX_FAILS_IN_A_ROW = 8;
const SAVE_EVERY_MS = 5000;

type SiteRef = { url: string; title: string };

function secondsPerSite(p: IScanPrincipal['kind'], libs: boolean, speed: ScanSpeed): number {
  const requests = p === 'user' ? (libs ? 2.3 : 1) : 1.1;
  return speed === 'gentle' ? requests * 0.35 + GENTLE_PAUSE_MS / 1000 : (requests * 0.35) / 2;
}

function duration(sec: number): string {
  if (sec < 90) {
    return `${Math.max(1, Math.round(sec))} seconds`;
  }
  if (sec < 5400) {
    return `${Math.round(sec / 60)} minutes`;
  }
  return `${(sec / 3600).toFixed(1)} hours`;
}

/**
 * Every site and library a person or a group can reach, with the access level and how they
 * get it. Gentle on SharePoint by default (one request at a time with a pause), saves its
 * progress in this browser every few seconds and resumes where it stopped.
 */
export const AccessReportView: React.FC = () => {
  const ctx = useAdmin();
  const scanner = React.useMemo(() => new AccessScanner(ctx.client, ctx.homeWebUrl), [ctx.client, ctx.homeWebUrl]);
  const access = useGraphScopes();
  const usersOk = !!access.scopes && hasScope(access.scopes, 'User.Read.All');
  const groupsOk = !!access.scopes && hasScope(access.scopes, 'Group.Read.All');

  const [kind, setKind] = React.useState<'user' | 'group'>('user');
  const [userText, setUserText] = React.useState('');
  const [groupText, setGroupText] = React.useState('');
  const [groupFound, setGroupFound] = React.useState<Array<{ id: string; displayName: string; mail: string; kind: 'm365' | 'security' }> | undefined>();
  const [groupPick, setGroupPick] = React.useState<string | undefined>();
  const [manualType, setManualType] = React.useState<'security' | 'm365'>('security');
  const [siteFilter, setSiteFilter] = React.useState('');
  const [includeLibraries, setIncludeLibraries] = React.useState(true);
  const [speed, setSpeed] = React.useState<ScanSpeed>('gentle');
  const source = useSiteSource();

  const [job, setJob] = React.useState<IScanJob | undefined>();
  const sitesRef = React.useRef<SiteRef[]>([]);
  const [loadingSaved, setLoadingSaved] = React.useState(true);
  const [waiting, setWaiting] = React.useState(false);
  const [, setTick] = React.useState(0);
  const [running, setRunning] = React.useState(false);
  const [busy, setBusy] = React.useState<string | undefined>();
  const [message, setMessage] = React.useState<{ kind: MessageBarType; text: string } | undefined>();
  const [storageOk, setStorageOk] = React.useState(true);
  const [show, setShow] = React.useState<'all' | 'Site' | 'Subsite' | 'Library'>('all');
  const [query, setQuery] = React.useState('');
  const runRef = React.useRef<{ stop: boolean; reason?: string; user?: boolean }>({ stop: true });
  const jobRef = React.useRef<IScanJob | undefined>(job);
  jobRef.current = job;
  const mounted = React.useRef(true);

  // Save on leaving the page or closing the tab, and stop the workers.
  React.useEffect(() => {
    const onUnload = (): void => {
      if (jobRef.current) {
        saveJob(jobRef.current);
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

  // The saved job comes back from IndexedDB; an interrupted run carries on by itself.
  React.useEffect(() => {
    loadJob()
      .then((saved) => {
        if (saved && mounted.current && !jobRef.current) {
          sitesRef.current = saved.sites;
          setJob(saved.job);
          setWaiting(!!saved.job.autoResume && !saved.job.finished);
        }
      })
      .catch(() => undefined)
      .then(() => mounted.current && setLoadingSaved(false));
  }, []);

  const resolvePrincipal = async (): Promise<IScanPrincipal | undefined> => {
    if (kind === 'user') {
      const v = userText.trim();
      if (!v) {
        return undefined;
      }
      if (usersOk) {
        const u = await ctx.graph.findUser(v).catch(() => undefined);
        if (!u) {
          setMessage({ kind: MessageBarType.error, text: `${v} was not found in the directory.` });
          return undefined;
        }
        return { kind: 'user', key: u.userPrincipalName || u.mail || v, label: `${u.displayName} <${u.mail || u.userPrincipalName}>` };
      }
      return { kind: 'user', key: v, label: v };
    }
    if (groupsOk && groupFound) {
      const g = groupFound.filter((x) => x.id === groupPick)[0];
      return g ? { kind: g.kind, key: g.id, label: `${g.displayName}${g.mail ? ` <${g.mail}>` : ''} (${g.kind === 'm365' ? 'Microsoft 365 group' : 'security group'})` } : undefined;
    }
    const id = groupText.trim().toLowerCase();
    if (!/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/.test(id)) {
      setMessage({ kind: MessageBarType.error, text: 'Enter the group’s object id (a GUID from Entra ID).' });
      return undefined;
    }
    return { kind: manualType, key: id, label: `${id} (${manualType === 'm365' ? 'Microsoft 365 group' : 'security group'})` };
  };

  const findGroups = async (): Promise<void> => {
    setBusy('Searching groups…');
    try {
      const found = await ctx.graph.searchAnyGroups(groupText);
      setGroupFound(found);
      setGroupPick(found[0] ? found[0].id : undefined);
    } catch (e) {
      setMessage({ kind: MessageBarType.error, text: graphErrorText(e) });
    } finally {
      setBusy(undefined);
    }
  };

  /** Runs (or resumes) the saved job until it is finished, stopped or paused by errors. */
  // Paused by a lost sign-in or connection, or interrupted by leaving the page: carry on when SharePoint answers.
  useAutoResume(ctx.client, ctx.homeWebUrl, waiting && !running && !!job && !job.finished, () => {
    if (jobRef.current && !jobRef.current.finished) {
      void run(jobRef.current);
    }
  });

  const run = async (j: IScanJob): Promise<void> => {
    const sites = sitesRef.current;
    const token = { stop: false, reason: undefined as string | undefined, session: false, user: false };
    setWaiting(false);
    j.autoResume = true;
    runRef.current = token;
    setRunning(true);
    setMessage(undefined);
    const queue = remaining(j);
    j.pending = [];
    let failsInARow = 0;
    let lastSave = 0;
    const persist = (force: boolean): void => {
      if (force || Date.now() - lastSave > SAVE_EVERY_MS) {
        lastSave = Date.now();
        void saveJob(j).then((ok) => {
          if (mounted.current) {
            setStorageOk(ok);
          }
        });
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
          const withSubs = !!j.includeSubsites || (j.withSubsites || []).indexOf(i) >= 0;
          if (j.skipSubsites && !withSubs && (await hasSubsites(ctx.client, sites[i].url))) {
            // Has subsites: set aside for a later run (one small request).
            j.setAside = (j.setAside || []).filter((x) => x !== i).concat(i);
          } else {
            const rows = await scanner.scanSite(sites[i], j.principal, j.includeLibraries, withSubs);
            rows.forEach((r) => j.rows.push(r));
          }
          failsInARow = 0;
        } catch (e) {
          if (e instanceof CancelledError) {
            // Not a site problem: leave it pending so it is done on resume.
            token.stop = true;
            persist(true);
            return;
          }
          if (await lostSession(ctx.client, ctx.homeWebUrl, e)) {
            // The sign-in or the connection is gone, not this site: it stays to do, and the run waits.
            token.stop = true;
            token.session = true;
            persist(true);
            return;
          }
          const err = scanError(e);
          j.failed.push({ i, error: err });
          // "No access" is about that one site; anything else in a row suggests the connection.
          failsInARow = /cannot open|not found/i.test(err) ? 0 : failsInARow + 1;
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
    // Holding a lock keeps the browser from freezing a background tab while the scan runs.
    await keepAwake('access', () => Promise.all(j.speed === 'gentle' ? [worker()] : [worker(), worker()]));
    j.finished = !queue.length && !j.pending.length;
    // Carries on by itself (on reconnect, or when the page is opened again) unless finished or stopped by you.
    j.autoResume = !j.finished && !token.user && (token.session || !token.reason);
    persist(true);
    ctx.log('Access report', `${j.principal.label}: ${j.next - j.pending.length} of ${j.total} sites, ${j.rows.length} places with access`, true);
    if (mounted.current) {
      setRunning(false);
      if (token.session) {
        setMessage({ kind: MessageBarType.warning, text: SESSION_PAUSE });
        setWaiting(true);
      } else if (token.reason) {
        setMessage({ kind: MessageBarType.warning, text: token.reason });
      } else if (j.finished) {
        setMessage({ kind: MessageBarType.success, text: `Finished: ${j.rows.length.toLocaleString()} places with access across ${j.total.toLocaleString()} sites${j.failed.length ? `; ${j.failed.length} site${j.failed.length === 1 ? '' : 's'} could not be read (Retry failed)` : ''}${(j.setAside || []).length ? `; ${(j.setAside || []).length} set aside because they have subsites (scan them when you are ready)` : ''}.` });
      } else {
        setMessage({ kind: MessageBarType.info, text: 'Stopped. Progress is saved: Resume carries on from here, even after closing the page.' });
      }
    }
  };

  const start = async (): Promise<void> => {
    setMessage(undefined);
    setBusy('Preparing…');
    try {
      const principal = await resolvePrincipal();
      if (!principal) {
        return;
      }
      const src = await source.load(siteFilter, setBusy);
      const sites = src.sites;
      if (!sites.length) {
        setMessage({ kind: MessageBarType.warning, text: 'No sites match.' });
        return;
      }
      const est = sites.length * secondsPerSite(principal.kind, includeLibraries, speed);
      const ok = await ctx.confirm({
        title: 'Scan for access',
        message:
          `Check ${sites.length.toLocaleString()} sites (${src.from}) for ${principal.label}${includeLibraries ? ', including their libraries' : ''}. ` +
          (source.skipSubsites ? 'Site collections that have subsites are set aside (one small request each) so you can scan them, with their subsites, in a later run. ' : '') +
          (principal.kind === 'user'
            ? `About ${includeLibraries ? 2 : 1} request${includeLibraries ? 's' : ''} per site, plus one per library with its own permissions. `
            : 'One request per site; a few more only where the group is found. ') +
          `${speed === 'gentle' ? 'Gentle: one site at a time with a short pause.' : 'Normal: two sites at a time.'} Roughly ${duration(est)}. ` +
          'Progress is saved every few seconds, so you can stop, close the page and resume later.',
        confirmText: 'Start scan'
      });
      if (!ok) {
        return;
      }
      const j: IScanJob = { v: 1, id: String(Date.now()), principal, includeLibraries, skipSubsites: source.skipSubsites, setAside: [], from: src.from, speed, next: 0, pending: [], rows: [], failed: [], started: Date.now(), saved: Date.now(), finished: false, total: sites.length };
      sitesRef.current = sites;
      setStorageOk(await saveJob(j, sites));
      setJob(j);
      setBusy(undefined);
      await run(j);
    } catch (e) {
      setMessage({ kind: MessageBarType.error, text: graphErrorText(e) });
    } finally {
      setBusy(undefined);
    }
  };

  const retryFailed = async (): Promise<void> => {
    if (!job || !job.failed.length) {
      return;
    }
    job.pending = job.pending.concat(job.failed.map((f) => f.i));
    job.failed = [];
    job.finished = false;
    await run(job);
  };

  /** The sites set aside for having subsites: scanned now, with their subsites, into the same report. */
  const scanSetAside = async (): Promise<void> => {
    if (!job || !job.setAside || !job.setAside.length) {
      return;
    }
    const n = job.setAside.length;
    const ok = await ctx.confirm({
      title: 'Scan the sites with subsites',
      message: `Scan the ${n.toLocaleString()} site collection${n === 1 ? '' : 's'} set aside for having subsites, including every subsite${job.includeLibraries ? ' and its libraries' : ''}? The results are added to this report. Progress is saved, so you can stop and resume.`,
      confirmText: 'Scan them'
    });
    if (!ok) {
      return;
    }
    job.withSubsites = (job.withSubsites || []).concat(job.setAside);
    job.pending = job.pending.concat(job.setAside);
    job.setAside = [];
    job.finished = false;
    await run(job);
  };

  const exportSetAside = (): void => {
    if (job && job.setAside) {
      downloadCsv('access-scan-sites-with-subsites.csv', ['Site URL', 'Site title'], job.setAside.map((i) => [sitesRef.current[i] ? sitesRef.current[i].url : '', sitesRef.current[i] ? sitesRef.current[i].title : '']));
    }
  };

  const discard = async (): Promise<void> => {
    const ok = await ctx.confirm({ title: 'Discard the scan', message: 'Remove the saved progress and results of this scan from this browser? Export first if you need them.', confirmText: 'Discard', danger: true });
    if (ok) {
      await clearJob();
      setJob(undefined);
      sitesRef.current = [];
      setMessage(undefined);
    }
  };

  const exportCsv = (): void => {
    if (!job) {
      return;
    }
    const who = (job.principal.key.split('@')[0] || 'access').replace(/[^A-Za-z0-9_-]+/g, '-');
    downloadCsv(`access-${who}${job.finished ? '' : '-partial'}.csv`, ACCESS_HEADERS, accessRows(job.principal.label, job.rows));
  };

  const exportFailed = (): void => {
    if (!job) {
      return;
    }
    downloadCsv('access-scan-failed-sites.csv', ['Site URL', 'Site title', 'Error'], job.failed.map((f) => [sitesRef.current[f.i] ? sitesRef.current[f.i].url : '', sitesRef.current[f.i] ? sitesRef.current[f.i].title : '', f.error]));
  };

  const rowsAll = job ? job.rows : [];
  const rows = React.useMemo(() => {
    const q = query.trim().toLowerCase();
    return rowsAll.filter((r) => (show === 'all' || r.object === show) && (!q || (r.siteTitle + ' ' + r.siteUrl + ' ' + r.title + ' ' + r.how).toLowerCase().indexOf(q) >= 0)).slice(0, 5000);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [rowsAll, rowsAll.length, show, query]);

  const processed = job ? Math.max(0, job.next - job.pending.length) : 0;
  const columns: IColumn[] = [
    {
      key: 's',
      name: 'Site',
      minWidth: 200,
      isResizable: true,
      onRender: (r: IAccessRow) => (
        <span style={{ minWidth: 0 }}>
          <a href={r.siteUrl} target="_blank" rel="noopener noreferrer" className={styles.link}>
            {r.siteTitle}
          </a>
          <div className={styles.muted} style={{ fontSize: 12, overflow: 'hidden', textOverflow: 'ellipsis' }}>
            {r.siteUrl}
          </div>
        </span>
      )
    },
    {
      key: 'o',
      name: 'Where',
      minWidth: 170,
      isResizable: true,
      onRender: (r: IAccessRow) =>
        r.object === 'Site' ? (
          <Pill kind="info">Whole site</Pill>
        ) : r.object === 'Subsite' ? (
          <span>
            <Pill kind="info">Subsite</Pill>{' '}
            <a href={r.url} target="_blank" rel="noopener noreferrer" className={styles.link}>
              {r.title}
            </a>{' '}
            {r.unique && <Pill kind="warning">Own permissions</Pill>}
          </span>
        ) : (
          <span>
            <a href={r.url} target="_blank" rel="noopener noreferrer" className={styles.link}>
              {r.title}
            </a>{' '}
            {r.unique && <Pill kind="warning">Own permissions</Pill>}
          </span>
        )
    },
    { key: 'l', name: 'Access', minWidth: 120, isResizable: true, onRender: (r: IAccessRow) => r.level },
    { key: 'h', name: 'How', minWidth: 180, isResizable: true, onRender: (r: IAccessRow) => r.how }
  ];

  const canEdit = !running && !busy && !loadingSaved;
  return (
    <div className={styles.view}>
      <ViewHeader title="Access report" hint="Every site and library a person or a group can reach, with the access level and how they get it. Saves its progress so it can resume." />

      {job && !running && !job.finished && (
        <MessageBar
          messageBarType={MessageBarType.warning}
          isMultiline
          actions={
            <div className={styles.actions}>
              <PrimaryButton onClick={() => run(job)}>Resume</PrimaryButton>
              <DefaultButton onClick={discard}>Discard</DefaultButton>
            </div>
          }
        >
          Unfinished scan for <strong>{job.principal.label}</strong>: {processed.toLocaleString()} of {job.total.toLocaleString()} sites done, last saved {formatDateTime(new Date(job.saved))}. Resume carries on from where it stopped.
        </MessageBar>
      )}

      <Card title="Who and where">
        <ChoiceGroup
          selectedKey={kind}
          onChange={(_, o) => o && setKind(o.key as 'user' | 'group')}
          options={[
            { key: 'user', text: 'A person' },
            { key: 'group', text: 'A group (security group or Microsoft 365 group)' }
          ]}
          disabled={!canEdit}
          styles={{ flexContainer: { display: 'flex', gap: 16, flexWrap: 'wrap' } }}
        />
        {kind === 'user' ? (
          <TextField label="Person (e-mail or user name)" placeholder="name@contoso.com" value={userText} onChange={(_, v) => setUserText(v || '')} disabled={!canEdit} styles={{ root: { maxWidth: 420 } }} />
        ) : groupsOk ? (
          <div className={styles.actions} style={{ alignItems: 'flex-end' }}>
            <TextField label="Group name starts with" value={groupText} onChange={(_, v) => setGroupText(v || '')} onKeyDown={(e) => e.key === 'Enter' && groupText.trim() && findGroups()} disabled={!canEdit} styles={{ root: { width: 300 } }} />
            <DefaultButton onClick={findGroups} disabled={!canEdit || !groupText.trim()}>
              Find
            </DefaultButton>
            {groupFound && (
              <Dropdown
                ariaLabel="Group"
                placeholder={groupFound.length ? 'Choose a group' : 'No group starts with that'}
                selectedKey={groupPick || null}
                options={groupFound.map((g) => ({ key: g.id, text: `${g.displayName} (${g.kind === 'm365' ? 'Microsoft 365' : 'security'})` }))}
                onChange={(_, o) => o && setGroupPick(String(o.key))}
                disabled={!canEdit || !groupFound.length}
                styles={{ root: { width: 340 } }}
              />
            )}
          </div>
        ) : (
          <div className={styles.actions} style={{ alignItems: 'flex-end' }}>
            <TextField label="Group object id (from Entra ID)" placeholder="00000000-0000-0000-0000-000000000000" value={groupText} onChange={(_, v) => setGroupText(v || '')} disabled={!canEdit} styles={{ root: { width: 340 } }} />
            <Dropdown
              label="Type"
              selectedKey={manualType}
              options={[
                { key: 'security', text: 'Security group' },
                { key: 'm365', text: 'Microsoft 365 group' }
              ]}
              onChange={(_, o) => o && setManualType(o.key as 'security' | 'm365')}
              disabled={!canEdit}
              styles={{ root: { width: 200 } }}
            />
          </div>
        )}
        {source.render(!canEdit, 'Skip site collections that have subsites (set them aside to scan, with their subsites, in a later run)')}
        <div className={styles.actions} style={{ marginTop: 10, alignItems: 'flex-end' }}>
          <TextField label="Only sites whose title or address contains (optional)" value={siteFilter} onChange={(_, v) => setSiteFilter(v || '')} disabled={!canEdit} styles={{ root: { width: 340 } }} />
          <Checkbox label="Include libraries" checked={includeLibraries} onChange={(_, v) => setIncludeLibraries(!!v)} disabled={!canEdit} />
        </div>
        <ChoiceGroup
          label="Speed"
          selectedKey={speed}
          onChange={(_, o) => o && setSpeed(o.key as ScanSpeed)}
          options={[
            { key: 'gentle', text: 'Gentle (recommended): one site at a time, with a short pause' },
            { key: 'normal', text: 'Normal: two sites at a time' }
          ]}
          disabled={!canEdit}
        />
        <div className={styles.actions} style={{ marginTop: 10 }}>
          <PrimaryButton iconProps={{ iconName: 'Search' }} onClick={start} disabled={!canEdit || (kind === 'user' ? !userText.trim() : groupsOk ? !groupPick : !groupText.trim())}>
            {busy || 'Start scan'}
          </PrimaryButton>
        </div>
        <p className={styles.muted} style={{ marginBottom: 0, fontSize: 12 }}>
          A person&rsquo;s access is SharePoint&rsquo;s own effective permission, so it counts direct grants, SharePoint groups, AD and Microsoft 365 groups, &ldquo;Everyone&rdquo; and site admin rights. A group&rsquo;s access counts grants to the group and to SharePoint groups it is in. You need to be able to open the sites you scan (site collection administrator); sites you cannot open are listed as failed. Starting a new scan replaces the saved one.
        </p>
        {!storageOk && <MessageBar messageBarType={MessageBarType.warning}>This browser would not save the progress (private window or storage full): keep this page open until the scan finishes.</MessageBar>}
      </Card>

      {message && (
        <MessageBar messageBarType={message.kind} isMultiline onDismiss={() => setMessage(undefined)}>
          {message.text}
        </MessageBar>
      )}

      {job && (
        <>
          <Card
            title={`Scan for ${job.principal.label}`}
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
                    {!job.finished && <PrimaryButton iconProps={{ iconName: 'Play' }} onClick={() => run(job)}>Resume</PrimaryButton>}
                    {job.failed.length > 0 && <DefaultButton iconProps={{ iconName: 'Refresh' }} onClick={retryFailed}>Retry {job.failed.length} failed</DefaultButton>}
                    <DefaultButton onClick={discard}>Discard</DefaultButton>
                  </>
                )}
              </div>
            }
          >
            <ProgressIndicator
              label={`${processed.toLocaleString()} of ${job.total.toLocaleString()} sites checked${running ? '' : job.finished ? ' (finished)' : ' (stopped)'}`}
              description={`Started ${formatDateTime(new Date(job.started))} · saved ${formatDateTime(new Date(job.saved))} · ${job.speed === 'gentle' ? 'gentle' : 'normal'} speed${job.includeLibraries ? ' · with libraries' : ''}${job.from ? ` · sites ${job.from}` : ''}`}
              percentComplete={job.total ? processed / job.total : undefined}
            />
            {!running && (job.setAside || []).length > 0 && (
              <MessageBar
                messageBarType={MessageBarType.info}
                isMultiline
                actions={
                  <div className={styles.actions}>
                    <PrimaryButton onClick={scanSetAside}>Scan them now (with subsites)</PrimaryButton>
                    <DefaultButton onClick={exportSetAside}>Export the list</DefaultButton>
                  </div>
                }
              >
                {(job.setAside || []).length.toLocaleString()} site collection{(job.setAside || []).length === 1 ? ' was' : 's were'} set aside because {(job.setAside || []).length === 1 ? 'it has' : 'they have'} subsites. They are saved with this report: scan them now or in a later session, and the results are added here.
              </MessageBar>
            )}
            <div className={styles.statGrid} style={{ marginTop: 10 }}>
              <StatTile icon="Globe" label="Sites with access" value={rowsAll.filter((r) => r.object === 'Site').length.toLocaleString()} tone="brand" onClick={() => setShow('Site')} />
              <StatTile icon="Library" label="Libraries with access" value={rowsAll.filter((r) => r.object === 'Library').length.toLocaleString()} onClick={() => setShow('Library')} />
              <StatTile icon="Permissions" label="Libraries with own permissions" value={rowsAll.filter((r) => r.object === 'Library' && r.unique).length.toLocaleString()} />
              {(job.skipSubsites || (job.withSubsites || []).length > 0) && (
                <StatTile icon="Org" label="Set aside: have subsites" value={(job.setAside || []).length.toLocaleString()} sub={(job.withSubsites || []).length ? `${(job.withSubsites || []).length.toLocaleString()} scanned with subsites` : undefined} onClick={(job.setAside || []).length ? exportSetAside : undefined} />
              )}
              <StatTile icon="Warning" label="Sites not read" value={job.failed.length.toLocaleString()} tone={job.failed.length ? 'warning' : 'good'} onClick={job.failed.length ? exportFailed : undefined} sub={job.failed.length ? 'click to export the list' : undefined} />
            </div>
          </Card>

          <Card
            title={`${rows.length.toLocaleString()} places with access`}
            right={
              <div className={styles.actions}>
                <Dropdown
                  ariaLabel="Show"
                  selectedKey={show}
                  onChange={(_, o) => o && setShow(o.key as 'all' | 'Site' | 'Subsite' | 'Library')}
                  options={[
                    { key: 'all', text: 'Sites and libraries' },
                    { key: 'Site', text: 'Sites' },
                    { key: 'Subsite', text: 'Subsites' },
                    { key: 'Library', text: 'Libraries' }
                  ]}
                  styles={{ root: { width: 180 } }}
                />
                <DefaultButton iconProps={{ iconName: 'Download' }} onClick={exportCsv} disabled={!rowsAll.length}>
                  Export CSV{job.finished ? '' : ' (so far)'}
                </DefaultButton>
              </div>
            }
          >
            <SearchBox placeholder="Filter by site, library or how" value={query} onChange={(_, v) => setQuery(v || '')} styles={{ root: { maxWidth: 340, marginBottom: 8 } }} />
            {rows.length === 0 ? <Empty text={running ? 'Nothing found yet.' : 'No access found.'} /> : <DetailsList items={rows} columns={columns} selectionMode={SelectionMode.none} layoutMode={DetailsListLayoutMode.justified} />}
            {rowsAll.length > 5000 && <p className={styles.muted}>Showing 5,000; the export has all {rowsAll.length.toLocaleString()}.</p>}
          </Card>
        </>
      )}
    </div>
  );
};
