import * as React from 'react';
import {
  Checkbox,
  ChoiceGroup,
  DefaultButton,
  DetailsList,
  DetailsListLayoutMode,
  Dropdown,
  IColumn,
  IconButton,
  MessageBar,
  MessageBarType,
  PrimaryButton,
  ProgressIndicator,
  SearchBox,
  SelectionMode,
  TextField
} from '@fluentui/react';
import { CancelledError, trimSlash } from '../../core/SPClient';
import { parseAddresses } from '../../services/addresses';
import { downloadCsv } from '../../services/exportCsv';
import { formatDateTime } from '../../services/format';
import { hasScope } from '../../services/GraphApi';
import {
  clearMatrixJob,
  detailedCsv,
  IMatrixJob,
  IMatrixOptions,
  IMatrixPrincipal,
  IMatrixRow,
  ISiteResult,
  loadMatrixJob,
  loadSiteRows,
  matrixCsv,
  matrixError,
  MatrixDepth,
  MatrixObject,
  MatrixSpeed,
  PermissionMatrixScanner,
  addTiming,
  loadMatrixTiming,
  MATRIX_GENTLE_PAUSE_S,
  matrixEstimate,
  MatrixTiming,
  remainingMatrix,
  saveMatrixJob,
  saveMatrixTiming,
  saveSiteRows
} from '../../services/PermissionMatrix';
import { parseSiteUrls } from '../../services/SiteAdminBulk';
import styles from '../AdminCenter.module.scss';
import { useAdmin } from '../shared/context';
import { graphErrorText, useGraphScopes } from '../shared/graph';
import { useAutoResume } from '../shared/useAutoResume';
import { lostSession, SESSION_PAUSE } from '../../services/session';
import { keepAwake, sleep } from '../../core/timer';
import { useSiteSource } from '../shared/siteSource';
import { hasSubsites } from '../../services/siteSource';
import { Card, Empty, Pill, StatTile, ViewHeader } from '../shared/ui';

/** Pause between sites at Gentle speed; requests themselves are paced by SPClient. */
const GENTLE_PAUSE_MS = MATRIX_GENTLE_PAUSE_S * 1000;
const MAX_FAILS_IN_A_ROW = 8;
const SAVE_EVERY_MS = 5000;
const MAX_PRINCIPALS = 10;
const SHOW_MAX = 5000;
const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

type SiteRef = { url: string; title: string };

function duration(sec: number): string {
  if (sec < 90) {
    return `${Math.max(1, Math.round(sec))} seconds`;
  }
  if (sec < 5400) {
    return `${Math.round(sec / 60)} minutes`;
  }
  return `${(sec / 3600).toFixed(1)} hours`;
}

const DEPTH_NAMES: { [k in MatrixDepth]: string } = {
  lists: 'Lists and libraries only',
  unique: 'Down to objects with own permissions',
  all: 'Every folder, file and item'
};

/** "Estimated time" per depth, from scans already run on this tenant in this browser. */
function estimateText(t: MatrixTiming, depth: MatrixDepth, subsites: boolean, sites: number, speed: MatrixSpeed): string {
  const lines = (['lists', 'unique', 'all'] as MatrixDepth[]).map((d) => {
    const e = matrixEstimate(t, d, subsites, sites, speed);
    return `${d === depth ? '▸ ' : '  '}${DEPTH_NAMES[d]}: ${e === undefined ? 'not measured yet' : `about ${duration(e)}`}`;
  });
  const any = lines.some((l) => l.indexOf('about') >= 0);
  return (
    `\n\nEstimated time for ${sites.toLocaleString()} site${sites === 1 ? '' : 's'} (${speed === 'gentle' ? 'Gentle' : 'Normal'}${subsites ? ', with subsites' : ''}):\n` +
    lines.join('\n') +
    (any ? '\nFrom the speed of your earlier scans; sites differ a lot in size.' : '\nMeasured as sites finish, so the next run shows real times. Lists and libraries only costs about the same as the Access report; a good first pass to find the sites worth a deep scan.')
  );
}
type Scope = 'this' | 'list' | 'filter' | 'all';
type ShowType = 'all' | 'sites' | 'lists' | 'Folder' | 'File' | 'Item';
interface IPickedGroup {
  id: string;
  name: string;
  kind: 'security' | 'm365';
}

const TYPE_GROUPS: { [k in ShowType]: MatrixObject[] } = {
  all: [],
  sites: ['Site', 'Subsite'],
  lists: ['Library', 'List'],
  Folder: ['Folder'],
  File: ['File'],
  Item: ['Item']
};

function shortName(p: IMatrixPrincipal): string {
  const m = /^(.*?) </.exec(p.label);
  return (m ? m[1] : p.label.replace(/ \((security group|Microsoft 365 group)\)$/, '')).substring(0, 40);
}

/**
 * Permission matrix: the access of up to 10 people and groups on every site, subsite, list,
 * library, folder, file and item, and how they get it, like the matrix reports of migration
 * tools. One request per object with its own permissions; resumable; CSV export.
 */
export const PermissionMatrixView: React.FC = () => {
  const ctx = useAdmin();
  const origin = (/^(https:\/\/[^/]+)/i.exec(ctx.homeWebUrl) || [''])[1];
  const access = useGraphScopes();
  const usersOk = !!access.scopes && hasScope(access.scopes, 'User.Read.All');
  const groupsOk = !!access.scopes && hasScope(access.scopes, 'Group.Read.All');

  const [peopleText, setPeopleText] = React.useState('');
  const [groups, setGroups] = React.useState<IPickedGroup[]>([]);
  const [groupText, setGroupText] = React.useState('');
  const [groupFound, setGroupFound] = React.useState<Array<{ id: string; displayName: string; kind: 'm365' | 'security' }> | undefined>();
  const [groupPick, setGroupPick] = React.useState<string | undefined>();
  const [manualType, setManualType] = React.useState<'security' | 'm365'>('security');
  const [scope, setScope] = React.useState<Scope>('this');
  const [siteFilter, setSiteFilter] = React.useState('');
  const [siteList, setSiteList] = React.useState('');
  const [depth, setDepth] = React.useState<MatrixDepth>('unique');
  const [subsites, setSubsites] = React.useState(true);
  const [lists, setLists] = React.useState(true);
  const [noAccessRows, setNoAccessRows] = React.useState(false);
  const [speed, setSpeed] = React.useState<MatrixSpeed>('gentle');
  const source = useSiteSource();

  const [job, setJob] = React.useState<IMatrixJob | undefined>();
  const sitesRef = React.useRef<SiteRef[]>([]);
  const resultsRef = React.useRef<{ [i: number]: ISiteResult }>({});
  const [version, setVersion] = React.useState(0);
  const [loadingSaved, setLoadingSaved] = React.useState(true);
  const [waiting, setWaiting] = React.useState(false);
  const [running, setRunning] = React.useState(false);
  const [busy, setBusy] = React.useState<string | undefined>();
  const [now, setNow] = React.useState<string | undefined>();
  const [message, setMessage] = React.useState<{ kind: MessageBarType; text: string } | undefined>();
  const [storageOk, setStorageOk] = React.useState(true);
  const [show, setShow] = React.useState<ShowType>('all');
  const [onlyUnique, setOnlyUnique] = React.useState(false);
  const [query, setQuery] = React.useState('');
  const runRef = React.useRef<{ stop: boolean; reason?: string; user?: boolean }>({ stop: true });
  const jobRef = React.useRef<IMatrixJob | undefined>(job);
  jobRef.current = job;
  const mounted = React.useRef(true);

  React.useEffect(() => {
    const onUnload = (): void => {
      if (jobRef.current) {
        saveMatrixJob(jobRef.current);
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

  // The saved job and its results come back from IndexedDB; an interrupted run carries on by itself.
  React.useEffect(() => {
    loadMatrixJob()
      .then(async (saved) => {
        if (!saved || !mounted.current || jobRef.current) {
          return;
        }
        resultsRef.current = await loadSiteRows(saved.job.id);
        if (mounted.current && !jobRef.current) {
          sitesRef.current = saved.sites;
          setJob(saved.job);
          setWaiting(!!saved.job.autoResume && !saved.job.finished);
          setVersion((v) => v + 1);
        }
      })
      .catch(() => undefined)
      .then(() => mounted.current && setLoadingSaved(false));
  }, []);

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

  const addGroup = (): void => {
    let g: IPickedGroup | undefined;
    if (groupsOk && groupFound) {
      const f = groupFound.filter((x) => x.id === groupPick)[0];
      g = f ? { id: f.id, name: f.displayName, kind: f.kind } : undefined;
    } else {
      const id = groupText.trim().toLowerCase();
      if (!GUID.test(id)) {
        setMessage({ kind: MessageBarType.error, text: 'Enter the group’s object id (a GUID from Entra ID).' });
        return;
      }
      g = { id, name: id, kind: manualType };
    }
    if (g && !groups.some((x) => x.id === (g as IPickedGroup).id)) {
      setGroups(groups.concat(g));
      setGroupText('');
      setGroupFound(undefined);
      setGroupPick(undefined);
    }
  };

  /** People and groups, with the group memberships that make the matching work. */
  const resolvePrincipals = async (): Promise<IMatrixPrincipal[] | undefined> => {
    const people = parseAddresses(peopleText);
    if (!people.length && !groups.length) {
      setMessage({ kind: MessageBarType.error, text: 'Enter at least one person or add a group.' });
      return undefined;
    }
    if (people.length + groups.length > MAX_PRINCIPALS) {
      setMessage({ kind: MessageBarType.error, text: `Up to ${MAX_PRINCIPALS} people and groups per report.` });
      return undefined;
    }
    const out: IMatrixPrincipal[] = [];
    const missing: string[] = [];
    for (const e of people) {
      setBusy(`Reading ${e}…`);
      if (!usersOk || e.indexOf('|') >= 0) {
        out.push({ kind: 'user', key: e, label: e });
        continue;
      }
      const u = await ctx.graph.findUser(e).catch(() => undefined);
      if (!u) {
        missing.push(e);
        continue;
      }
      const upn = u.userPrincipalName || e;
      const p: IMatrixPrincipal = { kind: 'user', key: upn, label: `${u.displayName} <${u.mail || upn}>`, external: u.userType === 'Guest' || /#ext#/i.test(upn) };
      try {
        const map: { [id: string]: string } = {};
        (await ctx.graph.transitiveGroups('users', u.id)).forEach((g) => (map[g.id] = g.displayName));
        p.groups = map;
        const owns: { [id: string]: string } = {};
        (await ctx.graph.userGroups(u.id, 'ownedObjects').catch((): Array<{ id: string; displayName: string }> => [])).forEach((g) => (owns[g.id] = g.displayName));
        p.owns = owns;
      } catch {
        // Memberships not readable: this person is checked with SharePoint's effective permission.
        p.groups = undefined;
      }
      out.push(p);
    }
    if (missing.length) {
      setMessage({ kind: MessageBarType.error, text: `Not found in the directory: ${missing.join(', ')}` });
      return undefined;
    }
    for (const g of groups) {
      const map: { [id: string]: string } = {};
      if (groupsOk) {
        setBusy(`Reading ${g.name}…`);
        (await ctx.graph.transitiveGroups('groups', g.id).catch(() => [])).forEach((x) => (map[x.id] = x.displayName));
      }
      out.push({ kind: g.kind, key: g.id, label: `${g.name} (${g.kind === 'm365' ? 'Microsoft 365 group' : 'security group'})`, groups: map });
    }
    return out;
  };

  // Paused by a lost sign-in or connection, or interrupted by leaving the page: carry on when SharePoint answers.
  useAutoResume(ctx.client, ctx.homeWebUrl, waiting && !running && !!job && !job.finished, () => {
    if (jobRef.current && !jobRef.current.finished) {
      void run(jobRef.current);
    }
  });

  const run = async (j: IMatrixJob): Promise<void> => {
    const sites = sitesRef.current;
    const token = { stop: false, reason: undefined as string | undefined, session: false, user: false };
    setWaiting(false);
    j.autoResume = true;
    runRef.current = token;
    setRunning(true);
    setMessage(undefined);
    const scanner = new PermissionMatrixScanner(ctx.client);
    const timing = await loadMatrixTiming();
    const queue = remainingMatrix(j);
    j.pending = [];
    let failsInARow = 0;
    let lastSave = 0;
    const persist = (force: boolean): void => {
      if (force || Date.now() - lastSave > SAVE_EVERY_MS) {
        lastSave = Date.now();
        void saveMatrixJob(j).then((ok) => {
          if (mounted.current && !ok) {
            setStorageOk(false);
          }
        });
      }
      if (mounted.current) {
        setVersion((v) => v + 1);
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
          const later = (j.withSubsites || []).indexOf(i) >= 0;
          if (j.skipSubsites && !later && (await hasSubsites(ctx.client, sites[i].url))) {
            // Has subsites: set aside for a later run (one small request).
            j.setAside = (j.setAside || []).filter((x) => x !== i).concat(i);
            j.pending = j.pending.filter((x) => x !== i);
            failsInARow = 0;
            persist(false);
            continue;
          }
          const t0 = Date.now();
          const res = await scanner.scanSite(sites[i], j.principals, later ? { ...j.options, subsites: true } : j.options, () => token.stop, (t) => mounted.current && setNow(t));
          // Written before the site counts as done, so a reload never loses a finished site.
          const ok = await saveSiteRows(j.id, i, res);
          if (!ok && mounted.current) {
            setStorageOk(false);
          }
          resultsRef.current[i] = res;
          if (!later) {
            addTiming(timing, j.options.depth, j.options.subsites, Date.now() - t0);
          }
          j.failed = j.failed.filter((f) => f.i !== i);
          failsInARow = 0;
        } catch (e) {
          if (e instanceof CancelledError) {
            // Not a site problem: it stays pending and is done again on resume.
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
          const err = matrixError(e);
          j.failed = j.failed.filter((f) => f.i !== i).concat({ i, error: err });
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
    await keepAwake('matrix', () => Promise.all(j.speed === 'gentle' ? [worker()] : [worker(), worker()]));
    void saveMatrixTiming(timing);
    j.finished = !queue.length && !j.pending.length;
    // Carries on by itself (on reconnect, or when the page is opened again) unless finished or stopped by you.
    j.autoResume = !j.finished && !token.user && (token.session || !token.reason);
    persist(true);
    const total = Object.keys(resultsRef.current).reduce((n, k) => n + resultsRef.current[Number(k)].rows.length, 0);
    ctx.log('Permission matrix', `${j.principals.map((p) => p.label).join(', ')}: ${j.next - j.pending.length} of ${j.total} sites, ${total} objects`, true);
    if (mounted.current) {
      setRunning(false);
      setNow(undefined);
      if (token.session) {
        setMessage({ kind: MessageBarType.warning, text: SESSION_PAUSE });
        setWaiting(true);
      } else if (token.reason) {
        setMessage({ kind: MessageBarType.warning, text: token.reason });
      } else if (j.finished) {
        setMessage({
          kind: j.failed.length ? MessageBarType.warning : MessageBarType.success,
          text: `Finished: ${total.toLocaleString()} objects across ${j.total.toLocaleString()} site${j.total === 1 ? '' : 's'}${j.failed.length ? `; ${j.failed.length} site${j.failed.length === 1 ? '' : 's'} could not be read (Retry failed)` : ''}${(j.setAside || []).length ? `; ${(j.setAside || []).length} set aside because they have subsites` : ''}.`
        });
      } else {
        setMessage({ kind: MessageBarType.info, text: 'Stopped. Progress is saved: Resume carries on from here, even after closing the page (the site that was in progress is read again).' });
      }
    }
  };

  const start = async (): Promise<void> => {
    setMessage(undefined);
    setBusy('Preparing…');
    try {
      let sites: SiteRef[];
      let from = '';
      if (scope === 'this') {
        sites = [{ url: trimSlash(ctx.target.siteUrl), title: ctx.target.title }];
      } else if (scope === 'list') {
        sites = parseSiteUrls(siteList, origin);
        if (!sites.length) {
          setMessage({ kind: MessageBarType.error, text: `Paste site addresses on ${origin}, one per line.` });
          return;
        }
      } else {
        const src = await source.load(scope === 'filter' ? siteFilter : '', setBusy);
        sites = src.sites;
        from = src.from;
      }
      if (!sites.length) {
        setMessage({ kind: MessageBarType.warning, text: 'No sites match.' });
        return;
      }
      const principals = await resolvePrincipals();
      if (!principals) {
        return;
      }
      const effective = principals.filter((p) => p.kind === 'user' && !p.groups);
      const options: IMatrixOptions = { subsites, lists, depth, noAccessRows };
      const skip = (scope === 'filter' || scope === 'all') && source.skipSubsites;
      const timing = await loadMatrixTiming();
      const ok = await ctx.confirm({
        title: 'Build the permission matrix',
        message:
          `Check ${principals.length} ${principals.length === 1 ? 'person or group' : 'people and groups'} on ${sites.length.toLocaleString()} site${sites.length === 1 ? '' : 's'}` +
          `${subsites ? ' and their subsites' : ''}, ${depth === 'lists' ? 'down to lists and libraries' : depth === 'unique' ? 'down to every folder, file and item with its own permissions' : 'down to every folder, file and item'}. ` +
          (from ? `Sites ${from}. ` : '') +
          (skip ? 'Site collections that have subsites are set aside (one small request each) to scan, with their subsites, in a later run. ' : '') +
          'One request per site, per list or library, per 5,000 items' +
          `${depth === 'lists' ? '' : ' and per object with its own permissions'}` +
          (effective.length ? `, plus one per such object for ${effective.length === 1 ? 'one person' : `${effective.length} people`} whose group memberships cannot be read` : '') +
          `. ${speed === 'gentle' ? 'Gentle: one site at a time, with short pauses.' : 'Normal: two sites at a time.'} Large sites can take a while; progress is saved after every site, so you can stop, close the page and resume later.` +
          estimateText(timing, depth, subsites && !skip, sites.length, speed),
        confirmText: 'Start'
      });
      if (!ok) {
        return;
      }
      await clearMatrixJob();
      const j: IMatrixJob = { v: 1, id: String(Date.now()), principals, options, skipSubsites: skip, setAside: [], from: from || undefined, speed, next: 0, pending: [], failed: [], started: Date.now(), saved: Date.now(), finished: false, total: sites.length };
      sitesRef.current = sites;
      resultsRef.current = {};
      setStorageOk(await saveMatrixJob(j, sites));
      setJob(j);
      setShow('all');
      setQuery('');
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

  /** The sites set aside for having subsites: scanned now, with their subsites, into this report. */
  const scanSetAside = async (): Promise<void> => {
    if (!job || !job.setAside || !job.setAside.length) {
      return;
    }
    const n = job.setAside.length;
    const ok = await ctx.confirm({
      title: 'Scan the sites with subsites',
      message: `Scan the ${n.toLocaleString()} site collection${n === 1 ? '' : 's'} set aside for having subsites, including every subsite? The results are added to this report. Progress is saved, so you can stop and resume.`,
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
      downloadCsv('permission-matrix-sites-with-subsites.csv', ['Site URL', 'Site title'], job.setAside.map((i) => [sitesRef.current[i] ? sitesRef.current[i].url : '', sitesRef.current[i] ? sitesRef.current[i].title : '']));
    }
  };

  const discard = async (): Promise<void> => {
    const ok = await ctx.confirm({ title: 'Discard the report', message: 'Remove the saved progress and results of this report from this browser? Export first if you need them.', confirmText: 'Discard', danger: true });
    if (ok) {
      await clearMatrixJob();
      resultsRef.current = {};
      setJob(undefined);
      sitesRef.current = [];
      setMessage(undefined);
    }
  };

  // All rows, in site order.
  const allRows = React.useMemo(() => {
    const out: IMatrixRow[] = [];
    Object.keys(resultsRef.current)
      .map(Number)
      .sort((a, b) => a - b)
      .forEach((i) => resultsRef.current[i].rows.forEach((r) => out.push(r)));
    return out;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [version, job]);
  const notes = React.useMemo(() => {
    const out: string[] = [];
    Object.keys(resultsRef.current).forEach((k) => resultsRef.current[Number(k)].notes.forEach((n) => out.push(`${sitesRef.current[Number(k)] ? sitesRef.current[Number(k)].url : ''}: ${n}`)));
    return out;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [version, job]);

  const filtered = React.useMemo(() => {
    const q = query.trim().toLowerCase();
    const types = TYPE_GROUPS[show];
    return allRows.filter(
      (r) =>
        (!types.length || types.indexOf(r.type) >= 0) &&
        (!onlyUnique || (r.unique && r.type !== 'Site')) &&
        (!q || (r.name + ' ' + r.url + ' ' + r.cells.map((c) => (c ? c.l + ' ' + c.h : '')).join(' ')).toLowerCase().indexOf(q) >= 0)
    );
  }, [allRows, show, onlyUnique, query]);

  const fileBase = (): string => {
    const p = job && job.principals[0];
    const who = p ? (p.key.split('@')[0] || 'matrix').replace(/[^A-Za-z0-9_-]+/g, '-').substring(0, 30) : 'matrix';
    return `permission-matrix-${who}${job && job.principals.length > 1 ? `-and-${job.principals.length - 1}-more` : ''}${job && job.finished ? '' : '-partial'}`;
  };
  const exportMatrix = (): void => {
    if (job) {
      const c = matrixCsv(job.principals, filtered);
      downloadCsv(`${fileBase()}.csv`, c.headers, c.rows);
    }
  };
  const exportDetailed = (): void => {
    if (job) {
      const c = detailedCsv(job.principals, filtered);
      downloadCsv(`${fileBase()}-detailed.csv`, c.headers, c.rows);
    }
  };
  const exportFailed = (): void => {
    if (job) {
      downloadCsv('permission-matrix-failed-sites.csv', ['Site URL', 'Site title', 'Error'], job.failed.map((f) => [sitesRef.current[f.i] ? sitesRef.current[f.i].url : '', sitesRef.current[f.i] ? sitesRef.current[f.i].title : '', f.error]));
    }
  };

  const processed = job ? Math.max(0, job.next - job.pending.length) : 0;
  const columns: IColumn[] = job
    ? [
        {
          key: 'o',
          name: 'Object',
          minWidth: 260,
          maxWidth: 420,
          isResizable: true,
          onRender: (r: IMatrixRow) => (
            <div style={{ minWidth: 0, whiteSpace: 'normal' }}>
              <Pill kind={r.type === 'Site' || r.type === 'Subsite' ? 'info' : undefined}>{r.type}</Pill>{' '}
              <a href={r.url} target="_blank" rel="noopener noreferrer" className={styles.link} style={{ wordBreak: 'break-word' }}>
                {r.name}
              </a>{' '}
              {r.unique && r.type !== 'Site' && <Pill kind="warning">Own permissions</Pill>}
              <div className={styles.muted} style={{ fontSize: 12, overflow: 'hidden', textOverflow: 'ellipsis' }}>
                {r.web}
              </div>
            </div>
          )
        },
        ...job.principals.map(
          (p, i): IColumn => ({
            key: `p${i}`,
            name: shortName(p),
            ariaLabel: p.label,
            minWidth: 150,
            maxWidth: 260,
            isResizable: true,
            onRender: (r: IMatrixRow) => {
              const c = r.cells[i];
              return c ? (
                <div style={{ whiteSpace: 'normal' }} title={c.h}>
                  <strong>{c.l}</strong>
                  <div className={styles.muted} style={{ fontSize: 12 }}>
                    {c.h}
                  </div>
                </div>
              ) : (
                <span className={styles.muted}>No access</span>
              );
            }
          })
        )
      ]
    : [];

  const canEdit = !running && !busy && !loadingSaved;
  const principalsCount = parseAddresses(peopleText).length + groups.length;
  const effectiveNote = job && job.principals.some((p) => p.kind === 'user' && !p.groups);
  return (
    <div className={styles.view}>
      <ViewHeader title="Permission matrix" hint="What people and groups can reach, down to folders, files and items, and how they get it. One column per person or group; resumable; CSV export." />

      {job && !running && !job.finished && (
        <MessageBar
          messageBarType={MessageBarType.warning}
          isMultiline
          actions={
            <div className={styles.actions}>
              <PrimaryButton onClick={() => run(job)} disabled={loadingSaved}>
                Resume
              </PrimaryButton>
              <DefaultButton onClick={discard}>Discard</DefaultButton>
            </div>
          }
        >
          Unfinished report for <strong>{job.principals.map((p) => p.label).join(', ')}</strong>: {processed.toLocaleString()} of {job.total.toLocaleString()} sites done, last saved {formatDateTime(new Date(job.saved))}. Resume carries on from where it stopped.
        </MessageBar>
      )}

      <Card title="Who">
        <TextField
          label={`People (e-mail addresses, separated by ; or new lines)`}
          multiline
          rows={2}
          placeholder="ann@contoso.com; bob@contoso.com"
          value={peopleText}
          onChange={(_, v) => setPeopleText(v || '')}
          disabled={!canEdit}
          styles={{ root: { maxWidth: 560 } }}
        />
        {groupsOk ? (
          <div className={styles.actions} style={{ alignItems: 'flex-end', marginTop: 8 }}>
            <TextField label="Groups: name starts with" value={groupText} onChange={(_, v) => setGroupText(v || '')} onKeyDown={(e) => e.key === 'Enter' && groupText.trim() && findGroups()} disabled={!canEdit} styles={{ root: { width: 260 } }} />
            <DefaultButton onClick={findGroups} disabled={!canEdit || !groupText.trim()}>
              Find
            </DefaultButton>
            {groupFound && (
              <>
                <Dropdown
                  ariaLabel="Group"
                  placeholder={groupFound.length ? 'Choose a group' : 'No group starts with that'}
                  selectedKey={groupPick || null}
                  options={groupFound.map((g) => ({ key: g.id, text: `${g.displayName} (${g.kind === 'm365' ? 'Microsoft 365' : 'security'})` }))}
                  onChange={(_, o) => o && setGroupPick(String(o.key))}
                  disabled={!canEdit || !groupFound.length}
                  styles={{ root: { width: 320 } }}
                />
                <PrimaryButton onClick={addGroup} disabled={!canEdit || !groupPick}>
                  Add group
                </PrimaryButton>
              </>
            )}
          </div>
        ) : (
          <div className={styles.actions} style={{ alignItems: 'flex-end', marginTop: 8 }}>
            <TextField label="Group object id (from Entra ID)" placeholder="00000000-0000-0000-0000-000000000000" value={groupText} onChange={(_, v) => setGroupText(v || '')} disabled={!canEdit} styles={{ root: { width: 320 } }} />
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
            <PrimaryButton onClick={addGroup} disabled={!canEdit || !groupText.trim()}>
              Add group
            </PrimaryButton>
          </div>
        )}
        {groups.length > 0 && (
          <div className={styles.actions} style={{ marginTop: 8 }} aria-label="Groups added">
            {groups.map((g) => (
              <span key={g.id} style={{ display: 'inline-flex', alignItems: 'center' }}>
                <Pill kind="info">
                  {g.name} ({g.kind === 'm365' ? 'Microsoft 365' : 'security'})
                </Pill>
                <IconButton iconProps={{ iconName: 'Cancel' }} title={`Remove ${g.name}`} ariaLabel={`Remove ${g.name}`} onClick={() => setGroups(groups.filter((x) => x.id !== g.id))} disabled={!canEdit} />
              </span>
            ))}
          </div>
        )}
        <p className={styles.muted} style={{ fontSize: 12, marginBottom: 0 }}>
          {principalsCount} of {MAX_PRINCIPALS} people and groups. Each one becomes a column.{' '}
          {usersOk && groupsOk
            ? 'Access through security groups, Microsoft 365 groups (also nested), SharePoint groups, Everyone and site collection admin rights is shown, with how.'
            : 'Group memberships cannot be read until the Microsoft Graph access is approved (Settings → API access): people are then checked with SharePoint’s own effective permission (accurate, but without “how”, and one extra request per object with its own permissions).'}
        </p>
      </Card>

      <Card title="Where and how deep">
        <ChoiceGroup
          label="Sites"
          selectedKey={scope}
          onChange={(_, o) => o && setScope(o.key as Scope)}
          options={[
            { key: 'this', text: `This site (${ctx.target.title || ctx.target.siteUrl})` },
            { key: 'list', text: 'A list of sites' },
            { key: 'filter', text: 'Sites whose title or address contains…' },
            { key: 'all', text: 'All sites (no OneDrive)' }
          ]}
          disabled={!canEdit}
        />
        {scope === 'list' && (
          <TextField label="Site addresses, one per line" multiline rows={4} value={siteList} onChange={(_, v) => setSiteList(v || '')} disabled={!canEdit} placeholder={`${origin}/sites/finance`} styles={{ root: { maxWidth: 560 } }} />
        )}
        {scope === 'filter' && <TextField label="Title or address contains" value={siteFilter} onChange={(_, v) => setSiteFilter(v || '')} disabled={!canEdit} styles={{ root: { width: 340 } }} />}
        {(scope === 'filter' || scope === 'all') && source.render(!canEdit, 'Skip site collections that have subsites (set them aside to scan, with their subsites, in a later run)')}

        <ChoiceGroup
          label="Depth"
          selectedKey={depth}
          onChange={(_, o) => o && setDepth(o.key as MatrixDepth)}
          options={[
            { key: 'lists', text: 'Sites, lists and libraries' },
            { key: 'unique', text: 'Plus every folder, file and item with its own permissions (recommended)' },
            { key: 'all', text: 'Plus every folder, file and item, inherited ones too (largest report)' }
          ]}
          disabled={!canEdit}
        />
        <div className={styles.actions} style={{ marginTop: 10, flexWrap: 'wrap', gap: 16 }}>
          <Checkbox label="Include subsites" checked={subsites} onChange={(_, v) => setSubsites(!!v)} disabled={!canEdit} />
          <Checkbox label="Include lists (not only libraries)" checked={lists} onChange={(_, v) => setLists(!!v)} disabled={!canEdit} />
          <Checkbox label="Also list objects where none of them has access" checked={noAccessRows} onChange={(_, v) => setNoAccessRows(!!v)} disabled={!canEdit} />
        </div>
        <ChoiceGroup
          label="Speed"
          selectedKey={speed}
          onChange={(_, o) => o && setSpeed(o.key as MatrixSpeed)}
          options={[
            { key: 'gentle', text: 'Gentle (recommended): one site at a time, with short pauses' },
            { key: 'normal', text: 'Normal: two sites at a time' }
          ]}
          disabled={!canEdit}
        />
        <div className={styles.actions} style={{ marginTop: 10 }}>
          <PrimaryButton iconProps={{ iconName: 'Table' }} onClick={start} disabled={!canEdit || principalsCount === 0}>
            {busy || 'Build matrix'}
          </PrimaryButton>
        </div>
        <p className={styles.muted} style={{ marginBottom: 0, fontSize: 12 }}>
          Only reads; nothing is changed. You need to be able to open the sites (site collection administrator); sites you cannot open are listed as failed. &ldquo;Limited Access&rdquo; is left out (it only lets people pass through to something shared deeper). Starting a new report replaces the saved one.
        </p>
        {!storageOk && <MessageBar messageBarType={MessageBarType.warning}>This browser would not save the progress (private window or storage full): keep this page open until the report finishes, and export it.</MessageBar>}
      </Card>

      {message && (
        <MessageBar messageBarType={message.kind} isMultiline onDismiss={() => setMessage(undefined)}>
          {message.text}
        </MessageBar>
      )}

      {job && (
        <>
          <Card
            title={`Report for ${job.principals.length} ${job.principals.length === 1 ? 'person or group' : 'people and groups'}`}
            right={
              <div className={styles.actions}>
                {running ? (
                  <DefaultButton iconProps={{ iconName: 'Pause' }} onClick={() => {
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
                      <DefaultButton iconProps={{ iconName: 'Refresh' }} onClick={retryFailed} disabled={loadingSaved}>
                        Retry {job.failed.length} failed
                      </DefaultButton>
                    )}
                    <DefaultButton onClick={discard}>Discard</DefaultButton>
                  </>
                )}
              </div>
            }
          >
            <ProgressIndicator
              label={`${processed.toLocaleString()} of ${job.total.toLocaleString()} sites done${running ? '' : job.finished ? ' (finished)' : ' (stopped)'}`}
              description={
                running && now
                  ? `Reading ${now}`
                  : `Started ${formatDateTime(new Date(job.started))} · saved ${formatDateTime(new Date(job.saved))} · ${job.speed} speed · ${
                      job.options.depth === 'lists' ? 'lists and libraries' : job.options.depth === 'unique' ? 'down to objects with own permissions' : 'every folder, file and item'
                    }`
              }
              percentComplete={job.total ? processed / job.total : undefined}
            />
            <p className={styles.muted} style={{ fontSize: 12 }}>
              {job.principals.map((p) => p.label).join(' · ')}
            </p>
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
              <StatTile icon="Table" label="Objects in the report" value={allRows.length.toLocaleString()} tone="brand" onClick={() => { setShow('all'); setOnlyUnique(false); }} />
              <StatTile icon="Permissions" label="With own permissions" value={allRows.filter((r) => r.unique && r.type !== 'Site').length.toLocaleString()} onClick={() => setOnlyUnique(true)} />
              <StatTile icon="Page" label="Folders, files and items" value={allRows.filter((r) => r.type === 'Folder' || r.type === 'File' || r.type === 'Item').length.toLocaleString()} />
              {(job.skipSubsites || (job.withSubsites || []).length > 0) && (
                <StatTile icon="Org" label="Set aside: have subsites" value={(job.setAside || []).length.toLocaleString()} sub={(job.withSubsites || []).length ? `${(job.withSubsites || []).length.toLocaleString()} scanned with subsites` : undefined} onClick={(job.setAside || []).length ? exportSetAside : undefined} />
              )}
              <StatTile icon="Warning" label="Sites not read" value={job.failed.length.toLocaleString()} tone={job.failed.length ? 'warning' : 'good'} onClick={job.failed.length ? exportFailed : undefined} sub={job.failed.length ? 'click to export the list' : undefined} />
            </div>
            {effectiveNote && (
              <MessageBar messageBarType={MessageBarType.info} isMultiline>
                Some people were checked with SharePoint&rsquo;s effective permission (their group memberships could not be read): their cells say &ldquo;Effective permission&rdquo; instead of how.
              </MessageBar>
            )}
            {notes.length > 0 && (
              <details style={{ marginTop: 8 }}>
                <summary className={styles.muted}>{notes.length} note{notes.length === 1 ? '' : 's'} (parts that could not be read)</summary>
                <ul style={{ fontSize: 12 }}>
                  {notes.slice(0, 200).map((n, k) => (
                    <li key={k}>{n}</li>
                  ))}
                </ul>
              </details>
            )}
          </Card>

          <Card
            title={`${filtered.length.toLocaleString()} objects`}
            right={
              <div className={styles.actions}>
                <Dropdown
                  ariaLabel="Show"
                  selectedKey={show}
                  onChange={(_, o) => o && setShow(o.key as ShowType)}
                  options={[
                    { key: 'all', text: 'Everything' },
                    { key: 'sites', text: 'Sites and subsites' },
                    { key: 'lists', text: 'Lists and libraries' },
                    { key: 'Folder', text: 'Folders' },
                    { key: 'File', text: 'Files' },
                    { key: 'Item', text: 'List items' }
                  ]}
                  styles={{ root: { width: 170 } }}
                />
                <DefaultButton iconProps={{ iconName: 'Download' }} onClick={exportMatrix} disabled={!filtered.length}>
                  Export matrix (CSV)
                </DefaultButton>
                <DefaultButton iconProps={{ iconName: 'Download' }} onClick={exportDetailed} disabled={!filtered.length}>
                  Export detailed (CSV)
                </DefaultButton>
              </div>
            }
          >
            <div className={styles.actions} style={{ marginBottom: 8, alignItems: 'center' }}>
              <SearchBox placeholder="Filter by name, address, access or how" value={query} onChange={(_, v) => setQuery(v || '')} styles={{ root: { width: 340 } }} />
              <Checkbox label="Only objects with own permissions" checked={onlyUnique} onChange={(_, v) => setOnlyUnique(!!v)} />
            </div>
            {loadingSaved ? (
              <Empty text="Loading saved results…" />
            ) : filtered.length === 0 ? (
              <Empty text={running ? 'Nothing found yet.' : 'Nothing to show.'} />
            ) : (
              <DetailsList items={filtered.slice(0, SHOW_MAX)} columns={columns} selectionMode={SelectionMode.none} layoutMode={DetailsListLayoutMode.fixedColumns} />
            )}
            {filtered.length > SHOW_MAX && <p className={styles.muted}>Showing {SHOW_MAX.toLocaleString()}; the exports have all {filtered.length.toLocaleString()} (with the filters above).</p>}
            <p className={styles.muted} style={{ fontSize: 12, marginBottom: 0 }}>
              Exports follow the filters above. Matrix: one row per object, an access and a how column per person or group. Detailed: one row per object and person or group with access.
            </p>
          </Card>
        </>
      )}
    </div>
  );
};
