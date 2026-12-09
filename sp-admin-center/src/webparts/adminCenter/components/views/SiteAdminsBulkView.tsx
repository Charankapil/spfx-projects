import * as React from 'react';
import {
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
import { CancelledError, entityOf, trimSlash } from '../../core/SPClient';
import { parseAddresses } from '../../services/addresses';
import { downloadCsv } from '../../services/exportCsv';
import { formatDateTime } from '../../services/format';
import { hasScope } from '../../services/GraphApi';
import {
  ADMIN_HEADERS,
  AdminAction,
  adminRows,
  clearAdminJob,
  IAdminAccount,
  IAdminJob,
  IAdminResult,
  loadAdminJob,
  parseSiteUrls,
  powerShellFor,
  remainingAdmin,
  saveAdminJob,
  SiteAdminBulk,
  toAccount
} from '../../services/SiteAdminBulk';
import styles from '../AdminCenter.module.scss';
import { useAdmin } from '../shared/context';
import { graphErrorText, useGraphScopes } from '../shared/graph';
import { useAutoResume } from '../shared/useAutoResume';
import { lostSession, SESSION_PAUSE } from '../../services/session';
import { keepAwake, sleep } from '../../core/timer';
import { useSiteSource } from '../shared/siteSource';
import { hasSubsites } from '../../services/siteSource';
import { Card, Empty, Pill, StatTile, ViewHeader } from '../shared/ui';

const GENTLE_PAUSE_MS = 500;
const MAX_FAILS_IN_A_ROW = 8;
const SAVE_EVERY_MS = 5000;
const MAX_ACCOUNTS = 20;

type Show = 'all' | 'changed' | 'blocked' | 'nothing' | 'error';
type SiteRef = { url: string; title: string };

function downloadText(fileName: string, text: string): void {
  const blob = new Blob([text], { type: 'text/plain;charset=utf-8' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

/**
 * Add or remove one or more site collection administrators on many sites at once: all sites,
 * sites matching a filter, or a pasted list. Preview first; gentle by default; resumable.
 */
export const SiteAdminsBulkView: React.FC = () => {
  const ctx = useAdmin();
  const origin = (/^(https:\/\/[^/]+)/i.exec(ctx.homeWebUrl) || [''])[1];
  const access = useGraphScopes();
  const usersOk = !!access.scopes && hasScope(access.scopes, 'User.Read.All');

  const [action, setAction] = React.useState<AdminAction>('add');
  const [accountsText, setAccountsText] = React.useState('');
  const [scope, setScope] = React.useState<'all' | 'filter' | 'list'>('list');
  const [siteFilter, setSiteFilter] = React.useState('');
  const [siteList, setSiteList] = React.useState('');
  const [speed, setSpeed] = React.useState<'gentle' | 'normal'>('gentle');
  const source = useSiteSource();

  const [job, setJob] = React.useState<IAdminJob | undefined>();
  const sitesRef = React.useRef<SiteRef[]>([]);
  const [loadingSaved, setLoadingSaved] = React.useState(true);
  const [waiting, setWaiting] = React.useState(false);
  const [, setTick] = React.useState(0);
  const [running, setRunning] = React.useState(false);
  const [busy, setBusy] = React.useState<string | undefined>();
  const [message, setMessage] = React.useState<{ kind: MessageBarType; text: string } | undefined>();
  const [storageOk, setStorageOk] = React.useState(true);
  const [show, setShow] = React.useState<Show>('all');
  const [query, setQuery] = React.useState('');
  const runRef = React.useRef<{ stop: boolean; reason?: string; user?: boolean }>({ stop: true });
  const jobRef = React.useRef<IAdminJob | undefined>(job);
  jobRef.current = job;
  const mounted = React.useRef(true);

  React.useEffect(() => {
    const onUnload = (): void => {
      if (jobRef.current) {
        saveAdminJob(jobRef.current);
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
    loadAdminJob()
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

  /** The signed-in admin's exact login, so "yourself" is recognised even when e-mail and UPN differ. */
  const myLogin = async (): Promise<string> => {
    try {
      const me = entityOf<{ LoginName?: string }>(await ctx.client.get(`${trimSlash(ctx.homeWebUrl)}/_api/web/currentuser?$select=LoginName`));
      return me.LoginName || ctx.currentUser;
    } catch {
      return ctx.currentUser;
    }
  };

  const resolveAccounts = async (): Promise<IAdminAccount[] | undefined> => {
    const entries = parseAddresses(accountsText);
    if (!entries.length) {
      setMessage({ kind: MessageBarType.error, text: 'Enter at least one account (e-mail or user name).' });
      return undefined;
    }
    if (entries.length > MAX_ACCOUNTS) {
      setMessage({ kind: MessageBarType.error, text: `Up to ${MAX_ACCOUNTS} accounts per run.` });
      return undefined;
    }
    const out: IAdminAccount[] = [];
    const missing: string[] = [];
    for (const e of entries) {
      if (usersOk && e.indexOf('|') < 0) {
        // Use the real UPN (guests and people whose e-mail differs from their sign-in name).
        const u = await ctx.graph.findUser(e).catch(() => undefined);
        if (!u) {
          missing.push(e);
          continue;
        }
        out.push(toAccount(u.userPrincipalName || e, `${u.displayName} <${u.userPrincipalName || e}>`));
      } else {
        out.push(toAccount(e));
      }
    }
    if (missing.length) {
      setMessage({ kind: MessageBarType.error, text: `Not found in the directory: ${missing.join(', ')}` });
      return undefined;
    }
    return out;
  };

  // Paused by a lost sign-in or connection, or interrupted by leaving the page: carry on when SharePoint answers.
  useAutoResume(ctx.client, ctx.homeWebUrl, waiting && !running && !!job && !job.finished, () => {
    if (jobRef.current && !jobRef.current.finished) {
      void run(jobRef.current);
    }
  });

  const run = async (j: IAdminJob): Promise<void> => {
    const sites = sitesRef.current;
    const token = { stop: false, reason: undefined as string | undefined, session: false, user: false };
    setWaiting(false);
    j.autoResume = true;
    runRef.current = token;
    setRunning(true);
    setMessage(undefined);
    const bulk = new SiteAdminBulk(ctx.client, await myLogin());
    const queue = remainingAdmin(j);
    j.pending = [];
    let failsInARow = 0;
    let lastSave = 0;
    const persist = (force: boolean): void => {
      if (force || Date.now() - lastSave > SAVE_EVERY_MS) {
        lastSave = Date.now();
        void saveAdminJob(j).then((ok) => {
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
        if (i >= j.next) {
          j.next = i + 1;
        }
        if ((j.setAside || []).indexOf(i) >= 0) {
          continue;
        }
        j.pending.push(i);
        try {
          if (j.skipSubsites && (j.withSubsites || []).indexOf(i) < 0 && (await hasSubsites(ctx.client, sites[i].url))) {
            // Has subsites: set aside for a later run (one small request).
            j.setAside = (j.setAside || []).filter((x) => x !== i).concat(i);
            j.pending = j.pending.filter((x) => x !== i);
            failsInARow = 0;
            persist(false);
            continue;
          }
          const rows = await bulk.processSite(sites[i], j.accounts, j.action, j.apply);
          // A resumed site may have been half done: replace its earlier rows, never duplicate them.
          j.rows = j.rows.filter((r) => r.siteUrl !== trimSlash(sites[i].url)).concat(rows);
          rows.filter((r) => r.changed && j.apply).forEach((r) => ctx.log(j.action === 'add' ? 'Add site collection admin' : 'Remove site collection admin', `${r.upn} → ${r.siteUrl}`, true));
          failsInARow = 0;
        } catch (e) {
          if (e instanceof CancelledError) {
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
          const err = ((e as Error).message || String(e)).substring(0, 140);
          j.failed = j.failed.filter((f) => f.i !== i).concat({ i, error: err });
          failsInARow++;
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
    await keepAwake('siteAdmins', () => Promise.all(j.speed === 'gentle' ? [worker()] : [worker(), worker()]));
    j.finished = !queue.length && !j.pending.length;
    // Carries on by itself (on reconnect, or when the page is opened again) unless finished or stopped by you.
    j.autoResume = !j.finished && !token.user && (token.session || !token.reason);
    persist(true);
    if (mounted.current) {
      setRunning(false);
      const changed = j.rows.filter((r) => r.changed).length;
      const blocked = j.rows.filter((r) => r.blocked).length;
      if (token.session) {
        setMessage({ kind: MessageBarType.warning, text: SESSION_PAUSE });
        setWaiting(true);
      } else if (token.reason) {
        setMessage({ kind: MessageBarType.warning, text: token.reason });
      } else if (j.finished) {
        setMessage({
          kind: blocked || j.failed.length ? MessageBarType.warning : MessageBarType.success,
          text:
            `${j.apply ? 'Finished' : 'Preview finished'}: ${changed.toLocaleString()} change${changed === 1 ? '' : 's'} ${j.apply ? 'made' : 'to make'}` +
            (blocked ? `; ${blocked.toLocaleString()} could not be made here (download the PowerShell script)` : '') +
            (j.failed.length ? `; ${j.failed.length} site${j.failed.length === 1 ? '' : 's'} not reached (Retry failed)` : '') +
            ((j.setAside || []).length ? `; ${(j.setAside || []).length} set aside because they have subsites` : '') +
            '.'
        });
      } else {
        setMessage({ kind: MessageBarType.info, text: 'Stopped. Progress is saved: Resume carries on from here, even after closing the page.' });
      }
    }
  };

  const start = async (apply: boolean): Promise<void> => {
    setMessage(undefined);
    setBusy(apply ? 'Preparing…' : 'Preparing the preview…');
    try {
      const accounts = await resolveAccounts();
      if (!accounts) {
        return;
      }
      let sites: SiteRef[];
      let from = 'pasted';
      if (scope === 'list') {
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
      const who = accounts.map((a) => a.upn).join(', ');
      const self = accounts.some((a) => a.upn === ctx.currentUser.toLowerCase());
      const perSite = 1 + accounts.length * (action === 'add' ? 2 : 1);
      const secs = sites.length * (speed === 'gentle' ? perSite * 0.35 + GENTLE_PAUSE_MS / 1000 : (perSite * 0.35) / 2);
      const ok = await ctx.confirm({
        title: apply ? (action === 'add' ? 'Add site collection admins' : 'Remove site collection admins') : 'Preview',
        message:
          (apply ? `${action === 'add' ? 'Add' : 'Remove'} ${who} ${action === 'add' ? 'as site collection admin on' : 'from the site collection admins of'} ${sites.length.toLocaleString()} site${sites.length === 1 ? '' : 's'}? ` : `Check ${sites.length.toLocaleString()} site${sites.length === 1 ? '' : 's'} without changing anything. `) +
          (scope !== 'list' ? `Sites ${from}. ` : '') +
          (scope !== 'list' && source.skipSubsites ? 'Site collections that have subsites are set aside (one small request each) for a later run. ' : '') +
          (action === 'remove' ? 'A site is never left without a site collection admin. ' : '') +
          (apply && action === 'remove' && self ? 'You are in the list: you will lose site collection admin rights on those sites (handled last on each site). ' : '') +
          `Up to ${perSite} request${perSite === 1 ? '' : 's'} per site, ${speed === 'gentle' ? 'one site at a time' : 'two sites at a time'}: roughly ${secs < 90 ? `${Math.max(1, Math.round(secs))} seconds` : secs < 5400 ? `${Math.round(secs / 60)} minutes` : `${(secs / 3600).toFixed(1)} hours`}. ` +
          'Progress is saved, so you can stop and resume.',
        confirmText: apply ? (action === 'add' ? 'Add admins' : 'Remove admins') : 'Run preview',
        danger: apply && action === 'remove'
      });
      if (!ok) {
        return;
      }
      const j: IAdminJob = { v: 1, id: String(Date.now()), action, apply, accounts, skipSubsites: scope !== 'list' && source.skipSubsites, setAside: [], from, speed, next: 0, pending: [], rows: [], failed: [], started: Date.now(), saved: Date.now(), finished: false, total: sites.length };
      sitesRef.current = sites;
      setStorageOk(await saveAdminJob(j, sites));
      setJob(j);
      setBusy(undefined);
      await run(j);
    } catch (e) {
      setMessage({ kind: MessageBarType.error, text: graphErrorText(e) });
    } finally {
      setBusy(undefined);
    }
  };

  /** After a preview: run the same accounts, action and sites for real. */
  const applyPreview = async (): Promise<void> => {
    if (!job || job.apply) {
      return;
    }
    const todo = job.rows.filter((r) => r.changed).length;
    const ok = await ctx.confirm({
      title: 'Make the changes',
      message: `Make the ${todo.toLocaleString()} change${todo === 1 ? '' : 's'} the preview found (${job.action === 'add' ? 'add' : 'remove'} ${job.accounts.map((a) => a.upn).join(', ')})? Every site is checked again as it is changed.`,
      confirmText: job.action === 'add' ? 'Add admins' : 'Remove admins',
      danger: job.action === 'remove'
    });
    if (!ok) {
      return;
    }
    // Only the sites where the preview found something to change.
    const urls: { [u: string]: boolean } = {};
    job.rows.filter((r) => r.changed).forEach((r) => (urls[r.siteUrl.toLowerCase()] = true));
    const changedSites = sitesRef.current.filter((s) => urls[trimSlash(s.url).toLowerCase()]);
    // Sites set aside in the preview stay set aside (not processed) in this run.
    const asideSites = (job.setAside || []).map((i) => sitesRef.current[i]).filter((s) => !!s);
    const sites = changedSites.concat(asideSites);
    const setAside = asideSites.map((_, k) => changedSites.length + k);
    const j: IAdminJob = { ...job, id: String(Date.now()), apply: true, next: 0, pending: [], rows: [], failed: [], setAside, withSubsites: [], started: Date.now(), saved: Date.now(), finished: false, total: sites.length };
    sitesRef.current = sites;
    setStorageOk(await saveAdminJob(j, sites));
    setJob(j);
    await run(j);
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

  /** The sites set aside for having subsites: processed now, into this same run. */
  const processSetAside = async (): Promise<void> => {
    if (!job || !job.setAside || !job.setAside.length) {
      return;
    }
    const n = job.setAside.length;
    const ok = await ctx.confirm({
      title: job.apply ? (job.action === 'add' ? 'Add site collection admins' : 'Remove site collection admins') : 'Preview',
      message: `${job.apply ? (job.action === 'add' ? 'Add' : 'Remove') + ' ' + job.accounts.map((a) => a.upn).join(', ') + ' on' : 'Check'} the ${n.toLocaleString()} site collection${n === 1 ? '' : 's'} set aside for having subsites? The results are added to this run.`,
      confirmText: job.apply ? (job.action === 'add' ? 'Add admins' : 'Remove admins') : 'Run preview',
      danger: job.apply && job.action === 'remove'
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
      downloadCsv('site-admins-sites-with-subsites.csv', ['Site URL', 'Site title'], job.setAside.map((i) => [sitesRef.current[i] ? sitesRef.current[i].url : '', sitesRef.current[i] ? sitesRef.current[i].title : '']));
    }
  };

  const discard = async (): Promise<void> => {
    const ok = await ctx.confirm({ title: 'Discard', message: 'Remove the saved progress and results of this run from this browser? Export first if you need them.', confirmText: 'Discard', danger: true });
    if (ok) {
      await clearAdminJob();
      setJob(undefined);
      sitesRef.current = [];
      setMessage(undefined);
    }
  };

  const rowsAll = job ? job.rows : [];
  const rows = React.useMemo(() => {
    const q = query.trim().toLowerCase();
    return rowsAll
      .filter((r) => (show === 'changed' ? r.changed : show === 'blocked' ? r.blocked : show === 'error' ? r.error : show === 'nothing' ? !r.changed && !r.blocked && !r.error : true))
      .filter((r) => !q || (r.siteTitle + ' ' + r.siteUrl + ' ' + r.upn + ' ' + r.outcome).toLowerCase().indexOf(q) >= 0)
      .slice(0, 5000);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [rowsAll, rowsAll.length, show, query]);
  const processed = job ? Math.max(0, job.next - job.pending.length) : 0;
  const count = (f: (r: IAdminResult) => boolean): number => rowsAll.filter(f).length;
  const blockedCount = count((r) => r.blocked);

  const columns: IColumn[] = [
    {
      key: 's',
      name: 'Site',
      minWidth: 220,
      isResizable: true,
      onRender: (r: IAdminResult) => (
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
    { key: 'a', name: 'Account', minWidth: 180, isResizable: true, onRender: (r: IAdminResult) => r.upn },
    { key: 'b', name: 'Was admin', minWidth: 80, onRender: (r: IAdminResult) => (r.before === 'Admin' ? 'Yes' : r.before === 'Not admin' ? 'No' : '—') },
    {
      key: 'o',
      name: 'Result',
      minWidth: 260,
      isResizable: true,
      onRender: (r: IAdminResult) => <Pill kind={r.changed ? 'good' : r.blocked ? 'warning' : r.error ? 'critical' : undefined}>{r.outcome}</Pill>
    }
  ];

  const canEdit = !running && !busy && !loadingSaved;
  const formOk = !!accountsText.trim() && (scope !== 'list' || !!siteList.trim()) && (scope !== 'filter' || !!siteFilter.trim());
  return (
    <div className={styles.view}>
      <ViewHeader title="Site collection admins (bulk)" hint="Add or remove one or more site collection administrators on many sites at once. Preview first; nothing changes until you run it." />

      <MessageBar messageBarType={MessageBarType.info} isMultiline>
        SharePoint only lets this web part change site collection admins on sites where <strong>you are already a site collection admin</strong>. Other sites are left unchanged and listed, with a ready-to-run PowerShell script (Set-SPOUser) to finish them as a SharePoint Administrator.
      </MessageBar>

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
          Unfinished {job.apply ? '' : 'preview '}run ({job.action === 'add' ? 'add' : 'remove'} {job.accounts.map((a) => a.upn).join(', ')}): {processed.toLocaleString()} of {job.total.toLocaleString()} sites done, last saved {formatDateTime(new Date(job.saved))}.
        </MessageBar>
      )}

      <Card title="What and where">
        <ChoiceGroup
          selectedKey={action}
          onChange={(_, o) => o && setAction(o.key as AdminAction)}
          options={[
            { key: 'add', text: 'Add as site collection admin' },
            { key: 'remove', text: 'Remove from site collection admins' }
          ]}
          disabled={!canEdit}
          styles={{ flexContainer: { display: 'flex', gap: 16, flexWrap: 'wrap' } }}
        />
        <TextField label={`Accounts (up to ${MAX_ACCOUNTS})`} placeholder="E-mail addresses, one per line or separated by ; or ," multiline rows={3} value={accountsText} onChange={(_, v) => setAccountsText(v || '')} disabled={!canEdit} styles={{ root: { maxWidth: 520 } }} />
        <ChoiceGroup
          label="Sites"
          selectedKey={scope}
          onChange={(_, o) => o && setScope(o.key as 'all' | 'filter' | 'list')}
          options={[
            { key: 'list', text: 'Sites I paste below' },
            { key: 'filter', text: 'Sites whose title or address contains…' },
            { key: 'all', text: 'All site collections in the tenant' }
          ]}
          disabled={!canEdit}
        />
        {scope === 'list' && (
          <TextField label="Site addresses" placeholder={`${origin}/sites/finance\n${origin}/sites/hr`} multiline rows={5} value={siteList} onChange={(_, v) => setSiteList(v || '')} disabled={!canEdit} styles={{ root: { maxWidth: 620 } }} />
        )}
        {scope === 'filter' && <TextField label="Title or address contains" value={siteFilter} onChange={(_, v) => setSiteFilter(v || '')} disabled={!canEdit} styles={{ root: { maxWidth: 340 } }} />}
        {scope !== 'list' && source.render(!canEdit, 'Skip site collections that have subsites (set them aside for a later run)')}
        <ChoiceGroup
          label="Speed"
          selectedKey={speed}
          onChange={(_, o) => o && setSpeed(o.key as 'gentle' | 'normal')}
          options={[
            { key: 'gentle', text: 'Gentle (recommended): one site at a time, with a short pause' },
            { key: 'normal', text: 'Normal: two sites at a time' }
          ]}
          disabled={!canEdit}
        />
        <div className={styles.actions} style={{ marginTop: 10 }}>
          <DefaultButton iconProps={{ iconName: 'View' }} onClick={() => start(false)} disabled={!canEdit || !formOk}>
            Preview (no changes)
          </DefaultButton>
          <PrimaryButton iconProps={{ iconName: action === 'add' ? 'AddFriend' : 'UserRemove' }} onClick={() => start(true)} disabled={!canEdit || !formOk}>
            {busy || (action === 'add' ? 'Add admins' : 'Remove admins')}
          </PrimaryButton>
        </div>
        {!storageOk && <MessageBar messageBarType={MessageBarType.warning}>This browser would not save the progress (private window or storage full): keep this page open until the run finishes.</MessageBar>}
      </Card>

      {message && (
        <MessageBar messageBarType={message.kind} isMultiline onDismiss={() => setMessage(undefined)}>
          {message.text}
        </MessageBar>
      )}

      {job && (
        <>
          <Card
            title={`${job.apply ? '' : 'Preview: '}${job.action === 'add' ? 'Add' : 'Remove'} ${job.accounts.map((a) => a.upn).join(', ')}`}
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
                    {job.finished && !job.apply && count((r) => r.changed) > 0 && (
                      <PrimaryButton iconProps={{ iconName: 'CheckMark' }} onClick={applyPreview}>
                        Make these {count((r) => r.changed).toLocaleString()} changes
                      </PrimaryButton>
                    )}
                    {job.failed.length > 0 && <DefaultButton iconProps={{ iconName: 'Refresh' }} onClick={retryFailed}>Retry {job.failed.length} failed</DefaultButton>}
                    <DefaultButton onClick={discard}>Discard</DefaultButton>
                  </>
                )}
              </div>
            }
          >
            <ProgressIndicator
              label={`${processed.toLocaleString()} of ${job.total.toLocaleString()} sites${running ? '' : job.finished ? ' (finished)' : ' (stopped)'}`}
              description={`Started ${formatDateTime(new Date(job.started))} · saved ${formatDateTime(new Date(job.saved))} · ${job.speed} speed${job.apply ? '' : ' · preview, nothing changed'}`}
              percentComplete={job.total ? processed / job.total : undefined}
            />
            {!running && (job.setAside || []).length > 0 && (
              <MessageBar
                messageBarType={MessageBarType.info}
                isMultiline
                actions={
                  <div className={styles.actions}>
                    <PrimaryButton onClick={processSetAside}>{job.apply ? 'Process them now' : 'Preview them now'}</PrimaryButton>
                    <DefaultButton onClick={exportSetAside}>Export the list</DefaultButton>
                  </div>
                }
              >
                {(job.setAside || []).length.toLocaleString()} site collection{(job.setAside || []).length === 1 ? ' was' : 's were'} set aside because {(job.setAside || []).length === 1 ? 'it has' : 'they have'} subsites. They are saved with this run: process them now or in a later session.
              </MessageBar>
            )}
            <div className={styles.statGrid} style={{ marginTop: 10 }}>
              <StatTile icon="CheckMark" label={job.apply ? 'Changed' : 'Would change'} value={count((r) => r.changed).toLocaleString()} tone="brand" onClick={() => setShow('changed')} />
              <StatTile icon="Info" label="Nothing to do" value={count((r) => !r.changed && !r.blocked && !r.error).toLocaleString()} sub={job.action === 'add' ? 'already admin' : 'not an admin'} onClick={() => setShow('nothing')} />
              <StatTile icon="Warning" label="Needs PowerShell" value={blockedCount.toLocaleString()} tone={blockedCount ? 'warning' : 'good'} sub="you are not admin there" onClick={() => setShow('blocked')} />
              {(job.skipSubsites || (job.withSubsites || []).length > 0) && (
                <StatTile icon="Org" label="Set aside: have subsites" value={(job.setAside || []).length.toLocaleString()} sub={(job.withSubsites || []).length ? `${(job.withSubsites || []).length.toLocaleString()} done later` : undefined} onClick={(job.setAside || []).length ? exportSetAside : undefined} />
              )}
              <StatTile icon="ErrorBadge" label="Skipped or failed" value={(count((r) => r.error) + job.failed.length).toLocaleString()} tone={count((r) => r.error) + job.failed.length ? 'critical' : 'good'} onClick={() => setShow('error')} />
            </div>
          </Card>

          <Card
            title={`${rows.length.toLocaleString()} results`}
            right={
              <div className={styles.actions}>
                <Dropdown
                  ariaLabel="Show"
                  selectedKey={show}
                  onChange={(_, o) => o && setShow(o.key as Show)}
                  options={[
                    { key: 'all', text: 'All' },
                    { key: 'changed', text: job.apply ? 'Changed' : 'Would change' },
                    { key: 'nothing', text: 'Nothing to do' },
                    { key: 'blocked', text: 'Needs PowerShell' },
                    { key: 'error', text: 'Skipped or failed' }
                  ]}
                  styles={{ root: { width: 180 } }}
                />
                <DefaultButton iconProps={{ iconName: 'Download' }} onClick={() => downloadCsv(`site-admins-${job.action}${job.apply ? '' : '-preview'}${job.finished ? '' : '-partial'}.csv`, ADMIN_HEADERS, adminRows(job.rows))} disabled={!rowsAll.length}>
                  Export CSV
                </DefaultButton>
                <DefaultButton iconProps={{ iconName: 'CommandPrompt' }} onClick={() => downloadText(`site-admins-${job.action}.ps1`, powerShellFor(job.rows, job.action, origin))} disabled={!blockedCount}>
                  PowerShell for the rest
                </DefaultButton>
              </div>
            }
          >
            <SearchBox placeholder="Filter by site, account or result" value={query} onChange={(_, v) => setQuery(v || '')} styles={{ root: { maxWidth: 340, marginBottom: 8 } }} />
            {job.failed.length > 0 && (
              <MessageBar messageBarType={MessageBarType.error} isMultiline>
                {job.failed.length} site{job.failed.length === 1 ? '' : 's'} could not be reached: {job.failed.slice(0, 5).map((f) => (sitesRef.current[f.i] ? sitesRef.current[f.i].url : '?') + ` (${f.error})`).join('; ')}
                {job.failed.length > 5 ? '…' : ''}
              </MessageBar>
            )}
            {rows.length === 0 ? <Empty text={running ? 'Nothing yet.' : 'No results.'} /> : <DetailsList items={rows} columns={columns} selectionMode={SelectionMode.none} layoutMode={DetailsListLayoutMode.justified} />}
          </Card>
        </>
      )}
    </div>
  );
};
