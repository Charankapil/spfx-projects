import * as React from 'react';
import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  Checkbox,
  DefaultButton,
  Dialog,
  DialogFooter,
  DialogType,
  Icon,
  MessageBar,
  MessageBarType,
  Pivot,
  PivotItem,
  PrimaryButton,
  ProgressIndicator,
  Stack,
  Spinner,
  SpinnerSize,
  Text
} from '@fluentui/react';

import { IReInheritProps } from './IReInheritProps';
import { Logo } from './Logo';
import { OptionsPanel } from './OptionsPanel';
import { ReportHistory } from './ReportHistory';
import { computeStats, KIND_ICONS, ReportView } from './ReportView';
import { ScopePicker } from './ScopePicker';
import { SiteAvatar } from './SiteAvatar';
import { SitePickerPanel } from './SitePickerPanel';
import { formatCompact } from './format';
import styles from './ReInherit.module.scss';
import { DEFAULT_OPTIONS, IRestoreOptions } from '../models/IRestoreOptions';
import { IDLE_PROGRESS, IRunProgress } from '../models/IRunProgress';
import { IRunReport, KIND_LABELS } from '../models/IRunReport';
import { IScopeNode } from '../models/IScopeNode';
import { ITargetSite } from '../models/ITargetSite';
import { IUniqueObject, ObjectKind } from '../models/IUniqueObject';
import { InheritanceRestorer } from '../services/InheritanceRestorer';
import { ReportStore } from '../services/ReportStore';
import { ScopeService } from '../services/ScopeService';
import { SiteService } from '../services/SiteService';
import { GENTLE_GAP_MS, isCancelled, newId, SpRest, STANDARD_GAP_MS } from '../services/SpRest';
import { UniquePermissionScanner } from '../services/UniquePermissionScanner';

type Stage = 'setup' | 'scanning' | 'review' | 'restoring' | 'done';

interface INotice {
  type: MessageBarType;
  text: string;
}

const STEPS = ['Choose scope', 'Scan', 'Review', 'Restore', 'Report'];
const STEP_OF: { [stage in Stage]: number } = { setup: 0, scanning: 1, review: 2, restoring: 3, done: 4 };

/** Found in the scan and not excluded; or failed / left unprocessed by an earlier restore pass. */
function isRestorable(o: IUniqueObject): boolean {
  return o.status === 'found' || o.status === 'failed' || o.status === 'skipped';
}

function plural(n: number, noun: string, format: (n: number) => string = (x) => x.toLocaleString()): string {
  return `${format(n)} ${noun}${n === 1 ? '' : 's'}`;
}

function errorText(err: unknown, fallback: string): string {
  return err instanceof Error ? err.message : fallback;
}

export const ReInherit: React.FC<IReInheritProps> = (props) => {
  const { context } = props;
  const restRef = useRef<SpRest>();
  if (!restRef.current) {
    restRef.current = new SpRest(context);
  }
  const rest = restRef.current;
  const hostUrl = context.pageContext.site.absoluteUrl.replace(/\/+$/, '');
  const hostTitle = context.pageContext.web.title;
  // Reports for every site are kept centrally, on the site hosting this page.
  const store = useMemo(() => new ReportStore(context, rest), [context, rest]);
  const siteService = useMemo(() => new SiteService(rest, hostUrl), [rest, hostUrl]);

  // The site collection being cleaned up: this page's site to start with, any other on request.
  const [target, setTarget] = useState<ITargetSite | undefined>(undefined);
  const [targetError, setTargetError] = useState<string | undefined>(undefined);
  const [pickerOpen, setPickerOpen] = useState(false);
  const scopeService = useMemo(() => (target ? new ScopeService(rest, target.url) : undefined), [rest, target]);
  // Resetting inheritance needs Manage Permissions on the target site; without it every reset would 403.
  const canManage = !!target && target.canManage;

  useEffect(() => {
    let active = true;
    siteService
      .resolve(hostUrl)
      .then((site) => active && setTarget(site))
      .catch((err) => active && setTargetError(errorText(err, 'This site could not be read.')));
    return () => {
      active = false;
    };
  }, [siteService, hostUrl]);

  const [tab, setTab] = useState<string>('cleanup');
  const [stage, setStage] = useState<Stage>('setup');
  const [selected, setSelected] = useState<Map<string, IScopeNode>>(new Map());
  const [options, setOptions] = useState<IRestoreOptions>(DEFAULT_OPTIONS);
  const [progress, setProgress] = useState<IRunProgress>(IDLE_PROGRESS);
  const [report, setReport] = useState<IRunReport | undefined>(undefined);
  const [notice, setNotice] = useState<INotice | undefined>(undefined);
  const [confirmOpen, setConfirmOpen] = useState(false);
  const [confirmChecked, setConfirmChecked] = useState(false);
  const [historyToken, setHistoryToken] = useState(0);
  const [cancelRequested, setCancelRequested] = useState(false);
  const [pausedUntil, setPausedUntil] = useState<{ until: number; reason: string } | undefined>(undefined);
  const [, setTick] = useState(0);

  const busy = stage === 'scanning' || stage === 'restoring';

  // Show the user when (and for how long) everything is paused because SharePoint is throttling.
  useEffect(() => {
    rest.onThrottle = (seconds, reason) => setPausedUntil({ until: Date.now() + seconds * 1000, reason });
    return () => {
      rest.onThrottle = undefined;
    };
  }, [rest]);
  useEffect(() => {
    if (!pausedUntil) {
      return undefined;
    }
    const timer = window.setInterval(() => {
      if (Date.now() >= pausedUntil.until) {
        setPausedUntil(undefined);
      }
      setTick((t) => t + 1);
    }, 1000);
    return () => window.clearInterval(timer);
  }, [pausedUntil]);

  const applySpeed = useCallback(
    (o: IRestoreOptions): number => {
      const gentle = o.speed !== 'standard';
      rest.setPace(gentle ? GENTLE_GAP_MS : STANDARD_GAP_MS);
      return gentle ? 1 : 2;
    },
    [rest]
  );

  // A scan or restore runs in this browser tab; leaving the page stops it.
  useEffect(() => {
    if (!busy) {
      return undefined;
    }
    const handler = (e: BeforeUnloadEvent): string => {
      e.preventDefault();
      e.returnValue = 'ReInherit is still running. Leaving the page stops it.';
      return e.returnValue;
    };
    window.addEventListener('beforeunload', handler);
    return () => window.removeEventListener('beforeunload', handler);
  }, [busy]);

  const toggleScope = useCallback((node: IScopeNode, checked: boolean) => {
    setSelected((prev) => {
      const next = new Map<string, IScopeNode>();
      prev.forEach((value, key) => next.set(key, value));
      if (checked) {
        next.set(node.key, node);
      } else {
        next.delete(node.key);
      }
      return next;
    });
  }, []);

  const saveReport = useCallback(
    async (r: IRunReport, successText: string): Promise<void> => {
      try {
        await store.save(r);
        setHistoryToken((t) => t + 1);
        setNotice({ type: MessageBarType.success, text: successText });
      } catch (err) {
        setNotice({
          type: MessageBarType.warning,
          text: `The report could not be saved to the site (${errorText(err, 'unknown error')}). Export it to CSV before leaving the page.`
        });
      }
    },
    [store]
  );

  const startScan = useCallback(() => {
    if (!target || !scopeService) {
      return;
    }
    const scopes: IScopeNode[] = [];
    selected.forEach((node) => scopes.push(node));
    if (scopes.length === 0) {
      return;
    }
    rest.reset();
    const lanes = applySpeed(options);
    setPausedUntil(undefined);
    setCancelRequested(false);
    setNotice(undefined);
    setReport(undefined);
    setProgress({ ...IDLE_PROGRESS, phase: 'scanning' });
    setStage('scanning');

    const run = async (): Promise<void> => {
      const startedAt = new Date().toISOString();
      const scanner = new UniquePermissionScanner(
        rest,
        scopeService,
        target.serverRelativeUrl,
        options,
        (p) => setProgress(p),
        lanes
      );
      try {
        const result = await scanner.scan(scopes);
        const r: IRunReport = {
          id: newId(),
          siteUrl: target.url,
          siteTitle: target.title,
          mode: 'scan',
          runBy: context.pageContext.user.displayName,
          startedAt,
          scanCompletedAt: new Date().toISOString(),
          completedAt: new Date().toISOString(),
          scopes: scopes.map((s) => ({ kind: s.kind, title: s.title, url: s.serverRelativeUrl })),
          options: { ...options },
          stats: result.stats,
          objects: result.objects,
          scanErrors: result.errors
        };
        r.stats = computeStats(r);
        setReport(r);
        setStage('review');
        await saveReport(
          r,
          r.objects.length > 0
            ? 'Scan finished and saved to Reports. Review what was found, exclude anything that should stay unique, then restore inheritance.'
            : 'Scan finished and saved to Reports. Nothing in this scope has unique permissions.'
        );
      } catch (err) {
        rest.reset();
        setStage('setup');
        setNotice(
          isCancelled(err)
            ? { type: MessageBarType.info, text: 'Scan cancelled. Nothing was changed.' }
            : { type: MessageBarType.error, text: errorText(err, 'The scan failed.') }
        );
      }
    };
    run().catch(() => undefined);
  }, [selected, options, rest, scopeService, context, saveReport, applySpeed, target]);

  const startRestore = useCallback(() => {
    if (!report) {
      return;
    }
    setConfirmOpen(false);
    setConfirmChecked(false);
    rest.reset();
    const lanes = applySpeed(report.options);
    setPausedUntil(undefined);
    setCancelRequested(false);
    setNotice(undefined);

    const targets = report.objects.filter(isRestorable);
    // A retry starts clean: it must not inherit "cancelled" from the run before it.
    const r: IRunReport = { ...report, mode: 'restore', restoreStartedAt: new Date().toISOString(), cancelled: undefined };
    setReport(r);
    setStage('restoring');
    setProgress({ ...progress, phase: 'restoring', restoreDone: 0, restoreTotal: targets.length, restored: 0, failed: 0 });

    const run = async (): Promise<void> => {
      const restorer = new InheritanceRestorer(rest, (p) =>
        setProgress((prev) => ({
          ...prev,
          phase: 'restoring',
          currentItem: p.current,
          restoreDone: p.done,
          restoreTotal: p.total,
          restored: p.restored,
          failed: p.failed
        })),
        lanes
      );
      let failure: string | undefined;
      try {
        await restorer.restore(targets, r.options.backupPermissions);
      } catch (err) {
        if (isCancelled(err)) {
          r.cancelled = true;
        } else {
          failure = errorText(err, 'The restore stopped unexpectedly.');
        }
      }
      for (const o of targets) {
        if (o.status === 'found') {
          o.status = 'skipped';
          o.message = r.cancelled ? 'Not processed: the run was cancelled.' : 'Not processed: the run stopped early.';
        }
      }
      // Stop leaves the client in its cancelled state, which would make saving the report fail too.
      rest.reset();
      const final: IRunReport = { ...r, objects: [...r.objects], completedAt: new Date().toISOString() };
      final.stats = computeStats(final);
      setReport(final);
      setStage('done');
      const summary =
        `Inheritance restored on ${final.stats.restored.toLocaleString()} object(s)` +
        (final.stats.failed ? `, ${final.stats.failed.toLocaleString()} failed` : '') +
        (final.cancelled ? ' before the run was cancelled' : '') +
        '. The report is saved under Reports.';
      await saveReport(final, summary);
      if (final.stats.failed > 0 && !failure) {
        setNotice({
          type: MessageBarType.warning,
          text: `${summary} Filter the report by "Failed" to see why, then use "Retry failed" once it is fixed.`
        });
      }
      if (failure) {
        setNotice({ type: MessageBarType.error, text: `${failure} ${summary}` });
      }
    };
    run().catch(() => undefined);
  }, [report, rest, progress, saveReport, applySpeed]);

  const cancel = useCallback(() => {
    setCancelRequested(true);
    rest.cancel();
  }, [rest]);

  const setExcluded = useCallback(
    (objects: IUniqueObject[], excluded: boolean) => {
      if (!report) {
        return;
      }
      for (const o of objects) {
        if (excluded && o.status === 'found') {
          o.status = 'excluded';
        } else if (!excluded && o.status === 'excluded') {
          o.status = 'found';
        }
      }
      const next = { ...report, objects: [...report.objects] };
      next.stats = computeStats(next);
      setReport(next);
    },
    [report]
  );

  const switchSite = useCallback((site: ITargetSite) => {
    setPickerOpen(false);
    setTargetError(undefined);
    setTarget(site);
    // A selection or result belongs to the site it came from.
    setSelected(new Map());
    setReport(undefined);
    setStage('setup');
    setProgress(IDLE_PROGRESS);
    setTab('cleanup');
    setNotice(undefined);
  }, []);

  const startOver = useCallback(() => {
    setStage('setup');
    setReport(undefined);
    setNotice(undefined);
    setProgress(IDLE_PROGRESS);
  }, []);

  const toRestore = report ? report.objects.filter(isRestorable) : [];
  const retryable = stage === 'done' ? toRestore.length : 0;
  const restoreCounts = useMemo(() => {
    const counts: { [kind: string]: number } = {};
    toRestore.forEach((o) => {
      counts[o.kind] = (counts[o.kind] || 0) + 1;
    });
    return counts;
  }, [toRestore]);

  const currentStep = STEP_OF[stage];

  const progressLabel =
    stage === 'scanning'
      ? `Checked ${plural(progress.itemsChecked, 'item', formatCompact)} in ${plural(progress.listsChecked, 'list')} across ${plural(progress.websChecked, 'site')} · ${progress.uniqueFound.toLocaleString()} with unique permissions`
      : `Restored ${(progress.restored || 0).toLocaleString()} of ${(progress.restoreTotal || 0).toLocaleString()}` +
        (progress.failed ? ` · ${progress.failed.toLocaleString()} failed` : '');
  const progressPercent =
    stage === 'scanning'
      ? progress.listTitle && progress.listItemsTotal
        ? Math.min(1, (progress.listItemsDone || 0) / progress.listItemsTotal)
        : undefined
      : progress.restoreTotal
      ? (progress.restoreDone || 0) / progress.restoreTotal
      : undefined;

  const selectedList: IScopeNode[] = [];
  selected.forEach((n) => selectedList.push(n));

  return (
    <div className={styles.reInherit}>
      <header className={styles.hero}>
        <div className={styles.heroBrand}>
          <Logo size={56} className={styles.heroLogo} />
          <div className={styles.heroText}>
            <div className={styles.heroEyebrow}>Permission inheritance restorer</div>
            <h2 className={styles.heroTitle}>{props.description || 'ReInherit'}</h2>
            <div className={styles.heroMeta}>
              Find unique permissions on any site collection and put sites, libraries, folders and files back on
              inherited permissions, with a report of every change.
            </div>
          </div>
        </div>

        <div className={styles.siteCard} aria-live="polite">
          <div className={styles.siteCardLabel}>Working on</div>
          {target ? (
            <div className={styles.siteCardBody}>
              <SiteAvatar url={target.url} title={target.title} className={styles.siteAvatarLarge} />
              <div className={styles.siteCardText}>
                <div className={styles.siteCardTitle} title={target.title}>
                  {target.title}
                </div>
                <a className={styles.siteCardUrl} href={target.url} target="_blank" rel="noopener noreferrer" data-interception="off">
                  {target.url.replace(/^https?:\/\//, '')}
                </a>
                <span className={target.canManage ? styles.accessGood : styles.accessLimited}>
                  <Icon iconName={target.canManage ? 'Shield' : 'Lock'} />
                  {target.isSiteAdmin ? 'Site collection admin' : target.canManage ? 'Can manage permissions' : 'Read only for you'}
                </span>
              </div>
            </div>
          ) : targetError ? (
            <div className={styles.siteCardError}>{targetError}</div>
          ) : (
            <Spinner size={SpinnerSize.small} label="Checking your access…" labelPosition="right" />
          )}
          <DefaultButton
            className={styles.siteCardButton}
            text="Change site"
            iconProps={{ iconName: 'Switch' }}
            disabled={busy}
            title={busy ? 'Finish or stop the current run first' : 'Work on another site collection'}
            onClick={() => setPickerOpen(true)}
          />
        </div>
      </header>

      <SitePickerPanel
        isOpen={pickerOpen}
        service={siteService}
        current={target}
        host={{ url: hostUrl, title: hostTitle }}
        onPick={switchSite}
        onDismiss={() => setPickerOpen(false)}
      />

      {notice && (
        <MessageBar messageBarType={notice.type} onDismiss={() => setNotice(undefined)} isMultiline>
          {notice.text}
        </MessageBar>
      )}

      <div className={styles.toolbar}>
        <Pivot selectedKey={tab} onLinkClick={(item) => item && setTab(item.props.itemKey || 'cleanup')} className={styles.tabs}>
          <PivotItem headerText="Clean up" itemKey="cleanup" itemIcon="Sync" />
          <PivotItem headerText="Reports" itemKey="reports" itemIcon="ReportDocument" />
        </Pivot>
        {tab === 'cleanup' && canManage && (
          <ol className={styles.steps} aria-label="Progress">
            {STEPS.map((label, i) => {
              const state = i < currentStep ? 'done' : i === currentStep ? 'active' : 'pending';
              return (
                <li key={label} className={`${styles.step} ${styles[state]}`} aria-current={state === 'active' ? 'step' : undefined}>
                  <span className={styles.stepDot}>{state === 'done' ? <Icon iconName="CheckMark" /> : i + 1}</span>
                  <span className={styles.stepLabel}>{label}</span>
                </li>
              );
            })}
          </ol>
        )}
      </div>

      {tab === 'reports' && <ReportHistory store={store} refreshToken={historyToken} hostSiteUrl={hostUrl} hostSiteTitle={hostTitle} />}

      {tab === 'cleanup' && target && !canManage && (
        <div className={styles.blockedCard}>
          <span className={styles.blockedIcon}>
            <Icon iconName="Lock" />
          </span>
          <div>
            <div className={styles.blockedTitle}>You can&apos;t restore inheritance on {target.title}</div>
            <div className={styles.blockedText}>
              That needs Manage Permissions on the site (site owners have it) or site collection administrator rights.
              Choose another site, or open saved reports under Reports.
            </div>
          </div>
          <PrimaryButton text="Change site" iconProps={{ iconName: 'Switch' }} onClick={() => setPickerOpen(true)} />
        </div>
      )}

      {tab === 'cleanup' && canManage && scopeService && target && (
        <>
          {busy && (
            <div className={styles.progressCard}>
              <div className={styles.progressHead}>
                <span className={styles.progressPulse} aria-hidden="true" />
                <span className={styles.progressTitle}>
                  {stage === 'scanning' ? `Finding unique permissions in ${target.title}` : `Restoring inheritance in ${target.title}`}
                </span>
                <span className={styles.spacer} />
                {stage === 'restoring' && (
                  <DefaultButton
                    text={cancelRequested ? 'Stopping after this batch…' : 'Stop'}
                    iconProps={{ iconName: 'CircleStop' }}
                    disabled={cancelRequested}
                    onClick={cancel}
                  />
                )}
              </div>
              <ProgressIndicator description={progressLabel} percentComplete={progressPercent} barHeight={6} />
              {pausedUntil && pausedUntil.until > Date.now() && (
                <div className={styles.pausedNote} role="status">
                  <Icon iconName="Clock" /> {pausedUntil.reason}. Everything is paused for{' '}
                  {Math.ceil((pausedUntil.until - Date.now()) / 1000)}s and then continues on its own - nothing has
                  failed.
                </div>
              )}
              <Text variant="small" block className={styles.currentItem}>
                {stage === 'scanning' && progress.listTitle
                  ? `Reading ${progress.listTitle} (${Math.round((progressPercent || 0) * 100)}% of item IDs)`
                  : progress.currentItem}
              </Text>
            </div>
          )}

          {(stage === 'setup' || stage === 'scanning') && (
            <div className={styles.setupGrid}>
              <section className={styles.card}>
                <div className={styles.cardHead}>
                  <span className={styles.cardNumber}>1</span>
                  <div>
                    <div className={styles.cardTitle}>What to clean up</div>
                    <div className={styles.cardHint}>
                      Tick sites, libraries, lists or folders in {target.title}. Expand a library to pick folders.{' '}
                      <span className={styles.pillUnique}>Unique</span> marks objects with their own permissions.
                    </div>
                  </div>
                </div>
                <ScopePicker key={target.url} service={scopeService} selected={selected} onToggle={toggleScope} disabled={busy} />
              </section>
              <section className={styles.card}>
                <div className={styles.cardHead}>
                  <span className={styles.cardNumber}>2</span>
                  <div>
                    <div className={styles.cardTitle}>How to restore</div>
                    <div className={styles.cardHint}>Choose how far down to go and how gently to run.</div>
                  </div>
                </div>
                <OptionsPanel options={options} onChange={setOptions} disabled={busy} />
                <div className={styles.runBox}>
                  <div className={styles.runBoxTitle}>
                    {selectedList.length === 0
                      ? 'Nothing selected yet'
                      : `${selectedList.length.toLocaleString()} selected`}
                  </div>
                  {selectedList.length > 0 && (
                    <div className={styles.scopeChips}>
                      {selectedList.map((n) => (
                        <span key={n.key} className={styles.scopeChip} title={n.serverRelativeUrl}>
                          <Icon iconName={KIND_ICONS[(n.kind === 'web' ? 'web' : n.kind) as ObjectKind]} /> {n.title}
                        </span>
                      ))}
                    </div>
                  )}
                  <Stack horizontal tokens={{ childrenGap: 8 }} className={styles.runBoxActions}>
                    {stage === 'setup' ? (
                      <PrimaryButton
                        text="Find unique permissions"
                        iconProps={{ iconName: 'Search' }}
                        disabled={selectedList.length === 0}
                        onClick={startScan}
                      />
                    ) : (
                      <DefaultButton
                        text={cancelRequested ? 'Cancelling…' : 'Cancel scan'}
                        iconProps={{ iconName: 'Cancel' }}
                        disabled={cancelRequested}
                        onClick={cancel}
                      />
                    )}
                  </Stack>
                  <div className={styles.hint}>
                    <Icon iconName="ReadingMode" /> Scanning only reads. Nothing changes until you confirm the restore.
                  </div>
                </div>
              </section>
            </div>
          )}

          {report && stage !== 'scanning' && (
            <ReportView
              report={report}
              selectable={stage === 'review'}
              onSetExcluded={setExcluded}
              actions={
                stage === 'review' ? (
                  <>
                    <DefaultButton text="Back" iconProps={{ iconName: 'Back' }} onClick={startOver} />
                    <PrimaryButton
                      text={`Restore inheritance (${toRestore.length.toLocaleString()})`}
                      iconProps={{ iconName: 'Sync' }}
                      disabled={toRestore.length === 0}
                      onClick={() => setConfirmOpen(true)}
                    />
                  </>
                ) : stage === 'done' ? (
                  <>
                    {retryable > 0 && (
                      <DefaultButton
                        text={`Retry failed / unprocessed (${retryable.toLocaleString()})`}
                        iconProps={{ iconName: 'Refresh' }}
                        onClick={() => setConfirmOpen(true)}
                      />
                    )}
                    <PrimaryButton text="New clean-up" iconProps={{ iconName: 'Add' }} onClick={startOver} />
                  </>
                ) : undefined
              }
            />
          )}
        </>
      )}

      <Dialog
        hidden={!confirmOpen}
        onDismiss={() => setConfirmOpen(false)}
        dialogContentProps={{
          type: DialogType.largeHeader,
          title: `Restore inheritance on ${toRestore.length.toLocaleString()} object(s)?`,
          subText: target ? `In ${target.title} (${target.url.replace(/^https?:\/\//, '')})` : undefined
        }}
        modalProps={{ isBlocking: true }}
        minWidth={420}
      >
        <ul className={styles.confirmList}>
          {Object.keys(restoreCounts).map((kind) => (
            <li key={kind}>
              <Icon iconName={KIND_ICONS[kind as ObjectKind]} /> {restoreCounts[kind].toLocaleString()}{' '}
              {KIND_LABELS[kind as ObjectKind].toLowerCase()}
              {restoreCounts[kind] === 1 ? '' : 's'}
            </li>
          ))}
        </ul>
        <p className={styles.confirmText}>
          Their unique permissions are deleted and they take their permissions from their parent again. People who were
          given access only on these objects - including through sharing links - lose it.
          {report && report.options.backupPermissions
            ? ' The permissions they have now are recorded in the report first.'
            : ' Backup is off, so the report will not record who had access.'}
        </p>
        <Checkbox
          label="I understand this can't be undone automatically"
          checked={confirmChecked}
          onChange={(_, c) => setConfirmChecked(!!c)}
        />
        <DialogFooter>
          <PrimaryButton text="Restore inheritance" disabled={!confirmChecked} onClick={startRestore} />
          <DefaultButton text="Cancel" onClick={() => setConfirmOpen(false)} />
        </DialogFooter>
      </Dialog>
    </div>
  );
};
