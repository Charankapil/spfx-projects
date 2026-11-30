import * as React from 'react';
import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  DefaultButton,
  Dropdown,
  IDropdownOption,
  MessageBar,
  MessageBarType,
  PrimaryButton,
  Stack
} from '@fluentui/react';
import { SPPermission } from '@microsoft/sp-page-context';
import * as strings from 'StoragePulseWebPartStrings';

import { IStoragePulseProps } from './IStoragePulseProps';
import styles from './StoragePulse.module.scss';
import { Dashboard } from './dashboard/Dashboard';
import { FolderBreakdown } from './dashboard/FolderBreakdown';
import { formatDate, formatDuration } from './dashboard/format';
import { CentralPulse } from './CentralPulse';
import { ErrorBoundary } from './ErrorBoundary';
import { PulseMark } from './PulseMark';
import { ScanMap } from './ScanMap';
import { ScanPanel } from './ScanPanel';
import { format, thresholdLabel } from './text';
import { IScanProgress, IScanResult } from '../models/IScanResult';
import { THRESHOLD_OPTIONS } from '../services/activity';
import { exportLibrariesCsv } from '../services/ExportService';
import { canRunScan, isAllowedPerson } from '../services/access';
import { ResultsStore } from '../services/ResultsStore';
import { coverage, estimatedCount, forDisplay, isPartialCoverage } from '../services/siteMap';
import { ScanCancelledError, ScanPausedError, StorageScanService } from '../services/StorageScanService';

const INITIAL_PROGRESS: IScanProgress = {
  phase: 'idle',
  currentItem: '',
  websFound: 0,
  librariesFound: 0,
  librariesDone: 0,
  itemsExpected: 0,
  itemsRead: 0,
  filesRead: 0,
  bytesRead: 0
};

const DAY_MS = 24 * 60 * 60 * 1000;

interface INotice {
  type: MessageBarType;
  text: string;
}

/** Sites and libraries that could not be read completely (what "Retry failed" reads again). */
function countFailures(result: IScanResult): number {
  return result.libraries.filter((l) => l.error).length + result.webs.filter((w) => w.error).length;
}

function toKeys(selected: Set<string>): string[] {
  const keys: string[] = [];
  selected.forEach((k) => keys.push(k));
  return keys;
}

/** What the estimate run found, for the notice after it. */
function estimateNotice(result: IScanResult, keys: Set<string>): string {
  const chosen = result.libraries.filter((l) => keys.has(`${l.webUrl}|${l.id}`) && l.estimate);
  const failed = chosen.filter((l) => l.estimate && l.estimate.error);
  const text = format(strings.EstimateDone, { count: chosen.length - failed.length });
  return failed.length > 0
    ? `${text} ${format(strings.EstimateSomeFailed, { count: failed.length, error: (failed[0].estimate && failed[0].estimate.error) || '' })}`
    : text;
}

function readableUrl(url: string): string {
  try {
    return decodeURI(url);
  } catch {
    return url;
  }
}

function errorText(err: unknown): string {
  return err instanceof Error ? err.message : String(err);
}

export const StoragePulse: React.FC<IStoragePulseProps> = (props) => {
  const serviceRef = useRef<StorageScanService>();
  if (!serviceRef.current) {
    serviceRef.current = new StorageScanService(props.context, props.targetSite && props.targetSite.url);
  }
  const storeRef = useRef<ResultsStore>();
  if (!storeRef.current) {
    storeRef.current = new ResultsStore(props.context, props.targetSite && props.targetSite.url);
  }

  // People who manage the site save scans for everyone. Whether anyone else
  // may scan (for themselves only) is the owner's choice in the settings.
  const isOwner = useMemo(() => {
    const ctx = props.context.pageContext;
    const legacy = ctx.legacyPageContext as { isSiteAdmin?: boolean } | undefined;
    return !!(legacy && legacy.isSiteAdmin) || ctx.web.permissions.hasPermission(SPPermission.manageWeb);
  }, [props.context]);
  const isListed = useMemo(() => {
    const user = props.context.pageContext.user;
    return isAllowedPerson({ email: user.email, loginName: user.loginName }, props.scanAllowedPeople);
  }, [props.context, props.scanAllowedPeople]);
  const canScan = canRunScan(props.scanPermission, isOwner, isListed);
  // Owners, and the people the owner named, save scans for everyone; in "everyone" mode scans stay private.
  const savesForEveryone = isOwner || (props.scanPermission === 'people' && isListed);

  const [result, setResult] = useState<IScanResult | undefined>(undefined);
  const [savedBy, setSavedBy] = useState<string | undefined>(undefined);
  const [threshold, setThreshold] = useState<number>(props.thresholdMonths);
  const [isLoadingSaved, setIsLoadingSaved] = useState(true);
  const [isScanning, setIsScanning] = useState(false);
  const [isSaving, setIsSaving] = useState(false);
  const [progress, setProgress] = useState<IScanProgress>(INITIAL_PROGRESS);
  const [error, setError] = useState<string | undefined>(undefined);
  const [notice, setNotice] = useState<INotice | undefined>(undefined);
  /** An unfinished scan (paused by throttling, or interrupted) that can be resumed. */
  const [partial, setPartial] = useState<IScanResult | undefined>(undefined);
  /** The site map (choose what to scan) is open, and the libraries ticked on it as `webUrl|libraryId`. */
  const [showMap, setShowMap] = useState(false);
  const [selected, setSelected] = useState<Set<string>>(() => new Set());
  /** The central overview of other site collections, opened from this page. */
  const [showCentral, setShowCentral] = useState(false);
  const mounted = useRef(true);

  useEffect(() => {
    mounted.current = true;
    return () => {
      mounted.current = false;
      // Leaving the page (or removing the web part) stops a running scan.
      (serviceRef.current as StorageScanService).cancel();
    };
  }, []);

  useEffect(() => {
    setThreshold(props.thresholdMonths);
  }, [props.thresholdMonths]);

  useEffect(() => {
    let active = true;
    setIsLoadingSaved(true);
    setResult(undefined);
    setSavedBy(undefined);
    setPartial(undefined);
    setShowMap(false);
    setSelected(new Set());
    const store = storeRef.current as ResultsStore;
    store
      .load(props.scope)
      .then(async (saved) => {
        if (active && saved) {
          setResult(saved.result);
          setSavedBy(saved.savedBy);
        }
        // An unfinished scan is only offered when it is newer than the last complete one.
        if (savesForEveryone) {
          const unfinished = await store.loadPartial(props.scope);
          if (active && unfinished && (!saved || unfinished.result.scanCompletedAt > saved.result.scanCompletedAt)) {
            setPartial(unfinished.result);
          }
        }
      })
      .catch((err) => {
        if (active) {
          setNotice({ type: MessageBarType.warning, text: format(strings.LoadFailed, { error: errorText(err) }) });
        }
      })
      .then(() => {
        if (active) {
          setIsLoadingSaved(false);
        }
      })
      .catch(() => undefined);
    return () => {
      active = false;
    };
  }, [props.scope, savesForEveryone]);

  const resultRef = useRef<IScanResult | undefined>(undefined);
  resultRef.current = result;

  const partialRef = useRef<IScanResult | undefined>(undefined);
  partialRef.current = partial;

  const selectedRef = useRef<Set<string>>(selected);
  selectedRef.current = selected;

  const { scope, includeHidden, excludeSystemLibraries, excludedLibraries, scanSpeed, tuning, onSaved } = props;
  /**
   * Runs a full scan, resumes an unfinished one, or (retry) re-reads only what
   * failed in the current result; then saves the result for owners.
   */
  const runScan = useCallback(
    (kind: 'standard' | 'deep' | 'retry' | 'resume' | 'map' | 'selected' | 'estimate' | 'folders') => {
      const retry = kind === 'retry';
      const map = kind === 'map';
      const service = serviceRef.current as StorageScanService;
      const store = storeRef.current as ResultsStore;
      const previous = resultRef.current;
      const unfinished = partialRef.current;
      const chosen = selectedRef.current;
      setError(undefined);
      setNotice(undefined);
      setIsScanning(true);
      setProgress(INITIAL_PROGRESS);

      const options = {
        scope,
        includeHidden,
        excludeSystemLibraries,
        excludedLibraries,
        // A deep scan reads every file; nothing is measured as a whole.
        quickAfterMonths: undefined,
        // Reading files lists the biggest folders of large libraries; estimates list every folder.
        folderDetail: kind === 'estimate' ? ('all' as const) : ('biggest' as const),
        speed: scanSpeed,
        ...(tuning || {})
      };
      // Owners save progress as the scan goes, so throttling or a closed tab never costs the work done so far.
      const checkpoint = savesForEveryone ? (snapshot: IScanResult): Promise<void> => store.savePartial(snapshot) : undefined;
      const onProgress = (p: IScanProgress): void => {
        if (mounted.current) {
          setProgress(p);
        }
      };

      const run = async (): Promise<void> => {
        let scanned: IScanResult;
        try {
          scanned =
            kind === 'resume' && unfinished
              ? unfinished.scanKind === 'standard'
                ? await service.continueStandard(unfinished, options, onProgress, checkpoint)
                : await service.resume(unfinished, options, onProgress, checkpoint)
              : kind === 'standard'
              ? await service.standardScan(options, onProgress, checkpoint)
              : map
              ? await service.mapSite(options, previous, onProgress)
              : kind === 'selected' && previous
              ? await service.scanSelected(previous, toKeys(chosen), options, onProgress, checkpoint)
              : kind === 'estimate' && previous
              ? await service.estimateSelected(previous, toKeys(chosen), options, onProgress)
              : kind === 'folders' && previous
              ? await service.listAllFolders(previous, options, onProgress)
              : retry && previous
              ? await service.retryFailed(previous, options, onProgress)
              : await service.scan(options, onProgress, checkpoint);
        } catch (err) {
          if (mounted.current) {
            if (err instanceof ScanPausedError) {
              // Throttling is not a failure: the progress so far is kept and can be resumed.
              const snapshot = err.snapshot as IScanResult | undefined;
              if (snapshot && snapshot.partial) {
                setPartial(snapshot);
                setNotice({
                  type: MessageBarType.warning,
                  text: format(savesForEveryone ? strings.ScanPausedSaved : strings.ScanPausedNotSaved, {
                    done: snapshot.partial.librariesDone,
                    total: snapshot.partial.librariesTotal
                  })
                });
              } else {
                setError(err.message);
              }
            } else {
              setError(err instanceof ScanCancelledError ? strings.ScanCancelled : errorText(err) || strings.ScanFailed);
            }
            setIsScanning(false);
          }
          return;
        }
        if (!mounted.current) {
          return;
        }
        setResult(scanned);
        setSavedBy(undefined);
        // Retrying, refreshing the map and estimating leave an unfinished scan alone; every other run replaces it.
        const keepPartial = retry || map || kind === 'estimate' || kind === 'folders';
        if (!keepPartial) {
          setPartial(undefined);
        }
        if (map) {
          setShowMap(true);
        } else if (kind === 'selected' || kind === 'estimate') {
          setShowMap(false);
          setSelected(new Set());
        }
        const cover = coverage(scanned);
        const retryNotice = retry
          ? countFailures(scanned) === 0
            ? strings.RetryAllRead
            : format(strings.RetrySomeLeft, { count: countFailures(scanned) })
          : map
          ? strings.MapDone
          : kind === 'selected'
          ? format(strings.ScanSelectedSaved, { done: cover.scanned, total: cover.total })
          : kind === 'estimate'
          ? estimateNotice(scanned, chosen)
          : kind === 'folders'
          ? format(strings.FoldersListed, { count: scanned.libraries.reduce((n, l) => n + (l.folders ? l.folders.length : 0), 0).toLocaleString() })
          : undefined;

        if (!savesForEveryone) {
          setIsScanning(false);
          setNotice({ type: MessageBarType.info, text: retryNotice || strings.ScanNotSavedForOthers });
          return;
        }
        setIsSaving(true);
        try {
          await store.save(scanned);
          if (!keepPartial) {
            // The unfinished-scan file is obsolete now; failing to delete it is harmless (it is older than this scan).
            store.deletePartial(scope).catch(() => undefined);
          }
          if (mounted.current) {
            setNotice({ type: MessageBarType.success, text: retryNotice || strings.ScanSaved });
          }
          if (onSaved) {
            onSaved();
          }
        } catch (err) {
          if (mounted.current) {
            setNotice({ type: MessageBarType.warning, text: format(strings.SaveFailed, { error: errorText(err) }) });
          }
        } finally {
          if (mounted.current) {
            setIsSaving(false);
            setIsScanning(false);
          }
        }
      };
      run().catch(() => undefined);
    },
    [scope, includeHidden, excludeSystemLibraries, excludedLibraries, scanSpeed, tuning, savesForEveryone, onSaved]
  );
  const startScan = useCallback(() => runScan('standard'), [runScan]);
  const deepScan = useCallback(() => runScan('deep'), [runScan]);
  const retryFailed = useCallback(() => runScan('retry'), [runScan]);
  const resumeScan = useCallback(() => runScan('resume'), [runScan]);
  const refreshMap = useCallback(() => runScan('map'), [runScan]);
  const scanSelected = useCallback(() => runScan('selected'), [runScan]);
  const estimateSelected = useCallback(() => runScan('estimate'), [runScan]);
  const listAllFolders = useCallback(() => runScan('folders'), [runScan]);
  const openMap = useCallback(() => (resultRef.current ? setShowMap(true) : runScan('map')), [runScan]);
  const discardPartial = useCallback(() => {
    setPartial(undefined);
    if (savesForEveryone) {
      (storeRef.current as ResultsStore).deletePartial(scope).catch(() => undefined);
    }
  }, [savesForEveryone, scope]);

  const cancelScan = useCallback(() => {
    (serviceRef.current as StorageScanService).cancel();
  }, []);

  // After a quick scan, periods longer than the one it used are approximate for libraries measured as a whole.
  const approxAbove =
    result && result.quickAfterMonths !== undefined && result.libraries.some((l) => l.measuredAsWhole)
      ? result.quickAfterMonths
      : undefined;
  const thresholdOptions: IDropdownOption[] = useMemo(
    () =>
      THRESHOLD_OPTIONS.map((m) => ({
        key: m,
        text: thresholdLabel(m) + (approxAbove !== undefined && m > approxAbove ? strings.ApproxSuffix : '')
      })),
    [approxAbove]
  );
  const failures = result ? countFailures(result) : 0;
  const cover = result ? coverage(result) : undefined;
  const partialCover = !!result && isPartialCoverage(result);
  const estimated = result ? estimatedCount(result) : 0;
  // Libraries still on the map are left out of the dashboard unless SharePoint search gave an estimate for them.
  const view = useMemo(() => (result ? forDisplay(result) : undefined), [result]);

  const target = props.targetSite;
  const scopeShort = target
    ? strings.CentralEyebrow
    : props.scope === 'currentWeb'
    ? strings.ScopeCurrentWebShort
    : strings.ScopeSiteCollectionShort;
  const scopePhrase = props.scope === 'currentWeb' ? strings.ScopeCurrentWebPhrase : strings.ScopeSiteCollectionPhrase;

  let lastScanLine: string | undefined;
  let ageDays = 0;
  if (result) {
    const completed = new Date(result.scanCompletedAt);
    const who = savedBy || result.scannedBy;
    const values = {
      date: formatDate(completed),
      name: who,
      duration: formatDuration(completed.getTime() - new Date(result.scanStartedAt).getTime())
    };
    lastScanLine =
      format(who ? strings.LastScanned : strings.LastScannedNoName, values) +
      ` \u00b7 ${
        result.scanKind === 'standard'
          ? strings.StandardScanTag
          : result.scanKind === 'deep'
          ? strings.DeepScanTag
          : result.quickAfterMonths !== undefined
          ? strings.QuickScanTag
          : strings.DetailedScanTag
      }` +
      (partialCover && cover ? ` \u00b7 ${format(strings.MapCoverage, { done: cover.scanned, total: cover.total })}` : '');
    ageDays = Math.floor((Date.now() - completed.getTime()) / DAY_MS);
  }
  const isStale = !!result && !isScanning && props.staleAfterDays > 0 && ageDays >= props.staleAfterDays;

  const rootClass = `${styles.storagePulse} ${props.theme.isDark ? styles.dark : ''}`;
  const rootStyle = props.theme.accent ? ({ '--sp-accent': props.theme.accent } as React.CSSProperties) : undefined;

  if (showCentral) {
    return (
      <ErrorBoundary resetKey={props.context}>
        <CentralPulse {...props} mode="central" onExit={() => setShowCentral(false)} />
      </ErrorBoundary>
    );
  }
  // Offered on a single-site page to people who may scan; not inside the central overview itself.
  const offerCentral = canScan && !props.targetSite && props.mode !== 'central';

  return (
    <div className={rootClass} style={rootStyle}>
      <header className={styles.hero}>
        <span className={styles.aurora} aria-hidden="true" />
        <div className={styles.heroBrand}>
          <PulseMark size={52} busy={isScanning} />
          <div className={styles.heroText}>
            <div className={styles.heroEyebrow}>
              {strings.DefaultTitle} · {scopeShort}
            </div>
            <h2 className={styles.heroTitle}>{target ? target.title : props.title || strings.DefaultTitle}</h2>
            {target && <div className={styles.heroMeta}>{readableUrl(target.url)}</div>}
            <div className={styles.heroMeta}>
              {lastScanLine || (isLoadingSaved ? strings.LoadingLastScan : strings.NoScanYet)}
              {isSaving && ` · ${strings.Saving}`}
            </div>
          </div>
        </div>
        <Stack horizontal wrap verticalAlign="end" tokens={{ childrenGap: 8 }} className={styles.heroActions}>
          {props.onBack && !isScanning && (
            <DefaultButton text={strings.CentralBack} iconProps={{ iconName: 'Back' }} onClick={props.onBack} />
          )}
          <Dropdown
            label={strings.InactiveAfterLabel}
            ariaLabel={strings.InactiveAfterAria}
            options={thresholdOptions}
            selectedKey={threshold}
            onChange={(_, option) => option && setThreshold(Number(option.key))}
            className={styles.thresholdPicker}
          />
          {canScan && !isScanning && (
            <PrimaryButton
              text={result ? strings.RunNewScan : strings.StartScan}
              title={strings.StartScanHint}
              iconProps={{ iconName: result ? 'Refresh' : 'Search' }}
              onClick={startScan}
              disabled={isLoadingSaved}
              className={styles.scanButton}
            />
          )}
          {canScan && !isScanning && (
            <DefaultButton
              text={strings.DeepScan}
              title={strings.DeepScanHint}
              iconProps={{ iconName: 'SearchAndApps' }}
              onClick={deepScan}
              disabled={isLoadingSaved}
            />
          )}
          {canScan && !isScanning && (
            <DefaultButton
              text={strings.MapButton}
              iconProps={{ iconName: 'BulletedTreeList' }}
              onClick={openMap}
              disabled={isLoadingSaved}
            />
          )}
          {offerCentral && !isScanning && (
            <DefaultButton
              text={strings.OtherSites}
              title={strings.OtherSitesHint}
              iconProps={{ iconName: 'Globe' }}
              onClick={() => setShowCentral(true)}
              disabled={isLoadingSaved}
            />
          )}
          {canScan && !isScanning && failures > 0 && (
            <DefaultButton
              text={format(strings.RetryFailed, { count: failures })}
              iconProps={{ iconName: 'Sync' }}
              onClick={retryFailed}
              disabled={isLoadingSaved}
            />
          )}
          {isScanning && !isSaving && (
            <DefaultButton text={strings.Cancel} iconProps={{ iconName: 'Cancel' }} onClick={cancelScan} />
          )}
          <DefaultButton
            text={strings.ExportCsv}
            iconProps={{ iconName: 'ExcelDocument' }}
            disabled={!result || isScanning}
            onClick={() => result && exportLibrariesCsv(result, threshold)}
          />
        </Stack>
      </header>

      {error && (
        <MessageBar messageBarType={MessageBarType.error} onDismiss={() => setError(undefined)}>
          {error}
        </MessageBar>
      )}
      {notice && (
        <MessageBar messageBarType={notice.type} onDismiss={() => setNotice(undefined)}>
          {notice.text}
        </MessageBar>
      )}
      {partial && partial.partial && !isScanning && (
        <MessageBar
          messageBarType={MessageBarType.info}
          actions={
            <div>
              {canScan && <PrimaryButton text={strings.ResumeScan} iconProps={{ iconName: 'Play' }} onClick={resumeScan} />}{' '}
              <DefaultButton text={strings.DiscardScan} onClick={discardPartial} />
            </div>
          }
        >
          {format(strings.UnfinishedScan, {
            date: formatDate(new Date(partial.scanCompletedAt)),
            done: partial.partial.librariesDone,
            total: partial.partial.librariesTotal
          })}
        </MessageBar>
      )}
      {isStale && (
        <MessageBar messageBarType={MessageBarType.warning}>
          {format(canScan ? strings.StaleResultsCanScan : strings.StaleResults, { days: ageDays })}
        </MessageBar>
      )}

      {isScanning && <ScanPanel progress={progress} isSaving={isSaving} />}

      {isLoadingSaved && !isScanning && (
        <div className={styles.skeleton} aria-hidden="true">
          <span />
          <span />
          <span />
        </div>
      )}

      {!isScanning && result && showMap && (
        <ScanMap
          result={result}
          selected={selected}
          onChange={setSelected}
          onScan={scanSelected}
          onEstimate={estimateSelected}
          onRefresh={refreshMap}
          onClose={() => setShowMap(false)}
          canScan={canScan}
        />
      )}

      {!isScanning && result && view && partialCover && cover && (cover.scanned > 0 || estimated > 0) && (
        <MessageBar messageBarType={MessageBarType.info}>
          {format(strings.PartialCoverage, {
            done: cover.scanned,
            total: cover.total,
            share:
              cover.totalBytes > 0
                ? ` (${format(strings.MapCoverageShare, { percent: `${Math.round((cover.scannedBytes / cover.totalBytes) * 100)}%` })})`
                : ''
          })}
          {estimated > 0 && ` ${format(strings.PartialCoverageEstimated, { count: estimated })}`}
        </MessageBar>
      )}
      {!isScanning && result && cover && cover.scanned === 0 && estimated === 0 && !showMap && (
        <MessageBar messageBarType={MessageBarType.info}>{strings.NothingScannedYet}</MessageBar>
      )}

      {!isScanning && result && view && view.libraries.length > 0 && (
        <ErrorBoundary resetKey={view}>
          <Dashboard
            result={view}
            thresholdMonths={threshold}
            foldersFrom={result}
            onListAllFolders={canScan ? listAllFolders : undefined}
          />
        </ErrorBoundary>
      )}
      {!isScanning && result && view && view.libraries.length === 0 && result.libraries.some((l) => l.folders && l.folders.length) && (
        <ErrorBoundary resetKey={result}>
          <FolderBreakdown result={result} thresholdMonths={threshold} onListAll={canScan ? listAllFolders : undefined} />
        </ErrorBoundary>
      )}

      {!isLoadingSaved && !isScanning && !result && (
        <div className={styles.emptyState}>
          <PulseMark size={72} />
          <h3 className={styles.emptyTitle}>{strings.EmptyTitle}</h3>
          <p className={styles.emptyText}>
            {canScan
              ? format(strings.EmptyText, { scope: scopePhrase, period: thresholdLabel(threshold) })
              : strings.EmptyNoPermission}
          </p>
          {canScan && (
            <Stack horizontal wrap horizontalAlign="center" tokens={{ childrenGap: 8 }}>
              <PrimaryButton
                text={strings.StartScan}
                title={strings.StartScanHint}
                iconProps={{ iconName: 'Search' }}
                onClick={startScan}
                className={styles.scanButton}
              />
              <DefaultButton text={strings.DeepScan} title={strings.DeepScanHint} iconProps={{ iconName: 'SearchAndApps' }} onClick={deepScan} />
              <DefaultButton text={strings.MapButton} iconProps={{ iconName: 'BulletedTreeList' }} onClick={openMap} />
            </Stack>
          )}
        </div>
      )}

      {result && !isScanning && (
        <span className={styles.srOnly} aria-live="polite">
          {strings.LiveDone}
        </span>
      )}
    </div>
  );
};
