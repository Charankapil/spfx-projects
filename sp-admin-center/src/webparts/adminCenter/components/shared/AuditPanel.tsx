import * as React from 'react';
import { Checkbox, DefaultButton, DetailsList, DetailsListLayoutMode, Dropdown, IColumn, MessageBar, MessageBarType, PrimaryButton, ProgressIndicator, SearchBox, SelectionMode, TextField } from '@fluentui/react';
import { GraphAccessError } from '../../core/GraphClient';
import { later } from '../../core/timer';
import { downloadCsv } from '../../services/exportCsv';
import { formatDateTime } from '../../services/format';
import {
  AUDIT_HEADERS,
  AuditPreset,
  auditCsvRows,
  clearAuditJob,
  IAuditJob,
  IAuditParams,
  IAuditRow,
  loadAuditJob,
  MAX_DAYS_BACK,
  PRESETS,
  PurviewAudit,
  saveAuditJob,
  validateParams
} from '../../services/PurviewAudit';
import styles from '../AdminCenter.module.scss';
import { useAdmin } from './context';
import { graphErrorText } from './graph';
import { Card, Empty, Pill, StatTile } from './ui';

const CHECK_EVERY_MS = 30000;
const SHOW_ROWS = 2000;

const day = (d: Date): string => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;

function auditErrorText(e: unknown): string {
  if (e instanceof GraphAccessError && e.status === 403) {
    return 'Microsoft 365 refused the audit query. Either the AuditLogsQuery-SharePoint.Read.All permission is not approved yet (Settings > API access), or your account has no Purview audit role: ask for "View-Only Audit Logs" or "Audit Logs" in the Microsoft Purview portal > Roles and scopes (it can take an hour to apply).';
  }
  return graphErrorText(e);
}

export interface IAuditPanelProps {
  /** Where this panel's query is kept (one per panel). */
  panel: string;
  presets: AuditPreset[];
  defaultPreset: AuditPreset;
  /** Start with "only external" ticked. */
  externalOnly?: boolean;
}

/**
 * A Purview audit log search: choose dates and filters, Microsoft 365 collects the records
 * (minutes to an hour; the page can be closed meanwhile), then filter and export them.
 */
export const AuditPanel: React.FC<IAuditPanelProps> = ({ panel, presets, defaultPreset, externalOnly }) => {
  const ctx = useAdmin();
  const audit = React.useMemo(() => new PurviewAudit(ctx.graph.client), [ctx.graph]);
  const [preset, setPreset] = React.useState<AuditPreset>(defaultPreset);
  const [from, setFrom] = React.useState(day(new Date(Date.now() - 7 * 86400000)));
  const [to, setTo] = React.useState(day(new Date()));
  const [users, setUsers] = React.useState('');
  const [object, setObject] = React.useState('');
  const [job, setJob] = React.useState<IAuditJob | undefined>();
  const [loading, setLoading] = React.useState(true);
  const [busy, setBusy] = React.useState<string | undefined>();
  const [error, setError] = React.useState<string | undefined>();
  const [onlyExternal, setOnlyExternal] = React.useState(!!externalOnly);
  const [operation, setOperation] = React.useState('');
  const [query, setQuery] = React.useState('');
  const mounted = React.useRef(true);
  const jobRef = React.useRef<IAuditJob | undefined>();
  jobRef.current = job;

  React.useEffect(() => {
    loadAuditJob(panel)
      .then((j) => mounted.current && j && !jobRef.current && setJob(j))
      .catch(() => undefined)
      .then(() => mounted.current && setLoading(false));
    return () => {
      mounted.current = false;
    };
  }, [panel]);

  const persist = (j: IAuditJob): void => {
    void saveAuditJob(panel, j);
    if (mounted.current) {
      setJob({ ...j });
    }
  };

  /** Reads the records of a finished query. */
  const fetchRecords = async (j: IAuditJob): Promise<void> => {
    setBusy('Reading the records…');
    try {
      const r = await audit.records(j.queryId, (n) => mounted.current && setBusy(`Reading the records… ${n.toLocaleString()}`));
      persist({ ...j, status: 'succeeded', rows: r.rows, truncated: r.truncated, checked: Date.now() });
      ctx.log('Audit log', `${r.rows.length} records (${j.params.from} to ${j.params.to})`, true);
    } catch (e) {
      setError(auditErrorText(e));
    } finally {
      if (mounted.current) {
        setBusy(undefined);
      }
    }
  };

  const check = async (j: IAuditJob): Promise<void> => {
    try {
      const status = await audit.status(j.queryId);
      if (!mounted.current || !jobRef.current || jobRef.current.queryId !== j.queryId) {
        return;
      }
      if (status === 'succeeded') {
        await fetchRecords({ ...j, status });
      } else {
        persist({ ...j, status, checked: Date.now(), error: status === 'failed' || status === 'cancelled' ? `The query ${status} in Microsoft 365. Try a shorter date range or fewer filters.` : undefined });
      }
    } catch (e) {
      if (mounted.current) {
        setError(auditErrorText(e));
      }
    }
  };

  // While Microsoft 365 collects the records: check every 30 seconds (also after the page is opened again).
  const waiting = !!job && !job.rows && (job.status === 'notStarted' || job.status === 'running' || job.status === 'unknown');
  React.useEffect(() => {
    if (!waiting || !job) {
      return undefined;
    }
    let alive = true;
    let cancel: (() => void) | undefined;
    const tick = async (): Promise<void> => {
      if (!alive || !jobRef.current) {
        return;
      }
      await check(jobRef.current);
      if (alive) {
        cancel = later(() => void tick(), CHECK_EVERY_MS);
      }
    };
    cancel = later(() => void tick(), job.checked && Date.now() - job.checked < CHECK_EVERY_MS ? CHECK_EVERY_MS : 0);
    return () => {
      alive = false;
      if (cancel) {
        cancel();
      }
    };
  }, [waiting, job && job.queryId]);

  const start = async (): Promise<void> => {
    setError(undefined);
    const params: IAuditParams = {
      preset,
      from: new Date(from + 'T00:00:00').toISOString(),
      // The end date is included: up to the end of that day.
      to: new Date(new Date(to + 'T00:00:00').getTime() + 86400000).toISOString(),
      users: users.split(/[;,\s]+/).map((u) => u.trim()).filter((u) => !!u),
      object: object.trim() || undefined
    };
    const problem = validateParams(params);
    if (problem) {
      setError(problem);
      return;
    }
    if (job) {
      const ok = await ctx.confirm({ title: 'New audit search', message: 'Replace the current results with a new search? Export them first if you need them.', confirmText: 'New search' });
      if (!ok) {
        return;
      }
    }
    setBusy('Sending the search to Microsoft 365…');
    try {
      const j = await audit.start(params);
      persist(j);
      ctx.log('Audit log', `Search started: ${params.preset}, ${from} to ${to}`, true);
    } catch (e) {
      setError(auditErrorText(e));
    } finally {
      setBusy(undefined);
    }
  };

  const discard = async (): Promise<void> => {
    await clearAuditJob(panel);
    setJob(undefined);
    setError(undefined);
  };

  const rows = (job && job.rows) || [];
  const operations = React.useMemo(() => Array.from(new Set(rows.map((r) => r.operation))).sort(), [rows]);
  const q = query.trim().toLowerCase();
  const filtered = rows.filter(
    (r) => (!onlyExternal || r.external) && (!operation || r.operation === operation) && (!q || [r.user, r.item, r.site, r.target, r.details, r.clientIp].some((v) => v.toLowerCase().indexOf(q) >= 0))
  );

  const columns: IColumn[] = [
    { key: 't', name: 'Time', minWidth: 130, maxWidth: 150, onRender: (r: IAuditRow) => formatDateTime(new Date(r.time)) },
    { key: 'u', name: 'User', minWidth: 160, maxWidth: 240, isResizable: true, onRender: (r: IAuditRow) => r.user },
    { key: 'o', name: 'Activity', minWidth: 150, maxWidth: 200, isResizable: true, onRender: (r: IAuditRow) => (r.external ? <><Pill kind="warning">External</Pill> {r.operation}</> : r.operation) },
    { key: 'i', name: 'Item', minWidth: 240, isResizable: true, onRender: (r: IAuditRow) => <span title={r.item}>{r.item}</span> },
    { key: 'w', name: 'Shared with / target', minWidth: 180, maxWidth: 280, isResizable: true, onRender: (r: IAuditRow) => (r.target ? `${r.target}${r.targetType ? ` (${r.targetType})` : ''}` : '') },
    { key: 'd', name: 'Details', minWidth: 160, isResizable: true, onRender: (r: IAuditRow) => <span title={r.details}>{r.details}</span> }
  ];

  const presetOptions = PRESETS.filter((p) => presets.indexOf(p.key) >= 0).map((p) => ({ key: p.key, text: p.text }));
  const minDay = day(new Date(Date.now() - MAX_DAYS_BACK * 86400000));
  const canEdit = !busy && !loading;

  return (
    <>
      <Card title="Search the audit log">
        <div className={styles.filters}>
          {presetOptions.length > 1 && <Dropdown className={styles.field} label="Activities" selectedKey={preset} options={presetOptions} onChange={(_, o) => o && setPreset(o.key as AuditPreset)} disabled={!canEdit} styles={{ root: { minWidth: 280 } }} />}
          <TextField label="From" type="date" value={from} min={minDay} max={to} onChange={(_, v) => setFrom(v || '')} disabled={!canEdit} />
          <TextField label="To (included)" type="date" value={to} min={from} max={day(new Date())} onChange={(_, v) => setTo(v || '')} disabled={!canEdit} />
        </div>
        <div className={styles.filters}>
          <TextField label="Only these people (optional, e-mail addresses separated by ;)" value={users} onChange={(_, v) => setUsers(v || '')} disabled={!canEdit} styles={{ root: { width: 380 } }} />
          <TextField label="Only this site, folder or file (optional; end with * for everything below)" placeholder="https://contoso.sharepoint.com/sites/finance/*" value={object} onChange={(_, v) => setObject(v || '')} disabled={!canEdit} styles={{ root: { width: 460 } }} />
        </div>
        <div className={styles.actions} style={{ marginTop: 10 }}>
          <PrimaryButton iconProps={{ iconName: 'Search' }} onClick={start} disabled={!canEdit || waiting}>
            Search
          </PrimaryButton>
        </div>
        <p className={styles.muted} style={{ fontSize: 12 }}>
          Microsoft 365 collects the records itself; this usually takes from a few minutes to an hour (longer for wide date ranges). You can close this page meanwhile: the search keeps running and its results are read when you come back. The audit log keeps {MAX_DAYS_BACK} days. Events can take up to an hour or two to appear.
        </p>
      </Card>

      {error && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline onDismiss={() => setError(undefined)}>
          {error}
        </MessageBar>
      )}

      {busy && <ProgressIndicator label={busy} />}

      {job && (
        <Card
          title={`${PRESETS.filter((p) => p.key === job.params.preset).map((p) => p.text)[0] || job.params.preset}: ${job.params.from.substring(0, 10)} to ${new Date(Date.parse(job.params.to) - 86400000).toISOString().substring(0, 10)}`}
          right={
            <div className={styles.actions}>
              {waiting && (
                <DefaultButton iconProps={{ iconName: 'Refresh' }} onClick={() => job && void check(job)} disabled={!!busy}>
                  Check now
                </DefaultButton>
              )}
              {job.status === 'succeeded' && !job.rows && (
                <DefaultButton iconProps={{ iconName: 'Download' }} onClick={() => void fetchRecords(job)} disabled={!!busy}>
                  Read the records
                </DefaultButton>
              )}
              {job.rows && (
                <PrimaryButton iconProps={{ iconName: 'ExcelDocument' }} onClick={() => downloadCsv(`audit-${job.params.preset}-${job.params.from.substring(0, 10)}.csv`, AUDIT_HEADERS, auditCsvRows(filtered))} disabled={!filtered.length}>
                  Export CSV ({filtered.length.toLocaleString()})
                </PrimaryButton>
              )}
              <DefaultButton onClick={discard} disabled={!!busy}>
                Discard
              </DefaultButton>
            </div>
          }
        >
          {waiting && (
            <MessageBar messageBarType={MessageBarType.info} isMultiline>
              Microsoft 365 is collecting the records (status: {job.status}; started {formatDateTime(new Date(job.created))}, last checked {formatDateTime(new Date(job.checked))}). This page checks every 30 seconds; you can close it and come back later.
            </MessageBar>
          )}
          {job.error && <MessageBar messageBarType={MessageBarType.error}>{job.error}</MessageBar>}
          {job.rows && (
            <>
              {job.truncated && <MessageBar messageBarType={MessageBarType.warning}>Only the first {rows.length.toLocaleString()} records were read. Narrow the dates or filters for the rest.</MessageBar>}
              <div className={styles.statGrid} style={{ marginTop: 10 }}>
                <StatTile icon="History" label="Records" value={rows.length.toLocaleString()} tone="brand" onClick={() => setOnlyExternal(false)} />
                <StatTile icon="Globe" label="Reach outside the organisation" value={rows.filter((r) => r.external).length.toLocaleString()} tone={rows.some((r) => r.external) ? 'warning' : 'good'} onClick={() => setOnlyExternal(true)} />
                <StatTile icon="Contact" label="People" value={new Set(rows.map((r) => r.user.toLowerCase())).size.toLocaleString()} />
              </div>
              <div className={styles.filters} style={{ marginTop: 10 }}>
                <Checkbox label="Only external (guests, external addresses and Anyone links)" checked={onlyExternal} onChange={(_, v) => setOnlyExternal(!!v)} />
                <Dropdown className={styles.field} placeholder="Every activity" selectedKey={operation} options={[{ key: '', text: 'Every activity' }].concat(operations.map((o) => ({ key: o, text: o })))} onChange={(_, o) => o && setOperation(String(o.key))} styles={{ root: { minWidth: 220 } }} />
                <SearchBox placeholder="Find a person, file, site or IP" value={query} onChange={(_, v) => setQuery(v || '')} styles={{ root: { width: 300 } }} />
              </div>
              {filtered.length ? (
                <>
                  <DetailsList items={filtered.slice(0, SHOW_ROWS)} columns={columns} selectionMode={SelectionMode.none} layoutMode={DetailsListLayoutMode.justified} compact />
                  {filtered.length > SHOW_ROWS && <p className={styles.muted}>Showing the newest {SHOW_ROWS.toLocaleString()} of {filtered.length.toLocaleString()}; the export has all of them.</p>}
                </>
              ) : (
                <Empty text={rows.length ? 'Nothing matches these filters.' : 'No activity found for this search.'} />
              )}
            </>
          )}
        </Card>
      )}
    </>
  );
};
