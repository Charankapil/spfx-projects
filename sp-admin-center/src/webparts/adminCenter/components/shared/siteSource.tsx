import * as React from 'react';
import { Checkbox, ChoiceGroup } from '@fluentui/react';
import { formatDateTime } from '../../services/format';
import { csvSites, ICsvSites, ISourceSite } from '../../services/siteSource';
import styles from '../AdminCenter.module.scss';
import { useAdmin } from './context';
import { getInventory, setInventory } from './inventory';

export type SourceKind = 'csv' | 'search';

export interface ISiteSourceResult {
  sites: ISourceSite[];
  /** For the confirmation text, e.g. "from the CSV of 3 Dec (12 archived left out)". */
  from: string;
}

export interface ISiteSource {
  /** Radio "site list from", "exclude archived" and (when `skipLabel` is not empty) "skip sites with subsites". */
  render: (disabled: boolean, skipLabel: string) => React.ReactElement;
  skipSubsites: boolean;
  /** The site collections to work on, filtered by `filter` (title or address contains, lower-case). */
  load: (filter: string, setBusy: (t: string | undefined) => void) => Promise<ISiteSourceResult>;
}

/**
 * Where the bulk tools get the tenant's site collections: the CSV last imported in the Tenant
 * dashboard (default: one file read, no search queries) or a live walk of the search index.
 */
export function useSiteSource(): ISiteSource {
  const ctx = useAdmin();
  const [csv, setCsv] = React.useState<ICsvSites | undefined | null>(null);
  const [csvError, setCsvError] = React.useState<string | undefined>();
  const [kind, setKind] = React.useState<SourceKind>('csv');
  const [excludeArchived, setExcludeArchived] = React.useState(true);
  const [skipSubsites, setSkipSubsites] = React.useState(false);
  /** The CSV load in flight, so a scan started before it finished waits for it instead of searching. */
  const csvPromise = React.useRef<Promise<ICsvSites | undefined> | undefined>();

  React.useEffect(() => {
    let live = true;
    const p = csvSites(ctx.tenant, ctx.homeWebUrl);
    csvPromise.current = p.catch(() => undefined);
    p
      .then((r) => {
        if (live) {
          setCsv(r);
          if (!r) {
            setKind('search');
          }
        }
      })
      .catch((e: Error) => {
        if (live) {
          setCsv(undefined);
          setCsvError(e.message || String(e));
          setKind('search');
        }
      });
    return () => {
      live = false;
    };
  }, [ctx.tenant, ctx.homeWebUrl]);

  const load = async (filter: string, setBusy: (t: string | undefined) => void): Promise<ISiteSourceResult> => {
    const f = filter.trim().toLowerCase();
    const match = (s: ISourceSite): boolean => !f || (s.title + ' ' + s.url).toLowerCase().indexOf(f) >= 0;
    let list = csv;
    if (kind === 'csv' && list === null && csvPromise.current) {
      setBusy('Reading the imported site list…');
      list = await csvPromise.current;
    }
    if (kind === 'csv' && list) {
      const csv = list;
      const archived = csv.archived.filter(match);
      const sites = csv.sites.filter(match).concat(excludeArchived ? [] : archived);
      return {
        sites,
        from:
          `from the site list imported in the Tenant dashboard (data as of ${formatDateTime(csv.at)})` +
          (excludeArchived && archived.length ? `; ${archived.length.toLocaleString()} archived site${archived.length === 1 ? '' : 's'} left out` : '')
      };
    }
    let inv = getInventory();
    if (!inv) {
      setBusy('Loading site collections…');
      const r = await ctx.search.listSites(ctx.homeWebUrl, 100000, (n) => setBusy(`Loading site collections… ${n.toLocaleString()}`));
      inv = { sites: r.sites, truncated: r.truncated, oneDriveHidden: r.oneDriveHidden, at: new Date() };
      setInventory(inv);
    }
    return { sites: inv.sites.filter((s) => s.manageable).map((s) => ({ url: s.url, title: s.title })).filter(match), from: 'from a live search of the tenant' };
  };

  const render = (disabled: boolean, skipLabel: string): React.ReactElement => (
    <div style={{ marginTop: 8 }}>
      <ChoiceGroup
        label="Site list from"
        selectedKey={kind}
        onChange={(_, o) => o && setKind(o.key as SourceKind)}
        options={[
          {
            key: 'csv',
            text:
              csv === null
                ? 'The site list imported in the Tenant dashboard (checking…)'
                : csv
                ? `The site list imported in the Tenant dashboard: ${csv.sites.length.toLocaleString()} site collections${csv.archived.length ? ` + ${csv.archived.length.toLocaleString()} archived` : ''}, data as of ${formatDateTime(csv.at)} (recommended: no search queries)`
                : `The site list imported in the Tenant dashboard (${csvError ? 'could not be read' : 'none imported yet'})`,
            disabled: !csv
          },
          { key: 'search', text: 'A live search of the tenant' }
        ]}
        disabled={disabled}
      />
      <div className={styles.actions} style={{ marginTop: 8, flexWrap: 'wrap', gap: 16 }}>
        <Checkbox
          label={kind === 'csv' && csv && !csv.archiveKnown ? 'Exclude archived sites (the imported CSV has no archive column)' : 'Exclude archived sites'}
          checked={excludeArchived && kind === 'csv' && !!csv && csv.archiveKnown}
          onChange={(_, v) => setExcludeArchived(!!v)}
          disabled={disabled || kind !== 'csv' || !csv || !csv.archiveKnown}
        />
        {skipLabel && <Checkbox label={skipLabel} checked={skipSubsites} onChange={(_, v) => setSkipSubsites(!!v)} disabled={disabled} />}
      </div>
      {kind === 'search' && (
        <p className={styles.muted} style={{ fontSize: 12, marginBottom: 0 }}>
          Search does not say which sites are archived; archived sites cannot be opened and are listed as failed.
        </p>
      )}
    </div>
  );

  return { render, skipSubsites, load };
}
