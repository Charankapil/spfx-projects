import * as React from 'react';
import { useEffect, useRef, useState } from 'react';
import { Icon, MessageBar, MessageBarType, Panel, PanelType, SearchBox, Spinner, SpinnerSize } from '@fluentui/react';

import { ISiteSuggestion, ITargetSite } from '../models/ITargetSite';
import { SiteService } from '../services/SiteService';
import { SiteAvatar } from './SiteAvatar';
import styles from './ReInherit.module.scss';

interface ISitePickerPanelProps {
  isOpen: boolean;
  service: SiteService;
  current: ITargetSite | undefined;
  host: ISiteSuggestion;
  onPick: (site: ITargetSite) => void;
  onDismiss: () => void;
}

const SEARCH_DELAY_MS = 350;

function looksLikeUrl(text: string): boolean {
  return /^https?:\/\//i.test(text.trim()) || text.trim().indexOf('/sites/') === 0 || text.trim().indexOf('/teams/') === 0;
}

/**
 * Picks the site collection to work on: search by name, paste any link from
 * the site, or reopen a recent one. Opening a site checks the user's
 * permissions there before anything else happens.
 */
export const SitePickerPanel: React.FC<ISitePickerPanelProps> = ({ isOpen, service, current, host, onPick, onDismiss }) => {
  const [term, setTerm] = useState('');
  const [results, setResults] = useState<ISiteSuggestion[] | undefined>(undefined);
  const [searching, setSearching] = useState(false);
  const [opening, setOpening] = useState<string | undefined>(undefined);
  const [error, setError] = useState<string | undefined>(undefined);
  const latest = useRef(0);

  useEffect(() => {
    if (!isOpen) {
      return undefined;
    }
    const query = term.trim();
    setError(undefined);
    if (!query || looksLikeUrl(query)) {
      setResults(undefined);
      setSearching(false);
      return undefined;
    }
    const ticket = ++latest.current;
    setSearching(true);
    const timer = window.setTimeout(() => {
      service
        .search(query)
        .then((found) => ticket === latest.current && setResults(found))
        .catch((err) => ticket === latest.current && setError(err instanceof Error ? err.message : 'Search failed.'))
        .then(() => ticket === latest.current && setSearching(false))
        .catch(() => undefined);
    }, SEARCH_DELAY_MS);
    return () => window.clearTimeout(timer);
  }, [term, isOpen, service]);

  const open = (url: string): void => {
    setOpening(url);
    setError(undefined);
    service
      .resolve(url)
      .then((site) => {
        setOpening(undefined);
        setTerm('');
        onPick(site);
      })
      .catch((err) => {
        setOpening(undefined);
        setError(err instanceof Error ? err.message : 'That site could not be opened.');
      });
  };

  const renderSite = (site: ISiteSuggestion, badge?: string): React.ReactNode => {
    const isCurrent = !!current && current.url.toLowerCase() === site.url.toLowerCase();
    return (
      <button
        key={site.url}
        type="button"
        className={`${styles.siteOption} ${isCurrent ? styles.siteOptionCurrent : ''}`}
        onClick={() => open(site.url)}
        disabled={!!opening}
      >
        <SiteAvatar url={site.url} title={site.title} className={styles.siteAvatar} />
        <span className={styles.siteOptionText}>
          <span className={styles.siteOptionTitle}>
            {site.title}
            {badge && <span className={styles.pillNeutral}>{badge}</span>}
            {isCurrent && <span className={styles.pillCurrent}>Open now</span>}
          </span>
          <span className={styles.siteOptionUrl}>{site.url.replace(/^https?:\/\//, '')}</span>
        </span>
        {opening === site.url ? <Spinner size={SpinnerSize.small} /> : <Icon iconName="ChevronRight" className={styles.siteOptionChevron} />}
      </button>
    );
  };

  const query = term.trim();
  const recent = service.recent().filter((s) => s.url.toLowerCase() !== host.url.toLowerCase());

  return (
    <Panel
      isOpen={isOpen}
      onDismiss={onDismiss}
      type={PanelType.custom}
      customWidth="480px"
      headerText="Choose a site collection"
      closeButtonAriaLabel="Close"
      isLightDismiss
    >
      <div className={styles.panelIntro}>
        Search by name, or paste any link from the site: the site itself, a library, a folder or a document.
      </div>
      <SearchBox
        placeholder="Search sites or paste a link"
        value={term}
        onChange={(_, v) => setTerm(v || '')}
        onSearch={() => looksLikeUrl(query) && open(query)}
        autoFocus
      />
      {error && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline className={styles.panelMessage}>
          {error}
        </MessageBar>
      )}

      <div className={styles.siteList}>
        {looksLikeUrl(query) && (
          <>
            <div className={styles.siteListHeading}>Open this address</div>
            {renderSite({ url: query.replace(/\/+$/, ''), title: 'Site at this address' })}
          </>
        )}

        {!looksLikeUrl(query) && query && (
          <>
            <div className={styles.siteListHeading}>{searching ? 'Searching…' : 'Sites'}</div>
            {searching && !results && <Spinner size={SpinnerSize.small} className={styles.panelSpinner} />}
            {results && results.length === 0 && !searching && (
              <div className={styles.siteListEmpty}>
                No sites match. Search only finds sites you can open that the search index already knows about. Paste the
                site&apos;s address instead.
              </div>
            )}
            {results && results.map((s) => renderSite(s))}
          </>
        )}

        {!query && (
          <>
            <div className={styles.siteListHeading}>This page&apos;s site</div>
            {renderSite(host, 'Home')}
            {recent.length > 0 && (
              <>
                <div className={styles.siteListHeading}>Recent</div>
                {recent.map((s) => renderSite(s))}
              </>
            )}
          </>
        )}
      </div>

      <div className={styles.panelFootnote}>
        <Icon iconName="Info" /> You can only clean up sites where you have Manage Permissions or are a site collection
        administrator. Reports for every site are saved here, on this page&apos;s site.
      </div>
    </Panel>
  );
};
