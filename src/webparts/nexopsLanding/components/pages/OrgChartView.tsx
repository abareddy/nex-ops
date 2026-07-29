import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import styles from '../NexopsLanding.module.scss';
import { getSiteUrl } from '../../services/spRest';

export interface IOrgChartViewProps {
  context: WebPartContext;
  onBack: () => void;
}

interface IProfileProperty { Key: string; Value: string; }

interface IPersonProperties {
  accountName        : string;
  displayName        : string;
  jobTitle           : string;
  department         : string;
  email              : string;
  pictureUrl         : string;
  managerAccountName : string;
}

interface ISearchResult {
  accountName: string;
  displayName: string;
  jobTitle   : string;
  email      : string;
  pictureUrl : string;
}

// Built-in SharePoint Search "People" result source — lets us search profiles via
// plain REST, no Microsoft Graph permission/consent required.
const PEOPLE_SOURCE_ID = 'b09a7990-05ea-4af9-81ef-edfab16c4e31';
// Safety cap on how far up the chain we'll climb, in case of a data-entry loop
// (A reports to B, B reports to A) — a real org is never this deep.
const MAX_CHAIN_LENGTH = 12;

const getProp = (props: IProfileProperty[], ...keys: string[]): string => {
  for (const key of keys) {
    const found = props.filter(p => p.Key === key)[0];
    if (found && found.Value) return found.Value;
  }
  return '';
};

const getInitials = (name: string): string => {
  if (!name) return '?';
  const parts = name.trim().split(' ').filter(Boolean);
  if (parts.length === 1) return parts[0][0].toUpperCase();
  return (parts[0][0] + parts[parts.length - 1][0]).toUpperCase();
};

const mapProfileResponse = (data: any, fallbackAccountName: string): IPersonProperties => {
  const props: IProfileProperty[] = data.UserProfileProperties || [];
  return {
    accountName        : data.AccountName || fallbackAccountName,
    displayName        : getProp(props, 'PreferredName') || fallbackAccountName,
    jobTitle           : getProp(props, 'SPS-JobTitle', 'Title'),
    department         : getProp(props, 'SPS-Department', 'Department'),
    email              : getProp(props, 'WorkEmail') || data.Email || '',
    pictureUrl         : getProp(props, 'PictureURL') || data.PictureUrl || '',
    managerAccountName : getProp(props, 'Manager'),
  };
};

const fetchJsonRest = async (context: WebPartContext, url: string): Promise<any | null> => {
  try {
    const res: SPHttpClientResponse = await context.spHttpClient.get(url, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
    if (!res.ok) return null;
    return await res.json();
  } catch {
    return null;
  }
};

const fetchMyProperties = async (context: WebPartContext): Promise<IPersonProperties | null> => {
  const url = getSiteUrl(context) + "/_api/SP.UserProfiles.PeopleManager/GetMyProperties";
  const data = await fetchJsonRest(context, url);
  if (!data) return null;
  return mapProfileResponse(data, context.pageContext.user.displayName || '');
};

const fetchPersonProperties = async (context: WebPartContext, accountName: string): Promise<IPersonProperties | null> => {
  const url = getSiteUrl(context) + "/_api/SP.UserProfiles.PeopleManager/GetPropertiesFor(accountName=@v)?@v='" + encodeURIComponent(accountName) + "'";
  const data = await fetchJsonRest(context, url);
  if (!data) return null;
  return mapProfileResponse(data, accountName);
};

/** Climbs Manager -> Manager's Manager -> ... to the top. chain[0] is the seed person. */
const fetchManagerChain = async (context: WebPartContext, seed: IPersonProperties): Promise<IPersonProperties[]> => {
  const chain: IPersonProperties[] = [seed];
  const seen = new Set([seed.accountName]);
  let current = seed;

  while (current.managerAccountName && chain.length < MAX_CHAIN_LENGTH) {
    if (seen.has(current.managerAccountName)) break;
    const manager = await fetchPersonProperties(context, current.managerAccountName);
    if (!manager) break;
    chain.push(manager);
    seen.add(manager.accountName);
    current = manager;
  }

  return chain;
};

const searchPeople = async (context: WebPartContext, term: string): Promise<ISearchResult[]> => {
  const trimmed = term.trim();
  if (trimmed.length < 2) return [];

  const url = getSiteUrl(context) +
    "/_api/search/query?querytext='" + encodeURIComponent(trimmed + '*') + "'" +
    "&sourceid='" + PEOPLE_SOURCE_ID + "'" +
    "&selectproperties='PreferredName,AccountName,WorkEmail,JobTitle,PictureURL'" +
    "&rowlimit=8";

  const data = await fetchJsonRest(context, url);
  const rows: any[] = data?.PrimaryQueryResult?.RelevantResults?.Table?.Rows || [];

  return rows
    .map((row: any) => {
      const cells: Record<string, string> = {};
      (row.Cells || []).forEach((c: any) => { cells[c.Key] = c.Value; });
      return {
        accountName: cells.AccountName || '',
        displayName: cells.PreferredName || cells.Title || '',
        jobTitle   : cells.JobTitle || '',
        email      : cells.WorkEmail || '',
        pictureUrl : cells.PictureURL || '',
      };
    })
    .filter((r: ISearchResult) => r.accountName && r.displayName);
};

const PersonAvatar = ({ pictureUrl, displayName, size = 40 }: { pictureUrl: string; displayName: string; size?: number }) => (
  pictureUrl
    ? <img src={pictureUrl} alt={displayName} className={styles.ocAvatarImg} style={{ width: size, height: size }} />
    : <div className={styles.ocAvatarInitials} style={{ width: size, height: size, fontSize: size * 0.36 }}>{getInitials(displayName)}</div>
);

const OrgChartView: React.FC<IOrgChartViewProps> = ({ context, onBack }) => {
  const [searchTerm, setSearchTerm]     = React.useState('');
  const [results, setResults]           = React.useState<ISearchResult[]>([]);
  const [searching, setSearching]       = React.useState(false);
  const [chain, setChain]               = React.useState<IPersonProperties[]>([]);
  const [loadingChain, setLoadingChain] = React.useState(true);
  const [error, setError]               = React.useState('');

  // Default view: the signed-in user's own chain.
  React.useEffect(() => {
    let cancelled = false;
    setLoadingChain(true);
    fetchMyProperties(context)
      .then(me => {
        if (cancelled) return;
        if (!me) { setError('Could not load your profile.'); setLoadingChain(false); return; }
        return fetchManagerChain(context, me).then(c => { if (!cancelled) { setChain(c); setLoadingChain(false); } });
      })
      .catch(() => { if (!cancelled) { setError('Could not load your profile.'); setLoadingChain(false); } });
    return () => { cancelled = true; };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  // Debounced people search as the user types.
  React.useEffect(() => {
    if (searchTerm.trim().length < 2) { setResults([]); return; }
    let cancelled = false;
    setSearching(true);
    const t = setTimeout(() => {
      searchPeople(context, searchTerm)
        .then(r => { if (!cancelled) { setResults(r); setSearching(false); } })
        .catch(() => { if (!cancelled) setSearching(false); });
    }, 300);
    return () => { cancelled = true; clearTimeout(t); };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [searchTerm]);

  const handleSelect = (person: ISearchResult): void => {
    setResults([]);
    setSearchTerm('');
    setError('');
    setLoadingChain(true);
    fetchPersonProperties(context, person.accountName)
      .then(props => {
        if (!props) { setError('Could not load that person\'s profile.'); setLoadingChain(false); return; }
        return fetchManagerChain(context, props).then(c => { setChain(c); setLoadingChain(false); });
      })
      .catch(() => { setError('Could not load that person\'s profile.'); setLoadingChain(false); });
  };

  // Render top of the org downward to the selected person (chain is stored bottom-up).
  const orderedChain = [...chain].reverse();
  const selectedAccountName = chain[0]?.accountName;

  return (
    <div className={styles.ocPage}>
      <div className={styles.ocHeader}>
        <button type="button" className={styles.underConstructionBack} onClick={onBack}>
          ← Back to Site Overview
        </button>
        <h2 className={styles.ocTitle}>Organization Chart</h2>
        <p className={styles.ocSubtitle}>Search for anyone to see their reporting line to the top.</p>
      </div>

      <div className={styles.ocSearchWrap}>
        <input
          className={styles.ocSearchInput}
          value={searchTerm}
          onChange={e => setSearchTerm(e.target.value)}
          placeholder="Search for a person by name..."
        />
        {searching && <span className={styles.ocSearchStatus}>Searching...</span>}
        {results.length > 0 && (
          <div className={styles.ocSearchResults}>
            {results.map(r => (
              <button key={r.accountName} type="button" className={styles.ocSearchResultRow} onClick={() => handleSelect(r)}>
                <PersonAvatar pictureUrl={r.pictureUrl} displayName={r.displayName} size={28} />
                <span className={styles.ocSearchResultBody}>
                  <span className={styles.ocSearchResultName}>{r.displayName}</span>
                  {r.jobTitle && <span className={styles.ocSearchResultJob}>{r.jobTitle}</span>}
                </span>
              </button>
            ))}
          </div>
        )}
      </div>

      {loadingChain ? (
        <p className={styles.loadingText}>Loading...</p>
      ) : error ? (
        <p className={styles.emptyText}>{error}</p>
      ) : orderedChain.length === 0 ? (
        <p className={styles.emptyText}>No profile information found.</p>
      ) : (
        <div className={styles.ocChain}>
          {orderedChain.map((person, i) => (
            <React.Fragment key={person.accountName}>
              {i > 0 && <div className={styles.ocChainConnector} aria-hidden="true" />}
              <div className={`${styles.ocPersonCard} ${person.accountName === selectedAccountName ? styles.ocPersonCardActive : ''}`}>
                <PersonAvatar pictureUrl={person.pictureUrl} displayName={person.displayName} />
                <div className={styles.ocPersonBody}>
                  <p className={styles.ocPersonName}>{person.displayName}</p>
                  {person.jobTitle && <p className={styles.ocPersonJob}>{person.jobTitle}</p>}
                  {person.department && <p className={styles.ocPersonDept}>{person.department}</p>}
                </div>
              </div>
            </React.Fragment>
          ))}
        </div>
      )}
    </div>
  );
};

export default OrgChartView;
