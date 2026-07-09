import * as React from 'react';
import styles from './NexopsDms.module.scss';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import {
  getLibraryStats,
  getRecentDocuments,
  getLibraryHierarchy,
  getMyFavoritesCount,
  getRecentlyAccessed,
  fetchUserApproverContext,
  fetchMyPendingApprovals,
  getDisplayName,
  ILibraryConfig,
} from '../services/DmsSharedService';

export interface INexopsDmsProps {
  context: WebPartContext;
  siteUrl: string;
  activeLibraryUrl: string;
  redlineLibraryUrl: string;
  archiveLibraryUrl: string;
  storageQuotaGB: number;
}

// ── SVG icon paths (unchanged) ─────────────────────────────────────────────────
const IC = {
  grid       : 'M3 13h8V3H3v10zm0 8h8v-6H3v6zm10 0h8V11h-8v10zm0-18v6h8V3h-8z',
  building   : 'M12 7V3H2v18h20V7H12zM6 19H4v-2h2v2zm0-4H4v-2h2v2zm0-4H4V9h2v2zm0-4H4V5h2v2zm4 12H8v-2h2v2zm0-4H8v-2h2v2zm0-4H8V9h2v2zm0-4H8V5h2v2zm10 12h-8v-2h2v-2h-2v-2h2v-2h-2V9h8v10zm-2-8h-2v2h2v-2zm0 4h-2v2h2v-2z',
  barchart   : 'M19 3H5c-1.1 0-2 .9-2 2v14c0 1.1.9 2 2 2h14c1.1 0 2-.9 2-2V5c0-1.1-.9-2-2-2zM9 17H7v-7h2v7zm4 0h-2V7h2v10zm4 0h-2v-4h2v4z',
  bell       : 'M12 22c1.1 0 2-.9 2-2h-4c0 1.1.9 2 2 2zm6-6v-5c0-3.07-1.64-5.64-4.5-6.32V4c0-.83-.67-1.5-1.5-1.5s-1.5.67-1.5 1.5v.68C7.63 5.36 6 7.92 6 11v5l-2 2v1h16v-1l-2-2z',
  settings   : 'M19.14 12.94c.04-.3.06-.61.06-.94 0-.32-.02-.64-.07-.94l2.03-1.58c.18-.14.23-.41.12-.61l-1.92-3.32c-.12-.22-.37-.29-.59-.22l-2.39.96c-.5-.38-1.03-.7-1.62-.94L14.4 2.81c-.04-.24-.24-.41-.48-.41h-3.84c-.24 0-.43.17-.47.41L9.25 5.35C8.66 5.59 8.12 5.92 7.63 6.29L5.24 5.33c-.22-.08-.47 0-.59.22L2.74 8.87c-.12.21-.08.47.12.61l2.03 1.58c-.05.3-.07.63-.07.94s.02.64.07.94l-2.03 1.58c-.18.14-.23.41-.12.61l1.92 3.32c.12.22.37.29.59.22l2.39-.96c.5.38 1.03.7 1.62.94l.36 2.54c.05.24.24.41.48.41h3.84c.24 0 .44-.17.47-.41l.36-2.54c.59-.24 1.13-.56 1.62-.94l2.39.96c.22.08.47 0 .59-.22l1.92-3.32c.12-.22.07-.47-.12-.61l-2.01-1.58zM12 15.6c-1.98 0-3.6-1.62-3.6-3.6s1.62-3.6 3.6-3.6 3.6 1.62 3.6 3.6-1.62 3.6-3.6 3.6z',
  folder     : 'M10 4H4c-1.1 0-1.99.9-1.99 2L2 18c0 1.1.9 2 2 2h16c1.1 0 2-.9 2-2V8c0-1.1-.9-2-2-2h-8l-2-2z',
  clipboard  : 'M19 3h-4.18C14.4 1.84 13.3 1 12 1c-1.3 0-2.4.84-2.82 2H5c-1.1 0-2 .9-2 2v14c0 1.1.9 2 2 2h14c1.1 0 2-.9 2-2V5c0-1.1-.9-2-2-2zm-7 0c.55 0 1 .45 1 1s-.45 1-1 1-1-.45-1-1 .45-1 1-1zm2 14H7v-2h7v2zm3-4H7v-2h10v2zm0-4H7V7h10v2z',
  book       : 'M18 2H6c-1.1 0-2 .9-2 2v16c0 1.1.9 2 2 2h12c1.1 0 2-.9 2-2V4c0-1.1-.9-2-2-2zM6 4h5v8l-2.5-1.5L6 12V4z',
  graduation : 'M5 13.18v4L12 21l7-3.82v-4L12 17l-7-3.82zM12 3L1 9l11 6 9-4.91V17h2V9L12 3z',
  chevDown   : 'M7.41 8.59L12 13.17l4.59-4.58L18 10l-6 6-6-6 1.41-1.41z',
  chevRight  : 'M10 6L8.59 7.41 13.17 12l-4.58 4.59L10 18l6-6z',
  search     : 'M15.5 14h-.79l-.28-.27C15.41 12.59 16 11.11 16 9.5 16 5.91 13.09 3 9.5 3S3 5.91 3 9.5 5.91 16 9.5 16c1.61 0 3.09-.59 4.23-1.57l.27.28v.79l5 4.99L20.49 19l-4.99-5zm-6 0C7.01 14 5 11.99 5 9.5S7.01 5 9.5 5 14 7.01 14 9.5 11.99 14 9.5 14z',
  upload     : 'M9 16h6v-6h4l-7-7-7 7h4zm-4 2h14v2H5z',
  clock      : 'M11.99 2C6.47 2 2 6.48 2 12s4.47 10 9.99 10C17.52 22 22 17.52 22 12S17.52 2 11.99 2zM12 20c-4.42 0-8-3.58-8-8s3.58-8 8-8 8 3.58 8 8-3.58 8-8 8zm.5-13H11v6l5.25 3.15.75-1.23-4.5-2.67V7z',
  shield     : 'M12 1L3 5v6c0 5.55 3.84 10.74 9 12 5.16-1.26 9-6.45 9-12V5l-9-4zm-2 16l-4-4 1.41-1.41L10 14.17l6.59-6.59L18 9l-8 8z',
  calendar   : 'M17 12h-5v5h5v-5zM16 1v2H8V1H6v2H5c-1.11 0-1.99.9-1.99 2L3 19c0 1.1.89 2 2 2h14c1.1 0 2-.9 2-2V5c0-1.1-.9-2-2-2h-1V1h-2zm3 18H5V8h14v11z',
  alert      : 'M1 21h22L12 2 1 21zm12-3h-2v-2h2v2zm0-4h-2v-4h2v4z',
  doc        : 'M14 2H6c-1.1 0-2 .9-2 2v16c0 1.1.9 2 2 2h12c1.1 0 2-.9 2-2V8l-6-6zm2 16H8v-2h8v2zm0-4H8v-2h8v2zm-3-5V3.5L18.5 9H13z',
  support    : 'M12 2C6.48 2 2 6.48 2 12s4.48 10 10 10 10-4.48 10-10S17.52 2 12 2zm1 17h-2v-2h2v2zm2.07-7.75l-.9.92C13.45 12.9 13 13.5 13 15h-2v-.5c0-1.1.45-2.1 1.17-2.83l1.24-1.26c.37-.36.59-.86.59-1.41 0-1.1-.9-2-2-2s-2 .9-2 2H8c0-2.21 1.79-4 4-4s4 1.79 4 4c0 .88-.36 1.68-.93 2.25z',
  moreV      : 'M12 8c1.1 0 2-.9 2-2s-.9-2-2-2-2 .9-2 2 .9 2 2 2zm0 2c-1.1 0-2 .9-2 2s.9 2 2 2 2-.9 2-2-.9-2-2-2zm0 6c-1.1 0-2 .9-2 2s.9 2 2 2 2-.9 2-2-.9-2-2-2z',
  star       : 'M12 17.27L18.18 21l-1.64-7.03L22 9.24l-7.19-.61L12 2 9.19 8.63 2 9.24l5.46 4.73L5.82 21z',
  mail       : 'M20 4H4c-1.1 0-1.99.9-1.99 2L2 18c0 1.1.9 2 2 2h16c1.1 0 2-.9 2-2V6c0-1.1-.9-2-2-2zm0 4l-8 5-8-5V6l8 5 8-5v2z',
  help       : 'M12 2C6.48 2 2 6.48 2 12s4.48 10 10 10 10-4.48 10-10S17.52 2 12 2zm1 17h-2v-2h2v2zm2.07-7.75l-.9.92C13.45 12.9 13 13.5 13 15h-2v-.5c0-1.1.45-2.1 1.17-2.83l1.24-1.26c.37-.36.59-.86.59-1.41 0-1.1-.9-2-2-2s-2 .9-2 2H8c0-2.21 1.79-4 4-4s4 1.79 4 4c0 .88-.36 1.68-.93 2.25z',
  filter     : 'M10 18h4v-2h-4v2zM3 6v2h18V6H3zm3 7h12v-2H6v2z',
};

const Ico = ({ d, size = 16, className = '' }: { d: string; size?: number; className?: string }) => (
  <svg width={size} height={size} viewBox="0 0 24 24" fill="currentColor" aria-hidden="true" className={className}>
    <path d={d}/>
  </svg>
);

const s = styles as Record<string, string>;

const FILTER_SELECTS = [
  { id: 'docType',   label: 'Document Type',  value: 'All Types',         hasIcon: false },
  { id: 'dept',      label: 'Department',     value: 'Operations',        hasIcon: false },
  { id: 'owner',     label: 'Document Owner', value: 'All Owners',        hasIcon: false },
  { id: 'status',    label: 'Status',         value: 'All Statuses',      hasIcon: false },
  { id: 'dateRange', label: 'Date Modified',  value: 'Select Date Range', hasIcon: true  },
];

const QUICK_ACTIONS_LIST = [
  { label: 'Upload Document',    icon: IC.upload   },
  { label: 'Create Folder',      icon: IC.folder   },
  { label: 'Request Document',   icon: IC.doc      },
  { label: 'Document Approval',  icon: IC.shield   },
  { label: 'Manage Permissions', icon: IC.settings },
  { label: 'Bulk Upload',        icon: IC.upload   },
];

const fileExt = (name: string) => (name.split('.').pop() || '').toUpperCase();

const formatDate = (d: string | Date) => {
  const date = d instanceof Date ? d : new Date(d);
  return date.toLocaleDateString('en-GB', { day: 'numeric', month: 'short', year: 'numeric' });
};

const formatBytes = (bytes: number) => {
  if (bytes === 0) return '0 GB';
  const gb = bytes / (1024 * 1024 * 1024);
  return `${gb.toFixed(1)} GB`;
};

// ServerRelativeUrl is host-relative (e.g. "/sites/Corp/Shared Documents/file.docx") —
// prefix it with the target site's origin to get an openable absolute URL.
const toAbsoluteDocUrl = (siteUrl: string, serverRelativeUrl?: string): string => {
  if (!serverRelativeUrl) return '';
  if (/^https?:\/\//i.test(serverRelativeUrl)) return serverRelativeUrl;
  try {
    return new URL(siteUrl).origin + serverRelativeUrl;
  } catch {
    return serverRelativeUrl;
  }
};

// ── Hero Banner (unchanged) ────────────────────────────────────────────────────
const HeroBanner: React.FC = () => (
  <div className={styles.hero}>
    <div className={styles.heroLeft}>
      <h1 className={styles.heroTitle}>Document Management System</h1>
      <p className={styles.heroSubtitle}>
        Find, manage and share critical operational documents securely
      </p>
      <div className={styles.heroSearch}>
        <Ico d={IC.search} size={15} className={styles.heroSearchIco}/>
        <input
          type="search"
          placeholder="Search documents, folders, keywords..."
          className={styles.heroSearchInput}
          aria-label="Search documents"
          readOnly
        />
        <button className={styles.heroSearchFilter} aria-label="Filter">
          <Ico d={IC.filter} size={15}/>
        </button>
        <button className={styles.heroSearchAdv}>Advanced Search</button>
      </div>
    </div>
    <div className={styles.heroArt} aria-hidden="true">
      <svg viewBox="0 0 160 120" className={styles.heroSvg} xmlns="http://www.w3.org/2000/svg">
        <rect x="50" y="60" width="72" height="52" rx="4" fill="rgba(255,255,255,0.08)" stroke="rgba(255,255,255,0.2)" strokeWidth="1"/>
        <rect x="44" y="54" width="72" height="52" rx="4" fill="rgba(255,255,255,0.1)" stroke="rgba(255,255,255,0.25)" strokeWidth="1"/>
        <rect x="38" y="48" width="72" height="52" rx="4" fill="rgba(255,255,255,0.14)" stroke="rgba(255,255,255,0.3)" strokeWidth="1"/>
        <line x1="48" y1="60" x2="98" y2="60" stroke="rgba(255,255,255,0.4)" strokeWidth="1.5"/>
        <line x1="48" y1="67" x2="90" y2="67" stroke="rgba(255,255,255,0.3)" strokeWidth="1"/>
        <line x1="48" y1="74" x2="94" y2="74" stroke="rgba(255,255,255,0.3)" strokeWidth="1"/>
        <rect x="78" y="24" width="44" height="32" rx="4" fill="#70DB4D" opacity="0.9"/>
        <rect x="78" y="20" width="20" height="8" rx="2" fill="#70DB4D"/>
        <circle cx="100" cy="80" r="14" fill="#22294F" opacity="0.85"/>
        <rect x="94" y="82" width="12" height="9" rx="2" fill="#70DB4D"/>
        <path d="M96 82 v-3 a4 4 0 0 1 8 0 v3" stroke="#70DB4D" strokeWidth="1.5" fill="none"/>
        <circle cx="30" cy="35" r="3" fill="#70DB4D" opacity="0.6"/>
        <circle cx="140" cy="45" r="2" fill="#70DB4D" opacity="0.5"/>
        <circle cx="148" cy="30" r="4" fill="rgba(255,255,255,0.2)"/>
        <circle cx="22" cy="75" r="2.5" fill="rgba(255,255,255,0.25)"/>
      </svg>
    </div>
  </div>
);

// ── Root ───────────────────────────────────────────────────────────────────────
const NexopsDms: React.FC<INexopsDmsProps> = ({
  context, siteUrl, activeLibraryUrl, redlineLibraryUrl, archiveLibraryUrl, storageQuotaGB,
}) => {
  const libraries: ILibraryConfig[] = React.useMemo(() => [
    { name: 'Active',  url: activeLibraryUrl },
    { name: 'Redline', url: redlineLibraryUrl },
    { name: 'Archive', url: archiveLibraryUrl },
  ], [activeLibraryUrl, redlineLibraryUrl, archiveLibraryUrl]);

  const [loading, setLoading] = React.useState(true);
  const [libStats, setLibStats] = React.useState({ totalDocs: 0, totalFolders: 0, totalBytes: 0, totalLibraries: 3 });
  const [recentDocs, setRecentDocs] = React.useState<any[]>([]);
  const [favoritesCount, setFavoritesCount] = React.useState(0);
  const [pendingApprovals, setPendingApprovals] = React.useState<any[]>([]);
  const [recentlyAccessed, setRecentlyAccessed] = React.useState<any[]>([]);
  const [activeLibTab, setActiveLibTab] = React.useState<'Active' | 'Redline' | 'Archive'>('Active');
  const [libHierarchy, setLibHierarchy] = React.useState<{ folders: any[]; files: any[] }>({ folders: [], files: [] });

  React.useEffect(() => {
    const load = async () => {
      setLoading(true);
      try {
        const currentUserLogin = context.pageContext.user.loginName;

        const [stats, recent, favCount, accessed, approverCtx] = await Promise.all([
          getLibraryStats(context, siteUrl, libraries),
          getRecentDocuments(context, siteUrl, libraries, 5),
          getMyFavoritesCount(context, siteUrl, currentUserLogin),
          getRecentlyAccessed(context, 5),
          fetchUserApproverContext(context, siteUrl, currentUserLogin),
        ]);

        setLibStats(stats);
        setRecentDocs(recent);
        setFavoritesCount(favCount);
        setRecentlyAccessed(accessed);

        // "Awaiting Review" + "Document Approvals" both = pending on current user.
        // Swap to an org-wide "Status eq Pending" count instead if that's what you want the KPI to show.
        const myPending = await fetchMyPendingApprovals(context, siteUrl, approverCtx, 'Functional Manager');
        setPendingApprovals(myPending);
      } catch (err) {
        console.error('❌ Error loading DMS landing data:', err);
      } finally {
        setLoading(false);
      }
    };
    load();
  }, [context, siteUrl, libraries]);

  React.useEffect(() => {
    const loadHierarchy = async () => {
      let lib: ILibraryConfig | undefined;
      for (let i = 0; i < libraries.length; i++) {
        if (libraries[i].name === activeLibTab) {
          lib = libraries[i];
          break;
        }
      }
      if (!lib || !lib.url) return;
      try {
        const data = await getLibraryHierarchy(context, siteUrl, lib.url);
        setLibHierarchy(data);
      } catch (err) {
        console.error(`❌ Error loading hierarchy for ${activeLibTab}:`, err);
      }
    };
    loadHierarchy();
  }, [activeLibTab, libraries, context, siteUrl]);

  const STATS = [
    { value: loading ? '…' : libStats.totalDocs.toLocaleString(), label: 'Total Documents', sub: 'Across all libraries', iconPath: IC.folder, iconBg: '#CAE9EC', icoColor: '#003EAB', numColor: '#22294F' },
    { value: loading ? '…' : libStats.totalFolders.toLocaleString(), label: 'Folders', sub: 'Across all libraries', iconPath: IC.folder, iconBg: '#CAE9EC', icoColor: '#0050E2', numColor: '#0050E2' },
    { value: loading ? '…' : recentDocs.length.toString(), label: 'Recently Added', sub: 'Top 5 shown below', iconPath: IC.clock, iconBg: '#F1F1F1', icoColor: '#646982', numColor: '#22294F' },
    { value: loading ? '…' : favoritesCount.toString(), label: 'My Favorites', sub: 'Documents', iconPath: IC.star, iconBg: '#CEEFBD', icoColor: '#70DB4D', numColor: '#22294F' },
    { value: loading ? '…' : pendingApprovals.length.toString(), label: 'Awaiting Review', sub: 'Pending on you', iconPath: IC.clock, iconBg: '#CAE9EC', icoColor: '#6186DC', numColor: '#22294F' },
    { value: 'N/A', label: 'Expiring Soon', sub: 'Logic pending', iconPath: IC.alert, iconBg: '#F1F1F1', icoColor: '#4E5470', numColor: '#22294F' },
  ];

  const StatsRow = () => (
    <div className={styles.statsRow}>
      {STATS.map((st, i) => (
        <div key={i} className={styles.statCard}>
          <div className={styles.statIconWrap} style={{ background: st.iconBg, color: st.icoColor }}>
            <Ico d={st.iconPath} size={18} className={styles.statIcoEl}/>
          </div>
          <div className={styles.statBody}>
            <span className={styles.statValue} style={{ color: st.numColor }}>{st.value}</span>
            <span className={styles.statLabel}>{st.label}</span>
            {st.sub && <span className={styles.statSub}>{st.sub}</span>}
          </div>
        </div>
      ))}
    </div>
  );

  const DocumentRepositories = () => (
    <div className={styles.card}>
      <div className={styles.cardHeader}>
        <h2 className={styles.cardTitle}>Document Repository</h2>
        <div className={styles.repoHeaderActions}>
          <button className={styles.repoActionBtn}>
            <Ico d={IC.upload} size={13}/>
            Upload Document
          </button>
          <button className={styles.repoActionBtnOutline}>
            <Ico d={IC.folder} size={13}/>
            + New Folder
          </button>
        </div>
      </div>

      <div className={styles.repoTabs}>
        {(['Active', 'Redline', 'Archive'] as const).map((tab) => (
          <button
            key={tab}
            className={`${styles.repoTab} ${activeLibTab === tab ? styles.repoTabActive : ''}`}
            onClick={() => setActiveLibTab(tab)}
          >{tab}</button>
        ))}
      </div>

      <table className={styles.repoTable}>
        <thead>
          <tr>
            <th className={styles.repoTh}>
              <span className={styles.repoThInner}>Name <Ico d={IC.chevDown} size={10} className={styles.repoSortIco}/></span>
            </th>
            <th className={styles.repoTh}>Type</th>
            <th className={styles.repoTh} style={{ textAlign: 'right' }}>Size</th>
            <th className={styles.repoTh}>Last Updated</th>
            <th className={styles.repoTh}/>
          </tr>
        </thead>
        <tbody>
          {libHierarchy.folders.map((f, i) => (
            <tr key={`f-${i}`} className={styles.repoRow}>
              <td className={styles.repoTd}>
                <div className={styles.repoNameCell}>
                  <span className={styles.repoFolderIcon}><Ico d={IC.folder} size={16}/></span>
                  <span className={styles.repoName}>{f.Name}</span>
                </div>
              </td>
              <td className={`${styles.repoTd} ${styles.repoDesc}`}>Folder</td>
              <td className={`${styles.repoTd} ${styles.repoCount}`}>{f.ItemCount ?? '-'} items</td>
              <td className={styles.repoTd}>-</td>
              <td className={styles.repoTd}>
                <button className={styles.repoMenuBtn} aria-label="More options">
                  <Ico d={IC.moreV} size={16}/>
                </button>
              </td>
            </tr>
          ))}
          {libHierarchy.files.map((doc, i) => (
            <tr key={`doc-${i}`} className={styles.repoRow}>
              <td className={styles.repoTd}>
                <div className={styles.repoNameCell}>
                  <span className={styles.repoFolderIcon}><Ico d={IC.doc} size={16}/></span>
                  <a
                    className={styles.repoName}
                    href={toAbsoluteDocUrl(siteUrl, doc.ServerRelativeUrl)}
                    target="_blank"
                    rel="noopener noreferrer"
                  >{doc.Name}</a>
                </div>
              </td>
              <td className={`${styles.repoTd} ${styles.repoDesc}`}>{fileExt(doc.Name)}</td>
              <td className={`${styles.repoTd} ${styles.repoCount}`}>{formatBytes(doc.Length || 0)}</td>
              <td className={styles.repoTd}>
                <div className={styles.repoModified}>
                  <span className={styles.repoDate}>{doc.TimeLastModified ? formatDate(doc.TimeLastModified) : '-'}</span>
                </div>
              </td>
              <td className={styles.repoTd}>
                <button className={styles.repoMenuBtn} aria-label="More options">
                  <Ico d={IC.moreV} size={16}/>
                </button>
              </td>
            </tr>
          ))}
        </tbody>
      </table>

      <div className={styles.repoFooter}>
        Showing {libHierarchy.folders.length + libHierarchy.files.length} items in {activeLibTab}
      </div>
    </div>
  );

  const RecentDocuments = () => (
    <div className={styles.card}>
      <div className={styles.cardHeader}>
        <h2 className={styles.cardTitle}>Recent Documents</h2>
        <button className={styles.viewAllBtn}>View All <Ico d={IC.chevRight} size={11}/></button>
      </div>
      <div className={styles.recentDocsList}>
        {recentDocs.map((doc, i) => {
          const item = doc.ListItemAllFields || {};
          const ext = fileExt(doc.Name).toLowerCase();
          const docUrl = toAbsoluteDocUrl(siteUrl, doc.ServerRelativeUrl);
          return (
            <div
              key={i}
              className={styles.recentDocItem}
              style={{ cursor: docUrl ? 'pointer' : 'default' }}
              onClick={() => docUrl && window.open(docUrl, '_blank', 'noopener,noreferrer')}
            >
              <div className={`${styles.recentDocThumb} ${s[`docType_${ext}`] || ''}`}>
                <span className={styles.recentDocExt}>{ext.toUpperCase()}</span>
              </div>
              <div className={styles.recentDocBody}>
                <p className={styles.recentDocCode}>{item.GUID0 || '-'}</p>
                <p className={styles.recentDocName}>{doc.Name}</p>
                <div className={styles.recentDocMeta}>
                  <span className={styles.recentDocDept}>{getDisplayName(item.FU || doc.libraryName || '-')}</span>
                  <span className={styles.recentDocDateVer}>{formatDate(doc.TimeCreated)}</span>
                </div>
              </div>
              <button
                className={styles.recentDocMenu}
                aria-label="More options"
                onClick={(e) => e.stopPropagation()}
              >
                <Ico d={IC.moreV} size={16}/>
              </button>
            </div>
          );
        })}
        {!loading && recentDocs.length === 0 && (
          <p style={{ padding: '16px', color: '#605E5C', fontSize: '13px' }}>No documents found yet.</p>
        )}
      </div>
      <div className={styles.recentDocsFooter}>
        <button className={styles.viewAllDocsBtn}>
          View All Documents <Ico d={IC.chevRight} size={13}/>
        </button>
      </div>
    </div>
  );

  const QuickActions = () => (
    <div className={styles.card}>
      <div className={styles.cardHeader}>
        <h2 className={styles.cardTitle}>Quick Actions</h2>
      </div>
      <div className={styles.quickActionsList}>
        {QUICK_ACTIONS_LIST.map((qa, i) => (
          <button key={i} className={styles.quickActionItem}>
            <span className={styles.qaIcon}><Ico d={qa.icon} size={15}/></span>
            <span className={styles.qaLabel}>{qa.label}</span>
          </button>
        ))}
      </div>
    </div>
  );

  const FiltersPanel = () => (
    <div className={styles.card}>
      <div className={styles.cardHeader}>
        <h2 className={styles.cardTitle}>Filters</h2>
        <button className={styles.clearAllBtn}>Clear All</button>
      </div>
      <div className={styles.filterSelects}>
        {FILTER_SELECTS.map(f => (
          <div key={f.id} className={styles.filterSelectGroup}>
            <label className={styles.filterSelectLabel}>{f.label}</label>
            <button className={styles.filterSelectBtn}>
              {f.hasIcon && <Ico d={IC.calendar} size={13} className={styles.filterSelectIco}/>}
              <span className={styles.filterSelectVal}>{f.value}</span>
              <Ico d={IC.chevDown} size={13} className={styles.filterSelectArrow}/>
            </button>
          </div>
        ))}
      </div>
      <button className={styles.applyFiltersBtn}>Apply Filters</button>
    </div>
  );

  const RecentlyAccessed = () => (
    <div className={styles.card}>
      <div className={styles.cardHeader}>
        <h2 className={styles.cardTitle}>Recently Accessed by You</h2>
        <button className={styles.viewAllBtn}>View All <Ico d={IC.chevRight} size={11}/></button>
      </div>
      <div className={styles.recentFilesRow}>
        {recentlyAccessed.map((f: any, i: number) => {
          const webUrl = f.resourceReference && f.resourceReference.webUrl ? f.resourceReference.webUrl : '';
          const name = webUrl ? webUrl.split('/').pop() : 'Untitled';
          const ext = fileExt(name);
          const lastAccessed = f.lastUsed && f.lastUsed.lastAccessedDateTime ? f.lastUsed.lastAccessedDateTime : '';
          return (
            <div
              key={i}
              className={styles.fileCard}
              style={{ cursor: webUrl ? 'pointer' : 'default' }}
              onClick={() => webUrl && window.open(webUrl, '_blank', 'noopener,noreferrer')}
            >
              <div className={styles.fileThumb} style={{ background: '#CAE9EC', color: '#003EAB' }}>
                <span className={styles.fileExt}>{ext}</span>
              </div>
              <span className={styles.fileLabel}>{name}</span>
              <span className={styles.fileTimeAgo}>{lastAccessed ? formatDate(lastAccessed) : '-'}</span>
            </div>
          );
        })}
        {!loading && recentlyAccessed.length === 0 && (
          <p style={{ padding: '16px', color: '#605E5C', fontSize: '13px' }}>
            No recent activity found (or Graph insights permission not yet approved).
          </p>
        )}
      </div>
    </div>
  );

  const DocumentApprovals = () => (
    <div className={styles.card}>
      <div className={styles.cardHeader}>
        <h2 className={styles.cardTitle}>Document Approvals</h2>
        <button className={styles.viewAllBtn}>View All <Ico d={IC.chevRight} size={11}/></button>
      </div>
      <div className={styles.approvalsList}>
        {pendingApprovals.slice(0, 5).map((a, i) => (
          <div key={i} className={styles.approvalItem}>
            <div className={styles.approvalIcon}>
              <Ico d={IC.doc} size={16}/>
            </div>
            <div className={styles.approvalBody}>
              <p className={styles.approvalName}>{a.Title}</p>
              <p className={styles.approvalRequester}>Requested by {a.Requestor} • {formatDate(a.Created)}</p>
            </div>
            <span className={styles.approvalStatus} style={{ color: '#646982', borderColor: '#646982' }}>
              {a.pendingWithLabel}
            </span>
          </div>
        ))}
        {!loading && pendingApprovals.length === 0 && (
          <p style={{ padding: '16px', color: '#605E5C', fontSize: '13px' }}>Nothing pending your approval right now.</p>
        )}
      </div>
    </div>
  );

  const StorageOverview = () => {
    const usedGB = libStats.totalBytes / (1024 * 1024 * 1024);
    const pct = storageQuotaGB > 0 ? Math.min(100, (usedGB / storageQuotaGB) * 100) : 0;
    return (
      <div className={styles.card}>
        <div className={styles.cardHeader}>
          <h2 className={styles.cardTitle}>Storage Overview</h2>
          <button className={styles.viewAllBtn}>View Details <Ico d={IC.chevRight} size={11}/></button>
        </div>
        <div className={styles.storageBody}>
          <div className={styles.storageUsedRow}>
            <span className={styles.storageUsedLabel}>Used Storage</span>
            <span className={styles.storageUsedValue}>
              {usedGB.toFixed(2)} GB <span className={styles.storageTotal}>/ {storageQuotaGB} GB (target)</span>
            </span>
          </div>
          <div className={styles.storageBar}>
            <div className={styles.storageBarFill} style={{ width: `${pct}%` }}/>
          </div>
          <p className={styles.storagePct}>{pct.toFixed(0)}% of target</p>
          <div className={styles.storageDocCount}>
            <span className={styles.storageDocNum}>{libStats.totalDocs.toLocaleString()}</span>
            <span className={styles.storageDocLabel}>Total Documents</span>
          </div>
        </div>
      </div>
    );
  };

  return (
    <div className={styles.root}>
      <div className={styles.bodyRow}>
        <div className={styles.mainContent}>
          <HeroBanner/>
          <StatsRow/>
          <div className={styles.contentGrid}>
            <div className={styles.leftCol}><DocumentRepositories/></div>
            <div className={styles.midCol}><RecentDocuments/></div>
            <div className={styles.rightCol}>
              <QuickActions/>
              <FiltersPanel/>
            </div>
          </div>
          <div className={styles.bottomGrid}>
            <div className={styles.bottomLeft}><RecentlyAccessed/></div>
            <div className={styles.bottomMid}><DocumentApprovals/></div>
            <div className={styles.bottomRight}><StorageOverview/></div>
          </div>
        </div>
      </div>
    </div>
  );
};

export default NexopsDms;