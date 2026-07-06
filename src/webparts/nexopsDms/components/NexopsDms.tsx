import * as React from 'react';
import styles from './NexopsDms.module.scss';

// ── SVG icon paths ────────────────────────────────────────────────────────────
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
  hse        : 'M12 1L3 5v6c0 5.55 3.84 10.74 9 12 5.16-1.26 9-6.45 9-12V5l-9-4z',
  improve    : 'M19 3H5c-1.1 0-2 .9-2 2v14c0 1.1.9 2 2 2h14c1.1 0 2-.9 2-2V5c0-1.1-.9-2-2-2zm-7 3c1.93 0 3.5 1.57 3.5 3.5S13.93 13 12 13s-3.5-1.57-3.5-3.5S10.07 6 12 6zm7 13H5v-.23c0-.62.28-1.2.76-1.58C7.47 15.82 9.64 15 12 15s4.53.82 6.24 2.19c.48.38.76.97.76 1.58V19z',
  contacts   : 'M16 11c1.66 0 2.99-1.34 2.99-3S17.66 5 16 5c-1.66 0-3 1.34-3 3s1.34 3 3 3zm-8 0c1.66 0 2.99-1.34 2.99-3S9.66 5 8 5C6.34 5 5 6.34 5 8s1.34 3 3 3zm0 2c-2.33 0-7 1.17-7 3.5V19h14v-2.5c0-2.33-4.67-3.5-7-3.5zm8 0c-.29 0-.62.02-.97.05 1.16.84 1.97 1.97 1.97 3.45V19h6v-2.5c0-2.33-4.67-3.5-7-3.5z',
  planning   : 'M19 3h-1V1h-2v2H8V1H6v2H5c-1.11 0-1.99.9-1.99 2L3 19c0 1.1.89 2 2 2h14c1.1 0 2-.9 2-2V5c0-1.1-.9-2-2-2zm0 16H5V8h14v11zM7 10h5v5H7z',
  analytics  : 'M16 6l2.29 2.29-4.88 4.88-4-4L2 16.59 3.41 18l6-6 4 4 6.3-6.29L22 12V6z',
  work       : 'M20 6h-2.18c.07-.44.18-.88.18-1.35C18 2.53 15.48 0 12 0S6 2.53 6 4.65c0 .47.11.91.18 1.35H4c-1.1 0-2 .9-2 2v14c0 1.1.9 2 2 2h16c1.1 0 2-.9 2-2V8c0-1.1-.9-2-2-2zm-8-4c1.7 0 2 1.27 2 1.65 0 .38-.3 1.35-2 1.35S10 4.03 10 3.65C10 3.27 10.3 2 12 2zm0 10c-1.1 0-2-.9-2-2s.9-2 2-2 2 .9 2 2-.9 2-2 2zm6 8H6v-1c0-2 4-3 6-3s6 1 6 3v1z',
};

const Ico = ({ d, size = 16, className = '' }: { d: string; size?: number; className?: string }) => (
  <svg width={size} height={size} viewBox="0 0 24 24" fill="currentColor" aria-hidden="true" className={className}>
    <path d={d}/>
  </svg>
);

// ── Static data ────────────────────────────────────────────────────────────────

const STATS = [
  { value: '12,458', label: 'Total Documents',  sub: '+8% vs last month', iconPath: IC.folder, iconBg: '#CAE9EC', icoColor: '#003EAB', numColor: '#22294F' },
  { value: '842',    label: 'Folders',          sub: '+5% vs last month', iconPath: IC.folder, iconBg: '#CAE9EC', icoColor: '#0050E2', numColor: '#0050E2' },
  { value: '156',    label: 'Recently Added',   sub: 'This week',         iconPath: IC.clock,  iconBg: '#F1F1F1', icoColor: '#646982', numColor: '#22294F' },
  { value: '73',     label: 'My Favorites',     sub: 'Documents',         iconPath: IC.star,   iconBg: '#CEEFBD', icoColor: '#70DB4D', numColor: '#22294F' },
  { value: '29',     label: 'Awaiting Review',  sub: 'Documents',         iconPath: IC.clock,  iconBg: '#CAE9EC', icoColor: '#6186DC', numColor: '#22294F' },
  { value: '17',     label: 'Expiring Soon',    sub: 'Within 30 days',    iconPath: IC.alert,  iconBg: '#F1F1F1', icoColor: '#4E5470', numColor: '#22294F' },
];

const REPOSITORIES = [
  { name: '01_Management Systems',    description: 'Policies, procedures and management system documents', documents: '324',   modified: 'Mar 15, 2025', modifiedBy: 'John Smith',        active: false },
  { name: '02_Operations',            description: 'Operations manuals and standard operating procedures', documents: '1,856', modified: 'Mar 14, 2025', modifiedBy: 'Sarah Ahmed',        active: true  },
  { name: '03_Maintenance',           description: 'Maintenance procedures and technical documents',        documents: '2,143', modified: 'Mar 13, 2025', modifiedBy: 'Ali Hassan',          active: false },
  { name: '04_Safety & Compliance',   description: 'HSE, risk assessments and compliance records',         documents: '1,672', modified: 'Mar 12, 2025', modifiedBy: 'Mohammed Ibrahim',    active: false },
  { name: '05_Projects',              description: 'Project documentation and reports',                     documents: '1,204', modified: 'Mar 11, 2025', modifiedBy: 'Fatima Al Zaabi',    active: false },
  { name: '06_Training & Competency', description: 'Training materials and competency records',             documents: '987',   modified: 'Mar 10, 2025', modifiedBy: 'Omar Khalid',         active: false },
  { name: '07_Finance & Procurement', description: 'Financial, procurement and vendor documents',           documents: '645',   modified: 'Mar 09, 2025', modifiedBy: 'Layla Hassan',        active: false },
  { name: '08_Reports & Analytics',   description: 'Reports, dashboards and analytics',                     documents: '1,627', modified: 'Mar 08, 2025', modifiedBy: 'Khalid Al Rashidi',  active: false },
];

const RECENT_DOCS = [
  { code: 'SOP-OPS-017', name: 'Incident Escalation Procedure',      dept: 'Management Systems',    date: 'May 20, 2025', version: 'v2.1', type: 'pdf'  },
  { code: 'OPS-MAN-002', name: 'Operations Manual - DXB-1',          dept: 'Operations',            date: 'May 19, 2025', version: 'v5.0', type: 'docx' },
  { code: 'PM-PLN-045',  name: 'Preventive Maintenance Plan',         dept: 'Maintenance',           date: 'May 18, 2025', version: 'v3.2', type: 'xlsx' },
  { code: 'RA-2025-015', name: 'Risk Assessment - Electrical Room 1', dept: 'Safety & Compliance',   date: 'May 18, 2025', version: 'v1.0', type: 'pdf'  },
  { code: 'TRN-PLC-101', name: 'PLC Troubleshooting Guide',           dept: 'Training & Competency', date: 'May 17, 2025', version: 'v1.4', type: 'docx' },
];

const FILTER_SELECTS = [
  { id: 'docType',   label: 'Document Type',  value: 'All Types',         hasIcon: false },
  { id: 'dept',      label: 'Department',     value: 'Operations',        hasIcon: false },
  { id: 'owner',     label: 'Document Owner', value: 'All Owners',        hasIcon: false },
  { id: 'status',    label: 'Status',         value: 'All Statuses',      hasIcon: false },
  { id: 'dateRange', label: 'Date Modified',  value: 'Select Date Range', hasIcon: true  },
];

const RECENT_FILES = [
  { ext: 'PDF',  name: 'Emergency Response Plan - DXB-1',        timeAgo: '2 hours ago', color: '#003EAB', bg: '#CAE9EC' },
  { ext: 'DOCX', name: 'Chiller Plant Start-up Procedure',       timeAgo: 'Today',       color: '#0050E2', bg: '#CAE9EC' },
  { ext: 'XLSX', name: 'Monthly Operations Dashboard - May 2025',timeAgo: 'Yesterday',   color: '#70DB4D', bg: '#CEEFBD' },
  { ext: 'PDF',  name: 'HSE Inspection Checklist',               timeAgo: '2 days ago',  color: '#003EAB', bg: '#CAE9EC' },
  { ext: 'DOCX', name: 'BMS Alarm Troubleshooting Guide',        timeAgo: '3 days ago',  color: '#0050E2', bg: '#CAE9EC' },
];

const APPROVALS = [
  { name: 'SOP-OPS-021 Work Permit Procedure',        requestedBy: 'Ali Hassan',       date: 'May 20, 2025', status: 'Pending', statusColor: '#646982' },
  { name: 'MAINT-003 Cooling Tower Maintenance SOP',  requestedBy: 'Mohammed Ibrahim', date: 'May 19, 2025', status: 'Pending', statusColor: '#646982' },
];

// ── Hero Banner ────────────────────────────────────────────────────────────────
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

// ── Stats Row ──────────────────────────────────────────────────────────────────
const StatsRow: React.FC = () => (
  <div className={styles.statsRow}>
    {STATS.map((s, i) => (
      <div key={i} className={styles.statCard}>
        <div className={styles.statIconWrap} style={{ background: s.iconBg, color: s.icoColor }}>
          <Ico d={s.iconPath} size={18} className={styles.statIcoEl}/>
        </div>
        <div className={styles.statBody}>
          <span className={styles.statValue} style={{ color: s.numColor }}>{s.value}</span>
          <span className={styles.statLabel}>{s.label}</span>
          {s.sub && <span className={styles.statSub}>{s.sub}</span>}
        </div>
      </div>
    ))}
  </div>
);

// ── Document Repository ────────────────────────────────────────────────────────
const DocumentRepositories: React.FC = () => {
  const [activeTab, setActiveTab] = React.useState<'folders' | 'categories'>('folders');

  return (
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
        <button
          className={`${styles.repoTab} ${activeTab === 'folders' ? styles.repoTabActive : ''}`}
          onClick={() => setActiveTab('folders')}
        >Folders</button>
        <button
          className={`${styles.repoTab} ${activeTab === 'categories' ? styles.repoTabActive : ''}`}
          onClick={() => setActiveTab('categories')}
        >Categories</button>
      </div>

      <table className={styles.repoTable}>
        <thead>
          <tr>
            <th className={styles.repoTh}>
              <span className={styles.repoThInner}>Name <Ico d={IC.chevDown} size={10} className={styles.repoSortIco}/></span>
            </th>
            <th className={styles.repoTh}>Description</th>
            <th className={styles.repoTh} style={{ textAlign: 'right' }}>Documents</th>
            <th className={styles.repoTh}>Last Updated</th>
            <th className={styles.repoTh}/>
          </tr>
        </thead>
        <tbody>
          {REPOSITORIES.map((r, i) => (
            <tr key={i} className={`${styles.repoRow} ${r.active ? styles.repoRowActive : ''}`}>
              <td className={styles.repoTd}>
                <div className={styles.repoNameCell}>
                  <span className={styles.repoFolderIcon}><Ico d={IC.folder} size={16}/></span>
                  <span className={styles.repoName}>{r.name}</span>
                </div>
              </td>
              <td className={`${styles.repoTd} ${styles.repoDesc}`}>{r.description}</td>
              <td className={`${styles.repoTd} ${styles.repoCount}`}>{r.documents}</td>
              <td className={styles.repoTd}>
                <div className={styles.repoModified}>
                  <span className={styles.repoDate}>{r.modified}</span>
                  <span className={styles.repoBy}>by {r.modifiedBy}</span>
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
        Showing 1 to 8 of 8 folders
      </div>
    </div>
  );
};

// ── Recent Documents ───────────────────────────────────────────────────────────
const RecentDocuments: React.FC = () => (
  <div className={styles.card}>
    <div className={styles.cardHeader}>
      <h2 className={styles.cardTitle}>Recent Documents</h2>
      <button className={styles.viewAllBtn}>View All <Ico d={IC.chevRight} size={11}/></button>
    </div>
    <div className={styles.recentDocsList}>
      {RECENT_DOCS.map((doc, i) => (
        <div key={i} className={styles.recentDocItem}>
         <div className={`${styles.recentDocThumb} ${s[`docType_${doc.type}`]}`}>
            <span className={styles.recentDocExt}>{doc.type.toUpperCase()}</span>
          </div>
          <div className={styles.recentDocBody}>
            <p className={styles.recentDocCode}>{doc.code}</p>
            <p className={styles.recentDocName}>{doc.name}</p>
            <div className={styles.recentDocMeta}>
              <span className={styles.recentDocDept}>{doc.dept}</span>
              <span className={styles.recentDocDateVer}>{doc.date} • {doc.version}</span>
            </div>
          </div>
          <button className={styles.recentDocMenu} aria-label="More options">
            <Ico d={IC.moreV} size={16}/>
          </button>
        </div>
      ))}
    </div>
    <div className={styles.recentDocsFooter}>
      <button className={styles.viewAllDocsBtn}>
        View All Documents <Ico d={IC.chevRight} size={13}/>
      </button>
    </div>
  </div>
);

// ── Quick Actions ──────────────────────────────────────────────────────────────
const QUICK_ACTIONS_LIST = [
  { label: 'Upload Document',    icon: IC.upload   },
  { label: 'Create Folder',      icon: IC.folder   },
  { label: 'Request Document',   icon: IC.doc      },
  { label: 'Document Approval',  icon: IC.shield   },
  { label: 'Manage Permissions', icon: IC.settings },
  { label: 'Bulk Upload',        icon: IC.upload   },
];

const QuickActions: React.FC = () => (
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
const s = styles as Record<string, string>;

// ── Filters Panel ──────────────────────────────────────────────────────────────
const FiltersPanel: React.FC = () => (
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

// ── Recently Accessed By You ───────────────────────────────────────────────────
const RecentlyAccessed: React.FC = () => (
  <div className={styles.card}>
    <div className={styles.cardHeader}>
      <h2 className={styles.cardTitle}>Recently Accessed by You</h2>
      <button className={styles.viewAllBtn}>View All <Ico d={IC.chevRight} size={11}/></button>
    </div>
    <div className={styles.recentFilesRow}>
      {RECENT_FILES.map((f, i) => (
        <div key={i} className={styles.fileCard}>
          <div className={styles.fileThumb} style={{ background: f.bg, color: f.color }}>
            <span className={styles.fileExt}>{f.ext}</span>
          </div>
          <span className={styles.fileLabel}>{f.name}</span>
          <span className={styles.fileTimeAgo}>{f.timeAgo}</span>
        </div>
      ))}
    </div>
  </div>
);

// ── Document Approvals ─────────────────────────────────────────────────────────
const DocumentApprovals: React.FC = () => (
  <div className={styles.card}>
    <div className={styles.cardHeader}>
      <h2 className={styles.cardTitle}>Document Approvals</h2>
      <button className={styles.viewAllBtn}>View All <Ico d={IC.chevRight} size={11}/></button>
    </div>
    <div className={styles.approvalsList}>
      {APPROVALS.map((a, i) => (
        <div key={i} className={styles.approvalItem}>
          <div className={styles.approvalIcon}>
            <Ico d={IC.doc} size={16}/>
          </div>
          <div className={styles.approvalBody}>
            <p className={styles.approvalName}>{a.name}</p>
            <p className={styles.approvalRequester}>Requested by {a.requestedBy} • {a.date}</p>
          </div>
          <span className={styles.approvalStatus} style={{ color: a.statusColor, borderColor: a.statusColor }}>
            {a.status}
          </span>
        </div>
      ))}
    </div>
  </div>
);

// ── Storage Overview ───────────────────────────────────────────────────────────
const StorageOverview: React.FC = () => (
  <div className={styles.card}>
    <div className={styles.cardHeader}>
      <h2 className={styles.cardTitle}>Storage Overview</h2>
      <button className={styles.viewAllBtn}>View Details <Ico d={IC.chevRight} size={11}/></button>
    </div>
    <div className={styles.storageBody}>
      <div className={styles.storageUsedRow}>
        <span className={styles.storageUsedLabel}>Used Storage</span>
        <span className={styles.storageUsedValue}>245.6 GB <span className={styles.storageTotal}>/ 1 TB</span></span>
      </div>
      <div className={styles.storageBar}>
        <div className={styles.storageBarFill} style={{ width: '24%' }}/>
      </div>
      <p className={styles.storagePct}>24% used</p>
      <div className={styles.storageDocCount}>
        <span className={styles.storageDocNum}>12,458</span>
        <span className={styles.storageDocLabel}>Total Documents</span>
      </div>
    </div>
  </div>
);

// ── Root ───────────────────────────────────────────────────────────────────────
const NexopsDms: React.FC = () => (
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

export default NexopsDms;
