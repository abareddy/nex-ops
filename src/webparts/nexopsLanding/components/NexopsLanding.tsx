import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import styles from './NexopsLanding.module.scss';
import ContentRouter, { ViewMode } from './shell/ContentRouter';
import GlobalSitesMap, { getSitePinColor } from './map/GlobalSitesMap';
import {
  fetchDcPortfolio,
  ISitePin,
  ICountryMapEntry,
  IDcPortfolioMapData,
  IGlobalMapStats,
} from '../services/dcPortfolioService';

// ── Props (property pane is the bible) ────────────────────────────────────
export interface INexopsLandingProps {
  context          : WebPartContext;
  navItems         : INavItemConfig[];
  quickLinks       : IQuickLinkConfig[];
  listNavItems     : INavItemConfig[];
  listQuickLinks   : IQuickLinkConfig[];
  navListLoaded    : boolean;
  navigationListSiteUrl: string;
  dataCenterPortfolioSiteUrl: string;
  requestPortalUrl : string;
  heroTitle        : string;
  heroSubtitle     : string;
  heroBtn1Label    : string;
  heroBtn1Url      : string;
  heroBtn2Label    : string;
  exploreSitesUrl  : string;
  feedbackUrl      : string;
  dashboardUrl     : string;
  viewMapUrl       : string;
  viewAllNewsUrl   : string;
  viewCalendarUrl  : string;
  viewAllEventsUrl : string;
}

export interface INavItemConfig   { label: string; key: string; url: string; }
export interface IQuickLinkConfig { label: string; url: string; }

// ── SP data shapes ─────────────────────────────────────────────────────────
interface IAnnouncementItem { Id: number; Title: string; NexopsDate: string; NexopsTag: string; NexopsSubtitle?: string; }
interface INewsItem         { Id: number; Title: string; BannerImageUrl?: { Url: string }; FirstPublishedDate?: string; FileRef: string; Description?: string; }
interface IEventItem        { Id: number; Title: string; EventDate: string; EndDate?: string; Location: string; }
type SpLinkField = string | { Url?: string; url?: string; Description?: string } | null | undefined;

interface INavigationListItem {
  Id: number;
  Title: string;
  LinkUrl?: SpLinkField;
  NavGroup?: string;
  ItemKey?: string;
  SortOrder?: number;
  IsActive?: string | boolean | number;
  FieldValuesAsText?: { LinkUrl?: string; [key: string]: string | undefined };
  [key: string]: unknown;
}

const LINK_URL_FIELD_KEYS = ['LinkUrl', 'Link_x0020_Url', 'LinkURL', 'URL'];
// interface IUserProfile      { displayName: string; jobTitle: string; initials: string; }

// ── Static data (non-SP, non-pane) ────────────────────────────────────────
const DEFAULT_NAV_ITEMS: INavItemConfig[] = [
  { label:'Overview',       key:'home',     url:'#' },
  { label:'News & Updates', key:'news',     url:'#' },
  { label:'Action Center',  key:'action',   url:'#' },
  { label:'My Tasks',       key:'tasks',    url:'#' },
  { label:'Documents',      key:'docs',     url:'#' },
  { label:'Dashboards',     key:'dash',     url:'#' },
  { label:'Reports',        key:'reports',  url:'#' },
  { label:'Request Portal', key:'portal',   url:'#' },
  { label:'Feedback',       key:'feedback', url:'#' },
  { label:'Help & Support', key:'help',     url:'#' },
];

const DEFAULT_QUICK_LINKS: IQuickLinkConfig[] = [
  { label:'Organization Chart',     url:'#' },
  { label:'Policies & Procedures',  url:'#' },
  { label:'Training & Development', url:'#' },
  { label:'HSE Hub',                url:'#' },
  { label:'IT Helpdesk',            url:'#' },
  { label:'CaFM System',            url:'#' },
  { label:'BMS Dashboard',          url:'#' },
  { label:'EPMS Dashboard',         url:'#' },
];

const KEY_HIGHLIGHTS = [
  { value:'1.56',  unit:'',     label:'PUE Efficiency',  sub:'Target: < 1.60',   spark:[1.6,1.58,1.57,1.56,1.55,1.56],       color:'#70DB4D' },
  { value:'99.99', unit:'%',    label:'Uptime',          sub:'Target: > 99.95%', spark:[99.90,99.95,99.99,99.98,99.99,99.99], color:'#70DB4D' },
  { value:'68',    unit:'%',    label:'Active Capacity', sub:'vs last month',    spark:[62,64,65,67,68,68],                   color:'#F59E0B' },
  { value:'2.45',  unit:' GWh', label:'Energy Usage',   sub:'vs last month',    spark:[2.5,2.48,2.47,2.46,2.45,2.45],        color:'#F59E0B' },
  { value:'98',    unit:'%',    label:'Safety Index',   sub:'Target: > 95%',    spark:[95,96,97,97,98,98],                   color:'#70DB4D' },
];

const FP_CARDS = [
  { city:'Dubai',   country:'UAE',    dcName:'DXB-1 Data Center', status:'OPERATIONAL',        type:'op',    metric:'Active Capacity 82%'     },
  { city:'Muscat',  country:'Oman',   dcName:'MCT-1 Data Center', status:'OPERATIONAL',        type:'op',    metric:'Active Capacity 75%'     },
  { city:'Riyadh',  country:'KSA',    dcName:'RUH-1 Data Center', status:'UNDER CONSTRUCTION', type:'under', metric:'Est. Completion Q4 2025' },
  { city:'Istanbul',country:'Turkey', dcName:'IST-1 Data Center', status:'FUTURE SITE',        type:'future',metric:'Planned'                 },
];
const FP_STATUS_CLASS: Record<string,string> = { op:'fpStatusOp', under:'fpStatusUnder', future:'fpStatusFuture' };
const FP_METRIC_CLASS: Record<string,string> = { op:'fpMetricGreen', under:'fpMetricAmber', future:'fpMetricBlue' };
const FP_CARD_BG: Record<string,string> = {
  Dubai   :'linear-gradient(160deg,#1a3a5c 0%,#0d2240 40%,#162848 70%,#0a1e36 100%)',
  Muscat  :'linear-gradient(160deg,#1a3020 0%,#0d3828 40%,#14402e 70%,#0a2820 100%)',
  Riyadh  :'linear-gradient(160deg,#2a1a3a 0%,#1a0a28 40%,#22103a 70%,#180820 100%)',
  Istanbul:'linear-gradient(160deg,#0a1628 0%,#162230 40%,#0d1828 70%,#091420 100%)',
};

const OP_SNAPSHOT = [
  { label:'Sites Online',     value:'12', trend:'100%', trendDir:'neutral', sub:'All systems operational' },
  { label:'Active Incidents', value:'3',  trend:'-25%', trendDir:'good',    sub:'vs last 7 days'          },
  { label:'Open Tasks',       value:'32', trend:'-10%', trendDir:'good',    sub:'vs last 7 days'          },
  { label:'Work Orders',      value:'18', trend:'+5%',  trendDir:'warn',    sub:'vs last 7 days'          },
];
const SNAP_ICON_COLOR: Record<string,string> = {
  'Sites Online':'#70DB4D','Active Incidents':'#E53935','Open Tasks':'#0050E2','Work Orders':'#F59E0B',
};

// ── Helpers ────────────────────────────────────────────────────────────────
const relativeTime = (iso: string): string => {
  if (!iso) return '';
  const diff = Date.now() - new Date(iso).getTime();
  const h = Math.floor(diff / 3600000);
  if (h < 1) return 'Just now';
  if (h < 24) return h + 'h ago';
  return Math.floor(h / 24) + 'd ago';
};
const fmtTime  = (iso: string) => iso ? new Date(iso).toLocaleTimeString('en-US',{hour:'2-digit',minute:'2-digit'}) + ' GST' : '';
const fmtDay   = (iso: string) => iso ? '' + new Date(iso).getDate() : '--';
const fmtMonth = (iso: string) => iso ? new Date(iso).toLocaleDateString('en-US',{month:'short'}).toUpperCase() : '---';
// const getInitials = (name: string): string => {
//   if (!name) return '??';
//   const p = name.trim().split(' ').filter(Boolean);
//   return p.length === 1 ? p[0].substring(0,2).toUpperCase() : (p[0][0]+p[p.length-1][0]).toUpperCase();
// };
const fetchJson = async (context: WebPartContext, url: string): Promise<any> => {
  const res: SPHttpClientResponse = await context.spHttpClient.get(url, SPHttpClient.configurations.v1, { headers:{ Accept:'application/json;odata=nometadata' } });
  if (!res.ok) throw new Error('SP fetch failed: ' + res.status + ' ' + url);
  return res.json();
};

/** GET list data without throwing — avoids breaking the page when a list/column is missing. */
const fetchJsonSafe = async (context: WebPartContext, url: string): Promise<any | null> => {
  try {
    return await fetchJson(context, url);
  } catch (err) {
    console.warn('SP list fetch skipped:', url, err);
    return null;
  }
};
const getSiteUrl = (ctx: WebPartContext) => ctx.pageContext.web.absoluteUrl;

const normalizeSiteUrl = (url: string): string => url.trim().replace(/\/$/, '');

const isExternalUrl = (url: string): boolean => {
  try {
    return new URL(url, window.location.origin).host !== window.location.host;
  } catch {
    return false;
  }
};

const extractListItemsFromResponse = (data: {
  value?: INavigationListItem[];
  d?: { results?: INavigationListItem[] };
} | null | undefined): INavigationListItem[] => {
  if (!data) return [];
  if (Array.isArray(data.value)) return data.value;
  if (data.d && Array.isArray(data.d.results)) return data.d.results;
  return [];
};

const resolveLinkUrl = (field: SpLinkField): string => {
  if (!field) return '';
  if (typeof field === 'string') {
    const trimmed = field.trim();
    if (!trimmed) return '';
    // SharePoint hyperlink fields sometimes serialize as "https://..., Description"
    if (/^https?:\/\//i.test(trimmed)) {
      const comma = trimmed.indexOf(',');
      return (comma > 0 ? trimmed.slice(0, comma) : trimmed).trim();
    }
    return trimmed;
  }
  if (typeof field === 'object') {
    return (field.Url || field.url || '').trim();
  }
  return '';
};

const extractLinkUrlFromItem = (item: INavigationListItem): string => {
  const fromText = item.FieldValuesAsText?.LinkUrl ?? item.FieldValuesAsText?.Link_x0020_Url;
  if (fromText) {
    const resolved = resolveLinkUrl(fromText);
    if (resolved) return resolved;
  }

  for (const key of LINK_URL_FIELD_KEYS) {
    const resolved = resolveLinkUrl(item[key] as SpLinkField);
    if (resolved) return resolved;
  }

  for (const key of Object.keys(item)) {
    if (key === 'FieldValuesAsText' || key === 'Id' || key === '__metadata' || key === 'Title') continue;
    const resolved = resolveLinkUrl(item[key] as SpLinkField);
    if (resolved && /^https?:\/\//i.test(resolved)) return resolved;
  }

  return '';
};

const pickListField = (item: INavigationListItem, ...keys: string[]): string => {
  for (const key of keys) {
    const value = item[key];
    if (value !== undefined && value !== null && String(value).trim() !== '') {
      return String(value).trim();
    }
  }
  return '';
};

const pickSortOrder = (item: INavigationListItem): number => {
  const raw = item.SortOrder ?? item.Sort_x0020_Order;
  const n = typeof raw === 'number' ? raw : parseInt(String(raw ?? ''), 10);
  return !isNaN(n) ? n : 0;
};

const isNavActive = (item: INavigationListItem): boolean => {
  const v = item.IsActive ?? item.Is_x0020_Active;
  if (v === undefined || v === null) return true;
  if (v === true || v === 1) return true;
  if (v === false || v === 0) return false;
  if (typeof v === 'string') {
    const normalized = v.trim().toLowerCase();
    return normalized === 'yes' || normalized === 'true' || normalized === '1';
  }
  return false;
};

const mapNavigationList = (items: INavigationListItem[]): { navItems: INavItemConfig[]; quickLinks: IQuickLinkConfig[] } => {
  const active = items.filter(isNavActive).sort((a, b) => pickSortOrder(a) - pickSortOrder(b));
  const navItems: INavItemConfig[] = [];
  const quickLinks: IQuickLinkConfig[] = [];

  active.forEach(item => {
    const url = extractLinkUrlFromItem(item);
    const group = pickListField(item, 'NavGroup', 'Nav_x0020_Group').toLowerCase();
    const title = pickListField(item, 'Title') || 'Untitled';
    const itemKey = pickListField(item, 'ItemKey', 'Item_x0020_Key');
    if (group === 'sidebar') {
      navItems.push({
        label: title,
        key: (itemKey || title).toLowerCase().replace(/\s+/g, '-'),
        url,
      });
    } else if (group === 'quicklinks') {
      quickLinks.push({ label: title, url });
    }
  });

  return { navItems, quickLinks };
};

export const fetchNavigationList = async (
  context: WebPartContext,
  siteUrlOverride?: string
): Promise<{ navItems: INavItemConfig[]; quickLinks: IQuickLinkConfig[] }> => {
  const baseUrl = normalizeSiteUrl(
    (siteUrlOverride && siteUrlOverride.trim()) || context.pageContext.web.absoluteUrl
  );
  // Do not use $select or $expand — both can return 400 or null hyperlink fields on some tenants.
  const url = baseUrl + "/_api/web/lists/getbytitle('NexopsNavigation')/items?$top=200";
  const data = await fetchJson(context, url);
  const rawItems = extractListItemsFromResponse(data);
  const mapped = mapNavigationList(rawItems);

  const docsItem = mapped.navItems.filter(n => n.key === 'docs')[0];
  if (docsItem) {
    console.info('NexopsNavigation Documents url:', docsItem.url || '(empty)');
  }

  if (rawItems.length > 0 && mapped.navItems.length === 0 && mapped.quickLinks.length === 0) {
    console.warn(
      'NexopsNavigation: items returned but none mapped. Check NavGroup values are Sidebar or QuickLinks.',
      rawItems
    );
  }

  return mapped;
};

// ── Icon helper ────────────────────────────────────────────────────────────
const Icon = ({ d, size = 16 }: { d: string; size?: number }) => (
  <svg width={size} height={size} viewBox="0 0 24 24" fill="currentColor" aria-hidden="true"><path d={d}/></svg>
);
const IC: Record<string,string> = {
  home    :'M10 20v-6h4v6h5v-8h3L12 3 2 12h3v8z',
  news    :'M20 3H4v10c0 2.21 1.79 4 4 4h6c2.21 0 4-1.79 4-4v-3h2c1.11 0 2-.89 2-2V5c0-1.11-.89-2-2-2zm0 5h-2V5h2v3zM4 19h16v2H4z',
  action  :'M7 2v11h3v9l7-12h-4l4-8z',
  tasks   :'M9 16.17L4.83 12l-1.42 1.41L9 19 21 7l-1.41-1.41L9 16.17z',
  docs    :'M14 2H6c-1.1 0-2 .9-2 2v16c0 1.1.9 2 2 2h12c1.1 0 2-.9 2-2V8l-6-6zm2 16H8v-2h8v2zm0-4H8v-2h8v2zm-3-5V3.5L18.5 9H13z',
  dash    :'M3 13h8V3H3v10zm0 8h8v-6H3v6zm10 0h8V11h-8v10zm0-18v6h8V3h-8z',
  reports :'M19 3H5c-1.1 0-2 .9-2 2v14c0 1.1.9 2 2 2h14c1.1 0 2-.9 2-2V5c0-1.1-.9-2-2-2zM9 17H7v-7h2v7zm4 0h-2V7h2v10zm4 0h-2v-4h2v4z',
  portal  :'M20 4H4c-1.11 0-2 .89-2 2v12c0 1.11.89 2 2 2h16c1.11 0 2-.89 2-2V6c0-1.11-.89-2-2-2zm0 14H4v-6h16v6zm0-10H4V6h16v2z',
  feedback:'M20 2H4c-1.1 0-2 .9-2 2v18l4-4h14c1.1 0 2-.9 2-2V4c0-1.1-.9-2-2-2z',
  help    :'M12 2C6.48 2 2 6.48 2 12s4.48 10 10 10 10-4.48 10-10S17.52 2 12 2zm1 17h-2v-2h2v2zm2.07-7.75l-.9.92C13.45 12.9 13 13.5 13 15h-2v-.5c0-1.1.45-2.1 1.17-2.83l1.24-1.26c.37-.36.59-.86.59-1.41 0-1.1-.9-2-2-2s-2 .9-2 2H8c0-2.21 1.79-4 4-4s4 1.79 4 4c0 .88-.36 1.68-.93 2.25z',
  search  :'M15.5 14h-.79l-.28-.27C15.41 12.59 16 11.11 16 9.5 16 5.91 13.09 3 9.5 3S3 5.91 3 9.5 5.91 16 9.5 16c1.61 0 3.09-.59 4.23-1.57l.27.28v.79l5 4.99L20.49 19l-4.99-5zm-6 0C7.01 14 5 11.99 5 9.5S7.01 5 9.5 5 14 7.01 14 9.5 11.99 14 9.5 14z',
  bell    :'M12 22c1.1 0 2-.9 2-2h-4c0 1.1.9 2 2 2zm6-6v-5c0-3.07-1.64-5.64-4.5-6.32V4c0-.83-.67-1.5-1.5-1.5s-1.5.67-1.5 1.5v.68C7.63 5.36 6 7.92 6 11v5l-2 2v1h16v-1l-2-2z',
  chevDown:'M7 10l5 5 5-5z',
  chevron :'M10 6L8.59 7.41 13.17 12l-4.58 4.59L10 18l6-6z',
  arrowL  :'M15.41 7.41L14 6l-6 6 6 6 1.41-1.41L10.83 12z',
  arrowR  :'M8.59 16.59L10 18l6-6-6-6-1.41 1.41L13.17 12z',
  location:'M12 2C8.13 2 5 5.13 5 9c0 5.25 7 13 7 13s7-7.75 7-13c0-3.87-3.13-7-7-7zm0 9.5c-1.38 0-2.5-1.12-2.5-2.5s1.12-2.5 2.5-2.5 2.5 1.12 2.5 2.5-1.12 2.5-2.5 2.5z',
  arrowGo :'M12 4l-1.41 1.41L16.17 11H4v2h12.17l-5.58 5.59L12 20l8-8z',
  globe   :'M12 2C6.48 2 2 6.48 2 12s4.48 10 10 10 10-4.48 10-10S17.52 2 12 2zm-1 17.93c-3.95-.49-7-3.85-7-7.93 0-.62.08-1.21.21-1.79L9 15v1c0 1.1.9 2 2 2v1.93zm6.9-2.54c-.26-.81-1-1.39-1.9-1.39h-1v-3c0-.55-.45-1-1-1H8v-2h2c.55 0 1-.45 1-1V7h2c1.1 0 2-.9 2-2v-.41c2.93 1.19 5 4.06 5 7.41 0 2.08-.8 3.97-2.1 5.39z',
  close   :'M19 6.41L17.59 5 12 10.59 6.41 5 5 6.41 10.59 12 5 17.59 6.41 19 12 13.41 17.59 19 19 17.59 13.41 12z',
  wrench  :'M22.7 19l-9.1-9.1c.9-2.3.4-5-1.5-6.9-2-2-5-2.4-7.4-1.3L9 6 6 9 1.6 4.7C.4 7.1.9 10.1 2.9 12.1c1.9 1.9 4.6 2.4 6.9 1.5l9.1 9.1c.4.4 1 .4 1.4 0l2.3-2.3c.5-.4.5-1.1.1-1.4z',
};
const NAV_ICONS: Record<string,string> = {
  home:IC.home, news:IC.news, action:IC.action, tasks:IC.tasks,
  docs:IC.docs, dash:IC.dash, reports:IC.reports, portal:IC.portal,
  feedback:IC.feedback, help:IC.help,
};
const NAV_BADGES: Record<string,string> = { action:'12' };

// ── Khazna Logo ────────────────────────────────────────────────────────────

// ── Sparkline ──────────────────────────────────────────────────────────────
const Sparkline = ({ values, color = '#70DB4D' }: { values: number[]; color?: string }) => {
  const mn = Math.min(...values), mx = Math.max(...values), rng = mx - mn || 1;
  const W = 60, H = 28;
  const pts = values.map((v,i) => {
    const x = (i / (values.length-1)) * W;
    const y = H - 2 - ((v - mn) / rng) * (H - 6);
    return x.toFixed(1) + ',' + y.toFixed(1);
  }).join(' ');
  return (
    <svg width={W} height={H} className={styles.sparkline} aria-hidden="true">
      <polyline points={pts} fill="none" stroke={color} strokeWidth="1.8" strokeLinejoin="round" strokeLinecap="round"/>
    </svg>
  );
};

// ── "Under Construction" popup — styled like SP blank page ────────────────
const UnderConstructionModal = ({ open, onClose }: { open: boolean; onClose: ()=>void }) => {
  if (!open) return null;
  return (
    <div onClick={onClose} style={{position:'fixed',inset:0,zIndex:9999,display:'flex',alignItems:'center',justifyContent:'center',background:'rgba(0,0,0,0.45)',backdropFilter:'blur(3px)'}}>
      <div onClick={e=>e.stopPropagation()} style={{background:'#fff',borderRadius:12,width:520,boxShadow:'0 24px 80px rgba(0,0,0,0.25)',overflow:'hidden'}}>
        {/* Breadcrumb row */}
        <div style={{padding:'14px 24px',borderBottom:'1px solid #EBEBEB'}}>
          <button onClick={onClose} style={{background:'none',border:'none',cursor:'pointer',color:'#0050E2',fontSize:13,fontWeight:500,display:'flex',alignItems:'center',gap:4,padding:0}}>
            ← Back to Site Overview
          </button>
        </div>
        {/* Content */}
        <div style={{padding:'48px 24px 56px',textAlign:'center'}}>
          <h2 style={{fontSize:22,fontWeight:700,color:'#22294F',marginBottom:16}}>NexOps</h2>
          <p style={{fontSize:14,color:'#646982',lineHeight:1.6,margin:'0 auto',maxWidth:380}}>
            This page is under construction. Content for <strong style={{color:'#22294F'}}>NexOps</strong> will be available soon.
          </p>
          {/* Placeholder person icon matching SP style */}
          <div style={{marginTop:32,opacity:0.18}}>
            <svg width="48" height="48" viewBox="0 0 24 24" fill="#22294F">
              <path d="M12 12c2.21 0 4-1.79 4-4s-1.79-4-4-4-4 1.79-4 4 1.79 4 4 4zm0 2c-2.67 0-8 1.34-8 4v2h16v-2c0-2.66-5.33-4-8-4z"/>
            </svg>
          </div>
        </div>
      </div>
    </div>
  );
};

// ── Map legend rows ────────────────────────────────────────────────────────
const MAP_LEGEND_ROWS = [
  { color: '#27AE60', label: 'Operating Sites' },
  { color: '#F59E0B', label: 'Under Construction' },
  { color: '#0050E2', label: 'Future Sites' },
  { color: '#9194A5', label: 'Countries' },
] as const;

const MapStatsLegend = ({ stats }: { stats: IGlobalMapStats }) => (
  <div className={styles.mapStatsLegend}>
    {[
      { ...MAP_LEGEND_ROWS[0], count: stats.operating },
      { ...MAP_LEGEND_ROWS[1], count: stats.construction },
      { ...MAP_LEGEND_ROWS[2], count: stats.future },
      { ...MAP_LEGEND_ROWS[3], count: stats.countries },
    ].map(r => (
      <div key={r.label} className={styles.mapStatRow}>
        <span className={styles.mapStatPin} style={{ background: r.color }} aria-hidden="true" />
        <span className={styles.mapStatLabel}>{r.label}</span>
        <span className={styles.mapStatCount}>{r.count}</span>
      </div>
    ))}
  </div>
);

// ── Map Modal ──────────────────────────────────────────────────────────────
const MapModal = ({
  open,
  onClose,
  sitePins,
  countryMapData,
  globalStats,
}: {
  open: boolean;
  onClose: () => void;
  sitePins: ISitePin[];
  countryMapData: ICountryMapEntry[];
  globalStats: IGlobalMapStats;
}) => {
  if (!open) return null;
  return (
    <div onClick={onClose} style={{position:'fixed',inset:0,zIndex:9999,display:'flex',alignItems:'center',justifyContent:'center',background:'rgba(0,0,0,0.65)',backdropFilter:'blur(4px)'}}>
      <div onClick={e=>e.stopPropagation()} style={{background:'#fff',borderRadius:16,width:'90vw',maxWidth:1100,maxHeight:'85vh',overflow:'hidden',boxShadow:'0 24px 80px rgba(0,0,0,0.4)',display:'flex',flexDirection:'column'}}>
        <div style={{display:'flex',alignItems:'center',justifyContent:'space-between',padding:'18px 24px',borderBottom:'1px solid #EBEBEB',flexShrink:0}}>
          <div>
            <h2 style={{fontSize:18,fontWeight:700,color:'#22294F',margin:0}}>Global Sites Overview</h2>
            <p style={{fontSize:12,color:'#9194A5',marginTop:4}}>NexOps operational presence across the globe</p>
          </div>
          <button onClick={onClose} style={{background:'transparent',border:'none',cursor:'pointer',color:'#646982',display:'flex',alignItems:'center',padding:6,borderRadius:8}}
            onMouseEnter={e=>(e.currentTarget.style.background='#F8F9FA')}
            onMouseLeave={e=>(e.currentTarget.style.background='transparent')}>
            <Icon d={IC.close} size={22}/>
          </button>
        </div>
        <div style={{flex:1,overflow:'auto',padding:24,display:'flex',gap:24,alignItems:'flex-start',minHeight:0}}>
          <div style={{flex:1,minWidth:0}}>
            <GlobalSitesMap sitePins={sitePins} countryMapData={countryMapData} />
          </div>
          <div style={{width:220,flexShrink:0}}>
            <p style={{fontSize:11,fontWeight:700,textTransform:'uppercase',letterSpacing:'0.8px',color:'#9194A5',marginBottom:16}}>Site Legend</p>
            {[
              { ...MAP_LEGEND_ROWS[0], count: globalStats.operating },
              { ...MAP_LEGEND_ROWS[1], count: globalStats.construction },
              { ...MAP_LEGEND_ROWS[2], count: globalStats.future },
              { ...MAP_LEGEND_ROWS[3], count: globalStats.countries },
            ].map(r=>(
              <div key={r.label} style={{display:'flex',alignItems:'center',gap:10,marginBottom:14,padding:'10px 12px',background:'#F8F9FA',borderRadius:8,border:'1px solid #EBEBEB'}}>
                <span style={{width:12,height:12,borderRadius:'50%',background:r.color,flexShrink:0,border:'2px solid rgba(255,255,255,0.8)'}}/>
                <span style={{flex:1,fontSize:12,color:'#383F5E'}}>{r.label}</span>
                <span style={{fontSize:16,fontWeight:700,color:'#22294F'}}>{r.count}</span>
              </div>
            ))}
            {sitePins.length > 0 && (
              <>
                <p style={{fontSize:11,fontWeight:700,textTransform:'uppercase',letterSpacing:'0.8px',color:'#9194A5',margin:'20px 0 12px'}}>Data Centers ({sitePins.length})</p>
                <div style={{maxHeight:220,overflowY:'auto'}}>
                  {sitePins.map(pin => (
                    <div key={pin.key} style={{display:'flex',alignItems:'center',gap:8,marginBottom:8}}>
                      <span style={{width:8,height:8,borderRadius:'50%',background:getSitePinColor(pin.category),flexShrink:0}}/>
                      <span style={{flex:1,fontSize:12,color:'#383F5E',lineHeight:1.3}}>{pin.dcName}</span>
                    </div>
                  ))}
                </div>
              </>
            )}
          </div>
        </div>
        <div style={{padding:'12px 24px',borderTop:'1px solid #EBEBEB',background:'#F8F9FA',flexShrink:0,display:'flex',justifyContent:'flex-end'}}>
          <button onClick={onClose} style={{padding:'8px 20px',background:'#22294F',color:'#fff',border:'none',borderRadius:7,fontWeight:700,fontSize:13,cursor:'pointer'}}>Close</button>
        </div>
      </div>
    </div>
  );
};

// ── Card ───────────────────────────────────────────────────────────────────
const Card = ({ children, className = '' }: { children: React.ReactNode; className?: string }) => (
  <div className={`${styles.card} ${className}`}>{children}</div>
);
const CardHeader = ({ title, link, onLinkClick }: { title:string; link?:string; onLinkClick?:()=>void }) => (
  <div className={styles.cardHeader}>
    <h2 className={styles.cardTitle}>{title}</h2>
    {link && <button className={styles.cardLink} onClick={onLinkClick}>{link} <Icon d={IC.chevron} size={11}/></button>}
  </div>
);

// ── Sidebar ────────────────────────────────────────────────────────────────
interface ISidebarProps {
  navItems        : INavItemConfig[];
  quickLinks      : IQuickLinkConfig[];
  activeKey       : string;
  navListLoaded   : boolean;
  feedbackUrl     : string;
  onNavClick      : (k:string, u:string)=>void;
  onQuickLinkClick: (url:string)=>void;
  onUnconfigured  : ()=>void;
}

const Sidebar = ({ navItems, quickLinks, activeKey, navListLoaded, feedbackUrl, onNavClick, onQuickLinkClick, onUnconfigured }: ISidebarProps) => {
  const nav = navItems.length > 0 ? navItems : (navListLoaded ? DEFAULT_NAV_ITEMS : []);
  const qls = quickLinks.length > 0 ? quickLinks : (navListLoaded ? DEFAULT_QUICK_LINKS : []);
  return (
    <aside className={styles.sidebar}>
      <ul className={styles.navList} role="list">
        {nav.map(item => {
          const isActive = item.key === activeKey;
          const iconKey  = NAV_ICONS[item.key] ? item.key : 'home';
          const badge    = NAV_BADGES[item.key];
          return (
            <li key={item.key}>
              <button className={`${styles.navItem} ${isActive ? styles.navActive : ''}`}
                aria-current={isActive ? 'page' : undefined}
                onClick={() => onNavClick(item.key, item.url)}>
                {isActive && <span className={styles.activeBar} aria-hidden="true"/>}
                <span className={styles.navIcon} aria-hidden="true"><Icon d={NAV_ICONS[iconKey]||IC.home} size={15}/></span>
                <span className={styles.navLabel}>{item.label}</span>
                {badge && <span className={styles.navBadge}>{badge}</span>}
              </button>
            </li>
          );
        })}
      </ul>
      <div className={styles.quickLinks}>
        <p className={styles.quickLinksHeading}>Quick Links</p>
        <ul role="list">
          {qls.map((ql,i) => (
            <li key={i} className={styles.quickLinkItem}>
              <span className={styles.qlBullet} aria-hidden="true"/>
              <button className={styles.qlBtn} onClick={() => onQuickLinkClick(ql.url || '')}>
                {ql.label}
              </button>
            </li>
          ))}
        </ul>
      </div>
      <div className={styles.feedbackBox}>
        <p className={styles.fbTitle}>Feedback Box</p>
        <p className={styles.fbDesc}>We value your feedback! Share your ideas, suggestions or concerns with the NexOps leadership team.</p>
        <button className={styles.fbCta} onClick={() => feedbackUrl && feedbackUrl !== '#' ? window.open(feedbackUrl,'_blank','noopener noreferrer') : onUnconfigured()}>
          Share Feedback
        </button>
      </div>
    </aside>
  );
};

// ── Hero ───────────────────────────────────────────────────────────────────
interface IHeroProps { heroTitle:string; heroSubtitle:string; heroBtn1Label:string; heroBtn1Url:string; heroBtn2Label:string; exploreSitesUrl:string; onUnconfigured:()=>void; }

const HeroBanner = ({ heroTitle, heroSubtitle, heroBtn1Label, heroBtn1Url, heroBtn2Label, exploreSitesUrl, onUnconfigured }: IHeroProps) => (
  <div className={styles.hero}>
    <div className={styles.heroBg} aria-hidden="true">
      <div className={styles.heroGrad}/>
      {[{l:'2%',h:'42%',w:'5%'},{l:'7%',h:'56%',w:'4%'},{l:'11%',h:'34%',w:'6%'},{l:'17%',h:'70%',w:'5%'},{l:'22%',h:'48%',w:'4%'},{l:'26%',h:'62%',w:'7%'},{l:'33%',h:'38%',w:'5%'},{l:'38%',h:'75%',w:'4%'},{l:'42%',h:'50%',w:'6%'},{l:'68%',h:'55%',w:'4%'},{l:'73%',h:'42%',w:'6%'},{l:'79%',h:'58%',w:'5%'},{l:'84%',h:'35%',w:'4%'}].map((b,i)=>(
        <div key={i} className={styles.building} style={{left:b.l,height:b.h,width:b.w}}/>
      ))}
      <div className={styles.tower} aria-hidden="true"><div className={styles.towerBody}/><div className={styles.towerLight}/></div>
    </div>
    <div className={styles.heroInner}>
      <div className={styles.heroContent}>
        <p className={styles.heroWelcome}>Welcome to</p>
        <h1 className={styles.heroTitle}>
          <span className={styles.heroTitleLime}>{heroTitle || 'NexOps'}</span>
          <span className={styles.heroTitleWhite}> Intranet</span>
        </h1>
        <p className={styles.heroSubtitle}>{heroSubtitle || 'One team. One goal. Operational excellence across all our data centers.'}</p>
        <div className={styles.heroBtns}>
          <button className={`${styles.heroBtn} ${styles.heroBtnFilled}`}
            onClick={()=> exploreSitesUrl && exploreSitesUrl !== '#' ? window.open(exploreSitesUrl,'_blank','noopener noreferrer') : onUnconfigured()}>
            {heroBtn1Label || 'Explore Sites'}
          </button>
          <button className={`${styles.heroBtn} ${styles.heroBtnOutline}`}
            onClick={()=> heroBtn1Url && heroBtn1Url !== '#' ? window.open(heroBtn1Url,'_blank','noopener noreferrer') : onUnconfigured()}>
            {heroBtn2Label || 'Request Portal'}
          </button>
        </div>
      </div>
    </div>
  </div>
);

// ── Announcements Panel — live SP only, no fallback ────────────────────────
const ANN_ICONS_MAP: Record<string,string> = { event:IC.bell, update:IC.action, policy:IC.portal };

const AnnouncementsPanel = ({ context, onUnconfigured }: { context:WebPartContext; onUnconfigured:()=>void }) => {
  const [items, setItems]     = React.useState<IAnnouncementItem[]>([]);
  const [loading, setLoading] = React.useState(true);
  React.useEffect(() => {
    const url = getSiteUrl(context) + "/_api/web/lists/getbytitle('NexopsAnnouncements')/items?$top=20";
    fetchJsonSafe(context, url)
      .then((d) => {
        const rows = extractListItemsFromResponse(d) as unknown as IAnnouncementItem[];
        rows.sort((a, b) => {
          const da = a.NexopsDate ? new Date(a.NexopsDate).getTime() : 0;
          const db = b.NexopsDate ? new Date(b.NexopsDate).getTime() : 0;
          return db - da;
        });
        setItems(rows.slice(0, 5));
        setLoading(false);
      })
      .catch(() => setLoading(false));
  }, []);

  return (
    <div className={styles.announcementsPanel}>
      <div className={styles.announcementsHeader}>
        <span className={styles.announcementsTitle}><Icon d={IC.bell} size={14}/> Announcements</span>
        <button className={styles.announcementsViewAll} onClick={onUnconfigured}>View All</button>
      </div>
      {loading ? (
        <p style={{fontSize:12,color:'#9194A5',padding:'16px 0',textAlign:'center'}}>Loading...</p>
      ) : items.length === 0 ? (
        <p style={{fontSize:12,color:'#9194A5',padding:'16px 0',textAlign:'center',fontStyle:'italic'}}>No announcements yet.</p>
      ) : (
        items.map((a,i) => {
          const tk = (a.NexopsTag||'event').toLowerCase();
          return (
            <div key={a.Id||i} className={styles.announcementItem}>
              <span className={styles.announcementIcon}><Icon d={ANN_ICONS_MAP[tk]||IC.bell} size={16}/></span>
              <div className={styles.announcementBody}>
                <p className={styles.announcementTitle}>{a.Title}</p>
                <p className={styles.announcementText}>{a.NexopsSubtitle||''}</p>
              </div>
              <span className={styles.announcementTime}>{a.NexopsDate ? relativeTime(a.NexopsDate) : ''}</span>
            </div>
          );
        })
      )}
    </div>
  );
};

// ── Global Sites Card — pin map from Data Center Portfolio ─────────────────
const GlobalSitesCard = ({
  sitePins,
  countryMapData,
  globalStats,
  loading,
  onViewMap,
}: {
  sitePins: ISitePin[];
  countryMapData: ICountryMapEntry[];
  globalStats: IGlobalMapStats;
  loading: boolean;
  onViewMap: () => void;
}) => (
  <Card>
    <CardHeader title="Global Sites Overview" link="View Map" onLinkClick={onViewMap}/>
    {loading ? (
      <p style={{ fontSize: 12, color: '#9194A5', padding: '8px 0', textAlign: 'center' }}>Loading...</p>
    ) : (
      <div className={styles.mapRow}>
        <div className={styles.mapWrap}>
          <GlobalSitesMap sitePins={sitePins} countryMapData={countryMapData} />
        </div>
        <MapStatsLegend stats={globalStats} />
      </div>
    )}
  </Card>
);

// ── Key Highlights ─────────────────────────────────────────────────────────
const KeyHighlights = () => (
  <Card>
    <CardHeader title="Key Highlights"/>
    <div className={styles.hlRow}>
      {KEY_HIGHLIGHTS.map((kh,i) => (
        <div key={i} className={styles.hlCard}>
          <p className={styles.hlValue}>{kh.value}<span className={styles.hlUnit}>{kh.unit}</span></p>
          <p className={styles.hlLabel}>{kh.label}</p>
          <p className={styles.hlCardSub}>{kh.sub}</p>
          <Sparkline values={kh.spark} color={kh.color}/>
        </div>
      ))}
    </div>
  </Card>
);

// ── NexOps News ────────────────────────────────────────────────────────────
const NexOpsNews = ({ context, viewAllNewsUrl, onUnconfigured }: { context:WebPartContext; viewAllNewsUrl:string; onUnconfigured:()=>void }) => {
  const [items, setItems]     = React.useState<INewsItem[]>([]);
  const [loading, setLoading] = React.useState(true);
  React.useEffect(() => {
    const url = getSiteUrl(context) + "/_api/web/lists/getbytitle('Site Pages')/items?$select=Id,Title,BannerImageUrl,FirstPublishedDate,FileRef,Description&$filter=PromotedState eq 2&$orderby=FirstPublishedDate desc&$top=4";
    fetchJson(context, url)
      .then((d:{value:INewsItem[]}) => { setItems(d.value||[]); setLoading(false); })
      .catch(()=>setLoading(false));
  }, []);

  const siteUrl = getSiteUrl(context);
  const [featured, ...rest] = items;
  const THUMB_GRADS = ['linear-gradient(135deg,#0A1628,#1a2848)','linear-gradient(135deg,#0a1a10,#112010)','linear-gradient(135deg,#1a0a28,#22103a)'];

  return (
    <Card className={styles.colCard}>
      <CardHeader title="NexOps News" link="View All" onLinkClick={()=> viewAllNewsUrl && viewAllNewsUrl !== '#' ? window.open(viewAllNewsUrl,'_blank','noopener noreferrer') : onUnconfigured()}/>
      {loading ? <p style={{fontSize:12,color:'#9194A5',padding:'16px 0',textAlign:'center'}}>Loading...</p>
       : items.length === 0 ? <p style={{fontSize:12,color:'#9194A5',padding:'16px 0',textAlign:'center',fontStyle:'italic'}}>No news articles yet.</p>
       : (
        <>
          {featured && (
            <a href={siteUrl+featured.FileRef} className={styles.featuredNews} >
              {featured.BannerImageUrl?.Url && (
                <div style={{position:'absolute',inset:0,background:`url('${featured.BannerImageUrl.Url}') center/cover no-repeat`,opacity:0.4}}/>
              )}
              <span className={styles.featuredBadge}>FEATURED</span>
              <div className={styles.featuredContent}>
                <h3 className={styles.featuredTitle}>{featured.Title}</h3>
                {featured.Description && <p className={styles.featuredSub}>{featured.Description}</p>}
              </div>
            </a>
          )}
          <div className={styles.newsSmallList}>
            {rest.slice(0,3).map((n,i) => (
              <a key={n.Id} href={siteUrl+n.FileRef} className={styles.newsSmall} >
                <div className={styles.newsSmallThumb} style={{
                  background: n.BannerImageUrl?.Url ? `url('${n.BannerImageUrl.Url}') center/cover no-repeat` : THUMB_GRADS[i%3],
                }} aria-hidden="true"/>
                <div className={styles.newsSmallBody}>
                  <p className={styles.newsTitle}>{n.Title}</p>
                  {n.Description && <p className={styles.newsExcerpt}>{n.Description}</p>}
                  <span className={styles.newsTime}>{relativeTime(n.FirstPublishedDate||'')}</span>
                </div>
              </a>
            ))}
          </div>
        </>
      )}
    </Card>
  );
};

// ── Operational Snapshot ───────────────────────────────────────────────────
const OperationalSnapshot = ({ dashboardUrl, onUnconfigured }: { dashboardUrl:string; onUnconfigured:()=>void }) => (
  <Card>
    <div className={styles.snapHeader}>
      <h2 className={styles.cardTitle}>Operational Snapshot</h2>
      <button className={styles.snapDropdown} onClick={onUnconfigured}>All Sites <Icon d={IC.chevDown} size={13}/></button>
    </div>
    <div className={styles.snapGrid}>
      {OP_SNAPSHOT.map((s,i) => (
        <div key={i} className={styles.snapCard}>
          <div className={styles.snapCardIconRow}>
            <span style={{color:SNAP_ICON_COLOR[s.label]||'#646982',display:'flex'}}>
              <Icon d={i===0?IC.globe:i===1?IC.action:i===2?IC.tasks:IC.reports} size={20}/>
            </span>
            <p className={styles.snapCardMetric}>{s.label}</p>
          </div>
          <p className={styles.snapCardValue}>{s.value}</p>
          <div className={styles.snapTrendRow}>
            <span className={`${styles.snapCardTrend} ${s.trendDir==='good'?styles.snapCardTrendDown:s.trendDir==='warn'?styles.snapCardTrendUp:styles.snapCardTrendNeutral}`}>
              {s.trend}
            </span>
            <span className={styles.snapCardSub}>{s.sub}</span>
          </div>
        </div>
      ))}
    </div>
    <button className={styles.snapDashLink}
      onClick={()=> dashboardUrl && dashboardUrl !== '#' ? window.open(dashboardUrl,'_blank','noopener noreferrer') : onUnconfigured()}>
      Go to Dashboard <Icon d={IC.arrowGo} size={13}/>
    </button>
  </Card>
);

// ── Upcoming Events — live SP only ─────────────────────────────────────────
const UpcomingEvents = ({ context, viewAllEventsUrl, onUnconfigured }: { context:WebPartContext; viewAllEventsUrl:string; onUnconfigured:()=>void }) => {
  const [items, setItems]     = React.useState<IEventItem[]>([]);
  const [loading, setLoading] = React.useState(true);
  React.useEffect(() => {
    const now = new Date().toISOString();
    const url = getSiteUrl(context) + "/_api/web/lists/getbytitle('Events')/items?$select=Id,Title,EventDate,EndDate,Location&$filter=EventDate ge datetime'" + now + "'&$orderby=EventDate asc&$top=3";
    fetchJson(context, url)
      .then((d:{value:IEventItem[]}) => { setItems(d.value||[]); setLoading(false); })
      .catch(()=>setLoading(false));
  }, []);

  return (
    <Card>
      <CardHeader title="Upcoming Events" link="View Calendar"
        onLinkClick={()=> viewAllEventsUrl && viewAllEventsUrl !== '#' ? window.open(viewAllEventsUrl,'_blank','noopener noreferrer') : onUnconfigured()}/>
      {loading ? <p style={{fontSize:12,color:'#9194A5',padding:'16px 0',textAlign:'center'}}>Loading...</p>
       : items.length === 0 ? <p style={{fontSize:12,color:'#9194A5',padding:'16px 0',textAlign:'center',fontStyle:'italic'}}>No upcoming events.</p>
       : (
        <div className={styles.eventList}>
          {items.map(e => (
            <div key={e.Id} className={styles.eventItem}>
              <div className={styles.eventDate}>
                <span className={styles.eventDay}>{fmtDay(e.EventDate)}</span>
                <span className={styles.eventMonth}>{fmtMonth(e.EventDate)}</span>
              </div>
              <div>
                <p className={styles.eventTitle}>{e.Title}</p>
                <p className={styles.eventTime}>{fmtTime(e.EventDate)}{e.EndDate ? ' – '+fmtTime(e.EndDate) : ''}</p>
                <p className={styles.eventLocation}><Icon d={IC.location} size={10}/>{e.Location||'TBD'}</p>
              </div>
            </div>
          ))}
        </div>
      )}
      <button className={styles.viewAllEventsBtn}
        onClick={()=> viewAllEventsUrl && viewAllEventsUrl !== '#' ? window.open(viewAllEventsUrl,'_blank','noopener noreferrer') : onUnconfigured()}>
        View All Events
      </button>
    </Card>
  );
};

// ── Request Portal ─────────────────────────────────────────────────────────
const RequestPortal = ({ requestPortalUrl, onUnconfigured }: { requestPortalUrl:string; onUnconfigured:()=>void }) => (
  <Card>
    <div className={styles.rpRow}>
      <div>
        <h2 className={styles.cardTitle}>Request Portal</h2>
        <p className={styles.rpDesc}>Submit and track requests across all departments</p>
      </div>
      <div className={styles.rpIcon} aria-hidden="true"><Icon d={IC.portal} size={22}/></div>
    </div>
    <button className={styles.rpCta}
      onClick={()=> requestPortalUrl && requestPortalUrl !== '#' ? window.open(requestPortalUrl,'_blank','noopener noreferrer') : onUnconfigured()}>
      Submit a Request
    </button>
  </Card>
);

// ── Global Footprint ───────────────────────────────────────────────────────
const GlobalFootprint = ({ onUnconfigured }: { onUnconfigured:()=>void }) => {
  const fpRef = React.useRef<HTMLDivElement>(null);
  const scrollFp = (dir:'left'|'right') => {
    if (fpRef.current) fpRef.current.scrollBy({left:dir==='right'?200:-200,behavior:'smooth'});
  };
  return (
    <div className={styles.fpSection}>
      <div className={styles.fpSectionLeft}>
        <h2 className={styles.fpSectionTitle}>Explore Our Global Footprint</h2>
        <p className={styles.fpSectionSub}>Operational, under construction, and future sites across the globe.</p>
        <button className={styles.fpViewAllBtn} onClick={onUnconfigured}>View All Sites</button>
      </div>
      <button className={styles.fpCarouselBtn} aria-label="Previous" onClick={()=>scrollFp('left')}><Icon d={IC.arrowL} size={16}/></button>
      <div className={styles.fpSectionCards} ref={fpRef}>
        {FP_CARDS.map((c,i) => (
          <div key={i} className={styles.fpSiteCard} style={{background:FP_CARD_BG[c.city]}} onClick={onUnconfigured}>
            <span className={`${styles.fpStatusBadge} ${(styles as Record<string,string>)[FP_STATUS_CLASS[c.type]]}`}>{c.status}</span>
            <div className={styles.fpCardContent}>
              <p className={styles.fpCity}>{c.city}, <span className={styles.fpCountry}>{c.country}</span></p>
              <p className={styles.fpDcName}>{c.dcName}</p>
              <p className={`${styles.fpMetric} ${(styles as Record<string,string>)[FP_METRIC_CLASS[c.type]]}`}>{c.metric}</p>
            </div>
          </div>
        ))}
      </div>
      <button className={styles.fpCarouselBtn} aria-label="Next" onClick={()=>scrollFp('right')}><Icon d={IC.arrowR} size={16}/></button>
    </div>
  );
};

// ── Home Dashboard (Overview mockup) ─────────────────────────────────────────
interface IHomeDashboardProps {
  context          : WebPartContext;
  heroTitle        : string;
  heroSubtitle     : string;
  heroBtn1Label    : string;
  heroBtn1Url      : string;
  heroBtn2Label    : string;
  exploreSitesUrl  : string;
  requestPortalUrl : string;
  dashboardUrl     : string;
  viewAllNewsUrl   : string;
  viewAllEventsUrl : string;
  sitePins         : ISitePin[];
  countryMapData   : ICountryMapEntry[];
  globalStats      : IGlobalMapStats;
  mapLoading       : boolean;
  onViewMap        : () => void;
  onUnconfigured   : () => void;
}

const HomeDashboard = ({
  context, heroTitle, heroSubtitle, heroBtn1Label, heroBtn1Url, heroBtn2Label,
  exploreSitesUrl, requestPortalUrl, dashboardUrl, viewAllNewsUrl, viewAllEventsUrl,
  sitePins, countryMapData, globalStats, mapLoading, onViewMap, onUnconfigured,
}: IHomeDashboardProps) => (
  <>
    <div className={styles.colsRow}>
      <div className={styles.leftMidWrapper}>
        <div className={styles.heroRow}>
          <HeroBanner
            heroTitle={heroTitle} heroSubtitle={heroSubtitle}
            heroBtn1Label={heroBtn1Label} heroBtn1Url={heroBtn1Url}
            heroBtn2Label={heroBtn2Label} exploreSitesUrl={exploreSitesUrl}
            onUnconfigured={onUnconfigured}
          />
          <AnnouncementsPanel context={context} onUnconfigured={onUnconfigured} />
        </div>
        <div className={styles.leftMidCols}>
          <div className={styles.leftCol}>
            <div className={styles.colPad}>
              <GlobalSitesCard
                sitePins={sitePins}
                countryMapData={countryMapData}
                globalStats={globalStats}
                loading={mapLoading}
                onViewMap={onViewMap}
              />
              <KeyHighlights />
            </div>
          </div>
          <div className={styles.midCol}>
            <div className={styles.colPad}>
              <NexOpsNews context={context} viewAllNewsUrl={viewAllNewsUrl} onUnconfigured={onUnconfigured} />
            </div>
          </div>
        </div>
      </div>
      <div className={styles.rightCol}>
        <div className={styles.colPad}>
          <OperationalSnapshot dashboardUrl={dashboardUrl} onUnconfigured={onUnconfigured} />
          <UpcomingEvents context={context} viewAllEventsUrl={viewAllEventsUrl} onUnconfigured={onUnconfigured} />
          <RequestPortal requestPortalUrl={requestPortalUrl} onUnconfigured={onUnconfigured} />
        </div>
      </div>
    </div>
    <GlobalFootprint onUnconfigured={onUnconfigured} />
  </>
);

// ══════════════════════════════════════════════════════════════════════════
// ROOT
// ══════════════════════════════════════════════════════════════════════════
const NexopsLanding: React.FC<INexopsLandingProps> = (props) => {
  const { context, navItems, quickLinks, listNavItems, listQuickLinks, navListLoaded, navigationListSiteUrl,
    dataCenterPortfolioSiteUrl, requestPortalUrl, heroTitle, heroSubtitle,
    heroBtn1Label, heroBtn1Url, heroBtn2Label, exploreSitesUrl, feedbackUrl,
    dashboardUrl, viewMapUrl, viewAllNewsUrl, viewAllEventsUrl } = props;

  const [activeKey, setActiveKey]       = React.useState('home');
  const [viewMode, setViewMode]         = React.useState<ViewMode>('home');
  const [contentUrl, setContentUrl]     = React.useState<string | null>(null);
  const [pageLabel, setPageLabel]       = React.useState('');
  const [mapOpen, setMapOpen]           = React.useState(false);
  const [ucOpen, setUcOpen]             = React.useState(false);
  const [mapData, setMapData]           = React.useState<IDcPortfolioMapData>({
    items: [], sitePins: [], cityPins: [], countryMapData: [],
    globalStats: { operating: 0, construction: 0, future: 0, countries: 0 },
  });
  const [mapLoading, setMapLoading]     = React.useState(true);
  const [liveNavItems, setLiveNavItems] = React.useState<INavItemConfig[]>([]);
  const [liveQuickLinks, setLiveQuickLinks] = React.useState<IQuickLinkConfig[]>([]);
  const [liveNavListLoaded, setLiveNavListLoaded] = React.useState(false);

  // Fetch Data Center Portfolio once (shared between card and modal)
  React.useEffect(() => {
    if (!context?.pageContext?.web?.absoluteUrl) return;
    setMapLoading(true);
    fetchDcPortfolio(context, dataCenterPortfolioSiteUrl)
      .then((data: any) => {
        setMapData(data);
        setMapLoading(false);
      })
      .catch(() => setMapLoading(false));
  }, [context, dataCenterPortfolioSiteUrl]);

  // Fallback fetch if web part onInit has not populated list navigation yet.
  React.useEffect(() => {
    if (!context?.pageContext?.web?.absoluteUrl) return;
    if (listNavItems.length > 0 || listQuickLinks.length > 0) return;
    fetchNavigationList(context, navigationListSiteUrl)
      .then(({ navItems: loadedNav, quickLinks: loadedQuick }) => {
        setLiveNavItems(loadedNav);
        setLiveQuickLinks(loadedQuick);
        setLiveNavListLoaded(true);
      })
      .catch((err: unknown) => {
        console.warn('NexopsNavigation list fetch failed:', err);
        setLiveNavListLoaded(true);
      });
  }, [context, listNavItems.length, listQuickLinks.length, navigationListSiteUrl]);

  const effectiveNavItems   = listNavItems.length   > 0 ? listNavItems
    : liveNavItems.length   > 0 ? liveNavItems   : navItems;
  const effectiveQuickLinks = listQuickLinks.length > 0 ? listQuickLinks
    : liveQuickLinks.length > 0 ? liveQuickLinks : quickLinks;
  const effectiveNavListLoaded = navListLoaded || liveNavListLoaded;

  const goHome = (): void => {
    setActiveKey('home');
    setViewMode('home');
    setContentUrl(null);
    setPageLabel('');
  };

  const handleNavClick = (key: string, url: string): void => {
    const resolved = effectiveNavItems.filter(n => n.key === key)[0];
    const targetUrl = (resolved?.url || url || '').trim();
    const label = resolved?.label || key;

    setActiveKey(key);
    setPageLabel(label);

    if (key === 'home') {
      goHome();
      return;
    }

    if (!targetUrl || targetUrl === '#') {
      setViewMode('under-construction');
      setContentUrl(null);
      return;
    }

    if (isExternalUrl(targetUrl)) {
      window.open(targetUrl, '_blank', 'noopener,noreferrer');
      return;
    }

    setViewMode('iframe');
    setContentUrl(targetUrl);
  };

  const handleQuickLinkClick = (url: string): void => {
    const targetUrl = (url || '').trim();
    setActiveKey('');

    if (!targetUrl || targetUrl === '#') {
      setPageLabel('');
      setViewMode('under-construction');
      setContentUrl(null);
      return;
    }

    if (isExternalUrl(targetUrl)) {
      window.open(targetUrl, '_blank', 'noopener,noreferrer');
      return;
    }

    setPageLabel('');
    setViewMode('iframe');
    setContentUrl(targetUrl);
  };

  const handleViewMap = () => {
    if (viewMapUrl && viewMapUrl !== '#') window.open(viewMapUrl,'_blank','noopener noreferrer');
    else setMapOpen(true);
  };

  const uc = () => setUcOpen(true);

  return (
    <div className={styles.root}>
      {/* No TopBar — handled by App Customizer */}
      <div className={styles.bodyRow}>
        <Sidebar navItems={effectiveNavItems} quickLinks={effectiveQuickLinks} activeKey={activeKey}
          navListLoaded={effectiveNavListLoaded}
          feedbackUrl={feedbackUrl} onNavClick={handleNavClick} onQuickLinkClick={handleQuickLinkClick} onUnconfigured={uc}/>
        <div className={styles.mainArea}>
          <ContentRouter
            viewMode={viewMode}
            contentUrl={contentUrl}
            pageLabel={pageLabel}
            onBackHome={goHome}
            homeContent={
              <HomeDashboard
                context={context}
                heroTitle={heroTitle} heroSubtitle={heroSubtitle}
                heroBtn1Label={heroBtn1Label} heroBtn1Url={heroBtn1Url}
                heroBtn2Label={heroBtn2Label} exploreSitesUrl={exploreSitesUrl}
                requestPortalUrl={requestPortalUrl} dashboardUrl={dashboardUrl}
                viewAllNewsUrl={viewAllNewsUrl} viewAllEventsUrl={viewAllEventsUrl}
                sitePins={mapData.sitePins}
                countryMapData={mapData.countryMapData}
                globalStats={mapData.globalStats}
                mapLoading={mapLoading}
                onViewMap={handleViewMap} onUnconfigured={uc}
              />
            }
          />
        </div>
      </div>
      <footer className={styles.footer}>
        <span className={styles.footerLeft}>© {new Date().getFullYear()} Khazna Data Centers · NexOps Intranet</span>
        <div className={styles.footerRight}>
          <button type="button" className={styles.footerLink} onClick={goHome}>Site Overview</button>
          <button type="button" className={styles.footerLink} onClick={uc}>Help</button>
        </div>
      </footer>
      <MapModal
        open={mapOpen}
        onClose={() => setMapOpen(false)}
        sitePins={mapData.sitePins}
        countryMapData={mapData.countryMapData}
        globalStats={mapData.globalStats}
      />
      <UnderConstructionModal open={ucOpen} onClose={()=>setUcOpen(false)}/>
    </div>
  );
};

export default NexopsLanding;