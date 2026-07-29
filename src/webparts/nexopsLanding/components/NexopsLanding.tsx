import * as React from 'react';
import * as ReactDOM from 'react-dom';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import styles from './NexopsLanding.module.scss';
import ContentRouter, { ViewMode } from './shell/ContentRouter';
import OrgChartView from './pages/OrgChartView';
import NewsUpdatesView from './pages/NewsUpdatesView';
import GlobalSitesMap, { getSitePinColor } from './map/GlobalSitesMap';
import {
  fetchDcPortfolio,
  computeKeyHighlightStats,
  ISitePin,
  ICountryMapEntry,
  IDcPortfolioMapData,
  IGlobalMapStats,
  SiteCategory,
} from '../services/dcPortfolioService';
import { fetchSustainabilityHighlights, ISustainabilityHighlights } from '../services/sustainabilityTrackerService';
import { fetchDcApproverInfo, IDcApproverInfo } from '../services/approverListService';
import { AUTHOR_GROUP_NAME, checkIsGroupMember } from '../services/spRest';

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

export interface INavItemConfig   { label: string; key: string; url: string; children?: INavItemConfig[]; icon?: string; }
export interface IQuickLinkConfig { label: string; url: string; }

// ── SP data shapes ─────────────────────────────────────────────────────────
interface IAnnouncementItem { Id: number; Title: string; NexopsDate: string; NexopsTag: string; NexopsSubtitle?: string; Created: string; DataCenter?: string; }

/** Untagged (blank DataCenter) announcements are treated as "all sites" and always shown;
 * a tagged one only shows when it matches the viewer's currently selected DC. If the viewer
 * has no DC of their own selected, nothing is filtered out. */
const matchesSelectedDataCenter = (itemDc: string | undefined | null, selectedDataCenter: string): boolean => {
  if (!selectedDataCenter) return true;
  if (!itemDc) return true;
  return itemDc === selectedDataCenter;
};

/** News is stricter than Announcements/Events: a page with no Data Center assigned yet (via
 * Content Hub) is never shown in NexOps News, rather than defaulting to "visible everywhere" —
 * it stays hidden until an author assigns one. */
const isNewsVisibleForDataCenter = (itemDc: string | undefined | null, selectedDataCenter: string): boolean =>
  !!itemDc && matchesSelectedDataCenter(itemDc, selectedDataCenter);
interface INewsItem         { Id: number; Title: string; BannerImageUrl?: { Url: string }; FirstPublishedDate?: string; FileRef: string; Description?: string; DataCenter?: string; }
interface IEventItem        { Id: number; Title: string; EventDate: string; EndDate?: string; Location: string; DataCenter?: string; }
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
// Sidebar rows can optionally set a "Hyperlink or Picture" column (named Icon, or any of these
// variants) to show a custom image instead of the built-in ItemKey icon — leave it blank to
// keep the default. Reuses the same {Url}/{url}/string shape as LinkUrl since it's the same field type.
const ICON_FIELD_KEYS = ['Icon', 'IconUrl', 'Icon_x0020_Url', 'IconURL'];
// interface IUserProfile      { displayName: string; jobTitle: string; initials: string; }

// ── Static data (non-SP, non-pane) ────────────────────────────────────────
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

const SAFETY_INDEX_HIGHLIGHT = { value:'0', unit:'%', label:'Safety Index', sub:'Target: > 95%' };

const FP_STATUS_LABEL: Record<SiteCategory, string> = {
  operating   : 'OPERATIONAL',
  construction: 'UNDER CONSTRUCTION',
  future      : 'FUTURE SITE',
  excluded    : '',
};
const FP_TYPE_BY_CATEGORY: Record<SiteCategory, string> = {
  operating: 'op', construction: 'under', future: 'future', excluded: '',
};
/** Display order for footprint cards: Operational, then Under Construction, then Future. */
const FP_CATEGORY_ORDER: Record<SiteCategory, number> = {
  operating: 0, construction: 1, future: 2, excluded: 3,
};
const FP_STATUS_CLASS: Record<string,string> = { op:'fpStatusOp', under:'fpStatusUnder', future:'fpStatusFuture' };
// One distinct background per category (not cycled per-card), each paired with its own
// watermark icon below — so Operational/Under Construction/Future read as three different
// "images" at a glance instead of a random rotating gradient.
const FP_CATEGORY_BG: Record<string,string> = {
  op    : 'linear-gradient(160deg,#0a2c48 0%,#0d3e58 45%,#0a2438 100%)',
  under : 'linear-gradient(160deg,#3a2a0a 0%,#4a3410 45%,#2c1e08 100%)',
  future: 'linear-gradient(160deg,#241a3a 0%,#2e1f4e 45%,#1a1228 100%)',
};

// Flat line-art icon standing in for a real photo per site category — data center racks for
// Operational, a crane for Under Construction, a dashed blueprint for Future.
// Same building silhouette (roofline, body, door, window grid) for all three categories so
// they read as "one data center at different stages" — only the finish (solid/open/dashed)
// and add-ons (rooftop antenna vs. crane) change per category.
const FpWatermark = ({ type }: { type: string }) => (
  <svg className={styles.fpWatermark} viewBox="0 0 64 64" fill="none" aria-hidden="true">
    {type === 'op' && (
      <>
        <g stroke="currentColor" strokeWidth={2} strokeLinejoin="round">
          <line x1={8} y1={56} x2={56} y2={56}/>
          <rect x={14} y={16} width={36} height={4}/>
          <rect x={16} y={20} width={32} height={36}/>
          <rect x={28} y={46} width={8} height={10}/>
          <line x1={32} y1={16} x2={32} y2={10}/>
        </g>
        <circle cx={32} cy={9} r={1.8} fill="currentColor"/>
        <g fill="currentColor">
          <rect x={20} y={24} width={4} height={4}/>
          <rect x={30} y={24} width={4} height={4}/>
          <rect x={40} y={24} width={4} height={4}/>
          <rect x={20} y={32} width={4} height={4}/>
          <rect x={30} y={32} width={4} height={4}/>
          <rect x={40} y={32} width={4} height={4}/>
        </g>
      </>
    )}
    {type === 'under' && (
      <>
        <g stroke="currentColor" strokeWidth={2} strokeLinejoin="round">
          <line x1={8} y1={56} x2={48} y2={56}/>
          <rect x={16} y={20} width={32} height={36}/>
        </g>
        <g stroke="currentColor" strokeWidth={1.3}>
          <line x1={16} y1={40} x2={48} y2={26}/>
          <line x1={16} y1={26} x2={48} y2={40}/>
        </g>
        <g stroke="currentColor" strokeWidth={1.6}>
          <rect x={20} y={24} width={4} height={4}/>
          <rect x={30} y={24} width={4} height={4}/>
          <rect x={40} y={24} width={4} height={4}/>
          <rect x={20} y={32} width={4} height={4}/>
          <rect x={30} y={32} width={4} height={4}/>
          <rect x={40} y={32} width={4} height={4}/>
        </g>
        <g stroke="currentColor" strokeWidth={2} strokeLinecap="round">
          <line x1={56} y1={58} x2={56} y2={10}/>
          <line x1={56} y1={10} x2={42} y2={10}/>
          <line x1={56} y1={10} x2={62} y2={13}/>
          <line x1={46} y1={10} x2={46} y2={16}/>
        </g>
      </>
    )}
    {type === 'future' && (
      <g stroke="currentColor" strokeWidth={2} strokeDasharray="4 3" strokeLinejoin="round">
        <line x1={8} y1={56} x2={56} y2={56}/>
        <rect x={14} y={16} width={36} height={4}/>
        <rect x={16} y={20} width={32} height={36}/>
        <rect x={28} y={46} width={8} height={10}/>
        <rect x={20} y={24} width={4} height={4}/>
        <rect x={30} y={24} width={4} height={4}/>
        <rect x={40} y={24} width={4} height={4}/>
        <rect x={20} y={32} width={4} height={4}/>
        <rect x={30} y={32} width={4} height={4}/>
        <rect x={40} y={32} width={4} height={4}/>
      </g>
    )}
  </svg>
);

const OP_SNAPSHOT = [
  { label:'Sites Online',     value:'0', trend:'100%', trendDir:'neutral', sub:'All systems operational' },
  { label:'Active Incidents', value:'0', trend:'-25%', trendDir:'good',    sub:'vs last 7 days'          },
  { label:'Open Tasks',       value:'0', trend:'-10%', trendDir:'good',    sub:'vs last 7 days'          },
  { label:'Work Orders',      value:'0', trend:'+5%',  trendDir:'warn',    sub:'vs last 7 days'          },
];
const SNAP_ICON_COLOR: Record<string,string> = {
  'Sites Online':'#70DB4D','Active Incidents':'#E53935','Open Tasks':'#0050E2','Work Orders':'#F59E0B',
};

// ── Helpers ────────────────────────────────────────────────────────────────
const relativeTime = (iso: string): string => {
  if (!iso) return '';
  const then = new Date(iso).getTime();
  if (isNaN(then)) return '';
  // Round (not floor) and treat anything under a minute — including small negative skew from
  // clock/timezone rounding — as "Just now", so a stale item never reads younger than it is.
  const diffMin = Math.round((Date.now() - then) / 60000);
  if (diffMin <= 1) return 'Just now';
  if (diffMin < 60) return diffMin + 'm ago';
  const h = Math.floor(diffMin / 60);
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

// FileRef (e.g. from the Site Pages list) is already server-relative and includes the site's
// own path (e.g. "/sites/NexOpsDev/SitePages/..."), so it must be joined to just the origin —
// joining it to the full site absolute URL instead would duplicate that path segment.
const toAbsolutePageUrl = (ctx: WebPartContext, fileRef: string): string => {
  if (!fileRef) return '';
  if (/^https?:\/\//i.test(fileRef)) return fileRef;
  try {
    return new URL(getSiteUrl(ctx)).origin + fileRef;
  } catch {
    return fileRef;
  }
};

const normalizeSiteUrl = (url: string): string => url.trim().replace(/\/$/, '');

// Power BI's dedicated embeddable report URL format — Microsoft built this specific path to be
// framed, unlike Power BI's regular "open in browser" links (e.g. /singleSignOn), which still
// need a new tab like any other external site since they were never meant to be embedded.
const isEmbeddableThirdPartyUrl = (parsed: URL): boolean =>
  parsed.host === 'app.powerbi.com' && parsed.pathname.indexOf('/reportEmbed') === 0;

const isExternalUrl = (url: string): boolean => {
  try {
    const parsed = new URL(url, window.location.origin);
    if (isEmbeddableThirdPartyUrl(parsed)) return false;
    return parsed.host !== window.location.host;
  } catch {
    return false;
  }
};

// A placeholder destination (e.g. "https://sss/") rather than a real link — its hostname has
// no dot, which no genuine public (or SharePoint-internal) domain lacks.
const isDummyUrl = (url: string): boolean => {
  try {
    return new URL(url, window.location.origin).hostname.indexOf('.') === -1;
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

const NAVIGATION_LIST_NAME = 'NexopsNavigation';

// An image dropped into a modern "Image" column isn't uploaded to a site asset library — it's
// attached directly to the list item, under the standard SharePoint attachment path. The
// filename itself contains literal [ ] characters (e.g. "Reserved_ImageAttachment_[4]_..."),
// which aren't safe unencoded in a URL, hence encodeURIComponent on just that segment.
const buildAttachmentUrl = (siteUrl: string, itemId: number | undefined, fileName: string): string =>
  (itemId && fileName) ? `${siteUrl}/Lists/${NAVIGATION_LIST_NAME}/Attachments/${itemId}/${encodeURIComponent(fileName)}` : '';

// A modern "Image" column (SharePoint's internal Type="Thumbnail") does NOT store a plain URL
// or {Url} hyperlink shape like LinkUrl. Depending on tenant/API path its REST value can come
// back as: a JSON-encoded string with a serverRelativeUrl, a JSON blob with just a fileName, or
// (seen in this list's own CSV export) the bare attachment fileName on its own, e.g.
// "Reserved_ImageAttachment_[4]_[Icon][32]_[guid][1]_[8].svg" — that last case isn't a URL at
// all, it's this item's own attachment, so its real URL is rebuilt from the item's Id.
const resolveIconUrl = (raw: unknown, siteUrl: string, itemId: number | undefined): string => {
  if (!raw) return '';
  if (typeof raw === 'string') {
    const trimmed = raw.trim();
    if (!trimmed) return '';
    if (trimmed.charAt(0) === '{') {
      try {
        return resolveIconUrl(JSON.parse(trimmed), siteUrl, itemId);
      } catch {
        return '';
      }
    }
    if (/^https?:\/\//i.test(trimmed)) return trimmed;
    return buildAttachmentUrl(siteUrl, itemId, trimmed);
  }
  if (typeof raw === 'object') {
    const obj = raw as { serverRelativeUrl?: string; serverUrl?: string; fileName?: string; Url?: string; url?: string };
    if (obj.serverRelativeUrl) {
      let origin = obj.serverUrl || '';
      if (!origin) {
        try { origin = new URL(siteUrl).origin; } catch { origin = ''; }
      }
      return origin + obj.serverRelativeUrl;
    }
    if (obj.fileName) return buildAttachmentUrl(siteUrl, itemId, obj.fileName);
    return resolveLinkUrl(obj as SpLinkField);
  }
  return '';
};

const extractIconUrlFromItem = (item: INavigationListItem, siteUrl: string): string => {
  for (const key of ICON_FIELD_KEYS) {
    const resolved = resolveIconUrl(item[key], siteUrl, item.Id);
    if (resolved) return resolved;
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

// Sidebar items can nest: a row sets Parent to a group name (e.g. "QHSE") to have that group
// synthesized as a new top-level entry and the row itself become its child — the group node
// doesn't need to already exist as its own row. SubParent nests one level deeper still, inside
// that group. Same Parent/SubParent convention already used for the top nav bar's list.
interface ISidebarEntry { config: INavItemConfig; parent: string; subParent: string; }

const mapNavigationList = (items: INavigationListItem[], siteUrl: string): { navItems: INavItemConfig[]; quickLinks: IQuickLinkConfig[] } => {
  const active = items.filter(isNavActive).sort((a, b) => pickSortOrder(a) - pickSortOrder(b));
  const quickLinks: IQuickLinkConfig[] = [];
  const sidebarEntries: ISidebarEntry[] = [];

  active.forEach(item => {
    const url = extractLinkUrlFromItem(item);
    const group = pickListField(item, 'NavGroup', 'Nav_x0020_Group').toLowerCase();
    const title = pickListField(item, 'Title') || 'Untitled';
    const itemKey = pickListField(item, 'ItemKey', 'Item_x0020_Key');
    if (group === 'sidebar') {
      const icon = extractIconUrlFromItem(item, siteUrl);
      sidebarEntries.push({
        config: { label: title, key: (itemKey || title).toLowerCase().replace(/\s+/g, '-'), url, icon: icon || undefined },
        parent: pickListField(item, 'Parent'),
        subParent: pickListField(item, 'SubParent'),
      });
    } else if (group === 'quicklinks') {
      quickLinks.push({ label: title, url });
    }
  });

  const navItems: INavItemConfig[] = [];
  const groupMap: { [parent: string]: INavItemConfig } = {};
  const subGroupMap: { [parent: string]: { [subParent: string]: INavItemConfig } } = {};

  sidebarEntries.forEach(entry => {
    if (!entry.parent) {
      navItems.push(entry.config);
      return;
    }

    if (!groupMap[entry.parent]) {
      groupMap[entry.parent] = { label: entry.parent, key: '', url: '#', children: [] };
      navItems.push(groupMap[entry.parent]);
    }
    const group = groupMap[entry.parent];

    if (entry.subParent) {
      if (!subGroupMap[entry.parent]) subGroupMap[entry.parent] = {};
      if (!subGroupMap[entry.parent][entry.subParent]) {
        const subGroup: INavItemConfig = { label: entry.subParent, key: '', url: '#', children: [] };
        subGroupMap[entry.parent][entry.subParent] = subGroup;
        group.children!.push(subGroup);
      }
      subGroupMap[entry.parent][entry.subParent].children!.push(entry.config);
    } else {
      group.children!.push(entry.config);
    }
  });

  // A Parent/SubParent group header is synthesized purely from the text in those columns — it
  // has no real row of its own to hang an Icon off of. So it borrows one instead: the first
  // icon found among its own children (recursing into subgroups first, so a SubParent group
  // that already inherited one from ITS children is itself a valid candidate for its Parent).
  const inheritGroupIcons = (nodes: INavItemConfig[]): void => {
    nodes.forEach(node => {
      if (node.children && node.children.length > 0) {
        inheritGroupIcons(node.children);
        if (!node.icon) {
          const inherited = node.children.map(c => c.icon).filter(Boolean)[0];
          if (inherited) node.icon = inherited;
        }
      }
    });
  };
  inheritGroupIcons(navItems);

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
  const mapped = mapNavigationList(rawItems, baseUrl);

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
  link    :'M3.9 12c0-1.71 1.39-3.1 3.1-3.1h4V7H7c-2.76 0-5 2.24-5 5s2.24 5 5 5h4v-1.9H7c-1.71 0-3.1-1.39-3.1-3.1zM8 13h8v-2H8v2zm9-6h-4v1.9h4c1.71 0 3.1 1.39 3.1 3.1s-1.39 3.1-3.1 3.1h-4V17h4c2.76 0 5-2.24 5-5s-2.24-5-5-5z',
};
const NAV_ICONS: Record<string,string> = {
  home:IC.home, news:IC.news, action:IC.action, tasks:IC.tasks,
  docs:IC.docs, dash:IC.dash, reports:IC.reports, portal:IC.portal,
  feedback:IC.feedback, help:IC.help,
};
const NAV_BADGES: Record<string,string> = {};

// A row's own Icon column (if set) wins over the built-in ItemKey icon; ItemKey wins over the
// generic link fallback. Keeps existing items untouched while letting a list editor override
// any single item's icon with an image.
const NavIconGlyph = ({ item }: { item: INavItemConfig }) => {
  if (item.icon) return <img className={styles.navIconImg} src={item.icon} alt="" aria-hidden="true"/>;
  const iconKey = NAV_ICONS[item.key] ? item.key : '';
  return <Icon d={NAV_ICONS[iconKey]||IC.link} size={15}/>;
};

// ── Khazna Logo ────────────────────────────────────────────────────────────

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

// ── Feedback modal — saves directly to the "Feedback" SharePoint list ──────
const SITE_EXPERIENCE_OPTIONS = [
  { value: 'Good',   color: '#70DB4D' },
  { value: 'Normal', color: '#F59E0B' },
  { value: 'Bad',    color: '#E53935' },
] as const;

const submitFeedback = async (
  context: WebPartContext,
  fields: { Title: string; Description: string; SiteExperience: string }
): Promise<void> => {
  const url = getSiteUrl(context) + "/_api/web/lists/getbytitle('Feedback')/items";
  const res: SPHttpClientResponse = await context.spHttpClient.post(url, SPHttpClient.configurations.v1, {
    headers: {
      'Accept': 'application/json;odata=nometadata',
      'Content-Type': 'application/json;odata=nometadata',
      'odata-version': '',
    },
    body: JSON.stringify(fields),
  });
  if (!res.ok) throw new Error('Feedback save failed: ' + res.status);
};

const FeedbackModal = ({ open, onClose, context }: { open:boolean; onClose:()=>void; context:WebPartContext }) => {
  const [title, setTitle]             = React.useState('');
  const [description, setDescription] = React.useState('');
  const [experience, setExperience]   = React.useState('');
  const [submitting, setSubmitting]   = React.useState(false);
  const [error, setError]             = React.useState('');
  const [done, setDone]               = React.useState(false);

  const reset = (): void => {
    setTitle(''); setDescription(''); setExperience(''); setSubmitting(false); setError(''); setDone(false);
  };
  const handleClose = (): void => { reset(); onClose(); };

  React.useEffect(() => {
    if (!done) return;
    const t = setTimeout(handleClose, 1600);
    return () => clearTimeout(t);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [done]);

  if (!open) return null;

  const canSubmit = title.trim().length > 0 && experience.length > 0 && !submitting;

  const handleSubmit = (): void => {
    if (!canSubmit) return;
    setSubmitting(true);
    setError('');
    submitFeedback(context, { Title: title.trim(), Description: description.trim(), SiteExperience: experience })
      .then(() => setDone(true))
      .catch(() => { setSubmitting(false); setError('Something went wrong — please try again.'); });
  };

  return (
    <div onClick={handleClose} style={{position:'fixed',inset:0,zIndex:9999,display:'flex',alignItems:'center',justifyContent:'center',background:'rgba(0,0,0,0.55)',backdropFilter:'blur(3px)'}}>
      <div onClick={e=>e.stopPropagation()} style={{background:'#fff',borderRadius:16,width:'90vw',maxWidth:440,overflow:'hidden',boxShadow:'0 24px 80px rgba(0,0,0,0.35)'}}>
        <div style={{display:'flex',alignItems:'center',justifyContent:'space-between',padding:'18px 22px',borderBottom:'1px solid #EBEBEB'}}>
          <h2 style={{fontSize:16,fontWeight:700,color:'#22294F',margin:0}}>Share Feedback</h2>
          <button onClick={handleClose} style={{background:'transparent',border:'none',cursor:'pointer',color:'#646982',display:'flex',alignItems:'center',padding:6,borderRadius:8}}
            onMouseEnter={e=>(e.currentTarget.style.background='#F8F9FA')}
            onMouseLeave={e=>(e.currentTarget.style.background='transparent')}>
            <Icon d={IC.close} size={18}/>
          </button>
        </div>

        {done ? (
          <div style={{padding:'40px 24px',textAlign:'center'}}>
            <div style={{width:48,height:48,borderRadius:'50%',background:'rgba(112,219,77,0.15)',display:'flex',alignItems:'center',justifyContent:'center',margin:'0 auto 14px'}}>
              <Icon d={IC.tasks} size={22}/>
            </div>
            <p style={{fontSize:14,fontWeight:600,color:'#22294F',marginBottom:4}}>Thanks for your feedback!</p>
            <p style={{fontSize:12,color:'#9194A5'}}>The NexOps team will take a look.</p>
          </div>
        ) : (
          <div style={{padding:'20px 22px 22px'}}>
            <label style={{display:'block',fontSize:12,fontWeight:600,color:'#383F5E',marginBottom:6}}>Title</label>
            <input
              value={title}
              onChange={e=>setTitle(e.target.value)}
              placeholder="Sum up your feedback in a few words"
              style={{width:'100%',boxSizing:'border-box',padding:'10px 12px',border:'1px solid #EBEBEB',borderRadius:8,fontSize:13,fontFamily:'inherit',color:'#22294F',marginBottom:16,outline:'none'}}
              onFocus={e=>(e.currentTarget.style.borderColor='#70DB4D')}
              onBlur={e=>(e.currentTarget.style.borderColor='#EBEBEB')}
            />

            <label style={{display:'block',fontSize:12,fontWeight:600,color:'#383F5E',marginBottom:6}}>Description</label>
            <textarea
              value={description}
              onChange={e=>setDescription(e.target.value)}
              placeholder="Tell us more — ideas, suggestions or concerns"
              rows={4}
              style={{width:'100%',boxSizing:'border-box',padding:'10px 12px',border:'1px solid #EBEBEB',borderRadius:8,fontSize:13,fontFamily:'inherit',color:'#22294F',resize:'vertical',marginBottom:16,outline:'none'}}
              onFocus={e=>(e.currentTarget.style.borderColor='#70DB4D')}
              onBlur={e=>(e.currentTarget.style.borderColor='#EBEBEB')}
            />

            <label style={{display:'block',fontSize:12,fontWeight:600,color:'#383F5E',marginBottom:8}}>How's your experience with the site?</label>
            <div style={{display:'flex',gap:8,marginBottom:22}}>
              {SITE_EXPERIENCE_OPTIONS.map(opt => {
                const active = experience === opt.value;
                return (
                  <button
                    key={opt.value}
                    onClick={()=>setExperience(opt.value)}
                    style={{
                      flex:1, display:'flex', alignItems:'center', justifyContent:'center', gap:6,
                      padding:'9px 0', borderRadius:8, cursor:'pointer', fontSize:12.5, fontWeight:600,
                      fontFamily:'inherit', transition:'border-color 0.13s, background 0.13s',
                      border: active ? `1.5px solid ${opt.color}` : '1.5px solid #EBEBEB',
                      background: active ? `${opt.color}1A` : '#fff',
                      color: active ? '#22294F' : '#646982',
                    }}
                  >
                    <span style={{width:8,height:8,borderRadius:'50%',background:opt.color,flexShrink:0}}/>
                    {opt.value}
                  </button>
                );
              })}
            </div>

            {error && <p style={{fontSize:12,color:'#E53935',marginBottom:12}}>{error}</p>}

            <button
              onClick={handleSubmit}
              disabled={!canSubmit}
              style={{
                width:'100%', padding:'11px 0', borderRadius:8, border:'none',
                fontSize:13.5, fontWeight:700, fontFamily:'inherit',
                background: canSubmit ? '#70DB4D' : '#EBEBEB',
                color: canSubmit ? '#22294F' : '#9194A5',
                cursor: canSubmit ? 'pointer' : 'not-allowed',
                transition:'background 0.13s',
              }}
            >
              {submitting ? 'Sending...' : 'Submit Feedback'}
            </button>
          </div>
        )}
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
                <div className={styles.hiddenScrollY} style={{maxHeight:220}}>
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

// ── Shared "View All" list modal shell — Announcements / News / Events popups ──────────────
const SimpleListModal = ({
  open, onClose, title, subtitle, children, maxWidth = 640,
}: { open:boolean; onClose:()=>void; title:string; subtitle?:string; children:React.ReactNode; maxWidth?:number }) => {
  if (!open) return null;
  return (
    <div onClick={onClose} style={{position:'fixed',inset:0,zIndex:9999,display:'flex',alignItems:'center',justifyContent:'center',background:'rgba(0,0,0,0.55)',backdropFilter:'blur(3px)'}}>
      <div onClick={e=>e.stopPropagation()} style={{background:'#fff',borderRadius:16,width:'90vw',maxWidth,maxHeight:'82vh',overflow:'hidden',boxShadow:'0 24px 80px rgba(0,0,0,0.35)',display:'flex',flexDirection:'column'}}>
        <div style={{display:'flex',alignItems:'center',justifyContent:'space-between',padding:'18px 24px',borderBottom:'1px solid #EBEBEB',flexShrink:0}}>
          <div>
            <h2 style={{fontSize:17,fontWeight:700,color:'#22294F',margin:0}}>{title}</h2>
            {subtitle && <p style={{fontSize:12,color:'#9194A5',marginTop:4}}>{subtitle}</p>}
          </div>
          <button onClick={onClose} style={{background:'transparent',border:'none',cursor:'pointer',color:'#646982',display:'flex',alignItems:'center',padding:6,borderRadius:8}}
            onMouseEnter={e=>(e.currentTarget.style.background='#F8F9FA')}
            onMouseLeave={e=>(e.currentTarget.style.background='transparent')}>
            <Icon d={IC.close} size={20}/>
          </button>
        </div>
        <div className={styles.hiddenScrollY} style={{flex:1,padding:'8px 24px'}}>
          {children}
        </div>
      </div>
    </div>
  );
};

const MODAL_EMPTY_TEXT: React.CSSProperties = {fontSize:12,color:'#9194A5',padding:'24px 0',textAlign:'center'};

// ── Announcements — View All popup, fetches every item (not just the top 5) ───────────────
const AnnouncementsAllModal = ({ open, onClose, context, selectedDataCenter }: { open:boolean; onClose:()=>void; context:WebPartContext; selectedDataCenter:string }) => {
  const [items, setItems]     = React.useState<IAnnouncementItem[]>([]);
  const [loading, setLoading] = React.useState(true);

  React.useEffect(() => {
    if (!open) return;
    setLoading(true);
    const url = getSiteUrl(context) + "/_api/web/lists/getbytitle('NexopsAnnouncements')/items?$select=Id,Title,NexopsTag,NexopsSubtitle,Created,DataCenter&$top=500";
    fetchJsonSafe(context, url)
      .then((d) => {
        const rows = (extractListItemsFromResponse(d) as unknown as IAnnouncementItem[])
          .filter(a => matchesSelectedDataCenter(a.DataCenter, selectedDataCenter));
        rows.sort((a, b) => {
          const da = a.Created ? new Date(a.Created).getTime() : 0;
          const db = b.Created ? new Date(b.Created).getTime() : 0;
          return db - da;
        });
        setItems(rows);
        setLoading(false);
      })
      .catch(() => setLoading(false));
  }, [open, context, selectedDataCenter]);

  return (
    <SimpleListModal open={open} onClose={onClose} title="All Announcements">
      {loading ? (
        <p style={MODAL_EMPTY_TEXT}>Loading...</p>
      ) : items.length === 0 ? (
        <p style={{...MODAL_EMPTY_TEXT,fontStyle:'italic'}}>No announcements yet.</p>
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
              <span className={styles.announcementTime}>{a.Created ? relativeTime(a.Created) : ''}</span>
            </div>
          );
        })
      )}
    </SimpleListModal>
  );
};

// ── NexOps News — View All popup, fetches every published news post ───────────────────────
const NewsAllModal = ({ open, onClose, context, selectedDataCenter }: { open:boolean; onClose:()=>void; context:WebPartContext; selectedDataCenter:string }) => {
  const [items, setItems]     = React.useState<INewsItem[]>([]);
  const [loading, setLoading] = React.useState(true);
  const THUMB_GRADS = ['linear-gradient(135deg,#0A1628,#1a2848)','linear-gradient(135deg,#0a1a10,#112010)','linear-gradient(135deg,#1a0a28,#22103a)'];

  React.useEffect(() => {
    if (!open) return;
    setLoading(true);
    const url = getSiteUrl(context) + "/_api/web/lists/getbytitle('Site Pages')/items?$select=Id,Title,BannerImageUrl,FirstPublishedDate,FileRef,Description,DataCenter&$filter=PromotedState eq 2&$orderby=FirstPublishedDate desc&$top=200";
    fetchJson(context, url)
      .then((d:{value:INewsItem[]}) => {
        setItems((d.value||[]).filter(n => isNewsVisibleForDataCenter(n.DataCenter, selectedDataCenter)));
        setLoading(false);
      })
      .catch(()=>setLoading(false));
  }, [open, context, selectedDataCenter]);

  return (
    <SimpleListModal open={open} onClose={onClose} title="All News">
      {loading ? (
        <p style={MODAL_EMPTY_TEXT}>Loading...</p>
      ) : items.length === 0 ? (
        <p style={{...MODAL_EMPTY_TEXT,fontStyle:'italic'}}>No news articles yet.</p>
      ) : (
        <div className={styles.newsSmallList}>
          {items.map((n,i) => (
            <a key={n.Id} href={toAbsolutePageUrl(context, n.FileRef)} className={styles.newsSmall}>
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
      )}
    </SimpleListModal>
  );
};

// ── Upcoming Events — View Calendar popup, fetches the full site calendar ─────────────────
const EventsAllModal = ({ open, onClose, context, selectedDataCenter }: { open:boolean; onClose:()=>void; context:WebPartContext; selectedDataCenter:string }) => {
  const [items, setItems]     = React.useState<IEventItem[]>([]);
  const [loading, setLoading] = React.useState(true);

  React.useEffect(() => {
    if (!open) return;
    setLoading(true);
    const url = getSiteUrl(context) + "/_api/web/lists/getbytitle('Events')/items?$select=Id,Title,EventDate,EndDate,Location,DataCenter&$orderby=EventDate asc&$top=500";
    fetchJson(context, url)
      .then((d:{value:IEventItem[]}) => {
        setItems((d.value||[]).filter(e => matchesSelectedDataCenter(e.DataCenter, selectedDataCenter)));
        setLoading(false);
      })
      .catch(()=>setLoading(false));
  }, [open, context, selectedDataCenter]);

  return (
    <SimpleListModal open={open} onClose={onClose} title="Site Calendar" subtitle="All events">
      {loading ? (
        <p style={MODAL_EMPTY_TEXT}>Loading...</p>
      ) : items.length === 0 ? (
        <p style={{...MODAL_EMPTY_TEXT,fontStyle:'italic'}}>No events found.</p>
      ) : (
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
    </SimpleListModal>
  );
};

// ── Card ───────────────────────────────────────────────────────────────────
const Card = ({ children, className = '', style }: { children: React.ReactNode; className?: string; style?: React.CSSProperties }) => (
  <div className={`${styles.card} ${className}`} style={style}>{children}</div>
);
const CardHeader = ({ title, link, onLinkClick }: { title:string; link?:string; onLinkClick?:()=>void }) => (
  <div className={styles.cardHeader}>
    <h2 className={styles.cardTitle}>{title}</h2>
    {link && <button className={styles.cardLink} onClick={onLinkClick}>{link} <Icon d={IC.chevron} size={11}/></button>}
  </div>
);

// ── Sidebar ────────────────────────────────────────────────────────────────
// ── Data Center Selector — sits above the sidebar nav ──────────────────────
interface IDataCenterAssignment { code: string; place: string; raw: string; }

const DC_THUMB_GRADS = [
  'linear-gradient(135deg,#0A1628,#1a2848)',
  'linear-gradient(135deg,#0a1a10,#112010)',
  'linear-gradient(135deg,#1a0a28,#22103a)',
  'linear-gradient(135deg,#1a2a10,#0f2018)',
];

// DataCenter is a MultiChoice field — SharePoint returns its value as either a plain array
// or a {results:[...]} wrapper depending on the REST payload shape, never a single string.
const extractMultiChoiceValues = (value: unknown): string[] => {
  if (Array.isArray(value)) return value as string[];
  if (value && typeof value === 'object' && Array.isArray((value as { results?: unknown[] }).results)) {
    return (value as { results: string[] }).results;
  }
  if (typeof value === 'string' && value) return [value];
  return [];
};

// Choice values look like "DXB01-Meydan 01" — code and place separated by a bare dash,
// no surrounding spaces.
const parseDataCenterChoice = (raw: string): IDataCenterAssignment => {
  const trimmed = raw.trim();
  const dashIdx = trimmed.indexOf('-');
  return dashIdx > -1
    ? { code: trimmed.slice(0, dashIdx).trim(), place: trimmed.slice(dashIdx + 1).trim(), raw: trimmed }
    : { code: trimmed, place: '', raw: trimmed };
};

const fetchUserDataCenters = async (context: WebPartContext): Promise<IDataCenterAssignment[]> => {
  const url = getSiteUrl(context) +
    "/_api/web/lists/getbytitle('DataCenter')/items?$select=DataCenter,NexopsUser/Title,NexopsUser/EMail&$expand=NexopsUser&$top=200";
  const data = await fetchJsonSafe(context, url);
  const rows = extractListItemsFromResponse(data) as { DataCenter?: unknown; NexopsUser?: { EMail?: string; Title?: string } }[];

  const myEmail = (context.pageContext.user.email || '').toLowerCase();
  const mine = rows.filter(r => (r.NexopsUser?.EMail || '').toLowerCase() === myEmail);

  const seen = new Set<string>();
  const result: IDataCenterAssignment[] = [];
  mine.forEach(r => {
    extractMultiChoiceValues(r.DataCenter).forEach(choice => {
      if (seen.has(choice)) return;
      seen.add(choice);
      result.push(parseDataCenterChoice(choice));
    });
  });
  return result;
};

// Controlled by the root component — its selection needs to be shared with content panels
// (Announcements, and later News/Events) elsewhere in the tree, not just this widget.
interface IDataCenterSelectorProps {
  items      : IDataCenterAssignment[];
  loading    : boolean;
  selectedIdx: number;
  onSelect   : (idx: number) => void;
}

const DataCenterSelector = ({ items, loading, selectedIdx, onSelect }: IDataCenterSelectorProps) => {
  const [open, setOpen] = React.useState(false);

  if (loading) {
    return <div className={styles.dcSelector}><div className={styles.dcNoneCard}>Loading...</div></div>;
  }

  if (items.length === 0) {
    return (
      <div className={styles.dcSelector}>
        <div className={styles.dcNoneCard}>
          <Icon d={IC.location} size={14}/>
          <span>No DC Assigned</span>
        </div>
      </div>
    );
  }

  const current = items[Math.min(selectedIdx, items.length - 1)];

  return (
    <div className={styles.dcSelector}>
      <button type="button" className={styles.dcSelectorCard} onClick={() => setOpen(o => !o)}>
        <span className={styles.dcThumb} style={{ background: DC_THUMB_GRADS[selectedIdx % DC_THUMB_GRADS.length] }} aria-hidden="true"/>
        <span className={styles.dcSelectorBody}>
          <span className={styles.dcCode}>{current.code}</span>
          {current.place && <span className={styles.dcPlace}>{current.place}</span>}
        </span>
        {items.length > 1 && (
          <span className={`${styles.dcChevron} ${open ? styles.dcChevronOpen : ''}`}><Icon d={IC.chevDown} size={12}/></span>
        )}
      </button>
      {open && items.length > 1 && (
        <div className={styles.dcDropdown}>
          {items.map((dc, i) => (
            <button
              key={dc.raw + i}
              type="button"
              className={`${styles.dcDropdownItem} ${i === selectedIdx ? styles.dcDropdownItemActive : ''}`}
              onClick={() => { onSelect(i); setOpen(false); }}
            >
              <span className={styles.dcThumb} style={{ background: DC_THUMB_GRADS[i % DC_THUMB_GRADS.length] }} aria-hidden="true"/>
              <span className={styles.dcSelectorBody}>
                <span className={styles.dcCode}>{dc.code}</span>
                {dc.place && <span className={styles.dcPlace}>{dc.place}</span>}
              </span>
            </button>
          ))}
        </div>
      )}
    </div>
  );
};

interface ISidebarProps {
  dcItems         : IDataCenterAssignment[];
  dcLoading       : boolean;
  dcSelectedIdx   : number;
  onDcSelect      : (idx:number)=>void;
  navItems        : INavItemConfig[];
  quickLinks      : IQuickLinkConfig[];
  activeKey       : string;
  navListLoaded   : boolean;
  onNavClick      : (k:string, u:string)=>void;
  onQuickLinkClick: (url:string, label:string)=>void;
  onUnconfigured  : ()=>void;
  onShareFeedback : ()=>void;
}

// A nav item with children renders as a group (no navigation of its own — clicking it toggles
// a flyout instead) rather than a clickable leaf. Leaf items are untouched: same
// onNavClick(key, url) call as before, same active-state styling.
const SidebarNavItem = ({
  item, activeKey, depth = 0, onNavClick,
}: { item: INavItemConfig; activeKey: string; depth?: number; onNavClick: (k:string, u:string)=>void }) => {
  const hasChildren = !!(item.children && item.children.length > 0);
  const isActive = item.key === activeKey;
  const badge    = NAV_BADGES[item.key];

  if (!hasChildren) {
    return (
      <li>
        <button className={`${styles.navItem} ${isActive ? styles.navActive : ''}`}
          aria-current={isActive ? 'page' : undefined}
          onClick={() => onNavClick(item.key, item.url)}>
          {isActive && <span className={styles.activeBar} aria-hidden="true"/>}
          {(depth === 0 || item.icon) && <span className={styles.navIcon} aria-hidden="true"><NavIconGlyph item={item}/></span>}
          <span className={styles.navLabel}>{item.label}</span>
          {badge && <span className={styles.navBadge}>{badge}</span>}
        </button>
      </li>
    );
  }

  return <SidebarMegaMenu item={item} activeKey={activeKey} depth={depth} onNavClick={onNavClick} />;
};

// ── Sidebar mega menu ─────────────────────────────────────────────────────────
// A top-level group (e.g. "QHSE") with several SubParent categories opens one wide panel with
// each SubParent as its own column, every link visible at once — replacing the old nested
// flyout-within-flyout (click QHSE, then click Audits, only then see its links).
interface IMegaColumn { label: string; items: INavItemConfig[]; }

const buildMegaColumns = (item: INavItemConfig): IMegaColumn[] => {
  const children = item.children || [];
  const subGroups = children.filter(c => c.children && c.children.length > 0);
  const directChildren = children.filter(c => !(c.children && c.children.length > 0));
  const columns: IMegaColumn[] = subGroups.map(sg => ({ label: sg.label, items: sg.children || [] }));
  if (directChildren.length > 0) {
    // Only label this column when it sits alongside real SubParent columns — with no
    // subgroups at all it's the only column, so a header would just repeat the trigger's own label.
    columns.unshift({ label: subGroups.length > 0 ? 'General' : '', items: directChildren });
  }
  return columns;
};

// The panel is portaled straight to document.body and positioned with getBoundingClientRect,
// same reasoning as the old single-column flyout: the sidebar's overflow-y:auto would otherwise
// clip anything absolutely positioned outside its own bounds.
const SidebarMegaMenu = ({
  item, activeKey, depth, onNavClick,
}: { item: INavItemConfig; activeKey: string; depth: number; onNavClick: (k:string, u:string)=>void }) => {
  const triggerRef = React.useRef<HTMLDivElement>(null);
  const panelRef = React.useRef<HTMLDivElement>(null);
  const [open, setOpen] = React.useState(false);
  const [pos, setPos] = React.useState({ top: 0, left: 0 });
  const columns = React.useMemo(() => buildMegaColumns(item), [item]);

  const toggle = (): void => {
    if (!open) {
      const rect = triggerRef.current?.getBoundingClientRect();
      if (rect) setPos({ top: rect.top, left: rect.right + 2 });
    }
    setOpen(o => !o);
  };

  React.useEffect(() => {
    if (!open) return;
    const onDocMouseDown = (e: MouseEvent): void => {
      const target = e.target as Element;
      if (triggerRef.current?.contains(target)) return;
      if (target.closest && target.closest(`.${styles.megaPanel}`)) return;
      setOpen(false);
    };
    document.addEventListener('mousedown', onDocMouseDown);
    return () => document.removeEventListener('mousedown', onDocMouseDown);
  }, [open]);

  // Clamp both axes once the panel's real size is known — being several columns wide, it can
  // now run off the right edge of the screen too, not just the bottom.
  React.useLayoutEffect(() => {
    if (!open) return;
    const el = panelRef.current;
    if (!el) return;
    const topClearance = 56; // clears the App Customizer nav bar
    const margin = 8;
    const rect = el.getBoundingClientRect();
    const maxTop  = window.innerHeight - rect.height - margin;
    const maxLeft = window.innerWidth  - rect.width  - margin;
    setPos(p => ({
      top : Math.max(topClearance, Math.min(p.top, maxTop)),
      left: Math.max(margin, Math.min(p.left, maxLeft)),
    }));
  }, [open, columns]);

  // Selecting any link anywhere in the panel closes it.
  const handleColumnNavClick = (k: string, u: string): void => {
    setOpen(false);
    onNavClick(k, u);
  };

  return (
    <li className={styles.navGroup}>
      <div
        ref={triggerRef}
        className={`${styles.navItem} ${open ? styles.navGroupTriggerOpen : ''}`}
        onClick={toggle}
        role="button"
        tabIndex={0}
      >
        {(depth === 0 || item.icon) && <span className={styles.navIcon} aria-hidden="true"><NavIconGlyph item={item}/></span>}
        <span className={styles.navLabel}>{item.label}</span>
        <span className={`${styles.navGroupChevron} ${open ? styles.navGroupChevronOpen : ''}`} aria-hidden="true"><Icon d={IC.chevron} size={11}/></span>
      </div>
      {open && ReactDOM.createPortal(
        <div ref={panelRef} className={styles.megaPanel} role="menu" style={{ top: pos.top, left: pos.left }}>
          {columns.map((col, i) => (
            <div key={col.label + i} className={styles.megaCol}>
              {col.label && <p className={styles.megaColTitle}>{col.label}</p>}
              <ul className={styles.megaColList}>
                {col.items.map((child, j) => (
                  <li key={child.key || `${child.label}-${j}`}>
                    <button
                      type="button"
                      className={`${styles.megaLink} ${child.key === activeKey ? styles.megaLinkActive : ''}`}
                      onClick={() => handleColumnNavClick(child.key, child.url)}
                    >
                      {child.label}
                    </button>
                  </li>
                ))}
              </ul>
            </div>
          ))}
        </div>,
        document.body
      )}
    </li>
  );
};

const Sidebar = ({ dcItems, dcLoading, dcSelectedIdx, onDcSelect, navItems, quickLinks, activeKey, navListLoaded, onNavClick, onQuickLinkClick, onUnconfigured, onShareFeedback }: ISidebarProps) => {
  // Sidebar nav is purely list-driven now — no hardcoded fallback items, even once loaded.
  const nav = navItems;
  const qls = quickLinks.length > 0 ? quickLinks : (navListLoaded ? DEFAULT_QUICK_LINKS : []);
  return (
    <aside className={styles.sidebar}>
      <DataCenterSelector items={dcItems} loading={dcLoading} selectedIdx={dcSelectedIdx} onSelect={onDcSelect} />
      <ul className={styles.navList} role="list">
        {nav.map(item => (
          <SidebarNavItem key={item.key} item={item} activeKey={activeKey} onNavClick={onNavClick} />
        ))}
      </ul>
      <div className={styles.quickLinks}>
        <p className={styles.quickLinksHeading}>Quick Links</p>
        <ul role="list">
          {qls.map((ql,i) => (
            <li key={i} className={styles.quickLinkItem}>
              <span className={styles.qlBullet} aria-hidden="true"/>
              <button className={styles.qlBtn} onClick={() => onQuickLinkClick(ql.url || '', ql.label)}>
                {ql.label}
              </button>
            </li>
          ))}
        </ul>
      </div>
      <div className={styles.feedbackBox}>
        <p className={styles.fbTitle}>Feedback Box</p>
        <p className={styles.fbDesc}>We value your feedback! Share your ideas, suggestions or concerns with the NexOps leadership team.</p>
        <button className={styles.fbCta} onClick={onShareFeedback}>
          Share Feedback
        </button>
      </div>
    </aside>
  );
};

// ── Hero ───────────────────────────────────────────────────────────────────
interface IHeroProps {
  heroTitle:string; heroSubtitle:string; heroBtn1Label:string; heroBtn1Url:string; heroBtn2Label:string;
  exploreSitesUrl:string; dcApproverInfo:IDcApproverInfo; onUnconfigured:()=>void; onSubmitContent:()=>void;
  isContentAuthor:boolean;
}

const HeroBanner = ({ heroTitle, heroSubtitle, heroBtn1Label, heroBtn1Url, heroBtn2Label, exploreSitesUrl, dcApproverInfo, onUnconfigured, onSubmitContent, isContentAuthor }: IHeroProps) => (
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
        {(dcApproverInfo.manager || dcApproverInfo.functionalHead) && (
          <div className={styles.heroApproverRow}>
            {dcApproverInfo.manager && (
              <span>
                Manager: <strong>{dcApproverInfo.manager}{dcApproverInfo.managerDesignation ? ` (${dcApproverInfo.managerDesignation})` : ''}</strong>
              </span>
            )}
            {dcApproverInfo.functionalHead && (
              <span>
                Functional Head: <strong>{dcApproverInfo.functionalHead}{dcApproverInfo.functionalHeadDesignation ? ` (${dcApproverInfo.functionalHeadDesignation})` : ''}</strong>
              </span>
            )}
          </div>
        )}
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
          {isContentAuthor && (
            <button className={`${styles.heroBtn} ${styles.heroBtnOutline}`} onClick={onSubmitContent}>
              Submit Content
            </button>
          )}
        </div>
      </div>
    </div>
  </div>
);

// ── Announcements Panel — live SP only, no fallback ────────────────────────
const ANN_ICONS_MAP: Record<string,string> = { event:IC.bell, update:IC.action, policy:IC.portal };

const AnnouncementsPanel = ({ context, selectedDataCenter, onViewAll }: { context:WebPartContext; selectedDataCenter:string; onViewAll:()=>void }) => {
  const [items, setItems]     = React.useState<IAnnouncementItem[]>([]);
  const [loading, setLoading] = React.useState(true);

  const loadAnnouncements = React.useCallback(() => {
    // Fetch a generous batch (not just the top 5) so filtering by DataCenter afterwards still
    // leaves enough recent matches to fill the panel, rather than filtering an already-truncated list.
    const url = getSiteUrl(context) + "/_api/web/lists/getbytitle('NexopsAnnouncements')/items?$select=Id,Title,NexopsTag,NexopsSubtitle,Created,DataCenter&$top=200";
    return fetchJsonSafe(context, url)
      .then((d) => {
        const rows = (extractListItemsFromResponse(d) as unknown as IAnnouncementItem[])
          .filter(a => matchesSelectedDataCenter(a.DataCenter, selectedDataCenter));
        // Created is SharePoint's own system timestamp (always populated, set at save time) —
        // more reliable than NexopsDate, which depends on someone filling it in correctly.
        rows.sort((a, b) => {
          const da = a.Created ? new Date(a.Created).getTime() : 0;
          const db = b.Created ? new Date(b.Created).getTime() : 0;
          return db - da;
        });
        setItems(rows.slice(0, 5));
        setLoading(false);
      })
      .catch(() => setLoading(false));
  }, [context, selectedDataCenter]);

  React.useEffect(() => {
    loadAnnouncements();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [selectedDataCenter]);

  return (
    <div className={styles.announcementsPanel}>
      <div className={styles.announcementsHeader}>
        <span className={styles.announcementsTitle}><Icon d={IC.bell} size={14}/> Announcements</span>
        <button className={styles.announcementsViewAll} onClick={onViewAll}>View All</button>
      </div>
      {loading ? (
        <p style={{fontSize:12,color:'rgba(255,255,255,0.5)',padding:'16px 0',textAlign:'center'}}>Loading...</p>
      ) : items.length === 0 ? (
        <p style={{fontSize:12,color:'rgba(255,255,255,0.5)',padding:'16px 0',textAlign:'center',fontStyle:'italic'}}>No announcements yet.</p>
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
              <span className={styles.announcementTime}>{a.Created ? relativeTime(a.Created) : ''}</span>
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
interface IKeyHighlightsProps {
  pue: number | null;
  uptimePct: number | null;
  activeCapacityPct: number | null;
  energyUsageGWh: number | null;
  loading: boolean;
}

const KeyHighlights = ({ pue, uptimePct, activeCapacityPct, energyUsageGWh, loading }: IKeyHighlightsProps) => {
  const fmt = (v: number | null, decimals: number): string => (loading ? '…' : v === null ? 'N/A' : v.toFixed(decimals));

  const items = [
    { value: fmt(pue, 2),               unit: '',     label: 'PUE Efficiency',  sub: 'Target: < 1.60'   },
    { value: fmt(uptimePct, 1),         unit: '%',    label: 'Uptime',          sub: 'Target: > 99.95%' },
    { value: fmt(activeCapacityPct, 1), unit: '%',    label: 'Active Capacity', sub: 'vs last month'    },
    { value: fmt(energyUsageGWh, 2),    unit: ' GWh', label: 'Energy Usage',    sub: 'vs last month'    },
    SAFETY_INDEX_HIGHLIGHT,
  ];

  return (
    <Card>
      <CardHeader title="Key Highlights"/>
      <div className={styles.hlRow}>
        {items.map((kh,i) => (
          <div key={i} className={styles.hlCard}>
            <p className={styles.hlValue}>{kh.value}<span className={styles.hlUnit}>{kh.unit}</span></p>
            <p className={styles.hlLabel}>{kh.label}</p>
            <p className={styles.hlCardSub}>{kh.sub}</p>
          </div>
        ))}
      </div>
    </Card>
  );
};

// ── NexOps News ────────────────────────────────────────────────────────────
const NexOpsNews = ({ context, selectedDataCenter, onViewAll }: { context:WebPartContext; selectedDataCenter:string; onViewAll:()=>void }) => {
  const [items, setItems]     = React.useState<INewsItem[]>([]);
  const [loading, setLoading] = React.useState(true);
  React.useEffect(() => {
    // Fetch a generous batch (not just the top 4) so filtering by DataCenter afterwards still
    // leaves enough recent matches to fill the panel, rather than filtering an already-truncated list.
    const url = getSiteUrl(context) + "/_api/web/lists/getbytitle('Site Pages')/items?$select=Id,Title,BannerImageUrl,FirstPublishedDate,FileRef,Description,DataCenter&$filter=PromotedState eq 2&$orderby=FirstPublishedDate desc&$top=50";
    fetchJson(context, url)
      .then((d:{value:INewsItem[]}) => {
        const filtered = (d.value||[]).filter(n => isNewsVisibleForDataCenter(n.DataCenter, selectedDataCenter));
        setItems(filtered.slice(0, 4));
        setLoading(false);
      })
      .catch(()=>setLoading(false));
  }, [context, selectedDataCenter]);

  const [featured, ...rest] = items;
  const THUMB_GRADS = ['linear-gradient(135deg,#0A1628,#1a2848)','linear-gradient(135deg,#0a1a10,#112010)','linear-gradient(135deg,#1a0a28,#22103a)'];

  return (
    <Card className={styles.colCard}>
      <CardHeader title="NexOps News" link="View All" onLinkClick={onViewAll}/>
      <div className={styles.newsCardBody}>
        {loading ? <p style={{fontSize:12,color:'#9194A5',padding:'16px 0',textAlign:'center'}}>Loading...</p>
         : items.length === 0 ? <p style={{fontSize:12,color:'#9194A5',padding:'16px 0',textAlign:'center',fontStyle:'italic'}}>No news articles yet.</p>
         : (
          <>
            {featured && (
              <a href={toAbsolutePageUrl(context, featured.FileRef)} className={styles.featuredNews} >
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
                <a key={n.Id} href={toAbsolutePageUrl(context, n.FileRef)} className={styles.newsSmall} >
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
      </div>
    </Card>
  );
};

// ── Operational Snapshot ───────────────────────────────────────────────────
// heroRowHeight is measured live from .heroRow (Hero + Announcements) by HomeDashboard —
// a static height can only ever match Announcements' *baseline* size; once there are enough
// items to grow past that, only a real measurement keeps the two bottoms lined up.
// This card sits inside .rightCol's .colPad, which adds 8px of top padding that .heroRow
// itself doesn't have — so the card must be 8px shorter than heroRowHeight, not equal to it,
// for its bottom edge to land on the same line as Announcements' bottom edge.
const OperationalSnapshot = ({ dashboardUrl, onUnconfigured, heroRowHeight }: { dashboardUrl:string; onUnconfigured:()=>void; heroRowHeight?:number }) => (
  <Card
    className={styles.snapCardOuter}
    style={heroRowHeight ? { height: Math.max(0, heroRowHeight - 7) } : undefined}
  >
    <div className={styles.snapHeader}>
      <h2 className={styles.cardTitle}>Operational Snapshot</h2>
      <button className={styles.snapDropdown} onClick={onUnconfigured}>All Sites <Icon d={IC.chevDown} size={13}/></button>
    </div>
    <div className={styles.snapGrid}>
      {OP_SNAPSHOT.map((s,i) => (
        <div key={i} className={styles.snapCard}>
          <div className={styles.snapCardIconRow}>
            <span style={{color:SNAP_ICON_COLOR[s.label]||'#646982',display:'flex'}}>
              <Icon d={i===0?IC.globe:i===1?IC.action:i===2?IC.tasks:IC.reports} size={14}/>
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
const UpcomingEvents = ({ context, selectedDataCenter, onViewCalendar }: { context:WebPartContext; selectedDataCenter:string; onViewCalendar:()=>void }) => {
  const [items, setItems]       = React.useState<IEventItem[]>([]);
  const [loading, setLoading]   = React.useState(true);

  const loadEvents = React.useCallback(() => {
    const now = new Date().toISOString();
    // Fetch a generous batch (not just the next 3) so filtering by DataCenter afterwards still
    // leaves enough upcoming matches to fill the panel, rather than filtering an already-truncated list.
    const url = getSiteUrl(context) + "/_api/web/lists/getbytitle('Events')/items?$select=Id,Title,EventDate,EndDate,Location,DataCenter&$filter=EventDate ge datetime'" + now + "'&$orderby=EventDate asc&$top=50";
    return fetchJson(context, url)
      .then((d:{value:IEventItem[]}) => {
        const filtered = (d.value||[]).filter(e => matchesSelectedDataCenter(e.DataCenter, selectedDataCenter));
        setItems(filtered.slice(0, 3));
        setLoading(false);
      })
      .catch(()=>setLoading(false));
  }, [context, selectedDataCenter]);

  React.useEffect(() => {
    loadEvents();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [selectedDataCenter]);

  return (
    <Card className={styles.eventsCardOffset}>
      <CardHeader title="Upcoming Events" />
      <div className={styles.eventsCardBody}>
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
      </div>
      <button className={styles.viewAllEventsBtn} onClick={onViewCalendar}>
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
const GlobalFootprint = ({ sitePins, loading, onUnconfigured }: { sitePins:ISitePin[]; loading:boolean; onUnconfigured:()=>void }) => {
  const fpRef = React.useRef<HTMLDivElement>(null);
  const [allSitesOpen, setAllSitesOpen] = React.useState(false);
  const scrollFp = (dir:'left'|'right') => {
    if (fpRef.current) fpRef.current.scrollBy({left:dir==='right'?200:-200,behavior:'smooth'});
  };

  // Same site data (and same operating/under-construction/future classification) as the Global Sites Overview map.
  // Cards always show Operational sites first, then Under Construction, then Future, in that order.
  const cards = sitePins
    .filter(p => p.category !== 'excluded')
    .slice()
    .sort((a, b) => FP_CATEGORY_ORDER[a.category] - FP_CATEGORY_ORDER[b.category])
    .map((p) => ({
      key   : p.key,
      city  : p.city || p.dcName,
      country: p.country,
      dcName: p.dcName,
      status: FP_STATUS_LABEL[p.category],
      type  : FP_TYPE_BY_CATEGORY[p.category],
      bg    : FP_CATEGORY_BG[FP_TYPE_BY_CATEGORY[p.category]] || FP_CATEGORY_BG.op,
    }));

  return (
    <div className={styles.fpSection}>
      <div className={styles.fpSectionLeft}>
        <h2 className={styles.fpSectionTitle}>Explore Our Global Footprint</h2>
        <p className={styles.fpSectionSub}>Operational, under construction, and future sites across the globe.</p>
        <button className={styles.fpViewAllBtn} onClick={()=>setAllSitesOpen(true)}>View All Sites</button>
      </div>
      <button className={styles.fpCarouselBtn} aria-label="Previous" onClick={()=>scrollFp('left')}><Icon d={IC.arrowL} size={16}/></button>
      <div className={styles.fpSectionCards} ref={fpRef}>
        {loading ? (
          <p style={{fontSize:12,color:'rgba(255,255,255,0.6)',padding:'16px 0'}}>Loading...</p>
        ) : cards.length === 0 ? (
          <p style={{fontSize:12,color:'rgba(255,255,255,0.6)',padding:'16px 0',fontStyle:'italic'}}>No sites yet.</p>
        ) : (
          cards.map((c) => (
            <div key={c.key} className={styles.fpSiteCard} style={{background:c.bg}} onClick={onUnconfigured}>
              <FpWatermark type={c.type} />
              <span className={`${styles.fpStatusBadge} ${(styles as Record<string,string>)[FP_STATUS_CLASS[c.type]]}`}>{c.status}</span>
              <div className={styles.fpCardContent}>
                <p className={styles.fpCity}>{c.city}, <span className={styles.fpCountry}>{c.country}</span></p>
                <p className={styles.fpDcName}>{c.dcName}</p>
              </div>
            </div>
          ))
        )}
      </div>
      <button className={styles.fpCarouselBtn} aria-label="Next" onClick={()=>scrollFp('right')}><Icon d={IC.arrowR} size={16}/></button>
      <SimpleListModal
        open={allSitesOpen}
        onClose={()=>setAllSitesOpen(false)}
        title="All Sites"
        subtitle={`${cards.length} data center${cards.length === 1 ? '' : 's'}`}
        maxWidth={900}
      >
        {cards.length === 0 ? (
          <p style={MODAL_EMPTY_TEXT}>No sites yet.</p>
        ) : (
          <div style={{background:'#22294F',borderRadius:12,padding:16,display:'grid',gridTemplateColumns:'repeat(auto-fill,minmax(170px,1fr))',gap:12}}>
            {cards.map((c) => (
              <div key={c.key} className={styles.fpSiteCard} style={{background:c.bg}} onClick={onUnconfigured}>
                <FpWatermark type={c.type} />
                <span className={`${styles.fpStatusBadge} ${(styles as Record<string,string>)[FP_STATUS_CLASS[c.type]]}`}>{c.status}</span>
                <div className={styles.fpCardContent}>
                  <p className={styles.fpCity}>{c.city}, <span className={styles.fpCountry}>{c.country}</span></p>
                  <p className={styles.fpDcName}>{c.dcName}</p>
                </div>
              </div>
            ))}
          </div>
        )}
      </SimpleListModal>
    </div>
  );
};

// ── Home Dashboard (Overview mockup) ─────────────────────────────────────────
interface IHomeDashboardProps {
  context          : WebPartContext;
  selectedDataCenter: string;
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
  keyHighlights    : IKeyHighlightsProps;
  dcApproverInfo   : IDcApproverInfo;
  onViewMap        : () => void;
  onUnconfigured   : () => void;
  onSubmitContent  : () => void;
  isContentAuthor  : boolean;
}

const HomeDashboard = ({
  context, selectedDataCenter, heroTitle, heroSubtitle, heroBtn1Label, heroBtn1Url, heroBtn2Label,
  exploreSitesUrl, requestPortalUrl, dashboardUrl, viewAllNewsUrl, viewAllEventsUrl,
  sitePins, countryMapData, globalStats, mapLoading, keyHighlights, dcApproverInfo, onViewMap, onUnconfigured,
  onSubmitContent, isContentAuthor,
}: IHomeDashboardProps) => {
  // Measures .heroRow's real rendered height (Hero + Announcements, which already stretch to
  // match each other) so Operational Snapshot can match it exactly — see that component.
  const heroRowRef = React.useRef<HTMLDivElement>(null);
  const [heroRowHeight, setHeroRowHeight] = React.useState<number | undefined>(undefined);

  React.useEffect(() => {
    const el = heroRowRef.current;
    if (!el) return;
    const update = (): void => setHeroRowHeight(el.getBoundingClientRect().height);
    update();
    // Web fonts finishing load after first paint can reflow (and change the height of) the
    // hero title/subtitle text — re-measure once that settles so the very first render isn't
    // left with a stale, too-small height.
    if (document.fonts && document.fonts.ready) {
      document.fonts.ready.then(update).catch(() => undefined);
    }
    const ro = new ResizeObserver(update);
    ro.observe(el);
    return () => ro.disconnect();
  }, []);

  // "View All" / "View Calendar" now open an in-page modal with the full list, instead of an
  // external URL or the generic under-construction placeholder.
  const [announcementsModalOpen, setAnnouncementsModalOpen] = React.useState(false);
  const [newsModalOpen, setNewsModalOpen]                   = React.useState(false);
  const [eventsModalOpen, setEventsModalOpen]               = React.useState(false);

  return (
    <>
      <div className={styles.colsRow}>
        <div className={styles.leftMidWrapper}>
          <div className={styles.heroRow} ref={heroRowRef}>
            <HeroBanner
              heroTitle={heroTitle} heroSubtitle={heroSubtitle}
              heroBtn1Label={heroBtn1Label} heroBtn1Url={heroBtn1Url}
              heroBtn2Label={heroBtn2Label} exploreSitesUrl={exploreSitesUrl}
              dcApproverInfo={dcApproverInfo}
              onUnconfigured={onUnconfigured}
              onSubmitContent={onSubmitContent}
              isContentAuthor={isContentAuthor}
            />
            <AnnouncementsPanel context={context} selectedDataCenter={selectedDataCenter} onViewAll={()=>setAnnouncementsModalOpen(true)} />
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
                <KeyHighlights {...keyHighlights} />
              </div>
            </div>
            <div className={styles.midCol}>
              <div className={styles.colPad}>
                <NexOpsNews context={context} selectedDataCenter={selectedDataCenter} onViewAll={()=>setNewsModalOpen(true)} />
              </div>
            </div>
          </div>
        </div>
        <div className={styles.rightCol}>
          <div className={styles.colPad}>
            <OperationalSnapshot dashboardUrl={dashboardUrl} onUnconfigured={onUnconfigured} heroRowHeight={heroRowHeight} />
            <UpcomingEvents context={context} selectedDataCenter={selectedDataCenter} onViewCalendar={()=>setEventsModalOpen(true)} />
            <RequestPortal requestPortalUrl={requestPortalUrl} onUnconfigured={onUnconfigured} />
          </div>
        </div>
      </div>
      <GlobalFootprint sitePins={sitePins} loading={mapLoading} onUnconfigured={onUnconfigured} />
      <AnnouncementsAllModal open={announcementsModalOpen} onClose={()=>setAnnouncementsModalOpen(false)} context={context} selectedDataCenter={selectedDataCenter} />
      <NewsAllModal open={newsModalOpen} onClose={()=>setNewsModalOpen(false)} context={context} selectedDataCenter={selectedDataCenter} />
      <EventsAllModal open={eventsModalOpen} onClose={()=>setEventsModalOpen(false)} context={context} selectedDataCenter={selectedDataCenter} />
    </>
  );
};

// ══════════════════════════════════════════════════════════════════════════
// ROOT
// ══════════════════════════════════════════════════════════════════════════
const NexopsLanding: React.FC<INexopsLandingProps> = (props) => {
  const { context, navItems, quickLinks, listNavItems, listQuickLinks, navListLoaded, navigationListSiteUrl,
    dataCenterPortfolioSiteUrl, requestPortalUrl, heroTitle, heroSubtitle,
    heroBtn1Label, heroBtn1Url, heroBtn2Label, exploreSitesUrl,
    dashboardUrl, viewMapUrl, viewAllNewsUrl, viewAllEventsUrl } = props;

  const [activeKey, setActiveKey]       = React.useState('home');
  const [viewMode, setViewMode]         = React.useState<ViewMode>('home');
  const [contentUrl, setContentUrl]     = React.useState<string | null>(null);
  const [pageLabel, setPageLabel]       = React.useState('');
  const [mapOpen, setMapOpen]           = React.useState(false);
  const [ucOpen, setUcOpen]             = React.useState(false);
  const [feedbackModalOpen, setFeedbackModalOpen] = React.useState(false);
  const [mapData, setMapData]           = React.useState<IDcPortfolioMapData>({
    items: [], allItems: [], sitePins: [], cityPins: [], countryMapData: [],
    globalStats: { operating: 0, construction: 0, future: 0, countries: 0 },
  });
  const [mapLoading, setMapLoading]     = React.useState(true);
  const [sustainability, setSustainability] = React.useState<ISustainabilityHighlights>({
    activeCapacityPct: null, energyUsageGWh: null,
  });
  const [sustainabilityLoading, setSustainabilityLoading] = React.useState(true);
  const [liveNavItems, setLiveNavItems] = React.useState<INavItemConfig[]>([]);
  const [liveQuickLinks, setLiveQuickLinks] = React.useState<IQuickLinkConfig[]>([]);
  const [liveNavListLoaded, setLiveNavListLoaded] = React.useState(false);
  const [dcItems, setDcItems]           = React.useState<IDataCenterAssignment[]>([]);
  const [dcLoading, setDcLoading]       = React.useState(true);
  const [dcSelectedIdx, setDcSelectedIdx] = React.useState(0);

  // Fetch the signed-in user's assigned Data Centers once — shared by the sidebar's
  // DataCenterSelector and by content panels (Announcements, and later News/Events) that
  // filter by whichever DC is currently selected.
  React.useEffect(() => {
    if (!context?.pageContext?.web?.absoluteUrl) return;
    fetchUserDataCenters(context)
      .then(list => { setDcItems(list); setDcLoading(false); })
      .catch(() => setDcLoading(false));
  }, [context]);

  const selectedDataCenter = dcItems[Math.min(dcSelectedIdx, dcItems.length - 1)]?.code || '';

  const [dcApproverInfo, setDcApproverInfo] = React.useState<IDcApproverInfo>({ manager: '', functionalHead: '', managerDesignation: '', functionalHeadDesignation: '' });

  // Look up the Manager (ApproverList's ProcessOwner) and Functional Head for whichever DC is
  // currently selected in the sidebar — ApproverList lives on the webpart's own host site.
  React.useEffect(() => {
    if (!context?.pageContext?.web?.absoluteUrl || !selectedDataCenter) {
      setDcApproverInfo({ manager: '', functionalHead: '', managerDesignation: '', functionalHeadDesignation: '' });
      return;
    }
    fetchDcApproverInfo(context, undefined, selectedDataCenter)
      .then(setDcApproverInfo)
      .catch(() => setDcApproverInfo({ manager: '', functionalHead: '', managerDesignation: '', functionalHeadDesignation: '' }));
  }, [context, selectedDataCenter]);

  // Submit Content (hero button) is only shown to members of the NexopsAuthor group — the same
  // group Content Hub itself already gates on, so a non-member never sees an entry point to a
  // page that would render empty for them.
  const [isContentAuthor, setIsContentAuthor] = React.useState(false);
  React.useEffect(() => {
    if (!context?.pageContext?.web?.absoluteUrl) return;
    checkIsGroupMember(context, AUTHOR_GROUP_NAME)
      .then(setIsContentAuthor)
      .catch(() => setIsContentAuthor(false));
  }, [context]);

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

  // Fetch the Operations Sustainability Tracker (same LISTSHUB site as Data Center Portfolio,
  // for now), scoped to the signed-in user's selected DC — feeds Key Highlights' Active
  // Capacity and Energy Usage tiles. Re-runs whenever the DC selector changes.
  React.useEffect(() => {
    if (!context?.pageContext?.web?.absoluteUrl) return;
    setSustainabilityLoading(true);
    fetchSustainabilityHighlights(context, dataCenterPortfolioSiteUrl, selectedDataCenter)
      .then(data => {
        setSustainability(data);
        setSustainabilityLoading(false);
      })
      .catch(() => setSustainabilityLoading(false));
  }, [context, dataCenterPortfolioSiteUrl, selectedDataCenter]);

  const keyHighlights: IKeyHighlightsProps = React.useMemo(() => {
    const { pue, uptimePct } = computeKeyHighlightStats(mapData.allItems, selectedDataCenter);
    return {
      pue,
      uptimePct,
      activeCapacityPct: sustainability.activeCapacityPct,
      energyUsageGWh: sustainability.energyUsageGWh,
      loading: mapLoading || sustainabilityLoading,
    };
  }, [mapData.allItems, sustainability, mapLoading, sustainabilityLoading, selectedDataCenter]);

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

  // "News & Updates" no longer has its own sidebar entry — Submit Content in the hero banner
  // is now the only way in, so drop it here regardless of which source (list/live/config
  // fallback) it came from.
  const effectiveNavItems   = (listNavItems.length   > 0 ? listNavItems
    : liveNavItems.length   > 0 ? liveNavItems   : navItems).filter(n => n.key !== 'news');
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

    if (key === 'news') {
      setViewMode('news');
      setContentUrl(null);
      return;
    }

    if (!targetUrl || targetUrl === '#' || isDummyUrl(targetUrl)) {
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

  const handleQuickLinkClick = (url: string, label: string): void => {
    const targetUrl = (url || '').trim();
    setActiveKey('');

    if (label.trim().toLowerCase() === 'organization chart') {
      setPageLabel(label);
      setViewMode('org-chart');
      setContentUrl(null);
      return;
    }

    if (!targetUrl || targetUrl === '#' || isDummyUrl(targetUrl)) {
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
        <Sidebar dcItems={dcItems} dcLoading={dcLoading} dcSelectedIdx={dcSelectedIdx} onDcSelect={setDcSelectedIdx}
          navItems={effectiveNavItems} quickLinks={effectiveQuickLinks} activeKey={activeKey}
          navListLoaded={effectiveNavListLoaded}
          onNavClick={handleNavClick} onQuickLinkClick={handleQuickLinkClick} onUnconfigured={uc}
          onShareFeedback={()=>setFeedbackModalOpen(true)}/>
        <div className={styles.mainArea}>
          <ContentRouter
            viewMode={viewMode}
            contentUrl={contentUrl}
            pageLabel={pageLabel}
            onBackHome={goHome}
            homeContent={
              <HomeDashboard
                context={context}
                selectedDataCenter={selectedDataCenter}
                heroTitle={heroTitle} heroSubtitle={heroSubtitle}
                heroBtn1Label={heroBtn1Label} heroBtn1Url={heroBtn1Url}
                heroBtn2Label={heroBtn2Label} exploreSitesUrl={exploreSitesUrl}
                requestPortalUrl={requestPortalUrl} dashboardUrl={dashboardUrl}
                viewAllNewsUrl={viewAllNewsUrl} viewAllEventsUrl={viewAllEventsUrl}
                sitePins={mapData.sitePins}
                countryMapData={mapData.countryMapData}
                globalStats={mapData.globalStats}
                mapLoading={mapLoading}
                keyHighlights={keyHighlights}
                dcApproverInfo={dcApproverInfo}
                onViewMap={handleViewMap} onUnconfigured={uc}
                onSubmitContent={()=>handleNavClick('news', '')}
                isContentAuthor={isContentAuthor}
              />
            }
            orgChartContent={<OrgChartView context={context} onBack={goHome} />}
            newsContent={<NewsUpdatesView context={context} selectedDataCenter={selectedDataCenter} onBack={goHome} />}
          />
        </div>
      </div>
      <MapModal
        open={mapOpen}
        onClose={() => setMapOpen(false)}
        sitePins={mapData.sitePins}
        countryMapData={mapData.countryMapData}
        globalStats={mapData.globalStats}
      />
      <UnderConstructionModal open={ucOpen} onClose={()=>setUcOpen(false)}/>
      <FeedbackModal open={feedbackModalOpen} onClose={()=>setFeedbackModalOpen(false)} context={context}/>
    </div>
  );
};

export default NexopsLanding;
