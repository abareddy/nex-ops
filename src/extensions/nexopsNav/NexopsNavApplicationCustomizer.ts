import { Log } from '@microsoft/sp-core-library';
import {
  BaseApplicationCustomizer,
  PlaceholderContent,
  PlaceholderName
} from '@microsoft/sp-application-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

import * as strings from 'NexopsNavApplicationCustomizerStrings';

const LOG_SOURCE: string = 'NexopsNavApplicationCustomizer';

// Members of this SharePoint group only see the "Khazna Home" button (the link back to Site A) —
// everyone else's nav bar renders without it.
const UWS_USER_GROUP_NAME = 'UWS_User';

export interface INexopsNavApplicationCustomizerProperties {
  listName: string;
}

interface INavListItem {
  Title: string;
  Order0: number;
  Parent: string | null;
  SubParent?: string | null;
  SubSubParent?: string | null;
  Link: { Url: string; Description: string } | null;
}

/** A named bucket of nav links being accumulated while grouping — tracks the lowest Order0
 * seen so far so the resulting group node sorts into the same position its earliest child had. */
interface INavBucket {
  children: INavLink[];
  minOrder: number;
}

interface INavLink {
  label: string;
  url: string;
  children: INavLink[];
  order: number;
}

interface IHomeButton {
  label: string;
  url: string;
}

interface IUserProfile {
  displayName: string;
  pictureUrl: string;
  email: string;
}

type NotificationType = 'announcement' | 'event' | 'news';

interface INotificationItem {
  /** Composite id (e.g. "announcement-12") — unique across all three sources, persisted in
   * BellNotificationState.SeenKeys once cleared so it never reappears for this user. */
  key: string;
  type: NotificationType;
  title: string;
  subtitle: string;
  timestamp: string;
  /** Only News notifications are clickable — they're real pages; Announcements/Events are
   * plain list items with nothing of their own to navigate to. */
  url?: string;
}

interface IAnnouncementListItem { Id: number; Title: string; NexopsSubtitle?: string; NexopsTag?: string; Created?: string; DataCenter?: string; }
interface IEventListItem       { Id: number; Title: string; EventDate: string; Location?: string; DataCenter?: string; }
interface INewsListItem        { Id: number; Title: string; Description?: string; FirstPublishedDate?: string; FileRef: string; DataCenter?: string; }

const NOTIFICATION_TYPE_LABEL: Record<NotificationType, string> = {
  announcement: 'Announcement',
  event: 'Event',
  news: 'News',
};

export default class NexopsNavApplicationCustomizer
  extends BaseApplicationCustomizer<INexopsNavApplicationCustomizerProperties> {

  private _topPlaceholder: PlaceholderContent | undefined;
  private _userProfile: IUserProfile | null = null;
  private _contentOverlayEl: HTMLDivElement | undefined;
  /** Notifications currently rendered in the bell dropdown — kept so "Clear All" knows exactly
   * which keys to persist as seen without re-fetching. */
  private _visibleNotifications: INotificationItem[] = [];

  public async onInit(): Promise<void> {
    Log.info(LOG_SOURCE, `Initialized ${strings.Title}`);

    if (this._isEmbeddedInIframe()) {
      Log.info(LOG_SOURCE, 'Page is embedded in an iframe — skipping nav bar render.');
      return Promise.resolve();
    }

    this.context.placeholderProvider.changedEvent.add(this, this._renderNavBar);
    await this._fetchUserProfile();
    await this._renderNavBar();
    return Promise.resolve();
  }

  // ─── Detect same-site pages loaded inside the NexOps content frame ───────

  private _isEmbeddedInIframe(): boolean {
    try {
      return window.self !== window.top;
    } catch (e) {
      // Cross-origin access to window.top throws — that only happens when framed.
      return true;
    }
  }

  // ─── Fetch user profile ───────────────────────────────────────────────────

  private async _fetchUserProfile(): Promise<void> {
    try {
      const response: SPHttpClientResponse = await this.context.spHttpClient.get(
        `${this.context.pageContext.web.absoluteUrl}/_api/SP.UserProfiles.PeopleManager/GetMyProperties?$select=DisplayName,PictureUrl,Email`,
        SPHttpClient.configurations.v1
      );
      if (response.ok) {
        const data = await response.json();
        this._userProfile = {
          displayName: data.DisplayName || this.context.pageContext.user.displayName || '',
          pictureUrl: data.PictureUrl || '',
          email: data.Email || this.context.pageContext.user.email || ''
        };
      }
    } catch (e) {
      Log.error(LOG_SOURCE, e as Error);
      this._userProfile = {
        displayName: this.context.pageContext.user.displayName || '',
        pictureUrl: '',
        email: this.context.pageContext.user.email || ''
      };
    }
  }

  // ─── Data Center (shown in the user info sub-line instead of the site title) ─────────────

  private _getUserIdentity(): string {
    return (this._userProfile?.email || this.context.pageContext.user.email || this.context.pageContext.user.loginName || '').toLowerCase();
  }

  private async _checkIsGroupMember(groupName: string): Promise<boolean> {
    try {
      const response: SPHttpClientResponse = await this.context.spHttpClient.get(
        `${this.context.pageContext.web.absoluteUrl}/_api/web/currentuser/groups?$select=Title`,
        SPHttpClient.configurations.v1
      );
      if (!response.ok) return false;
      const data = await response.json();
      const groups: { Title: string }[] = data.value || [];
      return groups.some(g => g.Title === groupName);
    } catch (e) {
      Log.error(LOG_SOURCE, e as Error);
      return false;
    }
  }

  /** First Data Center code (e.g. "AUH01") the signed-in user is assigned to, sourced from the
   * same "DataCenter" list / MultiChoice field the NexOps landing page's DC selector reads —
   * just the first assignment, since the nav bar only has room for one line. */
  private async _fetchUserDataCenterCode(): Promise<string> {
    try {
      const response: SPHttpClientResponse = await this.context.spHttpClient.get(
        `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('DataCenter')/items?$select=DataCenter,NexopsUser/Title,NexopsUser/EMail&$expand=NexopsUser&$top=200`,
        SPHttpClient.configurations.v1
      );
      if (!response.ok) return '';
      const data = await response.json();
      const rows: { DataCenter?: unknown; NexopsUser?: { EMail?: string } }[] = data.value || [];
      const myEmail = this._getUserIdentity();
      const mine = rows.filter(r => (r.NexopsUser?.EMail || '').toLowerCase() === myEmail);
      if (mine.length === 0) return '';

      const raw = mine[0].DataCenter;
      const values = Array.isArray(raw)
        ? raw as string[]
        : (raw && typeof raw === 'object' && Array.isArray((raw as { results?: unknown[] }).results))
          ? (raw as { results: string[] }).results
          : (typeof raw === 'string' && raw) ? [raw] : [];
      if (values.length === 0) return '';

      const dashIdx = values[0].indexOf('-');
      return (dashIdx > -1 ? values[0].slice(0, dashIdx) : values[0]).trim();
    } catch (e) {
      Log.error(LOG_SOURCE, e as Error);
      return '';
    }
  }

  // ─── Bell notifications — Announcements / Events / News ─────────────────

  private _relativeTime(iso: string): string {
    if (!iso) return '';
    const then = new Date(iso).getTime();
    if (isNaN(then)) return '';
    const diffMin = Math.round((Date.now() - then) / 60000);
    if (Math.abs(diffMin) <= 1) return 'Just now';
    if (Math.abs(diffMin) < 60) return Math.abs(diffMin) + 'm' + (diffMin < 0 ? ' from now' : ' ago');
    const h = Math.floor(Math.abs(diffMin) / 60);
    if (h < 24) return h + 'h' + (diffMin < 0 ? ' from now' : ' ago');
    return Math.floor(h / 24) + 'd' + (diffMin < 0 ? ' from now' : ' ago');
  }

  /** Same "blank Data Center = visible to all" rule as the landing page for Announcements and
   * Events; News is stricter — a page with no Data Center assigned stays hidden until an
   * author assigns one via the landing page's Content Hub. */
  private _matchesDc(itemDc: string | undefined, dcCode: string, requireAssigned: boolean): boolean {
    if (requireAssigned && !itemDc) return false;
    if (!dcCode) return !requireAssigned || !!itemDc;
    if (!itemDc) return true;
    return itemDc === dcCode;
  }

  private async _fetchNotifications(dcCode: string): Promise<INotificationItem[]> {
    const siteUrl = this.context.pageContext.web.absoluteUrl;
    const annUrl = `${siteUrl}/_api/web/lists/getbytitle('NexopsAnnouncements')/items?$select=Id,Title,NexopsSubtitle,NexopsTag,Created,DataCenter&$orderby=Created desc&$top=25`;
    const evtUrl = `${siteUrl}/_api/web/lists/getbytitle('Events')/items?$select=Id,Title,EventDate,Location,DataCenter&$orderby=EventDate desc&$top=25`;
    const newsUrl = `${siteUrl}/_api/web/lists/getbytitle('Site Pages')/items?$select=Id,Title,Description,FirstPublishedDate,FileRef,DataCenter&$filter=PromotedState eq 2&$orderby=FirstPublishedDate desc&$top=25`;

    const safeGet = async (url: string): Promise<{ value: unknown[] }> => {
      try {
        const res: SPHttpClientResponse = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
        if (!res.ok) return { value: [] };
        return await res.json();
      } catch (e) {
        Log.error(LOG_SOURCE, e as Error);
        return { value: [] };
      }
    };

    const [annData, evtData, newsData] = await Promise.all([safeGet(annUrl), safeGet(evtUrl), safeGet(newsUrl)]);

    const announcements: INotificationItem[] = ((annData.value || []) as IAnnouncementListItem[])
      .filter(a => this._matchesDc(a.DataCenter, dcCode, false))
      .slice(0, 5)
      .map(a => ({
        key: `announcement-${a.Id}`,
        type: 'announcement',
        title: a.Title,
        subtitle: a.NexopsSubtitle || '',
        timestamp: a.Created || '',
      }));

    const events: INotificationItem[] = ((evtData.value || []) as IEventListItem[])
      .filter(e => this._matchesDc(e.DataCenter, dcCode, false))
      .slice(0, 5)
      .map(e => ({
        key: `event-${e.Id}`,
        type: 'event',
        title: e.Title,
        subtitle: e.Location || '',
        timestamp: e.EventDate || '',
      }));

    const news: INotificationItem[] = ((newsData.value || []) as INewsListItem[])
      .filter(n => this._matchesDc(n.DataCenter, dcCode, true))
      .slice(0, 5)
      .map(n => ({
        key: `news-${n.Id}`,
        type: 'news',
        title: n.Title,
        subtitle: n.Description || '',
        timestamp: n.FirstPublishedDate || '',
        url: n.FileRef,
      }));

    return [...announcements, ...events, ...news];
  }

  // ─── Bell "seen" state — persisted per-user in the BellNotificationState list ────────────

  private async _fetchSeenKeys(identity: string): Promise<string[]> {
    if (!identity) return [];
    try {
      const url = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('BellNotificationState')/items` +
        `?$select=Id,Title,SeenKeys&$filter=Title eq '${identity.replace(/'/g, "''")}'&$top=1`;
      const res: SPHttpClientResponse = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (!res.ok) return [];
      const data = await res.json();
      const item = (data.value || [])[0];
      if (!item || !item.SeenKeys) return [];
      const parsed = JSON.parse(item.SeenKeys);
      return Array.isArray(parsed) ? parsed : [];
    } catch (e) {
      Log.error(LOG_SOURCE, e as Error);
      return [];
    }
  }

  /** Upserts the signed-in user's BellNotificationState row (one row per user, keyed by Title =
   * their email) so cleared notifications never resurface for them, on any device. */
  private async _persistSeenKeys(identity: string, keys: string[]): Promise<void> {
    if (!identity) return;
    const siteUrl = this.context.pageContext.web.absoluteUrl;
    const seenKeysJson = JSON.stringify(keys);

    try {
      const findUrl = `${siteUrl}/_api/web/lists/getbytitle('BellNotificationState')/items?$select=Id&$filter=Title eq '${identity.replace(/'/g, "''")}'&$top=1`;
      const findRes: SPHttpClientResponse = await this.context.spHttpClient.get(findUrl, SPHttpClient.configurations.v1);
      const findData = findRes.ok ? await findRes.json() : { value: [] };
      const existing = (findData.value || [])[0];

      if (existing) {
        await this.context.spHttpClient.post(
          `${siteUrl}/_api/web/lists/getbytitle('BellNotificationState')/items(${existing.Id})`,
          SPHttpClient.configurations.v1,
          {
            headers: {
              'Accept': 'application/json;odata=nometadata',
              'Content-Type': 'application/json;odata=nometadata',
              'odata-version': '',
              'IF-MATCH': '*',
              'X-HTTP-Method': 'MERGE',
            },
            body: JSON.stringify({ SeenKeys: seenKeysJson }),
          }
        );
      } else {
        await this.context.spHttpClient.post(
          `${siteUrl}/_api/web/lists/getbytitle('BellNotificationState')/items`,
          SPHttpClient.configurations.v1,
          {
            headers: {
              'Accept': 'application/json;odata=nometadata',
              'Content-Type': 'application/json;odata=nometadata',
              'odata-version': '',
            },
            body: JSON.stringify({ Title: identity, SeenKeys: seenKeysJson }),
          }
        );
      }
    } catch (e) {
      Log.error(LOG_SOURCE, e as Error);
    }
  }

  // ─── Fetch nav items from SP list ────────────────────────────────────────

  private async _fetchNavItems(): Promise<{ logoUrl: string; navLinks: INavLink[]; homeButton: IHomeButton | null }> {
    const listName = this.properties.listName || 'Header';
    let logoUrl = '';
    let homeButton: IHomeButton | null = null;
    const navLinks: INavLink[] = [];

    try {
      const response: SPHttpClientResponse = await this.context.spHttpClient.get(
        `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${listName}')/items?$select=Title,Order0,Parent,SubParent,SubSubParent,Link&$orderby=Order0 asc&$top=200`,
        SPHttpClient.configurations.v1
      );

      if (!response.ok) return { logoUrl, navLinks, homeButton };

      const data = await response.json();
      const allItems: INavListItem[] = data.value || [];

      // Home button (e.g. "Khazna Home" link back to Site A) — special Parent keyword,
      // pulled out first so it never gets treated as a regular nav item or dropdown group.
      const homeItem = allItems.filter(i => i.Parent === 'HomeButton')[0];
      if (homeItem) {
        homeButton = {
          label: homeItem.Title,
          url: homeItem.Link ? homeItem.Link.Url : '#'
        };
      }

      const items: INavListItem[] = allItems.filter(i => i.Parent !== 'HomeButton');

      // Logo
      const logoItem = items.filter(i => i.Parent === 'Logo')[0];
      if (logoItem && logoItem.Link) {
        logoUrl = logoItem.Link.Url;
      }

      // Standalone nav items (no parent)
      const standaloneItems = items.filter(i => !i.Parent || i.Parent === '');
      standaloneItems.forEach(item => {
        navLinks.push({
          label: item.Title,
          url: item.Link ? item.Link.Url : '#',
          children: [],
          order: item.Order0
        });
      });

      // Auto-group children by their Parent choice value. A child that also sets SubParent
      // gets folded into a nested group (labeled by SubParent) inside that dropdown; a child
      // that further sets SubSubParent gets folded one level deeper still, inside its
      // SubParent's own group. SubSubParent is only honored when SubParent is also set —
      // it has nowhere to nest into otherwise.
      const childItems = items.filter(i => i.Parent && i.Parent !== 'Logo' && i.Parent !== '');
      const groupMap: { [key: string]: INavBucket } = {};
      const subGroupMap: { [groupKey: string]: { [subKey: string]: INavBucket } } = {};
      const subSubGroupMap: { [groupKey: string]: { [subKey: string]: { [subSubKey: string]: INavBucket } } } = {};

      const touchBucket = (buckets: { [key: string]: INavBucket }, key: string, order: number): INavBucket => {
        if (!buckets[key]) buckets[key] = { children: [], minOrder: order };
        if (order < buckets[key].minOrder) buckets[key].minOrder = order;
        return buckets[key];
      };

      childItems.forEach(item => {
        const groupKey = item.Parent as string;
        touchBucket(groupMap, groupKey, item.Order0);

        const leaf: INavLink = {
          label: item.Title,
          url: item.Link ? item.Link.Url : '#',
          children: [],
          order: item.Order0
        };

        const subKey = item.SubParent;
        const subSubKey = subKey ? item.SubSubParent : null;

        if (subKey && subSubKey) {
          if (!subSubGroupMap[groupKey]) subSubGroupMap[groupKey] = {};
          if (!subSubGroupMap[groupKey][subKey]) subSubGroupMap[groupKey][subKey] = {};
          touchBucket(subSubGroupMap[groupKey][subKey], subSubKey, item.Order0).children.push(leaf);
        } else if (subKey) {
          if (!subGroupMap[groupKey]) subGroupMap[groupKey] = {};
          touchBucket(subGroupMap[groupKey], subKey, item.Order0).children.push(leaf);
        } else {
          groupMap[groupKey].children.push(leaf);
        }
      });

      // Fold each SubSubParent bucket into its SubParent bucket's children as one nested node —
      // even if that SubParent has no direct flat children of its own (only sub-groups).
      Object.keys(subSubGroupMap).forEach(groupKey => {
        Object.keys(subSubGroupMap[groupKey]).forEach(subKey => {
          if (!subGroupMap[groupKey]) subGroupMap[groupKey] = {};
          const parentSubBucket = touchBucket(subGroupMap[groupKey], subKey, Infinity);
          Object.keys(subSubGroupMap[groupKey][subKey]).forEach(subSubKey => {
            const subSub = subSubGroupMap[groupKey][subKey][subSubKey];
            subSub.children.sort((a, b) => a.order - b.order);
            parentSubBucket.children.push({
              label: subSubKey,
              url: '#',
              children: subSub.children,
              order: subSub.minOrder
            });
            if (subSub.minOrder < parentSubBucket.minOrder) parentSubBucket.minOrder = subSub.minOrder;
          });
        });
      });

      // Fold each SubParent bucket into its Parent group's children as one nested node.
      Object.keys(subGroupMap).forEach(groupKey => {
        touchBucket(groupMap, groupKey, Infinity);
        Object.keys(subGroupMap[groupKey]).forEach(subKey => {
          const sub = subGroupMap[groupKey][subKey];
          sub.children.sort((a, b) => a.order - b.order);
          groupMap[groupKey].children.push({
            label: subKey,
            url: '#',
            children: sub.children,
            order: sub.minOrder
          });
          if (sub.minOrder < groupMap[groupKey].minOrder) {
            groupMap[groupKey].minOrder = sub.minOrder;
          }
        });
      });

      Object.keys(groupMap).forEach(groupName => {
        groupMap[groupName].children.sort((a, b) => a.order - b.order);
        navLinks.push({
          label: groupName,
          url: '#',
          children: groupMap[groupName].children,
          order: groupMap[groupName].minOrder
        });
      });

      navLinks.sort((a, b) => a.order - b.order);

    } catch (e) {
      Log.error(LOG_SOURCE, e as Error);
    }

    return { logoUrl, navLinks, homeButton };
  }

  // ─── Wire up dropdown JS (NOT via innerHTML script tag) ──────────────────

  private _wireDropdowns(): void {
    const triggers = document.querySelectorAll('.nexops-nav-trigger');
    triggers.forEach(trigger => {
      trigger.addEventListener('click', (e: Event) => {
        e.stopPropagation();
        const dropdown = trigger.nextElementSibling as HTMLElement;
        const isOpen = dropdown && dropdown.classList.contains('nexops-open');

        // Close all
        document.querySelectorAll('.nexops-dropdown.nexops-open').forEach(d => d.classList.remove('nexops-open'));
        document.querySelectorAll('.nexops-nav-trigger.nexops-open').forEach(t => t.classList.remove('nexops-open'));

        if (!isOpen && dropdown) {
          dropdown.classList.add('nexops-open');
          trigger.classList.add('nexops-open');
        }
      });
    });

    // Close on outside click
    document.addEventListener('click', () => {
      document.querySelectorAll('.nexops-dropdown.nexops-open').forEach(d => d.classList.remove('nexops-open'));
      document.querySelectorAll('.nexops-nav-trigger.nexops-open').forEach(t => t.classList.remove('nexops-open'));
    });
  }

  // ─── Wire up nav-tree leaf links — open in an overlay below the nav bar, not a new tab ───
  // These links point at other sites entirely, so plain navigation would leave this site (and
  // its nav bar) behind. Instead we show the target in an iframe overlay pinned directly under
  // the nav bar, appended to document.body — self-contained in this customizer, so it works
  // from any page it's deployed on, independent of any particular web part.
  private _wireContentLinks(): void {
    const links = document.querySelectorAll('.nexops-content-link');
    links.forEach(link => {
      link.addEventListener('click', (e: Event) => {
        const url = link.getAttribute('data-url') || '';
        const label = link.getAttribute('data-label') || '';
        if (!url || url === '#') return;

        e.preventDefault();
        this._showContentOverlay(url, label);
      });
    });
  }

  private _getContentOverlay(): HTMLDivElement {
    if (!this._contentOverlayEl) {
      this._contentOverlayEl = document.createElement('div');
      this._contentOverlayEl.className = 'nexops-content-overlay';
      document.body.appendChild(this._contentOverlayEl);
    }
    return this._contentOverlayEl;
  }

  private _showContentOverlay(url: string, label: string): void {
    const overlay = this._getContentOverlay();
    overlay.innerHTML = `
      <div class="nexops-content-overlay-bar">
        <button type="button" class="nexops-content-overlay-back">&larr; Back</button>
        <span class="nexops-content-overlay-title">${this._escapeAttr(label)}</span>
        <span class="nexops-content-overlay-spacer"></span>
      </div>
      <iframe class="nexops-content-overlay-iframe" src="${this._escapeAttr(url)}" title="${this._escapeAttr(label)}"></iframe>
    `;
    overlay.classList.add('nexops-open');

    const backBtn = overlay.querySelector('.nexops-content-overlay-back');
    if (backBtn) backBtn.addEventListener('click', () => this._hideContentOverlay());
  }

  private _hideContentOverlay(): void {
    if (!this._contentOverlayEl) return;
    this._contentOverlayEl.classList.remove('nexops-open');
    this._contentOverlayEl.innerHTML = '';
  }

  // ─── Render Nav Bar ──────────────────────────────────────────────────────

  private async _renderNavBar(): Promise<void> {
    if (!this._topPlaceholder) {
      this._topPlaceholder = this.context.placeholderProvider.tryCreateContent(
        PlaceholderName.Top,
        { onDispose: this._onDispose }
      );
    }

    if (!this._topPlaceholder) {
      Log.error(LOG_SOURCE, new Error('Top placeholder not found.'));
      return;
    }

    const { logoUrl, navLinks, homeButton } = await this._fetchNavItems();

    const identity = this._getUserIdentity();
    const [dcCode, isUwsUser] = await Promise.all([
      this._fetchUserDataCenterCode(),
      this._checkIsGroupMember(UWS_USER_GROUP_NAME),
    ]);
    const [allNotifications, seenKeys] = await Promise.all([
      this._fetchNotifications(dcCode),
      this._fetchSeenKeys(identity),
    ]);
    this._visibleNotifications = allNotifications.filter(n => seenKeys.indexOf(n.key) === -1);

    const currentUrl = window.location.href.toLowerCase();

    const navLinksHtml = navLinks.map(link => this._renderNavItem(link, currentUrl)).join('');

    const homeButtonHtml = homeButton && isUwsUser
      ? `<a href="${homeButton.url}" target="_blank" rel="noreferrer noopener" class="nexops-home-btn">${homeButton.label}</a>`
      : '';

    const bellHtml = this._renderBellHtml(this._visibleNotifications);
    const bellInSuiteBar = this._injectBellIntoSuiteBar(bellHtml);

    const html = `
      <div id="nexops-nav-bar">
        <style>
          /* SharePoint's own minimal site header — hidden in favor of this custom nav bar. */
          [data-automationid="MinimalHeader"] {
            display: none !important;
          }
          #nexops-nav-bar {
            display: flex;
            align-items: center;
            justify-content: space-between;
            background-color: #22294F;
            height: 48px;
            padding: 0 16px;
            font-family: 'Segoe UI', sans-serif;
            position: relative;
            z-index: 9999;
            box-sizing: border-box;
          }
          .nexops-nav-left {
            display: flex;
            align-items: center;
            gap: 8px;
          }
          .nexops-logo {
            height: 32px;
            cursor: pointer;
          }
          .nexops-nav-links {
            display: flex;
            align-items: center;
            list-style: none;
            margin: 0;
            padding: 0;
            gap: 0;
          }
          .nexops-nav-links li {
            position: relative;
          }
          .nexops-nav-links li a,
          .nexops-nav-links li .nexops-nav-trigger {
            display: flex;
            align-items: center;
            gap: 4px;
            color: #ffffff;
            text-decoration: none;
            font-size: 13px;
            padding: 0 14px;
            height: 48px;
            line-height: 48px;
            cursor: pointer;
            white-space: nowrap;
            background: transparent;
            border: none;
            font-family: 'Segoe UI', sans-serif;
            transition: background 0.15s;
            box-sizing: border-box;
          }
          .nexops-nav-links li a:hover,
          .nexops-nav-links li .nexops-nav-trigger:hover {
            background-color: rgba(255,255,255,0.1);
          }
          .nexops-nav-links li a.nexops-active {
            border-bottom: 2px solid #70db4d;
            color: #70db4d;
          }
          .nexops-chevron {
            width: 10px;
            height: 10px;
            fill: none;
            stroke: #ffffff;
            stroke-width: 2;
            transition: transform 0.2s;
          }
          .nexops-dropdown {
            display: none;
            position: absolute;
            top: 48px;
            left: 0;
            min-width: 200px;
            background: #22294F;
            border: 1px solid rgba(255,255,255,0.15);
            border-radius: 4px;
            box-shadow: 0 6px 20px rgba(0,0,0,0.4);
            z-index: 10000;
            padding: 4px 0;
          }
          .nexops-dropdown.nexops-open {
            display: block;
          }
          .nexops-nav-trigger.nexops-open .nexops-chevron {
            transform: rotate(180deg);
          }
          .nexops-dropdown a {
            display: block;
            color: #ffffff;
            text-decoration: none;
            font-size: 13px;
            padding: 10px 16px;
            line-height: 1.3;
            height: auto;
            transition: background 0.15s;
            white-space: nowrap;
          }
          .nexops-dropdown a:hover {
            background-color: rgba(255,255,255,0.1);
            color: #70db4d;
          }
          .nexops-subgroup {
            position: relative;
          }
          .nexops-subgroup-trigger {
            display: flex;
            align-items: center;
            justify-content: space-between;
            gap: 10px;
            color: #ffffff;
            font-size: 13px;
            padding: 10px 16px;
            line-height: 1.3;
            cursor: default;
            white-space: nowrap;
            transition: background 0.15s;
          }
          .nexops-subgroup:hover > .nexops-subgroup-trigger {
            background-color: rgba(255,255,255,0.1);
            color: #70db4d;
          }
          .nexops-subchevron {
            width: 6px;
            height: 10px;
            fill: none;
            stroke: currentColor;
            stroke-width: 2;
            flex-shrink: 0;
          }
          .nexops-submenu {
            display: none;
            position: absolute;
            top: -5px;
            left: 100%;
            min-width: 200px;
            background: #22294F;
            border: 1px solid rgba(255,255,255,0.15);
            border-radius: 4px;
            box-shadow: 0 6px 20px rgba(0,0,0,0.4);
            z-index: 10001;
            padding: 4px 0;
            margin-left: 2px;
          }
          .nexops-subgroup:hover > .nexops-submenu {
            display: block;
          }
          .nexops-subsubgroup-trigger {
            display: flex;
            align-items: center;
            justify-content: space-between;
            gap: 10px;
            color: #ffffff;
            font-size: 12.5px;
            padding: 9px 16px 9px 26px;
            line-height: 1.3;
            cursor: default;
            white-space: nowrap;
            transition: background 0.15s;
          }
          .nexops-subsubgroup:hover > .nexops-subsubgroup-trigger {
            background-color: rgba(255,255,255,0.1);
            color: #70db4d;
          }
          .nexops-subsubchevron {
            width: 10px;
            height: 6px;
            fill: none;
            stroke: currentColor;
            stroke-width: 2;
            flex-shrink: 0;
            transition: transform 0.2s;
          }
          .nexops-subsubgroup:hover > .nexops-subsubgroup-trigger .nexops-subsubchevron {
            transform: rotate(180deg);
          }
          .nexops-subsubmenu {
            display: none;
            margin-left: 16px;
            padding: 2px 0;
            border-left: 2px solid rgba(255,255,255,0.15);
          }
          .nexops-subsubmenu a {
            padding-left: 20px;
          }
          .nexops-subsubgroup:hover > .nexops-subsubmenu {
            display: block;
          }
          .nexops-content-overlay {
            display: none;
            position: fixed;
            top: 48px;
            left: 0;
            right: 0;
            bottom: 0;
            background: #ffffff;
            z-index: 9998;
            flex-direction: column;
          }
          .nexops-content-overlay.nexops-open {
            display: flex;
          }
          .nexops-content-overlay-bar {
            display: flex;
            align-items: center;
            justify-content: space-between;
            gap: 12px;
            padding: 10px 16px;
            background: #F8F9FA;
            border-bottom: 1px solid #EBEBEB;
            flex-shrink: 0;
          }
          .nexops-content-overlay-back {
            display: flex;
            align-items: center;
            gap: 4px;
            background: none;
            border: none;
            cursor: pointer;
            color: #0050E2;
            font-size: 13px;
            font-weight: 600;
            font-family: 'Segoe UI', sans-serif;
            padding: 0;
          }
          .nexops-content-overlay-title {
            color: #22294F;
            font-size: 13px;
            font-weight: 600;
            font-family: 'Segoe UI', sans-serif;
          }
          .nexops-content-overlay-spacer {
            width: 40px;
            flex-shrink: 0;
          }
          .nexops-content-overlay-iframe {
            flex: 1;
            width: 100%;
            border: none;
          }
          .nexops-nav-right {
            display: flex;
            align-items: center;
            gap: 4px;
          }
          .nexops-home-btn {
            display: flex;
            align-items: center;
            justify-content: center;
            height: 32px;
            padding: 0 18px;
            margin-right: 6px;
            border: 1.5px solid #70db4d;
            border-radius: 20px;
            color: #70db4d;
            font-size: 13px;
            font-weight: 600;
            font-family: 'Segoe UI', sans-serif;
            text-decoration: none;
            white-space: nowrap;
            background: transparent;
            transition: background 0.15s;
            box-sizing: border-box;
          }
          .nexops-home-btn:hover {
            background: rgba(112, 219, 77, 0.12);
          }
          .nexops-icon-btn {
            background: transparent;
            border: none;
            cursor: pointer;
            padding: 0 !important;
            width: 30px !important;
            height: 30px !important;
            box-sizing: border-box !important;
            border-radius: 50%;
            display: flex;
            align-items: center;
            justify-content: center;
            transition: background 0.15s;
            position: relative;
            text-decoration: none;
          }
          .nexops-icon-btn:hover {
            background: rgba(255,255,255,0.1);
          }
          .nexops-icon-btn svg {
            width: 18px !important;
            height: 18px !important;
            stroke: #ffffff;
            fill: none;
            stroke-width: 1.8;
            flex-shrink: 0;
          }
          .nexops-bell-wrap {
            position: relative;
          }
          .nexops-bell-badge {
            position: absolute;
            top: 2px;
            right: 2px;
            min-width: 14px;
            height: 14px;
            padding: 0 3px;
            border-radius: 7px;
            background: #E53935;
            border: 2px solid #22294F;
            color: #ffffff;
            font-size: 9px;
            font-weight: 700;
            font-family: 'Segoe UI', sans-serif;
            display: flex;
            align-items: center;
            justify-content: center;
            box-sizing: border-box;
          }
          .nexops-notif-dropdown {
            display: none;
            /* position:fixed (not absolute) so this escapes whatever stacking context its
               ancestor (our own bar, or the suite bar) happens to sit in — top/right are computed
               and set inline at open-time in _wireBellDropdown, aligned under the trigger. */
            position: fixed;
            width: 290px;
            max-height: 340px;
            background: #22294F;
            border: 1px solid rgba(255,255,255,0.15);
            border-radius: 4px;
            box-shadow: 0 6px 20px rgba(0,0,0,0.4);
            z-index: 2147483647;
            overflow: hidden;
            flex-direction: column;
          }
          .nexops-notif-dropdown.nexops-open {
            display: flex;
          }
          .nexops-notif-header {
            display: flex;
            align-items: center;
            justify-content: space-between;
            padding: 12px 16px;
            border-bottom: 1px solid rgba(255,255,255,0.15);
            color: #ffffff;
            font-size: 13px;
            font-weight: 700;
            font-family: 'Segoe UI', sans-serif;
            flex-shrink: 0;
          }
          .nexops-notif-clear {
            background: none;
            border: none;
            cursor: pointer;
            color: #70db4d;
            font-size: 12px;
            font-weight: 600;
            font-family: 'Segoe UI', sans-serif;
            padding: 0;
          }
          .nexops-notif-clear:disabled {
            color: rgba(255,255,255,0.35);
            cursor: default;
          }
          .nexops-notif-body {
            overflow-y: auto;
            scrollbar-width: none;
            -ms-overflow-style: none;
          }
          .nexops-notif-body::-webkit-scrollbar {
            display: none;
          }
          .nexops-notif-section-title {
            padding: 10px 16px 4px;
            color: #70db4d;
            font-size: 10.5px;
            font-weight: 700;
            text-transform: uppercase;
            letter-spacing: 0.5px;
            font-family: 'Segoe UI', sans-serif;
          }
          .nexops-notif-item {
            display: flex;
            align-items: flex-start;
            justify-content: space-between;
            gap: 10px;
            padding: 8px 16px;
            text-decoration: none;
            transition: background 0.13s;
          }
          a.nexops-notif-item:hover {
            background: rgba(255,255,255,0.08);
          }
          .nexops-notif-item-title {
            color: #ffffff;
            font-size: 12.5px;
            line-height: 1.35;
            font-family: 'Segoe UI', sans-serif;
          }
          .nexops-notif-item-time {
            color: rgba(255,255,255,0.5);
            font-size: 10.5px;
            white-space: nowrap;
            flex-shrink: 0;
            margin-top: 1px;
            font-family: 'Segoe UI', sans-serif;
          }
          .nexops-notif-empty {
            padding: 28px 16px;
            text-align: center;
            color: rgba(255,255,255,0.5);
            font-size: 12.5px;
            font-family: 'Segoe UI', sans-serif;
          }
        </style>

        <!-- LEFT: Logo + Nav Links -->
        <div class="nexops-nav-left">
          ${logoUrl ? `<a href="${this.context.pageContext.web.absoluteUrl}" target="_blank" rel="noreferrer noopener">
            <img src="${logoUrl}" class="nexops-logo" alt="Logo" />
          </a>` : ''}
          <ul class="nexops-nav-links">
            ${navLinksHtml}
          </ul>
        </div>

        <!-- RIGHT: Home button, Bell (only rendered here if the suite bar injection above failed) -->
        <div class="nexops-nav-right">
          ${homeButtonHtml}
          ${bellInSuiteBar ? '' : bellHtml}
        </div>
      </div>
    `;

    this._topPlaceholder.domElement.innerHTML = html;
    this._promoteDropdownToBody();

    // Wire dropdowns AFTER innerHTML is set
    this._wireDropdowns();
    this._wireContentLinks();
    this._wireBellDropdown();
  }

  /** Moves the (already-built) notification dropdown so it's a direct child of <body>, instead
   * of staying nested inside whichever bar its trigger renders in (our own bar, or the injected
   * suite-bar host). Nested there, its z-index only gets compared WITHIN that ancestor's own
   * stacking context — so no matter how high we set it, it can still lose to a completely
   * different bar elsewhere on the page whose ancestor chain out-ranks it. Promoting it to <body>
   * makes it a top-level sibling that competes directly, at the root, against every other bar. It
   * being position:fixed means this move doesn't change where it's drawn, only what can cover it. */
  private _promoteDropdownToBody(): void {
    const stale = document.getElementById('nexops-notif-dropdown-portal');
    if (stale) stale.remove();

    const dropdown = document.querySelector('.nexops-notif-dropdown');
    if (dropdown) {
      dropdown.id = 'nexops-notif-dropdown-portal';
      document.body.appendChild(dropdown);
    }
  }

  // ─── Render nav item ─────────────────────────────────────────────────────

  private _renderNavItem(link: INavLink, currentUrl: string): string {
    if (link.children && link.children.length > 0) {
      return `
        <li>
          <span class="nexops-nav-trigger">
            ${link.label}
            <svg class="nexops-chevron" viewBox="0 0 10 6" xmlns="http://www.w3.org/2000/svg">
              <polyline points="1,1 5,5 9,1" stroke-linecap="round" stroke-linejoin="round"/>
            </svg>
          </span>
          <div class="nexops-dropdown">
            ${this._renderDropdownChildren(link.children)}
          </div>
        </li>`;
    }

    const isActive = link.url !== '#' && currentUrl.indexOf(link.url.toLowerCase()) !== -1;
    return `<li>${this._renderContentLink(link.url, link.label, isActive ? 'nexops-active' : '')}</li>`;
  }

  // A dropdown child with its own children renders as a nested group instead of a plain link.
  // depth 0 (a SubParent group sitting directly in a Parent dropdown) flies out sideways on
  // hover — pure CSS, only shown while the mouse is actually over that row, and only once the
  // outer dropdown is already open (click-toggled). Anything deeper (SubSubParent and beyond)
  // expands up/down in place instead, since stacking sideways flyouts that deep risks running
  // off the right edge of the screen. Recursive, so it isn't hardcoded to exactly one level.
  private _renderDropdownChildren(children: INavLink[], depth: number = 0): string {
    return children.map(child => {
      if (child.children && child.children.length > 0) {
        const nestedHtml = this._renderDropdownChildren(child.children, depth + 1);

        if (depth === 0) {
          return `
            <div class="nexops-subgroup">
              <span class="nexops-subgroup-trigger">
                ${child.label}
                <svg class="nexops-subchevron" viewBox="0 0 6 10" xmlns="http://www.w3.org/2000/svg">
                  <polyline points="1,1 5,5 1,9" stroke-linecap="round" stroke-linejoin="round"/>
                </svg>
              </span>
              <div class="nexops-submenu">
                ${nestedHtml}
              </div>
            </div>`;
        }

        return `
          <div class="nexops-subsubgroup">
            <span class="nexops-subsubgroup-trigger">
              ${child.label}
              <svg class="nexops-subsubchevron" viewBox="0 0 10 6" xmlns="http://www.w3.org/2000/svg">
                <polyline points="1,1 5,5 9,1" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
            </span>
            <div class="nexops-subsubmenu">
              ${nestedHtml}
            </div>
          </div>`;
      }
      return this._renderContentLink(child.url, child.label);
    }).join('');
  }

  // A nav-tree leaf link — rendered without target="_blank"; click handling is wired up
  // separately (_wireContentLinks) so it opens inside NexopsLanding instead of a new tab.
  private _renderContentLink(url: string, label: string, extraClass: string = ''): string {
    const safeUrl = url || '#';
    const className = extraClass ? `nexops-content-link ${extraClass}` : 'nexops-content-link';
    return `<a href="${safeUrl}" class="${className}" data-url="${this._escapeAttr(safeUrl)}" data-label="${this._escapeAttr(label)}">${label}</a>`;
  }

  private _escapeAttr(value: string): string {
    return (value || '').replace(/"/g, '&quot;');
  }

  // FileRef (from Site Pages) is server-relative and already includes the site's own path, so
  // it must be joined to just the origin — joining to the full site URL would duplicate it.
  private _toAbsolutePageUrl(fileRef: string): string {
    if (!fileRef) return '';
    if (/^https?:\/\//i.test(fileRef)) return fileRef;
    try {
      return new URL(this.context.pageContext.web.absoluteUrl).origin + fileRef;
    } catch {
      return fileRef;
    }
  }

  // ─── Bell dropdown rendering ─────────────────────────────────────────────

  private _renderBellHtml(notifications: INotificationItem[]): string {
    const count = notifications.length;
    const badgeHtml = count > 0
      ? `<span class="nexops-bell-badge">${count > 9 ? '9+' : count}</span>`
      : '';

    const sections: { type: NotificationType; items: INotificationItem[] }[] = [
      { type: 'announcement', items: notifications.filter(n => n.type === 'announcement') },
      { type: 'event', items: notifications.filter(n => n.type === 'event') },
      { type: 'news', items: notifications.filter(n => n.type === 'news') },
    ];

    const sectionsHtml = sections
      .filter(s => s.items.length > 0)
      .map(s => `
        <div class="nexops-notif-section">
          <div class="nexops-notif-section-title">${NOTIFICATION_TYPE_LABEL[s.type]}</div>
          ${s.items.map(item => this._renderNotificationItem(item)).join('')}
        </div>
      `).join('');

    const bodyHtml = count > 0
      ? sectionsHtml
      : `<div class="nexops-notif-empty">You're all caught up.</div>`;

    return `
      <div class="nexops-bell-wrap">
        <button class="nexops-icon-btn nexops-bell-trigger" aria-label="Notifications">
          <svg viewBox="0 0 24 24" stroke-linecap="round" stroke-linejoin="round">
            <path d="M18 8A6 6 0 0 0 6 8c0 7-3 9-3 9h18s-3-2-3-9"/>
            <path d="M13.73 21a2 2 0 0 1-3.46 0"/>
          </svg>
          ${badgeHtml}
        </button>
        <div class="nexops-notif-dropdown">
          <div class="nexops-notif-header">
            <span>Notifications</span>
            <button type="button" class="nexops-notif-clear" ${count === 0 ? 'disabled' : ''}>Clear All</button>
          </div>
          <div class="nexops-notif-body">
            ${bodyHtml}
          </div>
        </div>
      </div>
    `;
  }

  private _renderNotificationItem(item: INotificationItem): string {
    const timeHtml = `<span class="nexops-notif-item-time">${this._relativeTime(item.timestamp)}</span>`;

    if (item.type === 'news') {
      const absoluteUrl = this._toAbsolutePageUrl(item.url || '');
      return `
        <a href="${absoluteUrl || '#'}" class="nexops-notif-item nexops-content-link" data-url="${this._escapeAttr(absoluteUrl)}" data-label="${this._escapeAttr(item.title)}">
          <span class="nexops-notif-item-title">${item.title}</span>
          ${timeHtml}
        </a>
      `;
    }

    return `
      <div class="nexops-notif-item">
        <span class="nexops-notif-item-title">${item.title}</span>
        ${timeHtml}
      </div>
    `;
  }

  // ─── UNSUPPORTED: direct injection into Microsoft's own M365 suite bar ───────────────────
  // Application Customizers only get the Top/Bottom placeholders (which sit BELOW this bar) as
  // a supported extensibility point — there's no supported way to render into the suite bar
  // itself. This targets its long-standing (but undocumented, unversioned) host element by ID;
  // if Microsoft ever changes that markup, this just returns false and _renderNavBar falls back
  // to rendering the bell in our own bar instead of erroring.
  private _injectBellIntoSuiteBar(bellHtml: string): boolean {
    const suiteBar = document.getElementById('SuiteNavPlaceHolder') || document.getElementById('O365_NavHeader');
    if (!suiteBar) return false;

    let host = document.getElementById('nexops-suitebar-bell-host');
    if (!host) {
      host = document.createElement('div');
      host.id = 'nexops-suitebar-bell-host';
      host.style.position = 'absolute';
      host.style.top = '0';
      host.style.height = '100%';
      host.style.display = 'flex';
      host.style.alignItems = 'center';
      host.style.zIndex = '1000';
      if (window.getComputedStyle(suiteBar).position === 'static') {
        suiteBar.style.position = 'relative';
      }
      // Without its own z-index, the suite bar paints in normal document order — which, on this
      // page, is BEHIND #nexops-nav-bar's z-index:9999 stacking context (a numbered z-index on a
      // positioned element always wins over a same-level sibling left at the default "auto"
      // stacking, regardless of any z-index set on THAT sibling's own descendants). That trapped
      // our notification dropdown (z-index:10000, but nested inside the un-stacked suite bar)
      // behind our own nav bar below it. Giving the suite bar itself a higher explicit z-index
      // lets everything inside it — including our injected bell/dropdown — paint on top instead.
      suiteBar.style.zIndex = '999999';
      suiteBar.appendChild(host);
    }
    host.innerHTML = bellHtml;
    this._dockLeftOfSuiteBarIcons(suiteBar, host);
    return true;
  }

  /** Measures the suite bar's existing native icons (help, settings, notifications, profile,
   * etc.) at runtime and docks our host immediately to the LEFT of the leftmost one — instead
   * of a hardcoded pixel offset, which would land wherever it lands as those icons shift between
   * tenants/screen widths. */
  private _dockLeftOfSuiteBarIcons(suiteBar: HTMLElement, host: HTMLElement): void {
    const barRect = suiteBar.getBoundingClientRect();
    if (barRect.width === 0) return;
    const midpoint = barRect.left + barRect.width / 2;

    let leftmost = barRect.right;
    const candidates = suiteBar.querySelectorAll('*');
    for (let i = 0; i < candidates.length; i++) {
      const el = candidates[i] as HTMLElement;
      if (el === host || host.contains(el)) continue;
      const rect = el.getBoundingClientRect();
      if (rect.width === 0 || rect.height === 0) continue;
      if (rect.width > barRect.width / 2) continue; // skip wide wrapper containers, not icons
      if (rect.left >= midpoint && rect.left < leftmost) {
        leftmost = rect.left;
      }
    }

    host.style.right = `${Math.max(barRect.right - leftmost, 0)}px`;
  }

  // ─── Wire up bell dropdown toggle + Clear All ────────────────────────────

  private _wireBellDropdown(): void {
    const trigger = document.querySelector('.nexops-bell-trigger');
    const dropdown = document.querySelector('.nexops-notif-dropdown');
    if (!trigger || !dropdown) return;

    trigger.addEventListener('click', (e: Event) => {
      e.stopPropagation();
      const willOpen = !dropdown.classList.contains('nexops-open');
      if (willOpen) {
        const rect = (trigger as HTMLElement).getBoundingClientRect();
        (dropdown as HTMLElement).style.top = `${rect.bottom + 8}px`;
        (dropdown as HTMLElement).style.right = `${Math.max(window.innerWidth - rect.right - 20, 8)}px`;
      }
      dropdown.classList.toggle('nexops-open');
    });

    const clearBtn = document.querySelector('.nexops-notif-clear');
    if (clearBtn) {
      clearBtn.addEventListener('click', (e: Event) => {
        e.stopPropagation();
        this._handleClearAll().catch(err => Log.error(LOG_SOURCE, err as Error));
      });
    }

    document.addEventListener('click', () => {
      dropdown.classList.remove('nexops-open');
    });
  }

  private async _handleClearAll(): Promise<void> {
    const identity = this._getUserIdentity();
    if (!identity || this._visibleNotifications.length === 0) return;

    const seenKeys = await this._fetchSeenKeys(identity);
    this._visibleNotifications.forEach(n => {
      if (seenKeys.indexOf(n.key) === -1) seenKeys.push(n.key);
    });
    await this._persistSeenKeys(identity, seenKeys);
    await this._renderNavBar();
  }

  // ─── Helpers ─────────────────────────────────────────────────────────────

  private _onDispose(): void {
    Log.info(LOG_SOURCE, 'Disposed custom action.');
  }
}