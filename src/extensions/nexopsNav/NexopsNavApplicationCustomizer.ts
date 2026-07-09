import { Log } from '@microsoft/sp-core-library';
import {
  BaseApplicationCustomizer,
  PlaceholderContent,
  PlaceholderName
} from '@microsoft/sp-application-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

import * as strings from 'NexopsNavApplicationCustomizerStrings';

const LOG_SOURCE: string = 'NexopsNavApplicationCustomizer';

export interface INexopsNavApplicationCustomizerProperties {
  listName: string;
}

interface INavListItem {
  Title: string;
  Order0: number;
  Parent: string | null;
  Link: { Url: string; Description: string } | null;
}

interface INavLink {
  label: string;
  url: string;
  children: INavLink[];
  order: number;
}

interface IUserProfile {
  displayName: string;
  pictureUrl: string;
  email: string;
}

export default class NexopsNavApplicationCustomizer
  extends BaseApplicationCustomizer<INexopsNavApplicationCustomizerProperties> {

  private _topPlaceholder: PlaceholderContent | undefined;
  private _userProfile: IUserProfile | null = null;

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

  // ─── Fetch nav items from SP list ────────────────────────────────────────

  private async _fetchNavItems(): Promise<{ logoUrl: string; navLinks: INavLink[] }> {
    const listName = this.properties.listName || 'Header';
    let logoUrl = '';
    const navLinks: INavLink[] = [];

    try {
      const response: SPHttpClientResponse = await this.context.spHttpClient.get(
        `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${listName}')/items?$select=Title,Order0,Parent,Link&$orderby=Order0 asc&$top=200`,
        SPHttpClient.configurations.v1
      );

      if (!response.ok) return { logoUrl, navLinks };

      const data = await response.json();
      const items: INavListItem[] = data.value || [];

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

      // Auto-group children by their Parent choice value
      const childItems = items.filter(i => i.Parent && i.Parent !== 'Logo' && i.Parent !== '');
      const groupMap: { [key: string]: { children: INavLink[]; minOrder: number } } = {};

      childItems.forEach(item => {
        const groupKey = item.Parent as string;
        if (!groupMap[groupKey]) {
          groupMap[groupKey] = { children: [], minOrder: item.Order0 };
        }
        groupMap[groupKey].children.push({
          label: item.Title,
          url: item.Link ? item.Link.Url : '#',
          children: [],
          order: item.Order0
        });
        if (item.Order0 < groupMap[groupKey].minOrder) {
          groupMap[groupKey].minOrder = item.Order0;
        }
      });

      Object.keys(groupMap).forEach(groupName => {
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

    return { logoUrl, navLinks };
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

    const { logoUrl, navLinks } = await this._fetchNavItems();

    const displayName = this._userProfile?.displayName || this.context.pageContext.user.displayName || '';
    const pictureUrl = this._userProfile?.pictureUrl || '';
    const email = this._userProfile?.email || this.context.pageContext.user.email || '';
    const initials = this._getInitials(displayName);

    const currentUrl = window.location.href.toLowerCase();
    const searchUrl = `${this.context.pageContext.web.absoluteUrl}/_layouts/15/search.aspx`;
    const mailboxUrl = `https://outlook.office.com/mail/?login_hint=${encodeURIComponent(email)}`;

    const navLinksHtml = navLinks.map(link => this._renderNavItem(link, currentUrl)).join('');

    const avatarHtml = pictureUrl
      ? `<img src="${pictureUrl}" alt="${displayName}" class="nexops-avatar-img" />`
      : `<div class="nexops-avatar-initials">${initials}</div>`;

    const html = `
      <div id="nexops-nav-bar">
        <style>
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
          .nexops-nav-right {
            display: flex;
            align-items: center;
            gap: 4px;
          }
          .nexops-search-form {
            display: flex;
            align-items: center;
            background: rgba(255,255,255,0.1);
            border-radius: 20px;
            padding: 0 10px;
            height: 32px;
            gap: 6px;
          }
          .nexops-search-input {
            background: transparent;
            border: none;
            outline: none;
            color: #ffffff;
            font-size: 13px;
            width: 160px;
            font-family: 'Segoe UI', sans-serif;
          }
          .nexops-search-input::placeholder {
            color: rgba(255,255,255,0.5);
          }
          .nexops-search-btn {
            background: transparent;
            border: none;
            cursor: pointer;
            padding: 0;
            display: flex;
            align-items: center;
          }
          .nexops-icon-btn {
            background: transparent;
            border: none;
            cursor: pointer;
            padding: 6px;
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
            width: 18px;
            height: 18px;
            stroke: #ffffff;
            fill: none;
            stroke-width: 1.8;
          }
          .nexops-user-section {
            display: flex;
            align-items: center;
            gap: 8px;
            cursor: default;
            padding: 0 6px;
          }
          .nexops-avatar-img {
            width: 32px;
            height: 32px;
            border-radius: 50%;
            object-fit: cover;
            border: 2px solid rgba(255,255,255,0.3);
          }
          .nexops-avatar-initials {
            width: 32px;
            height: 32px;
            border-radius: 50%;
            background: #70db4d;
            color: #22294F;
            font-size: 12px;
            font-weight: 700;
            display: flex;
            align-items: center;
            justify-content: center;
            border: 2px solid rgba(255,255,255,0.3);
          }
          .nexops-user-info {
            display: flex;
            flex-direction: column;
            line-height: 1.2;
          }
          .nexops-user-name {
            color: #ffffff;
            font-size: 13px;
            font-weight: 600;
          }
          .nexops-user-sub {
            color: rgba(255,255,255,0.55);
            font-size: 11px;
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

        <!-- RIGHT: Search, Bell, Email, User -->
        <div class="nexops-nav-right">

          <!-- Search -->
          <form class="nexops-search-form" action="${searchUrl}" method="GET" target="_self">
            <input class="nexops-search-input" type="text" name="q" placeholder="Search for anything..." />
            <button type="submit" class="nexops-search-btn" aria-label="Search">
              <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="#ffffff" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                <circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/>
              </svg>
            </button>
          </form>

          <!-- Bell (placeholder) -->
          <button class="nexops-icon-btn" aria-label="Notifications">
            <svg viewBox="0 0 24 24" stroke-linecap="round" stroke-linejoin="round">
              <path d="M18 8A6 6 0 0 0 6 8c0 7-3 9-3 9h18s-3-2-3-9"/>
              <path d="M13.73 21a2 2 0 0 1-3.46 0"/>
            </svg>
          </button>

          <!-- Email -->
          <a href="${mailboxUrl}" target="_blank" rel="noreferrer noopener" class="nexops-icon-btn" aria-label="Email">
            <svg viewBox="0 0 24 24" stroke-linecap="round" stroke-linejoin="round">
              <path d="M4 4h16c1.1 0 2 .9 2 2v12c0 1.1-.9 2-2 2H4c-1.1 0-2-.9-2-2V6c0-1.1.9-2 2-2z"/>
              <polyline points="22,6 12,13 2,6"/>
            </svg>
          </a>

          <!-- User -->
          <div class="nexops-user-section">
            ${avatarHtml}
            <div class="nexops-user-info">
              <span class="nexops-user-name">${displayName}</span>
              <span class="nexops-user-sub">${this.context.pageContext.web.title || 'NexOps'}</span>
            </div>
          </div>

        </div>
      </div>
    `;

    this._topPlaceholder.domElement.innerHTML = html;

    // Wire dropdowns AFTER innerHTML is set
    this._wireDropdowns();
  }

  // ─── Render nav item ─────────────────────────────────────────────────────

  private _renderNavItem(link: INavLink, currentUrl: string): string {
    if (link.children && link.children.length > 0) {
      const childrenHtml = link.children.map(child =>
        `<a href="${child.url}" target="_blank" rel="noreferrer noopener">${child.label}</a>`
      ).join('');
      return `
        <li>
          <span class="nexops-nav-trigger">
            ${link.label}
            <svg class="nexops-chevron" viewBox="0 0 10 6" xmlns="http://www.w3.org/2000/svg">
              <polyline points="1,1 5,5 9,1" stroke-linecap="round" stroke-linejoin="round"/>
            </svg>
          </span>
          <div class="nexops-dropdown">
            ${childrenHtml}
          </div>
        </li>`;
    }

    const isActive = link.url !== '#' && currentUrl.indexOf(link.url.toLowerCase()) !== -1;
    return `<li><a href="${link.url}" target="_blank" rel="noreferrer noopener" class="${isActive ? 'nexops-active' : ''}">${link.label}</a></li>`;
  }

  // ─── Helpers ─────────────────────────────────────────────────────────────

  private _getInitials(name: string): string {
    if (!name) return '?';
    const parts = name.trim().split(' ').filter(Boolean);
    if (parts.length === 1) return parts[0][0].toUpperCase();
    return (parts[0][0] + parts[parts.length - 1][0]).toUpperCase();
  }

  private _onDispose(): void {
    Log.info(LOG_SOURCE, 'Disposed custom action.');
  }
}