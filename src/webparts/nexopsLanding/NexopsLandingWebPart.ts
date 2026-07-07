import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  BaseClientSideWebPart,
  IPropertyPaneConfiguration,
  PropertyPaneTextField,
} from '@microsoft/sp-webpart-base';

import NexopsLanding, { INexopsLandingProps, INavItemConfig, IQuickLinkConfig, fetchNavigationList } from './components/NexopsLanding';
import { DEFAULT_DC_PORTFOLIO_SITE_URL } from './services/dcPortfolioService';

export interface INexopsLandingWebPartProps {
  navItemsJson         : string;
  quickLinksJson       : string;
  navigationListSiteUrl: string;
  dataCenterPortfolioSiteUrl: string;
  requestPortalUrl     : string;
  heroTitle       : string;
  heroSubtitle    : string;
  heroBtn1Label   : string;
  heroBtn1Url     : string;
  heroBtn2Label   : string;
  exploreSitesUrl : string;
  feedbackUrl     : string;
  dashboardUrl    : string;
  viewMapUrl      : string;
  viewAllNewsUrl  : string;
  viewCalendarUrl : string;
  viewAllEventsUrl: string;
}

export default class NexopsLandingWebPart extends BaseClientSideWebPart<INexopsLandingWebPartProps> {

  private _listNavItems: INavItemConfig[] = [];
  private _listQuickLinks: IQuickLinkConfig[] = [];
  private _navListLoaded = false;

  protected onInit(): Promise<void> {
    return super.onInit().then(() => this._loadNavigationList());
  }

  private _loadNavigationList(): Promise<void> {
    const siteUrl = this.properties.navigationListSiteUrl || '';
    return fetchNavigationList(this.context, siteUrl)
      .then(({ navItems, quickLinks }) => {
        this._listNavItems = navItems;
        this._listQuickLinks = quickLinks;
        this._navListLoaded = true;
        console.info(
          'NexopsNavigation loaded:',
          navItems.length, 'sidebar,',
          quickLinks.length, 'quick links from',
          siteUrl.trim() || this.context.pageContext.web.absoluteUrl
        );
        this.render();
      })
      .catch((err: unknown) => {
        this._navListLoaded = true;
        console.error('NexopsNavigation list fetch failed:', err);
        this.render();
      });
  }

  private _parseNavItems(): INavItemConfig[] {
    try {
      const raw = this.properties.navItemsJson;
      if (!raw || raw.trim() === '') return [];
      const parsed = JSON.parse(raw);
      if (!Array.isArray(parsed)) return [];
      return parsed.filter((item: any) =>
        typeof item.label === 'string' && typeof item.key === 'string' && typeof item.url === 'string'
      );
    } catch { return []; }
  }

  private _parseQuickLinks(): IQuickLinkConfig[] {
    try {
      const raw = this.properties.quickLinksJson;
      if (!raw || raw.trim() === '') return [];
      const parsed = JSON.parse(raw);
      if (!Array.isArray(parsed)) return [];
      return parsed.filter((item: any) =>
        typeof item.label === 'string' && typeof item.url === 'string'
      );
    } catch { return []; }
  }

  public render(): void {
    const element: React.ReactElement<INexopsLandingProps> = React.createElement(NexopsLanding, {
      context          : this.context,
      navItems         : this._parseNavItems(),
      quickLinks       : this._parseQuickLinks(),
      listNavItems     : this._listNavItems,
      listQuickLinks   : this._listQuickLinks,
      navListLoaded    : this._navListLoaded,
      navigationListSiteUrl: this.properties.navigationListSiteUrl || '',
      dataCenterPortfolioSiteUrl: this.properties.dataCenterPortfolioSiteUrl || DEFAULT_DC_PORTFOLIO_SITE_URL,
      requestPortalUrl : this.properties.requestPortalUrl  || '#',
      heroTitle        : this.properties.heroTitle         || 'NexOps',
      heroSubtitle     : this.properties.heroSubtitle      || 'One team. One goal. Operational excellence across all our data centers.',
      heroBtn1Label    : this.properties.heroBtn1Label     || 'Explore Sites',
      heroBtn1Url      : this.properties.heroBtn1Url       || '#',
      heroBtn2Label    : this.properties.heroBtn2Label     || 'Request Portal',
      exploreSitesUrl  : this.properties.exploreSitesUrl   || '#',
      feedbackUrl      : this.properties.feedbackUrl       || '#',
      dashboardUrl     : this.properties.dashboardUrl      || '#',
      viewMapUrl       : this.properties.viewMapUrl        || '#',
      viewAllNewsUrl   : this.properties.viewAllNewsUrl    || '#',
      viewCalendarUrl  : this.properties.viewCalendarUrl   || '#',
      viewAllEventsUrl : this.properties.viewAllEventsUrl  || '#',
    });
    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: 'NexOps Landing — Property Pane' },
          groups: [
            {
              groupName: 'Hero Banner',
              groupFields: [
                PropertyPaneTextField('heroTitle', {
                  label: 'Hero Title (accent word)',
                  description: 'Shown in green. Default: NexOps',
                  placeholder: 'NexOps',
                }),
                PropertyPaneTextField('heroSubtitle', {
                  label: 'Hero Subtitle',
                  multiline: true,
                  rows: 2,
                  placeholder: 'One team. One goal. Operational excellence across all our data centers.',
                }),
                PropertyPaneTextField('heroBtn1Label', {
                  label: 'Primary Button Label',
                  placeholder: 'Explore Sites',
                }),
                PropertyPaneTextField('exploreSitesUrl', {
                  label: 'Primary Button URL',
                  placeholder: 'https://...',
                }),
                PropertyPaneTextField('heroBtn2Label', {
                  label: 'Secondary Button Label',
                  placeholder: 'Request Portal',
                }),
                PropertyPaneTextField('heroBtn1Url', {
                  label: 'Secondary Button URL',
                  placeholder: 'https://...',
                }),
              ],
            },
            {
              groupName: 'Navigation',
              groupFields: [
                PropertyPaneTextField('navigationListSiteUrl', {
                  label: 'Navigation list site URL (optional)',
                  description: 'Leave empty to use the current site (recommended). Only set this if NexopsNavigation is on a different site than the page.',
                  placeholder: 'https://tenant.sharepoint.com/sites/YourSite',
                }),
                PropertyPaneTextField('navItemsJson', {
                  label: 'Nav Items (JSON)',
                  description: 'Primary source: NexopsNavigation SharePoint list (NavGroup = Sidebar). This JSON is fallback only. Array of { label, key, url }. Leave url empty or "#" to show Under Construction popup.',
                  multiline: true,
                  rows: 10,
                  placeholder: '[{"label":"Overview","key":"home","url":"#"},{"label":"News & Updates","key":"news","url":"/sites/nexops/SitePages"}]',
                }),
              ],
            },
            {
              groupName: 'Quick Links',
              groupFields: [
                PropertyPaneTextField('quickLinksJson', {
                  label: 'Quick Links (JSON)',
                  description: 'Primary source: NexopsNavigation SharePoint list (NavGroup = QuickLinks). This JSON is fallback only. Array of { label, url }. Leave url empty or "#" to show Under Construction popup.',
                  multiline: true,
                  rows: 8,
                  placeholder: '[{"label":"Organization Chart","url":"#"},{"label":"HSE Hub","url":"https://..."}]',
                }),
              ],
            },
            {
              groupName: 'Map Data',
              groupFields: [
                PropertyPaneTextField('dataCenterPortfolioSiteUrl', {
                  label: 'Data Center Portfolio list site URL',
                  description: 'SharePoint site hosting the Data Center Portfolio list (read-only).',
                  placeholder: DEFAULT_DC_PORTFOLIO_SITE_URL,
                }),
              ],
            },
            {
              groupName: 'Links & URLs',
              groupFields: [
                PropertyPaneTextField('requestPortalUrl', {
                  label: 'Request Portal URL',
                  placeholder: 'https://...',
                }),
                PropertyPaneTextField('feedbackUrl', {
                  label: 'Feedback Form URL',
                  placeholder: 'https://...',
                }),
                PropertyPaneTextField('dashboardUrl', {
                  label: '"Go to Dashboard" URL (Operational Snapshot)',
                  placeholder: 'https://...',
                }),
                PropertyPaneTextField('viewMapUrl', {
                  label: '"View Map" URL (Global Sites — leave "#" to open modal)',
                  description: 'Set to "#" to open the map in a popup modal.',
                  placeholder: '#',
                }),
                PropertyPaneTextField('viewAllNewsUrl', {
                  label: '"View All News" URL',
                  placeholder: 'https://...',
                }),
                PropertyPaneTextField('viewAllEventsUrl', {
                  label: '"View All Events" / "View Calendar" URL',
                  placeholder: 'https://...',
                }),
              ],
            },
          ],
        },
      ],
    };
  }
}