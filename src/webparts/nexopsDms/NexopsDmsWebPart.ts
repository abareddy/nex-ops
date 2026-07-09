import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  BaseClientSideWebPart,
  IPropertyPaneConfiguration,
  PropertyPaneTextField,
} from '@microsoft/sp-webpart-base';
import NexopsDms, { INexopsDmsProps } from './components/NexopsDms';

export interface INexopsDmsWebPartProps {
  siteUrl: string;
  activeLibraryUrl: string;
  redlineLibraryUrl: string;
  archiveLibraryUrl: string;
  storageQuotaGB: string;
}

export default class NexopsDmsWebPart extends BaseClientSideWebPart<INexopsDmsWebPartProps> {
  public render(): void {
    const element: React.ReactElement<INexopsDmsProps> = React.createElement(NexopsDms, {
      context: this.context,
      siteUrl: this.properties.siteUrl || this.context.pageContext.web.absoluteUrl,
      activeLibraryUrl: this.properties.activeLibraryUrl || '',
      redlineLibraryUrl: this.properties.redlineLibraryUrl || '',
      archiveLibraryUrl: this.properties.archiveLibraryUrl || '',
      storageQuotaGB: parseFloat(this.properties.storageQuotaGB) || 20,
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
          header: { description: 'DMS Landing Page Configuration' },
          groups: [
            {
              groupName: 'Source Site',
              groupFields: [
                PropertyPaneTextField('siteUrl', {
                  label: 'DMS Site URL (full absolute URL)',
                  description: 'e.g. https://khazna1973.sharepoint.com/sites/Corporate-Dev',
                }),
              ],
            },
            {
              groupName: 'Document Libraries',
              groupFields: [
                PropertyPaneTextField('activeLibraryUrl', {
                  label: 'Active Library (server-relative URL)',
                  description: 'e.g. /sites/Corporate-Dev/KDC/Active',
                }),
                PropertyPaneTextField('redlineLibraryUrl', {
                  label: 'Redline Library (server-relative URL)',
                }),
                PropertyPaneTextField('archiveLibraryUrl', {
                  label: 'Archive Library (server-relative URL)',
                }),
              ],
            },
            {
              groupName: 'Storage',
              groupFields: [
                PropertyPaneTextField('storageQuotaGB', {
                  label: 'Storage target (GB) — until real quota API is wired up',
                  description: 'Used only to render the storage progress bar approximation.',
                }),
              ],
            },
          ],
        },
      ],
    };
  }
}