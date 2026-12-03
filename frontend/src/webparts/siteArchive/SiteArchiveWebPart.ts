import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import SiteArchive, { type ISiteArchiveProps } from './components/SiteArchive';

/**
 * Used when the Site paths property is empty. The property pane is
 * fiddly to reach and the POC needs a populated dropdown out of the
 * box; setting the property replaces this list entirely.
 */
const DEFAULT_SITE_PATHS = [
  '/sites/DataEraConsultingPvtLtd',
  '/sites/allcompany',
  '/sites/DataEraConsultingPvtLtd-GRC'
];

export interface ISiteArchiveWebPartProps {
  azureFuncBase: string;
  sitePaths: string;
}

export default class SiteArchiveWebPart extends BaseClientSideWebPart<ISiteArchiveWebPartProps> {

  /**
   * Sites the dropdown offers, from the web part property. The current
   * site is always included so the part is usable before anyone edits
   * the page.
   */
  private _getSitePaths(): string[] {
    const configured = (this.properties.sitePaths || '')
      .split(/[\n,]/)
      .map(s => s.trim())
      .filter(s => s.length > 0);

    const paths = configured.length > 0 ? configured : [...DEFAULT_SITE_PATHS];

    const current = this.context.pageContext.web.serverRelativeUrl;

    if (current && paths.indexOf(current) === -1) {
      paths.unshift(current);
    }

    return paths;
  }

  public render(): void {
    const element: React.ReactElement<ISiteArchiveProps> = React.createElement(
      SiteArchive,
      {
        sitePaths: this._getSitePaths(),
        azureFuncBase: this.properties.azureFuncBase
      }
    );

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
          header: { description: 'Site Archive settings' },
          groups: [
            {
              groupName: 'Service',
              groupFields: [
                PropertyPaneTextField('azureFuncBase', {
                  label: 'Azure Function base URL',
                  description: 'Leave blank to use the built-in default.'
                }),
                PropertyPaneTextField('sitePaths', {
                  label: 'Site paths',
                  description:
                    'One server-relative path per line, e.g. /sites/allcompany. The current site is always included.',
                  multiline: true,
                  rows: 5
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
