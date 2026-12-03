import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import ArchiveViewer, { type IArchiveViewerProps } from './components/ArchiveViewer';

export interface IArchiveViewerWebPartProps {
  azureFuncBase: string;
}

export default class ArchiveViewerWebPart extends BaseClientSideWebPart<IArchiveViewerWebPartProps> {

  /**
   * Reads the archive id from the page query string. The .url stub written
   * into SharePoint points at ArchiveViewer.aspx?aid=<archiveId>, so the id
   * always arrives this way rather than as a web part property.
   */
  private _getArchiveId(): string {
    const match = /[?&]aid=([^&#]*)/.exec(window.location.search);
    if (match && match[1]) {
      return decodeURIComponent(match[1].replace(/\+/g, ' '));
    }
    return '';
  }

  public render(): void {
    const element: React.ReactElement<IArchiveViewerProps> = React.createElement(
      ArchiveViewer,
      {
        archiveId: this._getArchiveId(),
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
          header: { description: 'Archive Viewer settings' },
          groups: [
            {
              groupName: 'Service',
              groupFields: [
                PropertyPaneTextField('azureFuncBase', {
                  label: 'Azure Function base URL',
                  description: 'Leave blank to use the built-in default.'
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
