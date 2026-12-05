import { Log } from '@microsoft/sp-core-library';
import {
  BaseListViewCommandSet,
  type Command,
  type IListViewCommandSetExecuteEventParameters,
  type ListViewStateChangedEventArgs
} from '@microsoft/sp-listview-extensibility';
import * as React from 'react';
import * as ReactDOM from 'react-dom';
import VersionPanel from '../../components/VersionPanel';
import SiteSavingsPanel from '../../components/SiteSavingsPanel';
import ArchiveFilePanel from '../../components/ArchiveFilePanel';

/**
 * If your command set uses the ClientSideComponentProperties JSON input,
 * it will be deserialized into the BaseExtension.properties object.
 * You can define an interface to describe it.
 */
export interface IVersionHistoryCommandSetCommandSetProperties {
  azureFuncBase: string;
  costIntelligenceUrl?: string;
}

const LOG_SOURCE: string = 'VersionHistoryCommandSetCommandSet';

// Default external dashboard URL. The Cost Intelligence button opens this
// page directly (new tab). Loading the dashboard as its own page — rather
// than an inline blob/iframe inside SharePoint — avoids SharePoint Online's
// page CSP, which blocks the dashboard's inline scripts + Chart.js.
// Override via the costIntelligenceUrl ClientSideComponentProperties value.
const DEFAULT_COST_INTELLIGENCE_URL: string = 'https://storageiq-client.azurewebsites.net/siteexplorer.html';

export default class VersionHistoryCommandSetCommandSet extends BaseListViewCommandSet<IVersionHistoryCommandSetCommandSetProperties> {

  private _panelDiv: HTMLDivElement | undefined;

  public onInit(): Promise<void> {
    Log.info(LOG_SOURCE, 'Initialized VersionHistoryCommandSetCommandSet');

    // COMMAND_1 (per-file) hidden until exactly 1 row is selected
    const compareOneCommand: Command = this.tryGetCommand('COMMAND_1');
    if (compareOneCommand) compareOneCommand.visible = false;

    // COMMAND_2 (site-wide) is always visible
    const siteCommand: Command = this.tryGetCommand('COMMAND_2');
    if (siteCommand) siteCommand.visible = true;

    // COMMAND_3 (cost intelligence dashboard) is always visible
    const costCommand: Command = this.tryGetCommand('COMMAND_3');
    if (costCommand) costCommand.visible = true;

    // COMMAND_4 (per-file archive) hidden until exactly 1 non-stub row is selected
    const archiveFileCommand: Command = this.tryGetCommand('COMMAND_4');
    if (archiveFileCommand) archiveFileCommand.visible = false;

    this.context.listView.listViewStateChangedEvent.add(this, this._onListViewStateChanged);

    return Promise.resolve();
  }

  public onExecute(event: IListViewCommandSetExecuteEventParameters): void {
    switch (event.itemId) {
      case 'COMMAND_1': {
        const selectedRow = event.selectedRows[0];
        const fileName = selectedRow
          ? (selectedRow.getValueByName('FileLeafRef') as string)
          : 'file';
        this._openPanel(fileName);
        break;
      }
      case 'COMMAND_2': {
        this._openSitePanel();
        break;
      }
      case 'COMMAND_3': {
        this._openCostIntelligencePanel();
        break;
      }
      case 'COMMAND_4': {
        const archiveRow = event.selectedRows[0];
        if (!archiveRow) break;
        const archiveFileName = archiveRow.getValueByName('FileLeafRef') as string;
        // The archivefile endpoint keys off the Graph driveItem ID, but a list
        // row only exposes the SharePoint list item ID. The panel resolves one
        // to the other via SharePoint REST.
        const listItemId = Number(archiveRow.getValueByName('ID'));
        this._openArchiveFilePanel(archiveFileName, listItemId);
        break;
      }
      default:
        throw new Error('Unknown command');
    }
  }

  private _openPanel(fileName: string): void {
    if (!this._panelDiv) {
      this._panelDiv = document.createElement('div');
      document.body.appendChild(this._panelDiv);
    }
    const element = React.createElement(VersionPanel, {
      fileName: fileName,
      onDismiss: () => this._closePanel(),
      azureFuncBase: this.properties.azureFuncBase
    });
    // eslint-disable-next-line @microsoft/spfx/pair-react-dom-render-unmount -- unmounted in _closePanel()
    ReactDOM.render(element, this._panelDiv);
  }

  private _openSitePanel(): void {
    if (!this._panelDiv) {
      this._panelDiv = document.createElement('div');
      document.body.appendChild(this._panelDiv);
    }
    const element = React.createElement(SiteSavingsPanel, {
      siteName: this.context.pageContext.web.title || 'This site',
      onDismiss: () => this._closePanel(),
      azureFuncBase: this.properties.azureFuncBase
    });
    // eslint-disable-next-line @microsoft/spfx/pair-react-dom-render-unmount -- unmounted in _closePanel()
    ReactDOM.render(element, this._panelDiv);
  }

  private _openCostIntelligencePanel(): void {
    // Open the dashboard as its own page in a new tab. Navigating to the
    // external URL (rather than rendering it in an inline iframe/modal)
    // sidesteps SharePoint Online's page CSP, which blocks the dashboard's
    // inline scripts + Chart.js. URL comes from properties, falling back to
    // the bundled default so a missing/cached property can't break it.
    const url = this.properties.costIntelligenceUrl || DEFAULT_COST_INTELLIGENCE_URL;
    window.open(url, '_blank', 'noopener,noreferrer');
  }

  private _openArchiveFilePanel(fileName: string, listItemId: number): void {
    if (!this._panelDiv) {
      this._panelDiv = document.createElement('div');
      document.body.appendChild(this._panelDiv);
    }
    const element = React.createElement(ArchiveFilePanel, {
      fileName: fileName,
      listItemId: listItemId,
      listTitle: this.context.pageContext.list?.title || 'Documents',
      webAbsoluteUrl: this.context.pageContext.web.absoluteUrl,
      spHttpClient: this.context.spHttpClient,
      onDismiss: () => this._closePanel(),
      azureFuncBase: this.properties.azureFuncBase
    });
    // eslint-disable-next-line @microsoft/spfx/pair-react-dom-render-unmount -- unmounted in _closePanel()
    ReactDOM.render(element, this._panelDiv);
  }

  private _closePanel(): void {
    if (this._panelDiv) {
      // eslint-disable-next-line @microsoft/spfx/pair-react-dom-render-unmount -- paired with the render calls in _openPanel()/_openSitePanel()/_openArchiveFilePanel()
      ReactDOM.unmountComponentAtNode(this._panelDiv);
    }
  }

  private _onListViewStateChanged = (args: ListViewStateChangedEventArgs): void => {
    Log.info(LOG_SOURCE, 'List view state changed');

    const compareOneCommand: Command = this.tryGetCommand('COMMAND_1');
    if (compareOneCommand) {
      // This command should be hidden unless exactly one row is selected.
      compareOneCommand.visible = this.context.listView.selectedRows?.length === 1;
    }

    const archiveFileCommand: Command = this.tryGetCommand('COMMAND_4');
    if (archiveFileCommand) {
      // Visible only for exactly one selected row that is not already an
      // archive stub - re-archiving a .url stub is rejected by the backend.
      const rows = this.context.listView.selectedRows;
      if (rows?.length === 1) {
        const name = ((rows[0].getValueByName('FileLeafRef') as string) || '').toLowerCase();
        const isStub = name.length > 4 && name.substring(name.length - 4) === '.url';
        archiveFileCommand.visible = name.length > 0 && !isStub;
      } else {
        archiveFileCommand.visible = false;
      }
    }

    this.raiseOnChange();
  }
}