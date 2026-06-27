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
const DEFAULT_COST_INTELLIGENCE_URL: string = 'https://witty-desert-0cd71220f.7.azurestaticapps.net';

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

  private _closePanel(): void {
    if (this._panelDiv) {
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

    this.raiseOnChange();
  }
}