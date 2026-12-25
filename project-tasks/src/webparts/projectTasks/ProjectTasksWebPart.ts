import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  type IPropertyPaneDropdownOption,
  PropertyPaneDropdown,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPHttpClient, type SPHttpClientResponse } from '@microsoft/sp-http';

import * as strings from 'ProjectTasksWebPartStrings';
import type { IProjectTasksProps } from './components/IProjectTasksProps';
import { ProjectTasks } from './components/ProjectTasks';
import { SharePointTaskService } from './services/SharePointTaskService';

export interface IProjectTasksWebPartProps {
  /** ID of the task list. When empty, the list at Lists/Project Task on this site is used. */
  listId?: string;
  dashboardUrl?: string;
  timeEntryUrl?: string;
}

interface IListInfo {
  Id: string;
  Title: string;
  RootFolder: { ServerRelativeUrl: string };
}

const DEFAULT_LIST_PATH: string = '/Lists/Project Task';
const LIST_FIELDS: string = '$select=Id,Title,RootFolder/ServerRelativeUrl&$expand=RootFolder';

export default class ProjectTasksWebPart extends BaseClientSideWebPart<IProjectTasksWebPartProps> {
  private _root: Root | undefined;
  private _list: IListInfo | undefined;
  private _service: SharePointTaskService | undefined;
  private _listOptions: IPropertyPaneDropdownOption[] = [];

  public render(): void {
    if (!this._root) this._root = createRoot(this.domElement);
    if (!this._list || !this._service) {
      this._root.render(React.createElement('p', undefined, strings.ListNotFound));
      return;
    }
    const element: React.ReactElement<IProjectTasksProps> = React.createElement(ProjectTasks, {
      key: this._list.Id,
      service: this._service,
      initialProject: new URLSearchParams(window.location.search).get('ProjectID') || '',
      listUrl: window.location.origin + encodeURI(this._list.RootFolder.ServerRelativeUrl),
      dashboardUrl: safeUrl(this.properties.dashboardUrl),
      timeEntryUrl: safeUrl(this.properties.timeEntryUrl)
    });
    this._root.render(element);
  }

  protected async onInit(): Promise<void> {
    await super.onInit();
    await this._connectList();
  }

  protected onDispose(): void {
    this._root?.unmount();
    this._root = undefined;
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected async onPropertyPaneConfigurationStart(): Promise<void> {
    if (this._listOptions.length) return;
    const lists: { value: IListInfo[] } | undefined = await this._getJson(
      `/_api/web/lists?$filter=Hidden eq false and BaseType eq 0&${LIST_FIELDS}`);
    this._listOptions = [
      { key: '', text: strings.DefaultList },
      ...(lists ? lists.value : []).map(list => ({ key: list.Id, text: list.Title }))
    ];
    this.context.propertyPane.refresh();
  }

  protected onPropertyPaneFieldChanged(path: string, oldValue: unknown, newValue: unknown): void {
    super.onPropertyPaneFieldChanged(path, oldValue, newValue);
    if (path === 'listId') {
      this._connectList().then(() => this.render(), () => this.render());
    }
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [{
        header: { description: strings.PropertyPaneDescription },
        groups: [{
          groupFields: [
            PropertyPaneDropdown('listId', {
              label: strings.ListLabel,
              options: this._listOptions,
              selectedKey: this.properties.listId || ''
            }),
            PropertyPaneTextField('dashboardUrl', { label: strings.DashboardUrlLabel }),
            PropertyPaneTextField('timeEntryUrl', { label: strings.TimeEntryUrlLabel })
          ]
        }]
      }]
    };
  }

  private async _connectList(): Promise<void> {
    const web = this.context.pageContext.web;
    const path: string = web.serverRelativeUrl.replace(/\/$/, '') + DEFAULT_LIST_PATH;
    this._list = await this._getJson<IListInfo>(this.properties.listId
      ? `/_api/web/lists(guid'${encodeURIComponent(this.properties.listId)}')?${LIST_FIELDS}`
      : `/_api/web/GetList(@list)?@list='${encodeURIComponent(path)}'&${LIST_FIELDS}`);
    this._service = this._list
      && new SharePointTaskService(this.context.spHttpClient, web.absoluteUrl, this._list.Id);
  }

  private async _getJson<T>(path: string): Promise<T | undefined> {
    const response: SPHttpClientResponse = await this.context.spHttpClient.get(
      this.context.pageContext.web.absoluteUrl + path,
      SPHttpClient.configurations.v1,
      { headers: { Accept: 'application/json;odata=nometadata', 'odata-version': '' } }
    );
    return response.ok ? response.json() : undefined;
  }
}

/** Page authors type these links, so only site-relative and HTTPS addresses are rendered. */
function safeUrl(url: string | undefined): string | undefined {
  return url && /^(https:\/\/|\/(?!\/))/i.test(url.trim()) ? url.trim() : undefined;
}
