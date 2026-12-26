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

export interface IListWebPartProps {
  /** ID of the list. When empty, the list at the default address on this site is used. */
  listId?: string;
}

export interface IListWebPartText {
  description: string;
  listLabel: string;
  defaultList: string;
  listNotFound: string;
  /** Labels for the settings that hold links, by property name. */
  links: Record<string, string>;
}

/** What a page's component needs from its web part. */
export interface IPageContext {
  /** Project code or Projects item ID from the page URL. */
  initialProject: string;
  /** Absolute URL of the list folder, without a trailing slash. */
  listUrl: string;
}

interface IListInfo {
  Id: string;
  Title: string;
  RootFolder: { ServerRelativeUrl: string };
}

const LIST_FIELDS: string = '$select=Id,Title,RootFolder/ServerRelativeUrl&$expand=RootFolder';

/** A web part that shows one list. It finds the list by address or ID, so renaming the list is safe. */
export abstract class ListWebPart<P extends IListWebPartProps> extends BaseClientSideWebPart<P> {
  private _root: Root | undefined;
  private _list: IListInfo | undefined;
  private _content: ((page: IPageContext) => React.ReactElement) | undefined;
  private _listOptions: IPropertyPaneDropdownOption[] = [];

  protected abstract readonly defaultListPath: string;
  protected abstract readonly text: IListWebPartText;

  /** Creates the list's service once, and returns a function that renders with it. */
  protected abstract connect(webUrl: string, listId: string): (page: IPageContext) => React.ReactElement;

  public render(): void {
    if (!this._root) this._root = createRoot(this.domElement);
    if (!this._list || !this._content) {
      this._root.render(React.createElement('p', undefined, this.text.listNotFound));
      return;
    }
    this._root.render(React.createElement(React.Fragment, { key: this._list.Id }, this._content({
      initialProject: new URLSearchParams(window.location.search).get('ProjectID') || '',
      listUrl: window.location.origin + encodeURI(this._list.RootFolder.ServerRelativeUrl)
    })));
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
      { key: '', text: this.text.defaultList },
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
        header: { description: this.text.description },
        groups: [{
          groupFields: [
            PropertyPaneDropdown('listId', {
              label: this.text.listLabel,
              options: this._listOptions,
              selectedKey: this.properties.listId || ''
            }),
            ...Object.entries(this.text.links).map(([property, label]) => PropertyPaneTextField(property, { label }))
          ]
        }]
      }]
    };
  }

  private async _connectList(): Promise<void> {
    const web = this.context.pageContext.web;
    const path: string = web.serverRelativeUrl.replace(/\/$/, '') + this.defaultListPath;
    this._list = await this._getJson<IListInfo>(this.properties.listId
      ? `/_api/web/lists(guid'${encodeURIComponent(this.properties.listId)}')?${LIST_FIELDS}`
      : `/_api/web/GetList(@list)?@list='${encodeURIComponent(path)}'&${LIST_FIELDS}`);
    this._content = this._list && this.connect(web.absoluteUrl, this._list.Id);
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
