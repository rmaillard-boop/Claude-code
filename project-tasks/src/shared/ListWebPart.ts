import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  type IPropertyPaneDropdownOption,
  type IPropertyPaneField,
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

/** Another list that the web part uses. */
export interface IOtherList {
  /** The web part property that holds the chosen list's ID. */
  property: string;
  defaultPath: string;
  label: string;
  defaultText: string;
}

export interface IConnectedList {
  id: string;
  url: string;
}

interface IListInfo {
  Id: string;
  Title: string;
  RootFolder: { ServerRelativeUrl: string };
}

const LIST_FIELDS: string = '$select=Id,Title,RootFolder/ServerRelativeUrl&$expand=RootFolder';

/** A web part for one list, and any others it needs. It finds the list by address or ID, so renaming the list is safe. */
export abstract class ListWebPart<P extends IListWebPartProps> extends BaseClientSideWebPart<P> {
  private _root: Root | undefined;
  private _list: IListInfo | undefined;
  private _content: ((page: IPageContext) => React.ReactElement) | undefined;
  /** Changes when a list setting does, so that the screens start again with their new services. */
  private _connections: number = 0;
  private _listOptions: IPropertyPaneDropdownOption[] = [];

  protected abstract readonly defaultListPath: string;
  protected abstract readonly text: IListWebPartText;
  protected readonly otherLists: IOtherList[] = [];

  /**
   * Creates the services once, and returns a function that renders with them.
   * `others` follows `otherLists`, and has undefined for a list that couldn't be opened.
   */
  protected abstract connect(webUrl: string, listId: string, others: (IConnectedList | undefined)[]): (page: IPageContext) => React.ReactElement;

  public render(): void {
    if (!this._root) this._root = createRoot(this.domElement);
    if (!this._list || !this._content) {
      this._root.render(React.createElement('p', undefined, this.text.listNotFound));
      return;
    }
    this._root.render(React.createElement(React.Fragment, { key: this._connections }, this._content({
      initialProject: new URLSearchParams(window.location.search).get('ProjectID') || '',
      listUrl: urlOf(this._list)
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
    this._listOptions = (lists ? lists.value : []).map(list => ({ key: list.Id, text: list.Title }));
    this.context.propertyPane.refresh();
  }

  protected onPropertyPaneFieldChanged(path: string, oldValue: unknown, newValue: unknown): void {
    super.onPropertyPaneFieldChanged(path, oldValue, newValue);
    if (path === 'listId' || this.otherLists.some(list => list.property === path)) {
      this._connectList().then(() => this.render(), () => this.render());
    }
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [{
        header: { description: this.text.description },
        groups: [{
          groupFields: [
            this._listField('listId', this.text.listLabel, this.text.defaultList),
            ...this.otherLists.map(list => this._listField(list.property, list.label, list.defaultText)),
            ...Object.entries(this.text.links).map(([property, label]) => PropertyPaneTextField(property, { label }))
          ]
        }]
      }]
    };
  }

  private _listField(property: string, label: string, defaultText: string): IPropertyPaneField<unknown> {
    return PropertyPaneDropdown(property, {
      label,
      options: [{ key: '', text: defaultText }, ...this._listOptions],
      selectedKey: this._chosenId(property) || ''
    });
  }

  private _chosenId(property: string): string | undefined {
    return (this.properties as unknown as Record<string, string | undefined>)[property];
  }

  private async _connectList(): Promise<void> {
    const [list, ...others]: (IListInfo | undefined)[] = await Promise.all([
      this._findList(this.properties.listId, this.defaultListPath),
      // A list that can't be opened only affects the screens that use it.
      ...this.otherLists.map(other =>
        this._findList(this._chosenId(other.property), other.defaultPath).catch(() => undefined))
    ]);
    this._list = list;
    this._content = list && this.connect(this.context.pageContext.web.absoluteUrl, list.Id,
      others.map(other => other && { id: other.Id, url: urlOf(other) }));
    this._connections++;
  }

  private _findList(id: string | undefined, defaultPath: string): Promise<IListInfo | undefined> {
    const path: string = this.context.pageContext.web.serverRelativeUrl.replace(/\/$/, '') + defaultPath;
    return this._getJson<IListInfo>(id
      ? `/_api/web/lists(guid'${encodeURIComponent(id)}')?${LIST_FIELDS}`
      : `/_api/web/GetList(@list)?@list='${encodeURIComponent(path)}'&${LIST_FIELDS}`);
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

function urlOf(list: IListInfo): string {
  return window.location.origin + encodeURI(list.RootFolder.ServerRelativeUrl);
}
