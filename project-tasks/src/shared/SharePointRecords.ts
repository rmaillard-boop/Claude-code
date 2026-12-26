import { SPHttpClient, type ISPHttpClientOptions, type SPHttpClientResponse } from '@microsoft/sp-http';
import { ConflictError, type FieldValue, type IEmployeeOption, type IPermissions, type IVersion } from './records';

/** Maps each field to its internal column name and says how its value is stored. */
export type ColumnMap<F> = Record<keyof F, { name: string; type: 'text' | 'number' | 'date' | 'lookup' }>;

export interface IItem {
  Id: number;
  [column: string]: unknown;
}

export interface IColumnInfo {
  InternalName: string;
  Required: boolean;
  Choices?: string[];
  DefaultValue?: string;
  LookupList?: string;
}

interface IPage<T> {
  value: T[];
  'odata.nextLink'?: string;
}

interface ITimeZone {
  Information: { Bias: number; DaylightBias: number };
}

// SP.PermissionKind bits, all in the low word of the permission mask.
const ADD_ITEMS: number = 0x2;
const EDIT_ITEMS: number = 0x4;
const DELETE_ITEMS: number = 0x8;

// The empty odata-version stops SPHttpClient from asking for OData 4, which rejects odata=nometadata.
const READ_HEADERS: Record<string, string> = { Accept: 'application/json;odata=nometadata', 'odata-version': '' };
// SPHttpClient rejects a POST without a Content-Type when odata-version is empty, even if it has no body.
const WRITE_HEADERS: Record<string, string> = { ...READ_HEADERS, 'Content-Type': 'application/json;odata=nometadata' };

/** Reads and writes one SharePoint list as the signed-in user. */
export class SharePointRecords<F extends object> {
  private _utcOffsetMinutes: Promise<number> | undefined;
  private _columnInfo: Promise<Record<keyof F, IColumnInfo>> | undefined;

  /** `lookupText` names the extra lookup columns to read, such as ProjectID/ProjectID. */
  public constructor(
    private readonly _client: SPHttpClient,
    private readonly _webUrl: string,
    private readonly _listId: string,
    private readonly _columns: ColumnMap<F>,
    private readonly _lookupText: string[]
  ) { }

  public get fieldNames(): (keyof F)[] {
    return Object.keys(this._columns) as (keyof F)[];
  }

  /** `filter` is an OData filter. Put the most selective indexed column first, or a large list throttles the query. */
  public async getAll<T>(toRecord: (item: IItem, fields: F) => T, filter?: string): Promise<T[]> {
    const [items, offset] = await Promise.all([
      this._getAll<IItem>(`${this._listUrl}/items?${this._itemQuery}${filter ? `&$filter=${encodeURIComponent(filter)}` : ''}&$top=2000`),
      this._getUtcOffset()
    ]);
    return items.map(item => toRecord(item, this._toFields(item, offset)));
  }

  public async get(id: number): Promise<IVersion<F> & { item: IItem }> {
    const [response, offset] = await Promise.all([
      this._get(`${this._itemUrl(id)}?${this._itemQuery}`),
      this._getUtcOffset()
    ]);
    const etag: string | null = response.headers.get('ETag');
    if (!etag) throw new Error('SharePoint returned the item without a version, so it can\'t be changed safely.');
    const item: IItem = await response.json();
    return { item, fields: this._toFields(item, offset), etag };
  }

  /** `extra` holds raw column values that aren't fields. */
  public async create(fields: F, extra: Record<string, string> = {}): Promise<number> {
    const response: SPHttpClientResponse = await this._post(`${this._listUrl}/items`, {
      headers: WRITE_HEADERS,
      body: JSON.stringify({ ...this._toColumns(fields), ...extra })
    });
    return (await response.json()).Id;
  }

  /** Rejects with ConflictError when the item changed since `etag` was read. */
  public async update(id: number, etag: string, changes: Partial<F>, extra: Record<string, string> = {}): Promise<void> {
    await this._post(this._itemUrl(id), {
      headers: { ...WRITE_HEADERS, 'IF-MATCH': etag, 'X-HTTP-Method': 'MERGE' },
      body: JSON.stringify({ ...this._toColumns(changes), ...extra })
    });
  }

  /** Moves the item to the site recycle bin. Rejects with ConflictError when it changed since `etag` was read. */
  public async recycle(id: number, etag: string): Promise<void> {
    // recycle() ignores IF-MATCH, so compare versions first. A change in the moment between
    // the two calls isn't caught, but the item can still be restored from the recycle bin.
    const current: SPHttpClientResponse = await this._get(`${this._itemUrl(id)}?$select=Id`);
    if (current.headers.get('ETag') !== etag) throw new ConflictError();
    await this._post(`${this._itemUrl(id)}/recycle()`, { headers: WRITE_HEADERS });
  }

  public async getPermissions(): Promise<IPermissions> {
    const list: { EffectiveBasePermissions: { Low: string } } =
      await this._getJson(`${this._listUrl}?$select=EffectiveBasePermissions`);
    const mask: number = Number(list.EffectiveBasePermissions.Low);
    const can = (permission: number): boolean => (mask & permission) !== 0;
    return { canAdd: can(ADD_ITEMS), canEdit: can(EDIT_ITEMS), canDelete: can(DELETE_ITEMS) };
  }

  public getColumnInfo(): Promise<Record<keyof F, IColumnInfo>> {
    if (!this._columnInfo) {
      this._columnInfo = this._loadColumnInfo().catch(error => {
        this._columnInfo = undefined;
        throw error;
      });
    }
    return this._columnInfo;
  }

  public async getRequired(): Promise<(keyof F)[]> {
    const info: Record<keyof F, IColumnInfo> = await this.getColumnInfo();
    return this.fieldNames.filter(key => info[key].Required);
  }

  /** Reads the list that a lookup field points to. */
  public async getLookupItems<T>(field: keyof F, select: string): Promise<T[]> {
    const listId: string = (await this.getColumnInfo())[field].LookupList || '';
    return this._getAll<T>(`${this._listUrlFor(listId)}/items?$select=${select}&$top=2000`);
  }

  public async getEmployees(field: keyof F): Promise<IEmployeeOption[]> {
    const items: { Id: number; EmployeeName?: string; ActiveFlag?: boolean }[] =
      await this.getLookupItems(field, 'Id,EmployeeName,ActiveFlag');
    return items
      .filter(e => !!e.EmployeeName)
      .map(e => ({ id: e.Id, text: e.EmployeeName!, active: e.ActiveFlag !== false }))
      .sort((a, b) => a.text.localeCompare(b.text));
  }

  /** Whether another list on this site, such as /Lists/Invoices, has an item that matches. */
  public async existsIn(listPath: string, filter: string): Promise<boolean> {
    const path: string = new URL(this._webUrl).pathname.replace(/\/$/, '') + listPath;
    const page: IPage<unknown> = await this._getJson(`${this._webUrl}/_api/web/GetList(@list)/items`
      + `?@list='${encodeURIComponent(path)}'&$select=Id&$filter=${encodeURIComponent(filter)}&$top=1`);
    return page.value.length > 0;
  }

  /** An OData filter for the calendar dates from `from` up to, but not including, `before`. */
  public async dateFilter(field: keyof F, from: string, before: string): Promise<string> {
    const offset: number = await this._getUtcOffset();
    const utc = (date: string): string => new Date(Date.parse(date) - offset * 60000).toISOString().replace('.000', '');
    const { name } = this._columns[field];
    return `${name} ge datetime'${utc(from)}' and ${name} lt datetime'${utc(before)}'`;
  }

  private get _listUrl(): string {
    return this._listUrlFor(this._listId);
  }

  private get _itemQuery(): string {
    const lookups: string[] = Array.from(new Set(this._lookupText.map(path => path.split('/')[0])));
    return `$select=${['Id', ...this._lookupText, ...this.fieldNames.map(key => this._property(key))].join(',')}`
      + `&$expand=${lookups.join(',')}`;
  }

  private _listUrlFor(listId: string): string {
    return `${this._webUrl}/_api/web/lists(guid'${listId.replace(/[{}]/g, '')}')`;
  }

  private _itemUrl(id: number): string {
    return `${this._listUrl}/items(${id})`;
  }

  /** Lookups are read and written through their Id property. */
  private _property(key: keyof F): string {
    const { name, type } = this._columns[key];
    return type === 'lookup' ? `${name}Id` : name;
  }

  private _toFields(item: IItem, utcOffsetMinutes: number): F {
    const fields: Partial<Record<keyof F, FieldValue>> = {};
    this.fieldNames.forEach(key => {
      const value: unknown = item[this._property(key)];
      switch (this._columns[key].type) {
        case 'date': fields[key] = toDate(value, utcOffsetMinutes); break;
        case 'text': fields[key] = (value as string | null) ?? ''; break;
        default: fields[key] = (value as number | null) ?? undefined;
      }
    });
    return fields as F;
  }

  // REST clears a column only when it is sent as null.
  private _toColumns(fields: Partial<F>): Record<string, string | number | null> {
    const columns: Record<string, string | number | null> = {};
    this.fieldNames.filter(key => key in fields).forEach(key => {
      const value: FieldValue = fields[key] as FieldValue;
      if (value === undefined || value === '') columns[this._property(key)] = null;
      // Without a zone suffix, SharePoint reads the value as midnight in the site's time zone.
      else columns[this._property(key)] = this._columns[key].type === 'date' ? `${value}T00:00:00` : value;
    });
    return columns;
  }

  private async _loadColumnInfo(): Promise<Record<keyof F, IColumnInfo>> {
    const all: IColumnInfo[] = await this._getAll<IColumnInfo>(
      `${this._listUrl}/fields?$select=InternalName,Required,Choices,DefaultValue,LookupList`);
    return this.fieldNames.reduce((info, key) => {
      const { name } = this._columns[key];
      const column: IColumnInfo | undefined = all.find(f => f.InternalName === name);
      if (!column) throw new Error(`The list has no "${name}" column.`);
      return { ...info, [key]: column };
    }, {} as Record<keyof F, IColumnInfo>);
  }

  private _getUtcOffset(): Promise<number> {
    if (!this._utcOffsetMinutes) {
      this._utcOffsetMinutes = this._getJson<ITimeZone>(`${this._webUrl}/_api/web/RegionalSettings/TimeZone`)
        // Always using the daylight offset moves a winter midnight to 1 AM, which is still the same date.
        .then(zone => -(zone.Information.Bias + zone.Information.DaylightBias))
        .catch(error => {
          this._utcOffsetMinutes = undefined;
          throw error;
        });
    }
    return this._utcOffsetMinutes;
  }

  private async _getAll<T>(url: string): Promise<T[]> {
    const results: T[] = [];
    let next: string | undefined = url;
    while (next) {
      const page: IPage<T> = await this._getJson<IPage<T>>(next);
      results.push(...page.value);
      next = page['odata.nextLink'];
    }
    return results;
  }

  private async _getJson<T>(url: string): Promise<T> {
    return (await this._get(url)).json();
  }

  private async _get(url: string): Promise<SPHttpClientResponse> {
    return ensureOk(await this._client.get(url, SPHttpClient.configurations.v1, { headers: READ_HEADERS }));
  }

  private async _post(url: string, options: ISPHttpClientOptions): Promise<SPHttpClientResponse> {
    return ensureOk(await this._client.post(url, SPHttpClient.configurations.v1, options));
  }
}

async function ensureOk(response: SPHttpClientResponse): Promise<SPHttpClientResponse> {
  if (response.ok) return response;
  switch (response.status) {
    case 412: throw new ConflictError();
    case 401:
    case 403: throw new Error('You don\'t have permission to do this. Ask the site owner for access.');
    case 404: throw new Error('SharePoint couldn\'t find this. It may have been deleted.');
    case 429:
    case 503: throw new Error('SharePoint is busy. Wait a moment, then try again.');
  }
  let detail: string = '';
  try {
    const body: { 'odata.error'?: { code?: string; message?: { value?: string } } } = await response.json();
    const code: string = body['odata.error']?.code || '';
    if (code.includes('SPQueryThrottledException')) {
      detail = 'This matches too many items for SharePoint to read at once. Choose a narrower filter.';
    } else {
      detail = body['odata.error']?.message?.value || '';
    }
  } catch {
    // The body isn't always JSON. The status code is still useful.
  }
  throw new Error(detail || `SharePoint returned an error (${response.status}).`);
}

function toDate(value: unknown, utcOffsetMinutes: number): string {
  return typeof value === 'string' && value
    ? new Date(Date.parse(value) + utcOffsetMinutes * 60000).toISOString().slice(0, 10)
    : '';
}
