import { SPHttpClient, type ISPHttpClientOptions, type SPHttpClientResponse } from '@microsoft/sp-http';
import type { ITask, ITaskFields, TaskField } from '../model/tasks';
import {
  type IFormOptions,
  type ITaskList,
  type ITaskService,
  type ITaskVersion,
  TaskConflictError
} from './ITaskService';

/** Internal column names on the Project Task list. Lookups are written through their Id property. */
const COLUMNS: Record<TaskField, string> = {
  title: 'Title',
  projectId: 'ProjectIDId',
  description: 'TaskDescription',
  assigneeId: 'AssignedToId',
  predecessorId: 'PredecessorsId',
  startDate: 'StartDate',
  dueDate: 'DueDate',
  completedDate: 'CompletedDate',
  percentComplete: 'PercentComplete',
  status: 'Status',
  taskStatus: 'TaskStatus',
  priority: 'TaskPriority'
};
const DATE_FIELDS: TaskField[] = ['startDate', 'dueDate', 'completedDate'];
const LOOKUP_FIELDS: TaskField[] = ['projectId', 'assigneeId', 'predecessorId'];

const ITEM_QUERY: string = '$select=Id,ProjectID/ProjectID,AssignedTo/EmployeeName,'
  + Object.values(COLUMNS).join(',') + '&$expand=ProjectID,AssignedTo';

// SP.PermissionKind bits, all in the low word of the permission mask.
const ADD_ITEMS: number = 0x2;
const EDIT_ITEMS: number = 0x4;
const DELETE_ITEMS: number = 0x8;

// The empty odata-version stops SPHttpClient from asking for OData 4, which rejects odata=nometadata.
const READ_HEADERS: Record<string, string> = { Accept: 'application/json;odata=nometadata', 'odata-version': '' };
// SPHttpClient rejects a POST without a Content-Type when odata-version is empty, even if it has no body.
const WRITE_HEADERS: Record<string, string> = { ...READ_HEADERS, 'Content-Type': 'application/json;odata=nometadata' };

interface IItem {
  Id: number;
  ProjectID?: { ProjectID?: string };
  AssignedTo?: { EmployeeName?: string };
  [column: string]: unknown;
}

interface IField {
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

export class SharePointTaskService implements ITaskService {
  private _utcOffsetMinutes: Promise<number> | undefined;
  private _formOptions: Promise<IFormOptions> | undefined;

  public constructor(
    private readonly _client: SPHttpClient,
    private readonly _webUrl: string,
    private readonly _listId: string
  ) { }

  public async getTasks(): Promise<ITaskList> {
    const [items, list, offset] = await Promise.all([
      this._getAll<IItem>(`${this._listUrl}/items?${ITEM_QUERY}&$top=2000`),
      this._getJson<{ EffectiveBasePermissions: { Low: string } }>(`${this._listUrl}?$select=EffectiveBasePermissions`),
      this._getUtcOffset()
    ]);
    const mask: number = Number(list.EffectiveBasePermissions.Low);
    const can = (permission: number): boolean => (mask & permission) !== 0;
    return {
      tasks: items.map(item => toTask(item, offset)),
      permissions: { canAdd: can(ADD_ITEMS), canEdit: can(EDIT_ITEMS), canDelete: can(DELETE_ITEMS) }
    };
  }

  public async getTask(id: number): Promise<ITaskVersion> {
    const [response, offset] = await Promise.all([
      this._get(`${this._itemUrl(id)}?${ITEM_QUERY}`),
      this._getUtcOffset()
    ]);
    const etag: string | null = response.headers.get('ETag');
    if (!etag) throw new Error('SharePoint returned the task without a version, so it can\'t be changed safely.');
    return { task: toTask(await response.json(), offset), etag };
  }

  public getFormOptions(): Promise<IFormOptions> {
    if (!this._formOptions) {
      this._formOptions = this._loadFormOptions().catch(error => {
        this._formOptions = undefined;
        throw error;
      });
    }
    return this._formOptions;
  }

  public async createTask(fields: ITaskFields): Promise<number> {
    const response: SPHttpClientResponse = await this._post(`${this._listUrl}/items`, {
      headers: WRITE_HEADERS,
      body: JSON.stringify(toColumns(fields))
    });
    return (await response.json()).Id;
  }

  public async updateTask(id: number, etag: string, changes: Partial<ITaskFields>): Promise<void> {
    await this._post(this._itemUrl(id), {
      headers: { ...WRITE_HEADERS, 'IF-MATCH': etag, 'X-HTTP-Method': 'MERGE' },
      body: JSON.stringify(toColumns(changes))
    });
  }

  public async recycleTask(id: number, etag: string): Promise<void> {
    // recycle() ignores IF-MATCH, so compare versions first. A change in the moment between
    // the two calls isn't caught, but the task can still be restored from the recycle bin.
    const current: SPHttpClientResponse = await this._get(`${this._itemUrl(id)}?$select=Id`);
    if (current.headers.get('ETag') !== etag) throw new TaskConflictError();
    await this._post(`${this._itemUrl(id)}/recycle()`, { headers: WRITE_HEADERS });
  }

  private get _listUrl(): string {
    return this._listUrlFor(this._listId);
  }

  private _listUrlFor(listId: string): string {
    return `${this._webUrl}/_api/web/lists(guid'${listId.replace(/[{}]/g, '')}')`;
  }

  private _itemUrl(id: number): string {
    return `${this._listUrl}/items(${id})`;
  }

  private async _loadFormOptions(): Promise<IFormOptions> {
    const fields: IField[] = await this._getAll<IField>(
      `${this._listUrl}/fields?$select=InternalName,Required,Choices,DefaultValue,LookupList`);
    const fieldFor = (key: TaskField): IField => {
      const name: string = LOOKUP_FIELDS.includes(key) ? COLUMNS[key].replace(/Id$/, '') : COLUMNS[key];
      const field: IField | undefined = fields.find(f => f.InternalName === name);
      if (!field) throw new Error(`The list has no "${name}" column.`);
      return field;
    };
    const [projects, employees] = await Promise.all([
      this._getAll<{ Id: number; ProjectID?: string; ProjectName?: string }>(
        `${this._listUrlFor(fieldFor('projectId').LookupList || '')}/items?$select=Id,ProjectID,ProjectName&$top=2000`),
      this._getAll<{ Id: number; EmployeeName?: string; ActiveFlag?: boolean }>(
        `${this._listUrlFor(fieldFor('assigneeId').LookupList || '')}/items?$select=Id,EmployeeName,ActiveFlag&$top=2000`)
    ]);
    const choiceFields: TaskField[] = ['status', 'taskStatus', 'priority'];
    return {
      projects: projects
        .filter(p => !!p.ProjectID)
        .map(p => ({ id: p.Id, code: p.ProjectID!, text: [p.ProjectID, p.ProjectName].filter(Boolean).join(' - ') }))
        .sort((a, b) => a.text.localeCompare(b.text)),
      employees: employees
        .filter(e => !!e.EmployeeName)
        .map(e => ({ id: e.Id, text: e.EmployeeName!, active: e.ActiveFlag !== false }))
        .sort((a, b) => a.text.localeCompare(b.text)),
      statuses: fieldFor('status').Choices || [],
      taskStatuses: fieldFor('taskStatus').Choices || [],
      priorities: fieldFor('priority').Choices || [],
      required: (Object.keys(COLUMNS) as TaskField[]).filter(key => fieldFor(key).Required),
      defaults: choiceFields.reduce<Partial<ITaskFields>>(
        (defaults, key) => ({ ...defaults, [key]: fieldFor(key).DefaultValue || '' }), {})
    };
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
    case 412: throw new TaskConflictError();
    case 401:
    case 403: throw new Error('You don\'t have permission to do this. Ask the site owner for access.');
    case 404: throw new Error('SharePoint couldn\'t find this. It may have been deleted.');
    case 429:
    case 503: throw new Error('SharePoint is busy. Wait a moment, then try again.');
  }
  let detail: string = '';
  try {
    const body: { 'odata.error'?: { message?: { value?: string } } } = await response.json();
    detail = body['odata.error']?.message?.value || '';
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

function toTask(item: IItem, utcOffsetMinutes: number): ITask {
  const text = (key: TaskField): string => (item[COLUMNS[key]] as string | null) ?? '';
  const num = (key: TaskField): number | undefined => (item[COLUMNS[key]] as number | null) ?? undefined;
  return {
    id: item.Id,
    title: text('title'),
    projectId: num('projectId'),
    projectCode: item.ProjectID?.ProjectID || '',
    description: text('description'),
    assigneeId: num('assigneeId'),
    assigneeName: item.AssignedTo?.EmployeeName || '',
    predecessorId: num('predecessorId'),
    startDate: toDate(item[COLUMNS.startDate], utcOffsetMinutes),
    dueDate: toDate(item[COLUMNS.dueDate], utcOffsetMinutes),
    completedDate: toDate(item[COLUMNS.completedDate], utcOffsetMinutes),
    percentComplete: num('percentComplete'),
    status: text('status'),
    taskStatus: text('taskStatus'),
    priority: text('priority')
  };
}

// REST clears a column only when it is sent as null.
// eslint-disable-next-line @rushstack/no-new-null
function toColumns(fields: Partial<ITaskFields>): Record<string, string | number | null> {
  const columns: Record<string, string | number | null> = {};
  (Object.keys(COLUMNS) as TaskField[]).filter(key => key in fields).forEach(key => {
    const value: string | number | undefined = fields[key];
    if (value === undefined || value === '') columns[COLUMNS[key]] = null;
    // Without a zone suffix, SharePoint reads the value as midnight in the site's time zone.
    else columns[COLUMNS[key]] = DATE_FIELDS.includes(key) ? `${value}T00:00:00` : value;
  });
  return columns;
}
