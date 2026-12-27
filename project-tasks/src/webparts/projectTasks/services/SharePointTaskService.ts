import type { SPHttpClient } from '@microsoft/sp-http';
import { type ColumnMap, type IItem, SharePointRecords } from '../../../shared/SharePointRecords';
import type { ITask, ITaskFields } from '../model/tasks';
import type { IFormOptions, ITaskList, ITaskService, ITaskVersion } from './ITaskService';

/** Internal column names on the Project Task list. */
const COLUMNS: ColumnMap<ITaskFields> = {
  title: { name: 'Title', type: 'text' },
  projectId: { name: 'ProjectID', type: 'lookup' },
  description: { name: 'TaskDescription', type: 'text' },
  assigneeId: { name: 'AssignedTo', type: 'lookup' },
  predecessorId: { name: 'Predecessors', type: 'lookup' },
  startDate: { name: 'StartDate', type: 'date' },
  dueDate: { name: 'DueDate', type: 'date' },
  completedDate: { name: 'CompletedDate', type: 'date' },
  percentComplete: { name: 'PercentComplete', type: 'number' },
  status: { name: 'Status', type: 'text' },
  taskStatus: { name: 'TaskStatus', type: 'text' },
  priority: { name: 'TaskPriority', type: 'text' }
};

export class SharePointTaskService implements ITaskService {
  private readonly _records: SharePointRecords<ITaskFields>;
  private _formOptions: Promise<IFormOptions> | undefined;

  public constructor(client: SPHttpClient, webUrl: string, listId: string) {
    this._records = new SharePointRecords(client, webUrl, listId, COLUMNS, ['ProjectID/ProjectID', 'AssignedTo/EmployeeName']);
  }

  public async getTasks(): Promise<ITaskList> {
    const [tasks, permissions] = await Promise.all([this._records.getAll(toTask), this._records.getPermissions()]);
    return { tasks, permissions };
  }

  public async getTask(id: number): Promise<ITaskVersion> {
    const { item, fields, etag } = await this._records.get(id);
    return { task: toTask(item, fields), etag };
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

  public createTask(fields: ITaskFields): Promise<number> {
    return this._records.create(fields);
  }

  public updateTask(id: number, etag: string, changes: Partial<ITaskFields>): Promise<void> {
    return this._records.update(id, etag, changes);
  }

  public recycleTask(id: number, etag: string): Promise<void> {
    return this._records.recycle(id, etag);
  }

  private async _loadFormOptions(): Promise<IFormOptions> {
    const [info, required, projects, employees] = await Promise.all([
      this._records.getColumnInfo(),
      this._records.getRequired(),
      this._records.getLookupItems<{ Id: number; ProjectID?: string; ProjectName?: string }>('projectId', 'Id,ProjectID,ProjectName'),
      this._records.getEmployees('assigneeId')
    ]);
    return {
      projects: projects
        .filter(p => !!p.ProjectID)
        .map(p => ({ id: p.Id, code: p.ProjectID!, text: [p.ProjectID, p.ProjectName].filter(Boolean).join(' - ') }))
        .sort((a, b) => a.text.localeCompare(b.text)),
      employees,
      statuses: info.status.Choices || [],
      taskStatuses: info.taskStatus.Choices || [],
      priorities: info.priority.Choices || [],
      required,
      defaults: {
        status: info.status.DefaultValue || '',
        taskStatus: info.taskStatus.DefaultValue || '',
        priority: info.priority.DefaultValue || ''
      }
    };
  }
}

function toTask(item: IItem, fields: ITaskFields): ITask {
  return {
    ...fields,
    id: item.Id,
    projectCode: (item.ProjectID as { ProjectID?: string } | undefined)?.ProjectID || '',
    assigneeName: (item.AssignedTo as { EmployeeName?: string } | undefined)?.EmployeeName || ''
  };
}
