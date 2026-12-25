import type { ITask, ITaskFields } from '../model/tasks';
import {
  type IFormOptions,
  type IPermissions,
  type ITaskList,
  type ITaskService,
  type ITaskVersion,
  TaskConflictError
} from '../services/ITaskService';

export function makeTask(overrides: Partial<ITask> = {}): ITask {
  return {
    id: 1,
    title: 'Inspect flashing',
    projectId: 21,
    projectCode: 'PRJ-1001',
    description: '',
    assigneeId: 7,
    assigneeName: 'Kim Park',
    predecessorId: undefined,
    startDate: '',
    dueDate: '',
    completedDate: '',
    percentComplete: 0,
    status: 'Scheduled',
    taskStatus: 'Not Started',
    priority: 'Normal',
    ...overrides
  };
}

/** An in-memory list with SharePoint's version checks. */
export class FakeTaskService implements ITaskService {
  public permissions: IPermissions = { canAdd: true, canEdit: true, canDelete: true };
  public updates: Partial<ITaskFields>[] = [];
  public failNext: string = '';
  private readonly _versions: Map<number, number> = new Map();

  public constructor(public tasks: ITask[]) { }

  public async getTasks(): Promise<ITaskList> {
    this._failIfAsked();
    return { tasks: this.tasks.map(t => ({ ...t })), permissions: this.permissions };
  }

  public async getTask(id: number): Promise<ITaskVersion> {
    const task: ITask | undefined = this.tasks.find(t => t.id === id);
    if (!task) throw new Error('SharePoint couldn\'t find this. It may have been deleted.');
    return { task: { ...task }, etag: this._etag(id) };
  }

  public async getFormOptions(): Promise<IFormOptions> {
    return {
      projects: [
        { id: 21, code: 'PRJ-1001', text: 'PRJ-1001 - Harbor roof' },
        { id: 22, code: 'PRJ-1002', text: 'PRJ-1002 - Depot refit' }
      ],
      employees: [
        { id: 7, text: 'Kim Park', active: true },
        { id: 8, text: 'Ana Ortiz', active: true },
        { id: 9, text: 'Sam Lee', active: false }
      ],
      statuses: ['Scheduled', 'In Progress', 'Overdue', 'Completed', 'On Hold'],
      taskStatuses: ['Not Started', 'In Progress', 'Completed', 'Deferred', 'Waiting on someone else'],
      priorities: ['High', 'Normal', 'Low'],
      required: ['projectId', 'assigneeId', 'status'],
      defaults: { status: 'Scheduled', taskStatus: 'Not Started', priority: 'Normal' }
    };
  }

  public async createTask(fields: ITaskFields): Promise<number> {
    this._failIfAsked();
    const id: number = Math.max(0, ...this.tasks.map(t => t.id)) + 1;
    this.tasks.push(makeTask({ ...fields, id }));
    return id;
  }

  public async updateTask(id: number, etag: string, changes: Partial<ITaskFields>): Promise<void> {
    this._failIfAsked();
    if (etag !== this._etag(id)) throw new TaskConflictError();
    this.updates.push(changes);
    this.changeAsSomeoneElse(id, changes);
  }

  public async recycleTask(id: number, etag: string): Promise<void> {
    this._failIfAsked();
    if (etag !== this._etag(id)) throw new TaskConflictError();
    this.tasks = this.tasks.filter(t => t.id !== id);
  }

  public changeAsSomeoneElse(id: number, changes: Partial<ITaskFields>): void {
    this.tasks = this.tasks.map(t => t.id === id ? { ...t, ...changes } : t);
    this._versions.set(id, (this._versions.get(id) || 1) + 1);
  }

  private _etag(id: number): string {
    return `"task-${id},${this._versions.get(id) || 1}"`;
  }

  private _failIfAsked(): void {
    const message: string = this.failNext;
    this.failNext = '';
    if (message) throw new Error(message);
  }
}
