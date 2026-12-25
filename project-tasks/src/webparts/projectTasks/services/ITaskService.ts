import type { ITask, ITaskFields, TaskField } from '../model/tasks';

export interface IPermissions {
  canAdd: boolean;
  canEdit: boolean;
  canDelete: boolean;
}

export interface ITaskList {
  tasks: ITask[];
  permissions: IPermissions;
}

export interface IOption {
  id: number;
  text: string;
}

export interface IProjectOption extends IOption {
  code: string;
}

export interface IEmployeeOption extends IOption {
  active: boolean;
}

export interface IFormOptions {
  projects: IProjectOption[];
  employees: IEmployeeOption[];
  statuses: string[];
  taskStatuses: string[];
  priorities: string[];
  required: TaskField[];
  defaults: Partial<ITaskFields>;
}

/** A task and the ETag of the version that was read. */
export interface ITaskVersion {
  task: ITask;
  etag: string;
}

export interface ITaskService {
  getTasks(): Promise<ITaskList>;
  getTask(id: number): Promise<ITaskVersion>;
  getFormOptions(): Promise<IFormOptions>;
  createTask(fields: ITaskFields): Promise<number>;
  /** Rejects with TaskConflictError when the task changed since `etag` was read. */
  updateTask(id: number, etag: string, changes: Partial<ITaskFields>): Promise<void>;
  /** Moves the task to the site recycle bin. Rejects with TaskConflictError when it changed since `etag` was read. */
  recycleTask(id: number, etag: string): Promise<void>;
}

// instanceof on this class needs the ES2017 target in tsconfig.json. ES5 output breaks it.
export class TaskConflictError extends Error {
  public constructor() {
    super('Someone else changed this task after you opened it.');
    this.name = 'TaskConflictError';
  }
}
