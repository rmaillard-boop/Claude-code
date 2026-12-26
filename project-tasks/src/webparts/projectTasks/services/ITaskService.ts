import type { IEmployeeOption, IOption, IPermissions } from '../../../shared/records';
import type { ITask, ITaskFields, TaskField } from '../model/tasks';

export { ConflictError as TaskConflictError } from '../../../shared/records';
export type { IPermissions } from '../../../shared/records';

export interface ITaskList {
  tasks: ITask[];
  permissions: IPermissions;
}

export interface IProjectOption extends IOption {
  code: string;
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
