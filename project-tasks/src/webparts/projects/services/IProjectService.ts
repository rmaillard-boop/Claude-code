import type { IEmployeeOption, IOption, IPermissions, IVersion } from '../../../shared/records';
import type { IProject, IProjectFields, ProjectField } from '../model/projects';

export interface IProjectList {
  projects: IProject[];
  permissions: IPermissions;
}

export interface IProjectOptions {
  customers: (IOption & { active: boolean })[];
  employees: IEmployeeOption[];
  types: string[];
  contractTypes: string[];
  statuses: string[];
  required: ProjectField[];
  defaults: Partial<IProjectFields>;
}

export interface IProjectService {
  getProjects(): Promise<IProjectList>;
  getProject(id: number): Promise<IVersion<IProjectFields>>;
  getOptions(): Promise<IProjectOptions>;
  createProject(fields: IProjectFields): Promise<number>;
  /** Rejects with ConflictError when the project changed since `etag` was read. */
  updateProject(id: number, etag: string, changes: Partial<IProjectFields>): Promise<void>;
  /** The kinds of records that belong to the project, such as "tasks". Rejects when any of them can't be checked. */
  getUsage(id: number): Promise<string[]>;
  /** Moves the project to the site recycle bin. Rejects when it is in use, or changed since `etag` was read. */
  recycleProject(id: number, etag: string): Promise<void>;
}
