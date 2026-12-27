import type { IEmployeeOption, IOption, IPermissions, IVersion } from '../../../shared/records';
import type { ITimeEntry, ITimeFields, ITimeFilter, TimeField } from '../model/timeEntries';

export interface IProjectOption extends IOption {
  code: string;
  status: string;
}

export interface ITimeOptions {
  projects: IProjectOption[];
  employees: IEmployeeOption[];
  required: TimeField[];
}

export interface ITimeService {
  getPermissions(): Promise<IPermissions>;
  getOptions(): Promise<ITimeOptions>;
  /** Newest first. */
  getEntries(filter: ITimeFilter): Promise<ITimeEntry[]>;
  getEntry(id: number): Promise<IVersion<ITimeFields>>;
  /** An employee's hours on one date, leaving out the entry being edited. */
  getDayHours(employeeId: number, date: string, exceptId: number | undefined): Promise<number>;
  createEntry(fields: ITimeFields): Promise<number>;
  /** Rejects with ConflictError when the entry changed since `etag` was read. */
  updateEntry(id: number, etag: string, changes: Partial<ITimeFields>): Promise<void>;
  /** Moves the entry to the site recycle bin. Rejects with ConflictError when it changed since `etag` was read. */
  recycleEntry(id: number, etag: string): Promise<void>;
}
