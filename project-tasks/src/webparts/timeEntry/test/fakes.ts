import { ConflictError, type IPermissions, type IVersion } from '../../../shared/records';
import { type ITimeEntry, type ITimeFields, type ITimeFilter, workedHours } from '../model/timeEntries';
import type { ITimeOptions, ITimeService } from '../services/ITimeService';

export function makeEntry(overrides: Partial<ITimeEntry> = {}): ITimeEntry {
  return {
    id: 1,
    date: '2026-12-10',
    projectId: 21,
    projectCode: 'PRJ-1001',
    employeeId: 7,
    employeeName: 'Kim Park',
    regular: 8,
    overtime: 1,
    travel: 0.5,
    billable: 8.5,
    laborCost: 320.5,
    ...overrides
  };
}

/** An in-memory list with SharePoint's version checks. */
export class FakeTimeService implements ITimeService {
  public permissions: IPermissions = { canAdd: true, canEdit: true, canDelete: true };
  public filters: ITimeFilter[] = [];
  public updates: Partial<ITimeFields>[] = [];
  private readonly _versions: Map<number, number> = new Map();

  public constructor(public entries: ITimeEntry[]) { }

  public async getPermissions(): Promise<IPermissions> {
    return this.permissions;
  }

  public async getOptions(): Promise<ITimeOptions> {
    return {
      projects: [
        { id: 21, code: 'PRJ-1001', text: 'PRJ-1001 - Harbor roof', status: 'In Progress' },
        { id: 22, code: 'PRJ-1002', text: 'PRJ-1002 - Depot refit', status: 'Completed' }
      ],
      employees: [{ id: 7, text: 'Kim Park', active: true }, { id: 9, text: 'Sam Lee', active: false }],
      required: ['date', 'projectId', 'employeeId', 'regular', 'overtime', 'travel', 'billable', 'laborCost']
    };
  }

  public async getEntries(filter: ITimeFilter): Promise<ITimeEntry[]> {
    this.filters.push(filter);
    return this.entries.filter(e => e.date.startsWith(filter.month)
      && (filter.projectId === undefined || e.projectId === filter.projectId)
      && (filter.employeeId === undefined || e.employeeId === filter.employeeId));
  }

  public async getEntry(id: number): Promise<IVersion<ITimeFields>> {
    return { fields: { ...this.entries.find(e => e.id === id)! }, etag: this._etag(id) };
  }

  public async getDayHours(employeeId: number, date: string, exceptId: number | undefined): Promise<number> {
    return this.entries
      .filter(e => e.employeeId === employeeId && e.date === date && e.id !== exceptId)
      .reduce((sum, e) => sum + workedHours(e), 0);
  }

  public async createEntry(fields: ITimeFields): Promise<number> {
    const id: number = Math.max(0, ...this.entries.map(e => e.id)) + 1;
    this.entries = [makeEntry({ ...fields, id }), ...this.entries];
    return id;
  }

  public async updateEntry(id: number, etag: string, changes: Partial<ITimeFields>): Promise<void> {
    if (etag !== this._etag(id)) throw new ConflictError();
    this.updates.push(changes);
    this.changeAsSomeoneElse(id, changes);
  }

  public async recycleEntry(id: number, etag: string): Promise<void> {
    if (etag !== this._etag(id)) throw new ConflictError();
    this.entries = this.entries.filter(e => e.id !== id);
  }

  public changeAsSomeoneElse(id: number, changes: Partial<ITimeFields>): void {
    this.entries = this.entries.map(e => e.id === id ? { ...e, ...changes } : e);
    this._versions.set(id, (this._versions.get(id) || 1) + 1);
  }

  private _etag(id: number): string {
    return `"time-${id},${this._versions.get(id) || 1}"`;
  }
}
