import { ConflictError, type IPermissions, type IVersion } from '../../../shared/records';
import type { IProject, IProjectFields } from '../model/projects';
import type { IProjectList, IProjectOptions, IProjectService } from '../services/IProjectService';

export function makeProject(overrides: Partial<IProject> = {}): IProject {
  return {
    id: 21,
    code: 'PRJ-2030-021',
    name: 'Harbor roof',
    type: 'Repair',
    contractType: 'Fixed Price',
    customerId: 3,
    customerName: 'Harbor Trust',
    managerId: 7,
    managerName: 'Kim Park',
    estimatorId: 8,
    estimatorName: 'Ana Ortiz',
    startDate: '2026-03-02',
    endDate: '2099-01-11',
    status: 'In Progress',
    budgetRevenue: 250000,
    budgetCost: 190000,
    ...overrides
  };
}

/** An in-memory list with SharePoint's version checks. */
export class FakeProjectService implements IProjectService {
  public permissions: IPermissions = { canAdd: true, canEdit: true, canDelete: true };
  public usage: string[] = [];
  public usageError: string = '';
  public updates: Partial<IProjectFields>[] = [];
  private readonly _versions: Map<number, number> = new Map();

  public constructor(public projects: IProject[]) { }

  public async getProjects(): Promise<IProjectList> {
    return { projects: this.projects.map(p => ({ ...p })), permissions: this.permissions };
  }

  public async getProject(id: number): Promise<IVersion<IProjectFields>> {
    return { fields: { ...this.projects.find(p => p.id === id)! }, etag: this._etag(id) };
  }

  public async getOptions(): Promise<IProjectOptions> {
    return {
      customers: [{ id: 3, text: 'Harbor Trust', active: true }, { id: 4, text: 'Old Depot', active: false }],
      employees: [{ id: 7, text: 'Kim Park', active: true }, { id: 8, text: 'Ana Ortiz', active: true }],
      types: ['Repair', 'Replacement'],
      contractTypes: ['Fixed Price', 'Cost Plus'],
      statuses: ['Cancelled', 'Completed', 'In Progress', 'On Hold', 'Planned'],
      required: ['code', 'name', 'type', 'contractType', 'customerId', 'managerId', 'estimatorId', 'startDate', 'status', 'budgetRevenue', 'budgetCost'],
      defaults: { status: 'Planned', type: 'Repair', contractType: 'Fixed Price' }
    };
  }

  public async createProject(fields: IProjectFields): Promise<number> {
    this.projects.push(makeProject({ ...fields, id: 99 }));
    return 99;
  }

  public async updateProject(id: number, etag: string, changes: Partial<IProjectFields>): Promise<void> {
    if (etag !== this._etag(id)) throw new ConflictError();
    this.updates.push(changes);
    this.changeAsSomeoneElse(id, changes);
  }

  public async getUsage(): Promise<string[]> {
    if (this.usageError) throw new Error(this.usageError);
    return this.usage;
  }

  public async recycleProject(id: number, etag: string): Promise<void> {
    if (etag !== this._etag(id)) throw new ConflictError();
    this.projects = this.projects.filter(p => p.id !== id);
  }

  public changeAsSomeoneElse(id: number, changes: Partial<IProjectFields>): void {
    this.projects = this.projects.map(p => p.id === id ? { ...p, ...changes } : p);
    this._versions.set(id, (this._versions.get(id) || 1) + 1);
  }

  private _etag(id: number): string {
    return `"project-${id},${this._versions.get(id) || 1}"`;
  }
}
