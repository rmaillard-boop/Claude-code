import type { SPHttpClient } from '@microsoft/sp-http';
import type { IPermissions, IVersion } from '../../../shared/records';
import { type ColumnMap, type IItem, SharePointRecords } from '../../../shared/SharePointRecords';
import type { IProject, IProjectFields } from '../model/projects';
import type { IProjectList, IProjectOptions, IProjectService } from './IProjectService';

/** Internal column names on the Projects list. */
const COLUMNS: ColumnMap<IProjectFields> = {
  code: { name: 'ProjectID', type: 'text' },
  name: { name: 'ProjectName', type: 'text' },
  type: { name: 'ProjectType', type: 'text' },
  contractType: { name: 'ContractType', type: 'text' },
  customerId: { name: 'Customer_x0020_Name', type: 'lookup' },
  managerId: { name: 'Project_x0020_Manager', type: 'lookup' },
  estimatorId: { name: 'NewEstimator', type: 'lookup' },
  startDate: { name: 'StartDate', type: 'date' },
  endDate: { name: 'EndDate', type: 'date' },
  status: { name: 'Status', type: 'text' },
  budgetRevenue: { name: 'BudgetRevenue', type: 'number' },
  budgetCost: { name: 'BudgetCost', type: 'number' }
};

/**
 * Lists that refer to a project. SharePoint can't protect all of them itself: Time Entry is too
 * large for a delete rule, and Budget and JobFinancials hold the project's item ID as a plain number.
 */
const REFERENCES: { label: string; path: string; column: string }[] = [
  { label: 'time entries', path: '/Lists/TimeEntry', column: 'Project_x0020_IDId' },
  { label: 'tasks', path: '/Lists/Project Task', column: 'ProjectIDId' },
  { label: 'invoices', path: '/Lists/Invoices', column: 'Project_x0020_IDId' },
  { label: 'budget rows', path: '/Lists/Budget', column: 'ProjectKey' },
  { label: 'job financials', path: '/Lists/JobFinancials', column: 'ProjectKey' }
];

export class SharePointProjectService implements IProjectService {
  private readonly _records: SharePointRecords<IProjectFields>;

  public constructor(client: SPHttpClient, webUrl: string, listId: string) {
    this._records = new SharePointRecords(client, webUrl, listId, COLUMNS,
      ['Customer_x0020_Name/CustomerName', 'Project_x0020_Manager/EmployeeName', 'NewEstimator/EmployeeName']);
  }

  public async getProjects(): Promise<IProjectList> {
    const [projects, permissions]: [IProject[], IPermissions] =
      await Promise.all([this._records.getAll(toProject), this._records.getPermissions()]);
    return { projects, permissions };
  }

  public getProject(id: number): Promise<IVersion<IProjectFields>> {
    return this._records.get(id);
  }

  public async getOptions(): Promise<IProjectOptions> {
    const [info, required, customers, employees] = await Promise.all([
      this._records.getColumnInfo(),
      this._records.getRequired(),
      this._records.getLookupItems<{ Id: number; CustomerName?: string; ActiveFlag?: boolean }>(
        'customerId', 'Id,CustomerName,ActiveFlag'),
      this._records.getEmployees('managerId')
    ]);
    return {
      customers: customers
        .filter(c => !!c.CustomerName)
        .map(c => ({ id: c.Id, text: c.CustomerName!, active: c.ActiveFlag !== false }))
        .sort((a, b) => a.text.localeCompare(b.text)),
      employees,
      types: info.type.Choices || [],
      contractTypes: info.contractType.Choices || [],
      statuses: info.status.Choices || [],
      required,
      defaults: {
        type: info.type.DefaultValue || '',
        contractType: info.contractType.DefaultValue || '',
        status: info.status.DefaultValue || ''
      }
    };
  }

  public createProject(fields: IProjectFields): Promise<number> {
    const code: string = fields.code.trim();
    return this._records.create({ ...fields, code }, titleFor(code));
  }

  public updateProject(id: number, etag: string, changes: Partial<IProjectFields>): Promise<void> {
    if (changes.code === undefined) return this._records.update(id, etag, changes);
    const code: string = changes.code.trim();
    return this._records.update(id, etag, { ...changes, code }, titleFor(code));
  }

  public async getUsage(id: number): Promise<string[]> {
    const used: boolean[] = await Promise.all(REFERENCES.map(async ({ label, path, column }) => {
      try {
        return await this._records.existsIn(path, `${column} eq ${id}`);
      } catch (error) {
        throw new Error(`The project's ${label} couldn't be checked, so it can't be deleted. ${(error as Error).message}`);
      }
    }));
    return REFERENCES.filter((_, index) => used[index]).map(r => r.label);
  }

  public async recycleProject(id: number, etag: string): Promise<void> {
    const usage: string[] = await this.getUsage(id);
    if (usage.length) throw new Error(`This project has ${usage.join(', ')}, so it can't be deleted.`);
    await this._records.recycle(id, etag);
  }
}

/** Existing projects repeat their code in Title, which SharePoint's own pages show. */
function titleFor(code: string): Record<string, string> {
  return { Title: code };
}

function toProject(item: IItem, fields: IProjectFields): IProject {
  return {
    ...fields,
    id: item.Id,
    customerName: (item.Customer_x0020_Name as { CustomerName?: string } | undefined)?.CustomerName || '',
    managerName: (item.Project_x0020_Manager as { EmployeeName?: string } | undefined)?.EmployeeName || '',
    estimatorName: (item.NewEstimator as { EmployeeName?: string } | undefined)?.EmployeeName || ''
  };
}
