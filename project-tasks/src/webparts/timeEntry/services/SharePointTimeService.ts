import type { SPHttpClient } from '@microsoft/sp-http';
import type { IPermissions, IVersion } from '../../../shared/records';
import { type ColumnMap, type IItem, SharePointRecords } from '../../../shared/SharePointRecords';
import { type ITimeEntry, type ITimeFields, type ITimeFilter, monthRange, nextDay, workedHours } from '../model/timeEntries';
import type { ITimeOptions, ITimeService } from './ITimeService';

/** Internal column names on the Time Entry list. The date, project and employee columns must stay indexed. */
const COLUMNS: ColumnMap<ITimeFields> = {
  date: { name: 'Entry_x0020_Date', type: 'date' },
  projectId: { name: 'Project_x0020_ID', type: 'lookup' },
  employeeId: { name: 'Employee_x0020_Name', type: 'lookup' },
  regular: { name: 'RegularHours', type: 'number' },
  overtime: { name: 'OvertimeHours', type: 'number' },
  travel: { name: 'TravelHours', type: 'number' },
  billable: { name: 'BillableHours', type: 'number' },
  laborCost: { name: 'LaborCost', type: 'number' }
};

export class SharePointTimeService implements ITimeService {
  private readonly _records: SharePointRecords<ITimeFields>;
  private _options: Promise<ITimeOptions> | undefined;

  public constructor(client: SPHttpClient, webUrl: string, listId: string) {
    this._records = new SharePointRecords(client, webUrl, listId, COLUMNS,
      ['Project_x0020_ID/ProjectID', 'Employee_x0020_Name/EmployeeName']);
  }

  public getPermissions(): Promise<IPermissions> {
    return this._records.getPermissions();
  }

  public getOptions(): Promise<ITimeOptions> {
    if (!this._options) {
      this._options = this._loadOptions().catch(error => {
        this._options = undefined;
        throw error;
      });
    }
    return this._options;
  }

  public async getEntries({ month, projectId, employeeId }: ITimeFilter): Promise<ITimeEntry[]> {
    // SharePoint throttles a query when its first indexed filter matches over 5,000 items.
    // A month matches the fewest, then an employee, then a project.
    const filters: string[] = [];
    if (month) filters.push(await this._records.dateFilter('date', ...monthRange(month)));
    if (employeeId !== undefined) filters.push(`${COLUMNS.employeeId.name}Id eq ${employeeId}`);
    if (projectId !== undefined) filters.push(`${COLUMNS.projectId.name}Id eq ${projectId}`);
    if (!filters.length) throw new Error('Choose a month, a project or an employee.');
    const entries: ITimeEntry[] = await this._records.getAll(toEntry, filters.join(' and '));
    return entries.sort((a, b) => b.date.localeCompare(a.date) || b.id - a.id);
  }

  public getEntry(id: number): Promise<IVersion<ITimeFields>> {
    return this._records.get(id);
  }

  public async getDayHours(employeeId: number, date: string, exceptId: number | undefined): Promise<number> {
    const day: string = await this._records.dateFilter('date', date, nextDay(date));
    const entries: ITimeEntry[] = await this._records.getAll(toEntry, `${day} and ${COLUMNS.employeeId.name}Id eq ${employeeId}`);
    return entries.filter(e => e.id !== exceptId).reduce((sum, e) => sum + workedHours(e), 0);
  }

  public createEntry(fields: ITimeFields): Promise<number> {
    return this._records.create(fields);
  }

  public updateEntry(id: number, etag: string, changes: Partial<ITimeFields>): Promise<void> {
    return this._records.update(id, etag, changes);
  }

  public recycleEntry(id: number, etag: string): Promise<void> {
    return this._records.recycle(id, etag);
  }

  private async _loadOptions(): Promise<ITimeOptions> {
    const [required, projects, employees] = await Promise.all([
      this._records.getRequired(),
      this._records.getLookupItems<{ Id: number; ProjectID?: string; ProjectName?: string; Status?: string }>(
        'projectId', 'Id,ProjectID,ProjectName,Status'),
      this._records.getEmployees('employeeId')
    ]);
    return {
      projects: projects
        .filter(p => !!p.ProjectID)
        .map(p => ({
          id: p.Id,
          code: p.ProjectID!,
          text: [p.ProjectID, p.ProjectName].filter(Boolean).join(' - '),
          status: p.Status || ''
        }))
        .sort((a, b) => b.code.localeCompare(a.code)),
      employees,
      required
    };
  }
}

function toEntry(item: IItem, fields: ITimeFields): ITimeEntry {
  return {
    ...fields,
    id: item.Id,
    projectCode: (item.Project_x0020_ID as { ProjectID?: string } | undefined)?.ProjectID || '',
    employeeName: (item.Employee_x0020_Name as { EmployeeName?: string } | undefined)?.EmployeeName || ''
  };
}
