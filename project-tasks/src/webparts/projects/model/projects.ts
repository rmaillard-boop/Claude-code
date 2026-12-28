import { type Errors, requiredErrors } from '../../../shared/records';

export interface IProjectFields {
  code: string;
  name: string;
  type: string;
  contractType: string;
  customerId: number | undefined;
  managerId: number | undefined;
  estimatorId: number | undefined;
  startDate: string;
  endDate: string;
  status: string;
  budgetRevenue: number | undefined;
  budgetCost: number | undefined;
}

export interface IProject extends IProjectFields {
  id: number;
  customerName: string;
  managerName: string;
  estimatorName: string;
}

export type ProjectField = keyof IProjectFields;
export type ProjectErrors = Errors<IProjectFields>;
export type Flag = 'overdue' | 'onHold' | 'dueSoon' | 'noEndDate';

export interface IProjectFilter {
  search: string;
  /** Empty for every status. */
  status: string;
  /** Empty for every manager. */
  manager: string;
  /** `any` keeps projects with at least one flag. Empty keeps all projects. */
  attention: Flag | 'any' | '';
}

export const NO_FILTER: IProjectFilter = { search: '', status: '', manager: '', attention: '' };
export const IN_PROGRESS: string = 'In Progress';
export const COMPLETED: string = 'Completed';
/** The order on the dashboard. A status that isn't here comes after these. */
export const STATUS_ORDER: string[] = [IN_PROGRESS, 'Planned', 'On Hold', COMPLETED, 'Cancelled'];
export const FLAG_LABELS: Record<Flag, string> = {
  overdue: 'Overdue',
  onHold: 'On hold',
  dueSoon: 'Due within 30 days',
  noEndDate: 'No end date'
};

export const FIELD_LABELS: Record<ProjectField, string> = {
  code: 'Project ID',
  name: 'Project Name',
  type: 'Project Type',
  contractType: 'Contract Type',
  customerId: 'Customer Name',
  managerId: 'Project Manager',
  estimatorId: 'Estimator',
  startDate: 'Start Date',
  endDate: 'End Date',
  status: 'Status',
  budgetRevenue: 'Budget Revenue',
  budgetCost: 'Budget Cost'
};

export const CANCELLED: string = 'Cancelled';
const CLOSED: string[] = [COMPLETED, CANCELLED];
const DUE_SOON_DAYS: number = 30;

/** Whether a project status means that work has ended. */
export function isClosedStatus(status: string): boolean {
  return CLOSED.includes(status);
}

/** The reasons an open project needs attention. Closed projects have none. */
export function flagsOf(project: IProject, today: string): Flag[] {
  if (isClosedStatus(project.status)) return [];
  const flags: Flag[] = [];
  if (project.endDate && project.endDate < today) flags.push('overdue');
  if (project.status === 'On Hold') flags.push('onHold');
  if (project.endDate && project.endDate >= today && project.endDate <= addDays(today, DUE_SOON_DAYS)) flags.push('dueSoon');
  if (!project.endDate) flags.push('noEndDate');
  return flags;
}

/** `wanted` is a project code or a Projects item ID, as in the page address. */
export function matchesProject(project: IProject, wanted: string): boolean {
  const value: string = wanted.trim().toLowerCase();
  return project.code.trim().toLowerCase() === value || String(project.id) === value;
}

export function matchesSearch(project: IProject, search: string): boolean {
  const wanted: string = search.trim().toLowerCase();
  return !wanted || [project.code, project.name, project.type, project.managerName]
    .some(v => v.toLowerCase().includes(wanted));
}

export function matchesAttention(project: IProject, attention: IProjectFilter['attention'], today: string): boolean {
  if (!attention) return true;
  const flags: Flag[] = flagsOf(project, today);
  return attention === 'any' ? flags.length > 0 : flags.includes(attention);
}

/** Flagged projects first, then the earliest end date, then the name. */
export function sortRegister(projects: IProject[], today: string): IProject[] {
  const flagged = (p: IProject): number => flagsOf(p, today).length ? 0 : 1;
  const end = (p: IProject): string => p.endDate || '9999';
  return [...projects].sort((a, b) =>
    flagged(a) - flagged(b) || end(a).localeCompare(end(b)) || a.name.localeCompare(b.name));
}

/** The statuses of these projects in dashboard order. */
export function statusesOf(projects: IProject[]): string[] {
  const rank = (status: string): number => (STATUS_ORDER.indexOf(status) + 1) || STATUS_ORDER.length + 1;
  return Array.from(new Set(projects.map(p => p.status))).filter(Boolean)
    .sort((a, b) => rank(a) - rank(b) || a.localeCompare(b));
}

function addDays(day: string, days: number): string {
  const date: Date = new Date(`${day}T00:00:00Z`);
  date.setUTCDate(date.getUTCDate() + days);
  return date.toISOString().slice(0, 10);
}

/** The next code in the PRJ-year-number series. The number runs on across years. */
export function nextCode(projects: IProject[], today: string): string {
  const numbers: number[] = projects
    .map(p => /^PRJ-\d{4}-(\d+)$/i.exec(p.code.trim()))
    .map(match => match ? Number(match[1]) : 0);
  return `PRJ-${today.slice(0, 4)}-${String(Math.max(0, ...numbers) + 1).padStart(3, '0')}`;
}

/** `others` are the projects whose codes are taken. */
export function validate(fields: IProjectFields, required: ProjectField[], others: IProject[]): ProjectErrors {
  const errors: ProjectErrors = requiredErrors(fields, required, FIELD_LABELS);
  const code: string = fields.code.trim().toLowerCase();
  if (code && others.some(p => p.code.trim().toLowerCase() === code)) errors.code = 'Another project already uses this ID.';
  (['code', 'name'] as const).forEach(key => {
    if (fields[key].length > 255) errors[key] = 'Use 255 characters or fewer.';
  });
  if (fields.startDate && fields.endDate && fields.endDate < fields.startDate) {
    errors.endDate = 'End Date is before Start Date.';
  }
  (['budgetRevenue', 'budgetCost'] as const).forEach(key => {
    if ((fields[key] || 0) < 0) errors[key] = `${FIELD_LABELS[key]} can't be negative.`;
  });
  return errors;
}
