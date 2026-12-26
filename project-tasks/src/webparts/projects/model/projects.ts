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
}

export type ProjectField = keyof IProjectFields;
export type ProjectErrors = Errors<IProjectFields>;
export type SummaryKey = 'open' | 'inProgress' | 'planned' | 'onHold' | 'pastEnd' | 'closed' | 'all';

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
const CLOSED: string[] = ['Completed', CANCELLED];

/** Whether a project status means that work has ended. */
export function isClosedStatus(status: string): boolean {
  return CLOSED.includes(status);
}

export function isPastEnd(project: IProject, today: string): boolean {
  return !isClosedStatus(project.status) && !!project.endDate && project.endDate < today;
}

export function matchesSummary(project: IProject, key: SummaryKey, today: string): boolean {
  switch (key) {
    case 'open': return !isClosedStatus(project.status);
    case 'inProgress': return project.status === 'In Progress';
    case 'planned': return project.status === 'Planned';
    case 'onHold': return project.status === 'On Hold';
    case 'pastEnd': return isPastEnd(project, today);
    case 'closed': return isClosedStatus(project.status);
    default: return true;
  }
}

export function matchesSearch(project: IProject, search: string): boolean {
  const wanted: string = search.trim().toLowerCase();
  return !wanted || [project.code, project.name, project.customerName, project.managerName]
    .some(v => v.toLowerCase().includes(wanted));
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
