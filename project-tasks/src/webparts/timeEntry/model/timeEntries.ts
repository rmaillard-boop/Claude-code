import { type Errors, formatDate, formatHours, requiredErrors } from '../../../shared/records';

export interface ITimeFields {
  date: string;
  projectId: number | undefined;
  employeeId: number | undefined;
  regular: number | undefined;
  overtime: number | undefined;
  travel: number | undefined;
  billable: number | undefined;
  laborCost: number | undefined;
}

export interface ITimeEntry extends ITimeFields {
  id: number;
  projectCode: string;
  employeeName: string;
}

export type TimeField = keyof ITimeFields;
export type TimeErrors = Errors<ITimeFields>;

export const FIELD_LABELS: Record<TimeField, string> = {
  date: 'Entry Date',
  projectId: 'Project ID',
  employeeId: 'Employee Name',
  regular: 'Regular Hrs',
  overtime: 'Overtime Hrs',
  travel: 'Travel Hrs',
  billable: 'Billable Hrs',
  laborCost: 'Labor Cost'
};

export const MAX_DAY_HOURS: number = 24;

/** What to read. An empty month means all dates, which needs a project or an employee. */
export interface ITimeFilter {
  /** YYYY-MM, or empty. */
  month: string;
  projectId: number | undefined;
  employeeId: number | undefined;
}

export interface ITotals {
  regular: number;
  overtime: number;
  travel: number;
  billable: number;
  laborCost: number;
}

export function workedHours(fields: ITimeFields): number {
  return (fields.regular || 0) + (fields.overtime || 0) + (fields.travel || 0);
}

export function sumEntries(entries: ITimeEntry[]): ITotals {
  const totals: ITotals = { regular: 0, overtime: 0, travel: 0, billable: 0, laborCost: 0 };
  entries.forEach(entry => {
    (Object.keys(totals) as (keyof ITotals)[]).forEach(key => { totals[key] += entry[key] || 0; });
  });
  return totals;
}

/** The first day of the month and of the one after it. */
export function monthRange(month: string): [string, string] {
  const [year, index] = month.split('-').map(Number);
  return [`${month}-01`, new Date(Date.UTC(year, index, 1)).toISOString().slice(0, 10)];
}

/** Next month, this month and the four years before it, newest first. Older time is under All dates. */
export function recentMonths(today: string): string[] {
  const [year, index] = today.split('-').map(Number);
  return Array.from({ length: 50 }, (_, back) => new Date(Date.UTC(year, index - back, 1)).toISOString().slice(0, 7));
}

export function formatMonth(month: string): string {
  return new Date(`${month}-01T00:00:00`).toLocaleDateString(undefined, { year: 'numeric', month: 'long' });
}

export function nextDay(date: string): string {
  return new Date(Date.parse(date) + 86400000).toISOString().slice(0, 10);
}

export function validate(fields: ITimeFields, required: TimeField[]): TimeErrors {
  const errors: TimeErrors = requiredErrors(fields, required, FIELD_LABELS);
  (['regular', 'overtime', 'travel', 'billable', 'laborCost'] as const).forEach(key => {
    if ((fields[key] || 0) < 0) errors[key] = `${FIELD_LABELS[key]} can't be negative.`;
  });
  const payable: number = (fields.regular || 0) + (fields.overtime || 0);
  if (!errors.billable && (fields.billable || 0) > payable) {
    errors.billable = `Billable can't be more than regular plus overtime (${formatHours(payable)}).`;
  }
  return errors;
}

/**
 * Stops a save that takes an employee's day above 24 hours. A day that is already over the
 * limit can still be corrected, because the save only has to not raise its total.
 * `otherHours` are the day's hours from the employee's other entries.
 */
export function dayLimitError(fields: ITimeFields, original: ITimeFields | undefined, otherHours: number): string | undefined {
  const sameDay: boolean = !!original && original.date === fields.date && original.employeeId === fields.employeeId;
  const before: number = otherHours + (sameDay ? workedHours(original!) : 0);
  const after: number = otherHours + workedHours(fields);
  if (after <= MAX_DAY_HOURS || after <= before) return undefined;
  return `This would make ${formatHours(after)} hours for this employee on ${formatDate(fields.date)}. `
    + `Their other entries that day have ${formatHours(otherHours)}.`;
}
