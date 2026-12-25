/** A task as the UI uses it. Dates are calendar dates in the site's time zone, as YYYY-MM-DD. */
export interface ITaskFields {
  title: string;
  projectId: number | undefined;
  description: string;
  assigneeId: number | undefined;
  predecessorId: number | undefined;
  startDate: string;
  dueDate: string;
  completedDate: string;
  percentComplete: number | undefined;
  status: string;
  taskStatus: string;
  priority: string;
}

export interface ITask extends ITaskFields {
  id: number;
  projectCode: string;
  assigneeName: string;
}

export type TaskField = keyof ITaskFields;
export type TaskErrors = Partial<Record<TaskField, string>>;
export type SummaryKey = 'all' | 'inProgress' | 'attention' | 'overdue' | 'completed';

export const FIELD_LABELS: Record<TaskField, string> = {
  title: 'Task Name',
  projectId: 'Project ID',
  description: 'Description',
  assigneeId: 'Assigned To',
  predecessorId: 'Predecessor',
  startDate: 'Start Date',
  dueDate: 'Due Date',
  completedDate: 'Completed Date',
  percentComplete: '% Complete',
  status: 'Status',
  taskStatus: 'Task Status',
  priority: 'Priority'
};

export const TASK_FIELDS: TaskField[] = Object.keys(FIELD_LABELS) as TaskField[];

const DONE: string = 'Completed';
const WAITING: string = 'Waiting on someone else';
const ON_HOLD: string = 'On Hold';
const OVERDUE: string = 'Overdue';

export function isCompleted(task: ITask): boolean {
  return task.status === DONE || task.taskStatus === DONE;
}

export function isOverdue(task: ITask, today: string): boolean {
  return !isCompleted(task) && (task.status === OVERDUE || (!!task.dueDate && task.dueDate < today));
}

/** Why an open task needs attention, or undefined when it doesn't. */
export function attentionReason(task: ITask, today: string): string | undefined {
  if (isCompleted(task)) return undefined;
  if (isOverdue(task, today)) return OVERDUE;
  if (task.taskStatus === WAITING) return WAITING;
  if (task.status === ON_HOLD) return ON_HOLD;
  if (!task.assigneeId) return 'Unassigned';
  return undefined;
}

export function matchesSummary(task: ITask, key: SummaryKey, today: string): boolean {
  switch (key) {
    case 'inProgress': return !isCompleted(task) && task.taskStatus === 'In Progress';
    case 'attention': return attentionReason(task, today) !== undefined;
    case 'overdue': return isOverdue(task, today);
    case 'completed': return isCompleted(task);
    default: return true;
  }
}

/** `project` is a project code (PRJ-1001) or a Projects item ID (21). */
export function matchesProject(task: ITask, project: string): boolean {
  const wanted: string = project.trim().toLowerCase();
  return !wanted || task.projectCode.toLowerCase() === wanted || String(task.projectId) === wanted;
}

export function matchesSearch(task: ITask, search: string): boolean {
  const wanted: string = search.trim().toLowerCase();
  return !wanted || [task.title, task.assigneeName, task.projectCode].some(v => v.toLowerCase().includes(wanted));
}

export interface ITaskGroup {
  projectCode: string;
  tasks: ITask[];
}

export function groupByProject(tasks: ITask[], today: string): ITaskGroup[] {
  const groups: Map<string, ITask[]> = new Map();
  tasks.forEach(task => {
    const group: ITask[] | undefined = groups.get(task.projectCode);
    if (group) group.push(task);
    else groups.set(task.projectCode, [task]);
  });
  const rank = (t: ITask): number => isCompleted(t) ? 2 : attentionReason(t, today) ? 0 : 1;
  const due = (t: ITask): string => t.dueDate || '9999-12-31';
  return Array.from(groups.entries())
    .sort(([a], [b]) => a.localeCompare(b))
    .map(([projectCode, items]) => ({
      projectCode,
      tasks: items.sort((a, b) => rank(a) - rank(b) || due(a).localeCompare(due(b)) || a.id - b.id)
    }));
}

/**
 * SharePoint's REST API accepts an item update that empties a required column,
 * so required columns have to be checked here.
 */
export function validate(fields: ITaskFields, required: TaskField[]): TaskErrors {
  const errors: TaskErrors = {};
  required.forEach(field => {
    const value: string | number | undefined = fields[field];
    if (value === undefined || (typeof value === 'string' && !value.trim())) {
      errors[field] = `${FIELD_LABELS[field]} is required.`;
    }
  });
  if (fields.title.length > 255) errors.title = 'Use 255 characters or fewer.';
  const percent: number | undefined = fields.percentComplete;
  if (percent !== undefined && !(percent >= 0 && percent <= 100)) {
    errors.percentComplete = 'Enter a number from 0 to 100.';
  }
  if (fields.startDate && fields.dueDate && fields.dueDate < fields.startDate) {
    errors.dueDate = 'Due Date is before Start Date.';
  }
  return errors;
}

export function changedFields(before: ITaskFields, after: ITaskFields): TaskField[] {
  return TASK_FIELDS.filter(field => before[field] !== after[field]);
}

export function pickFields(source: ITaskFields, fields: TaskField[]): Partial<ITaskFields> {
  return fields.reduce<Partial<ITaskFields>>((picked, field) => ({ ...picked, [field]: source[field] }), {});
}

/** Tasks that can precede `taskId`: same project, and not already dependent on it. */
export function predecessorCandidates(tasks: ITask[], projectId: number | undefined, taskId: number | undefined): ITask[] {
  const byId: Map<number, ITask> = new Map(tasks.map(t => [t.id, t]));
  const dependsOnTask = (candidate: ITask): boolean => {
    const seen: Set<number> = new Set();
    let current: ITask | undefined = candidate;
    while (current && !seen.has(current.id)) {
      if (current.id === taskId) return true;
      seen.add(current.id);
      current = current.predecessorId === undefined ? undefined : byId.get(current.predecessorId);
    }
    return false;
  };
  return tasks.filter(t => t.projectId === projectId && !dependsOnTask(t));
}

/** Today's calendar date for the user. */
export function todayIso(now: Date = new Date()): string {
  const pad = (n: number): string => String(n).padStart(2, '0');
  return `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())}`;
}

export function formatDate(value: string): string {
  if (!value) return '';
  return new Date(`${value}T00:00:00`).toLocaleDateString(undefined, { year: 'numeric', month: 'short', day: 'numeric' });
}
