import {
  attentionReason,
  changedFields,
  groupByProject,
  type ITask,
  matchesProject,
  matchesSummary,
  predecessorCandidates,
  validate
} from '../model/tasks';
import { makeTask } from './fakes';

const TODAY: string = '2026-12-25';

describe('task rules', () => {
  it('treats an open task as overdue by status or by date, and a completed one never', () => {
    expect(matchesSummary(makeTask({ status: 'Overdue' }), 'overdue', TODAY)).toBe(true);
    expect(matchesSummary(makeTask({ dueDate: '2026-12-24' }), 'overdue', TODAY)).toBe(true);
    expect(matchesSummary(makeTask({ dueDate: TODAY }), 'overdue', TODAY)).toBe(false);
    expect(matchesSummary(makeTask({ dueDate: '2026-12-24', status: 'Completed' }), 'overdue', TODAY)).toBe(false);
  });

  it('gives a reason for each kind of task that needs attention', () => {
    expect(attentionReason(makeTask({ status: 'Waiting on someone else' }), TODAY)).toBe('Waiting on someone else');
    expect(attentionReason(makeTask({ status: 'On Hold' }), TODAY)).toBe('On Hold');
    expect(attentionReason(makeTask({ assigneeId: undefined }), TODAY)).toBe('Unassigned');
    expect(attentionReason(makeTask(), TODAY)).toBeUndefined();
    expect(attentionReason(makeTask({ status: 'Deferred' }), TODAY)).toBeUndefined();
  });

  it('counts a task as in progress by its status, even when it is late', () => {
    const late: ITask = makeTask({ status: 'In Progress', dueDate: '2026-12-24' });
    expect(matchesSummary(late, 'inProgress', TODAY)).toBe(true);
    expect(matchesSummary(late, 'overdue', TODAY)).toBe(true);
    expect(matchesSummary(makeTask({ status: 'Overdue' }), 'inProgress', TODAY)).toBe(false);
  });

  it('matches a whole project code or item ID, not part of one', () => {
    const task: ITask = makeTask({ projectId: 21, projectCode: 'PRJ-1001' });
    expect(['PRJ-1001', 'prj-1001 ', '21', ''].every(p => matchesProject(task, p))).toBe(true);
    expect(['PRJ', '2', '1001'].some(p => matchesProject(task, p))).toBe(false);
  });

  it('groups by project with attention first and completed last', () => {
    const groups = groupByProject([
      makeTask({ id: 1, status: 'Completed', projectCode: 'B' }),
      makeTask({ id: 2, dueDate: '2027-01-08', projectCode: 'B' }),
      makeTask({ id: 3, status: 'Overdue', projectCode: 'B' }),
      makeTask({ id: 4, projectCode: 'A' })
    ], TODAY);
    expect(groups.map(g => [g.projectCode, g.tasks.map(t => t.id)])).toEqual([['A', [4]], ['B', [3, 2, 1]]]);
  });

  it('checks required fields, range and date order', () => {
    const errors = validate(
      makeTask({ projectId: undefined, status: ' ', percentComplete: 101, startDate: '2026-12-20', dueDate: '2026-12-19' }),
      ['projectId', 'status']);
    expect(Object.keys(errors).sort()).toEqual(['dueDate', 'percentComplete', 'projectId', 'status']);
    expect(validate(makeTask({ percentComplete: 0 }), ['percentComplete'])).toEqual({});
  });

  it('reports only changed fields', () => {
    expect(changedFields(makeTask(), makeTask({ title: 'Other', percentComplete: 5 }))).toEqual(['title', 'percentComplete']);
  });

  it('offers predecessors from the same project that would not create a loop', () => {
    const tasks: ITask[] = [
      makeTask({ id: 1 }),
      makeTask({ id: 2, predecessorId: 1 }),
      makeTask({ id: 3, predecessorId: 2 }),
      makeTask({ id: 4 }),
      makeTask({ id: 5, projectId: 99 })
    ];
    expect(predecessorCandidates(tasks, 21, 2).map(t => t.id)).toEqual([1, 4]);
    expect(predecessorCandidates(tasks, 21, undefined).map(t => t.id)).toEqual([1, 2, 3, 4]);
  });
});
