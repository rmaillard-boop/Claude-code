import { flagsOf, matchesAttention, matchesSearch, nextCode, sortRegister, statusesOf, validate } from '../model/projects';
import { makeProject } from './fakes';

const TODAY: string = '2026-12-25';

describe('project rules', () => {
  it('continues the number across years and ignores codes outside the series', () => {
    const codes = (...values: string[]): string => nextCode(values.map(code => makeProject({ code })), '2030-12-25');
    expect(codes('PRJ-2028-011', 'PRJ-2029-025', 'test', 'PRJ-X-99')).toBe('PRJ-2030-026');
    expect(codes()).toBe('PRJ-2030-001');
    expect(codes('PRJ-2030-999')).toBe('PRJ-2030-1000');
  });

  it('flags open projects by status and end date', () => {
    const flags = (endDate: string, status: string = 'In Progress'): string[] => flagsOf(makeProject({ endDate, status }), TODAY);
    expect(flags('2026-12-24')).toEqual(['overdue']);
    expect(flags(TODAY)).toEqual(['dueSoon']);
    expect(flags('2027-01-24')).toEqual(['dueSoon']);
    expect(flags('2027-01-25')).toEqual([]);
    expect(flags('')).toEqual(['noEndDate']);
    expect(flags('2026-12-24', 'On Hold')).toEqual(['overdue', 'onHold']);
    expect(flags('2026-12-24', 'Completed')).toEqual([]);
    expect(flags('', 'Cancelled')).toEqual([]);
    expect(flags('', 'Bidding')).toEqual(['noEndDate']);
  });

  it('matches one flag, any flag, or everything', () => {
    const held = makeProject({ status: 'On Hold' });
    expect(matchesAttention(held, 'any', TODAY)).toBe(true);
    expect(matchesAttention(held, 'overdue', TODAY)).toBe(false);
    expect(matchesAttention(makeProject(), 'any', TODAY)).toBe(false);
    expect(matchesAttention(makeProject(), '', TODAY)).toBe(true);
  });

  it('searches the name, ID, type and manager', () => {
    ['harbor ROOF', '2030-021', 'repair', 'kim'].forEach(text => expect(matchesSearch(makeProject(), text)).toBe(true));
    expect(matchesSearch(makeProject(), 'Fixed Price')).toBe(false);
  });

  it('puts flagged projects first, then the earliest end date, then the name', () => {
    const sorted = sortRegister([
      makeProject({ name: 'B', endDate: '2027-06-01' }),
      makeProject({ name: 'No end', endDate: '' }),
      makeProject({ name: 'Done', endDate: '2020-01-01', status: 'Completed' }),
      makeProject({ name: 'A', endDate: '2027-06-01' }),
      makeProject({ name: 'Late', endDate: '2026-12-01' })
    ], TODAY);
    expect(sorted.map(p => p.name)).toEqual(['Late', 'No end', 'Done', 'A', 'B']);
  });

  it('lists statuses in dashboard order, with unknown ones last', () => {
    expect(statusesOf(['Bidding', 'Completed', 'Planned', 'In Progress', 'Planned'].map(status => makeProject({ status }))))
      .toEqual(['In Progress', 'Planned', 'Completed', 'Bidding']);
  });

  it('refuses a taken code, reversed dates, negative budgets and missing values', () => {
    const errors = validate(
      makeProject({ code: ' prj-2030-001 ', endDate: '2026-01-01', budgetCost: -1, name: ' ' }), ['name'], [makeProject({ code: 'PRJ-2030-001' })]);
    expect(Object.keys(errors).sort()).toEqual(['budgetCost', 'code', 'endDate', 'name']);
    expect(validate(makeProject({ budgetCost: 0 }), ['budgetCost'], [])).toEqual({});
  });
});
