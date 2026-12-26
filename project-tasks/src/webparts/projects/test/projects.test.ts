import { isPastEnd, matchesSummary, nextCode, validate } from '../model/projects';
import { makeProject } from './fakes';

const TODAY: string = '2026-12-25';

describe('project rules', () => {
  it('continues the number across years and ignores codes outside the series', () => {
    const codes = (...values: string[]): string => nextCode(values.map(code => makeProject({ code })), '2030-12-25');
    expect(codes('PRJ-2028-011', 'PRJ-2029-025', 'test', 'PRJ-X-99')).toBe('PRJ-2030-026');
    expect(codes()).toBe('PRJ-2030-001');
    expect(codes('PRJ-2030-999')).toBe('PRJ-2030-1000');
  });

  it('flags only open projects as past their end date', () => {
    expect(isPastEnd(makeProject({ endDate: '2026-12-24' }), TODAY)).toBe(true);
    expect(isPastEnd(makeProject({ endDate: TODAY }), TODAY)).toBe(false);
    expect(isPastEnd(makeProject({ endDate: '' }), TODAY)).toBe(false);
    expect(isPastEnd(makeProject({ endDate: '2026-12-24', status: 'Completed' }), TODAY)).toBe(false);
  });

  it('counts a status it doesn\'t know as open', () => {
    expect(matchesSummary(makeProject({ status: 'Bidding' }), 'open', TODAY)).toBe(true);
    expect(matchesSummary(makeProject({ status: 'Cancelled' }), 'open', TODAY)).toBe(false);
  });

  it('refuses a taken code, reversed dates, negative budgets and missing values', () => {
    const errors = validate(
      makeProject({ code: ' prj-2030-001 ', endDate: '2026-01-01', budgetCost: -1, name: ' ' }), ['name'], [makeProject({ code: 'PRJ-2030-001' })]);
    expect(Object.keys(errors).sort()).toEqual(['budgetCost', 'code', 'endDate', 'name']);
    expect(validate(makeProject({ budgetCost: 0 }), ['budgetCost'], [])).toEqual({});
  });
});
