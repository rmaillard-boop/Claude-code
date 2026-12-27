import { dayLimitError, monthRange, nextDay, recentMonths, sumEntries, validate } from '../model/timeEntries';
import { makeEntry } from './fakes';

describe('time entry rules', () => {
  it('finds month and day ends, across years and leap days', () => {
    expect(monthRange('2026-12')).toEqual(['2026-12-01', '2027-01-01']);
    expect(monthRange('2028-02')).toEqual(['2028-02-01', '2028-03-01']);
    expect(nextDay('2026-12-31')).toBe('2027-01-01');
    const months: string[] = recentMonths('2026-12-31');
    expect([months[0], months[1], months[2], months[months.length - 1]]).toEqual(['2027-01', '2026-12', '2026-11', '2022-12']);
  });

  it('adds up entries, counting an empty cost as nothing', () => {
    expect(sumEntries([makeEntry(), makeEntry({ laborCost: undefined })]))
      .toEqual({ regular: 16, overtime: 2, travel: 1, billable: 17, laborCost: 320.5 });
  });

  it('limits billable to regular plus overtime, and refuses negatives', () => {
    expect(validate(makeEntry({ regular: 8, overtime: 0, travel: 3, billable: 8.25 }), []).billable).toContain('(8)');
    expect(validate(makeEntry({ regular: 8, overtime: 1, billable: 9 }), [])).toEqual({});
    expect(Object.keys(validate(makeEntry({ travel: -1, laborCost: -1 }), []))).toEqual(['travel', 'laborCost']);
    expect(Object.keys(validate(makeEntry({ laborCost: undefined, overtime: 0 }), ['laborCost', 'overtime']))).toContain('laborCost');
  });

  describe('24-hour limit', () => {
    const hours = (regular: number, other: object = {}): ReturnType<typeof makeEntry> =>
      makeEntry({ regular, overtime: 0, travel: 0, ...other });

    it('allows exactly 24 hours and no more', () => {
      expect(dayLimitError(hours(8), undefined, 16)).toBeUndefined();
      expect(dayLimitError(hours(8.25), undefined, 16)).toContain('24.25 hours');
    });

    it('lets an overfull day go down or stay, but not up', () => {
      expect(dayLimitError(hours(6), hours(8), 40)).toBeUndefined();
      expect(dayLimitError(hours(8, { laborCost: 1 }), hours(8), 40)).toBeUndefined();
      expect(dayLimitError(hours(9), hours(8), 40)).toBeDefined();
    });

    it('treats a move to another day or employee as new hours there', () => {
      expect(dayLimitError(hours(6, { date: '2026-12-11' }), hours(8), 20)).toBeDefined();
      expect(dayLimitError(hours(6, { employeeId: 9 }), hours(8), 20)).toBeDefined();
    });
  });
});
