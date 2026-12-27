import { DASHBOARD_HREF, parseRoute, tasksHref, activitiesHref } from '../model/routes';

describe('routes', () => {
  it('reads back the links it makes, including unusual codes', () => {
    expect(parseRoute(tasksHref('PRJ 1/2 & #3'))).toEqual({ screen: 'tasks', project: 'PRJ 1/2 & #3' });
    expect(parseRoute(activitiesHref(''))).toEqual({ screen: 'activities', project: '' });
    expect(parseRoute(DASHBOARD_HREF)).toEqual({ screen: 'dashboard' });
  });

  it('shows the dashboard for anything else, and survives a broken code', () => {
    ['', '#overview', '#/tasksx', '#/other/1'].forEach(hash => expect(parseRoute(hash)).toEqual({ screen: 'dashboard' }));
    expect(parseRoute('#/tasks/%E0%A4%A')).toEqual({ screen: 'tasks', project: '%E0%A4%A' });
  });
});
