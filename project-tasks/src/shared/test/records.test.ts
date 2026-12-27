import { projectLink, safeUrl } from '../records';

describe('links', () => {
  it('adds the project to a link and keeps its other parts', () => {
    expect(projectLink('/SitePages/Time.aspx', 'PRJ 1&2')).toBe('/SitePages/Time.aspx?ProjectID=PRJ+1%262');
    expect(projectLink('https://a.example/x?env=Embedded&ProjectID=old#top', 'P-1')).toBe('https://a.example/x?env=Embedded&ProjectID=P-1#top');
  });

  it('refuses links that could run a script or leave HTTPS', () => {
    // eslint-disable-next-line no-script-url
    expect(['javascript:alert(1)', '//evil.example', 'http://a.example', ''].map(safeUrl)).toEqual([undefined, undefined, undefined, undefined]);
    expect(safeUrl(' /SitePages/Time.aspx ')).toBe('/SitePages/Time.aspx');
  });
});
