/** What every list record in this package has in common. Dates are calendar dates in the site's time zone, as YYYY-MM-DD. */
export type FieldValue = string | number | undefined;
export type Errors<F> = Partial<Record<keyof F, string>>;

export interface IPermissions {
  canAdd: boolean;
  canEdit: boolean;
  canDelete: boolean;
}

export interface IOption {
  id: number;
  text: string;
}

export interface IEmployeeOption extends IOption {
  active: boolean;
}

/** A record's fields and the ETag of the version that was read. */
export interface IVersion<F> {
  fields: F;
  etag: string;
}

// instanceof on this class needs the ES2017 target in tsconfig.json. ES5 output breaks it.
export class ConflictError extends Error {
  public constructor() {
    super('Someone else changed this after you opened it.');
    this.name = 'ConflictError';
  }
}

export function changedKeys<F>(keys: (keyof F)[], before: F, after: F): (keyof F)[] {
  return keys.filter(key => before[key] !== after[key]);
}

export function pickKeys<F>(source: F, keys: (keyof F)[]): Partial<F> {
  return keys.reduce<Partial<F>>((picked, key) => ({ ...picked, [key]: source[key] }), {});
}

/**
 * SharePoint's REST API accepts an item update that empties a required column,
 * so required columns have to be checked here.
 */
export function requiredErrors<F>(fields: F, required: (keyof F)[], labels: Record<keyof F, string>): Errors<F> {
  const errors: Errors<F> = {};
  required.forEach(key => {
    const value: unknown = fields[key];
    if (value === undefined || (typeof value === 'string' && !value.trim())) {
      errors[key] = `${labels[key]} is required.`;
    }
  });
  return errors;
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

export function formatMoney(value: number | undefined, fractionDigits: number = 0): string {
  return value === undefined ? '' : value.toLocaleString(undefined, {
    style: 'currency', currency: 'USD', minimumFractionDigits: fractionDigits, maximumFractionDigits: fractionDigits
  });
}

export function formatHours(value: number | undefined): string {
  return value === undefined ? '' : value.toLocaleString(undefined, { maximumFractionDigits: 2 });
}

/** Page authors type links, so only site-relative and HTTPS addresses are rendered. */
export function safeUrl(url: string | undefined): string | undefined {
  return url && /^(https:\/\/|\/(?!\/))/i.test(url.trim()) ? url.trim() : undefined;
}

/** Adds ?ProjectID= to a link that `safeUrl` accepted. */
export function projectLink(url: string, projectCode: string): string {
  const [address, hash] = url.split('#');
  const [path, query] = address.split('?');
  const params: URLSearchParams = new URLSearchParams(query);
  params.set('ProjectID', projectCode);
  return `${path}?${params}${hash ? `#${hash}` : ''}`;
}

/** Builds links to another page for one project, or for all of them when the code is empty. */
export function projectHref(url: string | undefined): ((projectCode: string) => string) | undefined {
  const address: string | undefined = safeUrl(url);
  return address === undefined ? undefined : code => code ? projectLink(address, code) : address;
}
