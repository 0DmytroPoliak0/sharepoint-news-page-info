const publishDateField = 'FHPulseNewsPagePublishDate';
// The test tenant uses the FHPulse names. Keep the names from the original brief as fallbacks.
const authorFields = ['FHPulseNewsPageAuthor', 'FHNewsPageAuthor'];
const categoryFields = ['FHPulseNewsPageCategory', 'FHNewsPageCategory'];
const listIdPattern = /^[\da-f]{8}(?:-[\da-f]{4}){3}-[\da-f]{12}$/i;
const integerTextPattern = /^-?\d+$/;

export interface PageItemContext {
  listId?: string;
  itemId?: number;
}

export type GetJson = <T>(path: string, scope?: 'web' | 'site') => Promise<T>;

export interface NewsDate {
  calendarDate: string;
  text: string;
}

export interface NewsPageData {
  date?: NewsDate;
  authors: NewsAuthor[];
  categories: string[];
  missingFields: string[];
  missingPageContext?: boolean;
  dateUnavailable?: boolean;
  categoryUnavailable?: boolean;
}

export interface NewsAuthor {
  name: string;
  id?: number;
}

interface SharePointField {
  InternalName: string;
  TypeAsString: string;
}

function findFieldName(fields: SharePointField[], names: string[], types: string[]): string | undefined {
  return names.find(name => fields.some(field => field.InternalName === name && types.indexOf(field.TypeAsString) >= 0));
}

async function readPublishDate(value: unknown, getJson: GetJson): Promise<NewsDate | undefined> {
  if (typeof value !== 'string' || !/^\d{4}-\d{2}-\d{2}(?:$|T)/.test(value)) {
    return undefined;
  }

  let calendarDate = value.slice(0, 10);
  if (/(?:Z|[+-]\d{2}:?\d{2})$/i.test(value)) {
    const time = new Date(value);
    if (Number.isNaN(time.getTime())) {
      return undefined;
    }

    // SharePoint applies the site's regional time zone before we extract the editorial day.
    const utc = encodeURIComponent(time.toISOString());
    const local = await getJson<{ value?: string; UtcToLocalTime?: string }>(
      `/_api/web/RegionalSettings/TimeZone/utcToLocalTime(@date)?@date='${utc}'`
    );
    const localTime = local.value ?? local.UtcToLocalTime;
    if (typeof localTime !== 'string' || !/^\d{4}-\d{2}-\d{2}(?:$|T)/.test(localTime)) {
      throw new Error('SharePoint did not return a local publish date.');
    }
    calendarDate = localTime.slice(0, 10);
  }

  // Pin formatting to UTC after conversion so the reader's own time zone cannot shift the day.
  const date = new Date(`${calendarDate}T00:00:00Z`);
  if (Number.isNaN(date.getTime()) || date.toISOString().slice(0, 10) !== calendarDate) {
    return undefined;
  }
  const text = new Intl.DateTimeFormat('en-CA', {
    month: 'long',
    day: 'numeric',
    year: 'numeric',
    timeZone: 'UTC'
  }).format(date);
  return { calendarDate, text };
}

function fieldValues(value: unknown): unknown[] {
  if (Array.isArray(value)) {
    return value;
  }
  if (value && typeof value === 'object' && 'results' in value && Array.isArray(value.results)) {
    return value.results;
  }
  return value === undefined || value === null ? [] : [value];
}

function readAuthors(value: unknown): NewsAuthor[] {
  const authors: NewsAuthor[] = [];
  for (const person of fieldValues(value)) {
    if (!person || typeof person !== 'object' || !('Title' in person) || typeof person.Title !== 'string') {
      continue;
    }
    const name = person.Title.trim();
    if (name) {
      const id = 'Id' in person && typeof person.Id === 'number' && Number.isSafeInteger(person.Id) && person.Id > 0
        ? person.Id
        : undefined;
      authors.push({ name, id });
    }
  }
  return authors;
}

function taxonomyLookupId(value: unknown): number | undefined {
  const id = typeof value === 'string' && integerTextPattern.test(value) ? Number(value) : value;
  return typeof id === 'number' && Number.isSafeInteger(id) && id > 0 ? id : undefined;
}

function readTaxonomyValue(value: unknown): string | number | undefined {
  const term = value && typeof value === 'object' ? value as { Label?: unknown; WssId?: unknown } : undefined;
  const id = taxonomyLookupId(term?.WssId ?? value);
  const rawLabel = term?.Label ?? value;
  const label = typeof rawLabel === 'string' ? rawLabel.trim() : '';
  if (!label) {
    return id;
  }
  if (!integerTextPattern.test(label) || (id !== undefined && Number(label) !== id)) {
    return label;
  }
  return taxonomyLookupId(label);
}

async function readCategories(
  item: Record<string, unknown>,
  categoryField: string,
  getJson: GetJson
): Promise<{ labels: string[]; unresolved: boolean }> {
  const rendered = item.FieldValuesAsText;
  const projected = rendered && typeof rendered === 'object'
    ? (rendered as Record<string, unknown>)[categoryField]
    : undefined;
  const projectedValues = (typeof projected === 'string' ? projected.split(';#') : fieldValues(projected))
    .map(readTaxonomyValue).filter(value => value !== undefined);
  if (projectedValues.length && projectedValues.every(value => typeof value === 'string')) {
    return { labels: projectedValues, unresolved: false };
  }

  // Both FieldValuesAsText and the taxonomy Label can contain a WssId instead of a term name.
  // Prefer the raw field when it has WssIds, which also distinguishes numeric labels from IDs.
  const rawValues = fieldValues(item[categoryField]).map(readTaxonomyValue).filter(value => value !== undefined);
  const values = rawValues.length ? rawValues : projectedValues;
  const ids = Array.from(new Set(values.filter(value => typeof value === 'number')));
  const labelsById = new Map<number, string>();
  if (ids.length) {
    try {
      const filter = ids.map(id => `Id eq ${id}`).join(' or ');
      const response = await getJson<{ value: Array<{ Id: number; Title?: string }> }>(
        `/_api/web/lists/GetByTitle('TaxonomyHiddenList')/items?$select=Id,Title&$filter=${encodeURIComponent(filter)}`,
        'site'
      );
      for (const term of response.value) {
        if (typeof term.Title === 'string' && term.Title.trim()) {
          labelsById.set(term.Id, term.Title.trim());
        }
      }
    } catch {
      // Keep readable categories and the rest of the metadata if the term cache is unavailable.
    }
  }
  const labels = values.map(value => typeof value === 'number' ? labelsById.get(value) : value)
    .filter(label => label !== undefined);
  return { labels, unresolved: labels.length < values.length };
}

export function getAuthorProfileUrl(webUrl: string, author: NewsAuthor): string | undefined {
  // Person lookups carry the site collection's user ID, as used by Contact Page Info.
  return author.id ? `${webUrl}/_layouts/15/userdisp.aspx?ID=${author.id}` : undefined;
}

export async function readNewsPageData(context: PageItemContext, getJson: GetJson): Promise<NewsPageData> {
  const listId = context.listId?.replace(/^\{|\}$/g, '');
  const itemId = context.itemId;
  if (!listId || !listIdPattern.test(listId) || !itemId || !Number.isSafeInteger(itemId) || itemId < 1) {
    return { authors: [], categories: [], missingFields: [], missingPageContext: true };
  }

  const listPath = `/_api/web/lists(guid'${listId}')`;
  const filter = [publishDateField, ...authorFields, ...categoryFields]
    .map(name => `InternalName eq '${name}'`).join(' or ');
  const { value: fields } = await getJson<{ value: SharePointField[] }>(
    `${listPath}/fields?$select=InternalName,TypeAsString&$filter=${encodeURIComponent(filter)}`
  );
  const dateField = findFieldName(fields, [publishDateField], ['DateTime']);
  const authorField = findFieldName(fields, authorFields, ['User', 'UserMulti']);
  const categoryField = findFieldName(fields, categoryFields, ['TaxonomyFieldType', 'TaxonomyFieldTypeMulti']);
  const missingFields = [
    dateField ? undefined : publishDateField,
    authorField ? undefined : authorFields[0],
    categoryField ? undefined : categoryFields[0]
  ].filter(field => field !== undefined);

  // Only project columns with a confirmed schema so one missing column cannot block the other values.
  const selectedFields: string[] = [];
  const expandedFields: string[] = [];
  if (dateField) {
    selectedFields.push(dateField);
  }
  if (authorField) {
    selectedFields.push(`${authorField}/Id`, `${authorField}/Title`);
    expandedFields.push(authorField);
  }
  if (categoryField) {
    selectedFields.push(categoryField, `FieldValuesAsText/${categoryField}`);
    expandedFields.push('FieldValuesAsText');
  }
  const result: NewsPageData = { authors: [], categories: [], missingFields };
  if (!selectedFields.length) {
    return result;
  }

  const expand = expandedFields.length ? `&$expand=${expandedFields.join(',')}` : '';
  const item = await getJson<Record<string, unknown>>(
    `${listPath}/items(${itemId})?$select=${selectedFields.join(',')}${expand}`
  );
  if (authorField) {
    result.authors = readAuthors(item[authorField]);
  }

  const rawDate = dateField ? item[dateField] : undefined;
  const [date, categories] = await Promise.all([
    readPublishDate(rawDate, getJson).catch(() => undefined),
    categoryField ? readCategories(item, categoryField, getJson) : undefined
  ]);
  result.date = date;
  result.dateUnavailable = Boolean(rawDate) && !date;
  if (categories) {
    result.categories = categories.labels;
    result.categoryUnavailable = categories.unresolved;
  }
  return result;
}
