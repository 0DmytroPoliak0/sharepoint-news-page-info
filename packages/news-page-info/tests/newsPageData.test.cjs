const assert = require('node:assert/strict');
const test = require('node:test');
const { getAuthorProfileUrl, readNewsPageData } = require('../src/webparts/newsPageInfo/newsPageData.ts');

const listId = '78b6398f-6727-4b05-98b6-99866bef1f84';
const context = { listId: `{${listId}}`, itemId: 17 };
const dateField = 'FHPulseNewsPagePublishDate';
const dateSchema = { InternalName: dateField, TypeAsString: 'DateTime' };
const authorField = 'FHPulseNewsPageAuthor';
const authorSchema = { InternalName: authorField, TypeAsString: 'User' };
const categoryField = 'FHPulseNewsPageCategory';
const categorySchema = { InternalName: categoryField, TypeAsString: 'TaxonomyFieldType' };
const alternateAuthorField = 'FHNewsPageAuthor';
const alternateCategoryField = 'FHNewsPageCategory';

function stubRest(...responses) {
  const requests = [];
  const scopes = [];
  return {
    requests,
    scopes,
    async getJson(path, scope = 'web') {
      requests.push(path);
      scopes.push(scope);
      assert.ok(responses.length, `Unexpected request: ${path}`);
      const response = responses.shift();
      if (response instanceof Error) {
        throw response;
      }
      return response;
    }
  };
}

test('uses the current item and displays the editorial calendar date', async () => {
  const rest = stubRest({ value: [dateSchema] }, {
    [dateField]: '2026-11-13',
    FirstPublishedDate: '2026-11-26'
  });
  const result = await readNewsPageData(context, rest.getJson);
  assert.deepEqual(result.date, { calendarDate: '2026-11-13', text: 'November 13, 2026' });
  assert.equal(rest.requests.length, 2);
  assert.equal(rest.requests[1], `/_api/web/lists(guid'${listId}')/items(17)?$select=${dateField}`);
});

test('uses the site calendar day when the UTC timestamp crosses midnight', async () => {
  const rest = stubRest({ value: [dateSchema] }, {
    [dateField]: '2026-11-14T03:10:00Z'
  }, { value: '2026-11-13T19:10:00' });
  const result = await readNewsPageData(context, rest.getJson);
  assert.equal(result.date.calendarDate, '2026-11-13');
  assert.match(rest.requests[2], /utcToLocalTime.*2026-11-14T03%3A10%3A00/);
});

test('skips unavailable page context and missing column schema', async () => {
  const noPage = stubRest();
  assert.equal((await readNewsPageData({ listId }, noPage.getJson)).missingPageContext, true);
  assert.equal(noPage.requests.length, 0);

  const noField = stubRest({ value: [] });
  assert.deepEqual((await readNewsPageData(context, noField.getJson)).missingFields, [dateField, authorField, categoryField]);
  assert.equal(noField.requests.length, 1);
});

test('expands the person column and builds the author profile link', async () => {
  const rest = stubRest({ value: [authorSchema] }, {
    [authorField]: { Id: 42, Title: ' Example Author ' }
  });
  const { authors, missingFields } = await readNewsPageData(context, rest.getJson);
  assert.deepEqual(authors, [{ id: 42, name: 'Example Author' }]);
  assert.deepEqual(missingFields, [dateField, categoryField]);
  assert.match(rest.requests[1], /\$select=FHPulseNewsPageAuthor\/Id,FHPulseNewsPageAuthor\/Title&\$expand=FHPulseNewsPageAuthor$/);
  assert.equal(
    getAuthorProfileUrl('https://example.sharepoint.com/sites/news', authors[0]),
    'https://example.sharepoint.com/sites/news/_layouts/15/userdisp.aspx?ID=42'
  );
});

test('keeps an author name when a profile ID is absent and accepts an empty byline', async () => {
  const multiple = stubRest({ value: [{ ...authorSchema, TypeAsString: 'UserMulti' }] }, {
    [authorField]: { results: [{ Id: 41, Title: 'First Author' }, { Title: 'Second Author' }, { Title: ' ' }] }
  });
  const result = await readNewsPageData(context, multiple.getJson);
  assert.deepEqual(result.authors.map(author => author.name), ['First Author', 'Second Author']);
  assert.equal(getAuthorProfileUrl('https://example.sharepoint.com/sites/news', result.authors[1]), undefined);

  const blank = stubRest({ value: [authorSchema] }, { [authorField]: null });
  assert.deepEqual((await readNewsPageData(context, blank.getJson)).authors, []);
});

test('distinguishes an empty date from a failed date conversion', async () => {
  const blank = stubRest({ value: [dateSchema] }, { [dateField]: null });
  const blankResult = await readNewsPageData(context, blank.getJson);
  assert.equal(blankResult.date, undefined);
  assert.equal(blankResult.dateUnavailable, false);

  const failed = stubRest({ value: [dateSchema] }, {
    [dateField]: '2026-11-14T03:10:00Z'
  }, new Error('Unavailable'));
  const failedResult = await readNewsPageData(context, failed.getJson);
  assert.equal(failedResult.date, undefined);
  assert.equal(failedResult.dateUnavailable, true);
});

test('reads all three verified tenant fields and uses the rendered taxonomy label', async () => {
  const rest = stubRest({ value: [dateSchema, authorSchema, categorySchema] }, {
    [dateField]: '2026-09-30',
    [authorField]: { Id: 42, Title: 'Example Author' },
    [categoryField]: { Label: '19', WssId: 19 },
    FieldValuesAsText: { [categoryField]: "Leaders' Corner - Using Microsoft 365" }
  });
  const result = await readNewsPageData(context, rest.getJson);
  assert.equal(result.date.text, 'September 30, 2026');
  assert.deepEqual(result.authors, [{ id: 42, name: 'Example Author' }]);
  assert.deepEqual(result.categories, ["Leaders' Corner - Using Microsoft 365"]);
  assert.deepEqual(result.missingFields, []);
  const schemaRequest = decodeURIComponent(rest.requests[0]);
  assert.ok(schemaRequest.includes(`InternalName eq '${authorField}'`));
  assert.ok(schemaRequest.includes(`InternalName eq '${categoryField}'`));
  assert.match(rest.requests[1], /FieldValuesAsText\/FHPulseNewsPageCategory&\$expand=FHPulseNewsPageAuthor,FieldValuesAsText$/);
  assert.deepEqual(rest.scopes, ['web', 'web']);
});

test('keeps readable fields if the taxonomy lookup fails and skips a blank category', async () => {
  const multiple = stubRest({ value: [dateSchema, authorSchema, { ...categorySchema, TypeAsString: 'TaxonomyFieldTypeMulti' }] }, {
    [dateField]: '2026-09-30',
    [authorField]: { Id: 42, Title: 'Example Author' },
    [categoryField]: { results: [{ Label: ' Microsoft Teams ', WssId: 12 }, { Label: '19', WssId: 19 }] }
  }, new Error('Forbidden'));
  const result = await readNewsPageData(context, multiple.getJson);
  assert.deepEqual(result.categories, ['Microsoft Teams']);
  assert.equal(result.categoryUnavailable, true);
  assert.equal(result.date.text, 'September 30, 2026');
  assert.equal(result.authors[0].name, 'Example Author');

  const blank = stubRest({ value: [categorySchema] }, { [categoryField]: null });
  const blankResult = await readNewsPageData(context, blank.getJson);
  assert.deepEqual(blankResult.categories, []);
  assert.equal(blankResult.categoryUnavailable, false);
  assert.equal(blank.requests.length, 2);
});

test('resolves the lookup ID returned by both category projections', async () => {
  const rest = stubRest({ value: [categorySchema] }, {
    [categoryField]: { Label: '104', WssId: 104 },
    FieldValuesAsText: { [categoryField]: '104' }
  }, { value: [{ Id: 104, Title: "Leaders' Corner - Using Microsoft 365" }] });
  const result = await readNewsPageData(context, rest.getJson);
  assert.deepEqual(result.categories, ["Leaders' Corner - Using Microsoft 365"]);
  assert.equal(result.categoryUnavailable, false);
  assert.deepEqual(rest.scopes, ['web', 'web', 'site']);
  assert.equal(
    decodeURIComponent(rest.requests[2]),
    "/_api/web/lists/GetByTitle('TaxonomyHiddenList')/items?$select=Id,Title&$filter=Id eq 104"
  );
});

test('batches category IDs in field order and preserves a genuine numeric term name', async () => {
  const rest = stubRest({ value: [{ ...categorySchema, TypeAsString: 'TaxonomyFieldTypeMulti' }] }, {
    [categoryField]: { results: [
      { Label: '104', WssId: 104 },
      { Label: '2026', WssId: 105 },
      { Label: '106', WssId: 106 }
    ] },
    FieldValuesAsText: { [categoryField]: '104;#2026;#106' }
  }, { value: [{ Id: 106, Title: 'Last Category' }, { Id: 104, Title: 'First Category' }] });
  const result = await readNewsPageData(context, rest.getJson);
  assert.deepEqual(result.categories, ['First Category', '2026', 'Last Category']);
  assert.equal(result.categoryUnavailable, false);
  assert.equal(rest.requests.length, 3);
  assert.match(decodeURIComponent(rest.requests[2]), /\$filter=Id eq 104 or Id eq 106$/);
});

test('supports the alternate internal names when the verified names are unavailable', async () => {
  const rest = stubRest({
    value: [
      dateSchema,
      { ...authorSchema, InternalName: alternateAuthorField },
      { ...categorySchema, InternalName: alternateCategoryField }
    ]
  }, {
    [alternateAuthorField]: { Id: 42, Title: 'Example Author' },
    FieldValuesAsText: { [alternateCategoryField]: 'Example Category' }
  });
  const { authors, categories, missingFields } = await readNewsPageData(context, rest.getJson);
  assert.deepEqual(authors, [{ id: 42, name: 'Example Author' }]);
  assert.deepEqual(categories, ['Example Category']);
  assert.deepEqual(missingFields, []);
  const schemaRequest = decodeURIComponent(rest.requests[0]);
  assert.ok(schemaRequest.includes(`InternalName eq '${alternateAuthorField}'`));
  assert.ok(schemaRequest.includes(`InternalName eq '${alternateCategoryField}'`));
  assert.match(rest.requests[1], /FieldValuesAsText\/FHNewsPageCategory&\$expand=FHNewsPageAuthor,FieldValuesAsText$/);
});

test('prefers the verified internal names when both sets are available', async () => {
  const rest = stubRest({
    value: [
      { ...authorSchema, InternalName: alternateAuthorField },
      { ...categorySchema, InternalName: alternateCategoryField },
      authorSchema,
      categorySchema
    ]
  }, {
    [authorField]: { Id: 42, Title: 'Example Author' },
    [categoryField]: { Label: 'Example Category', WssId: 19 }
  });
  const { authors, categories } = await readNewsPageData(context, rest.getJson);
  assert.equal(authors[0].name, 'Example Author');
  assert.deepEqual(categories, ['Example Category']);
  assert.doesNotMatch(rest.requests[1], /FHNewsPageAuthor|FHNewsPageCategory/);
});
