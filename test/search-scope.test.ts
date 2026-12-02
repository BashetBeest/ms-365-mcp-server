import { describe, expect, it } from 'vitest';
import { scopeSearchQueryBody, searchFolderUrl } from '../src/lib/search-scope.js';

const FOLDER = 'https://contoso.sharepoint.com/Shared Documents/Projects/Folder';
const PATH_CLAUSE = `path:"${FOLDER}"`;

describe('scopeSearchQueryBody', () => {
  it('wraps an OR query so both terms stay inside the folder', () => {
    const result = scopeSearchQueryBody(
      {
        requests: [
          {
            entityTypes: ['driveItem'],
            query: { queryString: 'budget OR invoice' },
          },
        ],
      },
      FOLDER
    );

    expect(result.error).toBeUndefined();
    expect(result.body).toEqual({
      requests: [
        {
          entityTypes: ['driveItem'],
          query: {
            queryString: 'budget OR invoice',
            queryTemplate: `({searchTerms}) AND ${PATH_CLAUSE}`,
          },
        },
      ],
    });
  });

  it('drops a caller template that would widen the path', () => {
    const result = scopeSearchQueryBody(
      {
        requests: [
          {
            entityTypes: ['listItem'],
            query: {
              queryString: 'budget',
              queryTemplate: '{searchTerms}) OR (path:"https://contoso.sharepoint.com"',
            },
          },
        ],
      },
      FOLDER
    );

    expect(result.error).toBeUndefined();
    const query = (result.body as { requests: { query: { queryTemplate: string } }[] }).requests[0]
      .query;
    expect(query.queryTemplate).toBe(`({searchTerms}) AND ${PATH_CLAUSE}`);
  });

  it('refuses a queryString that closes the wrapper', () => {
    const closed = scopeSearchQueryBody(
      {
        requests: [
          {
            entityTypes: ['driveItem'],
            query: { queryString: 'budget) OR (path:"https://contoso.sharepoint.com"' },
          },
        ],
      },
      FOLDER
    );
    const quoted = scopeSearchQueryBody(
      {
        requests: [
          {
            entityTypes: ['driveItem'],
            query: { queryString: '"annual report"' },
          },
        ],
      },
      FOLDER
    );

    expect(closed.error).toContain(') or "');
    expect(closed.body).toMatchObject({
      requests: [{ query: { queryString: 'budget) OR (path:"https://contoso.sharepoint.com"' } }],
    });
    expect(quoted.error).toContain(') or "');
  });

  it('uses the path clause alone when the query is empty', () => {
    const result = scopeSearchQueryBody(
      {
        requests: [
          { entityTypes: ['driveItem'], query: { queryString: '   ' }, from: 0, size: 10 },
        ],
      },
      FOLDER
    );

    expect(result.error).toBeUndefined();
    expect(result.body).toEqual({
      requests: [
        {
          entityTypes: ['driveItem'],
          query: { queryString: '   ', queryTemplate: PATH_CLAUSE },
          from: 0,
          size: 10,
        },
      ],
    });
  });

  it('rewrites a JSON string body and returns a string', () => {
    const result = scopeSearchQueryBody(
      JSON.stringify({
        requests: [{ entityTypes: ['driveItem'], query: { queryString: 'budget OR invoice' } }],
      }),
      FOLDER
    );

    expect(result.error).toBeUndefined();
    expect(typeof result.body).toBe('string');
    expect(JSON.parse(result.body as string)).toEqual({
      requests: [
        {
          entityTypes: ['driveItem'],
          query: {
            queryString: 'budget OR invoice',
            queryTemplate: `({searchTerms}) AND ${PATH_CLAUSE}`,
          },
        },
      ],
    });
  });

  it('leaves a mail request unchanged, including a quote in its query', () => {
    const body = {
      requests: [
        {
          entityTypes: ['message'],
          query: { queryString: '"status update"', queryTemplate: '{searchTerms}' },
        },
      ],
    };

    const result = scopeSearchQueryBody(body, FOLDER);

    expect(result.error).toBeUndefined();
    expect(result.body).toEqual(body);
  });

  it('reads the folder URL from the environment and ignores a blank value', () => {
    expect(searchFolderUrl({ MS365_MCP_SEARCH_FOLDER_URL: `  ${FOLDER}  ` })).toBe(FOLDER);
    expect(searchFolderUrl({})).toBeUndefined();
    expect(searchFolderUrl({ MS365_MCP_SEARCH_FOLDER_URL: '   ' })).toBeUndefined();
  });
});
