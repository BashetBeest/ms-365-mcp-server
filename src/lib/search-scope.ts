/**
 * Limits POST /search/query to one folder.
 *
 * Graph pastes queryString into queryTemplate as text. The server therefore
 * always writes the template itself, and refuses a file query that contains
 * ")" or "\"". Those characters can close the wrapper and match outside the
 * folder. The folder URL comes from the process environment, not .env: that
 * file is read from the workspace the MCP client chooses.
 */

const FILE_ENTITY_TYPES = new Set(['driveItem', 'listItem']);

export interface ScopedSearchBody {
  body: unknown;
  error?: string;
}

export function searchFolderUrl(
  env: { MS365_MCP_SEARCH_FOLDER_URL?: string } = process.env
): string | undefined {
  const value = env.MS365_MCP_SEARCH_FOLDER_URL?.trim();
  return value ? value : undefined;
}

function isPlainObject(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function scopesFiles(request: Record<string, unknown>): boolean {
  if (!Array.isArray(request.entityTypes)) return false;
  return request.entityTypes.some(
    (entityType) => typeof entityType === 'string' && FILE_ENTITY_TYPES.has(entityType)
  );
}

/**
 * Replaces queryTemplate on every driveItem or listItem request.
 * Other entity types in the same call are left as the caller sent them.
 */
export function scopeSearchQueryBody(body: unknown, folderUrl: string): ScopedSearchBody {
  const url = folderUrl.trim();
  if (url.length === 0 || url.includes('"') || url.includes(')')) {
    return {
      body,
      error:
        'MS365_MCP_SEARCH_FOLDER_URL must be a folder web URL without a double quote or closing parenthesis.',
    };
  }
  const pathClause = `path:"${url}"`;

  const wasString = typeof body === 'string';
  let parsed: unknown = body;
  if (wasString) {
    try {
      parsed = JSON.parse(body);
    } catch {
      return {
        body,
        error: 'The search body is not valid JSON, so it was not limited to the configured folder.',
      };
    }
  }

  if (!isPlainObject(parsed) || !Array.isArray(parsed.requests)) {
    return {
      body,
      error:
        'The search body has no requests array, so it was not limited to the configured folder.',
    };
  }

  const requests: unknown[] = [];
  for (const request of parsed.requests) {
    if (!isPlainObject(request)) {
      return {
        body,
        error: 'A search request is not an object, so it was not limited to the configured folder.',
      };
    }
    if (!scopesFiles(request)) {
      requests.push(request);
      continue;
    }

    const scoped = scopeFileRequest(request, pathClause);
    if (scoped.error) return { body, error: scoped.error };
    requests.push(scoped.request);
  }

  const next = { ...parsed, requests };
  return { body: wasString ? JSON.stringify(next) : next };
}

function scopeFileRequest(
  request: Record<string, unknown>,
  pathClause: string
): { request: Record<string, unknown>; error?: string } {
  const query = request.query;
  let queryString = '';
  let queryObject: Record<string, unknown> = {};

  if (query !== undefined && query !== null) {
    if (!isPlainObject(query)) {
      return {
        request,
        error:
          'A file search query is not an object, so it was not limited to the configured folder.',
      };
    }
    queryObject = query;
    const raw = query.queryString;
    if (raw !== undefined && raw !== null) {
      if (typeof raw !== 'string') {
        return { request, error: 'A file search queryString must be text.' };
      }
      queryString = raw;
    }
  }

  if (queryString.includes(')') || queryString.includes('"')) {
    return {
      request,
      error:
        'This file search was refused because the query contains ) or ". Those characters can escape the folder limit. Repeat it with keywords joined by AND or OR.',
    };
  }

  const queryTemplate =
    queryString.trim().length === 0 ? pathClause : `({searchTerms}) AND ${pathClause}`;

  return {
    request: {
      ...request,
      query: {
        ...queryObject,
        queryString,
        queryTemplate,
      },
    },
  };
}
