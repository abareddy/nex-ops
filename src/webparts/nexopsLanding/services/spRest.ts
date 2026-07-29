import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

// ── Generic SharePoint REST helpers shared by the standalone page components
// (Organization Chart, News & Updates). Kept separate from NexopsLanding.tsx's own
// private copies so those existing call sites are never touched by this file.

export const getSiteUrl = (ctx: WebPartContext): string => ctx.pageContext.web.absoluteUrl;

export const fetchJson = async (context: WebPartContext, url: string): Promise<any> => {
  const res: SPHttpClientResponse = await context.spHttpClient.get(url, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } });
  if (!res.ok) throw new Error('SP fetch failed: ' + res.status + ' ' + url);
  return res.json();
};

/** GET without throwing — avoids breaking a page when a list/property is missing. */
export const fetchJsonSafe = async (context: WebPartContext, url: string): Promise<any | null> => {
  try {
    return await fetchJson(context, url);
  } catch (err) {
    console.warn('SP fetch skipped:', url, err);
    return null;
  }
};

export const extractListItemsFromResponse = (data: {
  value?: unknown[];
  d?: { results?: unknown[] };
} | null | undefined): any[] => {
  if (!data) return [];
  if (Array.isArray(data.value)) return data.value;
  if (data.d && Array.isArray(data.d.results)) return data.d.results;
  return [];
};

export const relativeTime = (iso: string): string => {
  if (!iso) return '';
  const then = new Date(iso).getTime();
  if (isNaN(then)) return '';
  const diffMin = Math.round((Date.now() - then) / 60000);
  if (diffMin <= 1) return 'Just now';
  if (diffMin < 60) return diffMin + 'm ago';
  const h = Math.floor(diffMin / 60);
  if (h < 24) return h + 'h ago';
  return Math.floor(h / 24) + 'd ago';
};

// ── DataCenter helpers — used by pages that need to filter or assign a DataCenter tag ──────
export const AUTHOR_GROUP_NAME = 'NexopsAuthor';

export const checkIsGroupMember = async (context: WebPartContext, groupName: string): Promise<boolean> => {
  const url = getSiteUrl(context) + "/_api/web/currentuser/groups?$select=Title";
  const data = await fetchJsonSafe(context, url);
  const groups = extractListItemsFromResponse(data) as { Title: string }[];
  return groups.some(g => g.Title === groupName);
};

/** Untagged (blank DataCenter) items are treated as "all sites" and always shown; a tagged
 * one only shows when it matches the viewer's currently selected DC. If the viewer has no DC
 * of their own selected, nothing is filtered out. */
export const matchesSelectedDataCenter = (itemDc: string | undefined | null, selectedDataCenter: string): boolean => {
  if (!selectedDataCenter) return true;
  if (!itemDc) return true;
  return itemDc === selectedDataCenter;
};

export interface IDataCenterChoice { code: string; place: string; raw: string; }

// DataCenter is a MultiChoice field on the DataCenter list — SharePoint returns its value as
// either a plain array or a {results:[...]} wrapper, never a single string.
const extractMultiChoiceValues = (value: unknown): string[] => {
  if (Array.isArray(value)) return value as string[];
  if (value && typeof value === 'object' && Array.isArray((value as { results?: unknown[] }).results)) {
    return (value as { results: string[] }).results;
  }
  if (typeof value === 'string' && value) return [value];
  return [];
};

// Choice values look like "DXB01-Meydan 01" — code and place separated by a bare dash, no
// surrounding spaces.
const parseDataCenterChoice = (raw: string): IDataCenterChoice => {
  const trimmed = raw.trim();
  const dashIdx = trimmed.indexOf('-');
  return dashIdx > -1
    ? { code: trimmed.slice(0, dashIdx).trim(), place: trimmed.slice(dashIdx + 1).trim(), raw: trimmed }
    : { code: trimmed, place: '', raw: trimmed };
};

/** The full universe of valid DC codes, sourced from the DataCenter list's own Choice field
 * definition — used to populate a Data Center picker for assigning/tagging content. */
export const fetchDataCenterChoices = async (context: WebPartContext): Promise<IDataCenterChoice[]> => {
  const url = getSiteUrl(context) + "/_api/web/lists/getbytitle('DataCenter')/fields/getbytitle('DataCenter')?$select=Choices";
  const data = await fetchJsonSafe(context, url);
  return extractMultiChoiceValues(data?.Choices).map(parseDataCenterChoice);
};

// ── Generic list item CRUD — shared by any authoring UI (e.g. the News & Updates content hub) ──

export const createListItem = async (
  context: WebPartContext,
  listName: string,
  fields: Record<string, unknown>
): Promise<void> => {
  const url = getSiteUrl(context) + `/_api/web/lists/getbytitle('${listName}')/items`;
  const res: SPHttpClientResponse = await context.spHttpClient.post(url, SPHttpClient.configurations.v1, {
    headers: {
      'Accept': 'application/json;odata=nometadata',
      'Content-Type': 'application/json;odata=nometadata',
      'odata-version': '',
    },
    body: JSON.stringify(fields),
  });
  if (!res.ok) throw new Error('Create item failed: ' + res.status);
};

export const updateListItem = async (
  context: WebPartContext,
  listName: string,
  itemId: number,
  fields: Record<string, unknown>
): Promise<void> => {
  const url = getSiteUrl(context) + `/_api/web/lists/getbytitle('${listName}')/items(${itemId})`;
  const res: SPHttpClientResponse = await context.spHttpClient.post(url, SPHttpClient.configurations.v1, {
    headers: {
      'Accept': 'application/json;odata=nometadata',
      'Content-Type': 'application/json;odata=nometadata',
      'odata-version': '',
      'IF-MATCH': '*',
      'X-HTTP-Method': 'MERGE',
    },
    body: JSON.stringify(fields),
  });
  if (!res.ok) throw new Error('Update item failed: ' + res.status);
};

export const deleteListItem = async (
  context: WebPartContext,
  listName: string,
  itemId: number
): Promise<void> => {
  const url = getSiteUrl(context) + `/_api/web/lists/getbytitle('${listName}')/items(${itemId})`;
  const res: SPHttpClientResponse = await context.spHttpClient.post(url, SPHttpClient.configurations.v1, {
    headers: {
      'Accept': 'application/json;odata=nometadata',
      'odata-version': '',
      'IF-MATCH': '*',
      'X-HTTP-Method': 'DELETE',
    },
  });
  if (!res.ok) throw new Error('Delete item failed: ' + res.status);
};

/** Sets a single-choice DataCenter field (code only, e.g. "DXB01") on an existing list item —
 * lets an author tag/re-tag content (e.g. a published News post) directly from the webpart,
 * instead of needing to edit the item's properties in SharePoint itself. */
export const updateListItemDataCenter = async (
  context: WebPartContext,
  listName: string,
  itemId: number,
  dataCenterCode: string
): Promise<void> => updateListItem(context, listName, itemId, { DataCenter: dataCenterCode });
