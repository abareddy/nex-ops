import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { DEFAULT_DC_PORTFOLIO_SITE_URL } from './dcPortfolioService';

// Same LISTSHUB site as the Data Center Portfolio list (for now — planned to move to its own
// site later) — Key Highlights' Active Capacity and Energy Usage tiles are sourced from this
// monthly per-DC tracker.
// The list's URL/folder segment, confirmed directly from the list's own address bar
// (.../Lists/REG%20%20Operations%20Sustainability%20Tracker/...). This is a verified fact, not
// a guess — unlike the list's display Title, which SharePoint lets an editor rename at any time
// without touching the URL, so getbytitle('<current title>') is unreliable here (it has 404'd
// under more than one guessed title already). Addressing the list by this path via getList()
// works regardless of what the Title has been renamed to, so it's tried first.
const LIST_URL_SEGMENT = 'REG  Operations Sustainability Tracker';
// Title guesses kept only as a fallback if the list is ever moved/recreated at a different URL.
const LIST_TITLE_GUESSES = [
  'NXO-OPS-REG-01303 Operations Sustainability Tracker',
  'Operations Sustainability Tracker',
  LIST_URL_SEGMENT,
];

// "Data Center Code" is a Lookup field pointing at the DC Asset Register list — confirmed from
// a live item payload, where the item carries "Data_x0020_Center_x0020_CodeId": 11 (a Lookup
// item Id, not text) alongside DC Name "Zayed 01", which matches DC Asset Register row Id 11
// ("AAN02" / "Zayed 01"). The list's own Title column is blank on every row, so it can't be used
// for matching — the lookup has to be expanded to read the Asset Register's "DC Code" text
// ("DC_x0020_Code" internal name) or its Title as a fallback.
const DC_CODE_LOOKUP_FIELD = 'Data_x0020_Center_x0020_Code';

export interface ISustainabilityHighlights {
  activeCapacityPct: number | null;
  energyUsageGWh: number | null;
}

type SpListItem = Record<string, unknown>;

interface ISpFieldDef {
  Title?: string;
  InternalName?: string;
  StaticName?: string;
}

const fetchJson = async (context: WebPartContext, url: string): Promise<unknown> => {
  const res: SPHttpClientResponse = await context.spHttpClient.get(
    url,
    SPHttpClient.configurations.v1,
    { headers: { Accept: 'application/json;odata=nometadata' } }
  );
  if (!res.ok) throw new Error(`SP fetch failed: ${res.status} ${url}`);
  return res.json();
};

/** Display name (Title) → internal field name, discovered so we don't have to hardcode the
 * cryptic "field_0" / "field_16" style internal names this list's columns were created with. */
const discoverFieldMap = async (context: WebPartContext, baseUrl: string, listPath: string): Promise<Record<string, string>> => {
  const encodedPath = encodeURIComponent(listPath);
  const attempts = [
    `${baseUrl}/_api/web/getList('${encodedPath}')/fields?$select=Title,InternalName,StaticName&$filter=Hidden eq false&$top=300`,
    ...LIST_TITLE_GUESSES.map(title =>
      `${baseUrl}/_api/web/lists/getbytitle('${encodeURIComponent(title)}')/fields?$select=Title,InternalName,StaticName&$filter=Hidden eq false&$top=300`
    ),
  ];
  for (const url of attempts) {
    try {
      const data = await fetchJson(context, url) as { value?: ISpFieldDef[] };
      const fields = data.value || [];
      if (fields.length === 0) continue;
      const map: Record<string, string> = {};
      fields.forEach(f => {
        if (f.Title) map[f.Title.toLowerCase()] = f.InternalName || f.StaticName || '';
      });
      return map;
    } catch {
      // try next
    }
  }
  return {};
};

export const fetchSustainabilityHighlights = async (
  context: WebPartContext,
  siteUrlOverride?: string,
  dcCode?: string
): Promise<ISustainabilityHighlights> => {
  const baseUrl = ((siteUrlOverride && siteUrlOverride.trim()) || DEFAULT_DC_PORTFOLIO_SITE_URL).replace(/\/$/, '');
  const listPath = `/sites/LISTSHUB/Lists/${LIST_URL_SEGMENT}`;
  const encodedPath = encodeURIComponent(listPath);

  const fieldMap = await discoverFieldMap(context, baseUrl, listPath);
  const reportingPeriodField = fieldMap['reporting period'] || 'field_0';
  const utilizationField = fieldMap['percentage of utilization'] || '';
  const facilityKwhField = fieldMap['month total facility electrical consumption [kwh]'] || '';
  const normalizedDcCode = (dcCode || '').trim().toUpperCase();

  // Expand the "Data Center Code" lookup so each item carries its DC Asset Register row inline
  // (DC Code text + Title) instead of just the bare lookup Id. $expand alone isn't enough —
  // SharePoint only returns the expanded item's extra columns when they're also named in
  // $select (bare $expand falls back to a mostly-empty default shape), so both are required.
  const expandParam = `$expand=${DC_CODE_LOOKUP_FIELD}`;
  const selectParam = `$select=*,${DC_CODE_LOOKUP_FIELD}/DC_x0020_Code,${DC_CODE_LOOKUP_FIELD}/Title`;
  const itemUrls = [
    `${baseUrl}/_api/web/getList('${encodedPath}')/items?$top=2000&${expandParam}&${selectParam}`,
    ...LIST_TITLE_GUESSES.map(title => `${baseUrl}/_api/web/lists/getbytitle('${encodeURIComponent(title)}')/items?$top=2000&${expandParam}&${selectParam}`),
  ];

  for (const url of itemUrls) {
    try {
      const data = await fetchJson(context, url) as { value?: SpListItem[] };
      const allItems = data.value || [];
      if (allItems.length === 0) continue;

      // Scope to the signed-in user's selected DC (matched on the expanded Data Center Code
      // lookup's DC Code / Title text) so Key Highlights reflects that site instead of a
      // portfolio-wide aggregate. No DC selected falls back to every row, same as before.
      const items = normalizedDcCode
        ? allItems.filter(it => {
            const lookup = it[DC_CODE_LOOKUP_FIELD] as { DC_x0020_Code?: string; Title?: string } | undefined;
            const code = (lookup?.DC_x0020_Code || lookup?.Title || '').trim().toUpperCase();
            return code === normalizedDcCode;
          })
        : allItems;
      if (items.length === 0) continue;

      // Aggregate only the most recent Reporting Period so a stale month's rows don't dilute
      // the average/sum shown on the homepage.
      let latest = '';
      items.forEach(it => {
        const raw = it[reportingPeriodField];
        if (typeof raw === 'string' && raw > latest) latest = raw;
      });
      if (!latest) continue;

      const latestRows = items.filter(it => it[reportingPeriodField] === latest);

      const utilVals = latestRows
        .map(it => parseFloat(String(it[utilizationField])))
        .filter(v => !isNaN(v));
      const activeCapacityPct = utilVals.length > 0
        ? (utilVals.reduce((a, b) => a + b, 0) / utilVals.length) * 100
        : null;

      const kwhVals = latestRows
        .map(it => parseFloat(String(it[facilityKwhField])))
        .filter(v => !isNaN(v));
      const energyUsageGWh = kwhVals.length > 0
        ? kwhVals.reduce((a, b) => a + b, 0) / 1000000
        : null;

      return { activeCapacityPct, energyUsageGWh };
    } catch (err) {
      console.warn('Operations Sustainability Tracker fetch failed:', url, err);
    }
  }

  return { activeCapacityPct: null, energyUsageGWh: null };
};
