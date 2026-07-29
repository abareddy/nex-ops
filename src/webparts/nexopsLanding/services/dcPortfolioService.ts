import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

export const DEFAULT_DC_PORTFOLIO_SITE_URL =
  'https://khazna1973.sharepoint.com/sites/LISTSHUB';

const LIST_TITLE = 'Data Center Portfolio';

export type SiteCategory = 'operating' | 'construction' | 'future' | 'excluded';

export interface IDcPortfolioItem {
  id: number;
  dcName: string;
  dcCode: string;
  city: string;
  country: string;
  status: string;
  assetStatus: string;
  lat: number;
  lng: number;
  category: SiteCategory;
  designPue?: number;
}

/** One map pin per data center row (exact GPS). */
export interface ISitePin {
  key: string;
  id: number;
  dcName: string;
  city: string;
  country: string;
  lat: number;
  lng: number;
  category: SiteCategory;
}

/** @deprecated Use ISitePin — kept for backward compatibility */
export type ICityPin = ISitePin;

export interface IGlobalMapStats {
  operating: number;
  construction: number;
  future: number;
  countries: number;
}

export interface ICountryMapEntry {
  country: string;
  value: number;
  countryName: string;
  tooltipContent: string;
}

export interface IDcPortfolioMapData {
  items: IDcPortfolioItem[];
  /** Every classified row (unlike `items`/`sitePins`, not filtered down to ones with valid GPS) —
   * use this for portfolio-wide aggregates like Key Highlights so DCs without coordinates aren't
   * silently dropped from the count. */
  allItems: IDcPortfolioItem[];
  sitePins: ISitePin[];
  /** @deprecated Use sitePins */
  cityPins: ISitePin[];
  countryMapData: ICountryMapEntry[];
  globalStats: IGlobalMapStats;
}

type SpListItem = Record<string, unknown> & {
  Id?: number;
  FieldValuesAsText?: Record<string, string | undefined>;
};

interface IFieldMap {
  city: string;
  country: string;
  status: string;
  assetStatus: string;
  gps: string;
  dcName: string;
}

const GPS_STRING_PATTERN = /-?\d+(?:\.\d+)?\s*[,;\s]\s*-?\d+(?:\.\d+)?/;

/** Known city centroids — used to fix swapped GPS and infer country when SP column is blank. */
const CITY_LOOKUP: Record<string, { country: string; lat: number; lng: number }> = {
  'abu dhabi': { country: 'United Arab Emirates', lat: 24.4539, lng: 54.3773 },
  'dubai': { country: 'United Arab Emirates', lat: 25.2048, lng: 55.2708 },
  'al ain': { country: 'United Arab Emirates', lat: 24.2075, lng: 55.7447 },
  'sharjah': { country: 'United Arab Emirates', lat: 25.3463, lng: 55.4209 },
  'ajman': { country: 'United Arab Emirates', lat: 25.4052, lng: 55.5136 },
  'dammam': { country: 'Saudi Arabia', lat: 26.3927, lng: 49.9777 },
  'riyadh': { country: 'Saudi Arabia', lat: 24.7136, lng: 46.6753 },
  'jeddah': { country: 'Saudi Arabia', lat: 21.4858, lng: 39.1925 },
  'cairo': { country: 'Egypt', lat: 30.0444, lng: 31.2357 },
};

const inferCountryFromCity = (city: string): string => {
  const key = (city || '').toLowerCase().trim();
  return CITY_LOOKUP[key]?.country || '';
};

const isNearCity = (lat: number, lng: number, city: string): boolean => {
  const ref = CITY_LOOKUP[(city || '').toLowerCase().trim()];
  if (!ref) return lat >= -60 && lat <= 75 && lng >= -180 && lng <= 180;
  return Math.abs(lat - ref.lat) <= 6 && Math.abs(lng - ref.lng) <= 6;
};

const fieldToString = (val: unknown): string => {
  if (val === null || val === undefined) return '';
  if (typeof val === 'string') return val.trim();
  if (typeof val === 'number' && !isNaN(val)) return String(val);
  if (typeof val === 'object') {
    const o = val as Record<string, unknown>;
    if (typeof o.Label === 'string' && o.Label.trim()) return o.Label.trim();
    if (typeof o.label === 'string' && o.label.trim()) return o.label.trim();
    if (typeof o.Value === 'string' && o.Value.trim()) return o.Value.trim();
    if (typeof o.value === 'string' && o.value.trim()) return o.value.trim();
  }
  return '';
};

const pickField = (item: SpListItem, ...keys: string[]): string => {
  for (const key of keys) {
    if (!key) continue;
    const val = item[key];
    const str = fieldToString(val);
    if (str) return str;
  }
  const text = item.FieldValuesAsText;
  if (text) {
    for (const key of keys) {
      if (!key) continue;
      const tv = text[key];
      if (tv && tv.trim()) return tv.trim();
    }
  }
  return '';
};

/** Case-insensitive match on column display or internal name. */
const pickFieldByName = (item: SpListItem, ...names: string[]): string => {
  const targets = names.map(n => n.toLowerCase());
  const sources: Record<string, unknown>[] = [item];
  if (item.FieldValuesAsText) sources.push(item.FieldValuesAsText);

  for (const source of sources) {
    for (const key of Object.keys(source)) {
      if (targets.indexOf(key.toLowerCase()) >= 0) {
        const str = fieldToString(source[key]);
        if (str) return str;
      }
    }
  }
  return '';
};

const pickFieldFuzzy = (item: SpListItem, ...patterns: RegExp[]): string => {
  const sources: Record<string, unknown>[] = [item];
  if (item.FieldValuesAsText) sources.push(item.FieldValuesAsText);

  for (const source of sources) {
    for (const key of Object.keys(source)) {
      if (key === 'Id' || key.indexOf('__') === 0 || key === 'FieldValuesAsText') continue;
      if (!patterns.some(p => p.test(key))) continue;
      const str = fieldToString(source[key]);
      if (str) return str;
    }
  }
  return '';
};

export const parseGps = (raw: string): { lat: number; lng: number } | null => {
  if (!raw || /^tbc$/i.test(raw.trim())) return null;
  const match = raw.trim().match(GPS_STRING_PATTERN);
  if (!match) return null;
  const parts = match[0].split(/[,;\s]+/).map(p => p.trim()).filter(Boolean);
  if (parts.length < 2) return null;
  const a = parseFloat(parts[0]);
  const b = parseFloat(parts[1]);
  if (isNaN(a) || isNaN(b)) return null;
  return resolveLatLngOrder(a, b);
};

/** Detect and fix swapped lat/lng (common when SharePoint stores Longitude first). */
export const resolveLatLngOrder = (a: number, b: number): { lat: number; lng: number } | null => {
  if (Math.abs(a) > 90 && Math.abs(b) <= 90) return { lat: b, lng: a };
  if (Math.abs(b) > 90 && Math.abs(a) <= 90) return { lat: a, lng: b };

  // Both could be lat or lng (e.g. UAE lat≈24 lng≈55). If first value looks like longitude, swap.
  if (a > 35 && b >= -35 && b <= 35) return { lat: b, lng: a };
  if (b > 35 && a >= -35 && a <= 35) return { lat: a, lng: b };

  const lat = a;
  const lng = b;
  if (lat < -90 || lat > 90 || lng < -180 || lng > 180) return null;
  return { lat, lng };
};

/** Fix swapped or invalid GPS using city reference; fall back to city centroid. */
export const normalizeGps = (
  lat: number,
  lng: number,
  city: string
): { lat: number; lng: number } | null => {
  if (isNaN(lat) || isNaN(lng)) {
    const ref = CITY_LOOKUP[(city || '').toLowerCase().trim()];
    return ref ? { lat: ref.lat, lng: ref.lng } : null;
  }
  if (isNearCity(lat, lng, city)) return { lat, lng };
  if (isNearCity(lng, lat, city)) return { lat: lng, lng: lat };
  const resolved = resolveLatLngOrder(lat, lng);
  if (resolved && isNearCity(resolved.lat, resolved.lng, city)) return resolved;
  const ref = CITY_LOOKUP[(city || '').toLowerCase().trim()];
  if (ref) return { lat: ref.lat, lng: ref.lng };
  if (lat >= -90 && lat <= 90 && lng >= -180 && lng <= 180) return { lat, lng };
  return null;
};

const extractGpsFromItem = (item: SpListItem, fieldMap?: IFieldMap): { lat: number; lng: number } | null => {
  const gpsKeys = [
    fieldMap?.gps,
    'GPS_x0020_Coordinates_x0020_Latitude_x0020_Longitude_x0020__x005b_DD_x005d_',
    'GPSCoordinatesLatitudeLongitudeDD',
    'GPS Coordinates Latitude Longitude [DD]',
    'GPSCoordinates',
  ].filter(Boolean) as string[];

  const explicit = pickField(item, ...gpsKeys);
  const fromExplicit = parseGps(explicit);
  if (fromExplicit) return fromExplicit;

  const fuzzyGps = pickFieldFuzzy(item, /gps/i, /coordinate/i, /latitude.*longitude/i);
  const fromFuzzy = parseGps(fuzzyGps);
  if (fromFuzzy) return fromFuzzy;

  const latRaw =
    pickFieldByName(item, 'Latitude', 'Lat') ||
    pickFieldFuzzy(item, /^latitude$/i, /^lat$/i);
  const lngRaw =
    pickFieldByName(item, 'Longitude', 'Lng', 'Long') ||
    pickFieldFuzzy(item, /^longitude$/i, /^lng$/i, /^long$/i);
  if (latRaw && lngRaw) {
    const a = parseFloat(latRaw);
    const b = parseFloat(lngRaw);
    if (!isNaN(a) && !isNaN(b)) {
      const resolved = resolveLatLngOrder(a, b);
      if (resolved) return resolved;
    }
  }

  for (const key of Object.keys(item)) {
    const val = item[key];
    if (val && typeof val === 'object' && !Array.isArray(val)) {
      const geo = val as Record<string, unknown>;
      const lat = geo.Latitude ?? geo.latitude;
      const lng = geo.Longitude ?? geo.longitude;
      if (typeof lat === 'number' && typeof lng === 'number') {
        const resolved = resolveLatLngOrder(lat, lng);
        if (resolved) return resolved;
      }
    }
    if (typeof val === 'string' && GPS_STRING_PATTERN.test(val)) {
      const parsed = parseGps(val);
      if (parsed) return parsed;
    }
  }

  return null;
};

/** Map Status column values → operating / construction / future. */
export const classifySite = (status: string, assetStatus?: string): SiteCategory => {
  const s = (status || '').toLowerCase().trim();
  const a = (assetStatus || '').toLowerCase().trim();

  // Primary: Status column (Operation, Implementation, Planning, etc.)
  if (s === 'operation' || s.indexOf('operating') >= 0) return 'operating';
  if (s === 'implementation' || s.indexOf('under construction') >= 0 || s.indexOf('construction') >= 0) {
    return 'construction';
  }
  if (s === 'planning' || s === 'opportunity' || s.indexOf('future') >= 0 || s.indexOf('pipeline') >= 0) {
    return 'future';
  }

  // Fallback: Asset Status column
  if (a.indexOf('in operation') >= 0 || a.indexOf('operation') >= 0) return 'operating';
  if (a.indexOf('in delivery') >= 0 || a.indexOf('delivery') >= 0) return 'construction';
  if (a.indexOf('in pipeline') >= 0 || a.indexOf('pipeline') >= 0) return 'future';

  if (s === 'other' && a.indexOf('operation') >= 0) return 'operating';
  if (!s && !a) return 'excluded';
  return 'excluded';
};

const extractFields = (item: SpListItem, fieldMap?: IFieldMap): {
  dcName: string;
  dcCode: string;
  city: string;
  country: string;
  status: string;
  assetStatus: string;
  designPue?: number;
} => {
  const dcName =
    (fieldMap?.dcName ? pickField(item, fieldMap.dcName) : '') ||
    pickFieldByName(item, 'DC Name', 'DCName', 'Title') ||
    pickField(item, 'Title') ||
    pickFieldFuzzy(item, /dc.*name/i);

  const dcCode =
    pickFieldByName(item, 'DC Code', 'DCCode') ||
    pickFieldFuzzy(item, /^dc.*code$/i);

  const city =
    (fieldMap?.city ? pickField(item, fieldMap.city) : '') ||
    pickFieldByName(item, 'City', 'City0') ||
    pickFieldFuzzy(item, /^city$/i, /city/i);

  const country =
    (fieldMap?.country ? pickField(item, fieldMap.country) : '') ||
    pickFieldByName(item, 'Country', 'Country0') ||
    pickFieldFuzzy(item, /^country$/i, /country/i);

  const status =
    (fieldMap?.status ? pickField(item, fieldMap.status) : '') ||
    pickFieldByName(item, 'Status') ||
    pickFieldFuzzy(item, /^status$/i);

  const assetStatus =
    (fieldMap?.assetStatus ? pickField(item, fieldMap.assetStatus) : '') ||
    pickFieldByName(item, 'Asset Status', 'Asset_x0020_Status', 'AssetStatus') ||
    pickFieldFuzzy(item, /asset.*status/i);

  const designPueRaw =
    pickFieldByName(item, 'Design PUE', 'DesignPUE') ||
    pickFieldFuzzy(item, /design.*pue/i);
  const designPueParsed = parseFloat(designPueRaw);
  const designPue = !isNaN(designPueParsed) && designPueParsed > 0 ? designPueParsed : undefined;

  return { dcName, dcCode, city, country, status, assetStatus, designPue };
};

const mapListItemForStats = (item: SpListItem, fieldMap?: IFieldMap): IDcPortfolioItem | null => {
  const { dcName, dcCode, city, country, status, assetStatus, designPue } = extractFields(item, fieldMap);

  if (!dcName && !city && !country) return null;

  const category = classifySite(status, assetStatus);
  if (category === 'excluded') return null;

  // Pin placement uses GPS Coordinates Latitude Longitude [DD] only.
  const gps = extractGpsFromItem(item, fieldMap);
  let lat = gps?.lat ?? NaN;
  let lng = gps?.lng ?? NaN;
  if (gps && city && !isNearCity(lat, lng, city) && isNearCity(lng, lat, city)) {
    lat = gps.lng;
    lng = gps.lat;
  }
  const resolvedCountry = country || inferCountryFromCity(city);

  return {
    id: typeof item.Id === 'number' ? item.Id : 0,
    dcName: dcName || city || `Site ${item.Id || ''}`.trim(),
    dcCode,
    city,
    country: resolvedCountry || 'Unknown',
    status,
    assetStatus,
    lat,
    lng,
    category,
    designPue,
  };
};

const mapListItemForPin = (item: IDcPortfolioItem): IDcPortfolioItem | null => {
  if (isNaN(item.lat) || isNaN(item.lng)) return null;
  return item;
};

export interface IKeyHighlightStats {
  /** Average Design PUE across currently-operating DCs, or null if none have a Design PUE value. */
  pue: number | null;
  /** % of registered (non-excluded) DCs that are "In Operation" — a portfolio-operational-ratio
   * proxy, not a true monitored SLA uptime figure (neither source list tracks outages). */
  uptimePct: number | null;
}

/** Scoped to the signed-in user's selected DC (matched on DC Code) when provided, so PUE
 * Efficiency and Uptime reflect that site instead of a portfolio-wide aggregate — same scoping
 * as the Sustainability Tracker-sourced Active Capacity / Energy Usage tiles. No DC selected
 * falls back to every row. */
export const computeKeyHighlightStats = (allItems: IDcPortfolioItem[], dcCode?: string): IKeyHighlightStats => {
  const normalizedDcCode = (dcCode || '').trim().toUpperCase();
  const scopedItems = normalizedDcCode
    ? allItems.filter(i => i.dcCode.trim().toUpperCase() === normalizedDcCode)
    : allItems;

  const { operating, construction, future } = computeGlobalTotals(scopedItems);
  const total = operating + construction + future;
  const uptimePct = total > 0 ? (operating / total) * 100 : null;

  const pueVals = scopedItems
    .filter(i => i.category === 'operating' && typeof i.designPue === 'number')
    .map(i => i.designPue as number);
  const pue = pueVals.length > 0 ? pueVals.reduce((a, b) => a + b, 0) / pueVals.length : null;

  return { pue, uptimePct };
};

export const computeGlobalTotals = (items: IDcPortfolioItem[]): IGlobalMapStats => {
  const countries = new Set<string>();
  let operating = 0;
  let construction = 0;
  let future = 0;

  items.forEach(item => {
    if (item.country) countries.add(item.country.toLowerCase());
    if (item.category === 'operating') operating++;
    else if (item.category === 'construction') construction++;
    else if (item.category === 'future') future++;
  });

  return { operating, construction, future, countries: countries.size };
};

export const buildSitePins = (items: IDcPortfolioItem[]): ISitePin[] =>
  items.map(item => ({
    key: `site-${item.id}`,
    id: item.id,
    dcName: item.dcName,
    city: item.city,
    country: item.country,
    lat: item.lat,
    lng: item.lng,
    category: item.category,
  }));

/** Map country display name → ISO 3166-1 alpha-2 for react-svg-worldmap. */
export const countryToIso = (name: string): string => {
  const n = (name || '').toLowerCase().trim();
  const map: Record<string, string> = {
    'united arab emirates': 'AE',
    'uae': 'AE',
    'saudi arabia': 'SA',
    'ksa': 'SA',
    'kingdom of saudi arabia': 'SA',
    'turkey': 'TR',
    'türkiye': 'TR',
    'turkiye': 'TR',
    'oman': 'OM',
    'egypt': 'EG',
    'qatar': 'QA',
    'kuwait': 'KW',
    'bahrain': 'BH',
    'jordan': 'JO',
    'india': 'IN',
    'singapore': 'SG',
    'united states': 'US',
    'usa': 'US',
    'united kingdom': 'GB',
    'uk': 'GB',
    'germany': 'DE',
    'france': 'FR',
    'netherlands': 'NL',
    'ireland': 'IE',
    'malaysia': 'MY',
    'indonesia': 'ID',
    'china': 'CN',
    'japan': 'JP',
    'australia': 'AU',
    'canada': 'CA',
    'brazil': 'BR',
    'mexico': 'MX',
    'south africa': 'ZA',
    'nigeria': 'NG',
    'kenya': 'KE',
    'pakistan': 'PK',
    'tunisia': 'TN',
    'morocco': 'MA',
    'spain': 'ES',
    'italy': 'IT',
  };
  return map[n] || '';
};

const categoryToMapValue = (category: SiteCategory): number => {
  if (category === 'construction') return 2;
  if (category === 'future') return 3;
  return 1;
};

/** Country shading data for react-svg-worldmap. */
export const buildCountryMapData = (items: IDcPortfolioItem[]): ICountryMapEntry[] => {
  const byIso: Record<string, {
    countryName: string;
    cities: string[];
    maxVal: number;
    operating: number;
    construction: number;
    future: number;
  }> = {};

  items.forEach(item => {
    const iso = countryToIso(item.country);
    if (!iso) return;
    if (!byIso[iso]) {
      byIso[iso] = {
        countryName: item.country,
        cities: [],
        maxVal: 1,
        operating: 0,
        construction: 0,
        future: 0,
      };
    }
    const g = byIso[iso];
    if (item.city && g.cities.indexOf(item.city) < 0) g.cities.push(item.city);
    const val = categoryToMapValue(item.category);
    if (val > g.maxVal) g.maxVal = val;
    if (item.category === 'operating') g.operating++;
    else if (item.category === 'construction') g.construction++;
    else if (item.category === 'future') g.future++;
  });

  return Object.keys(byIso).map(iso => {
    const g = byIso[iso];
    return {
      country: iso,
      value: g.maxVal,
      countryName: g.countryName,
      tooltipContent: [
        g.countryName,
        `Operating: ${g.operating}`,
        `Under Construction: ${g.construction}`,
        `Future: ${g.future}`,
        g.cities.length > 0 ? `Cities: ${g.cities.join(', ')}` : '',
      ].filter(Boolean).join(' | '),
    };
  });
};

export const buildMapData = (rawItems: SpListItem[], fieldMap?: IFieldMap): IDcPortfolioMapData => {
  const allItems = rawItems
    .map(item => mapListItemForStats(item, fieldMap))
    .filter((item): item is IDcPortfolioItem => item !== null);

  const pinItems = allItems
    .map(mapListItemForPin)
    .filter((item): item is IDcPortfolioItem => item !== null);

  const sitePins = buildSitePins(pinItems);
  const countryMapData = buildCountryMapData(allItems);

  console.info(
    'Data Center Portfolio map:',
    rawItems.length, 'rows,',
    allItems.length, 'classified,',
    sitePins.length, 'site pins,',
    countryMapData.length, 'countries'
  );
  if (sitePins.length > 0) {
    console.info('Site pins sample:', sitePins.slice(0, 5).map(p => `${p.dcName} (${p.lat.toFixed(4)}, ${p.lng.toFixed(4)})`));
  }

  if (allItems.length === 0 && rawItems.length > 0) {
    console.warn('Data Center Portfolio: rows returned but none mapped. Sample item:', rawItems[0]);
  }

  return {
    items: pinItems,
    allItems,
    sitePins,
    cityPins: sitePins,
    countryMapData,
    globalStats: computeGlobalTotals(allItems),
  };
};

const normalizeSiteUrl = (url: string): string => url.trim().replace(/\/$/, '');

const fetchJson = async (context: WebPartContext, url: string): Promise<unknown> => {
  const res: SPHttpClientResponse = await context.spHttpClient.get(
    url,
    SPHttpClient.configurations.v1,
    { headers: { Accept: 'application/json;odata=nometadata' } }
  );
  if (!res.ok) throw new Error(`SP fetch failed: ${res.status} ${url}`);
  return res.json();
};

const extractItems = (data: { value?: SpListItem[]; d?: { results?: SpListItem[] } } | null): SpListItem[] => {
  if (!data) return [];
  if (Array.isArray(data.value)) return data.value;
  if (data.d && Array.isArray(data.d.results)) return data.d.results;
  return [];
};

interface ISpFieldDef {
  Title?: string;
  InternalName?: string;
  StaticName?: string;
}

const discoverFieldMap = async (context: WebPartContext, baseUrl: string): Promise<IFieldMap | undefined> => {
  try {
    const url = `${baseUrl}/_api/web/lists/getbytitle('${LIST_TITLE}')/fields?$select=Title,InternalName,StaticName&$filter=Hidden eq false&$top=100`;
    const data = await fetchJson(context, url) as { value?: ISpFieldDef[] };
    const fields = data.value || [];
    if (fields.length === 0) return undefined;

    const find = (...titles: string[]): string => {
      for (const t of titles) {
        const f = fields.filter(
          fd => (fd.Title || '').toLowerCase() === t.toLowerCase()
        )[0];
        if (f) return f.InternalName || f.StaticName || '';
      }
      return '';
    };

    const map: IFieldMap = {
      city: find('City'),
      country: find('Country'),
      status: find('Status'),
      assetStatus: find('Asset Status'),
      gps: find('GPS Coordinates Latitude Longitude [DD]', 'GPS Coordinates'),
      dcName: find('DC Name', 'Title'),
    };

    console.info('Data Center Portfolio field map:', map);
    return map;
  } catch (err) {
    console.warn('Field discovery failed:', err);
    return undefined;
  }
};

const buildItemUrls = (baseUrl: string): string[] => {
  let listPath = `/sites/LISTSHUB/Lists/${LIST_TITLE}`;
  try {
    const pathname = new URL(baseUrl).pathname.replace(/\/$/, '');
    listPath = `${pathname}/Lists/${LIST_TITLE}`;
  } catch { /* use default */ }
  const encoded = encodeURIComponent(listPath);
  return [
    `${baseUrl}/_api/web/lists/getbytitle('${LIST_TITLE}')/items?$top=500&$expand=FieldValuesAsText`,
    `${baseUrl}/_api/web/lists/getbytitle('${LIST_TITLE}')/items?$top=500`,
    `${baseUrl}/_api/web/getList('${encoded}')/items?$top=500&$expand=FieldValuesAsText`,
    `${baseUrl}/_api/web/getList('${encoded}')/items?$top=500`,
  ];
};

export const fetchDcPortfolio = async (
  context: WebPartContext,
  siteUrlOverride?: string
): Promise<IDcPortfolioMapData> => {
  const siteUrls = [
    normalizeSiteUrl((siteUrlOverride && siteUrlOverride.trim()) || DEFAULT_DC_PORTFOLIO_SITE_URL),
    normalizeSiteUrl(context.pageContext.web.absoluteUrl),
  ];

  // De-dupe site URLs
  const uniqueSites: string[] = [];
  siteUrls.forEach(u => { if (u && uniqueSites.indexOf(u) < 0) uniqueSites.push(u); });

  for (const baseUrl of uniqueSites) {
    const fieldMap = await discoverFieldMap(context, baseUrl);

    for (const url of buildItemUrls(baseUrl)) {
      try {
        const data = await fetchJson(context, url) as { value?: SpListItem[]; d?: { results?: SpListItem[] } };
        const rawItems = extractItems(data);
        if (rawItems.length === 0) continue;

        console.info('Data Center Portfolio loaded from:', url);
        console.info('Sample keys:', Object.keys(rawItems[0]));
        if (rawItems[0].FieldValuesAsText) {
          console.info('FieldValuesAsText keys:', Object.keys(rawItems[0].FieldValuesAsText));
        }

        const result = buildMapData(rawItems, fieldMap);
        if (result.globalStats.operating + result.globalStats.construction + result.globalStats.future > 0) {
          return result;
        }
      } catch (err) {
        console.warn('Data Center Portfolio fetch failed:', url, err);
      }
    }
  }

  console.warn('Data Center Portfolio: no data loaded from any URL');
  return { items: [], allItems: [], sitePins: [], cityPins: [], countryMapData: [], globalStats: { operating: 0, construction: 0, future: 0, countries: 0 } };
};
