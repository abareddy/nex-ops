/** Must match react-svg-worldmap internal layout (960 base width, 3:4 ratio, translate Y 240). */
export const WORLD_MAP_HEIGHT_RATIO = 3 / 4;
export const WORLD_MAP_BASE_WIDTH = 960;
export const WORLD_MAP_TRANSLATE_Y = 240;

/** Default d3.geoMercator() scale and translate — matches react-svg-worldmap paths. */
const MERCATOR_SCALE = 152.94790031131143;
const MERCATOR_TX = 480;
const MERCATOR_TY = 250;

/** d3 geoMercator: Y is inverted for SVG (y grows downward). */
export const mercatorProject = (lng: number, lat: number): [number, number] => {
  const rad = Math.PI / 180;
  const x = MERCATOR_SCALE * (lng * rad) + MERCATOR_TX;
  const y = MERCATOR_TY - MERCATOR_SCALE * Math.log(Math.tan(Math.PI / 4 + (lat * rad) / 2));
  return [x, y];
};

/** Pin position inside WorldMap's inner `<g transform="scale(s/w) translate(0,240)">`. */
export const latLngToMapGroupCoords = (lat: number, lng: number): { x: number; y: number } | null => {
  if (isNaN(lat) || isNaN(lng)) return null;
  const [x, y] = mercatorProject(lng, lat);
  return { x, y };
};

/** Measured world-map SVG + overlay box aligned to its on-screen bounds. */
export interface IMapOverlayBox {
  svgWidth: number;
  svgHeight: number;
  scale: number;
  offsetTop: number;
  offsetLeft: number;
  displayWidth: number;
  displayHeight: number;
}

export const emptyOverlayBox = (): IMapOverlayBox => ({
  svgWidth: 0,
  svgHeight: 0,
  scale: 0,
  offsetTop: 0,
  offsetLeft: 0,
  displayWidth: 0,
  displayHeight: 0,
});

/** @deprecated Use IMapOverlayBox */
export type IMapSvgMetrics = IMapOverlayBox;

/** Approximate view bounds for single-country auto-fit (lat/lng). */
export const COUNTRY_VIEW_BOUNDS: Record<string, { minLat: number; maxLat: number; minLng: number; maxLng: number }> = {
  AE: { minLat: 22.8, maxLat: 26.1, minLng: 51.5, maxLng: 56.2 },
  SA: { minLat: 16.0, maxLat: 32.5, minLng: 34.5, maxLng: 55.5 },
  OM: { minLat: 16.5, maxLat: 26.5, minLng: 52.0, maxLng: 60.0 },
  QA: { minLat: 24.4, maxLat: 26.2, minLng: 50.7, maxLng: 51.7 },
  KW: { minLat: 28.5, maxLat: 30.1, minLng: 46.5, maxLng: 48.5 },
  BH: { minLat: 25.8, maxLat: 26.3, minLng: 50.3, maxLng: 50.8 },
  EG: { minLat: 22.0, maxLat: 31.7, minLng: 24.7, maxLng: 36.9 },
  JO: { minLat: 29.2, maxLat: 33.4, minLng: 34.9, maxLng: 39.3 },
  TR: { minLat: 36.0, maxLat: 42.1, minLng: 26.0, maxLng: 44.8 },
  IN: { minLat: 8.0, maxLat: 35.5, minLng: 68.0, maxLng: 97.5 },
  SG: { minLat: 1.15, maxLat: 1.48, minLng: 103.6, maxLng: 104.1 },
  US: { minLat: 24.5, maxLat: 49.5, minLng: -125.0, maxLng: -66.5 },
  GB: { minLat: 49.9, maxLat: 60.9, minLng: -8.6, maxLng: 1.8 },
  DE: { minLat: 47.3, maxLat: 55.1, minLng: 5.9, maxLng: 15.0 },
  FR: { minLat: 41.3, maxLat: 51.1, minLng: -5.1, maxLng: 9.6 },
  NL: { minLat: 50.7, maxLat: 53.6, minLng: 3.3, maxLng: 7.2 },
  IE: { minLat: 51.4, maxLat: 55.4, minLng: -10.5, maxLng: -5.9 },
  MY: { minLat: 0.9, maxLat: 7.4, minLng: 99.6, maxLng: 119.3 },
  ID: { minLat: -11.0, maxLat: 6.0, minLng: 95.0, maxLng: 141.0 },
  CN: { minLat: 18.2, maxLat: 53.6, minLng: 73.5, maxLng: 135.0 },
  JP: { minLat: 24.0, maxLat: 45.6, minLng: 122.9, maxLng: 153.0 },
};

export interface IMapFitView {
  scale: number;
  translateX: number;
  translateY: number;
}

interface ILatLngBounds {
  minLat: number;
  maxLat: number;
  minLng: number;
  maxLng: number;
}

const expandSpan = (min: number, max: number, minSpan: number): [number, number] => {
  const span = max - min;
  if (span >= minSpan) return [min, max];
  const pad = (minSpan - span) / 2;
  return [min - pad, max + pad];
};

const toDisplayCoords = (lng: number, lat: number, baseScale: number): [number, number] => {
  const [x, y] = mercatorProject(lng, lat);
  return [x * baseScale, (y + WORLD_MAP_TRANSLATE_Y) * baseScale];
};

const displayBBox = (bounds: ILatLngBounds, baseScale: number): { minX: number; maxX: number; minY: number; maxY: number } => {
  const corners: [number, number][] = [
    toDisplayCoords(bounds.minLng, bounds.minLat, baseScale),
    toDisplayCoords(bounds.maxLng, bounds.minLat, baseScale),
    toDisplayCoords(bounds.minLng, bounds.maxLat, baseScale),
    toDisplayCoords(bounds.maxLng, bounds.maxLat, baseScale),
  ];
  const xs = corners.map(c => c[0]);
  const ys = corners.map(c => c[1]);
  return {
    minX: Math.min(...xs),
    maxX: Math.max(...xs),
    minY: Math.min(...ys),
    maxY: Math.max(...ys),
  };
};

/** CSS transform to fit all site pins within the map stage. Returns null for world view. */
export const computeMapFitView = (
  pins: { lat: number; lng: number }[],
  stageWidth: number,
  singleCountryIso?: string,
  paddingRatio = 0.04,
  maxZoom = 20,
  minSpanDeg = 1.0,
): IMapFitView | null => {
  if (stageWidth <= 0) return null;

  const valid = pins.filter(p => !isNaN(p.lat) && !isNaN(p.lng));
  if (valid.length === 0) return null;

  let minLat: number;
  let maxLat: number;
  let minLng: number;
  let maxLng: number;

  const country = singleCountryIso ? COUNTRY_VIEW_BOUNDS[singleCountryIso.toUpperCase()] : undefined;
  if (country) {
    minLat = country.minLat;
    maxLat = country.maxLat;
    minLng = country.minLng;
    maxLng = country.maxLng;
  } else {
    minLat = Math.min(...valid.map(p => p.lat));
    maxLat = Math.max(...valid.map(p => p.lat));
    minLng = Math.min(...valid.map(p => p.lng));
    maxLng = Math.max(...valid.map(p => p.lng));
  }

  const latSpan = maxLat - minLat || minSpanDeg;
  const lngSpan = maxLng - minLng || minSpanDeg;
  minLat -= latSpan * paddingRatio;
  maxLat += latSpan * paddingRatio;
  minLng -= lngSpan * paddingRatio;
  maxLng += lngSpan * paddingRatio;

  [minLat, maxLat] = expandSpan(minLat, maxLat, minSpanDeg);
  [minLng, maxLng] = expandSpan(minLng, maxLng, minSpanDeg);

  const baseScale = stageWidth / WORLD_MAP_BASE_WIDTH;
  const stageHeight = stageWidth * WORLD_MAP_HEIGHT_RATIO;
  const bbox = displayBBox({ minLat, maxLat, minLng, maxLng }, baseScale);
  const bboxW = bbox.maxX - bbox.minX;
  const bboxH = bbox.maxY - bbox.minY;
  if (bboxW <= 0 || bboxH <= 0) return null;

  let scale = Math.min(stageWidth / bboxW, stageHeight / bboxH);
  if (scale <= 1) return null;
  scale = Math.min(scale, maxZoom);

  const scaledW = bboxW * scale;
  const scaledH = bboxH * scale;
  const translateX = (stageWidth - scaledW) / 2 - bbox.minX * scale;
  const translateY = (stageHeight - scaledH) / 2 - bbox.minY * scale;

  return { scale, translateX, translateY };
};
