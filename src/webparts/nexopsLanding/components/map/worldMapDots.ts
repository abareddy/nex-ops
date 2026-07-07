/** Rough land regions for dotted map background (lat/lng bounding boxes). */
const LAND_REGIONS: Array<{ latMin: number; latMax: number; lngMin: number; lngMax: number }> = [
    { latMin: 15, latMax: 72, lngMin: -170, lngMax: -52 },
    { latMin: -56, latMax: 13, lngMin: -82, lngMax: -34 },
    { latMin: 35, latMax: 71, lngMin: -25, lngMax: 45 },
    { latMin: -35, latMax: 37, lngMin: -18, lngMax: 52 },
    { latMin: -10, latMax: 77, lngMin: 25, lngMax: 180 },
    { latMin: 50, latMax: 77, lngMin: -180, lngMax: -100 },
    { latMin: -45, latMax: -10, lngMin: 110, lngMax: 155 },
    { latMin: -47, latMax: -34, lngMin: 165, lngMax: 180 },
  ];
  
  const isOnLand = (lat: number, lng: number): boolean =>
    LAND_REGIONS.some(r => lat >= r.latMin && lat <= r.latMax && lng >= r.lngMin && lng <= r.lngMax);
  
  export interface IMapDot {
    cx: number;
    cy: number;
  }
  
  /** Generate dotted-map background positions in SVG viewBox 0 0 360 180. */
  export const generateWorldDots = (step = 3): IMapDot[] => {
    const dots: IMapDot[] = [];
    for (let lat = -60; lat <= 75; lat += step) {
      for (let lng = -180; lng < 180; lng += step) {
        if (!isOnLand(lat, lng)) continue;
        dots.push({ cx: lng + 180, cy: 90 - lat });
      }
    }
    return dots;
  };
  
  export const latLngToSvg = (lat: number, lng: number): { x: number; y: number } => ({
    x: lng + 180,
    y: 90 - lat,
  });
  