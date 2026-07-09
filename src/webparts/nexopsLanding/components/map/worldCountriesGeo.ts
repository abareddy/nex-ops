import type { FeatureCollection, Geometry } from 'geojson';
// Same low-resolution (110m) world country dataset family used by most d3/topojson-based
// map components — bundled locally so the map never needs a network call to render.
import * as worldTopology from 'world-atlas/countries-110m.json';

// topojson-client ships JS with no usable published type declarations (its @types package
// depends on the now-unpublished "topojson-specification" package), so it's consumed here
// as an untyped module — this is the only place that touches it.
// eslint-disable-next-line @typescript-eslint/no-var-requires
const topojsonClient = require('topojson-client') as { feature: (topology: any, object: any) => any };

/** World country borders as GeoJSON — converted once at module load, no network fetch. */
export const WORLD_COUNTRIES_GEOJSON: FeatureCollection<Geometry> = topojsonClient.feature(
  worldTopology,
  (worldTopology as any).objects.countries
);
