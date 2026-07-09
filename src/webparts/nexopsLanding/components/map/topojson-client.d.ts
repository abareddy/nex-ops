// topojson-client ships no type declarations of its own, and the @types package that used to
// cover it depends on the now-unpublished "topojson-specification" package. Declared ambient
// here (per TypeScript's own suggested fix) so the untyped require() in worldCountriesGeo.ts
// compiles — every call site casts the result to a concrete type immediately after.
declare module 'topojson-client';

// Side-effect-only import of leaflet's stylesheet (import 'leaflet/dist/leaflet.css' in
// GlobalSitesMap.tsx) — webpack handles the actual CSS loading, this just satisfies tsc.
declare module 'leaflet/dist/leaflet.css';
