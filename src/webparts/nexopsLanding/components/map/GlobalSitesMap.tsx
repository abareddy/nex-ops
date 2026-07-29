import * as React from 'react';
import * as L from 'leaflet';
import 'leaflet/dist/leaflet.css';
import { MapContainer, TileLayer, Marker, Tooltip, useMap } from 'react-leaflet';
import styles from '../NexopsLanding.module.scss';
import { ISitePin, ICountryMapEntry, SiteCategory } from '../../services/dcPortfolioService';
import { COUNTRY_VIEW_BOUNDS } from './worldMapProjection';

// Esri World Imagery — free, no API key required.
const SATELLITE_TILE_URL = 'https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}';
const SATELLITE_ATTRIBUTION = 'Tiles &copy; Esri — Source: Esri, Maxar, Earthstar Geographics, and the GIS User Community';

const PIN_COLORS = {
  operating: '#27AE60',
  construction: '#F59E0B',
  future: '#0050E2',
  default: '#70DB4D',
};

export interface IGlobalSitesMapProps {
  sitePins: ISitePin[];
  /** @deprecated Use sitePins */
  cityPins?: ISitePin[];
  countryMapData?: ICountryMapEntry[];
  className?: string;
}

export const getSitePinColor = (category: SiteCategory): string => {
  if (category === 'construction') return PIN_COLORS.construction;
  if (category === 'future') return PIN_COLORS.future;
  if (category === 'operating') return PIN_COLORS.operating;
  return PIN_COLORS.default;
};

/** @deprecated Use getSitePinColor */
export const getCityPinColor = (pin: ISitePin): string => getSitePinColor(pin.category);

// Classic teardrop "place" marker (same glyph used elsewhere in this app for location icons) —
// rendered as a small standalone SVG for Leaflet's divIcon, so pins keep their current look.
const PIN_GLYPH_PATH = 'M12 2C8.13 2 5 5.13 5 9c0 5.25 7 13 7 13s7-7.75 7-13c0-3.87-3.13-7-7-7z';
const pinIconCache: Record<string, L.DivIcon> = {};
const buildPinIcon = (color: string): L.DivIcon => {
  if (!pinIconCache[color]) {
    pinIconCache[color] = L.divIcon({
      className: styles.leafletPinIcon,
      html: `<svg width="24" height="24" viewBox="0 0 24 24" xmlns="http://www.w3.org/2000/svg">
        <path d="${PIN_GLYPH_PATH}" fill="${color}" stroke="#ffffff" stroke-width="1.1"/>
        <circle cx="12" cy="9" r="2.6" fill="#ffffff"/>
      </svg>`,
      iconSize: [24, 24],
      iconAnchor: [12, 22],
    });
  }
  return pinIconCache[color];
};

/** Keeps Leaflet's internal size cache in sync with its container's actual pixel size.
 * Without this, changing the browser's zoom level reflows the flex layout (the map's
 * container genuinely resizes), but Leaflet never re-measures it — so it keeps rendering
 * at the old scale, which reads as the map "growing"/misaligning relative to everything
 * else on the page, since only Leaflet's canvas is sized via cached JS math instead of
 * plain CSS. */
const MapResizeHandler: React.FC = () => {
  const map = useMap();
  React.useEffect(() => {
    const container = map.getContainer();
    const ro = new ResizeObserver(() => map.invalidateSize());
    ro.observe(container);
    return () => ro.disconnect();
  }, [map]);
  return null;
};

/** Zooms/pans to fit all site pins (or a single country's known bounds) — same framing logic as before. */
const FitBounds: React.FC<{ pins: ISitePin[]; singleCountryIso?: string }> = ({ pins, singleCountryIso }) => {
  const map = useMap();

  React.useEffect(() => {
    const country = singleCountryIso ? COUNTRY_VIEW_BOUNDS[singleCountryIso.toUpperCase()] : undefined;
    if (country) {
      map.fitBounds(
        [[country.minLat, country.minLng], [country.maxLat, country.maxLng]],
        { padding: [24, 24] }
      );
      return;
    }

    const valid = pins.filter(p => !isNaN(p.lat) && !isNaN(p.lng));
    if (valid.length > 0) {
      const bounds = L.latLngBounds(valid.map(p => [p.lat, p.lng] as [number, number]));
      map.fitBounds(bounds, { padding: [30, 30], maxZoom: 6 });
      return;
    }

    map.setView([20, 30], 2);
  }, [map, pins, singleCountryIso]);

  return null;
};

/** One pin per data center at exact GPS; hover shows DC Name. */
const GlobalSitesMap: React.FC<IGlobalSitesMapProps> = ({
  sitePins,
  cityPins,
  countryMapData = [],
  className = '',
}) => {
  const pins = sitePins.length > 0 ? sitePins : (cityPins || []);
  const singleCountryIso = countryMapData.length === 1 ? countryMapData[0].country : undefined;
  const validPins = React.useMemo(() => pins.filter(p => !isNaN(p.lat) && !isNaN(p.lng)), [pins]);

  return (
    <div className={`${styles.globalMapStack} ${className}`}>
      <div className={styles.mapStage}>
        <MapContainer
          className={styles.leafletContainer}
          center={[20, 30]}
          zoom={2}
          minZoom={1}
          maxBounds={[[-85, -180], [85, 180]]}
          maxBoundsViscosity={1.0}
          scrollWheelZoom={false}
          attributionControl={false}
        >
          <TileLayer url={SATELLITE_TILE_URL} attribution={SATELLITE_ATTRIBUTION} />
          {validPins.map(pin => (
            <Marker key={pin.key} position={[pin.lat, pin.lng]} icon={buildPinIcon(getSitePinColor(pin.category))}>
              <Tooltip direction="top" offset={[0, -20]} className={styles.leafletTooltip}>
                {pin.dcName}
              </Tooltip>
            </Marker>
          ))}
          <MapResizeHandler />
          <FitBounds pins={validPins} singleCountryIso={singleCountryIso} />
        </MapContainer>
      </div>
    </div>
  );
};

export default GlobalSitesMap;
