import * as React from 'react';
import WorldMap, { DataItem } from 'react-svg-worldmap';
import styles from '../NexopsLanding.module.scss';
import { ISitePin, ICountryMapEntry, SiteCategory } from '../../services/dcPortfolioService';
import {
  computeMapFitView,
  emptyOverlayBox,
  IMapOverlayBox,
  latLngToMapGroupCoords,
  WORLD_MAP_BASE_WIDTH,
  WORLD_MAP_TRANSLATE_Y,
} from './worldMapProjection';

const PIN_COLORS = {
  operating: '#27AE60',
  construction: '#F59E0B',
  future: '#0050E2',
  default: '#70DB4D',
};

/** Teardrop map pin — tip at (0,0), head above (reference: classic location marker). */
const PIN_HEAD_Y = -6.4;
const PIN_PATH = [
  `M 0,0`,
  `L -3,-4.5`,
  `Q -4.2,-5.5 -4.2,-7.6`,
  `A 4.2,4.2 0 1,1 4.2,-7.6`,
  `Q 4.2,-5.5 3,-4.5`,
  `Z`,
].join(' ');
const PIN_HOLE_R = 1.65;
/** Screen pin size ≈ pathHeight × this × (stageWidth / 960); independent of map fit zoom. */
const PIN_VISUAL_SCALE = 3.6;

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

const PinTooltip: React.FC<{ dcName: string }> = ({ dcName }) => (
  <div className={styles.mapPinTooltip} role="tooltip">
    <p className={styles.mapPinTooltipTitleOnly}>{dcName}</p>
  </div>
);

/** Track container width — WorldMap `responsive` caps at 75% viewport and leaves gaps on large screens. */
const useStageWidth = (stageRef: React.RefObject<HTMLDivElement>): number => {
  const [width, setWidth] = React.useState(0);

  React.useLayoutEffect(() => {
    const stage = stageRef.current;
    if (!stage) return undefined;

    const measure = (): void => {
      const w = Math.floor(stage.clientWidth);
      if (w > 0) setWidth(w);
    };

    measure();

    if (typeof ResizeObserver !== 'undefined') {
      const ro = new ResizeObserver(measure);
      ro.observe(stage);
      return () => ro.disconnect();
    }

    window.addEventListener('resize', measure);
    return () => window.removeEventListener('resize', measure);
  }, [stageRef]);

  return width;
};

const useMapOverlayBox = (
  zoomLayerRef: React.RefObject<HTMLDivElement>,
  stageWidth: number
): IMapOverlayBox => {
  const [box, setBox] = React.useState<IMapOverlayBox>(emptyOverlayBox());

  React.useLayoutEffect(() => {
    const layer = zoomLayerRef.current;
    if (!layer || stageWidth <= 0) return undefined;

    const measure = (): void => {
      const svg = layer.querySelector(`.${styles.worldMapInner} svg`) as SVGSVGElement | null;
      if (!svg) return;

      const svgRect = svg.getBoundingClientRect();
      const svgWidth = svg.width.baseVal.value || svgRect.width;
      const svgHeight = svg.height.baseVal.value || svgRect.height;
      if (!svgWidth || !svgHeight || !svgRect.width || !svgRect.height) return;

      setBox({
        svgWidth,
        svgHeight,
        scale: svgWidth / WORLD_MAP_BASE_WIDTH,
        offsetTop: 0,
        offsetLeft: 0,
        displayWidth: svgRect.width,
        displayHeight: svgRect.height,
      });
    };

    const rafId = requestAnimationFrame(measure);

    if (typeof ResizeObserver !== 'undefined') {
      const ro = new ResizeObserver(() => requestAnimationFrame(measure));
      ro.observe(layer);
      const svg = layer.querySelector(`.${styles.worldMapInner} svg`);
      if (svg) ro.observe(svg);
      return () => {
        cancelAnimationFrame(rafId);
        ro.disconnect();
      };
    }

    window.addEventListener('resize', measure);
    return () => {
      cancelAnimationFrame(rafId);
      window.removeEventListener('resize', measure);
    };
  }, [zoomLayerRef, stageWidth]);

  return box;
};

const MapPinMarker: React.FC<{
  pin: ISitePin;
  color: string;
  pinScale: number;
  onHover: (pin: ISitePin | null) => void;
}> = ({ pin, color, pinScale, onHover }) => {
  const coords = latLngToMapGroupCoords(pin.lat, pin.lng);
  if (!coords) return null;

  return (
    <g
      transform={`translate(${coords.x}, ${coords.y}) scale(${pinScale})`}
      className={styles.mapPinSvgMarker}
      onMouseEnter={() => onHover(pin)}
      onMouseLeave={() => onHover(null)}
      onFocus={() => onHover(pin)}
      onBlur={() => onHover(null)}
      tabIndex={0}
      role="img"
      aria-label={pin.dcName}
    >
      <path d={PIN_PATH} fill={color} stroke="#ffffff" strokeWidth={0.9} strokeLinejoin="round" />
      <circle cx={0} cy={PIN_HEAD_Y} r={PIN_HOLE_R} fill="#ffffff" />
    </g>
  );
};

/** One pin per data center at exact GPS; hover shows DC Name. */
const GlobalSitesMap: React.FC<IGlobalSitesMapProps> = ({
  sitePins,
  cityPins,
  countryMapData = [],
  className = '',
}) => {
  const pins = sitePins.length > 0 ? sitePins : (cityPins || []);
  const [hovered, setHovered] = React.useState<ISitePin | null>(null);
  const stageRef = React.useRef<HTMLDivElement>(null);
  const zoomLayerRef = React.useRef<HTMLDivElement>(null);
  const stageWidth = useStageWidth(stageRef);
  const overlay = useMapOverlayBox(zoomLayerRef, stageWidth);

  const singleCountryIso = countryMapData.length === 1 ? countryMapData[0].country : undefined;
  const fitView = React.useMemo(
    () => computeMapFitView(pins, stageWidth, singleCountryIso),
    [pins, stageWidth, singleCountryIso]
  );
  const pinScale = React.useMemo(
    () => (fitView ? (1 / fitView.scale) * PIN_VISUAL_SCALE : PIN_VISUAL_SCALE),
    [fitView]
  );

  const worldData = React.useMemo((): DataItem<number>[] => [], []);

  return (
    <div className={`${styles.globalMapStack} ${className}`}>
      <div className={styles.mapStage} ref={stageRef}>
        <div
          ref={zoomLayerRef}
          className={styles.mapZoomLayer}
          style={fitView ? {
            transform: `translate(${fitView.translateX}px, ${fitView.translateY}px) scale(${fitView.scale})`,
            transformOrigin: '0 0',
          } : undefined}
        >
          {stageWidth > 0 && (
            <WorldMap
              data={worldData}
              size={stageWidth}
              color="#27AE60"
              backgroundColor="#EEF2F8"
              borderColor="#475569"
              strokeOpacity={0.85}
              richInteraction={false}
              containerClassName={styles.worldMapInner}
              regionClassName={styles.worldMapRegion}
              styleFunction={() => ({
                fill: '#CBD5E1',
                stroke: '#475569',
                strokeWidth: 0.6,
                strokeOpacity: 0.9,
              })}
            />
          )}
          {overlay.scale > 0 && overlay.displayWidth > 0 && (
            <svg
              className={styles.mapPinSvg}
              viewBox={`0 0 ${overlay.svgWidth} ${overlay.svgHeight}`}
              preserveAspectRatio="xMidYMid meet"
              aria-hidden={pins.length === 0}
            >
              <g transform={`scale(${overlay.scale}) translate(0, ${WORLD_MAP_TRANSLATE_Y})`}>
                {pins.map(pin => (
                  <MapPinMarker
                    key={pin.key}
                    pin={pin}
                    color={getSitePinColor(pin.category)}
                    pinScale={pinScale}
                    onHover={setHovered}
                  />
                ))}
              </g>
            </svg>
          )}
        </div>
      </div>
      {hovered && <PinTooltip dcName={hovered.dcName} />}
    </div>
  );
};

export default GlobalSitesMap;
