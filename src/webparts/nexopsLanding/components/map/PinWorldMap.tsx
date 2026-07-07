import * as React from 'react';
import styles from '../NexopsLanding.module.scss';
import { ISitePin } from '../../services/dcPortfolioService';
import { getSitePinColor } from './GlobalSitesMap';
import { generateWorldDots, latLngToSvg } from './worldMapDots';

const WORLD_DOTS = generateWorldDots(3);

export interface IPinWorldMapProps {
  pins: ISitePin[];
  className?: string;
}

const MapPinMarker: React.FC<{
  pin: ISitePin;
  pinColor: string;
  onHover: (pin: ISitePin | null) => void;
}> = ({ pin, pinColor, onHover }) => {
  const { x, y } = latLngToSvg(pin.lat, pin.lng);

  return (
    <g
      className={styles.mapPin}
      transform={`translate(${x}, ${y}) scale(1.2)`}
      onMouseEnter={() => onHover(pin)}
      onMouseLeave={() => onHover(null)}
      onFocus={() => onHover(pin)}
      onBlur={() => onHover(null)}
      tabIndex={0}
      role="img"
      aria-label={pin.dcName}
    >
      <circle cx={0} cy={0} r={3.5} fill={pinColor} stroke="#fff" strokeWidth={1} />
    </g>
  );
};

const PinTooltip: React.FC<{ pin: ISitePin }> = ({ pin }) => (
  <div className={styles.mapPinTooltip} role="tooltip">
    <p className={styles.mapPinTooltipTitle}>{pin.dcName}</p>
  </div>
);

const PinWorldMap: React.FC<IPinWorldMapProps> = ({ pins, className = '' }) => {
  const [hovered, setHovered] = React.useState<ISitePin | null>(null);

  return (
    <div className={`${styles.pinMapWrap} ${className}`}>
      <svg
        className={styles.pinMapSvg}
        viewBox="0 0 360 180"
        preserveAspectRatio="xMidYMid meet"
        aria-label="World map with data center locations"
      >
        <rect x={0} y={0} width={360} height={180} fill="#ffffff" />
        {WORLD_DOTS.map((d, i) => (
          <circle key={i} cx={d.cx} cy={d.cy} r={0.55} fill="#D8DCE6" />
        ))}
        {pins.map(pin => (
          <MapPinMarker
            key={pin.key}
            pin={pin}
            pinColor={getSitePinColor(pin.category)}
            onHover={setHovered}
          />
        ))}
      </svg>
      {hovered && <PinTooltip pin={hovered} />}
    </div>
  );
};

export default PinWorldMap;
