// Conditional-formatting icon sets, drawn with canvas paths (no images). Index 0 is the icon for the lowest values.

const RED = '#d9352b';
const YELLOW = '#f2b51b';
const GREEN = '#2e9a4b';
const GRAY = '#8a8a8a';
const BLACK = '#3a3a3a';
const PINK = '#f4a6a6';
const BLUE = '#3b6fc4';

type Shape = 'up' | 'down' | 'side' | 'diagUp' | 'diagDown' | 'circle' | 'diamond' | 'triangle' | 'flag' | 'check' | 'excl' | 'cross' | 'bars' | 'pie' | 'star';
interface Icon {
  shape: Shape;
  color: string;
  ring?: boolean; // symbols drawn inside a circle
  level?: number; // bars / pie: 0..1
  half?: boolean; // star: half filled
  empty?: boolean; // star: outline only
}

const arrows = (c: string[], shapes: Shape[]): Icon[] => shapes.map((shape, i) => ({ shape, color: c[i] }));

export const ICON_SET_ICONS: Record<string, Icon[]> = {
  '3Arrows': arrows([RED, YELLOW, GREEN], ['down', 'side', 'up']),
  '3ArrowsGray': arrows([GRAY, GRAY, GRAY], ['down', 'side', 'up']),
  '4Arrows': arrows([RED, YELLOW, YELLOW, GREEN], ['down', 'diagDown', 'diagUp', 'up']),
  '4ArrowsGray': arrows([GRAY, GRAY, GRAY, GRAY], ['down', 'diagDown', 'diagUp', 'up']),
  '5Arrows': arrows([RED, YELLOW, YELLOW, YELLOW, GREEN], ['down', 'diagDown', 'side', 'diagUp', 'up']),
  '5ArrowsGray': arrows([GRAY, GRAY, GRAY, GRAY, GRAY], ['down', 'diagDown', 'side', 'diagUp', 'up']),
  '3Flags': [RED, YELLOW, GREEN].map((color) => ({ shape: 'flag', color })),
  '3TrafficLights1': [RED, YELLOW, GREEN].map((color) => ({ shape: 'circle', color })),
  '3TrafficLights2': [RED, YELLOW, GREEN].map((color) => ({ shape: 'circle', color, ring: true })),
  '3Signs': [
    { shape: 'diamond', color: RED },
    { shape: 'triangle', color: YELLOW },
    { shape: 'circle', color: GREEN },
  ],
  '4TrafficLights': [BLACK, RED, YELLOW, GREEN].map((color) => ({ shape: 'circle', color })),
  '4RedToBlack': [BLACK, GRAY, PINK, RED].map((color) => ({ shape: 'circle', color })),
  '3Symbols': [
    { shape: 'cross', color: RED, ring: true },
    { shape: 'excl', color: YELLOW, ring: true },
    { shape: 'check', color: GREEN, ring: true },
  ],
  '3Symbols2': [
    { shape: 'cross', color: RED },
    { shape: 'excl', color: YELLOW },
    { shape: 'check', color: GREEN },
  ],
  '4Rating': [0.25, 0.5, 0.75, 1].map((level) => ({ shape: 'bars', color: BLUE, level })),
  '5Rating': [0, 0.25, 0.5, 0.75, 1].map((level) => ({ shape: 'bars', color: BLUE, level })),
  '5Quarters': [0, 0.25, 0.5, 0.75, 1].map((level) => ({ shape: 'pie', color: BLACK, level })),
};

/** Icon sets offered in the ribbon menu, grouped like Excel's gallery. */
export const ICON_SET_MENU: { group: string; sets: [string, string][] }[] = [
  { group: 'Directional', sets: [['3Arrows', '3 Arrows (Colored)'], ['3ArrowsGray', '3 Arrows (Gray)'], ['4Arrows', '4 Arrows (Colored)'], ['5Arrows', '5 Arrows (Colored)']] },
  { group: 'Shapes', sets: [['3TrafficLights1', '3 Traffic Lights'], ['3TrafficLights2', '3 Traffic Lights (Rimmed)'], ['3Signs', '3 Signs'], ['4TrafficLights', '4 Traffic Lights'], ['4RedToBlack', 'Red to Black']] },
  { group: 'Indicators', sets: [['3Symbols', '3 Symbols (Circled)'], ['3Symbols2', '3 Symbols (Uncircled)'], ['3Flags', '3 Flags']] },
  { group: 'Ratings', sets: [['4Rating', '4 Ratings'], ['5Rating', '5 Ratings'], ['5Quarters', '5 Quarters']] },
];

/** Draw icon `i` of `set` in a square of size s at (x, y). */
export function drawCfIcon(ctx: CanvasRenderingContext2D, set: string, i: number, x: number, y: number, s: number): void {
  const icons = ICON_SET_ICONS[set] ?? ICON_SET_ICONS['3TrafficLights1'];
  const ic = icons[Math.max(0, Math.min(icons.length - 1, i))];
  ctx.save();
  ctx.translate(x, y);
  ctx.scale(s / 16, s / 16);
  ctx.lineJoin = 'round';
  ctx.lineCap = 'round';
  ctx.fillStyle = ic.color;
  ctx.strokeStyle = ic.color;
  const arrow = (angle: number) => {
    ctx.save();
    ctx.translate(8, 8);
    ctx.rotate(angle);
    ctx.beginPath();
    // pointing up
    ctx.moveTo(0, -7);
    ctx.lineTo(6, -0.5);
    ctx.lineTo(2.2, -0.5);
    ctx.lineTo(2.2, 7);
    ctx.lineTo(-2.2, 7);
    ctx.lineTo(-2.2, -0.5);
    ctx.lineTo(-6, -0.5);
    ctx.closePath();
    ctx.fill();
    ctx.restore();
  };
  const ring = () => {
    ctx.beginPath();
    ctx.arc(8, 8, 7, 0, Math.PI * 2);
    ctx.fill();
    ctx.strokeStyle = '#ffffff';
    ctx.fillStyle = '#ffffff';
  };
  switch (ic.shape) {
    case 'up': arrow(0); break;
    case 'down': arrow(Math.PI); break;
    case 'side': arrow(Math.PI / 2); break;
    case 'diagUp': arrow(Math.PI / 4); break;
    case 'diagDown': arrow((Math.PI * 3) / 4); break;
    case 'circle':
      ctx.beginPath();
      ctx.arc(8, 8, 6.5, 0, Math.PI * 2);
      ctx.fill();
      if (ic.ring) {
        ctx.lineWidth = 1.5;
        ctx.strokeStyle = BLACK;
        ctx.stroke();
      }
      break;
    case 'diamond':
      ctx.beginPath();
      ctx.moveTo(8, 1);
      ctx.lineTo(15, 8);
      ctx.lineTo(8, 15);
      ctx.lineTo(1, 8);
      ctx.closePath();
      ctx.fill();
      break;
    case 'triangle':
      ctx.beginPath();
      ctx.moveTo(8, 1.5);
      ctx.lineTo(15, 14);
      ctx.lineTo(1, 14);
      ctx.closePath();
      ctx.fill();
      break;
    case 'flag':
      ctx.lineWidth = 1.6;
      ctx.beginPath();
      ctx.moveTo(3, 15);
      ctx.lineTo(3, 1.5);
      ctx.strokeStyle = BLACK;
      ctx.stroke();
      ctx.beginPath();
      ctx.moveTo(3.8, 2);
      ctx.lineTo(14, 5.5);
      ctx.lineTo(3.8, 9.5);
      ctx.closePath();
      ctx.fill();
      break;
    case 'check':
      if (ic.ring) ring();
      ctx.lineWidth = ic.ring ? 2.2 : 2.8;
      ctx.beginPath();
      ctx.moveTo(4, 8.5);
      ctx.lineTo(7, 11.5);
      ctx.lineTo(12.5, 4.5);
      ctx.stroke();
      break;
    case 'excl':
      if (ic.ring) ring();
      ctx.lineWidth = ic.ring ? 2.2 : 2.8;
      ctx.beginPath();
      ctx.moveTo(8, 3.5);
      ctx.lineTo(8, 9);
      ctx.stroke();
      ctx.beginPath();
      ctx.arc(8, 12.3, 1.3, 0, Math.PI * 2);
      ctx.fill();
      break;
    case 'cross':
      if (ic.ring) ring();
      ctx.lineWidth = ic.ring ? 2.2 : 2.8;
      ctx.beginPath();
      ctx.moveTo(4.5, 4.5);
      ctx.lineTo(11.5, 11.5);
      ctx.moveTo(11.5, 4.5);
      ctx.lineTo(4.5, 11.5);
      ctx.stroke();
      break;
    case 'bars': {
      const lit = Math.round((ic.level ?? 0) * 4);
      for (let k = 0; k < 4; k++) {
        const hgt = 4 + k * 3.3;
        ctx.globalAlpha = k < lit ? 1 : 0.22;
        ctx.fillRect(1.5 + k * 3.5, 15 - hgt, 2.6, hgt);
      }
      ctx.globalAlpha = 1;
      break;
    }
    case 'pie': {
      ctx.lineWidth = 1.2;
      ctx.beginPath();
      ctx.arc(8, 8, 6.5, 0, Math.PI * 2);
      ctx.fillStyle = '#ffffff';
      ctx.fill();
      ctx.stroke();
      const lv = ic.level ?? 0;
      if (lv > 0) {
        ctx.fillStyle = ic.color;
        ctx.beginPath();
        ctx.moveTo(8, 8);
        ctx.arc(8, 8, 6.5, -Math.PI / 2, -Math.PI / 2 + lv * Math.PI * 2);
        ctx.closePath();
        ctx.fill();
      }
      break;
    }
    case 'star': {
      ctx.beginPath();
      for (let k = 0; k < 10; k++) {
        const rr = k % 2 ? 3 : 7;
        const a = -Math.PI / 2 + (k * Math.PI) / 5;
        ctx.lineTo(8 + rr * Math.cos(a), 8.5 + rr * Math.sin(a));
      }
      ctx.closePath();
      if (ic.empty) {
        ctx.lineWidth = 1;
        ctx.stroke();
      } else ctx.fill();
      break;
    }
  }
  ctx.restore();
}
