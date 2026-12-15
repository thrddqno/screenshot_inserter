import { LAYOUT_CONFIG } from "../config/layoutProfiles";

/** Workbook-wide header fill chosen through the Excel-style color picker. */
export const HEADING_STYLE_KEY = "testEvidenceInserter.headingStyle";
export const NO_FILL = "none";
export type HeadingFill = string; // "#RRGGBB" or NO_FILL

export interface HeadingStyle {
  fill: HeadingFill;
}

export const DEFAULT_HEADING_STYLE: HeadingStyle = { fill: LAYOUT_CONFIG.headingFillColor };

const HEX = /^#[0-9A-F]{6}$/;

export const normalizeHeadingFill = (value: unknown): HeadingFill | undefined => {
  if (value === NO_FILL) return NO_FILL;
  if (typeof value !== "string") return undefined;
  const upper = value.trim().toUpperCase();
  return HEX.test(upper) ? upper : undefined;
};

export const parseHeadingStyle = (value: unknown): HeadingStyle => {
  let candidate = value;
  if (typeof candidate === "string") {
    try {
      candidate = JSON.parse(candidate) as unknown;
    } catch {
      return DEFAULT_HEADING_STYLE;
    }
  }
  const fill = normalizeHeadingFill((candidate as { fill?: unknown } | null)?.fill);
  return fill ? { fill } : DEFAULT_HEADING_STYLE;
};

/** Black or white text, whichever reads better on the fill (WCAG relative luminance). */
export const headingFontColorFor = (fill: HeadingFill): string => {
  if (fill === NO_FILL) return "#000000";
  const channel = (offset: number) => {
    const value = parseInt(fill.slice(offset, offset + 2), 16) / 255;
    return value <= 0.03928 ? value / 12.92 : ((value + 0.055) / 1.055) ** 2.4;
  };
  const luminance = 0.2126 * channel(1) + 0.7152 * channel(3) + 0.0722 * channel(5);
  return luminance > 0.179 ? "#000000" : "#FFFFFF";
};

// ----- Excel "Office" theme palette -----

const toHsl = (hex: string): [number, number, number] => {
  const r = parseInt(hex.slice(1, 3), 16) / 255;
  const g = parseInt(hex.slice(3, 5), 16) / 255;
  const b = parseInt(hex.slice(5, 7), 16) / 255;
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const l = (max + min) / 2;
  if (max === min) return [0, 0, l];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  const h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
  return [h / 6, s, l];
};

const fromHsl = (h: number, s: number, l: number): string => {
  const hue = (p: number, q: number, t: number) => {
    let x = t;
    if (x < 0) x += 1;
    if (x > 1) x -= 1;
    if (x < 1 / 6) return p + (q - p) * 6 * x;
    if (x < 1 / 2) return q;
    if (x < 2 / 3) return p + (q - p) * (2 / 3 - x) * 6;
    return p;
  };
  let r = l;
  let g = l;
  let b = l;
  if (s !== 0) {
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
    const p = 2 * l - q;
    r = hue(p, q, h + 1 / 3);
    g = hue(p, q, h);
    b = hue(p, q, h - 1 / 3);
  }
  return `#${[r, g, b].map((value) => Math.round(value * 255).toString(16).padStart(2, "0")).join("")}`.toUpperCase();
};

/** Excel's tint/shade: positive lightens toward white, negative darkens. */
export const applyTint = (hex: string, tint: number): string => {
  const [h, s, l] = toHsl(hex);
  const next = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
  return fromHsl(h, s, Math.min(1, Math.max(0, next)));
};

const THEME_BASE = ["#FFFFFF", "#000000", "#E7E6E6", "#44546A", "#4472C4", "#ED7D31", "#A5A5A5", "#FFC000", "#5B9BD5", "#70AD47"];
const THEME_NAMES = ["White", "Black", "Gray", "Blue-Gray", "Blue", "Orange", "Gray", "Gold", "Blue", "Green"];
const TINTS_BY_COLUMN: number[][] = [
  [-0.05, -0.15, -0.25, -0.35, -0.5], // white: darker
  [0.5, 0.35, 0.25, 0.15, 0.05], // black: lighter
  [-0.1, -0.25, -0.5, -0.75, -0.9], // light gray: darker
];
const DEFAULT_TINTS = [0.8, 0.6, 0.4, -0.25, -0.5];

const describeTint = (tint: number) =>
  tint > 0 ? `Lighter ${Math.round(tint * 100)}%` : `Darker ${Math.round(-tint * 100)}%`;

export interface PaletteColor {
  hex: string;
  label: string;
}

/** 6 rows x 10 columns, exactly like Excel's Theme Colors grid. */
export const THEME_COLOR_ROWS: PaletteColor[][] = [
  THEME_BASE.map((hex, column) => ({ hex, label: THEME_NAMES[column] })),
  ...[0, 1, 2, 3, 4].map((rowIndex) =>
    THEME_BASE.map((hex, column) => {
      const tint = (TINTS_BY_COLUMN[column] ?? DEFAULT_TINTS)[rowIndex];
      return { hex: applyTint(hex, tint), label: `${THEME_NAMES[column]}, ${describeTint(tint)}` };
    }),
  ),
];

export const STANDARD_COLORS: PaletteColor[] = [
  { hex: "#C00000", label: "Dark Red" },
  { hex: "#FF0000", label: "Red" },
  { hex: "#FFC000", label: "Orange" },
  { hex: "#FFFF00", label: "Yellow" },
  { hex: "#92D050", label: "Light Green" },
  { hex: "#00B050", label: "Green" },
  { hex: "#00B0F0", label: "Light Blue" },
  { hex: "#0070C0", label: "Blue" },
  { hex: "#002060", label: "Dark Blue" },
  { hex: "#7030A0", label: "Purple" },
];

export const loadHeadingStyle = async (context: Excel.RequestContext): Promise<HeadingStyle> => {
  const setting = context.workbook.settings.getItemOrNullObject(HEADING_STYLE_KEY);
  setting.load("value");
  await context.sync();
  return setting.isNullObject ? DEFAULT_HEADING_STYLE : parseHeadingStyle(setting.value);
};

export const saveHeadingStyle = (context: Excel.RequestContext, style: HeadingStyle): void => {
  context.workbook.settings.add(HEADING_STYLE_KEY, style);
};

/** Applies fill and readable font color to a header cell. */
export const formatHeadingCell = (cell: Excel.Range, style: HeadingStyle): void => {
  if (style.fill === NO_FILL) cell.format.fill.clear();
  else cell.format.fill.color = style.fill;
  cell.format.font.bold = true;
  cell.format.font.color = headingFontColorFor(style.fill);
};
