import { useEffect, useId, useRef, useState, type PointerEvent as ReactPointerEvent } from "react";
import {
  NO_FILL,
  STANDARD_COLORS,
  THEME_COLOR_ROWS,
  normalizeHeadingFill,
  type PaletteColor,
} from "../services/headingStyle";

interface HeaderColorPickerProps {
  /** Color used for headers created from now on. */
  value: string;
  disabled?: boolean;
  onChange: (fill: string) => void;
  /** Recolors the add-in headers inside the current Excel selection with `value`. */
  onApplyToSelection?: () => void;
}

const RECENT_LIMIT = 10;

interface Hsv { h: number; s: number; v: number }

const hexToHsv = (hex: string): Hsv => {
  const r = parseInt(hex.slice(1, 3), 16) / 255;
  const g = parseInt(hex.slice(3, 5), 16) / 255;
  const b = parseInt(hex.slice(5, 7), 16) / 255;
  const max = Math.max(r, g, b);
  const d = max - Math.min(r, g, b);
  let h = 0;
  if (d) {
    if (max === r) h = ((g - b) / d) % 6;
    else if (max === g) h = (b - r) / d + 2;
    else h = (r - g) / d + 4;
    h = (h * 60 + 360) % 360;
  }
  return { h, s: max ? d / max : 0, v: max };
};

export const hsvToHex = ({ h, s, v }: Hsv): string => {
  const f = (n: number) => {
    const k = (n + h / 60) % 6;
    return v - v * s * Math.max(0, Math.min(k, 4 - k, 1));
  };
  return `#${[f(5), f(3), f(1)].map((c) => Math.round(c * 255).toString(16).padStart(2, "0")).join("")}`.toUpperCase();
};

const clamp = (value: number) => Math.min(1, Math.max(0, value));
const toHex = (text: string) => (text.startsWith("#") ? text : `#${text}`);

/** Excel-style Fill Color dropdown: theme grid, standard colors, No Fill, More Colors. */
export default function HeaderColorPicker({ value, disabled, onChange, onApplyToSelection }: HeaderColorPickerProps) {
  const [open, setOpen] = useState(false);
  const [moreOpen, setMoreOpen] = useState(false);
  const [recent, setRecent] = useState<string[]>([]);
  const [hsv, setHsv] = useState<Hsv>(() => hexToHsv(value === NO_FILL ? "#D9D9D9" : value));
  const [hexDraft, setHexDraft] = useState("");
  const [hexError, setHexError] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const squareRef = useRef<HTMLDivElement>(null);
  const hueRef = useRef<HTMLDivElement>(null);
  const menuId = useId();
  const draftHex = hsvToHex(hsv);

  useEffect(() => {
    if (!open) {
      setMoreOpen(false);
      return;
    }
    const onPointer = (event: PointerEvent) => {
      if (!rootRef.current?.contains(event.target as Node)) setOpen(false);
    };
    const onKey = (event: KeyboardEvent) => {
      if (event.key === "Escape") setOpen(false);
    };
    document.addEventListener("pointerdown", onPointer);
    document.addEventListener("keydown", onKey);
    return () => {
      document.removeEventListener("pointerdown", onPointer);
      document.removeEventListener("keydown", onKey);
    };
  }, [open]);

  const choose = (fill: string) => {
    const normalized = normalizeHeadingFill(fill);
    if (!normalized) return;
    setOpen(false);
    if (normalized !== NO_FILL) {
      setRecent((current) => [normalized, ...current.filter((item) => item !== normalized)].slice(0, RECENT_LIMIT));
    }
    if (normalized !== value) onChange(normalized);
  };

  const setFromHsv = (next: Hsv) => {
    setHsv(next);
    setHexDraft(hsvToHex(next));
    setHexError(false);
  };

  const openMore = () => setFromHsvAndOpen(hexToHsv(value === NO_FILL ? "#D9D9D9" : value));
  const setFromHsvAndOpen = (start: Hsv) => {
    setFromHsv(start);
    setMoreOpen(true);
  };

  /** Pointer drag on the color square or hue bar; reports fractions 0..1. */
  const startDrag = (
    event: ReactPointerEvent<HTMLDivElement>,
    element: HTMLDivElement | null,
    update: (x: number, y: number) => void,
  ) => {
    if (!element) return;
    const move = (clientX: number, clientY: number) => {
      const rect = element.getBoundingClientRect();
      update(clamp((clientX - rect.left) / (rect.width || 1)), clamp((clientY - rect.top) / (rect.height || 1)));
    };
    move(event.clientX, event.clientY);
    element.setPointerCapture?.(event.pointerId);
    const onMove = (next: PointerEvent) => move(next.clientX, next.clientY);
    const onUp = () => {
      element.removeEventListener("pointermove", onMove);
      element.removeEventListener("pointerup", onUp);
    };
    element.addEventListener("pointermove", onMove);
    element.addEventListener("pointerup", onUp);
  };

  const confirmMore = () => {
    const typed = normalizeHeadingFill(toHex(hexDraft.trim()));
    if (!typed || typed === NO_FILL) {
      setHexError(true);
      return;
    }
    choose(typed);
  };

  const swatch = (color: PaletteColor, key: string) => (
    <button
      key={key}
      type="button"
      role="menuitemradio"
      aria-checked={value === color.hex}
      className={`color-swatch ${value === color.hex ? "is-selected" : ""}`}
      style={{ backgroundColor: color.hex }}
      title={`${color.label} (${color.hex})`}
      aria-label={color.label}
      onClick={() => choose(color.hex)}
    />
  );

  return (
    <div className="color-picker" ref={rootRef}>
      <button
        type="button"
        className="button button-secondary color-picker-trigger"
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
        aria-label="New header color"
        title="New header color"
        disabled={disabled}
        onClick={() => setOpen((current) => !current)}
      >
        <span className="color-picker-icon" aria-hidden="true">A</span>
        <span
          className={`color-picker-bar ${value === NO_FILL ? "is-none" : ""}`}
          style={value === NO_FILL ? undefined : { backgroundColor: value }}
          aria-hidden="true"
        />
        <span className="color-picker-caret" aria-hidden="true">▾</span>
      </button>
      {open ? (
        <div className="color-menu" id={menuId} role="menu" aria-label="New header color">
          {moreOpen ? (
            <div className="more-colors">
              <p className="color-menu-title">More Colors</p>
              <div
                ref={squareRef}
                className="sv-square"
                role="slider"
                aria-label="Saturation and brightness"
                aria-valuetext={draftHex}
                style={{ backgroundColor: hsvToHex({ h: hsv.h, s: 1, v: 1 }) }}
                onPointerDown={(event) =>
                  startDrag(event, squareRef.current, (x, y) => setFromHsv({ h: hsv.h, s: x, v: 1 - y }))}
              >
                <span className="sv-thumb" style={{ left: `${hsv.s * 100}%`, top: `${(1 - hsv.v) * 100}%` }} />
              </div>
              <div
                ref={hueRef}
                className="hue-bar"
                role="slider"
                aria-label="Hue"
                aria-valuemin={0}
                aria-valuemax={360}
                aria-valuenow={Math.round(hsv.h)}
                onPointerDown={(event) =>
                  startDrag(event, hueRef.current, (x) => setFromHsv({ ...hsv, h: Math.min(359.9, x * 360) }))}
              >
                <span className="hue-thumb" style={{ left: `${(hsv.h / 360) * 100}%` }} />
              </div>
              <div className="more-colors-row">
                <span className="more-colors-preview" style={{ backgroundColor: draftHex }} aria-hidden="true" />
                <label className="more-colors-hex">
                  <span>Hex</span>
                  <input
                    type="text"
                    value={hexDraft}
                    maxLength={7}
                    aria-invalid={hexError}
                    onChange={(event) => {
                      const text = event.target.value;
                      setHexDraft(text);
                      setHexError(false);
                      const parsed = normalizeHeadingFill(toHex(text.trim()));
                      if (parsed && parsed !== NO_FILL) setHsv(hexToHsv(parsed));
                    }}
                    onKeyDown={(event) => {
                      if (event.key === "Enter") confirmMore();
                    }}
                  />
                </label>
              </div>
              {hexError ? <p className="more-colors-error">Enter a color like #4472C4.</p> : null}
              <div className="more-colors-actions">
                <button type="button" className="button button-secondary" onClick={() => setMoreOpen(false)}>
                  Cancel
                </button>
                <button type="button" className="button button-primary" onClick={confirmMore}>
                  OK
                </button>
              </div>
            </div>
          ) : (
            <>
              <p className="color-menu-title">Theme Colors</p>
              <div className="color-grid color-grid-base">
                {THEME_COLOR_ROWS[0].map((color, index) => swatch(color, `base-${index}`))}
              </div>
              <div className="color-grid color-grid-shades">
                {THEME_COLOR_ROWS.slice(1).flatMap((row, rowIndex) =>
                  row.map((color, index) => swatch(color, `shade-${rowIndex}-${index}`)))}
              </div>
              <p className="color-menu-title">Standard Colors</p>
              <div className="color-grid">
                {STANDARD_COLORS.map((color, index) => swatch(color, `standard-${index}`))}
              </div>
              {recent.length > 0 ? (
                <>
                  <p className="color-menu-title">Recent Colors</p>
                  <div className="color-grid">
                    {recent.map((hex) => swatch({ hex, label: hex }, `recent-${hex}`))}
                  </div>
                </>
              ) : null}
              <div className="color-menu-divider" />
              <button type="button" role="menuitem" className="color-menu-item" onClick={() => choose(NO_FILL)}>
                <span className="color-menu-item-icon" aria-hidden="true">⊘</span>
                No Fill
              </button>
              <button type="button" role="menuitem" className="color-menu-item" onClick={openMore}>
                <span className="color-menu-item-icon color-wheel" aria-hidden="true" />
                More Colors…
              </button>
              {onApplyToSelection ? (
                <>
                  <div className="color-menu-divider" />
                  <button
                    type="button"
                    role="menuitem"
                    className="color-menu-item"
                    onClick={() => {
                      setOpen(false);
                      onApplyToSelection();
                    }}
                  >
                    <span
                      className={`color-menu-item-icon color-chip ${value === NO_FILL ? "is-none" : ""}`}
                      style={value === NO_FILL ? undefined : { backgroundColor: value }}
                      aria-hidden="true"
                    />
                    Apply to selected headers
                  </button>
                </>
              ) : null}
              <p className="color-menu-note">Sets the color for new headers. Existing headers keep theirs.</p>
            </>
          )}
        </div>
      ) : null}
    </div>
  );
}
