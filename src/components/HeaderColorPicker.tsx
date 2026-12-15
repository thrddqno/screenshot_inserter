import { useEffect, useId, useRef, useState } from "react";
import {
  NO_FILL,
  STANDARD_COLORS,
  THEME_COLOR_ROWS,
  normalizeHeadingFill,
  type PaletteColor,
} from "../services/headingStyle";

interface HeaderColorPickerProps {
  value: string;
  disabled?: boolean;
  onChange: (fill: string) => void;
}

const RECENT_LIMIT = 10;

/** Excel-style Fill Color dropdown: theme grid, standard colors, No Fill, More Colors. */
export default function HeaderColorPicker({ value, disabled, onChange }: HeaderColorPickerProps) {
  const [open, setOpen] = useState(false);
  const [recent, setRecent] = useState<string[]>([]);
  const rootRef = useRef<HTMLDivElement>(null);
  const moreRef = useRef<HTMLInputElement>(null);
  const menuId = useId();

  useEffect(() => {
    if (!open) return;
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

  const chooseRef = useRef<(fill: string) => void>(() => undefined);
  useEffect(() => {
    const input = moreRef.current;
    if (!input) return;
    // "change" fires once when the system picker closes; React's onChange would fire on every drag.
    const onCommit = () => chooseRef.current(input.value);
    input.addEventListener("change", onCommit);
    return () => input.removeEventListener("change", onCommit);
  }, []);

  const choose = (fill: string) => {
    const normalized = normalizeHeadingFill(fill);
    if (!normalized) return;
    setOpen(false);
    if (normalized !== NO_FILL) {
      setRecent((current) => [normalized, ...current.filter((item) => item !== normalized)].slice(0, RECENT_LIMIT));
    }
    if (normalized !== value) onChange(normalized);
  };
  chooseRef.current = choose;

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
        aria-label="Header color"
        title="Header color"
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
        <div className="color-menu" id={menuId} role="menu" aria-label="Header color">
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
          <div className="color-menu-divider" />
          <button type="button" role="menuitem" className="color-menu-item" onClick={() => moreRef.current?.click()}>
            <span
              className="color-menu-item-icon color-wheel"
              aria-hidden="true"
            />
            More Colors…
          </button>
        </div>
      ) : null}
      <input
        ref={moreRef}
        className="color-menu-native"
        type="color"
        tabIndex={-1}
        aria-hidden="true"
        defaultValue={value === NO_FILL ? "#d9d9d9" : value.toLowerCase()}
      />
    </div>
  );
}
